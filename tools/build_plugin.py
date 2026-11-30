#!/usr/bin/env python3
"""Build the uploadable plugin ZIP from the tracked files.

Usage:
    python tools/build_plugin.py [--out-dir DIR]

Writes dist/vba-performance-plugin-<version>.zip (or DIR/...), where <version> comes from
.claude-plugin/plugin.json; the build stops when the README plugin badge
shows another version. The archive holds one top-level folder named after
the plugin, containing .claude-plugin/plugin.json and skills/. Only files
tracked by Git are included, so local scratch files never ship. Entry paths
use forward slashes and keep each file's bytes as committed in the working
tree (the VBA modules stay CRLF). The archive is reproducible: entries are
stored uncompressed, in sorted order, with a fixed timestamp and fixed
permissions, so the same commit gives the same bytes on Windows and on the
CI runner, and a release asset can be checked against the CI artifact.
Standard library only.
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
INCLUDE = (".claude-plugin/plugin.json", "skills/")
FIXED_TIME = (1980, 1, 1, 0, 0, 0)       # earliest date a ZIP entry can hold
FILE_MODE = 0o100644                      # regular file, rw-r--r--


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Build the plugin ZIP.")
    parser.add_argument("--out-dir", type=Path, default=ROOT / "dist",
                        help="folder for the ZIP (default: dist/)")
    args = parser.parse_args(argv)
    manifest = json.loads((ROOT / ".claude-plugin/plugin.json").read_text(encoding="utf-8"))
    name, version = manifest["name"], manifest["version"]
    if not re.fullmatch(r"\d+\.\d+\.\d+", version):
        print(f"plugin.json version '{version}' is not MAJOR.MINOR.PATCH", file=sys.stderr)
        return 1

    readme = (ROOT / "README.md").read_text(encoding="utf-8")
    badge = re.search(r"img\.shields\.io/badge/plugin-v([0-9.]+)-", readme)
    if not badge or badge.group(1) != version:
        found = badge.group(1) if badge else "none"
        print(f"README plugin badge is v{found}, plugin.json is {version}: "
              "raise both together", file=sys.stderr)
        return 1

    skill_md = ROOT / "skills" / name / "SKILL.md"
    front = re.match(r"---\n(.*?)\n---\n", skill_md.read_text(encoding="utf-8"), re.S)
    if not front or not re.search(rf"^name: {re.escape(name)}$", front.group(1), re.M):
        print(f"{skill_md}: frontmatter name must be '{name}'", file=sys.stderr)
        return 1

    tracked = subprocess.run(
        ["git", "ls-files", "-z"], cwd=ROOT, check=True, capture_output=True
    ).stdout.decode("utf-8").split("\0")
    files = sorted(p for p in tracked if p.startswith(INCLUDE))

    out = args.out_dir.resolve() / f"{name}-plugin-{version}.zip"
    out.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(out, "w", zipfile.ZIP_STORED) as zf:
        for rel in files:
            info = zipfile.ZipInfo(f"{name}/{rel}", date_time=FIXED_TIME)
            info.external_attr = FILE_MODE << 16
            info.create_system = 3            # Unix, so the mode above is read
            zf.writestr(info, (ROOT / rel).read_bytes())

    for rel in files:
        print(f"  {name}/{rel}")
    try:
        shown = out.relative_to(ROOT).as_posix()
    except ValueError:
        shown = out.as_posix()
    print(f"built {shown} ({len(files)} files)")
    return 0


if __name__ == "__main__":
    sys.exit(main())

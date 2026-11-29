#!/usr/bin/env python3
"""Check that the changelog and the plugin version agree.

Usage:
    python tools/check_release.py

Checks CHANGELOG.md, .claude-plugin/plugin.json and the plugin badge in
README.md:

- the first version heading is ``## [Unreleased]``;
- every other one is ``## [X.Y.Z] - YYYY-MM-DD`` with a real calendar date,
  not later than tomorrow;
- versions are unique and newest first, and dates never increase;
- every heading has a link reference (``[X.Y.Z]: https://...``), and every
  version-like link reference has a heading;
- plugin.json holds MAJOR.MINOR.PATCH, equal to the newest dated version
  when there is one, and the README badge shows the same version.

Prints one line per problem and exits 1 when there is any. RELEASING.md
describes where it sits in the release. Standard library only.
"""
from __future__ import annotations

import datetime as dt
import json
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SEMVER = re.compile(r"(0|[1-9]\d*)\.(0|[1-9]\d*)\.(0|[1-9]\d*)")
HEADING = re.compile(r"^## \[(?P<label>[^\]]+)\](?P<rest>.*)$")
DATED = re.compile(r"^ - (?P<date>\d{4}-\d{2}-\d{2})$")
LINK_REF = re.compile(r"^\[(?P<label>[^\]]+)\]:\s+(?P<url>\S+)\s*$")
BADGE = re.compile(r"img\.shields\.io/badge/plugin-v([0-9.]+)-")


def _key(version: str) -> tuple[int, int, int]:
    return tuple(int(part) for part in version.split("."))  # type: ignore[return-value]


def check_changelog(text: str, today: dt.date) -> tuple[list[str], str | None]:
    """Return the problems found and the newest dated version (or None)."""
    problems: list[str] = []
    headings: list[tuple[int, str, str]] = []
    refs: dict[str, int] = {}
    for number, line in enumerate(text.splitlines(), 1):
        heading = HEADING.match(line)
        if heading:
            headings.append((number, heading["label"], heading["rest"]))
            continue
        ref = LINK_REF.match(line)
        if ref:
            if not ref["url"].startswith("https://"):
                problems.append(f"CHANGELOG.md:{number}: link reference "
                                f"[{ref['label']}] is not an https URL")
            refs[ref["label"]] = number

    if not headings:
        return ["CHANGELOG.md: no version headings"], None
    first_line, first_label, first_rest = headings[0]
    if first_label != "Unreleased" or first_rest:
        problems.append(f"CHANGELOG.md:{first_line}: the first version heading "
                        "must be '## [Unreleased]'")

    newest: str | None = None
    previous: tuple[str, dt.date] | None = None
    seen: set[str] = set()
    for number, label, rest in headings:
        if label not in refs:
            problems.append(f"CHANGELOG.md:{number}: [{label}] has no link reference")
        if label == "Unreleased":
            if number != first_line:
                problems.append(f"CHANGELOG.md:{number}: [Unreleased] must come first")
            continue
        where = f"CHANGELOG.md:{number}"
        if not SEMVER.fullmatch(label):
            problems.append(f"{where}: '{label}' is not MAJOR.MINOR.PATCH")
            continue
        if label in seen:
            problems.append(f"{where}: [{label}] appears twice")
            continue
        seen.add(label)
        dated = DATED.match(rest)
        if not dated:
            problems.append(f"{where}: expected '## [{label}] - YYYY-MM-DD'")
            continue
        try:
            date = dt.date.fromisoformat(dated["date"])
        except ValueError:
            problems.append(f"{where}: {dated['date']} is not a calendar date")
            continue
        if date > today + dt.timedelta(days=1):
            problems.append(f"{where}: {date} is in the future")
        if previous:
            prev_version, prev_date = previous
            if _key(label) >= _key(prev_version):
                problems.append(f"{where}: [{label}] must come before "
                                f"[{prev_version}] (newest first)")
            if date > prev_date:
                problems.append(f"{where}: {date} is later than the date of "
                                f"[{prev_version}] above it")
        else:
            newest = label
        previous = (label, date)

    labels = {label for _, label, _ in headings}
    for label, number in refs.items():
        if (label == "Unreleased" or SEMVER.fullmatch(label)) and label not in labels:
            problems.append(f"CHANGELOG.md:{number}: link reference [{label}] "
                            "has no heading")
    return problems, newest


def check(changelog: str, plugin_json: str, readme: str,
          today: dt.date) -> list[str]:
    problems, newest = check_changelog(changelog, today)
    try:
        version = json.loads(plugin_json)["version"]
    except (ValueError, KeyError, TypeError):
        return problems + [".claude-plugin/plugin.json: no 'version' field"]
    if not SEMVER.fullmatch(str(version)):
        problems.append(f".claude-plugin/plugin.json: version '{version}' is "
                        "not MAJOR.MINOR.PATCH")
    elif newest and version != newest:
        problems.append(f".claude-plugin/plugin.json: version {version}, but the "
                        f"newest dated changelog version is {newest}")
    badge = BADGE.search(readme)
    if not badge:
        problems.append("README.md: no plugin version badge")
    elif badge.group(1) != version:
        problems.append(f"README.md: plugin badge v{badge.group(1)}, "
                        f"plugin.json {version}")
    return problems


def main() -> int:
    problems = check(
        (ROOT / "CHANGELOG.md").read_text(encoding="utf-8"),
        (ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"),
        (ROOT / "README.md").read_text(encoding="utf-8"),
        dt.date.today(),
    )
    for problem in problems:
        print(problem, file=sys.stderr)
    if problems:
        return 1
    print("release metadata: OK")
    return 0


if __name__ == "__main__":
    sys.exit(main())

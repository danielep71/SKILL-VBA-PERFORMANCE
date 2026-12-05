"""Tests for tools/check_release.py and the reproducible tools/build_plugin.py.

Run: python -m unittest discover -s tests
"""
import datetime as dt
import hashlib
import importlib.util
import json
import struct
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def load(name: str):
    spec = importlib.util.spec_from_file_location(name, ROOT / "tools" / f"{name}.py")
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


cr = load("check_release")
build_plugin = load("build_plugin")
TODAY = dt.date(2026, 11, 29)
URL = "https://github.com/o/r"
PLUGIN = json.dumps({"name": "p", "version": "1.1.0"})
README = "![Plugin](https://img.shields.io/badge/plugin-v1.1.0-6f42c1)"


def changelog(*headings: str, refs: tuple = None) -> str:
    labels = [h.split("]")[0].split("[")[1] for h in headings]
    refs = labels if refs is None else refs
    body = "\n\n".join(f"{h}\n\n- entry" for h in headings)
    links = "\n".join(f"[{label}]: {URL}/{label}" for label in refs)
    return f"# Changelog\n\n{body}\n\n{links}\n"


GOOD = changelog("## [Unreleased]", "## [1.1.0] - 2026-11-28", "## [1.0.0] - 2026-11-23")


class CheckRelease(unittest.TestCase):
    def problems(self, text, plugin=PLUGIN, readme=README):
        return cr.check(text, plugin, readme, TODAY)

    def test_good_changelog_passes(self):
        self.assertEqual(self.problems(GOOD), [])

    def test_repository_files_pass(self):
        self.assertEqual(cr.main(), 0)

    def test_unreleased_must_come_first(self):
        text = changelog("## [1.1.0] - 2026-11-28", "## [Unreleased]")
        self.assertTrue(any("first version heading" in p for p in self.problems(text)))

    def test_impossible_date(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-02-30")
        self.assertTrue(any("not a calendar date" in p for p in self.problems(text)))

    def test_future_date(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-12-25")
        self.assertTrue(any("in the future" in p for p in self.problems(text)))

    def test_missing_date(self):
        text = changelog("## [Unreleased]", "## [1.1.0]")
        self.assertTrue(any("YYYY-MM-DD" in p for p in self.problems(text)))

    def test_wrong_version_order(self):
        text = changelog("## [Unreleased]", "## [1.0.0] - 2026-11-23", "## [1.1.0] - 2026-11-28")
        found = self.problems(text, plugin=json.dumps({"version": "1.0.0"}),
                              readme=README.replace("1.1.0", "1.0.0"))
        self.assertTrue(any("newest first" in p for p in found))

    def test_dates_must_not_increase(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-11-20", "## [1.0.0] - 2026-11-23")
        self.assertTrue(any("later than the date" in p for p in self.problems(text)))

    def test_duplicate_version(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-11-28", "## [1.1.0] - 2026-11-27")
        self.assertTrue(any("appears twice" in p for p in self.problems(text)))

    def test_missing_link_reference(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-11-28", refs=("Unreleased",))
        self.assertTrue(any("no link reference" in p for p in self.problems(text)))

    def test_orphan_link_reference(self):
        text = changelog("## [Unreleased]", "## [1.1.0] - 2026-11-28",
                         refs=("Unreleased", "1.1.0", "0.9.0"))
        self.assertTrue(any("has no heading" in p for p in self.problems(text)))

    def test_plugin_version_must_match_newest_release(self):
        found = self.problems(GOOD, plugin=json.dumps({"version": "1.2.0"}),
                              readme=README.replace("1.1.0", "1.2.0"))
        self.assertTrue(any("newest dated changelog version is 1.1.0" in p for p in found))

    def test_badge_must_match_plugin(self):
        found = self.problems(GOOD, readme=README.replace("1.1.0", "1.0.0"))
        self.assertTrue(any("plugin badge" in p for p in found))

    def test_link_reference_must_be_https(self):
        found = self.problems(GOOD.replace("https://", "http://", 1))
        self.assertTrue(any("not an https URL" in p for p in found))

    def test_heading_must_be_semver(self):
        text = changelog("## [Unreleased]", "## [1.x] - 2026-11-28")
        self.assertTrue(any("not MAJOR.MINOR.PATCH" in p for p in self.problems(text)))

    def test_plugin_without_version(self):
        found = self.problems(GOOD, plugin=json.dumps({"name": "p"}))
        self.assertTrue(any("no 'version' field" in p for p in found))

    def test_only_unreleased_accepts_any_plugin_version(self):
        self.assertEqual(self.problems(changelog("## [Unreleased]")), [])


class BuildPlugin(unittest.TestCase):
    def build(self, folder: str) -> Path:
        subprocess.run([sys.executable, str(ROOT / "tools" / "build_plugin.py"),
                        "--out-dir", folder], check=True, capture_output=True)
        return next(Path(folder).glob("*.zip"))

    def test_two_builds_are_identical(self):
        with tempfile.TemporaryDirectory() as a, tempfile.TemporaryDirectory() as b:
            first, second = self.build(a), self.build(b)
            self.assertEqual(hashlib.sha256(first.read_bytes()).hexdigest(),
                             hashlib.sha256(second.read_bytes()).hexdigest())

    def test_entries_have_fixed_time_and_mode(self):
        with tempfile.TemporaryDirectory() as folder:
            with zipfile.ZipFile(self.build(folder)) as zf:
                infos = zf.infolist()
                self.assertTrue(infos)
                self.assertEqual([i.filename for i in infos], sorted(i.filename for i in infos))
                for info in infos:
                    self.assertEqual(info.date_time, (1980, 1, 1, 0, 0, 0))
                    self.assertEqual(info.external_attr >> 16, 0o100644)
                    self.assertEqual(info.compress_type, zipfile.ZIP_STORED)

    def test_zip_holds_the_icon(self):
        with tempfile.TemporaryDirectory() as folder:
            with zipfile.ZipFile(self.build(folder)) as zf:
                self.assertEqual(zf.read("vba-performance/.claude-plugin/icon.png"),
                                 (ROOT / ".claude-plugin" / "icon.png").read_bytes())


def png(width: int, height: int) -> bytes:
    """Smallest bytes the icon check reads: signature and IHDR size."""
    return (build_plugin.PNG_SIGNATURE + struct.pack(">I", 13) + b"IHDR"
            + struct.pack(">II", width, height) + bytes(5))


class PluginIcon(unittest.TestCase):
    MANIFEST = {"icon": "./.claude-plugin/icon.png"}

    def problems(self, data: bytes | None, manifest: dict | None = None) -> list[str]:
        with tempfile.TemporaryDirectory() as folder:
            root = Path(folder)
            if data is not None:
                (root / ".claude-plugin").mkdir()
                (root / ".claude-plugin" / "icon.png").write_bytes(data)
            return build_plugin.icon_problems(manifest or self.MANIFEST, root)

    def test_repository_icon_passes(self):
        manifest = json.loads((ROOT / ".claude-plugin" / "plugin.json").read_text(encoding="utf-8"))
        self.assertEqual(build_plugin.icon_problems(manifest, ROOT), [])

    def test_square_png_in_range_passes(self):
        self.assertEqual(self.problems(png(512, 512)), [])
        self.assertEqual(self.problems(png(2048, 2048)), [])

    def test_missing_field(self):
        self.assertIn("no 'icon' field", self.problems(png(1024, 1024), {"name": "x"})[0])

    def test_missing_file(self):
        self.assertIn("not found", self.problems(None)[0])

    def test_not_png(self):
        self.assertIn("not a PNG", self.problems(b"\xff\xd8\xff" + bytes(40))[0])

    def test_truncated_png(self):
        self.assertIn("not a PNG", self.problems(build_plugin.PNG_SIGNATURE + b"\x00\x00")[0])

    def test_not_square(self):
        self.assertTrue(any("not square" in p for p in self.problems(png(1024, 768))))

    def test_too_small_and_too_large(self):
        self.assertTrue(any("outside" in p for p in self.problems(png(256, 256))))
        self.assertTrue(any("outside" in p for p in self.problems(png(4096, 4096))))

    def test_two_megabytes_or_more(self):
        data = png(1024, 1024) + bytes(2 * 1024 * 1024)
        self.assertTrue(any("under 2 MB" in p for p in self.problems(data)))


if __name__ == "__main__":
    unittest.main()

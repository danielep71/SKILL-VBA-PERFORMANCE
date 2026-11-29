"""Tests for tools/check_release.py and the reproducible tools/build_plugin.py.

Run: python -m unittest discover -s tests
"""
import datetime as dt
import hashlib
import importlib.util
import json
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


if __name__ == "__main__":
    unittest.main()

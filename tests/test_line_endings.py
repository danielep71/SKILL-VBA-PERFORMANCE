"""Tests for how exported VBA is stored: the bytes in Git are the bytes installed.

The plugin directory refuses a repository whose .gitattributes converts line
endings on checkout (a `text`, `eol=` or `crlf` rule other than the common
`* text=auto eol=lf`), because the installed files could then differ from
the validated ones. The VBA sources therefore carry CRLF in the repository
itself and are marked `-text`.

Run: python -m unittest discover -s tests
"""
import subprocess
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
ALLOWED_RULE = "* text=auto eol=lf"
VBA_PATTERNS = ("*.bas", "*.cls", "*.frm")


def git(*args: str) -> str:
    return subprocess.run(["git", *args], cwd=ROOT, check=True,
                          capture_output=True, text=True).stdout


def rule_problems(text: str) -> list[str]:
    """Rules that convert line endings, other than the one allowed rule."""
    problems = []
    for number, raw in enumerate(text.splitlines(), 1):
        line = raw.strip()
        if not line or line.startswith("#") or line == ALLOWED_RULE:
            continue
        attrs = line.split()[1:]
        for attr in attrs:
            if attr in ("text", "crlf") or attr.startswith(("text=", "eol=")):
                problems.append(f"line {number}: {line}")
                break
    return problems


class GitattributesRules(unittest.TestCase):
    def test_no_rule_converts_line_endings(self):
        text = (ROOT / ".gitattributes").read_text(encoding="utf-8")
        self.assertEqual([], rule_problems(text))

    def test_the_allowed_rule_is_kept(self):
        text = (ROOT / ".gitattributes").read_text(encoding="utf-8")
        self.assertIn(ALLOWED_RULE, [ln.strip() for ln in text.splitlines()])

    def test_detects_a_converting_rule(self):
        for bad in ("*.bas text eol=crlf", "*.bas eol=crlf", "*.bas crlf",
                    "*.bas text", "*.bas text=auto", "* text=auto eol=crlf"):
            with self.subTest(rule=bad):
                self.assertEqual(1, len(rule_problems(bad)))

    def test_accepts_rules_that_do_not_convert(self):
        for good in ("* text=auto eol=lf", "*.bas -text", "*.frx binary",
                     "# *.bas text eol=crlf", ""):
            with self.subTest(rule=good):
                self.assertEqual([], rule_problems(good))


class VbaSourcesAreStoredWithCrlf(unittest.TestCase):
    def listing(self) -> list[tuple[str, str, str, str]]:
        rows = []
        for line in git("ls-files", "--eol", "--", *VBA_PATTERNS).splitlines():
            info, _, path = line.partition("\t")
            index, tree, attr = info.split()[:3]
            rows.append((path, index, tree, attr))
        return rows

    def test_there_are_vba_sources(self):
        self.assertTrue(self.listing())

    def test_index_holds_crlf_and_no_conversion_applies(self):
        for path, index, _, attr in self.listing():
            with self.subTest(path=path):
                self.assertEqual("i/crlf", index)
                self.assertEqual("attr/-text", attr)

    def test_files_on_disk_are_crlf_only(self):
        for path, _, _, _ in self.listing():
            with self.subTest(path=path):
                data = (ROOT / path).read_bytes()
                self.assertNotIn(b"\n", data.replace(b"\r\n", b""))
                self.assertNotIn(b"\r", data.replace(b"\r\n", b""))
                self.assertTrue(data.endswith(b"\r\n"))


if __name__ == "__main__":
    unittest.main()

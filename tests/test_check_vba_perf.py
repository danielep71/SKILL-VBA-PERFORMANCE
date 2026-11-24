"""Tests for skills/vba-performance/scripts/check_vba_perf.py.

Run: python -m unittest discover -s tests
"""
import contextlib
import io
import json
import sys
import tempfile
import unittest
from pathlib import Path

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "skills" / "vba-performance" / "scripts"))
import check_vba_perf as cvp  # noqa: E402


def scan(body: str, suffix: str = ".bas") -> list:
    text = 'Attribute VB_Name = "T"\r\nOption Explicit\r\n' + body.replace(
        "\n", "\r\n")
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / ("T" + suffix)
        path.write_bytes(text.encode("cp1252"))
        return cvp.check_file(path)


def rules(body: str) -> set:
    return {f.rule for f in scan(body)}


class SlowFixture(unittest.TestCase):
    def test_fixture_findings(self):
        found = {(f.line, f.rule) for f in
                 cvp.check_file(HERE / "fixtures" / "M_Slow.bas")}
        for expected in [(12, "PERF002"), (13, "PERF003"), (14, "PERF004"),
                         (15, "PERF005"), (16, "PERF007"), (16, "PERF012"),
                         (17, "PERF009"), (21, "PERF019"), (26, "PERF006"),
                         (28, "PERF022"), (32, "PERF013"), (5, "PERF014"),
                         (5, "PERF015"), (9, "PERF017"), (10, "PERF001"),
                         (12, "PERF021")]:
            self.assertIn(expected, found)

    def test_fast_procedure_is_clean(self):
        findings = cvp.check_file(HERE / "fixtures" / "M_Slow.bas")
        self.assertFalse([f for f in findings if f.procedure == "FastReport"])


class Rules(unittest.TestCase):
    def test_for_header_is_not_in_loop(self):
        self.assertNotIn("PERF002", rules(
            "Sub A()\nDim I As Long\nFor I = 1 To Cells(1, 1).Value\nNext I\n"
            "End Sub\n"))

    def test_do_condition_counts_as_loop(self):
        self.assertIn("PERF002", rules(
            "Sub A()\nDo While Cells(1, 1).Value <> \"\"\nLoop\nEnd Sub\n"))

    def test_outside_loop_no_perf002(self):
        self.assertNotIn("PERF002", rules(
            "Sub A()\nRange(\"A1\").Value = 1\nEnd Sub\n"))

    def test_strings_and_comments_ignored(self):
        self.assertEqual(set(), rules(
            "Sub A()\nDim I As Long, S As String\nFor I = 1 To 3\n"
            "S = \"Cells(1,1).Select\" ' Range(\"A1\").Select\nNext I\n"
            "End Sub\n"))

    def test_suppression(self):
        self.assertNotIn("PERF002", rules(
            "Sub A()\nDim I As Long\nFor I = 1 To 3\n"
            "Cells(I, 1).Value = I 'perf-ignore: PERF002\nNext I\nEnd Sub\n"))

    def test_line_continuation_and_colon(self):
        found = rules("Sub A()\nDim I As Long, S As String\n"
                      "For I = 1 To 3: S = S & _\n  \"x\": Next I\nEnd Sub\n")
        self.assertIn("PERF003", found)

    def test_nested_next_closes_two_loops(self):
        self.assertNotIn("PERF002", rules(
            "Sub A()\nDim I As Long, J As Long\nFor I = 1 To 2\n"
            "For J = 1 To 2\nNext J, I\nRange(\"A1\").Value = 1\nEnd Sub\n"))

    def test_restore_in_other_procedure_is_enough(self):
        body = ("Sub A()\nApplication.ScreenUpdating = False\nEnd Sub\n"
                "Sub B()\nApplication.ScreenUpdating = mOld\nEnd Sub\n")
        self.assertNotIn("PERF022", rules(body))

    def test_doevents_throttled(self):
        self.assertNotIn("PERF009", rules(
            "Sub A()\nDim I As Long\nFor I = 1 To 9\n"
            "If I Mod 100 = 0 Then DoEvents\nNext I\nEnd Sub\n"))

    def test_command_bar_delete_is_not_row_delete(self):
        self.assertNotIn("PERF005", rules(
            "Sub A()\nDim Ctl As Object\nFor Each Ctl In Bar.Controls\n"
            "Ctl.Delete\nNext Ctl\nEnd Sub\n"))

    def test_typed_declarations_clean(self):
        self.assertEqual(set(), rules(
            "Private mA As Long, mB As String\nSub A()\n"
            "Dim X As Long, Y() As Double, Z$\nEnd Sub\n"))

    def test_string_dollar_functions_clean(self):
        self.assertNotIn("PERF016", rules(
            "Sub A()\nDim I As Long, S As String\nFor I = 1 To 3\n"
            "S = VBA.Mid$(S, 1, 2) & CStr(I)\nNext I\nEnd Sub\n"))

    def test_whole_column_only_in_range_calls(self):
        for call in ('Range("A:A")', 'Columns("B:D")', 'Rows("1:5")',
                     'Sh.Range("$A:$C")'):
            self.assertIn("PERF012", rules(
                "Sub A()\nX = " + call + ".Address\nEnd Sub\n"), call)
        self.assertNotIn("PERF012", rules(
            "Sub A()\nDim V As Variant\nV = Array(\"fn\", \"dev:all\")\n"
            "Run \"ab:cd\"\nEnd Sub\n"))

    def test_whole_column_formatting_is_clean(self):
        for call in ('Columns("C:K").AutoFit', 'Rows("4:9").RowHeight = 15',
                     'Columns("A:J").ColumnWidth = 16',
                     'Sh.Columns("C:F").HorizontalAlignment = 1',
                     'Range("A:A").NumberFormat = "@"'):
            self.assertNotIn("PERF012", rules(
                "Sub A()\n" + call + "\nEnd Sub\n"), call)
        for call in ('X = Range("A:A").Value', 'Range("A:A").ClearContents',
                     'X = Range("A1", "C:C").Value',
                     'X = Range("A:A", "C:C").Value',
                     'Set R = Columns("B:B").Find(1)'):
            self.assertIn("PERF012", rules(
                "Sub A()\n" + call + "\nEnd Sub\n"), call)

    def test_redim_preserve_geometric_growth_is_clean(self):
        head = "Sub A()\nDim I As Long, N As Long, B() As Long\nFor I = 1 To 9\n"
        tail = "\nNext I\nEnd Sub\n"
        for line in ("If N > UBound(B) Then ReDim Preserve B(1 To 2 * UBound(B))",
                     "ReDim Preserve B(1 To UBound(B) * 2)",
                     "If N > UBound(B) Then\nReDim Preserve B(0 To N * 2 - 1)\n"
                     "End If",
                     "If N > UBound(C) Then\nReDim Preserve B(1 To N * 1.5)\n"
                     "End If"):
            self.assertNotIn("PERF004", rules(head + line + tail), line)
        for line in ("ReDim Preserve B(1 To I)",
                     "If N > 0 Then ReDim Preserve B(1 To N + 1)",
                     "ReDim Preserve B(1 To N + 1000)",
                     "ReDim Preserve B(1 To 2 * I)",
                     "ReDim Preserve B(1 To UBound(B) + 2 * 1)",
                     "If N > UBound(B) Then\nN = 0\nElse\n"
                     "ReDim Preserve B(1 To N * 2)\nEnd If"):
            self.assertIn("PERF004", rules(head + line + tail), line)

    def test_concat_reset_must_run_every_pass_and_drop_the_value(self):
        head = "Sub A()\nDim I As Long, S As String\nFor I = 1 To 9\n"
        tail = "\nS = S & \"x\"\nNext I\nEnd Sub\n"
        for reset in ('S = Trim$(S)', 'If I = 1 Then\nS = ""\nEnd If',
                      'Select Case I\nCase 1: S = ""\nEnd Select',
                      'If I = 1 Then S = ""'):
            severity = {f.severity for f in scan(head + reset + tail)
                        if f.rule == "PERF003"}
            self.assertEqual({"HIGH"}, severity, reset)
        severity = {f.severity for f in scan(
            "Sub A()\nDim I As Long, S As String\nIf True Then\n"
            "For I = 1 To 9\nS = \"\"\nS = S & \"x\"\nNext I\nEnd If\n"
            "End Sub\n") if f.rule == "PERF003"}
        self.assertEqual({"LOW"}, severity)

    def test_form_controls_are_not_the_workbook(self):
        body = ("Sub A()\nDim I As Long\nFor I = 1 To 7\n"
                "Set Lbl.Font = F\nTxt.Value = I\nNext I\nEnd Sub\n")
        self.assertFalse({"PERF002", "PERF021"} & {
            f.rule for f in scan(body, ".frm")})
        self.assertIn("PERF002", {f.rule for f in scan(body)})
        self.assertTrue({"PERF002", "PERF021"} <= {f.rule for f in scan(
            "Sub A()\nDim I As Long\nFor I = 1 To 7\n"
            "Cells(I, 1).Value = I\nNext I\nEnd Sub\n", ".frm")})

    def test_concat_once_per_variable_per_loop(self):
        found = [f for f in scan(
            "Sub A()\nDim I As Long, J As Long, S As String, T As String\n"
            "For I = 1 To 9\nSelect Case I\nCase 1: S = S & \"a\"\n"
            "Case 2: S = S & \"b\"\nCase Else: T = T & \"c\"\nEnd Select\n"
            "Next I\nFor J = 1 To 9\nS = S & \"d\"\nNext J\nEnd Sub\n")
            if f.rule == "PERF003"]
        self.assertEqual([7, 9, 13], [f.line for f in found])

    def test_suppressed_append_does_not_hide_the_next(self):
        found = [f.line for f in scan(
            "Sub A()\nDim I As Long, S As String\nFor I = 1 To 9\n"
            "S = S & \"x\" 'perf-ignore: PERF003\nS = S & \"y\"\nNext I\n"
            "End Sub\n") if f.rule == "PERF003"]
        self.assertEqual([7], found)

    def test_concat_after_reset_in_same_pass_is_low(self):
        found = {f.line: f.severity for f in scan(
            "Sub A()\nDim I As Long, J As Long, D As String, S As String\n"
            "For I = 1 To 9\nD = \"\"\nD = D & \"x\"\nS = S & D\n"
            "Next I\nFor I = 1 To 9\nS = \"\"\nFor J = 1 To 9\n"
            "S = S & \"y\"\nNext J\nNext I\nEnd Sub\n")
            if f.rule == "PERF003"}
        self.assertEqual({7: "LOW", 8: "HIGH", 13: "HIGH"}, found)


class ExcelBenchmarkModules(unittest.TestCase):
    MODULES = HERE / "modules"
    SKILL_COPY = (HERE.parent / "skills" / "vba-performance" / "references"
                  / "M_PerfTimer.bas")

    def test_timer_copy_matches_the_skill(self):
        self.assertEqual(self.SKILL_COPY.read_bytes(),
                         (self.MODULES / "M_PerfTimer.bas").read_bytes(),
                         "tests/modules/M_PerfTimer.bas differs from the "
                         "skill copy: copy the skill file over it")

    def test_modules_are_crlf(self):
        for path in self.MODULES.glob("*.bas"):
            data = path.read_bytes()
            self.assertNotIn(b"\n", data.replace(b"\r\n", b""), path.name)
            self.assertTrue(data.endswith(b"\r\n"), path.name)

    def test_checker_flags_slow_not_fast(self):
        findings = cvp.check_file(self.MODULES / "M_PerfTimer_Test.bas")
        slow = {f.rule for f in findings if f.procedure == "M_PerfTest_Slow"}
        self.assertIn("PERF002", slow)
        self.assertFalse([f for f in findings
                          if f.procedure != "M_PerfTest_Slow"])


def run_cli(*args: str) -> tuple[int, str]:
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        code = cvp.main(list(args))
    return code, out.getvalue()


FIXTURE = str(HERE / "fixtures" / "M_Slow.bas")


class Categories(unittest.TestCase):
    WORKBOOK = {"PERF001", "PERF002", "PERF005", "PERF006", "PERF007",
                "PERF008", "PERF010", "PERF012", "PERF013", "PERF021",
                "PERF022"}

    def test_every_rule_has_one_known_category(self):
        self.assertEqual(set(cvp.RULES), set(cvp.CATEGORY))
        self.assertTrue(set(cvp.CATEGORY.values()) <= set(cvp.CATEGORIES))
        self.assertEqual(24, len(cvp.CATEGORY))

    def test_split_matches_the_documented_list(self):
        workbook = {r for r, c in cvp.CATEGORY.items() if c == "workbook"}
        self.assertEqual(self.WORKBOOK, workbook)
        self.assertEqual(13, sum(1 for c in cvp.CATEGORY.values()
                                 if c == "vba"))

    def test_findings_carry_their_rule_category(self):
        for f in cvp.check_file(Path(FIXTURE)):
            self.assertEqual(cvp.CATEGORY[f.rule], f.category)

    def test_json_filter(self):
        for category in cvp.CATEGORIES:
            code, out = run_cli(FIXTURE, "--json", "--category", category)
            findings = json.loads(out)
            self.assertTrue(findings)
            self.assertEqual({category}, {f["category"] for f in findings})

    def test_text_groups_workbook_then_vba_by_severity(self):
        _, out = run_cli(FIXTURE)
        self.assertLess(out.index("[workbook]"), out.index("[vba]"))
        rows = [line.split() for line in out.splitlines()
                if line.strip()[:1].isdigit() and "PERF" in line]
        order = [(cvp.CATEGORIES.index(cvp.CATEGORY[r[2]]),
                  -cvp.SEVERITIES.index(r[1]), int(r[0])) for r in rows]
        self.assertEqual(sorted(order), order)
        self.assertIn("workbook:", out)
        self.assertIn("vba:", out)

    def test_fail_on_counts_only_shown_findings(self):
        self.assertEqual(1, run_cli(FIXTURE, "--fail-on", "HIGH")[0])
        code, _ = run_cli(FIXTURE, "--category", "vba", "--min-severity",
                          "LOW", "--fail-on", "HIGH")
        self.assertEqual(1, code)   # PERF003 / PERF004 are vba HIGH
        body = ("Sub A()\nRange(\"A1\").Select\nEnd Sub\n")
        text = 'Attribute VB_Name = "T"\r\nOption Explicit\r\n' + \
            body.replace("\n", "\r\n")
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "T.bas"
            path.write_bytes(text.encode("cp1252"))
            self.assertEqual(0, run_cli(str(path), "--category", "vba",
                                        "--fail-on", "INFO")[0])
            self.assertEqual(1, run_cli(str(path), "--category", "workbook",
                                        "--fail-on", "INFO")[0])

    def test_list_rules_by_category(self):
        _, out = run_cli("--list-rules", "--category", "vba")
        listed = {line.split()[0] for line in out.splitlines()
                  if line.startswith("PERF")}
        self.assertEqual({r for r, c in cvp.CATEGORY.items() if c == "vba"},
                         listed)


if __name__ == "__main__":
    unittest.main()

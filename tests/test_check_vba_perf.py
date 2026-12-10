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
                         (15, "PERF005"), (16, "PERF007"),
                         (17, "PERF009"), (21, "PERF019"), (26, "PERF006"),
                         (28, "PERF022"), (32, "PERF013"), (5, "PERF014"),
                         (5, "PERF015"), (9, "PERF017"), (10, "PERF001"),
                         (12, "PERF021"), (18, "PERF016"), (18, "PERF020"),
                         (23, "PERF024"), (23, "PERF002")]:
            self.assertIn(expected, found)
        # A whole column passed to VLookup costs nothing extra (run I).
        self.assertNotIn((16, "PERF012"), found)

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
            "Sub A()\nDim I As Long\nFor I = 1 To N\n"
            "If I Mod 100 = 0 Then DoEvents\nNext I\nEnd Sub\n"))

    def test_command_bar_delete_is_not_row_delete(self):
        self.assertNotIn("PERF005", rules(
            "Sub A()\nDim Ctl As Object\nFor Each Ctl In Bar.Controls\n"
            "Ctl.Delete\nNext Ctl\nEnd Sub\n"))

    def test_typed_declarations_clean(self):
        self.assertEqual(set(), rules(
            "Private mA As Long, mB As String\nSub A()\n"
            "Dim X As Long, Y() As Double, Z$\nEnd Sub\n"))

    def test_integer_in_a_header_is_reported_once(self):
        found = [f for f in scan(
            "Public Function F(ByVal X As Integer) As Integer\nF = X\n"
            "End Function\n") if f.rule == "PERF015"]
        self.assertEqual([3], [f.line for f in found])

    def test_integer_parameter_or_return_type_alone_is_reported(self):
        self.assertIn("PERF015", rules(
            "Sub A(ByVal X As Integer)\nEnd Sub\n"))
        self.assertIn("PERF015", rules(
            "Function F() As Integer\nF = 1\nEnd Function\n"))

    def test_long_in_a_header_is_clean(self):
        self.assertNotIn("PERF015", rules(
            "Function F(ByVal X As Long) As Long\nF = X\nEnd Function\n"))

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
        head = ("Sub A()\nDim I As Long, N As Long, B() As Long\n"
                "For I = 1 To N\n")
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
        head = "Sub A()\nDim I As Long, S As String\nFor I = 1 To N\n"
        tail = "\nS = S & \"x\"\nNext I\nEnd Sub\n"
        for reset in ('S = Trim$(S)', 'If I = 1 Then\nS = ""\nEnd If',
                      'Select Case I\nCase 1: S = ""\nEnd Select',
                      'If I = 1 Then S = ""'):
            severity = {f.severity for f in scan(head + reset + tail)
                        if f.rule == "PERF003"}
            self.assertEqual({"HIGH"}, severity, reset)
        severity = {f.severity for f in scan(
            "Sub A()\nDim I As Long, S As String\nIf True Then\n"
            "For I = 1 To N\nS = \"\"\nS = S & \"x\"\nNext I\nEnd If\n"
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
            "For I = 1 To N\nSelect Case I\nCase 1: S = S & \"a\"\n"
            "Case 2: S = S & \"b\"\nCase Else: T = T & \"c\"\nEnd Select\n"
            "Next I\nFor J = 1 To N\nS = S & \"d\"\nNext J\nEnd Sub\n")
            if f.rule == "PERF003"]
        self.assertEqual([7, 9, 13], [f.line for f in found])

    def test_suppressed_append_does_not_hide_the_next(self):
        found = [f.line for f in scan(
            "Sub A()\nDim I As Long, S As String\nFor I = 1 To N\n"
            "S = S & \"x\" 'perf-ignore: PERF003\nS = S & \"y\"\nNext I\n"
            "End Sub\n") if f.rule == "PERF003"]
        self.assertEqual([7], found)

    def test_concat_after_reset_in_same_pass_is_low(self):
        found = {f.line: f.severity for f in scan(
            "Sub A()\nDim I As Long, J As Long, D As String, S As String\n"
            "For I = 1 To N\nD = \"\"\nD = D & \"x\"\nS = S & D\n"
            "Next I\nFor I = 1 To N\nS = \"\"\nFor J = 1 To N\n"
            "S = S & \"y\"\nNext J\nNext I\nEnd Sub\n")
            if f.rule == "PERF003"}
        self.assertEqual({7: "LOW", 8: "HIGH", 13: "HIGH"}, found)



def severity_of(body: str, rule: str) -> set:
    return {f.severity for f in scan(body) if f.rule == rule}


class ByValArrays(unittest.TestCase):
    CALLER = ("Sub Caller()\nDim I As Long, T As Double, A As Variant\n"
              "For I = 1 To N\nT = T + Callee(A)\nNext I\nEnd Sub\n")

    def test_reported_only_when_the_body_indexes(self):
        for body in ("X = V(1)", "X = UBound(V)", "X = LBound(V, 2)",
                     "V(1) = 0"):
            self.assertIn("PERF025", rules(
                "Function Callee(ByVal V As Variant) As Double\n" + body +
                "\nEnd Function\n"), body)
        for body in ("Other V", "X = V", "If IsArray(V) Then X = 1",
                     "Set O = V", "X = Other(V)"):
            self.assertNotIn("PERF025", rules(
                "Function Callee(ByVal V As Variant) As Double\n" + body +
                "\nEnd Function\n"), body)

    def test_typed_byref_and_array_parameters_are_clean(self):
        for header in ("ByVal V As Long", "ByRef V As Variant", "V As Variant",
                       "V() As Variant", "ByVal V$"):
            self.assertNotIn("PERF025", rules(
                "Function Callee(" + header + ") As Double\nX = V(1)\n"
                "End Function\n"), header)
        self.assertIn("PERF025", rules(
            "Sub Callee(ByVal N As Long, Optional ByVal V = Empty)\n"
            "X = V(1)\nEnd Sub\n"))

    def test_high_when_walked_or_2d_and_called_in_a_loop(self):
        for body in ("For J = 1 To UBound(V)\nT = T + V(J)\nNext J",
                     "For J = LBound(V, 1) To UBound(V, 1)\nT = T + V(J, 1)\n"
                     "Next J",
                     "T = V(1, 2)"):
            self.assertEqual({"HIGH"}, severity_of(
                "Function Callee(ByVal V As Variant) As Double\n" + body +
                "\nEnd Function\n" + self.CALLER, "PERF025"), body)

    def test_low_for_a_tuple_or_no_call_in_a_loop(self):
        tuple_read = ("Function Callee(ByVal V As Variant) As Double\n"
                      "Callee = V(0) + V(1)\nEnd Function\n")
        self.assertEqual({"LOW"}, severity_of(tuple_read + self.CALLER,
                                              "PERF025"))
        walked = ("Function Callee(ByVal V As Variant) As Double\n"
                  "Dim J As Long\nFor J = 1 To UBound(V)\n"
                  "Callee = Callee + V(J)\nNext J\nEnd Function\n")
        self.assertEqual({"LOW"}, severity_of(
            walked + "Sub Caller()\nT = Callee(A)\nEnd Sub\n", "PERF025"))
        self.assertEqual({"LOW"}, severity_of(walked, "PERF025"))


class SmallLoops(unittest.TestCase):
    BODY = "Cells(K, 1).Value = 1"

    def loop(self, header: str, inner: str = "") -> set:
        nested = f"{inner}\n{self.BODY}\nNext\n" if inner else ""
        body = nested or self.BODY + "\n"
        return severity_of(f"Sub A()\n{header}\n{body}Next\nEnd Sub\n",
                           "PERF002")

    def test_small_fixed_loops_lower_one_level(self):
        for header in ("For K = 1 To 2", "For K = 10 To 1 Step -1",
                       'For Each X In Array("a", "b")',
                       "For Each X In VBA.Array(1, 2, 3)"):
            self.assertEqual({"MEDIUM"}, self.loop(header), header)
        self.assertEqual({"MEDIUM"}, self.loop("For K = 1 To 2",
                                               'For Each X In Array("a")'))

    def test_large_variable_or_nested_loops_keep_their_level(self):
        for header in ("For K = 1 To 1000", "For K = 1 To N",
                       "For K = 1 To 11", "For Each X In Items",
                       "For K = 0 To 20 Step 1"):
            self.assertEqual({"HIGH"}, self.loop(header), header)
        for outer, inner in (("For R = 1 To N", "For K = 1 To 2"),
                             ("For K = 1 To 2", "For R = 1 To N")):
            self.assertEqual({"HIGH"}, self.loop(outer, inner), outer)

    def test_medium_and_low_rules_lower_too(self):
        self.assertEqual({"MEDIUM"}, severity_of(
            "Sub A()\nFor K = 1 To 3\nDoEvents\nNext K\nEnd Sub\n",
            "PERF009"))
        self.assertEqual({"MEDIUM"}, severity_of(
            "Sub A()\nFor K = 1 To 3\nDebug.Print K\nNext K\nEnd Sub\n",
            "PERF020"))
        self.assertEqual({"LOW"}, severity_of(
            "Sub A()\nFor K = 1 To 3\nReDim Preserve A(K)\nNext K\nEnd Sub\n",
            "PERF004"))
        self.assertEqual({"INFO"}, severity_of(
            "Sub A()\nFor K = 1 To 3\nX = IIf(K > 1, 1, 2)\nNext K\n"
            "End Sub\n", "PERF018"))
        self.assertEqual({"LOW"}, severity_of(
            "Sub A()\nFor K = 1 To 3\nCells(K, 1).Value = 1\nNext K\n"
            "End Sub\n", "PERF021"))

    def test_rules_without_a_positive_case_fire_in_a_loop(self):
        loop = "Sub A()\nFor I = 1 To N\n{}\nNext I\nEnd Sub\n"
        for rule, line in [("PERF008", 'X = Evaluate("A1")'),
                           ("PERF010", "Calculate"),
                           ("PERF011", 'Set D = CreateObject("Scripting.Dictionary")'),
                           ("PERF018", "X = IIf(I > 1, 1, 2)")]:
            self.assertIn(rule, rules(loop.format(line)), rule)
        self.assertIn("PERF023", rules(
            "Sub A()\nFor I = 1 To N\nFor J = 1 To N\nFor K = 1 To N\n"
            "X = 1\nNext K\nNext J\nNext I\nEnd Sub\n"))

    def test_clipboard_with_destination_and_volatile_false_are_not_flagged(self):
        self.assertNotIn("PERF006", rules("Sub A()\nR.Copy Destination:=D\nEnd Sub\n"))
        self.assertNotIn("PERF013", rules(
            "Function F()\nApplication.Volatile False\nEnd Function\n"))
        self.assertNotIn("PERF013", rules(
            "Function F()\nApplication.Volatile (False)\nEnd Function\n"))

    def test_select_in_small_loop_keeps_high(self):
        self.assertEqual({"HIGH"}, severity_of(
            "Sub A()\nFor K = 1 To 2\nRange(\"A1\").Select\nNext K\n"
            "End Sub\n", "PERF001"))


class MeasuredSeverities(unittest.TestCase):
    """Severities and hints set from the measurement runs (#49)."""
    LOOP = "Sub A()\nDim I As Long\nFor I = 1 To N\n{}\nNext I\nEnd Sub\n"

    # rule, severity, flagged line in a large loop, the same need met in a
    # form that is not flagged
    CASES = [
        ("PERF004", "MEDIUM", "ReDim Preserve A(I)",
         "ReDim Preserve A(1 To 2 * UBound(A))"),
        ("PERF008", "HIGH", 'X = Evaluate("A1*2")', "X = Rate * 2"),
        ("PERF009", "HIGH", "DoEvents", "If I Mod 1000 = 0 Then DoEvents"),
        ("PERF019", "HIGH", "X = Col(I)", "X = Col(Key)"),
        ("PERF020", "HIGH", "Debug.Print I", "Total = Total + I"),
    ]

    def test_in_loop_severities(self):
        for rule, severity, flagged, clean in self.CASES:
            body = self.LOOP.format(flagged)
            if rule == "PERF019":
                body = body.replace("To N", "To Col.Count")
            self.assertEqual({severity}, severity_of(body, rule), rule)
            self.assertNotIn(rule, rules(self.LOOP.format(clean)
                                         .replace("To N", "To Col.Count")),
                             rule)

    def test_perf006_low_outside_loops_high_inside(self):
        self.assertEqual({"LOW"}, severity_of(
            'Sub A()\nRange("A1:B2").Copy\nEnd Sub\n', "PERF006"))
        self.assertEqual({"HIGH"}, severity_of(
            self.LOOP.format('Range("A1:B2").Copy'), "PERF006"))
        self.assertNotIn("PERF006", rules(
            'Sub A()\nRange("A1:B2").Copy Destination:=Range("D1")\n'
            "End Sub\n"))

    def test_perf013_high(self):
        self.assertEqual({"HIGH"}, severity_of(
            "Function F(ByVal X As Double) As Double\nApplication.Volatile\n"
            "F = X\nEnd Function\n", "PERF013"))
        self.assertNotIn("PERF013", rules(
            "Function F(ByVal X As Double) As Double\nF = X\nEnd Function\n"))

    def test_changed_hints_cite_their_run(self):
        for rule in ("PERF002", "PERF003", "PERF004", "PERF006", "PERF007",
                     "PERF008", "PERF009", "PERF010", "PERF013", "PERF017",
                     "PERF018", "PERF019", "PERF020", "PERF021"):
            self.assertRegex(cvp.RULES[rule][1], r"\bruns? [A-M]\b", rule)


class NoFindingCases(unittest.TestCase):
    """No-finding cases and wider coverage from the measurement runs (#49)."""

    @staticmethod
    def loop(body: str, header: str = "For I = 1 To N",
             footer: str = "Next I", head: str = "") -> str:
        return f"Sub A()\n{head}{header}\n{body}\n{footer}\nEnd Sub\n"

    def test_perf003_buffer_growth(self):
        self.assertNotIn("PERF003", rules(self.loop(
            "Buf = Buf & Space$(Len(Buf))", "Do While Len(Buf) < Need",
            "Loop")))
        self.assertNotIn("PERF003", rules(self.loop(
            "Buf = Buf & Space$(Cap)\nCap = Cap * 2", "Do While Cap < Need",
            "Loop")))
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "Buf = Buf & Space$(Cap)"), "PERF003"))
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "Buf = Buf & Space$(Cap)\nCap = Cap + 1"), "PERF003"))
        for growth in ("Cap = Cap * 1", "Cap = 0.5 * Cap", "Cap = Cap * 0",
                       "Cap = Cap * 2 - Cap", "Cap = Cap * 1.0"):
            self.assertEqual({"HIGH"}, severity_of(self.loop(
                f"Buf = Buf & Space$(Cap)\n{growth}"), "PERF003"), growth)
        self.assertNotIn("PERF003", rules(self.loop(
            "Buf = Buf & Space$(Cap)\nCap = Cap * 1.5")))
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "Cap = 100\nBuf = Buf & Space$(Cap)\nCap = Cap * 2"), "PERF003"))
        for size in ("Len(Buf) \\ Len(Buf)", "Len(Buf) - Len(Buf) + 1",
                     "Len(Other)"):
            self.assertEqual({"HIGH"}, severity_of(self.loop(
                f"Buf = Buf & Space$({size})"), "PERF003"), size)
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            'S = S & "x"'), "PERF003"))

    def test_perf004_capacity_check(self):
        for body in ("If K > Cap Then\nCap = Cap * 2\n"
                     "ReDim Preserve A(1 To Cap)\nEnd If\nA(K) = I",
                     "If K = Cap Then Cap = Cap + 1000: ReDim Preserve A(Cap)",
                     "If K = Cap Then Cap = 2 * Cap: ReDim Preserve A(Cap)"):
            self.assertNotIn("PERF004", rules(self.loop(body)), body)
        for body in ("If K = Cap Then Cap = Cap + 1: ReDim Preserve A(Cap)",
                     "If K = Cap Then Cap = Cap * 1: ReDim Preserve A(Cap)",
                     "If K = Cap Then Cap = Cap * 0.5: ReDim Preserve A(Cap)",
                     "If I > 0 Then\nCap = Cap + 1000\nReDim Preserve A(Cap)\n"
                     "End If",
                     "If I > 0 Then Cap = Cap * 2: ReDim Preserve A(Cap)",
                     "If K > Cap Then\nCap = Cap * 2\nEnd If\n"
                     "If Flag Then ReDim Preserve A(Cap)",
                     "If K > Cap Then\nCap = Cap * 2\nElse\n"
                     "ReDim Preserve A(Cap)\nEnd If",
                     "Cap = 16\nIf K > Cap Then Cap = Cap * 2: "
                     "ReDim Preserve A(Cap)",
                     "If K > Cap Then Cap = Cap * 2: ReDim Preserve A(Cap)\n"
                     "Cap = 16",
                     "If K > Cap Then Cap = Cap * 2\nReDim Preserve A(Cap)",
                     "ReDim Preserve A(I)"):
            self.assertEqual({"MEDIUM"}, severity_of(self.loop(body),
                                                     "PERF004"), body)

    def test_perf009_throttled_blocks(self):
        for body in ("If I Mod 1000 = 0 Then\nDoEvents\nEnd If",
                     "If GetInputState() Then DoEvents",
                     "If Timer - Last > 0.1 Then\nDoEvents\nLast = Timer\n"
                     "End If"):
            self.assertNotIn("PERF009", rules(self.loop(body)), body)
        for body in ("If I Mod 1000 = 0 Then\nX = 1\nElse\nDoEvents\n"
                     "End If", "DoEvents"):
            self.assertEqual({"HIGH"}, severity_of(self.loop(body),
                                                   "PERF009"), body)

    def test_perf012_worksheet_function_argument(self):
        for line in ('X = Application.Match(K, Range("A:A"), 0)',
                     'X = WorksheetFunction.CountIf(Ws.Range("A:A"), K)',
                     'X = Application.WorksheetFunction.Sum(Columns("B:B"))'):
            self.assertNotIn("PERF012", rules(
                f"Sub A()\n{line}\nEnd Sub\n"), line)
        for line in ('Data = Range("A:A").Value2',
                     'Set C = Range("A:A").Find(K)',
                     'X = Application.Match(K, Range("A:A").Value2, 0)'):
            self.assertIn("PERF012", rules(f"Sub A()\n{line}\nEnd Sub\n"),
                          line)

    def test_perf020_inside_conditional_compilation(self):
        self.assertNotIn("PERF020", rules(self.loop(
            "#If DEBUG_MODE Then\nDebug.Print I\n#End If")))
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "#If DEBUG_MODE Then\nX = 1\n#End If\nDebug.Print I"),
            "PERF020"))

    def test_perf007_any_worksheet_function(self):
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            "X = WorksheetFunction.Min(A, B)"), "PERF007"))
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "X = WorksheetFunction.VLookup(K, T, 2, False)"), "PERF007"))
        self.assertNotIn("PERF007", rules(
            "Sub A()\nX = WorksheetFunction.Min(A, B)\nEnd Sub\n"))

    def test_perf018_choose_and_switch(self):
        for line in ("X = Choose(I, 1, 2)", "X = Switch(I = 1, 1, True, 2)"):
            self.assertEqual({"LOW"}, severity_of(self.loop(line),
                                                  "PERF018"), line)
        self.assertNotIn("PERF018", rules(self.loop("X = MySwitch(I)")))

    def test_perf011_by_object(self):
        for line, severity in (
                ('Set D = CreateObject("Scripting.Dictionary")', "HIGH"),
                ('Set R = CreateObject("VBScript.RegExp")', "MEDIUM"),
                ("Set F = New FileSystemObject", "MEDIUM"),
                ("Set C = New cItem", "LOW")):
            self.assertEqual({severity}, severity_of(self.loop(line),
                                                     "PERF011"), line)
        self.assertNotIn("PERF011", rules(self.loop(
            "Set Col = New Collection")))

    def test_perf024_by_condition(self):
        for header, severity in (
                ("Do While I <= Ws.UsedRange.Rows.Count", "HIGH"),
                ("Do While I < Ws.Cells(Ws.Rows.Count, 1).End(xlUp).Row",
                 "HIGH"),
                ("Do While I < D.Count", "MEDIUM"),
                ("Do While I < X.Count", "LOW")):
            body = self.loop("I = I + 1", header, "Loop",
                             "Dim D As Object\n")
            self.assertEqual({severity}, severity_of(body, "PERF024"),
                             header)
        for header in ("Do While I < C.Count", "Do While I < UBound(A)",
                       "Do While I <= Len(S)",
                       'Do While Cells(I, 1).Value <> ""'):
            body = self.loop("I = I + 1", header, "Loop",
                             "Dim C As Collection\n")
            self.assertNotIn("PERF024", rules(body), header)
        self.assertIn("PERF002", rules(self.loop(
            "I = I + 1", 'Do While Cells(I, 1).Value <> ""', "Loop")))

    def test_perf002_used_range(self):
        self.assertEqual({"HIGH"}, severity_of(self.loop(
            "X = Ws.UsedRange.Rows.Count"), "PERF002"))
        self.assertIn("PERF002", {f.rule for f in scan(self.loop(
            "X = Ws.UsedRange.Rows.Count"), ".frm")})
        self.assertNotIn("PERF002", rules(
            "Sub A()\nX = Ws.UsedRange.Rows.Count\nEnd Sub\n"))


class LoopCostRules(unittest.TestCase):
    """New rules for costs paid on every loop pass (#50)."""

    @staticmethod
    def loop(body: str, head: str = "", header: str = "For I = 1 To N",
             footer: str = "Next I", module: str = "") -> str:
        return (f"{module}Sub A()\n{head}{header}\n{body}\n{footer}\n"
                "End Sub\n")

    def test_perf026_late_bound_member_in_loop(self):
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            "D.Add I, I", "Dim D As Object\n"), "PERF026"))
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            "X = Obj.Value", module="Private Obj As Object\n"), "PERF026"))
        for head in ("Dim D As Scripting.Dictionary\n", "Dim D As cItem\n",
                     "Dim D As Variant\n", ""):
            self.assertNotIn("PERF026", rules(self.loop("D.Add I, I", head)),
                             head)
        self.assertNotIn("PERF026", rules(
            "Sub A()\nDim D As Object\nD.Add 1, 1\nEnd Sub\n"))
        # A member of the With receiver.
        with_d = ("Sub A()\nDim D As Object\nWith D\nFor I = 1 To N\n"
                  ".Add I, I\nNext I\nEnd With\nEnd Sub\n")
        self.assertEqual({"MEDIUM"}, severity_of(with_d, "PERF026"))
        self.assertNotIn("PERF026", rules(with_d.replace(
            "D As Object", "D As Collection")))
        # A condition read on each pass; Count there is PERF024's.
        found = scan("Sub A()\nDim Rs As Object\nDo While Not Rs.EOF\n"
                     "Rs.MoveNext\nLoop\nEnd Sub\n")
        self.assertEqual([5, 6], sorted(f.line for f in found
                                        if f.rule == "PERF026"))
        found = rules("Sub A()\nDim D As Object\nDo While I < D.Count\n"
                      "I = I + 1\nLoop\nEnd Sub\n")
        self.assertIn("PERF024", found)
        self.assertNotIn("PERF026", found)
        # .Count of a With receiver is PERF024's too.
        with_count = ("Sub A()\nDim D As Object\nWith D\n"
                      "Do While I < .Count\nI = I + 1\nLoop\nEnd With\n"
                      "End Sub\n")
        self.assertEqual({"MEDIUM"}, severity_of(with_count, "PERF024"))
        self.assertNotIn("PERF026", rules(with_count))

    DECLARE = ('Private Declare PtrSafe Function GetTickCount Lib "kernel32" '
               "() As Long\nPrivate Declare PtrSafe Sub Sleep Lib "
               '"kernel32" (ByVal Ms As Long)\n')

    def test_perf027_api_call_in_loop(self):
        self.assertEqual({"LOW"}, severity_of(self.loop(
            "T = GetTickCount()", module=self.DECLARE), "PERF027"))
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            "Sleep 10", module=self.DECLARE), "PERF027"))
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            "DoEvents", header="Do While GetTickCount() < T", footer="Loop",
            module=self.DECLARE), "PERF027"))
        self.assertNotIn("PERF027", rules(
            self.DECLARE + "Sub A()\nT = GetTickCount()\nEnd Sub\n"))
        self.assertNotIn("PERF027", rules(self.loop("T = GetTickCount()")))

    def test_perf028_join_of_a_growing_array_or_membership(self):
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            'Parts(I) = X\nS = Join(Parts, ",")'), "PERF028"))
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            'F = InStr(Join(Keys, "|"), K) > 0'), "PERF028"))
        self.assertNotIn("PERF028", rules(self.loop(
            'For J = 1 To 8\nFields(J) = X\nNext J\n'
            'Lines(I) = Join(Fields, ",")')))
        self.assertNotIn("PERF028", rules(
            'Sub A()\nS = Join(Parts, ",")\nEnd Sub\n'))
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            'N = N + 1\nParts(N) = X\nS = Join(Parts, ",")',
            header="Do While N < M", footer="Loop"), "PERF028"))
        # Fields rebuilt on each row by an inner loop that steps N.
        self.assertNotIn("PERF028", rules(self.loop(
            "N = 0\nDo While N < 8\nN = N + 1\nFields(N) = X\nLoop\n"
            'Lines(I) = Join(Fields, ",")')))
        # A reset only under a condition does not bound the index.
        for reset in ("If Restart Then N = 0", "If Restart Then\nN = 0\nEnd If",
                      "N = N + 2\nN = N - 1"):
            self.assertEqual({"MEDIUM"}, severity_of(self.loop(
                f'{reset}\nN = N + 1\nParts(N) = X\nS = Join(Parts, ",")'),
                "PERF028"), reset)

    def test_perf029_interval_and_format_functions(self):
        for line in ('K = Format$(D, "yyyy-mm-dd")',
                     'If DateDiff("d", A, B) = 0 Then N = N + 1',
                     'W = DatePart("w", D, vbMonday)', 'S = Format(X, "0.00")'):
            self.assertEqual({"LOW"}, severity_of(self.loop(line),
                                                  "PERF029"), line)
        for line in ("If A = B Then N = N + 1", "W = Weekday(D, vbMonday)",
                     "F = Rng.NumberFormat"):
            self.assertNotIn("PERF029", rules(self.loop(line)), line)

    def test_perf030_status_bar_in_loop(self):
        self.assertEqual({"MEDIUM"}, severity_of(self.loop(
            'Application.StatusBar = "Row " & I'), "PERF030"))
        # The value shown is not a throttle.
        for line in ("Application.StatusBar = Timer",
                     "Application.StatusBar = I Mod 1000",
                     "If I Mod 1000 = 0 Then X = I Else "
                     "Application.StatusBar = I",
                     "If I Mod 1000 = 0 Then X = I: Y = 2 Else "
                     "Application.StatusBar = I"):
            self.assertEqual({"MEDIUM"}, severity_of(self.loop(line),
                                                     "PERF030"), line)
        for body in ('If I Mod 1000 = 0 Then Application.StatusBar = I',
                     "If Timer - Last > 0.2 Then\nApplication.StatusBar = I\n"
                     "Last = Timer\nEnd If",
                     "Application.StatusBar = False"):
            self.assertNotIn("PERF030", rules(self.loop(body)), body)

    def test_perf031_adodb_utf8_read_text(self):
        body = ('Sub A()\nSet S = CreateObject("ADODB.Stream")\n'
                'S.Charset = "utf-8"\nS.Open\nS.LoadFromFile P\n'
                "T = S.ReadText\nEnd Sub\n")
        self.assertEqual({"LOW"}, severity_of(body, "PERF031"))
        self.assertNotIn("PERF031", rules(body.replace('"utf-8"',
                                                        '"windows-1252"')))
        self.assertNotIn("PERF031", rules(body.replace(
            "T = S.ReadText", "T = Other.ReadText")))
        self.assertEqual({"LOW"}, severity_of(body.replace(
            'S.Charset = "utf-8"', 'With S\n.Charset = "utf-8"\nEnd With'),
            "PERF031"))
        # A With block names its own stream; a stream of the same name in
        # another procedure is another stream; the last Charset wins.
        two = ('Sub A()\nWith U\n.Charset = "utf-8"\nEnd With\n'
               'W.Charset = "windows-1252"\nT = W.ReadText\nEnd Sub\n'
               'Sub B()\nT = S.ReadText\nEnd Sub\n')
        self.assertNotIn("PERF031", rules(two))
        self.assertEqual([8], [f.line for f in scan(body + two.replace(
            "Sub A()", "Sub C()")) if f.rule == "PERF031"])
        self.assertNotIn("PERF031", rules(body.replace(
            "S.Open", 'S.Open\nS.Charset = "windows-1252"')))
        # Text inside a string is not a Charset assignment.
        self.assertEqual({"LOW"}, severity_of(body.replace(
            "S.Open", 'S.Open\nDebug.Print "S.Charset = ""windows-1252"""'),
            "PERF031"))
        self.assertNotIn("PERF031", rules(body.replace(
            'S.Charset = "utf-8"', 'Debug.Print "S.Charset = ""utf-8"""')))
        module = ('Dim S As Object\nSub A()\nS.Charset = "utf-8"\nEnd Sub\n'
                  "Sub B()\nT = S.ReadText\nEnd Sub\n")
        self.assertEqual({"LOW"}, severity_of(module, "PERF031"))
        # A With block on a module-level stream is that stream.
        with_s = module.replace('S.Charset = "utf-8"',
                                'With S\n.Charset = "utf-8"\nEnd With')
        self.assertEqual({"LOW"}, severity_of(with_s, "PERF031"))
        self.assertNotIn("PERF031", rules(module.replace(
            'S.Charset = "utf-8"', 'S.Charset = "utf-8"\nWith S\n'
            '.Charset = "windows-1252"\nEnd With')))

    def test_perf003_plus_on_text(self):
        for head, line in (("Dim S As String\n", "S = S + X"),
                           ("", 'S = S + "x"'),
                           ("Dim S As Variant\n", "S = S + Chr$(10)")):
            self.assertEqual({"HIGH"}, severity_of(self.loop(line, head),
                                                   "PERF003"), line)
        for head, line in (("Dim T As Double\n", "T = T + X"),
                           ("", "T = T + X"),
                           ("", "T = T + CDbl(Mid$(L, 5, 3))"),
                           ("", 'T = T + Len("x")'),
                           ("", 'T = T + InStr(S, ",")'),
                           ("Dim T As Long\n", 'T = T + Len("x")')):
            self.assertNotIn("PERF003", rules(self.loop(line, head)), line)


def scan_raw(text: str) -> list:
    """Findings for a module written as given (no Option Explicit added)."""
    with tempfile.TemporaryDirectory() as folder:
        path = Path(folder) / "T.bas"
        path.write_bytes(text.replace("\n", "\r\n").encode("cp1252"))
        return cvp.check_file(path)


class DeclarationRules(unittest.TestCase):
    """Correctness and declaration rules (#50, second part)."""

    DECLARE = ('Private Declare{safe} Function GetWindowTextW Lib "user32" '
               "(ByVal {name} As {kind}, ByVal lpString As LongPtr, "
               "ByVal cch As Long) As Long\n")

    def declare(self, safe=" PtrSafe", name="hWnd", kind="LongPtr"):
        return self.DECLARE.format(safe=safe, name=name, kind=kind)

    def test_perf032_declare_without_ptrsafe(self):
        self.assertEqual({"HIGH"}, severity_of(self.declare(""), "PERF032"))
        self.assertNotIn("PERF032", rules(self.declare()))
        # The pre-VBA7 branch keeps the old Declare.
        for cond in ("#If VBA7 Then\n{new}#Else\n{old}#End If\n",
                     "#If Win64 Then\n{new}#Else\n{old}#End If\n",
                     "#If Not VBA7 Then\n{old}#Else\n{new}#End If\n",
                     "#If Mac Then\n#ElseIf VBA7 Then\n{new}#Else\n{old}"
                     "#End If\n"):
            body = cond.format(new=self.declare(), old=self.declare(""))
            self.assertNotIn("PERF032", rules(body), body)
        self.assertEqual({"HIGH"}, severity_of(
            "#If Mac Then\n#Else\n" + self.declare("") + "#End If\n",
            "PERF032"))
        # The #Else of a compound condition may run on 64-bit Windows.
        self.assertEqual({"MEDIUM"}, severity_of(
            "#If VBA7 And Mac Then\n#Else\n" + self.declare(kind="Long")
            + "#End If\n", "PERF032"))
        self.assertNotIn("PERF032", rules(
            "#If VBA7 And Win64 Then\n" + self.declare() + "#Else\n"
            + self.declare(kind="Long") + "#End If\n"))

    def test_perf032_handle_typed_long(self):
        for name in ("hWnd", "hProcess", "lpBuffer", "pData", "FileHandle"):
            self.assertEqual({"MEDIUM"}, severity_of(
                self.declare(name=name, kind="Long"), "PERF032"), name)
        for name in ("cch", "dwFlags", "bInheritHandles", "nSize"):
            self.assertNotIn("PERF032", rules(
                self.declare(name=name, kind="Long")), name)
        self.assertNotIn("PERF032", rules(
            self.declare().replace("ByVal cch As Long",
                                   "ByRef lpExitCode As Long")))
        # Long is right in the 32-bit branch of #If Win64.
        self.assertNotIn("PERF032", rules(
            "#If Win64 Then\n" + self.declare() + "#Else\n"
            + self.declare(kind="Long") + "#End If\n"))

    COPY = ('Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias '
            '"RtlMoveMemory" (Destination As Any, Source As Any, '
            "ByVal Length As LongPtr)\n")

    def test_perf033_copymemory_32bit_size_or_offset(self):
        for line in ("CopyMemory A, B, 4", "Call CopyMemory(A, B, 4&)",
                     "CopyMemory ByVal VarPtr(X) + 8, Y, LenB(Y)",
                     "If F Then CopyMemory P, ByVal ObjPtr(O) + 4, LenB(P)",
                     "If F Then X = 1 Else CopyMemory A, B, 4"):
            self.assertEqual({"MEDIUM"}, severity_of(
                self.COPY + f"Sub A()\n{line}\nEnd Sub\n", "PERF033"), line)
        for line in ("CopyMemory A(1), B(1), 3 * LenB(B(1))",
                     "CopyMemory ByVal VarPtr(A(1)) + 8, B, 8",
                     "CopyMemory A, B, 40", "Other A, B, 4"):
            self.assertNotIn("PERF033", rules(
                self.COPY + f"Sub A()\n{line}\nEnd Sub\n"), line)
        alias = self.COPY.replace("Sub CopyMemory", "Sub Cpy")
        self.assertIn("PERF033", rules(alias + "Sub A()\nCpy A, B, 4\n"
                                       "End Sub\n"))

    def test_perf034_end_with_state_off(self):
        body = ("Sub A()\nApplication.EnableEvents = False\n"
                "If Bad Then End\nApplication.EnableEvents = True\n"
                "End Sub\n")
        self.assertEqual({"HIGH"}, severity_of(body, "PERF034"))
        self.assertEqual({"HIGH"}, severity_of(body.replace(
            "If Bad Then End", "If Bad Then\nEnd\nEnd If"), "PERF034"))
        self.assertEqual({"HIGH"}, severity_of(body.replace(
            "If Bad Then End", "If Bad Then End Else X = 1"), "PERF034"))
        for text in (body.replace("EnableEvents = False", "StatusBar = 1"),
                     body.replace("If Bad Then End", "If Bad Then Exit Sub"),
                     "Sub A()\nApplication.ScreenUpdating = False\n"
                     "With X\nEnd With\nIf A Then\nEnd If\nEnd Sub\n"):
            self.assertNotIn("PERF034", rules(text), text)

    def test_perf035_option_explicit(self):
        body = 'Attribute VB_Name = "T"\nSub A()\nX = 1\nEnd Sub\n'
        found = [f for f in scan_raw(body) if f.rule == "PERF035"]
        self.assertEqual([(2, "LOW")], [(f.line, f.severity) for f in found])
        self.assertNotIn("PERF035", {f.rule for f in scan_raw(body.replace(
            "Sub A()", "Option Explicit\nSub A()"))})
        self.assertNotIn("PERF035", rules("Sub A()\nEnd Sub\n"))

    def test_perf014_signatures_and_deftype(self):
        for header in ("Sub A(X, ByVal Y As Long)", "Sub A(Optional X = 1)",
                       "Function A(X As Long)", "Property Get A()",
                       "Property Get Count"):
            self.assertEqual({"LOW"}, severity_of(
                f"{header}\nEnd Sub\n", "PERF014"), header)
        for header in ("Sub A(X As Long, ParamArray V())",
                       "Function A$(X As Long)", "Function A(X%) As Long",
                       "Sub A()", "Property Let A(ByVal V As Long)",
                       "Function A(Optional X As Long = 1) As Long",
                       "Public Property Get Count As Long",
                       "Function Total As Double",
                       "Sub A(ByVal N^)", "Function Counter^()"):
            self.assertNotIn("PERF014", rules(f"{header}\nEnd Sub\n"),
                             header)
        self.assertNotIn("PERF014", rules(
            "DefLng A-Z\nSub B(X)\nDim N\nEnd Sub\nFunction F(Y)\n"
            "End Function\n"))
        self.assertIn("PERF014", rules("DefLng A-M\nSub B()\nDim N\n"
                                       "End Sub\n"))
        self.assertIn("PERF014", rules("DefVar A-Z\nSub B()\nDim N\n"
                                       "End Sub\n"))


class QuadraticCompare(unittest.TestCase):
    """PERF036: an inner For that searches a value of the outer pass."""

    @staticmethod
    def nest(inner: str, before: str = "", outer: str = "For I = 1 To N",
             header: str = "For J = I + 1 To N") -> str:
        return (f"Sub A()\n{outer}\n{before}{header}\n{inner}\nNext J\n"
                "Next I\nEnd Sub\n")

    def test_flagged(self):
        for text in (self.nest("If A(I) = A(J) Then D = D + 1"),
                     self.nest("If K = A(J) Then Exit For", "K = A(I)\n"),
                     self.nest("If Keys(J) = W Then F = True",
                               "W = I * 397\n", header="For J = 1 To M"),
                     self.nest("If A(J) <> B(I) Then\nX = 1\nEnd If"),
                     self.nest("If Ok(J) And (A(J) = B(I)) Then X = 1"),
                     self.nest("If A(J) = K Then K = 0", "K = A(I)\n"),
                     self.nest("If A(J) = C.Value Then N = N + 1",
                               outer="For Each C In Rng",
                               header="For J = 1 To M").replace(
                                   "Next I", "Next C")):
            self.assertEqual({"MEDIUM"}, severity_of(text, "PERF036"), text)

    def test_not_flagged(self):
        for text in (self.nest("If M(I, J) = 0 Then Z = Z + 1"),
                     self.nest("If A(J) > A(J + 1) Then T = A(J)"),
                     self.nest("If A(I) = A(J) Then D = D + 1",
                               header="For J = 1 To 12"),
                     self.nest("If I <> J Then T = T + 1"),
                     self.nest("If A(J) = 0 And Enabled(I) Then T = T + 1"),
                     self.nest("If A(J) = K Then K = A(I)"),
                     self.nest("K = A(I) + A(J + 1)\nIf A(J) = K Then T = 1"),
                     self.nest("If A(J) = B(I) + A(J + 1) Then T = 1"),
                     self.nest("If A(J) = B(I) + J Then T = 1"),
                     self.nest("If A(J) = B(J, I) Then T = 1"),
                     self.nest("If A(J) = K Then T = T + 1",
                               "K = A(I)\n").replace(
                                   "If A(J) = K", "K = A(J + 1)\nIf A(J) = K"),
                     self.nest("X = A(I) + A(J)"),
                     "Sub A()\nFor J = 1 To N\nIf A(J) = K Then F = J\n"
                     "Next J\nEnd Sub\n"):
            self.assertNotIn("PERF036", rules(text), text)


class RunLRules(unittest.TestCase):
    """PERF037-PERF042, from the figures of run L (#54)."""

    @staticmethod
    def proc(body: str, head: str = "") -> str:
        return f"{head}Sub A()\n{body}\nEnd Sub\n"

    @staticmethod
    def loop(body: str, head: str = "", header: str = "For I = 1 To N",
             footer: str = "Next I") -> str:
        return f"Sub A()\n{head}{header}\n{body}\n{footer}\nEnd Sub\n"

    def test_perf037_by_declared_type(self):
        cases = [
            ("Dim Data() As Double\nTakeArg (Data)", "HIGH"),
            ("Dim Data As Variant\nTakeArg (Data)", "MEDIUM"),
            ("Dim R As Range\nCall TakeArg((R))", "HIGH"),
            ("Dim S As String\nTakeArg (S)", "MEDIUM"),
            ("Dim S$\nTakeArg 1, (S)", "MEDIUM"),
            ("TakeArg (Unknown)", "LOW"),
            ("If Ok Then TakeArg (Unknown)", "LOW"),
        ]
        for body, severity in cases:
            self.assertEqual({severity}, severity_of(self.proc(body),
                                                     "PERF037"), body)
        # A module-level array, and a parameter.
        self.assertEqual({"HIGH"}, severity_of(self.proc(
            "TakeArg (Data)", "Private Data() As Long\n"), "PERF037"))
        self.assertEqual({"HIGH"}, severity_of(
            "Sub A(Rng As Range)\nTakeArg (Rng)\nEnd Sub\n", "PERF037"))

    def test_perf037_not_flagged(self):
        for body in ("Dim Data() As Double\nTakeArg Data",
                     "Dim Data() As Double\nCall TakeArg(Data)",
                     "Dim N As Long\nTakeArg (N)",
                     "Const LIMIT = 10\nTakeArg (LIMIT)",
                     "TakeArg (N + 1)", 'TakeArg ("text")',
                     "TakeArg (vbYes)", "TakeArg (Nothing)",
                     "MsgBox (Msg)", "Debug.Print (Msg)", "Kill (Path)",
                     "Coll.Add (Item)", "X = F((Y))", "X(1) = (Y)",
                     "If (Ok) Then Z = 1", "TakeArg (Helper)"):
            text = self.proc(body) + "Function Helper() As Long\n" \
                "End Function\n"
            self.assertNotIn("PERF037", rules(text), body)

    def test_perf038_element_io_in_a_loop(self):
        head = ("Dim B As Byte, Arr() As Long, Rec As TRec, V\n"
                "Dim Buffer As String * 60000, Chunk As String, S$\n")
        for line, severity in (("Get #F, , B", "HIGH"),
                               ("Put #F, , Arr(I)", "HIGH"),
                               ("Get #F, I, Rec", "MEDIUM"),
                               ("Get #F, , V", "MEDIUM")):
            self.assertEqual({severity}, severity_of(self.loop(
                line, head), "PERF038"), line)
        for text in (self.loop("Get #F, , Arr", head),
                     self.loop("Get #F, , Buffer", head),
                     self.loop("Get #F, , Chunk", head),
                     self.loop("Put #F, , S", head),
                     self.proc("Get #F, , B", head),
                     self.loop("Line Input #F, S", head),
                     self.loop("Print #F, S", head)):
            self.assertNotIn("PERF038", rules(text), text)

    def test_perf039_remove_at_a_counted_index(self):
        footer = "Next I"
        for head, line, severity in (
                ("Dim Col As Collection\n", "Col.Remove I", "HIGH"),
                ("Dim Col As New Collection\n", "Col.Remove (I)", "HIGH"),
                ("", "If Odd(I) Then Items.Remove I", "MEDIUM"),
                ("Dim Col As Collection\nWith Col\n", ".Remove I - 1",
                 "HIGH"),
                ("Dim Col As Collection, Pos() As Long\n", "Col.Remove Pos(I)",
                 "HIGH"),
                ("Dim Col As Collection, Ids() As Variant\n",
                 "Col.Remove Ids(I)", "MEDIUM")):
            text = self.loop(line, head, "For I = N To 1 Step -1", footer)
            if head.endswith("With Col\n"):
                text = text.replace("Next I", "Next I\nEnd With")
            self.assertEqual({severity}, severity_of(text, "PERF039"), line)
        for head, line in (("Dim D As Object\n", "D.Remove I"),
                           ("Dim D As Scripting.Dictionary\n", "D.Remove I"),
                           ("Dim Col As Collection\n", "Col.Remove CStr(I)"),
                           ("Dim Col As Collection\n", 'Col.Remove "K" & I'),
                           ("Dim Col As Collection\n", "Col.Remove 1"),
                           ("Dim Col As Collection, Keys() As String\n",
                            "Col.Remove Keys(I)"),
                           ("Dim Col As Collection, Keys$()\n",
                            "Col.Remove Keys(I)"),
                           ("Dim Col As Collection\n", "Col.Remove Key")):
            self.assertNotIn("PERF039", rules(self.loop(line, head)), line)
        self.assertNotIn("PERF039", rules(self.loop(
            "Col.Remove I", "Dim Col As Collection\n",
            "For Each I In Keys")))

    def test_perf040_head_chopping(self):
        for line in ("S = Mid$(S, P + 1)", "S = Mid(S, 2)",
                     "S = Right$(S, Len(S) - P)",
                     "S = Left$(S, Len(S) - 1)",
                     "If P > 0 Then S = Mid$(S, P + 1)"):
            self.assertEqual({"HIGH"}, severity_of(self.loop(
                line, header="Do While Len(S) > 0", footer="Loop"),
                "PERF040"), line)
        for text in (self.loop("T = Mid$(S, P + 1)"),
                     self.loop("S = Mid$(S, P, 9)"),
                     self.loop("S = Mid$(S, 2) & X"),
                     self.loop("S = Cells(I, 1).Value\nS = Mid$(S, 2)"),
                     self.proc("S = Mid$(S, 2)")):
            self.assertNotIn("PERF040", rules(text), text)

    def test_perf041_add_item_in_a_loop(self):
        for line in ("Me.ListBox1.AddItem Items(I)",
                     "Lst.AddItem CStr(I)"):
            self.assertEqual({"MEDIUM"}, severity_of(self.loop(line),
                                                     "PERF041"), line)
        self.assertEqual({"MEDIUM"}, severity_of(
            "Sub A()\nWith Me.ComboBox1\nFor I = 1 To N\n.AddItem I\n"
            "Next I\nEnd With\nEnd Sub\n", "PERF041"))
        for text in (self.proc("Lst.List = Items"),
                     self.proc("Lst.AddItem X")):
            self.assertNotIn("PERF041", rules(text), text)

    def test_perf042_costly_operand(self):
        tail = "Function IsKept(ByVal N As Long) As Boolean\nEnd Function\n"
        for line in ("If Ok And Cells(I, 1).Value2 > 0 Then N = N + 1",
                     "If Ok And IsKept(I) Then N = N + 1",
                     "If IsKept(I) Or Done Then\nN = N + 1\nEnd If",
                     "If (Ok And IsKept(I)) Then N = N + 1",
                     "If Not (Done Or IsKept(I)) Then N = N + 1",
                     "If Ok And (Done Or IsKept(I)) Then N = N + 1",
                     "If Not ((Ok And Cells(I, 1).Value2 > 0)) Then X = 1",
                     "If A Then\nX = 1\nElseIf B Or Ws.Range(\"A1\").Value "
                     "= 0 Then\nX = 2\nEnd If"):
            self.assertEqual({"MEDIUM"}, severity_of(self.loop(line) + tail,
                                                     "PERF042"), line)
        for line in ("If Ok And N > 0 Then X = 1",
                     "If Ok Then If Cells(I, 1).Value2 > 0 Then X = 1",
                     "If (I And 3) <> 0 Then X = 1",
                     "If (I And Mask) <> 0 Then X = IsKept(I)",
                     "If Not (Ok And N > 0) Then X = 1",
                     "If (IsKept(I)) Then X = 1",
                     "If Ok And Len(S) > 0 Then X = 1",
                     "If IsKept(I) Then X = 1",
                     "If Cells(I, 1).Value2 > 0 Then X = 1",
                     "If Mode = Android Then X = 1"):
            self.assertNotIn("PERF042", rules(self.loop(line) + tail), line)
        self.assertNotIn("PERF042", rules(
            self.proc("If Ok And IsKept(1) Then X = 1") + tail))

    def test_new_rules_cite_run_l(self):
        for rule in ("PERF014", "PERF037", "PERF038", "PERF039", "PERF040",
                     "PERF041", "PERF042"):
            self.assertRegex(cvp.RULES[rule][1], r"\brun L\b", rule)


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
        self.assertIn("PERF021", slow)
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
                "PERF022", "PERF030", "PERF034"}

    def test_every_rule_has_one_known_category(self):
        self.assertEqual(set(cvp.RULES), set(cvp.CATEGORY))
        self.assertTrue(set(cvp.CATEGORY.values()) <= set(cvp.CATEGORIES))
        self.assertEqual(42, len(cvp.CATEGORY))

    def test_split_matches_the_documented_list(self):
        workbook = {r for r, c in cvp.CATEGORY.items() if c == "workbook"}
        self.assertEqual(self.WORKBOOK, workbook)
        self.assertEqual(29, sum(1 for c in cvp.CATEGORY.values()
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



def write_module(folder: str, body: str, name: str = "T.bas") -> str:
    text = 'Attribute VB_Name = "T"\r\nOption Explicit\r\n' + \
        body.replace("\n", "\r\n")
    path = Path(folder) / name
    path.write_bytes(text.encode("cp1252"))
    return str(path)


class Baseline(unittest.TestCase):
    BEFORE = ("Sub A()\nDim I As Long, S As String\nFor I = 1 To N\n"
              "Cells(I, 1).Value = I\nS = S & \"x\"\nNext I\nEnd Sub\n")

    def test_ids_are_stable_and_unique(self):
        with tempfile.TemporaryDirectory() as folder:
            path = write_module(folder, self.BEFORE)
            first = cvp.check_file(Path(path))
            path = write_module(folder, "\n\n" + self.BEFORE)
            moved = cvp.check_file(Path(path))
        self.assertEqual({f.id for f in first}, {f.id for f in moved})
        self.assertNotEqual({f.line for f in first}, {f.line for f in moved})
        self.assertEqual(len(first), len({f.id for f in first}))
        twice = scan("Sub A()\nFor I = 1 To N\nDoEvents\nDoEvents\n"
                     "Next I\nEnd Sub\n")
        self.assertEqual(2, len({f.id for f in twice}))

    def test_baseline_shows_new_and_counts_fixed_and_unchanged(self):
        after = ("\n\nSub A()\nDim I As Long, S As String\nFor I = 1 To N\n"
                 "S = S & \"x\"\nReDim Preserve A(I)\nNext I\nEnd Sub\n")
        with tempfile.TemporaryDirectory() as folder:
            path = write_module(folder, self.BEFORE)
            _, old = run_cli(path, "--json")
            base = Path(folder) / "old.json"
            base.write_text(old, encoding="utf-8")
            self.assertTrue(all(f["id"] for f in json.loads(old)))
            write_module(folder, after)
            code, out = run_cli(path, "--baseline", str(base),
                                "--fail-on", "MEDIUM")
            self.assertEqual(1, code)          # the new ReDim Preserve is MEDIUM
            self.assertIn("PERF004", out)
            self.assertNotIn("PERF003", out)
            self.assertIn("1 new, 0 raised, 2 fixed, 1 unchanged", out)
            code, out = run_cli(path, "--baseline", str(base), "--json",
                                "--fail-on", "HIGH")
            self.assertEqual(0, code)          # PERF003 is not new
            self.assertEqual(["PERF004"], [f["rule"] for f in json.loads(out)])

    def test_same_file_name_in_two_folders(self):
        with tempfile.TemporaryDirectory() as folder:
            for sub in ("a", "b"):
                (Path(folder) / sub).mkdir()
                write_module(str(Path(folder) / sub), self.BEFORE)
            _, old = run_cli(folder, "--json")
            legacy = [{k: v for k, v in f.items() if k != "id"}
                      for f in json.loads(old)]
            base = Path(folder) / "old.json"
            base.write_text(json.dumps(legacy), encoding="utf-8")
            _, out = run_cli(folder, "--baseline", str(base))
            self.assertIn("0 new, 0 raised, 0 fixed, 6 unchanged", out)

    def test_raised_severity_is_listed_and_fails(self):
        small = self.BEFORE.replace("To N", "To 2")
        with tempfile.TemporaryDirectory() as folder:
            path = write_module(folder, small)
            _, old = run_cli(path, "--json")
            base = Path(folder) / "old.json"
            base.write_text(old, encoding="utf-8")
            write_module(folder, self.BEFORE)
            code, out = run_cli(path, "--baseline", str(base),
                                "--fail-on", "HIGH")
            self.assertEqual(1, code)
            self.assertIn("0 new, 3 raised, 0 fixed, 0 unchanged", out)
            self.assertIn("(was MEDIUM)", out)
            _, rows = run_cli(path, "--baseline", str(base), "--json")
            self.assertEqual({"MEDIUM", "LOW"},
                             {f["raised_from"] for f in json.loads(rows)})
            base.write_text(run_cli(path, "--json")[1], encoding="utf-8")
            write_module(folder, small)
            code, out = run_cli(path, "--baseline", str(base),
                                "--fail-on", "LOW")
            self.assertEqual(0, code)          # lower is not a regression
            self.assertIn("0 new, 0 raised, 0 fixed, 3 unchanged", out)

    def test_fix_and_addition_in_same_named_files_do_not_cancel(self):
        empty = "Sub A()\nEnd Sub\n"
        with tempfile.TemporaryDirectory() as folder:
            for sub in ("a", "b"):
                (Path(folder) / sub).mkdir()
            write_module(str(Path(folder) / "a"), self.BEFORE)
            write_module(str(Path(folder) / "b"), empty)
            base = Path(folder) / "old.json"
            base.write_text(run_cli(folder, "--json")[1], encoding="utf-8")
            write_module(str(Path(folder) / "a"), empty)
            write_module(str(Path(folder) / "b"), self.BEFORE)
            code, out = run_cli(folder, "--baseline", str(base),
                                "--fail-on", "HIGH")
            self.assertEqual(1, code)
            self.assertIn("3 new, 0 raised, 3 fixed, 0 unchanged", out)

    def test_names_differing_only_in_case_stay_two_files(self):
        empty = "Sub A()\nEnd Sub\n"
        with tempfile.TemporaryDirectory() as folder:
            write_module(folder, self.BEFORE, "A.bas")
            write_module(folder, empty, "a.bas")
            if len(list(Path(folder).glob("*.bas"))) < 2:
                self.skipTest("case-insensitive file system")
            base = Path(folder) / "old.json"
            base.write_text(run_cli(folder, "--json")[1], encoding="utf-8")
            write_module(folder, empty, "A.bas")
            write_module(folder, self.BEFORE, "a.bas")
            code, out = run_cli(folder, "--baseline", str(base),
                                "--fail-on", "HIGH")
            self.assertEqual(1, code)
            self.assertIn("3 new, 0 raised, 3 fixed, 0 unchanged", out)

    def test_baseline_from_another_folder_matches_by_unique_name(self):
        with tempfile.TemporaryDirectory() as first, \
                tempfile.TemporaryDirectory() as second:
            base = Path(first) / "old.json"
            path = write_module(first, self.BEFORE)
            base.write_text(run_cli(path, "--json")[1], encoding="utf-8")
            Path(path).unlink()                # the folder was moved
            _, out = run_cli(write_module(second, self.BEFORE),
                             "--baseline", str(base))
            self.assertIn("0 new, 0 raised, 0 fixed, 3 unchanged", out)

    def test_unscanned_file_with_same_name_does_not_match(self):
        empty = "Sub A()\nEnd Sub\n"
        with tempfile.TemporaryDirectory() as folder:
            for sub in ("a", "b"):
                (Path(folder) / sub).mkdir()
            path = write_module(str(Path(folder) / "a"), empty)
            write_module(str(Path(folder) / "b"), self.BEFORE)
            base = Path(folder) / "old.json"
            base.write_text(run_cli(folder, "--json")[1], encoding="utf-8")
            write_module(str(Path(folder) / "a"), self.BEFORE)
            code, out = run_cli(path, "--baseline", str(base),
                                "--fail-on", "HIGH")
            self.assertEqual(1, code)
            self.assertIn("3 new, 0 raised, 0 fixed, 0 unchanged", out)

    def test_moved_files_with_the_same_name_do_not_match(self):
        with tempfile.TemporaryDirectory() as first, \
                tempfile.TemporaryDirectory() as second:
            for sub in ("a", "b"):
                (Path(first) / sub).mkdir()
                write_module(str(Path(first) / sub), self.BEFORE)
            base = Path(second) / "old.json"
            base.write_text(run_cli(first, "--json")[1], encoding="utf-8")
            for sub in ("a", "b"):
                (Path(first) / sub / "T.bas").unlink()
            _, out = run_cli(write_module(second, self.BEFORE),
                             "--baseline", str(base))
            self.assertIn("3 new, 0 raised, 0 fixed, 0 unchanged", out)

    def test_baseline_without_ids_and_unchanged_output_without_it(self):
        with tempfile.TemporaryDirectory() as folder:
            path = write_module(folder, self.BEFORE)
            _, old = run_cli(path, "--json")
            legacy = [{k: v for k, v in f.items() if k != "id"}
                      for f in json.loads(old)]
            base = Path(folder) / "old.json"
            base.write_text(json.dumps(legacy), encoding="utf-8")
            _, out = run_cli(path, "--baseline", str(base))
            self.assertIn("0 new, 0 raised, 0 fixed, 3 unchanged", out)
            _, plain = run_cli(path)
            self.assertNotIn("baseline", plain)
            self.assertIn("3 finding(s)", plain)

if __name__ == "__main__":
    unittest.main()

#!/usr/bin/env python3
"""Static performance checker for exported VBA source (.bas, .cls, .frm).

Finds the code shapes that usually make VBA slow: Excel object-model calls
inside loops, Select/Activate, quadratic string building, ReDim Preserve in
a loop, row deletion in a loop, clipboard copies, lookups repeated per row,
volatile UDFs, missing application-state guards, and a few cheaper slips
(implicit Variants, Integer, Variant string functions).

Each rule has a category: "workbook" for calls into the Excel object model
(Excel only) and "vba" for costs inside VBA itself (any VBA host). The report
groups each file's findings by category, then by severity.

It is a heuristic: it reads text, not a compiled project, so it cannot know
the type of an expression. Every finding is a lead to confirm by reading the
code, not a verdict. Silence a confirmed false positive with a trailing
comment ``'perf-ignore`` (all rules) or ``'perf-ignore: PERF002, PERF016``.

A finding inside a loop drops one severity level when every open loop is
small and fixed (literal bounds, at most 10 passes). With ``--baseline`` and
the output of an earlier ``--json`` run, only new findings and findings more
severe than before are listed, matched within each file; ids ignore line
numbers, so an edit elsewhere in the file keeps them.

Usage:
    python check_vba_perf.py <files or folders> [--json] [--min-severity LOW]
                             [--category workbook|vba] [--fail-on HIGH]
                             [--baseline old.json]
    python check_vba_perf.py --list-rules [--category workbook|vba]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
from dataclasses import asdict, dataclass, field, fields
from pathlib import Path

SEVERITIES = ("INFO", "LOW", "MEDIUM", "HIGH")
VBA_EXTENSIONS = {".bas", ".cls", ".frm"}

RULES: dict[str, tuple[str, str]] = {
    "PERF001": ("Select / Activate / Selection",
                "Work on object references (Set Rng = Ws.Range(...)) instead "
                "of selecting; Select/Activate repaint and switch context."),
    "PERF002": ("Excel object-model access inside a loop",
                "Each Range/Cells/.Value call crosses into Excel (COM): "
                "about 30 us per row read and written, 27 us of it the "
                "write (run I). Read the block once into a Variant array "
                "(Arr = Rng.Value2), loop over the array, write it back "
                "once: 42-46x faster at 1,000 to 100,000 rows (run I)."),
    "PERF003": ("String built by repeated concatenation in a loop",
                "S = S & X copies the whole string every pass (quadratic): "
                "11x a buffer at 10,000 appends, 35x at 30,000 (run D). "
                "Collect parts in a String array and VBA.Join them "
                "(simplest, 1.8x the buffer; 5.3x faster than S = S & X "
                "on a 10,000-line export, run H), or fill a buffer that "
                "doubles with the Mid$ statement. Growing such a buffer "
                "(S = S & Space$(Len(S)), or by a size the loop doubles) "
                "is not flagged."),
    "PERF004": ("ReDim Preserve inside a loop",
                "Each ReDim Preserve copies the array: 80-420 ns per input "
                "item, 2.4-6.7x sizing once (run K, 1-D, 64-bit). Size it "
                "to an upper bound (the rows of the source) and trim once "
                "at the end; when there is none, double the capacity. A "
                "Collection filled then copied is no fix (4-6.5x, run K). "
                "Growth by a factor or a chunk under a capacity check "
                "(If N > Cap Then Cap = Cap * 2) is not flagged."),
    "PERF005": ("Rows/cells deleted or inserted inside a loop",
                "Each Delete/Insert shifts the sheet and recalculates. For "
                "an isolated block of values, rebuild the kept rows in an "
                "array and write it back; otherwise sort so the rows form "
                "one block and delete it once. A Union of many scattered "
                "rows is slower than the loop."),
    "PERF006": ("Clipboard copy / paste",
                "Copy/PasteSpecial go through the clipboard. No speed cost "
                "measured: within 1.0-1.55x of Dest.Value2 = Src.Value2 on "
                "10,000 x 5 values (run I). Avoid it for its side effects: "
                "it replaces the user's clipboard, leaves CutCopyMode on, "
                "and fails when another program holds the clipboard. For "
                "values use Dest.Value2 = Src.Value2 (same size); for "
                "formats Src.Copy Destination:=Dest, the fastest form."),
    "PERF007": ("Lookup or worksheet function inside a loop",
                "An exact VLookup/Match scans the table on every call: "
                "about 5.5 ns per table row (12 us at 1,000 rows), and "
                ".Find 50-100x that (run J); never Find in a loop. Above "
                "about 250 lookups, read the table once into a "
                "Scripting.Dictionary (build 1.4 us per row) or a sorted "
                "array with a binary search; on sorted keys, "
                "Match(k, keys, 1) and check the key found (15 us at any "
                "size, run J). Any other WorksheetFunction call costs "
                "about 2.2 us, 25-32x the VBA equivalent (runs A-C): "
                "MEDIUM, compute it in VBA."),
    "PERF008": ("Evaluate / [A1] shorthand inside a loop",
                "Evaluate and [A1] parse a formula on every call: about "
                "30 us, as much as a cell write, 260-290x the same "
                "calculation in VBA (run J). Read the inputs once into "
                "variables or an array, or evaluate once over the whole "
                "block. [A1] and Application.Evaluate read the active "
                "sheet: use Ws.Evaluate or a Range."),
    "PERF009": ("DoEvents on every iteration",
                "DoEvents yields to Windows on every pass: 46 us to 0.3 ms "
                "a call, 1,700-11,900x the loop without it (runs A and M). "
                "Throttle it: If Counter Mod 1000 = 0 Then DoEvents, or "
                "every 0.1 s by a clock read every N passes (Timer resets "
                "to 0 at midnight: handle the wrap; QueryPerformanceCounter "
                "costs about 0.7 us a read, run M). "
                "A DoEvents under a Mod, GetInputState or clock test is "
                "not flagged."),
    "PERF010": ("Calculate inside a loop",
                "Application.Calculate per write cost 11x one Calculate "
                "after the loop on 2,000 formulas, and 13.5x more with 500 "
                "volatile UDF cells in the workbook (run J). Calculate once "
                "after the loop. Range.Calculate leaves dependants outside "
                "the range stale, Worksheet.Calculate leaves other sheets "
                "stale (run J)."),
    "PERF011": ("Object created inside a loop",
                "CreateObject(\"Scripting.Dictionary\") costs 0.28-0.42 ms "
                "per pass, 130-410x one Dictionary emptied with RemoveAll "
                "(runs K and M): HIGH; New Scripting.Dictionary with a "
                "reference costs about 5 us per pass (run M). "
                "VBScript.RegExp (3.6 us, run D) and "
                "Scripting.FileSystemObject (7-10 us, run K): MEDIUM. New "
                "Collection (about 0.25 us, run K) is not flagged. Create "
                "the object once before the loop; RemoveAll keeps "
                "CompareMode, so set it once to what every pass needs."),
    "PERF012": ("Whole-column or whole-row reference",
                "\"A:A\" / \"1:1\" spans 1,048,576 cells or 16,384 columns: "
                "reading A:A into VBA and scanning it cost 43x the used "
                "block (run I). Bound the range to the used block "
                "(End(xlUp), CurrentRegion, a ListObject). Not flagged: "
                "a whole column passed to a worksheet function (Match, "
                "CountIf: same time as the used block, run I), and "
                "formatting (.ColumnWidth, .AutoFit, ...), one call."),
    "PERF013": ("Volatile UDF",
                "Application.Volatile recalculates every cell of the "
                "function on every change anywhere in the workbook: about "
                "10 us per cell, 5 ms per write with 500 cells, 103x the "
                "same UDF not volatile (run J). Pass every input as an "
                "argument and drop Volatile unless the result really "
                "depends on something Excel cannot see."),
    "PERF014": ("Implicit Variant declaration",
                "In 'Dim A, B As Long' only B is Long; A is Variant, and so "
                "is a parameter or a Function result with no As clause. "
                "Declare the type of every variable, parameter and result "
                "(Variants are slower and hide type errors). A name covered "
                "by DefLng, DefStr... is not flagged. A Variant loop "
                "counter was 3.1-4.0x a Long when the body uses it "
                "(run L)."),
    "PERF015": ("Integer instead of Long",
                "Integer gives no speed gain on 32/64-bit VBA (it is widened "
                "to Long) and overflows at 32,767 - a real risk for row "
                "counters. Use Long."),
    "PERF016": ("Variant string function in a loop",
                "Left/Mid/Trim/UCase... return Variant; the $ forms "
                "(VBA.Mid$, VBA.Trim$) return String and avoid a conversion "
                "per call."),
    "PERF017": ("Dim ... As New (auto-instancing)",
                "No measurable cost per call (run F): the cost is "
                "correctness. Every reference recreates the object, so "
                "after Set X = Nothing, X Is Nothing is False. Dim X As T, "
                "then Set X = New T once."),
    "PERF018": ("IIf / Choose / Switch inside a loop",
                "IIf costs 3.2-3.7x If, about 0.1 us per call, and returns "
                "a Variant (run K); Switch 5.5x If/ElseIf (run A). The "
                "stronger reason: every argument runs, side effects and "
                "errors included (IIf(Y = 0, 0, 1 / Y) raised error 11 with "
                "Y = 0, run K). Use If ... Then ... Else or Select Case."),
    "PERF019": ("Collection read by index inside a For loop",
                "Col(i) / Col.Item(i) walks the linked list from the start "
                "(O(n) per read, O(n^2) per loop): 27 us per read at "
                "20,000 items, 520x For Each (run E). Use For Each, or copy "
                "to an array."),
    "PERF020": ("Debug.Print inside a loop",
                "Each line written to the Immediate window costs 0.45-1.8 "
                "ms, with the VBA editor open or closed, 10,700-46,000x "
                "the loop without it (runs K and M). "
                "Remove it, keep it behind a Const or #Const debug flag "
                "(no measured cost, run K), or print every 1,000 passes. "
                "Inside an #If block it is not flagged."),
    "PERF021": ("Sheet writes in a loop without an application-state guard",
                "Set Calculation = xlCalculationManual first (3.9x alone), "
                "then ScreenUpdating = False and EnableEvents = False "
                "(1.2x each); all three gave 17.5x on 1,000 writes feeding "
                "formulas, one block write 350x (run J). Restore all three "
                "on the exit AND error paths."),
    "PERF022": ("Application state changed but not restored",
                "ScreenUpdating/Calculation/EnableEvents is turned off but "
                "no restore was found anywhere in the module. Restore on the clean "
                "exit and in the error handler."),
    "PERF023": ("Deeply nested loops",
                "Three or more nested loops: check the algorithmic "
                "complexity. A Dictionary index or a sort+single pass often "
                "removes a whole loop level."),
    "PERF024": ("Loop condition re-evaluated each pass",
                "A Do/While condition runs every pass (For bounds are read "
                "once). A bound read from the sheet costs most: "
                "UsedRange.Rows.Count 0.2 ms per pass, End(xlUp) 7 us, "
                "7,200-10,600x and 230-360x a local copy (run K): HIGH. "
                "Count on a variable As Object about 0.5 us: MEDIUM. Read "
                "the bound once before the loop. UBound, Len and Count on "
                "a Collection cost nanoseconds and are not flagged."),
    "PERF025": ("Array passed ByVal as Variant",
                "A ByVal Variant holding an array is copied in full on every "
                "call. Pass it ByRef (the default) when the callee only "
                "reads it; when the callee writes to it, copy only what it "
                "changes."),
    "PERF026": ("Late-bound call inside a loop",
                "A method call or property read through a variable declared "
                "As Object costs about 1.4-1.6 us, 19x the same call through "
                "a typed variable (run F). Declare the variable with its "
                "class (As cItem), or with the library type after adding "
                "the reference (As Scripting.Dictionary); keep As Object "
                "outside hot loops."),
    "PERF027": ("Windows API call inside a loop",
                "A call through Declare costs about 1.7 us, even for a "
                "trivial function, 42x a VBA function call (run G). Call it "
                "once outside the loop and reuse the result. MEDIUM for "
                "Sleep and for polling with DoEvents in the same loop: wait "
                "on the process or event instead, or use Application.Wait "
                "or OnTime."),
    "PERF028": ("Join of a large array inside a loop",
                "Join copies every element on every pass. Joining the "
                "array the loop fills (Parts(I) = X, then Join(Parts) each "
                "pass) is quadratic like S = S & X (run D): Join once "
                "after the loop. Membership through InStr(Join(...)) was "
                "1.2x slower than a plain scan, and a Dictionary built "
                "once 4x faster than the scan (run E). Joining a small "
                "array rebuilt on each pass (the fields of one row) is not "
                "flagged."),
    "PERF029": ("DateDiff / DatePart / Format$ inside a loop",
                "Functions that parse an interval or format string cost "
                "0.3-0.9 us, 3-14x the direct form (run B): "
                "Year / Month / Day / Weekday instead of DatePart; for "
                "whole dates, d1 = d2 instead of DateDiff(\"d\", d1, d2) = "
                "0, d2 - d1 for days and CStr(CLng(d)) instead of "
                "Format$(d, \"yyyy-mm-dd\") as a key. With a time part, "
                "take Int(d) first (CLng rounds to the nearest day)."),
    "PERF030": ("Status bar set inside a loop",
                "Each Application.StatusBar update costs 62-72 us, even "
                "with ScreenUpdating off: 980-1,500x the loop without it "
                "(run K). Update it every 1,000 passes (If I Mod 1000 = 0 "
                "Then), or every 0.2 s by a clock. A throttled update is "
                "not flagged."),
    "PERF031": ("ADODB.Stream ReadText of a UTF-8 file",
                "LoadFromFile and ReadText with Charset utf-8 took 11.3 s "
                "on a 10 MB file, 700x Get of the bytes and one "
                "MultiByteToWideChar call (16 ms, run H); invalid UTF-8 is "
                "cut silently. For files above a few MB, read the bytes "
                "and decode them with MultiByteToWideChar (CP_UTF8, "
                "MB_ERR_INVALID_CHARS), checking its result."),
    "PERF032": ("Declare not safe on 64-bit Office",
                "Without PtrSafe a Declare does not compile on 64-bit "
                "Office (HIGH). A handle, pointer or address passed ByVal "
                "As Long (hWnd, hProcess, lpBuffer) is cut to 32 bits and "
                "can crash Excel (MEDIUM): declare it LongPtr, keep plain "
                "counts and flags Long. A Declare in the #Else branch of "
                "#If VBA7 or #If Win64 is not flagged."),
    "PERF033": ("CopyMemory with a 32-bit size or offset",
                "A length of 4 or an offset such as VarPtr(X) + 8 assumes "
                "4-byte pointers; on 64-bit Office the copy reads or writes "
                "the wrong memory and can crash Excel. Write the length as "
                "LenB(X) and take pointer sizes from #If Win64; swap "
                "indices instead of string pointers (300x faster, run G)."),
    "PERF034": ("End in a procedure that turns Excel state off",
                "End stops all code at once: the restore of ScreenUpdating, "
                "EnableEvents or Calculation never runs, and module "
                "variables are cleared. Leave through the cleanup label "
                "(GoTo CleanExit, Exit Sub after the restore)."),
    "PERF036": ("Nested loop searching another loop's value",
                "The inner loop compares its elements, one by one, with a "
                "value of the outer pass: rows x list comparisons. A "
                "linear search costs 650 us in 100,000 values, 1,100x a "
                "binary search (S1); comparing every pair of 5,000 items "
                "takes 0.12 s, 19x one Dictionary pass, and grows with the "
                "square (S3, run E). Build a Dictionary once (key -> position) or "
                "sort and binary-search; copying A(i) to a variable saves "
                "only 22%."),
    "PERF035": ("Module without Option Explicit",
                "Without Option Explicit a mistyped name is a new Variant: "
                "slower and a silent bug. Add Option Explicit at the top "
                "of every module (Tools > Options > Require Variable "
                "Declaration adds it to new modules)."),
    "PERF037": ("Argument in extra parentheses",
                "Parentheses around an argument (Foo (X), Call Foo((X))) "
                "make VBA evaluate it and pass a copy: a 10,000 x 20 array "
                "cost 6-17 ms per call, 21,000-30,000x Foo X; a Range "
                "arrived as a Variant() of its values (3,300-7,100x) and a "
                "100,000-character String cost 74-95x (run L). The "
                "callee's changes are lost too. Write Foo X or Call "
                "Foo(X). HIGH for an array or an object, MEDIUM for a "
                "String or a Variant, LOW when the type is not declared in "
                "the file; numbers, dates and Booleans are not flagged."),
    "PERF038": ("File read or written one element at a time in a loop",
                "Get or Put of one byte or one element per pass cost "
                "3.4-7.3 us per byte read and 7.6 us per Long written and "
                "read back: 213-232x Get of 60,000-byte chunks or of the "
                "whole file, 1,300x one Put and one Get of the array "
                "(run L). Get or Put the whole array, or large chunks into "
                "a Byte array, in one statement. MEDIUM for a record or a "
                "variable whose type is not declared; a String (it moves "
                "Len(S) bytes) and a whole array per statement are not "
                "flagged."),
    "PERF039": ("Collection item removed by index in a loop",
                "Remove by index walks the Collection to the position: "
                "removing 20,000 of 40,000 items with a backward Remove I "
                "loop took 7.9-20 s, 0.4-1 ms per Remove, 820-1,150x "
                "copying the kept items to a new Collection and "
                "8,700-11,800x a Long array (run L). Copy the items to "
                "keep into a new Collection, or an array, in one pass. "
                "MEDIUM when the receiver is not declared As Collection or "
                "the index is an element of a Variant array; Remove by key "
                "(a string, an element of a String array) and a Dictionary "
                "are not flagged."),
    "PERF040": ("String shortened by copying it to itself in a loop",
                "S = Mid$(S, P + 1), or Right$ / Left$ with Len(S), copies "
                "the rest of the string on every pass, so splitting by "
                "head-chopping grows with the square: 18-31x an InStr from "
                "a moving start at 10,000 tokens, 58-69x at 30,000 "
                "(run L). Keep S whole and move a start position with "
                "InStr(Start, S, Sep), or Split once (1.4-2.2x the InStr "
                "form). A string assigned afresh earlier in the same pass "
                "is not flagged."),
    "PERF041": ("AddItem inside a loop",
                "Each AddItem on a ListBox or ComboBox cost 12-190 us: "
                "filling 5,000 items was 97-128x (ListBox) and 29-61x "
                "(ComboBox) one .List = Arr assignment of a Variant array; "
                "hiding the control while filling saved nothing "
                "(0.9-1.16x, run L). Fill an array in the loop and assign "
                ".List once."),
    "PERF042": ("And / Or in a loop with a costly operand",
                "And and Or evaluate both sides: If A And Cells(R, "
                "1).Value2 > 0 reads the cell even when A is False. With A "
                "False, a nested If was 770-1,750x faster when the other "
                "operand read a cell and 7.5-9.5x when it called a "
                "function (run L). Nest the tests, the cheap or most often "
                "False one first (If A Then If Cond Then), or use ElseIf "
                "for Or. Built-in functions do not count as costly."),
}

DEFAULT_SEVERITY = {
    "PERF001": "MEDIUM", "PERF002": "HIGH", "PERF003": "HIGH",
    "PERF004": "MEDIUM", "PERF005": "HIGH", "PERF006": "LOW",
    "PERF007": "HIGH", "PERF008": "HIGH", "PERF009": "HIGH",
    "PERF010": "HIGH", "PERF011": "LOW", "PERF012": "MEDIUM",
    "PERF013": "HIGH", "PERF014": "LOW", "PERF015": "LOW",
    "PERF016": "LOW", "PERF017": "LOW", "PERF018": "LOW",
    "PERF019": "HIGH", "PERF020": "HIGH", "PERF021": "MEDIUM",
    "PERF022": "MEDIUM", "PERF023": "INFO", "PERF024": "LOW",
    "PERF025": "LOW", "PERF026": "MEDIUM", "PERF027": "LOW",
    "PERF028": "MEDIUM", "PERF029": "LOW", "PERF030": "MEDIUM",
    "PERF031": "LOW", "PERF032": "HIGH", "PERF033": "MEDIUM",
    "PERF034": "HIGH", "PERF035": "LOW", "PERF036": "MEDIUM",
    "PERF037": "HIGH", "PERF038": "HIGH", "PERF039": "HIGH",
    "PERF040": "HIGH", "PERF041": "MEDIUM", "PERF042": "MEDIUM",
}

# Rules that report a statement because it runs inside a loop. Their
# severity drops one level when every open loop is small and fixed.
IN_LOOP_RULES = {
    "PERF002", "PERF003", "PERF004", "PERF005", "PERF007", "PERF008",
    "PERF009", "PERF010", "PERF011", "PERF016", "PERF018", "PERF019",
    "PERF020", "PERF021", "PERF024", "PERF026", "PERF027", "PERF028",
    "PERF029", "PERF030", "PERF036", "PERF038", "PERF039", "PERF040",
    "PERF041", "PERF042",
}
SMALL_LOOP_PASSES = 10

# What a rule detects: a call into the Excel object model ("workbook", Excel
# only), or a cost inside VBA itself ("vba", any VBA host). Category is not
# impact: severity says how much a finding usually costs.
CATEGORIES = ("workbook", "vba")
WORKBOOK_RULES = {
    "PERF001", "PERF002", "PERF005", "PERF006", "PERF007", "PERF008",
    "PERF010", "PERF012", "PERF013", "PERF021", "PERF022", "PERF030",
    "PERF034",
}
CATEGORY = {rule: "workbook" if rule in WORKBOOK_RULES else "vba"
            for rule in RULES}


@dataclass
class Finding:
    file: str
    line: int
    rule: str
    severity: str
    title: str
    hint: str
    code: str
    procedure: str = ""
    category: str = ""
    id: str = ""       # stable across line shifts (see finding_ids)


@dataclass
class Statement:
    line: int          # physical line number (1-based) of the logical line
    text: str          # code, comments removed, string contents blanked
    raw: str           # code, comments removed, strings kept
    suppress: set = field(default_factory=set)   # rule ids, or {"*"}


@dataclass
class Loop:
    kind: str                  # FOR / DO / WHILE
    counter: str = ""
    count_source: str = ""     # X in "For i = 1 To X.Count"
    appended: set = field(default_factory=set)   # PERF003 already reported
    block_depth: int = 0       # If / Select blocks open when the loop began
    reset: set = field(default_factory=set)      # assigned afresh this pass
    small: bool = False        # literal bounds, at most SMALL_LOOP_PASSES
    keys: set = field(default_factory=set)  # X = A(i): a value of this pass
    fixed: bool = False        # literal bounds, any number of passes
    doubled: set = field(default_factory=set)    # X = X * 2 in this loop
    grown: set = field(default_factory=set)      # (capacity, If scope)
    padding: list = field(default_factory=list)  # PERF003 Space$ appends
    resized: list = field(default_factory=list)  # PERF004 exempted ReDims
    reassigned: set = field(default_factory=set)  # set other than by growth
    set_each_pass: set = field(default_factory=set)  # N = 0, every pass
    api_calls: list = field(default_factory=list)  # PERF027 (stmt, name, sev)
    polls: bool = False        # DoEvents in this loop's own body
    writes: list = field(default_factory=list)  # (array, index text)
    stepped: set = field(default_factory=set)   # X = X + 1 in this loop
    joins: list = field(default_factory=list)  # PERF028 (stmt, array, sev)
    each: bool = False         # For Each: no index counter (PERF039)


@dataclass
class ByValProcedure:
    """A procedure with ByVal Variant parameters the body may index."""
    name: str
    header: Statement
    params: list                                 # lower-case names
    indexed: set = field(default_factory=set)
    walked: set = field(default_factory=set)     # For ... To UBound(X) / In X
    two_d: set = field(default_factory=set)      # X(i, j)


# --------------------------------------------------------------------------
# Lexing
# --------------------------------------------------------------------------

def split_comment(line: str) -> tuple[str, str]:
    """Return (code, comment) splitting at the first apostrophe outside a
    string literal. Handles Rem at statement start."""
    in_string = False
    for index, char in enumerate(line):
        if char == '"':
            in_string = not in_string
        elif char == "'" and not in_string:
            return line[:index], line[index + 1:]
    if re.match(r"^\s*Rem(\s|$)", line, re.IGNORECASE):
        return "", line
    return line, ""


def blank_strings(code: str) -> str:
    """Replace string literal contents with nothing, keeping the quotes."""
    return re.sub(r'"[^"]*"', '""', code)


def split_statements(code: str) -> list[str]:
    """Split a logical line on ':' separators outside strings (not ':=')."""
    parts, current, in_string = [], [], False
    for index, char in enumerate(code):
        if char == '"':
            in_string = not in_string
        if (char == ":" and not in_string
                and not code[index + 1:index + 2] == "="):
            parts.append("".join(current))
            current = []
            continue
        current.append(char)
    parts.append("".join(current))
    return [part for part in parts if part.strip()]


def parse_suppress(comment: str) -> set:
    match = re.search(r"perf-ignore(?:\s*:\s*([A-Z0-9 ,]+))?", comment,
                      re.IGNORECASE)
    if not match:
        return set()
    if not match.group(1):
        return {"*"}
    return {rule.strip().upper() for rule in match.group(1).split(",")
            if rule.strip()}


def read_statements(path: Path) -> list[Statement]:
    raw_bytes = path.read_bytes()
    try:
        text = raw_bytes.decode("utf-8")
    except UnicodeDecodeError:
        text = raw_bytes.decode("cp1252", errors="replace")
    lines = text.replace("\r\n", "\n").replace("\r", "\n").split("\n")

    # Skip the .frm designer block and the Attribute header: code starts
    # after the first run of Attribute lines.
    start = next((i for i, l in enumerate(lines)
                  if l.startswith("Attribute ")), 0)
    while start < len(lines) and lines[start].startswith("Attribute "):
        start += 1

    statements: list[Statement] = []
    buffer_code, buffer_comment, first_line = [], [], None
    for number, line in enumerate(lines[start:], start=start + 1):
        code, comment = split_comment(line)
        if first_line is None:
            first_line = number
        buffer_comment.append(comment)
        stripped = code.rstrip()
        if stripped.endswith(" _") or stripped == "_":
            buffer_code.append(stripped[:-1])
            continue
        buffer_code.append(code)
        logical = " ".join(part.strip() for part in buffer_code)
        suppress = parse_suppress(" ".join(buffer_comment))
        for part in split_statements(logical):
            raw = part.strip()
            raw = re.sub(r"^\d+\s+", "", raw)       # numeric line label
            statements.append(Statement(first_line, blank_strings(raw), raw,
                                        suppress))
        buffer_code, buffer_comment, first_line = [], [], None
    return statements


# --------------------------------------------------------------------------
# Patterns
# --------------------------------------------------------------------------

I = re.IGNORECASE
PROC_START = re.compile(
    r"^(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?"
    r"(Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)", I)
PROC_END = re.compile(r"^End\s+(Sub|Function|Property)\b", I)
FOR_START = re.compile(
    r"^For\s+(?:Each\s+(\w+)|(\w+)\s*=.*?\bTo\b\s*(.+?)(?:\s+Step\b.*)?$)", I)
NEXT = re.compile(r"^Next\b(.*)$", I)
DO_START = re.compile(r"^Do\b(.*)$", I)
LOOP_END = re.compile(r"^Loop\b(.*)$", I)
WHILE_START = re.compile(r"^While\b", I)
WEND = re.compile(r"^Wend\b", I)

SELECT_ACTIVATE = re.compile(r"\.(Select|Activate)\b(?!\s*=)", I)
SELECTION_READ = re.compile(r"\bSelection\b|\bActiveCell\b", I)
OBJECT_MODEL = re.compile(
    r"\b(Cells|Range)\s*\(|\.(Value2?|Formula\w*|Offset|Resize|Interior|"
    r"Font|NumberFormat\w*|HasFormula|UsedRange)\b", I)
SHEET_WRITE = re.compile(
    r"^(?!(?:If|ElseIf|Do|Loop|While|Case|Select|For|Debug)\b)"
    r"[\w.()\s,]*?(?:\b(?:Cells|Range)\s*\([^=]*\)[\w.]*|"
    r"\.(?:Value2?|Formula\w*))\s*=", I)
CONCAT = re.compile(r"^(?:Let\s+)?([\w.]+)\s*=\s*\1\s*&", I)
# S = S + X builds a string too when S is a String, or a Variant given text.
CONCAT_PLUS = re.compile(r"^(?:Let\s+)?([\w.]+)\s*=\s*\1\s*\+(.*)$", I)
TEXT_OPERAND = re.compile(
    r'""|\$\s*\(|\b(?:Chr|ChrW|Str|CStr|vbCrLf|vbCr|vbLf|vbTab|vbNewLine|'
    r"vbNullChar|vbNullString)\b", I)
NUMERIC_TYPES = {"byte", "integer", "long", "longlong", "longptr", "single",
                 "double", "currency", "decimal", "date", "boolean"}
DECLARE_NAME = re.compile(
    r"^(?:(?:Public|Private)\s+)?Declare\s+(?:PtrSafe\s+)?"
    r"(?:Function|Sub)\s+(\w+)", I)
JOIN_CALL = re.compile(r"(?<![\w.])(?:VBA\.)?Join\s*\(\s*(\w+)", I)
JOIN_IN_INSTR = re.compile(r"\bInStr(?:Rev)?\b.*\bJoin\s*\(", I)
ELEMENT_WRITE = re.compile(r"^(?:Let\s+)?(\w+)\s*\(([^=]*)\)\s*=", I)
DATE_FORMAT_CALL = re.compile(
    r"(?<![\w.])(?:VBA\.)?(?:DateDiff|DatePart|Format\$?)\s*\(", I)
STATUS_BAR = re.compile(r"\.StatusBar\s*=(?!\s*False\b)", I)
# A string literal is matched first, so text inside one is skipped.
CHARSET = re.compile(
    r'"[^"]*"|(?:(?<![\w.])(\w+))?\.Charset\s*=\s*"([^"]*)"', I)
UTF8 = re.compile(r"^utf-?8$", I)
READ_TEXT = re.compile(r"(?:(?<![\w.])(\w+))?\.ReadText\b", I)
WITH_START = re.compile(r"^With\s+(.+)$", I)
WITH_END = re.compile(r"^End\s+With\b", I)
ASSIGN = re.compile(r"^(?:Let\s+)?([\w.]+)\s*=", I)
REDIM_PRESERVE = re.compile(r"^(?:If\b.*?\bThen\s+)?ReDim\s+Preserve\b(.*)$", I)
# Growing capacity by a factor copies O(n) in total (patterns.md B2): the new
# bound multiplies UBound(...) by a constant, or multiplies by a constant
# under an "If ... UBound(...)" capacity check.
MULTIPLIED = re.compile(r"\d\s*\*|\*\s*\d")
UBOUND_TIMES = re.compile(
    r"\bUBound\s*\([^()]*\)\s*\*\s*\d|\d\s*\*\s*UBound\s*\(", I)
UBOUND = re.compile(r"\bUBound\s*\(", I)
BLOCK_IF = re.compile(r"^If\b(.*)\bThen$", I)
BLOCK_ELSEIF = re.compile(r"^ElseIf\b(.*)\bThen$", I)
BLOCK_ELSE = re.compile(r"^Else$", I)
BLOCK_SELECT = re.compile(r"^Select\s+Case\b", I)
BLOCK_END = re.compile(r"^End\s+(?:If|Select)\b", I)
DELETE_INSERT = re.compile(
    r"\b(?:Rows|Columns|Cells|Range|EntireRow|EntireColumn)\b.*"
    r"\.(?:Delete|Insert)\b|\.(?:Delete|Insert)\s+Shift\s*:=", I)
CLIPBOARD = re.compile(r"\.(Copy|Cut)\s*$|\.(PasteSpecial|Paste)\b", I)
LOOKUP = re.compile(
    r"\b(?:WorksheetFunction|Application)\s*\.\s*"
    r"(VLookup|HLookup|XLookup|Match|XMatch|Index|CountIfs?|SumIfs?|"
    r"AverageIfs?|Lookup)\b|\.(Find|FindNext)\s*\(", I)
EVALUATE = re.compile(r"\bEvaluate\s*\(|\[[A-Za-z]{1,3}\$?\d+\]", I)
DOEVENTS = re.compile(r"\bDoEvents\b", I)
# A DoEvents under a counter or clock test runs only now and then.
THROTTLE = re.compile(
    r"\bMod\b|\bGetInputState\s*\(|\bTimer\b|\bGetTickCount\w*\s*\(|"
    r"\btimeGetTime\s*\(", I)
INLINE_IF = re.compile(r"^If\b(.*?)\bThen\s+(?=\S)", I)
COND_IF = re.compile(r"^#If\b(.*?)(?:\bThen\b.*)?$", I)
COND_ELSEIF = re.compile(r"^#ElseIf\b(.*?)(?:\bThen\b.*)?$", I)
COND_ELSE = re.compile(r"^#Else\b", I)
COND_END = re.compile(r"^#End\s*If\b", I)
# PERF032: the 64-bit constants, and a branch that runs only without them.
# A condition made only of VBA7 and Win64 (joined by And / Or): its #Else
# runs only on 32-bit or pre-VBA7 Office. Anything else (VBA7 And Mac) may
# also run on 64-bit Windows.
BITNESS = re.compile(
    r"^\s*\(?\s*(?:VBA7|Win64)(?:\s+(?:And|Or)\s+(?:VBA7|Win64))*\s*\)?\s*$",
    I)
NOT_BITNESS = re.compile(r"^\s*Not\s+\(?\s*(?:VBA7|Win64)\s*\)?\s*$", I)
PTR_SAFE = re.compile(r"\bDeclare\s+PtrSafe\b", I)
LONG_PARAM = re.compile(
    r"^(?:Optional\s+)?ByVal\s+(\w+)\s+As\s+Long\b(?!\w)", I)
# Hungarian handle and pointer names (as written: hWnd, lpBuffer, pData).
HANDLE_NAME = re.compile(
    r"^(?:h[A-Z0-9]|hwnd$|hdc$|lp[A-Z]|p[A-Z]|ptr|addr)|"
    r"(?:Handle|Pointer|Address|Ptr)$")
COPY_MEMORY_NAMES = {"copymemory", "rtlmovememory", "movememory"}
COPY_ALIAS = re.compile(r'\bAlias\s+"RtlMoveMemory"', I)
CALL_ARGS = re.compile(r"^(?:Call\s+)?(\w+)\s*(?:\((.*)\)|\s(.*))?$", I)
LITERAL_FOUR = re.compile(r"^4[&]?$")
POINTER_OFFSET = re.compile(
    r"\b(?:VarPtr|ObjPtr|VarPtrArray)\s*\(\s*\w+\s*\)\s*\+\s*\d", I)
# PERF036: an element indexed by a loop counter, and a comparison.
INDEXED = re.compile(r"\b\w+\s*\(([^()]*)\)", I)
COMPARISON = re.compile(r"<>|(?<![<>])=|\bLike\b", I)
END_STATEMENT = re.compile(
    r"(?:^|\bThen\s+|\bElse\s+)End\s*(?:$|\bElse\b)", I)
OPTION_EXPLICIT = re.compile(r"^Option\s+Explicit\b", I)
DEF_TYPE = re.compile(
    r"^Def(Bool|Byte|Int|Lng|LngLng|LngPtr|Cur|Sng|Dbl|Dec|Date|Str|Obj|"
    r"Var)\s+(.+)$", I)
# Any other WorksheetFunction call in a loop (PERF007 MEDIUM, R5).
WORKSHEET_FUNCTION = re.compile(r"\bWorksheetFunction\s*\.\s*\w+", I)
# Worksheet functions take a whole column at no extra cost (run I); these
# Application members do not compute over their arguments.
APP_CALL = re.compile(r"\b(?:WorksheetFunction|Application)\s*\.\s*(\w+)\s*\(", I)
NOT_WORKSHEET_FUNCTION = {
    "caller", "evaluate", "goto", "inputbox", "intersect", "onkey", "ontime",
    "run", "union", "volatile"}
# A capacity variable grown by a factor (X = X * 2) or by a fixed chunk
# (X = X + 1000), not by one.
DOUBLED = re.compile(
    r"^(?:Let\s+)?(\w+)\s*=\s*(?:\1\s*\*\s*(\d+(?:\.\d+)?)|"
    r"(\d+(?:\.\d+)?)\s*\*\s*\1|\1\s*\+\s*\1)\s*$", I)
CHUNK = re.compile(
    r"^(?:Let\s+)?(\w+)\s*=\s*(?:\1\s*\+\s*(\d+)|(\d+)\s*\+\s*\1)\s*$",
    I)
PADDING = re.compile(
    r"^(?:Let\s+)?([\w.]+)\s*=\s*\1\s*&\s*(?:VBA\.)?(?:Space|String)\$?\s*"
    r"\((.*)\)\s*$", I)
# PERF011: cost of creating the object, per pass (runs D and K).
NEW_COLLECTION = re.compile(r"=\s*New\s+(?:VBA\.)?Collection\b", I)
CREATE_DICTIONARY = re.compile(
    r'\bCreateObject\s*\(\s*"Scripting\.Dictionary"', I)
CREATE_MEDIUM = re.compile(
    r'\bCreateObject\s*\(\s*"(?:VBScript\.RegExp|Scripting\.FileSystemObject)"|'
    r"=\s*New\s+(?:VBScript_RegExp_55\.)?RegExp\b|"
    r"=\s*New\s+(?:Scripting\.)?FileSystemObject\b", I)
# PERF024: a loop bound read from the sheet, or Count on a typed variable.
SHEET_BOUND = re.compile(
    r"\.UsedRange\b|\.End\s*\(|\.CurrentRegion\b|"
    r"\b(?:Cells|Range)\s*\(.*(?:\.Count|\.Row)\b", I)
COUNT_ON = re.compile(r"(?<![\w.])(\w+)\.Count\b", I)
DOTTED_COUNT = re.compile(r"\w\.\w+\.Count\b|\)\.Count\b", I)
TYPED_NAME = re.compile(
    r"^(?:(?:Optional|ByVal|ByRef|ParamArray|WithEvents)\s+)*"
    r"(\w+)[%&!#@$^]?\s*(?:\([^)]*\))?\s*As\s+(?:New\s+)?([\w.]+)", I)
CALCULATE = re.compile(r"\.Calculate(Full)?\b|^Calculate\b", I)
CREATE_OBJECT = re.compile(r"\bCreateObject\s*\(|=\s*New\s+\w", I)
RANGE_LITERAL = re.compile(
    r'\b(?:Range|Columns|Rows)\s*\(\s*"([^"]*)"\s*(?:,\s*"([^"]*)"\s*)?\)'
    r'(?:\s*\.\s*(\w+))?', I)
# One Excel call however many cells: formatting a whole column is cheap.
FORMAT_ONLY = {
    "autofit", "borders", "columnwidth", "delete", "font", "group",
    "hidden", "horizontalalignment", "insert", "interior", "numberformat",
    "numberformatlocal", "rowheight", "ungroup", "verticalalignment",
    "wraptext"}
# In a UserForm, .Value / .Font ... are form controls: only an explicit
# Range( / Cells( call reaches the workbook.
FORM_OBJECT_MODEL = re.compile(r"\b(Cells|Range)\s*\(|\.UsedRange\b", I)
FORM_SHEET_WRITE = re.compile(
    r"^(?!(?:If|ElseIf|Do|Loop|While|Case|Select|For|Debug)\b)"
    r"[\w.()\s,]*?\b(?:Cells|Range)\s*\([^=]*\)[\w.]*\s*=", I)
WHOLE_COL_ROW_LITERAL = re.compile(
    r"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+", I)
WHOLE_COL_ROW = re.compile(
    r"\.Entire(?:Column|Row)\.(?:Value|Formula|ClearContents|Find|"
    r"SpecialCells)\b", I)
VOLATILE = re.compile(r"\bApplication\.Volatile\b(?!\s*\(?\s*False)", I)
DECLARATION = re.compile(
    r"^(?:Dim|Private|Public|Static|Global)\s+(?!Const\b|Sub\b|Function\b|"
    r"Property\b|Declare\b|Enum\b|Type\b|Event\b|WithEvents\s+\w+\s+As\b)"
    r"(?:WithEvents\s+)?(.+)$", I)
AS_INTEGER = re.compile(r"\bAs\s+Integer\b", I)
AS_NEW = re.compile(r"\bAs\s+New\b", I)
VARIANT_STRFUNC = re.compile(
    r"(?<![\w.$])(?:VBA\.)?(Left|Right|Mid|Trim|LTrim|RTrim|UCase|LCase|"
    r"Space|Chr|ChrW|Format|Hex|Oct)\s*\(", I)
IIF = re.compile(r"\b(?:IIf|Choose|Switch)\s*\(", I)
DEBUG_PRINT = re.compile(r"^Debug\.Print\b", I)
STATE_OFF = re.compile(
    r"\b(ScreenUpdating|EnableEvents)\s*=\s*False\b|"
    r"\bCalculation\s*=\s*(xlCalculationManual|-4135)\b", I)
STATE_ON = {
    "screenupdating": re.compile(r"\bScreenUpdating\s*=\s*(True|\w+)", I),
    "enableevents": re.compile(r"\bEnableEvents\s*=\s*(True|\w+)", I),
    "calculation": re.compile(
        r"\bCalculation\s*=\s*(?!xlCalculationManual\b|-4135\b)\w+", I),
}
WRITE_GUARD = re.compile(r"\bScreenUpdating\s*=\s*False\b", I)
FOR_LITERAL = re.compile(
    r"^For\s+\w+\s*=\s*(-?\d+)\s+To\s+(-?\d+)(?:\s+Step\s+(-?\d+))?\s*$", I)
FOR_EACH_ARRAY = re.compile(
    r"^For\s+Each\s+\w+\s+In\s+(?:VBA\.)?Array\s*\((.*)\)\s*$", I)
FOR_EACH_IN = re.compile(r"^For\s+Each\s+\w+\s+In\s+(\w+)\s*$", I)
CONST_DECL = re.compile(
    r"^(?:(?:Public|Private|Global)\s+)?Const\s+(.+)$", I)
# PERF037: a statement call (Foo (X), Foo A, (X), Call Foo((X))). Names
# that start a statement other than a call, and built-in statements whose
# argument is not a VBA procedure's parameter.
STATEMENT_CALL = re.compile(r"^(Call\s+)?([A-Za-z]\w*)(\s*)(.*)$", I)
NOT_A_CALL = {
    "appactivate", "attribute", "beep", "call", "case", "chdir", "chdrive",
    "close", "const", "debug", "declare", "deletesetting", "dim", "do",
    "doevents", "else", "elseif", "end", "enum", "erase", "error", "event",
    "exit", "filecopy", "for", "friend", "function", "get", "global",
    "gosub", "goto", "if", "implements", "input", "kill", "let", "line",
    "load", "lock", "loop", "mkdir", "msgbox", "name", "next", "on", "open",
    "option", "print", "private", "property", "public", "put", "raiseevent",
    "randomize", "redim", "rem", "reset", "resume", "return", "rmdir",
    "savesetting", "seek", "select", "sendkeys", "set", "setattr", "shell",
    "static", "stop", "sub", "type", "unload", "unlock", "wend", "while",
    "width", "with", "write"}
PAREN_NAME = re.compile(r"\(\s*([A-Za-z]\w*)\s*\)")
NOT_A_VARIABLE = {"me", "nothing", "true", "false", "empty", "null"}
CONSTANT_NAME = re.compile(r"^(?:vb|xl|ad|mso)[A-Z]")
# PERF038: Get / Put with a record number or an empty one, and a variable.
FILE_IO = re.compile(r"^(?:Get|Put)\s+#?\s*\w+\s*,[^,]*,\s*(.+?)\s*$", I)
# PERF039: Remove on a receiver (or the With receiver).
REMOVE_CALL = re.compile(
    r"^(?:Call\s+)?(\w*)\s*\.\s*Remove\s*(?:\((.*)\)|\s+(.+))$", I)
KEY_ARGUMENT = re.compile(r'""|&|\bC?Str\$?\s*\(', I)
DICTIONARY_TYPES = {"object", "dictionary", "scripting.dictionary"}
COLLECTION_TYPES = {"collection", "vba.collection"}
# PERF040: S = Mid$(S, ...) / Right$(S, ...) / Left$(S, ...).
CHOP = re.compile(
    r"^(?:Let\s+)?(\w+)\$?\s*=\s*(?:VBA\.)?(Mid|Right|Left)\$?\s*\(", I)
ADD_ITEM = re.compile(r"\.\s*AddItem\b", I)
LOGICAL = re.compile(r"\b(?:And|Or)\b", I)


# --------------------------------------------------------------------------
# Analysis
# --------------------------------------------------------------------------

def split_top_level(text: str) -> list[str]:
    """Split on commas outside parentheses."""
    parts, depth, current = [], 0, []
    for char in text:
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        if char == "," and depth == 0:
            parts.append("".join(current))
            current = []
        else:
            current.append(char)
    parts.append("".join(current))
    return parts


def parenthesized(text: str, open_index: int) -> str | None:
    """Text between the '(' at open_index and its matching ')'."""
    depth = 0
    for index in range(open_index, len(text)):
        if text[index] == "(":
            depth += 1
        elif text[index] == ")":
            depth -= 1
            if depth == 0:
                return text[open_index + 1:index]
    return None


def is_small_loop(code: str) -> bool:
    """For with numeric literal bounds and at most SMALL_LOOP_PASSES passes,
    or For Each over an Array(...) literal of at most that many items."""
    literal = FOR_LITERAL.match(code)
    if literal:
        first, last = int(literal.group(1)), int(literal.group(2))
        step = int(literal.group(3) or 1)
        if step == 0:
            return False
        return max(0, (last - first) // step + 1) <= SMALL_LOOP_PASSES
    items = FOR_EACH_ARRAY.match(code)
    if items:
        inside = items.group(1)
        count = len(split_top_level(inside)) if inside.strip() else 0
        return count <= SMALL_LOOP_PASSES
    return False


def def_letters(spec: str) -> set[str]:
    """Lower-case letters named by a DefXxx list such as 'A-C, X'."""
    letters = set()
    for part in spec.split(","):
        bounds = [b.strip().lower() for b in part.split("-")]
        if len(bounds) == 2 and len(bounds[0]) == len(bounds[1]) == 1:
            letters.update(chr(c) for c in range(ord(bounds[0]),
                                                 ord(bounds[1]) + 1))
        elif len(bounds) == 1 and len(bounds[0]) == 1:
            letters.add(bounds[0])
    return letters


def untyped_signature(header: str) -> list[str]:
    """A Sub/Function/Property header with an untyped parameter (not
    ParamArray, no type suffix), or a Function / Property Get with no
    result type."""
    start = PROC_START.match(header)
    if not start:
        return []
    names = []
    open_index = header.find("(", start.end())
    inside = parenthesized(header, open_index) if open_index >= 0 else None
    for param in split_top_level(inside or ""):
        param = re.sub(r"\s*=.*$", "", param.strip())
        if not param or re.search(r"\bAs\b", param, I) or re.match(
                r"ParamArray\b", param, I):
            continue
        match = re.match(r"(?:(?:Optional|ByVal|ByRef)\s+)*(\w+)([%&!#@$^])?",
                         param, I)
        if match and not match.group(2):
            names.append(match.group(1))
    kind = re.sub(r"\s+", "", start.group(1).lower())
    if kind in ("function", "propertyget") and \
            not re.match(r"[%&!#@$^]", header[start.end():]):
        # After the parameter list, or after the name when there is none
        # (Property Get Count As Long).
        tail = header[open_index + len(inside or "") + 2:] \
            if open_index >= 0 and inside is not None \
            else header[start.end():]
        if not re.search(r"\bAs\b", tail, I):
            names.append(start.group(2))
    return names


def lowered(severity: str) -> str:
    return SEVERITIES[max(0, SEVERITIES.index(severity) - 1)]


def byval_variant_params(header: str) -> list[str]:
    """Lower-case names of ByVal parameters typed Variant or untyped."""
    start = PROC_START.match(header)
    if not start:
        return []
    open_index = header.find("(", start.end())
    if open_index < 0:
        return []
    inside = parenthesized(header, open_index)
    names = []
    for param in split_top_level(inside or ""):
        param = re.sub(r"=.*$", "", param).strip()
        match = re.match(r"(?:Optional\s+)?ByVal\s+(\w+[%&!#@$^]?)\s*(\(\s*\))?"
                         r"\s*(?:As\s+(\w+))?\s*$", param, I)
        if not match or match.group(2):
            continue
        name, typed = match.group(1), match.group(3)
        if re.search(r"[%&!#@$^]$", name):
            continue
        if typed is None or typed.lower() == "variant":
            names.append(name.lower())
    return names


def finding_ids(findings: list[Finding]) -> None:
    """Give each finding an id from its file name, rule, procedure and
    normalized code, numbered when the same key repeats in a file. No line
    number, so an edit elsewhere in the file keeps the id."""
    seen: dict[tuple[str, str], int] = {}
    for f in sorted(findings, key=lambda f: (f.file, f.line, f.rule)):
        key = "\x00".join((Path(f.file).name.lower(), f.rule,
                           f.procedure.lower(),
                           " ".join(f.code.split()).lower()))
        count = seen[f.file, key] = seen.get((f.file, key), 0) + 1
        digest = hashlib.sha1(f"{key}\x00{count}".encode("utf-8"))
        f.id = digest.hexdigest()[:12]


def declared_names_without_type(declaration: str) -> list[str]:
    """Names in a Dim list with no 'As' clause (ignores type suffixes)."""
    names, depth, current = [], 0, []
    for char in declaration:
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        if char == "," and depth == 0:
            names.append("".join(current))
            current = []
        else:
            current.append(char)
    names.append("".join(current))
    untyped = []
    for item in names:
        item = item.strip()
        if not item or re.search(r"\bAs\b", item, I):
            continue
        match = re.match(r"(\w+[%&!#@$^]?)", item)
        if match and not re.search(r"[%&!#@$^]$", match.group(1)):
            untyped.append(match.group(1))
    return untyped


def declared_types(items: str) -> dict[str, str]:
    """Lower-case name -> lower-case type for each 'Name As Type' in a
    declaration or parameter list."""
    types = {}
    for item in split_top_level(items):
        match = TYPED_NAME.match(item.strip())
        if match:
            types[match.group(1).lower()] = match.group(2).lower()
    return types


def redim_upper_bound(redim_tail: str) -> str:
    """Upper bound of the last dimension of the first array in the text
    after 'ReDim Preserve' (lower case), or ''."""
    open_index = redim_tail.find("(")
    inside = parenthesized(redim_tail, open_index) if open_index >= 0 else None
    if not inside:
        return ""
    last = split_top_level(inside)[-1]
    return re.split(r"\bTo\b", last, flags=I)[-1].strip().lower()


def whole_column_in_worksheet_function(raw: str, start: int) -> bool:
    """True when the text at start is an argument of a worksheet function
    (WorksheetFunction.X(...) or Application.X(...))."""
    for call in APP_CALL.finditer(raw):
        if call.group(1).lower() in NOT_WORKSHEET_FUNCTION:
            continue
        open_index = call.end() - 1
        inside = parenthesized(raw, open_index)
        if inside is not None and open_index < start <= open_index + len(
                inside):
            return True
    return False


def outside_parentheses(text: str) -> str:
    """The text with the contents of every parenthesized group removed
    (the parentheses stay): what a top-level operand looks like."""
    kept, depth = [], 0
    for char in text:
        if char == ")":
            depth = max(0, depth - 1)
        if depth == 0:
            kept.append(char)
        if char == "(":
            depth += 1
    return "".join(kept)


def declared_kinds(items: str) -> dict[str, tuple[str, str]]:
    """Lower-case name -> (kind, type) for each item of a declaration or
    parameter list. Kind is 'array', 'string', 'variant', 'scalar' or
    'object' (any other type: a class, a library object or a UDT)."""
    kinds = {}
    for item in split_top_level(items):
        item = re.sub(r"\s*=.*$", "", item.strip())
        match = re.match(
            r"((?:(?:Optional|ByVal|ByRef|ParamArray|WithEvents)\s+)*)"
            r"(\w+)([%&!#@$^])?\s*(\()?", item, I)
        if not match:
            continue
        name = match.group(2).lower()
        typed = re.search(r"\bAs\s+(?:New\s+)?([\w.]+)", item, I)
        kind_of = typed.group(1).lower() if typed else (
            "string" if match.group(3) == "$" else "")
        if match.group(4) or re.search(r"\bParamArray\b", match.group(1),
                                       I):
            kind = "array"
        elif match.group(3):
            kind = "string" if match.group(3) == "$" else "scalar"
        elif not typed or kind_of == "variant":
            kind = "variant"
        elif kind_of == "string":
            kind = "string"
        elif kind_of in NUMERIC_TYPES:
            kind = "scalar"
        else:
            kind = "object"
        kinds[name] = (kind, kind_of)
    return kinds


def unwrap_condition(condition: str) -> str:
    """A condition without a leading Not and enclosing parentheses."""
    text = condition.strip()
    while True:
        negation = re.match(r"Not\b\s*", text, re.I)
        if negation:
            text = text[negation.end():].strip()
            continue
        if not text.startswith("("):
            return text
        depth = 0
        for index, char in enumerate(text):
            depth += (char == "(") - (char == ")")
            if depth == 0:
                break
        if index != len(text) - 1:
            return text
        text = text[1:-1].strip()


def logical_operands(condition: str) -> list[str]:
    """The operands of the And / Or of a condition, also inside an
    enclosing group or a Not: VBA evaluates every one of them."""
    condition = unwrap_condition(condition)
    parts, depth, start = [], 0, 0
    for index, char in enumerate(condition):
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif depth == 0:
            word = LOGICAL.match(condition, index)
            if word and (index == 0 or not (
                    condition[index - 1].isalnum()
                    or condition[index - 1] == "_")):
                parts.append(condition[start:index])
                start = word.end()
    parts.append(condition[start:])
    if len(parts) < 2:
        return [part for part in parts if part.strip()]
    operands = []
    for part in parts:
        if part.strip():
            inner = logical_operands(part)
            operands.extend(inner if len(inner) >= 2 else [part])
    return operands


def check_file(path: Path) -> list[Finding]:
    findings: list[Finding] = []
    statements = read_statements(path)
    procedure = ""
    loops: list[Loop] = []
    proc_has_write_in_loop: Statement | None = None
    write_in_small_loop = False
    proc_has_guard = False
    byval: ByValProcedure | None = None
    byval_procs: list[ByValProcedure] = []
    loop_code: list[tuple[str, str]] = []    # (procedure, code) run in a loop
    proc_state_off: dict[str, Statement] = {}
    proc_state_on: set[str] = set()
    reported_depth = False
    blocks: list[str] = []     # conditions of the open If / Select blocks
    cond_depth = 0             # open #If blocks
    # One frame per open #If: (the branch's condition, the conditions of
    # the branches before it, which are false in this one).
    cond_frames: list[tuple[str, list[str]]] = []
    typed_letters: set[str] = set()   # first letters a DefXxx types
    for st in statements:
        deftype = DEF_TYPE.match(st.text.strip())
        if deftype and deftype.group(1).lower() != "var":
            typed_letters |= def_letters(deftype.group(2))
    copy_apis = set(COPY_MEMORY_NAMES) | {
        match.group(1).lower() for match, st in (
            (DECLARE_NAME.match(st.text.strip()), st) for st in statements)
        if match and COPY_ALIAS.search(st.raw)}
    proc_ends: list[Statement] = []   # End statements in this procedure
    inline_if_line = 0         # line of the last single-line If ... Then x
    inline_if_condition = ""
    inline_else = False        # Else seen on that line
    block_ids: list[int] = []  # one id per open If / Select branch
    block_serial = 0
    module_types: dict[str, str] = {}
    declared_apis = {match.group(1).lower() for match in (
        DECLARE_NAME.match(stmt.text.strip()) for stmt in statements)
        if match}
    charsets: dict[tuple[str, str], bool] = {}  # stream -> set to UTF-8
    withs: list[str] = []      # receivers of the open With blocks
    proc_types: dict[str, str] = {}
    # PERF037-PERF039: what each declared name holds.
    module_kinds: dict[str, tuple[str, str]] = {}
    proc_kinds: dict[str, tuple[str, str]] = {}
    # PERF037, PERF042: procedures of this file, and the functions.
    file_procedures = {m.group(2).lower(): m.group(1).lower() for m in (
        PROC_START.match(st.text.strip()) for st in statements) if m}
    file_functions = {name for name, kind in file_procedures.items()
                      if re.sub(r"\s+", "", kind) in ("function",
                                                      "propertyget")}
    is_form = path.suffix.lower() == ".frm"
    object_model = FORM_OBJECT_MODEL if is_form else OBJECT_MODEL
    sheet_write = FORM_SHEET_WRITE if is_form else SHEET_WRITE

    def add(rule: str, stmt: Statement, severity: str | None = None) -> bool:
        if "*" in stmt.suppress or rule in stmt.suppress:
            return False
        if any(f.rule == rule and f.line == stmt.line for f in findings):
            return False
        title, hint = RULES[rule]
        findings.append(Finding(str(path), stmt.line, rule,
                                severity or DEFAULT_SEVERITY[rule], title,
                                hint, stmt.raw[:120], procedure,
                                CATEGORY[rule]))
        return True

    state_off: list[tuple[str, Statement, str]] = []
    state_on: set[str] = set()

    def close_loop(loop: Loop) -> None:
        # PERF003: a Space$ append that grows a buffer by a size the loop
        # doubles runs about log2(n) times; any other one is reported.
        # A size or capacity also assigned another way in the loop (Cap =
        # 100 on every pass) does not grow across passes.
        for name, size, stmt, severity in loop.padding:
            if (size not in loop.doubled or size in loop.reassigned) \
                    and name not in loop.appended:
                add("PERF003", stmt, severity)
                loop.appended.add(name)
        for bound, stmt, severity in loop.resized:
            if bound in loop.reassigned:
                add("PERF004", stmt, severity)
        # PERF028: Join of an array this loop fills, at its counter or at an
        # index it steps (N = N + 1: Parts(N) = X).
        # An index reset on every pass (N = 0 on each row) is bounded.
        steps = (loop.stepped - loop.set_each_pass) | (
            {loop.counter.lower()} if loop.counter else set())
        filled = {array for array, index in loop.writes
                  if steps & {word.lower()
                              for word in re.findall(r"\w+", index)}}
        for stmt, array, severity in loop.joins:
            if array in filled:
                add("PERF028", stmt, severity)
        # PERF027: MEDIUM for Sleep, and for a loop that polls with DoEvents.
        for stmt, name, small in loop.api_calls:
            severity = "MEDIUM" if name == "sleep" or loop.polls else "LOW"
            add("PERF027", stmt, lowered(severity) if small else severity)

    def close_procedure(stmt: Statement) -> None:
        while loops:
            close_loop(loops.pop())
        if proc_has_write_in_loop is not None and not proc_has_guard:
            add("PERF021", proc_has_write_in_loop,
                lowered(DEFAULT_SEVERITY["PERF021"])
                if write_in_small_loop else None)
        if byval is not None and byval.indexed:
            byval_procs.append(byval)
        for key, off_stmt in proc_state_off.items():
            state_off.append((key, off_stmt, procedure))
        state_on.update(proc_state_on)
        # PERF034: End skips the restore of the state this procedure set.
        if proc_state_off:
            for end_stmt in proc_ends:
                add("PERF034", end_stmt)
        proc_ends.clear()

    def legacy_branch() -> bool:
        """Inside a #If branch that runs only without VBA7 or Win64."""
        return any(NOT_BITNESS.match(condition) or any(
            BITNESS.match(prior) for prior in priors)
            for condition, priors in cond_frames)

    def kind_of(name: str) -> tuple[str, str] | None:
        """What a name declared in this procedure or module holds."""
        name = name.lower()
        return proc_kinds.get(name) or module_kinds.get(name)

    # PERF035: Option Explicit anywhere in the module.
    first = next((st for st in statements if st.text.strip()), None)
    if first and not any(OPTION_EXPLICIT.match(st.text.strip())
                         for st in statements):
        add("PERF035", first)

    for stmt in statements:
        code = stmt.text.strip()
        if not code:
            continue

        start = PROC_START.match(code)
        if start and not code.lower().startswith(("declare", "end")):
            procedure = start.group(2)
            loops = []
            proc_has_write_in_loop = None
            write_in_small_loop = False
            proc_has_guard = False
            params = byval_variant_params(code)
            open_index = code.find("(", start.end())
            proc_types = declared_types(
                parenthesized(code, open_index) or "") \
                if open_index >= 0 else {}
            proc_kinds = declared_kinds(
                parenthesized(code, open_index) or "") \
                if open_index >= 0 else {}
            byval = ByValProcedure(procedure, stmt, params) if params else None
            proc_state_off, proc_state_on = {}, set()
            reported_depth = False
            blocks = []
            withs = []
            if AS_INTEGER.search(code):
                add("PERF015", stmt)
            if [name for name in untyped_signature(code)
                    if name[0].lower() not in typed_letters]:
                add("PERF014", stmt)
            continue
        if PROC_END.match(code):
            close_procedure(stmt)
            procedure = ""
            loops = []
            byval = None
            continue

        # Conditional compilation (#If ... #End If)
        if COND_IF.match(code):
            cond_depth += 1
            cond_frames.append((COND_IF.match(code).group(1), []))
            continue
        if (COND_ELSEIF.match(code) or COND_ELSE.match(code)) and cond_frames:
            condition, priors = cond_frames[-1]
            elseif = COND_ELSEIF.match(code)
            cond_frames[-1] = (elseif.group(1) if elseif else "",
                               priors + [condition])
            continue
        if COND_END.match(code):
            cond_depth = max(0, cond_depth - 1)
            if cond_frames:
                cond_frames.pop()
            continue

        # PERF032: a Declare that 64-bit Office cannot run safely.
        if DECLARE_NAME.match(code):
            if not legacy_branch():
                if not PTR_SAFE.search(code):
                    add("PERF032", stmt, "HIGH")
                else:
                    open_index = code.find("(")
                    params = parenthesized(code, open_index) \
                        if open_index >= 0 else None
                    if any(LONG_PARAM.match(param.strip()) and
                           HANDLE_NAME.search(
                               LONG_PARAM.match(param.strip()).group(1))
                           for param in split_top_level(params or "")):
                        add("PERF032", stmt, "MEDIUM")
            continue

        # Constants hold a number or a text: never an array to copy.
        constant = CONST_DECL.match(code)
        if constant:
            for item in split_top_level(constant.group(1)):
                name = re.match(r"\s*(\w+)", item)
                if name:
                    (proc_kinds if procedure else module_kinds)[
                        name.group(1).lower()] = ("scalar", "const")
            continue

        # Declarations (module level and inside procedures)
        declaration = DECLARATION.match(code)
        if declaration and not PROC_START.match(code):
            body = declaration.group(1)
            (proc_types if procedure else module_types).update(
                declared_types(body))
            (proc_kinds if procedure else module_kinds).update(
                declared_kinds(re.sub(r"^(?:Shared\s+)", "", body)))
            if [name for name in declared_names_without_type(body)
                    if name[0].lower() not in typed_letters]:
                add("PERF014", stmt)
            if AS_INTEGER.search(body):
                add("PERF015", stmt)
            if AS_NEW.search(body):
                add("PERF017", stmt)
            continue

        if not procedure:
            continue

        # Conditional blocks (an assignment inside one is not a reset)
        if BLOCK_IF.match(code) or BLOCK_SELECT.match(code):
            block = BLOCK_IF.match(code)
            blocks.append(block.group(1) if block else "")
            block_serial += 1
            block_ids.append(block_serial)
        elif BLOCK_ELSEIF.match(code) and blocks:
            blocks[-1] = BLOCK_ELSEIF.match(code).group(1)
            block_serial += 1
            block_ids[-1] = block_serial
        elif BLOCK_ELSE.match(code) and blocks:
            blocks[-1] = ""
            block_serial += 1
            block_ids[-1] = block_serial
        elif BLOCK_END.match(code) and blocks:
            blocks.pop()
            block_ids.pop()

        # Loop structure
        header_is_for = False
        condition_each_pass = False
        closing = 0
        match_for = FOR_START.match(code)
        if match_for:
            counter = match_for.group(2) or match_for.group(1) or ""
            bound = (match_for.group(3) or "").strip()
            count_source = ""
            count_match = re.match(r"([\w.]+)\.Count\b", bound, I)
            if count_match:
                count_source = count_match.group(1)
            loops.append(Loop("FOR", counter, count_source,
                              block_depth=len(blocks),
                              small=is_small_loop(code),
                              fixed=bool(FOR_LITERAL.match(code)),
                              each=bool(match_for.group(1))))
            header_is_for = True
        elif DO_START.match(code):
            loops.append(Loop("DO", block_depth=len(blocks)))
            condition_each_pass = bool(DO_START.match(code).group(1).strip())
        elif WHILE_START.match(code):
            loops.append(Loop("WHILE", block_depth=len(blocks)))
            condition_each_pass = True
        else:
            next_match = NEXT.match(code)
            if next_match:
                counters = [c for c in next_match.group(1).split(",")
                            if c.strip()]
                closing = max(1, len(counters))
            elif LOOP_END.match(code):
                closing = 1
                condition_each_pass = bool(
                    LOOP_END.match(code).group(1).strip())
            elif WEND.match(code):
                closing = 1

        in_loop = bool(loops) and not header_is_for
        depth = len(loops)
        if len(loops) > (1 if header_is_for else 0):
            loop_code.append((procedure, code))

        if byval is not None:
            for name in byval.params:
                quoted = re.escape(name)
                uses = list(re.finditer(rf"(?<![\w.]){quoted}\s*\(", code, I))
                if uses or re.search(
                        rf"\b[LU]Bound\s*\(\s*{quoted}\s*[,)]", code, I):
                    byval.indexed.add(name)
                for use in uses:
                    inside = parenthesized(code, code.index("(", use.start()))
                    if inside is not None and len(split_top_level(inside)) > 1:
                        byval.two_d.add(name)
                each = FOR_EACH_IN.match(code)
                if (match_for and re.search(
                        rf"\bUBound\s*\(\s*{quoted}\s*[,)]",
                        match_for.group(3) or "", I)) or (
                        each and each.group(1).lower() == name):
                    byval.walked.add(name)

        def add_in_loop(rule: str, stmt: Statement,
                        severity: str | None = None) -> bool:
            if loops and all(loop.small for loop in loops):
                severity = lowered(severity or DEFAULT_SEVERITY[rule])
            return add(rule, stmt, severity)

        if depth >= 3 and not reported_depth:
            add("PERF023", stmt)
            reported_depth = True

        # Rules that apply anywhere in a procedure
        # PERF034: End (the statement, not End If / End Sub).
        if END_STATEMENT.search(code):
            proc_ends.append(stmt)
        # PERF033: CopyMemory with a 4-byte length or a fixed pointer offset.
        # Both branches of a single-line If (If F Then X = 1 Else Copy...).
        for branch in re.split(r"\bElse\b", INLINE_IF.sub("", code),
                               flags=I):
            call = CALL_ARGS.match(branch.strip())
            if call and call.group(1).lower() in copy_apis:
                args = split_top_level(call.group(2) or call.group(3) or "")
                if (len(args) == 3 and LITERAL_FOUR.match(args[2].strip())) \
                        or any(POINTER_OFFSET.search(arg) for arg in args):
                    add("PERF033", stmt)
        # PERF037: a variable in extra parentheses as a call argument.
        call = STATEMENT_CALL.match(INLINE_IF.sub("", code).strip())
        arguments: list[str] = []
        if call and call.group(1):
            open_index = call.group(4).find("(")
            inside = parenthesized(call.group(4), open_index) \
                if call.group(4).startswith("(") else None
            if inside is not None and \
                    call.group(4)[len(inside) + 2:].strip() == "":
                arguments = split_top_level(inside)
        elif call and call.group(3) and call.group(4) and \
                call.group(2).lower() not in NOT_A_CALL and \
                "=" not in outside_parentheses(call.group(4)):
            arguments = split_top_level(call.group(4))
        levels = []
        for argument in arguments:
            wrapped = PAREN_NAME.fullmatch(argument.strip())
            if not wrapped:
                continue
            name = wrapped.group(1)
            if name.lower() in NOT_A_VARIABLE or CONSTANT_NAME.match(name) \
                    or name.lower() in file_procedures:
                continue
            kind = kind_of(name)
            if kind is None:
                levels.append("LOW")
            elif kind[0] in ("array", "object"):
                levels.append("HIGH")
            elif kind[0] in ("string", "variant"):
                levels.append("MEDIUM")
        if levels:
            add("PERF037", stmt, max(levels, key=SEVERITIES.index))
        if SELECT_ACTIVATE.search(code):
            add("PERF001", stmt, "HIGH" if in_loop else None)
        elif SELECTION_READ.search(code):
            add("PERF001", stmt, "MEDIUM" if in_loop else "LOW")
        if CLIPBOARD.search(code):
            add("PERF006", stmt, "HIGH" if in_loop else None)
        # A whole column read into VBA costs time; formatting it, or passing
        # it to a worksheet function, does not (run I).
        if WHOLE_COL_ROW.search(code) or any(
                any(WHOLE_COL_ROW_LITERAL.fullmatch(literal)
                    for literal in literal_match.group(1, 2) if literal)
                and (literal_match.group(3) or "").lower() not in FORMAT_ONLY
                and not (literal_match.group(3) is None
                         and whole_column_in_worksheet_function(
                             stmt.raw, literal_match.start()))
                for literal_match in RANGE_LITERAL.finditer(stmt.raw)):
            add("PERF012", stmt)
        if VOLATILE.search(code):
            add("PERF013", stmt)
        # PERF031: ReadText of a stream whose Charset was last set to UTF-8.
        # A stream is a module variable, a procedure variable, or the
        # receiver of the enclosing With block.
        def stream(name: str | None) -> tuple[str, str]:
            if not name:
                if not withs:
                    return ("", "")
                name = withs[-1]
                if name.startswith("with@"):
                    return (procedure, name)
            name = name.lower()
            if name in module_types and name not in proc_types:
                return ("", name)
            return (procedure, name)

        opened = WITH_START.match(code)
        if opened:
            receiver = opened.group(1).strip()
            withs.append(receiver.lower() if re.fullmatch(r"\w+", receiver)
                         else f"with@{stmt.line}")
        elif WITH_END.match(code) and withs:
            withs.pop()
        for charset in CHARSET.finditer(stmt.raw):
            if charset.group(2) is not None:
                charsets[stream(charset.group(1))] = bool(
                    UTF8.match(charset.group(2).strip()))
        reading = READ_TEXT.search(code)
        if reading and charsets.get(stream(reading.group(1))):
            add("PERF031", stmt)
        if WRITE_GUARD.search(code):
            proc_has_guard = True
        off = STATE_OFF.search(code)
        if off:
            key = (off.group(1) or "calculation").lower()
            proc_state_off.setdefault(key, stmt)
        else:
            for key, pattern in STATE_ON.items():
                if pattern.search(code) and not STATE_OFF.search(code):
                    proc_state_on.add(key)

        inline_if = INLINE_IF.match(code)
        if inline_if:
            inline_if_line = stmt.line
            inline_if_condition = inline_if.group(1)
            inline_else = False

        # Rules that apply inside loops (including Do/While conditions)
        if in_loop:
            inner = loops[-1]
            # The If that guards this statement inside the loop: its scope
            # (a single-line If, or one branch of an If block) and its test.
            if stmt.line == inline_if_line:
                scope, test = ("line", stmt.line), inline_if_condition
            elif len(blocks) > inner.block_depth:
                scope, test = ("block", block_ids[-1]), blocks[-1]
            else:
                scope, test = None, ""
            body = INLINE_IF.sub("", code)
            doubled = DOUBLED.match(body)
            if doubled and float(doubled.group(2) or doubled.group(3)
                                 or 2) <= 1:
                doubled = None      # X = X * 1 or * 0.5 does not grow X
            if doubled:
                for loop in loops:
                    loop.doubled.add(doubled.group(1).lower())
            chunk = CHUNK.match(body)
            target = ASSIGN.match(body)
            if target and not doubled and not chunk:
                for loop in loops:
                    loop.reassigned.add(target.group(1).lower())
                    # Outside any If of this loop, so it runs on every pass,
                    # and not from its own value (N = N - 1 keeps growth).
                    if stmt.line != inline_if_line and \
                            len(blocks) <= loop.block_depth and \
                            not re.search(
                                rf"\b{re.escape(target.group(1))}\b",
                                body[target.end():], I):
                        loop.set_each_pass.add(target.group(1).lower())
            grown = doubled or (
                chunk if chunk and int(chunk.group(2) or chunk.group(3)) > 1
                else None)
            # Capacity grown under a test of that capacity (If K > Cap Then).
            if grown and scope and re.search(
                    rf"\b{re.escape(grown.group(1))}\b", test, I):
                inner.grown.add((grown.group(1).lower(), scope))
            if object_model.search(code):
                add_in_loop("PERF002", stmt)
            small = all(loop.small for loop in loops)
            if sheet_write.search(code) and (
                    proc_has_write_in_loop is None
                    or (write_in_small_loop and not small)):
                proc_has_write_in_loop = stmt
                write_in_small_loop = small
            concat = CONCAT.search(code)
            plus = CONCAT_PLUS.match(code) if not concat else None
            if plus:
                # S = S + X: a String, or an untyped / Variant S given text.
                name = plus.group(1).lower()
                kind = proc_types.get(name) or module_types.get(name, "")
                if not (name.endswith("$") or kind == "string" or (
                        kind not in NUMERIC_TYPES and kind != "object"
                        and TEXT_OPERAND.search(
                            outside_parentheses(plus.group(2))))):
                    plus = None
            concat = concat or plus
            assign = ASSIGN.match(code)
            padding = PADDING.match(code)
            if padding:
                # Buffer growth: no finding when the size is the buffer's
                # own length; decided when the loop closes when the size
                # is a variable the loop may double.
                name = padding.group(1).lower()
                size = split_top_level(padding.group(2))[0].strip().lower()
                severity = "LOW" if name in inner.reset \
                    else DEFAULT_SEVERITY["PERF003"]
                if all(loop.small for loop in loops):
                    severity = lowered(severity)
                if re.fullmatch(
                        rf"(?:VBA\.)?Len\s*\(\s*{re.escape(name)}\s*\)",
                        size, I):
                    pass        # Buf = Buf & Space$(Len(Buf)): doubles Buf
                elif re.fullmatch(r"\w+", size) and not (
                        "*" in stmt.suppress or "PERF003" in stmt.suppress):
                    inner.padding.append((name, size, stmt, severity))
                else:
                    add("PERF003", stmt, severity)
            elif concat:
                # One finding per variable per loop; a string reset earlier
                # in the same pass does not grow across passes.
                name = concat.group(1).lower()
                if name not in inner.appended and add_in_loop(
                        "PERF003", stmt,
                        "LOW" if name in inner.reset else None):
                    inner.appended.add(name)
            elif assign:
                # A reset runs on every pass (not inside an If / Select
                # opened in the loop) and does not keep the old value.
                name = assign.group(1)
                rest = code[assign.end():]
                if len(blocks) == inner.block_depth and not re.search(
                        rf"\b{re.escape(name)}\b", rest, I):
                    inner.reset.add(name.lower())
            redim = REDIM_PRESERVE.search(code)
            guarded = UBOUND.search(code[:redim.start(1)] if redim else "") \
                or any(UBOUND.search(cond) for cond in blocks)
            geometric = redim and (
                UBOUND_TIMES.search(redim.group(1))
                or (guarded and MULTIPLIED.search(redim.group(1))))
            # A ReDim under the same capacity check that grew the variable
            # by a factor or a chunk (If K > Cap Then Cap = Cap * 2: ReDim
            # Preserve A(Cap)).
            capacity = redim and scope and any(
                (redim_upper_bound(redim.group(1)), scope) in loop.grown
                for loop in loops)
            if redim and not geometric and not capacity:
                add_in_loop("PERF004", stmt)
            elif capacity and not geometric:
                # Decided when the loop closes: reported if the capacity is
                # also reset elsewhere in the loop.
                severity = DEFAULT_SEVERITY["PERF004"]
                if all(loop.small for loop in loops):
                    severity = lowered(severity)
                inner.resized.append(
                    (redim_upper_bound(redim.group(1)), stmt, severity))
            if DELETE_INSERT.search(code):
                add_in_loop("PERF005", stmt)
            if LOOKUP.search(code):
                add_in_loop("PERF007", stmt)
            elif WORKSHEET_FUNCTION.search(code):
                add_in_loop("PERF007", stmt, "MEDIUM")
            if EVALUATE.search(code):
                add_in_loop("PERF008", stmt)
            # Throttled: the If that guards it tests a counter or a clock
            # (not the value it assigns, such as StatusBar = Timer), and it
            # sits in the Then branch of a single-line If.
            then_part = ""
            if stmt.line == inline_if_line:
                parts = re.split(r"\bElse\b", body, maxsplit=1, flags=I)
                if not inline_else and THROTTLE.search(inline_if_condition):
                    then_part = parts[0]
                inline_else = inline_else or len(parts) > 1
            block_throttled = any(
                THROTTLE.search(condition)
                for condition in blocks[inner.block_depth:])
            if DOEVENTS.search(code):
                inner.polls = True
                if not (block_throttled or DOEVENTS.search(then_part)):
                    add_in_loop("PERF009", stmt)
            if STATUS_BAR.search(code) and not (
                    block_throttled or STATUS_BAR.search(then_part)):
                add_in_loop("PERF030", stmt)
            element = ELEMENT_WRITE.match(body)
            stepped = re.match(
                r"^(?:Let\s+)?(\w+)\s*=\s*\1\s*\+\s*\d+\s*$", body, I)
            for loop in loops:
                if element:
                    loop.writes.append(
                        (element.group(1).lower(), element.group(2)))
                if stepped:
                    loop.stepped.add(stepped.group(1).lower())
            join = JOIN_CALL.search(code)
            if join and JOIN_IN_INSTR.search(code):
                add_in_loop("PERF028", stmt)
            elif join:
                severity = DEFAULT_SEVERITY["PERF028"]
                if all(loop.small for loop in loops):
                    severity = lowered(severity)
                for loop in loops:
                    loop.joins.append((stmt, join.group(1).lower(), severity))
            # PERF036: the inner For compares A(j) with a value of an outer
            # pass (A(i), a key taken from it, the For Each item).
            test_text = (inline_if_condition if stmt.line == inline_if_line
                         else (BLOCK_IF.match(code) or BLOCK_ELSEIF.match(
                             code) or [None, None])[1])
            if test_text and len(loops) >= 2 and loops[-1].kind == "FOR" \
                    and loops[-1].counter and not loops[-1].fixed \
                    and COMPARISON.search(test_text):
                inner_word = re.compile(
                    rf"\b{re.escape(loops[-1].counter)}\b", I)
                outer = set()
                for loop in loops[:-1]:
                    outer |= loop.keys | ({loop.counter.lower()}
                                          if loop.counter else set())
                outer_word = re.compile(
                    r"\b(?:" + "|".join(map(re.escape, outer)) + r")\b",
                    I) if outer else None

                def inner_element(side: str) -> bool:
                    return any(inner_word.search(m.group(1)) and not (
                        outer_word and outer_word.search(m.group(1)))
                        for m in INDEXED.finditer(side))

                def outer_value(side: str) -> bool:
                    # A value fixed for the whole inner loop: it reads the
                    # outer pass and no inner counter (B(I) + A(J + 1) and
                    # B(J, I) change on every inner pass).
                    return bool(outer_word and outer_word.search(side)
                                and not inner_word.search(side))

                # One comparison at a time: the two operands of the same
                # =, <> or Like (not A(J) = 0 And Enabled(I)).
                for predicate in re.split(r"\b(?:And|Or|Xor|Not)\b",
                                          test_text, flags=I):
                    sides = COMPARISON.split(predicate, maxsplit=1)
                    if len(sides) == 2 and any(
                            inner_element(a) and outer_value(b)
                            for a, b in (sides, sides[::-1])):
                        add_in_loop("PERF036", stmt)
                        break
            # PERF036 keys, after the condition (VBA tests it first):
            # X = A(i) holds a value of loop i's pass when it reads i and no
            # counter of a loop inside it; set from anything else, it no
            # longer does.
            if target:
                value = body[target.end():]
                for depth_index, loop in enumerate(loops):
                    def reads(name: str) -> bool:
                        return bool(name and re.search(
                            rf"\b{re.escape(name)}\b", value, I))
                    if reads(loop.counter) and not any(
                            reads(nested.counter)
                            for nested in loops[depth_index + 1:]):
                        loop.keys.add(target.group(1).lower())
                    else:
                        loop.keys.discard(target.group(1).lower())
            # PERF038: Get / Put of one element or one scalar per pass.
            file_io = FILE_IO.match(body)
            if file_io:
                target_name = file_io.group(1)
                if re.match(r"\w+\s*\(", target_name):
                    add_in_loop("PERF038", stmt)
                elif re.fullmatch(r"\w+", target_name):
                    kind = kind_of(target_name)
                    if kind is None or kind[0] in ("object", "variant"):
                        add_in_loop("PERF038", stmt, "MEDIUM")
                    elif kind[0] not in ("array", "string"):
                        add_in_loop("PERF038", stmt)
            # PERF039: Remove at an index that a For counter moves.
            removal = REMOVE_CALL.match(body)
            if removal:
                receiver = removal.group(1) or (
                    withs[-1] if withs and not withs[-1].startswith("with@")
                    else "")
                argument = removal.group(2) or removal.group(3) or ""
                counters = {loop.counter.lower() for loop in loops
                            if loop.kind == "FOR" and loop.counter
                            and not loop.each}
                kind = kind_of(receiver) if receiver else None
                # An element of a String array is a key; of a Variant
                # array, a key or a position.
                elements = [kind_of(name) for name in
                            re.findall(r"(\w+)\s*\(", argument)]
                elements = [element for element in elements
                            if element and element[0] == "array"]
                if counters & {word.lower() for word in
                               re.findall(r"\w+", argument)} and \
                        not KEY_ARGUMENT.search(argument) and not (
                            kind and kind[1] in DICTIONARY_TYPES) and not any(
                            element[1] == "string" for element in elements):
                    add_in_loop("PERF039", stmt,
                                None if kind and kind[1] in COLLECTION_TYPES
                                and not any(element[1] in ("", "variant")
                                            for element in elements)
                                else "MEDIUM")
            # PERF040: S = Mid$(S, P) and the like: the rest copied.
            chop = CHOP.match(body)
            if chop and chop.group(1).lower() not in inner.reset:
                open_index = body.index("(", chop.end() - 1)
                inside = parenthesized(body, open_index)
                if inside is not None and \
                        body[open_index + len(inside) + 2:].strip() == "":
                    parts = [part.strip() for part in split_top_level(inside)]
                    name = re.escape(chop.group(1))
                    if parts and re.fullmatch(rf"{name}\$?", parts[0], I) \
                            and ((chop.group(2).lower() == "mid"
                                  and len(parts) == 2) or any(
                                re.search(rf"\bLen\s*\(\s*{name}\$?\s*\)",
                                          part, I) for part in parts[1:])):
                        add_in_loop("PERF040", stmt)
            if ADD_ITEM.search(code):
                add_in_loop("PERF041", stmt)
            # PERF042: And / Or whose operand reads the sheet or calls a
            # procedure of this file (both sides always run).
            if test_text:
                operands = logical_operands(test_text)
                if len(operands) >= 2 and any(
                        object_model.search(operand) or any(
                            word.lower() in file_functions
                            for word in re.findall(r"(?<![\w.])(\w+)",
                                                   operand))
                        for operand in operands):
                    add_in_loop("PERF042", stmt)
            if DATE_FORMAT_CALL.search(code):
                add_in_loop("PERF029", stmt)
            if declared_apis and not DECLARE_NAME.match(code):
                api = next((m.group(1).lower() for m in re.finditer(
                    r"(?<![\w.])(\w+)\b", code)
                    if m.group(1).lower() in declared_apis), None)
                if api and not any(api == name and st.line == stmt.line
                                   for st, name, _ in inner.api_calls):
                    inner.api_calls.append(
                        (stmt, api, all(loop.small for loop in loops)))
            if CALCULATE.search(code):
                add_in_loop("PERF010", stmt)
            if CREATE_OBJECT.search(code) and not (
                    NEW_COLLECTION.search(code)
                    and not re.search(r"\bCreateObject\b", code, I)):
                add_in_loop("PERF011", stmt,
                            "HIGH" if CREATE_DICTIONARY.search(stmt.raw)
                            else "MEDIUM" if CREATE_MEDIUM.search(stmt.raw)
                            else None)
            if VARIANT_STRFUNC.search(code):
                add_in_loop("PERF016", stmt)
            if IIF.search(code):
                add_in_loop("PERF018", stmt)
            if DEBUG_PRINT.search(code) and not cond_depth:
                add_in_loop("PERF020", stmt)
            for loop in loops:
                if loop.kind == "FOR" and loop.count_source and loop.counter:
                    source = re.escape(loop.count_source)
                    counter = re.escape(loop.counter)
                    if re.search(rf"\b{source}(?:\.Item)?\s*\(\s*{counter}"
                                 rf"\s*\)", code, I):
                        add_in_loop("PERF019", stmt)
            if condition_each_pass:
                # A bound read from the sheet costs microseconds to
                # milliseconds per pass; Count on a late-bound object about
                # 0.5 us; UBound, Len and a Collection's Count nanoseconds
                # (run K).
                severity = None
                if SHEET_BOUND.search(code):
                    severity = "HIGH"
                else:
                    levels = []
                    if DOTTED_COUNT.search(code):
                        levels.append("LOW")
                    counted = [m.group(1) for m in COUNT_ON.finditer(code)]
                    # .Count of the With receiver (Do While I < .Count).
                    if withs and not withs[-1].startswith("with@"):
                        counted += [withs[-1] for _ in re.finditer(
                            r"(?:^|(?<=[\s(,=<>]))\.Count\b", code, I)]
                    for name in counted:
                        kind = proc_types.get(name.lower()) or \
                            module_types.get(name.lower(), "")
                        if kind == "object":
                            levels.append("MEDIUM")
                        elif kind != "collection":
                            levels.append("LOW")
                    if levels:
                        severity = max(levels, key=SEVERITIES.index)
                if severity:
                    add_in_loop("PERF024", stmt, severity)
            # PERF026: a member of a late-bound object, also in a condition
            # read on each pass (Do While Not Rs.EOF); Count there is
            # PERF024's.
            # A leading dot is a member of the enclosing With receiver.
            members = [(m.group(1), m.group(2)) for m in re.finditer(
                r"(?<![\w.])(\w+)\s*\.\s*(\w+)", code)]
            if withs and not withs[-1].startswith("with@"):
                members += [(withs[-1], m.group(1)) for m in re.finditer(
                    r"(?:^|(?<=[\s(,=<>]))\.(\w+)", code)]
            for receiver, member_name in members:
                name = receiver.lower()
                if condition_each_pass and member_name.lower() == "count":
                    continue
                if (proc_types.get(name)
                        or module_types.get(name)) == "object":
                    add_in_loop("PERF026", stmt)
                    break

        for _ in range(closing):
            if loops:
                close_loop(loops.pop())

    # A restore may live in a shared cleanup helper, so look module-wide.
    for key, off_stmt, procedure in state_off:
        if key not in state_on:
            add("PERF022", off_stmt)

    # PERF025: HIGH when the procedure walks the array or indexes it in 2-D
    # and is called inside a loop elsewhere in the same file.
    for proc in byval_procs:
        call = re.compile(rf"(?<!\w){re.escape(proc.name)}\b", I)
        called_in_loop = any(owner.lower() != proc.name.lower()
                             and call.search(code)
                             for owner, code in loop_code)
        heavy = proc.walked | proc.two_d
        procedure = proc.name
        add("PERF025", proc.header,
            "HIGH" if called_in_loop and heavy & proc.indexed else None)

    finding_ids(findings)
    return findings


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def collect(paths: list[str]) -> list[Path]:
    files: list[Path] = []
    for item in paths:
        path = Path(item)
        if path.is_dir():
            files.extend(sorted(p for p in path.rglob("*")
                                if p.suffix.lower() in VBA_EXTENSIONS))
        elif path.is_file():
            files.append(path)
        else:
            print(f"warning: {item} not found", file=sys.stderr)
    return files


def load_baseline(path: Path) -> list[Finding]:
    """Findings of an earlier --json run. Ids are recomputed when missing
    (output of a version without them)."""
    data = json.loads(path.read_text(encoding="utf-8"))
    if not isinstance(data, list):
        raise ValueError("expected the list printed by --json")
    names = {f.name for f in fields(Finding)}
    old = [Finding(**{k: v for k, v in item.items() if k in names})
           for item in data]
    if any(not f.id for f in old):
        finding_ids(old)
    return old


def compare_baseline(findings: list[Finding], old: list[Finding],
                     files: list[Path]
                     ) -> tuple[list[Finding], tuple, dict[int, str]]:
    """Return the findings to list (new, or matched with a higher severity
    than in the baseline), the counts (new, raised, fixed, unchanged) and
    the old severity of each raised finding.

    Findings are matched within one file. A baseline entry belongs to the
    scanned file with the same resolved path. When its file is no longer at
    that path (the folder was moved, or the baseline was made elsewhere),
    it belongs to the scanned file with the same name, if that name is
    unique both among the scanned files and among the baseline's missing
    files. Paths and names compare as the file system does
    (os.path.normcase): without case on Windows, with case elsewhere, so
    A.bas and a.bas stay two files on Linux. Other entries (files that
    still exist but are not scanned now, or an ambiguous name) are
    ignored, so a finding is never hidden by another file's entry."""
    def resolved(name: str) -> str:
        return os.path.normcase(str(Path(name).resolve()))

    def base_name(name: str) -> str:
        return os.path.normcase(Path(name).name)

    by_path = {resolved(str(path)): str(path) for path in files}
    by_name: dict[str, list[str]] = {}
    for path in files:
        by_name.setdefault(base_name(str(path)), []).append(str(path))
    missing: dict[str, set[str]] = {}
    for name in {f.file for f in old}:
        if resolved(name) not in by_path and not Path(name).is_file():
            missing.setdefault(base_name(name), set()).add(resolved(name))

    def owner(name: str) -> str | None:
        exact = by_path.get(resolved(name))
        if exact is not None:
            return exact
        key = base_name(name)
        same_name = by_name.get(key, [])
        if len(same_name) == 1 and len(missing.get(key, ())) == 1:
            return same_name[0]
        return None

    remaining: dict[tuple[str, str], Finding] = {}
    for f in old:
        file = owner(f.file)
        if file is not None:
            remaining[file, f.id] = f
    shown, raised_from = [], {}
    new = unchanged = 0
    for f in findings:
        before = remaining.pop((owner(f.file) or f.file, f.id), None)
        if before is None:
            new += 1
            shown.append(f)
        elif SEVERITIES.index(f.severity) > SEVERITIES.index(before.severity):
            raised_from[id(f)] = before.severity
            shown.append(f)
        else:
            unchanged += 1
    return shown, (new, len(raised_from), len(remaining), unchanged), \
        raised_from


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("paths", nargs="*", help="files or folders")
    parser.add_argument("--json", action="store_true", help="JSON output")
    parser.add_argument("--min-severity", default="LOW",
                        choices=SEVERITIES, help="hide lower findings")
    parser.add_argument("--fail-on", choices=SEVERITIES,
                        help="exit 1 if a shown finding is at this level "
                             "or above")
    parser.add_argument("--category", choices=CATEGORIES,
                        help="show only workbook-interaction or pure-VBA "
                             "findings")
    parser.add_argument("--baseline", metavar="OLD.json",
                        help="report only findings new or more severe than "
                             "in this earlier --json output; count fixed "
                             "and unchanged")
    parser.add_argument("--list-rules", action="store_true")
    args = parser.parse_args(argv)

    if args.list_rules:
        for category in CATEGORIES:
            if args.category and category != args.category:
                continue
            print(f"[{category}]")
            for rule, (title, hint) in RULES.items():
                if CATEGORY[rule] == category:
                    print(f"{rule} [{DEFAULT_SEVERITY[rule]}] {title}\n"
                          f"    {hint}")
        return 0
    if not args.paths:
        parser.error("give at least one file or folder")

    floor = SEVERITIES.index(args.min_severity)

    def shown(f: Finding) -> bool:
        return (SEVERITIES.index(f.severity) >= floor
                and (not args.category or f.category == args.category))

    files = collect(args.paths)
    findings = [f for path in files for f in check_file(path) if shown(f)]
    baseline_counts = None
    raised_from: dict[int, str] = {}
    if args.baseline:
        try:
            old = load_baseline(Path(args.baseline))
        except (OSError, ValueError, KeyError, TypeError) as error:
            parser.error(f"cannot read baseline {args.baseline}: {error}")
        findings, baseline_counts, raised_from = compare_baseline(
            findings, [f for f in old if shown(f)], files)
    # Per file: workbook findings first, then by severity (highest first),
    # then by line.
    findings.sort(key=lambda f: (f.file, CATEGORIES.index(f.category),
                                 -SEVERITIES.index(f.severity), f.line,
                                 f.rule))

    summary = ""
    if baseline_counts is not None:
        summary = ("Against baseline: {} new, {} raised, {} fixed, "
                   "{} unchanged".format(*baseline_counts))
    if args.json:
        rows = []
        for f in findings:
            row = asdict(f)
            if id(f) in raised_from:
                row["raised_from"] = raised_from[id(f)]
            rows.append(row)
        print(json.dumps(rows, indent=2))
        if summary:
            print(summary, file=sys.stderr)
    else:
        current, group = None, None
        for f in findings:
            if f.file != current:
                current, group = f.file, None
                print(f"\n{current}")
            if f.category != group:
                group = f.category
                print(f"  [{group}]")
            where = f" in {f.procedure}" if f.procedure else ""
            was = (f" (was {raised_from[id(f)]})" if id(f) in raised_from
                   else "")
            print(f"  {f.line:>5}  {f.severity:<6} {f.rule}  {f.title}{where}"
                  f"{was}")
            print(f"         | {f.code}")
        print(f"\n{len(findings)} finding(s)")
        for category in CATEGORIES:
            counts = {s: sum(1 for f in findings if f.category == category
                             and f.severity == s)
                      for s in reversed(SEVERITIES)}
            total = sum(counts.values())
            if total:
                detail = ", ".join(f"{n} {s}" for s, n in counts.items() if n)
                print(f"  {category}: {total} ({detail})")
        if summary:
            print(summary)
        print("Run with --list-rules for the fix behind each rule.")

    if args.fail_on:
        gate = SEVERITIES.index(args.fail_on)
        if any(SEVERITIES.index(f.severity) >= gate for f in findings):
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

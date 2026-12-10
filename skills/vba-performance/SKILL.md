---
name: vba-performance
description: Check and improve the performance of VBA code (Excel macros, UDFs, exported .bas/.cls/.frm modules) - finds Range/Cells calls inside loops, Select/Activate, quadratic string building, ReDim Preserve in loops, row deletes in loops, clipboard copies, per-row VLookup/Match/Find, volatile UDFs, missing ScreenUpdating/Calculation guards, implicit Variants, and proposes measured, behavior-preserving fixes. Use whenever the user says a macro or workbook is slow, hangs, takes minutes, freezes Excel, recalculates too often, or asks to profile, benchmark, optimize, speed up or review VBA for performance, even if they do not say "performance".
---

# VBA performance review

Goal: find what actually makes the code slow, fix it without changing what
it does, and prove the gain with a measurement. A list of style nits is not
a performance review.

## Where VBA time goes

Almost every slow macro is slow for one of these reasons, in rough order of
impact. Keep them in mind while reading; they are what the checker hunts for.

1. **Crossing into Excel per cell.** Every `Range`, `Cells`, `.Value`,
   `.Font`, `.Offset` call is a COM round trip (microseconds each, plus
   screen and recalc side effects). Ten thousand rows read one cell at a
   time is tens of thousands of calls; read as one `Variant` array it is one.
2. **Excel doing work you didn't ask for** during the macro: repainting
   (`ScreenUpdating`), recalculating after each write (`Calculation`),
   firing `Worksheet_Change` handlers (`EnableEvents`), volatile UDFs
   recalculating on every edit.
3. **Algorithmic blow-ups:** a lookup per row (`VLookup`/`Match`/`Find`
   against a table: rows x table), `S = S & X` in a loop, `ReDim Preserve`
   per item, `Collection(i)` by index, deleting rows one by one.
4. **Per-operation overhead in VBA itself:** Variants, Variant string
   functions, `IIf`, auto-instancing `As New`. Real, but usually 10x smaller
   than the above. Fix them only in hot loops.

## Workflow

1. **Scope.** Find what the user calls slow: which macro, button or UDF,
   how long it takes, and on how much data. If they don't say, ask once;
   otherwise start from the procedures with loops. Read the code paths that
   run, including the helpers they call: a cheap-looking call inside a loop
   may hide a sheet read. If nobody can answer, infer the size before
   guessing: look for the project's documented limits, record caps,
   benchmarks or test-data generators (README, install notes, test modules),
   and state the assumed size and where it came from. When the project has
   its own benchmark, reuse it in step 6 and use `M_PerfTimer` only for what
   it does not cover.
2. **Static scan.** Run the checker on the files or folder:

   ```
   python scripts/check_vba_perf.py <files or folders> [--min-severity MEDIUM] [--category workbook|vba] [--json]
   ```

   Save the first run with `--json > before.json`: step 7 compares against
   it.

   The default is `--min-severity LOW`: INFO findings (`PERF023`, and a
   finding that a small loop lowered to INFO) need `--min-severity INFO`.
   The exit code is 0, or 1 with `--fail-on` when a finding at that level
   remains; a path that does not exist only prints a warning.

   The report groups each file's findings by category (workbook
   interaction first, then pure VBA) and by severity. `--list-rules` prints
   every rule with its category and fix. It reads text, not a compiled
   project: it doesn't know types or data sizes (a `.Value` read on a
   variable of a user class is flagged as `PERF002` like a cell), and it
   sees loop bounds only lexically (a sheet read in a helper called from a
   loop is invisible to it). It reads one procedure at a time: a guard
   such as `ScreenUpdating` turned off by the calling procedure is
   invisible, so `PERF021` flags a loop whose caller set the guards; check
   the callers before reporting `PERF021` / `PERF022`. A finding inside a
   loop drops one severity level when every open loop is small and fixed
   (literal bounds and at most 10 passes, or `For Each` over an
   `Array(...)` of at most 10 items); a small loop inside a large one keeps
   its level. Treat each finding as a lead.
3. **Triage by hot path.** For each finding, decide: is it on the slow path,
   and how many times does it run? A `S = S & X` over 5 menu items is
   irrelevant; the same line over 50,000 rows is the bottleneck. Discard
   findings that run a handful of times, and say why: a loop over a small
   fixed bound (`For k = 1 To 2`, a short `Array(...)` list, a header row)
   is the commonest case. The checker lowers a loop with literal bounds by
   one level; a bound held in a variable is yours to judge. Saving and
   restoring the user's `Selection`/`ActiveSheet` with `Activate` is fine;
   selecting in order to write is not. Read `references/patterns.md` for
   the fix and the traps of each pattern.
4. **Look past the checker.** Read the hot loops yourself for what text
   matching can't see: the same value computed every iteration, a helper
   that re-reads a sheet or re-opens a file per call, nested loops that a
   `Scripting.Dictionary` index would flatten, whole-sheet operations
   (`UsedRange` on a bloated sheet, `SpecialCells` over full columns), and
   UDFs whose arguments make Excel recalculate them more than needed. Look
   too for the same expensive result recomputed several times per operation
   (a fingerprint, a total, a rate or calendar table), for a costly pure-VBA
   helper called once per row, and for a large `Variant` array passed
   `ByVal`, which copies the whole array on every call (`PERF025` finds
   the parameters the body indexes; the size is yours to judge,
   `patterns.md` B6).
5. **Fix, behavior first.** Rewrite the hot spots (see
   `references/patterns.md`). Preserve behavior exactly: same results, same
   errors raised, same sheet state on exit. Watch the traps that change
   results when moving to arrays: `.Value` vs `.Value2` (dates/currency),
   1-based 2-D arrays from `Range.Value`, a single cell returning a scalar
   instead of an array, `.Text` returning the displayed string, formulas
   overwritten by values. Two VBA traps break rewrites too: typing an
   `Optional` parameter (`Optional X As Long`) makes `IsMissing(X)` always
   `False`, and `And` / `Or` do not short-circuit, so
   `If i <= UBound(A) And A(i) > 0` still reads `A(i)`: use nested `If`.
   Apply the fix the rule's hint gives (for `PERF005`, the array rebuild
   or one sorted block, not a `Union` first). When a fix would change
   behavior (e.g. dropping `Application.Volatile`), propose it and explain
   the trade-off instead of applying it. Write new code in the style of the file it goes into: where
   the repository has its own conventions (headers, naming, section
   banners), follow them; use the vba-house-style skill only when the
   repository has no style of its own or the user asks for it.
6. **Measure.** Static analysis can't run Excel. Give the user
   `references/M_PerfTimer.bas` (import it into the workbook's VBA project)
   and a short harness that times the old and new procedure on the same
   data, with the steps to run it. Ask for the numbers back; don't claim a
   speed-up you haven't measured - give an expected order of magnitude and
   say it's an estimate. When the old and new code cannot sit in one
   project (the fix changes a module the macro depends on), time the same
   macro in build A and in build B on the same data and compare the printed
   lines: the result line must be identical between the builds. The macro
   named in `M_Perf_Measure` / `M_Perf_Compare` is run with
   `Application.Run` and must be a `Public Sub` with no arguments in a
   standard module: not `Private`, not a method of a class, sheet or
   `ThisWorkbook` module, and not in a module declared
   `Option Private Module`. To time a `Function`, a procedure with
   arguments or one of those, add a `Public Sub` wrapper in a standard
   module that calls it with fixed arguments. `Application.Run` costs about
   24 us per call: time blocks of at least about 10 ms (loop inside the
   macro if needed), or subtract the time of an empty `Public Sub`.
7. **Re-run the checker** on the changed files with
   `--baseline before.json`: it lists only the findings that are new or
   more severe than before (marked `was ...`), counts the fixed and
   unchanged ones, and matches findings within each file by rule,
   procedure and code, so shifted line numbers do not matter. The
   fixed findings should be gone and no new HIGH ones added (with
   `--fail-on HIGH` the exit code says so). One expected exception: the
   formatting fixes in `patterns.md` A2 (one call per run of cells) still
   keep a `Range` call inside a loop and stay flagged as `PERF002`; say so
   in the report instead of suppressing them. Then run the repository's
   own tests or static checks on the changed files, when it has any, and
   report the result.

## Report format

Keep it short and ranked by impact across both categories; tag each
finding with its category (workbook / vba) so the reader sees which ones
need Excel:

```
## VBA performance review - <component / macro>

Hot path: <macro> -> <helpers>, runs over ~<N> rows (<source of the number>)

### Fix first (HIGH impact)
1. <file>:<line> <Procedure> [workbook|vba] - <what happens, times per run>
   Also at: <file>:<line>, ...        (when it spans several places)
   Only when: <setting or data it depends on>   (when it is conditional)
   Fix: <one line>. Expected: <order of magnitude, estimate>

### Worth fixing (MEDIUM)
...

### Not worth it / false positives
- <file>:<line> PERF0xx - <why it doesn't matter here>

### Already good, keep as it is
- <file>:<line> <what the code already does right>

### How to measure
<harness call and what to send back>
```

Then the changed code (or a diff), and the checker result after the change.

## Rules at a glance

Each rule has a **category**: `workbook` rules find calls into the Excel
object model (they apply to Excel only); `vba` rules find costs inside VBA
itself (they apply to any VBA host: Excel, Access, Word, Outlook). Category
is not impact: a pure-VBA `S = S & X` over 50,000 rows outweighs one
`.Select`. Filter with `--category workbook` or `--category vba`; for VBA
outside Excel, use `--category vba`.

### Workbook interaction (`workbook`)

| Rule | Severity | Pattern |
|---|---|---|
| PERF001 | MEDIUM (HIGH in loop) | `.Select` / `.Activate`; `Selection` / `ActiveCell` reads are LOW |
| PERF002 | HIGH | `Range` / `Cells` / `.Value` / `.Font` / `.UsedRange` ... inside a loop (in a `.frm`, only `Range(` / `Cells(` / `.UsedRange`) |
| PERF005 | HIGH | rows / cells `Delete` or `Insert` inside a loop |
| PERF006 | LOW (HIGH in a loop) | `.Copy` / `.Paste` / `.PasteSpecial` (clipboard; no speed cost measured outside loops, only side effects) |
| PERF007 | HIGH (MEDIUM for any other `WorksheetFunction.*`) | `VLookup` / `Match` / `CountIf` / `.Find`, or any `WorksheetFunction` call, inside a loop |
| PERF008 | HIGH | `Evaluate` / `[A1]` inside a loop |
| PERF010 | HIGH | `Calculate` inside a loop |
| PERF012 | MEDIUM | whole column / row (`Range("A:A")`, `Rows("1:1")`, `.EntireColumn.Value`); not flagged: formatting only (`.ColumnWidth`, `.AutoFit`, ...), or a whole column passed to a worksheet function (`Match`, `CountIf`, ...) |
| PERF013 | HIGH | `Application.Volatile` |
| PERF021 | MEDIUM | sheet writes in a loop with no `ScreenUpdating = False` |
| PERF022 | MEDIUM | `ScreenUpdating` / `Calculation` / `EnableEvents` off, never restored |
| PERF030 | MEDIUM | `Application.StatusBar` set inside a loop; not flagged under a `Mod` or clock test |
| PERF034 | HIGH | `End` in a procedure that turns `ScreenUpdating` / `EnableEvents` / `Calculation` off (the restore never runs) |

### Pure VBA (`vba`)

| Rule | Severity | Pattern |
|---|---|---|
| PERF003 | HIGH (LOW if `S` is reset on every pass before the append) | `S = S & X`, or `S = S + X` on a `String` (or an untyped / `Variant` `S` given text), inside a loop; one finding per variable per loop; not flagged: buffer growth `S = S & Space$(Len(S))`, or by a size the loop doubles |
| PERF004 | MEDIUM | `ReDim Preserve` inside a loop, unless it grows capacity by a factor (`2 * UBound(A)`, or `N * 2` under an `If ... UBound` check) or grows a capacity variable by a factor or a chunk under a capacity check (`If K > Cap Then Cap = Cap * 2: ReDim Preserve A(Cap)`) |
| PERF009 | HIGH | `DoEvents` on every iteration; not flagged under a `Mod`, `GetInputState` or clock (`Timer`, `GetTickCount`) test |
| PERF011 | LOW (HIGH for `CreateObject("Scripting.Dictionary")`; MEDIUM for `RegExp` and `FileSystemObject`) | `CreateObject` / `New` inside a loop; `New Collection` is not flagged |
| PERF014 | LOW | implicit Variant: `Dim A, B As Long`, an untyped parameter, a `Function` / `Property Get` with no result type; not flagged: a name covered by `DefLng`, `DefStr`... |
| PERF015 | LOW | `As Integer` |
| PERF016 | LOW | `Left` / `Mid` / `Trim` ... without `$` in a loop |
| PERF017 | LOW | `Dim X As New T` |
| PERF018 | LOW | `IIf` / `Choose` / `Switch` in a loop |
| PERF019 | HIGH | `Col(i)` on a Collection inside `For i = 1 To Col.Count` |
| PERF020 | HIGH | `Debug.Print` in a loop, outside `#If` blocks |
| PERF023 | INFO | three or more nested loops |
| PERF024 | LOW (HIGH for a bound read from the sheet: `UsedRange`, `.End(`, `CurrentRegion`; MEDIUM for `.Count` on a variable `As Object`) | `Do While` / `While` / `Loop Until` condition with `.Count`; `UBound`, `Len` and `.Count` on a variable `As Collection` are not flagged |
| PERF025 | LOW (HIGH when the procedure walks the array or indexes it in 2-D and is called inside a loop in the same file) | `ByVal X As Variant` (or untyped `ByVal X`) that the body indexes: `X(...)`, `UBound(X)`, `LBound(X)` |
| PERF026 | MEDIUM | method call or property read on a variable declared `As Object` inside a loop |
| PERF027 | LOW (MEDIUM for `Sleep`, or in a loop that polls with `DoEvents`) | a function declared with `Declare` called inside a loop |
| PERF028 | MEDIUM | `Join` inside a loop of the array the loop fills, or inside `InStr` (membership) |
| PERF029 | LOW | `DateDiff` / `DatePart` / `Format$` inside a loop |
| PERF031 | LOW | `.ReadText` of an `ADODB.Stream` whose `Charset` was last set to UTF-8 |
| PERF032 | HIGH (MEDIUM for a handle or pointer parameter `ByVal ... As Long`: `hWnd`, `lpBuffer`, `pData`) | `Declare` without `PtrSafe`; not flagged in the `#Else` branch of `#If VBA7` / `#If Win64` |
| PERF033 | MEDIUM | `CopyMemory` / `RtlMoveMemory` with a literal length of 4 or a `VarPtr(X) + n` offset |
| PERF035 | LOW | module without `Option Explicit` |
| PERF036 | MEDIUM | inner `For` comparing its element with a value of the outer pass (`If A(i) = A(j)`, `If A(j) = Key` with `Key = A(i)`); not flagged: an inner loop with literal bounds, `M(i, j)`, or no comparison with the outer pass |
| PERF037 | HIGH for an array or object argument (MEDIUM for a `String` / `Variant`, LOW when the type is not declared) | an argument in extra parentheses: `Foo (X)`, `Call Foo((X))` (a copy is passed); not flagged: numbers, dates, constants, a procedure of the file named in the parentheses |
| PERF038 | HIGH (MEDIUM for a record or an undeclared variable) | `Get` / `Put` of one element or one scalar inside a loop; not flagged: a `String` (it moves `Len(S)` bytes), a whole array per statement |
| PERF039 | HIGH on a variable `As Collection` (MEDIUM when undeclared, or for an element of a `Variant` array) | `.Remove` by an index built from a `For` counter; not flagged: `Remove` by key (a string, an element of a `String` array), a `Dictionary` |
| PERF040 | HIGH | `S = Mid$(S, ...)`, or `S = Right$` / `Left$(S, ...)` with `Len(S)`, inside a loop (head-chopping); not flagged when `S` was assigned afresh earlier in the pass |
| PERF041 | MEDIUM | `.AddItem` inside a loop |
| PERF042 | MEDIUM | `If` / `ElseIf` in a loop with `And` / `Or` where an operand calls the object model or a procedure of the file |

Severities are the defaults. Rules that report a statement inside a loop
drop one level (HIGH to MEDIUM, MEDIUM to LOW, LOW to INFO) when every open
loop is small and fixed.

Silence a confirmed false positive with a trailing comment `'perf-ignore`
or `'perf-ignore: PERF002, PERF016`, only when the user wants the suppression
kept in the code.

## What not to do

- Don't report every LOW finding as a problem. Lead with what costs seconds.
- Don't change results, raised errors, public names or signatures to win
  speed without saying so.
- Don't leave `ScreenUpdating`, `Calculation` or `EnableEvents` off on an
  error path: restore them in the error handler too.
- Don't promise a speed-up figure you haven't measured.
- Don't propose VB6 compiler options (native code, removing array bounds
  or overflow checks, assuming no aliasing): VBA runs p-code and has none.

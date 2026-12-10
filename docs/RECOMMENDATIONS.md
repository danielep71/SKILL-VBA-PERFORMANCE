# VBA performance recommendations

A running record of performance advice checked against measurements, and of
what each result changes in the skill and the checker. Update it whenever a new
measurement or a review of a real code base confirms, refutes or adds a
recommendation.

Each entry has a status:

- **Measured**: timed on real Excel; the numbers and the run are below.
- **Correctness**: a trap that changes results or leaves Excel in a wrong
  state; there is nothing to time.
- **Estimate**: not measured yet; treat the figure as an order of magnitude.
- **Discarded**: checked and not worth recommending.

## Measurement runs

Runs A-J: Excel 365 (16.0 build 20723), 64-bit, Windows desktop, no other
Excel instance, no runner job, CPU under 10%. Run K: two machines, see its
row.

| Run | Scope | Method | Raw output |
| --- | --- | --- | --- |
| 2026-11-29 A | Chapter 1 of the VB6 tips book (language) | `M_BookBench`: 1 warm-up and 5 timed runs per variant, order alternated, median; every variant checked to return the same result | [2026-11-29-results.txt](benchmarks/2026-11-29-results.txt) |
| 2026-11-29 B | Chapter 2 (numbers and dates), plus behaviour facts | `M_BookBench2`: same method; groups whose variants legitimately differ print each checksum | [2026-11-29-ch2-results.txt](benchmarks/2026-11-29-ch2-results.txt) |
| 2026-11-29 C | Cross-check of run A with VBA Performance Manager | `M_BookBench_PM`: four workloads of run A timed with `cPerformanceManager.MeasureProcedure` (10 runs, 2 warm-up), plus the Manager's timer diagnostics | [2026-11-29-pm-crosscheck.txt](benchmarks/2026-11-29-pm-crosscheck.txt) |
| 2026-11-29 D | Chapter 3 (strings), plus behaviour facts | `M_BookBench3`: same method as run B; `RegExp` is late-bound `VBScript.RegExp` | [2026-11-29-ch3-results.txt](benchmarks/2026-11-29-ch3-results.txt) |
| 2026-11-29 E | Chapter 4 (arrays and collections) | `M_BookBench4`: same method; `Scripting.Dictionary` late bound, `WorksheetFunction.Sort` late bound | [2026-11-29-ch4-results.txt](benchmarks/2026-11-29-ch4-results.txt) |
| 2026-11-29 F | Chapters 9-11 (files, classes, binding), plus behaviour facts | `M_BookBench5` with the classes `cBench5Item` and `cBench5Node`; same method; one temporary 6 MB file in TEMP, deleted after the run. `M_BookBench5_Early` (needs a reference to Microsoft Scripting Runtime): `Dictionary` early against late bound, median of 5 | [2026-11-29-ch10-results.txt](benchmarks/2026-11-29-ch10-results.txt), [2026-11-29-ch11-early-results.txt](benchmarks/2026-11-29-ch11-early-results.txt) |
| 2026-11-29 G | Chapter 15 (Windows API), rewritten for 64-bit Office (`PtrSafe`, `LongPtr`, `CloseHandle`) | `M_BookBench6`: same method; the last group starts `cmd /c exit 3` in a hidden window | [2026-11-29-ch15-results.txt](benchmarks/2026-11-29-ch15-results.txt) |
| 2026-11-29 H | CSV import and export, from a review of three VBA CSV libraries | `M_BookBench7`: same method; one temporary UTF-8 CSV of 10 MB (150,001 lines x 8 fields, accented names, `€`, quoted fields with commas and doubled quotes) in TEMP and a scratch sheet, both deleted after the run | [2026-11-29-csv-results.txt](benchmarks/2026-11-29-csv-results.txt) |
| 2026-11-29 I | Working with the sheet: the checker rules `PERF001`, `PERF002`, `PERF005`, `PERF006`, `PERF012` | `M_BookBench8`: same method, plus an untimed reset before and an untimed check after every timed run; four scratch sheets, deleted after the run; calculation manual, events off, `ScreenUpdating` off unless a variant turns it on | [2026-11-29-sheet-results.txt](benchmarks/2026-11-29-sheet-results.txt) |
| 2026-12-01 J | Formulas, lookups and recalculation: the checker rules `PERF007`, `PERF008`, `PERF010`, `PERF013`, `PERF021` | `M_BookBench9` with the class `cBench9Events` (a change handler that only counts): same method as run I; the reset before each run knows which variant follows; five scratch sheets, deleted after the run. The first run of the day left 500 volatile UDF cells on a scratch sheet during groups 5 and 7, which hid what those groups measure; the module was corrected and the run repeated. Groups 1-4 and 6 agree between the two runs within their spread | [2026-12-01-formulas-results.txt](benchmarks/2026-12-01-formulas-results.txt); first run, groups 5 and 7 not valid: [2026-12-01-formulas-first-run.txt](benchmarks/2026-12-01-formulas-first-run.txt) |
| 2026-12-01 K | Growing arrays, output and loop conditions in hot loops, objects created in a loop: the checker rules `PERF004`, `PERF011`, `PERF018`, `PERF020`, `PERF024` | `M_BookBench10`: same method as run J, no reset needed between runs except freeing the array built; one scratch sheet, deleted after the run. Two runs, both with the VBA editor and the Immediate window open: the first on the usual machine, forced while another Excel, a runner job and 16% CPU were busy; the second on another machine (Excel 365 build 20527, 64-bit) with a clean pre-flight. Many variants under 1 ms have a spread above 20% in both runs, so only ratios above 2x that both runs agree on are drawn on | [2026-12-01-loops-results.txt](benchmarks/2026-12-01-loops-results.txt); first run, forced: [2026-12-01-loops-first-run.txt](benchmarks/2026-12-01-loops-first-run.txt) |
| 2026-12-08 L | Claims of a second VB6 book (cross-process calls, ADO, UserForm lists, arithmetic) and of older VB tip collections (reference chains, `And` against nested `If`, string compares, parentheses around arguments, shrinking strings, removing array and `Collection` items, file reads, `Variant` counters) | `M_BookBench11` with `M_BookBench11Text` (a module under `Option Compare Text`); needs references to Microsoft ActiveX Data Objects 6.1 and Microsoft Forms 2.0 and an empty UserForm named `fBench11List`, inserted by hand instead of a `.frm` (the controls are added at run time); ADOX and ACE late bound. Same method as run K; a group that fails is reported and skipped. One hidden second Excel instance, a temporary `.accdb`, a temporary file in TEMP and scratch sheets, all removed after the run. Excel 365 build 20527, 64-bit, VBA editor closed, idle pre-flight. Three full runs on the same day: the third measured every group and is the result. The first two failed group 25 (an overflow in its input) and the fact on a parenthesised `Range` (error 9), both bugs of the module fixed since, and the first ran before the UserForm was inserted (groups 5-6 not measured). The ranges in this document span the three runs; their ratios agree, while the absolute times of the third run are about half those of the first | [2026-12-08-book2-results.txt](benchmarks/2026-12-08-book2-results.txt); earlier runs, groups 25 and 5-6 as stated: [2026-12-08-book2-first-run.txt](benchmarks/2026-12-08-book2-first-run.txt), [2026-12-08-book2-second-run.txt](benchmarks/2026-12-08-book2-second-run.txt) |
| 2026-12-08 M | Follow-ups of runs A, I and K: `Debug.Print` with the VBA editor closed (`PERF020`), a `Dictionary` per pass early and late bound with creation and release timed apart (`PERF011`), the `Range("A:A").Value2` read alone (`PERF012`), `DoEvents` on a `Timer` or `QueryPerformanceCounter` clock (`PERF009`), a 2-D array grown on its last dimension (`PERF004`) | `M_BookBench12` (needs a reference to Microsoft Scripting Runtime): same method as run K, an untimed step before each run that frees what the last one built or builds what group 4 releases; one scratch sheet, deleted after the run. Excel 365 build 20527, 64-bit, idle pre-flight. All eight groups with the editor and the Immediate window open, then group 1 alone (`BENCH12_RunPrintOnly`) with the editor closed, on the same machine | [2026-12-08-followups-editor-open.txt](benchmarks/2026-12-08-followups-editor-open.txt); group 1, editor closed: [2026-12-08-followups-editor-closed.txt](benchmarks/2026-12-08-followups-editor-closed.txt) |

To repeat a run: import the module from [`benchmarks/`](benchmarks/) into an
empty macro-enabled workbook, close every other Excel window and run its entry
point (`BENCH_RunAll`, `BENCH2_RunAll`, `BENCH3_RunAll`, `BENCH4_RunAll`, `BENCH6_RunAll`, `BENCH7_RunAll`, `BENCH8_RunAll`, `BENCH5_RunAll` after importing
`cBench5Item.cls` and `cBench5Node.cls`, `BENCH9_RunAll` after importing
`cBench9Events.cls`, `BENCH10_RunAll`, `BENCH11_RunAll` after importing
`M_BookBench11Text.bas`, inserting an empty UserForm named `fBench11List` and
adding a reference to Microsoft ActiveX Data Objects 6.1, `BENCH12_RunAll` after adding a reference
to Microsoft Scripting Runtime (then `BENCH12_RunPrintOnly` with the editor in
the other state); for `BENCH_PM_CrossCheck`, import the
Performance Manager first). Save the sheet it writes as a new results file;
never edit an old one.

### How far the numbers can be trusted

- **Cross-check (run C):** for the three workloads that run 14-700 ms (two
  `If`, `WorksheetFunction.Min`, `ByVal` array), the Performance Manager
  reproduces run A within 4-8% in absolute time and within 2% in ratio
  (`WorksheetFunction.Min` against two `If`: 32.3x against 31.8x). The fourth,
  the `ByRef` array at 0.026 ms, is dominated by the `Application.Run`
  dispatch in run C (0.058 ms), so its time and the `ByVal`/`ByRef` ratio
  (26,000x in run A, about 12,000x in run C) are not comparable; the absolute
  cost of the `ByVal` copy (3.4-3.5 ms per call) agrees. Quote two significant
  figures and rely on ratios more than on absolute times, except for workloads
  shorter than about 1 ms.
- **Result checks:** in runs A-I each module compared only the last of the
  six runs of a variant (the warm-up and five timed runs) with the first
  variant; a difference in an earlier run would not have been reported.
  Every variant starts from the same data and none depends on time or
  randomness, so the recorded results stand, but the check was weaker than
  its "same" suggests. `M_BookBench8`, `M_BookBench9` (run J),
  `M_BookBench10` (run K), `M_BookBench11` (run L) and `M_BookBench12`
  (run M) compare every run,
  warm-up included, and keep the first difference. `M_BookBench` to
  `M_BookBench7` and `M_BookBench5_Early` were given the same check on
  2026-12-07 (#52) and compiled in Excel, but not run again: the figures of
  runs A-H were taken with the weaker check.
- **`Application.Run` costs about 24 us per call** (run C baseline). A harness
  that dispatches through it, such as `M_PerfTimer`, must time blocks of at
  least about 10 ms, or subtract a baseline measured on an empty `Sub`.
- **Clock resolution** (runs B and C): `Timer` steps by 3.9 ms (1/256 s),
  `timeGetTime` by 1 ms, the system tick is 15.6 ms; `QueryPerformanceCounter`
  ticks at 10 MHz, but one read through `Declare` costs about 1.5-3 us. On
  the machine of run M, `Timer` stepped by 1-2 ms and one counter read cost
  about 0.7 us inside a loop. Time a loop of many operations, never one short
  operation.

## What costs time

Ranked by cost over 100,000 calls or loop passes. The IDs are stable labels,
not ranks: a row added later keeps its own ID in its ranked place.

| # | Pattern | Cost per call or pass | Ratio | Over 100,000 | Run | Fix |
| --- | --- | --- | --- | --- | --- | --- |
| R34 | An argument in extra parentheses (`Foo (x)`, `Call Foo((x))`), so VBA passes a copy: a 10,000 x 20 `Variant` array, a 10,000 x 20 `Range`, a 100,000-character `String` | array 6.4-17 ms per call; `Range` 33-123 ms; `String` 6.8-22 us | 21,000-30,000x `Foo x`; `Range` 3,300-7,100x; `String` 74-95x | **about 640-1,700 s; a `Range` 3,300-12,300 s** | L | `Foo x` or `Call Foo(x)`. A parenthesised `Range` also arrives as a `Variant()` of its values, and changes to a parenthesised array are lost (see traps) |
| R33 | A cell written and read in a second Excel instance (`CreateObject("Excel.Application")`), one cell at a time | 7.9-20 ms per cell | 120-150x the same loop in this instance; 210-290x one block in the second instance | **about 790-2,000 s** | L | One block write and one block read per call (37-78 ms for 1,000 cells in the second instance, 23-27x the same block here) |
| R21 | A cell written while the workbook holds volatile cells and calculates on each write (automatic mode, or `Calculate` per write): 500 cells of a volatile UDF (`PERF013`, `PERF010`, `PERF021`) | 5.1-5.6 ms per write, about 10 us per volatile UDF cell | 103x the same write beside a non-volatile UDF; 9x a write with no volatile cells; 3,200x all guards off and one block write | **about 540 s** | J | Drop `Application.Volatile` (pass every input as an argument); calculation manual for the loop and one `Calculate` after it |
| R1 | Large array passed `ByVal ... As Variant` (10,000 x 20) | 3.4 ms | 26,000x `ByRef` | **about 340 s** | A, C | Pass `ByRef` when the callee only reads it |
| R35 | A query per item with the value joined into the SQL (`Connection.Execute`), 1,000-row ACE table | 0.71-2.6 ms per query | 3.0-3.5x one prepared `Command` with a parameter; a `Command` with `Prepared = False` 1.8-1.9x | **about 71-260 s** | L | One `Command` with `Prepared = True` and a parameter, created before the loop; better, one query for all the keys. Joining values into SQL is also an injection risk |
| R17 | `.Select` then `ActiveCell` per cell, with `ScreenUpdating` on (`PERF001`) | 1.6 ms | 55x a direct write; 2.5x with `ScreenUpdating` off (44 us per `Select`) | **about 160 s** | I | Write through the range: `ws.Cells(r, c).Value2 = x`; turn `ScreenUpdating` off |
| R25 | `Debug.Print` on every loop pass (`PERF020`), VBA editor open or closed | 0.45-1.8 ms per line: 0.45 and 1.8 ms on two machines with the editor open (K); 1.1 ms open and 1.7 ms closed on a third (M) | 10,700-46,000x the same loop without it; behind `If` on a `False` constant or `#If`, no cost | **about 45-180 s** | K, M | Remove it, or keep it behind a `Const` or `#Const` debug flag; for progress, print every 1,000 passes. Closing the editor does not lower the cost |
| R16 | A row deleted inside a loop (`PERF005`), 2,500 scattered rows of 5,000 | 0.86 ms per delete | 152x rebuilding the block in an array | **about 86 s** | I | For an isolated block of values (no formulas, no row formatting, no other columns on the same rows): rebuild the kept rows in an array, clear the block, write once. Otherwise sort so the doomed rows form one block and delete it once. `Union` and `AutoFilter` are no better when the rows are scattered (see run I) |
| R24 | A cell written per pass with formulas that depend on it, no guard (`PERF021`, `PERF010`): 2,000 simple formulas, automatic calculation, `ScreenUpdating` on, a change handler | 0.62 ms per write; 0.39-0.44 ms with calculation automatic or `Calculate` per write alone | 17.5x the same loop with all three guards off and one `Calculate` after it; 350x one block write | **about 62 s** | J | `Calculation = xlCalculationManual` first (3.9x alone), then `ScreenUpdating` and `EnableEvents` off (1.2x each); one `Calculate` after the loop; best, one block write |
| R20 | `Range.Find` per lookup in a loop (`PERF007`), half the keys missing | 0.57 ms per call at 1,000 rows, 5.3 ms at 10,000, 58 ms at 100,000 (about 0.58 us per row of the table) | 46-106x `VLookup` on the same table | **about 57 s at 1,000 rows** | J | Never in a loop: index the keys once (Dictionary), or `Match(k, keys, 1)` on sorted keys; keep `Find` for a single search |
| R26 | `CreateObject("Scripting.Dictionary")` on every loop pass (`PERF011`) | 0.28-0.42 ms per creation (creation and release timed together) | 130-220x one Dictionary emptied with `RemoveAll` on each pass (K); 160x one late-bound and 410x one early-bound Dictionary (M); 56x `New Scripting.Dictionary` per pass with a reference (5 us, M); 1,600-1,800x a `New Collection` | **about 28-42 s** | K, M | Create it once before the loop and call `RemoveAll` on each pass (it keeps its `CompareMode`: see traps). When a new one per pass is needed, `New Scripting.Dictionary` with a reference |
| R27 | `ws.UsedRange.Rows.Count` in a loop condition (`PERF024`) | 0.21-0.22 ms per pass | 7,200-10,600x a bound copied to a local before the loop | **about 21 s** | K | Read the last row once, before the loop |
| R18 | Formatting one cell at a time (fill, bold, number format) | 184 us per cell | 595x one call on the block; one row at a time 117x | **about 18 s** | I | Format the whole block, or whole columns of it, in one call; conditional formatting or a style for data-dependent formats |
| R36 | `AddItem` per item on a ListBox or ComboBox, 5,000 items | ListBox 75-190 us per item; ComboBox 12-48 us | ListBox 97-128x `.List = array`; ComboBox 29-61x; hiding the control while it is filled 0.9-1.16x | **about 7.5-19 s** | L | Fill a `Variant` array, then one `.List = arr` |
| R3 | `DoEvents` on every loop pass (`PERF009`) | 46 us on one machine (A), 0.30 ms on another (M) | 1,700-11,900x no `DoEvents` | **about 4.6-30 s** | A, M | `If i Mod 1000 = 0 Then DoEvents`, or every 0.1 s by a clock read every N passes: `Timer` resets to 0 at midnight, and `QueryPerformanceCounter` read on every pass cost 0.7 us (29x the empty loop, M) |
| R28 | `Application.StatusBar` set on every loop pass (`ScreenUpdating` off) | 54-72 us per update | 980-1,600x the loop without it | **about 5.4-7.2 s** | K, M | Update it every 1,000 passes, or every 0.2 s by a clock |
| R22 | Exact `VLookup` or `Match` per lookup in a loop (`PERF007`), half the keys missing | 12 us at 1,000 rows, 53 us at 10,000, 0.55 ms at 100,000 (about 5.5 ns per row of the table) | 13x / 18x / 36x the fastest form at each size | about 5.3 s at 10,000 rows | J | Above about 250 lookups: one read and a Dictionary (building it costs about 1.4 us per row), or a binary search when the keys are sorted. Sorted keys: `Match(k, keys, 1)` and check the key found (15 us whatever the size) |
| R2 | `S = S & X` in a loop (`PERF003`) | grows with the length built: 0.8 us per append at 10,000 numbers, 2.6 us at 30,000 | 11x a buffer at 10,000, 35x at 30,000 | about 0.9 s for 100,000 short pieces (estimate, quadratic); minutes for 100,000 CSV lines (estimate) | D | `Join` of a `String` array (simplest, 1.8x the buffer), or `Mid$` into a buffer that doubles |
| R23 | `Evaluate` or the `[B1]` shorthand per row (`PERF008`) | 30-33 us | 260-290x the same calculation in VBA; 5.4x reading the cell with `Range("B1").Value2` | **about 3.2 s** | J | Read inputs once into variables or an array; when a formula is needed, one `Evaluate` over the block (0.16 us per row) |
| R38 | A cell read through the full chain `ThisWorkbook.Worksheets(name).Cells(r, 1).Value2` | 9.9-44 us per read | 1.6-2.4x a `Set ws` hoisted before the loop; 99-155x one block read. `With ws` was 1.1-1.7x slower than the variable (`Worksheets()` returns `Object`) | **about 1.0-4.4 s** | L | One block read (R19); otherwise `Set ws` once, as a typed `Worksheet` variable |
| R19 | `Cells(r, c).Value` read and write per row (`PERF002`) | 31 us per row: about 27 us per write, 3.6 us per read | 42-46x one `.Value2` read and one write, the same at 1,000, 10,000 and 100,000 rows | **about 3.1 s** | H, I | One `.Value2` read into an array, work in the array, one write |
| R37 | `If a And Cond` where `Cond` reads a cell or calls a function: `And` evaluates both sides | the cell read, 3.9-23 us per pass, paid even when `a` is `False` | with `a` `False`, 770-1,750x a nested `If a Then If Cond`; 7.5-9.5x for a function call; 2.5-3.8x for a plain comparison | about 0.4-2.3 s | L | Nested `If`, the cheap or most often `False` test first. With `a` `True` both forms cost the same |
| R40 | `AddNew`, one `rs.Fields(...).Value` per field and `Update`, per row of a disconnected `Recordset` (4 fields) | 7.6-28 us per row | 1.6-1.95x `AddNew FieldNames, Values` with two arrays | about 0.8-2.8 s | L | `rs.AddNew FieldNames, Values`, the names array built once |
| R30 | `CreateObject("Scripting.FileSystemObject")` on every loop pass (`PERF011`) | 7-10 us per creation | 6-10x one object reused | about 0.7-1.0 s | K | Create it once before the loop |
| R39 | `MoveNext` loop reading `rs.Fields("Name").Value`, 20,000 rows x 4 fields | 2.8-10.5 us per row | 2.3-4.8x `GetRows` and a loop over the array; `Fields(1)` 1.5-3.3x; cached `Field` objects 1.15-2.0x; `Range.CopyFromRecordset` and one block read 3.0-4.2x | about 0.3-1.0 s | L | `GetRows`; when a row loop is needed, set the `Field` objects once before it |
| R41 | A file read or written one element at a time with `Get` or `Put` | 3.4-7.3 us per byte read; 7.6 us per `Long` written and read back | 213-232x `Get` of 60,000-byte chunks or of the whole file (within 1.16x of each other); 1,300x one `Put` and one `Get` of the array (one run) | about 0.3-0.8 s | L | `Get` the whole file, or large chunks, into a `Byte` array; `Put` and `Get` a whole array in one statement |
| R29 | `ws.Cells(ws.Rows.Count, 1).End(xlUp).Row` in a loop condition (`PERF024`, `PERF002`) | 6.8-7.5 us per pass | 230-360x a local copy | about 0.7 s | K | Read the last row once, before the loop |
| R4 | `VBScript.RegExp` created per call; `RegExp` where `Like` or `InStr` would do | 3.6 us per creation; 0.8 us per `Test` | 61x `Like` when created per call, 13x when created once; 12 `InStr` loops beat one alternation `Execute` 24x | about 0.36 s per call site | D | `Like` for fixed shapes, `InStr` for literal words; `RegExp` only for patterns they cannot express, created once outside the loop |
| R5 | Any `WorksheetFunction` call in a loop (`Min`, `Round`) | 2.2 us | 25-32x the VBA equivalent | about 0.2 s | A, B, C | Compute in VBA; for Excel-identical rounding see the traps below |
| R14 | Method call or property read through a variable declared `As Object` (late binding) | 1.4 us per call, 1.6 us per property read | 19x the same call through a typed variable (`As cMyClass`, 70 ns); 110-140x code inline | about 0.15 s per call site | F | Declare the variable with its class, or with the library type after adding the reference (`Scripting.Dictionary`); keep `As Object` outside hot loops |
| R15 | A Windows API call through `Declare` (any function, even a trivial one) | 0.7-1.7 us per call | 17-42x a VBA function call (41 ns) | about 0.07-0.17 s per call site | G, M | Keep API calls out of hot loops; call once and reuse the result. This is also why one `QueryPerformanceCounter` read costs about 0.7-1.7 us |
| R6 | Long `String` (100,000 chars) passed `ByVal` | 4.9 us | 100x `ByRef` | about 0.5 s | A | Pass `ByRef` when the callee only reads it |
| R7 | Scanning a string character by character with `Mid$` | 62 ns per character | 16x `InStr` to find a character; 5x a `Byte` array to process each one | about 0.06 s per million characters | D | `InStr` / `InStrRev` / `Like` to find; `b() = s` and step 2 through the bytes to process |
| R8 | Functions taking an interval or format string: `DateDiff`, `DatePart`, `Format$` | 0.3-0.9 us | 3-14x the direct form | about 0.03-0.09 s | B | `d1 = d2`, `d2 - d1`, `Year`, `Month`, `Day`, `Weekday`; `CLng(d)` as a key |
| R31 | `ReDim Preserve` for every item added (`PERF004`), 1-D array, 10,000 or 100,000 input items | 80-200 ns per input item for `Long`, 140-420 ns for `String` | 2.4-6.7x sizing to the input and trimming once; doubling or chunks of 1,000 within 1.5x of that; a `Collection` filled then copied 4-6.5x. A 2-D array grown on its last dimension: 3.7x at 10,000, 5.8x at 100,000 (M) | about 0.01-0.04 s | K, M | Size to an upper bound (the rows of the source) and trim once; when there is none, double the capacity. Not a `Collection` as a buffer |
| R9 | `ParamArray` helper (max of three) | 415 ns | 6x inline `If`; a typed two-argument function is 2.2x | about 0.04 s | A | Inline `If`, or a typed function with a fixed argument list |
| R10 | `Switch(...)` instead of `If`/`ElseIf` | 380 ns | 5.5x | about 0.04 s | A | `If`/`ElseIf` or `Select Case` |
| R32 | `IIf` instead of `If` (`PERF018`) | 80-110 ns more per call | 3.2-3.7x; 2.8-2.9x with a function call in the branch not taken, which runs every time | about 0.01 s | K | `If ... Then ... Else`; the stronger reason is correctness: both branches run (see traps) |
| R11 | Swapping long strings (1,500 chars) while sorting | 190 ns | 12x swapping two `Long` indices | about 0.02 s | D | Sort an index array and leave the strings in place |
| R12 | `For Each p In Array(...)` inside a large loop | 77 ns per element | 5x a typed array built once | about 0.08 s for 10 elements | A | Build a typed array once, loop with `For i` |
| R13 | Value read through `Property Get`, or a `Sub` call per pass | 45 ns | 5x a local variable | about 0.005 s | A | Matters only past millions of passes: copy to a local before the loop |

### Searching, sorting and collections (run E)

These costs grow with the size of the data, so a per-call figure is not
enough: the table gives the size measured and what it becomes at a larger
size. Figures at the larger size are estimates from the growth rate.

| # | Pattern | Measured | Ratio | At a larger size | Fix |
| --- | --- | --- | --- | --- | --- |
| S1 | Linear scan to find a value, once per item (`For j ... If a(j) = x`) | 650 us per search in 100,000 sorted values | 1,100x a binary search | 100,000 searches: about 65 s | Binary search on a sorted array (0.6 us), or a `Dictionary` built once; over strings, search with the comparison the array was sorted with (`patterns.md` B11) |
| S2 | `col(i)` inside `For i = 1 To col.Count` (`PERF019`) | 27 us per read at 20,000 items: 0.54 s for one pass | 520x `For Each` | 100,000 items: about 13 s per pass (estimate, quadratic) | `For Each`, or copy to an array once |
| S3 | Nested loops comparing every pair (duplicates, matching two lists) | 0.12 s for 5,000 items | 19x a `Dictionary` pass | 50,000 items: about 12 s (estimate, quadratic) | One pass with a `Dictionary`; copying `a(i)` to a variable saves only 22% |
| S4 | Emptying a `Collection` with `Remove` from the end | about 15 us per `Remove` at 10,000 items (17.7 us with the build) | 7.7x `Remove 1`; `Set col = New Collection` costs nothing | | `Set col = New Collection`, when no other variable, field or `ByRef` holder refers to the same collection (they keep the old items); to empty the object they all see, `Remove 1` in a loop (1.06x the build) |
| S5 | Sorting a `Variant` array | 2.6 us per element (50,000 values) | 4.4x QuickSort on `Double()`; ShellSort on `Double()` is 2.5x | | QuickSort on a typed array, or one `WorksheetFunction.Sort` call (1.14x QuickSort) |
| S6 | Sorting dates (or any integer keys in a narrow range) with a comparison sort | 0.48 us per element | 7x CountSort | | CountSort: one counter per day |
| S7 | Loops over `Variant` arrays, as `Range.Value` returns | 34 ns per element | 2x a `Double()`; 2.8x when a `Double()` is passed `As Variant` | 1,000,000 elements: about 16 ms extra per pass | Copy to a typed array when the data is read several times |
| S8 | `Collection` plus `On Error Resume Next` to drop duplicates | 2.6 us per item | 2.2x `Dictionary.Exists` | | `Dictionary.Exists`; also stops the error trap hiding real errors. `Collection` keys ignore case: set `CompareMode = vbTextCompare` before the first `Add` to keep the same duplicates |
| S9 | `col.Remove i` in a backward loop, removing 20,000 of 40,000 items (run L) | 0.39-0.99 ms per `Remove` | 820-1,150x copying the kept items to a new `Collection`; 8,700-11,800x a `Long` array | | Copy the kept items to a new `Collection` (or to an array) in one pass; `Remove` by index walks the list to the position |
| S10 | Removing an array element by shifting the tail down, then `ReDim Preserve` (run L) | 0.68-1.7 ms per removal at 100,000 `Long` values | 3.2-3.4x at 1,000 values, 29-34x at 10,000, 335-376x at 100,000 against swapping with the last and one `ReDim` at the end | quadratic in the size | Swap with the last element and count, one `ReDim Preserve` at the end (order lost; `ReDim Preserve` per removal is within 1.24x); to keep the order, copy the kept items in one pass (1.1-1.7x) |
| S11 | Head-chopping: `X = Mid$(X, p + 1)` after each token (run L) | 3.4-10 us per token at 10,000 tokens (100 KB), 10-26 us at 30,000 | 18-31x `InStr` from a moving start; 58-69x at 30,000 tokens | 100,000 tokens (1 MB): about 3.5-8.6 s (estimate, quadratic) | `InStr` from a moving start and `Mid$` per token; `Split` is 1.4-2.2x that and simpler |
| S12 | A piece of a long string replaced by rebuilding it (`X = Left$(X, p - 1) & piece & Mid$(X, p + n)`) (run L) | 1.3-2.8 ms per replacement at 1,000,000 characters; 16-50 us at 100,000 | 21,000-34,000x the `Mid$` statement at 1,000,000 characters; 460-700x at 100,000; 6-7.5x at 1,000 | grows with the length | `Mid$(X, p, n) = piece` when the piece has the same length (it never changes the length: see traps) |

Lookups by key, 100,000 lookups among 100,000 string keys:

| Method | Per lookup | Note |
| --- | --- | --- |
| Hash table written in VBA | 0.72 us | Fastest, but code to write and test |
| Binary search on a sorted `String` array | 0.76 us | Simple; needs the keys sorted once |
| `Collection` key plus `On Error` | 2.7 us | Raises an error on every miss |
| `Scripting.Dictionary.Exists`, early bound (`As Scripting.Dictionary`) | 1.6 us | Run F; `Add` 0.9 us |
| `Scripting.Dictionary.Exists`, late bound (`As Object`) | 2.2-2.9 us | Runs E and F; `Add` 1.4 us. Each call crosses into a COM object, like a `WorksheetFunction` call (R5) |

`Scripting.Dictionary` is the right replacement for an O(n) scan or a nested
loop (S1, S3), but each call costs about 1-3 us. For many lookups in a fixed
table, such as a holiday calendar or curve pillars, a sorted typed array with a
binary search is about 2x faster per lookup than an early-bound `Dictionary`
and 3-4x faster than a late-bound one. Early binding (a reference to Microsoft
Scripting Runtime) makes `Dictionary` calls about 1.5x faster, much less than
the 19x measured on a VBA class (R14), because the dictionary itself does real
work (hashing the key) on every call.

### Memory API calls: when `CopyMemory` pays off (run G)

`CopyMemory` (`RtlMoveMemory`) is one API call (about 1.7 us, R15) that moves
any number of bytes at memory speed, while a VBA loop costs about 20 ns per
`Double`. The break-even is about 100 elements per call.

| Task | VBA | `CopyMemory` | Verdict |
| --- | --- | --- | --- |
| Copy a whole numeric array (1,000,000 `Double`) | `b = a`: 0.8 ms | 0.8 ms | Use `b = a`: as fast, no API |
| Copy a slice (1,000,000 of 2,000,000) | `For` loop: 20 ms | 0.9 ms (24x) | Worth it only when repeated many times |
| Insert 500 values into a sorted array of 100,000 (shift the tail) | `For` loop shift: 516 ms | 8.7 ms (59x) | The one clear case: large overlapping moves, repeated. Consider first whether collecting the values and sorting once avoids the inserts |
| Swap two string pointers | index swap: 17 ns | 5.1 us (300x slower) | Never: three API calls cost more than any copy they save |

Rules for safe use on 64-bit Office: declare with `PtrSafe` and a `LongPtr`
length; keep addresses in `LongPtr` variables; pass array elements `ByRef`
(`CopyMemory b(1), a(1), n * LenB(a(1))`) and addresses `ByVal`; numeric
element types only. A zero length is harmless (run G), contrary to the book.

### CSV import and export (run H)

One UTF-8 file of 10 MB, 150,001 lines of 8 fields.

| Step | Slow form | Fast form | Ratio | Fast form time |
| --- | --- | --- | --- | --- |
| Read and decode UTF-8 | `ADODB.Stream` `LoadFromFile` + `ReadText`: 11.3 s | `Get` of the bytes + `MultiByteToWideChar` (`CP_UTF8`, `MB_ERR_INVALID_CHARS`) | **700x** | 16 ms |
| Same, without the API | VBA byte loop that decodes and validates: 1.1 s | the API call above | 70x | 16 ms |
| Parse into a 2-D array | `Mid$` one character at a time: 2.5 s | `InStr` jumps to the next comma, quote or line break (RFC 4180 quotes) | 5.2x | 0.52 s |
| Parse without quote support | `Split` of lines, then of fields: 0.49 s, **wrong result** on quoted fields with commas | `InStr` jumps | 1.08x in favour of `Split` | 0.52 s |
| Write 5,000 x 8 values | `Cells(r, c).Value` per cell: 1.1 s | one `Range.Value` = 2-D array | 22x | 51 ms |
| Same, one row at a time | `Range.Value` per row: 0.23 s | one `Range.Value` | 4.4x | 51 ms |
| One bulk write with `ScreenUpdating` on | 76 ms | `ScreenUpdating` off | 1.5x | 51 ms |
| Export 10,000 lines | `S = S & line`: 0.50 s | `Join` of a `String` array, then encode and `Put` | 5.3x | 93 ms |
| Encode the export | VBA loop: 122 ms | `WideCharToMultiByte` | 1.3x | 93 ms |
| Encode the export through ADODB | `ADODB.Stream` `WriteText` + `SaveToFile`: 94 ms | `WideCharToMultiByte` + `Put` | 1.0x | 93 ms |

What this means for an import: the whole 10 MB file goes from disk to a 2-D
array in about 0.55 s (`Get`, `MultiByteToWideChar`, `InStr` parser), against
about 14 s with `ADODB.Stream` and a `Mid$` parser. `ADODB.Stream` is fine for
writing, but not for reading a large file in one `ReadText`; chunked reads were
not tested. `Split` saves 7% and breaks quoted fields: not worth it. For an
export, `Join` matters more than the encoder.

### Working with the sheet (run I)

| Rule | Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- | --- |
| `PERF002` | Read and write 1,000 / 10,000 / 100,000 cells | per row: 31 ms / 0.31 s / 3.1 s | one `.Value2` read, array loop, one write: 0.75 / 6.9 / 72 ms | 42x / 46x / 44x: the ratio does not grow with size, the cost is linear |
| `PERF002` | Same, reads only per cell | `Cells` read per row, one write: 4.6 ms / 42 ms / 0.43 s | one read | 6x |
| — | Read 50,000 x 4 cells (date, currency, number, text) | `.Value`: 36 ms | `.Value2`: 6.9 ms | 5.1x, 0.14 us per cell |
| `PERF002` | Format 2,000 x 6 cells (fill, bold, number format) | per cell: 2.2 s; per row: 0.43 s | one call on the block: 3.7 ms | 595x; 117x |
| `PERF002` | Format every other row (1,000 rows) | one `Union` of the rows, formatted once: 0.39 s | per row: 0.19 s | **`Union` 2.1x slower** |
| `PERF021` | Same, per row, `ScreenUpdating` on | 0.33 s | off: 0.19 s | 1.8x |
| `PERF001` | Write 2,000 cells | `.Select` + `ActiveCell`: 0.15 s; with `ScreenUpdating` on: 3.2 s | `Cells(r, c).Value2`: 58 ms | 2.5x; 55x |
| `PERF006` | Copy 10,000 x 5 values | `dst.Value2 = src.Value2`: 35 ms (spread 25%); recorder `Select` + `Paste`: 32 ms; `PasteSpecial xlPasteValues`: 26 ms | `src.Copy Destination:=dst`: 23 ms | **the clipboard is not slower**: 1.0-1.55x either way |
| `PERF005` | Delete 2,500 scattered rows of 5,000 | `Rows(r).Delete` in a loop: 2.1 s; `AutoFilter` + delete visible: 2.2 s; **one `Union` + one `Delete`: 7.6 s** | array: keep rows, clear, one write: 14 ms (an isolated block of values) | 152x; 157x; 538x |
| `PERF012` | Read 10,000 values and sum them in a loop to `UBound` | `Range("A:A").Value2` (1,048,576 rows), then the loop over every row: 63 ms | used block through `End(xlUp)`: 1.5 ms | 43x for the read and the scan together. Run M: the read alone 20 ms, 63x the used block; the scan of the 1,048,576 rows adds 34 ms |
| `PERF012` | 200 `Match` / `CountIf` in 10,000 keys, half missing | `Range("A:A")` | used block | **no difference** (1.0x): Excel stops at the used range |

What this changes:

- **Cells one at a time cost about 30 us per row**, whatever the size; the
  write is the expensive half. One block read and write is the fix the skill
  already proposes; run I confirms it at three sizes.
- **`Union` is not a fix for scattered rows or cells.** Building a `Union` of
  1,000-2,500 separate areas cost more than the per-row loop it replaced, for
  formatting (2.1x) and for deleting (3.5x). `AutoFilter` deletes no faster
  than the loop when the visible rows are scattered. Not tested: rows already
  in a few blocks, where `Union` and `AutoFilter` should be fast.
- **The array rebuild replaces a row delete only for an isolated block of
  values.** It rewrites values in place: formulas become constants, row
  formatting stays where it was, and columns outside the block keep their
  rows. In run I the block was values only, with nothing beside it. Otherwise
  sort so the rows to delete form one block and delete it in one call, or
  rebuild every used column and reapply formats.
- **The clipboard costs no time** for a copy of values: `Copy Destination:=`
  was the fastest form, `PasteSpecial` 1.15x. Its costs are side effects: it
  replaces what the user copied, can fail when another program holds the
  clipboard, and leaves Excel in copy mode until `CutCopyMode = False`.
- **`Select` is expensive only with `ScreenUpdating` on** (1.6 ms per call,
  as the window scrolls and repaints); with it off, 44 us.
- **A whole column costs time only when read into VBA.** Reading `A:A` and
  looping to `UBound`, as such code does, cost 43x the used block. Run M
  split it: the read alone costs 20 ms (63x the used block), the scan of the
  empty rows another 34 ms. Worksheet functions over `A:A` cost the same as
  over the used block.

### Formulas, lookups and recalculation (run J)

| Rule | Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- | --- |
| `PERF007` | 1,000 lookups in 1,000 sorted rows, half missing | `Find`: 0.57 s; `VLookup` exact: 12 ms; `Match` exact + `Cells`: 15 ms; `Match(..., 1)`: 14 ms | one read, binary search: 0.95 ms; one read, Dictionary (build included): 3.2 ms | `Find` 595x; `VLookup` 13x; Dictionary 3.3x |
| `PERF007` | 500 lookups in 10,000 sorted rows | `Find`: 2.7 s; `VLookup`: 26 ms | binary search: 1.4 ms; `Match(..., 1)`: 7.1 ms; Dictionary: 9.9 ms | `Find` 1,850x; `VLookup` 18x |
| `PERF007` | 100 lookups in 100,000 sorted rows | `Find`: 5.8 s; Dictionary: 136 ms (the build); `VLookup`: 55 ms | `Match(..., 1)` on sorted keys: 1.6 ms; binary search: 6.9 ms (the read of 200,000 cells) | `Find` 3,760x; Dictionary 88x; `VLookup` 36x |
| `PERF008` | value x rate for 2,000 rows | `ws.Evaluate("A" & r & "*$B$1")` per row: 66 ms; `[B1]` per row: 60 ms; `Range("B1").Value2` per row: 11 ms | rate read once: 0.23 ms; one `Evaluate` over the block: 0.33 ms | 287x; 259x; 48x |
| `PERF010` | 300 writes feeding 2,000 formulas, manual mode | `Application.Calculate` per write: 0.12 s; `Worksheet.Calculate` per write: 0.13 s (both spread over 90%); automatic mode: 0.12 s | one `Application.Calculate` after the loop: 11 ms; one block write and one `Calculate`: 0.88 ms | 11x; 137x |
| `PERF010` | Same, with 500 volatile UDF cells on another sheet | `Application.Calculate` per write: 1.6 s | | 13.5x the same loop without them |
| `PERF013` | 100 writes to cells nothing depends on, beside 500 UDF cells | UDF with `Application.Volatile`: 0.51 s; native volatile formula (`RAND()`): 41 ms | UDF not volatile: 5.0 ms; volatile but manual mode, one `Calculate`: 8.4 ms | 103x; 8x |
| `PERF021` | 1,000 writes feeding formulas, a change handler that only counts | no guard: 0.62 s; `ScreenUpdating` off only: 0.52 s; `EnableEvents` off only: 0.50 s; calculation manual only: 0.16 s | all three off, one `Calculate`: 35 ms; one block write: 1.8 ms | 17.5x; 350x; each guard alone 1.2x / 1.2x / 3.9x |
| `PERF021` | Same, no guard, 500 volatile UDF cells on another sheet | 5.6 s | | 9x without them |

What this changes:

- **`Find` is the slowest lookup by far**: 50-100x an exact `VLookup` on the
  same table, about 0.58 us per row of the table per lookup. It belongs
  outside loops.
- **Exact `VLookup` and `Match` cost grows with the table**, about 5.5 ns per
  row of the table per lookup, with half the keys missing: 12 us per lookup at 1,000 rows, 0.55 ms at 100,000. The
  Dictionary is not always the answer: building it from the table costs about
  1.4 us per row, so it pays off above about 250 lookups (3.3x faster at
  1,000 lookups in 1,000 rows, 2.7x at 500 in 10,000, 2.5x slower at 100 in
  100,000). On sorted keys, `Match(k, keys, 1)` followed by a check of the
  key found costs 15 us at any size: it was the fastest form for few lookups
  in a large table. One read and a binary search in VBA was the fastest
  everywhere else.
- **`Evaluate` and `[A1]` cost about 30 us per call**, as much as writing a
  cell, and `[A1]` is an `Evaluate` of the active sheet. `PERF008` deserves
  the same severity as `PERF002`.
- **Calculation is the guard that matters.** With formulas depending on the
  written cells, manual calculation alone made the loop 3.9x faster;
  `ScreenUpdating` or `EnableEvents` off alone, 1.2x each (with a handler
  that only counts; a real handler costs more). All three gave 17.5x, and one
  block write 350x.
- **One volatile cell type anywhere sets the price of every write.** 500
  cells of a volatile UDF cost 5 ms per write, 10 us per cell, in automatic
  mode or with `Application.Calculate` per write, whatever sheet they are on.
  `Worksheet.Calculate` does not recalculate volatile cells on other sheets
  (0 UDF calls against 500): faster, but those cells stay stale.
- **`Range.Calculate` on the cells just written** is 4x faster than
  `Application.Calculate`, and wrong: the `SUM` over the column was not
  recalculated (run J, group 5: DIFFERENT).

### Loops, growing arrays and objects (run K)

Two runs on two machines, both with the VBA editor open (see the runs table):
the ranges below span both. Many variants under 1 ms were noisy in both runs;
only ratios above 2x that both runs agree on are drawn on.

| Rule | Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- | --- |
| `PERF004` | Keep 2 of every 3 of 100,000 `Long` values in a growing array | `ReDim Preserve` per item: 7.9-11.9 ms; `Collection`, then copy: 11.4-12.1 ms | sized to the input, one trim: 2.2-2.4 ms; doubling: 2.5-2.6 ms | 3.3-5.5x; 5.1-5.3x |
| `PERF004` | Same, `String` values | per item: 13.7-42 ms; `Collection`: 25-28 ms | sized to the input: 5.7-6.3 ms; doubling: 5.9-7.6 ms | 2.4-6.7x; 4.0-4.8x |
| `PERF004` | Same, 10,000 values | per item: 1.4-2.1 ms (`Long` and `String`) | sized to the input: 0.27-0.53 ms | 3.5-5.3x |
| `PERF020` | 5,000 passes of a small sum | `Debug.Print` per pass: 2.2-8.9 s; status bar per pass: 0.31-0.36 s; `Debug.Print` every 1,000 passes: 2.5-15 ms | no output: 0.21-0.52 ms; `Debug.Print` behind `If` on a `False` constant or `#If`: the same | 10,700-24,000x; 980-1,500x |
| `PERF018` | 1,000,000 passes, `x = a(i)` if positive, else 0 | `IIf`: 118-146 ms; Boolean arithmetic: 46-51 ms | `If`/`Else`: 37-39 ms | 3.2-3.7x; 1.2-1.4x |
| `PERF018` | Same, a function call in the other branch | `IIf` with the call: 186-188 ms; `IIf` with the expression inline: 135-139 ms | `If`/`Else`, the call only when needed: 65-67 ms | 2.8-2.9x; 2.0-2.2x |
| `PERF024` | 1,000,000 passes over an array | `Do While i <= UBound(a)`: 30-32 ms; `Do While i <= Len(s)`: 28-29 ms | `For i = 1 To UBound(a)`: 23 ms; a local copy: 27-28 ms | 1.2-1.4x the `For`; 1.0-1.14x a local copy |
| `PERF024` | 10,000 passes, the bound read from an object | `UsedRange.Rows.Count`: 2.1-2.2 s; `End(xlUp).Row`: 68-75 ms; `d.Count` late bound: 4.9-5.4 ms; `col.Count`: 0.40-0.66 ms | a local copy: 0.21-0.30 ms | 7,200-10,600x; 230-360x; 17-26x; 2x |
| `PERF011` | 10,000 passes, each needs an object | `CreateObject("Scripting.Dictionary")` per pass: 3.9-4.2 s; `CreateObject("Scripting.FileSystemObject")` per pass: 88-117 ms | one Dictionary, `RemoveAll` per pass: 19-29 ms; one FileSystemObject: 12-14 ms; `New Collection` per pass: 2.4-2.7 ms (one reused: 2.2-2.6 ms) | 130-220x; 6-10x; 1.0-1.1x |

What this changes:

- **`ReDim Preserve` per item is not the quadratic cost it is said to be**,
  on 64-bit Excel and a 1-D array: 0.08-0.42 us per item at 10,000 and at
  100,000 items, 2.4-6.7x the best form, 10-40 ms in all for 100,000 items.
  Only the `String` case on the second machine grew with the size (0.15 to
  0.42 us per item). Sizing to an upper bound and trimming once was the
  fastest everywhere; doubling and chunks of 1,000 came within 1.5x of it,
  a counting pass first 1.2-2x. Filling a `Collection` and copying it into an
  array was the slowest form, 4-6.5x: it is no fix for `ReDim Preserve`.
  `PERF004` deserves MEDIUM, not HIGH. A 2-D array grown on its last
  dimension behaves the same (run M: 3.7x at 10,000, 5.8x at 100,000); 32-bit
  Excel was not measured.
- **`Debug.Print` costs 0.45-1.8 ms per line** with the editor open (0.45 ms
  on one machine, 1.8 ms on the other, more than deleting a row there: 0.86
  ms, run I). Behind `If` on a `False` constant or inside `#If`, it costs
  nothing. Run M measured it closed: 1.7 ms per line, against 1.1 ms open on
  the same machine.
- **The status bar costs about 65 us per update**, twice a cell write, even
  with `ScreenUpdating` off: throttle it like `DoEvents`.
- **A loop condition matters only when it calls out.** `UBound` and `Len`
  add at most 4 ns per pass against a local copy (up to 1.14x an almost empty
  body), `Collection.Count` 20-40 ns (2x); `Count` on a late-bound object
  about 0.5 us (R14); `End(xlUp)` about 7 us and `UsedRange` about 0.2 ms,
  on every pass.
- **Creating a `Scripting.Dictionary` costs about 0.4 ms** through
  `CreateObject`, on both machines: 100x a `RegExp` (3.6 us, run D) and
  40-60x a `FileSystemObject` (7-10 us). Run M timed the parts apart (see
  below). `New Collection` costs about 0.25 us
  with an `Add` and a read: no reason to hoist it.
- **`IIf` costs about 0.1 us more than `If`**: LOW is the right severity; the
  reason to replace it is that both branches run.

### Book claims, references, strings and removals (run L)

One machine, VBA editor closed; the ranges span the three runs of the day,
group 25 the third only (see the runs table). Ranked rows: R33-R41, S9-S12.

| Group | Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- | --- |
| 1 | Write and read back 1,000 cells | second instance, per cell: 7.9-20 s; this instance, per cell: 65-135 ms | one block here: 1.4-3.5 ms; one block in the second instance: 37-78 ms | 120-150x (per cell, there against here); 23-27x (block) |
| 2 | Read 20,000 rows x 4 fields of a disconnected `Recordset` | `MoveNext`, `Fields("Name")`: 55-210 ms; `Fields(1)`: 36-152 ms; `CopyFromRecordset` and a block read: 97-207 ms | `GetRows`: 24-69 ms; cached `Field` objects: 28-112 ms | 2.3-4.8x; 1.5-3.3x; 3.0-4.2x; 1.15-2.0x |
| 3 | Add 20,000 rows of 4 fields | `AddNew` and one field at a time: 153-555 ms | `AddNew` with two arrays: 91-343 ms | 1.6-1.95x |
| 4 | 2,000 parameterized queries, 1,000-row ACE table | value joined into the SQL: 1.4-5.3 s; `Prepared = False`: 0.73-3.3 s | `Prepared = True`: 0.41-1.8 s | 3.0-3.5x; 1.8-1.9x |
| 5-6 | Fill a ListBox / ComboBox with 5,000 items (two runs) | `AddItem`: 375-954 ms / 61-240 ms | `.List = array`: 3.4-9.5 ms / 1.8-5.2 ms | 97-128x / 29-61x; hiding the control 0.9-1.16x |
| 7 | 1,000,000 passes of `s = s + x ^ k`, whole `x` | `x ^ 2`: 113-213 ms; `x ^ 3`: 96-188 ms | `x * x`: 23-49 ms; `x * x * x`: 22-49 ms | 3.6-4.9x; 3.1-4.8x |
| 8 | 1,000,000 whole-number divisions | `Int(a / b)`: 29-89 ms; `CLng(a / b)`: 33-98 ms | `a \ b`: 18-26 ms | 1.4-3.4x; 1.6-3.7x, unstable |
| 9 | 1,000,000 `+`, `*`, `/` in `Double`, `Currency`, `Single` | all 5.8-32 ms | | `Currency` 1.3-2.4x faster than `Double` on `+`, 0.6-1.5x on `*` and `/`; `Single` 0.9-1.6x `Double`, not faster |
| 10 | Read 100,000 cells | full chain: 1.0-4.4 s; `With ws`: 0.69-2.5 s | `Set ws`: 0.41-2.2 s; one block read: 10-29 ms | 1.6-2.4x; `With` 1.1-1.7x the variable; 99-155x |
| 11-13 | `If a And Cond` against nested `If`, `a` `False` | `And`: comparison 14-35 ms, cell read 0.39-2.3 s per 100,000, function 48-169 ms | nested: 5.3-14 ms, 0.51-1.6 ms, 6.3-18 ms | 2.5-3.8x; 770-1,750x; 7.5-9.5x. With `a` `True`, within 1.1-1.6x for a comparison and 1.16x otherwise |
| 14 | Count one key among 1,000,000 accented mixed-case strings | `StrComp` text: 120-385 ms; `LCase$` both sides: 163-514 ms; `InStr` text: 271-834 ms; `Option Compare Text`: 144-417 ms | `=` binary: 20-84 ms (case-sensitive: another count) | 4.6-6.1x; 6.1-8.3x; 9.9-13.8x; 5.0-7.4x |
| 15-17 | 20 calls with a 10,000 x 20 array or `Range`, 1,000 with a 100,000-character string | `Foo (x)` or `Call Foo((x))`: 129-341 ms; 0.66-2.5 s; 6.8-22 ms | `Foo x`, `Call Foo(x)`: 5-18 us; 0.10-0.59 ms; 0.09-0.26 ms | 21,000-30,000x; 3,300-7,100x; 74-95x |
| 18-19 | Split 10,000 / 30,000 tokens of 9 digits and add them | head-chopping: 34-100 ms / 311-775 ms | `InStr` from a moving start: 1.3-3.9 ms / 4.9-11 ms; `Split`: 2.2-7.8 / 6.7-25 ms | 18-31x / 58-69x |
| 20 | 1,000 replacements of 10 characters in 1,000 / 100,000 / 1,000,000 characters | rebuilt: 0.25-0.77 ms / 16-50 ms / 1.3-2.8 s | `Mid$` statement: 0.03-0.13 ms at every length | 6-7.5x / 460-700x / 21,000-34,000x |
| 21-23 | Remove 1% of 1,000 / 10,000 / 100,000 `Long` values | shifting the tail: 0.07-0.08 ms / 6.3-7.8 ms / 0.68-1.7 s | swap and count: 0.02 ms / 0.2 ms / 1.9-5.2 ms | 3.2-3.4x / 29-34x / 335-376x |
| 24 | Read a 6 MB file and add its bytes | one byte per `Get`: 20-44 s | 60,000-byte chunks: 93-204 ms; one `Get`: 108-220 ms | 213-232x |
| 25 | Write and read back 1,000,000 `Long` values (one run) | `Put` and `Get` per element: 7.6 s | one `Put` and one `Get`: 5.8 ms | 1,300x |
| 26 | Remove 20,000 of 40,000 items | backward `Remove i`: 7.9-20 s | copy to a new `Collection`: 9.5-17 ms; a `Long` array: 0.9-1.7 ms | 820-1,150x; 8,700-11,800x |
| 27 | 10,000,000 passes | `Variant` counter used in the body: 0.50-1.03 s; not used: 0.10-0.22 s | `Long` counter: 0.15-0.29 s; 0.08-0.18 s | 3.1-4.0x; 1.2-1.4x |

What this changes:

- **The large costs are copies and calls, not arithmetic.** Parentheses
  around an argument, a call into another Excel process, rebuilding a long
  string, a per-element file loop, `Collection.Remove` by index and shifting
  an array cost 100x to 34,000x; arithmetic types and operators never more
  than 5x and about 0.2 us per operation.
- **Hiding a list control does not help**: `.List = array` does (R36).
- **`And` does not short-circuit, and the cost is the operand**: a nested `If`
  saves only what the second test costs, so it matters when that test reads
  the sheet or calls a procedure (R37).
- **A variable for the sheet beats `With`**: `ThisWorkbook.Worksheets(...)`
  returns `Object`, so `With` on it stays late bound (R38).
- **Run A's "`Variant` counter not slower" is withdrawn**: with balanced
  operand types a `Variant` counter is 3.1-4.0x slower when the body uses it.
- **Facts checked**: `CLng` rounds half to even (`CLng(5 / 2) = 2`);
  `1.1 ^ 2 = 1.1 * 1.1` is `True`; ADO 10.0 was installed.

Deviations from the issue (#53): an empty UserForm inserted by hand instead
of a `.frm`; head-chopping on 100 KB and 300 KB instead of 1 MB, which would
take about 100 s per run (the two sizes show the quadratic growth); three
full runs instead of one, for the module bugs and the missing form stated in
the runs table.

### Follow-ups of runs A, I and K (run M)

One machine; groups 2-8 and the first table row with the VBA editor open,
the second row with it closed (see the runs table).

| Rule | Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- | --- |
| `PERF020` | 5,000 passes of a small sum, editor open | `Debug.Print` per pass: 5.7 s; status bar per pass: 0.27 s; `Debug.Print` every 1,000 passes: 8.7 ms | no output: 0.17 ms; behind a `False` constant or `#If`: the same | 33,800x; 1,600x |
| `PERF020` | Same, editor closed | `Debug.Print` per pass: 8.5 s; status bar per pass: 0.27 s | no output: 0.18 ms | 46,000x; 1,500x |
| `PERF011` | 10,000 passes that each add and read one key | `CreateObject` per pass: 2.8 s; `New Scripting.Dictionary` per pass: 50 ms | one early-bound Dictionary, `RemoveAll` per pass: 6.9 ms; one late-bound: 18 ms | 410x; 7.3x; 2.6x |
| `PERF011` | Create 10,000 objects and keep them (release not timed) | `CreateObject("Scripting.Dictionary")`: 128 ms; `New Scripting.Dictionary`: 72 ms | `New Collection`: 0.68 ms | 188x; 105x |
| `PERF011` | Release the same 10,000 objects (creation not timed) | Dictionaries: 17-18 ms, created either way | Collections: 0.43 ms | 40x |
| `PERF012` | Read 10,000 values of column A | `Range("A:A").Value2`: 20 ms; with the scan of every row: 54 ms | used block through `End(xlUp)`: 0.32 ms | 63x; 168x |
| `PERF009` | 20,000 passes of a sum | `DoEvents` every pass: 6.0 s; every 1,000 passes: 6.9 ms; a `QueryPerformanceCounter` test every pass: 15 ms | no `DoEvents`: 0.50 ms; a `Timer` test every pass: 1.6 ms | 11,900x; 14x; 29x; 3.1x |
| `PERF004` | Keep 2 of every 3 of 10,000 / 100,000 values in a 2 x n array | `ReDim Preserve` per item: 0.85 / 14.7 ms | sized to the input, one trim: 0.23 / 2.5 ms; doubling: 0.27 / 3.2 ms | 3.7x / 5.8x |

What this changes:

- **`Debug.Print` does not get cheaper with the editor closed**: 1.7 ms per
  line closed, 1.1 ms open, on the same machine. `PERF020` is HIGH (#49).
- **The cost of `CreateObject` per pass is the round trip, not the call.**
  Created and kept alive, a Dictionary costs 13 us through `CreateObject` and
  7 us through `New`, and its release 1.7 us; created and released on every
  pass, 0.28 ms through `CreateObject` and 5 us through `New`. Why the
  late-bound round trip costs so much was not isolated. Creating it once
  and calling `RemoveAll` stays the fix (0.7-1.8 us per pass); when a new
  one per pass is needed, `New` with a reference.
- **A whole column costs mostly in the read**: 20 ms of the 54 ms, and the
  scan of the empty rows the rest.
- **A clock throttle must read the clock every N passes, not on every
  pass.** `Timer` read on every pass cost about 50 ns, but it resets to 0 at
  midnight and stepped by 1-2 ms; `QueryPerformanceCounter` read through
  `Declare` cost about 0.7 us per read, 13x `Timer`. In this test no 0.1 s
  went by, so neither variant called `DoEvents`: the times are the cost of
  the clock alone. `DoEvents` itself cost 0.30 ms per call here, 6.5x run A.
- **2-D arrays grown on the last dimension** cost what 1-D arrays cost in
  run K: `PERF004` stays MEDIUM.

Details of R8 (run B, 1,000,000 calls each):

| Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- |
| Compare two whole dates | `DateDiff("d", d1, d2) = 0` | `d1 = d2` | 13.7x |
| Days in a month | `DateDiff` of two `DateSerial` | `Select Case` on the month plus the `Mod` leap rule | 9.6x (the day-0 `DateSerial` is 2x) |
| Leap year | `IsDate("2/29/" & y)` | `Mod 4 / 100 / 400` | 7.8x |
| Weekday | `DatePart("w", d, vbMonday)` | `Weekday(d, vbMonday)` | 7.8x |
| Key from a date | `Format$(d, "yyyy-mm-dd")` (with `Replace`: 12.5x) | `CStr(CLng(d))` | 5.7x |
| Days to year end | `DateDiff("d", d, DateSerial(y, 12, 31))` | `DateSerial(y, 12, 31) - d` | 4.4x |
| Year | `DatePart("yyyy", d)` | `Year(d)` | 3.0x |

Not worth changing for speed:

| Pattern | Result | Run |
| --- | --- | --- |
| `Static` or module-level variable against a local | 1.2x, about 3 ns | A |
| `GoSub` against a `Sub` call | `GoSub` is faster (15 ns against 55 ns), but harder to read: do not use it | A |
| `Integer` against `Long` counter | `Integer` 10% faster; use `Long` anyway, `Integer` overflows at 32,767 | A |
| `Variant` against `Long` loop counter | 3.1-4.0x slower when the body uses the counter (35-77 ns more per pass), 1.2-1.4x when it does not. Run A found no difference with an unbalanced test (the typed version converted `Long` to `Double` each pass). Matters only in loops of millions; declare counters `As Long` | A, L |
| `a \ b` against `a / b` into a `Long` | 1.5x, about 12 ns; against `Int(a / b)` 1.4-3.4x, 9-63 ns, unstable between runs; semantics differ (see traps) | B, L |
| `x ^ 2`, `x ^ 3` against `x * x`, `x * x * x` | 3.1-4.9x, 65-165 ns per pass; write it out only in loops of millions | L |
| `Currency` or `Single` against `Double` | Within 35 ns per operation: `Currency` 1.3-2.4x faster on `+`, 0.6-1.5x on `*` and `/`, inconsistent between runs; `Single` 0.9-1.6x `Double`, not faster. Choose the type by precision | L |
| Text comparison (`StrComp` or `InStr` with `vbTextCompare`, `LCase$` on both sides, `Option Compare Text`) against `=` | 4.6-14x, but 0.1-0.8 us per compare; choose by meaning, as `=` is case- and accent-sensitive. `StrComp` with `vbTextCompare` was the fastest text form, `InStr` the slowest | L |
| `2 ^ n` against a lookup table | 3.7x, about 60 ns | B |
| `(1 + r) ^ t` against `Exp(t * Log(1 + r))` or repeated multiplication | `^` is the fastest; `Exp/Log` equal within 1 ulp; repeated multiplication 2.2x slower | B |
| Whole dates compared with `=` | as fast as `Abs(d1 - d2) < 1E-10`, and exact for whole dates | B |
| `Left$`, `Trim$`, `UCase$` against `Left`, `Trim`, `UCase` | 1.16x, about 24 ns for three calls (already `PERF016`, LOW) | D |
| Counting a substring with `Replace` and `Len` against an `InStr` loop | `InStr` is 2.3-2.5x faster; both under 20 us on 10 KB | D |
| `UCase$(t) = LCase$(t)` against `Like "*[A-Za-z]*"` to detect letters | `Like` 1.9x faster, but only `UCase$`/`LCase$` sees accented letters | D |
| Loop order over a 2-D `Variant` block (rows or columns outer), or one `For Each` | Within 12% of each other | E |
| `RtlZeroMemory` against a `For` loop to clear part of a numeric array | 84x faster, but 1,000,000 `Double` cost 15 ms with the loop; not worth an API call that corrupts memory on a non-numeric array or a wrong byte count | E |
| Assigning the result array as the last statement of a `Function` | No difference (1%) | E |
| `Friend` against `Public` class methods | 1.15x, about 10 ns | F |
| `Dim x As New C` against `Set x = New C` | No measurable cost per call; the issue is correctness (see traps) | F |
| Public field against `Property Get` (early bound) | 31 ns against 85 ns; a local copy is 11 ns | F |
| Waiting for an external process | `WScript.Shell.Run` with wait 76 ms per `cmd /c` run; API `WaitForSingleObject` 1.33x; the book's `Sleep 100` polling 2x, as each poll can add up to 100 ms. Run G launched the API variants with `Shell` and `OpenProcess`, which can miss a process that exits first (all 54 launches returned the expected exit code, so the run is valid); the module now uses `CreateProcessW`, which returns the handle directly, and that is the form to copy | G |
| Reading a 6 MB text file into lines | `Get` in binary plus `Split` 78 ms; `Line Input` 1.4x; `Input$` 2.1x; `FileSystemObject.ReadAll` 3x: all under 0.25 s | F |
| `.Value` against `.Value2` for reading a block | `.Value` 5.1x, but 0.14 us per cell (36 ms for 200,000 cells); choose by meaning: `.Value` rounds currency cells (see traps) | I |
| The clipboard against direct assignment for a copy of values | Within 1.0-1.55x either way; `Copy Destination:=` was the fastest. Avoid the clipboard for its side effects, not for speed | I |
| Whole-column references inside worksheet functions (`Match`, `CountIf`) | Same time as the used block | I |
| `Worksheet.Calculate` against `Application.Calculate` on a workbook with no volatile cells | Same time (0.44 against 0.40 ms per call, both noisy); `Worksheet.Calculate` only helps when other sheets hold volatile cells, and leaves them stale | J |
| `ScreenUpdating` or `EnableEvents` off alone, with formulas recalculating | 1.2x each; turn calculation to manual first (3.9x), then the other two | J |
| `UBound(a)` or `Len(s)` in a `Do While` condition against a local copy | Up to 1.14x, 0.5-4 ns per pass; hoisting changes the result when the loop changes the bound (see traps) | K |
| `Collection.Count` in a `Do While` condition | 2x on an empty body, 20-40 ns per pass | K |
| Boolean arithmetic (`x = -(a > 0) * a`) instead of `If` | 1.2-1.4x slower than `If`, and harder to read | K |
| `New Collection` per pass against one reused | Within 1.1x, about 0.25 us per pass with an `Add` and a read | K |
| `Debug.Print` behind `If` on a `False` constant, or inside `#If` | No measurable cost: keeping debug output behind a flag is fine | K |
| Fixed-length `String * 30` arrays against variable-length ones | 1.3-2.7x, but 100,000 strings cost 15 ms in all: allocation is no longer a bottleneck | D |

The pattern behind the results: VBA time goes into copying large data, yielding
to Windows, calling into Excel (about 2 us for a worksheet function, 4 us to
read a cell, about 30 us to write or format one or to `Evaluate` a formula,
about 65 us to update the status bar, about 0.2 ms to read `UsedRange`,
about 1 ms to delete a row, 8-20 ms a cell from another Excel process; every write also recalculates each volatile cell,
about 10 us per volatile UDF cell),
building strings by repeated
concatenation, writing to the Immediate window (0.5-1.8 ms a line with the
editor open), calling COM objects such as `RegExp`, or any object through `As Object`
(about 1-4 us a call; creating a `Scripting.Dictionary` about 0.4 ms), and
parsing strings (interval and format arguments, about 0.5 us; `Mid$` one
character at a time, about 60 ns). Variants, `Static`, call overhead, `IIf` and
`ParamArray` cost nanoseconds, and `ReDim Preserve` per item a fraction of a
microsecond; they matter only in loops of millions. Above
all of these sit the algorithmic costs (S1-S3): a scan, an indexed
`Collection` read or a nested loop that grows with the square of the data
turns seconds into minutes as the data grows.

## Correctness traps when optimizing

| Trap | Why it matters | Status |
| --- | --- | --- |
| `End` | Stops at once, skipping error handlers and cleanup: `Calculation`, `ScreenUpdating` and `EnableEvents` stay as the macro left them | Correctness |
| Typing an `Optional` parameter (`Optional x As Long = -1` instead of `Variant`) | `IsMissing(x)` is then always `False`, and a caller passing the default value can no longer be told apart | Correctness |
| `And` / `Or` do not short-circuit | `If i <= UBound(a) And a(i) > 0` still evaluates `a(i)` and raises "subscript out of range"; use nested `If` | Correctness |
| `IIf`, `Choose`, `Switch` evaluate every argument | Every branch runs, side effects and errors included: `IIf(True, f(1), f(2))` called `f` twice, and `IIf(y = 0, 0, 1 / y)` with `y = 0` raised error 11 (run K); `Switch(y = 0, 0, True, x / y)` divides by zero too | Measured |
| `Dim` inside a loop | Does not reset the variable on each pass; removing an explicit `x = 0` in the loop changes the result | Correctness |
| Copying a `Static` or field to a local for a hot loop | Write it back after the loop and on the error path, or the update is lost | Correctness |
| `And` / `Or` / `Xor` on non-integers | Operands are rounded to `Long` first: `-0.4 Or 1` is not negative; values beyond about 2.1e9 overflow | Correctness |
| `Debug.Assert False` left in code | VBA always runs in the IDE: it stops the user's macro | Correctness |
| `CLng`, `CInt`, `Round` round half to even | `CLng(2.5) = 2`, `Round(-2.5) = -2`, while `WorksheetFunction.Round(2.5, 0) = 3`. Moving a calculation between VBA and the sheet changes results at exact halves (run B: 200,000 values to 2 decimals differ by 99.98 in total) | Measured |
| Rounding half away from zero in `Double` | `Sgn(x) * Int(Abs(x) * 100 + 0.5) / 100` gives 2.67 for 2.675. The same formula through `CDec` matches `WorksheetFunction.Round` on all 200,000 values and is 3.7x faster than it | Measured |
| `a \ b` against `Int(a / b)` against `CLng(a / b)` | `\` truncates toward zero (`-7 \ 2 = -3`), `Int` floors (`-4`), `CLng(7 / 2)` rounds half to even (`4`, but `CLng(5 / 2) = 2`). `\` also rounds each operand to a whole number first (`4.5 \ 1.5 = 2`; VBA reference, not measured). Swap them only for whole-number operands within `Long`, non-negative, with an exact division | Measured |
| `Double` precision | `1E18 + 1 = 1E18`; `0.1 + 0.2 <> 0.3`. Sums of amounts that must reconcile to the cent need `Currency` or `Decimal` | Measured |
| Literal arithmetic overflows | `Const SECONDS = 60 * 60 * 24` overflows: small literals are `Integer`. Write `60& * 60 * 24` | Correctness |
| `Timer` at midnight | Resets to 0: a wait loop on `Timer` may never end. A busy wait also holds a CPU at 100%: use `Application.Wait` or `Sleep` | Correctness |
| `CDbl` and `Val` on text | `CDbl` follows the system locale: with an Italian locale `CDbl("1.5") = 15`, silently. `Val` ignores the locale and stops at a comma: `Val("1,5") = 1`. Convert text only after checking its exact format, or parse the digits yourself | Measured |
| `IsNumeric` as validation | Accepts `"1e5"`, `"1.000,5"`, `" 42 "`, `"&H10"`, `"(5)"`, `"5-"` and a currency sign: it answers "can VBA coerce this", not "is this a plain number" | Measured |
| Switching `Left` to `Left$` (and the other `$` functions) on a `Variant` | `Left(Null, 1)` returns `Null`; `Left$(Null, 1)` raises error 94. Excel cells give `Empty`, not `Null`; database fields can give `Null` | Measured |
| `Like` and letters | Under `Option Compare Binary` (the default) `Like` is case-sensitive, and `[A-Za-z]` does not match accented letters | Measured |
| Building a `RegExp` pattern with `Join(words, "|")` | A `.`, `(`, `+`, `$` or `\` inside a word changes the pattern; escape each word first | Correctness |
| `CopyMemory` / `RtlMoveMemory` code from 32-bit sources | Copies of 4 bytes or fixed offsets such as `VarPtr(arr) + 8` assume 4-byte pointers; on 64-bit Office they read or write the wrong memory and crash Excel. Applies to string swaps, array-dimension tricks and `HiWord`/`LoWord` | Correctness |
| `Declare` statements from 32-bit sources | Need `PtrSafe`; every handle, pointer and address (`hProcess`, `hModule`, `VarPtr` results) must be `LongPtr`, not `Long`; plain counts and flags stay `Long` | Correctness |
| Handles opened through the API | `OpenProcess`, `CreateProcessW` (process and thread handles), `LoadLibrary` and similar must be closed (`CloseHandle`, `FreeLibrary`); the book's exit-code example leaks one handle per call | Correctness |
| Waiting on a process started with `Shell` | `Shell` returns a PID only; a short process can end before `OpenProcess`, which then fails. Start it with `CreateProcessW` and wait on the handle it returns, or use `WScript.Shell.Run` with wait | Correctness |
| `GetLastError` from VBA | Unreliable, because VBA makes its own API calls; read `Err.LastDllError` right after the call (run G: 3 = path not found) | Measured |
| Strings returned by the API | Use the length the function returns instead of searching for `vbNullChar`; the `W` functions with `StrPtr` keep Unicode paths intact | Measured |
| `RtlZeroMemory` on part of an array | Only on numeric element types (`Long`, `Double`, `Currency`); on `String`, `Object` or `Variant` elements it corrupts memory. Byte count = elements x `LenB` of one element | Correctness |
| Membership through `InStr(Join(arr, vbNullChar), ...)` | A false match if an element contains `vbNullChar`; rebuilds the whole string on every check | Correctness |
| Multi-key sort through `Format$(number, "0000000.00")` concatenated keys | Negative numbers sort wrongly as text; compare key by key instead | Correctness |
| Hash code summed in a `Long`, slot table as `Integer` (book) | Overflows on long strings and beyond 32,767 slots | Correctness |
| A class's `Public` field passed `ByRef` | The callee changes a copy: `Increment obj.Number` leaves `Number` unchanged (the field is a hidden property pair) | Measured |
| `Dim x As New C` | `Set x = Nothing` followed by `x Is Nothing` returns `False`: every reference recreates the object | Measured |
| Circular references (parent and child, or an object holding a UserForm control) | Neither object is released: `Class_Terminate` ran 0 of 2 times; memory grows with every run. Break the link (`Set a.Other = Nothing`) before releasing | Measured |
| A missing `Set` on an object with a default member | `v = Range("A1")` silently copies the value (here `Empty`) instead of raising an error | Measured |
| Reading a UTF-8 file with `Get`, `Input$` or `Line Input` | Bytes are read as ANSI: one accented letter became two characters. Decode the bytes with `MultiByteToWideChar` (`CP_UTF8`); `ADODB.Stream` with `Charset = "utf-8"` is correct for valid files but 700x slower on 10 MB (run H) | Measured |
| Invalid UTF-8 through `ADODB.Stream` | No error, and the text is cut: the bytes `41 C3 28 42` (`A`, a broken sequence, `(B`) came back as `A` alone; the rest of the file is lost silently. `MultiByteToWideChar` with `MB_ERR_INVALID_CHARS` returns 0 and `Err.LastDllError = 1113`; check it and report the file as invalid (run H) | Measured |
| `.Value` on a cell with a currency format | Returns `Currency`, rounded to 4 decimals: 1.23456 came back as 1.2346; `.Value2` returns the `Double` 1.23456 (run I) | Measured |
| Writing a block back with `.Value` | Formulas in the block become values: a cell with `=1+1` lost its formula (run I). Write back only the columns that changed | Measured |
| Deleting rows top-down in a `For` loop | Skips the row after each delete: rows N N Y N N Y left N Y N Y instead of Y Y (run I). Loop from the bottom, or rebuild in an array | Measured |
| `SpecialCells` with nothing to return | Raises error 1004 ("No cells were found"), for example after a filter that hides every row (run I). Trap the error around the call | Measured |
| A one-cell range | `.Value2` returns a scalar, not an array (run I): code that indexes `Data(1, 1)` fails on one-row data. Check `CountLarge = 1` | Measured |
| Text written to cells through `Range.Value` | Excel converts it with US rules whatever the system locale: under an Italian locale `"1234.56"` became the number 1234.56 and `"1,5"` stayed text; `"007"` became 7 (leading zeros lost); `"2026-11-29"` became a date. The cell also kept the date format of the first value, so the next numbers read back as dates (1234.56 as 18/05/1903 13:26:24). Convert fields to their type in VBA before writing, set `NumberFormat = "@"` on text columns (codes, IDs) first, and set the number format of each column explicitly (run H) | Measured |
| `Application.Evaluate` and the `[A1]` shorthand | Read the **active** sheet: with another sheet active, `[A1]` returned 3 where `ws.Evaluate("A1")` returned 1 (run J). Use `ws.Evaluate` or a `Range`; code that relied on the active sheet changes result when it stops activating | Measured |
| Approximate lookups (`VLookup(..., True)`, `Match(..., 1)`) | Assume keys sorted ascending: on keys 10 down to 1, `VLookup(3, ..., True)` returned `#N/A` while the exact form returned the right row (run J). Use them only on ascending keys, and check that the key found equals the one sought | Measured |
| `Range.Calculate` instead of `Application.Calculate` | Recalculates only that range: a `SUM` that depended on it kept its old value (run J). Use it only when nothing outside the range depends on the change | Measured |
| `Worksheet.Calculate` instead of `Application.Calculate` | Does not recalculate volatile cells or dependants on other sheets (run J: 0 of 500 volatile UDF cells) | Measured |
| A change handler after a switch to block writes | One block write fires one `Change` event whose `Target` holds every cell (run J: 1 event, 10 cells, against 10 events for 10 single writes). A handler that reads `Target.Value` as one value breaks: loop over `Target.Cells` | Measured |
| `ReDim Preserve` | Changes only the upper bound of the last dimension: changing the first dimension, or the lower bound, raised error 9 and left the array as it was (run K). Build rows as columns, or one array per column | Measured |
| Copying a loop bound to a local (`last = UBound(a)`) | `Do While i <= UBound(a)` sees the array grow inside the loop; the local copy and a `For` bound (read once) do not: 6 passes against 3 (run K). Hoist only when the body cannot change the bound | Measured |
| One `Dictionary` reused with `RemoveAll` instead of one per pass | It keeps its settings: after `CompareMode = 1` (text) and `RemoveAll`, `Exists("a")` found `"A"`; a new Dictionary did not (run K). Set `CompareMode` once, before the loop, to what every pass needs | Measured |
| `Input$(LOF(f), f)` in `Input` mode | Stops at a Ctrl-Z character; open the file `For Binary` and use `Get` | Correctness |
| Extra parentheses around an argument (`Foo (x)`, `Call Foo((x))`) | The callee gets a copy: its change to an array was kept with `Foo x` and lost with both parenthesised forms; a `Range` arrives as a `Variant()` of its values, so code that uses it as a `Range` fails (run L) | Measured |
| The `Mid$` statement | Never changes the length of the string: `Mid$(s, 4, 5) = "XYZ12345"` on `"abcdef"` gave `"abcXYZ"`, with no error (run L). Use it only for a piece of the same length | Measured |
| A binary search on a list sorted by Excel | `Range.Sort` ignores case and sorts accented letters with their base letter; a binary search with `<` and `=` under `Option Compare Binary` found 6 of 24 words, `StrComp(..., vbTextCompare)` all 24 (run L). Search with the comparison the list was sorted with | Measured |
| `Currency / Currency` | Returns a `Double`; `Currency * Currency` stays `Currency` (run L). Assign the quotient to a `Currency` variable or wrap it in `CCur` to keep 4 fixed decimals | Measured |
| Removing an array element by swapping it with the last | Changes the order of the rest; when the order matters, copy the kept items in one pass (1.1-1.7x the swap, run L) | Correctness |

## Discarded advice

From a review of VB6-era tips (Francesco Balena, *I trucchi di Visual Basic 6*,
chapters 1 to 4, 9 to 11 and 15). They are negligible in VBA, do not apply to VBA, are wrong,
or carry a risk larger than the gain.

| Advice | Reason |
| --- | --- |
| Typed literal constants (`1#`, `Const ONE As Double = 1`) | Not measured; expected within noise in p-code |
| Removing explicit initialisation of locals | Nanoseconds per call; conflicts with the house style's INITIALIZE section |
| Removing the `ExitProc` label and `Resume ExitProc` | The exit block is where Excel state is restored |
| Calling a function as a `Sub` to ignore its result | Saves one assignment |
| `#Const DebugMode`; "Allow Unrounded Floating Point Operations" | VBA has no compiled mode; the useful switches are `#If VBA7` / `#If Win64` |
| `Choose` to fill an array | Runs once; `Split` is clearer if compactness matters (zero-based) |
| Bitwise sign tests (`(x Xor y) >= 0`) | Nanoseconds; wrong on non-integers (see above) |
| Comparing UDTs through `CopyMemory` into strings; `HiWord`/`LoWord` through `CopyMemory` | Slower or no faster than plain code; a wrong byte count crashes Excel |
| `/` returns a `Single`, so write `1 / 3#` | Wrong in VBA: `/` returns a `Double` (run B) |
| `IsDate("2/29/" & y)` as the fastest leap test | The slowest of four (7.8x); relies on lenient date parsing |
| "The year 3600 will not be a leap year" | Not a Gregorian rule; `DateSerial(3600, 2, 29)` is correct |
| Repeated multiplication in a loop instead of `^` with a general exponent | `^` is 2.2x faster (run B); a square or cube written out (`x * x`) is the exception, 3.1-4.9x faster than `x ^ 2` (run L), but about 0.1 us per pass |
| Bit counting with `n And (n - 1)` | Overflows on every negative `Long` |
| `MSScriptControl` `Eval` | Not available in 64-bit Office |
| `SetTimer` with an `AddressOf` callback | An error in the callback, or editing code while it runs, crashes Excel; use `Application.OnTime` |
| `timeGetSystemTime` for millisecond benchmarks | Superseded by `QueryPerformanceCounter`, already the default of `M_PerfTimer` and the Performance Manager |
| One `RegExp` alternation to find several words "in one pass" | 24x slower than one `InStr` loop per word (run D) |
| Fixed-length string arrays "allocated 16x faster" | Measured 1.3-2.7x on a total of 15 ms for 100,000 strings: not worth the conversions on every use |
| Swapping strings by copying their descriptors with `CopyMemory` | Copies 4 bytes: on 64-bit Office a pointer is 8 bytes, so it corrupts memory. Swap indices instead (R11) |
| Replacing the last occurrence through three `StrReverse` calls | `InStrRev` plus `Mid$` is clearer and copies less |
| Counting with `Replace` "only slightly slower" than `InStr` | 2.3-2.5x slower (run D); still small |
| Copying `a(i)` to a variable in a nested loop "up to 80% faster" | 22% (run E); the real fix is to remove the nested loop (S3) |
| Assigning a function's result array last "10% faster" | No difference (run E) |
| Membership "without a loop" through `Join` and `InStr` | 1.2x slower than the plain loop it replaces (run E); a `Dictionary` built once is 4x faster |
| Loop order over 2-D arrays matters | Within 12% (run E) |
| Hash table written by hand instead of a ready structure | Fastest per lookup (run E), but a sorted array with binary search is within 6% and far simpler |
| `ObjPtr` as a `Collection` key; `PropertyBag` defaults | A `Dictionary` takes the object itself as a key; `PropertyBag` is VB6 only |
| `ZeroMemory` to clear part of an array, once | 15 ms per million `Double` with a loop; worth an API call only when repeated (see the `CopyMemory` section) |
| Swapping strings by exchanging their pointers with `CopyMemory` (even written 64-bit safe) | 300x slower than swapping two indices (run G) |
| "Passing 0 as the length crashes `CopyMemory`" | It returns normally (run G) |
| Polling a process with `Sleep 100` and `DoEvents` | 2x the wait of `WScript.Shell.Run` (run G) |
| Subclassing with an external DLL, `SHShutDownDialog`, 16/32-bit executable checks, Windows 9x and boot-mode calls | Crash risk in Office or no use in Excel work |
| `Friend` procedures "8-9x faster" than `Public` | 1.15x in VBA (run F); the gap came from cross-process COM in VB6 ActiveX components |
| `Input$` as "the fastest way" to read a text file | 2.1x slower than `Get` in binary, and slower than `Line Input` (run F) |
| `ObjPtr(a) = ObjPtr(b)` "40% faster" than `Is` | Nanoseconds, and wrong when the same object is seen through two interfaces |

From a second VB6 book on performance (no measurement needed):

| Advice | Reason |
| --- | --- |
| Native-code compilation and its options (Remove Array Bounds Checks, Remove Integer Overflow Checks, Assume No Aliasing) | They do not exist in VBA, which runs p-code: the skill never proposes them |
| Late binding "about 200x" slower than early binding | 19x measured, 1.4 us per call (R14, run F): worth fixing in a hot loop (`PERF026`), not the order of magnitude claimed |

Claims of the same book and of older VB tip collections, measured in run L:

| Claim | Measured |
| --- | --- |
| A call to an out-of-process component costs about 500x an in-process call | 120-150x per cell between two Excel instances; batching still pays: one block in the other instance was 210-290x faster than its per-cell loop (R33) |
| Hiding a list control while it is filled is "10 times or more" faster | 0.9-1.16x; `.List = array` is what helps, 29-128x (R36) |
| `x * x * x` is about 20x faster than `x ^ 3` | 3.1-4.8x, about 0.1 us per pass |
| `\` is about 4x faster than `/` on whole numbers | 1.4-3.4x against `Int(a / b)`, unstable between runs |
| `Currency` multiplication and division are about 5x slower than `Double` | 0.6-1.5x; `Currency` addition was faster than `Double` |
| `AddNew` with arrays of names and values is about 3x faster | 1.6-1.95x (R40) |

## Field evidence

| Date | Scope | Result |
| --- | --- | --- |
| 2026-11-29 | R1 in 18 public VBA repositories, text scan | 148 `ByVal` Variant parameters indexed as arrays; one real cost: a lookup function in one add-in receives a whole table `ByVal` and is called inside loops. Most hits are 2-3 element tuples or rows read once. A lookup helper of the same kind in another add-in is already `ByRef`. |
| 2026-11-29 | Chapter 2 patterns in the date code of a second add-in (about 14,000 lines) | Already uses the fastest correct form everywhere it was checked: `Select Case` plus the `Mod` leap rule for days in a month, date serials subtracted instead of `DateDiff` (one `DateDiff("m")` outside loops), `\` only on non-negative operands and `Int(x / 12#)` where operands can be negative, `CLng` only on whole values, no `Format$` on dates, no `DatePart`. It also avoids the day-0 `DateSerial` on purpose: `DateSerial(9999, 13, 0)` raises error 5. |
| 2026-11-29 | Chapter 3 patterns in the same add-in | No `IsNumeric` and no `Val`; `CDbl` on text only after checking that the token is digits only (`AscW` 48-57), so the locale trap cannot occur. `Mid$` character loops run on short tokens. The three `PERF003` findings build the Ribbon menu XML over a few dozen items once: dismissed by triage. |

## Changes to the skill and the checker

| Change | From | Where |
| --- | --- | --- |
| `PERF025`: `ByVal` Variant indexed as an array; HIGH when called in a loop and walked or indexed in 2-D, LOW otherwise | R1, field evidence | #11, done in v1.0.0 |
| Lower the severity of in-loop findings in small fixed loops, unless nested in a large loop | R12 | #11, done in v1.0.0 |
| `PERF003`: no finding for capacity growth such as `buf = buf & Space$(cap)` inside a doubling loop (runs about log2(n) times); hint to name `Join` and the `Mid$` buffer with the measured ratios | R2 | #49, done in v1.1.0 |
| `PERF011` to MEDIUM when the object is `VBScript.RegExp` (3.6 us per creation) | R4 | #49, done in v1.1.0 |
| `patterns.md`: `InStr`/`Like`/`Byte` arrays instead of `Mid$` character loops; index sort instead of string swaps; `CDbl`/`Val`/`IsNumeric` traps | R7, R11, traps | #51, done in v1.1.0 (B1, B11, B12) |
| `PERF019` to HIGH: `col(i)` in a counted loop measured 520x `For Each` at 20,000 items | S2 | #49, done in v1.1.0 |
| New rule: method or property access on a variable declared `As Object` inside a loop (MEDIUM), hint to declare the class or library type | R14 | #50, done in v1.1.0 (`PERF026`) |
| New rule: a call to a `Declare`d function inside a loop (LOW; MEDIUM for `Sleep` or `DoEvents` polling), hint to call once outside the loop | R15 | #50, done in v1.1.0 (`PERF027`) |
| New rule: `Declare` without `PtrSafe`, or a handle or pointer parameter typed `Long` under `#If VBA7` | traps | #50, done in v1.1.0 (`PERF032`) |
| `patterns.md`: `CopyMemory` for large repeated block moves in numeric arrays, with the 64-bit rules and the 100-element break-even | `CopyMemory` section | #51, done in v1.1.0 (B10) |
| `PERF017` hint: the cost of `As New` is correctness, not speed (no measurable cost per call) | traps | #49, done in v1.1.0 |
| Known limit to document: `PERF002` flags `.Value` on a variable of a user class, since the checker cannot see types | run F module | #49, done in v1.1.0 |
| `patterns.md`: circular references and `Class_Terminate`; UTF-8 files through `MultiByteToWideChar` (not `ADODB.Stream` for large reads); `Public` fields passed `ByRef` | traps, run H | #51, done in v1.1.0 (B6, B9) |
| `patterns.md` A4 and the `PERF005` hint: the array rebuild first for an isolated block of values, sort and delete one block otherwise; `Union` or `AutoFilter` only when the rows form a few blocks; state the measured 3.5x against the loop for 2,500 scattered rows | run I | #19, done in v1.0.0 |
| `patterns.md` A2: format the whole block or whole columns in one call; drop `Union` of many cells, measured 2.1x slower than per row at 1,000 areas | run I | #19, done in v1.0.0 |
| `PERF006` to LOW outside loops; hint: no speed cost measured, avoid the clipboard for its side effects (user's clipboard, `CutCopyMode`, failures when another program holds it); `Copy Destination:=` is fine | run I | #49, done in v1.1.0 |
| `PERF012`: no finding for a whole column passed to a worksheet function (`Match`, `CountIf`, `Sum`, ...); keep it for `.Value`/`.Value2` reads and loops over the column (43x, read and scan together) | run I | #49, done in v1.1.0 |
| `PERF002` hint: the measured cost, about 30 us per row read and written (27 us per write), ratio 42-46x at any size | R19 | #49, done in v1.1.0 |
| `patterns.md` A2: `.Value` rounds currency cells to 4 decimals; `.Value2` is exact | traps | #19, done in v1.0.0 |
| `patterns.md`: CSV import recipe (`Get`, `MultiByteToWideChar` with error check, `InStr` parser, one `Range.Value` write with typed values and column formats) and export recipe (`Join`, then encode once) | run H | #51, done in v1.1.0 (B9) |
| New LOW rule: `ReadText` of an `ADODB.Stream` opened with a UTF-8 charset, hint to read the bytes and call `MultiByteToWideChar` for files above a few MB | run H | #50, done in v1.1.0 (`PERF031`) |
| New rule: a nested `For` loop whose inner body compares elements of the outer array (`If a(i) = a(j)` / `= b(j)`): quadratic search, suggest a `Dictionary` or a sorted array | S1, S3 | #50, done in v1.1.0 (`PERF036`) |
| New rule: `Join(` inside a loop | traps, R2 | #50, done in v1.1.0 (`PERF028`) |
| New rule: `CopyMemory` / `RtlMoveMemory` with a literal length of 4 or a `VarPtr(...) + n` offset | traps | #50, done in v1.1.0 (`PERF033`) |
| `patterns.md` B: lookups in a fixed table (holiday calendar, curve pillars) through a sorted typed array and binary search; `Dictionary` for building sets and grouping; CountSort for dates | S1-S6, lookups | #51, done in v1.1.0 (B11) |
| `Application.Run` target must be a `Public Sub` | | #13 |
| `PERF009` to HIGH; no finding for `DoEvents` under a multi-line `If ... Mod` block or `If GetInputState() Then`; mention a clock-based variant in the hint | R3 | #49, done in v1.1.0 |
| `PERF007` to cover any `WorksheetFunction.*` in a loop (MEDIUM) | R5 | #49, done in v1.1.0 |
| New LOW rule: `DateDiff`, `DatePart`, `Format$` inside a loop, with the direct forms as the hint | R8 | #50, done in v1.1.0 (`PERF029`) |
| `PERF018` to cover `Choose` and `Switch` | R10, traps | #49, done in v1.1.0 |
| New rule: `End` in a procedure that turns Excel state off | traps | #50, done in v1.1.0 (`PERF034`) |
| New rule: module without `Option Explicit`; `PERF014` to cover untyped parameters and `Function` results, and to honour `DefXxx` | | #50, done in v1.1.0 (`PERF035`, `PERF014`) |
| `patterns.md` B6: the measured figures for R1, R6, R9, R13 | R1-R13 | #11 for R1; the rest #51, done in v1.1.0 |
| `patterns.md`: rounding and division traps, Excel-identical rounding through `CDec` | traps | #51, done in v1.1.0 (B12) |
| `SKILL.md` step 5: the `Optional` and `And`/`Or` traps | traps | #51, done in v1.1.0 |
| `SKILL.md` step 6 and `M_PerfTimer`: time blocks of at least about 10 ms, or subtract an empty-`Sub` baseline (24 us per `Application.Run`) | measurement notes | #51, done in v1.1.0 in `SKILL.md`; the `M_PerfTimer` header note waits for the next change to the module |
| `PERF007` hint: `Find` 50-100x `VLookup` and never in a loop; Dictionary only above about 250 lookups (build 1.4 us per row); on sorted keys `Match(k, keys, 1)` with a check of the key found, or a binary search | run J | #49, done in v1.1.0 |
| `PERF008` to HIGH: 30 us per call, as much as a cell write; hint: `[A1]` evaluates on the active sheet | run J | #49, done in v1.1.0 |
| `PERF010` hint: 11x per write against once on 2,000 formulas, 13.5x more with volatile cells; `Range.Calculate` leaves dependants stale, `Worksheet.Calculate` leaves other sheets stale | run J | #49, done in v1.1.0 |
| `PERF013` to HIGH: every change anywhere recalculates every cell of a volatile UDF, about 10 us each (5 ms per write for 500 cells) | run J | #49, done in v1.1.0 |
| `PERF021` hint: calculation manual first (3.9x alone), then `ScreenUpdating` and `EnableEvents` (1.2x each); all three 17.5x; one block write 350x | run J | #49, done in v1.1.0 |
| Known limit to document: `PERF021` flags a loop whose guards are set by the calling procedure (run J module, groups 5-7), since the checker reads one procedure at a time | run J module | #49, done in v1.1.0 |
| `patterns.md` A3 and A6: the run J figures for lookups, `Evaluate`, `Calculate` and volatile functions; the traps above | run J, traps | #51, done in v1.1.0 (A2, A3, A6) |
| `PERF004` to MEDIUM; no finding when `ReDim Preserve` grows a capacity variable by a factor or a fixed chunk under a capacity check (`If n = cap Then cap = cap * 2`, or `cap + 1000`), which the checker flags today (run K module); hint: size to an upper bound and trim once, never a `Collection` as a buffer (4-6.5x) | R31 | #49, done in v1.1.0 |
| `PERF020` to MEDIUM, HIGH if the cost with the editor closed proves close; no finding inside an `#If` block | R25 | #49, done in v1.1.0; HIGH on the run M figures: #52, done in v1.1.0 |
| New MEDIUM rule: `Application.StatusBar` set inside a loop without a `Mod` or clock throttle | R28 | #50, done in v1.1.0 (`PERF030`) |
| `PERF024`: HIGH when the condition reads the sheet (`UsedRange`, `.End(`, `Cells`, `Range`); MEDIUM for `.Count` on a variable `As Object`; no finding for `UBound`, `Len` or `Count` on a typed `Collection`. `PERF002` to cover `UsedRange` in a loop (not flagged in the run K module) | R27, R29 | #49, done in v1.1.0 |
| `PERF011`: HIGH for `CreateObject("Scripting.Dictionary")` (0.4 ms per creation), MEDIUM for `Scripting.FileSystemObject` (7-10 us); no finding for `New Collection` (0.25 us); hint: `RemoveAll` keeps `CompareMode` | R26, R30 | #49, done in v1.1.0 |
| `PERF018` hint: 3.2-3.7x `If`, about 0.1 us per call; both branches run | R32 | #49, done in v1.1.0 |
| `patterns.md` B2, B4 and B5: the run K figures and traps (`ReDim Preserve` bounds, hoisted bounds, reused Dictionary settings) | run K, traps | #51, done in v1.1.0 |
| `M_BookBench10` G5: time `Debug.Print` with the VBA editor closed; G10: time `New Scripting.Dictionary` with a reference, and creation apart from release | run K | #52, done (run M) |
| `M_BookBench8` G10: time the `Range("A:A").Value2` read apart from the scan, so the whole-column cost of the read alone is known | run I review | #52, done (run M) |
| `M_BookBench` to `M_BookBench7` and `M_BookBench5_Early`: compare every run with the first variant and keep the first difference, as `M_BookBench8` does | result checks | #52, done; compiled in Excel, not run again |
| `M_BookBench`: the clock-based `DoEvents` variant uses `Timer` without midnight handling; use `QueryPerformanceCounter` before recommending it | traps | #52, done (run M): `QueryPerformanceCounter` read on every pass costs 0.7 us, so read any clock every N passes |
| `PERF011` hint and `patterns.md` B5: `CreateObject("Scripting.Dictionary")` 0.28-0.42 ms per pass; `New Scripting.Dictionary` with a reference 5 us | R26, run M | #52, done in v1.1.0 |
| `PERF009` hint and `patterns.md` B4: `DoEvents` 46 us-0.3 ms per call; a clock read every N passes (`QueryPerformanceCounter` 0.7 us per read) | R3, run M | #52, done in v1.1.0 |
| `patterns.md`: Excel driven from another process, one block per call (a cell costs 8-20 ms, 120-150x in-process) | R33 | #54, done in v1.1.0 (`patterns.md` A2) |
| `patterns.md`: ADO recipe: `GetRows` (2.3-4.8x a `MoveNext` loop with `Fields("Name")`), `Field` objects set before a row loop, `AddNew` with arrays (1.6-1.95x), one prepared `Command` with a parameter (1.8-1.9x; 3.0-3.5x the value joined into the SQL) | R35, R39, R40 | #54, done in v1.1.0 (`patterns.md` B13) |
| A rule for `Fields(...)` inside a `Do Until rs.EOF` loop: at most LOW, the gain is 1.15-4.8x at 3-10 us per row | R39 | #54, dropped: 1.15-4.8x at 3-10 us per row is below a rule's bar; `GetRows` is in `patterns.md` B13 |
| A rule for `AddItem` inside a loop (MEDIUM), hint `.List = array` (29-128x); hiding the control does not help | R36 | #54, done in v1.1.0 (`PERF041`) |
| A rule for an argument in extra parentheses (`Foo (x)`, `Call Foo((x))`): HIGH for an array or a `Range` (3,300-30,000x), MEDIUM for a `String` (74-95x); hint: the callee's changes are lost and a `Range` becomes values | R34, traps | #54, done in v1.1.0 (`PERF037`) |
| A rule for `And` or `Or` in an `If` inside a loop when an operand reads the sheet or calls a procedure: nested `If`, cheap test first (770-1,750x with a cell read, 7.5-9.5x with a function) | R37 | #54, done in v1.1.0 (`PERF042`) |
| A rule for head-chopping (`s = Mid$(s, k)` or `s = Right$(s, ...)` of a string to itself inside a loop): quadratic, 18-31x at 10,000 tokens, 58-69x at 30,000 | S11 | #54, done in v1.1.0 (`PERF040`) |
| A rule for `Get` or `Put` of one element inside a loop: 213-232x a chunked read, 1,300x one statement for the array | R41 | #54, done in v1.1.0 (`PERF038`) |
| A rule for `Remove` by index on a `Collection` inside a counted loop: 820-1,150x copying the kept items | S9 | #54, done in v1.1.0 (`PERF039`) |
| `patterns.md`: remove array elements in one copy pass or by swap, never by shifting the tail (335-376x at 100,000); the `Mid$` statement for a same-length replacement (21,000-34,000x at 1,000,000 characters), with its truncation trap; the binary-search trap on text sorted by Excel | S10, S12, traps | #54, done in v1.1.0 (`patterns.md` B1, B2, B11) |
| `PERF014` hint: a `Variant` loop counter costs 3.1-4.0x when the body uses it | run L | #54, done in v1.1.0 |
| Arithmetic rows in `patterns.md` B5 (`x ^ 2`, `\`, `Currency`, `Single`): no ratio above 5x and none above 0.2 us per operation | run L | #54, dropped: no ratio above 5x, about 0.2 us per operation; not added |
| A reference chain or `With` on `Worksheets(...)`: no new rule; the cell read inside it is already `PERF002` and the larger cost (R19) | R38 | no change |

## History

- 2026-11-29: first version, from the review of chapter 1 of the VB6 tips
  book, run A and the `ByVal` scan of 18 public repositories.
- 2026-11-29: chapter 2 (numbers and dates), run B, the Performance Manager
  cross-check (run C), and the chapter 2 review of an add-in's date code.
- 2026-11-29: chapter 3 (strings), run D, and the chapter 3 review of the
  same add-in.
- 2026-11-29: chapter 4 (arrays and collections), run E.
- 2026-11-29: chapters 9-11 (files, classes, binding), run F, including the
  early-bound `Dictionary` measurement.
- 2026-11-29: chapter 15 (Windows API) rewritten for 64-bit Office, run G.
- 2026-11-29: CSV import and export, from a review of three VBA CSV
  libraries, run H.
- 2026-11-29: working with the sheet (`PERF001`, `PERF002`, `PERF005`,
  `PERF006`, `PERF012`), run I.
- 2026-11-29: run I applied to `patterns.md` A4 and A2, the `PERF005` hint
  and the currency trap (#19); a private add-in's name removed from the
  field evidence.
- 2026-12-01: formulas, lookups and recalculation (`PERF007`, `PERF008`,
  `PERF010`, `PERF013`, `PERF021`), run J.
- 2026-12-01: growing arrays, output and conditions in hot loops, objects
  created in a loop (`PERF004`, `PERF011`, `PERF018`, `PERF020`,
  `PERF024`), run K on two machines.
- 2026-12-07: claims from a second VB6 book added to the discarded advice,
  and the `Collection` traps from a review of older VB tip collections
  added to S1, S4 and S8 (#51).
- 2026-12-08: follow-ups of runs A, I and K, run M (#52): `Debug.Print`
  with the editor closed, `PERF020` to HIGH; Dictionary creation and
  release timed apart; the whole-column read alone; the cost of a clock
  read; 2-D arrays. Modules A-H compare every run.
- 2026-12-08: claims of a second VB6 book and of older VB tip collections,
  run L (#53): cross-process calls, ADO, UserForm lists, arithmetic,
  reference chains, nested `If`, string compares, parentheses around
  arguments, shrinking strings, removing items, file reads, `Variant`
  counters; R33-R41, S9-S12, five traps and the candidates for #54.
- 2026-12-09: #54 applies run L: `PERF037`-`PERF042`, the `PERF014` hint
  and the `patterns.md` recipes; the `rs.Fields` rule and the arithmetic
  rows are dropped.

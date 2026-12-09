# VBA performance patterns

Fix recipes for each checker rule, with the traps that turn a speed-up into
a behavior change. Part A covers the `workbook` rules (calls into the Excel
object model, Excel only), part B the `vba` rules (costs inside VBA itself,
any VBA host). Within each part, sections follow the order of impact.

Contents

Part A - Workbook interaction (`workbook`)
- A1. Application-state guard (PERF021, PERF022, PERF034)
- A2. Read and write blocks as arrays (PERF002)
- A3. Lookups through a Dictionary (PERF007)
- A4. Deleting rows (PERF005)
- A5. Select / Activate / clipboard (PERF001, PERF006)
- A6. Whole columns, Evaluate, Calculate (PERF008, PERF010, PERF012)
- A7. UDFs (PERF013)
- A8. Status bar (PERF030)

Part B - Pure VBA (`vba`)
- B1. Building and scanning strings (PERF003, PERF028, PERF040)
- B2. Growing and shrinking arrays (PERF004)
- B3. Nested loops (PERF023, PERF036)
- B4. DoEvents and loop conditions (PERF009, PERF024, PERF042)
- B5. Collections, lists and small costs (PERF011, PERF014-020, PERF035,
  PERF039, PERF041)
- B6. Results recomputed, costly helpers, copied arguments (PERF025,
  PERF037)
- B7. Late binding and API calls in loops (PERF026, PERF027)
- B8. Dates and format strings (PERF029)
- B9. Files: UTF-8, CSV and binary reads (PERF031, PERF038)
- B10. 64-bit declarations and memory copies (PERF032, PERF033)
- B11. Searching and sorting (see also B3)
- B12. Numbers: conversion, rounding, division
- B13. Databases through ADO

# Part A - Workbook interaction

## A1. Application-state guard

Turn off what Excel does on every write, and restore it on every exit path,
including errors. Save the previous values: the caller may already have
turned them off.

```vba
Public Sub Report_Build()
    Dim OldScreen      As Boolean
    Dim OldEvents      As Boolean
    Dim OldCalc        As XlCalculation

    OldScreen = Application.ScreenUpdating
    OldEvents = Application.EnableEvents
    OldCalc = Application.Calculation
    On Error GoTo ErrorHandler

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    '... work ...

CleanExit:
    Application.Calculation = OldCalc
    Application.EnableEvents = OldEvents
    Application.ScreenUpdating = OldScreen
    Exit Sub

ErrorHandler:
    Dim ErrNumber       As Long        'Captured before cleanup resets Err
    Dim ErrDescription  As String      'Captured before cleanup resets Err
    ErrNumber = Err.Number
    ErrDescription = Err.Description
    Application.Calculation = OldCalc
    Application.EnableEvents = OldEvents
    Application.ScreenUpdating = OldScreen
    Err.Raise ErrNumber, "Report_Build", ErrDescription
End Sub
```

Calculation is the guard that matters. Measured on 1,000 writes feeding
formulas, with a change handler that only counts (run J): calculation manual
alone 3.9x, `ScreenUpdating` or `EnableEvents` off alone 1.2x each, all three
17.5x, and one block write instead of the loop 350x.

Traps
- Setting `Calculation` fails when no workbook is open; set it after the
  workbook exists.
- With calculation manual, cells the macro reads after writing formulas are
  stale: call `Calculate` (once) or `Range.Calculate` before reading them.
- `EnableEvents = False` also silences the user's own event handlers the
  macro may rely on. Check before disabling.
- A UDF must never change these settings (Excel ignores or errors).
- The checker reads one procedure at a time: `PERF021` flags a loop whose
  guards the calling procedure set. Check the callers before reporting it.
- `End` stops all code at once: no error handler and no cleanup label runs,
  so the settings stay off, and module variables are cleared (`PERF034`).
  Leave through the cleanup label instead (`GoTo CleanExit`, or raise an
  error the handler restores from). The checker sees `End` only in the
  procedure that turns the settings off, not in a procedure it calls.

## A2. Read and write blocks as arrays

```vba
'Slow: two COM calls per row
For RowIndex = 2 To LastRow
    Ws.Cells(RowIndex, 3).Value = Ws.Cells(RowIndex, 1).Value * 2
Next RowIndex

'Fast: one read, one write
Dim Data As Variant
Data = Ws.Range(Ws.Cells(2, 1), Ws.Cells(LastRow, 3)).Value2
For RowIndex = 1 To UBound(Data, 1)
    Data(RowIndex, 3) = Data(RowIndex, 1) * 2
Next RowIndex
Ws.Range(Ws.Cells(2, 1), Ws.Cells(LastRow, 3)).Value2 = Data
```

Measured (run I): about 30 us per row read and written cell by cell, 27 us
of it the write; one read and one write of the block is 42-46x faster at
1,000, 10,000 and 100,000 rows.

Driving Excel from another process (a second instance created with
`CreateObject("Excel.Application")`, or Excel automated from Word, Access or
a script) makes every call cross processes: writing and reading back 1,000
cells one at a time took 7.9-20 s, 120-150x the same loop inside Excel, while
one block write and one block read there took 37-78 ms (run L). From outside
Excel, one block per call is the only usable form; better still, run the code
inside the workbook. The checker reports the same `PERF002` and cannot tell
which process a `Range` belongs to.

Traps
- `Range.Value` returns a **1-based 2-D** array `(row, column)`, even for one
  column. A **single cell** returns a scalar, not an array: guard with
  `If Rng.CountLarge = 1 Then`.
- `.Value2` returns dates as Double and currency as Double; `.Value`
  returns `Date` / `Currency`. Use the one the original code observed, or
  convert explicitly. Writing a Double back to a date-formatted cell keeps
  the format, so writing is usually safe either way.
- `.Value` returns a currency-formatted cell as `Currency`, rounded to 4
  decimals (1.23456 came back as 1.2346); `.Value2` is exact. Do not swap
  `.Value` for `.Value2` (or back) on such cells without checking that the
  rounding is acceptable.
- Writing the array back writes **every** cell of the block: formulas in it
  become values. Write back only the columns you changed, or read
  `.Formula` for columns that hold formulas.
- `.Text` (the displayed string) has no array form; if the original read
  `.Text`, reproduce the formatting with `Format$` or keep the per-cell
  read and say why.
- Error cells come back as `Variant/Error` (`IsError(Data(r, c))`): the
  original per-cell code may have raised a type mismatch there; keep the
  same outcome.
- Multi-area ranges (`Union`) return only the first area.
- A block write fires one `Change` event whose `Target` holds every cell
  written (run J: 1 event with 10 cells, against 10 events for 10 single
  writes). A handler that reads `Target.Value` as one value breaks: check
  the workbook's `Worksheet_Change` handlers and loop over `Target.Cells`.
- The checker cannot see types: a `.Value` read on a variable of a user
  class is flagged as `PERF002` like a cell. Dismiss it after reading the
  declaration.
- Formatting (`.Font`, `.Interior`, `.NumberFormat`) has no array form:
  format the whole block or whole columns in one call, or use conditional
  formatting / a style for data-dependent formats. Measured in Excel 365,
  64-bit, median of 5 runs: 2,000 x 6 cells, per row 0.43 s, one call on the
  whole block 3.7 ms; every other row of 2,000, per row 0.19 s, one `Union`
  formatted once 0.39 s (2.1x slower than per row). The checker
  still flags the rewritten line as PERF002 when a call stays inside a loop
  over runs of cells: report it as reduced, not removed.

## A3. Lookups through a Dictionary

```vba
'Slow: rows x table
For RowIndex = 1 To UBound(Data, 1)
    Data(RowIndex, 2) = Application.VLookup(Data(RowIndex, 1), Table, 2, False)
Next RowIndex

'Fast: build an index once
Dim Index As Object, Key As Variant, TableData As Variant, T As Long
Set Index = CreateObject("Scripting.Dictionary")
Index.CompareMode = vbTextCompare             'VLookup is case-insensitive
TableData = Table.Value2
For T = 1 To UBound(TableData, 1)
    Key = TableData(T, 1)
    If Not Index.Exists(Key) Then Index.Add Key, TableData(T, 2)  'first match wins, like VLookup
Next T
For RowIndex = 1 To UBound(Data, 1)
    If Index.Exists(Data(RowIndex, 1)) Then
        Data(RowIndex, 2) = Index(Data(RowIndex, 1))
    Else
        Data(RowIndex, 2) = CVErr(xlErrNA)   'what Application.VLookup returned
    End If
Next RowIndex
```

When it pays off (run J, half the keys missing): an exact `VLookup` or
`Match` costs about 5.5 ns per table row per lookup (12 us at 1,000 rows,
0.55 ms at 100,000), and `.Find` 50-100x that: never `Find` in a loop.
Building the Dictionary costs about 1.4 us per table row, so it pays off
above about 250 lookups. On sorted keys, `Match(k, keys, 1)` followed by a
check that the key found equals the one sought costs 15 us at any size, the
fastest form for few lookups in a large table; one read and a binary search
in VBA was the fastest everywhere else.

`PERF007` also reports any other `WorksheetFunction` call in a loop at
MEDIUM: `Min`, `Round` and the like cost about 2.2 us each, 25-32x the VBA
equivalent (runs A-C). Compute in VBA; for Excel-identical rounding, mind
the half-to-even trap.

Traps
- Keep first-match semantics (`If Not .Exists`), case sensitivity
  (`CompareMode` before the first `Add`), and the not-found result
  (`Application.VLookup` returns an error value; `WorksheetFunction.VLookup`
  raises error 1004).
- Keys of different types differ: `1` (Double) and `"1"` (String) are
  different keys; cell numbers come back as Double. Normalize with `CStr`
  or `CDbl` on both sides if the original lookup matched across types.
- `Scripting.Dictionary` is Windows-only. On Mac, use a sorted array plus
  binary search or a Collection with keys.
- Approximate lookups (`VLookup(..., True)`, `Match(..., 1)`) assume keys
  sorted ascending: on keys 10 down to 1, `VLookup(3, ..., True)` returned
  `#N/A` where the exact form found the row (run J). Use them only on
  ascending keys. When one replaces an exact lookup, check that the key
  found equals the one sought; in VBA, the exact binary search of B11 does
  the same. When the original lookup is genuinely approximate (a threshold
  table: keys 0 and 10, a lookup of 5 takes the row of 0), keep that: no
  equality check, and a binary search that returns the last key not above
  the one sought.
- `.Find` cost 0.57 s for 1,000 lookups in 1,000 rows, 595x one read and a
  binary search, and 3,760x for 100 lookups in 100,000 rows (run J).

## A4. Deleting rows

Deleting inside a loop shifts the sheet each time (and the loop must run
bottom-up to stay correct). Measured on 2,500 scattered rows of 5,000
(Excel 365, 64-bit, median of 5 runs): `Rows(r).Delete` in a loop 2.1 s; one `Union` and one `Delete`
7.6 s (3.5x slower than the loop); `AutoFilter` and delete the visible rows
2.2 s (about equal); rebuilding the kept rows in an array 14 ms (152x
faster). Choose in this order:

- for an isolated block of values (no formulas, no row formatting to keep
  with the data, no other columns on the same rows): rebuild the kept rows
  in an array, clear the block and write it back. The rebuild rewrites
  values in place: formulas become constants, row formatting stays where it
  was, columns outside the block keep their rows. Say so in the report;
- otherwise sort so the rows to delete form one contiguous block and
  delete it in one call. Sorting changes the order of the kept rows: add an
  index column first and sort back on it when the order matters;
- `Union` or `AutoFilter` only when the rows already form a few blocks. A
  `Union` of thousands of scattered rows measured slower than the loop.

## A5. Select / Activate / clipboard

```vba
'Slow: recorder style
Sheets("Data").Select
Range("A1:D100").Select
Selection.Copy
Sheets("Out").Select
Range("A1").PasteSpecial xlPasteValues

'Fast: references, no clipboard
With ThisWorkbook.Worksheets("Data").Range("A1:D100")
    ThisWorkbook.Worksheets("Out").Range("A1").Resize(.Rows.Count, .Columns.Count).Value2 = .Value2
End With
```

Measured on 10,000 x 5 values: the clipboard itself is not slower than
`.Value2 =` (within 1.0 to 1.55x either way); avoid it for its side effects
(the user's clipboard is replaced, copy mode stays on) and avoid `Select`
with `ScreenUpdating` on. `PERF006` is LOW outside loops for that reason.

`Src.Copy Destination:=Dest` copies formats and formulas without the
clipboard. Keep `Activate`/`Select` when the macro's purpose is to leave the
user on a given sheet or cell (once, at the end), or to restore the user's
selection.

## A6. Whole columns, Evaluate, Calculate

- Bound ranges to the data: `Ws.Cells(Ws.Rows.Count, 1).End(xlUp).Row`,
  `CurrentRegion`, `ListObject.DataBodyRange`. `Range("A:A").Value` reads
  1,048,576 cells: reading it and scanning to `UBound` cost 43x the used
  block (run I). A whole column passed to a worksheet function (`Match`,
  `CountIf`) cost the same as the used block, since Excel stops at the used
  range: `PERF012` does not flag it.
- `Evaluate` and `[A1]` parse a formula each call: about 30 us, as much as
  a cell write, 260-290x the same calculation in VBA (run J). Read the
  inputs once; one `Evaluate` over a whole block (an array formula) can
  replace a loop, one per row cannot. `[A1]` and `Application.Evaluate`
  read the active sheet: use `Ws.Evaluate` or a `Range`.
- `Calculate` once after the loop: `Application.Calculate` per write cost
  11x that on 2,000 formulas, and 13.5x more with 500 volatile UDF cells in
  the workbook (run J); one block write and one `Calculate` cost 137x less.

Traps
- `[A1]` and `Application.Evaluate` read the **active** sheet: with another
  sheet active, `[A1]` returned 3 where `Ws.Evaluate("A1")` returned 1
  (run J). Code that relied on an `Activate` changes result when the
  `Activate` goes.
- `Range.Calculate` on the cells just written was 4x faster than
  `Application.Calculate`, and wrong: a `SUM` over the column kept its old
  value (run J). Use it only when nothing outside the range depends on the
  change.
- `Worksheet.Calculate` recalculated 0 of 500 volatile UDF cells on another
  sheet (run J), and on a workbook with no volatile cells it cost the same
  as `Application.Calculate`: it is no speed fix, and it leaves other
  sheets stale.

## A7. UDFs

- `Application.Volatile` recalculates every cell of the function on every
  change anywhere in the workbook: about 10 us per cell, 5 ms per write
  with 500 cells, 103x the same UDF not volatile (run J). Make every input an argument instead, so Excel's
  dependency tree tracks it. Removing Volatile changes **when** the function
  recalculates: if it reads something not passed as an argument (another
  sheet by name, `Now`, a file), it will show stale values. Propose, don't
  impose.
- A UDF that takes a `Range` and loops `Cells` should read `Rng.Value2` once.
- Return an array (dynamic-array spill, or array-entered) instead of
  calling the UDF once per cell when the inputs are shared.
- Cache expensive, input-independent setup in module-level `Static`/state
  (calendars, lookup tables), with a clear invalidation rule.
- Excel may call a UDF with uncalculated arguments (`IsEmpty` while the
  dependency is pending) and calls it again later: keep it cheap to fail
  fast.

## A8. Status bar

`Application.StatusBar` costs 62-72 us per update, even with `ScreenUpdating`
off: on every pass of a 5,000-pass loop it made the loop 980-1,500x slower
(run K). Throttle it like `DoEvents`:

```vba
If RowIndex Mod 1000 = 0 Then Application.StatusBar = "Row " & RowIndex
```

or every 0.2 s by a clock. `PERF030` does not flag an update under a `Mod`
or clock test.

Traps
- Reset it at the end and on the error path: `Application.StatusBar = False`
  gives the bar back to Excel; a left-over message stays until Excel closes.
- `Timer` resets to 0 at midnight: a clock throttle must handle the wrap.

# Part B - Pure VBA

## B1. Building and scanning strings

```vba
'Slow: copies the whole string every pass
For Item = 1 To Count
    Csv = Csv & Values(Item) & ","
Next Item

'Fast: collect parts, join once
Dim Parts() As String
ReDim Parts(1 To Count)
For Item = 1 To Count
    Parts(Item) = Values(Item)
Next Item
Csv = VBA.Join(Parts, ",") & ","
```

For character-by-character building (escaping, parsing), pre-size a buffer
with `Space$(n)` and fill it with the `Mid$` statement, then `Left$` to the
used length. Matters from a few thousand concatenations upward; below that,
leave it. Measured (run D): `S = S & X` cost 11x a buffer at 10,000
appends and 35x at 30,000; `Join` was 1.8x the buffer and the simplest fix.
On a 10,000-line CSV export, `Join` was 5.3x faster than `S = S & X`
(run H). Growing the buffer itself, `Buf = Buf & Space$(Len(Buf))` or
`Buf = Buf & Space$(Cap)` where the loop doubles `Cap`, runs about log2(n)
times and is not flagged.

`S = S + X` builds a string the same way when `S` is a `String`, or an
untyped or `Variant` variable given text: `PERF003` reports it too. Use `&`
for text: `+` adds when both operands look numeric (`"1" + "2"` is 3).

`Join` is the fix for a string built in a loop, not something to call on
every pass. `PERF028` reports `Join` of the array the loop is filling
(quadratic, like `S = S & X`) and `Join` inside `InStr` used as a membership
test: that rebuilds the whole string for each check, 1.2x slower than a plain
scan, while a `Dictionary` built once is 4x faster than the scan (run E).
Joining a small array rebuilt on each pass, such as the fields of one CSV
line, is cheap and not flagged.

Scanning text: `Mid$` one character at a time costs 62 ns per character,
16x `InStr` to find a character and 5x a `Byte` array to process each one
(run D). To find, jump with `InStr` / `InStrRev`, or test a fixed shape with
`Like` (`"###-####"`). To process every character, copy the string into a
`Byte` array (two bytes per character, low byte first) and step through it:

```vba
Dim Bytes() As Byte
Dim Pos     As Long
Dim Digits  As Long
Bytes = Text
For Pos = 0 To UBound(Bytes) Step 2
    If Bytes(Pos + 1) = 0 And Bytes(Pos) >= 48 And Bytes(Pos) <= 57 Then Digits = Digits + 1
Next Pos
```

Splitting by head-chopping, `Rest = Mid$(Rest, Pos + 1)` after each token,
copies the rest of the string on every pass, so it grows with the square
(`PERF040`): 10,000 tokens of 9 digits took 34-100 ms, 18-31x an `InStr` from
a moving start, and 30,000 tokens 58-69x (run L). Keep the string whole and
move a start position:

```vba
Start = 1
Do While Start <= Len(Text)
    Pos = InStr(Start, Text, ",")
    If Pos = 0 Then Pos = Len(Text) + 1
    Total = Total + CLng(Mid$(Text, Start, Pos - Start))
    Start = Pos + 1
Loop
```

`Split` is 1.4-2.2x this loop and simpler when the pieces fit in memory.
`PERF040` reports `S = Mid$(S, ...)`, and `S = Right$(S, ...)` or
`S = Left$(S, ...)` with `Len(S)`, inside a loop; a string assigned afresh
earlier in the same pass is not flagged.

Replacing a piece of a long string by rebuilding it,
`S = Left$(S, Pos - 1) & Piece & Mid$(S, Pos + N)`, copies the whole string:
1,000 replacements in 1,000,000 characters took 1.3-2.8 s. The `Mid$`
statement, `Mid$(S, Pos, N) = Piece`, writes in place: 0.03-0.13 ms at any
length, 21,000-34,000x at 1,000,000 characters, 460-700x at 100,000 and
6-7.5x at 1,000 (run L). No rule: the checker cannot tell that the piece
has the same length.

`VBScript.RegExp` costs 3.6 us to create and 0.8 us per `Test`: created per
call it is 61x `Like`, created once 13x, and twelve `InStr` loops beat one
alternation `Execute` 24x (run D). Use it only for a pattern `Like` and
`InStr` cannot express, created once outside the loop. A CSV parser that
jumps with `InStr` is 5.2x one that reads `Mid$` character by character
(run H, B9). To sort long strings, sort an index instead: swapping two
1,500-character strings costs 190 ns, 12x two `Long` indices (run D, B11).

Traps
- `Like` under `Option Compare Binary` (the default) is case-sensitive, and
  `[A-Za-z]` does not match accented letters.
- `Left$` and the other `$` functions raise error 94 on `Null`, where `Left`
  returns `Null`. Cells give `Empty`; database fields can give `Null`.
- A `RegExp` pattern built with `Join(Words, "|")` breaks when a word holds
  `.`, `(`, `+`, `$` or `\`: escape each word first.
- The `Mid$` statement never changes the length of the string:
  `Mid$(S, 4, 5) = "XYZ12345"` on `"abcdef"` gave `"abcXYZ"`, with no error
  (run L). Use it only when the piece is exactly as long as what it replaces.
- The `InStr` loop above stops at a trailing comma, where `Split` returns one
  more, empty, item: keep the count of items the original produced.
- Converting text to numbers: B12.

## B2. Growing and shrinking arrays

`ReDim Preserve` copies the array. Size it once to an upper bound (the rows
of the source block), and trim once at the end. When there is none, double
the capacity when full:

```vba
If Used > UBound(Buffer) Then ReDim Preserve Buffer(1 To 2 * UBound(Buffer))

'or with a capacity variable, grown by a factor or a fixed chunk
If Used > Capacity Then Capacity = Capacity * 2: ReDim Preserve Buffer(1 To Capacity)
```

`PERF004` does not flag either form: the `ReDim` runs under the capacity
check, and the capacity grows by a factor or a chunk larger than one.

Measured on a 1-D array, 64-bit Excel (run K): `ReDim Preserve` per item
costs 80-420 ns per input item, 2.4-6.7x sizing once, so `PERF004` is
MEDIUM. Doubling or chunks of 1,000 come within 1.5x of sizing once.
Filling a `Collection` and copying it into an array is no fix: 4-6.5x.

Traps
- `ReDim Preserve` changes only the upper bound of the **last** dimension:
  changing the first dimension, or a lower bound, raised error 9 and left
  the array as it was (run K). Build rows as columns, or one 1-D array per
  column.
- Trim once at the end, and keep the empty case: `ReDim Preserve
  Buffer(1 To 0)` raises error 9 (VBA reference, not measured), so return
  an empty result another way when nothing was kept.

Removing elements by shifting the tail down one place, then `ReDim
Preserve`, is quadratic: removing 1% of 100,000 `Long` values took
0.68-1.7 s, 335-376x swapping each removed element with the last and
trimming once at the end; 29-34x at 10,000 values and 3.2-3.4x at 1,000
(run L). The swap changes the order of the rest; to keep it, copy the kept
items forward in one pass (1.1-1.7x the swap):

```vba
Kept = LBound(A) - 1
For Item = LBound(A) To UBound(A)
    If Keep(A(Item)) Then Kept = Kept + 1: A(Kept) = A(Item)
Next Item
'Kept < LBound(A): nothing was kept, see the trap above
If Kept >= LBound(A) Then ReDim Preserve A(LBound(A) To Kept)
```

No rule reports the shift; a `ReDim Preserve` per removal inside the loop is
`PERF004`.

## B3. Nested loops

Three or more nested loops are a complexity question before a speed one:
an inner loop that searches another list for a match makes the whole loop
rows x list. Build the index once (a `Scripting.Dictionary` from key to
position, as in A3, which works the same on plain VBA arrays), or sort both
lists and walk them together in one pass. Small fixed inner loops (the 3
coordinates of a point, the 12 months of a year) are fine.

`PERF036` reports the inner `For` that compares its element with a value of
the outer pass: `If A(i) = A(j)` (every pair, S3), or `If A(j) = Key` with
`Key = A(i)` (a linear search per item, S1). A linear search in 100,000
values costs 650 us, 1,100x a binary search; comparing every pair of 5,000
items takes 0.12 s, 19x one `Dictionary` pass, and 50,000 items about 12 s.
Copying `A(i)` to a variable first saves only 22% (run E).

```vba
Set Seen = CreateObject("Scripting.Dictionary")
For i = LBound(A) To UBound(A)
    If Seen.Exists(A(i)) Then
        Dup = i: Exit For
    End If
    Seen.Add A(i), i
Next i
```

Traps
- A `Dictionary` compares keys by type and, by default, case-sensitively:
  `1` and `"1"` are two keys, `"a"` and `"A"` too. Set `CompareMode` before
  the first `Add` when the old `=` compared text with `Option Compare Text`.
- A sorted array with binary search keeps the order and costs no object,
  but sorting changes positions: keep the original index alongside.
- Not flagged: an inner loop with literal bounds (constant work), a 2-D walk
  `M(i, j)`, and a sort's `A(j) > A(j + 1)`, which is not a search.

## B4. DoEvents and loop conditions

- `DoEvents` keeps Excel responsive but costs 46 us to 0.3 ms per call
  depending on the machine, 1,700-11,900x the loop without it (runs A and
  M): throttle with `If Counter Mod 1000 = 0 Then DoEvents`, or every 0.1 s
  by a clock read every N passes, not on every pass (`Timer` resets to 0 at
  midnight: handle the wrap; `QueryPerformanceCounter` has no wrap but
  costs about 0.7 us per read through `Declare`, run M). The checker does not
  flag a `DoEvents` under a `Mod`, `GetInputState` or clock test, on one line
  or as an `If` block. A status-bar update
  (`Application.StatusBar`) per row is the same problem: throttle it too.
- A `Do While` / `While` condition runs every pass; `For` bounds are read
  once. What it costs depends on what it reads (run K): `UsedRange.Rows.Count`
  about 0.2 ms per pass and `End(xlUp)` about 7 us (`PERF024` HIGH), `Count`
  on a variable `As Object` about 0.5 us (MEDIUM), `UBound`, `Len` and
  `Count` on a `Collection` a few nanoseconds (not flagged). Read a sheet
  bound once before the loop, unless the loop changes it.
- Trap: hoisting changes the result when the body changes the bound.
  `Do While i <= UBound(a)` sees the array grow inside the loop; a local
  copy and a `For` bound (read once) do not: 6 passes against 3 (run K).
- `And` and `Or` evaluate both operands: `If Found And Cells(R, 1).Value2 >
  0 Then` reads the cell even when `Found` is `False`. With the first test
  `False`, the nested form `If Found Then If Cells(R, 1).Value2 > 0 Then` was
  770-1,750x faster when the other operand read a cell, 7.5-9.5x when it
  called a procedure and 2.5-3.8x for a plain comparison; with it `True`,
  both forms cost about the same (run L). Put the cheap test, or the one most
  often `False`, outside; for `Or`, use `ElseIf` with the same body.
  `PERF042` reports an `If` or `ElseIf` in a loop whose `And` / `Or` operand
  calls the object model or a procedure of the same file; built-in functions
  do not count. Trap: nesting skips the second operand, so a side effect or
  an error it raised no longer happens.

## B5. Collections, lists and small costs

- `Col(i)` / `Col.Item(i)` on a `Collection` walks from the head: 27 us per
  read at 20,000 items, 520x `For Each` (run E). Use `For Each`, or copy to
  an array once. Keyed access `Col(Key)` is fine.
- `Dim X As Long` not `Integer`; declare every variable's type (`Dim A As
  Long, B As Long`, not `Dim A, B As Long`), every parameter's and every
  `Function` result's (`PERF014`). A `DefLng A-Z` line types the names it
  covers, so they are not flagged; `DefVar` keeps them Variant. A `Variant`
  loop counter was 3.1-4.0x a `Long` when the body uses it, and 1.2-1.4x
  when it does not (run L).
- `Option Explicit` at the top of every module (`PERF035`): without it a
  mistyped name is a new, empty Variant, a silent bug as well as a slow one.
  Adding it can stop compilation on names never declared: declare them, it
  is the point.
- In hot loops, use `$` string functions (`VBA.Mid$`, `VBA.Trim$`).
- Objects created in a loop (`PERF011`): `CreateObject("Scripting.Dictionary")`
  costs 0.28-0.42 ms per pass, 130-410x one Dictionary emptied with
  `RemoveAll` (runs K and M, HIGH); `New Scripting.Dictionary` with a
  reference about 5 us per pass (run M); `VBScript.RegExp` 3.6 us (run D) and
  `Scripting.FileSystemObject` 7-10 us (run K, MEDIUM); `New Collection`
  about 0.25 us (not flagged). Create the object once before the loop.
  `RemoveAll` keeps `CompareMode`: after `CompareMode = vbTextCompare` and
  `RemoveAll`, `Exists("a")` still found `"A"`, where a new Dictionary did
  not (run K). Set it once, before the loop, to what every pass needs.
- To empty a `Collection`, `Set Col = New Collection` costs nothing;
  `Remove` from the last item costs about 15 us per call at 10,000 items,
  7.7x building it (run E), and `Remove 1` repeatedly almost nothing. After
  `Set`, other holders of the same collection keep the old items (B11);
  `Remove 1` in a loop empties the object they all see.
- Removing some items of a `Collection` by index (`Col.Remove Item` in a
  counted loop, `PERF039`) walks the list to each position: removing 20,000
  of 40,000 items took 7.9-20 s, 0.4-1 ms per `Remove`, 820-1,150x copying
  the kept items into a new `Collection` and 8,700-11,800x a `Long` array
  (run L). Copy the items to keep in one `For Each` pass. Traps: a
  `Collection` cannot list its keys, so the copy keeps them only if the code
  knows them (`Kept.Add Value, Key`); other holders of the old collection
  still see every item (B11). `Remove` by key and `Dictionary.Remove` are
  not flagged.
- `AddItem` on a `ListBox` or `ComboBox` costs 12-190 us per call
  (`PERF041`): filling 5,000 items was 97-128x (`ListBox`) and 29-61x
  (`ComboBox`) one `.List = Items` of a `Variant` array; hiding the control
  while filling saved nothing (0.9-1.16x, run L). Fill the array in the loop
  and assign `.List` once (a 2-D array fills the columns). `.List =`
  replaces the items already in the control.
- `Debug.Print` costs 0.45-1.8 ms per line, with the VBA editor open or
  closed, 10,700-46,000x the loop without it (runs K and M). Behind a
  `Const` or `#Const` debug flag it costs nothing
  measurable: keep debug output behind a flag, or print every 1,000 passes.
  The checker does not flag a `Debug.Print` inside an `#If` block.
- `IIf` costs 3.2-3.7x `If`, about 0.1 us per call (run K), and `Switch`
  5.5x `If`/`ElseIf` (run A); replace them, and `Choose`, because every
  argument runs, side effects and errors included.
- `Dim X As New T` has no measurable cost per call (run F); the problem is
  correctness: every reference recreates the object, so after
  `Set X = Nothing`, `X Is Nothing` is still `False`. Use `Dim X As T` and `Set X = New T` once.
- `For Each` over a Collection or a Range is fast; over an array it is
  slower than an indexed `For` with `LBound`/`UBound`.
- These rarely matter outside loops that run tens of thousands of times.

## B6. Results recomputed, costly helpers, copied arguments

Four costs found by reading the hot path. The checker sees the third only
by its shape (`PERF025`): it cannot know how large the array is; and the
fourth by the declared type of the argument (`PERF037`).

- **The same result recomputed several times per operation**: a hash or
  fingerprint of the inputs, a total, a rate or calendar table rebuilt by
  each caller. Compute it once at the start of the operation and pass it
  down, or keep it in a module-level variable that the operation sets and
  clears. Traps: invalidate it when the inputs can change during the
  operation (events, a macro that edits them), and never let it outlive the
  operation, or a later run reads a stale value. When the cost is an
  algorithm that produces an identifier, prove the new version returns the
  same output as the old one on random and edge inputs before shipping it.
- **A costly pure-VBA helper called once per row**: it builds a Collection
  or Dictionary, re-derives a calendar, re-parses a string. Count the
  distinct arguments; when they are far fewer than the rows, memoize by
  argument (a `Scripting.Dictionary` keyed on it) for the duration of the
  run, or hoist the setup out of the helper.
- **A large array passed `ByVal` as `Variant`**: VBA copies the whole array
  on every call. Measured (Excel 365 64-bit, median of 5 runs): a
  10,000 x 20 Variant array costs 3.4 ms per call `ByVal` against 131 ns
  `ByRef`, about 26,000x, so 100,000 calls spend about 340 s copying. A
  100,000-character `String` costs 4.9 us `ByVal` against 48 ns `ByRef`
  (about 100x): small unless the strings are very long, so no rule flags
  it. Pass the array `ByRef` (the default) when the callee only reads it.
  Trap: a callee that assigns into the parameter then changes the caller's
  array; keep `ByVal`, or copy only what it changes, in that case.
  `PERF025` is HIGH when the procedure walks the array
  (`For ... To UBound(X)`) or indexes it in 2-D and is called inside a loop
  in the same file; a 2-3 item tuple read by constant index stays LOW.
- **Extra parentheses around an argument** (`PERF037`): `Foo (Data)` and
  `Call Foo((Data))` make VBA evaluate `Data` and pass a temporary copy,
  whatever the parameter says. A 10,000 x 20 array cost 6.4-17 ms per call,
  21,000-30,000x `Foo Data`; a `Range` arrived as a `Variant()` of its values
  (3,300-7,100x); a 100,000-character `String` cost 74-95x (run L). Write
  `Foo Data` or `Call Foo(Data)`. Traps: the copy also drops the callee's
  changes, and code that uses the parameter as a `Range` fails; once the
  parentheses go, a callee that changes its `ByRef` parameter changes the
  caller's variable, so check whether the original relied on the copy.

Smaller call costs, which matter only past millions of passes (run A): a
`ParamArray` helper (the maximum of three values) costs 415 ns, 6x an inline
`If`, while a typed function with a fixed argument list is 2.2x; a value
read through `Property Get`, or a `Sub` called per pass, costs 45 ns, 5x a
local variable. Copy the value to a local before the loop.

Traps
- A class's `Public` field passed `ByRef` is a hidden property pair: the
  callee changes a copy, so `Increment Obj.Number` leaves `Number` unchanged
  (run F). Copy it to a local, pass that, and assign it back.
- Two objects that refer to each other (parent and child, or an object
  holding a UserForm control) are never released: `Class_Terminate` ran 0 of
  2 times (run F), so memory grows on every run. Break the link
  (`Set Child.Parent = Nothing`) before releasing them.

## B7. Late binding and API calls in loops

- A call or property read through a variable declared `As Object` costs
  about 1.4-1.6 us, 19x the same call through a typed variable (70 ns), run
  F. Declare the variable with its class (`As cItem`), or with the library
  type after adding the reference (`As Scripting.Dictionary`, 1.5x faster
  than late bound for a `Dictionary`, run F). `PERF026` reports member
  access on an `As Object` variable inside a loop.
- A call through `Declare` costs about 1.7 us whatever the function does,
  42x a VBA function call (run G). Call it once before the loop and reuse
  the result (`PERF027`, LOW). Waiting with `Sleep` or polling with
  `DoEvents` (MEDIUM) wastes up to the poll interval per pass: wait on the
  process handle (`WaitForSingleObject`), or use `Application.Wait` or
  `Application.OnTime`.

Traps
- Early binding needs the reference on every machine that runs the
  workbook; a missing reference breaks compilation of the whole project.
  Keep `As Object` where the library may be absent, and copy what the loop
  needs into typed locals.
- `Declare` statements need `PtrSafe` and `LongPtr` handles on 64-bit
  Office.

## B8. Dates and format strings

Functions that parse an interval or format string cost 0.3-0.9 us, 3-14x the
direct form (run B). `PERF029` reports them inside loops.

| Slow | Fast | Ratio |
| --- | --- | --- |
| `DateDiff("d", d1, d2) = 0` | `d1 = d2` (whole dates) | 13.7x |
| `DatePart("w", d, vbMonday)` | `Weekday(d, vbMonday)` | 7.8x |
| `Format$(d, "yyyy-mm-dd")` as a key | `CStr(CLng(d))` | 5.7x |
| `DateDiff("d", d, DateSerial(y, 12, 31))` | `DateSerial(y, 12, 31) - d` | 4.4x |
| `DatePart("yyyy", d)` | `Year(d)` | 3.0x |

Traps
- `d1 = d2` and `d2 - d1` are exact only for whole dates; a date with a time
  part compares and subtracts the time too. Use `Int(d)` first when it may
  carry one; `CLng(d)` rounds the time to the nearest day, so an afternoon
  timestamp gets the next day's key.
- `Format$` output depends on the locale for names and separators; a key
  built with `CStr(CLng(d))` does not, but it is not human-readable.

## B9. Files: UTF-8, CSV and binary reads

`ADODB.Stream` with `Charset = "utf-8"`, `LoadFromFile` and `ReadText` took
11.3 s on a 10 MB file; reading the bytes with `Get` and decoding them with
one `MultiByteToWideChar` call took 16 ms, 700x faster, and 70x a VBA byte
loop (run H). `PERF031` reports `ReadText` of a stream whose `Charset` was
last set to UTF-8 (by name, or inside a `With` block). For small files the
stream is fine; above a few MB, read the bytes and decode them once:

```vba
Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = 8
Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" ( _
    ByVal CodePage As Long, ByVal dwFlags As Long, _
    ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
    ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long

'Bytes() holds the file (Get of a Byte array sized to LOF), without the
'EF BB BF mark at its start; First and Count say which bytes to decode
If Count <= 0 Then
    Text = vbNullString                 'empty file, or only the mark: valid
Else
    Chars = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(Bytes(First)), Count, 0, 0)
    If Chars = 0 Then Err.Raise vbObjectError + 1, , "Invalid UTF-8 (" & Err.LastDllError & ")"
    Text = String$(Chars, vbNullChar)
    MultiByteToWideChar CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(Bytes(First)), Count, StrPtr(Text), Chars
End If
```

CSV import, 10 MB, 150,001 lines of 8 fields (run H): the whole file goes
from disk to a 2-D array in about 0.55 s, against about 14 s with
`ADODB.Stream` and a `Mid$` parser.

| Step | Slow form | Fast form | Ratio |
| --- | --- | --- | --- |
| Read and decode | `ADODB.Stream` `ReadText`, 11.3 s | `Get` + `MultiByteToWideChar`, 16 ms | 700x |
| Parse into a 2-D array | `Mid$` per character, 2.5 s | `InStr` to the next comma, quote or line break, 0.52 s | 5.2x |
| Write 5,000 x 8 values | `Cells(r, c).Value` per cell, 1.1 s | one `Range.Value` = 2-D array, 51 ms | 22x |
| Export 10,000 lines | `S = S & Line`, 0.50 s | `Join`, then encode once and `Put`, 93 ms | 5.3x |

The parser reads a field up to the next comma or `vbCr` with `InStr`; a
field that starts with a quote runs to the closing quote, a doubled quote
standing for one (RFC 4180). `ParseInStr` in `docs/benchmarks/M_BookBench7.bas`
is the measured version. `Split` of lines, then of fields, is only 1.08x
faster and gives a wrong result on a quoted field with a comma: not worth
it. For the export, `Join` matters more than the encoder: `WideCharToMultiByte`
was 1.3x a VBA loop and on par with `ADODB.Stream` `SaveToFile`, which is
fine for writing.

`Get` or `Put` of one byte or one element per pass costs microseconds per
statement (`PERF038`): reading a 6 MB file one byte at a time took 20-44 s,
213-232x `Get` of 60,000-byte chunks or of the whole file into a `Byte`
array, and writing and reading back 1,000,000 `Long` values one at a time
took 7.6 s, 1,300x one `Put` and one `Get` of the array (run L). Size the
array, then move it in one statement:

```vba
If LOF(FileNo) > 0 Then
    ReDim Bytes(0 To LOF(FileNo) - 1)
    Get #FileNo, 1, Bytes
End If
```

Traps
- Invalid UTF-8 through `ADODB.Stream` raises no error and cuts the text
  (run H). With `MB_ERR_INVALID_CHARS` the API returns 0 and
  `Err.LastDllError` is 1113: check it and report the file as invalid.
- `Get`, `Input$` and `Line Input` read bytes as ANSI: one accented letter
  became two characters. Decode them, never use the result as text directly.
- `Input$(LOF(f), f)` in `Input` mode stops at a Ctrl-Z character: open the
  file `For Binary` and use `Get`.
- Text written to cells through `Range.Value` is converted with US rules
  whatever the system locale: under an Italian locale `"1234.56"` became the
  number 1234.56 and `"1,5"` stayed text, `"007"` became 7, `"2026-11-29"` a
  date, and the next numbers took that date format (run H). Convert each
  field to its type in VBA before the write, set `NumberFormat = "@"` on
  text columns (codes, IDs) first, and set every column's number format.

## B10. 64-bit declarations and memory copies

Not a speed rule: code written for 32-bit Office breaks or crashes 64-bit
Office, and API code is where speed tricks live.

- `Declare` needs `PtrSafe` on 64-bit Office, or the module does not compile
  (`PERF032` HIGH). Every handle, pointer and address (`hWnd`, `hProcess`,
  `lpBuffer`, `VarPtr` results) passed `ByVal` must be `LongPtr`; plain
  counts and flags stay `Long` (`PERF032` MEDIUM for a `ByVal ... As Long`
  with a handle or pointer name). A `ByRef X As Long` is a pointer VBA
  builds itself: it stays `Long` when the API writes a 32-bit value.
- Keep 32-bit declarations only in the `#Else` branch of `#If VBA7` (Office
  2007 and older) or `#If Win64` (32-bit Office); the checker does not flag
  them there.
- `CopyMemory` (`RtlMoveMemory`) with a length of 4, or an offset such as
  `VarPtr(X) + 8`, assumes 4-byte pointers (`PERF033`). Write the length as
  `LenB(X)` or `N * LenB(A(1))`, and take pointer sizes from `#If Win64`.
  Offsets inside an array of numbers (`VarPtr(A(1)) + 8`) are fine and not
  flagged.

```vba
#If VBA7 Then
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)
#Else
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
        ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
#End If

CopyMemory Target(1), Source(1), N * LenB(Source(1))
```

When it pays off (run G): one call costs about 1.7 us and then moves bytes
at memory speed, while a VBA loop costs about 20 ns per `Double`, so the
break-even is about 100 elements per call.

| Task | VBA | `CopyMemory` | Verdict |
| --- | --- | --- | --- |
| Copy a whole array (1,000,000 `Double`) | `B = A`: 0.8 ms | 0.8 ms | `B = A`: as fast, no API |
| Copy a slice (1,000,000 of 2,000,000) | `For` loop: 20 ms | 0.9 ms (24x) | Only when repeated many times |
| Insert 500 values into a sorted array of 100,000 | `For` loop shift: 516 ms | 8.7 ms (59x) | The clear case: large overlapping moves, repeated |

Before the inserts, check whether collecting the values and sorting once
avoids them. Pass array elements `ByRef` (`CopyMemory B(1), A(1), N *
LenB(A(1))`) and addresses `ByVal`, keep addresses in `LongPtr` variables,
and copy numeric element types only. A zero length is harmless (run G).

Traps
- Swapping strings by copying their pointers is 300x slower than swapping
  two indices (run G), even written 64-bit safe: swap indices.
- `RtlZeroMemory` or `CopyMemory` over `String`, `Object` or `Variant`
  elements copies pointers, not values, and corrupts memory.
- `PERF032` reads names, not meaning: a `ByVal Handle As Long` that really
  is a 32-bit id is a false positive; a pointer named `Buffer` is missed.

## B11. Searching and sorting

These costs grow with the data, so the figures give the size measured (run
E). A search inside a loop is `PERF036` (B3).

| Need | Slow form | Fast form | Measured |
| --- | --- | --- | --- |
| Find a value once per item | linear scan, 650 us per search in 100,000 values | binary search on a sorted array, 0.6 us | 1,100x |
| Duplicates, matching two lists | every pair, 0.12 s for 5,000 items | one pass with a `Dictionary` | 19x |
| Drop duplicates | `Collection` + `On Error Resume Next`, 2.6 us per item | `Dictionary.Exists` | 2.2x |
| Sort numbers | QuickSort on a `Variant` array, 2.6 us per element | QuickSort on `Double()` | 4.4x |
| Sort dates (integer keys in a narrow range) | comparison sort, 0.48 us per element | CountSort, one counter per day | 7x |
| Sort long strings | swap the strings, 190 ns per swap (run D) | sort an index array | 12x |

Lookups by key, 100,000 lookups among 100,000 string keys: a binary search
on a sorted `String` array 0.76 us, `Scripting.Dictionary.Exists` 1.6 us
early bound (`As Scripting.Dictionary`, run F) and 2.2-2.9 us late bound, a
`Collection` key with `On Error` 2.7 us. So:

- A fixed table read many times (a holiday calendar, curve pillars): a
  sorted typed array and a binary search, about 2x an early-bound
  `Dictionary` and 3-4x a late-bound one.
- Building a set, counting or grouping as the data arrives: a `Dictionary`.
- One `WorksheetFunction.Sort` call is 1.14x QuickSort on a typed array, and
  fine when the data is already on the sheet.

```vba
'Position of Key in Keys (sorted ascending with the same comparison), or
'LBound(Keys) - 1 when it is missing (0 is a valid index of a Split result)
Lo = LBound(Keys): Hi = UBound(Keys): Found = Lo - 1
Do While Lo <= Hi
    Middle = (Lo + Hi) \ 2
    Order = StrComp(Keys(Middle), Key, vbBinaryCompare)
    If Order = 0 Then Found = Middle: Exit Do
    If Order < 0 Then Lo = Middle + 1 Else Hi = Middle - 1
Loop
```

Traps
- A binary search must compare the way the array was sorted. Excel sorts
  without case and with accented letters beside their base letter
  (`apple`, `Banana`, `élan`, `zebra`), while VBA's `<` and `vbBinaryCompare`
  put capitals first and `é` after `z`: the search misses keys. On a list
  sorted by `Range.Sort`, `<` and `=` under `Option Compare Binary` found 6
  of 24 words, `StrComp(..., vbTextCompare)` all 24 (run L). Sort in VBA
  with the comparison you search with, or search with `vbTextCompare` and
  test it on mixed-case and accented keys.
- `Collection` keys ignore case (`"a"` and `"A"` are the same key), while a
  `Dictionary` compares with case by default: replacing one with the other
  changes which items count as duplicates. Set `CompareMode =
  vbTextCompare` before the first `Add` to keep the `Collection` behavior.
- `Set Col = Nothing` and `Set Col = New Collection` empty a collection only
  for that variable: another variable, a class field or a `ByRef` holder
  still sees the old items. `Remove 1` in a loop empties the shared object.
- A multi-key sort on keys concatenated with `Format$(Number, "0000000.00")`
  sorts negative numbers wrongly as text: compare key by key.
- A collection built with `On Error Resume Next` hides every other error
  raised in the loop.

## B12. Numbers: conversion, rounding, division

No checker rule: these are the traps of moving a calculation between VBA,
the sheet and text, which a speed fix often does.

- `WorksheetFunction.Round` costs about 2.2 us per call, like any
  `WorksheetFunction` call (runs A-C). VBA's own `Round`, `CLng` and `CInt` round
  half to even: `CLng(2.5) = 2`, `Round(-2.5) = -2`, while
  `WorksheetFunction.Round(2.5, 0) = 3`. On 200,000 values rounded to 2
  decimals, the totals differed by 99.98 (run B).
- Half away from zero in `Double` (`Sgn(X) * Int(Abs(X) * 100 + 0.5) / 100`)
  gives 2.67 for 2.675. Through `CDec` it matches `WorksheetFunction.Round`
  on all 200,000 values and is 3.7x faster (run B):

```vba
'Rounds X to Digits decimals half away from zero, as the sheet's ROUND
Factor = 10 ^ Digits
Rounded = CDbl(Sgn(X) * Int(CDec(Abs(X)) * Factor + 0.5) / Factor)
```

Traps
- `A \ B` truncates toward zero (`-7 \ 2 = -3`), `Int(A / B)` floors (`-4`),
  `CLng(A / B)` rounds half to even (`CLng(7 / 2) = 4`, `CLng(5 / 2) = 2`).
  `\` also rounds each operand to a whole number first: `4.5 \ 1.5` is 2,
  while `4.5 / 1.5` is 3. Swap them only for whole-number operands within
  `Long`, non-negative, with an exact division.
- `Double` is not exact: `1E18 + 1 = 1E18`, `0.1 + 0.2 <> 0.3`. Amounts that
  must reconcile to the cent need `Currency` or `Decimal`.
- Small literals are `Integer`: `Const SECONDS = 60 * 60 * 24` overflows.
  Write `60& * 60 * 24`.
- `CDbl` follows the system locale: with an Italian locale `CDbl("1.5") =
  15`, silently. `Val` ignores the locale and stops at a comma: `Val("1,5") =
  1`. Convert text only after checking its exact format, or parse the digits.
- `IsNumeric` accepts `"1e5"`, `"1.000,5"`, `" 42 "`, `"&H10"`, `"(5)"`,
  `"5-"` and a currency sign: it answers "can VBA coerce this", not "is this
  a plain number".
- `And`, `Or` and `Xor` round non-integer operands to `Long` first:
  `-0.4 Or 1` is not negative, and values beyond about 2.1e9 overflow.

## B13. Databases through ADO

No checker rule: the gains are 1.5-5x, at a few microseconds per row or a
millisecond per query (run L, a disconnected `Recordset` of 20,000 rows x 4
fields and an ACE table of 1,000 rows). They matter for hundreds of
thousands of rows or thousands of queries.

| Task | Slow form | Fast form | Ratio |
| --- | --- | --- | --- |
| Read every row | `MoveNext` loop reading `rs.Fields("Name").Value`, 55-210 ms | `Data = rs.GetRows`, then a loop over the array, 24-69 ms | 2.3-4.8x |
| Read every row in a loop that must stay | `rs.Fields("Name")` per row | `Field` variables set once before the loop | within 1.15-2.0x of `GetRows` |
| Add rows | `AddNew`, one `Fields(...).Value` per field, `Update`: 7.6-28 us per row | `rs.AddNew FieldNames, Values` with two arrays | 1.6-1.95x |
| 2,000 queries by key | value joined into the SQL, 1.4-5.3 s | one `Command` with a parameter and `Prepared = True`, 0.41-1.8 s | 3.0-3.5x (1.8-1.9x `Prepared = False`) |

```vba
Set Cmd = New ADODB.Command                 'once, before the loop
Set Cmd.ActiveConnection = Conn
Cmd.CommandText = "SELECT Amount FROM Trades WHERE Id = ?"
Cmd.Prepared = True
Cmd.Parameters.Append Cmd.CreateParameter("Id", adInteger, adParamInput)
For Item = 1 To Count
    Cmd.Parameters(0).Value = Ids(Item)
    Set Rs = Cmd.Execute
    '... read Rs, then Rs.Close ...
Next Item
```

Better than any per-key query: one query for all the keys (`WHERE Id IN
(...)`, or a join with a table of keys), read with `GetRows`.

Traps
- `GetRows` returns the array as `(field, row)`, the transpose of
  `Range.Value`: index it `Data(Field, Row)`, and transpose before writing
  it to the sheet.
- `GetRows` on an empty `Recordset` raises an error: test `rs.EOF` first.
- A value joined into the SQL is also an injection risk, and its quoting
  and date format depend on the provider; a parameter avoids both.

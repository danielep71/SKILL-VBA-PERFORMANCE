# VBA performance patterns

Fix recipes for each checker rule, with the traps that turn a speed-up into
a behavior change. Part A covers the `workbook` rules (calls into the Excel
object model, Excel only), part B the `vba` rules (costs inside VBA itself,
any VBA host). Within each part, sections follow the order of impact.

Contents

Part A - Workbook interaction (`workbook`)
- A1. Application-state guard (PERF021, PERF022)
- A2. Read and write blocks as arrays (PERF002)
- A3. Lookups through a Dictionary (PERF007)
- A4. Deleting rows (PERF005)
- A5. Select / Activate / clipboard (PERF001, PERF006)
- A6. Whole columns, Evaluate, Calculate (PERF008, PERF010, PERF012)
- A7. UDFs (PERF013)

Part B - Pure VBA (`vba`)
- B1. Building strings (PERF003)
- B2. Growing arrays (PERF004)
- B3. Nested loops (PERF023)
- B4. DoEvents and loop conditions (PERF009, PERF024)
- B5. Collections and small costs (PERF011, PERF014-020)
- B6. Results recomputed, costly helpers, large ByVal arrays (PERF025)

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

Traps
- Setting `Calculation` fails when no workbook is open; set it after the
  workbook exists.
- With calculation manual, cells the macro reads after writing formulas are
  stale: call `Calculate` (once) or `Range.Calculate` before reading them.
- `EnableEvents = False` also silences the user's own event handlers the
  macro may rely on. Check before disabling.
- A UDF must never change these settings (Excel ignores or errors).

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

Typical gain: 10x-1000x on thousands of rows.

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
- Approximate-match lookups (`VLookup(..., True)`) need a sorted array and a
  binary search instead.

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
with `ScreenUpdating` on.

`Src.Copy Destination:=Dest` copies formats and formulas without the
clipboard. Keep `Activate`/`Select` when the macro's purpose is to leave the
user on a given sheet or cell (once, at the end), or to restore the user's
selection.

## A6. Whole columns, Evaluate, Calculate

- Bound ranges to the data: `Ws.Cells(Ws.Rows.Count, 1).End(xlUp).Row`,
  `CurrentRegion`, `ListObject.DataBodyRange`. `Range("A:A").Value` reads
  1,048,576 cells.
- `Evaluate` parses a formula each call. One `Evaluate` over a whole block
  (an array formula) can replace a loop; one per row cannot.
- `Calculate` once after the loop, or `Ws.Range(...).Calculate` for the
  part that matters.

## A7. UDFs

- `Application.Volatile` recalculates the function on every change anywhere
  in the workbook. Make every input an argument instead, so Excel's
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

# Part B - Pure VBA

## B1. Building strings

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
leave it.

## B2. Growing arrays

`ReDim Preserve` copies the array. Size it once when the count is known
(rows in the source block is an upper bound), and trim once at the end. When
unknown, double the capacity when full:

```vba
If Used > UBound(Buffer) Then ReDim Preserve Buffer(1 To 2 * UBound(Buffer))
```

Only the **last** dimension of a multi-dimensional array can be preserved;
build rows-as-columns or use a 1-D array per column if needed.

## B3. Nested loops

Three or more nested loops are a complexity question before a speed one:
an inner loop that searches another list for a match makes the whole loop
rows x list. Build the index once (a `Scripting.Dictionary` from key to
position, as in A3, which works the same on plain VBA arrays), or sort both
lists and walk them together in one pass. Small fixed inner loops (the 3
coordinates of a point, the 12 months of a year) are fine.

## B4. DoEvents and loop conditions

- `DoEvents` keeps Excel responsive but costs per call: throttle with
  `If Counter Mod 1000 = 0 Then DoEvents`. A status-bar update
  (`Application.StatusBar`) per row is the same problem: throttle it too.
- `Do While Counter <= Col.Count` re-reads `Count` every pass; `For` bounds
  are read once.

## B5. Collections and small costs

- `Col(i)` / `Col.Item(i)` on a `Collection` walks from the head: use
  `For Each`, or copy to an array once. Keyed access `Col(Key)` is fine.
- `Dim X As Long` not `Integer`; declare every variable's type (`Dim A As
  Long, B As Long`, not `Dim A, B As Long`).
- In hot loops, use `$` string functions (`VBA.Mid$`, `VBA.Trim$`), avoid
  `IIf`, avoid `Dim X As New T`, avoid `Debug.Print`, and hoist
  `CreateObject` out of the loop.
- `For Each` over a Collection or a Range is fast; over an array it is
  slower than an indexed `For` with `LBound`/`UBound`.
- These rarely matter outside loops that run tens of thousands of times.

## B6. Results recomputed, costly helpers, large ByVal arrays

Three costs found by reading the hot path. The checker sees only the third,
and only its shape (`PERF025`): it cannot know how large the array is.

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

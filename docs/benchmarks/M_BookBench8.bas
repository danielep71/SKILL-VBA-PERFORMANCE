Attribute VB_Name = "M_BookBench8"
Option Explicit
'
' M_BookBench8 - working with the sheet: the checker rules PERF001, PERF002,
' PERF005, PERF006 and PERF012.
'
' Import into an empty macro-enabled workbook, save it, then run
' BENCH8_RunAll (Alt+F8). It checks that no other Excel or GitHub runner job
' is busy, prints a FACTS section, times every group (1 warm-up + 5 measured
' runs, order alternated) and writes everything to the Immediate window and
' a new sheet. BENCH8_RunAllForce skips the busy check. Expect 3-5 minutes.
'
' It works only on four scratch sheets named BENCH8_MAIN, BENCH8_COPY,
' BENCH8_DEL and BENCH8_COL, deleted at the end. Group 8 uses the Windows
' clipboard: what you copied before the run is lost; do not copy anything
' while it runs. Excel switches between the scratch sheets during the run.
'
' Groups: (1-3) cells read and written one at a time against one block, at
' 1,000, 10,000 and 100,000 rows; (4) .Value against .Value2; (5) formatting
' a block, per row, per cell; (6) formatting every other row, per row
' against one Union; (7) Select and ActiveCell against direct writes;
' (8) copying values through the clipboard against assignment; (9) deleting
' rows in a loop against Union, AutoFilter and an array rebuild; (10-11)
' whole-column references against the used block.
' Before every timed run an untimed step resets the data; after it, an
' untimed step checks the result. Every run, warm-up included, is compared
' with the warm-up result of the first variant: a variant that differs in
' any run is reported as DIFFERENT, with the first differing value. In a
' group whose variants legitimately differ, a variant whose result changes
' between its own runs is reported as UNSTABLE.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Private Const ROWS_S As Long = 1000
Private Const ROWS_M As Long = 10000
Private Const ROWS_L As Long = 100000
Private Const VAL_ROWS As Long = 50000
Private Const FMT_ROWS As Long = 2000
Private Const FMT_COLS As Long = 6
Private Const FILL_COLOR As Long = 13434879      ' light yellow
Private Const SEL_CELLS As Long = 2000
Private Const COPY_ROWS As Long = 10000
Private Const COPY_COLS As Long = 5
Private Const DEL_ROWS As Long = 5000            ' plus a header row
Private Const COL_ROWS As Long = 10000
Private Const LOOKUPS As Long = 200

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 11
Private Const MAX_VARIANTS As Long = 4

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_WsMain As Worksheet                   ' groups 1-7
Private m_WsCopy As Worksheet                   ' group 8 and FACTS
Private m_WsDel As Worksheet                    ' group 9 and FACTS
Private m_WsCol As Worksheet                    ' groups 10-11
Private m_DelData() As Variant                  ' DEL_ROWS x 4
Private m_Keys() As Double                      ' LOOKUPS keys, half missing
Private m_Arr As Variant                        ' last block read (group 4)
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH8_RunAll()
    BENCH8_Run False
End Sub

Public Sub BENCH8_RunAllForce()
    BENCH8_Run True
End Sub

Private Sub BENCH8_Run(ByVal Force As Boolean)
    Dim su As Boolean, ee As Boolean, calc As Long
    Dim g As Long, v As Long, r As Long, k As Long
    Dim freq As Currency, t0 As Currency, t1 As Currency
    Dim secs() As Double, chk() As Double, med() As Double, outcome As Double
    Dim bad() As Boolean, badVal() As Double, x As Double, ref As Double
    Dim fastest As Double, spread As Double, txt As String, res As String

    su = Application.ScreenUpdating
    ee = Application.EnableEvents
    calc = Application.Calculation
    On Error GoTo Fail

    Set m_Lines = New Collection
    Say "M_BookBench8  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build & _
        "  " & Bitness() & "  " & Application.OperatingSystem
    If Not Preflight(Force) Then GoTo Finish

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Setup
    Facts
    QueryPerformanceFrequency freq

    For g = 1 To GROUPS
        ReDim secs(1 To m_Count(g), 1 To RUNS)
        ReDim chk(1 To m_Count(g))
        ReDim med(1 To m_Count(g))
        ReDim bad(1 To m_Count(g))
        ReDim badVal(1 To m_Count(g))
        ' warm-up: its results are the reference for every later run
        For v = 1 To m_Count(g)
            Prepare g
            chk(v) = Verify(g, RunCase(g, v))
        Next v
        If m_Compare(g) Then
            For v = 2 To m_Count(g)
                If chk(v) <> chk(1) Then
                    bad(v) = True
                    badVal(v) = chk(v)
                End If
            Next v
        End If
        For r = 1 To RUNS
            For k = 1 To m_Count(g)
                If r Mod 2 = 1 Then v = k Else v = m_Count(g) + 1 - k
                Prepare g
                QueryPerformanceCounter t0
                outcome = RunCase(g, v)
                QueryPerformanceCounter t1
                secs(v, r) = (t1 - t0) / freq
                ' every timed run is checked; the first difference is kept
                x = Verify(g, outcome)
                If m_Compare(g) Then ref = chk(1) Else ref = chk(v)
                If x <> ref And Not bad(v) Then
                    bad(v) = True
                    badVal(v) = x
                End If
            Next k
        Next r

        fastest = 0
        For v = 1 To m_Count(g)
            med(v) = Median(secs, v)
            If fastest = 0 Or med(v) < fastest Then fastest = med(v)
        Next v

        Say ""
        Say "G" & g & "  " & m_Name(g) & "  (n=" & Format$(m_N(g), "#,##0") & ")"
        Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
            PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
        For v = 1 To m_Count(g)
            spread = (MaxOf(secs, v) - MinOf(secs, v)) / med(v) * 100
            If m_Compare(g) Then
                If bad(v) Then res = "DIFFERENT " & badVal(v) & " vs " & chk(1) Else res = "same"
            ElseIf bad(v) Then
                res = "UNSTABLE " & badVal(v) & " vs " & chk(v)
            Else
                res = "checksum " & chk(v)
            End If
            txt = "    " & Pad(m_Label(g, v), 44) & _
                PadL(Format$(med(v) * 1000, "0.000"), 11) & _
                PadL(Format$(med(v) / m_Ops(g) * 1000000000#, "0.0"), 13) & _
                PadL(Format$(med(v) / fastest, "0.00"), 11) & _
                PadL(Format$(spread, "0"), 10) & "  " & res
            Say txt
        Next v
    Next g
    Say ""
    Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

Finish:
    CleanupAll
    Application.Calculation = calc
    Application.EnableEvents = ee
    Application.ScreenUpdating = su
    WriteSheet
    Exit Sub
Fail:
    Say "ERROR " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub

' ---------------------------------------------------------------------------
' FACTS: behaviour, not timing
' ---------------------------------------------------------------------------
Private Sub Facts()
    Dim ws As Worksheet, a As Variant, x As Variant, r As Long, txt As String, e As Long
    Dim hdr(1 To 3, 1 To 2) As Variant, rng As Range

    Say ""
    Say "FACTS"
    Set ws = m_WsCopy

    ws.Range("M1").Value2 = 1.23456
    ws.Range("M1").NumberFormat = "$#,##0.00"
    x = ws.Range("M1").Value
    Say "  Cell 1.23456 with a currency format: .Value -> " & TypeName(x) & " " & CStr(x) & _
        "; .Value2 -> " & TypeName(ws.Range("M1").Value2) & " " & CStr(ws.Range("M1").Value2)

    ws.Range("M2").Value2 = CDbl(DateSerial(2026, 11, 29))
    ws.Range("M2").NumberFormat = "yyyy-mm-dd"
    Say "  Date cell: .Value -> " & TypeName(ws.Range("M2").Value) & _
        "; .Value2 -> " & TypeName(ws.Range("M2").Value2) & " " & CStr(ws.Range("M2").Value2)
    Say "  One-cell range: .Value2 -> " & TypeName(ws.Range("M2").Value2) & ", IsArray = " & _
        IsArray(ws.Range("M2").Value2)

    ws.Range("M3").Formula = "=1+1"
    ws.Range("M4").Value2 = 5
    a = ws.Range("M3:M4").Value
    ws.Range("M3:M4").Value = a
    Say "  Block with a formula read and written back with .Value: formula kept = " & _
        ws.Range("M3").HasFormula
    ws.Range("M1:M4").Clear

    a = m_WsCol.Range("A:A").Value2
    Say "  Range(""A:A"").Value2 -> " & Format$(UBound(a, 1), "#,##0") & " rows, data in " & _
        Format$(COL_ROWS, "#,##0")
    a = Empty

    Set ws = m_WsDel
    ws.Cells.Clear
    For r = 1 To 6
        ws.Cells(r, 1).Value2 = Mid$("NNYNNY", r, 1)
    Next r
    For r = 1 To 6
        If ws.Cells(r, 1).Value2 = "N" Then ws.Rows(r).Delete
    Next r
    txt = vbNullString
    For r = 1 To 6
        txt = txt & ws.Cells(r, 1).Value2
    Next r
    Say "  Rows N N Y N N Y, Rows(r).Delete top-down where N -> left " & txt & " (correct: YY)"

    ws.Cells.Clear
    hdr(1, 1) = "id": hdr(1, 2) = "flag"
    hdr(2, 1) = 1: hdr(2, 2) = "Y"
    hdr(3, 1) = 2: hdr(3, 2) = "Y"
    ws.Range("A1:B3").Value2 = hdr
    ws.Range("A1:B3").AutoFilter Field:=2, Criteria1:="N"
    On Error Resume Next
    Set rng = ws.Range("A2:B3").SpecialCells(xlCellTypeVisible)
    e = Err.Number
    On Error GoTo 0
    ws.AutoFilterMode = False
    ws.Cells.Clear
    Say "  SpecialCells(xlCellTypeVisible) with no visible row -> Err.Number = " & e & _
        " (1004 = no cells were found)"
End Sub

' ---------------------------------------------------------------------------
' Pre-flight: other Excel instances, GitHub runner jobs, CPU load
' ---------------------------------------------------------------------------
Private Function Preflight(ByVal Force As Boolean) As Boolean
    Dim xl As Long, worker As Long, cpuAvg As Double, cpuMax As Double
    Dim busy As String

    xl = ProcessCount("EXCEL.EXE")
    worker = ProcessCount("Runner.Worker.exe")
    CpuLoad cpuAvg, cpuMax

    Say "Pre-flight: EXCEL.EXE=" & xl & "  Runner.Worker=" & worker & _
        "  CPU avg " & Format$(cpuAvg, "0") & "%  max " & Format$(cpuMax, "0") & "%"
    If xl > 1 Then busy = busy & " another Excel is running;"
    If worker > 0 Then busy = busy & " a GitHub runner job is running;"
    If cpuAvg > 10 Or cpuMax > 30 Then busy = busy & " CPU is busy;"

    If Len(busy) = 0 Then
        Preflight = True
    ElseIf Force Then
        Say "Busy:" & busy & " running anyway (forced). Results may be noisy."
        Preflight = True
    Else
        Say "Busy:" & busy & " not run. Retry later or use BENCH8_RunAllForce."
        Preflight = False
    End If
End Function

Private Function ProcessCount(ByVal ExeName As String) As Long
    Dim wmi As Object, procs As Object
    On Error GoTo Fail
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    Set procs = wmi.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & ExeName & "'")
    ProcessCount = procs.Count
    Exit Function
Fail:
    ProcessCount = -1
End Function

Private Sub CpuLoad(ByRef AvgOut As Double, ByRef MaxOut As Double)
    Dim wmi As Object, items As Object, it As Object
    Dim i As Long, total As Double, n As Long, x As Double
    On Error GoTo Fail
    Set wmi = GetObject("winmgmts:\\.\root\cimv2")
    For i = 1 To 6
        Set items = wmi.ExecQuery("SELECT PercentProcessorTime FROM " & _
            "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
        For Each it In items
            x = CDbl(it.PercentProcessorTime)
        Next it
        If i > 1 Then
            total = total + x: n = n + 1
            If x > MaxOut Then MaxOut = x
        End If
        Application.Wait Now + TimeSerial(0, 0, 1)
    Next i
    If n > 0 Then AvgOut = total / n
    Exit Sub
Fail:
    AvgOut = -1: MaxOut = -1
End Sub

' ---------------------------------------------------------------------------
' Groups and data
' ---------------------------------------------------------------------------
Private Sub Setup()
    Dim r As Long, c As Long, a() As Variant

    DeleteSheet "BENCH8_MAIN"
    DeleteSheet "BENCH8_COPY"
    DeleteSheet "BENCH8_DEL"
    DeleteSheet "BENCH8_COL"
    Set m_WsMain = AddSheet("BENCH8_MAIN")
    Set m_WsCopy = AddSheet("BENCH8_COPY")
    Set m_WsDel = AddSheet("BENCH8_DEL")
    Set m_WsCol = AddSheet("BENCH8_COL")

    ' MAIN column A: numbers for groups 1-3
    ReDim a(1 To ROWS_L, 1 To 1)
    For r = 1 To ROWS_L
        a(r, 1) = (r Mod 1000) + 0.5
    Next r
    m_WsMain.Range("A1").Resize(ROWS_L, 1).Value2 = a

    ' MAIN F:I: date, currency (two decimals), number, text for group 4
    ReDim a(1 To VAL_ROWS, 1 To 4)
    For r = 1 To VAL_ROWS
        a(r, 1) = CDbl(DateSerial(2026, 1, 1)) + (r Mod 365)
        a(r, 2) = (r Mod 10000) / 100
        a(r, 3) = r / 7
        a(r, 4) = "T" & r
    Next r
    With m_WsMain.Range("F1").Resize(VAL_ROWS, 4)
        .Value2 = a
        .Columns(1).NumberFormat = "yyyy-mm-dd"
        .Columns(2).NumberFormat = "$#,##0.00"
        .Columns(3).NumberFormat = "0.0000"
    End With

    ' COPY A:E: source block for group 8
    ReDim a(1 To COPY_ROWS, 1 To COPY_COLS)
    For r = 1 To COPY_ROWS
        For c = 1 To COPY_COLS
            a(r, c) = r * c + 0.25
        Next c
    Next r
    m_WsCopy.Range("A1").Resize(COPY_ROWS, COPY_COLS).Value2 = a

    ' DEL: rows for group 9, every even id flagged N (to delete)
    ReDim m_DelData(1 To DEL_ROWS, 1 To 4)
    For r = 1 To DEL_ROWS
        m_DelData(r, 1) = r
        If r Mod 2 = 0 Then m_DelData(r, 2) = "N" Else m_DelData(r, 2) = "Y"
        m_DelData(r, 3) = r * 1.5
        m_DelData(r, 4) = "X" & r
    Next r

    ' COL column A: keys for groups 10-11; half of the lookups are missing
    ReDim a(1 To COL_ROWS, 1 To 1)
    For r = 1 To COL_ROWS
        a(r, 1) = r * 3
    Next r
    m_WsCol.Range("A1").Resize(COL_ROWS, 1).Value2 = a
    ReDim m_Keys(1 To LOOKUPS)
    For r = 1 To LOOKUPS
        If r Mod 2 = 1 Then
            m_Keys(r) = (COL_ROWS - (r * 37) Mod 2000) * 3
        Else
            m_Keys(r) = (COL_ROWS - (r * 37) Mod 2000) * 3 + 1
        End If
    Next r

    DefineGroup 1, "read and write 1,000 cells", ROWS_S, ROWS_S, True, RwLabels()
    DefineGroup 2, "read and write 10,000 cells", ROWS_M, ROWS_M, True, RwLabels()
    DefineGroup 3, "read and write 100,000 cells", ROWS_L, ROWS_L, True, RwLabels()
    DefineGroup 4, "read 50,000 x 4 cells (date, currency, number, text)", VAL_ROWS, _
        CDbl(VAL_ROWS) * 4, True, Array("one .Value2 read", "one .Value read")
    DefineGroup 5, "format 2,000 x 6 cells (fill, bold, number format)", FMT_ROWS, _
        CDbl(FMT_ROWS) * FMT_COLS, True, _
        Array("one block", "one row at a time", "one cell at a time")
    DefineGroup 6, "format every other row of 2,000 (1,000 rows)", FMT_ROWS \ 2, FMT_ROWS \ 2, True, _
        Array("one row at a time", "one Union, formatted once", "one row at a time, ScreenUpdating on")
    DefineGroup 7, "write 2,000 cells", SEL_CELLS, SEL_CELLS, True, _
        Array("Cells(r, c).Value2 = r", "Cells(r, c).Select, ActiveCell.Value2 = r", _
              "Select + ActiveCell, ScreenUpdating on")
    DefineGroup 8, "copy 10,000 x 5 values to another range", COPY_ROWS, _
        CDbl(COPY_ROWS) * COPY_COLS, True, _
        Array("dst.Value2 = src.Value2", "src.Copy Destination:=dst", _
              "src.Copy, dst.PasteSpecial xlPasteValues", "Select, Selection.Copy, Select, Paste")
    DefineGroup 9, "delete 2,500 of 5,000 rows", DEL_ROWS \ 2, DEL_ROWS \ 2, True, _
        Array("Rows(r).Delete in a loop, bottom up", "one Union of the rows, one Delete", _
              "AutoFilter, delete the visible rows", "array: keep rows, clear, one write")
    DefineGroup 10, "read and sum 10,000 values in column A", COL_ROWS, COL_ROWS, True, _
        Array("used block A1:A10000 (End(xlUp))", "whole column Range(""A:A"")")
    DefineGroup 11, "200 lookups in 10,000 keys, half of them missing", LOOKUPS, LOOKUPS, False, _
        Array("Application.Match, used block", "Application.Match, Range(""A:A"")", _
              "Application.CountIf, used block", "Application.CountIf, Range(""A:A"")")
End Sub

Private Function RwLabels() As Variant
    RwLabels = Array("one .Value2 read, array loop, one write", _
                     "Cells read and Cells write per row", _
                     "Cells read per row, one write")
End Function

Private Function AddSheet(ByVal SheetName As String) As Worksheet
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = SheetName
    Set AddSheet = ws
End Function

Private Sub DeleteSheet(ByVal SheetName As String)
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SheetName)
    On Error GoTo 0
    If ws Is Nothing Then Exit Sub
    Application.DisplayAlerts = False
    ws.Delete
    Application.DisplayAlerts = True
End Sub

Private Sub CleanupAll()
    On Error Resume Next
    Application.CutCopyMode = False
    If Not m_WsMain Is Nothing Then m_WsMain.AutoFilterMode = False
    DeleteSheet "BENCH8_MAIN"
    DeleteSheet "BENCH8_COPY"
    DeleteSheet "BENCH8_DEL"
    DeleteSheet "BENCH8_COL"
    Set m_WsMain = Nothing
    Set m_WsCopy = Nothing
    Set m_WsDel = Nothing
    Set m_WsCol = Nothing
    m_Arr = Empty
    Erase m_DelData
    On Error GoTo 0
End Sub

Private Sub DefineGroup(ByVal g As Long, ByVal GroupName As String, ByVal n As Long, _
                        ByVal Ops As Double, ByVal DoCompare As Boolean, ByVal Labels As Variant)
    Dim i As Long
    m_Name(g) = GroupName
    m_N(g) = n
    m_Ops(g) = Ops
    m_Compare(g) = DoCompare
    m_Count(g) = UBound(Labels) - LBound(Labels) + 1
    For i = 1 To m_Count(g)
        m_Label(g, i) = Labels(LBound(Labels) + i - 1)
    Next i
End Sub

' Untimed: reset what the next timed run changes
Private Sub Prepare(ByVal g As Long)
    Select Case g
        Case 1 To 3
            m_WsMain.Range("C1").Resize(ROWS_L, 1).ClearContents
        Case 4
            m_Arr = Empty
        Case 5
            m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS).ClearFormats
        Case 6
            m_WsMain.Activate
            m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS).ClearFormats
            Application.Goto m_WsMain.Range("O1"), True
        Case 7
            m_WsMain.Activate
            m_WsMain.Range("M1").Resize(SEL_CELLS, 1).ClearContents
            Application.Goto m_WsMain.Range("A1"), True
        Case 8
            Application.CutCopyMode = False
            m_WsCopy.Activate
            m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS).Clear
            Application.Goto m_WsCopy.Range("A1"), True
        Case 9
            m_WsDel.AutoFilterMode = False
            m_WsDel.Cells.Clear
            m_WsDel.Range("A1:D1").Value2 = Array("id", "flag", "amount", "name")
            m_WsDel.Range("A2").Resize(DEL_ROWS, 4).Value2 = m_DelData
    End Select
End Sub

' Untimed: a checksum of what the timed run produced
Private Function Verify(ByVal g As Long, ByVal RunResult As Double) As Double
    Dim r As Long, c As Long, n As Long, s As Double, rng As Range, x As Variant
    Select Case g
        Case 1
            Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_S, 1))
        Case 2
            Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_M, 1))
        Case 3
            Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_L, 1))
        Case 4
            For r = 1 To VAL_ROWS
                For c = 1 To 3
                    s = s + CDbl(m_Arr(r, c))
                Next c
                s = s + Len(m_Arr(r, 4))
            Next r
            Verify = s
        Case 5
            Set rng = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
            x = rng.Interior.Color
            If IsNull(x) Then s = -1 Else s = x
            x = rng.Font.Bold
            If IsNull(x) Then
                s = s - 1000
            ElseIf x Then
                s = s + 1000
            End If
            x = rng.NumberFormat
            If IsNull(x) Then s = s - 7 Else s = s + Len(x)
            Verify = s
        Case 6
            Set rng = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
            For r = 1 To FMT_ROWS
                If rng.Cells(r, 1).Interior.Color = FILL_COLOR Then n = n + r
            Next r
            Verify = n
        Case 7
            Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("M1").Resize(SEL_CELLS, 1))
        Case 8
            Verify = Application.WorksheetFunction.Sum(m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS))
        Case 9
            Verify = Application.WorksheetFunction.CountA(m_WsDel.Columns(1)) * 10000000# + _
                     Application.WorksheetFunction.Sum(m_WsDel.Columns(1))
        Case Else
            Verify = RunResult
    End Select
End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double
    Select Case g
        Case 1: RunCase = G_ReadWrite(v, ROWS_S)
        Case 2: RunCase = G_ReadWrite(v, ROWS_M)
        Case 3: RunCase = G_ReadWrite(v, ROWS_L)
        Case 4: RunCase = G4_ValueKinds(v)
        Case 5: RunCase = G5_Format(v)
        Case 6: RunCase = G6_FormatSome(v)
        Case 7: RunCase = G7_Select(v)
        Case 8: RunCase = G8_Copy(v)
        Case 9: RunCase = G9_Delete(v)
        Case 10: RunCase = G10_WholeColumn(v)
        Case 11: RunCase = G11_Lookup(v)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1-G3: PERF002, cells one at a time against one block
' ---------------------------------------------------------------------------
Private Function G_ReadWrite(ByVal v As Long, ByVal n As Long) As Double
    Dim ws As Worksheet, a As Variant, b() As Variant, r As Long, x As Double, s As Double
    Set ws = m_WsMain
    Select Case v
        Case 1
            a = ws.Range("A1").Resize(n, 1).Value2
            ReDim b(1 To n, 1 To 1)
            For r = 1 To n
                x = a(r, 1)
                b(r, 1) = x * 2
                s = s + x * 2
            Next r
            ws.Range("C1").Resize(n, 1).Value2 = b
        Case 2
            For r = 1 To n
                x = ws.Cells(r, 1).Value2
                ws.Cells(r, 3).Value2 = x * 2
                s = s + x * 2
            Next r
        Case 3
            ReDim b(1 To n, 1 To 1)
            For r = 1 To n
                x = ws.Cells(r, 1).Value2
                b(r, 1) = x * 2
                s = s + x * 2
            Next r
            ws.Range("C1").Resize(n, 1).Value2 = b
    End Select
    G_ReadWrite = s
End Function

' ---------------------------------------------------------------------------
' G4: .Value against .Value2 (the block is summed untimed in Verify)
' ---------------------------------------------------------------------------
Private Function G4_ValueKinds(ByVal v As Long) As Double
    If v = 1 Then
        m_Arr = m_WsMain.Range("F1").Resize(VAL_ROWS, 4).Value2
    Else
        m_Arr = m_WsMain.Range("F1").Resize(VAL_ROWS, 4).Value
    End If
End Function

' ---------------------------------------------------------------------------
' G5-G6: formatting
' ---------------------------------------------------------------------------
Private Sub FormatRange(ByVal rng As Range)
    rng.Interior.Color = FILL_COLOR
    rng.Font.Bold = True
    rng.NumberFormat = "#,##0.00"
End Sub

Private Function G5_Format(ByVal v As Long) As Double
    Dim rng As Range, r As Long, c As Long
    Set rng = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
    Select Case v
        Case 1
            FormatRange rng
        Case 2
            For r = 1 To FMT_ROWS
                FormatRange rng.Rows(r)
            Next r
        Case 3
            For r = 1 To FMT_ROWS
                For c = 1 To FMT_COLS
                    FormatRange rng.Cells(r, c)
                Next c
            Next r
    End Select
End Function

Private Function G6_FormatSome(ByVal v As Long) As Double
    Dim rng As Range, u As Range, r As Long
    Set rng = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
    Select Case v
        Case 1
            For r = 1 To FMT_ROWS Step 2
                FormatRange rng.Rows(r)
            Next r
        Case 2
            Set u = rng.Rows(1)
            For r = 3 To FMT_ROWS Step 2
                Set u = Union(u, rng.Rows(r))
            Next r
            FormatRange u
        Case 3
            Application.ScreenUpdating = True
            For r = 1 To FMT_ROWS Step 2
                FormatRange rng.Rows(r)
            Next r
            Application.ScreenUpdating = False
    End Select
End Function

' ---------------------------------------------------------------------------
' G7: PERF001, Select and ActiveCell
' ---------------------------------------------------------------------------
Private Function G7_Select(ByVal v As Long) As Double
    Dim ws As Worksheet, r As Long
    Set ws = m_WsMain
    Select Case v
        Case 1
            For r = 1 To SEL_CELLS
                ws.Cells(r, 13).Value2 = r
            Next r
        Case 2
            For r = 1 To SEL_CELLS
                ws.Cells(r, 13).Select
                ActiveCell.Value2 = r
            Next r
        Case 3
            Application.ScreenUpdating = True
            For r = 1 To SEL_CELLS
                ws.Cells(r, 13).Select
                ActiveCell.Value2 = r
            Next r
            Application.ScreenUpdating = False
    End Select
End Function

' ---------------------------------------------------------------------------
' G8: PERF006, the clipboard
' ---------------------------------------------------------------------------
Private Function G8_Copy(ByVal v As Long) As Double
    Dim src As Range, dst As Range
    Set src = m_WsCopy.Range("A1").Resize(COPY_ROWS, COPY_COLS)
    Set dst = m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS)
    Select Case v
        Case 1
            dst.Value2 = src.Value2
        Case 2
            src.Copy Destination:=dst
        Case 3
            src.Copy
            dst.PasteSpecial Paste:=xlPasteValues
            Application.CutCopyMode = False
        Case 4
            src.Select
            Selection.Copy
            dst.Cells(1, 1).Select
            ActiveSheet.Paste
            Application.CutCopyMode = False
    End Select
End Function

' ---------------------------------------------------------------------------
' G9: PERF005, deleting rows
' ---------------------------------------------------------------------------
Private Function G9_Delete(ByVal v As Long) As Double
    Dim ws As Worksheet, flags As Variant, a As Variant, b() As Variant
    Dim u As Range, r As Long, c As Long, k As Long
    Set ws = m_WsDel
    Select Case v
        Case 1
            flags = ws.Range("B2").Resize(DEL_ROWS, 1).Value2
            For r = DEL_ROWS To 1 Step -1
                If flags(r, 1) = "N" Then ws.Rows(r + 1).Delete
            Next r
        Case 2
            flags = ws.Range("B2").Resize(DEL_ROWS, 1).Value2
            For r = 1 To DEL_ROWS
                If flags(r, 1) = "N" Then
                    If u Is Nothing Then
                        Set u = ws.Rows(r + 1)
                    Else
                        Set u = Union(u, ws.Rows(r + 1))
                    End If
                End If
            Next r
            If Not u Is Nothing Then u.Delete
        Case 3
            With ws.Range("A1").Resize(DEL_ROWS + 1, 4)
                .AutoFilter Field:=2, Criteria1:="N"
                .Offset(1, 0).Resize(DEL_ROWS, 4).SpecialCells(xlCellTypeVisible).EntireRow.Delete
            End With
            ws.AutoFilterMode = False
        Case 4
            a = ws.Range("A2").Resize(DEL_ROWS, 4).Value2
            ReDim b(1 To DEL_ROWS, 1 To 4)
            For r = 1 To DEL_ROWS
                If a(r, 2) <> "N" Then
                    k = k + 1
                    For c = 1 To 4
                        b(k, c) = a(r, c)
                    Next c
                End If
            Next r
            ws.Range("A2").Resize(DEL_ROWS, 4).ClearContents
            If k > 0 Then ws.Range("A2").Resize(k, 4).Value2 = b
    End Select
End Function

' ---------------------------------------------------------------------------
' G10-G11: PERF012, whole columns
' ---------------------------------------------------------------------------
Private Function G10_WholeColumn(ByVal v As Long) As Double
    Dim ws As Worksheet, a As Variant, r As Long, s As Double
    Set ws = m_WsCol
    If v = 1 Then
        a = ws.Range("A1", ws.Cells(ws.Rows.Count, 1).End(xlUp)).Value2
    Else
        a = ws.Range("A:A").Value2
    End If
    For r = 1 To UBound(a, 1)
        If Not IsEmpty(a(r, 1)) Then s = s + a(r, 1)
    Next r
    G10_WholeColumn = s
End Function

Private Function G11_Lookup(ByVal v As Long) As Double
    Dim rng As Range, i As Long, x As Variant, s As Double
    If v = 1 Or v = 3 Then
        Set rng = m_WsCol.Range("A1").Resize(COL_ROWS, 1)
    Else
        Set rng = m_WsCol.Range("A:A")
    End If
    For i = 1 To LOOKUPS
        If v <= 2 Then
            x = Application.Match(m_Keys(i), rng, 0)
            If Not IsError(x) Then s = s + x
        Else
            s = s + Application.CountIf(rng, m_Keys(i))
        End If
    Next i
    G11_Lookup = s
End Function

' ---------------------------------------------------------------------------
' Helpers
' ---------------------------------------------------------------------------
Private Function Median(ByRef s() As Double, ByVal v As Long) As Double
    Dim x(1 To RUNS) As Double, i As Long, j As Long, t As Double
    For i = 1 To RUNS
        x(i) = s(v, i)
    Next i
    For i = 2 To RUNS
        t = x(i)
        j = i - 1
        Do While j >= 1
            If x(j) <= t Then Exit Do
            x(j + 1) = x(j)
            j = j - 1
        Loop
        x(j + 1) = t
    Next i
    Median = x((RUNS + 1) \ 2)
End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double
    Dim i As Long
    MinOf = s(v, 1)
    For i = 2 To RUNS
        If s(v, i) < MinOf Then MinOf = s(v, i)
    Next i
End Function

Private Function MaxOf(ByRef s() As Double, ByVal v As Long) As Double
    Dim i As Long
    MaxOf = s(v, 1)
    For i = 2 To RUNS
        If s(v, i) > MaxOf Then MaxOf = s(v, i)
    Next i
End Function

Private Function Bitness() As String
    #If Win64 Then
        Bitness = "64-bit"
    #Else
        Bitness = "32-bit"
    #End If
End Function

Private Function Pad(ByVal s As String, ByVal w As Long) As String
    Pad = Left$(s & Space$(w), w)
End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String
    PadL = Right$(Space$(w) & s, w)
End Function

Private Sub Say(ByVal s As String)
    Debug.Print s
    m_Lines.Add s
End Sub

Private Sub WriteSheet()
    Dim ws As Worksheet, i As Long, out() As Variant, item As Variant
    On Error Resume Next
    If m_Lines Is Nothing Then Exit Sub
    If m_Lines.Count = 0 Then Exit Sub
    ReDim out(1 To m_Lines.Count, 1 To 1)
    For Each item In m_Lines
        i = i + 1
        out(i, 1) = "'" & item
    Next item
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "BENCH8_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

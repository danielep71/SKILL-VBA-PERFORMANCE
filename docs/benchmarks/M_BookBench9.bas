Attribute VB_Name = "M_BookBench9"
Option Explicit
'
' M_BookBench9 - formulas, lookups and recalculation: the checker rules
' PERF007, PERF008, PERF010, PERF013 and PERF021.
'
' Import M_BookBench9.bas AND cBench9Events.cls into an empty macro-enabled
' workbook, save it, then run BENCH9_RunAll (Alt+F8). It checks that no other
' Excel or GitHub runner job is busy, prints a FACTS section, times every
' group (1 warm-up + 5 measured runs, order alternated) and writes everything
' to the Immediate window and a new sheet. BENCH9_RunAllForce skips the busy
' check. Expect 2-5 minutes.
'
' It works only on five scratch sheets named BENCH9_LOOK, BENCH9_EVAL,
' BENCH9_CALC, BENCH9_UDF and BENCH9_GUARD, deleted at the end. Excel switches
' between them during the run. Groups 6 and 7 turn automatic calculation and
' events on for a moment; the run restores the settings it found at the end.
' The two Public functions BENCH9_Udf and BENCH9_UdfV are the user-defined
' functions that group 6 puts in cells; do not call them yourself.
'
' Groups: (1-3) lookups of keys in a sorted two-column table of 1,000, 10,000
' and 100,000 rows, half of the keys missing: VLookup, Match, Find, Match on
' sorted keys, a Dictionary and a binary search; (4) a per-row calculation
' with Evaluate, the [B1] shorthand, a cell read per row, plain VBA and one
' Evaluate over the block; (5) Calculate after each of 300 writes against
' once at the end; (6) 100 writes to unrelated cells on a sheet with 500
' user-defined functions, volatile or not; (7) 1,000 writes to cells that
' formulas depend on, with a change handler listening, under each guard.
' The volatile UDF cells exist only in group 6 and in the variants of groups
' 5 and 7 that name them: Application.Calculate and automatic mode also
' recalculate volatile cells on other sheets, which would hide the cost
' measured in groups 5 and 7.
' Before every timed run an untimed step resets the data; after it, an
' untimed step checks the result. Every run, warm-up included, is compared
' with the warm-up result of the first variant: a variant that differs in
' any run is reported as DIFFERENT, with the first differing value.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Private Const LOOK_S As Long = 1000
Private Const LOOK_M As Long = 10000
Private Const LOOK_L As Long = 100000
Private Const KEYS_S As Long = 1000             ' lookups into the 1,000-row table
Private Const KEYS_M As Long = 500
Private Const KEYS_L As Long = 100
Private Const EVAL_ROWS As Long = 2000
Private Const CALC_ROWS As Long = 2000
Private Const CALC_WRITES As Long = 300
Private Const UDF_CELLS As Long = 500
Private Const UDF_WRITES As Long = 100
Private Const GUARD_ROWS As Long = 1000

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 7
Private Const MAX_VARIANTS As Long = 7

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_WsLook As Worksheet                   ' groups 1-3
Private m_WsEval As Worksheet                   ' group 4
Private m_WsCalc As Worksheet                   ' group 5
Private m_WsUdf As Worksheet                    ' group 6
Private m_WsGuard As Worksheet                  ' group 7
Private m_Keys(1 To 3) As Variant               ' lookup keys per table size
Private m_Init() As Variant                     ' 1..CALC_ROWS, reset of inputs
Private m_Events As cBench9Events
Private m_Lines As Collection

Public m_UdfCalls As Double                     ' counted by the two UDFs

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH9_RunAll()
    BENCH9_Run False
End Sub

Public Sub BENCH9_RunAllForce()
    BENCH9_Run True
End Sub

' The user-defined functions of group 6 and FACTS
Public Function BENCH9_Udf(ByVal x As Double) As Double
    m_UdfCalls = m_UdfCalls + 1
    BENCH9_Udf = x * 2
End Function

Public Function BENCH9_UdfV(ByVal x As Double) As Double
    Application.Volatile True
    m_UdfCalls = m_UdfCalls + 1
    BENCH9_UdfV = x * 2
End Function

Private Sub BENCH9_Run(ByVal Force As Boolean)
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
    Say "M_BookBench9  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
            Prepare g, v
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
                Prepare g, v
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
        RestoreHarness

        fastest = 0
        For v = 1 To m_Count(g)
            med(v) = Median(secs, v)
            If fastest = 0 Or med(v) < fastest Then fastest = med(v)
        Next v

        Say ""
        Say "G" & g & "  " & m_Name(g) & "  (n=" & Format$(m_N(g), "#,##0") & ")"
        Say "    " & Pad("variant", 58) & PadL("median ms", 11) & PadL("ns/op", 13) & _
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
            txt = "    " & Pad(m_Label(g, v), 58) & _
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

' The state every group starts from and every timed run leaves behind
Private Sub RestoreHarness()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    If Application.Calculation <> xlCalculationManual Then
        Application.Calculation = xlCalculationManual
    End If
End Sub

' ---------------------------------------------------------------------------
' FACTS: behaviour, not timing
' ---------------------------------------------------------------------------
Private Sub Facts()
    Dim x As Variant, t(1 To 4, 1 To 2) As Variant, u(1 To 10, 1 To 2) As Variant
    Dim e As Long, r As Long
    Dim calls As Double

    Say ""
    Say "FACTS"

    ' Evaluate and [A1] read the ACTIVE sheet; Worksheet.Evaluate reads its own
    m_WsLook.Activate
    Say "  A1 is 3 on the active sheet, 1 on BENCH9_EVAL: Application.Evaluate(""A1"") -> " & _
        Application.Evaluate("A1").Value2 & "; [A1] -> " & [A1].Value2 & _
        "; m_WsEval.Evaluate(""A1"") -> " & m_WsEval.Evaluate("A1").Value2

    ' approximate lookup on unsorted keys
    t(1, 1) = 9: t(1, 2) = "nine"
    t(2, 1) = 1: t(2, 2) = "one"
    t(3, 1) = 5: t(3, 2) = "five"
    t(4, 1) = 3: t(4, 2) = "three"
    Say "  Keys 9, 1, 5, 3 (unsorted), VLookup(5, ..., True) -> " & _
        ShowVal(Application.VLookup(5, t, 2, True)) & _
        "; with False -> " & ShowVal(Application.VLookup(5, t, 2, False))
    For r = 1 To 10
        u(r, 1) = 11 - r
        u(r, 2) = "v" & (11 - r)
    Next r
    Say "  Keys 10 down to 1 (descending), VLookup(3, ..., True) -> " & _
        ShowVal(Application.VLookup(3, u, 2, True)) & _
        "; with False -> " & ShowVal(Application.VLookup(3, u, 2, False)) & " (correct: v3)"

    ' missing key: Application.* returns an error value, WorksheetFunction.* raises
    On Error Resume Next
    x = Application.WorksheetFunction.VLookup(7, t, 2, False)
    e = Err.Number
    On Error GoTo 0
    Say "  Missing key: Application.VLookup -> " & ShowVal(Application.VLookup(7, t, 2, False)) & _
        "; WorksheetFunction.VLookup -> Err.Number " & e

    ' how often the UDFs run after ONE write to an unrelated cell
    calls = UdfCallsAfterOneWrite("=BENCH9_Udf(RC1)")
    Say "  " & UDF_CELLS & " cells =BENCH9_Udf(A), one write elsewhere, automatic: " & _
        calls & " UDF calls"
    calls = UdfCallsAfterOneWrite("=BENCH9_UdfV(RC1)")
    Say "  " & UDF_CELLS & " cells =BENCH9_UdfV(A) (Volatile), one write elsewhere, automatic: " & _
        calls & " UDF calls"
    SetUdfCells "=BENCH9_UdfV(RC1)"
    m_UdfCalls = 0
    m_WsCalc.Calculate
    Say "  Same volatile UDF cells, Worksheet.Calculate of ANOTHER sheet: " & m_UdfCalls & _
        " UDF calls"
    m_UdfCalls = 0
    Application.Calculate
    Say "  Same volatile UDF cells, Application.Calculate: " & m_UdfCalls & " UDF calls"
    SetUdfCells vbNullString

    ' change events: one per write, one per block
    Application.EnableEvents = True
    m_Events.Events = 0: m_Events.CellsChanged = 0
    For r = 1 To 10
        m_WsGuard.Cells(r, 6).Value2 = r
    Next r
    Say "  10 single-cell writes, EnableEvents on: " & m_Events.Events & " SheetChange events, " & _
        m_Events.CellsChanged & " cells"
    m_Events.Events = 0: m_Events.CellsChanged = 0
    m_WsGuard.Range("F1:F10").Value2 = m_WsGuard.Range("F1:F10").Value2
    Say "  one 10-cell block write, EnableEvents on: " & m_Events.Events & " SheetChange events, " & _
        m_Events.CellsChanged & " cells"
    Application.EnableEvents = False
    m_Events.Events = 0
    For r = 1 To 10
        m_WsGuard.Cells(r, 6).Value2 = r
    Next r
    Say "  10 single-cell writes, EnableEvents off: " & m_Events.Events & " SheetChange events"
    m_WsGuard.Range("F1:F10").ClearContents
    m_Events.Events = 0: m_Events.CellsChanged = 0
End Sub

' Fills the UDF cells of BENCH9_UDF with a formula, or empties them, then
' calculates; the cells are left empty outside group 6 and the variants
' that ask for them, so that no volatile cell elsewhere slows a group down
Private Sub SetUdfCells(ByVal FormulaR1C1 As String)
    If Len(FormulaR1C1) = 0 Then
        m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).ClearContents
    Else
        m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).FormulaR1C1 = FormulaR1C1
    End If
    Application.Calculate
End Sub

' An error value as its name, anything else as text
Private Function ShowVal(ByVal x As Variant) As String
    If Not IsError(x) Then
        ShowVal = CStr(x)
    ElseIf x = CVErr(xlErrNA) Then
        ShowVal = "#N/A (error value)"
    Else
        ShowVal = "another error value"
    End If
End Function

Private Function UdfCallsAfterOneWrite(ByVal FormulaR1C1 As String) As Double
    Application.Calculation = xlCalculationManual
    m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).FormulaR1C1 = FormulaR1C1
    Application.Calculate
    Application.Calculation = xlCalculationAutomatic
    m_UdfCalls = 0
    m_WsUdf.Range("E1").Value2 = 1
    UdfCallsAfterOneWrite = m_UdfCalls
    Application.Calculation = xlCalculationManual
    m_WsUdf.Range("E1").ClearContents
End Function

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
        Say "Busy:" & busy & " not run. Retry later or use BENCH9_RunAllForce."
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
    Dim r As Long, i As Long, a() As Variant, sizes As Variant
    Dim cnt As Variant, n As Long, j As Long, k() As Double

    DeleteSheet "BENCH9_LOOK"
    DeleteSheet "BENCH9_EVAL"
    DeleteSheet "BENCH9_CALC"
    DeleteSheet "BENCH9_UDF"
    DeleteSheet "BENCH9_GUARD"
    Set m_WsLook = AddSheet("BENCH9_LOOK")
    Set m_WsEval = AddSheet("BENCH9_EVAL")
    Set m_WsCalc = AddSheet("BENCH9_CALC")
    Set m_WsUdf = AddSheet("BENCH9_UDF")
    Set m_WsGuard = AddSheet("BENCH9_GUARD")

    ' LOOK: three sorted tables, key r * 3 and value r * 1.5, in A:B, D:E, G:H.
    ' Keys: odd lookups hit a key spread over the table, even ones miss
    ' (r * 3 + 1 is never a key).
    sizes = Array(LOOK_S, LOOK_M, LOOK_L)
    cnt = Array(KEYS_S, KEYS_M, KEYS_L)
    For i = 1 To 3
        n = sizes(i - 1)
        ReDim a(1 To n, 1 To 2)
        For r = 1 To n
            a(r, 1) = r * 3
            a(r, 2) = r * 1.5
        Next r
        m_WsLook.Cells(1, 3 * i - 2).Resize(n, 2).Value2 = a
        ReDim k(1 To cnt(i - 1))
        For j = 1 To cnt(i - 1)
            r = 1 + ((CDbl(j) * 7919) Mod n)
            If j Mod 2 = 1 Then k(j) = r * 3 Else k(j) = r * 3 + 1
        Next j
        m_Keys(i) = k
    Next i

    ' EVAL: A = row number, B1 = rate 0.5 (exact in binary)
    ReDim a(1 To EVAL_ROWS, 1 To 1)
    For r = 1 To EVAL_ROWS
        a(r, 1) = r
    Next r
    m_WsEval.Range("A1").Resize(EVAL_ROWS, 1).Value2 = a
    m_WsEval.Range("B1").Value2 = 0.5
    ' FACTS needs A1 = 1 here and 3 on BENCH9_LOOK: both hold

    ' CALC: A = inputs, B = A * 2 + $D$1, C1 = SUM(B), D1 = 1
    ReDim m_Init(1 To CALC_ROWS, 1 To 1)
    For r = 1 To CALC_ROWS
        m_Init(r, 1) = r
    Next r
    m_WsCalc.Range("A1").Resize(CALC_ROWS, 1).Value2 = m_Init
    m_WsCalc.Range("D1").Value2 = 1
    m_WsCalc.Range("B1").Resize(CALC_ROWS, 1).FormulaR1C1 = "=RC1*2+R1C4"
    m_WsCalc.Range("C1").Formula = "=SUM(B1:B" & CALC_ROWS & ")"

    ' UDF: A = inputs; B is filled per variant
    m_WsUdf.Range("A1").Resize(UDF_CELLS, 1).Value2 = _
        m_WsCalc.Range("A1").Resize(UDF_CELLS, 1).Value2

    ' GUARD: A = inputs, B = A * 2, C1 = SUM(B)
    m_WsGuard.Range("A1").Resize(GUARD_ROWS, 1).Value2 = _
        m_WsCalc.Range("A1").Resize(GUARD_ROWS, 1).Value2
    m_WsGuard.Range("B1").Resize(GUARD_ROWS, 1).FormulaR1C1 = "=RC1*2"
    m_WsGuard.Range("C1").Formula = "=SUM(B1:B" & GUARD_ROWS & ")"
    Application.Calculate

    Set m_Events = New cBench9Events
    Set m_Events.App = Application

    For i = 1 To 3
        DefineGroup i, Format$(cnt(i - 1), "#,##0") & " lookups in a sorted table of " & _
            Format$(sizes(i - 1), "#,##0") & " rows, half missing", _
            sizes(i - 1), cnt(i - 1), True, LookLabels()
    Next i
    DefineGroup 4, "value * rate for 2,000 rows, rate in B1", EVAL_ROWS, EVAL_ROWS, True, _
        Array("ws.Evaluate(""A"" & r & ""*$B$1"") per row", _
              "array, rate = [B1] per row", _
              "array, rate = ws.Range(""B1"").Value2 per row", _
              "array, rate read once", _
              "one ws.Evaluate(""A1:A2000*$B$1"")")
    DefineGroup 5, "300 writes, 2,000 formulas depend on them, manual mode", CALC_ROWS, _
        CALC_WRITES, True, _
        Array("Application.Calculate after each write", _
              "Worksheet.Calculate after each write", _
              "Cells(r, 2).Calculate after each write", _
              "one Application.Calculate after the loop", _
              "automatic calculation during the writes", _
              "one block write, one Application.Calculate", _
              "Application.Calculate per write, +500 volatile UDFs elsewhere")
    DefineGroup 6, "100 writes to unrelated cells, 500 UDF cells", UDF_CELLS, UDF_WRITES, True, _
        Array("UDF not volatile, automatic", _
              "UDF Application.Volatile, automatic", _
              "native volatile formula (+RAND()*0), automatic", _
              "UDF Volatile, manual, one Calculate at the end")
    DefineGroup 7, "1,000 writes, formulas depend on them, change handler on", GUARD_ROWS, _
        GUARD_ROWS, True, _
        Array("no guard (screen, automatic, events)", _
              "ScreenUpdating off only", _
              "Calculation manual only, Calculate at the end", _
              "EnableEvents off only", _
              "all three off, Calculate at the end", _
              "all three off, one block write", _
              "no guard, +500 volatile UDFs on another sheet")
End Sub

Private Function LookLabels() As Variant
    LookLabels = Array("Application.VLookup(k, table, 2, False)", _
                       "Application.Match(k, keys, 0), Cells(pos, 2)", _
                       "keys.Find(k, LookAt:=xlWhole), Offset(0, 1)", _
                       "Application.Match(k, keys, 1) on sorted keys", _
                       "one read, Dictionary built, lookups in memory", _
                       "one read, binary search in the array")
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
    Dim i As Long
    On Error Resume Next
    If Not m_Events Is Nothing Then Set m_Events.App = Nothing
    Set m_Events = Nothing
    Application.Calculation = xlCalculationManual
    DeleteSheet "BENCH9_LOOK"
    DeleteSheet "BENCH9_EVAL"
    DeleteSheet "BENCH9_CALC"
    DeleteSheet "BENCH9_UDF"
    DeleteSheet "BENCH9_GUARD"
    Set m_WsLook = Nothing
    Set m_WsEval = Nothing
    Set m_WsCalc = Nothing
    Set m_WsUdf = Nothing
    Set m_WsGuard = Nothing
    For i = 1 To 3
        m_Keys(i) = Empty
    Next i
    Erase m_Init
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
Private Sub Prepare(ByVal g As Long, ByVal v As Long)
    RestoreHarness
    Select Case g
        Case 4
            m_WsEval.Activate               ' [B1] reads the active sheet
        Case 5
            If v = 7 Then SetUdfCells "=BENCH9_UdfV(RC1)" Else SetUdfCells vbNullString
            m_WsCalc.Range("A1").Resize(CALC_ROWS, 1).Value2 = m_Init
            Application.Calculate
        Case 6
            m_WsUdf.Range("E1").Resize(UDF_WRITES, 1).ClearContents
            Select Case v
                Case 1: SetUdfCells "=BENCH9_Udf(RC1)"
                Case 3: SetUdfCells "=RC1*2+RAND()*0"
                Case Else: SetUdfCells "=BENCH9_UdfV(RC1)"
            End Select
            If v <= 3 Then Application.Calculation = xlCalculationAutomatic
        Case 7
            If v = 7 Then SetUdfCells "=BENCH9_UdfV(RC1)" Else SetUdfCells vbNullString
            m_WsGuard.Activate
            Application.Goto m_WsGuard.Range("A1"), True
            m_WsGuard.Range("A1").Resize(GUARD_ROWS, 1).Value2 = _
                m_WsCalc.Range("A1").Resize(GUARD_ROWS, 1).Value2
            Application.Calculate
            m_Events.Events = 0
            m_Events.CellsChanged = 0
    End Select
End Sub

' Untimed: a checksum of what the timed run produced
Private Function Verify(ByVal g As Long, ByVal RunResult As Double) As Double
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    Select Case g
        Case 5
            Verify = wf.Sum(m_WsCalc.Range("B1").Resize(CALC_ROWS, 1)) * 2 - _
                     m_WsCalc.Range("C1").Value2
        Case 6
            Verify = wf.Sum(m_WsUdf.Range("B1").Resize(UDF_CELLS, 1)) + _
                     wf.Sum(m_WsUdf.Range("E1").Resize(UDF_WRITES, 1))
        Case 7
            Verify = wf.Sum(m_WsGuard.Range("B1").Resize(GUARD_ROWS, 1)) * 2 - _
                     m_WsGuard.Range("C1").Value2
        Case Else
            Verify = RunResult
    End Select
    RestoreHarness
End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double
    Select Case g
        Case 1 To 3: RunCase = G_Lookup(g, v)
        Case 4: RunCase = G4_Evaluate(v)
        Case 5: RunCase = G5_Calculate(v)
        Case 6: RunCase = G6_Volatile(v)
        Case 7: RunCase = G7_Guard(v)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1-G3: PERF007, lookups by table size
' ---------------------------------------------------------------------------
Private Function G_Lookup(ByVal g As Long, ByVal v As Long) As Double
    Dim n As Long, keys() As Double, tbl As Range, colK As Range, colV As Range
    Dim i As Long, k As Double, x As Variant, c As Range, s As Double
    Dim a As Variant, d As Object, r As Long, lo As Long, hi As Long, m As Long

    n = m_N(g)
    keys = m_Keys(g)
    Set tbl = m_WsLook.Cells(1, 3 * g - 2).Resize(n, 2)
    Set colK = tbl.Columns(1)
    Set colV = tbl.Columns(2)

    Select Case v
        Case 1
            For i = 1 To UBound(keys)
                x = Application.VLookup(keys(i), tbl, 2, False)
                If Not IsError(x) Then s = s + x
            Next i
        Case 2
            For i = 1 To UBound(keys)
                x = Application.Match(keys(i), colK, 0)
                If Not IsError(x) Then s = s + colV.Cells(x, 1).Value2
            Next i
        Case 3
            For i = 1 To UBound(keys)
                Set c = colK.Find(What:=keys(i), After:=colK.Cells(n, 1), LookIn:=xlValues, _
                                  LookAt:=xlWhole, SearchOrder:=xlByRows, _
                                  SearchDirection:=xlNext, MatchCase:=False)
                If Not c Is Nothing Then s = s + c.Offset(0, 1).Value2
            Next i
        Case 4
            For i = 1 To UBound(keys)
                k = keys(i)
                x = Application.Match(k, colK, 1)
                If Not IsError(x) Then
                    If colK.Cells(x, 1).Value2 = k Then s = s + colV.Cells(x, 1).Value2
                End If
            Next i
        Case 5
            a = tbl.Value2
            Set d = CreateObject("Scripting.Dictionary")
            For r = 1 To n
                d.Add a(r, 1), a(r, 2)
            Next r
            For i = 1 To UBound(keys)
                k = keys(i)
                If d.Exists(k) Then s = s + d.Item(k)
            Next i
        Case 6
            a = tbl.Value2
            For i = 1 To UBound(keys)
                k = keys(i)
                lo = 1: hi = n
                Do While lo <= hi
                    m = (lo + hi) \ 2
                    If a(m, 1) < k Then
                        lo = m + 1
                    ElseIf a(m, 1) > k Then
                        hi = m - 1
                    Else
                        s = s + a(m, 2)
                        Exit Do
                    End If
                Loop
            Next i
    End Select
    G_Lookup = s
End Function

' ---------------------------------------------------------------------------
' G4: PERF008, Evaluate and the [A1] shorthand
' ---------------------------------------------------------------------------
Private Function G4_Evaluate(ByVal v As Long) As Double
    Dim ws As Worksheet, a As Variant, r As Long, s As Double, rate As Double
    Set ws = m_WsEval
    If v >= 2 And v <= 4 Then a = ws.Range("A1").Resize(EVAL_ROWS, 1).Value2
    Select Case v
        Case 1
            For r = 1 To EVAL_ROWS
                s = s + ws.Evaluate("A" & r & "*$B$1")
            Next r
        Case 2
            For r = 1 To EVAL_ROWS
                s = s + a(r, 1) * [B1].Value2
            Next r
        Case 3
            For r = 1 To EVAL_ROWS
                s = s + a(r, 1) * ws.Range("B1").Value2
            Next r
        Case 4
            rate = ws.Range("B1").Value2
            For r = 1 To EVAL_ROWS
                s = s + a(r, 1) * rate
            Next r
        Case 5
            a = ws.Evaluate("A1:A" & EVAL_ROWS & "*$B$1")
            For r = 1 To EVAL_ROWS
                s = s + a(r, 1)
            Next r
    End Select
    G4_Evaluate = s
End Function

' ---------------------------------------------------------------------------
' G5: PERF010, Calculate inside the loop
' ---------------------------------------------------------------------------
Private Function G5_Calculate(ByVal v As Long) As Double
    Dim ws As Worksheet, r As Long, b() As Variant
    Set ws = m_WsCalc
    Select Case v
        Case 1
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
                Application.Calculate
            Next r
        Case 2
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
                ws.Calculate
            Next r
        Case 3
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
                ws.Cells(r, 2).Calculate
            Next r
        Case 4
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
            Next r
            Application.Calculate
        Case 5
            Application.Calculation = xlCalculationAutomatic
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
            Next r
            Application.Calculation = xlCalculationManual
        Case 7
            For r = 1 To CALC_WRITES
                ws.Cells(r, 1).Value2 = r + 0.5
                Application.Calculate
            Next r
        Case 6
            ReDim b(1 To CALC_WRITES, 1 To 1)
            For r = 1 To CALC_WRITES
                b(r, 1) = r + 0.5
            Next r
            ws.Range("A1").Resize(CALC_WRITES, 1).Value2 = b
            Application.Calculate
    End Select
End Function

' ---------------------------------------------------------------------------
' G6: PERF013, volatile user-defined functions
' ---------------------------------------------------------------------------
Private Function G6_Volatile(ByVal v As Long) As Double
    Dim ws As Worksheet, r As Long
    Set ws = m_WsUdf
    For r = 1 To UDF_WRITES
        ws.Cells(r, 5).Value2 = r
    Next r
    If v = 4 Then Application.Calculate
End Function

' ---------------------------------------------------------------------------
' G7: PERF021, ScreenUpdating, Calculation and EnableEvents
' ---------------------------------------------------------------------------
Private Function G7_Guard(ByVal v As Long) As Double
    Dim ws As Worksheet, r As Long, b() As Variant
    Set ws = m_WsGuard
    Select Case v
        Case 1, 7
            Application.ScreenUpdating = True
            Application.EnableEvents = True
            Application.Calculation = xlCalculationAutomatic
        Case 2
            Application.EnableEvents = True
            Application.Calculation = xlCalculationAutomatic
        Case 3
            Application.ScreenUpdating = True
            Application.EnableEvents = True
        Case 4
            Application.ScreenUpdating = True
            Application.Calculation = xlCalculationAutomatic
    End Select
    If v = 6 Then
        ReDim b(1 To GUARD_ROWS, 1 To 1)
        For r = 1 To GUARD_ROWS
            b(r, 1) = r + 0.5
        Next r
        ws.Range("A1").Resize(GUARD_ROWS, 1).Value2 = b
    Else
        For r = 1 To GUARD_ROWS
            ws.Cells(r, 1).Value2 = r + 0.5
        Next r
    End If
    If v = 3 Or v = 5 Or v = 6 Then Application.Calculate
    RestoreHarness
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
    ws.Name = "BENCH9_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

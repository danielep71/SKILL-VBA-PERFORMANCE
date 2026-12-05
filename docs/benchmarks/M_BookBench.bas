Attribute VB_Name = "M_BookBench"
Option Explicit
'
' M_BookBench - micro-benchmarks for the "VB6 tricks" review.
'
' Import into an empty macro-enabled workbook, then run BENCH_RunAll
' (Alt+F8). It checks that no other Excel or GitHub runner job is busy,
' times every case (1 warm-up + 5 measured runs, order alternated),
' prints the medians to the Immediate window (Ctrl+G) and to a new sheet.
' BENCH_RunAllForce skips the busy check.
'
' Every group checks that all its variants return the same checksum:
' a timing is reported only for variants that compute the same result.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 8
Private Const MAX_VARIANTS As Long = 6

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_Step As Double
Private m_Str As String
Private m_Arr As Variant
Private m_Primes(0 To 9) As Long
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH_RunAll()
    BENCH_Run False
End Sub

Public Sub BENCH_RunAllForce()
    BENCH_Run True
End Sub

Public Property Get BENCH_StepValue() As Double
    BENCH_StepValue = m_Step
End Property

Private Sub BENCH_Run(ByVal Force As Boolean)
    Dim su As Boolean, ee As Boolean, calc As Long
    Dim g As Long, v As Long, r As Long, k As Long
    Dim freq As Currency, t0 As Currency, t1 As Currency
    Dim secs() As Double, chk() As Double, med() As Double
    Dim fastest As Double, spread As Double, txt As String, ok As Boolean

    su = Application.ScreenUpdating
    ee = Application.EnableEvents
    calc = Application.Calculation
    On Error GoTo Fail

    Set m_Lines = New Collection
    Say "M_BookBench  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build & _
        "  " & Bitness() & "  " & Application.OperatingSystem
    If Not Preflight(Force) Then GoTo Finish

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.Calculation = xlCalculationManual

    Setup
    QueryPerformanceFrequency freq

    For g = 1 To GROUPS
        ReDim secs(1 To m_Count(g), 1 To RUNS)
        ReDim chk(1 To m_Count(g))
        ReDim med(1 To m_Count(g))
        ' warm-up, one run per variant, not timed
        For v = 1 To m_Count(g)
            chk(v) = RunCase(g, v)
        Next v
        ' measured runs, order reversed on even runs
        For r = 1 To RUNS
            For k = 1 To m_Count(g)
                If r Mod 2 = 1 Then v = k Else v = m_Count(g) + 1 - k
                QueryPerformanceCounter t0
                chk(v) = RunCase(g, v)
                QueryPerformanceCounter t1
                secs(v, r) = (t1 - t0) / freq
            Next k
        Next r

        fastest = 0
        For v = 1 To m_Count(g)
            med(v) = Median(secs, v)
            If fastest = 0 Or med(v) < fastest Then fastest = med(v)
        Next v

        Say ""
        Say "G" & g & "  " & m_Name(g) & "  (n=" & Format$(m_N(g), "#,##0") & ")"
        Say "    " & Pad("variant", 42) & PadL("median ms", 11) & PadL("ns/op", 11) & _
            PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
        For v = 1 To m_Count(g)
            spread = (MaxOf(secs, v) - MinOf(secs, v)) / med(v) * 100
            ok = (chk(v) = chk(1))
            txt = "    " & Pad(m_Label(g, v), 42) & _
                PadL(Format$(med(v) * 1000, "0.000"), 11) & _
                PadL(Format$(med(v) / m_Ops(g) * 1000000000#, "0.0"), 11) & _
                PadL(Format$(med(v) / fastest, "0.00"), 11) & _
                PadL(Format$(spread, "0"), 10) & "  " & _
                IIf(ok, "same", "DIFFERENT " & chk(v) & " vs " & chk(1))
            Say txt
        Next v
    Next g
    Say ""
    Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

Finish:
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH_RunAllForce."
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
        If i > 1 Then                       ' first sample is often 0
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
    Dim i As Long, j As Long, a() As Variant

    m_Step = 1.5
    m_Str = String$(100000, "x")
    ReDim a(1 To 10000, 1 To 20)
    For i = 1 To 10000
        For j = 1 To 20
            a(i, j) = i * 0.5 + j
        Next j
    Next i
    m_Arr = a
    m_Primes(0) = 2: m_Primes(1) = 3: m_Primes(2) = 5: m_Primes(3) = 7
    m_Primes(4) = 11: m_Primes(5) = 13: m_Primes(6) = 17: m_Primes(7) = 19
    m_Primes(8) = 23: m_Primes(9) = 29

    DefineGroup 1, "T13 DoEvents in a loop", 20000, 20000, _
        Array("no DoEvents", "DoEvents every pass", "DoEvents if i Mod 1000 = 0", _
              "DoEvents every 0.1 s (Timer)")
    DefineGroup 2, "T8b minimum of three Doubles", 200000, 200000, _
        Array("two If", "Switch(...)", "WorksheetFunction.Min")
    DefineGroup 3, "T6b pass a 100,000-char String", 10000, 10000, _
        Array("ByRef s As String", "ByVal s As String")
    DefineGroup 4, "T6b pass a 10000x20 Variant array", 200, 200, _
        Array("ByRef v As Variant", "ByVal v As Variant")
    DefineGroup 5, "T17 maximum of three Doubles", 300000, 300000, _
        Array("inline If", "typed Max2(Max2(a,b),c)", "ParamArray (book v1)", _
              "ParamArray + IsMissing (book v2)")
    DefineGroup 6, "T9/12/18 read a value, call cost", 5000000, 5000000, _
        Array("local variable", "Static variable", "module variable", _
              "Property Get in .bas", "Sub call per pass", "GoSub per pass")
    DefineGroup 7, "T15 For Each over Array() in a loop", 100000, 1000000, _
        Array("For Each p In Array(10 primes)", "For i over Long array (built once)")
    DefineGroup 8, "T2/2b counter and accumulator type", 200, 6000000, _
        Array("Long counter, Double sum", "Integer counter, Double sum", _
              "Variant counter, Variant sum")
End Sub

Private Sub DefineGroup(ByVal g As Long, ByVal GroupName As String, ByVal n As Long, _
                ByVal Ops As Double, ByVal Labels As Variant)
    Dim i As Long
    m_Name(g) = GroupName
    m_N(g) = n
    m_Ops(g) = Ops
    m_Count(g) = UBound(Labels) - LBound(Labels) + 1
    For i = 1 To m_Count(g)
        m_Label(g, i) = Labels(LBound(Labels) + i - 1)
    Next i
End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double
    Dim n As Long
    n = m_N(g)
    Select Case g * 10 + v
        Case 11: RunCase = G1_DoEvents(n, 1)
        Case 12: RunCase = G1_DoEvents(n, 2)
        Case 13: RunCase = G1_DoEvents(n, 3)
        Case 14: RunCase = G1_DoEvents(n, 4)
        Case 21: RunCase = G2_MinIf(n)
        Case 22: RunCase = G2_MinSwitch(n)
        Case 23: RunCase = G2_MinWorksheet(n)
        Case 31: RunCase = G3_StrByRef(n)
        Case 32: RunCase = G3_StrByVal(n)
        Case 41: RunCase = G4_ArrByRef(n)
        Case 42: RunCase = G4_ArrByVal(n)
        Case 51: RunCase = G5_MaxInline(n)
        Case 52: RunCase = G5_MaxTyped(n)
        Case 53: RunCase = G5_MaxParam1(n)
        Case 54: RunCase = G5_MaxParam2(n)
        Case 61: RunCase = G6_Local(n)
        Case 62: RunCase = G6_Static(n)
        Case 63: RunCase = G6_Module(n)
        Case 64: RunCase = G6_Property(n)
        Case 65: RunCase = G6_SubCall(n)
        Case 66: RunCase = G6_GoSub(n)
        Case 71: RunCase = G7_ArrayLiteral(n)
        Case 72: RunCase = G7_LongArray(n)
        Case 81: RunCase = G8_Long(n)
        Case 82: RunCase = G8_Integer(n)
        Case 83: RunCase = G8_Variant(n)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1  DoEvents
' ---------------------------------------------------------------------------
Private Function G1_DoEvents(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, acc As Double, nextT As Single
    nextT = Timer + 0.1
    For i = 1 To n
        acc = acc + i
        Select Case Mode
            Case 2
                DoEvents
            Case 3
                If i Mod 1000 = 0 Then DoEvents
            Case 4
                If Timer >= nextT Then DoEvents: nextT = Timer + 0.1
        End Select
    Next i
    G1_DoEvents = acc
End Function

' ---------------------------------------------------------------------------
' G2  minimum of three
' ---------------------------------------------------------------------------
Private Function G2_MinIf(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, m As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        m = a
        If b < m Then m = b
        If c < m Then m = c
        acc = acc + m
    Next i
    G2_MinIf = acc
End Function

Private Function G2_MinSwitch(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + CDbl(Switch(a <= b And a <= c, a, b <= a And b <= c, b, True, c))
    Next i
    G2_MinSwitch = acc
End Function

Private Function G2_MinWorksheet(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + wf.Min(a, b, c)
    Next i
    G2_MinWorksheet = acc
End Function

' ---------------------------------------------------------------------------
' G3 / G4  ByVal against ByRef
' ---------------------------------------------------------------------------
Private Function LenByRef(ByRef s As String) As Long
    LenByRef = Len(s)
End Function

Private Function LenByVal(ByVal s As String) As Long
    LenByVal = Len(s)
End Function

Private Function G3_StrByRef(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + LenByRef(m_Str)
    Next i
    G3_StrByRef = acc
End Function

Private Function G3_StrByVal(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + LenByVal(m_Str)
    Next i
    G3_StrByVal = acc
End Function

Private Function ReadByRef(ByRef v As Variant) As Double
    ReadByRef = v(1, 1) + v(10000, 20)
End Function

Private Function ReadByVal(ByVal v As Variant) As Double
    ReadByVal = v(1, 1) + v(10000, 20)
End Function

Private Function G4_ArrByRef(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + ReadByRef(m_Arr)
    Next i
    G4_ArrByRef = acc
End Function

Private Function G4_ArrByVal(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + ReadByVal(m_Arr)
    Next i
    G4_ArrByVal = acc
End Function

' ---------------------------------------------------------------------------
' G5  maximum of three
' ---------------------------------------------------------------------------
Private Function Max2(ByVal a As Double, ByVal b As Double) As Double
    If a >= b Then Max2 = a Else Max2 = b
End Function

Private Function MaxPA1(ParamArray args() As Variant) As Variant
    Dim result As Variant, index As Long
    result = args(LBound(args))
    For index = LBound(args) + 1 To UBound(args)
        If result < args(index) Then result = args(index)
    Next index
    MaxPA1 = result
End Function

Private Function MaxPA2(ParamArray args() As Variant) As Variant
    Dim result As Variant, index As Long
    For index = LBound(args) To UBound(args)
        If IsMissing(args(index)) Then
            ' skip
        ElseIf IsEmpty(result) Then
            result = args(index)
        ElseIf result < args(index) Then
            result = args(index)
        End If
    Next index
    MaxPA2 = result
End Function

Private Function G5_MaxInline(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, m As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        m = a
        If b > m Then m = b
        If c > m Then m = c
        acc = acc + m
    Next i
    G5_MaxInline = acc
End Function

Private Function G5_MaxTyped(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + Max2(Max2(a, b), c)
    Next i
    G5_MaxTyped = acc
End Function

Private Function G5_MaxParam1(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + CDbl(MaxPA1(a, b, c))
    Next i
    G5_MaxParam1 = acc
End Function

Private Function G5_MaxParam2(ByVal n As Long) As Double
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    For i = 1 To n
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + CDbl(MaxPA2(a, b, c))
    Next i
    G5_MaxParam2 = acc
End Function

' ---------------------------------------------------------------------------
' G6  where the value lives, and the cost of a call
' ---------------------------------------------------------------------------
Private Sub AddTo(ByRef acc As Double, ByVal x As Double)
    acc = acc + x
End Sub

Private Function G6_Local(ByVal n As Long) As Double
    Dim i As Long, acc As Double, x As Double
    x = m_Step
    For i = 1 To n
        acc = acc + x
    Next i
    G6_Local = acc
End Function

Private Function G6_Static(ByVal n As Long) As Double
    Static x As Double
    Dim i As Long, acc As Double
    x = m_Step
    For i = 1 To n
        acc = acc + x
    Next i
    G6_Static = acc
End Function

Private Function G6_Module(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + m_Step
    Next i
    G6_Module = acc
End Function

Private Function G6_Property(ByVal n As Long) As Double
    Dim i As Long, acc As Double
    For i = 1 To n
        acc = acc + BENCH_StepValue
    Next i
    G6_Property = acc
End Function

Private Function G6_SubCall(ByVal n As Long) As Double
    Dim i As Long, acc As Double, x As Double
    x = m_Step
    For i = 1 To n
        AddTo acc, x
    Next i
    G6_SubCall = acc
End Function

Private Function G6_GoSub(ByVal n As Long) As Double
    Dim i As Long, acc As Double, x As Double
    x = m_Step
    For i = 1 To n
        GoSub AddStep
    Next i
    G6_GoSub = acc
    Exit Function
AddStep:
    acc = acc + x
    Return
End Function

' ---------------------------------------------------------------------------
' G7  For Each over an Array() literal inside a large loop
' ---------------------------------------------------------------------------
Private Function G7_ArrayLiteral(ByVal n As Long) As Double
    Dim o As Long, p As Variant, acc As Double
    For o = 1 To n
        For Each p In Array(2, 3, 5, 7, 11, 13, 17, 19, 23, 29)
            acc = acc + p
        Next p
    Next o
    G7_ArrayLiteral = acc
End Function

Private Function G7_LongArray(ByVal n As Long) As Double
    Dim o As Long, i As Long, acc As Double
    For o = 1 To n
        For i = 0 To 9
            acc = acc + m_Primes(i)
        Next i
    Next o
    G7_LongArray = acc
End Function

' ---------------------------------------------------------------------------
' G8  counter and accumulator types (n = outer passes of 30000)
' ---------------------------------------------------------------------------
Private Function G8_Long(ByVal n As Long) As Double
    Dim o As Long, k As Long, acc As Double
    For o = 1 To n
        For k = 1 To 30000
            acc = acc + k
        Next k
    Next o
    G8_Long = acc
End Function

Private Function G8_Integer(ByVal n As Long) As Double
    Dim o As Long, k As Integer, acc As Double
    For o = 1 To n
        For k = 1 To 30000
            acc = acc + k
        Next k
    Next o
    G8_Integer = acc
End Function

Private Function G8_Variant(ByVal n As Long) As Double
    Dim o As Long, k As Variant, acc As Variant
    acc = 0
    For o = 1 To n
        For k = 1 To 30000
            acc = acc + k
        Next k
    Next o
    G8_Variant = CDbl(acc)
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
    If RUNS Mod 2 = 1 Then
        Median = x((RUNS + 1) \ 2)
    Else
        Median = (x(RUNS \ 2) + x(RUNS \ 2 + 1)) / 2
    End If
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
    ws.Name = "BENCH_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 120
End Sub

Attribute VB_Name = "M_BookBench10"
Option Explicit
'
' M_BookBench10 - growing arrays, small costs in hot loops and objects
' created in a loop: the checker rules PERF004, PERF011, PERF018, PERF020
' and PERF024.
'
' Import M_BookBench10.bas into an empty macro-enabled workbook, save it,
' then run BENCH10_RunAll (Alt+F8). It checks that no other Excel or GitHub
' runner job is busy, prints a FACTS section, times every group (1 warm-up
' + 5 measured runs, order alternated) and writes everything to the
' Immediate window and a new sheet. BENCH10_RunAllForce skips the busy
' check. Expect 1-4 minutes.
'
' Group 5 prints 5,000 lines to the Immediate window per run on purpose:
' the earlier lines of this run scroll out of it, so read the results on
' the sheet. Its cost depends on whether the VBA editor and its Immediate
' window are open; the header says which, when Excel allows the check
' ("Trust access to the VBA project object model"). Group 5 also writes to
' the status bar, cleared at the end.
'
' It works only on one scratch sheet named BENCH10_LOOP, deleted at the end.
'
' Groups: (1-4) keep 2 of every 3 values of 10,000 and 100,000 Long and
' String values in an array that grows: ReDim Preserve per item, doubling,
' chunks, a counting pass, sized to the input, a Collection; (5) a loop with
' Debug.Print, a constant guard, conditional compilation, a print every
' 1,000 passes, the status bar; (6-7) IIf against If, with and without a
' function call in the branch not taken; (8) a Do While condition with
' UBound or Len against a local copy; (9) a condition read from a
' Collection, a late-bound Dictionary or the sheet; (10) a Dictionary, a
' Collection or a FileSystemObject created on every pass against one reused.
' Before every timed run an untimed step frees what the last run built;
' after it, an untimed step computes a checksum. Every run, warm-up
' included, is compared with the warm-up result of the first variant: a
' variant that differs in any run is reported as DIFFERENT, with the first
' differing value.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

#Const BENCH10_TRACE = False                    ' group 5, variant 4
Private Const BENCH10_DEBUG As Boolean = False  ' group 5, variant 3

Private Const GROW_S As Long = 10000
Private Const GROW_L As Long = 100000
Private Const CHUNK As Long = 1000
Private Const PRINT_N As Long = 5000
Private Const IIF_N As Long = 1000000
Private Const COND_N As Long = 1000000
Private Const OBJCOND_N As Long = 10000
Private Const OBJ_N As Long = 10000

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 10
Private Const MAX_VARIANTS As Long = 6

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_Src() As Long                         ' groups 1-4, input values
Private m_SrcStr() As String                    ' the same values as text
Private m_OutL() As Long                        ' groups 1-2, the grown array
Private m_OutS() As String                      ' groups 3-4
Private m_Dbl() As Double                       ' groups 6-7
Private m_Arr() As Long                         ' group 8
Private m_Text As String                        ' group 8
Private m_Col As Collection                     ' group 9
Private m_Dict As Object                        ' group 9, late bound
Private m_WsLoop As Worksheet                   ' group 9
Private m_Calls As Long                         ' FACTS
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH10_RunAll()
    BENCH10_Run False
End Sub

Public Sub BENCH10_RunAllForce()
    BENCH10_Run True
End Sub

Private Sub BENCH10_Run(ByVal Force As Boolean)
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
    Say "M_BookBench10  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build & _
        "  " & Bitness() & "  " & Application.OperatingSystem
    Say "VBA editor: " & VbeState()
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
        Prepare g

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
    Application.StatusBar = False
    Application.Calculation = calc
    Application.EnableEvents = ee
    Application.ScreenUpdating = su
    WriteSheet
    Exit Sub
Fail:
    Say "ERROR " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub

' Whether the VBA editor and its Immediate window are open (group 5)
Private Function VbeState() As String
    Dim w As Object, imm As String
    On Error GoTo Fail
    imm = "not found"
    For Each w In Application.VBE.Windows
        If w.Type = 5 Then                          ' vbext_wt_Immediate
            If w.Visible Then imm = "open" Else imm = "closed"
        End If
    Next w
    If Application.VBE.MainWindow.Visible Then
        VbeState = "open, Immediate window " & imm
    Else
        VbeState = "closed, Immediate window " & imm
    End If
    Exit Function
Fail:
    VbeState = "unknown (trust access to the VBA project object model is off)"
End Function

' ---------------------------------------------------------------------------
' FACTS: behaviour, not timing
' ---------------------------------------------------------------------------
Private Sub Facts()
    Dim a() As Long, b() As Long, e1 As Long, e2 As Long, e3 As Long
    Dim i As Long, last As Long, n1 As Long, n2 As Long, n3 As Long
    Dim y As Double, x As Variant, d As Object

    Say ""
    Say "FACTS"

    ' ReDim Preserve: which bounds can change
    ReDim a(1 To 2, 1 To 2)
    On Error Resume Next
    ReDim Preserve a(1 To 3, 1 To 2)
    e1 = Err.Number
    Err.Clear
    On Error GoTo 0
    ReDim a(1 To 2, 1 To 2)
    On Error Resume Next
    ReDim Preserve a(1 To 2, 1 To 3)
    e2 = Err.Number
    Err.Clear
    On Error GoTo 0
    Say "  ReDim Preserve of a(1 To 2, 1 To 2): to (1 To 3, 1 To 2) -> Err.Number " & e1 & _
        "; to (1 To 2, 1 To 3) -> Err.Number " & e2
    ReDim b(1 To 5)
    b(1) = 11
    b(5) = 55
    On Error Resume Next
    ReDim Preserve b(0 To 5)
    e3 = Err.Number
    Err.Clear
    On Error GoTo 0
    Say "  ReDim Preserve b(1 To 5) to b(0 To 5): Err.Number " & e3 & "; now " & _
        LBound(b) & " To " & UBound(b) & ", b(" & LBound(b) & ") = " & b(LBound(b)) & _
        ", b(" & UBound(b) & ") = " & b(UBound(b))

    ' IIf evaluates both branches
    m_Calls = 0
    y = IIf(True, CountCall(1), CountCall(2))
    Say "  y = IIf(True, f(1), f(2)) -> y = " & y & ", f called " & m_Calls & " times"
    y = 0
    On Error Resume Next
    x = IIf(y = 0, 0, 1 / y)
    e1 = Err.Number
    Err.Clear
    On Error GoTo 0
    Say "  IIf(y = 0, 0, 1 / y) with y = 0 -> Err.Number " & e1 & _
        "; If y = 0 Then x = 0 Else x = 1 / y -> no error"

    ' a bound read before the loop does not see the array grow
    ReDim b(1 To 3)
    i = 1
    Do While i <= UBound(b)
        If UBound(b) < 6 Then ReDim Preserve b(1 To UBound(b) + 1)
        n1 = n1 + 1
        i = i + 1
    Loop
    ReDim b(1 To 3)
    last = UBound(b)
    i = 1
    Do While i <= last
        If UBound(b) < 6 Then ReDim Preserve b(1 To UBound(b) + 1)
        n2 = n2 + 1
        i = i + 1
    Loop
    ReDim b(1 To 3)
    For i = 1 To UBound(b)
        If UBound(b) < 6 Then ReDim Preserve b(1 To UBound(b) + 1)
        n3 = n3 + 1
    Next i
    Say "  Array of 3 that grows to 6 inside the loop: Do While i <= UBound(b) -> " & n1 & _
        " passes; last = UBound(b) before the loop -> " & n2 & "; For i = 1 To UBound(b) -> " & n3

    ' a reused Dictionary keeps its CompareMode
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1                               ' TextCompare
    d.Add "A", 1
    d.RemoveAll
    d.Add "A", 1
    Say "  Dictionary with CompareMode 1, RemoveAll, Add ""A"": CompareMode " & d.CompareMode & _
        ", Exists(""a"") " & d.Exists("a") & "; a new Dictionary, Add ""A"": Exists(""a"") " & _
        NewDictExists()
End Sub

Private Function CountCall(ByVal x As Double) As Double
    m_Calls = m_Calls + 1
    CountCall = x
End Function

Private Function NewDictExists() As Boolean
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "A", 1
    NewDictExists = d.Exists("a")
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH10_RunAllForce."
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
    Dim i As Long, a() As Variant, sizes As Variant, kinds As Variant

    ' groups 1-4: values 0-100,002 in a scattered order; 2 of every 3 are kept
    ReDim m_Src(1 To GROW_L)
    ReDim m_SrcStr(1 To GROW_L)
    For i = 1 To GROW_L
        m_Src(i) = (i * 7919&) Mod 100003
        m_SrcStr(i) = CStr(m_Src(i))
    Next i

    ' groups 6-7: -3 to 3, positive 3 times in 7
    ReDim m_Dbl(1 To IIF_N)
    For i = 1 To IIF_N
        m_Dbl(i) = (i Mod 7) - 3
    Next i

    ' group 8
    ReDim m_Arr(1 To COND_N)
    For i = 1 To COND_N
        m_Arr(i) = i Mod 10
    Next i
    m_Text = String$(COND_N, "x")

    ' group 9: a Collection, a late-bound Dictionary and a sheet column of
    ' OBJCOND_N items each
    Set m_Col = New Collection
    Set m_Dict = CreateObject("Scripting.Dictionary")
    For i = 1 To OBJCOND_N
        m_Col.Add i
        m_Dict.Add i, i
    Next i
    DeleteSheet "BENCH10_LOOP"
    Set m_WsLoop = AddSheet("BENCH10_LOOP")
    ReDim a(1 To OBJCOND_N, 1 To 1)
    For i = 1 To OBJCOND_N
        a(i, 1) = i
    Next i
    m_WsLoop.Range("A1").Resize(OBJCOND_N, 1).Value2 = a

    sizes = Array(GROW_S, GROW_L, GROW_S, GROW_L)
    kinds = Array("Long", "Long", "String", "String")
    For i = 1 To 4
        DefineGroup i, "keep 2 of every 3 of " & Format$(sizes(i - 1), "#,##0") & " " & _
            kinds(i - 1) & " values in a growing array", sizes(i - 1), sizes(i - 1), True, _
            Array("ReDim Preserve per kept item", _
                  "grow by doubling, one trim at the end", _
                  "grow by " & Format$(CHUNK, "#,##0") & ", one trim at the end", _
                  "count first, one ReDim, then fill", _
                  "size to the input, one trim at the end", _
                  "Collection.Add, then copy into an array")
    Next i
    DefineGroup 5, Format$(PRINT_N, "#,##0") & " passes of s = s + Sqr(i)", PRINT_N, PRINT_N, True, _
        Array("no output", _
              "Debug.Print i every pass", _
              "If BENCH10_DEBUG Then Debug.Print i (Const False)", _
              "#If BENCH10_TRACE Then Debug.Print i (#Const False)", _
              "Debug.Print i every 1,000 passes", _
              "Application.StatusBar = ""Row "" & i every pass")
    DefineGroup 6, Format$(IIF_N, "#,##0") & " passes, x = a(i) if positive, else 0", IIF_N, _
        IIF_N, True, _
        Array("If a(i) > 0 Then x = a(i) Else x = 0", _
              "x = IIf(a(i) > 0, a(i), 0)", _
              "x = -(a(i) > 0) * a(i) (Boolean arithmetic)")
    DefineGroup 7, Format$(IIF_N, "#,##0") & " passes, x = a(i) if positive, else a(i) * a(i) + 1", _
        IIF_N, IIF_N, True, _
        Array("If ... Else x = f(a(i)) (f only when needed)", _
              "x = IIf(a(i) > 0, a(i), f(a(i))) (f every pass)", _
              "x = IIf(a(i) > 0, a(i), a(i) * a(i) + 1) (inline)")
    DefineGroup 8, Format$(COND_N, "#,##0") & " passes over an array, bound in the condition", _
        COND_N, COND_N, True, _
        Array("For i = 1 To UBound(a) (bound read once)", _
              "Do While i <= UBound(a)", _
              "last = UBound(a), Do While i <= last", _
              "Do While i <= Len(s) (s as long as a)", _
              "last = Len(s), Do While i <= last")
    DefineGroup 9, Format$(OBJCOND_N, "#,##0") & " passes, bound read from an object", _
        OBJCOND_N, OBJCOND_N, True, _
        Array("last = col.Count, Do While i <= last", _
              "Do While i <= col.Count (Collection)", _
              "Do While i <= d.Count (Dictionary, late bound)", _
              "Do While i <= ws.Cells(ws.Rows.Count, 1).End(xlUp).Row", _
              "Do While i <= ws.UsedRange.Rows.Count")
    DefineGroup 10, Format$(OBJ_N, "#,##0") & " passes, each needs an object", OBJ_N, OBJ_N, True, _
        Array("CreateObject(""Scripting.Dictionary"") every pass", _
              "one Dictionary, RemoveAll every pass", _
              "New Collection every pass", _
              "one Collection, Remove 1 every pass", _
              "CreateObject(""Scripting.FileSystemObject"") every pass", _
              "one FileSystemObject")
End Sub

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
    DeleteSheet "BENCH10_LOOP"
    Set m_WsLoop = Nothing
    Set m_Col = Nothing
    Set m_Dict = Nothing
    Erase m_Src
    Erase m_SrcStr
    Erase m_OutL
    Erase m_OutS
    Erase m_Dbl
    Erase m_Arr
    m_Text = vbNullString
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

' Untimed: free what the last run built, so that every run starts empty
Private Sub Prepare(ByVal g As Long)
    Select Case g
        Case 1, 2: Erase m_OutL
        Case 3, 4: Erase m_OutS
        Case 5: Application.StatusBar = False
    End Select
End Sub

' Untimed: a checksum of what the timed run produced. For groups 1-4 it
' includes the upper bound, so a missing trim is reported as DIFFERENT.
Private Function Verify(ByVal g As Long, ByVal RunResult As Double) As Double
    Dim i As Long, s As Double
    Select Case g
        Case 1, 2
            For i = 1 To UBound(m_OutL)
                s = s + m_OutL(i)
            Next i
            Verify = s + CDbl(UBound(m_OutL)) * 10000000000#
        Case 3, 4
            For i = 1 To UBound(m_OutS)
                s = s + Val(m_OutS(i))
            Next i
            Verify = s + CDbl(UBound(m_OutS)) * 10000000000#
        Case Else
            Verify = RunResult
    End Select
End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double
    Select Case g
        Case 1, 2: RunCase = G_GrowLong(v, m_N(g))
        Case 3, 4: RunCase = G_GrowStr(v, m_N(g))
        Case 5: RunCase = G5_Print(v)
        Case 6: RunCase = G6_IIf(v)
        Case 7: RunCase = G7_IIfCall(v)
        Case 8: RunCase = G8_Cond(v)
        Case 9: RunCase = G9_ObjCond(v)
        Case 10: RunCase = G10_Objects(v)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1-G4: PERF004, an array that grows (Long, then String)
' ---------------------------------------------------------------------------
Private Function G_GrowLong(ByVal v As Long, ByVal n As Long) As Double
    Dim i As Long, cnt As Long, cap As Long, c As Collection, item As Variant

    Select Case v
        Case 1                                      ' ReDim Preserve per item
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    ReDim Preserve m_OutL(1 To cnt)
                    m_OutL(cnt) = m_Src(i)
                End If
            Next i
        Case 2                                      ' doubling
            cap = 16
            ReDim m_OutL(1 To cap)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    If cnt = cap Then
                        cap = cap * 2
                        ReDim Preserve m_OutL(1 To cap)
                    End If
                    cnt = cnt + 1
                    m_OutL(cnt) = m_Src(i)
                End If
            Next i
            ReDim Preserve m_OutL(1 To cnt)
        Case 3                                      ' fixed chunks
            cap = CHUNK
            ReDim m_OutL(1 To cap)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    If cnt = cap Then
                        cap = cap + CHUNK
                        ReDim Preserve m_OutL(1 To cap)
                    End If
                    cnt = cnt + 1
                    m_OutL(cnt) = m_Src(i)
                End If
            Next i
            ReDim Preserve m_OutL(1 To cnt)
        Case 4                                      ' counting pass
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then cnt = cnt + 1
            Next i
            ReDim m_OutL(1 To cnt)
            cnt = 0
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    m_OutL(cnt) = m_Src(i)
                End If
            Next i
        Case 5                                      ' sized to the input
            ReDim m_OutL(1 To n)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    m_OutL(cnt) = m_Src(i)
                End If
            Next i
            ReDim Preserve m_OutL(1 To cnt)
        Case 6                                      ' Collection, then copy
            Set c = New Collection
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then c.Add m_Src(i)
            Next i
            ReDim m_OutL(1 To c.Count)
            For Each item In c
                cnt = cnt + 1
                m_OutL(cnt) = item
            Next item
    End Select
    G_GrowLong = cnt
End Function

Private Function G_GrowStr(ByVal v As Long, ByVal n As Long) As Double
    Dim i As Long, cnt As Long, cap As Long, c As Collection, item As Variant

    Select Case v
        Case 1
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    ReDim Preserve m_OutS(1 To cnt)
                    m_OutS(cnt) = m_SrcStr(i)
                End If
            Next i
        Case 2
            cap = 16
            ReDim m_OutS(1 To cap)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    If cnt = cap Then
                        cap = cap * 2
                        ReDim Preserve m_OutS(1 To cap)
                    End If
                    cnt = cnt + 1
                    m_OutS(cnt) = m_SrcStr(i)
                End If
            Next i
            ReDim Preserve m_OutS(1 To cnt)
        Case 3
            cap = CHUNK
            ReDim m_OutS(1 To cap)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    If cnt = cap Then
                        cap = cap + CHUNK
                        ReDim Preserve m_OutS(1 To cap)
                    End If
                    cnt = cnt + 1
                    m_OutS(cnt) = m_SrcStr(i)
                End If
            Next i
            ReDim Preserve m_OutS(1 To cnt)
        Case 4
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then cnt = cnt + 1
            Next i
            ReDim m_OutS(1 To cnt)
            cnt = 0
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    m_OutS(cnt) = m_SrcStr(i)
                End If
            Next i
        Case 5
            ReDim m_OutS(1 To n)
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then
                    cnt = cnt + 1
                    m_OutS(cnt) = m_SrcStr(i)
                End If
            Next i
            ReDim Preserve m_OutS(1 To cnt)
        Case 6
            Set c = New Collection
            For i = 1 To n
                If m_Src(i) Mod 3 <> 0 Then c.Add m_SrcStr(i)
            Next i
            ReDim m_OutS(1 To c.Count)
            For Each item In c
                cnt = cnt + 1
                m_OutS(cnt) = item
            Next item
    End Select
    G_GrowStr = cnt
End Function

' ---------------------------------------------------------------------------
' G5: PERF020, output in a loop
' ---------------------------------------------------------------------------
Private Function G5_Print(ByVal v As Long) As Double
    Dim i As Long, s As Double

    Select Case v
        Case 1
            For i = 1 To PRINT_N
                s = s + Sqr(i)
            Next i
        Case 2
            For i = 1 To PRINT_N
                s = s + Sqr(i)
                Debug.Print i
            Next i
        Case 3
            For i = 1 To PRINT_N
                s = s + Sqr(i)
                If BENCH10_DEBUG Then Debug.Print i
            Next i
        Case 4
            For i = 1 To PRINT_N
                s = s + Sqr(i)
                #If BENCH10_TRACE Then
                    Debug.Print i
                #End If
            Next i
        Case 5
            For i = 1 To PRINT_N
                s = s + Sqr(i)
                If i Mod 1000 = 0 Then Debug.Print i
            Next i
        Case 6
            For i = 1 To PRINT_N
                s = s + Sqr(i)
                Application.StatusBar = "Row " & i
            Next i
    End Select
    G5_Print = s
End Function

' ---------------------------------------------------------------------------
' G6-G7: PERF018, IIf
' ---------------------------------------------------------------------------
Private Function G6_IIf(ByVal v As Long) As Double
    Dim i As Long, s As Double, x As Double

    Select Case v
        Case 1
            For i = 1 To IIF_N
                If m_Dbl(i) > 0 Then x = m_Dbl(i) Else x = 0
                s = s + x
            Next i
        Case 2
            For i = 1 To IIF_N
                x = IIf(m_Dbl(i) > 0, m_Dbl(i), 0)
                s = s + x
            Next i
        Case 3
            For i = 1 To IIF_N
                x = -(m_Dbl(i) > 0) * m_Dbl(i)
                s = s + x
            Next i
    End Select
    G6_IIf = s
End Function

Private Function G7_IIfCall(ByVal v As Long) As Double
    Dim i As Long, s As Double, x As Double

    Select Case v
        Case 1
            For i = 1 To IIF_N
                If m_Dbl(i) > 0 Then x = m_Dbl(i) Else x = SquarePlusOne(m_Dbl(i))
                s = s + x
            Next i
        Case 2
            For i = 1 To IIF_N
                x = IIf(m_Dbl(i) > 0, m_Dbl(i), SquarePlusOne(m_Dbl(i)))
                s = s + x
            Next i
        Case 3
            For i = 1 To IIF_N
                x = IIf(m_Dbl(i) > 0, m_Dbl(i), m_Dbl(i) * m_Dbl(i) + 1)
                s = s + x
            Next i
    End Select
    G7_IIfCall = s
End Function

Private Function SquarePlusOne(ByVal x As Double) As Double
    SquarePlusOne = x * x + 1
End Function

' ---------------------------------------------------------------------------
' G8-G9: PERF024, the loop condition
' ---------------------------------------------------------------------------
Private Function G8_Cond(ByVal v As Long) As Double
    Dim i As Long, last As Long, s As Double

    i = 1
    Select Case v
        Case 1
            For i = 1 To UBound(m_Arr)
                s = s + m_Arr(i)
            Next i
        Case 2
            Do While i <= UBound(m_Arr)
                s = s + m_Arr(i)
                i = i + 1
            Loop
        Case 3
            last = UBound(m_Arr)
            Do While i <= last
                s = s + m_Arr(i)
                i = i + 1
            Loop
        Case 4
            Do While i <= Len(m_Text)
                s = s + m_Arr(i)
                i = i + 1
            Loop
        Case 5
            last = Len(m_Text)
            Do While i <= last
                s = s + m_Arr(i)
                i = i + 1
            Loop
    End Select
    G8_Cond = s
End Function

Private Function G9_ObjCond(ByVal v As Long) As Double
    Dim i As Long, last As Long, s As Double, ws As Worksheet

    Set ws = m_WsLoop
    i = 1
    Select Case v
        Case 1
            last = m_Col.Count
            Do While i <= last
                s = s + i
                i = i + 1
            Loop
        Case 2
            Do While i <= m_Col.Count
                s = s + i
                i = i + 1
            Loop
        Case 3
            Do While i <= m_Dict.Count
                s = s + i
                i = i + 1
            Loop
        Case 4
            Do While i <= ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
                s = s + i
                i = i + 1
            Loop
        Case 5
            Do While i <= ws.UsedRange.Rows.Count
                s = s + i
                i = i + 1
            Loop
    End Select
    G9_ObjCond = s
End Function

' ---------------------------------------------------------------------------
' G10: PERF011, an object per pass against one reused
' ---------------------------------------------------------------------------
Private Function G10_Objects(ByVal v As Long) As Double
    Dim i As Long, s As Double, d As Object, c As Collection, fso As Object

    Select Case v
        Case 1
            For i = 1 To OBJ_N
                Set d = CreateObject("Scripting.Dictionary")
                d.Add "k", i
                s = s + d.Item("k")
            Next i
        Case 2
            Set d = CreateObject("Scripting.Dictionary")
            For i = 1 To OBJ_N
                d.RemoveAll
                d.Add "k", i
                s = s + d.Item("k")
            Next i
        Case 3
            For i = 1 To OBJ_N
                Set c = New Collection
                c.Add i
                s = s + c(1)
            Next i
        Case 4
            Set c = New Collection
            For i = 1 To OBJ_N
                c.Add i
                s = s + c(1)
                c.Remove 1
            Next i
        Case 5
            For i = 1 To OBJ_N
                Set fso = CreateObject("Scripting.FileSystemObject")
                s = s + CDbl(fso.GetBaseName(CStr(i) & ".txt"))
            Next i
        Case 6
            Set fso = CreateObject("Scripting.FileSystemObject")
            For i = 1 To OBJ_N
                s = s + CDbl(fso.GetBaseName(CStr(i) & ".txt"))
            Next i
    End Select
    G10_Objects = s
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
    ws.Name = "BENCH10_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

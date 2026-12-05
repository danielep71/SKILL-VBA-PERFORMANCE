Attribute VB_Name = "M_BookBench5"
Option Explicit
'
' M_BookBench5 - micro-benchmarks for chapters 9, 10 and 11 (files, classes,
' binding) of the "VB6 tricks" review.
'
' Import, in this order: cBench5Item.cls, cBench5Node.cls, M_BookBench5.bas.
' Then run BENCH5_RunAll (Alt+F8). It checks that no other Excel or GitHub
' runner job is busy, prints a FACTS section, times every group (1 warm-up
' + 5 measured runs, order alternated) and writes everything to the
' Immediate window and a new sheet. BENCH5_RunAllForce skips the busy check.
'
' The file group writes one temporary data file (about 6 MB) to the TEMP
' folder and deletes it at the end. No reference is needed; the optional
' early-binding test is in M_BookBench5_Early.bas.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Public g_B5Terminated As Long                  ' counted by cBench5Node

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 4
Private Const MAX_VARIANTS As Long = 4
Private Const DATA_LINES As Long = 200000

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_DataPath As String
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH5_RunAll()
    BENCH5_Run False
End Sub

Public Sub BENCH5_RunAllForce()
    BENCH5_Run True
End Sub

Private Sub BENCH5_Run(ByVal Force As Boolean)
    Dim su As Boolean, ee As Boolean, calc As Long
    Dim g As Long, v As Long, r As Long, k As Long
    Dim freq As Currency, t0 As Currency, t1 As Currency
    Dim secs() As Double, chk() As Double, med() As Double
    Dim fastest As Double, spread As Double, txt As String, res As String

    su = Application.ScreenUpdating
    ee = Application.EnableEvents
    calc = Application.Calculation
    On Error GoTo Fail

    Set m_Lines = New Collection
    Say "M_BookBench5  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
        For v = 1 To m_Count(g)
            chk(v) = RunCase(g, v)
        Next v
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
        Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
            PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
        For v = 1 To m_Count(g)
            spread = (MaxOf(secs, v) - MinOf(secs, v)) / med(v) * 100
            If m_Compare(g) Then
                If chk(v) = chk(1) Then res = "same" Else res = "DIFFERENT " & chk(v) & " vs " & chk(1)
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
    CleanupFile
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
Private Sub IncrementL(ByRef v As Long)
    v = v + 1
End Sub

Private Sub Facts()
    Dim it As cBench5Item, auto As New cBench5Item, a As cBench5Node, b As cBench5Node
    Dim v As Variant, f As Long, s As String, p As String, before As Long

    Say ""
    Say "FACTS"

    ' C10-8: a Public class variable passed ByRef
    Set it = New cBench5Item
    IncrementL it.Number
    Say "  IncrementL obj.Number (Public field, ByRef): Number = " & it.Number & _
        "  (0 means the callee changed a copy)"

    ' C10-1: As New cannot be tested with Is Nothing
    Set auto = Nothing
    Say "  Dim x As New C: Set x = Nothing: x Is Nothing = " & (auto Is Nothing)

    ' C10-10: circular references keep both objects alive
    before = g_B5Terminated
    Set a = New cBench5Node: Set b = New cBench5Node
    Set a.Other = b: Set b.Other = a
    Set a = Nothing: Set b = Nothing
    Say "  Circular pair set to Nothing: Class_Terminate ran " & (g_B5Terminated - before) & " times (of 2)"
    before = g_B5Terminated
    Set a = New cBench5Node: Set b = New cBench5Node
    Set a.Other = b: Set b.Other = a
    Set a.Other = Nothing
    Set a = Nothing: Set b = Nothing
    Say "  Same pair, link broken first: Class_Terminate ran " & (g_B5Terminated - before) & " times (of 2)"

    ' C10-6: default member instead of Set
    v = ThisWorkbook.Worksheets(1).Range("A1")
    Say "  v = Range(""A1"") without Set: TypeName(v) = " & TypeName(v) & _
        ";  with Set: " & TypeName(ThisWorkbook.Worksheets(1).Range("A1"))

    ' C9: a UTF-8 file read as ANSI
    p = Environ$("TEMP") & "\M_BookBench5_utf8.txt"
    On Error Resume Next
    Kill p
    On Error GoTo 0
    f = FreeFile
    Open p For Binary Access Write As #f
    Put #f, , CByte(&HC3)
    Put #f, , CByte(&HA0)
    Close #f
    f = FreeFile
    Open p For Binary Access Read As #f
    s = Space$(LOF(f))
    Get #f, , s
    Close #f
    Kill p
    Say "  UTF-8 bytes of one accented letter read with Get: Len = " & Len(s) & _
        " (1 expected); use ADODB.Stream with Charset utf-8 for UTF-8 files"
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH5_RunAllForce."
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
    Dim i As Long, parts() As String, f As Long, s As String

    ' C9 data file: 200,000 CSV-like lines, no trailing line break
    m_DataPath = Environ$("TEMP") & "\M_BookBench5_data.csv"
    ReDim parts(1 To DATA_LINES)
    For i = 1 To DATA_LINES
        parts(i) = "row" & CStr(i) & ";" & CStr(i * 37) & ";ABCDEFGHIJKLMNOP"
    Next i
    s = Join(parts, vbCrLf)
    CleanupFile
    f = FreeFile
    Open m_DataPath For Binary Access Write As #f
    Put #f, , s
    Close #f

    DefineGroup 1, "C10-1 method call on As New against Set New", 1000000, 1000000, True, _
        Array("Dim o As C: Set o = New C", "Dim o As New C")
    DefineGroup 2, "C10-3 / C11 call a class method", 1000000, 1000000, True, _
        Array("Public Sub, early bound (As C)", "Friend Sub, early bound", _
              "Public Sub, late bound (As Object)", "code inline (no call)")
    DefineGroup 3, "C10 read a class value in a loop", 1000000, 1000000, True, _
        Array("Public field", "Property Get, early bound", "Property Get, late bound", _
              "copied to a local before the loop")
    DefineGroup 4, "C9 read a 200,000-line text file into lines", 1, DATA_LINES, True, _
        Array("Line Input loop", "Input$(LOF) + Split (book)", "Binary Get + Split (book)", _
              "FileSystemObject.ReadAll + Split")
End Sub

Private Sub CleanupFile()
    On Error Resume Next
    If Len(m_DataPath) > 0 Then Kill m_DataPath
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

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double
    Select Case g
        Case 1: RunCase = G1_AsNew(m_N(g), v)
        Case 2: RunCase = G2_Call(m_N(g), v)
        Case 3: RunCase = G3_Read(m_N(g), v)
        Case 4: RunCase = G4_File(v)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1 As New
' ---------------------------------------------------------------------------
Private Function G1_AsNew(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long
    If Mode = 1 Then
        Dim o1 As cBench5Item
        Set o1 = New cBench5Item
        For i = 1 To n
            o1.AddPublic 1.5
        Next i
        G1_AsNew = o1.Acc
    Else
        Dim o2 As New cBench5Item
        For i = 1 To n
            o2.AddPublic 1.5
        Next i
        G1_AsNew = o2.Acc
        Set o2 = Nothing
    End If
End Function

' ---------------------------------------------------------------------------
' G2 calls
' ---------------------------------------------------------------------------
Private Function G2_Call(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, o As cBench5Item, lo As Object, acc As Double
    Set o = New cBench5Item
    Select Case Mode
        Case 1
            For i = 1 To n
                o.AddPublic 1.5
            Next i
            G2_Call = o.Acc
        Case 2
            For i = 1 To n
                o.AddFriend 1.5
            Next i
            G2_Call = o.Acc
        Case 3
            Set lo = o
            For i = 1 To n
                lo.AddPublic 1.5
            Next i
            G2_Call = lo.Acc
        Case 4
            For i = 1 To n
                acc = acc + 1.5
            Next i
            G2_Call = acc
    End Select
End Function

' ---------------------------------------------------------------------------
' G3 reading values
' ---------------------------------------------------------------------------
Private Function G3_Read(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, o As cBench5Item, lo As Object, acc As Double, x As Double
    Set o = New cBench5Item
    o.Number = 3
    o.Value = 3
    Select Case Mode
        Case 1
            For i = 1 To n
                acc = acc + o.Number
            Next i
        Case 2
            For i = 1 To n
                acc = acc + o.Value
            Next i
        Case 3
            Set lo = o
            For i = 1 To n
                acc = acc + lo.Value
            Next i
        Case 4
            x = o.Value
            For i = 1 To n
                acc = acc + x
            Next i
    End Select
    G3_Read = acc
End Function

' ---------------------------------------------------------------------------
' G4 reading a text file
' ---------------------------------------------------------------------------
Private Function G4_File(ByVal Mode As Long) As Double
    Dim f As Long, s As String, ln As String, arr() As String, i As Long, n As Long
    Dim acc As Double, fso As Object, ts As Object
    f = FreeFile
    Select Case Mode
        Case 1
            ReDim arr(0 To DATA_LINES - 1)
            Open m_DataPath For Input As #f
            Do Until EOF(f)
                Line Input #f, ln
                arr(n) = ln
                n = n + 1
            Loop
            Close #f
        Case 2
            Open m_DataPath For Input As #f
            s = Input$(LOF(f), f)
            Close #f
            arr = Split(s, vbCrLf)
            n = UBound(arr) + 1
        Case 3
            Open m_DataPath For Binary Access Read As #f
            s = Space$(LOF(f))
            Get #f, , s
            Close #f
            arr = Split(s, vbCrLf)
            n = UBound(arr) + 1
        Case 4
            Set fso = CreateObject("Scripting.FileSystemObject")
            Set ts = fso.OpenTextFile(m_DataPath, 1)
            s = ts.ReadAll
            ts.Close
            arr = Split(s, vbCrLf)
            n = UBound(arr) + 1
    End Select
    For i = 0 To n - 1
        acc = acc + Len(arr(i))
    Next i
    G4_File = n * 1000000# + acc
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
    ws.Name = "BENCH5_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

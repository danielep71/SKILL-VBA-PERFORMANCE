Attribute VB_Name = "M_BookBench6"
Option Explicit
'
' M_BookBench6 - Windows API calls from chapter 15 of the "VB6 tricks"
' review, rewritten for 64-bit Office and measured against plain VBA.
'
' Import into an empty macro-enabled workbook, save it first, then run
' BENCH6_RunAll (Alt+F8). It checks that no other Excel or GitHub runner job
' is busy, prints a FACTS section, times every group (1 warm-up + 5 measured
' runs, order alternated) and writes everything to the Immediate window and
' a new sheet. BENCH6_RunAllForce skips the busy check.
'
' The last group starts "cmd /c exit 3" 54 times (3 per run, 6 runs, 3 variants) in a hidden window.
'

#If VBA7 Then
    Private Type STARTUPINFOW
        cb As Long
        lpReserved As LongPtr
        lpDesktop As LongPtr
        lpTitle As LongPtr
        dwX As Long
        dwY As Long
        dwXSize As Long
        dwYSize As Long
        dwXCountChars As Long
        dwYCountChars As Long
        dwFillAttribute As Long
        dwFlags As Long
        wShowWindow As Integer
        cbReserved2 As Integer
        lpReserved2 As LongPtr
        hStdInput As LongPtr
        hStdOutput As LongPtr
        hStdError As LongPtr
    End Type
    Private Type PROCESS_INFORMATION
        hProcess As LongPtr
        hThread As LongPtr
        dwProcessId As Long
        dwThreadId As Long
    End Type
    Private Declare PtrSafe Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As LongPtr, _
        ByVal lpCommandLine As LongPtr, ByVal lpProcessAttributes As LongPtr, ByVal lpThreadAttributes As LongPtr, _
        ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As LongPtr, _
        ByVal lpCurrentDirectory As LongPtr, ByRef lpStartupInfo As STARTUPINFOW, _
        ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    #If Win64 Then
        Private Declare PtrSafe Function QpcLL Lib "kernel32" Alias "QueryPerformanceCounter" (ByRef lpCount As LongLong) As Long
    #End If
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByRef Destination As Any, ByRef Source As Any, ByVal Length As LongPtr)
    Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
    Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As LongPtr, _
        ByVal dwMilliseconds As Long) As Long
    Private Declare PtrSafe Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As LongPtr, _
        ByRef lpExitCode As Long) As Long
    Private Declare PtrSafe Function CloseHandle Lib "kernel32" (ByVal hObject As LongPtr) As Long
    Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As LongPtr) As Long
    Private Declare PtrSafe Function GetSystemDirectoryW Lib "kernel32" (ByVal lpBuffer As LongPtr, _
        ByVal uSize As Long) As Long
    Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As LongPtr) As LongPtr
    Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal hModule As LongPtr, _
        ByVal lpProcName As String) As LongPtr
    Private Declare PtrSafe Function FreeLibrary Lib "kernel32" (ByVal hLibModule As LongPtr) As Long
#Else
    Private Type STARTUPINFOW
        cb As Long
        lpReserved As Long
        lpDesktop As Long
        lpTitle As Long
        dwX As Long
        dwY As Long
        dwXSize As Long
        dwYSize As Long
        dwXCountChars As Long
        dwYCountChars As Long
        dwFillAttribute As Long
        dwFlags As Long
        wShowWindow As Integer
        cbReserved2 As Integer
        lpReserved2 As Long
        hStdInput As Long
        hStdOutput As Long
        hStdError As Long
    End Type
    Private Type PROCESS_INFORMATION
        hProcess As Long
        hThread As Long
        dwProcessId As Long
        dwThreadId As Long
    End Type
    Private Declare Function CreateProcessW Lib "kernel32" (ByVal lpApplicationName As Long, _
        ByVal lpCommandLine As Long, ByVal lpProcessAttributes As Long, ByVal lpThreadAttributes As Long, _
        ByVal bInheritHandles As Long, ByVal dwCreationFlags As Long, ByVal lpEnvironment As Long, _
        ByVal lpCurrentDirectory As Long, ByRef lpStartupInfo As STARTUPINFOW, _
        ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" _
        (ByRef Destination As Any, ByRef Source As Any, ByVal Length As Long)
    Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
    Private Declare Function WaitForSingleObject Lib "kernel32" (ByVal hHandle As Long, _
        ByVal dwMilliseconds As Long) As Long
    Private Declare Function GetExitCodeProcess Lib "kernel32" (ByVal hProcess As Long, _
        ByRef lpExitCode As Long) As Long
    Private Declare Function CloseHandle Lib "kernel32" (ByVal hObject As Long) As Long
    Private Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)
    Private Declare Function GetFileAttributesW Lib "kernel32" (ByVal lpFileName As Long) As Long
    Private Declare Function GetSystemDirectoryW Lib "kernel32" (ByVal lpBuffer As Long, _
        ByVal uSize As Long) As Long
    Private Declare Function LoadLibraryW Lib "kernel32" (ByVal lpLibFileName As Long) As Long
    Private Declare Function GetProcAddress Lib "kernel32" (ByVal hModule As Long, _
        ByVal lpProcName As String) As Long
    Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule As Long) As Long
#End If

#If Win64 Then
    Private Const PTR_SIZE As Long = 8
#Else
    Private Const PTR_SIZE As Long = 4
#End If

Private Const WAIT_TIMEOUT As Long = 258
Private Const STILL_ACTIVE As Long = &H103
Private Const CREATE_NO_WINDOW As Long = &H8000000

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 6
Private Const MAX_VARIANTS As Long = 4

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_Src() As Double
Private m_Big() As Double
Private m_Base() As Double
Private m_Cmd As String
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH6_RunAll()
    BENCH6_Run False
End Sub

Public Sub BENCH6_RunAllForce()
    BENCH6_Run True
End Sub

Private Sub BENCH6_Run(ByVal Force As Boolean)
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
    Say "M_BookBench6  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
Private Function IsProcedureAvailable(ByVal ProcedureName As String, ByVal DllName As String) As Boolean
    #If VBA7 Then
        Dim hMod As LongPtr, addr As LongPtr
    #Else
        Dim hMod As Long, addr As Long
    #End If
    hMod = LoadLibraryW(StrPtr(DllName))
    If hMod <> 0 Then
        addr = GetProcAddress(hMod, ProcedureName)
        FreeLibrary hMod
    End If
    IsProcedureAvailable = (addr <> 0)
End Function

Private Sub Facts()
    Dim r As Long, e As Long, buf As String, n As Long, sysDir As String
    Dim a(1 To 3) As Double, b(1 To 3) As Double

    Say ""
    Say "FACTS"

    ' p.288: Err.LastDllError after a failing call
    r = GetFileAttributesW(StrPtr("Z:\no\such\file.xyz"))
    e = Err.LastDllError
    Say "  GetFileAttributesW on a missing file: result " & r & " (-1 = failure);  Err.LastDllError = " & e & _
        "  (2 = file not found, 3 = path not found)"

    ' p.288: use the length the API returns
    buf = String$(260, vbNullChar)
    n = GetSystemDirectoryW(StrPtr(buf), Len(buf))
    If n > 0 And n < Len(buf) Then sysDir = Left$(buf, n)
    Say "  GetSystemDirectoryW: returned length " & n & " = Len(result) " & Len(sysDir) & _
        ";  same folder as Environ$(""windir"") & ""\System32"": " & _
        (StrComp(sysDir, Environ$("windir") & "\System32", vbTextCompare) = 0)

    ' p.289: is an API function available
    Say "  IsProcedureAvailable(""GetTickCount64"", ""kernel32""): " & IsProcedureAvailable("GetTickCount64", "kernel32") & _
        ";  (""NoSuchFunction"", ""kernel32""): " & IsProcedureAvailable("NoSuchFunction", "kernel32")

    ' p.308: CopyMemory with a zero length (the book says it crashes)
    a(1) = 1: a(2) = 2: a(3) = 3
    CopyMemory b(1), a(1), 0
    Say "  CopyMemory with Length = 0: returned normally, destination unchanged = " & (b(1) = 0)
    CopyMemory b(1), a(1), 3 * LenB(a(1))
    Say "  CopyMemory of 3 Doubles (3 * LenB = " & 3 * LenB(a(1)) & " bytes): b = " & b(1) & ", " & b(2) & ", " & b(3)
    Say "  Pointer size for string descriptors: " & PTR_SIZE & " bytes"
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH6_RunAllForce."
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
    Dim i As Long
    ReDim m_Src(1 To 1000000)
    For i = 1 To 1000000
        m_Src(i) = i * 0.5
    Next i
    ReDim m_Big(1 To 2000000)
    For i = 1 To 2000000
        m_Big(i) = i * 0.25
    Next i
    ReDim m_Base(1 To 100000)
    For i = 1 To 100000
        m_Base(i) = i * 2#
    Next i
    m_Cmd = Environ$("ComSpec") & " /c exit 3"

    DefineGroup 1, "cost of one call: VBA function against API (Declare)", 1000000, 1000000, True, _
        Array("VBA Private Function", "API GetCurrentProcessId", "API QueryPerformanceCounter (Currency)", _
              "API QueryPerformanceCounter (LongLong)")
    DefineGroup 2, "copy a whole array of 1,000,000 Doubles", 1, 1000000, True, _
        Array("b = a (VBA array assignment)", "For loop", "CopyMemory")
    DefineGroup 3, "copy 1,000,000 of 2,000,000 Doubles into another array", 1, 1000000, True, _
        Array("For loop", "CopyMemory")
    DefineGroup 4, "insert 500 values into a sorted array of 100,000 (shift the tail)", 500, 500, True, _
        Array("For loop shift", "CopyMemory shift (overlapping)")
    DefineGroup 5, "swap two 1,500-char strings", 1000000, 1000000, True, _
        Array("tmp = s1: s1 = s2: s2 = tmp", "swap two Long indices", "CopyMemory pointer swap (64-bit safe)")
    DefineGroup 6, "start cmd /c exit 3 and wait for its exit code", 3, 3, True, _
        Array("WScript.Shell.Run, wait = True", "CreateProcessW + WaitForSingleObject", _
              "CreateProcessW + book's Sleep 100 polling")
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
        Case 1: RunCase = G1_CallCost(m_N(g), v)
        Case 2: RunCase = G2_CopyAll(v)
        Case 3: RunCase = G3_CopySlice(v)
        Case 4: RunCase = G4_Insert(m_N(g), v)
        Case 5: RunCase = G5_Swap(m_N(g), v)
        Case 6: RunCase = G6_Wait(m_N(g), v)
    End Select
End Function

' ---------------------------------------------------------------------------
' G1 call cost
' ---------------------------------------------------------------------------
Private Function VbaConst() As Long
    VbaConst = 1
End Function

Private Function G1_CallCost(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, c As Currency, cnt As Long
    #If Win64 Then
        Dim ll As LongLong
    #End If
    Select Case Mode
        Case 1
            For i = 1 To n
                If VbaConst() <> 0 Then cnt = cnt + 1
            Next i
        Case 2
            For i = 1 To n
                If GetCurrentProcessId() <> 0 Then cnt = cnt + 1
            Next i
        Case 3
            For i = 1 To n
                If QueryPerformanceCounter(c) <> 0 Then cnt = cnt + 1
            Next i
        Case 4
            #If Win64 Then
                For i = 1 To n
                    If QpcLL(ll) <> 0 Then cnt = cnt + 1
                Next i
            #Else
                For i = 1 To n
                    If QueryPerformanceCounter(c) <> 0 Then cnt = cnt + 1
                Next i
            #End If
    End Select
    G1_CallCost = cnt
End Function

' ---------------------------------------------------------------------------
' G2 / G3 copying numeric arrays
' ---------------------------------------------------------------------------
Private Function G2_CopyAll(ByVal Mode As Long) As Double
    Dim i As Long, b() As Double
    Select Case Mode
        Case 1
            b = m_Src
        Case 2
            ReDim b(1 To 1000000)
            For i = 1 To 1000000
                b(i) = m_Src(i)
            Next i
        Case 3
            ReDim b(1 To 1000000)
            CopyMemory b(1), m_Src(1), 1000000 * LenB(m_Src(1))
    End Select
    G2_CopyAll = b(1) + b(500000) + b(1000000)
End Function

Private Function G3_CopySlice(ByVal Mode As Long) As Double
    Dim i As Long, b() As Double
    ReDim b(1 To 1000000)
    If Mode = 1 Then
        For i = 1 To 1000000
            b(i) = m_Big(i + 500000)
        Next i
    Else
        CopyMemory b(1), m_Big(500001), 1000000 * LenB(m_Big(1))
    End If
    G3_CopySlice = b(1) + b(500000) + b(1000000)
End Function

' ---------------------------------------------------------------------------
' G4 insertion into a sorted array
' ---------------------------------------------------------------------------
Private Function G4_Insert(ByVal n As Long, ByVal Mode As Long) As Double
    Dim a() As Double, cnt As Long, k As Long, i As Long, pos As Long, x As Double, acc As Double
    Dim lo As Long, hi As Long, md As Long
    ReDim a(1 To 100000 + n)
    For i = 1 To 100000
        a(i) = m_Base(i)
    Next i
    cnt = 100000
    For k = 1 To n
        x = ((k * 7919) Mod 199999) + 0.5
        lo = 1: hi = cnt
        Do While lo <= hi
            md = (lo + hi) \ 2
            If a(md) < x Then lo = md + 1 Else hi = md - 1
        Loop
        pos = lo
        If pos <= cnt Then
            If Mode = 1 Then
                For i = cnt To pos Step -1
                    a(i + 1) = a(i)
                Next i
            Else
                CopyMemory a(pos + 1), a(pos), (cnt - pos + 1) * LenB(a(1))
            End If
        End If
        a(pos) = x
        cnt = cnt + 1
    Next k
    For i = 1 To cnt
        acc = acc + a(i) * (i Mod 7)
    Next i
    G4_Insert = acc
End Function

' ---------------------------------------------------------------------------
' G5 swapping strings
' ---------------------------------------------------------------------------
Private Function G5_Swap(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, s(0 To 1) As String, tmp As String, idx(0 To 1) As Long, t As Long
    #If VBA7 Then
        Dim p As LongPtr
    #Else
        Dim p As Long
    #End If
    s(0) = String$(1500, "-")
    s(1) = String$(1500, "+")
    idx(0) = 0: idx(1) = 1
    Select Case Mode
        Case 1
            For i = 1 To n
                tmp = s(0): s(0) = s(1): s(1) = tmp
            Next i
            G5_Swap = Asc(s(0))
        Case 2
            For i = 1 To n
                t = idx(0): idx(0) = idx(1): idx(1) = t
            Next i
            G5_Swap = Asc(s(idx(0)))
        Case 3
            For i = 1 To n
                CopyMemory p, ByVal VarPtr(s(0)), PTR_SIZE
                CopyMemory ByVal VarPtr(s(0)), ByVal VarPtr(s(1)), PTR_SIZE
                CopyMemory ByVal VarPtr(s(1)), p, PTR_SIZE
            Next i
            G5_Swap = Asc(s(0))
    End Select
End Function

' ---------------------------------------------------------------------------
' G6 waiting for an external process
' ---------------------------------------------------------------------------
' Starts a command and returns its process and thread handles at once, so
' a process that ends immediately can still be waited on (Shell returns a
' PID only, and OpenProcess fails once that process has gone).
Private Function StartProcess(ByVal CommandLine As String, ByRef pi As PROCESS_INFORMATION) As Boolean
    Dim si As STARTUPINFOW, buf As String
    si.cb = LenB(si)
    buf = CommandLine & vbNullChar                 ' writable copy, as the API requires
    StartProcess = (CreateProcessW(0, StrPtr(buf), 0, 0, 0, CREATE_NO_WINDOW, 0, 0, si, pi) <> 0)
End Function

Private Function G6_Wait(ByVal n As Long, ByVal Mode As Long) As Double
    Dim k As Long, acc As Double, sh As Object, code As Long, pi As PROCESS_INFORMATION
    For k = 1 To n
        code = -1
        Select Case Mode
            Case 1
                If sh Is Nothing Then Set sh = CreateObject("WScript.Shell")
                code = sh.Run(m_Cmd, 0, True)
            Case 2
                If StartProcess(m_Cmd, pi) Then
                    Do While WaitForSingleObject(pi.hProcess, 50) = WAIT_TIMEOUT
                        DoEvents
                    Loop
                    GetExitCodeProcess pi.hProcess, code
                    CloseHandle pi.hThread
                    CloseHandle pi.hProcess
                End If
            Case 3
                If StartProcess(m_Cmd, pi) Then
                    Do
                        Sleep 100
                        DoEvents
                        GetExitCodeProcess pi.hProcess, code
                    Loop While code = STILL_ACTIVE
                    CloseHandle pi.hThread
                    CloseHandle pi.hProcess           ' the book omits closing its handle
                End If
        End Select
        acc = acc + code
    Next k
    G6_Wait = acc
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
    ws.Name = "BENCH6_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

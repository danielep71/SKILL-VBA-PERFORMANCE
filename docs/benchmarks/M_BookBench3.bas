Attribute VB_Name = "M_BookBench3"
Option Explicit
'
' M_BookBench3 - micro-benchmarks for chapter 3 (strings) of the
' "VB6 tricks" review.
'
' Import into an empty macro-enabled workbook, then run BENCH3_RunAll
' (Alt+F8). It checks that no other Excel or GitHub runner job is busy,
' prints a FACTS section (number parsing, Null, Like, RegExp availability),
' then times every group (1 warm-up + 5 measured runs, order alternated) and
' writes everything to the Immediate window and a new sheet.
' BENCH3_RunAllForce skips the busy check.
'
' Groups marked "compare" check that all variants return the same checksum.
' Groups whose variants are expected to differ print each checksum instead.
' RegExp groups use late-bound VBScript.RegExp; if it cannot be created,
' only the non-RegExp variants run.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 11
Private Const MAX_VARIANTS As Long = 4

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_HasRegExp As Boolean
Private m_Re As Object
Private m_Text10K As String
Private m_Text100K As String
Private m_Text1M As String
Private m_Mixed(0 To 999) As String
Private m_Numbers(0 To 999) As String
Private m_Ids(0 To 999) As String
Private m_Months As Variant
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH3_RunAll()
    BENCH3_Run False
End Sub

Public Sub BENCH3_RunAllForce()
    BENCH3_Run True
End Sub

Private Sub BENCH3_Run(ByVal Force As Boolean)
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
    Say "M_BookBench3  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build & _
        "  " & Bitness() & "  " & Application.OperatingSystem
    Say "Locale: decimal '" & Application.International(xlDecimalSeparator) & _
        "', thousands '" & Application.International(xlThousandsSeparator) & "'"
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
Private Sub Facts()
    Say ""
    Say "FACTS"
    Say "  CDbl(""1.5"") = " & TryCDbl("1.5") & ";  CDbl(""1,5"") = " & TryCDbl("1,5") & _
        ";  CDbl(""1.000,5"") = " & TryCDbl("1.000,5") & ";  Val(""1,5"") = " & Val("1,5") & _
        ";  Val(""1.5"") = " & Val("1.5")
    Say "  IsNumeric: ""1e5"" " & IsNumeric("1e5") & ";  ""1.000,5"" " & IsNumeric("1.000,5") & _
        ";  "" 42 "" " & IsNumeric(" 42 ") & ";  ""&H10"" " & IsNumeric("&H10") & _
        ";  ""(5)"" " & IsNumeric("(5)") & ";  ""5-"" " & IsNumeric("5-") & _
        ";  ChrW(8364) & ""5"" " & IsNumeric(ChrW(8364) & "5")
    Say "  Left(Null, 1) " & TryLeftNull(False) & ";  Left$(Null, 1) " & TryLeftNull(True)
    Say "  ""a123"" Like ""[A-Z]###"" = " & ("a123" Like "[A-Z]###") & _
        "  (Option Compare Binary: Like is case-sensitive)"
    Say "  Accented letter " & ChrW(224) & ": UCase$ = LCase$ is " & (UCase$(ChrW(224)) = LCase$(ChrW(224))) & _
        ";  Like ""*[A-Za-z]*"" is " & (ChrW(224) Like "*[A-Za-z]*")
    Say "  VBScript.RegExp available: " & m_HasRegExp
End Sub

Private Function TryCDbl(ByVal s As String) As String
    On Error GoTo Fail
    TryCDbl = CStr(CDbl(s))
    Exit Function
Fail:
    TryCDbl = "error " & Err.Number
End Function

Private Function TryLeftNull(ByVal Dollar As Boolean) As String
    Dim v As Variant, r As Variant
    v = Null
    On Error GoTo Fail
    If Dollar Then r = Left$(v, 1) Else r = Left(v, 1)
    If IsNull(r) Then TryLeftNull = "= Null" Else TryLeftNull = "= '" & r & "'"
    Exit Function
Fail:
    TryLeftNull = "-> error " & Err.Number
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH3_RunAllForce."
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
    Dim i As Long, words As Variant, parts() As String, n As Long

    ' RegExp (late bound)
    On Error Resume Next
    Set m_Re = CreateObject("VBScript.RegExp")
    m_HasRegExp = (Err.Number = 0) And Not (m_Re Is Nothing)
    Err.Clear
    On Error GoTo 0

    ' texts: words with month names sprinkled in
    m_Months = Array("january", "february", "march", "april", "may", "june", _
                     "july", "august", "september", "october", "november", "december")
    words = Array("alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta")
    n = 20000
    ReDim parts(1 To n)
    For i = 1 To n
        If i Mod 7 = 0 Then
            parts(i) = m_Months(i Mod 12)
        Else
            parts(i) = words(i Mod 8)
        End If
    Next i
    m_Text100K = Left$(Join(parts, " "), 100000)
    m_Text10K = Left$(m_Text100K, 10000)
    m_Text1M = Replace(Space$(10), " ", m_Text100K)

    For i = 0 To 999
        Select Case i Mod 4
            Case 0: m_Mixed(i) = CStr(100000 + i * 37)
            Case 1: m_Mixed(i) = "ID" & CStr(i)
            Case 2: m_Mixed(i) = CStr(i) & "-" & CStr(i * 3)
            Case 3: m_Mixed(i) = "x" & CStr(i)
        End Select
        Select Case i Mod 7
            Case 0: m_Numbers(i) = CStr(10000000 + i)
            Case 1: m_Numbers(i) = "1234a" & CStr(i)
            Case 2: m_Numbers(i) = "-12.5"
            Case 3: m_Numbers(i) = "1e5"
            Case 4: m_Numbers(i) = "1.000,5"
            Case 5: m_Numbers(i) = " 42"
            Case 6: m_Numbers(i) = CStr(i)
        End Select
        Select Case i Mod 5
            Case 0: m_Ids(i) = Chr$(65 + i Mod 26) & Format$(i Mod 1000, "000")
            Case 1: m_Ids(i) = LCase$(Chr$(65 + i Mod 26)) & Format$(i Mod 1000, "000")
            Case 2: m_Ids(i) = "AB" & Format$(i Mod 100, "00")
            Case 3: m_Ids(i) = Chr$(65 + i Mod 26) & Format$(i Mod 10000, "0000")
            Case 4: m_Ids(i) = "Z999"
        End Select
    Next i

    DefineGroup 1, "C3-1 Variant string functions against $ versions", 1000000, 1000000, True, _
        Array("Len(Trim(UCase(Left(s, 9))))", "Len(Trim$(UCase$(Left$(s, 9))))")
    DefineGroup 2, "C3-5 count ""beta"" in a 10 KB text", 1000, 1000, True, _
        Array("InStr loop", "(Len - Len(Replace(s, x, """"))) \ Len(x)", _
              "Len(Replace(s, x, x & ""*"")) - Len  (book)")
    DefineGroup 3, "C3-8 string has no letter A-Z, a-z", 1000000, 1000000, True, _
        Array("UCase$(t) = LCase$(t)  (book)", "Not t Like ""*[A-Za-z]*""", "AscW loop")
    DefineGroup 4, "C3-9 build a string of 10,000 numbers", 10000, 10000, True, _
        Array("s = s & CStr(i)", "Mid$ into a doubling buffer", "Join of a String array")
    DefineGroup 5, "C3-9 build a string of 30,000 numbers", 30000, 30000, True, _
        Array("s = s & CStr(i)", "Mid$ into a doubling buffer", "Join of a String array")
    DefineGroup 6, "C3-10 validate digits-only text", 1000000, 1000000, False, _
        Array("Len > 0 And Not t Like ""*[!0-9]*""", "AscW loop", "IsNumeric(t)  (other meaning)")
    DefineGroup 7, "C3-14 array of 100,000 strings of 30 chars", 100000, 100000, True, _
        Array("String: ReDim, fill, read, Erase", "String * 30: ReDim, read, Erase", _
              "String * 30: ReDim, fill, read, Erase")
    If m_HasRegExp Then
        DefineGroup 8, "C3-15 ID is one letter and three digits", 100000, 100000, True, _
            Array("t Like ""[A-Z]###""", "RegExp.Test, created once", "RegExp created per call")
        DefineGroup 9, "C3-18 count 12 month names in 100 KB", 20, 20, True, _
            Array("12 InStr loops", "one RegExp.Execute")
    Else
        DefineGroup 8, "C3-15 ID is one letter and three digits (no RegExp)", 100000, 100000, True, _
            Array("t Like ""[A-Z]###""")
        DefineGroup 9, "C3-18 count 12 month names in 100 KB (no RegExp)", 20, 20, True, _
            Array("12 InStr loops")
    End If
    DefineGroup 10, "C3-17 count spaces in a 1,000,000-char text", 5, 5000000, True, _
        Array("Mid$ loop", "Byte array, step 2", "InStr loop", "Len - Len(Replace(s, "" "", """"))")
    DefineGroup 11, "C3-19 swap two 1,500-char strings", 1000000, 1000000, True, _
        Array("tmp = s1: s1 = s2: s2 = tmp", "swap two Long indices")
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
    Dim n As Long
    n = m_N(g)
    Select Case g
        Case 1: RunCase = G1_Dollar(n, v)
        Case 2: RunCase = G2_Count(n, v)
        Case 3: RunCase = G3_NoLetter(n, v)
        Case 4, 5: RunCase = G4_Build(n, v)
        Case 6: RunCase = G6_Digits(n, v)
        Case 7: RunCase = G7_Fixed(n, v)
        Case 8: RunCase = G8_Id(n, v)
        Case 9: RunCase = G9_Months(n, v)
        Case 10: RunCase = G10_Spaces(n, v)
        Case 11: RunCase = G11_Swap(n, v)
    End Select
End Function

Private Function G1_Dollar(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, s As String, acc As Double
    s = "  Hello World, again  "
    If Mode = 1 Then
        For i = 1 To n
            acc = acc + Len(Trim(UCase(Left(s, 9))))
        Next i
    Else
        For i = 1 To n
            acc = acc + Len(Trim$(UCase$(Left$(s, 9))))
        Next i
    End If
    G1_Dollar = acc
End Function

Private Function G2_Count(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, p As Long, c As Long, acc As Double, x As String
    x = "beta"
    For i = 1 To n
        Select Case Mode
            Case 1
                c = 0
                p = InStr(1, m_Text10K, x, vbBinaryCompare)
                Do While p > 0
                    c = c + 1
                    p = InStr(p + Len(x), m_Text10K, x, vbBinaryCompare)
                Loop
            Case 2
                c = (Len(m_Text10K) - Len(Replace(m_Text10K, x, vbNullString))) \ Len(x)
            Case 3
                c = Len(Replace(m_Text10K, x, x & "*")) - Len(m_Text10K)
        End Select
        acc = acc + c
    Next i
    G2_Count = acc
End Function

Private Function HasLetterLoop(ByRef t As String) As Boolean
    Dim j As Long, ch As Long
    For j = 1 To Len(t)
        ch = AscW(Mid$(t, j, 1))
        If (ch >= 65 And ch <= 90) Or (ch >= 97 And ch <= 122) Then
            HasLetterLoop = True
            Exit Function
        End If
    Next j
End Function

Private Function G3_NoLetter(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, t As String, hits As Long, ok As Boolean
    For i = 1 To n
        t = m_Mixed(i Mod 1000)
        Select Case Mode
            Case 1: ok = (UCase$(t) = LCase$(t))
            Case 2: ok = Not (t Like "*[A-Za-z]*")
            Case 3: ok = Not HasLetterLoop(t)
        End Select
        If ok Then hits = hits + 1
    Next i
    G3_NoLetter = hits
End Function

Private Function G4_Build(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, s As String, buf As String, cap As Long, pos As Long, piece As String
    Dim parts() As String
    Select Case Mode
        Case 1
            For i = 1 To n
                s = s & CStr(i)
            Next i
        Case 2
            cap = 1024
            buf = Space$(cap)
            pos = 1
            For i = 1 To n
                piece = CStr(i)
                Do While pos + Len(piece) - 1 > cap
                    buf = buf & Space$(cap)
                    cap = cap * 2
                Loop
                Mid$(buf, pos, Len(piece)) = piece
                pos = pos + Len(piece)
            Next i
            s = Left$(buf, pos - 1)
        Case 3
            ReDim parts(1 To n)
            For i = 1 To n
                parts(i) = CStr(i)
            Next i
            s = Join(parts, vbNullString)
    End Select
    G4_Build = Len(s) + Asc(Right$(s, 1))
End Function

Private Function DigitsLoop(ByRef t As String) As Boolean
    Dim j As Long, ch As Long
    If Len(t) = 0 Then Exit Function
    For j = 1 To Len(t)
        ch = AscW(Mid$(t, j, 1))
        If ch < 48 Or ch > 57 Then Exit Function
    Next j
    DigitsLoop = True
End Function

Private Function G6_Digits(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, t As String, hits As Long, ok As Boolean
    For i = 1 To n
        t = m_Numbers(i Mod 1000)
        Select Case Mode
            Case 1: ok = (Len(t) > 0) And Not (t Like "*[!0-9]*")
            Case 2: ok = DigitsLoop(t)
            Case 3: ok = IsNumeric(t)
        End Select
        If ok Then hits = hits + 1
    Next i
    G6_Digits = hits
End Function

Private Function G7_Fixed(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, acc As Double
    Dim a() As String
    Dim b() As String * 30
    Select Case Mode
        Case 1
            ReDim a(1 To n)
            For i = 1 To n
                a(i) = Space$(30)
            Next i
            For i = 1 To n
                acc = acc + Len(a(i))
            Next i
            Erase a
        Case 2
            ReDim b(1 To n)
            For i = 1 To n
                acc = acc + Len(b(i))
            Next i
            Erase b
        Case 3
            ReDim b(1 To n)
            For i = 1 To n
                b(i) = Space$(30)
            Next i
            For i = 1 To n
                acc = acc + Len(b(i))
            Next i
            Erase b
    End Select
    G7_Fixed = acc
End Function

Private Function G8_Id(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, t As String, hits As Long, ok As Boolean, re As Object
    If Mode = 2 Then
        m_Re.Pattern = "^[A-Z]\d{3}$"
        m_Re.IgnoreCase = False
        m_Re.Global = False
    End If
    For i = 1 To n
        t = m_Ids(i Mod 1000)
        Select Case Mode
            Case 1
                ok = (t Like "[A-Z]###")
            Case 2
                ok = m_Re.Test(t)
            Case 3
                Set re = CreateObject("VBScript.RegExp")
                re.Pattern = "^[A-Z]\d{3}$"
                re.IgnoreCase = False
                ok = re.Test(t)
        End Select
        If ok Then hits = hits + 1
    Next i
    G8_Id = hits
End Function

Private Function G9_Months(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, k As Long, p As Long, c As Long, acc As Double, w As String
    If Mode = 2 Then
        m_Re.Pattern = Join(m_Months, "|")
        m_Re.IgnoreCase = False
        m_Re.Global = True
    End If
    For i = 1 To n
        c = 0
        If Mode = 1 Then
            For k = 0 To 11
                w = m_Months(k)
                p = InStr(1, m_Text100K, w, vbBinaryCompare)
                Do While p > 0
                    c = c + 1
                    p = InStr(p + Len(w), m_Text100K, w, vbBinaryCompare)
                Loop
            Next k
        Else
            c = m_Re.Execute(m_Text100K).Count
        End If
        acc = acc + c
    Next i
    G9_Months = acc
End Function

Private Function G10_Spaces(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, j As Long, c As Long, p As Long, acc As Double, b() As Byte
    For i = 1 To n
        c = 0
        Select Case Mode
            Case 1
                For j = 1 To Len(m_Text1M)
                    If Mid$(m_Text1M, j, 1) = " " Then c = c + 1
                Next j
            Case 2
                b = m_Text1M
                For j = 0 To UBound(b) Step 2
                    If b(j) = 32 Then
                        If b(j + 1) = 0 Then c = c + 1
                    End If
                Next j
            Case 3
                p = InStr(1, m_Text1M, " ", vbBinaryCompare)
                Do While p > 0
                    c = c + 1
                    p = InStr(p + 1, m_Text1M, " ", vbBinaryCompare)
                Loop
            Case 4
                c = Len(m_Text1M) - Len(Replace(m_Text1M, " ", vbNullString))
        End Select
        acc = acc + c
    Next i
    G10_Spaces = acc
End Function

Private Function G11_Swap(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, s(0 To 1) As String, tmp As String, idx(0 To 1) As Long, t As Long
    s(0) = String$(1500, "-")
    s(1) = String$(1500, "+")
    idx(0) = 0: idx(1) = 1
    If Mode = 1 Then
        For i = 1 To n
            tmp = s(0): s(0) = s(1): s(1) = tmp
        Next i
        G11_Swap = Asc(s(0))
    Else
        For i = 1 To n
            t = idx(0): idx(0) = idx(1): idx(1) = t
        Next i
        G11_Swap = Asc(s(idx(0)))
    End If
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
    ws.Name = "BENCH3_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

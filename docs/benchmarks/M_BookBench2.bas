Attribute VB_Name = "M_BookBench2"
Option Explicit
'
' M_BookBench2 - micro-benchmarks for chapter 2 (numbers and dates) of the
' "VB6 tricks" review.
'
' Import into an empty macro-enabled workbook, then run BENCH2_RunAll
' (Alt+F8). It checks that no other Excel or GitHub runner job is busy,
' prints a FACTS section (rounding, division, IsDate, separators, timer
' resolution), then times every group (1 warm-up + 5 measured runs, order
' alternated) and writes everything to the Immediate window and a new sheet.
' BENCH2_RunAllForce skips the busy check.
'
' Groups marked "compare" check that all variants return the same checksum.
' Groups whose variants are expected to differ print each checksum instead.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Function timeGetTime Lib "winmm.dll" () As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare Function timeGetTime Lib "winmm.dll" () As Long
#End If

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 11
Private Const MAX_VARIANTS As Long = 5

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_Pow2(0 To 31) As Double
Private m_Base As Date
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH2_RunAll()
    BENCH2_Run False
End Sub

Public Sub BENCH2_RunAllForce()
    BENCH2_Run True
End Sub

Private Sub BENCH2_Run(ByVal Force As Boolean)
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
    Say "M_BookBench2  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build & _
        "  " & Bitness() & "  " & Application.OperatingSystem
    Say "Locale: date separator '" & Application.International(xlDateSeparator) & _
        "', decimal '" & Application.International(xlDecimalSeparator) & _
        "', date order " & Application.International(xlDateOrder) & " (0=MDY 1=DMY 2=YMD)"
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
        Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 11) & _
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
                PadL(Format$(med(v) / m_N(g) * 1000000000#, "0.0"), 11) & _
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
    Dim i As Long, r As Double, t As Long, a As Double, b As Double, c As Double
    Dim j As Long, worst1 As Double, worst2 As Double

    Say ""
    Say "FACTS"
    Say "  TypeName(1 / 3) = " & TypeName(1 / 3) & ";  1 / 3 = " & CStr(1 / 3)
    Say "  CLng(7 / 2) = " & CLng(7 / 2) & ";  CLng(5 / 2) = " & CLng(5 / 2) & _
        ";  7 \ 2 = " & (7 \ 2) & ";  -7 \ 2 = " & (-7 \ 2) & ";  Int(-7 / 2) = " & Int(-7 / 2)
    Say "  CLng(2.5) = " & CLng(2.5) & ";  CLng(3.5) = " & CLng(3.5) & _
        ";  Round(2.5) = " & Round(2.5) & ";  Round(-2.5) = " & Round(-2.5) & _
        ";  Round(0.5) = " & Round(0.5)
    Say "  Round(2.675, 2) = " & Round(2.675, 2) & _
        ";  WorksheetFunction.Round(2.675, 2) = " & Application.WorksheetFunction.Round(2.675, 2) & _
        ";  WorksheetFunction.Round(2.5, 0) = " & Application.WorksheetFunction.Round(2.5, 0)
    Say "  HalfAwayDbl(2.675, 2) = " & HalfAwayDbl(2.675, 100#) & _
        ";  HalfAwayDec(2.675, 2) = " & HalfAwayDec(2.675, 100#) & _
        ";  HalfAwayDec(-2.5, 0) = " & HalfAwayDec(-2.5, 1#)
    Say "  IsDate(""2/29/2023"") = " & IsDate("2/29/2023") & _
        ";  IsDate(""2/29/2024"") = " & IsDate("2/29/2024") & _
        ";  IsDate(""2/29/1900"") = " & IsDate("2/29/1900") & _
        ";  IsDate(""29/2/2023"") = " & IsDate("29/2/2023")
    Say "  DateSerial(3600, 2, 29) = " & Format$(DateSerial(3600, 2, 29), "yyyy-mm-dd") & _
        "  (3600 is a Gregorian leap year)"
    Say "  Format$(1 Aug 2001, ""dd/mm/yyyy"") = " & Format$(DateSerial(2001, 8, 1), "dd/mm/yyyy") & _
        ";  with ""dd\/mm\/yyyy"" = " & Format$(DateSerial(2001, 8, 1), "dd\/mm\/yyyy")
    Say "  (1E18 + 1 = 1E18) = " & (1E+18 + 1 = 1E+18) & _
        ";  CDbl(0.1 + 0.2 = 0.3) = " & (0.1 + 0.2 = 0.3)

    ' discount factor: max relative difference of two alternatives against ^
    For i = 0 To 99
        r = 0.03 + i / 10000#
        For t = 1 To 30
            a = (1# + r) ^ t
            b = Exp(t * Log(1# + r))
            c = 1#
            For j = 1 To t
                c = c * (1# + r)
            Next j
            If Abs(b / a - 1#) > worst1 Then worst1 = Abs(b / a - 1#)
            If Abs(c / a - 1#) > worst2 Then worst2 = Abs(c / a - 1#)
        Next t
    Next i
    Say "  (1+r)^t, r 3%-4%, t 1-30: max relative diff Exp(t*Log(1+r)) = " & _
        Format$(worst1, "0.0E+00") & ";  repeated multiply = " & Format$(worst2, "0.0E+00")
    TimerSteps
End Sub

Private Sub TimerSteps()
    Dim freq As Currency, t0 As Currency, t1 As Currency
    Dim i As Long, s0 As Single, s1 As Single, g0 As Long, g1 As Long
    Dim minT As Double, minG As Double, minQ As Double, d As Double

    QueryPerformanceFrequency freq
    minT = 1E+30: minG = 1E+30: minQ = 1E+30
    ' Timer: smallest observed step over 10 changes
    s0 = Timer
    For i = 1 To 10
        Do
            s1 = Timer
        Loop While s1 = s0
        d = s1 - s0
        If d > 0 And d < minT Then minT = d
        s0 = s1
    Next i
    ' timeGetTime
    g0 = timeGetTime
    For i = 1 To 10
        Do
            g1 = timeGetTime
        Loop While g1 = g0
        d = (g1 - g0) / 1000#
        If d > 0 And d < minG Then minG = d
        g0 = g1
    Next i
    ' QueryPerformanceCounter
    QueryPerformanceCounter t0
    For i = 1 To 10
        Do
            QueryPerformanceCounter t1
        Loop While t1 = t0
        d = (t1 - t0) / freq
        If d > 0 And d < minQ Then minQ = d
        t0 = t1
    Next i
    Say "  Smallest observed step: Timer " & Format$(minT * 1000, "0.000") & " ms;  timeGetTime " & _
        Format$(minG * 1000, "0.000") & " ms;  QueryPerformanceCounter " & _
        Format$(minQ * 1000000, "0.000") & " us (frequency " & Format$(freq * 10000@, "#,##0") & " Hz)"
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH2_RunAllForce."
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
' Groups
' ---------------------------------------------------------------------------
Private Sub Setup()
    Dim i As Long
    m_Base = DateSerial(2020, 1, 1)
    For i = 0 To 31
        m_Pow2(i) = 2# ^ i
    Next i

    DefineGroup 1, "C2-1 integer division (exact quotients)", 5000000, True, _
        Array("q = a / b  (Long)", "q = a \ b", "q = Int(a / b)")
    DefineGroup 2, "C2-2 compare two whole dates", 1000000, True, _
        Array("d1 = d2", "Int(d1) = Int(d2)", "Abs(d1 - d2) < 1E-10", "DateDiff(""d"", d1, d2) = 0")
    DefineGroup 3, "C2-5 days in a month", 1000000, True, _
        Array("DateDiff of two DateSerial (book)", "Day(DateSerial(y, m + 1, 0))", _
              "Select Case + Mod leap rule")
    DefineGroup 4, "C2-7 days to the end of the year", 1000000, True, _
        Array("DateDiff(""d"", d, DateSerial(y, 12, 31))", "DateSerial(y, 12, 31) - d")
    DefineGroup 5, "C2-8 leap year", 1000000, True, _
        Array("IsDate(""2/29/"" & y)", "DateSerial(y,2,29) <> DateSerial(y,3,1)", _
              "Day(DateSerial(y, 3, 0)) = 29", "Mod 4 / 100 / 400")
    DefineGroup 6, "C2-12 key from a date", 1000000, False, _
        Array("Format$(d, ""yyyy-mm-dd"")", "Replace(Format$(d, ""mm_dd_yyyy""), ...)", _
              "CStr(CLng(d))")
    DefineGroup 7, "C2-13 round to 2 decimals", 200000, False, _
        Array("VBA Round(x, 2)  (banker's)", "WorksheetFunction.Round(x, 2)", _
              "half away, Double", "half away, CDec")
    DefineGroup 8, "C2-14 power of two", 1000000, True, _
        Array("2 ^ n", "table lookup")
    DefineGroup 9, "C2-14 discount factor (1 + r) ^ t", 1000000, False, _
        Array("(1 + r) ^ t", "Exp(t * Log(1 + r))", "repeated multiply")
    DefineGroup 10, "C2-19 year of a date", 1000000, True, _
        Array("Year(d)", "DatePart(""yyyy"", d)")
    DefineGroup 11, "C2-19 weekday of a date", 1000000, True, _
        Array("Weekday(d, vbMonday)", "DatePart(""w"", d, vbMonday)")
End Sub

Private Sub DefineGroup(ByVal g As Long, ByVal GroupName As String, ByVal n As Long, _
                        ByVal DoCompare As Boolean, ByVal Labels As Variant)
    Dim i As Long
    m_Name(g) = GroupName
    m_N(g) = n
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
        Case 1: RunCase = G1_Divide(n, v)
        Case 2: RunCase = G2_DateCompare(n, v)
        Case 3: RunCase = G3_DaysInMonth(n, v)
        Case 4: RunCase = G4_DaysToYearEnd(n, v)
        Case 5: RunCase = G5_Leap(n, v)
        Case 6: RunCase = G6_DateKey(n, v)
        Case 7: RunCase = G7_Round(n, v)
        Case 8: RunCase = G8_Pow2(n, v)
        Case 9: RunCase = G9_Discount(n, v)
        Case 10: RunCase = G10_Year(n, v)
        Case 11: RunCase = G11_Weekday(n, v)
    End Select
End Function

Private Function G1_Divide(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, a As Long, b As Long, q As Long, acc As Double
    b = 7
    Select Case Mode
        Case 1
            For i = 1 To n
                a = (i Mod 1000) * 7
                q = a / b
                acc = acc + q
            Next i
        Case 2
            For i = 1 To n
                a = (i Mod 1000) * 7
                q = a \ b
                acc = acc + q
            Next i
        Case 3
            For i = 1 To n
                a = (i Mod 1000) * 7
                q = Int(a / b)
                acc = acc + q
            Next i
    End Select
    G1_Divide = acc
End Function

Private Function G2_DateCompare(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, d1 As Date, d2 As Date, hits As Long
    Select Case Mode
        Case 1
            For i = 1 To n
                d1 = m_Base + (i Mod 1000): d2 = m_Base + (i Mod 997)
                If d1 = d2 Then hits = hits + 1
            Next i
        Case 2
            For i = 1 To n
                d1 = m_Base + (i Mod 1000): d2 = m_Base + (i Mod 997)
                If Int(d1) = Int(d2) Then hits = hits + 1
            Next i
        Case 3
            For i = 1 To n
                d1 = m_Base + (i Mod 1000): d2 = m_Base + (i Mod 997)
                If Abs(d1 - d2) < 0.0000000001 Then hits = hits + 1
            Next i
        Case 4
            For i = 1 To n
                d1 = m_Base + (i Mod 1000): d2 = m_Base + (i Mod 997)
                If DateDiff("d", d1, d2) = 0 Then hits = hits + 1
            Next i
    End Select
    G2_DateCompare = hits
End Function

Private Function IsLeapMod(ByVal y As Long) As Boolean
    IsLeapMod = ((y Mod 4 = 0) And ((y Mod 100 <> 0) Or (y Mod 400 = 0)))
End Function

Private Function G3_DaysInMonth(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, y As Long, m As Long, dm As Long, acc As Double
    For i = 1 To n
        y = 1901 + (i Mod 200): m = 1 + (i Mod 12)
        Select Case Mode
            Case 1
                dm = DateDiff("d", DateSerial(y, m, 1), DateSerial(y, m + 1, 1))
            Case 2
                dm = Day(DateSerial(y, m + 1, 0))
            Case 3
                Select Case m
                    Case 1, 3, 5, 7, 8, 10, 12: dm = 31
                    Case 4, 6, 9, 11: dm = 30
                    Case Else
                        If IsLeapMod(y) Then dm = 29 Else dm = 28
                End Select
        End Select
        acc = acc + dm
    Next i
    G3_DaysInMonth = acc
End Function

Private Function G4_DaysToYearEnd(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, d As Date, k As Long, acc As Double
    For i = 1 To n
        d = m_Base + (i Mod 3650)
        If Mode = 1 Then
            k = DateDiff("d", d, DateSerial(Year(d), 12, 31))
        Else
            k = CLng(DateSerial(Year(d), 12, 31) - d)
        End If
        acc = acc + k
    Next i
    G4_DaysToYearEnd = acc
End Function

Private Function G5_Leap(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, y As Long, leap As Boolean, hits As Long
    For i = 1 To n
        y = 1901 + (i Mod 300)
        Select Case Mode
            Case 1: leap = IsDate("2/29/" & CStr(y))
            Case 2: leap = (DateSerial(y, 2, 29) <> DateSerial(y, 3, 1))
            Case 3: leap = (Day(DateSerial(y, 3, 0)) = 29)
            Case 4: leap = IsLeapMod(y)
        End Select
        If leap Then hits = hits + 1
    Next i
    G5_Leap = hits
End Function

Private Function G6_DateKey(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, d As Date, s As String, acc As Double
    For i = 1 To n
        d = m_Base + (i Mod 3650)
        Select Case Mode
            Case 1: s = Format$(d, "yyyy-mm-dd")
            Case 2: s = Replace(Format$(d, "mm_dd_yyyy"), "_", "/")
            Case 3: s = CStr(CLng(d))
        End Select
        acc = acc + Len(s)
    Next i
    G6_DateKey = acc
End Function

Private Function HalfAwayDbl(ByVal x As Double, ByVal f As Double) As Double
    HalfAwayDbl = Sgn(x) * Int(Abs(x) * f + 0.5) / f
End Function

Private Function HalfAwayDec(ByVal x As Double, ByVal f As Double) As Double
    HalfAwayDec = CDbl(Sgn(x) * Int(CDec(Abs(x)) * f + 0.5) / f)
End Function

Private Function G7_Round(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, x As Double, acc As Double, wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    For i = 1 To n
        x = (i Mod 100000) / 1000#
        Select Case Mode
            Case 1: acc = acc + Round(x, 2)
            Case 2: acc = acc + wf.Round(x, 2)
            Case 3: acc = acc + HalfAwayDbl(x, 100#)
            Case 4: acc = acc + HalfAwayDec(x, 100#)
        End Select
    Next i
    G7_Round = acc
End Function

Private Function G8_Pow2(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, e As Long, acc As Double
    For i = 1 To n
        e = i Mod 31
        If Mode = 1 Then acc = acc + 2# ^ e Else acc = acc + m_Pow2(e)
    Next i
    G8_Pow2 = acc
End Function

Private Function G9_Discount(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, j As Long, t As Long, r As Double, f As Double, acc As Double
    For i = 1 To n
        r = 0.03 + (i Mod 100) / 10000#
        t = 1 + (i Mod 30)
        Select Case Mode
            Case 1
                f = (1# + r) ^ t
            Case 2
                f = Exp(t * Log(1# + r))
            Case 3
                f = 1#
                For j = 1 To t
                    f = f * (1# + r)
                Next j
        End Select
        acc = acc + 1# / f
    Next i
    G9_Discount = acc
End Function

Private Function G10_Year(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, d As Date, acc As Double
    For i = 1 To n
        d = m_Base + (i Mod 3650)
        If Mode = 1 Then acc = acc + Year(d) Else acc = acc + DatePart("yyyy", d)
    Next i
    G10_Year = acc
End Function

Private Function G11_Weekday(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, d As Date, acc As Double
    For i = 1 To n
        d = m_Base + (i Mod 3650)
        If Mode = 1 Then acc = acc + Weekday(d, vbMonday) Else acc = acc + DatePart("w", d, vbMonday)
    Next i
    G11_Weekday = acc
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
    ws.Name = "BENCH2_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

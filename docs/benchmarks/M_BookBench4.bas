Attribute VB_Name = "M_BookBench4"
Option Explicit
'
' M_BookBench4 - micro-benchmarks for chapter 4 (arrays and collections) of
' the "VB6 tricks" review.
'
' Import into an empty macro-enabled workbook, then run BENCH4_RunAll
' (Alt+F8). It checks that no other Excel or GitHub runner job is busy,
' prints a FACTS section, then times every group (1 warm-up + 5 measured
' runs, order alternated) and writes everything to the Immediate window and
' a new sheet. BENCH4_RunAllForce skips the busy check. Expect 2-4 minutes.
'
' Every group checks that all its variants return the same checksum.
' Scripting.Dictionary is late bound. WorksheetFunction.Sort is used only
' when this Excel has it.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Sub RtlZeroMemory Lib "kernel32" (ByRef Destination As Any, ByVal Length As LongPtr)
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare Sub RtlZeroMemory Lib "kernel32" (ByRef Destination As Any, ByVal Length As Long)
#End If

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 13
Private Const MAX_VARIANTS As Long = 4
Private Const HASH_M As Long = 262147          ' prime, > 2 x keys

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_HasSort As Boolean
Private m_Avg As Double
Private m_DupData() As Long
Private m_Dbl() As Double
Private m_Var() As Variant
Private m_Col20K As Collection
Private m_Strs() As String
Private m_Probe() As String
Private m_Grid As Variant
Private m_Rand() As Double
Private m_Dates() As Long
Private m_Sorted() As Long
Private m_Keys() As String
Private m_LookProbe() As String
Private m_Dict As Object
Private m_KeyCol As Collection
Private m_Hash() As Long
Private m_Zero() As Double
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH4_RunAll()
    BENCH4_Run False
End Sub

Public Sub BENCH4_RunAllForce()
    BENCH4_Run True
End Sub

Private Sub BENCH4_Run(ByVal Force As Boolean)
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
    Say "M_BookBench4  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
' FACTS
' ---------------------------------------------------------------------------
Private Sub Facts()
    Dim a() As Double, v As Variant
    Say ""
    Say "FACTS"
    Say "  WorksheetFunction.Sort available: " & m_HasSort
    ReDim a(1 To 3)
    v = a
    Say "  TypeName of a Double() held in a Variant: " & TypeName(v) & _
        ";  TypeName(Range.Value of 2 cells): " & TypeName(ThisWorkbook.Worksheets(1).Range("A1:A2").Value)
    #If Win64 Then
        Say "  Pointer size: 8 bytes (64-bit). CopyMemory code that copies 4-byte pointers is unsafe here."
    #Else
        Say "  Pointer size: 4 bytes (32-bit)."
    #End If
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH4_RunAllForce."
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
    Dim i As Long, j As Long, t As Variant, k As Long, idx As Long, s As String

    Rnd -1
    Randomize 42

    ' WorksheetFunction.Sort probe
    ReDim t(1 To 2, 1 To 1)
    t(1, 1) = 2: t(2, 1) = 1
    On Error Resume Next
    t = WsFn().Sort(t)
    m_HasSort = (Err.Number = 0)
    Err.Clear
    On Error GoTo 0

    ' G1: 5,000 distinct values, one duplicate at the very end
    ReDim m_DupData(1 To 5000)
    For i = 1 To 5000
        m_DupData(i) = i * 3
    Next i
    m_DupData(5000) = m_DupData(4999)

    ' G2: the same 1,000,000 values typed and as Variants
    ReDim m_Dbl(1 To 1000000)
    ReDim m_Var(1 To 1000000)
    For i = 1 To 1000000
        m_Dbl(i) = (i Mod 1000) * 0.25
        m_Var(i) = m_Dbl(i)
    Next i

    ' G4: a Collection of 20,000 Longs
    Set m_Col20K = New Collection
    For i = 1 To 20000
        m_Col20K.Add i
    Next i

    ' G5: 10,000 strings and 200 probes, half present
    ReDim m_Strs(1 To 10000)
    For i = 1 To 10000
        m_Strs(i) = "S" & CStr(i * 2)
    Next i
    ReDim m_Probe(1 To 200)
    For i = 1 To 200
        m_Probe(i) = "S" & CStr(i * 97)
    Next i

    ' G6: a 20,000 x 20 Variant block, as Range.Value returns
    ReDim t(1 To 20000, 1 To 20)
    For i = 1 To 20000
        For j = 1 To 20
            t(i, j) = i * 0.5 + j
        Next j
    Next i
    m_Grid = t

    ' G9: 50,000 random Doubles
    ReDim m_Rand(1 To 50000)
    For i = 1 To 50000
        m_Rand(i) = Rnd
    Next i

    ' G10: 100,000 dates over ten years, as Long serials
    ReDim m_Dates(1 To 100000)
    For i = 1 To 100000
        m_Dates(i) = 45000 + Int(Rnd * 3650)
    Next i

    ' G11: 100,000 sorted Longs
    ReDim m_Sorted(1 To 100000)
    For i = 1 To 100000
        m_Sorted(i) = i * 2
    Next i

    ' G12: 100,000 sorted keys, 100,000 probes about half present
    ReDim m_Keys(1 To 100000)
    ReDim m_LookProbe(1 To 100000)
    Set m_Dict = CreateObject("Scripting.Dictionary")
    Set m_KeyCol = New Collection
    ReDim m_Hash(0 To HASH_M - 1)
    For i = 1 To 100000
        s = "K" & Format$(i, "000000")
        m_Keys(i) = s
        m_Dict.Add s, i
        m_KeyCol.Add i, s
        idx = HashOf(s)
        Do While m_Hash(idx) <> 0
            idx = idx + 1
            If idx = HASH_M Then idx = 0
        Loop
        m_Hash(idx) = i
    Next i
    For i = 1 To 100000
        k = (i * 7) Mod 200000
        m_LookProbe(i) = "K" & Format$(k, "000000")
    Next i

    ' G13: 2,000,000 Doubles
    ReDim m_Zero(1 To 2000000)
    For i = 1 To 2000000
        m_Zero(i) = 1#
    Next i

    DefineGroup 1, "C4-1 find a duplicate in 5,000 Longs (nested loops)", 1, 12500000, True, _
        Array("nested, a(i) read in the inner loop", "nested, a(i) copied to a variable", _
              "Scripting.Dictionary, one pass")
    DefineGroup 2, "C4-3 sum 1,000,000 values, 10 passes", 10, 10000000, True, _
        Array("Double()", "Variant() (as from Range.Value)", "Double() passed As Variant")
    DefineGroup 3, "C4-4 build then empty a Collection of 10,000", 10000, 10000, True, _
        Array("build only", "Remove from the end", "Remove 1 repeatedly", "Set col = New Collection")
    DefineGroup 4, "C4-4 read a Collection of 20,000", 20000, 20000, True, _
        Array("For i: col(i)", "For Each")
    DefineGroup 5, "C4-5 is a value in 10,000 strings (200 checks)", 200, 200, True, _
        Array("loop over the array", "InStr in Join(arr) per check (book)", "Dictionary built once + Exists")
    DefineGroup 6, "C4-6 visit a 20,000 x 20 Variant block", 1, 400000, True, _
        Array("For Each over the block", "rows outer, columns inner", "columns outer, rows inner")
    DefineGroup 7, "C4-8 unique values among 100,000 (half duplicates)", 100000, 100000, True, _
        Array("Collection + On Error Resume Next (book)", "Dictionary.Exists")
    DefineGroup 8, "C4-9 function returning 100,000 Doubles (200 calls)", 200, 200, True, _
        Array("array assigned before the last statement", "array assigned as the last statement")
    If m_HasSort Then
        DefineGroup 9, "C4-10 sort 50,000 random Doubles", 50000, 50000, True, _
            Array("ShellSort on a Variant array (book)", "ShellSort on Double()", "QuickSort on Double()", _
                  "WorksheetFunction.Sort")
    Else
        DefineGroup 9, "C4-10 sort 50,000 random Doubles (no WorksheetFunction.Sort)", 50000, 50000, True, _
            Array("ShellSort on a Variant array (book)", "ShellSort on Double()", "QuickSort on Double()")
    End If
    DefineGroup 10, "C4-11 sort 100,000 dates over ten years", 100000, 100000, True, _
        Array("QuickSort on Long()", "CountSort on Long()")
    DefineGroup 11, "C4-13 500 searches in 100,000 sorted Longs", 500, 500, True, _
        Array("linear scan", "binary search")
    DefineGroup 12, "C4-14 100,000 lookups among 100,000 string keys", 100000, 100000, True, _
        Array("Scripting.Dictionary.Exists", "Collection key + On Error", "binary search on sorted keys", _
              "hash table written in VBA")
    DefineGroup 13, "C4-18 zero 1,000,000 of 2,000,000 Doubles", 1, 1000000, True, _
        Array("For loop", "RtlZeroMemory")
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
        Case 1: RunCase = G1_Dup(v)
        Case 2: RunCase = G2_Sum(n, v)
        Case 3: RunCase = G3_Empty(n, v)
        Case 4: RunCase = G4_Read(v)
        Case 5: RunCase = G5_Member(n, v)
        Case 6: RunCase = G6_Grid(v)
        Case 7: RunCase = G7_Unique(n, v)
        Case 8: RunCase = G8_Return(n, v)
        Case 9: RunCase = G9_SortDbl(n, v)
        Case 10: RunCase = G10_SortDates(n, v)
        Case 11: RunCase = G11_Search(n, v)
        Case 12: RunCase = G12_Lookup(n, v)
        Case 13: RunCase = G13_Zero(v)
    End Select
End Function

' late bound, so the module compiles on Excel versions without Sort
Private Function WsFn() As Object
    Set WsFn = Application.WorksheetFunction
End Function

' ---------------------------------------------------------------------------
' G1 duplicates
' ---------------------------------------------------------------------------
Private Function G1_Dup(ByVal Mode As Long) As Double
    Dim i As Long, j As Long, lastItem As Long, value As Long, d As Object
    lastItem = UBound(m_DupData)
    Select Case Mode
        Case 1
            For i = 1 To lastItem
                For j = i + 1 To lastItem
                    If m_DupData(i) = m_DupData(j) Then G1_Dup = i: Exit Function
                Next j
            Next i
        Case 2
            For i = 1 To lastItem
                value = m_DupData(i)
                For j = i + 1 To lastItem
                    If value = m_DupData(j) Then G1_Dup = i: Exit Function
                Next j
            Next i
        Case 3
            Set d = CreateObject("Scripting.Dictionary")
            For i = 1 To lastItem
                If d.Exists(m_DupData(i)) Then G1_Dup = d(m_DupData(i)): Exit Function
                d.Add m_DupData(i), i
            Next i
    End Select
End Function

' ---------------------------------------------------------------------------
' G2 typed against Variant arrays
' ---------------------------------------------------------------------------
Private Function SumDbl(ByRef a() As Double) As Double
    Dim i As Long, acc As Double
    For i = LBound(a) To UBound(a)
        acc = acc + a(i)
    Next i
    SumDbl = acc
End Function

Private Function SumVarArr(ByRef a() As Variant) As Double
    Dim i As Long, acc As Double
    For i = LBound(a) To UBound(a)
        acc = acc + a(i)
    Next i
    SumVarArr = acc
End Function

Private Function SumAny(ByRef a As Variant) As Double
    Dim i As Long, acc As Double
    For i = LBound(a) To UBound(a)
        acc = acc + a(i)
    Next i
    SumAny = acc
End Function

Private Function G2_Sum(ByVal n As Long, ByVal Mode As Long) As Double
    Dim p As Long, acc As Double, v As Variant
    If Mode = 3 Then v = m_Dbl
    For p = 1 To n
        Select Case Mode
            Case 1: acc = acc + SumDbl(m_Dbl)
            Case 2: acc = acc + SumVarArr(m_Var)
            Case 3: acc = acc + SumAny(v)
        End Select
    Next p
    G2_Sum = acc
End Function

' ---------------------------------------------------------------------------
' G3 / G4 Collections
' ---------------------------------------------------------------------------
Private Function G3_Empty(ByVal n As Long, ByVal Mode As Long) As Double
    Dim col As Collection, i As Long, built As Long
    Set col = New Collection
    For i = 1 To n
        col.Add i, CStr(i)
    Next i
    built = col.Count
    Select Case Mode
        Case 1
            Set col = Nothing
            G3_Empty = built
            Exit Function
        Case 2
            For i = col.Count To 1 Step -1
                col.Remove i
            Next i
        Case 3
            For i = col.Count To 1 Step -1
                col.Remove 1
            Next i
        Case 4
            Set col = New Collection
    End Select
    G3_Empty = built + col.Count
End Function

Private Function G4_Read(ByVal Mode As Long) As Double
    Dim i As Long, acc As Double, v As Variant
    If Mode = 1 Then
        For i = 1 To m_Col20K.Count
            acc = acc + m_Col20K(i)
        Next i
    Else
        For Each v In m_Col20K
            acc = acc + v
        Next v
    End If
    G4_Read = acc
End Function

' ---------------------------------------------------------------------------
' G5 membership
' ---------------------------------------------------------------------------
Private Function G5_Member(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, j As Long, hits As Long, d As Object, found As Boolean, x As String
    If Mode = 3 Then
        Set d = CreateObject("Scripting.Dictionary")
        For j = 1 To UBound(m_Strs)
            d(m_Strs(j)) = j
        Next j
    End If
    For i = 1 To n
        x = m_Probe(i)
        found = False
        Select Case Mode
            Case 1
                For j = 1 To UBound(m_Strs)
                    If m_Strs(j) = x Then found = True: Exit For
                Next j
            Case 2
                found = InStr(1, vbNullChar & Join(m_Strs, vbNullChar) & vbNullChar, _
                              vbNullChar & x & vbNullChar, vbBinaryCompare) > 0
            Case 3
                found = d.Exists(x)
        End Select
        If found Then hits = hits + 1
    Next i
    G5_Member = hits
End Function

' ---------------------------------------------------------------------------
' G6 2-D traversal
' ---------------------------------------------------------------------------
Private Function G6_Grid(ByVal Mode As Long) As Double
    Dim r As Long, c As Long, acc As Double, v As Variant
    Select Case Mode
        Case 1
            For Each v In m_Grid
                acc = acc + v
            Next v
        Case 2
            For r = 1 To 20000
                For c = 1 To 20
                    acc = acc + m_Grid(r, c)
                Next c
            Next r
        Case 3
            For c = 1 To 20
                For r = 1 To 20000
                    acc = acc + m_Grid(r, c)
                Next r
            Next c
    End Select
    G6_Grid = acc
End Function

' ---------------------------------------------------------------------------
' G7 unique values
' ---------------------------------------------------------------------------
Private Function G7_Unique(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, v As Long, uniq As Long, col As Collection, d As Object
    If Mode = 1 Then
        Set col = New Collection
        On Error Resume Next
        For i = 1 To n
            v = i Mod (n \ 2)
            col.Add v, CStr(v)
            If Err.Number <> 0 Then
                Err.Clear
            Else
                uniq = uniq + 1
            End If
        Next i
        On Error GoTo 0
    Else
        Set d = CreateObject("Scripting.Dictionary")
        For i = 1 To n
            v = i Mod (n \ 2)
            If Not d.Exists(v) Then
                d.Add v, v
                uniq = uniq + 1
            End If
        Next i
    End If
    G7_Unique = uniq
End Function

' ---------------------------------------------------------------------------
' G8 function returning an array
' ---------------------------------------------------------------------------
Private Function ArrEarly(ByVal n As Long) As Double()
    Dim i As Long, res() As Double, sum As Double
    ReDim res(1 To n)
    For i = 1 To n
        res(i) = i * 0.5
        sum = sum + res(i)
    Next i
    ArrEarly = res
    m_Avg = sum / n
End Function

Private Function ArrLate(ByVal n As Long) As Double()
    Dim i As Long, res() As Double, sum As Double
    ReDim res(1 To n)
    For i = 1 To n
        res(i) = i * 0.5
        sum = sum + res(i)
    Next i
    m_Avg = sum / n
    ArrLate = res
End Function

Private Function G8_Return(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, a() As Double, acc As Double
    For i = 1 To n
        If Mode = 1 Then a = ArrEarly(100000) Else a = ArrLate(100000)
        acc = acc + a(100000) + m_Avg
    Next i
    G8_Return = acc
End Function

' ---------------------------------------------------------------------------
' G9 / G10 sorting
' ---------------------------------------------------------------------------
Private Sub ShellV(ByRef arr As Variant, ByVal firstEl As Long, ByVal lastEl As Long)
    Dim value As Variant, idx As Long, idx2 As Long, distance As Long
    distance = 1
    Do
        distance = distance * 3 + 1
    Loop Until distance > lastEl - firstEl + 1
    Do
        distance = distance \ 3
        For idx = distance + firstEl To lastEl
            value = arr(idx)
            idx2 = idx
            Do While arr(idx2 - distance) > value
                arr(idx2) = arr(idx2 - distance)
                idx2 = idx2 - distance
                If idx2 - distance < firstEl Then Exit Do
            Loop
            arr(idx2) = value
        Next idx
    Loop Until distance = 1
End Sub

Private Sub ShellD(ByRef arr() As Double, ByVal firstEl As Long, ByVal lastEl As Long)
    Dim value As Double, idx As Long, idx2 As Long, distance As Long
    distance = 1
    Do
        distance = distance * 3 + 1
    Loop Until distance > lastEl - firstEl + 1
    Do
        distance = distance \ 3
        For idx = distance + firstEl To lastEl
            value = arr(idx)
            idx2 = idx
            Do While arr(idx2 - distance) > value
                arr(idx2) = arr(idx2 - distance)
                idx2 = idx2 - distance
                If idx2 - distance < firstEl Then Exit Do
            Loop
            arr(idx2) = value
        Next idx
    Loop Until distance = 1
End Sub

Private Sub QSortD(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Double
    i = lo: j = hi
    p = a((lo + hi) \ 2)
    Do While i <= j
        Do While a(i) < p
            i = i + 1
        Loop
        Do While a(j) > p
            j = j - 1
        Loop
        If i <= j Then
            t = a(i): a(i) = a(j): a(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QSortD a, lo, j
    If i < hi Then QSortD a, i, hi
End Sub

Private Sub QSortL(ByRef a() As Long, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Long, t As Long
    i = lo: j = hi
    p = a((lo + hi) \ 2)
    Do While i <= j
        Do While a(i) < p
            i = i + 1
        Loop
        Do While a(j) > p
            j = j - 1
        Loop
        If i <= j Then
            t = a(i): a(i) = a(j): a(j) = t
            i = i + 1: j = j - 1
        End If
    Loop
    If lo < j Then QSortL a, lo, j
    If i < hi Then QSortL a, i, hi
End Sub

Private Sub CountSortL(ByRef a() As Long)
    Dim i As Long, k As Long, pos As Long, minV As Long, maxV As Long, cnt() As Long
    minV = a(LBound(a)): maxV = minV
    For i = LBound(a) To UBound(a)
        If a(i) < minV Then
            minV = a(i)
        ElseIf a(i) > maxV Then
            maxV = a(i)
        End If
    Next i
    ReDim cnt(minV To maxV)
    For i = LBound(a) To UBound(a)
        cnt(a(i)) = cnt(a(i)) + 1
    Next i
    pos = LBound(a)
    For k = minV To maxV
        For i = 1 To cnt(k)
            a(pos) = k
            pos = pos + 1
        Next i
    Next k
End Sub

Private Function G9_SortDbl(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, acc As Double, d() As Double, v As Variant, t As Variant, w() As Variant
    Select Case Mode
        Case 1
            ReDim w(1 To n)
            For i = 1 To n
                w(i) = m_Rand(i)
            Next i
            v = w
            ShellV v, 1, n
            For i = 1 To n
                acc = acc + v(i) * (i Mod 13)
            Next i
        Case 2, 3
            d = m_Rand
            If Mode = 2 Then ShellD d, 1, n Else QSortD d, 1, n
            For i = 1 To n
                acc = acc + d(i) * (i Mod 13)
            Next i
        Case 4
            ReDim t(1 To n, 1 To 1)
            For i = 1 To n
                t(i, 1) = m_Rand(i)
            Next i
            t = WsFn().Sort(t)
            For i = 1 To n
                acc = acc + t(i, 1) * (i Mod 13)
            Next i
    End Select
    G9_SortDbl = acc
End Function

Private Function G10_SortDates(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, acc As Double, a() As Long
    a = m_Dates
    If Mode = 1 Then QSortL a, 1, n Else CountSortL a
    For i = 1 To n
        acc = acc + CDbl(a(i)) * (i Mod 13)
    Next i
    G10_SortDates = acc
End Function

' ---------------------------------------------------------------------------
' G11 / G12 searching
' ---------------------------------------------------------------------------
Private Function G11_Search(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, j As Long, x As Long, lo As Long, hi As Long, md As Long, acc As Double
    For i = 1 To n
        x = i * 397
        If Mode = 1 Then
            For j = 1 To UBound(m_Sorted)
                If m_Sorted(j) = x Then acc = acc + j: Exit For
            Next j
        Else
            lo = 1: hi = UBound(m_Sorted)
            Do While lo <= hi
                md = (lo + hi) \ 2
                If m_Sorted(md) = x Then
                    acc = acc + md
                    Exit Do
                ElseIf m_Sorted(md) < x Then
                    lo = md + 1
                Else
                    hi = md - 1
                End If
            Loop
        End If
    Next i
    G11_Search = acc
End Function

Private Function HashOf(ByRef s As String) As Long
    Dim j As Long, h As Long
    For j = 1 To Len(s)
        h = (h * 31 + AscW(Mid$(s, j, 1))) Mod HASH_M
    Next j
    HashOf = h
End Function

Private Function ColHas(ByVal k As String) As Boolean
    Dim v As Variant
    On Error GoTo Missing
    v = m_KeyCol(k)
    ColHas = True
    Exit Function
Missing:
    ColHas = False
End Function

Private Function G12_Lookup(ByVal n As Long, ByVal Mode As Long) As Double
    Dim i As Long, hits As Long, x As String, lo As Long, hi As Long, md As Long
    Dim idx As Long, found As Boolean
    For i = 1 To n
        x = m_LookProbe(i)
        found = False
        Select Case Mode
            Case 1
                found = m_Dict.Exists(x)
            Case 2
                found = ColHas(x)
            Case 3
                lo = 1: hi = UBound(m_Keys)
                Do While lo <= hi
                    md = (lo + hi) \ 2
                    If m_Keys(md) = x Then
                        found = True
                        Exit Do
                    ElseIf m_Keys(md) < x Then
                        lo = md + 1
                    Else
                        hi = md - 1
                    End If
                Loop
            Case 4
                idx = HashOf(x)
                Do While m_Hash(idx) <> 0
                    If m_Keys(m_Hash(idx)) = x Then found = True: Exit Do
                    idx = idx + 1
                    If idx = HASH_M Then idx = 0
                Loop
        End Select
        If found Then hits = hits + 1
    Next i
    G12_Lookup = hits
End Function

' ---------------------------------------------------------------------------
' G13 zero part of an array
' ---------------------------------------------------------------------------
Private Function G13_Zero(ByVal Mode As Long) As Double
    Dim i As Long
    For i = 400001 To 1600000 Step 100000
        m_Zero(i) = 1#
    Next i
    If Mode = 1 Then
        For i = 500001 To 1500000
            m_Zero(i) = 0#
        Next i
    Else
        RtlZeroMemory m_Zero(500001), 8000000
    End If
    G13_Zero = m_Zero(400001) + m_Zero(500001) + m_Zero(1000001) + m_Zero(1500000) + m_Zero(1500001)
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
    ws.Name = "BENCH4_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

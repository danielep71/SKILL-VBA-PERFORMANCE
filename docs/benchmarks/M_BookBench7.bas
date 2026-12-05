Attribute VB_Name = "M_BookBench7"
Option Explicit
'
' M_BookBench7 - CSV import and export on a UTF-8 file of about 10 MB.
'
' Import into an empty macro-enabled workbook, save it, then run
' BENCH7_RunAll (Alt+F8). It checks that no other Excel or GitHub runner job
' is busy, prints a FACTS section, times every group (1 warm-up + 5 measured
' runs, order alternated) and writes everything to the Immediate window and
' a new sheet. BENCH7_RunAllForce skips the busy check. Expect 2-3 minutes.
'
' It works only on temporary files in the TEMP folder and on a scratch sheet
' named BENCH7_DATA; all of them are deleted at the end.
'
' Groups: (1) read and decode UTF-8, (2) parse CSV text into a 2-D array,
' (3) write an array to the sheet, (4) export rows to a UTF-8 CSV file.
' A variant whose result differs from the first one is reported as DIFFERENT:
' for the parse group that means the variant parses the file wrongly.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, _
        ByVal dwFlags As Long, ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
        ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long) As Long
    Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, _
        ByVal dwFlags As Long, ByVal lpWideCharStr As LongPtr, ByVal cchWideChar As Long, _
        ByVal lpMultiByteStr As LongPtr, ByVal cbMultiByte As Long, _
        ByVal lpDefaultChar As LongPtr, ByVal lpUsedDefaultChar As LongPtr) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
    Private Declare Function MultiByteToWideChar Lib "kernel32" (ByVal CodePage As Long, _
        ByVal dwFlags As Long, ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, _
        ByVal lpWideCharStr As Long, ByVal cchWideChar As Long) As Long
    Private Declare Function WideCharToMultiByte Lib "kernel32" (ByVal CodePage As Long, _
        ByVal dwFlags As Long, ByVal lpWideCharStr As Long, ByVal cchWideChar As Long, _
        ByVal lpMultiByteStr As Long, ByVal cbMultiByte As Long, _
        ByVal lpDefaultChar As Long, ByVal lpUsedDefaultChar As Long) As Long
#End If

Private Const CP_UTF8 As Long = 65001
Private Const MB_ERR_INVALID_CHARS As Long = 8
Private Const DATA_ROWS As Long = 150000         ' plus a header row
Private Const N_COLS As Long = 8
Private Const WRITE_ROWS As Long = 5000
Private Const EXPORT_ROWS As Long = 10000

Private Const RUNS As Long = 5
Private Const GROUPS As Long = 4
Private Const MAX_VARIANTS As Long = 4

Private m_Name(1 To GROUPS) As String
Private m_N(1 To GROUPS) As Long
Private m_Ops(1 To GROUPS) As Double
Private m_Count(1 To GROUPS) As Long
Private m_Compare(1 To GROUPS) As Boolean
Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String

Private m_DataPath As String
Private m_ExportPath As String
Private m_BadPath As String
Private m_Bytes() As Byte
Private m_ByteCount As Long
Private m_Text As String
Private m_Grid() As Variant                      ' EXPORT_ROWS x N_COLS field values
Private m_WriteGrid() As Variant                 ' WRITE_ROWS x N_COLS
Private m_RowArr() As Variant                    ' WRITE_ROWS one-row arrays
Private m_Ws As Worksheet
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Entry points
' ---------------------------------------------------------------------------
Public Sub BENCH7_RunAll()
    BENCH7_Run False
End Sub

Public Sub BENCH7_RunAllForce()
    BENCH7_Run True
End Sub

Private Sub BENCH7_Run(ByVal Force As Boolean)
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
    Say "M_BookBench7  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
    Dim b() As Byte, f As Long, t As String, ok As Boolean, e As Long, st As Object, i As Long
    Dim probe As Variant, shown As String

    Say ""
    Say "FACTS"
    Say "  Data file: " & Format$(m_ByteCount, "#,##0") & " bytes, " & Format$(Len(m_Text), "#,##0") & _
        " characters, " & Format$(DATA_ROWS + 1, "#,##0") & " lines of " & N_COLS & " fields"

    ' invalid UTF-8: C3 28 is a lead byte followed by a non-continuation byte
    ReDim b(0 To 3)
    b(0) = &H41: b(1) = &HC3: b(2) = &H28: b(3) = &H42
    ok = DecodeUtf8Api(b, 0, 4, t)
    e = Err.LastDllError
    Say "  Invalid UTF-8 (41 C3 28 42): MultiByteToWideChar with MB_ERR_INVALID_CHARS -> ok = " & ok & _
        ", Err.LastDllError = " & e & " (1113 = no Unicode translation)"
    ok = DecodeUtf8Vba(b, 4, t)
    Say "  Same bytes, VBA decoder -> ok = " & ok
    f = FreeFile
    Open m_BadPath For Binary Access Write As #f
    Put #f, , b
    Close #f
    Set st = CreateObject("ADODB.Stream")
    st.Type = 2: st.Charset = "utf-8": st.Open
    st.LoadFromFile m_BadPath
    t = st.ReadText
    st.Close
    shown = ""
    For i = 1 To Len(t)
        shown = shown & " " & AscW(Mid$(t, i, 1))
    Next i
    Say "  Same bytes, ADODB.Stream -> no error, " & Len(t) & " characters, codes:" & shown & _
        "  (65533 = replacement character)"

    ' Range.Value converts strings
    probe = Array("2026-11-29", "1234.56", "1,5", "007", "1e3")
    For i = 0 To UBound(probe)
        m_Ws.Cells(1, 1).Value = probe(i)
        Say "  Range.Value = """ & probe(i) & """ -> " & TypeName(m_Ws.Cells(1, 1).Value) & " " & _
            CStr(m_Ws.Cells(1, 1).Value)
    Next i
    m_Ws.Cells.Clear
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
        Say "Busy:" & busy & " not run. Retry later or use BENCH7_RunAllForce."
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
    Dim i As Long, c As Long, lines() As String, v(1 To N_COLS) As String, parts(0 To N_COLS - 1) As String
    Dim names As Variant, ccys As Variant, f As Long, rowA() As Variant

    m_DataPath = Environ$("TEMP") & "\M_BookBench7_data.csv"
    m_ExportPath = Environ$("TEMP") & "\M_BookBench7_export.csv"
    m_BadPath = Environ$("TEMP") & "\M_BookBench7_bad.txt"
    CleanupFiles

    Set m_Ws = ThisWorkbook.Worksheets.Add
    m_Ws.Name = "BENCH7_DATA"

    names = Array("Societ" & ChrW(224) & " Alfa", "B" & ChrW(234) & "ta & Fils", ChrW(216) & "resund AB", _
                  "Caf" & ChrW(233) & " " & ChrW(8364) & " Co", "Rossi, Bianchi & C.", "Il ""Grande"" Srl", _
                  "M" & ChrW(252) & "ller GmbH", "Plain Name Ltd")
    ccys = Array("EUR", "USD", "GBP", "CHF")

    ReDim lines(0 To DATA_ROWS)
    lines(0) = "id,date,ccy,amount,rate,name,notional,flag"
    ReDim m_Grid(1 To EXPORT_ROWS, 1 To N_COLS)
    For i = 1 To DATA_ROWS
        v(1) = "T" & Format$(i, "000000")
        v(2) = Format$(DateSerial(2026, 1, 1) + (i Mod 365), "yyyy-mm-dd")
        v(3) = ccys(i Mod 4)
        v(4) = CStr((i * 7919) Mod 1000000) & "." & Format$(i Mod 100, "00")
        v(5) = "0.0" & Format$(i Mod 1000, "000")
        v(6) = names(i Mod 8)
        v(7) = CStr(CDbl(i) * 1000)
        If i Mod 3 = 0 Then v(8) = "Y" Else v(8) = "N"
        For c = 1 To N_COLS
            parts(c - 1) = CsvField(v(c))
            If i <= EXPORT_ROWS Then m_Grid(i, c) = v(c)
        Next c
        lines(i) = Join(parts, ",")
    Next i

    ' write the data file as UTF-8, no byte-order mark, no trailing line break
    m_Bytes = EncodeUtf8Api(Join(lines, vbCrLf))
    Erase lines
    f = FreeFile
    Open m_DataPath For Binary Access Write As #f
    Put #f, , m_Bytes
    Close #f
    m_ByteCount = UBound(m_Bytes) + 1
    If Not DecodeUtf8Api(m_Bytes, 0, m_ByteCount, m_Text) Then Err.Raise vbObjectError + 7, , "test data is not valid UTF-8"

    ReDim m_WriteGrid(1 To WRITE_ROWS, 1 To N_COLS)
    ReDim m_RowArr(1 To WRITE_ROWS)
    For i = 1 To WRITE_ROWS
        ReDim rowA(1 To 1, 1 To N_COLS)
        For c = 1 To N_COLS
            m_WriteGrid(i, c) = m_Grid(i, c)
            rowA(1, c) = m_Grid(i, c)
        Next c
        m_RowArr(i) = rowA
    Next i

    DefineGroup 1, "read the 10 MB file and decode UTF-8", 1, m_ByteCount, True, _
        Array("Get + VBA byte-loop decoder (validating)", "Get + MultiByteToWideChar (validating)", _
              "ADODB.Stream LoadFromFile + ReadText (no validation)")
    DefineGroup 2, "parse the CSV text into a 2-D array (150,001 x 8)", 1, CDbl(DATA_ROWS + 1) * N_COLS, True, _
        Array("InStr jumps (RFC 4180 quotes)", "Mid$ character loop (RFC 4180 quotes)", _
              "Split lines + Split fields (no quote support)")
    DefineGroup 3, "write 5,000 x 8 values to the sheet", 1, CDbl(WRITE_ROWS) * N_COLS, True, _
        Array("one Range.Value, ScreenUpdating off", "one Range.Value, ScreenUpdating on", _
              "one Range.Value per row", "one Cells(r, c).Value per cell")
    DefineGroup 4, "export 10,000 rows to a UTF-8 CSV file", 1, EXPORT_ROWS, True, _
        Array("S = S & line, encode by API, Put", "Join lines, encode by API, Put", _
              "Join lines, encode by VBA loop, Put", "Join lines, ADODB.Stream SaveToFile (BOM removed from count)")
End Sub

Private Sub CleanupFiles()
    On Error Resume Next
    If Len(m_DataPath) > 0 Then Kill m_DataPath
    If Len(m_ExportPath) > 0 Then Kill m_ExportPath
    If Len(m_BadPath) > 0 Then Kill m_BadPath
    On Error GoTo 0
End Sub

Private Sub CleanupAll()
    CleanupFiles
    On Error Resume Next
    If Not m_Ws Is Nothing Then
        Application.DisplayAlerts = False
        m_Ws.Delete
        Application.DisplayAlerts = True
    End If
    Set m_Ws = Nothing
    m_Text = vbNullString
    Erase m_Bytes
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
        Case 1: RunCase = G1_Decode(v)
        Case 2: RunCase = G2_Parse(v)
        Case 3: RunCase = G3_Write(v)
        Case 4: RunCase = G4_Export(v)
    End Select
End Function

' ---------------------------------------------------------------------------
' UTF-8 helpers
' ---------------------------------------------------------------------------
Private Function DecodeUtf8Api(ByRef b() As Byte, ByVal First As Long, ByVal Count As Long, _
                               ByRef Txt As String) As Boolean
    Dim chars As Long
    Txt = vbNullString
    If Count <= 0 Then DecodeUtf8Api = True: Exit Function
    chars = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(First)), Count, 0, 0)
    If chars = 0 Then Exit Function
    Txt = String$(chars, vbNullChar)
    DecodeUtf8Api = (MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(First)), Count, _
                                         StrPtr(Txt), chars) = chars)
End Function

' Validating decoder in plain VBA: rejects bad lead and continuation bytes
' (a simplified check; it does not reject overlong forms or surrogates).
Private Function DecodeUtf8Vba(ByRef b() As Byte, ByVal Count As Long, ByRef Txt As String) As Boolean
    Dim u() As Byte, i As Long, j As Long, k As Long, c As Long, need As Long, cp As Long, fb As Long
    Txt = vbNullString
    If Count <= 0 Then DecodeUtf8Vba = True: Exit Function
    ReDim u(0 To 2 * Count - 1)
    Do While i < Count
        c = b(i)
        If c < &H80 Then
            need = 0: cp = c
        ElseIf c >= &HC2 And c <= &HDF Then
            need = 1: cp = c And &H1F
        ElseIf c >= &HE0 And c <= &HEF Then
            need = 2: cp = c And &HF
        ElseIf c >= &HF0 And c <= &HF4 Then
            need = 3: cp = c And &H7
        Else
            Exit Function
        End If
        If i + need >= Count Then
            If need > 0 Then Exit Function
        End If
        For j = 1 To need
            fb = b(i + j)
            If (fb And &HC0) <> &H80 Then Exit Function
            cp = cp * 64 + (fb And &H3F)
        Next j
        i = i + 1 + need
        If cp >= &H10000 Then
            cp = cp - &H10000
            WriteUnit u, k, &HD800 + (cp \ 1024)
            WriteUnit u, k, &HDC00 + (cp And 1023)
        Else
            WriteUnit u, k, cp
        End If
    Loop
    ReDim Preserve u(0 To k - 1)
    Txt = u
    DecodeUtf8Vba = True
End Function

Private Sub WriteUnit(ByRef u() As Byte, ByRef k As Long, ByVal unit As Long)
    u(k) = unit And &HFF
    u(k + 1) = unit \ 256
    k = k + 2
End Sub

Private Function EncodeUtf8Api(ByRef Txt As String) As Byte()
    Dim n As Long, b() As Byte
    If Len(Txt) = 0 Then
        EncodeUtf8Api = b
        Exit Function
    End If
    n = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Txt), Len(Txt), 0, 0, 0, 0)
    ReDim b(0 To n - 1)
    WideCharToMultiByte CP_UTF8, 0, StrPtr(Txt), Len(Txt), VarPtr(b(0)), n, 0, 0
    EncodeUtf8Api = b
End Function

Private Function EncodeUtf8Vba(ByRef Txt As String) As Byte()
    Dim u() As Byte, b() As Byte, i As Long, k As Long, n As Long, cp As Long, lo As Long
    n = Len(Txt)
    If n = 0 Then
        EncodeUtf8Vba = b
        Exit Function
    End If
    u = Txt
    ReDim b(0 To 4 * n - 1)                   ' room for the worst case: no ReDim in the loop
    For i = 0 To n - 1
        cp = u(2 * i) + u(2 * i + 1) * 256&
        If cp >= &HD800& And cp <= &HDBFF& And i < n - 1 Then
            lo = u(2 * i + 2) + u(2 * i + 3) * 256&
            cp = &H10000 + (cp - &HD800&) * 1024& + (lo - &HDC00&)
            i = i + 1
        End If
        If cp < &H80 Then
            b(k) = cp: k = k + 1
        ElseIf cp < &H800 Then
            b(k) = &HC0 Or (cp \ 64): b(k + 1) = &H80 Or (cp And 63): k = k + 2
        ElseIf cp < &H10000 Then
            b(k) = &HE0 Or (cp \ 4096): b(k + 1) = &H80 Or ((cp \ 64) And 63)
            b(k + 2) = &H80 Or (cp And 63): k = k + 3
        Else
            b(k) = &HF0 Or (cp \ 262144): b(k + 1) = &H80 Or ((cp \ 4096) And 63)
            b(k + 2) = &H80 Or ((cp \ 64) And 63): b(k + 3) = &H80 Or (cp And 63): k = k + 4
        End If
    Next i
    ReDim Preserve b(0 To k - 1)
    EncodeUtf8Vba = b
End Function

Private Function CsvField(ByVal f As String) As String
    If InStr(1, f, ",", vbBinaryCompare) > 0 Or InStr(1, f, """", vbBinaryCompare) > 0 _
       Or InStr(1, f, vbCr, vbBinaryCompare) > 0 Or InStr(1, f, vbLf, vbBinaryCompare) > 0 Then
        CsvField = """" & Replace(f, """", """""") & """"
    Else
        CsvField = f
    End If
End Function

' ---------------------------------------------------------------------------
' G1 read and decode
' ---------------------------------------------------------------------------
Private Function ReadBytes(ByVal Path As String, ByRef b() As Byte) As Long
    Dim f As Long, n As Long
    f = FreeFile
    Open Path For Binary Access Read Shared As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, , b
    End If
    Close #f
    ReadBytes = n
End Function

Private Function TextChecksum(ByRef Txt As String) As Double
    If Len(Txt) = 0 Then Exit Function
    TextChecksum = Len(Txt) * 1000# + AscW(Mid$(Txt, 1000, 1)) + AscW(Mid$(Txt, Len(Txt) \ 2, 1)) _
                   + AscW(Right$(Txt, 1))
End Function

Private Function G1_Decode(ByVal Mode As Long) As Double
    Dim b() As Byte, n As Long, t As String, st As Object
    Select Case Mode
        Case 1
            n = ReadBytes(m_DataPath, b)
            If Not DecodeUtf8Vba(b, n, t) Then Exit Function
        Case 2
            n = ReadBytes(m_DataPath, b)
            If Not DecodeUtf8Api(b, 0, n, t) Then Exit Function
        Case 3
            Set st = CreateObject("ADODB.Stream")
            st.Type = 2: st.Charset = "utf-8": st.Open
            st.LoadFromFile m_DataPath
            t = st.ReadText
            st.Close
    End Select
    G1_Decode = TextChecksum(t)
End Function

' ---------------------------------------------------------------------------
' G2 parse
' ---------------------------------------------------------------------------
Private Function RowsUpperBound(ByRef s As String) As Long
    Dim p As Long, n As Long
    p = InStr(1, s, vbLf, vbBinaryCompare)
    Do While p > 0
        n = n + 1
        p = InStr(p + 1, s, vbLf, vbBinaryCompare)
    Loop
    RowsUpperBound = n + 1
End Function

Private Function GridChecksum(ByRef g() As Variant, ByVal nRows As Long) As Double
    Dim r As Long, c As Long, acc As Double
    For r = 1 To nRows
        For c = 1 To N_COLS
            acc = acc + Len(g(r, c)) * ((c Mod 3) + 1)
        Next c
    Next r
    GridChecksum = acc + nRows * 1000000#
End Function

Private Function ParseInStr(ByRef s As String, ByRef out() As Variant) As Long
    Dim L As Long, pos As Long, r As Long, c As Long, q As Long, e As Long, nc As Long, nr As Long
    Dim f As String
    L = Len(s)
    ReDim out(1 To RowsUpperBound(s), 1 To N_COLS)
    pos = 1: r = 1: c = 1
    Do While pos <= L
        If AscW(Mid$(s, pos, 1)) = 34 Then
            q = pos + 1
            f = vbNullString
            Do
                e = InStr(q, s, """", vbBinaryCompare)
                If e = 0 Then Err.Raise vbObjectError + 8, , "unterminated quote"
                If Mid$(s, e + 1, 1) = """" Then
                    f = f & Mid$(s, q, e - q + 1)
                    q = e + 2
                Else
                    f = f & Mid$(s, q, e - q)
                    pos = e + 1
                    Exit Do
                End If
            Loop
        Else
            nc = InStr(pos, s, ",", vbBinaryCompare)
            nr = InStr(pos, s, vbCr, vbBinaryCompare)
            e = L + 1
            If nc > 0 Then e = nc
            If nr > 0 And nr < e Then e = nr
            f = Mid$(s, pos, e - pos)
            pos = e
        End If
        If c <= N_COLS Then out(r, c) = f
        If pos > L Then Exit Do
        If AscW(Mid$(s, pos, 1)) = 44 Then
            c = c + 1
            pos = pos + 1
        Else
            r = r + 1
            c = 1
            pos = pos + 2
        End If
    Loop
    ParseInStr = r
End Function

Private Function FieldOf(ByRef s As String, ByVal start As Long, ByVal length As Long, _
                         ByVal quoted As Boolean) As String
    Dim f As String
    f = Mid$(s, start, length)
    If quoted Then
        f = Mid$(f, 2, Len(f) - 2)
        f = Replace(f, """""", """")
    End If
    FieldOf = f
End Function

Private Function ParseMid(ByRef s As String, ByRef out() As Variant) As Long
    Dim L As Long, i As Long, r As Long, c As Long, fstart As Long, inQ As Boolean, hasQ As Boolean
    Dim ch As String
    L = Len(s)
    ReDim out(1 To RowsUpperBound(s), 1 To N_COLS)
    r = 1: c = 1: i = 1: fstart = 1
    Do While i <= L
        ch = Mid$(s, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid$(s, i + 1, 1) = """" Then
                    i = i + 1
                Else
                    inQ = False
                End If
            End If
        Else
            Select Case ch
                Case """"
                    inQ = True
                    hasQ = True
                Case ","
                    If c <= N_COLS Then out(r, c) = FieldOf(s, fstart, i - fstart, hasQ)
                    c = c + 1
                    fstart = i + 1
                    hasQ = False
                Case vbCr
                    If c <= N_COLS Then out(r, c) = FieldOf(s, fstart, i - fstart, hasQ)
                    r = r + 1
                    c = 1
                    i = i + 1
                    fstart = i + 1
                    hasQ = False
            End Select
        End If
        i = i + 1
    Loop
    If fstart <= L And c <= N_COLS Then out(r, c) = FieldOf(s, fstart, L - fstart + 1, hasQ)
    ParseMid = r
End Function

Private Function ParseSplit(ByRef s As String, ByRef out() As Variant) As Long
    Dim lines() As String, f() As String, r As Long, c As Long
    lines = Split(s, vbCrLf)
    ReDim out(1 To UBound(lines) + 1, 1 To N_COLS)
    For r = 0 To UBound(lines)
        f = Split(lines(r), ",")
        For c = 0 To UBound(f)
            If c < N_COLS Then out(r + 1, c + 1) = f(c)
        Next c
    Next r
    ParseSplit = UBound(lines) + 1
End Function

Private Function G2_Parse(ByVal Mode As Long) As Double
    Dim out() As Variant, nRows As Long
    Select Case Mode
        Case 1: nRows = ParseInStr(m_Text, out)
        Case 2: nRows = ParseMid(m_Text, out)
        Case 3: nRows = ParseSplit(m_Text, out)
    End Select
    G2_Parse = GridChecksum(out, nRows)
End Function

' ---------------------------------------------------------------------------
' G3 write to the sheet
' ---------------------------------------------------------------------------
Private Function G3_Write(ByVal Mode As Long) As Double
    Dim r As Long, c As Long, target As Range
    m_Ws.Cells.Clear
    Set target = m_Ws.Range("A1").Resize(WRITE_ROWS, N_COLS)
    Select Case Mode
        Case 1
            target.Value = m_WriteGrid
        Case 2
            Application.ScreenUpdating = True
            target.Value = m_WriteGrid
            Application.ScreenUpdating = False
        Case 3
            For r = 1 To WRITE_ROWS
                m_Ws.Cells(r, 1).Resize(1, N_COLS).Value = m_RowArr(r)
            Next r
        Case 4
            For r = 1 To WRITE_ROWS
                For c = 1 To N_COLS
                    m_Ws.Cells(r, c).Value = m_WriteGrid(r, c)
                Next c
            Next r
    End Select
    G3_Write = Application.WorksheetFunction.CountA(target)
End Function

' ---------------------------------------------------------------------------
' G4 export
' ---------------------------------------------------------------------------
Private Function LineOf(ByVal r As Long) As String
    Dim parts(0 To N_COLS - 1) As String, c As Long
    For c = 1 To N_COLS
        parts(c - 1) = CsvField(CStr(m_Grid(r, c)))
    Next c
    LineOf = Join(parts, ",")
End Function

Private Sub PutBytes(ByVal Path As String, ByRef b() As Byte)
    Dim f As Long
    On Error Resume Next
    Kill Path
    On Error GoTo 0
    f = FreeFile
    Open Path For Binary Access Write As #f
    Put #f, , b
    Close #f
End Sub

Private Function SizeWithoutBom(ByVal Path As String) As Double
    Dim b() As Byte, n As Long
    n = ReadBytes(Path, b)
    If n >= 3 Then
        If b(0) = &HEF And b(1) = &HBB And b(2) = &HBF Then n = n - 3
    End If
    SizeWithoutBom = n
End Function

Private Function G4_Export(ByVal Mode As Long) As Double
    Dim r As Long, s As String, lines() As String, b() As Byte, st As Object
    Select Case Mode
        Case 1
            For r = 1 To EXPORT_ROWS
                If r > 1 Then s = s & vbCrLf
                s = s & LineOf(r)
            Next r
            b = EncodeUtf8Api(s)
            PutBytes m_ExportPath, b
        Case 2, 3, 4
            ReDim lines(1 To EXPORT_ROWS)
            For r = 1 To EXPORT_ROWS
                lines(r) = LineOf(r)
            Next r
            s = Join(lines, vbCrLf)
            If Mode = 2 Then
                b = EncodeUtf8Api(s)
                PutBytes m_ExportPath, b
            ElseIf Mode = 3 Then
                b = EncodeUtf8Vba(s)
                PutBytes m_ExportPath, b
            Else
                Set st = CreateObject("ADODB.Stream")
                st.Type = 2: st.Charset = "utf-8": st.Open
                st.WriteText s
                st.SaveToFile m_ExportPath, 2
                st.Close
            End If
    End Select
    G4_Export = SizeWithoutBom(m_ExportPath)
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
    ws.Name = "BENCH7_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(m_Lines.Count, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

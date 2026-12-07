Attribute VB_Name = "M_BookBench7"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench7
'------------------------------------------------------------------------------
' PURPOSE
'   Times CSV import and export on a UTF-8 file of about 10 MB (run H in
'   docs/RECOMMENDATIONS.md)
'
' WHY THIS EXISTS
'   The CSV import and export recommendations rest on these timings: run H
'   compares the forms found in a review of three VBA CSV libraries
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import into an empty macro-enabled workbook, save it, then run
'   BENCH7_RunAll (Alt+F8). It checks that no other Excel or GitHub runner
'   job is busy, prints a FACTS section, times every group (1 warm-up + 5
'   measured runs, order alternated) and writes everything to the Immediate
'   window and a new sheet. BENCH7_RunAllForce skips the busy check. Expect
'   2-3 minutes.
'   Groups:
'     - (1) read and decode UTF-8
'     - (2) parse CSV text into a 2-D array
'     - (3) write an array to the sheet
'     - (4) export rows to a UTF-8 CSV file
'   A variant whose result differs from the first one is reported as
'   DIFFERENT: for the parse group that means the variant parses the file
'   wrongly.
'
' ERROR POLICY
'   BENCH7_Run traps any error, prints its number and description, then
'   cleans up and restores the application state. The WMI probes return -1
'   when WMI fails. Deleting the temporary files and the scratch sheet is
'   best-effort.
'
' DEPENDENCIES
'   Excel object model; kernel32 (QueryPerformanceCounter,
'   QueryPerformanceFrequency, MultiByteToWideChar, WideCharToMultiByte);
'   ADODB.Stream and WMI (winmgmts), both late bound
'
' NOTES
'   It works only on temporary files in the TEMP folder and on a scratch
'   sheet named BENCH7_DATA; all of them are deleted at the end.
'   The published output is docs/benchmarks/2026-11-29-csv-results.txt; a
'   change to the code a group times makes those figures stale.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
    #If VBA7 Then
        Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        Private Declare PtrSafe Function MultiByteToWideChar Lib "kernel32" ( _
            ByVal CodePage As Long, _
            ByVal dwFlags As Long, _
            ByVal lpMultiByteStr As LongPtr, _
            ByVal cbMultiByte As Long, _
            ByVal lpWideCharStr As LongPtr, _
            ByVal cchWideChar As Long) As Long
        Private Declare PtrSafe Function WideCharToMultiByte Lib "kernel32" ( _
            ByVal CodePage As Long, _
            ByVal dwFlags As Long, _
            ByVal lpWideCharStr As LongPtr, _
            ByVal cchWideChar As Long, _
            ByVal lpMultiByteStr As LongPtr, _
            ByVal cbMultiByte As Long, _
            ByVal lpDefaultChar As LongPtr, _
            ByVal lpUsedDefaultChar As LongPtr) As Long
    #Else
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        Private Declare Function MultiByteToWideChar Lib "kernel32" ( _
            ByVal CodePage As Long, _
            ByVal dwFlags As Long, _
            ByVal lpMultiByteStr As Long, _
            ByVal cbMultiByte As Long, _
            ByVal lpWideCharStr As Long, _
            ByVal cchWideChar As Long) As Long
        Private Declare Function WideCharToMultiByte Lib "kernel32" ( _
            ByVal CodePage As Long, _
            ByVal dwFlags As Long, _
            ByVal lpWideCharStr As Long, _
            ByVal cchWideChar As Long, _
            ByVal lpMultiByteStr As Long, _
            ByVal cbMultiByte As Long, _
            ByVal lpDefaultChar As Long, _
            ByVal lpUsedDefaultChar As Long) As Long
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'UTF-8 code page and decoder flag
    Private Const CP_UTF8               As Long = 65001 'UTF-8 code page for the API calls
    Private Const MB_ERR_INVALID_CHARS  As Long = 8     'Fail on invalid UTF-8 input

    'Data sizes
    Private Const DATA_ROWS     As Long = 150000    'Data lines in the file, plus a header row
    Private Const N_COLS        As Long = 8         'Fields per line
    Private Const WRITE_ROWS    As Long = 5000      'Rows written to the sheet in group 3
    Private Const EXPORT_ROWS   As Long = 10000     'Rows exported in group 4

    'Run layout
    Private Const RUNS          As Long = 5 'Timed runs per variant
    Private Const GROUPS        As Long = 4 'Benchmark groups
    Private Const MAX_VARIANTS  As Long = 4 'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Group definitions, filled by DefineGroup
    Private m_Name(1 To GROUPS)                     As String   'Group description
    Private m_N(1 To GROUPS)                        As Long     'Size printed as n=
    Private m_Ops(1 To GROUPS)                      As Double   'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                    As Long     'Variants per group
    Private m_Compare(1 To GROUPS)                  As Boolean  'True: variants must return the same result
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String   'Variant labels

    'Test data and scratch objects
    Private m_DataPath      As String       'Temporary 10 MB UTF-8 CSV file
    Private m_ExportPath    As String       'Temporary export file of group 4
    Private m_BadPath       As String       'Temporary file of invalid UTF-8 (FACTS)
    Private m_Bytes()       As Byte         'Bytes of the data file
    Private m_ByteCount     As Long         'Size of the data file in bytes
    Private m_Text          As String       'Decoded text of the data file
    Private m_Grid()        As Variant      'EXPORT_ROWS x N_COLS field values
    Private m_WriteGrid()   As Variant      'WRITE_ROWS x N_COLS
    Private m_RowArr()      As Variant      'WRITE_ROWS one-row arrays
    Private m_Ws            As Worksheet    'Scratch sheet BENCH7_DATA
    Private m_Lines         As Collection   'Report lines, written to a sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH7_RunAll()

'
'------------------------------------------------------------------------------
'                            RUN THE CSV BENCHMARK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of the CSV benchmark when the machine is idle
'
' WHY THIS EXISTS
'   The macro to start from Alt+F8; it refuses to run on a busy machine so
'   that the timings are not noisy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH7_Run without forcing, so a busy pre-flight stops the run
'
' ERROR POLICY
'   None here; BENCH7_Run reports and handles errors
'
' DEPENDENCIES
'   BENCH7_Run
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run without forcing
        BENCH7_Run False

End Sub

Public Sub BENCH7_RunAllForce()

'
'------------------------------------------------------------------------------
'                     RUN THE CSV BENCHMARK EVEN WHEN BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of the CSV benchmark, skipping the busy check
'
' WHY THIS EXISTS
'   Lets a run go ahead when the pre-flight reports another Excel, a runner
'   job or a busy CPU
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH7_Run with Force = True; the report notes that results may
'   be noisy
'
' ERROR POLICY
'   None here; BENCH7_Run reports and handles errors
'
' DEPENDENCIES
'   BENCH7_Run
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run even when the machine is busy
        BENCH7_Run True

End Sub

Private Sub BENCH7_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                RUN THE PRE-FLIGHT, THE FACTS AND EVERY GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight, the FACTS section and every timed group, then
'   prints the report and saves it to a sheet
'
' WHY THIS EXISTS
'   The two entry points share one run that differs only in the busy check
'
' INPUTS
'   Force
'     True to run even when the pre-flight finds the machine busy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - saves ScreenUpdating, EnableEvents and Calculation
'   - prints the Excel version and bitness, then stops if Preflight says
'     the machine is busy
'   - turns screen updating and events off, sets calculation to manual
'   - builds the data (Setup) and prints the FACTS section
'   - per group: one warm-up run of each variant, then RUNS timed runs of
'     each variant, the variant order reversed on every even run; each run
'     is timed with QueryPerformanceCounter
'   - prints per variant the median ms, ns per operation, the ratio to the
'     fastest median, the spread and the result check
'   - cleans up, restores the application state and writes the report
'     sheet
'
' ERROR POLICY
'   Any error jumps to Fail, which prints the error number and description
'   and resumes at Finish, so cleanup, restore and the report always run
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, Median, MinOf, MaxOf, Pad, PadL,
'   Bitness, Say, CleanupAll, WriteSheet, QueryPerformanceFrequency,
'   QueryPerformanceCounter
'
' NOTES
'   In a compared group, the result column says "same" or
'   "DIFFERENT <value> vs <first variant>"; otherwise it prints the
'   checksum.
'   Every run, warm-up included, is compared with the warm-up of variant 1
'   (groups marked "compare") or with the variant's own warm-up (the other
'   groups, printed as UNSTABLE); the first difference is kept. The
'   published run used the earlier check of the last run only: see
'   "Result checks" in docs/RECOMMENDATIONS.md
'   spread % = (slowest - fastest run) / median; above 20 the run is noisy.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.BENCH7_Run"

    Dim PrevScreenUpdating  As Boolean  'ScreenUpdating before the run
    Dim PrevEnableEvents    As Boolean  'EnableEvents before the run
    Dim PrevCalculation     As Long     'Calculation mode before the run
    Dim GroupNo             As Long     'Current group
    Dim VariantNo           As Long     'Current variant
    Dim RunNo               As Long     'Current timed run
    Dim Slot                As Long     'Position of the variant in this run's order
    Dim TickFrequency       As Currency 'Performance counter ticks per second
    Dim StartTick           As Currency 'Counter before the run
    Dim EndTick             As Currency 'Counter after the run
    Dim RunTimes()          As Double   'Seconds per variant and run
    Dim Checks()            As Double   'Warm-up checksum per variant
    Dim RunCheck            As Double   'Checksum of the current timed run
    Dim ExpectedCheck       As Double   'Checksum the current run must match
    Dim IsDifferent()       As Boolean  'True once a variant differed
    Dim FirstBadValue()     As Double   'First differing checksum per variant
    Dim Medians()           As Double   'Median seconds per variant
    Dim FastestMedian       As Double   'Lowest median in the group
    Dim SpreadPercent       As Double   'Run-to-run spread of one variant
    Dim ReportLine          As String   'One formatted result line
    Dim Verdict             As String   'Result column text

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the application state restored at the end
        PrevScreenUpdating = Application.ScreenUpdating
        PrevEnableEvents = Application.EnableEvents
        PrevCalculation = Application.Calculation
    'Report any error, then clean up
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE HEADER AND CHECK THE MACHINE
'------------------------------------------------------------------------------
    'Start the report with the date and the Excel build
        Set m_Lines = New Collection
        Say "M_BookBench7  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE EXCEL AND THE DATA
'------------------------------------------------------------------------------
    'Keep Excel from redrawing, raising events or recalculating
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the data, print the facts and read the counter frequency
        Setup
        Facts
        QueryPerformanceFrequency TickFrequency

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group, then print one line per variant
        For GroupNo = 1 To GROUPS
            ReDim RunTimes(1 To m_Count(GroupNo), 1 To RUNS)
            ReDim Checks(1 To m_Count(GroupNo))
            ReDim IsDifferent(1 To m_Count(GroupNo))
            ReDim FirstBadValue(1 To m_Count(GroupNo))
            ReDim Medians(1 To m_Count(GroupNo))
            'Warm-up run of every variant
            For VariantNo = 1 To m_Count(GroupNo)
                Checks(VariantNo) = RunCase(GroupNo, VariantNo)
            Next VariantNo
            'The warm-up of each variant is compared with that of variant 1
            If m_Compare(GroupNo) Then
                For VariantNo = 2 To m_Count(GroupNo)
                    If Checks(VariantNo) <> Checks(1) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = Checks(VariantNo)
                    End If
                Next VariantNo
            End If
            'Timed runs; the variant order is reversed on every even run
            For RunNo = 1 To RUNS
                For Slot = 1 To m_Count(GroupNo)
                    If RunNo Mod 2 = 1 Then VariantNo = Slot Else VariantNo = m_Count(GroupNo) + 1 - Slot
                    QueryPerformanceCounter StartTick
                    RunCheck = RunCase(GroupNo, VariantNo)
                    QueryPerformanceCounter EndTick
                    RunTimes(VariantNo, RunNo) = (EndTick - StartTick) / TickFrequency
                    'Every timed run is checked; the first difference is kept
                    If m_Compare(GroupNo) Then ExpectedCheck = Checks(1) Else ExpectedCheck = Checks(VariantNo)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantNo) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = RunCheck
                    End If
                Next Slot
            Next RunNo

            'Median of each variant and the fastest median
            FastestMedian = 0
            For VariantNo = 1 To m_Count(GroupNo)
                Medians(VariantNo) = Median(RunTimes, VariantNo)
                If FastestMedian = 0 Or Medians(VariantNo) < FastestMedian Then _
                    FastestMedian = Medians(VariantNo)
            Next VariantNo

            'Group title and column headings
            Say ""
            Say "G" & GroupNo & "  " & m_Name(GroupNo) & "  (n=" & Format$(m_N(GroupNo), "#,##0") & ")"
            Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            'One line per variant
            For VariantNo = 1 To m_Count(GroupNo)
                SpreadPercent = (MaxOf(RunTimes, VariantNo) - MinOf(RunTimes, VariantNo)) / _
                    Medians(VariantNo) * 100
                If m_Compare(GroupNo) Then
                    If IsDifferent(VariantNo) Then Verdict = "DIFFERENT " & FirstBadValue(VariantNo) & " vs " & Checks(1) Else _
                        Verdict = "same"
                ElseIf IsDifferent(VariantNo) Then
                    Verdict = "UNSTABLE " & FirstBadValue(VariantNo) & " vs " & Checks(VariantNo)
                Else
                    Verdict = "checksum " & Checks(VariantNo)
                End If
                ReportLine = "    " & Pad(m_Label(GroupNo, VariantNo), 44) & _
                    PadL(Format$(Medians(VariantNo) * 1000, "0.000"), 11) & _
                    PadL(Format$(Medians(VariantNo) / m_Ops(GroupNo) * 1000000000#, "0.0"), 13) & _
                    PadL(Format$(Medians(VariantNo) / FastestMedian, "0.00"), 11) & _
                    PadL(Format$(SpreadPercent, "0"), 10) & "  " & Verdict
                Say ReportLine
            Next VariantNo
        Next GroupNo
    'Explain the spread column
        Say ""
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Remove the scratch data and restore the application state
        CleanupAll
        Application.Calculation = PrevCalculation
        Application.EnableEvents = PrevEnableEvents
        Application.ScreenUpdating = PrevScreenUpdating
    'Save the report to a new sheet
        WriteSheet
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Print the error, then clean up through Finish
        Say "ERROR " & Err.Number & ": " & Err.Description
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                         FACTS: BEHAVIOUR, NOT TIMING
'
'------------------------------------------------------------------------------
'

Private Sub Facts()

'
'------------------------------------------------------------------------------
'                          PRINT THE BEHAVIOUR FACTS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints untimed facts about the data file, invalid UTF-8 and the string
'   conversions of Range.Value
'
' WHY THIS EXISTS
'   Run H records behaviour as well as speed: what each decoder does with
'   invalid UTF-8 and how Excel converts text written through Range.Value
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - prints the size of the data file in bytes, characters and lines
'   - decodes the bytes 41 C3 28 42 with MultiByteToWideChar
'     (MB_ERR_INVALID_CHARS) and prints its result and Err.LastDllError
'   - decodes the same bytes with the VBA decoder and prints its result
'   - writes the bytes to m_BadPath, reads them back with ADODB.Stream as
'     UTF-8 and prints the character codes returned
'   - writes five probe strings to A1 of the scratch sheet and prints the
'     type and value Excel stored, then clears the sheet
'
' ERROR POLICY
'   No handling here; an error goes to the handler of BENCH7_Run
'
' DEPENDENCIES
'   DecodeUtf8Api, DecodeUtf8Vba, Say, ADODB.Stream (late bound), the
'   scratch sheet m_Ws, Setup having filled m_ByteCount, m_Text, m_BadPath
'
' NOTES
'   1113 is the Windows error for no Unicode translation; 65533 is the
'   Unicode replacement character
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.Facts"

    Dim BadBytes()      As Byte     'Four bytes of invalid UTF-8
    Dim FileNumber      As Long     'File handle for the invalid bytes
    Dim DecodedText     As String   'Text returned by each decoder
    Dim DecodeOk        As Boolean  'Success flag of a decoder
    Dim DllErrorCode    As Long     'Err.LastDllError after the API decoder
    Dim AdoStream       As Object   'ADODB.Stream, late bound
    Dim LoopIndex       As Long     'Character or probe index
    Dim ProbeValues     As Variant  'Strings written to a cell
    Dim CharCodes       As String   'Character codes read back by ADODB.Stream

'------------------------------------------------------------------------------
' PRINT THE DATA FILE SIZE
'------------------------------------------------------------------------------
    'Open the FACTS section with the size of the data file
        Say ""
        Say "FACTS"
        Say "  Data file: " & Format$(m_ByteCount, "#,##0") & " bytes, " & _
            Format$(Len(m_Text), "#,##0") & _
            " characters, " & Format$(DATA_ROWS + 1, "#,##0") & " lines of " & N_COLS & " fields"

'------------------------------------------------------------------------------
' DECODE INVALID UTF-8
'------------------------------------------------------------------------------
    'Build invalid UTF-8: C3 28 is a lead byte followed by a non-continuation byte
        ReDim BadBytes(0 To 3)
        BadBytes(0) = &H41
        BadBytes(1) = &HC3
        BadBytes(2) = &H28
        BadBytes(3) = &H42
    'Decode it with the API and print the error code
        DecodeOk = DecodeUtf8Api(BadBytes, 0, 4, DecodedText)
        DllErrorCode = Err.LastDllError
        Say "  Invalid UTF-8 (41 C3 28 42): MultiByteToWideChar with MB_ERR_INVALID_CHARS -> ok = " & _
            DecodeOk & ", Err.LastDllError = " & DllErrorCode & " (1113 = no Unicode translation)"
    'Decode the same bytes with the VBA decoder
        DecodeOk = DecodeUtf8Vba(BadBytes, 4, DecodedText)
        Say "  Same bytes, VBA decoder -> ok = " & DecodeOk
    'Write the bytes to a file
        FileNumber = FreeFile
        Open m_BadPath For Binary Access Write As #FileNumber
        Put #FileNumber, , BadBytes
        Close #FileNumber
    'Read the file back as UTF-8 text through ADODB.Stream
        Set AdoStream = CreateObject("ADODB.Stream")
        AdoStream.Type = 2
        AdoStream.Charset = "utf-8"
        AdoStream.Open
        AdoStream.LoadFromFile m_BadPath
        DecodedText = AdoStream.ReadText
        AdoStream.Close
    'Print the character codes it returned
        CharCodes = vbNullString
        For LoopIndex = 1 To Len(DecodedText)
            CharCodes = CharCodes & " " & AscW(Mid$(DecodedText, LoopIndex, 1))
        Next LoopIndex
        Say "  Same bytes, ADODB.Stream -> no error, " & Len(DecodedText) & " characters, codes:" & _
            CharCodes & "  (65533 = replacement character)"

'------------------------------------------------------------------------------
' SHOW HOW RANGE.VALUE CONVERTS STRINGS
'------------------------------------------------------------------------------
    'Write each probe string to a cell and print what the cell holds
        ProbeValues = Array("2026-11-29", "1234.56", "1,5", "007", "1e3")
        For LoopIndex = 0 To UBound(ProbeValues)
            m_Ws.Cells(1, 1).Value = ProbeValues(LoopIndex)
            Say "  Range.Value = """ & ProbeValues(LoopIndex) & """ -> " & _
                TypeName(m_Ws.Cells(1, 1).Value) & " " & _
                CStr(m_Ws.Cells(1, 1).Value)
        Next LoopIndex
    'Clear the scratch sheet
        m_Ws.Cells.Clear

End Sub

'
'------------------------------------------------------------------------------
'
'                PRE-FLIGHT: OTHER EXCEL, RUNNER JOBS, CPU LOAD
'
'------------------------------------------------------------------------------
'

Private Function Preflight(ByVal Force As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                        CHECK THAT THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Decides whether the benchmark may run, from other Excel instances,
'   GitHub runner jobs and the CPU load
'
' WHY THIS EXISTS
'   Timings taken while another Excel, a runner job or a busy CPU competes
'   for the machine are noisy
'
' INPUTS
'   Force
'     True to run even when the machine is busy
'
' RETURNS
'   True when the machine is idle or Force is True; False otherwise
'
' BEHAVIOR
'   - counts EXCEL.EXE and Runner.Worker.exe processes and samples the CPU
'   - prints the counts and the CPU average and maximum
'   - busy when more than one Excel runs, any runner job runs, the CPU
'     average is above 10% or its maximum above 30%
'   - prints why it is busy and whether it runs anyway
'
' ERROR POLICY
'   None raised here; ProcessCount and CpuLoad return -1 when WMI fails,
'   which does not count as busy
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
'
' NOTES
'   CpuLoad takes about six seconds
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.Preflight"

    Dim ExcelCount  As Long     'Running EXCEL.EXE processes
    Dim RunnerCount As Long     'Running Runner.Worker.exe processes
    Dim CpuAverage  As Double   'Average CPU load in percent
    Dim CpuPeak     As Double   'Highest CPU load sample in percent
    Dim BusyReasons As String   'Why the machine is busy, empty when idle

'------------------------------------------------------------------------------
' MEASURE THE MACHINE
'------------------------------------------------------------------------------
    'Count the processes and sample the CPU
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
        CpuLoad CpuAverage, CpuPeak
    'Print what was found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuPeak, "0") & "%"
    'Collect every reason the machine is busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuPeak > 30 Then BusyReasons = BusyReasons & " CPU is busy;"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Run when idle or forced, otherwise say why not
        If Len(BusyReasons) = 0 Then
            Preflight = True
        ElseIf Force Then
            Say "Busy:" & BusyReasons & " running anyway (forced). Results may be noisy."
            Preflight = True
        Else
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH7_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                       COUNT RUNNING PROCESSES BY NAME
'------------------------------------------------------------------------------
' PURPOSE
'   Returns how many processes with the given executable name are running
'
' INPUTS
'   ExeName
'     Executable file name, for example EXCEL.EXE
'
' RETURNS
'   The process count from WMI, or -1 when the WMI query fails
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WmiService  As Object   'WMI service, late bound
    Dim ProcessList As Object   'Win32_Process rows that match

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 when WMI fails
        On Error GoTo Fail

'------------------------------------------------------------------------------
' QUERY WMI
'------------------------------------------------------------------------------
    'Count the processes with this executable name
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
        Set ProcessList = WmiService.ExecQuery( _
            "SELECT ProcessId FROM Win32_Process WHERE Name = '" & ExeName & "'")
        ProcessCount = ProcessList.Count

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report the failure as -1
        ProcessCount = -1

End Function

Private Sub CpuLoad(ByRef AvgOut As Double, ByRef MaxOut As Double)

'
'------------------------------------------------------------------------------
'                             SAMPLE THE CPU LOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Measures the average and the highest total CPU load over about six
'   seconds
'
' WHY THIS EXISTS
'   The pre-flight refuses to run on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent, or -1 when WMI fails
'
'   MaxOut
'     Receives the highest sampled load in percent, or -1 when WMI fails
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - reads PercentProcessorTime of the _Total processor six times, one
'     second apart
'   - ignores the first sample; averages the other five and keeps their
'     maximum
'
' ERROR POLICY
'   Any error sets both outputs to -1; nothing is raised
'
' DEPENDENCIES
'   WMI (winmgmts, Win32_PerfFormattedData_PerfOS_Processor),
'   Application.Wait
'
' NOTES
'   MaxOut is only raised, never reset: the caller passes 0
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.CpuLoad"

    Dim WmiService  As Object   'WMI service, late bound
    Dim SampleSet   As Object   'Rows returned by one query
    Dim Sample      As Object   'One row of SampleSet
    Dim SampleNo    As Long     'Sample counter, 1 to 6
    Dim LoadTotal   As Double   'Sum of the counted samples
    Dim SampleCount As Long     'Samples counted in the average
    Dim LoadPercent As Double   'Load of the current sample

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 when WMI fails
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Take six samples one second apart; the first one is not counted
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
        For SampleNo = 1 To 6
            Set SampleSet = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each Sample In SampleSet
                LoadPercent = CDbl(Sample.PercentProcessorTime)
            Next Sample
            If SampleNo > 1 Then
                LoadTotal = LoadTotal + LoadPercent
                SampleCount = SampleCount + 1
                If LoadPercent > MaxOut Then MaxOut = LoadPercent
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleNo

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Average the counted samples
        If SampleCount > 0 Then AvgOut = LoadTotal / SampleCount

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report the failure as -1
        AvgOut = -1
        MaxOut = -1

End Sub

'
'------------------------------------------------------------------------------
'
'                               GROUPS AND DATA
'
'------------------------------------------------------------------------------
'

Private Sub Setup()

'
'------------------------------------------------------------------------------
'                  BUILD THE TEST DATA AND DEFINE THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the 10 MB UTF-8 data file, loads it, prepares the arrays the
'   groups use and defines the four groups
'
' WHY THIS EXISTS
'   Every group must start from the same data, built once before timing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - sets the three temporary paths in TEMP and deletes old files
'   - adds the scratch sheet BENCH7_DATA
'   - builds DATA_ROWS lines of N_COLS fields (accented names, the euro
'     sign, fields with commas and doubled quotes) plus a header line, and
'     keeps the first EXPORT_ROWS rows of values in m_Grid
'   - writes the file as UTF-8, no byte-order mark, no trailing line break,
'     and decodes it into m_Text
'   - fills m_WriteGrid and the one-row arrays m_RowArr for group 3
'   - defines the groups and their variant labels
'
' ERROR POLICY
'   Raises vbObjectError + 7 when the data written is not valid UTF-8; other
'   errors propagate to BENCH7_Run
'
' DEPENDENCIES
'   CleanupFiles, CsvField, EncodeUtf8Api, DecodeUtf8Api, DefineGroup,
'   ThisWorkbook
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.Setup"

    Dim RowNo                       As Long     'Data row
    Dim ColNo                       As Long     'Field
    Dim CsvLines()                  As String   'Lines of the data file
    Dim FieldValues(1 To N_COLS)    As String   'Field values of one row
    Dim FieldParts(0 To N_COLS - 1) As String   'CSV-quoted fields of one row
    Dim CompanyNames                As Variant  'Names, some with accents, commas or quotes
    Dim Currencies                  As Variant  'Currency codes
    Dim FileNumber                  As Long     'File handle for the data file
    Dim RowArray()                  As Variant  'One row as a 1 x N_COLS array

'------------------------------------------------------------------------------
' PREPARE THE FILES AND THE SHEET
'------------------------------------------------------------------------------
    'Set the temporary paths and remove files left by an earlier run
        m_DataPath = Environ$("TEMP") & "\M_BookBench7_data.csv"
        m_ExportPath = Environ$("TEMP") & "\M_BookBench7_export.csv"
        m_BadPath = Environ$("TEMP") & "\M_BookBench7_bad.txt"
        CleanupFiles
    'Add the scratch sheet
        Set m_Ws = ThisWorkbook.Worksheets.Add
        m_Ws.Name = "BENCH7_DATA"

'------------------------------------------------------------------------------
' BUILD THE CSV LINES
'------------------------------------------------------------------------------
    'Names and currencies the rows cycle through
        CompanyNames = Array("Societ" & ChrW(224) & " Alfa", "B" & ChrW(234) & "ta & Fils", _
                             ChrW(216) & "resund AB", _
                             "Caf" & ChrW(233) & " " & ChrW(8364) & " Co", "Rossi, Bianchi & C.", _
                             "Il ""Grande"" Srl", _
                             "M" & ChrW(252) & "ller GmbH", "Plain Name Ltd")
        Currencies = Array("EUR", "USD", "GBP", "CHF")
    'Header line, then one CSV line per row; the first rows are also kept as values
        ReDim CsvLines(0 To DATA_ROWS)
        CsvLines(0) = "id,date,ccy,amount,rate,name,notional,flag"
        ReDim m_Grid(1 To EXPORT_ROWS, 1 To N_COLS)
        For RowNo = 1 To DATA_ROWS
            FieldValues(1) = "T" & Format$(RowNo, "000000")
            FieldValues(2) = Format$(DateSerial(2026, 1, 1) + (RowNo Mod 365), "yyyy-mm-dd")
            FieldValues(3) = Currencies(RowNo Mod 4)
            FieldValues(4) = CStr((RowNo * 7919) Mod 1000000) & "." & Format$(RowNo Mod 100, "00")
            FieldValues(5) = "0.0" & Format$(RowNo Mod 1000, "000")
            FieldValues(6) = CompanyNames(RowNo Mod 8)
            FieldValues(7) = CStr(CDbl(RowNo) * 1000)
            If RowNo Mod 3 = 0 Then FieldValues(8) = "Y" Else FieldValues(8) = "N"
            For ColNo = 1 To N_COLS
                FieldParts(ColNo - 1) = CsvField(FieldValues(ColNo))
                If RowNo <= EXPORT_ROWS Then m_Grid(RowNo, ColNo) = FieldValues(ColNo)
            Next ColNo
            CsvLines(RowNo) = Join(FieldParts, ",")
        Next RowNo

'------------------------------------------------------------------------------
' WRITE AND LOAD THE DATA FILE
'------------------------------------------------------------------------------
    'Write the data file as UTF-8, no byte-order mark, no trailing line break
        m_Bytes = EncodeUtf8Api(Join(CsvLines, vbCrLf))
        Erase CsvLines
        FileNumber = FreeFile
        Open m_DataPath For Binary Access Write As #FileNumber
        Put #FileNumber, , m_Bytes
        Close #FileNumber
    'Decode the bytes into m_Text, which must succeed
        m_ByteCount = UBound(m_Bytes) + 1
        If Not DecodeUtf8Api(m_Bytes, 0, m_ByteCount, m_Text) Then _
            Err.Raise vbObjectError + 7, , "test data is not valid UTF-8"

'------------------------------------------------------------------------------
' PREPARE THE ARRAYS OF GROUP 3
'------------------------------------------------------------------------------
    'Copy the first rows into one block and into one-row arrays
        ReDim m_WriteGrid(1 To WRITE_ROWS, 1 To N_COLS)
        ReDim m_RowArr(1 To WRITE_ROWS)
        For RowNo = 1 To WRITE_ROWS
            ReDim RowArray(1 To 1, 1 To N_COLS)
            For ColNo = 1 To N_COLS
                m_WriteGrid(RowNo, ColNo) = m_Grid(RowNo, ColNo)
                RowArray(1, ColNo) = m_Grid(RowNo, ColNo)
            Next ColNo
            m_RowArr(RowNo) = RowArray
        Next RowNo

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Group 1: read and decode
        DefineGroup 1, "read the 10 MB file and decode UTF-8", 1, m_ByteCount, True, _
            Array("Get + VBA byte-loop decoder (validating)", "Get + MultiByteToWideChar (validating)", _
                  "ADODB.Stream LoadFromFile + ReadText (no validation)")
    'Group 2: parse
        DefineGroup 2, "parse the CSV text into a 2-D array (150,001 x 8)", 1, _
            CDbl(DATA_ROWS + 1) * N_COLS, True, _
            Array("InStr jumps (RFC 4180 quotes)", "Mid$ character loop (RFC 4180 quotes)", _
                  "Split lines + Split fields (no quote support)")
    'Group 3: write to the sheet
        DefineGroup 3, "write 5,000 x 8 values to the sheet", 1, CDbl(WRITE_ROWS) * N_COLS, True, _
            Array("one Range.Value, ScreenUpdating off", "one Range.Value, ScreenUpdating on", _
                  "one Range.Value per row", "one Cells(r, c).Value per cell")
    'Group 4: export
        DefineGroup 4, "export 10,000 rows to a UTF-8 CSV file", 1, EXPORT_ROWS, True, _
            Array("S = S & line, encode by API, Put", "Join lines, encode by API, Put", _
                  "Join lines, encode by VBA loop, Put", _
                  "Join lines, ADODB.Stream SaveToFile (BOM removed from count)")

End Sub

Private Sub CleanupFiles()

'
'------------------------------------------------------------------------------
'                          DELETE THE TEMPORARY FILES
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the data, export and invalid-UTF-8 files when their paths are
'   set
'
' ERROR POLICY
'   Best-effort: a missing or locked file is ignored
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE THE FILES
'------------------------------------------------------------------------------
    'Ignore files that do not exist
        On Error Resume Next
        If Len(m_DataPath) > 0 Then Kill m_DataPath
        If Len(m_ExportPath) > 0 Then Kill m_ExportPath
        If Len(m_BadPath) > 0 Then Kill m_BadPath
        On Error GoTo 0

End Sub

Private Sub CleanupAll()

'
'------------------------------------------------------------------------------
'                   REMOVE THE FILES, THE SHEET AND THE DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the temporary files and the scratch sheet and frees the large
'   data held in the module
'
' ERROR POLICY
'   Best-effort: errors are ignored
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAN UP
'------------------------------------------------------------------------------
    'Delete the temporary files
        CleanupFiles
    'Delete the scratch sheet without the confirmation prompt
        On Error Resume Next
        If Not m_Ws Is Nothing Then
            Application.DisplayAlerts = False
            m_Ws.Delete
            Application.DisplayAlerts = True
        End If
    'Release the sheet and the data
        Set m_Ws = Nothing
        m_Text = vbNullString
        Erase m_Bytes
        On Error GoTo 0

End Sub

Private Sub DefineGroup( _
    ByVal g As Long, _
    ByVal GroupName As String, _
    ByVal n As Long, _
    ByVal Ops As Double, _
    ByVal DoCompare As Boolean, _
    ByVal Labels As Variant)
'
'------------------------------------------------------------------------------
'                               DEFINE ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the description, size, operation count, comparison flag and
'   variant labels of one group
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Description printed in the group title
'
'   n
'     Size printed as n=
'
'   Ops
'     Operations per run, used for ns/op
'
'   DoCompare
'     True when every variant must return the same result
'
'   Labels
'     Array of variant labels, one per variant
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LabelNo As Long 'Variant number

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the group fields
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
        m_Compare(g) = DoCompare
    'Store one label per variant
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelNo = 1 To m_Count(g)
            m_Label(g, LabelNo) = Labels(LBound(Labels) + LabelNo - 1)
        Next LabelNo

End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         RUN ONE VARIANT OF ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Runs variant v of group g and returns its result check
'
' INPUTS
'   g
'     Group number
'
'   v
'     Variant number within the group
'
' RETURNS
'   The checksum the group procedure returns; 0 for an unknown group
'
' NOTES
'   Called inside the timed window: the dispatch is part of every timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DISPATCH
'------------------------------------------------------------------------------
    'Call the procedure of the group
        Select Case g
            Case 1
                RunCase = G1_Decode(v)
            Case 2
                RunCase = G2_Parse(v)
            Case 3
                RunCase = G3_Write(v)
            Case 4
                RunCase = G4_Export(v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                                UTF-8 HELPERS
'
'------------------------------------------------------------------------------
'

Private Function DecodeUtf8Api( _
    ByRef b() As Byte, _
    ByVal First As Long, _
    ByVal Count As Long, _
    ByRef Txt As String) As Boolean
'
'------------------------------------------------------------------------------
'                      DECODE UTF-8 WITH THE WINDOWS API
'------------------------------------------------------------------------------
' PURPOSE
'   Decodes Count bytes of UTF-8 from b(First) into Txt with
'   MultiByteToWideChar, rejecting invalid input
'
' INPUTS
'   b
'     Byte array holding the UTF-8 data
'
'   First
'     Index of the first byte to decode
'
'   Count
'     Number of bytes to decode
'
'   Txt
'     Receives the decoded text; empty when decoding fails
'
' RETURNS
'   True when the bytes are valid UTF-8 (or Count <= 0); False otherwise,
'   with Err.LastDllError set by the API
'
' NOTES
'   Two calls: the first measures the length, the second fills Txt
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharCount   As Long 'UTF-16 characters the bytes decode to

'------------------------------------------------------------------------------
' DECODE
'------------------------------------------------------------------------------
    'Nothing to decode is a success
        Txt = vbNullString
        If Count <= 0 Then DecodeUtf8Api = True: Exit Function
    'Measure the decoded length; 0 means invalid input
        CharCount = MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(First)), Count, 0, 0)
        If CharCount = 0 Then Exit Function
    'Decode into a buffer of that length
        Txt = String$(CharCount, vbNullChar)
        DecodeUtf8Api = (MultiByteToWideChar(CP_UTF8, MB_ERR_INVALID_CHARS, VarPtr(b(First)), Count, _
                                             StrPtr(Txt), CharCount) = CharCount)

End Function

Private Function DecodeUtf8Vba( _
    ByRef b() As Byte, _
    ByVal Count As Long, _
    ByRef Txt As String) As Boolean
'
'------------------------------------------------------------------------------
'                          DECODE UTF-8 IN PLAIN VBA
'------------------------------------------------------------------------------
' PURPOSE
'   Validating decoder in plain VBA: decodes Count bytes of UTF-8 into Txt
'   and rejects bad lead and continuation bytes
'
' WHY THIS EXISTS
'   The VBA-only variant of group 1, timed against MultiByteToWideChar and
'   ADODB.Stream
'
' INPUTS
'   b
'     Byte array holding the UTF-8 data, from index 0
'
'   Count
'     Number of bytes to decode
'
'   Txt
'     Receives the decoded text; empty when decoding fails
'
' RETURNS
'   True when the bytes decode (or Count <= 0); False on a bad lead byte, a
'   bad continuation byte or a sequence cut off at the end
'
' BEHAVIOR
'   - reads the lead byte to know how many continuation bytes follow
'   - checks and adds each continuation byte to the code point
'   - writes the code point as one UTF-16 unit, or as a surrogate pair
'     above U+FFFF
'   - trims the buffer and assigns it to Txt
'
' ERROR POLICY
'   Invalid input returns False; nothing is raised
'
' DEPENDENCIES
'   WriteUnit
'
' NOTES
'   A simplified check: it does not reject overlong forms or surrogates.
'   Timed in group 1 (variant 1); the loop is kept exactly as measured.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Utf16Bytes()    As Byte 'UTF-16 output buffer
    Dim ByteNo          As Long 'Next input byte
    Dim ContNo          As Long 'Continuation byte within the sequence
    Dim OutPos          As Long 'Next free byte in the output
    Dim LeadByte        As Long 'First byte of the sequence
    Dim ContNeeded      As Long 'Continuation bytes the lead byte announces
    Dim CodePoint       As Long 'Code point being decoded
    Dim FollowByte      As Long 'Current continuation byte

'------------------------------------------------------------------------------
' DECODE
'------------------------------------------------------------------------------
    'Nothing to decode is a success
        Txt = vbNullString
        If Count <= 0 Then DecodeUtf8Vba = True: Exit Function
    'Decode one sequence per pass
        ReDim Utf16Bytes(0 To 2 * Count - 1)
        Do While ByteNo < Count
            LeadByte = b(ByteNo)
            If LeadByte < &H80 Then
                ContNeeded = 0
                CodePoint = LeadByte
            ElseIf LeadByte >= &HC2 And LeadByte <= &HDF Then
                ContNeeded = 1
                CodePoint = LeadByte And &H1F
            ElseIf LeadByte >= &HE0 And LeadByte <= &HEF Then
                ContNeeded = 2
                CodePoint = LeadByte And &HF
            ElseIf LeadByte >= &HF0 And LeadByte <= &HF4 Then
                ContNeeded = 3
                CodePoint = LeadByte And &H7
            Else
                Exit Function
            End If
            If ByteNo + ContNeeded >= Count Then
                If ContNeeded > 0 Then Exit Function
            End If
            For ContNo = 1 To ContNeeded
                FollowByte = b(ByteNo + ContNo)
                If (FollowByte And &HC0) <> &H80 Then Exit Function
                CodePoint = CodePoint * 64 + (FollowByte And &H3F)
            Next ContNo
            ByteNo = ByteNo + 1 + ContNeeded
            If CodePoint >= &H10000 Then
                CodePoint = CodePoint - &H10000
                WriteUnit Utf16Bytes, OutPos, &HD800 + (CodePoint \ 1024)
                WriteUnit Utf16Bytes, OutPos, &HDC00 + (CodePoint And 1023)
            Else
                WriteUnit Utf16Bytes, OutPos, CodePoint
            End If
        Loop

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Trim the buffer and return the text
        ReDim Preserve Utf16Bytes(0 To OutPos - 1)
        Txt = Utf16Bytes
        DecodeUtf8Vba = True

End Function

Private Sub WriteUnit(ByRef u() As Byte, ByRef k As Long, ByVal unit As Long)

'
'------------------------------------------------------------------------------
'                            WRITE ONE UTF-16 UNIT
'------------------------------------------------------------------------------
' PURPOSE
'   Writes one UTF-16 code unit at byte k of u, low byte first, and moves k
'   on by two
'
' INPUTS
'   u
'     UTF-16 output buffer
'
'   k
'     Next free byte; advanced by 2
'
'   unit
'     Code unit to write, 0 to &HFFFF
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Low byte, high byte, then advance
        u(k) = unit And &HFF
        u(k + 1) = unit \ 256
        k = k + 2

End Sub

Private Function EncodeUtf8Api(ByRef Txt As String) As Byte()

'
'------------------------------------------------------------------------------
'                      ENCODE UTF-8 WITH THE WINDOWS API
'------------------------------------------------------------------------------
' PURPOSE
'   Encodes Txt as UTF-8 bytes with WideCharToMultiByte
'
' INPUTS
'   Txt
'     Text to encode
'
' RETURNS
'   The UTF-8 bytes, no byte-order mark; an unallocated array for empty
'   text
'
' NOTES
'   Two calls: the first measures the length, the second fills the buffer
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ByteLength  As Long 'Length of the UTF-8 output
    Dim Utf8Bytes() As Byte 'UTF-8 output buffer

'------------------------------------------------------------------------------
' ENCODE
'------------------------------------------------------------------------------
    'Empty text gives an empty array
        If Len(Txt) = 0 Then
            EncodeUtf8Api = Utf8Bytes
            Exit Function
        End If
    'Measure the length, then encode into a buffer of that size
        ByteLength = WideCharToMultiByte(CP_UTF8, 0, StrPtr(Txt), Len(Txt), 0, 0, 0, 0)
        ReDim Utf8Bytes(0 To ByteLength - 1)
        WideCharToMultiByte CP_UTF8, 0, StrPtr(Txt), Len(Txt), VarPtr(Utf8Bytes(0)), ByteLength, 0, 0
        EncodeUtf8Api = Utf8Bytes

End Function

Private Function EncodeUtf8Vba(ByRef Txt As String) As Byte()

'
'------------------------------------------------------------------------------
'                          ENCODE UTF-8 IN PLAIN VBA
'------------------------------------------------------------------------------
' PURPOSE
'   Encodes Txt as UTF-8 bytes in plain VBA
'
' WHY THIS EXISTS
'   The VBA-only encoder of group 4 (variant 3), timed against
'   WideCharToMultiByte and ADODB.Stream
'
' INPUTS
'   Txt
'     Text to encode
'
' RETURNS
'   The UTF-8 bytes, no byte-order mark; an unallocated array for empty
'   text
'
' BEHAVIOR
'   - reads the UTF-16 units of Txt as bytes
'   - joins a high surrogate with the unit after it into one code point
'   - writes 1 to 4 bytes per code point into a buffer sized for the worst
'     case, then trims it
'
' ERROR POLICY
'   None raised; an unpaired surrogate is encoded as it is
'
' DEPENDENCIES
'   None
'
' NOTES
'   The buffer holds the worst case so the loop has no ReDim. Timed in
'   group 4; the loop is kept exactly as measured.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Utf16Bytes()    As Byte 'Bytes of Txt
    Dim Utf8Bytes()     As Byte 'UTF-8 output buffer
    Dim CharNo          As Long 'Current UTF-16 unit
    Dim OutPos          As Long 'Next free byte in the output
    Dim CharCount       As Long 'UTF-16 units in Txt
    Dim CodePoint       As Long 'Code point being encoded
    Dim LowSurrogate    As Long 'Unit after a high surrogate

'------------------------------------------------------------------------------
' ENCODE
'------------------------------------------------------------------------------
    'Empty text gives an empty array
        CharCount = Len(Txt)
        If CharCount = 0 Then
            EncodeUtf8Vba = Utf8Bytes
            Exit Function
        End If
    'Room for the worst case: no ReDim in the loop
        Utf16Bytes = Txt
        ReDim Utf8Bytes(0 To 4 * CharCount - 1)
    'Encode one code point per pass
        For CharNo = 0 To CharCount - 1
            CodePoint = Utf16Bytes(2 * CharNo) + Utf16Bytes(2 * CharNo + 1) * 256&
            If CodePoint >= &HD800& And CodePoint <= &HDBFF& And CharNo < CharCount - 1 Then
                LowSurrogate = Utf16Bytes(2 * CharNo + 2) + Utf16Bytes(2 * CharNo + 3) * 256&
                CodePoint = &H10000 + (CodePoint - &HD800&) * 1024& + (LowSurrogate - &HDC00&)
                CharNo = CharNo + 1
            End If
            If CodePoint < &H80 Then
                Utf8Bytes(OutPos) = CodePoint
                OutPos = OutPos + 1
            ElseIf CodePoint < &H800 Then
                Utf8Bytes(OutPos) = &HC0 Or (CodePoint \ 64)
                Utf8Bytes(OutPos + 1) = &H80 Or (CodePoint And 63)
                OutPos = OutPos + 2
            ElseIf CodePoint < &H10000 Then
                Utf8Bytes(OutPos) = &HE0 Or (CodePoint \ 4096)
                Utf8Bytes(OutPos + 1) = &H80 Or ((CodePoint \ 64) And 63)
                Utf8Bytes(OutPos + 2) = &H80 Or (CodePoint And 63)
                OutPos = OutPos + 3
            Else
                Utf8Bytes(OutPos) = &HF0 Or (CodePoint \ 262144)
                Utf8Bytes(OutPos + 1) = &H80 Or ((CodePoint \ 4096) And 63)
                Utf8Bytes(OutPos + 2) = &H80 Or ((CodePoint \ 64) And 63)
                Utf8Bytes(OutPos + 3) = &H80 Or (CodePoint And 63)
                OutPos = OutPos + 4
            End If
        Next CharNo

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Trim the buffer and return it
        ReDim Preserve Utf8Bytes(0 To OutPos - 1)
        EncodeUtf8Vba = Utf8Bytes

End Function

Private Function CsvField(ByVal f As String) As String

'
'------------------------------------------------------------------------------
'                             QUOTE ONE CSV FIELD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a field as CSV text, quoted when needed (RFC 4180)
'
' INPUTS
'   f
'     Field value
'
' RETURNS
'   f in double quotes with inner quotes doubled when it holds a comma, a
'   quote, CR or LF; otherwise f unchanged
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Quote only the fields that need it
        If InStr(1, f, ",", vbBinaryCompare) > 0 Or InStr(1, f, """", vbBinaryCompare) > 0 _
           Or InStr(1, f, vbCr, vbBinaryCompare) > 0 Or InStr(1, f, vbLf, vbBinaryCompare) > 0 Then
            CsvField = """" & Replace(f, """", """""") & """"
        Else
            CsvField = f
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                             G1: READ AND DECODE
'
'------------------------------------------------------------------------------
'

Private Function ReadBytes(ByVal Path As String, ByRef b() As Byte) As Long

'
'------------------------------------------------------------------------------
'                        READ A FILE INTO A BYTE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Reads a whole file into b with one Get
'
' INPUTS
'   Path
'     File to read
'
'   b
'     Receives the bytes; left as it was when the file is empty
'
' RETURNS
'   The file length in bytes
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileNumber  As Long 'File handle
    Dim ByteLength  As Long 'File length

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read every byte in one Get
        FileNumber = FreeFile
        Open Path For Binary Access Read Shared As #FileNumber
        ByteLength = LOF(FileNumber)
        If ByteLength > 0 Then
            ReDim b(0 To ByteLength - 1)
            Get #FileNumber, , b
        End If
        Close #FileNumber
    'Return the length
        ReadBytes = ByteLength

End Function

Private Function TextChecksum(ByRef Txt As String) As Double

'
'------------------------------------------------------------------------------
'                           CHECKSUM A DECODED TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a checksum of a text from its length and three of its
'   characters
'
' INPUTS
'   Txt
'     Decoded text, at least 1,000 characters when not empty
'
' RETURNS
'   Length * 1000 plus the codes of characters 1000, the middle one and
'   the last one; 0 for empty text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Combine the length and three character codes
        If Len(Txt) = 0 Then Exit Function
        TextChecksum = Len(Txt) * 1000# + AscW(Mid$(Txt, 1000, 1)) + AscW(Mid$(Txt, Len(Txt) \ 2, 1)) _
                       + AscW(Right$(Txt, 1))

End Function

Private Function G1_Decode(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                      GROUP 1: READ AND DECODE THE FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the 10 MB data file and decodes it from UTF-8 in one of three
'   ways
'
' WHY THIS EXISTS
'   Group 1 of run H: compares a VBA decoder, MultiByteToWideChar and
'   ADODB.Stream on the same file
'
' INPUTS
'   Mode
'     1: Get + VBA byte-loop decoder (validating)
'     2: Get + MultiByteToWideChar (validating)
'     3: ADODB.Stream LoadFromFile + ReadText (no validation)
'
' RETURNS
'   TextChecksum of the decoded text; 0 when a validating decoder rejects
'   the file
'
' BEHAVIOR
'   Reads and decodes, then checksums the text
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH7_Run
'
' DEPENDENCIES
'   ReadBytes, DecodeUtf8Vba, DecodeUtf8Api, TextChecksum, ADODB.Stream
'   (late bound)
'
' NOTES
'   Timed: the whole procedure runs inside the timed window
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileBytes() As Byte     'Bytes of the file
    Dim ByteLength  As Long     'Length of the file
    Dim DecodedText As String   'Decoded text
    Dim AdoStream   As Object   'ADODB.Stream, late bound

'------------------------------------------------------------------------------
' READ AND DECODE
'------------------------------------------------------------------------------
    'Run the variant
        Select Case Mode
            Case 1
                ByteLength = ReadBytes(m_DataPath, FileBytes)
                If Not DecodeUtf8Vba(FileBytes, ByteLength, DecodedText) Then Exit Function
            Case 2
                ByteLength = ReadBytes(m_DataPath, FileBytes)
                If Not DecodeUtf8Api(FileBytes, 0, ByteLength, DecodedText) Then Exit Function
            Case 3
                Set AdoStream = CreateObject("ADODB.Stream")
                AdoStream.Type = 2
                AdoStream.Charset = "utf-8"
                AdoStream.Open
                AdoStream.LoadFromFile m_DataPath
                DecodedText = AdoStream.ReadText
                AdoStream.Close
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Checksum the text
        G1_Decode = TextChecksum(DecodedText)

End Function

'
'------------------------------------------------------------------------------
'
'                                  G2: PARSE
'
'------------------------------------------------------------------------------
'

Private Function RowsUpperBound(ByRef s As String) As Long

'
'------------------------------------------------------------------------------
'                          COUNT THE LINES OF A TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of lines in s, counted as line feeds plus one
'
' INPUTS
'   s
'     CSV text
'
' RETURNS
'   Line feeds + 1: an upper bound for the rows of the parsed array
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LfPos   As Long 'Position of the last line feed found
    Dim LfCount As Long 'Line feeds found

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Jump from one line feed to the next
        LfPos = InStr(1, s, vbLf, vbBinaryCompare)
        Do While LfPos > 0
            LfCount = LfCount + 1
            LfPos = InStr(LfPos + 1, s, vbLf, vbBinaryCompare)
        Loop
        RowsUpperBound = LfCount + 1

End Function

Private Function GridChecksum(ByRef g() As Variant, ByVal nRows As Long) As Double

'
'------------------------------------------------------------------------------
'                            CHECKSUM A PARSED GRID
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a checksum of the first nRows rows of a parsed 2-D array
'
' INPUTS
'   g
'     Parsed array, rows x N_COLS, from 1
'
'   nRows
'     Rows to include
'
' RETURNS
'   The field lengths weighted by column, plus nRows * 1,000,000
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowNo       As Long     'Current row
    Dim ColNo       As Long     'Current column
    Dim Accumulator As Double   'Running checksum

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Weight each field length by its column
        For RowNo = 1 To nRows
            For ColNo = 1 To N_COLS
                Accumulator = Accumulator + Len(g(RowNo, ColNo)) * ((ColNo Mod 3) + 1)
            Next ColNo
        Next RowNo
        GridChecksum = Accumulator + nRows * 1000000#

End Function

Private Function ParseInStr(ByRef s As String, ByRef out() As Variant) As Long

'
'------------------------------------------------------------------------------
'                       PARSE CSV TEXT WITH INSTR JUMPS
'------------------------------------------------------------------------------
' PURPOSE
'   Parses CSV text with RFC 4180 quotes into a 2-D array, jumping with
'   InStr to the next quote, comma or carriage return
'
' WHY THIS EXISTS
'   Variant 1 of group 2: the fast parser that handles quotes
'
' INPUTS
'   s
'     CSV text, lines separated by CR LF
'
'   out
'     Receives the fields, rows x N_COLS from 1
'
' RETURNS
'   The number of rows parsed
'
' BEHAVIOR
'   - a quoted field is read up to its closing quote; a doubled quote
'     inside it gives one quote
'   - an unquoted field ends at the next comma, CR or the end of the text
'   - after a field, a comma moves to the next column; anything else is
'     taken as CR LF and moves to the next row
'   - fields beyond N_COLS are dropped
'
' ERROR POLICY
'   Raises vbObjectError + 8 for a quote that is never closed
'
' DEPENDENCIES
'   RowsUpperBound
'
' NOTES
'   Timed in group 2; the loop is kept exactly as measured
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TextLength      As Long     'Length of s
    Dim ReadPos         As Long     'Next character to read
    Dim RowNo           As Long     'Current row
    Dim ColNo           As Long     'Current column
    Dim SegmentStart    As Long     'Start of the quoted text not yet copied
    Dim FieldEnd        As Long     'Position of the quote, comma or CR ending a field
    Dim NextComma       As Long     'Next comma from ReadPos
    Dim NextCr          As Long     'Next CR from ReadPos
    Dim FieldText       As String   'Field being built

'------------------------------------------------------------------------------
' PARSE
'------------------------------------------------------------------------------
    'Size the output for every line
        TextLength = Len(s)
        ReDim out(1 To RowsUpperBound(s), 1 To N_COLS)
    'Read one field per pass
        ReadPos = 1
        RowNo = 1
        ColNo = 1
        Do While ReadPos <= TextLength
            If AscW(Mid$(s, ReadPos, 1)) = 34 Then
                SegmentStart = ReadPos + 1
                FieldText = vbNullString
                Do
                    FieldEnd = InStr(SegmentStart, s, """", vbBinaryCompare)
                    If FieldEnd = 0 Then Err.Raise vbObjectError + 8, , "unterminated quote"
                    If Mid$(s, FieldEnd + 1, 1) = """" Then
                        FieldText = FieldText & Mid$(s, SegmentStart, FieldEnd - SegmentStart + 1)
                        SegmentStart = FieldEnd + 2
                    Else
                        FieldText = FieldText & Mid$(s, SegmentStart, FieldEnd - SegmentStart)
                        ReadPos = FieldEnd + 1
                        Exit Do
                    End If
                Loop
            Else
                NextComma = InStr(ReadPos, s, ",", vbBinaryCompare)
                NextCr = InStr(ReadPos, s, vbCr, vbBinaryCompare)
                FieldEnd = TextLength + 1
                If NextComma > 0 Then FieldEnd = NextComma
                If NextCr > 0 And NextCr < FieldEnd Then FieldEnd = NextCr
                FieldText = Mid$(s, ReadPos, FieldEnd - ReadPos)
                ReadPos = FieldEnd
            End If
            If ColNo <= N_COLS Then out(RowNo, ColNo) = FieldText
            If ReadPos > TextLength Then Exit Do
            If AscW(Mid$(s, ReadPos, 1)) = 44 Then
                ColNo = ColNo + 1
                ReadPos = ReadPos + 1
            Else
                RowNo = RowNo + 1
                ColNo = 1
                ReadPos = ReadPos + 2
            End If
        Loop

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows parsed
        ParseInStr = RowNo

End Function

Private Function FieldOf( _
    ByRef s As String, _
    ByVal start As Long, _
    ByVal length As Long, _
    ByVal quoted As Boolean) As String
'
'------------------------------------------------------------------------------
'                            EXTRACT ONE CSV FIELD
'------------------------------------------------------------------------------
' PURPOSE
'   Returns one field of a CSV text, unquoted when it was quoted
'
' INPUTS
'   s
'     CSV text
'
'   start
'     Position of the first character of the field
'
'   length
'     Length of the field, quotes included
'
'   quoted
'     True when the field holds a quote and is taken as quoted
'
' RETURNS
'   The field text; for a quoted field the outer quotes are removed and
'   doubled quotes become one
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FieldText   As String   'Field being extracted

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Cut the field and unquote it when needed
        FieldText = Mid$(s, start, length)
        If quoted Then
            FieldText = Mid$(FieldText, 2, Len(FieldText) - 2)
            FieldText = Replace(FieldText, """""", """")
        End If
        FieldOf = FieldText

End Function

Private Function ParseMid(ByRef s As String, ByRef out() As Variant) As Long

'
'------------------------------------------------------------------------------
'                    PARSE CSV TEXT ONE CHARACTER AT A TIME
'------------------------------------------------------------------------------
' PURPOSE
'   Parses CSV text with RFC 4180 quotes into a 2-D array, reading one
'   character at a time with Mid$
'
' WHY THIS EXISTS
'   Variant 2 of group 2: the character loop that the InStr parser is
'   compared with
'
' INPUTS
'   s
'     CSV text, lines separated by CR LF
'
'   out
'     Receives the fields, rows x N_COLS from 1
'
' RETURNS
'   The number of rows parsed
'
' BEHAVIOR
'   - tracks whether the current character is inside quotes; a doubled
'     quote inside quotes is skipped as an escaped quote
'   - outside quotes, a comma ends a field and a CR ends a field and a row
'     (the LF after it is skipped)
'   - the last field is stored after the loop
'   - fields beyond N_COLS are dropped
'
' ERROR POLICY
'   None raised; an unclosed quote runs to the end of the text
'
' DEPENDENCIES
'   RowsUpperBound, FieldOf
'
' NOTES
'   Timed in group 2; the loop is kept exactly as measured
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TextLength  As Long     'Length of s
    Dim CharPos     As Long     'Current character
    Dim RowNo       As Long     'Current row
    Dim ColNo       As Long     'Current column
    Dim FieldStart  As Long     'First character of the current field
    Dim InQuotes    As Boolean  'True inside a quoted part
    Dim HasQuotes   As Boolean  'True when the current field held a quote
    Dim CurrentChar As String   'Character at CharPos

'------------------------------------------------------------------------------
' PARSE
'------------------------------------------------------------------------------
    'Size the output for every line
        TextLength = Len(s)
        ReDim out(1 To RowsUpperBound(s), 1 To N_COLS)
    'Read one character per pass
        RowNo = 1
        ColNo = 1
        CharPos = 1
        FieldStart = 1
        Do While CharPos <= TextLength
            CurrentChar = Mid$(s, CharPos, 1)
            If InQuotes Then
                If CurrentChar = """" Then
                    If Mid$(s, CharPos + 1, 1) = """" Then
                        CharPos = CharPos + 1
                    Else
                        InQuotes = False
                    End If
                End If
            Else
                Select Case CurrentChar
                    Case """"
                        InQuotes = True
                        HasQuotes = True
                    Case ","
                        If ColNo <= N_COLS Then _
                            out(RowNo, ColNo) = FieldOf(s, FieldStart, CharPos - FieldStart, HasQuotes)
                        ColNo = ColNo + 1
                        FieldStart = CharPos + 1
                        HasQuotes = False
                    Case vbCr
                        If ColNo <= N_COLS Then _
                            out(RowNo, ColNo) = FieldOf(s, FieldStart, CharPos - FieldStart, HasQuotes)
                        RowNo = RowNo + 1
                        ColNo = 1
                        CharPos = CharPos + 1
                        FieldStart = CharPos + 1
                        HasQuotes = False
                End Select
            End If
            CharPos = CharPos + 1
        Loop
    'Store the last field
        If FieldStart <= TextLength And ColNo <= N_COLS Then _
            out(RowNo, ColNo) = FieldOf(s, FieldStart, TextLength - FieldStart + 1, HasQuotes)

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the rows parsed
        ParseMid = RowNo

End Function

Private Function ParseSplit(ByRef s As String, ByRef out() As Variant) As Long

'
'------------------------------------------------------------------------------
'                          PARSE CSV TEXT WITH SPLIT
'------------------------------------------------------------------------------
' PURPOSE
'   Parses CSV text into a 2-D array with Split, first into lines, then
'   into fields; quotes are not supported
'
' WHY THIS EXISTS
'   Variant 3 of group 2: shows the cost and the wrong result of a parser
'   without quote support
'
' INPUTS
'   s
'     CSV text, lines separated by CR LF
'
'   out
'     Receives the fields, rows x N_COLS from 1
'
' RETURNS
'   The number of lines
'
' NOTES
'   A quoted field with a comma is split in two; fields beyond N_COLS are
'   dropped
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TextLines()     As String   'Lines of s
    Dim LineFields()    As String   'Fields of one line
    Dim RowNo           As Long     'Current line, from 0
    Dim ColNo           As Long     'Current field, from 0

'------------------------------------------------------------------------------
' PARSE
'------------------------------------------------------------------------------
    'Split into lines, then each line into fields
        TextLines = Split(s, vbCrLf)
        ReDim out(1 To UBound(TextLines) + 1, 1 To N_COLS)
        For RowNo = 0 To UBound(TextLines)
            LineFields = Split(TextLines(RowNo), ",")
            For ColNo = 0 To UBound(LineFields)
                If ColNo < N_COLS Then out(RowNo + 1, ColNo + 1) = LineFields(ColNo)
            Next ColNo
        Next RowNo
        ParseSplit = UBound(TextLines) + 1

End Function

Private Function G2_Parse(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                         GROUP 2: PARSE THE CSV TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Parses the decoded data file into a 2-D array with one of three
'   parsers and checksums the result
'
' INPUTS
'   Mode
'     1: InStr jumps; 2: Mid$ character loop; 3: Split
'
' RETURNS
'   GridChecksum of the parsed array
'
' NOTES
'   Timed: the whole procedure runs inside the timed window
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ParsedGrid()    As Variant  'Parsed fields
    Dim RowCount        As Long     'Rows parsed

'------------------------------------------------------------------------------
' PARSE
'------------------------------------------------------------------------------
    'Run the variant, then checksum the array
        Select Case Mode
            Case 1
                RowCount = ParseInStr(m_Text, ParsedGrid)
            Case 2
                RowCount = ParseMid(m_Text, ParsedGrid)
            Case 3
                RowCount = ParseSplit(m_Text, ParsedGrid)
        End Select
        G2_Parse = GridChecksum(ParsedGrid, RowCount)

End Function

'
'------------------------------------------------------------------------------
'
'                            G3: WRITE TO THE SHEET
'
'------------------------------------------------------------------------------
'

Private Function G3_Write(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                      GROUP 3: WRITE VALUES TO THE SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes WRITE_ROWS x N_COLS values to the scratch sheet in one of four
'   ways
'
' WHY THIS EXISTS
'   Group 3 of run H: one block write against row and cell writes, and the
'   cost of ScreenUpdating on
'
' INPUTS
'   Mode
'     1: one Range.Value, ScreenUpdating off
'     2: one Range.Value, ScreenUpdating on
'     3: one Range.Value per row
'     4: one Cells(r, c).Value per cell
'
' RETURNS
'   The number of non-empty cells in the target block
'
' BEHAVIOR
'   Clears the sheet, writes the values, counts the cells written
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH7_Run
'
' DEPENDENCIES
'   m_Ws, m_WriteGrid, m_RowArr, WorksheetFunction.CountA
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Mode 2 turns
'   ScreenUpdating on for the write and off again.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowNo       As Long     'Current row
    Dim ColNo       As Long     'Current column
    Dim TargetBlock As Range    'Block that receives the values

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Start from an empty sheet
        m_Ws.Cells.Clear
        Set TargetBlock = m_Ws.Range("A1").Resize(WRITE_ROWS, N_COLS)
    'Run the variant
        Select Case Mode
            Case 1
                TargetBlock.Value = m_WriteGrid
            Case 2
                Application.ScreenUpdating = True
                TargetBlock.Value = m_WriteGrid
                Application.ScreenUpdating = False
            Case 3
                For RowNo = 1 To WRITE_ROWS
                    m_Ws.Cells(RowNo, 1).Resize(1, N_COLS).Value = m_RowArr(RowNo)
                Next RowNo
            Case 4
                For RowNo = 1 To WRITE_ROWS
                    For ColNo = 1 To N_COLS
                        m_Ws.Cells(RowNo, ColNo).Value = m_WriteGrid(RowNo, ColNo)
                    Next ColNo
                Next RowNo
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the cells written
        G3_Write = Application.WorksheetFunction.CountA(TargetBlock)

End Function

'
'------------------------------------------------------------------------------
'
'                                  G4: EXPORT
'
'------------------------------------------------------------------------------
'

Private Function LineOf(ByVal r As Long) As String

'
'------------------------------------------------------------------------------
'                              BUILD ONE CSV LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns row r of m_Grid as one CSV line
'
' INPUTS
'   r
'     Row of m_Grid
'
' RETURNS
'   The quoted fields joined with commas, no line break
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FieldParts(0 To N_COLS - 1) As String   'CSV-quoted fields
    Dim ColNo                       As Long     'Current column

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Quote every field and join them
        For ColNo = 1 To N_COLS
            FieldParts(ColNo - 1) = CsvField(CStr(m_Grid(r, ColNo)))
        Next ColNo
        LineOf = Join(FieldParts, ",")

End Function

Private Sub PutBytes(ByVal Path As String, ByRef b() As Byte)

'
'------------------------------------------------------------------------------
'                       WRITE A BYTE ARRAY TO A NEW FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Replaces a file with the bytes of b, written with one Put
'
' INPUTS
'   Path
'     File to write; an existing file is deleted first
'
'   b
'     Bytes to write
'
' ERROR POLICY
'   Deleting the old file is best-effort; errors on writing propagate
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileNumber  As Long 'File handle

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Delete the old file, if any
        On Error Resume Next
        Kill Path
        On Error GoTo 0
    'Write the bytes in one Put
        FileNumber = FreeFile
        Open Path For Binary Access Write As #FileNumber
        Put #FileNumber, , b
        Close #FileNumber

End Sub

Private Function SizeWithoutBom(ByVal Path As String) As Double

'
'------------------------------------------------------------------------------
'                  MEASURE A FILE WITHOUT ITS BYTE-ORDER MARK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the size of a file, less 3 bytes when it starts with a UTF-8
'   byte-order mark
'
' INPUTS
'   Path
'     File to measure
'
' RETURNS
'   Size in bytes without the byte-order mark
'
' NOTES
'   ADODB.Stream writes a byte-order mark; the other variants do not
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileBytes() As Byte 'Bytes of the file
    Dim ByteLength  As Long 'Size of the file

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read the file and leave out EF BB BF at its start
        ByteLength = ReadBytes(Path, FileBytes)
        If ByteLength >= 3 Then
            If FileBytes(0) = &HEF And FileBytes(1) = &HBB And FileBytes(2) = &HBF Then _
                ByteLength = ByteLength - 3
        End If
        SizeWithoutBom = ByteLength

End Function

Private Function G4_Export(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                   GROUP 4: EXPORT ROWS TO A UTF-8 CSV FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Writes EXPORT_ROWS rows of m_Grid to a UTF-8 CSV file in one of four
'   ways
'
' WHY THIS EXISTS
'   Group 4 of run H: string building by concatenation against Join, and
'   three encoders
'
' INPUTS
'   Mode
'     1: S = S & line, encode by API, Put
'     2: Join lines, encode by API, Put
'     3: Join lines, encode by VBA loop, Put
'     4: Join lines, ADODB.Stream SaveToFile
'
' RETURNS
'   The size of the file written, without a byte-order mark
'
' BEHAVIOR
'   Builds the CSV text, encodes it and writes it to m_ExportPath, then
'   measures the file
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH7_Run
'
' DEPENDENCIES
'   LineOf, EncodeUtf8Api, EncodeUtf8Vba, PutBytes, SizeWithoutBom,
'   ADODB.Stream (late bound)
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Lines are
'   separated by CR LF, no line break at the end.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowNo       As Long     'Current row
    Dim CsvText     As String   'Whole CSV text
    Dim CsvLines()  As String   'One CSV line per row
    Dim Utf8Bytes() As Byte     'Encoded text
    Dim AdoStream   As Object   'ADODB.Stream, late bound

'------------------------------------------------------------------------------
' EXPORT
'------------------------------------------------------------------------------
    'Run the variant
        Select Case Mode
            Case 1
                For RowNo = 1 To EXPORT_ROWS
                    If RowNo > 1 Then CsvText = CsvText & vbCrLf
                    CsvText = CsvText & LineOf(RowNo)
                Next RowNo
                Utf8Bytes = EncodeUtf8Api(CsvText)
                PutBytes m_ExportPath, Utf8Bytes
            Case 2, 3, 4
                ReDim CsvLines(1 To EXPORT_ROWS)
                For RowNo = 1 To EXPORT_ROWS
                    CsvLines(RowNo) = LineOf(RowNo)
                Next RowNo
                CsvText = Join(CsvLines, vbCrLf)
                If Mode = 2 Then
                    Utf8Bytes = EncodeUtf8Api(CsvText)
                    PutBytes m_ExportPath, Utf8Bytes
                ElseIf Mode = 3 Then
                    Utf8Bytes = EncodeUtf8Vba(CsvText)
                    PutBytes m_ExportPath, Utf8Bytes
                Else
                    Set AdoStream = CreateObject("ADODB.Stream")
                    AdoStream.Type = 2
                    AdoStream.Charset = "utf-8"
                    AdoStream.Open
                    AdoStream.WriteText CsvText
                    AdoStream.SaveToFile m_ExportPath, 2
                    AdoStream.Close
                End If
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Measure the file written
        G4_Export = SizeWithoutBom(m_ExportPath)

End Function

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function Median(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                      MEDIAN OF THE RUNS OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of variant v
'
' WHY THIS EXISTS
'   The report ranks variants by their median, which one slow run does not
'   move
'
' INPUTS
'   s
'     Timings, variants x RUNS
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The middle value of the sorted runs (RUNS is odd)
'
' BEHAVIOR
'   Copies the runs of v, sorts the copy by insertion, returns the middle
'   element
'
' ERROR POLICY
'   None raised
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.Median"

    Dim SortedRuns(1 To RUNS)   As Double   'Copy of the runs, sorted in place
    Dim OuterNo                 As Long     'Element being inserted
    Dim InnerNo                 As Long     'Element compared with it
    Dim InsertValue             As Double   'Value being inserted

'------------------------------------------------------------------------------
' SORT THE RUNS
'------------------------------------------------------------------------------
    'Copy the runs of this variant
        For OuterNo = 1 To RUNS
            SortedRuns(OuterNo) = s(v, OuterNo)
        Next OuterNo
    'Insertion sort
        For OuterNo = 2 To RUNS
            InsertValue = SortedRuns(OuterNo)
            InnerNo = OuterNo - 1
            Do While InnerNo >= 1
                If SortedRuns(InnerNo) <= InsertValue Then Exit Do
                SortedRuns(InnerNo + 1) = SortedRuns(InnerNo)
                InnerNo = InnerNo - 1
            Loop
            SortedRuns(InnerNo + 1) = InsertValue
        Next OuterNo

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the middle element
        Median = SortedRuns((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          FASTEST RUN OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lowest of the RUNS timings of variant v
'
' INPUTS
'   s
'     Timings, variants x RUNS
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The lowest timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunNo   As Long 'Current run

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the lowest run
        MinOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) < MinOf Then MinOf = s(v, RunNo)
        Next RunNo

End Function

Private Function MaxOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          SLOWEST RUN OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the highest of the RUNS timings of variant v
'
' INPUTS
'   s
'     Timings, variants x RUNS
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The highest timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunNo   As Long 'Current run

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the highest run
        MaxOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) > MaxOf Then MaxOf = s(v, RunNo)
        Next RunNo

End Function

Private Function Bitness() As String

'
'------------------------------------------------------------------------------
'                           NAME THE OFFICE BITNESS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "64-bit" or "32-bit" for the Office build running the code
'
' RETURNS
'   "64-bit" when compiled for Win64, otherwise "32-bit"
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Decided at compile time
    #If Win64 Then
        Bitness = "64-bit"
    #Else
        Bitness = "32-bit"
    #End If

End Function

Private Function Pad(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                            PAD TEXT ON THE RIGHT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns s cut or padded with spaces on the right to w characters
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Width in characters
'
' RETURNS
'   Text of exactly w characters, left-aligned
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pad, then cut to the width
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                             PAD TEXT ON THE LEFT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns s cut or padded with spaces on the left to w characters
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Width in characters
'
' RETURNS
'   Text of exactly w characters, right-aligned
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pad, then cut to the width
        PadL = Right$(Space$(w) & s, w)

End Function

Private Sub Say(ByVal s As String)

'
'------------------------------------------------------------------------------
'                        PRINT AND KEEP ONE REPORT LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints a line to the Immediate window and keeps it for the report sheet
'
' INPUTS
'   s
'     Line to print
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRINT
'------------------------------------------------------------------------------
    'Print the line and add it to the report
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE REPORT TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every report line to column A of a new sheet
'
' WHY THIS EXISTS
'   The sheet is saved as the results file of the run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - stops when there is no report line
'   - prefixes each line with an apostrophe so Excel keeps it as text
'   - adds a sheet named BENCH7_hhnnss, writes the lines in one block, sets
'     Consolas and a wide column A
'
' ERROR POLICY
'   Best-effort: errors are ignored (On Error Resume Next)
'
' DEPENDENCIES
'   m_Lines, ThisWorkbook
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench7.WriteSheet"

    Dim ReportSheet     As Worksheet    'Sheet that receives the report
    Dim LineNo          As Long         'Current report line
    Dim ReportGrid()    As Variant      'Report lines, one per row
    Dim LineItem        As Variant      'One line of m_Lines

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: never fail at the end of a run
        On Error Resume Next

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Nothing to write without report lines
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub
    'Copy the lines into a one-column array, kept as text
        ReDim ReportGrid(1 To m_Lines.Count, 1 To 1)
        For Each LineItem In m_Lines
            LineNo = LineNo + 1
            ReportGrid(LineNo, 1) = "'" & LineItem
        Next LineItem
    'Write the array to a new sheet in one block
        Set ReportSheet = ThisWorkbook.Worksheets.Add
        ReportSheet.Name = "BENCH7_" & Format$(Now, "hhnnss")
        ReportSheet.Range("A1").Resize(m_Lines.Count, 1).Value = ReportGrid
        ReportSheet.Cells.Font.Name = "Consolas"
        ReportSheet.Columns(1).ColumnWidth = 140

End Sub

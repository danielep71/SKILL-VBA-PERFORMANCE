Attribute VB_Name = "M_BookBench3"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench3
'------------------------------------------------------------------------------
' PURPOSE
'   Micro-benchmarks for chapter 3 (strings) of the "VB6 tricks" review,
'   plus a FACTS section on how strings and numbers behave
'
' WHY THIS EXISTS
'   Produces measurement run D of docs/RECOMMENDATIONS.md: each group times
'   the variants of one string technique from the book on the same data
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import into an empty macro-enabled workbook, then run BENCH3_RunAll
'   (Alt+F8). It:
'     - checks that no other Excel or GitHub runner job is busy
'       (BENCH3_RunAllForce skips the busy check)
'     - prints a FACTS section (number parsing, Null, Like, RegExp
'       availability)
'     - times every group (1 warm-up + 5 measured runs, order alternated)
'     - writes everything to the Immediate window and a new sheet
'
' ERROR POLICY
'   The entry points do not raise: an error during the run is printed to
'   the log, the Excel settings are restored and the log is still written
'   to a sheet
'
' DEPENDENCIES
'   Excel object model; kernel32 QueryPerformanceCounter and
'   QueryPerformanceFrequency; WMI (winmgmts) for the pre-flight;
'   late-bound VBScript.RegExp when it can be created
'
' NOTES
'   Groups marked "compare" check that all variants return the same
'   checksum. Groups whose variants are expected to differ print each
'   checksum instead.
'   RegExp groups use late-bound VBScript.RegExp; if it cannot be created,
'   only the non-RegExp variants run.
'   The timed procedures (RunCase, the G* functions and the helpers they
'   call) are the published benchmark code: they have no PROC_NAME
'   constant, no error handler and no added Case Else, so that the timed
'   code stays exactly as measured.
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
    'High-resolution counter read around each timed run
    #If VBA7 Then
        Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
    #Else
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const RUNS          As Long = 5     'Measured runs per variant (after 1 warm-up)
    Private Const GROUPS        As Long = 11    'Number of benchmark groups
    Private Const MAX_VARIANTS  As Long = 4     'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Group definitions, filled by Setup through DefineGroup
    Private m_Name(1 To GROUPS)                     As String   'Title of each group
    Private m_N(1 To GROUPS)                        As Long     'Loop count (n) passed to each group
    Private m_Ops(1 To GROUPS)                      As Double   'Operations per run, for the ns/op column
    Private m_Count(1 To GROUPS)                    As Long     'Number of variants of each group
    Private m_Compare(1 To GROUPS)                  As Boolean  'True when all variants must return the same checksum
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String   'Label of each variant

    'Test data, built by Setup
    Private m_HasRegExp         As Boolean      'True when VBScript.RegExp could be created
    Private m_Re                As Object       'Shared late-bound RegExp, created once
    Private m_Text10K           As String       'First 10,000 chars of m_Text100K
    Private m_Text100K          As String       '100,000 chars of words with month names sprinkled in
    Private m_Text1M            As String       'm_Text100K repeated 10 times (1,000,000 chars)
    Private m_Mixed(0 To 999)   As String       'Digit strings and strings with letters (C3-8)
    Private m_Numbers(0 To 999) As String       'Number-like strings (C3-10)
    Private m_Ids(0 To 999)     As String       'ID-like strings (C3-15)
    Private m_Months            As Variant      'Array of the 12 month names in lower case
    Private m_Lines             As Collection   'Every printed line, written to a sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH3_RunAll()

'
'------------------------------------------------------------------------------
'                                RUN ALL GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight check, the FACTS section and every timed group
'
' WHY THIS EXISTS
'   Entry point for Alt+F8 that refuses to time anything while the machine
'   is busy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH3_Run with Force = False
'
' ERROR POLICY
'   Does not raise; BENCH3_Run prints any error to the log
'
' DEPENDENCIES
'   BENCH3_Run
'
' NOTES
'   Typical call, from the Immediate window:
'
'       BENCH3_RunAll
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH3_Run False

End Sub

Public Sub BENCH3_RunAllForce()

'
'------------------------------------------------------------------------------
'                    RUN ALL GROUPS WITHOUT THE BUSY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the FACTS section and every timed group even when the pre-flight
'   reports a busy machine
'
' WHY THIS EXISTS
'   Lets a run go ahead when the busy check cannot be satisfied; the log
'   then says that the results may be noisy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH3_Run with Force = True
'
' ERROR POLICY
'   Does not raise; BENCH3_Run prints any error to the log
'
' DEPENDENCIES
'   BENCH3_Run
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
    'Run without the busy check
        BENCH3_Run True

End Sub

Private Sub BENCH3_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                              RUN THE BENCHMARK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight check, the FACTS section and every timed group,
'   and prints one results table per group
'
' WHY THIS EXISTS
'   Shared body of BENCH3_RunAll and BENCH3_RunAllForce
'
' INPUTS
'   Force
'     True to run even when the pre-flight reports a busy machine
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - saves ScreenUpdating, EnableEvents and Calculation
'   - prints the date, Excel version and build, bitness, operating system
'     and the locale separators
'   - stops after the pre-flight when the machine is busy and Force is
'     False
'   - turns screen updating, events and automatic calculation off
'   - builds the test data (Setup) and prints the FACTS section
'   - per group: one untimed warm-up call per variant, then RUNS timed
'     calls per variant, forward on odd runs and backward on even runs,
'     each timed with QueryPerformanceCounter
'   - prints per variant the median ms, ns per operation, ratio to the
'     fastest median, spread % and the result check
'   - restores the Excel settings and writes the log to a new sheet
'
' ERROR POLICY
'   Any error is printed as "ERROR <number>: <description>" and execution
'   resumes at Finish, so the Excel settings are restored and the log is
'   written in every case
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, Median, MinOf, MaxOf, Pad, PadL,
'   Say, Bitness, WriteSheet; QueryPerformanceCounter and
'   QueryPerformanceFrequency
'
' NOTES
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
    Const PROC_NAME As String = "M_BookBench3.BENCH3_Run"

    Dim SavedScreenUpdating As Boolean      'ScreenUpdating on entry
    Dim SavedEnableEvents   As Boolean      'EnableEvents on entry
    Dim SavedCalculation    As Long         'Calculation mode on entry
    Dim GroupIndex          As Long         'Current group
    Dim VariantIndex        As Long         'Current variant
    Dim RunIndex            As Long         'Current timed run
    Dim OrderIndex          As Long         'Position in the run order of the variants
    Dim CounterFrequency    As Currency     'Counter ticks per second
    Dim StartCount          As Currency     'Counter before a timed call
    Dim EndCount            As Currency     'Counter after a timed call
    Dim RunSeconds()        As Double       'Seconds per variant and run
    Dim Checksums()         As Double       'Warm-up checksum per variant
    Dim RunCheck            As Double       'Checksum of the current timed run
    Dim ExpectedCheck       As Double       'Checksum the current run must match
    Dim IsDifferent()       As Boolean      'True once a variant differed
    Dim FirstBadValue()     As Double       'First differing checksum per variant
    Dim Medians()           As Double       'Median seconds of each variant
    Dim FastestMedian       As Double       'Smallest median of the group
    Dim SpreadPercent       As Double       '(slowest - fastest run) / median, in percent
    Dim LineText            As String       'One formatted result line
    Dim ResultText          As String       'Result check of one variant

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Remember the Excel settings to restore at the end
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Print any error, then restore the settings
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE ENVIRONMENT
'------------------------------------------------------------------------------
    'Start a new log
        Set m_Lines = New Collection
    'Print the date, the Excel version and the locale separators
        Say "M_BookBench3  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
        Say "Locale: decimal '" & Application.International(xlDecimalSeparator) & _
            "', thousands '" & Application.International(xlThousandsSeparator) & "'"
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE EXCEL AND DATA
'------------------------------------------------------------------------------
    'Turn off screen updating, events and automatic calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the test data, print the facts and read the counter frequency
        Setup
        Facts
        QueryPerformanceFrequency CounterFrequency

'------------------------------------------------------------------------------
' TIME EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group and print its table
        For GroupIndex = 1 To GROUPS
            'Size the result arrays for this group
            ReDim RunSeconds(1 To m_Count(GroupIndex), 1 To RUNS)
            ReDim Checksums(1 To m_Count(GroupIndex))
            ReDim IsDifferent(1 To m_Count(GroupIndex))
            ReDim FirstBadValue(1 To m_Count(GroupIndex))
            ReDim Medians(1 To m_Count(GroupIndex))
            'Warm-up: one untimed call per variant
            For VariantIndex = 1 To m_Count(GroupIndex)
                Checksums(VariantIndex) = RunCase(GroupIndex, VariantIndex)
            Next VariantIndex
            'The warm-up of each variant is compared with that of variant 1
            If m_Compare(GroupIndex) Then
                For VariantIndex = 2 To m_Count(GroupIndex)
                    If Checksums(VariantIndex) <> Checksums(1) Then
                        IsDifferent(VariantIndex) = True
                        FirstBadValue(VariantIndex) = Checksums(VariantIndex)
                    End If
                Next VariantIndex
            End If
            'Timed runs: forward order on odd runs, backward on even runs
            For RunIndex = 1 To RUNS
                For OrderIndex = 1 To m_Count(GroupIndex)
                    If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex Else _
                        VariantIndex = m_Count(GroupIndex) + 1 - OrderIndex
                    QueryPerformanceCounter StartCount
                    RunCheck = RunCase(GroupIndex, VariantIndex)
                    QueryPerformanceCounter EndCount
                    RunSeconds(VariantIndex, RunIndex) = (EndCount - StartCount) / CounterFrequency
                    'Every timed run is checked; the first difference is kept
                    If m_Compare(GroupIndex) Then ExpectedCheck = Checksums(1) Else ExpectedCheck = Checksums(VariantIndex)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantIndex) Then
                        IsDifferent(VariantIndex) = True
                        FirstBadValue(VariantIndex) = RunCheck
                    End If
                Next OrderIndex
            Next RunIndex

            'Median of each variant and the fastest median
            FastestMedian = 0
            For VariantIndex = 1 To m_Count(GroupIndex)
                Medians(VariantIndex) = Median(RunSeconds, VariantIndex)
                If FastestMedian = 0 Or Medians(VariantIndex) < FastestMedian Then _
                    FastestMedian = Medians(VariantIndex)
            Next VariantIndex

            'Group title and column headings
            Say ""
            Say "G" & GroupIndex & "  " & m_Name(GroupIndex) & "  (n=" & _
                Format$(m_N(GroupIndex), "#,##0") & ")"
            Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            'One line per variant
            For VariantIndex = 1 To m_Count(GroupIndex)
                SpreadPercent = (MaxOf(RunSeconds, VariantIndex) - _
                    MinOf(RunSeconds, VariantIndex)) / Medians(VariantIndex) * 100
                If m_Compare(GroupIndex) Then
                    If IsDifferent(VariantIndex) Then ResultText = "DIFFERENT " & FirstBadValue(VariantIndex) & " vs " & Checksums(1) Else _
                        ResultText = "same"
                ElseIf IsDifferent(VariantIndex) Then
                    ResultText = "UNSTABLE " & FirstBadValue(VariantIndex) & " vs " & Checksums(VariantIndex)
                Else
                    ResultText = "checksum " & Checksums(VariantIndex)
                End If
                LineText = "    " & Pad(m_Label(GroupIndex, VariantIndex), 44) & _
                    PadL(Format$(Medians(VariantIndex) * 1000, "0.000"), 11) & _
                    PadL(Format$(Medians(VariantIndex) / m_Ops(GroupIndex) * 1000000000#, "0.0"), 13) & _
                    PadL(Format$(Medians(VariantIndex) / FastestMedian, "0.00"), 11) & _
                    PadL(Format$(SpreadPercent, "0"), 10) & "  " & ResultText
                Say LineText
            Next VariantIndex
        Next GroupIndex

'------------------------------------------------------------------------------
' PRINT THE FOOTER
'------------------------------------------------------------------------------
    'Explain the spread column
        Say ""
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore the Excel settings
        Application.Calculation = SavedCalculation
        Application.EnableEvents = SavedEnableEvents
        Application.ScreenUpdating = SavedScreenUpdating
    'Write the log to a new sheet
        WriteSheet
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Print the error and finish normally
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
'                           PRINT THE FACTS SECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Prints how VBA parses numbers, treats Null, and matches letters, and
'   whether VBScript.RegExp is available
'
' WHY THIS EXISTS
'   Some variants of the timed groups differ in meaning, not only in speed;
'   these facts show where
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints, under a FACTS title:
'     - CDbl and Val on "1.5", "1,5" and "1.000,5"
'     - IsNumeric on "1e5", "1.000,5", " 42 ", "&H10", "(5)", "5-" and a
'       euro sign followed by 5
'     - Left and Left$ applied to Null
'     - "a123" Like "[A-Z]###" (Option Compare Binary: Like is
'       case-sensitive)
'     - UCase$ = LCase$ and Like "*[A-Za-z]*" on an accented letter
'     - whether VBScript.RegExp could be created
'
' ERROR POLICY
'   Conversion errors are caught by TryCDbl and TryLeftNull and printed as
'   text; any other error propagates to BENCH3_Run
'
' DEPENDENCIES
'   TryCDbl, TryLeftNull, Say; m_HasRegExp (set by Setup)
'
' NOTES
'   The results depend on the locale of the machine, which BENCH3_Run
'   prints first
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRINT THE FACTS
'------------------------------------------------------------------------------
    'Section title
        Say ""
        Say "FACTS"
    'Number parsing: CDbl and Val
        Say "  CDbl(""1.5"") = " & TryCDbl("1.5") & ";  CDbl(""1,5"") = " & TryCDbl("1,5") & _
            ";  CDbl(""1.000,5"") = " & TryCDbl("1.000,5") & ";  Val(""1,5"") = " & Val("1,5") & _
            ";  Val(""1.5"") = " & Val("1.5")
    'Number parsing: IsNumeric
        Say "  IsNumeric: ""1e5"" " & IsNumeric("1e5") & ";  ""1.000,5"" " & IsNumeric("1.000,5") & _
            ";  "" 42 "" " & IsNumeric(" 42 ") & ";  ""&H10"" " & IsNumeric("&H10") & _
            ";  ""(5)"" " & IsNumeric("(5)") & ";  ""5-"" " & IsNumeric("5-") & _
            ";  ChrW(8364) & ""5"" " & IsNumeric(ChrW(8364) & "5")
    'Left and Left$ on Null
        Say "  Left(Null, 1) " & TryLeftNull(False) & ";  Left$(Null, 1) " & TryLeftNull(True)
    'Like is case-sensitive
        Say "  ""a123"" Like ""[A-Z]###"" = " & ("a123" Like "[A-Z]###") & _
            "  (Option Compare Binary: Like is case-sensitive)"
    'An accented letter with UCase$/LCase$ and with Like
        Say "  Accented letter " & ChrW(224) & ": UCase$ = LCase$ is " & _
            (UCase$(ChrW(224)) = LCase$(ChrW(224))) & _
            ";  Like ""*[A-Za-z]*"" is " & (ChrW(224) Like "*[A-Za-z]*")
    'RegExp availability
        Say "  VBScript.RegExp available: " & m_HasRegExp

End Sub

Private Function TryCDbl(ByVal s As String) As String

'
'------------------------------------------------------------------------------
'                            CONVERT TEXT WITH CDBL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns CDbl(s) as text, or "error <number>" when CDbl fails
'
' INPUTS
'   s
'     Text to convert
'
' RETURNS
'   The converted number as a string, or "error " and the error number
'
' ERROR POLICY
'   Never raises: the conversion error is returned as text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return the error number instead of raising
        On Error GoTo Fail

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Convert and return the text form
        TryCDbl = CStr(CDbl(s))

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Return the error number
        TryCDbl = "error " & Err.Number

End Function

Private Function TryLeftNull(ByVal Dollar As Boolean) As String

'
'------------------------------------------------------------------------------
'                              APPLY LEFT TO NULL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns what Left(Null, 1) or Left$(Null, 1) gives, as text
'
' INPUTS
'   Dollar
'     True for Left$, False for Left
'
' RETURNS
'   "= Null", "= '<text>'", or "-> error <number>" when the call fails
'
' ERROR POLICY
'   Never raises: the error is returned as text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NullValue   As Variant  'Holds Null
    Dim LeftResult  As Variant  'What Left or Left$ returned

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start from Null
        NullValue = Null
    'Return the error number instead of raising
        On Error GoTo Fail

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Apply Left$ or Left to Null
        If Dollar Then LeftResult = Left$(NullValue, 1) Else LeftResult = Left(NullValue, 1)
    'Describe the result
        If IsNull(LeftResult) Then TryLeftNull = "= Null" Else TryLeftNull = "= '" & LeftResult & "'"

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Return the error number
        TryLeftNull = "-> error " & Err.Number

End Function

'
'------------------------------------------------------------------------------
'
'       PRE-FLIGHT: OTHER EXCEL INSTANCES, GITHUB RUNNER JOBS, CPU LOAD
'
'------------------------------------------------------------------------------
'

Private Function Preflight(ByVal Force As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                        CHECK THAT THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Reports other Excel instances, GitHub runner jobs and CPU load, and
'   decides whether the benchmark may run
'
' WHY THIS EXISTS
'   Timings taken while other work runs are noisy; the check keeps such
'   runs out of the published results unless forced
'
' INPUTS
'   Force
'     True to run even when the machine is busy
'
' RETURNS
'   True when the machine is idle or Force is True, False otherwise
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load,
'   prints one pre-flight line, then treats the machine as busy when:
'     - more than one Excel is running
'     - a GitHub runner job is running
'     - the average CPU load is above 10% or the peak above 30%
'   When busy it prints the reasons and whether it runs anyway
'
' ERROR POLICY
'   ProcessCount and CpuLoad return -1 when WMI fails, which counts as
'   idle; other errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
'
' NOTES
'   CpuLoad takes about 6 seconds
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench3.Preflight"

    Dim ExcelCount  As Long     'Running EXCEL.EXE processes
    Dim WorkerCount As Long     'Running Runner.Worker.exe processes
    Dim CpuAverage  As Double   'Average CPU load in percent
    Dim CpuPeak     As Double   'Highest CPU load sample in percent
    Dim BusyReasons As String   'Reasons the machine is busy, empty when idle

'------------------------------------------------------------------------------
' MEASURE THE LOAD
'------------------------------------------------------------------------------
    'Count the processes that would disturb the timings
        ExcelCount = ProcessCount("EXCEL.EXE")
        WorkerCount = ProcessCount("Runner.Worker.exe")
    'Sample the CPU load
        CpuLoad CpuAverage, CpuPeak
    'Print the pre-flight line
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & WorkerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuPeak, "0") & "%"
    'Collect the reasons the machine is busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If WorkerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuPeak > 30 Then BusyReasons = BusyReasons & " CPU is busy;"

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Run when idle or forced, and say why when busy
        If Len(BusyReasons) = 0 Then
            Preflight = True
        ElseIf Force Then
            Say "Busy:" & BusyReasons & " running anyway (forced). Results may be noisy."
            Preflight = True
        Else
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH3_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of running processes named ExeName, through WMI
'
' INPUTS
'   ExeName
'     Executable name, for example "EXCEL.EXE"
'
' RETURNS
'   The process count, or -1 when WMI cannot be queried
'
' ERROR POLICY
'   Never raises: any error returns -1
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WmiService  As Object   'WMI service of the local machine
    Dim Processes   As Object   'Processes found by the query

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 when WMI fails
        On Error GoTo Fail

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Query the processes with this name and return their count
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
        Set Processes = WmiService.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & _
            ExeName & "'")
        ProcessCount = Processes.Count

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report that the count is unknown
        ProcessCount = -1

End Function

Private Sub CpuLoad(ByRef AvgOut As Double, ByRef MaxOut As Double)

'
'------------------------------------------------------------------------------
'                             SAMPLE THE CPU LOAD
'------------------------------------------------------------------------------
' PURPOSE
'   Samples the total CPU load once a second and returns its average and
'   peak
'
' WHY THIS EXISTS
'   Preflight needs to know whether other work is using the CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent of samples 2 to 6
'
'   MaxOut
'     Receives the highest of those samples; must start at 0
'
' RETURNS
'   Nothing (the results are written to AvgOut and MaxOut)
'
' BEHAVIOR
'   Reads PercentProcessorTime of the _Total processor 6 times, waiting
'   one second after each read, and ignores the first read
'
' ERROR POLICY
'   Never raises: when WMI fails, AvgOut and MaxOut are set to -1
'
' DEPENDENCIES
'   WMI class Win32_PerfFormattedData_PerfOS_Processor; Application.Wait
'
' NOTES
'   Takes about 6 seconds
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench3.CpuLoad"

    Dim WmiService  As Object   'WMI service of the local machine
    Dim Samples     As Object   'Result of one query
    Dim Sample      As Object   'One row of the result
    Dim SampleIndex As Long     'Sample number, 1 to 6
    Dim LoadSum     As Double   'Sum of the samples used
    Dim SampleCount As Long     'Number of samples used
    Dim LoadPercent As Double   'Load of the latest sample

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 for both values when WMI fails
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Connect to WMI
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
    'Take 6 samples one second apart and keep samples 2 to 6
        For SampleIndex = 1 To 6
            Set Samples = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each Sample In Samples
                LoadPercent = CDbl(Sample.PercentProcessorTime)
            Next Sample
            If SampleIndex > 1 Then
                LoadSum = LoadSum + LoadPercent
                SampleCount = SampleCount + 1
                If LoadPercent > MaxOut Then MaxOut = LoadPercent
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Average the samples kept
        If SampleCount > 0 Then AvgOut = LoadSum / SampleCount

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report that the load is unknown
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
'                      BUILD THE TEST DATA AND THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Creates the shared RegExp, builds the test texts and sample strings,
'   and defines the 11 groups
'
' WHY THIS EXISTS
'   Every variant of a group must work on the same data, built once before
'   any timing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - creates VBScript.RegExp (late bound) and sets m_HasRegExp
'   - builds m_Text100K from 20,000 words, every 7th a month name, cut to
'     100,000 chars; m_Text10K is its first 10,000 chars and m_Text1M is
'     m_Text100K repeated 10 times
'   - fills m_Mixed, m_Numbers and m_Ids with 1,000 strings each
'   - defines groups 1 to 11; groups 8 and 9 keep only their non-RegExp
'     variant when RegExp is not available
'
' ERROR POLICY
'   An error creating the RegExp is suppressed and recorded in
'   m_HasRegExp; other errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   DefineGroup; VBScript.RegExp (optional)
'
' NOTES
'   The group IDs (C3-1, C3-5, ...) are the chapter 3 item numbers of the
'   book review
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench3.Setup"

    Dim ItemIndex   As Long     'Word or sample index
    Dim WordList    As Variant  'Filler words
    Dim WordParts() As String   'Words of the text
    Dim WordCount   As Long     'Number of words

'------------------------------------------------------------------------------
' CREATE THE REGEXP
'------------------------------------------------------------------------------
    'RegExp (late bound): record whether it could be created
        On Error Resume Next
        Set m_Re = CreateObject("VBScript.RegExp")
        m_HasRegExp = (Err.Number = 0) And Not (m_Re Is Nothing)
        Err.Clear
        On Error GoTo 0

'------------------------------------------------------------------------------
' BUILD THE TEXTS
'------------------------------------------------------------------------------
    'Texts: words with month names sprinkled in
        m_Months = Array("january", "february", "march", "april", "may", "june", _
                         "july", "august", "september", "october", "november", "december")
        WordList = Array("alpha", "beta", "gamma", "delta", "epsilon", "zeta", "eta", "theta")
        WordCount = 20000
        ReDim WordParts(1 To WordCount)
        For ItemIndex = 1 To WordCount
            If ItemIndex Mod 7 = 0 Then
                WordParts(ItemIndex) = m_Months(ItemIndex Mod 12)
            Else
                WordParts(ItemIndex) = WordList(ItemIndex Mod 8)
            End If
        Next ItemIndex
    'Cut to 100,000 chars, take the first 10,000, repeat 10 times
        m_Text100K = Left$(Join(WordParts, " "), 100000)
        m_Text10K = Left$(m_Text100K, 10000)
        m_Text1M = Replace(Space$(10), " ", m_Text100K)

'------------------------------------------------------------------------------
' BUILD THE SAMPLE STRINGS
'------------------------------------------------------------------------------
    'Fill the mixed, number-like and ID-like samples
        For ItemIndex = 0 To 999
            Select Case ItemIndex Mod 4
                Case 0
                    m_Mixed(ItemIndex) = CStr(100000 + ItemIndex * 37)
                Case 1
                    m_Mixed(ItemIndex) = "ID" & CStr(ItemIndex)
                Case 2
                    m_Mixed(ItemIndex) = CStr(ItemIndex) & "-" & CStr(ItemIndex * 3)
                Case 3
                    m_Mixed(ItemIndex) = "x" & CStr(ItemIndex)
                Case Else
                    'Not reached: every remainder is listed above
            End Select
            Select Case ItemIndex Mod 7
                Case 0
                    m_Numbers(ItemIndex) = CStr(10000000 + ItemIndex)
                Case 1
                    m_Numbers(ItemIndex) = "1234a" & CStr(ItemIndex)
                Case 2
                    m_Numbers(ItemIndex) = "-12.5"
                Case 3
                    m_Numbers(ItemIndex) = "1e5"
                Case 4
                    m_Numbers(ItemIndex) = "1.000,5"
                Case 5
                    m_Numbers(ItemIndex) = " 42"
                Case 6
                    m_Numbers(ItemIndex) = CStr(ItemIndex)
                Case Else
                    'Not reached: every remainder is listed above
            End Select
            Select Case ItemIndex Mod 5
                Case 0
                    m_Ids(ItemIndex) = Chr$(65 + ItemIndex Mod 26) & _
                        Format$(ItemIndex Mod 1000, "000")
                Case 1
                    m_Ids(ItemIndex) = LCase$(Chr$(65 + ItemIndex Mod 26)) & _
                        Format$(ItemIndex Mod 1000, "000")
                Case 2
                    m_Ids(ItemIndex) = "AB" & Format$(ItemIndex Mod 100, "00")
                Case 3
                    m_Ids(ItemIndex) = Chr$(65 + ItemIndex Mod 26) & _
                        Format$(ItemIndex Mod 10000, "0000")
                Case 4
                    m_Ids(ItemIndex) = "Z999"
                Case Else
                    'Not reached: every remainder is listed above
            End Select
        Next ItemIndex

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1 to 7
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
    'Groups 8 and 9: the RegExp variants only when RegExp is available
        If m_HasRegExp Then
            DefineGroup 8, "C3-15 ID is one letter and three digits", 100000, 100000, True, _
                Array("t Like ""[A-Z]###""", "RegExp.Test, created once", "RegExp created per call")
            DefineGroup 9, "C3-18 count 12 month names in 100 KB", 20, 20, True, _
                Array("12 InStr loops", "one RegExp.Execute")
        Else
            DefineGroup 8, "C3-15 ID is one letter and three digits (no RegExp)", _
                100000, 100000, True, _
                Array("t Like ""[A-Z]###""")
            DefineGroup 9, "C3-18 count 12 month names in 100 KB (no RegExp)", 20, 20, True, _
                Array("12 InStr loops")
        End If
    'Groups 10 and 11
        DefineGroup 10, "C3-17 count spaces in a 1,000,000-char text", 5, 5000000, True, _
            Array("Mid$ loop", "Byte array, step 2", "InStr loop", "Len - Len(Replace(s, "" "", """"))")
        DefineGroup 11, "C3-19 swap two 1,500-char strings", 1000000, 1000000, True, _
            Array("tmp = s1: s1 = s2: s2 = tmp", "swap two Long indices")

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
'   Stores the title, loop count, operation count, compare flag and
'   variant labels of group g
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Title printed above the group's table
'
'   n
'     Loop count passed to the group's function
'
'   Ops
'     Operations per run, used for the ns/op column
'
'   DoCompare
'     True when all variants must return the same checksum
'
'   Labels
'     Array of variant labels; its size sets the number of variants
'
' RETURNS
'   Nothing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LabelIndex  As Long     'Variant number

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the scalar settings
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
        m_Compare(g) = DoCompare
    'Store the variant count and labels
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelIndex = 1 To m_Count(g)
            m_Label(g, LabelIndex) = Labels(LBound(Labels) + LabelIndex - 1)
        Next LabelIndex

End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         RUN ONE VARIANT OF ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Calls the function of group g for variant v with the group's loop count
'
' WHY THIS EXISTS
'   Gives BENCH3_Run one call to time for every group and variant
'
' INPUTS
'   g
'     Group number, 1 to 11
'
'   v
'     Variant number, passed to the group's function as Mode
'
' RETURNS
'   The checksum returned by the group's function; 0 for an unknown group
'
' BEHAVIOR
'   Groups 4 and 5 share G4_Build with different loop counts; there is no
'   G5 function
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   G1_Dollar, G2_Count, G3_NoLetter, G4_Build, G6_Digits, G7_Fixed,
'   G8_Id, G9_Months, G10_Spaces, G11_Swap; m_N
'
' NOTES
'   Runs inside the timed window: no PROC_NAME and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iterations  As Long     'Loop count of the group

'------------------------------------------------------------------------------
' DISPATCH
'------------------------------------------------------------------------------
    'Read the loop count of the group
        Iterations = m_N(g)
    'Call the group's function
        Select Case g
            Case 1
                RunCase = G1_Dollar(Iterations, v)
            Case 2
                RunCase = G2_Count(Iterations, v)
            Case 3
                RunCase = G3_NoLetter(Iterations, v)
            Case 4, 5
                RunCase = G4_Build(Iterations, v)
            Case 6
                RunCase = G6_Digits(Iterations, v)
            Case 7
                RunCase = G7_Fixed(Iterations, v)
            Case 8
                RunCase = G8_Id(Iterations, v)
            Case 9
                RunCase = G9_Months(Iterations, v)
            Case 10
                RunCase = G10_Spaces(Iterations, v)
            Case 11
                RunCase = G11_Swap(Iterations, v)
        End Select

End Function

Private Function G1_Dollar(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                   TIME VARIANT AGAINST $ STRING FUNCTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-1: evaluates Len(Trim(UCase(Left(s, 9)))) n times with the
'   Variant functions or with their $ versions
'
' INPUTS
'   n
'     Number of loop passes
'
'   Mode
'     1 = Variant functions, any other value = $ functions
'
' RETURNS
'   The sum of the lengths, the same for both modes
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim SampleText  As String   'Text the functions work on
    Dim Accumulated As Double   'Sum of the lengths (checksum)

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Fixed input text
        SampleText = "  Hello World, again  "
    'Run the variant chosen by Mode
        If Mode = 1 Then
            For LoopIndex = 1 To n
                Accumulated = Accumulated + Len(Trim(UCase(Left(SampleText, 9))))
            Next LoopIndex
        Else
            For LoopIndex = 1 To n
                Accumulated = Accumulated + Len(Trim$(UCase$(Left$(SampleText, 9))))
            Next LoopIndex
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G1_Dollar = Accumulated

End Function

Private Function G2_Count(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                        TIME COUNTING A WORD IN A TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-5: counts the occurrences of "beta" in the 10 KB text, n times
'
' WHY THIS EXISTS
'   Compares an InStr loop with the two Replace-based counts, one of them
'   from the book
'
' INPUTS
'   n
'     Number of counts
'
'   Mode
'     1 = InStr loop
'     2 = (Len - Len(Replace(s, x, vbNullString))) \ Len(x)
'     3 = Len(Replace(s, x, x & "*")) - Len  (book)
'
' RETURNS
'   The total of all counts, the same for every mode
'
' BEHAVIOR
'   Counts "beta" in m_Text10K once per pass with the chosen method and
'   adds the count to the total
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   m_Text10K (built by Setup)
'
' NOTES
'   Timed code: no PROC_NAME and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim FoundAt     As Long     'Position of the latest match (InStr loop)
    Dim MatchCount  As Long     'Matches in one pass
    Dim Accumulated As Double   'Total of all counts (checksum)
    Dim SearchWord  As String   'Word to count

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Word to count
        SearchWord = "beta"
    'Count the word once per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            Select Case Mode
                Case 1
                    MatchCount = 0
                    FoundAt = InStr(1, m_Text10K, SearchWord, vbBinaryCompare)
                    Do While FoundAt > 0
                        MatchCount = MatchCount + 1
                        FoundAt = InStr(FoundAt + Len(SearchWord), m_Text10K, SearchWord, _
                            vbBinaryCompare)
                    Loop
                Case 2
                    MatchCount = (Len(m_Text10K) - _
                        Len(Replace(m_Text10K, SearchWord, vbNullString))) \ Len(SearchWord)
                Case 3
                    MatchCount = Len(Replace(m_Text10K, SearchWord, SearchWord & "*")) - _
                        Len(m_Text10K)
            End Select
            Accumulated = Accumulated + MatchCount
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G2_Count = Accumulated

End Function

Private Function HasLetterLoop(ByRef t As String) As Boolean

'
'------------------------------------------------------------------------------
'                         TEST FOR A LETTER WITH ASCW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when t holds a letter A-Z or a-z, testing each character
'   with AscW
'
' INPUTS
'   t
'     Text to test
'
' RETURNS
'   True at the first ASCII letter, False when there is none
'
' NOTES
'   Variant 3 of group C3-8; runs inside the timed loop of G3_NoLetter
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharIndex   As Long     'Position in t
    Dim CharCode    As Long     'AscW of the character

'------------------------------------------------------------------------------
' SCAN THE TEXT
'------------------------------------------------------------------------------
    'Stop at the first ASCII letter
        For CharIndex = 1 To Len(t)
            CharCode = AscW(Mid$(t, CharIndex, 1))
            If (CharCode >= 65 And CharCode <= 90) Or (CharCode >= 97 And CharCode <= 122) Then
                HasLetterLoop = True
                Exit Function
            End If
        Next CharIndex

End Function

Private Function G3_NoLetter(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                   TIME DETECTING A STRING WITHOUT LETTERS
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-8: counts, over n passes, the sample strings that hold no
'   letter A-Z or a-z
'
' WHY THIS EXISTS
'   Compares the book's UCase$ = LCase$ test with Like and an AscW loop
'
' INPUTS
'   n
'     Number of strings tested
'
'   Mode
'     1 = UCase$(t) = LCase$(t)  (book)
'     2 = Not t Like "*[A-Za-z]*"
'     3 = AscW loop (HasLetterLoop)
'
' RETURNS
'   The number of strings without a letter, the same for every mode
'
' BEHAVIOR
'   Tests m_Mixed(pass Mod 1000) in each pass
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   HasLetterLoop; m_Mixed (built by Setup)
'
' NOTES
'   Only UCase$/LCase$ also sees accented letters (see the FACTS section);
'   the samples hold none. Timed code: no PROC_NAME and no Case Else are
'   added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim Candidate   As String   'String tested in this pass
    Dim HitCount    As Long     'Strings without a letter (checksum)
    Dim IsMatch     As Boolean  'Result of one test

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Test one sample string per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            Candidate = m_Mixed(LoopIndex Mod 1000)
            Select Case Mode
                Case 1
                    IsMatch = (UCase$(Candidate) = LCase$(Candidate))
                Case 2
                    IsMatch = Not (Candidate Like "*[A-Za-z]*")
                Case 3
                    IsMatch = Not HasLetterLoop(Candidate)
            End Select
            If IsMatch Then HitCount = HitCount + 1
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G3_NoLetter = HitCount

End Function

Private Function G4_Build(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                         TIME BUILDING A LONG STRING
'------------------------------------------------------------------------------
' PURPOSE
'   Groups C3-9: builds the string of the numbers 1 to n joined together
'
' WHY THIS EXISTS
'   Compares repeated concatenation with a doubling Mid$ buffer and with
'   Join of a String array
'
' INPUTS
'   n
'     Highest number appended (10,000 for group 4, 30,000 for group 5)
'
'   Mode
'     1 = s = s & CStr(i)
'     2 = Mid$ into a buffer that doubles when full
'     3 = Join of a String array
'
' RETURNS
'   The length of the string plus the code of its last character, the same
'   for every mode
'
' BEHAVIOR
'   Builds the string with the chosen method, then computes the checksum
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Mode 1 is the pattern the checker reports as PERF003. Timed code: no
'   PROC_NAME and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex       As Long     'Number appended
    Dim Built           As String   'The string built
    Dim Buffer          As String   'Growing buffer (Mode 2)
    Dim Capacity        As Long     'Buffer length (Mode 2)
    Dim WritePos        As Long     'Next free position in the buffer (Mode 2)
    Dim NumberText      As String   'Text of the number appended (Mode 2)
    Dim NumberParts()   As String   'One number per element (Mode 3)

'------------------------------------------------------------------------------
' TIMED BUILD
'------------------------------------------------------------------------------
    'Build the string with the method chosen by Mode
        Select Case Mode
            Case 1
                For LoopIndex = 1 To n
                    Built = Built & CStr(LoopIndex)
                Next LoopIndex
            Case 2
                Capacity = 1024
                Buffer = Space$(Capacity)
                WritePos = 1
                For LoopIndex = 1 To n
                    NumberText = CStr(LoopIndex)
                    Do While WritePos + Len(NumberText) - 1 > Capacity
                        Buffer = Buffer & Space$(Capacity)
                        Capacity = Capacity * 2
                    Loop
                    Mid$(Buffer, WritePos, Len(NumberText)) = NumberText
                    WritePos = WritePos + Len(NumberText)
                Next LoopIndex
                Built = Left$(Buffer, WritePos - 1)
            Case 3
                ReDim NumberParts(1 To n)
                For LoopIndex = 1 To n
                    NumberParts(LoopIndex) = CStr(LoopIndex)
                Next LoopIndex
                Built = Join(NumberParts, vbNullString)
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the length plus the code of the last character
        G4_Build = Len(Built) + Asc(Right$(Built, 1))

End Function

Private Function DigitsLoop(ByRef t As String) As Boolean

'
'------------------------------------------------------------------------------
'                        TEST FOR DIGITS ONLY WITH ASCW
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when t is not empty and every character is 0-9, testing
'   each character with AscW
'
' INPUTS
'   t
'     Text to test
'
' RETURNS
'   True for a non-empty digits-only text, False otherwise
'
' NOTES
'   Variant 2 of group C3-10; runs inside the timed loop of G6_Digits
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharIndex   As Long     'Position in t
    Dim CharCode    As Long     'AscW of the character

'------------------------------------------------------------------------------
' SCAN THE TEXT
'------------------------------------------------------------------------------
    'An empty text is not digits-only
        If Len(t) = 0 Then Exit Function
    'Stop at the first character that is not a digit
        For CharIndex = 1 To Len(t)
            CharCode = AscW(Mid$(t, CharIndex, 1))
            If CharCode < 48 Or CharCode > 57 Then Exit Function
        Next CharIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Every character is a digit
        DigitsLoop = True

End Function

Private Function G6_Digits(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                       TIME VALIDATING DIGITS-ONLY TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-10: counts, over n passes, the sample strings that pass the
'   test chosen by Mode
'
' WHY THIS EXISTS
'   Compares Like and an AscW loop for a digits-only check, and shows that
'   IsNumeric answers a different question
'
' INPUTS
'   n
'     Number of strings tested
'
'   Mode
'     1 = Len > 0 And Not t Like "*[!0-9]*"
'     2 = AscW loop (DigitsLoop)
'     3 = IsNumeric(t)  (other meaning)
'
' RETURNS
'   The number of strings that pass; mode 3 differs from modes 1 and 2,
'   so the group prints each checksum
'
' BEHAVIOR
'   Tests m_Numbers(pass Mod 1000) in each pass
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   DigitsLoop; m_Numbers (built by Setup)
'
' NOTES
'   Timed code: no PROC_NAME and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim Candidate   As String   'String tested in this pass
    Dim HitCount    As Long     'Strings that pass (checksum)
    Dim IsMatch     As Boolean  'Result of one test

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Test one sample string per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            Candidate = m_Numbers(LoopIndex Mod 1000)
            Select Case Mode
                Case 1
                    IsMatch = (Len(Candidate) > 0) And Not (Candidate Like "*[!0-9]*")
                Case 2
                    IsMatch = DigitsLoop(Candidate)
                Case 3
                    IsMatch = IsNumeric(Candidate)
            End Select
            If IsMatch Then HitCount = HitCount + 1
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G6_Digits = HitCount

End Function

Private Function G7_Fixed(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                     TIME ARRAYS OF FIXED-LENGTH STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-14: allocates, reads and erases an array of n strings of 30
'   characters
'
' WHY THIS EXISTS
'   Compares variable-length strings with fixed-length String * 30
'
' INPUTS
'   n
'     Number of array elements
'
'   Mode
'     1 = String: ReDim, fill, read, Erase
'     2 = String * 30: ReDim, read, Erase
'     3 = String * 30: ReDim, fill, read, Erase
'
' RETURNS
'   The sum of the element lengths, 30 * n for every mode
'
' BEHAVIOR
'   Allocates the array, fills it with Space$(30) except in mode 2, sums
'   the lengths and erases the array
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: no PROC_NAME and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex       As Long         'Element index
    Dim Accumulated     As Double       'Sum of the lengths (checksum)
    Dim VarStrings()    As String       'Variable-length strings (Mode 1)
    Dim FixedStrings()  As String * 30  'Fixed-length strings (Modes 2 and 3)

'------------------------------------------------------------------------------
' TIMED ALLOCATION
'------------------------------------------------------------------------------
    'Allocate, fill, read and erase with the array chosen by Mode
        Select Case Mode
            Case 1
                ReDim VarStrings(1 To n)
                For LoopIndex = 1 To n
                    VarStrings(LoopIndex) = Space$(30)
                Next LoopIndex
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + Len(VarStrings(LoopIndex))
                Next LoopIndex
                Erase VarStrings
            Case 2
                ReDim FixedStrings(1 To n)
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + Len(FixedStrings(LoopIndex))
                Next LoopIndex
                Erase FixedStrings
            Case 3
                ReDim FixedStrings(1 To n)
                For LoopIndex = 1 To n
                    FixedStrings(LoopIndex) = Space$(30)
                Next LoopIndex
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + Len(FixedStrings(LoopIndex))
                Next LoopIndex
                Erase FixedStrings
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G7_Fixed = Accumulated

End Function

Private Function G8_Id(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                       TIME CHECKING THE SHAPE OF AN ID
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-15: counts, over n passes, the sample IDs made of one capital
'   letter and three digits
'
' WHY THIS EXISTS
'   Compares Like with a RegExp created once and a RegExp created per call
'
' INPUTS
'   n
'     Number of IDs tested
'
'   Mode
'     1 = t Like "[A-Z]###"
'     2 = RegExp.Test, created once (m_Re)
'     3 = RegExp created per call
'
' RETURNS
'   The number of matching IDs, the same for every mode
'
' BEHAVIOR
'   Sets the pattern of the shared RegExp for mode 2, then tests
'   m_Ids(pass Mod 1000) in each pass
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   m_Ids and m_Re (built by Setup); VBScript.RegExp for modes 2 and 3
'
' NOTES
'   Modes 2 and 3 run only when RegExp is available (see Setup). Mode 3 is
'   the pattern the checker reports as PERF011. Timed code: no PROC_NAME
'   and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim Candidate   As String   'ID tested in this pass
    Dim HitCount    As Long     'Matching IDs (checksum)
    Dim IsMatch     As Boolean  'Result of one test
    Dim CallRegExp  As Object   'RegExp created per call (Mode 3)

'------------------------------------------------------------------------------
' PREPARE THE SHARED REGEXP
'------------------------------------------------------------------------------
    'Set the pattern of the shared RegExp once (Mode 2)
        If Mode = 2 Then
            m_Re.Pattern = "^[A-Z]\d{3}$"
            m_Re.IgnoreCase = False
            m_Re.Global = False
        End If

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Test one sample ID per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            Candidate = m_Ids(LoopIndex Mod 1000)
            Select Case Mode
                Case 1
                    IsMatch = (Candidate Like "[A-Z]###")
                Case 2
                    IsMatch = m_Re.Test(Candidate)
                Case 3
                    Set CallRegExp = CreateObject("VBScript.RegExp")
                    CallRegExp.Pattern = "^[A-Z]\d{3}$"
                    CallRegExp.IgnoreCase = False
                    IsMatch = CallRegExp.Test(Candidate)
            End Select
            If IsMatch Then HitCount = HitCount + 1
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G8_Id = HitCount

End Function

Private Function G9_Months(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                    TIME COUNTING SEVERAL WORDS IN A TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-18: counts the 12 month names in the 100 KB text, n times
'
' WHY THIS EXISTS
'   Compares one InStr loop per word with a single RegExp alternation
'
' INPUTS
'   n
'     Number of counts
'
'   Mode
'     1 = 12 InStr loops, any other value = one RegExp.Execute
'
' RETURNS
'   The total of all counts, the same for both modes
'
' BEHAVIOR
'   Sets the shared RegExp to the alternation of the month names for mode
'   2, then counts the matches in m_Text100K once per pass
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   m_Text100K, m_Months and m_Re (built by Setup)
'
' NOTES
'   Mode 2 runs only when RegExp is available (see Setup). Timed code: no
'   PROC_NAME is added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim MonthIndex  As Long     'Month name index, 0 to 11
    Dim FoundAt     As Long     'Position of the latest match
    Dim MatchCount  As Long     'Matches in one pass
    Dim Accumulated As Double   'Total of all counts (checksum)
    Dim MonthWord   As String   'Month name searched

'------------------------------------------------------------------------------
' PREPARE THE SHARED REGEXP
'------------------------------------------------------------------------------
    'Match any month name, every occurrence (Mode 2)
        If Mode = 2 Then
            m_Re.Pattern = Join(m_Months, "|")
            m_Re.IgnoreCase = False
            m_Re.Global = True
        End If

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Count the month names once per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            MatchCount = 0
            If Mode = 1 Then
                For MonthIndex = 0 To 11
                    MonthWord = m_Months(MonthIndex)
                    FoundAt = InStr(1, m_Text100K, MonthWord, vbBinaryCompare)
                    Do While FoundAt > 0
                        MatchCount = MatchCount + 1
                        FoundAt = InStr(FoundAt + Len(MonthWord), m_Text100K, MonthWord, _
                            vbBinaryCompare)
                    Loop
                Next MonthIndex
            Else
                MatchCount = m_Re.Execute(m_Text100K).Count
            End If
            Accumulated = Accumulated + MatchCount
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G9_Months = Accumulated

End Function

Private Function G10_Spaces(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                  TIME COUNTING ONE CHARACTER IN A LONG TEXT
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-17: counts the spaces in the 1,000,000-char text, n times
'
' WHY THIS EXISTS
'   Compares a Mid$ scan, a Byte array scan, an InStr loop and Replace
'
' INPUTS
'   n
'     Number of counts
'
'   Mode
'     1 = Mid$ loop
'     2 = Byte array, step 2
'     3 = InStr loop
'     4 = Len - Len(Replace(s, " ", vbNullString))
'
' RETURNS
'   The total of all counts, the same for every mode
'
' BEHAVIOR
'   Counts the spaces of m_Text1M once per pass with the chosen method and
'   adds the count to the total
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   m_Text1M (built by Setup)
'
' NOTES
'   Mode 2 copies the text into a Byte array in every pass and checks both
'   bytes of each UTF-16 character. Timed code: no PROC_NAME and no Case
'   Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long     'Loop pass
    Dim CharIndex   As Long     'Character or byte position
    Dim SpaceCount  As Long     'Spaces in one pass
    Dim FoundAt     As Long     'Position of the latest space (InStr loop)
    Dim Accumulated As Double   'Total of all counts (checksum)
    Dim TextBytes() As Byte     'Bytes of the text (Mode 2)

'------------------------------------------------------------------------------
' TIMED LOOP
'------------------------------------------------------------------------------
    'Count the spaces once per pass with the method chosen by Mode
        For LoopIndex = 1 To n
            SpaceCount = 0
            Select Case Mode
                Case 1
                    For CharIndex = 1 To Len(m_Text1M)
                        If Mid$(m_Text1M, CharIndex, 1) = " " Then SpaceCount = SpaceCount + 1
                    Next CharIndex
                Case 2
                    TextBytes = m_Text1M
                    For CharIndex = 0 To UBound(TextBytes) Step 2
                        If TextBytes(CharIndex) = 32 Then
                            If TextBytes(CharIndex + 1) = 0 Then SpaceCount = SpaceCount + 1
                        End If
                    Next CharIndex
                Case 3
                    FoundAt = InStr(1, m_Text1M, " ", vbBinaryCompare)
                    Do While FoundAt > 0
                        SpaceCount = SpaceCount + 1
                        FoundAt = InStr(FoundAt + 1, m_Text1M, " ", vbBinaryCompare)
                    Loop
                Case 4
                    SpaceCount = Len(m_Text1M) - Len(Replace(m_Text1M, " ", vbNullString))
            End Select
            Accumulated = Accumulated + SpaceCount
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G10_Spaces = Accumulated

End Function

Private Function G11_Swap(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                        TIME SWAPPING TWO LONG STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Group C3-19: swaps two 1,500-char strings n times, or two Long indices
'   that point to them
'
' WHY THIS EXISTS
'   Shows the cost of swapping long strings, as a sort does, against
'   swapping indices
'
' INPUTS
'   n
'     Number of swaps
'
'   Mode
'     1 = tmp = s1: s1 = s2: s2 = tmp, any other value = swap two Long
'     indices
'
' RETURNS
'   The code of the first character of the string now in first place, the
'   same for both modes
'
' BEHAVIOR
'   Builds one string of 1,500 "-" and one of 1,500 "+", swaps n times,
'   and returns the checksum
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: no PROC_NAME is added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex           As Long     'Swap number
    Dim Pair(0 To 1)        As String   'The two long strings
    Dim SwapTemp            As String   'Temporary string of the swap (Mode 1)
    Dim PairIndex(0 To 1)   As Long     'Indices into Pair (other modes)
    Dim IndexTemp           As Long     'Temporary index of the swap (other modes)

'------------------------------------------------------------------------------
' BUILD THE PAIR
'------------------------------------------------------------------------------
    'Two long strings and the indices that point to them
        Pair(0) = String$(1500, "-")
        Pair(1) = String$(1500, "+")
        PairIndex(0) = 0
        PairIndex(1) = 1

'------------------------------------------------------------------------------
' TIMED SWAP
'------------------------------------------------------------------------------
    'Swap the strings or the indices n times and return the checksum
        If Mode = 1 Then
            For LoopIndex = 1 To n
                SwapTemp = Pair(0)
                Pair(0) = Pair(1)
                Pair(1) = SwapTemp
            Next LoopIndex
            G11_Swap = Asc(Pair(0))
        Else
            For LoopIndex = 1 To n
                IndexTemp = PairIndex(0)
                PairIndex(0) = PairIndex(1)
                PairIndex(1) = IndexTemp
            Next LoopIndex
            G11_Swap = Asc(Pair(PairIndex(0)))
        End If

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
'   The median is the figure reported for each variant; it ignores one
'   slow or fast outlier
'
' INPUTS
'   s
'     Timings, indexed (variant, run)
'
'   v
'     Variant whose timings are used
'
' RETURNS
'   The middle value of the sorted timings (RUNS is odd)
'
' BEHAVIOR
'   Copies the timings of variant v and sorts them by insertion
'
' ERROR POLICY
'   None: errors propagate to BENCH3_Run
'
' DEPENDENCIES
'   RUNS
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
    Const PROC_NAME As String = "M_BookBench3.Median"

    Dim SortedRuns(1 To RUNS)   As Double   'Timings of variant v, sorted in place
    Dim RunIndex                As Long     'Run being inserted
    Dim ScanIndex               As Long     'Position compared during insertion
    Dim Current                 As Double   'Timing being inserted

'------------------------------------------------------------------------------
' COPY THE TIMINGS
'------------------------------------------------------------------------------
    'Copy the timings of variant v
        For RunIndex = 1 To RUNS
            SortedRuns(RunIndex) = s(v, RunIndex)
        Next RunIndex

'------------------------------------------------------------------------------
' SORT THE TIMINGS
'------------------------------------------------------------------------------
    'Insertion sort, ascending
        For RunIndex = 2 To RUNS
            Current = SortedRuns(RunIndex)
            ScanIndex = RunIndex - 1
            Do While ScanIndex >= 1
                If SortedRuns(ScanIndex) <= Current Then Exit Do
                SortedRuns(ScanIndex + 1) = SortedRuns(ScanIndex)
                ScanIndex = ScanIndex - 1
            Loop
            SortedRuns(ScanIndex + 1) = Current
        Next RunIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the middle value
        Median = SortedRuns((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          FASTEST RUN OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the smallest of the RUNS timings of variant v
'
' INPUTS
'   s
'     Timings, indexed (variant, run)
'
'   v
'     Variant whose timings are used
'
' RETURNS
'   The smallest timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunIndex    As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the smallest timing
        MinOf = s(v, 1)
        For RunIndex = 2 To RUNS
            If s(v, RunIndex) < MinOf Then MinOf = s(v, RunIndex)
        Next RunIndex

End Function

Private Function MaxOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          SLOWEST RUN OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest of the RUNS timings of variant v
'
' INPUTS
'   s
'     Timings, indexed (variant, run)
'
'   v
'     Variant whose timings are used
'
' RETURNS
'   The largest timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunIndex    As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the largest timing
        MaxOf = s(v, 1)
        For RunIndex = 2 To RUNS
            If s(v, RunIndex) > MaxOf Then MaxOf = s(v, RunIndex)
        Next RunIndex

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
'   "64-bit" when Win64 is defined, "32-bit" otherwise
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
'   Returns s left-aligned in a field of w characters
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Field width
'
' RETURNS
'   s padded with spaces, or cut, to exactly w characters
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Append spaces and keep the first w characters
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                             PAD TEXT ON THE LEFT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns s right-aligned in a field of w characters
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Field width
'
' RETURNS
'   s preceded by spaces, or cut to its last w characters
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Prepend spaces and keep the last w characters
        PadL = Right$(Space$(w) & s, w)

End Function

Private Sub Say(ByVal s As String)

'
'------------------------------------------------------------------------------
'                              PRINT ONE LOG LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints s to the Immediate window and keeps it for the results sheet
'
' INPUTS
'   s
'     Line to print
'
' RETURNS
'   Nothing
'
' NOTES
'   m_Lines must have been created by BENCH3_Run
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRINT
'------------------------------------------------------------------------------
    'Print and keep the line
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                         WRITE THE LOG TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every logged line to column A of a new worksheet
'
' WHY THIS EXISTS
'   Keeps the results in the workbook so they can be saved as a results
'   file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Does nothing when there are no lines. Otherwise adds a sheet named
'   BENCH3_hhnnss, writes the lines as text (with a leading apostrophe) in
'   one block, sets the font to Consolas and column A to width 140
'
' ERROR POLICY
'   Best-effort: every error is ignored (On Error Resume Next)
'
' DEPENDENCIES
'   Excel object model (ThisWorkbook); m_Lines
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
    Const PROC_NAME As String = "M_BookBench3.WriteSheet"

    Dim OutSheet        As Worksheet    'Sheet added for the results
    Dim RowIndex        As Long         'Row of the line copied
    Dim OutputValues()  As Variant      'Lines as a one-column block
    Dim LogLine         As Variant      'One logged line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' VALIDATE INPUTS
'------------------------------------------------------------------------------
    'Nothing to write without lines
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub

'------------------------------------------------------------------------------
' COPY THE LINES
'------------------------------------------------------------------------------
    'Copy each line as text into a one-column block
        ReDim OutputValues(1 To m_Lines.Count, 1 To 1)
        For Each LogLine In m_Lines
            RowIndex = RowIndex + 1
            OutputValues(RowIndex, 1) = "'" & LogLine
        Next LogLine

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add a sheet named after the time and write the block
        Set OutSheet = ThisWorkbook.Worksheets.Add
        OutSheet.Name = "BENCH3_" & Format$(Now, "hhnnss")
        OutSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputValues
    'Use a fixed-width font and a wide column
        OutSheet.Cells.Font.Name = "Consolas"
        OutSheet.Columns(1).ColumnWidth = 140

End Sub

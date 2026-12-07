Attribute VB_Name = "M_BookBench"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench
'------------------------------------------------------------------------------
' PURPOSE
'   Micro-benchmarks for the "VB6 tricks" review, chapter 1 (language
'   basics): eight groups of variants that compute the same result in
'   different ways
'
' WHY THIS EXISTS
'   Produces run A of docs/RECOMMENDATIONS.md: each book tip is timed on
'   real Excel before it is recommended, refuted or discarded
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH_RunAll checks that no other Excel or GitHub runner job is busy,
'   times every case (1 warm-up + 5 measured runs, order alternated), and
'   prints the medians to the Immediate window (Ctrl+G) and to a new sheet.
'   BENCH_RunAllForce skips the busy check.
'   Groups:
'     - G1 T13 DoEvents in a loop
'     - G2 T8b minimum of three Doubles
'     - G3 T6b pass a 100,000-char String ByRef or ByVal
'     - G4 T6b pass a 10000 x 20 Variant array ByRef or ByVal
'     - G5 T17 maximum of three Doubles
'     - G6 T9/12/18 read a value, and the cost of a call
'     - G7 T15 For Each over Array() in a loop
'     - G8 T2/2b counter and accumulator type
'
' ERROR POLICY
'   BENCH_Run reports any error as a line of the report, then restores the
'   Excel settings it changed. The pre-flight probes are best-effort
'
' DEPENDENCIES
'   Excel Application, kernel32 QueryPerformanceCounter /
'   QueryPerformanceFrequency, WMI (winmgmts) for the pre-flight check
'
' NOTES
'   Import into an empty macro-enabled workbook, then run BENCH_RunAll
'   (Alt+F8).
'   Every group checks that all its variants return the same checksum: a
'   timing is reported only for variants that compute the same result.
'   The code inside the timed variants is the code whose timings are
'   published; a change to it invalidates run A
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
    #Else
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const RUNS              As Long = 5             'Timed runs per variant
    Private Const GROUPS            As Long = 8             'Number of benchmark groups
    Private Const MAX_VARIANTS      As Long = 6             'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private m_Name(1 To GROUPS)                     As String       'Title per group
    Private m_N(1 To GROUPS)                        As Long         'Loop passes per group
    Private m_Ops(1 To GROUPS)                      As Double       'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                    As Long         'Number of variants per group
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String       'Label per group and variant

    Private m_Step                                  As Double       'Value read by group 6
    Private m_Str                                   As String       '100,000-char string for group 3
    Private m_Arr                                   As Variant      '10000 x 20 Variant array for group 4
    Private m_Primes(0 To 9)                        As Long         'First ten primes for group 7
    Private m_Lines                                 As Collection   'Report lines for the sheet


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH_RunAll()

'
'------------------------------------------------------------------------------
'                                RUN ALL GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every benchmark group after the pre-flight busy check
'
' WHY THIS EXISTS
'   The macro to start from Alt+F8 for a normal run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH_Run without forcing, so a busy machine stops the run
'
' ERROR POLICY
'   Errors are reported by BENCH_Run
'
' DEPENDENCIES
'   BENCH_Run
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
    'Run every group, stopping if the machine is busy
        BENCH_Run False

End Sub

Public Sub BENCH_RunAllForce()

'
'------------------------------------------------------------------------------
'                      RUN ALL GROUPS WITHOUT BUSY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every benchmark group even when the pre-flight check finds the
'   machine busy
'
' WHY THIS EXISTS
'   Allows a run on a machine that cannot be made idle; the report then
'   says the results may be noisy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH_Run with Force set to True
'
' ERROR POLICY
'   Errors are reported by BENCH_Run
'
' DEPENDENCIES
'   BENCH_Run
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
    'Run every group, whatever the pre-flight check finds
        BENCH_Run True

End Sub

Public Property Get BENCH_StepValue() As Double

'
'------------------------------------------------------------------------------
'                             READ THE STEP VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the module step value m_Step
'
' WHY THIS EXISTS
'   Group 6 (G6_Property) times a value read through a Property Get in a
'   standard module
'
' INPUTS
'   None
'
' RETURNS
'   The current value of m_Step (1.5 after Setup)
'
' BEHAVIOR
'   Reads m_Step
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Called inside a timed loop: keep the body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the module step
        BENCH_StepValue = m_Step

End Property

Private Sub BENCH_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                         TIME EVERY GROUP AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Times every variant of every group and reports the medians
'
' WHY THIS EXISTS
'   The two public entry points share one run; only the busy check differs
'
' INPUTS
'   Force
'     True to run even when the pre-flight check finds the machine busy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - saves ScreenUpdating, EnableEvents and Calculation
'     - prints a time stamp, the Excel version, build, bitness and
'       operating system
'     - stops unless Preflight passes
'     - turns off screen updating and events, sets manual calculation
'     - builds the test data and the group table (Setup)
'     - per group: one untimed warm-up run per variant, then RUNS timed
'       runs per variant with QueryPerformanceCounter, the order of the
'       variants reversed on even runs
'     - prints, per variant, the median in ms, ns per operation, the ratio
'       to the fastest median, the spread % and whether the checksum
'       equals the one of variant 1
'     - restores the settings and writes the report to a new sheet
'
' ERROR POLICY
'   Any error, including one raised by a timed variant, is printed as
'   "ERROR <number>: <description>"; the settings are then restored and
'   the report written
'
' DEPENDENCIES
'   Preflight, Setup, RunCase, Median, MinOf, MaxOf, Say, Pad, PadL,
'   Bitness, WriteSheet, QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   spread % = (slowest - fastest run) / median. Above 20: noisy, rerun.
'   Every run, warm-up included, is compared with the warm-up of variant
'   1; the first difference is kept. The published run A used the
'   earlier check of the last run only: see "Result checks" in
'   docs/RECOMMENDATIONS.md
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.BENCH_Run"

    Dim SavedScreenUpdating     As Boolean                          'ScreenUpdating before the run
    Dim SavedEnableEvents       As Boolean                          'EnableEvents before the run
    Dim SavedCalculation        As Long                             'Calculation mode before the run
    Dim GroupIndex              As Long                             'Current group
    Dim VariantIndex            As Long                             'Current variant
    Dim RunIndex                As Long                             'Current timed run
    Dim OrderIndex              As Long                             'Position in the order of the variants
    Dim CounterFrequency        As Currency                         'Performance counter frequency
    Dim StartCount              As Currency                         'Counter before a timed run
    Dim EndCount                As Currency                         'Counter after a timed run
    Dim RunSeconds()            As Double                           'Seconds per variant and run
    Dim Checksums()             As Double                           'Warm-up checksum per variant
    Dim RunCheck                As Double                           'Checksum of the current timed run
    Dim ExpectedCheck           As Double                           'Checksum the current run must match
    Dim IsDifferent()           As Boolean                          'True once a variant differed
    Dim FirstBadValue()         As Double                           'First differing checksum per variant
    Dim MedianSeconds()         As Double                           'Median seconds per variant
    Dim FastestSeconds          As Double                           'Smallest median of the group
    Dim SpreadPercent           As Double                           'Run spread as a percentage of the median
    Dim ReportLine              As String                           'One result line
    Dim IsSameResult            As Boolean                          'Checksum equals the one of variant 1

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the application settings the run changes
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Report any error, then restore the settings
        On Error GoTo Fail

'------------------------------------------------------------------------------
' START THE REPORT
'------------------------------------------------------------------------------
    'Start a new list of report lines
        Set m_Lines = New Collection
    'Print the time stamp and the Excel environment
        Say "M_BookBench  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless the run is forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE THE RUN
'------------------------------------------------------------------------------
    'Turn off screen updating, events and automatic calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the test data and the group table
        Setup
    'Read the performance counter frequency
        QueryPerformanceFrequency CounterFrequency

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group, then print its results
        For GroupIndex = 1 To GROUPS
            ReDim RunSeconds(1 To m_Count(GroupIndex), 1 To RUNS)
            ReDim Checksums(1 To m_Count(GroupIndex))
            ReDim IsDifferent(1 To m_Count(GroupIndex))
            ReDim FirstBadValue(1 To m_Count(GroupIndex))
            ReDim MedianSeconds(1 To m_Count(GroupIndex))
            'Warm-up, one run per variant, not timed
            For VariantIndex = 1 To m_Count(GroupIndex)
                Checksums(VariantIndex) = RunCase(GroupIndex, VariantIndex)
            Next VariantIndex
            'The warm-up of each variant is compared with that of variant 1
            For VariantIndex = 2 To m_Count(GroupIndex)
                If Checksums(VariantIndex) <> Checksums(1) Then
                    IsDifferent(VariantIndex) = True
                    FirstBadValue(VariantIndex) = Checksums(VariantIndex)
                End If
            Next VariantIndex
            'Measured runs, order reversed on even runs
            For RunIndex = 1 To RUNS
                For OrderIndex = 1 To m_Count(GroupIndex)
                    If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex _
                        Else VariantIndex = m_Count(GroupIndex) + 1 - OrderIndex
                    QueryPerformanceCounter StartCount
                    RunCheck = RunCase(GroupIndex, VariantIndex)
                    QueryPerformanceCounter EndCount
                    RunSeconds(VariantIndex, RunIndex) = (EndCount - StartCount) / CounterFrequency
                    'Every timed run is checked; the first difference is kept
                    ExpectedCheck = Checksums(1)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantIndex) Then
                        IsDifferent(VariantIndex) = True
                        FirstBadValue(VariantIndex) = RunCheck
                    End If
                Next OrderIndex
            Next RunIndex
            'Find the median of each variant and the fastest median
            FastestSeconds = 0
            For VariantIndex = 1 To m_Count(GroupIndex)
                MedianSeconds(VariantIndex) = Median(RunSeconds, VariantIndex)
                If FastestSeconds = 0 Or MedianSeconds(VariantIndex) < FastestSeconds Then _
                    FastestSeconds = MedianSeconds(VariantIndex)
            Next VariantIndex
            'Print the group title and the column headings
            Say vbNullString
            Say "G" & GroupIndex & "  " & m_Name(GroupIndex) & "  (n=" & _
                Format$(m_N(GroupIndex), "#,##0") & ")"
            Say "    " & Pad("variant", 42) & PadL("median ms", 11) & PadL("ns/op", 11) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            'Print one line per variant
            For VariantIndex = 1 To m_Count(GroupIndex)
                SpreadPercent = (MaxOf(RunSeconds, VariantIndex) - _
                    MinOf(RunSeconds, VariantIndex)) / MedianSeconds(VariantIndex) * 100
                IsSameResult = Not IsDifferent(VariantIndex)
                ReportLine = "    " & Pad(m_Label(GroupIndex, VariantIndex), 42) & _
                    PadL(Format$(MedianSeconds(VariantIndex) * 1000, "0.000"), 11) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / m_Ops(GroupIndex) * 1000000000#, _
                    "0.0"), 11) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / FastestSeconds, "0.00"), 11) & _
                    PadL(Format$(SpreadPercent, "0"), 10) & "  " & _
                    IIf(IsSameResult, "same", "DIFFERENT " & FirstBadValue(VariantIndex) & " vs " & _
                    Checksums(1))
                Say ReportLine
            Next VariantIndex
        Next GroupIndex
    'Print the rule for reading the spread
        Say vbNullString
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore the application settings
        Application.Calculation = SavedCalculation
        Application.EnableEvents = SavedEnableEvents
        Application.ScreenUpdating = SavedScreenUpdating
    'Write the report to a new sheet
        WriteSheet
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Print the error, then restore the settings and write the report
        Say "ERROR " & Err.Number & ": " & Err.Description
        Resume Finish

End Sub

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
'   Reports whether the benchmark may run
'
' WHY THIS EXISTS
'   Another Excel, a GitHub runner job or a busy CPU makes the timings
'   noisy
'
' INPUTS
'   Force
'     True to run even when the machine is busy
'
' RETURNS
'   True when the machine is idle or Force is True, otherwise False
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load,
'   prints the findings and the reasons the machine is busy:
'     - more than one Excel
'     - any runner job
'     - average CPU above 10% or maximum above 30%
'
' ERROR POLICY
'   No handler: the probes it calls are best-effort and return -1 when
'   they fail, which does not count as busy
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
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
    Const PROC_NAME             As String = "M_BookBench.Preflight"

    Dim ExcelCount              As Long                             'Running EXCEL.EXE processes
    Dim RunnerCount             As Long                             'Running Runner.Worker.exe processes
    Dim CpuAverage              As Double                           'Average CPU load in percent
    Dim CpuMaximum              As Double                           'Highest CPU load in percent
    Dim BusyReasons             As String                           'Reasons the machine is busy, empty if idle

'------------------------------------------------------------------------------
' PROBE THE MACHINE
'------------------------------------------------------------------------------
    'Count the processes that would disturb the timings
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
    'Sample the CPU load
        CpuLoad CpuAverage, CpuMaximum

'------------------------------------------------------------------------------
' COLLECT THE BUSY REASONS
'------------------------------------------------------------------------------
    'Print what the probes found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuMaximum, "0") & "%"
    'List every reason the machine is busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuMaximum > 30 Then BusyReasons = BusyReasons & " CPU is busy;"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns how many processes with the given image name are running
'
' INPUTS
'   ExeName
'     Image name, for example "EXCEL.EXE"
'
' RETURNS
'   The number of processes, or -1 when WMI cannot be queried
'
' ERROR POLICY
'   Best-effort: any error returns -1
'
' DEPENDENCIES
'   WMI (winmgmts, Win32_Process)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.ProcessCount"

    Dim WmiService              As Object                               'WMI service of the local machine
    Dim Processes               As Object                               'Matching Win32_Process rows

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 on any error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' QUERY THE PROCESSES
'------------------------------------------------------------------------------
    'Connect to WMI and list the processes with this name
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
        Set Processes = WmiService.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & ExeName & "'")
    'Return their number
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
    'Signal that the count is unknown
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
'   Preflight refuses to run on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent, or -1 on error
'
'   MaxOut
'     Receives the highest load in percent, or -1 on error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the _Total processor time from WMI six times, one second apart,
'   and ignores the first sample, which is often 0
'
' ERROR POLICY
'   Best-effort: any error sets both outputs to -1
'
' DEPENDENCIES
'   WMI (Win32_PerfFormattedData_PerfOS_Processor), Application.Wait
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
    Const PROC_NAME             As String = "M_BookBench.CpuLoad"

    Dim WmiService              As Object                           'WMI service of the local machine
    Dim ProcessorSamples        As Object                           'Rows returned by one query
    Dim ProcessorSample         As Object                           'One row of the query
    Dim SampleIndex             As Long                             'Current sample
    Dim LoadTotal               As Double                           'Sum of the kept samples
    Dim SampleCount             As Long                             'Number of kept samples
    Dim LoadPercent             As Double                           'Load of the latest sample

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 in both outputs on any error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Connect to WMI
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
    'Take six samples one second apart
        For SampleIndex = 1 To 6
            Set ProcessorSamples = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each ProcessorSample In ProcessorSamples
                LoadPercent = CDbl(ProcessorSample.PercentProcessorTime)
            Next ProcessorSample
            'Skip the first sample, which is often 0
            If SampleIndex > 1 Then
                LoadTotal = LoadTotal + LoadPercent
                SampleCount = SampleCount + 1
                If LoadPercent > MaxOut Then MaxOut = LoadPercent
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleIndex
    'Average the kept samples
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
    'Signal that the load is unknown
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
'   Fills the module data the variants read and defines the eight groups
'
' WHY THIS EXISTS
'   The data is built once, before any timing, so no variant pays for it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets m_Step to 1.5, m_Str to 100,000 "x", m_Arr to a 10000 x 20 array
'   of i * 0.5 + j, m_Primes to the first ten primes, then defines each
'   group: number, title, loop passes, operations per run and variant
'   labels
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   DefineGroup
'
' NOTES
'   The labels and passes here must match RunCase and the G* functions
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.Setup"

    Dim RowIndex                As Long                         'Row of the source array
    Dim ColumnIndex             As Long                         'Column of the source array
    Dim SourceArray()           As Variant                      'Array copied to m_Arr

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'Set the value and the string the groups read
        m_Step = 1.5
        m_Str = String$(100000, "x")
    'Build the 10000 x 20 array
        ReDim SourceArray(1 To 10000, 1 To 20)
        For RowIndex = 1 To 10000
            For ColumnIndex = 1 To 20
                SourceArray(RowIndex, ColumnIndex) = RowIndex * 0.5 + ColumnIndex
            Next ColumnIndex
        Next RowIndex
        m_Arr = SourceArray
    'Store the first ten primes
        m_Primes(0) = 2
        m_Primes(1) = 3
        m_Primes(2) = 5
        m_Primes(3) = 7
        m_Primes(4) = 11
        m_Primes(5) = 13
        m_Primes(6) = 17
        m_Primes(7) = 19
        m_Primes(8) = 23
        m_Primes(9) = 29

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Group 1: DoEvents in a loop
        DefineGroup 1, "T13 DoEvents in a loop", 20000, 20000, _
            Array("no DoEvents", "DoEvents every pass", "DoEvents if i Mod 1000 = 0", _
            "DoEvents every 0.1 s (Timer)")
    'Group 2: minimum of three Doubles
        DefineGroup 2, "T8b minimum of three Doubles", 200000, 200000, _
            Array("two If", "Switch(...)", "WorksheetFunction.Min")
    'Groups 3 and 4: ByRef against ByVal
        DefineGroup 3, "T6b pass a 100,000-char String", 10000, 10000, _
            Array("ByRef s As String", "ByVal s As String")
        DefineGroup 4, "T6b pass a 10000x20 Variant array", 200, 200, _
            Array("ByRef v As Variant", "ByVal v As Variant")
    'Group 5: maximum of three Doubles
        DefineGroup 5, "T17 maximum of three Doubles", 300000, 300000, _
            Array("inline If", "typed Max2(Max2(a,b),c)", "ParamArray (book v1)", _
            "ParamArray + IsMissing (book v2)")
    'Group 6: where the value lives, and the cost of a call
        DefineGroup 6, "T9/12/18 read a value, call cost", 5000000, 5000000, _
            Array("local variable", "Static variable", "module variable", _
            "Property Get in .bas", "Sub call per pass", "GoSub per pass")
    'Group 7: For Each over an Array() literal
        DefineGroup 7, "T15 For Each over Array() in a loop", 100000, 1000000, _
            Array("For Each p In Array(10 primes)", "For i over Long array (built once)")
    'Group 8: counter and accumulator types
        DefineGroup 8, "T2/2b counter and accumulator type", 200, 6000000, _
            Array("Long counter, Double sum", "Integer counter, Double sum", _
            "Variant counter, Variant sum")

End Sub

Private Sub DefineGroup( _
    ByVal g As Long, _
    ByVal GroupName As String, _
    ByVal n As Long, _
    ByVal Ops As Double, _
    ByVal Labels As Variant)
'
'------------------------------------------------------------------------------
'                               DEFINE ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the title, passes, operations and variant labels of one group
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Title printed above the group
'
'   n
'     Loop passes handed to each variant
'
'   Ops
'     Operations per run, used for ns/op
'
'   Labels
'     Array of variant labels; its length sets the number of variants
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.DefineGroup"

    Dim LabelIndex              As Long                                 'Current variant label

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the group settings
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
    'Store one label per variant
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelIndex = 1 To m_Count(g)
            m_Label(g, LabelIndex) = Labels(LBound(Labels) + LabelIndex - 1)
        Next LabelIndex

End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                               RUN ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs variant v of group g once and returns its checksum
'
' WHY THIS EXISTS
'   BENCH_Run times every variant through one call site
'
' INPUTS
'   g
'     Group number
'
'   v
'     Variant number within the group
'
' RETURNS
'   The checksum of the variant, or 0 for an unknown group and variant
'
' BEHAVIOR
'   Reads the loop passes of the group and dispatches on g * 10 + v
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   G1_DoEvents to G8_Variant
'
' NOTES
'   Runs inside the timed interval: no Case Else is added and the dispatch
'   is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iterations              As Long         'Loop passes of the group

'------------------------------------------------------------------------------
' RUN THE VARIANT
'------------------------------------------------------------------------------
    'Read the loop passes of the group
        Iterations = m_N(g)
    'Call the variant
        Select Case g * 10 + v
            Case 11
                RunCase = G1_DoEvents(Iterations, 1)
            Case 12
                RunCase = G1_DoEvents(Iterations, 2)
            Case 13
                RunCase = G1_DoEvents(Iterations, 3)
            Case 14
                RunCase = G1_DoEvents(Iterations, 4)
            Case 21
                RunCase = G2_MinIf(Iterations)
            Case 22
                RunCase = G2_MinSwitch(Iterations)
            Case 23
                RunCase = G2_MinWorksheet(Iterations)
            Case 31
                RunCase = G3_StrByRef(Iterations)
            Case 32
                RunCase = G3_StrByVal(Iterations)
            Case 41
                RunCase = G4_ArrByRef(Iterations)
            Case 42
                RunCase = G4_ArrByVal(Iterations)
            Case 51
                RunCase = G5_MaxInline(Iterations)
            Case 52
                RunCase = G5_MaxTyped(Iterations)
            Case 53
                RunCase = G5_MaxParam1(Iterations)
            Case 54
                RunCase = G5_MaxParam2(Iterations)
            Case 61
                RunCase = G6_Local(Iterations)
            Case 62
                RunCase = G6_Static(Iterations)
            Case 63
                RunCase = G6_Module(Iterations)
            Case 64
                RunCase = G6_Property(Iterations)
            Case 65
                RunCase = G6_SubCall(Iterations)
            Case 66
                RunCase = G6_GoSub(Iterations)
            Case 71
                RunCase = G7_ArrayLiteral(Iterations)
            Case 72
                RunCase = G7_LongArray(Iterations)
            Case 81
                RunCase = G8_Long(Iterations)
            Case 82
                RunCase = G8_Integer(Iterations)
            Case 83
                RunCase = G8_Variant(Iterations)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                                 G1 DOEVENTS
'
'------------------------------------------------------------------------------
'

Private Function G1_DoEvents(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                     SUM A LOOP WITH OR WITHOUT DOEVENTS
'------------------------------------------------------------------------------
' PURPOSE
'   Group 1 (T13): sums 1 to n, calling DoEvents as Mode asks
'
' WHY THIS EXISTS
'   Measures what DoEvents costs in a loop, on every pass and throttled
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 no DoEvents
'       - 2 DoEvents on every pass
'       - 3 DoEvents when the pass number is a multiple of 1000
'       - 4 DoEvents at most every 0.1 s, by Timer
'
' RETURNS
'   The sum of 1 to n, the same for every mode
'
' BEHAVIOR
'   Adds each pass number to the sum, then yields as the mode asks
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   VBA Timer and DoEvents
'
' NOTES
'   Timed code: the loop is kept as published. Mode 4 uses Timer without
'   midnight handling (docs/RECOMMENDATIONS.md). The one-line If of mode 4
'   runs two statements when true, so it stays on one line
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum
    Dim NextYieldTime           As Single       'Timer value of the next DoEvents (mode 4)

'------------------------------------------------------------------------------
' SCHEDULE THE FIRST YIELD
'------------------------------------------------------------------------------
    'Allow the first clock-based DoEvents 0.1 s from now
        NextYieldTime = Timer + 0.1

'------------------------------------------------------------------------------
' SUM THE PASSES
'------------------------------------------------------------------------------
    'Sum the pass numbers, yielding as the mode asks
        For PassIndex = 1 To n
            Accumulator = Accumulator + PassIndex
            Select Case Mode
                Case 2
                    DoEvents
                Case 3
                    If PassIndex Mod 1000 = 0 Then DoEvents
                Case 4
                    If Timer >= NextYieldTime Then DoEvents: NextYieldTime = Timer + 0.1
            End Select
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G1_DoEvents = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'                             G2 MINIMUM OF THREE
'
'------------------------------------------------------------------------------
'

Private Function G2_MinIf(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                         MINIMUM OF THREE WITH TWO IF
'------------------------------------------------------------------------------
' PURPOSE
'   Group 2 (T8b), variant 1: sums the minimum of three Doubles found with
'   two If statements
'
' WHY THIS EXISTS
'   The baseline against Switch and WorksheetFunction.Min
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the minima, the same for every variant of group 2
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; keeps the smallest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Minimum                 As Double       'Smallest of the three
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MINIMA
'------------------------------------------------------------------------------
    'Find the minimum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Minimum = ValueA
            If ValueB < Minimum Then Minimum = ValueB
            If ValueC < Minimum Then Minimum = ValueC
            Accumulator = Accumulator + Minimum
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G2_MinIf = Accumulator

End Function

Private Function G2_MinSwitch(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                         MINIMUM OF THREE WITH SWITCH
'------------------------------------------------------------------------------
' PURPOSE
'   Group 2 (T8b), variant 2: sums the minimum of three Doubles found with
'   Switch(...)
'
' WHY THIS EXISTS
'   Measures Switch against plain If statements
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the minima, the same for every variant of group 2
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; Switch picks the
'   smallest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   VBA Switch
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MINIMA
'------------------------------------------------------------------------------
    'Find the minimum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Accumulator = Accumulator + CDbl(Switch(ValueA <= ValueB And ValueA <= ValueC, ValueA, _
                ValueB <= ValueA And ValueB <= ValueC, ValueB, True, ValueC))
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G2_MinSwitch = Accumulator

End Function

Private Function G2_MinWorksheet(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                   MINIMUM OF THREE WITH WORKSHEETFUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Group 2 (T8b), variant 3: sums the minimum of three Doubles found with
'   WorksheetFunction.Min
'
' WHY THIS EXISTS
'   Measures a WorksheetFunction call in a loop against VBA code
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the minima, the same for every variant of group 2
'
' BEHAVIOR
'   Keeps one WorksheetFunction reference, then per pass: a = i Mod 97,
'   b = i Mod 89, c = i Mod 83; Min picks the smallest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   Excel WorksheetFunction.Min
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long                 'Loop counter
    Dim ValueA                  As Double               'First value
    Dim ValueB                  As Double               'Second value
    Dim ValueC                  As Double               'Third value
    Dim Accumulator             As Double               'Running sum, the checksum
    Dim SheetFunctions          As WorksheetFunction    'Excel worksheet functions

'------------------------------------------------------------------------------
' STORE REFERENCES
'------------------------------------------------------------------------------
    'Keep one reference to the worksheet functions
        Set SheetFunctions = Application.WorksheetFunction

'------------------------------------------------------------------------------
' SUM THE MINIMA
'------------------------------------------------------------------------------
    'Find the minimum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Accumulator = Accumulator + SheetFunctions.Min(ValueA, ValueB, ValueC)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G2_MinWorksheet = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'                         G3 / G4 BYVAL AGAINST BYREF
'
'------------------------------------------------------------------------------
'

Private Function LenByRef(ByRef s As String) As Long

'
'------------------------------------------------------------------------------
'                       LENGTH OF A STRING PASSED BYREF
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the length of a string received ByRef
'
' INPUTS
'   s
'     String to measure, passed by reference
'
' RETURNS
'   Len(s)
'
' NOTES
'   Called inside the timed loop of G3_StrByRef: keep the signature and
'   the body as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the length
        LenByRef = Len(s)

End Function

Private Function LenByVal(ByVal s As String) As Long

'
'------------------------------------------------------------------------------
'                       LENGTH OF A STRING PASSED BYVAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the length of a string received ByVal, which copies it
'
' INPUTS
'   s
'     String to measure, passed by value
'
' RETURNS
'   Len(s)
'
' NOTES
'   Called inside the timed loop of G3_StrByVal: keep the signature and
'   the body as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the length
        LenByVal = Len(s)

End Function

Private Function G3_StrByRef(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           PASS A LONG STRING BYREF
'------------------------------------------------------------------------------
' PURPOSE
'   Group 3 (T6b), variant 1: passes the 100,000-char m_Str ByRef n times
'
' WHY THIS EXISTS
'   The baseline for the cost of passing a long String ByVal
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the lengths, the same for both variants of group 3
'
' BEHAVIOR
'   Adds LenByRef(m_Str) to the sum on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   LenByRef, m_Str
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE LENGTHS
'------------------------------------------------------------------------------
    'Pass the string ByRef on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + LenByRef(m_Str)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G3_StrByRef = Accumulator

End Function

Private Function G3_StrByVal(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           PASS A LONG STRING BYVAL
'------------------------------------------------------------------------------
' PURPOSE
'   Group 3 (T6b), variant 2: passes the 100,000-char m_Str ByVal n times
'
' WHY THIS EXISTS
'   Measures the copy a ByVal String parameter makes on every call
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the lengths, the same for both variants of group 3
'
' BEHAVIOR
'   Adds LenByVal(m_Str) to the sum on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   LenByVal, m_Str
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE LENGTHS
'------------------------------------------------------------------------------
    'Pass the string ByVal on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + LenByVal(m_Str)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G3_StrByVal = Accumulator

End Function

Private Function ReadByRef(ByRef v As Variant) As Double

'
'------------------------------------------------------------------------------
'                          READ AN ARRAY PASSED BYREF
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of the first and the last element of a 10000 x 20
'   array received ByRef
'
' INPUTS
'   v
'     Variant holding the array, passed by reference
'
' RETURNS
'   v(1, 1) + v(10000, 20)
'
' NOTES
'   Called inside the timed loop of G4_ArrByRef: keep the signature and
'   the body as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read two elements
        ReadByRef = v(1, 1) + v(10000, 20)

End Function

Private Function ReadByVal(ByVal v As Variant) As Double

'
'------------------------------------------------------------------------------
'                          READ AN ARRAY PASSED BYVAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of the first and the last element of a 10000 x 20
'   array received ByVal, which copies it
'
' INPUTS
'   v
'     Variant holding the array, passed by value
'
' RETURNS
'   v(1, 1) + v(10000, 20)
'
' NOTES
'   Called inside the timed loop of G4_ArrByVal: keep the signature and
'   the body as they are. The ByVal array is what group 4 measures
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read two elements
        ReadByVal = v(1, 1) + v(10000, 20)

End Function

Private Function G4_ArrByRef(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           PASS A LARGE ARRAY BYREF
'------------------------------------------------------------------------------
' PURPOSE
'   Group 4 (T6b), variant 1: passes the 10000 x 20 m_Arr ByRef n times
'
' WHY THIS EXISTS
'   The baseline for the cost of passing a large Variant array ByVal
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the elements read, the same for both variants of group 4
'
' BEHAVIOR
'   Adds ReadByRef(m_Arr) to the sum on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   ReadByRef, m_Arr
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE READS
'------------------------------------------------------------------------------
    'Pass the array ByRef on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + ReadByRef(m_Arr)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G4_ArrByRef = Accumulator

End Function

Private Function G4_ArrByVal(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           PASS A LARGE ARRAY BYVAL
'------------------------------------------------------------------------------
' PURPOSE
'   Group 4 (T6b), variant 2: passes the 10000 x 20 m_Arr ByVal n times
'
' WHY THIS EXISTS
'   Measures the copy a ByVal Variant array parameter makes on every call
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the elements read, the same for both variants of group 4
'
' BEHAVIOR
'   Adds ReadByVal(m_Arr) to the sum on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   ReadByVal, m_Arr
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE READS
'------------------------------------------------------------------------------
    'Pass the array ByVal on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + ReadByVal(m_Arr)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G4_ArrByVal = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'                             G5 MAXIMUM OF THREE
'
'------------------------------------------------------------------------------
'

Private Function Max2(ByVal a As Double, ByVal b As Double) As Double

'
'------------------------------------------------------------------------------
'                            LARGER OF TWO DOUBLES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the larger of two Doubles
'
' INPUTS
'   a
'     First value
'
'   b
'     Second value
'
' RETURNS
'   a when a >= b, otherwise b
'
' NOTES
'   Called inside the timed loop of G5_MaxTyped: keep the body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the larger value
        If a >= b Then Max2 = a Else Max2 = b

End Function

Private Function MaxPA1(ParamArray args() As Variant) As Variant

'
'------------------------------------------------------------------------------
'                       LARGEST ARGUMENT, BOOK VERSION 1
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest of its arguments, as the book's first ParamArray
'   version does
'
' INPUTS
'   args
'     Values to compare; at least one
'
' RETURNS
'   The largest argument
'
' NOTES
'   Called inside the timed loop of G5_MaxParam1: keep the body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Largest                 As Variant      'Largest argument so far
    Dim ArgIndex                As Long         'Current argument

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Start from the first argument and keep the largest
        Largest = args(LBound(args))
        For ArgIndex = LBound(args) + 1 To UBound(args)
            If Largest < args(ArgIndex) Then Largest = args(ArgIndex)
        Next ArgIndex
        MaxPA1 = Largest

End Function

Private Function MaxPA2(ParamArray args() As Variant) As Variant

'
'------------------------------------------------------------------------------
'                       LARGEST ARGUMENT, BOOK VERSION 2
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest of its arguments, skipping missing ones, as the
'   book's second ParamArray version does
'
' INPUTS
'   args
'     Values to compare; missing arguments are skipped
'
' RETURNS
'   The largest argument, or Empty when every argument is missing
'
' NOTES
'   Called inside the timed loop of G5_MaxParam2: keep the body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Largest                 As Variant      'Largest argument so far, Empty at first
    Dim ArgIndex                As Long         'Current argument

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the largest argument that is not missing
        For ArgIndex = LBound(args) To UBound(args)
            If IsMissing(args(ArgIndex)) Then
                'Skip a missing argument
            ElseIf IsEmpty(Largest) Then
                Largest = args(ArgIndex)
            ElseIf Largest < args(ArgIndex) Then
                Largest = args(ArgIndex)
            End If
        Next ArgIndex
        MaxPA2 = Largest

End Function

Private Function G5_MaxInline(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                       MAXIMUM OF THREE WITH INLINE IF
'------------------------------------------------------------------------------
' PURPOSE
'   Group 5 (T17), variant 1: sums the maximum of three Doubles found with
'   two inline If statements
'
' WHY THIS EXISTS
'   The baseline against a typed function and the book's ParamArray
'   versions
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the maxima, the same for every variant of group 5
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; keeps the largest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Maximum                 As Double       'Largest of the three
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MAXIMA
'------------------------------------------------------------------------------
    'Find the maximum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Maximum = ValueA
            If ValueB > Maximum Then Maximum = ValueB
            If ValueC > Maximum Then Maximum = ValueC
            Accumulator = Accumulator + Maximum
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G5_MaxInline = Accumulator

End Function

Private Function G5_MaxTyped(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                    MAXIMUM OF THREE WITH A TYPED FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Group 5 (T17), variant 2: sums the maximum of three Doubles found with
'   Max2(Max2(a, b), c)
'
' WHY THIS EXISTS
'   Measures a typed two-argument function against inline code and
'   ParamArray
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the maxima, the same for every variant of group 5
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; two Max2 calls
'   pick the largest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   Max2
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MAXIMA
'------------------------------------------------------------------------------
    'Find the maximum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Accumulator = Accumulator + Max2(Max2(ValueA, ValueB), ValueC)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G5_MaxTyped = Accumulator

End Function

Private Function G5_MaxParam1(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                 MAXIMUM OF THREE WITH PARAMARRAY, VERSION 1
'------------------------------------------------------------------------------
' PURPOSE
'   Group 5 (T17), variant 3: sums the maximum of three Doubles found with
'   the book's first ParamArray function
'
' WHY THIS EXISTS
'   Measures the book's ParamArray helper against inline code
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the maxima, the same for every variant of group 5
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; MaxPA1 picks the
'   largest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   MaxPA1
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MAXIMA
'------------------------------------------------------------------------------
    'Find the maximum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Accumulator = Accumulator + CDbl(MaxPA1(ValueA, ValueB, ValueC))
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G5_MaxParam1 = Accumulator

End Function

Private Function G5_MaxParam2(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                 MAXIMUM OF THREE WITH PARAMARRAY, VERSION 2
'------------------------------------------------------------------------------
' PURPOSE
'   Group 5 (T17), variant 4: sums the maximum of three Doubles found with
'   the book's second ParamArray function (with IsMissing)
'
' WHY THIS EXISTS
'   Measures the book's ParamArray helper with its IsMissing check
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   The sum of the maxima, the same for every variant of group 5
'
' BEHAVIOR
'   Per pass: a = i Mod 97, b = i Mod 89, c = i Mod 83; MaxPA2 picks the
'   largest
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   MaxPA2
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim ValueA                  As Double       'First value
    Dim ValueB                  As Double       'Second value
    Dim ValueC                  As Double       'Third value
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE MAXIMA
'------------------------------------------------------------------------------
    'Find the maximum of three values on every pass
        For PassIndex = 1 To n
            ValueA = PassIndex Mod 97
            ValueB = PassIndex Mod 89
            ValueC = PassIndex Mod 83
            Accumulator = Accumulator + CDbl(MaxPA2(ValueA, ValueB, ValueC))
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G5_MaxParam2 = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'               G6 WHERE THE VALUE LIVES, AND THE COST OF A CALL
'
'------------------------------------------------------------------------------
'

Private Sub AddTo(ByRef acc As Double, ByVal x As Double)

'
'------------------------------------------------------------------------------
'                             ADD A VALUE TO A SUM
'------------------------------------------------------------------------------
' PURPOSE
'   Adds x to acc
'
' INPUTS
'   acc
'     Running sum, updated in place
'
'   x
'     Value to add
'
' RETURNS
'   Nothing
'
' NOTES
'   Called inside the timed loop of G6_SubCall: keep the body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ADD
'------------------------------------------------------------------------------
    'Add the value to the caller's sum
        acc = acc + x

End Sub

Private Function G6_Local(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                             ADD A LOCAL VARIABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 1: adds the step n times, read from a
'   local variable
'
' WHY THIS EXISTS
'   The baseline for reading a value from a Static or module variable, a
'   Property Get, a Sub call or GoSub
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Copies m_Step to a local, then adds the local on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   m_Step
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum
    Dim StepLocal               As Double       'Local copy of m_Step

'------------------------------------------------------------------------------
' LOAD THE STEP
'------------------------------------------------------------------------------
    'Copy the step to a local variable
        StepLocal = m_Step

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Add the local step on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + StepLocal
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_Local = Accumulator

End Function

Private Function G6_Static(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                            ADD A STATIC VARIABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 2: adds the step n times, read from a
'   Static variable
'
' WHY THIS EXISTS
'   Measures a Static variable against a local one
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Copies m_Step to the Static variable, then adds it on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   m_Step
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Static StepStatic           As Double       'Static copy of m_Step
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' LOAD THE STEP
'------------------------------------------------------------------------------
    'Copy the step to the Static variable
        StepStatic = m_Step

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Add the Static step on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + StepStatic
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_Static = Accumulator

End Function

Private Function G6_Module(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                            ADD A MODULE VARIABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 3: adds the step n times, read from the
'   module variable m_Step
'
' WHY THIS EXISTS
'   Measures a module-level variable against a local one
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Adds m_Step on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   m_Step
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Add the module step on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + m_Step
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_Module = Accumulator

End Function

Private Function G6_Property(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           ADD A PROPERTY GET VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 4: adds the step n times, read through
'   the Property Get BENCH_StepValue
'
' WHY THIS EXISTS
'   Measures a Property Get in a standard module against a local variable
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Adds BENCH_StepValue on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   BENCH_StepValue
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Read the step through the property on every pass
        For PassIndex = 1 To n
            Accumulator = Accumulator + BENCH_StepValue
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_Property = Accumulator

End Function

Private Function G6_SubCall(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                            ADD THROUGH A SUB CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 5: adds the step n times through a call
'   to the Sub AddTo
'
' WHY THIS EXISTS
'   Measures the cost of one Sub call per pass
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Copies m_Step to a local, then calls AddTo on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   AddTo, m_Step
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum
    Dim StepLocal               As Double       'Local copy of m_Step

'------------------------------------------------------------------------------
' LOAD THE STEP
'------------------------------------------------------------------------------
    'Copy the step to a local variable
        StepLocal = m_Step

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Add the step through a Sub call on every pass
        For PassIndex = 1 To n
            AddTo Accumulator, StepLocal
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_SubCall = Accumulator

End Function

Private Function G6_GoSub(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                              ADD THROUGH GOSUB
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (T9/12/18), variant 6: adds the step n times through GoSub
'
' WHY THIS EXISTS
'   Measures GoSub ... Return against a Sub call
'
' INPUTS
'   n
'     Loop passes
'
' RETURNS
'   n times m_Step, the same for every variant of group 6
'
' BEHAVIOR
'   Copies m_Step to a local, then jumps to AddStep on every pass
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   m_Step
'
' NOTES
'   Timed code: the loop and the AddStep block are kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Accumulator             As Double       'Running sum, the checksum
    Dim StepLocal               As Double       'Local copy of m_Step

'------------------------------------------------------------------------------
' LOAD THE STEP
'------------------------------------------------------------------------------
    'Copy the step to a local variable
        StepLocal = m_Step

'------------------------------------------------------------------------------
' SUM THE STEPS
'------------------------------------------------------------------------------
    'Add the step through GoSub on every pass
        For PassIndex = 1 To n
            GoSub AddStep
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_GoSub = Accumulator
    'Leave before the GoSub block
        Exit Function

'------------------------------------------------------------------------------
' GOSUB BLOCK
'------------------------------------------------------------------------------
AddStep:
    'Add the step and return to the loop
        Accumulator = Accumulator + StepLocal
        Return

End Function

'
'------------------------------------------------------------------------------
'
'           G7 FOR EACH OVER AN ARRAY() LITERAL INSIDE A LARGE LOOP
'
'------------------------------------------------------------------------------
'

Private Function G7_ArrayLiteral(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                        FOR EACH OVER AN ARRAY LITERAL
'------------------------------------------------------------------------------
' PURPOSE
'   Group 7 (T15), variant 1: sums the first ten primes n times with For
'   Each over an Array(...) literal
'
' WHY THIS EXISTS
'   Measures building an Array() and looping over it with For Each on
'   every pass of a large loop
'
' INPUTS
'   n
'     Outer loop passes
'
' RETURNS
'   n times the sum of the first ten primes, the same for both variants
'   of group 7
'
' BEHAVIOR
'   Per outer pass: For Each over Array(2, 3, ..., 29), adding each prime
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OuterIndex              As Long         'Outer loop counter
    Dim Prime                   As Variant      'Current element of the literal
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE PRIMES
'------------------------------------------------------------------------------
    'Loop over a new Array() literal on every outer pass
        For OuterIndex = 1 To n
            For Each Prime In Array(2, 3, 5, 7, 11, 13, 17, 19, 23, 29)
                Accumulator = Accumulator + Prime
            Next Prime
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G7_ArrayLiteral = Accumulator

End Function

Private Function G7_LongArray(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                       FOR OVER A LONG ARRAY BUILT ONCE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 7 (T15), variant 2: sums the first ten primes n times with a For
'   loop over the Long array m_Primes
'
' WHY THIS EXISTS
'   The alternative to an Array() literal: a typed array built once
'
' INPUTS
'   n
'     Outer loop passes
'
' RETURNS
'   n times the sum of the first ten primes, the same for both variants
'   of group 7
'
' BEHAVIOR
'   Per outer pass: For over m_Primes(0 To 9), adding each prime
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   m_Primes
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OuterIndex              As Long         'Outer loop counter
    Dim PrimeIndex              As Long         'Index in m_Primes
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE PRIMES
'------------------------------------------------------------------------------
    'Loop over the typed array on every outer pass
        For OuterIndex = 1 To n
            For PrimeIndex = 0 To 9
                Accumulator = Accumulator + m_Primes(PrimeIndex)
            Next PrimeIndex
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G7_LongArray = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'                       G8 COUNTER AND ACCUMULATOR TYPES
'
'------------------------------------------------------------------------------
'

Private Function G8_Long(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                           LONG COUNTER, DOUBLE SUM
'------------------------------------------------------------------------------
' PURPOSE
'   Group 8 (T2/2b), variant 1: sums 1 to 30000 n times with a Long
'   counter and a Double sum
'
' WHY THIS EXISTS
'   The baseline against an Integer counter and Variant counter and sum
'
' INPUTS
'   n
'     Outer passes of 30000
'
' RETURNS
'   n times the sum of 1 to 30000, the same for every variant of group 8
'
' BEHAVIOR
'   Per outer pass: adds every counter value from 1 to 30000
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OuterIndex              As Long         'Outer loop counter
    Dim Counter                 As Long         'Inner loop counter, the type under test
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE COUNTER
'------------------------------------------------------------------------------
    'Add every counter value on every outer pass
        For OuterIndex = 1 To n
            For Counter = 1 To 30000
                Accumulator = Accumulator + Counter
            Next Counter
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G8_Long = Accumulator

End Function

Private Function G8_Integer(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                         INTEGER COUNTER, DOUBLE SUM
'------------------------------------------------------------------------------
' PURPOSE
'   Group 8 (T2/2b), variant 2: sums 1 to 30000 n times with an Integer
'   counter and a Double sum
'
' WHY THIS EXISTS
'   Measures an Integer loop counter against a Long one
'
' INPUTS
'   n
'     Outer passes of 30000
'
' RETURNS
'   n times the sum of 1 to 30000, the same for every variant of group 8
'
' BEHAVIOR
'   Per outer pass: adds every counter value from 1 to 30000
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published. The Integer counter is
'   what this variant measures
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OuterIndex              As Long         'Outer loop counter
    Dim Counter                 As Integer      'Inner loop counter, the type under test
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE COUNTER
'------------------------------------------------------------------------------
    'Add every counter value on every outer pass
        For OuterIndex = 1 To n
            For Counter = 1 To 30000
                Accumulator = Accumulator + Counter
            Next Counter
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G8_Integer = Accumulator

End Function

Private Function G8_Variant(ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                         VARIANT COUNTER, VARIANT SUM
'------------------------------------------------------------------------------
' PURPOSE
'   Group 8 (T2/2b), variant 3: sums 1 to 30000 n times with a Variant
'   counter and a Variant sum
'
' WHY THIS EXISTS
'   Measures Variant arithmetic against typed variables
'
' INPUTS
'   n
'     Outer passes of 30000
'
' RETURNS
'   n times the sum of 1 to 30000 as a Double, the same for every variant
'   of group 8
'
' BEHAVIOR
'   Starts the Variant sum at 0, then per outer pass adds every counter
'   value from 1 to 30000
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published. docs/RECOMMENDATIONS.md
'   calls this comparison unbalanced (the typed version converts Long to
'   Double on each pass)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OuterIndex              As Long         'Outer loop counter
    Dim Counter                 As Variant      'Inner loop counter, the type under test
    Dim Accumulator             As Variant      'Running sum, the type under test

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Start the Variant sum as a number
        Accumulator = 0

'------------------------------------------------------------------------------
' SUM THE COUNTER
'------------------------------------------------------------------------------
    'Add every counter value on every outer pass
        For OuterIndex = 1 To n
            For Counter = 1 To 30000
                Accumulator = Accumulator + Counter
            Next Counter
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G8_Variant = CDbl(Accumulator)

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
'                           MEDIAN OF THE TIMED RUNS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The median is less sensitive to one disturbed run than the mean
'
' INPUTS
'   s
'     Seconds per variant (first dimension) and run (second dimension)
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The middle value for an odd RUNS, the mean of the two middle values
'   for an even RUNS
'
' BEHAVIOR
'   Copies the runs of the variant and sorts them by insertion
'
' ERROR POLICY
'   None: errors propagate to BENCH_Run
'
' DEPENDENCIES
'   RUNS
'
' NOTES
'   Runs after the timed runs of a group, outside the timed interval
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.Median"

    Dim SortedRuns(1 To RUNS)   As Double                           'Timings of the variant, sorted
    Dim RunIndex                As Long                             'Run being copied or inserted
    Dim ScanIndex               As Long                             'Position scanned during the insertion
    Dim CurrentValue            As Double                           'Timing being inserted

'------------------------------------------------------------------------------
' SORT THE RUNS
'------------------------------------------------------------------------------
    'Copy the runs of the variant
        For RunIndex = 1 To RUNS
            SortedRuns(RunIndex) = s(v, RunIndex)
        Next RunIndex
    'Sort them by insertion
        For RunIndex = 2 To RUNS
            CurrentValue = SortedRuns(RunIndex)
            ScanIndex = RunIndex - 1
            Do While ScanIndex >= 1
                If SortedRuns(ScanIndex) <= CurrentValue Then Exit Do
                SortedRuns(ScanIndex + 1) = SortedRuns(ScanIndex)
                ScanIndex = ScanIndex - 1
            Loop
            SortedRuns(ScanIndex + 1) = CurrentValue
        Next RunIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the middle value, or the mean of the two middle values
        If RUNS Mod 2 = 1 Then
            Median = SortedRuns((RUNS + 1) \ 2)
        Else
            Median = (SortedRuns(RUNS \ 2) + SortedRuns(RUNS \ 2 + 1)) / 2
        End If

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                           FASTEST RUN OF A VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the smallest of the RUNS timings of one variant
'
' INPUTS
'   s
'     Seconds per variant and run
'
'   v
'     Variant whose runs are used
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
    Const PROC_NAME             As String = "M_BookBench.MinOf"

    Dim RunIndex                As Long                         'Current run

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
'                           SLOWEST RUN OF A VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest of the RUNS timings of one variant
'
' INPUTS
'   s
'     Seconds per variant and run
'
'   v
'     Variant whose runs are used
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
    Const PROC_NAME             As String = "M_BookBench.MaxOf"

    Dim RunIndex                As Long                         'Current run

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
'                                OFFICE BITNESS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "64-bit" or "32-bit" for the running Office
'
' RETURNS
'   "64-bit" when compiled with Win64, otherwise "32-bit"
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    #If Win64 Then
    'Report a 64-bit Office
        Bitness = "64-bit"
    #Else
    'Report a 32-bit Office
        Bitness = "32-bit"
    #End If

End Function

Private Function Pad(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                               PAD ON THE RIGHT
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
    'Pad with spaces and cut to the width
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                               PAD ON THE LEFT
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
'   s preceded by spaces, or cut from the left, to exactly w characters
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pad with spaces and keep the rightmost characters
        PadL = Right$(Space$(w) & s, w)

End Function

Private Sub Say(ByVal s As String)

'
'------------------------------------------------------------------------------
'                              ADD A REPORT LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints a line to the Immediate window and keeps it for the sheet
'
' INPUTS
'   s
'     Line of the report
'
' DEPENDENCIES
'   m_Lines, which BENCH_Run creates
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRINT AND KEEP
'------------------------------------------------------------------------------
    'Print the line
        Debug.Print s
    'Keep it for WriteSheet
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE REPORT TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every report line to column A of a new sheet named
'   BENCH_hhnnss
'
' WHY THIS EXISTS
'   Keeps the results in the workbook, where they can be saved as a
'   results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stops when there are no lines, copies the lines into a one-column
'   array, adds a sheet, writes the array in one block and sets a
'   fixed-width font and a column width of 120
'
' ERROR POLICY
'   Best-effort: errors are ignored (On Error Resume Next)
'
' DEPENDENCIES
'   m_Lines, ThisWorkbook
'
' NOTES
'   Each line is written with a leading apostrophe so Excel keeps it as
'   text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench.WriteSheet"

    Dim OutputSheet             As Worksheet                            'New sheet for the report
    Dim LineIndex               As Long                                 'Row of the current line
    Dim OutputLines()           As Variant                              'One column of report lines
    Dim LineText                As Variant                              'Current report line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Ignore every error: the report is also in the Immediate window
        On Error Resume Next
    'Stop when there is nothing to write
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub

'------------------------------------------------------------------------------
' COPY THE LINES
'------------------------------------------------------------------------------
    'Copy the lines into a one-column array, as text
        ReDim OutputLines(1 To m_Lines.Count, 1 To 1)
        For Each LineText In m_Lines
            LineIndex = LineIndex + 1
            OutputLines(LineIndex, 1) = "'" & LineText
        Next LineText

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add the sheet and write the lines in one block
        Set OutputSheet = ThisWorkbook.Worksheets.Add
        OutputSheet.Name = "BENCH_" & Format$(Now, "hhnnss")
        OutputSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
    'Use a fixed-width font and a wide column
        OutputSheet.Cells.Font.Name = "Consolas"
        OutputSheet.Columns(1).ColumnWidth = 120

End Sub

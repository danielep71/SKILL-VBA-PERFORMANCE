Attribute VB_Name = "M_BookBench5"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench5
'------------------------------------------------------------------------------
' PURPOSE
'   Micro-benchmarks for chapters 9, 10 and 11 (files, classes, binding) of
'   the "VB6 tricks" review, plus a FACTS section on class and file
'   behavior
'
' WHY THIS EXISTS
'   Produces measurement run F of docs/RECOMMENDATIONS.md: each group times
'   the variants of one technique from the book on the same data
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import, in this order: cBench5Item.cls, cBench5Node.cls,
'   M_BookBench5.bas. Then run BENCH5_RunAll (Alt+F8). It:
'     - checks that no other Excel or GitHub runner job is busy
'       (BENCH5_RunAllForce skips the busy check)
'     - prints a FACTS section
'     - times every group (1 warm-up + 5 measured runs, order alternated)
'     - writes everything to the Immediate window and a new sheet
'
' ERROR POLICY
'   The entry points do not raise: an error during the run is printed to
'   the log, the data file is deleted, the Excel settings are restored and
'   the log is still written to a sheet
'
' DEPENDENCIES
'   Classes cBench5Item and cBench5Node; Excel object model; kernel32
'   QueryPerformanceCounter and QueryPerformanceFrequency; WMI (winmgmts)
'   for the pre-flight; late-bound Scripting.FileSystemObject
'
' NOTES
'   The file group writes one temporary data file (about 6 MB) to the TEMP
'   folder and deletes it at the end. No reference is needed; the optional
'   early-binding test is in M_BookBench5_Early.bas.
'   The timed procedures (RunCase and the G* functions) are the published
'   benchmark code: they have no PROC_NAME constant, no error handler and
'   no added Case Else, so that the timed code stays exactly as measured.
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
' PUBLIC STATE
'------------------------------------------------------------------------------
    'Shared with cBench5Node, whose Class_Terminate adds 1 to it
    Public g_B5Terminated   As Long     'Class_Terminate events of cBench5Node

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const RUNS          As Long = 5         'Measured runs per variant (after 1 warm-up)
    Private Const GROUPS        As Long = 4         'Number of benchmark groups
    Private Const MAX_VARIANTS  As Long = 4         'Most variants in one group
    Private Const DATA_LINES    As Long = 200000    'Lines of the temporary data file

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Group definitions, filled by Setup through DefineGroup
    Private m_Name(1 To GROUPS)                     As String   'Title of each group
    Private m_N(1 To GROUPS)                        As Long     'Loop count (n) of each group
    Private m_Ops(1 To GROUPS)                      As Double   'Operations per run, for the ns/op column
    Private m_Count(1 To GROUPS)                    As Long     'Number of variants of each group
    Private m_Compare(1 To GROUPS)                  As Boolean  'True when all variants must return the same checksum
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String   'Label of each variant

    'Run state
    Private m_DataPath  As String       'Path of the temporary data file, empty before Setup
    Private m_Lines     As Collection   'Every printed line, written to a sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH5_RunAll()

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
'   Calls BENCH5_Run with Force = False
'
' ERROR POLICY
'   Does not raise; BENCH5_Run prints any error to the log
'
' DEPENDENCIES
'   BENCH5_Run; classes cBench5Item and cBench5Node
'
' NOTES
'   Typical call, from the Immediate window:
'
'       BENCH5_RunAll
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH5_Run False

End Sub

Public Sub BENCH5_RunAllForce()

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
'   Calls BENCH5_Run with Force = True
'
' ERROR POLICY
'   Does not raise; BENCH5_Run prints any error to the log
'
' DEPENDENCIES
'   BENCH5_Run; classes cBench5Item and cBench5Node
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
        BENCH5_Run True

End Sub

Private Sub BENCH5_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                              RUN THE BENCHMARK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight check, the FACTS section and every timed group,
'   and prints one results table per group
'
' WHY THIS EXISTS
'   Shared body of BENCH5_RunAll and BENCH5_RunAllForce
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
'   - prints the date, Excel version and build, bitness and operating
'     system
'   - stops after the pre-flight when the machine is busy and Force is
'     False
'   - turns screen updating, events and automatic calculation off
'   - writes the data file and defines the groups (Setup), then prints
'     the FACTS section
'   - per group: one untimed warm-up call per variant, then RUNS timed
'     calls per variant, forward on odd runs and backward on even runs,
'     each timed with QueryPerformanceCounter
'   - prints per variant the median ms, ns per operation, ratio to the
'     fastest median, spread % and the result check
'   - deletes the data file, restores the Excel settings and writes the
'     log to a new sheet
'
' ERROR POLICY
'   Any error is printed as "ERROR <number>: <description>" and execution
'   resumes at Finish, so the data file is deleted, the Excel settings are
'   restored and the log is written in every case
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, CleanupFile, Median, MinOf, MaxOf,
'   Pad, PadL, Say, Bitness, WriteSheet; QueryPerformanceCounter and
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
    Const PROC_NAME As String = "M_BookBench5.BENCH5_Run"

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
    'Print any error, then clean up
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE ENVIRONMENT
'------------------------------------------------------------------------------
    'Start a new log
        Set m_Lines = New Collection
    'Print the date and the Excel version
        Say "M_BookBench5  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE EXCEL AND DATA
'------------------------------------------------------------------------------
    'Turn off screen updating, events and automatic calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Write the data file, print the facts and read the counter frequency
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
    'Delete the data file
        CleanupFile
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

Private Sub IncrementL(ByRef v As Long)

'
'------------------------------------------------------------------------------
'                              ADD ONE TO A LONG
'------------------------------------------------------------------------------
' PURPOSE
'   Adds 1 to v
'
' INPUTS
'   v
'     The Long to increment, passed ByRef
'
' RETURNS
'   Nothing
'
' NOTES
'   Facts passes a Public field of a class to it, to show that the callee
'   then changes a copy (C10-8)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INCREMENT
'------------------------------------------------------------------------------
    'Add one through the ByRef parameter
        v = v + 1

End Sub

Private Sub Facts()

'
'------------------------------------------------------------------------------
'                           PRINT THE FACTS SECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Prints how classes, default members and files behave in the cases the
'   book discusses
'
' WHY THIS EXISTS
'   Some items of chapters 9-11 are about correctness, not speed; these
'   facts show what VBA actually does
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints, under a FACTS title:
'     - C10-8: a Public class field passed ByRef to IncrementL
'     - C10-1: an As New variable set to Nothing, tested with Is Nothing
'     - C10-10: how many Class_Terminate events run for a circular pair
'       set to Nothing, and for the same pair with the link broken first
'     - C10-6: the type of a Range read without Set, and with Set
'     - C9: the length of two UTF-8 bytes of one accented letter read with
'       Get into a String
'
' ERROR POLICY
'   An error deleting a previous UTF-8 test file is ignored; any other
'   error propagates to BENCH5_Run
'
' DEPENDENCIES
'   IncrementL, Say; classes cBench5Item and cBench5Node; g_B5Terminated;
'   ThisWorkbook.Worksheets(1); the TEMP folder
'
' NOTES
'   Writes and deletes the file M_BookBench5_utf8.txt in the TEMP folder
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench5.Facts"

    Dim PlainItem   As cBench5Item      'Item created with Set ... = New
    Dim AutoItem    As New cBench5Item  'Auto-instancing item (As New)
    Dim FirstNode   As cBench5Node      'First node of the circular pair
    Dim SecondNode  As cBench5Node      'Second node of the circular pair
    Dim CellValue   As Variant          'Range assigned without Set
    Dim FileNumber  As Long             'File number of the UTF-8 test file
    Dim ReadText    As String           'Text read back from the file
    Dim FilePath    As String           'Path of the UTF-8 test file
    Dim CountBefore As Long             'g_B5Terminated before a test

'------------------------------------------------------------------------------
' PRINT THE TITLE
'------------------------------------------------------------------------------
    'Section title
        Say ""
        Say "FACTS"

'------------------------------------------------------------------------------
' PUBLIC FIELD PASSED BYREF
'------------------------------------------------------------------------------
    'C10-8: a Public class variable passed ByRef
        Set PlainItem = New cBench5Item
        IncrementL PlainItem.Number
        Say "  IncrementL obj.Number (Public field, ByRef): Number = " & PlainItem.Number & _
            "  (0 means the callee changed a copy)"

'------------------------------------------------------------------------------
' AS NEW AND IS NOTHING
'------------------------------------------------------------------------------
    'C10-1: As New cannot be tested with Is Nothing
        Set AutoItem = Nothing
        Say "  Dim x As New C: Set x = Nothing: x Is Nothing = " & (AutoItem Is Nothing)

'------------------------------------------------------------------------------
' CIRCULAR REFERENCES
'------------------------------------------------------------------------------
    'C10-10: circular references keep both objects alive
        CountBefore = g_B5Terminated
        Set FirstNode = New cBench5Node
        Set SecondNode = New cBench5Node
        Set FirstNode.Other = SecondNode
        Set SecondNode.Other = FirstNode
        Set FirstNode = Nothing
        Set SecondNode = Nothing
        Say "  Circular pair set to Nothing: Class_Terminate ran " & (g_B5Terminated - CountBefore) & _
            " times (of 2)"
    'The same pair with the link broken first
        CountBefore = g_B5Terminated
        Set FirstNode = New cBench5Node
        Set SecondNode = New cBench5Node
        Set FirstNode.Other = SecondNode
        Set SecondNode.Other = FirstNode
        Set FirstNode.Other = Nothing
        Set FirstNode = Nothing
        Set SecondNode = Nothing
        Say "  Same pair, link broken first: Class_Terminate ran " & (g_B5Terminated - CountBefore) & _
            " times (of 2)"

'------------------------------------------------------------------------------
' DEFAULT MEMBER WITHOUT SET
'------------------------------------------------------------------------------
    'C10-6: default member instead of Set
        CellValue = ThisWorkbook.Worksheets(1).Range("A1")
        Say "  v = Range(""A1"") without Set: TypeName(v) = " & TypeName(CellValue) & _
            ";  with Set: " & TypeName(ThisWorkbook.Worksheets(1).Range("A1"))

'------------------------------------------------------------------------------
' UTF-8 FILE READ AS ANSI
'------------------------------------------------------------------------------
    'C9: remove any previous test file
        FilePath = Environ$("TEMP") & "\M_BookBench5_utf8.txt"
        On Error Resume Next
        Kill FilePath
        On Error GoTo 0
    'Write the two UTF-8 bytes of one accented letter
        FileNumber = FreeFile
        Open FilePath For Binary Access Write As #FileNumber
        Put #FileNumber, , CByte(&HC3)
        Put #FileNumber, , CByte(&HA0)
        Close #FileNumber
    'Read the file back into a String with Get, then delete it
        FileNumber = FreeFile
        Open FilePath For Binary Access Read As #FileNumber
        ReadText = Space$(LOF(FileNumber))
        Get #FileNumber, , ReadText
        Close #FileNumber
        Kill FilePath
    'A UTF-8 file read as ANSI gives two characters
        Say "  UTF-8 bytes of one accented letter read with Get: Len = " & Len(ReadText) & _
            " (1 expected); use ADODB.Stream with Charset utf-8 for UTF-8 files"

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
'   idle; other errors propagate to BENCH5_Run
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
    Const PROC_NAME As String = "M_BookBench5.Preflight"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH5_RunAllForce."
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
    Const PROC_NAME As String = "M_BookBench5.CpuLoad"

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
'                  WRITE THE DATA FILE AND DEFINE THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the temporary data file of the file group and defines the 4
'   groups
'
' WHY THIS EXISTS
'   Every variant of the file group must read the same file, written once
'   before any timing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - sets m_DataPath to M_BookBench5_data.csv in the TEMP folder
'   - builds DATA_LINES CSV-like lines joined with vbCrLf, with no
'     trailing line break, deletes any previous file and writes the text
'     in binary mode
'   - defines groups 1 to 4
'
' ERROR POLICY
'   CleanupFile ignores a missing file; other errors propagate to
'   BENCH5_Run, which deletes the file in its exit path
'
' DEPENDENCIES
'   CleanupFile, DefineGroup; the TEMP folder
'
' NOTES
'   The group IDs (C9, C10-1, ...) are the item numbers of chapters 9-11
'   of the book review
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench5.Setup"

    Dim LineIndex   As Long     'Line number
    Dim LineParts() As String   'Lines of the data file
    Dim FileNumber  As Long     'File number of the data file
    Dim FileText    As String   'Whole text of the data file

'------------------------------------------------------------------------------
' WRITE THE DATA FILE
'------------------------------------------------------------------------------
    'C9 data file: 200,000 CSV-like lines, no trailing line break
        m_DataPath = Environ$("TEMP") & "\M_BookBench5_data.csv"
        ReDim LineParts(1 To DATA_LINES)
        For LineIndex = 1 To DATA_LINES
            LineParts(LineIndex) = "row" & CStr(LineIndex) & ";" & CStr(LineIndex * 37) & _
                ";ABCDEFGHIJKLMNOP"
        Next LineIndex
        FileText = Join(LineParts, vbCrLf)
    'Replace any previous file
        CleanupFile
        FileNumber = FreeFile
        Open m_DataPath For Binary Access Write As #FileNumber
        Put #FileNumber, , FileText
        Close #FileNumber

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1 to 4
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

'
'------------------------------------------------------------------------------
'                             DELETE THE DATA FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the temporary data file when its path is set
'
' ERROR POLICY
'   Best-effort: a missing or locked file is ignored
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DELETE THE FILE
'------------------------------------------------------------------------------
    'Ignore a file that is missing or cannot be deleted
        On Error Resume Next
        If Len(m_DataPath) > 0 Then Kill m_DataPath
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
'   Calls the function of group g for variant v
'
' INPUTS
'   g
'     Group number, 1 to 4
'
'   v
'     Variant number, passed to the group's function as Mode
'
' RETURNS
'   The checksum returned by the group's function; 0 for an unknown group
'
' NOTES
'   Runs inside the timed window: no Case Else is added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DISPATCH
'------------------------------------------------------------------------------
    'Call the group's function with its loop count
        Select Case g
            Case 1
                RunCase = G1_AsNew(m_N(g), v)
            Case 2
                RunCase = G2_Call(m_N(g), v)
            Case 3
                RunCase = G3_Read(m_N(g), v)
            Case 4
                RunCase = G4_File(v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                                  G1 AS NEW
'
'------------------------------------------------------------------------------
'

Private Function G1_AsNew(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          TIME CALLS THROUGH AS NEW
'------------------------------------------------------------------------------
' PURPOSE
'   Group C10-1: calls AddPublic n times on an object declared As New or
'   created with Set ... = New
'
' WHY THIS EXISTS
'   Measures whether a method call through a variable declared As New
'   costs more than through a variable set with New
'
' INPUTS
'   n
'     Number of calls
'
'   Mode
'     1 = Dim o As C: Set o = New C, any other value = Dim o As New C
'
' RETURNS
'   The accumulated total of the object (1.5 * n), the same for both
'   modes
'
' BEHAVIOR
'   Calls AddPublic 1.5 n times and returns Acc; the As New object is set
'   to Nothing at the end
'
' ERROR POLICY
'   None: errors propagate to BENCH5_Run
'
' DEPENDENCIES
'   Class cBench5Item (AddPublic, Acc)
'
' NOTES
'   An As New object is created on first use, so mode 1 never creates
'   AsNewItem. Timed code: no PROC_NAME is added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long             'Call number
    Dim SetNewItem  As cBench5Item      'Object created with Set ... = New (Mode 1)
    Dim AsNewItem   As New cBench5Item  'Auto-instancing object (other modes)

'------------------------------------------------------------------------------
' TIMED CALLS
'------------------------------------------------------------------------------
    'Call the method n times through the variable chosen by Mode
        If Mode = 1 Then
            Set SetNewItem = New cBench5Item
            For LoopIndex = 1 To n
                SetNewItem.AddPublic 1.5
            Next LoopIndex
            G1_AsNew = SetNewItem.Acc
        Else
            For LoopIndex = 1 To n
                AsNewItem.AddPublic 1.5
            Next LoopIndex
            G1_AsNew = AsNewItem.Acc
            Set AsNewItem = Nothing
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                                   G2 CALLS
'
'------------------------------------------------------------------------------
'

Private Function G2_Call(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                         TIME CALLING A CLASS METHOD
'------------------------------------------------------------------------------
' PURPOSE
'   Groups C10-3 and C11: adds 1.5 n times through a Public method, a
'   Friend method, a late-bound call, or inline code
'
' WHY THIS EXISTS
'   Measures what a Friend method saves over a Public one and what late
'   binding (As Object) costs, against no call at all
'
' INPUTS
'   n
'     Number of calls
'
'   Mode
'     1 = Public Sub, early bound (As C)
'     2 = Friend Sub, early bound
'     3 = Public Sub, late bound (As Object)
'     4 = code inline (no call)
'
' RETURNS
'   1.5 * n, the same for every mode
'
' BEHAVIOR
'   Creates one cBench5Item, then adds 1.5 n times in the chosen way and
'   returns the total
'
' ERROR POLICY
'   None: errors propagate to BENCH5_Run
'
' DEPENDENCIES
'   Class cBench5Item (AddPublic, AddFriend, Acc)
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
    Dim LoopIndex   As Long         'Call number
    Dim EarlyItem   As cBench5Item  'Object declared with its class
    Dim LateItem    As Object       'Same object declared As Object (Mode 3)
    Dim Accumulated As Double       'Inline total (Mode 4)

'------------------------------------------------------------------------------
' TIMED CALLS
'------------------------------------------------------------------------------
    'Create the object
        Set EarlyItem = New cBench5Item
    'Add 1.5 n times in the way chosen by Mode
        Select Case Mode
            Case 1
                For LoopIndex = 1 To n
                    EarlyItem.AddPublic 1.5
                Next LoopIndex
                G2_Call = EarlyItem.Acc
            Case 2
                For LoopIndex = 1 To n
                    EarlyItem.AddFriend 1.5
                Next LoopIndex
                G2_Call = EarlyItem.Acc
            Case 3
                Set LateItem = EarlyItem
                For LoopIndex = 1 To n
                    LateItem.AddPublic 1.5
                Next LoopIndex
                G2_Call = LateItem.Acc
            Case 4
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + 1.5
                Next LoopIndex
                G2_Call = Accumulated
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                              G3 READING VALUES
'
'------------------------------------------------------------------------------
'

Private Function G3_Read(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          TIME READING A CLASS VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Group C10: reads the value 3 from an object n times and adds it up
'
' WHY THIS EXISTS
'   Compares a Public field, a Property Get early and late bound, and a
'   local copy read before the loop
'
' INPUTS
'   n
'     Number of reads
'
'   Mode
'     1 = Public field
'     2 = Property Get, early bound
'     3 = Property Get, late bound
'     4 = copied to a local before the loop
'
' RETURNS
'   3 * n, the same for every mode
'
' BEHAVIOR
'   Creates one cBench5Item with Number = 3 and Value = 3, then reads the
'   value n times in the chosen way and returns the total
'
' ERROR POLICY
'   None: errors propagate to BENCH5_Run
'
' DEPENDENCIES
'   Class cBench5Item (Number, Value)
'
' NOTES
'   The checker reports the .Value reads as PERF002, since it cannot see
'   that the object is a user class, not a Range. Timed code: no PROC_NAME
'   and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LoopIndex   As Long         'Read number
    Dim EarlyItem   As cBench5Item  'Object declared with its class
    Dim LateItem    As Object       'Same object declared As Object (Mode 3)
    Dim Accumulated As Double       'Total of the values read (checksum)
    Dim LocalCopy   As Double       'Value copied before the loop (Mode 4)

'------------------------------------------------------------------------------
' TIMED READS
'------------------------------------------------------------------------------
    'Create the object and set both values to 3
        Set EarlyItem = New cBench5Item
        EarlyItem.Number = 3
        EarlyItem.Value = 3
    'Read the value n times in the way chosen by Mode
        Select Case Mode
            Case 1
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + EarlyItem.Number
                Next LoopIndex
            Case 2
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + EarlyItem.Value
                Next LoopIndex
            Case 3
                Set LateItem = EarlyItem
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + LateItem.Value
                Next LoopIndex
            Case 4
                LocalCopy = EarlyItem.Value
                For LoopIndex = 1 To n
                    Accumulated = Accumulated + LocalCopy
                Next LoopIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G3_Read = Accumulated

End Function

'
'------------------------------------------------------------------------------
'
'                            G4 READING A TEXT FILE
'
'------------------------------------------------------------------------------
'

Private Function G4_File(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                     TIME READING A TEXT FILE INTO LINES
'------------------------------------------------------------------------------
' PURPOSE
'   Group C9: reads the temporary data file into an array of lines
'
' WHY THIS EXISTS
'   Compares Line Input, Input$ plus Split, a binary Get plus Split (both
'   from the book), and FileSystemObject.ReadAll plus Split
'
' INPUTS
'   Mode
'     1 = Line Input loop
'     2 = Input$(LOF) + Split (book)
'     3 = Binary Get + Split (book)
'     4 = FileSystemObject.ReadAll + Split
'
' RETURNS
'   The number of lines * 1,000,000 plus the total length of the lines,
'   the same for every mode
'
' BEHAVIOR
'   Reads m_DataPath into an array of lines with the chosen method, then
'   adds up the line lengths
'
' ERROR POLICY
'   None: errors propagate to BENCH5_Run, which deletes the file
'
' DEPENDENCIES
'   m_DataPath (written by Setup); late-bound Scripting.FileSystemObject
'   for mode 4
'
' NOTES
'   Mode 1 sizes the array for DATA_LINES lines. Timed code: no PROC_NAME
'   and no Case Else are added
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FileNumber  As Long     'File number of the data file
    Dim FileText    As String   'Whole text of the file (Modes 2 to 4)
    Dim LineText    As String   'One line read (Mode 1)
    Dim FileLines() As String   'Lines of the file
    Dim LoopIndex   As Long     'Line index
    Dim LineCount   As Long     'Number of lines read
    Dim Accumulated As Double   'Total length of the lines
    Dim FsoInstance As Object   'Scripting.FileSystemObject (Mode 4)
    Dim ReadStream  As Object   'TextStream of the file (Mode 4)

'------------------------------------------------------------------------------
' TIMED READ
'------------------------------------------------------------------------------
    'Reserve a file number
        FileNumber = FreeFile
    'Read the file into lines with the method chosen by Mode
        Select Case Mode
            Case 1
                ReDim FileLines(0 To DATA_LINES - 1)
                Open m_DataPath For Input As #FileNumber
                Do Until EOF(FileNumber)
                    Line Input #FileNumber, LineText
                    FileLines(LineCount) = LineText
                    LineCount = LineCount + 1
                Loop
                Close #FileNumber
            Case 2
                Open m_DataPath For Input As #FileNumber
                FileText = Input$(LOF(FileNumber), FileNumber)
                Close #FileNumber
                FileLines = Split(FileText, vbCrLf)
                LineCount = UBound(FileLines) + 1
            Case 3
                Open m_DataPath For Binary Access Read As #FileNumber
                FileText = Space$(LOF(FileNumber))
                Get #FileNumber, , FileText
                Close #FileNumber
                FileLines = Split(FileText, vbCrLf)
                LineCount = UBound(FileLines) + 1
            Case 4
                Set FsoInstance = CreateObject("Scripting.FileSystemObject")
                Set ReadStream = FsoInstance.OpenTextFile(m_DataPath, 1)
                FileText = ReadStream.ReadAll
                ReadStream.Close
                FileLines = Split(FileText, vbCrLf)
                LineCount = UBound(FileLines) + 1
        End Select
    'Add up the line lengths
        For LoopIndex = 0 To LineCount - 1
            Accumulated = Accumulated + Len(FileLines(LoopIndex))
        Next LoopIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the checksum
        G4_File = LineCount * 1000000# + Accumulated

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
'   None: errors propagate to BENCH5_Run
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
    Const PROC_NAME As String = "M_BookBench5.Median"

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
'   m_Lines must have been created by BENCH5_Run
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
'   BENCH5_hhnnss, writes the lines as text (with a leading apostrophe) in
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
    Const PROC_NAME As String = "M_BookBench5.WriteSheet"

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
        OutSheet.Name = "BENCH5_" & Format$(Now, "hhnnss")
        OutSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputValues
    'Use a fixed-width font and a wide column
        OutSheet.Cells.Font.Name = "Consolas"
        OutSheet.Columns(1).ColumnWidth = 140

End Sub

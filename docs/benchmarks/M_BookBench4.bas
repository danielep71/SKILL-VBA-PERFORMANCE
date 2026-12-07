Attribute VB_Name = "M_BookBench4"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench4
'------------------------------------------------------------------------------
' PURPOSE
'   Micro-benchmarks for chapter 4 (arrays and collections) of the "VB6
'   tricks" review
'
' WHY THIS EXISTS
'   Checks the book's advice on arrays, Collections, sorting and searching
'   against timings measured in Excel. The published results are run E in
'   docs/RECOMMENDATIONS.md
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import into an empty macro-enabled workbook, then run BENCH4_RunAll
'   (Alt+F8). It:
'     - checks that no other Excel or GitHub runner job is busy
'     - prints a FACTS section
'     - times every group (1 warm-up + 5 measured runs, order alternated)
'     - writes everything to the Immediate window and a new sheet
'   BENCH4_RunAllForce skips the busy check. Expect 2-4 minutes
'
' ERROR POLICY
'   BENCH4_Run writes any error to the report, restores the Excel settings
'   and still writes the sheet. The pre-flight helpers return -1 when WMI
'   cannot be queried
'
' DEPENDENCIES
'   Excel object model; kernel32 (QueryPerformanceCounter,
'   QueryPerformanceFrequency, RtlZeroMemory); Scripting.Dictionary and
'   WorksheetFunction.Sort, both late bound; WMI for the pre-flight check
'
' NOTES
'   Every group checks that all its variants return the same checksum.
'   Scripting.Dictionary is late bound. WorksheetFunction.Sort is used only
'   when this Excel has it
'   The statements inside each variant are the code whose timings are
'   published: change their layout only
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
    #If VBA7 Then
        'High-resolution counter, read before and after each timed call
        Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        'Counter ticks per second
        Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        'Fills a block of memory with zeros (group 13)
        Private Declare PtrSafe Sub RtlZeroMemory Lib "kernel32" ( _
            ByRef Destination As Any, _
            ByVal Length As LongPtr)
    #Else
        'High-resolution counter, read before and after each timed call
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        'Counter ticks per second
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        'Fills a block of memory with zeros (group 13)
        Private Declare Sub RtlZeroMemory Lib "kernel32" ( _
            ByRef Destination As Any, _
            ByVal Length As Long)
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const RUNS          As Long = 5         'Measured runs per variant, after one warm-up
    Private Const GROUPS        As Long = 13        'Benchmark groups
    Private Const MAX_VARIANTS  As Long = 4         'Most variants in one group
    Private Const HASH_M        As Long = 262147    'Hash table size: prime, > 2 x keys

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Group table, filled by DefineGroup
    Private m_Name(1 To GROUPS)                     As String   'Group title
    Private m_N(1 To GROUPS)                        As Long     'Size parameter passed to the group
    Private m_Ops(1 To GROUPS)                      As Double   'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                    As Long     'Variants in the group
    Private m_Compare(1 To GROUPS)                  As Boolean  'True when all variants must agree
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String   'Variant labels

    'Test data, built once by Setup
    Private m_HasSort           As Boolean      'True when WorksheetFunction.Sort exists
    Private m_Avg               As Double       'Mean set by ArrEarly and ArrLate (G8)
    Private m_DupData()         As Long         'G1: 5,000 values, one duplicate
    Private m_Dbl()             As Double       'G2: 1,000,000 typed values
    Private m_Var()             As Variant      'G2: the same values as Variants
    Private m_Col20K            As Collection   'G4: Collection of 20,000 Longs
    Private m_Strs()            As String       'G5: 10,000 strings
    Private m_Probe()           As String       'G5: 200 probes, half present
    Private m_Grid              As Variant      'G6: 20,000 x 20 Variant block
    Private m_Rand()            As Double       'G9: 50,000 random Doubles
    Private m_Dates()           As Long         'G10: 100,000 date serials
    Private m_Sorted()          As Long         'G11: 100,000 sorted Longs
    Private m_Keys()            As String       'G12: 100,000 sorted keys
    Private m_LookProbe()       As String       'G12: 100,000 probes, about half present
    Private m_Dict              As Object       'G12: Scripting.Dictionary of the keys
    Private m_KeyCol            As Collection   'G12: Collection keyed by the keys
    Private m_Hash()            As Long         'G12: open-addressing hash table of key positions
    Private m_Zero()            As Double       'G13: 2,000,000 Doubles
    Private m_Lines             As Collection   'Report lines, written to the sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH4_RunAll()

'
'------------------------------------------------------------------------------
'                         RUN THE CHAPTER 4 BENCHMARKS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every chapter 4 benchmark group after the pre-flight busy check
'
' WHY THIS EXISTS
'   Entry point for Alt+F8, which lists only macros without arguments
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH4_Run with Force = False: the run stops when another Excel,
'   a GitHub runner job or a busy CPU is found
'
' ERROR POLICY
'   None here; BENCH4_Run reports its own errors
'
' DEPENDENCIES
'   BENCH4_Run
'
' NOTES
'   Expect 2-4 minutes. The report goes to the Immediate window and to a
'   new sheet
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH4_Run False

End Sub

Public Sub BENCH4_RunAllForce()

'
'------------------------------------------------------------------------------
'             RUN THE CHAPTER 4 BENCHMARKS WITHOUT THE BUSY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every chapter 4 benchmark group even when the machine is busy
'
' WHY THIS EXISTS
'   Lets a run go ahead when the pre-flight check refuses it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH4_Run with Force = True; a busy machine is reported, and the
'   report warns that the results may be noisy
'
' ERROR POLICY
'   None here; BENCH4_Run reports its own errors
'
' DEPENDENCIES
'   BENCH4_Run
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
        BENCH4_Run True

End Sub

Private Sub BENCH4_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                         TIME EVERY GROUP AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Times every variant of every group and writes the report
'
' WHY THIS EXISTS
'   One harness shared by both entry points, so every group is timed the
'   same way
'
' INPUTS
'   Force
'     True runs even when the pre-flight check finds the machine busy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - saves ScreenUpdating, EnableEvents and Calculation
'   - prints the run header and runs the pre-flight check; stops there
'     when the machine is busy and Force is False
'   - turns screen updating, events and automatic calculation off
'   - builds the data (Setup) and prints the facts (Facts)
'   - per group: one warm-up call of every variant, then RUNS measured
'     calls each, the variant order reversed on every other run; each
'     call is timed with QueryPerformanceCounter
'   - prints per variant the median, ns/op, the ratio to the fastest
'     median, the spread and the checksum verdict
'   - every run, warm-up included, is checked; the first difference is
'     kept (see NOTES)
'   - restores the settings and writes the report to a new sheet
'
' ERROR POLICY
'   Any error is written to the report; the settings are then restored
'   and the sheet is still written. Nothing is raised to the caller
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, Median, MinOf, MaxOf, Pad, PadL,
'   Say, Bitness, WriteSheet; QueryPerformanceCounter,
'   QueryPerformanceFrequency
'
' NOTES
'   Every run, warm-up included, is compared with the warm-up of variant 1
'   (groups marked "compare") or with the variant's own warm-up (the other
'   groups, printed as UNSTABLE); the first difference is kept. The
'   published run used the earlier check of the last run only: see
'   "Result checks" in docs/RECOMMENDATIONS.md
'
'   The timed region is only the RunCase call between the two counter
'   reads. Checksums keeps the warm-up result of each variant
'   spread % = (slowest - fastest run) / median; above 20 the group is
'   noisy and should be rerun
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.BENCH4_Run"

    Dim SavedScreenUpdating     As Boolean      'ScreenUpdating on entry
    Dim SavedEnableEvents       As Boolean      'EnableEvents on entry
    Dim SavedCalculation        As Long         'Calculation mode on entry
    Dim GroupNo                 As Long         'Group being timed
    Dim VariantNo               As Long         'Variant being timed or reported
    Dim RunNo                   As Long         'Measured run
    Dim OrderNo                 As Long         'Position in the run order
    Dim TickRate                As Currency     'Counter ticks per second
    Dim StartTick               As Currency     'Counter before the timed call
    Dim EndTick                 As Currency     'Counter after the timed call
    Dim RunSecs()               As Double       'Seconds per variant and run
    Dim Checksums()             As Double       'Warm-up checksum per variant
    Dim RunCheck                As Double       'Checksum of the current timed run
    Dim ExpectedCheck           As Double       'Checksum the current run must match
    Dim IsDifferent()           As Boolean      'True once a variant differed
    Dim FirstBadValue()         As Double       'First differing checksum per variant
    Dim MedianSecs()            As Double       'Median seconds per variant
    Dim FastestSecs             As Double       'Smallest median of the group
    Dim SpreadPct               As Double       'Run-to-run spread of a variant, percent
    Dim ReportLine              As String       'One report line
    Dim Verdict                 As String       'Checksum verdict of a variant

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Remember the Excel settings to restore at the end
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Report any error and still restore the settings
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE RUN HEADER
'------------------------------------------------------------------------------
    'Start a new report
        Set m_Lines = New Collection
    'Name the module, the Excel build, the bitness and the system
        Say "M_BookBench4  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE EXCEL AND THE DATA
'------------------------------------------------------------------------------
    'Keep screen, events and recalculation out of the timings
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the data and the group table, then print the facts
        Setup
        Facts
    'Read the counter frequency once
        QueryPerformanceFrequency TickRate

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group, then print one line per variant
        For GroupNo = 1 To GROUPS
            ReDim RunSecs(1 To m_Count(GroupNo), 1 To RUNS)
            ReDim Checksums(1 To m_Count(GroupNo))
            ReDim IsDifferent(1 To m_Count(GroupNo))
            ReDim FirstBadValue(1 To m_Count(GroupNo))
            ReDim MedianSecs(1 To m_Count(GroupNo))
            'Warm-up call of every variant
            For VariantNo = 1 To m_Count(GroupNo)
                Checksums(VariantNo) = RunCase(GroupNo, VariantNo)
            Next VariantNo
            'The warm-up of each variant is compared with that of variant 1
            If m_Compare(GroupNo) Then
                For VariantNo = 2 To m_Count(GroupNo)
                    If Checksums(VariantNo) <> Checksums(1) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = Checksums(VariantNo)
                    End If
                Next VariantNo
            End If
            'Measured calls, the variant order reversed on every other run
            For RunNo = 1 To RUNS
                For OrderNo = 1 To m_Count(GroupNo)
                    If RunNo Mod 2 = 1 Then VariantNo = OrderNo Else _
                        VariantNo = m_Count(GroupNo) + 1 - OrderNo
                    QueryPerformanceCounter StartTick
                    RunCheck = RunCase(GroupNo, VariantNo)
                    QueryPerformanceCounter EndTick
                    RunSecs(VariantNo, RunNo) = (EndTick - StartTick) / TickRate
                    'Every timed run is checked; the first difference is kept
                    If m_Compare(GroupNo) Then ExpectedCheck = Checksums(1) Else ExpectedCheck = Checksums(VariantNo)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantNo) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = RunCheck
                    End If
                Next OrderNo
            Next RunNo

            'Median of each variant and the fastest median
            FastestSecs = 0
            For VariantNo = 1 To m_Count(GroupNo)
                MedianSecs(VariantNo) = Median(RunSecs, VariantNo)
                If FastestSecs = 0 Or MedianSecs(VariantNo) < FastestSecs Then _
                    FastestSecs = MedianSecs(VariantNo)
            Next VariantNo

            'Group title, column heads, then one line per variant
            Say ""
            Say "G" & GroupNo & "  " & m_Name(GroupNo) & "  (n=" & _
                Format$(m_N(GroupNo), "#,##0") & ")"
            Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            For VariantNo = 1 To m_Count(GroupNo)
                SpreadPct = (MaxOf(RunSecs, VariantNo) - MinOf(RunSecs, VariantNo)) / _
                    MedianSecs(VariantNo) * 100
                If m_Compare(GroupNo) Then
                    If IsDifferent(VariantNo) Then Verdict = "DIFFERENT " & FirstBadValue(VariantNo) & " vs " & Checksums(1) Else _
                        Verdict = "same"
                ElseIf IsDifferent(VariantNo) Then
                    Verdict = "UNSTABLE " & FirstBadValue(VariantNo) & " vs " & Checksums(VariantNo)
                Else
                    Verdict = "checksum " & Checksums(VariantNo)
                End If
                ReportLine = "    " & Pad(m_Label(GroupNo, VariantNo), 44) & _
                    PadL(Format$(MedianSecs(VariantNo) * 1000, "0.000"), 11) & _
                    PadL(Format$(MedianSecs(VariantNo) / m_Ops(GroupNo) * 1000000000#, "0.0"), 13) & _
                    PadL(Format$(MedianSecs(VariantNo) / FastestSecs, "0.00"), 11) & _
                    PadL(Format$(SpreadPct, "0"), 10) & "  " & Verdict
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
    'Restore the Excel settings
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
    'Write the error to the report
        Say "ERROR " & Err.Number & ": " & Err.Description
    'Restore the settings and write the sheet
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                                    FACTS
'
'------------------------------------------------------------------------------
'

Private Sub Facts()

'
'------------------------------------------------------------------------------
'                          PRINT THE BEHAVIOUR FACTS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints facts about this Excel that the groups depend on
'
' BEHAVIOR
'   Prints whether WorksheetFunction.Sort exists, the TypeName of a
'   Double() held in a Variant and of a two-cell Range.Value, and the
'   pointer size
'
' DEPENDENCIES
'   Say; the first worksheet of this workbook
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SampleArray()           As Double   'Typed array to hold in a Variant
    Dim HeldArray               As Variant  'Variant holding SampleArray

'------------------------------------------------------------------------------
' PRINT THE FACTS
'------------------------------------------------------------------------------
    'Open the FACTS section
        Say ""
        Say "FACTS"
    'Report whether WorksheetFunction.Sort exists
        Say "  WorksheetFunction.Sort available: " & m_HasSort
    'Compare the type of a typed array in a Variant with Range.Value
        ReDim SampleArray(1 To 3)
        HeldArray = SampleArray
        Say "  TypeName of a Double() held in a Variant: " & TypeName(HeldArray) & _
            ";  TypeName(Range.Value of 2 cells): " & _
            TypeName(ThisWorkbook.Worksheets(1).Range("A1:A2").Value)
    'Report the pointer size
    #If Win64 Then
        Say "  Pointer size: 8 bytes (64-bit). CopyMemory code that copies 4-byte pointers is unsafe here."
    #Else
        Say "  Pointer size: 4 bytes (32-bit)."
    #End If

End Sub

'
'------------------------------------------------------------------------------
'
'                              PRE-FLIGHT CHECKS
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
'   Another busy process makes the timings noisy
'
' INPUTS
'   Force
'     True lets the run go ahead on a busy machine, with a warning
'
' RETURNS
'   True when the machine is idle or Force is True; otherwise False
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load
'   for about six seconds and prints the figures. The machine is busy
'   when more than one Excel runs, any runner job runs, or the CPU
'   average is above 10% or its peak above 30%
'
' ERROR POLICY
'   Nothing is raised. A failed WMI query gives -1, which counts as idle
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
'
' NOTES
'   BENCH4_RunAllForce passes Force = True
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.Preflight"

    Dim ExcelCount              As Long     'Running EXCEL.EXE processes
    Dim RunnerCount             As Long     'Running Runner.Worker.exe processes
    Dim CpuAverage              As Double   'Average CPU load, percent
    Dim CpuPeak                 As Double   'Highest CPU load sampled, percent
    Dim BusyReasons             As String   'Why the machine counts as busy

'------------------------------------------------------------------------------
' MEASURE THE LOAD
'------------------------------------------------------------------------------
    'Count other Excel instances and runner jobs
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
    'Sample the CPU load
        CpuLoad CpuAverage, CpuPeak

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'Print what was found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuPeak, "0") & "%"
    'Collect every reason to call the machine busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuPeak > 30 Then BusyReasons = BusyReasons & " CPU is busy;"
    'Run when idle or forced, otherwise refuse
        If Len(BusyReasons) = 0 Then
            Preflight = True
        ElseIf Force Then
            Say "Busy:" & BusyReasons & " running anyway (forced). Results may be noisy."
            Preflight = True
        Else
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH4_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the running processes with a given executable name
'
' INPUTS
'   ExeName
'     Executable file name, for example EXCEL.EXE
'
' RETURNS
'   The number of processes, or -1 when WMI cannot be queried
'
' DEPENDENCIES
'   WMI (winmgmts), Win32_Process
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WmiService              As Object   'WMI service of this machine
    Dim ProcessList             As Object   'Processes with the given name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 when WMI cannot be queried
        On Error GoTo Fail

'------------------------------------------------------------------------------
' COUNT THE PROCESSES
'------------------------------------------------------------------------------
    'Query WMI for the processes with this name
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
'   Measures the average and the peak total CPU load over a few seconds
'
' WHY THIS EXISTS
'   The pre-flight check refuses to run on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent
'
'   MaxOut
'     Receives the highest load in percent; it is only raised, so the
'     caller passes 0
'
' RETURNS
'   Nothing; the results are in AvgOut and MaxOut
'
' BEHAVIOR
'   Reads the total processor load from WMI six times, one second apart.
'   The first reading is not counted; the other five give the average
'   and the peak
'
' ERROR POLICY
'   Nothing is raised. When WMI fails, AvgOut and MaxOut are set to -1
'
' DEPENDENCIES
'   WMI (Win32_PerfFormattedData_PerfOS_Processor), Application.Wait
'
' NOTES
'   Takes about six seconds
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.CpuLoad"

    Dim WmiService              As Object   'WMI service of this machine
    Dim Samples                 As Object   'Rows of one WMI query
    Dim Sample                  As Object   'One row
    Dim SampleNo                As Long     'Reading, 1 to 6
    Dim LoadSum                 As Double   'Sum of the counted readings
    Dim SampleCount             As Long     'Readings counted
    Dim LoadPct                 As Double   'Load of the current reading, percent

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report -1 when WMI cannot be queried
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Connect to WMI
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
    'Read the total load six times, one second apart; skip the first
        For SampleNo = 1 To 6
            Set Samples = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each Sample In Samples
                LoadPct = CDbl(Sample.PercentProcessorTime)
            Next Sample
            If SampleNo > 1 Then
                LoadSum = LoadSum + LoadPct
                SampleCount = SampleCount + 1
                If LoadPct > MaxOut Then MaxOut = LoadPct
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleNo
    'Average the counted readings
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
'                      BUILD THE DATA AND THE GROUP TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the test data of every group and defines the groups
'
' WHY THIS EXISTS
'   The data is built once, outside the timings, so every variant of a
'   group works on the same input
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - resets and seeds Rnd, so every run uses the same random data
'   - probes whether WorksheetFunction.Sort exists (m_HasSort)
'   - fills the module arrays, Collections and the Dictionary of each
'     group, and the hash table of group 12
'   - defines groups 1 to 13 with their size, operation count and variant
'     labels; group 9 has a fourth variant only when Sort exists
'
' ERROR POLICY
'   The Sort probe suppresses its own error; any other error reaches the
'   caller
'
' DEPENDENCIES
'   DefineGroup, HashOf, WsFn, Scripting.Dictionary (late bound)
'
' NOTES
'   The C4-n codes in the group names are the book's item numbers
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.Setup"

    Dim ItemNo                  As Long     'Element being filled
    Dim ColumnNo                As Long     'Column of the G6 block
    Dim ScratchBlock            As Variant  'Sort probe, then the G6 block
    Dim ProbeNumber             As Long     'Number in a G12 probe key
    Dim Slot                    As Long     'Hash table slot
    Dim KeyText                 As String   'G12 key

'------------------------------------------------------------------------------
' SEED THE RANDOM NUMBERS
'------------------------------------------------------------------------------
    'Reset Rnd, then seed it, so every run gets the same values
        Rnd -1
        Randomize 42

'------------------------------------------------------------------------------
' PROBE WORKSHEETFUNCTION SORT
'------------------------------------------------------------------------------
    'Sort a two-value block; an error means this Excel has no Sort
        ReDim ScratchBlock(1 To 2, 1 To 1)
        ScratchBlock(1, 1) = 2
        ScratchBlock(2, 1) = 1
        On Error Resume Next
        ScratchBlock = WsFn().Sort(ScratchBlock)
        m_HasSort = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'G1: 5,000 distinct values, one duplicate at the very end
        ReDim m_DupData(1 To 5000)
        For ItemNo = 1 To 5000
            m_DupData(ItemNo) = ItemNo * 3
        Next ItemNo
        m_DupData(5000) = m_DupData(4999)
    'G2: the same 1,000,000 values typed and as Variants
        ReDim m_Dbl(1 To 1000000)
        ReDim m_Var(1 To 1000000)
        For ItemNo = 1 To 1000000
            m_Dbl(ItemNo) = (ItemNo Mod 1000) * 0.25
            m_Var(ItemNo) = m_Dbl(ItemNo)
        Next ItemNo
    'G4: a Collection of 20,000 Longs
        Set m_Col20K = New Collection
        For ItemNo = 1 To 20000
            m_Col20K.Add ItemNo
        Next ItemNo
    'G5: 10,000 strings and 200 probes, half present
        ReDim m_Strs(1 To 10000)
        For ItemNo = 1 To 10000
            m_Strs(ItemNo) = "S" & CStr(ItemNo * 2)
        Next ItemNo
        ReDim m_Probe(1 To 200)
        For ItemNo = 1 To 200
            m_Probe(ItemNo) = "S" & CStr(ItemNo * 97)
        Next ItemNo
    'G6: a 20,000 x 20 Variant block, as Range.Value returns
        ReDim ScratchBlock(1 To 20000, 1 To 20)
        For ItemNo = 1 To 20000
            For ColumnNo = 1 To 20
                ScratchBlock(ItemNo, ColumnNo) = ItemNo * 0.5 + ColumnNo
            Next ColumnNo
        Next ItemNo
        m_Grid = ScratchBlock
    'G9: 50,000 random Doubles
        ReDim m_Rand(1 To 50000)
        For ItemNo = 1 To 50000
            m_Rand(ItemNo) = Rnd
        Next ItemNo
    'G10: 100,000 dates over ten years, as Long serials
        ReDim m_Dates(1 To 100000)
        For ItemNo = 1 To 100000
            m_Dates(ItemNo) = 45000 + Int(Rnd * 3650)
        Next ItemNo
    'G11: 100,000 sorted Longs
        ReDim m_Sorted(1 To 100000)
        For ItemNo = 1 To 100000
            m_Sorted(ItemNo) = ItemNo * 2
        Next ItemNo
    'G12: 100,000 sorted keys, 100,000 probes about half present
        ReDim m_Keys(1 To 100000)
        ReDim m_LookProbe(1 To 100000)
        Set m_Dict = CreateObject("Scripting.Dictionary")
        Set m_KeyCol = New Collection
        ReDim m_Hash(0 To HASH_M - 1)
        For ItemNo = 1 To 100000
            KeyText = "K" & Format$(ItemNo, "000000")
            m_Keys(ItemNo) = KeyText
            m_Dict.Add KeyText, ItemNo
            m_KeyCol.Add ItemNo, KeyText
            'Store the key position in the next free slot from its hash
            Slot = HashOf(KeyText)
            Do While m_Hash(Slot) <> 0
                Slot = Slot + 1
                If Slot = HASH_M Then Slot = 0
            Loop
            m_Hash(Slot) = ItemNo
        Next ItemNo
        For ItemNo = 1 To 100000
            ProbeNumber = (ItemNo * 7) Mod 200000
            m_LookProbe(ItemNo) = "K" & Format$(ProbeNumber, "000000")
        Next ItemNo
    'G13: 2,000,000 Doubles
        ReDim m_Zero(1 To 2000000)
        For ItemNo = 1 To 2000000
            m_Zero(ItemNo) = 1#
        Next ItemNo

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1 to 8
        DefineGroup 1, "C4-1 find a duplicate in 5,000 Longs (nested loops)", 1, 12500000, True, _
            Array("nested, a(i) read in the inner loop", "nested, a(i) copied to a variable", _
                  "Scripting.Dictionary, one pass")
        DefineGroup 2, "C4-3 sum 1,000,000 values, 10 passes", 10, 10000000, True, _
            Array("Double()", "Variant() (as from Range.Value)", "Double() passed As Variant")
        DefineGroup 3, "C4-4 build then empty a Collection of 10,000", 10000, 10000, True, _
            Array("build only", "Remove from the end", "Remove 1 repeatedly", _
                  "Set col = New Collection")
        DefineGroup 4, "C4-4 read a Collection of 20,000", 20000, 20000, True, _
            Array("For i: col(i)", "For Each")
        DefineGroup 5, "C4-5 is a value in 10,000 strings (200 checks)", 200, 200, True, _
            Array("loop over the array", "InStr in Join(arr) per check (book)", _
                  "Dictionary built once + Exists")
        DefineGroup 6, "C4-6 visit a 20,000 x 20 Variant block", 1, 400000, True, _
            Array("For Each over the block", "rows outer, columns inner", _
                  "columns outer, rows inner")
        DefineGroup 7, "C4-8 unique values among 100,000 (half duplicates)", 100000, 100000, True, _
            Array("Collection + On Error Resume Next (book)", "Dictionary.Exists")
        DefineGroup 8, "C4-9 function returning 100,000 Doubles (200 calls)", 200, 200, True, _
            Array("array assigned before the last statement", _
                  "array assigned as the last statement")
    'Group 9, with the WorksheetFunction.Sort variant only when it exists
        If m_HasSort Then
            DefineGroup 9, "C4-10 sort 50,000 random Doubles", 50000, 50000, True, _
                Array("ShellSort on a Variant array (book)", "ShellSort on Double()", _
                      "QuickSort on Double()", "WorksheetFunction.Sort")
        Else
            DefineGroup 9, "C4-10 sort 50,000 random Doubles (no WorksheetFunction.Sort)", _
                50000, 50000, True, _
                Array("ShellSort on a Variant array (book)", "ShellSort on Double()", _
                      "QuickSort on Double()")
        End If
    'Groups 10 to 13
        DefineGroup 10, "C4-11 sort 100,000 dates over ten years", 100000, 100000, True, _
            Array("QuickSort on Long()", "CountSort on Long()")
        DefineGroup 11, "C4-13 500 searches in 100,000 sorted Longs", 500, 500, True, _
            Array("linear scan", "binary search")
        DefineGroup 12, "C4-14 100,000 lookups among 100,000 string keys", 100000, 100000, True, _
            Array("Scripting.Dictionary.Exists", "Collection key + On Error", _
                  "binary search on sorted keys", "hash table written in VBA")
        DefineGroup 13, "C4-18 zero 1,000,000 of 2,000,000 Doubles", 1, 1000000, True, _
            Array("For loop", "RtlZeroMemory")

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
'   Stores the name, size, operation count and variant labels of a group
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Title printed above the group
'
'   n
'     Size parameter that RunCase passes to the group
'
'   Ops
'     Operations per call, for the ns/op column
'
'   DoCompare
'     True when every variant must return the checksum of the first
'
'   Labels
'     Array of variant labels; their count sets the number of variants
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LabelNo                 As Long     'Variant whose label is stored

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the group's figures
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
        m_Compare(g) = DoCompare
    'Store the variant count and labels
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
'   Runs variant v of group g once and returns its checksum
'
' WHY THIS EXISTS
'   The harness times every variant through this one call
'
' INPUTS
'   g
'     Group number, 1 to 13
'
'   v
'     Variant number within the group
'
' RETURNS
'   The checksum of the group function; 0 for an unknown group
'
' BEHAVIOR
'   Reads the group's size parameter and calls the group function
'
' ERROR POLICY
'   None; errors reach BENCH4_Run, which reports them
'
' DEPENDENCIES
'   G1_Dup to G13_Zero
'
' NOTES
'   Called inside the timed region: keep its statements as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SizeParam               As Long     'Size parameter of the group

'------------------------------------------------------------------------------
' RUN THE VARIANT
'------------------------------------------------------------------------------
    'Read the group's size parameter
        SizeParam = m_N(g)
    'Call the group function
        Select Case g
            Case 1
                RunCase = G1_Dup(v)
            Case 2
                RunCase = G2_Sum(SizeParam, v)
            Case 3
                RunCase = G3_Empty(SizeParam, v)
            Case 4
                RunCase = G4_Read(v)
            Case 5
                RunCase = G5_Member(SizeParam, v)
            Case 6
                RunCase = G6_Grid(v)
            Case 7
                RunCase = G7_Unique(SizeParam, v)
            Case 8
                RunCase = G8_Return(SizeParam, v)
            Case 9
                RunCase = G9_SortDbl(SizeParam, v)
            Case 10
                RunCase = G10_SortDates(SizeParam, v)
            Case 11
                RunCase = G11_Search(SizeParam, v)
            Case 12
                RunCase = G12_Lookup(SizeParam, v)
            Case 13
                RunCase = G13_Zero(v)
        End Select

End Function

Private Function WsFn() As Object

'
'------------------------------------------------------------------------------
'                       GET WORKSHEETFUNCTION LATE BOUND
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Application.WorksheetFunction as an Object
'
' WHY THIS EXISTS
'   Late bound, so the module compiles on Excel versions without Sort
'
' RETURNS
'   Application.WorksheetFunction
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Hand back the object, late bound
        Set WsFn = Application.WorksheetFunction

End Function

'
'------------------------------------------------------------------------------
'
'                                G1 DUPLICATES
'
'------------------------------------------------------------------------------
'

Private Function G1_Dup(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                               FIND A DUPLICATE
'------------------------------------------------------------------------------
' PURPOSE
'   Finds the one duplicate in m_DupData with the method chosen by Mode
'
' WHY THIS EXISTS
'   Group 1 (book item C4-1): nested loops comparing every pair against
'   one Scripting.Dictionary pass, and whether copying a(i) to a variable
'   speeds up the nested loops
'
' INPUTS
'   Mode
'     1 nested loops, a(i) read in the inner loop
'     2 nested loops, a(i) copied to a variable
'     3 Scripting.Dictionary, one pass
'
' RETURNS
'   The position of the first value of the duplicate pair; 0 when Mode is
'   not 1 to 3 or no duplicate is found
'
' BEHAVIOR
'   Each method returns as soon as it finds the duplicate
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   m_DupData (Setup), Scripting.Dictionary (late bound)
'
' NOTES
'   Timed code. The single-line If statements keep their ":" separators,
'   so the timed statements stay exactly as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Outer                   As Long     'First position of the pair
    Dim Inner                   As Long     'Second position of the pair
    Dim LastPos                 As Long     'Upper bound of the data
    Dim CurrentValue            As Long     'a(i) copied out of the inner loop
    Dim Seen                    As Object   'Scripting.Dictionary: value -> position

'------------------------------------------------------------------------------
' FIND THE DUPLICATE
'------------------------------------------------------------------------------
    'Read the upper bound once
        LastPos = UBound(m_DupData)
    'Search with the requested method
        Select Case Mode
            Case 1
                For Outer = 1 To LastPos
                    For Inner = Outer + 1 To LastPos
                        If m_DupData(Outer) = m_DupData(Inner) Then G1_Dup = Outer: Exit Function
                    Next Inner
                Next Outer
            Case 2
                For Outer = 1 To LastPos
                    CurrentValue = m_DupData(Outer)
                    For Inner = Outer + 1 To LastPos
                        If CurrentValue = m_DupData(Inner) Then G1_Dup = Outer: Exit Function
                    Next Inner
                Next Outer
            Case 3
                Set Seen = CreateObject("Scripting.Dictionary")
                For Outer = 1 To LastPos
                    If Seen.Exists(m_DupData(Outer)) Then G1_Dup = Seen(m_DupData(Outer)): Exit Function
                    Seen.Add m_DupData(Outer), Outer
                Next Outer
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                       G2 TYPED AGAINST VARIANT ARRAYS
'
'------------------------------------------------------------------------------
'

Private Function SumDbl(ByRef a() As Double) As Double

'
'------------------------------------------------------------------------------
'                              SUM A DOUBLE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sums a typed Double() array
'
' INPUTS
'   a
'     Array to sum
'
' RETURNS
'   The sum of all elements
'
' NOTES
'   Timed code (group 2, variant 1)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being added
    Dim Checksum                As Double   'Running sum

'------------------------------------------------------------------------------
' SUM
'------------------------------------------------------------------------------
    'Add every element
        For ElemNo = LBound(a) To UBound(a)
            Checksum = Checksum + a(ElemNo)
        Next ElemNo
    'Return the sum
        SumDbl = Checksum

End Function

Private Function SumVarArr(ByRef a() As Variant) As Double

'
'------------------------------------------------------------------------------
'                             SUM A VARIANT ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sums a Variant() array, as Range.Value returns
'
' INPUTS
'   a
'     Array to sum
'
' RETURNS
'   The sum of all elements
'
' NOTES
'   Timed code (group 2, variant 2)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being added
    Dim Checksum                As Double   'Running sum

'------------------------------------------------------------------------------
' SUM
'------------------------------------------------------------------------------
    'Add every element
        For ElemNo = LBound(a) To UBound(a)
            Checksum = Checksum + a(ElemNo)
        Next ElemNo
    'Return the sum
        SumVarArr = Checksum

End Function

Private Function SumAny(ByRef a As Variant) As Double

'
'------------------------------------------------------------------------------
'                        SUM AN ARRAY HELD IN A VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Sums an array passed As Variant
'
' INPUTS
'   a
'     Variant holding the array to sum
'
' RETURNS
'   The sum of all elements
'
' NOTES
'   Timed code (group 2, variant 3: a Double() passed As Variant)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being added
    Dim Checksum                As Double   'Running sum

'------------------------------------------------------------------------------
' SUM
'------------------------------------------------------------------------------
    'Add every element
        For ElemNo = LBound(a) To UBound(a)
            Checksum = Checksum + a(ElemNo)
        Next ElemNo
    'Return the sum
        SumAny = Checksum

End Function

Private Function G2_Sum(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                      SUM ONE MILLION VALUES REPEATEDLY
'------------------------------------------------------------------------------
' PURPOSE
'   Sums the 1,000,000 test values n times, typed or as Variants
'
' WHY THIS EXISTS
'   Group 2 (book item C4-3): the cost of Variant arrays, as Range.Value
'   returns, against a typed Double() array
'
' INPUTS
'   n
'     Number of passes
'
'   Mode
'     1 Double(), 2 Variant(), 3 Double() passed As Variant
'
' RETURNS
'   The sum of all passes; 0 when Mode is not 1 to 3
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassNo                  As Long     'Pass over the data
    Dim Checksum                As Double   'Sum of all passes
    Dim HeldArray               As Variant  'm_Dbl held in a Variant (Mode 3)

'------------------------------------------------------------------------------
' SUM THE PASSES
'------------------------------------------------------------------------------
    'Wrap the typed array in a Variant for Mode 3
        If Mode = 3 Then HeldArray = m_Dbl
    'Sum the data n times with the requested method
        For PassNo = 1 To n
            Select Case Mode
                Case 1
                    Checksum = Checksum + SumDbl(m_Dbl)
                Case 2
                    Checksum = Checksum + SumVarArr(m_Var)
                Case 3
                    Checksum = Checksum + SumAny(HeldArray)
            End Select
        Next PassNo
    'Return the total
        G2_Sum = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                            G3 AND G4 COLLECTIONS
'
'------------------------------------------------------------------------------
'

Private Function G3_Empty(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                        BUILD THEN EMPTY A COLLECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Builds a keyed Collection of n items, then empties it with the method
'   chosen by Mode
'
' WHY THIS EXISTS
'   Group 3 (book item C4-4): Remove from the end, Remove 1 repeatedly and
'   a new Collection, against building only
'
' INPUTS
'   n
'     Number of items
'
'   Mode
'     1 build only, 2 Remove from the end, 3 Remove 1 repeatedly,
'     4 Set col = New Collection
'
' RETURNS
'   The number of items built plus the number left (n for every Mode)
'
' BEHAVIOR
'   Adds 1 to n with their text as key, then empties the Collection.
'   Mode 1 releases it and returns at once
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   VBA Collection
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TestItems               As Collection   'Collection built and emptied
    Dim ItemNo                  As Long         'Item being added or removed
    Dim BuiltCount              As Long         'Items after the build

'------------------------------------------------------------------------------
' BUILD THE COLLECTION
'------------------------------------------------------------------------------
    'Add n keyed items
        Set TestItems = New Collection
        For ItemNo = 1 To n
            TestItems.Add ItemNo, CStr(ItemNo)
        Next ItemNo
        BuiltCount = TestItems.Count

'------------------------------------------------------------------------------
' EMPTY THE COLLECTION
'------------------------------------------------------------------------------
    'Empty it with the requested method
        Select Case Mode
            Case 1
                Set TestItems = Nothing
                G3_Empty = BuiltCount
                Exit Function
            Case 2
                For ItemNo = TestItems.Count To 1 Step -1
                    TestItems.Remove ItemNo
                Next ItemNo
            Case 3
                For ItemNo = TestItems.Count To 1 Step -1
                    TestItems.Remove 1
                Next ItemNo
            Case 4
                Set TestItems = New Collection
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the items built plus the items left
        G3_Empty = BuiltCount + TestItems.Count

End Function

Private Function G4_Read(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                              READ A COLLECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Sums the 20,000 items of m_Col20K, by index or with For Each
'
' WHY THIS EXISTS
'   Group 4 (book item C4-4): col(i) in a For loop against For Each
'
' INPUTS
'   Mode
'     1 For i: col(i), any other value For Each
'
' RETURNS
'   The sum of the items
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ItemNo                  As Long     'Index read (Mode 1)
    Dim Checksum                As Double   'Sum of the items
    Dim Element                 As Variant  'Item read (For Each)

'------------------------------------------------------------------------------
' READ THE ITEMS
'------------------------------------------------------------------------------
    'Sum by index or with For Each
        If Mode = 1 Then
            For ItemNo = 1 To m_Col20K.Count
                Checksum = Checksum + m_Col20K(ItemNo)
            Next ItemNo
        Else
            For Each Element In m_Col20K
                Checksum = Checksum + Element
            Next Element
        End If
    'Return the sum
        G4_Read = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                                G5 MEMBERSHIP
'
'------------------------------------------------------------------------------
'

Private Function G5_Member(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                     COUNT PROBES FOUND IN A STRING ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Counts how many of n probes are in m_Strs, with the method chosen by
'   Mode
'
' WHY THIS EXISTS
'   Group 5 (book item C4-5): the book's InStr in Join(arr) against a plain
'   loop and a Dictionary built once
'
' INPUTS
'   n
'     Number of probes to check
'
'   Mode
'     1 loop over the array, 2 InStr in Join(arr) per check,
'     3 Dictionary built once + Exists
'
' RETURNS
'   The number of probes found
'
' BEHAVIOR
'   Mode 3 builds the Dictionary before the checks, inside the timing.
'   Mode 2 joins the whole array again for every check
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   m_Strs, m_Probe (Setup), Scripting.Dictionary (late bound)
'
' NOTES
'   Timed code. The single-line If keeps its ":" separator
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ProbeNo                 As Long     'Probe being checked
    Dim StrNo                   As Long     'Array element being compared
    Dim HitCount                As Long     'Probes found
    Dim KeyLookup               As Object   'Scripting.Dictionary of the strings (Mode 3)
    Dim IsFound                 As Boolean  'True when the current probe is present
    Dim ProbeText               As String   'Current probe

'------------------------------------------------------------------------------
' BUILD THE DICTIONARY
'------------------------------------------------------------------------------
    'Mode 3 loads every string as a key first
        If Mode = 3 Then
            Set KeyLookup = CreateObject("Scripting.Dictionary")
            For StrNo = 1 To UBound(m_Strs)
                KeyLookup(m_Strs(StrNo)) = StrNo
            Next StrNo
        End If

'------------------------------------------------------------------------------
' CHECK THE PROBES
'------------------------------------------------------------------------------
    'Check each probe with the requested method
        For ProbeNo = 1 To n
            ProbeText = m_Probe(ProbeNo)
            IsFound = False
            Select Case Mode
                Case 1
                    For StrNo = 1 To UBound(m_Strs)
                        If m_Strs(StrNo) = ProbeText Then IsFound = True: Exit For
                    Next StrNo
                Case 2
                    IsFound = InStr(1, vbNullChar & Join(m_Strs, vbNullChar) & vbNullChar, _
                                    vbNullChar & ProbeText & vbNullChar, vbBinaryCompare) > 0
                Case 3
                    IsFound = KeyLookup.Exists(ProbeText)
            End Select
            If IsFound Then HitCount = HitCount + 1
        Next ProbeNo
    'Return the count
        G5_Member = HitCount

End Function

'
'------------------------------------------------------------------------------
'
'                               G6 2-D TRAVERSAL
'
'------------------------------------------------------------------------------
'

Private Function G6_Grid(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          VISIT A 2-D VARIANT BLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   Sums the 20,000 x 20 block m_Grid in the order chosen by Mode
'
' WHY THIS EXISTS
'   Group 6 (book item C4-6): whether the loop order over a 2-D array
'   matters, against For Each
'
' INPUTS
'   Mode
'     1 For Each over the block, 2 rows outer and columns inner,
'     3 columns outer and rows inner
'
' RETURNS
'   The sum of the block; 0 when Mode is not 1 to 3
'
' BEHAVIOR
'   Reads every element once
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   m_Grid (Setup)
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowNo                   As Long     'Row being read
    Dim ColumnNo                As Long     'Column being read
    Dim Checksum                As Double   'Sum of the block
    Dim Element                 As Variant  'Element read (For Each)

'------------------------------------------------------------------------------
' SUM THE BLOCK
'------------------------------------------------------------------------------
    'Visit every element in the requested order
        Select Case Mode
            Case 1
                For Each Element In m_Grid
                    Checksum = Checksum + Element
                Next Element
            Case 2
                For RowNo = 1 To 20000
                    For ColumnNo = 1 To 20
                        Checksum = Checksum + m_Grid(RowNo, ColumnNo)
                    Next ColumnNo
                Next RowNo
            Case 3
                For ColumnNo = 1 To 20
                    For RowNo = 1 To 20000
                        Checksum = Checksum + m_Grid(RowNo, ColumnNo)
                    Next RowNo
                Next ColumnNo
        End Select
    'Return the sum
        G6_Grid = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                               G7 UNIQUE VALUES
'
'------------------------------------------------------------------------------
'

Private Function G7_Unique(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                             COUNT UNIQUE VALUES
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the unique values of i Mod (n \ 2) for i = 1 to n
'
' WHY THIS EXISTS
'   Group 7 (book item C4-8): the book's Collection plus On Error Resume
'   Next against Dictionary.Exists
'
' INPUTS
'   n
'     Number of values; half of them are duplicates
'
'   Mode
'     1 Collection + On Error Resume Next, any other value
'     Dictionary.Exists
'
' RETURNS
'   The number of unique values
'
' BEHAVIOR
'   Mode 1 adds every value with its text as key and counts the adds that
'   do not raise; the other mode adds only values the Dictionary lacks
'
' ERROR POLICY
'   Mode 1 suppresses the duplicate-key error on purpose and restores
'   normal error handling afterwards
'
' DEPENDENCIES
'   VBA Collection, Scripting.Dictionary (late bound)
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ItemNo                  As Long         'Value number
    Dim KeyValue                As Long         'Current value
    Dim UniqueCount             As Long         'Unique values found
    Dim SeenItems               As Collection   'Collection of values seen (Mode 1)
    Dim Seen                    As Object       'Scripting.Dictionary of values seen

'------------------------------------------------------------------------------
' COUNT THE UNIQUE VALUES
'------------------------------------------------------------------------------
    'Count with the requested method
        If Mode = 1 Then
            Set SeenItems = New Collection
            On Error Resume Next
            For ItemNo = 1 To n
                KeyValue = ItemNo Mod (n \ 2)
                SeenItems.Add KeyValue, CStr(KeyValue)
                If Err.Number <> 0 Then
                    Err.Clear
                Else
                    UniqueCount = UniqueCount + 1
                End If
            Next ItemNo
            On Error GoTo 0
        Else
            Set Seen = CreateObject("Scripting.Dictionary")
            For ItemNo = 1 To n
                KeyValue = ItemNo Mod (n \ 2)
                If Not Seen.Exists(KeyValue) Then
                    Seen.Add KeyValue, KeyValue
                    UniqueCount = UniqueCount + 1
                End If
            Next ItemNo
        End If
    'Return the count
        G7_Unique = UniqueCount

End Function

'
'------------------------------------------------------------------------------
'
'                        G8 FUNCTION RETURNING AN ARRAY
'
'------------------------------------------------------------------------------
'

Private Function ArrEarly(ByVal n As Long) As Double()

'
'------------------------------------------------------------------------------
'                  RETURN AN ARRAY BEFORE THE LAST STATEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Builds n Doubles and assigns the result before the last statement
'
' INPUTS
'   n
'     Number of elements
'
' RETURNS
'   The array i * 0.5 for i = 1 to n; the mean goes to m_Avg
'
' NOTES
'   Timed code (group 8, variant 1)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being filled
    Dim OutputArray()           As Double   'Array returned
    Dim RunningSum              As Double   'Sum of the elements

'------------------------------------------------------------------------------
' BUILD THE ARRAY
'------------------------------------------------------------------------------
    'Fill the array and add up its elements
        ReDim OutputArray(1 To n)
        For ElemNo = 1 To n
            OutputArray(ElemNo) = ElemNo * 0.5
            RunningSum = RunningSum + OutputArray(ElemNo)
        Next ElemNo
    'Assign the result, then store the mean
        ArrEarly = OutputArray
        m_Avg = RunningSum / n

End Function

Private Function ArrLate(ByVal n As Long) As Double()

'
'------------------------------------------------------------------------------
'                    RETURN AN ARRAY AS THE LAST STATEMENT
'------------------------------------------------------------------------------
' PURPOSE
'   Builds n Doubles and assigns the result as the last statement
'
' INPUTS
'   n
'     Number of elements
'
' RETURNS
'   The array i * 0.5 for i = 1 to n; the mean goes to m_Avg
'
' NOTES
'   Timed code (group 8, variant 2)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being filled
    Dim OutputArray()           As Double   'Array returned
    Dim RunningSum              As Double   'Sum of the elements

'------------------------------------------------------------------------------
' BUILD THE ARRAY
'------------------------------------------------------------------------------
    'Fill the array and add up its elements
        ReDim OutputArray(1 To n)
        For ElemNo = 1 To n
            OutputArray(ElemNo) = ElemNo * 0.5
            RunningSum = RunningSum + OutputArray(ElemNo)
        Next ElemNo
    'Store the mean, then assign the result
        m_Avg = RunningSum / n
        ArrLate = OutputArray

End Function

Private Function G8_Return(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                    CALL A FUNCTION THAT RETURNS AN ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Calls ArrEarly or ArrLate n times, each returning 100,000 Doubles
'
' WHY THIS EXISTS
'   Group 8 (book item C4-9): whether assigning the result array as the
'   last statement is faster
'
' INPUTS
'   n
'     Number of calls
'
'   Mode
'     1 ArrEarly, any other value ArrLate
'
' RETURNS
'   The sum of the last element and the mean over all calls
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CallNo                  As Long     'Call being made
    Dim ReturnedArray()         As Double   'Array returned by the call
    Dim Checksum                As Double   'Sum over all calls

'------------------------------------------------------------------------------
' CALL THE FUNCTION
'------------------------------------------------------------------------------
    'Call the requested function n times
        For CallNo = 1 To n
            If Mode = 1 Then ReturnedArray = ArrEarly(100000) Else ReturnedArray = ArrLate(100000)
            Checksum = Checksum + ReturnedArray(100000) + m_Avg
        Next CallNo
    'Return the sum
        G8_Return = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                              G9 AND G10 SORTING
'
'------------------------------------------------------------------------------
'

Private Sub ShellV(ByRef arr As Variant, ByVal firstEl As Long, ByVal lastEl As Long)

'
'------------------------------------------------------------------------------
'                          SHELLSORT A VARIANT ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts arr(firstEl To lastEl) ascending with ShellSort
'
' WHY THIS EXISTS
'   The book's ShellSort on a Variant array (group 9, variant 1)
'
' INPUTS
'   arr
'     Variant holding the array; sorted in place
'
'   firstEl
'     First position to sort
'
'   lastEl
'     Last position to sort
'
' RETURNS
'   Nothing; arr is sorted in place
'
' BEHAVIOR
'   Uses the gap sequence 1, 4, 13, 40... and an insertion sort per gap
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CurrentValue            As Variant  'Value being inserted
    Dim Outer                   As Long     'Position of the value being inserted
    Dim Inner                   As Long     'Position it moves to
    Dim Gap                     As Long     'Current gap

'------------------------------------------------------------------------------
' FIND THE FIRST GAP
'------------------------------------------------------------------------------
    'Grow the gap past the length of the range
        Gap = 1
        Do
            Gap = Gap * 3 + 1
        Loop Until Gap > lastEl - firstEl + 1

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Insertion sort per gap, down to a gap of 1
        Do
            Gap = Gap \ 3
            For Outer = Gap + firstEl To lastEl
                CurrentValue = arr(Outer)
                Inner = Outer
                Do While arr(Inner - Gap) > CurrentValue
                    arr(Inner) = arr(Inner - Gap)
                    Inner = Inner - Gap
                    If Inner - Gap < firstEl Then Exit Do
                Loop
                arr(Inner) = CurrentValue
            Next Outer
        Loop Until Gap = 1

End Sub

Private Sub ShellD(ByRef arr() As Double, ByVal firstEl As Long, ByVal lastEl As Long)

'
'------------------------------------------------------------------------------
'                           SHELLSORT A DOUBLE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts arr(firstEl To lastEl) ascending with ShellSort
'
' WHY THIS EXISTS
'   The book's ShellSort on a typed Double() (group 9, variant 2)
'
' INPUTS
'   arr
'     Array to sort in place
'
'   firstEl
'     First position to sort
'
'   lastEl
'     Last position to sort
'
' RETURNS
'   Nothing; arr is sorted in place
'
' BEHAVIOR
'   Same algorithm as ShellV, on a typed array
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CurrentValue            As Double   'Value being inserted
    Dim Outer                   As Long     'Position of the value being inserted
    Dim Inner                   As Long     'Position it moves to
    Dim Gap                     As Long     'Current gap

'------------------------------------------------------------------------------
' FIND THE FIRST GAP
'------------------------------------------------------------------------------
    'Grow the gap past the length of the range
        Gap = 1
        Do
            Gap = Gap * 3 + 1
        Loop Until Gap > lastEl - firstEl + 1

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Insertion sort per gap, down to a gap of 1
        Do
            Gap = Gap \ 3
            For Outer = Gap + firstEl To lastEl
                CurrentValue = arr(Outer)
                Inner = Outer
                Do While arr(Inner - Gap) > CurrentValue
                    arr(Inner) = arr(Inner - Gap)
                    Inner = Inner - Gap
                    If Inner - Gap < firstEl Then Exit Do
                Loop
                arr(Inner) = CurrentValue
            Next Outer
        Loop Until Gap = 1

End Sub

Private Sub QSortD(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)

'
'------------------------------------------------------------------------------
'                           QUICKSORT A DOUBLE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a(lo To hi) ascending with a recursive QuickSort
'
' WHY THIS EXISTS
'   QuickSort on a typed Double() (group 9, variant 3)
'
' INPUTS
'   a
'     Array to sort in place
'
'   lo
'     First position to sort
'
'   hi
'     Last position to sort
'
' RETURNS
'   Nothing; a is sorted in place
'
' BEHAVIOR
'   Takes the middle element as pivot, partitions, then sorts each part
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   QSortD (recursion)
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LeftPos                 As Long     'Scan from the left
    Dim RightPos                As Long     'Scan from the right
    Dim Pivot                   As Double   'Middle value
    Dim Swap                    As Double   'Value held during a swap

'------------------------------------------------------------------------------
' PARTITION
'------------------------------------------------------------------------------
    'Start both scans at the ends and take the middle value as pivot
        LeftPos = lo
        RightPos = hi
        Pivot = a((lo + hi) \ 2)
    'Swap values on the wrong side of the pivot until the scans cross
        Do While LeftPos <= RightPos
            Do While a(LeftPos) < Pivot
                LeftPos = LeftPos + 1
            Loop
            Do While a(RightPos) > Pivot
                RightPos = RightPos - 1
            Loop
            If LeftPos <= RightPos Then
                Swap = a(LeftPos)
                a(LeftPos) = a(RightPos)
                a(RightPos) = Swap
                LeftPos = LeftPos + 1
                RightPos = RightPos - 1
            End If
        Loop

'------------------------------------------------------------------------------
' SORT THE PARTS
'------------------------------------------------------------------------------
    'Sort each part that has more than one element
        If lo < RightPos Then QSortD a, lo, RightPos
        If LeftPos < hi Then QSortD a, LeftPos, hi

End Sub

Private Sub QSortL(ByRef a() As Long, ByVal lo As Long, ByVal hi As Long)

'
'------------------------------------------------------------------------------
'                            QUICKSORT A LONG ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a(lo To hi) ascending with a recursive QuickSort
'
' WHY THIS EXISTS
'   QuickSort on Long() date serials (group 10, variant 1)
'
' INPUTS
'   a
'     Array to sort in place
'
'   lo
'     First position to sort
'
'   hi
'     Last position to sort
'
' RETURNS
'   Nothing; a is sorted in place
'
' BEHAVIOR
'   Same algorithm as QSortD, on Long values
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   QSortL (recursion)
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LeftPos                 As Long     'Scan from the left
    Dim RightPos                As Long     'Scan from the right
    Dim Pivot                   As Long     'Middle value
    Dim Swap                    As Long     'Value held during a swap

'------------------------------------------------------------------------------
' PARTITION
'------------------------------------------------------------------------------
    'Start both scans at the ends and take the middle value as pivot
        LeftPos = lo
        RightPos = hi
        Pivot = a((lo + hi) \ 2)
    'Swap values on the wrong side of the pivot until the scans cross
        Do While LeftPos <= RightPos
            Do While a(LeftPos) < Pivot
                LeftPos = LeftPos + 1
            Loop
            Do While a(RightPos) > Pivot
                RightPos = RightPos - 1
            Loop
            If LeftPos <= RightPos Then
                Swap = a(LeftPos)
                a(LeftPos) = a(RightPos)
                a(RightPos) = Swap
                LeftPos = LeftPos + 1
                RightPos = RightPos - 1
            End If
        Loop

'------------------------------------------------------------------------------
' SORT THE PARTS
'------------------------------------------------------------------------------
    'Sort each part that has more than one element
        If lo < RightPos Then QSortL a, lo, RightPos
        If LeftPos < hi Then QSortL a, LeftPos, hi

End Sub

Private Sub CountSortL(ByRef a() As Long)

'
'------------------------------------------------------------------------------
'                            COUNTSORT A LONG ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a ascending by counting each value
'
' WHY THIS EXISTS
'   CountSort for integer keys in a narrow range, such as dates (group 10,
'   variant 2)
'
' INPUTS
'   a
'     Array to sort in place
'
' RETURNS
'   Nothing; a is sorted in place
'
' BEHAVIOR
'   Finds the smallest and largest value, counts every value in an array
'   from the smallest to the largest, then writes each value back as many
'   times as it was counted
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code. Memory grows with the range of the values, not their
'   number
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being read, or repeat counter
    Dim KeyValue                As Long     'Value being written back
    Dim WritePos                As Long     'Next position to write
    Dim MinValue                As Long     'Smallest value
    Dim MaxValue                As Long     'Largest value
    Dim KeyCounts()             As Long     'Count per value

'------------------------------------------------------------------------------
' FIND THE RANGE
'------------------------------------------------------------------------------
    'Smallest and largest value
        MinValue = a(LBound(a))
        MaxValue = MinValue
        For ElemNo = LBound(a) To UBound(a)
            If a(ElemNo) < MinValue Then
                MinValue = a(ElemNo)
            ElseIf a(ElemNo) > MaxValue Then
                MaxValue = a(ElemNo)
            End If
        Next ElemNo

'------------------------------------------------------------------------------
' COUNT THE VALUES
'------------------------------------------------------------------------------
    'One counter per value in the range
        ReDim KeyCounts(MinValue To MaxValue)
        For ElemNo = LBound(a) To UBound(a)
            KeyCounts(a(ElemNo)) = KeyCounts(a(ElemNo)) + 1
        Next ElemNo

'------------------------------------------------------------------------------
' WRITE BACK
'------------------------------------------------------------------------------
    'Write each value as many times as it was counted
        WritePos = LBound(a)
        For KeyValue = MinValue To MaxValue
            For ElemNo = 1 To KeyCounts(KeyValue)
                a(WritePos) = KeyValue
                WritePos = WritePos + 1
            Next ElemNo
        Next KeyValue

End Sub

Private Function G9_SortDbl(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                             SORT RANDOM DOUBLES
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a copy of the n random Doubles with the method chosen by Mode
'
' WHY THIS EXISTS
'   Group 9 (book item C4-10): the book's ShellSort on a Variant array
'   against typed ShellSort, QuickSort and WorksheetFunction.Sort
'
' INPUTS
'   n
'     Number of values to sort
'
'   Mode
'     1 ShellSort on a Variant array, 2 ShellSort on Double(),
'     3 QuickSort on Double(), 4 WorksheetFunction.Sort
'
' RETURNS
'   A weighted sum of the sorted values (value * (position Mod 13)), which
'   depends on the order; 0 when Mode is not 1 to 4
'
' BEHAVIOR
'   The copy of m_Rand is made inside the timing for every Mode
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   ShellV, ShellD, QSortD, WsFn, m_Rand (Setup)
'
' NOTES
'   Timed code. Mode 4 is defined only when m_HasSort is True
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being copied or added
    Dim Checksum                As Double   'Weighted sum of the sorted values
    Dim TypedCopy()             As Double   'Typed copy (Modes 2 and 3)
    Dim VariantCopy             As Variant  'Variant array (Mode 1)
    Dim SheetBlock              As Variant  'n x 1 block (Mode 4)
    Dim SourceArray()           As Variant  'Variant copy of the values (Mode 1)

'------------------------------------------------------------------------------
' SORT AND CHECK
'------------------------------------------------------------------------------
    'Copy, sort and sum with the requested method
        Select Case Mode
            Case 1
                ReDim SourceArray(1 To n)
                For ElemNo = 1 To n
                    SourceArray(ElemNo) = m_Rand(ElemNo)
                Next ElemNo
                VariantCopy = SourceArray
                ShellV VariantCopy, 1, n
                For ElemNo = 1 To n
                    Checksum = Checksum + VariantCopy(ElemNo) * (ElemNo Mod 13)
                Next ElemNo
            Case 2, 3
                TypedCopy = m_Rand
                If Mode = 2 Then ShellD TypedCopy, 1, n Else QSortD TypedCopy, 1, n
                For ElemNo = 1 To n
                    Checksum = Checksum + TypedCopy(ElemNo) * (ElemNo Mod 13)
                Next ElemNo
            Case 4
                ReDim SheetBlock(1 To n, 1 To 1)
                For ElemNo = 1 To n
                    SheetBlock(ElemNo, 1) = m_Rand(ElemNo)
                Next ElemNo
                SheetBlock = WsFn().Sort(SheetBlock)
                For ElemNo = 1 To n
                    Checksum = Checksum + SheetBlock(ElemNo, 1) * (ElemNo Mod 13)
                Next ElemNo
        End Select
    'Return the checksum
        G9_SortDbl = Checksum

End Function

Private Function G10_SortDates(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                              SORT DATE SERIALS
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a copy of the 100,000 date serials with QuickSort or CountSort
'
' WHY THIS EXISTS
'   Group 10 (book item C4-11): a comparison sort against CountSort for
'   dates over ten years
'
' INPUTS
'   n
'     Number of values in the checksum
'
'   Mode
'     1 QuickSort on Long(), any other value CountSort on Long()
'
' RETURNS
'   A weighted sum of the sorted values (value * (position Mod 13))
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being added
    Dim Checksum                As Double   'Weighted sum of the sorted values
    Dim SortedDates()           As Long     'Copy of m_Dates, sorted

'------------------------------------------------------------------------------
' SORT AND CHECK
'------------------------------------------------------------------------------
    'Copy and sort with the requested method
        SortedDates = m_Dates
        If Mode = 1 Then QSortL SortedDates, 1, n Else CountSortL SortedDates
    'Sum the values weighted by position
        For ElemNo = 1 To n
            Checksum = Checksum + CDbl(SortedDates(ElemNo)) * (ElemNo Mod 13)
        Next ElemNo
        G10_SortDates = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                            G11 AND G12 SEARCHING
'
'------------------------------------------------------------------------------
'

Private Function G11_Search(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          SEARCH A SORTED LONG ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Looks up n values in the 100,000 sorted Longs, by linear scan or by
'   binary search
'
' WHY THIS EXISTS
'   Group 11 (book item C4-13): linear scan against binary search
'
' INPUTS
'   n
'     Number of searches
'
'   Mode
'     1 linear scan, any other value binary search
'
' RETURNS
'   The sum of the positions found
'
' BEHAVIOR
'   Search k looks for k * 397; values not present add nothing
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   m_Sorted (Setup)
'
' NOTES
'   Timed code. The single-line If keeps its ":" separator
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SearchNo                As Long     'Search being made
    Dim ScanPos                 As Long     'Position compared (linear scan)
    Dim Wanted                  As Long     'Value searched for
    Dim LowPos                  As Long     'Lower end of the binary search range
    Dim HighPos                 As Long     'Upper end of the binary search range
    Dim MidPos                  As Long     'Middle of the binary search range
    Dim Checksum                As Double   'Sum of the positions found

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Search each value with the requested method
        For SearchNo = 1 To n
            Wanted = SearchNo * 397
            If Mode = 1 Then
                For ScanPos = 1 To UBound(m_Sorted)
                    If m_Sorted(ScanPos) = Wanted Then Checksum = Checksum + ScanPos: Exit For
                Next ScanPos
            Else
                LowPos = 1
                HighPos = UBound(m_Sorted)
                Do While LowPos <= HighPos
                    MidPos = (LowPos + HighPos) \ 2
                    If m_Sorted(MidPos) = Wanted Then
                        Checksum = Checksum + MidPos
                        Exit Do
                    ElseIf m_Sorted(MidPos) < Wanted Then
                        LowPos = MidPos + 1
                    Else
                        HighPos = MidPos - 1
                    End If
                Loop
            End If
        Next SearchNo
    'Return the sum
        G11_Search = Checksum

End Function

Private Function HashOf(ByRef s As String) As Long

'
'------------------------------------------------------------------------------
'                                  HASH A KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the slot of a key in the group 12 hash table
'
' INPUTS
'   s
'     Key to hash
'
' RETURNS
'   (h * 31 + character code) Mod HASH_M over the characters, 0 to
'   HASH_M - 1
'
' NOTES
'   Used by Setup and, inside the timing, by G12_Lookup
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CharNo                  As Long     'Character being hashed
    Dim HashValue               As Long     'Hash so far

'------------------------------------------------------------------------------
' HASH
'------------------------------------------------------------------------------
    'Fold each character into the hash
        For CharNo = 1 To Len(s)
            HashValue = (HashValue * 31 + AscW(Mid$(s, CharNo, 1))) Mod HASH_M
        Next CharNo
        HashOf = HashValue

End Function

Private Function ColHas(ByVal k As String) As Boolean

'
'------------------------------------------------------------------------------
'                            TEST A COLLECTION KEY
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether m_KeyCol has the key k
'
' INPUTS
'   k
'     Key to look up
'
' RETURNS
'   True when the key exists; False when reading it raises an error
'
' NOTES
'   Timed code (group 12, variant 2): every miss raises and traps an error
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ItemValue               As Variant  'Item read, discarded

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'A missing key raises an error: treat it as not found
        On Error GoTo Missing

'------------------------------------------------------------------------------
' LOOK UP THE KEY
'------------------------------------------------------------------------------
    'Read the item; reaching the next line means the key exists
        ItemValue = m_KeyCol(k)
        ColHas = True

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Missing:
    'The key is missing
        ColHas = False

End Function

Private Function G12_Lookup(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                             LOOK UP STRING KEYS
'------------------------------------------------------------------------------
' PURPOSE
'   Counts how many of n probe keys exist among the 100,000 keys, with
'   the method chosen by Mode
'
' WHY THIS EXISTS
'   Group 12 (book item C4-14): Dictionary, Collection key, binary search
'   on sorted keys and a hash table written in VBA
'
' INPUTS
'   n
'     Number of lookups
'
'   Mode
'     1 Scripting.Dictionary.Exists, 2 Collection key + On Error,
'     3 binary search on sorted keys, 4 hash table written in VBA
'
' RETURNS
'   The number of probes found
'
' BEHAVIOR
'   Mode 4 probes the slots from the key's hash until an empty slot
'
' ERROR POLICY
'   None here; ColHas traps its own errors
'
' DEPENDENCIES
'   m_Dict, m_KeyCol, m_Keys, m_Hash, m_LookProbe (Setup); ColHas, HashOf
'
' NOTES
'   Timed code. The single-line If keeps its ":" separator
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ProbeNo                 As Long     'Lookup being made
    Dim HitCount                As Long     'Probes found
    Dim ProbeKey                As String   'Key looked up
    Dim LowPos                  As Long     'Lower end of the binary search range
    Dim HighPos                 As Long     'Upper end of the binary search range
    Dim MidPos                  As Long     'Middle of the binary search range
    Dim Slot                    As Long     'Hash table slot
    Dim IsFound                 As Boolean  'True when the current key exists

'------------------------------------------------------------------------------
' LOOK UP THE KEYS
'------------------------------------------------------------------------------
    'Look up each probe with the requested method
        For ProbeNo = 1 To n
            ProbeKey = m_LookProbe(ProbeNo)
            IsFound = False
            Select Case Mode
                Case 1
                    IsFound = m_Dict.Exists(ProbeKey)
                Case 2
                    IsFound = ColHas(ProbeKey)
                Case 3
                    LowPos = 1
                    HighPos = UBound(m_Keys)
                    Do While LowPos <= HighPos
                        MidPos = (LowPos + HighPos) \ 2
                        If m_Keys(MidPos) = ProbeKey Then
                            IsFound = True
                            Exit Do
                        ElseIf m_Keys(MidPos) < ProbeKey Then
                            LowPos = MidPos + 1
                        Else
                            HighPos = MidPos - 1
                        End If
                    Loop
                Case 4
                    Slot = HashOf(ProbeKey)
                    Do While m_Hash(Slot) <> 0
                        If m_Keys(m_Hash(Slot)) = ProbeKey Then IsFound = True: Exit Do
                        Slot = Slot + 1
                        If Slot = HASH_M Then Slot = 0
                    Loop
            End Select
            If IsFound Then HitCount = HitCount + 1
        Next ProbeNo
    'Return the count
        G12_Lookup = HitCount

End Function

'
'------------------------------------------------------------------------------
'
'                          G13 ZERO PART OF AN ARRAY
'
'------------------------------------------------------------------------------
'

Private Function G13_Zero(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                            ZERO PART OF AN ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Sets 1,000,000 of the 2,000,000 Doubles of m_Zero to 0, with a loop
'   or RtlZeroMemory
'
' WHY THIS EXISTS
'   Group 13 (book item C4-18): a For loop against one API call
'
' INPUTS
'   Mode
'     1 For loop, any other value RtlZeroMemory
'
' RETURNS
'   The sum of five sample elements around the zeroed range
'
' NOTES
'   Timed code. Sets every 100,000th element of 400,001 to 1,600,000 back
'   to 1 first, so each call has work to do; 8,000,000 bytes are
'   1,000,000 Doubles
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being set

'------------------------------------------------------------------------------
' ZERO THE RANGE
'------------------------------------------------------------------------------
    'Put non-zero values back into the range
        For ElemNo = 400001 To 1600000 Step 100000
            m_Zero(ElemNo) = 1#
        Next ElemNo
    'Zero elements 500,001 to 1,500,000 with the requested method
        If Mode = 1 Then
            For ElemNo = 500001 To 1500000
                m_Zero(ElemNo) = 0#
            Next ElemNo
        Else
            RtlZeroMemory m_Zero(500001), 8000000
        End If
    'Sum elements inside and at the edges of the range
        G13_Zero = m_Zero(400001) + m_Zero(500001) + m_Zero(1000001) + m_Zero(1500000) + _
            m_Zero(1500001)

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
'                              MEDIAN OF THE RUNS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The report uses the median, which one slow run does not move
'
' INPUTS
'   s
'     Seconds per variant and run, (variant, 1 To RUNS)
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The middle value of the sorted runs (RUNS is odd)
'
' BEHAVIOR
'   Copies the runs, insertion-sorts the copy and takes the middle element
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   RUNS
'
' NOTES
'   Called after the timings, not inside them
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.Median"

    Dim RunValues(1 To RUNS)    As Double   'Copy of the runs, sorted
    Dim Outer                   As Long     'Run being inserted
    Dim Inner                   As Long     'Position compared
    Dim CurrentValue            As Double   'Value being inserted

'------------------------------------------------------------------------------
' COPY THE RUNS
'------------------------------------------------------------------------------
    'Copy the variant's runs
        For Outer = 1 To RUNS
            RunValues(Outer) = s(v, Outer)
        Next Outer

'------------------------------------------------------------------------------
' SORT THE COPY
'------------------------------------------------------------------------------
    'Insertion sort
        For Outer = 2 To RUNS
            CurrentValue = RunValues(Outer)
            Inner = Outer - 1
            Do While Inner >= 1
                If RunValues(Inner) <= CurrentValue Then Exit Do
                RunValues(Inner + 1) = RunValues(Inner)
                Inner = Inner - 1
            Loop
            RunValues(Inner + 1) = CurrentValue
        Next Outer

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the middle element
        Median = RunValues((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                                 FASTEST RUN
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
    Dim RunNo                   As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the smallest run
        MinOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) < MinOf Then MinOf = s(v, RunNo)
        Next RunNo

End Function

Private Function MaxOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                                 SLOWEST RUN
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
    Dim RunNo                   As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the largest run
        MaxOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) > MaxOf Then MaxOf = s(v, RunNo)
        Next RunNo

End Function

Private Function Bitness() As String

'
'------------------------------------------------------------------------------
'                                OFFICE BITNESS
'------------------------------------------------------------------------------
' PURPOSE
'   Names the bitness of this Office
'
' RETURNS
'   "64-bit" or "32-bit"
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
'   Left-aligns text in a column of fixed width
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Column width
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
    'Append spaces, then cut to the width
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                             PAD TEXT ON THE LEFT
'------------------------------------------------------------------------------
' PURPOSE
'   Right-aligns text in a column of fixed width
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Column width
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
    'Prepend spaces, then keep the last w characters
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
'     Line to report
'
' DEPENDENCIES
'   m_Lines, created by BENCH4_Run
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Print the line and keep it
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE REPORT TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the report lines to column A of a new sheet
'
' WHY THIS EXISTS
'   Keeps the results in the workbook, to be saved as a results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds a sheet named BENCH4_hhnnss, writes every line as text (with a
'   leading apostrophe) in one block, sets Consolas and a wide column A
'
' ERROR POLICY
'   Best-effort: errors are ignored (On Error Resume Next)
'
' DEPENDENCIES
'   m_Lines; ThisWorkbook
'
' NOTES
'   Does nothing when there is no report
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench4.WriteSheet"

    Dim OutputSheet             As Worksheet    'Sheet that receives the report
    Dim LineNo                  As Long         'Row being filled
    Dim OutputLines()           As Variant      'Report as an n x 1 block
    Dim LineText                As Variant      'Report line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: never stop on an error here
        On Error Resume Next
    'Nothing to write without a report
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub

'------------------------------------------------------------------------------
' BUILD THE BLOCK
'------------------------------------------------------------------------------
    'One row per line, stored as text
        ReDim OutputLines(1 To m_Lines.Count, 1 To 1)
        For Each LineText In m_Lines
            LineNo = LineNo + 1
            OutputLines(LineNo, 1) = "'" & LineText
        Next LineText

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add the sheet and write the block in one call
        Set OutputSheet = ThisWorkbook.Worksheets.Add
        OutputSheet.Name = "BENCH4_" & Format$(Now, "hhnnss")
        OutputSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
    'Format for reading
        OutputSheet.Cells.Font.Name = "Consolas"
        OutputSheet.Columns(1).ColumnWidth = 140

End Sub

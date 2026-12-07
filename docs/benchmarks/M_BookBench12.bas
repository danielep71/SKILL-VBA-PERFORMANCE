Attribute VB_Name = "M_BookBench12"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench12
'------------------------------------------------------------------------------
' PURPOSE
'   Times the follow-ups of runs A, I and K: Debug.Print with the VBA editor
'   closed, an early-bound Dictionary with its creation timed apart from
'   its release, a whole-column read timed apart from its scan, DoEvents on
'   a QueryPerformanceCounter clock, and a 2-D array grown on its last
'   dimension (measurement run M)
'
' WHY THIS EXISTS
'   Runs A, I and K left these figures out, and the severity of PERF020 and
'   the hints of PERF004, PERF011 and PERF012 wait for them: this module
'   produces them, and checks that every variant of a group computes the
'   same result
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH12_RunAll checks that no other Excel or GitHub runner job is busy,
'   prints a FACTS section, times every group (1 warm-up + 5 measured runs,
'   order alternated) and writes everything to the Immediate window and a
'   new sheet. BENCH12_RunAllForce skips the busy check.
'   BENCH12_RunPrintOnly times group 1 alone, so that the same machine can
'   time it with the editor open and with it closed. Expect 1-3 minutes
'
'   Run BENCH12_RunAll from Excel (Alt+F8) with the VBA editor closed:
'   group 1 measures Debug.Print in that state, and the header says which
'   state it found, when Excel allows the check ("Trust access to the VBA
'   project object model"). Group 1 prints 5,000 lines per run on purpose;
'   read the results on the sheet
'
'   It works only on one scratch sheet named BENCH12_COL, deleted at the
'   end
'
'   Groups:
'     - 1: a loop with Debug.Print, a constant guard, conditional
'       compilation, a print every 1,000 passes, the status bar (the
'       statements of run K, group 5)
'     - 2: a Dictionary created on every pass, early and late bound,
'       against one reused
'     - 3: 10,000 objects created and kept, their release not timed
'     - 4: the same 10,000 objects released, their creation not timed
'     - 5: Range("A:A").Value2 read alone, against the used block and
'       against the read plus the scan of run I
'     - 6: DoEvents in a loop: never, every pass, every 1,000 passes, every
'       0.1 s by Timer and every 0.1 s by QueryPerformanceCounter
'     - 7-8: keep 2 of every 3 of 10,000 and 100,000 values in a 2-D array
'       that grows on its last dimension: ReDim Preserve per item,
'       doubling, sized to the input
'
'   Before every timed run an untimed step frees what the last run built,
'   or builds what group 4 releases; after it, an untimed step computes a
'   checksum. Every run, warm-up included, is compared with the warm-up
'   result of the first variant: a variant that differs in any run is
'   reported as DIFFERENT, with the first differing value
'
' ERROR POLICY
'   BENCH12_Run reports a runtime error as an ERROR line, then deletes the
'   scratch sheet, clears the status bar, restores the application settings
'   and writes the result sheet. The pre-flight returns -1 for a WMI query
'   that fails; the VBA editor check reports "unknown" when it is not
'   allowed. Cleanup and the result sheet are best-effort
'
' DEPENDENCIES
'   Excel object model; a reference to Microsoft Scripting Runtime (Tools >
'   References), for the early-bound Scripting.Dictionary of groups 2-4;
'   kernel32 QueryPerformanceCounter and QueryPerformanceFrequency; WMI
'   (winmgmts) for the pre-flight; the VBE object model for the editor
'   check
'
' NOTES
'   Import M_BookBench12.bas into an empty macro-enabled workbook, add the
'   reference to Microsoft Scripting Runtime, save, close the VBA editor,
'   then run BENCH12_RunAll (Alt+F8). Without the reference the module
'   does not compile
'
'   The timings of this module are published in docs/RECOMMENDATIONS.md
'   (run M): a change to what a timed variant executes invalidates them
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
' GROUP 1 SWITCHES
'------------------------------------------------------------------------------
    #Const BENCH12_TRACE = False                        'Group 1, variant 4
    Private Const BENCH12_DEBUG     As Boolean = False  'Group 1, variant 3

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Sizes of the groups
    Private Const PRINT_N       As Long = 5000      'Passes of group 1
    Private Const OBJ_N         As Long = 10000     'Passes or objects of groups 2-4
    Private Const COL_ROWS      As Long = 10000     'Values on the sheet of group 5
    Private Const YIELD_N       As Long = 20000     'Passes of group 6
    Private Const GROW_S        As Long = 10000     'Values of group 7
    Private Const GROW_L        As Long = 100000    'Values of group 8
    Private Const FIRST_CAP     As Long = 16        'Starting size of the doubling variant

    'Harness
    Private Const RUNS          As Long = 5     'Measured runs per variant, after the warm-up
    Private Const GROUPS        As Long = 8     'Number of groups
    Private Const MAX_VARIANTS  As Long = 6     'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Description of every group, filled by DefineGroup
    Private m_Name(1 To GROUPS)                         As String   'Title of each group
    Private m_N(1 To GROUPS)                            As Long     'Size printed as n= for each group
    Private m_Ops(1 To GROUPS)                          As Double   'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                        As Long     'Number of variants of each group
    Private m_Compare(1 To GROUPS)                      As Boolean  'True: every variant must match the first
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS)     As String   'Label of each variant

    'Data of the groups
    Private m_Objs()    As Object       'Groups 3-4, the objects created or released
    Private m_WsCol     As Worksheet    'Group 5, the scratch sheet
    Private m_Block     As Variant      'Group 5, the values read
    Private m_Src()     As Long         'Groups 7-8, input values
    Private m_Out2()    As Long         'Groups 7-8, the grown 2-D array
    Private m_Lines     As Collection   'Every printed line, for the result sheet


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH12_RunAll()

'
'------------------------------------------------------------------------------
'                   RUN THE BENCHMARK IF THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run M when the pre-flight finds the machine idle
'
' WHY THIS EXISTS
'   Entry point for Alt+F8: the harness itself is Private
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH12_Run with Force = False and every group: on a busy
'   machine the run stops after the pre-flight line
'
' ERROR POLICY
'   None raised: BENCH12_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH12_Run
'
' NOTES
'   BENCH12_RunAllForce runs even on a busy machine
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run every group with the busy check
        BENCH12_Run False, 1, GROUPS

End Sub

Public Sub BENCH12_RunAllForce()

'
'------------------------------------------------------------------------------
'                RUN THE BENCHMARK EVEN IF THE MACHINE IS BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run M without stopping on a busy pre-flight
'
' WHY THIS EXISTS
'   Lets a run go ahead when another Excel, a runner job or the CPU load
'   cannot be avoided; the output then says the results may be noisy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH12_Run with Force = True and every group
'
' ERROR POLICY
'   None raised: BENCH12_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH12_Run
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run every group without the busy check
        BENCH12_Run True, 1, GROUPS

End Sub

Public Sub BENCH12_RunPrintOnly()

'
'------------------------------------------------------------------------------
'                         TIME GROUP 1 (OUTPUT) ALONE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs group 1 alone, with the busy check
'
' WHY THIS EXISTS
'   The cost of Debug.Print depends on the state of the VBA editor: after
'   BENCH12_RunAll with the editor closed, this entry point times the same
'   loops with the editor and its Immediate window open, on the same
'   machine, in about 20-60 seconds
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH12_Run with Force = False, from group 1 to group 1
'
' ERROR POLICY
'   None raised: BENCH12_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH12_Run
'
' NOTES
'   Run it from the Immediate window (BENCH12_RunPrintOnly, Enter) or with
'   the cursor inside it and F5, so that the editor is open
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run group 1 with the busy check
        BENCH12_Run False, 1, 1

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HARNESS
'
'------------------------------------------------------------------------------
'

Private Sub BENCH12_Run( _
    ByVal Force As Boolean, _
    ByVal FirstGroup As Long, _
    ByVal LastGroup As Long)

'
'------------------------------------------------------------------------------
'                          RUN THE GROUPS AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight, the FACTS section and the timed groups from
'   FirstGroup to LastGroup, then prints and stores the results
'
' WHY THIS EXISTS
'   One harness for every entry point, so that every group is timed,
'   checked and reported the same way
'
' INPUTS
'   Force
'     True to run even when the pre-flight finds the machine busy
'
'   FirstGroup
'     The first group to time, 1 to GROUPS
'
'   LastGroup
'     The last group to time, FirstGroup to GROUPS
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - saves ScreenUpdating, EnableEvents and Calculation
'   - prints the Excel version and the state of the VBA editor, and runs
'     the pre-flight; stops there when the machine is busy and Force is
'     False
'   - turns screen updating and events off and calculation to manual,
'     builds the data and the scratch sheet and prints FACTS
'   - per group: one warm-up run of every variant, whose checksums are the
'     reference; then RUNS measured runs in alternating order, each one
'     prepared and checked outside the timed span; then a last Prepare
'     that frees what the group built, and one table row per variant with
'     the median, ns per operation, the ratio to the fastest, the spread
'     and the result
'   - at the end deletes the scratch sheet, clears the status bar,
'     restores the three settings and writes every line to a new sheet
'
' ERROR POLICY
'   A runtime error prints an ERROR line and resumes at the cleanup, so
'   the settings are restored and the result sheet written in every case
'
' DEPENDENCIES
'   VbeState, Preflight, Setup, Facts, Prepare, RunCase, Verify, Median,
'   MinOf, MaxOf, Bitness, Pad, PadL, Say, CleanupAll, WriteSheet,
'   QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   Only the call to RunCase sits between the two counter reads. The
'   harness is the one of run K (M_BookBench10), with Prepare told which
'   variant follows and a range of groups
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench12.BENCH12_Run"

    Dim SavedScreenUpdating     As Boolean      'ScreenUpdating on entry
    Dim SavedEnableEvents       As Boolean      'EnableEvents on entry
    Dim SavedCalculation        As Long         'Calculation mode on entry
    Dim GroupIndex              As Long         'Current group
    Dim VariantIndex            As Long         'Current variant
    Dim RunIndex                As Long         'Current measured run
    Dim OrderIndex              As Long         'Position in the alternated order
    Dim CounterFrequency        As Currency     'Counter ticks per second
    Dim StartTicks              As Currency     'Counter before the timed call
    Dim EndTicks                As Currency     'Counter after the timed call
    Dim RunSeconds()            As Double       'Seconds per variant and run
    Dim WarmUpChecks()          As Double       'Checksum of each warm-up run
    Dim MedianSeconds()         As Double       'Median seconds per variant
    Dim RunOutcome              As Double       'Value returned by the timed call
    Dim IsDifferent()           As Boolean      'True once a variant differed
    Dim FirstBadValue()         As Double       'First differing checksum per variant
    Dim RunCheck                As Double       'Checksum of the current run
    Dim ExpectedCheck           As Double       'Checksum the current run must match
    Dim FastestMedian           As Double       'Lowest median of the group
    Dim SpreadPercent           As Double       'Spread of the runs, % of the median
    Dim ResultLine              As String       'One printed table row
    Dim ResultText              As String       'Result column of the row

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the application settings to restore at the end
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Report any error, then clean up
        On Error GoTo Fail

'------------------------------------------------------------------------------
' RUN THE PRE-FLIGHT
'------------------------------------------------------------------------------
    'Start the output with the date, the Excel version and the VBA editor
        Set m_Lines = New Collection
        Say "M_BookBench12  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  groups " & _
            FirstGroup & "-" & LastGroup
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
        Say "VBA editor: " & VbeState()
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' SET UP THE RUN
'------------------------------------------------------------------------------
    'Screen off, events off, calculation manual for the whole run
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the data, print FACTS and read the counter frequency
        Setup
        Facts
        QueryPerformanceFrequency CounterFrequency

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time, check and print one group at a time
        For GroupIndex = FirstGroup To LastGroup
            ReDim RunSeconds(1 To m_Count(GroupIndex), 1 To RUNS)
            ReDim WarmUpChecks(1 To m_Count(GroupIndex))
            ReDim MedianSeconds(1 To m_Count(GroupIndex))
            ReDim IsDifferent(1 To m_Count(GroupIndex))
            ReDim FirstBadValue(1 To m_Count(GroupIndex))
            'Warm-up: its results are the reference for every later run
            For VariantIndex = 1 To m_Count(GroupIndex)
                Prepare GroupIndex, VariantIndex
                WarmUpChecks(VariantIndex) = Verify(GroupIndex, RunCase(GroupIndex, VariantIndex))
            Next VariantIndex
            If m_Compare(GroupIndex) Then
                For VariantIndex = 2 To m_Count(GroupIndex)
                    If WarmUpChecks(VariantIndex) <> WarmUpChecks(1) Then
                        IsDifferent(VariantIndex) = True
                        FirstBadValue(VariantIndex) = WarmUpChecks(VariantIndex)
                    End If
                Next VariantIndex
            End If
            'Measured runs, in forward then reverse order of the variants
            For RunIndex = 1 To RUNS
                For OrderIndex = 1 To m_Count(GroupIndex)
                    If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex Else _
                        VariantIndex = m_Count(GroupIndex) + 1 - OrderIndex
                    Prepare GroupIndex, VariantIndex
                    QueryPerformanceCounter StartTicks
                    RunOutcome = RunCase(GroupIndex, VariantIndex)
                    QueryPerformanceCounter EndTicks
                    RunSeconds(VariantIndex, RunIndex) = (EndTicks - StartTicks) / CounterFrequency
                    'Every timed run is checked; the first difference is kept
                    RunCheck = Verify(GroupIndex, RunOutcome)
                    If m_Compare(GroupIndex) Then ExpectedCheck = WarmUpChecks(1) Else _
                        ExpectedCheck = WarmUpChecks(VariantIndex)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantIndex) Then
                        IsDifferent(VariantIndex) = True
                        FirstBadValue(VariantIndex) = RunCheck
                    End If
                Next OrderIndex
            Next RunIndex
            'Free what the last run built
            Prepare GroupIndex, 0

            'Median of every variant and the fastest median
            FastestMedian = 0
            For VariantIndex = 1 To m_Count(GroupIndex)
                MedianSeconds(VariantIndex) = Median(RunSeconds, VariantIndex)
                If FastestMedian = 0 Or MedianSeconds(VariantIndex) < FastestMedian Then _
                    FastestMedian = MedianSeconds(VariantIndex)
            Next VariantIndex

            'Title and column heads of the group
            Say vbNullString
            Say "G" & GroupIndex & "  " & m_Name(GroupIndex) & "  (n=" & _
                Format$(m_N(GroupIndex), "#,##0") & ")"
            Say "    " & Pad("variant", 58) & PadL("median ms", 11) & PadL("ns/op", 13) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            'One row per variant
            For VariantIndex = 1 To m_Count(GroupIndex)
                SpreadPercent = (MaxOf(RunSeconds, VariantIndex) - MinOf(RunSeconds, VariantIndex)) / _
                    MedianSeconds(VariantIndex) * 100
                If m_Compare(GroupIndex) Then
                    If IsDifferent(VariantIndex) Then ResultText = "DIFFERENT " & _
                        FirstBadValue(VariantIndex) & " vs " & WarmUpChecks(1) Else ResultText = "same"
                ElseIf IsDifferent(VariantIndex) Then
                    ResultText = "UNSTABLE " & FirstBadValue(VariantIndex) & " vs " & _
                        WarmUpChecks(VariantIndex)
                Else
                    ResultText = "checksum " & WarmUpChecks(VariantIndex)
                End If
                ResultLine = "    " & Pad(m_Label(GroupIndex, VariantIndex), 58) & _
                    PadL(Format$(MedianSeconds(VariantIndex) * 1000, "0.000"), 11) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / m_Ops(GroupIndex) * 1000000000#, "0.0"), 13) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / FastestMedian, "0.00"), 11) & _
                    PadL(Format$(SpreadPercent, "0"), 10) & "  " & ResultText
                Say ResultLine
            Next VariantIndex
        Next GroupIndex

'------------------------------------------------------------------------------
' PRINT THE LEGEND
'------------------------------------------------------------------------------
    'Explain the spread column
        Say vbNullString
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Delete the scratch sheet, clear the status bar, restore the settings
        CleanupAll
        Application.StatusBar = False
        Application.Calculation = SavedCalculation
        Application.EnableEvents = SavedEnableEvents
        Application.ScreenUpdating = SavedScreenUpdating
    'Store every printed line on a new sheet
        WriteSheet
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report the error, then clean up
        Say "ERROR " & Err.Number & ": " & Err.Description
        Resume Finish

End Sub

Private Function VbeState() As String

'
'------------------------------------------------------------------------------
'                        DESCRIBE THE VBA EDITOR STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Says whether the VBA editor and its Immediate window are open
'
' WHY THIS EXISTS
'   The cost of Debug.Print in group 1 depends on it, so the result header
'   records it
'
' INPUTS
'   None
'
' RETURNS
'   "open" or "closed" for the editor, then "Immediate window open",
'   "closed" or "not found"; or "unknown (...)" when Excel does not allow
'   access to the VBA project object model
'
' BEHAVIOR
'   Looks for the window of type 5 (vbext_wt_Immediate) among the editor
'   windows, then reads whether the main editor window is visible
'
' ERROR POLICY
'   Any error, such as access to the VBA project not trusted, returns the
'   "unknown" text; nothing is raised
'
' DEPENDENCIES
'   Application.VBE (VBE object model, late bound)
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.VbeState"

    Dim EditorWindow    As Object   'One window of the VBA editor
    Dim ImmediateState  As String   'State of the Immediate window

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report unknown on any error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' FIND THE IMMEDIATE WINDOW
'------------------------------------------------------------------------------
    'Look for the Immediate window among the editor windows
        ImmediateState = "not found"
        For Each EditorWindow In Application.VBE.Windows
            'Type 5 is vbext_wt_Immediate
            If EditorWindow.Type = 5 Then
                If EditorWindow.Visible Then ImmediateState = "open" Else ImmediateState = "closed"
            End If
        Next EditorWindow

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The editor state, then the Immediate window state
        If Application.VBE.MainWindow.Visible Then
            VbeState = "open, Immediate window " & ImmediateState
        Else
            VbeState = "closed, Immediate window " & ImmediateState
        End If

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Function

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'The editor cannot be read
        VbeState = "unknown (trust access to the VBA project object model is off)"

End Function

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
'   Prints the behaviour that run M relies on: the step of the VBA Timer
'   against the counter frequency, the day boundary of Timer, the size of
'   a whole-column read, and the type names of an early-bound and a
'   late-bound Dictionary
'
' WHY THIS EXISTS
'   Group 6 replaces Timer with QueryPerformanceCounter, and group 5 reads
'   a whole column: these lines record why and how much
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - waits for Timer to change twice and prints the step between the two
'     changes, and the counter frequency
'   - prints the largest value Timer can reach before it restarts at
'     midnight
'   - reads Range("A:A").Value2 of the scratch sheet once and prints its
'     row count
'   - prints TypeName of a New Scripting.Dictionary and of
'     CreateObject("Scripting.Dictionary")
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   Say, QueryPerformanceFrequency, m_WsCol, Scripting.Dictionary
'
' NOTES
'   The Timer step loop ends within one step of the clock, a few ms at most
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.Facts"

    Dim FirstTick       As Single                   'Timer value at the first change
    Dim SecondTick      As Single                   'Timer value at the second change
    Dim StartValue      As Single                   'Timer value before the first change
    Dim CounterRate     As Currency                 'Counter ticks per second, / 10,000
    Dim ColumnValues    As Variant                  'Range("A:A").Value2
    Dim EarlyDict       As Scripting.Dictionary     'Early bound
    Dim LateDict        As Object                   'Late bound

'------------------------------------------------------------------------------
' PRINT THE FACTS
'------------------------------------------------------------------------------
    'Heading
        Say vbNullString
        Say "FACTS"
    'The step of Timer: wait for two changes, print the second interval
        StartValue = Timer
        Do
            FirstTick = Timer
        Loop While FirstTick = StartValue
        Do
            SecondTick = Timer
        Loop While SecondTick = FirstTick
        QueryPerformanceFrequency CounterRate
        Say "  Timer step " & Format$((SecondTick - FirstTick) * 1000, "0.000") & _
            " ms; QueryPerformanceFrequency " & Format$(CounterRate * 10000@, "#,##0") & _
            " ticks per second"
    'Timer restarts at midnight
        Say "  Timer counts seconds since midnight: at most 86,400, then 0 again; " & _
            "a deadline set as Timer + 0.1 just before midnight is reached only the next day"
    'The size of a whole-column read
        ColumnValues = m_WsCol.Range("A:A").Value2
        Say "  Range(""A:A"").Value2 with " & Format$(COL_ROWS, "#,##0") & " values -> " & _
            Format$(UBound(ColumnValues, 1), "#,##0") & " rows"
        ColumnValues = Empty
    'Early and late binding create the same object
        Set EarlyDict = New Scripting.Dictionary
        Set LateDict = CreateObject("Scripting.Dictionary")
        Say "  TypeName(New Scripting.Dictionary) = " & TypeName(EarlyDict) & _
            "; TypeName(CreateObject(""Scripting.Dictionary"")) = " & TypeName(LateDict)

End Sub

Private Function Preflight(ByVal Force As Boolean) As Boolean

'
'------------------------------------------------------------------------------
'                        CHECK THAT THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Decides whether the run may go ahead, from the other Excel instances,
'   the GitHub runner jobs and the CPU load
'
' WHY THIS EXISTS
'   Timings taken while another process is busy are noisy; the run stops
'   rather than publish them, unless forced
'
' INPUTS
'   Force
'     True to go ahead on a busy machine
'
' RETURNS
'   True when the machine is idle or Force is True; False otherwise
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load,
'   prints one pre-flight line, then:
'     - busy when more than one Excel, any runner job, an average CPU load
'       above 10% or a peak above 30%
'     - prints why when busy, and whether the run goes ahead
'
' ERROR POLICY
'   None of its own: ProcessCount and CpuLoad return -1 when WMI fails
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
'
' NOTES
'   Takes about 6 seconds: CpuLoad waits one second per sample
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.Preflight"

    Dim ExcelCount      As Long     'EXCEL.EXE processes
    Dim RunnerCount     As Long     'Runner.Worker.exe processes
    Dim CpuAverage      As Double   'Average CPU load, %
    Dim CpuPeak         As Double   'Highest CPU load, %
    Dim BusyReasons     As String   'Why the machine is busy

'------------------------------------------------------------------------------
' MEASURE
'------------------------------------------------------------------------------
    'Count the processes and sample the CPU load
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
        CpuLoad CpuAverage, CpuPeak
    'Print what was found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuPeak, "0") & "%"

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'Collect every reason to wait
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuPeak > 30 Then BusyReasons = BusyReasons & " CPU is busy;"
    'Go ahead when idle or forced
        If Len(BusyReasons) = 0 Then
            Preflight = True
        ElseIf Force Then
            Say "Busy:" & BusyReasons & " running anyway (forced). Results may be noisy."
            Preflight = True
        Else
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH12_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the running processes with one executable name, through WMI
'
' INPUTS
'   ExeName
'     The executable name, for example EXCEL.EXE
'
' RETURNS
'   The number of processes, or -1 when the WMI query fails
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WmiService  As Object   'WMI service, late bound
    Dim Processes   As Object   'Processes found

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 on any WMI error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' QUERY
'------------------------------------------------------------------------------
    'Query the processes by name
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
'   its peak
'
' WHY THIS EXISTS
'   The pre-flight refuses to time on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load of the samples kept, in %
'
'   MaxOut
'     Receives the highest load of the samples kept, in %
'
' RETURNS
'   Nothing; the results are written to AvgOut and MaxOut
'
' BEHAVIOR
'   Reads Win32_PerfFormattedData_PerfOS_Processor for _Total six times, one
'   second apart; the first sample is dropped and the five others make the
'   average and the peak
'
' ERROR POLICY
'   On any WMI error both outputs are set to -1 and no error is raised
'
' DEPENDENCIES
'   WMI (winmgmts), Application.Wait
'
' NOTES
'   MaxOut is compared with each sample as passed in, so callers pass a
'   variable that starts at 0
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.CpuLoad"

    Dim WmiService      As Object   'WMI service, late bound
    Dim Samples         As Object   'Result of one query
    Dim Sample          As Object   'One row of the result
    Dim SampleIndex     As Long     'Sample number, 1 to 6
    Dim LoadSum         As Double   'Sum of the samples kept
    Dim SampleCount     As Long     'Number of samples kept
    Dim LoadPercent     As Double   'Load of the last sample, %

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 on any WMI error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE
'------------------------------------------------------------------------------
    'Six samples one second apart; the first is dropped
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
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
    'Average of the samples kept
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
'                        BUILD THE DATA AND THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the input data of every group, the scratch sheet of group 5 and
'   the description of every group
'
' WHY THIS EXISTS
'   Every group needs its data in place before the first timed run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - group 5: the values 1 to COL_ROWS in A1:A10000 of BENCH12_COL
'   - groups 7-8: values 0-100,002 in a scattered order, as run K; 2 of
'     every 3 are kept
'   - defines the eight groups with their variant labels
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   DeleteSheet, AddSheet, DefineGroup
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.Setup"

    Dim ItemIndex       As Long     'Current item
    Dim ColumnValues()  As Variant  'Column written to the sheet

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'Group 5: the values 1 to COL_ROWS in column A of the scratch sheet
        DeleteSheet "BENCH12_COL"
        Set m_WsCol = AddSheet("BENCH12_COL")
        ReDim ColumnValues(1 To COL_ROWS, 1 To 1)
        For ItemIndex = 1 To COL_ROWS
            ColumnValues(ItemIndex, 1) = ItemIndex
        Next ItemIndex
        m_WsCol.Range("A1").Resize(COL_ROWS, 1).Value2 = ColumnValues
    'Groups 7-8: values 0-100,002 in a scattered order; 2 of every 3 are kept
        ReDim m_Src(1 To GROW_L)
        For ItemIndex = 1 To GROW_L
            m_Src(ItemIndex) = (ItemIndex * 7919&) Mod 100003
        Next ItemIndex

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Group 1: output in a loop, the statements of run K, group 5
        DefineGroup 1, Format$(PRINT_N, "#,##0") & " passes of s = s + Sqr(i)", PRINT_N, PRINT_N, True, _
            Array("no output", _
                  "Debug.Print i every pass", _
                  "If BENCH12_DEBUG Then Debug.Print i (Const False)", _
                  "#If BENCH12_TRACE Then Debug.Print i (#Const False)", _
                  "Debug.Print i every 1,000 passes", _
                  "Application.StatusBar = ""Row "" & i every pass")
    'Group 2: a Dictionary on every pass
        DefineGroup 2, Format$(OBJ_N, "#,##0") & " passes that each add and read one key", OBJ_N, OBJ_N, True, _
            Array("CreateObject(""Scripting.Dictionary"") every pass", _
                  "New Scripting.Dictionary every pass (early bound)", _
                  "one late-bound Dictionary, RemoveAll every pass", _
                  "one early-bound Dictionary, RemoveAll every pass")
    'Groups 3-4: creation and release timed apart
        DefineGroup 3, "create " & Format$(OBJ_N, "#,##0") & " objects, kept in an array (release not timed)", _
            OBJ_N, OBJ_N, True, _
            Array("New Scripting.Dictionary (early bound)", _
                  "CreateObject(""Scripting.Dictionary"")", _
                  "New Collection")
        DefineGroup 4, "release " & Format$(OBJ_N, "#,##0") & " objects, Set = Nothing (creation not timed)", _
            OBJ_N, OBJ_N, True, _
            Array("Dictionaries created with New", _
                  "Dictionaries created with CreateObject", _
                  "Collections")
    'Group 5: a whole column read alone
        DefineGroup 5, "read " & Format$(COL_ROWS, "#,##0") & " values of column A", COL_ROWS, COL_ROWS, True, _
            Array("used block A1:A10000 (End(xlUp)), read only", _
                  "Range(""A:A"").Value2, read only", _
                  "Range(""A:A"").Value2, read and scan every row (run I)")
    'Group 6: DoEvents in a loop
        DefineGroup 6, Format$(YIELD_N, "#,##0") & " passes of s = s + i", YIELD_N, YIELD_N, True, _
            Array("no DoEvents", _
                  "DoEvents every pass", _
                  "DoEvents if i Mod 1000 = 0", _
                  "DoEvents every 0.1 s (Timer)", _
                  "DoEvents every 0.1 s (QueryPerformanceCounter)")
    'Groups 7-8: a 2-D array that grows on its last dimension
        DefineGroup 7, "keep 2 of every 3 of " & Format$(GROW_S, "#,##0") & _
            " values in a 2 x n array that grows", GROW_S, GROW_S, True, _
            Array("ReDim Preserve per kept item", _
                  "grow by doubling, one trim at the end", _
                  "size to the input, one trim at the end")
        DefineGroup 8, "keep 2 of every 3 of " & Format$(GROW_L, "#,##0") & _
            " values in a 2 x n array that grows", GROW_L, GROW_L, True, _
            Array("ReDim Preserve per kept item", _
                  "grow by doubling, one trim at the end", _
                  "size to the input, one trim at the end")

End Sub

Private Function AddSheet(ByVal SheetName As String) As Worksheet

'
'------------------------------------------------------------------------------
'                             ADD A SCRATCH SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a sheet after the last one of this workbook and names it
'
' INPUTS
'   SheetName
'     The name to give the new sheet
'
' RETURNS
'   The new sheet
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim NewSheet    As Worksheet    'Sheet just added

'------------------------------------------------------------------------------
' ADD THE SHEET
'------------------------------------------------------------------------------
    'Add it last and name it
        Set NewSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        NewSheet.Name = SheetName

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the new sheet
        Set AddSheet = NewSheet

End Function

Private Sub DeleteSheet(ByVal SheetName As String)

'
'------------------------------------------------------------------------------
'                            DELETE A SCRATCH SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes a sheet of this workbook without a prompt, if it exists
'
' INPUTS
'   SheetName
'     The name of the sheet to delete
'
' NOTES
'   A missing sheet is not an error
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TargetSheet     As Worksheet    'Sheet to delete, Nothing if missing

'------------------------------------------------------------------------------
' FIND THE SHEET
'------------------------------------------------------------------------------
    'Look the sheet up, ignoring a missing one
        On Error Resume Next
        Set TargetSheet = ThisWorkbook.Worksheets(SheetName)
        On Error GoTo 0
    'Nothing to do when it does not exist
        If TargetSheet Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' DELETE THE SHEET
'------------------------------------------------------------------------------
    'Delete it without the confirmation prompt
        Application.DisplayAlerts = False
        TargetSheet.Delete
        Application.DisplayAlerts = True

End Sub

Private Sub CleanupAll()

'
'------------------------------------------------------------------------------
'                  DELETE THE SCRATCH SHEET AND FREE THE DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the scratch sheet, releases the objects and frees the
'   module-level data
'
' WHY THIS EXISTS
'   The run must leave the workbook as it found it, apart from the result
'   sheet
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes BENCH12_COL, releases the sheet and the objects of groups 3-4,
'   erases the arrays
'
' ERROR POLICY
'   Best-effort: every error is ignored
'
' DEPENDENCIES
'   DeleteSheet
'
' NOTES
'   Called from the exit path of BENCH12_Run, after an error too
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' DELETE THE SCRATCH SHEET
'------------------------------------------------------------------------------
    'Delete the sheet of group 5 and release it
        DeleteSheet "BENCH12_COL"
        Set m_WsCol = Nothing

'------------------------------------------------------------------------------
' FREE THE DATA
'------------------------------------------------------------------------------
    'Release the objects, erase the arrays
        Erase m_Objs
        m_Block = Empty
        Erase m_Src
        Erase m_Out2

'------------------------------------------------------------------------------
' RESTORE ERROR HANDLING
'------------------------------------------------------------------------------
    'Restore normal error handling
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
'                              DESCRIBE ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the title, size, operation count, compare mode and variant
'   labels of one group
'
' INPUTS
'   g
'     The group number, 1 to GROUPS
'
'   GroupName
'     The title printed above the group
'
'   n
'     The size printed as n=
'
'   Ops
'     The operations per run, for the ns/op column
'
'   DoCompare
'     True when every variant must give the result of the first
'
'   Labels
'     An array of variant labels; its length sets the number of variants
'
' NOTES
'   Labels is passed ByVal As Variant: the checker reports PERF025 here
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LabelIndex  As Long     'Variant whose label is stored

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Title, size, operations and compare mode
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
        m_Compare(g) = DoCompare
    'One label per variant
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelIndex = 1 To m_Count(g)
            m_Label(g, LabelIndex) = Labels(LBound(Labels) + LabelIndex - 1)
        Next LabelIndex

End Sub

Private Sub Prepare(ByVal g As Long, ByVal v As Long)

'
'------------------------------------------------------------------------------
'                    RESET THE STATE BEFORE ONE TIMED RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: frees what the last run built and, for group 4, builds the
'   objects the next run releases
'
' WHY THIS EXISTS
'   Every run starts from the same state, and groups 3 and 4 time the
'   creation and the release of the same objects apart
'
' INPUTS
'   g
'     The group of the next run
'
'   v
'     The variant of the next run; 0 after the last run of the group, to
'     free only
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - group 1 clears the status bar
'   - group 3 erases the objects and sizes an empty array of OBJ_N
'   - group 4 erases the objects and, for v 1 to 3, creates OBJ_N
'     Dictionaries with New, with CreateObject, or Collections
'   - group 5 frees the values read
'   - groups 7-8 erase the grown array
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   m_Objs, m_Block, m_Out2, Scripting.Dictionary
'
' NOTES
'   Groups 2 and 6 keep nothing between runs
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.Prepare"

    Dim ItemIndex       As Long     'Current object

'------------------------------------------------------------------------------
' RESET
'------------------------------------------------------------------------------
    'Free the output of the group, build what group 4 releases
        Select Case g
            Case 1
                Application.StatusBar = False
            Case 3
                Erase m_Objs
                If v > 0 Then ReDim m_Objs(1 To OBJ_N)
            Case 4
                Erase m_Objs
                If v > 0 Then
                    ReDim m_Objs(1 To OBJ_N)
                    For ItemIndex = 1 To OBJ_N
                        Select Case v
                            Case 1
                                Set m_Objs(ItemIndex) = New Scripting.Dictionary
                            Case 2
                                Set m_Objs(ItemIndex) = CreateObject("Scripting.Dictionary")
                            Case Else
                                Set m_Objs(ItemIndex) = New Collection
                        End Select
                    Next ItemIndex
                End If
            Case 5
                m_Block = Empty
            Case 7, 8
                Erase m_Out2
            Case Else
                'Groups 2 and 6 keep nothing between runs
        End Select

End Sub

Private Function Verify(ByVal g As Long, ByVal RunResult As Double) As Double

'
'------------------------------------------------------------------------------
'                             CHECKSUM A TIMED RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: a checksum of what the timed run produced
'
' WHY THIS EXISTS
'   Every run is compared with the warm-up of the first variant, so a
'   faster form that builds something else is reported
'
' INPUTS
'   g
'     The group of the run
'
'   RunResult
'     The value the timed function returned
'
' RETURNS
'   - group 3: RunResult plus 1E6 times the objects that exist
'   - group 4: RunResult plus 1E6 times the objects still alive
'   - group 5: the sum of the values read
'   - groups 7-8: the sum of both rows of the grown array plus its upper
'     bound times 1E12, so a missing trim is reported as DIFFERENT
'   - other groups: RunResult
'
' BEHAVIOR
'   Counts the objects, sums the values or the array the group built, or
'   passes RunResult through
'
' ERROR POLICY
'   None of its own: an array that was not built raises error 9 to the
'   caller's handler
'
' DEPENDENCIES
'   m_Objs, m_Block, m_Out2
'
' NOTES
'   Group 4 expects 0 objects alive: any object left counts 1E6
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.Verify"

    Dim ItemIndex       As Long     'Current item
    Dim ItemSum         As Double   'Sum or count of the items

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count, sum, or pass the result through
        Select Case g
            Case 3, 4
                For ItemIndex = 1 To OBJ_N
                    If Not m_Objs(ItemIndex) Is Nothing Then ItemSum = ItemSum + 1
                Next ItemIndex
                Verify = RunResult + ItemSum * 1000000#
            Case 5
                For ItemIndex = 1 To UBound(m_Block, 1)
                    If Not IsEmpty(m_Block(ItemIndex, 1)) Then ItemSum = ItemSum + m_Block(ItemIndex, 1)
                Next ItemIndex
                Verify = ItemSum
            Case 7, 8
                For ItemIndex = 1 To UBound(m_Out2, 2)
                    ItemSum = ItemSum + m_Out2(1, ItemIndex) + m_Out2(2, ItemIndex)
                Next ItemIndex
                Verify = ItemSum + CDbl(UBound(m_Out2, 2)) * 1000000000000#
            Case Else
                Verify = RunResult
        End Select

End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                               RUN ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one variant of one group: the call that is timed
'
' WHY THIS EXISTS
'   One dispatch point keeps the timed span the same for every group
'
' INPUTS
'   g
'     The group, 1 to 8
'
'   v
'     The variant of the group
'
' RETURNS
'   The value the group function returns
'
' BEHAVIOR
'   Calls the function of the group; groups 7-8 pass their size from m_N
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   G1_Print, G2_Dict, G3_Create, G4_Release, G5_Column, G6_DoEvents,
'   G_Grow2D
'
' NOTES
'   Inside the timed span: no Const PROC_NAME and no Case Else are added
'   here
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Dispatch to the group function
        Select Case g
            Case 1
                RunCase = G1_Print(v)
            Case 2
                RunCase = G2_Dict(v)
            Case 3
                RunCase = G3_Create(v)
            Case 4
                RunCase = G4_Release(v)
            Case 5
                RunCase = G5_Column(v)
            Case 6
                RunCase = G6_DoEvents(v)
            Case 7, 8
                RunCase = G_Grow2D(v, m_N(g))
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                       G1: PERF020, OUTPUT IN A LOOP
'
'------------------------------------------------------------------------------
'

Private Function G1_Print(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         SUM SQUARE ROOTS WITH OUTPUT
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums Sqr(i) over PRINT_N passes with one form of output per pass
'
' WHY THIS EXISTS
'   Measures PERF020 (Debug.Print and the status bar inside a loop) with
'   the VBA editor closed; run K timed the same statements with it open
'
' INPUTS
'   v
'     The form:
'       - 1: no output
'       - 2: Debug.Print i every pass
'       - 3: If BENCH12_DEBUG Then Debug.Print i (Const False)
'       - 4: #If BENCH12_TRACE Then Debug.Print i (#Const False)
'       - 5: Debug.Print i every 1,000 passes
'       - 6: Application.StatusBar = "Row " & i every pass
'
' RETURNS
'   The sum of Sqr(i) for i = 1 To PRINT_N
'
' BEHAVIOR
'   Runs the loop of the variant; variants 2 and 5 print to the Immediate
'   window, variant 6 writes the status bar
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   BENCH12_DEBUG, BENCH12_TRACE
'
' NOTES
'   Timed code: the statements of run K, group 5 (M_BookBench10.G5_Print),
'   with the switches renamed. No Const PROC_NAME and no Case Else are
'   added here. Prepare clears the status bar before every run
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex   As Long     'Current pass
    Dim RootSum     As Double   'Sum of the square roots

'------------------------------------------------------------------------------
' SUM AND PRINT
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                Next PassIndex
            Case 2
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                    Debug.Print PassIndex
                Next PassIndex
            Case 3
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                    If BENCH12_DEBUG Then Debug.Print PassIndex
                Next PassIndex
            Case 4
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                #If BENCH12_TRACE Then
                    Debug.Print PassIndex
                #End If
                Next PassIndex
            Case 5
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                    If PassIndex Mod 1000 = 0 Then Debug.Print PassIndex
                Next PassIndex
            Case 6
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                    Application.StatusBar = "Row " & PassIndex
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the square roots
        G1_Print = RootSum

End Function

'
'------------------------------------------------------------------------------
'
'             G2-G4: PERF011, EARLY AND LATE BOUND, CREATE AND RELEASE
'
'------------------------------------------------------------------------------
'

Private Function G2_Dict(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                      USE A DICTIONARY ON EVERY PASS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: OBJ_N passes that each add one key to a Dictionary and read it
'   back, with a Dictionary created on every pass or one reused
'
' WHY THIS EXISTS
'   Run K timed CreateObject on every pass; this group adds New with a
'   reference, so that PERF011 can say whether early binding changes the
'   cost of an object per pass
'
' INPUTS
'   v
'     The form:
'       - 1: CreateObject("Scripting.Dictionary") every pass (run K)
'       - 2: New Scripting.Dictionary every pass
'       - 3: one late-bound Dictionary, RemoveAll every pass (run K)
'       - 4: one early-bound Dictionary, RemoveAll every pass
'
' RETURNS
'   The sum of the pass numbers, read back through the Dictionary
'
' BEHAVIOR
'   Runs the loop of the variant
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   Scripting.Dictionary (early and late bound)
'
' NOTES
'   Timed code: variants 1 and 3 are the statements of run K, group 10.
'   Creation and release are timed together here; groups 3 and 4 time
'   them apart
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex       As Long                     'Current pass
    Dim PassSum         As Double                   'Sum of the values read back
    Dim LateDict        As Object                   'Late bound
    Dim EarlyDict       As Scripting.Dictionary     'Early bound

'------------------------------------------------------------------------------
' USE THE DICTIONARY
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To OBJ_N
                    Set LateDict = CreateObject("Scripting.Dictionary")
                    LateDict.Add "k", PassIndex
                    PassSum = PassSum + LateDict.Item("k")
                Next PassIndex
            Case 2
                For PassIndex = 1 To OBJ_N
                    Set EarlyDict = New Scripting.Dictionary
                    EarlyDict.Add "k", PassIndex
                    PassSum = PassSum + EarlyDict.Item("k")
                Next PassIndex
            Case 3
                Set LateDict = CreateObject("Scripting.Dictionary")
                For PassIndex = 1 To OBJ_N
                    LateDict.RemoveAll
                    LateDict.Add "k", PassIndex
                    PassSum = PassSum + LateDict.Item("k")
                Next PassIndex
            Case 4
                Set EarlyDict = New Scripting.Dictionary
                For PassIndex = 1 To OBJ_N
                    EarlyDict.RemoveAll
                    EarlyDict.Add "k", PassIndex
                    PassSum = PassSum + EarlyDict.Item("k")
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values read back
        G2_Dict = PassSum

End Function

Private Function G3_Create(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                     CREATE OBJECTS AND KEEP THEM ALIVE
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: creates OBJ_N objects into m_Objs; nothing is released in the
'   timed span
'
' WHY THIS EXISTS
'   Splits the cost of an object per pass into creation (here) and release
'   (group 4)
'
' INPUTS
'   v
'     The form:
'       - 1: New Scripting.Dictionary
'       - 2: CreateObject("Scripting.Dictionary")
'       - 3: New Collection
'
' RETURNS
'   The number of objects created
'
' BEHAVIOR
'   Fills the empty array that Prepare sized
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Objs, Scripting.Dictionary
'
' NOTES
'   Timed code. Prepare erases the objects before the next run, untimed
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ItemIndex   As Long     'Current object

'------------------------------------------------------------------------------
' CREATE
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For ItemIndex = 1 To OBJ_N
                    Set m_Objs(ItemIndex) = New Scripting.Dictionary
                Next ItemIndex
            Case 2
                For ItemIndex = 1 To OBJ_N
                    Set m_Objs(ItemIndex) = CreateObject("Scripting.Dictionary")
                Next ItemIndex
            Case 3
                For ItemIndex = 1 To OBJ_N
                    Set m_Objs(ItemIndex) = New Collection
                Next ItemIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The number of objects created
        G3_Create = OBJ_N

End Function

Private Function G4_Release(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          RELEASE THE OBJECTS BUILT
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: releases the OBJ_N objects Prepare created, one Set = Nothing
'   each
'
' WHY THIS EXISTS
'   The release half of the cost of an object per pass; group 3 times the
'   creation
'
' INPUTS
'   v
'     The form, which only says what Prepare built:
'       - 1: Dictionaries created with New
'       - 2: Dictionaries created with CreateObject
'       - 3: Collections
'
' RETURNS
'   The number of objects released
'
' BEHAVIOR
'   Sets every element of m_Objs to Nothing
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Objs
'
' NOTES
'   Timed code. The loop is the same for every variant; only the objects
'   differ
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ItemIndex   As Long     'Current object

'------------------------------------------------------------------------------
' RELEASE
'------------------------------------------------------------------------------
    'Release every object
        For ItemIndex = 1 To OBJ_N
            Set m_Objs(ItemIndex) = Nothing
        Next ItemIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The number of objects released
        G4_Release = OBJ_N

End Function

'
'------------------------------------------------------------------------------
'
'                       G5: PERF012, A WHOLE COLUMN READ
'
'------------------------------------------------------------------------------
'

Private Function G5_Column(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        READ COLUMN A OF THE SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: reads column A of the scratch sheet into m_Block, as the used
'   block or as Range("A:A"), and for variant 3 sums every row
'
' WHY THIS EXISTS
'   Run I timed the read and the scan together; this group says how much
'   of the cost of a whole column is the read alone
'
' INPUTS
'   v
'     The form:
'       - 1: the used block A1 to the last value (End(xlUp)), read only
'       - 2: Range("A:A").Value2, read only
'       - 3: Range("A:A").Value2, then every row summed (run I, group 10)
'
' RETURNS
'   0 for variants 1-2; the sum of the values for variant 3
'
' BEHAVIOR
'   Reads into m_Block; Verify sums it outside the timed span
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_WsCol, m_Block
'
' NOTES
'   Timed code. Verify sums m_Block for every variant and ignores
'   RunResult. The values read stay in m_Block until Prepare frees them,
'   so their release is not timed
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DataSheet       As Worksheet    'Scratch sheet
    Dim RowNo           As Long         'Current row
    Dim RunningSum      As Double       'Sum of the values

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the block of the variant
        Set DataSheet = m_WsCol
        Select Case v
            Case 1
                m_Block = DataSheet.Range("A1", DataSheet.Cells(DataSheet.Rows.Count, 1).End(xlUp)).Value2
            Case 2
                m_Block = DataSheet.Range("A:A").Value2
            Case 3
                m_Block = DataSheet.Range("A:A").Value2
                For RowNo = 1 To UBound(m_Block, 1)
                    If Not IsEmpty(m_Block(RowNo, 1)) Then RunningSum = RunningSum + m_Block(RowNo, 1)
                Next RowNo
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of variant 3, 0 otherwise
        G5_Column = RunningSum

End Function

'
'------------------------------------------------------------------------------
'
'                        G6: DOEVENTS ON A TIMER CLOCK
'
'------------------------------------------------------------------------------
'

Private Function G6_DoEvents(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          SUM THE PASSES, YIELDING
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums 1 to YIELD_N, calling DoEvents as the variant asks
'
' WHY THIS EXISTS
'   Run A timed a clock-based DoEvents on Timer, which restarts at
'   midnight; this group times the same throttle on QueryPerformanceCounter
'   before the skill recommends it
'
' INPUTS
'   v
'     The form:
'       - 1: no DoEvents
'       - 2: DoEvents every pass
'       - 3: DoEvents when the pass number is a multiple of 1000
'       - 4: DoEvents at most every 0.1 s, by Timer (run A)
'       - 5: DoEvents at most every 0.1 s, by QueryPerformanceCounter
'
' RETURNS
'   The sum of 1 to YIELD_N
'
' BEHAVIOR
'   Variants 1-4 run the loop of run A, group 1 (M_BookBench.G1_DoEvents);
'   variant 5 reads the counter on every pass and yields once a tenth of
'   its frequency has passed
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   Timer, DoEvents, QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   Timed code. The counter value is Currency: 1 tick is 0.0001, and the
'   frequency is read in the same unit, so a tenth of it is 0.1 s
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex       As Long         'Current pass
    Dim Accumulator     As Double       'Running sum, the checksum
    Dim NextYieldTime   As Single       'Timer value of the next DoEvents (variant 4)
    Dim TicksPerSecond  As Currency     'Counter frequency (variant 5)
    Dim TicksNow        As Currency     'Counter on this pass (variant 5)
    Dim NextYieldTicks  As Currency     'Counter value of the next DoEvents (variant 5)

'------------------------------------------------------------------------------
' SCHEDULE THE FIRST YIELD
'------------------------------------------------------------------------------
    'Allow the first clock-based DoEvents 0.1 s from now
        NextYieldTime = Timer + 0.1
        QueryPerformanceFrequency TicksPerSecond
        QueryPerformanceCounter TicksNow
        NextYieldTicks = TicksNow + TicksPerSecond / 10

'------------------------------------------------------------------------------
' SUM THE PASSES
'------------------------------------------------------------------------------
    'Sum the pass numbers, yielding as the variant asks
        For PassIndex = 1 To YIELD_N
            Accumulator = Accumulator + PassIndex
            Select Case v
                Case 2
                    DoEvents
                Case 3
                    If PassIndex Mod 1000 = 0 Then DoEvents
                Case 4
                    If Timer >= NextYieldTime Then DoEvents: NextYieldTime = Timer + 0.1
                Case 5
                    QueryPerformanceCounter TicksNow
                    If TicksNow >= NextYieldTicks Then DoEvents: NextYieldTicks = TicksNow + TicksPerSecond / 10
            End Select
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_DoEvents = Accumulator

End Function

'
'------------------------------------------------------------------------------
'
'              G7-G8: PERF004, A 2-D ARRAY GROWN ON ITS LAST DIMENSION
'
'------------------------------------------------------------------------------
'

Private Function G_Grow2D(ByVal v As Long, ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                     KEEP 2 OF EVERY 3 VALUES IN A 2 x n ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: copies the values of m_Src(1 To n) that are not multiples of 3
'   into m_Out2(1 To 2, 1 To count), the value in row 1 and twice the value
'   in row 2, growing the array as the variant asks
'
' WHY THIS EXISTS
'   Run K timed 1-D arrays; ReDim Preserve can change only the last
'   dimension of a 2-D array, which is how rows of a table are often
'   collected before one write to the sheet
'
' INPUTS
'   v
'     The form:
'       - 1: ReDim Preserve per kept item
'       - 2: start at FIRST_CAP columns, double when full, one trim at the
'         end
'       - 3: size to the input, one trim at the end
'
'   n
'     The number of input values, GROW_S or GROW_L
'
' RETURNS
'   The number of values kept
'
' BEHAVIOR
'   Runs the loop of the variant; the result is left in m_Out2 for Verify
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Src, m_Out2
'
' NOTES
'   Timed code. Prepare erases m_Out2 before every run. ReDim Preserve on
'   the first dimension raises error 9 (run K, FACTS)
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SourceIndex     As Long     'Current input value
    Dim KeptCount       As Long     'Values kept so far
    Dim Capacity        As Long     'Columns allocated

'------------------------------------------------------------------------------
' KEEP THE VALUES
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                'ReDim Preserve per kept item
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        If KeptCount = 1 Then
                            ReDim m_Out2(1 To 2, 1 To 1)
                        Else
                            ReDim Preserve m_Out2(1 To 2, 1 To KeptCount)
                        End If
                        m_Out2(1, KeptCount) = m_Src(SourceIndex)
                        m_Out2(2, KeptCount) = m_Src(SourceIndex) * 2
                    End If
                Next SourceIndex
            Case 2
                'Doubling
                Capacity = FIRST_CAP
                ReDim m_Out2(1 To 2, 1 To Capacity)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        If KeptCount = Capacity Then
                            Capacity = Capacity * 2
                            ReDim Preserve m_Out2(1 To 2, 1 To Capacity)
                        End If
                        KeptCount = KeptCount + 1
                        m_Out2(1, KeptCount) = m_Src(SourceIndex)
                        m_Out2(2, KeptCount) = m_Src(SourceIndex) * 2
                    End If
                Next SourceIndex
                ReDim Preserve m_Out2(1 To 2, 1 To KeptCount)
            Case 3
                'Sized to the input
                ReDim m_Out2(1 To 2, 1 To n)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        m_Out2(1, KeptCount) = m_Src(SourceIndex)
                        m_Out2(2, KeptCount) = m_Src(SourceIndex) * 2
                    End If
                Next SourceIndex
                ReDim Preserve m_Out2(1 To 2, 1 To KeptCount)
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The number of values kept
        G_Grow2D = KeptCount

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
'                       MEDIAN OF THE RUNS OF A VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The median resists one slow run better than the mean
'
' INPUTS
'   s
'     Seconds per variant (first index) and run (second index)
'
'   v
'     The variant whose runs are used
'
' RETURNS
'   The middle value of the sorted runs (RUNS is odd)
'
' BEHAVIOR
'   Copies the runs of the variant, sorts them by insertion and returns the
'   middle one
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_BookBench12.Median"

    Dim SortedSeconds(1 To RUNS)    As Double   'Runs of the variant, sorted
    Dim RunIndex                    As Long     'Run being copied or inserted
    Dim InsertIndex                 As Long     'Position compared during the insertion
    Dim CurrentSeconds              As Double   'Run being inserted

'------------------------------------------------------------------------------
' COPY THE RUNS
'------------------------------------------------------------------------------
    'Copy the runs of the variant
        For RunIndex = 1 To RUNS
            SortedSeconds(RunIndex) = s(v, RunIndex)
        Next RunIndex

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Insertion sort, ascending
        For RunIndex = 2 To RUNS
            CurrentSeconds = SortedSeconds(RunIndex)
            InsertIndex = RunIndex - 1
            Do While InsertIndex >= 1
                If SortedSeconds(InsertIndex) <= CurrentSeconds Then Exit Do
                SortedSeconds(InsertIndex + 1) = SortedSeconds(InsertIndex)
                InsertIndex = InsertIndex - 1
            Loop
            SortedSeconds(InsertIndex + 1) = CurrentSeconds
        Next RunIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The middle run
        Median = SortedSeconds((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                           FASTEST RUN OF A VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the lowest of the RUNS timings of one variant
'
' INPUTS
'   s
'     Seconds per variant (first index) and run (second index)
'
'   v
'     The variant whose runs are used
'
' RETURNS
'   The lowest timing
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunIndex    As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the lowest run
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
'   Returns the highest of the RUNS timings of one variant
'
' INPUTS
'   s
'     Seconds per variant (first index) and run (second index)
'
'   v
'     The variant whose runs are used
'
' RETURNS
'   The highest timing
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RunIndex    As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the highest run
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
'   Returns "64-bit" or "32-bit", from the compilation constant Win64
'
' RETURNS
'   "64-bit" or "32-bit"
'
' UPDATED
'   2026-12-07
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
'   Returns s padded with spaces, or cut, to exactly w characters
'
' INPUTS
'   s
'     The text
'
'   w
'     The width
'
' RETURNS
'   s left-aligned in w characters
'
' UPDATED
'   2026-12-07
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
'   Returns s preceded by spaces, or cut, to exactly w characters
'
' INPUTS
'   s
'     The text
'
'   w
'     The width
'
' RETURNS
'   s right-aligned in w characters
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pad, then keep the last w characters
        PadL = Right$(Space$(w) & s, w)

End Function

Private Sub Say(ByVal s As String)

'
'------------------------------------------------------------------------------
'                           PRINT AND KEEP ONE LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints one line to the Immediate window and keeps it for the result
'   sheet
'
' INPUTS
'   s
'     The line
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' OUTPUT
'------------------------------------------------------------------------------
    'Print the line and keep it
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE RESULTS TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every line printed during the run to a new sheet
'
' WHY THIS EXISTS
'   The Immediate window keeps only the last lines; the sheet keeps them
'   all and can be saved as a results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Builds one column of the lines, each prefixed with an apostrophe so
'   that Excel stores it as text, adds a sheet named BENCH12_hhnnss, writes
'   the column and sets a fixed-width font and a wide column
'
' ERROR POLICY
'   Best-effort: every error is ignored
'
' DEPENDENCIES
'   m_Lines
'
' NOTES
'   Does nothing when no line was printed
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench12.WriteSheet"

    Dim ResultSheet     As Worksheet    'Sheet that receives the lines
    Dim LineIndex       As Long         'Row of the current line
    Dim OutputLines()   As Variant      'One column of lines
    Dim LineText        As Variant      'Current line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' COLLECT THE LINES
'------------------------------------------------------------------------------
    'Nothing to write without lines
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub
    'One row per line, stored as text
        ReDim OutputLines(1 To m_Lines.Count, 1 To 1)
        For Each LineText In m_Lines
            LineIndex = LineIndex + 1
            OutputLines(LineIndex, 1) = "'" & LineText
        Next LineText

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add the sheet, write the column, set the font and the width
        Set ResultSheet = ThisWorkbook.Worksheets.Add
        ResultSheet.Name = "BENCH12_" & Format$(Now, "hhnnss")
        ResultSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
        ResultSheet.Cells.Font.Name = "Consolas"
        ResultSheet.Columns(1).ColumnWidth = 140

End Sub

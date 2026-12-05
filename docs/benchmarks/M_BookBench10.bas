Attribute VB_Name = "M_BookBench10"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench10
'------------------------------------------------------------------------------
' PURPOSE
'   Times growing arrays, small costs in hot loops and objects created in a
'   loop for the checker rules PERF004, PERF011, PERF018, PERF020 and
'   PERF024 (measurement run K)
'
' WHY THIS EXISTS
'   The severities and hints of those rules rest on measured figures: this
'   module produces them, and checks that every variant of a group computes
'   the same result
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH10_RunAll checks that no other Excel or GitHub runner job is busy,
'   prints a FACTS section, times every group (1 warm-up + 5 measured runs,
'   order alternated) and writes everything to the Immediate window and a
'   new sheet. BENCH10_RunAllForce skips the busy check. Expect 1-4 minutes
'
'   Group 5 prints 5,000 lines to the Immediate window per run on purpose:
'   the earlier lines of this run scroll out of it, so read the results on
'   the sheet. Its cost depends on whether the VBA editor and its Immediate
'   window are open; the header says which, when Excel allows the check
'   ("Trust access to the VBA project object model"). Group 5 also writes
'   to the status bar, cleared at the end
'
'   It works only on one scratch sheet named BENCH10_LOOP, deleted at the
'   end
'
'   Groups:
'     - 1-4: keep 2 of every 3 values of 10,000 and 100,000 Long and String
'       values in an array that grows: ReDim Preserve per item, doubling,
'       chunks, a counting pass, sized to the input, a Collection
'     - 5: a loop with Debug.Print, a constant guard, conditional
'       compilation, a print every 1,000 passes, the status bar
'     - 6-7: IIf against If, with and without a function call in the
'       branch not taken
'     - 8: a Do While condition with UBound or Len against a local copy
'     - 9: a condition read from a Collection, a late-bound Dictionary or
'       the sheet
'     - 10: a Dictionary, a Collection or a FileSystemObject created on
'       every pass against one reused
'
'   Before every timed run an untimed step frees what the last run built;
'   after it, an untimed step computes a checksum. Every run, warm-up
'   included, is compared with the warm-up result of the first variant: a
'   variant that differs in any run is reported as DIFFERENT, with the
'   first differing value
'
' ERROR POLICY
'   BENCH10_Run reports a runtime error as an ERROR line, then deletes the
'   scratch sheet, clears the status bar, restores the application settings
'   and writes the result sheet. The pre-flight returns -1 for a WMI query
'   that fails; the VBA editor check reports "unknown" when it is not
'   allowed. Cleanup and the result sheet are best-effort
'
' DEPENDENCIES
'   Excel object model; kernel32 QueryPerformanceCounter and
'   QueryPerformanceFrequency; WMI (winmgmts) for the pre-flight; the VBE
'   object model for the editor check; Scripting.Dictionary and
'   Scripting.FileSystemObject, late bound
'
' NOTES
'   Import M_BookBench10.bas into an empty macro-enabled workbook, save it,
'   then run BENCH10_RunAll (Alt+F8)
'
'   The timings of this module are published in docs/RECOMMENDATIONS.md
'   (run K): a change to what a timed variant executes invalidates them.
'   The checker findings on this module are evidence too, for example
'   PERF004 on the doubling form of groups 1-4
'
' UPDATED
'   2026-12-05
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
' GROUP 5 SWITCHES
'------------------------------------------------------------------------------
    #Const BENCH10_TRACE = False                        'Group 5, variant 4
    Private Const BENCH10_DEBUG     As Boolean = False  'Group 5, variant 3

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Sizes of the groups
    Private Const GROW_S        As Long = 10000     'Values of groups 1 and 3
    Private Const GROW_L        As Long = 100000    'Values of groups 2 and 4
    Private Const CHUNK         As Long = 1000      'Growth step of the chunk variant
    Private Const PRINT_N       As Long = 5000      'Passes of group 5
    Private Const IIF_N         As Long = 1000000   'Passes of groups 6 and 7
    Private Const COND_N        As Long = 1000000   'Passes of group 8
    Private Const OBJCOND_N     As Long = 10000     'Passes of group 9
    Private Const OBJ_N         As Long = 10000     'Passes of group 10

    'Harness
    Private Const RUNS          As Long = 5     'Measured runs per variant, after the warm-up
    Private Const GROUPS        As Long = 10    'Number of groups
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
    Private m_Src()     As Long         'Groups 1-4, input values
    Private m_SrcStr()  As String       'The same values as text
    Private m_OutL()    As Long         'Groups 1-2, the grown array
    Private m_OutS()    As String       'Groups 3-4
    Private m_Dbl()     As Double       'Groups 6-7
    Private m_Arr()     As Long         'Group 8
    Private m_Text      As String       'Group 8
    Private m_Col       As Collection   'Group 9
    Private m_Dict      As Object       'Group 9, late bound
    Private m_WsLoop    As Worksheet    'Group 9
    Private m_Calls     As Long         'FACTS
    Private m_Lines     As Collection   'Every printed line, for the result sheet


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH10_RunAll()

'
'------------------------------------------------------------------------------
'                   RUN THE BENCHMARK IF THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run K when the pre-flight finds the machine idle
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
'   Calls BENCH10_Run with Force = False: on a busy machine the run stops
'   after the pre-flight line
'
' ERROR POLICY
'   None raised: BENCH10_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH10_Run
'
' NOTES
'   BENCH10_RunAllForce runs even on a busy machine
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH10_Run False

End Sub

Public Sub BENCH10_RunAllForce()

'
'------------------------------------------------------------------------------
'                RUN THE BENCHMARK EVEN IF THE MACHINE IS BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run K without stopping on a busy pre-flight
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
'   Calls BENCH10_Run with Force = True
'
' ERROR POLICY
'   None raised: BENCH10_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH10_Run
'
' NOTES
'   The first run K was forced (docs/RECOMMENDATIONS.md, runs table)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run without the busy check
        BENCH10_Run True

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HARNESS
'
'------------------------------------------------------------------------------
'

Private Sub BENCH10_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                          RUN EVERY GROUP AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight, the FACTS section and every timed group, then
'   prints and stores the results
'
' WHY THIS EXISTS
'   One harness for both entry points, so that every group is timed,
'   checked and reported the same way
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
'   Only the call to RunCase sits between the two counter reads
'
'   A group with m_Compare off compares each variant with its own warm-up
'   and reports a difference as UNSTABLE; every group of this module has
'   m_Compare on
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench10.BENCH10_Run"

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
        Say "M_BookBench10  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
        For GroupIndex = 1 To GROUPS
            ReDim RunSeconds(1 To m_Count(GroupIndex), 1 To RUNS)
            ReDim WarmUpChecks(1 To m_Count(GroupIndex))
            ReDim MedianSeconds(1 To m_Count(GroupIndex))
            ReDim IsDifferent(1 To m_Count(GroupIndex))
            ReDim FirstBadValue(1 To m_Count(GroupIndex))
            'Warm-up: its results are the reference for every later run
            For VariantIndex = 1 To m_Count(GroupIndex)
                Prepare GroupIndex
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
                    Prepare GroupIndex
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
            Prepare GroupIndex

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
'   The cost of Debug.Print in group 5 depends on it, so the result header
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench10.VbeState"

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
'   Prints the behaviour that run K relies on: which bounds ReDim Preserve
'   can change, that IIf evaluates both branches, that a hoisted loop bound
'   does not see the array grow, and that a reused Dictionary keeps its
'   CompareMode
'
' WHY THIS EXISTS
'   The faster forms of groups 1-10 are not always equivalent; these lines
'   record where they differ
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - ReDim Preserve of a 2-D array on the first and on the last dimension,
'     and of a 1-D array on its lower bound: the error numbers and the
'     bounds left
'   - IIf(True, f(1), f(2)): how often f runs; IIf(y = 0, 0, 1 / y) with
'     y = 0: the error number
'   - an array of 3 that grows to 6 inside the loop: passes of Do While on
'     UBound, of Do While on a local copy and of For
'   - a Dictionary with CompareMode 1 after RemoveAll, against a new one
'
' ERROR POLICY
'   The errors of ReDim Preserve and IIf are caught on purpose and printed
'   as their numbers; any other error goes to the caller's handler
'
' DEPENDENCIES
'   CountCall, NewDictExists, Say, Scripting.Dictionary (late bound)
'
' NOTES
'   The checker reports PERF004 and PERF024 here: the loops that grow the
'   array are the facts measured
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_BookBench10.Facts"

    Dim GridArray()         As Long     '2-D array for ReDim Preserve
    Dim GrowArray()         As Long     '1-D array that grows
    Dim ErrorNumber1        As Long     'First error number printed
    Dim ErrorNumber2        As Long     'Second error number printed
    Dim ErrorNumber3        As Long     'Error of the lower-bound change
    Dim PassIndex           As Long     'Loop counter of the bound facts
    Dim LastBound           As Long     'Bound copied before the loop
    Dim UBoundPasses        As Long     'Passes of Do While i <= UBound(b)
    Dim LocalCopyPasses     As Long     'Passes of Do While i <= last
    Dim ForPasses           As Long     'Passes of For i = 1 To UBound(b)
    Dim TestValue           As Double   'IIf result, then the divisor
    Dim IIfResult           As Variant  'Result of the IIf that divides
    Dim ReusedDict          As Object   'Dictionary emptied with RemoveAll

'------------------------------------------------------------------------------
' PRINT THE TITLE
'------------------------------------------------------------------------------
    'Separate FACTS from the pre-flight lines
        Say vbNullString
        Say "FACTS"

'------------------------------------------------------------------------------
' REDIM PRESERVE BOUNDS
'------------------------------------------------------------------------------
    'ReDim Preserve: which bounds can change
        ReDim GridArray(1 To 2, 1 To 2)
        On Error Resume Next
        ReDim Preserve GridArray(1 To 3, 1 To 2)
        ErrorNumber1 = Err.Number
        Err.Clear
        On Error GoTo 0
        ReDim GridArray(1 To 2, 1 To 2)
        On Error Resume Next
        ReDim Preserve GridArray(1 To 2, 1 To 3)
        ErrorNumber2 = Err.Number
        Err.Clear
        On Error GoTo 0
        Say "  ReDim Preserve of a(1 To 2, 1 To 2): to (1 To 3, 1 To 2) -> Err.Number " & ErrorNumber1 & _
            "; to (1 To 2, 1 To 3) -> Err.Number " & ErrorNumber2
    'ReDim Preserve on the lower bound
        ReDim GrowArray(1 To 5)
        GrowArray(1) = 11
        GrowArray(5) = 55
        On Error Resume Next
        ReDim Preserve GrowArray(0 To 5)
        ErrorNumber3 = Err.Number
        Err.Clear
        On Error GoTo 0
        Say "  ReDim Preserve b(1 To 5) to b(0 To 5): Err.Number " & ErrorNumber3 & "; now " & _
            LBound(GrowArray) & " To " & UBound(GrowArray) & ", b(" & LBound(GrowArray) & ") = " & _
            GrowArray(LBound(GrowArray)) & ", b(" & UBound(GrowArray) & ") = " & _
            GrowArray(UBound(GrowArray))

'------------------------------------------------------------------------------
' IIF EVALUATES BOTH BRANCHES
'------------------------------------------------------------------------------
    'Count the calls of both branches
        m_Calls = 0
        TestValue = IIf(True, CountCall(1), CountCall(2))
        Say "  y = IIf(True, f(1), f(2)) -> y = " & TestValue & ", f called " & m_Calls & " times"
    'Divide by zero in the branch not taken
        TestValue = 0
        On Error Resume Next
        IIfResult = IIf(TestValue = 0, 0, 1 / TestValue)
        ErrorNumber1 = Err.Number
        Err.Clear
        On Error GoTo 0
        Say "  IIf(y = 0, 0, 1 / y) with y = 0 -> Err.Number " & ErrorNumber1 & _
            "; If y = 0 Then x = 0 Else x = 1 / y -> no error"

'------------------------------------------------------------------------------
' HOISTED LOOP BOUNDS
'------------------------------------------------------------------------------
    'A bound read before the loop does not see the array grow
        ReDim GrowArray(1 To 3)
        PassIndex = 1
        Do While PassIndex <= UBound(GrowArray)
            If UBound(GrowArray) < 6 Then ReDim Preserve GrowArray(1 To UBound(GrowArray) + 1)
            UBoundPasses = UBoundPasses + 1
            PassIndex = PassIndex + 1
        Loop
    'The same loop on a local copy of the bound
        ReDim GrowArray(1 To 3)
        LastBound = UBound(GrowArray)
        PassIndex = 1
        Do While PassIndex <= LastBound
            If UBound(GrowArray) < 6 Then ReDim Preserve GrowArray(1 To UBound(GrowArray) + 1)
            LocalCopyPasses = LocalCopyPasses + 1
            PassIndex = PassIndex + 1
        Loop
    'The same loop as a For, whose bound is read once
        ReDim GrowArray(1 To 3)
        For PassIndex = 1 To UBound(GrowArray)
            If UBound(GrowArray) < 6 Then ReDim Preserve GrowArray(1 To UBound(GrowArray) + 1)
            ForPasses = ForPasses + 1
        Next PassIndex
        Say "  Array of 3 that grows to 6 inside the loop: Do While i <= UBound(b) -> " & UBoundPasses & _
            " passes; last = UBound(b) before the loop -> " & LocalCopyPasses & _
            "; For i = 1 To UBound(b) -> " & ForPasses

'------------------------------------------------------------------------------
' REUSED DICTIONARY
'------------------------------------------------------------------------------
    'A reused Dictionary keeps its CompareMode (1 = TextCompare)
        Set ReusedDict = CreateObject("Scripting.Dictionary")
        ReusedDict.CompareMode = 1
        ReusedDict.Add "A", 1
        ReusedDict.RemoveAll
        ReusedDict.Add "A", 1
        Say "  Dictionary with CompareMode 1, RemoveAll, Add ""A"": CompareMode " & ReusedDict.CompareMode & _
            ", Exists(""a"") " & ReusedDict.Exists("a") & "; a new Dictionary, Add ""A"": Exists(""a"") " & _
            NewDictExists()

End Sub

Private Function CountCall(ByVal x As Double) As Double

'
'------------------------------------------------------------------------------
'                                 COUNT A CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns its argument and counts the call in m_Calls
'
' INPUTS
'   x
'     The value to return
'
' RETURNS
'   x
'
' NOTES
'   Used by FACTS to show that IIf evaluates both branches
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Count the call, return the argument
        m_Calls = m_Calls + 1
        CountCall = x

End Function

Private Function NewDictExists() As Boolean

'
'------------------------------------------------------------------------------
'                         LOOK UP IN A NEW DICTIONARY
'------------------------------------------------------------------------------
' PURPOSE
'   Adds "A" to a new Dictionary with the default CompareMode and looks up
'   "a"
'
' RETURNS
'   Whether the new Dictionary finds "a" after adding "A"
'
' NOTES
'   Used by FACTS as the reference for a reused Dictionary
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FreshDict   As Object   'New Scripting.Dictionary

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add "A", look up "a"
        Set FreshDict = CreateObject("Scripting.Dictionary")
        FreshDict.Add "A", 1
        NewDictExists = FreshDict.Exists("a")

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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench10.Preflight"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH10_RunAllForce."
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
'   2026-12-05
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench10.CpuLoad"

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
'   Builds the input data of every group, the scratch sheet of group 9 and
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
'   - groups 1-4: values 0-100,002 in a scattered order, as Long and as
'     text; 2 of every 3 are kept
'   - groups 6-7: -3 to 3, positive 3 times in 7
'   - group 8: an array of COND_N values and a string of COND_N characters
'   - group 9: a Collection, a late-bound Dictionary and a sheet column of
'     OBJCOND_N items each, on BENCH10_LOOP
'   - defines the ten groups with their variant labels
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   DeleteSheet, AddSheet, DefineGroup, Scripting.Dictionary (late bound)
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
    Const PROC_NAME     As String = "M_BookBench10.Setup"

    Dim ItemIndex       As Long     'Current item
    Dim ColumnValues()  As Variant  'Column written to the sheet
    Dim GroupSizes      As Variant  'Values of groups 1-4
    Dim GroupKinds      As Variant  'Value type of groups 1-4

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'Groups 1-4: values 0-100,002 in a scattered order; 2 of every 3 are kept
        ReDim m_Src(1 To GROW_L)
        ReDim m_SrcStr(1 To GROW_L)
        For ItemIndex = 1 To GROW_L
            m_Src(ItemIndex) = (ItemIndex * 7919&) Mod 100003
            m_SrcStr(ItemIndex) = CStr(m_Src(ItemIndex))
        Next ItemIndex
    'Groups 6-7: -3 to 3, positive 3 times in 7
        ReDim m_Dbl(1 To IIF_N)
        For ItemIndex = 1 To IIF_N
            m_Dbl(ItemIndex) = (ItemIndex Mod 7) - 3
        Next ItemIndex
    'Group 8
        ReDim m_Arr(1 To COND_N)
        For ItemIndex = 1 To COND_N
            m_Arr(ItemIndex) = ItemIndex Mod 10
        Next ItemIndex
        m_Text = String$(COND_N, "x")
    'Group 9: a Collection, a late-bound Dictionary and a sheet column of
    'OBJCOND_N items each
        Set m_Col = New Collection
        Set m_Dict = CreateObject("Scripting.Dictionary")
        For ItemIndex = 1 To OBJCOND_N
            m_Col.Add ItemIndex
            m_Dict.Add ItemIndex, ItemIndex
        Next ItemIndex
        DeleteSheet "BENCH10_LOOP"
        Set m_WsLoop = AddSheet("BENCH10_LOOP")
        ReDim ColumnValues(1 To OBJCOND_N, 1 To 1)
        For ItemIndex = 1 To OBJCOND_N
            ColumnValues(ItemIndex, 1) = ItemIndex
        Next ItemIndex
        m_WsLoop.Range("A1").Resize(OBJCOND_N, 1).Value2 = ColumnValues

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1-4: growing arrays
        GroupSizes = Array(GROW_S, GROW_L, GROW_S, GROW_L)
        GroupKinds = Array("Long", "Long", "String", "String")
        For ItemIndex = 1 To 4
            DefineGroup ItemIndex, "keep 2 of every 3 of " & Format$(GroupSizes(ItemIndex - 1), "#,##0") & _
                " " & GroupKinds(ItemIndex - 1) & " values in a growing array", _
                GroupSizes(ItemIndex - 1), GroupSizes(ItemIndex - 1), True, _
                Array("ReDim Preserve per kept item", _
                      "grow by doubling, one trim at the end", _
                      "grow by " & Format$(CHUNK, "#,##0") & ", one trim at the end", _
                      "count first, one ReDim, then fill", _
                      "size to the input, one trim at the end", _
                      "Collection.Add, then copy into an array")
        Next ItemIndex
    'Group 5: output in a loop
        DefineGroup 5, Format$(PRINT_N, "#,##0") & " passes of s = s + Sqr(i)", PRINT_N, PRINT_N, True, _
            Array("no output", _
                  "Debug.Print i every pass", _
                  "If BENCH10_DEBUG Then Debug.Print i (Const False)", _
                  "#If BENCH10_TRACE Then Debug.Print i (#Const False)", _
                  "Debug.Print i every 1,000 passes", _
                  "Application.StatusBar = ""Row "" & i every pass")
    'Groups 6-7: IIf
        DefineGroup 6, Format$(IIF_N, "#,##0") & " passes, x = a(i) if positive, else 0", IIF_N, _
            IIF_N, True, _
            Array("If a(i) > 0 Then x = a(i) Else x = 0", _
                  "x = IIf(a(i) > 0, a(i), 0)", _
                  "x = -(a(i) > 0) * a(i) (Boolean arithmetic)")
        DefineGroup 7, Format$(IIF_N, "#,##0") & " passes, x = a(i) if positive, else a(i) * a(i) + 1", _
            IIF_N, IIF_N, True, _
            Array("If ... Else x = f(a(i)) (f only when needed)", _
                  "x = IIf(a(i) > 0, a(i), f(a(i))) (f every pass)", _
                  "x = IIf(a(i) > 0, a(i), a(i) * a(i) + 1) (inline)")
    'Groups 8-9: the loop condition
        DefineGroup 8, Format$(COND_N, "#,##0") & " passes over an array, bound in the condition", _
            COND_N, COND_N, True, _
            Array("For i = 1 To UBound(a) (bound read once)", _
                  "Do While i <= UBound(a)", _
                  "last = UBound(a), Do While i <= last", _
                  "Do While i <= Len(s) (s as long as a)", _
                  "last = Len(s), Do While i <= last")
        DefineGroup 9, Format$(OBJCOND_N, "#,##0") & " passes, bound read from an object", _
            OBJCOND_N, OBJCOND_N, True, _
            Array("last = col.Count, Do While i <= last", _
                  "Do While i <= col.Count (Collection)", _
                  "Do While i <= d.Count (Dictionary, late bound)", _
                  "Do While i <= ws.Cells(ws.Rows.Count, 1).End(xlUp).Row", _
                  "Do While i <= ws.UsedRange.Rows.Count")
    'Group 10: objects created in a loop
        DefineGroup 10, Format$(OBJ_N, "#,##0") & " passes, each needs an object", OBJ_N, OBJ_N, True, _
            Array("CreateObject(""Scripting.Dictionary"") every pass", _
                  "one Dictionary, RemoveAll every pass", _
                  "New Collection every pass", _
                  "one Collection, Remove 1 every pass", _
                  "CreateObject(""Scripting.FileSystemObject"") every pass", _
                  "one FileSystemObject")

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
'   2026-12-05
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
'   2026-12-05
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
' ERROR POLICY
'   Best-effort: every error is ignored
'
' NOTES
'   Called from the exit path of BENCH10_Run, after an error too
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' DELETE THE SCRATCH SHEET
'------------------------------------------------------------------------------
    'Delete the sheet and release the objects of group 9
        DeleteSheet "BENCH10_LOOP"
        Set m_WsLoop = Nothing
        Set m_Col = Nothing
        Set m_Dict = Nothing

'------------------------------------------------------------------------------
' FREE THE DATA
'------------------------------------------------------------------------------
    'Erase the arrays and empty the text
        Erase m_Src
        Erase m_SrcStr
        Erase m_OutL
        Erase m_OutS
        Erase m_Dbl
        Erase m_Arr
        m_Text = vbNullString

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
'   2026-12-05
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

Private Sub Prepare(ByVal g As Long)

'
'------------------------------------------------------------------------------
'                         FREE WHAT THE LAST RUN BUILT
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: frees what the last run built, so that every run starts empty
'
' INPUTS
'   g
'     The group of the next run
'
' NOTES
'   Groups 1-2 erase the grown Long array, groups 3-4 the String array,
'   group 5 clears the status bar; the other groups keep nothing between
'   runs
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET
'------------------------------------------------------------------------------
    'Free the output of the group
        Select Case g
            Case 1, 2
                Erase m_OutL
            Case 3, 4
                Erase m_OutS
            Case 5
                Application.StatusBar = False
            Case Else
                'Groups 6-10 keep nothing between runs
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
'   faster form that builds something else is reported. For groups 1-4 the
'   checksum includes the upper bound, so a missing trim is reported as
'   DIFFERENT
'
' INPUTS
'   g
'     The group of the run
'
'   RunResult
'     The value the timed function returned
'
' RETURNS
'   - groups 1-2: the sum of the grown Long array plus its upper bound
'     times 1E10
'   - groups 3-4: the sum of the values of the grown String array plus its
'     upper bound times 1E10
'   - other groups: RunResult
'
' BEHAVIOR
'   Sums the array the group built, or passes RunResult through
'
' ERROR POLICY
'   None of its own: an array that was not built raises error 9 to the
'   caller's handler
'
' DEPENDENCIES
'   m_OutL, m_OutS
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
    Const PROC_NAME     As String = "M_BookBench10.Verify"

    Dim ItemIndex       As Long     'Current item of the grown array
    Dim ItemSum         As Double   'Sum of the items

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Sum the grown array and add its upper bound, or pass the result through
        Select Case g
            Case 1, 2
                For ItemIndex = 1 To UBound(m_OutL)
                    ItemSum = ItemSum + m_OutL(ItemIndex)
                Next ItemIndex
                Verify = ItemSum + CDbl(UBound(m_OutL)) * 10000000000#
            Case 3, 4
                For ItemIndex = 1 To UBound(m_OutS)
                    ItemSum = ItemSum + Val(m_OutS(ItemIndex))
                Next ItemIndex
                Verify = ItemSum + CDbl(UBound(m_OutS)) * 10000000000#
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
'     The group, 1 to 10
'
'   v
'     The variant of the group
'
' RETURNS
'   The value the group function returns
'
' BEHAVIOR
'   Calls the function of the group; groups 1-4 pass their size from m_N
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   G_GrowLong, G_GrowStr, G5_Print, G6_IIf, G7_IIfCall, G8_Cond,
'   G9_ObjCond, G10_Objects
'
' NOTES
'   Inside the timed span: no Const PROC_NAME and no Case Else are added
'   here, so that the timed code stays as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Dispatch to the group function
        Select Case g
            Case 1, 2
                RunCase = G_GrowLong(v, m_N(g))
            Case 3, 4
                RunCase = G_GrowStr(v, m_N(g))
            Case 5
                RunCase = G5_Print(v)
            Case 6
                RunCase = G6_IIf(v)
            Case 7
                RunCase = G7_IIfCall(v)
            Case 8
                RunCase = G8_Cond(v)
            Case 9
                RunCase = G9_ObjCond(v)
            Case 10
                RunCase = G10_Objects(v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'           G1-G4: PERF004, AN ARRAY THAT GROWS (LONG, THEN STRING)
'
'------------------------------------------------------------------------------
'

Private Function G_GrowLong(ByVal v As Long, ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                     KEEP VALUES IN A GROWING LONG ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: keeps 2 of every 3 of the first n Long values in m_OutL, grown
'   with one strategy
'
' WHY THIS EXISTS
'   Measures PERF004 (ReDim Preserve inside a loop) against the strategies
'   that replace it
'
' INPUTS
'   v
'     The strategy:
'       - 1: ReDim Preserve per kept item
'       - 2: grow by doubling, one trim at the end
'       - 3: grow by CHUNK, one trim at the end
'       - 4: count first, one ReDim, then fill
'       - 5: size to the input, one trim at the end
'       - 6: Collection.Add, then copy into an array
'
'   n
'     The number of input values read from m_Src
'
' RETURNS
'   The number of values kept
'
' BEHAVIOR
'   Keeps every value of m_Src(1 To n) that is not a multiple of 3, in
'   order, in m_OutL(1 To count)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Src, m_OutL
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here. The checker reports PERF004
'   on the doubling and chunk forms too; docs/RECOMMENDATIONS.md uses that
'   finding as evidence
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SourceIndex     As Long         'Current input value
    Dim KeptCount       As Long         'Values kept so far
    Dim Capacity        As Long         'Current size of m_OutL
    Dim KeptItems       As Collection   'Values kept (variant 6)
    Dim KeptItem        As Variant      'One value of the Collection

'------------------------------------------------------------------------------
' KEEP THE VALUES
'------------------------------------------------------------------------------
    'One loop per strategy
        Select Case v
            Case 1
                'ReDim Preserve per item
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        ReDim Preserve m_OutL(1 To KeptCount)
                        m_OutL(KeptCount) = m_Src(SourceIndex)
                    End If
                Next SourceIndex
            Case 2
                'Doubling
                Capacity = 16
                ReDim m_OutL(1 To Capacity)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        If KeptCount = Capacity Then
                            Capacity = Capacity * 2
                            ReDim Preserve m_OutL(1 To Capacity)
                        End If
                        KeptCount = KeptCount + 1
                        m_OutL(KeptCount) = m_Src(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutL(1 To KeptCount)
            Case 3
                'Fixed chunks
                Capacity = CHUNK
                ReDim m_OutL(1 To Capacity)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        If KeptCount = Capacity Then
                            Capacity = Capacity + CHUNK
                            ReDim Preserve m_OutL(1 To Capacity)
                        End If
                        KeptCount = KeptCount + 1
                        m_OutL(KeptCount) = m_Src(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutL(1 To KeptCount)
            Case 4
                'Counting pass
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then KeptCount = KeptCount + 1
                Next SourceIndex
                ReDim m_OutL(1 To KeptCount)
                KeptCount = 0
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        m_OutL(KeptCount) = m_Src(SourceIndex)
                    End If
                Next SourceIndex
            Case 5
                'Sized to the input
                ReDim m_OutL(1 To n)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        m_OutL(KeptCount) = m_Src(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutL(1 To KeptCount)
            Case 6
                'Collection, then copy
                Set KeptItems = New Collection
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then KeptItems.Add m_Src(SourceIndex)
                Next SourceIndex
                ReDim m_OutL(1 To KeptItems.Count)
                For Each KeptItem In KeptItems
                    KeptCount = KeptCount + 1
                    m_OutL(KeptCount) = KeptItem
                Next KeptItem
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The number of values kept
        G_GrowLong = KeptCount

End Function

Private Function G_GrowStr(ByVal v As Long, ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                    KEEP VALUES IN A GROWING STRING ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: keeps 2 of every 3 of the first n values, as text, in m_OutS,
'   grown with one strategy
'
' WHY THIS EXISTS
'   Measures PERF004 for String values, whose copies cost more than Long
'
' INPUTS
'   v
'     The strategy, numbered as in G_GrowLong
'
'   n
'     The number of input values read from m_Src and m_SrcStr
'
' RETURNS
'   The number of values kept
'
' BEHAVIOR
'   Keeps the text of every value of m_Src(1 To n) that is not a multiple
'   of 3, in order, in m_OutS(1 To count)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Src, m_SrcStr, m_OutS
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SourceIndex     As Long         'Current input value
    Dim KeptCount       As Long         'Values kept so far
    Dim Capacity        As Long         'Current size of m_OutS
    Dim KeptItems       As Collection   'Values kept (variant 6)
    Dim KeptItem        As Variant      'One value of the Collection

'------------------------------------------------------------------------------
' KEEP THE VALUES
'------------------------------------------------------------------------------
    'One loop per strategy
        Select Case v
            Case 1
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        ReDim Preserve m_OutS(1 To KeptCount)
                        m_OutS(KeptCount) = m_SrcStr(SourceIndex)
                    End If
                Next SourceIndex
            Case 2
                Capacity = 16
                ReDim m_OutS(1 To Capacity)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        If KeptCount = Capacity Then
                            Capacity = Capacity * 2
                            ReDim Preserve m_OutS(1 To Capacity)
                        End If
                        KeptCount = KeptCount + 1
                        m_OutS(KeptCount) = m_SrcStr(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutS(1 To KeptCount)
            Case 3
                Capacity = CHUNK
                ReDim m_OutS(1 To Capacity)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        If KeptCount = Capacity Then
                            Capacity = Capacity + CHUNK
                            ReDim Preserve m_OutS(1 To Capacity)
                        End If
                        KeptCount = KeptCount + 1
                        m_OutS(KeptCount) = m_SrcStr(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutS(1 To KeptCount)
            Case 4
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then KeptCount = KeptCount + 1
                Next SourceIndex
                ReDim m_OutS(1 To KeptCount)
                KeptCount = 0
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        m_OutS(KeptCount) = m_SrcStr(SourceIndex)
                    End If
                Next SourceIndex
            Case 5
                ReDim m_OutS(1 To n)
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then
                        KeptCount = KeptCount + 1
                        m_OutS(KeptCount) = m_SrcStr(SourceIndex)
                    End If
                Next SourceIndex
                ReDim Preserve m_OutS(1 To KeptCount)
            Case 6
                Set KeptItems = New Collection
                For SourceIndex = 1 To n
                    If m_Src(SourceIndex) Mod 3 <> 0 Then KeptItems.Add m_SrcStr(SourceIndex)
                Next SourceIndex
                ReDim m_OutS(1 To KeptItems.Count)
                For Each KeptItem In KeptItems
                    KeptCount = KeptCount + 1
                    m_OutS(KeptCount) = KeptItem
                Next KeptItem
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The number of values kept
        G_GrowStr = KeptCount

End Function

'
'------------------------------------------------------------------------------
'
'                        G5: PERF020, OUTPUT IN A LOOP
'
'------------------------------------------------------------------------------
'

Private Function G5_Print(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         SUM SQUARE ROOTS WITH OUTPUT
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums Sqr(i) over PRINT_N passes with one form of output per pass
'
' WHY THIS EXISTS
'   Measures PERF020 (Debug.Print and the status bar inside a loop) against
'   no output, a constant guard and conditional compilation
'
' INPUTS
'   v
'     The form:
'       - 1: no output
'       - 2: Debug.Print i every pass
'       - 3: If BENCH10_DEBUG Then Debug.Print i (Const False)
'       - 4: #If BENCH10_TRACE Then Debug.Print i (#Const False)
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
'   BENCH10_DEBUG, BENCH10_TRACE
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here. Prepare clears the status
'   bar before every run of group 5
'
' UPDATED
'   2026-12-05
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
                    If BENCH10_DEBUG Then Debug.Print PassIndex
                Next PassIndex
            Case 4
                For PassIndex = 1 To PRINT_N
                    RootSum = RootSum + Sqr(PassIndex)
                #If BENCH10_TRACE Then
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
        G5_Print = RootSum

End Function

'
'------------------------------------------------------------------------------
'
'                             G6-G7: PERF018, IIF
'
'------------------------------------------------------------------------------
'

Private Function G6_IIf(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                     KEEP POSITIVE VALUES WITH IIF OR IF
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums a(i) where positive, else 0, over IIF_N values, with one
'   form of the choice
'
' WHY THIS EXISTS
'   Measures PERF018 (IIf inside a loop) against If and Boolean arithmetic
'
' INPUTS
'   v
'     The form:
'       - 1: If a(i) > 0 Then x = a(i) Else x = 0
'       - 2: x = IIf(a(i) > 0, a(i), 0)
'       - 3: x = -(a(i) > 0) * a(i) (Boolean arithmetic)
'
' RETURNS
'   The sum of the positive values of m_Dbl
'
' BEHAVIOR
'   Runs the loop of the variant over m_Dbl
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Dbl
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex   As Long     'Current pass
    Dim PassSum     As Double   'Sum of the values chosen
    Dim PassValue   As Double   'Value chosen in this pass

'------------------------------------------------------------------------------
' CHOOSE AND SUM
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To IIF_N
                    If m_Dbl(PassIndex) > 0 Then PassValue = m_Dbl(PassIndex) Else PassValue = 0
                    PassSum = PassSum + PassValue
                Next PassIndex
            Case 2
                For PassIndex = 1 To IIF_N
                    PassValue = IIf(m_Dbl(PassIndex) > 0, m_Dbl(PassIndex), 0)
                    PassSum = PassSum + PassValue
                Next PassIndex
            Case 3
                For PassIndex = 1 To IIF_N
                    PassValue = -(m_Dbl(PassIndex) > 0) * m_Dbl(PassIndex)
                    PassSum = PassSum + PassValue
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values chosen
        G6_IIf = PassSum

End Function

Private Function G7_IIfCall(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                    CHOOSE WITH A CALL IN THE OTHER BRANCH
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums a(i) where positive, else a(i) * a(i) + 1, over IIF_N
'   values, with one form of the choice
'
' WHY THIS EXISTS
'   Measures PERF018 when the branch not taken calls a function: IIf
'   evaluates both branches on every pass
'
' INPUTS
'   v
'     The form:
'       - 1: If ... Else x = f(a(i)) (f only when needed)
'       - 2: x = IIf(a(i) > 0, a(i), f(a(i))) (f every pass)
'       - 3: x = IIf(a(i) > 0, a(i), a(i) * a(i) + 1) (inline)
'
' RETURNS
'   The sum of the values chosen
'
' BEHAVIOR
'   Runs the loop of the variant over m_Dbl
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Dbl, SquarePlusOne
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex   As Long     'Current pass
    Dim PassSum     As Double   'Sum of the values chosen
    Dim PassValue   As Double   'Value chosen in this pass

'------------------------------------------------------------------------------
' CHOOSE AND SUM
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To IIF_N
                    If m_Dbl(PassIndex) > 0 Then PassValue = m_Dbl(PassIndex) Else _
                        PassValue = SquarePlusOne(m_Dbl(PassIndex))
                    PassSum = PassSum + PassValue
                Next PassIndex
            Case 2
                For PassIndex = 1 To IIF_N
                    PassValue = IIf(m_Dbl(PassIndex) > 0, m_Dbl(PassIndex), SquarePlusOne(m_Dbl(PassIndex)))
                    PassSum = PassSum + PassValue
                Next PassIndex
            Case 3
                For PassIndex = 1 To IIF_N
                    PassValue = IIf(m_Dbl(PassIndex) > 0, m_Dbl(PassIndex), _
                        m_Dbl(PassIndex) * m_Dbl(PassIndex) + 1)
                    PassSum = PassSum + PassValue
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values chosen
        G7_IIfCall = PassSum

End Function

Private Function SquarePlusOne(ByVal x As Double) As Double

'
'------------------------------------------------------------------------------
'                               SQUARE PLUS ONE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns x * x + 1: the function call of group 7
'
' INPUTS
'   x
'     The value
'
' RETURNS
'   x * x + 1
'
' NOTES
'   Called inside the timed loops of group 7
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Square, plus one
        SquarePlusOne = x * x + 1

End Function

'
'------------------------------------------------------------------------------
'
'                      G8-G9: PERF024, THE LOOP CONDITION
'
'------------------------------------------------------------------------------
'

Private Function G8_Cond(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                      LOOP WITH A BOUND IN THE CONDITION
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums the COND_N values of m_Arr with one form of loop bound
'
' WHY THIS EXISTS
'   Measures PERF024 (a loop condition re-evaluated on each pass) for
'   UBound and Len against a For and a local copy
'
' INPUTS
'   v
'     The form:
'       - 1: For i = 1 To UBound(a) (bound read once)
'       - 2: Do While i <= UBound(a)
'       - 3: last = UBound(a), Do While i <= last
'       - 4: Do While i <= Len(s) (s as long as a)
'       - 5: last = Len(s), Do While i <= last
'
' RETURNS
'   The sum of m_Arr
'
' BEHAVIOR
'   Runs the loop of the variant over m_Arr; variants 4 and 5 take their
'   bound from m_Text, which has as many characters as m_Arr has items
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Arr, m_Text
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex   As Long     'Current pass
    Dim LastBound   As Long     'Bound copied before the loop
    Dim PassSum     As Double   'Sum of the values

'------------------------------------------------------------------------------
' SUM THE ARRAY
'------------------------------------------------------------------------------
    'Start at the first item
        PassIndex = 1
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To UBound(m_Arr)
                    PassSum = PassSum + m_Arr(PassIndex)
                Next PassIndex
            Case 2
                Do While PassIndex <= UBound(m_Arr)
                    PassSum = PassSum + m_Arr(PassIndex)
                    PassIndex = PassIndex + 1
                Loop
            Case 3
                LastBound = UBound(m_Arr)
                Do While PassIndex <= LastBound
                    PassSum = PassSum + m_Arr(PassIndex)
                    PassIndex = PassIndex + 1
                Loop
            Case 4
                Do While PassIndex <= Len(m_Text)
                    PassSum = PassSum + m_Arr(PassIndex)
                    PassIndex = PassIndex + 1
                Loop
            Case 5
                LastBound = Len(m_Text)
                Do While PassIndex <= LastBound
                    PassSum = PassSum + m_Arr(PassIndex)
                    PassIndex = PassIndex + 1
                Loop
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values
        G8_Cond = PassSum

End Function

Private Function G9_ObjCond(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                    LOOP WITH A BOUND READ FROM AN OBJECT
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums 1 To OBJCOND_N with the bound read from an object in the
'   loop condition, or copied once
'
' WHY THIS EXISTS
'   Measures PERF024 when the condition calls out: Collection.Count, a
'   late-bound Dictionary.Count and the sheet
'
' INPUTS
'   v
'     The form:
'       - 1: last = col.Count, Do While i <= last
'       - 2: Do While i <= col.Count (Collection)
'       - 3: Do While i <= d.Count (Dictionary, late bound)
'       - 4: Do While i <= ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
'       - 5: Do While i <= ws.UsedRange.Rows.Count
'
' RETURNS
'   The sum of 1 To OBJCOND_N
'
' BEHAVIOR
'   Runs the loop of the variant; every bound equals OBJCOND_N
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Col, m_Dict, m_WsLoop
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex   As Long         'Current pass
    Dim LastBound   As Long         'Bound copied before the loop
    Dim PassSum     As Double       'Sum of the pass numbers
    Dim LoopSheet   As Worksheet    'BENCH10_LOOP

'------------------------------------------------------------------------------
' SUM THE PASSES
'------------------------------------------------------------------------------
    'The sheet and the first pass
        Set LoopSheet = m_WsLoop
        PassIndex = 1
    'One loop per form
        Select Case v
            Case 1
                LastBound = m_Col.Count
                Do While PassIndex <= LastBound
                    PassSum = PassSum + PassIndex
                    PassIndex = PassIndex + 1
                Loop
            Case 2
                Do While PassIndex <= m_Col.Count
                    PassSum = PassSum + PassIndex
                    PassIndex = PassIndex + 1
                Loop
            Case 3
                Do While PassIndex <= m_Dict.Count
                    PassSum = PassSum + PassIndex
                    PassIndex = PassIndex + 1
                Loop
            Case 4
                Do While PassIndex <= LoopSheet.Cells(LoopSheet.Rows.Count, 1).End(xlUp).Row
                    PassSum = PassSum + PassIndex
                    PassIndex = PassIndex + 1
                Loop
            Case 5
                Do While PassIndex <= LoopSheet.UsedRange.Rows.Count
                    PassSum = PassSum + PassIndex
                    PassIndex = PassIndex + 1
                Loop
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the pass numbers
        G9_ObjCond = PassSum

End Function

'
'------------------------------------------------------------------------------
'
'             G10: PERF011, AN OBJECT PER PASS AGAINST ONE REUSED
'
'------------------------------------------------------------------------------
'

Private Function G10_Objects(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         USE AN OBJECT ON EVERY PASS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: OBJ_N passes that each use a Dictionary, a Collection or a
'   FileSystemObject, created on every pass or created once and reused
'
' WHY THIS EXISTS
'   Measures PERF011 (an object created inside a loop) against one object
'   reused
'
' INPUTS
'   v
'     The form:
'       - 1: CreateObject("Scripting.Dictionary") every pass
'       - 2: one Dictionary, RemoveAll every pass
'       - 3: New Collection every pass
'       - 4: one Collection, Remove 1 every pass
'       - 5: CreateObject("Scripting.FileSystemObject") every pass
'       - 6: one FileSystemObject
'
' RETURNS
'   The sum of the pass numbers, read back through the object
'
' BEHAVIOR
'   Runs the loop of the variant; each pass stores or parses the pass
'   number with the object and adds what it reads back
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   Scripting.Dictionary and Scripting.FileSystemObject (late bound)
'
' NOTES
'   Timed code: its statements are the ones published for run K. No Const
'   PROC_NAME and no Case Else are added here. Creation and release are
'   timed together
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex       As Long         'Current pass
    Dim PassSum         As Double       'Sum of the values read back
    Dim PassDict        As Object       'Scripting.Dictionary
    Dim PassCollection  As Collection   'Collection
    Dim FileSystem      As Object       'Scripting.FileSystemObject

'------------------------------------------------------------------------------
' USE THE OBJECTS
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To OBJ_N
                    Set PassDict = CreateObject("Scripting.Dictionary")
                    PassDict.Add "k", PassIndex
                    PassSum = PassSum + PassDict.Item("k")
                Next PassIndex
            Case 2
                Set PassDict = CreateObject("Scripting.Dictionary")
                For PassIndex = 1 To OBJ_N
                    PassDict.RemoveAll
                    PassDict.Add "k", PassIndex
                    PassSum = PassSum + PassDict.Item("k")
                Next PassIndex
            Case 3
                For PassIndex = 1 To OBJ_N
                    Set PassCollection = New Collection
                    PassCollection.Add PassIndex
                    PassSum = PassSum + PassCollection(1)
                Next PassIndex
            Case 4
                Set PassCollection = New Collection
                For PassIndex = 1 To OBJ_N
                    PassCollection.Add PassIndex
                    PassSum = PassSum + PassCollection(1)
                    PassCollection.Remove 1
                Next PassIndex
            Case 5
                For PassIndex = 1 To OBJ_N
                    Set FileSystem = CreateObject("Scripting.FileSystemObject")
                    PassSum = PassSum + CDbl(FileSystem.GetBaseName(CStr(PassIndex) & ".txt"))
                Next PassIndex
            Case 6
                Set FileSystem = CreateObject("Scripting.FileSystemObject")
                For PassIndex = 1 To OBJ_N
                    PassSum = PassSum + CDbl(FileSystem.GetBaseName(CStr(PassIndex) & ".txt"))
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values read back
        G10_Objects = PassSum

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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_BookBench10.Median"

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
'   2026-12-05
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
'   2026-12-05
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
'   2026-12-05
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
'   2026-12-05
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
'   that Excel stores it as text, adds a sheet named BENCH10_hhnnss, writes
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench10.WriteSheet"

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
        ResultSheet.Name = "BENCH10_" & Format$(Now, "hhnnss")
        ResultSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
        ResultSheet.Cells.Font.Name = "Consolas"
        ResultSheet.Columns(1).ColumnWidth = 140

End Sub

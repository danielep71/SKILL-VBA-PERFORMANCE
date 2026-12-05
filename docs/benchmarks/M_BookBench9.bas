Attribute VB_Name = "M_BookBench9"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench9
'------------------------------------------------------------------------------
' PURPOSE
'   Times formulas, lookups and recalculation for the checker rules PERF007,
'   PERF008, PERF010, PERF013 and PERF021 (measurement run J)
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
'   BENCH9_RunAll checks that no other Excel or GitHub runner job is busy,
'   prints a FACTS section, times every group (1 warm-up + 5 measured runs,
'   order alternated) and writes everything to the Immediate window and a
'   new sheet. BENCH9_RunAllForce skips the busy check. Expect 2-5 minutes
'
'   It works only on five scratch sheets named BENCH9_LOOK, BENCH9_EVAL,
'   BENCH9_CALC, BENCH9_UDF and BENCH9_GUARD, deleted at the end. Excel
'   switches between them during the run. Groups 6 and 7 turn automatic
'   calculation and events on for a moment; the run restores the settings
'   it found at the end
'
'   Groups:
'     - 1-3: lookups of keys in a sorted two-column table of 1,000, 10,000
'       and 100,000 rows, half of the keys missing: VLookup, Match, Find,
'       Match on sorted keys, a Dictionary and a binary search
'     - 4: a per-row calculation with Evaluate, the [B1] shorthand, a cell
'       read per row, plain VBA and one Evaluate over the block
'     - 5: Calculate after each of 300 writes against once at the end
'     - 6: 100 writes to unrelated cells on a sheet with 500 user-defined
'       functions, volatile or not
'     - 7: 1,000 writes to cells that formulas depend on, with a change
'       handler listening, under each guard
'
'   Before every timed run an untimed step resets the data; after it, an
'   untimed step checks the result. Every run, warm-up included, is
'   compared with the warm-up result of the first variant: a variant that
'   differs in any run is reported as DIFFERENT, with the first differing
'   value
'
' ERROR POLICY
'   BENCH9_Run reports a runtime error as an ERROR line, then deletes the
'   scratch sheets, restores the application settings and writes the result
'   sheet. The pre-flight returns -1 for a WMI query that fails. Cleanup and
'   the result sheet are best-effort
'
' DEPENDENCIES
'   Excel object model; the class cBench9Events (a change handler that only
'   counts); kernel32 QueryPerformanceCounter and QueryPerformanceFrequency;
'   WMI (winmgmts) for the pre-flight; Scripting.Dictionary, late bound
'
' NOTES
'   Import M_BookBench9.bas AND cBench9Events.cls into an empty
'   macro-enabled workbook, save it, then run BENCH9_RunAll (Alt+F8)
'
'   The two Public functions BENCH9_Udf and BENCH9_UdfV are the user-defined
'   functions that group 6 puts in cells; do not call them yourself. Cell
'   formulas call them by name
'
'   The volatile UDF cells exist only in group 6 and in the variants of
'   groups 5 and 7 that name them: Application.Calculate and automatic mode
'   also recalculate volatile cells on other sheets, which would hide the
'   cost measured in groups 5 and 7
'
'   The timings of this module are published in docs/RECOMMENDATIONS.md
'   (run J): a change to what a timed variant executes invalidates them.
'   The checker reports PERF021 on groups 5-7 because their guards are set
'   by the harness that calls them; that report is a documented limit of
'   the checker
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
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Table sizes and lookups of groups 1-3
    Private Const LOOK_S    As Long = 1000      'Rows of the table of group 1
    Private Const LOOK_M    As Long = 10000     'Rows of the table of group 2
    Private Const LOOK_L    As Long = 100000    'Rows of the table of group 3
    Private Const KEYS_S    As Long = 1000      'Lookups into the 1,000-row table
    Private Const KEYS_M    As Long = 500       'Lookups into the 10,000-row table
    Private Const KEYS_L    As Long = 100       'Lookups into the 100,000-row table

    'Sizes of groups 4-7
    Private Const EVAL_ROWS     As Long = 2000  'Rows of group 4
    Private Const CALC_ROWS     As Long = 2000  'Inputs and formulas of group 5
    Private Const CALC_WRITES   As Long = 300   'Writes per run of group 5
    Private Const UDF_CELLS     As Long = 500   'UDF cells of group 6 and FACTS
    Private Const UDF_WRITES    As Long = 100   'Writes per run of group 6
    Private Const GUARD_ROWS    As Long = 1000  'Rows and writes of group 7

    'Harness
    Private Const RUNS          As Long = 5     'Measured runs per variant, after the warm-up
    Private Const GROUPS        As Long = 7     'Number of groups
    Private Const MAX_VARIANTS  As Long = 7     'Most variants in one group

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

    'Scratch sheets and data
    Private m_WsLook        As Worksheet        'Groups 1-3
    Private m_WsEval        As Worksheet        'Group 4
    Private m_WsCalc        As Worksheet        'Group 5
    Private m_WsUdf         As Worksheet        'Group 6
    Private m_WsGuard       As Worksheet        'Group 7
    Private m_Keys(1 To 3)  As Variant          'Lookup keys per table size
    Private m_Init()        As Variant          '1..CALC_ROWS, reset of inputs
    Private m_Events        As cBench9Events    'Change handler that counts events
    Private m_Lines         As Collection       'Every printed line, for the result sheet

'------------------------------------------------------------------------------
' PUBLIC STATE
'------------------------------------------------------------------------------
    Public m_UdfCalls   As Double   'Counted by the two UDFs


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH9_RunAll()

'
'------------------------------------------------------------------------------
'                   RUN THE BENCHMARK IF THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run J when the pre-flight finds the machine idle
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
'   Calls BENCH9_Run with Force = False: on a busy machine the run stops
'   after the pre-flight line
'
' ERROR POLICY
'   None raised: BENCH9_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH9_Run
'
' NOTES
'   BENCH9_RunAllForce runs even on a busy machine
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH9_Run False

End Sub

Public Sub BENCH9_RunAllForce()

'
'------------------------------------------------------------------------------
'                RUN THE BENCHMARK EVEN IF THE MACHINE IS BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run J without stopping on a busy pre-flight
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
'   Calls BENCH9_Run with Force = True
'
' ERROR POLICY
'   None raised: BENCH9_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH9_Run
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
        BENCH9_Run True

End Sub

'
'------------------------------------------------------------------------------
'
'                 USER-DEFINED FUNCTIONS OF GROUP 6 AND FACTS
'
'------------------------------------------------------------------------------
'

Public Function BENCH9_Udf(ByVal x As Double) As Double

'
'------------------------------------------------------------------------------
'                         DOUBLE A VALUE, NOT VOLATILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns twice its argument and counts the call
'
' WHY THIS EXISTS
'   Group 6 and FACTS put =BENCH9_Udf(RC1) in cells to measure how often
'   Excel recalculates a user-defined function that is not volatile
'
' INPUTS
'   x
'     The value to double, read from column A by the cell formula
'
' RETURNS
'   x * 2
'
' BEHAVIOR
'   Adds 1 to m_UdfCalls, then returns x * 2
'
' ERROR POLICY
'   None: it raises nothing of its own
'
' DEPENDENCIES
'   m_UdfCalls
'
' NOTES
'   Called from worksheet formulas by name: its name must not change. Do
'   not call it yourself
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COUNT THE CALL
'------------------------------------------------------------------------------
    'Count every evaluation
        m_UdfCalls = m_UdfCalls + 1

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Double the argument
        BENCH9_Udf = x * 2

End Function

Public Function BENCH9_UdfV(ByVal x As Double) As Double

'
'------------------------------------------------------------------------------
'                           DOUBLE A VALUE, VOLATILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns twice its argument and counts the call, as a volatile function
'
' WHY THIS EXISTS
'   Groups 5-7 and FACTS put =BENCH9_UdfV(RC1) in cells to measure what
'   Application.Volatile costs on every write and every Calculate
'
' INPUTS
'   x
'     The value to double, read from column A by the cell formula
'
' RETURNS
'   x * 2
'
' BEHAVIOR
'   Marks the function volatile, adds 1 to m_UdfCalls, then returns x * 2
'
' ERROR POLICY
'   None: it raises nothing of its own
'
' DEPENDENCIES
'   Application.Volatile; m_UdfCalls
'
' NOTES
'   Called from worksheet formulas by name: its name must not change. Do
'   not call it yourself. The checker reports PERF013 here on purpose
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' MARK VOLATILE
'------------------------------------------------------------------------------
    'Recalculate this function on every calculation
        Application.Volatile True

'------------------------------------------------------------------------------
' COUNT THE CALL
'------------------------------------------------------------------------------
    'Count every evaluation
        m_UdfCalls = m_UdfCalls + 1

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Double the argument
        BENCH9_UdfV = x * 2

End Function

'
'------------------------------------------------------------------------------
'
'                                   HARNESS
'
'------------------------------------------------------------------------------
'

Private Sub BENCH9_Run(ByVal Force As Boolean)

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
'   - prints the Excel version and runs the pre-flight; stops there when
'     the machine is busy and Force is False
'   - turns screen updating and events off and calculation to manual,
'     builds the scratch sheets and prints FACTS
'   - per group: one warm-up run of every variant, whose checksums are the
'     reference; then RUNS measured runs in alternating order, each one
'     prepared and checked outside the timed span; then one table row per
'     variant with the median, ns per operation, the ratio to the fastest,
'     the spread and the result
'   - at the end deletes the scratch sheets, restores the three settings
'     and writes every line to a new sheet
'
' ERROR POLICY
'   A runtime error prints an ERROR line and resumes at the cleanup, so
'   the settings are restored and the result sheet written in every case
'
' DEPENDENCIES
'   Preflight, Setup, Facts, Prepare, RunCase, Verify, RestoreHarness,
'   Median, MinOf, MaxOf, Bitness, Pad, PadL, Say, CleanupAll, WriteSheet,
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
    Const PROC_NAME             As String = "M_BookBench9.BENCH9_Run"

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
    'Start the output with the date and the Excel version
        Set m_Lines = New Collection
        Say "M_BookBench9  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' SET UP THE RUN
'------------------------------------------------------------------------------
    'Screen off, events off, calculation manual for the whole run
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the scratch sheets, print FACTS and read the counter frequency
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
            RestoreHarness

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
    'Delete the scratch sheets and restore the settings found on entry
        CleanupAll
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

Private Sub RestoreHarness()

'
'------------------------------------------------------------------------------
'                          RESTORE THE HARNESS STATE
'------------------------------------------------------------------------------
' PURPOSE
'   Turns screen updating and events off and calculation to manual: the
'   state every group starts from and every timed run leaves behind
'
' NOTES
'   Called at the end of G7_Guard, inside the timed span; the calculation
'   mode is written only when it is not manual already
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Screen and events off
        Application.ScreenUpdating = False
        Application.EnableEvents = False
    'Manual calculation, set only when needed
        If Application.Calculation <> xlCalculationManual Then
            Application.Calculation = xlCalculationManual
        End If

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
'   Prints the behaviour that run J relies on: what Evaluate reads, how
'   approximate and failed lookups answer, how often UDFs recalculate and
'   how many change events a write raises
'
' WHY THIS EXISTS
'   The timed groups compare forms that do not always give the same
'   answer; these lines record where they differ
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Application.Evaluate("A1") and [A1] with BENCH9_LOOK active, against
'     m_WsEval.Evaluate("A1")
'   - VLookup with True and False on unsorted keys and on descending keys
'   - a missing key with Application.VLookup (an error value) and with
'     WorksheetFunction.VLookup (a runtime error, caught)
'   - UDF calls after one write elsewhere in automatic mode, not volatile
'     and volatile; then the volatile cells under Worksheet.Calculate of
'     another sheet and under Application.Calculate
'   - SheetChange events and cells for 10 single-cell writes and for one
'     10-cell block write with events on, and 10 writes with events off
'
' ERROR POLICY
'   The WorksheetFunction.VLookup error is caught on purpose and printed as
'   its number; any other error goes to the caller's handler
'
' DEPENDENCIES
'   ShowVal, UdfCallsAfterOneWrite, SetUdfCells, Say, m_Events (the class
'   cBench9Events), the scratch sheets built by Setup
'
' NOTES
'   Leaves BENCH9_LOOK active, the UDF cells empty, events off and the
'   event counters at zero
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME                         As String = "M_BookBench9.Facts"

    Dim LookupResult                        As Variant  'Result of the lookup that raises
    Dim UnsortedTable(1 To 4, 1 To 2)       As Variant  'Keys 9, 1, 5, 3 with their names
    Dim DescendingTable(1 To 10, 1 To 2)    As Variant  'Keys 10 down to 1 with their names
    Dim ErrorNumber                         As Long     'Err.Number of WorksheetFunction.VLookup
    Dim RowIndex                            As Long     'Row of the table or of the write
    Dim UdfCallCount                        As Double   'UDF calls after one write

'------------------------------------------------------------------------------
' PRINT THE TITLE
'------------------------------------------------------------------------------
    'Separate FACTS from the pre-flight lines
        Say vbNullString
        Say "FACTS"

'------------------------------------------------------------------------------
' EVALUATE AND THE ACTIVE SHEET
'------------------------------------------------------------------------------
    'Evaluate and [A1] read the ACTIVE sheet; Worksheet.Evaluate reads its own
        m_WsLook.Activate
        Say "  A1 is 3 on the active sheet, 1 on BENCH9_EVAL: Application.Evaluate(""A1"") -> " & _
            Application.Evaluate("A1").Value2 & "; [A1] -> " & [A1].Value2 & _
            "; m_WsEval.Evaluate(""A1"") -> " & m_WsEval.Evaluate("A1").Value2

'------------------------------------------------------------------------------
' APPROXIMATE LOOKUPS
'------------------------------------------------------------------------------
    'Approximate lookup on unsorted keys
        UnsortedTable(1, 1) = 9
        UnsortedTable(1, 2) = "nine"
        UnsortedTable(2, 1) = 1
        UnsortedTable(2, 2) = "one"
        UnsortedTable(3, 1) = 5
        UnsortedTable(3, 2) = "five"
        UnsortedTable(4, 1) = 3
        UnsortedTable(4, 2) = "three"
        Say "  Keys 9, 1, 5, 3 (unsorted), VLookup(5, ..., True) -> " & _
            ShowVal(Application.VLookup(5, UnsortedTable, 2, True)) & _
            "; with False -> " & ShowVal(Application.VLookup(5, UnsortedTable, 2, False))
    'Approximate lookup on descending keys
        For RowIndex = 1 To 10
            DescendingTable(RowIndex, 1) = 11 - RowIndex
            DescendingTable(RowIndex, 2) = "v" & (11 - RowIndex)
        Next RowIndex
        Say "  Keys 10 down to 1 (descending), VLookup(3, ..., True) -> " & _
            ShowVal(Application.VLookup(3, DescendingTable, 2, True)) & _
            "; with False -> " & ShowVal(Application.VLookup(3, DescendingTable, 2, False)) & _
            " (correct: v3)"

'------------------------------------------------------------------------------
' MISSING KEY
'------------------------------------------------------------------------------
    'Missing key: Application.* returns an error value, WorksheetFunction.* raises
        On Error Resume Next
        LookupResult = Application.WorksheetFunction.VLookup(7, UnsortedTable, 2, False)
        ErrorNumber = Err.Number
        On Error GoTo 0
        Say "  Missing key: Application.VLookup -> " & _
            ShowVal(Application.VLookup(7, UnsortedTable, 2, False)) & _
            "; WorksheetFunction.VLookup -> Err.Number " & ErrorNumber

'------------------------------------------------------------------------------
' UDF RECALCULATION
'------------------------------------------------------------------------------
    'How often the UDFs run after ONE write to an unrelated cell
        UdfCallCount = UdfCallsAfterOneWrite("=BENCH9_Udf(RC1)")
        Say "  " & UDF_CELLS & " cells =BENCH9_Udf(A), one write elsewhere, automatic: " & _
            UdfCallCount & " UDF calls"
        UdfCallCount = UdfCallsAfterOneWrite("=BENCH9_UdfV(RC1)")
        Say "  " & UDF_CELLS & " cells =BENCH9_UdfV(A) (Volatile), one write elsewhere, automatic: " & _
            UdfCallCount & " UDF calls"
    'The volatile cells under Worksheet.Calculate of another sheet
        SetUdfCells "=BENCH9_UdfV(RC1)"
        m_UdfCalls = 0
        m_WsCalc.Calculate
        Say "  Same volatile UDF cells, Worksheet.Calculate of ANOTHER sheet: " & m_UdfCalls & _
            " UDF calls"
    'The volatile cells under Application.Calculate, then empty them
        m_UdfCalls = 0
        Application.Calculate
        Say "  Same volatile UDF cells, Application.Calculate: " & m_UdfCalls & " UDF calls"
        SetUdfCells vbNullString

'------------------------------------------------------------------------------
' CHANGE EVENTS
'------------------------------------------------------------------------------
    'Change events: one per write
        Application.EnableEvents = True
        m_Events.Events = 0
        m_Events.CellsChanged = 0
        For RowIndex = 1 To 10
            m_WsGuard.Cells(RowIndex, 6).Value2 = RowIndex
        Next RowIndex
        Say "  10 single-cell writes, EnableEvents on: " & m_Events.Events & " SheetChange events, " & _
            m_Events.CellsChanged & " cells"
    'Change events: one per block
        m_Events.Events = 0
        m_Events.CellsChanged = 0
        m_WsGuard.Range("F1:F10").Value2 = m_WsGuard.Range("F1:F10").Value2
        Say "  one 10-cell block write, EnableEvents on: " & m_Events.Events & " SheetChange events, " & _
            m_Events.CellsChanged & " cells"
    'Change events with EnableEvents off
        Application.EnableEvents = False
        m_Events.Events = 0
        For RowIndex = 1 To 10
            m_WsGuard.Cells(RowIndex, 6).Value2 = RowIndex
        Next RowIndex
        Say "  10 single-cell writes, EnableEvents off: " & m_Events.Events & " SheetChange events"
    'Clear the cells written and the counters
        m_WsGuard.Range("F1:F10").ClearContents
        m_Events.Events = 0
        m_Events.CellsChanged = 0

End Sub

Private Sub SetUdfCells(ByVal FormulaR1C1 As String)

'
'------------------------------------------------------------------------------
'                         FILL OR EMPTY THE UDF CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the UDF cells of BENCH9_UDF with a formula, or empties them, then
'   calculates
'
' INPUTS
'   FormulaR1C1
'     The R1C1 formula for column B, or an empty string to clear it
'
' NOTES
'   The cells are left empty outside group 6 and the variants that ask for
'   them, so that no volatile cell elsewhere slows a group down
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FILL THE CELLS
'------------------------------------------------------------------------------
    'Clear column B, or write the formula into it
        If Len(FormulaR1C1) = 0 Then
            m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).ClearContents
        Else
            m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).FormulaR1C1 = FormulaR1C1
        End If
    'Calculate the new cells
        Application.Calculate

End Sub

Private Function ShowVal(ByVal x As Variant) As String

'
'------------------------------------------------------------------------------
'                             SHOW A LOOKUP RESULT
'------------------------------------------------------------------------------
' PURPOSE
'   Shows an error value as its name, anything else as text
'
' INPUTS
'   x
'     A lookup result, possibly an error value
'
' RETURNS
'   CStr(x); "#N/A (error value)" for #N/A; "another error value" for any
'   other error value
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Name the error value, or convert the value to text
        If Not IsError(x) Then
            ShowVal = CStr(x)
        ElseIf x = CVErr(xlErrNA) Then
            ShowVal = "#N/A (error value)"
        Else
            ShowVal = "another error value"
        End If

End Function

Private Function UdfCallsAfterOneWrite(ByVal FormulaR1C1 As String) As Double

'
'------------------------------------------------------------------------------
'                       COUNT UDF CALLS AFTER ONE WRITE
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the UDF calls that one write to an unrelated cell causes in
'   automatic calculation mode
'
' INPUTS
'   FormulaR1C1
'     The R1C1 formula for the UDF cells in column B of BENCH9_UDF
'
' RETURNS
'   The number of UDF calls counted during the write to E1
'
' NOTES
'   Leaves calculation manual, E1 empty and the UDF cells filled
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FILL THE UDF CELLS
'------------------------------------------------------------------------------
    'Write and calculate the formulas in manual mode
        Application.Calculation = xlCalculationManual
        m_WsUdf.Range("B1").Resize(UDF_CELLS, 1).FormulaR1C1 = FormulaR1C1
        Application.Calculate

'------------------------------------------------------------------------------
' COUNT ONE WRITE
'------------------------------------------------------------------------------
    'One write to E1 in automatic mode, counted
        Application.Calculation = xlCalculationAutomatic
        m_UdfCalls = 0
        m_WsUdf.Range("E1").Value2 = 1
        UdfCallsAfterOneWrite = m_UdfCalls

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Back to manual, E1 empty
        Application.Calculation = xlCalculationManual
        m_WsUdf.Range("E1").ClearContents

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
    Const PROC_NAME     As String = "M_BookBench9.Preflight"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH9_RunAllForce."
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
    Const PROC_NAME     As String = "M_BookBench9.CpuLoad"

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
'                   BUILD THE SCRATCH SHEETS AND THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Creates the five scratch sheets with their data and formulas, the change
'   handler, and the description of every group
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
'   - deletes and recreates BENCH9_LOOK, BENCH9_EVAL, BENCH9_CALC,
'     BENCH9_UDF and BENCH9_GUARD
'   - LOOK: three sorted tables, key r * 3 and value r * 1.5, in A:B, D:E,
'     G:H. Keys: odd lookups hit a key spread over the table, even ones
'     miss (r * 3 + 1 is never a key)
'   - EVAL: A = row number, B1 = rate 0.5 (exact in binary)
'   - CALC: A = inputs, B = A * 2 + $D$1, C1 = SUM(B), D1 = 1
'   - UDF: A = inputs; B is filled per variant
'   - GUARD: A = inputs, B = A * 2, C1 = SUM(B)
'   - calculates, hooks cBench9Events to the application, and defines the
'     seven groups with their variant labels
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   DeleteSheet, AddSheet, DefineGroup, LookLabels, cBench9Events
'
' NOTES
'   FACTS needs A1 = 1 on BENCH9_EVAL and 3 on BENCH9_LOOK: both hold
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench9.Setup"

    Dim RowIndex        As Long     'Row of a table or block
    Dim TableIndex      As Long     'Table of groups 1-3
    Dim BlockValues()   As Variant  'Block written to a sheet
    Dim TableSizes      As Variant  'Rows of the three tables
    Dim KeyCounts       As Variant  'Lookups into the three tables
    Dim TableRows       As Long     'Rows of the current table
    Dim KeyIndex        As Long     'Current lookup key
    Dim TableKeys()     As Double   'Lookup keys of the current table

'------------------------------------------------------------------------------
' CREATE THE SHEETS
'------------------------------------------------------------------------------
    'Delete any sheet left by an earlier run
        DeleteSheet "BENCH9_LOOK"
        DeleteSheet "BENCH9_EVAL"
        DeleteSheet "BENCH9_CALC"
        DeleteSheet "BENCH9_UDF"
        DeleteSheet "BENCH9_GUARD"
    'Create the five scratch sheets
        Set m_WsLook = AddSheet("BENCH9_LOOK")
        Set m_WsEval = AddSheet("BENCH9_EVAL")
        Set m_WsCalc = AddSheet("BENCH9_CALC")
        Set m_WsUdf = AddSheet("BENCH9_UDF")
        Set m_WsGuard = AddSheet("BENCH9_GUARD")

'------------------------------------------------------------------------------
' FILL THE SHEETS
'------------------------------------------------------------------------------
    'LOOK: three sorted tables, key r * 3 and value r * 1.5, in A:B, D:E, G:H.
    'Keys: odd lookups hit a key spread over the table, even ones miss
    '(r * 3 + 1 is never a key)
        TableSizes = Array(LOOK_S, LOOK_M, LOOK_L)
        KeyCounts = Array(KEYS_S, KEYS_M, KEYS_L)
        For TableIndex = 1 To 3
            TableRows = TableSizes(TableIndex - 1)
            ReDim BlockValues(1 To TableRows, 1 To 2)
            For RowIndex = 1 To TableRows
                BlockValues(RowIndex, 1) = RowIndex * 3
                BlockValues(RowIndex, 2) = RowIndex * 1.5
            Next RowIndex
            m_WsLook.Cells(1, 3 * TableIndex - 2).Resize(TableRows, 2).Value2 = BlockValues
            ReDim TableKeys(1 To KeyCounts(TableIndex - 1))
            For KeyIndex = 1 To KeyCounts(TableIndex - 1)
                RowIndex = 1 + ((CDbl(KeyIndex) * 7919) Mod TableRows)
                If KeyIndex Mod 2 = 1 Then TableKeys(KeyIndex) = RowIndex * 3 Else _
                    TableKeys(KeyIndex) = RowIndex * 3 + 1
            Next KeyIndex
            m_Keys(TableIndex) = TableKeys
        Next TableIndex
    'EVAL: A = row number, B1 = rate 0.5 (exact in binary)
        ReDim BlockValues(1 To EVAL_ROWS, 1 To 1)
        For RowIndex = 1 To EVAL_ROWS
            BlockValues(RowIndex, 1) = RowIndex
        Next RowIndex
        m_WsEval.Range("A1").Resize(EVAL_ROWS, 1).Value2 = BlockValues
        m_WsEval.Range("B1").Value2 = 0.5
    'FACTS needs A1 = 1 here and 3 on BENCH9_LOOK: both hold
    'CALC: A = inputs, B = A * 2 + $D$1, C1 = SUM(B), D1 = 1
        ReDim m_Init(1 To CALC_ROWS, 1 To 1)
        For RowIndex = 1 To CALC_ROWS
            m_Init(RowIndex, 1) = RowIndex
        Next RowIndex
        m_WsCalc.Range("A1").Resize(CALC_ROWS, 1).Value2 = m_Init
        m_WsCalc.Range("D1").Value2 = 1
        m_WsCalc.Range("B1").Resize(CALC_ROWS, 1).FormulaR1C1 = "=RC1*2+R1C4"
        m_WsCalc.Range("C1").Formula = "=SUM(B1:B" & CALC_ROWS & ")"
    'UDF: A = inputs; B is filled per variant
        m_WsUdf.Range("A1").Resize(UDF_CELLS, 1).Value2 = _
            m_WsCalc.Range("A1").Resize(UDF_CELLS, 1).Value2
    'GUARD: A = inputs, B = A * 2, C1 = SUM(B)
        m_WsGuard.Range("A1").Resize(GUARD_ROWS, 1).Value2 = _
            m_WsCalc.Range("A1").Resize(GUARD_ROWS, 1).Value2
        m_WsGuard.Range("B1").Resize(GUARD_ROWS, 1).FormulaR1C1 = "=RC1*2"
        m_WsGuard.Range("C1").Formula = "=SUM(B1:B" & GUARD_ROWS & ")"
        Application.Calculate

'------------------------------------------------------------------------------
' HOOK THE CHANGE HANDLER
'------------------------------------------------------------------------------
    'Count the SheetChange events of the application
        Set m_Events = New cBench9Events
        Set m_Events.App = Application

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1-3: lookups by table size
        For TableIndex = 1 To 3
            DefineGroup TableIndex, Format$(KeyCounts(TableIndex - 1), "#,##0") & _
                " lookups in a sorted table of " & _
                Format$(TableSizes(TableIndex - 1), "#,##0") & " rows, half missing", _
                TableSizes(TableIndex - 1), KeyCounts(TableIndex - 1), True, LookLabels()
        Next TableIndex
    'Group 4: Evaluate
        DefineGroup 4, "value * rate for 2,000 rows, rate in B1", EVAL_ROWS, EVAL_ROWS, True, _
            Array("ws.Evaluate(""A"" & r & ""*$B$1"") per row", _
                  "array, rate = [B1] per row", _
                  "array, rate = ws.Range(""B1"").Value2 per row", _
                  "array, rate read once", _
                  "one ws.Evaluate(""A1:A2000*$B$1"")")
    'Group 5: Calculate
        DefineGroup 5, "300 writes, 2,000 formulas depend on them, manual mode", CALC_ROWS, _
            CALC_WRITES, True, _
            Array("Application.Calculate after each write", _
                  "Worksheet.Calculate after each write", _
                  "Cells(r, 2).Calculate after each write", _
                  "one Application.Calculate after the loop", _
                  "automatic calculation during the writes", _
                  "one block write, one Application.Calculate", _
                  "Application.Calculate per write, +500 volatile UDFs elsewhere")
    'Group 6: volatile UDFs
        DefineGroup 6, "100 writes to unrelated cells, 500 UDF cells", UDF_CELLS, UDF_WRITES, True, _
            Array("UDF not volatile, automatic", _
                  "UDF Application.Volatile, automatic", _
                  "native volatile formula (+RAND()*0), automatic", _
                  "UDF Volatile, manual, one Calculate at the end")
    'Group 7: application-state guards
        DefineGroup 7, "1,000 writes, formulas depend on them, change handler on", GUARD_ROWS, _
            GUARD_ROWS, True, _
            Array("no guard (screen, automatic, events)", _
                  "ScreenUpdating off only", _
                  "Calculation manual only, Calculate at the end", _
                  "EnableEvents off only", _
                  "all three off, Calculate at the end", _
                  "all three off, one block write", _
                  "no guard, +500 volatile UDFs on another sheet")

End Sub

Private Function LookLabels() As Variant

'
'------------------------------------------------------------------------------
'                          LABEL THE LOOKUP VARIANTS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the labels of the six variants of groups 1-3
'
' RETURNS
'   A zero-based Variant array of six labels, in the order of G_Lookup
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'One label per variant of G_Lookup
        LookLabels = Array("Application.VLookup(k, table, 2, False)", _
                           "Application.Match(k, keys, 0), Cells(pos, 2)", _
                           "keys.Find(k, LookAt:=xlWhole), Offset(0, 1)", _
                           "Application.Match(k, keys, 1) on sorted keys", _
                           "one read, Dictionary built, lookups in memory", _
                           "one read, binary search in the array")

End Function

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
'                 DELETE THE SCRATCH SHEETS AND FREE THE DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Releases the change handler, deletes the five scratch sheets and frees
'   the module-level data
'
' WHY THIS EXISTS
'   The run must leave the workbook as it found it, after an error too
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Unhooks and releases m_Events, sets calculation to manual, deletes the
'   scratch sheets, releases the sheet references, empties the lookup keys
'   and erases the group 5 inputs
'
' ERROR POLICY
'   Best-effort: every error is ignored
'
' DEPENDENCIES
'   DeleteSheet
'
' NOTES
'   Called from the exit path of BENCH9_Run, which restores the
'   calculation mode found on entry afterwards
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench9.CleanupAll"

    Dim TableIndex      As Long     'Lookup key array to empty

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' RELEASE THE CHANGE HANDLER
'------------------------------------------------------------------------------
    'Unhook and release the handler
        If Not m_Events Is Nothing Then Set m_Events.App = Nothing
        Set m_Events = Nothing

'------------------------------------------------------------------------------
' DELETE THE SCRATCH SHEETS
'------------------------------------------------------------------------------
    'Manual calculation, then delete the sheets
        Application.Calculation = xlCalculationManual
        DeleteSheet "BENCH9_LOOK"
        DeleteSheet "BENCH9_EVAL"
        DeleteSheet "BENCH9_CALC"
        DeleteSheet "BENCH9_UDF"
        DeleteSheet "BENCH9_GUARD"
    'Release the sheet references
        Set m_WsLook = Nothing
        Set m_WsEval = Nothing
        Set m_WsCalc = Nothing
        Set m_WsUdf = Nothing
        Set m_WsGuard = Nothing

'------------------------------------------------------------------------------
' FREE THE DATA
'------------------------------------------------------------------------------
    'Empty the lookup keys and erase the inputs
        For TableIndex = 1 To 3
            m_Keys(TableIndex) = Empty
        Next TableIndex
        Erase m_Init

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

Private Sub Prepare(ByVal g As Long, ByVal v As Long)

'
'------------------------------------------------------------------------------
'                           RESET BEFORE A TIMED RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: resets what the next timed run changes
'
' WHY THIS EXISTS
'   Every run of a variant must start from the same data and state, so
'   that the runs compare and the checksums match
'
' INPUTS
'   g
'     The group of the next run
'
'   v
'     The variant of the next run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Restores the harness state, then:
'     - group 4: activates BENCH9_EVAL, since [B1] reads the active sheet
'     - group 5: fills the volatile UDF cells for variant 7, empties them
'       otherwise, writes the inputs back and calculates
'     - group 6: clears the cells written, fills the UDF cells for the
'       variant and turns calculation automatic for variants 1-3
'     - group 7: fills the volatile UDF cells for variant 7, empties them
'       otherwise, activates BENCH9_GUARD, writes the inputs back,
'       calculates and zeroes the event counters
'     - groups 1-3: nothing more
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   RestoreHarness, SetUdfCells, m_Events
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET
'------------------------------------------------------------------------------
    'Start from the harness state
        RestoreHarness
    'Reset what the group needs
        Select Case g
            Case 4
                '[B1] reads the active sheet
                m_WsEval.Activate
            Case 5
                If v = 7 Then SetUdfCells "=BENCH9_UdfV(RC1)" Else SetUdfCells vbNullString
                m_WsCalc.Range("A1").Resize(CALC_ROWS, 1).Value2 = m_Init
                Application.Calculate
            Case 6
                m_WsUdf.Range("E1").Resize(UDF_WRITES, 1).ClearContents
                Select Case v
                    Case 1
                        SetUdfCells "=BENCH9_Udf(RC1)"
                    Case 3
                        SetUdfCells "=RC1*2+RAND()*0"
                    Case Else
                        SetUdfCells "=BENCH9_UdfV(RC1)"
                End Select
                If v <= 3 Then Application.Calculation = xlCalculationAutomatic
            Case 7
                If v = 7 Then SetUdfCells "=BENCH9_UdfV(RC1)" Else SetUdfCells vbNullString
                m_WsGuard.Activate
                Application.Goto m_WsGuard.Range("A1"), True
                m_WsGuard.Range("A1").Resize(GUARD_ROWS, 1).Value2 = _
                    m_WsCalc.Range("A1").Resize(GUARD_ROWS, 1).Value2
                Application.Calculate
                m_Events.Events = 0
                m_Events.CellsChanged = 0
            Case Else
                'Groups 1-3 change nothing that needs a reset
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
'   faster form that computes something else is reported
'
' INPUTS
'   g
'     The group of the run
'
'   RunResult
'     The value the timed function returned
'
' RETURNS
'   - group 5: twice the sum of column B minus C1 of BENCH9_CALC, which
'     differs when the SUM in C1 is stale
'   - group 6: the sum of the UDF cells plus the sum of the cells written
'   - group 7: twice the sum of column B minus C1 of BENCH9_GUARD
'   - other groups: RunResult
'
' BEHAVIOR
'   Computes the checksum, then restores the harness state
'
' ERROR POLICY
'   None of its own: a worksheet function error goes to the caller's handler
'
' DEPENDENCIES
'   WorksheetFunction.Sum, RestoreHarness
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
    Const PROC_NAME     As String = "M_BookBench9.Verify"

    Dim SheetFunctions  As WorksheetFunction    'Application.WorksheetFunction

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Checksum of the sheet the group writes, or the returned value
        Set SheetFunctions = Application.WorksheetFunction
        Select Case g
            Case 5
                Verify = SheetFunctions.Sum(m_WsCalc.Range("B1").Resize(CALC_ROWS, 1)) * 2 - _
                         m_WsCalc.Range("C1").Value2
            Case 6
                Verify = SheetFunctions.Sum(m_WsUdf.Range("B1").Resize(UDF_CELLS, 1)) + _
                         SheetFunctions.Sum(m_WsUdf.Range("E1").Resize(UDF_WRITES, 1))
            Case 7
                Verify = SheetFunctions.Sum(m_WsGuard.Range("B1").Resize(GUARD_ROWS, 1)) * 2 - _
                         m_WsGuard.Range("C1").Value2
            Case Else
                Verify = RunResult
        End Select

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Back to the harness state
        RestoreHarness

End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                               RUN ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one variant of one group: the call that is timed
'
' INPUTS
'   g
'     The group, 1 to 7
'
'   v
'     The variant of the group
'
' RETURNS
'   The value the group function returns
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
            Case 1 To 3
                RunCase = G_Lookup(g, v)
            Case 4
                RunCase = G4_Evaluate(v)
            Case 5
                RunCase = G5_Calculate(v)
            Case 6
                RunCase = G6_Volatile(v)
            Case 7
                RunCase = G7_Guard(v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                    G1-G3: PERF007, LOOKUPS BY TABLE SIZE
'
'------------------------------------------------------------------------------
'

Private Function G_Lookup(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        LOOK UP THE KEYS OF ONE TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: looks up every key of one table size with one lookup form and
'   sums the values found
'
' WHY THIS EXISTS
'   Measures PERF007 (a lookup repeated inside a loop) against the forms
'   that replace it, at 1,000, 10,000 and 100,000 rows
'
' INPUTS
'   g
'     The group, 1 to 3: selects the table and its keys
'
'   v
'     The lookup form:
'       - 1: Application.VLookup, exact
'       - 2: Application.Match, exact, then Cells of the value column
'       - 3: Range.Find on the key column, then Offset
'       - 4: Application.Match(k, keys, 1) on sorted keys, then a check
'         that the key found is the key sought
'       - 5: one read of the table, a Dictionary built, lookups in memory
'       - 6: one read of the table, a binary search in the array
'
' RETURNS
'   The sum of the values found; the missing keys add nothing
'
' BEHAVIOR
'   Reads the table range and the keys, then runs the loop of the variant
'
' ERROR POLICY
'   None of its own: a missing key is skipped, not raised
'
' DEPENDENCIES
'   m_WsLook, m_Keys, m_N, Scripting.Dictionary (late bound)
'
' NOTES
'   Timed code: its statements are the ones published for run J. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim TableRows       As Long     'Rows of the table
    Dim LookupKeys()    As Double   'Keys to look up
    Dim LookupTable     As Range    'Key and value columns
    Dim KeyColumn       As Range    'Key column of the table
    Dim ValueColumn     As Range    'Value column of the table
    Dim KeyIndex        As Long     'Current key
    Dim KeyValue        As Double   'Current key value
    Dim Hit             As Variant  'Lookup result or match position
    Dim FoundCell       As Range    'Cell found by Find
    Dim ValueSum        As Double   'Sum of the values found
    Dim TableValues     As Variant  'Table read into memory
    Dim KeyMap          As Object   'Scripting.Dictionary of the table
    Dim RowIndex        As Long     'Row of the table read
    Dim LowRow          As Long     'Lower bound of the binary search
    Dim HighRow         As Long     'Upper bound of the binary search
    Dim MidRow          As Long     'Middle row of the binary search

'------------------------------------------------------------------------------
' READ THE TABLE
'------------------------------------------------------------------------------
    'The table of the group, its columns and its keys
        TableRows = m_N(g)
        LookupKeys = m_Keys(g)
        Set LookupTable = m_WsLook.Cells(1, 3 * g - 2).Resize(TableRows, 2)
        Set KeyColumn = LookupTable.Columns(1)
        Set ValueColumn = LookupTable.Columns(2)

'------------------------------------------------------------------------------
' LOOK UP EVERY KEY
'------------------------------------------------------------------------------
    'One loop per lookup form
        Select Case v
            Case 1
                For KeyIndex = 1 To UBound(LookupKeys)
                    Hit = Application.VLookup(LookupKeys(KeyIndex), LookupTable, 2, False)
                    If Not IsError(Hit) Then ValueSum = ValueSum + Hit
                Next KeyIndex
            Case 2
                For KeyIndex = 1 To UBound(LookupKeys)
                    Hit = Application.Match(LookupKeys(KeyIndex), KeyColumn, 0)
                    If Not IsError(Hit) Then ValueSum = ValueSum + ValueColumn.Cells(Hit, 1).Value2
                Next KeyIndex
            Case 3
                For KeyIndex = 1 To UBound(LookupKeys)
                    Set FoundCell = KeyColumn.Find(What:=LookupKeys(KeyIndex), _
                                                   After:=KeyColumn.Cells(TableRows, 1), _
                                                   LookIn:=xlValues, LookAt:=xlWhole, _
                                                   SearchOrder:=xlByRows, _
                                                   SearchDirection:=xlNext, MatchCase:=False)
                    If Not FoundCell Is Nothing Then ValueSum = ValueSum + FoundCell.Offset(0, 1).Value2
                Next KeyIndex
            Case 4
                For KeyIndex = 1 To UBound(LookupKeys)
                    KeyValue = LookupKeys(KeyIndex)
                    Hit = Application.Match(KeyValue, KeyColumn, 1)
                    If Not IsError(Hit) Then
                        If KeyColumn.Cells(Hit, 1).Value2 = KeyValue Then _
                            ValueSum = ValueSum + ValueColumn.Cells(Hit, 1).Value2
                    End If
                Next KeyIndex
            Case 5
                TableValues = LookupTable.Value2
                Set KeyMap = CreateObject("Scripting.Dictionary")
                For RowIndex = 1 To TableRows
                    KeyMap.Add TableValues(RowIndex, 1), TableValues(RowIndex, 2)
                Next RowIndex
                For KeyIndex = 1 To UBound(LookupKeys)
                    KeyValue = LookupKeys(KeyIndex)
                    If KeyMap.Exists(KeyValue) Then ValueSum = ValueSum + KeyMap.Item(KeyValue)
                Next KeyIndex
            Case 6
                TableValues = LookupTable.Value2
                For KeyIndex = 1 To UBound(LookupKeys)
                    KeyValue = LookupKeys(KeyIndex)
                    LowRow = 1
                    HighRow = TableRows
                    Do While LowRow <= HighRow
                        MidRow = (LowRow + HighRow) \ 2
                        If TableValues(MidRow, 1) < KeyValue Then
                            LowRow = MidRow + 1
                        ElseIf TableValues(MidRow, 1) > KeyValue Then
                            HighRow = MidRow - 1
                        Else
                            ValueSum = ValueSum + TableValues(MidRow, 2)
                            Exit Do
                        End If
                    Loop
                Next KeyIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values found
        G_Lookup = ValueSum

End Function

'
'------------------------------------------------------------------------------
'
'                 G4: PERF008, EVALUATE AND THE [A1] SHORTHAND
'
'------------------------------------------------------------------------------
'

Private Function G4_Evaluate(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         MULTIPLY A COLUMN BY A RATE
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: sums value * rate over the 2,000 rows of BENCH9_EVAL with one
'   form of reading the values and the rate
'
' WHY THIS EXISTS
'   Measures PERF008 (Evaluate and the [A1] shorthand inside a loop)
'   against a cell read per row and plain VBA
'
' INPUTS
'   v
'     The form:
'       - 1: ws.Evaluate("A" & r & "*$B$1") per row
'       - 2: column A read once, rate = [B1] per row
'       - 3: column A read once, rate = ws.Range("B1").Value2 per row
'       - 4: column A read once, rate read once
'       - 5: one ws.Evaluate over the whole block
'
' RETURNS
'   The sum of value * rate over the rows
'
' BEHAVIOR
'   Reads column A into an array for variants 2-4, then runs the loop of
'   the variant
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_WsEval; Prepare activates BENCH9_EVAL, which [B1] reads
'
' NOTES
'   Timed code: its statements are the ones published for run J. No Const
'   PROC_NAME and no Case Else are added here
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim EvalSheet       As Worksheet    'BENCH9_EVAL
    Dim InputValues     As Variant      'Column A, or the evaluated block
    Dim RowIndex        As Long         'Current row
    Dim ProductSum      As Double       'Sum of value * rate
    Dim RateValue       As Double       'Rate read once (variant 4)

'------------------------------------------------------------------------------
' READ THE INPUTS
'------------------------------------------------------------------------------
    'The sheet, and column A for the array variants
        Set EvalSheet = m_WsEval
        If v >= 2 And v <= 4 Then InputValues = EvalSheet.Range("A1").Resize(EVAL_ROWS, 1).Value2

'------------------------------------------------------------------------------
' MULTIPLY EVERY ROW
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For RowIndex = 1 To EVAL_ROWS
                    ProductSum = ProductSum + EvalSheet.Evaluate("A" & RowIndex & "*$B$1")
                Next RowIndex
            Case 2
                For RowIndex = 1 To EVAL_ROWS
                    ProductSum = ProductSum + InputValues(RowIndex, 1) * [B1].Value2
                Next RowIndex
            Case 3
                For RowIndex = 1 To EVAL_ROWS
                    ProductSum = ProductSum + InputValues(RowIndex, 1) * EvalSheet.Range("B1").Value2
                Next RowIndex
            Case 4
                RateValue = EvalSheet.Range("B1").Value2
                For RowIndex = 1 To EVAL_ROWS
                    ProductSum = ProductSum + InputValues(RowIndex, 1) * RateValue
                Next RowIndex
            Case 5
                InputValues = EvalSheet.Evaluate("A1:A" & EVAL_ROWS & "*$B$1")
                For RowIndex = 1 To EVAL_ROWS
                    ProductSum = ProductSum + InputValues(RowIndex, 1)
                Next RowIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the products
        G4_Evaluate = ProductSum

End Function

'
'------------------------------------------------------------------------------
'
'                    G5: PERF010, CALCULATE INSIDE THE LOOP
'
'------------------------------------------------------------------------------
'

Private Function G5_Calculate(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         WRITE INPUTS AND RECALCULATE
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: writes 300 inputs that 2,000 formulas depend on and recalculates
'   with one form
'
' WHY THIS EXISTS
'   Measures PERF010 (Calculate inside a loop) against one Calculate after
'   the loop, automatic mode and a block write
'
' INPUTS
'   v
'     The form:
'       - 1: Application.Calculate after each write
'       - 2: Worksheet.Calculate after each write
'       - 3: Cells(r, 2).Calculate after each write
'       - 4: one Application.Calculate after the loop
'       - 5: automatic calculation during the writes
'       - 6: one block write, one Application.Calculate
'       - 7: as 1, with 500 volatile UDF cells on another sheet (Prepare
'         fills them)
'
' RETURNS
'   0: the result is never assigned; Verify checksums the sheet instead
'
' BEHAVIOR
'   Writes r + 0.5 to A1:A300 of BENCH9_CALC and recalculates as the
'   variant says
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_WsCalc
'
' NOTES
'   Timed code: its statements are the ones published for run J. No Const
'   PROC_NAME and no Case Else are added here. The checker reports PERF021
'   here because the calling harness sets the guards
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CalcSheet       As Worksheet    'BENCH9_CALC
    Dim WriteIndex      As Long         'Current write
    Dim WriteBlock()    As Variant      'Block of inputs (variant 6)

'------------------------------------------------------------------------------
' WRITE AND RECALCULATE
'------------------------------------------------------------------------------
    'One loop per form
        Set CalcSheet = m_WsCalc
        Select Case v
            Case 1
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                    Application.Calculate
                Next WriteIndex
            Case 2
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                    CalcSheet.Calculate
                Next WriteIndex
            Case 3
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                    CalcSheet.Cells(WriteIndex, 2).Calculate
                Next WriteIndex
            Case 4
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                Next WriteIndex
                Application.Calculate
            Case 5
                Application.Calculation = xlCalculationAutomatic
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                Next WriteIndex
                Application.Calculation = xlCalculationManual
            Case 7
                For WriteIndex = 1 To CALC_WRITES
                    CalcSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
                    Application.Calculate
                Next WriteIndex
            Case 6
                ReDim WriteBlock(1 To CALC_WRITES, 1 To 1)
                For WriteIndex = 1 To CALC_WRITES
                    WriteBlock(WriteIndex, 1) = WriteIndex + 0.5
                Next WriteIndex
                CalcSheet.Range("A1").Resize(CALC_WRITES, 1).Value2 = WriteBlock
                Application.Calculate
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                 G6: PERF013, VOLATILE USER-DEFINED FUNCTIONS
'
'------------------------------------------------------------------------------
'

Private Function G6_Volatile(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          WRITE BESIDE THE UDF CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: writes 100 cells that nothing depends on, beside the 500 UDF
'   cells that Prepare filled for the variant
'
' INPUTS
'   v
'     The variant; 4 (volatile UDF, manual mode) calculates once at the end
'
' RETURNS
'   0: the result is never assigned; Verify checksums the sheet instead
'
' NOTES
'   Timed code (PERF013): its statements are the ones published for run J.
'   The checker reports PERF021 here because the calling harness sets the
'   guards
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim UdfSheet    As Worksheet    'BENCH9_UDF
    Dim WriteIndex  As Long         'Current write

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Write column E, then calculate once for variant 4
        Set UdfSheet = m_WsUdf
        For WriteIndex = 1 To UDF_WRITES
            UdfSheet.Cells(WriteIndex, 5).Value2 = WriteIndex
        Next WriteIndex
        If v = 4 Then Application.Calculate

End Function

'
'------------------------------------------------------------------------------
'
'          G7: PERF021, SCREENUPDATING, CALCULATION AND ENABLEEVENTS
'
'------------------------------------------------------------------------------
'

Private Function G7_Guard(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         WRITE INPUTS UNDER ONE GUARD
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: writes 1,000 inputs that formulas depend on, with a change
'   handler listening, under one combination of the three guards
'
' WHY THIS EXISTS
'   Measures PERF021 (sheet writes in a loop without an application-state
'   guard): what each guard saves alone and together
'
' INPUTS
'   v
'     The guard combination:
'       - 1: no guard (screen, automatic, events)
'       - 2: ScreenUpdating off only
'       - 3: Calculation manual only, Calculate at the end
'       - 4: EnableEvents off only
'       - 5: all three off, Calculate at the end
'       - 6: all three off, one block write, Calculate at the end
'       - 7: as 1, with 500 volatile UDF cells on another sheet (Prepare
'         fills them)
'
' RETURNS
'   0: the result is never assigned; Verify checksums the sheet instead
'
' BEHAVIOR
'   Turns on what the variant leaves unguarded (the harness starts with the
'   screen and events off and calculation manual), writes r + 0.5 to
'   A1:A1000 of BENCH9_GUARD cell by cell or as one block, calculates for
'   variants 3, 5 and 6, then restores the harness state
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_WsGuard, RestoreHarness, the change handler hooked by Setup
'
' NOTES
'   Timed code: its statements are the ones published for run J, and
'   RestoreHarness is part of the timed span. No Const PROC_NAME and no
'   Case Else are added here. The checker reports PERF021 here because the
'   calling harness sets the guards
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim GuardSheet      As Worksheet    'BENCH9_GUARD
    Dim WriteIndex      As Long         'Current write
    Dim WriteBlock()    As Variant      'Block of inputs (variant 6)

'------------------------------------------------------------------------------
' LIFT THE GUARDS
'------------------------------------------------------------------------------
    'Turn on what the variant leaves unguarded
        Set GuardSheet = m_WsGuard
        Select Case v
            Case 1, 7
                Application.ScreenUpdating = True
                Application.EnableEvents = True
                Application.Calculation = xlCalculationAutomatic
            Case 2
                Application.EnableEvents = True
                Application.Calculation = xlCalculationAutomatic
            Case 3
                Application.ScreenUpdating = True
                Application.EnableEvents = True
            Case 4
                Application.ScreenUpdating = True
                Application.Calculation = xlCalculationAutomatic
        End Select

'------------------------------------------------------------------------------
' WRITE THE INPUTS
'------------------------------------------------------------------------------
    'One block write for variant 6, one write per cell otherwise
        If v = 6 Then
            ReDim WriteBlock(1 To GUARD_ROWS, 1 To 1)
            For WriteIndex = 1 To GUARD_ROWS
                WriteBlock(WriteIndex, 1) = WriteIndex + 0.5
            Next WriteIndex
            GuardSheet.Range("A1").Resize(GUARD_ROWS, 1).Value2 = WriteBlock
        Else
            For WriteIndex = 1 To GUARD_ROWS
                GuardSheet.Cells(WriteIndex, 1).Value2 = WriteIndex + 0.5
            Next WriteIndex
        End If
    'Calculate once where calculation stayed manual
        If v = 3 Or v = 5 Or v = 6 Then Application.Calculate

'------------------------------------------------------------------------------
' RESTORE
'------------------------------------------------------------------------------
    'Back to the harness state
        RestoreHarness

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
    Const PROC_NAME                 As String = "M_BookBench9.Median"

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
'   that Excel stores it as text, adds a sheet named BENCH9_hhnnss, writes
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
    Const PROC_NAME     As String = "M_BookBench9.WriteSheet"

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
        ResultSheet.Name = "BENCH9_" & Format$(Now, "hhnnss")
        ResultSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
        ResultSheet.Cells.Font.Name = "Consolas"
        ResultSheet.Columns(1).ColumnWidth = 140

End Sub

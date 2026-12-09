Attribute VB_Name = "M_BookBench11"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench11
'------------------------------------------------------------------------------
' PURPOSE
'   Times the claims of a second VB6 book and of older VB tip collections
'   that runs A-K did not cover: calls to a second Excel instance, ADO,
'   list controls, arithmetic, reference chains, conditions, string
'   compares, parenthesised arguments, string and array shrinking, file
'   reads, Collection removal and a Variant loop counter (measurement
'   run L)
'
' WHY THIS EXISTS
'   None of these claims reaches the skill or the checker before it is
'   measured in Excel: this module measures them, and checks that every
'   variant of a group computes the result it should
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH11_RunAll checks that no other Excel or GitHub runner job is busy,
'   prints a FACTS section, times every group (1 warm-up + 5 measured runs,
'   order alternated) and writes everything to the Immediate window and a
'   new sheet. BENCH11_RunAllForce skips the busy check. Expect 5-15
'   minutes. BENCH11_RunRetry prints FACTS and times group 25 only, which
'   failed in the runs of 2026-12-08, in about 3 minutes
'
'   Every group builds its data, sheet, file, form or second Excel instance
'   when it starts and frees them when it ends. A group whose resource is
'   missing prints NOT MEASURED with the reason; a group that raises an
'   error prints FAILED with the error, is closed and skipped, and the run
'   goes on with the next group
'
'   Groups:
'     - 1: per-cell and block writes and reads, in this instance and in a
'       second hidden Excel instance
'     - 2-3: a disconnected ADO Recordset built in memory: reads by field
'       name, index, cached Field, GetRows and CopyFromRecordset; AddNew
'       per field and with arrays
'     - 4: a parameterized query on a temporary ACE database, Prepared
'       False and True, against a SQL string
'     - 5-6: AddItem against .List = array, on a ListBox and a ComboBox,
'       with the form shown, the control hidden and the form not shown
'     - 7-9: x ^ 2 and x ^ 3 against products; \ against Int and CLng of
'       /; Double, Currency and Single for +, * and /
'     - 10: a cell read through the full reference chain, a hoisted
'       variable, With and one block read
'     - 11-13: If a And Cond against nested Ifs, with Cond a comparison, a
'       cell read and a function call
'     - 14: =, StrComp, LCase$, InStr and Option Compare Text on 1,000,000
'       mixed-case accented strings
'     - 15-17: an argument in extra parentheses, for an array, a string and
'       a Range
'     - 18-20: splitting a string by head-chopping, a moving InStr start
'       and Split; Mid$ overwriting against rebuilding
'     - 21-23: removing array elements by shifting, by swapping and by
'       copying, for 1,000, 10,000 and 100,000 elements
'     - 24-25: a 6 MB file read one byte at a time, in chunks and at once;
'       a Long array written and read whole and per element
'     - 26: removing 20,000 of 40,000 Collection items
'     - 27: Long, Variant and implicit Variant loop counters
'
'   Before every timed run an untimed step resets what the run changes;
'   after it, an untimed step computes a checksum. Every run, warm-up
'   included, is compared with the warm-up of the variant it must match:
'   a variant that differs in any run is reported as DIFFERENT, with the
'   first differing value
'
' ERROR POLICY
'   RunGroup reports a runtime error of a group as a FAILED line and closes
'   the group; BENCH11_Run reports any other error as an ERROR line. Both
'   paths delete the scratch sheets and files, quit the second Excel
'   instance, unload the form, restore the application settings and write
'   the result sheet. Cleanup and the result sheet are best-effort
'
' DEPENDENCIES
'   Excel object model; references to Microsoft ActiveX Data Objects 6.1
'   Library (groups 2-4) and Microsoft Forms 2.0 Object Library (groups
'   5-6, added with the UserForm); module M_BookBench11Text (group 14);
'   an empty UserForm named fBench11List (groups 5-6); ADOX and the ACE
'   OLE DB provider, late bound (group 4); kernel32
'   QueryPerformanceCounter and QueryPerformanceFrequency; WMI (winmgmts)
'   for the pre-flight; the VBE object model for the editor check
'
' NOTES
'   Import M_BookBench11.bas and M_BookBench11Text.bas into an empty
'   macro-enabled workbook, insert an empty UserForm and name it
'   fBench11List, add the reference to Microsoft ActiveX Data Objects 6.1
'   Library, save, close the VBA editor, then run BENCH11_RunAll (Alt+F8).
'   Without the two references the module does not compile
'
'   Group 4 writes a temporary database and groups 24-25 a temporary file
'   in the TEMP folder, deleted when the group ends; the output never
'   prints their path
'
'   The timings of this module are published in docs/RECOMMENDATIONS.md
'   (run L): a change to what a timed variant executes invalidates them
'
' UPDATED
'   2026-12-08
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
    'Sizes of the groups
    Private Const XP_CELLS      As Long = 1000      'Cells of group 1
    Private Const ADO_ROWS      As Long = 20000     'Rows of groups 2-3
    Private Const ACE_ROWS      As Long = 1000      'Rows of the table of group 4
    Private Const ACE_QUERIES   As Long = 2000      'Queries of group 4
    Private Const LIST_N        As Long = 5000      'Items of groups 5-6
    Private Const ARITH_N       As Long = 1000000   'Passes of groups 7-9
    Private Const REF_N         As Long = 100000    'Passes of group 10
    Private Const COND_N        As Long = 1000000   'Passes of groups 11 and 13
    Private Const COND_CELL_N   As Long = 100000    'Passes of group 12
    Private Const STR_N         As Long = 1000000   'Strings of group 14
    Private Const ARR_ROWS      As Long = 10000     'Rows of the array and Range of groups 15 and 17
    Private Const ARR_COLS      As Long = 20        'Columns of the array and Range of groups 15 and 17
    Private Const PAREN_CALLS   As Long = 20        'Calls of groups 15 and 17
    Private Const TEXT_CHARS    As Long = 100000    'Characters of the string of group 16
    Private Const TEXT_CALLS    As Long = 1000      'Calls of group 16
    Private Const TOK_S         As Long = 10000     'Tokens of group 18
    Private Const TOK_L         As Long = 30000     'Tokens of group 19
    Private Const MID_OPS       As Long = 1000      'Replacements of group 20
    Private Const MID_S         As Long = 1000      'Smallest string of group 20
    Private Const MID_M         As Long = 100000    'Middle string of group 20
    Private Const MID_L         As Long = 1000000   'Largest string of group 20
    Private Const DEL_S         As Long = 1000      'Elements of group 21
    Private Const DEL_M         As Long = 10000     'Elements of group 22
    Private Const DEL_L         As Long = 100000    'Elements of group 23
    Private Const FILE_BYTES    As Long = 6000000   'Bytes of the file of group 24
    Private Const CHUNK_BYTES   As Long = 60000     'Chunk of group 24, a divisor of FILE_BYTES
    Private Const LONG_N        As Long = 1000000   'Longs of group 25
    Private Const COLL_N        As Long = 40000     'Items of group 26, half of them removed
    Private Const COUNTER_N     As Long = 10000000  'Passes of group 27

    'Names
    Private Const SHEET_PREFIX  As String = "BENCH11_G"     'Scratch sheet of group g: BENCH11_G & g
    Private Const REF_SHEET     As String = "BENCH11_G10"   'Scratch sheet of group 10
    Private Const FACT_SHEET    As String = "BENCH11_FACT"  'Scratch sheet of the FACTS section
    Private Const FORM_NAME     As String = "fBench11List"  'UserForm of groups 5-6
    Private Const PIECE         As String = "0123456789"    'Replacement of group 20

    'Harness
    Private Const RUNS          As Long = 5     'Measured runs per variant, after the warm-up
    Private Const GROUPS        As Long = 27    'Number of groups
    Private Const MAX_VARIANTS  As Long = 9     'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Description of every group, filled by DefineGroup
    Private m_Name(1 To GROUPS)                         As String   'Title of each group
    Private m_N(1 To GROUPS)                            As Long     'Size printed as n= for each group
    Private m_Ops(1 To GROUPS)                          As Double   'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                        As Long     'Number of variants of each group
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS)     As String   'Label of each variant
    Private m_Ref(1 To GROUPS, 1 To MAX_VARIANTS)       As Long     'Variant whose result each variant must give
    Private m_Skip                                      As String   'Why the open group is not measured

    'Resources of the open group
    Private m_Ws        As Worksheet            'Scratch sheet of the group
    Private m_XlApp     As Object               'Group 1, the second Excel instance
    Private m_XlWb      As Object               'Group 1, its workbook
    Private m_XlWs      As Worksheet            'Group 1, its sheet
    Private m_Rs        As ADODB.Recordset      'Groups 2-3, the Recordset
    Private m_Cn        As ADODB.Connection     'Group 4, the connection
    Private m_Cmd       As ADODB.Command        'Group 4, the command
    Private m_TempFile  As String               'Groups 4 and 24-25, the temporary file
    Private m_Form      As Object               'Groups 5-6, the UserForm
    Private m_ListBox   As MSForms.ListBox      'Group 5, the list
    Private m_ComboBox  As MSForms.ComboBox     'Group 6, the list
    Private m_Rng       As Range                'Group 17, the block of cells
    Private m_Coll      As Collection           'Group 26, the items

    'Data of the open group
    Private m_Names()   As String       'Group 3, the names of the rows
    Private m_Items     As Variant      'Groups 5-6, the items, 0-based
    Private m_Strs()    As String       'Group 14, the strings
    Private m_Target    As String       'Group 14, the string compared
    Private m_Arr       As Variant      'Group 15, the 10,000 x 20 array
    Private m_Text      As String       'Groups 16 and 18-20, the string
    Private m_Src()     As Long         'Groups 21-23 and 25, the input values
    Private m_Work()    As Long         'Groups 21-23 and 26, the array changed by a run
    Private m_Back()    As Long         'Group 25, the values read back
    Private m_Acc       As Double       'Groups 15-17, what the callee adds up
    Private m_Lines     As Collection   'Every printed line, for the result sheet

    'FACTS, what the probed callee saw
    Private m_ProbeType As String       'TypeName of the argument inside the callee
    Private m_ProbeEdit As Boolean      'True: the callee changes the first element of a 1-D array


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH11_RunAll()

'
'------------------------------------------------------------------------------
'                   RUN THE BENCHMARK IF THE MACHINE IS IDLE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run L when the pre-flight finds the machine idle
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
'   Calls BENCH11_Run with Force = False and every group: on a busy
'   machine the run stops after the pre-flight line
'
' ERROR POLICY
'   None raised: BENCH11_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH11_Run
'
' NOTES
'   BENCH11_RunAllForce runs even on a busy machine
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run every group with the busy check
        BENCH11_Run False, Empty

End Sub

Public Sub BENCH11_RunAllForce()

'
'------------------------------------------------------------------------------
'                RUN THE BENCHMARK EVEN IF THE MACHINE IS BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of run L without stopping on a busy pre-flight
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
'   Calls BENCH11_Run with Force = True and every group
'
' ERROR POLICY
'   None raised: BENCH11_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH11_Run
'
' NOTES
'   None
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run every group without the busy check
        BENCH11_Run True, Empty

End Sub

Public Sub BENCH11_RunRetry()

'
'------------------------------------------------------------------------------
'                  TIME AGAIN THE GROUPS NOT MEASURED BEFORE
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the FACTS section and group 25 only, with the busy check
'
' WHY THIS EXISTS
'   The two runs of 2026-12-08 measured every other group; group 25
'   failed on its input, which overflowed a Long, and fact 7 on its probe
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH11_Run with Force = False and group 25
'
' ERROR POLICY
'   None raised: BENCH11_Run reports errors in its output
'
' DEPENDENCIES
'   BENCH11_Run
'
' NOTES
'   Expect about 3 minutes: the per-element variant does 2,000,000 file
'   operations per run
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run group 25 with the busy check
        BENCH11_Run False, Array(25)

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HARNESS
'
'------------------------------------------------------------------------------
'

Private Sub BENCH11_Run(ByVal Force As Boolean, ByVal GroupList As Variant)

'
'------------------------------------------------------------------------------
'                          RUN THE GROUPS AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight, the FACTS section and every group, then prints
'   and stores the results
'
' WHY THIS EXISTS
'   One harness for every entry point, so that every group is timed,
'   checked and reported the same way
'
' INPUTS
'   Force
'     True to run even when the pre-flight finds the machine busy
'
'   GroupList
'     Empty for every group, or an array of the group numbers to run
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
'     defines the groups and prints FACTS
'   - runs every group, or those of GroupList, through RunGroup, which
'     reports a failed group and goes on
'   - at the end frees every group, clears the status bar, restores the
'     three settings and writes every line to a new sheet
'
' ERROR POLICY
'   A runtime error outside the groups prints an ERROR line and resumes at
'   the cleanup, so the settings are restored and the result sheet written
'   in every case
'
' DEPENDENCIES
'   VbeState, Preflight, Setup, Facts, RunGroup, Bitness, Say, CleanupAll,
'   WriteSheet, QueryPerformanceFrequency
'
' NOTES
'   The pre-flight runs before group 1 starts its second Excel instance.
'   GroupList is passed ByVal As Variant: the checker reports PERF025 here
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench11.BENCH11_Run"

    Dim SavedScreenUpdating     As Boolean      'ScreenUpdating on entry
    Dim SavedEnableEvents       As Boolean      'EnableEvents on entry
    Dim SavedCalculation        As Long         'Calculation mode on entry
    Dim GroupIndex              As Long         'Current group
    Dim ListIndex               As Long         'Position in GroupList
    Dim GroupsText              As String       'Groups named in the first line
    Dim CounterFrequency        As Currency     'Counter ticks per second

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
        If IsArray(GroupList) Then GroupsText = Join(GroupList, ", ") Else GroupsText = "1-" & GROUPS
        Say "M_BookBench11  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & "  groups " & GroupsText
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
    'Define the groups, print FACTS and read the counter frequency
        Setup
        Facts
        QueryPerformanceFrequency CounterFrequency

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'One group at a time; a failed group is reported and skipped
        If IsArray(GroupList) Then
            For ListIndex = LBound(GroupList) To UBound(GroupList)
                RunGroup GroupList(ListIndex), CounterFrequency
            Next ListIndex
        Else
            For GroupIndex = 1 To GROUPS
                RunGroup GroupIndex, CounterFrequency
            Next GroupIndex
        End If

'------------------------------------------------------------------------------
' PRINT THE LEGEND
'------------------------------------------------------------------------------
    'Explain the spread and result columns
        Say vbNullString
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."
        Say "result: checksum = the reference of its group or pair; same (as k) = " & _
            "equal to that reference in every run."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Free every group, clear the status bar, restore the settings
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

Private Sub RunGroup(ByVal g As Long, ByVal CounterFrequency As Currency)

'
'------------------------------------------------------------------------------
'                        TIME, CHECK AND REPORT A GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Opens one group, times every variant, prints its table and closes it
'
' WHY THIS EXISTS
'   A group that fails must be recorded and skipped without stopping the
'   run: its own error handler does that
'
' INPUTS
'   g
'     The group, 1 to GROUPS
'
'   CounterFrequency
'     The counter ticks per second
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - OpenGroup builds what the group needs; when it sets m_Skip the group
'     prints NOT MEASURED with the reason
'   - one warm-up run of every variant, whose checksums are the reference;
'     then RUNS measured runs in alternating order, each one prepared and
'     checked outside the timed span; then a last Prepare that frees what
'     the group built
'   - one table row per variant with the median, ns per operation, the
'     ratio to the fastest, the spread and the result
'   - CloseGroup frees the sheet, file, form, instance and data
'
' ERROR POLICY
'   A runtime error prints a FAILED line with the error, the stage and the
'   variant, then resumes at CloseGroup; the group is not rerun
'
' DEPENDENCIES
'   OpenGroup, Prepare, RunCase, Verify, CloseGroup, Median, MinOf, MaxOf,
'   Pad, PadL, Say, QueryPerformanceCounter
'
' NOTES
'   Only the call to RunCase sits between the two counter reads. The
'   timing loop is the one of run M (M_BookBench12), with a reference
'   variant per variant instead of one per group
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench11.RunGroup"

    Dim VariantIndex            As Long         'Current variant
    Dim RunIndex                As Long         'Current measured run
    Dim OrderIndex              As Long         'Position in the alternated order
    Dim RefIndex                As Long         'Variant the current one must match
    Dim StartTicks              As Currency     'Counter before the timed call
    Dim EndTicks                As Currency     'Counter after the timed call
    Dim RunSeconds()            As Double       'Seconds per variant and run
    Dim WarmUpChecks()          As Double       'Checksum of each warm-up run
    Dim MedianSeconds()         As Double       'Median seconds per variant
    Dim RunOutcome              As Double       'Value returned by the timed call
    Dim IsDifferent()           As Boolean      'True once a variant differed
    Dim FirstBadValue()         As Double       'First differing checksum per variant
    Dim RunCheck                As Double       'Checksum of the current run
    Dim FastestMedian           As Double       'Lowest median of the group
    Dim SpreadPercent           As Double       'Spread of the runs, % of the median
    Dim ResultText              As String       'Result column of the row
    Dim Stage                   As String       'Step under way, for a FAILED line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report an error of this group, then close it
        On Error GoTo Fail
    'Build what the group needs
        Stage = "open"
        m_Skip = vbNullString
        OpenGroup g
        If Len(m_Skip) > 0 Then
            Say vbNullString
            Say "G" & g & "  " & m_Name(g) & "  NOT MEASURED: " & m_Skip
            GoTo Finish
        End If
        ReDim RunSeconds(1 To m_Count(g), 1 To RUNS)
        ReDim WarmUpChecks(1 To m_Count(g))
        ReDim MedianSeconds(1 To m_Count(g))
        ReDim IsDifferent(1 To m_Count(g))
        ReDim FirstBadValue(1 To m_Count(g))

'------------------------------------------------------------------------------
' TIME THE VARIANTS
'------------------------------------------------------------------------------
    'Warm-up: its results are the reference for every later run
        Stage = "warm-up"
        For VariantIndex = 1 To m_Count(g)
            Prepare g, VariantIndex
            WarmUpChecks(VariantIndex) = Verify(g, RunCase(g, VariantIndex))
        Next VariantIndex
        For VariantIndex = 1 To m_Count(g)
            RefIndex = m_Ref(g, VariantIndex)
            If WarmUpChecks(VariantIndex) <> WarmUpChecks(RefIndex) Then
                IsDifferent(VariantIndex) = True
                FirstBadValue(VariantIndex) = WarmUpChecks(VariantIndex)
            End If
        Next VariantIndex
    'Measured runs, in forward then reverse order of the variants
        Stage = "measured run"
        For RunIndex = 1 To RUNS
            For OrderIndex = 1 To m_Count(g)
                If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex Else _
                    VariantIndex = m_Count(g) + 1 - OrderIndex
                Prepare g, VariantIndex
                QueryPerformanceCounter StartTicks
                RunOutcome = RunCase(g, VariantIndex)
                QueryPerformanceCounter EndTicks
                RunSeconds(VariantIndex, RunIndex) = (EndTicks - StartTicks) / CounterFrequency
                'Every timed run is checked; the first difference is kept
                RunCheck = Verify(g, RunOutcome)
                If RunCheck <> WarmUpChecks(m_Ref(g, VariantIndex)) And _
                    Not IsDifferent(VariantIndex) Then
                    IsDifferent(VariantIndex) = True
                    FirstBadValue(VariantIndex) = RunCheck
                End If
            Next OrderIndex
        Next RunIndex
    'Free what the last run built
        Stage = "free"
        VariantIndex = 0
        Prepare g, 0

'------------------------------------------------------------------------------
' PRINT THE TABLE
'------------------------------------------------------------------------------
    'Median of every variant and the fastest median
        Stage = "report"
        For VariantIndex = 1 To m_Count(g)
            MedianSeconds(VariantIndex) = Median(RunSeconds, VariantIndex)
            If FastestMedian = 0 Or MedianSeconds(VariantIndex) < FastestMedian Then _
                FastestMedian = MedianSeconds(VariantIndex)
        Next VariantIndex
    'Title and column heads of the group
        Say vbNullString
        Say "G" & g & "  " & m_Name(g) & "  (n=" & Format$(m_N(g), "#,##0") & ")"
        Say "    " & Pad("variant", 58) & PadL("median ms", 11) & PadL("ns/op", 13) & _
            PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
    'One row per variant
        For VariantIndex = 1 To m_Count(g)
            SpreadPercent = (MaxOf(RunSeconds, VariantIndex) - MinOf(RunSeconds, VariantIndex)) / _
                MedianSeconds(VariantIndex) * 100
            RefIndex = m_Ref(g, VariantIndex)
            If RefIndex = VariantIndex Then
                If IsDifferent(VariantIndex) Then ResultText = "UNSTABLE " & _
                    FirstBadValue(VariantIndex) & " vs " & WarmUpChecks(VariantIndex) Else _
                    ResultText = "checksum " & WarmUpChecks(VariantIndex)
            ElseIf IsDifferent(VariantIndex) Then
                ResultText = "DIFFERENT " & FirstBadValue(VariantIndex) & " vs " & _
                    WarmUpChecks(RefIndex)
            ElseIf RefIndex = 1 Then
                ResultText = "same"
            Else
                ResultText = "same as " & RefIndex
            End If
            Say "    " & Pad(m_Label(g, VariantIndex), 58) & _
                PadL(Format$(MedianSeconds(VariantIndex) * 1000, "0.000"), 11) & _
                PadL(Format$(MedianSeconds(VariantIndex) / m_Ops(g) * 1000000000#, "0.0"), 13) & _
                PadL(Format$(MedianSeconds(VariantIndex) / FastestMedian, "0.00"), 11) & _
                PadL(Format$(SpreadPercent, "0"), 10) & "  " & ResultText
        Next VariantIndex

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Free the sheet, file, form, instance and data of the group
        CloseGroup g
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Record the failure, skip the group
        Say vbNullString
        Say "G" & g & "  " & m_Name(g) & "  FAILED at " & Stage & ", variant " & VariantIndex & _
            ": error " & Err.Number & ": " & Err.Description & " - skipped"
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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.VbeState"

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
'                                    FACTS
'
'------------------------------------------------------------------------------
'

Private Sub Facts()

'
'------------------------------------------------------------------------------
'                           PRINT THE FACTS SECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the behaviour that run L relies on or checks, one fact per line
'
' WHY THIS EXISTS
'   Several claims of the book are about what a statement does, not how
'   fast it is: these lines record it on the machine that ran the groups
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints the heading, then calls FactLine for facts 1 to 8; a fact that
'   fails prints its error and the next one runs. Deletes the scratch
'   sheet of the facts at the end
'
' ERROR POLICY
'   None of its own: FactLine handles the errors of each fact
'
' DEPENDENCIES
'   FactLine, DeleteSheet, Say
'
' NOTES
'   None
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.Facts"

    Dim FactIndex       As Long     'Current fact

'------------------------------------------------------------------------------
' PRINT THE FACTS
'------------------------------------------------------------------------------
    'Heading, then one fact at a time
        Say vbNullString
        Say "FACTS"
        For FactIndex = 1 To 8
            FactLine FactIndex
        Next FactIndex
    'Remove the scratch sheet of facts 7-8
        DeleteSheet FACT_SHEET

End Sub

Private Sub FactLine(ByVal FactIndex As Long)

'
'------------------------------------------------------------------------------
'                                PRINT ONE FACT
'------------------------------------------------------------------------------
' PURPOSE
'   Computes and prints one fact of the FACTS section
'
' WHY THIS EXISTS
'   Each fact has its own error handler, so that one fact that fails does
'   not stop the run
'
' INPUTS
'   FactIndex
'     The fact:
'       - 1: the ADO version
'       - 2: \, Int and CLng of a division, and the rounding of CLng
'       - 3: whether x ^ 2 and x ^ 3 equal x * x and x * x * x for x = 1.1
'       - 4: the result type of / and * on Currency and Single
'       - 5: what the Mid$ statement does with a longer replacement
'       - 6: = in this module (Option Compare Binary) and in
'         M_BookBench11Text (Option Compare Text)
'       - 7: what a callee receives for an argument in extra parentheses
'       - 8: a binary search on a list sorted by Range.Sort
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints one or more lines that start with two spaces
'
' ERROR POLICY
'   A runtime error prints "fact n failed" with the error, and returns
'
' DEPENDENCIES
'   ProbeArg, BinFind, AddSheet, DeleteSheet, BENCH11T_IsEqual, Say,
'   ADODB.Connection
'
' NOTES
'   Facts 7 and 8 use the sheet BENCH11_FACT, deleted by Facts
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.FactLine"

    Dim AdoConnection   As ADODB.Connection     'Fact 1
    Dim Numerator       As Long                 'Fact 2
    Dim Divisor         As Long                 'Fact 2
    Dim BaseX           As Double               'Fact 3
    Dim Money           As Currency             'Fact 4
    Dim Small           As Single               'Fact 4
    Dim FactText        As String               'Facts 5-7
    Dim Upper           As String               'Fact 6
    Dim ProbeArray      As Variant              'Fact 7, a small array
    Dim ProbeRange      As Range                'Fact 7, a small block of cells
    Dim FactSheet       As Worksheet            'Facts 7-8
    Dim Words           As Variant              'Fact 8, the words written
    Dim Sorted          As Variant              'Fact 8, the words read back
    Dim WordIndex       As Long                 'Fact 8, current word
    Dim FoundText       As Long                 'Fact 8, found with vbTextCompare
    Dim FoundBinary     As Long                 'Fact 8, found with binary < and =
    Dim Order           As String               'Fact 8, the sorted words

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report a failed fact and go on
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE FACT
'------------------------------------------------------------------------------
    'Compute and print
        Select Case FactIndex
            Case 1
                Set AdoConnection = New ADODB.Connection
                Say "  ADO " & AdoConnection.Version
            Case 2
                Numerator = 7
                Divisor = 2
                Say "  7 \ 2 = " & (Numerator \ Divisor) & "; Int(7 / 2) = " & Int(Numerator / Divisor) & _
                    "; CLng(7 / 2) = " & CLng(Numerator / Divisor) & "; CLng(5 / 2) = " & _
                    CLng((Numerator - Divisor) / Divisor) & " (CLng rounds half to even)"
            Case 3
                BaseX = 1.1
                Say "  x = 1.1: x ^ 2 = x * x is " & (BaseX ^ 2 = BaseX * BaseX) & _
                    "; x ^ 3 = x * x * x is " & (BaseX ^ 3 = BaseX * BaseX * BaseX) & _
                    " (group 7 uses whole x, where both are exact)"
            Case 4
                Money = 1.5
                Small = 1.5
                Say "  TypeName: Currency / Currency = " & TypeName(Money / Money) & _
                    "; Currency * Currency = " & TypeName(Money * Money) & _
                    "; Single / Single = " & TypeName(Small / Small)
            Case 5
                FactText = "abcdef"
                Mid$(FactText, 4, 5) = "XYZ12345"
                Say "  s = ""abcdef"": Mid$(s, 4, 5) = ""XYZ12345"" gives s = """ & FactText & _
                    """ (the replacement is cut, the length kept, no error)"
            Case 6
                FactText = "caf" & ChrW$(233)
                Upper = "CAF" & ChrW$(201)
                Say "  ""caf" & ChrW$(233) & """ = ""CAF" & ChrW$(201) & """: " & (FactText = Upper) & _
                    " here (Option Compare Binary), " & BENCH11T_IsEqual(FactText, Upper) & _
                    " in M_BookBench11Text (Option Compare Text)"
            Case 7
                'An array: does a change made by the callee reach the caller?
                m_ProbeEdit = True
                ProbeArray = Array(1, 2, 3)
                ProbeArg ProbeArray
                FactText = "  callee gets: array a: ProbeArg a -> " & m_ProbeType & ", change kept " & _
                    (ProbeArray(0) = -1)
                ProbeArray = Array(1, 2, 3)
                ProbeArg (ProbeArray)
                FactText = FactText & "; ProbeArg (a) -> " & m_ProbeType & ", change kept " & (ProbeArray(0) = -1)
                ProbeArray = Array(1, 2, 3)
                Call ProbeArg((ProbeArray))
                Say FactText & "; Call ProbeArg((a)) -> " & m_ProbeType & ", change kept " & _
                    (ProbeArray(0) = -1)
                'A Range: what type does the callee see? It changes nothing
                m_ProbeEdit = False
                DeleteSheet FACT_SHEET
                Set FactSheet = AddSheet(FACT_SHEET)
                Set ProbeRange = FactSheet.Range("A1:B2")
                ProbeRange.Value2 = 1
                ProbeArg ProbeRange
                FactText = "  callee gets: Range r: ProbeArg r -> " & m_ProbeType
                ProbeArg (ProbeRange)
                FactText = FactText & "; ProbeArg (r) -> " & m_ProbeType
                Call ProbeArg((ProbeRange))
                Say FactText & "; Call ProbeArg((r)) -> " & m_ProbeType
            Case 8
                'Mixed-case and accented words, sorted by Excel
                Words = Array("apple", "Banana", "cherry", "Date", ChrW$(201) & "clair", "elder", _
                    "Fig", "grape", "Hazel", "iris", "Juniper", "kiwi", "Lemon", "mango", _
                    ChrW$(233) & "t" & ChrW$(233), "Nectar", "olive", "Peach", ChrW$(196) & "pfel", _
                    "zebra", "Z" & ChrW$(252) & "rich", "Yarrow", "quince", "Rhubarb")
                DeleteSheet FACT_SHEET
                Set FactSheet = AddSheet(FACT_SHEET)
                For WordIndex = 0 To UBound(Words)
                    FactSheet.Cells(WordIndex + 1, 1).Value2 = Words(WordIndex)
                Next WordIndex
                FactSheet.Range("A1").Resize(UBound(Words) + 1, 1).Sort _
                    Key1:=FactSheet.Range("A1"), Order1:=xlAscending, Header:=xlNo, MatchCase:=False
                Sorted = FactSheet.Range("A1").Resize(UBound(Words) + 1, 1).Value2
                'Look every word up with each comparison
                For WordIndex = 0 To UBound(Words)
                    If BinFind(Sorted, CStr(Words(WordIndex)), True) Then FoundText = FoundText + 1
                    If BinFind(Sorted, CStr(Words(WordIndex)), False) Then FoundBinary = FoundBinary + 1
                Next WordIndex
                For WordIndex = 1 To UBound(Sorted, 1)
                    Order = Order & " " & Sorted(WordIndex, 1)
                Next WordIndex
                Say "  Range.Sort order:" & Order
                Say "  binary search on that list of " & (UBound(Words) + 1) & " words: found " & _
                    FoundText & " with StrComp vbTextCompare, " & FoundBinary & _
                    " with < and = under Option Compare Binary"
            Case Else
                'Facts 1 to 8 only
        End Select

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
    'Exit before the error handler
        Exit Sub

'------------------------------------------------------------------------------
' ERROR HANDLER
'------------------------------------------------------------------------------
Fail:
    'Report the failed fact
        Say "  fact " & FactIndex & " failed: error " & Err.Number & ": " & Err.Description

End Sub

Private Sub ProbeArg(ByRef Arg As Variant)

'
'------------------------------------------------------------------------------
'                          RECORD WHAT AN ARGUMENT IS
'------------------------------------------------------------------------------
' PURPOSE
'   Records the type of its argument and, when m_ProbeEdit is True,
'   changes the first element of a 1-D array
'
' WHY THIS EXISTS
'   Fact 7 shows what a callee receives when the argument is wrapped in
'   extra parentheses
'
' INPUTS
'   Arg
'     The argument, ByRef
'
' RETURNS
'   Nothing; sets m_ProbeType
'
' BEHAVIOR
'   Stores TypeName(Arg); with m_ProbeEdit, sets the first element of the
'   1-D array to -1
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_ProbeType, m_ProbeEdit
'
' NOTES
'   The Range probe passes m_ProbeEdit = False: with extra parentheses the
'   callee gets the 2-D values of the Range, which a 1-D change would not
'   fit (error 9 in the first run of 2026-12-08)
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD
'------------------------------------------------------------------------------
    'The type, and a change the caller may or may not see
        m_ProbeType = TypeName(Arg)
        If m_ProbeEdit Then Arg(LBound(Arg)) = -1

End Sub

Private Function BinFind( _
    ByRef Sorted As Variant, _
    ByVal Key As String, _
    ByVal UseText As Boolean) As Boolean
'
'------------------------------------------------------------------------------
'                        FIND A WORD IN A SORTED COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Binary search of one word in a 1-column block sorted by Range.Sort
'
' WHY THIS EXISTS
'   Fact 8 shows whether a binary search finds the words when its
'   comparison does not order them as Excel does
'
' INPUTS
'   Sorted
'     The values of a sorted 1-column block, (1 To n, 1 To 1)
'
'   Key
'     The word to find
'
'   UseText
'     True: StrComp with vbTextCompare; False: < and = of this module
'     (Option Compare Binary)
'
' RETURNS
'   True when the search ends on the word
'
' BEHAVIOR
'   Halves the range until the word is found or the range is empty
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.BinFind"

    Dim LowIndex        As Long     'First row still possible
    Dim HighIndex       As Long     'Last row still possible
    Dim MidIndex        As Long     'Row compared
    Dim Comparison      As Long     'Sign of Sorted(MidIndex) against Key

'------------------------------------------------------------------------------
' SEARCH
'------------------------------------------------------------------------------
    'Halve the range
        LowIndex = 1
        HighIndex = UBound(Sorted, 1)
        Do While LowIndex <= HighIndex
            MidIndex = (LowIndex + HighIndex) \ 2
            If UseText Then
                Comparison = StrComp(CStr(Sorted(MidIndex, 1)), Key, vbTextCompare)
            ElseIf CStr(Sorted(MidIndex, 1)) = Key Then
                Comparison = 0
            ElseIf CStr(Sorted(MidIndex, 1)) < Key Then
                Comparison = -1
            Else
                Comparison = 1
            End If
            If Comparison = 0 Then
                BinFind = True
                Exit Function
            ElseIf Comparison < 0 Then
                LowIndex = MidIndex + 1
            Else
                HighIndex = MidIndex - 1
            End If
        Loop

End Function

'
'------------------------------------------------------------------------------
'
'                                  PRE-FLIGHT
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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.Preflight"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH11_RunAllForce."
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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.ProcessCount"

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.CpuLoad"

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
'                              DEFINE THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the title, size, variant labels and reference variants of every
'   group
'
' WHY THIS EXISTS
'   The harness prints and checks every group from this description
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls DefineGroup for groups 1 to 27. A group without a reference list
'   compares every variant with variant 1; a list gives, per variant, the
'   variant it must match, or itself when only its own runs are compared
'
' ERROR POLICY
'   None of its own: errors go to the caller's handler
'
' DEPENDENCIES
'   DefineGroup
'
' NOTES
'   The data of each group is built by OpenGroup when the group starts
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.Setup"

    Dim GroupIndex      As Long     'Current group of a repeated definition

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Group 1: a second Excel instance
        DefineGroup 1, "write and read back " & Format$(XP_CELLS, "#,##0") & " cells", XP_CELLS, XP_CELLS, _
            Array("this instance: per-cell writes, then per-cell reads", _
                  "second instance: per-cell writes, then per-cell reads", _
                  "this instance: one block write, one block read", _
                  "second instance: one block write, one block read"), Empty
    'Groups 2-4: ADO
        DefineGroup 2, "read " & Format$(ADO_ROWS, "#,##0") & " rows x 4 fields of a disconnected Recordset", _
            ADO_ROWS, ADO_ROWS, _
            Array("MoveNext loop, rs.Fields(""Name"").Value", _
                  "MoveNext loop, rs.Fields(1).Value", _
                  "MoveNext loop, cached Field objects, f.Value", _
                  "GetRows, then a loop over the array", _
                  "Range.CopyFromRecordset, then one block read"), Empty
        DefineGroup 3, "add " & Format$(ADO_ROWS, "#,##0") & " rows of 4 fields to a disconnected Recordset", _
            ADO_ROWS, ADO_ROWS, _
            Array("AddNew, rs.Fields(""Name"").Value = ..., Update", _
                  "AddNew, rs.Fields(1).Value = ..., Update", _
                  "AddNew FieldNames, Array(values), no Update call"), Empty
        DefineGroup 4, Format$(ACE_QUERIES, "#,##0") & " parameterized queries on a " & _
            Format$(ACE_ROWS, "#,##0") & "-row ACE table", ACE_QUERIES, ACE_QUERIES, _
            Array("Command, Prepared = False, parameter set per query", _
                  "Command, Prepared = True, parameter set per query", _
                  "Connection.Execute, the Id joined into the SQL"), Empty
    'Groups 5-6: list controls on a UserForm
        DefineGroup 5, "fill a ListBox with " & Format$(LIST_N, "#,##0") & " items", LIST_N, LIST_N, _
            Array("form shown: AddItem per item", _
                  "form shown, ListBox hidden while filled: AddItem", _
                  "form shown: .List = array", _
                  "form loaded, not shown: AddItem per item", _
                  "form loaded, not shown: .List = array"), Empty
        DefineGroup 6, "fill a ComboBox with " & Format$(LIST_N, "#,##0") & " items", LIST_N, LIST_N, _
            Array("form shown: AddItem per item", _
                  "form shown, ComboBox hidden while filled: AddItem", _
                  "form shown: .List = array", _
                  "form loaded, not shown: AddItem per item", _
                  "form loaded, not shown: .List = array"), Empty
    'Groups 7-9: arithmetic
        DefineGroup 7, Format$(ARITH_N, "#,##0") & " passes of s = s + x ^ k, x whole, 0-1023", _
            ARITH_N, ARITH_N, _
            Array("x ^ 2", "x * x", "x ^ 3", "x * x * x"), Array(1, 1, 3, 3)
        DefineGroup 8, Format$(ARITH_N, "#,##0") & " passes of s = s + a / 7 as a whole number", _
            ARITH_N, ARITH_N, _
            Array("a \ b", "Int(a / b)", "CLng(a / b), rounds: its own checksum"), Array(1, 1, 3)
        DefineGroup 9, Format$(ARITH_N, "#,##0") & " passes in Double, Currency and Single", _
            ARITH_N, ARITH_N, _
            Array("Double: s = s + a", "Currency: s = s + a", "Single: s = s + a", _
                  "Double: s = s + a * b", "Currency: s = s + a * b", "Single: s = s + a * b", _
                  "Double: s = s + a / c", "Currency: s = s + a / c", "Single: s = s + a / c"), _
            Array(1, 1, 1, 4, 4, 4, 7, 7, 7)
    'Group 10: reference chains
        DefineGroup 10, "read " & Format$(REF_N, "#,##0") & " cells of column A", REF_N, REF_N, _
            Array("ThisWorkbook.Worksheets(REF_SHEET).Cells(r, 1).Value2", _
                  "Set ws once, ws.Cells(r, 1).Value2", _
                  "With ws: .Cells(r, 1).Value2", _
                  "one block read, then the array"), Empty
    'Groups 11-13: the operand of And
        DefineGroup 11, Format$(COND_N, "#,##0") & " passes, Cond = (i And 3) <> 0", COND_N, COND_N, _
            CondLabels(), Array(1, 1, 3, 3)
        DefineGroup 12, Format$(COND_CELL_N, "#,##0") & " passes, Cond = ws.Cells(r, 1).Value2 > 512", _
            COND_CELL_N, COND_CELL_N, CondLabels(), Array(1, 1, 3, 3)
        DefineGroup 13, Format$(COND_N, "#,##0") & " passes, Cond = IsKept(i), a function call", _
            COND_N, COND_N, CondLabels(), Array(1, 1, 3, 3)
    'Group 14: string compares
        DefineGroup 14, "count 1 key of 50 in " & Format$(STR_N, "#,##0") & " mixed-case accented strings", _
            STR_N, STR_N, _
            Array("s = t, Option Compare Binary: case-sensitive", _
                  "StrComp(s, t, vbTextCompare) = 0", _
                  "LCase$(s) = LCase$(t)", _
                  "InStr(1, s, t, vbTextCompare) = 1, same lengths", _
                  "s = t in a module under Option Compare Text"), Array(1, 2, 2, 2, 2)
    'Groups 15-17: an argument in extra parentheses
        DefineGroup 15, Format$(PAREN_CALLS, "#,##0") & " calls with a " & Format$(ARR_ROWS, "#,##0") & _
            " x " & ARR_COLS & " Variant array", PAREN_CALLS, PAREN_CALLS, ParenLabels(), Empty
        DefineGroup 16, Format$(TEXT_CALLS, "#,##0") & " calls with a " & Format$(TEXT_CHARS, "#,##0") & _
            "-character string", TEXT_CALLS, TEXT_CALLS, ParenLabels(), Empty
        DefineGroup 17, Format$(PAREN_CALLS, "#,##0") & " calls with a " & Format$(ARR_ROWS, "#,##0") & _
            " x " & ARR_COLS & " Range", PAREN_CALLS, PAREN_CALLS, ParenLabels(), Empty
    'Groups 18-20: shrinking and rewriting a string
        DefineGroup 18, "split " & Format$(TOK_S, "#,##0") & " tokens of 9 digits (" & _
            Format$(TOK_S * 10 / 1000, "0") & " KB) and add them up", TOK_S, TOK_S, SplitLabels(), Empty
        DefineGroup 19, "split " & Format$(TOK_L, "#,##0") & " tokens of 9 digits (" & _
            Format$(TOK_L * 10 / 1000, "0") & " KB) and add them up", TOK_L, TOK_L, SplitLabels(), Empty
        DefineGroup 20, Format$(MID_OPS, "#,##0") & " replacements of 10 characters", MID_OPS, MID_OPS, _
            Array("1,000 chars: Mid$(X, p, 10) = piece", _
                  "1,000 chars: X = Left$(X, p - 1) & piece & Mid$(...)", _
                  "100,000 chars: Mid$(X, p, 10) = piece", _
                  "100,000 chars: X = Left$(X, p - 1) & piece & Mid$(...)", _
                  "1,000,000 chars: Mid$(X, p, 10) = piece", _
                  "1,000,000 chars: X = Left$(X, p - 1) & piece & Mid$(...)"), _
            Array(1, 1, 3, 3, 5, 5)
    'Groups 21-23: removing array elements
        For GroupIndex = 21 To 23
            DefineGroup GroupIndex, "remove the multiples of 100 (about 1%) from " & _
                Format$(DeleteSize(GroupIndex), "#,##0") & " Longs", DeleteSize(GroupIndex), _
                DeleteSize(GroupIndex), _
                Array("shift the tail, ReDim Preserve per removal", _
                      "swap with the last, ReDim Preserve per removal", _
                      "swap with the last, count only, one ReDim at the end", _
                      "copy the kept items to a second array, one pass"), Empty
        Next GroupIndex
    'Groups 24-25: file reads and writes
        DefineGroup 24, "read a " & Format$(FILE_BYTES, "#,##0") & "-byte file and add up its bytes", _
            FILE_BYTES, FILE_BYTES, _
            Array("Get one Byte at a time", _
                  "Get " & Format$(CHUNK_BYTES, "#,##0") & "-byte chunks", _
                  "one Get of the whole file"), Empty
        DefineGroup 25, "write and read back " & Format$(LONG_N, "#,##0") & " Longs", LONG_N, LONG_N, _
            Array("one Put and one Get of the whole array", _
                  "Put and Get per element"), Empty
    'Group 26: removing Collection items
        DefineGroup 26, "remove " & Format$(COLL_N / 2, "#,##0") & " of " & Format$(COLL_N, "#,##0") & _
            " items, the odd values", COLL_N, COLL_N, _
            Array("Collection: For i = Count To 1 Step -1, Remove i", _
                  "Collection: copy the kept items to a new Collection", _
                  "Long array: copy the kept items to a second array"), Empty
    'Group 27: the loop counter
        DefineGroup 27, Format$(COUNTER_N, "#,##0") & " passes, s As Long", COUNTER_N, COUNTER_N, _
            Array("Long counter: s = s + (i And 7)", _
                  "Variant counter (As Variant): s = s + (i And 7)", _
                  "implicit Variant counter (Dim i): s = s + (i And 7)", _
                  "Long counter: s = s + 1", _
                  "Variant counter (As Variant): s = s + 1", _
                  "implicit Variant counter (Dim i): s = s + 1"), _
            Array(1, 1, 1, 4, 4, 4)

End Sub

Private Function CondLabels() As Variant

'
'------------------------------------------------------------------------------
'                            LABELS OF GROUPS 11-13
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the four variant labels shared by groups 11-13
'
' RETURNS
'   An array of four labels
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'a True then a False, And against nested If
        CondLabels = Array("a True: If a And Cond Then", _
                           "a True: If a Then If Cond Then (nested)", _
                           "a False: If a And Cond Then", _
                           "a False: If a Then If Cond Then (nested)")

End Function

Private Function ParenLabels() As Variant

'
'------------------------------------------------------------------------------
'                            LABELS OF GROUPS 15-17
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the four variant labels shared by groups 15-17
'
' RETURNS
'   An array of four labels
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The plain call first, then the parenthesised forms
        ParenLabels = Array("TakeArg x", _
                            "TakeArg (x)", _
                            "Call TakeArg((x))", _
                            "Call TakeArg(x)")

End Function

Private Function SplitLabels() As Variant

'
'------------------------------------------------------------------------------
'                            LABELS OF GROUPS 18-19
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the three variant labels shared by groups 18-19
'
' RETURNS
'   An array of three labels
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Head-chopping first
        SplitLabels = Array("X = Mid$(X, p + 1) per token (head-chopping)", _
                            "InStr from a moving start, Mid$ per token", _
                            "Split, then a loop over the array")

End Function

Private Function DeleteSize(ByVal g As Long) As Long

'
'------------------------------------------------------------------------------
'                          ARRAY SIZE OF GROUPS 21-23
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of elements of group 21, 22 or 23
'
' INPUTS
'   g
'     The group, 21 to 23
'
' RETURNS
'   DEL_S, DEL_M or DEL_L
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'One size per group
        Select Case g
            Case 21
                DeleteSize = DEL_S
            Case 22
                DeleteSize = DEL_M
            Case Else
                DeleteSize = DEL_L
        End Select

End Function

Private Function MidSize(ByVal v As Long) As Long

'
'------------------------------------------------------------------------------
'                           STRING SIZE OF GROUP 20
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the length of the string of one variant of group 20
'
' INPUTS
'   v
'     The variant, 1 to 6
'
' RETURNS
'   MID_S for variants 1-2, MID_M for 3-4, MID_L for 5-6
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Two variants per size
        Select Case v
            Case 1, 2
                MidSize = MID_S
            Case 3, 4
                MidSize = MID_M
            Case Else
                MidSize = MID_L
        End Select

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.AddSheet"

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.DeleteSheet"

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
'               CLOSE EVERY GROUP AND DELETE THE SCRATCH SHEETS
'------------------------------------------------------------------------------
' PURPOSE
'   Closes every group, so that no sheet, file, form or second Excel
'   instance is left
'
' WHY THIS EXISTS
'   The run must leave the workbook and the machine as it found them,
'   apart from the result sheet, even after an error outside a group
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls CloseGroup for every group and deletes the sheet of the facts
'
' ERROR POLICY
'   Best-effort: every error is ignored
'
' DEPENDENCIES
'   CloseGroup, DeleteSheet
'
' NOTES
'   Called from the exit path of BENCH11_Run; RunGroup has already closed
'   each group it ran
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.CleanupAll"

    Dim GroupIndex      As Long     'Group being closed

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' CLOSE EVERYTHING
'------------------------------------------------------------------------------
    'Every group, then the sheet of the facts
        For GroupIndex = 1 To GROUPS
            CloseGroup GroupIndex
        Next GroupIndex
        DeleteSheet FACT_SHEET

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
    ByVal Labels As Variant, _
    ByVal Refs As Variant)
'
'------------------------------------------------------------------------------
'                              DESCRIBE ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the title, size, operation count, variant labels and reference
'   variants of one group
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
'   Labels
'     An array of variant labels; its length sets the number of variants
'
'   Refs
'     Empty: every variant must give the result of variant 1. Otherwise an
'     array with, per variant, the variant whose result it must give;
'     itself when only its own runs are compared
'
' NOTES
'   Labels and Refs are passed ByVal As Variant: the checker reports
'   PERF025 here
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.DefineGroup"

    Dim LabelIndex  As Long     'Variant whose label is stored

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Title, size and operations
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
    'One label and one reference per variant
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelIndex = 1 To m_Count(g)
            m_Label(g, LabelIndex) = Labels(LBound(Labels) + LabelIndex - 1)
            If IsArray(Refs) Then
                m_Ref(g, LabelIndex) = Refs(LBound(Refs) + LabelIndex - 1)
            Else
                m_Ref(g, LabelIndex) = 1
            End If
        Next LabelIndex

End Sub

Private Sub OpenGroup(ByVal g As Long)

'
'------------------------------------------------------------------------------
'                          BUILD WHAT ONE GROUP NEEDS
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: builds the data, sheet, file, form or second Excel instance
'   of one group before its warm-up
'
' WHY THIS EXISTS
'   Each group holds its resources only while it runs, so that one group
'   that fails cannot leave them to the next
'
' INPUTS
'   g
'     The group, 1 to GROUPS
'
' RETURNS
'   Nothing; sets m_Skip when a resource the group needs is missing
'
' BEHAVIOR
'   - 1: scratch sheet and the second Excel instance (OpenSecondExcel)
'   - 2: scratch sheet and a Recordset of ADO_ROWS rows
'   - 3: the names of the rows
'   - 4: the ACE database (OpenAce)
'   - 5-6: the UserForm and its list control (OpenForm)
'   - 10, 12, 17: a scratch sheet with values in column A or a block
'   - 14: the strings and the key
'   - 15-16: the array or the string passed to the callee
'   - 18-19: the token string
'   - 21-23, 25: the input values; 24-25: the temporary file name
'
' ERROR POLICY
'   None of its own: errors go to RunGroup, which reports the group as
'   FAILED
'
' DEPENDENCIES
'   AddSheet, NewRecordset, OpenSecondExcel, OpenAce, OpenForm, TempName,
'   DeleteSize
'
' NOTES
'   Groups 7-9, 11, 13, 20 and 26-27 build nothing here
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.OpenGroup"

    Dim ItemIndex       As Long         'Current item
    Dim ColumnIndex     As Long         'Current column
    Dim Values()        As Variant      'Block written to a sheet or kept
    Dim Words(0 To 15)  As String       'Group 14, the 16 case forms of the word
    Dim Suffixes()      As String       'Group 14, the 50 key suffixes
    Dim Bytes()         As Byte         'Group 24, the file content
    Dim FileNumber      As Integer      'Group 24, the file written
    Dim Tokens()        As String       'Groups 18-19, the tokens

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'One case per group
        Select Case g
            Case 1
                Set m_Ws = AddSheet(SHEET_PREFIX & g)
                OpenSecondExcel
            Case 2
                Set m_Ws = AddSheet(SHEET_PREFIX & g)
                Set m_Rs = NewRecordset()
                For ItemIndex = 1 To ADO_ROWS
                    m_Rs.AddNew Array("Id", "Name", "Amount", "Qty"), _
                        Array(ItemIndex, "N" & Format$(ItemIndex, "000000"), ItemIndex * 0.25, ItemIndex Mod 97)
                Next ItemIndex
            Case 3
                ReDim m_Names(1 To ADO_ROWS)
                For ItemIndex = 1 To ADO_ROWS
                    m_Names(ItemIndex) = "N" & Format$(ItemIndex, "000000")
                Next ItemIndex
            Case 4
                OpenAce
            Case 5, 6
                OpenForm g
            Case 10, 12
                Set m_Ws = AddSheet(SHEET_PREFIX & g)
                ReDim Values(1 To REF_N, 1 To 1)
                For ItemIndex = 1 To REF_N
                    Values(ItemIndex, 1) = ItemIndex
                Next ItemIndex
                m_Ws.Range("A1").Resize(REF_N, 1).Value2 = Values
            Case 14
                For ItemIndex = 0 To 15
                    Words(ItemIndex) = IIf(ItemIndex And 1, "C", "c") & IIf(ItemIndex And 2, "A", "a") & _
                        IIf(ItemIndex And 4, "F", "f") & IIf(ItemIndex And 8, ChrW$(201), ChrW$(233))
                Next ItemIndex
                ReDim Suffixes(0 To 49)
                For ItemIndex = 0 To 49
                    Suffixes(ItemIndex) = Format$(ItemIndex, "0000")
                Next ItemIndex
                ReDim m_Strs(1 To STR_N)
                For ItemIndex = 1 To STR_N
                    m_Strs(ItemIndex) = Words((ItemIndex \ 50) And 15) & Suffixes(ItemIndex Mod 50)
                Next ItemIndex
                m_Target = Words(1) & Suffixes(7)
            Case 15, 17
                ReDim Values(1 To ARR_ROWS, 1 To ARR_COLS)
                For ItemIndex = 1 To ARR_ROWS
                    For ColumnIndex = 1 To ARR_COLS
                        Values(ItemIndex, ColumnIndex) = ItemIndex + ColumnIndex
                    Next ColumnIndex
                Next ItemIndex
                If g = 15 Then
                    m_Arr = Values
                Else
                    Set m_Ws = AddSheet(SHEET_PREFIX & g)
                    Set m_Rng = m_Ws.Range("A1").Resize(ARR_ROWS, ARR_COLS)
                    m_Rng.Value2 = Values
                End If
            Case 16
                m_Text = String$(TEXT_CHARS, "x")
            Case 18, 19
                ReDim Tokens(0 To m_N(g) - 1)
                For ItemIndex = 1 To m_N(g)
                    Tokens(ItemIndex - 1) = Format$(ItemIndex, "000000000")
                Next ItemIndex
                m_Text = Join(Tokens, ",") & ","
            Case 21, 22, 23
                ReDim m_Src(1 To DeleteSize(g))
                For ItemIndex = 1 To DeleteSize(g)
                    m_Src(ItemIndex) = (ItemIndex * 7919&) Mod 100003
                Next ItemIndex
            Case 24
                ReDim Bytes(1 To FILE_BYTES)
                For ItemIndex = 1 To FILE_BYTES
                    Bytes(ItemIndex) = ItemIndex Mod 251
                Next ItemIndex
                m_TempFile = TempName("bin")
                FileNumber = FreeFile
                Open m_TempFile For Binary Access Write As #FileNumber
                Put #FileNumber, 1, Bytes
                Close #FileNumber
            Case 25
                ReDim m_Src(1 To LONG_N)
                For ItemIndex = 1 To LONG_N
                    m_Src(ItemIndex) = ((ItemIndex Mod 100003) * 7919&) Mod 100003
                Next ItemIndex
                m_TempFile = TempName("bin")
            Case Else
                'Groups 7-9, 11, 13, 20 and 26-27 build their data per run
        End Select

End Sub

Private Sub OpenSecondExcel()

'
'------------------------------------------------------------------------------
'                    START A SECOND, HIDDEN EXCEL INSTANCE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 1: starts a second Excel instance with one workbook
'
' WHY THIS EXISTS
'   Every call to its cells crosses a process boundary, which is what the
'   book's claim is about
'
' INPUTS
'   None
'
' RETURNS
'   Nothing; sets m_XlApp, m_XlWb and m_XlWs, or m_Skip when Excel cannot
'   be started
'
' BEHAVIOR
'   CreateObject("Excel.Application"), hidden, alerts and screen updating
'   off, one new workbook, calculation manual
'
' ERROR POLICY
'   A failed start sets m_Skip with the error; later errors go to RunGroup
'
' DEPENDENCIES
'   m_XlApp, m_XlWb, m_XlWs
'
' NOTES
'   CloseGroup quits the instance, after a failure too
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' START EXCEL
'------------------------------------------------------------------------------
    'A missing or blocked Excel automation skips the group
        On Error Resume Next
        Set m_XlApp = CreateObject("Excel.Application")
        If Err.Number <> 0 Then
            m_Skip = "a second Excel instance could not be started (error " & Err.Number & ": " & _
                Err.Description & ")"
            Exit Sub
        End If
        On Error GoTo 0

'------------------------------------------------------------------------------
' OPEN A WORKBOOK
'------------------------------------------------------------------------------
    'Hidden, quiet, one workbook, manual calculation
        m_XlApp.Visible = False
        m_XlApp.DisplayAlerts = False
        m_XlApp.ScreenUpdating = False
        Set m_XlWb = m_XlApp.Workbooks.Add
        m_XlApp.Calculation = xlCalculationManual
        Set m_XlWs = m_XlWb.Worksheets(1)

End Sub

Private Sub OpenAce()

'
'------------------------------------------------------------------------------
'                       CREATE A TEMPORARY ACE DATABASE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 4: creates a temporary .accdb with one table of ACE_ROWS rows and
'   opens a connection to it
'
' WHY THIS EXISTS
'   Command.Prepared needs a provider; a disconnected Recordset has none
'
' INPUTS
'   None
'
' RETURNS
'   Nothing; sets m_Cn and m_TempFile, or m_Skip when no ACE provider can
'   create the database
'
' BEHAVIOR
'   Tries Microsoft.ACE.OLEDB.16.0, then 12.0, with ADOX.Catalog.Create;
'   creates BenchT (Id primary key, Amount = 2 * Id) and fills it in one
'   transaction
'
' ERROR POLICY
'   No provider sets m_Skip; later errors go to RunGroup
'
' DEPENDENCIES
'   TempName, ADOX.Catalog (late bound), ADODB.Connection
'
' NOTES
'   CloseGroup closes the connection and deletes the file
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.OpenAce"

    Dim Catalog         As Object       'ADOX.Catalog that creates the file
    Dim Providers       As Variant      'Provider names to try
    Dim ProviderIndex   As Long         'Provider tried
    Dim ProviderName    As String       'Provider that worked
    Dim RowIndex        As Long         'Row inserted

'------------------------------------------------------------------------------
' CREATE THE DATABASE
'------------------------------------------------------------------------------
    'Try each provider; none skips the group
        m_TempFile = TempName("accdb")
        Providers = Array("Microsoft.ACE.OLEDB.16.0", "Microsoft.ACE.OLEDB.12.0")
        On Error Resume Next
        For ProviderIndex = 0 To UBound(Providers)
            Err.Clear
            Set Catalog = CreateObject("ADOX.Catalog")
            Catalog.Create "Provider=" & Providers(ProviderIndex) & ";Data Source=" & m_TempFile
            If Err.Number = 0 Then
                ProviderName = Providers(ProviderIndex)
                Exit For
            End If
        Next ProviderIndex
        Err.Clear
        Catalog.ActiveConnection.Close
        Set Catalog = Nothing
        On Error GoTo 0
        If Len(ProviderName) = 0 Then
            m_Skip = "no ACE OLE DB provider (16.0 or 12.0) could create a database, so Prepared " & _
                "is not measured"
            Exit Sub
        End If

'------------------------------------------------------------------------------
' FILL THE TABLE
'------------------------------------------------------------------------------
    'One table, ACE_ROWS rows, in one transaction
        Set m_Cn = New ADODB.Connection
        m_Cn.Open "Provider=" & ProviderName & ";Data Source=" & m_TempFile
        m_Cn.Execute "CREATE TABLE BenchT (Id INTEGER CONSTRAINT PK_BenchT PRIMARY KEY, Amount DOUBLE)", , _
            adCmdText + adExecuteNoRecords
        m_Cn.BeginTrans
        For RowIndex = 1 To ACE_ROWS
            m_Cn.Execute "INSERT INTO BenchT (Id, Amount) VALUES (" & RowIndex & ", " & 2 * RowIndex & ")", , _
                adCmdText + adExecuteNoRecords
        Next RowIndex
        m_Cn.CommitTrans

End Sub

Private Sub OpenForm(ByVal g As Long)

'
'------------------------------------------------------------------------------
'                      LOAD THE USERFORM AND ADD THE LIST
'------------------------------------------------------------------------------
' PURPOSE
'   Groups 5-6: loads the UserForm fBench11List and adds a ListBox or a
'   ComboBox to it, then builds the items
'
' WHY THIS EXISTS
'   An exported .frm needs its .frx; an empty form inserted by hand and
'   controls added at run time need neither
'
' INPUTS
'   g
'     5 for a ListBox, 6 for a ComboBox
'
' RETURNS
'   Nothing; sets m_Form, m_ListBox or m_ComboBox and m_Items, or m_Skip
'   when the form is missing
'
' BEHAVIOR
'   VBA.UserForms.Add(FORM_NAME), not shown; Controls.Add of
'   Forms.ListBox.1 or Forms.ComboBox.1; LIST_N items "Item 00001" in a
'   0-based Variant array
'
' ERROR POLICY
'   A missing form sets m_Skip; later errors go to RunGroup
'
' DEPENDENCIES
'   FORM_NAME, MSForms
'
' NOTES
'   CloseGroup unloads the form
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.OpenForm"

    Dim ItemIndex       As Long         'Current item
    Dim Items()         As Variant      'Items, 0-based

'------------------------------------------------------------------------------
' LOAD THE FORM
'------------------------------------------------------------------------------
    'A missing form skips the group
        On Error Resume Next
        Set m_Form = VBA.UserForms.Add(FORM_NAME)
        If Err.Number <> 0 Then
            m_Skip = "no UserForm named " & FORM_NAME & " in this project (error " & Err.Number & _
                "): insert an empty one"
            Set m_Form = Nothing
            Exit Sub
        End If
        On Error GoTo 0

'------------------------------------------------------------------------------
' ADD THE LIST
'------------------------------------------------------------------------------
    'Size the form, add the control
        m_Form.Caption = "M_BookBench11"
        m_Form.Width = 300
        m_Form.Height = 300
        If g = 5 Then
            Set m_ListBox = m_Form.Controls.Add("Forms.ListBox.1", "BenchList", True)
            m_ListBox.Move 6, 6, 270, 250
        Else
            Set m_ComboBox = m_Form.Controls.Add("Forms.ComboBox.1", "BenchCombo", True)
            m_ComboBox.Move 6, 6, 270, 20
        End If
    'The items, 0-based for .List
        ReDim Items(0 To LIST_N - 1)
        For ItemIndex = 0 To LIST_N - 1
            Items(ItemIndex) = "Item " & Format$(ItemIndex + 1, "00000")
        Next ItemIndex
        m_Items = Items

End Sub

Private Function NewRecordset() As ADODB.Recordset

'
'------------------------------------------------------------------------------
'                    CREATE AN EMPTY DISCONNECTED RECORDSET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns an open, empty Recordset with the fields Id, Name, Amount and
'   Qty, built in memory
'
' INPUTS
'   None
'
' RETURNS
'   The open Recordset
'
' NOTES
'   Client cursor, static, batch optimistic: no provider is needed
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.NewRecordset"

    Dim NewRs       As ADODB.Recordset      'Recordset built

'------------------------------------------------------------------------------
' BUILD
'------------------------------------------------------------------------------
    'Four fields, then open
        Set NewRs = New ADODB.Recordset
        NewRs.CursorLocation = adUseClient
        NewRs.Fields.Append "Id", adInteger
        NewRs.Fields.Append "Name", adVarWChar, 20
        NewRs.Fields.Append "Amount", adDouble
        NewRs.Fields.Append "Qty", adInteger
        NewRs.Open , , adOpenStatic, adLockBatchOptimistic

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the Recordset
        Set NewRecordset = NewRs

End Function

Private Function TempName(ByVal Extension As String) As String

'
'------------------------------------------------------------------------------
'                            NAME A TEMPORARY FILE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a file name in the TEMP folder for groups 4 and 24-25
'
' INPUTS
'   Extension
'     The extension, without the dot
'
' RETURNS
'   TEMP\BENCH11_hhnnss.<Extension>
'
' NOTES
'   The output never prints it
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'TEMP folder, time-stamped name
        TempName = Environ$("TEMP") & "\BENCH11_" & Format$(Now, "hhnnss") & "." & Extension

End Function

Private Sub CloseGroup(ByVal g As Long)

'
'------------------------------------------------------------------------------
'                          FREE WHAT ONE GROUP BUILT
'------------------------------------------------------------------------------
' PURPOSE
'   Quits the second Excel instance, closes the connection, unloads the
'   form, deletes the temporary file and the scratch sheet, and frees the
'   data
'
' WHY THIS EXISTS
'   Nothing of a group may be left, after a failure too
'
' INPUTS
'   g
'     The group, 1 to GROUPS
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Group-specific resources first (1, 4, 5-6), then what any group may
'   hold: the Recordset, the Range, the Collection, the temporary file,
'   the arrays and strings, and the sheet BENCH11_G<g>
'
' ERROR POLICY
'   Best-effort: every error is ignored
'
' DEPENDENCIES
'   DeleteSheet
'
' NOTES
'   Safe to call for a group that never opened. Close with no argument
'   closes every file opened with Open: a group 24-25 error between Open
'   and Close would otherwise keep the temporary file open and undeletable;
'   the module runs alone in an empty workbook
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: ignore every error
        On Error Resume Next

'------------------------------------------------------------------------------
' FREE THE RESOURCES OF THE GROUP
'------------------------------------------------------------------------------
    'The second instance, the connection, the form
        Select Case g
            Case 1
                Set m_XlWs = Nothing
                If Not m_XlWb Is Nothing Then m_XlWb.Close False
                Set m_XlWb = Nothing
                If Not m_XlApp Is Nothing Then m_XlApp.Quit
                Set m_XlApp = Nothing
            Case 4
                Set m_Cmd = Nothing
                If Not m_Cn Is Nothing Then
                    If m_Cn.State <> adStateClosed Then m_Cn.Close
                End If
                Set m_Cn = Nothing
            Case 5, 6
                Set m_ListBox = Nothing
                Set m_ComboBox = Nothing
                If Not m_Form Is Nothing Then Unload m_Form
                Set m_Form = Nothing
            Case Else
                'Other groups hold only what is freed below
        End Select

'------------------------------------------------------------------------------
' FREE WHAT ANY GROUP MAY HOLD
'------------------------------------------------------------------------------
    'Objects
        If Not m_Rs Is Nothing Then
            If m_Rs.State <> adStateClosed Then m_Rs.Close
        End If
        Set m_Rs = Nothing
        Set m_Rng = Nothing
        Set m_Coll = Nothing
    'The temporary file: close what a failed Put or Get left open, so Kill works
        Close
        If Len(m_TempFile) > 0 Then
            If Len(Dir$(m_TempFile)) > 0 Then Kill m_TempFile
        End If
        m_TempFile = vbNullString
    'Arrays and strings
        Erase m_Names
        Erase m_Strs
        Erase m_Src
        Erase m_Work
        Erase m_Back
        m_Items = Empty
        m_Arr = Empty
        m_Text = vbNullString
        m_Target = vbNullString
    'The scratch sheet
        DeleteSheet SHEET_PREFIX & g
        Set m_Ws = Nothing

'------------------------------------------------------------------------------
' RESTORE ERROR HANDLING
'------------------------------------------------------------------------------
    'Restore normal error handling
        On Error GoTo 0

End Sub

Private Sub Prepare(ByVal g As Long, ByVal v As Long)

'
'------------------------------------------------------------------------------
'                     RESET THE STATE BEFORE ONE TIMED RUN
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: resets what the last run changed and builds what the next run
'   starts from
'
' WHY THIS EXISTS
'   Every run starts from the same state, so every run does the same work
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
'   - 1: clears the cells written, in both instances
'   - 2: moves to the first row, clears the block of CopyFromRecordset
'   - 3: a new empty Recordset
'   - 4: a new Command, Prepared False (v 1) or True (v 2)
'   - 5-6: clears the list, shows the form (v 1-3) or hides it (v 4-5),
'     then lets it paint
'   - 20: a new string of the size of the variant
'   - 21-23: a fresh copy of the input array
'   - 25: deletes the file and the values read back
'   - 26: a new Collection (v 1-2) or Long array (v 3) of 1 to COLL_N
'
' ERROR POLICY
'   None of its own: errors go to RunGroup
'
' DEPENDENCIES
'   NewRecordset, MidSize
'
' NOTES
'   The other groups keep nothing between runs
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.Prepare"

    Dim ItemIndex       As Long     'Current item

'------------------------------------------------------------------------------
' RESET
'------------------------------------------------------------------------------
    'One case per group
        Select Case g
            Case 1
                m_Ws.Range("A1").Resize(XP_CELLS, 1).ClearContents
                m_XlWs.Range("A1").Resize(XP_CELLS, 1).ClearContents
            Case 2
                m_Rs.MoveFirst
                m_Ws.Range("A1").Resize(ADO_ROWS, 4).ClearContents
            Case 3
                If Not m_Rs Is Nothing Then m_Rs.Close
                Set m_Rs = Nothing
                If v > 0 Then Set m_Rs = NewRecordset()
            Case 4
                Set m_Cmd = Nothing
                If v = 1 Or v = 2 Then
                    Set m_Cmd = New ADODB.Command
                    Set m_Cmd.ActiveConnection = m_Cn
                    m_Cmd.CommandType = adCmdText
                    m_Cmd.CommandText = "SELECT Amount FROM BenchT WHERE Id = ?"
                    m_Cmd.Prepared = (v = 2)
                    m_Cmd.Parameters.Append m_Cmd.CreateParameter("Id", adInteger, adParamInput, , 1)
                End If
            Case 5
                m_ListBox.Clear
                m_ListBox.Visible = True
                If v >= 1 And v <= 3 Then m_Form.Show vbModeless Else m_Form.Hide
                DoEvents
            Case 6
                m_ComboBox.Clear
                m_ComboBox.Visible = True
                If v >= 1 And v <= 3 Then m_Form.Show vbModeless Else m_Form.Hide
                DoEvents
            Case 20
                If v > 0 Then m_Text = String$(MidSize(v), "a") Else m_Text = vbNullString
            Case 21, 22, 23
                If v > 0 Then m_Work = m_Src Else Erase m_Work
            Case 25
                Erase m_Back
                If Len(Dir$(m_TempFile)) > 0 Then Kill m_TempFile
            Case 26
                Set m_Coll = Nothing
                Erase m_Work
                If v = 1 Or v = 2 Then
                    Set m_Coll = New Collection
                    For ItemIndex = 1 To COLL_N
                        m_Coll.Add ItemIndex
                    Next ItemIndex
                ElseIf v = 3 Then
                    ReDim m_Work(1 To COLL_N)
                    For ItemIndex = 1 To COLL_N
                        m_Work(ItemIndex) = ItemIndex
                    Next ItemIndex
                End If
            Case Else
                'The other groups keep nothing between runs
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
'   Every run is compared with the warm-up of its reference variant, so a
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
'   - 3: per row Id + Len(Name) + Amount + Qty, summed, plus 1E10 times
'     the row count
'   - 5-6: per item Len, summed, plus 1E6 times the item count
'   - 20: the sum of the bytes of the string plus 1E9 times its length
'   - 21-23, 26: the sum of the values kept plus 1E10 times their count
'   - 25: the sum of the values read back plus 1E12 times the values that
'     differ from those written
'   - other groups: RunResult
'
' BEHAVIOR
'   Reads what the run left in the Recordset, list, string, array,
'   Collection or values read back
'
' ERROR POLICY
'   None of its own: errors go to RunGroup
'
' DEPENDENCIES
'   m_Rs, m_ListBox, m_ComboBox, m_Text, m_Work, m_Coll, m_Back, m_Src
'
' NOTES
'   Group 26 reads the Collection when a run left one, the array otherwise
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.Verify"

    Dim ItemIndex       As Long         'Current item
    Dim ItemSum         As Double       'Sum of the items
    Dim RowValues       As Variant      'Group 3, GetRows
    Dim Bytes()         As Byte         'Group 20, the string as bytes
    Dim Item            As Variant      'Group 26, current item

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Read back, or pass the result through
        Select Case g
            Case 3
                m_Rs.MoveFirst
                RowValues = m_Rs.GetRows
                For ItemIndex = 0 To UBound(RowValues, 2)
                    ItemSum = ItemSum + RowValues(0, ItemIndex) + Len(RowValues(1, ItemIndex)) + _
                        RowValues(2, ItemIndex) + RowValues(3, ItemIndex)
                Next ItemIndex
                Verify = ItemSum + (UBound(RowValues, 2) + 1) * 10000000000#
            Case 5
                For ItemIndex = 0 To m_ListBox.ListCount - 1
                    ItemSum = ItemSum + Len(m_ListBox.List(ItemIndex))
                Next ItemIndex
                Verify = ItemSum + m_ListBox.ListCount * 1000000#
            Case 6
                For ItemIndex = 0 To m_ComboBox.ListCount - 1
                    ItemSum = ItemSum + Len(m_ComboBox.List(ItemIndex))
                Next ItemIndex
                Verify = ItemSum + m_ComboBox.ListCount * 1000000#
            Case 20
                Bytes = m_Text
                For ItemIndex = LBound(Bytes) To UBound(Bytes)
                    ItemSum = ItemSum + Bytes(ItemIndex)
                Next ItemIndex
                Verify = ItemSum + Len(m_Text) * 1000000000#
            Case 21, 22, 23
                For ItemIndex = 1 To UBound(m_Work)
                    ItemSum = ItemSum + m_Work(ItemIndex)
                Next ItemIndex
                Verify = ItemSum + UBound(m_Work) * 10000000000#
            Case 25
                For ItemIndex = 1 To LONG_N
                    ItemSum = ItemSum + m_Back(ItemIndex)
                    If m_Back(ItemIndex) <> m_Src(ItemIndex) Then ItemSum = ItemSum + 1000000000000#
                Next ItemIndex
                Verify = ItemSum
            Case 26
                If m_Coll Is Nothing Then
                    For ItemIndex = 1 To UBound(m_Work)
                        ItemSum = ItemSum + m_Work(ItemIndex)
                    Next ItemIndex
                    Verify = ItemSum + UBound(m_Work) * 10000000000#
                Else
                    For Each Item In m_Coll
                        ItemSum = ItemSum + Item
                    Next Item
                    Verify = ItemSum + m_Coll.Count * 10000000000#
                End If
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
'     The group, 1 to GROUPS
'
'   v
'     The variant of the group
'
' RETURNS
'   The value the group function returns
'
' BEHAVIOR
'   Calls the function of the group; shared functions get the group
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   G1_Process, G2_AdoRead, G3_AdoAdd, G4_Prepared, G5_ListBox,
'   G6_ComboBox, G7_Power, G8_IntDiv, G9_Types, G10_Refs, G_Cond,
'   G14_Compare, G_Paren, G_Split, G20_MidPut, G_Remove, G24_FileBytes,
'   G25_FileLongs, G26_Collection, G27_Counter
'
' NOTES
'   Inside the timed span. Const PROC_NAME is resolved when the module
'   compiles and Case Else is reached only by an unknown group, so neither
'   adds work to a timed run; the group functions follow the same rule
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Dispatch to the group function
        Select Case g
            Case 1
                RunCase = G1_Process(v)
            Case 2
                RunCase = G2_AdoRead(v)
            Case 3
                RunCase = G3_AdoAdd(v)
            Case 4
                RunCase = G4_Prepared(v)
            Case 5
                RunCase = G5_ListBox(v)
            Case 6
                RunCase = G6_ComboBox(v)
            Case 7
                RunCase = G7_Power(v)
            Case 8
                RunCase = G8_IntDiv(v)
            Case 9
                RunCase = G9_Types(v)
            Case 10
                RunCase = G10_Refs(v)
            Case 11, 12, 13
                RunCase = G_Cond(g, v)
            Case 14
                RunCase = G14_Compare(v)
            Case 15, 16, 17
                RunCase = G_Paren(g, v)
            Case 18, 19
                RunCase = G_Split(v)
            Case 20
                RunCase = G20_MidPut(v)
            Case 21, 22, 23
                RunCase = G_Remove(v)
            Case 24
                RunCase = G24_FileBytes(v)
            Case 25
                RunCase = G25_FileLongs(v)
            Case 26
                RunCase = G26_Collection(v)
            Case 27
                RunCase = G27_Counter(v)
            Case Else
                'No other group
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                  G1-G6: SECOND EXCEL INSTANCE, ADO, LIST CONTROLS
'
'------------------------------------------------------------------------------
'

Private Function G1_Process(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                 WRITE AND READ CELLS IN ONE OF TWO INSTANCES
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: writes the values 1 to XP_CELLS to column A and reads them back,
'   per cell or as one block, in this instance or in the second one
'
' WHY THIS EXISTS
'   The book says a call to an out-of-process component costs about 500x
'   an in-process call, so values should be passed in batches
'
' INPUTS
'   v
'     The form:
'       - 1: this instance, per cell
'       - 2: second instance, per cell
'       - 3: this instance, one block write and one block read
'       - 4: second instance, one block write and one block read
'
' RETURNS
'   The sum of the values read back
'
' BEHAVIOR
'   Writes, then reads, through a Worksheet variable bound to the sheet of
'   the instance
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Ws, m_XlWs
'
' NOTES
'   Both instances are reached through the same early-bound Worksheet
'   type; Prepare clears the cells before every run
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G1_Process"

    Dim Target      As Worksheet    'Sheet of the instance used
    Dim CellIndex   As Long         'Current cell
    Dim Block()     As Variant      'Values written as one block
    Dim ReadBack    As Variant      'Values read as one block
    Dim CellSum     As Double       'Sum of the values read

'------------------------------------------------------------------------------
' WRITE AND READ
'------------------------------------------------------------------------------
    'Choose the instance
        If v = 1 Or v = 3 Then Set Target = m_Ws Else Set Target = m_XlWs
    'Per cell, or one block each way
        Select Case v
            Case 1, 2
                For CellIndex = 1 To XP_CELLS
                    Target.Cells(CellIndex, 1).Value2 = CellIndex
                Next CellIndex
                For CellIndex = 1 To XP_CELLS
                    CellSum = CellSum + Target.Cells(CellIndex, 1).Value2
                Next CellIndex
            Case 3, 4
                ReDim Block(1 To XP_CELLS, 1 To 1)
                For CellIndex = 1 To XP_CELLS
                    Block(CellIndex, 1) = CellIndex
                Next CellIndex
                Target.Range("A1").Resize(XP_CELLS, 1).Value2 = Block
                ReadBack = Target.Range("A1").Resize(XP_CELLS, 1).Value2
                For CellIndex = 1 To XP_CELLS
                    CellSum = CellSum + ReadBack(CellIndex, 1)
                Next CellIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the values read
        G1_Process = CellSum

End Function

Private Function G2_AdoRead(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        READ EVERY ROW OF A RECORDSET
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: reads the 4 fields of every row of m_Rs in one of five ways
'
' WHY THIS EXISTS
'   The book says GetRows is noticeably faster than a MoveNext loop; the
'   tip collections add cached Field objects and field indexes
'
' INPUTS
'   v
'     The form:
'       - 1: MoveNext loop, rs.Fields("Name").Value
'       - 2: MoveNext loop, rs.Fields(index).Value
'       - 3: MoveNext loop, Field objects cached before the loop
'       - 4: GetRows, then a loop over the array
'       - 5: Range.CopyFromRecordset, then one block read of the sheet
'
' RETURNS
'   Per row Id + Len(Name) + Amount + Qty, summed
'
' BEHAVIOR
'   Reads from the first row (Prepare moves there) to the end
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Rs, m_Ws, ADODB
'
' NOTES
'   Amount is a multiple of 0.25, so every form adds up the same exact
'   values
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.G2_AdoRead"

    Dim IdField         As ADODB.Field      'Cached Id field
    Dim NameField       As ADODB.Field      'Cached Name field
    Dim AmountField     As ADODB.Field      'Cached Amount field
    Dim QtyField        As ADODB.Field      'Cached Qty field
    Dim RowValues       As Variant          'GetRows, fields x rows
    Dim Block           As Variant          'Block read from the sheet
    Dim RowIndex        As Long             'Current row
    Dim RowSum          As Double           'Running sum

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                Do Until m_Rs.EOF
                    RowSum = RowSum + m_Rs.Fields("Id").Value + Len(m_Rs.Fields("Name").Value) + _
                        m_Rs.Fields("Amount").Value + m_Rs.Fields("Qty").Value
                    m_Rs.MoveNext
                Loop
            Case 2
                Do Until m_Rs.EOF
                    RowSum = RowSum + m_Rs.Fields(0).Value + Len(m_Rs.Fields(1).Value) + _
                        m_Rs.Fields(2).Value + m_Rs.Fields(3).Value
                    m_Rs.MoveNext
                Loop
            Case 3
                Set IdField = m_Rs.Fields("Id")
                Set NameField = m_Rs.Fields("Name")
                Set AmountField = m_Rs.Fields("Amount")
                Set QtyField = m_Rs.Fields("Qty")
                Do Until m_Rs.EOF
                    RowSum = RowSum + IdField.Value + Len(NameField.Value) + AmountField.Value + QtyField.Value
                    m_Rs.MoveNext
                Loop
            Case 4
                RowValues = m_Rs.GetRows
                For RowIndex = 0 To UBound(RowValues, 2)
                    RowSum = RowSum + RowValues(0, RowIndex) + Len(RowValues(1, RowIndex)) + _
                        RowValues(2, RowIndex) + RowValues(3, RowIndex)
                Next RowIndex
            Case 5
                m_Ws.Range("A1").CopyFromRecordset m_Rs
                Block = m_Ws.Range("A1").Resize(ADO_ROWS, 4).Value2
                For RowIndex = 1 To ADO_ROWS
                    RowSum = RowSum + Block(RowIndex, 1) + Len(Block(RowIndex, 2)) + _
                        Block(RowIndex, 3) + Block(RowIndex, 4)
                Next RowIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the rows
        G2_AdoRead = RowSum

End Function

Private Function G3_AdoAdd(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                           ADD ROWS TO A RECORDSET
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: adds ADO_ROWS rows of 4 fields to the empty m_Rs
'
' WHY THIS EXISTS
'   The book says AddNew with arrays of names and values is about 3x
'   faster than setting each field and calling Update
'
' INPUTS
'   v
'     The form:
'       - 1: AddNew, each field by name, Update
'       - 2: AddNew, each field by index, Update
'       - 3: AddNew FieldNames, Array(values), which saves the row itself
'
' RETURNS
'   The number of rows added
'
' BEHAVIOR
'   Adds the rows Id = r, Name = m_Names(r), Amount = r * 0.25,
'   Qty = r Mod 97
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Rs, m_Names
'
' NOTES
'   Verify checksums the rows; the array of names of variant 3 is built
'   once, its array of values per row, as the book shows
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.G3_AdoAdd"

    Dim FieldNames      As Variant      'Variant 3, the field names
    Dim RowIndex        As Long         'Current row

'------------------------------------------------------------------------------
' ADD
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For RowIndex = 1 To ADO_ROWS
                    m_Rs.AddNew
                    m_Rs.Fields("Id").Value = RowIndex
                    m_Rs.Fields("Name").Value = m_Names(RowIndex)
                    m_Rs.Fields("Amount").Value = RowIndex * 0.25
                    m_Rs.Fields("Qty").Value = RowIndex Mod 97
                    m_Rs.Update
                Next RowIndex
            Case 2
                For RowIndex = 1 To ADO_ROWS
                    m_Rs.AddNew
                    m_Rs.Fields(0).Value = RowIndex
                    m_Rs.Fields(1).Value = m_Names(RowIndex)
                    m_Rs.Fields(2).Value = RowIndex * 0.25
                    m_Rs.Fields(3).Value = RowIndex Mod 97
                    m_Rs.Update
                Next RowIndex
            Case 3
                FieldNames = Array("Id", "Name", "Amount", "Qty")
                For RowIndex = 1 To ADO_ROWS
                    m_Rs.AddNew FieldNames, Array(RowIndex, m_Names(RowIndex), RowIndex * 0.25, RowIndex Mod 97)
                Next RowIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The rows added
        G3_AdoAdd = ADO_ROWS

End Function

Private Function G4_Prepared(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                     RUN A PARAMETERIZED QUERY REPEATEDLY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: runs ACE_QUERIES single-row queries on the ACE table
'
' WHY THIS EXISTS
'   The book says Prepared = True speeds up a parameterized query that is
'   run many times
'
' INPUTS
'   v
'     The form:
'       - 1: the Command of Prepare, Prepared = False
'       - 2: the Command of Prepare, Prepared = True
'       - 3: Connection.Execute with the Id joined into the SQL
'
' RETURNS
'   The sum of the Amount values read
'
' BEHAVIOR
'   Query q reads Id = 1 + q Mod ACE_ROWS; each Recordset is closed
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Cmd, m_Cn
'
' NOTES
'   Amount = 2 * Id, so every form adds up the same whole numbers
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.G4_Prepared"

    Dim Result          As ADODB.Recordset  'Rows of one query
    Dim QueryIndex      As Long             'Current query
    Dim AmountSum       As Double           'Running sum

'------------------------------------------------------------------------------
' QUERY
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1, 2
                For QueryIndex = 1 To ACE_QUERIES
                    m_Cmd.Parameters(0).Value = 1 + QueryIndex Mod ACE_ROWS
                    Set Result = m_Cmd.Execute
                    AmountSum = AmountSum + Result.Fields(0).Value
                    Result.Close
                Next QueryIndex
            Case 3
                For QueryIndex = 1 To ACE_QUERIES
                    Set Result = m_Cn.Execute("SELECT Amount FROM BenchT WHERE Id = " & (1 + QueryIndex Mod ACE_ROWS))
                    AmountSum = AmountSum + Result.Fields(0).Value
                    Result.Close
                Next QueryIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the amounts
        G4_Prepared = AmountSum

End Function

Private Function G5_ListBox(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                                FILL A LISTBOX
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: fills the empty ListBox with the LIST_N items
'
' WHY THIS EXISTS
'   The book says hiding a list control while it is filled is 10 times or
'   more faster; .List = array is the one-call alternative
'
' INPUTS
'   v
'     The form (Prepare shows the form for 1-3, hides it for 4-5):
'       - 1: AddItem per item
'       - 2: the ListBox hidden, AddItem per item, then shown again
'       - 3: .List = array
'       - 4: AddItem per item, form not shown
'       - 5: .List = array, form not shown
'
' RETURNS
'   The item count
'
' BEHAVIOR
'   Adds the items of m_Items in order
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_ListBox, m_Items
'
' NOTES
'   Same code as G6_ComboBox on another control type
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G5_ListBox"

    Dim ItemIndex   As Long     'Current item

'------------------------------------------------------------------------------
' FILL
'------------------------------------------------------------------------------
    'One form per variant
        Select Case v
            Case 1, 4
                For ItemIndex = 0 To LIST_N - 1
                    m_ListBox.AddItem m_Items(ItemIndex)
                Next ItemIndex
            Case 2
                m_ListBox.Visible = False
                For ItemIndex = 0 To LIST_N - 1
                    m_ListBox.AddItem m_Items(ItemIndex)
                Next ItemIndex
                m_ListBox.Visible = True
            Case 3, 5
                m_ListBox.List = m_Items
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The item count
        G5_ListBox = m_ListBox.ListCount

End Function

Private Function G6_ComboBox(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                               FILL A COMBOBOX
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: fills the empty ComboBox with the LIST_N items
'
' WHY THIS EXISTS
'   The same claim as G5_ListBox, on the other list control
'
' INPUTS
'   v
'     The form (Prepare shows the form for 1-3, hides it for 4-5):
'       - 1: AddItem per item
'       - 2: the ComboBox hidden, AddItem per item, then shown again
'       - 3: .List = array
'       - 4: AddItem per item, form not shown
'       - 5: .List = array, form not shown
'
' RETURNS
'   The item count
'
' BEHAVIOR
'   Adds the items of m_Items in order
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_ComboBox, m_Items
'
' NOTES
'   Same code as G5_ListBox on another control type
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G6_ComboBox"

    Dim ItemIndex   As Long     'Current item

'------------------------------------------------------------------------------
' FILL
'------------------------------------------------------------------------------
    'One form per variant
        Select Case v
            Case 1, 4
                For ItemIndex = 0 To LIST_N - 1
                    m_ComboBox.AddItem m_Items(ItemIndex)
                Next ItemIndex
            Case 2
                m_ComboBox.Visible = False
                For ItemIndex = 0 To LIST_N - 1
                    m_ComboBox.AddItem m_Items(ItemIndex)
                Next ItemIndex
                m_ComboBox.Visible = True
            Case 3, 5
                m_ComboBox.List = m_Items
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The item count
        G6_ComboBox = m_ComboBox.ListCount

End Function

'
'------------------------------------------------------------------------------
'
'                              G7-G9: ARITHMETIC
'
'------------------------------------------------------------------------------
'

Private Function G7_Power(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                              SQUARES AND CUBES
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: adds up x ^ 2 or x ^ 3, by the operator or by products
'
' WHY THIS EXISTS
'   The book says x * x * x is about 20x faster than x ^ 3; run B found ^
'   faster than repeated multiplication only with a general exponent
'
' INPUTS
'   v
'     The form:
'       - 1: x ^ 2
'       - 2: x * x
'       - 3: x ^ 3
'       - 4: x * x * x
'
' RETURNS
'   The sum over ARITH_N passes, x = pass And 1023
'
' BEHAVIOR
'   One Double x per pass, then the power
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Whole x keeps every power exact, so the pairs 1-2 and 3-4 must give
'   the same sum; fact 3 shows a fractional x
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G7_Power"

    Dim PassIndex   As Long     'Current pass
    Dim BaseValue   As Double   'Base of the pass, x of the labels
    Dim PowerSum    As Double   'Running sum

'------------------------------------------------------------------------------
' ADD UP
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To ARITH_N
                    BaseValue = PassIndex And 1023
                    PowerSum = PowerSum + BaseValue ^ 2
                Next PassIndex
            Case 2
                For PassIndex = 1 To ARITH_N
                    BaseValue = PassIndex And 1023
                    PowerSum = PowerSum + BaseValue * BaseValue
                Next PassIndex
            Case 3
                For PassIndex = 1 To ARITH_N
                    BaseValue = PassIndex And 1023
                    PowerSum = PowerSum + BaseValue ^ 3
                Next PassIndex
            Case 4
                For PassIndex = 1 To ARITH_N
                    BaseValue = PassIndex And 1023
                    PowerSum = PowerSum + BaseValue * BaseValue * BaseValue
                Next PassIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the powers
        G7_Power = PowerSum

End Function

Private Function G8_IntDiv(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                            WHOLE-NUMBER DIVISION
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: adds up a divided by 7 as a whole number, three ways
'
' WHY THIS EXISTS
'   The book says \ is about 4x faster than / on whole numbers
'
' INPUTS
'   v
'     The form:
'       - 1: a \ b
'       - 2: Int(a / b)
'       - 3: CLng(a / b), which rounds instead of truncating
'
' RETURNS
'   The sum over ARITH_N passes, a = pass, b = 7, both Long
'
' BEHAVIOR
'   One division per pass
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Variant 3 gives another sum by design and is checked against itself
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G8_IntDiv"

    Dim PassIndex   As Long     'Current pass, the dividend
    Dim Divisor     As Long     'The divisor, 7
    Dim QuotientSum As Double   'Running sum

'------------------------------------------------------------------------------
' ADD UP
'------------------------------------------------------------------------------
    'One loop per form
        Divisor = 7
        Select Case v
            Case 1
                For PassIndex = 1 To ARITH_N
                    QuotientSum = QuotientSum + PassIndex \ Divisor
                Next PassIndex
            Case 2
                For PassIndex = 1 To ARITH_N
                    QuotientSum = QuotientSum + Int(PassIndex / Divisor)
                Next PassIndex
            Case 3
                For PassIndex = 1 To ARITH_N
                    QuotientSum = QuotientSum + CLng(PassIndex / Divisor)
                Next PassIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the quotients
        G8_IntDiv = QuotientSum

End Function

Private Function G9_Types(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                       ADD, MULTIPLY AND DIVIDE BY TYPE
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: a running sum of a, a * b or a / c in Double, Currency or
'   Single
'
' WHY THIS EXISTS
'   The book says Currency * and / are about 5x slower than Double, and
'   Single is not faster than Double
'
' INPUTS
'   v
'     1-3: s = s + a; 4-6: s = s + a * b; 7-9: s = s + a / c; in each
'     triple Double, Currency, Single
'
' RETURNS
'   The sum, as a Double
'
' BEHAVIOR
'   a = 0.25, b = 1.5, c = 4 and s in the type of the variant; ARITH_N
'   passes
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Every step is a multiple of 1/16 and every sum stays below 2^24
'   sixteenths, so all three types give the exact same sum
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G9_Types"

    Dim PassIndex   As Long         'Current pass
    Dim DoubleA     As Double       'a in Double
    Dim DoubleB     As Double       'b in Double
    Dim DoubleC     As Double       'c in Double
    Dim DoubleSum   As Double       's in Double
    Dim MoneyA      As Currency     'a in Currency
    Dim MoneyB      As Currency     'b in Currency
    Dim MoneyC      As Currency     'c in Currency
    Dim MoneySum    As Currency     's in Currency
    Dim SingleA     As Single       'a in Single
    Dim SingleB     As Single       'b in Single
    Dim SingleC     As Single       'c in Single
    Dim SingleSum   As Single       's in Single

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'The same operands in each type
        DoubleA = 0.25
        DoubleB = 1.5
        DoubleC = 4
        MoneyA = 0.25
        MoneyB = 1.5
        MoneyC = 4
        SingleA = 0.25
        SingleB = 1.5
        SingleC = 4

'------------------------------------------------------------------------------
' ADD UP
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For PassIndex = 1 To ARITH_N
                    DoubleSum = DoubleSum + DoubleA
                Next PassIndex
            Case 2
                For PassIndex = 1 To ARITH_N
                    MoneySum = MoneySum + MoneyA
                Next PassIndex
            Case 3
                For PassIndex = 1 To ARITH_N
                    SingleSum = SingleSum + SingleA
                Next PassIndex
            Case 4
                For PassIndex = 1 To ARITH_N
                    DoubleSum = DoubleSum + DoubleA * DoubleB
                Next PassIndex
            Case 5
                For PassIndex = 1 To ARITH_N
                    MoneySum = MoneySum + MoneyA * MoneyB
                Next PassIndex
            Case 6
                For PassIndex = 1 To ARITH_N
                    SingleSum = SingleSum + SingleA * SingleB
                Next PassIndex
            Case 7
                For PassIndex = 1 To ARITH_N
                    DoubleSum = DoubleSum + DoubleA / DoubleC
                Next PassIndex
            Case 8
                For PassIndex = 1 To ARITH_N
                    MoneySum = MoneySum + MoneyA / MoneyC
                Next PassIndex
            Case 9
                For PassIndex = 1 To ARITH_N
                    SingleSum = SingleSum + SingleA / SingleC
                Next PassIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Only one of the three sums is not 0
        G9_Types = DoubleSum + MoneySum + SingleSum

End Function

'
'------------------------------------------------------------------------------
'
'                   G10-G13: REFERENCE CHAINS AND CONDITIONS
'
'------------------------------------------------------------------------------
'

Private Function G10_Refs(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                     READ CELLS THROUGH A REFERENCE CHAIN
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: adds up REF_N cells of column A of the scratch sheet
'
' WHY THIS EXISTS
'   The tip collections say each dot of a long reference chain is a
'   separate lookup, so a variable or a With is faster
'
' INPUTS
'   v
'     The form:
'       - 1: ThisWorkbook.Worksheets(REF_SHEET).Cells(r, 1).Value2
'       - 2: Set ws once, ws.Cells(r, 1).Value2
'       - 3: With the sheet, .Cells(r, 1).Value2
'       - 4: one block read, then the array
'
' RETURNS
'   The sum of the values read
'
' BEHAVIOR
'   Reads rows 1 to REF_N
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   REF_SHEET, ThisWorkbook
'
' NOTES
'   REF_SHEET is a Const, as a literal sheet name would be
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G10_Refs"

    Dim Sheet       As Worksheet    'Variant 2, the hoisted sheet
    Dim Block       As Variant      'Variant 4, the values
    Dim RowIndex    As Long         'Current row
    Dim CellSum     As Double       'Running sum

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For RowIndex = 1 To REF_N
                    CellSum = CellSum + ThisWorkbook.Worksheets(REF_SHEET).Cells(RowIndex, 1).Value2
                Next RowIndex
            Case 2
                Set Sheet = ThisWorkbook.Worksheets(REF_SHEET)
                For RowIndex = 1 To REF_N
                    CellSum = CellSum + Sheet.Cells(RowIndex, 1).Value2
                Next RowIndex
            Case 3
                With ThisWorkbook.Worksheets(REF_SHEET)
                    For RowIndex = 1 To REF_N
                        CellSum = CellSum + .Cells(RowIndex, 1).Value2
                    Next RowIndex
                End With
            Case 4
                Block = ThisWorkbook.Worksheets(REF_SHEET).Range("A1").Resize(REF_N, 1).Value2
                For RowIndex = 1 To REF_N
                    CellSum = CellSum + Block(RowIndex, 1)
                Next RowIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the cells
        G10_Refs = CellSum

End Function

Private Function G_Cond(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                            AND AGAINST NESTED IF
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: counts the passes where a flag and a condition are both True,
'   with one If ... And ... or with two nested Ifs
'
' WHY THIS EXISTS
'   The tip collections say splitting If a And b into nested Ifs avoids
'   evaluating b: VBA's And evaluates both sides
'
' INPUTS
'   g
'     The condition: 11 a comparison, 12 a cell read, 13 a function call
'
'   v
'     The form:
'       - 1: a True, If a And Cond
'       - 2: a True, If a Then If Cond
'       - 3: a False, If a And Cond
'       - 4: a False, If a Then If Cond
'
' RETURNS
'   The count
'
' BEHAVIOR
'   COND_N passes (COND_CELL_N for group 12); Cond is (i And 3) <> 0,
'   m_Ws.Cells(1 + (i And 1023), 1).Value2 > 512, or IsKept(i)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Ws, IsKept
'
' NOTES
'   The loops are written out per group and form, so that no branch is
'   added inside a timed loop
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G_Cond"

    Dim PassIndex   As Long         'Current pass
    Dim Flag        As Boolean      'a
    Dim Hits        As Long         'Passes where both are True

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'a is True for variants 1-2
        Flag = (v <= 2)
    'One loop per condition and form
        Select Case g
            Case 11
                If v = 1 Or v = 3 Then
                    For PassIndex = 1 To COND_N
                        If Flag And (PassIndex And 3) <> 0 Then Hits = Hits + 1
                    Next PassIndex
                Else
                    For PassIndex = 1 To COND_N
                        If Flag Then
                            If (PassIndex And 3) <> 0 Then Hits = Hits + 1
                        End If
                    Next PassIndex
                End If
            Case 12
                If v = 1 Or v = 3 Then
                    For PassIndex = 1 To COND_CELL_N
                        If Flag And m_Ws.Cells(1 + (PassIndex And 1023), 1).Value2 > 512 Then Hits = Hits + 1
                    Next PassIndex
                Else
                    For PassIndex = 1 To COND_CELL_N
                        If Flag Then
                            If m_Ws.Cells(1 + (PassIndex And 1023), 1).Value2 > 512 Then Hits = Hits + 1
                        End If
                    Next PassIndex
                End If
            Case 13
                If v = 1 Or v = 3 Then
                    For PassIndex = 1 To COND_N
                        If Flag And IsKept(PassIndex) Then Hits = Hits + 1
                    Next PassIndex
                Else
                    For PassIndex = 1 To COND_N
                        If Flag Then
                            If IsKept(PassIndex) Then Hits = Hits + 1
                        End If
                    Next PassIndex
                End If
            Case Else
                'No other group
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The count
        G_Cond = Hits

End Function

Private Function IsKept(ByVal PassIndex As Long) As Boolean

'
'------------------------------------------------------------------------------
'                          THE CONDITION OF GROUP 13
'------------------------------------------------------------------------------
' PURPOSE
'   Returns (PassIndex And 3) <> 0, through a function call
'
' INPUTS
'   PassIndex
'     The pass
'
' RETURNS
'   True for 3 passes of every 4
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The same test as group 11
        IsKept = (PassIndex And 3) <> 0

End Function

'
'------------------------------------------------------------------------------
'
'                       G14-G17: COMPARES AND ARGUMENTS
'
'------------------------------------------------------------------------------
'

Private Function G14_Compare(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                             COUNT EQUAL STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: counts the strings of m_Strs equal to m_Target, five ways
'
' WHY THIS EXISTS
'   The tip collections say a binary comparison is much faster than
'   StrComp or StrConv with a text compare
'
' INPUTS
'   v
'     The form:
'       - 1: s = t here (Option Compare Binary), case-sensitive
'       - 2: StrComp(s, t, vbTextCompare) = 0
'       - 3: LCase$(s) = LCase$(t)
'       - 4: InStr(1, s, t, vbTextCompare) = 1; every s has the length of
'         t, so this is equality
'       - 5: s = t in M_BookBench11Text (Option Compare Text)
'
' RETURNS
'   The count
'
' BEHAVIOR
'   One compare per string
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Strs, m_Target, BENCH11T_CountEqual
'
' NOTES
'   Variant 1 counts only one case form and is checked against itself;
'   variants 3-5 must give the count of variant 2
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G14_Compare"

    Dim ItemIndex   As Long     'Current string
    Dim Hits        As Long     'Strings found equal

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For ItemIndex = 1 To STR_N
                    If m_Strs(ItemIndex) = m_Target Then Hits = Hits + 1
                Next ItemIndex
            Case 2
                For ItemIndex = 1 To STR_N
                    If StrComp(m_Strs(ItemIndex), m_Target, vbTextCompare) = 0 Then Hits = Hits + 1
                Next ItemIndex
            Case 3
                For ItemIndex = 1 To STR_N
                    If LCase$(m_Strs(ItemIndex)) = LCase$(m_Target) Then Hits = Hits + 1
                Next ItemIndex
            Case 4
                For ItemIndex = 1 To STR_N
                    If InStr(1, m_Strs(ItemIndex), m_Target, vbTextCompare) = 1 Then Hits = Hits + 1
                Next ItemIndex
            Case 5
                Hits = BENCH11T_CountEqual(m_Strs, m_Target)
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The count
        G14_Compare = Hits

End Function

Private Function G_Paren(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                    PASS AN ARGUMENT IN EXTRA PARENTHESES
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: calls TakeArg with an array, a string or a Range, with and
'   without extra parentheses around the argument
'
' WHY THIS EXISTS
'   The tip collections say extra parentheses pass the argument by value,
'   which copies it
'
' INPUTS
'   g
'     The argument: 15 the array m_Arr, 16 the string m_Text, 17 the
'     Range m_Rng
'
'   v
'     The form:
'       - 1: TakeArg x
'       - 2: TakeArg (x)
'       - 3: Call TakeArg((x))
'       - 4: Call TakeArg(x)
'
' RETURNS
'   m_Acc, what TakeArg added up
'
' BEHAVIOR
'   PAREN_CALLS calls (TEXT_CALLS for the string)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   TakeArg, m_Arr, m_Text, m_Rng, m_Acc
'
' NOTES
'   For a Range, (x) evaluates the default member: fact 7 shows what the
'   callee receives
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G_Paren"

    Dim CallIndex   As Long     'Current call

'------------------------------------------------------------------------------
' CALL
'------------------------------------------------------------------------------
    'One loop per argument and form
        m_Acc = 0
        Select Case g
            Case 15
                Select Case v
                    Case 1
                        For CallIndex = 1 To PAREN_CALLS
                            TakeArg m_Arr
                        Next CallIndex
                    Case 2
                        For CallIndex = 1 To PAREN_CALLS
                            TakeArg (m_Arr)
                        Next CallIndex
                    Case 3
                        For CallIndex = 1 To PAREN_CALLS
                            Call TakeArg((m_Arr))
                        Next CallIndex
                    Case 4
                        For CallIndex = 1 To PAREN_CALLS
                            Call TakeArg(m_Arr)
                        Next CallIndex
                    Case Else
                        'No other variant
                End Select
            Case 16
                Select Case v
                    Case 1
                        For CallIndex = 1 To TEXT_CALLS
                            TakeArg m_Text
                        Next CallIndex
                    Case 2
                        For CallIndex = 1 To TEXT_CALLS
                            TakeArg (m_Text)
                        Next CallIndex
                    Case 3
                        For CallIndex = 1 To TEXT_CALLS
                            Call TakeArg((m_Text))
                        Next CallIndex
                    Case 4
                        For CallIndex = 1 To TEXT_CALLS
                            Call TakeArg(m_Text)
                        Next CallIndex
                    Case Else
                        'No other variant
                End Select
            Case 17
                Select Case v
                    Case 1
                        For CallIndex = 1 To PAREN_CALLS
                            TakeArg m_Rng
                        Next CallIndex
                    Case 2
                        For CallIndex = 1 To PAREN_CALLS
                            TakeArg (m_Rng)
                        Next CallIndex
                    Case 3
                        For CallIndex = 1 To PAREN_CALLS
                            Call TakeArg((m_Rng))
                        Next CallIndex
                    Case 4
                        For CallIndex = 1 To PAREN_CALLS
                            Call TakeArg(m_Rng)
                        Next CallIndex
                    Case Else
                        'No other variant
                End Select
            Case Else
                'No other group
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'What the callee added up
        G_Paren = m_Acc

End Function

Private Sub TakeArg(ByRef Arg As Variant)

'
'------------------------------------------------------------------------------
'                          THE CALLEE OF GROUPS 15-17
'------------------------------------------------------------------------------
' PURPOSE
'   Adds one value of its argument to m_Acc
'
' WHY THIS EXISTS
'   A callee that reads its argument, so that the call cannot be skipped
'   and every form gives the same sum
'
' INPUTS
'   Arg
'     A Range, a 2-D array or a string, ByRef
'
' RETURNS
'   Nothing; adds to m_Acc
'
' BEHAVIOR
'   Range: its first cell; array: its first element; string: its length
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Acc
'
' NOTES
'   The first cell of the Range and the first element of its values hold
'   the same number
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' ADD
'------------------------------------------------------------------------------
    'One value of the argument
        If IsObject(Arg) Then
            m_Acc = m_Acc + Arg.Cells(1, 1).Value2
        ElseIf IsArray(Arg) Then
            m_Acc = m_Acc + Arg(1, 1)
        Else
            m_Acc = m_Acc + Len(Arg)
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                   G18-G23: SHRINKING STRINGS AND ARRAYS
'
'------------------------------------------------------------------------------
'

Private Function G_Split(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                          SPLIT A STRING INTO TOKENS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: reads every comma-ended token of m_Text and adds up its value
'
' WHY THIS EXISTS
'   The tip collections say reassigning a string to a shorter piece of
'   itself per token is slow: every step copies the rest of the string
'
' INPUTS
'   v
'     The form:
'       - 1: X = Mid$(X, p + 1) after each token (head-chopping)
'       - 2: InStr from a moving start, Mid$ per token
'       - 3: Split, then a loop over the array
'
' RETURNS
'   The sum of the tokens, 1 + 2 + ... + the token count
'
' BEHAVIOR
'   Every token is 9 digits followed by a comma, the last one included
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Text
'
' NOTES
'   The issue asked for 1 MB and 100,000 tokens; head-chopping at that
'   size would take about 100 s per run, so groups 18-19 use 100 KB and
'   300 KB, whose ratio shows the quadratic growth
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G_Split"

    Dim Work        As String       'Variant 1, the string being chopped
    Dim Parts()     As String       'Variant 3, the tokens
    Dim StartPos    As Long         'Variant 2, start of the next token
    Dim CommaPos    As Long         'Position of the next comma
    Dim PartIndex   As Long         'Variant 3, current token
    Dim TokenSum    As Double       'Running sum

'------------------------------------------------------------------------------
' SPLIT
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                Work = m_Text
                Do While Len(Work) > 0
                    CommaPos = InStr(Work, ",")
                    TokenSum = TokenSum + CLng(Left$(Work, CommaPos - 1))
                    Work = Mid$(Work, CommaPos + 1)
                Loop
            Case 2
                StartPos = 1
                CommaPos = InStr(StartPos, m_Text, ",")
                Do While CommaPos > 0
                    TokenSum = TokenSum + CLng(Mid$(m_Text, StartPos, CommaPos - StartPos))
                    StartPos = CommaPos + 1
                    CommaPos = InStr(StartPos, m_Text, ",")
                Loop
            Case 3
                Parts = Split(m_Text, ",")
                For PartIndex = 0 To UBound(Parts) - 1
                    TokenSum = TokenSum + CLng(Parts(PartIndex))
                Next PartIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the tokens
        G_Split = TokenSum

End Function

Private Function G20_MidPut(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                  REPLACE A PIECE IN PLACE OR BY REBUILDING
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: replaces MID_OPS pieces of 10 characters of m_Text
'
' WHY THIS EXISTS
'   The Mid$ statement overwrites in place; rebuilding with Left$ & ... &
'   Mid$ copies the whole string each time
'
' INPUTS
'   v
'     Odd: Mid$(X, p, 10) = PIECE; even: X = Left$(X, p - 1) & PIECE &
'     Mid$(X, p + 10); 1-2 on 1,000 characters, 3-4 on 100,000, 5-6 on
'     1,000,000
'
' RETURNS
'   The length of the string
'
' BEHAVIOR
'   Replacement k starts at p = 1 + (k * 7919) Mod (length - 10)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Text, MidSize, PIECE
'
' NOTES
'   Prepare builds a new string of "a" of the size of the variant before
'   every run; Verify checksums the bytes. Fact 5 shows that the statement
'   cuts a longer replacement without an error
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G20_MidPut"

    Dim TextSize    As Long     'Length of the string
    Dim OpIndex     As Long     'Current replacement
    Dim StartPos    As Long     'Start of the piece replaced

'------------------------------------------------------------------------------
' REPLACE
'------------------------------------------------------------------------------
    'Overwrite or rebuild
        TextSize = MidSize(v)
        If v Mod 2 = 1 Then
            For OpIndex = 1 To MID_OPS
                StartPos = 1 + (OpIndex * 7919&) Mod (TextSize - 10)
                Mid$(m_Text, StartPos, 10) = PIECE
            Next OpIndex
        Else
            For OpIndex = 1 To MID_OPS
                StartPos = 1 + (OpIndex * 7919&) Mod (TextSize - 10)
                m_Text = Left$(m_Text, StartPos - 1) & PIECE & Mid$(m_Text, StartPos + 10)
            Next OpIndex
        End If

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The length, unchanged
        G20_MidPut = Len(m_Text)

End Function

Private Function G_Remove(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        REMOVE ELEMENTS FROM AN ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: removes every element of m_Work that is a multiple of 100
'
' WHY THIS EXISTS
'   The tip collections say removing an array element by moving the tail
'   is slow
'
' INPUTS
'   v
'     The form:
'       - 1: shift the tail down, ReDim Preserve per removal
'       - 2: move the last element in, ReDim Preserve per removal
'       - 3: move the last element in, count only, one ReDim at the end
'       - 4: copy the kept elements to a second array in one pass
'
' RETURNS
'   The number of elements kept
'
' BEHAVIOR
'   Leaves m_Work sized to the elements kept; forms 2-3 change their order
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Work
'
' NOTES
'   Verify adds up the elements kept, whatever their order. The values
'   scatter 0-100,002, so about 1% are removed
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G_Remove"

    Dim ItemCount   As Long     'Elements still in the array
    Dim ItemIndex   As Long     'Current element
    Dim ShiftIndex  As Long     'Variant 1, element moved down
    Dim KeptCount   As Long     'Variant 4, elements copied
    Dim Kept()      As Long     'Variant 4, the copy

'------------------------------------------------------------------------------
' REMOVE
'------------------------------------------------------------------------------
    'One loop per form
        ItemCount = UBound(m_Work)
        Select Case v
            Case 1
                ItemIndex = 1
                Do While ItemIndex <= ItemCount
                    If m_Work(ItemIndex) Mod 100 = 0 Then
                        For ShiftIndex = ItemIndex To ItemCount - 1
                            m_Work(ShiftIndex) = m_Work(ShiftIndex + 1)
                        Next ShiftIndex
                        ItemCount = ItemCount - 1
                        ReDim Preserve m_Work(1 To ItemCount)
                    Else
                        ItemIndex = ItemIndex + 1
                    End If
                Loop
            Case 2
                ItemIndex = 1
                Do While ItemIndex <= ItemCount
                    If m_Work(ItemIndex) Mod 100 = 0 Then
                        m_Work(ItemIndex) = m_Work(ItemCount)
                        ItemCount = ItemCount - 1
                        ReDim Preserve m_Work(1 To ItemCount)
                    Else
                        ItemIndex = ItemIndex + 1
                    End If
                Loop
            Case 3
                ItemIndex = 1
                Do While ItemIndex <= ItemCount
                    If m_Work(ItemIndex) Mod 100 = 0 Then
                        m_Work(ItemIndex) = m_Work(ItemCount)
                        ItemCount = ItemCount - 1
                    Else
                        ItemIndex = ItemIndex + 1
                    End If
                Loop
                ReDim Preserve m_Work(1 To ItemCount)
            Case 4
                ReDim Kept(1 To ItemCount)
                For ItemIndex = 1 To ItemCount
                    If m_Work(ItemIndex) Mod 100 <> 0 Then
                        KeptCount = KeptCount + 1
                        Kept(KeptCount) = m_Work(ItemIndex)
                    End If
                Next ItemIndex
                ReDim Preserve Kept(1 To KeptCount)
                m_Work = Kept
                ItemCount = KeptCount
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The elements kept
        G_Remove = ItemCount

End Function

'
'------------------------------------------------------------------------------
'
'                  G24-G27: FILES, COLLECTION, LOOP COUNTER
'
'------------------------------------------------------------------------------
'

Private Function G24_FileBytes(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                             READ A FILE OF BYTES
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: reads the FILE_BYTES file of OpenGroup and adds up its bytes
'
' WHY THIS EXISTS
'   The tip collections say reading a file one byte at a time is slow,
'   against one Get
'
' INPUTS
'   v
'     The form:
'       - 1: Get one Byte at a time
'       - 2: Get CHUNK_BYTES at a time
'       - 3: one Get of the whole file
'
' RETURNS
'   The sum of the bytes
'
' BEHAVIOR
'   Opens the file For Binary Access Read, reads, adds up, closes
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_TempFile
'
' NOTES
'   The adding up is the same loop in every form; CHUNK_BYTES divides
'   FILE_BYTES, so no Get reads past the end
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G24_FileBytes"

    Dim FileNumber  As Integer      'Open file
    Dim OneByte     As Byte         'Variant 1, the byte read
    Dim Bytes()     As Byte         'Variants 2-3, the bytes read
    Dim ByteIndex   As Long         'Current byte
    Dim ChunkIndex  As Long         'Variant 2, current chunk
    Dim ByteSum     As Double       'Running sum

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Open, read in the form of the variant, close
        FileNumber = FreeFile
        Open m_TempFile For Binary Access Read As #FileNumber
        Select Case v
            Case 1
                For ByteIndex = 1 To FILE_BYTES
                    Get #FileNumber, , OneByte
                    ByteSum = ByteSum + OneByte
                Next ByteIndex
            Case 2
                ReDim Bytes(1 To CHUNK_BYTES)
                For ChunkIndex = 1 To FILE_BYTES \ CHUNK_BYTES
                    Get #FileNumber, , Bytes
                    For ByteIndex = 1 To CHUNK_BYTES
                        ByteSum = ByteSum + Bytes(ByteIndex)
                    Next ByteIndex
                Next ChunkIndex
            Case 3
                ReDim Bytes(1 To FILE_BYTES)
                Get #FileNumber, 1, Bytes
                For ByteIndex = 1 To FILE_BYTES
                    ByteSum = ByteSum + Bytes(ByteIndex)
                Next ByteIndex
            Case Else
                'No other variant
        End Select
        Close #FileNumber

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum of the bytes
        G24_FileBytes = ByteSum

End Function

Private Function G25_FileLongs(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                       WRITE AND READ BACK A LONG ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: writes m_Src to a new file and reads it back into m_Back
'
' WHY THIS EXISTS
'   A whole array goes to and from a file in one Put and one Get; the tip
'   collections compare that with a loop per element
'
' INPUTS
'   v
'     The form:
'       - 1: one Put and one Get of the whole array
'       - 2: one Put and one Get per element
'
' RETURNS
'   The number of values read back
'
' BEHAVIOR
'   Opens the file For Binary, writes from position 1, reads from position
'   1, closes
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_TempFile, m_Src, m_Back
'
' NOTES
'   Prepare deletes the file before every run; Verify compares every value
'   read back with the value written
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G25_FileLongs"

    Dim FileNumber  As Integer      'Open file
    Dim ItemIndex   As Long         'Current element

'------------------------------------------------------------------------------
' WRITE AND READ
'------------------------------------------------------------------------------
    'Open, write, read back, close
        ReDim m_Back(1 To LONG_N)
        FileNumber = FreeFile
        Open m_TempFile For Binary As #FileNumber
        Select Case v
            Case 1
                Put #FileNumber, 1, m_Src
                Get #FileNumber, 1, m_Back
            Case 2
                Seek #FileNumber, 1
                For ItemIndex = 1 To LONG_N
                    Put #FileNumber, , m_Src(ItemIndex)
                Next ItemIndex
                Seek #FileNumber, 1
                For ItemIndex = 1 To LONG_N
                    Get #FileNumber, , m_Back(ItemIndex)
                Next ItemIndex
            Case Else
                'No other variant
        End Select
        Close #FileNumber

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The values read back
        G25_FileLongs = LONG_N

End Function

Private Function G26_Collection(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                    REMOVE HALF THE ITEMS OF A COLLECTION
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: removes the odd values from 1 to COLL_N
'
' WHY THIS EXISTS
'   The tip collections say removing Collection items one by one is
'   slower than copying the kept ones
'
' INPUTS
'   v
'     The form:
'       - 1: Collection, For i = Count To 1 Step -1, Remove i
'       - 2: Collection, copy the kept items to a new Collection
'       - 3: Long array, copy the kept items to a second array
'
' RETURNS
'   The number of items kept
'
' BEHAVIOR
'   Leaves the kept items in m_Coll (1-2) or m_Work (3)
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   m_Coll, m_Work
'
' NOTES
'   Prepare builds the Collection or the array before every run
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.G26_Collection"

    Dim ItemIndex   As Long             'Current item
    Dim Item        As Variant          'Variant 2, current item
    Dim KeptItems   As Collection       'Variant 2, the copy
    Dim Kept()      As Long             'Variant 3, the copy
    Dim KeptCount   As Long             'Items kept

'------------------------------------------------------------------------------
' REMOVE
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For ItemIndex = m_Coll.Count To 1 Step -1
                    If m_Coll(ItemIndex) Mod 2 = 1 Then m_Coll.Remove ItemIndex
                Next ItemIndex
                KeptCount = m_Coll.Count
            Case 2
                Set KeptItems = New Collection
                For Each Item In m_Coll
                    If Item Mod 2 = 0 Then KeptItems.Add Item
                Next Item
                Set m_Coll = KeptItems
                KeptCount = m_Coll.Count
            Case 3
                ReDim Kept(1 To COLL_N)
                For ItemIndex = 1 To COLL_N
                    If m_Work(ItemIndex) Mod 2 = 0 Then
                        KeptCount = KeptCount + 1
                        Kept(KeptCount) = m_Work(ItemIndex)
                    End If
                Next ItemIndex
                ReDim Preserve Kept(1 To KeptCount)
                m_Work = Kept
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The items kept
        G26_Collection = KeptCount

End Function

Private Function G27_Counter(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        LONG AND VARIANT LOOP COUNTERS
'------------------------------------------------------------------------------
' PURPOSE
'   Timed: COUNTER_N passes of a For loop with a Long, a Variant or an
'   implicit Variant counter
'
' WHY THIS EXISTS
'   Run K found a Variant counter not slower in an unbalanced test; this
'   group uses the same body and accumulator in every form
'
' INPUTS
'   v
'     1-3: s = s + (i And 7), which reads the counter; 4-6: s = s + 1,
'     which does not; in each triple a Long, an As Variant and an
'     implicit Variant counter
'
' RETURNS
'   s, a Long
'
' BEHAVIOR
'   For i = 1 To COUNTER_N with the counter of the variant
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   ImplicitIndex is declared without a type on purpose: it is the
'   implicit Variant the tip collections mean
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.G27_Counter"

    Dim LongIndex       As Long         'Long counter
    Dim VariantIndex    As Variant      'Variant counter
    Dim ImplicitIndex                   'Implicit Variant counter, on purpose
    Dim Total           As Long         'Running sum

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'One loop per form
        Select Case v
            Case 1
                For LongIndex = 1 To COUNTER_N
                    Total = Total + (LongIndex And 7)
                Next LongIndex
            Case 2
                For VariantIndex = 1 To COUNTER_N
                    Total = Total + (VariantIndex And 7)
                Next VariantIndex
            Case 3
                For ImplicitIndex = 1 To COUNTER_N
                    Total = Total + (ImplicitIndex And 7)
                Next ImplicitIndex
            Case 4
                For LongIndex = 1 To COUNTER_N
                    Total = Total + 1
                Next LongIndex
            Case 5
                For VariantIndex = 1 To COUNTER_N
                    Total = Total + 1
                Next VariantIndex
            Case 6
                For ImplicitIndex = 1 To COUNTER_N
                    Total = Total + 1
                Next ImplicitIndex
            Case Else
                'No other variant
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The sum
        G27_Counter = Total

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_BookBench11.Median"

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.MinOf"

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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11.MaxOf"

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
'   2026-12-08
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
'   2026-12-08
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
'   2026-12-08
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
'   2026-12-08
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
'   that Excel stores it as text, adds a sheet named BENCH11_hhnnss, writes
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
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_BookBench11.WriteSheet"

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
        ResultSheet.Name = "BENCH11_" & Format$(Now, "hhnnss")
        ResultSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
        ResultSheet.Cells.Font.Name = "Consolas"
        ResultSheet.Columns(1).ColumnWidth = 140

End Sub

Attribute VB_Name = "M_BookBench8"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench8
'------------------------------------------------------------------------------
' PURPOSE
'   Times working with the sheet: the checker rules PERF001, PERF002,
'   PERF005, PERF006 and PERF012 (run I in docs/RECOMMENDATIONS.md)
'
' WHY THIS EXISTS
'   The sheet recommendations and the hints of those checker rules rest on
'   these timings
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import into an empty macro-enabled workbook, save it, then run
'   BENCH8_RunAll (Alt+F8). It checks that no other Excel or GitHub runner
'   job is busy, prints a FACTS section, times every group (1 warm-up + 5
'   measured runs, order alternated) and writes everything to the Immediate
'   window and a new sheet. BENCH8_RunAllForce skips the busy check. Expect
'   3-5 minutes.
'   Groups:
'     - (1-3) cells read and written one at a time against one block, at
'       1,000, 10,000 and 100,000 rows
'     - (4) .Value against .Value2
'     - (5) formatting a block, per row, per cell
'     - (6) formatting every other row, per row against one Union
'     - (7) Select and ActiveCell against direct writes
'     - (8) copying values through the clipboard against assignment
'     - (9) deleting rows in a loop against Union, AutoFilter and an array
'       rebuild
'     - (10-11) whole-column references against the used block
'   Before every timed run an untimed step resets the data; after it, an
'   untimed step checks the result. Every run, warm-up included, is
'   compared with the warm-up result of the first variant: a variant that
'   differs in any run is reported as DIFFERENT, with the first differing
'   value. In a group whose variants legitimately differ, a variant whose
'   result changes between its own runs is reported as UNSTABLE.
'
' ERROR POLICY
'   BENCH8_Run traps any error, prints its number and description, then
'   cleans up and restores the application state. The WMI probes return -1
'   when WMI fails. Deleting the scratch sheets is best-effort.
'
' DEPENDENCIES
'   Excel object model; kernel32 (QueryPerformanceCounter,
'   QueryPerformanceFrequency); WMI (winmgmts), late bound; the Windows
'   clipboard (group 8)
'
' NOTES
'   It works only on four scratch sheets named BENCH8_MAIN, BENCH8_COPY,
'   BENCH8_DEL and BENCH8_COL, deleted at the end. Group 8 uses the Windows
'   clipboard: what you copied before the run is lost; do not copy anything
'   while it runs. Excel switches between the scratch sheets during the
'   run.
'   The published output is docs/benchmarks/2026-11-29-sheet-results.txt; a
'   change to the code a group times makes those figures stale.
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
    'Data sizes
    Private Const ROWS_S        As Long = 1000      'Rows of group 1
    Private Const ROWS_M        As Long = 10000     'Rows of group 2
    Private Const ROWS_L        As Long = 100000    'Rows of group 3
    Private Const VAL_ROWS      As Long = 50000     'Rows read in group 4
    Private Const FMT_ROWS      As Long = 2000      'Rows formatted in groups 5 and 6
    Private Const FMT_COLS      As Long = 6         'Columns formatted in groups 5 and 6
    Private Const FILL_COLOR    As Long = 13434879  'Light yellow
    Private Const SEL_CELLS     As Long = 2000      'Cells written in group 7
    Private Const COPY_ROWS     As Long = 10000     'Rows copied in group 8
    Private Const COPY_COLS     As Long = 5         'Columns copied in group 8
    Private Const DEL_ROWS      As Long = 5000      'Data rows of group 9, plus a header row
    Private Const COL_ROWS      As Long = 10000     'Keys in column A of groups 10 and 11
    Private Const LOOKUPS       As Long = 200       'Lookups in group 11

    'Run layout
    Private Const RUNS          As Long = 5     'Timed runs per variant
    Private Const GROUPS        As Long = 11    'Benchmark groups
    Private Const MAX_VARIANTS  As Long = 4     'Most variants in one group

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

    'Scratch sheets and data
    Private m_WsMain    As Worksheet    'Groups 1-7
    Private m_WsCopy    As Worksheet    'Group 8 and FACTS
    Private m_WsDel     As Worksheet    'Group 9 and FACTS
    Private m_WsCol     As Worksheet    'Groups 10-11
    Private m_DelData() As Variant      'DEL_ROWS x 4
    Private m_Keys()    As Double       'LOOKUPS keys, half missing
    Private m_Arr       As Variant      'Last block read (group 4)
    Private m_Lines     As Collection   'Report lines, written to a sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH8_RunAll()

'
'------------------------------------------------------------------------------
'                           RUN THE SHEET BENCHMARK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of the sheet benchmark when the machine is idle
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
'   Calls BENCH8_Run without forcing, so a busy pre-flight stops the run
'
' ERROR POLICY
'   None here; BENCH8_Run reports and handles errors
'
' DEPENDENCIES
'   BENCH8_Run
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
        BENCH8_Run False

End Sub

Public Sub BENCH8_RunAllForce()

'
'------------------------------------------------------------------------------
'                    RUN THE SHEET BENCHMARK EVEN WHEN BUSY
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every group of the sheet benchmark, skipping the busy check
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
'   Calls BENCH8_Run with Force = True; the report notes that results may
'   be noisy
'
' ERROR POLICY
'   None here; BENCH8_Run reports and handles errors
'
' DEPENDENCIES
'   BENCH8_Run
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
        BENCH8_Run True

End Sub

Private Sub BENCH8_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                RUN THE PRE-FLIGHT, THE FACTS AND EVERY GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the pre-flight, the FACTS section and every timed group, checking
'   every run, then prints the report and saves it to a sheet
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
'   - builds the sheets and data (Setup) and prints the FACTS section
'   - per group: a warm-up run of each variant (Prepare, RunCase, Verify);
'     its results are the reference for every later run. In a compared
'     group a variant whose warm-up differs from variant 1 is flagged.
'   - then RUNS timed runs of each variant, the variant order reversed on
'     every even run; only RunCase is timed (QueryPerformanceCounter).
'     Each run is checked: the first value that differs from the reference
'     is kept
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
'   Preflight, Setup, Facts, Prepare, RunCase, Verify, Median, MinOf, MaxOf,
'   Pad, PadL, Bitness, Say, CleanupAll, WriteSheet,
'   QueryPerformanceFrequency, QueryPerformanceCounter
'
' NOTES
'   The result column: in a compared group "same" or
'   "DIFFERENT <first differing value> vs <variant 1>"; otherwise
'   "checksum <value>", or "UNSTABLE <value> vs <warm-up>" when a run of
'   the variant differs from its own warm-up.
'   spread % = (slowest - fastest run) / median; above 20 the run is noisy.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench8.BENCH8_Run"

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
    Dim Checks()            As Double   'Warm-up result per variant
    Dim Medians()           As Double   'Median seconds per variant
    Dim RunOutcome          As Double   'Value RunCase returned in a timed run
    Dim Flagged()           As Boolean  'True once a variant differed
    Dim FlaggedValue()      As Double   'First differing result per variant
    Dim RunCheck            As Double   'Result of Verify after a timed run
    Dim ReferenceCheck      As Double   'Result the run must match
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
        Say "M_BookBench8  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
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
    'Build the sheets and data, print the facts and read the counter frequency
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
            ReDim Medians(1 To m_Count(GroupNo))
            ReDim Flagged(1 To m_Count(GroupNo))
            ReDim FlaggedValue(1 To m_Count(GroupNo))
            'Warm-up: its results are the reference for every later run
            For VariantNo = 1 To m_Count(GroupNo)
                Prepare GroupNo
                Checks(VariantNo) = Verify(GroupNo, RunCase(GroupNo, VariantNo))
            Next VariantNo
            If m_Compare(GroupNo) Then
                For VariantNo = 2 To m_Count(GroupNo)
                    If Checks(VariantNo) <> Checks(1) Then
                        Flagged(VariantNo) = True
                        FlaggedValue(VariantNo) = Checks(VariantNo)
                    End If
                Next VariantNo
            End If
            'Timed runs; the variant order is reversed on every even run
            For RunNo = 1 To RUNS
                For Slot = 1 To m_Count(GroupNo)
                    If RunNo Mod 2 = 1 Then VariantNo = Slot Else VariantNo = m_Count(GroupNo) + 1 - Slot
                    Prepare GroupNo
                    QueryPerformanceCounter StartTick
                    RunOutcome = RunCase(GroupNo, VariantNo)
                    QueryPerformanceCounter EndTick
                    RunTimes(VariantNo, RunNo) = (EndTick - StartTick) / TickFrequency
                    'Every timed run is checked; the first difference is kept
                    RunCheck = Verify(GroupNo, RunOutcome)
                    If m_Compare(GroupNo) Then ReferenceCheck = Checks(1) Else ReferenceCheck = Checks(VariantNo)
                    If RunCheck <> ReferenceCheck And Not Flagged(VariantNo) Then
                        Flagged(VariantNo) = True
                        FlaggedValue(VariantNo) = RunCheck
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
                    If Flagged(VariantNo) Then Verdict = "DIFFERENT " & FlaggedValue(VariantNo) & _
                        " vs " & Checks(1) Else Verdict = "same"
                ElseIf Flagged(VariantNo) Then
                    Verdict = "UNSTABLE " & FlaggedValue(VariantNo) & " vs " & Checks(VariantNo)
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
    'Remove the scratch sheets and restore the application state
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
'   Prints untimed facts about .Value and .Value2, writing a block back,
'   whole-column reads, top-down row deletes and SpecialCells
'
' WHY THIS EXISTS
'   Run I records behaviour as well as speed: these facts are the traps
'   listed in docs/RECOMMENDATIONS.md
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   On the COPY sheet:
'     - 1.23456 with a currency format, read with .Value and .Value2
'     - a date cell read with .Value and .Value2; whether a one-cell
'       .Value2 is an array
'     - a block holding a formula read and written back with .Value:
'       whether the formula is kept
'   On the COL sheet: the row count of Range("A:A").Value2
'   On the DEL sheet:
'     - rows N N Y N N Y deleted top-down where N: what is left
'     - SpecialCells(xlCellTypeVisible) after a filter that hides every
'       row: the error number
'
' ERROR POLICY
'   The SpecialCells error is trapped and printed; other errors go to the
'   handler of BENCH8_Run
'
' DEPENDENCIES
'   Say, the scratch sheets m_WsCopy, m_WsCol and m_WsDel
'
' NOTES
'   1004 is the error for no cells found; the correct result of the
'   top-down delete is YY
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench8.Facts"

    Dim FactSheet                   As Worksheet    'Sheet the current fact uses
    Dim BlockValues                 As Variant      'Values read from a block
    Dim CellValue                   As Variant      'Value read from one cell
    Dim RowNo                       As Long         'Row of the delete test
    Dim RemainingFlags              As String       'Flags left after the deletes
    Dim ErrorNumber                 As Long         'Err.Number after SpecialCells
    Dim FilterData(1 To 3, 1 To 2)  As Variant      'Header and two rows for the filter test
    Dim VisibleCells                As Range        'Result of SpecialCells

'------------------------------------------------------------------------------
' COMPARE .VALUE AND .VALUE2
'------------------------------------------------------------------------------
    'Open the FACTS section on the COPY sheet
        Say ""
        Say "FACTS"
        Set FactSheet = m_WsCopy
    'Read a currency-formatted cell both ways
        FactSheet.Range("M1").Value2 = 1.23456
        FactSheet.Range("M1").NumberFormat = "$#,##0.00"
        CellValue = FactSheet.Range("M1").Value
        Say "  Cell 1.23456 with a currency format: .Value -> " & TypeName(CellValue) & " " & _
            CStr(CellValue) & "; .Value2 -> " & TypeName(FactSheet.Range("M1").Value2) & " " & _
            CStr(FactSheet.Range("M1").Value2)
    'Read a date cell both ways, and check whether one cell gives an array
        FactSheet.Range("M2").Value2 = CDbl(DateSerial(2026, 11, 29))
        FactSheet.Range("M2").NumberFormat = "yyyy-mm-dd"
        Say "  Date cell: .Value -> " & TypeName(FactSheet.Range("M2").Value) & _
            "; .Value2 -> " & TypeName(FactSheet.Range("M2").Value2) & " " & _
            CStr(FactSheet.Range("M2").Value2)
        Say "  One-cell range: .Value2 -> " & TypeName(FactSheet.Range("M2").Value2) & ", IsArray = " & _
            IsArray(FactSheet.Range("M2").Value2)

'------------------------------------------------------------------------------
' WRITE A BLOCK BACK WITH .VALUE
'------------------------------------------------------------------------------
    'Read a block holding a formula and write it back
        FactSheet.Range("M3").Formula = "=1+1"
        FactSheet.Range("M4").Value2 = 5
        BlockValues = FactSheet.Range("M3:M4").Value
        FactSheet.Range("M3:M4").Value = BlockValues
        Say "  Block with a formula read and written back with .Value: formula kept = " & _
            FactSheet.Range("M3").HasFormula
        FactSheet.Range("M1:M4").Clear

'------------------------------------------------------------------------------
' READ A WHOLE COLUMN
'------------------------------------------------------------------------------
    'Count the rows a whole-column read returns
        BlockValues = m_WsCol.Range("A:A").Value2
        Say "  Range(""A:A"").Value2 -> " & Format$(UBound(BlockValues, 1), "#,##0") & _
            " rows, data in " & Format$(COL_ROWS, "#,##0")
        BlockValues = Empty

'------------------------------------------------------------------------------
' DELETE ROWS TOP-DOWN
'------------------------------------------------------------------------------
    'Write the flags N N Y N N Y to the DEL sheet
        Set FactSheet = m_WsDel
        FactSheet.Cells.Clear
        For RowNo = 1 To 6
            FactSheet.Cells(RowNo, 1).Value2 = Mid$("NNYNNY", RowNo, 1)
        Next RowNo
    'Delete the N rows top-down
        For RowNo = 1 To 6
            If FactSheet.Cells(RowNo, 1).Value2 = "N" Then FactSheet.Rows(RowNo).Delete
        Next RowNo
    'Print what is left
        RemainingFlags = vbNullString
        For RowNo = 1 To 6
            RemainingFlags = RemainingFlags & FactSheet.Cells(RowNo, 1).Value2
        Next RowNo
        Say "  Rows N N Y N N Y, Rows(r).Delete top-down where N -> left " & RemainingFlags & _
            " (correct: YY)"

'------------------------------------------------------------------------------
' CALL SPECIALCELLS WITH NO VISIBLE ROW
'------------------------------------------------------------------------------
    'Filter on a value no row holds
        FactSheet.Cells.Clear
        FilterData(1, 1) = "id"
        FilterData(1, 2) = "flag"
        FilterData(2, 1) = 1
        FilterData(2, 2) = "Y"
        FilterData(3, 1) = 2
        FilterData(3, 2) = "Y"
        FactSheet.Range("A1:B3").Value2 = FilterData
        FactSheet.Range("A1:B3").AutoFilter Field:=2, Criteria1:="N"
    'Trap the error of SpecialCells
        On Error Resume Next
        Set VisibleCells = FactSheet.Range("A2:B3").SpecialCells(xlCellTypeVisible)
        ErrorNumber = Err.Number
        On Error GoTo 0
    'Remove the filter and print the error number
        FactSheet.AutoFilterMode = False
        FactSheet.Cells.Clear
        Say "  SpecialCells(xlCellTypeVisible) with no visible row -> Err.Number = " & ErrorNumber & _
            " (1004 = no cells were found)"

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
    Const PROC_NAME As String = "M_BookBench8.Preflight"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH8_RunAllForce."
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
    Const PROC_NAME As String = "M_BookBench8.CpuLoad"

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
'                BUILD THE SCRATCH SHEETS AND DEFINE THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Creates the four scratch sheets, fills them with the data the groups
'   use and defines the eleven groups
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
'   - deletes scratch sheets left by an earlier run and adds new ones
'   - MAIN column A: numbers for groups 1-3
'   - MAIN F:I: date, currency (two decimals), number, text for group 4
'   - COPY A:E: source block for group 8
'   - m_DelData: rows for group 9, every even id flagged N (to delete);
'     Prepare writes them to the DEL sheet
'   - COL column A: keys for groups 10-11; m_Keys: the lookups, half of
'     them missing
'   - defines the groups and their variant labels
'
' ERROR POLICY
'   No handling here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   DeleteSheet, AddSheet, DefineGroup, RwLabels
'
' NOTES
'   Each block is built in an array and written with one .Value2
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench8.Setup"

    Dim RowNo           As Long     'Current row
    Dim ColNo           As Long     'Current column
    Dim SeedValues()    As Variant  'Block written to a sheet

'------------------------------------------------------------------------------
' CREATE THE SCRATCH SHEETS
'------------------------------------------------------------------------------
    'Replace the sheets of an earlier run
        DeleteSheet "BENCH8_MAIN"
        DeleteSheet "BENCH8_COPY"
        DeleteSheet "BENCH8_DEL"
        DeleteSheet "BENCH8_COL"
        Set m_WsMain = AddSheet("BENCH8_MAIN")
        Set m_WsCopy = AddSheet("BENCH8_COPY")
        Set m_WsDel = AddSheet("BENCH8_DEL")
        Set m_WsCol = AddSheet("BENCH8_COL")

'------------------------------------------------------------------------------
' FILL THE SHEETS
'------------------------------------------------------------------------------
    'MAIN column A: numbers for groups 1-3
        ReDim SeedValues(1 To ROWS_L, 1 To 1)
        For RowNo = 1 To ROWS_L
            SeedValues(RowNo, 1) = (RowNo Mod 1000) + 0.5
        Next RowNo
        m_WsMain.Range("A1").Resize(ROWS_L, 1).Value2 = SeedValues
    'MAIN F:I: date, currency (two decimals), number, text for group 4
        ReDim SeedValues(1 To VAL_ROWS, 1 To 4)
        For RowNo = 1 To VAL_ROWS
            SeedValues(RowNo, 1) = CDbl(DateSerial(2026, 1, 1)) + (RowNo Mod 365)
            SeedValues(RowNo, 2) = (RowNo Mod 10000) / 100
            SeedValues(RowNo, 3) = RowNo / 7
            SeedValues(RowNo, 4) = "T" & RowNo
        Next RowNo
        With m_WsMain.Range("F1").Resize(VAL_ROWS, 4)
            .Value2 = SeedValues
            .Columns(1).NumberFormat = "yyyy-mm-dd"
            .Columns(2).NumberFormat = "$#,##0.00"
            .Columns(3).NumberFormat = "0.0000"
        End With
    'COPY A:E: source block for group 8
        ReDim SeedValues(1 To COPY_ROWS, 1 To COPY_COLS)
        For RowNo = 1 To COPY_ROWS
            For ColNo = 1 To COPY_COLS
                SeedValues(RowNo, ColNo) = RowNo * ColNo + 0.25
            Next ColNo
        Next RowNo
        m_WsCopy.Range("A1").Resize(COPY_ROWS, COPY_COLS).Value2 = SeedValues
    'DEL: rows for group 9, every even id flagged N (to delete)
        ReDim m_DelData(1 To DEL_ROWS, 1 To 4)
        For RowNo = 1 To DEL_ROWS
            m_DelData(RowNo, 1) = RowNo
            If RowNo Mod 2 = 0 Then m_DelData(RowNo, 2) = "N" Else m_DelData(RowNo, 2) = "Y"
            m_DelData(RowNo, 3) = RowNo * 1.5
            m_DelData(RowNo, 4) = "X" & RowNo
        Next RowNo
    'COL column A: keys for groups 10-11; half of the lookups are missing
        ReDim SeedValues(1 To COL_ROWS, 1 To 1)
        For RowNo = 1 To COL_ROWS
            SeedValues(RowNo, 1) = RowNo * 3
        Next RowNo
        m_WsCol.Range("A1").Resize(COL_ROWS, 1).Value2 = SeedValues
        ReDim m_Keys(1 To LOOKUPS)
        For RowNo = 1 To LOOKUPS
            If RowNo Mod 2 = 1 Then
                m_Keys(RowNo) = (COL_ROWS - (RowNo * 37) Mod 2000) * 3
            Else
                m_Keys(RowNo) = (COL_ROWS - (RowNo * 37) Mod 2000) * 3 + 1
            End If
        Next RowNo

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1-4: reads and writes
        DefineGroup 1, "read and write 1,000 cells", ROWS_S, ROWS_S, True, RwLabels()
        DefineGroup 2, "read and write 10,000 cells", ROWS_M, ROWS_M, True, RwLabels()
        DefineGroup 3, "read and write 100,000 cells", ROWS_L, ROWS_L, True, RwLabels()
        DefineGroup 4, "read 50,000 x 4 cells (date, currency, number, text)", VAL_ROWS, _
            CDbl(VAL_ROWS) * 4, True, Array("one .Value2 read", "one .Value read")
    'Groups 5-6: formatting
        DefineGroup 5, "format 2,000 x 6 cells (fill, bold, number format)", FMT_ROWS, _
            CDbl(FMT_ROWS) * FMT_COLS, True, _
            Array("one block", "one row at a time", "one cell at a time")
        DefineGroup 6, "format every other row of 2,000 (1,000 rows)", FMT_ROWS \ 2, FMT_ROWS \ 2, True, _
            Array("one row at a time", "one Union, formatted once", _
                  "one row at a time, ScreenUpdating on")
    'Group 7: Select and ActiveCell
        DefineGroup 7, "write 2,000 cells", SEL_CELLS, SEL_CELLS, True, _
            Array("Cells(r, c).Value2 = r", "Cells(r, c).Select, ActiveCell.Value2 = r", _
                  "Select + ActiveCell, ScreenUpdating on")
    'Group 8: the clipboard
        DefineGroup 8, "copy 10,000 x 5 values to another range", COPY_ROWS, _
            CDbl(COPY_ROWS) * COPY_COLS, True, _
            Array("dst.Value2 = src.Value2", "src.Copy Destination:=dst", _
                  "src.Copy, dst.PasteSpecial xlPasteValues", "Select, Selection.Copy, Select, Paste")
    'Group 9: deleting rows
        DefineGroup 9, "delete 2,500 of 5,000 rows", DEL_ROWS \ 2, DEL_ROWS \ 2, True, _
            Array("Rows(r).Delete in a loop, bottom up", "one Union of the rows, one Delete", _
                  "AutoFilter, delete the visible rows", "array: keep rows, clear, one write")
    'Groups 10-11: whole columns
        DefineGroup 10, "read and sum 10,000 values in column A", COL_ROWS, COL_ROWS, True, _
            Array("used block A1:A10000 (End(xlUp))", "whole column Range(""A:A"")")
        DefineGroup 11, "200 lookups in 10,000 keys, half of them missing", LOOKUPS, LOOKUPS, False, _
            Array("Application.Match, used block", "Application.Match, Range(""A:A"")", _
                  "Application.CountIf, used block", "Application.CountIf, Range(""A:A"")")

End Sub

Private Function RwLabels() As Variant

'
'------------------------------------------------------------------------------
'                     LABELS OF THE READ AND WRITE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the variant labels shared by groups 1-3
'
' RETURNS
'   An array of three labels
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Same three variants at every size
        RwLabels = Array("one .Value2 read, array loop, one write", _
                         "Cells read and Cells write per row", _
                         "Cells read per row, one write")

End Function

Private Function AddSheet(ByVal SheetName As String) As Worksheet

'
'------------------------------------------------------------------------------
'                          ADD A NAMED SCRATCH SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a sheet after the last one and names it
'
' INPUTS
'   SheetName
'     Name for the new sheet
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
    Dim NewSheet    As Worksheet    'Sheet added

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the sheet at the end and name it
        Set NewSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        NewSheet.Name = SheetName
        Set AddSheet = NewSheet

End Function

Private Sub DeleteSheet(ByVal SheetName As String)

'
'------------------------------------------------------------------------------
'                     DELETE A SCRATCH SHEET IF IT EXISTS
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the named sheet without the confirmation prompt
'
' INPUTS
'   SheetName
'     Name of the sheet to delete
'
' ERROR POLICY
'   A missing sheet is ignored
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim OldSheet    As Worksheet    'Sheet to delete, Nothing when missing

'------------------------------------------------------------------------------
' DELETE
'------------------------------------------------------------------------------
    'Look the sheet up; a missing one leaves OldSheet as Nothing
        On Error Resume Next
        Set OldSheet = ThisWorkbook.Worksheets(SheetName)
        On Error GoTo 0
        If OldSheet Is Nothing Then Exit Sub
    'Delete it without the prompt
        Application.DisplayAlerts = False
        OldSheet.Delete
        Application.DisplayAlerts = True

End Sub

Private Sub CleanupAll()

'
'------------------------------------------------------------------------------
'                    REMOVE THE SCRATCH SHEETS AND THE DATA
'------------------------------------------------------------------------------
' PURPOSE
'   Leaves copy mode, deletes the four scratch sheets and frees the data
'   held in the module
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
    'Leave copy mode and remove the filter
        On Error Resume Next
        Application.CutCopyMode = False
        If Not m_WsMain Is Nothing Then m_WsMain.AutoFilterMode = False
    'Delete the scratch sheets
        DeleteSheet "BENCH8_MAIN"
        DeleteSheet "BENCH8_COPY"
        DeleteSheet "BENCH8_DEL"
        DeleteSheet "BENCH8_COL"
    'Release the sheets and the data
        Set m_WsMain = Nothing
        Set m_WsCopy = Nothing
        Set m_WsDel = Nothing
        Set m_WsCol = Nothing
        m_Arr = Empty
        Erase m_DelData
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

Private Sub Prepare(ByVal g As Long)

'
'------------------------------------------------------------------------------
'                       RESET WHAT THE NEXT RUN CHANGES
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: resets what the next timed run of group g changes
'
' WHY THIS EXISTS
'   Every run of every variant must start from the same sheet state
'
' INPUTS
'   g
'     Group about to run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - groups 1-3: clears the output column C
'   - group 4: empties the block read
'   - group 5: clears the formats of the target block
'   - group 6: activates MAIN, clears the formats, scrolls to O1
'   - group 7: activates MAIN, clears column M, scrolls to A1
'   - group 8: leaves copy mode, activates COPY, clears the target block,
'     scrolls to A1
'   - group 9: removes the filter, rewrites the header and the rows of
'     m_DelData on the DEL sheet
'   - groups 10-11: nothing to reset
'
' ERROR POLICY
'   No handling here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   The scratch sheets, m_DelData, Application.Goto
'
' NOTES
'   Called before the timer starts, so it is not part of any timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RESET
'------------------------------------------------------------------------------
    'Undo what the group's previous run did
        Select Case g
            Case 1 To 3
                m_WsMain.Range("C1").Resize(ROWS_L, 1).ClearContents
            Case 4
                m_Arr = Empty
            Case 5
                m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS).ClearFormats
            Case 6
                m_WsMain.Activate
                m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS).ClearFormats
                Application.Goto m_WsMain.Range("O1"), True
            Case 7
                m_WsMain.Activate
                m_WsMain.Range("M1").Resize(SEL_CELLS, 1).ClearContents
                Application.Goto m_WsMain.Range("A1"), True
            Case 8
                Application.CutCopyMode = False
                m_WsCopy.Activate
                m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS).Clear
                Application.Goto m_WsCopy.Range("A1"), True
            Case 9
                m_WsDel.AutoFilterMode = False
                m_WsDel.Cells.Clear
                m_WsDel.Range("A1:D1").Value2 = Array("id", "flag", "amount", "name")
                m_WsDel.Range("A2").Resize(DEL_ROWS, 4).Value2 = m_DelData
            Case Else
                'Groups 10-11 change nothing on the sheets
        End Select

End Sub

Private Function Verify(ByVal g As Long, ByVal RunResult As Double) As Double

'
'------------------------------------------------------------------------------
'                        CHECKSUM WHAT THE RUN PRODUCED
'------------------------------------------------------------------------------
' PURPOSE
'   Untimed: returns a checksum of what the timed run of group g produced
'
' WHY THIS EXISTS
'   Most groups write to the sheet and return nothing useful; the check
'   reads the result from the sheet after the timer has stopped
'
' INPUTS
'   g
'     Group that just ran
'
'   RunResult
'     Value RunCase returned
'
' RETURNS
'   - groups 1-3, 7, 8: the sum of the output block
'   - group 4: the sum of the three numeric columns of m_Arr plus the
'     lengths of the text column
'   - group 5: fill color, bold and number format of the block, folded
'     into one number (mixed values count as fixed negatives)
'   - group 6: the sum of the row numbers whose first cell is filled
'   - group 9: rows left in column A * 10,000,000 + their sum
'   - groups 10-11: RunResult unchanged
'
' BEHAVIOR
'   Reads the sheet or m_Arr; changes nothing
'
' ERROR POLICY
'   No handling here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   The scratch sheets, m_Arr, WorksheetFunction.Sum and CountA
'
' NOTES
'   Called after the timer stops, so it is not part of any timing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim RowNo       As Long     'Current row
    Dim ColNo       As Long     'Current column
    Dim RowSum      As Long     'Sum of the filled row numbers (group 6)
    Dim Checksum    As Double   'Checksum being built
    Dim FormatBlock As Range    'Formatted block of groups 5-6
    Dim FormatValue As Variant  'One format property of the block

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Checksum the output of the group
        Select Case g
            Case 1
                Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_S, 1))
            Case 2
                Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_M, 1))
            Case 3
                Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("C1").Resize(ROWS_L, 1))
            Case 4
                For RowNo = 1 To VAL_ROWS
                    For ColNo = 1 To 3
                        Checksum = Checksum + CDbl(m_Arr(RowNo, ColNo))
                    Next ColNo
                    Checksum = Checksum + Len(m_Arr(RowNo, 4))
                Next RowNo
                Verify = Checksum
            Case 5
                Set FormatBlock = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
                FormatValue = FormatBlock.Interior.Color
                If IsNull(FormatValue) Then Checksum = -1 Else Checksum = FormatValue
                FormatValue = FormatBlock.Font.Bold
                If IsNull(FormatValue) Then
                    Checksum = Checksum - 1000
                ElseIf FormatValue Then
                    Checksum = Checksum + 1000
                End If
                FormatValue = FormatBlock.NumberFormat
                If IsNull(FormatValue) Then Checksum = Checksum - 7 Else Checksum = Checksum + Len(FormatValue)
                Verify = Checksum
            Case 6
                Set FormatBlock = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
                For RowNo = 1 To FMT_ROWS
                    If FormatBlock.Cells(RowNo, 1).Interior.Color = FILL_COLOR Then RowSum = RowSum + RowNo
                Next RowNo
                Verify = RowSum
            Case 7
                Verify = Application.WorksheetFunction.Sum(m_WsMain.Range("M1").Resize(SEL_CELLS, 1))
            Case 8
                Verify = Application.WorksheetFunction.Sum( _
                    m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS))
            Case 9
                Verify = Application.WorksheetFunction.CountA(m_WsDel.Columns(1)) * 10000000# + _
                         Application.WorksheetFunction.Sum(m_WsDel.Columns(1))
            Case Else
                Verify = RunResult
        End Select

End Function

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         RUN ONE VARIANT OF ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Runs variant v of group g and returns what the group procedure returns
'
' WHY THIS EXISTS
'   One dispatch point for the warm-up and the timed runs
'
' INPUTS
'   g
'     Group number
'
'   v
'     Variant number within the group
'
' RETURNS
'   The value of the group procedure (0 for groups that only change the
'   sheet); 0 for an unknown group
'
' BEHAVIOR
'   Groups 1-3 share G_ReadWrite at three sizes; the others have one
'   procedure each
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   G_ReadWrite, G4_ValueKinds, G5_Format, G6_FormatSome, G7_Select,
'   G8_Copy, G9_Delete, G10_WholeColumn, G11_Lookup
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
                RunCase = G_ReadWrite(v, ROWS_S)
            Case 2
                RunCase = G_ReadWrite(v, ROWS_M)
            Case 3
                RunCase = G_ReadWrite(v, ROWS_L)
            Case 4
                RunCase = G4_ValueKinds(v)
            Case 5
                RunCase = G5_Format(v)
            Case 6
                RunCase = G6_FormatSome(v)
            Case 7
                RunCase = G7_Select(v)
            Case 8
                RunCase = G8_Copy(v)
            Case 9
                RunCase = G9_Delete(v)
            Case 10
                RunCase = G10_WholeColumn(v)
            Case 11
                RunCase = G11_Lookup(v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'            G1-G3: PERF002, CELLS ONE AT A TIME AGAINST ONE BLOCK
'
'------------------------------------------------------------------------------
'

Private Function G_ReadWrite(ByVal v As Long, ByVal n As Long) As Double

'
'------------------------------------------------------------------------------
'                       GROUPS 1-3: READ AND WRITE CELLS
'------------------------------------------------------------------------------
' PURPOSE
'   Reads n numbers from column A of MAIN and writes each doubled to
'   column C, in one of three ways
'
' WHY THIS EXISTS
'   Groups 1-3 of run I (PERF002): cells one at a time against one block,
'   at three sizes
'
' INPUTS
'   v
'     1: one .Value2 read, array loop, one write
'     2: Cells read and Cells write per row
'     3: Cells read per row, one write
'
'   n
'     Rows to read and write
'
' RETURNS
'   The sum of the doubled values
'
' BEHAVIOR
'   Reads, doubles, writes and sums each value
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   m_WsMain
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
    Dim DataSheet       As Worksheet    'MAIN sheet
    Dim SourceValues    As Variant      'Column A read in one block
    Dim OutValues()     As Variant      'Column C built in an array
    Dim RowNo           As Long         'Current row
    Dim CellValue       As Double       'Value read
    Dim RunningSum      As Double       'Sum of the doubled values

'------------------------------------------------------------------------------
' READ AND WRITE
'------------------------------------------------------------------------------
    'Run the variant
        Set DataSheet = m_WsMain
        Select Case v
            Case 1
                SourceValues = DataSheet.Range("A1").Resize(n, 1).Value2
                ReDim OutValues(1 To n, 1 To 1)
                For RowNo = 1 To n
                    CellValue = SourceValues(RowNo, 1)
                    OutValues(RowNo, 1) = CellValue * 2
                    RunningSum = RunningSum + CellValue * 2
                Next RowNo
                DataSheet.Range("C1").Resize(n, 1).Value2 = OutValues
            Case 2
                For RowNo = 1 To n
                    CellValue = DataSheet.Cells(RowNo, 1).Value2
                    DataSheet.Cells(RowNo, 3).Value2 = CellValue * 2
                    RunningSum = RunningSum + CellValue * 2
                Next RowNo
            Case 3
                ReDim OutValues(1 To n, 1 To 1)
                For RowNo = 1 To n
                    CellValue = DataSheet.Cells(RowNo, 1).Value2
                    OutValues(RowNo, 1) = CellValue * 2
                    RunningSum = RunningSum + CellValue * 2
                Next RowNo
                DataSheet.Range("C1").Resize(n, 1).Value2 = OutValues
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum
        G_ReadWrite = RunningSum

End Function

'
'------------------------------------------------------------------------------
'
'                          G4: .VALUE AGAINST .VALUE2
'
'------------------------------------------------------------------------------
'

Private Function G4_ValueKinds(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                 GROUP 4: READ A BLOCK WITH .VALUE OR .VALUE2
'------------------------------------------------------------------------------
' PURPOSE
'   Reads the 50,000 x 4 block F:I of MAIN into m_Arr with .Value2 or
'   .Value
'
' INPUTS
'   v
'     1: .Value2; any other value: .Value
'
' RETURNS
'   Always 0; Verify sums the block untimed
'
' NOTES
'   Timed: the whole procedure runs inside the timed window
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' READ
'------------------------------------------------------------------------------
    'Read the block with the property of the variant
        If v = 1 Then
            m_Arr = m_WsMain.Range("F1").Resize(VAL_ROWS, 4).Value2
        Else
            m_Arr = m_WsMain.Range("F1").Resize(VAL_ROWS, 4).Value
        End If

End Function

'
'------------------------------------------------------------------------------
'
'                              G5-G6: FORMATTING
'
'------------------------------------------------------------------------------
'

Private Sub FormatRange(ByVal rng As Range)

'
'------------------------------------------------------------------------------
'                            APPLY THE TEST FORMAT
'------------------------------------------------------------------------------
' PURPOSE
'   Applies the fill, bold and number format of groups 5 and 6 to a range
'
' INPUTS
'   rng
'     Range to format
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Three format calls on the range
        rng.Interior.Color = FILL_COLOR
        rng.Font.Bold = True
        rng.NumberFormat = "#,##0.00"

End Sub

Private Function G5_Format(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                           GROUP 5: FORMAT A BLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the 2,000 x 6 block at O1 of MAIN in one of three ways
'
' WHY THIS EXISTS
'   Group 5 of run I (PERF002): one call on the block against per row and
'   per cell
'
' INPUTS
'   v
'     1: one block; 2: one row at a time; 3: one cell at a time
'
' RETURNS
'   Always 0; Verify reads the formats untimed
'
' BEHAVIOR
'   Calls FormatRange on the block, on each row or on each cell
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   FormatRange, m_WsMain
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
    Dim FormatBlock As Range    'Block to format
    Dim RowNo       As Long     'Current row
    Dim ColNo       As Long     'Current column

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Run the variant
        Set FormatBlock = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
        Select Case v
            Case 1
                FormatRange FormatBlock
            Case 2
                For RowNo = 1 To FMT_ROWS
                    FormatRange FormatBlock.Rows(RowNo)
                Next RowNo
            Case 3
                For RowNo = 1 To FMT_ROWS
                    For ColNo = 1 To FMT_COLS
                        FormatRange FormatBlock.Cells(RowNo, ColNo)
                    Next ColNo
                Next RowNo
        End Select

End Function

Private Function G6_FormatSome(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                       GROUP 6: FORMAT EVERY OTHER ROW
'------------------------------------------------------------------------------
' PURPOSE
'   Formats the odd rows of the 2,000 x 6 block at O1 of MAIN in one of
'   three ways
'
' WHY THIS EXISTS
'   Group 6 of run I: per row against one Union of the rows, and the cost
'   of ScreenUpdating on
'
' INPUTS
'   v
'     1: one row at a time
'     2: one Union, formatted once
'     3: one row at a time, ScreenUpdating on
'
' RETURNS
'   Always 0; Verify reads the fills untimed
'
' BEHAVIOR
'   Formats rows 1, 3, 5, ... of the block
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   FormatRange, m_WsMain
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Variant 3
'   turns ScreenUpdating on for the loop and off again.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim FormatBlock As Range    'Block whose rows are formatted
    Dim RowUnion    As Range    'Union of the odd rows
    Dim RowNo       As Long     'Current row

'------------------------------------------------------------------------------
' FORMAT
'------------------------------------------------------------------------------
    'Run the variant
        Set FormatBlock = m_WsMain.Range("O1").Resize(FMT_ROWS, FMT_COLS)
        Select Case v
            Case 1
                For RowNo = 1 To FMT_ROWS Step 2
                    FormatRange FormatBlock.Rows(RowNo)
                Next RowNo
            Case 2
                Set RowUnion = FormatBlock.Rows(1)
                For RowNo = 3 To FMT_ROWS Step 2
                    Set RowUnion = Union(RowUnion, FormatBlock.Rows(RowNo))
                Next RowNo
                FormatRange RowUnion
            Case 3
                Application.ScreenUpdating = True
                For RowNo = 1 To FMT_ROWS Step 2
                    FormatRange FormatBlock.Rows(RowNo)
                Next RowNo
                Application.ScreenUpdating = False
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                      G7: PERF001, SELECT AND ACTIVECELL
'
'------------------------------------------------------------------------------
'

Private Function G7_Select(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                 GROUP 7: WRITE CELLS WITH OR WITHOUT SELECT
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the numbers 1 to SEL_CELLS to column M of MAIN in one of three
'   ways
'
' WHY THIS EXISTS
'   Group 7 of run I (PERF001): Select and ActiveCell against direct
'   writes
'
' INPUTS
'   v
'     1: Cells(r, c).Value2 = r
'     2: Cells(r, c).Select, ActiveCell.Value2 = r
'     3: Select + ActiveCell, ScreenUpdating on
'
' RETURNS
'   Always 0; Verify sums the column untimed
'
' BEHAVIOR
'   Writes one cell per row
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   m_WsMain, which Prepare activates
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Variant 3
'   turns ScreenUpdating on for the loop and off again.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DataSheet   As Worksheet    'MAIN sheet
    Dim RowNo       As Long         'Current row

'------------------------------------------------------------------------------
' WRITE
'------------------------------------------------------------------------------
    'Run the variant
        Set DataSheet = m_WsMain
        Select Case v
            Case 1
                For RowNo = 1 To SEL_CELLS
                    DataSheet.Cells(RowNo, 13).Value2 = RowNo
                Next RowNo
            Case 2
                For RowNo = 1 To SEL_CELLS
                    DataSheet.Cells(RowNo, 13).Select
                    ActiveCell.Value2 = RowNo
                Next RowNo
            Case 3
                Application.ScreenUpdating = True
                For RowNo = 1 To SEL_CELLS
                    DataSheet.Cells(RowNo, 13).Select
                    ActiveCell.Value2 = RowNo
                Next RowNo
                Application.ScreenUpdating = False
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                          G8: PERF006, THE CLIPBOARD
'
'------------------------------------------------------------------------------
'

Private Function G8_Copy(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                             GROUP 8: COPY VALUES
'------------------------------------------------------------------------------
' PURPOSE
'   Copies the 10,000 x 5 block A1 of COPY to G1 in one of four ways
'
' WHY THIS EXISTS
'   Group 8 of run I (PERF006): the clipboard against assignment
'
' INPUTS
'   v
'     1: dst.Value2 = src.Value2
'     2: src.Copy Destination:=dst
'     3: src.Copy, dst.PasteSpecial xlPasteValues
'     4: Select, Selection.Copy, Select, Paste
'
' RETURNS
'   Always 0; Verify sums the copy untimed
'
' BEHAVIOR
'   Copies the block; variants 3 and 4 leave copy mode at the end
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   m_WsCopy, which Prepare activates; the Windows clipboard
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Variants 2-4
'   replace what the user copied.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SourceRange As Range    'Block copied
    Dim TargetRange As Range    'Block that receives the copy

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Run the variant
        Set SourceRange = m_WsCopy.Range("A1").Resize(COPY_ROWS, COPY_COLS)
        Set TargetRange = m_WsCopy.Range("G1").Resize(COPY_ROWS, COPY_COLS)
        Select Case v
            Case 1
                TargetRange.Value2 = SourceRange.Value2
            Case 2
                SourceRange.Copy Destination:=TargetRange
            Case 3
                SourceRange.Copy
                TargetRange.PasteSpecial Paste:=xlPasteValues
                Application.CutCopyMode = False
            Case 4
                SourceRange.Select
                Selection.Copy
                TargetRange.Cells(1, 1).Select
                ActiveSheet.Paste
                Application.CutCopyMode = False
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                          G9: PERF005, DELETING ROWS
'
'------------------------------------------------------------------------------
'

Private Function G9_Delete(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                       GROUP 9: DELETE THE FLAGGED ROWS
'------------------------------------------------------------------------------
' PURPOSE
'   Deletes the 2,500 rows flagged N from the 5,000 data rows of DEL in one
'   of four ways
'
' WHY THIS EXISTS
'   Group 9 of run I (PERF005): a delete in a loop against one Union,
'   AutoFilter and an array rebuild
'
' INPUTS
'   v
'     1: Rows(r).Delete in a loop, bottom up
'     2: one Union of the rows, one Delete
'     3: AutoFilter, delete the visible rows
'     4: array: keep rows, clear, one write
'
' RETURNS
'   Always 0; Verify counts and sums column A untimed
'
' BEHAVIOR
'   The data starts at row 2 under a header row; flags are in column B
'
' ERROR POLICY
'   None here; an error goes to the handler of BENCH8_Run
'
' DEPENDENCIES
'   m_WsDel, filled by Prepare
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. Variant 4
'   rewrites values only, which is the same here because the block holds
'   nothing else.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DataSheet       As Worksheet    'DEL sheet
    Dim FlagValues      As Variant      'Column B read in one block
    Dim SourceValues    As Variant      'Data rows read in one block
    Dim KeptValues()    As Variant      'Rows kept, rebuilt in an array
    Dim RowUnion        As Range        'Union of the rows to delete
    Dim RowNo           As Long         'Current data row
    Dim ColNo           As Long         'Current column
    Dim KeptCount       As Long         'Rows kept so far

'------------------------------------------------------------------------------
' DELETE
'------------------------------------------------------------------------------
    'Run the variant
        Set DataSheet = m_WsDel
        Select Case v
            Case 1
                FlagValues = DataSheet.Range("B2").Resize(DEL_ROWS, 1).Value2
                For RowNo = DEL_ROWS To 1 Step -1
                    If FlagValues(RowNo, 1) = "N" Then DataSheet.Rows(RowNo + 1).Delete
                Next RowNo
            Case 2
                FlagValues = DataSheet.Range("B2").Resize(DEL_ROWS, 1).Value2
                For RowNo = 1 To DEL_ROWS
                    If FlagValues(RowNo, 1) = "N" Then
                        If RowUnion Is Nothing Then
                            Set RowUnion = DataSheet.Rows(RowNo + 1)
                        Else
                            Set RowUnion = Union(RowUnion, DataSheet.Rows(RowNo + 1))
                        End If
                    End If
                Next RowNo
                If Not RowUnion Is Nothing Then RowUnion.Delete
            Case 3
                With DataSheet.Range("A1").Resize(DEL_ROWS + 1, 4)
                    .AutoFilter Field:=2, Criteria1:="N"
                    .Offset(1, 0).Resize(DEL_ROWS, 4).SpecialCells(xlCellTypeVisible).EntireRow.Delete
                End With
                DataSheet.AutoFilterMode = False
            Case 4
                SourceValues = DataSheet.Range("A2").Resize(DEL_ROWS, 4).Value2
                ReDim KeptValues(1 To DEL_ROWS, 1 To 4)
                For RowNo = 1 To DEL_ROWS
                    If SourceValues(RowNo, 2) <> "N" Then
                        KeptCount = KeptCount + 1
                        For ColNo = 1 To 4
                            KeptValues(KeptCount, ColNo) = SourceValues(RowNo, ColNo)
                        Next ColNo
                    End If
                Next RowNo
                DataSheet.Range("A2").Resize(DEL_ROWS, 4).ClearContents
                If KeptCount > 0 Then DataSheet.Range("A2").Resize(KeptCount, 4).Value2 = KeptValues
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                       G10-G11: PERF012, WHOLE COLUMNS
'
'------------------------------------------------------------------------------
'

Private Function G10_WholeColumn(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                       GROUP 10: READ AND SUM A COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Reads column A of COL, either the used block or the whole column, and
'   sums its values in a loop to UBound
'
' INPUTS
'   v
'     1: used block A1:A10000 (End(xlUp)); any other value: Range("A:A")
'
' RETURNS
'   The sum of the non-empty values
'
' NOTES
'   Timed: the read and the scan are timed together
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim DataSheet       As Worksheet    'COL sheet
    Dim ColumnValues    As Variant      'Values read
    Dim RowNo           As Long         'Current row
    Dim RunningSum      As Double       'Sum of the values

'------------------------------------------------------------------------------
' READ AND SUM
'------------------------------------------------------------------------------
    'Read the block of the variant
        Set DataSheet = m_WsCol
        If v = 1 Then
            ColumnValues = DataSheet.Range("A1", DataSheet.Cells(DataSheet.Rows.Count, 1).End(xlUp)).Value2
        Else
            ColumnValues = DataSheet.Range("A:A").Value2
        End If
    'Sum every row read, skipping empty cells
        For RowNo = 1 To UBound(ColumnValues, 1)
            If Not IsEmpty(ColumnValues(RowNo, 1)) Then RunningSum = RunningSum + ColumnValues(RowNo, 1)
        Next RowNo
        G10_WholeColumn = RunningSum

End Function

Private Function G11_Lookup(ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                      GROUP 11: LOOK UP KEYS IN A COLUMN
'------------------------------------------------------------------------------
' PURPOSE
'   Looks up the LOOKUPS keys in column A of COL with Match or CountIf,
'   against the used block or the whole column
'
' WHY THIS EXISTS
'   Group 11 of run I (PERF012): whether a whole-column reference slows a
'   worksheet function
'
' INPUTS
'   v
'     1: Application.Match, used block
'     2: Application.Match, Range("A:A")
'     3: Application.CountIf, used block
'     4: Application.CountIf, Range("A:A")
'
' RETURNS
'   Match: the sum of the positions found; CountIf: the sum of the counts
'
' BEHAVIOR
'   Half of the keys are missing; a missing Match returns an error value
'   that is skipped
'
' ERROR POLICY
'   Application.Match returns an error value instead of raising
'
' DEPENDENCIES
'   m_WsCol, m_Keys, Application.Match, Application.CountIf
'
' NOTES
'   Timed: the whole procedure runs inside the timed window. The variants
'   legitimately return different values (Match and CountIf), so the group
'   is not compared.
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LookupRange As Range    'Range searched
    Dim KeyNo       As Long     'Current key
    Dim MatchResult As Variant  'Position found, or an error value
    Dim RunningSum  As Double   'Sum of the results

'------------------------------------------------------------------------------
' LOOK UP
'------------------------------------------------------------------------------
    'Pick the range of the variant
        If v = 1 Or v = 3 Then
            Set LookupRange = m_WsCol.Range("A1").Resize(COL_ROWS, 1)
        Else
            Set LookupRange = m_WsCol.Range("A:A")
        End If
    'Look up every key
        For KeyNo = 1 To LOOKUPS
            If v <= 2 Then
                MatchResult = Application.Match(m_Keys(KeyNo), LookupRange, 0)
                If Not IsError(MatchResult) Then RunningSum = RunningSum + MatchResult
            Else
                RunningSum = RunningSum + Application.CountIf(LookupRange, m_Keys(KeyNo))
            End If
        Next KeyNo

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum
        G11_Lookup = RunningSum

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
    Const PROC_NAME As String = "M_BookBench8.Median"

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
'   - adds a sheet named BENCH8_hhnnss, writes the lines in one block, sets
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
    Const PROC_NAME As String = "M_BookBench8.WriteSheet"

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
        ReportSheet.Name = "BENCH8_" & Format$(Now, "hhnnss")
        ReportSheet.Range("A1").Resize(m_Lines.Count, 1).Value = ReportGrid
        ReportSheet.Cells.Font.Name = "Consolas"
        ReportSheet.Columns(1).ColumnWidth = 140

End Sub

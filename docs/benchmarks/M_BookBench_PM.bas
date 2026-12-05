Attribute VB_Name = "M_BookBench_PM"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench_PM
'------------------------------------------------------------------------------
' PURPOSE
'   Cross-checks M_BookBench with VBA Performance Manager: re-times four
'   workloads of the 2026-11-29 M_BookBench run (run A) with
'   cPerformanceManager.MeasureProcedure
'
' WHY THIS EXISTS
'   A second, independent timer shows whether the M_BookBench figures can be
'   trusted (run C of docs/RECOMMENDATIONS.md)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH_PM_CrossCheck:
'     - prints the Manager's timer diagnostics (QPC frequency, system tick
'       interval, read cost of each of its six timer backends)
'     - times an empty Sub through Application.Run as the dispatch baseline
'     - times the four PMX_ workloads (10 runs, 2 warm-up each) and prints
'       the Manager's own statistics for each
'     - writes every printed line to a new worksheet
'
' ERROR POLICY
'   BENCH_PM_CrossCheck prints any error, then still resets the Manager and
'   writes the sheet. WriteSheet is best-effort (On Error Resume Next)
'
' DEPENDENCIES
'   VBA Performance Manager (M_cPM_TIMEWASTERS.bas, cPerformanceManager.cls),
'   Excel (Application.Run, Application.WorksheetFunction, ThisWorkbook)
'
' NOTES
'   Import the Performance Manager first, in this order:
'     1. M_cPM_TIMEWASTERS.bas   2. cPerformanceManager.cls   3. this module
'   Then run BENCH_PM_CrossCheck (Alt+F8). The medians should match the
'   M_BookBench figures within the noise:
'     - G2 two If 13.7 ms, WorksheetFunction.Min 436 ms
'     - G4 ByRef array 0.026 ms, ByVal array 684 ms
'   (Application.Run adds the dispatch cost shown by the baseline line.)
'   The PMX_ targets are Public Subs because Application.Run requires them
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private m_Arr   As Variant      'Test array read by the G4 workloads
    Private m_Lines As Collection   'Output lines collected by Say


'
'------------------------------------------------------------------------------
'
'                                   TARGETS
'
'------------------------------------------------------------------------------
'

Public Sub PMX_Empty()

'
'------------------------------------------------------------------------------
'                         DO NOTHING (BASELINE TARGET)
'------------------------------------------------------------------------------
' PURPOSE
'   Does nothing
'
' WHY THIS EXISTS
'   Timing it through Application.Run measures the dispatch cost that every
'   other target also pays
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Returns at once
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Called by name from BENCH_PM_CrossCheck (MeasureBaseline)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

End Sub

Public Sub PMX_TwoIf()

'
'------------------------------------------------------------------------------
'                         TAKE THE MINIMUM WITH TWO IF
'------------------------------------------------------------------------------
' PURPOSE
'   Adds up the minimum of three numbers, found with two If statements, over
'   200,000 iterations
'
' WHY THIS EXISTS
'   The G2 "two If" workload of M_BookBench, re-timed by the Performance
'   Manager (M_BookBench median 13.708 ms)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each iteration, derives three numbers from the counter, keeps the
'   smallest and adds it to a local total that is then discarded
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Called by name from BENCH_PM_CrossCheck (MeasureProcedure)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iteration   As Long     'Loop counter
    Dim ValueA      As Double   'First number
    Dim ValueB      As Double   'Second number
    Dim ValueC      As Double   'Third number
    Dim Smallest    As Double   'Minimum of the three numbers
    Dim Accumulator As Double   'Running total of the minimums

'------------------------------------------------------------------------------
' RUN WORKLOAD
'------------------------------------------------------------------------------
    'Add up the minimum of three numbers per iteration
        For Iteration = 1 To 200000
            ValueA = Iteration Mod 97
            ValueB = Iteration Mod 89
            ValueC = Iteration Mod 83
            Smallest = ValueA
            If ValueB < Smallest Then Smallest = ValueB
            If ValueC < Smallest Then Smallest = ValueC
            Accumulator = Accumulator + Smallest
        Next Iteration

End Sub

Public Sub PMX_WorksheetMin()

'
'------------------------------------------------------------------------------
'                 TAKE THE MINIMUM WITH WORKSHEETFUNCTION.MIN
'------------------------------------------------------------------------------
' PURPOSE
'   Adds up the minimum of three numbers, found with WorksheetFunction.Min,
'   over 200,000 iterations
'
' WHY THIS EXISTS
'   The G2 WorksheetFunction.Min workload of M_BookBench, re-timed by the
'   Performance Manager (M_BookBench median 436.035 ms)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stores a reference to Application.WorksheetFunction, then for each
'   iteration derives three numbers from the counter and adds their minimum
'   to a local total that is then discarded
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Excel Application.WorksheetFunction
'
' NOTES
'   Called by name from BENCH_PM_CrossCheck (MeasureProcedure)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iteration       As Long                 'Loop counter
    Dim ValueA          As Double               'First number
    Dim ValueB          As Double               'Second number
    Dim ValueC          As Double               'Third number
    Dim Accumulator     As Double               'Running total of the minimums
    Dim SheetFunctions  As WorksheetFunction    'Cached WorksheetFunction object

'------------------------------------------------------------------------------
' RUN WORKLOAD
'------------------------------------------------------------------------------
    'Store the WorksheetFunction reference once
        Set SheetFunctions = Application.WorksheetFunction
    'Add up the minimum of three numbers per iteration
        For Iteration = 1 To 200000
            ValueA = Iteration Mod 97
            ValueB = Iteration Mod 89
            ValueC = Iteration Mod 83
            Accumulator = Accumulator + SheetFunctions.Min(ValueA, ValueB, ValueC)
        Next Iteration

End Sub

Public Sub PMX_ArrayByRef()

'
'------------------------------------------------------------------------------
'                         PASS THE ARRAY BY REFERENCE
'------------------------------------------------------------------------------
' PURPOSE
'   Passes the test array ByRef to ReadByRef 200 times
'
' WHY THIS EXISTS
'   The G4 "ByRef array" workload of M_BookBench, re-timed by the
'   Performance Manager (M_BookBench median 0.026 ms)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds two elements of m_Arr, read through ReadByRef, to a local total
'   that is then discarded
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ReadByRef, m_Arr (filled by BENCH_PM_CrossCheck)
'
' NOTES
'   Called by name from BENCH_PM_CrossCheck (MeasureProcedure)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iteration   As Long     'Loop counter
    Dim Accumulator As Double   'Running total of the values read

'------------------------------------------------------------------------------
' RUN WORKLOAD
'------------------------------------------------------------------------------
    'Pass the array by reference on every call
        For Iteration = 1 To 200
            Accumulator = Accumulator + ReadByRef(m_Arr)
        Next Iteration

End Sub

Public Sub PMX_ArrayByVal()

'
'------------------------------------------------------------------------------
'                           PASS THE ARRAY BY VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Passes the test array ByVal to ReadByVal 200 times
'
' WHY THIS EXISTS
'   The G4 "ByVal array" workload of M_BookBench, re-timed by the
'   Performance Manager (M_BookBench median 684.385 ms)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds two elements of m_Arr, read through ReadByVal, to a local total
'   that is then discarded; each call copies the whole array
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   ReadByVal, m_Arr (filled by BENCH_PM_CrossCheck)
'
' NOTES
'   Called by name from BENCH_PM_CrossCheck (MeasureProcedure)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iteration   As Long     'Loop counter
    Dim Accumulator As Double   'Running total of the values read

'------------------------------------------------------------------------------
' RUN WORKLOAD
'------------------------------------------------------------------------------
    'Pass the array by value on every call
        For Iteration = 1 To 200
            Accumulator = Accumulator + ReadByVal(m_Arr)
        Next Iteration

End Sub

Private Function ReadByRef(ByRef v As Variant) As Double

'
'------------------------------------------------------------------------------
'                        READ TWO ELEMENTS BY REFERENCE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of elements (1, 1) and (10000, 20) of an array received
'   ByRef
'
' INPUTS
'   v
'     A two-dimensional array of at least 10,000 x 20 elements
'
' RETURNS
'   The sum of the two elements
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the first and the last element
        ReadByRef = v(1, 1) + v(10000, 20)

End Function

Private Function ReadByVal(ByVal v As Variant) As Double

'
'------------------------------------------------------------------------------
'                          READ TWO ELEMENTS BY VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of elements (1, 1) and (10000, 20) of an array received
'   ByVal
'
' INPUTS
'   v
'     A two-dimensional array of at least 10,000 x 20 elements
'
' RETURNS
'   The sum of the two elements
'
' NOTES
'   ByVal makes VBA copy the whole array on every call: that copy is what
'   the G4 "ByVal array" workload measures
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Add the first and the last element
        ReadByVal = v(1, 1) + v(10000, 20)

End Function

'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub BENCH_PM_CrossCheck()

'
'------------------------------------------------------------------------------
'                   CROSS-CHECK M_BOOKBENCH WITH THE MANAGER
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the whole cross-check and writes its output to a new worksheet
'
' WHY THIS EXISTS
'   Entry point of run C (Alt+F8)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - prints the module name, date, Excel version and build
'     - fills the 10,000 x 20 test array m_Arr
'     - prints the Manager's QPC frequency, system tick interval and the
'       read cost of each of its six timer backends (1,000 samples x 10)
'     - times PMX_Empty as the Application.Run baseline (30 runs, 3 warm-up)
'     - times the four PMX_ workloads (10 runs, 2 warm-up) and prints the
'       Manager's statistics with the M_BookBench median for comparison
'     - resets the Manager's environment and writes the output sheet
'
' ERROR POLICY
'   An error is printed as "ERROR <number>: <description>", then the
'   procedure resumes at Finish so the Manager is reset and the sheet
'   written
'
' DEPENDENCIES
'   cPerformanceManager (QPC_FrequencyPerSecond, Get_SystemTickInterval,
'   MeasureOverhead_Samples, Stats_Text, MethodName, MeasureBaseline,
'   MeasureProcedure, ResetEnvironment), Say, WriteSheet
'
' NOTES
'   Import M_cPM_TIMEWASTERS.bas and cPerformanceManager.cls first
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench_PM.BENCH_PM_CrossCheck"

    Dim Manager         As cPerformanceManager  'Performance Manager instance
    Dim Samples()       As Double               'Timings returned by the Manager
    Dim RowIndex        As Long                 'Row of the test array
    Dim ColumnIndex     As Long                 'Column of the test array
    Dim Grid()          As Variant              'Test array before it is stored
    Dim BackendIndex    As Long                 'Timer backend number

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Print any error and still write the sheet
        On Error GoTo Fail
    'Start a new output
        Set m_Lines = New Collection

'------------------------------------------------------------------------------
' PRINT RUN HEADER
'------------------------------------------------------------------------------
    'Name the run and the Excel build
        Say "M_BookBench_PM  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build

'------------------------------------------------------------------------------
' BUILD TEST ARRAY
'------------------------------------------------------------------------------
    'Fill a 10,000 x 20 array
        ReDim Grid(1 To 10000, 1 To 20)
        For RowIndex = 1 To 10000
            For ColumnIndex = 1 To 20
                Grid(RowIndex, ColumnIndex) = RowIndex * 0.5 + ColumnIndex
            Next ColumnIndex
        Next RowIndex
    'Keep it for the G4 workloads
        m_Arr = Grid

'------------------------------------------------------------------------------
' PRINT TIMER DIAGNOSTICS
'------------------------------------------------------------------------------
    'Create the Manager and print its clock properties
        Set Manager = New cPerformanceManager
        Say "QPC frequency: " & Manager.QPC_FrequencyPerSecond
        Say "System tick interval: " & Manager.Get_SystemTickInterval
    'Print the read cost of each timer backend
        For BackendIndex = 1 To 6
            Samples = Manager.MeasureOverhead_Samples(1000, 10, BackendIndex)
            Say Manager.Stats_Text(Samples, "read cost of backend " & BackendIndex & " " & _
                Manager.MethodName(BackendIndex))
        Next BackendIndex

'------------------------------------------------------------------------------
' TIME WORKLOADS
'------------------------------------------------------------------------------
    'Time the Application.Run baseline
        Say vbNullString
        Samples = Manager.MeasureBaseline("PMX_Empty", 30, 3)
        Say Manager.Stats_Text(Samples, "baseline: empty Sub through Application.Run")
    'Time the G2 workloads
        Samples = Manager.MeasureProcedure("PMX_TwoIf", 10, 2)
        Say Manager.Stats_Text(Samples, "G2 two If (M_BookBench 13.708 ms)")
        Samples = Manager.MeasureProcedure("PMX_WorksheetMin", 10, 2)
        Say Manager.Stats_Text(Samples, "G2 WorksheetFunction.Min (M_BookBench 436.035 ms)")
    'Time the G4 workloads
        Samples = Manager.MeasureProcedure("PMX_ArrayByRef", 10, 2)
        Say Manager.Stats_Text(Samples, "G4 ByRef array (M_BookBench 0.026 ms)")
        Samples = Manager.MeasureProcedure("PMX_ArrayByVal", 10, 2)
        Say Manager.Stats_Text(Samples, "G4 ByVal array (M_BookBench 684.385 ms)")

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Reset the Manager and release it
        If Not Manager Is Nothing Then Manager.ResetEnvironment
        Set Manager = Nothing
    'Write the output sheet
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

Private Sub Say(ByVal s As String)

'
'------------------------------------------------------------------------------
'                                PRINT ONE LINE
'------------------------------------------------------------------------------
' PURPOSE
'   Prints a line to the Immediate window and keeps it for the output sheet
'
' INPUTS
'   s
'     Text to print; may hold several lines separated by vbLf
'
' DEPENDENCIES
'   m_Lines (created by BENCH_PM_CrossCheck)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' OUTPUT
'------------------------------------------------------------------------------
    'Print the line and store it
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                            WRITE THE OUTPUT SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every line collected by Say to column A of a new worksheet
'
' WHY THIS EXISTS
'   The sheet is saved as the run's results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Counts the output lines (an entry may hold several, separated by vbLf),
'   copies them into one array, each prefixed with an apostrophe so Excel
'   stores it as text, adds a sheet named BENCH_PM_hhnnss, writes the array
'   in one block and sets a Consolas font and a wide column A
'
' ERROR POLICY
'   Best-effort: On Error Resume Next for the whole procedure; does nothing
'   when no output was collected
'
' DEPENDENCIES
'   m_Lines, ThisWorkbook.Worksheets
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
    Const PROC_NAME As String = "M_BookBench_PM.WriteSheet"

    Dim OutputSheet     As Worksheet    'Sheet that receives the output
    Dim OutputRow       As Long         'Row of the output array being filled
    Dim PartIndex       As Long         'Line within one entry
    Dim LineParts       As Variant      'Lines of one entry
    Dim LineItem        As Variant      'One entry of m_Lines
    Dim OutputCells()   As Variant      'Output array, one line per row
    Dim LineCount       As Long         'Number of output lines

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Never let the output step raise
        On Error Resume Next
    'Nothing to write without collected output
        If m_Lines Is Nothing Then Exit Sub

'------------------------------------------------------------------------------
' COUNT OUTPUT LINES
'------------------------------------------------------------------------------
    'Count every line of every entry
        For Each LineItem In m_Lines
            LineCount = LineCount + UBound(Split(LineItem, vbLf)) + 1
        Next LineItem

'------------------------------------------------------------------------------
' BUILD OUTPUT ARRAY
'------------------------------------------------------------------------------
    'Copy each line as text into one column
        ReDim OutputCells(1 To LineCount, 1 To 1)
        For Each LineItem In m_Lines
            LineParts = Split(Replace(LineItem, vbCr, vbNullString), vbLf)
            For PartIndex = LBound(LineParts) To UBound(LineParts)
                OutputRow = OutputRow + 1
                OutputCells(OutputRow, 1) = "'" & LineParts(PartIndex)
            Next PartIndex
        Next LineItem

'------------------------------------------------------------------------------
' WRITE SHEET
'------------------------------------------------------------------------------
    'Add the output sheet
        Set OutputSheet = ThisWorkbook.Worksheets.Add
        OutputSheet.Name = "BENCH_PM_" & Format$(Now, "hhnnss")
    'Write the array in one block and format it
        OutputSheet.Range("A1").Resize(LineCount, 1).Value = OutputCells
        OutputSheet.Cells.Font.Name = "Consolas"
        OutputSheet.Columns(1).ColumnWidth = 140

End Sub

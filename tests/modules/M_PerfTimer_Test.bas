Attribute VB_Name = "M_PerfTimer_Test"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_PerfTimer_Test
'------------------------------------------------------------------------------
' PURPOSE
'   Repeats the Excel check of M_PerfTimer: times a per-cell write against
'   an array write of the same values
'
' WHY THIS EXISTS
'   The timing module cannot run outside Excel; this benchmark gives a known
'   slow and a known fast macro whose ratio must be large and stable
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Writes PT_TEST_ROWS values into column A of its own sheet, either one
'   cell at a time or from one array, and compares the two with
'   M_Perf_Compare
'
' ERROR POLICY
'   Errors propagate to the caller; the benchmark has no cleanup to protect
'
' DEPENDENCIES
'   M_PerfTimer, the Excel object model
'
' NOTES
'   Import M_PerfTimer.bas and this module into an empty .xlsm, then run
'   from the Immediate window:
'
'       M_PerfTest_Run
'
'   Expected on a typical PC: the slow macro takes hundreds of
'   milliseconds, the fast one a few, speed-up above x50
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const PT_TEST_ROWS          As Long = 5000          'Values written per run
    Private Const PT_TEST_REPEATS       As Long = 3             'Timed runs per macro
    Private Const PT_TEST_SHEET         As String = "PerfTest"  'Sheet the benchmark owns


'
'------------------------------------------------------------------------------
'
'                                  BENCHMARK
'
'------------------------------------------------------------------------------
'

Public Sub M_PerfTest_Run()

'
'------------------------------------------------------------------------------
'                              RUN THE BENCHMARK
'------------------------------------------------------------------------------
' PURPOSE
'   Compares the slow and the fast macro and prints the result
'
' WHY THIS EXISTS
'   One call reproduces the whole check, with the agreed repeats and reset
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls M_Perf_Compare with M_PerfTest_Reset before every run
'
' ERROR POLICY
'   Errors from the measured macros propagate
'
' DEPENDENCIES
'   M_Perf_Compare
'
' NOTES
'   Send the Immediate window output back for review
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COMPARE
'------------------------------------------------------------------------------
    'Time the per-cell write against the array write on the same reset data
        M_Perf_Compare "M_PerfTest_Slow", "M_PerfTest_Fast", PT_TEST_REPEATS, _
            "M_PerfTest_Reset"

End Sub

Public Sub M_PerfTest_Reset()

'
'------------------------------------------------------------------------------
'                             RESET THE TEST SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Leaves an empty benchmark sheet, creating it when missing
'
' WHY THIS EXISTS
'   Every timed run must start from the same state, and the benchmark must
'   never write over the user's own sheets
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears the PerfTest sheet of this workbook, adding it first if needed
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TestSheet
'
' NOTES
'   None
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CLEAR SHEET
'------------------------------------------------------------------------------
    'Empty the benchmark sheet
        TestSheet().Cells.Clear

End Sub

Public Sub M_PerfTest_Slow()

'
'------------------------------------------------------------------------------
'                             WRITE ONE CELL AT A TIME
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the test values with one Excel call per cell
'
' WHY THIS EXISTS
'   It is the slow pattern the checker reports as PERF002 and PERF021
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Writes RowIndex * 2 into column A, rows 1 to PT_TEST_ROWS
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TestSheet
'
' NOTES
'   Deliberately slow: do not optimize
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer_Test.M_PerfTest_Slow"

    Dim Sheet                   As Worksheet    'Benchmark sheet
    Dim RowIndex                As Long         'Row being written

'------------------------------------------------------------------------------
' WRITE VALUES
'------------------------------------------------------------------------------
    'Resolve the benchmark sheet once
        Set Sheet = TestSheet()
    'Write each value with its own call
        For RowIndex = 1 To PT_TEST_ROWS
            Sheet.Cells(RowIndex, 1).Value = RowIndex * 2
        Next RowIndex

End Sub

Public Sub M_PerfTest_Fast()

'
'------------------------------------------------------------------------------
'                            WRITE FROM ONE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the same values as M_PerfTest_Slow with a single Excel call
'
' WHY THIS EXISTS
'   It is the fix recipe for PERF002: build the block in memory, write once
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills a 1-based 2-D array, then assigns it to column A in one call
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   TestSheet
'
' NOTES
'   Leaves the sheet identical to M_PerfTest_Slow
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer_Test.M_PerfTest_Fast"

    Dim Data()                  As Variant      'Values for column A
    Dim RowIndex                As Long         'Row being filled

'------------------------------------------------------------------------------
' BUILD VALUES
'------------------------------------------------------------------------------
    'Size the block once
        ReDim Data(1 To PT_TEST_ROWS, 1 To 1)
    'Fill the block in memory
        For RowIndex = 1 To PT_TEST_ROWS
            Data(RowIndex, 1) = RowIndex * 2
        Next RowIndex

'------------------------------------------------------------------------------
' WRITE VALUES
'------------------------------------------------------------------------------
    'Write the whole block with one call
        TestSheet().Range("A1").Resize(PT_TEST_ROWS, 1).Value = Data

End Sub


'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function TestSheet() As Worksheet

'
'------------------------------------------------------------------------------
'                           RESOLVE THE TEST SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the PerfTest sheet of this workbook, adding it when missing
'
' UPDATED
'   2026-11-24
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer_Test.TestSheet"

    Dim Sheet                   As Worksheet    'Candidate sheet

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Look for the benchmark sheet by name
        For Each Sheet In ThisWorkbook.Worksheets
            If VBA.StrComp(Sheet.Name, PT_TEST_SHEET, vbTextCompare) = 0 Then
                Set TestSheet = Sheet
                Exit Function
            End If
        Next Sheet
    'Add it after the last sheet when missing
        Set TestSheet = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        TestSheet.Name = PT_TEST_SHEET

End Function

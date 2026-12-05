Attribute VB_Name = "M_PerfTimer"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_PerfTimer
'------------------------------------------------------------------------------
' PURPOSE
'   Measures how long VBA code takes, with sub-millisecond resolution, so a
'   performance change can be proven with numbers
'
' WHY THIS EXISTS
'   VBA.Timer resolves to about 1/64 s on Windows and wraps at midnight;
'   QueryPerformanceCounter is precise and monotonic. One drop-in module
'   gives section timers and an old-versus-new benchmark harness
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Offers two ways to measure:
'     - section timers: M_Perf_Start / M_Perf_Stop around blocks inside a
'       procedure, M_Perf_Report to print totals, M_Perf_Reset to clear
'     - benchmarks: M_Perf_Measure runs a public macro several times and
'       returns the median; M_Perf_Compare does it for two macros
'
' ERROR POLICY
'   Timers are best-effort diagnostics: stopping a label that was never
'   started is ignored. A benchmarked macro that raises propagates its error
'
' DEPENDENCIES
'   kernel32 QueryPerformanceCounter / QueryPerformanceFrequency (Windows),
'   VBA.Timer (Mac), Scripting.Dictionary (late bound), Application.Run
'
' NOTES
'   Import into the workbook under test, then from the Immediate window:
'
'       M_Perf_Compare "Report_BuildOld", "Report_BuildNew", 5, "Data_Reset"
'
'   Results go to the Immediate window (Ctrl+G). Remove the module once the
'   measurement is done
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API DECLARATIONS
'------------------------------------------------------------------------------
    #If Mac Then
    #Else
        #If VBA7 Then
            Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
                ByRef lpPerformanceCount As Currency) As Long
            Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
                ByRef lpFrequency As Currency) As Long
        #Else
            Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
                ByRef lpPerformanceCount As Currency) As Long
            Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
                ByRef lpFrequency As Currency) As Long
        #End If
    #End If

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private mPT_Started             As Object               'Label -> start time in seconds
    Private mPT_Total               As Object               'Label -> accumulated seconds
    Private mPT_Calls               As Object               'Label -> number of Stop calls


'
'------------------------------------------------------------------------------
'
'                                    CLOCK
'
'------------------------------------------------------------------------------
'

Public Function M_Perf_Seconds() As Double

'
'------------------------------------------------------------------------------
'                          READ HIGH-RESOLUTION CLOCK
'------------------------------------------------------------------------------
' PURPOSE
'   Returns a monotonic time stamp in seconds
'
' WHY THIS EXISTS
'   Differences of two calls give elapsed time without VBA.Timer's coarse
'   resolution and midnight wrap
'
' INPUTS
'   None
'
' RETURNS
'   Seconds since an arbitrary origin; only differences are meaningful
'
' BEHAVIOR
'   Reads the performance counter and divides by its frequency (both are
'   Currency, so the 10,000 scaling cancels). Falls back to VBA.Timer on Mac
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   None
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.M_Perf_Seconds"

    Dim Counter                 As Currency     'Current counter value
    Dim Frequency               As Currency     'Counter ticks per second

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    #If Mac Then
    'Use the portable clock on Mac
        M_Perf_Seconds = VBA.Timer
    #Else
    'Read the performance counter and its frequency
        QueryPerformanceCounter Counter
        QueryPerformanceFrequency Frequency
    'Convert ticks to seconds
        M_Perf_Seconds = Counter / Frequency
    #End If

End Function

'
'------------------------------------------------------------------------------
'
'                                SECTION TIMERS
'
'------------------------------------------------------------------------------
'

Public Sub M_Perf_Start(ByVal Label As String)

'
'------------------------------------------------------------------------------
'                             START SECTION TIMER
'------------------------------------------------------------------------------
' PURPOSE
'   Starts timing a labelled block of code
'
' WHY THIS EXISTS
'   Shows which part of a long procedure takes the time
'
' INPUTS
'   Label
'     Name of the block, for example "read sheet"
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Records the start time for the label, replacing an unfinished start
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   M_Perf_Seconds, EnsureState
'
' NOTES
'   Pair each call with M_Perf_Stop using the same label
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RECORD START
'------------------------------------------------------------------------------
    'Create the dictionaries on first use
        EnsureState
    'Store the start time last, so setup is not timed
        mPT_Started(Label) = M_Perf_Seconds()

End Sub

Public Sub M_Perf_Stop(ByVal Label As String)

'
'------------------------------------------------------------------------------
'                              STOP SECTION TIMER
'------------------------------------------------------------------------------
' PURPOSE
'   Stops timing a labelled block and adds the elapsed time to its total
'
' WHY THIS EXISTS
'   A block inside a loop is timed many times; totals and call counts show
'   both its cost per call and its share of the run
'
' INPUTS
'   Label
'     Name used in the matching M_Perf_Start call
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the clock first, then adds the elapsed time and one call to the
'   label's totals and clears its start
'
' ERROR POLICY
'   A label that was never started is ignored
'
' DEPENDENCIES
'   M_Perf_Seconds, EnsureState
'
' NOTES
'   None
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.M_Perf_Stop"

    Dim StopTime                As Double       'Clock read before any bookkeeping

'------------------------------------------------------------------------------
' ACCUMULATE
'------------------------------------------------------------------------------
    'Read the clock before any bookkeeping
        StopTime = M_Perf_Seconds()
    'Create the dictionaries on first use
        EnsureState
    'Ignore a label that has no running start
        If Not mPT_Started.Exists(Label) Then Exit Sub
    'Add the elapsed time and one call to the totals
        mPT_Total(Label) = mPT_Total(Label) + (StopTime - mPT_Started(Label))
        mPT_Calls(Label) = mPT_Calls(Label) + 1
    'Clear the running start
        mPT_Started.Remove Label

End Sub

Public Sub M_Perf_Report()

'
'------------------------------------------------------------------------------
'                             PRINT SECTION TOTALS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints every label's total time, call count and time per call
'
' WHY THIS EXISTS
'   One table in the Immediate window is easy to copy back for review
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints one line per label, in the order of each label's first Stop
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   EnsureState
'
' NOTES
'   None
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.M_Perf_Report"

    Dim Label                   As Variant      'Current label

'------------------------------------------------------------------------------
' PRINT TABLE
'------------------------------------------------------------------------------
    'Create the dictionaries on first use
        EnsureState
    'Print the header
        Debug.Print "label", "total ms", "calls", "ms per call"
    'Print one line per label
        For Each Label In mPT_Total.Keys
            Debug.Print Label, VBA.Format$(mPT_Total(Label) * 1000#, "0.000"), _
                mPT_Calls(Label), _
                VBA.Format$(mPT_Total(Label) * 1000# / mPT_Calls(Label), "0.0000") 'perf-ignore: PERF020, PERF029 (the report itself)
        Next Label

End Sub

Public Sub M_Perf_Reset()

'
'------------------------------------------------------------------------------
'                             CLEAR SECTION TIMERS
'------------------------------------------------------------------------------
' PURPOSE
'   Clears every label, total and running start
'
' WHY THIS EXISTS
'   Each measurement run should start from zero
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Releases the three dictionaries; the next call recreates them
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
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RELEASE STATE
'------------------------------------------------------------------------------
    'Drop every label
        Set mPT_Started = Nothing
        Set mPT_Total = Nothing
        Set mPT_Calls = Nothing

End Sub

'
'------------------------------------------------------------------------------
'
'                                  BENCHMARKS
'
'------------------------------------------------------------------------------
'

Public Function M_Perf_Measure( _
    ByVal MacroName As String, _
    Optional ByVal Repeats As Long = 5, _
    Optional ByVal ResetMacro As String = vbNullString) As Double
'
'------------------------------------------------------------------------------
'                             BENCHMARK ONE MACRO
'------------------------------------------------------------------------------
' PURPOSE
'   Runs a public macro several times and returns the median run time
'
' WHY THIS EXISTS
'   A single run is noisy (first-call compilation, disk cache, other
'   programs); the median of a few runs after a warm-up is stable
'
' INPUTS
'   MacroName
'     Public Sub with no arguments, as Application.Run accepts it
'
'   Repeats
'     Timed runs after the untimed warm-up; at least 1
'
'   ResetMacro
'     Optional public Sub run, untimed, before every run to put the data
'     back in its starting state
'
' RETURNS
'   Median run time in seconds
'
' BEHAVIOR
'   Runs one untimed warm-up, then Repeats timed runs, each preceded by
'   ResetMacro when given, and prints every run and the median
'
' ERROR POLICY
'   An error raised by MacroName or ResetMacro propagates to the caller
'
' DEPENDENCIES
'   Application.Run, M_Perf_Seconds, SortAscending
'
' NOTES
'   Benchmark the old and new version on the same data. A macro that
'   changes its own input (deletes rows, overwrites values) needs a
'   ResetMacro, or each run measures different work
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.M_Perf_Measure"

    Dim Times()                 As Double       'Run times in seconds
    Dim RunIndex                As Long         'Current timed run
    Dim StartTime               As Double       'Clock at the start of a run

'------------------------------------------------------------------------------
' NORMALIZE INPUTS
'------------------------------------------------------------------------------
    'Run at least once
        If Repeats < 1 Then Repeats = 1
        ReDim Times(1 To Repeats)

'------------------------------------------------------------------------------
' WARM UP
'------------------------------------------------------------------------------
    'Run once untimed so compilation and caches do not skew the first run
        If VBA.Len(ResetMacro) > 0 Then Application.Run ResetMacro
        Application.Run MacroName

'------------------------------------------------------------------------------
' TIME RUNS
'------------------------------------------------------------------------------
    'Reset the data, then time one run
        For RunIndex = 1 To Repeats
            If VBA.Len(ResetMacro) > 0 Then Application.Run ResetMacro
            StartTime = M_Perf_Seconds()
            Application.Run MacroName
            Times(RunIndex) = M_Perf_Seconds() - StartTime
            Debug.Print MacroName, "run " & VBA.CStr(RunIndex), _
                VBA.Format$(Times(RunIndex) * 1000#, "0.0") & " ms" 'perf-ignore: PERF020, PERF029 (outside the timed span)
        Next RunIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Sort and take the median
        SortAscending Times
        If Repeats Mod 2 = 1 Then
            M_Perf_Measure = Times((Repeats + 1) \ 2)
        Else
            M_Perf_Measure = (Times(Repeats \ 2) + Times(Repeats \ 2 + 1)) / 2#
        End If
    'Print the median
        Debug.Print MacroName, "median", _
            VBA.Format$(M_Perf_Measure * 1000#, "0.0") & " ms"

End Function

Public Sub M_Perf_Compare( _
    ByVal OldMacro As String, _
    ByVal NewMacro As String, _
    Optional ByVal Repeats As Long = 5, _
    Optional ByVal ResetMacro As String = vbNullString)
'
'------------------------------------------------------------------------------
'                              COMPARE TWO MACROS
'------------------------------------------------------------------------------
' PURPOSE
'   Benchmarks an old and a new version of a macro and prints the speed-up
'
' WHY THIS EXISTS
'   A performance fix is accepted on a measured ratio, not on an estimate
'
' INPUTS
'   OldMacro
'     Public Sub with the original code
'
'   NewMacro
'     Public Sub with the optimized code
'
'   Repeats
'     Timed runs per macro
'
'   ResetMacro
'     Optional public Sub that restores the input data before every run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Measures both macros with M_Perf_Measure and prints both medians and
'   the ratio old / new
'
' ERROR POLICY
'   Errors from the measured macros propagate
'
' DEPENDENCIES
'   M_Perf_Measure
'
' NOTES
'   Check that both versions leave identical results before trusting the
'   ratio: a faster wrong answer is not a speed-up
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.M_Perf_Compare"

    Dim OldSeconds              As Double       'Median of the original
    Dim NewSeconds              As Double       'Median of the optimized

'------------------------------------------------------------------------------
' MEASURE
'------------------------------------------------------------------------------
    'Time both versions on the same data
        OldSeconds = M_Perf_Measure(OldMacro, Repeats, ResetMacro)
        NewSeconds = M_Perf_Measure(NewMacro, Repeats, ResetMacro)

'------------------------------------------------------------------------------
' PRINT RESULT
'------------------------------------------------------------------------------
    'Print both medians and the ratio
        Debug.Print "old " & VBA.Format$(OldSeconds * 1000#, "0.0") & " ms", _
            "new " & VBA.Format$(NewSeconds * 1000#, "0.0") & " ms"
        If NewSeconds > 0 Then
            Debug.Print "speed-up x" & VBA.Format$(OldSeconds / NewSeconds, "0.0")
        End If

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Sub EnsureState()

'
'------------------------------------------------------------------------------
'                          CREATE TIMER DICTIONARIES
'------------------------------------------------------------------------------
' PURPOSE
'   Creates the three label dictionaries when they do not exist yet
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' CREATE STATE
'------------------------------------------------------------------------------
    'Create each dictionary on first use
        If mPT_Started Is Nothing Then Set mPT_Started = VBA.CreateObject("Scripting.Dictionary")
        If mPT_Total Is Nothing Then Set mPT_Total = VBA.CreateObject("Scripting.Dictionary")
        If mPT_Calls Is Nothing Then Set mPT_Calls = VBA.CreateObject("Scripting.Dictionary")

End Sub

Private Sub SortAscending(ByRef Values() As Double)

'
'------------------------------------------------------------------------------
'                             SORT TIMES ASCENDING
'------------------------------------------------------------------------------
' PURPOSE
'   Sorts a small array of run times in place
'
' NOTES
'   Insertion sort: the array holds a handful of runs
'
' UPDATED
'   2026-11-23
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_PerfTimer.SortAscending"

    Dim Outer                   As Long         'Element being placed
    Dim Inner                   As Long         'Scan position
    Dim Current                 As Double       'Value being placed

'------------------------------------------------------------------------------
' SORT
'------------------------------------------------------------------------------
    'Insert each element into the sorted prefix
        For Outer = LBound(Values) + 1 To UBound(Values)
            Current = Values(Outer)
            Inner = Outer - 1
            Do While Inner >= LBound(Values)
                If Values(Inner) <= Current Then Exit Do
                Values(Inner + 1) = Values(Inner)
                Inner = Inner - 1
            Loop
            Values(Inner + 1) = Current
        Next Outer

End Sub

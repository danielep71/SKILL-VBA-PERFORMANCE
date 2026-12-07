Attribute VB_Name = "M_BookBench2"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench2
'------------------------------------------------------------------------------
' PURPOSE
'   Micro-benchmarks for chapter 2 (numbers and dates) of the "VB6 tricks"
'   review, plus a FACTS section on behaviour that is not timed
'
' WHY THIS EXISTS
'   Produces run B of docs/RECOMMENDATIONS.md: each book tip on numbers and
'   dates is timed or checked on real Excel before it is recommended,
'   refuted or discarded
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH2_RunAll checks that no other Excel or GitHub runner job is busy,
'   prints a FACTS section (rounding, division, IsDate, separators, timer
'   resolution), then times every group (1 warm-up + 5 measured runs,
'   order alternated) and writes everything to the Immediate window and a
'   new sheet. BENCH2_RunAllForce skips the busy check.
'   Groups:
'     - G1 C2-1 integer division (exact quotients)
'     - G2 C2-2 compare two whole dates
'     - G3 C2-5 days in a month
'     - G4 C2-7 days to the end of the year
'     - G5 C2-8 leap year
'     - G6 C2-12 key from a date
'     - G7 C2-13 round to 2 decimals
'     - G8 C2-14 power of two
'     - G9 C2-14 discount factor (1 + r) ^ t
'     - G10 C2-19 year of a date
'     - G11 C2-19 weekday of a date
'
' ERROR POLICY
'   BENCH2_Run reports any error as a line of the report, then restores
'   the Excel settings it changed. The pre-flight probes are best-effort
'
' DEPENDENCIES
'   Excel Application, kernel32 QueryPerformanceCounter /
'   QueryPerformanceFrequency, winmm timeGetTime, WMI (winmgmts) for the
'   pre-flight check
'
' NOTES
'   Import into an empty macro-enabled workbook, then run BENCH2_RunAll
'   (Alt+F8).
'   Groups marked "compare" check that all variants return the same
'   checksum. Groups whose variants are expected to differ print each
'   checksum instead.
'   The code inside the timed variants is the code whose timings are
'   published; a change to it invalidates run B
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
        Private Declare PtrSafe Function timeGetTime Lib "winmm.dll" () As Long
    #Else
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        Private Declare Function timeGetTime Lib "winmm.dll" () As Long
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const RUNS              As Long = 5             'Timed runs per variant
    Private Const GROUPS            As Long = 11            'Number of benchmark groups
    Private Const MAX_VARIANTS      As Long = 5             'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private m_Name(1 To GROUPS)                     As String       'Title per group
    Private m_N(1 To GROUPS)                        As Long         'Loop passes per group, also for ns/op
    Private m_Count(1 To GROUPS)                    As Long         'Number of variants per group
    Private m_Compare(1 To GROUPS)                  As Boolean      'True when the variants must agree
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String       'Label per group and variant

    Private m_Pow2(0 To 31)                         As Double       '2 ^ 0 to 2 ^ 31 for group 8
    Private m_Base                                  As Date         'First date of the date groups
    Private m_Lines                                 As Collection   'Report lines for the sheet


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH2_RunAll()

'
'------------------------------------------------------------------------------
'                                RUN ALL GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the facts and runs every benchmark group after the pre-flight
'   busy check
'
' WHY THIS EXISTS
'   The macro to start from Alt+F8 for a normal run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH2_Run without forcing, so a busy machine stops the run
'
' ERROR POLICY
'   Errors are reported by BENCH2_Run
'
' DEPENDENCIES
'   BENCH2_Run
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
    'Run every group, stopping if the machine is busy
        BENCH2_Run False

End Sub

Public Sub BENCH2_RunAllForce()

'
'------------------------------------------------------------------------------
'                      RUN ALL GROUPS WITHOUT BUSY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the facts and runs every benchmark group even when the
'   pre-flight check finds the machine busy
'
' WHY THIS EXISTS
'   Allows a run on a machine that cannot be made idle; the report then
'   says the results may be noisy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH2_Run with Force set to True
'
' ERROR POLICY
'   Errors are reported by BENCH2_Run
'
' DEPENDENCIES
'   BENCH2_Run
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
    'Run every group, whatever the pre-flight check finds
        BENCH2_Run True

End Sub

Private Sub BENCH2_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                 PRINT THE FACTS, TIME EVERY GROUP AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the facts, times every variant of every group and reports the
'   medians
'
' WHY THIS EXISTS
'   The two public entry points share one run; only the busy check differs
'
' INPUTS
'   Force
'     True to run even when the pre-flight check finds the machine busy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - saves ScreenUpdating, EnableEvents and Calculation
'     - prints a time stamp, the Excel version, build, bitness, operating
'       system and the locale's date separator, decimal separator and
'       date order
'     - stops unless Preflight passes
'     - turns off screen updating and events, sets manual calculation
'     - builds the test data and the group table (Setup), prints the
'       FACTS section (Facts)
'     - per group: one untimed warm-up run per variant, then RUNS timed
'       runs per variant with QueryPerformanceCounter, the order of the
'       variants reversed on even runs
'     - prints, per variant, the median in ms, ns per loop pass, the
'       ratio to the fastest median, the spread % and either whether the
'       checksum equals the one of variant 1 (compare groups) or the
'       checksum itself
'     - restores the settings and writes the report to a new sheet
'
' ERROR POLICY
'   Any error, including one raised by a timed variant, is printed as
'   "ERROR <number>: <description>"; the settings are then restored and
'   the report written
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, Median, MinOf, MaxOf, Say, Pad,
'   PadL, Bitness, WriteSheet, QueryPerformanceCounter,
'   QueryPerformanceFrequency
'
' NOTES
'   spread % = (slowest - fastest run) / median. Above 20: noisy, rerun.
'   Every run, warm-up included, is compared with the warm-up of variant 1
'   (groups marked "compare") or with the variant's own warm-up (the other
'   groups, printed as UNSTABLE); the first difference is kept. The
'   published run used the earlier check of the last run only: see
'   "Result checks" in docs/RECOMMENDATIONS.md
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.BENCH2_Run"

    Dim SavedScreenUpdating     As Boolean                              'ScreenUpdating before the run
    Dim SavedEnableEvents       As Boolean                              'EnableEvents before the run
    Dim SavedCalculation        As Long                                 'Calculation mode before the run
    Dim GroupIndex              As Long                                 'Current group
    Dim VariantIndex            As Long                                 'Current variant
    Dim RunIndex                As Long                                 'Current timed run
    Dim OrderIndex              As Long                                 'Position in the order of the variants
    Dim CounterFrequency        As Currency                             'Performance counter frequency
    Dim StartCount              As Currency                             'Counter before a timed run
    Dim EndCount                As Currency                             'Counter after a timed run
    Dim RunSeconds()            As Double                               'Seconds per variant and run
    Dim Checksums()             As Double                               'Warm-up checksum per variant
    Dim RunCheck                As Double                               'Checksum of the current timed run
    Dim ExpectedCheck           As Double                               'Checksum the current run must match
    Dim IsDifferent()           As Boolean                              'True once a variant differed
    Dim FirstBadValue()         As Double                               'First differing checksum per variant
    Dim MedianSeconds()         As Double                               'Median seconds per variant
    Dim FastestSeconds          As Double                               'Smallest median of the group
    Dim SpreadPercent           As Double                               'Run spread as a percentage of the median
    Dim ReportLine              As String                               'One result line
    Dim ResultText              As String                               'Result column of one line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Save the application settings the run changes
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Report any error, then restore the settings
        On Error GoTo Fail

'------------------------------------------------------------------------------
' START THE REPORT
'------------------------------------------------------------------------------
    'Start a new list of report lines
        Set m_Lines = New Collection
    'Print the time stamp, the Excel environment and the locale
        Say "M_BookBench2  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
        Say "Locale: date separator '" & Application.International(xlDateSeparator) & _
            "', decimal '" & Application.International(xlDecimalSeparator) & _
            "', date order " & Application.International(xlDateOrder) & " (0=MDY 1=DMY 2=YMD)"
    'Stop when the machine is busy, unless the run is forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE THE RUN
'------------------------------------------------------------------------------
    'Turn off screen updating, events and automatic calculation
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the test data and the group table, then print the facts
        Setup
        Facts
    'Read the performance counter frequency
        QueryPerformanceFrequency CounterFrequency

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group, then print its results
        For GroupIndex = 1 To GROUPS
            ReDim RunSeconds(1 To m_Count(GroupIndex), 1 To RUNS)
            ReDim Checksums(1 To m_Count(GroupIndex))
            ReDim IsDifferent(1 To m_Count(GroupIndex))
            ReDim FirstBadValue(1 To m_Count(GroupIndex))
            ReDim MedianSeconds(1 To m_Count(GroupIndex))
            'Warm-up, one run per variant, not timed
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
            'Measured runs, order reversed on even runs
            For RunIndex = 1 To RUNS
                For OrderIndex = 1 To m_Count(GroupIndex)
                    If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex _
                        Else VariantIndex = m_Count(GroupIndex) + 1 - OrderIndex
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
            'Find the median of each variant and the fastest median
            FastestSeconds = 0
            For VariantIndex = 1 To m_Count(GroupIndex)
                MedianSeconds(VariantIndex) = Median(RunSeconds, VariantIndex)
                If FastestSeconds = 0 Or MedianSeconds(VariantIndex) < FastestSeconds Then _
                    FastestSeconds = MedianSeconds(VariantIndex)
            Next VariantIndex
            'Print the group title and the column headings
            Say vbNullString
            Say "G" & GroupIndex & "  " & m_Name(GroupIndex) & "  (n=" & _
                Format$(m_N(GroupIndex), "#,##0") & ")"
            Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 11) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            'Print one line per variant
            For VariantIndex = 1 To m_Count(GroupIndex)
                SpreadPercent = (MaxOf(RunSeconds, VariantIndex) - _
                    MinOf(RunSeconds, VariantIndex)) / MedianSeconds(VariantIndex) * 100
                If m_Compare(GroupIndex) Then
                    If IsDifferent(VariantIndex) Then ResultText = "DIFFERENT " & FirstBadValue(VariantIndex) & " vs " & Checksums(1) Else _
                        ResultText = "same"
                ElseIf IsDifferent(VariantIndex) Then
                    ResultText = "UNSTABLE " & FirstBadValue(VariantIndex) & " vs " & Checksums(VariantIndex)
                Else
                    ResultText = "checksum " & Checksums(VariantIndex)
                End If
                ReportLine = "    " & Pad(m_Label(GroupIndex, VariantIndex), 44) & _
                    PadL(Format$(MedianSeconds(VariantIndex) * 1000, "0.000"), 11) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / m_N(GroupIndex) * 1000000000#, _
                    "0.0"), 11) & _
                    PadL(Format$(MedianSeconds(VariantIndex) / FastestSeconds, "0.00"), 11) & _
                    PadL(Format$(SpreadPercent, "0"), 10) & "  " & ResultText
                Say ReportLine
            Next VariantIndex
        Next GroupIndex
    'Print the rule for reading the spread
        Say vbNullString
        Say "spread % = (slowest - fastest run) / median. Above 20: noisy, rerun."

'------------------------------------------------------------------------------
' EXIT PROCEDURE
'------------------------------------------------------------------------------
Finish:
    'Restore the application settings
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
    'Print the error, then restore the settings and write the report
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
'   Prints the FACTS section: what VBA returns for rounding, division,
'   IsDate, date formats, floating-point comparisons and powers
'
' WHY THIS EXISTS
'   Several chapter 2 tips are about results, not speed; the facts show
'   them on the machine that runs the benchmark
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints, in order:
'     - the type and value of 1 / 3
'     - CLng of halves, \ and Int with negative operands
'     - CLng, Round and WorksheetFunction.Round at exact halves
'     - HalfAwayDbl and HalfAwayDec on 2.675 and -2.5
'     - IsDate on four 29 February strings
'     - DateSerial(3600, 2, 29)
'     - Format$ with "dd/mm/yyyy" and "dd\/mm\/yyyy"
'     - 1E18 + 1 = 1E18 and 0.1 + 0.2 = 0.3
'     - the largest relative difference of Exp(t * Log(1 + r)) and of
'       repeated multiplication against (1 + r) ^ t, for r from 3% to
'       3.99% and t from 1 to 30
'   then calls TimerSteps
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   Say, HalfAwayDbl, HalfAwayDec, TimerSteps, Excel
'   WorksheetFunction.Round
'
' NOTES
'   Not timed. The printed strings are compared with earlier result
'   files: keep them as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.Facts"

    Dim RateIndex               As Long                             'Step of the rate, 0 to 99
    Dim InterestRate            As Double                           'Rate r of the discount factor
    Dim Periods                 As Long                             'Number of periods t
    Dim PowerFactor             As Double                           '(1 + r) ^ t
    Dim ExpLogFactor            As Double                           'Exp(t * Log(1 + r))
    Dim ProductFactor           As Double                           '(1 + r) multiplied t times
    Dim MultiplyIndex           As Long                             'Current multiplication
    Dim WorstExpLog             As Double                           'Largest relative difference of Exp/Log
    Dim WorstProduct            As Double                           'Largest relative difference of the product

'------------------------------------------------------------------------------
' PRINT THE NUMBER AND DATE FACTS
'------------------------------------------------------------------------------
    'Print the section title
        Say vbNullString
        Say "FACTS"
    'Print the division and rounding facts
        Say "  TypeName(1 / 3) = " & TypeName(1 / 3) & ";  1 / 3 = " & CStr(1 / 3)
        Say "  CLng(7 / 2) = " & CLng(7 / 2) & ";  CLng(5 / 2) = " & CLng(5 / 2) & _
            ";  7 \ 2 = " & (7 \ 2) & ";  -7 \ 2 = " & (-7 \ 2) & ";  Int(-7 / 2) = " & Int(-7 / 2)
        Say "  CLng(2.5) = " & CLng(2.5) & ";  CLng(3.5) = " & CLng(3.5) & _
            ";  Round(2.5) = " & Round(2.5) & ";  Round(-2.5) = " & Round(-2.5) & _
            ";  Round(0.5) = " & Round(0.5)
        Say "  Round(2.675, 2) = " & Round(2.675, 2) & _
            ";  WorksheetFunction.Round(2.675, 2) = " & _
            Application.WorksheetFunction.Round(2.675, 2) & _
            ";  WorksheetFunction.Round(2.5, 0) = " & Application.WorksheetFunction.Round(2.5, 0)
        Say "  HalfAwayDbl(2.675, 2) = " & HalfAwayDbl(2.675, 100#) & _
            ";  HalfAwayDec(2.675, 2) = " & HalfAwayDec(2.675, 100#) & _
            ";  HalfAwayDec(-2.5, 0) = " & HalfAwayDec(-2.5, 1#)
    'Print the date facts
        Say "  IsDate(""2/29/2023"") = " & IsDate("2/29/2023") & _
            ";  IsDate(""2/29/2024"") = " & IsDate("2/29/2024") & _
            ";  IsDate(""2/29/1900"") = " & IsDate("2/29/1900") & _
            ";  IsDate(""29/2/2023"") = " & IsDate("29/2/2023")
        Say "  DateSerial(3600, 2, 29) = " & Format$(DateSerial(3600, 2, 29), "yyyy-mm-dd") & _
            "  (3600 is a Gregorian leap year)"
        Say "  Format$(1 Aug 2001, ""dd/mm/yyyy"") = " & _
            Format$(DateSerial(2001, 8, 1), "dd/mm/yyyy") & _
            ";  with ""dd\/mm\/yyyy"" = " & Format$(DateSerial(2001, 8, 1), "dd\/mm\/yyyy")
    'Print the floating-point comparison facts
        Say "  (1E18 + 1 = 1E18) = " & (1E+18 + 1 = 1E+18) & _
            ";  CDbl(0.1 + 0.2 = 0.3) = " & (0.1 + 0.2 = 0.3)

'------------------------------------------------------------------------------
' COMPARE THE DISCOUNT FACTORS
'------------------------------------------------------------------------------
    'Discount factor: max relative difference of two alternatives against ^
        For RateIndex = 0 To 99
            InterestRate = 0.03 + RateIndex / 10000#
            For Periods = 1 To 30
                PowerFactor = (1# + InterestRate) ^ Periods
                ExpLogFactor = Exp(Periods * Log(1# + InterestRate))
                ProductFactor = 1#
                For MultiplyIndex = 1 To Periods
                    ProductFactor = ProductFactor * (1# + InterestRate)
                Next MultiplyIndex
                If Abs(ExpLogFactor / PowerFactor - 1#) > WorstExpLog Then _
                    WorstExpLog = Abs(ExpLogFactor / PowerFactor - 1#)
                If Abs(ProductFactor / PowerFactor - 1#) > WorstProduct Then _
                    WorstProduct = Abs(ProductFactor / PowerFactor - 1#)
            Next Periods
        Next RateIndex
    'Print the two largest differences
        Say "  (1+r)^t, r 3%-4%, t 1-30: max relative diff Exp(t*Log(1+r)) = " & _
            Format$(WorstExpLog, "0.0E+00") & ";  repeated multiply = " & _
            Format$(WorstProduct, "0.0E+00")

'------------------------------------------------------------------------------
' PRINT THE TIMER FACTS
'------------------------------------------------------------------------------
    'Print the smallest step of each clock
        TimerSteps

End Sub

Private Sub TimerSteps()

'
'------------------------------------------------------------------------------
'                        MEASURE THE CLOCK RESOLUTIONS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints the smallest observed step of Timer, timeGetTime and
'   QueryPerformanceCounter
'
' WHY THIS EXISTS
'   Shows how short an interval each clock can measure, which decides how
'   long a timed loop must run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each clock: waits for 10 changes of its value and keeps the
'   smallest positive step, then prints the three steps and the counter
'   frequency
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   Say, QueryPerformanceCounter, QueryPerformanceFrequency, timeGetTime,
'   VBA Timer
'
' NOTES
'   Not timed. The frequency is printed as freq * 10000 because the
'   Currency counter values are scaled by 10,000
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.TimerSteps"

    Dim CounterFrequency        As Currency                             'Performance counter frequency
    Dim StartCount              As Currency                             'Counter value before a change
    Dim EndCount                As Currency                             'Counter value after a change
    Dim StepIndex               As Long                                 'Current change of the clock
    Dim TimerStart              As Single                               'Timer value before a change
    Dim TimerNow                As Single                               'Timer value after a change
    Dim TickStart               As Long                                 'timeGetTime value before a change
    Dim TickNow                 As Long                                 'timeGetTime value after a change
    Dim MinTimerStep            As Double                               'Smallest Timer step in seconds
    Dim MinTickStep             As Double                               'Smallest timeGetTime step in seconds
    Dim MinCounterStep          As Double                               'Smallest counter step in seconds
    Dim StepSeconds             As Double                               'Latest step in seconds

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Read the counter frequency
        QueryPerformanceFrequency CounterFrequency
    'Start every minimum above any real step
        MinTimerStep = 1E+30
        MinTickStep = 1E+30
        MinCounterStep = 1E+30

'------------------------------------------------------------------------------
' MEASURE THE STEPS
'------------------------------------------------------------------------------
    'Timer: smallest observed step over 10 changes
        TimerStart = Timer
        For StepIndex = 1 To 10
            Do
                TimerNow = Timer
            Loop While TimerNow = TimerStart
            StepSeconds = TimerNow - TimerStart
            If StepSeconds > 0 And StepSeconds < MinTimerStep Then MinTimerStep = StepSeconds
            TimerStart = TimerNow
        Next StepIndex
    'timeGetTime: smallest observed step over 10 changes
        TickStart = timeGetTime
        For StepIndex = 1 To 10
            Do
                TickNow = timeGetTime
            Loop While TickNow = TickStart
            StepSeconds = (TickNow - TickStart) / 1000#
            If StepSeconds > 0 And StepSeconds < MinTickStep Then MinTickStep = StepSeconds
            TickStart = TickNow
        Next StepIndex
    'QueryPerformanceCounter: smallest observed step over 10 changes
        QueryPerformanceCounter StartCount
        For StepIndex = 1 To 10
            Do
                QueryPerformanceCounter EndCount
            Loop While EndCount = StartCount
            StepSeconds = (EndCount - StartCount) / CounterFrequency
            If StepSeconds > 0 And StepSeconds < MinCounterStep Then MinCounterStep = StepSeconds
            StartCount = EndCount
        Next StepIndex

'------------------------------------------------------------------------------
' PRINT THE STEPS
'------------------------------------------------------------------------------
    'Print the three steps and the counter frequency
        Say "  Smallest observed step: Timer " & Format$(MinTimerStep * 1000, "0.000") & _
            " ms;  timeGetTime " & _
            Format$(MinTickStep * 1000, "0.000") & " ms;  QueryPerformanceCounter " & _
            Format$(MinCounterStep * 1000000, "0.000") & " us (frequency " & _
            Format$(CounterFrequency * 10000@, "#,##0") & " Hz)"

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
'   Reports whether the benchmark may run
'
' WHY THIS EXISTS
'   Another Excel, a GitHub runner job or a busy CPU makes the timings
'   noisy
'
' INPUTS
'   Force
'     True to run even when the machine is busy
'
' RETURNS
'   True when the machine is idle or Force is True, otherwise False
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load,
'   prints the findings and the reasons the machine is busy:
'     - more than one Excel
'     - any runner job
'     - average CPU above 10% or maximum above 30%
'
' ERROR POLICY
'   No handler: the probes it calls are best-effort and return -1 when
'   they fail, which does not count as busy
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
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
    Const PROC_NAME             As String = "M_BookBench2.Preflight"

    Dim ExcelCount              As Long                                 'Running EXCEL.EXE processes
    Dim RunnerCount             As Long                                 'Running Runner.Worker.exe processes
    Dim CpuAverage              As Double                               'Average CPU load in percent
    Dim CpuMaximum              As Double                               'Highest CPU load in percent
    Dim BusyReasons             As String                               'Reasons the machine is busy, empty if idle

'------------------------------------------------------------------------------
' PROBE THE MACHINE
'------------------------------------------------------------------------------
    'Count the processes that would disturb the timings
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
    'Sample the CPU load
        CpuLoad CpuAverage, CpuMaximum

'------------------------------------------------------------------------------
' COLLECT THE BUSY REASONS
'------------------------------------------------------------------------------
    'Print what the probes found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuMaximum, "0") & "%"
    'List every reason the machine is busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuMaximum > 30 Then BusyReasons = BusyReasons & " CPU is busy;"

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
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH2_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Returns how many processes with the given image name are running
'
' INPUTS
'   ExeName
'     Image name, for example "EXCEL.EXE"
'
' RETURNS
'   The number of processes, or -1 when WMI cannot be queried
'
' ERROR POLICY
'   Best-effort: any error returns -1
'
' DEPENDENCIES
'   WMI (winmgmts, Win32_Process)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.ProcessCount"

    Dim WmiService              As Object                               'WMI service of the local machine
    Dim Processes               As Object                               'Matching Win32_Process rows

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 on any error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' QUERY THE PROCESSES
'------------------------------------------------------------------------------
    'Connect to WMI and list the processes with this name
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
        Set Processes = WmiService.ExecQuery("SELECT ProcessId FROM Win32_Process WHERE Name = '" & ExeName & "'")
    'Return their number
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
    'Signal that the count is unknown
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
'   Preflight refuses to run on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent, or -1 on error
'
'   MaxOut
'     Receives the highest load in percent, or -1 on error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Reads the _Total processor time from WMI six times, one second apart,
'   and ignores the first sample, which is often 0
'
' ERROR POLICY
'   Best-effort: any error sets both outputs to -1
'
' DEPENDENCIES
'   WMI (Win32_PerfFormattedData_PerfOS_Processor), Application.Wait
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
    Const PROC_NAME             As String = "M_BookBench2.CpuLoad"

    Dim WmiService              As Object                           'WMI service of the local machine
    Dim ProcessorSamples        As Object                           'Rows returned by one query
    Dim ProcessorSample         As Object                           'One row of the query
    Dim SampleIndex             As Long                             'Current sample
    Dim LoadTotal               As Double                           'Sum of the kept samples
    Dim SampleCount             As Long                             'Number of kept samples
    Dim LoadPercent             As Double                           'Load of the latest sample

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 in both outputs on any error
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Connect to WMI
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
    'Take six samples one second apart
        For SampleIndex = 1 To 6
            Set ProcessorSamples = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each ProcessorSample In ProcessorSamples
                LoadPercent = CDbl(ProcessorSample.PercentProcessorTime)
            Next ProcessorSample
            'Skip the first sample, which is often 0
            If SampleIndex > 1 Then
                LoadTotal = LoadTotal + LoadPercent
                SampleCount = SampleCount + 1
                If LoadPercent > MaxOut Then MaxOut = LoadPercent
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleIndex
    'Average the kept samples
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
    'Signal that the load is unknown
        AvgOut = -1
        MaxOut = -1

End Sub

'
'------------------------------------------------------------------------------
'
'                                    GROUPS
'
'------------------------------------------------------------------------------
'

Private Sub Setup()

'
'------------------------------------------------------------------------------
'                      BUILD THE TEST DATA AND THE GROUPS
'------------------------------------------------------------------------------
' PURPOSE
'   Fills the module data the variants read and defines the eleven groups
'
' WHY THIS EXISTS
'   The data is built once, before any timing, so no variant pays for it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sets m_Base to 1 January 2020 and m_Pow2 to 2 ^ 0 to 2 ^ 31, then
'   defines each group: number, title, loop passes, whether the variants
'   must agree, and variant labels
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   DefineGroup
'
' NOTES
'   The labels and passes here must match RunCase and the G* functions.
'   Groups 6, 7 and 9 have variants that legitimately differ, so they
'   print each checksum instead of comparing
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.Setup"

    Dim PowerIndex              As Long                             'Exponent of the power of two

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'Set the first date of the date groups
        m_Base = DateSerial(2020, 1, 1)
    'Build the table of powers of two
        For PowerIndex = 0 To 31
            m_Pow2(PowerIndex) = 2# ^ PowerIndex
        Next PowerIndex

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1 and 2: division and date comparison
        DefineGroup 1, "C2-1 integer division (exact quotients)", 5000000, True, _
            Array("q = a / b  (Long)", "q = a \ b", "q = Int(a / b)")
        DefineGroup 2, "C2-2 compare two whole dates", 1000000, True, _
            Array("d1 = d2", "Int(d1) = Int(d2)", "Abs(d1 - d2) < 1E-10", "DateDiff(""d"", d1, d2) = 0")
    'Groups 3 to 5: calendar arithmetic
        DefineGroup 3, "C2-5 days in a month", 1000000, True, _
            Array("DateDiff of two DateSerial (book)", "Day(DateSerial(y, m + 1, 0))", _
            "Select Case + Mod leap rule")
        DefineGroup 4, "C2-7 days to the end of the year", 1000000, True, _
            Array("DateDiff(""d"", d, DateSerial(y, 12, 31))", "DateSerial(y, 12, 31) - d")
        DefineGroup 5, "C2-8 leap year", 1000000, True, _
            Array("IsDate(""2/29/"" & y)", "DateSerial(y,2,29) <> DateSerial(y,3,1)", _
            "Day(DateSerial(y, 3, 0)) = 29", "Mod 4 / 100 / 400")
    'Groups 6 and 7: date keys and rounding, whose variants differ
        DefineGroup 6, "C2-12 key from a date", 1000000, False, _
            Array("Format$(d, ""yyyy-mm-dd"")", "Replace(Format$(d, ""mm_dd_yyyy""), ...)", _
            "CStr(CLng(d))")
        DefineGroup 7, "C2-13 round to 2 decimals", 200000, False, _
            Array("VBA Round(x, 2)  (banker's)", "WorksheetFunction.Round(x, 2)", _
            "half away, Double", "half away, CDec")
    'Groups 8 and 9: powers
        DefineGroup 8, "C2-14 power of two", 1000000, True, _
            Array("2 ^ n", "table lookup")
        DefineGroup 9, "C2-14 discount factor (1 + r) ^ t", 1000000, False, _
            Array("(1 + r) ^ t", "Exp(t * Log(1 + r))", "repeated multiply")
    'Groups 10 and 11: parts of a date
        DefineGroup 10, "C2-19 year of a date", 1000000, True, _
            Array("Year(d)", "DatePart(""yyyy"", d)")
        DefineGroup 11, "C2-19 weekday of a date", 1000000, True, _
            Array("Weekday(d, vbMonday)", "DatePart(""w"", d, vbMonday)")

End Sub

Private Sub DefineGroup( _
    ByVal g As Long, _
    ByVal GroupName As String, _
    ByVal n As Long, _
    ByVal DoCompare As Boolean, _
    ByVal Labels As Variant)
'
'------------------------------------------------------------------------------
'                               DEFINE ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Stores the title, passes, compare flag and variant labels of one group
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Title printed above the group
'
'   n
'     Loop passes handed to each variant, also used for ns/op
'
'   DoCompare
'     True when every variant must return the checksum of variant 1
'
'   Labels
'     Array of variant labels; its length sets the number of variants
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.DefineGroup"

    Dim LabelIndex              As Long                                 'Current variant label

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the group settings
        m_Name(g) = GroupName
        m_N(g) = n
        m_Compare(g) = DoCompare
    'Store one label per variant
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelIndex = 1 To m_Count(g)
            m_Label(g, LabelIndex) = Labels(LBound(Labels) + LabelIndex - 1)
        Next LabelIndex

End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                               RUN ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs variant v of group g once and returns its checksum
'
' WHY THIS EXISTS
'   BENCH2_Run times every variant through one call site
'
' INPUTS
'   g
'     Group number
'
'   v
'     Variant number within the group, passed on as the mode
'
' RETURNS
'   The checksum of the variant, or 0 for an unknown group
'
' BEHAVIOR
'   Reads the loop passes of the group and calls the group's function
'   with the variant as its mode
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   G1_Divide to G11_Weekday
'
' NOTES
'   Runs inside the timed interval: no Case Else is added and the dispatch
'   is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim Iterations              As Long         'Loop passes of the group

'------------------------------------------------------------------------------
' RUN THE VARIANT
'------------------------------------------------------------------------------
    'Read the loop passes of the group
        Iterations = m_N(g)
    'Call the group's function
        Select Case g
            Case 1
                RunCase = G1_Divide(Iterations, v)
            Case 2
                RunCase = G2_DateCompare(Iterations, v)
            Case 3
                RunCase = G3_DaysInMonth(Iterations, v)
            Case 4
                RunCase = G4_DaysToYearEnd(Iterations, v)
            Case 5
                RunCase = G5_Leap(Iterations, v)
            Case 6
                RunCase = G6_DateKey(Iterations, v)
            Case 7
                RunCase = G7_Round(Iterations, v)
            Case 8
                RunCase = G8_Pow2(Iterations, v)
            Case 9
                RunCase = G9_Discount(Iterations, v)
            Case 10
                RunCase = G10_Year(Iterations, v)
            Case 11
                RunCase = G11_Weekday(Iterations, v)
        End Select

End Function

Private Function G1_Divide(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                              DIVIDE INTO A LONG
'------------------------------------------------------------------------------
' PURPOSE
'   Group 1 (C2-1): sums exact quotients a / 7 computed with /, \ or Int
'
' WHY THIS EXISTS
'   Measures a / b into a Long against a \ b and Int(a / b) when the
'   quotient is exact
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 q = a / b
'       - 2 q = a \ b
'       - 3 q = Int(a / b)
'
' RETURNS
'   The sum of the quotients, the same for every mode
'
' BEHAVIOR
'   Per pass: a = (i Mod 1000) * 7, b = 7, q from the mode, sum q
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loops are kept as published. The semantics of /, \ and
'   Int differ when the quotient is not exact (docs/RECOMMENDATIONS.md)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Dividend                As Long         'Number divided
    Dim Divisor                 As Long         'Number divided by, 7
    Dim Quotient                As Long         'Result of the division
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SET THE DIVISOR
'------------------------------------------------------------------------------
    'Divide by 7
        Divisor = 7

'------------------------------------------------------------------------------
' SUM THE QUOTIENTS
'------------------------------------------------------------------------------
    'Run the loop of the requested mode
        Select Case Mode
            Case 1
                For PassIndex = 1 To n
                    Dividend = (PassIndex Mod 1000) * 7
                    Quotient = Dividend / Divisor
                    Accumulator = Accumulator + Quotient
                Next PassIndex
            Case 2
                For PassIndex = 1 To n
                    Dividend = (PassIndex Mod 1000) * 7
                    Quotient = Dividend \ Divisor
                    Accumulator = Accumulator + Quotient
                Next PassIndex
            Case 3
                For PassIndex = 1 To n
                    Dividend = (PassIndex Mod 1000) * 7
                    Quotient = Int(Dividend / Divisor)
                    Accumulator = Accumulator + Quotient
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G1_Divide = Accumulator

End Function

Private Function G2_DateCompare(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                           COMPARE TWO WHOLE DATES
'------------------------------------------------------------------------------
' PURPOSE
'   Group 2 (C2-2): counts the passes where two whole dates are equal,
'   compared in one of four ways
'
' WHY THIS EXISTS
'   Measures =, Int, an Abs tolerance and DateDiff for whole dates
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 d1 = d2
'       - 2 Int(d1) = Int(d2)
'       - 3 Abs(d1 - d2) < 1E-10
'       - 4 DateDiff("d", d1, d2) = 0
'
' RETURNS
'   The number of equal pairs, the same for every mode
'
' BEHAVIOR
'   Per pass: d1 = m_Base + (i Mod 1000), d2 = m_Base + (i Mod 997);
'   counts the pass when the mode finds them equal
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Base
'
' NOTES
'   Timed code: the loops are kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim FirstDate               As Date         'First date compared
    Dim SecondDate              As Date         'Second date compared
    Dim HitCount                As Long         'Passes where the dates are equal

'------------------------------------------------------------------------------
' COUNT THE EQUAL DATES
'------------------------------------------------------------------------------
    'Run the loop of the requested mode
        Select Case Mode
            Case 1
                For PassIndex = 1 To n
                    FirstDate = m_Base + (PassIndex Mod 1000)
                    SecondDate = m_Base + (PassIndex Mod 997)
                    If FirstDate = SecondDate Then HitCount = HitCount + 1
                Next PassIndex
            Case 2
                For PassIndex = 1 To n
                    FirstDate = m_Base + (PassIndex Mod 1000)
                    SecondDate = m_Base + (PassIndex Mod 997)
                    If Int(FirstDate) = Int(SecondDate) Then HitCount = HitCount + 1
                Next PassIndex
            Case 3
                For PassIndex = 1 To n
                    FirstDate = m_Base + (PassIndex Mod 1000)
                    SecondDate = m_Base + (PassIndex Mod 997)
                    If Abs(FirstDate - SecondDate) < 0.0000000001 Then HitCount = HitCount + 1
                Next PassIndex
            Case 4
                For PassIndex = 1 To n
                    FirstDate = m_Base + (PassIndex Mod 1000)
                    SecondDate = m_Base + (PassIndex Mod 997)
                    If DateDiff("d", FirstDate, SecondDate) = 0 Then HitCount = HitCount + 1
                Next PassIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count as the checksum
        G2_DateCompare = HitCount

End Function

Private Function IsLeapMod(ByVal y As Long) As Boolean

'
'------------------------------------------------------------------------------
'                          LEAP YEAR BY THE MOD RULE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns True when y is a Gregorian leap year
'
' INPUTS
'   y
'     Year
'
' RETURNS
'   True when y is divisible by 4 and either not by 100 or by 400
'
' NOTES
'   Called inside the timed loops of G3_DaysInMonth and G5_Leap: keep the
'   body as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Apply the 4 / 100 / 400 rule
        IsLeapMod = ((y Mod 4 = 0) And ((y Mod 100 <> 0) Or (y Mod 400 = 0)))

End Function

Private Function G3_DaysInMonth(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                               DAYS IN A MONTH
'------------------------------------------------------------------------------
' PURPOSE
'   Group 3 (C2-5): sums the number of days of a month computed in one of
'   three ways
'
' WHY THIS EXISTS
'   Measures the book's DateDiff of two DateSerial against Day(DateSerial)
'   and a Select Case with the leap rule
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 DateDiff of two DateSerial (book)
'       - 2 Day(DateSerial(y, m + 1, 0))
'       - 3 Select Case + Mod leap rule
'
' RETURNS
'   The sum of the day counts, the same for every mode
'
' BEHAVIOR
'   Per pass: y = 1901 + (i Mod 200), m = 1 + (i Mod 12); days of month m
'   of year y from the mode
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   IsLeapMod
'
' NOTES
'   Timed code: the loop is kept as published, including the Select Case
'   on the mode inside it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim YearNumber              As Long         'Year of the month
    Dim MonthNumber             As Long         'Month, 1 to 12
    Dim MonthDays               As Long         'Days in the month
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE DAYS
'------------------------------------------------------------------------------
    'Compute the days of one month per pass, as the mode asks
        For PassIndex = 1 To n
            YearNumber = 1901 + (PassIndex Mod 200)
            MonthNumber = 1 + (PassIndex Mod 12)
            Select Case Mode
                Case 1
                    MonthDays = DateDiff("d", DateSerial(YearNumber, MonthNumber, 1), _
                        DateSerial(YearNumber, MonthNumber + 1, 1))
                Case 2
                    MonthDays = Day(DateSerial(YearNumber, MonthNumber + 1, 0))
                Case 3
                    Select Case MonthNumber
                        Case 1, 3, 5, 7, 8, 10, 12
                            MonthDays = 31
                        Case 4, 6, 9, 11
                            MonthDays = 30
                        Case Else
                            If IsLeapMod(YearNumber) Then MonthDays = 29 Else MonthDays = 28
                    End Select
            End Select
            Accumulator = Accumulator + MonthDays
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G3_DaysInMonth = Accumulator

End Function

Private Function G4_DaysToYearEnd(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                         DAYS TO THE END OF THE YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Group 4 (C2-7): sums the days from a date to 31 December of its year,
'   computed with DateDiff or by subtraction
'
' WHY THIS EXISTS
'   Measures DateDiff("d", ...) against subtracting two dates
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     1 for DateDiff, any other value for the subtraction
'
' RETURNS
'   The sum of the day counts, the same for both modes
'
' BEHAVIOR
'   Per pass: d = m_Base + (i Mod 3650); days from d to DateSerial(Year(d),
'   12, 31)
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Base
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim CurrentDate             As Date         'Date of the pass
    Dim DaysLeft                As Long         'Days to 31 December
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE DAYS
'------------------------------------------------------------------------------
    'Count the days to the end of the year per pass, as the mode asks
        For PassIndex = 1 To n
            CurrentDate = m_Base + (PassIndex Mod 3650)
            If Mode = 1 Then
                DaysLeft = DateDiff("d", CurrentDate, DateSerial(Year(CurrentDate), 12, 31))
            Else
                DaysLeft = CLng(DateSerial(Year(CurrentDate), 12, 31) - CurrentDate)
            End If
            Accumulator = Accumulator + DaysLeft
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G4_DaysToYearEnd = Accumulator

End Function

Private Function G5_Leap(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                                  LEAP YEAR
'------------------------------------------------------------------------------
' PURPOSE
'   Group 5 (C2-8): counts the leap years among the years of the passes,
'   tested in one of four ways
'
' WHY THIS EXISTS
'   Measures the book's IsDate test against DateSerial, Day and the Mod
'   rule
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 IsDate("2/29/" & y)
'       - 2 DateSerial(y, 2, 29) <> DateSerial(y, 3, 1)
'       - 3 Day(DateSerial(y, 3, 0)) = 29
'       - 4 Mod 4 / 100 / 400 (IsLeapMod)
'
' RETURNS
'   The number of leap years found, the same for every mode
'
' BEHAVIOR
'   Per pass: y = 1901 + (i Mod 300); counts y when the mode finds it a
'   leap year
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   IsLeapMod
'
' NOTES
'   Timed code: the loop is kept as published, including the Select Case
'   on the mode inside it. Mode 1 depends on the locale's date order
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim YearNumber              As Long         'Year tested
    Dim IsLeap                  As Boolean      'True when the year is a leap year
    Dim HitCount                As Long         'Leap years found

'------------------------------------------------------------------------------
' COUNT THE LEAP YEARS
'------------------------------------------------------------------------------
    'Test one year per pass, as the mode asks
        For PassIndex = 1 To n
            YearNumber = 1901 + (PassIndex Mod 300)
            Select Case Mode
                Case 1
                    IsLeap = IsDate("2/29/" & CStr(YearNumber))
                Case 2
                    IsLeap = (DateSerial(YearNumber, 2, 29) <> DateSerial(YearNumber, 3, 1))
                Case 3
                    IsLeap = (Day(DateSerial(YearNumber, 3, 0)) = 29)
                Case 4
                    IsLeap = IsLeapMod(YearNumber)
            End Select
            If IsLeap Then HitCount = HitCount + 1
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the count as the checksum
        G5_Leap = HitCount

End Function

Private Function G6_DateKey(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                               KEY FROM A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 6 (C2-12): sums the lengths of text keys built from dates in one
'   of three ways
'
' WHY THIS EXISTS
'   Measures Format$, Replace(Format$) and CStr(CLng(d)) as date keys
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 Format$(d, "yyyy-mm-dd")
'       - 2 Replace(Format$(d, "mm_dd_yyyy"), "_", "/")
'       - 3 CStr(CLng(d))
'
' RETURNS
'   The sum of the key lengths; differs between modes (not compared)
'
' BEHAVIOR
'   Per pass: d = m_Base + (i Mod 3650); builds the key and adds its
'   length
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Base
'
' NOTES
'   Timed code: the loop is kept as published, including the Select Case
'   on the mode inside it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim CurrentDate             As Date         'Date of the pass
    Dim DateKey                 As String       'Key built from the date
    Dim Accumulator             As Double       'Running sum of key lengths, the checksum

'------------------------------------------------------------------------------
' SUM THE KEY LENGTHS
'------------------------------------------------------------------------------
    'Build one key per pass, as the mode asks
        For PassIndex = 1 To n
            CurrentDate = m_Base + (PassIndex Mod 3650)
            Select Case Mode
                Case 1
                    DateKey = Format$(CurrentDate, "yyyy-mm-dd")
                Case 2
                    DateKey = Replace(Format$(CurrentDate, "mm_dd_yyyy"), "_", "/")
                Case 3
                    DateKey = CStr(CLng(CurrentDate))
            End Select
            Accumulator = Accumulator + Len(DateKey)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G6_DateKey = Accumulator

End Function

Private Function HalfAwayDbl(ByVal x As Double, ByVal f As Double) As Double

'
'------------------------------------------------------------------------------
'                      ROUND HALF AWAY FROM ZERO, DOUBLE
'------------------------------------------------------------------------------
' PURPOSE
'   Rounds x to the step 1 / f, halves away from zero, in Double
'
' INPUTS
'   x
'     Value to round
'
'   f
'     Scale: 100 for 2 decimals, 1 for whole numbers
'
' RETURNS
'   Sgn(x) * Int(Abs(x) * f + 0.5) / f
'
' NOTES
'   Called by Facts and inside the timed loop of G7_Round: keep the body
'   as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Round the magnitude and restore the sign
        HalfAwayDbl = Sgn(x) * Int(Abs(x) * f + 0.5) / f

End Function

Private Function HalfAwayDec(ByVal x As Double, ByVal f As Double) As Double

'
'------------------------------------------------------------------------------
'                      ROUND HALF AWAY FROM ZERO, DECIMAL
'------------------------------------------------------------------------------
' PURPOSE
'   Rounds x to the step 1 / f, halves away from zero, through a Decimal
'
' INPUTS
'   x
'     Value to round
'
'   f
'     Scale: 100 for 2 decimals, 1 for whole numbers
'
' RETURNS
'   CDbl(Sgn(x) * Int(CDec(Abs(x)) * f + 0.5) / f)
'
' NOTES
'   Called by Facts and inside the timed loop of G7_Round: keep the body
'   as it is
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Round the magnitude as a Decimal and restore the sign
        HalfAwayDec = CDbl(Sgn(x) * Int(CDec(Abs(x)) * f + 0.5) / f)

End Function

Private Function G7_Round(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                            ROUND TO TWO DECIMALS
'------------------------------------------------------------------------------
' PURPOSE
'   Group 7 (C2-13): sums values rounded to 2 decimals in one of four ways
'
' WHY THIS EXISTS
'   Measures VBA Round (half to even) against WorksheetFunction.Round and
'   two half-away-from-zero functions
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 VBA Round(x, 2) (banker's)
'       - 2 WorksheetFunction.Round(x, 2)
'       - 3 half away, Double (HalfAwayDbl)
'       - 4 half away, CDec (HalfAwayDec)
'
' RETURNS
'   The sum of the rounded values; differs between modes at exact halves
'   (not compared)
'
' BEHAVIOR
'   Keeps one WorksheetFunction reference, then per pass: x = (i Mod
'   100000) / 1000, rounded as the mode asks
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   HalfAwayDbl, HalfAwayDec, Excel WorksheetFunction.Round
'
' NOTES
'   Timed code: the loop is kept as published, including the Select Case
'   on the mode inside it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long                 'Loop counter
    Dim SampleValue             As Double               'Value rounded in the pass
    Dim Accumulator             As Double               'Running sum, the checksum
    Dim SheetFunctions          As WorksheetFunction    'Excel worksheet functions

'------------------------------------------------------------------------------
' STORE REFERENCES
'------------------------------------------------------------------------------
    'Keep one reference to the worksheet functions
        Set SheetFunctions = Application.WorksheetFunction

'------------------------------------------------------------------------------
' SUM THE ROUNDED VALUES
'------------------------------------------------------------------------------
    'Round one value per pass, as the mode asks
        For PassIndex = 1 To n
            SampleValue = (PassIndex Mod 100000) / 1000#
            Select Case Mode
                Case 1
                    Accumulator = Accumulator + Round(SampleValue, 2)
                Case 2
                    Accumulator = Accumulator + SheetFunctions.Round(SampleValue, 2)
                Case 3
                    Accumulator = Accumulator + HalfAwayDbl(SampleValue, 100#)
                Case 4
                    Accumulator = Accumulator + HalfAwayDec(SampleValue, 100#)
            End Select
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G7_Round = Accumulator

End Function

Private Function G8_Pow2(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                                 POWER OF TWO
'------------------------------------------------------------------------------
' PURPOSE
'   Group 8 (C2-14): sums powers of two computed with ^ or read from a
'   table
'
' WHY THIS EXISTS
'   Measures 2 ^ e against a lookup in a table built once
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     1 for 2 ^ e, any other value for the table m_Pow2
'
' RETURNS
'   The sum of the powers, the same for both modes
'
' BEHAVIOR
'   Per pass: e = i Mod 31; adds 2 ^ e
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Pow2
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim Exponent                As Long         'Exponent of the pass, 0 to 30
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE POWERS
'------------------------------------------------------------------------------
    'Add one power of two per pass, as the mode asks
        For PassIndex = 1 To n
            Exponent = PassIndex Mod 31
            If Mode = 1 Then Accumulator = Accumulator + 2# ^ Exponent _
                Else Accumulator = Accumulator + m_Pow2(Exponent)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G8_Pow2 = Accumulator

End Function

Private Function G9_Discount(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                               DISCOUNT FACTOR
'------------------------------------------------------------------------------
' PURPOSE
'   Group 9 (C2-14): sums 1 / (1 + r) ^ t with the factor computed in one
'   of three ways
'
' WHY THIS EXISTS
'   Measures ^ against Exp(t * Log(1 + r)) and repeated multiplication
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     Variant to run
'       - 1 (1 + r) ^ t
'       - 2 Exp(t * Log(1 + r))
'       - 3 repeated multiply
'
' RETURNS
'   The sum of the discount factors; differs between modes in the last
'   bits (not compared)
'
' BEHAVIOR
'   Per pass: r = 0.03 + (i Mod 100) / 10000, t = 1 + (i Mod 30); computes
'   (1 + r) ^ t as the mode asks and adds its inverse
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: the loop is kept as published, including the Select Case
'   on the mode inside it
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim MultiplyIndex           As Long         'Current multiplication (mode 3)
    Dim Periods                 As Long         'Number of periods t
    Dim InterestRate            As Double       'Rate r
    Dim GrowthFactor            As Double       '(1 + r) ^ t
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE DISCOUNT FACTORS
'------------------------------------------------------------------------------
    'Compute one factor per pass, as the mode asks
        For PassIndex = 1 To n
            InterestRate = 0.03 + (PassIndex Mod 100) / 10000#
            Periods = 1 + (PassIndex Mod 30)
            Select Case Mode
                Case 1
                    GrowthFactor = (1# + InterestRate) ^ Periods
                Case 2
                    GrowthFactor = Exp(Periods * Log(1# + InterestRate))
                Case 3
                    GrowthFactor = 1#
                    For MultiplyIndex = 1 To Periods
                        GrowthFactor = GrowthFactor * (1# + InterestRate)
                    Next MultiplyIndex
            End Select
            Accumulator = Accumulator + 1# / GrowthFactor
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G9_Discount = Accumulator

End Function

Private Function G10_Year(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                                YEAR OF A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 10 (C2-19): sums the year of dates read with Year or DatePart
'
' WHY THIS EXISTS
'   Measures DatePart("yyyy", d) against Year(d)
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     1 for Year(d), any other value for DatePart("yyyy", d)
'
' RETURNS
'   The sum of the years, the same for both modes
'
' BEHAVIOR
'   Per pass: d = m_Base + (i Mod 3650); adds its year
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Base
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim CurrentDate             As Date         'Date of the pass
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE YEARS
'------------------------------------------------------------------------------
    'Read the year of one date per pass, as the mode asks
        For PassIndex = 1 To n
            CurrentDate = m_Base + (PassIndex Mod 3650)
            If Mode = 1 Then Accumulator = Accumulator + Year(CurrentDate) _
                Else Accumulator = Accumulator + DatePart("yyyy", CurrentDate)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G10_Year = Accumulator

End Function

Private Function G11_Weekday(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                              WEEKDAY OF A DATE
'------------------------------------------------------------------------------
' PURPOSE
'   Group 11 (C2-19): sums the weekday of dates, Monday = 1, read with
'   Weekday or DatePart
'
' WHY THIS EXISTS
'   Measures DatePart("w", d, vbMonday) against Weekday(d, vbMonday)
'
' INPUTS
'   n
'     Loop passes
'
'   Mode
'     1 for Weekday, any other value for DatePart("w", ...)
'
' RETURNS
'   The sum of the weekdays, the same for both modes
'
' BEHAVIOR
'   Per pass: d = m_Base + (i Mod 3650); adds its weekday
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   m_Base
'
' NOTES
'   Timed code: the loop is kept as published
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim PassIndex               As Long         'Loop counter
    Dim CurrentDate             As Date         'Date of the pass
    Dim Accumulator             As Double       'Running sum, the checksum

'------------------------------------------------------------------------------
' SUM THE WEEKDAYS
'------------------------------------------------------------------------------
    'Read the weekday of one date per pass, as the mode asks
        For PassIndex = 1 To n
            CurrentDate = m_Base + (PassIndex Mod 3650)
            If Mode = 1 Then Accumulator = Accumulator + Weekday(CurrentDate, vbMonday) _
                Else Accumulator = Accumulator + DatePart("w", CurrentDate, vbMonday)
        Next PassIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the sum as the checksum
        G11_Weekday = Accumulator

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
'                           MEDIAN OF THE TIMED RUNS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The median is less sensitive to one disturbed run than the mean
'
' INPUTS
'   s
'     Seconds per variant (first dimension) and run (second dimension)
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The element at position (RUNS + 1) \ 2 of the sorted runs: the median
'   for an odd RUNS
'
' BEHAVIOR
'   Copies the runs of the variant and sorts them by insertion
'
' ERROR POLICY
'   None: errors propagate to BENCH2_Run
'
' DEPENDENCIES
'   RUNS
'
' NOTES
'   Runs after the timed runs of a group, outside the timed interval.
'   Unlike M_BookBench, there is no branch for an even RUNS (RUNS is 5)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.Median"

    Dim SortedRuns(1 To RUNS)   As Double                           'Timings of the variant, sorted
    Dim RunIndex                As Long                             'Run being copied or inserted
    Dim ScanIndex               As Long                             'Position scanned during the insertion
    Dim CurrentValue            As Double                           'Timing being inserted

'------------------------------------------------------------------------------
' SORT THE RUNS
'------------------------------------------------------------------------------
    'Copy the runs of the variant
        For RunIndex = 1 To RUNS
            SortedRuns(RunIndex) = s(v, RunIndex)
        Next RunIndex
    'Sort them by insertion
        For RunIndex = 2 To RUNS
            CurrentValue = SortedRuns(RunIndex)
            ScanIndex = RunIndex - 1
            Do While ScanIndex >= 1
                If SortedRuns(ScanIndex) <= CurrentValue Then Exit Do
                SortedRuns(ScanIndex + 1) = SortedRuns(ScanIndex)
                ScanIndex = ScanIndex - 1
            Loop
            SortedRuns(ScanIndex + 1) = CurrentValue
        Next RunIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the middle value
        Median = SortedRuns((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                           FASTEST RUN OF A VARIANT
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
    Const PROC_NAME             As String = "M_BookBench2.MinOf"

    Dim RunIndex                As Long                             'Current run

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
'                           SLOWEST RUN OF A VARIANT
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
    Const PROC_NAME             As String = "M_BookBench2.MaxOf"

    Dim RunIndex                As Long                             'Current run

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
'                                OFFICE BITNESS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns "64-bit" or "32-bit" for the running Office
'
' RETURNS
'   "64-bit" when compiled with Win64, otherwise "32-bit"
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    #If Win64 Then
    'Report a 64-bit Office
        Bitness = "64-bit"
    #Else
    'Report a 32-bit Office
        Bitness = "32-bit"
    #End If

End Function

Private Function Pad(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                               PAD ON THE RIGHT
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
    'Pad with spaces and cut to the width
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                               PAD ON THE LEFT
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
'   s preceded by spaces, or cut from the left, to exactly w characters
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Pad with spaces and keep the rightmost characters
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
'     Line of the report
'
' DEPENDENCIES
'   m_Lines, which BENCH2_Run creates
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PRINT AND KEEP
'------------------------------------------------------------------------------
    'Print the line
        Debug.Print s
    'Keep it for WriteSheet
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE REPORT TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes every report line to column A of a new sheet named
'   BENCH2_hhnnss
'
' WHY THIS EXISTS
'   Keeps the results in the workbook, where they can be saved as a
'   results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Stops when there are no lines, copies the lines into a one-column
'   array, adds a sheet, writes the array in one block and sets a
'   fixed-width font and a column width of 140
'
' ERROR POLICY
'   Best-effort: errors are ignored (On Error Resume Next)
'
' DEPENDENCIES
'   m_Lines, ThisWorkbook
'
' NOTES
'   Each line is written with a leading apostrophe so Excel keeps it as
'   text
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench2.WriteSheet"

    Dim OutputSheet             As Worksheet                            'New sheet for the report
    Dim LineIndex               As Long                                 'Row of the current line
    Dim OutputLines()           As Variant                              'One column of report lines
    Dim LineText                As Variant                              'Current report line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Ignore every error: the report is also in the Immediate window
        On Error Resume Next
    'Stop when there is nothing to write
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub

'------------------------------------------------------------------------------
' COPY THE LINES
'------------------------------------------------------------------------------
    'Copy the lines into a one-column array, as text
        ReDim OutputLines(1 To m_Lines.Count, 1 To 1)
        For Each LineText In m_Lines
            LineIndex = LineIndex + 1
            OutputLines(LineIndex, 1) = "'" & LineText
        Next LineText

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add the sheet and write the lines in one block
        Set OutputSheet = ThisWorkbook.Worksheets.Add
        OutputSheet.Name = "BENCH2_" & Format$(Now, "hhnnss")
        OutputSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
    'Use a fixed-width font and a wide column
        OutputSheet.Cells.Font.Name = "Consolas"
        OutputSheet.Columns(1).ColumnWidth = 140

End Sub

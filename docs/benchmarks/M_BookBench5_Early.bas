Attribute VB_Name = "M_BookBench5_Early"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench5_Early
'------------------------------------------------------------------------------
' PURPOSE
'   Times early against late binding for Scripting.Dictionary: building a
'   dictionary of 100,000 keys and running 100,000 Exists lookups
'
' WHY THIS EXISTS
'   The early-bound half of benchmark C11 (run F of docs/RECOMMENDATIONS.md)
'   needs a reference to Microsoft Scripting Runtime, so it lives apart from
'   M_BookBench5, which must compile without that reference
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH5E_RunAll builds the key arrays, runs each of the four variants
'   once as a warm-up, then RUNS timed runs per variant in alternating
'   order, and prints the median time and checksum of each variant, and
'   whether every run gave the result of the warm-up of its pair (build:
'   variant 1; lookups: variant 3)
'
' ERROR POLICY
'   None: errors propagate to the caller
'
' DEPENDENCIES
'   Microsoft Scripting Runtime (reference), kernel32
'   QueryPerformanceCounter / QueryPerformanceFrequency, Excel Application
'
' NOTES
'   Needs a reference to "Microsoft Scripting Runtime" (VBA editor: Tools >
'   References). Without it this module does not compile: import it only
'   after adding the reference, or remove it again afterwards.
'   Run BENCH5E_RunAll (Alt+F8). Close other Excel windows first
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
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    Private Const N_KEYS    As Long = 100000    'Keys added and keys looked up per run
    Private Const RUNS      As Long = 5         'Timed runs per variant

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    Private m_Keys()    As String   'Keys added to the dictionary
    Private m_Probe()   As String   'Keys looked up, about half of them present


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINT
'
'------------------------------------------------------------------------------
'

Public Sub BENCH5E_RunAll()

'
'------------------------------------------------------------------------------
'                    TIME EARLY AND LATE BOUND DICTIONARIES
'------------------------------------------------------------------------------
' PURPOSE
'   Runs the four dictionary variants and reports their median times
'
' WHY THIS EXISTS
'   Entry point of the early-binding benchmark (Alt+F8)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   In order:
'     - fills m_Keys with N_KEYS keys and m_Probe with N_KEYS lookup keys
'     - runs each variant once, untimed, as a warm-up
'     - runs every variant RUNS times, timed with QueryPerformanceCounter,
'       in ascending order on odd runs and descending order on even runs
'     - compares every run, warm-up included, with the warm-up of variant
'       1 (build variants) or 3 (lookup variants) and keeps the first
'       difference
'     - prints, for each variant, the median in ms, the time per key in ns,
'       the checksum of its warm-up and "same" or "DIFFERENT <first
'       differing value> vs <expected>", to the Immediate window and in a
'       message box
'
' ERROR POLICY
'   None: errors propagate to the caller
'
' DEPENDENCIES
'   RunE, MedianOf, QueryPerformanceCounter, QueryPerformanceFrequency
'
' NOTES
'   The variants are:
'     1 build: early bound (As Scripting.Dictionary)
'     2 build: late bound (As Object)
'     3 lookups: early bound
'     4 lookups: late bound
'   FastestSeconds is declared but not used
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench5_Early.BENCH5E_RunAll"

    Dim KeyIndex                        As Long     'Key being generated
    Dim RunIndex                        As Long     'Timed run number
    Dim VariantIndex                    As Long     'Variant being run
    Dim OrderIndex                      As Long     'Position of the variant in this run's order
    Dim Frequency                       As Currency 'Performance counter ticks per second
    Dim StartTicks                      As Currency 'Counter before the variant
    Dim EndTicks                        As Currency 'Counter after the variant
    Dim RunSeconds(1 To 4, 1 To RUNS)   As Double   'Seconds per variant and run
    Dim Checksums(1 To 4)               As Double   'Warm-up result of each variant
    Dim RunCheck                        As Double   'Result of the current timed run
    Dim ExpectedCheck                   As Double   'Result the current run must match
    Dim IsDifferent(1 To 4)             As Boolean  'True once a variant differed
    Dim FirstBadValue(1 To 4)           As Double   'First differing result per variant
    Dim MedianSeconds                   As Double   'Median seconds of one variant
    Dim FastestSeconds                  As Double   'Not used
    Dim VariantLabels                   As Variant  'Label of each variant, index 1 to 4
    Dim LineText                        As String   'One report line
    Dim ReportText                      As String   'Whole report

'------------------------------------------------------------------------------
' BUILD KEYS
'------------------------------------------------------------------------------
    'Generate the keys to add and the keys to look up
        ReDim m_Keys(1 To N_KEYS)
        ReDim m_Probe(1 To N_KEYS)
        For KeyIndex = 1 To N_KEYS
            m_Keys(KeyIndex) = "K" & Format$(KeyIndex, "000000")
            m_Probe(KeyIndex) = "K" & Format$((KeyIndex * 7) Mod 200000, "000000")
        Next KeyIndex
    'Name the variants
        VariantLabels = Array(vbNullString, "build: early bound (As Scripting.Dictionary)", _
            "build: late bound (As Object)", _
            "lookups: early bound", "lookups: late bound")

'------------------------------------------------------------------------------
' WARM UP
'------------------------------------------------------------------------------
    'Read the counter frequency
        QueryPerformanceFrequency Frequency
    'Run every variant once untimed
        For VariantIndex = 1 To 4
            Checksums(VariantIndex) = RunE(VariantIndex)
        Next VariantIndex
    'The late-bound warm-up of each pair must give the early-bound result
        For VariantIndex = 2 To 4 Step 2
            If Checksums(VariantIndex) <> Checksums(VariantIndex - 1) Then
                IsDifferent(VariantIndex) = True
                FirstBadValue(VariantIndex) = Checksums(VariantIndex)
            End If
        Next VariantIndex

'------------------------------------------------------------------------------
' TIME VARIANTS
'------------------------------------------------------------------------------
    'Time every variant, alternating the order between runs
        For RunIndex = 1 To RUNS
            For OrderIndex = 1 To 4
                If RunIndex Mod 2 = 1 Then VariantIndex = OrderIndex Else VariantIndex = 5 - OrderIndex
                QueryPerformanceCounter StartTicks
                RunCheck = RunE(VariantIndex)
                QueryPerformanceCounter EndTicks
                RunSeconds(VariantIndex, RunIndex) = (EndTicks - StartTicks) / Frequency
                'Every timed run is checked; the first difference is kept
                If VariantIndex <= 2 Then ExpectedCheck = Checksums(1) Else ExpectedCheck = Checksums(3)
                If RunCheck <> ExpectedCheck And Not IsDifferent(VariantIndex) Then
                    IsDifferent(VariantIndex) = True
                    FirstBadValue(VariantIndex) = RunCheck
                End If
            Next OrderIndex
        Next RunIndex

'------------------------------------------------------------------------------
' REPORT RESULTS
'------------------------------------------------------------------------------
    'Start the report with the run header
        ReportText = "M_BookBench5_Early  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbLf & _
            "Excel " & Application.Version & " build " & Application.Build & vbLf & _
            "C11 Scripting.Dictionary, 100,000 keys (build) and 100,000 Exists (lookups)" & vbLf
    'Add one line per variant: median, time per key, checksum and check
        For VariantIndex = 1 To 4
            MedianSeconds = MedianOf(RunSeconds, VariantIndex)
            If VariantIndex <= 2 Then ExpectedCheck = Checksums(1) Else ExpectedCheck = Checksums(3)
            LineText = "    " & Left$(VariantLabels(VariantIndex) & Space$(48), 48) & _
                Right$(Space$(11) & Format$(MedianSeconds * 1000, "0.000"), 11) & _
                " ms" & Right$(Space$(10) & _
                Format$(MedianSeconds / N_KEYS * 1000000000#, "0.0"), 10) & _
                " ns/op  checksum " & Checksums(VariantIndex) & "  " & _
                IIf(IsDifferent(VariantIndex), "DIFFERENT " & FirstBadValue(VariantIndex) & _
                " vs " & ExpectedCheck, "same")
            ReportText = ReportText & LineText & vbLf
        Next VariantIndex
    'Show the report
        Debug.Print ReportText
        MsgBox ReportText, vbInformation, "M_BookBench5_Early"

End Sub

'
'------------------------------------------------------------------------------
'
'                                   HELPERS
'
'------------------------------------------------------------------------------
'

Private Function RunE(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          RUN ONE DICTIONARY VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Runs one variant of the dictionary workload
'
' WHY THIS EXISTS
'   This is the code that BENCH5E_RunAll times
'
' INPUTS
'   Mode
'     1 build early bound, 2 build late bound, 3 lookups early bound,
'     4 lookups late bound
'
' RETURNS
'   Modes 1 and 2: the number of keys in the dictionary (N_KEYS).
'   Modes 3 and 4: the number of probe keys found. Any other mode: 0
'
' BEHAVIOR
'   Builds a new dictionary from m_Keys, early bound (New
'   Scripting.Dictionary) for modes 1 and 3, late bound (CreateObject) for
'   modes 2 and 4. Modes 1 and 2 return there; modes 3 and 4 then look up
'   every key of m_Probe with Exists and count the hits
'
' ERROR POLICY
'   None: errors propagate to the caller
'
' DEPENDENCIES
'   Microsoft Scripting Runtime, m_Keys, m_Probe
'
' NOTES
'   The lookup modes include the time to build the dictionary
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim KeyIndex    As Long                 'Key being added or looked up
    Dim HitCount    As Long                 'Probe keys found
    Dim EarlyDict   As Scripting.Dictionary 'Early-bound dictionary
    Dim LateDict    As Object               'Late-bound dictionary

'------------------------------------------------------------------------------
' RUN VARIANT
'------------------------------------------------------------------------------
    'Build, then optionally look up, with the binding the mode asks for
        Select Case Mode
            Case 1, 3
                Set EarlyDict = New Scripting.Dictionary
                For KeyIndex = 1 To N_KEYS
                    EarlyDict.Add m_Keys(KeyIndex), KeyIndex
                Next KeyIndex
                If Mode = 1 Then RunE = EarlyDict.Count: Exit Function
                For KeyIndex = 1 To N_KEYS
                    If EarlyDict.Exists(m_Probe(KeyIndex)) Then HitCount = HitCount + 1
                Next KeyIndex
            Case 2, 4
                Set LateDict = CreateObject("Scripting.Dictionary")
                For KeyIndex = 1 To N_KEYS
                    LateDict.Add m_Keys(KeyIndex), KeyIndex
                Next KeyIndex
                If Mode = 2 Then RunE = LateDict.Count: Exit Function
                For KeyIndex = 1 To N_KEYS
                    If LateDict.Exists(m_Probe(KeyIndex)) Then HitCount = HitCount + 1
                Next KeyIndex
        End Select

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the number of probe keys found
        RunE = HitCount

End Function

Private Function MedianOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                        TAKE THE MEDIAN OF ONE VARIANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The median of the timed runs is the figure the benchmark reports
'
' INPUTS
'   s
'     Timings, indexed (variant, run)
'
'   v
'     Variant whose timings are used
'
' RETURNS
'   The middle value of the sorted timings
'
' BEHAVIOR
'   Copies the variant's timings, sorts the copy (exchange sort) and
'   returns element (RUNS + 1) \ 2
'
' ERROR POLICY
'   None: errors propagate to the caller
'
' DEPENDENCIES
'   RUNS
'
' NOTES
'   With RUNS odd (5) this is the true median; it is not called inside a
'   timed section
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench5_Early.MedianOf"

    Dim SortedTimes(1 To RUNS)  As Double   'Copy of the timings, sorted in place
    Dim OuterIndex              As Long     'Position being filled
    Dim InnerIndex              As Long     'Position compared with it
    Dim SwapValue               As Double   'Temporary for the exchange

'------------------------------------------------------------------------------
' COPY TIMINGS
'------------------------------------------------------------------------------
    'Copy the timings of the variant
        For OuterIndex = 1 To RUNS
            SortedTimes(OuterIndex) = s(v, OuterIndex)
        Next OuterIndex

'------------------------------------------------------------------------------
' SORT TIMINGS
'------------------------------------------------------------------------------
    'Sort the copy in ascending order
        For OuterIndex = 1 To RUNS - 1
            For InnerIndex = OuterIndex + 1 To RUNS
                If SortedTimes(InnerIndex) < SortedTimes(OuterIndex) Then
                    SwapValue = SortedTimes(OuterIndex)
                    SortedTimes(OuterIndex) = SortedTimes(InnerIndex)
                    SortedTimes(InnerIndex) = SwapValue
                End If
            Next InnerIndex
        Next OuterIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the middle element
        MedianOf = SortedTimes((RUNS + 1) \ 2)

End Function

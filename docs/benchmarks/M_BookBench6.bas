Attribute VB_Name = "M_BookBench6"

Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench6
'------------------------------------------------------------------------------
' PURPOSE
'   Windows API calls from chapter 15 of the "VB6 tricks" review,
'   rewritten for 64-bit Office and measured against plain VBA
'
' WHY THIS EXISTS
'   Checks the book's API advice (call cost, CopyMemory, waiting for a
'   process) on 64-bit Office. The published results are run G in
'   docs/RECOMMENDATIONS.md
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Import into an empty macro-enabled workbook, save it first, then run
'   BENCH6_RunAll (Alt+F8). It:
'     - checks that no other Excel or GitHub runner job is busy
'     - prints a FACTS section
'     - times every group (1 warm-up + 5 measured runs, order alternated)
'     - writes everything to the Immediate window and a new sheet
'   BENCH6_RunAllForce skips the busy check
'
' ERROR POLICY
'   BENCH6_Run writes any error to the report, restores the Excel settings
'   and still writes the sheet. The pre-flight helpers return -1 when WMI
'   cannot be queried
'
' DEPENDENCIES
'   Excel object model; kernel32 (see the declarations); WScript.Shell;
'   WMI for the pre-flight check; the ComSpec environment variable
'
' NOTES
'   The last group starts "cmd /c exit 3" 54 times (3 per run, 6 runs,
'   3 variants) in a hidden window
'   Every declaration has a VBA7 (PtrSafe, LongPtr) and a legacy form
'   The statements inside each variant are the code whose timings are
'   published: change their layout only
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' WINDOWS API TYPES AND DECLARATIONS
'------------------------------------------------------------------------------
    #If VBA7 Then
        'Window and handle settings for CreateProcessW
        Private Type STARTUPINFOW
            cb                  As Long     'Size of this structure in bytes
            lpReserved          As LongPtr  'Reserved, 0
            lpDesktop           As LongPtr  'Desktop name, 0 for the default
            lpTitle             As LongPtr  'Console window title
            dwX                 As Long     'Window left
            dwY                 As Long     'Window top
            dwXSize             As Long     'Window width
            dwYSize             As Long     'Window height
            dwXCountChars       As Long     'Console buffer width
            dwYCountChars       As Long     'Console buffer height
            dwFillAttribute     As Long     'Console colors
            dwFlags             As Long     'Which members are used
            wShowWindow         As Integer  'Show state of the window
            cbReserved2         As Integer  'Reserved, 0
            lpReserved2         As LongPtr  'Reserved, 0
            hStdInput           As LongPtr  'Standard input handle
            hStdOutput          As LongPtr  'Standard output handle
            hStdError           As LongPtr  'Standard error handle
        End Type
        'Handles and ids of a process started by CreateProcessW
        Private Type PROCESS_INFORMATION
            hProcess            As LongPtr  'Process handle, to wait on and close
            hThread             As LongPtr  'Main thread handle, to close
            dwProcessId         As Long     'Process id
            dwThreadId          As Long     'Main thread id
        End Type
        'Starts a process and returns its handles
        Private Declare PtrSafe Function CreateProcessW Lib "kernel32" ( _
            ByVal lpApplicationName As LongPtr, _
            ByVal lpCommandLine As LongPtr, _
            ByVal lpProcessAttributes As LongPtr, _
            ByVal lpThreadAttributes As LongPtr, _
            ByVal bInheritHandles As Long, _
            ByVal dwCreationFlags As Long, _
            ByVal lpEnvironment As LongPtr, _
            ByVal lpCurrentDirectory As LongPtr, _
            ByRef lpStartupInfo As STARTUPINFOW, _
            ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
        'High-resolution counter, read before and after each timed call
        Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        'Counter ticks per second
        Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        #If Win64 Then
            'The same counter read into a LongLong (group 1)
            Private Declare PtrSafe Function QpcLL Lib "kernel32" Alias "QueryPerformanceCounter" ( _
                ByRef lpCount As LongLong) As Long
        #End If
        'Copies a block of memory; the blocks may overlap
        Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
            ByRef Destination As Any, _
            ByRef Source As Any, _
            ByVal Length As LongPtr)
        'Id of the current process: a trivial call (group 1)
        Private Declare PtrSafe Function GetCurrentProcessId Lib "kernel32" () As Long
        'Waits until a process ends or the timeout passes
        Private Declare PtrSafe Function WaitForSingleObject Lib "kernel32" ( _
            ByVal hHandle As LongPtr, _
            ByVal dwMilliseconds As Long) As Long
        'Exit code of a process, STILL_ACTIVE while it runs
        Private Declare PtrSafe Function GetExitCodeProcess Lib "kernel32" ( _
            ByVal hProcess As LongPtr, _
            ByRef lpExitCode As Long) As Long
        'Closes a process or thread handle
        Private Declare PtrSafe Function CloseHandle Lib "kernel32" ( _
            ByVal hObject As LongPtr) As Long
        'Suspends the thread for a number of milliseconds
        Private Declare PtrSafe Sub Sleep Lib "kernel32" ( _
            ByVal dwMilliseconds As Long)
        'Attributes of a file, -1 on failure (FACTS)
        Private Declare PtrSafe Function GetFileAttributesW Lib "kernel32" ( _
            ByVal lpFileName As LongPtr) As Long
        'Path of the system folder (FACTS)
        Private Declare PtrSafe Function GetSystemDirectoryW Lib "kernel32" ( _
            ByVal lpBuffer As LongPtr, _
            ByVal uSize As Long) As Long
        'Loads a DLL (IsProcedureAvailable)
        Private Declare PtrSafe Function LoadLibraryW Lib "kernel32" ( _
            ByVal lpLibFileName As LongPtr) As LongPtr
        'Address of a DLL function, 0 when missing (IsProcedureAvailable)
        Private Declare PtrSafe Function GetProcAddress Lib "kernel32" ( _
            ByVal hModule As LongPtr, _
            ByVal lpProcName As String) As LongPtr
        'Releases a loaded DLL (IsProcedureAvailable)
        Private Declare PtrSafe Function FreeLibrary Lib "kernel32" ( _
            ByVal hLibModule As LongPtr) As Long
    #Else
        'Window and handle settings for CreateProcessW
        Private Type STARTUPINFOW
            cb                  As Long     'Size of this structure in bytes
            lpReserved          As Long     'Reserved, 0
            lpDesktop           As Long     'Desktop name, 0 for the default
            lpTitle             As Long     'Console window title
            dwX                 As Long     'Window left
            dwY                 As Long     'Window top
            dwXSize             As Long     'Window width
            dwYSize             As Long     'Window height
            dwXCountChars       As Long     'Console buffer width
            dwYCountChars       As Long     'Console buffer height
            dwFillAttribute     As Long     'Console colors
            dwFlags             As Long     'Which members are used
            wShowWindow         As Integer  'Show state of the window
            cbReserved2         As Integer  'Reserved, 0
            lpReserved2         As Long     'Reserved, 0
            hStdInput           As Long     'Standard input handle
            hStdOutput          As Long     'Standard output handle
            hStdError           As Long     'Standard error handle
        End Type
        'Handles and ids of a process started by CreateProcessW
        Private Type PROCESS_INFORMATION
            hProcess            As Long     'Process handle, to wait on and close
            hThread             As Long     'Main thread handle, to close
            dwProcessId         As Long     'Process id
            dwThreadId          As Long     'Main thread id
        End Type
        'Starts a process and returns its handles
        Private Declare Function CreateProcessW Lib "kernel32" ( _
            ByVal lpApplicationName As Long, _
            ByVal lpCommandLine As Long, _
            ByVal lpProcessAttributes As Long, _
            ByVal lpThreadAttributes As Long, _
            ByVal bInheritHandles As Long, _
            ByVal dwCreationFlags As Long, _
            ByVal lpEnvironment As Long, _
            ByVal lpCurrentDirectory As Long, _
            ByRef lpStartupInfo As STARTUPINFOW, _
            ByRef lpProcessInformation As PROCESS_INFORMATION) As Long
        'High-resolution counter, read before and after each timed call
        Private Declare Function QueryPerformanceCounter Lib "kernel32" ( _
            ByRef lpCount As Currency) As Long
        'Counter ticks per second
        Private Declare Function QueryPerformanceFrequency Lib "kernel32" ( _
            ByRef lpFrequency As Currency) As Long
        'Copies a block of memory; the blocks may overlap
        Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
            ByRef Destination As Any, _
            ByRef Source As Any, _
            ByVal Length As Long)
        'Id of the current process: a trivial call (group 1)
        Private Declare Function GetCurrentProcessId Lib "kernel32" () As Long
        'Waits until a process ends or the timeout passes
        Private Declare Function WaitForSingleObject Lib "kernel32" ( _
            ByVal hHandle As Long, _
            ByVal dwMilliseconds As Long) As Long
        'Exit code of a process, STILL_ACTIVE while it runs
        Private Declare Function GetExitCodeProcess Lib "kernel32" ( _
            ByVal hProcess As Long, _
            ByRef lpExitCode As Long) As Long
        'Closes a process or thread handle
        Private Declare Function CloseHandle Lib "kernel32" ( _
            ByVal hObject As Long) As Long
        'Suspends the thread for a number of milliseconds
        Private Declare Sub Sleep Lib "kernel32" ( _
            ByVal dwMilliseconds As Long)
        'Attributes of a file, -1 on failure (FACTS)
        Private Declare Function GetFileAttributesW Lib "kernel32" ( _
            ByVal lpFileName As Long) As Long
        'Path of the system folder (FACTS)
        Private Declare Function GetSystemDirectoryW Lib "kernel32" ( _
            ByVal lpBuffer As Long, _
            ByVal uSize As Long) As Long
        'Loads a DLL (IsProcedureAvailable)
        Private Declare Function LoadLibraryW Lib "kernel32" ( _
            ByVal lpLibFileName As Long) As Long
        'Address of a DLL function, 0 when missing (IsProcedureAvailable)
        Private Declare Function GetProcAddress Lib "kernel32" ( _
            ByVal hModule As Long, _
            ByVal lpProcName As String) As Long
        'Releases a loaded DLL (IsProcedureAvailable)
        Private Declare Function FreeLibrary Lib "kernel32" ( _
            ByVal hLibModule As Long) As Long
    #End If

'------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'------------------------------------------------------------------------------
    'Bytes in a pointer, such as a string descriptor (group 5)
    #If Win64 Then
        Private Const PTR_SIZE  As Long = 8     'Pointer size, 64-bit
    #Else
        Private Const PTR_SIZE  As Long = 4     'Pointer size, 32-bit
    #End If

    'Win32 values
    Private Const WAIT_TIMEOUT      As Long = 258           'WaitForSingleObject: timeout passed
    Private Const STILL_ACTIVE      As Long = &H103         'GetExitCodeProcess: process still runs
    Private Const CREATE_NO_WINDOW  As Long = &H8000000     'CreateProcessW: no console window

    'Benchmark shape
    Private Const RUNS          As Long = 5     'Measured runs per variant, after one warm-up
    Private Const GROUPS        As Long = 6     'Benchmark groups
    Private Const MAX_VARIANTS  As Long = 4     'Most variants in one group

'------------------------------------------------------------------------------
' PRIVATE STATE
'------------------------------------------------------------------------------
    'Group table, filled by DefineGroup
    Private m_Name(1 To GROUPS)                     As String   'Group title
    Private m_N(1 To GROUPS)                        As Long     'Size parameter passed to the group
    Private m_Ops(1 To GROUPS)                      As Double   'Operations per run, for ns/op
    Private m_Count(1 To GROUPS)                    As Long     'Variants in the group
    Private m_Compare(1 To GROUPS)                  As Boolean  'True when all variants must agree
    Private m_Label(1 To GROUPS, 1 To MAX_VARIANTS) As String   'Variant labels

    'Test data, built once by Setup
    Private m_Src()             As Double       'G2: 1,000,000 Doubles to copy
    Private m_Big()             As Double       'G3: 2,000,000 Doubles, half copied
    Private m_Base()            As Double       'G4: 100,000 sorted Doubles
    Private m_Cmd               As String       'G6: command line, ComSpec /c exit 3
    Private m_Lines             As Collection   'Report lines, written to the sheet at the end


'
'------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'------------------------------------------------------------------------------
'

Public Sub BENCH6_RunAll()

'
'------------------------------------------------------------------------------
'                        RUN THE CHAPTER 15 BENCHMARKS
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every chapter 15 benchmark group after the pre-flight busy check
'
' WHY THIS EXISTS
'   Entry point for Alt+F8, which lists only macros without arguments
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH6_Run with Force = False: the run stops when another Excel,
'   a GitHub runner job or a busy CPU is found
'
' ERROR POLICY
'   None here; BENCH6_Run reports its own errors
'
' DEPENDENCIES
'   BENCH6_Run
'
' NOTES
'   Save the workbook first. The report goes to the Immediate window and
'   to a new sheet
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN
'------------------------------------------------------------------------------
    'Run with the busy check
        BENCH6_Run False

End Sub

Public Sub BENCH6_RunAllForce()

'
'------------------------------------------------------------------------------
'             RUN THE CHAPTER 15 BENCHMARKS WITHOUT THE BUSY CHECK
'------------------------------------------------------------------------------
' PURPOSE
'   Runs every chapter 15 benchmark group even when the machine is busy
'
' WHY THIS EXISTS
'   Lets a run go ahead when the pre-flight check refuses it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls BENCH6_Run with Force = True; a busy machine is reported, and the
'   report warns that the results may be noisy
'
' ERROR POLICY
'   None here; BENCH6_Run reports its own errors
'
' DEPENDENCIES
'   BENCH6_Run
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
        BENCH6_Run True

End Sub

Private Sub BENCH6_Run(ByVal Force As Boolean)

'
'------------------------------------------------------------------------------
'                         TIME EVERY GROUP AND REPORT
'------------------------------------------------------------------------------
' PURPOSE
'   Times every variant of every group and writes the report
'
' WHY THIS EXISTS
'   One harness shared by both entry points, so every group is timed the
'   same way
'
' INPUTS
'   Force
'     True runs even when the pre-flight check finds the machine busy
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - saves ScreenUpdating, EnableEvents and Calculation
'   - prints the run header and runs the pre-flight check; stops there
'     when the machine is busy and Force is False
'   - turns screen updating, events and automatic calculation off
'   - builds the data (Setup) and prints the facts (Facts)
'   - per group: one warm-up call of every variant, then RUNS measured
'     calls each, the variant order reversed on every other run; each
'     call is timed with QueryPerformanceCounter
'   - prints per variant the median, ns/op, the ratio to the fastest
'     median, the spread and the checksum verdict
'   - every run, warm-up included, is checked; the first difference is
'     kept (see NOTES)
'   - restores the settings and writes the report to a new sheet
'
' ERROR POLICY
'   Any error is written to the report; the settings are then restored
'   and the sheet is still written. Nothing is raised to the caller
'
' DEPENDENCIES
'   Preflight, Setup, Facts, RunCase, Median, MinOf, MaxOf, Pad, PadL,
'   Say, Bitness, WriteSheet; QueryPerformanceCounter,
'   QueryPerformanceFrequency
'
' NOTES
'   Every run, warm-up included, is compared with the warm-up of variant 1
'   (groups marked "compare") or with the variant's own warm-up (the other
'   groups, printed as UNSTABLE); the first difference is kept. The
'   published run used the earlier check of the last run only: see
'   "Result checks" in docs/RECOMMENDATIONS.md
'
'   The timed region is only the RunCase call between the two counter
'   reads. Checksums keeps the warm-up result of each variant
'   spread % = (slowest - fastest run) / median; above 20 the group is
'   noisy and should be rerun
'
' UPDATED
'   2026-12-07
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.BENCH6_Run"

    Dim SavedScreenUpdating     As Boolean      'ScreenUpdating on entry
    Dim SavedEnableEvents       As Boolean      'EnableEvents on entry
    Dim SavedCalculation        As Long         'Calculation mode on entry
    Dim GroupNo                 As Long         'Group being timed
    Dim VariantNo               As Long         'Variant being timed or reported
    Dim RunNo                   As Long         'Measured run
    Dim OrderNo                 As Long         'Position in the run order
    Dim TickRate                As Currency     'Counter ticks per second
    Dim StartTick               As Currency     'Counter before the timed call
    Dim EndTick                 As Currency     'Counter after the timed call
    Dim RunSecs()               As Double       'Seconds per variant and run
    Dim Checksums()             As Double       'Warm-up checksum per variant
    Dim RunCheck                As Double       'Checksum of the current timed run
    Dim ExpectedCheck           As Double       'Checksum the current run must match
    Dim IsDifferent()           As Boolean      'True once a variant differed
    Dim FirstBadValue()         As Double       'First differing checksum per variant
    Dim MedianSecs()            As Double       'Median seconds per variant
    Dim FastestSecs             As Double       'Smallest median of the group
    Dim SpreadPct               As Double       'Run-to-run spread of a variant, percent
    Dim ReportLine              As String       'One report line
    Dim Verdict                 As String       'Checksum verdict of a variant

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Remember the Excel settings to restore at the end
        SavedScreenUpdating = Application.ScreenUpdating
        SavedEnableEvents = Application.EnableEvents
        SavedCalculation = Application.Calculation
    'Report any error and still restore the settings
        On Error GoTo Fail

'------------------------------------------------------------------------------
' PRINT THE RUN HEADER
'------------------------------------------------------------------------------
    'Start a new report
        Set m_Lines = New Collection
    'Name the module, the Excel build, the bitness and the system
        Say "M_BookBench6  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
        Say "Excel " & Application.Version & " build " & Application.Build & _
            "  " & Bitness() & "  " & Application.OperatingSystem
    'Stop when the machine is busy, unless forced
        If Not Preflight(Force) Then GoTo Finish

'------------------------------------------------------------------------------
' PREPARE EXCEL AND THE DATA
'------------------------------------------------------------------------------
    'Keep screen, events and recalculation out of the timings
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    'Build the data and the group table, then print the facts
        Setup
        Facts
    'Read the counter frequency once
        QueryPerformanceFrequency TickRate

'------------------------------------------------------------------------------
' TIME AND REPORT EVERY GROUP
'------------------------------------------------------------------------------
    'Time each group, then print one line per variant
        For GroupNo = 1 To GROUPS
            ReDim RunSecs(1 To m_Count(GroupNo), 1 To RUNS)
            ReDim Checksums(1 To m_Count(GroupNo))
            ReDim IsDifferent(1 To m_Count(GroupNo))
            ReDim FirstBadValue(1 To m_Count(GroupNo))
            ReDim MedianSecs(1 To m_Count(GroupNo))
            'Warm-up call of every variant
            For VariantNo = 1 To m_Count(GroupNo)
                Checksums(VariantNo) = RunCase(GroupNo, VariantNo)
            Next VariantNo
            'The warm-up of each variant is compared with that of variant 1
            If m_Compare(GroupNo) Then
                For VariantNo = 2 To m_Count(GroupNo)
                    If Checksums(VariantNo) <> Checksums(1) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = Checksums(VariantNo)
                    End If
                Next VariantNo
            End If
            'Measured calls, the variant order reversed on every other run
            For RunNo = 1 To RUNS
                For OrderNo = 1 To m_Count(GroupNo)
                    If RunNo Mod 2 = 1 Then VariantNo = OrderNo Else _
                        VariantNo = m_Count(GroupNo) + 1 - OrderNo
                    QueryPerformanceCounter StartTick
                    RunCheck = RunCase(GroupNo, VariantNo)
                    QueryPerformanceCounter EndTick
                    RunSecs(VariantNo, RunNo) = (EndTick - StartTick) / TickRate
                    'Every timed run is checked; the first difference is kept
                    If m_Compare(GroupNo) Then ExpectedCheck = Checksums(1) Else ExpectedCheck = Checksums(VariantNo)
                    If RunCheck <> ExpectedCheck And Not IsDifferent(VariantNo) Then
                        IsDifferent(VariantNo) = True
                        FirstBadValue(VariantNo) = RunCheck
                    End If
                Next OrderNo
            Next RunNo

            'Median of each variant and the fastest median
            FastestSecs = 0
            For VariantNo = 1 To m_Count(GroupNo)
                MedianSecs(VariantNo) = Median(RunSecs, VariantNo)
                If FastestSecs = 0 Or MedianSecs(VariantNo) < FastestSecs Then _
                    FastestSecs = MedianSecs(VariantNo)
            Next VariantNo

            'Group title, column heads, then one line per variant
            Say ""
            Say "G" & GroupNo & "  " & m_Name(GroupNo) & "  (n=" & _
                Format$(m_N(GroupNo), "#,##0") & ")"
            Say "    " & Pad("variant", 44) & PadL("median ms", 11) & PadL("ns/op", 13) & _
                PadL("x fastest", 11) & PadL("spread %", 10) & "  result"
            For VariantNo = 1 To m_Count(GroupNo)
                SpreadPct = (MaxOf(RunSecs, VariantNo) - MinOf(RunSecs, VariantNo)) / _
                    MedianSecs(VariantNo) * 100
                If m_Compare(GroupNo) Then
                    If IsDifferent(VariantNo) Then Verdict = "DIFFERENT " & FirstBadValue(VariantNo) & " vs " & Checksums(1) Else _
                        Verdict = "same"
                ElseIf IsDifferent(VariantNo) Then
                    Verdict = "UNSTABLE " & FirstBadValue(VariantNo) & " vs " & Checksums(VariantNo)
                Else
                    Verdict = "checksum " & Checksums(VariantNo)
                End If
                ReportLine = "    " & Pad(m_Label(GroupNo, VariantNo), 44) & _
                    PadL(Format$(MedianSecs(VariantNo) * 1000, "0.000"), 11) & _
                    PadL(Format$(MedianSecs(VariantNo) / m_Ops(GroupNo) * 1000000000#, "0.0"), 13) & _
                    PadL(Format$(MedianSecs(VariantNo) / FastestSecs, "0.00"), 11) & _
                    PadL(Format$(SpreadPct, "0"), 10) & "  " & Verdict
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
    'Restore the Excel settings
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
    'Write the error to the report
        Say "ERROR " & Err.Number & ": " & Err.Description
    'Restore the settings and write the sheet
        Resume Finish

End Sub

'
'------------------------------------------------------------------------------
'
'                         FACTS: BEHAVIOUR, NOT TIMING
'
'------------------------------------------------------------------------------
'

Private Function IsProcedureAvailable( _
    ByVal ProcedureName As String, _
    ByVal DllName As String) As Boolean
'
'------------------------------------------------------------------------------
'                    TELL WHETHER A DLL EXPORTS A FUNCTION
'------------------------------------------------------------------------------
' PURPOSE
'   Tells whether a DLL can be loaded and exports a function of a name
'
' WHY THIS EXISTS
'   The book's way to check that an API function exists (p.289), shown
'   in the FACTS section
'
' INPUTS
'   ProcedureName
'     Exported function name, for example GetTickCount64
'
'   DllName
'     DLL to load, for example kernel32
'
' RETURNS
'   True when the DLL loads and GetProcAddress finds the function
'
' DEPENDENCIES
'   LoadLibraryW, GetProcAddress, FreeLibrary
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    #If VBA7 Then
        Dim ModuleHandle        As LongPtr  'Handle of the loaded DLL
        Dim FunctionAddress     As LongPtr  'Address of the function, 0 if missing
    #Else
        Dim ModuleHandle        As Long     'Handle of the loaded DLL
        Dim FunctionAddress     As Long     'Address of the function, 0 if missing
    #End If

'------------------------------------------------------------------------------
' LOOK UP THE FUNCTION
'------------------------------------------------------------------------------
    'Load the DLL, look the name up, then release the DLL
        ModuleHandle = LoadLibraryW(StrPtr(DllName))
        If ModuleHandle <> 0 Then
            FunctionAddress = GetProcAddress(ModuleHandle, ProcedureName)
            FreeLibrary ModuleHandle
        End If
    'Found when the address is not 0
        IsProcedureAvailable = (FunctionAddress <> 0)

End Function

Private Sub Facts()

'
'------------------------------------------------------------------------------
'                          PRINT THE BEHAVIOUR FACTS
'------------------------------------------------------------------------------
' PURPOSE
'   Prints how a few API calls behave, as opposed to how long they take
'
' WHY THIS EXISTS
'   Checks claims of the book (pages 288, 289 and 308) that are not about
'   speed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Prints, in order:
'     - Err.LastDllError after GetFileAttributesW fails on a missing file
'     - the length GetSystemDirectoryW returns against the text it writes
'     - IsProcedureAvailable for an existing and a missing function
'     - CopyMemory with a zero length, then with 3 Doubles
'     - the pointer size used for string descriptors
'
' ERROR POLICY
'   None; errors reach BENCH6_Run, which reports them
'
' DEPENDENCIES
'   GetFileAttributesW, GetSystemDirectoryW, CopyMemory,
'   IsProcedureAvailable, Say
'
' NOTES
'   The book says a zero-length CopyMemory crashes
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.Facts"

    Dim AttrResult              As Long     'GetFileAttributesW result
    Dim DllError                As Long     'Err.LastDllError right after the call
    Dim PathBuffer              As String   'Buffer for GetSystemDirectoryW
    Dim PathLength              As Long     'Length GetSystemDirectoryW returns
    Dim SystemFolder            As String   'System folder path
    Dim SourceValues(1 To 3)    As Double   'CopyMemory source
    Dim TargetValues(1 To 3)    As Double   'CopyMemory destination

'------------------------------------------------------------------------------
' PRINT THE FACTS
'------------------------------------------------------------------------------
    'Open the FACTS section
        Say ""
        Say "FACTS"
    'p.288: Err.LastDllError after a failing call
        AttrResult = GetFileAttributesW(StrPtr("Z:\no\such\file.xyz"))
        DllError = Err.LastDllError
        Say "  GetFileAttributesW on a missing file: result " & AttrResult & _
            " (-1 = failure);  Err.LastDllError = " & DllError & _
            "  (2 = file not found, 3 = path not found)"
    'p.288: use the length the API returns
        PathBuffer = String$(260, vbNullChar)
        PathLength = GetSystemDirectoryW(StrPtr(PathBuffer), Len(PathBuffer))
        If PathLength > 0 And PathLength < Len(PathBuffer) Then _
            SystemFolder = Left$(PathBuffer, PathLength)
        Say "  GetSystemDirectoryW: returned length " & PathLength & _
            " = Len(result) " & Len(SystemFolder) & _
            ";  same folder as Environ$(""windir"") & ""\System32"": " & _
            (StrComp(SystemFolder, Environ$("windir") & "\System32", vbTextCompare) = 0)
    'p.289: is an API function available
        Say "  IsProcedureAvailable(""GetTickCount64"", ""kernel32""): " & _
            IsProcedureAvailable("GetTickCount64", "kernel32") & _
            ";  (""NoSuchFunction"", ""kernel32""): " & _
            IsProcedureAvailable("NoSuchFunction", "kernel32")
    'p.308: CopyMemory with a zero length (the book says it crashes)
        SourceValues(1) = 1
        SourceValues(2) = 2
        SourceValues(3) = 3
        CopyMemory TargetValues(1), SourceValues(1), 0
        Say "  CopyMemory with Length = 0: returned normally, destination unchanged = " & _
            (TargetValues(1) = 0)
    'Then a copy of 3 Doubles
        CopyMemory TargetValues(1), SourceValues(1), 3 * LenB(SourceValues(1))
        Say "  CopyMemory of 3 Doubles (3 * LenB = " & 3 * LenB(SourceValues(1)) & _
            " bytes): b = " & TargetValues(1) & ", " & TargetValues(2) & ", " & TargetValues(3)
    'Pointer size used for string descriptors
        Say "  Pointer size for string descriptors: " & PTR_SIZE & " bytes"

End Sub

'
'------------------------------------------------------------------------------
'
'                              PRE-FLIGHT CHECKS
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
'   Another busy process makes the timings noisy
'
' INPUTS
'   Force
'     True lets the run go ahead on a busy machine, with a warning
'
' RETURNS
'   True when the machine is idle or Force is True; otherwise False
'
' BEHAVIOR
'   Counts EXCEL.EXE and Runner.Worker.exe processes, samples the CPU load
'   for about six seconds and prints the figures. The machine is busy
'   when more than one Excel runs, any runner job runs, or the CPU
'   average is above 10% or its peak above 30%
'
' ERROR POLICY
'   Nothing is raised. A failed WMI query gives -1, which counts as idle
'
' DEPENDENCIES
'   ProcessCount, CpuLoad, Say
'
' NOTES
'   BENCH6_RunAllForce passes Force = True
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.Preflight"

    Dim ExcelCount              As Long     'Running EXCEL.EXE processes
    Dim RunnerCount             As Long     'Running Runner.Worker.exe processes
    Dim CpuAverage              As Double   'Average CPU load, percent
    Dim CpuPeak                 As Double   'Highest CPU load sampled, percent
    Dim BusyReasons             As String   'Why the machine counts as busy

'------------------------------------------------------------------------------
' MEASURE THE LOAD
'------------------------------------------------------------------------------
    'Count other Excel instances and runner jobs
        ExcelCount = ProcessCount("EXCEL.EXE")
        RunnerCount = ProcessCount("Runner.Worker.exe")
    'Sample the CPU load
        CpuLoad CpuAverage, CpuPeak

'------------------------------------------------------------------------------
' DECIDE
'------------------------------------------------------------------------------
    'Print what was found
        Say "Pre-flight: EXCEL.EXE=" & ExcelCount & "  Runner.Worker=" & RunnerCount & _
            "  CPU avg " & Format$(CpuAverage, "0") & "%  max " & Format$(CpuPeak, "0") & "%"
    'Collect every reason to call the machine busy
        If ExcelCount > 1 Then BusyReasons = BusyReasons & " another Excel is running;"
        If RunnerCount > 0 Then BusyReasons = BusyReasons & " a GitHub runner job is running;"
        If CpuAverage > 10 Or CpuPeak > 30 Then BusyReasons = BusyReasons & " CPU is busy;"
    'Run when idle or forced, otherwise refuse
        If Len(BusyReasons) = 0 Then
            Preflight = True
        ElseIf Force Then
            Say "Busy:" & BusyReasons & " running anyway (forced). Results may be noisy."
            Preflight = True
        Else
            Say "Busy:" & BusyReasons & " not run. Retry later or use BENCH6_RunAllForce."
            Preflight = False
        End If

End Function

Private Function ProcessCount(ByVal ExeName As String) As Long

'
'------------------------------------------------------------------------------
'                           COUNT RUNNING PROCESSES
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the running processes with a given executable name
'
' INPUTS
'   ExeName
'     Executable file name, for example EXCEL.EXE
'
' RETURNS
'   The number of processes, or -1 when WMI cannot be queried
'
' DEPENDENCIES
'   WMI (winmgmts), Win32_Process
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim WmiService              As Object   'WMI service of this machine
    Dim ProcessList             As Object   'Processes with the given name

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Return -1 when WMI cannot be queried
        On Error GoTo Fail

'------------------------------------------------------------------------------
' COUNT THE PROCESSES
'------------------------------------------------------------------------------
    'Query WMI for the processes with this name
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
'   Measures the average and the peak total CPU load over a few seconds
'
' WHY THIS EXISTS
'   The pre-flight check refuses to run on a busy CPU
'
' INPUTS
'   AvgOut
'     Receives the average load in percent
'
'   MaxOut
'     Receives the highest load in percent; it is only raised, so the
'     caller passes 0
'
' RETURNS
'   Nothing; the results are in AvgOut and MaxOut
'
' BEHAVIOR
'   Reads the total processor load from WMI six times, one second apart.
'   The first reading is not counted; the other five give the average
'   and the peak
'
' ERROR POLICY
'   Nothing is raised. When WMI fails, AvgOut and MaxOut are set to -1
'
' DEPENDENCIES
'   WMI (Win32_PerfFormattedData_PerfOS_Processor), Application.Wait
'
' NOTES
'   Takes about six seconds
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.CpuLoad"

    Dim WmiService              As Object   'WMI service of this machine
    Dim Samples                 As Object   'Rows of one WMI query
    Dim Sample                  As Object   'One row
    Dim SampleNo                As Long     'Reading, 1 to 6
    Dim LoadSum                 As Double   'Sum of the counted readings
    Dim SampleCount             As Long     'Readings counted
    Dim LoadPct                 As Double   'Load of the current reading, percent

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Report -1 when WMI cannot be queried
        On Error GoTo Fail

'------------------------------------------------------------------------------
' SAMPLE THE LOAD
'------------------------------------------------------------------------------
    'Connect to WMI
        Set WmiService = GetObject("winmgmts:\\.\root\cimv2")
    'Read the total load six times, one second apart; skip the first
        For SampleNo = 1 To 6
            Set Samples = WmiService.ExecQuery("SELECT PercentProcessorTime FROM " & _
                "Win32_PerfFormattedData_PerfOS_Processor WHERE Name = '_Total'")
            For Each Sample In Samples
                LoadPct = CDbl(Sample.PercentProcessorTime)
            Next Sample
            If SampleNo > 1 Then
                LoadSum = LoadSum + LoadPct
                SampleCount = SampleCount + 1
                If LoadPct > MaxOut Then MaxOut = LoadPct
            End If
            Application.Wait Now + TimeSerial(0, 0, 1)
        Next SampleNo
    'Average the counted readings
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
'                      BUILD THE DATA AND THE GROUP TABLE
'------------------------------------------------------------------------------
' PURPOSE
'   Builds the test data of every group and defines the groups
'
' WHY THIS EXISTS
'   The data is built once, outside the timings, so every variant of a
'   group works on the same input
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills m_Src, m_Big and m_Base, builds the command line of group 6
'   from ComSpec, then defines groups 1 to 6 with their size, operation
'   count and variant labels
'
' ERROR POLICY
'   None; errors reach BENCH6_Run, which reports them
'
' DEPENDENCIES
'   DefineGroup; the ComSpec environment variable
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
    Const PROC_NAME             As String = "M_BookBench6.Setup"

    Dim ItemNo                  As Long     'Element being filled

'------------------------------------------------------------------------------
' BUILD THE DATA
'------------------------------------------------------------------------------
    'G2: 1,000,000 Doubles to copy
        ReDim m_Src(1 To 1000000)
        For ItemNo = 1 To 1000000
            m_Src(ItemNo) = ItemNo * 0.5
        Next ItemNo
    'G3: 2,000,000 Doubles, of which 1,000,000 are copied
        ReDim m_Big(1 To 2000000)
        For ItemNo = 1 To 2000000
            m_Big(ItemNo) = ItemNo * 0.25
        Next ItemNo
    'G4: 100,000 sorted Doubles to insert into
        ReDim m_Base(1 To 100000)
        For ItemNo = 1 To 100000
            m_Base(ItemNo) = ItemNo * 2#
        Next ItemNo
    'G6: a command that ends at once with exit code 3
        m_Cmd = Environ$("ComSpec") & " /c exit 3"

'------------------------------------------------------------------------------
' DEFINE THE GROUPS
'------------------------------------------------------------------------------
    'Groups 1 to 6
        DefineGroup 1, "cost of one call: VBA function against API (Declare)", _
            1000000, 1000000, True, _
            Array("VBA Private Function", "API GetCurrentProcessId", _
                  "API QueryPerformanceCounter (Currency)", "API QueryPerformanceCounter (LongLong)")
        DefineGroup 2, "copy a whole array of 1,000,000 Doubles", 1, 1000000, True, _
            Array("b = a (VBA array assignment)", "For loop", "CopyMemory")
        DefineGroup 3, "copy 1,000,000 of 2,000,000 Doubles into another array", _
            1, 1000000, True, _
            Array("For loop", "CopyMemory")
        DefineGroup 4, "insert 500 values into a sorted array of 100,000 (shift the tail)", _
            500, 500, True, _
            Array("For loop shift", "CopyMemory shift (overlapping)")
        DefineGroup 5, "swap two 1,500-char strings", 1000000, 1000000, True, _
            Array("tmp = s1: s1 = s2: s2 = tmp", "swap two Long indices", _
                  "CopyMemory pointer swap (64-bit safe)")
        DefineGroup 6, "start cmd /c exit 3 and wait for its exit code", 3, 3, True, _
            Array("WScript.Shell.Run, wait = True", "CreateProcessW + WaitForSingleObject", _
                  "CreateProcessW + book's Sleep 100 polling")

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
'   Stores the name, size, operation count and variant labels of a group
'
' INPUTS
'   g
'     Group number, 1 to GROUPS
'
'   GroupName
'     Title printed above the group
'
'   n
'     Size parameter that RunCase passes to the group
'
'   Ops
'     Operations per call, for the ns/op column
'
'   DoCompare
'     True when every variant must return the checksum of the first
'
'   Labels
'     Array of variant labels; their count sets the number of variants
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LabelNo                 As Long     'Variant whose label is stored

'------------------------------------------------------------------------------
' STORE THE GROUP
'------------------------------------------------------------------------------
    'Store the group's figures
        m_Name(g) = GroupName
        m_N(g) = n
        m_Ops(g) = Ops
        m_Compare(g) = DoCompare
    'Store the variant count and labels
        m_Count(g) = UBound(Labels) - LBound(Labels) + 1
        For LabelNo = 1 To m_Count(g)
            m_Label(g, LabelNo) = Labels(LBound(Labels) + LabelNo - 1)
        Next LabelNo

End Sub

Private Function RunCase(ByVal g As Long, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                         RUN ONE VARIANT OF ONE GROUP
'------------------------------------------------------------------------------
' PURPOSE
'   Runs variant v of group g once and returns its checksum
'
' INPUTS
'   g
'     Group number, 1 to 6
'
'   v
'     Variant number within the group
'
' RETURNS
'   The checksum of the group function; 0 for an unknown group
'
' NOTES
'   Called inside the timed region: keep its statements as they are
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RUN THE VARIANT
'------------------------------------------------------------------------------
    'Call the group function with the group's size parameter
        Select Case g
            Case 1
                RunCase = G1_CallCost(m_N(g), v)
            Case 2
                RunCase = G2_CopyAll(v)
            Case 3
                RunCase = G3_CopySlice(v)
            Case 4
                RunCase = G4_Insert(m_N(g), v)
            Case 5
                RunCase = G5_Swap(m_N(g), v)
            Case 6
                RunCase = G6_Wait(m_N(g), v)
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                                 G1 CALL COST
'
'------------------------------------------------------------------------------
'

Private Function VbaConst() As Long

'
'------------------------------------------------------------------------------
'                              RETURN A CONSTANT
'------------------------------------------------------------------------------
' PURPOSE
'   Returns 1; the cheapest VBA function call
'
' WHY THIS EXISTS
'   The VBA baseline for the cost of one API call (group 1, variant 1)
'
' RETURNS
'   1
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the constant
        VbaConst = 1

End Function

Private Function G1_CallCost(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                         MEASURE THE COST OF ONE CALL
'------------------------------------------------------------------------------
' PURPOSE
'   Calls a VBA function or an API function n times
'
' WHY THIS EXISTS
'   Group 1: the cost of one call through Declare against a VBA function
'   call
'
' INPUTS
'   n
'     Number of calls
'
'   Mode
'     1 VBA Private Function, 2 GetCurrentProcessId,
'     3 QueryPerformanceCounter (Currency),
'     4 QueryPerformanceCounter (LongLong)
'
' RETURNS
'   The number of calls that returned a non-zero value (n when all
'   succeed); 0 when Mode is not 1 to 4
'
' BEHAVIOR
'   Mode 4 uses QpcLL on 64-bit Office; elsewhere it repeats Mode 3
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   VbaConst, GetCurrentProcessId, QueryPerformanceCounter, QpcLL
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim CallNo                  As Long         'Call being made
    Dim TickCur                 As Currency     'Counter read as Currency
    Dim OkCount                 As Long         'Calls that returned non-zero
    #If Win64 Then
        Dim TickLL              As LongLong     'Counter read as LongLong
    #End If

'------------------------------------------------------------------------------
' CALL N TIMES
'------------------------------------------------------------------------------
    'Call the requested function n times
        Select Case Mode
            Case 1
                For CallNo = 1 To n
                    If VbaConst() <> 0 Then OkCount = OkCount + 1
                Next CallNo
            Case 2
                For CallNo = 1 To n
                    If GetCurrentProcessId() <> 0 Then OkCount = OkCount + 1
                Next CallNo
            Case 3
                For CallNo = 1 To n
                    If QueryPerformanceCounter(TickCur) <> 0 Then OkCount = OkCount + 1
                Next CallNo
            Case 4
                #If Win64 Then
                    For CallNo = 1 To n
                        If QpcLL(TickLL) <> 0 Then OkCount = OkCount + 1
                    Next CallNo
                #Else
                    For CallNo = 1 To n
                        If QueryPerformanceCounter(TickCur) <> 0 Then OkCount = OkCount + 1
                    Next CallNo
                #End If
        End Select
    'Return the count
        G1_CallCost = OkCount

End Function

'
'------------------------------------------------------------------------------
'
'                       G2 AND G3 COPYING NUMERIC ARRAYS
'
'------------------------------------------------------------------------------
'

Private Function G2_CopyAll(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                              COPY A WHOLE ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Copies the 1,000,000 Doubles of m_Src with the method chosen by Mode
'
' WHY THIS EXISTS
'   Group 2: array assignment against a For loop and CopyMemory
'
' INPUTS
'   Mode
'     1 b = a (VBA array assignment), 2 For loop, 3 CopyMemory
'
' RETURNS
'   The sum of the first, middle and last element of the copy
'
' NOTES
'   Timed code. CopyMemory takes the first elements ByRef and a length in
'   bytes
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being copied
    Dim TargetArray()           As Double   'Copy

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy with the requested method
        Select Case Mode
            Case 1
                TargetArray = m_Src
            Case 2
                ReDim TargetArray(1 To 1000000)
                For ElemNo = 1 To 1000000
                    TargetArray(ElemNo) = m_Src(ElemNo)
                Next ElemNo
            Case 3
                ReDim TargetArray(1 To 1000000)
                CopyMemory TargetArray(1), m_Src(1), 1000000 * LenB(m_Src(1))
        End Select
    'Check three elements of the copy
        G2_CopyAll = TargetArray(1) + TargetArray(500000) + TargetArray(1000000)

End Function

Private Function G3_CopySlice(ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                            COPY HALF OF AN ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Copies elements 500,001 to 1,500,000 of m_Big into a new array
'
' WHY THIS EXISTS
'   Group 3: a For loop against CopyMemory for a slice
'
' INPUTS
'   Mode
'     1 For loop, any other value CopyMemory
'
' RETURNS
'   The sum of the first, middle and last element of the copy
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim ElemNo                  As Long     'Element being copied
    Dim TargetArray()           As Double   'Copy

'------------------------------------------------------------------------------
' COPY
'------------------------------------------------------------------------------
    'Copy the slice with the requested method
        ReDim TargetArray(1 To 1000000)
        If Mode = 1 Then
            For ElemNo = 1 To 1000000
                TargetArray(ElemNo) = m_Big(ElemNo + 500000)
            Next ElemNo
        Else
            CopyMemory TargetArray(1), m_Big(500001), 1000000 * LenB(m_Big(1))
        End If
    'Check three elements of the copy
        G3_CopySlice = TargetArray(1) + TargetArray(500000) + TargetArray(1000000)

End Function

'
'------------------------------------------------------------------------------
'
'                       G4 INSERTION INTO A SORTED ARRAY
'
'------------------------------------------------------------------------------
'

Private Function G4_Insert(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                          INSERT INTO A SORTED ARRAY
'------------------------------------------------------------------------------
' PURPOSE
'   Inserts n values into a sorted copy of m_Base, shifting the tail with
'   a For loop or CopyMemory
'
' WHY THIS EXISTS
'   Group 4: large overlapping moves, repeated, where CopyMemory may pay
'   off
'
' INPUTS
'   n
'     Number of values to insert
'
'   Mode
'     1 For loop shift, any other value CopyMemory shift (overlapping)
'
' RETURNS
'   A weighted sum of the final array (value * (position Mod 7)), which
'   depends on the order
'
' BEHAVIOR
'   Copies the 100,000 base values, then for each new value finds its
'   position by binary search, moves the tail one place up and stores
'   the value
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   m_Base (Setup), CopyMemory
'
' NOTES
'   Timed code. RtlMoveMemory handles overlapping blocks
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SortedArr()             As Double   'Sorted array grown by the inserts
    Dim ValueCount              As Long     'Values in the array so far
    Dim InsertNo                As Long     'Insert being made
    Dim ElemNo                  As Long     'Element being moved or added
    Dim InsertPos               As Long     'Position of the new value
    Dim NewValue                As Double   'Value inserted
    Dim Checksum                As Double   'Weighted sum of the final array
    Dim LowPos                  As Long     'Lower end of the binary search range
    Dim HighPos                 As Long     'Upper end of the binary search range
    Dim MidPos                  As Long     'Middle of the binary search range

'------------------------------------------------------------------------------
' COPY THE BASE VALUES
'------------------------------------------------------------------------------
    'Room for the base values and every insert
        ReDim SortedArr(1 To 100000 + n)
        For ElemNo = 1 To 100000
            SortedArr(ElemNo) = m_Base(ElemNo)
        Next ElemNo
        ValueCount = 100000

'------------------------------------------------------------------------------
' INSERT THE VALUES
'------------------------------------------------------------------------------
    'Find each position by binary search, shift the tail, store the value
        For InsertNo = 1 To n
            NewValue = ((InsertNo * 7919) Mod 199999) + 0.5
            LowPos = 1
            HighPos = ValueCount
            Do While LowPos <= HighPos
                MidPos = (LowPos + HighPos) \ 2
                If SortedArr(MidPos) < NewValue Then LowPos = MidPos + 1 Else HighPos = MidPos - 1
            Loop
            InsertPos = LowPos
            If InsertPos <= ValueCount Then
                If Mode = 1 Then
                    For ElemNo = ValueCount To InsertPos Step -1
                        SortedArr(ElemNo + 1) = SortedArr(ElemNo)
                    Next ElemNo
                Else
                    CopyMemory SortedArr(InsertPos + 1), SortedArr(InsertPos), _
                        (ValueCount - InsertPos + 1) * LenB(SortedArr(1))
                End If
            End If
            SortedArr(InsertPos) = NewValue
            ValueCount = ValueCount + 1
        Next InsertNo

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Sum the values weighted by position
        For ElemNo = 1 To ValueCount
            Checksum = Checksum + SortedArr(ElemNo) * (ElemNo Mod 7)
        Next ElemNo
        G4_Insert = Checksum

End Function

'
'------------------------------------------------------------------------------
'
'                             G5 SWAPPING STRINGS
'
'------------------------------------------------------------------------------
'

Private Function G5_Swap(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                               SWAP TWO STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Swaps two 1,500-character strings n times with the method chosen by
'   Mode
'
' WHY THIS EXISTS
'   Group 5: the book's pointer swap with CopyMemory, written 64-bit
'   safe, against a plain swap and a swap of two indices
'
' INPUTS
'   n
'     Number of swaps
'
'   Mode
'     1 tmp = s1: s1 = s2: s2 = tmp, 2 swap two Long indices,
'     3 CopyMemory pointer swap (64-bit safe)
'
' RETURNS
'   The character code of the first character of the string now first;
'   0 when Mode is not 1 to 3
'
' BEHAVIOR
'   Mode 3 exchanges the string pointers held in the two array slots,
'   PTR_SIZE bytes each, through a pointer-sized variable
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   CopyMemory, PTR_SIZE
'
' NOTES
'   Timed code. n is even, so every Mode ends with the strings in their
'   starting order
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim SwapNo                  As Long     'Swap being made
    Dim SwapStrings(0 To 1)     As String   'The two strings
    Dim HeldString              As String   'String held during a swap (Mode 1)
    Dim SwapIndices(0 To 1)     As Long     'Indices into SwapStrings (Mode 2)
    Dim HeldIndex               As Long     'Index held during a swap (Mode 2)
    #If VBA7 Then
        Dim HeldPointer         As LongPtr  'String pointer held during a swap (Mode 3)
    #Else
        Dim HeldPointer         As Long     'String pointer held during a swap (Mode 3)
    #End If

'------------------------------------------------------------------------------
' BUILD THE STRINGS
'------------------------------------------------------------------------------
    'Two strings of 1,500 characters and the identity index order
        SwapStrings(0) = String$(1500, "-")
        SwapStrings(1) = String$(1500, "+")
        SwapIndices(0) = 0
        SwapIndices(1) = 1

'------------------------------------------------------------------------------
' SWAP
'------------------------------------------------------------------------------
    'Swap n times with the requested method
        Select Case Mode
            Case 1
                For SwapNo = 1 To n
                    HeldString = SwapStrings(0)
                    SwapStrings(0) = SwapStrings(1)
                    SwapStrings(1) = HeldString
                Next SwapNo
                G5_Swap = Asc(SwapStrings(0))
            Case 2
                For SwapNo = 1 To n
                    HeldIndex = SwapIndices(0)
                    SwapIndices(0) = SwapIndices(1)
                    SwapIndices(1) = HeldIndex
                Next SwapNo
                G5_Swap = Asc(SwapStrings(SwapIndices(0)))
            Case 3
                For SwapNo = 1 To n
                    CopyMemory HeldPointer, ByVal VarPtr(SwapStrings(0)), PTR_SIZE
                    CopyMemory ByVal VarPtr(SwapStrings(0)), ByVal VarPtr(SwapStrings(1)), PTR_SIZE
                    CopyMemory ByVal VarPtr(SwapStrings(1)), HeldPointer, PTR_SIZE
                Next SwapNo
                G5_Swap = Asc(SwapStrings(0))
        End Select

End Function

'
'------------------------------------------------------------------------------
'
'                      G6 WAITING FOR AN EXTERNAL PROCESS
'
'------------------------------------------------------------------------------
'

Private Function StartProcess( _
    ByVal CommandLine As String, _
    ByRef pi As PROCESS_INFORMATION) As Boolean
'
'------------------------------------------------------------------------------
'                      START A PROCESS IN A HIDDEN WINDOW
'------------------------------------------------------------------------------
' PURPOSE
'   Starts a command with CreateProcessW, without a window
'
' WHY THIS EXISTS
'   Returns the process and thread handles at once, so a process that
'   ends immediately can still be waited on (Shell returns a PID only,
'   and OpenProcess fails once that process has gone)
'
' INPUTS
'   CommandLine
'     Command to run
'
'   pi
'     Receives the process and thread handles; the caller closes both
'
' RETURNS
'   True when the process started
'
' NOTES
'   Timed code (group 6, variants 2 and 3)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim StartupInfo             As STARTUPINFOW     'Start settings, defaults except cb
    Dim CommandBuffer           As String           'Writable copy of the command line

'------------------------------------------------------------------------------
' START THE PROCESS
'------------------------------------------------------------------------------
    'Give the structure its size
        StartupInfo.cb = LenB(StartupInfo)
    'Writable copy, as the API requires
        CommandBuffer = CommandLine & vbNullChar
    'Start without a window; report whether it started
        StartProcess = (CreateProcessW(0, StrPtr(CommandBuffer), 0, 0, 0, CREATE_NO_WINDOW, 0, 0, _
            StartupInfo, pi) <> 0)

End Function

Private Function G6_Wait(ByVal n As Long, ByVal Mode As Long) As Double

'
'------------------------------------------------------------------------------
'                       START A COMMAND AND WAIT FOR IT
'------------------------------------------------------------------------------
' PURPOSE
'   Starts m_Cmd n times and waits for each exit code with the method
'   chosen by Mode
'
' WHY THIS EXISTS
'   Group 6: WScript.Shell.Run with wait against an API wait and the
'   book's Sleep 100 polling
'
' INPUTS
'   n
'     Number of launches
'
'   Mode
'     1 WScript.Shell.Run, wait = True,
'     2 CreateProcessW + WaitForSingleObject,
'     3 CreateProcessW + the book's Sleep 100 polling
'
' RETURNS
'   The sum of the exit codes (3 per launch); a launch that fails, or an
'   unknown Mode, adds -1
'
' BEHAVIOR
'   Mode 2 waits in 50 ms steps with DoEvents between them. Mode 3 sleeps
'   100 ms, calls DoEvents and reads the exit code until the process is
'   no longer active. Both close the thread and process handles
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   StartProcess, WaitForSingleObject, GetExitCodeProcess, CloseHandle,
'   Sleep, WScript.Shell (late bound), m_Cmd (Setup)
'
' NOTES
'   Timed code
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Dim LaunchNo                As Long                 'Launch being made
    Dim Checksum                As Double               'Sum of the exit codes
    Dim ShellObject             As Object               'WScript.Shell (Mode 1)
    Dim ExitCode                As Long                 'Exit code of the launch
    Dim ProcessInfo             As PROCESS_INFORMATION  'Handles of the started process

'------------------------------------------------------------------------------
' LAUNCH AND WAIT
'------------------------------------------------------------------------------
    'Launch n times with the requested method
        For LaunchNo = 1 To n
            ExitCode = -1
            Select Case Mode
                Case 1
                    If ShellObject Is Nothing Then Set ShellObject = CreateObject("WScript.Shell")
                    ExitCode = ShellObject.Run(m_Cmd, 0, True)
                Case 2
                    If StartProcess(m_Cmd, ProcessInfo) Then
                        Do While WaitForSingleObject(ProcessInfo.hProcess, 50) = WAIT_TIMEOUT
                            DoEvents
                        Loop
                        GetExitCodeProcess ProcessInfo.hProcess, ExitCode
                        CloseHandle ProcessInfo.hThread
                        CloseHandle ProcessInfo.hProcess
                    End If
                Case 3
                    If StartProcess(m_Cmd, ProcessInfo) Then
                        Do
                            Sleep 100
                            DoEvents
                            GetExitCodeProcess ProcessInfo.hProcess, ExitCode
                        Loop While ExitCode = STILL_ACTIVE
                        CloseHandle ProcessInfo.hThread
                        'The book omits closing its handle
                        CloseHandle ProcessInfo.hProcess
                    End If
            End Select
            Checksum = Checksum + ExitCode
        Next LaunchNo
    'Return the sum
        G6_Wait = Checksum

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
'                              MEDIAN OF THE RUNS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of the RUNS timings of one variant
'
' WHY THIS EXISTS
'   The report uses the median, which one slow run does not move
'
' INPUTS
'   s
'     Seconds per variant and run, (variant, 1 To RUNS)
'
'   v
'     Variant whose runs are used
'
' RETURNS
'   The middle value of the sorted runs (RUNS is odd)
'
' BEHAVIOR
'   Copies the runs, insertion-sorts the copy and takes the middle element
'
' ERROR POLICY
'   None; errors reach the caller
'
' DEPENDENCIES
'   RUNS
'
' NOTES
'   Called after the timings, not inside them
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.Median"

    Dim RunValues(1 To RUNS)    As Double   'Copy of the runs, sorted
    Dim Outer                   As Long     'Run being inserted
    Dim Inner                   As Long     'Position compared
    Dim CurrentValue            As Double   'Value being inserted

'------------------------------------------------------------------------------
' COPY THE RUNS
'------------------------------------------------------------------------------
    'Copy the variant's runs
        For Outer = 1 To RUNS
            RunValues(Outer) = s(v, Outer)
        Next Outer

'------------------------------------------------------------------------------
' SORT THE COPY
'------------------------------------------------------------------------------
    'Insertion sort
        For Outer = 2 To RUNS
            CurrentValue = RunValues(Outer)
            Inner = Outer - 1
            Do While Inner >= 1
                If RunValues(Inner) <= CurrentValue Then Exit Do
                RunValues(Inner + 1) = RunValues(Inner)
                Inner = Inner - 1
            Loop
            RunValues(Inner + 1) = CurrentValue
        Next Outer

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Take the middle element
        Median = RunValues((RUNS + 1) \ 2)

End Function

Private Function MinOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                                 FASTEST RUN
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
    Dim RunNo                   As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the smallest run
        MinOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) < MinOf Then MinOf = s(v, RunNo)
        Next RunNo

End Function

Private Function MaxOf(ByRef s() As Double, ByVal v As Long) As Double

'
'------------------------------------------------------------------------------
'                                 SLOWEST RUN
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
    Dim RunNo                   As Long     'Run compared

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Keep the largest run
        MaxOf = s(v, 1)
        For RunNo = 2 To RUNS
            If s(v, RunNo) > MaxOf Then MaxOf = s(v, RunNo)
        Next RunNo

End Function

Private Function Bitness() As String

'
'------------------------------------------------------------------------------
'                                OFFICE BITNESS
'------------------------------------------------------------------------------
' PURPOSE
'   Names the bitness of this Office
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
'   Left-aligns text in a column of fixed width
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Column width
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
    'Append spaces, then cut to the width
        Pad = Left$(s & Space$(w), w)

End Function

Private Function PadL(ByVal s As String, ByVal w As Long) As String

'
'------------------------------------------------------------------------------
'                             PAD TEXT ON THE LEFT
'------------------------------------------------------------------------------
' PURPOSE
'   Right-aligns text in a column of fixed width
'
' INPUTS
'   s
'     Text to pad
'
'   w
'     Column width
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
    'Prepend spaces, then keep the last w characters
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
'     Line to report
'
' DEPENDENCIES
'   m_Lines, created by BENCH6_Run
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' REPORT
'------------------------------------------------------------------------------
    'Print the line and keep it
        Debug.Print s
        m_Lines.Add s

End Sub

Private Sub WriteSheet()

'
'------------------------------------------------------------------------------
'                       WRITE THE REPORT TO A NEW SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Writes the report lines to column A of a new sheet
'
' WHY THIS EXISTS
'   Keeps the results in the workbook, to be saved as a results file
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds a sheet named BENCH6_hhnnss, writes every line as text (with a
'   leading apostrophe) in one block, sets Consolas and a wide column A
'
' ERROR POLICY
'   Best-effort: errors are ignored (On Error Resume Next)
'
' DEPENDENCIES
'   m_Lines; ThisWorkbook
'
' NOTES
'   Does nothing when there is no report
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_BookBench6.WriteSheet"

    Dim OutputSheet             As Worksheet    'Sheet that receives the report
    Dim LineNo                  As Long         'Row being filled
    Dim OutputLines()           As Variant      'Report as an n x 1 block
    Dim LineText                As Variant      'Report line

'------------------------------------------------------------------------------
' INITIALIZE
'------------------------------------------------------------------------------
    'Best-effort: never stop on an error here
        On Error Resume Next
    'Nothing to write without a report
        If m_Lines Is Nothing Then Exit Sub
        If m_Lines.Count = 0 Then Exit Sub

'------------------------------------------------------------------------------
' BUILD THE BLOCK
'------------------------------------------------------------------------------
    'One row per line, stored as text
        ReDim OutputLines(1 To m_Lines.Count, 1 To 1)
        For Each LineText In m_Lines
            LineNo = LineNo + 1
            OutputLines(LineNo, 1) = "'" & LineText
        Next LineText

'------------------------------------------------------------------------------
' WRITE THE SHEET
'------------------------------------------------------------------------------
    'Add the sheet and write the block in one call
        Set OutputSheet = ThisWorkbook.Worksheets.Add
        OutputSheet.Name = "BENCH6_" & Format$(Now, "hhnnss")
        OutputSheet.Range("A1").Resize(m_Lines.Count, 1).Value = OutputLines
    'Format for reading
        OutputSheet.Cells.Font.Name = "Consolas"
        OutputSheet.Columns(1).ColumnWidth = 140

End Sub

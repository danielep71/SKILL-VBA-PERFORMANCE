Attribute VB_Name = "M_BookBench5_Early"
Option Explicit
'
' M_BookBench5_Early - early against late binding for Scripting.Dictionary.
'
' Needs a reference to "Microsoft Scripting Runtime" (VBA editor: Tools >
' References). Without it this module does not compile: import it only after
' adding the reference, or remove it again afterwards.
' Run BENCH5E_RunAll (Alt+F8). Close other Excel windows first.
'

#If VBA7 Then
    Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#Else
    Private Declare Function QueryPerformanceCounter Lib "kernel32" (ByRef lpCount As Currency) As Long
    Private Declare Function QueryPerformanceFrequency Lib "kernel32" (ByRef lpFrequency As Currency) As Long
#End If

Private Const N_KEYS As Long = 100000
Private Const RUNS As Long = 5

Private m_Keys() As String
Private m_Probe() As String

Public Sub BENCH5E_RunAll()
    Dim i As Long, r As Long, v As Long, k As Long
    Dim freq As Currency, t0 As Currency, t1 As Currency
    Dim secs(1 To 4, 1 To RUNS) As Double, chk(1 To 4) As Double, med As Double, fastest As Double
    Dim labels As Variant, txt As String, out As String

    ReDim m_Keys(1 To N_KEYS)
    ReDim m_Probe(1 To N_KEYS)
    For i = 1 To N_KEYS
        m_Keys(i) = "K" & Format$(i, "000000")
        m_Probe(i) = "K" & Format$((i * 7) Mod 200000, "000000")
    Next i
    labels = Array("", "build: early bound (As Scripting.Dictionary)", "build: late bound (As Object)", _
                   "lookups: early bound", "lookups: late bound")

    QueryPerformanceFrequency freq
    For v = 1 To 4
        chk(v) = RunE(v)
    Next v
    For r = 1 To RUNS
        For k = 1 To 4
            If r Mod 2 = 1 Then v = k Else v = 5 - k
            QueryPerformanceCounter t0
            chk(v) = RunE(v)
            QueryPerformanceCounter t1
            secs(v, r) = (t1 - t0) / freq
        Next k
    Next r

    out = "M_BookBench5_Early  " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & vbLf & _
          "Excel " & Application.Version & " build " & Application.Build & vbLf & _
          "C11 Scripting.Dictionary, 100,000 keys (build) and 100,000 Exists (lookups)" & vbLf
    For v = 1 To 4
        med = MedianOf(secs, v)
        txt = "    " & Left$(labels(v) & Space$(48), 48) & Right$(Space$(11) & Format$(med * 1000, "0.000"), 11) & _
              " ms" & Right$(Space$(10) & Format$(med / N_KEYS * 1000000000#, "0.0"), 10) & " ns/op  checksum " & chk(v)
        out = out & txt & vbLf
    Next v
    Debug.Print out
    MsgBox out, vbInformation, "M_BookBench5_Early"
End Sub

Private Function RunE(ByVal Mode As Long) As Double
    Dim i As Long, hits As Long
    Dim de As Scripting.Dictionary, dl As Object
    Select Case Mode
        Case 1, 3
            Set de = New Scripting.Dictionary
            For i = 1 To N_KEYS
                de.Add m_Keys(i), i
            Next i
            If Mode = 1 Then RunE = de.Count: Exit Function
            For i = 1 To N_KEYS
                If de.Exists(m_Probe(i)) Then hits = hits + 1
            Next i
        Case 2, 4
            Set dl = CreateObject("Scripting.Dictionary")
            For i = 1 To N_KEYS
                dl.Add m_Keys(i), i
            Next i
            If Mode = 2 Then RunE = dl.Count: Exit Function
            For i = 1 To N_KEYS
                If dl.Exists(m_Probe(i)) Then hits = hits + 1
            Next i
    End Select
    RunE = hits
End Function

Private Function MedianOf(ByRef s() As Double, ByVal v As Long) As Double
    Dim x(1 To RUNS) As Double, i As Long, j As Long, t As Double
    For i = 1 To RUNS
        x(i) = s(v, i)
    Next i
    For i = 1 To RUNS - 1
        For j = i + 1 To RUNS
            If x(j) < x(i) Then t = x(i): x(i) = x(j): x(j) = t
        Next j
    Next i
    MedianOf = x((RUNS + 1) \ 2)
End Function

Attribute VB_Name = "M_BookBench_PM"
Option Explicit
'
' M_BookBench_PM - cross-check of M_BookBench with VBA Performance Manager.
'
' Needs the Performance Manager imported first, in this order:
'   1. M_cPM_TIMEWASTERS.bas   2. cPerformanceManager.cls   3. this module
' Then run BENCH_PM_CrossCheck (Alt+F8). It re-times four workloads of the
' 2026-11-29 M_BookBench run with cPerformanceManager.MeasureProcedure and
' prints the Manager's own statistics, plus its timer diagnostics. The
' medians should match the M_BookBench figures within the noise:
'   G2 two If 13.7 ms, WorksheetFunction.Min 436 ms
'   G4 ByRef array 0.026 ms, ByVal array 684 ms
' (Application.Run adds the dispatch cost shown by the baseline line.)
'

Private m_Arr As Variant
Private m_Lines As Collection

' ---------------------------------------------------------------------------
' Targets: Public Subs, as Application.Run requires
' ---------------------------------------------------------------------------
Public Sub PMX_Empty()
End Sub

Public Sub PMX_TwoIf()
    Dim i As Long, a As Double, b As Double, c As Double, m As Double, acc As Double
    For i = 1 To 200000
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        m = a
        If b < m Then m = b
        If c < m Then m = c
        acc = acc + m
    Next i
End Sub

Public Sub PMX_WorksheetMin()
    Dim i As Long, a As Double, b As Double, c As Double, acc As Double
    Dim wf As WorksheetFunction
    Set wf = Application.WorksheetFunction
    For i = 1 To 200000
        a = i Mod 97: b = i Mod 89: c = i Mod 83
        acc = acc + wf.Min(a, b, c)
    Next i
End Sub

Public Sub PMX_ArrayByRef()
    Dim i As Long, acc As Double
    For i = 1 To 200
        acc = acc + ReadByRef(m_Arr)
    Next i
End Sub

Public Sub PMX_ArrayByVal()
    Dim i As Long, acc As Double
    For i = 1 To 200
        acc = acc + ReadByVal(m_Arr)
    Next i
End Sub

Private Function ReadByRef(ByRef v As Variant) As Double
    ReadByRef = v(1, 1) + v(10000, 20)
End Function

Private Function ReadByVal(ByVal v As Variant) As Double
    ReadByVal = v(1, 1) + v(10000, 20)
End Function

' ---------------------------------------------------------------------------
' Entry point
' ---------------------------------------------------------------------------
Public Sub BENCH_PM_CrossCheck()
    Dim pm As cPerformanceManager, s() As Double
    Dim i As Long, j As Long, a() As Variant, m As Long

    On Error GoTo Fail
    Set m_Lines = New Collection
    Say "M_BookBench_PM  " & Format$(Now, "yyyy-mm-dd hh:nn:ss")
    Say "Excel " & Application.Version & " build " & Application.Build

    ReDim a(1 To 10000, 1 To 20)
    For i = 1 To 10000
        For j = 1 To 20
            a(i, j) = i * 0.5 + j
        Next j
    Next i
    m_Arr = a

    Set pm = New cPerformanceManager
    Say "QPC frequency: " & pm.QPC_FrequencyPerSecond
    Say "System tick interval: " & pm.Get_SystemTickInterval
    For m = 1 To 6
        s = pm.MeasureOverhead_Samples(1000, 10, m)
        Say pm.Stats_Text(s, "read cost of backend " & m & " " & pm.MethodName(m))
    Next m

    Say ""
    s = pm.MeasureBaseline("PMX_Empty", 30, 3)
    Say pm.Stats_Text(s, "baseline: empty Sub through Application.Run")
    s = pm.MeasureProcedure("PMX_TwoIf", 10, 2)
    Say pm.Stats_Text(s, "G2 two If (M_BookBench 13.708 ms)")
    s = pm.MeasureProcedure("PMX_WorksheetMin", 10, 2)
    Say pm.Stats_Text(s, "G2 WorksheetFunction.Min (M_BookBench 436.035 ms)")
    s = pm.MeasureProcedure("PMX_ArrayByRef", 10, 2)
    Say pm.Stats_Text(s, "G4 ByRef array (M_BookBench 0.026 ms)")
    s = pm.MeasureProcedure("PMX_ArrayByVal", 10, 2)
    Say pm.Stats_Text(s, "G4 ByVal array (M_BookBench 684.385 ms)")

Finish:
    If Not pm Is Nothing Then pm.ResetEnvironment
    Set pm = Nothing
    WriteSheet
    Exit Sub
Fail:
    Say "ERROR " & Err.Number & ": " & Err.Description
    Resume Finish
End Sub

Private Sub Say(ByVal s As String)
    Debug.Print s
    m_Lines.Add s
End Sub

Private Sub WriteSheet()
    Dim ws As Worksheet, i As Long, j As Long, parts As Variant, item As Variant
    Dim out() As Variant, n As Long
    On Error Resume Next
    If m_Lines Is Nothing Then Exit Sub
    For Each item In m_Lines
        n = n + UBound(Split(item, vbLf)) + 1
    Next item
    ReDim out(1 To n, 1 To 1)
    For Each item In m_Lines
        parts = Split(Replace(item, vbCr, ""), vbLf)
        For j = LBound(parts) To UBound(parts)
            i = i + 1
            out(i, 1) = "'" & parts(j)
        Next j
    Next item
    Set ws = ThisWorkbook.Worksheets.Add
    ws.Name = "BENCH_PM_" & Format$(Now, "hhnnss")
    ws.Range("A1").Resize(n, 1).Value = out
    ws.Cells.Font.Name = "Consolas"
    ws.Columns(1).ColumnWidth = 140
End Sub

Attribute VB_Name = "M_Slow"
Option Explicit

Public Sub SlowReport()
    Dim i As Integer, Total
    Dim Buffer As String
    Dim Items() As Long
    Dim Col As Collection
    Dim Dict As New Collection
    Range("A1").Select
    For i = 2 To Cells(Rows.Count, 1).End(xlUp).Row
        Cells(i, 3).Value = Cells(i, 1).Value * 2
        Buffer = Buffer & Cells(i, 2).Text & ","
        ReDim Preserve Items(i)
        If Cells(i, 4).Value = "" Then Rows(i).Delete
        Total = Application.WorksheetFunction.VLookup(Cells(i, 1).Value, Range("Z:Z"), 1, False)
        DoEvents
        Debug.Print Trim(Cells(i, 1).Value)
    Next i
    For i = 1 To Col.Count
        Debug.Print Col(i)
    Next
    Do While i < ActiveSheet.UsedRange.Rows.Count
        i = i + 1
    Loop
    Range("A1:A10").Copy
    Range("B1").PasteSpecial xlPasteValues
    Application.Calculation = xlCalculationManual
End Sub

Public Function SlowUdf(ByVal X As Double) As Double
    Application.Volatile
    SlowUdf = X * 2
End Function

Public Sub FastReport(ByVal Ws As Worksheet)
    Dim Data As Variant
    Dim RowIndex As Long
    Application.ScreenUpdating = False
    Data = Ws.Range("A1:C100").Value2
    For RowIndex = 1 To UBound(Data, 1)
        Data(RowIndex, 3) = Data(RowIndex, 1) * 2
        If RowIndex Mod 1000 = 0 Then DoEvents
        Debug.Print Ws.Cells(RowIndex, 1).Value 'perf-ignore
    Next RowIndex
    Ws.Range("A1:C100").Value2 = Data
    Application.ScreenUpdating = True
End Sub

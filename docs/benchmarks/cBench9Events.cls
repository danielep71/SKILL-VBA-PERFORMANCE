VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cBench9Events"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'
' cBench9Events - the change handler used by M_BookBench9 (groups 7 and
' FACTS). It counts the SheetChange events on the scratch sheet
' BENCH9_GUARD and the cells they carry, and does nothing else, so the time
' it adds is the floor of what any change handler costs.
'

Public WithEvents App As Application
Public Events As Long
Public CellsChanged As Double

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)
    If Sh.Name = "BENCH9_GUARD" Then
        Events = Events + 1
        CellsChanged = CellsChanged + Target.CountLarge
    End If
End Sub

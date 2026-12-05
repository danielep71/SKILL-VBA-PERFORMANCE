VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cBench5Node"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'
' cBench5Node - class used by M_BookBench5 to show circular references.
'

Public Other As cBench5Node

Private Sub Class_Terminate()
    g_B5Terminated = g_B5Terminated + 1
End Sub

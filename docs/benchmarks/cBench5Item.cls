VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cBench5Item"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
'
' cBench5Item - class used by M_BookBench5 (calls, fields, properties).
'

Public Number As Long

Private m_Acc As Double
Private m_Value As Double

Public Sub AddPublic(ByVal x As Double)
    m_Acc = m_Acc + x
End Sub

Friend Sub AddFriend(ByVal x As Double)
    m_Acc = m_Acc + x
End Sub

Public Property Get Acc() As Double
    Acc = m_Acc
End Property

Public Property Get Value() As Double
    Value = m_Value
End Property

Public Property Let Value(ByVal NewValue As Double)
    m_Value = NewValue
End Property

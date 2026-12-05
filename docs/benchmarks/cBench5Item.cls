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
'------------------------------------------------------------------------------
' CLASS: cBench5Item
'------------------------------------------------------------------------------
' PURPOSE
'   Small class used by M_BookBench5 to time calls, fields and properties
'
' WHY THIS EXISTS
'   M_BookBench5 compares, on the same object, a Public Sub with a Friend
'   Sub and reading a public field with a Property Get, early and late bound
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Exposes:
'     - Number, a public field
'     - AddPublic / AddFriend, which add to a running total
'     - Acc, the running total (read-only)
'     - Value, a read-write property backed by a private field
'
' ERROR POLICY
'   None: no member raises
'
' DEPENDENCIES
'   None
'
' NOTES
'   Import before M_BookBench5.bas. The members are called inside timed
'   loops: keep their names and signatures
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC FIELDS
'------------------------------------------------------------------------------
    Public Number   As Long 'Public field read and passed ByRef by M_BookBench5

'------------------------------------------------------------------------------
' PRIVATE VARIABLES
'------------------------------------------------------------------------------
    Private m_Acc   As Double   'Running total of AddPublic / AddFriend
    Private m_Value As Double   'Backing field of Value

Public Sub AddPublic(ByVal x As Double)

'
'------------------------------------------------------------------------------
'                          ADD TO THE TOTAL (PUBLIC)
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a number to the running total
'
' WHY THIS EXISTS
'   The Public counterpart of AddFriend: M_BookBench5 times both, early and
'   late bound
'
' INPUTS
'   x
'     Number to add
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds x to m_Acc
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' UPDATE TOTAL
'------------------------------------------------------------------------------
    'Add the number to the total
        m_Acc = m_Acc + x

End Sub

Friend Sub AddFriend(ByVal x As Double)

'
'------------------------------------------------------------------------------
'                          ADD TO THE TOTAL (FRIEND)
'------------------------------------------------------------------------------
' PURPOSE
'   Adds a number to the running total
'
' WHY THIS EXISTS
'   The Friend counterpart of AddPublic: M_BookBench5 times both
'
' INPUTS
'   x
'     Number to add
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds x to m_Acc
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A Friend member cannot be called late bound (As Object)
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' UPDATE TOTAL
'------------------------------------------------------------------------------
    'Add the number to the total
        m_Acc = m_Acc + x

End Sub

Public Property Get Acc() As Double

'
'------------------------------------------------------------------------------
'                                READ THE TOTAL
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the running total
'
' WHY THIS EXISTS
'   Lets M_BookBench5 return the total as the checksum of a variant
'
' INPUTS
'   None
'
' RETURNS
'   The sum of every number passed to AddPublic and AddFriend
'
' BEHAVIOR
'   Returns m_Acc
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the total
        Acc = m_Acc

End Property

Public Property Get Value() As Double

'
'------------------------------------------------------------------------------
'                                READ THE VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Returns the stored value
'
' WHY THIS EXISTS
'   A Property Get to compare with reading the public field Number, early
'   and late bound (M_BookBench5 group 3)
'
' INPUTS
'   None
'
' RETURNS
'   The last value assigned through Property Let Value, 0 by default
'
' BEHAVIOR
'   Returns m_Value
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'Return the stored value
        Value = m_Value

End Property

Public Property Let Value(ByVal NewValue As Double)

'
'------------------------------------------------------------------------------
'                               STORE THE VALUE
'------------------------------------------------------------------------------
' PURPOSE
'   Stores a value
'
' WHY THIS EXISTS
'   Sets the value that Property Get Value returns; M_BookBench5 assigns it
'   before timing the reads
'
' INPUTS
'   NewValue
'     Value to store
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Assigns NewValue to m_Value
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
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' STORE VALUE
'------------------------------------------------------------------------------
    'Store the new value
        m_Value = NewValue

End Property

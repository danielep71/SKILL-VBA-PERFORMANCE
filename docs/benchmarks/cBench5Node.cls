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
'------------------------------------------------------------------------------
' CLASS: cBench5Node
'------------------------------------------------------------------------------
' PURPOSE
'   Node class used by M_BookBench5 to show circular references
'
' WHY THIS EXISTS
'   Two nodes that point at each other are never terminated when their last
'   outside reference is released; counting Class_Terminate calls shows it
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   Holds a reference to another node in Other and adds 1 to the global
'   counter g_B5Terminated when an instance is terminated
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   g_B5Terminated, a Public Long declared in M_BookBench5
'
' NOTES
'   Import before M_BookBench5.bas
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC FIELDS
'------------------------------------------------------------------------------
    Public Other    As cBench5Node  'Linked node; two nodes linked both ways form a cycle

Private Sub Class_Terminate()

'
'------------------------------------------------------------------------------
'                            COUNT THE TERMINATION
'------------------------------------------------------------------------------
' PURPOSE
'   Counts every terminated instance
'
' WHY THIS EXISTS
'   M_BookBench5 compares the counter before and after releasing a pair of
'   nodes to see how many of them were terminated
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds 1 to g_B5Terminated
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   g_B5Terminated (M_BookBench5)
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'Add one to the shared termination counter
        g_B5Terminated = g_B5Terminated + 1

End Sub

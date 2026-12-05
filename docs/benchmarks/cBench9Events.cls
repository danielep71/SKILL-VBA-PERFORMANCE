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
'------------------------------------------------------------------------------
' CLASS: cBench9Events
'------------------------------------------------------------------------------
' PURPOSE
'   The change handler used by M_BookBench9 (groups 7 and FACTS): counts the
'   SheetChange events on the scratch sheet BENCH9_GUARD and the cells they
'   carry
'
' WHY THIS EXISTS
'   It does nothing else, so the time it adds is the floor of what any
'   change handler costs
'
' INPUTS
'   None at class level
'
' RETURNS
'   Nothing at class level
'
' BEHAVIOR
'   While App is set to the Excel Application, every SheetChange on the
'   sheet BENCH9_GUARD adds 1 to Events and the changed cell count to
'   CellsChanged
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Excel Application events
'
' NOTES
'   Import with M_BookBench9.bas, which sets App, resets the counters and
'   releases App at the end
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' PUBLIC FIELDS
'------------------------------------------------------------------------------
    Public WithEvents App   As Application  'Application whose events are counted
    Public Events           As Long         'SheetChange events on BENCH9_GUARD
    Public CellsChanged     As Double       'Cells carried by those events

Private Sub App_SheetChange(ByVal Sh As Object, ByVal Target As Range)

'
'------------------------------------------------------------------------------
'                      COUNT A CHANGE ON THE GUARD SHEET
'------------------------------------------------------------------------------
' PURPOSE
'   Counts one SheetChange event and its cells when it hits BENCH9_GUARD
'
' WHY THIS EXISTS
'   The cheapest possible handler, to time what a change handler adds
'
' INPUTS
'   Sh
'     Sheet that changed
'
'   Target
'     Changed range
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   When the sheet is named BENCH9_GUARD, adds 1 to Events and
'   Target.CountLarge to CellsChanged; ignores every other sheet
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   Excel Application.SheetChange event
'
' NOTES
'   None
'
' UPDATED
'   2026-12-05
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' COUNT CHANGE
'------------------------------------------------------------------------------
    'Count only changes on the guard sheet
        If Sh.Name = "BENCH9_GUARD" Then
            Events = Events + 1
            CellsChanged = CellsChanged + Target.CountLarge
        End If

End Sub

Attribute VB_Name = "M_BookBench11Text"

Option Compare Text
Option Explicit

'
'------------------------------------------------------------------------------
' MODULE: M_BookBench11Text
'------------------------------------------------------------------------------
' PURPOSE
'   Compares strings with = under Option Compare Text, for group 14 and
'   fact 6 of M_BookBench11 (measurement run L)
'
' WHY THIS EXISTS
'   Option Compare applies to a whole module: the text compare of = needs
'   a module of its own
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   BENCH11T_CountEqual counts the items equal to a target;
'   BENCH11T_IsEqual compares two strings
'
' ERROR POLICY
'   None: errors go to the caller
'
' DEPENDENCIES
'   None
'
' NOTES
'   Import it with M_BookBench11.bas; the loop of BENCH11T_CountEqual is
'   the loop of M_BookBench11.G14_Compare, variant 1, with the module's
'   compare mode as the only difference
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------


Public Function BENCH11T_CountEqual( _
    ByRef Items() As String, _
    ByVal Target As String) As Long
'
'------------------------------------------------------------------------------
'                        COUNT ITEMS EQUAL TO A TARGET
'------------------------------------------------------------------------------
' PURPOSE
'   Counts the items equal to Target, ignoring case (Option Compare Text)
'
' WHY THIS EXISTS
'   Group 14, variant 5, of M_BookBench11
'
' INPUTS
'   Items
'     The strings, 1-based
'
'   Target
'     The string compared
'
' RETURNS
'   The count
'
' BEHAVIOR
'   One = per item
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Timed code: Const PROC_NAME is resolved when the module compiles and
'   adds no work to the loop
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' DECLARE
'------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_BookBench11Text.BENCH11T_CountEqual"

    Dim ItemIndex   As Long     'Current item
    Dim Hits        As Long     'Items equal to Target

'------------------------------------------------------------------------------
' COUNT
'------------------------------------------------------------------------------
    'One compare per item
        For ItemIndex = LBound(Items) To UBound(Items)
            If Items(ItemIndex) = Target Then Hits = Hits + 1
        Next ItemIndex

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The count
        BENCH11T_CountEqual = Hits

End Function

Public Function BENCH11T_IsEqual(ByVal Left1 As String, ByVal Right1 As String) As Boolean

'
'------------------------------------------------------------------------------
'                             COMPARE TWO STRINGS
'------------------------------------------------------------------------------
' PURPOSE
'   Returns Left1 = Right1 under Option Compare Text
'
' WHY THIS EXISTS
'   Fact 6 of M_BookBench11 shows the same compare under both modes
'
' INPUTS
'   Left1
'     The first string
'
'   Right1
'     The second string
'
' RETURNS
'   True when they are equal, ignoring case
'
' BEHAVIOR
'   One = under the compare mode of this module
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Fact 6 of M_BookBench11 compares its result with = in that module
'   (Option Compare Binary)
'
' UPDATED
'   2026-12-08
'------------------------------------------------------------------------------

'------------------------------------------------------------------------------
' RETURN VALUE
'------------------------------------------------------------------------------
    'The text compare of this module
        BENCH11T_IsEqual = (Left1 = Right1)

End Function

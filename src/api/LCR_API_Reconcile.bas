Attribute VB_Name = "LCR_API_Reconcile"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_API_Reconcile
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes the reconciliation totals of the input contract: exact decimal
'   sums of amounts given as text, in total and by group
'
' WHY THIS EXISTS
'   The validation report states the totals of the records without any
'   finding, by asset category, by flow direction and category, and by flow
'   direction. The reference validator sums them exactly, with Python's
'   Decimal, and prints them with every decimal place of the most precise
'   value. A Double would round amounts of 15 significant digits and lose
'   the decimal places, so the workbook sums the digits themselves
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_API_Reconcile_ExactTotal: the exact sum of the selected values
'     - LCR_API_Reconcile_GroupTotals: the exact sum of each group of
'       values, the groups sorted by their key
'     - LCR_API_Reconcile_CompareDecimal: the order of two decimal numbers
'       written as text
'     - LCR_API_Reconcile_CompareCodePoints: the order of two texts by
'       Unicode code point, the order of Python's sorted
'   Adds the digits in limbs of nine decimal digits held in Long values,
'   little-endian, sized once for each sum
'
' ERROR POLICY
'   Raises nothing of its own. The values must already have passed the
'   amount checks of the input contract: digits, at most one point, no
'   sign, no exponent; another value gives a wrong total, not an error
'
' DEPENDENCIES
'   VBA library only: no reference, no Excel object, no file, no clock
'
' NOTES
'   The result has as many decimal places as the value with the most of
'   them, trailing zeros included, as format(Decimal, "f") gives in
'   exact_sum of tools/check_contract.py: "1250.00" and "8000.5" sum to
'   "9250.50", and no value at all sums to "0"
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const LIMB_DIGITS           As Long = 9             'Decimal digits in one limb
    Private Const LIMB_BASE             As Long = 1000000000    '10^9, the carry of a limb
    Private Const LIMB_ZEROS            As String = "000000000" 'Padding of a limb to nine digits
    Private Const DECIMAL_POINT         As String = "."         'The contract's decimal separator
    Private Const MINUS_SIGN            As String = "-"         'Sign of a negative number


'
'-------------------------------------------------------------------------------
'
'                                    TOTALS
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Reconcile_ExactTotal( _
    ByRef Values() As String, _
    ByRef Include() As Boolean, _
    ByVal Count As Long) As String
'
'-------------------------------------------------------------------------------
'                        SUM THE SELECTED VALUES EXACTLY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact sum of the values whose Include flag is True
'
' WHY THIS EXISTS
'   The report gives the total market value of the assets without any
'   finding, exactly as the reference validator prints it
'
' INPUTS
'   Values
'     The amounts as text, from index 1 to Count. Read only
'
'   Include
'     True for each value to add, from index 1 to Count. Read only
'
'   Count
'     The number of values; 0 or less for none
'
' RETURNS
'   The sum as text, with as many decimal places as the selected value with
'   the most of them; "0" when no value is selected
'
' BEHAVIOR
'   Lists the selected values in index order and sums them once
'
' ERROR POLICY
'   None of its own: each value must have the contract's amount form
'
' DEPENDENCIES
'   LCR_API_Reconcile_SumList
'
' NOTES
'   Typical call:
'
'       Total = LCR_API_Reconcile_ExactTotal(MarketValues, Clean, RecordCount)
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_ExactTotal"

    Dim Order()                 As Long         'Indexes of the selected values
    Dim Selected                As Long         'Number of selected values
    Dim ValueIndex              As Long         'Value being looked at

'-------------------------------------------------------------------------------
' SELECT THE VALUES
'-------------------------------------------------------------------------------
    'Return zero at once when there is no value
        If Count < 1 Then
            LCR_API_Reconcile_ExactTotal = "0"
            Exit Function
        End If
    'List the indexes of the selected values
        ReDim Order(1 To Count)
        For ValueIndex = 1 To Count
            If Include(ValueIndex) Then
                Selected = Selected + 1
                Order(Selected) = ValueIndex
            End If
        Next ValueIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Sum the listed values
        LCR_API_Reconcile_ExactTotal = LCR_API_Reconcile_SumList(Values, Order, 1, Selected)

End Function

Public Function LCR_API_Reconcile_GroupTotals( _
    ByRef Values() As String, _
    ByRef Keys() As String, _
    ByRef Include() As Boolean, _
    ByVal Count As Long, _
    ByRef GroupKeys() As String, _
    ByRef GroupSums() As String) As Long
'
'-------------------------------------------------------------------------------
'                            SUM THE VALUES BY GROUP
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact sum of the selected values of each group, the groups
'   sorted by their key
'
' WHY THIS EXISTS
'   The report gives the market value by asset category and the amount by
'   flow direction and category and by flow direction, each over the
'   records without any finding, sorted as Python sorts the keys
'
' INPUTS
'   Values
'     The amounts as text, from index 1 to Count. Read only
'
'   Keys
'     The group of each value, from index 1 to Count, compared exactly,
'     case included. Read only
'
'   Include
'     True for each value to add, from index 1 to Count. Read only
'
'   Count
'     The number of values; 0 or less for none
'
'   GroupKeys
'     Output: the key of each group, from index 1, in code-point order
'
'   GroupSums
'     Output: the exact sum of each group, aligned with GroupKeys
'
' RETURNS
'   The number of groups; 0 when no value is selected, with the two
'   output arrays left as they were
'
' BEHAVIOR
'   - Gives each selected value the number of its group, in the order the
'     groups first appear, finding a key through a Collection
'   - Lists the values group by group with a counting sort
'   - Sums each group once, then sorts the groups by key with a merge sort
'
' ERROR POLICY
'   None of its own: each selected value must have the contract's amount
'   form
'
' DEPENDENCIES
'   LCR_API_Reconcile_FindGroup, LCR_API_Reconcile_SumList,
'   LCR_API_Reconcile_SortGroups
'
' NOTES
'   A Collection compares its keys without regard to case. It holds the
'   first group of each key so compared; the other groups whose keys
'   differ from it only in case are chained to it, so that two such keys
'   stay two groups and a key is never searched for among all the groups.
'   Each step is at most proportional to n log n in the number of values,
'   however many distinct keys they hold, as when run.csv is not valid and
'   the categories are not checked
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_GroupTotals"

    Dim Lookup                  As Collection   'Group number by key, case ignored
    Dim GroupOf()               As Long         'Group number of each value; 0 when not selected
    Dim FoundKeys()             As String       'Keys in the order they first appear
    Dim NextVariant()           As Long         'Next group whose key differs only in case; 0 for none
    Dim GroupSize()             As Long         'Selected values of each group
    Dim GroupStart()            As Long         'First position of each group in Order
    Dim Order()                 As Long         'Selected values, group by group
    Dim Filled()                As Long         'Positions of each group filled so far
    Dim SortedKeys()            As String       'Keys being sorted
    Dim SortedSums()            As String       'Sums moved with their keys
    Dim GroupCount              As Long         'Groups found
    Dim Selected                As Long         'Values selected
    Dim ValueIndex              As Long         'Value being looked at
    Dim GroupIndex              As Long         'Group being looked at
    Dim LastVariant             As Long         'Last group chained to the key; 0 when the key is new

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return no group when there is no value
        If Count < 1 Then
            LCR_API_Reconcile_GroupTotals = 0
            Exit Function
        End If
    'Prepare the lookup and the arrays sized by the value count
        Set Lookup = New Collection
        ReDim GroupOf(1 To Count)
        ReDim FoundKeys(1 To Count)
        ReDim NextVariant(1 To Count)

'-------------------------------------------------------------------------------
' NUMBER THE GROUPS
'-------------------------------------------------------------------------------
    'Give each selected value its group, adding a group at its first key
        For ValueIndex = 1 To Count
            If Include(ValueIndex) Then
                Selected = Selected + 1
                GroupIndex = LCR_API_Reconcile_FindGroup(Lookup, FoundKeys, NextVariant, Keys(ValueIndex), _
                    LastVariant)
                If GroupIndex = 0 Then
                    GroupCount = GroupCount + 1
                    FoundKeys(GroupCount) = Keys(ValueIndex)
                    'A new key enters the Collection; one that differs only in
                    'case from a key held is chained to that key's groups
                    If LastVariant = 0 Then
                        Lookup.Add GroupCount, Keys(ValueIndex)
                    Else
                        NextVariant(LastVariant) = GroupCount
                    End If
                    GroupIndex = GroupCount
                End If
                GroupOf(ValueIndex) = GroupIndex
            End If
        Next ValueIndex
    'Return no group when no value is selected
        If GroupCount = 0 Then
            Set Lookup = Nothing
            LCR_API_Reconcile_GroupTotals = 0
            Exit Function
        End If

'-------------------------------------------------------------------------------
' LIST THE VALUES BY GROUP
'-------------------------------------------------------------------------------
    'Count the values of each group and find where each group starts
        ReDim GroupSize(1 To GroupCount)
        ReDim GroupStart(1 To GroupCount)
        ReDim Filled(1 To GroupCount)
        For ValueIndex = 1 To Count
            If GroupOf(ValueIndex) > 0 Then
                GroupSize(GroupOf(ValueIndex)) = GroupSize(GroupOf(ValueIndex)) + 1
            End If
        Next ValueIndex
        GroupStart(1) = 1
        For GroupIndex = 2 To GroupCount
            GroupStart(GroupIndex) = GroupStart(GroupIndex - 1) + GroupSize(GroupIndex - 1)
        Next GroupIndex
    'Place each selected value in its group, keeping the index order
        ReDim Order(1 To Selected)
        For ValueIndex = 1 To Count
            GroupIndex = GroupOf(ValueIndex)
            If GroupIndex > 0 Then
                Order(GroupStart(GroupIndex) + Filled(GroupIndex)) = ValueIndex
                Filled(GroupIndex) = Filled(GroupIndex) + 1
            End If
        Next ValueIndex

'-------------------------------------------------------------------------------
' SUM AND SORT THE GROUPS
'-------------------------------------------------------------------------------
    'Sum each group once
        ReDim SortedKeys(1 To GroupCount)
        ReDim SortedSums(1 To GroupCount)
        For GroupIndex = 1 To GroupCount
            SortedKeys(GroupIndex) = FoundKeys(GroupIndex)
            SortedSums(GroupIndex) = LCR_API_Reconcile_SumList(Values, Order, GroupStart(GroupIndex), _
                GroupStart(GroupIndex) + GroupSize(GroupIndex) - 1)
        Next GroupIndex
    'Sort the groups by key, their sums moving with them
        LCR_API_Reconcile_SortGroups SortedKeys, SortedSums, GroupCount

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Hand over the sorted groups
        GroupKeys = SortedKeys
        GroupSums = SortedSums
        LCR_API_Reconcile_GroupTotals = GroupCount

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the lookup
        Set Lookup = Nothing
        Exit Function

End Function

Private Function LCR_API_Reconcile_FindGroup( _
    ByVal Lookup As Collection, _
    ByRef FoundKeys() As String, _
    ByRef NextVariant() As Long, _
    ByVal Key As String, _
    ByRef LastVariant As Long) As Long
'
'-------------------------------------------------------------------------------
'                            FIND THE GROUP OF A KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of the group whose key equals Key exactly
'
' WHY THIS EXISTS
'   A Collection finds a key quickly but ignores case, while the groups of
'   the report are told apart by their exact key
'
' INPUTS
'   Lookup
'     The first group of each key, filled by the caller; keys compared as
'     the Collection compares them, without regard to case
'
'   FoundKeys
'     The exact key of each group, from index 1. Read only
'
'   NextVariant
'     For each group, the next group whose key the Collection takes for
'     the same key; 0 for the last. Read only
'
'   Key
'     The key to find
'
'   LastVariant
'     Output: when no group has Key exactly, the last group of the chain
'     the Collection returns, to which a new group is chained; 0 when the
'     Collection has no such key and a new group goes into it
'
' RETURNS
'   The group number; 0 when no group has that key yet
'
' BEHAVIOR
'   Asks the Collection for the first group of the key; returns 0 at once
'   when it has none, otherwise follows the chain of that group, comparing
'   each key exactly
'
' ERROR POLICY
'   The error of a missing key is suppressed and means "not in the
'   Collection"
'
' DEPENDENCIES
'   None
'
' NOTES
'   The chain holds only the keys that differ from each other in case, so
'   a lookup never searches the other groups
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_FindGroup"

    Dim GroupIndex              As Long         'Group being looked at

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Ask the Collection, a missing key leaving the number at 0
        LastVariant = 0
        On Error Resume Next
        GroupIndex = Lookup(Key)
        On Error GoTo 0
    'Follow the chain of that key until a group has it exactly
        Do While GroupIndex > 0
            If StrComp(FoundKeys(GroupIndex), Key, vbBinaryCompare) = 0 Then
                LCR_API_Reconcile_FindGroup = GroupIndex
                Exit Function
            End If
            LastVariant = GroupIndex
            GroupIndex = NextVariant(GroupIndex)
        Loop
        LCR_API_Reconcile_FindGroup = 0

End Function

Private Sub LCR_API_Reconcile_SortGroups( _
    ByRef Keys() As String, _
    ByRef Sums() As String, _
    ByVal Count As Long)
'
'-------------------------------------------------------------------------------
'                            SORT THE GROUPS BY KEY
'-------------------------------------------------------------------------------
' PURPOSE
'   Sorts Keys from index 1 to Count in code-point order, each sum moving
'   with its key
'
' WHY THIS EXISTS
'   The report lists its groups in Python's order, and a file whose
'   categories are not checked can hold as many groups as records
'
' INPUTS
'   Keys
'     The keys of the groups, from index 1, all different; sorted in place
'
'   Sums
'     The sum of each group, aligned with Keys; moved with them
'
'   Count
'     The number of groups
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes once, for each key, a sort key whose binary order is the
'     code-point order of the key
'   - Sorts the group numbers with a bottom-up merge sort, merging runs of
'     1, 2, 4 and more from one array into another and swapping the two
'     after each pass, comparing the sort keys with StrComp
'   - Puts the keys and the sums in the order found
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_Reconcile_SortKey, LCR_API_Reconcile_SwapIndexes
'
' NOTES
'   About Count log2 Count comparisons, each a single StrComp; the keys
'   are all different, so the order of equal keys does not arise
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_SortGroups"

    Dim SortKeys()              As String       'The sort key of each group
    Dim FromOrder()             As Long         'Group numbers being merged
    Dim ToOrder()               As Long         'Group numbers merged
    Dim SortedKeys()            As String       'Keys in the order found
    Dim SortedSums()            As String       'Sums in the order found
    Dim RunWidth                As Long         'Length of the runs being merged
    Dim LeftStart               As Long         'First position of the left run
    Dim LeftEnd                 As Long         'Last position of the left run
    Dim RightEnd                As Long         'Last position of the right run
    Dim LeftIndex               As Long         'Next position of the left run
    Dim RightIndex              As Long         'Next position of the right run
    Dim Target                  As Long         'Next position written

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'One group is already sorted
        If Count < 2 Then Exit Sub
    'Write the sort keys and start from the groups in their order
        ReDim SortKeys(1 To Count)
        ReDim FromOrder(1 To Count)
        ReDim ToOrder(1 To Count)
        For Target = 1 To Count
            SortKeys(Target) = LCR_API_Reconcile_SortKey(Keys(Target))
            FromOrder(Target) = Target
        Next Target

'-------------------------------------------------------------------------------
' MERGE THE RUNS
'-------------------------------------------------------------------------------
    'Double the run length until one run holds every group
        RunWidth = 1
        Do While RunWidth < Count
            For LeftStart = 1 To Count Step 2 * RunWidth
                LeftEnd = LeftStart + RunWidth - 1
                If LeftEnd > Count Then LeftEnd = Count
                RightEnd = LeftStart + 2 * RunWidth - 1
                If RightEnd > Count Then RightEnd = Count
                LeftIndex = LeftStart
                RightIndex = LeftEnd + 1
                'Take the smaller head of the two runs until both are empty
                For Target = LeftStart To RightEnd
                    If RightIndex > RightEnd Then
                        ToOrder(Target) = FromOrder(LeftIndex)
                        LeftIndex = LeftIndex + 1
                    ElseIf LeftIndex > LeftEnd Then
                        ToOrder(Target) = FromOrder(RightIndex)
                        RightIndex = RightIndex + 1
                    ElseIf StrComp(SortKeys(FromOrder(LeftIndex)), SortKeys(FromOrder(RightIndex)), _
                        vbBinaryCompare) <= 0 Then
                        ToOrder(Target) = FromOrder(LeftIndex)
                        LeftIndex = LeftIndex + 1
                    Else
                        ToOrder(Target) = FromOrder(RightIndex)
                        RightIndex = RightIndex + 1
                    End If
                Next Target
            Next LeftStart
            'The merged runs become the input of the next pass
            LCR_API_Reconcile_SwapIndexes FromOrder, ToOrder
            RunWidth = 2 * RunWidth
        Loop

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Put the keys and the sums in the order found
        ReDim SortedKeys(1 To Count)
        ReDim SortedSums(1 To Count)
        For Target = 1 To Count
            SortedKeys(Target) = Keys(FromOrder(Target))
            SortedSums(Target) = Sums(FromOrder(Target))
        Next Target
        Keys = SortedKeys
        Sums = SortedSums

End Sub

Private Function LCR_API_Reconcile_SortKey( _
    ByRef Key As String) As String
'
'-------------------------------------------------------------------------------
'                        WRITE A KEY IN CODE-POINT ORDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Key with its code units moved so that a binary comparison of
'   two such texts gives the code-point order of the keys
'
' RETURNS
'   Key itself when it holds no unit from U+D800; otherwise Key with each
'   unit from U+E000 lowered by &H800 and each surrogate raised by &H2000,
'   so that a character above U+FFFF sorts after every other
'
' NOTES
'   Mirrors LCR_API_Reconcile_CompareCodePoints, which compares two keys
'   once; this form is written once per key for a sort
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position        As Long     'Code unit being read
    Dim Unit            As Long     'Its value
    Dim Moved           As String   'The key with its units moved

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Move every unit from U+D800 into its place in code-point order
        Moved = Key
        For Position = 1 To Len(Key)
            Unit = AscW(Mid$(Key, Position, 1)) And &HFFFF&
            If Unit >= &HE000& Then
                Mid$(Moved, Position, 1) = ChrW$(Unit - &H800&)
            ElseIf Unit >= &HD800& Then
                Mid$(Moved, Position, 1) = ChrW$(Unit + &H2000&)
            End If
        Next Position
        LCR_API_Reconcile_SortKey = Moved

End Function

Private Sub LCR_API_Reconcile_SwapIndexes( _
    ByRef First() As Long, _
    ByRef Second() As Long)
'
'-------------------------------------------------------------------------------
'                           SWAP TWO LISTS OF NUMBERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Exchanges the contents of two arrays of the same bounds
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Held()          As Long     'The first array while it is replaced

'-------------------------------------------------------------------------------
' SWAP
'-------------------------------------------------------------------------------
    'Exchange the arrays through a third
        Held = First
        First = Second
        Second = Held

End Sub

Private Function LCR_API_Reconcile_SumList( _
    ByRef Values() As String, _
    ByRef Order() As Long, _
    ByVal FirstPosition As Long, _
    ByVal LastPosition As Long) As String
'
'-------------------------------------------------------------------------------
'                         SUM A LIST OF VALUES EXACTLY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact sum of the values whose indexes Order holds from
'   FirstPosition to LastPosition
'
' WHY THIS EXISTS
'   Both public totals reduce to the sum of a list of values
'
' INPUTS
'   Values
'     The amounts as text. Read only
'
'   Order
'     The indexes in Values of the values to add. Read only
'
'   FirstPosition
'     The first position of Order to read
'
'   LastPosition
'     The last position of Order to read; below FirstPosition for none
'
' RETURNS
'   The sum as text, with the decimal places of the value with the most of
'   them; "0" for an empty list
'
' BEHAVIOR
'   - Finds the most integer digits and the most decimal places
'   - Sizes the limbs once, wide enough that no carry is lost
'   - Adds each value from the limb its last digit falls in, so that it
'     is scaled to the most decimal places without being padded
'   - Writes the limbs out and joins them once, puts the point back and
'     removes the leading zeros of the integer part
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_Reconcile_AddDigits
'
' NOTES
'   The width is the most integer digits, plus the most decimal places,
'   plus the digits of the value count, plus one: a sum of n values below
'   10^k is below n * 10^k. A value costs its own length, not the width:
'   one value with many leading zeros after the point, which the contract
'   allows, does not make every other value of the list as long
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_SumList"

    Dim Limbs()                 As Long         'The sum, nine digits per limb, lowest first
    Dim LimbCount               As Long         'Limbs in the sum
    Dim MostInteger             As Long         'Most integer digits of a value
    Dim MostDecimals            As Long         'Most decimal places of a value
    Dim Position                As Long         'Position in Order
    Dim Value                   As String       'Value being added
    Dim PointAt                 As Long         'Position of its point; 0 for none
    Dim IntegerDigits           As Long         'Its integer digits
    Dim Decimals                As Long         'Its decimal places
    Dim Shift                   As Long         'Decimal places it lacks to the most
    Dim LimbIndex               As Long         'Limb being written out
    Dim Pieces()                As String       'Each limb written out, the highest first
    Dim Digits                  As String       'The sum written out
    Dim IntegerPart             As String       'The integer part of the sum
    Dim FirstSignificant        As Long         'First digit of the integer part that is not zero

'-------------------------------------------------------------------------------
' MEASURE THE VALUES
'-------------------------------------------------------------------------------
    'Return zero for an empty list
        If LastPosition < FirstPosition Then
            LCR_API_Reconcile_SumList = "0"
            Exit Function
        End If
    'Find the most integer digits and the most decimal places
        For Position = FirstPosition To LastPosition
            Value = Values(Order(Position))
            PointAt = InStr(1, Value, DECIMAL_POINT, vbBinaryCompare)
            If PointAt = 0 Then
                IntegerDigits = Len(Value)
                Decimals = 0
            Else
                IntegerDigits = PointAt - 1
                Decimals = Len(Value) - PointAt
            End If
            If IntegerDigits > MostInteger Then MostInteger = IntegerDigits
            If Decimals > MostDecimals Then MostDecimals = Decimals
        Next Position

'-------------------------------------------------------------------------------
' ADD THE VALUES
'-------------------------------------------------------------------------------
    'Size the limbs once, wide enough for every carry
        LimbCount = (MostInteger + MostDecimals + Len(CStr(LastPosition - FirstPosition + 1)) + 1) _
            \ LIMB_DIGITS + 1
        ReDim Limbs(0 To LimbCount - 1)
    'Add each value as an integer scaled by 10^MostDecimals: whole limbs of
    'the scale as a starting limb, the rest as at most eight zeros
        For Position = FirstPosition To LastPosition
            Value = Values(Order(Position))
            PointAt = InStr(1, Value, DECIMAL_POINT, vbBinaryCompare)
            If PointAt = 0 Then
                Shift = MostDecimals
            Else
                Shift = MostDecimals - (Len(Value) - PointAt)
                Value = Left$(Value, PointAt - 1) & Mid$(Value, PointAt + 1)
            End If
            LCR_API_Reconcile_AddDigits Limbs, Value & String$(Shift Mod LIMB_DIGITS, "0"), Shift \ LIMB_DIGITS
        Next Position

'-------------------------------------------------------------------------------
' WRITE THE SUM
'-------------------------------------------------------------------------------
    'Write the limbs out from the highest, each padded to nine digits, and
    'join them once
        ReDim Pieces(0 To LimbCount - 1)
        For LimbIndex = LimbCount - 1 To 0 Step -1
            Pieces(LimbCount - 1 - LimbIndex) = Right$(LIMB_ZEROS & CStr(Limbs(LimbIndex)), LIMB_DIGITS)
        Next LimbIndex
        Digits = Join(Pieces, vbNullString)
    'Split off the decimal places and drop the leading zeros of the rest,
    'keeping one digit
        IntegerPart = Left$(Digits, Len(Digits) - MostDecimals)
        FirstSignificant = 1
        Do While FirstSignificant < Len(IntegerPart)
            If Mid$(IntegerPart, FirstSignificant, 1) <> "0" Then Exit Do
            FirstSignificant = FirstSignificant + 1
        Loop
        IntegerPart = Mid$(IntegerPart, FirstSignificant)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Put the point back when there are decimal places
        If MostDecimals > 0 Then
            LCR_API_Reconcile_SumList = IntegerPart & DECIMAL_POINT & Right$(Digits, MostDecimals)
        Else
            LCR_API_Reconcile_SumList = IntegerPart
        End If

End Function

Private Sub LCR_API_Reconcile_AddDigits( _
    ByRef Limbs() As Long, _
    ByRef Digits As String, _
    ByVal FirstLimb As Long)
'
'-------------------------------------------------------------------------------
'                            ADD A STRING OF DIGITS
'-------------------------------------------------------------------------------
' PURPOSE
'   Adds the non-negative integer that Digits writes out, times 10^9 to
'   the power FirstLimb, to the limbs
'
' WHY THIS EXISTS
'   Each value of a sum is added as an integer scaled to the common number
'   of decimal places
'
' INPUTS
'   Limbs
'     The sum so far, nine digits per limb, lowest first; updated in place.
'     The caller sizes it wide enough for every carry
'
'   Digits
'     The integer to add, as decimal digits only. Read only
'
'   FirstLimb
'     The limb its last nine digits are added to; 0 for the lowest
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Cuts Digits into pieces of nine from the right, adds each piece to its
'   limb from FirstLimb up and carries into the next limb while a limb
'   reaches 10^9
'
' ERROR POLICY
'   None of its own: a limb beyond the array raises "Subscript out of
'   range", which only a caller that sized the limbs too narrow can cause
'
' DEPENDENCIES
'   None
'
' NOTES
'   A limb stays below 10^9 and a piece is below 10^9, so their sum and
'   its carry stay below 2^31: a Long holds them
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_AddDigits"

    Dim PieceEnd                As Long         'Last character of the piece
    Dim PieceStart              As Long         'First character of the piece
    Dim LimbIndex               As Long         'Limb the piece is added to
    Dim Carry                   As Long         'Carry into the next limb

'-------------------------------------------------------------------------------
' ADD THE PIECES
'-------------------------------------------------------------------------------
    'Add each piece of nine digits, the lowest first, then the last carry
        LimbIndex = FirstLimb
        PieceEnd = Len(Digits)
        Do While PieceEnd > 0 Or Carry > 0
            If PieceEnd > 0 Then
                PieceStart = PieceEnd - LIMB_DIGITS + 1
                If PieceStart < 1 Then PieceStart = 1
                Limbs(LimbIndex) = Limbs(LimbIndex) + Carry + CLng(Mid$(Digits, PieceStart, PieceEnd - PieceStart + 1))
                PieceEnd = PieceStart - 1
            Else
                Limbs(LimbIndex) = Limbs(LimbIndex) + Carry
            End If
            If Limbs(LimbIndex) >= LIMB_BASE Then
                Limbs(LimbIndex) = Limbs(LimbIndex) - LIMB_BASE
                Carry = 1
            Else
                Carry = 0
            End If
            LimbIndex = LimbIndex + 1
        Loop

End Sub

'
'-------------------------------------------------------------------------------
'
'                                  COMPARISONS
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Reconcile_CompareDecimal( _
    ByVal First As String, _
    ByVal Second As String) As Long
'
'-------------------------------------------------------------------------------
'                          COMPARE TWO DECIMAL NUMBERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the order of two decimal numbers written as text
'
' WHY THIS EXISTS
'   The amount check compares a value with the contract's smallest amount,
'   which is text, without converting either through the Windows locale
'
' INPUTS
'   First
'     A number of the form -?digits(.digits)?
'
'   Second
'     A number of the same form
'
' RETURNS
'   -1 when First is smaller, 0 when the two are equal, 1 when First is
'   larger; "-0", "0" and "0.00" are equal
'
' BEHAVIOR
'   Splits each number into sign, integer digits without leading zeros and
'   decimal places without trailing zeros, then compares the signs, the
'   lengths of the integer parts and the digits, the order reversed for
'   two negative numbers
'
' ERROR POLICY
'   None of its own: another form gives an undefined order
'
' DEPENDENCIES
'   LCR_API_Reconcile_SplitNumber
'
' NOTES
'   Typical call:
'
'       IsBelow = LCR_API_Reconcile_CompareDecimal(Value, Minimum) < 0
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_CompareDecimal"

    Dim FirstNegative           As Boolean      'First is below zero
    Dim SecondNegative          As Boolean      'Second is below zero
    Dim FirstInteger            As String       'Integer digits of First
    Dim SecondInteger           As String       'Integer digits of Second
    Dim FirstDecimals           As String       'Decimal places of First
    Dim SecondDecimals          As String       'Decimal places of Second
    Dim Order                   As Long         'Order of the magnitudes

'-------------------------------------------------------------------------------
' SPLIT THE NUMBERS
'-------------------------------------------------------------------------------
    'Read sign, integer digits and decimal places of each number
        LCR_API_Reconcile_SplitNumber First, FirstNegative, FirstInteger, FirstDecimals
        LCR_API_Reconcile_SplitNumber Second, SecondNegative, SecondInteger, SecondDecimals

'-------------------------------------------------------------------------------
' COMPARE THE NUMBERS
'-------------------------------------------------------------------------------
    'A negative number is below a number that is not
        If FirstNegative <> SecondNegative Then
            If FirstNegative Then
                LCR_API_Reconcile_CompareDecimal = -1
            Else
                LCR_API_Reconcile_CompareDecimal = 1
            End If
            Exit Function
        End If
    'Compare the magnitudes: a longer integer part is larger, then digit by digit
        If Len(FirstInteger) <> Len(SecondInteger) Then
            Order = Sgn(Len(FirstInteger) - Len(SecondInteger))
        Else
            Order = StrComp(FirstInteger, SecondInteger, vbBinaryCompare)
            If Order = 0 Then
                Order = StrComp(FirstDecimals, SecondDecimals, vbBinaryCompare)
            End If
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Reverse the order of two negative magnitudes
        If FirstNegative Then
            LCR_API_Reconcile_CompareDecimal = -Order
        Else
            LCR_API_Reconcile_CompareDecimal = Order
        End If

End Function

Private Sub LCR_API_Reconcile_SplitNumber( _
    ByVal Number As String, _
    ByRef Negative As Boolean, _
    ByRef IntegerDigits As String, _
    ByRef Decimals As String)
'
'-------------------------------------------------------------------------------
'                            SPLIT A DECIMAL NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Splits Number into its sign, its integer digits without leading zeros
'   and its decimal places without trailing zeros
'
' WHY THIS EXISTS
'   Two numbers compare by these three parts once the zeros that do not
'   change the value are gone
'
' INPUTS
'   Number
'     A number of the form -?digits(.digits)?
'
'   Negative
'     Output: True when Number is below zero
'
'   IntegerDigits
'     Output: the integer digits, without leading zeros
'
'   Decimals
'     Output: the decimal places, without trailing zeros
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Takes off the sign, splits at the point, then drops the leading zeros
'   of the integer part and the trailing zeros of the decimal places
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Zero, written in any way, is never negative and has empty parts, so
'   that every zero compares equal
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_SplitNumber"

    Dim PointAt                 As Long         'Position of the point; 0 for none
    Dim Position                As Long         'Digit being looked at

'-------------------------------------------------------------------------------
' SPLIT THE NUMBER
'-------------------------------------------------------------------------------
    'Take off the sign
        Negative = (Left$(Number, 1) = MINUS_SIGN)
        If Negative Then Number = Mid$(Number, 2)
    'Separate the integer digits from the decimal places
        PointAt = InStr(1, Number, DECIMAL_POINT, vbBinaryCompare)
        If PointAt = 0 Then
            IntegerDigits = Number
            Decimals = vbNullString
        Else
            IntegerDigits = Left$(Number, PointAt - 1)
            Decimals = Mid$(Number, PointAt + 1)
        End If
    'Drop the zeros that do not change the value, each run cut off once
        Position = 1
        Do While Position <= Len(IntegerDigits)
            If Mid$(IntegerDigits, Position, 1) <> "0" Then Exit Do
            Position = Position + 1
        Loop
        IntegerDigits = Mid$(IntegerDigits, Position)
        Position = Len(Decimals)
        Do While Position > 0
            If Mid$(Decimals, Position, 1) <> "0" Then Exit Do
            Position = Position - 1
        Loop
        Decimals = Left$(Decimals, Position)
    'Make every zero positive
        If Len(IntegerDigits) = 0 And Len(Decimals) = 0 Then Negative = False

End Sub

Public Function LCR_API_Reconcile_CompareCodePoints( _
    ByRef First As String, _
    ByRef Second As String) As Long
'
'-------------------------------------------------------------------------------
'                        COMPARE TWO TEXTS BY CODE POINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the order of two texts by Unicode code point, as Python
'   compares two str values
'
' WHY THIS EXISTS
'   The reference validator sorts groups and findings with Python, which
'   orders text by code point. VBA's binary comparison orders UTF-16 code
'   units, which differs only when a character above U+FFFF meets one from
'   U+E000 to U+FFFF
'
' INPUTS
'   First
'     The first text. Read only
'
'   Second
'     The second text. Read only
'
' RETURNS
'   -1 when First sorts before Second, 0 when the texts are equal, 1 when
'   First sorts after Second
'
' BEHAVIOR
'   Finds the first code unit where the texts differ. When one of the two
'   units is a surrogate, from U+D800 to U+DFFF, and the other is from
'   U+E000 to U+FFFF, the surrogate's character is the larger; otherwise
'   the larger unit is the larger character. A text that is the start of
'   the other comes first
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   The loop stops at the first difference, so two texts that differ early
'   cost little
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Reconcile.LCR_API_Reconcile_CompareCodePoints"

    Dim Shorter                 As Long         'Length of the shorter text
    Dim Position                As Long         'Code unit being compared
    Dim FirstUnit               As Long         'Unit of First at Position
    Dim SecondUnit              As Long         'Unit of Second at Position

'-------------------------------------------------------------------------------
' COMPARE THE UNITS
'-------------------------------------------------------------------------------
    'Return at once for equal texts
        If StrComp(First, Second, vbBinaryCompare) = 0 Then
            LCR_API_Reconcile_CompareCodePoints = 0
            Exit Function
        End If
    'Find the first unit that differs and order the two characters it starts
        Shorter = Len(First)
        If Len(Second) < Shorter Then Shorter = Len(Second)
        For Position = 1 To Shorter
            FirstUnit = AscW(Mid$(First, Position, 1)) And &HFFFF&
            SecondUnit = AscW(Mid$(Second, Position, 1)) And &HFFFF&
            If FirstUnit <> SecondUnit Then
                If FirstUnit >= &HD800& And FirstUnit <= &HDFFF& And SecondUnit >= &HE000& Then
                    LCR_API_Reconcile_CompareCodePoints = 1
                ElseIf SecondUnit >= &HD800& And SecondUnit <= &HDFFF& And FirstUnit >= &HE000& Then
                    LCR_API_Reconcile_CompareCodePoints = -1
                ElseIf FirstUnit < SecondUnit Then
                    LCR_API_Reconcile_CompareCodePoints = -1
                Else
                    LCR_API_Reconcile_CompareCodePoints = 1
                End If
                Exit Function
            End If
        Next Position

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'The shorter text, being the start of the other, comes first
        If Len(First) < Len(Second) Then
            LCR_API_Reconcile_CompareCodePoints = -1
        Else
            LCR_API_Reconcile_CompareCodePoints = 1
        End If

End Function

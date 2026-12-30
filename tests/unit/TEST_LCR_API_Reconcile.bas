Attribute VB_Name = "TEST_LCR_API_Reconcile"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_Reconcile
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of LCR_API_Reconcile: exact totals, totals by group, the
'   comparison of decimal numbers and the code-point order of texts
'
' WHY THIS EXISTS
'   The reconciliation totals of the report must equal, digit for digit,
'   those of exact_sum and total in tools/check_contract.py, and the groups
'   must come in Python's order
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_Reconcile_RunSuite runs four cases between BeginRun and
'   EndRun of TEST_LCR_Harness:
'     - exact-total: decimal places kept, values scaled across limbs,
'       carries across limbs, no value and unselected values
'     - group-totals: groups sorted by key, case kept apart, a chain of
'       case variants, every merge pass, code-point order, unselected
'       values left out
'     - compare-decimal: signs, zeros written in several ways, integer
'       lengths and decimal places
'     - code-points: a character above U+FFFF after one from U+E000, a
'       prefix, and equal texts
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_Reconcile, TEST_LCR_Harness
'
' NOTES
'   The expected totals are those Python's Decimal gives for the same
'   values. Run from the Immediate window:
'
'       TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_RunSuite
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-reconcile"    'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 4                    'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 21                   'Assertions of a complete run


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_Reconcile_RunSuite()

'
'-------------------------------------------------------------------------------
'                            RUN THE RECONCILE SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs every case of the suite in a fixed order and reports the outcome
'
' WHY THIS EXISTS
'   One entry point gives one complete, comparable log per run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Starts the run, runs the cases, then finishes the run with any error
'   that escaped a case
'
' ERROR POLICY
'   BeginRun's refusal propagates directly. EndRun re-raises an escaped
'   error unchanged, or raises ERR_TEST_FAILED when the run did not pass
'
' DEPENDENCIES
'   TEST_LCR_Harness.BeginRun, TEST_LCR_Harness.EndRun and the cases below
'
' NOTES
'   The log stays readable through TEST_LCR_Harness.LogText after the run
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_RunSuite"

    Dim ErrorNumber             As Long         'Escaped error number; 0 for none
    Dim ErrorSource             As String       'Escaped error source
    Dim ErrorDescription        As String       'Escaped error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the run; a refused start propagates
        TEST_LCR_Harness.BeginRun SUITE_NAME, "NORMAL", EXPECTED_CASES, EXPECTED_ASSERTIONS
    'Pass an error that escapes a case to EndRun
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' RUN THE CASES
'-------------------------------------------------------------------------------
    'Run every case in a fixed order
        TEST_LCR_API_Reconcile_CaseExactTotal
        TEST_LCR_API_Reconcile_CaseGroupTotals
        TEST_LCR_API_Reconcile_CaseCompareDecimal
        TEST_LCR_API_Reconcile_CaseCodePoints

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
FinishRun:
    'Finish the run, which raises its outcome
        On Error GoTo 0
        TEST_LCR_Harness.EndRun ErrorNumber, ErrorSource, ErrorDescription
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the escaped error
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Finish the run with it
        Resume FinishRun

End Sub

'
'-------------------------------------------------------------------------------
'
'                                     CASES
'
'-------------------------------------------------------------------------------
'

Private Sub TEST_LCR_API_Reconcile_CaseExactTotal()

'
'-------------------------------------------------------------------------------
'                              SUM VALUES EXACTLY
'-------------------------------------------------------------------------------
' PURPOSE
'   Exact totals keep every decimal place and every carry. 6 assertions
'
' WHY THIS EXISTS
'   A Double would round a total of 15-digit amounts and drop trailing
'   zeros; the report prints the exact Decimal sum
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sums each list of values, all selected unless the mask says otherwise,
'   and compares the total with Python's
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Reconcile_Total
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_CaseExactTotal"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "exact-total"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'The most decimal places are kept, trailing zeros included
        TEST_LCR_Harness.AssertEqualText "decimal-places", "9250.50", _
            TEST_LCR_API_Reconcile_Total("1250.00 8000.5", "11")
        TEST_LCR_Harness.AssertEqualText "tenths", "0.3", TEST_LCR_API_Reconcile_Total("0.1 0.2", "11")
    'Values short of the most decimal places by more than a limb
        TEST_LCR_Harness.AssertEqualText "shift-across-limbs", "8.500000000000000000001", _
            TEST_LCR_API_Reconcile_Total("0.000000000000000000001 1.5 7", "111")
    'A carry crosses limbs of nine digits
        TEST_LCR_Harness.AssertEqualText "carry", "1000000000000000.000000", _
            TEST_LCR_API_Reconcile_Total("999999999999999 0.999999 0.000001", "111")
    'No value sums to zero, and an unselected value is left out
        TEST_LCR_Harness.AssertEqualText "no-value", "0", TEST_LCR_API_Reconcile_Total(vbNullString, vbNullString)
        TEST_LCR_Harness.AssertEqualText "unselected", "5.00", TEST_LCR_API_Reconcile_Total("2 7.5 3.00", "101")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError  'It reads Err first; style-ignore: ErrorCapture

End Sub

Private Sub TEST_LCR_API_Reconcile_CaseGroupTotals()

'
'-------------------------------------------------------------------------------
'                              SUM VALUES BY GROUP
'-------------------------------------------------------------------------------
' PURPOSE
'   Totals by group come sorted by key, with keys that differ in case kept
'   apart. 6 assertions
'
' WHY THIS EXISTS
'   The report lists its totals by category in Python's sorted order, and a
'   Collection alone would merge keys that differ only in case
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Groups each list of values by its keys and compares the groups and
'   their totals with Python's
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Reconcile_Groups
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_CaseGroupTotals"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "group-totals"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Groups in key order, each with its exact total
        TEST_LCR_Harness.AssertEqualText "sorted-groups", "3: INFLOW/X=10.5 OUTFLOW/A=3 OUTFLOW/B=1.25", _
            TEST_LCR_API_Reconcile_Groups("1.25 10.5 1 2", "OUTFLOW/B INFLOW/X OUTFLOW/A OUTFLOW/A", "1111")
    'Keys that differ only in case are two groups, upper case first
        TEST_LCR_Harness.AssertEqualText "case-kept-apart", "2: A=1 a=2", _
            TEST_LCR_API_Reconcile_Groups("1 2", "A a", "11")
    'Four spellings of one key in a chain, one of them seen twice
        TEST_LCR_Harness.AssertEqualText "case-variant-chain", "4: AB=5 Ab=2 aB=5 ab=3", _
            TEST_LCR_API_Reconcile_Groups("1 2 3 4 5", "aB Ab ab aB AB", "11111")
    'Seven groups in reverse order go through every merge pass
        TEST_LCR_Harness.AssertEqualText "reverse-order", "7: a=7 b=6 c=5 d=4 e=3 f=2 g=1", _
            TEST_LCR_API_Reconcile_Groups("1 2 3 4 5 6 7", "g f e d c b a", "1111111")
    'A character above U+FFFF sorts after U+E000, which sorts after z
        TEST_LCR_Harness.AssertEqualText "code-point-order", _
            "3: z=3 " & ChrW$(&HE000&) & "=2 " & ChrW$(&HD83D&) & ChrW$(&HDE00&) & "=1", _
            TEST_LCR_API_Reconcile_Groups("1 2 3", ChrW$(&HD83D&) & ChrW$(&HDE00&) & " " & ChrW$(&HE000&) & " z", "111")
    'Unselected values make no group
        TEST_LCR_Harness.AssertEqualText "unselected", "1: B=4", _
            TEST_LCR_API_Reconcile_Groups("3 4", "A B", "01")

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError  'It reads Err first; style-ignore: ErrorCapture

End Sub

Private Sub TEST_LCR_API_Reconcile_CaseCompareDecimal()

'
'-------------------------------------------------------------------------------
'                            COMPARE DECIMAL NUMBERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Decimal numbers written as text compare by value. 5 assertions
'
' WHY THIS EXISTS
'   The amount check compares a value with the contract's minimum without
'   converting either through the Windows locale
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares pairs of numbers and checks the sign of each result
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Reconcile_CompareDecimal
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_CaseCompareDecimal"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "compare-decimal"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Zero written in three ways is one value
        TEST_LCR_Harness.AssertTrue "zeros-equal", LCR_API_Reconcile_CompareDecimal("-0", "0.00") = 0, _
            "-0 and 0.00 compare equal"
    'A longer integer part is larger, then the decimal places decide
        TEST_LCR_Harness.AssertTrue "integer-length", LCR_API_Reconcile_CompareDecimal("10", "9.99") = 1, _
            "10 is above 9.99"
        TEST_LCR_Harness.AssertTrue "decimal-places", LCR_API_Reconcile_CompareDecimal("1.05", "1.5") = -1, _
            "1.05 is below 1.5"
    'A negative number is below zero, and two negatives compare reversed
        TEST_LCR_Harness.AssertTrue "negative", LCR_API_Reconcile_CompareDecimal("-0.001", "0") = -1, _
            "-0.001 is below 0"
        TEST_LCR_Harness.AssertTrue "two-negatives", LCR_API_Reconcile_CompareDecimal("-10.5", "-10.4") = -1, _
            "-10.5 is below -10.4"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError  'It reads Err first; style-ignore: ErrorCapture

End Sub

Private Sub TEST_LCR_API_Reconcile_CaseCodePoints()

'
'-------------------------------------------------------------------------------
'                           ORDER TEXTS BY CODE POINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Texts order by Unicode code point, as Python orders str. 4 assertions
'
' WHY THIS EXISTS
'   VBA's binary comparison orders UTF-16 units, which puts a character
'   above U+FFFF before U+E000; Python puts it after
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Compares pairs of texts and checks the sign of each result
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Reconcile_CompareCodePoints
'
' NOTES
'   U+1F600 is the surrogate pair D83D DE00 in VBA
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_CaseCodePoints"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "code-points"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'A character above U+FFFF comes after U+E000, both ways round
        TEST_LCR_Harness.AssertTrue "above-bmp-after-private-use", _
            LCR_API_Reconcile_CompareCodePoints(ChrW$(&HD83D&) & ChrW$(&HDE00&), ChrW$(&HE000&)) = 1, _
            "U+1F600 sorts after U+E000"
        TEST_LCR_Harness.AssertTrue "private-use-before-above-bmp", _
            LCR_API_Reconcile_CompareCodePoints(ChrW$(&HE000&), ChrW$(&HD83D&) & ChrW$(&HDE00&)) = -1, _
            "U+E000 sorts before U+1F600"
    'A prefix comes first, and equal texts are equal
        TEST_LCR_Harness.AssertTrue "prefix", LCR_API_Reconcile_CompareCodePoints("EU-A", "EU-A-L1") = -1, _
            "EU-A sorts before EU-A-L1"
        TEST_LCR_Harness.AssertTrue "equal", LCR_API_Reconcile_CompareCodePoints("flows", "flows") = 0, _
            "flows equals flows"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError  'It reads Err first; style-ignore: ErrorCapture

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_API_Reconcile_Total( _
    ByVal ValueList As String, _
    ByVal Mask As String) As String
'
'-------------------------------------------------------------------------------
'                            TOTAL A LIST OF VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the exact total of the values of ValueList, separated by
'   spaces, whose character in Mask is "1"
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Values()        As String   'The values
    Dim Include()       As Boolean  'Which values to add
    Dim Count           As Long     'Number of values

'-------------------------------------------------------------------------------
' TOTAL
'-------------------------------------------------------------------------------
    'Read the list, then sum it
        Count = TEST_LCR_API_Reconcile_ReadList(ValueList, Mask, Values, Include)
        TEST_LCR_API_Reconcile_Total = LCR_API_Reconcile_ExactTotal(Values, Include, Count)

End Function

Private Function TEST_LCR_API_Reconcile_Groups( _
    ByVal ValueList As String, _
    ByVal KeyList As String, _
    ByVal Mask As String) As String
'
'-------------------------------------------------------------------------------
'                             TOTAL A LIST BY GROUP
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the group count and each group as key=total, for the values of
'   ValueList with the keys of KeyList, both separated by spaces
'
' WHY THIS EXISTS
'   Each assertion compares every group and its total in one text
'
' INPUTS
'   ValueList
'     The values, separated by spaces
'
'   KeyList
'     The key of each value, separated by spaces
'
'   Mask
'     "1" for each value to add, "0" for one to leave out
'
' RETURNS
'   The group count, a colon, then each group as key=total
'
' BEHAVIOR
'   Reads both lists, totals the values by key, then describes the groups
'   in the order they come
'
' ERROR POLICY
'   An error of the totals propagates to the case
'
' DEPENDENCIES
'   TEST_LCR_API_Reconcile_ReadList, LCR_API_Reconcile_GroupTotals
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_Groups"

    Dim Values()        As String   'The values
    Dim Keys()          As String   'Their keys
    Dim Include()       As Boolean  'Which values to add
    Dim GroupKeys()     As String   'The groups found
    Dim GroupSums()     As String   'Their totals
    Dim Count           As Long     'Number of values
    Dim GroupCount      As Long     'Number of groups
    Dim GroupIndex      As Long     'Group being described
    Dim Outcome         As String   'The description

'-------------------------------------------------------------------------------
' TOTAL
'-------------------------------------------------------------------------------
    'Read the lists, then group and describe them
        Count = TEST_LCR_API_Reconcile_ReadList(ValueList, Mask, Values, Include)
        TEST_LCR_API_Reconcile_ReadList KeyList, Mask, Keys, Include
        GroupCount = LCR_API_Reconcile_GroupTotals(Values, Keys, Include, Count, GroupKeys, GroupSums)
        Outcome = CStr(GroupCount) & ":"
        For GroupIndex = 1 To GroupCount
            Outcome = Outcome & " " & GroupKeys(GroupIndex) & "=" & GroupSums(GroupIndex)
        Next GroupIndex
        TEST_LCR_API_Reconcile_Groups = Outcome

End Function

Private Function TEST_LCR_API_Reconcile_ReadList( _
    ByVal List As String, _
    ByVal Mask As String, _
    ByRef Items() As String, _
    ByRef Include() As Boolean) As Long
'
'-------------------------------------------------------------------------------
'                           READ A LIST AND ITS MASK
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills Items from 1 with the words of List and Include with the "1"s of
'   Mask, and returns the number of words; 0 for an empty list
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Words()         As String   'The words of List, from 0
    Dim WordIndex       As Long     'Word being copied

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Copy each word and its flag
        If Len(List) = 0 Then Exit Function
        Words = Split(List, " ")
        ReDim Items(1 To UBound(Words) + 1)
        ReDim Include(1 To UBound(Words) + 1)
        For WordIndex = 0 To UBound(Words)
            Items(WordIndex + 1) = Words(WordIndex)
            Include(WordIndex + 1) = (Mid$(Mask, WordIndex + 1, 1) = "1")
        Next WordIndex
        TEST_LCR_API_Reconcile_ReadList = UBound(Words) + 1

End Function

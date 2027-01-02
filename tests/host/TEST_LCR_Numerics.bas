Attribute VB_Name = "TEST_LCR_Numerics"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_Numerics
'-------------------------------------------------------------------------------
' PURPOSE
'   Measures how each candidate arithmetic sums weighted synthetic amounts:
'   whether the record order changes the sum, and how long it takes
'
' WHY THIS EXISTS
'   The numerical policy of K-LCR chooses an arithmetic for amounts, sums
'   and quotients (#262). The choice needs figures from the supported host,
'   which only a run in Excel gives
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides TEST_LCR_Numerics_Report, which builds records from a fixed
'   generator, sums amount x factor with each option over the records in
'   their order and reversed, and returns one log line for each finding
'
' ERROR POLICY
'   An error propagates to the caller, except that of a measurement the
'   host cannot make, which is written on its line of the report
'
' DEPENDENCIES
'   LCR_API_Reconcile for the exact totals by group; Timer. No Excel
'   object, no file
'
' NOTES
'   It is a measurement, not a test of a calculation: it holds no
'   regulatory rule, and its amounts and factors are synthetic. It uses
'   Decimal, which the house style forbids in regulatory arithmetic without
'   a reviewed exception, because Decimal is one of the options measured.
'   LibreOffice on Linux has no CDec. tools/Run-KLCR-NumericsMeasure.ps1
'   runs it in Excel
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const SEED_START            As Double = 20270107      'First state of the generator
    Private Const SEED_FACTOR           As Double = 16807         'Multiplier of the generator
    Private Const SEED_MODULUS          As Double = 2147483647    'Modulus of the generator, 2^31 - 1

    Private Const MOST_DIGITS           As Long = 11              'Most digits of an amount in cents
    Private Const FEWEST_DIGITS         As Long = 3               'Fewest digits of an amount in cents

    Private Const FACTOR_LIST           As String = "0.03|0.05|0.1|0.2|0.25|0.4|0.5|1" 'Synthetic factors

    Private Const ROUNDS                As Long = 3               'Times each option is timed
    Private Const FAST_PASSES           As Long = 10              'Passes in a round of a fast option
    Private Const SECONDS_PER_DAY       As Double = 86400         'Seconds after which Timer starts again

    'The options, in the order they are measured
    Private Const OPTION_LIST           As String = _
        "double-order|double-sorted|double-compensated|decimal|exact-groups-double|exact-groups-decimal"

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private mSeed                       As Double        'State of the generator
    Private mCount                      As Long          'Number of records
    Private mAmounts()                  As Double        'Amount of each record, from 1
    Private mTexts()                    As String        'Amount of each record as contract text, from 1
    Private mFactorTexts()              As String        'Factor of each record as contract text, from 1
    Private mFactors()                  As Double        'Factor of each record, from 1
    Private mInclude()                  As Boolean       'Selection for the exact totals: every record


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Function TEST_LCR_Numerics_Report( _
    ByVal RecordCount As Long) As String
'
'-------------------------------------------------------------------------------
'                        MEASURE EACH ARITHMETIC OPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the measurement of every option over RecordCount synthetic
'   records, as log lines separated by line feeds
'
' WHY THIS EXISTS
'   One call gives the whole record that the decision of #262 needs
'
' INPUTS
'   RecordCount
'     The number of records to sum, 1 or more; the policy asks for 1000000
'
' RETURNS
'   The lines MEASURE, PARSE, one OPTION for each option, TIES and END,
'   with a period as decimal separator whatever the regional settings
'
' BEHAVIOR
'   - Builds the records: an amount of 3 to 11 digits in cents and one of
'     eight factors, the same on every host
'   - Times the reading of the amounts from text
'   - Measures each option of OPTION_LIST
'   - Writes how the host rounds ties and how far a quotient goes
'
' ERROR POLICY
'   An error propagates; a measurement that fails is reported on its line
'
' DEPENDENCIES
'   The internal procedures of this module
'
' NOTES
'   The arrays are released at the end
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_Report"

    Dim Report                  As String       'Lines of the report
    Dim OptionName              As Variant      'Option being measured

'-------------------------------------------------------------------------------
' BUILD THE RECORDS
'-------------------------------------------------------------------------------
    'Write the synthetic records
        TEST_LCR_Numerics_BuildRecords RecordCount
        Report = "MEASURE=numerics; version=1; records=" & CStr(RecordCount)

'-------------------------------------------------------------------------------
' MEASURE
'-------------------------------------------------------------------------------
    'Measure the reading of the amounts, each option and the ties
        Report = Report & vbLf & TEST_LCR_Numerics_MeasureParse()
        For Each OptionName In Split(OPTION_LIST, "|")
            Report = Report & vbLf & TEST_LCR_Numerics_MeasureOption(CStr(OptionName))
        Next OptionName
        Report = Report & vbLf & TEST_LCR_Numerics_MeasureTies()

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Release the records and close the report
        Erase mAmounts
        Erase mTexts
        Erase mFactorTexts
        Erase mFactors
        Erase mInclude
        TEST_LCR_Numerics_Report = Report & vbLf & "END=complete"

End Function

'
'-------------------------------------------------------------------------------
'
'                               SYNTHETIC RECORDS
'
'-------------------------------------------------------------------------------
'

Private Sub TEST_LCR_Numerics_BuildRecords( _
    ByVal RecordCount As Long)
'
'-------------------------------------------------------------------------------
'                          BUILD THE SYNTHETIC RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills the module's arrays with RecordCount amounts and factors
'
' WHY THIS EXISTS
'   Every run and every host must sum the same records, without a data file
'
' INPUTS
'   RecordCount
'     The number of records, 1 or more
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Draws for each record the number of digits, the digits in two parts and
'   the factor; the amount is a whole number of cents, so its text has two
'   decimal places
'
' ERROR POLICY
'   An error propagates
'
' DEPENDENCIES
'   TEST_LCR_Numerics_Draw
'
' NOTES
'   Every intermediate value is a whole number below 2^53, so a Double holds
'   it exactly. CStr of a whole Double writes no separator in any locale,
'   and Val reads a period in every locale
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_BuildRecords"

    Dim RecordIndex             As Long         'Record being written
    Dim FactorNames()           As String       'Factors to draw from, from 0
    Dim DigitCount              As Long         'Digits of the amount in cents
    Dim Cents                   As Double       'Amount in cents
    Dim Units                   As Double       'Whole currency units of the amount

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Size the arrays and start the generator
        mCount = RecordCount
        mSeed = SEED_START
        FactorNames = Split(FACTOR_LIST, "|")
        ReDim mAmounts(1 To mCount)
        ReDim mTexts(1 To mCount)
        ReDim mFactorTexts(1 To mCount)
        ReDim mFactors(1 To mCount)
        ReDim mInclude(1 To mCount)

'-------------------------------------------------------------------------------
' DRAW THE RECORDS
'-------------------------------------------------------------------------------
    'Draw the size, the digits and the factor of each record
        For RecordIndex = 1 To mCount
            DigitCount = FEWEST_DIGITS + CLng(TEST_LCR_Numerics_Draw(MOST_DIGITS - FEWEST_DIGITS + 1))
            Cents = TEST_LCR_Numerics_Draw(100000) * 1000000
            Cents = Cents + TEST_LCR_Numerics_Draw(1000000)
            Cents = Int(Cents / 10 ^ (MOST_DIGITS - DigitCount))
            Units = Int(Cents / 100)
            mTexts(RecordIndex) = CStr(Units) & "." & Right$("0" & CStr(Cents - Units * 100), 2)
            mAmounts(RecordIndex) = Val(mTexts(RecordIndex))
            mFactorTexts(RecordIndex) = FactorNames(CLng(TEST_LCR_Numerics_Draw(UBound(FactorNames) + 1)))
            mFactors(RecordIndex) = Val(mFactorTexts(RecordIndex))
            mInclude(RecordIndex) = True
        Next RecordIndex

End Sub

Private Function TEST_LCR_Numerics_Draw( _
    ByVal Limit As Double) As Double
'
'-------------------------------------------------------------------------------
'                              DRAW A WHOLE NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the next pseudo-random whole number from 0 to Limit - 1
'
' NOTES
'   The minimal standard generator, in Double because its products exceed a
'   Long; every product stays below 2^53
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Take the next state and reduce it to the range
        mSeed = mSeed * SEED_FACTOR
        mSeed = mSeed - Int(mSeed / SEED_MODULUS) * SEED_MODULUS
        TEST_LCR_Numerics_Draw = mSeed - Int(mSeed / Limit) * Limit

End Function

Private Sub TEST_LCR_Numerics_ReverseRecords()

'
'-------------------------------------------------------------------------------
'                              REVERSE THE RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Puts the records in the opposite order; a second call restores them
'
' WHY THIS EXISTS
'   The same sums must run over the same records in two orders, without the
'   cost of a second copy or of an index in the timed loops
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Exchanges the amounts and the factors, as Double and as text, from both
'   ends to the middle
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   mInclude holds one value for every record, so it stays as it is
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_ReverseRecords"

    Dim First                   As Long         'Record moving to the end
    Dim Last                    As Long         'Record moving to the start
    Dim Amount                  As Double       'Amount held during the exchange
    Dim Text                    As String       'Text held during the exchange

'-------------------------------------------------------------------------------
' EXCHANGE THE RECORDS
'-------------------------------------------------------------------------------
    'Exchange the records from both ends
        For First = 1 To mCount \ 2
            Last = mCount + 1 - First
            Amount = mAmounts(First)
            mAmounts(First) = mAmounts(Last)
            mAmounts(Last) = Amount
            Amount = mFactors(First)
            mFactors(First) = mFactors(Last)
            mFactors(Last) = Amount
            Text = mTexts(First)
            mTexts(First) = mTexts(Last)
            mTexts(Last) = Text
            Text = mFactorTexts(First)
            mFactorTexts(First) = mFactorTexts(Last)
            mFactorTexts(Last) = Text
        Next First

End Sub

'
'-------------------------------------------------------------------------------
'
'                                 MEASUREMENTS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_Numerics_MeasureParse() As String

'
'-------------------------------------------------------------------------------
'                      MEASURE THE READING OF THE AMOUNTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the PARSE line: the time to read every amount from its text as
'   Double and as Decimal, and how many Decimals two ways of reading them
'   give differently
'
' WHY THIS EXISTS
'   CDec of a text depends on the Windows locale. CDec(Val(text)) does not,
'   but goes through a Double: the count shows whether it stays exact
'
' INPUTS
'   None
'
' RETURNS
'   The line, ending in an error when the host has no Decimal
'
' BEHAVIOR
'   Times Val, then CDec(Val), then compares each CDec(Val) with the Decimal
'   built from the digits alone
'
' ERROR POLICY
'   The error of a Decimal conversion is written on the line
'
' DEPENDENCIES
'   TEST_LCR_Numerics_DecimalOf, TEST_LCR_Numerics_Elapsed
'
' NOTES
'   The handler reports the error instead of raising it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_MeasureParse"

    Dim Line                    As String       'Line being written
    Dim Started                 As Single       'Timer at the start of a step
    Dim RecordIndex             As Long         'Record being read
    Dim Amount                  As Double       'Amount as Double
    Dim Exact                   As Variant      'Amount as Decimal
    Dim Different               As Long         'Amounts the two ways read differently

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report a host without Decimal
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' TIME THE CONVERSIONS
'-------------------------------------------------------------------------------
    'Read every amount as Double
        Started = Timer
        For RecordIndex = 1 To mCount
            Amount = Val(mTexts(RecordIndex))
        Next RecordIndex
        Line = "PARSE=amounts; val_ms=" & CStr(TEST_LCR_Numerics_Elapsed(Started))
    'Read every amount as Decimal through a Double
        Started = Timer
        For RecordIndex = 1 To mCount
            Exact = CDec(Val(mTexts(RecordIndex)))
        Next RecordIndex
        Line = Line & "; decimal_ms=" & CStr(TEST_LCR_Numerics_Elapsed(Started))

'-------------------------------------------------------------------------------
' COMPARE THE TWO WAYS
'-------------------------------------------------------------------------------
    'Count the amounts that CDec(Val) does not read exactly
        For RecordIndex = 1 To mCount
            Exact = TEST_LCR_Numerics_DecimalOf(mTexts(RecordIndex))
            If CDec(Val(mTexts(RecordIndex))) <> Exact Then Different = Different + 1
        Next RecordIndex
        TEST_LCR_Numerics_MeasureParse = Line & "; decimal_different=" & CStr(Different)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Write the error in place of the figures
        TEST_LCR_Numerics_MeasureParse = Line & "; error=" & CStr(Err.Number)

End Function

Private Function TEST_LCR_Numerics_MeasureOption( _
    ByVal OptionName As String) As String
'
'-------------------------------------------------------------------------------
'                              MEASURE ONE OPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the OPTION line of one arithmetic
'
' WHY THIS EXISTS
'   Every option is measured in the same way, so that the lines compare
'
' INPUTS
'   OptionName
'     One name of OPTION_LIST
'
' RETURNS
'   The line: the sum of the records in their order and reversed, whether
'   the two are identical, whether each divided by the other reaches 1, and
'   the milliseconds of each round
'
' BEHAVIOR
'   Sums once in each order, then times ROUNDS rounds in the first order
'
' ERROR POLICY
'   The error of an arithmetic the host lacks is written on the line
'
' DEPENDENCIES
'   TEST_LCR_Numerics_Sum, TEST_LCR_Numerics_ReverseRecords,
'   TEST_LCR_Numerics_NumberText, TEST_LCR_Numerics_Elapsed
'
' NOTES
'   The handler reports the error instead of raising it; it is never met
'   while the records are reversed unless the first order passed. Timer
'   moves in steps of about 8 ms, hence the passes of the fast options. A
'   quotient below 1 stands for a ratio that misses a minimum it meets
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_MeasureOption"

    Dim Line                    As String       'Line being written
    Dim Forward                 As Variant      'Sum in record order
    Dim Backward                As Variant      'Sum in reversed order
    Dim Repeated                As Variant      'Sum of a timed pass
    Dim Started                 As Single       'Timer at the start of a round
    Dim Passes                  As Long         'Passes in a round
    Dim RoundIndex              As Long         'Round being timed
    Dim PassIndex               As Long         'Pass being run

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report an arithmetic that the host lacks
        On Error GoTo ErrorHandler
        Line = "OPTION=" & OptionName

'-------------------------------------------------------------------------------
' SUM IN BOTH ORDERS
'-------------------------------------------------------------------------------
    'Sum the records as they are, then reversed
        Forward = TEST_LCR_Numerics_Sum(OptionName)
        TEST_LCR_Numerics_ReverseRecords
        Backward = TEST_LCR_Numerics_Sum(OptionName)
        TEST_LCR_Numerics_ReverseRecords
    'Compare the two sums
        Line = Line & "; forward=" & TEST_LCR_Numerics_NumberText(Forward)
        Line = Line & "; reversed=" & TEST_LCR_Numerics_NumberText(Backward)
        Line = Line & "; identical=" & IIf(Forward = Backward, "YES", "NO")
        Line = Line & "; reaches_one=" & IIf(Forward / Backward >= 1 And Backward / Forward >= 1, "YES", "NO")

'-------------------------------------------------------------------------------
' TIME THE ROUNDS
'-------------------------------------------------------------------------------
    'Repeat a fast option within each round
        Passes = 1
        If OptionName = "double-order" Or OptionName = "double-compensated" Then Passes = FAST_PASSES
        Line = Line & "; passes=" & CStr(Passes) & "; ms="
        For RoundIndex = 1 To ROUNDS
            Started = Timer
            For PassIndex = 1 To Passes
                Repeated = TEST_LCR_Numerics_Sum(OptionName)
            Next PassIndex
            Line = Line & IIf(RoundIndex > 1, ",", vbNullString) & CStr(TEST_LCR_Numerics_Elapsed(Started))
        Next RoundIndex
        TEST_LCR_Numerics_MeasureOption = Line

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Write the error in place of the figures
        TEST_LCR_Numerics_MeasureOption = Line & "; error=" & CStr(Err.Number)

End Function

Private Function TEST_LCR_Numerics_MeasureTies() As String

'
'-------------------------------------------------------------------------------
'                        WRITE HOW THE HOST ROUNDS TIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the TIES line: what Round gives at half a unit, as Decimal and
'   as Double, and the digits of a Decimal quotient
'
' WHY THIS EXISTS
'   The rounding rule of the policy must be one the host applies
'
' INPUTS
'   None
'
' RETURNS
'   The line, ending in an error when the host has no Decimal
'
' BEHAVIOR
'   Rounds 0.125, 0.135 and 1.005 to two places with Round, as Double and as
'   Decimal, then half-up in Decimal, and divides 2 by 3 in Decimal
'
' ERROR POLICY
'   The error of a Decimal conversion is written on the line
'
' DEPENDENCIES
'   TEST_LCR_Numerics_DecimalOf, TEST_LCR_Numerics_NumberText
'
' NOTES
'   The handler reports the error instead of raising it. Half-even gives
'   0.12, 0.14 and 1.00; half-up gives 0.13, 0.14 and 1.01
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_MeasureTies"

    Dim Line                    As String       'Line being written
    Dim Tie                     As Variant      'Value at half a unit, as text

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Report a host without Decimal
        On Error GoTo ErrorHandler
        Line = "TIES=round2"

'-------------------------------------------------------------------------------
' ROUND THE TIES
'-------------------------------------------------------------------------------
    'Round each tie as Double, then as Decimal
        For Each Tie In Array("0.125", "0.135", "1.005")
            Line = Line & "; double_" & Tie & "=" & TEST_LCR_Numerics_NumberText(Round(Val(Tie), 2))
        Next Tie
        For Each Tie In Array("0.125", "0.135", "1.005")
            Line = Line & "; decimal_" & Tie & "=" & _
                TEST_LCR_Numerics_NumberText(Round(TEST_LCR_Numerics_DecimalOf(CStr(Tie)), 2))
        Next Tie
    'Round each tie half-up, as the policy asks
        For Each Tie In Array("0.125", "0.135", "1.005")
            Line = Line & "; half_up_" & Tie & "=" & TEST_LCR_Numerics_NumberText( _
                Int(TEST_LCR_Numerics_DecimalOf(CStr(Tie)) * CDec(100) + CDec(0.5)) / CDec(100))
        Next Tie
    'Write the digits of a quotient that does not end
        Line = Line & "; decimal_2/3=" & TEST_LCR_Numerics_NumberText(CDec(2) / CDec(3))
        TEST_LCR_Numerics_MeasureTies = Line

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Write the error in place of the figures
        TEST_LCR_Numerics_MeasureTies = Line & "; error=" & CStr(Err.Number)

End Function

'
'-------------------------------------------------------------------------------
'
'                                     SUMS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_Numerics_Sum( _
    ByVal OptionName As String) As Variant
'
'-------------------------------------------------------------------------------
'                        SUM THE RECORDS WITH ONE OPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of amount x factor over the records, in the arithmetic
'   of OptionName
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Call the sum of the option
        Select Case OptionName
            Case "double-order"
                TEST_LCR_Numerics_Sum = TEST_LCR_Numerics_SumOrder()
            Case "double-sorted"
                TEST_LCR_Numerics_Sum = TEST_LCR_Numerics_SumSorted()
            Case "double-compensated"
                TEST_LCR_Numerics_Sum = TEST_LCR_Numerics_SumCompensated()
            Case "decimal"
                TEST_LCR_Numerics_Sum = TEST_LCR_Numerics_SumDecimal()
            Case Else
                TEST_LCR_Numerics_Sum = TEST_LCR_Numerics_SumGroups(OptionName = "exact-groups-decimal")
        End Select

End Function

Private Function TEST_LCR_Numerics_SumOrder() As Double

'
'-------------------------------------------------------------------------------
'                          SUM DOUBLES IN RECORD ORDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum as the prototype computes it: Double, record by record
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim RecordIndex             As Long         'Record being added
    Dim Total                   As Double       'Sum so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Add each weighted amount
        For RecordIndex = 1 To mCount
            Total = Total + mAmounts(RecordIndex) * mFactors(RecordIndex)
        Next RecordIndex
        TEST_LCR_Numerics_SumOrder = Total

End Function

Private Function TEST_LCR_Numerics_SumSorted() As Double

'
'-------------------------------------------------------------------------------
'                          SUM DOUBLES SORTED BY VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum in Double of the weighted amounts sorted from the
'   smallest, an order that does not depend on the records'
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Weighted()              As Double       'Weighted amounts
    Dim RecordIndex             As Long         'Record being added
    Dim Total                   As Double       'Sum so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Weight the amounts and sort them
        ReDim Weighted(1 To mCount)
        For RecordIndex = 1 To mCount
            Weighted(RecordIndex) = mAmounts(RecordIndex) * mFactors(RecordIndex)
        Next RecordIndex
        TEST_LCR_Numerics_SortValues Weighted, 1, mCount
    'Add them from the smallest
        For RecordIndex = 1 To mCount
            Total = Total + Weighted(RecordIndex)
        Next RecordIndex
        TEST_LCR_Numerics_SumSorted = Total

End Function

Private Sub TEST_LCR_Numerics_SortValues( _
    ByRef Values() As Double, _
    ByVal First As Long, _
    ByVal Last As Long)
'
'-------------------------------------------------------------------------------
'                             SORT VALUES IN PLACE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sorts Values from First to Last, smallest first, with a quicksort
'
' WHY THIS EXISTS
'   VBA has no sort, and the option double-sorted needs one
'
' INPUTS
'   Values
'     The values to sort. Changed in place
'
'   First
'     The first index to sort
'
'   Last
'     The last index to sort
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Splits around the middle value, then sorts each part
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   Itself
'
' NOTES
'   The synthetic amounts hold no order that makes the middle value a bad
'   choice
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_SortValues"

    Dim Low                     As Long         'Index moving up
    Dim High                    As Long         'Index moving down
    Dim Middle                  As Double       'Value the parts are split around
    Dim Held                    As Double       'Value held during the exchange

'-------------------------------------------------------------------------------
' SPLIT AROUND THE MIDDLE VALUE
'-------------------------------------------------------------------------------
    'Move the smaller values before the larger ones
        Low = First
        High = Last
        Middle = Values((First + Last) \ 2)
        Do While Low <= High
            Do While Values(Low) < Middle
                Low = Low + 1
            Loop
            Do While Values(High) > Middle
                High = High - 1
            Loop
            If Low <= High Then
                Held = Values(Low)
                Values(Low) = Values(High)
                Values(High) = Held
                Low = Low + 1
                High = High - 1
            End If
        Loop

'-------------------------------------------------------------------------------
' SORT EACH PART
'-------------------------------------------------------------------------------
    'Sort the parts that hold more than one value
        If First < High Then TEST_LCR_Numerics_SortValues Values, First, High
        If Low < Last Then TEST_LCR_Numerics_SortValues Values, Low, Last

End Sub

Private Function TEST_LCR_Numerics_SumCompensated() As Double

'
'-------------------------------------------------------------------------------
'                        SUM DOUBLES WITH A COMPENSATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum in Double, in record order, with the digits each
'   addition loses added back at the end
'
' WHY THIS EXISTS
'   A compensation makes the sum depend far less on the record order, but
'   nothing proves that it never does
'
' INPUTS
'   None
'
' RETURNS
'   The compensated sum
'
' BEHAVIOR
'   Neumaier's form of the compensated sum
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   No amount is negative, so a comparison of the operands shows which one
'   loses its digits. The products are rounded before they are added
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_SumCompensated"

    Dim RecordIndex             As Long         'Record being added
    Dim Weighted                As Double       'Weighted amount
    Dim Total                   As Double       'Sum so far
    Dim NextTotal               As Double       'Sum with the amount
    Dim Lost                    As Double       'Digits lost so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Add each weighted amount and keep what the addition loses
        For RecordIndex = 1 To mCount
            Weighted = mAmounts(RecordIndex) * mFactors(RecordIndex)
            NextTotal = Total + Weighted
            If Total >= Weighted Then
                Lost = Lost + ((Total - NextTotal) + Weighted)
            Else
                Lost = Lost + ((Weighted - NextTotal) + Total)
            End If
            Total = NextTotal
        Next RecordIndex
        TEST_LCR_Numerics_SumCompensated = Total + Lost

End Function

Private Function TEST_LCR_Numerics_SumDecimal() As Variant

'
'-------------------------------------------------------------------------------
'                         SUM DECIMALS IN RECORD ORDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum in Decimal, each amount and factor converted from its
'   Double
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim RecordIndex             As Long         'Record being added
    Dim Total                   As Variant      'Sum so far, a Decimal

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Add each weighted amount
        Total = CDec(0)
        For RecordIndex = 1 To mCount
            Total = Total + CDec(mAmounts(RecordIndex)) * CDec(mFactors(RecordIndex))
        Next RecordIndex
        TEST_LCR_Numerics_SumDecimal = Total

End Function

Private Function TEST_LCR_Numerics_SumGroups( _
    ByVal InDecimal As Boolean) As Variant
'
'-------------------------------------------------------------------------------
'                          SUM EXACT TOTALS BY FACTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sum of each factor's exact total multiplied once by the
'   factor, in Decimal or in Double
'
' WHY THIS EXISTS
'   The workbook already sums amounts exactly, digit by digit, for its
'   reconciliation. With one exact total for each factor the order of the
'   records does not reach the arithmetic that follows
'
' INPUTS
'   InDecimal
'     True to weight and add the totals in Decimal, False in Double
'
' RETURNS
'   The sum, a Decimal or a Double
'
' BEHAVIOR
'   Sums the amounts by factor, then weights and adds the totals in the
'   order of the groups
'
' ERROR POLICY
'   An error propagates, that of a host without Decimal included
'
' DEPENDENCIES
'   LCR_API_Reconcile_GroupTotals, TEST_LCR_Numerics_DecimalOf
'
' NOTES
'   The groups come sorted by key, so their order never depends on the
'   records
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Numerics.TEST_LCR_Numerics_SumGroups"

    Dim GroupKeys()             As String       'Factor of each group
    Dim GroupSums()             As String       'Exact total of each group
    Dim GroupCount              As Long         'Groups found
    Dim GroupIndex              As Long         'Group being added
    Dim Total                   As Variant      'Sum so far

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Sum the amounts by factor, digit by digit
        GroupCount = LCR_API_Reconcile_GroupTotals(mTexts, mFactorTexts, mInclude, mCount, GroupKeys, GroupSums)
    'Weight and add the totals
        Total = CDbl(0)
        If InDecimal Then Total = CDec(0)
        For GroupIndex = 1 To GroupCount
            If InDecimal Then
                Total = Total + TEST_LCR_Numerics_DecimalOf(GroupSums(GroupIndex)) * _
                    TEST_LCR_Numerics_DecimalOf(GroupKeys(GroupIndex))
            Else
                Total = Total + Val(GroupSums(GroupIndex)) * Val(GroupKeys(GroupIndex))
            End If
        Next GroupIndex
        TEST_LCR_Numerics_SumGroups = Total

End Function

'
'-------------------------------------------------------------------------------
'
'                                  CONVERSIONS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_Numerics_DecimalOf( _
    ByVal Text As String) As Variant
'
'-------------------------------------------------------------------------------
'                        READ A DECIMAL FROM ITS DIGITS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the Decimal of a number in the contract's form, whatever the
'   regional settings
'
' NOTES
'   CDec reads digits alone in the same way in every locale; the division by
'   a power of ten is exact up to 28 digits
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim PointAt                 As Long         'Position of the period; 0 for none
    Dim Value                   As Variant      'Number being built, a Decimal
    Dim Place                   As Long         'Decimal place being moved

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Read the digits without the period
        PointAt = InStr(1, Text, ".", vbBinaryCompare)
        Value = CDec(Replace(Text, ".", vbNullString))
    'Divide by ten for each decimal place
        If PointAt > 0 Then
            For Place = 1 To Len(Text) - PointAt
                Value = Value / CDec(10)
            Next Place
        End If
        TEST_LCR_Numerics_DecimalOf = Value

End Function

Private Function TEST_LCR_Numerics_NumberText( _
    ByVal Value As Variant) As String
'
'-------------------------------------------------------------------------------
'                                WRITE A NUMBER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a number that is zero or more as text, with a period in every
'   locale
'
' NOTES
'   A Double is written as its whole part and its fraction: Str$ gives 15
'   digits, too few for the whole number at once, and enough for each part
'   of the sums measured here
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Whole                   As Double       'Whole part of a Double
    Dim Fraction                As String       'Fraction of a Double as text

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write a Decimal in full, with a period for the locale's separator
        If VarType(Value) = vbDecimal Then
            TEST_LCR_Numerics_NumberText = Replace(CStr(Value), Mid$(CStr(1.5), 2, 1), ".")
            Exit Function
        End If
    'Write a Double in two parts
        Whole = Int(Value)
        Fraction = Trim$(Str$(Value - Whole))
        If Left$(Fraction, 1) = "0" Then Fraction = Mid$(Fraction, 2)
        TEST_LCR_Numerics_NumberText = CStr(Whole) & Fraction

End Function

Private Function TEST_LCR_Numerics_Elapsed( _
    ByVal Started As Single) As Long
'
'-------------------------------------------------------------------------------
'                        MEASURE THE TIME SINCE A START
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the whole milliseconds since Started, a value of Timer
'
' NOTES
'   Timer starts again from 0 at midnight; a run that crosses midnight gets
'   a day added
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Seconds                 As Double       'Seconds since the start

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count the seconds, across midnight when needed
        Seconds = Timer - Started
        If Seconds < 0 Then Seconds = Seconds + SECONDS_PER_DAY
        TEST_LCR_Numerics_Elapsed = CLng(Seconds * 1000)

End Function

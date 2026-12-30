Attribute VB_Name = "TEST_LCR_API_Csv"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_Csv
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of LCR_API_Csv: records, fields and lines of valid text, and
'   every syntax problem with its line
'
' WHY THIS EXISTS
'   The parser must split a file exactly as split_records of
'   tools/check_contract.py does, so that the workbook reports the same
'   records, lines and LCR-SYNTAX findings
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_Csv_RunSuite runs three cases between BeginRun and EndRun
'   of TEST_LCR_Harness:
'     - records-and-lines: LF and CRLF records, quoted fields with a ";",
'       a doubled quote and a line feed, and empty fields
'     - end-of-text: an empty text, a missing last line end, a last
'       record of one empty quoted field, and a blank line
'     - syntax-problems: each of the four problems, with its line
'   Each assertion compares one outcome text: "ok", the record count and
'   each record as its line and its fields between brackets, or "problem"
'   with the line and the reason
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_Csv, TEST_LCR_Harness
'
' NOTES
'   The expected outcomes are those of split_records for the same text.
'   Run from the Immediate window:
'
'       TEST_LCR_API_Csv.TEST_LCR_API_Csv_RunSuite
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-csv"          'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 3                    'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 15                   'Assertions of a complete run


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_Csv_RunSuite()

'
'-------------------------------------------------------------------------------
'                               RUN THE CSV SUITE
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
    Const PROC_NAME             As String = "TEST_LCR_API_Csv.TEST_LCR_API_Csv_RunSuite"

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
        TEST_LCR_API_Csv_CaseRecordsAndLines
        TEST_LCR_API_Csv_CaseEndOfText
        TEST_LCR_API_Csv_CaseSyntaxProblems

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

Private Sub TEST_LCR_API_Csv_CaseRecordsAndLines()

'
'-------------------------------------------------------------------------------
'                         SPLIT RECORDS AND COUNT LINES
'-------------------------------------------------------------------------------
' PURPOSE
'   Valid text splits into its records and fields, each record on its
'   physical line. 5 assertions
'
' WHY THIS EXISTS
'   The findings name the physical line of a record, which a line feed
'   inside a quoted field moves on
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Parses each text and compares the outcome with its expected records
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Csv_Outcome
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
    Const PROC_NAME As String = "TEST_LCR_API_Csv.TEST_LCR_API_Csv_CaseRecordsAndLines"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "records-and-lines"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Records ended by LF and by CRLF
        TEST_LCR_Harness.AssertEqualText "lf-records", "ok 2: 1[a|b] 2[c|d]", _
            TEST_LCR_API_Csv_Outcome("a;b" & vbLf & "c;d" & vbLf)
        TEST_LCR_Harness.AssertEqualText "crlf-records", "ok 2: 1[a|b] 2[c|d]", _
            TEST_LCR_API_Csv_Outcome("a;b" & vbCrLf & "c;d" & vbCrLf)
    'Quoted fields keep a delimiter and turn a doubled quote into one
        TEST_LCR_Harness.AssertEqualText "quoted-fields", "ok 1: 1[x;y|say ""hi""|]", _
            TEST_LCR_API_Csv_Outcome("""x;y"";""say """"hi"""""";""""")
    'A line feed inside quotes moves the next record to a later line
        TEST_LCR_Harness.AssertEqualText "line-feed-in-quotes", "ok 2: 1[p" & vbLf & "q|r] 3[s]", _
            TEST_LCR_API_Csv_Outcome("""p" & vbLf & "q"";r" & vbLf & "s")
    'Empty fields are kept, and a CR inside quotes is part of the value
        TEST_LCR_Harness.AssertEqualText "empty-fields", "ok 1: 1[|a" & vbCr & "|]", _
            TEST_LCR_API_Csv_Outcome(";""a" & vbCr & """;")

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

Private Sub TEST_LCR_API_Csv_CaseEndOfText()

'
'-------------------------------------------------------------------------------
'                          READ TO THE END OF THE TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   The end of the text ends the last record as the reference does,
'   including its two edge cases. 5 assertions
'
' WHY THIS EXISTS
'   A file need not end with a line end, and the reference drops a last
'   record made of one empty quoted field
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Parses each text and compares the outcome with its expected records
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Csv_Outcome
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
    Const PROC_NAME As String = "TEST_LCR_API_Csv.TEST_LCR_API_Csv_CaseEndOfText"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "end-of-text"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'An empty text has no record
        TEST_LCR_Harness.AssertEqualText "empty-text", "ok 0:", TEST_LCR_API_Csv_Outcome(vbNullString)
    'A last record without its line end is still a record
        TEST_LCR_Harness.AssertEqualText "no-last-line-end", "ok 2: 1[h] 2[v]", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & "v")
    'A last record of one empty quoted field is dropped, one after a ";" is not
        TEST_LCR_Harness.AssertEqualText "last-empty-quoted", "ok 1: 1[h]", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & """""")
        TEST_LCR_Harness.AssertEqualText "last-after-delimiter", "ok 2: 1[h] 2[a|]", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & "a;""""")
    'A blank line is a record of one empty field
        TEST_LCR_Harness.AssertEqualText "blank-line", "ok 3: 1[h] 2[] 3[v]", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & vbLf & "v" & vbLf)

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

Private Sub TEST_LCR_API_Csv_CaseSyntaxProblems()

'
'-------------------------------------------------------------------------------
'                          REPORT EACH SYNTAX PROBLEM
'-------------------------------------------------------------------------------
' PURPOSE
'   Each syntax problem is reported with the reference's wording and
'   line. 5 assertions
'
' WHY THIS EXISTS
'   LCR-SYNTAX carries the line of the problem; an unclosed quote is
'   reported on the line of its record
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Parses each text and compares the outcome with its expected problem
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Csv_Outcome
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
    Const PROC_NAME As String = "TEST_LCR_API_Csv.TEST_LCR_API_Csv_CaseSyntaxProblems"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "syntax-problems"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'A CR not followed by LF outside quotes
        TEST_LCR_Harness.AssertEqualText "lone-carriage-return", _
            "problem 2: a carriage return outside a quoted field", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & "a" & vbCr & "b")
    'Text after a closing quote, on the line the quoted field ends on
        TEST_LCR_Harness.AssertEqualText "text-after-quote", "problem 2: text after a closing quote", _
            TEST_LCR_API_Csv_Outcome("""a" & vbLf & "b""c")
    'A quote inside an unquoted field
        TEST_LCR_Harness.AssertEqualText "quote-in-unquoted", "problem 1: a quote inside an unquoted field", _
            TEST_LCR_API_Csv_Outcome("ab""c")
    'A quote never closed, on the line its record starts on
        TEST_LCR_Harness.AssertEqualText "unclosed-quote", "problem 2: a quoted field is not closed", _
            TEST_LCR_API_Csv_Outcome("h" & vbLf & """a" & vbLf & "b")
    'A doubled quote at the very end does not close the field
        TEST_LCR_Harness.AssertEqualText "doubled-quote-at-end", "problem 1: a quoted field is not closed", _
            TEST_LCR_API_Csv_Outcome("""a""""")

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

Private Function TEST_LCR_API_Csv_Outcome( _
    ByVal Text As String) As String
'
'-------------------------------------------------------------------------------
'                         DESCRIBE THE PARSE OF A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Parses Text and returns "ok", the record count and each record as its
'   line and its fields between brackets joined by "|", or "problem", the
'   line and the reason
'
' WHY THIS EXISTS
'   Each assertion compares a whole parse in one text
'
' INPUTS
'   Text
'     The text to parse
'
' RETURNS
'   The description of the parse
'
' BEHAVIOR
'   Parses the text, then describes the problem or every record in order
'
' ERROR POLICY
'   An error of the parser propagates to the case
'
' DEPENDENCIES
'   LCR_API_Csv_ParseText, TEST_LCR_API_Csv_JoinFields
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
    Const PROC_NAME     As String = "TEST_LCR_API_Csv.TEST_LCR_API_Csv_Outcome"

    Dim Fields()        As String   'Every field
    Dim FirstField()    As Long     'First field of each record
    Dim FieldCounts()   As Long     'Field count of each record
    Dim Lines()         As Long     'Line of each record
    Dim RecordCount     As Long     'Records found
    Dim Problem         As String   'Syntax problem
    Dim ProblemLine     As Long     'Its line
    Dim RecordIndex     As Long     'Record being described
    Dim Outcome         As String   'The description

'-------------------------------------------------------------------------------
' DESCRIBE
'-------------------------------------------------------------------------------
    'Describe a problem, or every record with its fields
        If Not LCR_API_Csv_ParseText(Text, Fields, FirstField, FieldCounts, Lines, RecordCount, _
            Problem, ProblemLine) Then
            TEST_LCR_API_Csv_Outcome = "problem " & CStr(ProblemLine) & ": " & Problem
            Exit Function
        End If
        Outcome = "ok " & CStr(RecordCount) & ":"
        For RecordIndex = 0 To RecordCount - 1
            Outcome = Outcome & " " & CStr(Lines(RecordIndex)) & "[" & TEST_LCR_API_Csv_JoinFields(Fields, _
                FirstField(RecordIndex), FieldCounts(RecordIndex)) & "]"
        Next RecordIndex
        TEST_LCR_API_Csv_Outcome = Outcome

End Function

Private Function TEST_LCR_API_Csv_JoinFields( _
    ByRef Fields() As String, _
    ByVal FirstIndex As Long, _
    ByVal Count As Long) As String
'
'-------------------------------------------------------------------------------
'                          JOIN THE FIELDS OF A RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Count fields from FirstIndex joined by "|"
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim FieldIndex      As Long     'Field being joined

'-------------------------------------------------------------------------------
' JOIN
'-------------------------------------------------------------------------------
    'Join the fields in order
        For FieldIndex = FirstIndex To FirstIndex + Count - 1
            If FieldIndex > FirstIndex Then
                TEST_LCR_API_Csv_JoinFields = TEST_LCR_API_Csv_JoinFields & "|"
            End If
            TEST_LCR_API_Csv_JoinFields = TEST_LCR_API_Csv_JoinFields & Fields(FieldIndex)
        Next FieldIndex

End Function

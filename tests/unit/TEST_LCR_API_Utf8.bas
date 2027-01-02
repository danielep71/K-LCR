Attribute VB_Name = "TEST_LCR_API_Utf8"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_Utf8
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of LCR_API_Utf8: valid text, empty input, every kind of
'   ill-formed sequence and the NUL character
'
' WHY THIS EXISTS
'   The decoder must accept and reject exactly what the reference validator
'   tools/check_contract.py accepts and rejects, with the same offset, so
'   that the workbook gives the same LCR-ENCODING findings
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_Utf8_RunSuite runs five cases between BeginRun and EndRun
'   of TEST_LCR_Harness:
'     - valid-text: ASCII, a byte-order mark, two-, three- and four-byte
'       sequences, U+10FFFF and a CRLF
'     - empty-input: an undimensioned array, an empty array and a file
'       that holds only a byte-order mark
'     - invalid-sequences: a bad continuation, overlong forms, a
'       surrogate, a value above U+10FFFF, a cut-off sequence, a lone
'       continuation byte and an invalid byte after a byte-order mark
'     - nul-character: a NUL, and a NUL followed by an invalid byte
'     - encode-text: the empty text, one to four bytes per code point,
'       U+10FFFF, a round trip and a lone surrogate
'   Each decoding assertion compares one outcome text: "text=" and the
'   decoded text, or "problem=" and the reason; each encoding assertion
'   compares the bytes written in hexadecimal
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_Utf8, TEST_LCR_Harness
'
' NOTES
'   The expected outcomes are those of decode() in tools/check_contract.py
'   for the same bytes, which uses Python's strict UTF-8 decoder; the
'   expected encodings are those of str.encode("utf-8"), and for a lone
'   surrogate of str.encode("utf-8", "surrogatepass"). Run from
'   the Immediate window:
'
'       TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_RunSuite
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-utf8"     'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 5                'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 24               'Assertions of a complete run

    'The prefix of an invalid-byte problem, followed by the offset
    Private Const INVALID_AT            As String = "problem=not valid UTF-8 at byte "  'Expected text


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_Utf8_RunSuite()

'
'-------------------------------------------------------------------------------
'                              RUN THE UTF-8 SUITE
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
    Const PROC_NAME             As String = "TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_RunSuite"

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
        TEST_LCR_API_Utf8_CaseValidText
        TEST_LCR_API_Utf8_CaseEmptyInput
        TEST_LCR_API_Utf8_CaseInvalidSequences
        TEST_LCR_API_Utf8_CaseNulCharacter
        TEST_LCR_API_Utf8_CaseEncodeText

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

Private Sub TEST_LCR_API_Utf8_CaseValidText()

'
'-------------------------------------------------------------------------------
'                               DECODE VALID TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Valid input of each sequence length decodes to its text. 5 assertions
'
' WHY THIS EXISTS
'   Each sequence length has its own decoding path; each needs one input
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Decodes each input and compares the outcome with its expected text
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Utf8_Outcome
'
' NOTES
'   The four-byte sequence F0 9F 98 80 is U+1F600, a surrogate pair in VBA
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_CaseValidText"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "valid-text"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Compare the outcome of each input
        TEST_LCR_Harness.AssertEqualText "ascii", "text=run", _
            TEST_LCR_API_Utf8_Outcome("72 75 6e")
        TEST_LCR_Harness.AssertEqualText "byte-order-mark", "text=A", _
            TEST_LCR_API_Utf8_Outcome("ef bb bf 41")
        TEST_LCR_Harness.AssertEqualText "two-three-four-bytes", _
            "text=" & ChrW$(&HE9&) & ChrW$(&H20AC&) & ChrW$(&HD83D&) & ChrW$(&HDE00&), _
            TEST_LCR_API_Utf8_Outcome("c3 a9 e2 82 ac f0 9f 98 80")
        TEST_LCR_Harness.AssertEqualText "highest-code-point", _
            "text=" & ChrW$(&HDBFF&) & ChrW$(&HDFFF&), _
            TEST_LCR_API_Utf8_Outcome("f4 8f bf bf")
        TEST_LCR_Harness.AssertEqualText "crlf", "text=a" & vbCr & vbLf & "b", _
            TEST_LCR_API_Utf8_Outcome("61 0d 0a 62")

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

Private Sub TEST_LCR_API_Utf8_CaseEmptyInput()

'
'-------------------------------------------------------------------------------
'                              DECODE EMPTY INPUT
'-------------------------------------------------------------------------------
' PURPOSE
'   An undimensioned array, an empty array and a byte-order mark alone all
'   decode to the empty text. 3 assertions
'
' WHY THIS EXISTS
'   An empty file is valid input with no record; the decoder must not fail on it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Decodes each form of empty input and checks that it gives the empty text
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Utf8_DecodeBytes, TEST_LCR_API_Utf8_Outcome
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
    Const PROC_NAME As String = "TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_CaseEmptyInput"

    Dim NeverSized()    As Byte     'An array never dimensioned
    Dim EmptyBytes()    As Byte     'An array with no element
    Dim Text            As String   'Decoded text
    Dim Problem         As String   'Reason for a rejection
    Dim Decoded         As Boolean  'Whether the input decoded

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "empty-input"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Decode both forms of an empty array
        Decoded = LCR_API_Utf8_DecodeBytes(NeverSized, Text, Problem)
        TEST_LCR_Harness.AssertTrue "undimensioned-array", Decoded And Len(Text) = 0, _
            "decoded=" & CStr(Decoded) & "; problem=" & Problem
        EmptyBytes = vbNullString
        Decoded = LCR_API_Utf8_DecodeBytes(EmptyBytes, Text, Problem)
        TEST_LCR_Harness.AssertTrue "empty-array", Decoded And Len(Text) = 0, _
            "decoded=" & CStr(Decoded) & "; problem=" & Problem
    'Decode a byte-order mark alone
        TEST_LCR_Harness.AssertEqualText "byte-order-mark-only", "text=", _
            TEST_LCR_API_Utf8_Outcome("ef bb bf")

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

Private Sub TEST_LCR_API_Utf8_CaseInvalidSequences()

'
'-------------------------------------------------------------------------------
'                           REJECT INVALID SEQUENCES
'-------------------------------------------------------------------------------
' PURPOSE
'   Each kind of ill-formed sequence is rejected at the offset of its first
'   byte, counted after any byte-order mark. 9 assertions
'
' WHY THIS EXISTS
'   The forms that a lenient decoder accepts (overlong forms, surrogates,
'   values above U+10FFFF) are the ones that would let the workbook accept
'   a file the reference validator rejects
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Decodes each input and compares the outcome with the problem and
'   offset that the reference validator reports
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Utf8_Outcome
'
' NOTES
'   The offsets were taken from decode() in tools/check_contract.py
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_CaseInvalidSequences"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "invalid-sequences"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'A continuation byte out of range, after one valid byte
        TEST_LCR_Harness.AssertEqualText "bad-continuation", INVALID_AT & "1", _
            TEST_LCR_API_Utf8_Outcome("41 c3 28")
    'Overlong forms of two, three and four bytes
        TEST_LCR_Harness.AssertEqualText "overlong-two-bytes", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("c0 af")
        TEST_LCR_Harness.AssertEqualText "overlong-three-bytes", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("e0 80 af")
        TEST_LCR_Harness.AssertEqualText "overlong-four-bytes", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("f0 80 80 80")
    'A surrogate code point and a value above U+10FFFF
        TEST_LCR_Harness.AssertEqualText "surrogate", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("ed a0 80")
        TEST_LCR_Harness.AssertEqualText "above-highest", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("f4 90 80 80")
    'A sequence cut off by the end of the file and a lone continuation byte
        TEST_LCR_Harness.AssertEqualText "cut-off", INVALID_AT & "1", _
            TEST_LCR_API_Utf8_Outcome("41 e2 82")
        TEST_LCR_Harness.AssertEqualText "lone-continuation", INVALID_AT & "2", _
            TEST_LCR_API_Utf8_Outcome("41 42 80")
    'An invalid byte right after a byte-order mark, counted from the mark's end
        TEST_LCR_Harness.AssertEqualText "after-byte-order-mark", INVALID_AT & "0", _
            TEST_LCR_API_Utf8_Outcome("ef bb bf ff")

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

Private Sub TEST_LCR_API_Utf8_CaseNulCharacter()

'
'-------------------------------------------------------------------------------
'                           REJECT THE NUL CHARACTER
'-------------------------------------------------------------------------------
' PURPOSE
'   A NUL is rejected; an invalid byte anywhere is reported before a NUL,
'   as the reference validator does. 2 assertions
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "nul-character"
    'A NUL alone, then a NUL before an invalid byte
        TEST_LCR_Harness.AssertEqualText "nul", "problem=contains a NUL character", _
            TEST_LCR_API_Utf8_Outcome("41 00 42")
        TEST_LCR_Harness.AssertEqualText "invalid-after-nul", INVALID_AT & "1", _
            TEST_LCR_API_Utf8_Outcome("00 ff")
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Utf8_CaseEncodeText()

'
'-------------------------------------------------------------------------------
'                                  ENCODE TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   The encoder writes the UTF-8 of each code point length, and a lone
'   surrogate in a form the decoder rejects. 5 assertions
'
' WHY THIS EXISTS
'   The sheet route encodes every cell it writes out; each code point
'   length has its own path, and a text the decoder would not give back
'   must not pass unnoticed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Encodes each text and compares its bytes, then decodes one encoding
'   back to its text
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_Utf8_Encoded, TEST_LCR_API_Utf8_Outcome
'
' NOTES
'   The bytes of a lone surrogate, ED A0 80, are rejected by the decoder:
'   the case invalid-sequences covers that surrogate form
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_CaseEncodeText"

    Dim Mixed       As String   'One code point of each length

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "encode-text"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Build a text with one code point of each length
        Mixed = "a" & ChrW$(&HE9&) & ChrW$(&H20AC&) & ChrW$(&HD83D&) & ChrW$(&HDE00&)
    'The empty text, each length, the highest code point and a round trip
        TEST_LCR_Harness.AssertEqualText "empty", vbNullString, TEST_LCR_API_Utf8_Encoded(vbNullString)
        TEST_LCR_Harness.AssertEqualText "one-to-four-bytes", "61 c3 a9 e2 82 ac f0 9f 98 80", _
            TEST_LCR_API_Utf8_Encoded(Mixed)
        TEST_LCR_Harness.AssertEqualText "highest-code-point", "f4 8f bf bf", _
            TEST_LCR_API_Utf8_Encoded(ChrW$(&HDBFF&) & ChrW$(&HDFFF&))
        TEST_LCR_Harness.AssertEqualText "round-trip", "text=" & Mixed, _
            TEST_LCR_API_Utf8_Outcome(TEST_LCR_API_Utf8_Encoded(Mixed))
    'A lone surrogate gets its three-byte form, which does not decode
        TEST_LCR_Harness.AssertEqualText "lone-surrogate", "ed a0 80 61", _
            TEST_LCR_API_Utf8_Encoded(ChrW$(&HD800&) & "a")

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

Private Function TEST_LCR_API_Utf8_Outcome( _
    ByVal HexBytes As String) As String
'
'-------------------------------------------------------------------------------
'                      DECODE BYTES WRITTEN IN HEXADECIMAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Decodes the bytes written in HexBytes, two lower-case digits per byte
'   separated by single spaces, and returns "text=" and the text, or
'   "problem=" and the reason
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Bytes()     As Byte     'The bytes of HexBytes
    Dim ByteIndex   As Long     'Byte being read
    Dim Text        As String   'Decoded text
    Dim Problem     As String   'Reason for a rejection

'-------------------------------------------------------------------------------
' DECODE
'-------------------------------------------------------------------------------
    'Read the bytes, three characters per byte
        ReDim Bytes(0 To (Len(HexBytes) + 1) \ 3 - 1)
        For ByteIndex = 0 To UBound(Bytes)
            Bytes(ByteIndex) = CByte( _
                (InStr(1, "0123456789abcdef", Mid$(HexBytes, 3 * ByteIndex + 1, 1), vbBinaryCompare) - 1) * 16 + _
                InStr(1, "0123456789abcdef", Mid$(HexBytes, 3 * ByteIndex + 2, 1), vbBinaryCompare) - 1)
        Next ByteIndex
    'Describe the outcome
        If LCR_API_Utf8_DecodeBytes(Bytes, Text, Problem) Then
            TEST_LCR_API_Utf8_Outcome = "text=" & Text
        Else
            TEST_LCR_API_Utf8_Outcome = "problem=" & Problem
        End If

End Function

Private Function TEST_LCR_API_Utf8_Encoded( _
    ByVal Text As String) As String
'
'-------------------------------------------------------------------------------
'                    ENCODE TEXT AND WRITE IT IN HEXADECIMAL
'-------------------------------------------------------------------------------
' PURPOSE
'   Encodes Text and returns its bytes as two lower-case digits each,
'   separated by single spaces; vbNullString for no byte
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Bytes()     As Byte     'The encoding
    Dim ByteCount   As Long     'Its length
    Dim ByteIndex   As Long     'Byte being written
    Dim Hex2        As String   'That byte in hexadecimal
    Dim Result      As String   'The bytes written so far

'-------------------------------------------------------------------------------
' ENCODE
'-------------------------------------------------------------------------------
    'Write each byte as two lower-case digits
        ByteCount = LCR_API_Utf8_EncodeText(Text, Bytes)
        For ByteIndex = 0 To ByteCount - 1
            Hex2 = LCase$(Right$("0" & Hex$(Bytes(ByteIndex)), 2))
            If ByteIndex > 0 Then
                Result = Result & " "
            End If
            Result = Result & Hex2
        Next ByteIndex
        TEST_LCR_API_Utf8_Encoded = Result

End Function

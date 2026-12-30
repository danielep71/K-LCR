Attribute VB_Name = "TEST_LCR_API_Sha256"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_Sha256
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of LCR_API_Sha256: the FIPS 180-4 example vectors, the
'   padding boundaries and the bounds of the input array
'
' WHY THIS EXISTS
'   #259 requires the plain-VBA SHA-256 to match the FIPS 180-4 vectors for
'   the empty message, "abc" and one million bytes before any file digest
'   or run fingerprint relies on it
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_Sha256_RunSuite runs six cases between BeginRun and EndRun
'   of TEST_LCR_Harness:
'     - fips-empty-message: an empty array and an undimensioned one
'     - fips-abc: "abc", one block
'     - fips-two-block: the 448-bit message, two blocks
'     - fips-million-a: one million "a", the long-message vector
'     - padding-boundaries: 55, 56, 63, 64, 119 and 120 bytes, where the
'       length field moves to a further block
'     - any-lower-bound: "abc" in an array that starts at index 1
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_Sha256, TEST_LCR_Harness
'
' NOTES
'   The expected digests of the FIPS cases are the values published with
'   FIPS 180-4 (NIST, example algorithms, SHA-256); the padding digests were
'   computed with Python's hashlib, an implementation independent of this
'   project. Run from the Immediate window:
'
'       TEST_LCR_API_Sha256.TEST_LCR_API_Sha256_RunSuite
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-sha256"   'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 6                'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 12               'Assertions of a complete run


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_Sha256_RunSuite()

'
'-------------------------------------------------------------------------------
'                             RUN THE SHA-256 SUITE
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
    Const PROC_NAME             As String = "TEST_LCR_API_Sha256.TEST_LCR_API_Sha256_RunSuite"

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
        TEST_LCR_API_Sha256_CaseEmptyMessage
        TEST_LCR_API_Sha256_CaseAbc
        TEST_LCR_API_Sha256_CaseTwoBlock
        TEST_LCR_API_Sha256_CaseMillionA
        TEST_LCR_API_Sha256_CasePaddingBoundaries
        TEST_LCR_API_Sha256_CaseAnyLowerBound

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

Private Sub TEST_LCR_API_Sha256_CaseEmptyMessage()

'
'-------------------------------------------------------------------------------
'                            HASH THE EMPTY MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   The empty message, as an empty array and as an undimensioned array.
'   2 assertions
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const EMPTY_DIGEST  As String = _
        "e3b0c44298fc1c149afbf4c8996fb92427ae41e4649b934ca495991b7852b855"

    Dim EmptyBytes()    As Byte     'An array with no element
    Dim NeverSized()    As Byte     'An array never dimensioned

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "fips-empty-message"
    'Hash both forms of the empty message
        EmptyBytes = vbNullString
        TEST_LCR_Harness.AssertEqualText "empty-array", EMPTY_DIGEST, _
            LCR_API_Sha256_HashBytes(EmptyBytes)
        TEST_LCR_Harness.AssertEqualText "undimensioned-array", EMPTY_DIGEST, _
            LCR_API_Sha256_HashBytes(NeverSized)
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Sha256_CaseAbc()

'
'-------------------------------------------------------------------------------
'                             HASH THE ABC MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   The one-block message "abc" of FIPS 180-4. 1 assertion
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Message()   As Byte     'The bytes of "abc"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "fips-abc"
    'Hash the message
        TEST_LCR_API_Sha256_FillAscii "abc", Message
        TEST_LCR_Harness.AssertEqualText "abc", _
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", _
            LCR_API_Sha256_HashBytes(Message)
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Sha256_CaseTwoBlock()

'
'-------------------------------------------------------------------------------
'                          HASH THE TWO-BLOCK MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   The 448-bit message of FIPS 180-4, whose padding needs a second block.
'   1 assertion
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Message()   As Byte     'The bytes of the 448-bit message

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "fips-two-block"
    'Hash the message
        TEST_LCR_API_Sha256_FillAscii _
            "abcdbcdecdefdefgefghfghighijhijkijkljklmklmnlmnomnopnopq", Message
        TEST_LCR_Harness.AssertEqualText "448-bit", _
            "248d6a61d20638b8e5c026930c3e6039a33ce45964ff2167f6ecedd419db06c1", _
            LCR_API_Sha256_HashBytes(Message)
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Sha256_CaseMillionA()

'
'-------------------------------------------------------------------------------
'                            HASH ONE MILLION BYTES
'-------------------------------------------------------------------------------
' PURPOSE
'   One million repetitions of "a", the long-message vector of FIPS 180-4.
'   1 assertion
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Message()   As Byte     'One million bytes of "a"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "fips-million-a"
    'Hash the message
        TEST_LCR_API_Sha256_FillRepeated 97, 1000000, Message
        TEST_LCR_Harness.AssertEqualText "million-a", _
            "cdc76e5c9914fb9281a1c7e284d73e67f1809a48a497200e046d39ccc7112cd0", _
            LCR_API_Sha256_HashBytes(Message)
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Sha256_CasePaddingBoundaries()

'
'-------------------------------------------------------------------------------
'                        HASH AT THE PADDING BOUNDARIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Messages of "a" of 55, 56, 63, 64, 119 and 120 bytes: the lengths where
'   the 0x80 byte or the length field moves to a further block.
'   6 assertions
'
' WHY THIS EXISTS
'   An error in the padding shows only at these lengths; the FIPS vectors
'   cover 0, 3, 56 and 1,000,000 bytes
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Hashes each length in increasing order and compares the digest
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Sha256_HashBytes, TEST_LCR_API_Sha256_FillRepeated
'
' NOTES
'   The expected digests were computed with Python's hashlib
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Sha256.TEST_LCR_API_Sha256_CasePaddingBoundaries"

    Dim Message()   As Byte     'The message of the current length

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "padding-boundaries"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'The last length that fits the length field in the same block
        TEST_LCR_API_Sha256_FillRepeated 97, 55, Message
        TEST_LCR_Harness.AssertEqualText "length-55", _
            "9f4390f8d30c2dd92ec9f095b65e2b9ae9b0a925a5258e241c9f1e910f734318", _
            LCR_API_Sha256_HashBytes(Message)
    'The first length that needs a second block
        TEST_LCR_API_Sha256_FillRepeated 97, 56, Message
        TEST_LCR_Harness.AssertEqualText "length-56", _
            "b35439a4ac6f0948b6d6f9e3c6af0f5f590ce20f1bde7090ef7970686ec6738a", _
            LCR_API_Sha256_HashBytes(Message)
    'One byte short of a complete block
        TEST_LCR_API_Sha256_FillRepeated 97, 63, Message
        TEST_LCR_Harness.AssertEqualText "length-63", _
            "7d3e74a05d7db15bce4ad9ec0658ea98e3f06eeecf16b4c6fff2da457ddc2f34", _
            LCR_API_Sha256_HashBytes(Message)
    'Exactly one complete block
        TEST_LCR_API_Sha256_FillRepeated 97, 64, Message
        TEST_LCR_Harness.AssertEqualText "length-64", _
            "ffe054fe7ae0cb6dc65c3af9b61d5209f439851db43d0ba5997337df154668eb", _
            LCR_API_Sha256_HashBytes(Message)
    'The same boundaries after one complete block
        TEST_LCR_API_Sha256_FillRepeated 97, 119, Message
        TEST_LCR_Harness.AssertEqualText "length-119", _
            "31eba51c313a5c08226adf18d4a359cfdfd8d2e816b13f4af952f7ea6584dcfb", _
            LCR_API_Sha256_HashBytes(Message)
        TEST_LCR_API_Sha256_FillRepeated 97, 120, Message
        TEST_LCR_Harness.AssertEqualText "length-120", _
            "2f3d335432c70b580af0e8e1b3674a7c020d683aa5f73aaaedfdc55af904c21c", _
            LCR_API_Sha256_HashBytes(Message)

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

Private Sub TEST_LCR_API_Sha256_CaseAnyLowerBound()

'
'-------------------------------------------------------------------------------
'                    HASH AN ARRAY WITH ANOTHER LOWER BOUND
'-------------------------------------------------------------------------------
' PURPOSE
'   "abc" held in an array dimensioned 1 To 3 gives the digest of "abc".
'   1 assertion
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Message()   As Byte     'The bytes of "abc" from index 1

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "any-lower-bound"
    'Fill the array from index 1 and hash it
        ReDim Message(1 To 3)
        Message(1) = 97
        Message(2) = 98
        Message(3) = 99
        TEST_LCR_Harness.AssertEqualText "abc-from-one", _
            "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad", _
            LCR_API_Sha256_HashBytes(Message)
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub TEST_LCR_API_Sha256_FillAscii( _
    ByVal Text As String, _
    ByRef Bytes() As Byte)
'
'-------------------------------------------------------------------------------
'                           FILL AN ARRAY WITH ASCII
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets Bytes to the ASCII codes of Text, from index 0; Text holds ASCII
'   characters only and is not empty
'
' NOTES
'   StrConv is not used: its result depends on the host's code page
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim CharIndex   As Long     'Position in Text, from 1

'-------------------------------------------------------------------------------
' FILL
'-------------------------------------------------------------------------------
    'Copy one character code per byte
        ReDim Bytes(0 To Len(Text) - 1)
        For CharIndex = 1 To Len(Text)
            Bytes(CharIndex - 1) = CByte(AscW(Mid$(Text, CharIndex, 1)))
        Next CharIndex

End Sub

Private Sub TEST_LCR_API_Sha256_FillRepeated( _
    ByVal Value As Byte, _
    ByVal Count As Long, _
    ByRef Bytes() As Byte)
'
'-------------------------------------------------------------------------------
'                     FILL AN ARRAY WITH ONE REPEATED BYTE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets Bytes to Count copies of Value, from index 0; Count is at least 1
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim ByteIndex   As Long     'Element being set

'-------------------------------------------------------------------------------
' FILL
'-------------------------------------------------------------------------------
    'Set every element
        ReDim Bytes(0 To Count - 1)
        For ByteIndex = 0 To Count - 1
            Bytes(ByteIndex) = Value
        Next ByteIndex

End Sub

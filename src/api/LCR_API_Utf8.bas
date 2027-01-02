Attribute VB_Name = "LCR_API_Utf8"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_API_Utf8
'-------------------------------------------------------------------------------
' PURPOSE
'   Decodes the bytes of an input file as strict UTF-8 into a VBA string,
'   with or without a byte-order mark, and encodes a VBA string as UTF-8
'
' WHY THIS EXISTS
'   The input contract accepts UTF-8 only and rejects a file with an invalid
'   byte or a NUL character (LCR-ENCODING). I decided on 2026-12-29 that the
'   API decodes in plain VBA, without ADODB.Stream or the Windows code page,
'   so that the result does not depend on the host's locale
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_API_Utf8_DecodeBytes: the text of a file's bytes, or the reason
'       why they are not valid input, in the words of the reference
'       validator tools/check_contract.py
'     - LCR_API_Utf8_EncodeText: the UTF-8 bytes of a text, without a
'       byte-order mark, for the sheet route, which writes the input sheets
'       out as the bytes of the three files
'   Accepts exactly the well-formed sequences of the Unicode Standard,
'   table 3-7, as Python's strict decoder does: no overlong form, no
'   surrogate code point and nothing above U+10FFFF
'
' ERROR POLICY
'   Raises nothing of its own: invalid input is a result, not an error
'
' DEPENDENCIES
'   VBA library only: no reference, no Excel object, no file, no clock
'
' NOTES
'   A code point above U+FFFF becomes a surrogate pair, as VBA strings are
'   UTF-16. Checked by tests/unit/TEST_LCR_API_Utf8.bas
'   Reference: docs/methodology/DATA_CONTRACT.md, File format; The Unicode
'   Standard, section 3.9, table 3-7
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const PROBLEM_INVALID       As String = "not valid UTF-8 at byte "  'Followed by the offset
    Private Const PROBLEM_NUL           As String = "contains a NUL character"  'A U+0000 in the text


'
'-------------------------------------------------------------------------------
'
'                                   DECODING
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Utf8_DecodeBytes( _
    ByRef Data() As Byte, _
    ByRef Text As String, _
    ByRef Problem As String) As Boolean
'
'-------------------------------------------------------------------------------
'                              DECODE UTF-8 BYTES
'-------------------------------------------------------------------------------
' PURPOSE
'   Decodes Data as UTF-8 into Text, or says why Data is not valid input
'
' WHY THIS EXISTS
'   Every input file is decoded before it is parsed; the contract's
'   LCR-ENCODING finding comes from here
'
' INPUTS
'   Data
'     The bytes of one file, from LBound to UBound. An empty array and an
'     array that was never dimensioned are an empty file. Read only: the
'     array is ByRef because VBA passes arrays only by reference
'
'   Text
'     Output: the decoded text without the byte-order mark; vbNullString
'     when the function returns False
'
'   Problem
'     Output: vbNullString when the function returns True; otherwise
'     "not valid UTF-8 at byte N", N being the offset of the first byte of
'     the first invalid sequence counted after any byte-order mark, or
'     "contains a NUL character"
'
' RETURNS
'   True when Data is valid UTF-8 without a NUL character; False otherwise
'
' BEHAVIOR
'   Skips one leading byte-order mark (EF BB BF), then decodes every
'   sequence in order into UTF-16 code units. An invalid sequence stops the
'   decoding at once; a NUL is remembered and reported only once the whole
'   file has decoded, because the reference validator reports an invalid
'   byte before a NUL wherever each occurs
'
' ERROR POLICY
'   None: invalid input is reported through the return value and Problem
'
' DEPENDENCIES
'   LCR_API_Utf8_CountBytes, LCR_API_Utf8_SequenceLength,
'   LCR_API_Utf8_PutUnit
'
' NOTES
'   The code units are written into a byte array as UTF-16LE and assigned
'   to the string once, so that a file of 64 MiB is not built by
'   concatenation. Typical call:
'
'       If Not LCR_API_Utf8_DecodeBytes(FileBytes, FileText, Problem) Then
'           ...report LCR-ENCODING with Problem...
'       End If
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Utf8.LCR_API_Utf8_DecodeBytes"

    Dim Units()                 As Byte         'The decoded text as UTF-16LE bytes
    Dim ByteCount               As Long         'Bytes in Data
    Dim FirstIndex              As Long         'Index of the first byte after any byte-order mark
    Dim LastIndex               As Long         'Index of the last byte of Data
    Dim Position                As Long         'Index of the sequence being decoded
    Dim SequenceLength          As Long         'Bytes of that sequence; 0 when it is invalid
    Dim CodePoint               As Long         'The code point the sequence encodes
    Dim UnitBytes               As Long         'Bytes written to Units so far
    Dim HasNul                  As Boolean      'True once a NUL character is decoded

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no text and no problem
        Text = vbNullString
        Problem = vbNullString
    'Return at once for an empty file
        ByteCount = LCR_API_Utf8_CountBytes(Data)
        If ByteCount = 0 Then
            LCR_API_Utf8_DecodeBytes = True
            Exit Function
        End If

'-------------------------------------------------------------------------------
' SKIP THE BYTE-ORDER MARK
'-------------------------------------------------------------------------------
    'Begin after EF BB BF when the file starts with them
        FirstIndex = LBound(Data)
        LastIndex = UBound(Data)
        If ByteCount >= 3 Then
            If Data(FirstIndex) = &HEF And Data(FirstIndex + 1) = &HBB And _
                Data(FirstIndex + 2) = &HBF Then
                FirstIndex = FirstIndex + 3
            End If
        End If
    'Size the output once: no sequence gives more code units than bytes
        If FirstIndex > LastIndex Then
            LCR_API_Utf8_DecodeBytes = True
            Exit Function
        End If
        ReDim Units(0 To 2 * (LastIndex - FirstIndex + 1) - 1)

'-------------------------------------------------------------------------------
' DECODE THE SEQUENCES
'-------------------------------------------------------------------------------
    'Decode each sequence, stopping at the first invalid one; an ASCII byte,
    'the common case, is copied without a procedure call
        Position = FirstIndex
        Do While Position <= LastIndex
            If Data(Position) < &H80 Then
                If Data(Position) = 0 Then
                    HasNul = True
                End If
                Units(UnitBytes) = Data(Position)
                UnitBytes = UnitBytes + 2
                Position = Position + 1
            Else
                SequenceLength = LCR_API_Utf8_SequenceLength(Data, Position, LastIndex, CodePoint)
                If SequenceLength = 0 Then
                    Problem = PROBLEM_INVALID & CStr(Position - FirstIndex)
                    LCR_API_Utf8_DecodeBytes = False
                    Exit Function
                End If
                If CodePoint < &H10000 Then
                    LCR_API_Utf8_PutUnit Units, UnitBytes, CodePoint
                Else
                    LCR_API_Utf8_PutUnit Units, UnitBytes, &HD800& + (CodePoint - &H10000) \ &H400&
                    LCR_API_Utf8_PutUnit Units, UnitBytes, &HDC00& + ((CodePoint - &H10000) And &H3FF&)
                End If
                Position = Position + SequenceLength
            End If
        Loop

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Reject a NUL character once the whole file is known to be valid UTF-8
        If HasNul Then
            Problem = PROBLEM_NUL
            LCR_API_Utf8_DecodeBytes = False
            Exit Function
        End If
    'Trim the unused code units and hand the text over in one assignment
        ReDim Preserve Units(0 To UnitBytes - 1)
        Text = Units
        LCR_API_Utf8_DecodeBytes = True

End Function

'
'-------------------------------------------------------------------------------
'
'                                   ENCODING
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Utf8_EncodeText( _
    ByRef Text As String, _
    ByRef Data() As Byte) As Long
'
'-------------------------------------------------------------------------------
'                             ENCODE TEXT AS UTF-8
'-------------------------------------------------------------------------------
' PURPOSE
'   Encodes Text as UTF-8 into Data, without a byte-order mark, and returns
'   the number of bytes
'
' WHY THIS EXISTS
'   The sheet route writes the input sheets out as the bytes of run.csv,
'   assets.csv and flows.csv, so that the same decoder, parser and
'   validator serve the files and the sheets. A VBA string is UTF-16, and
'   StrConv would use the Windows code page
'
' INPUTS
'   Text
'     The text to encode. Read only: ByRef so that a long text is not
'     copied
'
'   Data
'     Output: the bytes, from index 0; erased when Text is empty
'
' RETURNS
'   The number of bytes written to Data; 0 for an empty text
'
' BEHAVIOR
'   Counts the bytes first, sizes Data once, then writes each code point:
'   one byte up to U+007F, two up to U+07FF, three up to U+FFFF and four
'   for a surrogate pair, which is one code point above U+FFFF
'
' ERROR POLICY
'   None: every text has an encoding
'
' DEPENDENCIES
'   LCR_API_Utf8_UnitAt, LCR_API_Utf8_PutBytes
'
' NOTES
'   A surrogate that is not part of a pair, which a cell can hold but no
'   valid Unicode text contains, is written as its three-byte form
'   (ED A0 80 to ED BF BF). That form is not valid UTF-8, so the decoder
'   reports LCR-ENCODING for it, as Python's strict decoder would, instead
'   of the text being changed in silence
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Utf8.LCR_API_Utf8_EncodeText"

    Dim Units()                 As Byte         'Text as UTF-16LE bytes
    Dim UnitCount               As Long         'Code units in Text
    Dim Index                   As Long         'Code unit being read, from 0
    Dim Unit                    As Long         'Its value
    Dim NextUnit                As Long         'The code unit after it; -1 at the end
    Dim CodePoint               As Long         'The code point being written
    Dim ByteCount               As Long         'Bytes of the encoding
    Dim Position                As Long         'Next byte of Data to write
    Dim Pass                    As Long         'Pass 1 counts, pass 2 writes

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Return at once for an empty text
        Erase Data
        UnitCount = Len(Text)
        If UnitCount = 0 Then
            LCR_API_Utf8_EncodeText = 0
            Exit Function
        End If
        Units = Text

'-------------------------------------------------------------------------------
' COUNT, THEN WRITE
'-------------------------------------------------------------------------------
    'Walk the code units twice: the first pass counts the bytes, the
    'second writes them into an array sized once
        For Pass = 1 To 2
            If Pass = 2 Then
                ReDim Data(0 To ByteCount - 1)
            End If
            Position = 0
            Index = 0
            Do While Index < UnitCount
                Unit = LCR_API_Utf8_UnitAt(Units, Index)
                If Unit < &H80 Then
                    If Pass = 2 Then
                        Data(Position) = CByte(Unit)
                    End If
                    Position = Position + 1
                    Index = Index + 1
                Else
                    CodePoint = Unit
                    If Unit >= &HD800& And Unit <= &HDBFF& And Index + 1 < UnitCount Then
                        NextUnit = LCR_API_Utf8_UnitAt(Units, Index + 1)
                        If NextUnit >= &HDC00& And NextUnit <= &HDFFF& Then
                            CodePoint = &H10000 + (Unit - &HD800&) * &H400& + (NextUnit - &HDC00&)
                            Index = Index + 1
                        End If
                    End If
                    LCR_API_Utf8_PutBytes Data, Position, CodePoint, Pass = 2
                    Index = Index + 1
                End If
            Loop
            ByteCount = Position
        Next Pass

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Hand back the byte count
        LCR_API_Utf8_EncodeText = ByteCount

End Function

'
'-------------------------------------------------------------------------------
'
'                                   HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function LCR_API_Utf8_SequenceLength( _
    ByRef Data() As Byte, _
    ByVal Position As Long, _
    ByVal LastIndex As Long, _
    ByRef CodePoint As Long) As Long
'
'-------------------------------------------------------------------------------
'                         READ ONE WELL-FORMED SEQUENCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the length of the UTF-8 sequence that starts at Position and
'   sets CodePoint to its value, or returns 0 when the sequence is not
'   well formed
'
' WHY THIS EXISTS
'   The well-formedness rules of table 3-7 are kept in one place, apart
'   from the bookkeeping of the decoding loop
'
' INPUTS
'   Data
'     The file's bytes; read only
'
'   Position
'     Index of the first byte of the sequence, at most LastIndex
'
'   LastIndex
'     Index of the last byte of Data
'
'   CodePoint
'     Output: the code point of a well-formed sequence; undefined when the
'     function returns 0
'
' RETURNS
'   1 to 4 for a well-formed sequence; 0 for a byte that cannot start one,
'   a continuation byte out of its range, or a sequence cut off by the end
'   of the file
'
' BEHAVIOR
'   Reads the lead byte to find the length and the range of the second
'   byte, which table 3-7 narrows after E0, ED, F0 and F4; then checks and
'   adds each continuation byte
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   C0, C1 and F5 to FF never start a sequence, which rules out every
'   overlong two-byte form and every value above U+10FFFF; the narrowed
'   second-byte ranges rule out the other overlong forms and the
'   surrogates D800 to DFFF
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Utf8.LCR_API_Utf8_SequenceLength"

    Dim Lead                    As Long         'The first byte of the sequence
    Dim Length                  As Long         'Bytes the lead byte announces
    Dim SecondLow               As Long         'Lowest allowed second byte
    Dim SecondHigh              As Long         'Highest allowed second byte
    Dim Value                   As Long         'Code point being built
    Dim Offset                  As Long         'Continuation byte being checked, from 1
    Dim Continuation            As Long         'Its value

'-------------------------------------------------------------------------------
' READ THE LEAD BYTE
'-------------------------------------------------------------------------------
    'Classify the lead byte and narrow the range of the second byte
        Lead = Data(Position)
        SecondLow = &H80
        SecondHigh = &HBF
        Select Case Lead
            Case 0 To &H7F
                CodePoint = Lead
                LCR_API_Utf8_SequenceLength = 1
                Exit Function
            Case &HC2 To &HDF
                Length = 2
                Value = Lead And &H1F
            Case &HE0 To &HEF
                Length = 3
                Value = Lead And &HF
                If Lead = &HE0 Then
                    SecondLow = &HA0
                ElseIf Lead = &HED Then
                    SecondHigh = &H9F
                End If
            Case &HF0 To &HF4
                Length = 4
                Value = Lead And &H7
                If Lead = &HF0 Then
                    SecondLow = &H90
                ElseIf Lead = &HF4 Then
                    SecondHigh = &H8F
                End If
            Case Else
                LCR_API_Utf8_SequenceLength = 0
                Exit Function
        End Select

'-------------------------------------------------------------------------------
' READ THE CONTINUATION BYTES
'-------------------------------------------------------------------------------
    'Reject a sequence cut off by the end of the file
        If Position + Length - 1 > LastIndex Then
            LCR_API_Utf8_SequenceLength = 0
            Exit Function
        End If
    'Check each continuation byte against its range and add its six bits
        For Offset = 1 To Length - 1
            Continuation = Data(Position + Offset)
            If Offset = 1 Then
                If Continuation < SecondLow Or Continuation > SecondHigh Then
                    LCR_API_Utf8_SequenceLength = 0
                    Exit Function
                End If
            ElseIf Continuation < &H80 Or Continuation > &HBF Then
                LCR_API_Utf8_SequenceLength = 0
                Exit Function
            End If
            Value = Value * &H40 + (Continuation And &H3F)
        Next Offset

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Hand back the code point and the length
        CodePoint = Value
        LCR_API_Utf8_SequenceLength = Length

End Function

Private Sub LCR_API_Utf8_PutUnit( _
    ByRef Units() As Byte, _
    ByRef UnitBytes As Long, _
    ByVal Unit As Long)
'
'-------------------------------------------------------------------------------
'                          APPEND ONE UTF-16 CODE UNIT
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Unit, from 0 to &HFFFF, as two little-endian bytes at UnitBytes
'   and advances UnitBytes by two
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Low byte first, as a VBA string stores its characters
        Units(UnitBytes) = CByte(Unit And &HFF)
        Units(UnitBytes + 1) = CByte(Unit \ &H100)
        UnitBytes = UnitBytes + 2

End Sub

Private Function LCR_API_Utf8_UnitAt( _
    ByRef Units() As Byte, _
    ByVal Index As Long) As Long
'
'-------------------------------------------------------------------------------
'                           READ ONE UTF-16 CODE UNIT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the code unit at Index, from 0, of a text held as UTF-16LE
'   bytes
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Low byte first, as a VBA string stores its characters
        LCR_API_Utf8_UnitAt = CLng(Units(2 * Index)) + CLng(Units(2 * Index + 1)) * &H100&

End Function

Private Sub LCR_API_Utf8_PutBytes( _
    ByRef Data() As Byte, _
    ByRef Position As Long, _
    ByVal CodePoint As Long, _
    ByVal Store As Boolean)
'
'-------------------------------------------------------------------------------
'                         WRITE ONE CODE POINT AS UTF-8
'-------------------------------------------------------------------------------
' PURPOSE
'   Advances Position by the UTF-8 length of CodePoint, from U+0080 to
'   U+10FFFF, and writes its bytes at Position when Store is True
'
' WHY THIS EXISTS
'   The encoder counts the bytes in a first pass and writes them in a
'   second; one procedure gives both passes the same lengths
'
' INPUTS
'   Data
'     Output: the bytes, written only when Store is True
'
'   Position
'     The index of the first byte of the sequence; advanced past it
'
'   CodePoint
'     The code point, from &H80 to &H10FFFF
'
'   Store
'     True to write the bytes; False only to count them
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Two bytes up to U+07FF, three up to U+FFFF, four above; the
'   continuation bytes hold six bits each, the lead byte the rest
'
' ERROR POLICY
'   None: Data is sized by the counting pass
'
' DEPENDENCIES
'   None
'
' NOTES
'   A lone surrogate, D800 to DFFF, gets the three-byte form, which is not
'   valid UTF-8 (see LCR_API_Utf8_EncodeText)
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "LCR_API_Utf8.LCR_API_Utf8_PutBytes"

    Dim Length      As Long     'Bytes of the sequence
    Dim Lead        As Long     'Marker bits of the lead byte
    Dim Offset      As Long     'Continuation byte being written, from the last
    Dim Value       As Long     'Bits still to write

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Choose the length and the marker of the lead byte
        If CodePoint < &H800& Then
            Length = 2
            Lead = &HC0
        ElseIf CodePoint < &H10000 Then
            Length = 3
            Lead = &HE0
        Else
            Length = 4
            Lead = &HF0
        End If
    'Write the continuation bytes from the last, six bits each, then the
    'lead byte with the bits that remain
        If Store Then
            Value = CodePoint
            For Offset = Length - 1 To 1 Step -1
                Data(Position + Offset) = CByte(&H80 Or (Value And &H3F))
                Value = Value \ &H40
            Next Offset
            Data(Position) = CByte(Lead Or Value)
        End If
        Position = Position + Length

End Sub

Private Function LCR_API_Utf8_CountBytes( _
    ByRef Data() As Byte) As Long
'
'-------------------------------------------------------------------------------
'                          COUNT THE BYTES OF AN ARRAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of elements of Data: 0 for an empty array and for
'   one that was never dimensioned
'
' ERROR POLICY
'   UBound raises error 9 for an array that was never dimensioned; that
'   one statement is checked and the error is the answer
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Count   As Long     'Elements found

'-------------------------------------------------------------------------------
' COUNT
'-------------------------------------------------------------------------------
    'Read the bounds, treating an undimensioned array as empty
        On Error Resume Next
        Count = UBound(Data) - LBound(Data) + 1
        If Err.Number <> 0 Then
            Count = 0
        End If
        On Error GoTo 0
    'Report an empty array as zero bytes
        If Count < 0 Then
            Count = 0
        End If
        LCR_API_Utf8_CountBytes = Count

End Function

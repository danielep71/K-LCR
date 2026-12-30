Attribute VB_Name = "LCR_API_Csv"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_API_Csv
'-------------------------------------------------------------------------------
' PURPOSE
'   Splits the decoded text of one input file into records and fields, with
'   the CSV grammar of the input contract
'
' WHY THIS EXISTS
'   The input contract fixes one CSV grammar: ";" between fields, '"' around
'   a quoted field with '""' for a quote inside it, LF or CRLF between
'   records. The workbook must split a file exactly as the reference
'   validator tools/check_contract.py does, so that both report the same
'   findings on the same lines
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_API_Csv_ParseText: the records of a text, each with its fields
'       and the physical line it starts on, or the first syntax problem
'   Reads the text twice: the first pass counts the records and the fields
'   and finds any syntax problem, the second fills arrays sized once from
'   those counts. Each pass jumps from one ";", '"', CR or LF to the next
'   with InStr, so that the work in VBA grows with the number of fields,
'   not with the number of characters
'
' ERROR POLICY
'   Raises nothing of its own: a syntax problem is a result, not an error
'
' DEPENDENCIES
'   VBA library only: no reference, no Excel object, no file, no clock
'
' NOTES
'   The grammar follows split_records of tools/check_contract.py, including
'   two of its edge cases: a CR outside a quoted field must be followed by
'   LF, and a last record made of one empty quoted field with no line end
'   after it is not a record
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const DELIMITER             As String = ";"     'Field separator
    Private Const QUOTE                 As String = """"    'Quote around a field
    Private Const ESCAPED_QUOTE         As String = """"""  'A quote inside a quoted field

    'The syntax problems, worded as the reference validator words them
    Private Const PROBLEM_LONE_CR       As String = "a carriage return outside a quoted field"  'Bare CR
    Private Const PROBLEM_AFTER_QUOTE   As String = "text after a closing quote"                'Text after '"'
    Private Const PROBLEM_INNER_QUOTE   As String = "a quote inside an unquoted field"          'Stray '"'
    Private Const PROBLEM_UNCLOSED      As String = "a quoted field is not closed"              'Open '"'


'
'-------------------------------------------------------------------------------
'
'                                    PARSING
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_Csv_ParseText( _
    ByRef Text As String, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef FieldCounts() As Long, _
    ByRef Lines() As Long, _
    ByRef RecordCount As Long, _
    ByRef Problem As String, _
    ByRef ProblemLine As Long) As Boolean
'
'-------------------------------------------------------------------------------
'                         SPLIT A TEXT INTO CSV RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Splits Text into records and fields, or reports the first syntax
'   problem with the line it is on
'
' WHY THIS EXISTS
'   Every check of the input contract works on records and fields; the
'   header is the first record
'
' INPUTS
'   Text
'     The decoded file, without any byte-order mark. Read only: ByRef only
'     to avoid copying a text of up to 128 MiB
'
'   Fields
'     Output: every field of every record, one after another, from index 1;
'     a quoted field without its quotes and with '""' turned into '"'
'
'   FirstField
'     Output: for each record, from index 0, the index in Fields of its
'     first field
'
'   FieldCounts
'     Output: for each record, from index 0, its number of fields
'
'   Lines
'     Output: for each record, from index 0, the physical line it starts
'     on, counted from 1; a line break inside a quoted field starts a new
'     physical line
'
'   RecordCount
'     Output: the number of records, the header included; record 0 is the
'     header
'
'   Problem
'     Output: the syntax problem, worded as the reference validator words
'     it; vbNullString when there is none
'
'   ProblemLine
'     Output: the line of the problem; 0 when there is none
'
' RETURNS
'   True when the whole text follows the grammar; False at the first
'   syntax problem, with RecordCount 0 and the arrays left as they were
'
' BEHAVIOR
'   Counts the records and the fields in a first pass, which also finds
'   any syntax problem; then dimensions the four arrays once and fills
'   them in a second pass. An empty text has no record: RecordCount is 0
'   and the arrays are left as they were
'
' ERROR POLICY
'   None of its own; a syntax problem is reported through the result
'
' DEPENDENCIES
'   LCR_API_Csv_Scan
'
' NOTES
'   Typical call, with the text decoded by LCR_API_Utf8_DecodeBytes:
'
'       If LCR_API_Csv_ParseText(Text, Fields, FirstField, FieldCounts, _
'           Lines, RecordCount, Problem, ProblemLine) Then ...
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Csv.LCR_API_Csv_ParseText"

    Dim FieldTotal              As Long         'Fields of all records together

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no record and no problem
        RecordCount = 0
        Problem = vbNullString
        ProblemLine = 0

'-------------------------------------------------------------------------------
' COUNT THE RECORDS
'-------------------------------------------------------------------------------
    'Count records and fields, stopping at the first syntax problem
        If Not LCR_API_Csv_Scan(Text, False, Fields, FirstField, FieldCounts, Lines, _
            RecordCount, FieldTotal, Problem, ProblemLine) Then
            RecordCount = 0
            LCR_API_Csv_ParseText = False
            Exit Function
        End If
    'Return at once for a text with no record
        If RecordCount = 0 Then
            LCR_API_Csv_ParseText = True
            Exit Function
        End If

'-------------------------------------------------------------------------------
' FILL THE RECORDS
'-------------------------------------------------------------------------------
    'Size every array once from the counts
        ReDim Fields(1 To FieldTotal)
        ReDim FirstField(0 To RecordCount - 1)
        ReDim FieldCounts(0 To RecordCount - 1)
        ReDim Lines(0 To RecordCount - 1)
    'Read the text again, this time storing each field
        LCR_API_Csv_ParseText = LCR_API_Csv_Scan(Text, True, Fields, FirstField, FieldCounts, _
            Lines, RecordCount, FieldTotal, Problem, ProblemLine)

End Function

Private Function LCR_API_Csv_Scan( _
    ByRef Text As String, _
    ByVal Fill As Boolean, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef FieldCounts() As Long, _
    ByRef Lines() As Long, _
    ByRef RecordCount As Long, _
    ByRef FieldTotal As Long, _
    ByRef Problem As String, _
    ByRef ProblemLine As Long) As Boolean
'
'-------------------------------------------------------------------------------
'                         READ THE TEXT FIELD BY FIELD
'-------------------------------------------------------------------------------
' PURPOSE
'   Walks Text from field to field, counting records and fields, and also
'   storing them when Fill is True
'
' WHY THIS EXISTS
'   The counting pass and the filling pass must split the text in exactly
'   the same way; one procedure serves both
'
' INPUTS
'   Text
'     The decoded file. Read only
'
'   Fill
'     True to store each field, its record's first field, field count and
'     line in the arrays, which the caller has sized; False to count only
'
'   Fields
'     Output when Fill is True: every field, from index 1
'
'   FirstField
'     Output when Fill is True: the first field of each record
'
'   FieldCounts
'     Output when Fill is True: the field count of each record
'
'   Lines
'     Output when Fill is True: the line each record starts on
'
'   RecordCount
'     Output: the number of records read
'
'   FieldTotal
'     Output: the number of fields read
'
'   Problem
'     Output: the first syntax problem; vbNullString when there is none
'
'   ProblemLine
'     Output: the line of the problem
'
' RETURNS
'   True when the text follows the grammar; False at the first problem
'
' BEHAVIOR
'   At the start of each field:
'     - a '"' opens a quoted field, which ends at the next '"' not doubled;
'       the line feeds inside it are counted as lines, and the character
'       after the closing quote must be ";", CR LF, LF or the end
'     - anything else is an unquoted field, which ends at the next ";",
'       CR, LF or the end; a '"' inside it is a problem
'   A ";" ends the field; CR LF or LF ends the field and the record; a CR
'   not followed by LF is a problem. At the end of the text the last field
'   ends a record only when the record already has a field or the last
'   field is not empty, as in the reference validator
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_Csv_NextAt, LCR_API_Csv_EndField, LCR_API_Csv_EndRecord
'
' NOTES
'   The four positions NextSemicolon, NextQuote, NextCarriage and NextLine
'   only move forward, so each character of the text is searched by InStr
'   at most once for each of the four
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_Csv.LCR_API_Csv_Scan"

    Dim TextLength              As Long         'Characters in Text
    Dim Position                As Long         'Character being read
    Dim CurrentLine             As Long         'Physical line of Position
    Dim StartLine               As Long         'Line the current record starts on
    Dim RecordFields            As Long         'Fields already ended in the current record
    Dim NextSemicolon           As Long         'Next ";" at or after Position; TextLength + 1 for none
    Dim NextQuote               As Long         'Next '"' at or after Position; TextLength + 1 for none
    Dim NextCarriage            As Long         'Next CR at or after Position; TextLength + 1 for none
    Dim NextLine                As Long         'Next LF at or after Position; TextLength + 1 for none
    Dim FieldEnd                As Long         'Position of the character after the field
    Dim SearchFrom              As Long         'Where the search for a closing quote resumes
    Dim ClosingQuote            As Long         'Position of the closing quote
    Dim ValueLength             As Long         'Characters in the field's value
    Dim Value                   As String       'The field's value, when Fill is True
    Dim Character               As String       'The character after the field

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start before the first record
        TextLength = Len(Text)
        Position = 1
        CurrentLine = 1
        StartLine = 1
        RecordCount = 0
        FieldTotal = 0

'-------------------------------------------------------------------------------
' READ EVERY FIELD
'-------------------------------------------------------------------------------
    'Read one field per pass, then the character that ends it
        Do
            If Position <= TextLength And Mid$(Text, Position, 1) = QUOTE Then
                'A quoted field ends at the first quote that is not doubled
                SearchFrom = Position + 1
                Do
                    ClosingQuote = InStr(SearchFrom, Text, QUOTE, vbBinaryCompare)
                    If ClosingQuote = 0 Then
                        Problem = PROBLEM_UNCLOSED
                        ProblemLine = StartLine
                        LCR_API_Csv_Scan = False
                        Exit Function
                    End If
                    If Mid$(Text, ClosingQuote + 1, 1) <> QUOTE Then Exit Do
                    SearchFrom = ClosingQuote + 2
                Loop
                'Each line feed inside the quotes starts a physical line
                If NextLine < Position Then
                    NextLine = LCR_API_Csv_NextAt(Text, vbLf, Position, TextLength)
                End If
                Do While NextLine < ClosingQuote
                    CurrentLine = CurrentLine + 1
                    NextLine = LCR_API_Csv_NextAt(Text, vbLf, NextLine + 1, TextLength)
                Loop
                ValueLength = ClosingQuote - Position - 1
                If Fill Then
                    Value = Mid$(Text, Position + 1, ValueLength)
                    If InStr(1, Value, ESCAPED_QUOTE, vbBinaryCompare) > 0 Then
                        Value = Replace(Value, ESCAPED_QUOTE, QUOTE)
                    End If
                End If
                Position = ClosingQuote + 1
            Else
                'An unquoted field ends at the next delimiter, CR or LF
                If NextSemicolon < Position Then
                    NextSemicolon = LCR_API_Csv_NextAt(Text, DELIMITER, Position, TextLength)
                End If
                If NextQuote < Position Then
                    NextQuote = LCR_API_Csv_NextAt(Text, QUOTE, Position, TextLength)
                End If
                If NextCarriage < Position Then
                    NextCarriage = LCR_API_Csv_NextAt(Text, vbCr, Position, TextLength)
                End If
                If NextLine < Position Then
                    NextLine = LCR_API_Csv_NextAt(Text, vbLf, Position, TextLength)
                End If
                FieldEnd = NextSemicolon
                If NextCarriage < FieldEnd Then FieldEnd = NextCarriage
                If NextLine < FieldEnd Then FieldEnd = NextLine
                'A quote after the first character of an unquoted field is a problem
                If NextQuote < FieldEnd Then
                    Problem = PROBLEM_INNER_QUOTE
                    ProblemLine = CurrentLine
                    LCR_API_Csv_Scan = False
                    Exit Function
                End If
                ValueLength = FieldEnd - Position
                If Fill Then
                    Value = Mid$(Text, Position, ValueLength)
                End If
                Position = FieldEnd
            End If

            'The end of the text ends the last record, unless it is empty
            If Position > TextLength Then
                If RecordFields > 0 Or ValueLength > 0 Then
                    LCR_API_Csv_EndField Fill, Fields, Value, FieldTotal, RecordFields
                    LCR_API_Csv_EndRecord Fill, FirstField, FieldCounts, Lines, RecordCount, _
                        FieldTotal, RecordFields, StartLine
                End If
                Exit Do
            End If
            'Otherwise the next character ends the field, and perhaps the record
            Character = Mid$(Text, Position, 1)
            If Character = DELIMITER Then
                LCR_API_Csv_EndField Fill, Fields, Value, FieldTotal, RecordFields
                Position = Position + 1
            ElseIf Character = vbCr Or Character = vbLf Then
                If Character = vbCr And Mid$(Text, Position + 1, 1) <> vbLf Then
                    Problem = PROBLEM_LONE_CR
                    ProblemLine = CurrentLine
                    LCR_API_Csv_Scan = False
                    Exit Function
                End If
                LCR_API_Csv_EndField Fill, Fields, Value, FieldTotal, RecordFields
                LCR_API_Csv_EndRecord Fill, FirstField, FieldCounts, Lines, RecordCount, _
                    FieldTotal, RecordFields, StartLine
                If Character = vbCr Then
                    Position = Position + 2
                Else
                    Position = Position + 1
                End If
                CurrentLine = CurrentLine + 1
                StartLine = CurrentLine
            Else
                Problem = PROBLEM_AFTER_QUOTE
                ProblemLine = CurrentLine
                LCR_API_Csv_Scan = False
                Exit Function
            End If
        Loop

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report a text that follows the grammar
        LCR_API_Csv_Scan = True

End Function

Private Function LCR_API_Csv_NextAt( _
    ByRef Text As String, _
    ByVal Character As String, _
    ByVal Start As Long, _
    ByVal TextLength As Long) As Long
'
'-------------------------------------------------------------------------------
'                           FIND THE NEXT OCCURRENCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the position of the next Character at or after Start
'
' RETURNS
'   The position; TextLength + 1 when there is none, so that the result
'   compares as later than any character of the text
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Search with the binary comparison, past the end meaning none
        If Start > TextLength Then
            LCR_API_Csv_NextAt = TextLength + 1
            Exit Function
        End If
        LCR_API_Csv_NextAt = InStr(Start, Text, Character, vbBinaryCompare)
        If LCR_API_Csv_NextAt = 0 Then
            LCR_API_Csv_NextAt = TextLength + 1
        End If

End Function

Private Sub LCR_API_Csv_EndField( _
    ByVal Fill As Boolean, _
    ByRef Fields() As String, _
    ByRef Value As String, _
    ByRef FieldTotal As Long, _
    ByRef RecordFields As Long)
'
'-------------------------------------------------------------------------------
'                                 END ONE FIELD
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the field just read and, when Fill is True, stores its value
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE THE FIELD
'-------------------------------------------------------------------------------
    'Count the field in the record and in the text
        FieldTotal = FieldTotal + 1
        RecordFields = RecordFields + 1
    'Store its value in the filling pass
        If Fill Then
            Fields(FieldTotal) = Value
        End If

End Sub

Private Sub LCR_API_Csv_EndRecord( _
    ByVal Fill As Boolean, _
    ByRef FirstField() As Long, _
    ByRef FieldCounts() As Long, _
    ByRef Lines() As Long, _
    ByRef RecordCount As Long, _
    ByVal FieldTotal As Long, _
    ByRef RecordFields As Long, _
    ByVal StartLine As Long)
'
'-------------------------------------------------------------------------------
'                                END ONE RECORD
'-------------------------------------------------------------------------------
' PURPOSE
'   Counts the record just read and, when Fill is True, stores where its
'   fields are and the line it starts on
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE THE RECORD
'-------------------------------------------------------------------------------
    'Store the record's fields and line in the filling pass
        If Fill Then
            FirstField(RecordCount) = FieldTotal - RecordFields + 1
            FieldCounts(RecordCount) = RecordFields
            Lines(RecordCount) = StartLine
        End If
    'Count the record and start the next one with no field
        RecordCount = RecordCount + 1
        RecordFields = 0

End Sub

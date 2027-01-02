Attribute VB_Name = "LCR_Excel_Sheets"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_Excel_Sheets
'-------------------------------------------------------------------------------
' PURPOSE
'   The sheet route: writes the input sheets out as the UTF-8 bytes of
'   run.csv, assets.csv and flows.csv, with the sheet and row of every
'   record, so that one validator serves the files and the sheets
'
' WHY THIS EXISTS
'   The input contract describes files. The workbook also takes its input
'   on sheets laid out in the contract's columns; writing them out as the
'   same bytes gives the sheets exactly the findings, totals and
'   fingerprint the files would get, with no second set of rules (#259)
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_Excel_Sheets_SheetsToRunFiles: the bytes of the three files
'       and where each record comes from
'     - LCR_Excel_Sheets_CellText: the text a cell value is written as
'     - LCR_Excel_Sheets_GetSheet: a sheet of this workbook by name
'   The Run sheet gives run.csv: its field names are the header and its
'   values the one record. HQLA gives assets.csv. Outflows and Inflows
'   give flows.csv, with the direction of each record taken from its
'   sheet. An input sheet's header row names its columns; the columns
'   may be in any order, as in a file, and a name that is not a column of
'   the contract is written out too, so that the validator reports it
'
' ERROR POLICY
'   A missing sheet raises LCR_EXCEL_ERR_SHEET_MISSING, a host failure.
'   A value the contract does not accept is written out as it is and
'   becomes a finding of the validator, never an error here
'
' DEPENDENCIES
'   LCR_Excel_Layout, LCR_API_Utf8_EncodeText
'
' NOTES
'   Values are written without the Windows locale: a number with a point
'   as decimal separator and without exponent, a date as YYYY-MM-DD, an
'   empty cell as an empty field, which the contract reads as missing. A
'   row whose cells are all empty is not a record. Fields are separated
'   by ";", quoted only when they hold ";", a quote or a line break, and
'   records end with LF, as in the files of tests/contract. A cell that
'   Range.Value gives as a Currency, because it is formatted as currency
'   or accounting, is read again with Range.Value2, which keeps every
'   digit; dates are read with Range.Value, which gives them as dates
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Host errors, from vbObjectError + 2560 (docs/ARCHITECTURE.md, Error categories)
    Public Const LCR_EXCEL_ERR_SHEET_MISSING    As Long = &H80040A01  'vbObjectError + 2561: missing sheet

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const FIELD_SEPARATOR       As String = ";"             'Between the fields of a record
    Private Const QUOTE                 As String = """"            'Around a field that needs it
    Private Const DIRECTION_COLUMN      As String = "direction"     'Column of flows.csv given by the sheet
    Private Const DIRECTION_OUTFLOW     As String = "OUTFLOW"       'Direction of the Outflows records
    Private Const DIRECTION_INFLOW      As String = "INFLOW"        'Direction of the Inflows records
    Private Const ERROR_TEXT            As String = "#ERROR"        'A cell that holds an error value
    Private Const TEXT_TRUE             As String = "TRUE"          'A cell that holds True
    Private Const TEXT_FALSE            As String = "FALSE"         'A cell that holds False


'
'-------------------------------------------------------------------------------
'
'                                  SHEET ROUTE
'
'-------------------------------------------------------------------------------
'

Public Function LCR_Excel_Sheets_SheetsToRunFiles( _
    ByRef RunData() As Byte, _
    ByRef AssetsData() As Byte, _
    ByRef FlowsData() As Byte, _
    ByRef RunFields() As String, _
    ByRef RunRows() As Long, _
    ByRef AssetSheets() As String, _
    ByRef AssetRows() As Long, _
    ByRef FlowSheets() As String, _
    ByRef FlowRows() As Long) As Long
'
'-------------------------------------------------------------------------------
'                      WRITE THE INPUT SHEETS OUT AS FILES
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the Run, HQLA, Outflows and Inflows sheets out as the bytes of
'   run.csv, assets.csv and flows.csv, and returns where each record of
'   assets.csv and flows.csv comes from
'
' WHY THIS EXISTS
'   The validator reads bytes; a finding names a file, a record and a
'   column, which the commands turn back into a sheet and a row for the
'   user
'
' INPUTS
'   RunData
'     Output: the bytes of run.csv
'
'   AssetsData
'     Output: the bytes of assets.csv
'
'   FlowsData
'     Output: the bytes of flows.csv
'
'   RunFields
'     Output: the field names of the Run sheet, from index 1, in the order
'     of its rows; index 0 is unused
'
'   RunRows
'     Output: the row of each field of RunFields on the Run sheet
'
'   AssetSheets
'     Output: the sheet of each record of assets.csv, from index 1;
'     index 0 is the sheet of the header
'
'   AssetRows
'     Output: the row of each record of assets.csv, from index 1; index 0
'     is the header row
'
'   FlowSheets
'     Output: the sheet of each record of flows.csv, from index 1, the
'     Outflows records first; index 0 is the sheet of the header
'
'   FlowRows
'     Output: the row of each record of flows.csv, from index 1; index 0
'     is the header row
'
' RETURNS
'   The number of records of assets.csv and flows.csv together
'
' BEHAVIOR
'   Reads each sheet once as a block of values, writes its text, then
'   encodes each text as UTF-8 without a byte-order mark
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING when an input sheet is missing; the
'   outputs are then undefined
'
' DEPENDENCIES
'   LCR_Excel_Sheets_RunText, LCR_Excel_Sheets_TableText,
'   LCR_API_Utf8_EncodeText
'
' NOTES
'   The three files always exist on this route: a sheet with no record
'   gives a file with its header only, and a sheet with no header a file
'   with an empty header line, which the validator reports
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_SheetsToRunFiles"

    Dim SheetNames()            As String       'Sheets of one file
    Dim Directions()            As String       'Direction of each of them
    Dim Text                    As String       'Text of one file
    Dim AssetCount              As Long         'Records of assets.csv
    Dim FlowCount               As Long         'Records of flows.csv

'-------------------------------------------------------------------------------
' WRITE RUN.CSV
'-------------------------------------------------------------------------------
    'The field names of the Run sheet are the header, their values the record
        Text = LCR_Excel_Sheets_RunText(RunFields, RunRows)
        LCR_API_Utf8_EncodeText Text, RunData

'-------------------------------------------------------------------------------
' WRITE ASSETS.CSV
'-------------------------------------------------------------------------------
    'One record per row of HQLA
        ReDim SheetNames(1 To 1)
        ReDim Directions(1 To 1)
        SheetNames(1) = LCR_SHEET_ASSETS
        Text = LCR_Excel_Sheets_TableText(SheetNames, vbNullString, Directions, AssetSheets, AssetRows, _
            AssetCount)
        LCR_API_Utf8_EncodeText Text, AssetsData

'-------------------------------------------------------------------------------
' WRITE FLOWS.CSV
'-------------------------------------------------------------------------------
    'One record per row of Outflows, then of Inflows, each with the
    'direction of its sheet
        ReDim SheetNames(1 To 2)
        ReDim Directions(1 To 2)
        SheetNames(1) = LCR_SHEET_OUTFLOWS
        Directions(1) = DIRECTION_OUTFLOW
        SheetNames(2) = LCR_SHEET_INFLOWS
        Directions(2) = DIRECTION_INFLOW
        Text = LCR_Excel_Sheets_TableText(SheetNames, DIRECTION_COLUMN, Directions, FlowSheets, FlowRows, _
            FlowCount)
        LCR_API_Utf8_EncodeText Text, FlowsData

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count the records written
        LCR_Excel_Sheets_SheetsToRunFiles = AssetCount + FlowCount

End Function

Public Function LCR_Excel_Sheets_CellText( _
    ByVal Value As Variant) As String
'
'-------------------------------------------------------------------------------
'                          WRITE A CELL VALUE AS TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of a cell value as the sheet route writes it, without
'   the Windows locale
'
' WHY THIS EXISTS
'   A number or a date typed in a cell must reach the validator as the
'   contract writes it, 1.5 and 2026-06-30, under any regional setting;
'   CStr and Format$ would write 1,5 under an Italian one
'
' INPUTS
'   Value
'     The value of one cell, as Range.Value gives it
'
' RETURNS
'   vbNullString for an empty cell; the text itself for a text; a number
'   with a point and no exponent; a date as YYYY-MM-DD, or with its time
'   as YYYY-MM-DDTHH:MM:SS; TRUE or FALSE; #ERROR for an error value
'
' BEHAVIOR
'   Chooses the writing by the type of the value; a text is never changed,
'   not even trimmed
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_Excel_Sheets_NumberText, LCR_Excel_Sheets_DateText
'
' NOTES
'   A date with a time, a negative number or an error value is written as
'   it is: the validator rejects it, as it would in a file
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the value by its type
        Select Case VarType(Value)
            Case vbEmpty, vbNull
                LCR_Excel_Sheets_CellText = vbNullString
            Case vbString
                LCR_Excel_Sheets_CellText = Value
            Case vbDouble, vbSingle, vbCurrency, vbDecimal
                LCR_Excel_Sheets_CellText = LCR_Excel_Sheets_NumberText(CDbl(Value))
            Case vbInteger, vbLong, vbByte
                LCR_Excel_Sheets_CellText = CStr(Value)
            Case vbDate
                LCR_Excel_Sheets_CellText = LCR_Excel_Sheets_DateText(Value)
            Case vbBoolean
                If Value Then
                    LCR_Excel_Sheets_CellText = TEXT_TRUE
                Else
                    LCR_Excel_Sheets_CellText = TEXT_FALSE
                End If
            Case vbError
                LCR_Excel_Sheets_CellText = ERROR_TEXT
            Case Else
                LCR_Excel_Sheets_CellText = CStr(Value)
        End Select

End Function

Public Function LCR_Excel_Sheets_GetSheet( _
    ByVal SheetName As String) As Worksheet
'
'-------------------------------------------------------------------------------
'                           FIND A SHEET BY ITS NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sheet of this workbook named SheetName
'
' WHY THIS EXISTS
'   A sheet the user renamed or deleted must end the operation with a
'   message that names it, not with error 9
'
' INPUTS
'   SheetName
'     The tab name, such as LCR_SHEET_ASSETS
'
' RETURNS
'   The sheet
'
' BEHAVIOR
'   Looks the name up in ThisWorkbook.Worksheets, as Excel does, without
'   regard to case
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING, naming the sheet, when this
'   workbook has no sheet of that name
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_GetSheet"

    Dim Found       As Worksheet    'The sheet, or Nothing

'-------------------------------------------------------------------------------
' FIND THE SHEET
'-------------------------------------------------------------------------------
    'Look the sheet up; a missing name leaves Found empty
        On Error Resume Next
        Set Found = ThisWorkbook.Worksheets(SheetName)
        On Error GoTo 0
    'Report a missing sheet as a host failure
        If Found Is Nothing Then
            Err.Raise LCR_EXCEL_ERR_SHEET_MISSING, PROC_NAME, _
                "The workbook has no sheet named " & SheetName
        End If
        Set LCR_Excel_Sheets_GetSheet = Found

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the local reference
        Set Found = Nothing

End Function

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function LCR_Excel_Sheets_RunText( _
    ByRef RunFields() As String, _
    ByRef RunRows() As Long) As String
'
'-------------------------------------------------------------------------------
'                          WRITE THE RUN SHEET AS TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of run.csv written from the Run sheet, and the name
'   and row of each of its fields
'
' WHY THIS EXISTS
'   run.csv holds one record; on the sheet its fields are rows, a field
'   name and its value side by side, which reads better than one wide row
'
' INPUTS
'   RunFields
'     Output: the field names, from index 1; index 0 is unused
'
'   RunRows
'     Output: the row of each field
'
' RETURNS
'   The header line and the record line, each ended by LF; the header
'   line alone, empty, when the sheet names no field
'
' BEHAVIOR
'   Reads the name and value columns from the first field row down to the
'   first blank name, then writes the names as the header and the values
'   as the record
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING when the Run sheet is missing
'
' DEPENDENCIES
'   LCR_Excel_Sheets_GetSheet, LCR_Excel_Sheets_CellText,
'   LCR_Excel_Sheets_CsvField, LCR_Excel_Layout
'
' NOTES
'   A field named twice is written twice, and the validator reports it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_RunText"

    Dim Sheet                   As Worksheet    'The Run sheet
    Dim LastRow                 As Long         'Row of the last field
    Dim FieldCount              As Long         'Fields on the sheet
    Dim FieldIndex              As Long         'Field being written
    Dim HeaderFields()          As String       'Names, quoted when needed
    Dim ValueFields()           As String       'Values, quoted when needed
    Dim CellValue               As Variant      'Value of one cell

'-------------------------------------------------------------------------------
' FIND THE FIELDS
'-------------------------------------------------------------------------------
    'Count the rows down to the first blank name
        Set Sheet = LCR_Excel_Sheets_GetSheet(LCR_SHEET_RUN)
        LastRow = LCR_RUN_FIRST_ROW - 1
        Do While Len(LCR_Excel_Sheets_CellText(Sheet.Cells(LastRow + 1, LCR_RUN_NAME_COL).Value)) > 0
            LastRow = LastRow + 1
        Loop
        FieldCount = LastRow - LCR_RUN_FIRST_ROW + 1
        ReDim RunFields(0 To FieldCount)
        ReDim RunRows(0 To FieldCount)

'-------------------------------------------------------------------------------
' WRITE THE TEXT
'-------------------------------------------------------------------------------
    'Write the names as the header and the values as the record
        If FieldCount = 0 Then
            LCR_Excel_Sheets_RunText = vbLf
        Else
            ReDim HeaderFields(1 To FieldCount)
            ReDim ValueFields(1 To FieldCount)
            For FieldIndex = 1 To FieldCount
                RunRows(FieldIndex) = LCR_RUN_FIRST_ROW + FieldIndex - 1
                RunFields(FieldIndex) = LCR_Excel_Sheets_CellText( _
                    Sheet.Cells(RunRows(FieldIndex), LCR_RUN_NAME_COL).Value)
                HeaderFields(FieldIndex) = LCR_Excel_Sheets_CsvField(RunFields(FieldIndex))
                CellValue = Sheet.Cells(RunRows(FieldIndex), LCR_RUN_VALUE_COL).Value
                If VarType(CellValue) = vbCurrency Then
                    CellValue = Sheet.Cells(RunRows(FieldIndex), LCR_RUN_VALUE_COL).Value2
                End If
                ValueFields(FieldIndex) = LCR_Excel_Sheets_CsvField(LCR_Excel_Sheets_CellText(CellValue))
            Next FieldIndex
            LCR_Excel_Sheets_RunText = Join(HeaderFields, FIELD_SEPARATOR) & vbLf & _
                Join(ValueFields, FIELD_SEPARATOR) & vbLf
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the sheet
        Set Sheet = Nothing

End Function

Private Function LCR_Excel_Sheets_TableText( _
    ByRef SheetNames() As String, _
    ByVal DirectionName As String, _
    ByRef Directions() As String, _
    ByRef RecordSheets() As String, _
    ByRef RecordRows() As Long, _
    ByRef RecordCount As Long) As String
'
'-------------------------------------------------------------------------------
'                     WRITE ONE OR MORE SHEETS AS ONE FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the text of one file written from the rows of its sheets, one
'   record per row that holds a value, and the sheet and row of each
'   record
'
' WHY THIS EXISTS
'   assets.csv comes from one sheet and flows.csv from two, whose headers
'   may name their columns in different orders; one file has one header
'
' INPUTS
'   SheetNames
'     The sheets of the file, from index 1, in the order of their records
'
'   DirectionName
'     The column whose value each sheet gives, first in the header;
'     vbNullString for none
'
'   Directions
'     The value of that column for each sheet; read only when
'     DirectionName is not empty
'
'   RecordSheets
'     Output: the sheet of each record from index 1; index 0 is the first
'     sheet, where the header is reported
'
'   RecordRows
'     Output: the row of each record from index 1; index 0 is the header
'     row
'
'   RecordCount
'     Output: the number of records
'
' RETURNS
'   The header line, then one line per record, each ended by LF
'
' BEHAVIOR
'   Reads each sheet's header and values once, as blocks. The file's
'   columns are the header names of the first sheet in their order, then
'   those of the next sheet not yet listed; a name a sheet repeats makes a
'   further column. Each record takes its values from its sheet's
'   columns, and is empty in a column its sheet does not have
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING when a sheet is missing
'
' DEPENDENCIES
'   LCR_Excel_Sheets_GetSheet, LCR_Excel_Sheets_Block,
'   LCR_Excel_Sheets_CellText, LCR_Excel_Sheets_CsvField,
'   LCR_Excel_Layout
'
' NOTES
'   Only the columns with a header name are read; a row is a record when
'   one of them holds a value. The rows are bounded by the used range,
'   not by Range.End, which LibreOffice runs through the window of the
'   document and cannot run on a hidden one
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_TableText"

    Dim SheetCount              As Long         'Sheets of the file
    Dim SheetIndex              As Long         'Sheet being read
    Dim Sheet                   As Worksheet    'That sheet
    Dim Used                    As Range        'Its used range
    Dim LastCols()              As Long         'Last header column of each sheet
    Dim LastRows()              As Long         'Last record row of each sheet
    Dim Headers()               As Variant      'Header values of each sheet
    Dim ColumnNames()           As String       'Columns of the file
    Dim ColumnSources()         As Long         '(column, sheet): offset of the sheet column, 0 for none
    Dim ColumnCount             As Long         'Columns of the file
    Dim ColumnIndex             As Long         'Column being matched or written
    Dim Offset                  As Long         'Sheet column, from 1 at the first column
    Dim HeaderName              As String       'Name in one header cell
    Dim Values                  As Variant      'Values of one sheet
    Dim ExactValues()           As Variant      'Value2 of a sheet column read for a Currency, by offset
    Dim CellValue               As Variant      'Value of one cell
    Dim RowIndex                As Long         'Row of Values being written
    Dim Fields()                As String       'Fields of one record
    Dim HasValue                As Boolean      'True when the row holds a value
    Dim Lines()                 As String       'Header and record lines
    Dim LineCount               As Long         'Lines written
    Dim FirstColumn             As Long         'First column of the file from a sheet

'-------------------------------------------------------------------------------
' READ THE HEADERS
'-------------------------------------------------------------------------------
    'Read each header row up to its last name; the used range bounds the
    'columns and the rows, and blank rows below the records are skipped
    'when the records are written
        SheetCount = UBound(SheetNames)
        ReDim LastCols(1 To SheetCount)
        ReDim LastRows(1 To SheetCount)
        ReDim Headers(1 To SheetCount)
        For SheetIndex = 1 To SheetCount
            Set Sheet = LCR_Excel_Sheets_GetSheet(SheetNames(SheetIndex))
            Set Used = Sheet.UsedRange
            LastCols(SheetIndex) = Used.Column + Used.Columns.Count - 1
            LastRows(SheetIndex) = Used.Row + Used.Rows.Count - 1
            If LastRows(SheetIndex) < LCR_INPUT_HEADER_ROW Then
                LastRows(SheetIndex) = LCR_INPUT_HEADER_ROW
            End If
            If LastCols(SheetIndex) >= LCR_INPUT_FIRST_COL Then
                Headers(SheetIndex) = LCR_Excel_Sheets_Block(Sheet, LCR_INPUT_HEADER_ROW, LCR_INPUT_HEADER_ROW, _
                    LCR_INPUT_FIRST_COL, LastCols(SheetIndex), False)
                Offset = LastCols(SheetIndex) - LCR_INPUT_FIRST_COL + 1
                Do While Offset > 0
                    If Len(LCR_Excel_Sheets_CellText(Headers(SheetIndex)(1, Offset))) > 0 Then Exit Do
                    Offset = Offset - 1
                Loop
                LastCols(SheetIndex) = LCR_INPUT_FIRST_COL + Offset - 1
            End If
        Next SheetIndex

'-------------------------------------------------------------------------------
' LIST THE COLUMNS OF THE FILE
'-------------------------------------------------------------------------------
    'Start with the column the sheets give, then add each header name a
    'sheet has not yet matched
        ColumnCount = 0
        ReDim ColumnNames(1 To 1)
        ReDim ColumnSources(1 To 1, 1 To SheetCount)
        For SheetIndex = 1 To SheetCount
            If LastCols(SheetIndex) >= LCR_INPUT_FIRST_COL Then
                ColumnCount = ColumnCount + LastCols(SheetIndex) - LCR_INPUT_FIRST_COL + 1
            End If
        Next SheetIndex
        ReDim ColumnNames(1 To ColumnCount + 1)
        ReDim ColumnSources(1 To ColumnCount + 1, 1 To SheetCount)
        ColumnCount = 0
        If Len(DirectionName) > 0 Then
            ColumnCount = 1
            ColumnNames(1) = DirectionName
        End If
        FirstColumn = ColumnCount + 1
        For SheetIndex = 1 To SheetCount
            For Offset = 1 To LastCols(SheetIndex) - LCR_INPUT_FIRST_COL + 1
                HeaderName = LCR_Excel_Sheets_CellText(Headers(SheetIndex)(1, Offset))
                If Len(HeaderName) > 0 Then
                    For ColumnIndex = FirstColumn To ColumnCount
                        If ColumnNames(ColumnIndex) = HeaderName And ColumnSources(ColumnIndex, SheetIndex) = 0 Then
                            Exit For
                        End If
                    Next ColumnIndex
                    If ColumnIndex > ColumnCount Then
                        ColumnCount = ColumnCount + 1
                        ColumnNames(ColumnCount) = HeaderName
                    End If
                    ColumnSources(ColumnIndex, SheetIndex) = Offset
                End If
            Next Offset
        Next SheetIndex

'-------------------------------------------------------------------------------
' WRITE THE HEADER
'-------------------------------------------------------------------------------
    'Size the lines for every row of every sheet, then write the header
        LineCount = 1
        For SheetIndex = 1 To SheetCount
            LineCount = LineCount + LastRows(SheetIndex) - LCR_INPUT_HEADER_ROW
        Next SheetIndex
        ReDim Lines(0 To LineCount)
        ReDim RecordSheets(0 To LineCount)
        ReDim RecordRows(0 To LineCount)
        RecordSheets(0) = SheetNames(1)
        RecordRows(0) = LCR_INPUT_HEADER_ROW
        If ColumnCount > 0 Then
            ReDim Fields(1 To ColumnCount)
            For ColumnIndex = 1 To ColumnCount
                Fields(ColumnIndex) = LCR_Excel_Sheets_CsvField(ColumnNames(ColumnIndex))
            Next ColumnIndex
            Lines(0) = Join(Fields, FIELD_SEPARATOR)
        End If
        LineCount = 0

'-------------------------------------------------------------------------------
' WRITE THE RECORDS
'-------------------------------------------------------------------------------
    'Write each row that holds a value in a named column as one record; a
    'sheet with no header name gives no record
        For SheetIndex = 1 To SheetCount
            If LastRows(SheetIndex) >= LCR_INPUT_FIRST_ROW And LastCols(SheetIndex) >= LCR_INPUT_FIRST_COL Then
                Set Sheet = LCR_Excel_Sheets_GetSheet(SheetNames(SheetIndex))
                Values = LCR_Excel_Sheets_Block(Sheet, LCR_INPUT_FIRST_ROW, LastRows(SheetIndex), _
                    LCR_INPUT_FIRST_COL, LastCols(SheetIndex), False)
                ReDim ExactValues(1 To LastCols(SheetIndex) - LCR_INPUT_FIRST_COL + 1)
                For RowIndex = 1 To LastRows(SheetIndex) - LCR_INPUT_FIRST_ROW + 1
                    HasValue = False
                    For ColumnIndex = 1 To ColumnCount
                        Offset = ColumnSources(ColumnIndex, SheetIndex)
                        If Offset > 0 Then
                            CellValue = Values(RowIndex, Offset)
                            If VarType(CellValue) = vbCurrency Then
                                If IsEmpty(ExactValues(Offset)) Then
                                    ExactValues(Offset) = LCR_Excel_Sheets_Block(Sheet, LCR_INPUT_FIRST_ROW, _
                                        LastRows(SheetIndex), LCR_INPUT_FIRST_COL + Offset - 1, _
                                        LCR_INPUT_FIRST_COL + Offset - 1, True)
                                End If
                                CellValue = ExactValues(Offset)(RowIndex, 1)
                            End If
                            Fields(ColumnIndex) = LCR_Excel_Sheets_CellText(CellValue)
                            If Len(Fields(ColumnIndex)) > 0 Then
                                HasValue = True
                            End If
                        Else
                            Fields(ColumnIndex) = vbNullString
                        End If
                    Next ColumnIndex
                    If HasValue Then
                        For ColumnIndex = 1 To ColumnCount
                            Fields(ColumnIndex) = LCR_Excel_Sheets_CsvField(Fields(ColumnIndex))
                        Next ColumnIndex
                        If Len(DirectionName) > 0 Then
                            Fields(1) = LCR_Excel_Sheets_CsvField(Directions(SheetIndex))
                        End If
                        LineCount = LineCount + 1
                        Lines(LineCount) = Join(Fields, FIELD_SEPARATOR)
                        RecordSheets(LineCount) = SheetNames(SheetIndex)
                        RecordRows(LineCount) = LCR_INPUT_FIRST_ROW + RowIndex - 1
                    End If
                Next RowIndex
            End If
        Next SheetIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Keep the lines written and end each one with LF
        RecordCount = LineCount
        ReDim Preserve Lines(0 To LineCount + 1)
        ReDim Preserve RecordSheets(0 To LineCount)
        ReDim Preserve RecordRows(0 To LineCount)
        LCR_Excel_Sheets_TableText = Join(Lines, vbLf)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the sheet
        Set Sheet = Nothing
        Set Used = Nothing

End Function

Private Function LCR_Excel_Sheets_Block( _
    ByVal Sheet As Worksheet, _
    ByVal FirstRow As Long, _
    ByVal LastRow As Long, _
    ByVal FirstCol As Long, _
    ByVal LastCol As Long, _
    ByVal Exact As Boolean) As Variant
'
'-------------------------------------------------------------------------------
'                          READ A BLOCK OF CELL VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the values of the rows FirstRow to LastRow and the columns
'   FirstCol to LastCol as a two-dimensional array from (1, 1): Range.Value,
'   or Range.Value2 when Exact is True
'
' WHY THIS EXISTS
'   One read of a block is much faster than one read per cell, and
'   Range.Value gives a single value, not an array, for a single cell.
'   Range.Value gives a cell formatted as currency as a Currency, rounded
'   to four decimals; Range.Value2 gives its Double
'
' INPUTS
'   Sheet
'     The sheet read
'
'   FirstRow
'     The first row of the block
'
'   LastRow
'     The last row, not above FirstRow
'
'   FirstCol
'     The first column of the block
'
'   LastCol
'     The last column, not left of FirstCol
'
'   Exact
'     True for Range.Value2, False for Range.Value
'
' RETURNS
'   The values, from (1, 1), one row per sheet row
'
' BEHAVIOR
'   Reads a single cell into a one-element array and any other block in
'   one call
'
' ERROR POLICY
'   Errors of the object model propagate
'
' DEPENDENCIES
'   None
'
' NOTES
'   Range.Value2 gives a date as its serial number, so it is read only for
'   a column where Range.Value gave a Currency
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_Block"

    Dim Block       As Range    'The cells read
    Dim OneCell()   As Variant  'The array of a single cell

'-------------------------------------------------------------------------------
' READ
'-------------------------------------------------------------------------------
    'Read a single cell into a one-element array, any other block at once
        Set Block = Sheet.Range(Sheet.Cells(FirstRow, FirstCol), Sheet.Cells(LastRow, LastCol))
        If FirstRow = LastRow And FirstCol = LastCol Then
            ReDim OneCell(1 To 1, 1 To 1)
            If Exact Then
                OneCell(1, 1) = Block.Value2
            Else
                OneCell(1, 1) = Block.Value
            End If
            LCR_Excel_Sheets_Block = OneCell
        ElseIf Exact Then
            LCR_Excel_Sheets_Block = Block.Value2
        Else
            LCR_Excel_Sheets_Block = Block.Value
        End If
        Set Block = Nothing

End Function

Private Function LCR_Excel_Sheets_CsvField( _
    ByVal Text As String) As String
'
'-------------------------------------------------------------------------------
'                           QUOTE A FIELD WHEN NEEDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Text as a CSV field of the contract: between quotes, with
'   each quote doubled, when it holds ";", a quote, CR or LF; unchanged
'   otherwise
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Quote only a field the grammar could not read unquoted
        If InStr(1, Text, FIELD_SEPARATOR, vbBinaryCompare) > 0 Or InStr(1, Text, QUOTE, vbBinaryCompare) > 0 _
            Or InStr(1, Text, vbCr, vbBinaryCompare) > 0 Or InStr(1, Text, vbLf, vbBinaryCompare) > 0 Then
            LCR_Excel_Sheets_CsvField = QUOTE & Replace(Text, QUOTE, QUOTE & QUOTE) & QUOTE
        Else
            LCR_Excel_Sheets_CsvField = Text
        End If

End Function

Private Function LCR_Excel_Sheets_NumberText( _
    ByVal Number As Double) As String
'
'-------------------------------------------------------------------------------
'                       WRITE A NUMBER WITHOUT THE LOCALE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Number with a point as decimal separator, without exponent,
'   without trailing zeros after the point and with a digit before it
'
' WHY THIS EXISTS
'   Str$ is the one conversion of VBA that ignores the locale, but it
'   writes .5 for one half and 1E+16 for ten to the sixteenth, which the
'   contract's number grammar does not accept
'
' INPUTS
'   Number
'     The value of a cell
'
' RETURNS
'   The number as text: 1250, 8000.5, 0.5, 10000000000000000, -2.5
'
' BEHAVIOR
'   Takes the significant digits and the exponent from Str$, at most 15
'   significant digits as Excel keeps them, and places the point by the
'   exponent, padding with zeros
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   A negative number keeps its sign; the validator rejects it, as the
'   contract allows no sign
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_Excel_Sheets.LCR_Excel_Sheets_NumberText"

    Dim Text                    As String       'Str$ of the number, trimmed
    Dim Sign                    As String       'The minus sign, or vbNullString
    Dim Mantissa                As String       'Text before the exponent
    Dim Exponent                As Long         'Power of ten after E; 0 for none
    Dim ExponentAt              As Long         'Position of E; 0 for none
    Dim PointAt                 As Long         'Position of the point in Mantissa; 0 for none
    Dim Digits                  As String       'The digits of Mantissa
    Dim IntegerLength           As Long         'Digits before the point once placed
    Dim Result                  As String       'The number being written

'-------------------------------------------------------------------------------
' SPLIT THE TEXT OF STR$
'-------------------------------------------------------------------------------
    'Take the sign, the mantissa and the exponent
        Text = Trim$(Str$(Number))
        If Left$(Text, 1) = "-" Then
            Sign = "-"
            Text = Mid$(Text, 2)
        End If
        ExponentAt = InStr(1, Text, "E", vbTextCompare)
        If ExponentAt > 0 Then
            Mantissa = Left$(Text, ExponentAt - 1)
            Exponent = CLng(Val(Mid$(Text, ExponentAt + 1)))
        Else
            Mantissa = Text
        End If

'-------------------------------------------------------------------------------
' PLACE THE POINT
'-------------------------------------------------------------------------------
    'Count the digits before the point once the exponent is applied
        PointAt = InStr(1, Mantissa, ".", vbBinaryCompare)
        If PointAt > 0 Then
            Digits = Left$(Mantissa, PointAt - 1) & Mid$(Mantissa, PointAt + 1)
            IntegerLength = PointAt - 1 + Exponent
        Else
            Digits = Mantissa
            IntegerLength = Len(Mantissa) + Exponent
        End If
    'Write the digits with the point, padding with zeros on either side
        If IntegerLength <= 0 Then
            Result = "0." & String$(-IntegerLength, "0") & Digits
        ElseIf IntegerLength >= Len(Digits) Then
            Result = Digits & String$(IntegerLength - Len(Digits), "0")
        Else
            Result = Left$(Digits, IntegerLength) & "." & Mid$(Digits, IntegerLength + 1)
        End If

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Drop the zeros after the point, then a point left alone
        If InStr(1, Result, ".", vbBinaryCompare) > 0 Then
            Do While Right$(Result, 1) = "0"
                Result = Left$(Result, Len(Result) - 1)
            Loop
            If Right$(Result, 1) = "." Then
                Result = Left$(Result, Len(Result) - 1)
            End If
        End If
    'Drop the zeros before the first digit, keeping one before a point
        Do While Len(Result) > 1 And Left$(Result, 1) = "0" And Mid$(Result, 2, 1) <> "."
            Result = Mid$(Result, 2)
        Loop
        If Left$(Result, 1) = "." Then
            Result = "0" & Result
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Put the sign back
        LCR_Excel_Sheets_NumberText = Sign & Result

End Function

Private Function LCR_Excel_Sheets_DateText( _
    ByVal Value As Date) As String
'
'-------------------------------------------------------------------------------
'                        WRITE A DATE WITHOUT THE LOCALE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Value as YYYY-MM-DD, followed by THH:MM:SS when it has a time
'   of day
'
' NOTES
'   The contract accepts a date without a time; the time is written, not
'   dropped, so that the validator reports it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Result      As String   'The date being written

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the date, then any time of day, with fixed-width numbers
        Result = Right$("000" & CStr(Year(Value)), 4) & "-" & Right$("0" & CStr(Month(Value)), 2) & "-" & _
            Right$("0" & CStr(Day(Value)), 2)
        If CDbl(Value) <> Int(CDbl(Value)) Then
            Result = Result & "T" & Right$("0" & CStr(Hour(Value)), 2) & ":" & _
                Right$("0" & CStr(Minute(Value)), 2) & ":" & Right$("0" & CStr(Second(Value)), 2)
        End If
        LCR_Excel_Sheets_DateText = Result

End Function

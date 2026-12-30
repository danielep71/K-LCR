Attribute VB_Name = "LCR_API_InputContract"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: LCR_API_InputContract
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the three files of one run against the input contract and
'   returns every finding, the file digests, the run fingerprint and the
'   reconciliation totals
'
' WHY THIS EXISTS
'   The workbook must accept exactly the input that DATA_CONTRACT.md
'   describes, and give for the same files the same findings, totals and
'   fingerprint as the reference validator tools/check_contract.py (#259).
'   Any finding rejects the whole run
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - LCR_API_InputContract_ValidateInput: the validation of one run
'     - LCR_API_InputContract_CheckValue: the first finding for one value
'       of a given type
'     - LCR_API_InputContract_Fingerprint: the run fingerprint from the
'       digests of the three files
'   Reads the files in the contract's order, run, assets and flows. For
'   each: presence, digest, size, UTF-8, CSV syntax, header, record count
'   and field counts, stopping at the first of these that fails; then one
'   finding at most per field, blank records and duplicate keys; then the
'   run rules, or the asset or flow rules once the run is valid; then the
'   totals of the records without any finding
'
' ERROR POLICY
'   Raises nothing of its own: every problem of the input is a finding.
'   An error of the VBA runtime, such as running out of memory, propagates
'   to the caller unchanged
'
' DEPENDENCIES
'   LCR_API_Contract, LCR_API_Sha256, LCR_API_Utf8, LCR_API_Csv,
'   LCR_API_Reconcile
'
' NOTES
'   The order of the checks and the wording of the messages follow
'   validate_run of tools/check_contract.py. A message quotes a value as
'   Python's repr does, except for the rare characters that only the whole
'   Unicode database marks as not printable (LCR_API_InputContract_Repr).
'   The findings compared with expected.json, code, file, record and
'   column, never depend on that
'
'   The contract's files are run, assets and flows, in that order;
'   TEST_LCR_API_Contract checks that the generated contract still lists
'   them so
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The files of the contract, by their index in LCR_API_Contract
    Private Const RUN_FILE              As Long = 1             'run.csv
    Private Const ASSETS_FILE           As Long = 2             'assets.csv
    Private Const FLOWS_FILE            As Long = 3             'flows.csv
    Private Const INITIAL_FINDINGS      As Long = 64            'Finding slots before the first growth
    Private Const INITIAL_ROWS          As Long = 16            'Reconciliation slots before the first growth
    Private Const NAME_KEY_PREFIX       As String = "k"         'Prefix of a header name as a Collection key

    'The finding codes of the contract
    Private Const CODE_FILE_MISSING     As String = "LCR-FILE-MISSING"      'A file is not there
    Private Const CODE_TOO_LARGE        As String = "LCR-TOO-LARGE"         'Too many bytes or records
    Private Const CODE_ENCODING         As String = "LCR-ENCODING"          'Not UTF-8, or a NUL
    Private Const CODE_SYNTAX           As String = "LCR-SYNTAX"            'Not the CSV grammar
    Private Const CODE_EMPTY            As String = "LCR-EMPTY"             'No header record
    Private Const CODE_DELIMITER        As String = "LCR-DELIMITER"         'Header not split by ";"
    Private Const CODE_HEADER_DUPLICATE As String = "LCR-HEADER-DUPLICATE"  'A column twice
    Private Const CODE_HEADER_MISSING   As String = "LCR-HEADER-MISSING"    'A column absent
    Private Const CODE_HEADER_UNKNOWN   As String = "LCR-HEADER-UNKNOWN"    'A column not in the contract
    Private Const CODE_FIELD_COUNT      As String = "LCR-FIELD-COUNT"       'Fields unlike the header
    Private Const CODE_BLANK_RECORD     As String = "LCR-BLANK-RECORD"      'Every field blank
    Private Const CODE_REQUIRED         As String = "LCR-REQUIRED"          'A required field blank
    Private Const CODE_FORMULA          As String = "LCR-FORMULA"           'Text like a formula
    Private Const CODE_NON_FINITE       As String = "LCR-NON-FINITE"        'NaN or infinity
    Private Const CODE_TYPE             As String = "LCR-TYPE"              'Not of the column's type
    Private Const CODE_PRECISION        As String = "LCR-PRECISION"         'Too many digits
    Private Const CODE_RANGE            As String = "LCR-RANGE"             'Outside the type's range
    Private Const CODE_LENGTH           As String = "LCR-LENGTH"            'Text too long
    Private Const CODE_ALLOWED          As String = "LCR-ALLOWED"           'Not an allowed value
    Private Const CODE_DUPLICATE_KEY    As String = "LCR-DUPLICATE-KEY"     'A key repeated
    Private Const CODE_RECORD_COUNT     As String = "LCR-RECORD-COUNT"      'run.csv not one record
    Private Const CODE_PARAMETER_SET    As String = "LCR-PARAMETER-SET"     'Wrong set for the profile
    Private Const CODE_REGISTER_VERSION As String = "LCR-REGISTER-VERSION"  'Wrong register version
    Private Const CODE_OUT_OF_SCOPE     As String = "LCR-OUT-OF-SCOPE"      'An excluded category
    Private Const CODE_CATEGORY_UNKNOWN As String = "LCR-CATEGORY-UNKNOWN"  'Not a category of the file
    Private Const CODE_COLLATERAL       As String = "LCR-COLLATERAL"        'Collateral rule broken
    Private Const CODE_NETTING_SET      As String = "LCR-NETTING-SET"       'Netting set on a non-derivative
    Private Const CODE_MATURITY         As String = "LCR-MATURITY"          'Maturity missing or too early

    'The column types and category groups of the generated contract
    Private Const TYPE_ID               As String = "id"        'Identifier
    Private Const TYPE_CODE             As String = "code"      'Code
    Private Const TYPE_TEXT             As String = "text"      'Free text
    Private Const TYPE_FLAG             As String = "flag"      'Y or N
    Private Const TYPE_CURRENCY         As String = "currency"  'Three capital letters
    Private Const TYPE_INTEGER          As String = "integer"   'Whole number
    Private Const TYPE_AMOUNT           As String = "amount"    'Decimal number
    Private Const TYPE_DATE             As String = "date"      'YYYY-MM-DD
    Private Const GROUP_ASSET           As String = "asset"     'A liquid-asset category
    Private Const GROUP_EXCLUDED        As String = "excluded"  'A category outside v0.1
    Private Const ANY_ASSET             As String = "*"         'Collateral: any asset category or none
    Private Const LIST_BAR              As String = "|"         'Separator of an allowed-value list

    'The formula characters that may not start a text value
    Private Const FORMULA_CHARACTERS    As String = "=+-@"      'Besides tab and CR


'
'-------------------------------------------------------------------------------
'
'                                  VALIDATION
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_InputContract_ValidateInput( _
    ByVal RunPresent As Boolean, _
    ByRef RunData() As Byte, _
    ByVal AssetsPresent As Boolean, _
    ByRef AssetsData() As Byte, _
    ByVal FlowsPresent As Boolean, _
    ByRef FlowsData() As Byte, _
    ByRef FileSha256() As String, _
    ByRef Fingerprint As String, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String, _
    ByRef ReconCount As Long, _
    ByRef ReconFiles() As String, _
    ByRef ReconItems() As String, _
    ByRef ReconGroups() As String, _
    ByRef ReconValues() As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          VALIDATE THE FILES OF A RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates run.csv, assets.csv and flows.csv against the input contract
'   and returns the findings, the digests, the fingerprint and the totals
'
' WHY THIS EXISTS
'   A run starts only from files the contract accepts; the report must be
'   the one the reference validator gives for the same bytes
'
' INPUTS
'   RunPresent
'     False when run.csv is not in the folder; its data is then ignored
'
'   RunData
'     The bytes of run.csv as read. Read only: ByRef because VBA passes
'     arrays only by reference
'
'   AssetsPresent
'     False when assets.csv is not in the folder
'
'   AssetsData
'     The bytes of assets.csv as read. Read only
'
'   FlowsPresent
'     False when flows.csv is not in the folder
'
'   FlowsData
'     The bytes of flows.csv as read. Read only
'
'   FileSha256
'     Output: from index 1 to 3, in the contract's file order, the digest
'     of each file as 64 lower-case hexadecimal characters; vbNullString
'     for a missing file
'
'   Fingerprint
'     Output: the run fingerprint (LCR_API_InputContract_Fingerprint)
'
'   FindingCount
'     Output: the number of findings
'
'   Codes
'     Output: the finding codes, from index 1; the six finding arrays are
'     erased when there is no finding
'
'   Files
'     Output: the file of each finding: run, assets or flows
'
'   Lines
'     Output: the physical line of each finding; 0 for the whole file
'
'   Records
'     Output: the record of each finding; 0 for the header or the whole
'     file
'
'   Columns
'     Output: the column of each finding; vbNullString when none applies
'
'   Messages
'     Output: the message of each finding, worded as the reference
'     validator words it
'
'   ReconCount
'     Output: the number of reconciliation rows
'
'   ReconFiles
'     Output: the file of each row, from index 1: assets, flows, then run,
'     each only when it was readable
'
'   ReconItems
'     Output: the item of each row: records, records_with_findings,
'     market_value_by_category, market_value_total,
'     amount_by_direction_and_category or amount_by_direction
'
'   ReconGroups
'     Output: the group of a by-group item, such as EU-A-L1-CG-MS or
'     OUTFLOW/EU-O-RETAIL-STABLE; vbNullString for the other items
'
'   ReconValues
'     Output: the count or the exact total as text
'
' RETURNS
'   True when there is no finding, so the run passes; False otherwise
'
' BEHAVIOR
'   - Reads each file in the contract's order with its structural checks
'   - Checks every field of a readable file and marks its records with a
'     finding
'   - Applies the run rules when run.csv has no field finding; with a valid
'     run of a known profile, applies the asset and flow rules to the
'     records without a field finding
'   - Sorts the findings of each file by record, line, column and code
'   - Totals each readable file over the records without any finding
'   - Computes the fingerprint
'
' ERROR POLICY
'   Raises nothing of its own: every problem of the input is a finding.
'   A runtime error, such as running out of memory, propagates unchanged
'
' DEPENDENCIES
'   LCR_API_InputContract_ReadTable, LCR_API_InputContract_CheckFields,
'   LCR_API_InputContract_RunRules, LCR_API_InputContract_AssetRules,
'   LCR_API_InputContract_FlowRules, LCR_API_InputContract_SortFindings,
'   LCR_API_InputContract_AddTotals, LCR_API_InputContract_AddRecon,
'   LCR_API_InputContract_Fingerprint, LCR_API_Contract_LoadColumns,
'   LCR_API_Contract_LoadCategories
'
' NOTES
'   The tables of one file are released before the next file is read, so
'   that the memory at the peak is that of one file. The rows of
'   reconciliation follow the key order of the reference report: the files
'   by name, then the items in a fixed order, then the groups by key
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_ValidateInput"

    Dim Fields()                As String       'Every field of the current file
    Dim FirstField()            As Long         'First field of each record
    Dim FieldCounts()           As Long         'Field count of each record
    Dim RecordLines()           As Long         'Line each record starts on
    Dim Offsets()               As Long         'Header position of each contract column, from 0
    Dim Bad()                   As Boolean      'Records with a finding, from index 1
    Dim Names()                 As String       'Contract columns of the current file
    Dim Types()                 As String       'Their types
    Dim Required()              As Boolean      'Whether each is required
    Dim Allowed()               As String       'Their allowed-value lists
    Dim CategoryCodes()         As String       'Categories of the run's profile
    Dim CategoryGroups()        As String       'Their groups
    Dim CategoryLevels()        As String       'Their asset levels
    Dim CategoryCollateral()    As String       'Their collateral rules
    Dim CategoryDerivative()    As Boolean      'Whether each is a derivative category
    Dim CategoryLookup          As Collection   'Category index by code, case ignored
    Dim CategoryCount           As Long         'Categories of the profile; 0 when the run is not valid
    Dim RecordCount             As Long         'Records of the current file, header included
    Dim ColumnCount             As Long         'Contract columns of the current file
    Dim FileIndex               As Long         'File being validated
    Dim FileStart               As Long         'First finding of the current file
    Dim FieldBadCount           As Long         'Records of the current file with a field finding
    Dim Readable                As Boolean      'The current file passed its structural checks
    Dim RunValid                As Boolean      'run.csv is readable, has one record and no field finding
    Dim RunReadable             As Boolean      'run.csv is readable
    Dim RunRecords              As Long         'Records of run.csv
    Dim RunBadRecords           As Long         'Records of run.csv with a finding
    Dim Profile                 As String       'The run's profile, once the run is valid
    Dim ReportingDate           As String       'The run's reporting date, once the run is valid
    Dim CategoryIndex           As Long         'Category being added to the lookup

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no finding, no row and no digest
        FindingCount = 0
        ReconCount = 0
        Fingerprint = vbNullString
        ReDim FileSha256(1 To LCR_API_Contract_FileCount())
        ReDim Codes(1 To INITIAL_FINDINGS)
        ReDim Files(1 To INITIAL_FINDINGS)
        ReDim Lines(1 To INITIAL_FINDINGS)
        ReDim Records(1 To INITIAL_FINDINGS)
        ReDim Columns(1 To INITIAL_FINDINGS)
        ReDim Messages(1 To INITIAL_FINDINGS)
        ReDim ReconFiles(1 To INITIAL_ROWS)
        ReDim ReconItems(1 To INITIAL_ROWS)
        ReDim ReconGroups(1 To INITIAL_ROWS)
        ReDim ReconValues(1 To INITIAL_ROWS)

'-------------------------------------------------------------------------------
' VALIDATE EACH FILE
'-------------------------------------------------------------------------------
    'Validate the files one at a time, in the contract's order
        For FileIndex = RUN_FILE To FLOWS_FILE
            FileStart = FindingCount + 1
            ColumnCount = LCR_API_Contract_LoadColumns(FileIndex, Names, Types, Required, Allowed)
            'Read the file with its structural checks
            Select Case FileIndex
                Case RUN_FILE
                    Readable = LCR_API_InputContract_ReadTable(FileIndex, RunPresent, RunData, FileSha256, _
                        Names, ColumnCount, Fields, FirstField, FieldCounts, RecordLines, RecordCount, Offsets, _
                        FindingCount, Codes, Files, Lines, Records, Columns, Messages)
                Case ASSETS_FILE
                    Readable = LCR_API_InputContract_ReadTable(FileIndex, AssetsPresent, AssetsData, FileSha256, _
                        Names, ColumnCount, Fields, FirstField, FieldCounts, RecordLines, RecordCount, Offsets, _
                        FindingCount, Codes, Files, Lines, Records, Columns, Messages)
                Case Else
                    Readable = LCR_API_InputContract_ReadTable(FileIndex, FlowsPresent, FlowsData, FileSha256, _
                        Names, ColumnCount, Fields, FirstField, FieldCounts, RecordLines, RecordCount, Offsets, _
                        FindingCount, Codes, Files, Lines, Records, Columns, Messages)
            End Select
            If Readable Then
                'Check every field, then the rules of the file
                Erase Bad
                If RecordCount > 1 Then ReDim Bad(1 To RecordCount - 1)
                FieldBadCount = LCR_API_InputContract_CheckFields(FileIndex, Names, Types, Required, Allowed, _
                    ColumnCount, Offsets, Fields, FirstField, RecordLines, RecordCount, Bad, _
                    FindingCount, Codes, Files, Lines, Records, Columns, Messages)
                If FileIndex = RUN_FILE And FieldBadCount = 0 Then
                    RunValid = LCR_API_InputContract_RunRules(Names, ColumnCount, Offsets, Fields, _
                        FirstField, RecordLines, RecordCount, Bad, Profile, ReportingDate, _
                        FindingCount, Codes, Files, Lines, Records, Columns, Messages)
                End If
                Select Case FileIndex
                    Case RUN_FILE
                        'Load the categories of a valid run's profile once
                        If RunValid Then
                            CategoryCount = LCR_API_Contract_LoadCategories(Profile, CategoryCodes, _
                                CategoryGroups, CategoryLevels, CategoryCollateral, CategoryDerivative)
                            Set CategoryLookup = New Collection
                            For CategoryIndex = 1 To CategoryCount
                                CategoryLookup.Add CategoryIndex, CategoryCodes(CategoryIndex)
                            Next CategoryIndex
                        End If
                        'Keep the run's totals for the end of the report
                        RunReadable = True
                        RunRecords = RecordCount - 1
                        RunBadRecords = LCR_API_InputContract_CountTrue(Bad, RunRecords)
                    Case ASSETS_FILE
                        If CategoryCount > 0 Then
                            LCR_API_InputContract_AssetRules Names, ColumnCount, Offsets, Fields, FirstField, _
                                RecordLines, RecordCount, Bad, CategoryLookup, CategoryCodes, CategoryGroups, _
                                FindingCount, Codes, Files, Lines, Records, Columns, Messages
                        End If
                        LCR_API_InputContract_AddTotals FileIndex, Names, ColumnCount, Offsets, Fields, _
                            FirstField, RecordCount, Bad, ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues
                    Case Else
                        If CategoryCount > 0 Then
                            LCR_API_InputContract_FlowRules Names, ColumnCount, Offsets, Fields, FirstField, _
                                RecordLines, RecordCount, Bad, CategoryLookup, CategoryCodes, CategoryGroups, _
                                CategoryCollateral, CategoryDerivative, ReportingDate, _
                                FindingCount, Codes, Files, Lines, Records, Columns, Messages
                        End If
                        LCR_API_InputContract_AddTotals FileIndex, Names, ColumnCount, Offsets, Fields, _
                            FirstField, RecordCount, Bad, ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues
                End Select
            End If
            'Sort the file's findings and release its tables
            LCR_API_InputContract_SortFindings FileStart, FindingCount, Codes, Files, Lines, Records, _
                Columns, Messages
            Erase Fields
            Erase FirstField
            Erase FieldCounts
            Erase RecordLines
            Erase Bad
        Next FileIndex

'-------------------------------------------------------------------------------
' COMPLETE THE REPORT
'-------------------------------------------------------------------------------
    'Put the run's totals last, as the files are ordered by name
        If RunReadable Then
            LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                LCR_API_Contract_FileName(RUN_FILE), "records", vbNullString, CStr(RunRecords)
            LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                LCR_API_Contract_FileName(RUN_FILE), "records_with_findings", vbNullString, CStr(RunBadRecords)
        End If
    'Trim the findings to their count, erasing them when there is none
        If FindingCount > 0 Then
            ReDim Preserve Codes(1 To FindingCount)
            ReDim Preserve Files(1 To FindingCount)
            ReDim Preserve Lines(1 To FindingCount)
            ReDim Preserve Records(1 To FindingCount)
            ReDim Preserve Columns(1 To FindingCount)
            ReDim Preserve Messages(1 To FindingCount)
        Else
            Erase Codes
            Erase Files
            Erase Lines
            Erase Records
            Erase Columns
            Erase Messages
        End If
    'Trim the rows to their count in the same way
        If ReconCount > 0 Then
            ReDim Preserve ReconFiles(1 To ReconCount)
            ReDim Preserve ReconItems(1 To ReconCount)
            ReDim Preserve ReconGroups(1 To ReconCount)
            ReDim Preserve ReconValues(1 To ReconCount)
        Else
            Erase ReconFiles
            Erase ReconItems
            Erase ReconGroups
            Erase ReconValues
        End If
    'Compute the fingerprint from the digests
        Fingerprint = LCR_API_InputContract_Fingerprint(FileSha256)

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Pass the run only without any finding
        LCR_API_InputContract_ValidateInput = (FindingCount = 0)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the category lookup
        Set CategoryLookup = Nothing
        Exit Function

End Function

Private Function LCR_API_InputContract_ReadTable( _
    ByVal FileIndex As Long, _
    ByVal Present As Boolean, _
    ByRef Data() As Byte, _
    ByRef FileSha256() As String, _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef FieldCounts() As Long, _
    ByRef RecordLines() As Long, _
    ByRef RecordCount As Long, _
    ByRef Offsets() As Long, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String) As Boolean
'
'-------------------------------------------------------------------------------
'                    READ ONE FILE WITH ITS STRUCTURE CHECKS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one file into records and reports the first structural problem
'   that makes it unreadable
'
' WHY THIS EXISTS
'   The field checks and the rules need a file whose records all have the
'   contract's columns; read_table of the reference validator stops at
'   the first structural problem in the same order
'
' INPUTS
'   FileIndex
'     The file, from 1 to 3
'
'   Present
'     False when the file is not in the folder
'
'   Data
'     The file's bytes. Read only
'
'   FileSha256
'     Output: the digest of the file at FileIndex
'
'   Names
'     The contract columns of the file. Read only
'
'   ColumnCount
'     Their number
'
'   Fields
'     Output: every field (LCR_API_Csv_ParseText)
'
'   FirstField
'     Output: the first field of each record
'
'   FieldCounts
'     Output: the field count of each record
'
'   RecordLines
'     Output: the line each record starts on
'
'   RecordCount
'     Output: the records, header included; 0 when the text was not read
'
'   Offsets
'     Output: for each contract column, from index 1, its position in the
'     header, counted from 0
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   True when the file is readable: every later check may run on it
'
' BEHAVIOR
'   In order, each failure ending the reading with one finding, or with
'   the header or field-count findings:
'     - a missing file: LCR-FILE-MISSING
'     - the digest of the bytes, then more bytes than the contract's
'       limit: LCR-TOO-LARGE
'     - bytes that are not UTF-8, or a NUL: LCR-ENCODING
'     - text that breaks the CSV grammar: LCR-SYNTAX on its line
'     - the header findings (LCR_API_InputContract_CheckHeader)
'     - more records than the contract's limit: LCR-TOO-LARGE
'     - each record with a field count unlike the header's:
'       LCR-FIELD-COUNT
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_Sha256_HashBytes, LCR_API_Utf8_DecodeBytes,
'   LCR_API_Csv_ParseText, LCR_API_InputContract_CheckHeader,
'   LCR_API_InputContract_AddFinding, LCR_API_InputContract_CountBytes,
'   LCR_API_Contract
'
' NOTES
'   The digest is taken before the size check, as in the reference, so that
'   a file over the limit still has its digest in the report
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_ReadTable"

    Dim FileName                As String       'The file's name in findings
    Dim Text                    As String       'The decoded file
    Dim Problem                 As String       'A decoding or syntax problem
    Dim ProblemLine             As Long         'The line of a syntax problem
    Dim ByteCount               As Long         'Bytes in the file
    Dim BodyCount               As Long         'Records after the header
    Dim RecordIndex             As Long         'Record being checked
    Dim FindingsBefore          As Long         'Findings before the field-count check

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no record
        RecordCount = 0
        FileName = LCR_API_Contract_FileName(FileIndex)

'-------------------------------------------------------------------------------
' READ THE BYTES
'-------------------------------------------------------------------------------
    'Report a missing file
        If Not Present Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_FILE_MISSING, FileName, 0, 0, vbNullString, LCR_API_Contract_FileOnDisk(FileIndex) & " is missing"
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If
    'Take the digest, then refuse a file over the size limit
        FileSha256(FileIndex) = LCR_API_Sha256_HashBytes(Data)
        ByteCount = LCR_API_InputContract_CountBytes(Data)
        If ByteCount > LCR_API_Contract_MaxBytes() Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_TOO_LARGE, FileName, 0, 0, vbNullString, CStr(ByteCount) & " bytes"
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If
    'Decode the bytes as UTF-8
        If Not LCR_API_Utf8_DecodeBytes(Data, Text, Problem) Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_ENCODING, FileName, 0, 0, vbNullString, Problem
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If

'-------------------------------------------------------------------------------
' SPLIT THE RECORDS
'-------------------------------------------------------------------------------
    'Split the text into records, then release it
        If Not LCR_API_Csv_ParseText(Text, Fields, FirstField, FieldCounts, RecordLines, RecordCount, _
            Problem, ProblemLine) Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_SYNTAX, FileName, ProblemLine, 0, vbNullString, Problem
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If
        Text = vbNullString

'-------------------------------------------------------------------------------
' CHECK THE STRUCTURE
'-------------------------------------------------------------------------------
    'Check the header against the contract's columns
        If Not LCR_API_InputContract_CheckHeader(FileName, Names, ColumnCount, Fields, FirstField, FieldCounts, _
            RecordCount, Offsets, FindingCount, Codes, Files, Lines, Records, Columns, Messages) Then
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If
    'Refuse more records than the contract's limit
        BodyCount = RecordCount - 1
        If BodyCount > LCR_API_Contract_MaxRecords() Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_TOO_LARGE, FileName, 0, 0, vbNullString, CStr(BodyCount) & " records"
            LCR_API_InputContract_ReadTable = False
            Exit Function
        End If
    'Report every record whose field count differs from the header's
        FindingsBefore = FindingCount
        For RecordIndex = 1 To BodyCount
            If FieldCounts(RecordIndex) <> FieldCounts(0) Then
                LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                    CODE_FIELD_COUNT, FileName, RecordLines(RecordIndex), RecordIndex, vbNullString, _
                    CStr(FieldCounts(RecordIndex)) & " fields, the header has " & CStr(FieldCounts(0))
            End If
        Next RecordIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'The file is readable when every record has the header's field count
        LCR_API_InputContract_ReadTable = (FindingCount = FindingsBefore)

End Function

Private Function LCR_API_InputContract_CheckHeader( _
    ByVal FileName As String, _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef FieldCounts() As Long, _
    ByVal RecordCount As Long, _
    ByRef Offsets() As Long, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String) As Boolean
'
'-------------------------------------------------------------------------------
'                     CHECK THE HEADER AGAINST THE CONTRACT
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports the header findings of one file and maps each contract column
'   to its position in the header
'
' WHY THIS EXISTS
'   The header may list the columns in any order, but must list each
'   contract column exactly once and no other
'
' INPUTS
'   FileName
'     The file's name in findings
'
'   Names
'     The contract columns. Read only
'
'   ColumnCount
'     Their number
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   FieldCounts
'     The field count of each record. Read only
'
'   RecordCount
'     The records, header included
'
'   Offsets
'     Output: for each contract column, from index 1, its header position
'     counted from 0; -1 for a missing column
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   True when the header has no finding
'
' BEHAVIOR
'   - No record at all: LCR-EMPTY
'   - A header of one field holding a comma or a tab: LCR-DELIMITER
'   - Otherwise, all of: LCR-HEADER-DUPLICATE for each repeat of a name,
'     LCR-HEADER-MISSING for each contract column absent, in the
'     contract's order, and LCR-HEADER-UNKNOWN once for each name not in
'     the contract, in the header's order
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_InputContract_AddFinding, LCR_API_InputContract_FindName
'
' NOTES
'   Names are compared exactly, case included, as in header_findings of
'   the reference validator. The first position of each name is indexed
'   once, so the time grows with the header's length, not its square
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_CheckHeader"

    Dim HeaderStart             As Long         'Index in Fields of the first header name
    Dim HeaderCount             As Long         'Names in the header
    Dim FindingsBefore          As Long         'Findings before the header check
    Dim Position                As Long         'Header name being checked, from 0
    Dim ColumnIndex             As Long         'Contract column being looked for
    Dim Known                   As Boolean      'The name is a contract column
    Dim HeaderName              As String       'The header name being checked
    Dim Lookup                  As Collection   'First position + 1 of each name, case ignored
    Dim NextSame()              As Long         'Next first position + 1 of a name differing only in case
    Dim Repeated()              As Boolean      'Whether each name appeared earlier in the header
    Dim Found                   As Long         'First position + 1 of a name; 0 when not seen
    Dim LastSame                As Long         'Last position + 1 chained to a name; 0 when new

'-------------------------------------------------------------------------------
' CHECK THE FORM
'-------------------------------------------------------------------------------
    'Report a file with no record
        If RecordCount = 0 Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_EMPTY, FileName, 0, 0, vbNullString, "no header record"
            LCR_API_InputContract_CheckHeader = False
            Exit Function
        End If
    'Report a header split by another delimiter
        HeaderStart = FirstField(0)
        HeaderCount = FieldCounts(0)
        If HeaderCount = 1 Then
            If InStr(1, Fields(HeaderStart), ",", vbBinaryCompare) > 0 Or _
                InStr(1, Fields(HeaderStart), vbTab, vbBinaryCompare) > 0 Then
                LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                    CODE_DELIMITER, FileName, 1, 0, vbNullString, "the header is not delimited by ';'"
                LCR_API_InputContract_CheckHeader = False
                Exit Function
            End If
        End If

'-------------------------------------------------------------------------------
' CHECK THE NAMES
'-------------------------------------------------------------------------------
    'Report each repeat of a header name, indexing the first of each name
        FindingsBefore = FindingCount
        Set Lookup = New Collection
        ReDim NextSame(1 To HeaderCount)
        ReDim Repeated(0 To HeaderCount - 1)
        For Position = 0 To HeaderCount - 1
            HeaderName = Fields(HeaderStart + Position)
            Found = LCR_API_InputContract_FindName(Lookup, Fields, HeaderStart, NextSame, HeaderName, LastSame)
            If Found > 0 Then
                Repeated(Position) = True
                LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                    Messages, CODE_HEADER_DUPLICATE, FileName, 1, 0, HeaderName, HeaderName & " appears twice"
            ElseIf LastSame = 0 Then
                Lookup.Add Position + 1, NAME_KEY_PREFIX & HeaderName
            Else
                NextSame(LastSame) = Position + 1
            End If
        Next Position
    'Report each contract column that is absent, and map the others
        ReDim Offsets(1 To ColumnCount)
        For ColumnIndex = 1 To ColumnCount
            Offsets(ColumnIndex) = LCR_API_InputContract_FindName(Lookup, Fields, HeaderStart, NextSame, _
                Names(ColumnIndex), LastSame) - 1
            If Offsets(ColumnIndex) < 0 Then
                LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                    CODE_HEADER_MISSING, FileName, 1, 0, Names(ColumnIndex), Names(ColumnIndex) & " is missing"
            End If
        Next ColumnIndex
    'Report once each header name that is not a contract column
        For Position = 0 To HeaderCount - 1
            If Not Repeated(Position) Then
                HeaderName = Fields(HeaderStart + Position)
                Known = False
                For ColumnIndex = 1 To ColumnCount
                    If StrComp(Names(ColumnIndex), HeaderName, vbBinaryCompare) = 0 Then
                        Known = True
                        Exit For
                    End If
                Next ColumnIndex
                If Not Known Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_HEADER_UNKNOWN, FileName, 1, 0, HeaderName, _
                        HeaderName & " is not in the contract"
                End If
            End If
        Next Position

    'The header is valid when it gave no finding
        LCR_API_InputContract_CheckHeader = (FindingCount = FindingsBefore)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the index of the names
        Set Lookup = Nothing
        Exit Function

End Function

Private Function LCR_API_InputContract_FindName( _
    ByVal Lookup As Collection, _
    ByRef Fields() As String, _
    ByVal HeaderStart As Long, _
    ByRef NextSame() As Long, _
    ByVal HeaderName As String, _
    ByRef LastSame As Long) As Long
'
'-------------------------------------------------------------------------------
'                        FIND A NAME IN THE HEADER INDEX
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the first position + 1 of the header name that equals
'   HeaderName exactly, among the names indexed so far
'
' WHY THIS EXISTS
'   A header can hold any number of names; comparing each with every
'   earlier one would take time quadratic in their number. A Collection
'   finds a name at once but ignores case, while header names are compared
'   exactly
'
' INPUTS
'   Lookup
'     The first position + 1 of each name, keyed by NAME_KEY_PREFIX and the
'     name, compared as the Collection compares keys, without regard to case
'
'   Fields
'     The fields of the file; the header names start at HeaderStart. Read
'     only
'
'   HeaderStart
'     The index in Fields of the first header name
'
'   NextSame
'     For each first position + 1, the next first position + 1 whose name
'     the Collection takes for the same key; 0 for the last. Read only
'
'   HeaderName
'     The name to find
'
'   LastSame
'     Output: when no indexed name equals HeaderName exactly, the last
'     position + 1 of the chain the Collection returns, to which a new name
'     is chained; 0 when the Collection has no such key
'
' RETURNS
'   The first position + 1 of the name; 0 when it has not been indexed
'
' BEHAVIOR
'   Asks the Collection for the first name of the key; returns 0 at once
'   when it has none, otherwise follows the chain, comparing each name
'   exactly
'
' ERROR POLICY
'   The error of a missing key is suppressed and means "not indexed"
'
' DEPENDENCIES
'   None
'
' NOTES
'   The prefix keeps an empty name a valid Collection key
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_FindName"

    Dim Probe                   As Long         'Position + 1 being compared

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Ask the Collection, a missing key leaving the position at 0
        LastSame = 0
        On Error Resume Next
        Probe = Lookup(NAME_KEY_PREFIX & HeaderName)
        On Error GoTo 0
    'Follow the chain of that key until a name equals HeaderName exactly
        Do While Probe > 0
            If StrComp(Fields(HeaderStart + Probe - 1), HeaderName, vbBinaryCompare) = 0 Then
                LCR_API_InputContract_FindName = Probe
                Exit Function
            End If
            LastSame = Probe
            Probe = NextSame(Probe)
        Loop
        LCR_API_InputContract_FindName = 0

End Function

Private Function LCR_API_InputContract_CheckFields( _
    ByVal FileIndex As Long, _
    ByRef Names() As String, _
    ByRef Types() As String, _
    ByRef Required() As Boolean, _
    ByRef Allowed() As String, _
    ByVal ColumnCount As Long, _
    ByRef Offsets() As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef RecordLines() As Long, _
    ByVal RecordCount As Long, _
    ByRef Bad() As Boolean, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String) As Long
'
'-------------------------------------------------------------------------------
'                     CHECK EVERY FIELD OF A READABLE FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports blank records, the first finding of each field and repeated
'   keys, and marks each record that has one
'
' WHY THIS EXISTS
'   The rules across fields and files apply only to records whose fields
'   are all valid; field_findings of the reference validator marks them in
'   the same way
'
' INPUTS
'   FileIndex
'     The file, from 1 to 3
'
'   Names
'     The contract columns. Read only
'
'   Types
'     Their types. Read only
'
'   Required
'     Whether each is required. Read only
'
'   Allowed
'     Their allowed-value lists. Read only
'
'   ColumnCount
'     Their number
'
'   Offsets
'     The header position of each column. Read only
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   RecordLines
'     The line each record starts on. Read only
'
'   RecordCount
'     The records, header included
'
'   Bad
'     Output: True for each record, from index 1, with a finding
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   The number of records with a finding
'
' BEHAVIOR
'   For each record after the header:
'     - every field blank, by Python's str.isspace: LCR-BLANK-RECORD only
'     - otherwise, for each contract column in order: an empty required
'       field is LCR-REQUIRED; a field that is not empty gets the first
'       finding of LCR_API_InputContract_CheckValue
'     - a key that is not empty and has no finding of its own, already
'       seen without regard to case: LCR-DUPLICATE-KEY, naming the record
'       that first had it
'
' ERROR POLICY
'   The error of a key not yet seen is suppressed and means "first time"
'
' DEPENDENCIES
'   LCR_API_InputContract_CheckValue, LCR_API_InputContract_IsBlank,
'   LCR_API_InputContract_AddFinding, LCR_API_Contract_FileKey
'
' NOTES
'   A key without a finding has the id form, which is ASCII, so folding
'   its ASCII letters gives the same key as Python's casefold, under any
'   Windows locale. The Collection of keys is
'   released when the check ends
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_CheckFields"

    Dim Seen                    As Collection   'First record of each key, case ignored
    Dim FileName                As String       'The file's name in findings
    Dim KeyColumn               As Long         'Contract column of the key; 0 for none
    Dim RecordIndex             As Long         'Record being checked
    Dim ColumnIndex             As Long         'Column being checked
    Dim FieldBase               As Long         'Index in Fields of the record's first field
    Dim FindingsBefore          As Long         'Findings before the record
    Dim BadCount                As Long         'Records with a finding
    Dim FirstRecord             As Long         'Record that first had the key
    Dim AllBlank                As Boolean      'Every field of the record is blank
    Dim KeyHasFinding           As Boolean      'The key field has a finding of its own
    Dim Value                   As String       'Field being checked
    Dim Code                    As String       'Its finding code
    Dim Message                 As String       'Its finding message

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Find the key column, if the file has one
        FileName = LCR_API_Contract_FileName(FileIndex)
        KeyColumn = LCR_API_InputContract_ColumnIndex(Names, ColumnCount, LCR_API_Contract_FileKey(FileIndex))
        Set Seen = New Collection

'-------------------------------------------------------------------------------
' CHECK EACH RECORD
'-------------------------------------------------------------------------------
    'Check the records one by one
        For RecordIndex = 1 To RecordCount - 1
            FieldBase = FirstField(RecordIndex)
            FindingsBefore = FindingCount
            'A record whose every field is blank gets one finding
            AllBlank = True
            For ColumnIndex = 1 To ColumnCount
                If Not LCR_API_InputContract_IsBlank(Fields(FieldBase + Offsets(ColumnIndex))) Then
                    AllBlank = False
                    Exit For
                End If
            Next ColumnIndex
            If AllBlank Then
                LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                    CODE_BLANK_RECORD, FileName, RecordLines(RecordIndex), RecordIndex, vbNullString, _
                    "every field is blank"
            Else
                'Otherwise each field gets its first finding
                KeyHasFinding = False
                For ColumnIndex = 1 To ColumnCount
                    Value = Fields(FieldBase + Offsets(ColumnIndex))
                    If Len(Value) = 0 Then
                        If Required(ColumnIndex) Then
                            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, _
                                Columns, Messages, CODE_REQUIRED, FileName, RecordLines(RecordIndex), _
                                RecordIndex, Names(ColumnIndex), "blank"
                        End If
                    ElseIf LCR_API_InputContract_CheckValue(Value, Types(ColumnIndex), Allowed(ColumnIndex), _
                        Code, Message) Then
                        LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                            Messages, Code, FileName, RecordLines(RecordIndex), RecordIndex, Names(ColumnIndex), _
                            Message
                        If ColumnIndex = KeyColumn Then KeyHasFinding = True
                    End If
                Next ColumnIndex
                'A valid key may not repeat, case ignored
                If KeyColumn > 0 And Not KeyHasFinding Then
                    Value = Fields(FieldBase + Offsets(KeyColumn))
                    If Len(Value) > 0 Then
                        FirstRecord = 0
                        On Error Resume Next
                        FirstRecord = Seen(LCR_API_InputContract_AsciiLower(Value))
                        On Error GoTo 0
                        If FirstRecord > 0 Then
                            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, _
                                Columns, Messages, CODE_DUPLICATE_KEY, FileName, RecordLines(RecordIndex), _
                                RecordIndex, Names(KeyColumn), Value & " repeats record " & CStr(FirstRecord)
                        Else
                            Seen.Add RecordIndex, LCR_API_InputContract_AsciiLower(Value)
                        End If
                    End If
                End If
            End If
            'Mark the record when it has any finding
            If FindingCount > FindingsBefore Then
                Bad(RecordIndex) = True
                BadCount = BadCount + 1
            End If
        Next RecordIndex

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Return the number of records with a finding
        LCR_API_InputContract_CheckFields = BadCount

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the keys
        Set Seen = Nothing
        Exit Function

End Function

'
'-------------------------------------------------------------------------------
'
'                                     RULES
'
'-------------------------------------------------------------------------------
'

Private Function LCR_API_InputContract_RunRules( _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Offsets() As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef RecordLines() As Long, _
    ByVal RecordCount As Long, _
    ByRef Bad() As Boolean, _
    ByRef Profile As String, _
    ByRef ReportingDate As String, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          APPLY THE RULES OF RUN.CSV
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks that run.csv has one record, the parameter set of its profile
'   and the register version the contract cites
'
' WHY THIS EXISTS
'   The run's identity selects the categories and the parameter set of the
'   whole run; run_findings of the reference validator checks it
'
' INPUTS
'   Names
'     The columns of run.csv. Read only
'
'   ColumnCount
'     Their number
'
'   Offsets
'     The header position of each column. Read only
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   RecordLines
'     The line each record starts on. Read only
'
'   RecordCount
'     The records, header included
'
'   Bad
'     The records with a finding; record 1 is marked when a rule fails
'
'   Profile
'     Output: the run's profile when the run is valid
'
'   ReportingDate
'     Output: the run's reporting date when the run is valid
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   True when run.csv has exactly one record; the caller calls this only
'   when no field of run.csv has a finding
'
' BEHAVIOR
'   - Not one record: LCR-RECORD-COUNT, and the run is not valid
'   - A parameter set other than the one of the profile:
'     LCR-PARAMETER-SET
'   - A register version other than the contract's:
'     LCR-REGISTER-VERSION
'   The last two leave the run valid, as in the reference: the categories
'   are still checked
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_InputContract_ColumnIndex, LCR_API_InputContract_AddFinding,
'   LCR_API_Contract_ProfileParameterSet,
'   LCR_API_Contract_SourceRegisterVersion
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
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_RunRules"

    Dim FileName                As String       'run, in findings
    Dim FieldBase               As Long         'Index in Fields of the record's first field
    Dim Expected                As String       'The parameter set of the profile
    Dim ParameterSet            As String       'The run's parameter set
    Dim RegisterVersion         As String       'The run's register version

'-------------------------------------------------------------------------------
' CHECK THE RECORD COUNT
'-------------------------------------------------------------------------------
    'Require exactly one record
        FileName = LCR_API_Contract_FileName(RUN_FILE)
        If RecordCount - 1 <> 1 Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_RECORD_COUNT, FileName, 0, 0, vbNullString, CStr(RecordCount - 1) & " records, expected one"
            LCR_API_InputContract_RunRules = False
            Exit Function
        End If

'-------------------------------------------------------------------------------
' CHECK THE IDENTITY
'-------------------------------------------------------------------------------
    'Read the identity fields of the one record
        FieldBase = FirstField(1)
        Profile = Fields(FieldBase + _
            Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "profile")))
        ReportingDate = Fields(FieldBase + _
            Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "reporting_date")))
        ParameterSet = Fields(FieldBase + _
            Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "parameter_set")))
        RegisterVersion = Fields(FieldBase + _
            Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "source_register_version")))
    'Require the parameter set of the profile
        Expected = LCR_API_Contract_ProfileParameterSet(Profile)
        If Len(Expected) > 0 And StrComp(ParameterSet, Expected, vbBinaryCompare) <> 0 Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_PARAMETER_SET, FileName, RecordLines(1), 1, "parameter_set", _
                "profile " & Profile & " uses " & Expected
            Bad(1) = True
        End If
    'Require the register version the contract cites
        If StrComp(RegisterVersion, CStr(LCR_API_Contract_SourceRegisterVersion()), vbBinaryCompare) <> 0 Then
            LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, Messages, _
                CODE_REGISTER_VERSION, FileName, RecordLines(1), 1, "source_register_version", _
                "the contract cites version " & CStr(LCR_API_Contract_SourceRegisterVersion())
            Bad(1) = True
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'The run is valid with its one record
        LCR_API_InputContract_RunRules = True

End Function

Private Sub LCR_API_InputContract_AssetRules( _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Offsets() As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef RecordLines() As Long, _
    ByVal RecordCount As Long, _
    ByRef Bad() As Boolean, _
    ByVal CategoryLookup As Collection, _
    ByRef CategoryCodes() As String, _
    ByRef CategoryGroups() As String, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String)
'
'-------------------------------------------------------------------------------
'                         APPLY THE RULES OF ASSETS.CSV
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks the category of each asset without a field finding against the
'   liquid-asset categories of the run's profile
'
' WHY THIS EXISTS
'   An asset may name only a liquid-asset category of the profile;
'   asset_findings of the reference validator checks it
'
' INPUTS
'   Names
'     The columns of assets.csv. Read only
'
'   ColumnCount
'     Their number
'
'   Offsets
'     The header position of each column. Read only
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   RecordLines
'     The line each record starts on. Read only
'
'   RecordCount
'     The records, header included
'
'   Bad
'     The records with a finding; updated for each new one
'
'   CategoryLookup
'     The category index by code, case ignored
'
'   CategoryCodes
'     The categories of the profile. Read only
'
'   CategoryGroups
'     Their groups. Read only
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each record without a field finding: an excluded category is
'   LCR-OUT-OF-SCOPE; any other category that is not a liquid-asset
'   category of the profile is LCR-CATEGORY-UNKNOWN
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_InputContract_FindCategory, LCR_API_InputContract_AddFinding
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
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_AssetRules"

    Dim FileName                As String       'assets, in findings
    Dim CategoryOffset          As Long         'Header position of category
    Dim RecordIndex             As Long         'Record being checked
    Dim CategoryIndex           As Long         'Its category; 0 when unknown
    Dim Category                As String       'Its category code

'-------------------------------------------------------------------------------
' CHECK EACH ASSET
'-------------------------------------------------------------------------------
    'Check the category of each record without a field finding
        FileName = LCR_API_Contract_FileName(ASSETS_FILE)
        CategoryOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "category"))
        For RecordIndex = 1 To RecordCount - 1
            If Not Bad(RecordIndex) Then
                Category = Fields(FirstField(RecordIndex) + CategoryOffset)
                CategoryIndex = LCR_API_InputContract_FindCategory(CategoryLookup, CategoryCodes, Category)
                If CategoryIndex = 0 Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_CATEGORY_UNKNOWN, FileName, RecordLines(RecordIndex), RecordIndex, _
                        "category", Category & " is not a liquid-asset category of the profile"
                    Bad(RecordIndex) = True
                ElseIf CategoryGroups(CategoryIndex) = GROUP_EXCLUDED Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_OUT_OF_SCOPE, FileName, RecordLines(RecordIndex), RecordIndex, _
                        "category", Category & " is excluded from v0.1"
                    Bad(RecordIndex) = True
                ElseIf CategoryGroups(CategoryIndex) <> GROUP_ASSET Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_CATEGORY_UNKNOWN, FileName, RecordLines(RecordIndex), RecordIndex, _
                        "category", Category & " is not a liquid-asset category of the profile"
                    Bad(RecordIndex) = True
                End If
            End If
        Next RecordIndex

End Sub

Private Sub LCR_API_InputContract_FlowRules( _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Offsets() As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByRef RecordLines() As Long, _
    ByVal RecordCount As Long, _
    ByRef Bad() As Boolean, _
    ByVal CategoryLookup As Collection, _
    ByRef CategoryCodes() As String, _
    ByRef CategoryGroups() As String, _
    ByRef CategoryCollateral() As String, _
    ByRef CategoryDerivative() As Boolean, _
    ByVal ReportingDate As String, _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String)
'
'-------------------------------------------------------------------------------
'                         APPLY THE RULES OF FLOWS.CSV
'-------------------------------------------------------------------------------
' PURPOSE
'   Checks each flow without a field finding: its category for its
'   direction, its collateral, its netting set and its maturity
'
' WHY THIS EXISTS
'   A flow must name a category of its direction and meet that category's
'   rules; flow_findings of the reference validator checks them
'
' INPUTS
'   Names
'     The columns of flows.csv. Read only
'
'   ColumnCount
'     Their number
'
'   Offsets
'     The header position of each column. Read only
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   RecordLines
'     The line each record starts on. Read only
'
'   RecordCount
'     The records, header included
'
'   Bad
'     The records with a finding; updated for each new one
'
'   CategoryLookup
'     The category index by code, case ignored
'
'   CategoryCodes
'     The categories of the profile. Read only
'
'   CategoryGroups
'     Their groups. Read only
'
'   CategoryCollateral
'     Their collateral rules. Read only
'
'   CategoryDerivative
'     Whether each is a derivative category. Read only
'
'   ReportingDate
'     The run's reporting date, YYYY-MM-DD
'
'   FindingCount
'     The findings so far; updated
'
'   Codes
'     The finding codes; a finding is appended to the six arrays
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   For each record without a field finding:
'     - an excluded category is LCR-OUT-OF-SCOPE, another category not of
'       the flow's direction LCR-CATEGORY-UNKNOWN; either ends the checks
'       of the record
'     - a collateral category against the category's rule:
'       LCR-COLLATERAL
'     - a netting set on a category that is not a derivative category:
'       LCR-NETTING-SET
'     - an inflow without maturity date, or a maturity before the
'       reporting date: LCR-MATURITY
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_InputContract_FindCategory,
'   LCR_API_InputContract_CollateralProblem,
'   LCR_API_InputContract_AddFinding
'
' NOTES
'   Valid dates compare as text in the order of the calendar
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_FlowRules"

    Dim FileName                As String       'flows, in findings
    Dim DirectionOffset         As Long         'Header position of direction
    Dim CategoryOffset          As Long         'Header position of category
    Dim CollateralOffset        As Long         'Header position of collateral_category
    Dim NettingOffset           As Long         'Header position of netting_set_id
    Dim MaturityOffset          As Long         'Header position of maturity_date
    Dim RecordIndex             As Long         'Record being checked
    Dim FieldBase               As Long         'Index in Fields of the record's first field
    Dim RecordLine              As Long         'Line of the record
    Dim CategoryIndex           As Long         'Its category; 0 when unknown
    Dim Direction               As String       'OUTFLOW or INFLOW
    Dim Category                As String       'The category code
    Dim Collateral              As String       'The collateral category
    Dim Maturity                As String       'The maturity date
    Dim Problem                 As String       'A collateral problem

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Find the columns the rules read
        FileName = LCR_API_Contract_FileName(FLOWS_FILE)
        DirectionOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "direction"))
        CategoryOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "category"))
        CollateralOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "collateral_category"))
        NettingOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "netting_set_id"))
        MaturityOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "maturity_date"))

'-------------------------------------------------------------------------------
' CHECK EACH FLOW
'-------------------------------------------------------------------------------
    'Check each record without a field finding
        For RecordIndex = 1 To RecordCount - 1
            If Not Bad(RecordIndex) Then
                FieldBase = FirstField(RecordIndex)
                RecordLine = RecordLines(RecordIndex)
                Direction = Fields(FieldBase + DirectionOffset)
                Category = Fields(FieldBase + CategoryOffset)
                CategoryIndex = LCR_API_InputContract_FindCategory(CategoryLookup, CategoryCodes, Category)
                If CategoryIndex = 0 Then
                    'A category the profile does not know ends the checks
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_CATEGORY_UNKNOWN, FileName, RecordLine, RecordIndex, "category", _
                        Category & " is not an " & LCR_API_InputContract_AsciiLower(Direction) & _
                        " category of the profile"
                    Bad(RecordIndex) = True
                ElseIf CategoryGroups(CategoryIndex) = GROUP_EXCLUDED Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_OUT_OF_SCOPE, FileName, RecordLine, RecordIndex, "category", _
                        Category & " is excluded from v0.1"
                    Bad(RecordIndex) = True
                ElseIf CategoryGroups(CategoryIndex) <> LCR_API_InputContract_AsciiLower(Direction) Then
                    LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                        Messages, CODE_CATEGORY_UNKNOWN, FileName, RecordLine, RecordIndex, "category", _
                        Category & " is not an " & LCR_API_InputContract_AsciiLower(Direction) & _
                        " category of the profile"
                    Bad(RecordIndex) = True
                Else
                    'A category of the direction must meet its rules
                    Collateral = Fields(FieldBase + CollateralOffset)
                    Problem = LCR_API_InputContract_CollateralProblem(Category, Collateral, _
                        CategoryCollateral(CategoryIndex), CategoryLookup, CategoryCodes, CategoryGroups)
                    If Len(Problem) > 0 Then
                        LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                            Messages, CODE_COLLATERAL, FileName, RecordLine, RecordIndex, "collateral_category", _
                            Problem
                        Bad(RecordIndex) = True
                    End If
                    If Len(Fields(FieldBase + NettingOffset)) > 0 And Not CategoryDerivative(CategoryIndex) Then
                        LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                            Messages, CODE_NETTING_SET, FileName, RecordLine, RecordIndex, "netting_set_id", _
                            Category & " is not a derivative category"
                        Bad(RecordIndex) = True
                    End If
                    Maturity = Fields(FieldBase + MaturityOffset)
                    If Direction = "INFLOW" And Len(Maturity) = 0 Then
                        LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                            Messages, CODE_MATURITY, FileName, RecordLine, RecordIndex, "maturity_date", _
                            "an inflow needs its maturity date"
                        Bad(RecordIndex) = True
                    ElseIf Len(Maturity) > 0 And StrComp(Maturity, ReportingDate, vbBinaryCompare) < 0 Then
                        LCR_API_InputContract_AddFinding FindingCount, Codes, Files, Lines, Records, Columns, _
                            Messages, CODE_MATURITY, FileName, RecordLine, RecordIndex, "maturity_date", _
                            Maturity & " is before the reporting date " & ReportingDate
                        Bad(RecordIndex) = True
                    End If
                End If
            End If
        Next RecordIndex

End Sub

Private Function LCR_API_InputContract_CollateralProblem( _
    ByVal Category As String, _
    ByVal Collateral As String, _
    ByVal Rule As String, _
    ByVal CategoryLookup As Collection, _
    ByRef CategoryCodes() As String, _
    ByRef CategoryGroups() As String) As String
'
'-------------------------------------------------------------------------------
'                        CHECK THE COLLATERAL OF A FLOW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns why the collateral category of a flow breaks the rule of its
'   category, or nothing
'
' WHY THIS EXISTS
'   A secured flow names the category of its collateral, and each flow
'   category says whether it takes one; collateral_problem of the
'   reference validator words the problems
'
' INPUTS
'   Category
'     The flow's category
'
'   Collateral
'     The flow's collateral category; vbNullString when blank
'
'   Rule
'     The category's collateral rule: vbNullString for none, "*" for any
'     liquid-asset category or none, otherwise "|A|B|" for one of A and B
'
'   CategoryLookup
'     The category index by code, case ignored
'
'   CategoryCodes
'     The categories of the profile. Read only
'
'   CategoryGroups
'     Their groups. Read only
'
' RETURNS
'   The problem; vbNullString when the rule is met
'
' BEHAVIOR
'   - No rule: any collateral category is a problem
'   - "*": a collateral category that is not a liquid-asset category of
'     the profile is a problem
'   - A list: a blank collateral category, or one not in the list, is a
'     problem
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_InputContract_FindCategory, LCR_API_InputContract_InList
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
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_CollateralProblem"

    Dim AssetIndex              As Long         'The collateral's category; 0 when unknown

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Apply the rule of the category
        LCR_API_InputContract_CollateralProblem = vbNullString
        If Len(Rule) = 0 Then
            If Len(Collateral) > 0 Then
                LCR_API_InputContract_CollateralProblem = Category & " takes no collateral category"
            End If
        ElseIf Rule = ANY_ASSET Then
            If Len(Collateral) > 0 Then
                AssetIndex = LCR_API_InputContract_FindCategory(CategoryLookup, CategoryCodes, Collateral)
                If AssetIndex = 0 Then
                    LCR_API_InputContract_CollateralProblem = Collateral & _
                        " is not a liquid-asset category of the profile"
                ElseIf CategoryGroups(AssetIndex) <> GROUP_ASSET Then
                    LCR_API_InputContract_CollateralProblem = Collateral & _
                        " is not a liquid-asset category of the profile"
                End If
            End If
        ElseIf Len(Collateral) = 0 Then
            LCR_API_InputContract_CollateralProblem = Category & " needs the collateral's category"
        ElseIf Not LCR_API_InputContract_InList(Collateral, Rule) Then
            LCR_API_InputContract_CollateralProblem = Collateral & " is not a collateral category of " & Category
        End If

End Function

'
'-------------------------------------------------------------------------------
'
'                                    VALUES
'
'-------------------------------------------------------------------------------
'

Public Function LCR_API_InputContract_CheckValue( _
    ByVal Value As String, _
    ByVal Kind As String, _
    ByVal Allowed As String, _
    ByRef Code As String, _
    ByRef Message As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          FIND THE FINDING OF A VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the first finding for one value that is not empty, of one
'   column type, with the column's allowed values
'
' WHY THIS EXISTS
'   Each field gets at most one finding, chosen in the order of
'   value_finding of the reference validator; numbers and dates are read
'   from their characters, never through the Windows locale
'
' INPUTS
'   Value
'     The field as read; the caller handles an empty field
'
'   Kind
'     The column type: id, code, flag, currency, integer, amount, date or
'     text
'
'   Allowed
'     The column's allowed values as "|A|B|"; vbNullString for none, a
'     flag column then taking the contract's flag values
'
'   Code
'     Output: the finding code; vbNullString when there is none
'
'   Message
'     Output: the finding message; vbNullString when there is none
'
' RETURNS
'   True when the value has a finding
'
' BEHAVIOR
'   In order, the first that applies:
'     - id, code or text starting with =, +, -, @, tab or CR: LCR-FORMULA
'     - amount: NaN or infinity in any case and sign, LCR-NON-FINITE; not
'       -?(0|[1-9][0-9]*)(.[0-9]+)?, LCR-TYPE; more significant digits
'       than the contract allows, LCR-PRECISION; a minus sign or a value
'       below the contract's minimum, LCR-RANGE
'     - date: not YYYY-MM-DD in digits or not a calendar date, LCR-TYPE;
'       outside the contract's range, LCR-RANGE
'     - integer: not (0|[1-9][0-9]*), LCR-TYPE; outside the contract's
'       range, LCR-RANGE
'     - id or currency not of its form: LCR-TYPE
'     - text longer than the contract allows, in code points: LCR-LENGTH
'     - a value not in the allowed values: LCR-ALLOWED
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_InputContract_AmountFinding, LCR_API_InputContract_DateFinding,
'   LCR_API_InputContract_IntegerFinding, LCR_API_InputContract_IsIdForm,
'   LCR_API_InputContract_IsCurrencyForm, LCR_API_InputContract_Repr,
'   LCR_API_InputContract_InList, LCR_API_Contract
'
' NOTES
'   Under any locale "1.5" passes as an amount and "1,5" is LCR-TYPE:
'
'       If LCR_API_InputContract_CheckValue("1,5", "amount", vbNullString, _
'           Code, Message) Then Debug.Print Code   'LCR-TYPE
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_CheckValue"

    Dim First                   As String       'The value's first character
    Dim List                    As String       'The allowed values that apply

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start with no finding
        Code = vbNullString
        Message = vbNullString

'-------------------------------------------------------------------------------
' CHECK THE VALUE
'-------------------------------------------------------------------------------
    'Refuse text that a spreadsheet would read as a formula
        If Kind = TYPE_ID Or Kind = TYPE_CODE Or Kind = TYPE_TEXT Then
            First = Left$(Value, 1)
            If Len(First) > 0 Then
                If InStr(1, FORMULA_CHARACTERS, First, vbBinaryCompare) > 0 Or First = vbTab Or First = vbCr Then
                    Code = CODE_FORMULA
                    Message = "text may not start with =, +, -, @, a tab or a carriage return"
                End If
            End If
        End If
    'Check the value by its type
        If Len(Code) = 0 Then
            Select Case Kind
                Case TYPE_AMOUNT
                    LCR_API_InputContract_AmountFinding Value, Code, Message
                Case TYPE_DATE
                    LCR_API_InputContract_DateFinding Value, Code, Message
                Case TYPE_INTEGER
                    LCR_API_InputContract_IntegerFinding Value, Code, Message
                Case Else
                    If Kind = TYPE_ID Then
                        If Not LCR_API_InputContract_IsIdForm(Value) Then Code = CODE_TYPE
                    ElseIf Kind = TYPE_CURRENCY Then
                        If Not LCR_API_InputContract_IsCurrencyForm(Value) Then Code = CODE_TYPE
                    ElseIf Kind = TYPE_TEXT Then
                        If LCR_API_InputContract_CodePoints(Value) > LCR_API_Contract_TextMaxLength() Then
                            Code = CODE_LENGTH
                        End If
                    End If
                    If Code = CODE_TYPE Then
                        Message = LCR_API_InputContract_Repr(Value) & " does not have the form of a " & Kind
                    ElseIf Code = CODE_LENGTH Then
                        Message = CStr(LCR_API_InputContract_CodePoints(Value)) & " characters"
                    Else
                        List = Allowed
                        If Len(List) = 0 And Kind = TYPE_FLAG Then List = LCR_API_Contract_FlagValues()
                        If Len(List) > 0 Then
                            If Not LCR_API_InputContract_InList(Value, List) Then
                                Code = CODE_ALLOWED
                                Message = LCR_API_InputContract_Repr(Value) & " is not one of " & _
                                    Replace(Mid$(List, 2, Len(List) - 2), LIST_BAR, ", ")
                            End If
                        End If
                    End If
            End Select
        End If

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report whether a finding was found
        LCR_API_InputContract_CheckValue = (Len(Code) > 0)

End Function

Private Sub LCR_API_InputContract_AmountFinding( _
    ByVal Value As String, _
    ByRef Code As String, _
    ByRef Message As String)
'
'-------------------------------------------------------------------------------
'                         CHECK A VALUE OF TYPE AMOUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the first finding of an amount, or leaves Code empty
'
' WHY THIS EXISTS
'   The amount grammar of the contract has no sign, no exponent, "." as
'   separator and a limit on significant digits; amount_finding of the
'   reference validator checks it in this order
'
' INPUTS
'   Value
'     The amount as read
'
'   Code
'     Output: the finding code, when there is one
'
'   Message
'     Output: the finding message, when there is one
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   LCR-NON-FINITE, then LCR-TYPE, then LCR-PRECISION, then LCR-RANGE
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_InputContract_IsNonFinite, LCR_API_InputContract_IsAmountForm,
'   LCR_API_Reconcile_CompareDecimal, LCR_API_Contract
'
' NOTES
'   The significant digits are the digits left once the sign, the point
'   and the leading zeros are taken away: "0.0012" has two, "100" three.
'   The leading zeros are counted, not cut off one by one, so a long run
'   of them costs one pass
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_AmountFinding"

    Dim Digits                  As String       'The value without sign and point
    Dim FirstSignificant        As Long         'Position of its first digit that is not zero

'-------------------------------------------------------------------------------
' CHECK THE AMOUNT
'-------------------------------------------------------------------------------
    'Apply the checks in the reference order
        If LCR_API_InputContract_IsNonFinite(Value) Then
            Code = CODE_NON_FINITE
            Message = LCR_API_InputContract_Repr(Value) & " is not a finite number"
            Exit Sub
        End If
        If Not LCR_API_InputContract_IsAmountForm(Value) Then
            Code = CODE_TYPE
            Message = LCR_API_InputContract_Repr(Value) & " is not a decimal number with '.' as separator"
            Exit Sub
        End If
        Digits = Replace(Value, "-", vbNullString)
        Digits = Replace(Digits, ".", vbNullString)
        FirstSignificant = 1
        Do While FirstSignificant <= Len(Digits)
            If Mid$(Digits, FirstSignificant, 1) <> "0" Then Exit Do
            FirstSignificant = FirstSignificant + 1
        Loop
        If Len(Digits) - FirstSignificant + 1 > LCR_API_Contract_MaxSignificantDigits() Then
            Code = CODE_PRECISION
            Message = LCR_API_InputContract_Repr(Value) & " has more than " & _
                CStr(LCR_API_Contract_MaxSignificantDigits()) & " significant digits"
            Exit Sub
        End If
        If Left$(Value, 1) = "-" Or LCR_API_Reconcile_CompareDecimal(Value, LCR_API_Contract_AmountMin()) < 0 Then
            Code = CODE_RANGE
            Message = LCR_API_InputContract_Repr(Value) & " is negative"
        End If

End Sub

Private Sub LCR_API_InputContract_DateFinding( _
    ByVal Value As String, _
    ByRef Code As String, _
    ByRef Message As String)
'
'-------------------------------------------------------------------------------
'                          CHECK A VALUE OF TYPE DATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the first finding of a date, or leaves Code empty
'
' WHY THIS EXISTS
'   A date is YYYY-MM-DD in digits, a real day of the Gregorian calendar,
'   inside the contract's range; date_finding of the reference validator
'   checks it in this order
'
' INPUTS
'   Value
'     The date as read
'
'   Code
'     Output: the finding code, when there is one
'
'   Message
'     Output: the finding message, when there is one
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   LCR-TYPE for another form, then LCR-TYPE for a day that does not
'   exist, then LCR-RANGE outside the contract's dates
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_InputContract_IsDigits, LCR_API_InputContract_Repr,
'   LCR_API_Contract
'
' NOTES
'   DateSerial is not used: it would roll an impossible day such as
'   2026-02-30 over into March instead of refusing it. Year 0000 is not a
'   date, as for Python's date
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_DateFinding"

    Dim YearNumber              As Long         'The year
    Dim MonthNumber             As Long         'The month
    Dim DayNumber               As Long         'The day
    Dim LastDay                 As Long         'Days in the month

'-------------------------------------------------------------------------------
' CHECK THE FORM
'-------------------------------------------------------------------------------
    'Require YYYY-MM-DD in ASCII digits
        If Len(Value) <> 10 Then
            Code = CODE_TYPE
        ElseIf Mid$(Value, 5, 1) <> "-" Or Mid$(Value, 8, 1) <> "-" Then
            Code = CODE_TYPE
        ElseIf Not (LCR_API_InputContract_IsDigits(Mid$(Value, 1, 4)) And _
            LCR_API_InputContract_IsDigits(Mid$(Value, 6, 2)) And _
            LCR_API_InputContract_IsDigits(Mid$(Value, 9, 2))) Then
            Code = CODE_TYPE
        End If
        If Len(Code) > 0 Then
            Message = LCR_API_InputContract_Repr(Value) & " is not a date YYYY-MM-DD"
            Exit Sub
        End If

'-------------------------------------------------------------------------------
' CHECK THE DAY
'-------------------------------------------------------------------------------
    'Require a day of the Gregorian calendar
        YearNumber = CLng(Mid$(Value, 1, 4))
        MonthNumber = CLng(Mid$(Value, 6, 2))
        DayNumber = CLng(Mid$(Value, 9, 2))
        Select Case MonthNumber
            Case 1, 3, 5, 7, 8, 10, 12
                LastDay = 31
            Case 4, 6, 9, 11
                LastDay = 30
            Case 2
                If (YearNumber Mod 4 = 0 And YearNumber Mod 100 <> 0) Or YearNumber Mod 400 = 0 Then
                    LastDay = 29
                Else
                    LastDay = 28
                End If
            Case Else
                LastDay = 0
        End Select
        If YearNumber < 1 Or DayNumber < 1 Or DayNumber > LastDay Then
            Code = CODE_TYPE
            Message = LCR_API_InputContract_Repr(Value) & " is not a calendar date"
            Exit Sub
        End If
    'Require a date inside the contract's range
        If StrComp(Value, LCR_API_Contract_DateMin(), vbBinaryCompare) < 0 Or _
            StrComp(Value, LCR_API_Contract_DateMax(), vbBinaryCompare) > 0 Then
            Code = CODE_RANGE
            Message = Value & " is outside " & LCR_API_Contract_DateMin() & " to " & LCR_API_Contract_DateMax()
        End If

End Sub

Private Sub LCR_API_InputContract_IntegerFinding( _
    ByVal Value As String, _
    ByRef Code As String, _
    ByRef Message As String)
'
'-------------------------------------------------------------------------------
'                         CHECK A VALUE OF TYPE INTEGER
'-------------------------------------------------------------------------------
' PURPOSE
'   Sets the first finding of an integer, or leaves Code empty
'
' WHY THIS EXISTS
'   An integer is digits without sign or leading zero, inside the
'   contract's range, as value_finding of the reference validator checks
'
' INPUTS
'   Value
'     The integer as read
'
'   Code
'     Output: the finding code, when there is one
'
'   Message
'     Output: the finding message, when there is one
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   LCR-TYPE for another form; LCR-RANGE for more digits than the maximum
'   has, or a value outside the range
'
' ERROR POLICY
'   None: a value is converted only once its length is known to fit
'
' DEPENDENCIES
'   LCR_API_InputContract_IsDigits, LCR_API_InputContract_Repr,
'   LCR_API_Contract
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
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_IntegerFinding"

    Dim Minimum                 As Long         'The contract's smallest integer
    Dim Maximum                 As Long         'The contract's largest integer

'-------------------------------------------------------------------------------
' CHECK THE INTEGER
'-------------------------------------------------------------------------------
    'Require digits without a leading zero
        If Not LCR_API_InputContract_IsDigits(Value) Or (Len(Value) > 1 And Left$(Value, 1) = "0") Then
            Code = CODE_TYPE
            Message = LCR_API_InputContract_Repr(Value) & " is not an integer"
            Exit Sub
        End If
    'Require a value inside the range, judging a long value by its length
        Minimum = LCR_API_Contract_IntegerMin()
        Maximum = LCR_API_Contract_IntegerMax()
        If Len(Value) > Len(CStr(Maximum)) Then
            Code = CODE_RANGE
        ElseIf CLng(Value) < Minimum Or CLng(Value) > Maximum Then
            Code = CODE_RANGE
        End If
        If Len(Code) > 0 Then
            Message = Value & " is outside " & CStr(Minimum) & " to " & CStr(Maximum)
        End If

End Sub

Private Function LCR_API_InputContract_IsNonFinite( _
    ByVal Value As String) As Boolean
'
'-------------------------------------------------------------------------------
'                         RECOGNIZE NAN OR AN INFINITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True for nan, inf or infinity in any case, with or without
'   one leading sign
'
' NOTES
'   Python's case-insensitive match also takes U+0130 and U+0131 for "i",
'   so they are folded to "i" here; LCase$ is not used, as it follows the
'   Windows locale
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Folded                  As String       'The value folded to lower case
    Dim Position                As Long         'Character being folded
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Fold the value without its sign, then compare with the three words
        If Left$(Value, 1) = "+" Or Left$(Value, 1) = "-" Then Value = Mid$(Value, 2)
        If Len(Value) < 3 Or Len(Value) > 8 Then Exit Function
        For Position = 1 To Len(Value)
            Unit = AscW(Mid$(Value, Position, 1)) And &HFFFF&
            If Unit >= 65 And Unit <= 90 Then Unit = Unit + 32
            If Unit = &H130& Or Unit = &H131& Then Unit = 105
            Folded = Folded & ChrW$(Unit)
        Next Position
        LCR_API_InputContract_IsNonFinite = (Folded = "nan" Or Folded = "inf" Or Folded = "infinity")

End Function

Private Function LCR_API_InputContract_IsAmountForm( _
    ByVal Value As String) As Boolean
'
'-------------------------------------------------------------------------------
'                         RECOGNIZE THE AMOUNT GRAMMAR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Value matches -?(0|[1-9][0-9]*)(\.[0-9]+)?
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim PointAt                 As Long         'Position of the point; 0 for none
    Dim IntegerPart             As String       'Digits before the point

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Check the sign, the integer part and the decimal places in turn
        If Left$(Value, 1) = "-" Then Value = Mid$(Value, 2)
        PointAt = InStr(1, Value, ".", vbBinaryCompare)
        If PointAt = 0 Then
            IntegerPart = Value
        Else
            IntegerPart = Left$(Value, PointAt - 1)
            If Not LCR_API_InputContract_IsDigits(Mid$(Value, PointAt + 1)) Then Exit Function
        End If
        If Not LCR_API_InputContract_IsDigits(IntegerPart) Then Exit Function
        If Len(IntegerPart) > 1 And Left$(IntegerPart, 1) = "0" Then Exit Function
        LCR_API_InputContract_IsAmountForm = True

End Function

Private Function LCR_API_InputContract_IsDigits( _
    ByVal Text As String) As Boolean
'
'-------------------------------------------------------------------------------
'                            RECOGNIZE ASCII DIGITS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Text is one or more of the ASCII digits 0 to 9
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Character being checked
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Refuse an empty text, then every character that is not 0 to 9
        If Len(Text) = 0 Then Exit Function
        For Position = 1 To Len(Text)
            Unit = AscW(Mid$(Text, Position, 1)) And &HFFFF&
            If Unit < 48 Or Unit > 57 Then Exit Function
        Next Position
        LCR_API_InputContract_IsDigits = True

End Function

Private Function LCR_API_InputContract_IsIdForm( _
    ByVal Value As String) As Boolean
'
'-------------------------------------------------------------------------------
'                            RECOGNIZE AN IDENTIFIER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Value matches [A-Za-z0-9][A-Za-z0-9._-]{0,63}, the
'   length limit taken from the contract
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Character being checked
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Check the length, then each character, the first without punctuation
        If Len(Value) < 1 Or Len(Value) > LCR_API_Contract_IdMaxLength() Then Exit Function
        For Position = 1 To Len(Value)
            Unit = AscW(Mid$(Value, Position, 1)) And &HFFFF&
            If Not ((Unit >= 48 And Unit <= 57) Or (Unit >= 65 And Unit <= 90) Or (Unit >= 97 And Unit <= 122)) Then
                If Position = 1 Then Exit Function
                If Unit <> 46 And Unit <> 95 And Unit <> 45 Then Exit Function
            End If
        Next Position
        LCR_API_InputContract_IsIdForm = True

End Function

Private Function LCR_API_InputContract_IsCurrencyForm( _
    ByVal Value As String) As Boolean
'
'-------------------------------------------------------------------------------
'                           RECOGNIZE A CURRENCY CODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Value is three ASCII capital letters, [A-Z]{3}
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Character being checked
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Check the length, then each letter
        If Len(Value) <> 3 Then Exit Function
        For Position = 1 To 3
            Unit = AscW(Mid$(Value, Position, 1)) And &HFFFF&
            If Unit < 65 Or Unit > 90 Then Exit Function
        Next Position
        LCR_API_InputContract_IsCurrencyForm = True

End Function

Private Function LCR_API_InputContract_CodePoints( _
    ByVal Text As String) As Long
'
'-------------------------------------------------------------------------------
'                        COUNT THE CHARACTERS OF A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of Unicode code points in Text, as Python's len
'
' NOTES
'   Len counts UTF-16 code units; a character above U+FFFF takes two, the
'   second a low surrogate, which is not counted again
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Code unit being looked at
    Dim Unit                    As Long         'Its value

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count every unit that is not a low surrogate
        For Position = 1 To Len(Text)
            Unit = AscW(Mid$(Text, Position, 1)) And &HFFFF&
            If Unit < &HDC00& Or Unit > &HDFFF& Then
                LCR_API_InputContract_CodePoints = LCR_API_InputContract_CodePoints + 1
            End If
        Next Position

End Function

Private Function LCR_API_InputContract_IsBlank( _
    ByRef Text As String) As Boolean
'
'-------------------------------------------------------------------------------
'                            RECOGNIZE A BLANK FIELD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Text is empty or holds only the characters for which
'   Python's str.isspace is true, as value.strip() == "" tests
'
' NOTES
'   Those characters are U+0009 to U+000D, U+001C to U+0020, U+0085,
'   U+00A0, U+1680, U+2000 to U+200A, U+2028, U+2029, U+202F, U+205F and
'   U+3000
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Character being checked
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Stop at the first character that is not white space
        For Position = 1 To Len(Text)
            Unit = AscW(Mid$(Text, Position, 1)) And &HFFFF&
            Select Case Unit
                Case 9 To 13, 28 To 32, &H85&, &HA0&, &H1680&, &H2000& To &H200A&, &H2028&, &H2029&, _
                    &H202F&, &H205F&, &H3000&
                Case Else
                    Exit Function
            End Select
        Next Position
        LCR_API_InputContract_IsBlank = True

End Function

Private Function LCR_API_InputContract_AsciiLower( _
    ByVal Value As String) As String
'
'-------------------------------------------------------------------------------
'                       FOLD THE ASCII LETTERS OF A TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Value with A to Z turned into a to z and every other character
'   unchanged
'
' NOTES
'   LCase$ follows the Windows locale: under Turkish casing it turns "I"
'   into a dotless i, so "INFLOW" would not match the group "inflow" and
'   "ID1" would not repeat "id1". The contract's directions and keys are
'   ASCII, and Python folds them letter by letter in the same way
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position        As Long     'Character being folded
    Dim Unit            As Long     'Its code unit
    Dim Folded          As String   'The text with its ASCII letters folded

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Replace each capital letter in place
        Folded = Value
        For Position = 1 To Len(Value)
            Unit = AscW(Mid$(Value, Position, 1)) And &HFFFF&
            If Unit >= 65 And Unit <= 90 Then Mid$(Folded, Position, 1) = ChrW$(Unit + 32)
        Next Position
        LCR_API_InputContract_AsciiLower = Folded

End Function

Private Function LCR_API_InputContract_InList( _
    ByVal Value As String, _
    ByVal List As String) As Boolean
'
'-------------------------------------------------------------------------------
'                         FIND A VALUE IN A BARRED LIST
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Value is one of the values of a list "|A|B|",
'   compared exactly
'
' NOTES
'   A value holding a bar is never in the list, so "A|B" does not match
'   "|A|B|"
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Search for the value between two bars
        If InStr(1, Value, LIST_BAR, vbBinaryCompare) > 0 Then Exit Function
        LCR_API_InputContract_InList = (InStr(1, List, LIST_BAR & Value & LIST_BAR, vbBinaryCompare) > 0)

End Function

Private Function LCR_API_InputContract_Repr( _
    ByVal Value As String) As String
'
'-------------------------------------------------------------------------------
'                          QUOTE A VALUE FOR A MESSAGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Value quoted as Python's repr quotes a str, for the messages
'
' WHY THIS EXISTS
'   The reference validator quotes a bad value with repr, so that a blank,
'   a tab or a quote in it can be seen
'
' INPUTS
'   Value
'     The value to quote
'
' RETURNS
'   The value between single quotes, or double quotes when it holds a
'   single quote and no double quote, with the escapes of repr
'
' BEHAVIOR
'   Escapes the backslash, the chosen quote, tab, LF and CR as \\, \', \t,
'   \n and \r; every other character up to U+001F, from U+007F to U+00A0,
'   and U+00AD as \x and two lower-case hexadecimal digits; the Unicode
'   spaces, line and paragraph separators, the format characters of the
'   General Punctuation block, U+061C, U+180E, U+FEFF, U+FFF9 to U+FFFB,
'   the private-use characters U+E000 to U+F8FF, U+FFFE and U+FFFF as \u
'   and four lower-case hexadecimal digits
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   Python escapes every character it does not count as printable, which
'   needs the whole Unicode database; the others, such as an unassigned
'   code point or a character above U+FFFF that is not printable, are kept
'   as they are here, which changes only the message
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_Repr"

    Dim QuoteMark               As String       'The quote around the value
    Dim Pieces()                As String       'Each character with its escape
    Dim Position                As Long         'Character being quoted
    Dim Character               As String       'That character
    Dim Unit                    As Long         'Its code unit

'-------------------------------------------------------------------------------
' CHOOSE THE QUOTE
'-------------------------------------------------------------------------------
    'Use double quotes only for a value with a single quote and no double quote
        If InStr(1, Value, "'", vbBinaryCompare) > 0 And InStr(1, Value, """", vbBinaryCompare) = 0 Then
            QuoteMark = """"
        Else
            QuoteMark = "'"
        End If

'-------------------------------------------------------------------------------
' ESCAPE THE CHARACTERS
'-------------------------------------------------------------------------------
    'Write each character, escaping those repr escapes, as one piece
        If Len(Value) = 0 Then
            LCR_API_InputContract_Repr = QuoteMark & QuoteMark
            Exit Function
        End If
        ReDim Pieces(1 To Len(Value))
        For Position = 1 To Len(Value)
            Character = Mid$(Value, Position, 1)
            Unit = AscW(Character) And &HFFFF&
            Select Case Unit
                Case 92
                    Pieces(Position) = "\\"
                Case 9
                    Pieces(Position) = "\t"
                Case 10
                    Pieces(Position) = "\n"
                Case 13
                    Pieces(Position) = "\r"
                Case 0 To 31, 127 To 160, 173
                    Pieces(Position) = "\x" & LCase$(Right$("0" & Hex$(Unit), 2))
                Case &H61C&, &H1680&, &H180E&, &H2000& To &H200F&, &H2028& To &H202F&, &H205F& To &H2064&, _
                    &H2066& To &H206F&, &H3000&, &HE000& To &HF8FF&, &HFEFF&, &HFFF9& To &HFFFB&, &HFFFE&, &HFFFF&
                    Pieces(Position) = "\u" & LCase$(Right$("000" & Hex$(Unit), 4))
                Case Else
                    If Character = QuoteMark Then
                        Pieces(Position) = "\" & Character
                    Else
                        Pieces(Position) = Character
                    End If
            End Select
        Next Position

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the pieces once and put the quotes around them
        LCR_API_InputContract_Repr = QuoteMark & Join(Pieces, vbNullString) & QuoteMark

End Function

'
'-------------------------------------------------------------------------------
'
'                              TOTALS AND DIGESTS
'
'-------------------------------------------------------------------------------
'

Private Sub LCR_API_InputContract_AddTotals( _
    ByVal FileIndex As Long, _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByRef Offsets() As Long, _
    ByRef Fields() As String, _
    ByRef FirstField() As Long, _
    ByVal RecordCount As Long, _
    ByRef Bad() As Boolean, _
    ByRef ReconCount As Long, _
    ByRef ReconFiles() As String, _
    ByRef ReconItems() As String, _
    ByRef ReconGroups() As String, _
    ByRef ReconValues() As String)
'
'-------------------------------------------------------------------------------
'                       ADD THE TOTALS OF ASSETS OR FLOWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends the reconciliation rows of assets.csv or flows.csv, over the
'   records without any finding
'
' WHY THIS EXISTS
'   The report reconciles the input with the counts and exact totals of
'   reconciliation in the reference validator
'
' INPUTS
'   FileIndex
'     ASSETS_FILE or FLOWS_FILE
'
'   Names
'     The file's contract columns. Read only
'
'   ColumnCount
'     Their number
'
'   Offsets
'     The header position of each column. Read only
'
'   Fields
'     Every field of the file. Read only
'
'   FirstField
'     The first field of each record. Read only
'
'   RecordCount
'     The records, header included
'
'   Bad
'     The records with any finding. Read only
'
'   ReconCount
'     The rows so far; updated
'
'   ReconFiles
'     The file of each row; a row is appended to the four arrays
'
'   ReconItems
'     The item of each row
'
'   ReconGroups
'     The group of each row
'
'   ReconValues
'     The value of each row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - records and records_with_findings for the file
'   - assets: market_value_by_category for each category, then
'     market_value_total
'   - flows: amount_by_direction_and_category for each direction and
'     category joined by "/", then amount_by_direction for each direction
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_Reconcile_GroupTotals, LCR_API_Reconcile_ExactTotal,
'   LCR_API_InputContract_AddRecon, LCR_API_InputContract_CountTrue,
'   LCR_API_InputContract_ColumnIndex
'
' NOTES
'   A file with no record gives its two counts and, for assets, a total of
'   "0", and no group, as the empty objects of the reference report
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_AddTotals"

    Dim Values()                As String       'The amount of each record
    Dim Keys()                  As String       'The group of each record
    Dim Include()               As Boolean      'True for a record without any finding
    Dim GroupKeys()             As String       'The groups found
    Dim GroupSums()             As String       'Their totals
    Dim FileName                As String       'The file's name in the report
    Dim BodyCount               As Long         'Records after the header
    Dim GroupCount              As Long         'Groups found
    Dim RecordIndex             As Long         'Record being read
    Dim GroupIndex              As Long         'Group being appended
    Dim AmountOffset            As Long         'Header position of the amount
    Dim CategoryOffset          As Long         'Header position of category
    Dim DirectionOffset         As Long         'Header position of direction
    Dim AmountName              As String       'market_value or amount

'-------------------------------------------------------------------------------
' COUNT THE RECORDS
'-------------------------------------------------------------------------------
    'Append the two counts
        FileName = LCR_API_Contract_FileName(FileIndex)
        BodyCount = RecordCount - 1
        LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
            FileName, "records", vbNullString, CStr(BodyCount)
        LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
            FileName, "records_with_findings", vbNullString, CStr(LCR_API_InputContract_CountTrue(Bad, BodyCount))

'-------------------------------------------------------------------------------
' COLLECT THE AMOUNTS
'-------------------------------------------------------------------------------
    'Read the amount and the category of each record
        If FileIndex = ASSETS_FILE Then
            AmountName = "market_value"
        Else
            AmountName = "amount"
        End If
        AmountOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, AmountName))
        CategoryOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "category"))
        If BodyCount > 0 Then
            ReDim Values(1 To BodyCount)
            ReDim Keys(1 To BodyCount)
            ReDim Include(1 To BodyCount)
            For RecordIndex = 1 To BodyCount
                Values(RecordIndex) = Fields(FirstField(RecordIndex) + AmountOffset)
                Keys(RecordIndex) = Fields(FirstField(RecordIndex) + CategoryOffset)
                Include(RecordIndex) = Not Bad(RecordIndex)
            Next RecordIndex
        End If

'-------------------------------------------------------------------------------
' ADD THE TOTALS
'-------------------------------------------------------------------------------
    'Assets: by category, then in total
        If FileIndex = ASSETS_FILE Then
            GroupCount = LCR_API_Reconcile_GroupTotals(Values, Keys, Include, BodyCount, GroupKeys, GroupSums)
            For GroupIndex = 1 To GroupCount
                LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                    FileName, "market_value_by_category", GroupKeys(GroupIndex), GroupSums(GroupIndex)
            Next GroupIndex
            LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                FileName, "market_value_total", vbNullString, LCR_API_Reconcile_ExactTotal(Values, Include, BodyCount)
            Exit Sub
        End If
    'Flows: by direction and category, then by direction
        DirectionOffset = Offsets(LCR_API_InputContract_ColumnIndex(Names, ColumnCount, "direction"))
        For RecordIndex = 1 To BodyCount
            Keys(RecordIndex) = Fields(FirstField(RecordIndex) + DirectionOffset) & "/" & Keys(RecordIndex)
        Next RecordIndex
        GroupCount = LCR_API_Reconcile_GroupTotals(Values, Keys, Include, BodyCount, GroupKeys, GroupSums)
        For GroupIndex = 1 To GroupCount
            LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                FileName, "amount_by_direction_and_category", GroupKeys(GroupIndex), GroupSums(GroupIndex)
        Next GroupIndex
        For RecordIndex = 1 To BodyCount
            Keys(RecordIndex) = Fields(FirstField(RecordIndex) + DirectionOffset)
        Next RecordIndex
        GroupCount = LCR_API_Reconcile_GroupTotals(Values, Keys, Include, BodyCount, GroupKeys, GroupSums)
        For GroupIndex = 1 To GroupCount
            LCR_API_InputContract_AddRecon ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues, _
                FileName, "amount_by_direction", GroupKeys(GroupIndex), GroupSums(GroupIndex)
        Next GroupIndex

End Sub

Public Function LCR_API_InputContract_Fingerprint( _
    ByRef FileSha256() As String) As String
'
'-------------------------------------------------------------------------------
'                          COMPUTE THE RUN FINGERPRINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the run fingerprint: the SHA-256 of the canonical JSON that
'   joins the digests of the contract, the categories and every input file
'
' WHY THIS EXISTS
'   The fingerprint ties a result to the exact bytes of its input and to
'   the contract it was validated against, in the form fingerprint of the
'   reference validator computes
'
' INPUTS
'   FileSha256
'     From index 1 to 3, in the contract's file order, the digest of each
'     file; vbNullString for a missing file. Read only
'
' RETURNS
'   The fingerprint as 64 lower-case hexadecimal characters
'
' BEHAVIOR
'   Writes {"categories":C,"contract":K,"files":{N1:D1,N2:D2,N3:D3}}, the
'   keys in code-point order, without spaces, as json.dumps writes it with
'   sort_keys and the separators "," and ":", and hashes its bytes
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_API_Contract, LCR_API_Sha256_HashBytes,
'   LCR_API_Reconcile_CompareCodePoints
'
' NOTES
'   Every name and digest is ASCII, so the text is its own UTF-8 and needs
'   no JSON escape. With the files run, assets and flows the text is:
'
'       {"categories":"...","contract":"...","files":{"assets":"...",
'       "flows":"...","run":"..."}}
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_Fingerprint"

    Dim Order()                 As Long         'File indexes sorted by name
    Dim Canonical               As String       'The canonical JSON
    Dim TextBytes()             As Byte         'Its bytes
    Dim FileCount               As Long         'Files of the contract
    Dim FileIndex               As Long         'File being placed
    Dim Probe                   As Long         'Position in the insertion sort
    Dim Held                    As Long         'File being inserted
    Dim Position                As Long         'Character being converted

'-------------------------------------------------------------------------------
' WRITE THE CANONICAL TEXT
'-------------------------------------------------------------------------------
    'Sort the files by name
        FileCount = LCR_API_Contract_FileCount()
        ReDim Order(1 To FileCount)
        For FileIndex = 1 To FileCount
            Held = FileIndex
            Probe = FileIndex - 1
            Do While Probe >= 1
                If LCR_API_Reconcile_CompareCodePoints(LCR_API_Contract_FileName(Order(Probe)), _
                    LCR_API_Contract_FileName(Held)) <= 0 Then Exit Do
                Order(Probe + 1) = Order(Probe)
                Probe = Probe - 1
            Loop
            Order(Probe + 1) = Held
        Next FileIndex
    'Join the digests in key order
        Canonical = "{""categories"":""" & LCR_API_Contract_CategoriesSha256() & """,""contract"":""" & _
            LCR_API_Contract_ContractSha256() & """,""files"":{"
        For FileIndex = 1 To FileCount
            If FileIndex > 1 Then Canonical = Canonical & ","
            Canonical = Canonical & """" & LCR_API_Contract_FileName(Order(FileIndex)) & """:""" & _
                FileSha256(Order(FileIndex)) & """"
        Next FileIndex
        Canonical = Canonical & "}}"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Hash the ASCII bytes of the text
        ReDim TextBytes(0 To Len(Canonical) - 1)
        For Position = 1 To Len(Canonical)
            TextBytes(Position - 1) = CByte(AscW(Mid$(Canonical, Position, 1)))
        Next Position
        LCR_API_InputContract_Fingerprint = LCR_API_Sha256_HashBytes(TextBytes)

End Function

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub LCR_API_InputContract_AddFinding( _
    ByRef FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String, _
    ByVal Code As String, _
    ByVal FileName As String, _
    ByVal LineNumber As Long, _
    ByVal RecordNumber As Long, _
    ByVal ColumnName As String, _
    ByVal Message As String)
'
'-------------------------------------------------------------------------------
'                              APPEND ONE FINDING
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one finding to the six arrays, doubling them when they are full
'
' WHY THIS EXISTS
'   Every check reports through one place, so that the six arrays always
'   stay aligned
'
' INPUTS
'   FindingCount
'     The findings so far; incremented
'
'   Codes
'     The finding codes, dimensioned from 1; grown when full
'
'   Files
'     The finding files, dimensioned as Codes
'
'   Lines
'     The finding lines, dimensioned as Codes
'
'   Records
'     The finding records, dimensioned as Codes
'
'   Columns
'     The finding columns, dimensioned as Codes
'
'   Messages
'     The finding messages, dimensioned as Codes
'
'   Code
'     The finding code
'
'   FileName
'     The file: run, assets or flows
'
'   LineNumber
'     The physical line; 0 for the whole file
'
'   RecordNumber
'     The record; 0 for the header or the whole file
'
'   ColumnName
'     The column; vbNullString when none applies
'
'   Message
'     The message
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Doubles the six arrays when every slot is used, then stores the
'   finding in the next slot
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   None
'
' NOTES
'   Doubling keeps the cost of the growth in proportion to the number of
'   findings, which nothing bounds in advance
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_AddFinding"

    Dim Capacity                As Long         'Slots in each array

'-------------------------------------------------------------------------------
' APPEND THE FINDING
'-------------------------------------------------------------------------------
    'Double the arrays when every slot is used
        Capacity = UBound(Codes)
        If FindingCount = Capacity Then
            ReDim Preserve Codes(1 To 2 * Capacity)
            ReDim Preserve Files(1 To 2 * Capacity)
            ReDim Preserve Lines(1 To 2 * Capacity)
            ReDim Preserve Records(1 To 2 * Capacity)
            ReDim Preserve Columns(1 To 2 * Capacity)
            ReDim Preserve Messages(1 To 2 * Capacity)
        End If
    'Store the finding in the next slot
        FindingCount = FindingCount + 1
        Codes(FindingCount) = Code
        Files(FindingCount) = FileName
        Lines(FindingCount) = LineNumber
        Records(FindingCount) = RecordNumber
        Columns(FindingCount) = ColumnName
        Messages(FindingCount) = Message

End Sub

Private Sub LCR_API_InputContract_AddRecon( _
    ByRef ReconCount As Long, _
    ByRef ReconFiles() As String, _
    ByRef ReconItems() As String, _
    ByRef ReconGroups() As String, _
    ByRef ReconValues() As String, _
    ByVal FileName As String, _
    ByVal Item As String, _
    ByVal Group As String, _
    ByVal Value As String)
'
'-------------------------------------------------------------------------------
'                         APPEND ONE RECONCILIATION ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one row to the four reconciliation arrays, doubling them when
'   every slot is used
'
' NOTES
'   The arrays start with INITIAL_ROWS slots and are trimmed once at the
'   end of the validation. A run whose categories are not checked can hold
'   as many groups as records, so the arrays never grow one row at a time
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Capacity        As Long     'Slots in each array

'-------------------------------------------------------------------------------
' APPEND THE ROW
'-------------------------------------------------------------------------------
    'Double the arrays when every slot is used
        Capacity = UBound(ReconFiles)
        If ReconCount = Capacity Then
            ReDim Preserve ReconFiles(1 To 2 * Capacity)
            ReDim Preserve ReconItems(1 To 2 * Capacity)
            ReDim Preserve ReconGroups(1 To 2 * Capacity)
            ReDim Preserve ReconValues(1 To 2 * Capacity)
        End If
    'Store the row in the next slot
        ReconCount = ReconCount + 1
        ReconFiles(ReconCount) = FileName
        ReconItems(ReconCount) = Item
        ReconGroups(ReconCount) = Group
        ReconValues(ReconCount) = Value

End Sub

Private Sub LCR_API_InputContract_SortFindings( _
    ByVal FirstIndex As Long, _
    ByVal LastIndex As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String)
'
'-------------------------------------------------------------------------------
'                          SORT THE FINDINGS OF A FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sorts the findings from FirstIndex to LastIndex by record, line, column
'   and code, keeping the order of equal findings
'
' WHY THIS EXISTS
'   The reference validator sorts all findings by file, record, line,
'   column and code with Python's stable sort; the findings of each file
'   are contiguous and the files come in the contract's order, so sorting
'   each file's findings gives the same order
'
' INPUTS
'   FirstIndex
'     The first finding of the file
'
'   LastIndex
'     The last finding of the file; below FirstIndex for none
'
'   Codes
'     The finding codes; the six arrays are reordered together
'
'   Files
'     The finding files
'
'   Lines
'     The finding lines
'
'   Records
'     The finding records
'
'   Columns
'     The finding columns
'
'   Messages
'     The finding messages
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Sorts a list of indexes with a bottom-up merge sort, skipping each
'   merge whose two runs are already in order, then moves the six arrays
'   into that order when anything moved
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   LCR_API_InputContract_CompareFindings
'
' NOTES
'   Findings are mostly produced in record order, so most merges are
'   skipped and a large file costs little more than one pass
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "LCR_API_InputContract.LCR_API_InputContract_SortFindings"

    Dim Order()                 As Long         'Finding indexes in sorted order
    Dim Merged()                As Long         'Buffer of one merge
    Dim NewCodes()              As String       'Codes in the new order
    Dim NewFiles()              As String       'Files in the new order
    Dim NewLines()              As Long         'Lines in the new order
    Dim NewRecords()            As Long         'Records in the new order
    Dim NewColumns()            As String       'Columns in the new order
    Dim NewMessages()           As String       'Messages in the new order
    Dim RunWidth                As Long         'Length of the runs being merged
    Dim RunStart                As Long         'First position of the left run
    Dim Middle                  As Long         'Last position of the left run
    Dim RunEnd                  As Long         'Last position of the right run
    Dim LeftPosition            As Long         'Next position of the left run
    Dim RightPosition           As Long         'Next position of the right run
    Dim Target                  As Long         'Next position of the buffer
    Dim Position                As Long         'Position being copied
    Dim Moved                   As Boolean      'A merge changed the order

'-------------------------------------------------------------------------------
' SORT THE INDEXES
'-------------------------------------------------------------------------------
    'Nothing to sort with fewer than two findings
        If LastIndex - FirstIndex < 1 Then Exit Sub
    'Start from the order of production
        ReDim Order(FirstIndex To LastIndex)
        ReDim Merged(FirstIndex To LastIndex)
        For Position = FirstIndex To LastIndex
            Order(Position) = Position
        Next Position
    'Merge runs of doubling width, skipping runs already in order
        RunWidth = 1
        Do While RunWidth <= LastIndex - FirstIndex
            For RunStart = FirstIndex To LastIndex Step 2 * RunWidth
                Middle = RunStart + RunWidth - 1
                RunEnd = RunStart + 2 * RunWidth - 1
                If RunEnd > LastIndex Then RunEnd = LastIndex
                If Middle < RunEnd Then
                    If LCR_API_InputContract_CompareFindings(Order(Middle), Order(Middle + 1), Codes, Lines, _
                        Records, Columns) > 0 Then
                        LeftPosition = RunStart
                        RightPosition = Middle + 1
                        For Target = RunStart To RunEnd
                            If RightPosition > RunEnd Then
                                Merged(Target) = Order(LeftPosition)
                                LeftPosition = LeftPosition + 1
                            ElseIf LeftPosition > Middle Then
                                Merged(Target) = Order(RightPosition)
                                RightPosition = RightPosition + 1
                            ElseIf LCR_API_InputContract_CompareFindings(Order(LeftPosition), _
                                Order(RightPosition), Codes, Lines, Records, Columns) <= 0 Then
                                Merged(Target) = Order(LeftPosition)
                                LeftPosition = LeftPosition + 1
                            Else
                                Merged(Target) = Order(RightPosition)
                                RightPosition = RightPosition + 1
                            End If
                        Next Target
                        For Target = RunStart To RunEnd
                            Order(Target) = Merged(Target)
                        Next Target
                        Moved = True
                    End If
                End If
            Next RunStart
            RunWidth = 2 * RunWidth
        Loop
        If Not Moved Then Exit Sub

'-------------------------------------------------------------------------------
' REORDER THE FINDINGS
'-------------------------------------------------------------------------------
    'Copy the findings in the sorted order, then back
        ReDim NewCodes(FirstIndex To LastIndex)
        ReDim NewFiles(FirstIndex To LastIndex)
        ReDim NewLines(FirstIndex To LastIndex)
        ReDim NewRecords(FirstIndex To LastIndex)
        ReDim NewColumns(FirstIndex To LastIndex)
        ReDim NewMessages(FirstIndex To LastIndex)
        For Position = FirstIndex To LastIndex
            NewCodes(Position) = Codes(Order(Position))
            NewFiles(Position) = Files(Order(Position))
            NewLines(Position) = Lines(Order(Position))
            NewRecords(Position) = Records(Order(Position))
            NewColumns(Position) = Columns(Order(Position))
            NewMessages(Position) = Messages(Order(Position))
        Next Position
        For Position = FirstIndex To LastIndex
            Codes(Position) = NewCodes(Position)
            Files(Position) = NewFiles(Position)
            Lines(Position) = NewLines(Position)
            Records(Position) = NewRecords(Position)
            Columns(Position) = NewColumns(Position)
            Messages(Position) = NewMessages(Position)
        Next Position

End Sub

Private Function LCR_API_InputContract_CompareFindings( _
    ByVal FirstIndex As Long, _
    ByVal SecondIndex As Long, _
    ByRef Codes() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String) As Long
'
'-------------------------------------------------------------------------------
'                              ORDER TWO FINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the order of two findings of one file: by record, line, column
'   in code-point order, then code
'
' RETURNS
'   -1, 0 or 1, as the first finding sorts before, with or after the second
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare the keys in turn until one differs
        If Records(FirstIndex) <> Records(SecondIndex) Then
            LCR_API_InputContract_CompareFindings = Sgn(Records(FirstIndex) - Records(SecondIndex))
        ElseIf Lines(FirstIndex) <> Lines(SecondIndex) Then
            LCR_API_InputContract_CompareFindings = Sgn(Lines(FirstIndex) - Lines(SecondIndex))
        Else
            LCR_API_InputContract_CompareFindings = _
                LCR_API_Reconcile_CompareCodePoints(Columns(FirstIndex), Columns(SecondIndex))
            If LCR_API_InputContract_CompareFindings = 0 Then
                LCR_API_InputContract_CompareFindings = StrComp(Codes(FirstIndex), Codes(SecondIndex), vbBinaryCompare)
            End If
        End If

End Function

Private Function LCR_API_InputContract_FindCategory( _
    ByVal CategoryLookup As Collection, _
    ByRef CategoryCodes() As String, _
    ByVal Code As String) As Long
'
'-------------------------------------------------------------------------------
'                          FIND A CATEGORY BY ITS CODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the index of the category whose code equals Code exactly
'
' RETURNS
'   The index; 0 when the profile has no such category
'
' NOTES
'   A Collection ignores case, so its answer is checked again exactly: a
'   code in the wrong case is not a category
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim CategoryIndex           As Long         'The index the Collection gives

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Ask the Collection, a missing code leaving the index at 0
        On Error Resume Next
        CategoryIndex = CategoryLookup(Code)
        On Error GoTo 0
        If CategoryIndex > 0 Then
            If StrComp(CategoryCodes(CategoryIndex), Code, vbBinaryCompare) <> 0 Then CategoryIndex = 0
        End If
        LCR_API_InputContract_FindCategory = CategoryIndex

End Function

Private Function LCR_API_InputContract_ColumnIndex( _
    ByRef Names() As String, _
    ByVal ColumnCount As Long, _
    ByVal ColumnName As String) As Long
'
'-------------------------------------------------------------------------------
'                            FIND A CONTRACT COLUMN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the index of the contract column called ColumnName
'
' RETURNS
'   The index; 0 when the file has no such column or ColumnName is empty
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim ColumnIndex             As Long         'Column being compared

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare each column's name exactly
        If Len(ColumnName) = 0 Then Exit Function
        For ColumnIndex = 1 To ColumnCount
            If StrComp(Names(ColumnIndex), ColumnName, vbBinaryCompare) = 0 Then
                LCR_API_InputContract_ColumnIndex = ColumnIndex
                Exit Function
            End If
        Next ColumnIndex

End Function

Private Function LCR_API_InputContract_CountTrue( _
    ByRef Flags() As Boolean, _
    ByVal Count As Long) As Long
'
'-------------------------------------------------------------------------------
'                             COUNT THE TRUE FLAGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns how many of Flags(1) to Flags(Count) are True
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position                As Long         'Flag being read

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Count each True flag
        For Position = 1 To Count
            If Flags(Position) Then
                LCR_API_InputContract_CountTrue = LCR_API_InputContract_CountTrue + 1
            End If
        Next Position

End Function

Private Function LCR_API_InputContract_CountBytes( _
    ByRef Data() As Byte) As Long
'
'-------------------------------------------------------------------------------
'                                COUNT THE BYTES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of bytes in Data; 0 for an array never dimensioned
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Count                   As Long         'Bytes found

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Read the bounds, an undimensioned array leaving the count at 0
        On Error Resume Next
        Count = UBound(Data) - LBound(Data) + 1
        On Error GoTo 0
        If Count < 0 Then Count = 0
        LCR_API_InputContract_CountBytes = Count

End Function

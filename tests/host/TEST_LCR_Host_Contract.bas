Attribute VB_Name = "TEST_LCR_Host_Contract"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_Host_Contract
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the input validator on run folders read from disk by the host and
'   reports, for each folder, the findings, the totals, the file digests
'   and the run fingerprint as log records
'
' WHY THIS EXISTS
'   The input contract requires the workbook to give, for every folder of
'   tests/contract/, the findings of expected.json in the same order and,
'   for a valid run, the totals and the fingerprint of the reference
'   validator tools/check_contract.py. The expected values live in that
'   tool and in expected.json, so this suite does not repeat them: it
'   writes what the workbook found, and tools/check_excel_run.py compares
'   each record with the reference validator at the same commit
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - TEST_LCR_Host_Contract_Report: the records of every folder under a
'       contract folder, in code-point order of their names
'     - TEST_LCR_Host_Contract_LargeReport: the record of one large run
'       folder, with the time taken to read and to validate it
'     - TEST_LCR_Host_Contract_SheetsReport: the records of the run on the
'       workbook's own input sheets
'   Each folder is read with LCR_Excel_Files_ReadRunFiles, the sheets are
'   written out with LCR_Excel_Sheets_SheetsToRunFiles, and the files are
'   validated with LCR_API_InputContract_ValidateInput, as the workbook
'   does
'
' ERROR POLICY
'   An error while reading or validating a folder propagates: the caller
'   records it, and the missing records fail the evidence check
'
' DEPENDENCIES
'   LCR_Excel_Files, LCR_Excel_Sheets, LCR_API_InputContract
'
' NOTES
'   A record names a folder, never its path, so that the evidence holds
'   no machine detail. Times are whole milliseconds, so that no locale
'   decimal separator enters the log. The sheets report shows that the
'   numbers and dates of the sheets are written without the Windows
'   locale: tools/check_excel_run.py predicts the files from the template
'   with tools/sheet_route.py
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const FIELD_SEPARATOR       As String = "; "        'Between the fields of a record
    Private Const SECONDS_PER_DAY       As Double = 86400       'Seconds after which Timer starts again
    Private Const NOT_PRESENT           As String = "missing"   'Digest field of a missing file


'
'-------------------------------------------------------------------------------
'
'                                    REPORTS
'
'-------------------------------------------------------------------------------
'

Public Function TEST_LCR_Host_Contract_Report( _
    ByVal ContractFolder As String) As String
'
'-------------------------------------------------------------------------------
'                   REPORT EVERY FOLDER OF THE CONTRACT TESTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the records of every run folder directly under ContractFolder,
'   followed by an END record with their number
'
' WHY THIS EXISTS
'   tests/contract/ holds one folder per case; each must be validated from
'   disk, as a user's folder is
'
' INPUTS
'   ContractFolder
'     The folder that holds the case folders, such as tests/contract/ of a
'     checkout
'
' RETURNS
'   The records, one per line, each line ending with vbLf: for each case
'   folder its CONTRACT record, then its FINDING records in the
'   validator's order, then its TOTAL records; at the end
'   "END=CONTRACT; cases=<n>"
'
' BEHAVIOR
'   Lists the subfolders with Dir$, sorts their names by code point and
'   reports each with TEST_LCR_Host_Contract_FolderRecords
'
' ERROR POLICY
'   Errors propagate
'
' DEPENDENCIES
'   TEST_LCR_Host_Contract_CaseNames, TEST_LCR_Host_Contract_FolderRecords
'
' NOTES
'   Files directly under ContractFolder, such as expected.json, are not
'   cases
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_Report"

    Dim Names()                 As String       'Case folder names, from index 1
    Dim NameCount               As Long         'Their number
    Dim NameIndex               As Long         'Case being reported
    Dim Pieces()                As String       'Records of each case, then the END record
    Dim Prefix                  As String       'ContractFolder with one final separator

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'List the case folders in a fixed order
        Prefix = TEST_LCR_Host_Contract_WithSeparator(ContractFolder)
        NameCount = TEST_LCR_Host_Contract_CaseNames(Prefix, Names)
    'Report each case, then the count
        ReDim Pieces(0 To NameCount)
        For NameIndex = 1 To NameCount
            Pieces(NameIndex - 1) = TEST_LCR_Host_Contract_FolderRecords(Prefix & Names(NameIndex), _
                Names(NameIndex), "CONTRACT", vbNullString)
        Next NameIndex
        Pieces(NameCount) = "END=CONTRACT" & FIELD_SEPARATOR & "cases=" & CStr(NameCount) & vbLf
        TEST_LCR_Host_Contract_Report = Join(Pieces, vbNullString)

End Function

Public Function TEST_LCR_Host_Contract_LargeReport( _
    ByVal LargeFolder As String) As String
'
'-------------------------------------------------------------------------------
'                           REPORT A LARGE RUN FOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the records of one run folder, with the time taken to read its
'   files and to validate them
'
' WHY THIS EXISTS
'   The input contract admits a flows.csv of 1,000,000 records; the
'   workbook must validate one without running out of memory, and the time
'   it takes must be recorded
'
' INPUTS
'   LargeFolder
'     The run folder, prepared by tools/Run-KLCR-ExcelEvidence.ps1 with
'     tools/check_excel_run.py --write-large
'
' RETURNS
'   The LARGE record, with read_ms and validate_ms, then the FINDING and
'   TOTAL records, each line ending with vbLf
'
' BEHAVIOR
'   Reports the folder with TEST_LCR_Host_Contract_FolderRecords under the
'   name "large"
'
' ERROR POLICY
'   Errors propagate, running out of memory included
'
' DEPENDENCIES
'   TEST_LCR_Host_Contract_FolderRecords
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
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_LargeReport"

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Report the folder with its timings
        TEST_LCR_Host_Contract_LargeReport = TEST_LCR_Host_Contract_FolderRecords( _
            TEST_LCR_Host_Contract_WithSeparator(LargeFolder), "large", "LARGE", "timed")

End Function

Public Function TEST_LCR_Host_Contract_SheetsReport() As String

'
'-------------------------------------------------------------------------------
'                      REPORT THE RUN ON THE INPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the records of the run on the workbook's Run, HQLA, Outflows
'   and Inflows sheets, written out as the three files and validated
'
' WHY THIS EXISTS
'   Validate inputs writes the sheets out as files; only a run in Excel,
'   under the user's locale, shows that the numbers and dates of the cells
'   become the same bytes as the reference writes
'
' INPUTS
'   None
'
' RETURNS
'   The SHEETS record, with the number of records written, then the
'   FINDING and TOTAL records, each line ending with vbLf
'
' BEHAVIOR
'   Writes the files with LCR_Excel_Sheets_SheetsToRunFiles and reports
'   them with TEST_LCR_Host_Contract_RunRecords under the name "template"
'
' ERROR POLICY
'   Errors propagate, a missing input sheet included
'
' DEPENDENCIES
'   LCR_Excel_Sheets_SheetsToRunFiles, TEST_LCR_Host_Contract_RunRecords
'
' NOTES
'   The evidence workbook is built from the template, so its sheets hold
'   the synthetic run tests/contract/eu-valid as the template holds it
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_SheetsReport"

    Dim RunData()               As Byte         'Bytes of run.csv
    Dim AssetsData()            As Byte         'Bytes of assets.csv
    Dim FlowsData()             As Byte         'Bytes of flows.csv
    Dim RunFields()             As String       'Fields of the Run sheet
    Dim RunRows()               As Long         'Their rows
    Dim AssetSheets()           As String       'Sheet of each asset record
    Dim AssetRows()             As Long         'Its row
    Dim FlowSheets()            As String       'Sheet of each flow record
    Dim FlowRows()              As Long         'Its row
    Dim RecordCount             As Long         'Records of assets.csv and flows.csv

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the sheets out, then report the files
        RecordCount = LCR_Excel_Sheets_SheetsToRunFiles(RunData, AssetsData, FlowsData, RunFields, RunRows, _
            AssetSheets, AssetRows, FlowSheets, FlowRows)
        TEST_LCR_Host_Contract_SheetsReport = TEST_LCR_Host_Contract_RunRecords("template", "SHEETS", _
            FIELD_SEPARATOR & "records=" & CStr(RecordCount), True, RunData, True, AssetsData, True, FlowsData)

End Function

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_Host_Contract_FolderRecords( _
    ByVal Folder As String, _
    ByVal CaseName As String, _
    ByVal RecordKey As String, _
    ByVal Timing As String) As String
'
'-------------------------------------------------------------------------------
'                          REPORT ONE VALIDATED FOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads one run folder and returns the records of its validation
'
' WHY THIS EXISTS
'   The contract cases and the large run are reported in the same form, so
'   that one check compares both with the reference validator
'
' INPUTS
'   Folder
'     The run folder
'
'   CaseName
'     The name written in the records instead of the path
'
'   RecordKey
'     The key of the first record: CONTRACT or LARGE
'
'   Timing
'     "timed" to add read_ms and validate_ms to the first record;
'     vbNullString for none
'
' RETURNS
'   The records of TEST_LCR_Host_Contract_RunRecords
'
' BEHAVIOR
'   Times LCR_Excel_Files_ReadRunFiles with Timer, then validates and
'   reports the files
'
' ERROR POLICY
'   Errors propagate
'
' DEPENDENCIES
'   LCR_Excel_Files_ReadRunFiles, TEST_LCR_Host_Contract_RunRecords,
'   TEST_LCR_Host_Contract_Elapsed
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
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_FolderRecords"

    Dim RunPresent              As Boolean      'run.csv is in the folder
    Dim RunData()               As Byte         'Its bytes
    Dim AssetsPresent           As Boolean      'assets.csv is in the folder
    Dim AssetsData()            As Byte         'Its bytes
    Dim FlowsPresent            As Boolean      'flows.csv is in the folder
    Dim FlowsData()             As Byte         'Its bytes
    Dim Started                 As Single       'Timer at the start of the read
    Dim Extra                   As String       'read_ms for a timed report

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Read the files, timed
        Started = Timer
        LCR_Excel_Files_ReadRunFiles Folder, RunPresent, RunData, AssetsPresent, AssetsData, _
            FlowsPresent, FlowsData
        If Timing = "timed" Then
            Extra = FIELD_SEPARATOR & "read_ms=" & CStr(TEST_LCR_Host_Contract_Elapsed(Started))
        End If
    'Validate and report them
        TEST_LCR_Host_Contract_FolderRecords = TEST_LCR_Host_Contract_RunRecords(CaseName, RecordKey, Extra, _
            RunPresent, RunData, AssetsPresent, AssetsData, FlowsPresent, FlowsData)

End Function

Private Function TEST_LCR_Host_Contract_RunRecords( _
    ByVal CaseName As String, _
    ByVal RecordKey As String, _
    ByVal Extra As String, _
    ByVal RunPresent As Boolean, _
    ByRef RunData() As Byte, _
    ByVal AssetsPresent As Boolean, _
    ByRef AssetsData() As Byte, _
    ByVal FlowsPresent As Boolean, _
    ByRef FlowsData() As Byte) As String
'
'-------------------------------------------------------------------------------
'                        VALIDATE ONE RUN AND REPORT IT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the three files of one run and returns their records
'
' WHY THIS EXISTS
'   A run read from a folder and a run written from the sheets are
'   reported in the same form, so that one check compares both with the
'   reference validator
'
' INPUTS
'   CaseName
'     The name written in the records instead of the path
'
'   RecordKey
'     The key of the first record: CONTRACT, LARGE or SHEETS
'
'   Extra
'     Fields added to the first record before validate_ms, such as
'     "; read_ms=<n>"; vbNullString for none. A non-empty Extra adds
'     validate_ms when it holds read_ms
'
'   RunPresent
'     run.csv exists
'
'   RunData
'     Its bytes; erased before the records are built
'
'   AssetsPresent
'     assets.csv exists
'
'   AssetsData
'     Its bytes; erased before the records are built
'
'   FlowsPresent
'     flows.csv exists
'
'   FlowsData
'     Its bytes; erased before the records are built
'
' RETURNS
'   "<RecordKey>=<CaseName>; status=pass|fail; findings=<n>;
'   fingerprint=<hex>; run=<hex>; assets=<hex>; flows=<hex>" and Extra, a
'   missing file's digest written as "missing", then one FINDING record
'   per finding with code, file, record and column, then one TOTAL record
'   per reconciliation row with file, item, group and value
'
' BEHAVIOR
'   Times LCR_API_InputContract_ValidateInput with Timer, releases the
'   bytes, then builds the records
'
' ERROR POLICY
'   Errors propagate
'
' DEPENDENCIES
'   LCR_API_InputContract_ValidateInput, TEST_LCR_Host_Contract_Elapsed,
'   TEST_LCR_Host_Contract_Digest
'
' NOTES
'   The messages are not written: tools/check_excel_run.py compares the
'   finding identity [code, file, record, column] that expected.json
'   fixes, and a message may quote client data
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_RunRecords"

    Dim FileSha256()            As String       'Digest of each file, from index 1
    Dim Fingerprint             As String       'Run fingerprint
    Dim FindingCount            As Long         'Findings of the run
    Dim Codes()                 As String       'Finding codes
    Dim Files()                 As String       'Finding files
    Dim Lines()                 As Long         'Finding lines
    Dim Records()               As Long         'Finding records
    Dim Columns()               As String       'Finding columns
    Dim Messages()              As String       'Finding messages, not reported
    Dim ReconCount              As Long         'Reconciliation rows
    Dim ReconFiles()            As String       'File of each row
    Dim ReconItems()            As String       'Item of each row
    Dim ReconGroups()           As String       'Group of each row
    Dim ReconValues()           As String       'Value of each row
    Dim Passed                  As Boolean      'The run has no finding
    Dim Started                 As Single       'Timer at the start of the validation
    Dim ValidateMs              As Long         'Milliseconds to validate
    Dim Pieces()                As String       'The records
    Dim RowIndex                As Long         'Finding or reconciliation row
    Dim Header                  As String       'The first record

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the files, timed
        Started = Timer
        Passed = LCR_API_InputContract_ValidateInput(RunPresent, RunData, AssetsPresent, AssetsData, _
            FlowsPresent, FlowsData, FileSha256, Fingerprint, FindingCount, Codes, Files, Lines, Records, _
            Columns, Messages, ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues)
        ValidateMs = TEST_LCR_Host_Contract_Elapsed(Started)
    'Release the bytes before the records are built
        Erase RunData
        Erase AssetsData
        Erase FlowsData

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write the first record
        Header = RecordKey & "=" & CaseName & FIELD_SEPARATOR & "status=" & IIf(Passed, "pass", "fail") & _
            FIELD_SEPARATOR & "findings=" & CStr(FindingCount) & FIELD_SEPARATOR & "fingerprint=" & _
            Fingerprint & FIELD_SEPARATOR & "run=" & TEST_LCR_Host_Contract_Digest(FileSha256(1)) & _
            FIELD_SEPARATOR & "assets=" & TEST_LCR_Host_Contract_Digest(FileSha256(2)) & _
            FIELD_SEPARATOR & "flows=" & TEST_LCR_Host_Contract_Digest(FileSha256(3)) & Extra
        If InStr(1, Extra, "read_ms=", vbBinaryCompare) > 0 Then
            Header = Header & FIELD_SEPARATOR & "validate_ms=" & CStr(ValidateMs)
        End If
        ReDim Pieces(0 To FindingCount + ReconCount)
        Pieces(0) = Header & vbLf
    'Write a record per finding
        For RowIndex = 1 To FindingCount
            Pieces(RowIndex) = "FINDING=" & CaseName & FIELD_SEPARATOR & "code=" & Codes(RowIndex) & _
                FIELD_SEPARATOR & "file=" & Files(RowIndex) & FIELD_SEPARATOR & "record=" & _
                CStr(Records(RowIndex)) & FIELD_SEPARATOR & "column=" & Columns(RowIndex) & vbLf
        Next RowIndex
    'Write a record per reconciliation row
        For RowIndex = 1 To ReconCount
            Pieces(FindingCount + RowIndex) = "TOTAL=" & CaseName & FIELD_SEPARATOR & "file=" & _
                ReconFiles(RowIndex) & FIELD_SEPARATOR & "item=" & ReconItems(RowIndex) & FIELD_SEPARATOR & _
                "group=" & ReconGroups(RowIndex) & FIELD_SEPARATOR & "value=" & ReconValues(RowIndex) & vbLf
        Next RowIndex
        TEST_LCR_Host_Contract_RunRecords = Join(Pieces, vbNullString)

End Function

Private Function TEST_LCR_Host_Contract_CaseNames( _
    ByVal Prefix As String, _
    ByRef Names() As String) As Long
'
'-------------------------------------------------------------------------------
'                        LIST THE CASE FOLDERS IN ORDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills Names with the subfolders of Prefix, sorted by code point, and
'   returns their number
'
' WHY THIS EXISTS
'   Dir$ lists entries in the file system's order; the log must list the
'   cases in a fixed one
'
' INPUTS
'   Prefix
'     The folder, ending with a separator
'
'   Names
'     Output: the subfolder names, from index 1; erased when there is none
'
' RETURNS
'   The number of subfolders
'
' BEHAVIOR
'   Lists folders and files with Dir$, keeps the entries that GetAttr marks
'   as folders, apart from "." and "..", then sorts them by insertion with
'   a binary comparison
'
' ERROR POLICY
'   Errors propagate
'
' DEPENDENCIES
'   None
'
' NOTES
'   The case names are ASCII, so a binary comparison is the code-point
'   order; insertion sort suits the few cases of tests/contract/
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_CaseNames"

    Dim Entry                   As String       'Entry listed by Dir$
    Dim Count                   As Long         'Folders kept
    Dim Placed                  As Long         'Name being placed in the sorted part
    Dim Position                As Long         'Slot of the name being placed
    Dim Moving                  As String       'Name being placed

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Keep every subfolder that Dir$ lists
        Erase Names
        Entry = Dir$(Prefix & "*", vbDirectory)
        Do While Len(Entry) > 0
            If Entry <> "." And Entry <> ".." Then
                If (GetAttr(Prefix & Entry) And vbDirectory) = vbDirectory Then
                    Count = Count + 1
                    If Count = 1 Then
                        ReDim Names(1 To 1)
                    Else
                        ReDim Preserve Names(1 To Count)
                    End If
                    Names(Count) = Entry
                End If
            End If
            Entry = Dir$()
        Loop
    'Sort the names by code point
        For Placed = 2 To Count
            Moving = Names(Placed)
            Position = Placed - 1
            Do While Position >= 1
                If StrComp(Names(Position), Moving, vbBinaryCompare) <= 0 Then Exit Do
                Names(Position + 1) = Names(Position)
                Position = Position - 1
            Loop
            Names(Position + 1) = Moving
        Next Placed
        TEST_LCR_Host_Contract_CaseNames = Count

End Function

Private Function TEST_LCR_Host_Contract_Elapsed( _
    ByVal Started As Single) As Long
'
'-------------------------------------------------------------------------------
'                        MEASURE THE TIME SINCE A START
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the whole milliseconds since Started, a value of Timer
'
' NOTES
'   Timer starts again from 0 at midnight; a run that crosses midnight
'   gets a day added
'
' Author: Daniele Penza
' Updated: 2026-12-30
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
        TEST_LCR_Host_Contract_Elapsed = CLng(Seconds * 1000)

End Function

Private Function TEST_LCR_Host_Contract_Digest( _
    ByVal Digest As String) As String
'
'-------------------------------------------------------------------------------
'                              WRITE A FILE DIGEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Digest, or "missing" when it is empty because the file is not
'   in the folder
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Name a missing file
        If Len(Digest) = 0 Then
            TEST_LCR_Host_Contract_Digest = NOT_PRESENT
        Else
            TEST_LCR_Host_Contract_Digest = Digest
        End If

End Function

Private Function TEST_LCR_Host_Contract_WithSeparator( _
    ByVal Folder As String) As String
'
'-------------------------------------------------------------------------------
'                        END A FOLDER WITH ONE SEPARATOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns Folder ending with exactly one path separator
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Add the separator when it is not there
        TEST_LCR_Host_Contract_WithSeparator = Folder
        If Right$(Folder, 1) <> Application.PathSeparator And Right$(Folder, 1) <> "/" Then
            TEST_LCR_Host_Contract_WithSeparator = Folder & Application.PathSeparator
        End If

End Function

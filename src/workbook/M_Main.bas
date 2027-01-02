Attribute VB_Name = "M_Main"

Option Explicit

'
'-------------------------------------------------------------------------------
' MODULE: M_Main
'-------------------------------------------------------------------------------
' PURPOSE
'   The commands of the workbook and their unattended forms: validate the
'   input sheets or a run folder against the input contract, write the
'   findings and the reconciliation on Checks, and stop Run LCR until the
'   calculation is rebuilt
'
' WHY THIS EXISTS
'   The buttons of the sheets call these procedures. The prototype's
'   calculation read sheets that the input contract does not describe; I
'   decided under #259 to restructure the input sheets to the contract now,
'   and its calculation is stopped until #257 rebuilds the core on the
'   validated input
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - RunLCR, ValidateInputs, ValidateFolder, ClearOutputs: the buttons
'     - AutomationRun, AutomationValidate, AutomationValidateFolder: the
'       same without a dialog or a message box, for scripts and tests;
'       each returns its summary
'   A validation takes the three files as bytes, from the sheets through
'   LCR_Excel_Sheets or from a folder through LCR_Excel_Files, validates
'   them with LCR_API_InputContract and writes on Checks the outcome, the
'   file digests, the fingerprint, every finding with the sheet and row
'   it comes from, and the reconciliation totals. Any finding rejects the
'   whole run. Results and LineCalc are emptied by every command, so that
'   no earlier figure looks current
'
' ERROR POLICY
'   A finding is a result, written on Checks. A host failure, such as a
'   missing sheet or an unreadable file, or any unexpected error, is shown
'   in a message box by the buttons and raised again by the unattended
'   forms, after the Excel settings have been restored
'
' DEPENDENCIES
'   LCR_Excel_Layout, LCR_Excel_Sheets, LCR_Excel_Files,
'   LCR_API_InputContract, LCR_API_Contract
'
' NOTES
'   The architecture moves these commands to LCR_Excel_Commands with #257
'   (docs/ARCHITECTURE.md). The Self-test button of Results runs
'   TEST_Engine, the unit test of the prototype's CORE_Engine
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The operations of ExecuteOperation
    Private Const OPERATION_RUN         As Long = 1         'Run LCR: validate the sheets, then stop
    Private Const OPERATION_SHEETS      As Long = 2         'Validate the input sheets
    Private Const OPERATION_FOLDER      As Long = 3         'Validate a run folder

    'Severities and codes of the lines written on Checks
    Private Const SEVERITY_ERROR        As String = "ERROR"             'A finding of the input contract
    Private Const SEVERITY_INFO         As String = "INFO"              'Outcome, digest or total
    Private Const CODE_VALIDATION       As String = "VALIDATION"        'The outcome and the fingerprint
    Private Const CODE_DIGEST           As String = "DIGEST"            'The SHA-256 of one file
    Private Const CODE_TOTAL            As String = "RECONCILIATION"    'One reconciliation total

    'Texts shown to the user
    Private Const MESSAGE_TITLE         As String = "K-LCR"             'Title of every message box
    Private Const RUN_STOPPED           As String = "The calculation on the input contract comes with #257; " & _
                                                    "no figure was written."    'Why Run LCR stops
    Private Const RESULTS_EMPTY         As String = "No results: the calculation on the input contract " & _
                                                    "comes with #257."          'Results status when cleared

    'The folder picker of Application.FileDialog (msoFileDialogFolderPicker)
    Private Const FOLDER_PICKER         As Long = 4         'Office constant, written as its value


'
'-------------------------------------------------------------------------------
'
'                                    BUTTONS
'
'-------------------------------------------------------------------------------
'

Public Sub RunLCR()

'
'-------------------------------------------------------------------------------
'                                  RUN THE LCR
'-------------------------------------------------------------------------------
' PURPOSE
'   Button Run LCR: validates the input sheets, then stops with a message
'   that the calculation comes with #257
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   ExecuteOperation shows any failure in a message box
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN
'-------------------------------------------------------------------------------
    'Validate the sheets and report that the calculation is stopped
        ExecuteOperation OPERATION_RUN, vbNullString, False

End Sub

Public Sub ValidateInputs()

'
'-------------------------------------------------------------------------------
'                           VALIDATE THE INPUT SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Button Validate inputs: validates the Run, HQLA, Outflows and Inflows
'   sheets and writes the outcome on Checks
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   ExecuteOperation shows any failure in a message box
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the sheets
        ExecuteOperation OPERATION_SHEETS, vbNullString, False

End Sub

Public Sub ValidateFolder()

'
'-------------------------------------------------------------------------------
'                             VALIDATE A RUN FOLDER
'-------------------------------------------------------------------------------
' PURPOSE
'   Button Validate folder: asks for a folder and validates its run.csv,
'   assets.csv and flows.csv
'
' WHY THIS EXISTS
'   The input contract describes files: a run prepared outside the
'   workbook is validated as it is, without being copied onto the sheets
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Shows the folder dialog; does nothing when it is cancelled; otherwise
'   validates the folder chosen
'
' ERROR POLICY
'   A failure of the dialog or of the validation is shown in a message box
'
' DEPENDENCIES
'   Application.FileDialog, ExecuteOperation
'
' NOTES
'   The folder's path is neither written on a sheet nor kept
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ValidateFolder"

    Dim Folder                  As String       'The folder chosen; vbNullString when cancelled

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Show a failure of the dialog to the user
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' ASK FOR THE FOLDER
'-------------------------------------------------------------------------------
    'Let the user choose one folder
        With Application.FileDialog(FOLDER_PICKER)
            .Title = "Select the folder with run.csv, assets.csv and flows.csv"
            .AllowMultiSelect = False
            If .Show = -1 Then
                Folder = .SelectedItems(1)
            End If
        End With

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the folder chosen; a cancelled dialog does nothing
        If Len(Folder) > 0 Then
            ExecuteOperation OPERATION_FOLDER, Folder, False
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Leave before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Show the failure
        MsgBox "The folder could not be selected: " & Err.Description, vbExclamation, MESSAGE_TITLE

End Sub

Public Sub ClearOutputs()

'
'-------------------------------------------------------------------------------
'                               CLEAR THE OUTPUTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Button Clear outputs: empties the rows of Results, LineCalc and Checks
'   and resets the status of Results; formats are kept
'
' WHY THIS EXISTS
'   The user can empty the outputs without validating anything
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Freezes the screen, clears every output, then restores the screen
'
' ERROR POLICY
'   A failure is shown in a message box, after ScreenUpdating is restored
'
' DEPENDENCIES
'   ClearOutputArea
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
    Const PROC_NAME             As String = "M_Main.ClearOutputs"

    Dim SavedScreen             As Boolean      'ScreenUpdating before the command
    Dim ErrorDescription        As String       'Description of a failure

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Keep the screen still while clearing
        SavedScreen = Application.ScreenUpdating
        On Error GoTo ErrorHandler
        Application.ScreenUpdating = False

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Empty every output
        ClearOutputArea

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Restore the screen
        Application.ScreenUpdating = SavedScreen
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the failure, restore the screen and show it
        ErrorDescription = Err.Description
        Application.ScreenUpdating = SavedScreen
        MsgBox "Clear outputs failed: " & ErrorDescription, vbExclamation, MESSAGE_TITLE

End Sub

'
'-------------------------------------------------------------------------------
'
'                              UNATTENDED COMMANDS
'
'-------------------------------------------------------------------------------
'

Public Function AutomationRun() As String

'
'-------------------------------------------------------------------------------
'                            RUN THE LCR UNATTENDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Run LCR without a message box, for scripts and tests
'
' INPUTS
'   None
'
' RETURNS
'   The summary, which begins with "Run stopped:"
'
' ERROR POLICY
'   Raises any failure again after the Excel settings are restored
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Run silently
        AutomationRun = ExecuteOperation(OPERATION_RUN, vbNullString, True)

End Function

Public Function AutomationValidate() As String

'
'-------------------------------------------------------------------------------
'                     VALIDATE THE INPUT SHEETS UNATTENDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Validate inputs without a message box, for scripts and tests
'
' INPUTS
'   None
'
' RETURNS
'   The summary of the validation
'
' ERROR POLICY
'   Raises any failure again after the Excel settings are restored
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Validate silently
        AutomationValidate = ExecuteOperation(OPERATION_SHEETS, vbNullString, True)

End Function

Public Function AutomationValidateFolder( _
    ByVal Folder As String) As String
'
'-------------------------------------------------------------------------------
'                       VALIDATE A RUN FOLDER UNATTENDED
'-------------------------------------------------------------------------------
' PURPOSE
'   Validate folder without a dialog or a message box, for scripts and
'   tests
'
' INPUTS
'   Folder
'     The run folder, with or without a final separator
'
' RETURNS
'   The summary of the validation
'
' ERROR POLICY
'   Raises any failure again after the Excel settings are restored
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Validate the folder silently
        AutomationValidateFolder = ExecuteOperation(OPERATION_FOLDER, Folder, True)

End Function

'
'-------------------------------------------------------------------------------
'
'                                   OPERATION
'
'-------------------------------------------------------------------------------
'

Private Function ExecuteOperation( _
    ByVal Operation As Long, _
    ByVal Folder As String, _
    ByVal Silent As Boolean) As String
'
'-------------------------------------------------------------------------------
'                          RUN ONE COMMAND TO ITS END
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one validation, of the sheets or of a folder, with the Excel
'   settings captured and restored, and writes its outcome
'
' WHY THIS EXISTS
'   Every command reads, validates and writes in the same way, and must
'   restore ScreenUpdating, EnableEvents and Calculation on every path
'
' INPUTS
'   Operation
'     OPERATION_RUN, OPERATION_SHEETS or OPERATION_FOLDER
'
'   Folder
'     The run folder for OPERATION_FOLDER; ignored otherwise
'
'   Silent
'     True for no message box, with a failure raised again
'
' RETURNS
'   The summary of the outcome
'
' BEHAVIOR
'   Takes the three files as bytes, validates them, empties the outputs,
'   writes the outcome on Checks and its summary as the status of Results,
'   then tells the user, unless Silent
'
' ERROR POLICY
'   Keeps the first error across the restore of the settings; shows it
'   unless Silent, raises it again when Silent
'
' DEPENDENCIES
'   LCR_Excel_Sheets_SheetsToRunFiles, LCR_Excel_Files_ReadRunFiles,
'   LCR_API_InputContract_ValidateInput, WriteChecks, ClearOutputArea
'
' NOTES
'   Run LCR validates exactly as Validate inputs does; only its summary
'   differs, because no calculation follows
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.ExecuteOperation"

    Dim SavedCalculation        As Long         'Calculation before the command
    Dim SavedScreen             As Boolean      'ScreenUpdating before the command
    Dim SavedEvents             As Boolean      'EnableEvents before the command
    Dim StateCaptured           As Boolean      'True once the three are read
    Dim RunPresent              As Boolean      'run.csv exists
    Dim AssetsPresent           As Boolean      'assets.csv exists
    Dim FlowsPresent            As Boolean      'flows.csv exists
    Dim RunData()               As Byte         'Bytes of run.csv
    Dim AssetsData()            As Byte         'Bytes of assets.csv
    Dim FlowsData()             As Byte         'Bytes of flows.csv
    Dim RunFields()             As String       'Fields of the Run sheet
    Dim RunRows()               As Long         'Their rows
    Dim AssetSheets()           As String       'Sheet of each record of assets.csv
    Dim AssetRows()             As Long         'Its row
    Dim FlowSheets()            As String       'Sheet of each record of flows.csv
    Dim FlowRows()              As Long         'Its row
    Dim FileSha256()            As String       'Digest of each file
    Dim Fingerprint             As String       'Run fingerprint
    Dim FindingCount            As Long         'Findings
    Dim Codes()                 As String       'Code of each finding
    Dim Files()                 As String       'File of each finding
    Dim Lines()                 As Long         'Physical line of each finding
    Dim Records()               As Long         'Record of each finding
    Dim Columns()               As String       'Column of each finding
    Dim Messages()              As String       'Message of each finding
    Dim ReconCount              As Long         'Reconciliation rows
    Dim ReconFiles()            As String       'File of each row
    Dim ReconItems()            As String       'Item of each row
    Dim ReconGroups()           As String       'Group of each row
    Dim ReconValues()           As String       'Value of each row
    Dim Accepted                As Boolean      'True when there is no finding
    Dim Source                  As String       'What was validated, for the summary
    Dim Summary                 As String       'Outcome shown to the user
    Dim ErrorNumber             As Long         'First error; 0 for none
    Dim ErrorSource             As String       'Its source
    Dim ErrorDescription        As String       'Its description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Capture the Excel settings, then quieten Excel for the command
        On Error GoTo ErrorHandler
        SavedCalculation = Application.Calculation
        SavedScreen = Application.ScreenUpdating
        SavedEvents = Application.EnableEvents
        StateCaptured = True
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual

'-------------------------------------------------------------------------------
' TAKE THE FILES
'-------------------------------------------------------------------------------
    'Write the sheets out as the three files, or read them from the folder
        If Operation = OPERATION_FOLDER Then
            LCR_Excel_Files_ReadRunFiles Folder, RunPresent, RunData, AssetsPresent, AssetsData, _
                FlowsPresent, FlowsData
            Source = "the folder"
        Else
            LCR_Excel_Sheets_SheetsToRunFiles RunData, AssetsData, FlowsData, RunFields, RunRows, _
                AssetSheets, AssetRows, FlowSheets, FlowRows
            RunPresent = True
            AssetsPresent = True
            FlowsPresent = True
            Source = "the sheets"
        End If

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Validate the three files as the reference validator does
        Accepted = LCR_API_InputContract_ValidateInput(RunPresent, RunData, AssetsPresent, AssetsData, _
            FlowsPresent, FlowsData, FileSha256, Fingerprint, FindingCount, Codes, Files, Lines, Records, _
            Columns, Messages, ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues)
    'Summarize the outcome
        If Accepted Then
            Summary = "Validation of " & Source & ": PASS, the run is accepted; fingerprint " & Fingerprint & "."
        Else
            Summary = "Validation of " & Source & ": FAIL, " & FindingCount & _
                " finding(s) reject the run; see Checks."
        End If
        If Operation = OPERATION_RUN Then
            Summary = "Run stopped. " & Summary & " " & RUN_STOPPED
        End If

'-------------------------------------------------------------------------------
' WRITE THE OUTCOME
'-------------------------------------------------------------------------------
    'Empty every output, then write the outcome on Checks and the summary
    'as the status of Results
        ClearOutputArea
        WriteChecks Operation = OPERATION_FOLDER, Accepted, Summary, Fingerprint, FileSha256, FindingCount, _
            Codes, Files, Lines, Records, Columns, Messages, ReconCount, ReconFiles, ReconItems, ReconGroups, _
            ReconValues, RunFields, RunRows, AssetSheets, AssetRows, FlowSheets, FlowRows
        LCR_Excel_Sheets_GetSheet(LCR_SHEET_RESULTS).Cells(LCR_RESULTS_STATUS_ROW, LCR_RESULTS_FIRST_COL).Value = _
            "Last command " & TimeStamp() & ": " & Summary

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
FinishOperation:
    'Restore the Excel settings whatever happened
        On Error GoTo 0
        If StateCaptured Then
            On Error Resume Next
            Application.Calculation = SavedCalculation
            Application.EnableEvents = SavedEvents
            Application.ScreenUpdating = SavedScreen
            On Error GoTo 0
        End If
    'Raise or show a failure
        If ErrorNumber <> 0 Then
            If Silent Then
                Err.Raise ErrorNumber, ErrorSource, ErrorDescription  'The first error; style-ignore: RaiseSource
            End If
            MsgBox "K-LCR stopped on an error." & vbCrLf & vbCrLf & ErrorDescription, vbCritical, MESSAGE_TITLE
            ExecuteOperation = "ERROR: " & ErrorDescription
            Exit Function
        End If
    'Tell the user and show Checks
        If Not Silent Then
            LCR_Excel_Sheets_GetSheet(LCR_SHEET_CHECKS).Activate
            If Accepted And Operation <> OPERATION_RUN Then
                MsgBox Summary, vbInformation, MESSAGE_TITLE
            Else
                MsgBox Summary, vbExclamation, MESSAGE_TITLE
            End If
        End If
        ExecuteOperation = Summary
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the first error and finish through the restore
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
        Resume FinishOperation

End Function

'
'-------------------------------------------------------------------------------
'
'                                    OUTPUTS
'
'-------------------------------------------------------------------------------
'

Private Sub WriteChecks( _
    ByVal FromFolder As Boolean, _
    ByVal Accepted As Boolean, _
    ByVal Summary As String, _
    ByVal Fingerprint As String, _
    ByRef FileSha256() As String, _
    ByVal FindingCount As Long, _
    ByRef Codes() As String, _
    ByRef Files() As String, _
    ByRef Lines() As Long, _
    ByRef Records() As Long, _
    ByRef Columns() As String, _
    ByRef Messages() As String, _
    ByVal ReconCount As Long, _
    ByRef ReconFiles() As String, _
    ByRef ReconItems() As String, _
    ByRef ReconGroups() As String, _
    ByRef ReconValues() As String, _
    ByRef RunFields() As String, _
    ByRef RunRows() As Long, _
    ByRef AssetSheets() As String, _
    ByRef AssetRows() As Long, _
    ByRef FlowSheets() As String, _
    ByRef FlowRows() As Long)
'
'-------------------------------------------------------------------------------
'                          WRITE THE OUTCOME ON CHECKS
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes on Checks, in one block: the outcome and the fingerprint, the
'   digest of each file, every finding with where it comes from, and the
'   reconciliation totals
'
' WHY THIS EXISTS
'   A finding names a file, a record and a column; the user needs the
'   sheet and row, or the file and line, to correct it
'
' INPUTS
'   FromFolder
'     True when the files came from a folder: a finding is placed by file
'     and physical line. False for the sheet route: by sheet and row
'
'   Accepted
'     True when the run has no finding
'
'   Summary
'     The summary of the command
'
'   Fingerprint
'     The run fingerprint
'
'   FileSha256
'     The digest of each file, from index 1 in the contract's order
'
'   FindingCount
'     The number of findings
'
'   Codes
'     The code of each finding, from index 1
'
'   Files
'     The file of each finding
'
'   Lines
'     The physical line of each finding
'
'   Records
'     The record of each finding; 0 for the header
'
'   Columns
'     The column of each finding; vbNullString for none
'
'   Messages
'     The message of each finding
'
'   ReconCount
'     The number of reconciliation rows
'
'   ReconFiles
'     The file of each row, from index 1
'
'   ReconItems
'     The item of each row
'
'   ReconGroups
'     The group of each row; vbNullString for an overall total
'
'   ReconValues
'     The value of each row
'
'   RunFields
'     The fields of the Run sheet; read only on the sheet route
'
'   RunRows
'     Their rows
'
'   AssetSheets
'     The sheet of each record of assets.csv, index 0 the header
'
'   AssetRows
'     Its row
'
'   FlowSheets
'     The sheet of each record of flows.csv, index 0 the header
'
'   FlowRows
'     Its row
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Fills one array of the Checks columns, severity, sheet, row,
'   reference, message and code, and writes it at once
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING when Checks is missing
'
' DEPENDENCIES
'   LocateFinding, LCR_Excel_Sheets_GetSheet, LCR_API_Contract_FileName,
'   LCR_API_Contract_FileOnDisk, LCR_Excel_Layout
'
' NOTES
'   The text columns of Checks are formatted as text in the template, so a
'   value quoted in a message is never read as a formula
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.WriteChecks"

    Dim Data()                  As Variant      'The lines to write
    Dim LineCount               As Long         'Lines of Data
    Dim LineIndex               As Long         'Line being filled
    Dim FileIndex               As Long         'File whose digest is written
    Dim ItemIndex               As Long         'Finding or total being written
    Dim SheetText               As String       'Where a finding comes from
    Dim RowNumber               As Long         'Its row or line; 0 for none
    Dim Sheet                   As Worksheet    'Checks

'-------------------------------------------------------------------------------
' WRITE THE OUTCOME AND THE DIGESTS
'-------------------------------------------------------------------------------
    'Size the block: the outcome, three digests, the findings and the totals
        LineCount = 1 + LCR_API_Contract_FileCount() + FindingCount + ReconCount
        ReDim Data(1 To LineCount, 1 To LCR_CHECKS_WIDTH)
        LineIndex = 1
        If Accepted Then
            Data(1, 1) = SEVERITY_INFO
        Else
            Data(1, 1) = SEVERITY_ERROR
        End If
        Data(1, 4) = "fingerprint " & Fingerprint
        Data(1, 5) = Summary
        Data(1, 6) = CODE_VALIDATION
    'One line per file with its digest
        For FileIndex = 1 To LCR_API_Contract_FileCount()
            LineIndex = LineIndex + 1
            Data(LineIndex, 1) = SEVERITY_INFO
            Data(LineIndex, 2) = FileLabel(FromFolder, FileIndex)
            Data(LineIndex, 4) = "SHA-256"
            Data(LineIndex, 5) = FileSha256(FileIndex)
            Data(LineIndex, 6) = CODE_DIGEST
        Next FileIndex

'-------------------------------------------------------------------------------
' WRITE THE FINDINGS
'-------------------------------------------------------------------------------
    'One line per finding, placed on its sheet and row or file and line
        For ItemIndex = 1 To FindingCount
            LineIndex = LineIndex + 1
            If FromFolder Then
                SheetText = LCR_API_Contract_FileOnDisk(FileNumber(Files(ItemIndex)))
                RowNumber = Lines(ItemIndex)
            Else
                LocateFinding Files(ItemIndex), Records(ItemIndex), Columns(ItemIndex), RunFields, RunRows, _
                    AssetSheets, AssetRows, FlowSheets, FlowRows, SheetText, RowNumber
            End If
            Data(LineIndex, 1) = SEVERITY_ERROR
            Data(LineIndex, 2) = SheetText
            If RowNumber > 0 Then
                Data(LineIndex, 3) = RowNumber
            End If
            Data(LineIndex, 4) = Columns(ItemIndex)
            Data(LineIndex, 5) = Messages(ItemIndex)
            Data(LineIndex, 6) = Codes(ItemIndex)
        Next ItemIndex

'-------------------------------------------------------------------------------
' WRITE THE TOTALS
'-------------------------------------------------------------------------------
    'One line per reconciliation total: its item and group, and its value
        For ItemIndex = 1 To ReconCount
            LineIndex = LineIndex + 1
            Data(LineIndex, 1) = SEVERITY_INFO
            Data(LineIndex, 2) = FileLabel(FromFolder, FileNumber(ReconFiles(ItemIndex)))
            If Len(ReconGroups(ItemIndex)) > 0 Then
                Data(LineIndex, 4) = ReconItems(ItemIndex) & " " & ReconGroups(ItemIndex)
            Else
                Data(LineIndex, 4) = ReconItems(ItemIndex)
            End If
            Data(LineIndex, 5) = ReconValues(ItemIndex)
            Data(LineIndex, 6) = CODE_TOTAL
        Next ItemIndex

'-------------------------------------------------------------------------------
' WRITE THE BLOCK
'-------------------------------------------------------------------------------
    'Write every line at once
        Set Sheet = LCR_Excel_Sheets_GetSheet(LCR_SHEET_CHECKS)
        Sheet.Range(Sheet.Cells(LCR_CHECKS_FIRST_ROW, LCR_CHECKS_FIRST_COL), _
            Sheet.Cells(LCR_CHECKS_FIRST_ROW + LineCount - 1, LCR_CHECKS_FIRST_COL + LCR_CHECKS_WIDTH - 1)).Value = Data

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the sheet
        Set Sheet = Nothing

End Sub

Private Sub LocateFinding( _
    ByVal FileText As String, _
    ByVal Record As Long, _
    ByVal ColumnName As String, _
    ByRef RunFields() As String, _
    ByRef RunRows() As Long, _
    ByRef AssetSheets() As String, _
    ByRef AssetRows() As Long, _
    ByRef FlowSheets() As String, _
    ByRef FlowRows() As Long, _
    ByRef SheetText As String, _
    ByRef RowNumber As Long)
'
'-------------------------------------------------------------------------------
'                     PLACE A FINDING ON ITS SHEET AND ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sheet and row a finding of the sheet route comes from
'
' WHY THIS EXISTS
'   The records of the files written from the sheets are numbered from
'   the rows that hold a value; the user corrects a row, not a record
'
' INPUTS
'   FileText
'     The file of the finding: run, assets or flows
'
'   Record
'     Its record; 0 for the header
'
'   ColumnName
'     Its column; vbNullString for none
'
'   RunFields
'     The fields of the Run sheet, from index 1
'
'   RunRows
'     Their rows
'
'   AssetSheets
'     The sheet of each record of assets.csv, index 0 the header
'
'   AssetRows
'     Its row
'
'   FlowSheets
'     The sheet of each record of flows.csv, index 0 the header
'
'   FlowRows
'     Its row
'
'   SheetText
'     Output: the sheet
'
'   RowNumber
'     Output: the row; 0 when no row applies
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   A finding of run.csv is placed on the row of its field, or on no row
'   when it names none. A finding of the header of flows.csv is placed on
'   both flow sheets, whose headers make that header
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   LCR_Excel_Layout
'
' NOTES
'   A record number outside the map, which the sheet route never gives,
'   is placed on its sheet without a row
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_Main.LocateFinding"

    Dim FieldIndex              As Long         'Field of the Run sheet being compared

'-------------------------------------------------------------------------------
' PLACE THE FINDING
'-------------------------------------------------------------------------------
    'Find the sheet and row by the file of the finding
        RowNumber = 0
        Select Case FileText
            Case "run"
                SheetText = LCR_SHEET_RUN
                For FieldIndex = 1 To UBound(RunFields)
                    If RunFields(FieldIndex) = ColumnName Then
                        RowNumber = RunRows(FieldIndex)
                        Exit For
                    End If
                Next FieldIndex
            Case "assets"
                SheetText = LCR_SHEET_ASSETS
                If Record >= 0 And Record <= UBound(AssetRows) Then
                    RowNumber = AssetRows(Record)
                End If
            Case "flows"
                If Record = 0 Then
                    SheetText = LCR_SHEET_OUTFLOWS & ", " & LCR_SHEET_INFLOWS
                    RowNumber = FlowRows(0)
                ElseIf Record <= UBound(FlowRows) Then
                    SheetText = FlowSheets(Record)
                    RowNumber = FlowRows(Record)
                Else
                    SheetText = LCR_SHEET_OUTFLOWS & ", " & LCR_SHEET_INFLOWS
                End If
            Case Else
                SheetText = FileText
        End Select

End Sub

Private Function FileLabel( _
    ByVal FromFolder As Boolean, _
    ByVal FileIndex As Long) As String
'
'-------------------------------------------------------------------------------
'                          NAME WHERE A FILE CAME FROM
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the file name on disk for the folder route, or the sheets the
'   file was written from for the sheet route
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Name the file or its sheets
        If FromFolder Then
            FileLabel = LCR_API_Contract_FileOnDisk(FileIndex)
        Else
            Select Case FileIndex
                Case 1
                    FileLabel = LCR_SHEET_RUN
                Case 2
                    FileLabel = LCR_SHEET_ASSETS
                Case 3
                    FileLabel = LCR_SHEET_OUTFLOWS & ", " & LCR_SHEET_INFLOWS
                Case Else
                    FileLabel = vbNullString
            End Select
        End If

End Function

Private Function FileNumber( _
    ByVal FileText As String) As Long
'
'-------------------------------------------------------------------------------
'                         NUMBER A FILE OF THE CONTRACT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the index of a file named as findings name it: 1 for run, 2
'   for assets, 3 for flows, 0 for another name
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim FileIndex   As Long     'File being compared

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Compare the name with each file of the contract
        FileNumber = 0
        For FileIndex = 1 To LCR_API_Contract_FileCount()
            If LCR_API_Contract_FileName(FileIndex) = FileText Then
                FileNumber = FileIndex
                Exit For
            End If
        Next FileIndex

End Function

Private Sub ClearOutputArea()

'
'-------------------------------------------------------------------------------
'                              EMPTY EVERY OUTPUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Empties the rows of Results, LineCalc and Checks and resets the status
'   of Results; formats and formulas outside those rows are kept
'
' WHY THIS EXISTS
'   Every command starts from empty outputs, so that no earlier figure or
'   finding looks current (#263)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Clears each output from its first row down to its last used row
'
' ERROR POLICY
'   Raises LCR_EXCEL_ERR_SHEET_MISSING when an output sheet is missing
'
' DEPENDENCIES
'   ClearRows, LCR_Excel_Sheets_GetSheet, LCR_Excel_Layout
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
    Const PROC_NAME             As String = "M_Main.ClearOutputArea"

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Empty the rows of each output
        ClearRows LCR_SHEET_RESULTS, LCR_RESULTS_FIRST_ROW, LCR_RESULTS_FIRST_COL, LCR_RESULTS_WIDTH
        ClearRows LCR_SHEET_LINECALC, LCR_LINECALC_FIRST_ROW, LCR_LINECALC_FIRST_COL, LCR_LINECALC_WIDTH
        ClearRows LCR_SHEET_CHECKS, LCR_CHECKS_FIRST_ROW, LCR_CHECKS_FIRST_COL, LCR_CHECKS_WIDTH
    'Reset the status of Results
        LCR_Excel_Sheets_GetSheet(LCR_SHEET_RESULTS).Cells(LCR_RESULTS_STATUS_ROW, LCR_RESULTS_FIRST_COL).Value = _
            RESULTS_EMPTY

End Sub

Private Sub ClearRows( _
    ByVal SheetName As String, _
    ByVal FirstRow As Long, _
    ByVal FirstCol As Long, _
    ByVal ColumnCount As Long)
'
'-------------------------------------------------------------------------------
'                         EMPTY THE ROWS OF ONE OUTPUT
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears the contents of ColumnCount columns from FirstCol, from
'   FirstRow down to the last row of the used range
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Sheet       As Worksheet    'The output sheet
    Dim Used        As Range        'Its used range
    Dim LastRow     As Long         'Last row of the used range

'-------------------------------------------------------------------------------
' CLEAR
'-------------------------------------------------------------------------------
    'Clear down to the last used row, keeping the formats; Range.End is
    'not used, because LibreOffice cannot run it on a hidden document
        Set Sheet = LCR_Excel_Sheets_GetSheet(SheetName)
        Set Used = Sheet.UsedRange
        LastRow = Used.Row + Used.Rows.Count - 1
        If LastRow >= FirstRow Then
            Sheet.Range(Sheet.Cells(FirstRow, FirstCol), Sheet.Cells(LastRow, FirstCol + ColumnCount - 1)) _
                .ClearContents
        End If
        Set Used = Nothing
        Set Sheet = Nothing

End Sub

Private Function TimeStamp() As String

'
'-------------------------------------------------------------------------------
'                       WRITE THE TIME WITHOUT THE LOCALE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the current date and time as YYYY-MM-DD HH:MM:SS
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Moment      As Date     'The time written

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Write each part with a fixed width
        Moment = Now
        TimeStamp = CStr(Year(Moment)) & "-" & Right$("0" & CStr(Month(Moment)), 2) & "-" & _
            Right$("0" & CStr(Day(Moment)), 2) & " " & Right$("0" & CStr(Hour(Moment)), 2) & ":" & _
            Right$("0" & CStr(Minute(Moment)), 2) & ":" & Right$("0" & CStr(Second(Moment)), 2)

End Function

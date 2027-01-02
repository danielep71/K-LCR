Attribute VB_Name = "TEST_LCR_Excel_Evidence"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_Excel_Evidence
'-------------------------------------------------------------------------------
' PURPOSE
'   Records the test runs of a development workbook in Excel as evidence
'   files that tools/check_excel_run.py checks against the candidate
'   commit, without Excel
'
' WHY THIS EXISTS
'   The harness and the suites run only inside the workbook. The evidence
'   must tie what ran to one commit and hold every log whole, so that a
'   reviewer can check it record for record
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Provides:
'     - SaveHarnessEvidence: the example suite in its four modes, the
'       verification of the modes, the host and the host state before and
'       after the runs
'     - SaveInputEvidence: the unit suites of the API, the validation of
'       every folder of tests/contract/ read from disk, and the timed
'       validation of a large run folder
'
' ERROR POLICY
'   The error that ends a suite run is its reported outcome: it is printed
'   after the log is saved, not raised, so that every file is written. An
'   error while a folder is validated is written in the log in place of
'   its records. Whether the runs ended as documented is judged by
'   tools/check_excel_run.py, never here. A folder that was not prepared
'   by a workbook build raises ERR_EVIDENCE_FOLDER; a file error
'   propagates after its file is closed
'
' DEPENDENCIES
'   TEST_LCR_Harness, TEST_LCR_Examples, the TEST_LCR_API_* suites and
'   TEST_LCR_Host_Contract; the VBA file statements and the Excel
'   Application object, which the harness itself never touches
'
' NOTES
'   Owns nothing between calls. It reads the host state and changes none;
'   it writes only the files named in OUTPUT_FILES and INPUT_FILES, in the
'   folder it is given. tools/Run-KLCR-ExcelEvidence.ps1 calls both entry
'   points; by hand, type in the Immediate window
'       TEST_LCR_Excel_Evidence.SaveHarnessEvidence "<folder>"
'       TEST_LCR_Excel_Evidence.SaveInputEvidence "<folder>", _
'           "<checkout>\tests\contract", "<large folder>"
'   (INSTALLATION.md, Recording host evidence). SaveHarnessEvidence was
'   compiled and run in Excel (Microsoft 365, 64-bit) on 2026-12-11 at
'   315c898 (#15)
'
' UPDATED
'   2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Raised when the folder holds no record of the workbook build. Kept apart
    'from the harness range (&H80040FE0 to &H80040FE2) and from the example
    'suite (&H80040FE8). Written as a literal equal to vbObjectError + 4080
    Public Const ERR_EVIDENCE_FOLDER    As Long = &H80040FF0   'vbObjectError + 4080: Folder not prepared

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The record of the workbook build, written by tools/Sync-KLCR-VBA.ps1 or by hand before the run
    Private Const CANDIDATE_FILE        As String = "candidate.txt"     'Build record

    'The files of SaveHarnessEvidence; host.txt is written after the run, by
    'hand or by tools/Run-KLCR-ExcelEvidence.ps1. An earlier run's files are
    'removed first
    Private Const OUTPUT_FILES          As String = _
        "normal.log|injected.log|skipped.log|cleanup.log|verification.txt|environment.txt|host-state.txt|host.txt"

    'The files of SaveInputEvidence, removed first in the same way
    Private Const INPUT_FILES           As String = _
        "unit-api-utf8.log|unit-api-sha256.log|unit-api-contract.log|unit-api-csv.log|" & _
        "unit-api-reconcile.log|unit-api-input-contract.log|contract.log|large.log|sheets.log"

    'The unit suites of the API, in the order they run
    Private Const UNIT_SUITES           As String = _
        "api-utf8|api-sha256|api-contract|api-csv|api-reconcile|api-input-contract"


'
'-------------------------------------------------------------------------------
'
'                                 ENTRY POINTS
'
'-------------------------------------------------------------------------------
'

Public Sub SaveHarnessEvidence( _
    ByVal Folder As String)
'
'-------------------------------------------------------------------------------
'                       SAVE THE EVIDENCE OF THE HARNESS
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the example suite in each of its four modes and saves each
'   complete log in Folder, then the verification of the modes, the host
'   and the host state before and after the runs
'
' WHY THIS EXISTS
'   The four modes prove that the harness reports a pass, a failure, an
'   incomplete run and a failed cleanup as documented
'
' INPUTS
'   Folder
'     The evidence folder of the workbook build, holding candidate.txt; in
'     the ignored test-results/ directory or outside the checkout; without
'     a trailing separator
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes the files an earlier run left, then writes normal.log,
'   injected.log, skipped.log and cleanup.log, verification.txt from
'   TEST_LCR_Examples.VerifyExampleModes, environment.txt and
'   host-state.txt
'
' ERROR POLICY
'   Raises ERR_EVIDENCE_FOLDER when Folder holds no candidate.txt. The
'   cleanup problem of CLEANUP_PROBLEM is simulated: it is acknowledged
'   with ResetTests after its log is saved, but only when that run
'   completed and only its cleanup failed. A refused start is left as it
'   was found, for the manual check that ResetTests stands for
'
' DEPENDENCIES
'   SaveRun, PrepareFolder, HostState, EnvironmentRecord, WriteText, Report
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
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.SaveHarnessEvidence"

    Dim Separator               As String       'Path separator of the host
    Dim Before                  As String       'Host state before the runs
    Dim After                   As String       'Host state after the runs

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Require a folder prepared by a build and remove an earlier run's files
        Separator = Application.PathSeparator
        PrepareFolder Folder, OUTPUT_FILES, PROC_NAME

'-------------------------------------------------------------------------------
' RUN, SAVE AND VERIFY
'-------------------------------------------------------------------------------
    'Run each mode, saving its log, then verify the modes
        Before = HostState()
        SaveRun "NORMAL", Folder & Separator & "normal.log"
        SaveRun "INJECTED_FAILURE", Folder & Separator & "injected.log"
        SaveRun "SKIPPED_CASE", Folder & Separator & "skipped.log"
        SaveRun "CLEANUP_PROBLEM", Folder & Separator & "cleanup.log"
        WriteText Folder & Separator & "verification.txt", TEST_LCR_Examples.VerifyExampleModes()
        After = HostState()

'-------------------------------------------------------------------------------
' RECORD THE HOST
'-------------------------------------------------------------------------------
    'Write the host and whether its state was kept
        WriteText Folder & Separator & "environment.txt", EnvironmentRecord()
        WriteText Folder & Separator & "host-state.txt", _
            "before=" & Before & vbLf & "after=" & After & vbLf & _
            "cleanup=" & IIf(Before = After, "PASS", "FAIL")
        Report "EVIDENCE=saved; files=7; cleanup=" & IIf(Before = After, "PASS", "FAIL")

End Sub

Public Sub SaveInputEvidence( _
    ByVal Folder As String, _
    ByVal ContractFolder As String, _
    ByVal LargeFolder As String)
'
'-------------------------------------------------------------------------------
'                    SAVE THE EVIDENCE OF THE INPUT CONTRACT
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the unit suites of the API and saves each log, then validates
'   every folder of the contract tests and a large run folder from disk,
'   and the run on the workbook's input sheets, and saves their records
'
' WHY THIS EXISTS
'   The input contract requires the workbook to give the reference
'   validator's findings, totals and fingerprint for every folder of
'   tests/contract/, and to validate a flows.csv of 1,000,000 records with
'   the time recorded; the sheets must become the same files under the
'   user's locale. Only a run in Excel shows all three
'
' INPUTS
'   Folder
'     The evidence folder of the workbook build, holding candidate.txt;
'     without a trailing separator
'
'   ContractFolder
'     The tests/contract/ folder of the candidate's checkout
'
'   LargeFolder
'     A run folder written by tools/check_excel_run.py --write-large
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Removes the files an earlier run left, then writes one
'   unit-<suite>.log per suite of UNIT_SUITES, contract.log from
'   TEST_LCR_Host_Contract_Report, large.log from
'   TEST_LCR_Host_Contract_LargeReport and sheets.log from
'   TEST_LCR_Host_Contract_SheetsReport
'
' ERROR POLICY
'   Raises ERR_EVIDENCE_FOLDER when Folder holds no candidate.txt. An
'   error that ends a suite is printed after its log is saved; an error
'   while the folders are validated, running out of memory included, is
'   written as an ERROR record in place of the records
'
' DEPENDENCIES
'   SaveUnitRun, SaveReport, PrepareFolder, Report
'
' NOTES
'   No record holds a path: the folders are named by their last part
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.SaveInputEvidence"

    Dim Separator               As String       'Path separator of the host
    Dim SuiteName               As Variant      'Suite being run

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Require a folder prepared by a build and remove an earlier run's files
        Separator = Application.PathSeparator
        PrepareFolder Folder, INPUT_FILES, PROC_NAME

'-------------------------------------------------------------------------------
' RUN THE UNIT SUITES
'-------------------------------------------------------------------------------
    'Run each suite of the API, saving its log
        For Each SuiteName In Split(UNIT_SUITES, "|")
            SaveUnitRun CStr(SuiteName), Folder & Separator & "unit-" & CStr(SuiteName) & ".log"
        Next SuiteName

'-------------------------------------------------------------------------------
' VALIDATE THE FOLDERS
'-------------------------------------------------------------------------------
    'Validate every contract folder, the large folder, then the sheets
        SaveReport "contract", ContractFolder, Folder & Separator & "contract.log"
        SaveReport "large", LargeFolder, Folder & Separator & "large.log"
        SaveReport "sheets", vbNullString, Folder & Separator & "sheets.log"
        Report "EVIDENCE=saved; files=9"

End Sub

'
'-------------------------------------------------------------------------------
'
'                              INTERNAL PROCEDURES
'
'-------------------------------------------------------------------------------
'

Private Sub PrepareFolder( _
    ByVal Folder As String, _
    ByVal FileNames As String, _
    ByVal Caller As String)
'
'-------------------------------------------------------------------------------
'                       PREPARE THE FOLDER FOR A NEW RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   Requires candidate.txt in Folder and removes the files of FileNames
'   that an earlier run left there
'
' WHY THIS EXISTS
'   candidate.txt binds the folder to the build of one commit; without it
'   the logs could not be tied to the source they ran. A file left by an
'   earlier run would pass for this run's
'
' INPUTS
'   Folder
'     The evidence folder, without a trailing separator
'
'   FileNames
'     The files to remove, separated by "|"
'
'   Caller
'     The entry point, named as the source of the error
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Raises when candidate.txt is missing; otherwise deletes each listed
'   file that exists
'
' ERROR POLICY
'   Raises ERR_EVIDENCE_FOLDER with Caller as the source when Folder holds
'   no candidate.txt; a file error of Kill propagates
'
' DEPENDENCIES
'   None
'
' NOTES
'   The error names the entry point as its source, not PROC_NAME, as it
'   did before this procedure existed; the Err.Raise line says so to the
'   style checker
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.PrepareFolder"

    Dim Separator               As String       'Path separator of the host
    Dim Leftover                As Variant      'File name an earlier run left in Folder

'-------------------------------------------------------------------------------
' VALIDATE INPUTS
'-------------------------------------------------------------------------------
    'Require the record of the build
        Separator = Application.PathSeparator
        If Len(Dir$(Folder & Separator & CANDIDATE_FILE)) = 0 Then
            Err.Raise ERR_EVIDENCE_FOLDER, Caller, _
                "No " & CANDIDATE_FILE & " in the folder: build the workbook into it first." ' style-ignore: RaiseSource
        End If

'-------------------------------------------------------------------------------
' REMOVE AN EARLIER RUN
'-------------------------------------------------------------------------------
    'Delete each listed file that exists
        For Each Leftover In Split(FileNames, "|")
            If Len(Dir$(Folder & Separator & CStr(Leftover))) > 0 Then
                Kill Folder & Separator & CStr(Leftover)
            End If
        Next Leftover

End Sub

Private Sub SaveRun( _
    ByVal Mode As String, _
    ByVal Path As String)
'
'-------------------------------------------------------------------------------
'                    RUN THE EXAMPLE SUITE AND SAVE ITS LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the example suite in Mode, saves its log to Path and prints how
'   the run ended
'
' WHY THIS EXISTS
'   Each mode must leave its whole log, whatever error ends it
'
' INPUTS
'   Mode
'     NORMAL, INJECTED_FAILURE, SKIPPED_CASE or CLEANUP_PROBLEM
'
'   Path
'     The log file to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the entry point of the mode, writes TEST_LCR_Harness.LogText to
'   Path, prints the error number and acknowledges a simulated cleanup
'   problem
'
' ERROR POLICY
'   The run's own error is captured and printed after the log is saved; an
'   error of WriteText propagates
'
' DEPENDENCIES
'   TEST_LCR_Examples, TEST_LCR_Harness, WriteText, Report
'
' NOTES
'   The simulated cleanup problem changed no host state: it is
'   acknowledged, but only when the run itself completed and its cleanup
'   alone failed
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.SaveRun"

    Dim RunError                As Long         'Error that ended the run; 0 for none
    Dim Outcome                 As String       'RESULT record of the run

'-------------------------------------------------------------------------------
' RUN AND SAVE
'-------------------------------------------------------------------------------
    'Run the mode, keeping the error that ends it
        On Error Resume Next
        Select Case Mode
            Case "NORMAL"
                TEST_LCR_Examples.RunExampleTests
            Case "INJECTED_FAILURE"
                TEST_LCR_Examples.RunExampleTestsWithInjectedFailure
            Case "SKIPPED_CASE"
                TEST_LCR_Examples.RunExampleTestsWithSkippedCase
            Case "CLEANUP_PROBLEM"
                TEST_LCR_Examples.RunExampleTestsWithCleanupProblem
            Case Else
                Err.Raise ERR_EVIDENCE_FOLDER, PROC_NAME, "Unknown mode " & Mode
        End Select
        RunError = Err.Number
        On Error GoTo 0
    'Save the log and print the outcome
        WriteText Path, TEST_LCR_Harness.LogText()
        Outcome = TEST_LCR_Harness.LastResult()
        Report "SAVED=" & Mode & "; error=" & CStr(RunError)
    'Acknowledge the simulated cleanup problem of a completed run
        If Mode = "CLEANUP_PROBLEM" And InStr(1, Outcome, "; operation=PASS;", vbBinaryCompare) > 0 _
            And InStr(1, Outcome, "; cleanup=FAIL;", vbBinaryCompare) > 0 Then
            TEST_LCR_Harness.ResetTests
        End If

End Sub

Private Sub SaveUnitRun( _
    ByVal SuiteName As String, _
    ByVal Path As String)
'
'-------------------------------------------------------------------------------
'                       RUN A UNIT SUITE AND SAVE ITS LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the unit suite named SuiteName, saves its log to Path and prints
'   how the run ended
'
' WHY THIS EXISTS
'   Each suite must leave its whole log, whatever error ends it
'
' INPUTS
'   SuiteName
'     The suite identifier of its log: api-utf8, api-sha256, api-contract,
'     api-csv, api-reconcile or api-input-contract
'
'   Path
'     The log file to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Runs the suite's RunSuite, writes TEST_LCR_Harness.LogText to Path
'   and prints the error number
'
' ERROR POLICY
'   The run's own error is captured and printed after the log is saved; an
'   error of WriteText propagates
'
' DEPENDENCIES
'   The TEST_LCR_API_* suites, TEST_LCR_Harness, WriteText, Report
'
' NOTES
'   An unknown name ends as an error with no log record of its own, which
'   the evidence check reports as an incomplete log
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.SaveUnitRun"

    Dim RunError                As Long         'Error that ended the run; 0 for none

'-------------------------------------------------------------------------------
' RUN AND SAVE
'-------------------------------------------------------------------------------
    'Run the suite, keeping the error that ends it
        On Error Resume Next
        Select Case SuiteName
            Case "api-utf8"
                TEST_LCR_API_Utf8.TEST_LCR_API_Utf8_RunSuite
            Case "api-sha256"
                TEST_LCR_API_Sha256.TEST_LCR_API_Sha256_RunSuite
            Case "api-contract"
                TEST_LCR_API_Contract.TEST_LCR_API_Contract_RunSuite
            Case "api-csv"
                TEST_LCR_API_Csv.TEST_LCR_API_Csv_RunSuite
            Case "api-reconcile"
                TEST_LCR_API_Reconcile.TEST_LCR_API_Reconcile_RunSuite
            Case "api-input-contract"
                TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_RunSuite
            Case Else
                Err.Raise ERR_EVIDENCE_FOLDER, PROC_NAME, "Unknown suite " & SuiteName
        End Select
        RunError = Err.Number
        On Error GoTo 0
    'Save the log and print the outcome
        WriteText Path, TEST_LCR_Harness.LogText()
        Report "SAVED=" & SuiteName & "; error=" & CStr(RunError)

End Sub

Private Sub SaveReport( _
    ByVal Kind As String, _
    ByVal Source As String, _
    ByVal Path As String)
'
'-------------------------------------------------------------------------------
'                    VALIDATE FOLDERS AND SAVE THEIR RECORDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Saves to Path the records of the contract folders, of the large
'   folder or of the input sheets, or an ERROR record when their
'   validation fails
'
' WHY THIS EXISTS
'   The three reports are saved in the same way, and a failure of one must
'   not stop the others
'
' INPUTS
'   Kind
'     "contract" for every folder under Source, "large" for Source itself,
'     "sheets" for the workbook's input sheets
'
'   Source
'     The folder to validate; ignored for "sheets"
'
'   Path
'     The log file to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Calls the report of TEST_LCR_Host_Contract that Kind names, keeping
'   the error that ends it, then writes the records and prints the outcome
'
' ERROR POLICY
'   An error of the validation is written as "ERROR=<Kind>; number=<n>;
'   description=<text>" and printed; an error of WriteText propagates
'
' DEPENDENCIES
'   TEST_LCR_Host_Contract, WriteText, Report
'
' NOTES
'   The description of a file error may hold a path, which the evidence
'   check then reports
'
' Author: Daniele Penza
' Updated: 2027-01-02
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.SaveReport"

    Dim Records                 As String       'The records, or the ERROR record
    Dim RunError                As Long         'Error of the validation; 0 for none

'-------------------------------------------------------------------------------
' VALIDATE AND SAVE
'-------------------------------------------------------------------------------
    'Validate, keeping the error that ends it
        On Error Resume Next
        Select Case Kind
            Case "contract"
                Records = TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_Report(Source)
            Case "sheets"
                Records = TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_SheetsReport()
            Case Else
                Records = TEST_LCR_Host_Contract.TEST_LCR_Host_Contract_LargeReport(Source)
        End Select
        RunError = Err.Number
        If RunError <> 0 Then
            Records = "ERROR=" & Kind & "; number=" & CStr(RunError) & "; description=" & Err.Description
        End If
        On Error GoTo 0
    'Save the records and print the outcome
        WriteText Path, Records
        Report "SAVED=" & Kind & "; error=" & CStr(RunError)

End Sub

Private Function HostState() As String

'
'-------------------------------------------------------------------------------
'                            DESCRIBE THE HOST STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the Excel settings a suite could leave changed, and the number
'   of open workbooks, as one line; two equal lines mean the state was kept
'
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'List the settings in a fixed order
        HostState = "calculation=" & CStr(Application.Calculation) & _
            "; alerts=" & CStr(Application.DisplayAlerts) & _
            "; events=" & CStr(Application.EnableEvents) & _
            "; screen=" & CStr(Application.ScreenUpdating) & _
            "; workbooks=" & CStr(Application.Workbooks.Count)

End Function

Private Function EnvironmentRecord() As String

'
'-------------------------------------------------------------------------------
'                            DESCRIBE THE EXCEL HOST
'-------------------------------------------------------------------------------
' PURPOSE
'   Describes the Excel host and the compiled VBA environment, one field
'   per line: host, version, build, os, office (bitness), runtime (VBA
'   generation) and the decimal separator and country of the locale
'
' WHY THIS EXISTS
'   The evidence must name the host it ran on, which the check compares
'   with the supported target
'
' INPUTS
'   None
'
' RETURNS
'   The fields, separated by vbLf
'
' BEHAVIOR
'   Reads the bitness and the VBA generation from conditional compilation
'   and the rest from the Application object
'
' ERROR POLICY
'   None of its own
'
' DEPENDENCIES
'   The Excel Application object
'
' NOTES
'   It holds no machine name, user or path
'
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.EnvironmentRecord"

    Dim Bitness                 As String       'Office bitness, from conditional compilation
    Dim Runtime                 As String       'VBA generation, from conditional compilation

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Read the bitness and the VBA generation from the compiler
#If Win64 Then
        Bitness = "64-bit"
#Else
        Bitness = "32-bit"
#End If
#If VBA7 Then
        Runtime = "VBA7"
#Else
        Runtime = "VBA6"
#End If
    'List the fields
        EnvironmentRecord = "host=" & Application.Name & vbLf & _
            "version=" & Application.Version & vbLf & _
            "build=" & CStr(Application.Build) & vbLf & _
            "os=" & Application.OperatingSystem & vbLf & _
            "office=" & Bitness & vbLf & _
            "runtime=" & Runtime & vbLf & _
            "decimal=" & CStr(Application.International(xlDecimalSeparator)) & vbLf & _
            "country=" & CStr(Application.International(xlCountrySetting))

End Function

Private Sub Report( _
    ByVal Text As String)
'
'-------------------------------------------------------------------------------
'                             PRINT A PROGRESS LINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints one progress line to the Immediate window
'
' ERROR POLICY
'   A host without an Immediate window raises on Debug.Print; that failure
'   is ignored, because the files, not the window, are the evidence
'
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Print, ignoring a host without an Immediate window
        On Error Resume Next
        Debug.Print Text
        On Error GoTo 0

End Sub

Private Sub WriteText( _
    ByVal Path As String, _
    ByVal Text As String)
'
'-------------------------------------------------------------------------------
'                               WRITE A TEXT FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes Text to a file, created or overwritten, ending with one line end
'
' WHY THIS EXISTS
'   Every evidence file is written in the same way, and a failed write
'   must not leave the file open
'
' INPUTS
'   Path
'     The file to write
'
'   Text
'     The text to write
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the file for output, prints the text and closes it
'
' ERROR POLICY
'   A file error is re-raised after the file is closed
'
' DEPENDENCIES
'   None
'
' NOTES
'   Print adds the line end. The error is raised again with its own
'   source, so that the caller sees the file error, not this procedure
'
' Author: Daniele Penza
' Updated: 2026-11-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "TEST_LCR_Excel_Evidence.WriteText"

    Dim FileNumber              As Integer      'Handle of the open file
    Dim ErrorNumber             As Long         'File error number
    Dim ErrorSource             As String       'File error source
    Dim ErrorDescription        As String       'File error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Open the file, then trap a write error
        FileNumber = FreeFile
        Open Path For Output As #FileNumber
        On Error GoTo ErrorHandler

'-------------------------------------------------------------------------------
' WRITE
'-------------------------------------------------------------------------------
    'Write the text with one line end
        Print #FileNumber, Text

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Close the file
        Close #FileNumber
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
ErrorHandler:
    'Capture the error
        ErrorNumber = Err.Number
        ErrorSource = Err.Source
        ErrorDescription = Err.Description
    'Close the file and raise the error again
        On Error GoTo 0
        Close #FileNumber
        Err.Raise ErrorNumber, ErrorSource, ErrorDescription ' style-ignore: RaiseSource

End Sub

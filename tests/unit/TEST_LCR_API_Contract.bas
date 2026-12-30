Attribute VB_Name = "TEST_LCR_API_Contract"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_Contract
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of the generated module LCR_API_Contract: its files and
'   columns, profiles, categories, limits, versions and digests
'
' WHY THIS EXISTS
'   The gate vba-contract-module proves that the module's text equals what
'   the contract generates; this suite proves that the generated code
'   compiles and answers as the validator will ask it, and that its
'   collateral rules name only liquid-asset categories of their profile
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_Contract_RunSuite runs four cases between BeginRun and
'   EndRun of TEST_LCR_Harness:
'     - files-and-columns: the three files, their names, keys and columns
'     - profiles: the parameter set of each profile, compared exactly
'     - categories: the category counts and the consistency of groups,
'       levels, collateral rules and derivative flags
'     - limits-and-digests: the format limits, the type rules, the
'       versions and the form of both digests
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_Contract, TEST_LCR_Harness
'
' NOTES
'   The expected counts, limits and versions are those of
'   docs/methodology/DATA_CONTRACT.md, data-contract.json and
'   categories.json: a change to either file that changes them changes this
'   suite in the same commit. Run from the Immediate window:
'
'       TEST_LCR_API_Contract.TEST_LCR_API_Contract_RunSuite
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-contract"     'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 4                    'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 19                   'Assertions of a complete run


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_Contract_RunSuite()

'
'-------------------------------------------------------------------------------
'                            RUN THE CONTRACT SUITE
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
    Const PROC_NAME             As String = "TEST_LCR_API_Contract.TEST_LCR_API_Contract_RunSuite"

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
        TEST_LCR_API_Contract_CaseFilesAndColumns
        TEST_LCR_API_Contract_CaseProfiles
        TEST_LCR_API_Contract_CaseCategories
        TEST_LCR_API_Contract_CaseLimitsAndDigests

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

Private Sub TEST_LCR_API_Contract_CaseFilesAndColumns()

'
'-------------------------------------------------------------------------------
'                          READ THE FILES AND COLUMNS
'-------------------------------------------------------------------------------
' PURPOSE
'   The three files with their names, keys and column counts, a column with
'   its allowed values, and an unknown file index. 6 assertions
'
' WHY THIS EXISTS
'   The header check and the findings name files and columns as the module
'   gives them
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Joins the answers for each file into one text per question and compares
'   it with the contract
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Contract_FileCount, LCR_API_Contract_FileName,
'   LCR_API_Contract_FileOnDisk, LCR_API_Contract_FileKey,
'   LCR_API_Contract_LoadColumns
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
    Const PROC_NAME     As String = "TEST_LCR_API_Contract.TEST_LCR_API_Contract_CaseFilesAndColumns"

    Dim Names()         As String       'Column names of a file
    Dim Types()         As String       'Column types of a file
    Dim Required()      As Boolean      'Whether each column is required
    Dim Allowed()       As String       'Allowed values of each column
    Dim FileIndex       As Long         'File being read
    Dim FileNames       As String       'Names of the files, joined
    Dim DiskNames       As String       'File names on disk, joined
    Dim Keys            As String       'Key columns, joined
    Dim Counts          As String       'Column counts, joined

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "files-and-columns"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Read every file
        For FileIndex = 1 To LCR_API_Contract_FileCount()
            FileNames = FileNames & "|" & LCR_API_Contract_FileName(FileIndex)
            DiskNames = DiskNames & "|" & LCR_API_Contract_FileOnDisk(FileIndex)
            Keys = Keys & "|" & LCR_API_Contract_FileKey(FileIndex)
            Counts = Counts & "|" & CStr(LCR_API_Contract_LoadColumns(FileIndex, Names, Types, _
                Required, Allowed))
        Next FileIndex
    'Compare the files with the contract
        TEST_LCR_Harness.AssertEqualText "file-names", "|run|assets|flows", FileNames
        TEST_LCR_Harness.AssertEqualText "files-on-disk", "|run.csv|assets.csv|flows.csv", DiskNames
        TEST_LCR_Harness.AssertEqualText "keys", "||asset_id|flow_id", Keys
        TEST_LCR_Harness.AssertEqualText "column-counts", "|9|5|8", Counts
    'The second column of run.csv lists its profiles
        LCR_API_Contract_LoadColumns 1, Names, Types, Required, Allowed
        TEST_LCR_Harness.AssertEqualText "profile-column", "profile code True |EU|BASEL|", _
            Names(2) & " " & Types(2) & " " & CStr(Required(2)) & " " & Allowed(2)
    'An unknown index has no column
        TEST_LCR_Harness.AssertTrue "unknown-file", _
            LCR_API_Contract_LoadColumns(4, Names, Types, Required, Allowed) = 0, _
            "file index 4 has no columns"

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

Private Sub TEST_LCR_API_Contract_CaseProfiles()

'
'-------------------------------------------------------------------------------
'                            NAME THE PARAMETER SETS
'-------------------------------------------------------------------------------
' PURPOSE
'   The parameter set of each profile, and none for an unknown profile or
'   one in other letter case. 4 assertions
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "profiles"
    'Compare each answer with DATA_CONTRACT.md
        TEST_LCR_Harness.AssertEqualText "eu", "EU-LCR-DA-2022-07-08", _
            LCR_API_Contract_ProfileParameterSet("EU")
        TEST_LCR_Harness.AssertEqualText "basel", "BASEL-LCR-2019-12-15", _
            LCR_API_Contract_ProfileParameterSet("BASEL")
        TEST_LCR_Harness.AssertEqualText "lower-case", vbNullString, _
            LCR_API_Contract_ProfileParameterSet("eu")
        TEST_LCR_Harness.AssertEqualText "unknown", vbNullString, _
            LCR_API_Contract_ProfileParameterSet("US")
        Exit Sub

CaseFailed:
    'Record the error and let the next case run
        TEST_LCR_Harness.RecordCaseError

End Sub

Private Sub TEST_LCR_API_Contract_CaseCategories()

'
'-------------------------------------------------------------------------------
'                             CHECK THE CATEGORIES
'-------------------------------------------------------------------------------
' PURPOSE
'   The category counts of each profile, none for an unknown profile, and
'   the consistency of the EU categories. 6 assertions
'
' WHY THIS EXISTS
'   A collateral rule that names a category outside the profile's liquid
'   assets would reject valid input; the generator copies the rules, this
'   case checks them in the host
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Loads each profile, counts its groups, then walks the EU categories:
'   levels only on assets, derivative flags only on flows, and every code of
'   a required collateral rule a liquid-asset category of the profile
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   LCR_API_Contract_LoadCategories, TEST_LCR_API_Contract_GroupCounts
'
' NOTES
'   The counts are those of DATA_CONTRACT.md (24, 65 and 28 for EU; 12, 57
'   and 22 for Basel) and the exclusions of categories.json
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_Contract.TEST_LCR_API_Contract_CaseCategories"

    Dim Codes()         As String       'Category codes
    Dim Groups()        As String       'Group of each category
    Dim Levels()        As String       'Asset level of each category
    Dim Collateral()    As String       'Collateral rule of each category
    Dim Derivative()    As Boolean      'Derivative flag of each category
    Dim Count           As Long         'Categories of the profile
    Dim Index           As Long         'Category being checked
    Dim Assets          As String       'Liquid-asset codes, each between bars
    Dim Listed          As Variant      'One code of a collateral rule
    Dim Misplaced       As String       'Levels or flags in the wrong group
    Dim Strangers       As String       'Collateral codes that are not assets

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "categories"

'-------------------------------------------------------------------------------
' COUNT THE CATEGORIES
'-------------------------------------------------------------------------------
    'Count the groups of each profile
        Count = LCR_API_Contract_LoadCategories("BASEL", Codes, Groups, Levels, Collateral, Derivative)
        TEST_LCR_Harness.AssertEqualText "basel-counts", "94: 12 57 22 3", _
            CStr(Count) & ": " & TEST_LCR_API_Contract_GroupCounts(Groups, Count)
        Count = LCR_API_Contract_LoadCategories("EU", Codes, Groups, Levels, Collateral, Derivative)
        TEST_LCR_Harness.AssertEqualText "eu-counts", "132: 24 65 28 15", _
            CStr(Count) & ": " & TEST_LCR_API_Contract_GroupCounts(Groups, Count)
    'An unknown profile has no category
        TEST_LCR_Harness.AssertTrue "unknown-profile", _
            LCR_API_Contract_LoadCategories("US", Codes, Groups, Levels, Collateral, Derivative) = 0, _
            "profile US has no categories"

'-------------------------------------------------------------------------------
' CHECK THE EU CATEGORIES
'-------------------------------------------------------------------------------
    'Reload EU and collect its liquid-asset codes
        Count = LCR_API_Contract_LoadCategories("EU", Codes, Groups, Levels, Collateral, Derivative)
        Assets = "|"
        For Index = 1 To Count
            If Groups(Index) = "asset" Then
                Assets = Assets & Codes(Index) & "|"
            End If
        Next Index
    'Find levels outside the assets and derivative flags outside the flows
        For Index = 1 To Count
            If (Groups(Index) = "asset") <> (Len(Levels(Index)) > 0) Then
                Misplaced = Misplaced & " " & Codes(Index)
            End If
            If Derivative(Index) And Groups(Index) <> "outflow" And Groups(Index) <> "inflow" Then
                Misplaced = Misplaced & " " & Codes(Index)
            End If
        Next Index
    'Find collateral codes that are not liquid assets of the profile
        For Index = 1 To Count
            If Len(Collateral(Index)) > 1 Then
                For Each Listed In Split(Mid$(Collateral(Index), 2, Len(Collateral(Index)) - 2), "|")
                    If InStr(1, Assets, "|" & CStr(Listed) & "|", vbBinaryCompare) = 0 Then
                        Strangers = Strangers & " " & CStr(Listed)
                    End If
                Next Listed
            End If
        Next Index
        TEST_LCR_Harness.AssertEqualText "levels-and-flags", vbNullString, Misplaced
        TEST_LCR_Harness.AssertEqualText "collateral-codes", vbNullString, Strangers
        TEST_LCR_Harness.AssertTrue "some-required-rules", InStr(1, Join(Collateral, " "), "|EU-A-", _
            vbBinaryCompare) > 0, "at least one flow requires a named collateral category"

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

Private Sub TEST_LCR_API_Contract_CaseLimitsAndDigests()

'
'-------------------------------------------------------------------------------
'                          READ THE LIMITS AND DIGESTS
'-------------------------------------------------------------------------------
' PURPOSE
'   The format limits and type rules, the versions, and the form of both
'   digests. 3 assertions
'
' WHY THIS EXISTS
'   The validator reads every limit and rule from the module, and the run
'   fingerprint embeds both digests
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Joins the limits, then the versions, into one text each and compares
'   it with the contract; checks the form of each digest
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   The accessors of LCR_API_Contract, TEST_LCR_API_Contract_IsDigest
'
' NOTES
'   The digests change with the files: only their form is compared here
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "TEST_LCR_API_Contract.TEST_LCR_API_Contract_CaseLimitsAndDigests"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "limits-and-digests"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Compare the limits and rules with DATA_CONTRACT.md
        TEST_LCR_Harness.AssertEqualText "limits", _
            "67108864 1000000 15 64 200 1 999 0 2000-01-01 2199-12-31 |Y|N|", _
            CStr(LCR_API_Contract_MaxBytes()) & " " & CStr(LCR_API_Contract_MaxRecords()) & " " & _
            CStr(LCR_API_Contract_MaxSignificantDigits()) & " " & CStr(LCR_API_Contract_IdMaxLength()) & _
            " " & CStr(LCR_API_Contract_TextMaxLength()) & " " & CStr(LCR_API_Contract_IntegerMin()) & _
            " " & CStr(LCR_API_Contract_IntegerMax()) & " " & LCR_API_Contract_AmountMin() & " " & _
            LCR_API_Contract_DateMin() & " " & LCR_API_Contract_DateMax() & " " & _
            LCR_API_Contract_FlagValues()
    'Compare the versions
        TEST_LCR_Harness.AssertEqualText "versions", "1 3 1", _
            CStr(LCR_API_Contract_ContractVersion()) & " " & _
            CStr(LCR_API_Contract_CategoriesVersion()) & " " & _
            CStr(LCR_API_Contract_SourceRegisterVersion())
    'Both digests are 64 lower-case hexadecimal characters
        TEST_LCR_Harness.AssertTrue "digest-form", _
            TEST_LCR_API_Contract_IsDigest(LCR_API_Contract_ContractSha256()) And _
            TEST_LCR_API_Contract_IsDigest(LCR_API_Contract_CategoriesSha256()), _
            "contract=" & LCR_API_Contract_ContractSha256() & _
            "; categories=" & LCR_API_Contract_CategoriesSha256()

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

Private Function TEST_LCR_API_Contract_GroupCounts( _
    ByRef Groups() As String, _
    ByVal Count As Long) As String
'
'-------------------------------------------------------------------------------
'                               COUNT THE GROUPS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the numbers of asset, outflow, inflow and excluded categories
'   among the first Count groups, separated by spaces
'
' WHY THIS EXISTS
'   One text per profile makes a wrong count readable in the log
'
' INPUTS
'   Groups
'     The group of each category, from index 1
'
'   Count
'     The number of categories to count
'
' RETURNS
'   The four counts, as "24 65 28 15"
'
' BEHAVIOR
'   Adds each category to its group; a group other than asset, outflow
'   or inflow counts as excluded
'
' ERROR POLICY
'   None: an error propagates to the case
'
' DEPENDENCIES
'   None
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
    Const PROC_NAME     As String = "TEST_LCR_API_Contract.TEST_LCR_API_Contract_GroupCounts"

    Dim Tally(0 To 3)   As Long     'Counts by group, in the order above
    Dim Index           As Long     'Category being counted

'-------------------------------------------------------------------------------
' COUNT
'-------------------------------------------------------------------------------
    'Add each category to its group
        For Index = 1 To Count
            Select Case Groups(Index)
                Case "asset"
                    Tally(0) = Tally(0) + 1
                Case "outflow"
                    Tally(1) = Tally(1) + 1
                Case "inflow"
                    Tally(2) = Tally(2) + 1
                Case Else
                    Tally(3) = Tally(3) + 1
            End Select
        Next Index
    'Join the counts in the order above
        TEST_LCR_API_Contract_GroupCounts = CStr(Tally(0)) & " " & CStr(Tally(1)) & " " & _
            CStr(Tally(2)) & " " & CStr(Tally(3))

End Function

Private Function TEST_LCR_API_Contract_IsDigest( _
    ByVal Text As String) As Boolean
'
'-------------------------------------------------------------------------------
'                          RECOGNIZE A SHA-256 DIGEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns True when Text is 64 lower-case hexadecimal characters
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim CharIndex   As Long     'Character being checked

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Require the length, then each character
        If Len(Text) <> 64 Then
            Exit Function
        End If
        For CharIndex = 1 To 64
            If InStr(1, "0123456789abcdef", Mid$(Text, CharIndex, 1), vbBinaryCompare) = 0 Then
                Exit Function
            End If
        Next CharIndex
        TEST_LCR_API_Contract_IsDigest = True

End Function

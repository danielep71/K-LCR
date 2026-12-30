Attribute VB_Name = "TEST_LCR_API_InputContract"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: TEST_LCR_API_InputContract
'-------------------------------------------------------------------------------
' PURPOSE
'   Unit suite of LCR_API_InputContract: the value checks, the structural
'   findings, a valid run with its totals and fingerprint, and the rules of
'   the run, the assets and the flows
'
' WHY THIS EXISTS
'   The validator must give for the same bytes the findings, totals and
'   fingerprint of tools/check_contract.py; this suite runs it on files
'   held in memory, so it needs no folder
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   TEST_LCR_API_InputContract_RunSuite runs four cases between BeginRun
'   and EndRun of TEST_LCR_Harness:
'     - value-checks: amounts, dates, integers, identifiers, codes,
'       currencies, texts and allowed values, and the message of "1,5"
'     - structure: missing files, encoding, syntax, header names with
'       their case and empty names, delimiter, empty file and field count,
'       and the fingerprint of no file
'     - valid-run: the files of tests/contract/eu-valid, with no finding,
'       their fingerprint and their reconciliation
'     - rules: the files of tests/contract/invalid-categories, the run
'       rules, and duplicate keys, blank records and required fields
'   A findings outcome lists each finding as code, file, line, record and
'   column, in the validator's order
'
' ERROR POLICY
'   An assertion failure is recorded and the run continues; an error that
'   ends a case is recorded by RecordCaseError; EndRun raises the outcome
'
' DEPENDENCIES
'   LCR_API_InputContract, LCR_API_Contract, TEST_LCR_Harness
'
' NOTES
'   The expected findings, totals and fingerprints are those of
'   tools/check_contract.py for the same bytes; the two fixture runs are
'   copied line by line from tests/contract, whose expected.json lists the
'   same findings. Every folder of tests/contract is run from disk by the
'   host suite. Run from the Immediate window:
'
'       TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_RunSuite
'
' UPDATED
'   2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'The suite's identity and the counts of a complete run; a case or an
    'assertion added or removed changes them in the same commit
    Private Const SUITE_NAME            As String = "api-input-contract"   'Suite identifier in the log
    Private Const EXPECTED_CASES        As Long = 4                        'Cases of a complete run
    Private Const EXPECTED_ASSERTIONS   As Long = 19                       'Assertions of a complete run

    'A file text that stands for a file not in the folder
    Private Const MISSING               As String = "<missing>"            'Marker of a missing file

    'The headers of the three files, in the contract's column order
    Private Const RUN_HEADER            As String = _
        "run_id;profile;parameter_set;source_register_version;reporting_date;" & _
        "reporting_currency;perimeter_type;perimeter_id;synthetic"
    Private Const ASSETS_HEADER         As String = _
        "asset_id;category;market_value;original_currency;requirements_met"
    Private Const FLOWS_HEADER          As String = _
        "flow_id;direction;category;amount;original_currency;maturity_date;" & _
        "collateral_category;netting_set_id"

    'The one record of the valid EU run of tests/contract
    Private Const EU_RUN_RECORD         As String = _
        "SYN-EU-01;EU;EU-LCR-DA-2022-07-08;1;2026-06-30;EUR;INDIVIDUAL;SYN-BANK-A;Y"


'
'-------------------------------------------------------------------------------
'
'                                  ENTRY POINT
'
'-------------------------------------------------------------------------------
'

Public Sub TEST_LCR_API_InputContract_RunSuite()

'
'-------------------------------------------------------------------------------
'                         RUN THE INPUT CONTRACT SUITE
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
    Const PROC_NAME             As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_RunSuite"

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
        TEST_LCR_API_InputContract_CaseValueChecks
        TEST_LCR_API_InputContract_CaseStructure
        TEST_LCR_API_InputContract_CaseValidRun
        TEST_LCR_API_InputContract_CaseRules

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

Private Sub TEST_LCR_API_InputContract_CaseValueChecks()

'
'-------------------------------------------------------------------------------
'                             CHECK VALUES BY TYPE
'-------------------------------------------------------------------------------
' PURPOSE
'   Each column type gives the first finding of value_finding, numbers
'   read without the Windows locale. 6 assertions
'
' WHY THIS EXISTS
'   "1.5" must be one and a half and "1,5" a type finding under any
'   locale (#259), and each type has its own order of checks
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Checks a list of values of each type and compares the codes found,
'   "none" for no finding, with those of the reference validator
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_InputContract_Codes, LCR_API_InputContract_CheckValue
'
' NOTES
'   The checks never call CDbl, Val or CDec, so the result does not depend
'   on the decimal separator of the Windows locale the suite runs under
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_CaseValueChecks"

    Dim Code            As String       'Finding code of one value
    Dim Message         As String       'Its message
    Dim LongText        As String       'A text one character too long
    Dim WideText        As String       'A text at the limit in code points, twice as long in units

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "value-checks"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Amounts: the point, NaN, the sign, the significant digits
        TEST_LCR_Harness.AssertEqualText "amounts", _
            "none LCR-TYPE LCR-NON-FINITE LCR-RANGE LCR-PRECISION none LCR-TYPE", _
            TEST_LCR_API_InputContract_Codes("amount", vbNullString, _
            "1.5", "1,5", "-inf", "-0", "1234567890123456", "0.000000000000001234", "007")
    'Dates: a leap day, a day that does not exist, a day before the range
        TEST_LCR_Harness.AssertEqualText "dates", "none LCR-TYPE LCR-RANGE LCR-TYPE", _
            TEST_LCR_API_InputContract_Codes("date", vbNullString, "2028-02-29", "2026-02-29", "1999-12-31", _
            "20260630")
    'Integers: below the range, a leading zero, the maximum, above it
        TEST_LCR_Harness.AssertEqualText "integers", "LCR-RANGE LCR-TYPE none LCR-RANGE", _
            TEST_LCR_API_InputContract_Codes("integer", vbNullString, "0", "01", "999", "1000")
    'Texts: a formula start, the identifier and currency forms, the length in code points
        LongText = String$(LCR_API_Contract_TextMaxLength() + 1, "x")
        WideText = Replace(String$(LCR_API_Contract_TextMaxLength(), "x"), "x", ChrW$(&HD83D&) & ChrW$(&HDE00&))
        TEST_LCR_Harness.AssertEqualText "texts", "LCR-FORMULA LCR-TYPE LCR-TYPE LCR-LENGTH none", _
            TEST_LCR_API_InputContract_Codes("id", vbNullString, "@A6", "A 6") & " " & _
            TEST_LCR_API_InputContract_Codes("currency", vbNullString, "eur") & " " & _
            TEST_LCR_API_InputContract_Codes("text", vbNullString, LongText, WideText)
    'Allowed values: the flag values, a column's list, a value with a bar
        TEST_LCR_Harness.AssertEqualText "allowed", "LCR-ALLOWED none none LCR-ALLOWED LCR-FORMULA", _
            TEST_LCR_API_InputContract_Codes("flag", vbNullString, "y", "N") & " " & _
            TEST_LCR_API_InputContract_Codes("code", "|EU|BASEL|", "EU", "EU|BASEL", "=EU")
    'The message quotes the value as the reference does
        LCR_API_InputContract_CheckValue "1,5", "amount", vbNullString, Code, Message
        TEST_LCR_Harness.AssertEqualText "comma-message", _
            "LCR-TYPE '1,5' is not a decimal number with '.' as separator", Code & " " & Message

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

Private Sub TEST_LCR_API_InputContract_CaseStructure()

'
'-------------------------------------------------------------------------------
'                          REPORT STRUCTURAL FINDINGS
'-------------------------------------------------------------------------------
' PURPOSE
'   Files that are missing, not UTF-8, not CSV or without the contract's
'   header get their structural findings. 6 assertions
'
' WHY THIS EXISTS
'   A file that fails a structural check is not read further; the other
'   files are still checked
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates runs held in memory and compares their findings and, for the
'   run without files, the fingerprint with the reference validator's
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_InputContract_Validate
'
' NOTES
'   ChrW$(255) becomes the byte FF, which is never valid UTF-8
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_CaseStructure"

    Dim Fingerprint     As String       'Fingerprint of a run
    Dim Totals          As String       'Reconciliation of a run
    Dim Findings        As String       'Findings of a run
    Dim EuRun           As String       'The valid run.csv

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "structure"
        EuRun = RUN_HEADER & vbLf & EU_RUN_RECORD & vbLf

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'No file at all: three findings and the fingerprint of three empty digests
        Findings = TEST_LCR_API_InputContract_Validate(MISSING, MISSING, MISSING, Fingerprint, Totals)
        TEST_LCR_Harness.AssertEqualText "all-missing", _
            "LCR-FILE-MISSING run/0/0/; LCR-FILE-MISSING assets/0/0/; LCR-FILE-MISSING flows/0/0/", Findings
        TEST_LCR_Harness.AssertEqualText "all-missing-fingerprint", _
            "8ca61c16b841205b129ed668bbbaf78b1af502d82e30e714ec85cd4d7fc069f5", Fingerprint
    'Bytes that are not UTF-8, a quote inside a field, a file not there
        TEST_LCR_Harness.AssertEqualText "encoding-and-syntax", _
            "LCR-ENCODING run/0/0/; LCR-SYNTAX assets/2/0/; LCR-FILE-MISSING flows/0/0/", _
            TEST_LCR_API_InputContract_Validate("run" & ChrW$(255), ASSETS_HEADER & vbLf & "A""1", MISSING, _
            Fingerprint, Totals)
    'A header with a repeated, an unknown and three missing columns
        TEST_LCR_Harness.AssertEqualText "header-names", _
            "LCR-HEADER-DUPLICATE assets/1/0/asset_id; LCR-HEADER-UNKNOWN assets/1/0/colour; " & _
            "LCR-HEADER-MISSING assets/1/0/market_value; LCR-HEADER-MISSING assets/1/0/original_currency; " & _
            "LCR-HEADER-MISSING assets/1/0/requirements_met", _
            TEST_LCR_API_InputContract_Validate(EuRun, "asset_id;category;asset_id;colour" & vbLf, _
            FLOWS_HEADER & vbLf, Fingerprint, Totals)
    'Names that differ only in case are different names; two empty names are a repeat
        TEST_LCR_Harness.AssertEqualText "header-case-and-empty", _
            "LCR-HEADER-DUPLICATE assets/1/0/; LCR-HEADER-UNKNOWN assets/1/0/; " & _
            "LCR-HEADER-UNKNOWN assets/1/0/CATEGORY; LCR-HEADER-DUPLICATE assets/1/0/Category; " & _
            "LCR-HEADER-UNKNOWN assets/1/0/Category", _
            TEST_LCR_API_InputContract_Validate(EuRun, ASSETS_HEADER & ";Category;CATEGORY;Category;;" & vbLf, _
            FLOWS_HEADER & vbLf, Fingerprint, Totals)
    'A record with an extra field, a header split by commas, an empty file
        TEST_LCR_Harness.AssertEqualText "count-delimiter-empty", _
            "LCR-FIELD-COUNT run/2/1/; LCR-DELIMITER assets/1/0/; LCR-EMPTY flows/0/0/", _
            TEST_LCR_API_InputContract_Validate(RUN_HEADER & vbLf & EU_RUN_RECORD & ";extra" & vbLf, _
            Replace(ASSETS_HEADER, ";", ","), vbNullString, Fingerprint, Totals)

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

Private Sub TEST_LCR_API_InputContract_CaseValidRun()

'
'-------------------------------------------------------------------------------
'                             VALIDATE A VALID RUN
'-------------------------------------------------------------------------------
' PURPOSE
'   The valid EU run of tests/contract passes with the reference's
'   fingerprint and reconciliation. 3 assertions
'
' WHY THIS EXISTS
'   A valid run must give no finding, and its totals and fingerprint must
'   equal those of expected.json and of the reference report
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates the three files of eu-valid and compares the findings, the
'   fingerprint and every reconciliation row
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_InputContract_Validate,
'   TEST_LCR_API_InputContract_EuAssets, TEST_LCR_API_InputContract_EuFlows
'
' NOTES
'   The fingerprint changes when data-contract.json or categories.json
'   changes; the gate vba-contract-module then also asks for this suite to
'   be updated with the module
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_CaseValidRun"

    Dim Fingerprint     As String       'Fingerprint of the run
    Dim Totals          As String       'Reconciliation of the run
    Dim Findings        As String       'Findings of the run

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "valid-run"

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'Validate eu-valid
        Findings = TEST_LCR_API_InputContract_Validate(RUN_HEADER & vbLf & EU_RUN_RECORD & vbLf, _
            TEST_LCR_API_InputContract_EuAssets(), TEST_LCR_API_InputContract_EuFlows(), Fingerprint, Totals)
    'No finding, and the reference's fingerprint
        TEST_LCR_Harness.AssertEqualText "no-findings", vbNullString, Findings
        TEST_LCR_Harness.AssertEqualText "fingerprint", _
            "7e1c4945489f63c0868b2a5611f11926efb921ef960956b598b5a2b7950e71d4", Fingerprint
    'The reconciliation rows of the reference report, in its order
        TEST_LCR_Harness.AssertEqualText "reconciliation", _
            "assets/records/=5; assets/records_with_findings/=0; " & _
            "assets/market_value_by_category/EU-A-L1-CG-MS=40000; " & _
            "assets/market_value_by_category/EU-A-L1-COINS-BANKNOTES=1250.00; " & _
            "assets/market_value_by_category/EU-A-L1-EHQ-COVERED-BOND=8000.5; " & _
            "assets/market_value_by_category/EU-A-L2A-CORP-DEBT=5000; " & _
            "assets/market_value_by_category/EU-A-L2B-SHARES=2500; " & _
            "assets/market_value_total/=56750.50; " & _
            "flows/records/=9; flows/records_with_findings/=0; " & _
            "flows/amount_by_direction_and_category/INFLOW/EU-I-DERIV-NET-INFLOW=150; " & _
            "flows/amount_by_direction_and_category/INFLOW/EU-I-NONFIN-CUST=9000; " & _
            "flows/amount_by_direction_and_category/INFLOW/EU-I-SFT-COLL-L1-EXCL-EHQCB=2000; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-COLL-SWAP=1000; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-DERIV-NET-OUTFLOW=400; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-RETAIL-OTHER=25000.25; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-RETAIL-STABLE=60000; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-RETAIL-TERM-EXCLUDED=7000; " & _
            "flows/amount_by_direction_and_category/OUTFLOW/EU-O-SFT-COLL-L2A=3000; " & _
            "flows/amount_by_direction/INFLOW=11150; flows/amount_by_direction/OUTFLOW=96400.25; " & _
            "run/records/=1; run/records_with_findings/=0", Totals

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

Private Sub TEST_LCR_API_InputContract_CaseRules()

'
'-------------------------------------------------------------------------------
'                         APPLY THE RULES OF EACH FILE
'-------------------------------------------------------------------------------
' PURPOSE
'   The run rules, the category, collateral, netting and maturity rules,
'   duplicate keys, blank records and required fields. 4 assertions
'
' WHY THIS EXISTS
'   These rules give the findings of invalid-categories and of the run
'   rules in expected.json, in the reference's order
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Validates runs held in memory and compares their findings with those
'   of the reference validator
'
' ERROR POLICY
'   An error that ends the case is recorded by RecordCaseError
'
' DEPENDENCIES
'   TEST_LCR_API_InputContract_Validate,
'   TEST_LCR_API_InputContract_BadAssets,
'   TEST_LCR_API_InputContract_BadFlows,
'   TEST_LCR_API_InputContract_EuAssets, TEST_LCR_API_InputContract_EuFlows
'
' NOTES
'   A run with a wrong parameter set is still a valid run: its categories
'   are checked, and its one record counts as a record with a finding
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_CaseRules"

    Dim Fingerprint     As String       'Fingerprint of a run
    Dim Totals          As String       'Reconciliation of a run
    Dim Findings        As String       'Findings of a run
    Dim EuRun           As String       'The valid run.csv

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Record an error that ends the case
        On Error GoTo CaseFailed
        TEST_LCR_Harness.BeginCase "rules"
        EuRun = RUN_HEADER & vbLf & EU_RUN_RECORD & vbLf

'-------------------------------------------------------------------------------
' RUN CASE
'-------------------------------------------------------------------------------
    'The findings of invalid-categories in expected.json
        TEST_LCR_Harness.AssertEqualText "invalid-categories", _
            "LCR-OUT-OF-SCOPE assets/2/1/category; LCR-CATEGORY-UNKNOWN assets/3/2/category; " & _
            "LCR-OUT-OF-SCOPE assets/4/3/category; LCR-OUT-OF-SCOPE flows/2/1/category; " & _
            "LCR-CATEGORY-UNKNOWN flows/3/2/category; LCR-COLLATERAL flows/4/3/collateral_category; " & _
            "LCR-COLLATERAL flows/5/4/collateral_category; LCR-COLLATERAL flows/6/5/collateral_category; " & _
            "LCR-NETTING-SET flows/7/6/netting_set_id; LCR-MATURITY flows/8/7/maturity_date; " & _
            "LCR-MATURITY flows/9/8/maturity_date", _
            TEST_LCR_API_InputContract_Validate(EuRun, TEST_LCR_API_InputContract_BadAssets(), _
            TEST_LCR_API_InputContract_BadFlows(), Fingerprint, Totals)
    'Another profile's parameter set and register version, counted on the run's record
        Findings = TEST_LCR_API_InputContract_Validate(RUN_HEADER & vbLf & _
            Replace(EU_RUN_RECORD, "EU-LCR-DA-2022-07-08;1;", "BASEL-LCR-2019-12-15;2;") & vbLf, _
            TEST_LCR_API_InputContract_EuAssets(), TEST_LCR_API_InputContract_EuFlows(), Fingerprint, Totals)
        TEST_LCR_Harness.AssertEqualText "run-identity", _
            "LCR-PARAMETER-SET run/2/1/parameter_set; LCR-REGISTER-VERSION run/2/1/source_register_version" & _
            " | run/records_with_findings/=1", Findings & " | " & Right$(Totals, 28)
    'Two records in run.csv
        TEST_LCR_Harness.AssertEqualText "run-record-count", "LCR-RECORD-COUNT run/0/0/", _
            TEST_LCR_API_InputContract_Validate(EuRun & EU_RUN_RECORD & vbLf, ASSETS_HEADER, FLOWS_HEADER, _
            Fingerprint, Totals)
    'A key repeated in another case, a blank record, a required field left empty
        TEST_LCR_Harness.AssertEqualText "keys-blank-required", _
            "LCR-DUPLICATE-KEY assets/3/2/asset_id; LCR-BLANK-RECORD assets/4/3/; " & _
            "LCR-REQUIRED assets/5/4/category", _
            TEST_LCR_API_InputContract_Validate(EuRun, ASSETS_HEADER & vbLf & _
            "A1;EU-A-L1-CG-MS;10;EUR;Y" & vbLf & "a1;EU-A-L1-CG-MS;10;EUR;Y" & vbLf & " ;;" & vbTab & ";;" & _
            vbLf & "A4;;10;EUR;Y" & vbLf, FLOWS_HEADER & vbLf, Fingerprint, Totals)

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
'                                 FIXTURE FILES
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_API_InputContract_EuAssets() As String

'
'-------------------------------------------------------------------------------
'                         WRITE ASSETS.CSV OF EU-VALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns tests/contract/eu-valid/assets.csv, line by line
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the header and the records, each ended by LF
        TEST_LCR_API_InputContract_EuAssets = ASSETS_HEADER & vbLf & _
            "A001;EU-A-L1-COINS-BANKNOTES;1250.00;EUR;Y" & vbLf & _
            "A002;EU-A-L1-CG-MS;40000;EUR;Y" & vbLf & _
            "A003;EU-A-L1-EHQ-COVERED-BOND;8000.5;EUR;Y" & vbLf & _
            "A004;EU-A-L2A-CORP-DEBT;5000;USD;Y" & vbLf & _
            "A005;EU-A-L2B-SHARES;2500;EUR;N" & vbLf

End Function

Private Function TEST_LCR_API_InputContract_EuFlows() As String

'
'-------------------------------------------------------------------------------
'                          WRITE FLOWS.CSV OF EU-VALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns tests/contract/eu-valid/flows.csv, line by line
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the header and the records, each ended by LF
        TEST_LCR_API_InputContract_EuFlows = FLOWS_HEADER & vbLf & _
            "F001;OUTFLOW;EU-O-RETAIL-STABLE;60000;EUR;;;" & vbLf & _
            "F002;OUTFLOW;EU-O-RETAIL-OTHER;25000.25;EUR;;;" & vbLf & _
            "F003;OUTFLOW;EU-O-SFT-COLL-L2A;3000;EUR;2026-07-15;EU-A-L2A-CORP-DEBT;" & vbLf & _
            "F004;OUTFLOW;EU-O-COLL-SWAP;1000;EUR;2026-07-20;;" & vbLf & _
            "F005;OUTFLOW;EU-O-DERIV-NET-OUTFLOW;400;EUR;2026-07-10;;NS-01" & vbLf & _
            "F006;OUTFLOW;EU-O-RETAIL-TERM-EXCLUDED;7000;EUR;2026-12-31;;" & vbLf & _
            "F007;INFLOW;EU-I-NONFIN-CUST;9000;EUR;2026-07-25;;" & vbLf & _
            "F008;INFLOW;EU-I-SFT-COLL-L1-EXCL-EHQCB;2000;EUR;2026-07-05;EU-A-L1-CG-MS;" & vbLf & _
            "F009;INFLOW;EU-I-DERIV-NET-INFLOW;150;EUR;2026-07-10;;NS-01" & vbLf

End Function

Private Function TEST_LCR_API_InputContract_BadAssets() As String

'
'-------------------------------------------------------------------------------
'                    WRITE ASSETS.CSV OF INVALID-CATEGORIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns tests/contract/invalid-categories/assets.csv, line by line
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the header and the records, each ended by LF
        TEST_LCR_API_InputContract_BadAssets = ASSETS_HEADER & vbLf & _
            "A1;EU-A-CIU;10;EUR;Y" & vbLf & _
            "A2;BASEL-A-L1-COINS-BANKNOTES;10;EUR;Y" & vbLf & _
            "A3;EU-A-L2B-SECURITISATION;5;EUR;Y" & vbLf

End Function

Private Function TEST_LCR_API_InputContract_BadFlows() As String

'
'-------------------------------------------------------------------------------
'                     WRITE FLOWS.CSV OF INVALID-CATEGORIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns tests/contract/invalid-categories/flows.csv, line by line
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the header and the records, each ended by LF
        TEST_LCR_API_InputContract_BadFlows = FLOWS_HEADER & vbLf & _
            "F1;OUTFLOW;EU-O-INTRAGROUP-FACILITY;1;EUR;;;" & vbLf & _
            "F2;INFLOW;EU-O-RETAIL-STABLE;1;EUR;2026-07-01;;" & vbLf & _
            "F3;OUTFLOW;EU-O-SFT-COLL-L2A;1;EUR;2026-07-01;;" & vbLf & _
            "F4;OUTFLOW;EU-O-SFT-COLL-L2A;1;EUR;2026-07-01;EU-A-L1-CG-MS;" & vbLf & _
            "F5;OUTFLOW;EU-O-RETAIL-STABLE;1;EUR;;EU-A-L1-CG-MS;" & vbLf & _
            "F6;OUTFLOW;EU-O-RETAIL-STABLE;1;EUR;;;NS-1" & vbLf & _
            "F7;INFLOW;EU-I-NONFIN-CUST;1;EUR;;;" & vbLf & _
            "F8;OUTFLOW;EU-O-RETAIL-STABLE;1;EUR;2026-06-01;;" & vbLf

End Function

'
'-------------------------------------------------------------------------------
'
'                                    HELPERS
'
'-------------------------------------------------------------------------------
'

Private Function TEST_LCR_API_InputContract_Codes( _
    ByVal Kind As String, _
    ByVal Allowed As String, _
    ParamArray Values() As Variant) As String
'
'-------------------------------------------------------------------------------
'                           LIST THE CODES OF VALUES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the finding code of each value of one type, "none" for no
'   finding, separated by spaces
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim ValueIndex      As Long     'Value being checked
    Dim Code            As String   'Its finding code
    Dim Message         As String   'Its finding message
    Dim Outcome         As String   'The codes found

'-------------------------------------------------------------------------------
' CHECK
'-------------------------------------------------------------------------------
    'Check each value in turn
        For ValueIndex = LBound(Values) To UBound(Values)
            If Not LCR_API_InputContract_CheckValue(CStr(Values(ValueIndex)), Kind, Allowed, Code, Message) Then
                Code = "none"
            End If
            If ValueIndex > LBound(Values) Then Outcome = Outcome & " "
            Outcome = Outcome & Code
        Next ValueIndex
        TEST_LCR_API_InputContract_Codes = Outcome

End Function

Private Function TEST_LCR_API_InputContract_Validate( _
    ByVal RunText As String, _
    ByVal AssetsText As String, _
    ByVal FlowsText As String, _
    ByRef Fingerprint As String, _
    ByRef Totals As String) As String
'
'-------------------------------------------------------------------------------
'                           VALIDATE FILES IN MEMORY
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates three file texts and returns the findings as code
'   file/line/record/column joined by "; ", with the fingerprint and the
'   reconciliation rows as file/item/group=value joined by "; "
'
' WHY THIS EXISTS
'   Each case compares a whole report in one assertion
'
' INPUTS
'   RunText
'     run.csv, one byte per character; MISSING for no file
'
'   AssetsText
'     assets.csv, in the same way
'
'   FlowsText
'     flows.csv, in the same way
'
'   Fingerprint
'     Output: the run fingerprint
'
'   Totals
'     Output: the reconciliation rows
'
' RETURNS
'   The findings; vbNullString when there is none
'
' BEHAVIOR
'   Turns each text into bytes, validates them, then joins the findings
'   and the rows
'
' ERROR POLICY
'   An error of the validator propagates to the case
'
' DEPENDENCIES
'   TEST_LCR_API_InputContract_ToBytes,
'   LCR_API_InputContract_ValidateInput
'
' NOTES
'   A character above U+00FF cannot be written this way; the texts of the
'   suite are ASCII except for one deliberate byte FF
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "TEST_LCR_API_InputContract.TEST_LCR_API_InputContract_Validate"

    Dim RunData()       As Byte     'Bytes of run.csv
    Dim AssetsData()    As Byte     'Bytes of assets.csv
    Dim FlowsData()     As Byte     'Bytes of flows.csv
    Dim FileSha256()    As String   'Digests
    Dim Codes()         As String   'Finding codes
    Dim Files()         As String   'Finding files
    Dim Lines()         As Long     'Finding lines
    Dim Records()       As Long     'Finding records
    Dim Columns()       As String   'Finding columns
    Dim Messages()      As String   'Finding messages
    Dim ReconFiles()    As String   'Row files
    Dim ReconItems()    As String   'Row items
    Dim ReconGroups()   As String   'Row groups
    Dim ReconValues()   As String   'Row values
    Dim FindingCount    As Long     'Findings
    Dim ReconCount      As Long     'Rows
    Dim Index           As Long     'Finding or row being joined
    Dim Outcome         As String   'The joined findings

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Turn the texts into bytes and validate them
        TEST_LCR_API_InputContract_ToBytes RunText, RunData
        TEST_LCR_API_InputContract_ToBytes AssetsText, AssetsData
        TEST_LCR_API_InputContract_ToBytes FlowsText, FlowsData
        LCR_API_InputContract_ValidateInput RunText <> MISSING, RunData, AssetsText <> MISSING, AssetsData, _
            FlowsText <> MISSING, FlowsData, FileSha256, Fingerprint, FindingCount, Codes, Files, Lines, _
            Records, Columns, Messages, ReconCount, ReconFiles, ReconItems, ReconGroups, ReconValues

'-------------------------------------------------------------------------------
' RETURN VALUE
'-------------------------------------------------------------------------------
    'Join the findings and the rows
        For Index = 1 To FindingCount
            If Index > 1 Then Outcome = Outcome & "; "
            Outcome = Outcome & Codes(Index) & " " & Files(Index) & "/" & CStr(Lines(Index)) & "/" & _
                CStr(Records(Index)) & "/" & Columns(Index)
        Next Index
        Totals = vbNullString
        For Index = 1 To ReconCount
            If Index > 1 Then Totals = Totals & "; "
            Totals = Totals & ReconFiles(Index) & "/" & ReconItems(Index) & "/" & ReconGroups(Index) & "=" & _
                ReconValues(Index)
        Next Index
        TEST_LCR_API_InputContract_Validate = Outcome

End Function

Private Sub TEST_LCR_API_InputContract_ToBytes( _
    ByVal Text As String, _
    ByRef Bytes() As Byte)
'
'-------------------------------------------------------------------------------
'                          TURN A TEXT INTO FILE BYTES
'-------------------------------------------------------------------------------
' PURPOSE
'   Fills Bytes with one byte per character of Text, its code below 256;
'   an empty text, or MISSING, gives an empty array
'
' Author: Daniele Penza
' Updated: 2026-12-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Position        As Long     'Character being written

'-------------------------------------------------------------------------------
' CONVERT
'-------------------------------------------------------------------------------
    'Write each character as its byte
        If Len(Text) = 0 Or Text = MISSING Then
            Bytes = vbNullString
            Exit Sub
        End If
        ReDim Bytes(0 To Len(Text) - 1)
        For Position = 1 To Len(Text)
            Bytes(Position - 1) = CByte(AscW(Mid$(Text, Position, 1)) And &HFF&)
        Next Position

End Sub

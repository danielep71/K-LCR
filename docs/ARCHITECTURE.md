# 🏛️ Target workbook and calculation architecture

**Host -> API -> core · Design for v0.3.0 · Being implemented**

> [!IMPORTANT]
> **Design, not code.** This document fixes the components that the
> refactoring of v0.3.0 builds: what the Excel host, the public VBA API and the
> core each own, how a run travels between them, and the gate that keeps them
> apart. Only `LCR_API_Sha256`, `LCR_API_Utf8`, `LCR_API_Contract`,
> `LCR_API_Csv`, `LCR_API_Reconcile`, `LCR_API_InputContract`,
> `LCR_Excel_Files`, `LCR_Excel_Sheets` and `LCR_Excel_Layout` exist in `src/`
> so far (#259). The input sheets follow the input contract and the commands
> validate a run, but the prototype's `M_Main` still holds them and its
> calculation is stopped ([PROTOTYPE.md](PROTOTYPE.md)) until #257 moves it. The direction and the
> boundaries come from [REPOSITORY_STRUCTURE.md](REPOSITORY_STRUCTURE.md); the
> names, types and contracts from [VBA house style](VBA_HOUSE_STYLE.md).

I wrote this design under #256, from the register of
[PROTOTYPE.md](PROTOTYPE.md#register) (#254). The decisions it needed are mine,
dated 2026-12-29, and recorded in
[DECISIONS.md](DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment).
Exact procedure signatures and error numbers are fixed when #257 and #259 write
the code; the components, their duties and their dependencies are fixed here.

## 🧭 Layers

| Layer | Path | Owns | Never does |
| --- | --- | --- | --- |
| Core | `src/core/` | The regulatory arithmetic: inclusion and horizon rules, the haircuts and the outflow and inflow rates of each category, the liquidity buffer of Annex I, the net liquidity outflow of Annex II and Art. 33(1), the ratio, the status rules and the diagnostics they raise | Read or write a worksheet, a file, the clock or a random number; know a contract file format; call the API or the host |
| API | `src/api/` | The public entry points; the input contract: UTF-8 decoding, CSV parsing, validation and findings; SHA-256 and the run fingerprint; the parameter set and its selection; the input reconciliation; the lineage; the mapping of an unexpected error to `CALC-INTERNAL` | Touch Excel objects or files; hold regulatory arithmetic; call the host |
| Host | `src/host/excel/` | The commands; reading the three files as bytes, or the input sheets; writing the outputs; capturing and restoring the Excel state; telling the user about host failures | Calculate, weight or validate; choose a profile, a parameter set or a date for the user |

Dependencies run host -> API -> core only. The core holds the profile-specific
modules `LCR_Core_EU_*` and, from B001, `LCR_Core_Basel_*`, wherever the
semantics differ (D002, B003); shared core modules hold only what both
profiles define in the same way.

## 🧩 Component inventory

Each component below is one exported standard module, named as the
[house style](VBA_HOUSE_STYLE.md#%EF%B8%8F-naming-and-component-boundaries)
requires. Its procedures carry the component's name as a prefix, as
`LCR_API_Sha256_HashBytes` does; the public members of a component not yet
written are listed by the short name of their purpose. Core and API modules use `Option Private Module`, except the API
modules that hold the entry points.

### Core

| Component | Responsibility | Public members | Depends on |
| --- | --- | --- | --- |
| `LCR_Core_Types` | The `Type` declarations of the request and the result, and the enumerations of direction, level, status and severity | Types and enumerations only | — |
| `LCR_Core_Errors` | The core's error numbers, and the guards that raise them for an argument outside its domain | Error constants; `RaiseCoreError` | — |
| `LCR_Core_Diagnostics` | The diagnostic list of a result: append one diagnostic with code, severity, message and refs; count by severity | `AddDiagnostic`, `CountDiagnostics` | `LCR_Core_Types` |
| `LCR_Core_Inclusion` | Which records enter the calculation: a holding with `requirements_met` `N` (`CALC-ASSET-EXCLUDED`), an item maturing after the 30-day horizon (`CALC-OUTSIDE-HORIZON`), the reporting date as the start of the horizon (R01) | `MarkIncludedRecords` | `LCR_Core_Types`, `LCR_Core_Diagnostics` |
| `LCR_Core_Weighting` | The weighted amount of every included record: market value times one minus the haircut for a liquid asset (`SRC-02` Art. 9), amount times the outflow or inflow rate for a flow; and the totals by category, by asset level and by direction; computed once, used by every figure and by the record lineage | `WeightRecords`, `TotalByCategory` | `LCR_Core_Types` |
| `LCR_Core_EU_Buffer` | Annex I paras 2 and 4: the excess liquid assets amount and the liquidity buffer, from the held and the adjusted amounts by level, with the limits of Art. 17(1) | `ExcessLiquidAssetsEU`, `LiquidityBufferEU` | `LCR_Core_Errors` |
| `LCR_Core_EU_Unwind` | Annex I para 3 and Art. 17(2): the adjusted amounts after the unwind of the secured transactions and collateral swaps maturing within 30 days, from contract version 2 (#275); a negative adjusted amount stops the calculation (PD-13) | `AdjustedAmountsEU` | `LCR_Core_Types`, `LCR_Core_Diagnostics` |
| `LCR_Core_EU_NetOutflow` | Annex II in the form that A06 leaves: total outflows less the lesser of total inflows and the inflow cap of Art. 33(1) times total outflows (PD-02) | `NetLiquidityOutflowEU` | `LCR_Core_Errors` |
| `LCR_Core_Ratio` | The ratio, buffer over net liquidity outflow; undefined when the net liquidity outflow is zero (`CALC-ZERO-NET-OUTFLOWS`) | `CoverageRatio` | `LCR_Core_Errors` |
| `LCR_Core_Status` | The status of a result and the diagnostics of the figures: `calculated` or `failed`, `CALC-BELOW-MINIMUM`, `CALC-COMPOSITION-LIMIT`, `CALC-INFLOW-CAP`; the rules of #263 | `SetResultStatus` | `LCR_Core_Types`, `LCR_Core_Diagnostics` |
| `LCR_Core_EU_Calculation` | The EU calculation of one validated request: inclusion, weighting, unwind, buffer, net outflow, ratio and status, in that order, into one result | `CalculateEU` | The core components above |

`LCR_Core_EU_Unwind` comes with #272 and #275 in v0.4.0, and no placeholder
module is created before its code. Until then the adjusted amounts equal the
held amounts, which is right only when no secured transaction or collateral
swap matures within 30 days; how a v0.3.0 run that holds one is treated is
for #263.

### API

| Component | Responsibility | Public members | Depends on |
| --- | --- | --- | --- |
| `LCR_API_Run` | The entry points; one run from bytes to result: fingerprint, parsing, validation, explicit identity, parameter selection, calculation, lineage | `ValidateRunLCR`, `CalculateRunLCR` | The API components below, `LCR_Core_EU_Calculation` |
| `LCR_API_Errors` | The API's error numbers, and the mapping of any error raised inside a run to `CALC-INTERNAL` with a sanitized description | Error constants; `InternalFailure` | `LCR_Core_Types`, `LCR_Core_Diagnostics` |
| `LCR_API_Utf8` | UTF-8 decoding of a file's bytes, with or without a byte-order mark; an invalid byte or a NUL is `LCR-ENCODING`; UTF-8 encoding of a text, for the sheet route | `LCR_API_Utf8_DecodeBytes`, `LCR_API_Utf8_EncodeText` | — |
| `LCR_API_Csv` | The CSV grammar of the input contract: records, `;` fields, `"` quoting, LF or CRLF; each record with its physical line, and the syntax problems of the reference validator | `LCR_API_Csv_ParseText` | — |
| `LCR_API_InputContract` | The checks of the input contract in its documented order: file, field, run and record findings, one finding per field; the number grammar without the Windows locale; the file digests, the run fingerprint and the reconciliation rows | `LCR_API_InputContract_ValidateInput`, `LCR_API_InputContract_CheckValue`, `LCR_API_InputContract_Fingerprint` | `LCR_API_Utf8`, `LCR_API_Csv`, `LCR_API_Contract`, `LCR_API_Sha256`, `LCR_API_Reconcile` |
| `LCR_API_Contract` | Generated from `data-contract.json` and `categories.json`: columns, allowed values, categories with their direction, level and collateral rule, exclusions, finding codes, and the SHA-256 of both files | Read-only accessors such as `LCR_API_Contract_LoadColumns` and `LCR_API_Contract_LoadCategories` | — |
| `LCR_API_Sha256` | SHA-256 in plain VBA, checked against the FIPS 180-4 test vectors | `LCR_API_Sha256_HashBytes` | — |
| `LCR_API_Reconcile` | The exact input totals of the contract, overall and by group, as decimal text summed digit by digit; groups in code-point order, as Python sorts them; the comparison of decimal numbers without the Windows locale | `LCR_API_Reconcile_ExactTotal`, `LCR_API_Reconcile_GroupTotals`, `LCR_API_Reconcile_CompareDecimal`, `LCR_API_Reconcile_CompareCodePoints` | — |
| `LCR_API_Parameters` | The registry of the parameter sets in the workbook and the selection of one by the run's profile and identifier: `CALC-PARAMETER-SET-PROFILE`, `CALC-PARAMETER-SET-INVALID`, `CALC-ILLUSTRATIVE` (#261) | `SelectParameterSet` | The generated set modules, `LCR_Core_Types` |
| `LCR_API_PS_<set>` | One generated module per parameter set, named after its identifier within VBA's 31-character limit, with the revision that #261 adds: every factor and limit with its source and locator, the status and the SHA-256 of the JSON it was generated from | Read-only accessors | — |

### Host

| Component | Responsibility | Public members | Depends on |
| --- | --- | --- | --- |
| `LCR_Excel_Commands` | The buttons **Run**, **Validate**, **Validate folder** and **Clear**, and their unattended forms for scripts and tests; until #257 they are in the prototype's `M_Main`, which validates and stops | `RunLCR`, `ValidateInputs`, `ValidateFolder`, `ClearOutputs`, `AutomationRunLCR`, `AutomationValidate`, `AutomationValidateFolder` | `LCR_API_Run`, the host components below |
| `LCR_Excel_State` | Capture and restore of the Excel settings an operation changes, on success and on failure, keeping the first error when the restore fails too | `CaptureExcelState`, `RestoreExcelState` | — |
| `LCR_Excel_Files` | The three files of a run folder read whole as bytes, a missing file reported as absent and an unreadable one as a host failure; the only module with file statements. The dialog that selects the folder comes with the commands | `LCR_Excel_Files_ReadRunFiles` | `LCR_API_Contract` for the file names |
| `LCR_Excel_Sheets` | The sheet route: the input sheets, laid out in the contract's columns, written out as the same UTF-8 CSV bytes, so that one validator serves both routes (#259), with the sheet and row of each record; numbers and dates written without the Windows locale; sheet lookup by name | `LCR_Excel_Sheets_SheetsToRunFiles`, `LCR_Excel_Sheets_CellText`, `LCR_Excel_Sheets_GetSheet` | `LCR_Excel_Layout`, `LCR_API_Utf8` |
| `LCR_Excel_Output` | Writing a complete result: status cells, figures, components, record lineage and diagnostics; clearing the outputs; never a partial write (PD-09, #263) | `WriteResult`, `ClearOutputArea` | `LCR_Excel_Layout`, `LCR_Core_Types` |
| `LCR_Excel_Layout` | The layout constants: sheet names, header rows, first rows and columns | Constants only | — |

The document modules (`ThisWorkbook`, `sh<Sheet>`) stay in `src/workbook/`
with the template, as the host's sheets.

### Public entry points

| Entry point | Arguments, all required | Returns |
| --- | --- | --- |
| `LCR_API_Run.ValidateRunLCR` | `Profile` (`EU` or `BASEL`), `ParameterSet` (its identifier), `SourceRegisterVersion` (the register version that names the source editions), `ReportingDate`, and the three files as bytes with their names | The validation: findings, reconciliation, file SHA-256 and fingerprint |
| `LCR_API_Run.CalculateRunLCR` | The same | One result: status, `illustrative`, lineage, figures, components, record lineage and diagnostics |

No argument is `Optional` and none has a default (PD-15). The API compares the
four identity arguments with `run.csv`; a difference rejects the run, because
the caller asked for a run other than the files describe. The diagnostic code
for that rejection is `CALC-RUN-IDENTITY` (#260). The host takes the
four values from the cells of the **Run** sheet, where the user enters them,
or from the arguments of the unattended commands; it never fills one in.

A `Type` argument is necessarily `ByRef` in VBA. The API and the core treat
every such argument as input and never change it, as the house style asks of
caller-owned data; a procedure documents the one `Type` it fills as its output.

## 🔀 Data flow of a run

1. **Host.** The user enters profile, parameter set, register version and
   reporting date on **Run** and selects the input folder, or fills the input
   sheets. `LCR_Excel_Files` reads `run.csv`, `assets.csv` and `flows.csv` as
   bytes, or `LCR_Excel_Sheets` writes the sheets out as the same CSV bytes.
   The host captures the Excel state and calls the API.
2. **API, input.** `LCR_API_Sha256` hashes each file and the fingerprint is
   computed in the documented order. `LCR_API_Utf8` and `LCR_API_Csv` decode
   and parse; `LCR_API_InputContract` checks; `LCR_API_Reconcile` totals. Any
   finding ends the run as `rejected` with `CALC-INPUT-REJECTED`.
3. **API, configuration.** The identity arguments are compared with `run.csv`.
   `LCR_API_Parameters` selects the set; a mismatch or an invalid set ends the
   run with its error diagnostic. An illustrative set adds `CALC-ILLUSTRATIVE`.
4. **Core.** `LCR_Core_EU_Calculation` receives the validated request and the
   selected factors and limits, and returns the result with its diagnostics.
5. **API, lineage.** The result receives the fingerprint, the contract and
   register versions, the parameter set with its SHA-256 and the code commit
   embedded at build time (#260). An error raised anywhere in steps 2 to 5
   becomes a `failed` result with `CALC-INTERNAL`.
6. **Host, output.** Only with the complete result in hand does the host clear
   the outputs and write the new ones; then it restores the Excel state. A
   host failure, such as a missing sheet or an unreadable file, is reported to
   the user as a host error, never as a result.

**Validate** stops after step 3 and writes the findings and the
reconciliation; it leaves no earlier figure looking current (#263).

## 🗃️ Data representation

The request and the result are `Type` records of parallel typed arrays, one
array per field, declared in `LCR_Core_Types`. I chose this on 2026-12-29 over
class modules with one object per record, because one million objects per file
cost far more memory and creation time than a few arrays, and because arrays
need no Excel to build or to test.

The input components do not build these records yet. `LCR_API_Csv`,
`LCR_API_Reconcile` and `LCR_API_InputContract` pass their results as
parallel arrays by reference, numbered from 1, with their counts, and declare
no `Type`. LibreOffice, which runs the unit suites in CI, cannot use a
`Public Type` declared in another module: the call fails with error 91, as I
found on 2026-12-30 under #259. I confirmed the `Type` records for the request
and the result on 2027-01-02, although only Excel can then test the code that
passes them between modules (#257).

| Record | Fields (VBA type) |
| --- | --- |
| Run | Each `run.csv` column as one scalar: `String` for identifiers and codes, `Long` for the register version, `Date` for the reporting date |
| Assets | `Count`; per record: `AssetId` (`String`), `CategoryIndex` (`Long`, into the generated category table), `MarketValue`, `OriginalCurrency` (`String`), `RequirementsMet` (`Boolean`), `SourceLine` (`Long`, for findings) |
| Flows | `Count`; per record: `FlowId`, `Direction` (`Long` enumeration), `CategoryIndex`, `Amount`, `OriginalCurrency`, `MaturityDate` (`Date`) with `HasMaturity` (`Boolean`), `CollateralIndex` (`Long`, 0 when blank), `NettingSetId`, `SourceLine`; contract version 2 adds its collateral columns (#275) |
| Result | Status, `illustrative` and lineage as scalars; the figures as named fields; components, record lineage and diagnostics as parallel arrays with their counts |

- **Amounts.** `MarketValue` and `Amount` stay the decimal text of the input.
  They are summed exactly by group, as `LCR_API_Reconcile` sums the totals of
  the reconciliation, and the figures that follow are VBA `Decimal`
  ([numerical policy](methodology/NUMERICS.md), #262).
- **Keys.** Identifiers are checked for duplicates with a `Collection`, whose
  keys compare case-insensitively as the contract asks; a duplicate key is
  caught on the one `Add` statement that raises it. No `Scripting.Dictionary`
  is used, so no COM object is needed.
- **Sizing.** The parser counts the records first and sizes each array once;
  no array grows record by record.

### Limits at 1,000,000 records

| Item | Estimate per file |
| --- | --- |
| A `Double`, `Date` or pointer array | 8 MB per field |
| A `Long` array | 4 MB per field |
| A `String` of 20 characters | about 50 bytes on top of its pointer |
| Assets, all fields | about 100 MB |
| Flows, all fields of version 1 | about 130 MB |
| The `Collection` of keys for the duplicate check | about 100 MB, released after validation |
| The raw bytes and the decoded text while one file is parsed | up to 64 MiB and 128 MiB, released after parsing |

A full run of two files at the limit therefore needs roughly 0.5 to 0.7 GB of
memory at its peak. That fits the 64-bit Excel of the supported host, and it is one
more reason why 32-bit Excel stays outside the target
([REPOSITORY_STRUCTURE.md](REPOSITORY_STRUCTURE.md#%EF%B8%8F-implementation-and-host-profile)).
An array index is a `Long`, so the element count is not the limit. These are
estimates: #259 measures a generated file of one million records and records
the time and the memory used.

A worksheet holds at most 1,048,576 rows. The input sheets fit the contract's
limit of one million records, but the record lineage of a run with two full
files does not fit one sheet. The result file `records.csv` holds all of it, and
the sheet shows the components only when the records do not fit
([result contract](methodology/PARAMETERS_AND_RESULTS.md#in-the-workbook)).

### File reading and hashing

UTF-8 decoding and SHA-256 are written in plain VBA, in the API, with no COM
object and no `Declare`; I chose this on 2026-12-29, so `tools/vba-exceptions.json`
gains no entry for them. The host only reads bytes. The price is speed: hashing
and decoding three files of 64 MiB in VBA may take from tens of seconds to a
few minutes, which #259 measures and records.

### Parameter sets in the workbook

A parameter set enters the workbook as a VBA module generated from its JSON
file by a repository tool, with the file's SHA-256 embedded; a gate of
`tools/check.py` fails when a module differs from what its JSON generates. I
chose this on 2026-12-29 over a JSON reader in the API: a set is then immutable
inside the workbook, as the parameter contract requires, and the workbook
needs no JSON parser. `LCR_API_Contract` is generated in the same way from
`data-contract.json` and `categories.json`, by `tools/build_contract_vba.py`
and checked by the `vba-contract-module` gate (#259); #261 writes the tool and
the gate for parameter sets.

## 🚦 Error categories

| Category | Detected by | Outcome |
| --- | --- | --- |
| Input rejected | `LCR_API_InputContract`, and the identity comparison | A `rejected` result with `CALC-INPUT-REJECTED` and every finding; no figure |
| Configuration | `LCR_API_Parameters` | A result with `CALC-PARAMETER-SET-PROFILE` or `CALC-PARAMETER-SET-INVALID`; no figure |
| Calculation condition | The core | A result with its error diagnostic, such as `CALC-ZERO-NET-OUTFLOWS`, or the negative adjusted amount of PD-13; no figure |
| Internal | Any error raised inside the API or the core | A `failed` result with `CALC-INTERNAL` and a sanitized description; no client data in the message |
| Host failure | The host: a missing sheet, an unreadable file, a failed restore | Reported to the user by the host, apart from any result; the earlier outputs are not left as current |

Which status each error diagnostic gives is decided by #263; the table above
does not change the [result contract](methodology/PARAMETERS_AND_RESULTS.md#-results).
The error numbers stay in the house range, `vbObjectError + 2048` to
`vbObjectError + 4095`, in three blocks: the core from 2048, the API from 2304
and the host from 2560. #257 fixes each number when it writes the code, before
any caller depends on it.

## 🧱 Layer gate

#257 implements this gate as `tools/check_vba_layers.py`, a gate of
`tools/check.py` with tool tests, using the lexer of the existing VBA checks so
that strings and comments are not read as code.

- **Scope.** Every `.bas` and `.cls` under `src/core/` and `src/api/`.
- **Excel objects.** None of these identifiers: `Application`, `Workbook`,
  `Workbooks`, `Worksheet`, `Worksheets`, `Sheets`, `Range`, `Cells`,
  `ThisWorkbook`, `ActiveWorkbook`, `ActiveSheet`, `ActiveCell`, `Selection`.
- **Files and environment.** None of the statements and functions `Open`,
  `Close`, `Get`, `Put`, `Input`, `Line Input`, `Print #`, `Write #`,
  `FreeFile`, `EOF`, `LOF`, `Seek`, `Loc`, `Kill`, `FileCopy`, `Name ... As`,
  `MkDir`, `RmDir`, `ChDir`, `ChDrive`, `Dir`, `FileLen`, `FileDateTime`,
  `GetAttr`, `SetAttr`, `Environ`, `Shell`, `SendKeys`, `AppActivate`,
  `DoEvents`, `MsgBox`, `InputBox`, `GetSetting`, `SaveSetting`,
  `DeleteSetting`, `GetAllSettings`, `Debug`.
- **Clock and randomness.** None of `Now`, `Time`, `Timer`, `Rnd`,
  `Randomize`, nor `Date` as a function or statement; `Date` as a type, after
  `As`, is allowed.
- **Direction.** No core module names an `LCR_API_*` or `LCR_Excel_*`
  component, or calls a public procedure defined in one; no API module names
  an `LCR_Excel_*` component or calls one of its public procedures. Public
  procedure names are unique across the project, as the house style asks, so a
  name identifies its component.
- **Module options.** Every core module declares `Option Private Module`.
- **Findings.** Each names the file, the line and the rule; the gate passes
  saying how many components it examined. As in the other checks, a variable
  or field named like a listed identifier, such as `Close` or `Input`, is
  reported: choose another name.

The gate is static: it does not see a construct reached through a variable,
an object or another project, the same limits that
[What the checks cannot prove](VBA_HOUSE_STYLE.md#what-the-checks-cannot-prove)
states. Its tests cover each rule, a use in a comment or a string that must
not be reported, and `As Date`.

## 🖥️ Workbook target for v0.3.0

| Sheet now | v0.3.0 | Register item |
| --- | --- | --- |
| Home, Readme | Kept; the buttons call `LCR_Excel_Commands` | — |
| Params | **Run**, done in #259: the fields of `run.csv`, entered by the user, and the categories of each profile; the input folder is chosen by **Validate folder** and never stored | PD-05, PD-15 |
| — | **Parameters**, added: read-only, the selected set's factors and limits with source and locator, its status and SHA-256; the editable catalogue factors and the FX table removed | PD-01, PD-06, PD-10 |
| HQLA, Outflows, Inflows | The input sheets in the columns of `assets.csv` and `flows.csv`, done in #259 (the sheet route); their user layout is #285 | PD-05 |
| Results | The result's status, `illustrative` flag, lineage and figures; no worksheet formula re-implementing Annex I or II | PD-07, PD-14 |
| LineCalc | **Lineage**: the components and the record lineage of #260 | PD-14 |
| Checks | **Diagnostics**: the findings and the diagnostics, with the contracts' codes; the input findings done in #259 | PD-12 |

The full layout, with every range and the checks that keep it, is the layout
contract of #282.

## 🗺️ From the prototype to the target

Every procedure of the prototype's five modules goes to one target component,
or is removed with the register item that removes it. Line numbers refer to
`e60d812`; the modules are unchanged since the audit commit `8bc6c96`.

### `M_Main`

| Procedure (line) | Target | Note |
| --- | --- | --- |
| `RunLCR` (106), `ValidateInputs` (120), `ClearOutputs` (135) | `LCR_Excel_Commands` | They pass the identity entered on **Run** (PD-15) |
| `AutomationRun` (158), `AutomationValidate` (176) | `LCR_Excel_Commands` | `AutomationRunLCR` and `AutomationValidate` take the folder, profile, parameter set, register version and reporting date as required arguments (PD-15) |
| `ExecuteOperation` (195) | `LCR_Excel_State`, `LCR_API_Run`, `LCR_Excel_Output` | The state capture and restore go to the host; the run order goes to the API; outputs are cleared only once the result is complete (PD-09) |
| `ResetState` (303) | Removed | No module state: the request and the result are passed as `Type` records |
| `LoadParams` (332), `ReadShare` (408) | Removed: `LCR_API_Parameters` and the generated set | The limits come from the parameter set, checked by its contract (PD-10); `WithholdIncomplete` is gone (PD-08) |
| `LoadCatalogue` (445) | Removed: `LCR_API_Contract` | The categories come from `categories.json` (PD-06, PD-10) |
| `LoadFx` (523) | Removed | PD-01 |
| `ParamValue` (573), `RowOfParam` (593), `ParamProblem` (605), `FindHeader` (1296) | Removed | No parameter or table is read from a sheet (PD-10) |
| `LoadLines` (625) | `LCR_Excel_Sheets`, `LCR_API_InputContract` | The sheets become CSV bytes; the contract validates them (PD-05) |
| `NewLine` (774) | `LCR_API_Csv` | Arrays sized once from the record count |
| `RowIsBlank` (833) | `LCR_API_InputContract` | A blank record is `LCR-BLANK-RECORD`; the sheet route stops at the last used row |
| `BuildScopes` (859) | Removed | One LCR in the reporting currency (PD-01) |
| `Aggregate` (902) | `LCR_Core_Inclusion`, `LCR_Core_Weighting`, `LCR_Core_EU_Calculation` | No conversion (PD-01), no cap classes (PD-02) |
| `WriteResults` (978) | `LCR_Excel_Output`; status rules to `LCR_Core_Status` | The result shape of #260 (PD-14); the worksheet formula check removed (PD-07); status rules of #263 (PD-08) |
| `WriteLineCalc` (1124) | `LCR_Excel_Output` | Writes the record lineage of the result; its own weighting (1163-1170) removed (PD-07) |
| `WriteChecks` (1179), `ClearOutputArea` (1208), `ClearBelow` (1230) | `LCR_Excel_Output` | PD-09 |
| `AddCheck` (1255) | `LCR_Core_Diagnostics`; findings in `LCR_API_InputContract` | The contracts' codes (PD-12) |
| `GetSheet` (1315) | `LCR_Excel_Sheets` | — |
| `HasKey` (1335) | `LCR_API_InputContract` | The duplicate-key check |
| `IsNumber` (1354) | `LCR_API_InputContract` | The contract's number grammar, without the Windows locale |

### `CORE_Engine`

| Procedure (line) | Target | Note |
| --- | --- | --- |
| `ExcessLiquidAssets` (52), `LiquidityBuffer` (109) | `LCR_Core_EU_Buffer` | Moved as they are (#257) |
| `NetLiquidityOutflow` (157) | `LCR_Core_EU_NetOutflow` | The A06 form; the higher-cap and exempt arguments removed (PD-02) |
| `CoverageRatio` (213) | `LCR_Core_Ratio` | — |
| `MinOf` (252), `MaxOf` (267) | Private helpers of the core modules that use them | — |
| `RequireNonNegative` (282), `RequireShare` (300) | `LCR_Core_Errors` | The guards raise the core's error numbers |

### `CORE_Config`

`CORE_Config` holds constants only.

| Constants (lines) | Target | Note |
| --- | --- | --- |
| Sheet names (48-54), Params layout (61-77), input layout (114-122), output layout (129-142) | `LCR_Excel_Layout` | Layout apart from the domain (PD-07); the Params, catalogue and FX layout removed (PD-01, PD-10) |
| Parameter codes `P_*` (82-90) | Removed | PD-10; `P_WITHHOLD` with PD-08 |
| Line types and levels `TYPE_*`, `LVL_*` (95-102) | `LCR_Core_Types` | Enumerations, taken from the categories |
| Cap classes `CAP_*` (104-106), `SCOPE_TOTAL` (108) | Removed | PD-02, PD-01 |
| Accumulator indexes `ACC_*` (148-162) | Removed | Named fields of the result |
| Severities `SEV_*` (167-169) | `LCR_Core_Types` | — |
| Diagnostic codes `D_*` (171-189) | Removed | The contracts' codes (PD-12) |
| Error numbers (196-199) | `LCR_Core_Errors` for `ERR_ENGINE_INPUT`; the host for the sheet, table and cleanup errors | — |
| `CHECK_TOLERANCE` (205) | Removed with the worksheet formula check | PD-07; the numerical policy has no tolerance (PD-13) |

### `LCR_Formulas`

| Procedure (line) | Target | Note |
| --- | --- | --- |
| `LCR_ExcessLiquidAssets` (49), `LCR_LiquidityBuffer` (81), `LCR_NetLiquidityOutflow` (121), `LCR_Ratio` (155) | Removed | Worksheet functions would be a second entry point to the arithmetic beside the API, with regulatory defaults on optional arguments (PD-07) and their own error-value mapping; the workbook shows the core's figures instead |

### `TEST_Engine`

| Procedure (line) | Target | Note |
| --- | --- | --- |
| `RunSelfTest` (51), `SelfTestReport` (66) | The harness (`BeginRun`, `EndRun`) | `tests/modules/` is retired by #257 |
| `CaseLevel1Only` (105), `CaseCap40` (111), `CaseCap15` (117), `CaseCap70` (123), `CaseIllustrativeEUR` (155) | `TEST_LCR_Core_EU_Buffer` in `tests/unit/` | — |
| `CaseUnwind` (129) | `TEST_LCR_Core_EU_Buffer` | Rewritten with #272 for the adjusted amounts of contract version 2 |
| `CaseInflowCaps` (136) | `TEST_LCR_Core_EU_NetOutflow` | Only the cap of Art. 33(1) (PD-02) |
| `CaseRatio` (146) | `TEST_LCR_Core_Ratio` | — |
| `CaseDomain` (165) | Each suite, with `AssertRaised` | — |
| `CaseResultsFormulaCheck` (185) | Removed | The worksheet check is removed (PD-07); the reconciliation of #260 is tested instead |
| `AssertBuffer` (206), `AssertNear` (232), `AssertTrue` (253) | The harness's assertions | No tolerance ([numerical policy](methodology/NUMERICS.md)) |

The hand-computed cases keep their role as unit tests; they are not
independent expected values (PD-11, #264).

## 🚫 What this design does not settle

- Exact signatures and error numbers: #257 and #259.
- The run statuses: #263. Result version 2 and its record lineage are in the
  [result contract](methodology/PARAMETERS_AND_RESULTS.md#-results) (#260).
- The input contract version 2 for the unwind: #275, from my decision on PD-04.
- The layout of each sheet: #282 and #285.

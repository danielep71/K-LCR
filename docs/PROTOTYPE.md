# 🧪 Prototype workbook

**EU LCR from line-level inputs · Source tracked · Not validated**

> [!IMPORTANT]
> **Prototype.** This workbook calculates an EU Liquidity Coverage Ratio, but
> nothing here validates it. Its figures are cross-checked against
> `tools/lcr_spec.py`, a model written for the prototype, which is **not** an
> independent oracle in the sense of the
> [validation plan](methodology/VALIDATION_PLAN.md). Its regulatory factors have
> **not** been checked against the stored source `SRC-02`. The repository's
> checks read its source and rebuild its template; they do not compile or run
> its VBA. A run in LibreOffice is a smoke test on a second host, not evidence
> for Excel. It is not for reporting or production use.

> [!NOTE]
> **Since #259 the calculation is stopped.** The input sheets now hold the
> columns of the [input contract](methodology/DATA_CONTRACT.md) and the
> workbook validates a run from its sheets or from a folder, with the findings,
> totals and fingerprint of the reference validator. **Run LCR** validates and
> then stops: the calculation comes back on the validated input with #257.
> The sections *What it does* and *Calculation as implemented* describe the
> prototype's calculation as it was; its code stays in `src/core/` until #257.

I brought it in for *v0.2.0 - Prototype setup*, whose purpose is a working
prototype to refine afterwards (#179). It is tracked as I wrote it, with the
corrections listed under *What changed on the way in*.

## What it does

The Liquidity Coverage Ratio compares the stock of high-quality liquid assets
with the net cash outflows of a 30-day stress:

```text
LCR = Liquidity buffer / Net liquidity outflow  >= 100%
```

The workbook reproduces that calculation from line-level inputs: one row per
liquid-asset holding, outflow line and inflow line, each assigned to a category
of a catalogue. The engine applies the haircut or rate of the category,
converts into the reporting currency, applies the Annex I composition caps and
the Annex II inflow caps, and writes the ratio in total and per currency with
the trail of every line.

## Sheets

| Sheet | Role |
| --- | --- |
| `Home` | What the workbook does, how to validate a run, links to every sheet |
| `Run` | The nine fields of `run.csv`, one per row (name in column C, value in E from row 6), then the EU and Basel categories of `categories.json` with a named range per profile and kind (`Cat_EU_Assets`, …) that the category lists of the input sheets use |
| `HQLA` | The columns of `assets.csv`, one row per holding |
| `Outflows`, `Inflows` | The columns of `flows.csv` but `direction`, which the sheet gives: one row per item |
| `Results` | The prototype's layout per scope; empty until #257 |
| `LineCalc` | The prototype's layout per line; empty until #257 |
| `Checks` | The outcome and fingerprint of the last validation, the SHA-256 of each file, every finding of the input contract with its sheet and row (or file and line for a folder), and the reconciliation totals |
| `README` | Conventions, the methodology of the prototype's calculation, scope and limitations |

Until #259 the sheets held the prototype's own layout: `Params` with the
reporting date and currency, caps, a catalogue of 61 categories and FX rates,
and input sheets with the prototype's codes, currencies and an unwind column
(PD-05). The template is now written from
[data-contract.json](methodology/data-contract.json),
[categories.json](methodology/categories.json) and the synthetic run
`tests/contract/eu-valid`, whose records it holds.

## Calculation as implemented

These are the rules as the prototype implements them, not a validated reading
of the regulation.

| Step | Rule | Reference given by the prototype |
| --- | --- | --- |
| Liquid assets | Market value × (1 − haircut), per level L1, L1 EHQCB, L2A, L2B | DR 2015/61 Art. 9 to 12 |
| Excess liquid assets | S − MIN(S, A1/0.30, (A1 + A1CB)/0.60, (A1 + A1CB + A2A)/0.85) on the adjusted amounts | Annex I para 4 |
| Liquidity buffer | L1 + L1CB + L2A + L2B − MIN(L1 + L1CB + L2A + L2B, excess), level 1 including EHQCB | Annex I para 2 |
| Outflows | Balance × outflow rate | Art. 22 to 31a |
| Net outflow | TO − MIN(FEI, TO) − MIN(IHC, 0.9 × MAX(TO − FEI, 0)) − MIN(IC, 0.75 × MAX(TO − FEI − IHC/0.9, 0)) | Annex II, Art. 33 |
| Ratio | Buffer / net outflow | Art. 4 |

A line with an error is excluded and listed on `Checks`; with
`WithholdIncomplete = TRUE` the ratio of every scope it belongs to is withheld
(status `INCOMPLETE`).

## Source layout

| Path | Holds |
| --- | --- |
| `src/core/` | `CORE_Config` (the constants `CORE_Engine` and `TEST_Engine` still use) and `CORE_Engine` (pure functions of the aggregation, unused by the commands since #259) |
| `src/modules/` | `LCR_Formulas`, the worksheet functions |
| `src/host/excel/` | `LCR_Excel_Layout` (sheet names, rows and columns), `LCR_Excel_Sheets` (the input sheets written out as the three files) and `LCR_Excel_Files` (a run folder read from disk) |
| `src/workbook/` | `M_Main` (the commands), the document modules `ThisWorkbook` and `sh<Sheet>`, and `LCR_Template.xlsx`, the macro-free template |
| `tests/modules/` | `TEST_Engine`, the self-test that the `Results` sheet runs; only the development workbook holds it |
| `tools/lcr_spec.py` | The Python model of the prototype's calculation: parameters, catalogue, demonstration inputs and `compute()`; `tools/test_lcr_spec.py` pins its figures |
| `tools/sheet_route.py` | The input sheets of a workbook written out as `run.csv`, `assets.csv` and `flows.csv`, as `LCR_Excel_Sheets` writes them: the second implementation that `run_lo_test.py` and `check_excel_run.py` compare the VBA with |
| `tools/check_source.py` | Extra checks of the VBA source (names, `Option Explicit`, `Option Private Module`, ASCII, 120 columns); run it on its own, and the `tool-tests` gate runs it on the repository (`tools/test_check_source.py`) |
| `tools/build_template.py` | Writes `LCR_Template.xlsx` from the input contract, the categories and `tests/contract/eu-valid` with `openpyxl` (through `tools/plain_openpyxl.py`, which selects its standard-library XML writer); `tools/test_build_template.py` rebuilds it and compares every part with the tracked file |
| `tools/build_xlsm.py` | Builds the macro-enabled workbook in LibreOffice from the template and the components that `tools/vba-projects.json` lists for the development workbook (or, with `--mode production`, the production one), into the ignored `test-results/` |
| `tools/run_lo_test.py` | Runs the workbook's commands in LibreOffice and compares `Checks` with `tools/check_contract.py` |
| `tools/vba-projects.json`, `tools/Sync-KLCR-VBA.ps1` | The components of the production and development workbooks, and the script that imports them into a workbook in Windows Excel (#14) |
| `tools/preview.py` | Renders each sheet of a workbook to PNG for a visual check; needs LibreOffice and `pdftoppm` |

The prototype keeps this layout until it is refactored, by my decision of
2026-11-13 recorded in [DECISIONS.md](DECISIONS.md). The names and layers of
the [VBA house style](VBA_HOUSE_STYLE.md) (`LCR_Core_*`, `src/api/`,
`src/host/excel/`, `tests/unit/`) are the target of that refactoring. The
neutral [test harness](methodology/TEST_HARNESS.md) in `tests/unit/` is separate
from `TEST_Engine`.

## Building the workbook by hand

The macro-enabled workbook is not tracked. To build one:

1. Copy `src/workbook/LCR_Template.xlsx` to a new file outside the checkout,
   or under the ignored `test-results/`.
2. Open it in desktop Excel, open the VBE (Alt+F11) and use File > Import File
   for every `.bas` that `tools/vba-projects.json` lists for the workbook you
   want: production, or development with the tests of `tests/`. Or let
   `tools/Sync-KLCR-VBA.ps1` do it
   ([INSTALLATION.md](../INSTALLATION.md#synchronizing-vba)).
3. The document modules (`ThisWorkbook`, `sh<Sheet>`) hold only
   `Option Explicit`: nothing needs to be copied into them.
4. Save as `.xlsm`. Fill `Run`, enter the rows on `HQLA`, `Outflows` and
   `Inflows`, press **Validate inputs**, then read `Checks`. **Validate
   folder** validates a folder of CSV files instead; **Run LCR** validates
   the sheets and stops until #257. **Self-test** on `Results` runs
   `TEST_Engine`. It works only in a development workbook: a production
   workbook does not hold `TEST_Engine`, so the button finds no macro there.

None of these steps has been run as part of this repository's checks. On
2026-12-11 the development workbook was built and its VBA compiled in Excel
(#15).

On 2027-01-02 I ran the prototype's own calculation in Excel, with
`tools/Run-KLCR-PrototypeRun.ps1`, at `8e6af0c`, the last commit that holds it:
Excel 16.0 (build 20625), 64-bit, on Windows 11 with a decimal comma (#255).

- On the demonstration data, and in the cases N1 and N2, the 18 figures of each
  scope equal `compute()` of `tools/lcr_spec.py`, with a largest difference of
  0.00000006; on the demonstration data the 46 rows of `LineCalc` do too. That
  is consistency with the prototype's own model, not validation.
- The self-test gave `PASS 22/22` before the run and `FAIL 3/25` after it. The
  three failures are the formula checks in column Z of `Results`: the template
  gives that column the Text format, so Excel keeps the formula as text and
  never computes it, while LibreOffice computes it. The figures do not depend
  on it, and #257 removes these worksheet formulas.
- The buttons of `Results` overlap: Excel places **Run LCR**, **Self-test** and
  **Clear outputs** in the same cell, D3. The macro assigned to each, run by
  name, started; no mouse click was tested. The template of
  `release/0.3.0` keeps them apart since #385.

The report of `tools/check_prototype_run.py` therefore ends with
`prototype-run: FAIL`, 11 findings, all from that text formula.

## Building and smoke-testing it in LibreOffice

The tools below need the hash-locked tool requirements (for `openpyxl`) and,
for the workbook, LibreOffice with its Python bridge (`uno`). LibreOffice is an
optional, untested host here: it runs the VBA in a compatibility mode, so a
pass is a smoke test of the logic, never evidence that the workbook compiles
or runs in Excel.

```sh
python tools/build_template.py     # src/workbook/LCR_Template.xlsx
python3 tools/build_xlsm.py        # test-results/K-LCR.xlsm, with LibreOffice's Python
python3 tools/run_lo_test.py       # runs the commands in LibreOffice and compares with check_contract.py
```

`build_template.py` writes the same bytes on every run: openpyxl's
standard-library XML writer even where lxml is installed, fixed entry dates and
no author or dates in the document properties. A rebuild therefore gives the
tracked template, which `tools/test_build_template.py` checks part by part.
`build_xlsm.py` and `run_lo_test.py` need LibreOffice, so the repository's
checks test only their parts that do not (`tools/test_build_xlsm.py`).

On 2026-11-13 I ran the three tools with LibreOffice 24.2.7.2 on Linux, first
for #180 and again for #194 with the development workbook of
`tools/vba-projects.json`, which also holds the neutral harness of
`tests/unit/`. Both runs passed all 24 expectations of `run_lo_test.py` with
no failure; the record of #180 first said 26, a miscount. The expectations
cover:

- the engine self-test before a run (22 of 22 checks) and after it (25 of 25);
- the 16 values of each scope against `compute()`, its formula check and its
  status;
- the 46 lines of `LineCalc`;
- rejected lines, validation only and a stopped run.

The script now prints the number of expectations with its verdict. This is a
record of those runs, not a check that the repository repeats.

For #259 I rewrote `run_lo_test.py` for the input sheets. On 2027-01-02 it
passed all 70 expectations with LibreOffice 24.2.7.2 on Linux, with the
development workbook of that branch:

- 18 cell values written as `tools/sheet_route.py` writes them, numbers with a
  point and no exponent whatever the locale (1/3 is left out: LibreOffice's
  `Str$` gives 14 significant digits of it where Excel's gives 15);
- the engine self-test (22 of 22 checks);
- **Validate inputs** on the template: accepted, with the fingerprint, file
  digests and reconciliation totals that `check_contract.py` gives for the same
  sheets;
- four injected errors, on `Run`, `HQLA` and `Outflows`: the reference's
  findings, each placed on its sheet, row and column;
- **Run LCR**: it validates, stops and leaves `Results` and `LineCalc` empty;
- an amount of 1250.123456 in a cell with a currency format: accepted with
  every digit;
- **Validate inputs** with the header row of `Inflows` cleared: the outcome of
  the reference, with no record from that sheet;
- **Validate folder** on `eu-valid`, `invalid-fields` and `missing-file`: the
  findings of the reference, placed by file and physical line.

LibreOffice runs `Range.End` through the document's window, which a hidden
document does not have, so the workbook bounds the rows with `UsedRange`.

On the same day I ran the Excel evidence of
[INSTALLATION.md](../INSTALLATION.md#host-matrix) at commit `bc725d5`: in
Excel, with a decimal comma, the template's sheets gave the same files,
fingerprint and totals as the reference. That run calls the sheet writer and
the validator, not the commands of `M_Main`, so I then called
`AutomationValidate`, `AutomationRun` and `AutomationValidateFolder` in the
same workbook ([record](https://github.com/danielep71/K-LCR/issues/259#issuecomment-8305631529)):
each gave the outcome and the fingerprint or number of findings of the
reference. An amount of 1250.123456 in the format `#,##0.00 €`, which Excel
returns as a currency value, kept every digit. **Clear outputs** and the
**Validate folder** dialog have not been run in Excel.

## Differences from the repository's decisions

The prototype is wider and simpler than the contracts of
[methodology/](methodology/README.md). I audited it against my decisions A01
to A09 ([APPLICABILITY.md](methodology/APPLICABILITY.md)), B001 to B007
([DECISIONS.md](DECISIONS.md)) and the contracts of #10 and #11 (#254). The
register below is the result: each difference with its evidence, the approved
position, one disposition and the issue that carries it out. No later issue
builds on a prototype behaviour that the register marks for removal or
change.

I read every row at commit `8bc6c96` of `release/0.3.0`. The audited files
(`src/`, `tests/modules/`, `tools/lcr_spec.py`, `tools/build_template.py`,
`docs/methodology/`) are the same as at `e6c6ed4`, which #254 was written
against, and at the tag `v0.2.0` (`743efbe`), so the register also describes
the prototype of v0.2.0. Line numbers refer to `8bc6c96`. This audit changes no code, contract or
decision.

The dispositions are:

- **Conform**: change the prototype so that it follows the contract.
- **Remove**: delete the behaviour; the approved position has no place for it.
- **Decide**: the contracts do not settle it; I record my decision before the
  planned issue implements anything. The options are under
  [Decisions I need to take](#decisions-i-need-to-take).

### Register

| ID | Commit | Prototype (file:line) | Approved position | Disposition | Planned issue |
| --- | --- | --- | --- | --- | --- |
| PD-01 | `8bc6c96` | An FX table and conversion, and one LCR per currency plus `TOTAL`: `src/workbook/M_Main.bas:76-80, 523-566, 715-720, 859-901, 936`; `tools/lcr_spec.py:33, 114-115` | A02 (`APPLICABILITY.md:90`); `DATA_CONTRACT.md:54, 78, 211`: amounts arrive converted, and there is one LCR, in the reporting currency | Remove the FX table, the conversion and the per-currency scopes; keep the original currency as data | #259; #256 for the layout |
| PD-02 | `8bc6c96` | Cap classes 75, 90 and `EXEMPT`: `src/core/CORE_Config.bas:104-106`; `M_Main.bas:381, 958-966`; `src/core/CORE_Engine.bas:157-206`; `lcr_spec.py:39, 110-111`; the demonstration inflow `I007` is `IN_EXEMPT` (`lcr_spec.py:171`) | A06 (`APPLICABILITY.md:94`): only Art. 33(1) applies; the EU limits of `parameter-result-contract.json:31-37` hold `INFLOW-CAP` only | Remove the 90 and `EXEMPT` classes, `InflowCapHigher` and `I007`; one capped inflow class | #259; #279 for the cap |
| PD-03 | `8bc6c96` | An unwind adjustment typed per holding: `CORE_Config.bas:120`; `M_Main.bas:740-756, 940`; `lcr_spec.py:123, 135` | Art. 17(2) and Annex I para 3: the adjusted amounts follow from unwinding the secured transactions and collateral swaps that mature within 30 days; `assets.csv` has no such field (`DATA_CONTRACT.md:83-91`) | Remove the typed field; derive the unwind from the transactions once PD-04 is decided | #272, after PD-04 |
| PD-04 | `8bc6c96` | Contract version 1 cannot derive the unwind either: `flows.csv` (`DATA_CONTRACT.md:93-104`) has the cash amount and one `collateral_category`, no collateral market value, no link to `assets.csv`, one field for the two legs of `EU-O-COLL-SWAP` and `EU-I-COLL-SWAP`, and `maturity_date` is required for inflows only | A contract change, which needs my decision | Decide; decided on 2026-12-29: input contract version 2 ([DECISIONS.md](DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment)) | #256 decided; #275 drafts and implements version 2 |
| PD-05 | `8bc6c96` | Lines read from sheet ranges (`CORE_Config.bas:113-121`; `M_Main.bas:625-772`); no `profile`, `parameter_set`, `perimeter_type`, `requirements_met`, `maturity_date`, `collateral_category` or `netting_set_id` | The three CSV files of `DATA_CONTRACT.md` (`run.csv`, `assets.csv`, `flows.csv`); A01 needs the perimeter type; REQ-02, REQ-07 and REQ-14 are untestable without these fields | Conform: read the three files through the input contract | #259; #268 for the maturity rules, #269 for `requirements_met` |
| PD-06 | `8bc6c96` | 13 asset, 33 outflow and 15 inflow categories with their own codes (`lcr_spec.py:48-112`), against 24, 65 and 28 EU categories and 15 exclusions in `categories.json`. Ten are excluded categories: `L2B_ABS_25`, `L2B_ABS_35`, `L2B_RCLF`, `OUT_RET_STABLE_3`, `OUT_SEC_L2B_25`, `OUT_SEC_L2B_35`, `IN_SEC_L2B_25`, `IN_SEC_L2B_35`, `IN_HIGHER_CAP`, `IN_EXEMPT` (`lcr_spec.py:56-57, 61, 64, 77, 79, 102, 104, 110-111`). No category for Art. 12(1)(f) (#148). 40 EU categories with a treatment other than an exclusion have no prototype code | A03, A06 and A08; [categories.json](methodology/categories.json) | Conform: use the codes of `categories.json` as in the [code map](#code-map), and split the codes that cover several EU categories; remove the ten excluded categories | #259; #270, #271 and #273 to #278 add the missing categories |
| PD-07 | `8bc6c96` | Validation, FX and factor weighting and the status rules sit in the macro module (`M_Main.bas:332-772, 902-971, 1034-1047`), and the weighting is repeated at `1163-1170`; worksheet formulas re-implement Annex I and II (`1095-1101`); layout constants are mixed with domain constants (`CORE_Config.bas:44-143`); regulatory defaults sit on optional arguments (`src/modules/LCR_Formulas.bas:54-56, 126-127`) | Host -> API -> Core (`REPOSITORY_STRUCTURE.md:79-107`); no hidden defaults (`VBA_HOUSE_STYLE.md:32`) | Conform | #256 and #257; #258 for the style |
| PD-08 | `8bc6c96` | A ratio with status `PARTIAL` when `WithholdIncomplete` is FALSE (`M_Main.bas:1034-1047`; editable, `lcr_spec.py:40`); a zero net outflow is a warning, `LCR-S002` (`M_Main.bas:1041-1044`) | Any finding rejects the whole run (`DATA_CONTRACT.md:161-162`); a zero net outflow fails it with `CALC-ZERO-NET-OUTFLOWS` (`parameter-result-contract.json:76`; PC-02, `VALIDATION_PLAN.md:31`) | Conform; remove `WithholdIncomplete` | #263 |
| PD-09 | `8bc6c96` | `LoadParams` and `LoadLines` (`M_Main.bas:240-244`) run before `ClearOutputArea` (`248`): an unexpected error there leaves the earlier outputs. An unexpected error after it (`250-253`) leaves `Results` partly written and the previous run's `Checks`, because the handler (`295-299`) skips `WriteChecks` (`265`). `ValidateInputs` leaves `Results` unchanged (`124`) | Earlier outputs are never left as if current (`PARAMETERS_AND_RESULTS.md:80`) | Conform | #263 |
| PD-10 | `8bc6c96` | Factors and limits have no source-register ID and no parameter-set identity (`lcr_spec.py:31-112`); five factors are editable (`lcr_spec.py:66-67, 94, 110-111`) | Parameter sets (`PARAMETERS_AND_RESULTS.md:16-64`) | Conform: one versioned parameter set, with a source for each value and no editable regulatory factor | #261; #267 for the sourced values |
| PD-11 | `8bc6c96` | Figures checked only against `compute()` (`lcr_spec.py:11-13, 195-231`) and the hand cases of `tests/modules/TEST_Engine.bas` | Expected values come from outside the code under test (`VALIDATION_PLAN.md:14-20`) | Conform: register published or independent references | #264; #294 qualifies them |
| PD-12 | `8bc6c96` | Own diagnostic codes `LCR-P`, `LCR-L`, `LCR-S` and `LCR-R` (`CORE_Config.bas:170-189`) | The codes of `data-contract.json` and `parameter-result-contract.json`; for example `LCR-S002` becomes `CALC-ZERO-NET-OUTFLOWS` and `LCR-S004` becomes `CALC-BELOW-MINIMUM` | Conform | #259 for input codes; #260 for result codes |
| PD-13 | `8bc6c96` | Adjusted amounts floored at zero with a warning (`M_Main.bas:1015-1024`; `lcr_spec.py:223`); a formula-check tolerance of 0.01 (`CORE_Config.bas:205`; `M_Main.bas:1102-1104`) | No source or decision recorded | Decide; the floor decided on 2026-12-29: a negative adjusted amount is an error ([DECISIONS.md](DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment)) | #272 for the floor; #262 for the tolerance: none, decided on 2027-01-02 ([NUMERICS.md](methodology/NUMERICS.md)) |
| PD-14 | `8bc6c96` | `Results` has one row per currency and `TOTAL`, with held and adjusted amounts, the ratio, the surplus and a status text (`M_Main.bas:978-1121`, columns at `1056-1083`); no result status, no `illustrative` flag, no lineage and no per-category components | The result of `PARAMETERS_AND_RESULTS.md:66-80`: `status`, `illustrative`, `lineage`, `figures`, `components` and `diagnostics` | Conform | #260; #263 for the status |
| PD-15 | `8bc6c96` | The entry points `RunLCR`, `ValidateInputs`, `AutomationRun` and `AutomationValidate` (`M_Main.bas:106, 120, 158, 176`) take no profile and no parameter-set version | No generic entry point without profile and version (`VBA_HOUSE_STYLE.md:32`); the public VBA API of B004 | Conform | #257; #261 for the version |

Carried out since the audit, without changing the register above, which stays
a record of `8bc6c96`: #259 removed the FX table from the workbook and keeps
`original_currency` as data (PD-01, the per-currency scopes go with the
calculation in #257), made the input sheets the three files of the input
contract (PD-05) and reports the input codes of `data-contract.json` on
`Checks` (PD-12, input codes).

PD-14 and PD-15 are new; I found them during the audit. The rest were listed
in #254 and I confirmed each of them at `8bc6c96`. The formulas of Annex I
para 4 and Annex II in `lcr_spec.py:178-192`, in `CORE_Engine.bas:52-206` and
in the worksheet check (`M_Main.bas:1095-1101`) match
the stored text of `SRC-02`, so they are not in the register. Whether the
factors are right is PD-10 and PD-11.

Not in the register, because they contradict nothing:

- **Profiles.** Only the EU profile is implemented. The Basel profile is
  later work (B001; v0.7.0).
- **Sequencing.** The prototype implements formulas before their contracts are
  resolved, which the follow-on backlog of [DECISIONS.md](DECISIONS.md)
  otherwise rules out; I made that exception for the prototype on 2026-11-13.

### Code map

Each of the 61 prototype categories, with the EU code or codes of
[categories.json](methodology/categories.json) it becomes, or the exclusion and
decision that remove it. The map is by locator and description; the factors
are PD-10. Where one prototype code covers several EU categories, the input
has to say which one applies.

| Prototype code | Its reference | EU code or exclusion | Note |
| --- | --- | --- | --- |
| `L1_CASH` | Art. 10(1)(a) | `EU-A-L1-COINS-BANKNOTES` |  |
| `L1_CB_RESERVES` | Art. 10(1)(b) | `EU-A-L1-CB-RESERVES`, `EU-A-L1-CB-TC-LOWERCQS-RES` | Split by the central bank's credit quality step |
| `L1_SOV` | Art. 10(1)(c)-(e), (g) | `EU-A-L1-CB-ECB-MS`, `EU-A-L1-CB-TC-TOPCQS`, `EU-A-L1-CG-MS`, `EU-A-L1-CG-TC-TOPCQS`, `EU-A-L1-RGLA-MS`, `EU-A-L1-RGLA-TC`, `EU-A-L1-PSE`, `EU-A-L1-CGCB-TC-LOWERCQS`, `EU-A-L1-PUBLIC-CI`, `EU-A-L1-PROMO-LENDER`, `EU-A-L1-MDB-IO` | Split by issuer or guarantor |
| `L1_EHQCB` | Art. 10(1)(f), 10(2) | `EU-A-L1-EHQ-COVERED-BOND` |  |
| `L2A_SOV` | Art. 11(1)(a)-(b) | `EU-A-L2A-RGLA-PSE-MS`, `EU-A-L2A-SOV-PSE-TC` | Split by Member State or third country |
| `L2A_CB` | Art. 11(1)(c)-(d) | `EU-A-L2A-HQ-COVERED-BOND`, `EU-A-L2A-TC-COVERED-BOND` | Split by issuer's country |
| `L2A_CORP` | Art. 11(1)(e) | `EU-A-L2A-CORP-DEBT` |  |
| `L2B_ABS_25` | Art. 13(2)(g)(i), (ii), (iv); 13(14) | Excluded: `EU-A-L2B-SECURITISATION` (A03, Art. 12(1)(a); Art. 13) | A03: removed |
| `L2B_ABS_35` | Art. 13(2)(g)(iii), (v); 13(14) | Excluded: `EU-A-L2B-SECURITISATION` (A03, Art. 12(1)(a); Art. 13) | A03: removed |
| `L2B_CB` | Art. 12(1)(e) | `EU-A-L2B-COVERED-BOND` |  |
| `L2B_CORP` | Art. 12(1)(b) | `EU-A-L2B-CORP-DEBT` |  |
| `L2B_EQUITY` | Art. 12(1)(c) | `EU-A-L2B-SHARES` |  |
| `L2B_RCLF` | Art. 12(1)(d), 14 | Excluded: `EU-A-RCLF` (A03, Art. 12(1)(d); Art. 14) | A03: removed |
| `OUT_RET_STABLE` | Art. 24(1) | `EU-O-RETAIL-STABLE` |  |
| `OUT_RET_STABLE_3` | Art. 24(4) | Excluded: `EU-O-RETAIL-STABLE-DGS-REDUCED` (A06, Art. 24(4)) | A06 (#172): removed |
| `OUT_RET_OTHER` | Art. 25(1) | `EU-O-RETAIL-OTHER` |  |
| `OUT_RET_HIGH1` | Art. 25(3)(a) | `EU-O-RETAIL-HIGHER-RISK-BAND-A` | Its rate is editable in the prototype (PD-10) |
| `OUT_RET_HIGH2` | Art. 25(3)(b) | `EU-O-RETAIL-HIGHER-RISK-BAND-B` | Its rate is editable in the prototype (PD-10) |
| `OUT_OPER_DGS` | Art. 27(2) | `EU-O-OPDEP-SERVICES-DGS` |  |
| `OUT_OPER` | Art. 27(1) | `EU-O-OPDEP-SERVICES`, `EU-O-OPDEP-IPS-COOP`, `EU-O-OPDEP-OTHER-RELATIONSHIP`, `EU-O-OPDEP-NETWORK-CLEARING` | Split by the points of Art. 27(1) |
| `OUT_NONOP_DGS` | Art. 28(1) | `EU-O-NONOP-DEP-NFC-DGS` |  |
| `OUT_NONOP` | Art. 28(1) | `EU-O-NONOP-DEP-NFC` |  |
| `OUT_FIN` | Art. 31a(1) | `EU-O-OTHER-LIABILITIES` | By its locator, Art. 31a(1); same code as `OUT_OTHER` |
| `OUT_OWN_DEBT` | Art. 28(6) | `EU-O-OWN-DEBT-SECURITIES` |  |
| `OUT_SEC_L1` | Art. 28(3)(a) | `EU-O-SFT-COLL-L1-EXCL-EHQCB` |  |
| `OUT_SEC_EHQCB` | Art. 28(3)(b) | `EU-O-SFT-COLL-L1-EHQCB` |  |
| `OUT_SEC_L2A` | Art. 28(3)(c) | `EU-O-SFT-COLL-L2A` |  |
| `OUT_SEC_L2B_25` | Art. 28(3)(d) | Excluded: `EU-O-SFT-COLL-L2B-SEC-A` (A03, Art. 28(3)(d)) | A03: collateral of Art. 13, removed |
| `OUT_SEC_L2B_30` | Art. 28(3)(e) | `EU-O-SFT-COLL-L2B-COVERED-BOND` |  |
| `OUT_SEC_L2B_35` | Art. 28(3)(f) | Excluded: `EU-O-SFT-COLL-L2B-SEC-B` (A03, Art. 28(3)(f)) | A03: collateral of Art. 13, removed |
| `OUT_SEC_L2B_50` | Art. 28(3)(g) | `EU-O-SFT-COLL-L2B-OTHER` |  |
| `OUT_SEC_OTHER` | Art. 28(3)(i) | `EU-O-SFT-COLL-NON-LIQUID` |  |
| `OUT_COLL_NONL1` | Art. 30(1) | `EU-O-DERIV-COLL-POSTED-NONL1` |  |
| `OUT_DOWNGRADE` | Art. 30(2) | `EU-O-DOWNGRADE-TRIGGER` |  |
| `OUT_HLBA` | Art. 30(3) | `EU-O-DERIV-MKT-VALUATION` |  |
| `OUT_DER_NET` | Art. 30(4) | `EU-O-DERIV-NET-OUTFLOW` |  |
| `OUT_SHORT` | Art. 30(5) | `EU-O-SHORT-UNSECURED-BORROW`, `EU-O-SHORT-SECURED-SFT` | Split by how the short is covered |
| `OUT_EXCESS_COLL` | Art. 30(6) | `EU-O-EXCESS-COLL-CALLABLE`, `EU-O-COLL-DUE-TO-POST`, `EU-O-COLL-SUBSTITUTION` | Split by the points of Art. 30(6) |
| `OUT_FAC_RET` | Art. 31(3) | `EU-O-FAC-RETAIL` |  |
| `OUT_FAC_NFC_CR` | Art. 31(4) | `EU-O-FAC-CREDIT-NONFIN` |  |
| `OUT_FAC_NFC_LIQ` | Art. 31(5) | `EU-O-FAC-LIQ-NONFIN` |  |
| `OUT_FAC_CI` | Art. 31(8)(a) | `EU-O-FAC-CI-REGULATED-FI` | Same code as `OUT_FAC_OFI_CR` |
| `OUT_FAC_OFI_CR` | Art. 31(8)(a) | `EU-O-FAC-CI-REGULATED-FI` | Same code as `OUT_FAC_CI` |
| `OUT_FAC_OTHER` | Art. 31(8)(b)-(c) | `EU-O-FAC-SSPE-OTHER`, `EU-O-FAC-FIN-OTHER` | Split by Art. 31(8)(b) and (c) |
| `OUT_TRADE_FIN` | Art. 23 | `EU-O-ADD-TRADE-FINANCE-OBS` | Its rate is editable in the prototype (PD-10) |
| `OUT_OTHER` | Art. 31a(1) | `EU-O-OTHER-LIABILITIES` |  |
| `IN_NFC` | Art. 32(3)(a) | `EU-I-NONFIN-CUST` |  |
| `IN_FIN` | Art. 32(2)(a) | `EU-I-CB-FIN-CUST` |  |
| `IN_SEC_L1` | Art. 32(3)(b)(i) | `EU-I-SFT-COLL-L1-EXCL-EHQCB` |  |
| `IN_SEC_EHQCB` | Art. 32(3)(b)(ii) | `EU-I-SFT-COLL-L1-EHQCB` |  |
| `IN_SEC_L2A` | Art. 32(3)(b)(iii) | `EU-I-SFT-COLL-L2A` |  |
| `IN_SEC_L2B_25` | Art. 32(3)(b)(iv) | Excluded: `EU-I-SFT-COLL-L2B-SEC-A` (A03, Art. 32(3)(b)(iv)) | A03: collateral of Art. 13, removed |
| `IN_SEC_L2B_30` | Art. 32(3)(b)(v) | `EU-I-SFT-COLL-L2B-COVERED-BOND` |  |
| `IN_SEC_L2B_35` | Art. 32(3)(b)(vi) | Excluded: `EU-I-SFT-COLL-L2B-SEC-B` (A03, Art. 32(3)(b)(vi)) | A03: collateral of Art. 13, removed |
| `IN_SEC_L2B_50` | Art. 32(3)(b)(vii) | `EU-I-SFT-COLL-L2B-OTHER` |  |
| `IN_SEC_OTHER` | Art. 32(3)(b)(ix) | `EU-I-SFT-COLL-NON-LIQUID` |  |
| `IN_MARGIN` | Art. 32(3)(c) | `EU-I-MARGIN-LOAN-NON-LIQUID` |  |
| `IN_OPER` | Art. 32(3)(d) | `EU-I-OPDEP-SYMMETRIC`, `EU-I-OPDEP-FALLBACK` | The prototype's 5 % is the fallback rate |
| `IN_DER_NET` | Art. 32(5) | `EU-I-DERIV-NET-INFLOW` |  |
| `IN_HIGHER_CAP` | Art. 33(4) | Excluded, no code | A06: Art. 33(4) has no input representation, so `categories.json` has no code for it; removed |
| `IN_EXEMPT` | Art. 33(2)-(3) | Excluded, no code | A06: Art. 33(2) and (3) have no input representation, so `categories.json` has no code for it; removed |

These 40 EU categories have no prototype code. Each has a treatment other than
an exclusion, so the contracts cover it (A08) and a v0.4.0 issue implements it:

- Assets (1): `EU-A-L2B-NON-INTEREST-BEARING`.
- Outflows (29): `EU-O-ADD-OFF-BS-CONTINGENT`, `EU-O-ADD-UNDRAWN-WHOLESALE-LOAN`, `EU-O-ADD-MORTGAGE-UNDRAWN`, `EU-O-ADD-CREDIT-CARDS`, `EU-O-ADD-OVERDRAFTS`, `EU-O-ADD-PLANNED-LOAN-RENEWAL`, `EU-O-ADD-DERIV-PAYABLES-OTHER`, `EU-O-ADD-OTHER-PRODUCTS`, `EU-O-RETAIL-CANCELLED-PAYOUT`, `EU-O-RETAIL-TC-HIGHER`, `EU-O-CENTRAL-INST-LIQ-DEP`, `EU-O-CORRESP-PRIME-BROKER-DEP`, `EU-O-OPERATING-EXPENSES`, `EU-O-SFT-DOMESTIC-CB`, `EU-O-SFT-ELIGIBLE-CPTY`, `EU-O-COLL-SWAP`, `EU-O-COLL-SWAP-DOMESTIC-CB`, `EU-O-COLL-SWAP-ELIGIBLE-CPTY`, `EU-O-UNSECURED-ASSET-BORROW`, `EU-O-DERIV-COLL-POSTED-EHQCB`, `EU-O-OWN-STRUCT-FIN-MATURING`, `EU-O-ABCP-CONDUIT-SIV`, `EU-O-PB-INTERNAL-MATCH`, `EU-O-FAC-LIQ-PIC`, `EU-O-FAC-LIQ-SSPE-NONSEC`, `EU-O-FAC-CENTRAL-INST-MEMBER`, `EU-O-FAC-PROMO-LENDER`, `EU-O-FAC-PROMO-PASS-THROUGH`, `EU-O-NONFIN-FUNDING-COMMIT-EXCESS`.
- Inflows (10): `EU-I-TRADE-FINANCE`, `EU-I-SECURITIES-MATURING`, `EU-I-MAJOR-INDEX-EQUITY`, `EU-I-OTHER-CONTRACTUAL`, `EU-I-PROMO-INTERMEDIARY`, `EU-I-COLL-SWAP`, `EU-I-OWN-OR-SSPE-SECURITIES`, `EU-I-OPEN-MATURITY-LOANS`, `EU-I-PROMO-PASS-THROUGH-FAC`, `EU-I-SEGREGATED-RELEASE`.

### Decisions I need to take

These two rows had no approved position. I listed the options; on
2026-12-29 I took the decisions under #256 that are recorded in
[DECISIONS.md](DECISIONS.md#-decisions-of-v030---architecture-and-regulatory-alignment).
The options stay below as the record of what I chose from; I took
the one on the tolerance of PD-13 on 2027-01-02, under #262.

**PD-04, the input for the unwind and for collateral swaps.** The questions
for #256 and #259:

1. *How does an input give what the unwind returns?* Annex I para 3 needs,
   for each secured transaction and collateral swap maturing within 30 days,
   the liquid asset given or received and its value after haircut. Options:
   (a) a `collateral_market_value` column in `flows.csv`; (b) a link from the
   flow to the holding in `assets.csv` that serves as its collateral; (c) a
   separate file of transactions.
2. *How does a collateral swap give its two legs?* Options: (a) two collateral
   fields on one row, the asset lent and the asset borrowed; (b) two rows that
   share a transaction identifier.
3. *Which outflows need a maturity date?* The unwind covers only transactions
   maturing within 30 days, but `maturity_date` is required for inflows only.
   Options: (a) require it for secured funding and collateral swaps; (b)
   require it for every outflow that has a contractual maturity.
4. *How is the change versioned?* Options: (a) input contract version 2, which
   rejects version 1 files; (b) optional columns in version 1, with a finding
   when a secured item lacks them.

*Decided on 2026-12-29:* 1 (a), with a flag for collateral received that sits
in the stock; 2 (a); 3 (a), which also covers secured lending, an inflow
that already needs the date; 4 (a).

**PD-13, the zero floor and the check tolerance.**

- *Floor.* Options: (a) keep the floor at zero, recorded as my interpretation
  of Annex I para 3, with a warning diagnostic; (b) reject the run with an
  error diagnostic when an adjusted amount is negative; (c) use the negative
  amount in the Annex I formula as it is. *Decided on 2026-12-29:* (b).
- *Tolerance.* Options: (a) no tolerance: figures and components are decimal
  strings and reconcile exactly, as the result contract asks; (b) a fixed
  absolute tolerance in the reporting currency, recorded with its reason in
  the precision policy; (c) a relative tolerance, recorded the same way.
  *Decided on 2027-01-02:* (a), on the exact figures before they are rounded
  ([NUMERICS.md](methodology/NUMERICS.md)).

## Limitations stated by the prototype

- The user classifies each line; eligibility (Art. 7, 8 and 10 to 16) is not
  tested.
- Not modelled: CIU look-through (Art. 15), collateral swaps (Art. 28(4)),
  group and institutional protection scheme treatments beyond the exempt and
  90 % inflow classes, alternative liquidity approaches (Art. 19), and the
  thresholds of a significant currency.
- Per-currency figures apply the same formulas to the lines of one currency.

## What changed on the way in

- `tools/lcr_spec.py` gained type annotations and a function in place of an
  assigned `lambda`, so that it passes Ruff and strict mypy; its output is the
  same as before, line for line.
- `tools/check_source.py` and `tools/preview.py` are wrapped in a `main()`
  function, so that importing them runs nothing; their checks and output are
  unchanged.
- The template's `docProps/core.xml` had `creator` set to `openpyxl`; I cleared
  it, as the `binaries` gate requires.
- With #180 the build tools came in, typed for strict mypy, and I rebuilt the
  template with them. The rebuilt parts equal the earlier ones after XML
  canonicalization, except `docProps/core.xml`, which no longer holds the
  creation and modification dates. The builder now also removes the theme
  scheme from the default font whatever spacing the XML writer uses, writes
  conditional formats through a typed helper equivalent to openpyxl's
  `FormulaRule`, and drops the reference to another workbook from its
  docstring.
- `build_xlsm.py` and `run_lo_test.py` write under `test-results/` instead of
  `dist/`, use a temporary LibreOffice profile and scratch folder that are
  removed afterwards. Since #194 `build_xlsm.py` takes its components from
  `tools/vba-projects.json`, like the synchronization script: the development
  workbook by default, with the tests of `tests/modules/` and the neutral
  harness of `tests/unit/`.

## Not tracked yet

- **The macro-enabled workbook.** The copy I made carries a Microsoft
  sensitivity label with an organization identifier and a directory-style
  author name in its properties, and a generated workbook is not source. Build
  one by hand or with `build_xlsm.py` as above.

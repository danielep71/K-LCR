# 🧭 Architecture decisions and follow-on backlog

[![Stack: Excel VBA](https://img.shields.io/badge/Stack-Excel_VBA-217346?style=flat-square)](#-my-accepted-decisions--2026-10-28)
[![Profiles: EU + Basel planned](https://img.shields.io/badge/Profiles-EU_%2B_Basel_planned-1f3a5f?style=flat-square)](#-my-accepted-decisions--2026-10-28)

## ✅ My accepted decisions — 2026-10-28

I made these decisions on 2026-10-28 while implementing issue #3.

| ID | Decision | Consequence |
| --- | --- | --- |
| D001 | Excel/VBA | VBA core with a separate Excel adapter; existing Python/Node remain developer tooling. |
| D002 | EU and Basel profiles | Explicit, independently versioned profiles and source mappings; no implicit fallback between them. |
| D003 | Reference and independent validation | Prioritize traceable calculations, synthetic examples, independent oracles and diagnostics; no operational certification claim. |

The [scope and architecture](REPOSITORY_STRUCTURE.md) implements these decisions.
The initial Windows desktop Excel 64-bit target is an engineering baseline;
the tested build is recorded in the host matrix of
[INSTALLATION.md](../INSTALLATION.md#host-matrix) (#15).

## ✅ Completed setup decisions

| Decision or deliverable | Tracking issue | Evidence |
| --- | --- | --- |
| Licensing, imported-code provenance and confidentiality policy | #4 | [NOTICE](../NOTICE.md), [LICENSE](../LICENSE) and [SECURITY](../SECURITY.md) |
| Source layout, encoding and generated-file handling | #5 | [Source control](SOURCE_CONTROL.md), `.editorconfig`, `.gitattributes` and `.gitignore` |
| General host, API, numeric-type and source-authoring conventions | #6 | [VBA house style](VBA_HOUSE_STYLE.md) and [Installation](../INSTALLATION.md); host execution recorded in #14 and #15 |
| EU/Basel source editions, requirement map, source-based resolutions and interpretation register | #9 | [Source register](methodology/SOURCES.md) and [applicability map](methodology/APPLICABILITY.md) |
| EU and Basel applicability positions for v0.1 | #126 | My decisions A01 to A09 of 2026-11-03, A03 amended on 2026-11-05 (#148) and A06 on 2026-11-13 (#172), in the [applicability map](methodology/APPLICABILITY.md#-my-applicability-decisions--2026-11-03) |
| Input, parameter-set and result contracts; units, reconciliation, fingerprints and diagnostics | #10 | [Input contract](methodology/DATA_CONTRACT.md), [parameter sets and results](methodology/PARAMETERS_AND_RESULTS.md), their validators and synthetic fixtures |
| Test-case format, oracle and comparison rules, validation plan | #11 | [Test cases](methodology/TEST_CASES.md), [validation plan](methodology/VALIDATION_PLAN.md), `tools/check_test_cases.py` and two neutral examples |
| File audit of every tracked file; exact binary allowlist | #21 | [File audit](release/FILE_AUDIT_v0.1.0.md) and the `binaries` gate |
| Documentation audit of every document, comment and docstring | #22 | [Documentation audit](release/DOC_AUDIT_v0.1.0.md) |
| README, contributor guide, conduct policy and installation guidance, verified from a fresh clone | #19 | [README](../README.md), [CONTRIBUTING.md](../CONTRIBUTING.md), [CODE_OF_CONDUCT.md](../CODE_OF_CONDUCT.md) and [INSTALLATION.md](../INSTALLATION.md#verified-setup) |
| Changelog, versioning, milestone closeout and release procedure | #20 | [CHANGELOG.md](../CHANGELOG.md), [RELEASING.md](../RELEASING.md), the [closeout template](release/CLOSEOUT.md) and the `changelog` gate |
| Active release branch `release/0.2.0`, from the tip of `release/0.1.0`; I decided on 2026-12-20 that `release/0.1.0` is retired and frozen, and it stays because the rulesets refuse its deletion | #231 | [Governance](GOVERNANCE.md#-ownership-and-development-target), [RELEASING.md](../RELEASING.md#current-status) and the Dependabot `target-branch`, checked by the `workflow-invariants` gate |
| Active release branch `release/0.3.0`, from the tip of `release/0.2.0`; I decided on 2026-12-27 that `release/0.2.0` is retired and frozen once 0.2.0 is published, and it stays because the rulesets refuse its deletion | #356 | [Governance](GOVERNANCE.md#-ownership-and-development-target), [RELEASING.md](../RELEASING.md#current-status) and the Dependabot `target-branch`, checked by the `workflow-invariants` gate |
| Dependent issues may start before their prerequisites end: an open prerequisite prevents completing and merging the dependent work, not preparing it; a prerequisite starts no later and ends earlier than the issue that depends on it. I decided this on 2026-12-28, keeping the overlapping plan of v0.3.0 to v1.0.0, whose strict sequence would move 37 issues past their milestone due dates | #363 | [Governance](GOVERNANCE.md#-issues) and the `blocked` label |
| VBA static checks: conditional compilation, jumps, native, dynamic and COM constructs, reviewed host exceptions | #12 | [Static checks](VBA_HOUSE_STYLE.md#-static-checks), the `vba-conditionals`, `vba-jumps` and `vba-dynamic` gates and their fixtures in `tools/test_check_vba.py` |

## 📋 Decisions of v0.2.0 - Prototype setup

I renamed the milestone *v0.2.0 - Host execution* to *v0.2.0 - Prototype setup* on 2026-11-13. Its purpose is to
bring in a working prototype, to refine afterwards. The prototype is not a
validated calculation: what counts as validated is decided by the
[validation plan](methodology/VALIDATION_PLAN.md), and the follow-on backlog
below is unchanged.

| Decision or deliverable | Tracking issue | State | Completion evidence |
| --- | --- | --- | --- |
| Neutral test scaffold | #13 | Delivered, run on a host | The [test harness](methodology/TEST_HARNESS.md) source in `tests/unit/` and its static tests; run in Excel on 2026-12-11 (#15) |
| Prototype workbook source | #179, #180 | Delivered, not validated | The [prototype](PROTOTYPE.md) in `src/` and `tests/modules/`, its template, model and build tools |
| Component manifest and synchronization script | #14 | Delivered, run on a host | `tools/vba-projects.json`, the `vba-manifest` gate and `tools/Sync-KLCR-VBA.ps1`; run twice on Windows Excel on 2026-12-11, the second time on the same workbook (#14) |
| Real host evidence | #15 | Recorded | The recorder `tests/host/TEST_LCR_Excel_Evidence.bas`, the checker `tools/check_excel_run.py`, the unattended runner and [Recording host evidence](../INSTALLATION.md#-recording-host-evidence); the [recorded run](https://github.com/danielep71/K-LCR/issues/15#issuecomment-7623271622) of 2026-12-11 at `315c898`, `excel-run: PASS` |

On 2026-11-13 I decided that the prototype keeps its own layout and names
(`src/core/`, `src/modules/`, `src/workbook/`, `tests/modules/`; `CORE_*`,
`M_Main`, `sh<Sheet>`, `TEST_Engine`) until it is refactored, with the
[VBA house style](VBA_HOUSE_STYLE.md) as the target, and that it may implement
formulas before their contracts are resolved, as an exception to the
sequencing below. Its differences from the contracts and from A03 and A06 are
listed in [PROTOTYPE.md](PROTOTYPE.md#differences-from-the-repositorys-decisions).

Do not silently turn an unresolved item into a default. Record my decision
or the source-based resolution in its tracking issue and update the relevant document.

## 📋 Decisions of v0.3.0 - Architecture and regulatory alignment

I took these decisions on 2026-12-29 under #256, which put to me the
points of the [prototype register](PROTOTYPE.md#register) that the contracts
did not settle, and the choices of the
[target architecture](ARCHITECTURE.md). They implement nothing by
themselves; the issue named in each row carries it out.

| ID | Decision | Consequence | Carried out by |
| --- | --- | --- | --- |
| PD-02 | The net liquidity outflow is calculated in the form that A06 leaves: total outflows less the lesser of total inflows and the inflow cap of `SRC-02` Art. 33(1) times total outflows. It is Annex II with the fully exempt inflows and the inflows under the higher cap at zero, and it gives the same figure. | No code for the exempt inflows or the higher cap; the procedure's reference states the derivation from Annex II. | #257, #279 |
| PD-04 | The input carries the unwind of Art. 17(2) and Annex I para 3 in `flows.csv`, through input contract version 2, which rejects files of version 1: the collateral's market value and a flag saying whether collateral received sits in the stock of liquid assets; a collateral swap is one row with both legs, the collateral given and the collateral received, each with its category and value; `maturity_date` becomes required for secured funding, secured lending and collateral swaps. | No link between files and no separate transaction file. The columns, their names and their findings are drafted in #275; #259 implements version 1. | #275, #272 |
| PD-13 | A negative adjusted amount after the unwind is not floored at zero: it stops the calculation with an error diagnostic. | The floor of the prototype is removed; the diagnostic code comes with result version 2. The check tolerance of the prototype is removed: internal checks accept no difference ([numerical policy](#-numerical-policy--2027-01-02)). | #272, #260; #262 for the tolerance |
| Files | UTF-8 decoding and SHA-256 are written in plain VBA, in the API, and checked against the FIPS 180-4 test vectors. | No COM object, no `Declare` and no entry in `tools/vba-exceptions.json` for them; #259 measures their speed on files at the contract's limits. | #259 |
| Parameters | A parameter set enters the workbook as a VBA module generated from its JSON file, with the file's SHA-256 embedded and a gate that the module equals what its JSON generates. | No JSON reader in VBA; a set cannot change inside the workbook. | #261 |
| Records | The request and the result are `Type` records of parallel typed arrays, one array per field; keys are checked with a `Collection`. | No class with one object per record; the limits at one million records are in [ARCHITECTURE.md](ARCHITECTURE.md#limits-at-1000000-records). | #257, #259 |

### 🔢 Numerical policy — 2027-01-02

I took these decisions on 2027-01-02 under #262. The rules are in
[NUMERICS.md](methodology/NUMERICS.md); they implement nothing by themselves.

| Topic | Decision | Consequence | Carried out by |
| --- | --- | --- | --- |
| Arithmetic | Amounts are summed exactly as decimal text by group; products, limits and quotients use VBA `Decimal`. | The record order cannot change a figure. An exception to the house style; the code runs only in Excel, because LibreOffice on Linux has no `CDec`. | #257 |
| Thresholds | The minimum, the inflow cap and the composition limits are compared on exact, unrounded figures. | A ratio of 0.9999996 is below the minimum although it is reported as 1.000000. | #257 |
| Rounding | Reported figures are rounded once, half-up: amounts to 2 decimal places, the ratio to 6. The weighted amounts of components and records are not rounded. | The same figure as `ROUND` in an Excel cell; records, components and figures reconcile without a tolerance. | #257, #260 |
| Tolerances | None for internal checks and for `illustrative` and `independent` references; half a unit of the last printed digit for a `published` value. | The bounds of TEST_CASES.md are replaced, and the 0.01 of the prototype is not carried over (PD-13). | #257, #264 |

### 📤 Result contract, version 2 — 2027-01-02

I approved version 2 on 2027-01-02 under #260. It is described in
[PARAMETERS_AND_RESULTS.md](methodology/PARAMETERS_AND_RESULTS.md#-results);
nothing writes it yet.

| Topic | Decision | Consequence | Carried out by |
| --- | --- | --- | --- |
| Record lineage | One row per input record in a separate `records.csv`, whose SHA-256 is in `result.json`. | A million records do not have to fit a sheet or a JSON file, and the two files cannot be exchanged unnoticed. | #257, #263 |
| Version 1 | Retired: the validator refuses it. | No result was ever written in it. | #260 |
| Minimum requirement | `surplus` and `shortfall` are two figures, at least one of them zero. | No figure has a sign. | #257 |
| Code identity | The synchronization script writes the commit into a generated module; a changed or unknown source gives a warning. | A result names the code that made it, and never claims a commit it does not have. | #257 |
| Rejected or failed run | Only status, lineage and diagnostics. | No figure, component or record of an incomplete run, and no earlier one left as current. | #263 |
| Basel buffer | Its own figures, with the two cap adjustments of LCR30.39. | The profiles share only the figures that mean the same (I03). | B001 |
| Request and result in VBA | `Type` records of parallel typed arrays, as I decided on 2026-12-29, confirmed. | Only Excel can run the code that passes them between modules, because LibreOffice cannot use a `Public Type` of another module. | #257 |

## 🗺️ Follow-on backlog after repository setup

These are planning entries, not implemented features or scheduled promises.
Before starting an entry, create a scoped issue with owner, priority, milestone,
start date, target end date, dependencies and checkable acceptance criteria. I select
the next milestone; these entries do not expand v0.1.0.

| ID | Work | Entry conditions and acceptance direction |
| --- | --- | --- |
| B001 | Basel calculation profile | Source register, schemas and fixture rules complete; map each implemented rule to source sections and independent fixtures. |
| B002 | EU calculation profile | Same foundations plus explicit EU applicability decisions; implement and test differences without silently inheriting Basel behavior. |
| B003 | Shared calculation and reconciliation core | Demonstrated common semantics only; deterministic intermediate totals, errors and repeatability tests. |
| B004 | Public VBA API and Excel analytical workbook | Stable contracts and approved host conventions; test input mapping, diagnostics, output lineage and host-state cleanup. |
| B005 | Independent numerical validation | Cover each implemented rule and applicable boundary/invalid cases with independently derived expected values; explain EU/Basel differences. |
| B006 | Reproducible reference examples and packaging | Real supported-host evidence, validated examples, versioned provenance and installation instructions; packaging approved by me. |
| B007 | Operational-use assessment, only if requested | Separate scope approved by me, legal/licensing review, data/security controls, operational testing and independent acceptance before production use. |

Sequencing is governed by actual dependencies: no formula implementation before
its sources/contracts are resolved, and no numerical certification before
independent validation and host evidence. Scope changes need a new dated decision;
preserve earlier decisions as history rather than rewriting what was approved.

# 📜 Changelog

Notable changes to K-LCR, from a user's point of view. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and versions follow
[Semantic Versioning](https://semver.org/spec/v2.0.0.html). It is neither a
commit log nor release evidence.

## 🧭 Maintenance policy

- Add a material change under `[Unreleased]` in the pull request that makes
  it. A change nobody would notice, such as a typo or a refactor with no
  effect, needs no entry.
- Describe the observable result: what exists, what a user or contributor
  can now do, what changed in a contract, and what to do about it.
- Link the issue that holds the detail.
- Record only evidence that was produced. A static check is not an Excel run
  and a registered test case is not a validated calculation: say what was and
  was not run.
- Until a version is released, edit an existing entry rather than adding one
  that describes a change to unreleased work: an entry describes what the
  release contains.
- Entries move into a dated section only when a release is prepared, as
  [RELEASING.md](RELEASING.md) describes. A released section is not
  rewritten; a demonstrable error is corrected in review, with a line
  `Corrected after release on YYYY-MM-DD: <reason>` in that section.

<a id="date-and-version-rules"></a>

### Date and version rules

The `changelog` gate of `python tools/check.py` runs
`tools/check_changelog.py`. It checks the headings, dates, order, link
references and `VERSION`; that every link reference points into this
repository; that this introduction and the *Current status* of
[RELEASING.md](RELEASING.md#current-status) describe the same release state;
that the README mentions no Release Candidate and holds no unchecked task
item; and, once a release's tag exists, that its section still
equals the section at the tag, unless it holds the dated correction line
above. What a version number means is checked in review.

| Rule | Standard |
| --- | --- |
| Version | `MAJOR.MINOR.PATCH`, without a leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD`, with a real calendar date |
| Order | `[Unreleased]` first, then releases from newest to oldest, by version and date |
| Link references | One for `[Unreleased]` and one for every release; a release's points to `.../releases/tag/vX.Y.Z` |
| `0.y.z` | Initial development: no compatibility is promised between versions |
| Patch, minor, major | From `1.0.0`: a compatible correction, a compatible capability, an incompatible change to a calculation result, an input or output contract, or the public VBA API |

| Category | Use for |
| --- | --- |
| **Added** | New capabilities, files, checks or tests |
| **Changed** | Changes to existing behaviour, contracts, tooling or documentation |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Validation** | Evidence actually produced |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories an entry needs.

## [Unreleased]

### Added

- Documentation: the README shows my one-page poster *Liquidity coverage
  ratio at a glance* (state of play 27 December 2026), linked to the A1 PDF
  in `docs/assets/`; it summarises the regulation, not what the prototype
  calculates (#354).
- Documentation: `docs/PROTOTYPE.md` holds my audit of the prototype against
  decisions A01 to A09 and B001 to B007 and the contracts: a register of 15
  differences (PD-01 to PD-15), each with its evidence, the approved position,
  a disposition and the issue that carries it out; a map of the 61 prototype
  categories to the codes of `categories.json` or to the exclusions that
  remove them; and the options for the two points I still have to decide, the
  input for the unwind (PD-04) and the zero floor and check tolerance (PD-13).
  It is a static reading: no code, contract or decision changed (#254).
- Documentation: `docs/ARCHITECTURE.md` gives the target of the v0.3.0
  refactoring: the core, API and Excel host components with their duties and
  dependencies, the public entry points, which take profile, parameter set,
  register version and reporting date with no default, the data flow of a run,
  the data representation and its limits at one million records, the error
  categories, the layer gate that #257 implements, the workbook sheets of
  v0.3.0, and where each procedure of the prototype goes or why it is
  removed. `docs/DECISIONS.md` records my decisions of 2026-12-29: the net
  liquidity outflow in the form that A06 leaves (PD-02), input contract
  version 2 for the unwind (PD-04, implemented by #275), a negative adjusted
  amount as an error instead of a floor at zero (PD-13), UTF-8 and SHA-256 in
  plain VBA, parameter sets as generated modules, and records as typed arrays.
  No code or contract changed yet (#256).
- Workbook: the first components of the API, in `src/api/`.
  `LCR_API_Sha256` computes the SHA-256 of a byte array in plain VBA, without
  a COM object or a `Declare`; `LCR_API_Utf8` decodes a file's bytes as strict
  UTF-8, with or without a byte-order mark, and rejects an ill-formed sequence
  or a NUL with the reason and offset that `tools/check_contract.py` reports.
  Their suites in `tests/unit/` check the FIPS 180-4 vectors (the empty
  message, `abc`, the two-block message and one million `a`) and every kind of
  ill-formed UTF-8. Both are in the production and development workbooks of
  `tools/vba-projects.json`. The suites passed in LibreOffice and, on
  2027-01-02, in Excel, as recorded in the entry of `LCR_Excel_Files` (#259).
- Workbook: `src/api/LCR_API_Contract.bas`, the input contract and its
  categories as read-only VBA accessors, generated by
  `tools/build_contract_vba.py` from `data-contract.json` and
  `categories.json` with the SHA-256 of both files: the three files of a run
  and their columns, the profiles and their parameter sets, every category of
  each profile with its group, asset level, collateral rule and derivative
  flag, the format limits, the type rules and the finding codes. The generator
  stops when the pattern of the `id` or `currency` type differs from the one
  the VBA validator implements. Its suite in `tests/unit/` passed in
  LibreOffice and in Excel (#259).
- Workbook: the input validator in VBA, in `src/api/`. `LCR_API_Csv` parses
  the contract's CSV grammar, `LCR_API_Reconcile` sums amounts exactly as
  decimal text, and `LCR_API_InputContract` checks the three files of a run in
  the documented order and returns every finding, the file digests, the run
  fingerprint and the reconciliation totals. Numbers are read without the
  Windows locale: `1.5` is one and a half and `1,5` is an `LCR-TYPE` finding
  under any regional setting. For the 8 folders of `tests/contract` and 1,500
  generated variants, the findings with their messages, the digests, the
  fingerprint and the totals in LibreOffice equal those of
  `tools/check_contract.py`. The suites of the three modules in `tests/unit/`
  passed in LibreOffice and in Excel (#259).
- Workbook: `src/host/excel/LCR_Excel_Files.bas` reads `run.csv`,
  `assets.csv` and `flows.csv` of a folder as bytes, unchanged, for the
  validator. The Excel run evidence now also covers the input contract:
  `TEST_LCR_Excel_Evidence.SaveInputEvidence` saves the log of each unit
  suite of the API, the findings, totals, digests and fingerprint of every
  folder of `tests/contract` read from disk (`tests/host/TEST_LCR_Host_Contract.bas`),
  and the timed validation of a `flows.csv` of 1,000,000 records that
  `tools/check_excel_run.py --write-large` writes. `check_excel_run.py`
  compares each record with `tools/check_contract.py` and `expected.json`
  at the commit, and `Run-KLCR-ExcelEvidence.ps1` runs the new step and
  records the peak working set of Excel. On 2027-01-02, at commit `8e6af0c`,
  I ran it in Excel 16.0 (build 20625) on Windows 11 with a decimal comma: the
  six unit suites of the API passed, the 8 folders gave the records of the
  reference validator and `expected.json`, and the flows.csv of 1,000,000
  records was read in 0.1 s and validated in 250.8 s, with a peak working set
  of 1,067 MiB; `check_excel_run.py` judged the evidence PASS (#259).
- Workbook: the input sheets follow the input contract. `Params` is now `Run`,
  with the nine fields of `run.csv` and, below them, the categories of each
  profile from `categories.json`; `HQLA` holds the columns of `assets.csv`,
  and `Outflows` and `Inflows` those of `flows.csv` without `direction`, which
  the sheet gives. `tools/build_template.py` writes the template from the
  contract, the categories and `tests/contract/eu-valid`, whose records the
  sheets hold. `src/host/excel/LCR_Excel_Sheets.bas` writes the sheets out as
  the three files, numbers and dates without the Windows locale, with the
  sheet and row of every record, and `LCR_API_Utf8_EncodeText` encodes them;
  `LCR_Excel_Layout` holds the sheet names, rows and columns. **Validate
  inputs** validates the sheets and **Validate folder**, a new button, a
  folder of CSV files, with the same validator: `Checks` lists the outcome,
  the fingerprint, the digest of each file, every finding with its sheet and
  row (or file and line) and the reconciliation totals. `tools/sheet_route.py`
  writes the same files from a workbook in Python; `tools/run_lo_test.py`
  compares the commands with `tools/check_contract.py` in LibreOffice (70
  expectations passed on 2027-01-02), and the Excel run evidence adds
  `sheets.log`, which `check_excel_run.py` compares with the files the
  commit's template gives. On 2027-01-02, at commit `bc725d5`, I ran the
  evidence in Excel 16.0 (build 20625) on Windows 11 with a decimal comma: the
  14 records written from the sheets, with their digests, fingerprint and
  totals, equal the reference, and the run ended with `excel-run: PASS`. The
  unattended forms of **Validate inputs**, **Run LCR** and **Validate folder**,
  called in the same workbook, gave the reference's outcomes and fingerprints;
  **Clear outputs** and the folder dialog have not been run in Excel (#259).
- Tooling: `tools/Run-KLCR-PrototypeRun.ps1` records the prototype's own
  calculation in Excel at `8e6af0c`, the last commit on which it calculates:
  both self-tests, every figure of the demonstration data, six cases with an
  input error, a stop or a clear, and, for four buttons, the macro assigned to
  each and the text of its message.
  `tools/check_prototype_run.py` compares the log with `compute()` of
  `tools/lcr_spec.py` at the same commit, which is consistency with the
  prototype's own model, not validation. On 2027-01-02, in Excel 16.0 (build
  20625) on Windows 11, every figure and all 46 lines equalled that model; the
  self-test gave 22 of 22 before the run and `FAIL 3/25` after it, because
  column Z of `Results` has the Text format and Excel keeps its check formulas
  as text (#255).
- Tooling: `tools/Run-KLCR-NumericsMeasure.ps1` measures in Excel, with
  `tests/host/TEST_LCR_Numerics.bas`, how each candidate arithmetic sums
  1,000,000 weighted synthetic amounts: whether reversing the records changes
  the sum, whether a ratio that is 1 stays 1, and the time. On 2027-01-02, in
  Excel 16.0 (build 20625) on Windows 11, the option of my policy gave the
  exact sum in both orders in 1.9 seconds, and a plain `Double` sum was wrong
  by more than 1 and changed when the records were reversed. It validates no
  calculation (#262).
- Documentation: `docs/methodology/NUMERICS.md` states my numerical policy of
  2027-01-02: amounts summed exactly as decimal text by group, `Decimal` for
  the arithmetic that follows, thresholds compared on unrounded figures,
  reported figures rounded once, half-up, to 2 decimal places and the ratio to
  6, components and records written exactly, and no tolerance. It replaces the
  default tolerances of `TEST_CASES.md` and settles the check tolerance of
  PD-13. The case `illustrative-eu-numerics` holds its ties and boundaries. No
  VBA applies the policy yet (#262).
- Contracts: result version 2. It adds the intermediate amounts of each
  profile, the surplus or shortfall, the run's identity and the excluded amounts
  by category, and a `records.csv` with one row for each input record, bound to
  `result.json` by its SHA-256. `tools/check_parameters.py` checks without a
  tolerance that records, components and figures add up and, with `--run`, that
  they equal the input. Four diagnostics are new: `CALC-RUN-IDENTITY`,
  `CALC-CATEGORY-EXCLUDED`, `CALC-NEGATIVE-ADJUSTED-AMOUNT` and
  `CALC-CODE-UNIDENTIFIED`. Nothing writes a result yet (#260).

### Changed

- Contracts: result version 1 is retired, and the validator refuses it (#260).
- Workbook: **Run LCR** no longer calculates. It validates the input sheets,
  writes the findings on `Checks`, leaves `Results` and `LineCalc` empty and
  says that the calculation comes back with #257, which rebuilds it on the
  validated input. The prototype's parameters, category catalogue, FX table
  and diagnostic codes `LCR-P…`, `LCR-L…`, `LCR-S…` and `LCR-R…` are removed
  from the workbook, with the code in `M_Main` and `CORE_Config` that read
  them; `CORE_Engine`, `LCR_Formulas`, `TEST_Engine` and `tools/lcr_spec.py`
  stay for #257 (#259).
- Governance: `release/0.3.0` is the development branch since 2026-12-27,
  after `release/0.2.0`, which is retired and frozen; Dependabot version
  updates target it (#356).
- Governance: an open prerequisite prevents completing an issue, not
  preparing it. A dependent issue may start before its prerequisite ends;
  the prerequisite starts no later and ends earlier than the issue (#363).
- Tooling: the hash lock `tools/requirements-quality-ci.txt` also lists the
  CPython 3.13 wheels for Windows x86_64, and INSTALLATION.md gives the
  Windows developer setup; `tools/check.py` names the missing tools, stops
  with a message when Git is missing and runs mypy as `python -m mypy`, which
  a Windows policy does not block as it can block the `mypy.exe` launcher
  (#355).
- Tests: the tool tests start about 740 processes instead of about 2,400:
  `check_excel_run.py` reads the commit's files with one
  `git cat-file --batch`, and the VBA check fixtures list their files without
  a Git repository each (#355).

### Fixed

- Tooling: `check_source.py` reports paths with `/` and in the same order on
  every platform; the tool tests that need Node.js skip locally without it,
  and the input-mode test of `check_issues.py` no longer needs it (#355).

## [0.2.0] - 2026-12-26

The first release. It holds the work of *v0.1.0 - Repo setup*, closed
without a release (#23): the repository, its rules and its contracts; and,
since 2026-11-13, of *v0.2.0 - Prototype setup*, whose purpose is a working
prototype to refine afterwards (#249). The prototype calculates an EU
Liquidity Coverage Ratio that nothing validates.

### Added

- Governance: `release/0.2.0` as the development branch since 2026-12-20,
  after `release/0.1.0`, which is retired and frozen (#231); task, integration
  and synchronization pull requests, the label catalogue and issue forms
  with priorities, milestones, start dates and target end dates checked by
  Issue triage (#2, #8, #56, #70, #107, #205). *Keep milestones issue-only*
  runs on `pull_request`, since GitHub restricts `pull_request_target` on
  public repositories by default (#225). An unchanged sync pull
  request, whose head is the integration's merge commit, needs CI and names
  the integration's review instead of a new one (#199). *Repository
  integrity* never cancels the run of a pushed commit, and the
  `workflow-invariants` gate checks that Dependabot targets the active
  release branch (#231). *Keep milestones issue-only* has a concurrency
  group per pull request, accepts only the read-only token's HTTP 403, reads
  each change back and fails when the daily run is missing or late; Issue
  triage also runs on milestone events (#233).
- Scope and architecture for an Excel VBA engine with separate EU and Basel
  profiles, the VBA house style and the host conventions (#3, #6).
- Licensing, provenance, security and synthetic-data policies under MPL-2.0
  (#4, #66, #79).
- Repository integrity: tooling tests, Ruff and strict mypy, tracked-text,
  workflow and issue-configuration checks, the input and parameter
  contracts, the registered test cases and VBA static checks, run locally by
  `python tools/check.py` and as the required check (#7, #52, #105, #109,
  #12). The validators accept only `YYYY-MM-DD` dates in range and integer
  versions, match patterns against the whole value, and exit 2 when they
  could not run (#159). The required check runs on a pull request to any
  base and on pushes to `main` and `release/**` only (#198). Ruff and strict
  mypy cover the derivation scripts in `tests/` as well as `tools/`, and every
  workflow runs the same exact Python and Node.js patch releases, which
  `workflow-invariants` holds (#234). A tool test keeps the versions that
  `tools/README.md` documents equal to the lock file and the workflows (#245).
- The regulatory source register and applicability map for both profiles,
  with stored EU source copies and my applicability decisions A01 to A09
  (#9, #126, #129).
- The input, parameter-set and result contracts, with validators and
  synthetic fixtures (#10); Art. 12(1)(f) assets are a Level 2B category in
  scope (#148). The applicability map, the categories and the validation plan
  now agree with one another and with the stored SRC-02: A03 names the Level
  2B points in scope and the special categories rejected, and the
  requirements that no input can claim are marked as such (#160); the reduced
  deposit-guarantee outflow rates of Art. 24(4) and (6) are excluded
  categories under A06, and `categories.json` is version 3 (#172).
- The test-case format, the oracle and tolerance rules and the validation
  plan, with two illustrative cases (#11).
- The project website, README branding and the social preview (#63, #18);
  the preview restyled to match my other engines, with the prototype's
  demonstration figures (#185, #187), uploaded on 2026-12-11 (#229).
- Repository settings: a portable register and a dated evidence record,
  including a demonstration that the required check blocks a merge (#90,
  #16). The governance documents, the audits and the provenance record describe
  the closeout as delivered: v0.1.0 is closed without a release (#161). Its
  milestone stayed open on GitHub until I closed it on 2026-12-11, and the
  records now give that date; three lines of the file audit are
  reworded (#229).
- This changelog and the release and milestone procedure in
  [RELEASING.md](RELEASING.md) (#20). Pushing a `vX.Y.Z` tag starts the
  **Release draft** workflow: it refuses a tag that may not be released,
  builds a reproducible source bundle and `SHA256SUMS`, attests their build
  provenance and creates a draft release, which it never publishes;
  `python tools/release.py verify` checks a published release (#137). No
  release has used them yet.
- The opt-in **Traffic history** workflow and `tools/traffic_history.py`:
  daily traffic, stars, forks, watchers and open issues merged into CSV files
  on the data-only `traffic-history` branch, badge files and a traffic alert
  issue ([TRAFFIC.md](docs/TRAFFIC.md)), with three traffic badges in the
  README. It is active on `main` since 2026-11-05 (#17). The alert job needs
  an open milestone due after the day it runs only when an alert is due
  (#232).
- The `binaries` gate: every tracked binary is a byte-preserved regulatory
  source, a UserForm `.frx` or listed with its SHA-256 in
  `.github/binary-allowlist.json`; and the
  [file audit](docs/release/FILE_AUDIT_v0.1.0.md) of every tracked file, with
  its findings and their disposition (#21). Registry Editor exports (`.reg`)
  are binary too, so Git never converts the line endings of a UTF-16 export
  (#235).
- The [documentation audit](docs/release/DOC_AUDIT_v0.1.0.md): every
  document, comment and docstring compared with the implemented behaviour, its
  findings fixed or recorded; the tracked-text check now also covers HTML,
  CSS, SVG and XML (#22).
- [CONTRIBUTING.md](CONTRIBUTING.md), a [code of conduct](CODE_OF_CONDUCT.md)
  and [INSTALLATION.md](INSTALLATION.md): the host matrix, the developer
  setup, verified from a fresh clone on Linux, troubleshooting, and the Excel
  steps, verified by the Excel run of #15 (#19).
- The neutral VBA test harness in `tests/unit/` and its
  [guide](docs/methodology/TEST_HARNESS.md): stable case identifiers, exact,
  tolerance and expected-error assertions, expected and executed counts, a
  deterministic log, and four example modes that show a pass, a failure, a
  skipped case and a cleanup failure. It was compiled and run in Excel on
  2026-12-11 (#15), and `tools/test_vba_harness.py` checks its text without
  Excel (#13).
- The [prototype workbook](docs/PROTOTYPE.md) of the EU profile: its VBA
  source, self-test and macro-free template, the Python model
  `tools/lcr_spec.py` with tests that pin its demonstration figures, and two
  source and preview scripts. It calculates an LCR from line-level inputs; it
  is not validated, its factors are not checked against `SRC-02`, and its
  catalogue includes categories that A03 and A06 exclude from the contracts
  (#179).
- The prototype's build tools: `tools/build_template.py` rebuilds the
  template with the hash-locked `openpyxl` 3.1.5, byte for byte, and a test
  compares every part with the tracked file; `tools/build_xlsm.py` builds
  the macro-enabled workbook in LibreOffice under the ignored
  `test-results/`, with the components of `tools/vba-projects.json` since
  #194, and `tools/run_lo_test.py` runs its VBA there against
  `compute()`. LibreOffice is an optional host and its run is not Excel
  evidence (#180).
- The component manifest `tools/vba-projects.json`, kept equal to the
  tracked components by the new `vba-manifest` gate, and
  `tools/Sync-KLCR-VBA.ps1`, which imports a production or development
  workbook's components into a workbook built from the template, in Windows
  Excel, with a backup and a check that the sheets are unchanged.
  INSTALLATION.md documents it, the manual route, the export back and the
  recovery (#14).
- Host evidence of an Excel run (#15): `tests/host/TEST_LCR_Excel_Evidence.bas`
  runs the example suite of the harness in its four modes and saves each
  log, the verification of the modes, the host and the host state before and
  after; a development synchronization exports the workbook's modules and
  writes `candidate.txt` (commit, clean working tree, manifest fingerprint);
  `tools/check_excel_run.py` checks the folder against the commit and ends
  `PASS`, `FAIL` or `NOT_RUN`. INSTALLATION.md describes the procedure, and
  `tools/Run-KLCR-ExcelEvidence.ps1` runs it unattended with one command
  (#218, #220).
- Windows launchers (#252): double-clicked, `tools/Sync-KLCR-VBA.cmd` builds
  a fresh development workbook from the template in `test-results\`;
  `tools/Run-KLCR-ExcelEvidence.cmd` passes its arguments and waits before
  closing; `tools/Verify-KLCR-Branch.cmd` runs the repository checks of a
  branch of `origin`, and the Excel run unless asked for the quick mode, in a
  worktree of its own, and prints a summary to report.

### Validation

- `python tools/check.py --ci` and the hosted Repository integrity check
  pass on each merged change. They are static checks: they neither compile
  nor run VBA, and they calculate no LCR.
- The Traffic history workflow made its first collection on `main` on
  2026-11-05, and a same-day rerun changed no value (#17).
- The first Excel run, on 2026-12-11 at `315c898`, on Microsoft Excel 16.0
  build 20527, 64-bit, on Windows 11 Enterprise 25H2: the development
  workbook built from the template and synchronized a second time, the VBA
  project compiled with the four standard references, the harness ended each
  of its four modes as required, the exported modules equal the commit's,
  and the host state was unchanged; `excel-run: PASS` (#14, #15). It ran no
  LCR calculation.

### Known limitations

- The prototype calculates an LCR, but no rule is validated: no `published`
  or `independent` test case is registered, and its model is written for the
  prototype. No workbook is released.
- One Excel host is tested (INSTALLATION.md, Host matrix); other builds,
  bitness and hosts are not. The prototype compiled there, but its own run
  (**Run LCR**, `TEST_Engine`) has not been run in Excel.

[Unreleased]: https://github.com/danielep71/K-LCR/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/danielep71/K-LCR/releases/tag/v0.2.0

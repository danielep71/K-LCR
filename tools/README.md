# 🧰 Repository tooling

`check.py` is the single entry point for the repository's checks. The same
command runs locally and in the `Repository integrity` workflow. It checks the
repository tooling, Python lint and types, the label and issue-form
configuration, the format of tracked text, the workflows, the contracts, the
registered test cases, the static VBA rules, the binary files and the
changelog. It never compiles or runs VBA in Excel and never validates an
LCR calculation.

## ▶️ Running the checks

Requirements: Git, Python 3.13, Node.js 22 and actionlint 1.7.12 on `PATH`,
plus the quality tools below. `check.py` itself needs only the standard
library. The setup is in [INSTALLATION.md](../INSTALLATION.md#developer-setup).

```sh
python tools/check.py --ci
```

| Mode | Behaviour |
| --- | --- |
| *(default)* | Runs every gate. A gate whose tool is missing is **NOT RUN** and fails the run. |
| `--allow-missing` | Reports missing tools as **NOT RUN** and exits 0 with status **INCOMPLETE**. An incomplete run is never a pass; use it only to diagnose a local setup. |
| `--ci` | Requires every tool and a clean checkout (no modified or untracked files). Used by the workflow. |

Exit code 0 means PASS (or INCOMPLETE with `--allow-missing`); 1 means a gate
failed, a tool was missing, or `--ci` found a dirty tree.

The checkers share one convention: 0 means no finding, 1 means at least one
finding, and 2 means the check could not run (an unreadable or invalid input
file, a script that timed out, or a missing optional tool locally). A check
that could not run is never a pass.

Reports go to the ignored `test-results/` directory:
`repository-integrity.json` and `repository-integrity.md` record the candidate
commit, the mode, whether the tree was dirty, each gate's result and the tool
versions; each gate also writes `<gate>.log`.

## ✅ Gates

| Gate | Checks |
| --- | --- |
| `tool-tests` | Unit tests of the tooling (`tools/test_*.py`): this runner's status, report and missing-tool rules, the versions in *Tool versions* below against the lock file and the workflows, the issue-triage rules, the workflow invariants, the contract and case checkers, the binary-file, changelog, traffic-history and release rules (`test_release.py`), the VBA checks' valid and invalid fixtures (`test_check_vba.py`), the static consistency of the VBA test harness and its example suite (`test_vba_harness.py`: counts, identifiers, documented records, no host object), the component manifest's valid and invalid fixtures (`test_check_vba_manifest.py`), the generator of the contract module: its output, its refusals and its check mode (`test_build_contract_vba.py`), the Excel-run evidence checker on a complete synthetic folder and one change per rule (`test_check_excel_run.py`), the prototype's Python model and source check (`test_lcr_spec.py`, `test_check_source.py`), the Windows launchers against their scripts (`test_windows_launchers.py`), and the prototype's build tools: a rebuild of the template equals the tracked file part by part, with fixed dates and no author (`test_build_template.py`, which needs openpyxl: skipped locally without it, run on GitHub Actions), and the parts of the workbook builder and the LibreOffice smoke test that need no LibreOffice (`test_build_xlsm.py`). |
| `labels-sync-self-test` | The label synchronizer's validation and reconciliation fixtures. |
| `labels-manifest` | `.github/labels.json` is a valid schema-2 catalogue: one `labels` list, no overlays. |
| `labels-drift-self-test` | The read-only drift detector's fixtures. |
| `issue-config` | The catalogue passes `labels-sync.mjs --mode validate`; the issue forms assign the person named in `bug.yml` and set exactly their default priority (bug `P2`, enhancement and documentation `P3`), use only catalogue labels and have the acceptance, validation, dependencies, start date and target end date fields; blank issues are disabled; `blocked` is the only dependency status label; the label tables of the Issues section of `docs/GOVERNANCE.md` explain every catalogue label exactly once; every Dependabot update, read with PyYAML, uses only catalogue labels and assigns exactly the same person (`check_issues.py --check-config`). It needs PyYAML and Node.js: without PyYAML it fails on GitHub Actions and is NOT RUN locally, and without Node.js it is NOT RUN. |
| `format-fixtures` | The tracked-text checker's own fixtures: valid samples pass, malformed ones fail (`check_files.py --self-test`). |
| `tracked-text` | Every tracked text file, read from the Git index rather than the working tree: valid UTF-8, no NUL or CR byte, a final newline and no trailing white space (`check_files.py`). Markdown, Python, YAML, JSON, JavaScript modules (`.mjs`), TOML, CSV, plain text, HTML, CSS, SVG, XML, VBA exports, PowerShell and batch scripts and the Git/editor configuration files are covered; `LICENSE` and the byte-for-byte regulatory source copies in `docs/methodology/sources/` (not its README) are excluded. |
| `ruff` | Lint of `tools/` and `tests/` with the rules in `pyproject.toml`. |
| `ruff-complexity-probe` | The complexity ceiling is active: a synthetic complexity-15 function passes and one at 16 is rejected. |
| `mypy` | `mypy --strict`, run as `python -m mypy` with the Python of `check.py` (#355), over `tools/`, its tests included, and `tests/` (the derivation scripts of the test cases); `test_check.py` holds both gates to these two folders and fails on a tracked Python file outside them. |
| `mypy-strict-probe` | Strict mode is active: an annotated function passes and the same function without annotations is rejected. |
| `actionlint` | Syntax, expressions and shell scripts of every workflow. |
| `workflow-invariants` | The project rules for every workflow (`.yml` and `.yaml`) and Dependabot (`check_workflows.py`, PyYAML): every `uses:` pinned to a 40-character SHA; every `python-version` of `actions/setup-python` and `node-version` of `actions/setup-node` an exact patch release (`3.13.18`, not `3.13`), the same in every workflow (#234); checkouts with `persist-credentials: false`; workflow-level `permissions` without write access; `timeout-minutes` on every job; write permissions only for `labels-sync.yml`/`reconcile` (issues), `pr-milestones.yml`/`reconcile` (pull-requests), `traffic-history.yml`/`collect` (contents), `traffic-history.yml`/`alert` (issues), `release.yml`/`build` (id-token, attestations) and `release.yml`/`draft` (contents); the `Repository integrity` job matches the required check in `docs/GOVERNANCE.md` and `docs/REPOSITORY_SETTINGS.md`, with no `if` or `strategy`, running on a pull request to any base (no `pull_request` filter) and on pushes to the protected branches only (`push` filtered to exactly the branches the rulesets apply to), with a concurrency that cancels only a superseded pull-request run, so a pushed commit always keeps its result (#231); the label reconcile job keeps its exact condition (not a pull request and the default branch); `pr-milestones.yml` keeps its events (`pull_request`, never `pull_request_target`), a concurrency group per pull request and one for the scans, and exactly two jobs, each with its permissions, condition and single inline script: `reconcile` (pull-requests: write) and `watch` (actions: read, every event but the schedule) (#233); `issue-triage.yml` runs on every `milestone` event type (#233); `traffic-history.yml` keeps its two jobs, the `analytics` environment and opt-in default-branch condition of `collect`, the App key in its two steps and the App token in the fetch step only, which runs no repository code, and an `alert` job with no environment or secret that reads the commit its collection wrote; `release.yml` runs only on a pushed `v*` tag, with workflow-level `permissions: {}`, one never-cancelled concurrency group per tag, and exactly the jobs `check`, `build` and `draft`, in that order, each with its exact permissions and no `if`, `environment` or `continue-on-error`; no step publishes or edits a release, uploads to one, pushes or creates a tag, changes the repository or writes through `gh api`; only `draft` runs `gh release`, once, as `create` with `--draft` and `--verify-tag`, uses no action but `actions/download-artifact` and runs no repository code (#137); Dependabot covers GitHub Actions (`/`) and pip (`/tools`) once each, sets no milestone and exactly `P3`, and targets the active release branch that `docs/GOVERNANCE.md` names (#231). Without PyYAML it fails on GitHub Actions and is NOT RUN locally. `test_check_workflows.py` mutates each rule and runs the two milestone scripts against a fake API. |
| `data-contract` | Every synthetic run in `tests/contract/` gives exactly the findings, and the passing runs exactly the reconciliation, recorded in `tests/contract/expected.json`; each run is validated twice and must give the same report (`check_contract.py --check-fixtures`). The input contract is [docs/methodology/DATA_CONTRACT.md](../docs/methodology/DATA_CONTRACT.md). |
| `vba-contract-module` | `src/api/LCR_API_Contract.bas` equals what `tools/build_contract_vba.py` generates from `docs/methodology/data-contract.json` and `categories.json`, the SHA-256 of both files included, so neither can change without the workbook's copy (`build_contract_vba.py --check`); the generator also stops when the pattern of the `id` or `currency` type differs from the one the VBA validator implements. After a change to either file, run `python tools/build_contract_vba.py` and commit the module. |
| `parameter-result-contract` | Every parameter-set and result example in `tests/parameters/` gives exactly the findings recorded in `tests/parameters/expected.json`; a calculated result is checked with its `records.csv` and its input (`check_parameters.py --check-fixtures`). The contract is [docs/methodology/PARAMETERS_AND_RESULTS.md](../docs/methodology/PARAMETERS_AND_RESULTS.md). |
| `test-cases` | Every registered case in `tests/cases/` follows [TEST_CASES.md](../docs/methodology/TEST_CASES.md): metadata, expected outputs, reference classes, tolerances and derivation scripts, which may import the standard library only. It executes the input-contract assertions and the derivation scripts, and reports the result figures as registered, not executed (`check_test_cases.py`). |
| `vba-conditionals` | Every `#If` block of the tracked VBA components evaluates in each compilation environment (VBA6 Win32, VBA7 Win32, VBA7 Win64); every `Declare` reachable under VBA7 is `PtrSafe` and none reachable under VBA6 uses `PtrSafe` or `LongPtr` (`check_vba_conditionals.py`). |
| `vba-jumps` | Every jump target is a label of the same procedure, in each environment; jumps serve one error/cleanup handler: no `GoSub`, computed `On ... GoTo`, `On Error GoTo -1` or backward `GoTo` (`check_vba_jumps.py`). |
| `vba-dynamic` | No `Declare`, `CreateObject`, `GetObject`, `New` automation object, `CallByName`, `Run`, `Evaluate` or other dynamic call outside the host homes; there, each use needs a reviewed entry in `tools/vba-exceptions.json` (a `Declare` only in `src/host/excel/`, a `CreateObject` only with a literal ProgID), and stale entries fail (`check_vba_dynamic.py`). |
| `vba-manifest` | `tools/vba-projects.json` lists every tracked component of each workbook, once and in sorted order: the document modules of `src/workbook/`, the other `src/` components for production, and those plus every component under `tests/` for development (`check_vba_manifest.py`). |
| `binaries` | Every tracked binary file, by `.gitattributes` or by a NUL byte anywhere in it, is a byte-preserved regulatory source under `docs/methodology/sources/`, a UserForm `.frx` beside its `.frm`, or listed in `.github/binary-allowlist.json` with its current SHA-256 and a reason; an allowlisted file whose content changed fails, and so does an Office package with macros or personal metadata (`check_binaries.py`). |
| `changelog` | `CHANGELOG.md` and `VERSION` follow the [date and version rules](../CHANGELOG.md#date-and-version-rules): headings, real dates, order, link references into this repository, no `VERSION` before the first dated release and the newest release afterwards; the changelog introduction and the *Current status* of [RELEASING.md](../RELEASING.md#current-status) agree on the release state, with no placeholder line; the README mentions no "Release Candidate" and holds no unchecked task item (it is not compared with the release state); a released section equals its content at its tag, and a shallow checkout fails once a release exists, which is why the workflow checks out the full history and tags (`check_changelog.py --repository danielep71/K-LCR`). It never tags or publishes. |

The label gates run on every pull request here, although the label workflows
run on a pull request only when it changes label files. Live label
reconciliation and drift detection stay in those workflows.

<a id="vba-synchronization"></a>

## 🔄 VBA synchronization

`Sync-KLCR-VBA.ps1` imports the repository's VBA into a workbook built from
`src/workbook/LCR_Template.xlsx`, by Excel's VBA object model, in the mode
and with the components that `vba-projects.json` lists. `Sync-KLCR-VBA.cmd`
runs it for a workbook dragged onto it, or, double-clicked, builds a fresh
development workbook from the template at `test-results\K-LCR_Development.xlsm`;
`Sync-KLCR-VBA-Downloads.cmd` imports the modules found in a folder instead. With `-FromTemplate` it first builds the
workbook from the template. It needs Windows Excel and *Trust access to the
VBA project object model*; the procedure, its safeguards and its exit codes
are in [INSTALLATION.md](../INSTALLATION.md#synchronizing-vba).

It skips homes that do not exist yet, stops before opening Excel when a
source component is missing from the manifest, imports forms from the
repository only and never runs the VBA. A development synchronization also
prepares the evidence folder of an Excel run: it exports the workbook's
modules and writes `candidate.txt` (below). No test runs it: it needs Windows
Excel. It ran on Windows Excel on 2026-12-11 (#14, #15).

<a id="excel-run-evidence"></a>

## 🧾 Excel run evidence

`check_excel_run.py` checks the folder that an Excel run of the neutral
harness leaves against the commit the workbook was built from, without
Excel: `candidate.txt` (the commit, a clean working tree and the manifest's
Git blob id), the modules exported back from the workbook, the four logs and
the verification report that `tests/host/TEST_LCR_Excel_Evidence.bas` saves,
the host record and the host state before and after the runs, and the input
evidence: the log of each unit suite of the API, the records of every folder
of `tests/contract` compared with `check_contract.py` and `expected.json` at
the commit, the timed large run, which it writes again with
`--write-large` and validates with `check_contract.py`, and the run on the
workbook's input sheets, whose files `sheet_route.py` writes from the commit's
template. It ends with
`excel-run: PASS`, `FAIL` or `NOT_RUN` (exit 0, 1 or 2); the procedure and
what each finding means are in
[INSTALLATION.md](../INSTALLATION.md#-recording-host-evidence).

```sh
python tools/check_excel_run.py test-results/excel-run --commit <commit>
```

`Run-KLCR-ExcelEvidence.ps1` (or `Run-KLCR-ExcelEvidence.cmd`, which runs it
with `-AllowVbomAccess` and the arguments it is given) records the whole run unattended on Windows Excel:
two synchronizations, the compile through the VBE, the harness run, the
input run on a large run folder it writes and removes, `host.txt` from what
it observed and the check, each Excel step under a time
limit that stops Excel instead of waiting on a dialog
([INSTALLATION.md](../INSTALLATION.md#unattended-run)). No test runs it: it
needs Windows Excel. It recorded the runs of 2026-12-11 (#15) and
2027-01-02 (#259).

`Run-KLCR-NumericsMeasure.ps1` measures in Excel how each candidate
arithmetic of the numerical policy (#262) sums 1,000,000 synthetic amounts:
it imports `LCR_API_Reconcile` and `tests/host/TEST_LCR_Numerics.bas` into a
new workbook that is never saved, runs the measurement unattended and writes
`test-results\numerics\numerics.log`. It measures arithmetic and validates no
calculation. No test runs it: it needs Windows Excel.

`Verify-KLCR-Branch.ps1` (or `Verify-KLCR-Branch.cmd`) runs the repository
checks of a branch of `origin`, and, without `-Quick`, the Excel run, in a
detached worktree of its own, keeps the results under
`test-results\verify\` and prints a summary to report
([INSTALLATION.md](../INSTALLATION.md#verifying-a-branch)).
`test_windows_launchers.py`, in `tool-tests`, checks that each `.cmd` names an
existing script and passes only parameters it declares; no test runs a
launcher.

It is not a gate of `check.py`: it needs a run recorded on Windows Excel
(#15). `test_check_excel_run.py`, in `tool-tests`, checks it on a
complete synthetic folder and on one change per rule; those logs are written
from the documented outcomes of the harness, not recorded in Excel.

`Run-KLCR-PrototypeRun.ps1` records the prototype's own calculation in Excel
at `8e6af0c`, the last commit that holds it, from outside the workbook (#255),
and `check_prototype_run.py` compares the log with `compute()` of
`lcr_spec.py` at that commit: the figures of `Results`, the rows of
`LineCalc`, the self-tests, the cases N1 to N6, the four buttons and the Excel
state around every step
([INSTALLATION.md](../INSTALLATION.md#prototype-run)). It is consistency with
the prototype's own model, not validation, and not a gate of `check.py`.
`test_check_prototype_run.py`, in `tool-tests`, checks it on a synthetic log
and on one change per rule; no test runs the script.

```sh
python tools/check_prototype_run.py test-results/prototype-run/prototype-run.log
```

## 🗂️ Issue triage

`check_issues.py` applies the issue rules of
[docs/GOVERNANCE.md](../docs/GOVERNANCE.md#-issues) to every open issue and
reports findings; it never changes an issue. The `Issue triage` workflow runs
it on issue events with a read-only token. Pull requests are not audited, but
their numbers are loaded so that a dependency section may name one as a
reference; it never counts as a prerequisite. The token therefore needs
`pull-requests: read` as well: without it the issues API omits pull requests.

```sh
GITHUB_TOKEN=<token with issues:read and pull-requests:read> python tools/check_issues.py --repository danielep71/K-LCR
python tools/check_issues.py --input issues.json --repo-name danielep71/K-LCR   # issues exported as GitHub REST JSON
python tools/check_issues.py --check-config        # forms, catalogue, label guide and Dependabot
```

The target end date is read from the Planning lines `Target end date:
YYYY-MM-DD` (an optional ` (Europe/Rome)` may follow; a list marker and bold
are allowed). Only when there is none is it read from the first line under the
forms' "Target end date" heading. Every date read must be a real calendar date,
all must be the same date, and it must be earlier than the due date of the
issue's milestone. The due date is the date part of the
milestone's `due_on`, in UTC. A closed milestone and a milestone without a due
date are findings. A target end date that has already passed is not.

The start date is read the same way, from the Planning lines `Start date:
YYYY-MM-DD` or else from the forms' "Start date" heading: it must be one real
calendar date, not after the target end date. A line that only mentions the
start date, such as `Start date recorded on ...`, is not one.

Exit code 0 means no findings, 1 means findings, 2 means the audit could not
run. Its rules are tested by `test_check_issues.py` in `tool-tests`.

## 📈 Traffic history

`traffic_history.py` keeps the repository's traffic beyond GitHub's 14-day
window, on the data-only `traffic-history` branch. The opt-in **Traffic
history** workflow runs it; operation, credentials and recovery are in
[docs/TRAFFIC.md](../docs/TRAFFIC.md). It reads only local files and needs no
token:

```sh
python tools/traffic_history.py init --data data
python tools/traffic_history.py merge --raw RAW --data data --collected-at 2026-11-05T06:17:00Z
python tools/traffic_history.py alert --data data --milestone-due 2026-11-20 --output alert.json
```

`init` creates missing history files with their headers; `merge` validates the
API responses and the stored files, then merges one collection idempotently
and rewrites the badge files; `alert` writes one alert issue when traffic
stands out, and needs `--milestone-due` only then (#232).
`test_traffic_history.py` covers the merge rules, refusals, badges and alerts,
and checks that an alert issue passes Issue triage.

## 🚀 Release tooling

`release.py` automates the tag and publication checks of
[RELEASING.md](../RELEASING.md), steps 5 and 6. It reads GitHub through the
GitHub CLI (`gh api`, REST only, and `gh attestation verify`), so it needs
`gh`, signed in; it never creates, changes or deletes anything on GitHub.

```sh
python tools/release.py rehearse --tag vX.Y.Z --commit FULL_SHA --message-file MESSAGE
python tools/release.py check-tag --tag vX.Y.Z
python tools/release.py bundle --commit FULL_SHA --version X.Y.Z --output dist
python tools/release.py verify --tag vX.Y.Z
```

- `check-tag` refuses a tag unless it is annotated and named `vX.Y.Z` with a
  message starting `vX.Y.Z - `; `X.Y.Z` is the newest dated release of
  `CHANGELOG.md` and the content of `VERSION` at the tagged commit; the
  commit is on `main`; the message names it on its `Candidate` line and has a
  `Deviations:` line; and a `Repository integrity` check run by GitHub
  Actions succeeded on it. The workflow also passes `--expect-commit`,
  `--notes` and `--github-output`.
- `rehearse` runs the same checks on a commit and a message file, with no
  tag, so a non-release ref shows each refusal.
- `bundle` writes `K-LCR-X.Y.Z-source.tar.gz` from `git archive` of the
  commit, gzipped with no file name and a zero time stamp, and `SHA256SUMS`.
  It archives the commit twice and stops unless both are identical.
- `verify` checks a published release: the tag checks; the release is
  published, titled with the tag's first line and names the candidate in
  its notes; its assets are exactly the bundle and `SHA256SUMS`, with
  matching hashes; each asset has an attestation from
  `.github/workflows/release.yml` for that tag; and the milestone whose
  title starts with `vX.Y.Z - ` is closed with no open issue.

Exit code 0 means PASS, 1 a refusal and 2 a command that could not run.

The **Release draft** workflow (`.github/workflows/release.yml`) runs on a
pushed `v*` tag. Its jobs run in order: `check` (contents and checks: read)
runs `check-tag`; `build` (contents: read, id-token and attestations: write)
runs `bundle` and attests both files with
`actions/attest-build-provenance`; `draft` (contents: write) checks the
files against `SHA256SUMS`, refuses when the tag already has a release and
runs `gh release create --draft --verify-tag`. `draft` uses no action but
`actions/download-artifact` and runs no repository code.

`test_release.py` covers each refusal of `check-tag` and `verify` against a
fake API, the notes, and two byte-identical bundles from a temporary
repository. What it cannot show: a run on a real tag, a published release
and a real attestation. The first release is their first run.

## 🔧 Tool versions

| Tool | Version | Source |
| --- | --- | --- |
| Python | 3.13.18 | `actions/setup-python`, the same exact version in every workflow |
| Node.js | 22.23.5 | `actions/setup-node` |
| Ruff, mypy, PyYAML, openpyxl, types-openpyxl | 0.17.7, 2.4.1, 6.0.4, 3.1.5, 3.1.5.20261204 | `tools/requirements-quality-ci.txt`, hash-locked for CPython 3.13 on Linux x86_64 and Windows x86_64 |
| actionlint | 1.7.12 | Release archive verified by SHA-256 in the workflow |

Install the same quality tools locally, on CPython 3.13 and Linux x86_64 or
Windows x86_64 ([INSTALLATION.md](../INSTALLATION.md#developer-setup-windows)
gives the Windows commands):

```sh
python -m pip install --only-binary=:all: --require-hashes -r tools/requirements-quality-ci.txt
```

On another platform, install the same versions without the lock
(`pip install ruff==0.17.7 mypy==2.4.1 pyyaml==6.0.4 openpyxl==3.1.5 types-openpyxl==3.1.5.20261204`);
CI remains the reference run.
actionlint is available from its
[1.7.12 release](https://github.com/rhysd/actionlint/releases/tag/v1.7.12).

## ☁️ Continuous integration

`.github/workflows/repository-integrity.yml` runs `python tools/check.py --ci`
on every pull request, whatever its base (one stacked on a task branch
included), on every push to `main` or `release/**` and on manual dispatch. A
push to a task branch runs nothing, so it never duplicates its pull request
run. It has no path filter, so its `Repository integrity` job reports on every
pull request and is the required check of both rulesets.

- The job checks out the exact commit under review without persisting
  credentials and verifies that `HEAD` is that commit. For a pull request this
  is GitHub's test merge of the head into the base.
- The token is read-only (`contents: read`); the job has no write permission,
  secret, approval or merge step.
- Every action is pinned to a full commit SHA.
- The Markdown report is added to the job summary, and `test-results/` is
  uploaded as the artifact `repository-integrity-<sha>-<run>-<attempt>`,
  **retained for 30 days**.
- Its only downloads are the pinned actions, the locked Python wheels and the
  actionlint archive.

## 📦 Dependency updates

`.github/dependabot.yml` proposes weekly updates to the pinned GitHub Actions
and, separately, to the hash-locked Ruff/mypy/PyYAML/openpyxl requirements
(`tools/requirements-quality-ci.txt`, releases at least 14 days old). Each
ecosystem's updates are grouped into one pull request against the active
release branch, with the `ci` and `P3` labels and danielep71 as assignee. Dependabot reads this file
from the default branch, `main`, so a change to it takes effect once it is
integrated into `main`. When a new release branch is opened, update its
`target-branch`.

Dependabot security updates ignore `target-branch`: their pull requests target
`main` and arrive without the `ci`/`P3` labels and the assignee above. I label
and assign them by hand during triage, review the final head myself and merge
into `main` only with my approval, then sync the release branch
([docs/GOVERNANCE.md](../docs/GOVERNANCE.md), Repository settings).

Nothing merges automatically. Before merging an update:

1. Read the release notes between the old and new versions of each action
   or package.
2. For an action, check that each new pin is a full SHA that the upstream tag
   points to. For a Python package, check that every new `--hash` matches the
   wheel published on PyPI and that the file still installs with
   `--only-binary=:all: --require-hashes`.
3. Wait for `Repository integrity` to pass on the pull request: it installs
   the updated requirements and runs Ruff and mypy, and actionlint checks the
   updated workflows.
4. Review the final diff and head SHA yourself: the automated code reviewer
   does not review bot-authored pull requests
   ([docs/GOVERNANCE.md](../docs/GOVERNANCE.md#-task-integration-and-review)).

Dependabot does not update the Python and Node.js versions of the workflows.
`workflow-invariants` refuses a floating version such as `3.13` or `22`, so a
new patch release reaches CI only through a reviewed change: update every
`python-version` (or `node-version`) together, keeping Python on 3.13, the
version the hash-locked wheels cover, and update the table above. `tool-tests`
fails while the table or the `pip install` command names another version than
the lock file or the workflows.

Dependabot does not update the actionlint version or checksum in
`.github/workflows/repository-integrity.yml`. Update it by hand: choose a
release at least two weeks old and compare its SHA-256 with the release's
checksums file. Dependabot's pip updates list a hash for every published
wheel, not only the CPython 3.13 wheels this file pins: for Linux x86_64 and,
where it differs, for Windows x86_64 (#355). To keep that format, update the
Python requirements by hand: download the wheels for CPython 3.13 on both
platforms and compare every SHA-256 with PyPI.

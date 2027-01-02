# 📦 Installation and developer setup

[![Host: Windows 64-bit target](https://img.shields.io/badge/Host-Windows_64--bit_target-217346?style=flat-square)](#host-matrix)
[![Excel evidence: PASS 2027-01-02](https://img.shields.io/badge/Excel_evidence-PASS_2027--01--02-2ea44f?style=flat-square)](#host-matrix)
[![Developer setup: Verified](https://img.shields.io/badge/Developer_setup-Verified_2026--11--09-2ea44f?style=flat-square)](#verified-setup)

K-LCR holds repository setup, contracts, static checks, a neutral test
harness and a [prototype workbook](docs/PROTOTYPE.md) whose source and
macro-free template are tracked. On 2026-12-11 its VBA was imported,
compiled and run in Excel on one host, with the neutral harness ending each of
its modes as required, and on 2027-01-02 the input validator of the input
contract ran there too, on run folders and on the workbook's input sheets
([host matrix](#host-matrix)); no LCR calculation is validated, and no
workbook is released. This page says which hosts are
intended and which are tested, how to set up the repository checks, and how
to build a workbook and record a run. Every step is marked **verified** (run
and recorded) or **not executed** (planned, never run).

<a id="host-matrix"></a>

## 🖥️ Host matrix

| Host | Intended status | Tested status |
| --- | --- | --- |
| Windows desktop Microsoft 365 Excel, 64-bit | Supported target | **Tested** on 2026-12-11 at `315c898`: Microsoft Excel 16.0 build 20527, 64-bit, VBA7; Windows 11 Enterprise 25H2, OS build 26200.9974; Italian locale. Build from the template, a second synchronization, compile, harness run and check: `excel-run: PASS` ([recorded run](https://github.com/danielep71/K-LCR/issues/15#issuecomment-7623271622), #15). **Tested** again on 2027-01-02 at `8e6af0c`: Microsoft Excel 16.0 build 20625, 64-bit, VBA7; Windows 11 Enterprise 25H2, OS build 26200.10251; decimal comma. The harness, the six unit suites of the API, the 8 folders of `tests/contract` and a flows.csv of 1,000,000 records (read in 0.1 s, validated in 250.8 s, peak working set 1,067 MiB): `excel-run: PASS` ([recorded run](https://github.com/danielep71/K-LCR/issues/259#issuecomment-8303446550), #259), and the same day on the same host at `bc725d5` with the input sheets: 14 records written from them as the reference writes them, the same suites and folders, and the flows.csv of 1,000,000 records (read in 0.1 s, validated in 122.6 s, peak working set 1,074 MiB): `excel-run: PASS` ([recorded run](https://github.com/danielep71/K-LCR/issues/259#issuecomment-8304945257), #259) |
| Windows desktop Excel, 32-bit | Outside the initial target; its `#If` branches are checked statically | Not tested |
| macOS, web, mobile or older Excel | Outside the initial target | Not tested |

A host becomes **supported** only after a recorded run on it (#15), and
stays so for the build recorded; record a run again on a new Excel build. The
intended baseline uses the standard VBA, Excel and Office references of a new
desktop workbook; any other library or COM object needs a reviewed exception
([static checks](docs/VBA_HOUSE_STYLE.md#-static-checks)) and a host test.

## 📥 Get the source

Verified on 2026-11-09 ([Verified setup](#verified-setup)). Clone the
repository, switch to the active release branch and note
the exact commit you are working on:

```sh
git clone https://github.com/danielep71/K-LCR.git
cd K-LCR
git switch release/0.3.0
git rev-parse HEAD
git status --short
```

`git status --short` prints nothing on a fresh clone. Read
[source-control conventions](docs/SOURCE_CONTROL.md),
[governance](docs/GOVERNANCE.md) and [CONTRIBUTING.md](CONTRIBUTING.md)
before changing anything.

<a id="developer-setup"></a>

## 🛠️ Developer setup

Verified on Linux on 2026-11-09 ([Verified setup](#verified-setup)), before
openpyxl, its type stubs and the `vba-manifest` gate were added: those have
passed in CI, not in a new fresh-clone run. The repository checks need:

| Tool | Version | Used by |
| --- | --- | --- |
| Git | Any recent version | Every check reads the Git index |
| Python | 3.13 | `tools/check.py` and its gates |
| Ruff, mypy, PyYAML, openpyxl | The hash-locked versions in `tools/requirements-quality-ci.txt` | `ruff`, `ruff-complexity-probe`, `mypy`, `mypy-strict-probe`, `issue-config`, `workflow-invariants`; openpyxl and its type stubs for `mypy` and the template test in `tool-tests` |
| Node.js | 22 | The label scripts in `.github/scripts/`, and the `issue-config` gate |
| actionlint | 1.7.12 | Workflow syntax |

`tools/check.py` itself needs only the Python standard library. LibreOffice
is optional: only the prototype's workbook builder, its smoke test and
`tools/preview.py` use it ([docs/PROTOTYPE.md](docs/PROTOTYPE.md)), the checks
never do, and a run in it
is not evidence for Excel.

On Linux, from the repository root (on Windows, see
[On Windows](#developer-setup-windows) below):

1. Create a virtual environment and install the Python quality tools. The
   hashes cover CPython 3.13 on Linux x86_64, as in CI, and on Windows
   x86_64. Git ignores `.venv/`, so it does not make the working tree dirty:

   ```sh
   python3 -m venv .venv
   . .venv/bin/activate
   python -m pip install --only-binary=:all: --require-hashes -r tools/requirements-quality-ci.txt
   ```

2. Install actionlint 1.7.12 in a folder next to the repository, never inside
   it: an archive or binary left in the checkout makes the working tree dirty
   and `--ci` fails. Check the archive against the SHA-256 that
   `.github/workflows/repository-integrity.yml` pins. On Linux x86_64, from
   the repository root:

   ```sh
   mkdir -p ../klcr-tools
   curl -fsSL -o ../klcr-tools/actionlint.tar.gz \
     https://github.com/rhysd/actionlint/releases/download/v1.7.12/actionlint_1.7.12_linux_amd64.tar.gz
   printf '%s  %s\n' 8aca8db96f1b94770f1b0d72b6dddcb1ebb8123cb3712530b08cc387b349a3d8 \
     ../klcr-tools/actionlint.tar.gz | sha256sum --check --strict
   tar --no-same-owner -xzf ../klcr-tools/actionlint.tar.gz -C ../klcr-tools actionlint
   export PATH="$(cd ../klcr-tools && pwd):$PATH"
   ```

3. Check that `node --version` prints `v22`.

4. Run every gate:

   ```sh
   python tools/check.py --ci
   ```

<a id="developer-setup-windows"></a>

### On Windows

The same tools, in Windows PowerShell 5.1 from the repository root (#355).
Install Git for Windows and Python 3.13 for Windows x86_64 (with the `py`
launcher) first. Node.js and actionlint are unpacked from their archives into
`..\klcr-tools`, next to the checkout, with no installer and no
administrator rights:

```powershell
py -3.13 -m venv .venv
.\.venv\Scripts\python.exe -m pip install --only-binary=:all: --require-hashes -r tools\requirements-quality-ci.txt
New-Item -ItemType Directory -Force -Path ..\klcr-tools | Out-Null
Invoke-WebRequest -UseBasicParsing -OutFile ..\klcr-tools\actionlint.zip `
  -Uri https://github.com/rhysd/actionlint/releases/download/v1.7.12/actionlint_1.7.12_windows_amd64.zip
if ((Get-FileHash -Algorithm SHA256 ..\klcr-tools\actionlint.zip).Hash -ne
    '6e7241b51e6817ea6a047693d8e6fed13b31819c9a0dd6c5a726e1592d22f6e9') { throw 'actionlint.zip: SHA-256 mismatch' }
Expand-Archive -Force -Path ..\klcr-tools\actionlint.zip -DestinationPath ..\klcr-tools\actionlint
Invoke-WebRequest -UseBasicParsing -OutFile ..\klcr-tools\node.zip -Uri https://nodejs.org/dist/v22.23.5/node-v22.23.5-win-x64.zip
if ((Get-FileHash -Algorithm SHA256 ..\klcr-tools\node.zip).Hash -ne
    '4a191082e9706866830379d577d2cc8a50c776fcd9436a8d061b063ed0d9a0e3') { throw 'node.zip: SHA-256 mismatch' }
Expand-Archive -Force -Path ..\klcr-tools\node.zip -DestinationPath ..\klcr-tools
$env:PATH = (Resolve-Path ..\klcr-tools\node-v22.23.5-win-x64).Path + ';' + (Resolve-Path ..\klcr-tools\actionlint).Path + ';' + (Resolve-Path .venv\Scripts).Path + ';' + $env:PATH
node --version
.\.venv\Scripts\python.exe tools\check.py --ci
```

The SHA-256 values are those of the actionlint release's checksums file and
of the Node.js release's `SHASUMS256.txt`; 22.23.5 is the Node.js version of
CI. `node --version` must print `v22.23.5`. The `PATH` change lasts for the
PowerShell session: repeat that line in a new one. `tools\Verify-KLCR-Branch.ps1` uses the checkout's
`.venv` by itself and puts its folder first on `PATH`; Node.js and actionlint
must be on `PATH` when it starts. When a tool is missing, `check.py` ends with
a line naming every missing tool, and the summary of `Verify-KLCR-Branch`
repeats it. `check.py` runs mypy as `python -m mypy`, never through the
`mypy.exe` launcher that pip writes in `.venv\Scripts`: a Windows security
policy can refuse to start that launcher with "Access is denied".

| Mode | Result |
| --- | --- |
| *(default)* | Runs every gate; a missing tool is **NOT RUN** and fails the run |
| `--allow-missing` | Reports missing tools and ends **INCOMPLETE** with exit code 0. An incomplete run is never a pass; use it only to diagnose a setup |
| `--ci` | Also requires a clean checkout, as CI does |

The reports go to `test-results/`, which Git ignores:
`repository-integrity.json` names the candidate SHA, the mode, whether the tree
was dirty, each gate's result and the tool versions. The gates are listed in
[tools/README.md](tools/README.md#-gates). These checks need no Excel and
demonstrate no VBA behaviour and no LCR calculation.

<a id="verified-setup"></a>

## ✅ Verified setup

I ran the shell blocks of *Get the source* and *Developer setup*, extracted verbatim from this page, in a new empty folder: on 2026-11-05 for #19, and again for the documentation audit (#22) after the `binaries` gate was added; on 2026-11-09 for the update of Ruff and mypy (#156). The table records the third run:

| Item | Value |
| --- | --- |
| Commit | `7afec586713d1a62f3c04679c9ffe293c09b8b5e`, the head of the pull request that updates the tools (#158), checked out in place of the release branch (earlier runs: `a8784cb` with 20 gates, `fc98b17` with 21) |
| System | Ubuntu 24.04.5 LTS, Linux x86_64 |
| Tools | Git 2.43.0, Python 3.13.17, Node.js 22.22.0, actionlint 1.7.12, Ruff 0.17.2, mypy 2.4.0, PyYAML 6.0.3 |
| Fresh clone | `git status --short` printed nothing, before and after the setup; the virtual environment is ignored and actionlint sits in `../klcr-tools` |
| actionlint archive | `sha256sum --check --strict` printed `OK` (on 2026-11-05 a first attempt stopped at the download with HTTP 504, and the repeated run passed) |
| `python tools/check.py --ci` | All 21 gates PASS; exit code 0; the report names the commit, mode `ci`, `dirty: false`, status `pass` |
| Without actionlint on `PATH` | With `--ci`: `actionlint: NOT RUN`, overall FAIL, exit code 1; with `--allow-missing` instead (the two options exclude each other), INCOMPLETE and exit code 0 |
| With an untracked file and `--ci` | "working tree is dirty: --ci requires a clean checkout", FAIL, exit code 1 |

**Windows:** on 2026-12-28 I ran the commands of [On Windows](#developer-setup-windows)
on a Windows desktop with Windows PowerShell 5.1 and Python 3.13.1, at
`b9e02f67692e77b84a8049fb60dabe1568ea6748`, the head of the pull request of
#355 before this record: `pip` installed the lock with `--require-hashes`,
both archive hashes matched, and `python tools/check.py --ci` passed all 22
gates (the count then; the gate table of [tools/README.md](tools/README.md) is current). The tool tests took 136 to 146 s there, against 364 s on
`release/0.3.0` before #355 (16 s on Linux); they start a Git process for
each temporary repository, which costs more on Windows.

**Not executed:** the developer setup on macOS. Of the Excel
steps below, the unattended run and the synchronization it calls are verified
on the host of the [host matrix](#host-matrix); the manual routes are not
executed.

## 🧯 Troubleshooting

| Symptom | Cause and fix |
| --- | --- |
| `pip` refuses a package with "hashes are required" or finds no matching distribution | The hashes cover CPython 3.13 on Linux x86_64 and Windows x86_64 only. Use one of those, WSL or a Linux container. Installing the same versions without `--require-hashes` works elsewhere, but is not hash-verified: never use it to produce evidence. |
| A gate reports **NOT RUN** | Its tool is missing or not on `PATH` (Ruff, mypy, Node.js or actionlint): the last lines of `check.py` name it. Install it as above. Without PyYAML, `issue-config` and `workflow-invariants` are NOT RUN locally and fail in CI; the tool tests that need PyYAML or Node.js are skipped locally and fail on GitHub Actions. |
| `check.py` stops with "git is not installed or not on PATH" | Install Git, or put it on `PATH`: the checks read the commit and the working tree with it. |
| The run ends **INCOMPLETE** | It ran with `--allow-missing`. Install the missing tools and run again without it: INCOMPLETE is never a pass. |
| "working tree is dirty" with `--ci` | A file is modified or untracked, such as a downloaded tool archive. Commit, stash or remove it, and keep tools outside the checkout; generated reports belong in the ignored `test-results/`. |
| `tracked-text` fails on CR, trailing white space or a missing final newline | Fix the file named in the finding. VBA exports are stored with LF and checked out with CRLF by `.gitattributes`: do not change the line-ending settings. |
| `changelog` fails on a shallow checkout | Clone with full history, or run `git fetch --unshallow --tags`. |

## 🔐 Excel prerequisites

Verified on 2026-12-11 by the unattended run (#15), with `-AllowVbomAccess`.
Building and running the prototype workbook on Windows needs:

- desktop Excel 64-bit, with macros allowed only for the workbook you build
  from the candidate, never by lowering the security of other workbooks;
- **Trust access to the VBA project object model**, in Trust Center >
  Macro Settings, only for `tools/Sync-KLCR-VBA.ps1` and only as your
  organization's policy allows; switch it off again afterwards;
- a downloaded workbook unblocked only after its SHA-256 matches the recorded
  one (File Properties > Unblock), as your organisation's policy allows;
- no add-in, reference or COM library beyond the standard references, unless a
  reviewed exception names it.

## 📥 Importing VBA into Excel

The synchronization script is verified on 2026-12-11: the unattended run of
#15 ran it twice, as a development synchronization from the template and again
on the same workbook. The manual route, `-SourceDir` and a production
synchronization are not executed.

Every workbook is built from the macro-free template
`src/workbook/LCR_Template.xlsx`. The repository stays the source: never
commit a macro-enabled workbook; build it outside the checkout or under the
ignored `test-results/`.

`tools/vba-projects.json` lists the components of each workbook, and the
`vba-manifest` gate keeps it equal to the tracked components:

| Workbook | Components |
| --- | --- |
| Production | Every standard and class module under `src/`. The **Self-test** button on `Results` calls `TEST_Engine`, which only the development workbook holds |
| Development | The production components and every component under `tests/`: the prototype's self-test and the neutral harness with its example suite |
| Both | The document modules of `src/workbook/` (`ThisWorkbook`, `sh<Sheet>`), whose code replaces the code of the existing workbook and sheet objects |

### By hand

This route needs no special Excel setting.

1. Copy the template to a new file; never work on a user workbook.
2. In the VBE (Alt+F11), use File > Import File for each `.bas` and `.cls`
   module of the workbook you are building. For a document module, paste its
   code below the existing `Option Explicit` of the matching object instead
   of importing it; the prototype's document modules hold nothing else.
3. Debug > Compile VBAProject, and save as `.xlsm`.

<a id="synchronizing-vba"></a>

### With the synchronization script (optional)

`tools/Sync-KLCR-VBA.ps1` does step 2 for you. It needs **Trust access to
the VBA project object model** ([Excel prerequisites](#-excel-prerequisites)),
which the manual route does not. With the workbook closed, drag the `.xlsm`
onto `tools/Sync-KLCR-VBA.cmd`, or run:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-KLCR-VBA.ps1 -WorkbookPath "C:\path\K-LCR.xlsm" -Mode Development
```

Double-clicked, with no workbook dragged onto it, `tools/Sync-KLCR-VBA.cmd`
builds a fresh development workbook from the template instead, at
`test-results\K-LCR_Development.xlsm`, replaced on every run
(`-Mode Development -FromTemplate -IncludeSheets`); a dragged workbook is
synchronized as it is and never rebuilt.

| It does | Details |
| --- | --- |
| Imports the components of one workbook | `-Mode Production` or `-Mode Development`, as listed in `tools/vba-projects.json`. Without `-Mode` it asks. A component found under a source folder but missing from the manifest stops it before Excel is opened. |
| Replaces document-module code, if you agree | It asks, unless `-IncludeSheets` or `-SkipSheets` answers; the workbook's sheet objects are kept. |
| Builds the workbook | `-FromTemplate` saves the template as an `.xlsm` at `-WorkbookPath`, replacing a file of that name, before the synchronization, so the sheets are the current template's. |
| Imports from a folder | `-SourceDir` (or `tools/Sync-KLCR-VBA-Downloads.cmd`, which asks for one and defaults to `Downloads`) takes only the `.bas` and `.cls` files found there, by their `Attribute VB_Name`, after listing them for confirmation. A new standard module is taken only with a project prefix (`CORE_`, `LCR_`, `M_`, `TEST_`). |
| Prepares an Excel run's evidence | A `-Mode Development` synchronization, after saving, empties the evidence folder `test-results\excel-run` (or `-EvidenceDir`) of an earlier run's files, exports every module of the workbook into its `exported\` folder and writes `candidate.txt` with Git: the commit, whether the working tree had local changes, and the Git blob id of `tools/vba-projects.json`. Without Git it writes no `candidate.txt` and warns. Production and `-SourceDir` synchronizations leave the folder alone ([Recording host evidence](#-recording-host-evidence)). |
| Protects the workbook | A backup copy first, removed after a successful save; `-NoBackup` skips it, and `-FromTemplate` takes none because it replaces the file at `-WorkbookPath`. It writes no cells, formulas, names or formatting, and before saving it checks that no sheet was added, removed, renamed or reordered. The workbook is closed unsaved on any error. `-Visible` shows the Excel window. |

It writes no tracked file and never runs the VBA. After it, compile as in
step 3.

**Exit codes and recovery:**

| Exit code | Meaning | What to do |
| --- | --- | --- |
| 0 | Synchronized and saved; the backup is removed | Compile and run what you need |
| 1 | Failed: the workbook was closed without saving | The message names the cause. If a backup was taken, its path is printed and it is kept beside the workbook (`<name>.pre-vba-sync.<timestamp>.xlsm`): the workbook itself is unchanged, so remove the backup once you have checked that. With `-NoBackup` there is no copy. With `-FromTemplate` a workbook that was at that path is gone and the file there is the template saved as `.xlsm`: run again, or rebuild it |
| 2 | Cancelled, or nothing to import: the workbook was not changed | Nothing |

A synchronization that runs twice imports the same components twice and
leaves the same project: standard and class modules are removed and imported
again, document-module code is replaced, and the sheet structure is checked
before saving. On 2026-12-11 (#14, #15) the second development
synchronization of the same workbook succeeded, its sheet check passed, and
the modules exported after it equal the commit's files. The preservation of
cells, formats and names was not measured: the script writes none of them.

<a id="exporting-changes-back"></a>

### Exporting changes back

1. In the VBE, right-click each changed component > **Export File**, and save
   it over its file in the checkout, in the same folder. For a document
   module, copy its code back into the matching `src/workbook/` file below
   the existing `Attribute` lines instead.
2. Review `git diff`. The VBE changes the capitalization of an identifier
   everywhere it appears when one declaration changes case; revert case-only
   changes you did not intend. Check that no non-ASCII character was
   introduced ([export compatibility](docs/VBA_HOUSE_STYLE.md#-export-compatibility-and-host-evidence)).
3. A new component goes into `tools/vba-projects.json` too, or the
   `vba-manifest` gate fails.
4. Run `python tools/check.py`. Its `vba-*` gates check the exported files
   statically; they do not replace compiling in Excel.
5. Commit. Git stores the files with LF; nothing is converted by hand.

Exported files keep the VBE's header lines (`VERSION`, `BEGIN ... END`,
`Attribute`). Never edit or remove them when reformatting.

## 🧾 Recording host evidence

Verified on 2026-12-11 with the unattended route at `315c898` ([recorded run](https://github.com/danielep71/K-LCR/issues/15#issuecomment-7623271622)). A
recorded run is the
evidence that one commit's VBA was imported, compiled and run in Excel, with
the neutral harness of [TEST_HARNESS.md](docs/methodology/TEST_HARNESS.md)
ending each of its four modes as documented. It needs no self-hosted runner
and no change to the macro-security level beyond the
[Excel prerequisites](#-excel-prerequisites).

<a id="unattended-run"></a>

### Unattended, with one command

From a clean checkout of the candidate (`git switch --detach <commit>`),
with Excel closed, double-click `tools\Run-KLCR-ExcelEvidence.cmd`, or run:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Run-KLCR-ExcelEvidence.ps1 -AllowVbomAccess
```

It does steps 1 to 6 below without a prompt, a dialog or a file written by
hand:

- it builds the workbook from the template and synchronizes it a second time
  (the round trip of #14);
- in its own Excel instance, with macros enabled for that instance only, it
  compiles the VBA project with the VBE's **Debug > Compile** command and
  runs `SaveHarnessEvidence`;
- it writes the large run folder `test-results\excel-run-large` with
  `check_excel_run.py --write-large` and runs `SaveInputEvidence` (step 4b),
  then reads the peak working set of the Excel process;
- it writes `host.txt` from what it observed: the Windows build from the
  registry, the project's references, the compile result and the peak
  working set;
- it closes Excel without saving, removes the large run folder and runs
  `check_excel_run.py`.

`-AllowVbomAccess` turns on *Trust access to the VBA project object model*
for the run and restores the previous value afterwards, also on failure;
without it the setting must already be on, and a policy value wins over
both. Each Excel step has a limit (`-TimeoutSeconds`, default 600; the
input step `-InputTimeoutSeconds`, default 7200): a dialog
that would block the run, such as a compile error, ends that step with a
recorded failure, and Excel is stopped. The report is saved as
`test-results\excel-run-report.txt`, and the launcher opens it. The exit code
is the check's (0 `PASS`, 1 `FAIL`, 2 `NOT_RUN`), or 1 when a step failed
before it. Then do step 7. It ran on 2026-12-11 (#15); its first attempt
stopped on an exit code it could not read, fixed in #220. The launcher passes
its arguments to the script, for example `-TimeoutSeconds 900`, always adds
`-AllowVbomAccess` (do not repeat it), and waits for a key before closing.

<a id="verifying-a-branch"></a>

### A branch of origin, in one step

`tools\Verify-KLCR-Branch.cmd` checks out a branch of `origin`, such as the
head of a pull request, and runs its checks without touching the checkout it
starts from. Give the branch, and `quick` for the repository checks only, or
double-click it and answer the two questions:

```powershell
tools\Verify-KLCR-Branch.cmd feat/252-windows-launchers quick
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Verify-KLCR-Branch.ps1 -Branch release/0.3.0
```

| It does | Details |
| --- | --- |
| Fetches the branch and fixes its commit | `git fetch origin <branch>`, then the full SHA of `origin/<branch>` |
| Works in a worktree of its own | A detached worktree of that commit next to the checkout, `K-LCR-verify-<12 characters of the SHA>`; the checkout, its branch and its local changes stay as they are |
| Runs the repository checks | `python tools/check.py --ci` in the worktree; `-AllowMissing` runs `--allow-missing` instead, which ends INCOMPLETE, never PASS. Python is `-Python`, else the checkout's `.venv\Scripts\python.exe`, else `py -3`, else `python`; a Python given as a file puts its folder first on `PATH` during the checks, so its Ruff and mypy are used |
| Records the Excel run, unless `-Quick` | The worktree's `Run-KLCR-ExcelEvidence.ps1 -AllowVbomAccess`, with `-TimeoutSeconds` (default 600) |
| Keeps the results | Copies the worktree's `test-results` into the checkout's ignored `test-results\verify\<branch>-<SHA>\` with `summary.txt`, then removes the worktree unless `-KeepWorktree` |
| Prints a summary to report | Branch, full SHA, mode, each result and the exit code: 0 every step that ran passed, 1 a step failed, 2 nothing failed but a step did not run or was INCOMPLETE or `NOT_RUN` |

A worktree of the same commit that an earlier run left with `-KeepWorktree`
must be removed first, with `git worktree remove`. The quick mode ran on Linux
with PowerShell 7 on 2026-12-27 (#252).

### Step by step

1. **Fix the candidate.** In a clone with no local changes
   (`git status --short` prints nothing), run `git switch --detach <commit>`,
   then `git rev-parse HEAD` for the full SHA.
2. **Build a development workbook and its evidence folder** from that
   checkout:
   - **With the script:** run
     `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Sync-KLCR-VBA.ps1 -WorkbookPath ".\test-results\K-LCR_Development.xlsm" -FromTemplate -Mode Development -IncludeSheets`.
     It prepares `test-results\excel-run\` (or `-EvidenceDir`): the
     modules exported into `exported\` and `candidate.txt`.
   - **By hand:** build it as in [By hand](#by-hand), with every component.
     In an empty folder, export each module into `exported\` under its own
     name (VBE: right-click > **Export File**, the sheet and `ThisWorkbook`
     modules included), without editing it, and write `candidate.txt`:

     ```text
     commit=<the output of git rev-parse HEAD>
     worktree=clean
     manifest=<the output of git rev-parse HEAD:tools/vba-projects.json>
     ```

3. **Compile** with **Debug > Compile VBAProject**, and note whether it
   completed or the message it gave.
4. **Run.** In the Immediate window type, with the full path of the folder
   and no trailing backslash:

   ```text
   TEST_LCR_Excel_Evidence.SaveHarnessEvidence "C:\path\to\test-results\excel-run"
   ```

   It refuses a folder without `candidate.txt`, removes an earlier run's
   files, runs the example suite in its four modes and saves `normal.log`,
   `injected.log`, `skipped.log` and `cleanup.log`, then the report of
   `VerifyExampleModes` (`verification.txt`), the host (`environment.txt`)
   and the host state before and after the runs (`host-state.txt`). Each mode
   prints `SAVED=<mode>; error=<number>`: `0` for `NORMAL`, `-2147217439`
   (`ERR_TEST_FAILED`) for the three deliberate modes; the run ends with
   `EVIDENCE=saved; files=7; cleanup=PASS`. The errors are printed, not
   raised, so that every file is written.

   **4b. Run the input evidence.** Write the large run folder, outside the
   evidence folder:

   ```sh
   python tools/check_excel_run.py --write-large test-results/excel-run-large
   ```

   It copies `run.csv` and `assets.csv` of `tests/contract/eu-valid` and
   writes a `flows.csv` of 1,000,000 records, about 62 MB. Then type in the
   Immediate window, with full paths and no trailing backslash:

   ```text
   TEST_LCR_Excel_Evidence.SaveInputEvidence "C:\path\to\test-results\excel-run", "C:\path\to\K-LCR\tests\contract", "C:\path\to\test-results\excel-run-large"
   ```

   It runs the six unit suites of the API and saves `unit-<suite>.log` for
   each, then reads every folder of `tests\contract` from disk, validates it
   and saves its findings, totals, digests and fingerprint in `contract.log`,
   then does the same for the large run folder in `large.log`, with the
   milliseconds taken to read it (`read_ms`) and to validate it
   (`validate_ms`), and for the run on the workbook's own input sheets,
   written out as files, in `sheets.log`. It prints `SAVED=<suite>; error=0`
   for each suite and ends with `EVIDENCE=saved; files=9`. Delete the large run folder
   afterwards.
5. **Write `host.txt`** in the folder:

   ```text
   windows=Windows 11 Pro, version 24H2, OS build 26100.4061
   references=Visual Basic For Applications; Microsoft Excel 16.0 Object Library; OLE Automation; Microsoft Office 16.0 Object Library
   compile=PASS
   ```

   `windows` is what `winver` shows. `references` lists the boxes ticked in
   **Tools > References**, separated by `; `. `compile` is `PASS` only if
   step 3 reported no error; otherwise it is the message. An optional
   `memory=` line records the peak working set of Excel after step 4b, as
   **Task Manager > Details** shows it in the *Peak working set* column; the
   check prints it and requires nothing of it.
6. **Check** the folder against the commit, with Python 3.12 or later and Git,
   on Windows or from a Linux checkout that holds a copy of the folder:

   ```sh
   python tools/check_excel_run.py test-results/excel-run --commit <commit>
   ```

   It must end with `excel-run: PASS`. It prints the commit, the host, how
   each mode ended, each unit suite, the findings of each contract folder
   next to those of `expected.json`, the large run with its times, and the
   Git blob id of every component and of the manifest. It writes the large
   run folder again in a temporary folder and validates it with
   `check_contract.py`, which takes about half a minute.
7. **Record.** Copy the report into the issue or pull request, and the
   commit, the Excel build and the Windows build into the
   [host matrix](#host-matrix). The logs stay outside Git.

The files hold no machine name, user or path: `environment.txt` has the
Excel name, version and build, `Application.OperatingSystem`, the Office
bitness, the VBA generation and the locale's decimal separator and country
code. `check_excel_run.py` reads only the folder and the commit:

| It fails when | Because |
| --- | --- |
| `candidate.txt` is missing, names another commit, a working tree with local changes or another manifest | The evidence is stale or not bound to this commit |
| An exported module differs from the commit's file, or one is missing or extra; a sheet or `ThisWorkbook` module is compared by its code, without its header and `Attribute` lines | The workbook was not built from that commit (the synchronization round trip) |
| A log is missing or empty, holds more than one run, or a line is not a `KEY=value` record | The log is incomplete |
| A record is missing, extra or out of the order in which the commit's suite writes it in that mode, or a field differs from it | The run did not execute the suite as written |
| The counts disagree with one another or with the records they count, or a compared number is not finite | The log is inconsistent |
| A failure lacks its detail, or its `ASSERT`, `FAILURE` and `PRIMARY_FAILURE` records disagree; an exact numeric comparison does not report two finite numbers, does not expect the commit's value or fails with the actual value equal to it; the completeness failure does not give the plan's counts | The failure is not the one the suite causes |
| `verification.txt` does not end with `VERIFICATION=PASS; modes=4; deviations=0`, a mode in it did not end as required, or a mode's required error is not the commit's (`0` for `NORMAL`, `ERR_TEST_FAILED` of `TEST_LCR_Harness` for the others) | A mode did not end as [documented](docs/methodology/TEST_HARNESS.md#the-example-suite-and-its-modes) |
| `environment.txt` lacks a field or is not Microsoft Excel, 64-bit Office and VBA7 | The host is unknown or not the supported target |
| `host-state.txt` reports a state after the runs other than before | Cleanup failed |
| `host.txt` is missing or lacks a field, the references are not exactly the four standard ones, or `compile` is not `PASS` | The host record is incomplete |
| A `unit-<suite>.log` is missing, or is not, record for record, a passing run of the commit's suite | A unit suite of the API failed or did not run as written |
| `contract.log` is missing, or a record differs from what `check_contract.py` gives for the commit's `tests/contract` folders: the findings as `[code, file, record, column]` in order, the totals, the file digests and the fingerprint; or the findings of a folder are not those of `expected.json` | The workbook does not validate as the reference validator does |
| `large.log` differs in the same way from the large run of the contract's maximum number of records, or `read_ms` or `validate_ms` is not a number of milliseconds | The large run was not validated as required, or its time was not recorded |
| `sheets.log` is missing, or differs in the same way from the files that `tools/sheet_route.py` writes from the commit's template, with the number of records | The sheets were not written out as the reference writes them, for example a number or a date with the Windows locale |
| A file of the run is older than `candidate.txt`, or a file holds a path | It was left by an earlier run, or it records machine details |

| Verdict | Exit | Meaning |
| --- | --- | --- |
| `PASS` | 0 | The evidence is consistent with the commit |
| `FAIL` | 1 | A finding above; each is printed |
| `NOT_RUN` | 2 | The folder holds no output of a run, or the commit cannot be read |

Each mode is reported apart: `PASS` when it ended as required, `FAIL` when it
did not, `NOT_RUN` when its log is missing or the harness refused its start.
The check cannot see Excel: the compile result, the references and the
Windows build are the runner's own record, written by hand or by
`Run-KLCR-ExcelEvidence.ps1`. A `PASS` says the evidence is
consistent with the commit; it validates no LCR calculation.

<a id="prototype-run"></a>

### Recording the prototype's calculation

Since #259 **Run LCR** validates and stops, so the prototype's own
calculation can be recorded only on an earlier commit (#255). With Excel
closed, from the repository folder:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Run-KLCR-PrototypeRun.ps1
```

The script checks out `8e6af0c`, the last commit on which the prototype
calculates, in a worktree next to the checkout; builds and compiles the
development workbook there; runs the self-test, **Run LCR**,
**Validate inputs** and the cases N1 to N6 without a prompt; then shows Excel
for a few seconds and, for **Run LCR**, **Self-test**, **Validate inputs** and
**Clear outputs**, reads the macro assigned to the button, runs it, and records
and closes its message. Nothing is asked; leave that Excel alone until the
script ends. It makes no mouse click, so the click itself is not tested.

It switches *Trust access to the VBA project object model* on for the run and
restores it, never saves the workbook after the build and removes the
worktree. `test-results\prototype-run\` keeps the log and the report of
`tools/check_prototype_run.py`, which ends with `prototype-run: PASS`, `FAIL`
or `NOT_RUN` (exit 0, 1 or 2). A `PASS` is consistency with the prototype's
own model, `compute()` of `tools/lcr_spec.py`, not validation.

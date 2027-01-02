"""Positive and negative evidence fixtures for check_excel_run.py.

Each fixture is an evidence folder built in a temporary directory: the
development workbook's components at HEAD as the VBE exports them (CRLF),
candidate.txt, the four logs, verification.txt, environment.txt,
host-state.txt and host.txt. The logs are written here from the run outcomes
of docs/methodology/TEST_HARNESS.md, not derived by the checker and not
recorded in Excel. The input evidence is written here too: a passing log of
each unit suite of the API, and the records of tests/contract/ and of a small
large run, formatted here from the reports of tools/check_contract.py.
"""

from __future__ import annotations

import contextlib
import functools
import io
import os
import re
import subprocess
import tempfile
import unittest
from collections.abc import Callable
from pathlib import Path
from typing import Any
from unittest import mock

import check_contract
import check_excel_run
import sheet_route
from check_excel_run import EXAMPLES, components, git, git_blob, read_suite

ROOT = Path(__file__).resolve().parents[1]
COMMIT = git(ROOT, "rev-parse", "HEAD").decode().strip()
CASES = {
    "exact-comparison": ["half-of-one", "same-text", "positive"],
    "tolerance-comparison": ["inside-absolute", "inside-relative", "near-zero", "outside-is-rejected"],
    "expected-error": ["negative-input", "valid-input"],
}
INJECTED = "exact-comparison/half-of-one"
INJECTED_DETAIL = "expected=0.5; actual=0.75"
COMPLETENESS = "expected cases=3, assertions=9; observed cases=2, assertions=7"
SIMULATED = "simulated: the host state changed during the run"
RECOVERY = "; action=check the host state, then run TEST_LCR_Harness.ResetTests"
RESULTS = {
    "NORMAL": "RESULT=PASS; suite=examples; operation=PASS; completeness=COMPLETE; cases=3; "
              "assertions=9; failures=0; cleanup=PASS; recovery=NONE",
    "INJECTED_FAILURE": "RESULT=FAIL; suite=examples; operation=FAIL; completeness=COMPLETE; "
                        "cases=3; assertions=9; failures=1; cleanup=PASS; recovery=NONE",
    "SKIPPED_CASE": "RESULT=FAIL; suite=examples; operation=PASS; completeness=INCOMPLETE; "
                    "cases=2; assertions=7; failures=1; cleanup=PASS; recovery=NONE",
    "CLEANUP_PROBLEM": "RESULT=FAIL; suite=examples; operation=PASS; completeness=COMPLETE; "
                       "cases=3; assertions=9; failures=0; cleanup=FAIL; recovery=REQUIRED",
}
ERRORS = {"NORMAL": "0", "INJECTED_FAILURE": "-2147217439", "SKIPPED_CASE": "-2147217439",
          "CLEANUP_PROBLEM": "-2147217439"}
ENVIRONMENT = ("host=Microsoft Excel\nversion=16.0\nbuild=19127\nos=Windows (64-bit) NT 10.00\n"
               "office=64-bit\nruntime=VBA7\ndecimal=.\ncountry=39\n")
STATE = "calculation=-4105; alerts=True; events=True; screen=True; workbooks=1"
HOST = ("windows=Windows 11 Pro, version 24H2, OS build 26100.4061\n"
        "references=Visual Basic For Applications; Microsoft Excel 16.0 Object Library; "
        "OLE Automation; Microsoft Office 16.0 Object Library\n"
        "compile=PASS\n")
LARGE_RECORDS = 25


def run_log(mode: str) -> str:
    """The log the harness writes for one run of the example suite, as the VBA
    recorder saves it (LF between records, CRLF after the last)."""
    lines = [f"RUN=examples; mode={mode}; expected_cases=3; expected_assertions=9"]
    for case, names in CASES.items():
        if mode == "SKIPPED_CASE" and case == "expected-error":
            continue
        lines.append(f"CASE={case}")
        for name in names:
            if mode == "INJECTED_FAILURE" and f"{case}/{name}" == INJECTED:
                lines += [f"ASSERT={INJECTED}; status=FAIL; {INJECTED_DETAIL}",
                          f"FAILURE={INJECTED}; {INJECTED_DETAIL}"]
            else:
                lines.append(f"ASSERT={case}/{name}; status=PASS")
    skipped = mode == "SKIPPED_CASE"
    if skipped:
        lines.append(f"FAILURE=harness.completeness; {COMPLETENESS}")
    failures = 1 if mode in ("INJECTED_FAILURE", "SKIPPED_CASE") else 0
    lines += [f"CASES={2 if skipped else 3}; expected=3",
              f"ASSERTIONS={7 if skipped else 9}; expected=9",
              f"FAILURES={failures}; errors=0"]
    if mode == "INJECTED_FAILURE":
        lines.append(f"PRIMARY_FAILURE={INJECTED}; {INJECTED_DETAIL}")
    if skipped:
        lines.append(f"PRIMARY_FAILURE=harness.completeness; {COMPLETENESS}")
    if mode == "CLEANUP_PROBLEM":
        lines += [f"CLEANUP=FAIL; detail={SIMULATED}", f"RECOVERY=REQUIRED; reason={SIMULATED}{RECOVERY}"]
    else:
        lines += ["CLEANUP=PASS; detail=no change reported", "RECOVERY=NONE"]
    lines.append(RESULTS[mode])
    return "\n".join(lines) + "\r\n"


def verification() -> str:
    lines = [f"MODE={mode}; required_error={ERRORS[mode]}; error={ERRORS[mode]}; "
             f"required={result}; actual={result}" for mode, result in RESULTS.items()]
    return "\n".join([*lines, "VERIFICATION=PASS; modes=4; deviations=0"]) + "\r\n"


def unit_log(name: str) -> str:
    """A passing log of one unit suite, with the cases and assertions its source at HEAD runs."""
    path = check_excel_run.UNIT_SUITES[name]
    module = Path(path).stem
    suite = read_suite(head_files()[0][Path(path).name][0], f"{module}_RunSuite",
                       re.compile(rf"^\s+({module}_Case\w+)$", re.M))
    cases, assertions = len(suite.cases), len(suite.assertions)
    lines = [f"RUN={name}; mode=NORMAL; expected_cases={cases}; expected_assertions={assertions}"]
    for case in suite.cases:
        lines.append(f"CASE={case}")
        lines += [f"ASSERT={item}; status=PASS" for item in suite.assertions if item.startswith(f"{case}/")]
    lines += [f"CASES={cases}; expected={cases}", f"ASSERTIONS={assertions}; expected={assertions}",
              "FAILURES=0; errors=0", "CLEANUP=PASS; detail=no change reported", "RECOVERY=NONE",
              f"RESULT=PASS; suite={name}; operation=PASS; completeness=COMPLETE; cases={cases}; "
              f"assertions={assertions}; failures=0; cleanup=PASS; recovery=NONE"]
    return "\n".join(lines) + "\r\n"


def folder_records(report: dict[str, Any], name: str, key: str, timing: str = "") -> list[str]:
    """What TEST_LCR_Host_Contract writes for one validated folder."""
    sha = {file: (report["files"].get(file) or {}).get("sha256") or "missing"
           for file in ("run", "assets", "flows")}
    lines = [f"{key}={name}; status={report['status']}; findings={len(report['findings'])}; "
             f"fingerprint={report['fingerprint']}; run={sha['run']}; assets={sha['assets']}; "
             f"flows={sha['flows']}{timing}"]
    for finding in report["findings"]:
        lines.append(f"FINDING={name}; code={finding['code']}; file={finding['file']}; "
                     f"record={finding['record']}; column={finding['column']}")
    for file in ("assets", "flows", "run"):
        for item, value in report["reconciliation"].get(file, {}).items():
            pairs = list(value.items()) if isinstance(value, dict) else [("", value)]
            lines += [f"TOTAL={name}; file={file}; item={item}; group={group}; value={total}"
                      for group, total in pairs]
    return lines


@functools.cache
def contract_log() -> str:
    cases = sorted(path for path in (ROOT / "tests" / "contract").iterdir() if path.is_dir())
    lines = [line for case in cases
             for line in folder_records(check_contract.validate_run(ROOT, case), case.name, "CONTRACT")]
    return "\n".join([*lines, f"END=CONTRACT; cases={len(cases)}"]) + "\r\n"


@functools.cache
def large_log() -> str:
    with tempfile.TemporaryDirectory() as scratch:
        target = Path(scratch) / "large"
        check_excel_run.write_large(ROOT / "tests" / "contract" / "eu-valid", target, LARGE_RECORDS)
        report = check_contract.validate_run(ROOT, target)
    return "\n".join(folder_records(report, "large", "LARGE", "; read_ms=1200; validate_ms=345000")) + "\r\n"


@functools.cache
def sheets_log() -> str:
    """The sheets.log of a workbook built from the template at HEAD."""
    template = git(ROOT, "show", f"{COMMIT}:{check_excel_run.TEMPLATE}")
    with tempfile.TemporaryDirectory() as scratch:
        (Path(scratch) / "template.xlsx").write_bytes(template)
        target = Path(scratch) / "template"
        files = sheet_route.write_sheet_files(Path(scratch) / "template.xlsx", target)
        report = check_contract.validate_run(ROOT, target)
    records = sum(len(files[key].decode("utf-8").splitlines()) - 1 for key in ("assets", "flows"))
    return "\n".join(folder_records(report, "template", "SHEETS", f"; records={records}")) + "\r\n"


@functools.cache
def head_files() -> tuple[dict[str, tuple[bytes, bool]], str]:
    """The components at HEAD and the manifest's blob id, read from Git once."""
    return (components(ROOT, COMMIT),
            git_blob(git(ROOT, "show", f"{COMMIT}:{check_excel_run.MANIFEST}")))


def build(folder: Path) -> None:
    """A complete evidence folder for HEAD, files written in run order."""
    exported = folder / "exported"
    exported.mkdir(parents=True)
    head, manifest = head_files()
    for name, (data, _) in head.items():
        (exported / name).write_bytes(data.replace(b"\n", b"\r\n"))
    write(folder / "candidate.txt", f"commit={COMMIT}\nworktree=clean\nmanifest={manifest}\n")
    for mode, filename in check_excel_run.LOGS.items():
        write(folder / filename, run_log(mode))
    write(folder / "verification.txt", verification())
    write(folder / "environment.txt", ENVIRONMENT)
    write(folder / "host-state.txt", f"before={STATE}\nafter={STATE}\ncleanup=PASS\r\n")
    for name, filename in check_excel_run.UNIT_LOGS.items():
        write(folder / filename, unit_log(name))
    write(folder / "contract.log", contract_log())
    write(folder / "large.log", large_log())
    write(folder / "sheets.log", sheets_log())
    write(folder / "host.txt", HOST)


def write(path: Path, text: str) -> None:
    path.write_bytes(text.encode("ascii"))


def edit(path: Path, old: str, new: str) -> None:
    text = path.read_bytes().decode("ascii")
    if old not in text:
        raise AssertionError(f"{old!r} not in {path.name}")
    mtime = path.stat().st_mtime
    write(path, text.replace(old, new, 1))
    os.utime(path, (mtime, mtime))


class EvidenceTests(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name) / "excel-run"
        build(self.folder)

    def verdict(self, change: Callable[[Path], None] | None = None) -> check_excel_run.Evidence:
        if change is not None:
            change(self.folder)
        return check_excel_run.check(ROOT, COMMIT, self.folder, LARGE_RECORDS)

    def assert_fails(self, change: Callable[[Path], None], expected: str) -> None:
        evidence = self.verdict(change)
        self.assertEqual(check_excel_run.verdict(evidence), "FAIL")
        self.assertTrue(any(expected in finding for finding in evidence.findings),
                        evidence.findings)

    def test_complete_evidence_passes(self) -> None:
        evidence = self.verdict()
        self.assertEqual(evidence.findings, [])
        self.assertEqual(check_excel_run.verdict(evidence), "PASS")
        self.assertEqual(evidence.modes["NORMAL"], "PASS (RESULT=PASS, as required)")
        self.assertEqual(evidence.modes["CLEANUP_PROBLEM"], "PASS (RESULT=FAIL, as required)")
        self.assertIn(Path(EXAMPLES).name, evidence.hashes)
        self.assertEqual(list(evidence.units), list(check_excel_run.UNIT_SUITES))
        self.assertTrue(all(status.startswith("PASS (") for status in evidence.units.values()))
        self.assertIn("invalid-fields: 12 finding(s), expected 12", evidence.contract)
        self.assertEqual(evidence.large, f"{LARGE_RECORDS} flow records validated; read 1.2 s, "
                                         "validated 345.0 s")
        self.assertEqual(evidence.sheets, "14 records written from the sheets, as the reference")

    def test_no_output_of_a_run_is_not_run(self) -> None:
        for name in (*check_excel_run.RUN_OUTPUTS, "host.txt"):
            (self.folder / name).unlink()
        evidence = self.verdict()
        self.assertEqual(check_excel_run.verdict(evidence), "NOT_RUN")
        self.assertEqual(set(evidence.modes.values()), {"NOT_RUN (no log)"})

    def test_a_missing_folder_is_not_run(self) -> None:
        evidence = check_excel_run.check(ROOT, COMMIT, self.folder / "absent")
        self.assertEqual(check_excel_run.verdict(evidence), "NOT_RUN")

    def test_a_missing_candidate_fails(self) -> None:
        self.assert_fails(lambda folder: (folder / "candidate.txt").unlink(), "candidate.txt: missing")

    def test_evidence_of_another_commit_is_stale(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "candidate.txt", COMMIT, "0" * 40),
                          "stale or mismatched evidence")

    def test_a_dirty_working_tree_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "candidate.txt", "worktree=clean",
                                              "worktree=2 changed file(s)"), "local changes")

    def test_another_manifest_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "candidate.txt", "manifest=", "manifest=0"),
                          "manifest=0")

    def test_a_changed_module_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "exported" / "TEST_LCR_Harness.bas",
                                              "Option Explicit", "Option Base 1"),
                          "TEST_LCR_Harness.bas: differs")

    def test_a_missing_or_extra_module_fails(self) -> None:
        def change(folder: Path) -> None:
            (folder / "exported" / "CORE_Engine.bas").unlink()
            write(folder / "exported" / "Module1.bas", 'Attribute VB_Name = "Module1"\r\n')
        evidence = self.verdict(change)
        self.assertTrue(any("CORE_Engine.bas: not exported" in item for item in evidence.findings))
        self.assertTrue(any("Module1.bas: not a component" in item for item in evidence.findings))

    def test_a_document_module_is_compared_by_its_code(self) -> None:
        self.assertEqual(self.verdict(lambda folder: edit(
            folder / "exported" / "shHome.cls", "Attribute VB_Customizable = True\r\n", "")).findings, [])
        self.assert_fails(lambda folder: edit(folder / "exported" / "shHome.cls", "Option Explicit",
                                              "Option Base 1"), "shHome.cls: differs")

    def test_a_missing_log_is_not_run_and_fails(self) -> None:
        evidence = self.verdict(lambda folder: (folder / "skipped.log").unlink())
        self.assertEqual(evidence.modes["SKIPPED_CASE"], "NOT_RUN (no log)")
        self.assertEqual(check_excel_run.verdict(evidence), "FAIL")

    def test_a_refused_start_is_not_run(self) -> None:
        refused = ("RECOVERY=REQUIRED; reason=run of examples still active (interrupted?)" + RECOVERY +
                   "\nRESULT=FAIL; suite=examples; operation=NOT_RUN; completeness=INCOMPLETE; "
                   "cases=0; assertions=0; failures=0; cleanup=NOT_RUN; recovery=REQUIRED\r\n")
        evidence = self.verdict(lambda folder: write(folder / "normal.log", refused))
        self.assertEqual(evidence.modes["NORMAL"], "NOT_RUN (start refused)")
        self.assertEqual(check_excel_run.verdict(evidence), "FAIL")

    def test_a_normal_run_that_fails_fails(self) -> None:
        def change(folder: Path) -> None:
            write(folder / "normal.log", run_log("INJECTED_FAILURE").replace(
                "mode=INJECTED_FAILURE", "mode=NORMAL"))
        evidence = self.verdict(change)
        self.assertEqual(evidence.modes["NORMAL"], "FAIL (did not end as required)")

    def test_an_injected_run_failing_another_assertion_fails(self) -> None:
        self.assert_fails(lambda folder: edit(
            folder / "injected.log", "ASSERT=exact-comparison/same-text; status=PASS",
            "ASSERT=exact-comparison/same-text; status=FAIL; expected='K-LCR'; actual='K'"),
            "same-text")

    def test_a_non_finite_number_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "injected.log"
            write(path, path.read_bytes().decode("ascii").replace("actual=0.75", "actual=1.#INF"))
        self.assert_fails(change, "actual=1.#INF is not a finite number")

    def test_inconsistent_counts_fail(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "normal.log", "CASES=3; expected=3",
                                              "CASES=4; expected=3"), "inconsistent counts: CASES=4")

    def test_two_runs_in_one_log_fail(self) -> None:
        def change(folder: Path) -> None:
            write(folder / "normal.log", run_log("NORMAL") + run_log("NORMAL"))
        self.assert_fails(change, "after RESULT")

    def test_an_unreported_cleanup_problem_fails(self) -> None:
        self.assert_fails(lambda folder: write(folder / "cleanup.log", run_log("NORMAL").replace(
            "mode=NORMAL", "mode=CLEANUP_PROBLEM")), "cleanup.log")

    def test_a_verification_deviation_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "verification.txt", "deviations=0",
                                              "deviations=1"), "does not end with VERIFICATION=PASS")

    def test_a_verification_without_the_required_errors_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "verification.txt"
            write(path, path.read_bytes().decode("ascii").replace(
                "required_error=-2147217439; error=-2147217439", "required_error=0; error=0"))
        self.assert_fails(change, "MODE=INJECTED_FAILURE: required_error=0, but the commit's suite "
                                  "requires -2147217439")

    def test_a_failure_without_its_values_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "injected.log"
            write(path, path.read_bytes().decode("ascii").replace(f"; {INJECTED_DETAIL}", ""))
        self.assert_fails(change, f"ASSERT={INJECTED}: no expected= and actual= values")

    def test_a_failure_with_equal_values_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "injected.log"
            write(path, path.read_bytes().decode("ascii").replace("actual=0.75", "actual=0.5"))
        self.assert_fails(change, "failed with actual equal to expected")

    def test_a_failure_with_text_values_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "injected.log"
            write(path, path.read_bytes().decode("ascii").replace(
                INJECTED_DETAIL, "expected='wrong'; actual='wrong'"))
        self.assert_fails(change, "an exact numeric comparison must report two finite numbers")

    def test_a_failure_against_another_expected_value_fails(self) -> None:
        def change(folder: Path) -> None:
            path = folder / "injected.log"
            write(path, path.read_bytes().decode("ascii").replace("expected=0.5", "expected=1"))
        self.assert_fails(change, "but the commit's suite expects 0.5")

    def test_failure_records_that_disagree_fail(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "injected.log",
                                              f"PRIMARY_FAILURE={INJECTED}; expected=0.5; actual=0.75",
                                              f"PRIMARY_FAILURE={INJECTED}; expected=0.5; actual=0.7"),
                          "PRIMARY_FAILURE=exact-comparison/half-of-one: detail")
        self.assert_fails(lambda folder: edit(folder / "skipped.log",
                                              "FAILURE=harness.completeness; expected cases=3",
                                              "FAILURE=harness.completeness; expected cases=4"),
                          "FAILURE=harness.completeness: detail")

    def test_an_unsupported_host_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "environment.txt", "office=64-bit",
                                              "office=32-bit"), "not the supported target: office")
        self.assert_fails(lambda folder: edit(folder / "environment.txt", "decimal=.\n", ""),
                          "no decimal")

    def test_a_changed_host_state_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "host-state.txt", "after=calculation=-4105",
                                              "after=calculation=-4135"), "host-state.txt")

    def test_the_host_record_is_checked(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "host.txt", "compile=PASS",
                                              "compile=Variable not defined"), "compile=")
        self.assert_fails(lambda folder: edit(folder / "host.txt", "OLE Automation; ", ""),
                          "references must be exactly")
        self.assert_fails(lambda folder: (folder / "host.txt").unlink(), "host.txt: missing")

    def test_a_file_older_than_the_build_is_stale(self) -> None:
        def change(folder: Path) -> None:
            built = (folder / "candidate.txt").stat().st_mtime
            os.utime(folder / "normal.log", (built - 60, built - 60))
        self.assert_fails(change, "normal.log: older than candidate.txt")

    def test_a_unit_suite_that_fails_or_is_missing_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "unit-api-csv.log", "; status=PASS",
                                              "; status=FAIL; expected='a'; actual='b'"), "unit-api-csv.log")
        evidence = self.verdict(lambda folder: (folder / "unit-api-sha256.log").unlink())
        self.assertEqual(evidence.units["api-sha256"], "NOT_RUN (no log)")
        self.assertIn("unit-api-sha256.log: missing", evidence.findings)

    def test_contract_records_that_differ_fail(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "contract.log", "code=LCR-TYPE", "code=LCR-RANGE"),
                          "the findings are not those of expected.json")
        self.assert_fails(lambda folder: edit(folder / "contract.log", "END=CONTRACT; cases=8",
                                              "END=CONTRACT; cases=7"), "contract.log:")
        self.assert_fails(lambda folder: (folder / "contract.log").unlink(), "contract.log: missing")

    def test_a_contract_folder_left_out_fails(self) -> None:
        def change(folder: Path) -> None:
            kept = [line for line in contract_log().split("\r\n")[0].split("\n")
                    if "=eu-valid; " not in line]
            write(folder / "contract.log", "\n".join(kept) + "\r\n")
        self.assert_fails(change, "contract.log:")

    def test_a_large_run_that_differs_or_has_no_timing_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "large.log", "status=pass", "status=fail"),
                          "large.log:1:")
        self.assert_fails(lambda folder: edit(folder / "large.log", "read_ms=1200", "read_ms=1,2"),
                          "read_ms='1,2' is not a number of milliseconds")
        self.assert_fails(lambda folder: edit(folder / "large.log", "value=25", "value=24"), "large.log:")

    def test_sheets_written_with_the_locale_fail(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "sheets.log", "records=14", "records=13"), "sheets.log:1:")
        self.assert_fails(lambda folder: edit(folder / "sheets.log", "value=8000.5", "value=8000,5"),
                          "sheets.log:")
        self.assert_fails(lambda folder: (folder / "sheets.log").unlink(), "sheets.log: missing")

    def test_the_large_run_has_the_contract_maximum_by_default(self) -> None:
        with mock.patch.object(check_excel_run, "max_records", return_value=LARGE_RECORDS) as maximum:
            self.assertEqual(check_excel_run.check(ROOT, COMMIT, self.folder).findings, [])
        maximum.assert_called_once()
        self.assertEqual(check_excel_run.max_records(ROOT), 1_000_000)

    def test_a_path_in_the_evidence_fails(self) -> None:
        self.assert_fails(lambda folder: edit(folder / "host.txt", "compile=PASS",
                                              "compile=PASS\nnote=C:\\Users\\someone\\book.xlsm"),
                          "host.txt: holds a file path")


class ShowTests(unittest.TestCase):
    def test_one_process_reads_what_git_show_reads(self) -> None:
        paths = [check_excel_run.MANIFEST, EXAMPLES, "src/workbook/LCR_Template.xlsx"]
        self.assertEqual(check_excel_run.show(ROOT, COMMIT, paths),
                         [git(ROOT, "show", f"{COMMIT}:{path}") for path in paths])
        self.assertEqual(check_excel_run.show(ROOT, COMMIT, []), [])

    def test_a_missing_path_is_an_error(self) -> None:
        with self.assertRaisesRegex(RuntimeError, "absent.bas' is not a file"):
            check_excel_run.show(ROOT, COMMIT, [EXAMPLES, "absent.bas"])


class SuiteTests(unittest.TestCase):
    def test_the_example_suite_is_read_from_the_commit(self) -> None:
        source = components(ROOT, COMMIT)[Path(EXAMPLES).name][0]
        suite = read_suite(source)
        self.assertEqual(suite.cases, list(CASES))
        self.assertEqual(suite.assertions, [f"{case}/{name}" for case, names in CASES.items()
                                            for name in names])
        self.assertEqual(suite.injected, [INJECTED])
        self.assertEqual(suite.skipped, ["expected-error/negative-input", "expected-error/valid-input",
                                         "expected-error"])
        self.assertEqual((suite.expected_cases, suite.expected_assertions), (3, 9))
        self.assertEqual(suite.literals, {INJECTED: 0.5})


class LargeRunTests(unittest.TestCase):
    def test_the_large_run_is_valid_with_new_flow_ids(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            target = Path(scratch) / "large"
            check_excel_run.write_large(ROOT / "tests" / "contract" / "eu-valid", target, 23)
            report = check_contract.validate_run(ROOT, target)
            rows = (target / "flows.csv").read_text(encoding="utf-8").splitlines()
        self.assertEqual(report["status"], "pass")
        self.assertEqual(report["reconciliation"]["flows"]["records"], 23)
        self.assertEqual([row.split(";", 1)[0] for row in rows[1:3]], ["F0000001", "F0000002"])
        self.assertEqual(rows[-1].split(";", 1)[0], "F0000023")

    def test_the_unit_suites_are_read_with_their_expected_counts(self) -> None:
        for name, path in check_excel_run.UNIT_SUITES.items():
            module = Path(path).stem
            suite = read_suite(head_files()[0][Path(path).name][0], f"{module}_RunSuite",
                               re.compile(rf"^\s+({module}_Case\w+)$", re.M))
            with self.subTest(suite=name):
                self.assertGreater(len(suite.cases), 0)
                self.assertEqual((len(suite.cases), len(suite.assertions)),
                                 (suite.expected_cases, suite.expected_assertions))


class MainTests(unittest.TestCase):
    def run_main(self, *args: str) -> tuple[int, str]:
        printed = io.StringIO()
        with contextlib.redirect_stdout(printed):
            status = check_excel_run.main(list(args))
        return status, printed.getvalue()

    def test_exit_status_and_report(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            folder = Path(scratch) / "excel-run"
            status, printed = self.run_main(str(folder), "--commit", COMMIT)
            self.assertEqual(status, 2)
            self.assertIn("excel-run: NOT_RUN", printed)
            build(folder)
            with mock.patch.object(check_excel_run, "max_records", return_value=LARGE_RECORDS):
                status, printed = self.run_main(str(folder), "--commit", COMMIT)
                self.assertEqual(status, 0, printed)
                self.assertIn("excel-run: PASS", printed)
                self.assertIn(f"Built from: {COMMIT} (worktree=clean)", printed)
                self.assertIn(f"Large run: {LARGE_RECORDS} flow records validated", printed)
                self.assertIn("  api-csv: PASS (3 cases, 15 assertions)", printed)
                (folder / "host.txt").unlink()
                status, printed = self.run_main(str(folder), "--commit", COMMIT)
            self.assertEqual(status, 1)
            self.assertIn("excel-run: FAIL", printed)

    def test_the_large_run_folder_is_written(self) -> None:
        with tempfile.TemporaryDirectory() as scratch, \
                mock.patch.object(check_excel_run, "max_records", return_value=7):
            target = Path(scratch) / "large"
            status, printed = self.run_main("--write-large", str(target))
            self.assertEqual(status, 0)
            self.assertIn("7 flow records", printed)
            self.assertEqual(len((target / "flows.csv").read_text(encoding="utf-8").splitlines()), 8)

    def test_the_evidence_and_commit_are_required_to_check(self) -> None:
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            self.run_main("folder")

    def test_an_unknown_commit_cannot_be_checked(self) -> None:
        status, printed = self.run_main("folder", "--commit", "no-such-commit")
        self.assertEqual(status, 2)
        self.assertIn("not found", printed)

    def test_the_commit_is_resolved_with_git(self) -> None:
        resolved = subprocess.run(["git", "-C", str(ROOT), "rev-parse", "HEAD"], capture_output=True,
                                  check=True, text=True).stdout.strip()
        self.assertEqual(resolved, COMMIT)


if __name__ == "__main__":
    unittest.main()

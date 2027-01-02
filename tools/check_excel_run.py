#!/usr/bin/env python3
"""Check the evidence of an Excel run of the neutral harness against one commit.

The harness runs only in Excel, by hand or with
`tools/Run-KLCR-ExcelEvidence.ps1` (INSTALLATION.md, Recording host
evidence). This reads what that run left in an evidence folder and checks it
against the candidate commit, without Excel:

- candidate.txt, written when the workbook was built: the commit, a clean
  working tree and the fingerprint (Git blob id) of tools/vba-projects.json;
  each must match the commit checked here;
- exported/: the modules exported back from the workbook equal the
  development workbook's components at the commit, none missing or extra
  (the synchronization round trip);
- the four logs that tests/host/TEST_LCR_Excel_Evidence.bas saves: each holds,
  record for record, what the commit's example suite writes in its mode, with
  counts that agree with one another, finite numbers only and each failure
  with the detail the suite causes;
- verification.txt, the report of VerifyExampleModes: every mode ended as
  required, with the error code the commit's suite requires;
- environment.txt and host-state.txt: the supported host (Microsoft Excel,
  64-bit Office, VBA7) and the same host state after the runs as before;
- host.txt, written by hand or by tools/Run-KLCR-ExcelEvidence.ps1: the
  Windows build, the references and the compile result;
- the unit-<suite>.log of each unit suite of the API, from SaveInputEvidence:
  each holds, record for record, a passing run of the commit's suite;
- contract.log: for every folder of tests/contract/ at the commit, read from
  disk by the workbook, the findings, totals, file digests and fingerprint
  that tools/check_contract.py gives, and the findings of expected.json as
  [code, file, record, column], in the same order;
- large.log: the same for the large run folder that --write-large writes,
  with the contract's maximum number of flow records, and the time the
  workbook took to read and to validate it;
- sheets.log: the same for the run on the workbook's input sheets, written
  out as files by the workbook; the expected files are written from the
  commit's template by tools/sheet_route.py, so a number or a date written
  with the Windows locale changes a digest.

Every file the run wrote must be newer than candidate.txt, and none may hold
a path. The verdict is PASS, FAIL or NOT_RUN: NOT_RUN when the folder holds
no output of a run at all. It proves only that the evidence is consistent
with the commit; it does not run Excel and validates no LCR calculation.

With --write-large FOLDER it writes the large run folder instead: run.csv
and assets.csv of tests/contract/eu-valid and a flows.csv of the contract's
maximum number of records, each a record of eu-valid with a new flow_id.

Exit status: 0 PASS, 1 FAIL, 2 NOT_RUN or the commit could not be read.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import math
import re
import subprocess
import sys
import tempfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

import check_contract
import sheet_route

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = "tools/vba-projects.json"
EXAMPLES = "tests/unit/TEST_LCR_Examples.bas"
HARNESS = "tests/unit/TEST_LCR_Harness.bas"
EXPORTED = "exported"
CANDIDATE = "candidate.txt"
VERIFICATION = "verification.txt"
ENVIRONMENT = "environment.txt"
HOST_STATE = "host-state.txt"
HOST = "host.txt"
LOGS = {"NORMAL": "normal.log", "INJECTED_FAILURE": "injected.log",
        "SKIPPED_CASE": "skipped.log", "CLEANUP_PROBLEM": "cleanup.log"}
UNIT_SUITES = {"api-utf8": "tests/unit/TEST_LCR_API_Utf8.bas",
               "api-sha256": "tests/unit/TEST_LCR_API_Sha256.bas",
               "api-contract": "tests/unit/TEST_LCR_API_Contract.bas",
               "api-csv": "tests/unit/TEST_LCR_API_Csv.bas",
               "api-reconcile": "tests/unit/TEST_LCR_API_Reconcile.bas",
               "api-input-contract": "tests/unit/TEST_LCR_API_InputContract.bas"}
UNIT_LOGS = {name: f"unit-{name}.log" for name in UNIT_SUITES}
CONTRACT_LOG = "contract.log"
LARGE_LOG = "large.log"
SHEETS_LOG = "sheets.log"
TEMPLATE = "src/workbook/LCR_Template.xlsx"
SHEETS_NAME = "template"
CONTRACT_DIR = "tests/contract"
LARGE_SOURCE = "eu-valid"
LARGE_NAME = "large"
TIMINGS = ("read_ms", "validate_ms")
RUN_OUTPUTS = (*LOGS.values(), VERIFICATION, ENVIRONMENT, HOST_STATE, *UNIT_LOGS.values(), CONTRACT_LOG,
               LARGE_LOG, SHEETS_LOG)
CANDIDATE_FIELDS = ("commit", "worktree", "manifest")
ENVIRONMENT_FIELDS = ("host", "version", "build", "os", "office", "runtime", "decimal", "country")
SUPPORTED = {"host": "Microsoft Excel", "office": "64-bit", "runtime": "VBA7"}
HOST_FIELDS = ("windows", "references", "compile")
REFERENCES = ("Visual Basic For Applications", "Microsoft Excel 16.0 Object Library",
              "OLE Automation", "Microsoft Office 16.0 Object Library")
SIMULATED_CLEANUP = "simulated: the host state changed during the run"
RECORD = re.compile(r"^([A-Z_]+)=(.*)$")
CONSTANT = re.compile(r"^\s*Private Const (\w+)\s+As Long = (\d+)\b", re.M)
PROCEDURE = re.compile(r"^(?:Public|Private) Sub (\w+)\(.*?^End Sub$", re.M | re.S)
BEGIN_CASE = re.compile(r'TEST_LCR_Harness\.BeginCase "([^"]+)"')
ASSERTION = re.compile(r'TEST_LCR_Harness\.Assert\w+ "([^"]+)"')
CALL = re.compile(r"^\s+(Case\w+)$", re.M)
SKIPPED = re.compile(r'If mMode <> "SKIPPED_CASE" Then\n((?:\s+Case\w+\n)+)\s+End If')
INJECTED = re.compile(r'If mMode = "INJECTED_FAILURE" Then\n((?:.*\n)*?)\s+End If')
ASSIGNED = re.compile(r"^\s+(\w+) = ", re.M)
NUMBER = re.compile(r"^-?\d+(?:\.\d+)?(?:E[+-]?\d+)?$", re.I)
PATH = re.compile(r"[A-Za-z]:[\\/]|\\\\|(?<![\w.])/(?:home|Users|root)/|\\Users\\", re.I)
FAILED_CONSTANT = re.compile(r"^\s*Public Const ERR_TEST_FAILED\s+As Long = &H([0-9A-F]+)\b", re.M | re.I)
EQUAL_DOUBLE = re.compile(r'TEST_LCR_Harness\.AssertEqualDouble "([^"]+)", ([-+0-9.E#]+),', re.I)
DOCUMENT_HEADER = re.compile(r"^(?:VERSION |BEGIN|\s+\w+ = |END$|Attribute VB_)")


@dataclass
class Record:
    """One log line: its key, its first value and its named fields."""

    key: str
    value: str
    fields: dict[str, str]
    line: int


@dataclass
class Suite:
    """What the commit's example suite runs: case and assertion identifiers in
    order, the cases that SKIPPED_CASE leaves out and the assertions whose value
    INJECTED_FAILURE changes."""

    cases: list[str]
    assertions: list[str]
    skipped: list[str]
    injected: list[str]
    expected_cases: int
    expected_assertions: int
    literals: dict[str, float] = field(default_factory=dict)


@dataclass
class Plan:
    """What one mode's run must log: its cases and assertions in order, the
    failures it must report, its cleanup outcome and its RESULT."""

    mode: str
    cases: list[str]
    assertions: list[str]
    failing: list[str]
    cleanup: str
    result: dict[str, str]
    suite: str = "examples"


@dataclass
class Evidence:
    findings: list[str] = field(default_factory=list)
    hashes: dict[str, str] = field(default_factory=dict)
    candidate: dict[str, str] = field(default_factory=dict)
    environment: dict[str, str] = field(default_factory=dict)
    host: dict[str, str] = field(default_factory=dict)
    modes: dict[str, str] = field(default_factory=dict)
    units: dict[str, str] = field(default_factory=dict)
    contract: list[str] = field(default_factory=list)
    large: str = ""
    sheets: str = ""
    ran: bool = False


def git(root: Path, *args: str) -> bytes:
    completed = subprocess.run(["git", "-C", str(root), *args], capture_output=True, check=False)
    if completed.returncode:
        raise RuntimeError(completed.stderr.decode("utf-8", errors="replace").strip())
    return completed.stdout


def show(root: Path, commit: str, paths: Sequence[str]) -> list[bytes]:
    """The files at ``paths`` in the commit, read by one ``git cat-file --batch``
    process: a process per file costs most of the time on Windows (#355)."""
    if not paths:
        return []
    request = "".join(f"{commit}:{path}\n" for path in paths).encode("utf-8")
    completed = subprocess.run(["git", "-C", str(root), "cat-file", "--batch"], input=request,
                               capture_output=True, check=False)
    if completed.returncode:
        raise RuntimeError(completed.stderr.decode("utf-8", errors="replace").strip())
    output, position, files = completed.stdout, 0, []
    for path in paths:
        end = output.index(b"\n", position)
        header = output[position:end].decode("utf-8", errors="replace").split(" ")
        if len(header) != 3 or header[1] != "blob":
            raise RuntimeError(f"path '{path}' is not a file in '{commit}'")
        size = int(header[2])
        files.append(output[end + 1:end + 1 + size])
        position = end + 1 + size + 1
    return files


def git_blob(data: bytes) -> str:
    """The Git blob id of ``data``, as ``git hash-object`` gives it."""
    return hashlib.sha1(b"blob %d\0" % len(data) + data).hexdigest()


def read_fields(path: Path) -> dict[str, str]:
    """The ``key=value`` lines of a small record file."""
    fields: dict[str, str] = {}
    for text in path.read_text(encoding="utf-8", errors="replace").splitlines():
        key, separator, value = text.partition("=")
        if separator:
            fields[key.strip()] = value.strip()
    return fields


def components(root: Path, commit: str) -> dict[str, tuple[bytes, bool]]:
    """The development workbook's components at the commit, by file name: the
    file (LF line ends) and whether it is a document module."""
    manifest = json.loads(show(root, commit, [MANIFEST])[0])
    listed = [(path, False) for path in manifest["configurations"]["development"]["modules"]]
    listed += [(path, True) for path in manifest["document_modules"]]
    files = show(root, commit, [path for path, _ in listed])
    return {Path(path).name: (data, document) for (path, document), data in zip(listed, files)}


def code_body(data: bytes) -> bytes:
    """A document module without its header and Attribute lines: the code that a
    synchronization replaces, whatever the sheet's own attributes are."""
    lines = data.replace(b"\r\n", b"\n").decode("ascii", errors="replace").split("\n")
    start = 0
    while start < len(lines) and DOCUMENT_HEADER.match(lines[start]):
        start += 1
    return "\n".join(lines[start:]).strip("\n").encode("ascii", errors="replace")


def first_difference(actual: bytes, expected: bytes) -> int:
    for number, (left, right) in enumerate(zip(actual.split(b"\n"), expected.split(b"\n"),
                                               strict=False), 1):
        if left != right:
            return number
    return min(actual.count(b"\n"), expected.count(b"\n")) + 1


def check_candidate(root: Path, commit: str, folder: Path, evidence: Evidence) -> None:
    path = folder / CANDIDATE
    if not path.is_file():
        evidence.findings.append(f"{CANDIDATE}: missing: the folder was not prepared by a workbook "
                                 "build, so the run cannot be tied to a commit")
        return
    evidence.candidate = read_fields(path)
    for key in CANDIDATE_FIELDS:
        if not evidence.candidate.get(key):
            evidence.findings.append(f"{CANDIDATE}: no {key}=")
    built = evidence.candidate.get("commit", "")
    if built and built != commit:
        evidence.findings.append(f"{CANDIDATE}: stale or mismatched evidence: the workbook was built "
                                 f"from {built}, not from {commit}")
    worktree = evidence.candidate.get("worktree", "")
    if worktree and worktree != "clean":
        evidence.findings.append(f"{CANDIDATE}: worktree={worktree}: the workbook was built from a "
                                 "working tree with local changes")
    manifest = git_blob(show(root, commit, [MANIFEST])[0])
    evidence.hashes[MANIFEST] = manifest
    recorded = evidence.candidate.get("manifest", "")
    if recorded and recorded != manifest:
        evidence.findings.append(f"{CANDIDATE}: manifest={recorded} is not {MANIFEST} at "
                                 f"{commit[:12]} ({manifest})")


def check_sources(root: Path, commit: str, folder: Path, evidence: Evidence) -> dict[str, bytes]:
    expected = components(root, commit)
    exported = folder / EXPORTED
    present = {path.name: path for path in exported.iterdir()} if exported.is_dir() else {}
    if not present:
        evidence.findings.append(f"{EXPORTED}/: no module exported from the workbook")
    for name, (data, document) in sorted(expected.items()):
        evidence.hashes[name] = git_blob(data)
        if name not in present:
            if present:
                evidence.findings.append(f"{EXPORTED}/{name}: not exported from the workbook")
            continue
        actual = present[name].read_bytes().replace(b"\r\n", b"\n")
        wanted = data
        if document:
            actual, wanted = code_body(actual), code_body(data)
        if actual != wanted:
            evidence.findings.append(f"{EXPORTED}/{name}: differs from {name} at {commit[:12]} "
                                     f"(first difference at line {first_difference(actual, wanted)})")
    for name in sorted(set(present) - set(expected)):
        evidence.findings.append(f"{EXPORTED}/{name}: not a component of the development workbook")
    return {name: data for name, (data, _) in expected.items()}


def read_suite(source: bytes, runner_name: str = "RunSuite", call: re.Pattern[str] = CALL) -> Suite:
    """The cases and assertions that the suite's runner calls, in order: by
    default the example suite, whose cases are called Case<Name>; a unit suite
    names its runner <Module>_RunSuite and its cases <Module>_Case<Name>."""
    text = source.decode("ascii", errors="replace").replace("\r\n", "\n")
    bodies = {match.group(1): match.group(0) for match in PROCEDURE.finditer(text)}
    constants = {name: int(value) for name, value in CONSTANT.findall(text)}
    runner = bodies.get(runner_name, "")
    skipped_calls = {name for block in SKIPPED.findall(runner) for name in block.split()}
    suite = Suite([], [], [], [], constants.get("EXPECTED_CASES", -1),
                  constants.get("EXPECTED_ASSERTIONS", -1))
    for name in call.findall(runner):
        body = bodies.get(name, "")
        case = BEGIN_CASE.findall(body)
        case_id = case[0] if case else name
        suite.cases += case
        changed = {variable for block in INJECTED.findall(body)
                   for variable in ASSIGNED.findall(block)}
        statements = re.sub(r" _\n\s*", " ", body).split("\n")
        for statement in statements:
            for item, literal in EQUAL_DOUBLE.findall(statement):
                suite.literals[f"{case_id}/{item}"] = float(literal.rstrip("#"))
            for item in ASSERTION.findall(statement):
                suite.assertions.append(f"{case_id}/{item}")
                if any(re.search(rf"\b{variable}\b", statement) for variable in changed):
                    suite.injected.append(f"{case_id}/{item}")
                if name in skipped_calls:
                    suite.skipped.append(f"{case_id}/{item}")
        if name in skipped_calls:
            suite.skipped += case
    return suite


def failed_error(root: Path, commit: str, evidence: Evidence) -> int:
    """TEST_LCR_Harness.ERR_TEST_FAILED at the commit, as the signed Long VBA reports."""
    try:
        source = show(root, commit, [HARNESS])[0].decode("ascii", errors="replace")
    except RuntimeError:
        source = ""
    found = FAILED_CONSTANT.search(source)
    if found is None:
        evidence.findings.append(f"no ERR_TEST_FAILED in {HARNESS} at {commit[:12]}")
        return 0
    value = int(found.group(1), 16)
    return value - (1 << 32) if value >= 1 << 31 else value


def result(verdict: str, operation: str, complete: bool, kept: tuple[list[str], list[str]],
           failures: int, cleanup: str = "PASS", suite: str = "examples") -> dict[str, str]:
    """The RESULT record of a run, as the harness writes it."""
    return {"RESULT": verdict, "suite": suite, "operation": operation,
            "completeness": "COMPLETE" if complete else "INCOMPLETE",
            "cases": str(len(kept[0])), "assertions": str(len(kept[1])),
            "failures": str(failures), "cleanup": cleanup,
            "recovery": "NONE" if cleanup == "PASS" else "REQUIRED"}


def plans(suite: Suite) -> list[Plan]:
    skipped = set(suite.skipped)
    kept_cases = [case for case in suite.cases if case not in skipped]
    kept_assertions = [item for item in suite.assertions if item not in skipped]
    every = (suite.cases, suite.assertions)
    kept = (kept_cases, kept_assertions)
    return [Plan("NORMAL", *every, [], "PASS", result("PASS", "PASS", True, every, 0)),
            Plan("INJECTED_FAILURE", *every, suite.injected, "PASS",
                 result("FAIL", "FAIL", True, every, len(suite.injected))),
            Plan("SKIPPED_CASE", *kept, ["harness.completeness"], "PASS",
                 result("FAIL", "PASS", False, kept, 1)),
            Plan("CLEANUP_PROBLEM", *every, [], "FAIL",
                 result("FAIL", "PASS", True, every, 0, "FAIL"))]


def sequence(plan: Plan) -> list[tuple[str, str]]:
    """Every record the run writes, as (key, first value), in order."""
    records = [("RUN", plan.suite)]
    for case in plan.cases:
        records.append(("CASE", case))
        for item in (name for name in plan.assertions if name.startswith(f"{case}/")):
            records.append(("ASSERT", item))
            if item in plan.failing:
                records.append(("FAILURE", item))
    records += [("FAILURE", item) for item in plan.failing if "/" not in item]
    records += [("CASES", str(len(plan.cases))), ("ASSERTIONS", str(len(plan.assertions))),
                ("FAILURES", str(len(plan.failing)))]
    records += [("PRIMARY_FAILURE", plan.failing[0])] if plan.failing else []
    recovery = "NONE" if plan.cleanup == "PASS" else "REQUIRED"
    return records + [("CLEANUP", plan.cleanup), ("RECOVERY", recovery),
                      ("RESULT", plan.result["RESULT"])]


def parse_record(text: str, line: int) -> Record | None:
    match = RECORD.match(text)
    if not match:
        return None
    first, *rest = match.group(2).split("; ")
    fields = {}
    for part in rest:
        name, _, value = part.partition("=")
        fields[name] = value
    if "=" in first:
        name, _, value = first.partition("=")
        fields[name] = value
        first = ""
    return Record(match.group(1), first, fields, line)


def read_log(path: Path, problems: list[str]) -> list[Record]:
    records = []
    for number, text in enumerate(path.read_text(encoding="utf-8", errors="replace")
                                  .splitlines(), 1):
        record = parse_record(text, number)
        if record is None:
            problems.append(f"{path.name}:{number}: not a KEY=value record")
        else:
            records.append(record)
    if not records:
        problems.append(f"{path.name}: incomplete log: no record")
    return records


def check_sequence(name: str, records: list[Record], expected: list[tuple[str, str]],
                   problems: list[str]) -> bool:
    """The log holds exactly the expected records, in order: none missing, extra,
    repeated or contradicting the run's outcome."""
    for record, (key, value) in zip(records, expected, strict=False):
        if (record.key, record.value) != (key, value):
            problems.append(f"{name}:{record.line}: {record.key}={record.value}, "
                            f"expected {key}={value}")
            return False
    if len(records) < len(expected):
        key, value = expected[len(records)]
        problems.append(f"{name}: incomplete log: it ends before {key}={value}")
        return False
    if len(records) > len(expected):
        extra = records[len(expected)]
        problems.append(f"{name}:{extra.line}: {extra.key}={extra.value} after RESULT "
                        "(more than one run?)")
        return False
    return True


def expect(name: str, record: Record, wanted: dict[str, str], problems: list[str]) -> None:
    for key, value in wanted.items():
        actual = record.value if key == record.key else record.fields.get(key)
        if actual != value:
            problems.append(f"{name}:{record.line}: {record.key}={record.value}: {key}={actual}, "
                            f"expected {value}")


def check_fields(name: str, records: list[Record], plan: Plan, suite: Suite,
                 problems: list[str]) -> None:
    expected = {"CASES": str(suite.expected_cases), "ASSERTIONS": str(suite.expected_assertions)}
    detail = "no change reported" if plan.cleanup == "PASS" else SIMULATED_CLEANUP
    for record in records:
        if record.key == "RUN":
            expect(name, record, {"mode": plan.mode, "expected_cases": expected["CASES"],
                                  "expected_assertions": expected["ASSERTIONS"]}, problems)
        elif record.key == "ASSERT":
            status = "FAIL" if record.value in plan.failing else "PASS"
            expect(name, record, {"status": status}, problems)
        elif record.key in expected:
            expect(name, record, {"expected": expected[record.key]}, problems)
        elif record.key == "FAILURES":
            expect(name, record, {"errors": "0"}, problems)
        elif record.key == "CLEANUP":
            expect(name, record, {"detail": detail}, problems)
        elif record.key == "RESULT" and {"RESULT": record.value, **record.fields} != plan.result:
            problems.append(f"{name}:{record.line}: RESULT={record.value} with "
                            f"{record.fields}, expected {plan.result}")
    check_details(name, records, plan, suite, problems)


def check_details(name: str, records: list[Record], plan: Plan, suite: Suite,
                  problems: list[str]) -> None:
    """Each failure carries the detail its kind requires, the same in its ASSERT,
    FAILURE and PRIMARY_FAILURE records: an exact comparison its expected value
    from the commit's source and an actual value that differs from it, and the
    completeness failure the counts of the plan."""
    completeness = {"expected cases": f"{suite.expected_cases}, assertions={suite.expected_assertions}",
                    "observed cases": f"{len(plan.cases)}, assertions={len(plan.assertions)}"}
    details: dict[str, dict[str, str]] = {}
    for record in records:
        if record.key == "ASSERT" and record.fields.get("status") == "FAIL":
            details[record.value] = {key: value for key, value in record.fields.items()
                                     if key != "status"}
    for record in records:
        if record.key not in ("FAILURE", "PRIMARY_FAILURE"):
            continue
        wanted = completeness if record.value == "harness.completeness" else details.get(record.value)
        if wanted is not None and record.fields != wanted:
            problems.append(f"{name}:{record.line}: {record.key}={record.value}: detail "
                            f"{record.fields}, expected {wanted}")
    for item, fields in details.items():
        if item not in suite.literals:
            continue
        expected, actual = fields.get("expected"), fields.get("actual")
        if expected is None or actual is None:
            problems.append(f"{name}: ASSERT={item}: no expected= and actual= values")
        elif not (NUMBER.match(expected) and NUMBER.match(actual)):
            problems.append(f"{name}: ASSERT={item}: expected={expected}; actual={actual}: an exact "
                            "numeric comparison must report two finite numbers")
        else:
            if float(expected) != suite.literals[item]:
                problems.append(f"{name}: ASSERT={item}: expected={expected}, but the commit's "
                                f"suite expects {suite.literals[item]:g}")
            if float(actual) == float(expected):
                problems.append(f"{name}: ASSERT={item}: failed with actual equal to expected")


def count(name: str, records: list[Record], key: str, field_name: str,
          problems: list[str]) -> int | None:
    """The value of a count field, or None after reporting one that is not a count."""
    found = [record for record in records if record.key == key]
    if not found:
        return None
    text = found[-1].value if field_name == key else found[-1].fields.get(field_name, "")
    if not text.isdigit():
        problems.append(f"{name}:{found[-1].line}: {key} {field_name}={text!r} is not a count")
        return None
    return int(text)


def check_counts(name: str, records: list[Record], problems: list[str]) -> None:
    """The counts agree with one another and with the records they count, and
    every number compared in the log is finite."""
    for key, recorded, summary in (("CASE", "CASES", "cases"), ("ASSERT", "ASSERTIONS", "assertions"),
                                   ("FAILURE", "FAILURES", "failures")):
        logged = sum(record.key == key for record in records)
        totals = {f"{recorded}": count(name, records, recorded, recorded, problems),
                  f"RESULT {summary}": count(name, records, "RESULT", summary, problems)}
        for label, total in totals.items():
            if total is not None and total != logged:
                problems.append(f"{name}: inconsistent counts: {label}={total}, "
                                f"but {logged} {key} record(s)")
    run = count(name, records, "RUN", "expected_cases", problems)
    cases = count(name, records, "CASES", "expected", problems)
    if run is not None and cases is not None and run != cases:
        problems.append(f"{name}: inconsistent counts: RUN expected_cases={run}, CASES expected={cases}")
    for record in records:
        if record.key not in ("ASSERT", "FAILURE", "PRIMARY_FAILURE"):
            continue
        for key in ("expected", "actual"):
            value = record.fields.get(key)
            if value is None or value.startswith("'"):
                continue
            if not NUMBER.match(value) or not math.isfinite(float(value)):
                problems.append(f"{name}:{record.line}: {key}={value} is not a finite number")


def check_logs(folder: Path, suite: Suite, evidence: Evidence) -> dict[str, str]:
    """Check the four logs; return the RESULT record each mode requires."""
    results: dict[str, str] = {}
    for plan in plans(suite):
        filename = LOGS[plan.mode]
        path = folder / filename
        if not path.is_file():
            evidence.findings.append(f"{filename}: missing")
            evidence.modes[plan.mode] = "NOT_RUN (no log)"
            continue
        problems: list[str] = []
        records = read_log(path, problems)
        if records and check_sequence(filename, records, sequence(plan), problems):
            check_fields(filename, records, plan, suite, problems)
        check_counts(filename, records, problems)
        last = records[-1] if records else None
        results[plan.mode] = "; ".join(f"{key}={value}" for key, value in plan.result.items())
        if last is not None and last.key == "RESULT" and last.fields.get("operation") == "NOT_RUN":
            evidence.modes[plan.mode] = "NOT_RUN (start refused)"
        elif problems:
            evidence.modes[plan.mode] = "FAIL (did not end as required)"
        else:
            evidence.modes[plan.mode] = f"PASS (RESULT={plan.result['RESULT']}, as required)"
        evidence.findings += problems
    return results


def check_verification(folder: Path, results: dict[str, str], failed: int,
                       evidence: Evidence) -> None:
    path = folder / VERIFICATION
    if not path.is_file():
        evidence.findings.append(f"{VERIFICATION}: missing")
        return
    lines = path.read_text(encoding="utf-8", errors="replace").splitlines()
    modes = [line for line in lines if line.startswith("MODE=")]
    if [line.split(";", 1)[0].removeprefix("MODE=") for line in modes] != list(LOGS):
        evidence.findings.append(f"{VERIFICATION}: the modes are not {', '.join(LOGS)}, in order")
    for line in modes:
        mode = line.split(";", 1)[0].removeprefix("MODE=")
        errors = re.search(r"; required_error=(-?\d+); error=(-?\d+); ", line)
        report = re.search(r"; required=(RESULT=.*); actual=(RESULT=.*)$", line)
        if errors is None or report is None:
            evidence.findings.append(f"{VERIFICATION}: MODE={mode}: not a MODE record")
            continue
        if errors.group(1) != errors.group(2) or report.group(1) != report.group(2):
            evidence.findings.append(f"{VERIFICATION}: MODE={mode} did not end as required")
        required = 0 if mode == "NORMAL" else failed
        if errors.group(1) != str(required):
            evidence.findings.append(f"{VERIFICATION}: MODE={mode}: required_error={errors.group(1)}, "
                                     f"but the commit's suite requires {required}")
        if mode in results and report.group(1) != results[mode]:
            evidence.findings.append(f"{VERIFICATION}: MODE={mode}: the suite requires "
                                     f"{report.group(1)}, but its source gives {results[mode]}")
    if not lines or lines[-1] != f"VERIFICATION=PASS; modes={len(LOGS)}; deviations=0":
        evidence.findings.append(f"{VERIFICATION}: does not end with VERIFICATION=PASS; "
                                 f"modes={len(LOGS)}; deviations=0")


def unit_plan(name: str, suite: Suite) -> Plan:
    """What a passing NORMAL run of a unit suite logs."""
    every = (suite.cases, suite.assertions)
    return Plan("NORMAL", *every, [], "PASS", result("PASS", "PASS", True, every, 0, suite=name), suite=name)


def check_units(sources: dict[str, bytes], folder: Path, evidence: Evidence) -> None:
    """Each unit suite of the API passed, record for record, as its source at
    the commit requires."""
    for name, path in UNIT_SUITES.items():
        module = Path(path).stem
        source = sources.get(Path(path).name)
        filename = UNIT_LOGS[name]
        if source is None:
            evidence.findings.append(f"{path}: not a component of the development workbook")
            evidence.units[name] = "FAIL (no suite)"
            continue
        suite = read_suite(source, f"{module}_RunSuite", re.compile(rf"^\s+({module}_Case\w+)$", re.M))
        if (len(suite.cases), len(suite.assertions)) != (suite.expected_cases, suite.expected_assertions):
            evidence.findings.append(f"{path}: its runner calls {len(suite.cases)} case(s) and "
                                     f"{len(suite.assertions)} assertion(s), but it expects "
                                     f"{suite.expected_cases} and {suite.expected_assertions}")
        log = folder / filename
        if not log.is_file():
            evidence.findings.append(f"{filename}: missing")
            evidence.units[name] = "NOT_RUN (no log)"
            continue
        problems: list[str] = []
        records = read_log(log, problems)
        plan = unit_plan(name, suite)
        if records and check_sequence(filename, records, sequence(plan), problems):
            check_fields(filename, records, plan, suite, problems)
        check_counts(filename, records, problems)
        evidence.units[name] = "FAIL" if problems else (f"PASS ({len(suite.cases)} cases, "
                                                        f"{len(suite.assertions)} assertions)")
        evidence.findings += problems


def contract_tree(root: Path, commit: str, target: Path) -> None:
    """Write the contract, the categories and tests/contract/ as they are at the
    commit under target, so that check_contract.py validates the commit's
    fixtures with the commit's contract."""
    listed = git(root, "ls-tree", "-r", "--name-only", commit, "--", CONTRACT_DIR).decode().split("\n")
    paths = [str(check_contract.CONTRACT.as_posix()), str(check_contract.CATEGORIES.as_posix()), TEMPLATE,
             *[path for path in listed if path]]
    for path, data in zip(paths, show(root, commit, paths), strict=True):
        destination = target / path
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_bytes(data)


def report_records(report: dict[str, Any], name: str, key: str) -> list[str]:
    """The records the workbook writes for one validated folder: the first
    record, a FINDING per finding and a TOTAL per reconciliation row, in the
    order of the reference validator's report."""
    digests = {file: (report["files"].get(file) or {}).get("sha256") or "missing"
               for file in ("run", "assets", "flows")}
    records = [f"{key}={name}; status={report['status']}; findings={len(report['findings'])}; "
               f"fingerprint={report['fingerprint']}; run={digests['run']}; assets={digests['assets']}; "
               f"flows={digests['flows']}"]
    records += [f"FINDING={name}; code={item['code']}; file={item['file']}; record={item['record']}; "
                f"column={item['column']}" for item in report["findings"]]
    for file in ("assets", "flows", "run"):
        for item, value in (report["reconciliation"].get(file) or {}).items():
            groups = value.items() if isinstance(value, dict) else [("", value)]
            records += [f"TOTAL={name}; file={file}; item={item}; group={group}; value={total}"
                        for group, total in groups]
    return records


def log_lines(path: Path) -> list[str]:
    return [line for line in path.read_text(encoding="utf-8", errors="replace").splitlines() if line]


def compare_lines(name: str, actual: list[str], expected: list[str], problems: list[str]) -> bool:
    """The log holds exactly the expected records; report the first difference."""
    for number, (left, right) in enumerate(zip(actual, expected, strict=False), 1):
        if left != right:
            problems.append(f"{name}:{number}: {left[:160]!r}, expected {right[:160]!r}")
            return False
    if len(actual) != len(expected):
        problems.append(f"{name}: {len(actual)} record(s), expected {len(expected)}")
        return False
    return True


def check_contract_log(tree: Path, folder: Path, evidence: Evidence) -> None:
    """The workbook validated every folder of tests/contract/ as the reference
    validator does, and found the findings of expected.json."""
    path = folder / CONTRACT_LOG
    if not path.is_file():
        evidence.findings.append(f"{CONTRACT_LOG}: missing")
        return
    cases = sorted(entry for entry in (tree / CONTRACT_DIR).iterdir() if entry.is_dir())
    expected: list[str] = []
    reference = json.loads((tree / CONTRACT_DIR / "expected.json").read_text(encoding="utf-8"))["cases"]
    for case in cases:
        expected += report_records(check_contract.validate_run(tree, case), case.name, "CONTRACT")
    expected.append(f"END=CONTRACT; cases={len(cases)}")
    actual = log_lines(path)
    problems: list[str] = []
    compare_lines(CONTRACT_LOG, actual, expected, problems)
    for case in cases:
        found = [line.split("; ", 1)[1] for line in actual if line.startswith(f"FINDING={case.name}; ")]
        wanted = [f"code={code}; file={file}; record={record}; column={column}"
                  for code, file, record, column in reference.get(case.name, {}).get("findings", [])]
        if found != wanted:
            problems.append(f"{CONTRACT_LOG}: {case.name}: the findings are not those of expected.json")
        evidence.contract.append(f"{case.name}: {len(found)} finding(s), expected {len(wanted)}")
    evidence.findings += problems


def write_large(source: Path, target: Path, records: int) -> None:
    """A valid run folder with ``records`` flow records: run.csv and assets.csv
    of ``source``, and its flow records repeated, each with a new flow_id."""
    target.mkdir(parents=True, exist_ok=True)
    for name in ("run.csv", "assets.csv"):
        (target / name).write_bytes((source / name).read_bytes())
    header, *body = (source / "flows.csv").read_bytes().decode("utf-8").splitlines()
    rows = [header] + [f"F{number:07d}{body[(number - 1) % len(body)][body[(number - 1) % len(body)].index(';'):]}"
                       for number in range(1, records + 1)]
    (target / "flows.csv").write_bytes(("\n".join(rows) + "\n").encode("utf-8"))


def max_records(tree: Path) -> int:
    contract = json.loads((tree / check_contract.CONTRACT).read_text(encoding="utf-8"))
    return int(contract["format"]["max_records"])


def check_large_log(tree: Path, folder: Path, records: int | None, evidence: Evidence) -> None:
    """The workbook validated the large run folder as the reference validator
    does, and recorded the time it took."""
    path = folder / LARGE_LOG
    if not path.is_file():
        evidence.findings.append(f"{LARGE_LOG}: missing")
        return
    count = records if records is not None else max_records(tree)
    with tempfile.TemporaryDirectory(prefix="klcr-large-") as scratch:
        target = Path(scratch) / LARGE_NAME
        write_large(tree / CONTRACT_DIR / LARGE_SOURCE, target, count)
        expected = report_records(check_contract.validate_run(tree, target), LARGE_NAME, "LARGE")
    actual = log_lines(path)
    problems: list[str] = []
    timings: dict[str, str] = {}
    if actual:
        head = parse_record(actual[0], 1)
        if head is not None:
            timings = {key: head.fields.get(key, "") for key in TIMINGS}
            kept = [part for part in actual[0].split("; ") if part.split("=", 1)[0] not in TIMINGS]
            actual = ["; ".join(kept), *actual[1:]]
        for key, value in timings.items():
            if not value.isdigit():
                problems.append(f"{LARGE_LOG}:1: {key}={value!r} is not a number of milliseconds")
    compare_lines(LARGE_LOG, actual, expected, problems)
    if not problems:
        evidence.large = (f"{count} flow records validated; read {int(timings['read_ms']) / 1000:.1f} s, "
                          f"validated {int(timings['validate_ms']) / 1000:.1f} s")
    else:
        evidence.large = "FAIL"
    evidence.findings += problems


def check_sheets_log(tree: Path, folder: Path, evidence: Evidence) -> None:
    """The workbook wrote its input sheets out as the files that the commit's
    template gives, and validated them as the reference validator does."""
    path = folder / SHEETS_LOG
    if not path.is_file():
        evidence.findings.append(f"{SHEETS_LOG}: missing")
        return
    with tempfile.TemporaryDirectory(prefix="klcr-sheets-") as scratch:
        target = Path(scratch) / SHEETS_NAME
        files = sheet_route.write_sheet_files(tree / TEMPLATE, target)
        expected = report_records(check_contract.validate_run(tree, target), SHEETS_NAME, "SHEETS")
    records = sum(max(len(data.decode("utf-8").splitlines()) - 1, 0) for key, data in files.items() if key != "run")
    expected[0] += f"; records={records}"
    problems: list[str] = []
    compare_lines(SHEETS_LOG, log_lines(path), expected, problems)
    evidence.sheets = "FAIL" if problems else f"{records} records written from the sheets, as the reference"
    evidence.findings += problems


def check_inputs(root: Path, commit: str, folder: Path, sources: dict[str, bytes], records: int | None,
                 evidence: Evidence) -> None:
    check_units(sources, folder, evidence)
    with tempfile.TemporaryDirectory(prefix="klcr-contract-") as scratch:
        tree = Path(scratch)
        contract_tree(root, commit, tree)
        check_contract_log(tree, folder, evidence)
        check_large_log(tree, folder, records, evidence)
        check_sheets_log(tree, folder, evidence)


def check_host(folder: Path, evidence: Evidence) -> None:
    path = folder / ENVIRONMENT
    if path.is_file():
        evidence.environment = read_fields(path)
        missing = [key for key in ENVIRONMENT_FIELDS if not evidence.environment.get(key)]
        if missing:
            evidence.findings.append(f"{ENVIRONMENT}: no {', '.join(missing)}")
        for key, value in SUPPORTED.items():
            if evidence.environment.get(key) and evidence.environment[key] != value:
                evidence.findings.append(f"{ENVIRONMENT}: not the supported target: {key}="
                                         f"{evidence.environment[key]}, expected {value}")
    else:
        evidence.findings.append(f"{ENVIRONMENT}: missing")
    path = folder / HOST_STATE
    if path.is_file():
        state = read_fields(path)
        if not state.get("before") or state.get("before") != state.get("after"):
            evidence.findings.append(f"{HOST_STATE}: the host state after the runs "
                                     f"({state.get('after')}) is not the state before "
                                     f"({state.get('before')})")
        if state.get("cleanup") != "PASS":
            evidence.findings.append(f"{HOST_STATE}: cleanup={state.get('cleanup')}, expected PASS")
    else:
        evidence.findings.append(f"{HOST_STATE}: missing")
    path = folder / HOST
    if not path.is_file():
        evidence.findings.append(f"{HOST}: missing: write the Windows build, the references and "
                                 "the compile result")
        return
    evidence.host = read_fields(path)
    for key in HOST_FIELDS:
        if not evidence.host.get(key):
            evidence.findings.append(f"{HOST}: no {key}=")
    references = tuple(item.strip() for item in evidence.host.get("references", "").split(";"))
    if evidence.host.get("references") and sorted(references) != sorted(REFERENCES):
        evidence.findings.append(f"{HOST}: references must be exactly {'; '.join(REFERENCES)}")
    if evidence.host.get("compile") and evidence.host["compile"] != "PASS":
        evidence.findings.append(f"{HOST}: compile={evidence.host['compile']}, expected PASS")


def check_files(folder: Path, evidence: Evidence) -> None:
    """Every file of the run is newer than the build, and none holds a path."""
    candidate = folder / CANDIDATE
    built = candidate.stat().st_mtime if candidate.is_file() else None
    for name in (*RUN_OUTPUTS, HOST, CANDIDATE):
        path = folder / name
        if not path.is_file():
            continue
        if built is not None and name != CANDIDATE and path.stat().st_mtime < built:
            evidence.findings.append(f"{name}: older than {CANDIDATE}: left from an earlier run "
                                     "(stale)")
        if PATH.search(path.read_text(encoding="utf-8", errors="replace")):
            evidence.findings.append(f"{name}: holds a file path; remove machine details")


def check(root: Path, commit: str, folder: Path, large_records: int | None = None) -> Evidence:
    """Check the evidence folder against the commit. ``large_records`` replaces
    the contract's maximum as the size of the large run, for tests."""
    evidence = Evidence()
    evidence.ran = folder.is_dir() and any((folder / name).is_file() for name in RUN_OUTPUTS)
    if not evidence.ran:
        evidence.modes = dict.fromkeys(LOGS, "NOT_RUN (no log)")
        return evidence
    check_candidate(root, commit, folder, evidence)
    sources = check_sources(root, commit, folder, evidence)
    suite = read_suite(sources.get(Path(EXAMPLES).name, b""))
    if not suite.cases:
        evidence.findings.append(f"no example suite in {EXAMPLES} at {commit[:12]}")
    if len(suite.injected) != 1:
        evidence.findings.append(f"{EXAMPLES} at {commit[:12]}: INJECTED_FAILURE must change "
                                 f"exactly one assertion, found {suite.injected}")
    results = check_logs(folder, suite, evidence)
    check_verification(folder, results, failed_error(root, commit, evidence), evidence)
    check_inputs(root, commit, folder, sources, large_records, evidence)
    check_host(folder, evidence)
    check_files(folder, evidence)
    return evidence


def verdict(evidence: Evidence) -> str:
    if not evidence.ran:
        return "NOT_RUN"
    return "FAIL" if evidence.findings else "PASS"


def report(commit: str, evidence: Evidence) -> str:
    environment = "; ".join(f"{key}={evidence.environment.get(key, '')}"
                            for key in ENVIRONMENT_FIELDS)
    lines = [f"Candidate commit: {commit}",
             f"Built from: {evidence.candidate.get('commit', '')} "
             f"(worktree={evidence.candidate.get('worktree', '')})",
             f"Environment: {environment}",
             f"Windows: {evidence.host.get('windows', '')}",
             f"References: {evidence.host.get('references', '')}",
             f"Compile: {evidence.host.get('compile', '')}",
             "Modes:"]
    lines += [f"  {mode}: {status}" for mode, status in evidence.modes.items()]
    lines.append("Unit suites:")
    lines += [f"  {name}: {status}" for name, status in evidence.units.items()]
    lines.append("Contract folders (workbook findings, expected.json findings):")
    lines += [f"  {line}" for line in evidence.contract]
    lines.append(f"Large run: {evidence.large or 'not checked'}")
    lines.append(f"Input sheets: {evidence.sheets or 'not checked'}")
    if evidence.host.get("memory"):
        lines.append(f"Excel peak working set: {evidence.host['memory']}")
    lines.append("Fingerprints (Git blob ids at the commit):")
    lines += [f"  {name} {blob}" for name, blob in sorted(evidence.hashes.items())]
    lines += [f"FAIL: {finding}" for finding in evidence.findings]
    status = verdict(evidence)
    if status == "NOT_RUN":
        lines.append("NOT_RUN: the folder holds no output of a run")
    lines.append(f"excel-run: {status} (evidence checked against the commit; Excel is not run "
                 "here and no LCR calculation is validated)")
    return "\n".join(lines)


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__,
                                     formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("evidence", type=Path, nargs="?", help="folder holding the run's evidence")
    parser.add_argument("--commit", help="the commit the workbook was built from")
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--write-large", type=Path, metavar="FOLDER",
                        help="write the large run folder instead of checking evidence")
    args = parser.parse_args(argv)
    root = args.root.resolve()
    if args.write_large is not None:
        write_large(root / CONTRACT_DIR / LARGE_SOURCE, args.write_large, max_records(root))
        print(f"large run written: {max_records(root)} flow records")
        return 0
    if args.evidence is None or not args.commit:
        parser.error("the evidence folder and --commit are required")
    try:
        commit = git(root, "rev-parse", "--verify", f"{args.commit}^{{commit}}").decode().strip()
    except RuntimeError as error:
        print(f"excel-run: NOT_RUN (commit {args.commit} not found: {error})")
        return 2
    evidence = check(root, commit, args.evidence)
    print(report(commit, evidence))
    return {"PASS": 0, "FAIL": 1}.get(verdict(evidence), 2)


if __name__ == "__main__":
    sys.exit(main())

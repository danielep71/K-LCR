#!/usr/bin/env python3
"""Compare a recorded Excel run of the prototype with the prototype's own model.

Reads the log that tools/Run-KLCR-PrototypeRun.ps1 writes (#255) and checks it
against the commit it names, without Excel:

- the run: the commit, a clean worktree, the manifest's Git blob id, the host
  (Microsoft Excel, 64-bit) and the compile result;
- both engine self-tests, and the same Excel state (Calculation,
  ScreenUpdating, EnableEvents) before and after every step;
- the demonstration data (BASE): every figure of Results, every LineCalc row
  and the formula check against compute() and the data of tools/lcr_spec.py at
  that commit;
- the cases N1 to N6: which figures are written, withheld, cleared or left;
- the four buttons: each is on its sheet, visible, with its macro assigned, and
  that macro, run by name, shows its message. No mouse click is recorded.

The figures are equal within an absolute 0.000001 or a relative 0.000000001
(the ratio within an absolute 0.000000001), the default bounds of
docs/methodology/TEST_CASES.md. A PASS is consistency with the prototype's own
model, not validation: lcr_spec.py is not an independent oracle.

The log is UTF-8 text, one record per line, fields separated by tabs; \\\\, \\t
and \\n escape a backslash, a tab and a line break inside a field.

Usage: python tools/check_prototype_run.py LOG [--root REPOSITORY]

Exit status: 0 PASS, 1 FAIL, 2 NOT_RUN: no log, or the commit cannot be read.
"""

from __future__ import annotations

import argparse
import importlib.util
import math
import re
import subprocess
import sys
import tempfile
from collections.abc import Sequence
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
MANIFEST = "tools/vba-projects.json"
SPEC = "tools/lcr_spec.py"
VERDICT = "consistency with the prototype's own model, not validation"
ABSOLUTE = 1e-6
ABSOLUTE_RATIO = 1e-9
RELATIVE = 1e-9
META = ("commit", "worktree", "manifest", "host", "version", "build", "os", "vbe", "windows", "decimal",
        "country", "compile")
# The columns of Results, from C: the scope and the line count, then these.
FIGURES = ("L1", "L1CB", "L2A", "L2B", "A1", "A1CB", "A2A", "A2B", "Excess", "Buffer", "TO", "FEI", "IHC",
           "IC", "Reduction", "NLO", "LCR", "Surplus")
FIGURE_COLUMNS = dict(zip(FIGURES, "EFGHIJKLMNOPQRSTUV", strict=True))
# The figures that the prototype leaves blank when it withholds a scope.
WITHHELD = ("Excess", "Buffer", "Reduction", "NLO", "LCR", "Surplus")
STATUS_COLUMN, BUFFER_CHECK, OUTFLOW_CHECK, CHECK_COLUMN = "W", "X", "Y", "Z"
RESULTS_ROW, LINES_ROW, CHECKS_ROW = 7, 6, 6
SCOPES = ("EUR", "USD", "TOTAL")
CLEARED = "No results yet: press Run LCR."
STEPS = (
    ("BASE", "TEST_Engine.SelfTestReport"), ("BASE", "M_Main.AutomationRun"),
    ("BASE", "TEST_Engine.SelfTestReport"), ("BASE", "M_Main.AutomationValidate"),
    ("N1", "M_Main.AutomationRun"), ("N2", "M_Main.AutomationRun"), ("N3", "M_Main.AutomationRun"),
    ("N4", "M_Main.AutomationValidate"), ("N5", "M_Main.AutomationRun"), ("N5", "M_Main.ClearOutputs"),
    ("N6", "M_Main.AutomationRun"), ("N6", "M_Main.AutomationValidate"),
)
SNAPSHOTS = ("BASE", "BASE-VALIDATED", "N1", "N2", "N3", "N4", "N5", "N6")
BUTTONS = (("Results", "Run LCR", "RunLCR"), ("Results", "Self-test", "RunSelfTest"),
           ("HQLA", "Validate inputs", "ValidateInputs"), ("Results", "Clear outputs", "ClearOutputs"))
ESCAPE = re.compile(r"\\(.)")
PATH = re.compile(r"[A-Za-z]:\\|\\\\\w|/(?:home|Users)/")

Value = float | bool | str


class LogError(Exception):
    """The log cannot be read as a prototype run."""


@dataclass
class Step:
    case: str
    macro: str
    before: str
    after: str
    result: str


@dataclass
class Run:
    meta: dict[str, str] = field(default_factory=dict)
    steps: list[Step] = field(default_factory=list)
    cells: dict[str, dict[tuple[str, str], Value]] = field(default_factory=dict)
    buttons: list[tuple[str, str, str, str, str, str, str]] = field(default_factory=list)
    complete: bool = False

    def cell(self, snapshot: str, sheet: str, address: str) -> Value | None:
        return self.cells.get(snapshot, {}).get((sheet, address))

    def rows(self, snapshot: str, sheet: str, first: int, columns: str) -> list[list[Value | None]]:
        """The rows from ``first`` down to the last one that holds a value."""
        used = [int(address[1:]) for name, address in self.cells.get(snapshot, {}) if name == sheet]
        last = max((row for row in used if row >= first), default=first - 1)
        return [[self.cell(snapshot, sheet, f"{column}{row}") for column in columns]
                for row in range(first, last + 1)]


def unescape(text: str) -> str:
    return ESCAPE.sub(lambda match: {"t": "\t", "n": "\n"}.get(match.group(1), match.group(1)), text)


def parse_value(kind: str, text: str) -> Value:
    if kind == "number":
        number = float(text)
        if not math.isfinite(number):
            raise LogError(f"a number is not finite: {text}")
        return number
    if kind == "boolean":
        return text == "True"
    if kind == "error":
        return f"#ERROR {text}"
    return text


def parse(text: str) -> Run:
    """The log as a Run; a record it does not know is an error."""
    lines = text.splitlines()
    if not lines or lines[0].split("\t") != ["klcr-prototype-run", "1"]:
        raise LogError("the first line is not a prototype run of version 1")
    run = Run()
    for number, line in enumerate(lines[1:], 2):
        kind, *fields = [unescape(part) for part in line.split("\t")]
        try:
            match kind, fields:
                case "meta", [key, value]:
                    run.meta[key] = value
                case "step", [case, macro, before, after, result]:
                    run.steps.append(Step(case, macro, before, after, result))
                case "snapshot", [name]:
                    run.cells[name] = {}
                case "cell", [name, sheet, address, value_kind, value]:
                    run.cells[name][(sheet, address)] = parse_value(value_kind, value)
                case "button", [sheet, label, address, macro, outcome, title, message]:
                    run.buttons.append((sheet, label, address, macro, outcome, title, message))
                case "end", ["complete"]:
                    run.complete = True
                case _:
                    raise LogError(f"line {number} is not a known record: {kind}")
        except (KeyError, ValueError) as error:
            raise LogError(f"line {number} cannot be read: {error}") from error
    return run


def git(root: Path, *args: str) -> bytes:
    return subprocess.run(["git", "-C", str(root), *args], capture_output=True, check=True).stdout


def load_spec(root: Path, commit: str) -> Any:
    """tools/lcr_spec.py as it was at the commit."""
    with tempfile.TemporaryDirectory(prefix="klcr-spec-") as folder:
        path = Path(folder) / "lcr_spec_at_commit.py"
        path.write_bytes(git(root, "show", f"{commit}:{SPEC}"))
        description = importlib.util.spec_from_file_location("lcr_spec_at_commit", path)
        assert description is not None and description.loader is not None
        module = importlib.util.module_from_spec(description)
        description.loader.exec_module(module)
    return module


def close(got: Value | None, expected: float, absolute: float = ABSOLUTE) -> bool:
    if isinstance(got, bool) or not isinstance(got, float):
        return False
    return abs(got - expected) <= max(absolute, RELATIVE * abs(expected))


class Checker:
    """Collects the findings and the report lines of one run."""

    def __init__(self, run: Run, spec: Any, manifest: str) -> None:
        self.run = run
        self.spec = spec
        self.manifest = manifest
        self.findings: list[str] = []
        self.report: list[str] = []

    def expect(self, ok: bool, message: str) -> bool:
        if not ok:
            self.findings.append(message)
        return ok

    def check(self) -> None:
        self.check_meta()
        self.check_steps()
        self.check_figures("BASE", self.spec.compute(), {scope: "VALID" for scope in SCOPES})
        self.check_lines()
        self.check_base_checks()
        self.check_cases()
        self.check_buttons()

    def check_meta(self) -> None:
        meta = self.run.meta
        for key in META:
            self.expect(bool(meta.get(key)), f"the log holds no {key}")
        self.expect(meta.get("worktree") == "clean", "the worktree was not clean")
        self.expect(meta.get("manifest") == self.manifest, f"the manifest is not the commit's ({MANIFEST})")
        self.expect(meta.get("host") == "Microsoft Excel", f"the host is {meta.get('host')}, not Microsoft Excel")
        self.expect("64-bit" in meta.get("os", ""), f"Excel is not 64-bit: {meta.get('os')}")
        self.expect(meta.get("compile") == "PASS", f"the compile result is {meta.get('compile')}")
        self.expect(self.run.complete, "the run stopped before its end")
        for key in META:
            self.report.append(f"  {key}: {meta.get(key, '(missing)')}")

    def check_steps(self) -> None:
        done = tuple((step.case, step.macro) for step in self.run.steps)
        self.expect(done == STEPS, f"the steps are not the {len(STEPS)} expected ones: {done}")
        self.expect(tuple(self.run.cells) == SNAPSHOTS, f"the snapshots are {tuple(self.run.cells)}")
        self.report.append("Steps (case, command, outcome):")
        for step in self.run.steps:
            self.report.append(f"  {step.case} {step.macro}: {step.result or '(no text)'}")
            self.expect(step.before == step.after, f"{step.case} {step.macro}: the Excel state changed from "
                                                   f"{step.before} to {step.after}")
            self.expect(not step.result.startswith("ERROR"), f"{step.case} {step.macro}: {step.result}")
        tests = [step.result for step in self.run.steps if step.macro == "TEST_Engine.SelfTestReport"]
        self.expect(tests == ["PASS 22/22", "PASS 25/25"], f"the self-tests gave {tests}")

    def check_figures(self, snapshot: str, expected: dict[str, dict[str, float | None]],
                      statuses: dict[str, str]) -> None:
        """The Results rows of a snapshot against figures of compute()."""
        rows = self.run.rows(snapshot, "Results", RESULTS_ROW, "C")
        names = [row[0] for row in rows]
        if not self.expect(names == list(SCOPES), f"{snapshot}: the scopes are {names}"):
            return
        requirement = next(item[2] for item in self.spec.PARAMS if item[0] == "LCRRequirement")
        self.report.append(f"{snapshot}, figures against compute():")
        for offset, scope in enumerate(SCOPES):
            row = RESULTS_ROW + offset
            figures = dict(expected[scope])
            figures["Reduction"] = (figures["TO"] or 0.0) - (figures["NLO"] or 0.0)
            figures["Surplus"] = (figures["Buffer"] or 0.0) - requirement * (figures["NLO"] or 0.0)
            withheld = statuses[scope].startswith("INCOMPLETE")
            equal = 0
            worst = 0.0
            for name, column in FIGURE_COLUMNS.items():
                got = self.run.cell(snapshot, "Results", f"{column}{row}")
                if withheld and name in WITHHELD:
                    equal += self.expect(got is None, f"{snapshot} {scope} {name}: {got}, expected blank")
                    continue
                want = figures[name]
                assert want is not None
                bound = ABSOLUTE_RATIO if name == "LCR" else ABSOLUTE
                equal += self.expect(close(got, want, bound), f"{snapshot} {scope} {name}: {got}, expected {want}")
                if isinstance(got, float):
                    worst = max(worst, abs(got - want))
            status = self.run.cell(snapshot, "Results", f"{STATUS_COLUMN}{row}")
            self.expect(status == statuses[scope], f"{snapshot} {scope}: status {status}, expected {statuses[scope]}")
            check = self.run.cell(snapshot, "Results", f"{CHECK_COLUMN}{row}")
            self.expect(check == ("n/a" if withheld else "OK"), f"{snapshot} {scope}: formula check {check}")
            if not withheld:
                for name, column in (("Buffer", BUFFER_CHECK), ("NLO", OUTFLOW_CHECK)):
                    got = self.run.cell(snapshot, "Results", f"{column}{row}")
                    want = figures[name]
                    assert want is not None
                    self.expect(close(got, want), f"{snapshot} {scope} formula of {name}: {got}, expected {want}")
            ratio = self.run.cell(snapshot, "Results", f"{FIGURE_COLUMNS['LCR']}{row}")
            self.report.append(f"  {scope}: {equal} of {len(FIGURES)} figures equal, largest difference {worst:.3g}; "
                               f"LCR {ratio if ratio is not None else '(blank)'}; {status}; check {check}")

    def expected_lines(self) -> list[list[Value | None]]:
        """The LineCalc rows, C to Q, that the data of lcr_spec.py give."""
        category = {item[0]: item for item in self.spec.CATALOGUE}
        fx = {code: float(rate) for code, _, rate in self.spec.FX}
        kinds = (("HQLA", "Haircut", self.spec.HQLA), ("Outflows", "Outflow rate", self.spec.OUTFLOWS),
                 ("Inflows", "Inflow rate", self.spec.INFLOWS))
        rows: list[list[Value | None]] = []
        for sheet, label, items in kinds:
            for offset, (identifier, _, code, ccy, amount, *rest) in enumerate(items):
                factor = float(category[code][4])
                converted = amount * fx[ccy]
                unwind = float(rest[0]) if rest else None
                if unwind is None:
                    weighted, adjusted = converted * factor, None
                else:
                    weighted = converted * (1 - factor)
                    adjusted = (amount + unwind) * fx[ccy] * (1 - factor)
                rows.append([sheet, float(5 + offset), identifier, code, category[code][2], ccy, float(amount), unwind,
                             fx[ccy], converted, factor, label, weighted, adjusted, "INCLUDED"])
        return rows

    def check_lines(self) -> None:
        expected = self.expected_lines()
        rows = self.run.rows("BASE", "LineCalc", LINES_ROW, "CDEFGHIJKLMNOPQ")
        self.expect(len(rows) == len(expected), f"LineCalc holds {len(rows)} rows, expected {len(expected)}")
        equal = 0
        for got, want in zip(rows, expected, strict=False):
            different = [f"{column}={value}, expected {wanted}"
                         for column, value, wanted in zip("CDEFGHIJKLMNOPQ", got, want, strict=True)
                         if not (close(value, wanted) if isinstance(wanted, float) else same_text(value, wanted))]
            equal += self.expect(not different, f"LineCalc {want[2]}: {'; '.join(different)}")
        self.report.append(f"LineCalc: {equal} of {len(expected)} rows equal")

    def checks(self, snapshot: str) -> list[list[Value | None]]:
        return self.run.rows(snapshot, "Checks", CHECKS_ROW, "CDEFGH")

    def severities(self, snapshot: str) -> dict[str, list[str]]:
        """The codes of the Checks rows by severity."""
        found: dict[str, list[str]] = {}
        for row in self.checks(snapshot):
            found.setdefault(str(row[0]), []).append(str(row[5]))
        return found

    def check_base_checks(self) -> None:
        self.expect("ERROR" not in self.severities("BASE"), "the demonstration data wrote an ERROR on Checks")
        self.expect(self.results("BASE-VALIDATED") == self.results("BASE"),
                    "Validate inputs changed Results after the run of the demonstration data")

    def results(self, snapshot: str) -> dict[str, Value]:
        return {address: value for (sheet, address), value in self.run.cells.get(snapshot, {}).items()
                if sheet == "Results"}

    def figure_rows(self, snapshot: str) -> int:
        return len(self.run.rows(snapshot, "Results", RESULTS_ROW, "C"))

    def check_cases(self) -> None:
        kept = [item for item in self.spec.HQLA if item[0] != "H001"]
        partial = self.spec.compute(hqla=kept)
        eur = sum(item[3] == "EUR" for items in (self.spec.HQLA, self.spec.OUTFLOWS, self.spec.INFLOWS)
                  for item in items)
        total = len(self.spec.HQLA) + len(self.spec.OUTFLOWS) + len(self.spec.INFLOWS)
        self.check_figures("N1", partial, {"EUR": f"INCOMPLETE: 1 of {eur} line(s) rejected", "USD": "VALID",
                                           "TOTAL": f"INCOMPLETE: 1 of {total} line(s) rejected"})
        self.check_figures("N2", partial, {"EUR": f"PARTIAL: 1 of {eur} line(s) excluded", "USD": "VALID",
                                           "TOTAL": f"PARTIAL: 1 of {total} line(s) excluded"})
        for case in ("N1", "N2", "N4", "N6"):
            self.expect(len(self.severities(case).get("ERROR", [])) == 1, f"{case}: Checks does not hold one ERROR")
        self.expect(bool(self.severities("N3").get("ERROR")), "N3: Checks holds no ERROR")
        for case in ("N3", "N4", "N5"):
            self.expect(self.figure_rows(case) == 0, f"{case}: Results holds figures")
        self.expect(self.run.cell("N5", "Results", "C4") == CLEARED, "N5: Results was not reset")
        for sheet, first in (("LineCalc", LINES_ROW), ("Checks", CHECKS_ROW)):
            self.expect(not self.run.rows("N5", sheet, first, "C"), f"N5: {sheet} holds rows")
        self.expect(self.without_time("N6") == self.without_time("BASE"),
                    "N6: Validate inputs changed the figures of the earlier run")
        self.report.append("Cases (PD-08 and PD-09 are items of docs/PROTOTYPE.md):")
        notes = {"N1": "withheld", "N2": "a ratio on the remaining lines (PD-08)", "N3": "stopped",
                 "N4": "validated only, no earlier run (PD-09)", "N5": "cleared",
                 "N6": "validated only: the figures of the earlier run stay (PD-09)"}
        for case, note in notes.items():
            codes = "; ".join(f"{severity} {', '.join(sorted(set(items)))}"
                              for severity, items in self.severities(case).items())
            self.report.append(f"  {case}: {note}; {self.figure_rows(case)} Results row(s); Checks: {codes or 'empty'}")

    def without_time(self, snapshot: str) -> dict[str, Value]:
        """Results without its status line, which holds the time of the run."""
        return {address: value for address, value in self.results(snapshot).items() if address != "C4"}

    def check_buttons(self) -> None:
        self.report.append("Buttons, their assigned macro run by name (no mouse click):")
        done = tuple((sheet, label, macro) for sheet, label, _, macro, *_ in self.run.buttons)
        self.expect(done == BUTTONS, f"the buttons recorded are {done}")
        results = {(step.case, step.macro): step.result for step in self.run.steps}
        messages = {"Run LCR": results.get(("BASE", "M_Main.AutomationRun")), "Self-test": "PASS 25/25",
                    "Validate inputs": results.get(("BASE", "M_Main.AutomationValidate")),
                    "Clear outputs": f"Results C4: {CLEARED}"}
        for sheet, label, address, macro, outcome, title, message in self.run.buttons:
            self.report.append(f"  {label} ({sheet} {address}, {macro}): {outcome}; [{title}] {message}")
            self.expect(outcome == "started" and message == messages.get(label),
                        f"button {label}: {outcome}, {message!r}, expected {messages.get(label)!r}")


def same_text(value: Value | None, wanted: Value | None) -> bool:
    """Equal, where a blank cell and a number that holds a code are the same
    value in two notations: Excel reads the class 75 as a number."""
    if isinstance(value, float) and not isinstance(value, bool) and value.is_integer():
        value = str(int(value))
    return value == wanted


def check_log(path: Path, root: Path) -> tuple[int, list[str]]:
    """The exit status and the report of one log."""
    if not path.is_file():
        return 2, ["prototype-run: NOT_RUN (no log)"]
    text = path.read_text(encoding="utf-8")
    try:
        run = parse(text)
        commit = git(root, "rev-parse", "--verify", f"{run.meta.get('commit', '')}^{{commit}}").decode().strip()
        manifest = git(root, "rev-parse", f"{commit}:{MANIFEST}").decode().strip()
        spec = load_spec(root, commit)
    except LogError as error:
        return 1, [f"FINDING: {error}", "prototype-run: FAIL"]
    except subprocess.CalledProcessError:
        return 2, ["prototype-run: NOT_RUN (the commit of the log cannot be read)"]
    checker = Checker(run, spec, manifest)
    checker.expect(not PATH.search(text), "the log holds a path")
    checker.check()
    lines = ["Prototype run", *checker.report, *(f"FINDING: {finding}" for finding in checker.findings)]
    verdict = f"FAIL ({len(checker.findings)} finding(s))" if checker.findings else "PASS"
    return (1 if checker.findings else 0), [*lines, f"prototype-run: {verdict}; {VERDICT}"]


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Compare a recorded prototype run with tools/lcr_spec.py.")
    parser.add_argument("log", type=Path)
    parser.add_argument("--root", type=Path, default=ROOT)
    args = parser.parse_args(argv)
    status, lines = check_log(args.log, args.root)
    sys.stdout.reconfigure(encoding="utf-8")  # type: ignore[union-attr]
    print("\n".join(lines))
    return status


if __name__ == "__main__":
    sys.exit(main())

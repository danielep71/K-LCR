"""Positive and negative log fixtures for check_prototype_run.py.

The log is synthetic: its figures are those of tools/lcr_spec.py at HEAD, in
the layout of the prototype's output sheets, and its messages are written
here from the prototype's code. None was recorded in Excel.
"""

from __future__ import annotations

import contextlib
import io
import tempfile
import unittest
from pathlib import Path
from typing import Any

import check_prototype_run
import lcr_spec
from check_prototype_run import check_log, git

ROOT = Path(__file__).resolve().parents[1]
COMMIT = git(ROOT, "rev-parse", "HEAD").decode().strip()
MANIFEST = git(ROOT, "rev-parse", "HEAD:tools/vba-projects.json").decode().strip()
STATE = "-4105/True/True"
RUN = ("LCR TOTAL 194.8% (VALID). 2 currency scope(s); 46 line(s), 0 rejected; 0 error(s), "
       "0 warning(s).")
VALIDATED = "Validation: 46 line(s); 0 error(s), 0 warning(s)."
RESET = "No results yet: press Run LCR."
CELLS = "EFGHIJKLMNOPQRSTUV"
KEYS = ("L1", "L1CB", "L2A", "L2B", "A1", "A1CB", "A2A", "A2B", "Excess", "Buffer", "TO", "FEI", "IHC", "IC")
VALID = dict.fromkeys(("EUR", "USD", "TOTAL"), "VALID")
FINDING = ("ERROR", "HQLA", "5", "H001", "Amount below zero", "LCR-L007")
Row = list[str]


def record(*fields: object) -> str:
    return "\t".join(str(item).replace("\\", "\\\\").replace("\t", "\\t").replace("\n", "\\n") for item in fields)


def step(case: str, macro: str, result: str) -> str:
    return record("step", case, macro, STATE, STATE, result)


def number(name: str, sheet: str, address: str, value: float) -> str:
    return record("cell", name, sheet, address, "number", repr(float(value)))


def text(name: str, sheet: str, address: str, value: str) -> str:
    return record("cell", name, sheet, address, "text", value)


def results(name: str, figures: dict[str, dict[str, float | None]], statuses: dict[str, str]) -> Row:
    """The Results rows of a run: blank figures where a scope is withheld."""
    rows = [text(name, "Results", "C4", "Last run"), text(name, "Results", "C6", "Scope")]
    for row, (scope, status) in enumerate(statuses.items(), 7):
        values = figures[scope]
        buffer, total, net, ratio = (values[key] or 0.0 for key in ("Buffer", "TO", "NLO", "LCR"))
        cells = [values[key] or 0.0 for key in KEYS] + [total - net, net, ratio, buffer - net]
        rows.append(text(name, "Results", f"C{row}", scope))
        rows += [number(name, "Results", f"{column}{row}", value)
                 for column, value in zip(CELLS, cells, strict=True)
                 if not (status.startswith("INCOMPLETE") and column in "MNSTUV")]
        rows.append(text(name, "Results", f"W{row}", status))
        if status.startswith("INCOMPLETE"):
            rows.append(text(name, "Results", f"Z{row}", "n/a"))
        else:
            rows += [number(name, "Results", f"X{row}", buffer), number(name, "Results", f"Y{row}", net),
                     text(name, "Results", f"Z{row}", "OK")]
    return rows


def line_rows() -> Row:
    """The LineCalc rows of the demonstration data."""
    classes = {item[0]: (item[2], item[4]) for item in lcr_spec.CATALOGUE}
    rates = {"EUR": 1.0, **{code: rate for code, _, rate in lcr_spec.FX}}
    rows: Row = []
    target = 6
    sheets: tuple[tuple[str, str, Any], ...] = (
        ("HQLA", "Haircut", lcr_spec.HQLA), ("Outflows", "Outflow rate", lcr_spec.OUTFLOWS),
        ("Inflows", "Inflow rate", lcr_spec.INFLOWS))
    for sheet, label, items in sheets:
        for source, item in enumerate(items, 5):
            amount, rate, (kind, factor) = item[4], rates[item[3]], classes[item[2]]
            share = 1 - factor if sheet == "HQLA" else factor
            values: dict[str, object] = {"C": sheet, "D": source, "E": item[0], "F": item[2], "G": kind, "H": item[3],
                                         "I": amount, "K": rate, "L": amount * rate, "M": factor, "N": label,
                                         "O": amount * rate * share, "Q": "INCLUDED"}
            if sheet == "HQLA":
                values |= {"J": item[5], "P": (amount + item[5]) * rate * share}
            for column, value in values.items():
                rows.append(text("BASE", "LineCalc", f"{column}{target}", value) if isinstance(value, str)
                            else number("BASE", "LineCalc", f"{column}{target}", float(str(value))))
            target += 1
    return rows


def check_rows(name: str, *findings: tuple[str, ...]) -> Row:
    return [text(name, "Checks", f"{column}{row}", value)
            for row, finding in enumerate(findings, 6) for column, value in zip("CDEFGH", finding, strict=True)]


def log() -> str:
    """A complete passing log."""
    full = lcr_spec.compute()
    partial = lcr_spec.compute(hqla=[item for item in lcr_spec.HQLA if item[0] != "H001"])
    info = ("INFO", "", "", "", "Run complete", "LCR-R001")
    meta = {"commit": COMMIT, "worktree": "clean", "manifest": MANIFEST, "host": "Microsoft Excel",
            "version": "16.0", "build": "1", "os": "Windows (64-bit) NT 10.00", "vbe": "7.01", "windows": "Windows",
            "decimal": ",", "country": "39", "compile": "PASS"}
    withheld = {"EUR": "INCOMPLETE: 1 of 35 line(s) rejected", "USD": "VALID",
                "TOTAL": "INCOMPLETE: 1 of 46 line(s) rejected"}
    excluded = {"EUR": "PARTIAL: 1 of 35 line(s) excluded", "USD": "VALID",
                "TOTAL": "PARTIAL: 1 of 46 line(s) excluded"}
    lines = [
        record("klcr-prototype-run", 1), *(record("meta", key, value) for key, value in meta.items()),
        step("BASE", "TEST_Engine.SelfTestReport", "PASS 22/22"), step("BASE", "M_Main.AutomationRun", RUN),
        record("snapshot", "BASE"), *results("BASE", full, VALID), *line_rows(), *check_rows("BASE", info),
        step("BASE", "TEST_Engine.SelfTestReport", "PASS 25/25"), step("BASE", "M_Main.AutomationValidate", VALIDATED),
        record("snapshot", "BASE-VALIDATED"), *results("BASE-VALIDATED", full, VALID),
        step("N1", "M_Main.AutomationRun", "LCR TOTAL: INCOMPLETE"), record("snapshot", "N1"),
        *results("N1", partial, withheld), *check_rows("N1", FINDING),
        step("N2", "M_Main.AutomationRun", "LCR TOTAL 193.0%"), record("snapshot", "N2"),
        *results("N2", partial, excluded), *check_rows("N2", FINDING),
        step("N3", "M_Main.AutomationRun", "Run stopped"), record("snapshot", "N3"),
        *check_rows("N3", ("ERROR", "Params", "7", "ReportingCcy", "Missing", "LCR-P001")),
        step("N4", "M_Main.AutomationValidate", "Validation"), record("snapshot", "N4"), *check_rows("N4", FINDING),
        step("N5", "M_Main.AutomationRun", RUN), step("N5", "M_Main.ClearOutputs", ""), record("snapshot", "N5"),
        text("N5", "Results", "C4", RESET),
        step("N6", "M_Main.AutomationRun", RUN), step("N6", "M_Main.AutomationValidate", "Validation"),
        record("snapshot", "N6"), *results("N6", full, VALID), *check_rows("N6", FINDING),
        record("button", "Results", "Run LCR", "D3", "RunLCR", "started", "K-LCR", RUN),
        record("button", "Results", "Self-test", "F3", "RunSelfTest", "started", "K-LCR self-test", "PASS 25/25"),
        record("button", "HQLA", "Validate inputs", "E3", "ValidateInputs", "started", "K-LCR", VALIDATED),
        record("button", "Results", "Clear outputs", "E3", "ClearOutputs", "started", "(no message box)",
               f"Results C4: {RESET}"),
        record("end", "complete"),
    ]
    return "\n".join(lines) + "\n"


class PrototypeRunTest(unittest.TestCase):
    log: str

    @classmethod
    def setUpClass(cls) -> None:
        cls.log = log()

    def check(self, content: str | None) -> tuple[int, str]:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "prototype-run.log"
            if content is not None:
                path.write_text(content, encoding="utf-8")
            status, lines = check_log(path, ROOT)
        return status, "\n".join(lines)

    def fails(self, old: str, new: str, finding: str) -> None:
        """One change of the passing log gives the finding."""
        self.assertIn(old, self.log)
        status, report = self.check(self.log.replace(old, new, 1))
        self.assertEqual(status, 1, report)
        self.assertRegex(report, f"(?m)^FINDING: .*{finding}")

    def test_complete_log_passes(self) -> None:
        status, report = self.check(self.log)
        self.assertEqual(status, 0, report)
        self.assertIn("TOTAL: 18 of 18 figures equal, largest difference 0; LCR 1.9478988536605395; VALID", report)
        self.assertIn("LineCalc: 46 of 46 rows equal", report)
        self.assertTrue(report.endswith("prototype-run: PASS; consistency with the prototype's own model, "
                                        "not validation"), report)

    def test_no_log_is_not_run(self) -> None:
        self.assertEqual(self.check(None), (2, "prototype-run: NOT_RUN (no log)"))

    def test_unknown_commit_is_not_run(self) -> None:
        self.assertEqual(self.check(self.log.replace(COMMIT, "0" * 40))[0], 2)

    def test_unreadable_logs(self) -> None:
        for content, finding in (("", "the first line"), (self.log + "surprise\tx\n", "not a known record: surprise"),
                                 (self.log + "meta\tcommit\n", "not a known record: meta"),
                                 (self.log + record("cell", "N9", "Results", "C7", "text", "x") + "\n", "N9"),
                                 (self.log + record("cell", "N6", "Results", "C7", "number", "nan") + "\n", "finite"),
                                 (self.log + record("cell", "N6", "Results", "C7", "number", "1,5") + "\n", "1,5")):
            with self.subTest(finding=finding):
                status, report = self.check(content)
                self.assertEqual(status, 1)
                self.assertIn(finding, report)

    def test_run_record(self) -> None:
        for old, new, finding in (
                ("worktree\tclean", "worktree\tdirty", "the worktree was not clean"),
                (MANIFEST, "0" * 40, "the manifest is not the commit's"),
                ("(64-bit)", "(32-bit)", "not 64-bit"),
                ("host\tMicrosoft Excel", "host\tOther", "the host is Other"),
                ("compile\tPASS", "compile\tFAIL", "the compile result is FAIL"),
                ("meta\tcountry\t39\n", "", "holds no country"),
                ("end\tcomplete\n", "", "stopped before its end"),
                ("windows\tWindows", "windows\tC:\\\\Work", "holds a path"),
                ("PASS 22/22", "FAIL 1/22", "the self-tests gave"),
                (f"{STATE}\t{RUN}", f"-4135/True/True\t{RUN}", "the Excel state changed"),
                (step("N3", "M_Main.AutomationRun", "Run stopped") + "\n", "", "the steps are not"),
                ("Run stopped", "ERROR: no macro", "ERROR: no macro")):
            with self.subTest(finding=finding):
                self.fails(old, new, finding)

    def test_figures(self) -> None:
        total = lcr_spec.compute()["TOTAL"]
        ratio = number("BASE", "Results", "U9", total["LCR"] or 0.0)
        for old, new, finding in (
                (ratio, number("BASE", "Results", "U9", (total["LCR"] or 0.0) + 1e-7), "BASE TOTAL LCR"),
                (ratio + "\n", "", "BASE TOTAL LCR: None"),
                (text("BASE", "Results", "Z7", "OK"), text("BASE", "Results", "Z7", "DIFF"), "formula check DIFF"),
                (text("BASE", "Results", "W8", "VALID"), text("BASE", "Results", "W8", "NO"), "BASE USD: status NO"),
                (text("BASE", "Results", "C9", "TOTAL"), text("BASE", "Results", "C9", "ALL"), "the scopes are"),
                (text("BASE", "LineCalc", "F6", lcr_spec.HQLA[0][2]), text("BASE", "LineCalc", "F6", "X"),
                 "LineCalc H001: F=X")):
            with self.subTest(finding=finding):
                self.fails(old, new, finding)

    def test_small_difference_passes(self) -> None:
        buffer = lcr_spec.compute()["TOTAL"]["Buffer"] or 0.0
        changed = self.log.replace(number("BASE", "Results", "N9", buffer),
                                   number("BASE", "Results", "N9", buffer * (1 + 1e-10)))
        self.assertNotEqual(changed, self.log)
        self.assertNotIn("TOTAL Buffer", self.check(changed)[1])

    def test_cases(self) -> None:
        for old, new, finding in (
                (record("snapshot", "N1"), record("snapshot", "N1") + "\n" + number("N1", "Results", "U7", 1.0),
                 "N1 EUR LCR: 1.0, expected blank"),
                (record("snapshot", "N4"), record("snapshot", "N4") + "\n" + text("N4", "Results", "C7", "EUR"),
                 "N4: Results holds figures"),
                (text("N5", "Results", "C4", RESET), text("N5", "Results", "C4", "Last run"), "N5: Results was not"),
                (text("N6", "Results", "C7", "EUR"), text("N6", "Results", "C7", "GBP"), "N6: Validate inputs changed"),
                (text("N2", "Checks", "C6", "ERROR"), text("N2", "Checks", "C6", "INFO"), "N2: Checks does not hold")):
            with self.subTest(finding=finding):
                self.fails(old, new, finding)

    def test_buttons(self) -> None:
        started = record("button", "Results", "Self-test", "F3", "RunSelfTest", "started", "K-LCR self-test", "PASS 25/25")
        self.fails(started, record("button", "Results", "Self-test", "F3", "RunSelfTest", "hidden", "", ""),
                   "button Self-test: hidden")
        self.fails("F3\tRunSelfTest", "F3\tRunLCR", "the buttons recorded are")
        self.fails(started + "\n", "", "the buttons recorded are")

    def test_command_line(self) -> None:
        with tempfile.TemporaryDirectory() as folder, contextlib.redirect_stdout(io.TextIOWrapper(io.BytesIO())):
            self.assertEqual(check_prototype_run.main([str(Path(folder) / "none.log")]), 2)


if __name__ == "__main__":
    unittest.main()

#!/usr/bin/env python3
"""Run the workbook's commands in LibreOffice and compare them with the reference validator.

LibreOffice runs the VBA in its compatibility mode. This is a smoke test of the
VBA on a second host: it is NOT evidence that the workbook compiles or runs in
Excel. The reference is tools/check_contract.py, run on the files that
tools/sheet_route.py writes from the same sheets.

Usage: python tools/run_lo_test.py [test-results/K-LCR.xlsm]
"""

from __future__ import annotations

import shutil
import sys
import tempfile
from collections.abc import Sequence
from pathlib import Path
from typing import Any

import check_contract
import sheet_route
from build_xlsm import OUTPUT, office, pv

ROOT = Path(__file__).resolve().parents[1]
SNAPSHOT = ROOT / "test-results" / "after_run_preview.xlsx"
CONTRACT_CASES = ROOT / "tests" / "contract"

class Outcome:
    """Prints each expectation and counts the failures."""

    def __init__(self) -> None:
        self.failures: list[str] = []
        self.count = 0

    def expect(self, label: str, ok: bool, detail: object = "") -> None:
        print(("PASS " if ok else "FAIL ") + label + ("" if ok else "  " + str(detail)))
        self.count += 1
        if not ok:
            self.failures.append(label)

    def summary(self) -> str:
        return f"{'FAIL' if self.failures else 'PASS'}: {self.count} expectation(s), {len(self.failures)} failure(s)"


def call(doc: Any, module: str, proc: str, args: Sequence[object] = ()) -> Any:
    script = doc.getScriptProvider().getScript(
        f"vnd.sun.star.script:VBAProject.{module}.{proc}?language=Basic&location=document")
    result, _, _ = script.invoke(tuple(args), (), ())
    return result


def sheet(doc: Any, name: str) -> Any:
    return doc.Sheets.getByName(name)


def checks(doc: Any) -> list[tuple[str, ...]]:
    """The Checks rows: severity, sheet, row, reference, message, code."""
    sh = sheet(doc, "Checks")
    out: list[tuple[str, ...]] = []
    r = 6
    while sh.getCellByPosition(2, r - 1).getString():
        out.append(tuple(sh.getCellByPosition(c, r - 1).getString() for c in range(2, 8)))
        r += 1
    return out


def findings(doc: Any) -> list[tuple[str, ...]]:
    """The findings on Checks: the ERROR lines after the outcome line."""
    return [c for c in checks(doc)[1:] if c[0] == "ERROR"]


def reference(doc: Any, scratch: Path, name: str) -> dict[str, Any]:
    """The reference validator's report on the files written from the sheets as they are now."""
    snapshot = scratch / (name + ".xlsx")
    doc.storeToURL(snapshot.as_uri(), (pv("FilterName", "Calc MS Excel 2007 XML"),))
    folder = scratch / name
    sheet_route.write_sheet_files(snapshot, folder)
    return check_contract.validate_run(ROOT, folder)


def compare(doc: Any, out: Outcome, label: str, report: dict[str, Any]) -> None:
    """The Checks of the workbook against the reference: outcome, fingerprint, codes and totals."""
    found = checks(doc)
    status = "PASS" if report["status"] == "pass" else "FAIL"
    out.expect(f"{label}: outcome {status}", bool(found) and f": {status}," in found[0][4], found[:1])
    out.expect(f"{label}: fingerprint", bool(found) and found[0][3] == "fingerprint " + report["fingerprint"],
               (found[:1], report["fingerprint"]))
    digests = [c[4] for c in found if c[5] == "DIGEST"]
    expected = [(report["files"].get(f) or {}).get("sha256") or "" for f in ("run", "assets", "flows")]
    out.expect(f"{label}: file digests", digests == expected, (digests, expected))
    codes = sorted(c[5] for c in findings(doc))
    want = sorted(f["code"] for f in report["findings"])
    out.expect(f"{label}: {len(want)} finding(s) as the reference", codes == want, (codes, want))
    totals = [(c[3], c[4]) for c in found if c[5] == "RECONCILIATION"]
    want_totals = reconciliation(report)
    out.expect(f"{label}: {len(want_totals)} reconciliation total(s) as the reference", totals == want_totals,
               (totals, want_totals))


def reconciliation(report: dict[str, Any]) -> list[tuple[str, str]]:
    """The reconciliation of a report as Checks shows it: item and group, then the value."""
    rows: list[tuple[str, str]] = []
    for file in ("assets", "flows", "run"):
        for item, value in (report["reconciliation"].get(file) or {}).items():
            groups = value.items() if isinstance(value, dict) else [("", value)]
            rows += [((item + " " + group).strip(), str(total)) for group, total in groups]
    return rows


# Values a cell can hold and their text. 1/3 is left out: LibreOffice's Str$ writes 14 significant digits
# of it where Excel's writes 15, so it would test the host, not the VBA.
CELL_VALUES: list[object] = [1250.0, 8000.5, 0.5, 1e16, 1.5e-7, -2.5, 123456789012345.0, 0.1 + 0.2, 0.0, 1e15,
                             12.34, 25000.25, -0.000123, 2.0**53, " a;b ", "", True, False]


def cell_texts(doc: Any, out: Outcome) -> None:
    """The VBA writes each cell value as tools/sheet_route.py does."""
    for value in CELL_VALUES:
        got = call(doc, "LCR_Excel_Sheets", "LCR_Excel_Sheets_CellText", (value,))
        want = sheet_route.cell_text(value)
        out.expect(f"cell text of {value!r}: {want!r}", got == want, got)


def template_sheets(doc: Any, out: Outcome, scratch: Path) -> None:
    """The synthetic run on the sheets is accepted, as the reference accepts it."""
    report = call(doc, "TEST_Engine", "SelfTestReport")
    out.expect("engine self-test: " + report.splitlines()[0], report.startswith("PASS"), report)
    summary = call(doc, "M_Main", "AutomationValidate")
    print("  summary:", summary)
    expected = reference(doc, scratch, "template")
    out.expect("reference accepts the template sheets", expected["status"] == "pass", expected["findings"])
    out.expect("validate of the template passes", ": PASS," in summary, summary)
    compare(doc, out, "template", expected)
    SNAPSHOT.parent.mkdir(parents=True, exist_ok=True)
    doc.storeToURL(SNAPSHOT.as_uri(), (pv("FilterName", "Calc MS Excel 2007 XML"),))


def injected_errors(doc: Any, out: Outcome, scratch: Path) -> None:
    """Errors on each input sheet are found and placed on their sheet and row."""
    run = sheet(doc, "Run")
    run.getCellRangeByName("E10").setString("2026-02-30")            # reporting_date
    hq = sheet(doc, "HQLA")
    hq.getCellRangeByName("C9").setString("A001")                    # duplicate asset_id
    hq.getCellRangeByName("D9").setString("EU-A-L1-COINS-BANKNOTES")
    hq.getCellRangeByName("E9").setString("1,5")                     # comma amount
    hq.getCellRangeByName("F9").setString("EUR")
    hq.getCellRangeByName("G9").setString("Y")
    of = sheet(doc, "Outflows")
    of.getCellRangeByName("E6").setValue(-5)                         # negative amount
    summary = call(doc, "M_Main", "AutomationValidate")
    print("  summary:", summary)
    expected = reference(doc, scratch, "injected")
    compare(doc, out, "injected errors", expected)
    placed = {(c[1], c[2], c[3]) for c in findings(doc)}
    out.expect("reporting_date placed on Run row 10", ("Run", "10", "reporting_date") in placed, placed)
    out.expect("amount placed on HQLA row 9", ("HQLA", "9", "market_value") in placed, placed)
    out.expect("asset_id placed on HQLA row 9", ("HQLA", "9", "asset_id") in placed, placed)
    out.expect("amount placed on Outflows row 6", ("Outflows", "6", "amount") in placed, placed)
    out.expect("Results empty after a validation", sheet(doc, "Results").getCellRangeByName("C7").getString() == "")


def currency_format(doc: Any, out: Outcome, scratch: Path) -> None:
    """An amount formatted as currency keeps every digit, as the cell stores it. LibreOffice gives such a
    cell as a Double, so this checks the outcome; the Value2 path for Excel's Currency runs only in Excel."""
    hq = sheet(doc, "HQLA")
    cell = hq.getCellRangeByName("E5")
    cell.setValue(1250.123456)
    locale = cell.CharLocale
    cell.NumberFormat = doc.getNumberFormats().getStandardFormat(8, locale)   # NumberFormat.CURRENCY
    summary = call(doc, "M_Main", "AutomationValidate")
    print("  summary:", summary)
    expected = reference(doc, scratch, "currency")
    compare(doc, out, "currency-formatted amount", expected)
    totals = dict(reconciliation(expected))
    out.expect("currency-formatted amount summed with every digit",
               any(value.endswith(".123456") or ".123456" in value for value in totals.values()), totals)


def headerless_sheet(doc: Any, out: Outcome, scratch: Path) -> None:
    """A flow sheet whose header row is cleared gives no record, and the validation still ends on Checks."""
    sheet(doc, "Inflows").getCellRangeByName("C4:I4").clearContents(1 | 4)   # VALUE, STRING
    summary = call(doc, "M_Main", "AutomationValidate")
    print("  summary:", summary)
    out.expect("headerless Inflows: the validation ends", summary.startswith("Validation of the sheets:"), summary)
    compare(doc, out, "headerless Inflows", reference(doc, scratch, "headerless"))


def run_stopped(doc: Any, out: Outcome) -> None:
    """Run LCR validates, then stops: nothing is calculated until #257."""
    summary = call(doc, "M_Main", "AutomationRun")
    print("  summary:", summary)
    out.expect("Run LCR stops", summary.startswith("Run stopped.") and "#257" in summary, summary)
    out.expect("Results empty after Run LCR", sheet(doc, "Results").getCellRangeByName("C7").getString() == "")
    out.expect("LineCalc empty after Run LCR", sheet(doc, "LineCalc").getCellRangeByName("C6").getString() == "")
    out.expect("Run LCR writes the findings", len(findings(doc)) > 0, checks(doc)[:2])


def folder_route(doc: Any, out: Outcome) -> None:
    """Validate folder: each contract folder gives the findings of expected.json, placed by file and line."""
    for case in ("eu-valid", "invalid-fields", "missing-file"):
        folder = CONTRACT_CASES / case
        report = check_contract.validate_run(ROOT, folder)
        summary = call(doc, "M_Main", "AutomationValidateFolder", (str(folder),))
        print(f"  {case}:", summary)
        compare(doc, out, f"folder {case}", report)
        placed = sorted((c[1], c[2], c[3], c[5]) for c in findings(doc))
        want = sorted((f["file"] + ".csv", str(f["line"]) if f["line"] else "", f["column"] or "", f["code"])
                      for f in report["findings"])
        out.expect(f"folder {case}: findings by file and line", placed == want, (placed, want))


def main(argv: list[str] | None = None) -> int:
    args = sys.argv[1:] if argv is None else argv
    xlsm = Path(args[0]) if args else OUTPUT
    out = Outcome()
    with tempfile.TemporaryDirectory(prefix="klcr-test-") as scratch, office() as ctx:
        work = Path(scratch) / "K-LCR.xlsm"
        shutil.copyfile(xlsm, work)
        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = desktop.loadComponentFromURL(work.as_uri(), "_blank", 0,
                                           (pv("Hidden", True), pv("MacroExecutionMode", 4)))
        cell_texts(doc, out)
        template_sheets(doc, out, Path(scratch))
        injected_errors(doc, out, Path(scratch))
        run_stopped(doc, out)
        currency_format(doc, out, Path(scratch))
        headerless_sheet(doc, out, Path(scratch))
        folder_route(doc, out)
        doc.close(True)
    print("\n" + out.summary())
    return 1 if out.failures else 0


if __name__ == "__main__":
    sys.exit(main())

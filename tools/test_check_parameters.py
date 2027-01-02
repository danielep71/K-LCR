"""Tests for the validator of parameter sets and results (tools/check_parameters.py)."""

from __future__ import annotations

import contextlib
import copy
import hashlib
import io
import json
import shutil
import tempfile
import unittest
from pathlib import Path
from typing import Any

import check_contract
import check_parameters

ROOT = Path(__file__).resolve().parents[1]
CATEGORIES: dict[str, Any] = {
    "schema": "klcr-categories",
    "categories_version": 3,
    "profiles": {
        "EU": {"assets": [{"code": "EU-A-L1"}],
               "outflows": [{"code": "EU-O-1"}, {"code": "EU-O-EXCL", "treatment": "exclusion"}],
               "inflows": [{"code": "EU-I-1"}], "excluded": [{"code": "EU-A-CIU"}]},
        "BASEL": {"assets": [{"code": "BASEL-A-L1"}],
                  "outflows": [{"code": "BASEL-O-1", "national_discretion": True}],
                  "inflows": [], "excluded": []},
    },
}
EU_LIMITS = [["LCR-MINIMUM", "Art. 4(2)"], ["LEVEL1-MINIMUM-SHARE", "Art. 17(1)(a)"],
             ["LEVEL1-EXCL-EHQCB-MINIMUM-SHARE", "Art. 17(1)(b)"], ["LEVEL2B-MAXIMUM-SHARE", "Art. 17(1)(c)"],
             ["INFLOW-CAP", "Art. 33(1)"]]
EU_SET: dict[str, Any] = {
    "schema": "klcr-parameter-set", "parameter_set_version": 1, "parameter_set": "EU-LCR-DA-2022-07-08",
    "profile": "EU", "status": "illustrative", "source_register_version": 1, "categories_version": 3,
    "factors": [
        {"category": "EU-A-L1", "kind": "haircut", "value": "0", "source": "SRC-02", "locator": "Art. 10(2)"},
        {"category": "EU-O-1", "kind": "outflow_rate", "value": "0.1", "source": "SRC-02", "locator": "Art. 25(1)"},
        {"category": "EU-I-1", "kind": "inflow_rate", "value": "0.5", "source": "SRC-02", "locator": "Art. 32(3)"},
    ],
    "limits": [{"id": name, "value": "0.5", "source": "SRC-02", "locator": locator} for name, locator in EU_LIMITS],
}
RESULT = ROOT / check_parameters.FIXTURES / "result-eu"


class ParameterTestCase(unittest.TestCase):
    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.root = Path(directory.name)
        for path in (check_contract.CONTRACT, check_parameters.CONTRACT):
            (self.root / path).parent.mkdir(parents=True, exist_ok=True)
            shutil.copy(ROOT / path, self.root / path)
        (self.root / check_contract.CATEGORIES).write_text(json.dumps(CATEGORIES), encoding="utf-8")

    def codes(self, data: Any) -> list[list[str]]:
        return [[f.code, f.path] for f in check_parameters.check_parameter_set(data, self.root)]


class ParameterSetTests(ParameterTestCase):
    def test_valid_illustrative_set(self) -> None:
        # EU-O-EXCL is an exclusion category: it takes no factor.
        self.assertEqual(self.codes(EU_SET), [])
        data = copy.deepcopy(EU_SET)
        data["factors"].append({"category": "EU-O-EXCL", "kind": "outflow_rate", "value": "0", "source": "SRC-02",
                                "locator": "Art. 25(4)"})
        self.assertEqual(self.codes(data), [["PAR-FACTOR-CATEGORY", "factors[3]"]])

    def test_header_profile_and_verification_date(self) -> None:
        data = copy.deepcopy(EU_SET)
        data.update(parameter_set="BASEL-LCR-2019-12-15", categories_version=2, status="sourced")
        self.assertEqual(self.codes(data), [["PAR-HEADER", "categories_version"], ["PAR-HEADER", "parameter_set"],
                                            ["PAR-HEADER", "verified_on"]])
        data = copy.deepcopy(EU_SET)
        data["verified_on"] = "2026-11-03"
        self.assertEqual(self.codes(data), [["PAR-HEADER", "verified_on"]])
        data["status"] = "sourced"
        self.assertEqual(self.codes(data), [])

    def test_factor_coverage_duplicates_and_categories(self) -> None:
        data = copy.deepcopy(EU_SET)
        data["factors"] = [data["factors"][0], data["factors"][0],
                           {**data["factors"][1], "category": "EU-A-CIU"}]
        self.assertEqual(self.codes(data), [["PAR-FACTOR-DUPLICATE", "factors[1]"],
                                            ["PAR-FACTOR-CATEGORY", "factors[2]"],
                                            ["PAR-FACTOR-MISSING", "factors"], ["PAR-FACTOR-MISSING", "factors"]])

    def test_factor_kind_value_and_source(self) -> None:
        data = copy.deepcopy(EU_SET)
        data["factors"][0].update(kind="outflow_rate", value="15%")
        data["factors"][1].update(value=0.1, source="SRC-06", locator="")
        data["factors"][2].update(value="1.5")
        self.assertEqual(self.codes(data), [["PAR-FACTOR", "factors[0]"], ["PAR-VALUE", "factors[0]"],
                                            ["PAR-VALUE", "factors[1]"], ["PAR-SOURCE", "factors[1]"],
                                            ["PAR-SOURCE", "factors[1]"], ["PAR-VALUE", "factors[2]"]])

    def test_a_trailing_newline_never_passes_a_pattern(self) -> None:
        data = copy.deepcopy(EU_SET)
        data["factors"][1]["value"] = "0.1\n"
        data["limits"][0]["value"] = "1\n"
        self.assertEqual(self.codes(data), [["PAR-VALUE", "factors[1]"], ["PAR-VALUE", "limits[0]"]])

    def test_limits_are_complete_and_cite_their_locator(self) -> None:
        data = copy.deepcopy(EU_SET)
        data["limits"] = data["limits"][1:] + [data["limits"][1]]
        data["limits"][0]["locator"] = "Art. 17(1)"
        self.assertEqual(self.codes(data), [["PAR-LIMIT", "limits[0]"], ["PAR-LIMIT", "limits[4]"],
                                            ["PAR-LIMIT", "limits"]])

    def test_basel_discretion_needs_a_recorded_choice(self) -> None:
        data = {**copy.deepcopy(EU_SET), "profile": "BASEL", "parameter_set": "BASEL-LCR-2019-12-15",
                "factors": [{"category": "BASEL-A-L1", "kind": "haircut", "value": "0", "source": "SRC-06",
                             "locator": "LCR30.40"},
                            {"category": "BASEL-O-1", "kind": "outflow_rate", "value": "0.05", "source": "SRC-06",
                             "locator": "LCR40.7", "discretion_choice": " "}],
                "limits": [{"id": name, "value": "1", "source": "SRC-06", "locator": locator}
                           for name, locator in (("LCR-MINIMUM", "LCR20.5"), ("LEVEL2-MAXIMUM-SHARE", "LCR30.34"),
                                                 ("LEVEL2B-MAXIMUM-SHARE", "LCR30.33"),
                                                 ("INFLOW-CAP", "LCR40.77"))]}
        self.assertEqual(self.codes(data), [["PAR-DISCRETION", "factors[1]"]])
        del data["factors"][1]["discretion_choice"]
        self.assertEqual(self.codes(data), [["PAR-FACTOR", "factors[1]"], ["PAR-DISCRETION", "factors[1]"]])


class ResultTestCase(unittest.TestCase):
    """Each test changes the valid EU example, in a folder of its own, and checks it with its input."""

    def setUp(self) -> None:
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.folder = Path(directory.name)
        self.data: dict[str, Any] = json.loads((RESULT / "result.json").read_text(encoding="utf-8"))
        self.records = (RESULT / "records.csv").read_text(encoding="utf-8")
        self.input: Path | None = RESULT

    def codes(self, data: Any = None) -> list[list[str]]:
        """The findings; records.csv is written with its hash and count, unless self.records is empty."""
        if self.records:
            content = self.records.encode("utf-8")
            (self.folder / "records.csv").write_bytes(content)
            if isinstance(self.data.get("lineage"), dict) and "records_sha256" in self.data["lineage"]:
                self.data["lineage"].update(records_sha256=hashlib.sha256(content).hexdigest(),
                                            records_count=self.records.count("\n") - 1)
        found = check_parameters.check_result(self.data if data is None else data, ROOT, self.folder, self.input)
        return [[f.code, f.path] for f in found]

    def swap(self, old: str, new: str) -> None:
        self.assertEqual(self.records.count(old), 1, old)
        self.records = self.records.replace(old, new)

    def stop(self, status: str, *errors: str) -> None:
        """Turn the example into a result without figures."""
        self.records = ""
        self.data["status"] = status
        for name in ("figures", "components"):
            del self.data[name]
        for name in ("records_sha256", "records_count"):
            del self.data["lineage"][name]
        self.data["diagnostics"] = [{"code": code, "severity": "error", "message": "x", "refs": []} for code in errors]
        self.data["diagnostics"].append({"code": "CALC-ILLUSTRATIVE", "severity": "warning", "message": "x", "refs": []})

    def diagnose(self, code: str, severity: str) -> None:
        self.data["diagnostics"].append({"code": code, "severity": severity, "message": "x", "refs": []})


class ResultTests(ResultTestCase):
    def test_valid_calculated_result(self) -> None:
        self.assertEqual(self.codes(), [])

    def test_version_1_is_refused(self) -> None:
        for key, bad in (("schema", "klcr-parameter-set"), ("result_version", 1), ("result_version", True),
                         ("result_version", 2.0)):
            with self.subTest(key=key, bad=bad):
                self.assertEqual(self.codes({**self.data, key: bad}), [["RES-HEADER", "schema"]])
        self.assertEqual(self.codes([]), [["RES-HEADER", ""]])

    def test_header_fields(self) -> None:
        self.data.update(status="done", illustrative="yes", note="x")
        self.assertEqual([path for code, path in self.codes() if code == "RES-HEADER"],
                         ["note", "status", "illustrative"])

    def test_a_rejected_or_failed_result_has_no_figures_and_names_its_error(self) -> None:
        self.input = None
        self.data["status"] = "rejected"
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.records_count"],
                                        ["RES-LINEAGE", "lineage.records_sha256"], ["RES-FIGURES", "figures"],
                                        ["RES-STATUS", "status"], ["RES-STATUS", "status"]])
        (self.folder / "records.csv").unlink()
        self.stop("rejected", "CALC-INPUT-REJECTED")
        self.assertEqual(self.codes(), [])
        (self.folder / "records.csv").write_text("x", encoding="utf-8")
        self.assertEqual(self.codes(), [["RES-FIGURES", "figures"]])
        (self.folder / "records.csv").unlink()
        for name in ("run_id", "profile", "reporting_date", "parameter_set_sha256"):
            del self.data["lineage"][name]
        self.assertEqual(self.codes(), [])
        self.data["lineage"]["run_id"] = ""
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.run_id"]])

    def test_a_rejection_agrees_with_the_input(self) -> None:
        self.stop("rejected", "CALC-INPUT-REJECTED")
        self.assertEqual(self.codes(), [["RES-STATUS", "status"]])
        self.data["diagnostics"][0]["code"] = "CALC-RUN-IDENTITY"
        self.assertEqual(self.codes(), [])
        self.data["lineage"]["run_fingerprint"] = "0" * 64
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.run_fingerprint"]])
        self.input = ROOT / "tests" / "contract" / "invalid-fields"
        self.assertEqual(self.codes(), [["RES-STATUS", "status"]])
        self.data.update(status="failed")
        self.data["diagnostics"][0]["code"] = "CALC-INTERNAL"
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.run_fingerprint"]])

    def test_lineage_forms_and_versions(self) -> None:
        lineage = self.data["lineage"]
        for name, bad in (("run_fingerprint", "A" * 64), ("parameter_set_sha256", "1\n"), ("code_commit", "abc"),
                          ("run_timestamp", "2027-13-01T00:00:00"), ("run_timestamp", "2027-01-02"),
                          ("reporting_date", "20260630"), ("parameter_set", "BASEL-LCR-2019-12-15"),
                          ("categories_version", 2), ("input_contract_version", True), ("source_register_version", "1"),
                          ("perimeter_id", ""), ("run_id", None), ("other", "x")):
            with self.subTest(name=name, bad=bad):
                self.data["lineage"] = {**lineage, name: bad}
                self.assertEqual(self.codes(), [["RES-LINEAGE", f"lineage.{name}"]])
        self.data["lineage"] = {**lineage, "profile": "UK"}
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.profile"]])

    def test_lineage_agrees_with_run_csv(self) -> None:
        self.data["lineage"].update(run_id="OTHER", reporting_date="2026-07-01")
        self.assertEqual(self.codes(), [["RES-LINEAGE", "lineage.run_id"], ["RES-LINEAGE", "lineage.reporting_date"]])

    def test_an_unidentified_commit_has_its_warning(self) -> None:
        for commit in ("unknown", "a" * 40 + "-modified"):
            with self.subTest(commit=commit):
                self.data["lineage"]["code_commit"] = commit
                self.assertEqual(self.codes(), [["RES-DIAGNOSTIC", "diagnostics"]])
        self.diagnose("CALC-CODE-UNIDENTIFIED", "warning")
        self.assertEqual(self.codes(), [])
        self.data["lineage"]["code_commit"] = "a" * 40
        self.assertEqual(self.codes(), [["RES-DIAGNOSTIC", "diagnostics"]])

    def test_figures_have_their_names_and_decimals(self) -> None:
        figures = self.data["figures"]
        for name, bad in (("lcr", "1.75583"), ("outflows", "600"), ("outflows", "-1.00"), ("inflows", 150),
                          ("net_outflows", "1" * 25 + ".00"), ("shortfall", "1.00")):
            with self.subTest(name=name, bad=bad):
                self.data["figures"] = {**figures, name: bad}
                self.assertEqual(self.codes(), [["RES-FIGURES", f"figures.{name}"]])
        del figures["limit_total"]
        self.data["figures"] = figures
        self.assertEqual(self.codes(), [["RES-FIGURES", "figures"]])

    def test_diagnostics_severity_code_and_illustrative_flag(self) -> None:
        self.data["diagnostics"] = [{"code": "CALC-INFLOW-CAP", "severity": "error", "message": "x", "refs": []},
                                    {"code": "NO-SUCH", "severity": "info", "message": "x", "refs": []}]
        self.assertEqual(self.codes(), [["RES-DIAGNOSTIC", "diagnostics[0]"], ["RES-DIAGNOSTIC", "diagnostics[1]"],
                                        ["RES-ILLUSTRATIVE", "illustrative"]])

    def test_a_calculated_result_has_no_error(self) -> None:
        self.diagnose("CALC-ZERO-NET-OUTFLOWS", "error")
        self.assertEqual(self.codes(), [["RES-STATUS", "status"]])

    def test_diagnostics_agree_with_records_and_figures(self) -> None:
        del self.data["diagnostics"][1]  # CALC-ASSET-EXCLUDED, a reason of records.csv
        self.diagnose("CALC-BELOW-MINIMUM", "warning")  # with a surplus
        self.assertEqual(self.codes(), [["RES-DIAGNOSTIC", "diagnostics"], ["RES-DIAGNOSTIC", "diagnostics"]])

    def test_a_shortfall_has_its_warning(self) -> None:
        self.data["figures"].update(surplus="0.00", shortfall="1.00")
        self.assertEqual(self.codes(), [["RES-DIAGNOSTIC", "diagnostics"]])


class ReconciliationTests(ResultTestCase):
    def test_every_component_is_checked(self) -> None:
        components = self.data["components"]
        for name, bad in (("figure", "level1_ehqcb"), ("amount", "x"), ("excluded", "-1"), ("factor", "1.5"),
                          ("weighted", None), ("category", "EU-A-NONE"), ("category", ["x"]),
                          ("category", components[1]["category"])):
            with self.subTest(name=name, bad=bad):
                self.data["components"] = [components[1], {**components[0], name: bad}, *components[2:]]
                self.assertEqual(self.codes(), [["RES-FIGURES", f"components[1].{name}"]])
        self.data["components"] = [None, *components[1:]]
        self.assertEqual(self.codes(), [["RES-FIGURES", "components[0]"]])
        self.data["components"] = [*components[:6], {**components[6], "factor": "0.5"}]
        self.assertEqual(self.codes(), [["RES-FIGURES", "components[6].factor"]])

    def test_records_file_is_identified_by_its_hash_and_count(self) -> None:
        self.assertEqual(self.codes(), [])
        self.records = ""
        lineage = self.data["lineage"]
        for name, bad in (("records_sha256", "0" * 64), ("records_count", 8)):
            with self.subTest(name=name):
                self.data["lineage"] = {**lineage, name: bad}
                self.assertEqual(self.codes(), [["RES-RECORDS", "records.csv"]])
        self.data["lineage"] = lineage
        (self.folder / "records.csv").unlink()
        self.assertEqual(self.codes(), [["RES-RECORDS", "records.csv"]])

    def test_records_file_syntax(self) -> None:
        good = self.records
        for bad in (good.replace("file;record_id", "record_id;file"), good + "assets;A9\n", good + '"open\n', "\x00\n"):
            with self.subTest(bad=bad[-20:]):
                self.records = bad
                self.assertEqual(self.codes(), [["RES-RECORDS", "records.csv"]])

    def test_every_record_is_checked(self) -> None:
        good = self.records
        for old, new, number in (
                ("assets;A001;EU-A-L1-CG-MS", "assets;A001;EU-I-NONFIN-CUST", 1), ("assets;A001", "assets;", 1),
                ("assets;A002", "assets;a001", 2), ("1000.25;Y", "1,000.25;Y", 1), ("1000.25;Y", "1000.25;y", 1),
                ("500.125;level1_excl_ehqcb", "500.125;level2a", 1), ("Y;;0.5;600.0", "Y;x;0.5;600.0", 6),
                ("50;N;CALC-ASSET-EXCLUDED", "50;N;CALC-OUTSIDE-HORIZON", 5),
                ("CALC-OUTSIDE-HORIZON;0.5;0;", "CALC-OUTSIDE-HORIZON;0.5;45;", 9),
                ("70;N;CALC-CATEGORY-EXCLUDED;0;0;", "70;Y;;0;0;outflows", 7)):
            with self.subTest(new=new):
                self.records = good
                self.swap(old, new)
                self.assertEqual(self.codes(), [["RES-RECORDS", f"records.csv[{number}]"]])
        header, *rows = good.splitlines(keepends=True)
        self.records = header + "".join(rows[5:] + rows[:5])
        self.assertEqual(self.codes(), [["RES-RECORDS", f"records.csv[{n}]"] for n in range(5, 10)])

    def test_a_record_carries_its_component_factor(self) -> None:
        self.swap("1200;Y;;0.5;600.0", "1200;Y;;0.50;600.000")
        self.assertEqual(self.codes(), [])
        self.swap("1200;Y;;0.50;600.000", "1200;Y;;0.4;480.0")
        self.assertEqual(self.codes(), [["RES-RECONCILIATION", "records.csv[6]"],
                                        ["RES-RECONCILIATION", "components[5].weighted"]])

    def test_invariant_1_components_equal_the_input_totals(self) -> None:
        # A record dropped from records.csv, its component and its diagnostic: only the input shows it.
        self.swap("assets;A005;EU-A-L2B-SHARES;50;N;CALC-ASSET-EXCLUDED;0.5;0;\n", "")
        self.data["components"][3]["excluded"] = "0"
        del self.data["diagnostics"][1]
        self.assertEqual(self.codes(), [["RES-RECONCILIATION", "records.csv[5]"],
                                        ["RES-RECONCILIATION", "components[3]"]])
        self.input = None
        self.assertEqual(self.codes(), [])

    def test_invariant_2_components_equal_their_records(self) -> None:
        self.input = None
        self.data["components"][4].update(amount="300.1", excluded="89.9", weighted="150.05")
        self.assertEqual(self.codes(), [["RES-RECONCILIATION", "components[4].amount"],
                                        ["RES-RECONCILIATION", "components[4].excluded"],
                                        ["RES-RECONCILIATION", "components[4].weighted"],
                                        ["RES-RECONCILIATION", "figures.inflows"]])
        self.data["components"][4].update(amount="300", excluded="90", weighted="150.1")
        self.assertIn(["RES-RECONCILIATION", "components[4].weighted"], self.codes())
        del self.data["components"][4]
        self.assertEqual(self.codes(), [["RES-RECONCILIATION", "components"], ["RES-RECONCILIATION", "figures.inflows"]])

    def test_invariant_3_figures_equal_their_components_rounded_once(self) -> None:
        # 500.125 is a tie: half-even would give 500.12.
        for name, bad in (("level1_excl_ehqcb", "500.12"), ("outflows", "600.01")):
            with self.subTest(name=name):
                figures = dict(self.data["figures"])
                self.data["figures"][name] = bad
                self.assertEqual(self.codes(), [["RES-RECONCILIATION", f"figures.{name}"]])
                self.data["figures"] = figures

    def test_every_figure_names_its_locator_and_what_it_comes_from(self) -> None:
        contract = json.loads((ROOT / check_parameters.CONTRACT).read_text(encoding="utf-8"))
        for profile, figures in contract["result"]["figures"].items():
            known = {item["id"] for item in contract["parameter_set"]["limits"][profile]}
            fed = set()
            for figure in figures:
                with self.subTest(profile=profile, figure=figure["id"]):
                    self.assertTrue(figure["locator"])
                    self.assertIn(figure["source"], contract["parameter_set"]["sources"][profile])
                    self.assertLessEqual(set(figure.get("from", [])), known)
                    self.assertEqual("from" in figure, figure.get("sums") != "components")
                known.add(figure["id"])
                fed |= {figure["id"]} if "sums" in figure else set()
            feeds = dict(contract["result"]["fed_figures"][profile])
            self.assertEqual({*feeds.pop("categories").values(), *feeds.values()}, fed)


class MalformedInputTests(ParameterTestCase):
    def test_non_scalar_values_give_findings_not_errors(self) -> None:
        values: list[Any] = [[], {}, 1.5, None]
        for bad in values:
            for key in ("profile", "status", "parameter_set", "factors", "limits"):
                with self.subTest(key=key, bad=bad):
                    self.assertTrue(self.codes({**copy.deepcopy(EU_SET), key: bad}))
        data = copy.deepcopy(EU_SET)
        data["limits"][0]["id"] = ["LCR-MINIMUM"]
        self.assertIn(["PAR-LIMIT", "limits[0]"], self.codes(data))


class MalformedResultTests(ResultTestCase):
    def test_non_scalar_values_give_findings_not_errors(self) -> None:
        values: list[Any] = [[], {}, 1.5, None]
        for bad in values:
            for key in ("status", "lineage", "figures", "components", "diagnostics", "illustrative"):
                with self.subTest(key=key, bad=bad):
                    self.assertTrue(self.codes({**self.data, key: bad}))
            for key in self.data["lineage"]:
                with self.subTest(key=key, bad=bad):
                    self.assertIn(["RES-LINEAGE", f"lineage.{key}"],
                                  self.codes({**self.data, "lineage": {**self.data["lineage"], key: bad}}))
        self.data["diagnostics"][0]["code"] = {"x": 1}
        self.assertIn(["RES-DIAGNOSTIC", "diagnostics[0]"], self.codes())


class FixtureTests(unittest.TestCase):
    def test_repository_fixtures_match_expected(self) -> None:
        self.assertEqual(check_parameters.check_fixtures(ROOT), [])


class MainTests(unittest.TestCase):
    def run_main(self, *argv: str) -> tuple[int, str, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = check_parameters.main(["--root", str(ROOT), *argv])
        return code, out.getvalue(), err.getvalue()

    def test_fixtures_pass(self) -> None:
        code, out, _ = self.run_main("--check-fixtures")
        self.assertEqual(code, 0)
        self.assertIn("parameter-result-contract: PASS", out)

    def test_a_result_is_checked_with_its_input(self) -> None:
        result = ROOT / check_parameters.FIXTURES / "result-eu" / "result.json"
        self.assertEqual(self.run_main("--file", str(result), "--run", str(result.parent))[0], 0)
        code, out, _ = self.run_main("--file", str(result), "--run", str(ROOT / "tests" / "contract" / "eu-valid"))
        self.assertEqual(code, 1)
        self.assertIn("lineage.run_fingerprint", out)

    def test_a_file_with_findings_exits_1(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            path = Path(directory) / "set.json"
            path.write_text(json.dumps({**EU_SET, "parameter_set_version": True}), encoding="utf-8")
            code, out, _ = self.run_main("--file", str(path))
        self.assertEqual(code, 1)
        self.assertIn("PAR-HEADER", out)

    def test_a_missing_or_invalid_file_exits_2(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            missing = Path(directory) / "missing.json"
            broken = Path(directory) / "broken.json"
            broken.write_text("{", encoding="utf-8")
            for path in (missing, broken):
                with self.subTest(path=path.name):
                    code, out, err = self.run_main("--file", str(path))
                    self.assertEqual((code, out), (2, ""))
                    self.assertIn("ERROR", err)


if __name__ == "__main__":
    unittest.main()

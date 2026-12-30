"""Tests of tools/build_contract_vba.py, the generator of src/api/LCR_API_Contract.bas."""

from __future__ import annotations

import contextlib
import copy
import io
import json
import re
import shutil
import tempfile
import unittest
from pathlib import Path
from typing import Any

import build_contract_vba as gen

ROOT = Path(__file__).resolve().parents[1]


def load(path: Path) -> dict[str, Any]:
    data: dict[str, Any] = json.loads((ROOT / path).read_text(encoding="utf-8"))
    return data


class RenderTests(unittest.TestCase):
    def setUp(self) -> None:
        self.contract = load(gen.CONTRACT)
        self.categories = load(gen.CATEGORIES)

    def render(self) -> str:
        return gen.render(self.contract, self.categories, "a" * 64, "b" * 64)

    def test_output_is_deterministic_ascii_and_within_the_line_limit(self) -> None:
        text = self.render()
        self.assertEqual(text, self.render())
        self.assertTrue(text.isascii())
        self.assertTrue(text.startswith('Attribute VB_Name = "LCR_API_Contract"\n'))
        for line in text.splitlines():
            self.assertLessEqual(len(line), 120, line)
            self.assertEqual(line, line.rstrip(), line)
            if line.startswith("'-"):
                self.assertEqual(len(line), 80)

    def test_digests_columns_and_categories_are_written(self) -> None:
        text = self.render()
        self.assertIn('CONTRACT_SHA256   As String = "' + "a" * 64 + '"', text)
        self.assertIn('CATEGORIES_SHA256 As String = "' + "b" * 64 + '"', text)
        for spec in self.contract["files"].values():
            for column in spec["columns"]:
                self.assertIn(f'"{column["name"]}", "{column["type"]}", {column["required"]}', text)
        for profile, data in self.categories["profiles"].items():
            count = sum(len(data[key]) for key, _ in gen.GROUPS)
            self.assertIn(f"{gen.loader_name(profile)} = {count}", text)
            for key, _ in gen.GROUPS:
                for item in data[key]:
                    self.assertIn(f'"{item["code"]}"', text)
        self.assertIn('"|EU|BASEL|"', text)

    def test_collateral_rules_are_encoded(self) -> None:
        text = self.render()
        flows = self.categories["profiles"]["EU"]["outflows"]
        required = next(item for item in flows if (item.get("collateral") or {}).get("rule") == "required")
        joined = "".join(re.findall(r'"([^"]*)"', text.split(f'"{required["code"]}"', 1)[1].split("PutCategory")[0]))
        self.assertIn("|" + "|".join(required["collateral"]["allowed"]) + "|", joined)

    def test_a_changed_type_pattern_stops_the_generator(self) -> None:
        self.contract["types"]["id"]["pattern"] = "^[A-Z]{1,8}$"
        with self.assertRaisesRegex(gen.ContractError, "pattern of type id"):
            self.render()

    def test_an_unknown_column_type_stops_the_generator(self) -> None:
        self.contract["files"]["assets"]["columns"][0]["type"] = "uuid"
        with self.assertRaisesRegex(gen.ContractError, "uuid"):
            self.render()

    def test_an_unknown_collateral_rule_stops_the_generator(self) -> None:
        flows = self.categories["profiles"]["EU"]["outflows"]
        flows[0]["collateral"] = {"rule": "sometimes"}
        with self.assertRaisesRegex(gen.ContractError, "collateral rule"):
            self.render()

    def test_profiles_must_agree(self) -> None:
        self.categories = copy.deepcopy(self.categories)
        del self.categories["profiles"]["BASEL"]
        with self.assertRaisesRegex(gen.ContractError, "different profiles"):
            self.render()

    def test_non_ascii_text_is_refused(self) -> None:
        with self.assertRaises(gen.ContractError):
            gen.vba_string("caf\u00e9")


class CheckModeTests(unittest.TestCase):
    def run_main(self, *args: str) -> tuple[int, str]:
        out = io.StringIO()
        with contextlib.redirect_stdout(out):
            code = gen.main(list(args))
        return code, out.getvalue()

    def test_the_tracked_module_is_current(self) -> None:
        code, out = self.run_main("--root", str(ROOT), "--check")
        self.assertEqual(code, 0, out)
        self.assertIn("vba-contract-module: PASS", out)

    def test_a_category_change_without_regeneration_fails(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            for path in (gen.CONTRACT, gen.CATEGORIES, gen.MODULE):
                (root / path).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(ROOT / path, root / path)
            categories = load(gen.CATEGORIES)
            categories["profiles"]["EU"]["assets"][0]["code"] = "EU-A-RENAMED"
            (root / gen.CATEGORIES).write_text(json.dumps(categories, indent=2) + "\n", encoding="utf-8")
            code, out = self.run_main("--root", scratch, "--check")
            self.assertEqual(code, 1)
            self.assertIn("differs", out)
            self.assertEqual(self.run_main("--root", scratch)[0], 0)
            data = (root / gen.MODULE).read_bytes()
            self.assertIn(b'"EU-A-RENAMED"', data)
            self.assertNotIn(b"\n", data.replace(b"\r\n", b""))
            self.assertEqual(self.run_main("--root", scratch, "--check")[0], 0)

    def test_a_missing_module_fails(self) -> None:
        with tempfile.TemporaryDirectory() as scratch:
            root = Path(scratch)
            for path in (gen.CONTRACT, gen.CATEGORIES):
                (root / path).parent.mkdir(parents=True, exist_ok=True)
                shutil.copyfile(ROOT / path, root / path)
            code, out = self.run_main("--root", scratch, "--check")
            self.assertEqual(code, 1)
            self.assertIn("vba-contract-module: FAIL", out)


if __name__ == "__main__":
    unittest.main()

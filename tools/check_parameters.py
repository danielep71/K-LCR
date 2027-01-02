#!/usr/bin/env python3
"""Reference validator of K-LCR parameter sets and results
(docs/methodology/parameter-result-contract.json).

It checks the form and completeness of a parameter set or a result file and
reports findings with stable codes. A calculated result is checked with the
records.csv beside it: components equal the sums of their records and figures
the sums of their components; with the input folder, components also equal the
input totals. It does not check that a value is the right regulatory value, and
it does not recompute the buffer, the net outflows or the ratio.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from collections.abc import Iterable, Mapping, Sequence
from dataclasses import asdict, dataclass
from datetime import datetime
from decimal import ROUND_HALF_UP, Context, Decimal
from pathlib import Path
from typing import Any

import check_contract

CONTRACT = Path("docs/methodology/parameter-result-contract.json")
FIXTURES = Path("tests/parameters")
EXPECTED = FIXTURES / "expected.json"
FACTOR_KEYS = {"category", "kind", "value", "source", "locator"}
LIMIT_KEYS = {"id", "value", "source", "locator"}


@dataclass(frozen=True)
class Finding:
    code: str
    path: str
    message: str


def load(root: Path) -> tuple[dict[str, Any], dict[str, Any], dict[str, Any]]:
    return (check_contract.load_json(root / CONTRACT),
            check_contract.load_json(root / check_contract.CONTRACT),
            check_contract.load_json(root / check_contract.CATEGORIES))


def text(value: Any) -> str | None:
    """value when it is a string; None for anything else, so that a lookup never fails on it."""
    return value if isinstance(value, str) else None


def decimal_problem(value: Any, rules: Mapping[str, Any], maximum: Decimal | None) -> str | None:
    """Why value is not an admissible decimal string, or None."""
    if not isinstance(value, str) or not re.fullmatch(rules["pattern"], value):
        return f"{value!r} is not a decimal string such as \"0.25\""
    if check_contract.significant_digits(value) > rules["max_significant_digits"]:
        return f"{value} has more than {rules['max_significant_digits']} significant digits"
    if maximum is not None and Decimal(value) > maximum:
        return f"{value} is above {maximum}"
    return None


# --- Parameter sets -----------------------------------------------------------


def header_findings(data: Mapping[str, Any], contract: Mapping[str, Any], inputs: Mapping[str, Any],
                    categories: Mapping[str, Any]) -> list[Finding]:
    spec = contract["parameter_set"]
    found = []
    expected = {"schema": spec["schema"], "parameter_set_version": 1,
                "source_register_version": inputs["source_register_version"],
                "categories_version": categories["categories_version"]}
    for key, value in expected.items():
        if not check_contract.same_value(data.get(key), value):
            found.append(Finding("PAR-HEADER", key, f"expected {value!r}, found {data.get(key)!r}"))
    profile = text(data.get("profile"))
    if profile not in inputs["profiles"]:
        found.append(Finding("PAR-HEADER", "profile", f"{profile!r} is not EU or BASEL"))
    elif data.get("parameter_set") != inputs["profiles"][profile]["parameter_set"]:
        found.append(Finding("PAR-HEADER", "parameter_set",
                             f"profile {profile} uses {inputs['profiles'][profile]['parameter_set']}"))
    status = text(data.get("status"))
    if status not in spec["statuses"]:
        found.append(Finding("PAR-HEADER", "status", f"{status!r} is not one of {', '.join(spec['statuses'])}"))
    found += verified_findings(data, status)
    return found


def verified_findings(data: Mapping[str, Any], status: Any) -> list[Finding]:
    verified = data.get("verified_on")
    if status == "sourced":
        if check_contract.iso_date(verified) is None:
            return [Finding("PAR-HEADER", "verified_on", "a sourced set needs its verification date, YYYY-MM-DD")]
    elif verified is not None:
        return [Finding("PAR-HEADER", "verified_on", "only a sourced set has a verification date")]
    return []


def category_kinds(profile: Mapping[str, Any]) -> dict[str, tuple[str, bool]]:
    """Each in-scope category that takes a factor, with its kind and whether it is a national discretion."""
    kinds = {}
    for group, kind in (("assets", "asset"), ("outflows", "outflow"), ("inflows", "inflow")):
        for item in profile[group]:
            # An exclusion category keeps its items out of the calculation: it has no factor.
            if item.get("treatment") != "exclusion":
                kinds[item["code"]] = (kind, bool(item.get("national_discretion")))
    return kinds


def factor_findings(data: Mapping[str, Any], contract: Mapping[str, Any],
                    categories: Mapping[str, Any]) -> list[Finding]:
    profile = str(data.get("profile"))
    if profile not in categories["profiles"]:
        return []
    spec = contract["parameter_set"]
    kinds = category_kinds(categories["profiles"][profile])
    factors = data.get("factors")
    if not isinstance(factors, list):
        return [Finding("PAR-FACTOR", "factors", "factors must be a list")]
    found: list[Finding] = []
    seen: set[str] = set()
    for index, factor in enumerate(factors):
        found += one_factor(factor, f"factors[{index}]", kinds, seen, spec, profile, contract["decimal"])
    found += [Finding("PAR-FACTOR-MISSING", "factors", f"no factor for {code}")
              for code in sorted(set(kinds) - seen)]
    return found


def one_factor(factor: Any, path: str, kinds: Mapping[str, tuple[str, bool]], seen: set[str],
               spec: Mapping[str, Any], profile: str, rules: Mapping[str, Any]) -> list[Finding]:
    if not isinstance(factor, dict):
        return [Finding("PAR-FACTOR", path, "a factor must be an object")]
    code = str(factor.get("category"))
    if code not in kinds:
        return [Finding("PAR-FACTOR-CATEGORY", path, f"{code!r} is not a category of {profile} that takes a factor")]
    if code in seen:
        return [Finding("PAR-FACTOR-DUPLICATE", path, f"{code} has more than one factor")]
    seen.add(code)
    kind, discretion = kinds[code]
    found = []
    keys = FACTOR_KEYS | ({"discretion_choice"} if discretion else set())
    if set(factor) != keys:
        found.append(Finding("PAR-FACTOR", path, f"keys must be exactly {', '.join(sorted(keys))}"))
    if factor.get("kind") != spec["factor_kinds"][kind]:
        found.append(Finding("PAR-FACTOR", path, f"{code} needs kind {spec['factor_kinds'][kind]}"))
    problem = decimal_problem(factor.get("value"), rules, Decimal(1))
    if problem:
        found.append(Finding("PAR-VALUE", path, problem))
    found += source_findings(factor, path, spec["sources"][profile])
    if discretion and not str(factor.get("discretion_choice") or "").strip():
        found.append(Finding("PAR-DISCRETION", path, f"{code} is a national discretion: record the choice (A07)"))
    return found


def source_findings(entry: Mapping[str, Any], path: str, sources: Sequence[str]) -> list[Finding]:
    found = []
    if entry.get("source") not in sources:
        found.append(Finding("PAR-SOURCE", path, f"source must be one of {', '.join(sources)}"))
    if not str(entry.get("locator") or "").strip():
        found.append(Finding("PAR-SOURCE", path, "a locator is required"))
    return found


def limit_findings(data: Mapping[str, Any], contract: Mapping[str, Any]) -> list[Finding]:
    profile = text(data.get("profile"))
    spec = contract["parameter_set"]
    if profile not in spec["limits"]:
        return []
    limits = data.get("limits")
    if not isinstance(limits, list):
        return [Finding("PAR-LIMIT", "limits", "limits must be a list")]
    expected = {item["id"]: item for item in spec["limits"][profile]}
    found = []
    seen: set[str] = set()
    for index, limit in enumerate(limits):
        path = f"limits[{index}]"
        if not isinstance(limit, dict) or text(limit.get("id")) not in expected or limit["id"] in seen:
            found.append(Finding("PAR-LIMIT", path, "unknown, malformed or repeated limit"))
            continue
        seen.add(limit["id"])
        reference = expected[limit["id"]]
        if set(limit) != LIMIT_KEYS or (limit["source"], limit["locator"]) != (reference["source"], reference["locator"]):
            found.append(Finding("PAR-LIMIT", path, f"{limit['id']} must cite {reference['source']} "
                                                    f"{reference['locator']}"))
        problem = decimal_problem(limit.get("value"), contract["decimal"], None)
        if problem:
            found.append(Finding("PAR-VALUE", path, problem))
    found += [Finding("PAR-LIMIT", "limits", f"no value for {name}") for name in sorted(set(expected) - seen)]
    return found


def check_parameter_set(data: Any, root: Path) -> list[Finding]:
    contract, inputs, categories = load(root)
    if not isinstance(data, dict):
        return [Finding("PAR-HEADER", "", "a parameter set must be a JSON object")]
    return (header_findings(data, contract, inputs, categories)
            + factor_findings(data, contract, categories) + limit_findings(data, contract))


# --- Results: lineage, figures and components ---------------------------------


def number_problem(value: Any, rules: Mapping[str, Any], places: int | None, decimals: int | None = None) -> str | None:
    """Why value is not a number of a result, or None: a plain decimal with at most places digits and,
    for a figure, exactly decimals of them after the separator."""
    if not isinstance(value, str) or not re.fullmatch(rules["pattern"], value):
        return f"{value!r} is not a decimal string such as \"0.25\""
    if places is not None and len(value.replace(".", "")) > places:
        return f"{value} needs more than {places} places"
    if decimals is not None and len(value.partition(".")[2]) != decimals:
        return f"{value} does not have {decimals} decimal places"
    return None


def lineage_findings(data: Mapping[str, Any], spec: Mapping[str, Any], inputs: Mapping[str, Any],
                     categories: Mapping[str, Any]) -> list[Finding]:
    lineage = data.get("lineage")
    if not isinstance(lineage, dict):
        return [Finding("RES-LINEAGE", "lineage", "lineage must be an object")]
    fields = spec["lineage"]
    calculated = data.get("status") == "calculated"
    known = [*fields["always"], *fields["when_known"], *(fields["calculated_only"] if calculated else ())]
    required = known if calculated else list(fields["always"])
    found = []
    for name in [*known, *sorted(set(lineage) - set(known))]:
        if name not in known:
            problem: str | None = "not a lineage field of this result"
        elif name not in lineage:
            problem = "required" if name in required else None
        else:
            problem = lineage_problem(name, lineage[name], lineage, fields["patterns"], inputs, categories)
        if problem:
            found.append(Finding("RES-LINEAGE", f"lineage.{name}", problem))
    return found


def lineage_problem(name: str, value: Any, lineage: Mapping[str, Any], patterns: Mapping[str, str],
                    inputs: Mapping[str, Any], categories: Mapping[str, Any]) -> str | None:
    """Why value is not admissible in the lineage field name, or None."""
    versions = {"input_contract_version": inputs["contract_version"],
                "source_register_version": inputs["source_register_version"],
                "categories_version": categories["categories_version"]}
    if name in versions:
        return None if check_contract.same_value(value, versions[name]) else f"expected {versions[name]}"
    if name == "records_count":
        return None if type(value) is int and value >= 0 else "a count, zero or more"
    if not text(value):
        return "required"
    pattern = patterns.get("sha256" if name.endswith("sha256") or name == "run_fingerprint" else name)
    if pattern and not re.fullmatch(pattern, value):
        return f"{value!r} does not match {pattern}"
    if name == "run_timestamp":
        return timestamp_problem(value)
    if name == "reporting_date" and check_contract.iso_date(value) is None:
        return f"{value!r} is not a date of the input contract"
    if name == "profile" and value not in inputs["profiles"]:
        return f"{value!r} is not EU or BASEL"
    sets = {key: item["parameter_set"] for key, item in inputs["profiles"].items()}
    if name == "parameter_set" and value != sets.get(str(lineage.get("profile")), value):
        return f"profile {lineage['profile']} uses {sets[lineage['profile']]}"
    return None


def timestamp_problem(value: str) -> str | None:
    try:
        datetime.fromisoformat(value)
    except ValueError:
        return f"{value!r} is not a date and time"
    return None


@dataclass(frozen=True)
class Category:
    """What the contract says of one category: its file, the figure it feeds and whether it is an exclusion."""
    file: str
    figure: str
    excluded: bool


def result_categories(profile: str, spec: Mapping[str, Any], categories: Mapping[str, Any]) -> dict[str, Category]:
    fed = spec["fed_figures"][profile]
    known = {}
    for group in ("assets", "outflows", "inflows"):
        for item in categories["profiles"][profile][group]:
            figure = fed["categories"].get(item["code"]) or fed[item["level"] if group == "assets" else group]
            known[item["code"]] = Category("assets" if group == "assets" else "flows", figure,
                                           item.get("treatment") == "exclusion")
    return known


def figure_findings(figures: Any, profile: str, spec: Mapping[str, Any], rules: Mapping[str, Any]) -> list[Finding]:
    names = {item["id"]: item["unit"] for item in spec["figures"][profile]}
    if not isinstance(figures, dict) or set(figures) != set(names):
        return [Finding("RES-FIGURES", "figures", f"figures must be exactly {', '.join(names)}")]
    numbers = spec["numbers"]
    found = [Finding("RES-FIGURES", f"figures.{name}", problem) for name, unit in names.items()
             if (problem := number_problem(figures[name], rules, numbers["max_places"], numbers[f"{unit}_decimals"]))]
    if not found and Decimal(figures["surplus"]) and Decimal(figures["shortfall"]):
        found.append(Finding("RES-FIGURES", "figures.shortfall", "a result has a surplus or a shortfall, not both"))
    return found


def component_findings(components: Any, known: Mapping[str, Category], spec: Mapping[str, Any],
                       rules: Mapping[str, Any]) -> list[Finding]:
    if not isinstance(components, list):
        return [Finding("RES-FIGURES", "components", "a calculated result lists its components")]
    found: list[Finding] = []
    seen: set[str] = set()
    for index, component in enumerate(components):
        found += one_component(component, f"components[{index}]", known, seen, spec, rules)
    return found


def one_component(component: Any, path: str, known: Mapping[str, Category], seen: set[str],
                  spec: Mapping[str, Any], rules: Mapping[str, Any]) -> list[Finding]:
    keys = spec["component_fields"]
    if not isinstance(component, dict) or set(component) != set(keys):
        return [Finding("RES-FIGURES", path, f"a component has exactly {', '.join(keys)}")]
    code = text(component["category"])
    if code is None or code not in known or code in seen:
        return [Finding("RES-FIGURES", f"{path}.category", f"{component['category']!r} is unknown or repeated")]
    seen.add(code)
    found = []
    if component["figure"] != known[code].figure:
        found.append(Finding("RES-FIGURES", f"{path}.figure", f"{code} feeds {known[code].figure}"))
    places = spec["numbers"]["max_places"]
    # The excluded total takes part in no calculation, so the limit of places does not apply to it.
    for name, limit in (("amount", places), ("excluded", None), ("factor", places), ("weighted", places)):
        problem = number_problem(component[name], rules, limit)
        if problem:
            found.append(Finding("RES-FIGURES", f"{path}.{name}", problem))
    if found:
        return found
    factor = Decimal(component["factor"])
    if factor > (0 if known[code].excluded else 1):
        found.append(Finding("RES-FIGURES", f"{path}.factor", "above 1, or not 0 for an exclusion category"))
    return found


def exact_product(left: str, right: str) -> Decimal:
    return Context(prec=len(left) + len(right)).multiply(Decimal(left), Decimal(right))


# --- Results: records.csv and the reconciliation --------------------------------


def read_records(folder: Path, lineage: Mapping[str, Any], spec: Mapping[str, Any]
                 ) -> tuple[list[dict[str, str]], list[Finding]]:
    """The rows of records.csv beside the result, with the findings that keep them from being read."""
    name, columns = spec["records"]["file"], list(spec["records"]["columns"])

    def refused(message: str) -> tuple[list[dict[str, str]], list[Finding]]:
        return [], [Finding("RES-RECORDS", name, message)]

    path = folder / name
    if not path.is_file():
        return refused("a calculated result has its records.csv")
    data = path.read_bytes()
    if hashlib.sha256(data).hexdigest() != lineage.get("records_sha256"):
        return refused("its SHA-256 is not lineage.records_sha256")
    content, problems = check_contract.decode(name, data)
    if content is None:
        return refused(problems[0].message)
    records, error, line = check_contract.split_records(content)
    if error:
        return refused(f"line {line}: {error}")
    if not records or records[0].fields != columns:
        return refused(f"the header must be {';'.join(columns)}")
    short = next((record.line for record in records if len(record.fields) != len(columns)), None)
    if short is not None:
        return refused(f"line {short}: a record has {len(columns)} fields")
    if len(records) - 1 != lineage.get("records_count"):
        return refused(f"it has {len(records) - 1} records, not lineage.records_count")
    return [dict(zip(columns, record.fields, strict=True)) for record in records[1:]], []


def record_findings(rows: Sequence[Mapping[str, str]], known: Mapping[str, Category], spec: Mapping[str, Any],
                    rules: Mapping[str, Any]) -> list[Finding]:
    """The form of every record: one finding for each record, its first."""
    found = []
    seen: set[tuple[str, str]] = set()
    flows = False
    for number, row in enumerate(rows, 1):
        key = (row["file"], row["record_id"].casefold())
        if row["file"] == "assets" and flows:
            problem: str | None = "an asset after a flow"
        elif not row["record_id"] or key in seen:
            problem = "a record_id is given and not repeated in its file"
        else:
            problem = record_problem(row, known, spec, rules)
        flows = flows or row["file"] == "flows"
        seen.add(key)
        if problem:
            found.append(Finding("RES-RECORDS", f"records.csv[{number}]", problem))
    return found


def record_problem(row: Mapping[str, str], known: Mapping[str, Category], spec: Mapping[str, Any],
                   rules: Mapping[str, Any]) -> str | None:
    category = known.get(row["category"])
    if category is None or category.file != row["file"]:
        return f"{row['category']!r} is not a category of {row['file']!r}"
    for name in ("amount", "factor", "weighted"):
        problem = number_problem(row[name], rules, None if name == "amount" else spec["numbers"]["max_places"])
        if problem:
            return problem
    reasons = spec["records"]["reasons"]
    reason = reasons["exclusion"] if category.excluded else reasons[category.file]
    if row["included"] == "Y" and not category.excluded:
        return None if (row["reason"], row["figure"]) == ("", category.figure) else \
            f"an included record has no reason and feeds {category.figure}"
    if row["included"] != "N":
        return "a record of an exclusion category has N" if row["included"] == "Y" else "included is Y or N"
    if (row["reason"], row["figure"]) != (reason, "") or Decimal(row["weighted"]):
        return f"an excluded record has reason {reason}, weighted 0 and no figure"
    return None


def reconciliation_findings(data: Mapping[str, Any], rows: Sequence[Mapping[str, str]], spec: Mapping[str, Any]
                            ) -> list[Finding]:
    """Invariants 2 and 3: components are the sums of their records, figures the sums of their components."""
    components = {item["category"]: (f"components[{index}]", item) for index, item in enumerate(data["components"])}
    groups: dict[str, dict[str, list[str]]] = {}
    found = []
    for number, row in enumerate(rows, 1):
        group = groups.setdefault(row["category"], {"amount": [], "excluded": [], "weighted": []})
        group["amount" if row["included"] == "Y" else "excluded"].append(row["amount"])
        group["weighted"].append(row["weighted"])
        item = components.get(row["category"], ("", None))[1]
        if item is not None and Decimal(row["factor"]) != Decimal(item["factor"]):
            found.append(Finding("RES-RECONCILIATION", f"records.csv[{number}]", "its factor is not its component's"))
        elif row["included"] == "Y" and Decimal(row["weighted"]) != exact_product(row["amount"], row["factor"]):
            found.append(Finding("RES-RECONCILIATION", f"records.csv[{number}]", "weighted is not amount times factor"))
    if set(groups) != set(components):
        found.append(Finding("RES-RECONCILIATION", "components",
                             f"components and records differ on {', '.join(sorted(set(groups) ^ set(components)))}"))
    for code, (path, item) in components.items():
        if Decimal(item["weighted"]) != exact_product(item["amount"], item["factor"]):
            found.append(Finding("RES-RECONCILIATION", f"{path}.weighted", "is not amount times factor"))
        for name, values in groups.get(code, {}).items():
            expected = check_contract.exact_sum(values)
            if Decimal(item[name]) != Decimal(expected):
                found.append(Finding("RES-RECONCILIATION", f"{path}.{name}", f"its records add up to {expected}"))
    decimals = spec["numbers"]["amount_decimals"]
    for figure in spec["figures"][data["lineage"]["profile"]]:
        if figure.get("sums") == "components":
            fed = [item["weighted"] for item in data["components"] if item["figure"] == figure["id"]]
            expected = half_up(check_contract.exact_sum(fed), decimals)
            if Decimal(data["figures"][figure["id"]]) != Decimal(expected):
                found.append(Finding("RES-RECONCILIATION", f"figures.{figure['id']}",
                                     f"its components add up to {expected}"))
    return found


def half_up(value: str, decimals: int) -> str:
    unit = Decimal(1).scaleb(-decimals)
    return format(Decimal(value).quantize(unit, ROUND_HALF_UP, Context(prec=len(value) + decimals + 1)), "f")


def input_findings(data: Mapping[str, Any], rows: Sequence[Mapping[str, str]], root: Path, run: Path) -> list[Finding]:
    """The result against the input folder it was calculated from; invariant 1 is among these checks."""
    report = check_contract.validate_run(root, run)
    status, lineage = data["status"], data["lineage"]
    refused = any(item["code"] == "CALC-INPUT-REJECTED" for item in data["diagnostics"])
    # A failed result may have stopped before the input was judged.
    if status != "failed" and refused != (report["status"] == "fail"):
        return [Finding("RES-STATUS", "status", f"the input contract gives {report['status']} for this input")]
    found = []
    if lineage["run_fingerprint"] != report["fingerprint"]:
        found.append(Finding("RES-LINEAGE", "lineage.run_fingerprint", f"the input has {report['fingerprint']}"))
    if status != "calculated":
        return found
    contract = check_contract.load_json(root / check_contract.CONTRACT)
    tables = {name: check_contract.read_table(name, item, run, contract["format"]).rows
              for name, item in contract["files"].items()}
    for name, value in tables["run"][0].items():
        if name in lineage and str(lineage[name]) != value:
            found.append(Finding("RES-LINEAGE", f"lineage.{name}", f"run.csv has {value}"))
    given = [("assets", row["asset_id"], row["category"], row["market_value"]) for row in tables["assets"]]
    given += [("flows", row["flow_id"], row["category"], row["amount"]) for row in tables["flows"]]
    listed = [(row["file"], row["record_id"], row["category"], row["amount"]) for row in rows]
    if given != listed:
        number = next((n for n, pair in enumerate(zip(given, listed, strict=False), 1) if pair[0] != pair[1]),
                      min(len(given), len(listed)) + 1)
        found.append(Finding("RES-RECONCILIATION", f"records.csv[{number}]", "is not the input record at this place"))
    return found + total_findings(data["components"], report["reconciliation"])


def total_findings(components: Sequence[Mapping[str, str]], reconciliation: Mapping[str, Any]) -> list[Finding]:
    """Invariant 1: amount plus excluded is the input total of the category."""
    totals = dict(reconciliation["assets"]["market_value_by_category"])
    totals.update({key.partition("/")[2]: value
                   for key, value in reconciliation["flows"]["amount_by_direction_and_category"].items()})
    found = []
    for index, item in enumerate(components):
        given = totals.get(item["category"], "0")
        if Decimal(check_contract.exact_sum([item["amount"], item["excluded"]])) != Decimal(given):
            found.append(Finding("RES-RECONCILIATION", f"components[{index}]", f"the input total is {given}"))
    return found


# --- Results: diagnostics and status --------------------------------------------


def diagnostic_findings(data: Mapping[str, Any], spec: Mapping[str, Any]) -> list[Finding]:
    diagnostics = data.get("diagnostics")
    if not isinstance(diagnostics, list):
        return [Finding("RES-DIAGNOSTIC", "diagnostics", "diagnostics must be a list")]
    found, codes = [], set()
    for index, item in enumerate(diagnostics):
        path = f"diagnostics[{index}]"
        known = spec["diagnostics"].get(text(item.get("code"))) if isinstance(item, dict) else None
        if known is None or set(item) != {"code", "severity", "message", "refs"}:
            found.append(Finding("RES-DIAGNOSTIC", path, "unknown code or keys other than code, severity, message, refs"))
            continue
        codes.add(item["code"])
        if item["severity"] != known["severity"]:
            found.append(Finding("RES-DIAGNOSTIC", path, f"{item['code']} has severity {known['severity']}"))
    return found + consistency_findings(data, spec, codes, diagnostics)


def consistency_findings(data: Mapping[str, Any], spec: Mapping[str, Any], codes: set[str],
                         diagnostics: Iterable[Any]) -> list[Finding]:
    found = []
    status = text(data.get("status"))
    errors = {str(item.get("code")) for item in diagnostics if isinstance(item, dict)
              and spec["diagnostics"].get(text(item.get("code")), {}).get("severity") == "error"}
    if status == "calculated" and errors:
        found.append(Finding("RES-STATUS", "status", f"a calculated result has error diagnostics {sorted(errors)}"))
    if status in ("rejected", "failed") and not errors:
        found.append(Finding("RES-STATUS", "status", f"a {status} result names its error diagnostic"))
    if status == "rejected" and not codes & {"CALC-INPUT-REJECTED", "CALC-RUN-IDENTITY"}:
        found.append(Finding("RES-STATUS", "status", "a rejected result has CALC-INPUT-REJECTED or CALC-RUN-IDENTITY"))
    if data.get("illustrative") is True and "CALC-ILLUSTRATIVE" not in codes:
        found.append(Finding("RES-ILLUSTRATIVE", "illustrative", "an illustrative result has CALC-ILLUSTRATIVE"))
    lineage = data.get("lineage")
    commit = text(lineage.get("code_commit")) if isinstance(lineage, dict) else None
    if (commit or "").endswith(("-modified", "unknown")) != ("CALC-CODE-UNIDENTIFIED" in codes):
        found.append(Finding("RES-DIAGNOSTIC", "diagnostics",
                             "CALC-CODE-UNIDENTIFIED is given when code_commit is modified or unknown, and only then"))
    return found


def outcome_findings(data: Mapping[str, Any], rows: Sequence[Mapping[str, str]], spec: Mapping[str, Any]
                     ) -> list[Finding]:
    """The diagnostics that the records and the figures of a calculated result call for."""
    codes = {item["code"] for item in data["diagnostics"]}
    reasons = {row["reason"] for row in rows} - {""}
    found = [Finding("RES-DIAGNOSTIC", "diagnostics", f"{code} and the reasons of records.csv differ")
             for code in sorted((codes & set(spec["records"]["reasons"].values())) ^ reasons)]
    below = "CALC-BELOW-MINIMUM" in codes
    if Decimal(data["figures"]["surplus" if below else "shortfall"]):
        found.append(Finding("RES-DIAGNOSTIC", "diagnostics", "CALC-BELOW-MINIMUM and the surplus or shortfall differ"))
    return found


def check_result(data: Any, root: Path, folder: Path, run: Path | None = None) -> list[Finding]:
    """Findings of a result; folder holds its records.csv and run, when given, the input it was calculated from."""
    contract, inputs, categories = load(root)
    spec = contract["result"]
    if not isinstance(data, dict):
        return [Finding("RES-HEADER", "", "a result must be a JSON object")]
    version = spec["result_version"]
    if data.get("schema") != spec["schema"] or not check_contract.same_value(data.get("result_version"), version):
        return [Finding("RES-HEADER", "schema", f"expected {spec['schema']}, version {version}")]
    found = [Finding("RES-HEADER", name, "not a field of a result") for name in sorted(set(data) - set(spec["fields"]))]
    if text(data.get("status")) not in spec["statuses"]:
        found.append(Finding("RES-HEADER", "status", f"{data.get('status')!r} is not a result status"))
    if not isinstance(data.get("illustrative"), bool):
        found.append(Finding("RES-HEADER", "illustrative", "must be true or false"))
    found += lineage_findings(data, spec, inputs, categories)
    rows: list[dict[str, str]] = []
    if data.get("status") == "calculated":
        rows, problems = calculated_findings(data, folder, spec, contract["decimal"], categories)
        found += problems
    elif "figures" in data or "components" in data or (folder / spec["records"]["file"]).exists():
        found.append(Finding("RES-FIGURES", "figures", "only a calculated result has figures, components and records"))
    found += diagnostic_findings(data, spec)
    if found:
        return found  # what compares one part with another needs every part well formed
    if data["status"] == "calculated":
        found += reconciliation_findings(data, rows, spec) + outcome_findings(data, rows, spec)
    return found + (input_findings(data, rows, root, run) if run is not None else [])


def calculated_findings(data: Mapping[str, Any], folder: Path, spec: Mapping[str, Any], rules: Mapping[str, Any],
                        categories: Mapping[str, Any]) -> tuple[list[dict[str, str]], list[Finding]]:
    """The records of a calculated result, and the findings on the form of figures, components and records."""
    lineage = data.get("lineage")
    profile = text(lineage.get("profile")) if isinstance(lineage, dict) else None
    if not isinstance(lineage, dict) or profile is None or profile not in spec["figures"]:
        return [], []  # RES-LINEAGE is reported, and the profile decides everything else
    known = result_categories(profile, spec, categories)
    found = figure_findings(data.get("figures"), profile, spec, rules)
    found += component_findings(data.get("components"), known, spec, rules)
    rows, problems = read_records(folder, lineage, spec)
    return rows, found + problems + record_findings(rows, known, spec, rules)


# --- Fixtures and command line --------------------------------------------------


def check_file(path: Path, root: Path, run: Path | None = None) -> list[Finding]:
    data = json.loads(path.read_text(encoding="utf-8"))
    schema = data.get("schema") if isinstance(data, dict) else None
    return check_result(data, root, path.parent, run) if schema == "klcr-result" else check_parameter_set(data, root)


def check_fixtures(root: Path) -> list[str]:
    """Compare every example with its expected findings; runs names the input folder of a result's input."""
    record = check_contract.load_json(root / EXPECTED)
    expected, runs = record["cases"], record["runs"]
    folder = root / FIXTURES
    files = sorted(path.relative_to(folder).as_posix() for path in folder.rglob("*.json")
                   if path.name != EXPECTED.name)
    problems = []
    if files != sorted(expected):
        problems.append(f"fixture files {files} do not match expected.json {sorted(expected)}")
    for name, codes in sorted(expected.items()):
        got = [[f.code, f.path] for f in check_file(folder / name, root, folder / runs[name] if name in runs else None)]
        if got != codes:
            problems.append(f"{name}: findings {got}, expected {codes}")
    return problems


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    mode = parser.add_mutually_exclusive_group(required=True)
    mode.add_argument("--file", type=Path, help="a parameter set or result JSON file")
    mode.add_argument("--check-fixtures", action="store_true", help="check tests/parameters against expected.json")
    parser.add_argument("--run", type=Path, help="with --file: the input folder the result was calculated from")
    args = parser.parse_args(argv)
    root = args.root.resolve()
    try:
        if args.check_fixtures:
            problems = check_fixtures(root)
            for problem in problems:
                print(f"FAIL: {problem}")
            print(f"parameter-result-contract: {'PASS' if not problems else 'FAIL'}")
            return 1 if problems else 0
        findings = check_file(args.file, root, args.run)
    except (OSError, ValueError) as error:  # unreadable, not UTF-8 or not JSON
        print(f"parameter-result-contract: ERROR: {error}", file=sys.stderr)
        return 2
    print(json.dumps([asdict(f) for f in findings], indent=2))
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())

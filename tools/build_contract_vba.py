#!/usr/bin/env python3
"""Generate src/api/LCR_API_Contract.bas from the input contract and its categories.

The workbook validates input against docs/methodology/data-contract.json and
docs/methodology/categories.json without reading JSON: this tool writes both
files into one VBA module of read-only accessors, with the SHA-256 of each
file embedded for the run fingerprint. With --check it writes nothing and
fails when the module differs from what the two files generate, so that a
change to either file cannot reach the workbook without regeneration.

The VBA validator implements the patterns of the id and currency types by
hand, as VBA has no regular expressions without a COM object; a pattern that
differs from the one implemented stops the generator, so that the validator is
changed with the contract.

Usage: python tools/build_contract_vba.py [--check]
"""

from __future__ import annotations

import argparse
import hashlib
import json
import sys
from collections.abc import Iterable, Sequence
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
CONTRACT = Path("docs/methodology/data-contract.json")
CATEGORIES = Path("docs/methodology/categories.json")
MODULE = Path("src/api/LCR_API_Contract.bas")
NAME = "LCR_API_Contract"
AUTHOR = "Daniele Penza"
# The date of the last change to what this tool writes, not of a run: the
# module must be the same whenever it is generated from the same files.
UPDATED = "2026-12-30"
# The type patterns that LCR_API_InputContract implements by hand.
IMPLEMENTED_PATTERNS = {
    "id": "^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$",
    "currency": "^[A-Z]{3}$",
}
TYPES = ("id", "code", "flag", "currency", "integer", "amount", "date", "text")
GROUPS = (("assets", "asset"), ("outflows", "outflow"), ("inflows", "inflow"),
          ("excluded", "excluded"))
BANNER = "'" + "-" * 79
MAX_LINE = 110


class ContractError(Exception):
    """The contract or the categories cannot be written as the module the validator expects."""


def vba_string(text: str) -> str:
    """A VBA string literal; the source is ASCII only (VBA_HOUSE_STYLE.md)."""
    if not text.isascii() or "\n" in text or "\r" in text:
        raise ContractError(f"{text!r} is not one line of ASCII text")
    return '"' + text.replace('"', '""') + '"'


def section(title: str) -> list[str]:
    return [BANNER, f"' {title}", BANNER]


def group_banner(title: str) -> list[str]:
    return ["'", BANNER, "'", "'" + " " * ((79 - len(title)) // 2) + title, "'", BANNER, "'"]


def header(title: str, fields: Sequence[tuple[str, Sequence[str]]]) -> list[str]:
    """A procedure header: the centred title, the fields, then Author and Updated."""
    lines = ["'", BANNER, "'" + " " * ((79 - len(title)) // 2) + title, BANNER]
    for index, (label, text) in enumerate(fields):
        if index:
            lines.append("'")
        lines.append(f"' {label}")
        lines += ["'" if line == "'" else f"'   {line}" for line in text]
    return lines + ["'", f"' Author: {AUTHOR}", f"' Updated: {UPDATED}", BANNER, ""]


def getter(name: str, kind: str, title: str, purpose: str, returns: str, value: str) -> list[str]:
    """A public Function of one statement, with the reduced header."""
    return [f"Public Function {NAME}_{name}() As {kind}", "",
            *header(title, [("PURPOSE", [purpose]), ("INPUTS", ["None"]),
                            ("RETURNS", [returns]), ("ERROR POLICY", ["None"])]),
            *section("RETURN VALUE"),
            "    'Return the value of the contract",
            f"        {NAME}_{name} = {value}", "", "End Function", ""]


def continued(prefix: str, pieces: Sequence[str], suffix: str = "") -> list[str]:
    """prefix followed by the string pieces joined with &, wrapped below MAX_LINE characters."""
    lines: list[str] = []
    current = prefix
    indent = " " * (len(prefix) - len(prefix.lstrip()) + 4)
    for index, piece in enumerate(pieces):
        joiner = "" if index == 0 else " & "
        if index and len(current) + len(joiner) + len(piece) + len(suffix) + 2 > MAX_LINE:
            lines.append(current + " & _")
            current = indent + piece
        else:
            current += joiner + piece
    lines.append(current + suffix)
    if len(lines) > 25:
        raise ContractError(f"{prefix.strip()} needs more than 24 line continuations")
    return lines


def split_literal(text: str, width: int = 60) -> list[str]:
    """text as string literals of at most width characters, cut after a separator."""
    pieces, start = [], 0
    while start < len(text):
        end = min(len(text), start + width)
        if end < len(text):
            cut = text.rfind("|", start, end)
            end = cut + 1 if cut > start else end
        pieces.append(vba_string(text[start:end]))
        start = end
    return pieces or ['""']


def check_types(contract: dict[str, Any]) -> None:
    for kind, pattern in IMPLEMENTED_PATTERNS.items():
        found = contract["types"].get(kind, {}).get("pattern")
        if found != pattern:
            raise ContractError(f"the pattern of type {kind} is {found!r}; LCR_API_InputContract "
                                f"implements {pattern!r}: change the validator and this tool with it")
    for name, spec in contract["files"].items():
        for column in spec["columns"]:
            if column["type"] not in TYPES:
                raise ContractError(f"{name}.{column['name']}: type {column['type']!r} is not one "
                                    f"the validator knows ({', '.join(TYPES)})")


def module_header(contract: dict[str, Any], categories: dict[str, Any]) -> list[str]:
    return [
        f'Attribute VB_Name = "{NAME}"', "", "Option Explicit", "Option Private Module", "",
        "'", BANNER, f"' MODULE: {NAME}", BANNER,
        "' PURPOSE",
        "'   The input contract of K-LCR and its categories as read-only accessors,",
        "'   generated from docs/methodology/data-contract.json and categories.json",
        "'",
        "' WHY THIS EXISTS",
        "'   The workbook validates input without reading JSON. I decided on",
        "'   2026-12-29 that the contract enters the workbook as a generated module,",
        "'   so that it cannot be edited there and needs no JSON parser",
        "'",
        "' INPUTS", "'   None at module level", "'",
        "' RETURNS", "'   Nothing at module level", "'",
        "' BEHAVIOR",
        "'   Provides the versions and the SHA-256 of both files, the format limits",
        "'   and the type rules, the three files of a run with their columns, the",
        "'   profiles with their parameter sets, the categories of each profile with",
        "'   their group, asset level, collateral rule and derivative flag, and the",
        "'   finding codes",
        "'",
        "' ERROR POLICY",
        "'   Raises nothing: an unknown file index or profile gives an empty answer",
        "'",
        "' DEPENDENCIES", "'   VBA library only", "'",
        "' NOTES",
        "'   Generated by tools/build_contract_vba.py; do not edit it by hand. After",
        "'   a change to either JSON file run python tools/build_contract_vba.py and",
        "'   commit the result: the vba-contract-module gate of tools/check.py fails",
        "'   while this module differs from what the two files generate",
        f"'   Contract version {contract['contract_version']}, categories version "
        f"{categories['categories_version']}",
        "'",
        "' UPDATED", f"'   {UPDATED}", BANNER, "",
    ]


def constants(contract_sha: str, categories_sha: str, findings: Iterable[str]) -> list[str]:
    codes = "|" + "|".join(findings) + "|"
    return [
        *section("PRIVATE CONSTANTS"),
        "    'The SHA-256 of data-contract.json and of categories.json, the files",
        "    'the module was generated from",
        f'    Private Const CONTRACT_SHA256   As String = "{contract_sha}"',
        f'    Private Const CATEGORIES_SHA256 As String = "{categories_sha}"',
        "",
        "    'Every finding code of the contract, each between two bars",
        *continued("    Private Const FINDING_CODES     As String = ", split_literal(codes)),
        "", "",
    ]


def file_procedures(contract: dict[str, Any]) -> list[str]:
    files = list(contract["files"].items())
    lines = getter("FileCount", "Long", "COUNT THE FILES OF A RUN",
                   "Returns the number of files of a run", "The number of files, each with an "
                   "index from 1", str(len(files)))
    lines += [f"Public Function {NAME}_FileName( _", "    ByVal FileIndex As Long) As String",
              *header("NAME A FILE OF A RUN", [
                  ("PURPOSE", ["Returns the contract's name of a file, as findings use it"]),
                  ("WHY THIS EXISTS", ["Findings name their file by this name, as the reference validator does"]),
                  ("INPUTS", ["FileIndex", "  From 1 to the file count"]),
                  ("RETURNS", ["The name, for example \"assets\"; vbNullString for another index"]),
                  ("BEHAVIOR", ["Picks the name of the index"]),
                  ("ERROR POLICY", ["None"]),
                  ("DEPENDENCIES", ["None"]),
                  ("NOTES", ["The order of the files is the order of data-contract.json"])]),
              *section("RETURN VALUE"),
              "    'Name the file of the index",
              "        Select Case FileIndex"]
    for index, (name, _spec) in enumerate(files, 1):
        lines += [f"            Case {index}", f"                {NAME}_FileName = {vba_string(name)}"]
    lines += ["            Case Else", f"                {NAME}_FileName = vbNullString",
              "        End Select", "", "End Function", ""]
    lines += [f"Public Function {NAME}_FileOnDisk( _", "    ByVal FileIndex As Long) As String",
              *header("NAME THE CSV FILE ON DISK", [
                  ("PURPOSE", ["Returns the name of a file in the run folder"]),
                  ("WHY THIS EXISTS", ["The host reads each file of the run folder by this name"]),
                  ("INPUTS", ["FileIndex", "  From 1 to the file count"]),
                  ("RETURNS", ["The file name, for example \"assets.csv\"; vbNullString for "
                               "another index"]),
                  ("BEHAVIOR", ["Picks the file name of the index"]),
                  ("ERROR POLICY", ["None"]),
                  ("DEPENDENCIES", ["None"]),
                  ("NOTES", ["None"])]),
              *section("RETURN VALUE"),
              "    'Name the file of the index",
              "        Select Case FileIndex"]
    for index, (_name, spec) in enumerate(files, 1):
        lines += [f"            Case {index}", f"                {NAME}_FileOnDisk = {vba_string(spec['file'])}"]
    lines += ["            Case Else", f"                {NAME}_FileOnDisk = vbNullString",
              "        End Select", "", "End Function", ""]
    lines += [f"Public Function {NAME}_FileKey( _", "    ByVal FileIndex As Long) As String",
              *header("NAME THE KEY COLUMN OF A FILE", [
                  ("PURPOSE", ["Returns the column whose values must be unique in a file"]),
                  ("WHY THIS EXISTS", ["The duplicate-key check needs the key of each file"]),
                  ("INPUTS", ["FileIndex", "  From 1 to the file count"]),
                  ("RETURNS", ["The key column; vbNullString for a file without a key and for "
                               "another index"]),
                  ("BEHAVIOR", ["Picks the key column of the index"]),
                  ("ERROR POLICY", ["None"]),
                  ("DEPENDENCIES", ["None"]),
                  ("NOTES", ["Keys compare case-insensitively (LCR-DUPLICATE-KEY)"])]),
              *section("RETURN VALUE"),
              "    'Name the key of the index",
              "        Select Case FileIndex"]
    for index, (_name, spec) in enumerate(files, 1):
        key = vba_string(spec["key"]) if spec["key"] else "vbNullString"
        lines += [f"            Case {index}", f"                {NAME}_FileKey = {key}"]
    lines += ["            Case Else", f"                {NAME}_FileKey = vbNullString",
              "        End Select", "", "End Function", ""]
    return lines + load_columns(files)


def load_columns(files: Sequence[tuple[str, dict[str, Any]]]) -> list[str]:
    lines = [f"Public Function {NAME}_LoadColumns( _",
             "    ByVal FileIndex As Long, _",
             "    ByRef Names() As String, _",
             "    ByRef Types() As String, _",
             "    ByRef Required() As Boolean, _",
             "    ByRef Allowed() As String) As Long",
             *header("LOAD THE COLUMNS OF A FILE", [
                 ("PURPOSE", ["Fills the arrays with the columns of one file, in the contract's",
                              "order, and returns their number"]),
                 ("WHY THIS EXISTS", ["The header check, the value checks and the order of the",
                                      "findings all follow the columns of the contract"]),
                 ("INPUTS", ["FileIndex", "  From 1 to the file count",
                             "'", "Names",
                             "  Output: the column names, from index 1",
                             "'", "Types",
                             "  Output: the type of each column: id, code, flag, currency,",
                             "  integer, amount, date or text",
                             "'", "Required",
                             "  Output: True when the column may not be blank",
                             "'", "Allowed",
                             "  Output: the values the column allows, each between two bars,",
                             "  as \"|EU|BASEL|\"; vbNullString when the column lists none"]),
                 ("RETURNS", ["The number of columns; 0 for another index, with the arrays",
                              "left as they were"]),
                 ("BEHAVIOR", ["Dimensions each array from 1 to the column count, then sets",
                               "one column per statement"]),
                 ("ERROR POLICY", ["None"]),
                 ("DEPENDENCIES", [f"{NAME}_PutColumn"]),
                 ("NOTES", ["A flag column without its own allowed values allows Y and N,",
                            "the values of the flag type"])]),
             *section("LOAD THE COLUMNS"),
             "    'Set the columns of the file of the index",
             "        Select Case FileIndex"]
    for index, (name, spec) in enumerate(files, 1):
        columns = spec["columns"]
        lines += [f"            Case {index}",
                  f"                'The {len(columns)} columns of {spec['file']}",
                  f"                ReDim Names(1 To {len(columns)})",
                  f"                ReDim Types(1 To {len(columns)})",
                  f"                ReDim Required(1 To {len(columns)})",
                  f"                ReDim Allowed(1 To {len(columns)})"]
        for number, column in enumerate(columns, 1):
            allowed = column.get("allowed")
            allowed_text = vba_string("|" + "|".join(allowed) + "|") if allowed else "vbNullString"
            lines += [f"                {NAME}_PutColumn Names, Types, Required, Allowed, {number}, _",
                      f"                    {vba_string(column['name'])}, {vba_string(column['type'])}, "
                      f"{column['required']}, {allowed_text}"]
        lines.append(f"                {NAME}_LoadColumns = {len(columns)}")
    lines += ["            Case Else", f"                {NAME}_LoadColumns = 0",
              "        End Select", "", "End Function", ""]
    return lines


def profile_procedures(contract: dict[str, Any], categories: dict[str, Any]) -> list[str]:
    if set(contract["profiles"]) != set(categories["profiles"]):
        raise ContractError("data-contract.json and categories.json list different profiles")
    lines = [f"Public Function {NAME}_ProfileParameterSet( _", "    ByVal Profile As String) As String",
             *header("NAME THE PARAMETER SET OF A PROFILE", [
                 ("PURPOSE", ["Returns the parameter set that run.csv must name for a profile"]),
                 ("WHY THIS EXISTS", ["The run rule LCR-PARAMETER-SET compares run.csv with it"]),
                  ("INPUTS", ["Profile", "  EU or BASEL, compared exactly"]),
                 ("RETURNS", ["The parameter set; vbNullString for an unknown profile"]),
                  ("BEHAVIOR", ["Picks the parameter set of the profile"]),
                 ("ERROR POLICY", ["None"]),
                  ("DEPENDENCIES", ["None"]),
                  ("NOTES", ["None"])]),
             *section("RETURN VALUE"),
             "    'Name the parameter set of the profile",
             "        Select Case Profile"]
    for profile, spec in contract["profiles"].items():
        lines += [f"            Case {vba_string(profile)}",
                  f"                {NAME}_ProfileParameterSet = {vba_string(spec['parameter_set'])}"]
    lines += ["            Case Else", f"                {NAME}_ProfileParameterSet = vbNullString",
              "        End Select", "", "End Function", ""]
    lines += [f"Public Function {NAME}_LoadCategories( _",
              "    ByVal Profile As String, _",
              "    ByRef Codes() As String, _",
              "    ByRef Groups() As String, _",
              "    ByRef Levels() As String, _",
              "    ByRef Collateral() As String, _",
              "    ByRef Derivative() As Boolean) As Long",
              *header("LOAD THE CATEGORIES OF A PROFILE", [
                  ("PURPOSE", ["Fills the arrays with every category of one profile and returns",
                               "their number"]),
                  ("WHY THIS EXISTS", ["The record rules check each category against the run's",
                                       "profile: its group, its exclusion and its collateral rule"]),
                  ("INPUTS", ["Profile", "  EU or BASEL, compared exactly",
                              "'", "Codes", "  Output: the category codes, from index 1",
                              "'", "Groups",
                              "  Output: asset, outflow, inflow or excluded",
                              "'", "Levels",
                              "  Output: L1, L2A or L2B for an asset; vbNullString otherwise",
                              "'", "Collateral",
                              "  Output: the collateral rule of a flow: vbNullString when no",
                              "  collateral category may be given, \"*\" when any liquid-asset",
                              "  category or none may be given, otherwise the categories one of",
                              "  which must be given, each between two bars",
                              "'", "Derivative",
                              "  Output: True for a derivative category, which may carry a",
                              "  netting set"]),
                  ("RETURNS", ["The number of categories; 0 for an unknown profile, with the",
                               "arrays left as they were"]),
                  ("BEHAVIOR", ["Hands over to the loader of the profile, which dimensions",
                                "the arrays and sets them in the order of categories.json"]),
                  ("ERROR POLICY", ["None"]),
                  ("DEPENDENCIES", ["The loader of each profile below"]),
                  ("NOTES", ["Excluded categories are listed so that input naming one is",
                             "rejected as out of scope rather than unknown"])]),
              *section("LOAD THE CATEGORIES"),
              "    'Hand over to the loader of the profile",
              "        Select Case Profile"]
    for profile in categories["profiles"]:
        lines += [f"            Case {vba_string(profile)}",
                  f"                {NAME}_LoadCategories = {loader_name(profile)}( _",
                  "                    Codes, Groups, Levels, Collateral, Derivative)"]
    lines += ["            Case Else", f"                {NAME}_LoadCategories = 0",
              "        End Select", "", "End Function", ""]
    return lines


def loader_name(profile: str) -> str:
    return f"{NAME}_Load{profile.capitalize()}Categories"


def loader(profile: str, data: dict[str, Any]) -> list[str]:
    items = [(group, item) for key, group in GROUPS for item in data[key]]
    count = len(items)
    lines = [f"Private Function {loader_name(profile)}( _",
             "    ByRef Codes() As String, _",
             "    ByRef Groups() As String, _",
             "    ByRef Levels() As String, _",
             "    ByRef Collateral() As String, _",
             "    ByRef Derivative() As Boolean) As Long",
             *header(f"LOAD THE {profile} CATEGORIES", [
                 ("PURPOSE", [f"Fills the arrays with the {count} categories of the {profile} "
                              "profile"]),
                 ("WHY THIS EXISTS", ["One loader per profile keeps each procedure within VBA's",
                                      "size limit"]),
                 ("INPUTS", ["Codes", "  Output: as in LoadCategories",
                             "'", "Groups", "  Output: as in LoadCategories",
                             "'", "Levels", "  Output: as in LoadCategories",
                             "'", "Collateral", "  Output: as in LoadCategories",
                             "'", "Derivative", "  Output: as in LoadCategories"]),
                 ("RETURNS", [f"{count}, the number of categories"]),
                 ("BEHAVIOR", ["Sets the liquid-asset, outflow, inflow and excluded",
                               "categories, in that order"]),
                 ("ERROR POLICY", ["None"]),
                 ("DEPENDENCIES", [f"{NAME}_PutCategory"]),
                 ("NOTES", ["Generated from categories.json"])]),
             *section("SIZE THE ARRAYS"),
             "    'One element per category",
             f"        ReDim Codes(1 To {count})",
             f"        ReDim Groups(1 To {count})",
             f"        ReDim Levels(1 To {count})",
             f"        ReDim Collateral(1 To {count})",
             f"        ReDim Derivative(1 To {count})", ""]
    titles = {"asset": "LIQUID-ASSET", "outflow": "OUTFLOW", "inflow": "INFLOW",
              "excluded": "EXCLUDED"}
    for number, (group, item) in enumerate(items, 1):
        if number == 1 or items[number - 2][0] != group:
            if number > 1:
                lines.append("")
            size = sum(1 for g, _ in items if g == group)
            lines += [*section(f"SET THE {titles[group]} CATEGORIES"),
                      f"    'The {size} {group} categories of categories.json"]
        lines += put_category(number, group, item)
    lines += ["", *section("RETURN VALUE"), "    'Return the number of categories",
              f"        {loader_name(profile)} = {count}", "", "End Function", ""]
    return lines


def collateral_text(item: dict[str, Any]) -> list[str]:
    rule = item.get("collateral")
    if not rule:
        return ["vbNullString"]
    if rule["rule"] == "optional":
        return ['"*"']
    if rule["rule"] == "required" and rule.get("allowed"):
        return split_literal("|" + "|".join(rule["allowed"]) + "|")
    raise ContractError(f"{item['code']}: collateral rule {rule!r} is not one the validator knows")


def put_category(number: int, group: str, item: dict[str, Any]) -> list[str]:
    level = vba_string(item["level"]) if group == "asset" else "vbNullString"
    derivative = "True" if item.get("derivative") else "False"
    pieces = collateral_text(item)
    first = (f"        {NAME}_PutCategory Codes, Groups, Levels, Collateral, Derivative, "
             f"{number}, _")
    second = f"            {vba_string(item['code'])}, {vba_string(group)}, {level}, {derivative}, "
    if len(pieces) == 1 and len(second) + len(pieces[0]) <= MAX_LINE:
        return [first, second + pieces[0]]
    if len(pieces) > 22:
        raise ContractError(f"{item['code']}: too many collateral categories for one statement")
    return [first, second + "_", *[f"            {piece} & _" for piece in pieces[:-1]],
            f"            {pieces[-1]}"]


def helpers() -> list[str]:
    return [
        *group_banner("HELPERS"), "",
        f"Private Sub {NAME}_PutColumn( _",
        "    ByRef Names() As String, _",
        "    ByRef Types() As String, _",
        "    ByRef Required() As Boolean, _",
        "    ByRef Allowed() As String, _",
        "    ByVal Index As Long, _",
        "    ByVal ColumnName As String, _",
        "    ByVal ColumnType As String, _",
        "    ByVal IsRequired As Boolean, _",
        "    ByVal AllowedValues As String)",
        *header("SET ONE COLUMN", [("PURPOSE", ["Sets the element Index of each column array"])]),
        *section("SET"),
        "    'Copy each attribute into its array",
        "        Names(Index) = ColumnName",
        "        Types(Index) = ColumnType",
        "        Required(Index) = IsRequired",
        "        Allowed(Index) = AllowedValues", "", "End Sub", "",
        f"Private Sub {NAME}_PutCategory( _",
        "    ByRef Codes() As String, _",
        "    ByRef Groups() As String, _",
        "    ByRef Levels() As String, _",
        "    ByRef Collateral() As String, _",
        "    ByRef Derivative() As Boolean, _",
        "    ByVal Index As Long, _",
        "    ByVal Code As String, _",
        "    ByVal Group As String, _",
        "    ByVal Level As String, _",
        "    ByVal IsDerivative As Boolean, _",
        "    ByVal CollateralRule As String)",
        *header("SET ONE CATEGORY", [("PURPOSE", ["Sets the element Index of each category "
                                                  "array"])]),
        *section("SET"),
        "    'Copy each attribute into its array",
        "        Codes(Index) = Code",
        "        Groups(Index) = Group",
        "        Levels(Index) = Level",
        "        Collateral(Index) = CollateralRule",
        "        Derivative(Index) = IsDerivative", "", "End Sub",
    ]


def render(contract: dict[str, Any], categories: dict[str, Any], contract_sha: str,
           categories_sha: str) -> str:
    """The text of the module, with LF line ends."""
    check_types(contract)
    types = contract["types"]
    fmt = contract["format"]
    if contract["source_register_version"] != categories["source_register_version"]:
        raise ContractError("data-contract.json and categories.json cite different register versions")
    lines = module_header(contract, categories)
    lines += constants(contract_sha, categories_sha, contract["findings"])
    lines += group_banner("VERSIONS AND DIGESTS") + [""]
    lines += getter("ContractVersion", "Long", "GIVE THE CONTRACT VERSION",
                    "Returns the version of data-contract.json", "The contract version",
                    str(contract["contract_version"]))
    lines += getter("CategoriesVersion", "Long", "GIVE THE CATEGORIES VERSION",
                    "Returns the version of categories.json", "The categories version",
                    str(categories["categories_version"]))
    lines += getter("SourceRegisterVersion", "Long", "GIVE THE SOURCE REGISTER VERSION",
                    "Returns the register version that run.csv must cite",
                    "The source register version", str(contract["source_register_version"]))
    lines += getter("ContractSha256", "String", "GIVE THE CONTRACT DIGEST",
                    "Returns the SHA-256 of data-contract.json, as the run fingerprint uses it",
                    "64 lower-case hexadecimal characters", "CONTRACT_SHA256")
    lines += getter("CategoriesSha256", "String", "GIVE THE CATEGORIES DIGEST",
                    "Returns the SHA-256 of categories.json, as the run fingerprint uses it",
                    "64 lower-case hexadecimal characters", "CATEGORIES_SHA256")
    lines += group_banner("FORMAT AND TYPES") + [""]
    lines += getter("MaxBytes", "Long", "GIVE THE LARGEST FILE SIZE",
                    "Returns the most bytes a file may hold (LCR-TOO-LARGE)", "The limit in bytes",
                    str(fmt["max_bytes"]))
    lines += getter("MaxRecords", "Long", "GIVE THE LARGEST RECORD COUNT",
                    "Returns the most records a file may hold after its header (LCR-TOO-LARGE)",
                    "The limit in records", str(fmt["max_records"]))
    lines += getter("MaxSignificantDigits", "Long", "GIVE THE LARGEST PRECISION",
                    "Returns the most significant digits of an amount (LCR-PRECISION)",
                    "The number of digits", str(fmt["max_significant_digits"]))
    lines += getter("IdMaxLength", "Long", "GIVE THE LONGEST IDENTIFIER",
                    "Returns the most characters of a value of type id (LCR-TYPE)",
                    "The number of characters", "64")
    lines += getter("TextMaxLength", "Long", "GIVE THE LONGEST TEXT",
                    "Returns the most characters of a value of type text (LCR-LENGTH)",
                    "The number of characters", str(types["text"]["max_length"]))
    lines += getter("IntegerMin", "Long", "GIVE THE SMALLEST INTEGER",
                    "Returns the smallest value of type integer (LCR-RANGE)", "The value",
                    str(types["integer"]["min"]))
    lines += getter("IntegerMax", "Long", "GIVE THE LARGEST INTEGER",
                    "Returns the largest value of type integer (LCR-RANGE)", "The value",
                    str(types["integer"]["max"]))
    lines += getter("AmountMin", "String", "GIVE THE SMALLEST AMOUNT",
                    "Returns the smallest value of type amount, as decimal text (LCR-RANGE)",
                    "The value as text", vba_string(types["amount"]["min"]))
    lines += getter("DateMin", "String", "GIVE THE EARLIEST DATE",
                    "Returns the earliest value of type date, as YYYY-MM-DD (LCR-RANGE)",
                    "The date as text", vba_string(types["date"]["min"]))
    lines += getter("DateMax", "String", "GIVE THE LATEST DATE",
                    "Returns the latest value of type date, as YYYY-MM-DD (LCR-RANGE)",
                    "The date as text", vba_string(types["date"]["max"]))
    lines += getter("FlagValues", "String", "GIVE THE VALUES OF A FLAG",
                    "Returns the values of type flag, each between two bars (LCR-ALLOWED)",
                    "The values, as \"|Y|N|\"",
                    vba_string("|" + "|".join(types["flag"]["allowed"]) + "|"))
    lines += getter("FindingCodes", "String", "GIVE THE FINDING CODES",
                    "Returns every finding code of the contract, each between two bars",
                    "The codes, as \"|LCR-ENCODING|...|\"", "FINDING_CODES")
    lines += group_banner("FILES AND COLUMNS") + [""]
    lines += file_procedures(contract)
    lines += group_banner("PROFILES AND CATEGORIES") + [""]
    lines += profile_procedures(contract, categories)
    for profile, data in categories["profiles"].items():
        lines += loader(profile, data)
    lines += helpers()
    # As tools/check_source.py counts it: the whole line, string literals included.
    long_lines = [line for line in lines if len(line) > 120]
    if long_lines:
        raise ContractError(f"generated lines longer than 120 characters: {long_lines[:2]}")
    return "\n".join(lines) + "\n"


def generate(root: Path) -> str:
    contract_bytes = (root / CONTRACT).read_bytes()
    categories_bytes = (root / CATEGORIES).read_bytes()
    return render(json.loads(contract_bytes), json.loads(categories_bytes),
                  hashlib.sha256(contract_bytes).hexdigest(),
                  hashlib.sha256(categories_bytes).hexdigest())


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=ROOT)
    parser.add_argument("--check", action="store_true",
                        help="write nothing; fail when the module differs from what the files generate")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    try:
        text = generate(root)
    except (ContractError, KeyError, OSError, ValueError) as error:
        print(f"FAIL: {error}")
        print("vba-contract-module: FAIL")
        return 1
    target = root / MODULE
    if args.check:
        current = target.read_bytes().replace(b"\r\n", b"\n") if target.is_file() else b""
        if current != text.encode("ascii"):
            print(f"FAIL: {MODULE.as_posix()} differs from what {CONTRACT.as_posix()} and "
                  f"{CATEGORIES.as_posix()} generate: run python tools/build_contract_vba.py")
            print("vba-contract-module: FAIL")
            return 1
        print(f"vba-contract-module: PASS ({MODULE.as_posix()} equals what the contract and its "
              "categories generate; static check, nothing compiled or run)")
        return 0
    target.write_bytes(text.replace("\n", "\r\n").encode("ascii"))
    print(f"written {MODULE.as_posix()}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

#!/usr/bin/env python3
"""Write the input sheets of a K-LCR workbook out as run.csv, assets.csv and flows.csv.

This is the Python statement of the sheet route that src/host/excel/LCR_Excel_Sheets.bas
implements: the Run sheet gives run.csv, HQLA gives assets.csv, Outflows and Inflows give
flows.csv with the direction of their sheet. tools/check_excel_run.py and tools/run_lo_test.py
validate the files it writes with tools/check_contract.py and compare the outcome with the
workbook's, so that the VBA's writing of numbers and dates, without the Windows locale, is
checked against a second implementation.

Usage: python tools/sheet_route.py WORKBOOK FOLDER
"""

from __future__ import annotations

import datetime
import sys
from collections.abc import Sequence
from pathlib import Path
from typing import Any

RUN_SHEET, ASSETS_SHEET, OUTFLOWS_SHEET, INFLOWS_SHEET = "Run", "HQLA", "Outflows", "Inflows"
RUN_FIRST_ROW, RUN_NAME_COL, RUN_VALUE_COL = 6, 3, 5
HEADER_ROW, FIRST_ROW, FIRST_COL = 4, 5, 3
DIRECTION = "direction"
FILES = {"run": "run.csv", "assets": "assets.csv", "flows": "flows.csv"}


def number_text(value: float) -> str:
    """A number as Str$ gives it, at 15 significant digits, written with a point and no exponent."""
    text = f"{value:.15g}"
    sign = ""
    if text.startswith("-"):
        sign, text = "-", text[1:]
    mantissa, _, exponent = text.partition("e")
    power = int(exponent) if exponent else 0
    whole, _, fraction = mantissa.partition(".")
    digits = whole + fraction
    integer_length = len(whole) + power
    if integer_length <= 0:
        result = "0." + "0" * -integer_length + digits
    elif integer_length >= len(digits):
        result = digits + "0" * (integer_length - len(digits))
    else:
        result = digits[:integer_length] + "." + digits[integer_length:]
    if "." in result:
        result = result.rstrip("0").rstrip(".")
    while len(result) > 1 and result[0] == "0" and result[1] != ".":
        result = result[1:]
    return sign + result


def cell_text(value: Any) -> str:
    """The text a cell value is written as, as LCR_Excel_Sheets_CellText writes it."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, str):
        return value
    if isinstance(value, datetime.datetime):
        text = value.strftime("%Y-%m-%d")
        if value.time() != datetime.time(0, 0):
            text += value.strftime("T%H:%M:%S")
        return text
    if isinstance(value, datetime.date):
        return value.isoformat()
    if isinstance(value, (int, float)):
        return number_text(float(value))
    return str(value)


def csv_field(text: str) -> str:
    if any(c in text for c in ';"\r\n'):
        return '"' + text.replace('"', '""') + '"'
    return text


def run_text(sheet: Any) -> str:
    names: list[str] = []
    values: list[str] = []
    row = RUN_FIRST_ROW
    while name := cell_text(sheet.cell(row, RUN_NAME_COL).value):
        names.append(csv_field(name))
        values.append(csv_field(cell_text(sheet.cell(row, RUN_VALUE_COL).value)))
        row += 1
    if not names:
        return "\n"
    return ";".join(names) + "\n" + ";".join(values) + "\n"


def last_header_column(sheet: Any) -> int:
    last = FIRST_COL - 1
    for column in range(FIRST_COL, sheet.max_column + 1):
        if sheet.cell(HEADER_ROW, column).value is not None:
            last = column
    return last


def last_row(sheet: Any, last_col: int) -> int:
    last = HEADER_ROW
    for column in range(FIRST_COL, last_col + 1):
        for row in range(sheet.max_row, last, -1):
            if sheet.cell(row, column).value is not None:
                last = row
                break
    return last


def table_text(sheets: Sequence[Any], direction: str, directions: Sequence[str]) -> str:
    """One file from one or more sheets, as LCR_Excel_Sheets_TableText writes it."""
    last_cols = [last_header_column(s) for s in sheets]
    names: list[str] = [DIRECTION] if direction else []
    sources: list[list[int]] = [[0] * len(sheets)] if direction else []
    first = len(names)
    for index, sheet in enumerate(sheets):
        for offset in range(1, last_cols[index] - FIRST_COL + 2):
            name = cell_text(sheet.cell(HEADER_ROW, FIRST_COL + offset - 1).value)
            if not name:
                continue
            match = next((c for c in range(first, len(names)) if names[c] == name and sources[c][index] == 0),
                         None)
            if match is None:
                names.append(name)
                sources.append([0] * len(sheets))
                match = len(names) - 1
            sources[match][index] = offset
    lines = [";".join(csv_field(n) for n in names)]
    for index, sheet in enumerate(sheets):
        if not names:
            break
        for row in range(FIRST_ROW, last_row(sheet, last_cols[index]) + 1):
            fields = [cell_text(sheet.cell(row, FIRST_COL + source[index] - 1).value) if source[index] else ""
                      for source in sources]
            if not any(fields[c] for c in range(len(names)) if sources[c][index]):
                continue
            if direction:
                fields[0] = directions[index]
            lines.append(";".join(csv_field(f) for f in fields))
    return "\n".join(lines) + "\n"


def sheet_files(workbook: Any) -> dict[str, bytes]:
    """The bytes of run.csv, assets.csv and flows.csv written from an openpyxl workbook."""
    return {
        "run": run_text(workbook[RUN_SHEET]).encode("utf-8"),
        "assets": table_text([workbook[ASSETS_SHEET]], "", [""]).encode("utf-8"),
        "flows": table_text([workbook[OUTFLOWS_SHEET], workbook[INFLOWS_SHEET]], DIRECTION,
                            ["OUTFLOW", "INFLOW"]).encode("utf-8"),
    }


def write_sheet_files(workbook_path: Path, folder: Path) -> dict[str, bytes]:
    """Write the three files of a workbook's input sheets into folder and return their bytes."""
    from openpyxl import load_workbook

    workbook = load_workbook(workbook_path, data_only=True)
    files = sheet_files(workbook)
    folder.mkdir(parents=True, exist_ok=True)
    for key, data in files.items():
        (folder / FILES[key]).write_bytes(data)
    return files


def main(argv: Sequence[str] | None = None) -> int:
    args = list(sys.argv[1:] if argv is None else argv)
    if len(args) != 2:
        print(__doc__.strip().splitlines()[-1], file=sys.stderr)
        return 2
    write_sheet_files(Path(args[0]), Path(args[1]))
    return 0


if __name__ == "__main__":
    sys.exit(main())

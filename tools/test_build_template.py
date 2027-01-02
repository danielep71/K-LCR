"""Tests of the template builder (tools/build_template.py).

They need openpyxl from the hash-locked tool requirements. Without it they are
skipped locally; on GitHub Actions they always run, so a missing openpyxl fails.
"""

from __future__ import annotations

import hashlib
import importlib.util
import os
import re
import tempfile
import unittest
import zipfile
from pathlib import Path

HAS_OPENPYXL = importlib.util.find_spec("openpyxl") is not None or bool(os.environ.get("GITHUB_ACTIONS"))
ROOT = Path(__file__).resolve().parents[1]
TRACKED = ROOT / "src" / "workbook" / "LCR_Template.xlsx"


def parts(path: Path) -> list[tuple[str, str]]:
    """The entries of a package in order, with the SHA-256 of their uncompressed bytes."""
    with zipfile.ZipFile(path) as z:
        return [(info.filename, hashlib.sha256(z.read(info.filename)).hexdigest()) for info in z.infolist()]


def button_problems(path: Path) -> list[str]:
    """What keeps a button from being visible in Excel: an anchor offset past the edge of its column, where Excel
    stops it, or two buttons on the same pixels. A width unit counts 7 px, the fewest Excel draws."""
    found = []
    with zipfile.ZipFile(path) as z:
        for name in sorted(n for n in z.namelist() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)):
            sheet = z.read(name.replace("drawings/drawing", "worksheets/sheet")).decode("utf-8")
            widths = {}
            for column in re.findall(r"<col [^>]*>", sheet):
                value = dict(re.findall(r'(\w+)="([^"]*)"', column))
                widths.update({i: int(float(value["width"]) * 7) for i in range(int(value["min"]), int(value["max"]) + 1)
                               if i < 100})
            spans = []
            for anchor in re.findall(r"<xdr:oneCellAnchor>.*?</xdr:oneCellAnchor>", z.read(name).decode("utf-8"), re.S):
                buttons = re.findall(r'macro="\[0\]!(\w+)".*?<a:off x="(\d+)" y="\d+"/><a:ext cx="(\d+)"', anchor, re.S)
                if not buttons:
                    continue
                column, offset = (int(re.findall(rf"<xdr:{tag}>(\d+)<", anchor)[0]) for tag in ("col", "colOff"))
                if offset // 9525 >= widths[column + 1]:
                    found.append(f"{name}: {buttons[0][0]} is anchored past the edge of its column")
                start = sum(widths[i] for i in range(1, column + 1)) * 9525 + min(offset, widths[column + 1] * 9525)
                spans += [(start + int(x), start + int(x) + int(width), macro) for macro, x, width in buttons]
            spans.sort()
            found += [f"{name}: {second[2]} covers {first[2]}" for first, second in zip(spans, spans[1:], strict=False)
                      if second[0] < first[1]]
    return found


@unittest.skipUnless(HAS_OPENPYXL, "openpyxl is not installed (tools/requirements-quality-ci.txt)")
class TemplateTests(unittest.TestCase):
    def setUp(self) -> None:
        import build_template

        self.builder = build_template
        directory = tempfile.TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        self.scratch = Path(directory.name)

    def build(self, name: str) -> Path:
        target = self.scratch / name
        self.builder.build(target)
        return target

    def test_a_rebuild_gives_the_parts_of_the_tracked_template(self) -> None:
        self.assertEqual(parts(self.build("rebuilt.xlsx")), parts(TRACKED))

    def test_two_builds_give_the_same_bytes(self) -> None:
        first, second = (hashlib.sha256(self.build(n).read_bytes()).hexdigest() for n in ("a.xlsx", "b.xlsx"))
        self.assertEqual(first, second)

    def test_openpyxl_writes_with_the_standard_library(self) -> None:
        import openpyxl.xml

        self.assertFalse(openpyxl.xml.LXML)

    def test_the_package_has_fixed_dates_and_no_author(self) -> None:
        with zipfile.ZipFile(self.build("t.xlsx")) as z:
            self.assertEqual({info.date_time for info in z.infolist()}, {self.builder.ENTRY_DATE})
            core = z.read("docProps/core.xml").decode("utf-8")
            names = z.namelist()
        self.assertNotIn("creator", core)
        self.assertNotIn("dcterms:created", core)
        self.assertFalse([n for n in names if "vbaProject" in n or n.startswith("docMetadata/")])

    def test_no_button_covers_another_in_excel(self) -> None:
        self.assertEqual(button_problems(TRACKED), [])

    def test_buttons_anchored_one_by_one_to_a_column_are_reported(self) -> None:
        path = self.scratch / "apart.xlsx"
        anchor = ('<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>{0}</xdr:colOff></xdr:from>'
                  '<xdr:sp macro="[0]!{1}"><a:off x="0" y="0"/><a:ext cx="1219200" cy="1"/></xdr:sp></xdr:oneCellAnchor>')
        with zipfile.ZipFile(path, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", '<col min="1" max="1" width="11.75"/>')
            z.writestr("xl/drawings/drawing1.xml", anchor.format(76200, "RunLCR") + anchor.format(1409700, "ClearOutputs"))
        self.assertEqual(button_problems(path), [
            "xl/drawings/drawing1.xml: ClearOutputs is anchored past the edge of its column",
            "xl/drawings/drawing1.xml: ClearOutputs covers RunLCR"])

    def test_the_default_font_drops_the_scheme_whatever_the_spacing(self) -> None:
        for scheme in ('<scheme val="minor"/>', '<scheme val="minor" />'):
            with self.subTest(scheme=scheme):
                styles = f'<fonts><font><name val="Calibri"/>{scheme}</font><font>{scheme}</font></fonts>'
                self.assertEqual(self.builder.default_font(styles),
                                 f'<fonts><font><name val="Aptos"/></font><font>{scheme}</font></fonts>')


if __name__ == "__main__":
    unittest.main()

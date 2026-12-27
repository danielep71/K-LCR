"""The Windows launchers in tools/ against the PowerShell scripts they start.

Each tools/*.cmd names one script beside it and passes it parameters. These
tests read the files as text: a parameter the script does not declare, a
missing script or a launcher that drops its arguments fails here, without
Windows. Nothing here runs a launcher.
"""

from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
TOOLS = ROOT / "tools"

SCRIPT_LINE = re.compile(r'^set "SCRIPT=%~dp0([A-Za-z0-9-]+\.ps1)"\r?$', re.M)
PARAMETER = re.compile(r"\[(?:switch|string|int)\]\$([A-Za-z]+)")
CALL = re.compile(r'^powershell\.exe .*-File "%SCRIPT%"(.*)$', re.M)
SET_VALUE = re.compile(r'set "[A-Z]+=(-[^"]*)"')
SWITCH = re.compile(r"(?<![\w%])-([A-Za-z]+)")


def declared(script: str) -> set[str]:
    """The parameters of a script's param block."""
    block = script.split("param(", 1)[1].split("\n)", 1)[0]
    return set(PARAMETER.findall(block))


def passed(launcher: str) -> set[str]:
    """The parameters a launcher passes: on its call line and in the
    variables it puts on that line (such as BUILD or QUICK)."""
    calls = CALL.findall(launcher)
    values = calls + SET_VALUE.findall(launcher)
    names: set[str] = set()
    for value in values:
        names.update(SWITCH.findall(value))
    return names


def undeclared(launcher: str, script: str) -> set[str]:
    return passed(launcher) - declared(script)


class LauncherTests(unittest.TestCase):
    def launchers(self) -> dict[str, str]:
        found = {path.name: path.read_text(encoding="ascii") for path in sorted(TOOLS.glob("*.cmd"))}
        self.assertGreaterEqual(len(found), 4)
        return found

    def test_each_launcher_names_an_existing_script(self) -> None:
        for name, text in self.launchers().items():
            with self.subTest(launcher=name):
                match = SCRIPT_LINE.search(text)
                self.assertIsNotNone(match, "no SCRIPT line")
                assert match is not None
                self.assertTrue((TOOLS / match.group(1)).is_file(), match.group(1))
                self.assertIn('if not exist "%SCRIPT%"', text)
                self.assertEqual(len(CALL.findall(text)), 1, "one call of the script")
                self.assertRegex(text, r"exit /b %RC%\r?\n?$")

    def test_each_parameter_passed_is_declared(self) -> None:
        for name, text in self.launchers().items():
            with self.subTest(launcher=name):
                match = SCRIPT_LINE.search(text)
                assert match is not None
                script = (TOOLS / match.group(1)).read_text(encoding="ascii")
                self.assertEqual(undeclared(text, script), set())

    def test_an_undeclared_parameter_fails(self) -> None:
        launcher = 'set "BUILD=-Mode Development -Rebuild"\npowershell.exe -File "%SCRIPT%" -Force %BUILD%\n'
        script = "param(\n    [string]$Mode,\n    [switch]$Force\n)\n"
        self.assertEqual(undeclared(launcher, script), {"Rebuild"})

    def test_sync_builds_a_development_workbook_without_a_dropped_one(self) -> None:
        text = self.launchers()["Sync-KLCR-VBA.cmd"]
        self.assertIn(r'set "WORKBOOK=%CD%\test-results\K-LCR_Development.xlsm"', text)
        self.assertIn('set "BUILD=-Mode Development -FromTemplate -IncludeSheets"', text)
        self.assertIn("%BUILD%", CALL.findall(text)[0])

    def test_excel_run_passes_its_arguments(self) -> None:
        call = CALL.findall(self.launchers()["Run-KLCR-ExcelEvidence.cmd"])[0]
        self.assertIn("-AllowVbomAccess %*", call)

    def test_verify_passes_the_branch_and_the_mode(self) -> None:
        text = self.launchers()["Verify-KLCR-Branch.cmd"]
        call = CALL.findall(text)[0]
        self.assertIn('-Branch "%BRANCH%"', call)
        self.assertIn("%QUICK%", call)
        self.assertIn('set "QUICK=-Quick"', text)

    def test_launchers_and_scripts_are_ascii_and_checked_out_with_crlf(self) -> None:
        attributes = (ROOT / ".gitattributes").read_text(encoding="utf-8")
        self.assertRegex(attributes, r"(?m)^\*\.cmd\s+text eol=crlf$")
        self.assertRegex(attributes, r"(?m)^\*\.ps1\s+text eol=crlf$")
        for path in [*TOOLS.glob("*.cmd"), *TOOLS.glob("*.ps1")]:
            with self.subTest(file=path.name):
                path.read_bytes().decode("ascii")


if __name__ == "__main__":
    unittest.main()

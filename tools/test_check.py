"""Tests for the repository integrity runner (tools/check.py)."""

from __future__ import annotations

import contextlib
import importlib.util
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import tomllib
import unittest
from pathlib import Path
from typing import Any
from unittest import mock

import check

MISSING_TOOL = "k-lcr-tool-that-does-not-exist"


def gate(name: str, code: int) -> check.Gate:
    return check.Gate(name, "python", (sys.executable, "-c", f"raise SystemExit({code})"))


def result(status: str) -> check.Result:
    return check.Result("gate", status, "")


class OverallStatusTests(unittest.TestCase):
    def status(self, *statuses: str, ci: bool = False, dirty: bool = False,
               allow_missing: bool = False) -> str:
        return check.overall_status([result(s) for s in statuses], ci=ci, dirty=dirty,
                                    allow_missing=allow_missing)

    def test_all_pass(self) -> None:
        self.assertEqual(self.status("pass", "pass"), "pass")

    def test_any_failure_fails(self) -> None:
        self.assertEqual(self.status("pass", "fail"), "fail")
        self.assertEqual(self.status("fail", "not-run", allow_missing=True), "fail")

    def test_not_run_is_never_pass(self) -> None:
        self.assertEqual(self.status("pass", "not-run"), "fail")
        self.assertEqual(self.status("pass", "not-run", allow_missing=True), "incomplete")

    def test_ci_requires_every_tool_and_a_clean_tree(self) -> None:
        self.assertEqual(self.status("pass", "not-run", ci=True, allow_missing=True), "fail")
        self.assertEqual(self.status("pass", ci=True, dirty=True), "fail")
        self.assertEqual(self.status("pass", ci=False, dirty=True), "pass")


class RunGatesTests(unittest.TestCase):
    def test_outcomes_and_logs(self) -> None:
        gates = [gate("ok", 0), gate("bad", 3), check.Gate("absent", MISSING_TOOL, (MISSING_TOOL,))]
        with tempfile.TemporaryDirectory() as directory, contextlib.redirect_stdout(io.StringIO()):
            output = Path(directory)
            results = check.run_gates(gates, output, output)
            self.assertEqual([r.status for r in results], ["pass", "fail", "not-run"])
            self.assertEqual(results[1].detail, "exit 3")
            self.assertIn("not installed", (output / "absent.log").read_text(encoding="utf-8"))
            self.assertEqual(sorted(p.name for p in output.iterdir()),
                             ["absent.log", "bad.log", "ok.log"])

    def test_probe_outcome_is_used(self) -> None:
        probe = check.Gate("probe", "python", probe=lambda root, scratch: (1, "rejected"))
        with tempfile.TemporaryDirectory() as directory, contextlib.redirect_stdout(io.StringIO()):
            output = Path(directory)
            self.assertEqual(check.run_gates([probe], output, output)[0].status, "fail")
            self.assertEqual((output / "probe.log").read_text(encoding="utf-8"), "rejected")


class MainTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name)
        for args in (("init", "-q", "--template="), ("config", "user.email", "test@example.invalid"),
                     ("config", "user.name", "Test"), ("config", "commit.gpgsign", "false")):
            subprocess.run(["git", "-C", str(self.root), *args], check=True)
        (self.root / ".gitignore").write_text("test-results/\n", encoding="utf-8")
        subprocess.run(["git", "-C", str(self.root), "add", ".gitignore"], check=True)
        subprocess.run(["git", "-C", str(self.root), "commit", "-q", "-m", "init"], check=True)

    def tearDown(self) -> None:
        self.directory.cleanup()

    def main(self, *argv: str, gates: list[check.Gate]) -> int:
        with contextlib.redirect_stdout(io.StringIO()):
            return check.main(["--root", str(self.root), *argv], gates)

    def report(self) -> dict[str, object]:
        path = self.root / "test-results" / "repository-integrity.json"
        value: dict[str, object] = json.loads(path.read_text(encoding="utf-8"))
        return value

    def test_report_binds_the_candidate(self) -> None:
        self.assertEqual(self.main("--ci", gates=[gate("ok", 0)]), 0)
        report = self.report()
        head = subprocess.run(["git", "-C", str(self.root), "rev-parse", "HEAD"],
                              capture_output=True, text=True, check=True).stdout.strip()
        self.assertEqual(report["candidate_sha"], head)
        self.assertEqual((report["status"], report["mode"], report["dirty"]), ("pass", "ci", False))
        markdown = (self.root / "test-results" / "repository-integrity.md").read_text("utf-8")
        self.assertIn("Status: **PASS**", markdown)
        self.assertIn(head, markdown)

    def test_failing_gate_fails_the_run(self) -> None:
        self.assertEqual(self.main(gates=[gate("ok", 0), gate("bad", 1)]), 1)
        self.assertEqual(self.report()["status"], "fail")

    def test_missing_tool_fails_unless_allowed(self) -> None:
        absent = check.Gate("absent", MISSING_TOOL, (MISSING_TOOL,))
        self.assertEqual(self.main(gates=[absent]), 1)
        self.assertEqual(self.main("--allow-missing", gates=[absent]), 0)
        self.assertEqual(self.report()["status"], "incomplete")
        self.assertEqual(self.report()["tools"], {MISSING_TOOL: "not installed"})

    def test_a_gate_needing_two_tools_is_not_run_when_one_is_missing(self) -> None:
        two = check.Gate("two", "python", (sys.executable, "-c", "pass"), also=(MISSING_TOOL,))
        self.assertEqual(self.main("--allow-missing", gates=[two]), 0)
        self.assertEqual(self.report()["status"], "incomplete")
        tools: Any = self.report()["tools"]
        self.assertEqual(tools[MISSING_TOOL], "not installed")
        self.assertEqual(self.main(gates=[two]), 1)

    def test_missing_tools_are_named_at_the_end(self) -> None:
        absent = check.Gate("absent", MISSING_TOOL, (MISSING_TOOL,))
        with contextlib.redirect_stdout(io.StringIO()) as output:
            check.main(["--root", str(self.root), "--allow-missing"], [absent])
        self.assertIn(f"not run, tools missing: {MISSING_TOOL} (INSTALLATION.md",
                      output.getvalue())

    def test_a_missing_git_stops_before_any_gate(self) -> None:
        which = shutil.which
        with mock.patch("check.shutil.which",
                        side_effect=lambda tool: None if tool == "git" else which(tool)), \
                contextlib.redirect_stdout(io.StringIO()) as output:
            self.assertEqual(check.main(["--root", str(self.root)], [gate("ok", 0)]), 2)
        self.assertIn("git is not installed or not on PATH", output.getvalue())
        self.assertFalse((self.root / "test-results" / "ok.log").exists())

    def test_mypy_is_found_and_run_as_a_module_of_this_python(self) -> None:
        # Not through the mypy.exe launcher, which a Windows policy can refuse (#355).
        with mock.patch("check.shutil.which", return_value=None):
            self.assertEqual(check.available("mypy"),
                             importlib.util.find_spec("mypy") is not None)
        self.assertEqual(check.MYPY, (sys.executable, "-m", "mypy"))

    def test_ci_rejects_a_dirty_tree(self) -> None:
        (self.root / "untracked.txt").write_text("x\n", encoding="utf-8")
        self.assertEqual(self.main("--ci", gates=[gate("ok", 0)]), 1)
        self.assertEqual(self.report()["dirty"], True)

    def test_ci_and_allow_missing_are_exclusive(self) -> None:
        with contextlib.redirect_stderr(io.StringIO()), self.assertRaises(SystemExit):
            self.main("--ci", "--allow-missing", gates=[])


class DefaultGatesTests(unittest.TestCase):
    def test_names_are_unique_and_cover_every_tool(self) -> None:
        gates = check.default_gates()
        self.assertEqual(len({g.name for g in gates}), len(gates))
        self.assertEqual({tool for g in gates for tool in g.tools},
                         {"python", "node", "ruff", "mypy", "actionlint", "pyyaml"})
        issue_config = next(g for g in gates if g.name == "issue-config")
        self.assertIn("node", issue_config.tools)  # it runs labels-sync.mjs
        for g in gates:
            self.assertTrue(bool(g.command) != (g.probe is not None), g.name)

    def test_ruff_and_mypy_cover_every_python_file(self) -> None:
        # Both cover tools/ and tests/, and no tracked Python file lies elsewhere (#234).
        root = Path(__file__).resolve().parents[1]
        folders = ["tools", "tests"]
        ruff = next(g for g in check.default_gates() if g.name == "ruff")
        self.assertEqual(list(ruff.command), ["ruff", "check", "--no-cache", *folders])
        mypy = next(g for g in check.default_gates() if g.name == "mypy")
        self.assertEqual(mypy.command, (sys.executable, "-m", "mypy", "--no-incremental"))
        config = tomllib.loads((root / "pyproject.toml").read_text(encoding="utf-8"))
        self.assertEqual(config["tool"]["mypy"]["files"], folders)
        self.assertIs(config["tool"]["mypy"]["strict"], True)
        tracked = subprocess.run(["git", "ls-files", "-z", "--", "*.py"], cwd=root, check=True,
                                 capture_output=True, text=True).stdout.split("\0")
        outside = [path for path in tracked if path and path.split("/")[0] not in folders]
        self.assertEqual(outside, [])
        self.assertTrue(any(path.startswith("tests/") for path in tracked))


class DocumentedVersionsTests(unittest.TestCase):
    """The Tool versions section of tools/README.md names the pinned versions (#245)."""

    ROOT = Path(__file__).resolve().parents[1]
    PACKAGES = ("ruff", "mypy", "pyyaml", "openpyxl", "types-openpyxl")

    def text(self, path: str) -> str:
        return (self.ROOT / path).read_text(encoding="utf-8")

    def cell(self, tool: str) -> str:
        match = re.search(rf"^\| {re.escape(tool)} \| ([^|]+) \|", self.text("tools/README.md"), re.M)
        self.assertIsNotNone(match, tool)
        assert match is not None
        return match.group(1).strip()

    def test_packages_match_the_lock(self) -> None:
        lock = self.text("tools/requirements-quality-ci.txt")
        pins = dict(re.findall(r"^([a-z0-9-]+)==(\S+) ", lock, re.M))
        expected = [pins[name] for name in self.PACKAGES]
        self.assertEqual(self.cell("Ruff, mypy, PyYAML, openpyxl, types-openpyxl").split(", "),
                         expected)
        command = re.search(r"\(`pip install ([^`]+)`\)", self.text("tools/README.md"))
        assert command is not None
        self.assertEqual(command.group(1).split(),
                         [f"{name}=={pin}" for name, pin in zip(self.PACKAGES, expected)])

    def test_runtimes_match_the_workflows(self) -> None:
        workflows = "".join(path.read_text(encoding="utf-8")
                            for path in sorted((self.ROOT / ".github/workflows").glob("*.y*ml")))
        for tool, key in (("Python", "python-version"), ("Node.js", "node-version")):
            with self.subTest(tool=tool):
                self.assertEqual(set(re.findall(rf'{key}: "([^"]+)"', workflows)),
                                 {self.cell(tool).split()[0]})
        integrity = self.text(".github/workflows/repository-integrity.yml")
        self.assertEqual(set(re.findall(r"actionlint[-_]v?([0-9]+\.[0-9]+\.[0-9]+)", integrity)),
                         {self.cell("actionlint")})


if __name__ == "__main__":
    unittest.main()

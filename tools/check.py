#!/usr/bin/env python3
"""Run the repository integrity checks locally and in CI; no Excel required."""

from __future__ import annotations

import argparse
import importlib.util
import json
import os
import shutil
import subprocess
import sys
import tempfile
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any

SCOPE = ("Repository tooling, Python lint and types, labels, issue forms, tracked text, "
         "workflow syntax and invariants, input and parameter contracts, registered test cases, "
         "VBA static checks and component manifest, binary files, changelog and release state; "
         "no VBA compilation, no Excel execution and no validated LCR calculation.")


@dataclass(frozen=True)
class Gate:
    """One named check: a command, or a probe that returns its own outcome."""

    name: str
    tool: str
    command: tuple[str, ...] = ()
    probe: Callable[[Path, Path], tuple[int, str]] | None = None
    also: tuple[str, ...] = ()  # further tools the command needs: a missing one is NOT RUN

    @property
    def tools(self) -> tuple[str, ...]:
        return (self.tool, *self.also)


@dataclass(frozen=True)
class Result:
    name: str
    status: str  # "pass", "fail" or "not-run"
    detail: str


def label(status: str) -> str:
    return status.upper().replace("-", " ")


# mypy runs as a module of this Python, not through the mypy.exe launcher that
# pip writes: a security policy on Windows can refuse to start that launcher,
# which is unique to each installation, with "Access is denied" (#355).
MYPY = (sys.executable, "-m", "mypy")


def run(command: Sequence[str], root: Path, stdin: str | None = None) -> tuple[int, str]:
    try:
        completed = subprocess.run(
            list(command),
            cwd=root,
            input=stdin,
            capture_output=True,
            text=True,
            check=False,
        )
    except OSError as error:
        return 2, str(error)
    return completed.returncode, completed.stdout + completed.stderr


def ruff_complexity_probe(root: Path, scratch: Path) -> tuple[int, str]:
    """Prove the complexity ceiling is active: complexity 15 passes and 16 fails."""

    def source(branches: int) -> str:
        body = "".join(f"    if x == {i}:\n        return {i}\n" for i in range(branches - 1))
        return f"def probe(x: int) -> int:\n{body}    return -1\n"

    command = ["ruff", "check", "--no-cache", "--select", "C901",
               "--stdin-filename", "tools/complexity_probe.py", "-"]
    ok_code, ok_log = run(command, root, source(15))
    bad_code, bad_log = run(command, root, source(16))
    log = f"complexity 15 (expected pass):\n{ok_log}\ncomplexity 16 (expected fail):\n{bad_log}"
    rejected = bad_code != 0 and "is too complex (16 > 15)" in bad_log
    return (0 if ok_code == 0 and rejected else 1), log


def mypy_strict_probe(root: Path, scratch: Path) -> tuple[int, str]:
    """Prove strict mode is active: an unannotated function is rejected."""
    probe = scratch / "strict_probe.py"
    probe.write_text("def probe(value: int) -> int:\n    return value\n", encoding="utf-8")
    ok_code, ok_log = run([*MYPY, "--no-pretty", "--no-incremental", str(probe)], root)
    probe.write_text("def probe(value):\n    return value\n", encoding="utf-8")
    bad_code, bad_log = run([*MYPY, "--no-pretty", "--no-incremental", str(probe)], root)
    log = f"annotated (expected pass):\n{ok_log}\nunannotated (expected fail):\n{bad_log}"
    rejected = bad_code != 0 and "[no-untyped-def]" in bad_log
    return (0 if ok_code == 0 and rejected else 1), log


def default_gates() -> list[Gate]:
    python = sys.executable
    return [
        Gate("tool-tests", "python",
             (python, "-m", "unittest", "discover", "-s", "tools", "-p", "test_*.py")),
        Gate("labels-sync-self-test", "node",
             ("node", ".github/scripts/labels-sync.mjs", "--self-test")),
        Gate("labels-manifest", "node",
             ("node", ".github/scripts/labels-sync.mjs", "--mode", "validate")),
        Gate("labels-drift-self-test", "node",
             ("node", ".github/scripts/labels-drift.mjs", "--self-test")),
        Gate("issue-config", "pyyaml", (python, "tools/check_issues.py", "--check-config"),
             also=("node",)),
        Gate("format-fixtures", "python", (python, "tools/check_files.py", "--self-test")),
        Gate("tracked-text", "python", (python, "tools/check_files.py")),
        Gate("ruff", "ruff", ("ruff", "check", "--no-cache", "tools", "tests")),
        Gate("ruff-complexity-probe", "ruff", probe=ruff_complexity_probe),
        Gate("mypy", "mypy", (*MYPY, "--no-incremental")),
        Gate("mypy-strict-probe", "mypy", probe=mypy_strict_probe),
        Gate("actionlint", "actionlint", ("actionlint", "-no-color")),
        Gate("workflow-invariants", "pyyaml", (python, "tools/check_workflows.py")),
        Gate("data-contract", "python", (python, "tools/check_contract.py", "--check-fixtures")),
        Gate("vba-contract-module", "python", (python, "tools/build_contract_vba.py", "--check")),
        Gate("parameter-result-contract", "python", (python, "tools/check_parameters.py", "--check-fixtures")),
        Gate("test-cases", "python", (python, "tools/check_test_cases.py")),
        Gate("vba-conditionals", "python", (python, "tools/check_vba_conditionals.py")),
        Gate("vba-jumps", "python", (python, "tools/check_vba_jumps.py")),
        Gate("vba-dynamic", "python", (python, "tools/check_vba_dynamic.py")),
        Gate("vba-manifest", "python", (python, "tools/check_vba_manifest.py")),
        Gate("binaries", "python", (python, "tools/check_binaries.py")),
        Gate("changelog", "python",
             (python, "tools/check_changelog.py", "--repository", "danielep71/K-LCR")),
    ]


def available(tool: str) -> bool:
    if tool == "mypy":
        return importlib.util.find_spec("mypy") is not None
    if tool == "pyyaml":
        # On GitHub Actions the gate runs anyway, so a missing PyYAML fails it.
        return importlib.util.find_spec("yaml") is not None or bool(os.environ.get("GITHUB_ACTIONS"))
    return tool == "python" or shutil.which(tool) is not None


def tool_versions(gates: Sequence[Gate], root: Path) -> dict[str, str]:
    flags = {"python": "--version", "node": "--version", "ruff": "--version",
             "actionlint": "-version"}
    versions: dict[str, str] = {}
    for tool in sorted({tool for gate in gates for tool in gate.tools}):
        if not available(tool):
            versions[tool] = "not installed"
            continue
        if tool == "pyyaml":
            code, log = run([sys.executable, "-c", "import yaml; print('PyYAML', yaml.__version__)"],
                            root)
        elif tool == "mypy":
            code, log = run([*MYPY, "--version"], root)
        else:
            executable = sys.executable if tool == "python" else tool
            code, log = run([executable, flags.get(tool, "--version")], root)
        lines = log.strip().splitlines()
        versions[tool] = lines[0] if code == 0 and lines else f"unknown (exit {code})"
    return versions


def run_gates(gates: Sequence[Gate], root: Path, output: Path) -> list[Result]:
    results = []
    with tempfile.TemporaryDirectory(prefix="probe-", dir=output) as scratch:
        for gate in gates:
            gone = next((tool for tool in gate.tools if not available(tool)), None)
            if gone is not None:
                code, log = -1, f"{gone} is not installed, or not on PATH"
            elif gate.probe is not None:
                code, log = gate.probe(root, Path(scratch))
            else:
                code, log = run(gate.command, root)
            (output / f"{gate.name}.log").write_text(log, encoding="utf-8", newline="\n")
            status = "not-run" if code == -1 else ("pass" if code == 0 else "fail")
            detail = f"{gone} not available" if gone else f"exit {code}"
            results.append(Result(gate.name, status, detail))
            print(f"{gate.name}: {label(status)}", flush=True)
            if status == "fail":
                print(log, flush=True)
    return results


def overall_status(results: Sequence[Result], *, ci: bool, dirty: bool,
                   allow_missing: bool) -> str:
    """PASS needs every gate to pass; a gate that did not run is never a PASS."""
    if any(result.status == "fail" for result in results) or (ci and dirty):
        return "fail"
    if any(result.status == "not-run" for result in results):
        return "incomplete" if allow_missing and not ci else "fail"
    return "pass"


def git(root: Path, *args: str) -> str:
    return subprocess.run(["git", "-C", str(root), *args], capture_output=True,
                          text=True, check=True).stdout


def render_markdown(report: dict[str, Any]) -> str:
    lines = [
        "# Repository integrity",
        "",
        f"Status: **{label(report['status'])}**",
        "",
        f"Candidate: `{report['candidate_sha']}`; mode: `{report['mode']}`; "
        f"dirty: `{report['dirty']}`",
        "",
        report["scope"],
        "",
        "| Gate | Result | Detail |",
        "| --- | --- | --- |",
    ]
    lines += [f"| `{c['name']}` | {label(c['status'])} | {c['detail']} |"
              for c in report["checks"]]
    lines += ["", "| Tool | Version |", "| --- | --- |"]
    lines += [f"| {tool} | {version} |" for tool, version in report["tools"].items()]
    return "\n".join(lines) + "\n"


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    parser.add_argument("--output-dir", type=Path, default=Path("test-results"))
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--ci", action="store_true",
                      help="require a clean checkout and every tool")
    mode.add_argument("--allow-missing", action="store_true",
                      help="report gates whose tool is missing as NOT RUN and exit 0 "
                           "with status INCOMPLETE (never PASS)")
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None, gates: Sequence[Gate] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    output = (root / args.output_dir).resolve()
    output.mkdir(parents=True, exist_ok=True)
    selected = list(default_gates() if gates is None else gates)
    if shutil.which("git") is None:
        print("git is not installed or not on PATH: the checks read the commit and the "
              "working tree with it (INSTALLATION.md, Developer setup)", flush=True)
        return 2
    sha = git(root, "rev-parse", "HEAD").strip()
    dirty = bool(git(root, "status", "--porcelain", "--untracked-files=normal"))
    results = run_gates(selected, root, output)
    status = overall_status(results, ci=args.ci, dirty=dirty, allow_missing=args.allow_missing)
    if args.ci and dirty:
        print("working tree is dirty: --ci requires a clean checkout", flush=True)
    missing = sorted({r.detail.removesuffix(" not available") for r in results
                      if r.status == "not-run"})
    if missing:
        print(f"not run, tools missing: {', '.join(missing)} (INSTALLATION.md, "
              "Developer setup)", flush=True)
    report: dict[str, Any] = {
        "schema_version": 1,
        "candidate_sha": sha,
        "dirty": dirty,
        "mode": "ci" if args.ci else "local",
        "status": status,
        "scope": SCOPE,
        "checks": [{"name": r.name, "status": r.status, "detail": r.detail} for r in results],
        "tools": tool_versions(selected, root),
    }
    (output / "repository-integrity.json").write_text(
        json.dumps(report, indent=2, sort_keys=True) + "\n", encoding="utf-8", newline="\n")
    (output / "repository-integrity.md").write_text(
        render_markdown(report), encoding="utf-8", newline="\n")
    print(f"repository-integrity: {label(status)} ({SCOPE})", flush=True)
    return 0 if status in ("pass", "incomplete") else 1


if __name__ == "__main__":
    raise SystemExit(main())

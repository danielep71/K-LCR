#!/usr/bin/env python3
"""Check issue metadata, start and target end dates and dependency status that issue forms cannot enforce.

Read-only: the check never changes an issue. It reports findings for
me to resolve by hand (docs/GOVERNANCE.md, Issues).
"""

from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.error
import urllib.request
from collections import Counter
from collections.abc import Collection, Iterable, Mapping, Sequence
from dataclasses import dataclass
from datetime import date
from pathlib import Path
from typing import Any

import check_workflows

PRIORITIES = ("P1", "P2", "P3")
BLOCKED = "blocked"
FORM_PRIORITIES = {"bug.yml": "P2", "enhancement.yml": "P3", "documentation.yml": "P3"}
DEPENDENCY_STATUS_WORDS = re.compile(r"block|ready|waiting|depend|on[ -]hold|prerequisite", re.I)
HEADING = re.compile(r"^#{2,3}\s+(.*)$")
EXTERNAL = re.compile(r"^\s*(?:[-*]\s*)?external condition:\s*\S", re.I)
GOVERNANCE = Path("docs/GOVERNANCE.md")
DEPENDABOT = Path(".github/dependabot.yml")
# The tables of the Issues section of GOVERNANCE.md that explain the labels.
LABEL_TABLES = {"| Priority | Use |", "| Label | Use |"}
TABLE_LABEL = re.compile(r"^\|\s*`([^`]+)`\s*\|")
# The Planning line triage writes, "- Target end date: 2026-11-13 (Europe/Rome)";
# the list marker and bold are optional. It takes precedence over the form field.
PLANNED_TARGET = re.compile(r"^\s*(?:[-*]\s*)?\**target end date\**:\**\s*(.*?)\s*$", re.I)
# The same for the start date, "- Start date: 2026-11-02 (Europe/Rome)".
PLANNED_START = re.compile(r"^\s*(?:[-*]\s*)?\**start date\**:\**\s*(.*?)\s*$", re.I)
ROME_SUFFIX = re.compile(r"\s*\(Europe/Rome\)$", re.I)
# Fields every issue form must have; start_date and target_end_date carry the dates.
FORM_FIELDS = ("acceptance", "validation", "dependencies", "start_date", "target_end_date")
API = "https://api.github.com"


@dataclass(frozen=True)
class Issue:
    number: int
    state: str  # "open" or "closed"
    labels: tuple[str, ...]
    assignees: tuple[str, ...]
    milestone: str | None
    body: str
    milestone_state: str = "open"
    # The date part of the milestone's due_on (UTC), or None without a due date.
    milestone_due: str | None = None


@dataclass(frozen=True)
class Finding:
    number: int
    rule: str
    message: str


def normalized(body: str) -> str:
    """Use LF line endings: issues edited in a browser are saved with CRLF."""
    return body.replace("\r\n", "\n").replace("\r", "\n")


def issue_from_api(item: Mapping[str, Any]) -> Issue:
    milestone = item.get("milestone")
    return Issue(
        number=int(item["number"]),
        state=str(item["state"]).lower(),
        labels=tuple(str(label["name"]) for label in item.get("labels", [])),
        assignees=tuple(str(user["login"]) for user in item.get("assignees", [])),
        milestone=str(milestone["title"]) if milestone else None,
        body=normalized(str(item.get("body") or "")),
        milestone_state=str(milestone.get("state") or "open").lower() if milestone else "open",
        milestone_due=str(milestone["due_on"])[:10] if milestone and milestone.get("due_on") else None,
    )


def dependency_section(body: str) -> list[str] | None:
    """Return the lines of the issue's dependency section, or None if it has none."""
    lines = body.splitlines()
    for index, line in enumerate(lines):
        match = HEADING.match(line)
        if match and "dependencies" in match.group(1).lower():
            section = []
            for following in lines[index + 1:]:
                if HEADING.match(following):
                    break
                section.append(following)
            return section
    return None


def references(lines: Iterable[str], repository: str, own: int) -> set[int]:
    url = re.compile(rf"github\.com/{re.escape(repository)}/issues/(\d+)", re.I)
    found: set[int] = set()
    for line in lines:
        found.update(int(n) for n in re.findall(r"(?<![\w/&])#(\d+)\b", line))
        found.update(int(n) for n in url.findall(line))
    found.discard(own)
    return found


def metadata_findings(issue: Issue, assignee: str) -> list[Finding]:
    findings = []
    if assignee not in issue.assignees:
        findings.append(Finding(issue.number, "assignee", f"is not assigned to {assignee}"))
    priorities = [label for label in issue.labels if label in PRIORITIES]
    if len(priorities) != 1:
        found = ", ".join(priorities) or "none"
        findings.append(Finding(issue.number, "priority",
                                f"needs exactly one of P1/P2/P3 (found: {found})"))
    if "P1" in priorities and "bug" not in issue.labels:
        findings.append(Finding(issue.number, "p1-reserved",
                                "has P1 without bug: P1 is reserved for confirmed calculation bugs"))
    if not issue.milestone:
        findings.append(Finding(issue.number, "milestone", "has no milestone"))
    elif issue.milestone_state != "open":
        findings.append(Finding(issue.number, "milestone",
                                f"belongs to the closed milestone {issue.milestone!r}: "
                                "move it to an open milestone"))
    return findings


def target_end_dates(body: str) -> list[str]:
    """The target end dates the body states, without the "(Europe/Rome)" suffix."""
    return stated_dates(body, PLANNED_TARGET, "target end date")


def start_dates(body: str) -> list[str]:
    """The start dates the body states, without the "(Europe/Rome)" suffix."""
    return stated_dates(body, PLANNED_START, "start date")


def stated_dates(body: str, planned_line: re.Pattern[str], name: str) -> list[str]:
    """The dates of one kind that the body states, without the "(Europe/Rome)" suffix.

    Every Planning line counts, and when there is one the form field is ignored:
    triage may change the reporter's date. Otherwise the first non-empty line
    under the form's heading of that name counts; an empty field yields "".
    """
    lines = normalized(body).split("\n")
    planned = [match.group(1) for line in lines if (match := planned_line.match(line))]
    if not planned:
        for index, line in enumerate(lines):
            heading = HEADING.match(line)
            if heading and name in heading.group(1).lower():
                value = ""
                for following in lines[index + 1:]:
                    if HEADING.match(following):
                        break
                    if following.strip():
                        value = following.strip()
                        break
                planned = [value]
                break
    return [ROME_SUFFIX.sub("", value) for value in planned]


def iso_date(text: str | None) -> date | None:
    if text is None or not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return None
    try:
        return date.fromisoformat(text)
    except ValueError:
        return None


def target_date_findings(issue: Issue) -> list[Finding]:
    """The target end date must be one real ISO date, before the milestone's due date."""
    values = target_end_dates(issue.body)
    if not values:
        return [Finding(issue.number, "target-date",
                        "has no line 'Target end date: YYYY-MM-DD (Europe/Rome)'")]
    parsed = [(value, iso_date(value)) for value in values]
    invalid = [value for value, day in parsed if day is None]
    if invalid:
        return [Finding(issue.number, "target-date", f"has target end date {invalid[0]!r}, "
                        "not a real date written YYYY-MM-DD (Europe/Rome)")]
    dates = sorted({day for _, day in parsed if day is not None})
    if len(dates) > 1:
        listed = ", ".join(day.isoformat() for day in dates)
        return [Finding(issue.number, "target-date", f"states different target end dates: {listed}")]
    target = dates[0]
    if not issue.milestone:
        return []  # already reported by the milestone rule
    due = iso_date(issue.milestone_due)
    if due is None:
        return [Finding(issue.number, "milestone-due",
                        f"belongs to milestone {issue.milestone!r}, which has no due date: "
                        "the target end date cannot be checked")]
    if target >= due:
        return [Finding(issue.number, "milestone-due",
                        f"has target end date {target.isoformat()}, which is not earlier than "
                        f"{due.isoformat()}, the due date of milestone {issue.milestone!r}")]
    return []


def start_date_findings(issue: Issue) -> list[Finding]:
    """The start date must be one real ISO date, not after the target end date."""
    values = start_dates(issue.body)
    if not values:
        return [Finding(issue.number, "start-date",
                        "has no line 'Start date: YYYY-MM-DD (Europe/Rome)'")]
    parsed = [(value, iso_date(value)) for value in values]
    invalid = [value for value, day in parsed if day is None]
    if invalid:
        return [Finding(issue.number, "start-date", f"has start date {invalid[0]!r}, "
                        "not a real date written YYYY-MM-DD (Europe/Rome)")]
    dates = sorted({day for _, day in parsed if day is not None})
    if len(dates) > 1:
        listed = ", ".join(day.isoformat() for day in dates)
        return [Finding(issue.number, "start-date", f"states different start dates: {listed}")]
    targets = {iso_date(value) for value in target_end_dates(issue.body)}
    if len(targets) == 1 and (target := targets.pop()) is not None and dates[0] > target:
        return [Finding(issue.number, "start-date",
                        f"has start date {dates[0].isoformat()}, which is after its target end "
                        f"date {target.isoformat()}")]
    return []


def dependency_findings(issue: Issue, states: Mapping[int, str], repository: str,
                        pulls: Collection[int] = ()) -> list[Finding]:
    """A named pull request is a known reference, never a prerequisite."""
    section = dependency_section(issue.body)
    if section is None:
        return [Finding(issue.number, "dependencies", "has no dependency section")]
    named = references(section, repository, issue.number)
    missing = sorted(n for n in named if n not in states and n not in pulls)
    open_prerequisites = sorted(n for n in named if states.get(n) == "open")
    external = any(EXTERNAL.match(line) for line in section)
    blocked = BLOCKED in issue.labels
    findings = [Finding(issue.number, "dependencies", f"names #{n}, which does not exist")
                for n in missing]
    if blocked and not open_prerequisites and not external:
        findings.append(Finding(issue.number, "blocked",
                                "is blocked but names no open prerequisite or external "
                                "condition: remove blocked or name the blocker"))
    if not blocked and open_prerequisites:
        listed = ", ".join(f"#{n}" for n in open_prerequisites)
        findings.append(Finding(issue.number, "blocked",
                                f"names open prerequisite(s) {listed} but is not blocked"))
    if not blocked and external:
        findings.append(Finding(issue.number, "blocked",
                                "names an external condition but is not blocked"))
    return findings


def audit(issues: Sequence[Issue], states: Mapping[int, str], repository: str,
          catalogue: set[str] | None = None, pulls: Collection[int] = (),
          *, assignee: str) -> list[Finding]:
    """Audit every open issue; ``states`` maps every known issue number to its state
    and ``pulls`` holds the numbers of the repository's pull requests."""
    findings = []
    for issue in sorted(issues, key=lambda item: item.number):
        if issue.state != "open":
            continue
        findings += metadata_findings(issue, assignee)
        findings += start_date_findings(issue)
        findings += target_date_findings(issue)
        findings += dependency_findings(issue, states, repository, pulls)
        if catalogue is not None:
            findings += [Finding(issue.number, "catalogue", f"has label {label!r}, "
                                 "which is not in .github/labels.json")
                         for label in issue.labels if label not in catalogue]
    return findings


def catalogue_labels(root: Path) -> set[str]:
    # Use the same schema validator as synchronization; never silently ignore overlays.
    try:
        result = subprocess.run(
            ["node", str(root / ".github/scripts/labels-sync.mjs"), "--mode", "validate",
             "--manifest", str(root / ".github/labels.json")],
            capture_output=True, text=True, check=False,
        )
    except FileNotFoundError:
        raise ValueError("Node.js is not installed or not on PATH: it validates "
                         ".github/labels.json (INSTALLATION.md, Developer setup)") from None
    if result.returncode:
        raise ValueError(result.stderr.strip() or result.stdout.strip())
    data = json.loads((root / ".github" / "labels.json").read_text(encoding="utf-8"))
    return {str(label["name"]) for label in data["labels"]}


def configured_assignee(root: Path) -> str:
    """Read the required person from the issue form, not from repository metadata."""
    text = (root / ".github/ISSUE_TEMPLATE/bug.yml").read_text(encoding="utf-8")
    assignees = flow_list(text, "assignees")
    if len(assignees) != 1:
        raise ValueError("bug.yml must configure exactly one assignee")
    return assignees[0]


def documented_labels(text: str) -> list[str]:
    """Labels in the first column of the label tables of the Issues section.

    The section is the level-2 heading ending "Issues"; a label table starts
    with a header row in LABEL_TABLES and ends at the first non-table line.
    A label is listed once per row, so a label named twice appears twice.
    """
    found: list[str] = []
    in_section = in_table = False
    for line in text.splitlines():
        if line.startswith("## "):
            in_section = line.rstrip().endswith("Issues")
            in_table = False
            continue
        if not in_section:
            continue
        stripped = line.strip()
        if stripped in LABEL_TABLES:
            in_table = True
        elif not stripped.startswith("|"):
            in_table = False
        elif in_table and (match := TABLE_LABEL.match(stripped)):
            found.append(match.group(1))
    return found


def config_findings(root: Path) -> list[str]:
    """Check the label catalogue, the issue forms, the label guide of
    GOVERNANCE.md and the labels and assignees of Dependabot against the
    issue rules."""
    problems = []
    labels = catalogue_labels(root)
    assignee = configured_assignee(root)
    status_labels = sorted(n for n in labels if DEPENDENCY_STATUS_WORDS.search(n))
    if status_labels != [BLOCKED]:
        problems.append(f"the dependency status labels must be exactly ['blocked'], "
                        f"found {status_labels}")
    forms = root / ".github" / "ISSUE_TEMPLATE"
    for name, priority in sorted(FORM_PRIORITIES.items()):
        path = forms / name
        if not path.is_file():
            problems.append(f"{path.relative_to(root).as_posix()} is missing")
            continue
        text = path.read_text(encoding="utf-8")
        form_labels = flow_list(text, "labels")
        if [label for label in form_labels if label in PRIORITIES] != [priority]:
            problems.append(f"{name} must set exactly the priority {priority}")
        problems += [f"{name} sets unknown label {label!r}"
                     for label in form_labels if label not in labels]
        if flow_list(text, "assignees") != [assignee]:
            problems.append(f"{name} must assign {assignee}")
        problems += [f"{name} has no {field} field" for field in FORM_FIELDS
                     if not re.search(rf"^\s*id:\s*{field}\s*$", text, re.M)]
    config = forms / "config.yml"
    if not config.is_file() or not re.search(r"^blank_issues_enabled:\s*false\s*$",
                                             config.read_text(encoding="utf-8"), re.M):
        problems.append("ISSUE_TEMPLATE/config.yml must set blank_issues_enabled: false")
    governance = root / GOVERNANCE
    if governance.is_file():
        counts = Counter(documented_labels(governance.read_text(encoding="utf-8")))
        problems += [f"{GOVERNANCE.as_posix()} must explain label {name!r} exactly once in the label tables "
                     f"of Issues, found {counts[name]}" for name in sorted(labels) if counts[name] != 1]
        problems += [f"{GOVERNANCE.as_posix()} explains label {name!r}, which is not in the catalogue"
                     for name in sorted(set(counts) - labels)]
    else:
        problems.append(f"{GOVERNANCE.as_posix()} is missing")
    dependabot = root / DEPENDABOT
    if dependabot.is_file():
        problems += dependabot_findings(dependabot.read_text(encoding="utf-8"), labels, assignee)
    else:
        problems.append(f"{DEPENDABOT.as_posix()} is missing")
    return problems


def dependabot_findings(text: str, labels: Collection[str], assignee: str) -> list[str]:
    """Labels and assignees of every Dependabot update, read with PyYAML.

    Each update may set only catalogue labels and must assign exactly the
    forms' person. PyYAML is pinned in tools/requirements-quality-ci.txt;
    without it the configuration cannot be read, which is a finding.
    """
    name = DEPENDABOT.as_posix()
    yaml = check_workflows.load_yaml()
    if yaml is None:
        return [f"{name} cannot be read: PyYAML is not installed (tools/requirements-quality-ci.txt)"]
    try:
        config = yaml.load(text, Loader=check_workflows.strict_loader(yaml))
    except yaml.YAMLError as error:
        return [f"{name} is not valid YAML: {error}"]
    updates = config.get("updates") if isinstance(config, Mapping) else None
    if not isinstance(updates, list):
        return [f"{name} has no updates list"]
    problems = []
    assigned = 0
    for update in updates:
        entry = update if isinstance(update, Mapping) else {}
        problems += [f"{name} sets unknown label {label!r}"
                     for label in entry.get("labels") or [] if str(label) not in labels]
        people = [str(person) for person in entry.get("assignees") or []]
        problems += [f"{name} assigns {person!r}, not {assignee!r}" for person in people if person != assignee]
        assigned += people == [assignee]
    # Every update entry must assign the person, not merely avoid others.
    if assigned != len(updates):
        problems.append(f"{name} must assign {assignee!r} in each of its {len(updates)} "
                        f"update entries, found {assigned}")
    return problems


def flow_list(text: str, key: str) -> list[str]:
    match = re.search(rf"^{key}:\s*\[(.*)\]\s*$", text, re.M)
    if not match:
        return []
    return [item.strip().strip("\"'") for item in match.group(1).split(",") if item.strip()]


def fetch(url: str, token: str) -> Any:
    request = urllib.request.Request(url, headers={
        "Accept": "application/vnd.github+json",
        "Authorization": f"Bearer {token}",
        "X-GitHub-Api-Version": "2022-11-28",
    })
    with urllib.request.urlopen(request, timeout=30) as response:
        return json.load(response)


Loaded = tuple[list[Issue], dict[int, str], set[int]]


def split(items: Iterable[Mapping[str, Any]]) -> Loaded:
    """Return the issues, their states and the pull request numbers of REST items."""
    issues: list[Issue] = []
    pulls: set[int] = set()
    for item in items:
        if "pull_request" in item:
            pulls.add(int(item["number"]))
        else:
            issues.append(issue_from_api(item))
    return issues, {issue.number: issue.state for issue in issues}, pulls


def load_live(repository: str, token: str) -> Loaded:
    """Fetch every issue and pull request (open and closed) of the repository."""
    items: list[Mapping[str, Any]] = []
    for page in range(1, 101):
        batch = fetch(f"{API}/repos/{repository}/issues?state=all&per_page=100&page={page}",
                      token)
        items += batch
        if len(batch) < 100:
            break
    else:
        raise RuntimeError("10000 or more issues; refusing to audit a possibly partial list")
    return split(items)


def load_file(path: Path) -> Loaded:
    return split(json.loads(path.read_text(encoding="utf-8")))


def render(findings: Sequence[Finding], audited: int) -> str:
    status = "PASS" if not findings else "FAIL"
    lines = ["# Issue triage", "", f"Status: **{status}**; open issues audited: {audited}", ""]
    if findings:
        lines += ["| Issue | Rule | Finding |", "| --- | --- | --- |"]
        lines += [f"| #{f.number} | `{f.rule}` | {f.message} |" for f in findings]
        lines += ["", "Resolve each finding by hand; this check never changes an issue. "
                  "See docs/GOVERNANCE.md, Issues."]
    else:
        lines.append("Every open issue meets the triage rules.")
    return "\n".join(lines) + "\n"


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    source = parser.add_mutually_exclusive_group(required=True)
    source.add_argument("--repository", help="owner/name; reads GITHUB_TOKEN")
    source.add_argument("--input", type=Path, help="issues exported as GitHub REST JSON")
    source.add_argument("--check-config", action="store_true",
                        help="check the issue forms, label catalogue, label guide and "
                             "Dependabot only (offline)")
    parser.add_argument("--repo-name",
                        help="repository used to resolve issue URLs with --input")
    parser.add_argument("--output", type=Path, help="write the findings as JSON")
    parser.add_argument("--summary", type=Path, help="append the Markdown report to this file")
    args = parser.parse_args(argv)
    if args.input and not args.repo_name:
        parser.error("--input requires --repo-name owner/name")
    repository = args.repository or args.repo_name
    if repository and not re.fullmatch(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+", repository):
        parser.error("repository must have the form owner/name")
    return args


def main(argv: Sequence[str] | None = None) -> int:
    args = parse_args(argv)
    root = args.root.resolve()
    try:
        if args.check_config:
            problems = config_findings(root)
            for problem in problems:
                print(f"FAIL: {problem}")
            print(f"issue-config: {'PASS' if not problems else 'FAIL'}")
            return 1 if problems else 0
        if args.repository:
            token = os.environ.get("GITHUB_TOKEN", "")
            if not token:
                raise RuntimeError("--repository requires GITHUB_TOKEN")
            issues, states, pulls = load_live(args.repository, token)
            repository = args.repository
        else:
            issues, states, pulls = load_file(args.input)
            repository = args.repo_name
        findings = audit(issues, states, repository, catalogue_labels(root), pulls,
                         assignee=configured_assignee(root))
    except (OSError, RuntimeError, ValueError, KeyError, urllib.error.URLError) as error:
        print(f"ERROR: {error}", file=sys.stderr)
        return 2
    report = render(findings, sum(1 for issue in issues if issue.state == "open"))
    print(report, end="")
    if args.summary:
        with args.summary.open("a", encoding="utf-8") as handle:
            handle.write(report)
    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(
            {"status": "pass" if not findings else "fail",
             "findings": [vars(f) for f in findings]}, indent=2) + "\n", encoding="utf-8")
    return 1 if findings else 0


if __name__ == "__main__":
    raise SystemExit(main())

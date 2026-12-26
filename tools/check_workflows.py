#!/usr/bin/env python3
"""Check the security and governance invariants of the workflows and Dependabot.

Reads .github/workflows/*.yml and *.yaml and .github/dependabot.yml with PyYAML and
reports every finding (docs/GOVERNANCE.md; tools/README.md, workflow-invariants).
Read-only. Without PyYAML it fails when GITHUB_ACTIONS is set and exits 2
(skipped) otherwise, so that only a local run can skip it.
"""

from __future__ import annotations

import argparse
import importlib
import importlib.util
import os
import re
import sys
from collections import Counter
from collections.abc import Iterator, Mapping, Sequence
from pathlib import Path
from typing import Any

WORKFLOWS = Path(".github/workflows")
DEPENDABOT = Path(".github/dependabot.yml")
GOVERNANCE = Path("docs/GOVERNANCE.md")
# A new commit on a pull request cancels the run of the commit it replaces.
# Every other run has a group of its own, so a push is never cancelled, nor
# replaced while it waits (#231).
INTEGRITY_CONCURRENCY = {
    "group": "repository-integrity-${{ github.event_name == 'pull_request' && "
             "format('pr-{0}', github.event.pull_request.number) || "
             "format('run-{0}', github.run_id) }}",
    "cancel-in-progress": "${{ github.event_name == 'pull_request' }}",
}
# The active release branch, as the ownership section of GOVERNANCE.md names it.
ACTIVE_BRANCH = re.compile(r"^All development goes first into \*\*(release/[^*\s]+)\*\*", re.M)
SETTINGS = Path("docs/REPOSITORY_SETTINGS.md")

SHA_PINNED = re.compile(r"[A-Za-z0-9_.-]+/[A-Za-z0-9_./-]+@[0-9a-f]{40}")
# Each setup action and the input that must name one exact patch release, the
# same in every workflow, so a new upstream release never changes a run (#234).
TOOLCHAIN_INPUTS = {"actions/setup-python": "python-version",
                    "actions/setup-node": "node-version"}
EXACT_VERSION = re.compile(r"[0-9]+\.[0-9]+\.[0-9]+")
DEFAULT_BRANCH_REF = "github.ref == format('refs/heads/{0}', github.event.repository.default_branch)"
# The whole condition, so that `||` or an extra clause cannot weaken it.
LABELS_IF = "github.event_name != 'pull_request' && " + DEFAULT_BRANCH_REF

# The only write permissions a job may hold: (workflow file, job id) -> scopes.
ALLOWED_WRITES: dict[tuple[str, str], frozenset[str]] = {
    ("labels-sync.yml", "reconcile"): frozenset({"issues"}),
    ("pr-milestones.yml", "reconcile"): frozenset({"pull-requests"}),
    ("traffic-history.yml", "collect"): frozenset({"contents"}),
    ("traffic-history.yml", "alert"): frozenset({"issues"}),
    ("release.yml", "build"): frozenset({"id-token", "attestations"}),
    ("release.yml", "draft"): frozenset({"contents"}),
}

TRAFFIC_FILE = "traffic-history.yml"
# Opt-in, and only the default branch's reviewed copy runs.
TRAFFIC_IF = ("vars.TRAFFIC_HISTORY == 'enabled' && (github.event_name == 'schedule' || "
              + DEFAULT_BRANCH_REF + ")")
TRAFFIC_KEY_STEPS = ["Check the traffic App configuration", "Create the traffic App token"]
TRAFFIC_TOKEN_STEPS = ["Fetch traffic from the GitHub API"]
TRAFFIC_HAS_KEY = "${{ secrets.TRAFFIC_APP_PRIVATE_KEY != '' }}"
TRAFFIC_APP_WITH = {"client-id": "${{ vars.TRAFFIC_APP_CLIENT_ID }}",
                    "private-key": "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}",
                    "permission-administration": "read"}
HISTORY_SHA = "${{ needs.collect.outputs.history-sha }}"

MILESTONES_FILE = "pr-milestones.yml"
MILESTONES_EVENTS: dict[str, Any] = {
    "push": {"branches": ["main"], "paths": [".github/workflows/pr-milestones.yml"]},
    "pull_request": {"types": ["opened", "reopened", "edited", "milestoned"]},
    "schedule": [{"cron": "17 3 * * *"}],
    "workflow_dispatch": None,
}
MILESTONES_IF = ("github.event_name == 'pull_request' || "
                 "github.event_name == 'schedule' || " + DEFAULT_BRANCH_REF)
# One group per pull request; every scan shares another, never cancelled (#233).
MILESTONES_CONCURRENCY = {
    "group": "pr-milestones-${{ github.event_name == 'pull_request' && "
             "format('pr-{0}', github.event.pull_request.number) || 'scan' }}",
    "cancel-in-progress": False,
}
# Each job: (condition, permissions). `watch` fails when the nightly scan is
# missing or late, so it runs on every event but the schedule itself.
MILESTONES_JOBS: dict[str, tuple[str, dict[str, str]]] = {
    "reconcile": (MILESTONES_IF, {"pull-requests": "write"}),
    "watch": ("github.event_name != 'schedule'", {"actions": "read"}),
}
RELEASE_FILE = "release.yml"
RELEASE_EVENTS: dict[str, Any] = {"push": {"tags": ["v*"]}}
# One run per tag, never cancelled (#137).
RELEASE_CONCURRENCY = {"group": "release-${{ github.ref_name }}", "cancel-in-progress": False}
# Each job, in order: (needs, permissions). Only `draft` may write contents,
# and it runs no repository code.
RELEASE_JOBS: dict[str, tuple[Any, dict[str, str]]] = {
    "check": (None, {"contents": "read", "checks": "read"}),
    "build": ("check", {"contents": "read", "id-token": "write", "attestations": "write"}),
    "draft": (["check", "build"], {"contents": "write"}),
}
# Nothing may publish a release, touch a tag, upload to an existing release or
# change the repository; `gh api` may only read.
RELEASE_FORBIDDEN = re.compile(
    r"gh\s+release\s+(?:edit|upload|delete)|--draft[= ]false|\bgit\s+(?:push|tag)\b|"
    r"gh\s+repo\b|gh\s+api\b[^\n]*(?:-X|--method|-f\b|-F\b|--field|--raw-field|--input)")
REPOSITORY_CODE = re.compile(r"\bpython|\.py\b|tools/|\./")
TRIAGE_FILE = "issue-triage.yml"
# A milestone's state or due date changes the result of the milestone rules.
TRIAGE_MILESTONE = {"types": ["created", "opened", "closed", "edited", "deleted"]}
SCRIPT = re.compile(r"<<'PY'\n(.*)\nPY\s*$", re.S)

# Ecosystems whose versions are pinned here, and where Dependabot must look.
PINNED_ECOSYSTEMS = {"github-actions": "/", "pip": "/tools"}
PRIORITY = re.compile(r"P\d")

Workflow = Mapping[Any, Any]


def load_yaml() -> Any | None:
    """PyYAML's module, or None when it is not installed."""
    if importlib.util.find_spec("yaml") is None:
        return None
    return importlib.import_module("yaml")


def strict_loader(yaml: Any) -> Any:
    """A SafeLoader that rejects a duplicate key, which PyYAML would silently
    resolve to its last value (a hidden `issues: write`, for example)."""

    class StrictLoader(yaml.SafeLoader):  # type: ignore[misc]
        def construct_mapping(self, node: Any, deep: bool = False) -> Any:
            keys = [self.construct_object(key, deep=deep) for key, _ in node.value]
            duplicates = sorted({str(key) for key in keys if keys.count(key) > 1})
            if duplicates:
                raise yaml.constructor.ConstructorError(
                    None, None, f"duplicate key(s) {duplicates}", node.start_mark)
            return super().construct_mapping(node, deep=deep)

    return StrictLoader


def triggers(workflow: Workflow) -> Any:
    """The `on:` mapping; YAML 1.1 reads an unquoted `on` key as True."""
    return workflow.get("on", workflow.get(True))


def squash(text: Any) -> str:
    return " ".join(str(text).split())


def jobs(workflow: Workflow) -> Iterator[tuple[str, Mapping[str, Any]]]:
    for job_id, job in (workflow.get("jobs") or {}).items():
        yield str(job_id), job if isinstance(job, Mapping) else {}


def writes(permissions: Any) -> set[str]:
    """The scopes a permissions value grants write access to; "*" for write-all."""
    if isinstance(permissions, str):
        return {"*"} if permissions == "write-all" else set()
    if isinstance(permissions, Mapping):
        return {str(scope) for scope, level in permissions.items() if level == "write"}
    return set()


def action_findings(name: str, workflow: Workflow) -> list[str]:
    findings = []
    for job_id, job in jobs(workflow):
        steps = job.get("steps") or []
        uses = [(f"job {job_id}", job["uses"])] if "uses" in job else []
        uses += [(f"job {job_id} step {i}", step["uses"]) for i, step in enumerate(steps, 1)
                 if isinstance(step, Mapping) and "uses" in step]
        for where, ref in uses:
            if not SHA_PINNED.fullmatch(str(ref)):
                findings.append(f"{name}: {where}: `{ref}` is not pinned to a 40-character SHA")
        for i, step in enumerate(steps, 1):
            if isinstance(step, Mapping) and str(step.get("uses", "")).startswith("actions/checkout@"):
                if (step.get("with") or {}).get("persist-credentials") is not False:
                    findings.append(f"{name}: job {job_id} step {i}: actions/checkout without "
                                    "persist-credentials: false")
    return findings


def toolchain_steps(workflow: Workflow) -> Iterator[tuple[str, int, str, Any]]:
    """Each setup-python or setup-node step: job id, step number, input name, value."""
    for job_id, job in jobs(workflow):
        for i, step in enumerate(job.get("steps") or [], 1):
            if not isinstance(step, Mapping):
                continue
            key = TOOLCHAIN_INPUTS.get(str(step.get("uses", "")).split("@")[0])
            if key is not None:
                inputs = step.get("with")
                yield job_id, i, key, inputs.get(key) if isinstance(inputs, Mapping) else None


def toolchain_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    findings = []
    pins: dict[str, set[str]] = {}
    for name, workflow in sorted(workflows.items()):
        for job_id, i, key, version in toolchain_steps(workflow):
            if isinstance(version, str) and EXACT_VERSION.fullmatch(version):
                pins.setdefault(key, set()).add(version)
            else:
                findings.append(f"{name}: job {job_id} step {i}: {key} {version!r} is not "
                                "an exact patch release")
    findings += [f"workflows: {key} differs between steps: {sorted(versions)}"
                 for key, versions in sorted(pins.items()) if len(versions) > 1]
    return findings


def permission_findings(name: str, workflow: Workflow) -> list[str]:
    findings = []
    if "permissions" not in workflow:
        findings.append(f"{name}: no workflow-level permissions")
    elif writes(workflow["permissions"]):
        findings.append(f"{name}: workflow-level write permission "
                        f"{sorted(writes(workflow['permissions']))}")
    for job_id, job in jobs(workflow):
        if "timeout-minutes" not in job:
            findings.append(f"{name}: job {job_id} has no timeout-minutes")
        extra = writes(job.get("permissions")) - ALLOWED_WRITES.get((name, job_id), frozenset())
        if extra:
            findings.append(f"{name}: job {job_id} has write permission {sorted(extra)} "
                            "outside the allowed list")
    return findings


def required_check(governance: str, settings: str) -> tuple[str, str, list[str], list[str]]:
    """The required check's name and workflow file, the protected branches, and findings."""
    findings = []
    match = re.search(r"^\| Required status check \| `([^`]+)`, the job of `([^`]+)`",
                      governance, re.M)
    name, path = (match.group(1), match.group(2)) if match else ("", "")
    if not match:
        findings.append(f"{GOVERNANCE}: no 'Required status check' row naming the job")
    contexts = re.findall(r"^\| Required status context \| `([^`]+)` \| `([^`]+)` \|", settings, re.M)
    names = {context for row in contexts for context in row}
    if not contexts:
        findings.append(f"{SETTINGS}: no 'Required status context' row")
    elif names != {name}:
        findings.append(f"{SETTINGS}: the rulesets require {sorted(names)}, "
                        f"{GOVERNANCE} names `{name}`")
    branches = re.search(r"^Applies to `([^`]+)` and every `([^`]+)` branch", governance, re.M)
    protected = [branches.group(1), branches.group(2)] if branches else []
    if not branches:
        findings.append(f"{GOVERNANCE}: no 'Applies to ... branch' line for the rulesets")
    return name, path, protected, findings


def integrity_findings(workflows: Mapping[str, Workflow], governance: str,
                       settings: str) -> list[str]:
    name, path, protected, findings = required_check(governance, settings)
    workflow = workflows.get(Path(path).name) if path else None
    if workflow is None:
        return findings + [f"required check workflow `{path}` not found"]
    file = Path(path).name
    matching = [(job_id, job) for job_id, job in jobs(workflow) if job.get("name") == name]
    if len(matching) != 1:
        findings.append(f"{file}: {len(matching)} jobs named `{name}`, the required check; "
                        "expected exactly 1")
    for job_id, job in matching:
        for key in ("if", "strategy"):
            if key in job:
                findings.append(f"{file}: required job {job_id} has `{key}`")
    on = triggers(workflow) or {}
    if not isinstance(on, Mapping) or "pull_request" not in on or on.get("pull_request") not in (None, {}):
        actual = on.get("pull_request", "absent") if isinstance(on, Mapping) else on
        findings.append(f"{file}: `pull_request` filters are {actual!r}; the required check runs "
                        "on a pull request to any base, so it takes no filter")
    expected = {"branches": protected}
    if not isinstance(on, Mapping) or on.get("push") != expected:
        actual = on.get("push") if isinstance(on, Mapping) else on
        findings.append(f"{file}: `push` filters are {actual!r}; {GOVERNANCE} requires "
                        f"{expected!r} and no other filter")
    if workflow.get("concurrency") != INTEGRITY_CONCURRENCY:
        findings.append(f"{file}: concurrency must cancel only a superseded pull-request run, "
                        f"as {INTEGRITY_CONCURRENCY!r}")
    return findings


def labels_sync_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    job = dict(jobs(workflows.get("labels-sync.yml", {}))).get("reconcile")
    if job is None:
        return ["labels-sync.yml: no reconcile job"]
    if squash(job.get("if", "")) != LABELS_IF:
        return [f"labels-sync.yml: reconcile's condition must be: {LABELS_IF}"]
    return []


def traffic_credential_findings(collect: Mapping[str, Any]) -> list[str]:
    """The App key reaches two steps and its token one, which runs no repository code."""
    findings = []
    steps = [step for step in collect.get("steps") or [] if isinstance(step, Mapping)]
    with_key = [step for step in steps if "TRAFFIC_APP_PRIVATE_KEY" in str(step)]
    if [step.get("name") for step in with_key] != TRAFFIC_KEY_STEPS:
        findings.append(f"{TRAFFIC_FILE}: only the steps {TRAFFIC_KEY_STEPS} may name "
                        "TRAFFIC_APP_PRIVATE_KEY")
    else:
        if (with_key[0].get("env") or {}).get("HAS_KEY") != TRAFFIC_HAS_KEY:
            findings.append(f"{TRAFFIC_FILE}: the configuration check may only test whether "
                            "the key is set")
        token = with_key[1]
        if not str(token.get("uses", "")).startswith("actions/create-github-app-token@") or \
                token.get("with") != TRAFFIC_APP_WITH:
            findings.append(f"{TRAFFIC_FILE}: the App token step must use "
                            "actions/create-github-app-token with Administration: read only")
    with_token = [step for step in steps if "steps.app-token.outputs.token" in str(step)]
    if [step.get("name") for step in with_token] != TRAFFIC_TOKEN_STEPS:
        findings.append(f"{TRAFFIC_FILE}: only the step {TRAFFIC_TOKEN_STEPS} may receive the "
                        "App token")
    elif re.search(r"\bpython|\.py\b|source/", str(with_token[0].get("run", ""))):
        findings.append(f"{TRAFFIC_FILE}: the step holding the App token runs repository code")
    return findings


def traffic_alert_findings(collect: Mapping[str, Any], alert: Mapping[str, Any]) -> list[str]:
    """The alert job holds no credential and reads the commit its collection wrote."""
    findings = []
    if "environment" in alert or "secrets." in str(alert):
        findings.append(f"{TRAFFIC_FILE}: the alert job may use no environment or secret")
    if alert.get("needs") != "collect" or \
            collect.get("outputs") != {"history-sha": "${{ steps.push.outputs.sha }}"}:
        findings.append(f"{TRAFFIC_FILE}: the alert job must read collect's history-sha output")
    steps = [step for step in alert.get("steps") or [] if isinstance(step, Mapping)]
    history = [index for index, step in enumerate(steps)
               if str(step.get("uses", "")).startswith("actions/checkout@")
               and (step.get("with") or {}).get("path") == "history"]
    if len(history) != 1 or (steps[history[0]].get("with") or {}).get("ref") != HISTORY_SHA:
        findings.append(f"{TRAFFIC_FILE}: the alert job must check out {HISTORY_SHA} only")
    elif history[0] == 0 or (steps[history[0] - 1].get("env") or {}) != {"HISTORY_SHA": HISTORY_SHA} \
            or "^[0-9a-f]{40}$" not in str(steps[history[0] - 1].get("run", "")):
        findings.append(f"{TRAFFIC_FILE}: an empty history-sha must stop the alert job before "
                        "its checkout")
    # #232: the script decides whether an alert is due; the step may not fail
    # on a missing milestone before running it.
    script = "traffic_history.py alert"
    runs = [str(step.get("run", "")) for step in steps if script in str(step.get("run", ""))]
    if len(runs) != 1 or "exit 1" in runs[0].split(script)[0]:
        findings.append(f"{TRAFFIC_FILE}: the alert step must run {script} before it can fail, "
                        "so that a missing milestone fails only when an alert is due")
    return findings


def traffic_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    """The opt-in traffic collection: environment, condition, credentials and alert."""
    if TRAFFIC_FILE not in workflows:
        return []
    all_jobs = dict(jobs(workflows[TRAFFIC_FILE]))
    if sorted(all_jobs) != ["alert", "collect"]:
        return [f"{TRAFFIC_FILE}: jobs must be exactly [collect, alert], not {sorted(all_jobs)}"]
    collect, alert = all_jobs["collect"], all_jobs["alert"]
    findings = []
    if collect.get("environment") != "analytics":
        findings.append(f"{TRAFFIC_FILE}: collect must run in the analytics environment")
    if squash(collect.get("if", "")) != TRAFFIC_IF:
        findings.append(f"{TRAFFIC_FILE}: collect's condition must be: {TRAFFIC_IF}")
    if collect.get("permissions") != {"contents": "write"}:
        findings.append(f"{TRAFFIC_FILE}: collect's permissions must be contents: write")
    if alert.get("permissions") != {"contents": "read", "issues": "write"}:
        findings.append(f"{TRAFFIC_FILE}: alert's permissions must be contents: read and "
                        "issues: write")
    return findings + traffic_credential_findings(collect) + traffic_alert_findings(collect, alert)


def milestone_script(workflow: Workflow, job_id: str = "reconcile") -> str | None:
    """The inline Python of a pr-milestones.yml job's only step, or None."""
    job = dict(jobs(workflow)).get(job_id) or {}
    steps = job.get("steps") or []
    if len(steps) != 1 or not isinstance(steps[0], Mapping):
        return None
    match = SCRIPT.search(str(steps[0].get("run", "")))
    return match.group(1) + "\n" if match else None


def milestone_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    workflow = workflows.get(MILESTONES_FILE)
    if workflow is None:
        return [f"{MILESTONES_FILE}: not found"]
    findings = []
    if triggers(workflow) != MILESTONES_EVENTS:
        findings.append(f"{MILESTONES_FILE}: events changed: {triggers(workflow)!r}")
    if workflow.get("permissions") != {}:
        findings.append(f"{MILESTONES_FILE}: workflow-level permissions must be {{}}")
    if workflow.get("concurrency") != MILESTONES_CONCURRENCY:
        findings.append(f"{MILESTONES_FILE}: concurrency must be one group per pull request "
                        f"and one for the scans, as {MILESTONES_CONCURRENCY!r}")
    all_jobs = dict(jobs(workflow))
    if list(all_jobs) != list(MILESTONES_JOBS):
        findings.append(f"{MILESTONES_FILE}: jobs must be exactly {list(MILESTONES_JOBS)}, "
                        f"not {list(all_jobs)}")
    for job_id, (condition, permissions) in MILESTONES_JOBS.items():
        job = all_jobs.get(job_id, {})
        if job.get("permissions") != permissions:
            findings.append(f"{MILESTONES_FILE}: {job_id}'s permissions must be {permissions!r}")
        if squash(job.get("if", "")) != condition:
            findings.append(f"{MILESTONES_FILE}: {job_id}'s condition must be: {condition}")
        steps = job.get("steps") or []
        step = steps[0] if len(steps) == 1 and isinstance(steps[0], Mapping) else {}
        if not step or "uses" in step or "run" not in step:
            findings.append(f"{MILESTONES_FILE}: {job_id} must have a single inline `run` step")
        elif "${{" in str(step["run"]):
            findings.append(f"{MILESTONES_FILE}: {job_id}'s inline code contains `${{{{`")
        elif milestone_script(workflow, job_id) is None:
            findings.append(f"{MILESTONES_FILE}: no `<<'PY'` Python script in {job_id}'s step")
    return findings


def release_draft_findings(draft: Mapping[str, Any]) -> list[str]:
    """The job with contents: write runs no repository code and only drafts."""
    findings = []
    steps = [step for step in draft.get("steps") or [] if isinstance(step, Mapping)]
    if any(not str(step.get("uses", "")).startswith("actions/download-artifact@")
           for step in steps if "uses" in step):
        findings.append(f"{RELEASE_FILE}: draft may use no action but actions/download-artifact")
    runs = "\n".join(str(step.get("run", "")) for step in steps)
    if REPOSITORY_CODE.search(runs):
        findings.append(f"{RELEASE_FILE}: draft, which can write contents, runs repository code")
    creates = re.findall(r"gh\s+release\s+create\b[^\n]*(?:\\\n[^\n]*)*", runs)
    if len(creates) != 1 or "--draft" not in creates[0] or "--verify-tag" not in creates[0]:
        findings.append(f"{RELEASE_FILE}: draft must run one `gh release create` with --draft "
                        "and --verify-tag")
    return findings


def release_job_findings(job_id: str, job: Mapping[str, Any], needs: Any,
                         permissions: dict[str, str]) -> list[str]:
    findings = []
    if job.get("needs") != needs:
        findings.append(f"{RELEASE_FILE}: {job_id} must need {needs!r}")
    if job.get("permissions") != permissions:
        findings.append(f"{RELEASE_FILE}: {job_id}'s permissions must be {permissions!r}")
    for key in ("if", "environment", "continue-on-error"):
        if key in job:
            findings.append(f"{RELEASE_FILE}: {job_id} has `{key}`")
    for step in job.get("steps") or []:
        if not isinstance(step, Mapping):
            continue
        forbidden = RELEASE_FORBIDDEN.search(str(step.get("run", "")))
        if forbidden:
            findings.append(f"{RELEASE_FILE}: {job_id} runs a forbidden command: "
                            f"{forbidden.group(0)!r}")
        if "continue-on-error" in step:
            findings.append(f"{RELEASE_FILE}: a step of {job_id} has `continue-on-error`")
    return findings


def release_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    """The tag-triggered release draft: events, jobs, permissions and commands (#137)."""
    workflow = workflows.get(RELEASE_FILE)
    if workflow is None:
        return [f"{RELEASE_FILE}: not found"]
    findings = []
    if triggers(workflow) != RELEASE_EVENTS:
        findings.append(f"{RELEASE_FILE}: events must be exactly {RELEASE_EVENTS!r}")
    if workflow.get("permissions") != {}:
        findings.append(f"{RELEASE_FILE}: workflow-level permissions must be {{}}")
    if workflow.get("concurrency") != RELEASE_CONCURRENCY:
        findings.append(f"{RELEASE_FILE}: concurrency must be {RELEASE_CONCURRENCY!r}")
    all_jobs = dict(jobs(workflow))
    if list(all_jobs) != list(RELEASE_JOBS):
        return findings + [f"{RELEASE_FILE}: jobs must be exactly {list(RELEASE_JOBS)}, "
                           f"not {list(all_jobs)}"]
    for job_id, (needs, permissions) in RELEASE_JOBS.items():
        findings += release_job_findings(job_id, all_jobs[job_id], needs, permissions)
    if "gh release" in str(all_jobs["check"]) + str(all_jobs["build"]):
        findings.append(f"{RELEASE_FILE}: only draft may run `gh release`")
    return findings + release_draft_findings(all_jobs["draft"])


def triage_findings(workflows: Mapping[str, Workflow]) -> list[str]:
    workflow = workflows.get(TRIAGE_FILE)
    if workflow is None:
        return [f"{TRIAGE_FILE}: not found"]
    on = triggers(workflow)
    milestone = on.get("milestone") if isinstance(on, Mapping) else None
    if not isinstance(milestone, Mapping) or sorted(milestone.get("types") or []) != sorted(
            TRIAGE_MILESTONE["types"]):
        return [f"{TRIAGE_FILE}: the `milestone` event must have the types "
                f"{TRIAGE_MILESTONE['types']}, not {milestone!r}"]
    return []


def dependabot_findings(config: Any, governance: str) -> list[str]:
    updates = config.get("updates") if isinstance(config, Mapping) else None
    if not isinstance(updates, list):
        return [f"{DEPENDABOT}: no updates list"]
    findings = []
    active = ACTIVE_BRANCH.search(governance)
    if not active:
        findings.append(f"{GOVERNANCE}: no 'All development goes first into **release/...**' "
                        "line naming the active release branch")
    count = Counter(str(update.get("package-ecosystem")) for update in updates)
    for ecosystem, directory in PINNED_ECOSYSTEMS.items():
        if count[ecosystem] != 1:
            findings.append(f"{DEPENDABOT}: `{ecosystem}` is covered {count[ecosystem]} times; "
                            "expected once")
        for update in updates:
            if update.get("package-ecosystem") == ecosystem and update.get("directory") != directory:
                findings.append(f"{DEPENDABOT}: `{ecosystem}` must cover `{directory}`")
    for update in updates:
        ecosystem = update.get("package-ecosystem")
        if "milestone" in update:
            findings.append(f"{DEPENDABOT}: `{ecosystem}` sets a milestone")
        if active and update.get("target-branch") != active.group(1):
            findings.append(f"{DEPENDABOT}: `{ecosystem}` targets {update.get('target-branch')!r}; "
                            f"{GOVERNANCE} names the active release branch {active.group(1)!r}")
        priorities = sorted(str(label) for label in update.get("labels") or []
                            if PRIORITY.fullmatch(str(label)))
        if priorities != ["P3"]:
            findings.append(f"{DEPENDABOT}: `{ecosystem}` has priorities {priorities}; "
                            "expected exactly ['P3']")
    return findings


def findings_for(workflows: Mapping[str, Workflow], dependabot: Any, governance: str,
                 settings: str) -> list[str]:
    findings = []
    for name, workflow in sorted(workflows.items()):
        findings += action_findings(name, workflow) + permission_findings(name, workflow)
    findings += toolchain_findings(workflows)
    findings += integrity_findings(workflows, governance, settings)
    findings += labels_sync_findings(workflows) + milestone_findings(workflows)
    findings += triage_findings(workflows)
    findings += traffic_findings(workflows)
    findings += release_findings(workflows)
    findings += dependabot_findings(dependabot, governance)
    return findings


def workflow_files(root: Path) -> list[Path]:
    """Every workflow file; GitHub runs both the .yml and .yaml extensions."""
    folder = root / WORKFLOWS
    return sorted([*folder.glob("*.yml"), *folder.glob("*.yaml")])


def load(root: Path, yaml: Any) -> tuple[dict[str, Workflow], Any, str, str]:
    loader = strict_loader(yaml)
    workflows = {path.name: yaml.load(path.read_text(encoding="utf-8"), Loader=loader)
                 for path in workflow_files(root)}
    dependabot = yaml.load((root / DEPENDABOT).read_text(encoding="utf-8"), Loader=loader)
    return (workflows, dependabot, (root / GOVERNANCE).read_text(encoding="utf-8"),
            (root / SETTINGS).read_text(encoding="utf-8"))


def main(argv: Sequence[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    args = parser.parse_args(argv)
    yaml = load_yaml()
    if yaml is None:
        if os.environ.get("GITHUB_ACTIONS"):
            print("workflow-invariants: FAIL: PyYAML is not installed "
                  "(tools/requirements-quality-ci.txt)")
            return 1
        print("workflow-invariants: SKIPPED locally: PyYAML is not installed")
        return 2
    try:
        workflows, dependabot, governance, settings = load(args.root, yaml)
    except yaml.YAMLError as error:
        print(f"workflow-invariants: FAIL: {error}")
        return 1
    findings = findings_for(workflows, dependabot, governance, settings)
    for finding in findings:
        print(finding)
    print(f"workflow-invariants: {'FAIL' if findings else 'PASS'} "
          f"({len(workflows)} workflows, {len(findings)} findings)")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())

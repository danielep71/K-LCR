"""Tests of check_workflows.py, and of pr-milestones.yml's script against a fake API."""

from __future__ import annotations

import contextlib
import copy
import io
import json
import os
import re
import shutil
import tempfile
import unittest
import urllib.error
from collections.abc import Callable
from datetime import datetime, timezone
from email.message import Message
from pathlib import Path
from typing import Any
from unittest import mock

import check
import check_workflows as cw

ROOT = Path(__file__).resolve().parents[1]
YAML: Any = cw.load_yaml()


def setUpModule() -> None:
    if YAML is None:
        if os.environ.get("GITHUB_ACTIONS"):
            raise RuntimeError("PyYAML is required on GitHub Actions "
                               "(tools/requirements-quality-ci.txt)")
        raise unittest.SkipTest("PyYAML is not installed; skipped locally only")


class Repository:
    """A mutable copy of the repository's workflows, Dependabot file and documents."""

    def __init__(self) -> None:
        workflows, dependabot, governance, settings = cw.load(ROOT, YAML)
        self.workflows: dict[str, Any] = copy.deepcopy(workflows)
        self.dependabot: Any = copy.deepcopy(dependabot)
        self.governance = governance
        self.settings = settings

    def job(self, workflow: str, job: str) -> Any:
        return self.workflows[workflow]["jobs"][job]

    def on(self, workflow: str) -> Any:
        return cw.triggers(self.workflows[workflow])

    def findings(self) -> list[str]:
        return cw.findings_for(self.workflows, self.dependabot, self.governance, self.settings)


class WorkflowInvariantTests(unittest.TestCase):
    def setUp(self) -> None:
        self.repo = Repository()

    def assertFinding(self, fragment: str) -> None:
        findings = self.repo.findings()
        self.assertTrue(any(fragment in finding for finding in findings),
                        f"no finding containing {fragment!r} in {findings}")

    def test_repository_passes(self) -> None:
        self.assertEqual(self.repo.findings(), [])

    def test_every_workflow_is_read(self) -> None:
        folder = ROOT / cw.WORKFLOWS
        names = {path.name for pattern in ("*.yml", "*.yaml") for path in folder.glob(pattern)}
        self.assertEqual(set(self.repo.workflows), names)
        self.assertIn(cw.MILESTONES_FILE, names)

    def test_yaml_extension_is_read(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            root = Path(directory)
            for name in (cw.DEPENDABOT, cw.GOVERNANCE, cw.SETTINGS):
                (root / name).parent.mkdir(parents=True, exist_ok=True)
                shutil.copy(ROOT / name, root / name)
            (root / cw.WORKFLOWS).mkdir(parents=True)
            (root / cw.WORKFLOWS / "extra.yaml").write_text(
                "on: push\njobs:\n  a:\n    runs-on: ubuntu-24.04\n    steps:\n"
                "      - uses: actions/checkout@v7\n", encoding="utf-8")
            workflows, _, _, _ = cw.load(root, YAML)
            self.assertIn("extra.yaml", workflows)
            findings = cw.action_findings("extra.yaml", workflows["extra.yaml"])
            self.assertTrue(any("not pinned" in finding for finding in findings), findings)

    # Actions and checkout
    def test_unpinned_action(self) -> None:
        step = self.repo.job("repository-integrity.yml", "repository-integrity")["steps"][0]
        step["uses"] = "actions/checkout@v7"
        self.assertFinding("`actions/checkout@v7` is not pinned")

    def test_short_sha(self) -> None:
        self.repo.job("labels-drift.yml", "detect")["steps"][0]["uses"] = "actions/checkout@3d3c42e"
        self.assertFinding("not pinned to a 40-character SHA")

    def test_reusable_workflow_must_be_pinned(self) -> None:
        self.repo.workflows["labels-drift.yml"]["jobs"]["reuse"] = {
            "uses": "owner/repo/.github/workflows/x.yml@main", "permissions": {},
            "timeout-minutes": 5}
        self.assertFinding("job reuse: `owner/repo/.github/workflows/x.yml@main`")

    # Toolchain versions (#234)
    def test_floating_toolchain_versions(self) -> None:
        for value in ("3.13", "3", "3.13.x", "3.13.*", ">=3.13.18", "3.13.18\n", "3.14.0-rc.1",
                      "latest", "${{ matrix.python }}", 3.13, None):
            with self.subTest(value=value):
                self.repo = Repository()
                step = self.repo.job("issue-triage.yml", "audit")["steps"][1]
                self.assertEqual(step["uses"].split("@")[0], "actions/setup-python")
                step["with"]["python-version"] = value
                self.assertFinding(f"issue-triage.yml: job audit step 2: python-version "
                                   f"{value!r} is not an exact patch release")
        for value in ("22", "22.x", "lts/*", "node"):
            with self.subTest(value=value):
                self.repo = Repository()
                integrity = self.repo.job("repository-integrity.yml", "repository-integrity")
                step = next(s for s in integrity["steps"]
                            if str(s.get("uses", "")).startswith("actions/setup-node@"))
                step["with"]["node-version"] = value
                self.assertFinding(f"node-version {value!r} is not an exact patch release")

    def test_a_setup_step_must_name_its_version(self) -> None:
        step = self.repo.job("issue-triage.yml", "audit")["steps"][1]
        step["with"] = {"python-version-file": ".python-version"}
        self.assertFinding("python-version None is not an exact patch release")
        del step["with"]
        self.assertFinding("python-version None is not an exact patch release")

    def test_every_workflow_pins_the_same_toolchain(self) -> None:
        self.repo.job("issue-triage.yml", "audit")["steps"][1]["with"]["python-version"] = "3.13.17"
        self.assertFinding("workflows: python-version differs between steps: "
                           "['3.13.17', '3.13.18']")

    def test_every_setup_step_is_found(self) -> None:
        found = sorted((name, key) for name, workflow in self.repo.workflows.items()
                       for _, _, key, _ in cw.toolchain_steps(workflow))
        self.assertEqual(found, [("issue-triage.yml", "python-version"),
                                 ("release.yml", "python-version"),
                                 ("release.yml", "python-version"),
                                 ("repository-integrity.yml", "node-version"),
                                 ("repository-integrity.yml", "python-version"),
                                 ("traffic-history.yml", "python-version"),
                                 ("traffic-history.yml", "python-version")])

    def test_checkout_persisting_credentials(self) -> None:
        step = self.repo.job("labels-sync.yml", "validate")["steps"][0]
        del step["with"]["persist-credentials"]
        self.assertFinding("actions/checkout without persist-credentials: false")
        step["with"]["persist-credentials"] = "false"
        self.assertFinding("actions/checkout without persist-credentials: false")

    # Permissions and timeouts
    def test_missing_workflow_permissions(self) -> None:
        del self.repo.workflows["issue-triage.yml"]["permissions"]
        self.assertFinding("issue-triage.yml: no workflow-level permissions")

    def test_workflow_level_write(self) -> None:
        self.repo.workflows["labels-sync.yml"]["permissions"] = {"contents": "write"}
        self.assertFinding("labels-sync.yml: workflow-level write permission ['contents']")

    def test_missing_timeout(self) -> None:
        del self.repo.job("labels-sync.yml", "reconcile")["timeout-minutes"]
        self.assertFinding("labels-sync.yml: job reconcile has no timeout-minutes")

    def test_extra_write_permission(self) -> None:
        job = self.repo.job("repository-integrity.yml", "repository-integrity")
        job["permissions"]["issues"] = "write"
        self.assertFinding("job repository-integrity has write permission ['issues']")

    def test_write_outside_the_allowed_scope(self) -> None:
        self.repo.job("labels-sync.yml", "reconcile")["permissions"]["contents"] = "write"
        self.assertFinding("job reconcile has write permission ['contents']")

    def test_write_all(self) -> None:
        self.repo.job("labels-sync.yml", "reconcile")["permissions"] = "write-all"
        self.assertFinding("job reconcile has write permission ['*']")

    def test_allowed_writes_pass(self) -> None:
        for (workflow, job), scopes in cw.ALLOWED_WRITES.items():
            granted = cw.writes(self.repo.job(workflow, job)["permissions"])
            self.assertEqual(granted, set(scopes), f"{workflow}/{job}")

    # The required check
    def test_required_job_with_if(self) -> None:
        self.repo.job("repository-integrity.yml", "repository-integrity")["if"] = "true"
        self.assertFinding("required job repository-integrity has `if`")

    def test_required_job_with_strategy(self) -> None:
        job = self.repo.job("repository-integrity.yml", "repository-integrity")
        job["strategy"] = {"matrix": {"python": ["3.13"]}}
        self.assertFinding("required job repository-integrity has `strategy`")

    def test_path_filter_on_pull_request(self) -> None:
        self.repo.on("repository-integrity.yml")["pull_request"] = {"paths": ["src/**"]}
        self.assertFinding("`pull_request` filters are")

    def test_pull_request_trigger_removed(self) -> None:
        del self.repo.on("repository-integrity.yml")["pull_request"]
        self.assertFinding("`pull_request` filters are 'absent'")

    def test_push_branches_omit_the_default_branch(self) -> None:
        self.repo.on("repository-integrity.yml")["push"]["branches"] = ["release/**"]
        self.assertFinding("`push` filters are")

    def test_push_without_branch_filter(self) -> None:
        self.repo.on("repository-integrity.yml")["push"] = None
        self.assertFinding("`push` filters are None")

    def test_paths_ignore_on_push(self) -> None:
        self.repo.on("repository-integrity.yml")["push"]["paths-ignore"] = ["docs/**"]
        self.assertFinding("`push` filters are")

    def test_branch_filter_on_pull_request(self) -> None:
        self.repo.on("repository-integrity.yml")["pull_request"] = {"branches": ["main", "release/**"]}
        self.assertFinding("`pull_request` filters are")

    def test_required_check_renamed(self) -> None:
        self.repo.job("repository-integrity.yml", "repository-integrity")["name"] = "Integrity"
        self.assertFinding("0 jobs named `Repository integrity`")

    def test_rulesets_require_another_name(self) -> None:
        self.repo.settings = self.repo.settings.replace(
            "| Required status context | `Repository integrity` |",
            "| Required status context | `Integrity` |")
        self.assertFinding("the rulesets require ['Integrity', 'Repository integrity']")

    # labels-sync and pr-milestones
    def test_labels_sync_condition(self) -> None:
        self.repo.job("labels-sync.yml", "reconcile")["if"] = "github.event_name != 'pull_request'"
        self.assertFinding("labels-sync.yml: reconcile's condition must be:")

    def test_labels_sync_condition_weakened_with_or(self) -> None:
        job = self.repo.job("labels-sync.yml", "reconcile")
        job["if"] = job["if"].replace("&&", "||")
        self.assertFinding("labels-sync.yml: reconcile's condition must be:")

    def test_milestones_events(self) -> None:
        self.repo.on("pr-milestones.yml")["pull_request"] = None
        self.assertFinding("pr-milestones.yml: events changed")

    def test_milestones_pull_request_target_is_refused(self) -> None:
        on = self.repo.on("pr-milestones.yml")
        on["pull_request_target"] = on.pop("pull_request")
        self.assertFinding("pr-milestones.yml: events changed")

    def test_milestones_workflow_permissions(self) -> None:
        self.repo.workflows["pr-milestones.yml"]["permissions"] = {"contents": "read"}
        self.assertFinding("pr-milestones.yml: workflow-level permissions must be {}")

    def test_milestones_job_permissions(self) -> None:
        self.repo.job("pr-milestones.yml", "reconcile")["permissions"]["contents"] = "read"
        self.assertFinding("reconcile's permissions must be {'pull-requests': 'write'}")

    def test_milestones_condition(self) -> None:
        self.repo.job("pr-milestones.yml", "reconcile")["if"] = "always()"
        self.assertFinding("pr-milestones.yml: reconcile's condition must be")

    def test_milestones_second_step(self) -> None:
        steps = self.repo.job("pr-milestones.yml", "reconcile")["steps"]
        steps.insert(0, {"uses": "actions/checkout@" + "0" * 40,
                         "with": {"persist-credentials": False}})
        self.assertFinding("reconcile must have a single inline `run` step")

    def test_milestones_expression_in_code(self) -> None:
        step = self.repo.job("pr-milestones.yml", "reconcile")["steps"][0]
        step["run"] = step["run"].replace("import json", "import json  # ${{ github.head_ref }}")
        self.assertFinding("reconcile's inline code contains `${{`")

    def test_milestones_concurrency_is_per_pull_request(self) -> None:
        # #233: one shared group lets one pull request's event replace another's.
        for change in ({"group": "pr-milestones"}, {"cancel-in-progress": True}):
            with self.subTest(change=change):
                self.repo = Repository()
                self.repo.workflows["pr-milestones.yml"]["concurrency"].update(change)
                self.assertFinding("concurrency must be one group per pull request")

    def test_milestones_watch_job(self) -> None:
        # #233: the job that fails on a missing or late nightly scan.
        self.repo.job("pr-milestones.yml", "watch")["permissions"]["pull-requests"] = "write"
        self.assertFinding("watch's permissions must be {'actions': 'read'}")
        self.repo = Repository()
        self.repo.job("pr-milestones.yml", "watch")["if"] = "always()"
        self.assertFinding("watch's condition must be: github.event_name != 'schedule'")
        self.repo = Repository()
        del self.repo.workflows["pr-milestones.yml"]["jobs"]["watch"]
        self.assertFinding("jobs must be exactly ['reconcile', 'watch']")
        self.repo = Repository()
        step = self.repo.job("pr-milestones.yml", "watch")["steps"][0]
        step["run"] = step["run"].replace("<<'PY'", "<<PY")
        self.assertFinding("no `<<'PY'` Python script in watch's step")

    def test_triage_runs_on_milestone_events(self) -> None:
        # #233: closing a milestone or changing its due date triggers triage.
        del self.repo.on("issue-triage.yml")["milestone"]
        self.assertFinding("issue-triage.yml: the `milestone` event must have the types")
        self.repo = Repository()
        self.repo.on("issue-triage.yml")["milestone"]["types"].remove("edited")
        self.assertFinding("issue-triage.yml: the `milestone` event must have the types")

    # The traffic collection
    def traffic_step(self, job: str, name: str) -> dict[str, Any]:
        steps = self.repo.job("traffic-history.yml", job)["steps"]
        return next(step for step in steps if step.get("name") == name)

    def test_traffic_jobs(self) -> None:
        self.repo.workflows["traffic-history.yml"]["jobs"]["report"] = {"runs-on": "x"}
        self.assertFinding("traffic-history.yml: jobs must be exactly [collect, alert]")

    def test_traffic_environment(self) -> None:
        del self.repo.job("traffic-history.yml", "collect")["environment"]
        self.assertFinding("collect must run in the analytics environment")

    def test_traffic_condition(self) -> None:
        for condition in ("github.event_name == 'schedule'",
                          "vars.TRAFFIC_HISTORY == 'enabled' || github.event_name == 'schedule'"):
            with self.subTest(condition=condition):
                self.repo.job("traffic-history.yml", "collect")["if"] = condition
                self.assertFinding("collect's condition must be")

    def test_traffic_permissions(self) -> None:
        self.repo.job("traffic-history.yml", "collect")["permissions"]["issues"] = "write"
        self.assertFinding("job collect has write permission ['issues']")
        self.assertFinding("collect's permissions must be contents: write")
        self.repo = Repository()
        self.repo.job("traffic-history.yml", "alert")["permissions"]["contents"] = "write"
        self.assertFinding("alert's permissions must be contents: read and issues: write")

    def test_traffic_key_stays_in_its_steps(self) -> None:
        step = self.traffic_step("collect", "Merge into the history")
        step["env"]["KEY"] = "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}"
        self.assertFinding("may name TRAFFIC_APP_PRIVATE_KEY")

    def test_traffic_configuration_check_reads_no_key(self) -> None:
        step = self.traffic_step("collect", "Check the traffic App configuration")
        step["env"]["HAS_KEY"] = "${{ secrets.TRAFFIC_APP_PRIVATE_KEY }}"
        self.assertFinding("may only test whether the key is set")

    def test_traffic_token_permissions(self) -> None:
        step = self.traffic_step("collect", "Create the traffic App token")
        step["with"]["permission-contents"] = "write"
        self.assertFinding("Administration: read only")

    def test_traffic_token_stays_in_the_fetch_step(self) -> None:
        step = self.traffic_step("collect", "Merge into the history")
        step["env"]["TOKEN"] = "${{ steps.app-token.outputs.token }}"
        self.assertFinding("may receive the App token")
        self.repo = Repository()
        step = self.traffic_step("collect", "Fetch traffic from the GitHub API")
        step["run"] += "\npython source/tools/traffic_history.py init --data x\n"
        self.assertFinding("the step holding the App token runs repository code")

    def test_traffic_alert_holds_no_credential(self) -> None:
        self.repo.job("traffic-history.yml", "alert")["environment"] = "analytics"
        self.assertFinding("the alert job may use no environment or secret")

    def test_traffic_alert_reads_the_collected_commit(self) -> None:
        step = self.traffic_step("alert", "Check out the collected traffic-history commit")
        step["with"]["ref"] = "traffic-history"
        self.assertFinding("the alert job must check out")
        self.repo = Repository()
        guard = self.traffic_step("alert", "Check the collected history commit")
        guard["run"] = "true"
        self.assertFinding("an empty history-sha must stop the alert job")
        self.repo = Repository()
        del self.repo.job("traffic-history.yml", "collect")["outputs"]
        self.assertFinding("the alert job must read collect's history-sha output")

    def test_traffic_alert_reads_milestones_only_for_an_alert(self) -> None:
        step = self.traffic_step("alert", "Open the alert issue, if one is due")
        step["run"] = step["run"].replace(
            'due_args=()', 'due_args=()\n[ -n "$milestone" ] || exit 1', 1)
        self.assertFinding("must run traffic_history.py alert before it can fail")

    # Release draft (#137)
    def release_step(self, job: str, name: str) -> Any:
        return next(step for step in self.repo.job(cw.RELEASE_FILE, job)["steps"]
                    if step.get("name") == name)

    def test_release_events(self) -> None:
        self.repo.workflows[cw.RELEASE_FILE]["on"] = {"push": {"tags": ["*"]}}
        self.assertFinding("release.yml: events must be exactly")
        self.repo.workflows[cw.RELEASE_FILE]["on"] = {"push": {"tags": ["v*"]},
                                                      "workflow_dispatch": None}
        self.assertFinding("release.yml: events must be exactly")

    def test_release_missing(self) -> None:
        del self.repo.workflows[cw.RELEASE_FILE]
        self.assertFinding("release.yml: not found")

    def test_release_workflow_permissions_and_concurrency(self) -> None:
        self.repo.workflows[cw.RELEASE_FILE]["permissions"] = {"contents": "read"}
        self.assertFinding("release.yml: workflow-level permissions must be {}")
        self.repo.workflows[cw.RELEASE_FILE]["concurrency"]["cancel-in-progress"] = True
        self.assertFinding("release.yml: concurrency must be")

    def test_release_jobs(self) -> None:
        del self.repo.workflows[cw.RELEASE_FILE]["jobs"]["build"]
        self.assertFinding("release.yml: jobs must be exactly")

    def test_release_order(self) -> None:
        self.repo.job(cw.RELEASE_FILE, "build")["needs"] = []
        self.assertFinding("release.yml: build must need 'check'")
        self.repo = Repository()
        self.repo.job(cw.RELEASE_FILE, "draft")["needs"] = ["build"]
        self.assertFinding("release.yml: draft must need ['check', 'build']")

    def test_release_permissions(self) -> None:
        cases = [("check", "contents", "write", "outside the allowed list"),
                 ("check", "id-token", "write", "check's permissions must be"),
                 ("build", "contents", "write", "outside the allowed list"),
                 ("draft", "id-token", "write", "outside the allowed list"),
                 ("draft", "actions", "read", "draft's permissions must be")]
        for job, scope, level, fragment in cases:
            with self.subTest(job=job, scope=scope):
                self.repo = Repository()
                self.repo.job(cw.RELEASE_FILE, job)["permissions"][scope] = level
                self.assertFinding(fragment)

    def test_release_job_keys(self) -> None:
        for key, value in (("if", "always()"), ("environment", "release"),
                           ("continue-on-error", True)):
            with self.subTest(key=key):
                self.repo = Repository()
                self.repo.job(cw.RELEASE_FILE, "check")[key] = value
                self.assertFinding(f"release.yml: check has `{key}`")
        self.repo = Repository()
        self.release_step("check", "Refuse a tag that may not be released")[
            "continue-on-error"] = True
        self.assertFinding("a step of check has `continue-on-error`")

    def test_release_forbidden_commands(self) -> None:
        for command in ("gh release edit \"$TAG\" --draft=false", "gh release upload v1 x",
                        "gh release delete v1", "git push origin v1", "git tag -f v1",
                        "gh repo edit --visibility private",
                        "gh api -X PATCH repos/o/r/releases/1",
                        "gh api repos/o/r/git/refs -f ref=refs/tags/v2"):
            with self.subTest(command=command):
                self.repo = Repository()
                step = self.release_step("build", "Build the bundle and SHA256SUMS twice, "
                                                  "and compare")
                step["run"] += command + "\n"
                self.assertFinding("build runs a forbidden command")

    def test_release_only_draft_runs_gh_release(self) -> None:
        step = self.release_step("build", "Build the bundle and SHA256SUMS twice, and compare")
        step["run"] += "gh release view v1\n"
        self.assertFinding("only draft may run `gh release`")

    def test_release_draft_runs_no_repository_code(self) -> None:
        step = self.release_step("draft", "Create the draft, never replacing a release")
        for command in ("python tools/release.py verify --tag v1", "./script.sh"):
            with self.subTest(command=command):
                step["run"] = command + "\n" + step["run"]
                self.assertFinding("draft, which can write contents, runs repository code")
        self.repo = Repository()
        self.repo.job(cw.RELEASE_FILE, "draft")["steps"].insert(0, {
            "uses": "actions/checkout@3d3c42e5aac5ba805825da76410c181273ba90b1",
            "with": {"persist-credentials": False}})
        self.assertFinding("draft may use no action but actions/download-artifact")

    def test_release_draft_only_drafts(self) -> None:
        step = self.release_step("draft", "Create the draft, never replacing a release")
        original = step["run"]
        for old, new in (("--draft ", ""), ("--verify-tag ", ""),
                         ("gh release create", "gh release create v0 --draft --verify-tag\n"
                                               "gh release create")):
            with self.subTest(old=old):
                step["run"] = original.replace(old, new, 1)
                self.assertFinding("draft must run one `gh release create` with --draft")

    # Dependabot
    def test_dependabot_duplicate_ecosystem(self) -> None:
        self.repo.dependabot["updates"].append(copy.deepcopy(self.repo.dependabot["updates"][1]))
        self.assertFinding("`pip` is covered 2 times")

    def test_dependabot_missing_ecosystem(self) -> None:
        del self.repo.dependabot["updates"][0]
        self.assertFinding("`github-actions` is covered 0 times")

    def test_dependabot_milestone(self) -> None:
        self.repo.dependabot["updates"][0]["milestone"] = 4
        self.assertFinding("`github-actions` sets a milestone")

    def test_dependabot_directory(self) -> None:
        pip = next(u for u in self.repo.dependabot["updates"] if u["package-ecosystem"] == "pip")
        pip["directory"] = "/"
        self.assertFinding("`pip` must cover `/tools`")

    def test_rulesets_need_their_branch_line(self) -> None:
        self.repo.governance = re.sub(r"^Applies to `", "Covers `", self.repo.governance, flags=re.M)
        self.assertFinding("no 'Applies to ... branch' line for the rulesets")

    def test_labels_sync_needs_its_reconcile_job(self) -> None:
        del self.repo.workflows["labels-sync.yml"]["jobs"]["reconcile"]
        self.assertFinding("labels-sync.yml: no reconcile job")

    def test_dependabot_targets_the_active_release_branch(self) -> None:
        # #231: a wrong target-branch, and a GOVERNANCE.md naming no branch.
        self.repo.dependabot["updates"][0]["target-branch"] = "release/0.0.9"
        self.assertFinding("targets 'release/0.0.9'")
        self.repo = Repository()
        del self.repo.dependabot["updates"][1]["target-branch"]
        self.assertFinding("targets None")
        self.repo = Repository()
        self.repo.governance = self.repo.governance.replace("All development goes first", "Work goes")
        self.assertFinding("line naming the active release branch")

    def test_integrity_runs_of_pushes_are_never_cancelled(self) -> None:
        # #231: a push to a release branch keeps its result.
        for change in ({"cancel-in-progress": True},
                       {"group": "repository-integrity-${{ github.ref }}"}):
            with self.subTest(change=change):
                self.repo = Repository()
                self.repo.workflows["repository-integrity.yml"]["concurrency"].update(change)
                self.assertFinding("concurrency must cancel only a superseded pull-request run")

    def test_dependabot_priorities(self) -> None:
        self.repo.dependabot["updates"][1]["labels"].append("P2")
        self.assertFinding("`pip` has priorities ['P2', 'P3']")
        self.repo.dependabot["updates"][1]["labels"] = ["ci"]
        self.assertFinding("`pip` has priorities []")


def quiet_main() -> int:
    with contextlib.redirect_stdout(io.StringIO()):
        return cw.main(["--root", str(ROOT)])


class PatternTests(unittest.TestCase):
    def test_a_trailing_newline_is_not_a_pin_or_a_priority(self) -> None:
        pin = "actions/checkout@" + "0" * 40
        self.assertIsNotNone(cw.SHA_PINNED.fullmatch(pin))
        self.assertIsNone(cw.SHA_PINNED.fullmatch(pin + "\n"))
        self.assertIsNotNone(cw.PRIORITY.fullmatch("P2"))
        self.assertIsNone(cw.PRIORITY.fullmatch("P2\n"))


class StrictLoaderTests(unittest.TestCase):
    def test_duplicate_key_is_rejected(self) -> None:
        text = "permissions:\n  issues: write\n  contents: read\n  issues: read\n"
        with self.assertRaisesRegex(YAML.YAMLError, r"duplicate key\(s\) \['issues'\]"):
            YAML.load(text, Loader=cw.strict_loader(YAML))

    def test_on_key_is_read(self) -> None:
        workflow = YAML.load("on:\n  push: {}\n", Loader=cw.strict_loader(YAML))
        self.assertEqual(cw.triggers(workflow), {"push": {}})


class MissingYamlTests(unittest.TestCase):
    def test_fails_on_github_actions(self) -> None:
        with mock.patch.object(cw, "load_yaml", return_value=None), \
                mock.patch.dict(os.environ, {"GITHUB_ACTIONS": "true"}):
            self.assertEqual(quiet_main(), 1)

    def test_skipped_locally(self) -> None:
        env = {key: value for key, value in os.environ.items() if key != "GITHUB_ACTIONS"}
        with mock.patch.object(cw, "load_yaml", return_value=None), \
                mock.patch.dict(os.environ, env, clear=True):
            self.assertEqual(quiet_main(), 2)

    def test_gate_runs_on_github_actions(self) -> None:
        with mock.patch("importlib.util.find_spec", return_value=None):
            with mock.patch.dict(os.environ, {"GITHUB_ACTIONS": "true"}):
                self.assertTrue(check.available("pyyaml"))
            env = {key: value for key, value in os.environ.items() if key != "GITHUB_ACTIONS"}
            with mock.patch.dict(os.environ, env, clear=True):
                self.assertFalse(check.available("pyyaml"))


REPOSITORY = "owner/repo"


class FakeGitHub:
    """The issues and pulls endpoints the milestone script uses, over live state."""

    def __init__(self, prs: dict[int, Any], issues: dict[int, Any]) -> None:
        self.items: dict[int, dict[str, Any]] = {}
        for number, milestone in prs.items():
            self.items[number] = {"number": number, "milestone": milestone, "pull_request": {}}
        for number, milestone in issues.items():
            self.items[number] = {"number": number, "milestone": milestone}
        self.patched: list[int] = []
        self.pages: list[int] = []
        # The HTTP status a PATCH fails with (403 for a read-only token), or None,
        # and the message of its JSON body.
        self.patch_error: int | None = None
        self.error_message = "Resource not accessible by integration"
        # A PATCH that answers success but changes nothing.
        self.patch_ignored = False

    def __call__(self, method: str, path: str, data: Any = None) -> Any:
        item = re.fullmatch(rf"/repos/{REPOSITORY}/issues/(\d+)", path)
        if item:
            number = int(item.group(1))
            if method == "PATCH":
                if self.patch_error is not None:
                    body = io.BytesIO(json.dumps({"message": self.error_message}).encode())
                    raise urllib.error.HTTPError(path, self.patch_error, "refused", Message(), body)
                self.patched.append(number)
                if self.patch_ignored:
                    return {**copy.deepcopy(self.items[number]), **data}
                self.items[number].update(data)
            return copy.deepcopy(self.items[number])
        if method == "GET" and path.startswith(f"/repos/{REPOSITORY}/pulls?"):
            # [?&]page= : a bare page= would match per_page= first.
            page = int(re.search(r"[?&]page=(\d+)", path).group(1))  # type: ignore[union-attr]
            size = int(re.search(r"[?&]per_page=(\d+)", path).group(1))  # type: ignore[union-attr]
            self.pages.append(page)
            prs = sorted(n for n, i in self.items.items() if "pull_request" in i)
            return [{"number": n, "milestone": self.items[n]["milestone"]}
                    for n in prs[(page - 1) * size:page * size]]
        raise AssertionError(f"unexpected request {method} {path}")

    def milestones(self, *, pulls: bool) -> dict[int, Any]:
        return {n: i["milestone"] for n, i in self.items.items()
                if ("pull_request" in i) == pulls}


def pull_request_event(number: int, *, head: str = REPOSITORY,
                       sender: str = "someone") -> dict[str, Any]:
    """A pull_request event: its head repository and the account that caused it."""
    return {"number": number, "sender": {"login": sender},
            "pull_request": {"number": number, "head": {"repo": {"full_name": head}}}}


class MilestoneScriptTests(unittest.TestCase):
    def setUp(self) -> None:
        workflow = Repository().workflows[cw.MILESTONES_FILE]
        source = cw.milestone_script(workflow)
        assert source is not None
        namespace: dict[str, Any] = {"__name__": "pr_milestones"}
        exec(compile(source, cw.MILESTONES_FILE, "exec"), namespace)
        self.script: Callable[[Any, str, Any], list[str]] = namespace["reconcile"]

    def reconcile(self, api: FakeGitHub, repository: str, event: Any) -> list[str]:
        with contextlib.redirect_stdout(io.StringIO()):
            return self.script(api, repository, event)

    def test_pull_request_event_clears_its_milestone(self) -> None:
        api = FakeGitHub({5: {"number": 2}, 6: {"number": 2}}, {})
        self.reconcile(api, REPOSITORY, pull_request_event(5))
        self.assertEqual(api.patched, [5])
        self.assertEqual(api.milestones(pulls=True), {5: None, 6: {"number": 2}})

    def test_pull_request_without_milestone_is_left_alone(self) -> None:
        api = FakeGitHub({5: None}, {})
        self.reconcile(api, REPOSITORY, pull_request_event(5))
        self.assertEqual(api.patched, [])

    def test_scan_clears_every_page_and_no_issue(self) -> None:
        milestone = {"number": 4}
        prs = {n: (milestone if n % 40 == 7 else None) for n in range(1, 251)}
        issues = {n: milestone for n in range(251, 261)}
        api = FakeGitHub(prs, issues)
        self.reconcile(api, REPOSITORY, {"schedule": "17 3 * * *"})
        self.assertEqual(api.pages, [1, 2, 3])
        self.assertEqual(api.patched, [n for n in prs if prs[n] is not None])
        self.assertTrue(any(n > 200 for n in api.patched), "the third page was not cleared")
        self.assertTrue(all(value is None for value in api.milestones(pulls=True).values()))
        self.assertEqual(api.milestones(pulls=False), issues)

    def test_read_only_token_leaves_the_pull_request_to_the_nightly_run(self) -> None:
        for event in (pull_request_event(5, head="someone/fork"),
                      pull_request_event(5, sender="dependabot[bot]")):
            with self.subTest(event=event):
                api = FakeGitHub({5: {"number": 2}}, {})
                api.patch_error = 403
                printed = io.StringIO()
                with contextlib.redirect_stdout(printed):
                    report = self.script(api, REPOSITORY, event)
                self.assertIn("the nightly run removes its milestone", printed.getvalue())
                self.assertEqual(report, ["- PR #5: read-only token; the nightly run removes "
                                          "its milestone"])
                self.assertEqual(api.milestones(pulls=True), {5: {"number": 2}})

    def test_only_the_read_only_refusal_is_accepted(self) -> None:
        # #233: a 403 of a run with a write token, or another 403, still fails.
        cases = [(pull_request_event(5), "Resource not accessible by integration"),
                 (pull_request_event(5, head="someone/fork"), "API rate limit exceeded"),
                 (pull_request_event(5, sender="dependabot[bot]"), "Forbidden")]
        for event, message in cases:
            with self.subTest(event=event, message=message):
                api = FakeGitHub({5: {"number": 2}}, {})
                api.patch_error, api.error_message = 403, message
                with self.assertRaises(urllib.error.HTTPError):
                    self.reconcile(api, REPOSITORY, event)

    def test_other_api_errors_still_fail(self) -> None:
        api = FakeGitHub({5: {"number": 2}}, {})
        api.patch_error = 500
        with self.assertRaises(urllib.error.HTTPError):
            self.reconcile(api, REPOSITORY, pull_request_event(5, head="someone/fork"))
        api.patch_error = 403
        with self.assertRaises(urllib.error.HTTPError):
            self.reconcile(api, REPOSITORY, {"schedule": "17 3 * * *"})

    def test_the_change_is_read_back(self) -> None:
        # #233: a PATCH that answers success but leaves the milestone fails the run.
        api = FakeGitHub({5: {"number": 2}}, {})
        api.patch_ignored = True
        with self.assertRaisesRegex(ValueError, "PR #5 still has a milestone"):
            self.reconcile(api, REPOSITORY, pull_request_event(5))

    def test_summary_lines(self) -> None:
        api = FakeGitHub({5: {"number": 2}, 6: None}, {})
        self.assertEqual(self.reconcile(api, REPOSITORY, pull_request_event(6)),
                         ["- PR #6: no milestone"])
        self.assertEqual(self.reconcile(api, REPOSITORY, {"schedule": "17 3 * * *"}),
                         ["- PR #5: milestone removed", "- 2 pull requests scanned"])

    def test_issue_number_is_refused(self) -> None:
        api = FakeGitHub({5: {"number": 2}}, {9: {"number": 2}})
        with self.assertRaisesRegex(ValueError, "Refusing to change an issue"):
            self.reconcile(api, REPOSITORY, pull_request_event(9))
        self.assertEqual(api.patched, [])
        self.assertEqual(api.milestones(pulls=False), {9: {"number": 2}})


class FakeRuns:
    """The workflow-runs endpoint the watch script reads."""

    def __init__(self, created: list[str]) -> None:
        self.created = created
        self.paths: list[str] = []

    def __call__(self, method: str, path: str) -> Any:
        assert method == "GET"
        self.paths.append(path)
        return {"total_count": len(self.created),
                "workflow_runs": [{"created_at": c} for c in self.created[:1]]}


class WatchScriptTests(unittest.TestCase):
    NOW = datetime(2026, 12, 20, 12, 0, tzinfo=timezone.utc)

    def setUp(self) -> None:
        workflow = Repository().workflows[cw.MILESTONES_FILE]
        source = cw.milestone_script(workflow, "watch")
        assert source is not None
        namespace: dict[str, Any] = {"__name__": "pr_milestones_watch"}
        exec(compile(source, cw.MILESTONES_FILE, "exec"), namespace)
        self.watch: Callable[[Any, str, str, datetime], str] = namespace["watch"]

    def test_recent_scan_passes(self) -> None:
        api = FakeRuns(["2026-12-20T03:21:15Z"])
        line = self.watch(api, REPOSITORY, "main", self.NOW)
        self.assertEqual(line, "- Last successful scheduled scan on main: 2026-12-20 03:21 UTC, "
                               "8 hours ago")
        self.assertEqual(api.paths, [f"/repos/{REPOSITORY}/actions/workflows/pr-milestones.yml/"
                                     "runs?event=schedule&branch=main&status=success&per_page=1"])

    def test_late_scan_fails(self) -> None:
        self.watch(FakeRuns(["2026-12-18T12:00:00Z"]), REPOSITORY, "main", self.NOW)
        with self.assertRaisesRegex(ValueError, "49 hours ago \\(limit 48\\)"):
            self.watch(FakeRuns(["2026-12-18T11:00:00Z"]), REPOSITORY, "main", self.NOW)

    def test_missing_scan_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "No successful scheduled scan on main"):
            self.watch(FakeRuns([]), REPOSITORY, "main", self.NOW)

    def test_malformed_answer_fails(self) -> None:
        with self.assertRaisesRegex(ValueError, "Malformed workflow run list"):
            self.watch(lambda method, path: [], REPOSITORY, "main", self.NOW)


if __name__ == "__main__":
    unittest.main()

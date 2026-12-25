#!/usr/bin/env python3
"""Check a release tag, build its source bundle and verify a published release.

The commands follow RELEASING.md, steps 5 and 6:

- ``check-tag`` refuses a tag unless it is annotated and named ``vX.Y.Z``;
  ``X.Y.Z`` is the newest dated release of CHANGELOG.md and the content of
  VERSION at the tagged commit; that commit is on ``main``; the tag message
  starts with ``vX.Y.Z - <title>``, names the commit on its ``Candidate`` line
  and has a ``Deviations:`` line; and Repository integrity, run by GitHub
  Actions, succeeded on the commit. With ``--notes`` it also writes the draft
  release notes. The Release draft workflow runs it before building anything.
- ``rehearse`` runs the same checks on a commit and a tag message from a
  file, without a tag, so that a non-release ref shows each refusal.
- ``bundle`` writes ``K-LCR-X.Y.Z-source.tar.gz``, from ``git archive`` of the
  commit with fixed gzip metadata, and ``SHA256SUMS``. It archives the commit
  twice and refuses unless both archives are byte-identical.
- ``verify`` checks a published release: the tag checks above; the release is
  published, its title is the tag's first line and its notes name the commit;
  its assets are exactly the bundle and SHA256SUMS, which lists the bundle
  with its SHA-256; each asset has a build-provenance attestation signed by
  the Release draft workflow for that tag; and the milestone whose title
  starts with ``vX.Y.Z - `` is closed with no open issue.

GitHub is read through ``gh api`` (REST) and ``gh attestation verify``;
nothing on GitHub is created, changed or deleted. Exit 0: every check passed;
1: at least one check failed; 2: the command could not run.
"""

from __future__ import annotations

import argparse
import base64
import gzip
import hashlib
import io
import json
import re
import subprocess
import sys
import tempfile
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from pathlib import Path
from typing import Any
from urllib.parse import quote

from check_changelog import SEMVER, released_versions, sections

REPOSITORY = "danielep71/K-LCR"
MAIN = "main"
WORKFLOW = ".github/workflows/release.yml"
INTEGRITY = "Repository integrity"
INTEGRITY_APP = "github-actions"
SUMS = "SHA256SUMS"
TAG_NAME = re.compile(rf"v({SEMVER})")
SHA = re.compile(r"[0-9a-f]{40}")
CANDIDATE = re.compile(r"^Candidate ([0-9a-f]{40})\.?$", re.M)
DEVIATIONS = re.compile(r"^Deviations: *\S", re.M)
SUM_LINE = re.compile(r"([0-9a-f]{64})  ([^/\s]+)")

Api = Callable[[str], Any]
Download = Callable[[str], bytes]
Attest = Callable[[Path, str, str], tuple[bool, str]]


class ApiError(Exception):
    """A GitHub request that failed, such as a 404 for a missing tag."""


@dataclass(frozen=True)
class Tag:
    name: str
    annotated: bool
    commit: str
    message: str

    @property
    def version(self) -> str:
        return self.name[1:]

    @property
    def title(self) -> str:
        return self.message.split("\n", 1)[0].strip()


def bundle_name(version: str) -> str:
    return f"K-LCR-{version}-source.tar.gz"


def gh_api(path: str) -> Any:
    """The parsed JSON of one REST request through the GitHub CLI."""
    try:
        completed = subprocess.run(["gh", "api", path], capture_output=True, text=True,
                                   encoding="utf-8", check=False)
    except OSError as error:
        raise ApiError(f"gh api {path}: {error}") from error
    if completed.returncode != 0:
        detail = (completed.stderr or completed.stdout).strip().splitlines()
        raise ApiError(f"gh api {path}: {detail[-1] if detail else 'failed'}")
    return json.loads(completed.stdout)


def gh_download(path: str) -> bytes:
    """The raw bytes of a release asset, read through the REST API."""
    try:
        completed = subprocess.run(["gh", "api", "-H", "Accept: application/octet-stream", path],
                                   capture_output=True, check=False)
    except OSError as error:
        raise ApiError(f"gh api {path}: {error}") from error
    if completed.returncode != 0:
        detail = completed.stderr.decode("utf-8", "replace").strip().splitlines()
        raise ApiError(f"gh api {path}: {detail[-1] if detail else 'failed'}")
    return completed.stdout


def gh_attest(path: Path, repository: str, tag: str) -> tuple[bool, str]:
    """Verify a file's build-provenance attestation: signed by the Release
    draft workflow, from the tag, on a GitHub-hosted runner."""
    command = ["gh", "attestation", "verify", str(path), "--repo", repository,
               "--signer-workflow", f"{repository}/{WORKFLOW}",
               "--source-ref", f"refs/tags/{tag}", "--deny-self-hosted-runners"]
    try:
        completed = subprocess.run(command, capture_output=True, text=True, encoding="utf-8",
                                   check=False)
    except OSError as error:
        return False, str(error)
    lines = (completed.stdout + completed.stderr).strip().splitlines()
    return completed.returncode == 0, lines[-1] if lines else ""


def read_tag(api: Api, repository: str, name: str) -> Tag:
    """The tag's type, target commit and message, from the API."""
    ref = api(f"repos/{repository}/git/ref/tags/{name}")
    target = ref["object"]
    if target["type"] == "commit":
        return Tag(name, False, str(target["sha"]), "")
    if target["type"] != "tag":
        raise ApiError(f"refs/tags/{name} points at a {target['type']}, not a tag or a commit")
    tag = api(f"repos/{repository}/git/tags/{target['sha']}")
    if tag["object"]["type"] != "commit":
        raise ApiError(f"tag {name} points at a {tag['object']['type']}, not a commit")
    return Tag(name, True, str(tag["object"]["sha"]), str(tag["message"]).replace("\r\n", "\n"))


def read_file(api: Api, repository: str, path: str, commit: str) -> str | None:
    """A file's text at a commit, or None when it does not exist there."""
    try:
        data = api(f"repos/{repository}/contents/{path}?ref={commit}")
    except ApiError:
        return None
    if not isinstance(data, dict) or data.get("type") != "file":
        return None
    return base64.b64decode(str(data["content"])).decode("utf-8").replace("\r\n", "\n")


def message_findings(tag: Tag) -> list[str]:
    findings = []
    if not re.fullmatch(rf"{re.escape(tag.name)} - \S[^\x00-\x1f\x7f]*", tag.title):
        findings.append(f"the first line of the tag message must be '{tag.name} - <title>', "
                        f"not {tag.title!r}")
    candidates = CANDIDATE.findall(tag.message)
    if len(candidates) != 1:
        findings.append(f"the tag message must have exactly one 'Candidate <40-character SHA>.' "
                        f"line, not {len(candidates)}")
    elif candidates[0] != tag.commit:
        findings.append(f"the tag message names candidate {candidates[0]}, but the tag points "
                        f"at {tag.commit}")
    if not DEVIATIONS.search(tag.message):
        findings.append("the tag message has no 'Deviations:' line")
    return findings


def version_findings(api: Api, repository: str, tag: Tag) -> list[str]:
    findings = []
    changelog = read_file(api, repository, "CHANGELOG.md", tag.commit)
    released = released_versions(changelog) if changelog is not None else []
    if changelog is None:
        findings.append(f"CHANGELOG.md does not exist at {tag.commit}")
    elif not released:
        findings.append(f"CHANGELOG.md has no dated release at {tag.commit}")
    elif released[0] != tag.version:
        findings.append(f"the newest dated release of CHANGELOG.md is [{released[0]}], "
                        f"not [{tag.version}]")
    version = read_file(api, repository, "VERSION", tag.commit)
    if version is None:
        findings.append(f"VERSION does not exist at {tag.commit}")
    elif version != f"{tag.version}\n":
        findings.append(f"VERSION holds {version.strip()!r}, not {tag.version!r}")
    return findings


def commit_findings(api: Api, repository: str, commit: str) -> list[str]:
    findings = []
    try:
        status = api(f"repos/{repository}/compare/{commit}...{MAIN}")["status"]
    except ApiError as error:
        status = f"unknown ({error})"
    if status not in ("ahead", "identical"):
        findings.append(f"commit {commit} is not on {MAIN}: comparison status {status}")
    try:
        runs = api(f"repos/{repository}/commits/{commit}/check-runs"
                   f"?check_name={quote(INTEGRITY)}&per_page=100")["check_runs"]
    except ApiError as error:
        return findings + [f"the check runs of {commit} could not be read: {error}"]
    passed = [run for run in runs
              if run.get("name") == INTEGRITY and run.get("conclusion") == "success"
              and (run.get("app") or {}).get("slug") == INTEGRITY_APP]
    if not passed:
        findings.append(f"{INTEGRITY} has not succeeded on {commit} "
                        f"(conclusions: {sorted(str(run.get('conclusion')) for run in runs)})")
    return findings


def tag_checks(api: Api, repository: str, tag: Tag) -> list[str]:
    """Every refusal for a tag whose facts are already known."""
    findings = [] if tag.annotated else [f"tag {tag.name} is lightweight; it must be annotated"]
    if not SHA.fullmatch(tag.commit):
        return findings + [f"tag {tag.name} names no commit"]
    findings += message_findings(tag)
    findings += version_findings(api, repository, tag)
    findings += commit_findings(api, repository, tag.commit)
    return findings


def check_tag(api: Api, repository: str, name: str,
              expect_commit: str | None = None) -> tuple[Tag | None, list[str]]:
    """The tag and every reason to refuse it."""
    if not TAG_NAME.fullmatch(name):
        return None, [f"{name!r} is not a release tag vX.Y.Z"]
    try:
        tag = read_tag(api, repository, name)
    except ApiError as error:
        return None, [f"tag {name} could not be read: {error}"]
    findings = tag_checks(api, repository, tag)
    if expect_commit is not None and expect_commit != tag.commit:
        findings.append(f"the workflow runs on {expect_commit}, but the tag points at {tag.commit}")
    return tag, findings


def release_notes(api: Api, repository: str, tag: Tag) -> str:
    """The draft notes: the candidate, the changelog section and the tag message."""
    changelog = read_file(api, repository, "CHANGELOG.md", tag.commit) or ""
    section = sections(changelog).get(tag.version, (0, []))[1][1:]
    body = "\n".join(section).strip()
    return (f"Candidate `{tag.commit}`.\n\n{body}\n\n## Tag message\n\n"
            f"```text\n{tag.message.rstrip()}\n```\n")


def archive(root: Path, commit: str, version: str) -> bytes:
    """A gzip of `git archive` with no file name and a zero time stamp."""
    tar = subprocess.run(["git", "-C", str(root), "archive", "--format=tar",
                          f"--prefix=K-LCR-{version}/", commit],
                         capture_output=True, check=True).stdout
    buffer = io.BytesIO()
    with gzip.GzipFile(filename="", mode="wb", fileobj=buffer, compresslevel=9,
                       mtime=0) as packed:
        packed.write(tar)
    return buffer.getvalue()


def sums_text(files: dict[str, bytes]) -> str:
    return "".join(f"{hashlib.sha256(data).hexdigest()}  {name}\n"
                   for name, data in sorted(files.items()))


def bundle(root: Path, commit: str, version: str, output: Path) -> list[str]:
    """Write the bundle and SHA256SUMS; the findings that stopped it, if any."""
    if not re.fullmatch(SEMVER, version):
        return [f"{version!r} is not a version X.Y.Z"]
    if not SHA.fullmatch(commit):
        return [f"{commit!r} is not a 40-character commit SHA"]
    first, second = archive(root, commit, version), archive(root, commit, version)
    if first != second:
        return [f"two archives of {commit} differ; the bundle is not reproducible"]
    output.mkdir(parents=True, exist_ok=True)
    name = bundle_name(version)
    (output / name).write_bytes(first)
    (output / SUMS).write_text(sums_text({name: first}), encoding="utf-8", newline="\n")
    return []


def sums_findings(sums: bytes, files: dict[str, bytes]) -> list[str]:
    """SHA256SUMS lists exactly the other assets, each with its SHA-256."""
    listed: dict[str, str] = {}
    for line in sums.decode("utf-8", "replace").splitlines():
        match = SUM_LINE.fullmatch(line)
        if not match:
            return [f"{SUMS}: malformed line {line!r}"]
        listed[match.group(2)] = match.group(1)
    findings = []
    if sorted(listed) != sorted(files):
        findings.append(f"{SUMS} lists {sorted(listed)}, the release has {sorted(files)}")
    for name, data in sorted(files.items()):
        if name in listed and listed[name] != hashlib.sha256(data).hexdigest():
            findings.append(f"{SUMS}: the SHA-256 of {name} does not match")
    return findings


def release_findings(release: dict[str, Any], tag: Tag) -> list[str]:
    findings = []
    if release.get("draft") or release.get("prerelease"):
        findings.append(f"the release of {tag.name} is a draft or a pre-release")
    if release.get("name") != tag.title:
        findings.append(f"the release title is {release.get('name')!r}, not the tag's first "
                        f"line {tag.title!r}")
    if tag.commit not in str(release.get("body") or ""):
        findings.append(f"the release notes do not name the candidate {tag.commit}")
    return findings


def asset_findings(release: dict[str, Any], tag: Tag, download: Download,
                   attest: Attest, repository: str) -> list[str]:
    assets = {str(asset["name"]): asset for asset in release.get("assets") or []}
    expected = sorted([bundle_name(tag.version), SUMS])
    if sorted(assets) != expected:
        return [f"the release assets are {sorted(assets)}, not exactly {expected}"]
    try:
        files = {name: download(f"repos/{repository}/releases/assets/{asset['id']}")
                 for name, asset in assets.items()}
    except ApiError as error:
        return [f"the assets could not be downloaded: {error}"]
    sums = files.pop(SUMS)
    findings = sums_findings(sums, files)
    with tempfile.TemporaryDirectory(prefix="release-") as directory:
        for name, data in sorted({**files, SUMS: sums}.items()):
            path = Path(directory) / name
            path.write_bytes(data)
            ok, detail = attest(path, repository, tag.name)
            if not ok:
                findings.append(f"{name} has no valid attestation from {WORKFLOW} for "
                                f"{tag.name}: {detail}")
    return findings


def milestone_findings(api: Api, repository: str, tag: Tag) -> list[str]:
    milestones: list[dict[str, Any]] = []
    try:
        for page in range(1, 101):
            batch = api(f"repos/{repository}/milestones?state=all&per_page=100&page={page}")
            milestones += batch
            if len(batch) < 100:
                break
    except ApiError as error:
        return [f"the milestones could not be read: {error}"]
    matching = [m for m in milestones if str(m.get("title", "")).startswith(f"{tag.name} - ")]
    if len(matching) != 1:
        return [f"{len(matching)} milestones have a title starting with '{tag.name} - '; "
                "expected 1"]
    milestone = matching[0]
    findings = []
    if milestone.get("state") != "closed":
        findings.append(f"milestone {milestone['title']!r} is not closed")
    if milestone.get("open_issues") != 0:
        findings.append(f"milestone {milestone['title']!r} has {milestone.get('open_issues')} "
                        "open issues")
    return findings


def verify(api: Api, download: Download, attest: Attest, repository: str,
           name: str) -> list[str]:
    """Every reason a published release does not pass the checks of step 6."""
    tag, findings = check_tag(api, repository, name)
    if tag is None:
        return findings
    try:
        release = api(f"repos/{repository}/releases/tags/{name}")
    except ApiError as error:
        return findings + [f"no published release for {name}: {error}"]
    findings += release_findings(release, tag)
    findings += asset_findings(release, tag, download, attest, repository)
    findings += milestone_findings(api, repository, tag)
    return findings


def report(command: str, findings: Sequence[str]) -> int:
    for finding in findings:
        print(f"REFUSED: {finding}")
    print(f"release {command}: {'FAIL' if findings else 'PASS'} ({len(findings)} findings)")
    return 1 if findings else 0


def write_outputs(path: Path, tag: Tag) -> None:
    with path.open("a", encoding="utf-8", newline="\n") as handle:
        handle.write(f"version={tag.version}\ncommit={tag.commit}\ntitle={tag.title}\n")


def parse_args(argv: Sequence[str] | None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n", 1)[0])
    parser.add_argument("--repository", default=REPOSITORY)
    commands = parser.add_subparsers(dest="command", required=True)
    check = commands.add_parser("check-tag", help="refuse a tag that may not be released")
    check.add_argument("--tag", required=True)
    check.add_argument("--expect-commit", help="the commit the workflow runs on")
    check.add_argument("--notes", type=Path, help="write the draft release notes here")
    check.add_argument("--github-output", type=Path, help="append version, commit and title")
    rehearse = commands.add_parser("rehearse", help="the tag checks without a tag")
    rehearse.add_argument("--tag", required=True, help="the vX.Y.Z the tag would have")
    rehearse.add_argument("--commit", required=True)
    rehearse.add_argument("--message-file", type=Path, required=True)
    build = commands.add_parser("bundle", help="write the source bundle and SHA256SUMS")
    build.add_argument("--root", type=Path, default=Path(__file__).resolve().parents[1])
    build.add_argument("--commit", required=True)
    build.add_argument("--version", required=True)
    build.add_argument("--output", type=Path, required=True)
    published = commands.add_parser("verify", help="check a published release, read-only")
    published.add_argument("--tag", required=True)
    return parser.parse_args(argv)


def main(argv: Sequence[str] | None = None, api: Api = gh_api, download: Download = gh_download,
         attest: Attest = gh_attest) -> int:
    args = parse_args(argv)
    try:
        if args.command == "bundle":
            return report("bundle", bundle(args.root, args.commit, args.version, args.output))
        if args.command == "verify":
            return report("verify", verify(api, download, attest, args.repository, args.tag))
        if args.command == "rehearse":
            if not TAG_NAME.fullmatch(args.tag):
                return report("rehearse", [f"{args.tag!r} is not a release tag vX.Y.Z"])
            message = args.message_file.read_text(encoding="utf-8").replace("\r\n", "\n")
            rehearsed = Tag(args.tag, True, args.commit, message)
            return report("rehearse", tag_checks(api, args.repository, rehearsed))
        tag, findings = check_tag(api, args.repository, args.tag, args.expect_commit)
        if tag is not None and not findings:
            if args.notes is not None:
                args.notes.write_text(release_notes(api, args.repository, tag),
                                      encoding="utf-8", newline="\n")
            if args.github_output is not None:
                write_outputs(args.github_output, tag)
        return report("check-tag", findings)
    except (OSError, subprocess.CalledProcessError, ValueError, KeyError, TypeError) as error:
        print(f"release {args.command}: could not run: {error}")
        return 2


if __name__ == "__main__":
    sys.exit(main())

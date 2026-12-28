"""Tests of release.py: each refusal of check-tag and verify against a fake API,
and the reproducible bundle on a temporary Git repository."""

from __future__ import annotations

import base64
import contextlib
import copy
import hashlib
import io
import subprocess
import tarfile
import tempfile
import unittest
from pathlib import Path
from typing import Any

import release

REPO = "owner/repo"
COMMIT = "a" * 40
TAG_SHA = "b" * 40
CHANGELOG = """# Changelog

## [Unreleased]

## [1.2.0] - 2027-01-15

### Added

- The thing.

## [1.1.0] - 2026-12-01

- Older.

[Unreleased]: https://github.com/owner/repo/compare/v1.2.0...HEAD
[1.2.0]: https://github.com/owner/repo/releases/tag/v1.2.0
[1.1.0]: https://github.com/owner/repo/releases/tag/v1.1.0
"""
MESSAGE = (f"v1.2.0 - Milestone title\n\nCandidate {COMMIT}.\n"
           "Repository integrity: run 1 PASS.\nExcel: none.\nCloseout: #1.\nDeviations: none.\n")
BUNDLE = release.bundle_name("1.2.0")
BUNDLE_BYTES = b"bundle bytes"
SUMS_BYTES = f"{hashlib.sha256(BUNDLE_BYTES).hexdigest()}  {BUNDLE}\n".encode()


def content(text: str) -> dict[str, str]:
    return {"type": "file", "content": base64.b64encode(text.encode()).decode()}


def responses() -> dict[str, Any]:
    """The API of a repository whose v1.2.0 passes every check."""
    return {
        f"repos/{REPO}/git/ref/tags/v1.2.0": {"object": {"type": "tag", "sha": TAG_SHA}},
        f"repos/{REPO}/git/tags/{TAG_SHA}": {"object": {"type": "commit", "sha": COMMIT},
                                             "message": MESSAGE},
        f"repos/{REPO}/contents/CHANGELOG.md?ref={COMMIT}": content(CHANGELOG),
        f"repos/{REPO}/contents/VERSION?ref={COMMIT}": content("1.2.0\n"),
        f"repos/{REPO}/compare/{COMMIT}...main": {"status": "ahead"},
        f"repos/{REPO}/commits/{COMMIT}/check-runs?check_name=Repository%20integrity"
        "&per_page=100": {"check_runs": [{"name": "Repository integrity",
                                          "conclusion": "success",
                                          "app": {"slug": "github-actions"}}]},
        f"repos/{REPO}/releases/tags/v1.2.0": {
            "draft": False, "prerelease": False, "name": "v1.2.0 - Milestone title",
            "body": f"Candidate `{COMMIT}`.",
            "assets": [{"name": BUNDLE, "id": 1}, {"name": "SHA256SUMS", "id": 2}]},
        f"repos/{REPO}/milestones?state=all&per_page=100&page=1": [
            {"title": "v1.2.0 - Milestone title", "state": "closed", "open_issues": 0},
            {"title": "v1.1.0 - Older", "state": "open", "open_issues": 3}],
    }


class FakeGitHub:
    def __init__(self) -> None:
        self.api_data = responses()
        self.assets = {f"repos/{REPO}/releases/assets/1": BUNDLE_BYTES,
                       f"repos/{REPO}/releases/assets/2": SUMS_BYTES}
        self.unattested: set[str] = set()
        self.attested: list[tuple[str, str, str]] = []

    def api(self, path: str) -> Any:
        if path not in self.api_data:
            raise release.ApiError(f"gh api {path}: Not Found (HTTP 404)")
        return copy.deepcopy(self.api_data[path])

    def download(self, path: str) -> bytes:
        if path not in self.assets:
            raise release.ApiError(f"gh api {path}: Not Found (HTTP 404)")
        return self.assets[path]

    def attest(self, path: Path, repository: str, tag: str) -> tuple[bool, str]:
        self.attested.append((path.name, repository, tag))
        return path.name not in self.unattested, "no matching attestation"

    def tag(self) -> dict[str, Any]:
        result: dict[str, Any] = self.api_data[f"repos/{REPO}/git/tags/{TAG_SHA}"]
        return result

    def check(self, name: str = "v1.2.0") -> list[str]:
        return release.check_tag(self.api, REPO, name)[1]

    def verify(self) -> list[str]:
        return release.verify(self.api, self.download, self.attest, REPO, "v1.2.0")


class CheckTagTests(unittest.TestCase):
    def setUp(self) -> None:
        self.gh = FakeGitHub()

    def assertRefused(self, fragment: str, findings: list[str] | None = None) -> None:
        found = self.gh.check() if findings is None else findings
        self.assertTrue(any(fragment in finding for finding in found),
                        f"no finding containing {fragment!r} in {found}")

    def test_valid_tag_passes(self) -> None:
        tag, findings = release.check_tag(self.gh.api, REPO, "v1.2.0", COMMIT)
        self.assertEqual(findings, [])
        assert tag is not None
        self.assertEqual((tag.version, tag.commit, tag.title),
                         ("1.2.0", COMMIT, "v1.2.0 - Milestone title"))

    def test_name_must_be_vxyz(self) -> None:
        for name in ("1.2.0", "v1.2", "v01.2.0", "v1.2.0-rc1", "release-1.2.0"):
            with self.subTest(name=name):
                self.assertRefused("is not a release tag vX.Y.Z", self.gh.check(name))

    def test_missing_tag(self) -> None:
        self.assertRefused("could not be read", self.gh.check("v9.9.9"))

    def test_lightweight_tag(self) -> None:
        self.gh.api_data[f"repos/{REPO}/git/ref/tags/v1.2.0"] = {
            "object": {"type": "commit", "sha": COMMIT}}
        self.assertRefused("is lightweight")
        self.assertRefused("exactly one 'Candidate")

    def test_tag_of_a_tree(self) -> None:
        self.gh.tag()["object"] = {"type": "tree", "sha": COMMIT}
        self.assertRefused("not a commit")

    def test_first_line_names_the_tag(self) -> None:
        for title in ("v1.2.1 - Milestone title", "v1.2.0 -", "v1.2.0 - Title\rinjected",
                      "v1.2.0 - Title\x00"):
            with self.subTest(title=title):
                self.gh.tag()["message"] = MESSAGE.replace("v1.2.0 - Milestone title", title, 1)
                self.assertRefused("first line of the tag message")

    def test_candidate_line_missing_or_repeated(self) -> None:
        for message in (MESSAGE.replace("Candidate", "Commit"),
                        MESSAGE + f"Candidate {COMMIT}.\n"):
            with self.subTest(message=message):
                self.gh.tag()["message"] = message
                self.assertRefused("exactly one 'Candidate")

    def test_candidate_names_another_commit(self) -> None:
        self.gh.tag()["message"] = MESSAGE.replace(COMMIT, "c" * 40)
        self.assertRefused("but the tag points at")

    def test_deviations_line(self) -> None:
        for message in (MESSAGE.replace("Deviations: none.\n", ""),
                        MESSAGE.replace("Deviations: none.", "Deviations:")):
            with self.subTest(message=message):
                self.gh.tag()["message"] = message
                self.assertRefused("no 'Deviations:' line")

    def test_changelog_newest_release(self) -> None:
        self.gh.api_data[f"repos/{REPO}/contents/CHANGELOG.md?ref={COMMIT}"] = content(
            CHANGELOG.replace("## [1.2.0] - 2027-01-15\n\n### Added\n\n- The thing.\n\n", ""))
        self.assertRefused("newest dated release of CHANGELOG.md is [1.1.0]")

    def test_changelog_without_release_or_missing(self) -> None:
        path = f"repos/{REPO}/contents/CHANGELOG.md?ref={COMMIT}"
        self.gh.api_data[path] = content("# Changelog\n\n## [Unreleased]\n")
        self.assertRefused("has no dated release")
        del self.gh.api_data[path]
        self.assertRefused("CHANGELOG.md does not exist")

    def test_version_file(self) -> None:
        path = f"repos/{REPO}/contents/VERSION?ref={COMMIT}"
        for text in ("1.1.0\n", "1.2.0", "1.2.0\n\n"):
            with self.subTest(text=text):
                self.gh.api_data[path] = content(text)
                self.assertRefused("VERSION holds")
        del self.gh.api_data[path]
        self.assertRefused("VERSION does not exist")

    def test_commit_must_be_on_main(self) -> None:
        path = f"repos/{REPO}/compare/{COMMIT}...main"
        for status in ("behind", "diverged"):
            with self.subTest(status=status):
                self.gh.api_data[path] = {"status": status}
                self.assertRefused("is not on main")
        self.gh.api_data[path] = {"status": "identical"}
        self.assertEqual(self.gh.check(), [])
        del self.gh.api_data[path]
        self.assertRefused("is not on main")

    def test_integrity_must_have_succeeded(self) -> None:
        path = next(key for key in self.gh.api_data if "check-runs" in key)
        run = {"name": "Repository integrity", "conclusion": "success",
               "app": {"slug": "github-actions"}}
        for runs in ([], [{**run, "conclusion": "failure"}], [{**run, "conclusion": None}],
                     [{**run, "app": {"slug": "another-app"}}], [{**run, "name": "Other"}]):
            with self.subTest(runs=runs):
                self.gh.api_data[path] = {"check_runs": runs}
                self.assertRefused("has not succeeded")
        del self.gh.api_data[path]
        self.assertRefused("could not be read")

    def test_workflow_commit_must_be_the_tag_commit(self) -> None:
        findings = release.check_tag(self.gh.api, REPO, "v1.2.0", "d" * 40)[1]
        self.assertRefused("but the tag points at", findings)

    def test_notes_and_outputs(self) -> None:
        with tempfile.TemporaryDirectory() as directory:
            notes, output = Path(directory) / "notes.md", Path(directory) / "output"
            with contextlib.redirect_stdout(io.StringIO()):
                code = release.main(["--repository", REPO, "check-tag", "--tag", "v1.2.0",
                                     "--notes", str(notes), "--github-output", str(output)],
                                    api=self.gh.api)
            self.assertEqual(code, 0)
            text = notes.read_text(encoding="utf-8")
            self.assertTrue(text.startswith(f"Candidate `{COMMIT}`.\n\n### Added\n\n- The thing."))
            self.assertIn(MESSAGE.rstrip(), text)
            self.assertNotIn("Older", text)
            self.assertEqual(output.read_text(encoding="utf-8"),
                             f"version=1.2.0\ncommit={COMMIT}\ntitle=v1.2.0 - Milestone title\n")

    def test_refused_tag_writes_nothing(self) -> None:
        self.gh.tag()["message"] = MESSAGE.replace("Deviations: none.\n", "")
        with tempfile.TemporaryDirectory() as directory:
            notes = Path(directory) / "notes.md"
            stdout = io.StringIO()
            with contextlib.redirect_stdout(stdout):
                code = release.main(["--repository", REPO, "check-tag", "--tag", "v1.2.0",
                                     "--notes", str(notes)], api=self.gh.api)
            self.assertEqual(code, 1)
            self.assertFalse(notes.exists())
            self.assertIn("REFUSED: the tag message has no 'Deviations:' line", stdout.getvalue())

    def test_rehearse_needs_no_tag(self) -> None:
        del self.gh.api_data[f"repos/{REPO}/git/ref/tags/v1.2.0"]
        with tempfile.TemporaryDirectory() as directory:
            message = Path(directory) / "message.txt"
            message.write_text(MESSAGE, encoding="utf-8")
            argv = ["--repository", REPO, "rehearse", "--tag", "v1.2.0", "--commit", COMMIT,
                    "--message-file", str(message)]
            with contextlib.redirect_stdout(io.StringIO()):
                self.assertEqual(release.main(argv, api=self.gh.api), 0)
                self.gh.api_data[f"repos/{REPO}/compare/{COMMIT}...main"] = {"status": "behind"}
                self.assertEqual(release.main(argv, api=self.gh.api), 1)
                argv[4] = "1.2.0"
                self.assertEqual(release.main(argv, api=self.gh.api), 1)


class VerifyTests(unittest.TestCase):
    def setUp(self) -> None:
        self.gh = FakeGitHub()
        self.release: dict[str, Any] = self.gh.api_data[f"repos/{REPO}/releases/tags/v1.2.0"]

    def assertRefused(self, fragment: str) -> None:
        found = self.gh.verify()
        self.assertTrue(any(fragment in finding for finding in found),
                        f"no finding containing {fragment!r} in {found}")

    def test_published_release_passes(self) -> None:
        self.assertEqual(self.gh.verify(), [])
        self.assertEqual(sorted(self.gh.attested),
                         [(BUNDLE, REPO, "v1.2.0"), ("SHA256SUMS", REPO, "v1.2.0")])

    def test_tag_findings_are_included(self) -> None:
        self.gh.tag()["message"] = MESSAGE.replace("Deviations: none.\n", "")
        self.assertRefused("no 'Deviations:' line")

    def test_no_published_release(self) -> None:
        del self.gh.api_data[f"repos/{REPO}/releases/tags/v1.2.0"]
        self.assertRefused("no published release")

    def test_draft_or_prerelease(self) -> None:
        for key in ("draft", "prerelease"):
            with self.subTest(key=key):
                self.gh.api_data[f"repos/{REPO}/releases/tags/v1.2.0"] = {
                    **self.release, key: True}
                self.assertRefused("a draft or a pre-release")

    def test_title_and_notes(self) -> None:
        self.release["name"] = "v1.2.0"
        self.assertRefused("the release title is")
        self.release["body"] = "Notes without the commit."
        self.assertRefused("do not name the candidate")

    def test_exact_assets(self) -> None:
        extra = {"name": "K-LCR.xlsm", "id": 3}
        for assets in (self.release["assets"][:1], [*self.release["assets"], extra], []):
            with self.subTest(assets=assets):
                self.release["assets"] = assets
                self.assertRefused("the release assets are")

    def test_sums_must_match(self) -> None:
        sums = f"repos/{REPO}/releases/assets/2"
        cases = {
            f"{'0' * 64}  {BUNDLE}\n".encode(): "does not match",
            SUMS_BYTES + f"{'0' * 64}  other.zip\n".encode(): "lists",
            b"not a sums line\n": "malformed line",
            SUMS_BYTES.replace(b"  ", b" *"): "malformed line",
        }
        for data, fragment in cases.items():
            with self.subTest(data=data):
                self.gh.assets[sums] = data
                self.assertRefused(fragment)

    def test_download_failure(self) -> None:
        del self.gh.assets[f"repos/{REPO}/releases/assets/1"]
        self.assertRefused("could not be downloaded")

    def test_attestation(self) -> None:
        for name in (BUNDLE, "SHA256SUMS"):
            with self.subTest(name=name):
                self.gh.unattested = {name}
                self.assertRefused(f"{name} has no valid attestation")

    def test_milestone(self) -> None:
        milestones: list[dict[str, Any]] = self.gh.api_data[
            f"repos/{REPO}/milestones?state=all&per_page=100&page=1"]
        milestones[0]["state"] = "open"
        self.assertRefused("is not closed")
        milestones[0].update(state="closed", open_issues=1)
        self.assertRefused("has 1 open issues")
        milestones[0]["title"] = "v1.2.1 - Other"
        self.assertRefused("0 milestones have a title starting with 'v1.2.0 - '")
        milestones.append({"title": "v1.2.0 - Twice", "state": "closed", "open_issues": 0})
        milestones.append({"title": "v1.2.0 - Again", "state": "closed", "open_issues": 0})
        self.assertRefused("2 milestones")

    def test_milestone_on_a_later_page(self) -> None:
        first = f"repos/{REPO}/milestones?state=all&per_page=100&page=1"
        later = self.gh.api_data[first]
        self.gh.api_data[first] = [{"title": f"v0.{n}.0 - Old", "state": "closed",
                                    "open_issues": 0} for n in range(100)]
        self.gh.api_data[f"repos/{REPO}/milestones?state=all&per_page=100&page=2"] = later
        self.assertEqual(self.gh.verify(), [])
        del self.gh.api_data[f"repos/{REPO}/milestones?state=all&per_page=100&page=2"]
        self.assertRefused("the milestones could not be read")


class BundleTests(unittest.TestCase):
    def setUp(self) -> None:
        self.directory = tempfile.TemporaryDirectory()
        self.root = Path(self.directory.name) / "repo"
        self.root.mkdir()
        self.git("init", "-q", "--template=")
        (self.root / "README.md").write_text("readme\n", encoding="utf-8")
        (self.root / ".gitattributes").write_text(".github export-ignore\n", encoding="utf-8")
        (self.root / ".github").mkdir()
        (self.root / ".github" / "ci.yml").write_text("on: push\n", encoding="utf-8")
        self.git("add", ".")
        self.git("-c", "user.name=Test", "-c", "user.email=test@example.invalid",
                 "commit", "-q", "-m", "first")
        self.commit = self.git("rev-parse", "HEAD").strip()

    def tearDown(self) -> None:
        self.directory.cleanup()

    def git(self, *args: str) -> str:
        return subprocess.run(["git", "-C", str(self.root), *args], capture_output=True,
                              text=True, check=True).stdout

    def build(self, output: str) -> Path:
        folder = Path(self.directory.name) / output
        self.assertEqual(release.bundle(self.root, self.commit, "1.2.0", folder), [])
        return folder

    def test_two_builds_are_identical(self) -> None:
        first, second = self.build("one"), self.build("two")
        self.assertEqual((first / BUNDLE).read_bytes(), (second / BUNDLE).read_bytes())
        self.assertEqual(sorted(path.name for path in first.iterdir()), sorted([BUNDLE, "SHA256SUMS"]))

    def test_gzip_metadata_is_fixed(self) -> None:
        data = (self.build("one") / BUNDLE).read_bytes()
        self.assertEqual(data[:4], b"\x1f\x8b\x08\x00")  # no file name flag
        self.assertEqual(data[4:8], b"\x00\x00\x00\x00")  # mtime 0

    def test_content_and_sums(self) -> None:
        folder = self.build("one")
        data = (folder / BUNDLE).read_bytes()
        with tarfile.open(fileobj=io.BytesIO(data), mode="r:gz") as bundle:
            listing = [member.name + ("/" if member.isdir() else "") for member in bundle]
        self.assertEqual(sorted(listing), ["K-LCR-1.2.0/", "K-LCR-1.2.0/.gitattributes",
                                           "K-LCR-1.2.0/README.md"])
        self.assertEqual((folder / "SHA256SUMS").read_text(encoding="utf-8"),
                         f"{hashlib.sha256(data).hexdigest()}  {BUNDLE}\n")
        self.assertEqual(release.sums_findings((folder / "SHA256SUMS").read_bytes(),
                                               {BUNDLE: data}), [])

    def test_refuses_bad_input(self) -> None:
        folder = Path(self.directory.name) / "none"
        self.assertIn("is not a version", release.bundle(self.root, self.commit, "1.2", folder)[0])
        self.assertIn("40-character", release.bundle(self.root, "HEAD", "1.2.0", folder)[0])
        self.assertFalse(folder.exists())

    def test_unknown_commit_cannot_run(self) -> None:
        with contextlib.redirect_stdout(io.StringIO()) as stdout:
            code = release.main(["bundle", "--root", str(self.root), "--commit", "f" * 40,
                                 "--version", "1.2.0", "--output",
                                 str(Path(self.directory.name) / "out")])
        self.assertEqual(code, 2)
        self.assertIn("could not run", stdout.getvalue())


if __name__ == "__main__":
    unittest.main()

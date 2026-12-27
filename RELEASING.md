# 🚀 Releasing

How a milestone is closed and how a version is prepared and published. The
branches and the integration and synchronization pull requests are in
[GOVERNANCE.md](docs/GOVERNANCE.md#-release-integration-and-synchronization);
the version and changelog rules are in
[CHANGELOG.md](CHANGELOG.md#date-and-version-rules).

> [!IMPORTANT]
> Nothing is versioned, tagged or published unless I decide it. Closing a
> milestone, or integrating a release branch into `main`, publishes nothing.
> Unreleased work stays under `## [Unreleased]`.

<a id="current-status"></a>

## 🧭 Current status

| Item | State |
| --- | --- |
| Released versions | 0.2.0, dated 2026-12-26; I published it on 2026-12-27 as the annotated tag `v0.2.0` on `743efbe` and its GitHub release (#249) |
| `VERSION` | `0.2.0`, created by the preparation of 0.2.0 (#249) |
| Active release branch | `release/0.3.0`, since 2026-12-27 (#356); `release/0.2.0` and `release/0.1.0` are retired and frozen |
| Open milestones | *v0.3.0 - Architecture and regulatory alignment*, due 2027-01-17, and the later milestones up to *v1.0.0 - First release*, due 2027-06-30; I closed *v0.2.0 - Prototype setup* on 2026-12-27 (#249) |
| v0.1.0 outcome | Closed without a release, by my decision of 2026-11-07 (#23): no tag, no published version, and the changelog stays under `[Unreleased]`; I closed the milestone *v0.1.0 - Repo setup* on 2026-12-11; this record gave 2026-11-13 from #174, but the milestone stayed open on GitHub until then (#229) |

<a id="what-a-version-means"></a>

## 🎯 What a version means

A K-LCR version states what the repository holds at one commit. It never
certifies a regulatory interpretation, a numerical result or a host.

| Version | What it can contain |
| --- | --- |
| **v0.1.0 - Repo setup** | Governance, tooling, checks, the source register, the contracts, the test-case format and the static VBA rules. **No VBA source, no workbook, no LCR calculation and no Excel run.** I closed it on 2026-12-11 without a release, so it has no release notes and no asset. |
| **v0.2.0 - Prototype setup** | Everything of v0.1.0, plus the neutral VBA test scaffold, the macro-free host template and its source synchronization, the Excel run bound to a candidate, the prototype workbook source and the release tooling. **The prototype calculates an LCR that no `published` or `independent` case validates**, and its own run has not been run in Excel. Its assets are the source bundle and `SHA256SUMS`; no workbook (#249). |
| Later `0.y.z` | Implementation work. Each release lists which rules are implemented, which are validated by `published` or `independent` cases ([VALIDATION_PLAN.md](docs/methodology/VALIDATION_PLAN.md#-evidence-for-a-validated-rule)), under which source edition and parameter set, and which host was tested. |
| `1.0.0` and later | Only once I decide that calculation results, the input and output contracts and the public VBA API are stable enough to promise compatibility. |

<a id="versioning"></a>

## 🏷️ Versioning

| Item | Convention |
| --- | --- |
| Version | Semantic Versioning, `MAJOR.MINOR.PATCH`; `0.y.z` during initial development ([rules](CHANGELOG.md#date-and-version-rules)) |
| Release branch | `release/X.Y.Z`, without `v`, opened only when I decide to ([GOVERNANCE.md](docs/GOVERNANCE.md#-ownership-and-development-target)) |
| Milestone | `vX.Y.Z - <title>`, on issues only ([Milestones](#milestones)) |
| `VERSION` | One `X.Y.Z` line at the root. Created in the release preparation pull request, never before; afterwards it always names the newest released version |
| Changelog | Work stays under `## [Unreleased]`; preparation moves it to `## [X.Y.Z] - YYYY-MM-DD` |
| Tag | Annotated `vX.Y.Z` on the candidate commit on `main`. The **Protect release tags** ruleset blocks its deletion, updates and force pushes ([settings](docs/REPOSITORY_SETTINGS.md#rulesets)); it does not block creation |
| GitHub Release | A draft created from the tag by the **Release draft** workflow, with the source bundle `K-LCR-X.Y.Z-source.tar.gz` and `SHA256SUMS` as its only assets; I complete its notes and publish it. No workbook asset until one is packaged |

The `changelog` gate of `python tools/check.py` ties `CHANGELOG.md`,
`VERSION`, the *Current status* above and the README together: no `VERSION`
before a dated release, and from then on `VERSION` equal to the newest one.

<a id="milestones"></a>

## 🗓️ Milestones

- **Issues only.** A milestone is set on issues, never on pull requests; the
  **Keep milestones issue-only** workflow removes one set on a pull request
  (#107). Pull requests carry the labels of their issue.
- **Due date and end dates.** Every milestone has a due date. Every issue in
  it has a target end date earlier than that due date, as
  [GOVERNANCE.md](docs/GOVERNANCE.md#-issues) describes; Issue triage reports
  an issue whose date is missing or not earlier.
- **Overdue work.** When an issue passes its target end date, I either set a
  new date, with a dated line in its Planning section (`Rescheduled on
  YYYY-MM-DD from <old> to <new>: <reason>`), still earlier than the due
  date, or move it as below. Its dependent issues are reviewed on the same
  day. A milestone due date is changed only by my decision, recorded in the
  milestone description.
- **Deferred work.** An issue leaves a milestone only by my decision: it moves
  to a later milestone with a dated *Scope change* section giving the reason
  and the new target end date, and every issue that named it as a
  prerequisite is updated. Silence is not a deferral.
- **Closure.** A milestone is closed only when every issue in it is closed
  with a Resolution section or moved with a scope-change note, and its
  closeout record is complete ([below](#closing-a-milestone)). Closing it
  publishes nothing.

<a id="closing-a-milestone"></a>

## 🧾 Closing a milestone

Copy the [closeout template](docs/release/CLOSEOUT.md) into the milestone's
closing issue (#23 for v0.1.0) and fill it from runs on the candidate:

1. Every remaining issue is closed or moved.
2. The release branch is integrated into `main` and synchronized back
   ([GOVERNANCE.md](docs/GOVERNANCE.md#-release-integration-and-synchronization)).
   The integration merge commit is the **candidate**: record its full SHA.
3. From a fresh clone of the candidate, run the checks of
   [step 3](#3-run-the-checks) below, and confirm that Repository integrity,
   label drift and Issue triage are green.
4. Record the file audit, the documentation audit and the settings evidence
   the milestone requires (for v0.1.0: #21, #22 and #16).
5. Write the scope statement: what the milestone delivers and what it does
   not certify.
6. I decide whether the milestone is also released. If not, close it: the
   changelog stays under `## [Unreleased]`, and a later release includes it.
   If so, continue with the preparation below.

<a id="release-invariants"></a>

## 🔒 Release invariants

A version may be published only when:

1. one exact candidate commit is frozen: the merge commit that integrates the
   release branch into `main`;
2. the changelog section for the version is dated and matches what the
   candidate contains;
3. `python tools/check.py --ci` passes from a fresh clone of the candidate,
   and the hosted Repository integrity check is green on it;
4. when the candidate contains VBA, it is imported, compiled and run in Excel
   on the supported host, with the evidence bound to the candidate as
   [INSTALLATION.md](INSTALLATION.md#-importing-vba-into-excel) describes for
   the import (#14) and
   [Recording host evidence](INSTALLATION.md#-recording-host-evidence) for
   the evidence (#15); a version
   without VBA, such as v0.1.0, records "no Excel run" as a deviation;
5. the annotated tag targets the candidate; and
6. the checks after publication pass.

If the source changes after steps 3 and 4, the evidence is stale and is
produced again for the new candidate.

## 🪜 Preparing and publishing a version

Preparation (steps 1 to 4) changes only the repository and publishes
nothing; it can stop at any point. Publication (steps 5 and 6) needs my
separate decision.

### 1. Finalize the changelog and `VERSION`

In a task pull request into the release branch:

- move the `[Unreleased]` entries into `## [X.Y.Z] - YYYY-MM-DD`, and add its
  link reference, `[X.Y.Z]: https://github.com/danielep71/K-LCR/releases/tag/vX.Y.Z`;
- keep an empty `## [Unreleased]` section, with its link reference changed to
  `https://github.com/danielep71/K-LCR/compare/vX.Y.Z...HEAD`;
- create `VERSION`, or update it, to `X.Y.Z`;
- update *Current status* above, and remove the changelog's "No version has
  been released" sentence for the first release.

The `changelog` gate fails until these agree. It also fails on a placeholder
line, such as `TBD`, in a version section, and on a "Release Candidate"
mention or an unchecked task-list item in `README.md`.

### 2. Integrate and freeze the candidate

Integrate the release branch into `main` and synchronize it back, as
[GOVERNANCE.md](docs/GOVERNANCE.md#-release-integration-and-synchronization)
describes; the integration needs my authorization for that candidate. The
integration merge commit is the candidate: record its full SHA. Until the
tag exists, the release branch takes only fixes for a gate that failed on the
candidate; each is integrated again, and the new merge commit becomes the
candidate.

### 3. Run the checks

From a fresh clone of the candidate:

```sh
git switch --detach FULL_SHA
git status --short
python tools/check.py --ci
```

`git status --short` prints nothing, and
`test-results/repository-integrity.json` names `FULL_SHA` with every gate
passing; keep it with the evidence. Confirm that Repository integrity is
green on the same SHA on `main`, and review the open alerts under
**Security > Code scanning** and **Dependabot**.

### 4. Record the host evidence

When the candidate contains VBA, record the Excel run as
[Recording host evidence](INSTALLATION.md#-recording-host-evidence)
describes, and copy the report of `tools/check_excel_run.py`, which must end
`excel-run: PASS`, into the evidence. Until such a run, record "no Excel run"
in the evidence and the tag message.

### 5. Create the annotated tag

Only once I decide to publish, from the command line so that the tag is
annotated:

```sh
git fetch origin
git tag -a vX.Y.Z FULL_SHA -F ../tag-message-vX.Y.Z.txt
git cat-file -t vX.Y.Z        # must print: tag
git push origin vX.Y.Z
```

The tag message is the release's permanent record:

```text
vX.Y.Z - <milestone title>

Candidate <full 40-character SHA>.
Repository integrity: run <run id> PASS.
Excel: <host, build, bitness>, or none.
Closeout: #<issue>.
Deviations: none.
```

`Deviations:` is mandatory: write `none`, or list each invariant that was not
met. Copy the results from the runs themselves.

Before pushing the tag, I can rehearse its checks without creating it:

```sh
python tools/release.py rehearse --tag vX.Y.Z --commit FULL_SHA \
  --message-file ../tag-message-vX.Y.Z.txt
```

It must end `release rehearse: PASS`. It needs the GitHub CLI, signed in.

Pushing the tag starts the **Release draft** workflow
(`.github/workflows/release.yml`). Its three jobs run in order, and each
stops the run when it fails:

1. **Check the tag** runs `tools/release.py check-tag`. It refuses the tag,
   before anything is built, unless:
   - the tag is annotated and named `vX.Y.Z`, and its message starts with
     `vX.Y.Z - `;
   - `X.Y.Z` is the newest dated release of `CHANGELOG.md` and the content of
     `VERSION` at the tagged commit;
   - the tagged commit is on `main`;
   - the message names that commit on its `Candidate` line and has a
     `Deviations:` line;
   - Repository integrity, run by GitHub Actions, succeeded on the commit.
2. **Build and attest the source bundle** writes `K-LCR-X.Y.Z-source.tar.gz`
   from `git archive` of the commit, with fixed gzip metadata, and
   `SHA256SUMS`. It builds both twice and stops unless the two builds are
   identical. It then attests their build provenance with GitHub artifact
   attestations, which a public repository has on every plan. The bundle
   leaves out what `.gitattributes` marks `export-ignore`: `.github/` and
   the Git configuration files.
3. **Create the draft release** creates a draft release from the existing
   tag, titled with the first line of the tag message, with the two files as
   its only assets. Its notes hold the candidate, the changelog section and
   the tag message. It refuses when the tag already has a release, draft or
   published, so assets are never replaced. This job alone can write to the
   repository, and it runs no repository code.

The workflow never publishes a release, creates, moves or deletes a tag, or
changes the repository's visibility. The `workflow-invariants` gate keeps it
that way ([tools/README.md](tools/README.md#-release-tooling)). A job that
failed for a passing cause, such as a GitHub outage, may be re-run. If the
check refuses the tag, the tag stays, as the recovery rules below require,
and I fix the cause in a new patch version.

### 6. Publish and verify

Open the draft release. Complete its notes with the evidence summary, and
for a version without a calculation start them by saying so. Keep the line
that names the candidate. Then publish it. Then run, from any clone:

```sh
python tools/release.py verify --tag vX.Y.Z
```

It needs the GitHub CLI, signed in, and changes nothing. It must end
`release verify: PASS`. It checks:

- the tag, as **Check the tag** does;
- the release: published, neither a draft nor a pre-release, titled with the
  first line of the tag message, and with notes that name the candidate;
- its assets: exactly the bundle and `SHA256SUMS`, which lists the bundle
  with its SHA-256;
- each asset's attestation, signed by the Release draft workflow from
  `refs/tags/vX.Y.Z` on a GitHub-hosted runner (`gh attestation verify`);
- the milestone whose title starts with `vX.Y.Z - `: it is closed and has no
  open issue.

Separately, check that a fresh clone of the tag passes the commands of
step 3. Record the report and that result in the closeout issue.

Anyone can check a downloaded bundle the same way:

```sh
sha256sum --check SHA256SUMS
gh attestation verify K-LCR-X.Y.Z-source.tar.gz --repo danielep71/K-LCR
```

## 🗂️ Evidence record

Keep with the release, in its closeout issue and the release notes:

- the candidate SHA and the integration and sync pull requests;
- the Repository integrity run and `test-results/repository-integrity.json`;
- the code-scanning and Dependabot review;
- the Excel run and its host, or "none";
- the tag name and its target;
- the checks of step 6;
- every deviation.

Logs and artifacts expire: copy the decisive lines.

<a id="recovery"></a>

## 🧯 Recovery

- **A wrong change on the release branch:** revert or fix it through a
  reviewed task pull request. Shared history is never rewritten.
- **A wrong integration into `main`, before the tag:** fix it on the release
  branch through a task pull request and integrate again; the new merge
  commit is the candidate. `main` takes only integration pull requests,
  never a direct push; the one exception is a Dependabot security-update pull
  request, which GitHub opens against `main` ([GOVERNANCE.md](docs/GOVERNANCE.md#dependabot-security-updates)).
- **A protected branch moved unexpectedly:** stop, record the divergence and
  get my decision, as
  [GOVERNANCE.md](docs/GOVERNANCE.md#-release-integration-and-synchronization)
  describes.
- **After the tag, before the Release:** stop and record the problem. A
  pushed tag is never moved or deleted: the **Protect release tags** ruleset
  blocks both and has no bypass. Fix the problem in a new patch version.
- **After publication:** never move the tag or replace the notes'
  evidence. Publish a corrected patch version and record the problem in the
  changelog; report a vulnerability as [SECURITY.md](SECURITY.md) describes.
  Only a demonstrable error in a released changelog section, such as a wrong
  link, is corrected there, in a reviewed pull request that adds
  `Corrected after release on YYYY-MM-DD: <reason>`.

## ⏳ Not yet in place

| Practice | State | Follow-on |
| --- | --- | --- |
| Workbook asset and its packaging | Deferred: no workbook is released | B004 and B006 in [DECISIONS.md](docs/DECISIONS.md) |
| User manual and distribution review | Deferred: no workbook is released | None recorded |

## ✅ Checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | I decided to prepare the version | ☐ |
| 2 | Changelog section dated and `VERSION` created or updated | ☐ |
| 3 | Release branch integrated into `main`, and synchronized back | ☐ |
| 4 | Candidate frozen: the integration merge commit's full SHA | ☐ |
| 5 | `python tools/check.py --ci` and Repository integrity pass on the candidate; alerts reviewed | ☐ |
| 6 | Host evidence recorded for the candidate, or "no Excel run" recorded as a deviation | ☐ |
| 7 | I decided to publish | ☐ |
| 8 | Annotated tag on the candidate, and the Release draft workflow passed | ☐ |
| 9 | Draft release published, and `tools/release.py verify` passes | ☐ |

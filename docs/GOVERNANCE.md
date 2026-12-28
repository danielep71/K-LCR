# 🏛️ Repository governance

[![Branch: release/0.3.0](https://img.shields.io/badge/Branch-release%2F0.3.0-217346?style=flat-square)](#-ownership-and-development-target)
[![Checks: Repository integrity](https://img.shields.io/badge/Checks-Repository_integrity-0969da?style=flat-square)](#-local-validation)

K-LCR uses a 20-label catalogue and the issue-triage rules defined below.
Names, colors and descriptions are versioned in [.github/labels.json](../.github/labels.json).
The application profile has no additional labels.

## 👤 Ownership and development target

I, Daniele Penza (@danielep71), decide scope, priorities and release integration.
All development goes first into **release/0.3.0**. The GitHub default branch
remains main, but it is not the development target. This includes documentation,
tooling, dependency updates and fixes.

| Branch | Role |
| --- | --- |
| main | Integrated baseline; accepts only a release integration PR after my explicit authorization for that candidate, apart from the Dependabot security-update pull requests that GitHub opens against it ([below](#dependabot-security-updates)). |
| release/0.3.0 | Active development/integration branch; created from the tip of release/0.2.0 at 019f3ec39c0f60e993f23f3bc5861f513d431e57 on 2026-12-27 for v0.3.0 - Architecture and regulatory alignment (#356). |
| release/0.2.0 | Retired on 2026-12-27 (#356); created from the tip of release/0.1.0 at 09facefea0bd5cfbe1db7835e7f69d6b81fb6a62 on 2026-12-20 for v0.2.0 - Prototype setup (#231), which I published on 2026-12-27 as the tag `v0.2.0` (#249). Frozen: it takes no pull request, and it stays because the rulesets refuse the deletion of a release branch. |
| release/0.1.0 | Retired on 2026-12-20 (#231); created from main at ff01720c79633d28ba342a7a1ac2c6836aafdf95 on 2026-10-28 for v0.1.0 - Repo setup, which I closed on 2026-12-11 (#229). Frozen: it takes no pull request, and it stays because the rulesets refuse the deletion of a release branch. |
| `docs/<issue>-<slug>`, `fix/<issue>-<slug>`, `feat/<issue>-<slug>`, `chore/<issue>-<slug>` | Short-lived task branches cut from the active release branch; PRs target the active release branch. No other prefix ([AGENTS.md](../AGENTS.md)). |
| `release/X.Y.Z` | Release branch naming: version digits only, without a `v` prefix. |
| traffic-history | Data-only branch of the traffic history, created on 2026-11-05 as an orphan commit; the Traffic history workflow pushes to it directly ([TRAFFIC.md](TRAFFIC.md)). Never a task base or merged into source branches. |

A new active release branch requires my decision. A release branch name,
completed issue, green check or closed milestone does not authorize integration
into main, tagging, publication or a visibility change.

## 🔀 Task integration and review

1. Read the issue, branch from the current head of the active release branch and keep the change
   within the authorized task.
2. Open a PR explicitly targeting the active release branch and fill in
   [the PR template](../.github/PULL_REQUEST_TEMPLATE.md). Link the issue,
   describe the resulting behavior, validation and limitations. Add the labels
   of the linked issue; milestones belong to issues only.
3. Review the final diff and record the exact head SHA, reviewer identity,
   findings and their resolution in the PR description or review. Keep author
   attribution truthful; an automated review must not be described as my approval.
4. Require a passing Repository integrity check for the current candidate and
   current base, an up-to-date task branch and resolved review conversations.
   Path-specific label checks supplement the universal required check.
5. Squash-merge the task PR into the active release branch within my task
   authorization. Use a subject ending in the PR number and a body stating what
   changed, what was validated and what was not, ending with `Refs #<issue>`.
   Verify the release push check, then record issue completion evidence.

I cannot approve my own PR, so the main and release-branch
rulesets require a PR with zero approving reviews
([settings](REPOSITORY_SETTINGS.md#rulesets)); this does not waive review or
my separate authorization required for main. CI and review are
separate evidence. After any
head change, repeat the affected validation and review and record the new SHA.
The automated code reviewer reviews PRs opened by people, not bot-authored PRs,
and does not re-run after a fix push by itself. After a fix push, request a
re-run with the reviewer's review comment: I gave a standing permission for it
on 2026-11-05, so it needs no separate approval. Wait for the review of the final
head to complete before merging. Record
whether a review actually completed for that SHA, including findings; do not
infer coverage from a previous review.
Automated code review was observed on 2026-10-28 for exact PR heads,
including [PR #24](https://github.com/danielep71/K-LCR/pull/24#issuecomment-6477467917)
at `6063d866a9bec9bf89a02e4634dd726650ee5f6a` and
[PR #40](https://github.com/danielep71/K-LCR/pull/40#issuecomment-6478923525)
at `2815175929c60cd144fa172bd26517c88b58aec8`, with no reported findings.
These receipts establish code-review completion for those commits only, not
my approval, security-review completion or guaranteed future coverage.
An outstanding requested review or unresolved finding prevents task completion.

## 🌿 Release integration and synchronization

Versioning, the changelog, milestone closeout, tagging and recovery after a
release are in [RELEASING.md](../RELEASING.md); the steps below are the
integration and synchronization it relies on.

1. Prepare an active release branch -> main PR with candidate head/base SHAs, carried
   issues and PRs, validation evidence and known limitations.
2. **Wait for my explicit authorization to merge this candidate
   into main.** General development approval, including permission to implement
   an issue, is not authorization. Record my decision and its source
   in the PR; a changed candidate needs renewed authorization.
3. With current required checks passing and review findings resolved, use a
   merge commit (never squash or rebase) for the authorized integration.
4. Freeze task merges into the release branch from opening the integration PR
   until synchronization completes. After the main push check passes, open a
   main -> active release branch sync PR and merge it with a merge commit after
   Repository integrity passes. The release ruleset requires a PR, so a direct
   fast-forward push is refused.
5. A sync PR needs no new automated review when all three hold: its head is
   the integration's merge commit, its file diff against the release branch is
   empty, and the integration's final-head review covered the same tree. Its
   record names that review, with the compared SHAs and the CI result; the
   required CI check still runs. A sync that changes any file is reviewed as
   usual. Resume task merges only after the release push check passes.

Do not push directly to main or a protected release branch, and never
force-push or use Update branch on them. Do not
rebase or amend shared history. If either protected branch moves unexpectedly
during integration/sync, stop integration, record the divergence and obtain
my decision on recovery; use reviewed PRs without weakening protections.

## ⏳ Exceptions and deferred work

Record any exception in the affected issue/PR with the reason, scope, my
decision, residual risk and follow-on issue/milestone/date. Pending work stays
open or is explicitly rescheduled by me; silence is not acceptance. Overdue
and deferred issues, and milestone closure, follow
[Milestones](../RELEASING.md#milestones) in RELEASING.md.
Policy text is not proof of platform enforcement. In particular, my explicit
authorization gate above is procedural: the zero-approval GitHub rule
does not mechanically enforce it.

## 🎫 Issues

Use the Bug report, Enhancement or Documentation form. Each issue is assigned
to danielep71, has exactly one priority and belongs to a milestone selected
during triage, and an explicit Start date and Target end date, each
YYYY-MM-DD (Europe/Rome), in its body: the forms ask for both, and a Planning
list states them as lines `- Start date: YYYY-MM-DD (Europe/Rome)` and
`- Target end date: YYYY-MM-DD (Europe/Rome)`. The start date is the day the
work starts, or is planned to start. In triage I may change the reporter's
dates by writing those lines, which then take precedence over the form
answers. The start date must not be after the target end date, the target end
date must be earlier than the due date of its milestone, and the milestone
must be open and have a due date. Issue triage checks all of them on every
open issue; it does not report a date that has passed.
Forms default bugs to P2 and enhancements/documentation to P3.

| Priority | Use |
| --- | --- |
| `P1` | Confirmed calculation bug producing wrong results for valid inputs; requires `bug` |
| `P2` | Material correctness, robustness or maintainability defect |
| `P3` | Non-blocking quality, testing, documentation, setup or technical-debt work |

Every issue includes a Dependencies and blocking status section. Write None
if ready, name prerequisite issues with #number, or use a line beginning
External condition: for an external blocker. Apply blocked only while a
named prerequisite is unresolved or an External condition: line is present;
replace that line when the condition is met. Review dependent issues when a prerequisite
closes. Pull-request references do not count as blocking prerequisites.
An open prerequisite prevents completing the dependent issue, not preparing
it: I do not merge the dependent work, or close the issue, while the
prerequisite is open, but I may start preparing it before the prerequisite's
target end date. The dates follow from that: a prerequisite starts no later
than the issue that depends on it, and its target end date is earlier than
that issue's target end date. I decided this on 2026-12-28 (#363), keeping the
overlapping plan of v0.3.0 to v1.0.0.

The read-only Issue triage workflow audits open issues on issue events,
milestone events and manual dispatch. Findings require my triage; the workflow never edits
issues. Its mechanical P1 check requires bug; confirming a calculation defect
remains my decision.

PRs into the active release branch, bot PRs included, carry labels matching
their tracking issue but no milestone: milestones belong to issues only, and
the Keep milestones issue-only workflow removes a milestone set on a pull
request. Integration and sync PRs
link the issues and PRs they carry. Close an issue only after its
criteria are evidenced on the release branch; add a Resolution section with PR,
commit, actual checks/results and limitations. A release-targeted PR does not
automatically close its linked issue on the default branch, so verify closure
explicitly. Issue completion on release does not imply integration into main.
After closure, review dependent issues and remove blocked only when all named
prerequisites are resolved.

### 🏷️ Labels

#### When to use each label

Every issue carries exactly one priority label, defined under
[Issues](#-issues): `P1` (confirmed calculation bug; requires `bug`), `P2` or
`P3`. The forms default to `P2` for bugs and `P3` for enhancements and
documentation; Dependabot update PRs get `P3`. Triage confirms or changes it.

Type labels say what kind of work an issue or PR is. The forms set `bug`,
`enhancement` or `documentation`; add others where they apply.

| Label | Use |
| --- | --- |
| `bug` | Confirmed defect in behavior, correctness, error handling, or a documented contract |
| `enhancement` | New capability or meaningful improvement to supported behavior |
| `documentation` | Documentation for users or for my repository maintenance |
| `tests` | Regression coverage, test harnesses, fixtures, or manual validation |
| `refactor` | Internal restructuring intended to preserve supported behavior |
| `behavior-change` | Intentional externally observable behavior change |
| `ci` | Automated quality checks, workflow maintenance, or release certification |
| `repository` | Repository structure, governance, metadata, tooling, or maintenance |
| `release` | Release preparation, certification, evidence, packaging, or publication |
| `security` | Security boundary, vulnerability handling, supply chain, or hardening; never for an undisclosed vulnerability, which follows [SECURITY.md](../SECURITY.md) |

Status and triage labels:

| Label | Use |
| --- | --- |
| `blocked` | A named open prerequisite or an External condition: line is unresolved, so the work cannot be completed; remove it when none remains |
| `question` | I need further information or need to make a decision |
| `help wanted` | I welcome external investigation, implementation, validation, or review |
| `good first issue` | Well-scoped task suitable for a first contribution |
| `duplicate` | An existing issue or pull request already covers this work |
| `invalid` | Report is incomplete, unsupported, or not actionable as submitted |
| `wontfix` | I have decided not to implement or continue this work |

Labels do not assign priorities or milestones automatically.

#### Label workflows

- Sync issue labels validates and self-tests changes on pull requests into
  main and release/**. Relevant pushes to main, or manual dispatch on the
  default branch, reconcile the live catalogue and verify an exact match.
  Labels outside the selected catalogue are removed (prune is enabled), but
  only unused ones: before any change, the run checks each label it would
  delete against every issue and pull request, closed ones included, and
  stops without changing anything if one still carries it.
- Detect issue-label drift runs offline fixtures on relevant pull requests
  and compares live labels daily at 05:17 UTC or on manual dispatch.
  It reports differences without changing labels and retains evidence for 30 days.
- Issue triage checks assignee, priority, an open milestone with a due
  date, the target end date, catalogue membership and dependency status. It
  also runs when a milestone is created, opened, closed, edited or deleted
  (#233).
- Keep milestones issue-only removes a milestone from any pull request. It
  runs on pull request events through `pull_request`, daily at 03:17 UTC,
  and on manual dispatch or a change of the workflow on the default branch.
  A pull request from a fork or from Dependabot gets a read-only token, so
  its milestone is removed by the daily run; GitHub's refusal of that token
  is the only HTTP 403 the run accepts. Each pull request has a concurrency
  group of its own, and the scans share another, so events of different pull
  requests never replace each other. After each change the run reads the pull
  request again, and it writes a summary. Every run but the daily one also
  fails when no daily run has succeeded on the default branch in the last 48
  hours (#233). GitHub restricts
  `pull_request_target` on public repositories by default, and this
  repository does not use it. The workflow never checks out or runs pull
  request contents; only its `reconcile` job can write pull requests.

## 🧪 Local validation

```sh
python tools/check.py --ci
```

## 📜 Provenance

Imported and adapted files, with their sources and licenses, are recorded only
in [NOTICE.md](../NOTICE.md). That record is attribution, not an operational
dependency. The branch and review policy is defined above: release first, main
only with my explicit authorization.

## ⚙️ Repository settings

The dated settings, evidence, historical snapshots and unverified controls are
maintained in [REPOSITORY_SETTINGS_EVIDENCE.md](REPOSITORY_SETTINGS_EVIDENCE.md).
The portable non-default settings reference is
[REPOSITORY_SETTINGS.md](REPOSITORY_SETTINGS.md). GitHub's live settings remain
authoritative. Do not restate current settings here or in
[SECURITY.md](../SECURITY.md); update the evidence snapshot, with its date and
evidence, whenever a setting is configured, verified or changed.

Working rules that depend on those settings:

Applies to `main` and every `release/**` branch:

| Rule | Policy |
| --- | --- |
| Required status check | `Repository integrity`, the job of `.github/workflows/repository-integrity.yml`. The job has no `if` or `strategy`; it runs on every pull request, and its push trigger filters only these branches, so it reports on every change. |

- The Repository integrity check produces candidate-bound reports; it does
  not compile VBA, execute Excel or validate LCR calculations
  ([tools/README.md](../tools/README.md)). The workflow-invariants gate
  fails if the job, its triggers or this row diverge from the rulesets.
- Dependabot reads `.github/dependabot.yml` from the default branch. Version
  updates target the active release branch; update `target-branch` when a new
  release branch is opened. The workflow-invariants gate fails while
  `target-branch` differs from the branch this file names (#231).
- <a id="dependabot-security-updates"></a>Dependabot security updates ignore `target-branch` and open pull requests
  against `main` without the labels and assignee set in
  `.github/dependabot.yml`. I handle each one by hand:
  1. In triage, add `security` and one priority (`P2` or `P3`, by the
     advisory's severity), assign danielep71, and remove any default label
     Dependabot added that is not in the catalogue.
  2. Review it as described in
     [tools/README.md](../tools/README.md#-dependency-updates). The automated
     reviewer does not review bot-authored PRs, so I review the final head
     myself and record that review in the PR.
  3. Merge it into main with a merge commit only with my approval and with
     Repository integrity passing, like any main integration.
  4. Synchronize the release branch with main through a sync PR.

  A label Dependabot creates outside the catalogue shows up in the daily drift
  report until a manual run of Sync issue labels on main deletes it. That run
  refuses while any issue or pull request, closed ones included, still carries
  the label, so step 1 removes it first.
- GitHub Pages publishes main `/docs`; site changes follow
  [WEBSITE.md](WEBSITE.md).

## 🔎 Activation boundaries and remaining verification

Issue-event and scheduled workflows use their default-branch definitions.
Live label reconciliation is deliberately restricted to main. Release-branch
changes to these definitions/policies are staged until an authorized integration;
do not bypass that boundary to activate them early.

Settings observations, their dates and the controls still to verify are kept
in the [evidence snapshot](REPOSITORY_SETTINGS_EVIDENCE.md).
The required check's controlled fail/pass demonstration on a release-branch
pull request and the settings read-back of 2026-11-05 are recorded there
(#16). Expanded portable CI and dependency retargeting were
delivered in #7; metadata automation is in #8; traffic activation in #17;
release procedure in [RELEASING.md](../RELEASING.md) (#20); final baseline certification in #23, closed on 2026-11-07. Green
checks cover only the installed portable gates, not LCR calculations or host
execution.

## 🔒 Licensing and data

I selected MPL-2.0 for K-LCR on 2026-10-28. See [LICENSE](../LICENSE)
and [NOTICE.md](../NOTICE.md) for the license and imported-file provenance.
Keep vulnerability details and confidential data out of ordinary issues and
PRs; [SECURITY.md](../SECURITY.md) defines private vulnerability reporting
through GitHub or by email, response targets and synthetic examples.
Licensing and visibility are separate decisions of mine.

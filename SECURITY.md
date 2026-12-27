# 🔒 Security and confidential data

[![Visibility: Public](https://img.shields.io/badge/Visibility-Public-1f3a5f?style=flat-square)](#%EF%B8%8F-security-features)
[![Reporting: Private](https://img.shields.io/badge/Reporting-Private-1f3a5f?style=flat-square)](#-report-a-vulnerability)
[![Data: Synthetic only](https://img.shields.io/badge/Data-Synthetic_only-0969da?style=flat-square)](#-data-and-secrets)

K-LCR is a public Excel/VBA reference and independent-validation project at
prototype stage. It has no validated LCR engine or production workbook.
Treat its examples and outputs as unverified until independently validated.

## 📌 Supported versions

The newest version is 0.2.0, prepared for release on 2026-12-26 (#249). That
version, the active release branch named in
[docs/GOVERNANCE.md](docs/GOVERNANCE.md) and `main` are supported on a
best-effort basis; an older version is not. Reports must identify a full commit SHA. Modified copies are
unsupported unless the problem reproduces in this repository.

## 📨 Report a vulnerability

Do **not** disclose a suspected vulnerability in an issue, pull request,
commit message, sample file or screenshot.

Report it privately in either of two ways:

- on GitHub, through **Security → Report a vulnerability**
  (<https://github.com/danielep71/K-LCR/security/advisories/new>); or
- by email to **danielep71@gmail.com**, with the subject
  **Private security report — K-LCR**.

Include:

- the full commit SHA and the affected file, procedure or workflow;
- the Excel/Office build, bitness and Windows version, where relevant;
- the impact and minimal reproduction steps, with synthetic data only; and
- any workaround you tested.

## ⏱️ Response targets

K-LCR is maintained by one person; the targets are best effort, not a
contractual commitment:

- acknowledgement within 5 business days;
- an initial assessment within 10 business days of receiving enough evidence;
- an update at least every 14 days while the report is investigated.

Remediation and disclosure timing are agreed with the reporter according to
severity.

## 🎯 Scope

In scope are this repository's workflows, scripts, issue forms, configuration
and documentation, its VBA source and its workbook template.
Vulnerabilities in Excel, Windows, GitHub, Python, Node or other third-party
tools should be reported to their maintainers.

## ⚙️ Automation risk surface

The required Repository integrity workflow runs on pull requests and pushes to
`main` and `release/**` with read-only contents permission. Issue triage audits
open issues with read-only issue and pull-request access. Label drift reads
live labels; label sync writes labels only on trusted `main` events and is
validation-only for pull requests. Actions are pinned to full commit SHAs,
checkouts do not persist credentials, and the Python quality tools are
installed from hash-locked requirements. Keep milestones issue-only runs on
`pull_request` with `pull-requests: write` in its reconcile job and no other
write permission; it executes only its inline scripts and never checks out pull
request contents. GitHub gives the run of a pull request from a fork or from
Dependabot a read-only token, so such a run changes nothing; any other HTTP
403 fails the run. Its second job only reads workflow runs (`actions: read`)
to check that the daily run has not stopped. CodeQL code scanning runs as
GitHub's default setup, with no workflow file in the repository. Dependabot
security updates open pull requests against `main`, reviewed like any other
change. The Traffic history workflow ([TRAFFIC.md](docs/TRAFFIC.md)) is opt-in
and runs only from `main`: its collect job, in the `analytics` environment,
uses a GitHub App installation token with Administration: read for the fetch
step only and pushes to `traffic-history` with `contents: write`; its alert
job has `issues: write` and no secret. The App's client ID and private key
are in the `analytics` environment since 2026-11-05 (#17); no workbook
execution workflow exists. The Release draft workflow runs on a pushed `v*`
tag (#137): only its build job may write attestations (`id-token` and
`attestations: write`) and only its draft job contents; it creates a draft
release, never publishes one, and the job that writes runs no repository
code.
Update this inventory when workflows, tokens or security features change.

## 🛡️ Security features

Current security-feature observations, verification dates, evidence and
limitations are maintained in the [repository settings evidence](docs/REPOSITORY_SETTINGS_EVIDENCE.md#security-settings).
Its dated observations (read-back of 2026-11-05, #16) replace the tables that
this policy recorded on 2026-10-28 (#66) and 2026-10-29 (#85); no such table
remains here. This policy remains authoritative for reporting and
handling vulnerabilities; a settings record does not establish scan coverage
or enforcement.

## 🔑 Data and secrets

- Use synthetic, non-identifying inputs and independently derived expected
  values. Avoid copies of client portfolios, trades, collateral, account
  identifiers and internal documents, including in logs, screenshots and
  issue attachments.
- Keep access tokens, credentials and environment files out of source,
  fixtures, GitHub issue bodies and build logs. Use GitHub secrets only after
  an access decision approved by me and limit their permissions and lifetime.
- Review imported workbooks, formulas, macros and artifacts for external links,
  hidden sheets, connections, names, embedded files and metadata before any
  commit. A workbook extension or a clean text scan does not establish safety.
- Do not execute an untrusted macro or enable active content to inspect it.
  Host execution evidence must use an approved, isolated test environment and
  a candidate-bound synthetic fixture.
- Follow the repository's branch protections and check results. A passing
  portable check does not certify numerical correctness or host safety.

If a secret or sensitive record is accidentally committed, stop sharing the
content, revoke or rotate affected credentials through me, and
coordinate remediation privately. Do not paste the sensitive value into a
cleanup issue.

## 🤝 Safe harbor

I will not initiate or recommend legal action for good-faith
research that follows this policy, stays within this repository's own source,
avoids privacy violations and destructive actions, and is reported privately.
This does not authorize testing third-party systems; no bug bounty is offered.

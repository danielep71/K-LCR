<div align="center">

# 💧 K-LCR

### Liquidity Coverage Ratio reference and independent validation in Excel VBA

**Separate EU and Basel profiles · Traceable inputs and outputs · Synthetic data only**

<br>

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-64--bit_target-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](INSTALLATION.md#host-matrix)
[![Platform](https://img.shields.io/badge/Platform-Windows_target-0078D6?style=for-the-badge&logo=windows&logoColor=white)](INSTALLATION.md#host-matrix)
[![Profiles](https://img.shields.io/badge/Profiles-EU_prototype_%C2%B7_Basel_planned-1f3a5f?style=for-the-badge)](docs/REPOSITORY_STRUCTURE.md#-regulatory-profiles)
[![Status](https://img.shields.io/badge/Status-Prototype_not_validated-BF8700?style=for-the-badge)](#-status)
[![License](https://img.shields.io/badge/License-MPL_2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

[![Clones, including CI](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-LCR%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square)](docs/TRAFFIC.md#badges)
[![Unique visitors, last 14 days](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-LCR%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square)](docs/TRAFFIC.md#badges)
[![Daily unique visitors since tracking began](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FK-LCR%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square)](docs/TRAFFIC.md#badges)

<br>

[Website](https://danielep71.github.io/K-LCR/) · [Wiki](https://github.com/danielep71/K-LCR/wiki) ·
[Status](#-status) · [LCR at a glance](#%EF%B8%8F-lcr-at-a-glance) · [What this project is](#-what-this-project-is) ·
[Get started](#-get-started) · [Architecture](#%EF%B8%8F-architecture) ·
[Layout](#-repository-layout) · [Documentation](#%EF%B8%8F-documentation) ·
[Contributing](CONTRIBUTING.md) · [Limitations](#%EF%B8%8F-limitations)

---

<p align="center">
  <img width="100%"
       alt="K-LCR: Liquidity Coverage Ratio, a 30-day liquidity stress in Excel VBA: HQLA buffer, outflows and capped inflows. Status: prototype 0.2.0, not validated. A dashboard shows the prototype's demonstration data in EUR millions: scope TOTAL with an LCR of 194.8 %, a liquidity buffer of 3,209.6 and a net outflow of 1,647.7; inflows recognised up to 75 % of outflows; the EU profile selected, Basel planned; and a LibreOffice smoke test in which the VBA agreed with the Python model."
       src="docs/assets/K-LCR_social_preview.png">
</p>

---

</div>

## 📍 Status

> [!IMPORTANT]
> **Prototype.** A [prototype workbook](docs/PROTOTYPE.md) of the EU
> profile is in the repository: it validates a run against the input
> contract, its calculation is stopped until #257, and nothing validates it.
> There is no validated workbook. On 2026-12-11 the VBA was imported,
> compiled and its test harness run on one Windows desktop Excel 64-bit build
> (#15), and on 2027-01-02 the input validator ran there (#259); no other host
> is tested. This project is intended for reference and independent
> validation, not operational reporting or production use.

The selected implementation is Excel/VBA with separate EU and Basel profiles:
an unvalidated prototype implements the EU profile, and the Basel profile is
planned. The portable **Repository integrity** check covers repository
tooling, Python lint and types, tracked text, workflows, the input and
parameter contracts, the registered test cases, static VBA rules, binary files
and the changelog. It does not validate regulatory
calculations or execute Excel. The figures in the image above are the
prototype's demonstration outputs and its LibreOffice smoke test, with their
sources in [docs/assets](docs/assets/README.md#-social-preview): none is a
validated result.

## 🗺️ LCR at a glance

A one-page summary of the Liquidity Coverage Ratio, state of play
27 December 2026: the formula, the buffer and its haircuts, the outflow and
inflow rates, a worked example, the EU and Basel differences and what changed
in 2025–2026. It summarises the regulation, **not** what the prototype
calculates, which covers only part of it. Click the image for the A1 PDF; the
[wiki page](https://github.com/danielep71/K-LCR/wiki/LCR-at-a-Glance) walks
through it panel by panel, and [docs/assets](docs/assets/README.md#lcr-at-a-glance)
records the files.

<p align="center">
  <a href="docs/assets/LCR-at-a-glance-A1.pdf">
    <img width="100%"
         alt="Liquidity coverage ratio at a glance, state of play 27 December 2026: the ratio, the liquidity buffer, outflows, inflows, a worked example, lessons from 2023, reporting, what changed in 2025-2026, Basel and EU side by side. A summary of the regulation, not of the prototype."
         src="docs/assets/LCR-at-a-glance.png">
  </a>
</p>

## ✨ What this project is

K-LCR is meant to be an auditable Liquidity Coverage Ratio reference. The
design separates regulatory source and parameter choices, deterministic
calculation, public API and Excel input/output. The source editions, the
applicability decisions, the input, parameter and result contracts and the
test-case rules are defined in [docs/methodology](docs/methodology/README.md).
A [prototype workbook](docs/PROTOTYPE.md) validates a run against the input
contract, from its sheets or from a folder of CSV files; its EU LCR
calculation is stopped until it is rebuilt on the validated input (#257), and
no synthetic fixture with independent expected values validates it yet.

### Where K-LCR belongs

K-LCR adds liquidity risk to the
[K-Risk Engines](https://github.com/danielep71/K-Risk-Engines) portfolio of
independent risk calculators, whose other projects cover counterparty credit,
market, CVA and interest-rate risk. A prototype of the EU profile exists; no
validated LCR result exists yet.

## 📥 Get started

Clone the repository, switch to the active integration branch and run the
repository checks:

```sh
git clone https://github.com/danielep71/K-LCR.git
cd K-LCR
git switch release/0.3.0
python tools/check.py --ci
```

The check needs Python 3.13, Node.js 22, actionlint and the hash-locked Ruff,
mypy, PyYAML and openpyxl; [Installation](INSTALLATION.md#developer-setup) gives the
steps, which I last verified from a fresh clone on 2026-11-09, before openpyxl
and the `vba-manifest` gate were added. Every gate should report PASS,
and the report goes to `test-results/`. No workbook is available to install.
Do not treat a static PASS as Excel or LCR evidence. To contribute, read
[CONTRIBUTING.md](CONTRIBUTING.md).

## 🏗️ Architecture

| Boundary | Planned role | Current state |
| --- | --- | --- |
| Pure VBA core | Deterministic calculation, with explicit profile and parameter versions | Prototype in `src/core/` (#179), not validated and not yet on the contracts |
| Public API | Request validation, named errors and results | Contract only |
| Excel adapter | Host I/O and state restoration | Contract only |
| Validation | Independent fixtures and real host evidence | Case format and plan defined (#11); host evidence recorded: on 2026-12-11 the VBA compiled and the harness ran in Excel, `excel-run: PASS` (#15) |

See [scope and architecture](docs/REPOSITORY_STRUCTURE.md) and
[VBA house style](docs/VBA_HOUSE_STYLE.md) for the boundaries.

## 🧱 Repository layout

| Path | Holds |
| --- | --- |
| `docs/` | Governance, scope and decisions, settings evidence, the VBA house style and the website |
| `docs/methodology/` | Source register, applicability map, contracts, test-case rules, validation plan and the stored EU source copies |
| `tests/contract/`, `tests/parameters/`, `tests/cases/`, `tests/derivations/` | Synthetic fixtures for the contracts and the registered test cases |
| `tools/` | `check.py` and its gates, with their tests; the prototype's model and build tools; the VBA component manifest and the Excel synchronization script |
| `.github/` | Labels, issue forms, the pull request template, Dependabot and the workflows |
| `tests/unit/` | The neutral VBA test harness and its example suite, compiled and run in Excel on 2026-12-11 (#15) |
| `src/core/`, `src/modules/`, `src/workbook/`, `tests/modules/` | The [prototype workbook](docs/PROTOTYPE.md): its VBA source, its macro-free template and its self-test; not validated |
| `tests/host/` | The recorder of an Excel run of the harness, run in Excel on 2026-12-11 (#15) |
| `src/api/` | The first components of the API (#259): SHA-256 and UTF-8 decoding in plain VBA, with their suites in `tests/unit/`; run in LibreOffice, not yet in Excel |
| `src/host/excel/` | Planned Excel adapter; not created yet |

The full layout, with the planned paths, is in
[REPOSITORY_STRUCTURE.md](docs/REPOSITORY_STRUCTURE.md#%EF%B8%8F-repository-layout).

## 🗂️ Documentation

| Topic | Read |
| --- | --- |
| Scope, decisions and follow-on work | [Architecture](docs/REPOSITORY_STRUCTURE.md) · [Decisions](docs/DECISIONS.md) |
| Regulatory sources and applicability | [Source register](docs/methodology/SOURCES.md) · [Applicability map](docs/methodology/APPLICABILITY.md) |
| Contracts, test cases and validation | [Input contract](docs/methodology/DATA_CONTRACT.md) · [Parameter sets and results](docs/methodology/PARAMETERS_AND_RESULTS.md) · [Test cases](docs/methodology/TEST_CASES.md) · [Validation plan](docs/methodology/VALIDATION_PLAN.md) |
| Contributing and conduct | [Contributing](CONTRIBUTING.md) · [Code of conduct](CODE_OF_CONDUCT.md) |
| Development, review and checks | [Governance](docs/GOVERNANCE.md) · [Repository tooling](tools/README.md) · [Working rules](AGENTS.md) |
| Changes, versions and releases | [Changelog](CHANGELOG.md) · [Releasing and milestones](RELEASING.md) |
| Settings, evidence, verification gaps | [Repository settings](docs/REPOSITORY_SETTINGS.md) · [Settings evidence](docs/REPOSITORY_SETTINGS_EVIDENCE.md) · [Traffic history](docs/TRAFFIC.md) |
| Source files and generated artifacts | [Source control](docs/SOURCE_CONTROL.md) |
| VBA and Excel target | [Prototype workbook](docs/PROTOTYPE.md) · [Target architecture](docs/ARCHITECTURE.md) · [House style](docs/VBA_HOUSE_STYLE.md) · [Installation](INSTALLATION.md) |
| License, provenance and safe examples | [Notice](NOTICE.md) · [Security](SECURITY.md) |

## ⚠️ Limitations

No numerical method, regulatory interpretation, host compatibility or
production readiness is certified. EU and Basel rules must remain distinct;
future calculations require source editions, reporting dates and parameter
versions. All examples and test data must be synthetic.

All development first targets `release/0.3.0`. Integration into `main`
requires my explicit authorization; see [governance](docs/GOVERNANCE.md).

## 👤 Author

**Daniele Penza** — [@danielep71](https://github.com/danielep71). This is an
independent personal project.

## 📄 License

[Mozilla Public License 2.0](LICENSE). Provenance of imported material is
recorded in [NOTICE](NOTICE.md).

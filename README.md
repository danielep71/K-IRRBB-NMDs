<div align="center">

# 🏦 K-IRRBB-NMDs

### Non-maturity deposit behavioral models for IRRBB in Excel/VBA | modeling, calibration and independent testing of current and savings accounts for Interest Rate Risk in the Banking Book

[![Excel VBA](https://img.shields.io/badge/Excel_VBA-Windows-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](INSTALLATION.md)
[![Status](https://img.shields.io/badge/Status-v0.3.0%20in%20progress-6e7781?style=for-the-badge)](#status)
[![Development](https://img.shields.io/badge/Development-active_release_branch-6f42c1?style=for-the-badge)](RELEASING.md#current-status)
[![License](https://img.shields.io/badge/License-MPL--2.0-2ea44f?style=for-the-badge)](LICENSE)

<br>

**Source-first · Host-independent calculation core · Synthetic data only · Auditable model results**

---

<p align="center">
  <img width="100%"
       alt="K-IRRBB-NMDs, non-maturity deposit behavioral models for IRRBB: decay reference case DEC-E2E-01 on a synthetic retail transactional series, its minimum probable amount, the REG-1 core-deposit caps and the out-of-sample backtest"
       src="docs/assets/IRRBB_social_preview.png">
</p>

---

</div>

---

## ✨ Purpose

**K-IRRBB-NMDs** is an Excel/VBA **application project** for the behavioral modeling of **non-maturity deposits (NMDs)**, such as current and savings accounts, in Interest Rate Risk in the Banking Book (IRRBB). It develops transparent, independently testable tools for the NMD assumptions IRRBB needs, and, where applicable, for other demand-side balances, with an emphasis on reproducible calculations, model risk management and ALM parameter export. It does not cover other IRRBB behavioral assumptions, such as loan prepayment.

The planned scope has three distinct model families:

| Model | Question answered | Intended techniques |
| --- | --- | --- |
| **Interest-rate model** | How do administered customer rates respond to market rates? | Long-run relationship, error-correction dynamics (ECM), asymmetric pass-through, OLS and specification tests |
| **Stable amount model** | What portion of demand balances is expected to persist over a chosen horizon? | Cash-out / survival estimation, binomial-logit GLM, account or cluster predictors, rate-dependent scenarios |
| **Decay model** | How does the stable component amortize over time? | Log balance-change dynamics, volatility, minimum-probable-amount profiles, mean life and maturity constraints |

Planned cross-cutting functionality includes data validation, calibration, historical out-of-sample backtesting, scenario sensitivity, diagnostics, versioned parameter sets and controlled export for downstream ALM platforms.

> [!IMPORTANT]
> The models above are **design objectives**, not validated features; only a draft of the decay model is implemented (see [Status](#status)). Methodological choices, econometric assumptions, statistical tests and regulatory constraints require explicit documentation and numerical validation before use. In particular, a statistical decay horizon does not by itself establish regulatory compliance of an IRRBB repricing profile.

<a id="status"></a>
## 🧭 Status

**v0.3.0 - Decay model (in progress).** [v0.2.0](docs/Milestones/v0.2.0.md), released on 2026-12-10 (tag `v0.2.0`), delivered the first workbook template, data import and Excel test harness, on the source layout, governance, CI and static checks of the [v0.1.0 foundation](docs/Milestones/v0.1.0.md). No release delivers pricing, econometric fitting, a production workbook or certified IRRBB outputs.

- **Decay model (draft, not validated, milestone v0.3.0):** core, public facade `IRRBB_Decay`, harness cases and example, reviewed on the active release branch; built to [`MODEL_CONTRACTS.md`](docs/methodology/MODEL_CONTRACTS.md#decay-model) and under review in [#36](https://github.com/danielep71/K-IRRBB-NMDs/issues/36). Its harness cases passed in Excel on the `v0.2.0` candidate; that is not model validation. Rate and stable-amount models are not built.
- **Excel evidence:** the one-command session passed all 13 stages in Windows Excel 64-bit on `ad04106`, the `v0.2.0` release (2026-12-10) ([`docs/EXCEL_EVIDENCE.md`](docs/EXCEL_EVIDENCE.md#required-stages)), from the template and the build to the source round trip.
- Application profile: an Excel workbook will be the end-user deliverable, assembled from reviewed exported VBA source.
- Production calculations live in `src/core/` without direct Excel object dependencies; at present the data import's parsing, validation, summaries and fingerprint, and the draft decay calculations.
- `src/modules/` exposes the documented public facade (the data import and the draft decay model, listed in [`docs/PUBLIC_API.txt`](docs/PUBLIC_API.txt)); `src/workbook/` contains host glue only.
- `tests/` holds synthetic fixtures, expected results and the VBA regression harness; evidence from a real Excel run must be separately recorded.
- No client data, confidential third-party material, vendor source code or customer-specific models are allowed in Git; the repository and its history are public.

## 📁 Repository navigation

| Resource | Purpose |
| --- | --- |
| [Structure](docs/REPOSITORY_STRUCTURE.md) | Application profile, ownership and dependency boundaries |
| [Milestone guides](docs/Milestones/README.md) | Detailed guides to each milestone: purpose, deliverables, dependencies and completion evidence |
| [Methodology roadmap](docs/methodology/README.md) | Model definitions, reference and calibration obligations |
| [Validation plan](docs/methodology/VALIDATION_PLAN.md) | Backtesting, numerical evidence and model-risk controls |
| [Installation](INSTALLATION.md) | Development prerequisites and local static checks |
| [Contribution guide](CONTRIBUTING.md) | Review requirements, branches, tests and privacy |
| [Governance](docs/GOVERNANCE.md) | Metadata, priority and completion criteria |
| [VBA house style](docs/VBA_HOUSE_STYLE.md) | Module contracts, error handling and export discipline |
| [Excel evidence](docs/EXCEL_EVIDENCE.md) | Real-host evidence, independent of static checks |
| [Tooling](tools/README.md) | Repository checks and CI limits |
| [Labels](docs/LABELS.md) | Issue-label catalog and priority rules |
| [Releasing](RELEASING.md) | Integration into `main` and the release sequence |
| [Security](SECURITY.md) | Vulnerability and information-handling policy |
| [Code of conduct](CODE_OF_CONDUCT.md) | Participant behavior and conduct reporting |
| [Changelog](CHANGELOG.md) | Unreleased work and eventual versions |

## 🛠️ Getting started

```shell
git clone https://github.com/danielep71/K-IRRBB-NMDs.git
cd K-IRRBB-NMDs
git switch release/vX.Y.Z   # the active release branch, named in RELEASING.md
python tools/check.py
```

Git and Python 3.11+ are needed for the static checks. A Windows 64-bit Excel host is needed for workbook import, compile and the regression harness. **Passing Python checks does not imply VBA compilation or model validation.**

## 🔒 Data, confidentiality and provenance

This project is **generic and independent**. Only synthetic or redistributable reference datasets and expressly permitted source material may be committed. Do not copy third-party proprietary methodologies verbatim, internal bank models, customer balances, reports, restricted vendor manuals or training material, or tools into this repository. No visibility setting or private fork is permission to store any of these. The Mozilla Public License 2.0 covers original repository content; it does not grant rights over third-party intellectual property, and it is reviewed before any external distribution.

Contributor rules are in [Data, confidentiality and provenance](CONTRIBUTING.md#data-confidentiality-and-provenance); the distribution gate is in [Governance](docs/GOVERNANCE.md#licensing-and-distribution).

## 👤 Maintainer

**Daniele Penza** — [@danielep71](https://github.com/danielep71)

## 📄 License

[Mozilla Public License 2.0](LICENSE) (MPL-2.0), copyright 2026 Daniele Penza.
The sources and licenses of files reused from other repositories are listed in [`docs/licenses/THIRD_PARTY_NOTICES.txt`](docs/licenses/THIRD_PARTY_NOTICES.txt).

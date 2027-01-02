<div align="center">

# 📜 Changelog

### Release history for K-IRRBB, IRRBB behavioral models in Excel/VBA

[![Format](https://img.shields.io/badge/Format-Keep_a_Changelog-0969da?style=flat-square)](https://keepachangelog.com/en/1.1.0/)
[![Versioning](https://img.shields.io/badge/Versioning-SemVer-6f42c1?style=flat-square)](https://semver.org/spec/v2.0.0.html)
[![Dates](https://img.shields.io/badge/Dates-YYYY--MM--DD-217346?style=flat-square)](#date-and-version-rules)
[![Staging](https://img.shields.io/badge/Staging-Unreleased_first-d97706?style=flat-square)](#unreleased)
[![Contributing](https://img.shields.io/badge/Changes-Contribution_guide-2ea44f?style=flat-square)](CONTRIBUTING.md)

<br>

**User-visible history · Explicit compatibility · Reproducible evidence · Immutable releases**

</div>

---

All notable changes to **K-IRRBB** are documented here.

This changelog follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/)
and [Semantic Versioning](https://semver.org/spec/v2.0.0.html). It records
released behavior and material unreleased changes; it is not a commit log, issue
tracker, or substitute for release evidence.

---

## 🧭 Maintenance policy

- Add material changes under **Unreleased** in the same pull request as the
  behavior or documentation they describe.
- Write from the user's perspective: describe the observable result, contract,
  compatibility impact, and migration need.
- Link the owning issue or pull request when it contains useful engineering
  detail.
- Record only validation actually performed. Static checks are never Excel
  evidence; state what was and was not run in Excel.
- Record any change to estimated parameters, stable shares, decay profiles or
  backtest statistics for unchanged inputs, with its cause.
- Move Unreleased entries into a dated version section only when a release is
  explicitly prepared.
- Do not edit a published release entry except to correct a demonstrable factual
  or link error; annotate material corrections instead of rewriting history.

See [CONTRIBUTING.md](CONTRIBUTING.md) for change and evidence requirements and
[SECURITY.md](SECURITY.md) for private vulnerability reporting.

<a id="date-and-version-rules"></a>

### Date and version rules

| Rule | Standard |
|---|---|
| Version | `MAJOR.MINOR.PATCH`, without the leading `v` in headings |
| Release heading | `## [X.Y.Z] - YYYY-MM-DD` |
| Date | Gregorian calendar date in ISO `YYYY-MM-DD` format |
| Ordering | Unreleased first; released versions newest to oldest |
| Comparison | Unreleased → `main` against the active release branch; each release → preceding tag |
| Patch | Backward-compatible correction or hardening |
| Minor | Backward-compatible capability |
| Major | Incompatible public-contract change |

The repository remains below `1.0.0` while its supported surface is still
forming. Pre-release status does not excuse undocumented breaking changes.
`python tools/check.py` enforces the heading format, real dates, newest-first
order, link references and the match with `VERSION`; the meanings of Patch,
Minor and Major are mine to apply.

<details>
<summary><strong>Entry categories</strong></summary>

<br>

| Category | Use for |
|---|---|
| **Added** | New supported capabilities, APIs, files, or tests |
| **Changed** | Changes to existing behavior, contracts, tooling, or documentation |
| **Deprecated** | Supported behavior scheduled for removal |
| **Removed** | Removed capabilities or compatibility |
| **Fixed** | Corrected defects |
| **Security** | Safely disclosed security corrections |
| **Documentation** | Material documentation-only changes |
| **Validation** | Evidence actually produced |
| **Compatibility** | Upgrade or migration effects |
| **Known limitations** | Deliberate, unresolved boundaries |

Use only the categories needed by a release.

</details>

---

<a id="unreleased"></a>

## [Unreleased]

> Not yet released. Development takes place on the active release branch,
> named in [`RELEASING.md`](RELEASING.md#current-status); changes to `main`
> need my explicit instruction.

### Added

- `IRRBB_DecayCensoringSensitivity`, the censoring sensitivity of decision 11
  (#36): with the same window, breaks, confidence and cutoff as
  `IRRBB_DecayFit`, it removes the censored last balances of the lineage
  (`IRRBB_ImportOutcomes`, "Censored last balance") from the following
  month's change and reports $\hat\mu$, $\mu^{*}$, $\hat\sigma$, the MPA
  path, the non-core share and the mean lives, labeled a sensitivity. The
  fit, its profile and the overlay are unchanged. `CORE_DecayFit` and the
  new `CORE_DecaySensitivity` share their input checks; the fit's results
  and error numbers are unchanged. New case `DEC-CENS-01`, with expected
  values from `tests/expected/decay/censoring_case.py` (standard library
  only); `docs/PUBLIC_API.txt` records the new entry point and its enum.
- The `DecayExample` sheet (CodeName `shDecayExample`), decision 6 of #36:
  the template's eleventh sheet holds the settings and the synthetic series
  of one decay run, the `DEC-E2E-01` series with the censored last balances
  of `DEC-CENS-01`, and the labeled blocks the example fills. The contract
  adds the names `DecayExample_Settings`, `_Info`, `_Fit`, `_Overlay`,
  `_Sensitivity`, `_Data`, `_Profile` and `_Status`, and the *Example* role
  and *Shared* owner. The development workbook has a **Run decay example**
  button. `WB-LAYOUT-01` expects 11 sheets and the new names; `lo_smoke.py`
  checks the example's outputs against the expected values and its failure
  path. The template is regenerated. Not yet run in Excel.
- Two aids for my review of the decay expected values, decision 7 of #36:
  `tests/expected/decay/second_reading.py` recomputes every value of the
  eight expected files from the contract, standard library only and with
  other algorithms, and `test_decay_second_reading.py` requires agreement
  within each file's tolerance; `docs/methodology/DECAY_HAND_CASE.md` works
  `DEC-PROF-01` and `DEC-LIFE-01` step by step. No expected value changes,
  and none is accepted yet.

### Changed

- `EX_DecayExample` now reaches its sheet only through the `DecayExample_*`
  names instead of a tab name and literal cells, so the contract no longer
  has an exception for examples. It also runs the censoring sensitivity,
  marks the run `RUNNING` and withdraws the previous results before it
  starts, writes values only and reports `COMPLETE - DECAY EXAMPLE RUN` or
  `FAILED` with the primary and cleanup error. A workbook saved from the
  earlier template has no `DecayExample` sheet: `WB-LAYOUT-01` fails there,
  and synchronizing its sheet code stops at the missing `shDecayExample`.
  Start from the regenerated template, or synchronize with `-SkipSheets`.
- `Certify-IRRBB.ps1` also presses **Run decay example** and records the
  example's run information, fit, overlay, sensitivity and profile in
  `buttons.log`. The evidence check requires `COMPLETE - DECAY EXAMPLE RUN`,
  no primary or cleanup error, and 32 output values equal to the expected
  values of `DEC-E2E-01` and `DEC-CENS-01` within their relative tolerance
  ($10^{-9}$); a candidate without the button is not expected to press it.
  `lo_smoke.py` compares the example by the same rule.

- After the v0.2.0 release, `release/v0.3.0` is the active branch: the
  Dependabot updates target it, the `[Unreleased]` comparison uses it and
  `RELEASING.md` names it. The status of README, INSTALLATION, CONTRIBUTING,
  the milestone guides and the social preview move to v0.3.0, and the Excel
  evidence statements cite the run on the release commit `ad04106` (#293).
- The social preview names non-maturity deposits first, with "Behavioral
  models for IRRBB" beneath, instead of "Interest rate risk in the banking
  book"; `docs/assets/README.md` records the naming rule.
- The README subtitle and purpose name non-maturity deposits as the subject
  and IRRBB as the context, as the social preview does, and state that other
  IRRBB behavioral assumptions are out of scope.
- The decay contract records the decisions of #36 as decisions 11 to 15 of
  `MODEL_CONTRACTS.md`: censored disappearances stay in the series as
  supplied, with a censoring sensitivity reported (built since, below); a break
  dated $D$ applies to the log change ending at $D$; the median path is the
  prudential $B_{t_0}\exp(\mu^{*} h)$; the diagnostics and boundaries are
  fixed as implemented; the standard backtest horizons are 1 to 12. The
  `CORE_Decay` header cites them instead of "to be confirmed".
- The project is named K-IRRBB-NMDs in the README title, the social preview
  and the workbook: the template's `A1` brand strip on every sheet and the
  `Readme` sheet title read `K-IRRBB-NMDs`, and its description names
  non-maturity deposit behavioral models in IRRBB. The template is
  regenerated.
- The 0.2.0 heading carries the publication date, 2026-12-10; the copy in the
  `v0.2.0` tag keeps the preparation date, 2026-12-09.
- `docs/EXCEL_EVIDENCE.md` counts the stages its numbered sections cover:
  seven in sections 1 to 6, and six scripted only.
- `REG-2`, the EBA Guidelines EBA/GL/2022/14, is verified against the EBA's
  own text for its title, dates of application and ¶110–111: the EU 5-year
  cap on the weighted average repricing date of retail, non-financial
  wholesale and operational non-maturity deposits, applied to the aggregate
  portfolio per currency, core and non-core together, with exceptions for
  regulated savings and constrained deposits. `SOURCES.md` records the
  provisions; `MODEL_CONTRACTS.md` states that the per-segment overlay does
  not apply this portfolio-level cap, which #35 decides. The overlay label
  now reads `[REG-2 para.111, verified]: portfolio-level, not applied (#35)`
  instead of calling the cap unverified; no number changes.

### Fixed

- `Certify-IRRBB.ps1` now probes the two validations of the `DecayExample`
  sheet (the segment list in `B6` and the dates from `B8`) with a refused and
  an accepted value. Their probes were missing, so the Excel session on
  `237ff8b` (2026-12-27) failed its template stage while every other stage,
  the decay example included, passed. `test_excel_evidence.py` now requires a
  refused and an accepted probe for every validation of the template.

---

<a id="020"></a>

## [0.2.0] - 2026-12-10

> First release: the workbook template, the data import and the Excel test
> harness of milestone v0.2.0, certified in Windows Excel 64-bit on the
> commit the `v0.2.0` tag names. The decay model it carries is a draft
> (milestone v0.3.0, #36) and is not validated.

### Added

- One command runs the Excel evidence session: `tools/Certify-IRRBB.ps1`, with
  the launcher `tools/Certify-IRRBB.cmd`, certifies the checked-out commit in
  Windows Excel. It records the host and its security settings without
  changing them, and checks the template: no repair, its names, CodeNames
  and validation, without printing or exporting it, so Excel never waits on a
  printer. It builds and compiles the development workbook
  and runs the harness and its failure path. It exercises the import
  (accepted, control totals matching and differing, a pasted invalid window
  date and attestation, a rerun), synchronizes a workbook from the template,
  makes the synchronizer fail on purpose and runs the source round trip. Each
  stage writes its own log, first line `CANDIDATE=`, in a bundle outside the
  checkout. `tools/write_excel_evidence.py` writes `host.json` from the logs,
  and `tools/check_excel_evidence.py` validates a bundle offline: source and
  log digests, and every stage judged again against values read from the
  candidate commit. Only 64-bit Excel certifies: a run whose stages all pass
  in another Office is `BEST_EFFORT`, never `PASS`, printed as such with exit
  code 3. `docs/EXCEL_EVIDENCE.md` defines the 13 stages the validator judges
  (#262). The session also checks
  the template's appearance in Excel against the template at the candidate:
  tab colors, the brand strip and title, the dropdowns (whose values Excel
  joins with the locale's list separator, such as `;`), the print titles and
  areas, and the page setup read from a copy Excel saves, never from Excel's
  print objects. A `buttons` stage checks every button of the development
  workbook and the macro it runs, and presses Import data and Run tests
  (#247). The import scenarios include an account file another process
  holds open for writing, which must be refused with error 70, and a
  `timing` stage records the import time of the large synthetic panel,
  with no speed target (#71). The manual procedure stays
  as the fallback. All 13 stages passed in 64-bit Excel on `4f58a2f`
  ([Validation](#validation)).
- The import can reconcile its totals against control totals from the source
  system. An optional third CSV file (`as_of_date,segment,currency,accounts,balance`),
  chosen on `Config` (`Config_ControlTotalsFile`, **Choose control totals file**
  in the development workbook) and passed to `IRRBB_ImportData` as the new
  optional last argument `controlTotalsPath`, lists the totals to check: each
  needs an import total for its date, segment and currency with the same
  number of accounts and a balance within 0.005 currency units, never adding
  currencies. A difference or a key with no total is the new error `E13` and
  rejects the whole import; malformed rows use `E01`–`E07` and `E09`, and a
  control balance at or above 1E+11, beyond which a Double no longer resolves
  the tolerance, is `E04`. The lineage records the file's name, size, rows read and SHA-256, or `none`.
  `DATA-RECON-01` checks matching totals, a count difference, balances just
  within and just beyond the tolerance and unknown keys against hand-assigned
  expected files, in Python and VBA. Existing calls without the argument run no
  check (#202).
- Workbook synchronization and source round trip (#6), following
  VBA-SACCR-Toolkit: `tools/Sync-IRRBB-VBA.ps1` with the launchers
  `Sync-IRRBB-VBA.cmd` (drag a workbook onto it to import the checkout's source)
  and `Sync-IRRBB-VBA-Downloads.cmd` (import modules from a folder, by default
  Downloads, without changing the checkout) updates the VBA project of an
  existing `.xlsm` in production or development mode without touching sheets;
  `tools/Export-IRRBB-VBA.ps1` exports a workbook's components with an
  `export-manifest.json`, and `tools/compare_vba_export.py` checks them against
  the source of one commit. `tools/vba-projects.json` lists both workbooks'
  components. The document modules `ThisWorkbook.cls` and one `sh<Sheet>.cls`
  per template sheet are now source files in `src/workbook/`; the development
  builder embeds them. `check_source.py` requires every component to lie in a
  synchronized directory and the document modules to match the template's
  CodeNames; `docs/EXCEL_EVIDENCE.md` adds the round trip as stage 6.
- **Decay model** per `MODEL_CONTRACTS.md` (draft `DECAY-1.0-draft`, not
  validated; review in #36): host-independent core `CORE_Math`, `CORE_Decay`
  and `CORE_Overlay`, and the public facade `IRRBB_Decay` (`IRRBB_DecayFit`,
  `IRRBB_DecayOverlay`, `IRRBB_DecayBacktest`, layout enums), listed in
  `docs/PUBLIC_API.txt`. Log changes with declared impulse breaks, residual
  sigma with n - 1 - K degrees of freedom, prudential drift, minimum probable
  amount at confidence c, conserved runoff profile, core and non-core split,
  mean lives in months, Ljung-Box and Jarque-Bera diagnostics with the
  empirical quantile, the `REG-1` overlay (non-core overnight, core-share cap,
  average-maturity cap by cutoff reduction; `REG-2` shown provisional and not
  applied) and the out-of-sample exceedance score with frozen parameters.
  Input is rejected below 36 log changes, on non-month-end dates, gaps,
  non-positive balances, unknown segments and currencies outside the run
  allowlist; the backtest rejects a zero balance at a forecast origin and
  accepts it only as the last realized balance.
- Decay cases `DEC-LOG-01`, `DEC-MPA-01`, `DEC-PROF-01`, `DEC-LIFE-01`,
  `DEC-CAP-01`, the new `DEC-E2E-01` and `DEC-ERR-01`, and the decay parts of
  `OOS-FREEZE-01`, `OOS-LEAK-01` and `OOS-SCORE-01`, run by the harness through
  `TEST_DecayCases`; synthetic fixtures with generator and seed
  (`tests/fixtures/decay/`); independent expected values from numpy and scipy
  with provenance (`tests/expected/decay/`), generated into
  `tests/modules/TEST_DecayData.bas`, which `tools/test_vba_harness.py` now
  keeps equal to the expected files.
- Example `examples/modules/EX_DecayExample.bas` (facade only). It reads a
  `DecayExample` sheet, which the template-based development workbook does not
  have yet (#36); `lo_smoke.py` runs the example and its invalid-input path
  when the sheet exists.
- Deliberate failure run (#8): `TEST_Harness.TEST_RunTestsWithInjectedFailures`
  runs every case with one failing assertion added to `HARN-OUT-01` and an
  unexpected error raised in `DATA-CODES-01`, so an Excel run can show that a
  failure ends `COMPLETE - FAILURES` with those cases `FAIL` and `ERROR`, never
  `PASS`, and that the next `RunTests` withdraws them. `docs/EXCEL_EVIDENCE.md`
  stage 4 now names this run and `TEST_RunTestsWithWriteFault`, and stage 3
  says to copy the `Checks` results. `tools/devbuild/lo_smoke.py` runs it.
- Per-period outcome lineage (#71): an accepted import now writes, per month
  end, segment and currency, the transitions from that month end by outcome
  (observed, verified closures, gaps, censored disappearances with the sum of
  their last balances, end of sample) and the accounts whose `close_date` the
  point-in-time view at that month end masks, to the new `DataSummary_Outcomes`
  area (`DataSummary!S14:AB20013`) through the new `IRRBB_ImportOutcomes`.
  The data contract now says how a masked account is counted (under its
  latest segment and currency on or before the origin). `DATA-PIT-01` and
  `DATA-IMPORT-01` check it against hand-assigned values for
  `availability.csv`.
- Segment selection (#71): the segments marked `Yes` on `Segments` form the
  run's segment list, recorded in the lineage. The import still validates and
  reconciles every segment, so leaving one out never turns a migration into a
  gap or a disappearance; the contract applies the selection when a model
  builds its sample (a transition enters only when its origin segment is
  selected). `IRRBB_ImportData` takes the list as a new argument; a run with
  no segment is refused. `tools/devbuild/make_large_panel.py` writes a 47 MB
  synthetic panel for timing the import in Excel.
- Data fingerprint (#71, stage 4): `CORE_Sha256` computes SHA-256 in VBA
  (DATA_CONTRACT.md decision 5) while the import reads each file, and the
  lineage records both fingerprints and the toolkit commit, taken from the
  workbook's build stamp (`Readme_SourceCommit`). `IRRBB_ImportData` takes the
  commit as a new argument (`toolkitCommit`). `DATA-SHA-01` checks the published FIPS
  180-2 examples and padding boundaries. The import time is local, without
  UTC offset (DATA_CONTRACT.md decision 9). In Excel, a 47.4 MB synthetic panel
  imports in about three minutes ([Validation](#validation)).
- Import from files (#71, stage 3): `IRRBB_ImportData`, the first public
  entry point, reads the account panel and market-rate CSV files (read only,
  other writers locked out while reading, streamed in 64 KB chunks, LF or
  CRLF), refuses a window whose dates are not month ends without a time of
  day, refuses to run without the timely closure reporting attestation, and
  returns totals, findings, warnings and
  lineage as tables. **Import data** on `Config` writes them to `DataSummary`
  under the status protocol: earlier results withdrawn first, totals only
  for an accepted import, primary and cleanup errors kept. `DATA-IMPORT-01`
  runs it end to end. `SECURITY.md` records the file access.
- Transition outcomes and point-in-time view (#71, stage 2): the import
  summary assigns every observed month its outcome (observed, verified
  closure, gap, censored disappearance, end of sample), and `CORE_ViewBuild`
  gives the rows known at a forecast origin with later close dates masked.
  The view exists only after an accepted import (no finding, no `E12`) and
  keeps to the data window.
  `DATA-PIT-01` and `DATA-PIT-02` now run in VBA: the hand-assigned outcomes
  and visible closures, and a leakage test showing that changing everything
  learned after an origin leaves the view at that origin unchanged.
- VBA import core (#71, stage 1): `CORE_Import` validates the account panel
  and the market-rate file line by line in the contract's rule order (`E01`–
  `E11`, cross-row `E11`, `E10`, `E05`, `E08`), and for a data window reports
  warnings `W01`–`W06`, totals per date, segment and currency (compensated
  sums, never across currencies) and missing extracts (`E12`).
  `DATA-VALID-01` and `DATA-INVALID-01` now run in VBA against the
  hand-computed expected files.
- Workbook template (#5): `src/workbook/IRRBB_Template.xlsx`, macro-free and
  sanitized, with ten sheets, their CodeNames, named input and output areas,
  input validation and a status cell per output sheet that starts as not
  current. `docs/WORKBOOK_CONTRACT.md` defines the layout and the result
  status protocol; the template is generated from
  `tools/workbook/build_template.py` and checked against it, the contract and
  the harness by `tools/test_workbook_template.py`. Placeholder sheets are
  marked as such.
- `WB-LAYOUT-01`: a harness case that checks the sheets, CodeNames and names of
  the built workbook through Excel.
- Regression harness for Excel (#8): `TEST_Harness.RunTests` runs every case
  in `docs/methodology/TEST_CASES.md` in register order and writes per-case and
  per-assertion results to the `Checks` sheet. Earlier results are withdrawn
  before a run; a case with no assertion or an unexpected error never passes; an
  unbuilt case is `NOT RUN`. If writing the results fails, the run ends
  `FAILED` with both the primary and the cleanup error shown, and no earlier
  result remains. First VBA cases: `HARN-OUT-01` (outcome and
  tolerance rules), `DATA-PARSE-01`, `DATA-PARSE-02` and `DATA-CODES-01`.
  `tools/test_vba_harness.py` checks their expectations against the contract
  and the registry against the register without Excel.
- First core modules: `CORE_Parse` parses the data contract's dates,
  decimals and rates without Excel's locale-dependent conversions, returning
  missing and invalid separately; `CORE_Codes` holds the segment codes and the
  currency allowlist.
- Development workbook builder (`tools/devbuild/`, import route for #6):
  writes `build/IRRBB_Dev.xlsm`, the workbook template with the VBA project
  generated from source, so no VBA trust setting is needed; standard library
  only; checked by `tools/test_devbuild.py` with an independent decoder.
- Daily repository traffic export with history on a separate branch,
  main-only analytics access, and traffic alerts, following the SA-CCR
  repository setup.
  Setup and verification are documented in `docs/TRAFFIC.md`.
- `tools/check_source.py` rejects Excel object-model and UI identifiers
  (`Range`, `Cells`, `Application`, `MsgBox` and others) in `src/core/` code,
  ignoring comments and string literals, so the model core stays
  host-independent; covered by `tools/test_core_boundary.py` (#2).
- Initial repository foundation for a source-first Excel/VBA IRRBB behavioral
  modeling application.
- Documentation of model scope, validation requirements, source boundaries and
  synthetic-data policy.
- Portable static-checking tools and CI configuration adapted from my SA-CCR
  repository.
- CodeQL scanning of the workflows, the label scripts and the Python tooling
  on pushes, pull requests (analyzed without uploading), weekly and on demand;
  an offline Markdown link check in the portable gates (`tools/check_links.py`)
  with a weekly run that also requests external links; and a workflow that
  removes milestones from pull requests, since milestones belong to issues.
  Each comes with offline tests (#135).

### Changed

- Static repository checks run on every pull request, whatever its base, so a
  pull request stacked on a task branch gets the required **Repository
  integrity** check before it is retargeted. Pushes still run the checks only
  on `main` and `release/**`. `tools/test_workflow_pins.py` fails when a
  workflow's push branch filter omits the default branch (#280).
- `tools/setup_repository.py --apply` writes only the plan I reviewed: the
  preview prints `Plan digest: <sha256>` over the ordered plan (method,
  endpoint and payload of each operation), and `--apply` requires
  `--approve-plan <digest>`, recomputes the plan and stops before any write
  when the digest is missing or differs. A plan with nothing to write needs no
  digest. `tools/README.md` shows the two-step preview and apply (#223).
- The settings baseline `docs/repository-settings.json` records the
  repository's Actions settings: SHA pinning required, `read` default workflow
  permissions, no pull-request approval by GitHub Actions, approval required
  for all external contributors' fork pull requests, and 90-day artifact and
  log retention; `tools/setup_repository.py` validates them when it loads the
  baseline. `--check` reads them from the Actions permissions endpoints and
  reports a difference, or a value it cannot read, as drift; the evidence file
  lists expected and observed values. The script never changes them: `--apply`
  names each one that differs and exits 1 instead of reporting VERIFIED (#221).
- The bug, feature and documentation forms require a start date
  (`YYYY-MM-DD`, Europe/Rome), asked just before the target end date. Issue
  triage reports an open issue whose start date is missing, unreadable or
  after its target end date; it reads the date under a level-2 or level-3
  "Start date" heading or on a `- Start date:` line, as it reads the target.
  `tools/check_issues.py --check-config` fails when a form does not require
  the start date. The traffic alert issue carries its filing date as start
  date. GOVERNANCE.md, CONTRIBUTING.md, TRAFFIC.md and tools/README.md
  describe the rule (#208).
- No ruleset can be bypassed any more, by admins included. "Protect main" and
  "Protect release branches" lose their admin bypass; release branches now
  require pull requests that are up to date with their base, and accept a
  squash (task pull requests) or a merge commit. After an integration, a
  release branch is levelled with `main` through a merge-commit pull request
  from a task branch that merges `main` into it, instead of an admin push. `tools/setup_repository.py` refuses a baseline
  ruleset with bypass actors. RELEASING.md, GOVERNANCE.md, CONTRIBUTING.md and
  tools/README.md describe the procedure (#160).
- The issue forms require a target end date: you propose one before the
  milestone's due date, and I may change it during triage. The bug form adds
  required fields for the host environment (Windows and Excel version, Office
  bitness, locale), acceptance criteria and a validation plan, and an optional
  field for evidence, workaround and recovery. The documentation form replaces
  its two combined fields with required fields for the document and section,
  the problem type, the problem, the proposed correction, a supporting source,
  acceptance criteria and validation. The feature form adds an optional
  "Alternatives considered" field. `tools/check_issues.py --check-config` fails
  when a form does not require the target end date or the dependencies (#161).
- `P1` is now reserved for a confirmed calculation bug that gives wrong
  results for valid inputs; other correctness defects, such as a broken
  import or a contract violation, are `P2`. The label description, the triage
  message, GOVERNANCE.md, LABELS.md and CONTRIBUTING.md use that definition
  (#162).
- mypy also reports unreachable code (`warn_unreachable`, which `strict` does
  not include), and CI proves the setting is active with a probe; the tooling
  had no such code (#166).
- Dependabot pull requests are assigned to `danielep71`, as every issue is
  (#164).
- The daily traffic export reads the traffic API with a short-lived token of
  a GitHub App that has only `Administration: read`, created in each run from
  the `analytics` environment's `TRAFFIC_APP_CLIENT_ID` variable and
  `TRAFFIC_APP_PRIVATE_KEY` secret, instead of the `TRAFFIC_TOKEN` personal
  access token, which is no longer read and no longer needs rotating. Its
  inline Python moves to `tools/traffic_history.py`, with offline tests in
  `tools/test_traffic_history.py`; the `traffic-history` files, columns and
  badges are unchanged, and a collection replayed after a later one no longer
  overwrites it. A `collect` job with `contents: write` pushes the history
  without persisted checkout credentials, and a separate `alert` job with
  `issues: write` and no App token reads the pushed history. The schedule
  moves to 06:17 UTC, and a clone spike no longer raises an alert, since CI
  checkouts count as clones; clones stay in the CSV files, the alert body and
  the badge (#137).
- The repository settings and rulesets are a checked baseline,
  `docs/repository-settings.json`, instead of prose. `tools/setup_repository.py`
  previews the difference without writing, applies it with read-back
  (`--apply`) or verifies read-only (`--check`), writes a dated evidence file,
  refuses to run without admin rights and never touches a ruleset the baseline
  does not name. The baseline adds a ruleset for `traffic-history`, turns off
  rebase merging and Dependabot security updates, and keeps the existing
  rulesets for `main`, `release/**` and `v*` tags unchanged. GOVERNANCE.md and
  RELEASING.md point to it (#138).
- Issue triage reports instead of defaulting. The issue-metadata workflow,
  which added `P3`, dropped extra priorities and set a default milestone, is
  replaced by the read-only Issue triage workflow and `tools/check_issues.py`.
  It reports each open issue that lacks an assignee, exactly one priority, an
  open milestone with a due date, a target end date before it or a
  dependencies section, that has `P1` without `bug`, a label outside the
  catalog, or `blocked` out of step with its prerequisites. The issue forms
  keep a provisional priority and ask for a target end date and the
  dependencies. The traffic alert files its issue under the open milestone
  with the earliest due date after today, so the `ISSUE_MILESTONE_NUMBER`
  variable is no longer read (#136).
- The active release branch is named only in RELEASING.md's current-status
  table, in `.github/dependabot.yml` and in CHANGELOG.md; the other documents
  link to that table. `tools/test_workflow_pins.py` fails when another file
  names the branch, and Static repository checks fails when a Dependabot
  `target-branch` is not an existing branch (#134).
- CI runs one exact Python, 3.13.18, in every workflow, including the traffic
  workflow, which used the runner's `python3`. A non-required
  job runs the portable gates on the minimum supported Python, 3.11, which
  replaces 3.10 (end of life) in `pyproject.toml` and the documentation.
  `tools/requirements-quality-ci.txt` moves to Ruff 0.17.4 and mypy 2.4.1,
  hash-locked for CPython 3.13, and Dependabot now proposes their updates as
  one grouped pull request. `tools/test_workflow_pins.py` checks the versions,
  the setup in every job that runs Python and every Dependabot target (#131).
- The pull request template says to use `Resolves #` on task PRs and `Refs #`
  on integration PRs and PRs that only carry earlier work, so that no issue
  closes at the wrong time, and adds a final-head review: the final head SHA,
  the reviewed commit and its result, and the Static repository checks run,
  renewed after any push. `docs/GOVERNANCE.md` describes both under "Pull
  requests" (#133).
- CI now installs Ruff and mypy from the hash-locked
  `tools/requirements-quality-ci.txt` and runs `ruff check tools` with a
  complexity-ceiling probe, and checksum-verified actionlint 1.7.12 on the
  workflows, as VBA-SACCR-Toolkit does, and `mypy --strict` on every module in
  `tools/`, tests included, with a strict-mode probe; `tools/` is clean under
  both (#115).
- Dependabot proposes weekly updates of the pinned GitHub Actions as pull
  requests against the active release branch, labeled `ci` and `P3`, as in
  VBA-SACCR-Toolkit; `actions/upload-artifact` is updated to v7.0.2 and every
  action pin carries its version comment (#116).
- The project is named K-IRRBB, like its sibling K-SACCR: the README heading,
  the governance documents, the PR template, the traffic alert and the title
  on the workbook's Readme sheet use the new name. The repository was
  subsequently renamed, from `VBA-IRRBB-Toolkit` through
  `K-IRRBB_Behavioral_Models` to `K-IRRBB-NMDs`; clone instructions, badges,
  issue and milestone links and security/help links follow, and GitHub
  redirects the earlier names. Identifiers, file names and the `IRRBB_`
  prefix are unchanged.
- The workbook template follows my SACCR visual identity:
  black-and-gold `K-IRRBB` branding, blue title bands, Aptos typography,
  distinct input/output headers, colored tabs, consistent spacing and landscape
  print setup, with a short Readme workflow, section labels on DataSummary and
  Checks, and readable amount, count and diagnostic formats. Development-workbook buttons share the
  palette and avoid the status block. The template remains reproducible from
  its generator; sheet order, CodeNames, named ranges, validations, status rules
  and calculation behavior are unchanged. Native Excel visual verification is
  still required.
- The data contract now states that dates have a year from 1900 to 9999 (the
  Excel date system) and that a decimal has digits on both sides of any `.`
  (#8).
- The repository is now licensed under the Mozilla Public License 2.0
  (MPL-2.0) instead of MIT (#49). `LICENSE` holds the MPL-2.0 text and is the
  license notice for every file; contributions are accepted under MPL-2.0.
  Copies obtained before the change keep the MIT License.
- The active release branch is now `release/v0.2.0`, opened from `main` when
  milestone v0.1.0 closed (#55); RELEASING.md's current-status table names
  it. `release/v0.1.0`, opened after the foundation was integrated (PR #13),
  carried the foundation work; release branches are named `release/vX.Y.Z`.

### Removed

- The one-off `Bootstrap v0.1.0 tracking` workflow and
  `tools/bootstrap_tracking.py`. The v0.1.0 milestone and issue metadata they
  created remain; the workflow no longer runs with `issues: write` on every
  push to the release branch.

### Fixed

- Three VBA paths now do what their contracts say (#261):
  - the decay example ends its error handler with `Resume` before cleaning up,
    so a cleanup error is reported with the first error instead of escaping;
    `test_vba_error_handlers.py` rejects a handler that sets a new handler
    before `Resume`;
  - the harness cuts the case and assertion tables at their named areas and
    says so in the status, as the workbook contract's status protocol states
    (`TEST_RowsToWrite`, tested in `HARN-OUT-01`); the template colors a status
    by its prefix, so `COMPLETE - FAILURES` with that note stays red;
  - `CORE_ParseDecimal` limits the digits before the point to 300 instead of
    the digit total to 1E+300, so a balance such as 1E+296 written with four
    decimals is no longer refused. The data contract and the Python reference
    state the same rule (`DATA-PARSE-02`).
- The coefficients of `CORE_NormSInv` are spelled with 15 significant digits,
  the precision the VBE keeps: it rewrote `-0.007784894002430293` as
  `-7.78489400243029E-03`, so the workbook did not hold the source's numbers
  and the source round trip failed. The result is unchanged: a Halley step
  refines the approximation. `test_vba_double_literals.py` rejects a number
  with more than 15 significant digits in any module (#238).
- The source round trip compares numbers in code by value and type: the VBE
  rewrites their spelling on import (`1E+11` as `100000000000#`,
  `0.0000000000000000001` as `1E-19`, `&H1000000&` as `&H1000000`), which
  `compare_vba_export.py` reported as three differences in the first Excel
  run. `&H8000` and `&H8000&` still differ, as their values do; such lines
  are counted (#238).
- `CORE_Import` compiles in Excel: `IndexOfTotal` and `IndexOfPeriod` named a
  parameter `currency`, a reserved word of VBA, so Excel rejected both
  declarations and reported "Sub or Function not defined"; LibreOffice accepts
  the name. The parameter is `currencyCode`, and `test_vba_reserved_words.py`
  rejects a reserved word declared as a name in any module (#241).
- `MODEL_CONTRACTS.md` no longer says structural breaks are declared in a run
  configuration, which does not exist: the caller of `IRRBB_DecayFit` passes
  the month ends at which declared breaks end, for the segment and currency of
  the call, as `DATA_CONTRACT.md` states (#230).
- The preview and `--check` of `tools/setup_repository.py` run without admin
  rights: they read what the caller can read and record every value an
  endpoint refuses with 403 or 404 as unknown, with the endpoint and HTTP
  status, in the output and the evidence file. An unknown value is drift,
  never VERIFIED; a 404 from an endpoint that answers only admins is no longer
  read as "off" for anyone else. Each run reads every endpoint once, and the
  evidence file records those same answers, so its result never disagrees with
  its rows. `--apply` still requires admin rights and checks them before any
  write (#222, #221).
- `tools/setup_repository.py` records a ruleset field that GitHub's response
  omits, such as `bypass_actors`, which GitHub returns only to callers allowed
  to see it, as unknown instead of reading a missing `bypass_actors` as no
  bypass. An unknown ruleset is drift in `--check`, appears as unknown in the
  evidence file, and makes `--apply` stop before any write, naming the ruleset
  and the field (#220).
- A label reconcile run with `--dry-run` no longer stops at the first planned
  deletion of a label still in use: it lists every planned change, marks each
  blocked deletion with the issues or pull requests that use the label, changes
  nothing and exits 0. A real reconcile still refuses those deletions, with the
  same message, before any change (#224).
- The pull-request milestone guard (`.github/scripts/pr-milestones.py`) appends
  to the job summary a table of each pull request and the title of the
  milestone removed from it, or a line saying none was removed, instead of
  only a count in the log. Titles are written as data: backslashes and pipes
  are escaped and line breaks become spaces, so a title cannot break the
  table. `tools/test_pr_milestones.py` covers the summary, including a title
  with a pipe, a backslash and line breaks (#225).
- Contract wording matches the code: `DATA_CONTRACT.md` states that a
  structural break reaches `IRRBB_DecayFit` as a month end, applies to the
  segment and currency of the call and has its reason recorded by the caller;
  `WORKBOOK_CONTRACT.md` defines the *Template* owner of `Segments_Codes` and
  names the three Config buttons of the development workbook; the
  `IRRBB_ImportData` header asks for 40 lower-case hex digits, as the check
  accepts. Tests keep the owners and the buttons aligned with the contract
  (#201).
- Documentation follows its own conventions: label descriptions and the Code
  of Conduct speak in the first person; the branch model, `GOVERNANCE.md` and
  `TRAFFIC.md` hold no history (the one-time step leaves the App setup: if the
  replaced `TRAFFIC_TOKEN` secret still exists, delete it and revoke its
  token); the `WB_` and `EX_` module prefixes are
  documented and enforced by `check_source.py` with the others; the public
  API rule names what `check_vba_public_api.py` checks instead of a versioned
  manifest; `CORE_Max` and `CORE_Min` have contract headers; `LABELS.md`
  documents every catalog label and no longer mentions version labels; and
  milestone titles use GitHub's form `vX.Y.Z - Title` (#200).
- The feature issue form asks for the methodological basis, compatibility and
  validation, required, as `CONTRIBUTING.md` describes a feature issue, and the
  pull request template asks for `python tools/check.py --ci`, the command of
  the definition of done; `tools/test_contribution_templates.py` keeps them
  aligned (#197).
- Documentation describes the current files: the methodology roadmap states
  that the draft decay model is built in VBA and under review (#36) while the
  rate and stable-amount models are not built; `REPOSITORY_STRUCTURE.md` names
  both facades in `PUBLIC_API.txt`; `DATA_CONTRACT.md` states that the importer
  fails on aggregate overflow and places the account-panel rules (`E04`
  balance overflow, `E10`, `E11`) under the account-panel heading; the v0.2.0
  milestone guide lists the Issue triage workflow (#136) instead of the
  replaced metadata workflow (#41) (#195).
- The data-contract expected files record their provenance as the fields
  TEST_CASES requires (tool, steps, date, person) instead of free text, and a
  test fails when any expected file lacks them. TEST_CASES gives
  OOS-SCORE-01's reference as the `make_expected.py` count its file records,
  and states that its `z = -2.0` is an independent input of the scoring check,
  not derived from `confidence` (#196).
- The regression harness reaches `Checks` and `Readme` only through defined
  names, as WORKBOOK_CONTRACT requires, instead of the tab names `Checks` and
  `Readme`, literal cells and a scan for the "Source commit" label. A new name,
  `Checks_Info` (`Checks!$B$4:$B$11`), holds the harness run information;
  WB-LAYOUT-01 expects it and the template is regenerated. The contract states
  its one exception: example modules address their own sheet, outside the
  contract, by tab name and literal cells (`EX_DecayExample`, #36) (#194).
- The automation and its documents agree: GOVERNANCE states that creating a
  `release/**` branch is the one change the required check does not gate; a
  label reconcile on `main` is never cancelled midway, only superseded
  pull-request validations are; `tools/README.md` says that only the reconcile
  job changes live labels, from `main`, while pull requests run their own label
  scripts read-only, and no longer says CI skips the synchronizer tests;
  Dependabot's comments no longer claim the issue audit covers its pull
  requests; Ruff and mypy cover `.github/scripts/`; each script requests one recorded
  REST API version (`2026-03-10` for the traffic export, which was written
  against it, `2022-11-28` elsewhere). New tests check the
  traffic schedule against `docs/TRAFFIC.md`, setup-python pins whatever their
  layout, the Repository integrity job and its triggers, and that no automation
  changes the labels or milestone of an existing issue (#199).
- The settings baseline now records the `analytics` environment's deployment
  branches (`main` only) and the CodeQL default setup state (`not-configured`).
  `tools/setup_repository.py --check` verifies both and lists them in the
  evidence file; `--apply` restricts the environment to the baseline branches,
  keeping its wait timer and required reviewers and never touching its secrets
  or variables, and turns the default setup off (#198).
- `WB-LAYOUT-01` counts only workbook-level defined names. The template also
  sets 13 sheet-level print titles and areas, which Excel lists in
  `Workbook.Names` (LibreOffice does not), so the expected 24 would have failed
  in Excel (#193).
- INSTALLATION and the CONTRIBUTING review checklist no longer require Excel
  evidence for every VBA change before merge: as GOVERNANCE states, a VBA
  change records Excel results when run, or states them as not run, and a
  release candidate needs them (#191).
- The release checklist no longer asks for a fast-forward of the release
  branch, which the rulesets refuse: it asks for the levelling pull request of
  step 4. RELEASING and CONTRIBUTING state that this pull request is the one
  merged with a merge commit, and name its branch `fix/level-<release>-after-<PR>`
  (#190).
- The decay facade and the data contract name the same source for the decay
  balance series: in production the per-segment totals of the import
  (`IRRBB_ImportTotals`), never a series the user supplies; tests and examples
  pass synthetic series (#189).
- The data contract states that the import reports per date, segment and
  currency totals, each account row counted once (#188); the reconciliation
  against control totals is in #202 (Added).
- Dependabot updates every `github/codeql-action` step in one grouped pull
  request, since CodeQL fails when `init` and `analyze` differ in version; both
  steps are pinned to v4.39.3, in place of the separate #180 and #181 (#183).
- The settings check no longer treats paused Dependabot security updates as
  in effect: when the baseline wants them on but GitHub has paused them,
  `--check` reports drift and `--apply` fails its read-back. When the baseline
  wants them off, enabled but paused updates count as on and are turned off,
  since they resume on their own. The evidence file shows "on (paused)"
  (#165).
- The Markdown summaries of label synchronization and label drift no longer
  break on a label name, color, description, path or error message that holds
  a backtick, a pipe or a line break. A shared helper,
  `.github/scripts/markdown.mjs`, writes each value as a code span whose fence
  is longer than any run of backticks inside it, escapes pipes in table cells
  and turns CR, LF and CRLF into a space; the drift check reads the
  reconciler's plan table with the same rules. Both self-tests cover these
  values, and the label workflows now also run when the helper changes (#163).
- The link check no longer accepts plain `http://` links. The offline check,
  part of `tools/check.py` on every push, reports each external `http://` link
  in the Markdown as "insecure link (use https)"; `https://` and
  protocol-relative `//host` links stay allowed. The weekly `--external` run
  requests HTTPS only, also on redirects, and reports a redirect to another
  protocol as an error instead of following it without TLS (#168).
- Static repository checks no longer cancel the run of an earlier push to the
  same branch: only a newer commit on the same pull request cancels a run, and
  every other run keeps its own group, so each pushed commit keeps its
  result (#167).
- The label reconcile job runs only from the default branch: a manual
  dispatch from another branch no longer applies a manifest that has not been
  integrated (#169).
- Merging an integration pull request no longer deletes the release branch:
  "delete head branches on merge" had removed `release/v0.2.0` when its
  integration pull request merged into `main`. The settings baseline now has
  "Prevent release branch deletion", a deletion rule for `release/**` with no
  bypass (#158).
- Label synchronization sends its API requests to the host GitHub Actions
  names in `GITHUB_API_URL` (trailing slashes removed), falling back to
  `https://api.github.com`, instead of a hard-coded address. Its self-test now
  also runs a full reconcile against a local API, which checks that a label
  in use is never deleted and an unused one is (#152).
- The daily traffic export no longer loses a collection when
  `traffic-history` moves during the run: a rejected push is retried up to
  three times, each time rebuilding the history on the latest branch from the
  same collection. Every successful exit, including "no change", reports the
  pushed commit, and the alert job fails unless that report is a full commit
  SHA, so an empty report cannot make it check out the default branch (#153).
- Label reconciliation no longer deletes labels that are still in use. Before
  any change, each label that pruning would delete is checked against every
  issue and pull request, open and closed (names with a comma by reading all
  items, since the labels filter cannot express them); if any is in use, the
  run refuses with one message listing them and changes nothing. The reconcile
  job also holds `pull-requests: read`, so labels used only on pull requests
  are seen (#151).
- Issue triage reads a target end date under a level-2 "Target end date"
  heading, as I write it, and treats only issues on a `Blocked by` line as
  prerequisites; other issues named in a dependencies section are context and
  need only exist. GOVERNANCE.md, LABELS.md and the issue forms describe the
  convention (#146).
- The workbook template gives DataSummary, which the data import writes, the
  status `NOT RUN` instead of `NOT RUN - not implemented`; only placeholder
  sheets now say they are not implemented, as `docs/WORKBOOK_CONTRACT.md`
  states. `TEST_DecayCases` raises the harness's `TEST_ERR_NO_CASE` for an
  unknown case, as the other case modules do.
- Comments that no longer matched the code, or came from the project template
  or VBA-SACCR-Toolkit unadapted, are corrected across the VBA source, tests,
  Python tooling, workflows, the synchronizer and the repository control files;
  `.gitattributes` marks `docs/assets/` as documentation instead of `assets/`
  and `images/`, which do not exist.
- The synchronizer drops procedure-level attribute lines (for example
  `Attribute Worksheet_Change.VB_Description = ...`) from document modules
  before pasting their code, where they would be invalid VBA; the code around
  them is kept (#118).
- Label commands now default to the checked-in `.github/label-policy.json`.
- Workbook package checks reject missing core parts and archive corruption;
  these structural checks do not certify Excel compatibility.
- Traffic history labels the repository count `open_issues_and_prs`, including
  pull requests, and preserves values when migrating the old CSV column.
- Traffic alert issues are created in the open milestone with the earliest due
  date, so every issue carries one (#136).
- The data-contract reference check applies the cross-row history rule
  (`E11`) before duplicate (`E05`) and currency-change (`E08`) rules and to
  every affected row, as `DATA_CONTRACT.md` orders them; duplicates and
  currency changes no longer hide inconsistent account dates.
- Repository audit corrections (#25): shared VBA comment/continuation lexer,
  exact workbook path and encoding-independent XML reference checks, stronger
  account/market fixture validation, and reconciliation without premature rounding.
- Core-boundary checks now reject `CreateObject` and `GetObject`, including
  variable or concatenated ProgIDs that could previously hide Excel access.
  External COM automation belongs in host adapters; these names are reserved
  in core code even for non-Excel objects. Comments and strings remain allowed
  ([#22](https://github.com/danielep71/K-IRRBB-NMDs/issues/22)).
- Continued comments now recognize VBA whitespace, including tabs, and require
  the continuation underscore immediately before the newline.

### Security

- The synchronizer and the export script need Excel's *Trust access to the VBA
  project object model*; `SECURITY.md` says to enable it only while running
  them. The development-workbook builder still needs neither Excel automation
  nor that setting (#6).
- `.gitignore` now keeps local data, extracts, snapshots and parameter
  exports out of Git (rooted `private/`, `local-data/`, `extracts/`,
  `snapshots/`, `exports/` and `parameter-exports/` folders), ignores binary
  data, statistical-package and archive formats, and covers more key and
  credential files. Synthetic CSV and JSON fixtures stay trackable (#11).

### Documentation

- `docs/GOVERNANCE.md`: a PR that levels a release branch with `main` needs no
  new automated review when its head is the integration merge commit, its diff
  against the release branch is empty, and the integration's final-head review
  covered the same tree; its record names that review, and the required check
  still runs. `RELEASING.md` step 4 lets that merge fast-forward (#281).
- `docs/presentations/` holds a 70-slide lecture, *Modeling non-maturity
  deposits*, with speaker notes and a PDF copy: the Basel, CRD/CRR and EBA rules,
  the volume, rate and migration models, the outlier tests and the EU IAS 39
  carve-out. It is teaching material and validates no model.
- An audit of every Markdown file at `a194545` corrected 32 statements: the
  scripted-only Excel stages are six; the manual procedure runs stages 1 to 6;
  the Excel scope of the `32ff849` run excludes #264; superseded changelog
  entries; milestone status lines and v0.2.0's tracked issues; the masked
  account counting rule as data-contract decision 11; and US spelling (#267).
- `docs/licenses/THIRD_PARTY_NOTICES.txt` lists the files adapted from
  VBA-SACCR-Toolkit, EXCEL-VBA-PROJECT-TEMPLATE and MyTemplate, with each
  source's license where verified and the changes made, and is linked from
  `README.md` and `CONTRIBUTING.md`.
  Workflows, configuration, scripts and tests no longer name other
  repositories or cite issue and pull request history in their comments; the
  Markdown documents record my decisions in the first person and address
  contributors directly. `CONTRIBUTING.md` states both rules (#132).
- Correct the contributor guide's current status: the draft Decay engine exists
  but remains unvalidated under #36; Rates and Stable are not implemented.
- The manual-import component list in `INSTALLATION.md` names every module of
  `tools/vba-projects.json`, production and development, including the seven
  decay and example modules it omitted; `tools/test_devbuild.py` keeps the two
  equal.
- The milestone guides in `docs/Milestones/` follow one schema, the same as
  the GitHub milestone descriptions: Objective, Scope, Exit criteria, Tracked
  issues and dependency, Not in scope and Release evidence. Each keeps its
  rationale, a synthetic acceptance case and its references; the v0.3.0 guide
  names the open decay decisions of #36 and the missing `DecayExample` sheet,
  and the v0.4.0 and v0.5.0 guides name their registered cases.
- Social preview image `docs/assets/IRRBB_social_preview.png`, titled
  K-IRRBB and generated from `IRRBB_social_preview.html` in the layout of
  K-SACCR and K-FRTB-SA, and shown at the top of the root README. Its figures are the
  decay reference case `DEC-E2E-01` (draft, #36) and the REG-1
  core-deposit caps; `docs/assets/README.md` records each source and how to
  regenerate the image.
- Data-contract amendment for point-in-time data (#32), decided on
  2026-10-09: a back-filled `close_date` is accepted but masked in the
  point-in-time view at earlier forecast origins, and closures are assumed
  reported by the month end in which they occur (attested per import, recorded
  in the lineage); only a recorded closure is a
  cash-out, and an account that disappears without one is right-censored
  (`W05`, redefined); a month end with no rows inside the window rejects the
  import (new `E12`); `E10` now also rejects a row dated on its own `close_date`, so a
  closure never sits on a month-end row. `DATA_CONTRACT.md` defines the outcome of every
  transition (observed, verified closure, gap, censored, end of sample) and its
  eligibility and lineage; `MODEL_CONTRACTS.md` updates the stable-model
  cash-out rule and the predictor timing. A hand-built fixture and leakage
  tests (`DATA-PIT-01`, `DATA-PIT-02`) check it.
- Translate all milestone guides into US English and establish US English
  as the repository language standard. Standardize surrounding documentation
  while preserving glyphs, navigation, technical scope, and official source
  titles.
- Detailed milestone guides in `docs/Milestones/`, one per milestone
  from v0.1.0 through v1.0.0, with a navigation index, purpose, deliverables,
  dependencies, synthetic examples and completion evidence. Implementation
  tracking gaps are explicit; the guides do not change model contracts or
  assert that planned functions are delivered.
- The v0.1.0 guide records the milestone as closed on 2026-10-09: each
  deliverable links its issue and the document where it lives, the
  distribution review (#42) and MPL-2.0 relicensing (#49) are included, and
  the completion criteria are marked met. The status sections of README,
  `CONTRIBUTING.md`, `INSTALLATION.md` and `RELEASING.md` now name v0.2.0 as
  the active milestone.
- `docs/FOUNDATION_CLOSEOUT.md` records the v0.1.0 closeout: every checklist
  item is marked met with the evidence it rests on.
- Root documents (`CHANGELOG.md`, `CODE_OF_CONDUCT.md`, `CONTRIBUTING.md`,
  `INSTALLATION.md`, `RELEASING.md`, `SECURITY.md`) expanded to my
  documentation standard, with headers, badges and complete
  workflow, evidence, security and release sections.
- `CONTRIBUTING.md` gains a "Data, confidentiality and provenance" section:
  what counts as synthetic, private visibility is not permission, no
  third-party code or restricted manuals without rights, provenance in every
  PR, and what to do if sensitive material is committed. `docs/GOVERNANCE.md`
  adds a licensing and distribution gate with a full-history scan procedure
  (#11).
- The architecture, validation plan and feature issue form refer to a
  generic downstream ALM platform instead of a named vendor product (#11).
- Model contracts accepted (#9) in `docs/methodology/MODEL_CONTRACTS.md`:
  rate pass-through (unit roots, Engle-Granger long run and cointegration,
  symmetric and asymmetric ECM, constraints rejected not clipped), stable
  amount (one-month survival share, balance-weighted fractional logit,
  predictors known at the forecast date, convergence and separation
  failures) and decay (log changes, prudential drift, minimum probable
  amount, conserved profile, mean life), with segment granularity,
  out-of-sample freeze, confidence bands, scenarios, and the regulatory
  overlay kept separate from the fit. `SOURCES.md` registers the cited
  sources: BCBS d368 (core-deposit categories and caps) and Delegated
  Regulation (EU) 2024/856 (outlier-test scenarios and floor) verified,
  EBA/GL/2022/14 not yet; `TEST_CASES.md` registers the numerical
  reference cases with provenance rules and tolerances.
- Data contract accepted (#4) in `docs/methodology/DATA_CONTRACT.md`: account
  panel and market-rate field dictionaries with types, units and null policy;
  segment codes `RET_TX`, `RET_NTX`, `WHS_NFC`; reconciliation; all-or-nothing
  import with error codes `E01`–`E11` and warnings `W01`–`W06`; gaps,
  openings, closures, migrations, outliers and look-ahead; CSV streaming for
  panels beyond worksheet limits; and lineage. Synthetic fixtures with
  hand-computed totals and warnings are checked by `tools/test_data_contract.py`.
- Supported hosts decided (#3): Windows 64-bit Microsoft 365 or Excel 2016+
  is the supported target, 32-bit is best effort (kept compiling, not
  certified), Mac, web and Excel 2013 or earlier are not supported. Only the
  four default VBA references are allowed, and the workbook has no runtime
  dependency beyond Excel; Python or R may produce reference values offline.
  `INSTALLATION.md` separates these commitments from test evidence, and
  `docs/EXCEL_EVIDENCE.md` defines the clean-build, compile, smoke-run,
  failure-path and cleanup stages, their outcomes and per-bitness rules.
- `docs/REPOSITORY_STRUCTURE.md` rewritten as the architecture, which I
  accepted: profile rationale, the intended Excel workflow, layout,
  dependency direction, public API boundary, canonical units at the facade,
  immutable versioned parameter sets and intentional non-goals (#2).
- The v0.1.0-to-v1.0.0 roadmap I approved: workbook/import/harness work moves
  to v0.2.0, with all Excel obligations retained; model-contract amendments
  are split into milestone-specific prerequisites (#26, #32-#37). Independent
  benchmarks accompany each model, and Stable-Decay composition is explicit.
- Accepted host/data/model records now have direct evidence links; unresolved
  model interpretation and reproducibility requirements are tracked in #26.
- `RELEASING.md` and `CONTRIBUTING.md` follow the rulesets copied from
  VBA-SACCR-Toolkit: task PRs are squash-merged into the release branch, the
  release branch is merged into `main` with a merge commit from its own PR, and
  the release branch, which cannot be deleted, is then levelled with `main`
  through a merge-commit PR (#170). VBA may be merged into the release branch before Excel
  evidence exists; nothing is released without it.
- Documentation prepared for public visibility (#42): `SECURITY.md` routes
  reports through GitHub private vulnerability reporting, with email as the
  fallback; `docs/TRAFFIC.md` states that the traffic branch is public and
  holds aggregate counts only; README, `CONTRIBUTING.md`, `GOVERNANCE.md` and
  the foundation closeout no longer assume a private repository, and public
  visibility is recorded as my decision, separate from any release.

### Validation

- Excel, Windows 11 x64, Excel 16.0 build 20430, 64-bit: `tools/Certify-IRRBB.cmd` passed all 13 stages on `4f58a2f` (2026-11-12),
  validated offline (`RESULT=PASS`). The harness ran 22 cases `PASS` and 14
  `NOT RUN` (the Rates and Stable cases, not built); the failure path, every
  import scenario (control totals, pasted input, a locked file), the buttons,
  the template's appearance, the synchronizer and the source round trip passed;
  a 47.4 MB synthetic panel imported in 180 s. The run covers the VBA changes
  of #264 (decay example cleanup, harness table cut, decimal parser). This
  shows the source compiles and behaves as tested in Excel; it validates no
  model.
- Decay model as merged into `release/v0.3.0`: `python tools/check.py --ci`
  passes; LibreOffice 24.2 headless proxy run of the development workbook, see
  the merge commit messages for counts. LibreOffice is not a supported host
  and this is not Excel evidence; the Excel run above covers the decay cases.

### Known limitations

- The decay model is a draft under review (#36). Nothing yet builds its
  aggregate series from an accepted import; the caller supplies the series.
  The rate pass-through and stable-amount models are not built.
- Decay choices not fixed by the contract await my decision in #36: the
  treatment of censored disappearances (`W05`) in the aggregate series, the
  break-date convention, the median path, the diagnostic settings and the
  backtest horizons 1 to 12.
- Excel evidence covers Windows Excel 64-bit only; no 32-bit host has run the
  session. The LibreOffice proxy runs are not Excel evidence.
- No automated check compiles VBA, runs Excel or validates a model; passing CI
  is not evidence of correct IRRBB calculations.
- The methodology is a roadmap, not a validated specification. Of its
  regulatory references, only `REG-1` and `REG-3` are verified.

---

[Unreleased]: https://github.com/danielep71/K-IRRBB-NMDs/compare/main...release/v0.3.0
[0.2.0]: https://github.com/danielep71/K-IRRBB-NMDs/releases/tag/v0.2.0

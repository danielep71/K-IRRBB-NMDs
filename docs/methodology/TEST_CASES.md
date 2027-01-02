<div align="center">

# 🧮 Numerical Test Cases

### Registered reference cases for every model, with independent provenance and tolerances

[![Status](https://img.shields.io/badge/Cases-23_built%2C_14_registered-d97706?style=flat-square)](#register)
[![Rule](https://img.shields.io/badge/Rule-no_self--validation-6f42c1?style=flat-square)](#provenance)

</div>

---

This register is authoritative for **which numerical cases test each model, where
their expected values come from, and how closely the toolkit must match them**.
The models are specified in [`MODEL_CONTRACTS.md`](MODEL_CONTRACTS.md); the
evidence protocol is in [`VALIDATION_PLAN.md`](VALIDATION_PLAN.md).

> [!NOTE]
> The rate and stable-amount cases below are **registered, not built**; the
> decay cases are *Built (VBA)*, pending review in #36. The data contract cases
> are *built*: their fixtures and expected files exist and are checked on every
> run of `python tools/check.py`. Cases marked *Built (VBA)* have a VBA
> implementation run by `TEST_Harness.RunTests` in Excel. The literal
> expectations of the core, workbook, data and hash cases are checked without
> Excel by `tools/test_vba_harness.py`, which does not read those of
> `DATA-IMPORT-01`, `DATA-RECON-01` or `DEC-ERR-01`; the decay expectations
> are generated into `tests/modules/TEST_DecayData.bas` and checked against
> their expected files by the same tool. The built cases passed in Windows
> Excel 64-bit on `ad04106` (`v0.2.0`). A case moves to *built* when its fixture and
> expected file are committed with their provenance; the harness registry in
> `tests/modules/TEST_Harness.bas` lists every ID here, in this order.

<a id="provenance"></a>

## 🔎 Provenance rules

- Expected values are produced **outside the toolkit**: by hand, from a
  published worked example, or by an independent package run offline
  ([runtime dependencies](../../INSTALLATION.md#runtime-dependencies)).
- Each expected file records the producing tool and its version, the script or
  steps used, the date, and the person who produced it. A script that produces
  reference values is committed next to the expected file.
- Fixtures are synthetic. A fixture generated from a known process records the
  process, its parameters and its seed.
- An expected value is never copied from toolkit output. If the toolkit and the
  reference disagree, the disagreement is investigated, not the reference
  edited.

<a id="tolerances"></a>

## 📏 Tolerances

| Kind | Rule |
| --- | --- |
| `exact` | Identical after the stated rounding; used for counts, codes and hand-constructed identities |
| `abs ε` | $\lvert x - x_{ref} \rvert \le \varepsilon$ |
| `rel ε` | $\lvert x - x_{ref} \rvert \le \varepsilon \cdot \max(1, \lvert x_{ref} \rvert)$ |

Tolerances reflect numerical method differences only (for example QR versus
normal equations, or iteration stopping rules), never sampling error. A test of
whether an estimator recovers a known data-generating process is a separate,
statistical check, not a tolerance test.

<a id="register"></a>

## 📋 Register

### Harness

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `HARN-OUT-01` | Case outcome rules (`NOT RUN`, `ERROR`, `FAIL` with no assertion, `PASS` only when every assertion passes), the `abs`, `rel` and `exact` tolerance kinds, and the cut of a table at its named area | Rules on this page; expectations re-derived by [`test_vba_harness.py`](../../tools/test_vba_harness.py) | `exact` | Built (VBA) |

### Workbook

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `WB-LAYOUT-01` | Sheet order, names and CodeNames; every workbook-level defined name refers to its address; no other workbook-level names (the sheet-level print titles and areas are not counted) | [`WORKBOOK_CONTRACT.md`](../WORKBOOK_CONTRACT.md); literals checked against [`build_template.py`](../../tools/workbook/build_template.py) by [`test_vba_harness.py`](../../tools/test_vba_harness.py) | `exact` | Built (VBA) |

### Data contract

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `DATA-VALID-01` | Totals per date, segment and currency; warnings `W01`–`W05`; the market-rate fixture is accepted | Hand computation, [`accounts_summary.json`](../../tests/expected/data_contract/accounts_summary.json); in VBA through the generated `TEST_Fixtures` module | `abs 0.005` balances; `exact` counts and codes | Built (Python, VBA) |
| `DATA-INVALID-01` | First error per line, `E02`–`E11`; in VBA also `E01` (header, field count), cross-row precedence, case-sensitive keys, market-rate rules and `E12` for a dropped month end | Hand construction, [`accounts_invalid_findings.json`](../../tests/expected/data_contract/accounts_invalid_findings.json); VBA literals re-derived by [`test_vba_harness.py`](../../tools/test_vba_harness.py) | `exact` | Built (Python, VBA) |
| `DATA-PIT-01` | Transition outcome per account month (observed, verified closure, gap, censored, end of sample), `W05` censoring, `close_date` visible at each origin, per-period lineage (outcomes, censored last balances and masked close dates per month end, segment and currency) | Hand assignment, [`availability_outcomes.json`](../../tests/expected/data_contract/availability_outcomes.json) | `abs 0.005` censored balances; `exact` otherwise | Built (Python, VBA) |
| `DATA-PIT-02` | Leakage: altering, adding or removing information learned after an origin leaves every predictor at that origin unchanged; a missing month end gives `E12` | Property test on both panels at every origin, with an unmasked negative control | `exact` | Built (Python, VBA) |
| `DATA-IMPORT-01` | Import from files to `DataSummary`: LF and CRLF files, a file longer than one read chunk, a non-ASCII byte and an empty file (`E01`), a rejected panel (findings listed, earlier totals and outcomes withdrawn, none written), refused settings (no attestation, missing file, no segment selected, unknown rate series, no commit stamp, a window date with a time of day), the per-period lineage of an accepted panel | `accounts_summary.json`, `accounts_invalid_findings.json` and `availability_outcomes.json` through `TEST_Fixtures`; the long file is constructed with a known total | `abs 0.005` balances; `exact` otherwise | Built (VBA) |
| `DATA-RECON-01` | Reconciliation against a control-totals file: a matching file and one within the 0.005 tolerance accepted; a count difference, a balance difference beyond the tolerance (above and below), EUR and USD added together, keys with no import total (a missing segment month, a month after the window, an absent currency) rejected with `E13`; format rules of the file (`E01`–`E07`, `E09`), a control balance at the 1E+11 limit included; no reconciliation of a rejected panel; no file gives `none` in the lineage; the file's name, size, rows and SHA-256 in the lineage | Hand assignment, [`control_totals_findings.json`](../../tests/expected/data_contract/control_totals_findings.json), from the totals of `accounts_summary.json`; in VBA through `TEST_Fixtures` | `exact` (findings carry the 0.005 balance tolerance) | Built (Python, VBA) |
| `DATA-SHA-01` | SHA-256 of the data fingerprint (`CORE_Sha256`): the published FIPS 180-2 examples (`abc`, the 448- and 896-bit messages; one million `a` is left out for run time), the empty message, the padding boundaries (55, 56, 63, 64, 65, 119, 120 bytes) and one message fed in pieces of 1, 7, 64 and 65 bytes | FIPS 180-2 examples; every digest re-derived with Python `hashlib` by [`test_vba_harness.py`](../../tools/test_vba_harness.py) | `exact` | Built (VBA) |
| `DATA-PARSE-01` | ISO dates (`CORE_ParseIsoDate`): missing versus invalid, calendar and leap-year validity, years 1900–9999, no time part; month ends (`CORE_IsMonthEnd`) | [File format](DATA_CONTRACT.md#file-format); expectations re-derived from the Python reading in [`test_data_contract.py`](../../tools/test_data_contract.py) | `exact` | Built (VBA) |
| `DATA-PARSE-02` | Balances (4 places, at most 300 integer digits) and rates (8 places, −0.05 to 0.25) (`CORE_ParseDecimal`, `CORE_ParseRate`): missing versus invalid, locale-like forms rejected | As `DATA-PARSE-01` | `rel 1e-15` balances; `exact` rates and codes | Built (VBA) |
| `DATA-CODES-01` | Segment codes and the currency allowlist reject every other value, including case and spacing variants | As `DATA-PARSE-01` | `exact` | Built (VBA) |

### Rate pass-through

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `RATE-OLS-01` | Long-run OLS coefficients, residuals, $R^2$ on a 60-month synthetic pair | Independent OLS routine (Python or R), offline | `rel 1e-9` | Registered |
| `RATE-ADF-01` | ADF statistic at a fixed lag order, levels and differences | Independent ADF routine, offline | `rel 1e-8` | Registered |
| `RATE-EG-01` | Residual cointegration statistic and its critical value | Independent routine; critical values from `ECO-3` | `rel 1e-8` statistic; `rel 1e-6` critical value | Registered |
| `RATE-ECM-01` | `ECM` and `DIFF` coefficients for fixed $p, q$ | Independent OLS on the same regressors, offline | `rel 1e-9` | Registered |
| `RATE-ASYM-01` | Split of $\Delta r^m$ into positive and negative parts | Hand construction | `exact` | Registered |
| `RATE-HAC-01` | HAC standard errors, Bartlett kernel, fixed lag | Independent HAC routine (`ECO-4`), offline | `rel 1e-8` | Registered |
| `RATE-CONS-01` | Candidates with $\beta > 1$ or $\lambda \ge 0$ are rejected, not clipped | Hand-constructed series | `exact` (rejection) | Registered |
| `RATE-SIM-01` | Three-step scenario recursion | Hand computation | `abs 1e-12` | Registered |

### Stable amount

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `STAB-CASH-01` | Transitions, survival and cash-out shares on the data-contract panel, including gap, closure, disappearance and migration | Hand computation from `accounts.csv` | `abs 1e-12` | Registered |
| `STAB-LOGIT-01` | Weighted fractional-logit coefficients and quasi-log-likelihood | Independent GLM routine (binomial family, logit link, frequency weights), offline | `rel 1e-6` | Registered |
| `STAB-ROBUST-01` | Robust covariance clustered by account | Independent routine, offline | `rel 1e-6` | Registered |
| `STAB-SEP-01` | A separated sample stops with an error and stores no parameters | Hand-constructed separated sample | `exact` (error) | Registered |
| `STAB-CONV-01` | Non-convergence within the iteration limit stops with an error | Hand-constructed sample | `exact` (error) | Registered |
| `STAB-LEAK-01` | No predictor at $t$ uses data dated after $t$ | Property test: altering later data leaves $x_{i,t}$ unchanged | `exact` | Registered |

### Decay

Expected files are in [`tests/expected/decay/`](../../tests/expected/decay/), produced by
[`make_expected.py`](../../tests/expected/decay/make_expected.py), which takes `DEC-CENS-01` from
[`censoring_case.py`](../../tests/expected/decay/censoring_case.py), from the fixtures in
[`tests/fixtures/decay/`](../../tests/fixtures/decay/); each file records its tool versions,
method, date and producer. I have not yet reviewed them (#36).

Two aids support that review. Neither produces an expected value:

- [`second_reading.py`](../../tests/expected/decay/second_reading.py) recomputes every value of these
  files from the contract, standard library only, with other algorithms and no shared code;
  [`test_decay_second_reading.py`](../../tools/test_decay_second_reading.py) requires agreement within
  each file's tolerance. `DEC-ERR-01` expects error numbers, has no expected file and is not read.
- [`DECAY_HAND_CASE.md`](DECAY_HAND_CASE.md) works `DEC-PROF-01` and `DEC-LIFE-01` step by step.

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `DEC-LOG-01` | Log changes, $\hat\mu$, $\hat\sigma$ with and without break dummies | Closed form of OLS with impulse dummies, evaluated by script on an 8-month hand-chosen series | `abs 1e-12` | Built (VBA) |
| `DEC-MPA-01` | $MPA(h)$ for $h = 0, \dots, 120$, and $z = \Phi^{-1}(1-c)$ | Independent closed-form calculation, offline (scipy `norm.ppf`) | `rel 1e-10` | Built (VBA) |
| `DEC-PROF-01` | Runoff, remainder, notional conservation, monotonicity | Direct evaluation of the contract formulas on a 6-month hand case | `abs 1e-8` currency units | Built (VBA) |
| `DEC-LIFE-01` | Mean life of the profile and of the core | Direct evaluation of the contract formulas on the same hand case | `abs 1e-9` months | Built (VBA) |
| `DEC-CAP-01` | Overlay: core-share scaling and cutoff reduction for the maturity cap | Direct implementation of the overlay rules with the `REG-1` Table 2 caps, three segments | `abs 1e-8` | Built (VBA) |
| `DEC-E2E-01` | Full fit with a break dummy on a 168-month generated series: parameters, profile, mean lives, Ljung–Box and Jarque–Bera diagnostics, empirical quantile, overlay and 12-horizon backtest | numpy `lstsq`; scipy `norm.ppf`, `chi2.sf`, `jarque_bera`, `skew`, `kurtosis`; numpy `quantile` (type 7) | `rel 1e-9` | Built (VBA) |
| `DEC-ERR-01` | Rejected input raises the documented error: sample below 36 changes, unknown segment, currency outside the run allowlist or not upper case, confidence, cutoff, break outside the window or given as text, zero balance, non-month-end date, gap, non-monotone overlay path, zero balance at a backtest forecast origin | Hand construction | `exact` (error number) | Built (VBA) |
| `DEC-CENS-01` | Censoring sensitivity ([decision 11](MODEL_CONTRACTS.md#decisions)): $\hat\mu$, $\hat\sigma$, MPA, non-core share and mean lives from $g^{\text{adj}}_t = \ln B_t - \ln(B_{t-1} - W_{t-1})$ on the `DEC-E2E-01` series with censored last balances at seven month ends, one feeding the break and one at the origin, which must not enter; zero censored balances reproduce the fit exactly; a censored balance at the break moves only the break coefficient; a negative balance, one not below $B_t$ or a misaligned series is rejected | Contract formula evaluated by [`censoring_case.py`](../../tests/expected/decay/censoring_case.py), standard library only (`math.fsum`, closed-form OLS with an impulse dummy, `statistics.NormalDist`) | `rel 1e-9`; properties `exact` and `rel 1e-12` | Built (VBA) |

### Common

| ID | Checks | Reference | Tolerance | Status |
| --- | --- | --- | --- | --- |
| `OOS-FREEZE-01` | Coefficients unchanged across forecast origins in the test window | Property test | `exact` | Built (VBA) for decay; rate and stable registered |
| `OOS-LEAK-01` | A forecast from origin $t$ is unchanged when data after $t$ are altered | Property test | `exact` | Built (VBA) for decay; rate and stable registered |
| `OOS-SCORE-01` | Bias, MAE, RMSE and exceedance rate on a small hand case | Decay exceedance rate: a 7-month hand case whose (origin, horizon) pairs are counted by [`make_expected.py`](../../tests/expected/decay/make_expected.py) into [`OOS-SCORE-01.json`](../../tests/expected/decay/OOS-SCORE-01.json). The case scores a given frozen fit vector, so $z = -2.0$ is an independent input, not $\Phi^{-1}(1 - c)$; `confidence` (0.99) sets only the stated tail $1 - c$, which the case does not assert. Bias, MAE, RMSE: hand computation | `abs 1e-12` | Built (VBA) for the exceedance rate; bias, MAE, RMSE registered |

## ➕ Adding a case

1. Register the ID, what it checks, its reference and tolerance here.
2. Commit the synthetic fixture under `tests/fixtures/` and the expected file
   under `tests/expected/`, with the provenance fields above.
3. Mark the case *built* in the same pull request.

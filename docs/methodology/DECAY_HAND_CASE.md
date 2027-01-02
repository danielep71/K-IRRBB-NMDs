<div align="center">

# ✍️ Decay Hand-Worked Case

### One decay profile worked step by step, to be checked with a calculator

[![Cases](https://img.shields.io/badge/Cases-DEC--PROF--01_%C2%B7_DEC--LIFE--01-217346?style=flat-square)](TEST_CASES.md#register)
[![Status](https://img.shields.io/badge/Status-awaiting_my_review-d97706?style=flat-square)](https://github.com/danielep71/K-IRRBB-NMDs/issues/36)

</div>

---

This page works `DEC-PROF-01` and `DEC-LIFE-01`, which share the same inputs,
from the formulas of [`MODEL_CONTRACTS.md`](MODEL_CONTRACTS.md#decay-model) to
every expected value. Each step uses only the numbers printed in the steps
before it, so a calculator with $e^x$ and a square root is enough.

> [!NOTE]
> I have not yet reviewed this page ([#36](https://github.com/danielep71/K-IRRBB-NMDs/issues/36)).
> It covers the profile, the non-core share and the mean lives for given
> parameters. It does not cover the estimation of $\hat\mu$ and $\hat\sigma$
> (`DEC-LOG-01`), $z = \Phi^{-1}(1-c)$ (`DEC-MPA-01`) or the regulatory overlay
> (`DEC-CAP-01`).

## 1. Inputs

| Symbol | Meaning | Value |
| --- | --- | ---: |
| $B_{t_0}$ | Balance at the origin | 1000 |
| $\mu^{*}$ | Prudential drift, per month | −0.01 |
| $\hat\sigma$ | Volatility of the log changes, per month | 0.02 |
| $z$ | Quantile, given here as a round number | −2 |
| $H$ | Cutoff, in months | 6 |

The sixth month is the cutoff only to keep the case short; a run uses 120.

## 2. Exponent

The contract's profile is $MPA(h) = B_{t_0} \exp(\mu^{*} h + z\,\hat\sigma\sqrt{h})$.
Here $z\,\hat\sigma = -2 \times 0.02 = -0.04$, so the exponent is

$$x_h = -0.01\,h - 0.04\sqrt{h}$$

| $h$ | $\sqrt{h}$ | $-0.01\,h$ | $-0.04\sqrt{h}$ | $x_h$ |
| ---: | ---: | ---: | ---: | ---: |
| 0 | 0.000000000000 | 0.00 | 0.000000000000 | 0.000000000000 |
| 1 | 1.000000000000 | −0.01 | −0.040000000000 | −0.050000000000 |
| 2 | 1.414213562373 | −0.02 | −0.056568542495 | −0.076568542495 |
| 3 | 1.732050807569 | −0.03 | −0.069282032303 | −0.099282032303 |
| 4 | 2.000000000000 | −0.04 | −0.080000000000 | −0.120000000000 |
| 5 | 2.236067977500 | −0.05 | −0.089442719100 | −0.139442719100 |
| 6 | 2.449489742783 | −0.06 | −0.097979589711 | −0.157979589711 |

Months 1 and 4 have whole square roots, so their exponents are exact.

## 3. Minimum probable amount

$MPA(h) = 1000\, e^{x_h}$. Month 1 can be done without the $e^x$ key, from the
series $e^{x} = 1 + x + x^2/2! + x^3/3! + \dots$ at $x = -0.05$:

| Term | Value | Running sum |
| --- | ---: | ---: |
| $1$ | 1.000000000000 | 1.000000000000 |
| $x$ | −0.050000000000 | 0.950000000000 |
| $x^2/2$ | 0.001250000000 | 0.951250000000 |
| $x^3/6$ | −0.000020833333 | 0.951229166667 |
| $x^4/24$ | 0.000000260417 | 0.951229427083 |
| $x^5/120$ | −0.000000002604 | 0.951229424479 |
| $x^6/720$ | 0.000000000022 | 0.951229424501 |

The next term is below $10^{-12}$, so $MPA(1) = 951.2294245$ to seven decimals.
The $e^x$ key gives the other months, and three more decimals for this one.

## 4. Runoff and remainder

$o_h = MPA(h-1) - MPA(h)$, from the rounded amounts in the table; the last
column is used in step 6.

| $h$ | $MPA(h)$ | $o_h$ | $h\,o_h$ |
| ---: | ---: | ---: | ---: |
| 0 | 1000.0000000000 | | |
| 1 | 951.2294245007 | 48.7705754993 | 48.7705754993 |
| 2 | 926.2894219249 | 24.9400025758 | 49.8800051516 |
| 3 | 905.4872953409 | 20.8021265840 | 62.4063797520 |
| 4 | 886.9204367172 | 18.5668586237 | 74.2674344948 |
| 5 | 869.8428471586 | 17.0775895586 | 85.3879477930 |
| 6 | 853.8672094669 | 15.9756376917 | 95.8538261502 |
| **Sum** | | **146.1327905331** | **416.5661688409** |

The remainder is $MPA(6) = 853.8672094669$, placed at month 6.

- **Notional conserved:** $146.1327905331 + 853.8672094669 = 1000$.
- **Non-increasing:** every $o_h$ is positive.

## 5. Core and non-core

- **Core:** $MPA(1) = 951.2294245007$.
- **Non-core share:** $1 - 951.2294245007 / 1000 = 0.0487705754993$.

## 6. Mean lives

The remainder counts six months: $6 \times 853.8672094669 = 5123.2032568014$.

**Whole profile:**

$$L = \frac{416.5661688409 + 5123.2032568014}{1000} = \frac{5539.7694256423}{1000} = 5.5397694256 \text{ months}$$

**Core**, the same sum from $h = 2$, divided by $MPA(1)$:

$$L_{core} = \frac{5539.7694256423 - 48.7705754993}{951.2294245007} = \frac{5490.9988501430}{951.2294245007} = 5.7725283814 \text{ months}$$

**Cross-check by another route.** Each unit of balance counts one month for
every month end at which it is still there, so the numerator of $L$ is also the
sum of the balances from month 0 to month 5:

$$1000 + 951.2294245007 + 926.2894219249 + 905.4872953409 + 886.9204367172 + 869.8428471586 = 5539.7694256423$$

## 7. Comparison with the expected files

| Quantity | This page | Expected file | Tolerance |
| --- | ---: | ---: | ---: |
| $MPA(1)$ | 951.2294245007 | 951.229424500714 | `abs 1e-8` |
| $MPA(6)$, remainder | 853.8672094669 | 853.8672094668646 | `abs 1e-8` |
| Runoffs plus remainder | 1000.0000000000 | 1000.0 | `abs 1e-8` |
| Non-core share | 0.0487705754993 | 0.048770575499285984 | `abs 1e-9` |
| Mean life | 5.5397694256 | 5.539769425642218 | `abs 1e-9` |
| Mean life of the core | 5.7725283814 | 5.772528381389248 | `abs 1e-9` |

The files are [`DEC-PROF-01.json`](../../tests/expected/decay/DEC-PROF-01.json)
and [`DEC-LIFE-01.json`](../../tests/expected/decay/DEC-LIFE-01.json).
[`test_decay_second_reading.py`](../../tools/test_decay_second_reading.py)
recomputes the tables of steps 2, 4 and 7 on every run of
`python tools/check.py`, so this page cannot drift from them.

## ✅ What I check in the review

- [ ] The formulas of steps 2, 4, 5 and 6 are those of the contract.
- [ ] The arithmetic of each step, with my own calculator.
- [ ] The comparison in step 7, against the two expected files.

---

**Rule of this page:** every number follows from the ones printed above it; none
comes from the toolkit.

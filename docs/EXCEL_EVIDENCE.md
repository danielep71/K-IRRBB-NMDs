<div align="center">

# 🪟 Excel Evidence

### What a real Excel run must record before anyone can rely on it

[![Execution](https://img.shields.io/badge/Execution-one_command-1d76db?style=flat-square)](#one-command-session)
[![Binding](https://img.shields.io/badge/Binding-exact_SHA-217346?style=flat-square)](#what-a-record-binds)
[![Hosts](https://img.shields.io/badge/Hosts-64--bit_target-6f42c1?style=flat-square)](../INSTALLATION.md#supported-hosts)

<br>

**One commit · One host · Observed values only · NOT_RUN is never a pass**

</div>

---

This document is authoritative for **the Excel evidence record: what a compile
and smoke run must capture, how it is bound to one commit, and which outcomes
count**. How to build the workbook is in
[`INSTALLATION.md`](../INSTALLATION.md#importing-vba-into-excel); which hosts
need evidence is in [supported hosts](../INSTALLATION.md#supported-hosts); when
evidence is required is in [`CONTRIBUTING.md`](../CONTRIBUTING.md#validation-and-evidence)
and [`RELEASING.md`](../RELEASING.md#release-invariants).

> [!IMPORTANT]
> `python tools/check.py` and CI never compile VBA or run Excel. Only a record
> made by a person running Excel, bound to an exact commit, is Excel evidence.
> A passing record exists for `ad04106`, the `v0.2.0` release (2026-12-10), Windows Excel 64-bit.
> [`tools/Certify-IRRBB.ps1`](../tools/Certify-IRRBB.ps1) runs every stage
> below in one command and writes the record;
> [`tools/check_excel_evidence.py`](../tools/check_excel_evidence.py) validates
> it offline. A record made by hand is checked by review against this document.

<a id="outcomes"></a>

## 🚦 Outcomes

Every stage of a record has exactly one outcome.

| Outcome | Meaning | Counts as a pass? |
| --- | --- | :---: |
| `PASS` | The stage ran on the stated host and met every expectation | ✅ |
| `FAIL` | The stage ran and at least one expectation was not met | ❌ |
| `NOT_RUN` | The stage was not executed, with the reason stated | ❌ |
| `UNAVAILABLE` | No suitable host was available, with the reason stated | ❌ |

A skipped, interrupted or cleanup-failed run is not a pass. A later passing
run never replaces an earlier failing one in the record; both are kept.

<a id="what-a-record-binds"></a>

## 🔗 What a record binds

| Item | Recorded |
| --- | --- |
| Candidate | Full 40-character commit SHA; the checkout was clean |
| Sources | Every imported component and the workbook template, all from that one commit |
| Host | Excel version and build, Office bitness, Windows edition, version and architecture |
| References | The entries in **Tools → References**, which must be exactly the [four defaults](../INSTALLATION.md#vba-references) |
| Security context | Macro setting and *Trust access to the VBA project object model*, as found and **not changed**, except Trust access enabled for stage 6 and turned off after it, when so recorded |
| Operator and time | Who ran it, start and finish time with UTC offset |
| Outcomes | One outcome per stage below, with the copied output that supports it |

Any change to the source after the record invalidates it for the affected
components. Evidence is never carried from one commit to another.

<a id="one-command-session"></a>

## ⚡ One-command session

`tools/Certify-IRRBB.ps1` runs the [required stages](#required-stages) for the
checked-out commit in one run, on Windows desktop Excel. It needs Python 3.11
or later and *Trust access to the VBA project object model* already on: the
compile through the VBE, the synchronizer and the export need it for the whole
session, and the script never turns it on or off. Turn it on before the
session and off after it, if that is your practice; the record shows it as
found. Check out the candidate in a clean tree and double-click
`tools\Certify-IRRBB.cmd`, or run:

```powershell
git fetch origin
git switch --detach FULL_SHA
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\tools\Certify-IRRBB.ps1
```

The script refuses a working tree with changes. It creates the bundle folder
`irrbb-evidence-SHORTSHA` next to the checkout (`-BundleDir` names another; a
folder that is not empty is refused), starts `session.log` and records the host
and its security settings without changing them. Each stage writes its own log,
first line `CANDIDATE=` and the SHA:

| Log | What the script does and records |
| --- | --- |
| `template.log` | Opens the macro-free template read-only and checks:<br>• no repair;<br>• its sheets, CodeNames, defined names and title font;<br>• every validated cell refuses an invalid value and accepts a valid one;<br>• the appearance as Excel shows it: tab colors, the brand strip in `A1`, the title in `A2` (text, fill and font color) and the `Yes`/`No` dropdowns (in-cell list and its values, which Excel joins with the list separator of the Windows locale, recorded with them);<br>• the print titles and print areas;<br>• the page setup (orientation, paper, fit to page) that Excel writes when it saves a copy of the template into the bundle (`template-copy.xlsx`).<br>Each is compared with the template at the candidate. Nothing is printed, exported or previewed, and no print object is read, so Excel never waits on a printer. How a printed page looks stays a judgement no log records |
| `build.log` | Builds `IRRBB_Dev.xlsm` in the bundle with the [development builder](../INSTALLATION.md#development-workbook) (stage 1) |
| `harness.log` | Opens it in a visible Excel with its macros enabled for that Excel session only, compiles it (stage 2) and runs the harness (stage 3) |
| `failure.log` | The four runs of [stage 4](#4-failure-path) |
| `import.log` | **Import data** with the synthetic fixtures: accepted; control totals that match and that differ; a window date and an attestation pasted past the validation; an account file that another process holds open for writing, which must be refused with error 70; a rerun. Each later result must withdraw the earlier one |
| `buttons.log` | Every button of the development workbook, by sheet, label and the macro it runs, compared with the builder at the candidate, and each macro found as a procedure of a standard module. It then presses **Import data**, **Run tests** and **Run decay example** by running their macros as a click does: the import must be accepted, the tests must pass, and the decay example must end `COMPLETE - DECAY EXAMPLE RUN` with no primary or cleanup error and with its fit, overlay, backtest, censoring-sensitivity and profile values equal to the expected values of `DEC-E2E-01` and `DEC-CENS-01` within their tolerance (relative $10^{-9}$). For a candidate without the **Run decay example** button (before #36) only the first two are pressed. The file-choice buttons open a dialog, so only their wiring is checked |
| `timing.log` | Writes the large synthetic panel (about 47 MB) with [`make_large_panel.py`](../tools/devbuild/README.md) into the bundle and times its import through **Import data**: the import must be accepted and the lineage must record the file's size. The time is recorded, not judged against a target |
| `sync.log` | The template saved as `IRRBB_Sync.xlsm`, synchronized with `Sync-IRRBB-VBA.ps1 -Mode Development`, compiled and run through the harness |
| `roundtrip.log` | [Stage 6](#6-source-round-trip) on `IRRBB_Sync.xlsm` |
| `sync-failure.log` | The synchronizer run again while another Excel holds the workbook open: it must fail, and the workbook and the security settings must be unchanged |

Excel's calculation, events, screen updating and alerts are recorded before
and after every run. The development workbook is closed without saving
(stage 5). The script then writes `session.json` and runs
`tools/write_excel_evidence.py`, which judges every stage from the logs,
writes `host.json` and validates the bundle; the exit code is 0 only for
`PASS`. The two workbooks the script builds open with their macros enabled
for that Excel session only (`AutomationSecurity` low): the Trust Center
setting is recorded as found and not changed. Should the macros still not
run, the script asks the operator to click **Enable Content**. Otherwise the
operator leaves Excel alone until the run ends: a click in a sheet during a
run can change the state it records.

`host.json` binds the record: the candidate, the environment with
`trust_changes: false`, the SHA-256 of every source the workbook is built from
(the bytes stored in Git), of every log and of `session.json`, and each
stage's outcome with its reasons. The validator never runs Excel. It judges
the stages again from the logs and the repository at the candidate, with the
expected values read from that commit: the harness registry, the template
generator and the data-contract fixtures. It then compares everything with
`host.json`:

```sh
python tools/check_excel_evidence.py --bundle ../irrbb-evidence-SHORTSHA --candidate-sha FULL_SHA
```

A log changed after the record, a missing log, a stage that did not pass or a
record that names another commit is `RESULT=FAIL`. Only 64-bit Excel certifies
(see [Bitness](#bitness)): when every stage passes in a 32-bit or unidentified
Office, the result is `RESULT=BEST_EFFORT`, never `PASS`, and the exit code is
3 (1 for `FAIL`). Keep a failing bundle as it
is: a later passing run never replaces it. Attach the bundle's `host.json` and
the validator's output to the issue or pull request.

<a id="required-stages"></a>

## 🧪 Required stages

The validator (`tools/excel_evidence.py`) judges 13 stages, in this order. A
record is `PASS` only when every one passes; a stage it cannot read is `FAIL`.
The [one-command session](#one-command-session) runs all of them. The numbered
sections 1 to 6 below cover seven stages (section 1 covers both `build` and
`references`), which the [manual procedure](#procedure) also covers; the other
six stages are scripted only.

| Validator stage | Log | What passes | Section |
| --- | --- | --- | --- |
| `template` | `template.log` | The template opens without repair, with the contract's sheets, CodeNames, names, fonts, validation, appearance, print titles and areas, and page setup | [One-command session](#one-command-session) |
| `build` | `build.log` | The development workbook is built from the candidate | [1](#1-clean-build) |
| `references` | `session.json` | Only the four default references | [1](#1-clean-build) |
| `compile` | `session.json` | Debug → Compile VBAProject with no error | [2](#2-compile) |
| `smoke` | `harness.log` | One clean harness run with the registry's expected counts | [3](#3-smoke-run) |
| `failure_path` | `failure.log` | The four runs of the failure path | [4](#4-failure-path) |
| `import` | `import.log` | Every import scenario, each withdrawing the earlier result | [One-command session](#one-command-session) |
| `buttons` | `buttons.log` | Every button wired to a macro of the workbook; Import data, Run tests and Run decay example pressed, the example's results equal to their expected values | [One-command session](#one-command-session) |
| `timing` | `timing.log` | The large synthetic panel imported, with its time recorded | [One-command session](#one-command-session) |
| `cleanup` | `session.json` | The test workbook closed without saving | [5](#5-cleanup) |
| `synchronize` | `sync.log` | A workbook synchronized from the template compiles and passes the harness | [One-command session](#one-command-session) |
| `synchronize_failure` | `sync-failure.log` | The synchronizer fails on a workbook another Excel holds, changing nothing | [One-command session](#one-command-session) |
| `round_trip` | `roundtrip.log` | The source round trip | [6](#6-source-round-trip) |

### 1. Clean build

Build the workbook from the template at the candidate commit, outside the
checkout or in a location Git ignores (the development builder writes
`build/IRRBB_Dev.xlsm`), exactly as in
[Importing VBA into Excel](../INSTALLATION.md#importing-vba-into-excel).
Record the files imported, in order, and the reference list.

`PASS` requires: every component imported from the one commit, no extra or
missing component, and only the four default references.

### 2. Compile

Run **Debug → Compile VBAProject**.

`PASS` requires: compilation completes with no error dialog. Record the exact
error text and the highlighted component if it fails.

### 3. Smoke run

The smoke run shows that the built workbook works end to end on synthetic
data, not that the models are correct. It consists of:

1. opening the saved workbook afresh with macros enabled through the existing
   trust mechanism, or, in the [one-command session](#one-command-session),
   for that Excel session only;
2. running the harness entry point `TEST_Harness.RunTests` (the **Run tests**
   button on `Checks`) and copying its status block (`Checks!A3:B11`) and case
   table (from `Checks!A13`, one row per registered case: `A13:F49` for the 36
   cases at this commit) into the log; and
3. checking that `Calculation`, `EnableEvents`, `ScreenUpdating` and
   `DisplayAlerts` are the same after the run as before it.

`PASS` requires: the run completes, its own result line reports a pass with
the expected number of cases, and Excel state is restored.

### 4. Failure path

The harness must be able to show a failure, so that a passing smoke run is
known to be able to fail. Run, from the Immediate window, in this order:

1. `TEST_Harness.TEST_RunTestsWithInjectedFailures`: `PASS` requires status
   `COMPLETE - FAILURES`, `HARN-OUT-01` `FAIL` and `DATA-CODES-01` `ERROR`
   (both noted as injected), every other executed case `PASS`;
2. `TEST_Harness.RunTests`: `PASS` requires status
   `COMPLETE - ALL EXECUTED CASES PASSED` and no `FAIL` or `ERROR` row left;
3. `TEST_Harness.TEST_RunTestsWithWriteFault`: `PASS` requires status `FAILED`
   with both the primary and the cleanup error in `Checks!B10:B11` and empty
   result tables; and
4. `TEST_Harness.RunTests` again, to leave current results.

Excel state must be restored after each run, as in stage 3.

### 5. Cleanup

Close the test workbook without saving it into the checkout, and record that
it was closed. A built workbook is never committed.

### 6. Source round trip

Export the saved workbook with `tools/Export-IRRBB-VBA.ps1` into a new folder
and compare it with `python tools/compare_vba_export.py --export <folder>
--mode development --candidate-sha <sha> --workbook <workbook>`
([source round trip](../tools/README.md#source-round-trip)). Copy its output
into the log.

`PASS` requires `RESULT=PASS` with `binding=VERIFIED`: the workbook holds
exactly the components of its mode at the candidate commit. The export needs
*Trust access to the VBA project object model*; record whether it was already
enabled, and if it was enabled for this stage, that it was turned off again.

<a id="bitness"></a>

## 🖥️ Bitness

| Host | Stages required | When no host is available |
| --- | --- | --- |
| Windows, 64-bit | All 13 [required stages](#required-stages) | The candidate cannot be released; record `UNAVAILABLE` and stop |
| Windows, 32-bit (best effort) | All 13 in the one-command session; stages 1 and 2 by hand | Record `NOT_RUN` with the reason; the change may proceed |

A 32-bit run is never certification. The one-command session judges every
stage on any host: when all 13 pass in an Office that is not 64-bit, the
result is `RESULT=BEST_EFFORT`, never `PASS`. By hand, stages 1 and 2 on a
32-bit host are recorded as best-effort compile evidence. `Declare` statements stay `PtrSafe` with `LongPtr` where
required, so that both bitnesses keep compiling; `tools/check.py` checks the
conditional-compilation branches statically.

<a id="procedure"></a>

## 🧑‍💻 Procedure

When the script cannot be used, follow these steps by hand.

Execution is **manual**: a person runs Excel interactively. The procedure never
changes macro security or Trust Center settings, with one exception: stage 6
needs *Trust access to the VBA project object model*. If it is off, enable it
for stage 6 only, turn it off afterwards, and record both; a stage 6 `PASS` run
that way is valid.

1. Check out the candidate in a clean tree: `git switch --detach FULL_SHA`,
   then `git status`.
2. Create a record folder **outside** the checkout and start a plain-text
   `session.log` in UTF-8 with the SHA and the start time.
3. Record the host and security context without changing them (stage 6 apart,
   as above).
4. Run stages 1 to 6 below in order, copying each output into the log as it
   appears; the six scripted-only [required stages](#required-stages) are
   `NOT_RUN` by hand.
5. Write the outcome of every stage, with `NOT_RUN` or `UNAVAILABLE` and a
   reason where a stage was not executed.
6. Attach the log, or a summary that quotes its outcome lines, to the issue or
   pull request. Remove any path, user name or workbook content that is not
   needed.

Do not fill in a host, stage or result that was not observed.

## 🔐 Data in evidence

Evidence uses synthetic data only. Do not attach screenshots, workbooks or
logs that contain client data, internal paths beyond what is needed, or
proprietary content ([`SECURITY.md`](../SECURITY.md#data-and-secrets)).

## 📚 Related documents

- [`INSTALLATION.md`](../INSTALLATION.md) — supported hosts, references, build and import
- [`CONTRIBUTING.md`](../CONTRIBUTING.md#validation-and-evidence) — when evidence is required for a change
- [`RELEASING.md`](../RELEASING.md) — certification for a release
- [`methodology/VALIDATION_PLAN.md`](methodology/VALIDATION_PLAN.md) — numerical validation, separate from host evidence

---

**Evidence principle:** record what was observed on one host for one commit,
and call everything else by its name.

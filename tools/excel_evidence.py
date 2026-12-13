#!/usr/bin/env python3
"""Shared rules of the Excel evidence bundle written by tools/Certify-IRRBB.ps1.

A bundle is a folder outside the checkout holding the logs the script wrote,
session.json (what the script observed of the host) and host.json (the record
tools/write_excel_evidence.py writes). Every log is UTF-8 text of KEY=VALUE
lines, the first one CANDIDATE=<full SHA>. This module reads the expectations
from the repository at the candidate commit, never from the working tree, and
judges each stage of docs/EXCEL_EVIDENCE.md from the logs alone. It never runs
Excel: what it checks is that the record is complete, consistent and bound to
the candidate, not what a person did.
"""
from __future__ import annotations

import ast
import functools
import hashlib
import io
import json
import math
import re
import subprocess
import sys
import types
import zipfile
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from xml.etree import ElementTree

REPOSITORY = "danielep71/K-IRRBB-NMDs"
SCHEMA_VERSION = 1
SHA = re.compile(r"^[0-9a-f]{40}$")
LOGS = ("template.log", "build.log", "harness.log", "failure.log", "import.log", "buttons.log",
        "timing.log", "sync.log", "sync-failure.log", "roundtrip.log")
STAGES = ("template", "build", "references", "compile", "smoke", "failure_path", "import", "buttons",
          "timing", "cleanup", "synchronize", "synchronize_failure", "round_trip")
DEV_BUILDER = "tools/devbuild/build_dev_workbook.py"
# The buttons the session presses, in order, and the status each must leave. The
# file-choice buttons open a dialog, so only their wiring is checked. A candidate
# whose development workbook has no such button (Run decay example before #36) is
# not expected to press it.
PRESSES = ("Import data", "Run tests", "Run decay example")
# A button's macro must be in the workbook itself: its OnAction names no workbook, the
# file format's "this workbook" ([0]) or the development workbook the session builds.
DEV_WORKBOOK = "IRRBB_Dev.xlsm"
OWN_QUALIFIERS = ("", "[0]", DEV_WORKBOOK)
MAIN_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
REL_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
# A page setup as orientation|paperSize|fitToWidth|fitToHeight|fitToPage, with the
# values SpreadsheetML gives an attribute that is left out.
PAGE_DEFAULTS = ("default", "1", "1", "1", "0")
# Exit codes of the writer and the checker: only PASS is 0. Certify-IRRBB.ps1 reads them.
EXIT_CODES = {"PASS": 0, "FAIL": 1, "BEST_EFFORT": 3}
TEMPLATE = "src/workbook/IRRBB_Template.xlsx"
FIXTURES = "tests/fixtures/data_contract"
EXPECTED = "tests/expected/data_contract"
REFERENCES = (re.compile(r"^Visual Basic [Ff]or Applications$"),
              re.compile(r"^Microsoft Excel \d+\.\d+ Object Library$"),
              re.compile(r"^OLE Automation$"),
              re.compile(r"^Microsoft Office \d+\.\d+ Object Library$"))
COMPLETE = "COMPLETE - ALL EXECUTED CASES PASSED"
ACCEPTED = "COMPLETE - IMPORT ACCEPTED"
EXAMPLE_COMPLETE = "COMPLETE - DECAY EXAMPLE RUN"
PRESS_STATUS = {"Import data": ACCEPTED, "Run tests": COMPLETE, "Run decay example": EXAMPLE_COMPLETE}
# The decay example's outputs checked against the expected files of DEC-E2E-01 ("e2e")
# and DEC-CENS-01 ("cens"): (area, row, column, file, key). FIT, OVERLAY and SENSITIVITY
# are the one-column names DecayExample_Fit, _Overlay and _Sensitivity, 0-based;
# PROFILE is DecayExample_Profile by month h (row) and column.
DECAY_EXPECTED = "tests/expected/decay"
EXAMPLE_VALUES = (
    ("FIT", 0, 0, "e2e", "mu_hat"), ("FIT", 1, 0, "e2e", "mu_star"), ("FIT", 2, 0, "e2e", "sigma"),
    ("FIT", 3, 0, "e2e", "z"), ("FIT", 4, 0, "e2e", "n"), ("FIT", 6, 0, "e2e", "kappa"), ("FIT", 7, 0, "e2e", "b0"),
    ("FIT", 8, 0, "e2e", "mpa1"), ("FIT", 9, 0, "e2e", "noncore_share"), ("FIT", 10, 0, "e2e", "mean_life"),
    ("FIT", 11, 0, "e2e", "core_mean_life"), ("FIT", 12, 0, "e2e", "lb_p"), ("FIT", 13, 0, "e2e", "jb_p"),
    ("FIT", 14, 0, "e2e", "emp_q"),
    ("OVERLAY", 5, 0, "e2e", "ov_cutoff"), ("OVERLAY", 6, 0, "e2e", "ov_core_mean_life"),
    ("OVERLAY", 7, 0, "e2e", "bt_origins"), ("OVERLAY", 8, 0, "e2e", "bt_pairs"),
    ("OVERLAY", 9, 0, "e2e", "bt_exceed"), ("OVERLAY", 10, 0, "e2e", "bt_rate"),
    ("PROFILE", 12, 1, "e2e", "mpa12"), ("PROFILE", 120, 1, "e2e", "mpa120"), ("PROFILE", 0, 4, "e2e", "ov_overnight"),
    ("SENSITIVITY", 0, 0, "cens", "mu_hat"), ("SENSITIVITY", 2, 0, "cens", "sigma"), ("SENSITIVITY", 4, 0, "cens", "core"),
    ("SENSITIVITY", 5, 0, "cens", "noncore_share"), ("SENSITIVITY", 6, 0, "cens", "mean_life"),
    ("SENSITIVITY", 7, 0, "cens", "core_mean_life"), ("SENSITIVITY", 8, 0, "cens", "censored_total"),
    ("SENSITIVITY", 9, 0, "cens", "censored_months"), ("PROFILE", 120, 5, "cens", "mpa120"),
)
# DecayExample_Info rows B16:B21, 0-based.
EXAMPLE_PRIMARY, EXAMPLE_CLEANUP = 4, 5
FAILURE_RUNS = ("TEST_Harness.TEST_RunTestsWithInjectedFailures", "TEST_Harness.RunTests",
                "TEST_Harness.TEST_RunTestsWithWriteFault", "TEST_Harness.RunTests")
INJECTED = {"HARN-OUT-01": "FAIL", "DATA-CODES-01": "ERROR"}
WRITE_FAULT = "-2147220503"
SCENARIOS = ("accepted", "control-match", "control-differ", "pasted-window", "pasted-attestation", "locked-file",
             "rerun")
# A file another program holds open for writing is refused when it is opened.
LOCKED_ERROR = "Primary error 70:"
FAILED_BECAUSE = {"pasted-window": "data window", "pasted-attestation": "not attested"}
# Checks_Info rows B4:B11 and DataSummary_Info rows B4:B12, 0-based.
CHECKS_COMMIT, CHECKS_COUNTS, CHECKS_ASSERTIONS, CHECKS_PRIMARY, CHECKS_CLEANUP = 2, 4, 5, 6, 7
IMPORT_PRIMARY, IMPORT_CLEANUP = 7, 8


class EvidenceError(Exception):
    """A bundle or candidate that cannot be read at all."""


# ----------------------------------------------------------------------------
# The candidate commit
# ----------------------------------------------------------------------------
def blob(root: Path, sha: str, path: str) -> bytes:
    """The bytes of a file as stored in Git at the candidate commit (LF for text)."""
    completed = subprocess.run(["git", "-C", str(root), "cat-file", "blob", f"{sha}:{path}"],
                               stdout=subprocess.PIPE, stderr=subprocess.PIPE, check=False)
    if completed.returncode:
        raise EvidenceError(f"{path} is not in commit {sha}")
    return completed.stdout


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


@dataclass
class Expected:
    """What a passing bundle shows for one candidate, read from that commit."""
    registry: list[tuple[str, bool]]
    sheets: list[tuple[str, str]]
    names: dict[str, str]
    validated: list[str]
    totals: int
    differ_errors: list[tuple[int, str]]
    control_sha: str
    sources: dict[str, str] = field(default_factory=dict)
    tabs: dict[str, str] = field(default_factory=dict)
    strips: dict[str, str] = field(default_factory=dict)
    dropdowns: dict[str, str] = field(default_factory=dict)
    pages: dict[str, str] = field(default_factory=dict)
    prints: dict[str, str] = field(default_factory=dict)
    buttons: dict[str, list[tuple[str, str]]] = field(default_factory=dict)
    # The "expected" blocks and tolerance of DEC-E2E-01 and DEC-CENS-01, when the
    # candidate has the decay example button.
    decay: dict[str, dict[str, float]] = field(default_factory=dict)
    decay_eps: float = 0.0

    @property
    def counts_line(self) -> str:
        built = sum(1 for _, b in self.registry if b)
        return (f"{built} PASS, 0 FAIL, 0 ERROR, {len(self.registry) - built} NOT RUN "
                f"(of {len(self.registry)} registered)")


def _template_module(root: Path, sha: str) -> types.ModuleType:
    """tools/workbook/build_template.py as committed at the candidate, for its SHEETS, NAMES
    and VALIDATIONS; its dataclasses need the module registered while it loads."""
    name = f"_candidate_build_template_{sha}"
    module = types.ModuleType(name)
    module.__dict__["__file__"] = str(root / "tools" / "workbook" / "build_template.py")
    sys.modules[name] = module
    try:
        exec(compile(blob(root, sha, "tools/workbook/build_template.py"), "build_template.py", "exec"),
             module.__dict__)
    finally:
        del sys.modules[name]
    return module


def page_layout(raw: list[str]) -> str:
    """orientation|paperSize|fitToWidth|fitToHeight|fitToPage, defaults filled in."""
    filled = [value or default for value, default in zip(raw, PAGE_DEFAULTS, strict=True)]
    filled[4] = {"true": "1", "false": "0"}.get(filled[4].lower(), filled[4])
    return "|".join(filled)


def reference(text: str) -> str:
    """A defined name's reference without its = sign or quotes around sheet names."""
    return text.lstrip("=").replace("'", "")


def package_layout(xlsx: bytes) -> tuple[dict[str, str], dict[str, str]]:
    """Each sheet's page setup and print titles and areas, as saved in a workbook package."""
    with zipfile.ZipFile(io.BytesIO(xlsx)) as package:
        book = ElementTree.fromstring(package.read("xl/workbook.xml"))
        targets = {r.get("Id"): r.get("Target", "")
                   for r in ElementTree.fromstring(package.read("xl/_rels/workbook.xml.rels"))}
        sheets = [(s.get("name", ""), targets[s.get(REL_ID)]) for s in book.iter(f"{MAIN_NS}sheet")]
        pages = {}
        for name, target in sheets:
            part = target[1:] if target.startswith("/") else "xl/" + target
            xml = ElementTree.fromstring(package.read(part))
            setup = xml.find(f"{MAIN_NS}pageSetup")
            fit = xml.find(f"{MAIN_NS}sheetPr/{MAIN_NS}pageSetUpPr")
            raw = [setup.get(key, "") if setup is not None else "" for key in
                   ("orientation", "paperSize", "fitToWidth", "fitToHeight")]
            pages[name] = page_layout(raw + [fit.get("fitToPage", "") if fit is not None else ""])
    prints = {}
    for defined in book.iter(f"{MAIN_NS}definedName"):
        kind, local = defined.get("name", ""), defined.get("localSheetId")
        if kind in ("_xlnm.Print_Titles", "_xlnm.Print_Area") and local is not None:
            prints[f"{sheets[int(local)][0]}!{kind[6:]}"] = reference(defined.text or "")
    return pages, prints


def _style_colors(template: types.ModuleType, style: int) -> tuple[str, str]:
    """The fill and font colours (RRGGBB) of one of the template's cell styles."""
    xf = template._XFS[style]
    font, fill = (int(re.search(rf'{key}="(\d+)"', xf).group(1))  # type: ignore[union-attr]
                  for key in ("fontId", "fillId"))
    color = re.search(r'<color rgb="FF([0-9A-Fa-f]{6})"/>', template._FONTS[font])
    return (template._FILLS[fill - 2] if fill >= 2 else "FFFFFF").upper(), (color.group(1) if color else "000000").upper()


def _cells(area: str) -> list[str]:
    """The cells of a rectangular reference such as C6:C8."""
    first, _, last = area.partition(":")
    (c1, r1), (c2, r2) = (re.match(r"([A-Z]+)(\d+)", ref).groups() for ref in (first, last or first))  # type: ignore[union-attr]
    columns = [chr(c) for c in range(ord(c1), ord(c2) + 1)] if len(c1) == len(c2) == 1 else [c1]
    return [f"{c}{r}" for r in range(int(r1), int(r2) + 1) for c in columns]


def _buttons(root: Path, sha: str) -> dict[str, list[tuple[str, str]]]:
    """BUTTONS of the development-workbook builder at the candidate: sheet -> (label, macro)."""
    tree = ast.parse(blob(root, sha, DEV_BUILDER))
    for node in tree.body:
        if isinstance(node, ast.Assign) and any(isinstance(t, ast.Name) and t.id == "BUTTONS" for t in node.targets) \
                and isinstance(node.value, ast.Dict):
            out = {}
            for key, value in zip(node.value.keys, node.value.values, strict=True):
                assert isinstance(key, ast.Constant) and isinstance(value, ast.List)
                rows = [item.elts for item in value.elts if isinstance(item, ast.Tuple)]
                out[str(key.value)] = sorted((str(ast.literal_eval(r[0])), str(ast.literal_eval(r[1]))) for r in rows)
            return out
    raise EvidenceError(f"BUTTONS could not be read from {DEV_BUILDER}")


@functools.lru_cache(maxsize=8)
def expected(root: Path, sha: str) -> Expected:
    harness = blob(root, sha, "tests/modules/TEST_Harness.bas").decode("cp1252")
    registry = [(case, built == "True") for case, built in
                re.findall(r'^\s*c\.Add Array\("([A-Z0-9-]+)", (True|False),', harness, re.MULTILINE)]
    if not registry:
        raise EvidenceError("the harness registry could not be read")
    template = _template_module(root, sha)
    sheets = [(s.name, s.code_name) for s in template.SHEETS]
    names = {name: f"={sheet}!{ref}" for name, (sheet, ref) in template.NAMES.items()}
    validated = [f"{sheet}!{cells.split(':')[0]}" for sheet, cells, *_ in template.VALIDATIONS]
    summary = json.loads(blob(root, sha, f"{EXPECTED}/accounts_summary.json"))
    findings = json.loads(blob(root, sha, f"{EXPECTED}/control_totals_findings.json"))
    differ = next(c for c in findings["cases"] if c["fixture"].endswith("control_totals_balance.csv"))
    projects = json.loads(blob(root, sha, "tools/vba-projects.json"))
    paths = list(projects["document_modules"]) + list(projects["configurations"]["development"]["modules"])
    sources = {path: sha256(blob(root, sha, path)) for path in sorted(paths + [TEMPLATE])}
    strips = {}
    for s in template.SHEETS:
        for ref in ("A1", "A2"):
            text, style = s.cells[ref]
            fill, font = _style_colors(template, style)
            strips[f"{s.name}!{ref}"] = f"{text}|{fill}|{font}"
    dropdowns = {f"{sheet}!{cell}": f"True|{rule}" for sheet, area, kind, rule, *_ in template.VALIDATIONS
                 if kind == "list" for cell in _cells(area)}
    pages, prints = package_layout(blob(root, sha, TEMPLATE))
    buttons = _buttons(root, sha)
    decay: dict[str, dict[str, float]] = {}
    eps = 0.0
    if any(label == "Run decay example" for rows in buttons.values() for label, _ in rows):
        for source, case in (("e2e", "DEC-E2E-01"), ("cens", "DEC-CENS-01")):
            data = json.loads(blob(root, sha, f"{DECAY_EXPECTED}/{case}.json"))
            if data["tolerance"]["kind"] != "rel":
                raise EvidenceError(f"{case} has no relative tolerance")
            decay[source] = data["expected"]
            eps = max(eps, float(data["tolerance"]["eps"]))
    return Expected(registry=registry, sheets=sheets, names=names, validated=validated,
                    totals=len(summary["totals"]),
                    differ_errors=[(e["line"], e["code"]) for e in differ["errors"]],
                    control_sha=sha256(blob(root, sha, f"{FIXTURES}/control_totals.csv")),
                    sources=sources, tabs={s.name: s.tab_color.upper() for s in template.SHEETS},
                    strips=strips, dropdowns=dropdowns, pages=pages, prints=prints,
                    buttons=buttons, decay=decay, decay_eps=eps)


# ----------------------------------------------------------------------------
# Logs
# ----------------------------------------------------------------------------
Lines = list[tuple[str, str]]


def read_log(bundle: Path, name: str, sha: str) -> Lines:
    """The KEY=VALUE lines of a log after its CANDIDATE= line, which must name sha."""
    path = bundle / name
    if not path.is_file():
        raise EvidenceError(f"{name} is missing")
    lines: Lines = []
    for raw in path.read_text(encoding="utf-8-sig").splitlines():
        if raw.strip():
            key, _, value = raw.partition("=")
            lines.append((key.strip(), value))
    if not lines or lines[0] != ("CANDIDATE", sha):
        raise EvidenceError(f"{name} does not start with CANDIDATE={sha}")
    return lines[1:]


def blocks(lines: Lines, key: str) -> list[Lines]:
    """The lines split at each `key` line; each block starts with that line."""
    out: list[Lines] = []
    for item in lines:
        if item[0] == key:
            out.append([item])
        elif out:
            out[-1].append(item)
    return out


def pairs(items: list[str]) -> dict[str, str]:
    """name|value entries as a dict."""
    out: dict[str, str] = {}
    for item in items:
        name, sep, value = item.partition("|")
        if sep:
            out[name] = value
    return out


def values(lines: Lines, key: str) -> list[str]:
    return [value for k, value in lines if k == key]


def one(lines: Lines, key: str) -> str | None:
    found = values(lines, key)
    return found[0] if len(found) == 1 else None


# ----------------------------------------------------------------------------
# Stage judgements: each returns the reasons a stage fails, empty for a pass
# ----------------------------------------------------------------------------
def _state(block: Lines) -> list[str]:
    before, after = one(block, "STATE_BEFORE"), one(block, "STATE_AFTER")
    if before is None or after is None:
        return ["Excel state before and after the run is not recorded"]
    return [] if before == after else [f"Excel state changed: {before} -> {after}"]


def _cases(block: Lines, exp: Expected, injected: dict[str, str] | None = None) -> list[str]:
    rows = [value.split("|") for value in values(block, "CASE")]
    if [r[0] for r in rows] != [case for case, _ in exp.registry]:
        return ["the case table does not list the registry in order"]
    reasons = []
    for row, (case, built) in zip(rows, exp.registry, strict=True):
        if len(row) < 5:
            reasons.append(f"{case}: incomplete row")
            continue
        outcome, asserts, passed, failed = row[1], row[2], row[3], row[4]
        want = (injected or {}).get(case, "PASS" if built else "NOT RUN")
        if outcome != want:
            reasons.append(f"{case}: {outcome}, expected {want}")
        elif want == "PASS" and not (asserts.isdigit() and int(asserts) > 0 and asserts == passed
                                     and failed == "0"):
            reasons.append(f"{case}: PASS with assertions {asserts}, passed {passed}, failed {failed}")
    return reasons


def _clean_run(block: Lines, exp: Expected, sha: str) -> list[str]:
    reasons = _state(block) + _cases(block, exp)
    info = values(block, "INFO")
    if one(block, "STATUS") != COMPLETE:
        reasons.append(f"status {one(block, 'STATUS')!r}, expected {COMPLETE!r}")
    if len(info) != 8:
        return reasons + ["Checks_Info is not recorded in full"]
    if info[CHECKS_COMMIT] != sha:
        reasons.append(f"the workbook names source commit {info[CHECKS_COMMIT]!r}")
    if info[CHECKS_COUNTS] != exp.counts_line:
        reasons.append(f"counts {info[CHECKS_COUNTS]!r}, expected {exp.counts_line!r}")
    total = sum(int(r.split("|")[2]) for r in values(block, "CASE") if r.split("|")[2].isdigit())
    if info[CHECKS_ASSERTIONS] != f"{total} of {total} assertions passed" or total == 0:
        reasons.append(f"assertions {info[CHECKS_ASSERTIONS]!r} for {total} recorded")
    if info[CHECKS_PRIMARY] or info[CHECKS_CLEANUP]:
        reasons.append("an error is reported in Checks!B10:B11")
    return reasons + [f"run error: {e}" for e in values(block, "ERROR")]


def judge_template(lines: Lines, exp: Expected) -> list[str]:
    reasons = []
    if one(lines, "OPENED") != "True":
        return ["the template did not open: " + "; ".join(values(lines, "ERROR"))]
    caption = one(lines, "CAPTION") or ""
    if "repair" in caption.lower():
        reasons.append(f"Excel repaired the template: {caption}")
    if [tuple(v.split("|", 1)) for v in values(lines, "SHEET")] != exp.sheets:
        reasons.append("sheets or CodeNames differ from the workbook contract")
    names = pairs(values(lines, "NAME"))
    if names != exp.names:
        differing = sorted(set(names) ^ set(exp.names) | {n for n in names if names[n] != exp.names.get(n)})
        reasons.append("defined names differ from the workbook contract: " + ", ".join(differing[:5]))
    probes = [v.split("|") for v in values(lines, "VALIDATION")]
    for cell in exp.validated:
        outcomes = {p[2] for p in probes if len(p) == 3 and p[0] == cell}
        if outcomes != {"refused", "accepted"}:
            reasons.append(f"validation of {cell}: a refused and an accepted value are both needed")
    fonts = {v.split("|", 1)[1] for v in values(lines, "FONT") if "|" in v}
    if fonts != {"Aptos"}:
        reasons.append(f"title fonts {sorted(fonts)}, expected Aptos")
    return reasons + _appearance(lines, exp)


def _differ(what: str, found: dict[str, str], want: dict[str, str]) -> list[str]:
    keys = sorted(k for k in set(found) | set(want) if found.get(k) != want.get(k))
    return [] if not keys else [f"{what} differ from the template: " + "; ".join(
        f"{k} {found.get(k, 'missing')!r}, expected {want.get(k, 'none')!r}" for k in keys[:3])]


def _appearance(lines: Lines, exp: Expected) -> list[str]:
    """Tab colours, brand strip and title, dropdowns, print titles and areas and the page
    setup, as Excel shows and saves them, against the template at the candidate."""
    # Excel shows a list's values joined by the list separator of the Windows locale
    # (";" in Italian, for example); the template stores them joined by ",".
    separator = one(lines, "LIST_SEPARATOR") or ","
    dropdowns = {cell: value.replace(separator, ",") for cell, value in pairs(values(lines, "DROPDOWN")).items()}
    pages = {}
    for value in values(lines, "PAGE"):
        parts = value.split("|")
        if len(parts) == 6:
            pages[parts[0]] = page_layout(parts[1:])
    return (_differ("tab colours", {k: v.upper() for k, v in pairs(values(lines, "TAB")).items()}, exp.tabs)
            + _differ("brand strip and title", pairs(values(lines, "STRIP")), exp.strips)
            + _differ("dropdowns", dropdowns, exp.dropdowns)
            + _differ("print titles and areas",
                      {k: reference(v) for k, v in pairs(values(lines, "PRINT")).items()}, exp.prints)
            + _differ("page setups", pages, exp.pages))


def judge_buttons(lines: Lines, exp: Expected) -> list[str]:
    """Every button of the development workbook, the macro it runs, and the two it presses."""
    reasons: list[str] = []
    found: dict[str, list[tuple[str, str]]] = {}
    for value in values(lines, "BUTTON"):
        parts = value.split("|")
        if len(parts) != 3:
            reasons.append(f"unreadable button {value!r}")
            continue
        qualifier, _, macro = parts[2].rpartition("!")
        if qualifier.strip("'") not in OWN_QUALIFIERS:
            reasons.append(f"{parts[1]} runs a macro of another workbook: {parts[2]}")
        found.setdefault(parts[0], []).append((parts[1], macro))
    if {k: sorted(v) for k, v in found.items()} != exp.buttons:
        reasons.append(f"buttons {found}, expected {exp.buttons}")
    macros = pairs(values(lines, "MACRO"))
    for macro in sorted({m for rows in exp.buttons.values() for _, m in rows}):
        if not re.fullmatch(r"\w+\|1", macros.get(macro, "")):
            reasons.append(f"{macro} is not a procedure of a standard module")
    labels = {label for rows in exp.buttons.values() for label, _ in rows}
    wanted = [label for label in PRESSES if label in labels]
    presses = blocks(lines, "PRESS")
    if [one(b, "PRESS") for b in presses] != wanted:
        return reasons + [f"the {', '.join(wanted)} buttons were not pressed in that order"]
    for block in presses:
        label = str(one(block, "PRESS"))
        want = PRESS_STATUS[label]
        reasons += [f"{label}: {r}" for r in _state(block)]
        if one(block, "STATUS") != want:
            reasons.append(f"{label}: status {one(block, 'STATUS')!r}, expected {want!r}")
        reasons += [f"{label}: run error: {e}" for e in values(block, "ERROR")]
        if label == "Run decay example":
            reasons += [f"{label}: {r}" for r in judge_example(block, exp)]
    return reasons


def _number(text: str | None) -> float | None:
    try:
        return float(text) if text else None
    except ValueError:
        return None


def example_differences(areas: dict[str, list[list[float | None]]], decay: dict[str, dict[str, float]],
                        eps: float) -> dict[str, list[float | None]]:
    """The decay example's outputs outside the relative tolerance of their expected
    values: "file.key" -> [actual, expected]. areas maps FIT, OVERLAY, SENSITIVITY and
    PROFILE to their rows of numbers, None where a cell is empty or not a number; a
    NaN or infinite value is never equal to its expected value."""
    bad: dict[str, list[float | None]] = {}
    for area, row, column, source, key in EXAMPLE_VALUES:
        rows = areas.get(area, [])
        actual = rows[row][column] if row < len(rows) and column < len(rows[row]) else None
        want = float(decay[source][key])
        # A NaN fails every comparison, so a non-finite value is rejected before the tolerance.
        if actual is None or not math.isfinite(actual) or abs(actual - want) > eps * max(abs(want), 1e-300):
            bad[f"{source}.{key}"] = [actual, want]
    return bad


def judge_example(block: Lines, exp: Expected) -> list[str]:
    """The decay example run: no error kept on DecayExample_Info, and its outputs equal
    to the expected values of DEC-E2E-01 and DEC-CENS-01."""
    info = values(block, "INFO")
    if len(info) != 6:
        return [f"{len(info)} run information values recorded, expected 6"]
    reasons = [f"{what} error kept: {info[i]}" for what, i in (("primary", EXAMPLE_PRIMARY),
                                                                  ("cleanup", EXAMPLE_CLEANUP)) if info[i]]
    areas = {area: [[_number(v)] for v in values(block, area)] for area in ("FIT", "OVERLAY", "SENSITIVITY")}
    areas["PROFILE"] = [[_number(v) for v in row.split("|")] for row in values(block, "PROFILE")]
    for key, (actual, want) in example_differences(areas, exp.decay, exp.decay_eps).items():
        reasons.append(f"{key} is {actual}, expected {want} (rel {exp.decay_eps:g})")
    return reasons


def judge_exit(lines: Lines, what: str) -> list[str]:
    code = one(lines, "EXIT")
    return [] if code == "0" else [f"{what} exited with code {code}"]


def judge_failure_path(lines: Lines, exp: Expected, sha: str) -> list[str]:
    runs = blocks(lines, "RUN")
    if [one(b, "RUN") for b in runs] != list(FAILURE_RUNS):
        return ["the four runs of stage 4 are not recorded in order"]
    injected, rerun, fault, final = runs
    reasons = _state(injected) + _cases(injected, exp, INJECTED)
    if one(injected, "STATUS") != "COMPLETE - FAILURES":
        reasons.append(f"injected run: status {one(injected, 'STATUS')!r}")
    reasons += [f"rerun: {r}" for r in _clean_run(rerun, exp, sha)]
    info = values(fault, "INFO")
    reasons += [f"write fault: {r}" for r in _state(fault)]
    if one(fault, "STATUS") != "FAILED" or len(info) != 8:
        reasons.append(f"write fault: status {one(fault, 'STATUS')!r}")
    else:
        if not info[CHECKS_PRIMARY].startswith(f"Primary error {WRITE_FAULT}"):
            reasons.append("write fault: the primary error is not kept")
        if not info[CHECKS_CLEANUP].startswith(f"Cleanup error {WRITE_FAULT}"):
            reasons.append("write fault: the cleanup error is not kept")
    if values(fault, "CASE") or one(fault, "ASSERTION_ROWS") != "0":
        reasons.append("write fault: the result tables are not empty")
    return reasons + [f"final run: {r}" for r in _clean_run(final, exp, sha)]


def _accepted(block: Lines, exp: Expected) -> list[str]:
    reasons = []
    if one(block, "STATUS") != ACCEPTED:
        reasons.append(f"status {one(block, 'STATUS')!r}")
    if one(block, "TOTAL_ROWS") != str(exp.totals):
        reasons.append(f"{one(block, 'TOTAL_ROWS')} total rows, expected {exp.totals}")
    if values(block, "FINDING"):
        reasons.append("findings listed for an accepted import")
    return reasons


def _withdrawn(block: Lines) -> list[str]:
    rows = (one(block, "TOTAL_ROWS"), one(block, "OUTCOME_ROWS"))
    return [] if rows == ("0", "0") else ["earlier totals or outcomes are still shown"]


def judge_import(lines: Lines, exp: Expected) -> list[str]:
    runs = blocks(lines, "SCENARIO")
    if [one(b, "SCENARIO") for b in runs] != list(SCENARIOS):
        return ["the import scenarios are not recorded in order"]
    reasons: list[str] = []
    for block in runs:
        name = one(block, "SCENARIO") or ""
        reasons += [f"{name}: {r}" for r in _state(block) + _scenario(name, block, exp)]
    return reasons


def _scenario(name: str, block: Lines, exp: Expected) -> list[str]:
    lineage = pairs(values(block, "LINEAGE"))
    if name in ("accepted", "rerun"):
        found = _accepted(block, exp)
        if lineage.get("Control-totals file") != "none":
            found.append("the lineage names a control-totals file")
        return found
    if name == "control-match":
        found = _accepted(block, exp)
        if lineage.get("Control-totals file") != "control_totals.csv" \
                or lineage.get("Control-totals SHA-256") != exp.control_sha:
            found.append("the lineage does not record control_totals.csv and its SHA-256")
        return found
    if name == "control-differ":
        found = []
        want = f"FAILED - IMPORT REJECTED ({len(exp.differ_errors)} errors)"
        if one(block, "STATUS") != want:
            found.append(f"status {one(block, 'STATUS')!r}, expected {want!r}")
        rows = [f.split("|") for f in values(block, "FINDING")]
        got = sorted((int(r[1]), r[2]) for r in rows if len(r) >= 3 and r[1].isdigit())
        if got != sorted(exp.differ_errors):
            found.append(f"findings {got}, expected {sorted(exp.differ_errors)}")
        return found + _withdrawn(block)
    info = values(block, "INFO")
    primary = info[IMPORT_PRIMARY] if len(info) == 9 else ""
    found = []
    if name == "locked-file":
        if one(block, "STATUS") != "FAILED" or not primary.startswith(LOCKED_ERROR):
            found.append(f"status {one(block, 'STATUS')!r} with primary error {primary!r}, expected error 70")
        return found + _withdrawn(block)
    if one(block, "STATUS") != "FAILED" or FAILED_BECAUSE[name] not in primary.lower():
        found.append(f"status {one(block, 'STATUS')!r} with primary error {primary!r}")
    return found + _withdrawn(block)


def judge_timing(lines: Lines) -> list[str]:
    """The import of the large synthetic panel: accepted, with its size and its time recorded.
    The time is a measurement, not a pass mark: no speed target is set (#71)."""
    reasons = judge_exit(lines, "make_large_panel.py")
    runs = blocks(lines, "SCENARIO")
    if len(runs) != 1:
        return reasons + ["the large-panel import is not recorded"]
    block = runs[0]
    reasons += _state(block)
    if one(block, "STATUS") != ACCEPTED:
        reasons.append(f"status {one(block, 'STATUS')!r}, expected {ACCEPTED!r}")
    if values(block, "FINDING"):
        reasons.append("findings listed for the large panel")
    size, recorded = one(lines, "FILE_BYTES"), pairs(values(block, "LINEAGE")).get("Account panel bytes")
    if not size or recorded != size:
        reasons.append(f"the lineage records {recorded!r} account panel bytes, the file has {size!r}")
    seconds = one(block, "SECONDS") or ""
    if not re.fullmatch(r"\d+(\.\d+)?", seconds) or float(seconds) <= 0:
        reasons.append(f"the import time {seconds!r} is not recorded")
    return reasons + [f"run error: {e}" for e in values(block, "ERROR")]


def judge_synchronize(lines: Lines, exp: Expected, sha: str) -> list[str]:
    reasons = judge_exit(lines, "Sync-IRRBB-VBA.ps1")
    if not any("SUCCESS" in v for v in values(lines, "OUTPUT")):
        reasons.append("the synchronizer did not report SUCCESS")
    if one(lines, "COMPILE") != "PASS":
        reasons.append("the synchronized workbook did not compile")
    runs = blocks(lines, "RUN")
    if len(runs) != 1:
        return reasons + ["the harness run on the synchronized workbook is not recorded"]
    return reasons + [f"harness: {r}" for r in _clean_run(runs[0], exp, sha)]


def judge_synchronize_failure(lines: Lines) -> list[str]:
    reasons = []
    if one(lines, "EXIT") in (None, "0"):
        reasons.append("the synchronizer did not fail on a workbook opened elsewhere")
    if not any("read-only" in v.lower() for v in values(lines, "OUTPUT")):
        reasons.append("the synchronizer did not report the read-only workbook")
    before, after = one(lines, "HASH_BEFORE"), one(lines, "HASH_AFTER")
    if not before or before != after:
        reasons.append("the workbook changed")
    for setting in ("MACRO_POLICY", "VBA_PROJECT_ACCESS"):
        if one(lines, f"{setting}_BEFORE") != one(lines, f"{setting}_AFTER"):
            reasons.append(f"{setting.lower().replace('_', ' ')} changed")
    return reasons


def judge_round_trip(lines: Lines) -> list[str]:
    exits = values(lines, "EXIT")
    reasons = [] if exits == ["0", "0"] else [f"the export and the comparison exited with codes {exits}"]
    results = [v for v in values(lines, "OUTPUT") if v.startswith("RESULT=")]
    if not results or not results[-1].startswith("RESULT=PASS") or "binding=VERIFIED" not in results[-1]:
        reasons.append(f"comparison {results[-1] if results else 'missing'}, expected RESULT=PASS "
                       "with binding=VERIFIED")
    return reasons


def judge_session(session: dict[str, Any]) -> dict[str, list[str]]:
    refs = list(session.get("references") or [])
    ref_reasons = [] if len(refs) == len(REFERENCES) and all(p.match(r) for p, r in zip(REFERENCES, refs)) \
        else [f"references {refs}, expected the four defaults"]
    compile_status = (session.get("compile") or {}).get("status")
    return {
        "references": ref_reasons,
        "compile": [] if compile_status == "PASS" else [f"compile {compile_status}"],
        "cleanup": [] if session.get("workbook_closed") is True else ["the test workbook was not closed"],
    }


# ----------------------------------------------------------------------------
# The whole bundle
# ----------------------------------------------------------------------------
def evaluate(root: Path, sha: str, bundle: Path, session: dict[str, Any]) -> dict[str, dict[str, Any]]:
    """Each stage's outcome and reasons, judged from the logs and the session."""
    exp = expected(root, sha)

    def smoke(lines: Lines) -> list[str]:
        runs = blocks(lines, "RUN")
        return _clean_run(runs[0], exp, sha) if len(runs) == 1 else ["no single harness run"]

    judges: dict[str, tuple[str, Callable[[Lines], list[str]]]] = {
        "template": ("template.log", lambda ls: judge_template(ls, exp)),
        "build": ("build.log", lambda ls: judge_exit(ls, "build_dev_workbook.py")),
        "smoke": ("harness.log", smoke),
        "failure_path": ("failure.log", lambda ls: judge_failure_path(ls, exp, sha)),
        "import": ("import.log", lambda ls: judge_import(ls, exp)),
        "buttons": ("buttons.log", lambda ls: judge_buttons(ls, exp)),
        "timing": ("timing.log", judge_timing),
        "synchronize": ("sync.log", lambda ls: judge_synchronize(ls, exp, sha)),
        "synchronize_failure": ("sync-failure.log", judge_synchronize_failure),
        "round_trip": ("roundtrip.log", judge_round_trip),
    }
    reasons: dict[str, list[str]] = judge_session(session)
    for stage, (log, judge) in judges.items():
        try:
            reasons[stage] = judge(read_log(bundle, log, sha))
        except EvidenceError as error:
            reasons[stage] = [str(error)]
    return {stage: {"outcome": "PASS" if not reasons[stage] else "FAIL", "reasons": reasons[stage]}
            for stage in STAGES}


def record(root: Path, sha: str, bundle: Path) -> dict[str, Any]:
    """The host.json record of a bundle: environment, digests, stage outcomes."""
    if not SHA.match(sha):
        raise EvidenceError("the candidate must be a full 40-character lowercase SHA")
    session_path = bundle / "session.json"
    if not session_path.is_file():
        raise EvidenceError("session.json is missing")
    session = json.loads(session_path.read_text(encoding="utf-8-sig"))
    stages = evaluate(root, sha, bundle, session)
    logs = {name: sha256((bundle / name).read_bytes())
            for name in LOGS + ("session.log", "session.json") if (bundle / name).is_file()}
    environment = {key: session.get(key, "unknown") for key in
                   ("excel_version", "excel_build", "office_bitness", "os", "os_architecture",
                    "references", "macro_policy", "vba_project_access")}
    environment["trust_changes"] = False
    passed = all(s["outcome"] == "PASS" for s in stages.values())
    return {
        "schema_version": SCHEMA_VERSION,
        "repository": REPOSITORY,
        "candidate": sha,
        "operator": session.get("operator", ""),
        "started_at": session.get("started_at", ""),
        "finished_at": session.get("finished_at", ""),
        "environment": environment,
        "sources": expected(root, sha).sources,
        "logs": logs,
        "stages": stages,
        "result": ("PASS" if certifying(session) else "BEST_EFFORT") if passed else "FAIL",
    }


def certifying(session: dict[str, Any]) -> bool:
    """Only 64-bit Excel certifies; a pass on any other host is best-effort evidence
    (docs/EXCEL_EVIDENCE.md#bitness)."""
    return session.get("office_bitness") == "64-bit"


def validate(root: Path, bundle: Path, sha: str | None = None) -> tuple[str, list[str]]:
    """Check host.json against a fresh judgement of the bundle; (result, findings)."""
    host_path = bundle / "host.json"
    if not host_path.is_file():
        return "FAIL", ["host.json is missing"]
    host = json.loads(host_path.read_text(encoding="utf-8"))
    candidate = host.get("candidate", "")
    if sha is not None and candidate != sha:
        return "FAIL", [f"host.json certifies {candidate}, not {sha}"]
    try:
        fresh = record(root, candidate, bundle)
    except EvidenceError as error:
        return "FAIL", [str(error)]
    # Every field is rebuilt from session.json, the logs and the candidate, so an edited
    # host, operator, time, digest or outcome cannot pass.
    findings = [f"host.json {key} does not match the bundle and the candidate"
                for key in sorted(set(fresh) | set(host)) if host.get(key) != fresh.get(key)]
    for stage, outcome in fresh["stages"].items():
        findings += [f"{stage}: {reason}" for reason in outcome["reasons"]]
    if fresh["result"] == "BEST_EFFORT":
        bitness = fresh["environment"]["office_bitness"]
        findings.append(f"Office is {bitness}: only 64-bit Excel certifies, so this pass is best-effort evidence")
        return ("BEST_EFFORT" if len(findings) == 1 else "FAIL"), findings
    result = "PASS" if not findings and fresh["result"] == "PASS" else "FAIL"
    return result, findings


def report(host: dict[str, Any]) -> list[str]:
    """One line per stage and a final RESULT line."""
    lines = []
    for stage in STAGES:
        outcome = host["stages"][stage]
        detail = "" if outcome["outcome"] == "PASS" else " - " + "; ".join(outcome["reasons"][:3])
        lines.append(f"{stage:20} {outcome['outcome']}{detail}")
    lines.append(f"RESULT={host['result']}; candidate={host['candidate']}")
    return lines

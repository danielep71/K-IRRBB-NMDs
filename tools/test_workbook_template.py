"""Check the workbook template against its generator, its contract and the harness, without Excel.

src/workbook/IRRBB_Template.xlsx must be exactly what tools/workbook/build_template.py
produces, the generator must agree with the tables in docs/WORKBOOK_CONTRACT.md,
the package must be sanitized and formula-free, TEST_Harness must reach the
workbook only through the Checks and Readme names, and the decay example only
through the DecayExample names. Standard library only.
"""
from __future__ import annotations

import csv
import io
import json
import re
import sys
import unittest
import zipfile
from datetime import date
from pathlib import Path
from typing import cast
from xml.etree import ElementTree

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "tools" / "workbook"))
sys.path.insert(0, str(ROOT / "tools"))
import build_template  # noqa: E402
import test_data_contract as reference  # noqa: E402

CONTRACT = ROOT / "docs" / "WORKBOOK_CONTRACT.md"
HARNESS = ROOT / "tests" / "modules" / "TEST_Harness.bas"
EXAMPLE = ROOT / "examples" / "modules" / "EX_DecayExample.bas"
NS = {"m": build_template.MAIN_NS}


def table(heading: str) -> list[list[str]]:
    """Body rows of the first Markdown table after a heading, cells stripped of backticks."""
    text = CONTRACT.read_text(encoding="utf-8").split(heading, 1)[1]
    rows = []
    for line in text.splitlines():
        if line.startswith("|"):
            rows.append([cell.strip().strip("`") for cell in line.strip("|").split("|")])
        elif rows:
            break
    return rows[2:]


def evaluate_status_rule(formula: str, status: str) -> bool:
    """A status rule of the template (OR, AND, LEFT, =, <> on $B$3) for one status."""
    expression = formula.replace("$B$3", "status").replace("<>", "!=")
    expression = re.sub(r"LEFT\(status,(\d+)\)", r"status[:\1]", expression)
    expression = re.sub(r"(?<![!<>=])=(?!=)", "==", expression)
    expression = expression.replace("OR(", "any_of(").replace("AND(", "all_of(")
    return bool(eval(expression, {"__builtins__": {}},  # noqa: S307 - fixed template formulas only
                     {"status": status, "any_of": lambda *a: any(a), "all_of": lambda *a: all(a)}))


class Template(unittest.TestCase):
    blob: bytes
    package: zipfile.ZipFile

    @classmethod
    def setUpClass(cls) -> None:
        cls.blob = build_template.TEMPLATE.read_bytes()
        cls.package = zipfile.ZipFile(io.BytesIO(cls.blob))

    def xml(self, name: str) -> ElementTree.Element:
        return ElementTree.fromstring(self.package.read(name))

    def sheet(self, name: str) -> ElementTree.Element:
        index = [s.name for s in build_template.SHEETS].index(name) + 1
        return self.xml(f"xl/worksheets/sheet{index}.xml")

    def strings(self) -> list[str | None]:
        return [si.findtext("m:t", namespaces=NS) for si in self.xml("xl/sharedStrings.xml")]

    def value(self, sheet: str, ref: str) -> str | None:
        cell = self.sheet(sheet).find(f".//m:c[@r='{ref}']", NS)
        if cell is None or cell.find("m:v", NS) is None:
            return None
        if cell.get("t") != "s":
            return cell.findtext("m:v", namespaces=NS)
        return self.strings()[int(cast(str, cell.findtext("m:v", namespaces=NS)))]

    def number(self, sheet: str, ref: str) -> float | None:
        cell = self.sheet(sheet).find(f".//m:c[@r='{ref}']", NS)
        if cell is None or cell.get("t") == "s" or cell.find("m:v", NS) is None:
            return None
        return float(cast(str, cell.findtext("m:v", namespaces=NS)))

    def test_committed_template_is_the_generator_output(self) -> None:
        self.assertEqual(build_template.members(self.blob), build_template.members(build_template.package()),
                         "rebuild with: python tools/workbook/build_template.py")

    def test_package_is_macro_free_and_sanitized(self) -> None:
        names = self.package.namelist()
        for forbidden in ("docProps/", "vbaProject", "externalLink", "customXml", "printerSettings", "comments"):
            self.assertFalse([n for n in names if forbidden.lower() in n.lower()], forbidden)
        types = self.package.read("[Content_Types].xml").decode()
        self.assertIn("spreadsheetml.sheet.main+xml", types)
        self.assertNotIn("macroEnabled", types)
        for info in self.package.infolist():
            self.assertEqual(info.date_time, build_template.ZIP_TIME, info.filename)

    def test_shared_string_counts(self) -> None:
        table = self.xml("xl/sharedStrings.xml")
        references = sum(len(self.sheet(s.name).findall(".//m:c[@t='s']", NS)) for s in build_template.SHEETS)
        self.assertEqual(int(cast(str, table.get("count"))), references)
        self.assertEqual(int(cast(str, table.get("uniqueCount"))), len(table))
        self.assertLess(len(table), references)

    def test_no_cell_formulas(self) -> None:
        for s in build_template.SHEETS:
            with self.subTest(sheet=s.name):
                self.assertIsNone(self.sheet(s.name).find(".//m:f", NS))

    def test_sheets_match_the_contract(self) -> None:
        documented = [row for row in table("## 📑 Sheets")]
        generated = [[s.name, s.code_name, s.role, s.owner, s.status] for s in build_template.SHEETS]
        self.assertEqual(documented, generated)
        workbook = self.xml("xl/workbook.xml")
        self.assertEqual([e.get("name") for e in cast(ElementTree.Element, workbook.find("m:sheets", NS))],
                         [s.name for s in build_template.SHEETS])
        self.assertEqual(cast(ElementTree.Element, workbook.find("m:workbookPr", NS)).get("codeName"),
                         "ThisWorkbook")
        for s in build_template.SHEETS:
            self.assertEqual(cast(ElementTree.Element, self.sheet(s.name).find("m:sheetPr", NS)).get("codeName"),
                             s.code_name)

    def test_readme_maps_every_sheet(self) -> None:
        for row, s in enumerate(build_template.SHEETS, 13):
            self.assertEqual([self.value("Readme", f"{c}{row}") for c in "ABCDE"],
                             [s.name, s.code_name, s.role, s.owner, s.status])

    def test_every_owner_is_defined(self) -> None:
        text = CONTRACT.read_text(encoding="utf-8")
        rule = text.split("- **Owner** is the only writer.", 1)[1].split("\n- ", 1)[0]
        defined = set(re.findall(r"(?<!\*)\*(\w+)\*(?!\*)", rule))
        used = {row[3] for row in table("## 📑 Sheets")} | {row[2] for row in table("## 🏷️ Named areas")}
        self.assertEqual(used - defined, set())

    def test_names_match_the_contract(self) -> None:
        documented = {}
        for name, refers, _, _ in table("## 🏷️ Named areas"):
            if name == "<Sheet>_Status":
                for s in build_template.SHEETS:
                    if s.role in build_template.STATUS_ROLES:
                        documented[f"{s.name}_Status"] = (s.name, "$B$3")
            else:
                sheet, ref = refers.split("!")
                documented[name] = (sheet, ref)
        self.assertEqual(documented, build_template.NAMES)
        defined = {e.get("name"): e.text
                   for e in cast(ElementTree.Element, self.xml("xl/workbook.xml").find("m:definedNames", NS))
                   if not cast(str, e.get("name")).startswith("_xlnm.")}
        self.assertEqual(defined, {n: f"{s}!{r}" for n, (s, r) in build_template.NAMES.items()})

    def test_presentation_merges_do_not_cover_runtime_areas(self) -> None:
        def bounds(area: str) -> tuple[int, int, int, int]:
            ends = area.replace("$", "").split(":")
            r1, c1 = build_template._cell_key(ends[0])
            r2, c2 = build_template._cell_key(ends[-1])
            return r1, c1, r2, c2

        for s in build_template.SHEETS:
            for merge in self.sheet(s.name).findall("m:mergeCells/m:mergeCell", NS):
                r1, c1, r2, c2 = bounds(cast(str, merge.get("ref")))
                for name, (sheet, area) in build_template.NAMES.items():
                    if sheet != s.name or name == "Readme_SourceCommit":
                        continue  # The build stamp intentionally spans B:E.
                    a1, b1, a2, b2 = bounds(area)
                    self.assertFalse(r1 <= a2 and a1 <= r2 and c1 <= b2 and b1 <= c2,
                                     f"{s.name}!{merge.get('ref')} overlaps {name}")

    def test_printing_preserves_growing_output_areas(self) -> None:
        names = list(cast(ElementTree.Element, self.xml("xl/workbook.xml").find("m:definedNames", NS)))
        for index, s in enumerate(build_template.SHEETS):
            local = {e.get("name"): e.text for e in names if e.get("localSheetId") == str(index)}
            self.assertIn("_xlnm.Print_Titles", local)
            if s.role in build_template.STATUS_ROLES:
                self.assertNotIn("_xlnm.Print_Area", local, "fixed areas would truncate later output rows")
            else:
                self.assertIn("_xlnm.Print_Area", local)
            self.assertEqual(cast(ElementTree.Element, self.sheet(s.name).find("m:pageSetup", NS)).get("orientation"),
                             "landscape")

    def test_every_output_sheet_starts_not_current(self) -> None:
        for s in build_template.SHEETS:
            if s.role not in build_template.STATUS_ROLES:
                continue
            with self.subTest(sheet=s.name):
                self.assertEqual(build_template.NAMES[f"{s.name}_Status"], (s.name, "$B$3"))
                status = self.value(s.name, "B3")
                # docs/WORKBOOK_CONTRACT.md: only a placeholder is "not implemented".
                expected = ("NOT RUN - not implemented" if s.status.startswith("Placeholder")
                            else "NOT RUN")
                self.assertEqual(status, expected)
                rules = self.sheet(s.name).findall("m:conditionalFormatting[@sqref='B3']/m:cfRule", NS)
                self.assertEqual(len(rules), 3)
            if s.status.startswith("Placeholder"):
                self.assertTrue(cast(str, self.value(s.name, "A5"))
                                .startswith("Reserved: no function writes this sheet"))

    def test_status_colours_follow_the_status_prefix(self) -> None:
        # docs/WORKBOOK_CONTRACT.md: red for FAILED and COMPLETE - FAILURES, green for
        # any other COMPLETE, amber otherwise; a note after the status changes nothing.
        cases = {"COMPLETE - FAILURES": 0, "COMPLETE - FAILURES (a table is cut at its last row)": 0,
                 "FAILED": 0, "FAILED - IMPORT REJECTED (2 errors)": 0,
                 "COMPLETE - ALL EXECUTED CASES PASSED": 1,
                 "COMPLETE - ALL EXECUTED CASES PASSED (a table is cut at its last row)": 1,
                 "COMPLETE - IMPORT ACCEPTED": 1, "NOT RUN": 2, "RUNNING - previous results withdrawn": 2}
        rules = self.sheet("Checks").findall("m:conditionalFormatting[@sqref='B3']/m:cfRule", NS)
        formulas = [cast(str, r.findtext("m:formula", namespaces=NS)) for r in rules]
        for status, colour in cases.items():
            with self.subTest(status=status):
                self.assertEqual([evaluate_status_rule(f, status) for f in formulas],
                                 [i == colour for i in range(3)])

    def test_validation_lists_follow_the_data_contract(self) -> None:
        self.assertEqual({code for code, _ in build_template.SEGMENTS}, reference.SEGMENTS)
        self.assertEqual([self.value("Segments", f"A{row}") for row in (6, 7, 8)],
                         [code for code, _ in build_template.SEGMENTS])
        epoch = date(1899, 12, 30)  # serial 2958465 = 9999-12-31; serial 1 = 1900-01-01 (1900 leap-year rule)
        self.assertEqual(build_template.LAST_SERIAL, (date(9999, 12, 31) - epoch).days)
        self.assertEqual(build_template.FIRST_SERIAL, 1)
        config = self.sheet("Config").findall(".//m:dataValidation", NS)
        self.assertEqual({(v.get("sqref"), v.get("type")) for v in config}, {("B8:B9", "date"), ("B11", "list")})
        dates = next(v for v in config if v.get("type") == "date")
        self.assertEqual((dates.findtext("m:formula1", namespaces=NS), dates.findtext("m:formula2", namespaces=NS)),
                         ("1", "2958465"))

    def test_harness_reaches_the_workbook_only_through_defined_names(self) -> None:
        # docs/WORKBOOK_CONTRACT.md: CodeNames and defined names, never tab names or literal addresses.
        source = HARNESS.read_text(encoding="cp1252")
        used = set(re.findall(r'^Private Const NM_\w+ As String = "(\w+)"', source, re.MULTILINE))
        self.assertEqual(used, {"Checks_Status", "Checks_Info", "Checks_Cases", "Checks_Assertions",
                                "Readme_SourceCommit"})
        self.assertLessEqual(used, set(build_template.NAMES))
        self.assertEqual(re.findall(r'(?:Worksheets|Sheets)\(|Range\("|"Checks"|"Readme"', source), [])
        for line in source.splitlines():
            if ".Cells(" in line or ".Resize(" in line:
                self.assertIn("NamedRange(", line, "a harness cell must be addressed inside a named area")
        self.assertEqual(build_template.NAMES["Checks_Info"], ("Checks", "$B$4:$B$11"))
        labels = {"STARTED": "Started", "FINISHED": "Finished", "COMMIT": "Source commit", "HOST": "Host",
                  "CASES": "Cases", "ASSERTIONS": "Assertions", "PRIMARY": "Primary error",
                  "CLEANUP": "Cleanup error"}
        rows = dict(re.findall(r"^Private Const INFO_(\w+) As Long = (\d+)", source, re.MULTILINE))
        self.assertEqual(set(rows), set(labels))
        for item, row in rows.items():
            self.assertEqual(self.value("Checks", f"A{3 + int(row)}"), labels[item], item)
        self.assertEqual(self.value("Checks", "A3"), "Status")

    def test_example_reaches_the_workbook_only_through_its_names(self) -> None:
        # WORKBOOK_CONTRACT.md: the example, like any code, uses its sheet's defined names only.
        source = EXAMPLE.read_text(encoding="cp1252")
        own = {n for n, (sheet, _) in build_template.NAMES.items() if sheet == "DecayExample"}
        used = set(re.findall(r'^Private Const NM_\w+ As String = "(\w+)"', source, re.MULTILINE))
        self.assertEqual(used, own)
        contract = {s.name for s in build_template.SHEETS} | set(build_template.NAMES)
        self.assertEqual(set(re.findall(r'"(\w+)"', source)) & contract, own)
        self.assertEqual(re.findall(r'(?:Worksheets|Sheets)\(|Range\("', source), [])
        for line in source.splitlines():
            if ".Cells(" in line or ".Resize(" in line:
                self.assertIn("Area(", line, "an example cell must be addressed inside a named area")
        rows = dict(re.findall(r"^Private Const (?:SET|INFO)_(\w+) As Long = (\d+)", source, re.MULTILINE))
        labels = {"SEGMENT": "Segment", "CURRENCY": "Currency", "EST_START": "Estimation start",
                  "EST_END": "Estimation end (origin)", "TEST_END": "Test window end", "CONFIDENCE": "Confidence c",
                  "CUTOFF": "Cutoff H (months)", "BREAK": "Declared break (optional)",
                  "MAX_H": "Backtest horizons (months)", "FINISHED": "Finished", "MODEL": "Model version",
                  "LABEL": "Overlay label", "LIMITATION": "Limitation", "PRIMARY": "Primary error",
                  "CLEANUP": "Cleanup error"}
        self.assertEqual(set(rows), set(labels))
        for item, row in rows.items():
            first = 5 if item in {"SEGMENT", "CURRENCY", "EST_START", "EST_END", "TEST_END", "CONFIDENCE",
                                  "CUTOFF", "BREAK", "MAX_H"} else 15
            self.assertEqual(self.value("DecayExample", f"A{first + int(row)}"), labels[item], item)

    def test_example_series_is_the_reference_series(self) -> None:
        # The example reproduces DEC-E2E-01 and DEC-CENS-01: same series, censored balances and settings.
        epoch = date(1899, 12, 30)
        e2e = json.loads((ROOT / "tests" / "expected" / "decay" / "DEC-E2E-01.json").read_text(encoding="ascii"))
        cens = json.loads((ROOT / "tests" / "expected" / "decay" / "DEC-CENS-01.json").read_text(encoding="ascii"))
        series = list(csv.DictReader((ROOT / "tests" / "fixtures" / "decay" / "dec_series_ret_tx.csv")
                                     .read_text(encoding="ascii").splitlines()))
        censored = {c["date"]: c["balance"] for c in cens["inputs"]["censored"]}
        for row, item in enumerate(series, 24):
            day = date.fromisoformat(item["as_of_date"])
            self.assertEqual(self.number("DecayExample", f"A{row}"), (day - epoch).days)
            self.assertEqual(self.number("DecayExample", f"B{row}"), float(item["balance"]))
            self.assertEqual(self.number("DecayExample", f"C{row}"), censored.get(item["as_of_date"]))
        self.assertIsNone(self.number("DecayExample", f"A{24 + len(series)}"))
        inputs = e2e["inputs"]
        settings: list[str | float | None] = [self.value("DecayExample", "B6"), self.value("DecayExample", "B7")]
        settings += [self.number("DecayExample", f"B{row}") for row in range(8, 15)]
        days = [(date.fromisoformat(inputs[k]) - epoch).days for k in ("est_start", "est_end", "test_end")]
        self.assertEqual(settings, [inputs["segment"], inputs["currency"], *days, inputs["confidence"],
                                    inputs["cutoff"], (date.fromisoformat(inputs["break_dates"][0]) - epoch).days,
                                    inputs["max_horizon"]])
        self.assertEqual({k: cens["inputs"][k] for k in ("segment", "currency", "est_start", "est_end",
                                                         "break_dates", "confidence", "cutoff")},
                         {k: inputs[k] for k in ("segment", "currency", "est_start", "est_end", "break_dates",
                                                 "confidence", "cutoff")})

    def test_development_stamp_does_not_leak_into_the_template(self) -> None:
        build_template.package(["sha", "time", "builder", "components", "references"], ["note"])
        self.assertEqual(build_template.members(build_template.package()), build_template.members(self.blob))
        self.assertEqual(self.value("Readme", "A5"), "Source commit")
        self.assertEqual(self.value("Readme", "B5"), build_template.TEMPLATE_STAMP[0])


if __name__ == "__main__":
    unittest.main()

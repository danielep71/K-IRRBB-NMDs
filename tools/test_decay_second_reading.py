"""The decay expected values agree with their second reading and with the hand-worked case (#36).

tests/expected/decay/second_reading.py recomputes every expected value from the model
contract, standard library only; docs/methodology/DECAY_HAND_CASE.md works one case step
by step. Python only: neither says anything about the VBA engine.
"""
from __future__ import annotations

import ast
import importlib.util
import re
import sys
import unittest
from decimal import Decimal
from pathlib import Path
from types import ModuleType
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
DECAY = ROOT / "tests" / "expected" / "decay"
SCRIPT = DECAY / "second_reading.py"
HAND_CASE = ROOT / "docs" / "methodology" / "DECAY_HAND_CASE.md"


def load_script() -> ModuleType:
    spec = importlib.util.spec_from_file_location("decay_second_reading", SCRIPT)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


reading = load_script()


def case(case_id: str) -> dict[str, Any]:
    loaded: dict[str, Any] = reading.load_case(DECAY / f"{case_id}.json")
    return loaded


class SecondReading(unittest.TestCase):
    def test_every_expected_file_has_a_reading_that_agrees(self) -> None:
        files = {path.stem for path in DECAY.glob("*.json")}
        self.assertEqual(files, set(reading.READINGS))
        for case_id in sorted(files):
            with self.subTest(case=case_id):
                count, _, problems = reading.compare(case(case_id))
                self.assertGreater(count, 0)
                self.assertEqual(problems, [])

    def test_a_wrong_expected_value_is_reported(self) -> None:
        for case_id, key in (("DEC-E2E-01", "lb_p"), ("DEC-CENS-01", "sigma"), ("DEC-LIFE-01", "core_mean_life"),
                             ("OOS-SCORE-01", "exceed")):
            with self.subTest(case=case_id, key=key):
                changed = case(case_id)
                # Three tolerances away; the register's rel rule has a floor of 1.
                changed["expected"][key] += 3 * changed["tolerance"]["eps"]
                _, _, problems = reading.compare(changed)
                self.assertEqual(len(problems), 1)
                self.assertTrue(problems[0].startswith(f"{key}: expected "), problems)

    def test_a_missing_or_added_value_is_reported(self) -> None:
        changed = case("DEC-LIFE-01")
        changed["expected"]["extra"] = changed["expected"].pop("mean_life")
        _, _, problems = reading.compare(changed)
        self.assertEqual(problems, ["extra: on one side only", "mean_life: on one side only"])

    def test_it_uses_the_standard_library_only(self) -> None:
        # No numpy or scipy, and no import of the scripts it checks.
        imported = set()
        for node in ast.walk(ast.parse(SCRIPT.read_text(encoding="utf-8"))):
            if isinstance(node, ast.Import):
                imported |= {alias.name.split(".")[0] for alias in node.names}
            elif isinstance(node, ast.ImportFrom):
                imported.add((node.module or "").split(".")[0])
        self.assertLessEqual(imported, set(sys.stdlib_module_names))


class HandCase(unittest.TestCase):
    """The printed numbers of DECAY_HAND_CASE.md, compared with exact values to the last printed digit."""

    def setUp(self) -> None:
        self.text = HAND_CASE.read_text(encoding="utf-8").replace("\N{MINUS SIGN}", "-")
        self.inputs = case("DEC-PROF-01")["inputs"]
        self.mpa = reading.hand_path(self.inputs)

    def rows(self, step: int) -> list[list[str]]:
        section = re.search(rf"^## {step}\. .*?(?=^## )", self.text, re.DOTALL | re.MULTILINE)
        assert section is not None
        table = [line.strip("|").split("|") for line in section.group().splitlines() if line.startswith("|")]
        return [[cell.strip() for cell in row] for row in table[2:]]

    def assert_printed(self, printed: str, exact: Decimal, units: int = 1) -> None:
        number = Decimal(printed)
        last_digit = Decimal(1).scaleb(int(number.as_tuple().exponent))
        self.assertLessEqual(abs(number - exact), units * last_digit, printed)

    def test_exponents(self) -> None:
        rows = self.rows(2)
        self.assertEqual([row[0] for row in rows], [str(h) for h in range(7)])
        for h, (_, root, drift, shock, exponent) in enumerate(rows):
            with self.subTest(h=h):
                exact = Decimal(h).sqrt()
                volatility = self.inputs["z"] * self.inputs["sigma"] * exact
                self.assert_printed(root, exact)
                self.assertEqual(Decimal(drift), self.inputs["mu_star"] * h)
                self.assert_printed(shock, volatility)
                self.assert_printed(exponent, self.inputs["mu_star"] * h + volatility)

    def test_profile_table_is_exact_on_its_own_numbers(self) -> None:
        *months, total = self.rows(4)
        self.assertEqual([row[0] for row in months], [str(h) for h in range(7)])
        mpa = [Decimal(row[1]) for row in months]
        for h, row in enumerate(months):
            self.assert_printed(row[1], self.mpa[h])
            if h:
                self.assertEqual(Decimal(row[2]), mpa[h - 1] - mpa[h])
                self.assertEqual(Decimal(row[3]), h * Decimal(row[2]))
        runoff, weighted = (Decimal(cell.strip("*")) for cell in total[2:])
        self.assertEqual(runoff, sum(Decimal(row[2]) for row in months[1:]))
        self.assertEqual(weighted, sum(Decimal(row[3]) for row in months[1:]))
        self.assertEqual(runoff + mpa[-1], self.inputs["b0"])

    def test_comparison_table_quotes_the_expected_files(self) -> None:
        profile, life = case("DEC-PROF-01"), case("DEC-LIFE-01")
        quoted = [(profile, profile["expected"]["mpa"][1]), (profile, profile["expected"]["remainder"]),
                  (profile, profile["expected"]["sum"]), (life, life["expected"]["noncore_share"]),
                  (life, life["expected"]["mean_life"]), (life, life["expected"]["core_mean_life"])]
        rows = self.rows(7)
        self.assertEqual(len(rows), len(quoted))
        for (name, page, file_value, tolerance), (source, value) in zip(rows, quoted):
            with self.subTest(quantity=name):
                self.assertEqual(Decimal(file_value), value)
                kind, eps = tolerance.strip("`").split()
                self.assertEqual((kind, Decimal(eps)), (source["tolerance"]["kind"], source["tolerance"]["eps"]))
                self.assertLessEqual(abs(Decimal(page) - value), Decimal(eps))


if __name__ == "__main__":
    unittest.main()

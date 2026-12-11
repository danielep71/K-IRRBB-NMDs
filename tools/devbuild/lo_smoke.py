#!/usr/bin/env python3
"""Proxy smoke run of the development workbook in headless LibreOffice.

Usage: python tools/devbuild/lo_smoke.py [build/IRRBB_Dev.xlsm]

Opens the workbook in LibreOffice with VBA compatibility, runs
TEST_Harness.RunTests, plants a stale row in the result tables, runs it again to
check that previous results are withdrawn, runs it with one injected failing
assertion and one injected error (both must show, and a normal rerun must
withdraw them), runs it once more with every results write failing (both
errors must be kept), runs the decay example with the template's settings
(its results must equal the expected files of DEC-E2E-01 and DEC-CENS-01)
and then with invalid input (it must fail with every result withdrawn), and
prints a JSON summary. Needs
LibreOffice and python3-uno. LibreOffice is NOT Excel: this is never Excel
evidence (docs/EXCEL_EVIDENCE.md), only an early warning for runtime defects.
"""
from __future__ import annotations

import json
import subprocess
import sys
import time
from pathlib import Path
from typing import Any

import uno  # type: ignore[import-not-found]
from com.sun.star.beans import PropertyValue  # type: ignore[import-not-found]

PORT = 2007


def pv(name: str, value: object) -> PropertyValue:
    p = PropertyValue()
    p.Name = name
    p.Value = value
    return p


def example_differences(root: Path, cells: Any) -> dict[str, list[float]]:
    """Example outputs against the expected files of DEC-E2E-01 and DEC-CENS-01: the keys outside rel 1e-9."""
    expected = root / "tests" / "expected" / "decay"
    e2e = json.loads((expected / "DEC-E2E-01.json").read_text(encoding="ascii"))["expected"]
    cens = json.loads((expected / "DEC-CENS-01.json").read_text(encoding="ascii"))["expected"]
    fit = [r[0] for r in cells("DecayExample", "M6:M21")]
    overlay = [r[0] for r in cells("DecayExample", "P6:P17")]
    sens = [r[0] for r in cells("DecayExample", "S6:S15")]
    profile = cells("DecayExample", "E24:J144")
    pairs = {"mu_hat": (fit[0], e2e["mu_hat"]), "mu_star": (fit[1], e2e["mu_star"]), "sigma": (fit[2], e2e["sigma"]),
             "z": (fit[3], e2e["z"]), "n": (fit[4], e2e["n"]), "kappa": (fit[6], e2e["kappa"]),
             "b0": (fit[7], e2e["b0"]), "mpa1": (fit[8], e2e["mpa1"]), "noncore_share": (fit[9], e2e["noncore_share"]),
             "mean_life": (fit[10], e2e["mean_life"]), "core_mean_life": (fit[11], e2e["core_mean_life"]),
             "lb_p": (fit[12], e2e["lb_p"]), "jb_p": (fit[13], e2e["jb_p"]), "emp_q": (fit[14], e2e["emp_q"]),
             "ov_cutoff": (overlay[5], e2e["ov_cutoff"]), "ov_core_mean_life": (overlay[6], e2e["ov_core_mean_life"]),
             "bt_origins": (overlay[7], e2e["bt_origins"]), "bt_pairs": (overlay[8], e2e["bt_pairs"]),
             "bt_exceed": (overlay[9], e2e["bt_exceed"]), "bt_rate": (overlay[10], e2e["bt_rate"]),
             "mpa12": (profile[12][1], e2e["mpa12"]), "mpa120": (profile[120][1], e2e["mpa120"]),
             "ov_overnight": (profile[0][4], e2e["ov_overnight"]),
             "sens_mu_hat": (sens[0], cens["mu_hat"]), "sens_sigma": (sens[2], cens["sigma"]),
             "sens_core": (sens[4], cens["core"]), "sens_noncore_share": (sens[5], cens["noncore_share"]),
             "sens_mean_life": (sens[6], cens["mean_life"]), "sens_core_mean_life": (sens[7], cens["core_mean_life"]),
             "sens_censored_total": (sens[8], cens["censored_total"]),
             "sens_censored_months": (sens[9], cens["censored_months"]),
             "sens_mpa120": (profile[120][5], cens["mpa120"])}
    bad = {}
    for key, (actual, want) in pairs.items():
        if not isinstance(actual, float) or abs(actual - want) > 1e-9 * max(abs(want), 1e-300):
            bad[key] = [actual, want]
    return bad


def main() -> int:
    root = Path(__file__).resolve().parents[2]
    path = Path(sys.argv[1]) if len(sys.argv) > 1 else root / "build" / "IRRBB_Dev.xlsm"
    proc = subprocess.Popen(["soffice", "--headless", "--invisible", "--norestore", "--nologo",
                             f"--accept=socket,host=localhost,port={PORT};urp;"],
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        ctx: Any = None
        for _ in range(120):
            try:
                ctx = resolver.resolve(f"uno:socket,host=localhost,port={PORT};urp;StarOffice.ComponentContext")
                break
            except Exception:  # noqa: BLE001
                time.sleep(0.5)
        smgr = ctx.ServiceManager
        cp = smgr.createInstanceWithContext("com.sun.star.configuration.ConfigurationProvider", ctx)
        vba = cp.createInstanceWithArguments("com.sun.star.configuration.ConfigurationUpdateAccess",
                                             (pv("nodepath", "/org.openoffice.Office.Calc/Filter/Import/VBA"),))
        vba.setPropertyValue("Load", True)
        vba.setPropertyValue("Executable", True)
        vba.commitChanges()
        desk = smgr.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        doc = desk.loadComponentFromURL(path.resolve().as_uri(), "_blank", 0,
                                        (pv("Hidden", True), pv("MacroExecutionMode", 4)))
        lib = "VBAProject"
        scripts = doc.getScriptProvider()

        def run(module: str, name: str) -> str | None:
            try:
                scripts.getScript(f"vnd.sun.star.script:{lib}.{module}.{name}?language=Basic&location=document"
                                  ).invoke((), (), ())
                return None
            except Exception as error:  # noqa: BLE001
                return str(error)

        def cells(sheet: str, ref: str) -> Any:
            return doc.Sheets.getByName(sheet).getCellRangeByName(ref).getDataArray()

        out: dict[str, object] = {"modules": list(doc.BasicLibraries.getByName(lib).getElementNames())}
        out["harness_error"] = run("TEST_Harness", "RunTests")
        out["status"] = [r[1] for r in cells("Checks", "A3:B11")]
        out["cases"] = [r for r in cells("Checks", "A14:F80") if r[0]]
        rows = cells("Checks", "H14:N3000")
        out["assertion_rows"] = sum(1 for r in rows if r[0])
        out["failed_assertions"] = [r for r in rows if r[0] and r[6] != "PASS"]
        checks = doc.Sheets.getByName("Checks")
        checks.getCellRangeByName("A70").setString("STALE")
        checks.getCellRangeByName("H2900").setString("STALE")
        out["rerun_error"] = run("TEST_Harness", "RunTests")
        out["rerun_status"] = cells("Checks", "B3:B3")[0][0]
        out["stale_rows_withdrawn"] = (cells("Checks", "A70:A70")[0][0] in ("", None)
                                       and cells("Checks", "H2900:H2900")[0][0] in ("", None))
        # Injected failures must show as FAIL and ERROR, never PASS, and a normal rerun must
        # withdraw them.
        out["injected_error"] = run("TEST_Harness", "TEST_RunTestsWithInjectedFailures")
        out["injected_status"] = cells("Checks", "B3:B3")[0][0]
        out["injected_counts"] = cells("Checks", "B8:B8")[0][0]
        out["injected_outcomes"] = {r[0]: r[1] for r in cells("Checks", "A14:F80")
                                    if r[0] in ("HARN-OUT-01", "DATA-CODES-01")}
        run("TEST_Harness", "RunTests")
        out["after_injected_status"] = cells("Checks", "B3:B3")[0][0]
        out["after_injected_not_passing"] = [r[0] for r in cells("Checks", "H14:N3000") if r[0] and r[6] != "PASS"]
        # A run whose every results write fails must end FAILED with both errors kept and
        # no earlier result left in the tables.
        out["fault_error"] = run("TEST_Harness", "TEST_RunTestsWithWriteFault")
        status = [r[1] for r in cells("Checks", "A3:B11")]
        out["fault_status"], out["fault_primary"], out["fault_cleanup"] = status[0], status[7], status[8]
        out["fault_tables_empty"] = (not any(r[0] for r in cells("Checks", "A14:A514"))
                                     and not any(r[0] for r in cells("Checks", "H14:H3000")))
        # The decay example with the template's settings reproduces DEC-E2E-01 and DEC-CENS-01;
        # invalid input must end FAILED with every result withdrawn.
        out["example_error"] = run("EX_DecayExample", "RunDecayExample")
        out["example_status"] = cells("DecayExample", "B3:B3")[0][0]
        out["example_info"] = [r[0] for r in cells("DecayExample", "B16:B21")]
        out["example_differences"] = example_differences(root, cells)
        example = doc.Sheets.getByName("DecayExample")
        example.getCellRangeByName("B11").setValue(1.0)  # confidence 1: invalid input
        out["example_failure_error"] = run("EX_DecayExample", "RunDecayExample")
        out["example_failure_path"] = {
            "status": cells("DecayExample", "B3:B3")[0][0],
            "primary": cells("DecayExample", "B20:B20")[0][0],
            "outputs_withdrawn": all(v in ("", None) for area in ("M6:M21", "P6:P17", "S6:S15", "E24:J1224",
                                                                  "B16:B19")
                                     for r in cells("DecayExample", area) for v in r)}
        doc.close(True)
        try:
            desk.terminate()
        except Exception:  # noqa: BLE001
            pass
        print(json.dumps(out, indent=1, default=str))
    finally:
        try:
            proc.wait(timeout=60)
        except subprocess.TimeoutExpired:
            proc.kill()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

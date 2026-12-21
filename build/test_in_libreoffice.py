"""Run the workbook's macros in headless LibreOffice and check the results.

LibreOffice runs VBA in compatibility mode, so this catches logic errors and most syntax
errors without Excel. It does not replace a run in Excel.

    python build/test_in_libreoffice.py [--save-sample]
"""
from __future__ import annotations

import csv
import shutil
import sys
import tempfile
from pathlib import Path

import uno  # noqa: F401  (LibreOffice's Python bridge)
from com.sun.star.beans import PropertyValue

sys.path.insert(0, str(Path(__file__).resolve().parent))
from lo_runner import LO  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
WORKBOOK = ROOT / "DataQA_Automation.xlsm"


def rows_of(sheet, ncols, start=1, limit=500):
    out = []
    for r in range(start, limit):
        first = sheet.getCellByPosition(0, r).getString()
        if not first:
            break
        out.append([sheet.getCellByPosition(c, r).getString() for c in range(ncols)])
    return out


def main(save_sample: bool) -> int:
    expected = {(row["feed"], int(row["row"]), row["rule"]) for row in csv.DictReader((ROOT / "tests" / "expected_issues.csv").open())}
    failures = 0
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        shutil.copy(WORKBOOK, tmp / WORKBOOK.name)
        shutil.copytree(ROOT / "inbox", tmp / "inbox")
        lo = LO()
        try:
            doc = lo.open(tmp / WORKBOOK.name)
            modules = doc.BasicLibraries.getByName("VBAProject").getElementNames()
            print("VBA modules:", ", ".join(m for m in modules if not m.startswith("Sheet")))

            lo.run(doc, "VBAProject.modTests.RunSelfTestsSilent")
            tests = rows_of(doc.Sheets.getByName("Test_Results"), 4)
            bad = [t for t in tests if t[3] != "PASS"]
            print(f"Self-tests: {len(tests) - len(bad)} passed, {len(bad)} failed")
            for t in bad:
                print("   FAIL", t)
            failures += len(bad) + (0 if tests else 1)

            lo.run(doc, "VBAProject.modMain.RunQASilent")
            ctrl = doc.Sheets.getByName("Control")
            summary = {ctrl.getCellByPosition(0, r).getString(): ctrl.getCellByPosition(1, r).getString()
                       for r in range(12, 25)}
            for k, v in summary.items():
                print(f"   {k}: {v}")
            exceptions = rows_of(doc.Sheets.getByName("Exceptions"), 13)
            found = {(e[1], int(float(e[3])), e[7]) for e in exceptions}
            missing, extra = expected - found, found - expected
            print(f"Exceptions: {len(exceptions)} found, {len(expected)} expected, "
                  f"{len(missing)} missing, {len(extra)} unexpected")
            for m in sorted(missing):
                print("   MISSING", m)
            for x in sorted(extra):
                print("   UNEXPECTED", x, [e for e in exceptions if (e[1], int(float(e[3])), e[7]) == x][0][10])
            failures += len(missing) + len(extra)
            urgent = rows_of(doc.Sheets.getByName("Urgent"), 9)
            print(f"Urgent: {len(urgent)}")
            archived = sorted(p.name for p in (tmp / "archive").glob("*.csv")) if (tmp / "archive").exists() else []
            left = sorted(p.name for p in (tmp / "inbox").glob("*.csv"))
            alerts = sorted(p.name for p in (tmp / "outbox").glob("*.html")) if (tmp / "outbox").exists() else []
            print("Archived:", archived, "| left in inbox:", left, "| alerts:", alerts)
            failures += (len(archived) != 3) + (len(left) != 0) + (len(alerts) != 1)

            if save_sample:
                out_dir = ROOT / "sample_output"
                out_dir.mkdir(exist_ok=True)
                p = PropertyValue()
                p.Name, p.Value = "FilterName", "Calc MS Excel 2007 XML"
                doc.storeToURL(uno.systemPathToFileUrl(str(out_dir / "DataQA_after_sample_run.xlsx")), (p,))
                shutil.copy(tmp / "outbox" / alerts[0], out_dir / "urgent_alert_sample.html")
                print("Saved sample_output/")

            lo.run(doc, "VBAProject.modMain.ResetDemoSilent")
            back = sorted(p.name for p in (tmp / "inbox").glob("*.csv"))
            print("After reset, inbox:", back)
            failures += (len(back) != 3)
            doc.close(True)
        finally:
            lo.close()
    print("RESULT:", "PASS" if failures == 0 else f"FAIL ({failures})")
    return 1 if failures else 0


if __name__ == "__main__":
    sys.exit(main("--save-sample" in sys.argv))

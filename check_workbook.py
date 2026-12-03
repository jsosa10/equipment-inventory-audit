"""Check the workbook formulas against the Python audit.

The same rules are written twice: once as spreadsheet formulas and once in
pandas. This script recalculates the workbook with LibreOffice, reads the
results back and fails if the two disagree anywhere.

Usage: python check_workbook.py      (needs LibreOffice on the PATH as soffice)
"""
import csv
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import load_workbook

HERE = Path(__file__).parent
BOOK = HERE / "output" / "equipment_tracker_sample.xlsx"


def recalculated():
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            ["soffice", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
             "--outdir", tmp, str(BOOK)],
            check=True, capture_output=True, timeout=180,
        )
        return load_workbook(Path(tmp) / BOOK.name, data_only=True)


def table(ws, title):
    """Read a dashboard table by its title into {name: (items, units)}."""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value == title:
                out, r = {}, cell.row + 2
                while ws.cell(row=r, column=cell.column).value not in (None, "Total"):
                    out[ws.cell(row=r, column=cell.column).value] = (
                        ws.cell(row=r, column=cell.column + 1).value,
                        ws.cell(row=r, column=cell.column + 2).value,
                    )
                    r += 1
                return out
    raise KeyError(title)


def main():
    summary = json.loads((HERE / "output" / "summary.json").read_text())
    wb = recalculated()
    dash, review = wb["Dashboard"], wb["Needs Review"]
    problems = []

    def same(label, sheet_value, audit_value):
        ok = sheet_value == audit_value
        print(f"{'ok  ' if ok else 'DIFF'} {label}: workbook {sheet_value!r}, audit {audit_value!r}")
        if not ok:
            problems.append(label)

    tiles = {dash.cell(row=5, column=c).value: dash.cell(row=6, column=c).value for c in range(2, 14)}
    same("line items", tiles["Line items"], summary["line_items"])
    same("units", tiles["Units"], summary["units"])
    same("in service", tiles["In service"], summary["in_service_items"])
    same("needs review", tiles["Needs review"], summary["needs_review"])
    same("never verified", tiles["Never verified"], summary["never_verified"])
    same("no owner", tiles["No owner"], summary["no_owner"])

    for title, key in (("By status", "by_status"), ("By site", "by_site"), ("By category", "by_category")):
        sheet = table(dash, title)
        audit = {r["name"]: (r["items"], r["units"]) for r in summary[key]}
        same(title.lower(), sheet, audit)

    verified = table(dash, "Verified in the last 90 days")
    same("verified by site", {k: v for k, v in verified.items()},
         {r["name"]: (r["items"], r["verified"]) for r in summary["verified_by_site"]})

    listed = [review.cell(row=r, column=2).value for r in range(5, 5 + 80)]
    listed = [v for v in listed if v]
    with open(HERE / "output" / "needs_review.csv", newline="") as f:
        expected = list(csv.DictReader(f))
    same("needs review ids", listed, [r["asset_id"] for r in expected])
    flags = [review.cell(row=r, column=8).value for r in range(5, 5 + len(expected))]
    same("needs review flags", flags, [r["review_flags"] for r in expected])

    if problems:
        sys.exit(f"{len(problems)} checks failed: {', '.join(problems)}")
    print("workbook and audit agree on every check")


if __name__ == "__main__":
    main()

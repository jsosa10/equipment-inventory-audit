"""Build the tracker workbook from the sample inventory.

The workbook is driven by formulas, so it keeps working as rows are added
or fixed. It opens in Excel, Google Sheets and LibreOffice.

Tabs:
  Dashboard     live counts by status, site and category, flags by rule,
                and two charts that read from those tables
  Inventory     the master list, one row per asset (the only tab people edit)
  Needs Review  records that break a rule, listed automatically
  Lists         the approved values behind every dropdown

Usage: python build_workbook.py
Writes: output/equipment_tracker_sample.xlsx
"""
import csv
import json
from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.formatting.rule import DataBarRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

HERE = Path(__file__).parent
LAST = 2000                       # formulas cover Inventory rows 2 to 2000
REVIEW_ROWS = 80                  # rows shown on the Needs Review tab

INK, ACCENT, MIST, LINE, MUTED = "0F1B2D", "0B7A53", "F2F5F4", "DCE3E8", "55637A"
PAPER, SOFT = "FFFFFF", "C9D3DE"   # text on the dark title band

# The seven review rules, in the words the Inventory tab writes into the
# "Review flags" column.
RULES = ["No serial", "No location", "Duplicate serial", "Status unverified",
         "No site", "Missing", "Not on lists"]
FONT = "Arial"

# Inventory columns
COLS = ["Asset ID", "Category", "Item", "Manufacturer", "Model", "Serial #", "Qty",
        "Status", "Site", "Location", "Owner", "Install date", "Last verified",
        "Verified by", "Notes", "Review flags (auto)", "Review row # (auto)"]
FIELDS = ["asset_id", "category", "item", "manufacturer", "model", "serial", "qty",
          "status", "site", "location", "owner", "install_date", "last_verified",
          "verified_by", "notes"]


def rng(col, absolute=True):
    """Inventory range for one column, for example Inventory!$H$2:$H$2000."""
    return f"Inventory!${col}$2:${col}${LAST}"


def font(size=10, bold=False, color=INK):
    return Font(name=FONT, size=size, bold=bold, color=color)


def fill(color):
    return PatternFill("solid", start_color=color, end_color=color)


def thin(color=LINE):
    return Side(style="thin", color=color)


def build_lists(wb, lists):
    ws = wb.create_sheet("Lists")
    columns = [("Category", lists["category"]), ("Status", lists["status"]),
               ("Site", lists["site"]),
               ("Location", [loc for site in lists["location"].values() for loc in site]),
               ("Owner", lists["owner"])]
    for c, (title, values) in enumerate(columns, start=1):
        head = ws.cell(row=1, column=c, value=title)
        head.font, head.fill = font(bold=True, color="FFFFFF"), fill(INK)
        for r, value in enumerate(values, start=2):
            ws.cell(row=r, column=c, value=value).font = font()
        ws.column_dimensions[get_column_letter(c)].width = 22
    ws["G1"] = "How this tab works"
    ws["G1"].font = font(bold=True)
    ws["G2"] = "Every dropdown on Inventory reads from these columns. Add a value here and it appears in the dropdown."
    ws["G3"] = "A value typed by hand that is not on this tab is counted under (Not on lists) on the Dashboard."
    for cell in ("G2", "G3"):
        ws[cell].font = font(color=MUTED)
    ws.sheet_view.showGridLines = False
    return {title: len(values) for title, values in columns}


def build_inventory(wb, rows):
    ws = wb.create_sheet("Inventory")
    for c, title in enumerate(COLS, start=1):
        cell = ws.cell(row=1, column=c, value=title)
        cell.font, cell.fill = font(bold=True, color="FFFFFF"), fill(INK)
        cell.alignment = Alignment(vertical="center")
    for r, row in enumerate(rows, start=2):
        for c, field in enumerate(FIELDS, start=1):
            value = row[field]
            if field == "qty":
                value = int(value)
            elif field in ("install_date", "last_verified") and value:
                value = date.fromisoformat(value)
            cell = ws.cell(row=r, column=c, value=value if value != "" else None)
            cell.font = font()
            if field in ("install_date", "last_verified"):
                cell.number_format = "yyyy-mm-dd"

    # The two automatic columns are filled down the whole range so new rows work.
    for r in range(2, LAST + 1):
        flags = (
            f'=IF($A{r}="","",MID('
            f'IF($F{r}="",", No serial","")'
            f'&IF(AND($F{r}<>"",$F{r}<>"N/A",COUNTIF($F$2:$F${LAST},$F{r})>1),", Duplicate serial","")'
            f'&IF($H{r}="Unverified",", Status unverified","")'
            f'&IF($H{r}="Missing",", Missing","")'
            f'&IF($I{r}="",", No site","")'
            f'&IF($J{r}="",", No location","")'
            f'&IF(OR(AND($B{r}<>"",COUNTIF(Lists!$A$2:$A$60,$B{r})=0),'
            f'AND($H{r}<>"",COUNTIF(Lists!$B$2:$B$60,$H{r})=0),'
            f'AND($I{r}<>"",COUNTIF(Lists!$C$2:$C$60,$I{r})=0)),", Not on lists","")'
            f',3,200))'
        )
        ws.cell(row=r, column=16, value=flags).font = font(color=MUTED)
        ws.cell(row=r, column=17,
                value=f'=IF(LEN($P{r})=0,"",SUMPRODUCT(--(LEN($P$2:$P{r})>0)))').font = font(color=MUTED)

    for col, source in (("B", "Lists!$A$2:$A$60"), ("H", "Lists!$B$2:$B$60"),
                        ("I", "Lists!$C$2:$C$60"), ("J", "Lists!$D$2:$D$60"),
                        ("K", "Lists!$E$2:$E$60")):
        dv = DataValidation(type="list", formula1=f"={source}", allow_blank=True,
                            showErrorMessage=False)   # warn in the audit, never block entry
        ws.add_data_validation(dv)
        dv.add(f"{col}2:{col}{LAST}")

    widths = [10, 15, 20, 16, 12, 13, 5, 17, 16, 15, 15, 12, 12, 12, 22, 34, 10]
    for c, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{get_column_letter(len(COLS))}{LAST}"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "A1:P40"


def table(ws, top, left, title, names, items_formula, units_formula, total_label="Total"):
    """A small three column table: name, items, units, with a total row."""
    c0 = left
    ws.cell(row=top, column=c0, value=title).font = font(11, bold=True)
    for i, head in enumerate(("", "Items", "Units")):
        cell = ws.cell(row=top + 1, column=c0 + i, value=head)
        cell.font, cell.fill = font(9, bold=True, color=MUTED), fill(MIST)
        cell.alignment = Alignment(horizontal="left" if i == 0 else "right")
    first = top + 2
    for k, name in enumerate(names):
        r = first + k
        ws.cell(row=r, column=c0, value=name).font = font(color=MUTED if name.startswith("(") else INK)
        ws.cell(row=r, column=c0 + 1, value=items_formula(name, r, first)).font = font()
        ws.cell(row=r, column=c0 + 2, value=units_formula(name, r, first)).font = font()
        for i in range(3):
            ws.cell(row=r, column=c0 + i).border = Border(bottom=thin())
    last = first + len(names) - 1
    total = last + 1
    bars(ws, f"{get_column_letter(c0 + 1)}{first}:{get_column_letter(c0 + 1)}{last}")
    ws.cell(row=total, column=c0, value=total_label).font = font(bold=True)
    for i in (1, 2):
        col = get_column_letter(c0 + i)
        ws.cell(row=total, column=c0 + i, value=f"=SUM({col}{first}:{col}{last})").font = font(bold=True)
    return total


def bars(ws, cells):
    """Draw a bar inside each cell, scaled to the largest value in the range."""
    ws.conditional_formatting.add(cells, DataBarRule(
        start_type="num", start_value=0, end_type="max", color="9FD8C0", showValue=True))


def bar_chart(ws, anchor, title, labels, values, width=15.5, height=7.6):
    """A horizontal bar chart that reads straight from a dashboard table."""
    chart = BarChart()
    chart.type, chart.style = "bar", 10
    chart.title = title
    chart.legend = None
    chart.gapWidth = 60
    chart.y_axis.delete = True
    chart.y_axis.majorGridlines = None
    chart.x_axis.delete = False
    chart.x_axis.scaling.orientation = "maxMin"   # first row of the table on top
    chart.add_data(values, titles_from_data=False)
    chart.set_categories(labels)
    chart.series[0].graphicalProperties.solidFill = ACCENT
    chart.series[0].graphicalProperties.line.solidFill = ACCENT
    chart.dataLabels = DataLabelList()
    chart.dataLabels.showVal = True
    chart.dataLabels.showSerName = chart.dataLabels.showCatName = False
    chart.dataLabels.showLegendKey = False
    chart.width, chart.height = width, height
    ws.add_chart(chart, anchor)


def build_dashboard(wb, lists, as_of):
    ws = wb.create_sheet("Dashboard", 0)
    ws.sheet_view.showGridLines = False
    ws.column_dimensions["A"].width = 2
    for col, w in zip("BCDEFGHIJKLMN", [21, 9, 9, 3, 21, 9, 9, 9, 3, 21, 9, 9, 3]):
        ws.column_dimensions[col].width = w
    for col in "OPQRSTUV":
        ws.column_dimensions[col].width = 9.5
    ws.column_dimensions["W"].width = 2

    # A dark title band across the full width of the dashboard.
    for row in (1, 2, 3):
        for col in range(1, 24):
            ws.cell(row=row, column=col).fill = fill(INK)
    ws.row_dimensions[1].height = 10
    ws.row_dimensions[2].height = 30
    ws.row_dimensions[3].height = 22

    ws["B2"] = "Equipment inventory"
    ws["B2"].font = font(20, bold=True, color=PAPER)
    ws["B2"].alignment = Alignment(vertical="center")
    ws["B3"] = "Live summary of the Inventory tab. Sample data: every record is invented."
    ws["B3"].font = font(10, color=SOFT)
    ws["B3"].alignment = Alignment(vertical="top")
    ws["K2"] = "As of"
    ws["K2"].font = font(9, color=SOFT)
    ws["K2"].alignment = Alignment(horizontal="right", vertical="center")
    ws["L2"] = as_of
    ws["L2"].number_format = "mmm d, yyyy"
    ws["L2"].font = font(11, bold=True, color=PAPER)
    ws["L2"].alignment = Alignment(horizontal="left", vertical="center")
    ws.merge_cells("L2:M2")

    a, g, h, i, m = (rng(c) for c in "AGHIM")
    # Two tiles above each table, so the tiles line up with the columns below.
    tiles = [
        ("B", "B", "Line items", f"=COUNTA({a})"),
        ("C", "D", "Units", f"=SUM({g})"),
        ("F", "F", "In service", f'=COUNTIF({h},"In service")'),
        ("G", "I", "Needs review", f"=MAX({rng('Q')})"),
        ("K", "K", "Never verified", f'=COUNTIFS({a},"<>",{m},"")'),
        ("L", "M", "No owner", f'=COUNTIFS({a},"<>",{rng("K")},"")'),
    ]
    for start, end, label, formula in tiles:
        ws.merge_cells(f"{start}5:{end}5")
        ws.merge_cells(f"{start}6:{end}6")
        ws[f"{start}5"] = label
        ws[f"{start}5"].font = font(9, color=MUTED)
        ws[f"{start}6"] = formula
        ws[f"{start}6"].font = font(22, bold=True, color=ACCENT if label == "Needs review" else INK)
        ws[f"{start}6"].alignment = Alignment(horizontal="left", vertical="center")
        for row in (5, 6):
            for col in range(ws[f"{start}1"].column, ws[f"{end}1"].column + 1):
                ws.cell(row=row, column=col).fill = fill(MIST)
        # An accent rule along the top of each tile.
        for col in range(ws[f"{start}1"].column, ws[f"{end}1"].column + 1):
            ws.cell(row=5, column=col).border = Border(top=Side(style="medium", color=ACCENT))
    ws.row_dimensions[5].height = 18
    ws.row_dimensions[6].height = 36
    ws.row_dimensions[4].height = 12
    ws.row_dimensions[7].height = 10

    def counters(col):
        """Formulas for one breakdown. The last two rows catch values that are
        off the lists or blank, so the total always equals the master list."""
        data = rng(col)

        def items(name, r, first):
            if name == "(Not on lists)":
                return f'=COUNTIFS({a},"<>",{data},"<>")-SUM({{c}}{first}:{{c}}{r - 1})'
            if name == "(Blank)":
                return f'=COUNTIFS({a},"<>",{data},"")'
            return f'=COUNTIF({data},{{n}}{r})'

        def units(name, r, first):
            if name == "(Not on lists)":
                return f'=SUMIFS({g},{a},"<>",{data},"<>")-SUM({{c}}{first}:{{c}}{r - 1})'
            if name == "(Blank)":
                return f'=SUMIFS({g},{a},"<>",{data},"")'
            return f'=SUMIF({data},{{n}}{r},{g})'
        return items, units

    def place(top, left, title, values, col):
        items, units = counters(col)
        n = get_column_letter(left)
        return table(
            ws, top, left, title, values + ["(Not on lists)", "(Blank)"],
            lambda name, r, first: items(name, r, first).format(n=f"${n}", c=get_column_letter(left + 1)),
            lambda name, r, first: units(name, r, first).format(n=f"${n}", c=get_column_letter(left + 2)),
        )

    status_total = place(8, 2, "By status", lists["status"], "H")
    site_total = place(8, 6, "By site", lists["site"], "I")
    category_total = place(8, 11, "By category", lists["category"], "B")

    # Verification coverage by site
    top = site_total + 2
    ws.cell(row=top, column=6, value="Verified in the last 90 days").font = font(11, bold=True)
    for k, head in enumerate(("", "Items", "Verified", "Share")):
        cell = ws.cell(row=top + 1, column=6 + k, value=head)
        cell.font, cell.fill = font(9, bold=True, color=MUTED), fill(MIST)
        cell.alignment = Alignment(horizontal="left" if k == 0 else "right")
    for k, site in enumerate(lists["site"]):
        r = top + 2 + k
        ws.cell(row=r, column=6, value=site).font = font()
        ws.cell(row=r, column=7, value=f"=COUNTIF({i},$F{r})").font = font()
        ws.cell(row=r, column=8, value=f'=COUNTIFS({i},$F{r},{m},">="&($L$2-90))').font = font()
        share = ws.cell(row=r, column=9, value=f"=IF(G{r}=0,0,H{r}/G{r})")
        share.font, share.number_format = font(bold=True), "0%"
        for c in range(6, 10):
            ws.cell(row=r, column=c).border = Border(bottom=thin())
    verified_first, verified_last = top + 2, top + 1 + len(lists["site"])
    bars(ws, f"I{verified_first}:I{verified_last}")

    # Records flagged by each rule, counted from the flags the Inventory tab writes.
    flags_top = category_total + 2
    ws.cell(row=flags_top, column=11, value="Flagged, by rule").font = font(11, bold=True)
    for k, head in enumerate(("", "Records")):
        cell = ws.cell(row=flags_top + 1, column=11 + k, value=head)
        cell.font, cell.fill = font(9, bold=True, color=MUTED), fill(MIST)
        cell.alignment = Alignment(horizontal="left" if k == 0 else "right")
    ws.cell(row=flags_top + 1, column=13).fill = fill(MIST)
    flags_first = flags_top + 2
    for k, rule in enumerate(RULES):
        r = flags_first + k
        ws.cell(row=r, column=11, value=rule).font = font()
        ws.cell(row=r, column=12, value=f'=COUNTIF({rng("P")},"*"&$K{r}&"*")').font = font()
        for c in (11, 12, 13):
            ws.cell(row=r, column=c).border = Border(bottom=thin())
    flags_last = flags_first + len(RULES) - 1
    bars(ws, f"L{flags_first}:L{flags_last}")

    # Two charts on the right. Both read from the tables, so they move with the data.
    bar_chart(ws, "O5", "Records flagged, by rule",
              Reference(ws, min_col=11, min_row=flags_first, max_row=flags_last),
              Reference(ws, min_col=12, min_row=flags_first, max_row=flags_last))
    bar_chart(ws, "O20", "Line items by status",
              Reference(ws, min_col=2, min_row=10, max_row=9 + len(lists["status"])),
              Reference(ws, min_col=3, min_row=10, max_row=9 + len(lists["status"])),
              height=8.6)

    check = status_total + 2
    ws.cell(row=check, column=2, value=(
        f'=IF(AND(C{status_total}=COUNTA({a}),G{site_total}=COUNTA({a})),'
        f'"Totals match the master list","CHECK: totals do not match the master list")'
    )).font = font(9, color=ACCENT, bold=True)
    ws.cell(row=check + 1, column=2, value=f'="Next asset ID: EQ-"&TEXT(COUNTA({a})+1,"0000")').font = font(9, color=MUTED)

    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = f"A1:W{max(check + 2, flags_last + 4, 37)}"


def build_review(wb):
    ws = wb.create_sheet("Needs Review")
    ws.sheet_view.showGridLines = False
    ws["B1"] = "Needs review"
    ws["B1"].font = font(16, bold=True)
    ws["B2"] = (f'=MAX({rng("Q")})&" records need attention. Fix them on the Inventory tab '
                f'and they drop off this list."')
    ws["B2"].font = font(10, color=MUTED)
    heads = ["Asset ID", "Item", "Serial #", "Status", "Site", "Location", "Review flags", "Notes"]
    source = ["A", "C", "F", "H", "I", "J", "P", "O"]
    for c, head in enumerate(heads, start=2):
        cell = ws.cell(row=4, column=c, value=head)
        cell.font, cell.fill = font(bold=True, color="FFFFFF"), fill(INK)
    for n in range(1, REVIEW_ROWS + 1):
        r = 4 + n
        # Column A finds the Inventory row of the nth flagged record.
        ws.cell(row=r, column=1, value=f'=IFERROR(MATCH({n},{rng("Q")},0),"")').font = font(8, color="FFFFFF")
        for c, col in enumerate(source, start=2):
            cell = ws.cell(row=r, column=c, value=f'=IF($A{r}="","",INDEX({rng(col)},$A{r})&"")')
            cell.font = font()
            cell.border = Border(bottom=thin())
    for col, w in zip("ABCDEFGHI", [4, 11, 20, 14, 17, 17, 15, 36, 24]):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A5"
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_area = "B1:I26"


def main():
    lists = json.loads((HERE / "data" / "lists.json").read_text())
    with open(HERE / "data" / "inventory.csv", newline="") as f:
        rows = list(csv.DictReader(f))

    wb = Workbook()
    wb.remove(wb.active)
    build_lists(wb, lists)
    build_inventory(wb, rows)
    build_review(wb)
    build_dashboard(wb, lists, date.fromisoformat(lists["as_of"]))
    wb.move_sheet("Lists", offset=3)

    out = HERE / "output" / "equipment_tracker_sample.xlsx"
    wb.save(out)
    print(f"wrote {out} with tabs: {', '.join(wb.sheetnames)}")


if __name__ == "__main__":
    main()

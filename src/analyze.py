"""Build the analysis workbook. Usage: python src/analyze.py CLEAN.csv OUTPUT.xlsx"""
import csv
import sys
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.styles import Alignment, Font, PatternFill

COLS = ["order_id", "date", "region", "category", "quantity", "unit_price", "unit_cost", "returned"]


def load(path):
    try:
        with open(path, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            header, rows = reader.fieldnames or [], list(reader)
    except FileNotFoundError:
        sys.exit(f"ERROR: input file not found: {path}")
    if not set(COLS) <= set(header) or not rows:
        sys.exit("ERROR: input is empty or missing columns")
    for line, r in enumerate(rows, start=2):
        try:
            datetime.strptime(r["date"], "%Y-%m-%d")
            r["quantity"] = int(r["quantity"])
            r["unit_price"] = float(r["unit_price"])
            r["unit_cost"] = float(r["unit_cost"])
            r["returned"] = int(r["returned"])
            assert r["quantity"] > 0 and r["unit_price"] > 0 and r["unit_cost"] >= 0
            assert r["returned"] in (0, 1)
        except (ValueError, TypeError, AssertionError):
            sys.exit(f"ERROR: constraint violation on line {line}; run src/clean.py first")
    return rows


def sheet(wb, title, header):
    ws = wb.create_sheet(title)
    ws.append(header)
    for c in ws[1]:
        c.font = Font(name="Arial", bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor="1F4E78")
    ws.freeze_panes = "A2"
    return ws


def group(wb, title, rows, keys, n):
    """One formula row per group. keys maps a label to its column in the Data sheet."""
    ws = sheet(wb, title, list(keys) + ["net_sales", "cost", "gross_profit", "margin_pct",
                                        "valid_txns", "returned_txns", "return_rate"])
    combos = sorted({tuple(r[k] for k in keys) for r in rows})
    for i, combo in enumerate(combos, start=2):
        ws.append(list(combo))
        crit = ",".join(f"Data!${col}$2:${col}${n},{chr(65 + j)}{i}"
                        for j, col in enumerate(keys.values()))
        k = len(keys)
        a = [chr(65 + k + j) for j in range(7)]
        formulas = [
            f"=SUMIFS(Data!$J$2:$J${n},{crit})",
            f"=SUMIFS(Data!$K$2:$K${n},{crit})",
            f"={a[0]}{i}-{a[1]}{i}",
            f'=IF({a[0]}{i}=0,"N/A",{a[2]}{i}/{a[0]}{i})',
            f"=COUNTIFS({crit})",
            f"=COUNTIFS({crit},Data!$H$2:$H${n},1)",
            f'=IF({a[4]}{i}=0,"N/A",{a[5]}{i}/{a[4]}{i})',
        ]
        for j, value in enumerate(formulas):
            cell = ws[f"{a[j]}{i}"]
            cell.value = value
            cell.number_format = (["#,##0.00"] * 3 + ["0.0%", "0", "0", "0.0%"])[j]
    return ws


def build(rows, out):
    wb = Workbook()
    wb.remove(wb.active)
    n = len(rows) + 1
    data = sheet(wb, "Data", COLS + ["month", "net_sales", "cost"])
    for i, r in enumerate(rows, start=2):
        r["month"] = r["date"][:7]
        data.append([r[c] for c in COLS] + [r["month"],
                    f"=IF(H{i}=0,E{i}*F{i},0)", f"=IF(H{i}=0,E{i}*G{i},0)"])
    group(wb, "Detail", rows, {"month": "I", "region": "C", "category": "D"}, n)
    monthly = group(wb, "By_Month", rows, {"month": "I"}, n)
    group(wb, "By_Category", rows, {"category": "D"}, n)
    group(wb, "By_Region", rows, {"region": "C"}, n)
    group(wb, "Month_Category", rows, {"month": "I", "category": "D"}, n)

    chart = BarChart()
    chart.title = "Net sales and gross profit by month"
    last = monthly.max_row
    chart.add_data(Reference(monthly, min_col=2, min_row=1, max_row=last), titles_from_data=True)
    chart.add_data(Reference(monthly, min_col=4, min_row=1, max_row=last), titles_from_data=True)
    chart.set_categories(Reference(monthly, min_col=1, min_row=2, max_row=last))
    chart.roundedCorners = False
    chart.title.overlay = False
    chart.legend.overlay = False
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    chart.width = 20
    monthly.add_chart(chart, "J2")

    checks = sheet(wb, "Checks", ["check", "summary_value", "source_value", "status"])
    sources = {"net_sales": f"SUM(Data!J2:J{n})",
               "gross_profit": f"SUM(Data!J2:J{n})-SUM(Data!K2:K{n})",
               "valid_txns": f"COUNTA(Data!A2:A{n})",
               "returned_txns": f"SUM(Data!H2:H{n})"}
    for name in ["Detail", "By_Month", "By_Category", "By_Region", "Month_Category"]:
        ws = wb[name]
        head = [c.value for c in ws[1]]
        for metric, source in sources.items():
            col = chr(65 + head.index(metric))
            i = checks.max_row + 1
            checks.append([f"{name} {metric}", f"=SUM({name}!{col}2:{col}{ws.max_row})",
                           "=" + source, f'=IF(ABS(B{i}-C{i})<0.01,"PASS","FAIL")'])

    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if not c.font.bold:
                    c.font = Font(name="Arial")
        for col in "ABCDEFGHIJK":
            ws.column_dimensions[col].width = 16
    checks.column_dimensions["A"].width = 34
    notes = Path(__file__).resolve().parent.parent / "findings.md"
    if notes.exists():
        ws = wb.create_sheet("Findings", 0)
        for line in notes.read_text(encoding="utf-8").splitlines():
            ws.append([line])
            ws.cell(ws.max_row, 1).font = Font(name="Arial", bold=ws.max_row == 1)
            ws.cell(ws.max_row, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.column_dimensions["A"].width = 110
    wb.save(out)


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    rows = load(sys.argv[1])
    build(rows, sys.argv[2])
    print(f"OK: {len(rows)} rows written to {sys.argv[2]}")

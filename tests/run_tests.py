"""Run from the repo root: python tests/run_tests.py"""
import csv
import subprocess
import sys
from pathlib import Path

from openpyxl import load_workbook

HEAD = "order_id,date,region,category,quantity,unit_price,unit_cost,returned\n"
Path("tests/inputs/synthetic-empty.csv").write_text(HEAD)
Path("tests/inputs/synthetic-violation.csv").write_text(
    HEAD + "TEST-1,2026-02-10,North,Office,-1,100,50,0\n")

# T01: compare the saved workbook's values with an independent Python calculation
with open("data/retail-sales-clean.csv", newline="") as f:
    rows = list(csv.DictReader(f))
kept = [r for r in rows if r["returned"] == "0"]
sales = sum(int(r["quantity"]) * float(r["unit_price"]) for r in kept)
profit = sales - sum(int(r["quantity"]) * float(r["unit_cost"]) for r in kept)
wb = load_workbook("output/analysis-workbook.xlsx", data_only=True)
seen = {}
for name in ["By_Month", "By_Category"]:
    table = list(wb[name].values)
    for metric in ["net_sales", "gross_profit"]:
        col = table[0].index(metric)
        seen[f"{name} {metric}"] = sum(r[col] or 0 for r in table[1:])
ok = all(abs(v - (sales if "net_sales" in k else profit)) < 0.01 for k, v in seen.items())
observed = "; ".join(f"{k}={v:.2f}" for k, v in seen.items())
expected = f"Monthly and category totals equal net_sales={sales:.2f} and gross_profit={profit:.2f}"
Path("tests/evidence/T01.log").write_text(f"expected: {expected}\nobserved: {observed}\n")
results = [["T01", "Normal input", expected, observed, "PASS" if ok else "FAIL", "tests/evidence/T01.log"]]

for test_id, name, source, message in [
    ("T02", "Missing or empty input", "tests/inputs/synthetic-empty.csv", "input is empty"),
    ("T03", "Constraint violation (negative quantity)", "tests/inputs/synthetic-violation.csv",
     "constraint violation on line 2"),
]:
    target = Path(f"tests/evidence/{test_id}.xlsx")
    run = subprocess.run([sys.executable, "src/analyze.py", source, str(target)],
                         capture_output=True, text=True)
    out = (run.stdout + run.stderr).strip()
    ok = run.returncode == 1 and message in out and not target.exists()
    log = f"tests/evidence/{test_id}.log"
    Path(log).write_text(f"input={source}\nexit_code={run.returncode}\n{out}\n")
    results.append([test_id, name, "Exit 1 with error; no workbook created",
                    f"exit {run.returncode}; {out}", "PASS" if ok else "FAIL", log])

with open("tests/validation-results.csv", "w", newline="") as f:
    w = csv.writer(f)
    w.writerow(["test_id", "test_case", "expected", "observed", "pass_fail", "evidence"])
    w.writerows(results)
for r in results:
    print(r[0], r[4])

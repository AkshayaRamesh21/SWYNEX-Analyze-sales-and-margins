# Task 02: Analyze Sales and Margins

Swynex Data Analyst Internship, by Akshaya R. All data is **synthetic**.

## Setup
Python 3.8+ and openpyxl (`pip install openpyxl`).

```
python tests/run_tests.py
python src/analyze.py data/retail-sales-clean.csv output/analysis-workbook.xlsx
```
After rebuilding, open the workbook in Excel and save it before running the tests again, so formula values are stored.

## Workflow
raw CSV (525 rows) → src/clean.py from Task 01 (25 duplicates removed, 17 quarantined) → clean CSV (483 rows) → src/analyze.py → formula-based workbook

## Workbook sheets
Findings, Data, Detail (month × region × category), By_Month (with chart), By_Category, By_Region, Month_Category, Checks

## KPI definitions
- Net sales = sum(quantity × unit_price), non-returned rows
- Gross profit = net sales − sum(quantity × unit_cost), same rows
- Gross margin % = gross profit / net sales (N/A if net sales is zero)
- Return rate = returned transactions / all valid transactions

Findings (synthetic data, January to May 2026, 483 valid transactions)
1. Overall net sales were 699,180 and gross profit 244,662.88, a gross margin of 35.0%.
2. March had the highest net sales (150,400) but the lowest margin (33.1%). May had the highest gross profit (51,560.21) and the lowest return rate (4.0%).
3. Home led categories in net sales (190,450), gross profit (68,606.18) and margin (36.0%). Office had the lowest margin (33.9%).
4. West had the highest net sales (195,320). South was lowest in net sales (142,400) and margin (33.6%) and highest in return rate (9.7%).
5. Electronics had the highest category return rate (10.1%), against 6.0% for Office.
Suggested follow-up: check why March Home and Office margins fell to about 29-30%, and review South returns.

## Assumptions and limitations
- Returned rows are excluded from sales and cost.
- Profit is gross only; no overheads, discounts or return-handling costs.
- The data gives no currency.
- Five months of synthetic data cannot show seasonality or explain causes.
- The supplied template's columns are covered by the Detail sheet; the original is in data/.

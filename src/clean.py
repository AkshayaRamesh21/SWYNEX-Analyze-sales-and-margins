"""Clean retail transaction records. Usage: python src/clean.py INPUT.csv OUTPUT_DIR"""
import csv
import re
import sys
from collections import Counter
from datetime import datetime
from decimal import Decimal, InvalidOperation
from pathlib import Path

FIELDS = ["order_id", "date", "region", "category", "quantity",
          "unit_price", "unit_cost", "returned"]


def valid_date(text):
    if not re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        return False
    try:
        datetime.strptime(text, "%Y-%m-%d")
        return True
    except ValueError:
        return False


def number(text):
    try:
        value = Decimal(text)
        return value if value.is_finite() else None
    except InvalidOperation:
        return None


def problems(row):
    found = []
    if not row["order_id"].strip():
        found.append("missing order_id")
    if not valid_date(row["date"]):
        found.append("invalid date")
    if not row["unit_price"].strip():
        found.append("missing unit_price")
    elif (number(row["unit_price"]) or 0) <= 0:
        found.append("unit_price not a positive number")
    quantity = number(row["quantity"])
    if quantity is None or quantity <= 0 or quantity != int(quantity):
        found.append("quantity not a positive integer")
    if row["returned"] not in ("0", "1"):
        found.append("returned not 0 or 1")
    return found


def write(path, fields, rows):
    with open(path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=fields)
        writer.writeheader()
        writer.writerows(rows)


def main(source, out_dir):
    try:
        with open(source, newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            header, rows = reader.fieldnames, list(reader)
    except FileNotFoundError:
        sys.exit(f"ERROR: input file not found: {source}")
    if header != FIELDS or not rows:
        sys.exit("ERROR: input is empty or has unexpected columns")
    if any(None in r or None in r.values() for r in rows):
        sys.exit("ERROR: a row has the wrong number of fields")

    seen, clean, quarantine, log = set(), [], [], []
    ids = {}
    trimmed = 0
    for line, row in enumerate(rows, start=2):
        key = tuple(row[c] for c in FIELDS)
        if key in seen:
            log.append((line, row["order_id"], "removed", "exact duplicate"))
            continue
        seen.add(key)
        ids.setdefault(row["order_id"], []).append(line)
        found = problems(row)
        if found:
            reason = "; ".join(found)
            quarantine.append({"source_line": line, **row, "reason": reason})
            log.append((line, row["order_id"], "quarantined", reason))
            continue
        category = row["category"].strip().title()
        if category != row["category"]:
            trimmed += 1
            log.append((line, row["order_id"], "standardised",
                        f"category '{row['category']}' -> '{category}'"))
        amount = ""
        if row["returned"] == "0":
            amount = f"{int(number(row['quantity'])) * number(row['unit_price']):.2f}"
        clean.append({**row, "category": category, "sales_amount": amount})

    conflicts = {k: v for k, v in ids.items() if len(v) > 1}
    for order_id, lines in conflicts.items():
        log.append((" & ".join(map(str, lines)), order_id, "flagged",
                    "same order_id with different values"))

    duplicates = len(rows) - len(seen)
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    write(out / "retail-sales-clean.csv", FIELDS + ["sales_amount"], clean)
    write(out / "quarantine.csv", ["source_line"] + FIELDS + ["reason"], quarantine)
    write(out / "quality-log.csv", ["source_line", "order_id", "action", "reason"],
          [dict(zip(["source_line", "order_id", "action", "reason"], x)) for x in log])

    reasons = Counter(q["reason"] for q in quarantine)
    total = sum(Decimal(r["sales_amount"]) for r in clean if r["sales_amount"])
    summary = [
        f"input_rows={len(rows)}",
        f"exact_duplicates_removed={duplicates}",
        f"rows_after_dedup={len(seen)}",
        f"quarantined={len(quarantine)}",
        *[f"  {k}={v}" for k, v in sorted(reasons.items())],
        f"accepted={len(clean)}",
        f"returned_in_accepted={sum(r['returned'] == '1' for r in clean)}",
        f"categories_standardised={trimmed}",
        f"conflicting_order_ids={len(conflicts)}",
        f"non_returned_sales_total={total:.2f}",
        f"reconciled={len(rows) == duplicates + len(quarantine) + len(clean)}",
    ]
    (out / "summary.txt").write_text("\n".join(summary) + "\n")
    print("\n".join(summary))


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])

"""Pharmacy expiry alert.

Reads a stock CSV (one row per batch) and writes an Excel report:
  - Summary: batches and money (RM) per status
  - Action list: expired and expiring batches, earliest first
  - Sell first: per product, the batch that should be sold first (earliest, not expired)
  - All stock
  - Problems: rows that could not be used, with the reason

Usage:
  python expiry_report.py stock.csv report.xlsx [--date YYYY-MM-DD]
"""
import argparse
import sys
from datetime import date, datetime
from decimal import Decimal, InvalidOperation

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

REQUIRED = ["sku", "product", "batch", "expiry_date", "qty", "unit_cost_rm"]
STATUSES = ["EXPIRED", "EXPIRES IN 0-30 DAYS", "EXPIRES IN 31-90 DAYS", "OK"]
FILLS = {
    "EXPIRED": "F8B4B4",
    "EXPIRES IN 0-30 DAYS": "FCD9A8",
    "EXPIRES IN 31-90 DAYS": "FFF3B0",
    "OK": "D5F0D5",
}
MONEY = "#,##0.00"


class InputError(Exception):
    """The whole file cannot be used."""


def status_for(days_left):
    if days_left < 0:
        return "EXPIRED"
    if days_left <= 30:
        return "EXPIRES IN 0-30 DAYS"
    if days_left <= 90:
        return "EXPIRES IN 31-90 DAYS"
    return "OK"


def load_rows(csv_path):
    try:
        df = pd.read_csv(csv_path, dtype=str, keep_default_na=False, encoding="utf-8-sig")
    except UnicodeDecodeError:
        # older Excel versions save "CSV (Comma delimited)" in the Windows code page
        df = pd.read_csv(csv_path, dtype=str, keep_default_na=False, encoding="cp1252")
    except pd.errors.EmptyDataError:
        raise InputError("The file is empty.")
    df.columns = [c.strip().lower() for c in df.columns]
    missing = [c for c in REQUIRED if c not in df.columns]
    if missing:
        raise InputError("Missing column(s): " + ", ".join(missing))
    if len(df) == 0:
        raise InputError("The file has a header but no rows.")
    return df.to_dict("records")


def analyse(rows, today):
    """Return (good_rows, problems). Each good row gets days_left, status, value_rm."""
    good, problems, seen = [], [], set()
    for i, raw in enumerate(rows, start=2):  # line 1 is the header
        r = {k: str(raw.get(k, "")).strip() for k in REQUIRED}
        reason = None
        if not r["sku"] or not r["batch"]:
            reason = "sku or batch is empty"
        else:
            try:
                exp = datetime.strptime(r["expiry_date"], "%Y-%m-%d").date()
            except ValueError:
                reason = f"bad expiry_date '{r['expiry_date']}' (use YYYY-MM-DD)"
        if reason is None:
            try:
                qty = int(r["qty"])
                if qty < 0:
                    reason = f"qty is negative ({qty})"
            except ValueError:
                reason = f"qty is not a whole number ('{r['qty']}')"
        if reason is None:
            try:
                cost = Decimal(r["unit_cost_rm"])
                if not cost.is_finite():
                    raise InvalidOperation
                if cost < 0:
                    reason = "unit_cost_rm is negative"
            except InvalidOperation:
                reason = f"unit_cost_rm is not a number ('{r['unit_cost_rm']}')"
        if reason is None:
            key = (r["sku"].upper(), r["batch"].upper())
            if key in seen:
                reason = "duplicate sku + batch (first row kept)"
            else:
                seen.add(key)
        if reason:
            problems.append({"line": i, **r, "reason": reason})
            continue
        days_left = (exp - today).days
        good.append({
            "sku": r["sku"], "product": r["product"], "batch": r["batch"],
            "expiry_date": exp, "qty": qty, "unit_cost_rm": cost,
            "value_rm": (cost * qty).quantize(Decimal("0.01")),
            "days_left": days_left, "status": status_for(days_left),
        })
    return good, problems


def summarise(good):
    out = {s: {"batches": 0, "units": 0, "value_rm": Decimal("0.00")} for s in STATUSES}
    for g in good:
        o = out[g["status"]]
        o["batches"] += 1
        o["units"] += g["qty"]
        o["value_rm"] += g["value_rm"]
    return out


def sell_first(good):
    """Per sku: the not-expired batch with qty > 0 and the earliest expiry."""
    best = {}
    for g in good:
        if g["status"] == "EXPIRED" or g["qty"] == 0:
            continue
        cur = best.get(g["sku"])
        if cur is None or (g["expiry_date"], g["batch"]) < (cur["expiry_date"], cur["batch"]):
            best[g["sku"]] = g
    return [best[k] for k in sorted(best)]


def _sheet(ws, headers, rows, status_col=None):
    ws.append(headers)
    for c in ws[1]:
        c.font = Font(bold=True)
    for row in rows:
        ws.append(row)
        if status_col is not None:
            color = FILLS.get(row[status_col])
            if color:
                for c in ws[ws.max_row]:
                    c.fill = PatternFill("solid", fgColor=color)
    for idx, h in enumerate(headers, start=1):
        if "(RM)" in h:
            for row in ws.iter_rows(min_row=2, min_col=idx, max_col=idx):
                row[0].number_format = MONEY
        width = max([len(str(h))] + [len(str(r[idx - 1])) for r in rows]) + 2
        ws.column_dimensions[get_column_letter(idx)].width = min(width, 45)
    ws.freeze_panes = "A2"


def write_report(good, problems, today, xlsx_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Summary"
    summ = summarise(good)
    ws.append([f"Expiry report for {today.isoformat()} (fictional data)"])
    ws["A1"].font = Font(bold=True, size=13)
    ws.append([])
    ws.append(["Status", "Batches", "Units", "Value (RM)"])
    for c in ws[3]:
        c.font = Font(bold=True)
    for s in STATUSES:
        ws.append([s, summ[s]["batches"], summ[s]["units"], float(summ[s]["value_rm"])])
        for c in ws[ws.max_row]:
            c.fill = PatternFill("solid", fgColor=FILLS[s])
        ws.cell(ws.max_row, 4).number_format = MONEY
    ws.append(["Rows with problems (not counted)", len(problems), "", ""])
    ws.column_dimensions["A"].width = 34
    for col in "BCD":
        ws.column_dimensions[col].width = 12

    def row_of(g):
        return [g["sku"], g["product"], g["batch"], g["expiry_date"].isoformat(), g["days_left"],
                g["qty"], float(g["unit_cost_rm"]), float(g["value_rm"]), g["status"]]

    headers = ["SKU", "Product", "Batch", "Expiry", "Days left", "Qty", "Unit cost (RM)", "Value (RM)", "Status"]
    action = sorted([g for g in good if g["status"] != "OK"], key=lambda g: (g["expiry_date"], g["sku"], g["batch"]))
    _sheet(wb.create_sheet("Action list"), headers, [row_of(g) for g in action], status_col=8)
    _sheet(wb.create_sheet("Sell first"), ["SKU", "Product", "Batch to sell first", "Expiry", "Days left", "Qty"],
           [[g["sku"], g["product"], g["batch"], g["expiry_date"].isoformat(), g["days_left"], g["qty"]]
            for g in sell_first(good)])
    all_rows = sorted(good, key=lambda g: (g["sku"], g["expiry_date"], g["batch"]))
    _sheet(wb.create_sheet("All stock"), headers, [row_of(g) for g in all_rows], status_col=8)
    _sheet(wb.create_sheet("Problems"), ["CSV line"] + REQUIRED + ["Reason"],
           [[p["line"]] + [p[k] for k in REQUIRED] + [p["reason"]] for p in problems])
    wb.save(xlsx_path)
    return summ


def main(argv=None):
    ap = argparse.ArgumentParser(description="Pharmacy expiry alert report")
    ap.add_argument("csv")
    ap.add_argument("xlsx")
    ap.add_argument("--date", help="report date YYYY-MM-DD (default: today)")
    a = ap.parse_args(argv)
    try:
        today = datetime.strptime(a.date, "%Y-%m-%d").date() if a.date else date.today()
    except ValueError:
        print("ERROR: --date must be YYYY-MM-DD", file=sys.stderr)
        return 2
    try:
        good, problems = analyse(load_rows(a.csv), today)
    except InputError as e:
        print(f"ERROR: {e}", file=sys.stderr)
        return 2
    except FileNotFoundError:
        print(f"ERROR: file not found: {a.csv}", file=sys.stderr)
        return 2
    summ = write_report(good, problems, today, a.xlsx)
    print(f"Report date {today}: {len(good)} batches used, {len(problems)} problem rows")
    for s in STATUSES:
        print(f"  {s:<22} {summ[s]['batches']:>3} batches  RM {summ[s]['value_rm']:>10}")
    print(f"Saved {a.xlsx}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

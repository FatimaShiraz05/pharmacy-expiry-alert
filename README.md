# Pharmacy expiry alert

**For:** small community pharmacies and clinic dispensaries that keep stock in a spreadsheet.

**All data here is fictional.** Product names are generic medicines; batches, prices and quantities are made up.

![Summary and action list of the Excel report, made from the fictional sample](screenshots/report.png)

## Problem
Medicines expire on the shelf. Staff often find out only when a customer or an inspector notices. Money is lost, and the oldest batch is not always sold first.

## What it does
Reads a stock CSV (one row per batch) and writes an Excel file with 5 sheets:

| Sheet | What is in it |
|---|---|
| Summary | Batches, units and money (RM) that are EXPIRED / expire in 0-30 days / 31-90 days / OK |
| Action list | Every expired or expiring batch, earliest expiry first, colour coded |
| Sell first | For each product, the batch to sell first (earliest expiry that is not expired and has stock) |
| All stock | Every usable row with days left and status |
| Problems | Rows that were skipped and why (bad date, duplicate batch, negative or text qty, bad cost, empty sku/batch) |

Rules: days left = expiry date − report date. `< 0` EXPIRED, `0-30`, `31-90`, `> 90` OK. Duplicate = same sku + batch (case ignored); the first row is kept. Money is calculated with exact decimals.

Input columns (any order, case and extra spaces ignored): `sku, product, batch, expiry_date (YYYY-MM-DD), qty, unit_cost_rm`

It reads CSV files saved by Excel, both "CSV UTF-8" and the older "CSV (Comma delimited)".

## How to run
```bash
pip install -r requirements.txt
python expiry_report.py sample_stock.csv expiry_report.xlsx --date 2026-12-06
```
Leave out `--date` to use today. If the file is empty, has no rows, misses a column or does not exist, it stops with exit code 2 and a clear message, and writes no report.

Output of the command above (real run, 2026-12-06):
```
Report date 2026-12-06: 21 batches used, 2 problem rows
  EXPIRED                  2 batches  RM      90.60
  EXPIRES IN 0-30 DAYS     3 batches  RM     246.60
  EXPIRES IN 31-90 DAYS    5 batches  RM     938.30
  OK                      11 batches  RM    2807.50
```
(The 2 problem rows in the sample are on purpose: one duplicate batch and one date "2027-13-05".)

## Tests
```bash
python -m unittest discover -s tests -v
```
Result on 2026-12-06: **16 tests, all passed.** Expected values were worked out by hand from `tests/fixture_stock.csv` (written at the top of the test file). They cover: day boundaries (−1, 0, 30, 31, 90, 91), totals per status, sell-first choice, duplicate batch (different letter case), two wrong date formats, negative qty, text qty, bad cost, empty file, header only, missing column, missing file, bad `--date`, messy column names, a cost of "Infinity", and CSV files saved by Excel (UTF-8 with BOM, and the older Windows format). The Excel file is opened again in the tests and its numbers are checked.

## Limits
- CSV input only; dates must be `YYYY-MM-DD` (a date like `06/01/2027` is rejected, not guessed).
- Thresholds 30 and 90 days are fixed in the code.
- It does not know about supplier returns, recalls or controlled-drug rules.
- A duplicate keeps the first row; it does not add the quantities together.
- Not tested with very large files (only small test files were used).

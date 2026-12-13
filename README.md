# o2c-control-workbook

A script-built Excel workbook for an order-to-cash (accounts receivable) ledger:
open balances, aging buckets, a dispute tracker, a collector queue, a weekly status
page and 10 reconciliation controls. Every figure outside the raw data sheets is an
Excel formula, and the same 10 controls are re-implemented in SQL as a cross-check.

All data is synthetic, generated from a fixed seed. Customer names are invented.

## Problem

AR teams usually run collections from a spreadsheet that someone built by hand
months ago. Nobody knows whether the aging still adds up to the ledger, whether
disputed invoices are being chased by mistake, or whether a payment was posted to
an invoice that does not exist. The numbers look fine until month end, when they
do not reconcile.

This project shows the opposite approach: the workbook is rebuilt from data by a
script, every number is traceable to a formula, and the workbook checks itself.

## What it does

Data (seed 42, report date 2026-11-30): 30 customers (DE/EUR, UK/GBP, terms
30/45/60 days), 250 invoices over 180 days, 300 payments (partial and full,
10 overpayments), 15 credit notes, 25 disputes (price, quantity, delivery,
duplicate; 14 open).

| Sheet | What it shows |
|---|---|
| **Controls** | 10 named checks, each PASS/FAIL by formula, plus the monthly AR roll-forward |
| **Weekly_Status** | Total open AR, past due %, unapplied cash, collected this week, aging by bucket, top 10 debtors |
| **Aging** | Open EUR per customer in Current / 1-30 / 31-60 / 61-90 / 90+ days past due, disputed amounts in a separate column, totals, and a TRUE/FALSE tie-out row |
| **Collector_Queue** | Every open item, oldest bucket first then largest amount, with a suggested next action and input columns for last contact and notes; 61+ days highlighted |
| **Disputes** | Dispute tracker with age in days, amount at stake and a summary by reason |
| **Open_Balances** | One row per invoice: amount - payments - credits = open balance; due date, days past due, bucket, status (Paid / Partial / Open / Disputed) |
| **Data_*** | The raw tables (Excel tables) plus parameters: report date, FX rate GBP to EUR (1.15, a fixed assumption), bucket names |

With the committed data: 102 open items, EUR 549,815.86 open AR of which EUR
79,239.24 is under dispute, and all 10 controls pass.

### Key ideas

**Roll-forward identity.** For any period: opening AR + invoices issued - payments
received - credit notes = closing AR. The workbook computes the left side from the
transaction tables filtered by date (`SUMIFS` with `EOMONTH` for the prior month
end) and the right side by adding up the per-invoice net balances. These are two
independent routes to the same number; if they differ, something was posted that
the per-invoice view does not see (for example, a payment against an invoice ID
that does not exist).

**Why disputed amounts are kept out of the aging buckets.** A disputed invoice is
not late because the customer cannot pay; it is stuck until someone internally
fixes a price, a quantity or a delivery. Leaving it in 61-90 or 90+ would (1) send
the collector chasing a customer who is right to withhold payment, and (2) make
the aging look worse than the actual credit risk. So the full open balance of any
invoice with an open dispute is shown in a separate Disputed column (with a memo
line showing how old those amounts are), and the queue says "Hold dunning".

**The 10 controls**

| # | Control | Fails when |
|---|---|---|
| 1 | AR roll-forward | Opening + invoices - payments - credits for November is not equal to the closing net AR per Open_Balances |
| 2 | No negative open balances | Any open balance or unapplied cash figure is below zero. Overpayments are moved to unapplied cash, so this guards the formula logic: if someone replaces the `MAX(...,0)` split, it fails |
| 3 | Unique invoice IDs | An invoice ID appears more than once (payments would be matched to both) |
| 4 | Aging ties to open balances | Buckets + Disputed column (built per customer) is not equal to the total open balance (built per invoice), e.g. an invoice whose customer is missing from the master |
| 5 | Currency is EUR or GBP | An invoice, payment or credit has another currency code (no FX rate) |
| 6 | Transactions link to an invoice | A payment, credit or dispute points to an invoice ID that does not exist |
| 7 | Customers exist in master data | An invoice's customer ID is not in the customer table |
| 8 | No future-dated entries | Anything is dated after the report date |
| 9 | Disputed amount ties out | Open disputed amount in the tracker is not equal to the Disputed column on Aging (e.g. two open disputes on one invoice) |
| 10 | Ledger status matches balance | The source ledger marks an invoice closed while money is still owed, or open with nothing left |

The tests break the data on purpose (duplicate ID, USD invoice, orphan payment,
unknown customer, future payment, second open dispute, flipped status) and check
that the right control turns to FAIL, in both Excel and SQL.

## Architecture

```
src/generate_data.py  --seed 42-->  data/*.csv  (customers, invoices, payments, credits, disputes)
                                        |
             +--------------------------+---------------------------+
             |                                                      |
src/build_workbook.py (openpyxl)                         src/sql_checks.py (sqlite3)
  writes formulas, not values                              same open balances, aging and
             |                                             10 controls, computed in SQL
             v                                                      |
output/O2C_Workbook.xlsx                                            |
             |                                                      |
src/recalc.py: LibreOffice headless recalculates a copy             |
             |                                                      |
             +---------------> tests/ (pytest) <--------------------+
                   Excel values == SQL values, Controls 10/10 PASS
```

Excel functions used: `SUMIFS`, `COUNTIF(S)`, `INDEX`/`MATCH`, `IF`, `IFERROR`,
`MAX`, `LARGE`, `SUMPRODUCT`, `EOMONTH`. `INDEX`/`MATCH` is used instead of
`XLOOKUP` so the book also works in Excel 2016 and in LibreOffice 24.2.

## Quickstart

Python 3.12. LibreOffice is optional (needed only for the recalculation tests).

```bash
python -m venv .venv && source .venv/bin/activate      # Windows: .venv\Scripts\activate
pip install -r requirements.txt && python src/generate_data.py && python src/build_workbook.py && pytest -q
```

Then open `output/O2C_Workbook.xlsx` in Excel. It recalculates on open; the
Controls sheet shows 10 x PASS and the Aging control row shows TRUE.

Other commands:

```bash
python src/sql_checks.py     # the 10 controls in SQLite, plus headline figures
python src/recalc.py         # recalculate with LibreOffice and print the Controls sheet
```

The build is reproducible: rebuilding from the committed CSVs produces a
byte-identical workbook, so `git status` stays clean.

## Tests

`pytest -q` runs 41 tests (about 15 seconds with LibreOffice):

- `test_generate_data.py` (9): same seed gives identical files and matches the
  committed CSVs; row counts; 10 overpaid invoices; valid dates, currencies,
  terms and dispute fields.
- `test_sql_checks.py` (12): all 10 SQL controls pass; roll-forward and aging
  identities; each deliberately broken dataset fails the intended control.
- `test_workbook.py` (20): the workbook opens with all sheets; calculated sheets
  hold formulas, not values; the committed workbook equals a fresh build; after
  recalculation all 10 controls are TRUE/PASS, there are no `#N/A`-style errors,
  the headline figures, aging buckets, top 10 debtors, roll-forward and status
  counts equal the SQL results, the queue is sorted correctly; and broken data
  shows FAIL in the same controls as SQL.

**How formulas are verified.** openpyxl saves formulas without calculated results.
The tests let LibreOffice (headless) open the workbook, calculate it and save a
copy, then read that copy with openpyxl. Those 16 tests are skipped if LibreOffice
is not installed; CI installs it and sets `REQUIRE_LIBREOFFICE=1`, which turns a
skip into an error. The SQL re-implementation is the second, independent check.

CI (`.github/workflows/ci.yml`) regenerates the data, rebuilds the workbook,
fails if they differ from the committed files, then runs the SQL checks, pytest
and the recalculation.

## Limitations

- Synthetic data with simple rules; one FX rate (GBP to EUR 1.15) for all dates.
- Payments are already matched to invoices (no unapplied-cash matching step, no
  bank statement).
- A dispute covers the whole open balance of the invoice, not a disputed part.
- The collector queue is sorted by formulas, so it re-orders when the data
  changes. Notes typed into it do not move with their row; the SOP says to copy
  them to a log before rebuilding.
- The workbook is sized to the data at build time; new rows need a rebuild.
- LibreOffice is used for automated recalculation; Excel itself is not run in CI.

## AI-assisted workflow

Built with AI assistance (Claude). Data rules, sheet design, controls, tests and
verification were reviewed by hand; the control results were confirmed by
recalculating the workbook and comparing it with the SQL cross-check.

## License

MIT

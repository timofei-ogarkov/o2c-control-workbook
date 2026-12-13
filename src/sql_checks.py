"""Re-run the workbook's 10 controls in SQLite, straight from the CSVs.

The workbook computes everything with Excel formulas. This script computes the
same things independently in SQL, so the two can be compared: if a formula in
the workbook is wrong, the Excel figures and the SQL figures disagree and the
tests fail.

Usage:
    python src/sql_checks.py               # uses ./data
    python src/sql_checks.py --data some/folder
Exit code is 0 when all 10 controls pass.
"""

from __future__ import annotations

import argparse
import csv
import sqlite3
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / "data"

REPORT_DATE = "2026-11-30"
FX_TO_EUR = {"EUR": 1.0, "GBP": 1.15}
TOL = 0.005

TABLES = {
    "customers": ["customer_id TEXT", "name TEXT", "country TEXT", "terms_days INTEGER"],
    "invoices": ["invoice_id TEXT", "customer_id TEXT", "invoice_date TEXT",
                 "amount REAL", "currency TEXT", "status TEXT"],
    "payments": ["payment_id TEXT", "invoice_id TEXT", "payment_date TEXT",
                 "amount REAL", "currency TEXT"],
    "credits": ["credit_id TEXT", "invoice_id TEXT", "credit_date TEXT",
                "amount REAL", "currency TEXT", "reason TEXT"],
    "disputes": ["dispute_id TEXT", "invoice_id TEXT", "reason TEXT", "status TEXT",
                 "opened_date TEXT", "resolved_date TEXT"],
}

# One row per invoice, mirroring the Open_Balances sheet.
OPEN_BALANCES_SQL = """
CREATE VIEW open_balances AS
WITH paid AS (SELECT invoice_id, SUM(amount) AS s FROM payments GROUP BY invoice_id),
     cred AS (SELECT invoice_id, SUM(amount) AS s FROM credits GROUP BY invoice_id),
     base AS (
        SELECT i.invoice_id, i.customer_id, i.invoice_date, i.amount, i.currency,
               i.status AS ledger_status, fx.rate,
               date(i.invoice_date, '+' || c.terms_days || ' days') AS due_date,
               ROUND(i.amount - COALESCE(p.s, 0) - COALESCE(cr.s, 0), 2) AS net,
               EXISTS (SELECT 1 FROM disputes d
                       WHERE d.invoice_id = i.invoice_id AND d.status = 'open') AS disputed
        FROM invoices i
        LEFT JOIN customers c ON c.customer_id = i.customer_id
        LEFT JOIN paid p ON p.invoice_id = i.invoice_id
        LEFT JOIN cred cr ON cr.invoice_id = i.invoice_id
        LEFT JOIN fx ON fx.currency = i.currency
     ),
     calc AS (
        SELECT *, MAX(net, 0) AS open_bal, MAX(-net, 0) AS unapplied,
               CAST(julianday((SELECT report_date FROM params)) - julianday(due_date) AS INTEGER)
                   AS days_past_due
        FROM base
     )
SELECT *, open_bal * rate AS open_eur, net * rate AS net_eur, unapplied * rate AS unapplied_eur,
       CASE WHEN open_bal = 0 THEN ''
            WHEN days_past_due <= 0 THEN 'Current'
            WHEN days_past_due <= 30 THEN '1-30'
            WHEN days_past_due <= 60 THEN '31-60'
            WHEN days_past_due <= 90 THEN '61-90'
            ELSE '90+' END AS bucket
FROM calc
"""

# Customer x bucket aging, built from the customer master like the Aging sheet.
AGING_SQL = """
CREATE VIEW aging AS
SELECT c.customer_id,
       COALESCE(SUM(CASE WHEN NOT ob.disputed AND ob.bucket = 'Current' THEN ob.open_eur END), 0) AS b_current,
       COALESCE(SUM(CASE WHEN NOT ob.disputed AND ob.bucket = '1-30'    THEN ob.open_eur END), 0) AS b_1_30,
       COALESCE(SUM(CASE WHEN NOT ob.disputed AND ob.bucket = '31-60'   THEN ob.open_eur END), 0) AS b_31_60,
       COALESCE(SUM(CASE WHEN NOT ob.disputed AND ob.bucket = '61-90'   THEN ob.open_eur END), 0) AS b_61_90,
       COALESCE(SUM(CASE WHEN NOT ob.disputed AND ob.bucket = '90+'     THEN ob.open_eur END), 0) AS b_90_plus,
       COALESCE(SUM(CASE WHEN ob.disputed THEN ob.open_eur END), 0) AS disputed
FROM customers c
LEFT JOIN open_balances ob ON ob.customer_id = c.customer_id
GROUP BY c.customer_id
"""

ROLLFORWARD_SQL = """
SELECT
  (SELECT COALESCE(SUM(i.amount * fx.rate), 0) FROM invoices i JOIN fx USING (currency)
     WHERE i.invoice_date <= p.prior_month_end)
  - (SELECT COALESCE(SUM(x.amount * fx.rate), 0) FROM payments x JOIN fx USING (currency)
     WHERE x.payment_date <= p.prior_month_end)
  - (SELECT COALESCE(SUM(x.amount * fx.rate), 0) FROM credits x JOIN fx USING (currency)
     WHERE x.credit_date <= p.prior_month_end) AS opening,
  (SELECT COALESCE(SUM(i.amount * fx.rate), 0) FROM invoices i JOIN fx USING (currency)
     WHERE i.invoice_date > p.prior_month_end AND i.invoice_date <= p.report_date) AS invoiced,
  (SELECT COALESCE(SUM(x.amount * fx.rate), 0) FROM payments x JOIN fx USING (currency)
     WHERE x.payment_date > p.prior_month_end AND x.payment_date <= p.report_date) AS paid,
  (SELECT COALESCE(SUM(x.amount * fx.rate), 0) FROM credits x JOIN fx USING (currency)
     WHERE x.credit_date > p.prior_month_end AND x.credit_date <= p.report_date) AS credited,
  (SELECT COALESCE(SUM(net_eur), 0) FROM open_balances) AS closing_per_ledger
FROM params p
"""


def load(data_dir: Path = DEFAULT_DATA) -> sqlite3.Connection:
    """Load the CSVs into an in-memory SQLite database and create the views."""
    con = sqlite3.connect(":memory:")
    for table, cols in TABLES.items():
        con.execute(f"CREATE TABLE {table} ({', '.join(cols)})")
        names = [c.split()[0] for c in cols]
        with (data_dir / f"{table}.csv").open(newline="", encoding="utf-8") as fh:
            rows = [[row[n] if row[n] != "" else None for n in names] for row in csv.DictReader(fh)]
        con.executemany(
            f"INSERT INTO {table} VALUES ({', '.join('?' * len(names))})", rows
        )
    con.execute("CREATE TABLE fx (currency TEXT PRIMARY KEY, rate REAL)")
    con.executemany("INSERT INTO fx VALUES (?, ?)", FX_TO_EUR.items())
    con.execute(
        "CREATE TABLE params AS SELECT ? AS report_date, "
        "date(?, 'start of month', '-1 day') AS prior_month_end, "
        "date(?, '-6 days') AS week_start",
        (REPORT_DATE, REPORT_DATE, REPORT_DATE),
    )
    con.execute(OPEN_BALANCES_SQL)
    con.execute(AGING_SQL)
    return con


def scalar(con: sqlite3.Connection, sql: str) -> float:
    return con.execute(sql).fetchone()[0]


def rollforward(con: sqlite3.Connection) -> dict:
    cur = con.execute(ROLLFORWARD_SQL)
    row = dict(zip([d[0] for d in cur.description], cur.fetchone()))
    row["expected_closing"] = row["opening"] + row["invoiced"] - row["paid"] - row["credited"]
    row["difference"] = row["expected_closing"] - row["closing_per_ledger"]
    return row


def controls(con: sqlite3.Connection) -> list[dict]:
    """The same 10 controls as the Controls sheet. Each returns a value and a pass flag."""
    aging_total = scalar(con, """SELECT SUM(b_current + b_1_30 + b_31_60 + b_61_90 + b_90_plus
                                        + disputed) FROM aging""")
    open_total = scalar(con, "SELECT COALESCE(SUM(open_eur), 0) FROM open_balances")
    # Dispute tracker: each open dispute row shows its invoice's open EUR amount.
    tracker_disputed = scalar(con, """
        SELECT COALESCE(SUM(ob.open_eur), 0) FROM disputes d
        JOIN open_balances ob ON ob.invoice_id = d.invoice_id
        WHERE d.status = 'open'""")
    aging_disputed = scalar(con, "SELECT SUM(disputed) FROM aging")
    # An invoice without an FX rate cannot be valued in EUR. Excel shows #N/A
    # and the aging tie-out fails; mirror that instead of silently dropping it.
    if scalar(con, "SELECT COUNT(*) FROM open_balances WHERE rate IS NULL"):
        aging_total = float("nan")

    checks = [
        ("AR roll-forward", rollforward(con)["difference"], "money"),
        ("No negative open balances",
         scalar(con, "SELECT COUNT(*) FROM open_balances WHERE open_bal < 0 OR unapplied < 0"),
         "zero"),
        ("Unique invoice IDs", scalar(con, """
            SELECT COUNT(*) FROM invoices WHERE invoice_id IN
              (SELECT invoice_id FROM invoices GROUP BY invoice_id HAVING COUNT(*) > 1)"""),
         "zero"),
        ("Aging ties to open balances", aging_total - open_total, "money"),
        ("Currency is EUR or GBP", scalar(con, """
            SELECT (SELECT COUNT(*) FROM invoices WHERE currency NOT IN ('EUR','GBP'))
                 + (SELECT COUNT(*) FROM payments WHERE currency NOT IN ('EUR','GBP'))
                 + (SELECT COUNT(*) FROM credits  WHERE currency NOT IN ('EUR','GBP'))"""),
         "zero"),
        ("Transactions link to an invoice", scalar(con, """
            SELECT COUNT(*) FROM (
                SELECT invoice_id FROM payments UNION ALL
                SELECT invoice_id FROM credits  UNION ALL
                SELECT invoice_id FROM disputes)
            WHERE invoice_id NOT IN (SELECT invoice_id FROM invoices)"""),
         "zero"),
        ("Customers exist in master data", scalar(con, """
            SELECT COUNT(*) FROM invoices
            WHERE customer_id NOT IN (SELECT customer_id FROM customers)"""),
         "zero"),
        ("No future-dated entries", scalar(con, """
            SELECT (SELECT COUNT(*) FROM invoices, params WHERE invoice_date > report_date)
                 + (SELECT COUNT(*) FROM payments, params WHERE payment_date > report_date)
                 + (SELECT COUNT(*) FROM credits,  params WHERE credit_date  > report_date)
                 + (SELECT COUNT(*) FROM disputes, params WHERE opened_date  > report_date)"""),
         "zero"),
        ("Disputed amount ties out", tracker_disputed - aging_disputed, "money"),
        ("Ledger status matches balance", scalar(con, """
            SELECT COUNT(*) FROM open_balances
            WHERE (ledger_status = 'closed' AND open_bal > 0)
               OR (ledger_status = 'open' AND open_bal = 0)"""),
         "zero"),
    ]
    out = []
    for n, (name, value, kind) in enumerate(checks, start=1):
        value = value if value is not None else float("nan")
        passed = abs(value) < TOL if kind == "money" else value == 0
        out.append({"number": n, "name": name, "value": value, "passed": bool(passed)})
    return out


def summary(con: sqlite3.Connection) -> dict:
    """Headline figures, for comparison with the Weekly_Status and Aging sheets."""
    s = {}
    s["total_open_eur"] = scalar(con, "SELECT SUM(open_eur) FROM open_balances")
    s["unapplied_eur"] = scalar(con, "SELECT SUM(unapplied_eur) FROM open_balances")
    s["past_due_eur"] = scalar(con, "SELECT COALESCE(SUM(open_eur),0) FROM open_balances WHERE days_past_due > 0")
    s["open_items"] = scalar(con, "SELECT COUNT(*) FROM open_balances WHERE open_bal > 0")
    s["open_disputes"] = scalar(con, "SELECT COUNT(*) FROM disputes WHERE status = 'open'")
    s["collected_week_eur"] = scalar(con, """
        SELECT COALESCE(SUM(x.amount * fx.rate), 0) FROM payments x JOIN fx USING (currency), params p
        WHERE x.payment_date BETWEEN p.week_start AND p.report_date""")
    s["payments_week"] = scalar(con, """
        SELECT COUNT(*) FROM payments x, params p
        WHERE x.payment_date BETWEEN p.week_start AND p.report_date""")
    row = con.execute("""SELECT SUM(b_current), SUM(b_1_30), SUM(b_31_60), SUM(b_61_90),
                                SUM(b_90_plus), SUM(disputed) FROM aging""").fetchone()
    s["buckets"] = dict(zip(["Current", "1-30", "31-60", "61-90", "90+", "Disputed"], row))
    s["top10"] = [r[0] for r in con.execute("""
        SELECT customer_id FROM aging
        ORDER BY (b_current + b_1_30 + b_31_60 + b_61_90 + b_90_plus + disputed) DESC
        LIMIT 10""")]
    s["rollforward"] = rollforward(con)
    s["status_counts"] = dict(con.execute("""
        SELECT CASE WHEN open_bal = 0 THEN 'Paid' WHEN disputed THEN 'Disputed'
                    WHEN net < amount THEN 'Partial' ELSE 'Open' END AS st, COUNT(*)
        FROM open_balances GROUP BY st""").fetchall())
    return s


def main() -> int:
    parser = argparse.ArgumentParser(description="Run the 10 workbook controls in SQLite")
    parser.add_argument("--data", type=Path, default=DEFAULT_DATA)
    args = parser.parse_args()
    con = load(args.data)
    results = controls(con)
    for c in results:
        flag = "PASS" if c["passed"] else "FAIL"
        print(f"{c['number']:>2}  {c['name']:<34} {flag:<5} (value: {c['value']:.2f})")
    s = summary(con)
    print(f"\nTotal open AR (EUR): {s['total_open_eur']:,.2f}")
    print("Aging (EUR): " + ", ".join(f"{k} {v:,.2f}" for k, v in s["buckets"].items()))
    n_pass = sum(c["passed"] for c in results)
    print(f"\n{n_pass}/{len(results)} controls PASS in SQLite")
    return 0 if n_pass == len(results) else 1


if __name__ == "__main__":
    sys.exit(main())

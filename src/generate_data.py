"""Generate a synthetic order-to-cash ledger as CSV files.

Everything is driven by a fixed seed, so the same command always produces
byte-identical CSVs. All names are invented; no real customers or people.

Output (in ./data by default):
    customers.csv  30 customers, country DE/UK, payment terms 30/45/60 days
    invoices.csv   250 invoices dated within 180 days before the report date
    payments.csv   300 payments (partial and full), 10 of them overpay an invoice
    credits.csv    15 credit notes
    disputes.csv   25 disputes (price / quantity / delivery / duplicate)

Money is handled in integer cents inside this script and written with two
decimals, so the CSV totals are exact.
"""

from __future__ import annotations

import argparse
import csv
import random
from dataclasses import dataclass, field
from datetime import date, timedelta
from pathlib import Path

SEED = 42
REPORT_DATE = date(2026, 11, 30)
WINDOW_DAYS = 180

N_CUSTOMERS = 30
N_INVOICES = 250
N_PAYMENTS = 300
N_OVERPAYMENTS = 10
N_CREDITS = 15
N_DISPUTES = 25
N_OPEN_DISPUTES = 14

CURRENCY_BY_COUNTRY = {"DE": "EUR", "UK": "GBP"}
TERMS = (30, 45, 60)
DISPUTE_REASONS = ("price", "quantity", "delivery", "duplicate")

DEFAULT_OUT = Path(__file__).resolve().parent.parent / "data"

# Invented name parts. Combinations are fictional.
_NAME_A = [
    "Alder", "Basalt", "Cobalt", "Dune", "Ember", "Fjord", "Granite", "Heron",
    "Iris", "Juniper", "Kestrel", "Linden", "Marlin", "Nimbus", "Onyx",
    "Pebble", "Quartz", "Rowan", "Sable", "Tundra",
]
_NAME_B = [
    "Components", "Logistics", "Systems", "Workshop", "Supplies", "Devices",
    "Networks", "Office", "Engineering", "Labs",
]


@dataclass
class Invoice:
    invoice_id: str
    customer_id: str
    invoice_date: date
    amount: int  # cents
    currency: str
    terms: int
    credited: int = 0
    paid: int = 0
    payments: list = field(default_factory=list)

    @property
    def due_date(self) -> date:
        return self.invoice_date + timedelta(days=self.terms)


def _cents(value: int) -> str:
    sign = "-" if value < 0 else ""
    value = abs(value)
    return f"{sign}{value // 100}.{value % 100:02d}"


def _rand_date(rng: random.Random, start: date, end: date) -> date:
    """Uniform date in [start, end]; returns start if the range is empty."""
    span = (end - start).days
    if span <= 0:
        return start
    return start + timedelta(days=rng.randint(0, span))


def make_customers(rng: random.Random) -> list[dict]:
    names = rng.sample([f"{a} {b}" for a in _NAME_A for b in _NAME_B], N_CUSTOMERS)
    customers = []
    for i, base in enumerate(names, start=1):
        country = "DE" if rng.random() < 0.6 else "UK"
        suffix = "GmbH" if country == "DE" else "Ltd"
        customers.append(
            {
                "customer_id": f"C{i:03d}",
                "name": f"{base} {suffix}",
                "country": country,
                "terms_days": rng.choice(TERMS),
            }
        )
    return customers


def make_invoices(rng: random.Random, customers: list[dict]) -> list[Invoice]:
    first_day = REPORT_DATE - timedelta(days=WINDOW_DAYS - 1)
    raw = []
    for _ in range(N_INVOICES):
        cust = rng.choice(customers)
        inv_date = _rand_date(rng, first_day, REPORT_DATE)
        # Skewed amounts: many small invoices, a few large ones.
        amount = int(round(rng.lognormvariate(8.3, 0.8) * 100))
        amount = max(25_000, min(amount, 4_500_000))  # 250.00 .. 45,000.00
        raw.append((inv_date, cust, amount))
    raw.sort(key=lambda r: (r[0], r[1]["customer_id"], r[2]))
    invoices = []
    for n, (inv_date, cust, amount) in enumerate(raw, start=10001):
        invoices.append(
            Invoice(
                invoice_id=f"INV-{n}",
                customer_id=cust["customer_id"],
                invoice_date=inv_date,
                amount=amount,
                currency=CURRENCY_BY_COUNTRY[cust["country"]],
                terms=cust["terms_days"],
            )
        )
    return invoices


def pick_disputes(rng: random.Random, invoices: list[Invoice]) -> tuple[list, set, set]:
    """Choose which invoices are disputed. Open disputes block full payment."""
    # Disputes are raised after the goods arrive, so skip invoices from the
    # last few days of the window.
    eligible = [inv for inv in invoices if (REPORT_DATE - inv.invoice_date).days >= 10]
    chosen = rng.sample(eligible, N_DISPUTES)
    open_ids = {inv.invoice_id for inv in chosen[:N_OPEN_DISPUTES]}
    resolved_ids = {inv.invoice_id for inv in chosen[N_OPEN_DISPUTES:]}
    return chosen, open_ids, resolved_ids


def make_credits(
    rng: random.Random, invoices: list[Invoice], resolved_ids: set, open_ids: set
) -> list[dict]:
    """Credit notes: most settle a resolved dispute, the rest are goodwill/returns."""
    by_id = {inv.invoice_id: inv for inv in invoices}
    resolved = sorted(resolved_ids)
    targets = rng.sample(resolved, min(8, len(resolved)))
    others = [
        inv.invoice_id
        for inv in invoices
        if inv.invoice_id not in resolved_ids
        and inv.invoice_id not in open_ids
        and (REPORT_DATE - inv.invoice_date).days >= 5
    ]
    targets += rng.sample(others, N_CREDITS - len(targets))
    credits = []
    for invoice_id in sorted(targets):
        inv = by_id[invoice_id]
        share = rng.uniform(0.05, 0.35)
        amount = int(round(inv.amount * share))
        inv.credited = amount
        credits.append(
            {
                "credit_id": "",  # numbered after sorting by date
                "invoice_id": inv.invoice_id,
                "credit_date": _rand_date(
                    rng, inv.invoice_date + timedelta(days=3), REPORT_DATE
                ),
                "amount": amount,
                "currency": inv.currency,
                "reason": "dispute settlement" if invoice_id in resolved_ids else "goodwill",
            }
        )
    credits.sort(key=lambda c: (c["credit_date"], c["invoice_id"]))
    for n, c in enumerate(credits, start=1):
        c["credit_id"] = f"CN-{n:04d}"
    return credits


def plan_payments(rng: random.Random, invoices: list[Invoice], open_ids: set) -> dict:
    """Decide how many payments each invoice gets and whether it is paid in full.

    Returns {invoice_id: (n_payments, settles_in_full)}.
    Older invoices are more likely to be paid; invoices with an open dispute
    are never paid in full.
    """
    plan = {}
    for inv in invoices:
        age = (REPORT_DATE - inv.invoice_date).days
        days_to_due = inv.terms - age  # > 0 means not yet due
        if inv.invoice_id in open_ids:
            plan[inv.invoice_id] = (rng.choice([0, 0, 1]), False)
            continue
        if days_to_due > 20:
            p_full, p_partial = 0.15, 0.10
        elif days_to_due > 0:
            p_full, p_partial = 0.45, 0.15
        elif days_to_due > -60:
            p_full, p_partial = 0.70, 0.15
        else:
            p_full, p_partial = 0.80, 0.08
        r = rng.random()
        if r < p_full:
            plan[inv.invoice_id] = (1 if rng.random() < 0.7 else 2, True)
        elif r < p_full + p_partial:
            plan[inv.invoice_id] = (1, False)
        else:
            plan[inv.invoice_id] = (0, False)

    # Nudge the plan until the total number of payments is exactly N_PAYMENTS.
    # Each step changes the count by one, so this always terminates.
    ids = [inv.invoice_id for inv in invoices if inv.invoice_id not in open_ids]
    total = sum(n for n, _ in plan.values())
    while total != N_PAYMENTS:
        inv_id = rng.choice(ids)
        n, full = plan[inv_id]
        if total < N_PAYMENTS and n in (1, 2):
            plan[inv_id] = (n + 1, full)
            total += 1
        elif total > N_PAYMENTS and n >= 2:
            plan[inv_id] = (n - 1, full)
            total -= 1
    return plan


def make_payments(
    rng: random.Random, invoices: list[Invoice], plan: dict, open_ids: set
) -> list[dict]:
    full_paid = [
        inv for inv in invoices if plan[inv.invoice_id][1] and plan[inv.invoice_id][0] > 0
    ]
    over_ids = {inv.invoice_id for inv in rng.sample(full_paid, N_OVERPAYMENTS)}

    payments = []
    for inv in invoices:
        n, full = plan[inv.invoice_id]
        if n == 0:
            continue
        due_net = inv.amount - inv.credited
        if full:
            total = due_net
            if inv.invoice_id in over_ids:
                total += rng.randint(500, 25_000)  # 5.00 .. 250.00 too much
        else:
            total = int(round(due_net * rng.uniform(0.2, 0.8)))
        # Split the total into n parts.
        if n == 1:
            parts = [total]
        else:
            cuts = sorted(rng.sample(range(1, total), n - 1))
            parts = [b - a for a, b in zip([0] + cuts, cuts + [total])]
        # Payment dates: around the due date, never before the invoice or
        # after the report date.
        dates = []
        for _ in parts:
            earliest = min(inv.invoice_date + timedelta(days=1), REPORT_DATE)
            target = inv.due_date + timedelta(days=rng.randint(-20, 25))
            if target > REPORT_DATE:
                # Paid early: any day between the invoice and the report date.
                target = _rand_date(rng, earliest, REPORT_DATE)
            dates.append(max(target, earliest))
        dates.sort()
        for amount, d in zip(parts, dates):
            payments.append(
                {
                    "payment_id": "",
                    "invoice_id": inv.invoice_id,
                    "payment_date": d,
                    "amount": amount,
                    "currency": inv.currency,
                }
            )
        inv.paid = total

    payments.sort(key=lambda p: (p["payment_date"], p["invoice_id"], p["amount"]))
    for n, p in enumerate(payments, start=1):
        p["payment_id"] = f"PMT-{n:05d}"
    return payments


def make_dispute_rows(
    rng: random.Random, chosen: list[Invoice], open_ids: set, credits: list[dict]
) -> list[dict]:
    credit_date = {c["invoice_id"]: c["credit_date"] for c in credits}
    rows = []
    for inv in chosen:
        latest_open = REPORT_DATE - timedelta(days=3)
        if inv.invoice_id in credit_date:
            # A settlement credit note is issued after the dispute was raised.
            latest_open = min(latest_open, credit_date[inv.invoice_id])
        opened = _rand_date(rng, inv.invoice_date + timedelta(days=3), latest_open)
        status = "open" if inv.invoice_id in open_ids else "resolved"
        resolved = ""
        if status == "resolved":
            if inv.invoice_id in credit_date:
                resolved = max(credit_date[inv.invoice_id], opened)
            else:
                resolved = _rand_date(rng, opened + timedelta(days=1), REPORT_DATE)
        rows.append(
            {
                "dispute_id": "",
                "invoice_id": inv.invoice_id,
                "reason": rng.choice(DISPUTE_REASONS),
                "status": status,
                "opened_date": opened,
                "resolved_date": resolved,
            }
        )
    rows.sort(key=lambda r: (r["opened_date"], r["invoice_id"]))
    for n, r in enumerate(rows, start=1):
        r["dispute_id"] = f"DSP-{n:03d}"
    return rows


def generate(seed: int = SEED) -> dict[str, list[dict]]:
    rng = random.Random(seed)
    customers = make_customers(rng)
    invoices = make_invoices(rng, customers)
    chosen, open_ids, resolved_ids = pick_disputes(rng, invoices)
    credits = make_credits(rng, invoices, resolved_ids, open_ids)
    plan = plan_payments(rng, invoices, open_ids)
    payments = make_payments(rng, invoices, plan, open_ids)
    disputes = make_dispute_rows(rng, chosen, open_ids, credits)

    invoice_rows = []
    for inv in invoices:
        balance = inv.amount - inv.paid - inv.credited
        invoice_rows.append(
            {
                "invoice_id": inv.invoice_id,
                "customer_id": inv.customer_id,
                "invoice_date": inv.invoice_date,
                "amount": inv.amount,
                "currency": inv.currency,
                # Status as the source ledger reports it: cleared once nothing is owed.
                "status": "closed" if balance <= 0 else "open",
            }
        )
    return {
        "customers": customers,
        "invoices": invoice_rows,
        "payments": payments,
        "credits": credits,
        "disputes": disputes,
    }


MONEY_FIELDS = {"amount"}


def write_csvs(tables: dict[str, list[dict]], out_dir: Path) -> None:
    out_dir.mkdir(parents=True, exist_ok=True)
    for name, rows in tables.items():
        path = out_dir / f"{name}.csv"
        with path.open("w", newline="", encoding="utf-8") as fh:
            writer = csv.DictWriter(fh, fieldnames=list(rows[0].keys()), lineterminator="\n")
            writer.writeheader()
            for row in rows:
                out = {}
                for key, value in row.items():
                    if key in MONEY_FIELDS:
                        out[key] = _cents(value)
                    elif isinstance(value, date):
                        out[key] = value.isoformat()
                    else:
                        out[key] = value
                writer.writerow(out)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT, help="output folder")
    parser.add_argument("--seed", type=int, default=SEED)
    args = parser.parse_args()
    tables = generate(args.seed)
    write_csvs(tables, args.out)
    for name, rows in tables.items():
        print(f"{name:<10} {len(rows):>4} rows -> {args.out / (name + '.csv')}")


if __name__ == "__main__":
    main()

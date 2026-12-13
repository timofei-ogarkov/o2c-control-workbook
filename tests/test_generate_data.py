from collections import Counter
from datetime import date, timedelta

import generate_data as gd
from conftest import ROOT, read_rows

REPORT = gd.REPORT_DATE
FIRST = REPORT - timedelta(days=gd.WINDOW_DAYS - 1)


def d(text):
    return date.fromisoformat(text)


def test_same_seed_gives_identical_files(tmp_path):
    a, b = tmp_path / "a", tmp_path / "b"
    gd.write_csvs(gd.generate(), a)
    gd.write_csvs(gd.generate(), b)
    for name in ("customers", "invoices", "payments", "credits", "disputes"):
        assert (a / f"{name}.csv").read_bytes() == (b / f"{name}.csv").read_bytes()


def test_committed_csvs_match_the_generator(data_dir):
    for name in ("customers", "invoices", "payments", "credits", "disputes"):
        assert (ROOT / "data" / f"{name}.csv").read_bytes() == (data_dir / f"{name}.csv").read_bytes(), name


def test_volumes(data_dir):
    counts = {n: len(read_rows(data_dir / f"{n}.csv"))
              for n in ("customers", "invoices", "payments", "credits", "disputes")}
    assert counts == {"customers": 30, "invoices": 250, "payments": 300, "credits": 15, "disputes": 25}


def test_ten_invoices_are_overpaid(data_dir):
    inv = {r["invoice_id"]: float(r["amount"]) for r in read_rows(data_dir / "invoices.csv")}
    for table in ("payments", "credits"):
        for r in read_rows(data_dir / f"{table}.csv"):
            inv[r["invoice_id"]] -= float(r["amount"])
    assert sum(1 for v in inv.values() if v < -0.001) == 10


def test_customer_master_is_valid(data_dir):
    rows = read_rows(data_dir / "customers.csv")
    assert len({r["customer_id"] for r in rows}) == 30
    assert {r["country"] for r in rows} == {"DE", "UK"}
    assert {int(r["terms_days"]) for r in rows} <= {30, 45, 60}


def test_invoices_are_valid(data_dir):
    customers = {r["customer_id"]: r for r in read_rows(data_dir / "customers.csv")}
    rows = read_rows(data_dir / "invoices.csv")
    assert len({r["invoice_id"] for r in rows}) == len(rows)
    for r in rows:
        assert FIRST <= d(r["invoice_date"]) <= REPORT
        assert float(r["amount"]) > 0
        assert r["currency"] == gd.CURRENCY_BY_COUNTRY[customers[r["customer_id"]]["country"]]
        assert r["status"] in {"open", "closed"}


def test_transactions_are_dated_between_invoice_and_report(data_dir):
    inv = {r["invoice_id"]: r for r in read_rows(data_dir / "invoices.csv")}
    for table, col in (("payments", "payment_date"), ("credits", "credit_date")):
        for r in read_rows(data_dir / f"{table}.csv"):
            i = inv[r["invoice_id"]]
            assert d(i["invoice_date"]) <= d(r[col]) <= REPORT
            assert r["currency"] == i["currency"]
            assert float(r["amount"]) > 0


def test_disputes_are_valid(data_dir):
    rows = read_rows(data_dir / "disputes.csv")
    assert {r["reason"] for r in rows} <= set(gd.DISPUTE_REASONS)
    assert Counter(r["status"] for r in rows) == {"open": gd.N_OPEN_DISPUTES,
                                                  "resolved": gd.N_DISPUTES - gd.N_OPEN_DISPUTES}
    assert len({r["invoice_id"] for r in rows}) == len(rows)  # one dispute per invoice
    for r in rows:
        assert d(r["opened_date"]) <= REPORT
        if r["status"] == "resolved":
            assert d(r["opened_date"]) <= d(r["resolved_date"]) <= REPORT
        else:
            assert r["resolved_date"] == ""


def test_invoices_under_open_dispute_still_have_a_balance(data_dir):
    open_disputed = {r["invoice_id"] for r in read_rows(data_dir / "disputes.csv") if r["status"] == "open"}
    status = {r["invoice_id"]: r["status"] for r in read_rows(data_dir / "invoices.csv")}
    assert all(status[i] == "open" for i in open_disputed)

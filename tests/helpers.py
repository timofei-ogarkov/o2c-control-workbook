"""Deliberately broken copies of the data, used to prove the controls can fail."""

from __future__ import annotations

import shutil
from pathlib import Path

from conftest import read_rows, write_rows


def _edit(out: Path, table: str, fn) -> None:
    path = out / f"{table}.csv"
    rows = read_rows(path)
    fn(rows)
    write_rows(path, rows)


def _first_open_invoice(out: Path) -> dict:
    return next(r for r in read_rows(out / "invoices.csv") if r["status"] == "open")


def _dup_id(rows):
    rows[1]["invoice_id"] = rows[0]["invoice_id"]


def _usd(rows):
    rows[5]["currency"] = "USD"


def _orphan(rows):
    rows[10]["invoice_id"] = "INV-99999"


def _unknown_customer(out: Path):
    target = _first_open_invoice(out)["invoice_id"]

    def fn(rows):
        for r in rows:
            if r["invoice_id"] == target:
                r["customer_id"] = "C999"
    _edit(out, "invoices", fn)


def _future(rows):
    rows[-1]["payment_date"] = "2026-12-05"


def _status_flip(out: Path):
    target = _first_open_invoice(out)["invoice_id"]

    def fn(rows):
        for r in rows:
            if r["invoice_id"] == target:
                r["status"] = "closed"
    _edit(out, "invoices", fn)


def _double_dispute(rows):
    first_open = next(r for r in rows if r["status"] == "open")
    rows.append({**first_open, "dispute_id": "DSP-999"})


# name -> (how to break the data, control number that must then FAIL)
MUTATIONS = {
    "duplicate_invoice_id": (lambda out: _edit(out, "invoices", _dup_id), 3),
    "unknown_currency": (lambda out: _edit(out, "invoices", _usd), 5),
    "orphan_payment": (lambda out: _edit(out, "payments", _orphan), 6),
    "orphan_payment_breaks_rollforward": (lambda out: _edit(out, "payments", _orphan), 1),
    "unknown_customer": (_unknown_customer, 7),
    "unknown_customer_breaks_aging": (_unknown_customer, 4),
    "future_payment": (lambda out: _edit(out, "payments", _future), 8),
    "second_open_dispute": (lambda out: _edit(out, "disputes", _double_dispute), 9),
    "ledger_status_flip": (_status_flip, 10),
}


def mutated_copy(src: Path, dst: Path, name: str) -> tuple[Path, int]:
    shutil.copytree(src, dst)
    breaker, control = MUTATIONS[name]
    breaker(dst)
    return dst, control

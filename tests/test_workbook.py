"""Workbook tests. Value checks run on a LibreOffice-recalculated copy (see conftest)."""

import pytest
from openpyxl import load_workbook

import build_workbook
import recalc
import sql_checks
from conftest import ROOT
from helpers import MUTATIONS, mutated_copy

SHEETS = {
    "Controls", "Weekly_Status", "Aging", "Collector_Queue", "Disputes", "Open_Balances",
    "Data_Params", "Data_Customers", "Data_Invoices", "Data_Payments", "Data_Credits",
    "Data_Disputes",
}


@pytest.fixture(scope="module")
def formulas(book_path):
    return load_workbook(book_path)


@pytest.fixture(scope="module")
def values(recalculated):
    return load_workbook(recalculated, data_only=True)


@pytest.fixture(scope="module")
def sql(data_dir):
    con = sql_checks.load(data_dir)
    return sql_checks.summary(con)


# --- structure (no LibreOffice needed) --------------------------------------

def test_workbook_opens_with_all_sheets(formulas):
    assert set(formulas.sheetnames) == SHEETS


def test_calculated_sheets_hold_formulas_not_values(formulas):
    ws = formulas["Open_Balances"]
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            assert isinstance(cell.value, str) and cell.value.startswith("="), cell.coordinate
    controls = formulas["Controls"]
    for r in range(6, 16):
        for col in "DFG":
            assert str(controls[f"{col}{r}"].value).startswith("="), f"{col}{r}"


def test_committed_workbook_is_the_current_build(book_path):
    """Rebuilding from the committed CSVs must reproduce output/ byte for byte."""
    assert (ROOT / "output" / "O2C_Workbook.xlsx").read_bytes() == book_path.read_bytes()


def test_collector_queue_highlights_61_plus(formulas):
    ws = formulas["Collector_Queue"]
    rules = [r for cf in ws.conditional_formatting for r in cf.rules]
    assert any(">60" in f for r in rules for f in r.formula)


# --- values after recalculation ---------------------------------------------

def test_all_ten_controls_pass(values):
    ws = values["Controls"]
    assert [ws[f"F{r}"].value for r in range(6, 16)] == [True] * 10
    assert [ws[f"G{r}"].value for r in range(6, 16)] == ["PASS"] * 10
    assert ws["D17"].value == 10 and ws["D18"].value == "ALL PASS"


def test_aging_control_row_is_true(values):
    ws = values["Aging"]
    row = next(r for r in range(1, ws.max_row + 1) if ws[f"A{r}"].value == "Control")
    assert ws[f"C{row}"].value is True


def test_no_formula_errors_anywhere(values):
    errors = [
        f"{ws.title}!{c.coordinate}={c.value}"
        for ws in values for row in ws.iter_rows() for c in row
        if isinstance(c.value, str) and c.value.startswith("#") and c.value != "#"
    ]
    assert errors == []


def test_excel_figures_match_sql(values, sql):
    ws = values["Weekly_Status"]
    kpi = {ws[f"A{r}"].value: ws[f"B{r}"].value for r in range(5, 15)}
    assert kpi["Total open AR"] == pytest.approx(sql["total_open_eur"], abs=0.005)
    assert kpi["Unapplied cash (overpayments)"] == pytest.approx(sql["unapplied_eur"], abs=0.005)
    assert kpi["Past due"] == pytest.approx(sql["past_due_eur"], abs=0.005)
    assert kpi["Open items"] == sql["open_items"]
    assert kpi["Open disputes"] == sql["open_disputes"]
    assert kpi["Collected this week"] == pytest.approx(sql["collected_week_eur"], abs=0.005)
    assert kpi["Payments received this week"] == sql["payments_week"]
    buckets = {ws[f"D{r}"].value: ws[f"E{r}"].value for r in range(5, 11)}
    for name, amount in sql["buckets"].items():
        assert buckets[name] == pytest.approx(amount, abs=0.005), name
    top10 = [ws[f"B{r}"].value for r in range(18, 28)]
    assert top10 == sql["top10"]


def test_rollforward_matches_sql(values, sql):
    ws = values["Controls"]
    rf = sql["rollforward"]
    assert ws["B20"].value == pytest.approx(rf["opening"], abs=0.005)
    assert ws["B21"].value == pytest.approx(rf["invoiced"], abs=0.005)
    assert ws["B22"].value == pytest.approx(rf["paid"], abs=0.005)
    assert ws["B23"].value == pytest.approx(rf["credited"], abs=0.005)
    assert ws["B25"].value == pytest.approx(rf["closing_per_ledger"], abs=0.005)


def test_open_balance_statuses_match_sql(values, sql):
    ws = values["Open_Balances"]
    counts = {}
    for r in range(2, ws.max_row + 1):
        counts[ws[f"U{r}"].value] = counts.get(ws[f"U{r}"].value, 0) + 1
    assert counts == sql["status_counts"]
    assert set(counts) == {"Paid", "Partial", "Open", "Disputed"}


def test_collector_queue_is_sorted_oldest_bucket_then_largest(values, sql):
    ws = values["Collector_Queue"]
    order = {"Current": 0, "1-30": 1, "31-60": 2, "61-90": 3, "90+": 4}
    rows = []
    for r in range(6, ws.max_row + 1):
        if ws[f"A{r}"].value in (None, ""):
            break
        rows.append((order[ws[f"G{r}"].value], ws[f"J{r}"].value))
    assert len(rows) == sql["open_items"]
    assert rows == sorted(rows, key=lambda x: (-x[0], -x[1]))


# --- controls must be able to fail ---------------------------------------------

@pytest.mark.parametrize("mutation", sorted(MUTATIONS))
def test_broken_data_shows_fail_in_workbook(need_libreoffice, data_dir, tmp_path, mutation):
    broken, control = mutated_copy(data_dir, tmp_path / "data", mutation)
    book = build_workbook.build(broken, tmp_path / "book.xlsx")
    ws = load_workbook(recalc.recalculate(book, tmp_path / "recalc"), data_only=True)["Controls"]
    assert ws[f"G{5 + control}"].value == "FAIL"
    assert ws["D18"].value == "CHECK FAILURES"
    # Excel and SQL agree on which controls fail.
    sql_fail = {c["number"] for c in sql_checks.controls(sql_checks.load(broken)) if not c["passed"]}
    xl_fail = {r - 5 for r in range(6, 16) if ws[f"G{r}"].value == "FAIL"}
    assert xl_fail == sql_fail

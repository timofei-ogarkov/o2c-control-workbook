"""Build output/O2C_Workbook.xlsx from the CSVs in ./data.

Only the Data_* sheets hold typed-in values (the CSV rows plus a few
parameters). Every other number in the workbook is an Excel formula, so the
book recalculates when the data changes and a reviewer can trace each figure.

Functions used: SUMIFS, COUNTIF(S), INDEX/MATCH, IF, MAX, LARGE, SUMPRODUCT,
EOMONTH. INDEX/MATCH is used instead of XLOOKUP so the book also calculates
in older Excel versions and in LibreOffice 24.2 (used for the automated check).
"""

from __future__ import annotations

import argparse
import csv
import re
import zipfile
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.workbook.properties import CalcProperties
from openpyxl.worksheet.table import Table, TableStyleInfo

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_DATA = ROOT / "data"
DEFAULT_OUT = ROOT / "output" / "O2C_Workbook.xlsx"

REPORT_DATE = date(2026, 11, 30)
FX_TO_EUR = {"EUR": 1.0, "GBP": 1.15}  # fixed month-end rate, an assumption
BUCKETS = ["Current", "1-30", "31-60", "61-90", "90+"]
FIXED_STAMP = f"{REPORT_DATE.isoformat()}T00:00:00Z"
TOL = "0.005"  # half a cent: tolerance for comparing money totals

# Styles
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
CALC_HEAD_FILL = PatternFill("solid", fgColor="5B6F8F")
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")
TOTAL_FILL = PatternFill("solid", fgColor="D9E1F2")
RED_FILL = PatternFill("solid", fgColor="F8CBAD")
GREEN_FILL = PatternFill("solid", fgColor="C6EFCE")
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
WHITE_BOLD = Font(bold=True, color="FFFFFF")
BOLD = Font(bold=True)
TITLE = Font(bold=True, size=14)
THIN_TOP = Border(top=Side(style="thin"))
MONEY = "#,##0.00"
DATE = "yyyy-mm-dd"


# --------------------------------------------------------------------------
# helpers
# --------------------------------------------------------------------------
def read_csv(path: Path) -> list[dict]:
    with path.open(newline="", encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def to_date(text: str):
    return date.fromisoformat(text) if text else None


def col_range(sheet: str, col: str, first: int, last: int) -> str:
    return f"{sheet}!${col}${first}:${col}${last}"


def header_row(ws, row: int, names: list[str], calc_from: int | None = None, col0: int = 1):
    """Write a header row. Columns from `calc_from` (1-based) get the calc colour."""
    for i, name in enumerate(names, start=col0):
        cell = ws.cell(row=row, column=i, value=name)
        cell.font = WHITE_BOLD
        is_calc = calc_from is not None and i >= calc_from
        cell.fill = CALC_HEAD_FILL if is_calc else HEAD_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)


def widths(ws, spec: dict[str, float]):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w


def add_table(ws, name: str, ref: str):
    table = Table(displayName=name, ref=ref)
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight9", showRowStripes=True)
    ws.add_table(table)


def title(ws, text: str, subtitle: str | None = None):
    ws["A1"] = text
    ws["A1"].font = TITLE
    if subtitle:
        ws["A2"] = subtitle
        ws["A2"].font = Font(italic=True, color="595959")


# --------------------------------------------------------------------------
# workbook
# --------------------------------------------------------------------------
class Builder:
    def __init__(self, data_dir: Path):
        self.customers = read_csv(data_dir / "customers.csv")
        self.invoices = read_csv(data_dir / "invoices.csv")
        self.payments = read_csv(data_dir / "payments.csv")
        self.credits = read_csv(data_dir / "credits.csv")
        self.disputes = read_csv(data_dir / "disputes.csv")

        # Last data row on each Data_ sheet (header is row 1).
        self.n_cust = len(self.customers) + 1
        self.n_inv = len(self.invoices) + 1
        self.n_pay = len(self.payments) + 1
        self.n_cred = len(self.credits) + 1
        self.n_disp = len(self.disputes) + 1

        self.wb = Workbook()
        self.wb.remove(self.wb.active)
        # Sheet order: what a reviewer opens first comes first.
        for name in [
            "Controls", "Weekly_Status", "Aging", "Collector_Queue", "Disputes",
            "Open_Balances", "Data_Params", "Data_Customers", "Data_Invoices",
            "Data_Payments", "Data_Credits", "Data_Disputes",
        ]:
            self.wb.create_sheet(name)

    # Range shortcuts -------------------------------------------------------
    def inv(self, col):
        return col_range("Data_Invoices", col, 2, self.n_inv)

    def pay(self, col):
        return col_range("Data_Payments", col, 2, self.n_pay)

    def cred(self, col):
        return col_range("Data_Credits", col, 2, self.n_cred)

    def disp(self, col):
        return col_range("Data_Disputes", col, 2, self.n_disp)

    def cust(self, col):
        return col_range("Data_Customers", col, 2, self.n_cust)

    def ob(self, col):
        # Open_Balances has one row per invoice, same row numbers as Data_Invoices.
        return col_range("Open_Balances", col, 2, self.n_inv)

    def define(self, name: str, ref: str):
        self.wb.defined_names[name] = DefinedName(name, attr_text=ref)

    # Data sheets ---------------------------------------------------------
    def data_params(self):
        ws = self.wb["Data_Params"]
        header_row(ws, 1, ["parameter", "value", "comment"])
        rows = [
            ("report_date", REPORT_DATE, "Fixed reporting date (month end)"),
            ("prior_month_end", "=EOMONTH(B2,-1)", "Opening balance date for the roll-forward"),
            ("week_start", "=B2-6", "First day of the reporting week"),
            ("reporting_currency", "EUR", "All totals are shown in EUR"),
        ]
        for r, (name, value, comment) in enumerate(rows, start=2):
            ws.cell(row=r, column=1, value=name)
            ws.cell(row=r, column=2, value=value).fill = INPUT_FILL
            ws.cell(row=r, column=3, value=comment)
        for r in (2, 3, 4):
            ws.cell(row=r, column=2).number_format = DATE
        ws["B3"].fill = PatternFill(fill_type=None)
        ws["B4"].fill = PatternFill(fill_type=None)

        header_row(ws, 1, ["currency", "rate_to_EUR"], col0=5)
        for r, (ccy, rate) in enumerate(FX_TO_EUR.items(), start=2):
            ws.cell(row=r, column=5, value=ccy)
            ws.cell(row=r, column=6, value=rate).fill = INPUT_FILL
        header_row(ws, 1, ["bucket_no", "bucket"], col0=8)
        for r, name in enumerate(BUCKETS, start=2):
            ws.cell(row=r, column=8, value=r - 2)
            ws.cell(row=r, column=9, value=name)
        ws["A8"] = "Yellow cells are inputs. Everything outside the Data_ sheets is a formula."
        ws["A8"].font = Font(italic=True)
        widths(ws, {"A": 20, "B": 13, "C": 42, "E": 10, "F": 12, "H": 10, "I": 10})

        self.define("ReportDate", "Data_Params!$B$2")
        self.define("PriorMonthEnd", "Data_Params!$B$3")
        self.define("WeekStart", "Data_Params!$B$4")
        self.define("FX_Ccy", f"Data_Params!$E$2:$E${1 + len(FX_TO_EUR)}")
        self.define("FX_Rate", f"Data_Params!$F$2:$F${1 + len(FX_TO_EUR)}")
        self.define("BucketNames", f"Data_Params!$I$2:$I${1 + len(BUCKETS)}")

    def _money_table(self, ws, rows, cols, money_cols, date_cols, calc_cols, table_name):
        """Write raw rows + calculated fx_rate / amount_eur columns."""
        n_raw = len(cols)
        all_cols = cols + calc_cols
        header_row(ws, 1, all_cols, calc_from=n_raw + 1)
        ccy_col = get_column_letter(cols.index("currency") + 1)
        amt_col = get_column_letter(cols.index("amount") + 1)
        fx_col = get_column_letter(n_raw + 1)
        for r, row in enumerate(rows, start=2):
            for c, key in enumerate(cols, start=1):
                value = row[key]
                if key in money_cols:
                    value = float(value)
                elif key in date_cols:
                    value = to_date(value)
                cell = ws.cell(row=r, column=c, value=value)
                if key in money_cols:
                    cell.number_format = MONEY
                elif key in date_cols:
                    cell.number_format = DATE
            ws.cell(row=r, column=n_raw + 1,
                    value=f"=INDEX(FX_Rate,MATCH({ccy_col}{r},FX_Ccy,0))").number_format = "0.0000"
            ws.cell(row=r, column=n_raw + 2,
                    value=f"={amt_col}{r}*{fx_col}{r}").number_format = MONEY
        last = len(rows) + 1
        add_table(ws, table_name, f"A1:{get_column_letter(len(all_cols))}{last}")
        ws.freeze_panes = "A2"

    def data_sheets(self):
        ws = self.wb["Data_Customers"]
        cols = ["customer_id", "name", "country", "terms_days"]
        header_row(ws, 1, cols)
        for r, row in enumerate(self.customers, start=2):
            ws.cell(row=r, column=1, value=row["customer_id"])
            ws.cell(row=r, column=2, value=row["name"])
            ws.cell(row=r, column=3, value=row["country"])
            ws.cell(row=r, column=4, value=int(row["terms_days"]))
        add_table(ws, "tblCustomers", f"A1:D{self.n_cust}")
        ws.freeze_panes = "A2"
        widths(ws, {"A": 12, "B": 30, "C": 9, "D": 11})

        ws = self.wb["Data_Invoices"]
        self._money_table(
            ws, self.invoices,
            ["invoice_id", "customer_id", "invoice_date", "amount", "currency", "status"],
            {"amount"}, {"invoice_date"}, ["fx_rate", "amount_eur"], "tblInvoices",
        )
        widths(ws, {"A": 12, "B": 12, "C": 12, "D": 12, "E": 10, "F": 9, "G": 9, "H": 12})

        ws = self.wb["Data_Payments"]
        self._money_table(
            ws, self.payments,
            ["payment_id", "invoice_id", "payment_date", "amount", "currency"],
            {"amount"}, {"payment_date"}, ["fx_rate", "amount_eur"], "tblPayments",
        )
        widths(ws, {"A": 12, "B": 12, "C": 13, "D": 12, "E": 10, "F": 9, "G": 12})

        ws = self.wb["Data_Credits"]
        self._money_table(
            ws, self.credits,
            ["credit_id", "invoice_id", "credit_date", "amount", "currency", "reason"],
            {"amount"}, {"credit_date"}, ["fx_rate", "amount_eur"], "tblCredits",
        )
        widths(ws, {"A": 11, "B": 12, "C": 12, "D": 12, "E": 10, "F": 20, "G": 9, "H": 12})

        ws = self.wb["Data_Disputes"]
        cols = ["dispute_id", "invoice_id", "reason", "status", "opened_date", "resolved_date"]
        header_row(ws, 1, cols)
        for r, row in enumerate(self.disputes, start=2):
            for c, key in enumerate(cols, start=1):
                value = row[key]
                if key.endswith("_date"):
                    value = to_date(value)
                cell = ws.cell(row=r, column=c, value=value)
                if key.endswith("_date"):
                    cell.number_format = DATE
        add_table(ws, "tblDisputes", f"A1:F{self.n_disp}")
        ws.freeze_panes = "A2"
        widths(ws, {"A": 11, "B": 12, "C": 11, "D": 10, "E": 13, "F": 13})

    # Open balances ---------------------------------------------------------
    OB_COLS = [
        "invoice_id", "customer_id", "customer_name", "invoice_date", "terms_days",
        "due_date", "currency", "amount", "paid", "credited", "net_balance",
        "open_balance", "unapplied_cash", "fx_rate", "open_eur", "net_eur",
        "days_past_due", "bucket_no", "bucket", "open_dispute", "status",
        "ledger_status", "queue_key",
    ]

    def open_balances(self):
        ws = self.wb["Open_Balances"]
        header_row(ws, 1, self.OB_COLS)
        cid, cname, cterms = self.cust("A"), self.cust("B"), self.cust("D")
        for r in range(2, self.n_inv + 1):
            f = {
                "A": f"=Data_Invoices!A{r}",
                "B": f"=Data_Invoices!B{r}",
                "C": f"=INDEX({cname},MATCH(B{r},{cid},0))",
                "D": f"=Data_Invoices!C{r}",
                "E": f"=INDEX({cterms},MATCH(B{r},{cid},0))",
                "F": f"=D{r}+E{r}",
                "G": f"=Data_Invoices!E{r}",
                "H": f"=Data_Invoices!D{r}",
                "I": f"=SUMIFS({self.pay('D')},{self.pay('B')},A{r})",
                "J": f"=SUMIFS({self.cred('D')},{self.cred('B')},A{r})",
                # Source amounts have two decimals, so rounding the difference
                # to cents removes floating-point dust without changing value.
                "K": f"=ROUND(H{r}-I{r}-J{r},2)",
                "L": f"=MAX(K{r},0)",
                "M": f"=MAX(-K{r},0)",
                "N": f"=Data_Invoices!G{r}",
                "O": f"=L{r}*N{r}",
                "P": f"=K{r}*N{r}",
                "Q": f"=ReportDate-F{r}",
                "R": f"=IF(Q{r}<=0,0,IF(Q{r}<=30,1,IF(Q{r}<=60,2,IF(Q{r}<=90,3,4))))",
                "S": f'=IF(L{r}=0,"",INDEX(BucketNames,R{r}+1))',
                "T": f'=IF(COUNTIFS({self.disp("B")},A{r},{self.disp("D")},"open")>0,"Y","N")',
                "U": f'=IF(L{r}=0,"Paid",IF(T{r}="Y","Disputed",IF(I{r}+J{r}>0,"Partial","Open")))',
                "V": f"=Data_Invoices!F{r}",
                # Sort key for the collector queue: oldest bucket first, then
                # largest EUR amount; ROW()/10^6 makes every key unique.
                "W": f'=IF(L{r}>0,R{r}*10^8+O{r}+ROW()/10^6,"")',
            }
            for col, formula in f.items():
                ws[f"{col}{r}"] = formula
            for col in ("D", "F"):
                ws[f"{col}{r}"].number_format = DATE
            for col in ("H", "I", "J", "K", "L", "M", "O", "P"):
                ws[f"{col}{r}"].number_format = MONEY
            ws[f"N{r}"].number_format = "0.0000"
            ws[f"W{r}"].number_format = "0.000000"
        last = get_column_letter(len(self.OB_COLS))
        add_table(ws, "tblOpenBalances", f"A1:{last}{self.n_inv}")
        ws.freeze_panes = "B2"
        widths(ws, {get_column_letter(i): 12 for i in range(1, len(self.OB_COLS) + 1)})
        widths(ws, {"C": 28, "W": 16})
        ws.column_dimensions["W"].hidden = True  # helper column
        rng = f"A2:{last}{self.n_inv}"
        ws.conditional_formatting.add(rng, FormulaRule(formula=['$U2="Disputed"'], fill=AMBER_FILL))

    # Aging ---------------------------------------------------------------
    def aging(self):
        ws = self.wb["Aging"]
        title(ws, "AR aging by customer (EUR)",
              "Days past due counted from the due date. Disputed items are set aside "
              "in their own column, whatever their age.")
        ws["A3"] = "As of"
        ws["B3"] = "=ReportDate"
        ws["B3"].number_format = DATE
        head = ["customer_id", "customer_name"] + BUCKETS + ["Disputed", "Total", "rank_key"]
        header_row(ws, 5, head)
        first = 6
        last = first + len(self.customers) - 1
        self.aging_rows = (first, last)
        ob_eur, ob_cust, ob_bucket, ob_disp = self.ob("O"), self.ob("B"), self.ob("S"), self.ob("T")
        for i, r in enumerate(range(first, last + 1), start=2):
            ws[f"A{r}"] = f"=Data_Customers!A{i}"
            ws[f"B{r}"] = f"=Data_Customers!B{i}"
            for j, _ in enumerate(BUCKETS):
                c = get_column_letter(3 + j)
                ws[f"{c}{r}"] = (
                    f'=SUMIFS({ob_eur},{ob_cust},$A{r},{ob_bucket},{c}$5,{ob_disp},"N")'
                )
            ws[f"H{r}"] = f'=SUMIFS({ob_eur},{ob_cust},$A{r},{ob_disp},"Y")'
            ws[f"I{r}"] = f"=SUM(C{r}:H{r})"
            ws[f"J{r}"] = f"=I{r}+ROW()/10^6"
            for c in "CDEFGHI":
                ws[f"{c}{r}"].number_format = MONEY
        tot = last + 1
        self.aging_total_row = tot
        ws[f"A{tot}"] = "Total"
        ws[f"A{tot + 1}"] = "% of total"
        for c in "CDEFGHI":
            ws[f"{c}{tot}"] = f"=SUM({c}{first}:{c}{last})"
            ws[f"{c}{tot}"].number_format = MONEY
            ws[f"{c}{tot + 1}"] = f"=IF($I${tot}=0,0,{c}{tot}/$I${tot})"
            ws[f"{c}{tot + 1}"].number_format = "0.0%"
        for c in "ABCDEFGHI":
            ws[f"{c}{tot}"].font = BOLD
            ws[f"{c}{tot}"].fill = TOTAL_FILL
            ws[f"{c}{tot}"].border = THIN_TOP

        memo = tot + 3
        ws[f"A{memo}"] = "Memo: disputed amount by age"
        ws[f"A{memo}"].font = BOLD
        for j, _ in enumerate(BUCKETS):
            c = get_column_letter(3 + j)
            ws[f"{c}{memo}"] = f'=SUMIFS({ob_eur},{ob_bucket},{c}$5,{ob_disp},"Y")'
            ws[f"{c}{memo}"].number_format = MONEY
        ws[f"H{memo}"] = f"=SUM(C{memo}:G{memo})"
        ws[f"H{memo}"].number_format = MONEY

        chk = memo + 2
        self.aging_check_cell = f"Aging!$I${chk}"
        ws[f"A{chk}"] = "Control"
        ws[f"A{chk}"].font = BOLD
        ws[f"B{chk}"] = "Buckets + Disputed = total open balances"
        ws[f"I{chk}"] = f"=ABS(SUM(C{tot}:H{tot})-SUM({ob_eur}))<{TOL}"
        ws[f"I{chk}"].font = BOLD
        ws.conditional_formatting.add(f"I{chk}", CellIsRule(operator="equal", formula=["TRUE"], fill=GREEN_FILL))
        ws.conditional_formatting.add(f"I{chk}", CellIsRule(operator="equal", formula=["FALSE"], fill=RED_FILL))

        ws.freeze_panes = "C6"
        widths(ws, {"A": 12, "B": 30, "C": 13, "D": 13, "E": 13, "F": 13, "G": 13, "H": 13, "I": 14, "J": 10})
        ws.column_dimensions["J"].hidden = True  # helper for the top-10 list

    # Collector queue -------------------------------------------------------
    def collector_queue(self):
        ws = self.wb["Collector_Queue"]
        title(ws, "Collector queue",
              "Open items sorted by age bucket (oldest first), then by EUR amount. "
              "Rows 61+ days past due are highlighted. Yellow columns are for the collector.")
        ws["A3"] = "Open items"
        ws["B3"] = f'=COUNTIF({self.ob("L")},">0")'
        ws["B3"].font = BOLD
        head = ["rank", "invoice_id", "customer_id", "customer_name", "due_date",
                "days_past_due", "bucket", "currency", "open_balance", "open_eur",
                "dispute", "next_action", "last_contact", "notes", "ob_row"]
        header_row(ws, 5, head)
        for c in ("M5", "N5"):
            ws[c].fill = PatternFill("solid", fgColor="BF8F00")
        key = self.ob("W")
        src = {  # queue column -> Open_Balances column
            "B": "A", "C": "B", "D": "C", "E": "F", "F": "Q", "G": "S",
            "H": "G", "I": "L", "J": "O", "K": "T",
        }
        first = 6
        last = first + len(self.invoices) - 1
        self.queue_rows = (first, last)
        for r in range(first, last + 1):
            ws[f"A{r}"] = f'=IF(ROW()-{first - 1}>$B$3,"",ROW()-{first - 1})'
            ws[f"O{r}"] = f'=IF(A{r}="","",MATCH(LARGE({key},A{r}),{key},0))'
            for qc, oc in src.items():
                ws[f"{qc}{r}"] = f'=IF($O{r}="","",INDEX({self.ob(oc)},$O{r}))'
            ws[f"L{r}"] = (
                f'=IF($O{r}="","",IF(K{r}="Y","Hold dunning: resolve dispute",'
                f'IF(F{r}>90,"Final notice + credit hold review",'
                f'IF(F{r}>60,"Call + second reminder",'
                f'IF(F{r}>30,"Call customer",'
                f'IF(F{r}>0,"Reminder email","Not due: monitor"))))))'
            )
            ws[f"E{r}"].number_format = DATE
            ws[f"I{r}"].number_format = MONEY
            ws[f"J{r}"].number_format = MONEY
            ws[f"M{r}"].number_format = DATE
            ws[f"M{r}"].fill = INPUT_FILL
            ws[f"N{r}"].fill = INPUT_FILL
        ws.conditional_formatting.add(
            f"A{first}:L{last}",
            FormulaRule(formula=[f"AND(ISNUMBER($F{first}),$F{first}>60)"], fill=RED_FILL),
        )
        ws.freeze_panes = "C6"
        widths(ws, {"A": 6, "B": 12, "C": 11, "D": 28, "E": 11, "F": 9, "G": 9, "H": 9,
                    "I": 13, "J": 13, "K": 8, "L": 30, "M": 13, "N": 30, "O": 8})
        ws.column_dimensions["O"].hidden = True
        ws.auto_filter.ref = f"A5:N{last}"

    # Disputes -------------------------------------------------------------
    def disputes_sheet(self):
        ws = self.wb["Disputes"]
        title(ws, "Dispute tracker",
              "The full open balance of an invoice with an open dispute is shown as "
              "disputed and kept out of the aging buckets.")
        head = ["dispute_id", "invoice_id", "customer_id", "customer_name", "reason",
                "status", "opened_date", "resolved_date", "age_days",
                "invoice_open_eur", "disputed_open_eur", "invoice_bucket"]
        header_row(ws, 4, head)
        first = 5
        last = first + len(self.disputes) - 1
        self.disp_rows = (first, last)
        ob_id = self.ob("A")
        for i, r in enumerate(range(first, last + 1), start=2):
            ws[f"A{r}"] = f"=Data_Disputes!A{i}"
            ws[f"B{r}"] = f"=Data_Disputes!B{i}"
            ws[f"C{r}"] = f"=INDEX({self.ob('B')},MATCH(B{r},{ob_id},0))"
            ws[f"D{r}"] = f"=INDEX({self.ob('C')},MATCH(B{r},{ob_id},0))"
            ws[f"E{r}"] = f"=Data_Disputes!C{i}"
            ws[f"F{r}"] = f"=Data_Disputes!D{i}"
            ws[f"G{r}"] = f"=Data_Disputes!E{i}"
            ws[f"H{r}"] = f'=IF(Data_Disputes!F{i}="","",Data_Disputes!F{i})'
            ws[f"I{r}"] = f'=IF(F{r}="open",ReportDate-G{r},H{r}-G{r})'
            ws[f"J{r}"] = f"=INDEX({self.ob('O')},MATCH(B{r},{ob_id},0))"
            ws[f"K{r}"] = f'=IF(F{r}="open",J{r},0)'
            ws[f"L{r}"] = f"=INDEX({self.ob('S')},MATCH(B{r},{ob_id},0))"
            for c in "GH":
                ws[f"{c}{r}"].number_format = DATE
            for c in "JK":
                ws[f"{c}{r}"].number_format = MONEY
        ws.conditional_formatting.add(
            f"A{first}:L{last}", FormulaRule(formula=[f'$F{first}="open"'], fill=AMBER_FILL)
        )

        # Summary by reason
        header_row(ws, 4, ["reason", "open", "resolved", "open_amount_eur", "avg_age_open"], col0=14)
        reasons = ["price", "quantity", "delivery", "duplicate"]
        rr = f"$E${first}:$E${last}"
        st = f"$F${first}:$F${last}"
        amt = f"$K${first}:$K${last}"
        age = f"$I${first}:$I${last}"
        for k, reason in enumerate(reasons, start=5):
            ws[f"N{k}"] = reason
            ws[f"O{k}"] = f'=COUNTIFS({rr},N{k},{st},"open")'
            ws[f"P{k}"] = f'=COUNTIFS({rr},N{k},{st},"resolved")'
            ws[f"Q{k}"] = f'=SUMIFS({amt},{rr},N{k},{st},"open")'
            ws[f"R{k}"] = f'=IF(O{k}=0,"",SUMIFS({age},{rr},N{k},{st},"open")/O{k})'
            ws[f"Q{k}"].number_format = MONEY
            ws[f"R{k}"].number_format = "0"
        t = 5 + len(reasons)
        ws[f"N{t}"] = "Total"
        for c in "OPQ":
            ws[f"{c}{t}"] = f"=SUM({c}5:{c}{t - 1})"
            ws[f"{c}{t}"].font = BOLD
            ws[f"{c}{t}"].fill = TOTAL_FILL
        ws[f"Q{t}"].number_format = MONEY
        ws[f"R{t}"] = f'=IF(O{t}=0,"",SUMIFS({age},{st},"open")/O{t})'
        ws[f"R{t}"].number_format = "0"
        ws[f"N{t}"].font = BOLD
        self.disp_total_cell = f"Disputes!$Q${t}"
        ws.freeze_panes = "B5"
        widths(ws, {"A": 11, "B": 12, "C": 11, "D": 28, "E": 10, "F": 9, "G": 12, "H": 12,
                    "I": 9, "J": 14, "K": 15, "L": 12, "M": 3, "N": 11, "O": 7, "P": 9,
                    "Q": 16, "R": 12})

    # Weekly status ---------------------------------------------------------
    def weekly_status(self):
        ws = self.wb["Weekly_Status"]
        title(ws, "Weekly AR status (EUR)")
        ws["A2"] = "Week from"
        ws["B2"] = "=WeekStart"
        ws["A3"] = "Week to (report date)"
        ws["B3"] = "=ReportDate"
        ws["B2"].number_format = DATE
        ws["B3"].number_format = DATE

        a_first, a_last = self.aging_rows
        tot = self.aging_total_row
        ob = self.ob
        kpis = [
            ("Total open AR", f"=SUM({ob('O')})", MONEY),
            ("Unapplied cash (overpayments)", f"=SUMPRODUCT({ob('M')},{ob('N')})", MONEY),
            ("Net AR (ledger balance)", "=B5-B6", MONEY),
            ("Past due", f'=SUMIFS({ob("O")},{ob("Q")},">0")', MONEY),
            ("Past due %", "=IF(B5=0,0,B8/B5)", "0.0%"),
            ("Open items", f'=COUNTIF({ob("L")},">0")', "0"),
            ("Open disputes", f'=COUNTIF({self.disp("D")},"open")', "0"),
            ("Disputed amount", f"=Aging!H{tot}", MONEY),
            ("Collected this week",
             f'=SUMIFS({self.pay("G")},{self.pay("C")},">="&WeekStart,{self.pay("C")},"<="&ReportDate)', MONEY),
            ("Payments received this week",
             f'=COUNTIFS({self.pay("C")},">="&WeekStart,{self.pay("C")},"<="&ReportDate)', "0"),
        ]
        header_row(ws, 4, ["KPI", "value"])
        for r, (label, formula, fmt) in enumerate(kpis, start=5):
            ws[f"A{r}"] = label
            ws[f"B{r}"] = formula
            ws[f"B{r}"].number_format = fmt

        # By bucket
        header_row(ws, 4, ["bucket", "amount_eur", "share"], col0=4)
        labels = BUCKETS + ["Disputed", "Total"]
        for k, label in enumerate(labels):
            r = 5 + k
            src_col = get_column_letter(3 + k)  # Aging C..I
            ws[f"D{r}"] = label
            ws[f"E{r}"] = f"=Aging!{src_col}{tot}"
            ws[f"F{r}"] = f"=IF($E${5 + len(labels) - 1}=0,0,E{r}/$E${5 + len(labels) - 1})"
            ws[f"E{r}"].number_format = MONEY
            ws[f"F{r}"].number_format = "0.0%"
        for c in "DEF":
            ws[f"{c}{5 + len(labels) - 1}"].font = BOLD
            ws[f"{c}{5 + len(labels) - 1}"].fill = TOTAL_FILL

        # Top 10 debtors
        top = 17
        ws[f"A{top - 1}"] = "Top 10 debtors"
        ws[f"A{top - 1}"].font = BOLD
        header_row(ws, top, ["rank", "customer_id", "customer_name", "total_open_eur",
                             "90+_eur", "disputed_eur", "aging_row"])
        key = f"Aging!$J${a_first}:$J${a_last}"
        for k in range(1, 11):
            r = top + k
            ws[f"A{r}"] = k
            ws[f"A{r}"].alignment = Alignment(horizontal="center")
            ws[f"G{r}"] = f"=MATCH(LARGE({key},A{r}),{key},0)"
            for c, src in (("B", "A"), ("C", "B"), ("D", "I"), ("E", "G"), ("F", "H")):
                ws[f"{c}{r}"] = f"=INDEX(Aging!${src}${a_first}:${src}${a_last},$G{r})"
            for c in "DEF":
                ws[f"{c}{r}"].number_format = MONEY
        ws.column_dimensions["G"].hidden = True
        widths(ws, {"A": 30, "B": 14, "C": 30, "D": 15, "E": 14, "F": 14})

    # Controls ---------------------------------------------------------------
    def controls(self):
        ws = self.wb["Controls"]
        title(ws, "Controls", "Each control is a formula. PASS means the check holds on the current data.")
        ws["A3"] = "As of"
        ws["B3"] = "=ReportDate"
        ws["B3"].number_format = DATE

        # Roll-forward block, used by control 1.
        rf = 20
        ws[f"B{rf - 1}"] = "AR roll-forward for the month (EUR)"
        ws[f"B{rf - 1}"].font = BOLD
        inv_eur, inv_d = self.inv("H"), self.inv("C")
        pay_eur, pay_d = self.pay("G"), self.pay("C")
        cred_eur, cred_d = self.cred("H"), self.cred("C")
        upto = '"<="&PriorMonthEnd'
        after = '">"&PriorMonthEnd'
        tonow = '"<="&ReportDate'
        rows = [
            ("Opening AR at prior month end",
             f"=SUMIFS({inv_eur},{inv_d},{upto})-SUMIFS({pay_eur},{pay_d},{upto})"
             f"-SUMIFS({cred_eur},{cred_d},{upto})"),
            ("+ Invoices issued in the month",
             f"=SUMIFS({inv_eur},{inv_d},{after},{inv_d},{tonow})"),
            ("- Payments received in the month",
             f"=SUMIFS({pay_eur},{pay_d},{after},{pay_d},{tonow})"),
            ("- Credit notes issued in the month",
             f"=SUMIFS({cred_eur},{cred_d},{after},{cred_d},{tonow})"),
            ("Expected closing AR", f"=D{rf}+D{rf + 1}-D{rf + 2}-D{rf + 3}"),
            ("Closing AR per Open_Balances (sum of net balances)", f"=SUM({self.ob('P')})"),
            ("Difference", f"=D{rf + 4}-D{rf + 5}"),
        ]
        for k, (label, formula) in enumerate(rows):
            ws[f"C{rf + k}"] = label
            ws[f"D{rf + k}"] = formula
            ws[f"D{rf + k}"].number_format = MONEY
        for c in "CD":
            ws[f"{c}{rf + 4}"].font = BOLD
            ws[f"{c}{rf + 4}"].border = THIN_TOP
        diff = f"D{rf + 6}"

        tot = self.aging_total_row
        a_first, a_last = self.aging_rows
        d_first, d_last = self.disp_rows
        inv_ids, cust_ids = self.inv("A"), self.cust("A")
        ccy_ranges = [self.inv("E"), self.pay("E"), self.cred("E")]
        ccy_bad = "+".join(
            f'(COUNTA({r})-COUNTIF({r},"EUR")-COUNTIF({r},"GBP"))' for r in ccy_ranges
        )
        orphan = "+".join(
            f"SUMPRODUCT(--(COUNTIF({inv_ids},{r})=0))"
            for r in (self.pay("B"), self.cred("B"), self.disp("B"))
        )
        future = "+".join(
            f'COUNTIF({r},">"&ReportDate)' for r in (inv_d, pay_d, cred_d, self.disp("E"))
        )
        money_test = f"ABS(D{{r}})<{TOL}"
        zero_test = "D{r}=0"
        controls = [
            ("AR roll-forward",
             "Opening + invoices - payments - credits = closing net AR per Open_Balances",
             f"={diff}", "0.00", money_test),
            ("No negative open balances",
             "Open balance and unapplied cash columns are never below zero (overpayments go to unapplied cash)",
             f'=COUNTIF({self.ob("L")},"<0")+COUNTIF({self.ob("M")},"<0")', "0", zero_test),
            ("Unique invoice IDs",
             "Number of invoice rows whose ID appears more than once",
             f"=SUMPRODUCT(--(COUNTIF({inv_ids},{inv_ids})>1))", "0", zero_test),
            ("Aging ties to open balances",
             "Sum of aging buckets + disputed column minus total open balance",
             f"=SUM(Aging!C{tot}:H{tot})-SUM({self.ob('O')})", "0.00", money_test),
            ("Currency is EUR or GBP",
             "Invoice, payment and credit rows with any other currency code",
             f"={ccy_bad}", "0", zero_test),
            ("Transactions link to an invoice",
             "Payments, credits and disputes whose invoice_id is not in Data_Invoices",
             f"={orphan}", "0", zero_test),
            ("Customers exist in master data",
             "Invoices whose customer_id is not in Data_Customers",
             f"=SUMPRODUCT(--(COUNTIF({cust_ids},{self.inv('B')})=0))", "0", zero_test),
            ("No future-dated entries",
             "Invoices, payments, credits or disputes dated after the report date",
             f"={future}", "0", zero_test),
            ("Disputed amount ties out",
             "Open disputed amount in the dispute tracker minus Disputed column on Aging",
             f"={self.disp_total_cell}-Aging!H{tot}", "0.00", money_test),
            ("Ledger status matches balance",
             "Invoices marked closed with a balance, or marked open with nothing to collect",
             f'=COUNTIFS({self.ob("V")},"closed",{self.ob("L")},">0")'
             f'+COUNTIFS({self.ob("V")},"open",{self.ob("L")},0)', "0", zero_test),
        ]
        header_row(ws, 5, ["#", "control", "what it checks", "value", "expected", "passed", "result"])
        first = 6
        for k, (name, desc, formula, expected, test) in enumerate(controls):
            r = first + k
            ws[f"A{r}"] = k + 1
            ws[f"B{r}"] = name
            ws[f"C{r}"] = desc
            ws[f"D{r}"] = formula
            ws[f"D{r}"].number_format = MONEY if expected == "0.00" else "0"
            ws[f"E{r}"] = expected
            # IFERROR: a broken input (e.g. #N/A from an unknown currency) must show FAIL.
            ws[f"F{r}"] = f"=IFERROR({test.format(r=r)},FALSE)"
            ws[f"G{r}"] = f'=IF(F{r},"PASS","FAIL")'
            ws[f"G{r}"].font = BOLD
            for c in "ABCDEFG":
                ws[f"{c}{r}"].alignment = Alignment(
                    wrap_text=(c == "C"), vertical="top",
                    horizontal="right" if c == "E" else None)
        last = first + len(controls) - 1
        self.controls_rows = (first, last)
        s = last + 2
        ws[f"B{s}"] = "Controls passed"
        ws[f"D{s}"] = f'=COUNTIF(G{first}:G{last},"PASS")'
        ws[f"E{s}"] = f"of {len(controls)}"
        ws[f"B{s + 1}"] = "Overall"
        ws[f"D{s + 1}"] = f'=IF(D{s}={len(controls)},"ALL PASS","CHECK FAILURES")'
        for c in (f"B{s}", f"D{s}", f"B{s + 1}", f"D{s + 1}"):
            ws[c].font = BOLD
        rng = f"G{first}:G{last}"
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"PASS"'], fill=GREEN_FILL))
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=['"FAIL"'], fill=RED_FILL))
        ws.conditional_formatting.add(f"D{s + 1}", CellIsRule(operator="equal", formula=['"ALL PASS"'], fill=GREEN_FILL))
        ws.conditional_formatting.add(f"D{s + 1}", CellIsRule(operator="notEqual", formula=['"ALL PASS"'], fill=RED_FILL))
        widths(ws, {"A": 5, "B": 32, "C": 60, "D": 14, "E": 10, "F": 9, "G": 9})

    # ---------------------------------------------------------------------
    def build(self, out: Path) -> Path:
        self.data_params()
        self.data_sheets()
        self.open_balances()
        self.aging()
        self.collector_queue()
        self.disputes_sheet()
        self.weekly_status()
        self.controls()
        # Ask Excel to recalculate everything on open: openpyxl stores formulas
        # without cached results.
        self.wb.calculation = CalcProperties(fullCalcOnLoad=True)
        for ws in self.wb.worksheets:
            # Print each sheet landscape, one page wide.
            ws.page_setup.orientation = "landscape"
            ws.page_setup.fitToWidth = 1
            ws.page_setup.fitToHeight = 0
            ws.sheet_properties.pageSetUpPr.fitToPage = True
        self.wb.active = 0
        stamp = datetime(REPORT_DATE.year, REPORT_DATE.month, REPORT_DATE.day)
        self.wb.properties.creator = "o2c-control-workbook"
        self.wb.properties.created = stamp
        self.wb.properties.modified = stamp
        out.parent.mkdir(parents=True, exist_ok=True)
        self.wb.save(out)
        make_reproducible(out)
        return out


def make_reproducible(path: Path) -> None:
    """Rewrite the .xlsx zip with fixed entry timestamps.

    openpyxl stamps every zip entry with the current time, so two builds of the
    same data differ byte for byte. Fixed timestamps make the committed workbook
    reproducible: rebuilding it leaves `git status` clean.
    """
    with zipfile.ZipFile(path) as src:
        entries = [(info.filename, src.read(info.filename)) for info in src.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, data in entries:
            if name == "docProps/core.xml":
                # openpyxl sets "modified" to the save time; pin it to the report date.
                data = re.sub(
                    rb"(<dcterms:modified[^>]*>)[^<]*(</dcterms:modified>)",
                    rb"\g<1>" + FIXED_STAMP.encode() + rb"\g<2>",
                    data,
                )
            info = zipfile.ZipInfo(name, date_time=(1980, 1, 1, 0, 0, 0))
            info.compress_type = zipfile.ZIP_DEFLATED
            info.external_attr = 0o644 << 16
            dst.writestr(info, data)


def build(data_dir: Path = DEFAULT_DATA, out: Path = DEFAULT_OUT) -> Path:
    return Builder(data_dir).build(out)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--data", type=Path, default=DEFAULT_DATA)
    parser.add_argument("--out", type=Path, default=DEFAULT_OUT)
    args = parser.parse_args()
    path = build(args.data, args.out)
    print(f"Workbook written to {path}")


if __name__ == "__main__":
    main()

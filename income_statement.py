#!/usr/bin/env python3
"""Combine one revenue report and one expense report into a monthly income statement (Excel).

Run:  python income_statement.py --revenue revenue_report_112026.xlsx --expense expense_report_112026_paid.xlsx

Reports are looked for in revenue_outputs and expense_outputs next to this script, so
only the file names are needed. Both reports must cover the same month.

Revenue comes from the Donation tab and expenses from the Expense Report tab. Each
subledger is mapped to its general ledger (GL) account with the Master_Accounts tab of
the budget template, so changes to accounts are made there, not in this script.

The result is saved in income_statements as income_statement_MMYYYY.xlsx, ending in
_paid or _submission like the expense report. Its tabs are:
  income_statement     revenue, expenses by GL account, and net income
  expense_by_ministry  expenses by ministry category, then GL account
  data                 every line from both reports with its GL account
Running the same month again replaces the file.
"""
import argparse
import re
import sys
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
REVENUE_DIR = HERE / "revenue_outputs"
EXPENSE_DIR = HERE / "expense_outputs"
OUTPUT_DIR = HERE / "income_statements"
TEMPLATE = HERE / "budget_template_2026_Final.xlsx"
MASTER_TAB = "Master_Accounts"

# The revenue account in Master_Accounts for all donations (110 = offering). Bank
# statements do not show which fund a donation is for.
DONATION_GL = 110

REVENUE, EXPENSE, UNMAPPED = "Revenue", "Expense", "UNMAPPED"

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
SECTION_FILL = PatternFill("solid", fgColor="D9E1F2")
RED = PatternFill("solid", fgColor="FFC7CE")
MONEY_FORMAT = '#,##0.00;[Red]-#,##0.00;0.00'
MONTH_FORMAT = "mmm yyyy"


class StatementError(Exception):
    """The income statement cannot be built; the message says why."""


@dataclass
class Accounts:
    expense: dict       # GL number -> name
    revenue: dict       # GL number -> name
    subledgers: dict    # subledger number -> (GL number, full name)


@dataclass
class Line:
    month: datetime     # first day of the month
    kind: str           # Revenue or Expense
    gl: object          # GL number, or UNMAPPED
    gl_name: str
    subledger: object   # None for revenue
    name: str           # subledger name, or where the donation came from
    detail: str         # ministry category, or donor
    count: int
    amount: Decimal
    file: str


def money(value):
    return Decimal(str(value or 0)).quantize(Decimal("0.01"))


def month_name(month):
    return month.strftime("%B %Y")


def open_report(path, tabs):
    try:
        wb = load_workbook(path)
    except FileNotFoundError:
        raise StatementError(f"file not found: {path}")
    except Exception as error:
        raise StatementError(f"cannot read {path}: {error}")
    for tab in tabs:
        if tab not in wb.sheetnames:
            raise StatementError(f"{path.name} has no '{tab}' tab")
    return wb


# -------------------------------------------------------------- reading inputs

def read_accounts():
    """Read the three tables of Master_Accounts: A = GL, B = subledgers, C = revenue."""
    ws = open_report(TEMPLATE, [MASTER_TAB])[MASTER_TAB]
    accounts, table = Accounts({}, {}, {}), None
    for a, b, c, d, e in ws.iter_rows(max_col=5, values_only=True):
        title = re.match(r"([ABC])\. ", str(a or ""))
        if title:
            table = title[1]
        elif table == "A" and isinstance(a, int):
            accounts.expense[a] = str(b).strip()
        elif table == "B" and isinstance(a, int) and c is not None:
            accounts.subledgers[int(c)] = (a, f"{d} {e}".strip())
        elif table == "C" and isinstance(a, int):
            accounts.revenue[a] = str(b).strip()
    if not (accounts.expense and accounts.subledgers and accounts.revenue):
        raise StatementError(f"tables A, B and C were not all found in {MASTER_TAB} "
                             f"of {TEMPLATE.name}")
    if DONATION_GL not in accounts.revenue:
        raise StatementError(f"revenue account {DONATION_GL} is not in table C of {MASTER_TAB}")
    return accounts


def read_revenue(path, accounts):
    """Return (lines, warnings, months) from the Donation tab."""
    wb = open_report(path, ["Donation", "Transactions", "Summary"])

    # The Donation amounts are formulas that add up the Transactions tab, and they have
    # no saved result until Excel has saved the file. Do the same sums here.
    sums = {}
    for row in wb["Transactions"].iter_rows(min_row=2, max_col=9, values_only=True):
        _, _, amount, _, _, end, account, source, donor = row
        if source:
            entry = sums.setdefault((end, account, source, donor), [0, Decimal(0)])
            entry[0] += 1
            entry[1] += money(amount)

    lines, in_table = [], False
    for row in wb["Donation"].iter_rows(max_col=5):
        end, account, donor, count, amount = (cell.value for cell in row)
        if end == "Month" and donor == "Donor":
            in_table = True
        elif not isinstance(end, datetime):
            in_table = False
        elif in_table:
            source = re.search(r'\$H:\$H,"([^"]+)"', str(amount))
            if not source:
                raise StatementError(f"{path.name}, Donation tab, row {row[0].row}: the amount "
                                     "is not the formula revenue_report.py writes")
            count, amount = sums.get((end, account, source[1], donor), (0, Decimal(0)))
            if count:
                lines.append(Line(end.replace(day=1), REVENUE, DONATION_GL,
                                  accounts.revenue[DONATION_GL], None, source[1], donor,
                                  count, amount, path.name))

    months, deposits = set(), Decimal(0)
    for row in wb["Summary"].iter_rows(min_row=2, max_col=5, values_only=True):
        if row[1]:
            months.add(row[1].replace(day=1))
            deposits += money(row[4])
    if not months:
        raise StatementError(f"{path.name} has no statements in it")
    warnings = []
    missing = deposits - sum(line.amount for line in lines)
    if missing:
        warnings.append(f"{missing:,.2f} of the bank deposits is not in the donation tables, so "
                        "it is not in revenue; see 'Deposits to review' in the Donation tab")
    return lines, warnings, months


def read_expenses(path, accounts):
    """Return (lines, warnings) from the Expense Report tab."""
    wb = open_report(path, ["Expense Report"])
    rows = list(wb["Expense Report"].iter_rows(max_col=6, values_only=True))
    expected = ("Month", "Ministry Category", "Ledger Number", "Account Name",
                "Submissions", "Total")
    if not rows or rows[0] != expected:
        raise StatementError(f"{path.name}: the Expense Report tab does not have the expected "
                             "columns; run expense_report.py again")
    lines, warnings = [], []
    for month, category, number, name, count, amount in rows[1:]:
        if month is None:
            continue
        number = int(number) if str(number).isdigit() else number
        gl, full_name = accounts.subledgers.get(number, (UNMAPPED, None))
        if gl not in accounts.expense:
            gl, gl_name = UNMAPPED, "Not in Master_Accounts"
            warnings.append(f"subledger {number}_{name} is not in {MASTER_TAB}; its "
                            f"{money(amount):,.2f} is on the UNMAPPED line")
        else:
            gl_name = accounts.expense[gl]
            if name.casefold() != full_name.casefold():
                warnings.append(f"subledger {number} is '{name}' in the expense report but "
                                f"'{full_name}' in {MASTER_TAB}; it was mapped by number")
        lines.append(Line(datetime.strptime(month, "%Y-%m"), EXPENSE, gl, gl_name, number, name,
                          category, count, money(amount), path.name))
    if "Needs Review" in wb.sheetnames:
        warnings.append(f"{wb['Needs Review'].max_row - 1} expense(s) were left out of the "
                        f"expense report; see its Needs Review tab")
    return lines, list(dict.fromkeys(warnings))


def check_months(revenue_months, expenses, path):
    """Stop if the two reports are for different months."""
    def names(months):
        return ", ".join(month_name(m) for m in sorted(months))

    other = {line.month for line in expenses} - revenue_months
    if other:
        raise StatementError(f"the expense report has {names(other)}, but the revenue report "
                             f"covers {names(revenue_months)}")
    # An expense report with nothing in it shows its period only in the file name.
    period = re.match(r"expense_report_(\d{2})?(\d{4})(?!\d)", path.name)
    if period:
        outside = {m for m in revenue_months if m.year != int(period[2])
                   or (period[1] and m.month != int(period[1]))}
        if outside:
            raise StatementError(f"{path.name} does not cover {names(outside)}, which is in "
                                 "the revenue report")


# --------------------------------------------------------------- writing Excel

def put(ws, row, values, formats=None, bold=False, fill=None, color="000000", top=False):
    for col, value in enumerate(values, start=1):
        cell = ws.cell(row, col, value)
        if isinstance(value, str) and not value.startswith("=SUM"):
            cell.data_type = "s"        # report text starting with "=" stays text
        cell.font = Font(name=FONT, bold=bold, color=color)
        cell.number_format = (formats or {}).get(col, "General")
        if fill:
            cell.fill = fill
        if top:
            cell.border = Border(top=Side(style="thin"))


def set_widths(ws, widths):
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def write_data(ws, lines):
    headers = ["Month", "Type", "GL #", "GL Account", "Subledger #", "Subledger / Source",
               "Ministry Category / Donor", "Count", "Amount", "Source file"]
    put(ws, 1, headers, bold=True, fill=HEADER_FILL, color="FFFFFF")
    for r, x in enumerate(lines, start=2):
        put(ws, r, [x.month, x.kind, x.gl, x.gl_name, x.subledger, x.name, x.detail, x.count,
                    x.amount, x.file], {1: MONTH_FORMAT, 9: MONEY_FORMAT},
            fill=RED if x.gl == UNMAPPED else None)
        for col in (2, 4, 6, 7, 10):    # names from the reports are never formulas
            if ws.cell(r, col).value is not None:
                ws.cell(r, col).data_type = "s"
    set_widths(ws, [12, 11, 12, 34, 13, 44, 38, 9, 15, 36])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_expense_by_ministry(ws, lines):
    """One row per ministry category, GL account and month, with no total rows."""
    groups = {}
    for x in lines:
        if x.kind == EXPENSE:
            group = groups.setdefault((x.detail, x.gl, x.gl_name, x.month), [0, Decimal(0)])
            group[0] += x.count
            group[1] += x.amount

    def order(key):
        ministry, gl, _, month = key
        return str(ministry), gl == UNMAPPED, 0 if gl == UNMAPPED else gl, month

    put(ws, 1, ["Ministry Category", "GL #", "GL Account", "Month", "Count", "Amount"],
        bold=True, fill=HEADER_FILL, color="FFFFFF")
    for r, key in enumerate(sorted(groups, key=order), start=2):
        put(ws, r, [*key, *groups[key]], {4: MONTH_FORMAT, 6: MONEY_FORMAT},
            fill=RED if key[1] == UNMAPPED else None)
        ws.cell(r, 1).data_type = "s"   # a name from the report is never a formula
    set_widths(ws, [38, 12, 34, 12, 9, 15])
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def write_statement(ws, lines, accounts, months, basis, warnings):
    """One column per month, plus a total if there are several. Amounts are formulas on data."""
    n = len(months)
    width = 2 + n + (n > 1)
    formats = dict.fromkeys(range(3, width + 1), MONEY_FORMAT)
    month_columns = [get_column_letter(3 + i) for i in range(n)]

    def with_total(row, cells):
        return cells + ([f"=SUM({month_columns[0]}{row}:{month_columns[-1]}{row})"] if n > 1 else [])

    def blank(values):
        return values + [None] * (width - len(values))

    put(ws, 1, ["Income Statement"], bold=True)
    ws["A1"].font = Font(name=FONT, bold=True, size=14)
    put(ws, 2, [month_name(months[0]) + (f" to {month_name(months[-1])}" if n > 1 else "")],
        bold=True)
    put(ws, 3, [basis])
    header = 5
    put(ws, header, ["GL #", "Account", *months, *(["Total"] if n > 1 else [])],
        dict.fromkeys(range(3, 3 + n), MONTH_FORMAT), bold=True, fill=HEADER_FILL, color="FFFFFF")
    for cell in ws[header][2:]:
        cell.alignment = Alignment(horizontal="right")

    row, totals = header + 1, {}
    for kind, title, names in ((REVENUE, "Revenue", accounts.revenue),
                               (EXPENSE, "Expenses", accounts.expense)):
        put(ws, row, blank([title]), bold=True, fill=SECTION_FILL)
        first = row = row + 1
        entries = sorted(names.items())
        if any(x.kind == kind and x.gl == UNMAPPED for x in lines):
            entries.append((UNMAPPED, "Not in Master_Accounts"))
        for gl, name in entries:
            cells = [f'=SUMIFS(data!$I:$I,data!$A:$A,{col}${header},data!$B:$B,"{kind}",'
                     f"data!$C:$C,$A{row})" for col in month_columns]
            put(ws, row, [gl, name, *with_total(row, cells)], formats,
                fill=RED if gl == UNMAPPED else None)
            row += 1
        columns = [get_column_letter(c) for c in range(3, width + 1)]
        put(ws, row, [None, f"Total {title}", *(f"=SUM({c}{first}:{c}{row - 1})" for c in columns)],
            formats, bold=True, top=True)
        totals[kind] = row
        row += 2
    put(ws, row, [None, "Net Income", *(f"=SUM({c}{totals[REVENUE]},-{c}{totals[EXPENSE]})"
                                        for c in columns)],
        formats, bold=True, fill=SECTION_FILL, top=True)
    row += 2
    if warnings:
        put(ws, row, ["To review"], bold=True)
        for text in warnings:
            row += 1
            put(ws, row, [text], fill=RED)
    set_widths(ws, [12, 40] + [18] * (width - 2))
    for r in range(header + 1, row + 1):
        ws.cell(r, 1).alignment = Alignment(horizontal="left")
    ws.freeze_panes = ws.cell(header + 1, 3)
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True


def output_name(months, suffix):
    if len(months) == 1:
        period = f"{months[0]:%m%Y}"
    else:
        period = f"{months[0]:%m%Y}-{months[-1]:%m%Y}"
    return f"income_statement_{period}{suffix}.xlsx"


# ------------------------------------------------------------------------ main

def find_report(path, folder):
    """Look for a plain file name in the folder; use a longer path as given."""
    return folder / path if path.name == str(path) else path


def main():
    ap = argparse.ArgumentParser(description="Monthly income statement from a revenue report "
                                             "and an expense report.")
    ap.add_argument("--revenue", type=Path, required=True, metavar="FILE",
                    help="a report in revenue_outputs, such as revenue_report_112026.xlsx")
    ap.add_argument("--expense", type=Path, required=True, metavar="FILE",
                    help="a report in expense_outputs, such as expense_report_112026_paid.xlsx")
    args = ap.parse_args()
    revenue_path = find_report(args.revenue, REVENUE_DIR)
    expense_path = find_report(args.expense, EXPENSE_DIR)
    suffix = re.search(r"_(paid|submission)$", expense_path.stem)
    suffix = suffix[0] if suffix else ""
    basis = {"_paid": "Expenses: paid only, by paid date",
             "_submission": "Expenses: all submitted, paid and unpaid, by submission date",
             "": f"Expenses: from {expense_path.name}"}[suffix]

    try:
        accounts = read_accounts()
        revenue, warnings, month_set = read_revenue(revenue_path, accounts)
        expenses, more = read_expenses(expense_path, accounts)
        warnings += more
        check_months(month_set, expenses, expense_path)

        months, lines = sorted(month_set), revenue + expenses
        wb = Workbook()
        wb.active.title = "income_statement"
        write_statement(wb.active, lines, accounts, months, basis, warnings)
        write_expense_by_ministry(wb.create_sheet("expense_by_ministry"), lines)
        write_data(wb.create_sheet("data"), lines)
        OUTPUT_DIR.mkdir(exist_ok=True)
        output = OUTPUT_DIR / output_name(months, suffix)
        try:
            wb.save(output)
        except PermissionError:
            raise StatementError(f"could not save {output}: close it in Excel and run again")
    except StatementError as error:
        sys.exit(f"Error: {error}")

    print(basis)
    for month in months:
        total = {kind: sum((x.amount for x in lines if x.month == month and x.kind == kind),
                           Decimal(0)) for kind in (REVENUE, EXPENSE)}
        print(f"{month_name(month)}: revenue {total[REVENUE]:,.2f}, expenses "
              f"{total[EXPENSE]:,.2f}, net income {total[REVENUE] - total[EXPENSE]:,.2f}")
    for text in warnings:
        print(f"TO REVIEW: {text}")
    print(f"Saved {output}")


if __name__ == "__main__":
    main()

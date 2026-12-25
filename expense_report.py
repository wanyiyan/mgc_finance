#!/usr/bin/env python3
"""Build an expense report (Excel) by month from the expense form's Google Sheet.

Setup (once):       pip install requests openpyxl
Paid, one month:    python expense_report.py --timeperiod 122026
Paid, whole year:   python expense_report.py --timeperiod 2026
Paid and unpaid:    python expense_report.py --timeperiod 122026 --whether_paid FALSE

Expenses are totalled by month, then ministry category, then subledger (ledger number
and account name). The category and the subledger each come from their church or their
individual column, and both must be from the same level. A subledger must look like
210_Church Insurance: number, underscore, account name.
An expense counts as paid when its Paid_Date is filled in.
--whether_paid TRUE (the default) keeps only paid expenses and places each one in the
month of its Paid_Date.
--whether_paid FALSE includes every expense, paid or not, and places each one in the
month of its Submission_timestamp.
The file name ends in _paid for TRUE and _submission for FALSE.

The report is saved in the expense_outputs folder next to this script. Running the
same report again replaces the file. The Google Sheet is only read, never changed,
and nothing is uploaded.

The sheet is read fresh on every run, which works only while anyone with the link
can view it. If it is private, use File > Download > CSV in Google Sheets and add
--source responses.csv.
"""
from __future__ import annotations

import argparse
import csv
import io
import re
import sys
from collections import defaultdict
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

SHEET_URL = ("https://docs.google.com/spreadsheets/d/"
             "1OYF4LySZI4xNQpw18Nm1p02D51XlYlU0QlxU5VhfFXQ/edit?gid=1559650063#gid=1559650063")

# Where reports are saved: the folder next to this script.
OUTPUT_DIR = Path(__file__).resolve().parent / "expense_outputs"

# Column headings in the sheet (capitals, and underscore or space, do not matter)
SUBMITTED, PAID_DATE = "Submission_timestamp", "Paid_Date"
AMOUNT, DESCRIPTION = "Expense Amount", "Expense Description"
CHURCH_CATEGORY = "Ministry Category (church)"
INDIVIDUAL_CATEGORY = "Ministry Category (individual)"
CHURCH_SUBLEDGER = "Expense Subledger (church level)"
INDIVIDUAL_SUBLEDGER = "Expense Subledger (individual level)"

# How the sheet shows dates: month first (12/24/2026), or year first.
DATE_FORMATS = ["%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M", "%m/%d/%Y",
                "%Y-%m-%d %H:%M:%S", "%Y-%m-%d"]

FONT = "Arial"
HEADER_FILL = PatternFill("solid", fgColor="1F3864")
RED = PatternFill("solid", fgColor="FFC7CE")
MONEY_FORMAT = "$#,##0.00;[Red]-$#,##0.00"


class ReportError(Exception):
    """The report cannot be built; the message says why."""


@dataclass
class Expense:
    row: int            # row number in the Google Sheet
    when: datetime      # paid date in a paid report, otherwise submission date
    category: str       # ministry category
    ledger: str
    account: str
    amount: Decimal
    level: str          # Church or Individual
    description: str
    submitted: str
    paid_date: str

    @property
    def month(self):
        return self.when.strftime("%Y-%m")


@dataclass
class Problem:
    """A row that cannot be totalled."""
    row: int
    reason: str
    when: datetime | None       # None if the date itself is unreadable
    cells: list


def read_source(source):
    """Return the CSV text from a Google Sheets link or a downloaded CSV file."""
    if not source.startswith("http"):
        return Path(source).read_text(encoding="utf-8-sig")
    sheet = re.search(r"/spreadsheets/d/([\w-]+)", source)
    if not sheet:
        raise ReportError(f"This is not a Google Sheets link: {source}")
    gid = re.search(r"[?#&]gid=(\d+)", source)
    response = requests.get(
        f"https://docs.google.com/spreadsheets/d/{sheet[1]}/export",
        params={"format": "csv", "gid": gid[1] if gid else "0"}, timeout=60)
    # A private sheet answers with an error or with Google's sign-in page.
    if (response.status_code in (401, 403)
            or (response.ok and "text/csv" not in response.headers.get("Content-Type", ""))):
        raise ReportError("Google did not allow access, so the sheet is probably private. "
                          "Download it as CSV and pass the file with --source.")
    response.raise_for_status()
    return response.content.decode("utf-8-sig")


def parse_date(text):
    for pattern in DATE_FORMATS:
        try:
            return datetime.strptime(text, pattern)
        except ValueError:
            pass
    raise ValueError(f"cannot read the date '{text}'")


def parse_amount(text):
    cleaned = re.sub(r"[$,\s]", "", text)
    if re.fullmatch(r"\(.+\)", cleaned):        # (50.00) means -50.00
        cleaned = "-" + cleaned[1:-1]
    if not re.fullmatch(r"-?(\d+\.?\d*|\.\d+)", cleaned):
        raise ValueError(f"cannot read the amount '{text}'")
    return Decimal(cleaned)


def parse_subledger(text):
    match = re.fullmatch(r"(\d[\w.-]*?)\s*_\s*(\S.*)", " ".join(text.split()))
    if not match:
        raise ValueError(f"subledger '{text}' is not number_account name")
    return match[1], match[2]


def pick_level(name, church, individual):
    """Return (level, text) from whichever one of the two columns is filled in."""
    if church and individual:
        raise ValueError(f"both the church and individual {name} are filled in")
    if not church and not individual:
        raise ValueError(f"no {name} is filled in")
    return "Church" if church else "Individual", " ".join((church or individual).split())


def pick_subledger(church, individual):
    """Return (level, ledger number, account name)."""
    level, text = pick_level("subledger", church, individual)
    return (level, *parse_subledger(text))


def heading(text):
    return " ".join(text.replace("_", " ").split()).lower()


def read_expenses(text, paid_only):
    """Return (expenses, problems) for the filled rows; paid_only skips unpaid rows."""
    rows = list(csv.reader(io.StringIO(text)))
    header = [heading(h) for h in rows[0]] if rows else []

    def column(name):
        found = [i for i, h in enumerate(header) if h == heading(name)]
        if len(found) != 1:
            raise ReportError(f"Expected one column named '{name}', found {len(found)}. "
                              "If the form changed, update the headings at the top of this script.")
        return found[0]

    columns = [column(name) for name in (SUBMITTED, CHURCH_CATEGORY, INDIVIDUAL_CATEGORY,
                                         CHURCH_SUBLEDGER, INDIVIDUAL_SUBLEDGER,
                                         AMOUNT, DESCRIPTION, PAID_DATE)]
    expenses, problems = [], []
    for number, cells in enumerate(rows[1:], start=2):
        values = [cells[i].strip() if i < len(cells) else "" for i in columns]
        (submitted, church_category, individual_category, church, individual,
         amount, description, paid_date) = values
        if not any(values) or (paid_only and not paid_date):
            continue

        reasons = []

        def attempt(parse, *args):
            try:
                return parse(*args)
            except ValueError as error:
                reasons.append(str(error))

        date = attempt(parse_date, paid_date if paid_only else submitted)
        category = attempt(pick_level, "ministry category", church_category, individual_category)
        subledger = attempt(pick_subledger, church, individual)
        if category and subledger and category[0] != subledger[0]:
            reasons.append(f"the ministry category is {category[0].lower()} level but the "
                           f"subledger is {subledger[0].lower()} level")
        value = attempt(parse_amount, amount)
        if reasons:
            problems.append(Problem(number, "; ".join(reasons), date,
                                    [submitted, paid_date, church_category, individual_category,
                                     church, individual, amount, description]))
        else:
            level, ledger, account = subledger
            expenses.append(Expense(number, date, category[1], ledger, account, value, level,
                                    description, submitted, paid_date))
    return expenses, problems


def in_period(when, period):
    year, month = period
    return when.year == year and month in (None, when.month)


def select(expenses, problems, period):
    """Keep only the rows that belong to the period."""
    # A row with an unreadable date could belong to any period, so always show it.
    return ([e for e in expenses if in_period(e.when, period)],
            [p for p in problems if p.when is None or in_period(p.when, period)])


def group_order(key):
    """Sort by month, ministry category, then 510 before 1200, then by account name."""
    month, category, ledger, account = key
    return month, category, int(re.match(r"\d+", ledger)[0]), ledger, account


def summarize(expenses):
    """Return [(month, category, ledger, account, count, total)], in report order."""
    groups = defaultdict(lambda: [0, Decimal(0)])
    for e in expenses:
        group = groups[e.month, e.category, e.ledger, e.account]
        group[0] += 1
        group[1] += e.amount
    return [(*key, *groups[key]) for key in sorted(groups, key=group_order)]


def put(ws, row, values, formats=None, bold=False, fill=None, color="000000"):
    for col, value in enumerate(values, start=1):
        cell = ws.cell(row, col, value)
        if isinstance(value, str):
            cell.data_type = "s"        # form text starting with "=" stays text
        cell.font = Font(name=FONT, bold=bold, color=color)
        cell.number_format = (formats or {}).get(col, "General")
        if fill:
            cell.fill = fill


def put_header(ws, row, names):
    put(ws, row, names, bold=True, fill=HEADER_FILL, color="FFFFFF")


def set_widths(ws, widths):
    for col, width in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(col)].width = width


def as_date(text):
    """A real date for Excel, or the text as it is if it cannot be read."""
    try:
        return parse_date(text)
    except ValueError:
        return text


def build_workbook(expenses, summary, problems):
    """Return the finished Excel file as bytes."""
    wb = Workbook()
    # One plain table with no total rows, so it can be filtered or pivoted as it is.
    ws = wb.active
    ws.title = "Expense Report"
    put_header(ws, 1, ["Month", "Ministry Category", "Ledger Number", "Account Name",
                       "Submissions", "Total"])
    for r, line in enumerate(summary, start=2):
        put(ws, r, line, {6: MONEY_FORMAT})
    set_widths(ws, [11, 34, 16, 38, 14, 16])
    ws.freeze_panes = "A2"

    ws = wb.create_sheet("Submissions")
    put_header(ws, 1, ["Month", "Submitted", "Level", "Ministry Category", "Ledger Number", "Account Name",
                       "Amount", "Description", "Paid Date", "Sheet Row"])
    for r, e in enumerate(sorted(expenses, key=lambda e: (e.when, e.row)), start=2):
        put(ws, r, [e.month, as_date(e.submitted), e.level, e.category, e.ledger, e.account,
                    e.amount, e.description, as_date(e.paid_date), e.row],
            {2: "mm/dd/yyyy hh:mm", 7: MONEY_FORMAT, 9: "mm/dd/yyyy"})
    set_widths(ws, [11, 18, 12, 34, 16, 38, 14, 40, 13, 11])
    ws.freeze_panes = "A2"

    if problems:
        ws = wb.create_sheet("Needs Review")
        put_header(ws, 1, ["Sheet Row", "Problem", "Submitted", "Paid Date", "Church Category",
                           "Individual Category", "Church Subledger", "Individual Subledger",
                           "Amount", "Description"])
        for r, p in enumerate(problems, start=2):
            put(ws, r, [p.row, p.reason, *p.cells], fill=RED)
        set_widths(ws, [11, 60, 20, 13, 30, 30, 30, 30, 14, 40])
    buffer = io.BytesIO()
    wb.save(buffer)
    return buffer.getvalue()


def save(name, content):
    """Save the report in OUTPUT_DIR and return its path."""
    OUTPUT_DIR.mkdir(exist_ok=True)
    path = OUTPUT_DIR / name
    try:
        path.write_bytes(content)
    except PermissionError:
        raise ReportError(f"could not save {path}: close it in Excel and run again")
    return path


def period_arg(text):
    """122026 -> (2026, 12); 2026 -> (2026, None)"""
    match = re.fullmatch(r"(0[1-9]|1[0-2])?(20\d{2})", text)
    if not match:
        raise argparse.ArgumentTypeError(
            f"'{text}' is not valid; use MMYYYY for a month (012026) or YYYY for a year (2026)")
    return int(match[2]), int(match[1]) if match[1] else None


def true_false(text):
    if text.lower() not in ("true", "false"):
        raise argparse.ArgumentTypeError("use TRUE or FALSE")
    return text.lower() == "true"


def main():
    ap = argparse.ArgumentParser(description="Expense report from the expense form.")
    ap.add_argument("--timeperiod", type=period_arg, required=True,
                    help="MMYYYY for one month (012026) or YYYY for a whole year (2026)")
    ap.add_argument("--whether_paid", type=true_false, default=True, metavar="TRUE/FALSE",
                    help="TRUE (default): only expenses with a Paid_Date, by that date; "
                         "FALSE: all expenses, by Submission_timestamp")
    ap.add_argument("--source", default=SHEET_URL,
                    help="a downloaded CSV, only needed if the sheet is private")
    args = ap.parse_args()
    year, month = args.timeperiod
    name = (f"expense_report_{f'{month:02d}' if month else ''}{year}"
            f"{'_paid' if args.whether_paid else '_submission'}.xlsx")
    try:
        expenses, problems = read_expenses(read_source(args.source), args.whether_paid)
        expenses, problems = select(expenses, problems, args.timeperiod)
        summary = summarize(expenses)
        path = save(name, build_workbook(expenses, summary, problems))
    except (ReportError, OSError) as error:     # requests errors are OSErrors
        sys.exit(f"Error: {error}")

    print("Paid expenses only, by paid date" if args.whether_paid
          else "All expenses, paid and unpaid, by submission date")
    for month, category, ledger, account, _, total in summary:
        print(f"  {month}  {category:<30}{ledger:<8}{account:<38}{total:>12,.2f}")
    if not summary:
        print("No expenses to report.")
    for p in problems:
        print(f"NOT INCLUDED, sheet row {p.row}: {p.reason}")
    print(f"Saved {path}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""Read Bank of America business checking statements (PDF) into Excel, one workbook per month.

Setup (once):   pip install pdfplumber openpyxl
One statement:  python revenue_report.py eStmt_2026-11-30.pdf
All statements: python revenue_report.py

Statements are read from the bank_statements folder next to this script, wherever
the script is kept, so only the file name is needed.

Each month is saved in the revenue_outputs folder next to this script as
revenue_report_MMYYYY.xlsx, using the statement's end date
(November 2026 -> revenue_report_112026.xlsx).
To put every month in one workbook instead, name it:  -o all_months.xlsx

Workbooks are rebuilt from the PDFs on every run, so do not type notes into them.
Everything runs on your own computer; nothing is uploaded.
"""
import argparse
import re
import sys
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import pdfplumber
from openpyxl import Workbook
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# Both folders are next to this script, wherever it is kept on this computer.
STATEMENTS_DIR = Path(__file__).resolve().parent / "bank_statements"
OUTPUT_DIR = Path(__file__).resolve().parent / "revenue_outputs"

MONEY = r"-?\$?-?[\d,]*\d\.\d{2}"
DATE = r"\d{2}/\d{2}/\d{2}"

DEPOSITS, WITHDRAWALS, CHECKS, FEES = (
    "Deposits/Credits", "Withdrawals/Debits", "Checks", "Service fees")
CATEGORIES = [DEPOSITS, WITHDRAWALS, CHECKS, FEES]

# Headings as printed on the statement -> category
HEADINGS = {
    "Deposits and other credits": DEPOSITS,
    "Withdrawals and other debits": WITHDRAWALS,
    "Checks": CHECKS,
    "Service fees": FEES,
}

TRANSACTION = re.compile(rf"^({DATE})\s+(.+?)\s+({MONEY})$")
CHECK = re.compile(rf"({DATE})\s+(?:(\d+)\*?\s+)?({MONEY})")
LEDGER = re.compile(rf"(\d{{2}})/(\d{{2}})\s+({MONEY})")
PERIOD = re.compile(r"for (\w+ \d{1,2}, \d{4}) to (\w+ \d{1,2}, \d{4})")
ACCOUNT = re.compile(r"Account number:\s*([\d ]+\d)")

# Where each deposit came from. All Stripe payouts are one group, whatever their ID.
# Checks or cash paid in at an ATM or by phone; the statement does not name the donor.
ZELLE, STRIPE, BANK, REVIEW = "Zelle", "Planning Center/Stock", "ATM/Mobile deposit", "REVIEW"
BANK_DEPOSIT = re.compile(r"\bBKOFAMERICA (ATM|MOBILE)\b", re.I)
ZELLE_SENDER = re.compile(
    r'Zelle (?:Recurring )?payment from (.+?)(?=\s+for\s+"|;|\s+Conf#|$)', re.I)

# A wrapped description line sits directly below its transaction (points).
MAX_WRAP_GAP = 13


class StatementError(Exception):
    """The PDF does not look like a statement this script can read."""


@dataclass
class Transaction:
    date: date
    description: str
    amount: Decimal
    category: str
    check_no: int | None = None


@dataclass
class Statement:
    file: str
    account: str = ""
    start: date | None = None
    end: date | None = None
    beginning: Decimal | None = None
    ending: Decimal | None = None
    totals: dict = field(default_factory=dict)      # category -> stated total
    n_credits: int | None = None                    # stated number of deposits
    transactions: list = field(default_factory=list)
    ledger: dict = field(default_factory=dict)      # (month, day) -> balance


def deposit_source(t):
    """Return (source, donor) for a deposit, or (None, None) for anything else."""
    if t.category != DEPOSITS:
        return None, None
    m = ZELLE_SENDER.search(t.description)
    if m:
        return ZELLE, m[1].upper()      # upper case so spellings group together
    if "STRIPE" in t.description.upper():
        return STRIPE, STRIPE
    m = BANK_DEPOSIT.search(t.description)
    if m:
        return BANK, "ATM deposit" if m[1].upper() == "ATM" else "Mobile deposit"
    return REVIEW, None


def money(text):
    return Decimal(text.replace("$", "").replace(",", ""))


def short_date(text):
    return datetime.strptime(text, "%m/%d/%y").date()


def long_date(text):
    return datetime.strptime(text, "%B %d, %Y").date()


# ---------------------------------------------------------------- reading PDFs

def read_summary(text, st):
    """Fill in the Account summary box from page 1."""
    period, account = PERIOD.search(text), ACCOUNT.search(text)
    if not period or not account or "Account summary" not in text:
        raise StatementError("no Bank of America account summary found on page 1 "
                             "(different bank or layout, or a scanned image)")
    st.start, st.end = long_date(period[1]), long_date(period[2])
    st.account = account[1].replace(" ", "")

    box = text.split("Account summary", 1)[1]

    def find(label, pattern=MONEY):
        m = re.search(rf"^{label}\s+({pattern})", box, re.M)
        if not m:
            raise StatementError(f"'{label}' not found in the account summary")
        return money(m[1])

    st.beginning = find(r"Beginning balance on \w+ \d+, \d{4}")
    st.ending = find(r"Ending balance on \w+ \d+, \d{4}")
    st.totals = {category: find(label) for label, category in HEADINGS.items()}

    credits = re.search(r"# of deposits/credits:\s*(\d+)", box)
    st.n_credits = int(credits[1]) if credits else None


def read_details(pages, st):
    """Walk the detail pages line by line, tracking which section we are in."""
    section = None
    for page in pages:
        last, last_top = None, 0        # transaction that may wrap to the next line
        for line in page.extract_text_lines(return_chars=False):
            text, top = line["text"].strip(), line["top"]

            heading = re.sub(r"\s+-\s+continued$", "", text)
            if heading in HEADINGS:
                section, last = HEADINGS[heading], None
                continue
            if heading == "Daily ledger balances":
                section, last = "ledger", None
                continue

            if section == "ledger":
                for month, day, balance in LEDGER.findall(text):
                    st.ledger[int(month), int(day)] = money(balance)
            elif section == CHECKS:
                # Checks are printed in two side-by-side columns.
                for day, number, amount in CHECK.findall(text):
                    st.transactions.append(Transaction(
                        short_date(day), f"Check #{number}" if number else "Check",
                        money(amount), CHECKS, int(number) if number else None))
            elif section:
                m = TRANSACTION.match(text)
                if m:
                    last = Transaction(short_date(m[1]), " ".join(m[2].split()),
                                       money(m[3]), section)
                    st.transactions.append(last)
                    last_top = top
                elif (last and top - last_top <= MAX_WRAP_GAP
                      and not re.match(r"(Total|Subtotal|Card account|continued on)", text)):
                    last.description += " " + " ".join(text.split())
                    last_top = top
                else:
                    last = None


def parse_statement(path):
    st = Statement(file=Path(path).name)
    with pdfplumber.open(path) as pdf:
        read_summary(pdf.pages[0].extract_text() or "", st)
        read_details(pdf.pages[1:], st)
    order = {c: i for i, c in enumerate(CATEGORIES)}
    st.transactions.sort(key=lambda t: (t.date, order[t.category], t.check_no or 0))
    return st


# -------------------------------------------------------------------- checking

def find_problems(st):
    """Compare what was extracted with the statement's own figures."""
    problems = []
    for category in CATEGORIES:
        got = sum((t.amount for t in st.transactions if t.category == category), Decimal(0))
        if got != st.totals[category]:
            problems.append(f"{category}: transactions add to {got:,.2f}, "
                            f"statement says {st.totals[category]:,.2f}")

    if st.beginning + sum(st.totals.values()) != st.ending:
        problems.append("summary figures do not add up to the ending balance")

    credits = sum(t.category == DEPOSITS for t in st.transactions)
    if st.n_credits is not None and credits != st.n_credits:
        problems.append(f"{credits} deposits found, statement says {st.n_credits}")

    # Balance after each day with activity; this also catches a wrong date.
    if not st.ledger:
        problems.append("daily ledger balances not found")
    balance, daily = st.beginning, {}
    for t in sorted(st.transactions, key=lambda t: t.date):
        balance += t.amount
        daily[t.date.month, t.date.day] = balance
    for day, amount in daily.items():
        if st.ledger and st.ledger.get(day) != amount:
            problems.append(f"balance after {day[0]:02}/{day[1]:02} is {amount:,.2f}, "
                            f"statement says {st.ledger.get(day, 'nothing')}")
            break
    return problems


# --------------------------------------------------------------- writing Excel

FONT = "Arial"
RED = PatternFill("solid", fgColor="FFC7CE", bgColor="FFC7CE")
GREEN = PatternFill("solid", fgColor="C6EFCE", bgColor="C6EFCE")
MONEY_FORMAT = '#,##0.00;[Red]-#,##0.00;0.00'
DATE_FORMAT = "mm/dd/yyyy"


def add_table(ws, headers, rows, widths, formats):
    ws.append(headers)
    for row in rows:
        ws.append(row)
    for cell in ws[1]:
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name=FONT)
            cell.alignment = Alignment(vertical="top", wrap_text=True)
            if cell.column in formats:
                cell.number_format = formats[cell.column]
    for i, width in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = width
    ws.freeze_panes = "A2"
    if ws.max_row > 1:
        ws.auto_filter.ref = ws.dimensions


def write_donations(ws, statements):
    """Monthly reconciliation, one table per donation source, then unmatched deposits.

    A month is one statement period, so it can be tied to that statement's total.
    """
    def put(row, values, formats=None, bold=False, fill=None):
        for col, value in enumerate(values, 1):
            cell = ws.cell(row, col, value)
            cell.font = Font(name=FONT, bold=bold)
            cell.number_format = (formats or {}).get(col, "General")
            if fill:
                cell.fill = fill

    def title_and_header(row, title, headers):
        ws.cell(row, 1, title).font = Font(name=FONT, bold=True, size=12)
        put(row + 1, headers)
        for cell in ws[row + 1][:len(headers)]:
            cell.font = Font(name=FONT, bold=True, color="FFFFFF")
            cell.fill = PatternFill("solid", fgColor="1F3864")
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        return row + 2

    month = "mmm yyyy"
    first = title_and_header(1, "Reconciliation to total deposits", [
        "Month", "Account (last 4)", "Result", ZELLE, STRIPE, BANK,
        "Total of three tables", "Total deposits per statement", "Difference"])
    ws.row_dimensions[2].height = 32
    row = first + len(statements) + 1

    # The three tables; amounts are live formulas on the Transactions tab.
    ranges = {}
    for source, title in ((ZELLE, "1. Zelle donations by sender"),
                          (STRIPE, "2. Planning Center/Stock donations (all Stripe deposits)"),
                          (BANK, "3. ATM and mobile deposits (checks or cash)")):
        start = row = title_and_header(
            row, title, ["Month", "Account (last 4)", "Donor", "# of deposits", "Amount"])
        for s in statements:
            by_donor = {STRIPE: Decimal(0)} if source == STRIPE else {}
            for t in s.transactions:
                found, donor = deposit_source(t)
                if found == source:
                    by_donor[donor] = by_donor.get(donor, Decimal(0)) + t.amount
            for donor in sorted(by_donor, key=lambda d: (-by_donor[d], d)):
                match = (f"Transactions!$F:$F,$A{row},Transactions!$G:$G,$B{row},"
                         f"Transactions!$H:$H,\"{source}\",Transactions!$I:$I,$C{row}")
                put(row, [s.end, s.account[-4:], donor, f"=COUNTIFS({match})",
                          f"=SUMIFS(Transactions!$C:$C,{match})"], {1: month, 5: MONEY_FORMAT})
                row += 1
        end = max(row - 1, start)
        row = max(row, start + 1)       # leave a blank line if there were none
        put(row, ["Total", None, None, f"=SUM(D{start}:D{end})", f"=SUM(E{start}:E{end})"],
            {5: MONEY_FORMAT}, bold=True)
        ranges[source] = (start, end)
        row += 2

    # Deposits that fit none of the three, e.g. a wire transfer.
    row = title_and_header(row, "Deposits to review (not in any table above)",
                           ["Date", "Account (last 4)", "Description", None, "Amount"])
    unmatched = [(s, t) for s in statements for t in s.transactions
                 if deposit_source(t)[0] == REVIEW]
    for s, t in unmatched:
        put(row, [t.date, s.account[-4:], t.description, None, t.amount],
            {1: DATE_FORMAT, 5: MONEY_FORMAT}, fill=RED)
        ws.cell(row, 3).data_type = "s"
        ws.cell(row, 3).alignment = Alignment(wrap_text=True, vertical="top")
        row += 1
    if not unmatched:
        put(row, ["None"])

    for i, s in enumerate(statements):
        r = first + i
        sums = [f"=SUMIFS($E${a}:$E${b},$A${a}:$A${b},$A{r},$B${a}:$B${b},$B{r})"
                for a, b in (ranges[x] for x in (ZELLE, STRIPE, BANK))]
        put(r, [s.end, s.account[-4:],
                f'=IF(I{r}=0,"Reconciled","REVIEW: does not match total deposits")',
                *sums, f"=SUM(D{r}:F{r})", f"=Summary!E{i + 2}", f"=ROUND(H{r}-G{r},2)"],
            {1: month, **dict.fromkeys(range(4, 10), MONEY_FORMAT)})
    if statements:
        last = first + len(statements) - 1
        for col in "CI":
            area = f"{col}{first}:{col}{last}"
            ws.conditional_formatting.add(area, FormulaRule([f"$I{first}<>0"], fill=RED))
            ws.conditional_formatting.add(area, FormulaRule([f"$I{first}=0"], fill=GREEN))
    for col, width in zip("ABCDEFGHI", [13, 11, 48, 14, 23, 20, 16, 18, 14]):
        ws.column_dimensions[col].width = width


def write_workbook(results, failures, output):
    """results: list of (Statement, problems); failures: list of (file, reason)."""
    wb = Workbook()

    ws = wb.active
    ws.title = "Summary"
    add_table(
        ws,
        ["Statement start", "Statement end", "Account (last 4)", "Beginning balance",
         "Deposits and other credits", "Withdrawals and other debits", "Checks",
         "Service fees", "Ending balance"],
        [[s.start, s.end, s.account[-4:], s.beginning, *(s.totals[c] for c in CATEGORIES),
          s.ending] for s, _ in results],
        [13, 13, 11, 16, 16, 16, 14, 12, 16],
        {1: DATE_FORMAT, 2: DATE_FORMAT, **dict.fromkeys(range(4, 10), MONEY_FORMAT)})

    ws = wb.create_sheet("Transactions")
    rows = [[t.date, t.description, t.amount, t.category, t.check_no, s.end, s.account[-4:],
             *deposit_source(t)]
            for s, _ in results for t in s.transactions]
    add_table(
        ws,
        ["Date", "Description", "Amount", "Category", "Check #", "Statement end",
         "Account (last 4)", "Deposit source", "Donor"],
        rows, [12, 80, 14, 20, 10, 13, 11, 23, 38],
        {1: DATE_FORMAT, 3: MONEY_FORMAT, 6: DATE_FORMAT})
    for row in ws.iter_rows(min_row=2, min_col=2, max_col=2):
        row[0].data_type = "s"          # a description starting with "=" stays text
    for row in ws.iter_rows(min_row=2, min_col=8, max_col=8):
        if row[0].value == REVIEW:
            row[0].fill = RED

    write_donations(wb.create_sheet("Donation"), [s for s, _ in results])

    # Live formulas: what the transactions add to, less what the statement says.
    ws = wb.create_sheet("Reconciliation")
    rows = []
    for i, (s, problems) in enumerate(results, 2):
        diffs = [f"=ROUND(SUMIFS(Transactions!$C:$C,Transactions!$D:$D,\"{c}\","
                 f"Transactions!$F:$F,Summary!$B{i},Transactions!$G:$G,Summary!$C{i})"
                 f"-Summary!{col}{i},2)" for c, col in zip(CATEGORIES, "EFGH")]
        rows.append([s.file, s.end, *diffs,
                     f"=ROUND(SUM(Summary!D{i}:H{i})-Summary!I{i},2)",
                     "; ".join(problems) or "OK"])
    rows += [[name, None, None, None, None, None, None, f"NOT READ: {why}"]
             for name, why in failures]
    add_table(
        ws,
        ["File", "Statement end", "Deposits difference", "Withdrawals difference",
         "Checks difference", "Service fees difference", "Ending balance difference",
         "Result when parsed"],
        rows, [30, 13, 14, 14, 14, 14, 16, 60],
        {2: DATE_FORMAT, **dict.fromkeys(range(3, 8), MONEY_FORMAT)})
    for row in ws.iter_rows(min_row=2, min_col=8, max_col=8):
        good = row[0].value == "OK"
        row[0].fill = GREEN if good else RED

    for ws in wb:
        ws.page_setup.orientation = "landscape"
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(output)


# ------------------------------------------------------------------------ main

def find_statement(path):
    """Look for a plain file name in STATEMENTS_DIR; use a longer path as given."""
    return STATEMENTS_DIR / path if path.name == str(path) else path


def main():
    ap = argparse.ArgumentParser(description="Bank of America statement PDFs to Excel")
    ap.add_argument("statement", nargs="*", type=Path, default=[STATEMENTS_DIR],
                    help="file name of a statement PDF in bank_statements "
                         "(default: every PDF in that folder)")
    ap.add_argument("-o", "--output", type=Path,
                    help="save everything in this one workbook instead of one per month; "
                         "a name without a folder goes in revenue_outputs")
    args = ap.parse_args()

    files = []
    for path in map(find_statement, args.statement):
        if path.is_dir():
            files += sorted(p for p in path.iterdir() if p.suffix.lower() == ".pdf")
        else:
            files.append(path)
    if not files:
        sys.exit("No PDF files found.")

    results, failures, seen = [], [], {}
    for path in files:
        try:
            st = parse_statement(path)
        except Exception as e:          # one bad file must not stop the rest
            failures.append((path.name, str(e) or type(e).__name__))
            print(f"NOT READ  {path.name}: {failures[-1][1]}")
            continue
        key = (st.account, st.start, st.end)
        if key in seen:
            print(f"SKIPPED   {path.name}: same statement as {seen[key]}")
            continue
        seen[key] = path.name
        problems = find_problems(st)
        results.append((st, problems))
        print(f"{'CHECK' if problems else 'OK':<9} {path.name}: "
              f"{len(st.transactions)} transactions")
        for p in problems:
            print(f"          - {p}")
        for t in st.transactions:
            if deposit_source(t)[0] == REVIEW:
                print(f"          - review deposit {t.date:%m/%d/%Y} {t.amount:,.2f}: "
                      f"{t.description}")

    results.sort(key=lambda r: (r[0].end, r[0].account))
    OUTPUT_DIR.mkdir(exist_ok=True)
    if args.output:
        # A plain file name goes in OUTPUT_DIR; a path with a folder is used as given.
        plain = args.output.name == str(args.output)
        workbooks = {OUTPUT_DIR / args.output if plain else args.output: results}
    else:
        workbooks = {}
        for result in results:
            name = OUTPUT_DIR / f"revenue_report_{result[0].end:%m%Y}.xlsx"
            workbooks.setdefault(name, []).append(result)

    not_saved = False
    for output, group in workbooks.items():
        try:
            # An unread PDF has no known month, so only the combined file lists it.
            write_workbook(group, failures if args.output else [], output)
            print(f"Saved {output}")
        except PermissionError:
            not_saved = True
            print(f"NOT SAVED {output}: close it in Excel and run again")
        except FileNotFoundError:
            not_saved = True
            print(f"NOT SAVED {output}: that folder does not exist")
    if not_saved or failures or any(problems for _, problems in results):
        sys.exit(1)


if __name__ == "__main__":
    main()

# Church report scripts

| Script | Reads from | Saves to |
|---|---|---|
| `revenue_report.py` | Bank statement PDFs in `bank_statements` | `revenue_outputs` |
| `expense_report.py` | The expense form's Google Sheet (read only) | `expense_outputs` |
| `income_statement.py` | One revenue report, one expense report and `budget_template_2026_Final.xlsx` | `income_statements` |

**Run order:** run `revenue_report.py` and `expense_report.py` first, in either order. Then run `income_statement.py`, which uses the reports they create.

Running the same report again replaces the earlier file. Close it in Excel first.

## Folder structure

```
mgc_finance/
├── bank_statements/                  # put statement PDFs here
│   └── eStmt_2026-11-30.pdf
├── revenue_outputs/                  # created by revenue_report.py
│   └── revenue_report_112026.xlsx
├── expense_outputs/                  # created by expense_report.py
│   └── expense_report_112026_paid.xlsx
├── income_statements/                # created by income_statement.py
│   └── income_statement_112026_paid.xlsx
├── .venv3.14/                        # Python environment (see Setup)
├── .gitignore
├── budget_template_2026_Final.xlsx   # account mapping (Master_Accounts tab)
├── expense_report.py
├── income_statement.py
├── revenue_report.py
├── requirements.txt
└── README.md
```

Git keeps the four data folders but ignores the files in them, and it ignores `.venv3.14`. Each person adds their own statements and creates their own environment.

## Setup (once)

Install Python 3.10 or later. Then open PowerShell in this folder and run:

```powershell
python -m venv .venv3.14
.\.venv3.14\Scripts\Activate.ps1
python -m pip install -r requirements.txt
```

On a Mac:

```bash
python3 -m venv .venv3.14
source .venv3.14/bin/activate
python -m pip install -r requirements.txt
```

Activate the environment each time you open a new terminal, before running the scripts. If PowerShell blocks activation, run this first: `Set-ExecutionPolicy -Scope Process RemoteSigned`

## revenue_report.py

| Argument | Required? | Options | Default |
|---|---|---|---|
| `statement` | No | One or more PDF file names in `bank_statements`. Type the name only, without the word `statement`. | Every PDF in `bank_statements` |
| `-o`, `--output` | No | An `.xlsx` file name, to put all statements in one workbook | One `revenue_report_MMYYYY.xlsx` per month |

```powershell
# One statement
python revenue_report.py eStmt_2026-11-30.pdf

# Several statements
python revenue_report.py eStmt_2026-10-30.pdf eStmt_2026-11-30.pdf

# Every statement, one report per month
python revenue_report.py
```

## expense_report.py

| Argument | Required? | Options | Default |
|---|---|---|---|
| `--timeperiod` | Yes | `MMYYYY` for a month (`012026`) or `YYYY` for a year (`2026`) | None |
| `--whether_paid` | No | `TRUE`: paid expenses only, by `Paid_Date`<br>`FALSE`: all expenses, by `Submission_timestamp` | `TRUE` |
| `--source` | No | A CSV file downloaded from the sheet, needed only if the sheet is private | The Google Sheet |

```powershell
# Paid, one month: expense_report_112026_paid.xlsx
python expense_report.py --timeperiod 112026

# Paid, whole year: expense_report_2026_paid.xlsx
python expense_report.py --timeperiod 2026

# Paid and unpaid, one month: expense_report_112026_submission.xlsx
python expense_report.py --timeperiod 112026 --whether_paid FALSE

# Paid and unpaid, whole year: expense_report_2026_submission.xlsx
python expense_report.py --timeperiod 2026 --whether_paid FALSE

```

`NOT INCLUDED, sheet row ...` means that expense is not in the totals. Fix that row in the Google Sheet and run the report again.

## income_statement.py

**Run `revenue_report.py` and `expense_report.py` for the same month before this script.** If you change the Google Sheet or a statement, run that report again first, then this script.

| Argument | Required? | Options |
|---|---|---|
| `--revenue` | Yes | A file name in `revenue_outputs` |
| `--expense` | Yes | A file name in `expense_outputs`, ending in `_paid` or `_submission` |

```powershell
# Paid expenses: income_statement_112026_paid.xlsx
python income_statement.py --revenue revenue_report_112026.xlsx --expense expense_report_112026_paid.xlsx

# Paid and unpaid expenses: income_statement_112026_submission.xlsx
python income_statement.py --revenue revenue_report_112026.xlsx --expense expense_report_112026_submission.xlsx
```

Accounts come from the `Master_Accounts` tab of the budget template. The `data` tab includes donor names, so remove it before sharing the file.

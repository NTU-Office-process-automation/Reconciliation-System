# GUI Guide: Accrued Interest Reconciliation Robot

A Python app that checks a bank treasury system's daily accrued interest postings.
It recalculates the accrued interest for every trade, compares it with what the
treasury system posted, and flags any differences for back office review.

The robot only flags. It never changes the books.

Group project for AN6821 Office Process Automation with Python (NTU MSBA).

## Reports covered

Fixed Income, FRN, MBS, Money Market, Repo, Metal Deposit

## Install

You need Python 3.10 or newer.

```
pip install -r requirements.txt
```

## Run

1. Create test input files:
   ```
   python make_test_folder.py
   ```
2. Start the app:
   ```
   streamlit run app.py
   ```
3. Your browser opens at http://localhost:8501. Upload all six files from the
   `test_input` folder and click **Run reconciliation**.

## Inputs

The app expects six daily export files (CSV or Excel). Each file name must contain:

| Keyword | Contents |
|---|---|
| `EOD_PostingReport` | EOD accounting postings |
| `EDW_FI_ALL` | Fixed income transactions (FI, FRN, MBS) |
| `EDW_REPO_ALL` | Repo transactions |
| `EDW_MM_ALL` | Money market transactions (loan, deposit, metal) |
| `BONDREPORT` | Static data / securities profile |
| `QUOTES` | Market data / quotes |

## Tolerance

Differences of 1 or less (in the posting currency, e.g. $1, S$1, Rp 1) are treated
as rounding and not flagged. This follows accounting practice and is fixed in the
code (`TOLERANCE` in the pipeline), not editable in the app.

## Outputs

* On screen: accounts checked, exceptions, error rate, a doughnut chart showing which
  reports the errors are in, and a table of accounting records to review (with
  currency, and debit and credit accounts masked)
* An Excel exception report (Summary sheet with chart, plus an Exceptions sheet)

## Project status

The GUI currently runs on `pipeline_stub.py`, which returns dummy results.
The real reconciliation logic will replace it with the same `run_reconciliation`
function (see the top of `pipeline_stub.py` for the format).

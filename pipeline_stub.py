"""
pipeline_stub.py
----------------
TEMPORARY stand-in for the real reconciliation pipeline.

The GUI only ever calls ONE function: run_reconciliation(...).
When the real logic is ready, the team provides a function with the SAME
name, inputs and outputs, and changes one import line in app.py.

Contract (agree this with the logic / output teammates):

    run_reconciliation(input_dir, output_dir, tolerance, progress,
                       effective_date=None, instruments=None) -> dict

    input_dir      : folder containing the daily exports (CSV or Excel)
    output_dir     : folder where the exception report should be saved
    tolerance      : float, e.g. 0.01 (differences at or below this are ignored)
    progress       : callback, call progress(percent_0_to_100, "status text")
    effective_date : datetime.date chosen by the user (None = latest in files)
    instruments    : list of names from INSTRUMENTS to check (None = all)

    returns {
        "trades_checked": int,
        "exceptions":     pandas.DataFrame with columns EXCEPTION_COLUMNS,
        "by_instrument":  pandas.DataFrame with columns SUMMARY_COLUMNS,
        "total_variance": float  (sum of absolute differences),
        "report_path":    str    (path of the Excel report written)
    }
"""

import os
import random
import time
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.chart import DoughnutChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.series import DataPoint
from openpyxl.styles import Font, PatternFill

# The six reports, in a FIXED order. Colours follow this order everywhere.
INSTRUMENTS = ["Fixed Income", "FRN", "MBS", "Money Market", "Repo", "Metal Deposit"]
INSTRUMENT_COLORS = {          # fixed colour per instrument (app + Excel)
    "Fixed Income": "#257de0",
    "FRN": "#f47230",
    "MBS": "#00b894",
    "Money Market": "#f2a600",
    "Repo": "#ee7fac",
    "Metal Deposit": "#008a17",
}

# Input files from Alfa's task 1. A file counts as present if its name
# contains the keyword (case-insensitive), e.g. EDW_FI_ALL_20270105.csv.
REQUIRED_FILES = {
    "EOD_PostingReport": "EOD accounting postings",
    "EDW_FI_ALL": "Fixed income transactions (FI, FRN, MBS)",
    "EDW_REPO_ALL": "Repo transactions",
    "EDW_MM_ALL": "Money market transactions (loan, deposit, metal)",
    "BONDREPORT": "Static data / securities profile",
    "QUOTES": "Market data / quotes",
}
INPUT_TYPES = ("csv", "xlsx")

EXCEPTION_COLUMNS = [
    "Instrument", "Posting Id", "Product", "Book", "Posted Amount",
    "Recalculated Amount", "Difference", "Likely Reason",
]
SUMMARY_COLUMNS = ["Instrument", "Trades Checked", "Exceptions", "Error Rate %"]


def check_input_folder(input_dir):
    """Return the keywords of required files that are missing (empty = OK)."""
    files = [f.lower() for f in os.listdir(input_dir)
             if f.lower().endswith(tuple("." + t for t in INPUT_TYPES))]
    return [key for key in REQUIRED_FILES if not any(key.lower() in f for f in files)]


def run_reconciliation(input_dir, output_dir, tolerance, progress,
                       effective_date=None, instruments=None):
    """Fake pipeline: pretends to work, returns made-up exceptions."""
    instruments = instruments or INSTRUMENTS
    products = {
        "Fixed Income": ["T 3 3/8 05/15/33", "ALTA 1.3 07/22/30", "KSA 2.969 10/29/29"],
        "FRN": ["FRN IDR 2029", "FRN IDR 2031"],
        "MBS": ["FNMA Pool 4.0 2052", "GNMA Pool 3.5 2050"],
        "Money Market": ["USD Term Deposit 1M", "IDR Loan 3M"],
        "Repo": ["Reverse Repo 7D", "Repo Triparty 14D"],
        "Metal Deposit": ["Gold Lease 3M"],
    }
    books = ["USD-GOV", "USD-SSA", "IDR-ASSET", "USD-INV-AC"]
    reasons = ["Stale bond profile", "Wrong day count", "Rate mismatch",
               "Missing market data", "Pool factor not updated"]

    progress(5, "Reading input files...")
    time.sleep(0.4)
    progress(15, "Checking static and market data for stale records...")
    time.sleep(0.4)

    exc_rows, summary_rows = [], []
    for i, inst in enumerate(instruments):
        pct = 20 + int(70 * (i + 1) / len(instruments))
        progress(pct, f"Recalculating and comparing: {inst}...")
        time.sleep(0.4)

        n_trades = random.randint(150, 1200)
        n_exc = 0
        for _ in range(random.randint(0, 12)):
            posted = round(random.uniform(1_000, 900_000), 2)
            recalc = round(posted * random.uniform(0.95, 1.05), 2)
            diff = round(posted - recalc, 2)
            if abs(diff) <= tolerance:
                continue
            n_exc += 1
            reason = random.choice(reasons if inst == "MBS" else reasons[:-1])
            exc_rows.append([inst, random.randint(267000000, 267999999),
                             random.choice(products[inst]), random.choice(books),
                             posted, recalc, diff, reason])
        summary_rows.append([inst, n_trades, n_exc, round(100 * n_exc / n_trades, 2)])

    exceptions = pd.DataFrame(exc_rows, columns=EXCEPTION_COLUMNS)
    by_instrument = pd.DataFrame(summary_rows, columns=SUMMARY_COLUMNS)

    progress(95, "Writing exception report...")
    report_path = write_report(exceptions, by_instrument, output_dir, effective_date)

    progress(100, "Done")
    return {
        "trades_checked": int(by_instrument["Trades Checked"].sum()),
        "exceptions": exceptions,
        "by_instrument": by_instrument,
        "total_variance": float(exceptions["Difference"].abs().sum()) if len(exceptions) else 0.0,
        "report_path": report_path,
    }


def write_report(exceptions, by_instrument, output_dir, effective_date=None):
    """Excel report: Summary sheet with a doughnut chart + Exceptions sheet.

    Example for the output teammates; they can replace or restyle it.
    """
    os.makedirs(output_dir, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    path = os.path.join(output_dir, f"exception_report_{stamp}.xlsx")

    with pd.ExcelWriter(path, engine="openpyxl") as xw:
        by_instrument.to_excel(xw, sheet_name="Summary", index=False, startrow=2)
        exceptions.to_excel(xw, sheet_name="Exceptions", index=False)

    wb = load_workbook(path)
    ws = wb["Summary"]
    date_txt = effective_date.isoformat() if effective_date else "latest"
    ws["A1"] = f"Accrued Interest Reconciliation: effective date {date_txt}"
    ws["A1"].font = Font(bold=True, size=14)
    header_fill = PatternFill("solid", fgColor="303B4D")
    for cell in ws[3]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for col, width in zip("ABCD", (18, 16, 12, 14)):
        ws.column_dimensions[col].width = width

    # Doughnut: share of exceptions by instrument (only if there are any)
    n = len(by_instrument)
    if exceptions.shape[0] > 0:
        chart = DoughnutChart(holeSize=55)
        chart.title = "Where the errors are (share of exceptions)"
        data = Reference(ws, min_col=3, min_row=3, max_row=3 + n)
        cats = Reference(ws, min_col=1, min_row=4, max_row=3 + n)
        chart.add_data(data, titles_from_data=True)
        chart.set_categories(cats)
        series = chart.series[0]
        for idx, inst in enumerate(by_instrument["Instrument"]):
            pt = DataPoint(idx=idx)
            pt.graphicalProperties.solidFill = INSTRUMENT_COLORS[inst].lstrip("#")
            pt.graphicalProperties.line.solidFill = "FFFFFF"
            series.dPt.append(pt)
        series.dLbls = DataLabelList()
        series.dLbls.showPercent = True
        series.dLbls.showVal = False
        series.dLbls.showCatName = False
        series.dLbls.showSerName = False
        series.dLbls.showLegendKey = False
        chart.width, chart.height = 14, 9
        ws.add_chart(chart, "F3")

    # Print the summary on one landscape page
    ws.page_setup.orientation = "landscape"
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True

    ex = wb["Exceptions"]
    for cell in ex[1]:
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = header_fill
    for col, width in zip("ABCDEFGH", (14, 11, 22, 13, 15, 19, 13, 24)):
        ex.column_dimensions[col].width = width
    for row in ex.iter_rows(min_row=2, min_col=5, max_col=7):
        for cell in row:
            cell.number_format = "#,##0.00"
    wb.save(path)
    return path

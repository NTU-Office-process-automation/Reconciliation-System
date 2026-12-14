"""
Faulty Records Report - final step of the End-of-Day (EOD) workflow.

Input : records that the previous step flagged as faulty / suspicious, in the
        standard EOD column order (Excel .xlsx/.xls or .csv, or a pandas
        DataFrame passed in from the previous step).
Output: faulty_records_<YYYYMMDD_HHMMSS>.xlsx  (downloadable report)
        + optional email to the responsible person with the report attached.

Usage examples
--------------
    # Only build the Excel file
    python faulty_records_report.py flagged.xlsx

    # Build it and email it
    python faulty_records_report.py flagged.xlsx --to ops.lead@company.com --cc team@company.com

    # Build it and write the email to a .eml file instead of sending (for testing)
    python faulty_records_report.py flagged.xlsx --to ops.lead@company.com --dry-run

    # Send through the Outlook desktop app (classic Outlook, already signed in)
    python faulty_records_report.py flagged.csv --to ops.lead@company.com --via outlook

SMTP settings are read from a .env file next to this script, or from environment
variables (never hard-code passwords):
    SMTP_HOST      e.g. smtp.office365.com  or  smtp.gmail.com
    SMTP_PORT      default 587 (STARTTLS)
    SMTP_USER      login / sender address
    SMTP_PASSWORD  password or app password
    SMTP_FROM      optional sender address (defaults to SMTP_USER)
"""

import argparse
import logging
import os
import smtplib
import sys
from datetime import datetime
from email.message import EmailMessage
from pathlib import Path

import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

# Load SMTP_* settings from a .env file next to this script, if present.
# Variables already set in the environment take priority.
try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().parent / ".env")
except ImportError:
    pass  # python-dotenv not installed - fall back to normal environment variables

# --------------------------------------------------
# 1. CONFIGURATION
# --------------------------------------------------

EXPECTED_COLUMNS = [
    "Posting Id", "Trade Id", "Event Type", "Posting Description", "Amount",
    "Posting Currency", "Posting Type", "DebitAccount", "CreditAccount",
    "Posting Linked Id", "Original Event", "Effective Date", "Booking Date",
    "Accounting Rule", "Sent Date", "Posting Update Time", "TradeStatus",
    "Matching", "Creation Date", "Posting Other Amount", "Acc Book Name",
    "Posting Transfer Id", "CounterParty.Short Name", "Book",
    "SegDebitAccount", "SegCreditAccount", "Product Type", "Product Subtype",
    "Trade Product Description", "FX Spot Rate", "FX Far AllIn Rate",
    "TRADE_KEYWORD.1_FIProductType", "TRADE_KEYWORD.1_MMProductType",
    "TRADE_KEYWORD.1_RepoProductType", "Exchange Rate", "Exchange Rate Type",
]

DATE_COLUMNS = ["Effective Date", "Booking Date", "Sent Date", "Creation Date"]
DATETIME_COLUMNS = ["Posting Update Time"]
NUMERIC_COLUMNS = ["Amount", "Posting Other Amount", "FX Spot Rate",
                   "FX Far AllIn Rate", "Exchange Rate"]
# Kept as text so long IDs are not turned into 1.23E+15 by Excel
ID_COLUMNS = ["Posting Id", "Trade Id", "Posting Linked Id", "Posting Transfer Id",
              "DebitAccount", "CreditAccount", "SegDebitAccount", "SegCreditAccount"]

OUTPUT_DIR = Path(__file__).resolve().parent / "faulty_reports"

HEADER_FILL = PatternFill("solid", fgColor="1F3864")
HEADER_FONT = Font(bold=True, color="FFFFFF")
ALT_ROW_FILL = PatternFill("solid", fgColor="F2F2F2")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)

logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)s  %(message)s")
log = logging.getLogger("faulty_records")


# --------------------------------------------------
# 2. LOAD & VALIDATE INPUT
# --------------------------------------------------

def load_records(source) -> pd.DataFrame:
    """Accept a DataFrame, or a path to .xlsx/.xls/.csv, and return a DataFrame."""
    if isinstance(source, pd.DataFrame):
        df = source.copy()
    else:
        path = Path(source)
        if not path.exists():
            raise FileNotFoundError(f"Input file not found: {path}")
        if path.suffix.lower() == ".csv":
            df = pd.read_csv(path, dtype={c: str for c in ID_COLUMNS})
        else:
            df = pd.read_excel(path, dtype={c: str for c in ID_COLUMNS})
    log.info("Loaded %d record(s)", len(df))
    return df


def validate_and_clean(df: pd.DataFrame) -> pd.DataFrame:
    """Check columns, put them in the standard order and fix data types."""
    df.columns = [str(c).strip() for c in df.columns]

    # If the previous step sent data without headers but with the right
    # number of columns, apply the standard headers positionally.
    missing = [c for c in EXPECTED_COLUMNS if c not in df.columns]
    if missing and len(df.columns) == len(EXPECTED_COLUMNS) and len(missing) == len(EXPECTED_COLUMNS):
        log.warning("No matching headers found - assigning standard column names by position")
        df.columns = EXPECTED_COLUMNS
        missing = []

    if missing:
        raise ValueError(f"Input is missing required column(s): {missing}")

    extra = [c for c in df.columns if c not in EXPECTED_COLUMNS]
    if extra:
        log.info("Keeping extra column(s) from previous step at the end: %s", extra)

    df = df[EXPECTED_COLUMNS + extra]          # enforce standard order
    df = df.dropna(how="all")                  # drop completely blank rows

    for col in DATE_COLUMNS + DATETIME_COLUMNS:
        df[col] = pd.to_datetime(df[col], errors="coerce")
    for col in NUMERIC_COLUMNS:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    for col in ID_COLUMNS:
        df[col] = df[col].astype("string").str.strip()

    return df.reset_index(drop=True)


# --------------------------------------------------
# 3. BUILD THE EXCEL REPORT
# --------------------------------------------------

def _style_sheet(ws, df: pd.DataFrame):
    """Header colours, borders, banded rows, formats, widths, filter, frozen header."""
    for cell in ws[1]:
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = BORDER
    ws.row_dimensions[1].height = 32

    col_index = {name: i + 1 for i, name in enumerate(df.columns)}
    for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
        for cell in row:
            cell.border = BORDER
            if cell.row % 2 == 0:
                cell.fill = ALT_ROW_FILL

    def set_format(cols, fmt):
        for c in cols:
            if c in col_index:
                letter = get_column_letter(col_index[c])
                for cell in ws[letter][1:]:
                    cell.number_format = fmt

    set_format(DATE_COLUMNS, "dd-mmm-yyyy")
    set_format(DATETIME_COLUMNS, "dd-mmm-yyyy hh:mm:ss")
    set_format(["Amount", "Posting Other Amount"], "#,##0.00")
    set_format(["FX Spot Rate", "FX Far AllIn Rate", "Exchange Rate"], "0.000000")

    for name, idx in col_index.items():
        sample = df[name].astype(str).head(200).map(len).max() if len(df) else 0
        width = min(max(len(name), int(sample or 0)) + 2, 45)
        ws.column_dimensions[get_column_letter(idx)].width = width

    ws.freeze_panes = "C2"   # keep header + Posting Id / Trade Id visible
    ws.auto_filter.ref = ws.dimensions


def _build_summary(df: pd.DataFrame, generated_at: datetime) -> pd.DataFrame:
    rows = [
        ("Report generated", generated_at.strftime("%d-%b-%Y %H:%M:%S")),
        ("Total faulty / suspicious records", len(df)),
        ("Distinct trades affected", df["Trade Id"].nunique()),
    ]
    if df["Booking Date"].notna().any():
        rows.append(("Booking date range",
                     f"{df['Booking Date'].min():%d-%b-%Y} to {df['Booking Date'].max():%d-%b-%Y}"))
    summary = pd.DataFrame(rows, columns=["Metric", "Value"])

    breakdowns = []
    for col in ["Posting Currency", "Event Type", "Book", "TradeStatus"]:
        grp = (df.groupby(df[col].fillna("(blank)"))
                 .agg(Records=("Posting Id", "count"), Total_Amount=("Amount", "sum"))
                 .reset_index()
                 .rename(columns={col: "Value", "Total_Amount": "Total Amount"}))
        grp.insert(0, "Breakdown By", col)
        breakdowns.append(grp)
    return summary, pd.concat(breakdowns, ignore_index=True)


def generate_report(df: pd.DataFrame, output_dir: Path = OUTPUT_DIR) -> Path:
    """Write faulty_records_<timestamp>.xlsx and return its path."""
    output_dir.mkdir(parents=True, exist_ok=True)
    generated_at = datetime.now()
    out_path = output_dir / f"faulty_records_{generated_at:%Y%m%d_%H%M%S}.xlsx"

    summary, breakdown = _build_summary(df, generated_at)

    with pd.ExcelWriter(out_path, engine="openpyxl",
                        datetime_format="dd-mmm-yyyy hh:mm:ss",
                        date_format="dd-mmm-yyyy") as writer:
        df.to_excel(writer, sheet_name="Faulty Records", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False, startrow=0)
        breakdown.to_excel(writer, sheet_name="Summary", index=False, startrow=len(summary) + 3)

        _style_sheet(writer.sheets["Faulty Records"], df)

        ws = writer.sheets["Summary"]
        for r in (1, len(summary) + 4):
            for cell in ws[r]:
                if cell.value is not None:
                    cell.fill = HEADER_FILL
                    cell.font = HEADER_FONT
        for letter, width in zip("ABCD", (34, 30, 12, 18)):
            ws.column_dimensions[letter].width = width
        for cell in ws["D"][len(summary) + 4:]:
            cell.number_format = "#,##0.00"

    log.info("Report written: %s", out_path)
    return out_path


# --------------------------------------------------
# 4. EMAIL THE REPORT
# --------------------------------------------------

def build_email(report_path: Path, df: pd.DataFrame, to, cc=None, sender=None) -> EmailMessage:
    msg = EmailMessage()
    msg["Subject"] = f"[EOD] Faulty / Suspicious Postings - {len(df)} record(s) - {datetime.now():%d-%b-%Y}"
    msg["From"] = sender or os.getenv("SMTP_FROM") or os.getenv("SMTP_USER", "eod-automation@localhost")
    msg["To"] = ", ".join(to)
    if cc:
        msg["Cc"] = ", ".join(cc)

    by_ccy = (df.groupby(df["Posting Currency"].fillna("(blank)"))["Amount"]
                .agg(["count", "sum"]))
    ccy_rows = "".join(
        f"<tr><td>{ccy}</td><td align='right'>{int(r['count'])}</td>"
        f"<td align='right'>{r['sum']:,.2f}</td></tr>" for ccy, r in by_ccy.iterrows())

    text = (f"Hello,\n\nThe End-of-Day check flagged {len(df)} faulty/suspicious posting(s) "
            f"across {df['Trade Id'].nunique()} trade(s).\n"
            f"Please review the attached file: {report_path.name}\n\n"
            "This is an automated message.")
    html = f"""
    <p>Hello,</p>
    <p>The End-of-Day check flagged <b>{len(df)}</b> faulty/suspicious posting(s)
       across <b>{df['Trade Id'].nunique()}</b> trade(s). Please review the attached file
       <b>{report_path.name}</b> and action as required.</p>
    <table border="1" cellpadding="4" cellspacing="0" style="border-collapse:collapse">
      <tr style="background:#1F3864;color:#fff"><th>Currency</th><th>Records</th><th>Total Amount</th></tr>
      {ccy_rows}
    </table>
    <p style="color:#777">This is an automated message from the EOD reconciliation workflow.</p>
    """
    msg.set_content(text)
    msg.add_alternative(html, subtype="html")

    msg.add_attachment(
        report_path.read_bytes(),
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=report_path.name,
    )
    return msg


def send_via_outlook(msg: EmailMessage, report_path: Path, dry_run: bool = False) -> None:
    """Send through the Outlook desktop app (classic Outlook for Windows).

    Uses the account already signed in to Outlook, so no password is needed.
    With dry_run the message opens as a draft in Outlook instead of being sent.
    """
    try:
        import win32com.client  # pip install pywin32
    except ImportError:
        raise RuntimeError("pywin32 is not installed - run: pip install pywin32")
    try:
        outlook = win32com.client.Dispatch("Outlook.Application")
    except Exception:
        raise RuntimeError("Could not open Outlook. Sending via Outlook needs classic Outlook for "
                           "Windows installed and signed in (the new Outlook app cannot be automated). "
                           "Use --via smtp instead.")

    mail = outlook.CreateItem(0)  # 0 = olMailItem
    mail.To = msg["To"].replace(",", ";")
    if msg["Cc"]:
        mail.CC = msg["Cc"].replace(",", ";")
    mail.Subject = msg["Subject"]
    mail.HTMLBody = msg.get_body(preferencelist=("html",)).get_content()
    mail.Attachments.Add(str(report_path.resolve()))

    if dry_run:
        mail.Display()
        log.info("Dry run - email NOT sent. Draft opened in Outlook for review.")
    else:
        mail.Send()
        log.info("Email sent via Outlook to %s", msg["To"])


def send_email(msg: EmailMessage, dry_run: bool = False, output_dir: Path = OUTPUT_DIR) -> None:
    if dry_run:
        eml_path = output_dir / f"email_preview_{datetime.now():%Y%m%d_%H%M%S}.eml"
        eml_path.write_bytes(bytes(msg))
        log.info("Dry run - email NOT sent. Preview saved to %s", eml_path)
        return

    host = os.getenv("SMTP_HOST")
    port = int(os.getenv("SMTP_PORT", "587"))
    user = os.getenv("SMTP_USER")
    password = os.getenv("SMTP_PASSWORD")
    if not host:
        raise RuntimeError("SMTP_HOST is not set - set the SMTP_* environment variables or use --dry-run")

    with smtplib.SMTP(host, port, timeout=30) as server:
        server.ehlo()
        if port != 25:
            server.starttls()
            server.ehlo()
        if user and password:
            server.login(user, password)
        server.send_message(msg)
    log.info("Email sent to %s", msg["To"])


# --------------------------------------------------
# 5. PIPELINE ENTRY POINT
# --------------------------------------------------

def run(source, to=None, cc=None, dry_run=False, output_dir: Path = OUTPUT_DIR, via=None):
    """Callable from the previous workflow step: run(flagged_df, to=[...]).

    via: "smtp" or "outlook"; defaults to the SEND_VIA setting, else "smtp".
    """
    via = (via or os.getenv("SEND_VIA") or "smtp").lower()
    df = validate_and_clean(load_records(source))

    if df.empty:
        log.info("No faulty records received - nothing to report.")
        return None

    report_path = generate_report(df, output_dir)

    if to:
        msg = build_email(report_path, df, to, cc)
        if via == "outlook":
            send_via_outlook(msg, report_path, dry_run=dry_run)
        else:
            send_email(msg, dry_run=dry_run, output_dir=output_dir)
    return report_path


def main():
    p = argparse.ArgumentParser(description="Generate faulty_records_<timestamp>.xlsx and email it.")
    p.add_argument("input", help="Flagged records file from the previous step (.xlsx/.xls/.csv)")
    p.add_argument("--to", nargs="+", help="Responsible person(s) email address")
    p.add_argument("--cc", nargs="+", help="CC recipients")
    p.add_argument("--out", default=str(OUTPUT_DIR), help="Output folder for the report")
    p.add_argument("--dry-run", action="store_true",
                   help="Don't send: save an .eml (smtp) or open a draft in Outlook (outlook)")
    p.add_argument("--via", choices=["smtp", "outlook"],
                   help="How to send: smtp (uses SMTP_* settings) or outlook (desktop app). "
                        "Default: SEND_VIA setting, else smtp")
    args = p.parse_args()

    try:
        path = run(args.input, args.to, args.cc, args.dry_run, Path(args.out), args.via)
        if path:
            print(f"\nReport ready for download: {path}")
    except Exception as exc:
        log.error("Failed: %s", exc)
        sys.exit(1)


if __name__ == "__main__":
    main()

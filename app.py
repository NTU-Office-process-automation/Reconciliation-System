"""
app.py
------
Streamlit GUI for the Accrued Interest Reconciliation Robot (AN6821 project).

Run:  streamlit run app.py
It opens in your browser at http://localhost:8501

After a run the results page offers:
    - the Excel exception report          (written by the pipeline)
    - the management summary PowerPoint   (built by recon_report.py)
    - the faulty records Excel            (built by faulty_records_report.py)
All can be downloaded. The user picks which to attach to the email. Email settings come from .env.

To switch from dummy data to the real pipeline, change ONE line below:
    from pipeline_stub import ...   ->   from pipeline import ...
"""

import os
import re
import tempfile
from datetime import date, datetime
from pathlib import Path

import altair as alt
import pandas as pd
import streamlit as st

import faulty_records_report
import recon_report

# ---- the only line to change when the real pipeline is ready -------------
from pipeline_stub import (
    INPUT_TYPES, INSTRUMENT_COLORS, INSTRUMENTS, REQUIRED_FILES, TOLERANCE,
    check_input_folder, mask_account, mask_accounts, run_reconciliation,
)
# ---------------------------------------------------------------------------

APP_TITLE = "Accrued Interest Reconciliation Robot"
OUTPUT_DIR = os.path.join(os.getcwd(), "output")
MONEY_COLS = ["Posted Amount", "Recalculated Amount", "Difference"]
XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
PPTX_MIME = "application/vnd.openxmlformats-officedocument.presentationml.presentation"

# Pipeline exception column -> EOD posting column used by the two report modules.
# Columns not listed here (Recalculated Amount, Difference, Likely Reason) keep their name.
EOD_COLUMN_MAP = {
    "Instrument": "Product Type",
    "Product": "Trade Product Description",
    "Debit Account": "DebitAccount",
    "Credit Account": "CreditAccount",
    "Currency": "Posting Currency",
    "Posted Amount": "Amount",
}
EOD_ACCOUNT_COLS = ["DebitAccount", "CreditAccount", "SegDebitAccount", "SegCreditAccount"]


def to_eod_records(exceptions):
    """Convert pipeline exceptions to the EOD layout, with account numbers masked.

    EOD columns the pipeline does not supply (e.g. Trade Id) are left blank. If it
    starts returning them under their EOD names, the reports pick them up.
    """
    df = exceptions.rename(columns=EOD_COLUMN_MAP)
    for col in faulty_records_report.EXPECTED_COLUMNS:
        if col not in df.columns:
            df[col] = None
    for col in EOD_ACCOUNT_COLS:
        df[col] = df[col].map(mask_account, na_action="ignore")
    return df


def build_summary_deck(records, as_of, source_name):
    """Write the management summary PowerPoint and return its path."""
    cfg = recon_report.load_config()
    text_df = records.astype(object).where(records.notna(), "").astype(str)  # the module works on text
    deck = recon_report.build_deck(text_df, pd.Timestamp(as_of), Path(source_name), cfg)
    os.makedirs(OUTPUT_DIR, exist_ok=True)
    path = os.path.join(OUTPUT_DIR, f"Recon_Summary_{as_of:%Y%m%d}_{datetime.now():%H%M%S}.pptx")
    deck.save(path)
    return path


def add_reports(result, as_of):
    """Add the PowerPoint and faulty records Excel to result. One failing does not stop the other."""
    result["report_errors"] = []
    records = to_eod_records(result["exceptions"])
    try:
        source_name = os.path.basename(result.get("report_path") or "reconciliation run")
        result["deck_path"] = build_summary_deck(records, as_of, source_name)
    except Exception as exc:
        result["report_errors"].append(f"Could not create the PowerPoint summary: {exc}")
    if not records.empty:
        try:
            clean = faulty_records_report.validate_and_clean(records)
            result["faulty_path"] = str(faulty_records_report.generate_report(clean, Path(OUTPUT_DIR)))
            result["faulty_records"] = clean
        except Exception as exc:
            result["report_errors"].append(f"Could not create the faulty records Excel: {exc}")


def parse_emails(raw):
    """Split a comma / semicolon / space separated list. Returns (addresses, invalid ones)."""
    emails = [e for e in re.split(r"[,;\s]+", raw) if e]
    return emails, [e for e in emails if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", e)]


def send_report(paths, records, to, cc):
    """Email the chosen files by SMTP or Outlook (SEND_VIA in .env)."""
    msg = faulty_records_report.build_email(paths, records, to, cc)
    if (os.getenv("SEND_VIA") or "smtp").lower() == "outlook":
        faulty_records_report.send_via_outlook(msg, paths)
    else:
        faulty_records_report.send_email(msg)


def download(label, path, mime):
    """Download button for a file on disk. Shows nothing if the file is not there."""
    if path and os.path.exists(path):
        with open(path, "rb") as fh:
            st.download_button(label, fh.read(), file_name=os.path.basename(path), mime=mime,
                               use_container_width=True)


st.set_page_config(page_title=APP_TITLE, page_icon=":material/account_balance:", layout="wide")
st.markdown(f"<style>{(Path(__file__).parent / 'styles.css').read_text(encoding='utf-8')}</style>",
            unsafe_allow_html=True)

st.markdown(
    f"<div class='masthead'><h1>{APP_TITLE}</h1>"
    "<p>Recalculates accrued interest for every trade, compares it with the treasury "
    "system's EOD posting, and flags any differences for back office review. "
    "The robot only flags. It never changes the books.</p></div>",
    unsafe_allow_html=True,
)


def file_checklist(names):
    """HTML list of the required files, marking those found in the uploaded names."""
    rows = []
    for key, desc in REQUIRED_FILES.items():
        found = any(key.lower() in name.lower() for name in names)
        state = "<span class='state ok'>Received</span>" if found else "<span class='state'>Needed</span>"
        rows.append(f"<li><span><b>{key}</b><small>{desc}</small></span>{state}</li>")
    return f"<ul class='checklist'>{''.join(rows)}</ul>"


def verdict(title, detail, clean=False):
    """Headline result: red when there are exceptions, green when clean."""
    st.markdown(f"<div class='verdict{' clean' if clean else ''}'><strong>{title}</strong>{detail}</div>",
                unsafe_allow_html=True)


# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("Settings")
    effective_date = st.date_input("Effective date", value=date.today(), format="DD/MM/YYYY")
    instruments = st.multiselect("Reports to check", INSTRUMENTS, default=INSTRUMENTS)
    tolerance = TOLERANCE  # fixed by accounting policy, not editable
    st.markdown(f"**Tolerance:** {TOLERANCE:,.2f} in any currency")
    st.caption(
        "Fixed by accounting policy. Differences of this amount or less are "
        "treated as rounding and not flagged."
    )
    st.divider()
    st.markdown("**Reports are also saved to**")
    st.caption(OUTPUT_DIR.replace("\\", "\\\\"))  # escaped so markdown keeps the backslashes

# ------------------------------------------------------------- step 1: upload
st.subheader("1. Upload the daily exports", anchor=False)
upload_col, check_col = st.columns([3, 2], gap="large")
with upload_col:
    uploads = st.file_uploader(
        f"Drop all {len(REQUIRED_FILES)} files here (CSV or Excel)",
        type=list(INPUT_TYPES), accept_multiple_files=True,
    )
with check_col:
    st.markdown("Required files (the file name must contain)")
    st.markdown(file_checklist([f.name for f in uploads]), unsafe_allow_html=True)

# --------------------------------------------------------------- step 2: run
st.subheader("2. Run", anchor=False)
ready = bool(uploads) and bool(instruments)
run_clicked = st.button("Run reconciliation", type="primary", disabled=not ready)
if not uploads:
    st.caption("Upload the daily export files to enable Run.")
elif not instruments:
    st.caption("Choose at least one report to check in the sidebar.")

if run_clicked:
    # Save uploads to a temporary folder so the pipeline can read them by path.
    input_dir = tempfile.mkdtemp(prefix="recon_input_")
    for f in uploads:
        with open(os.path.join(input_dir, f.name), "wb") as out:
            out.write(f.getbuffer())

    missing = check_input_folder(input_dir)
    if missing:
        st.error("These required files are missing:\n\n" + "\n".join(
            f"- `{m}` ({REQUIRED_FILES[m]})" for m in missing))
    else:
        bar = st.progress(0, text="Starting...")

        def progress(pct, msg):
            bar.progress(int(pct), text=msg)

        try:
            new_result = run_reconciliation(
                input_dir, OUTPUT_DIR, tolerance, progress,
                effective_date=effective_date, instruments=instruments,
            )
            add_reports(new_result, effective_date)
            st.session_state["result"] = new_result
            bar.empty()
        except Exception as exc:  # show pipeline errors instead of crashing
            st.session_state.pop("result", None)
            st.error(f"Something went wrong: {exc}")


def doughnut(by_instrument):
    """Share of exceptions by instrument. Colours are fixed per instrument."""
    data = by_instrument[by_instrument["Exceptions"] > 0].copy()
    total = data["Exceptions"].sum()
    data["Share"] = data["Exceptions"] / total
    data["Label"] = (data["Share"] * 100).round(0).astype(int).astype(str) + "%"
    data["order"] = data["Instrument"].map(INSTRUMENTS.index)

    color = alt.Color(
        "Instrument:N",
        scale=alt.Scale(domain=INSTRUMENTS, range=[INSTRUMENT_COLORS[i] for i in INSTRUMENTS]),
        legend=alt.Legend(title=None, orient="bottom", columns=3, labelFontSize=13, labelColor="#1F2937"),
    )
    base = alt.Chart(data).encode(
        theta=alt.Theta("Exceptions:Q", stack=True),
        order=alt.Order("order:Q"),
    )
    ring = base.mark_arc(innerRadius=78, outerRadius=125, stroke="white", strokeWidth=2).encode(
        color=color,
        tooltip=[
            alt.Tooltip("Instrument:N"),
            alt.Tooltip("Exceptions:Q"),
            alt.Tooltip("Share:Q", format=".1%", title="Share of errors"),
        ],
    )
    labels = base.mark_text(radius=146, fontSize=13).encode(text="Label:N")
    centre = alt.Chart(pd.DataFrame({"t": [f"{total}"], "s": ["exceptions"]}))
    centre_num = centre.mark_text(fontSize=30, fontWeight="bold", dy=-8, color="#1B2A4A").encode(text="t:N")
    centre_txt = centre.mark_text(fontSize=13, dy=18, color="#666666").encode(text="s:N")
    return (ring + labels + centre_num + centre_txt).properties(height=400)


# ----------------------------------------------------------- step 3: results
result = st.session_state.get("result")
if result:
    st.subheader("3. Results", anchor=False)
    exc = result["exceptions"]
    by_inst = result["by_instrument"]

    if exc.empty:
        verdict("All records matched within tolerance", "Nothing to review today.", clean=True)
    else:
        worst = by_inst.loc[by_inst["Exceptions"].idxmax()]
        verdict(f"{len(exc):,} exception{'s' if len(exc) != 1 else ''} to review",
                f"Most are in {worst['Instrument']} ({worst['Exceptions']:,} of {len(exc):,})."
                if worst["Exceptions"] * 2 > len(exc) else
                f"Highest count: {worst['Instrument']} ({worst['Exceptions']:,} of {len(exc):,}).")

    c1, c2, c3 = st.columns(3)
    c1.metric("Accounts checked", f"{result['accounts_checked']:,}")
    c2.metric("Exceptions", f"{len(exc):,}")
    c3.metric("Error rate", f"{100 * len(exc) / max(result['accounts_checked'], 1):.2f}%")

    if not exc.empty:
        left, right = st.columns(2, gap="large")
        with left:
            st.markdown("#### Where the errors are")
            try:
                st.altair_chart(doughnut(by_inst), width="stretch")
            except TypeError:  # older Streamlit versions
                st.altair_chart(doughnut(by_inst), use_container_width=True)
        with right:
            st.markdown("#### By report")
            st.dataframe(
                by_inst.style.format({"Accounts Checked": "{:,}", "Error Rate %": "{:.2f}%"}),
                hide_index=True, use_container_width=True,
                column_config={"Error Rate %": "Error Rate"},
            )

        title_col, pick_col = st.columns([3, 1], vertical_alignment="bottom")
        title_col.markdown("#### Accounting records to review")
        pick = pick_col.selectbox("Show exceptions for", ["All reports"] + list(by_inst["Instrument"]))
        shown = exc if pick == "All reports" else exc[exc["Instrument"] == pick]
        shown = mask_accounts(shown)  # never show full account numbers
        styled = shown.style.format({c: "{:,.2f}" for c in MONEY_COLS})
        highlight = lambda v: "color: #B42318; font-weight: bold"
        # pandas 2.1+ uses .map, older versions use .applymap
        styled = (styled.map if hasattr(styled, "map") else styled.applymap)(highlight, subset=["Difference"])
        # Short headings so Difference and Likely Reason fit without scrolling
        st.dataframe(styled, hide_index=True, use_container_width=True, column_config={
            "Debit Account": "Debit", "Credit Account": "Credit", "Currency": "Ccy",
            "Posted Amount": "Posted", "Recalculated Amount": "Recalculated",
        })

    # -------------------------------------------------- step 4: reports
    st.subheader("4. Reports", anchor=False)
    for message in result["report_errors"]:
        st.error(message)

    files = {label: (path, mime) for label, path, mime in (
        ("PowerPoint summary", result.get("deck_path"), PPTX_MIME),
        ("Faulty records Excel", result.get("faulty_path"), XLSX_MIME),
        ("Excel exception report", result.get("report_path"), XLSX_MIME),
    ) if path and os.path.exists(path)}

    download_col, email_col = st.columns([2, 3], gap="large")
    with download_col:
        st.markdown("#### Download")
        for label, (path, mime) in files.items():
            download(label, path, mime)

    if "faulty_records" in result:  # the email text summarises these records
        with email_col:
            st.markdown("#### Email")
            with st.form("email_form"):
                chosen = st.multiselect("Files to attach", list(files), default=list(files))
                to_raw = st.text_input("To", placeholder="ops.lead@company.com, team@company.com")
                cc_raw = st.text_input("CC (optional)")
                send_clicked = st.form_submit_button("Send email", type="primary")
            if send_clicked:
                to, bad_to = parse_emails(to_raw)
                cc, bad_cc = parse_emails(cc_raw)
                if not chosen:
                    st.warning("Choose at least one file to attach.")
                elif not to:
                    st.warning("Enter at least one address in To.")
                elif bad_to or bad_cc:
                    st.warning("These addresses do not look valid: " + ", ".join(bad_to + bad_cc))
                else:
                    try:
                        with st.spinner("Sending..."):
                            send_report([files[label][0] for label in chosen], result["faulty_records"], to, cc)
                        st.success("Email sent to " + ", ".join(to + cc))
                    except Exception as exc:
                        st.error(f"Email not sent: {exc}")

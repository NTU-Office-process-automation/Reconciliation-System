"""
app.py
------
Streamlit GUI for the Accrued Interest Reconciliation Robot (AN6821 project).

Run:  streamlit run app.py
It opens in your browser at http://localhost:8501

To switch from dummy data to the real pipeline, change ONE line below:
    from pipeline_stub import ...   ->   from pipeline import ...
"""

import os
import tempfile
from datetime import date

import altair as alt
import pandas as pd
import streamlit as st

# ---- the only line to change when the real pipeline is ready -------------
from pipeline_stub import (
    INPUT_TYPES, INSTRUMENT_COLORS, INSTRUMENTS, REQUIRED_FILES, TOLERANCE,
    check_input_folder, mask_accounts, run_reconciliation,
)
# ---------------------------------------------------------------------------

APP_TITLE = "Accrued Interest Reconciliation Robot"
OUTPUT_DIR = os.path.join(os.getcwd(), "output")
MONEY_COLS = ["Posted Amount", "Recalculated Amount", "Difference"]

st.set_page_config(page_title=APP_TITLE, page_icon="🏦", layout="wide")

st.title("🏦 " + APP_TITLE)
st.caption(
    "Recalculates accrued interest for every trade, compares it with the "
    "treasury system's EOD posting, and flags any differences for back office review. "
    "The robot only flags. It never changes the books."
)

# ------------------------------------------------------------------ sidebar
with st.sidebar:
    st.header("Settings")
    effective_date = st.date_input("Effective date", value=date.today())
    instruments = st.multiselect("Reports to check", INSTRUMENTS, default=INSTRUMENTS)
    tolerance = TOLERANCE  # fixed by accounting policy, not editable
    st.markdown(f"**Tolerance:** {TOLERANCE:,.2f} in any currency")
    st.caption(
        "Fixed by accounting policy. Differences of this amount or less are "
        "treated as rounding and not flagged."
    )
    st.divider()
    st.markdown("**Required files** (file name must contain):")
    for key, desc in REQUIRED_FILES.items():
        st.markdown(f"- `{key}`  \n  <small>{desc}</small>", unsafe_allow_html=True)
    st.caption(f"Reports are also saved to: `{OUTPUT_DIR}`")

# ------------------------------------------------------------- step 1: upload
st.subheader("1. Upload the daily exports")
uploads = st.file_uploader(
    f"Drop all {len(REQUIRED_FILES)} files here (CSV or Excel)",
    type=list(INPUT_TYPES), accept_multiple_files=True,
)

# --------------------------------------------------------------- step 2: run
st.subheader("2. Run")
ready = bool(uploads) and bool(instruments)
run_clicked = st.button("▶ Run reconciliation", type="primary", disabled=not ready)
if not uploads:
    st.info("Upload the daily export files to enable Run.")
elif not instruments:
    st.info("Choose at least one report to check in the sidebar.")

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
            st.session_state["result"] = run_reconciliation(
                input_dir, OUTPUT_DIR, tolerance, progress,
                effective_date=effective_date, instruments=instruments,
            )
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
        legend=alt.Legend(title=None, orient="right", labelFontSize=13),
    )
    base = alt.Chart(data).encode(
        theta=alt.Theta("Exceptions:Q", stack=True),
        order=alt.Order("order:Q"),
    )
    ring = base.mark_arc(innerRadius=85, outerRadius=140, stroke="white", strokeWidth=2).encode(
        color=color,
        tooltip=[
            alt.Tooltip("Instrument:N"),
            alt.Tooltip("Exceptions:Q"),
            alt.Tooltip("Share:Q", format=".1%", title="Share of errors"),
        ],
    )
    labels = base.mark_text(radius=165, fontSize=13).encode(text="Label:N")
    centre = alt.Chart(pd.DataFrame({"t": [f"{total}"], "s": ["exceptions"]}))
    centre_num = centre.mark_text(fontSize=30, fontWeight="bold", dy=-8).encode(text="t:N")
    centre_txt = centre.mark_text(fontSize=13, dy=18, color="#666666").encode(text="s:N")
    return (ring + labels + centre_num + centre_txt).properties(height=360)


# ----------------------------------------------------------- step 3: results
result = st.session_state.get("result")
if result:
    st.subheader("3. Results")
    exc = result["exceptions"]
    by_inst = result["by_instrument"]

    c1, c2, c3 = st.columns(3)
    c1.metric("Accounts checked", f"{result['accounts_checked']:,}")
    c2.metric("Exceptions", f"{len(exc):,}")
    c3.metric("Error rate", f"{100 * len(exc) / max(result['accounts_checked'], 1):.2f}%")

    if exc.empty:
        st.success("All trades matched within tolerance. Nothing to review today.")
    else:
        left, right = st.columns([1, 1])
        with left:
            st.markdown("**Where the errors are**")
            try:
                st.altair_chart(doughnut(by_inst), width="stretch")
            except TypeError:  # older Streamlit versions
                st.altair_chart(doughnut(by_inst), use_container_width=True)
        with right:
            st.markdown("**By report**")
            st.dataframe(
                by_inst.style.format({"Error Rate %": "{:.2f}%"}),
                hide_index=True,
            )

        st.markdown("**Accounting records to review**")
        pick = st.selectbox("Show exceptions for", ["All reports"] + list(by_inst["Instrument"]))
        shown = exc if pick == "All reports" else exc[exc["Instrument"] == pick]
        shown = mask_accounts(shown)  # never show full account numbers
        styled = shown.style.format({c: "{:,.2f}" for c in MONEY_COLS})
        highlight = lambda v: "color: #c0392b; font-weight: bold"
        # pandas 2.1+ uses .map, older versions use .applymap
        styled = (styled.map if hasattr(styled, "map") else styled.applymap)(highlight, subset=["Difference"])
        st.dataframe(styled, hide_index=True)

    report_path = result.get("report_path")
    if report_path and os.path.exists(report_path):
        with open(report_path, "rb") as fh:
            st.download_button(
                "⬇ Download Excel exception report", fh.read(),
                file_name=os.path.basename(report_path),
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            )

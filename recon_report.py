"""
EOD reconciliation exceptions report -> management summary deck (1-2 slides).

The input CSV contains ONLY the postings that failed reconciliation.
    - Empty file (zero bytes, header only, or blank lines)  -> "all reconciled", 1 slide
    - Any rows                                              -> every row is a break, 2 slides

Usage:
    python recon_report.py                       # newest CSV in .\\input
    python recon_report.py path\\to\\report.csv
    python recon_report.py report.csv --asof 2026-12-12 --out output
"""
from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent

EXPECTED_COLUMNS = [
    "Posting Id", "Trade Id", "Event Type", "Posting Description", "Amount", "Posting Currency",
    "Posting Type", "DebitAccount", "CreditAccount", "Posting Linked Id", "Original Event",
    "Effective Date", "Booking Date", "Accounting Rule", "Sent Date", "Posting Update Time",
    "TradeStatus", "Matching", "Creation Date", "Posting Other Amount", "Acc Book Name",
    "Posting Transfer Id", "CounterParty.Short Name", "Book", "SegDebitAccount", "SegCreditAccount",
    "Product Type", "Product Subtype", "Trade Product Description", "FX Spot Rate",
    "FX Far AllIn Rate", "TRADE_KEYWORD.1_FIProductType", "TRADE_KEYWORD.1_MMProductType",
    "TRADE_KEYWORD.1_RepoProductType", "Exchange Rate", "Exchange Rate Type",
]
# Needed only when the file has rows.
REQUIRED_COLUMNS = ["Posting Id", "Trade Id", "Amount", "Posting Currency"]
CPTY = "CounterParty.Short Name"

# Palette: navy dominant, green / red reserved for the verdict.
NAVY = RGBColor(0x1B, 0x2A, 0x4A)
INK = RGBColor(0x1F, 0x29, 0x37)
MUTED = RGBColor(0x6B, 0x72, 0x80)
TILE = RGBColor(0xF1, 0xF4, 0xF8)
GRID = RGBColor(0xD9, 0xDE, 0xE6)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
GREEN = RGBColor(0x1E, 0x7B, 0x4F)
GREEN_BG = RGBColor(0xE7, 0xF5, 0xEC)
RED = RGBColor(0xB4, 0x23, 0x18)
RED_BG = RGBColor(0xFD, 0xEC, 0xEA)
HEAD_FONT, BODY_FONT = "Cambria", "Calibri"


# --------------------------------------------------------------------------- config / loading
def load_config() -> dict:
    cfg_path = ROOT / "config.json"
    cfg = json.loads(cfg_path.read_text(encoding="utf-8")) if cfg_path.exists() else {}
    cfg.setdefault("group_by", "Product Type")
    cfg.setdefault("date_dayfirst", False)
    cfg.setdefault("max_example_rows", 8)
    return cfg


def to_num(s: pd.Series) -> pd.Series:
    s = s.astype(str).str.strip().str.replace(",", "", regex=False)
    s = s.str.replace(r"^\((.*)\)$", r"-\1", regex=True)  # (123.45) -> -123.45
    return pd.to_numeric(s, errors="coerce")


def to_date(s: pd.Series, dayfirst: bool) -> pd.Series:
    return pd.to_datetime(s.replace("", pd.NA), errors="coerce", dayfirst=dayfirst, format="mixed")


def load_report(path: Path) -> pd.DataFrame:
    try:
        df = pd.read_csv(path, dtype=str, keep_default_na=False, encoding="utf-8-sig", skip_blank_lines=True)
    except pd.errors.EmptyDataError:  # zero-byte file
        return pd.DataFrame(columns=EXPECTED_COLUMNS)
    df.columns = [c.strip() for c in df.columns]
    df = df.apply(lambda col: col.str.strip())
    df = df[(df != "").any(axis=1)].reset_index(drop=True)  # rows of only commas count as empty
    if len(df):
        missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
        if missing:
            raise SystemExit(f"ERROR: {path.name} is missing required column(s): {', '.join(missing)}")
    for c in EXPECTED_COLUMNS:  # optional columns -> blank, so the summary never crashes
        if c not in df.columns:
            df[c] = ""
    return df


def resolve_asof(df: pd.DataFrame, cli_asof: str | None, src: Path, cfg: dict) -> pd.Timestamp:
    if cli_asof:
        return pd.Timestamp(cli_asof).normalize()
    for col in ("Booking Date", "Effective Date"):
        d = to_date(df[col], cfg["date_dayfirst"]).max() if len(df) else pd.NaT
        if pd.notna(d):
            return d.normalize()
    return pd.Timestamp(datetime.fromtimestamp(src.stat().st_mtime)).normalize()


# --------------------------------------------------------------------------- summary numbers
def compact(x: float) -> str:
    x = float(x)
    for div, suf in ((1e9, "B"), (1e6, "M"), (1e3, "K")):
        if abs(x) >= div:
            return f"{x / div:,.1f}{suf}"
    return f"{x:,.0f}"


def ccy_totals(sub: pd.DataFrame, top: int) -> list[tuple[str, float]]:
    amt = to_num(sub["Amount"]).abs()
    s = amt.groupby(sub["Posting Currency"].replace("", "N/A")).sum().sort_values(ascending=False)
    return [(c, v) for c, v in s.head(top).items() if v > 0]


def nuniq(s: pd.Series) -> int:
    return s.replace("", pd.NA).nunique()


def summarise(df: pd.DataFrame, asof: pd.Timestamp, cfg: dict) -> dict:
    eff = to_date(df["Effective Date"], cfg["date_dayfirst"])
    ages = (asof - eff.dt.normalize()).dt.days
    group_col = cfg["group_by"] if df[cfg["group_by"]].ne("").any() else "Event Type"
    return {
        "n": len(df),
        "trades": nuniq(df["Trade Id"]),
        "cptys": nuniq(df[CPTY]),
        "oldest_days": int(ages.max()) if ages.notna().any() else None,
        "group_col": group_col,
        "groups": df[group_col].replace("", "Unspecified").value_counts(),
    }


# --------------------------------------------------------------------------- pptx helpers
def text(slide, x, y, w, h, runs, size=14, color=INK, bold=False, font=BODY_FONT,
         align=PP_ALIGN.LEFT, anchor=MSO_ANCHOR.TOP):
    """runs: str, or list of paragraphs; a paragraph is a str or a list of (text, {overrides})."""
    tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    paras = [runs] if isinstance(runs, str) else runs
    for i, para in enumerate(paras):
        p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
        p.alignment = align
        for t, ov in ([(para, {})] if isinstance(para, str) else para):
            r = p.add_run()
            r.text = t
            f = r.font
            f.name = ov.get("font", font)
            f.size = Pt(ov.get("size", size))
            f.bold = ov.get("bold", bold)
            f.color.rgb = ov.get("color", color)
        if i < len(paras) - 1:
            p.space_after = Pt(6)
    return tb


def box(slide, x, y, w, h, fill, shape=MSO_SHAPE.ROUNDED_RECTANGLE, radius=0.08):
    shp = slide.shapes.add_shape(shape, Inches(x), Inches(y), Inches(w), Inches(h))
    shp.fill.solid()
    shp.fill.fore_color.rgb = fill
    shp.line.fill.background()
    shp.shadow.inherit = False
    if shape == MSO_SHAPE.ROUNDED_RECTANGLE:
        shp.adjustments[0] = radius
    return shp


def slide_header(slide, title, subtitle):
    text(slide, 0.5, 0.35, 12.33, 0.7, title, size=34, bold=True, color=NAVY, font=HEAD_FONT,
         anchor=MSO_ANCHOR.BOTTOM)
    text(slide, 0.5, 1.08, 12.33, 0.3, subtitle, size=12, color=MUTED)


def verdict_banner(slide, clean, head, sub):
    fg, bg = (GREEN, GREEN_BG) if clean else (RED, RED_BG)
    box(slide, 0.5, 1.6, 12.33, 1.15, bg)
    circ = box(slide, 0.78, 1.8, 0.75, 0.75, fg, shape=MSO_SHAPE.OVAL)
    tf = circ.text_frame
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE
    tf.text = "✓" if clean else "!"
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    f = p.runs[0].font
    f.size, f.bold, f.color.rgb, f.name = Pt(28), True, WHITE, BODY_FONT
    text(slide, 1.8, 1.72, 10.8, 0.45, head, size=22, bold=True, color=fg, anchor=MSO_ANCHOR.MIDDLE)
    text(slide, 1.8, 2.18, 10.8, 0.4, sub, size=14, color=INK, anchor=MSO_ANCHOR.MIDDLE)


def kpi_tiles(slide, tiles, y=3.0):
    gap = 0.3
    tw = (12.33 - (len(tiles) - 1) * gap) / len(tiles)
    for i, (num, lab, col) in enumerate(tiles):
        tx = 0.5 + i * (tw + gap)
        box(slide, tx, y, tw, 1.35, TILE)
        text(slide, tx + 0.25, y + 0.12, tw - 0.5, 0.7, num, size=32, bold=True, color=col, anchor=MSO_ANCHOR.MIDDLE)
        text(slide, tx + 0.25, y + 0.85, tw - 0.5, 0.35, lab, size=12, color=MUTED)


def bar_chart(slide, x, y, w, h, labels, values, color):
    cd = CategoryChartData()
    cd.categories = list(reversed(labels))  # first category is drawn at the bottom
    cd.add_series("Breaks", list(reversed(values)))
    ch = slide.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), cd).chart
    ch.has_legend = False
    ch.has_title = False
    ch.font.name, ch.font.size, ch.font.color.rgb = BODY_FONT, Pt(11), INK
    plot = ch.plots[0]
    plot.gap_width = 55
    plot.has_data_labels = True
    dl = plot.data_labels
    dl.number_format, dl.number_format_is_linked = "#,##0", False
    dl.position = XL_LABEL_POSITION.OUTSIDE_END
    dl.font.size, dl.font.bold, dl.font.color.rgb = Pt(11), True, INK
    ser = plot.series[0]
    ser.format.fill.solid()
    ser.format.fill.fore_color.rgb = color
    va = ch.value_axis
    va.visible = False
    va.has_major_gridlines = False
    va.minimum_scale = 0
    va.maximum_scale = max(values) * 1.18 if values and max(values) > 0 else 1
    ca = ch.category_axis
    ca.format.line.color.rgb = GRID
    ca.tick_labels.font.size = Pt(11)
    ca.tick_labels.font.color.rgb = INK
    ca.has_major_gridlines = False


def table(slide, x, y, widths, rows, header, row_h=0.36, font_size=12, align_right=()):
    shape = slide.shapes.add_table(len(rows) + 1, len(header), Inches(x), Inches(y),
                                   Inches(sum(widths)), Inches(row_h * (len(rows) + 1)))
    tbl = shape.table
    for j, w in enumerate(widths):
        tbl.columns[j].width = Inches(w)
    for i, row in enumerate([header] + rows):
        tbl.rows[i].height = Inches(row_h)
        for j, val in enumerate(row):
            cell = tbl.cell(i, j)
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY if i == 0 else (WHITE if i % 2 else TILE)
            cell.margin_left = cell.margin_right = Inches(0.08)
            cell.margin_top = cell.margin_bottom = Inches(0.03)
            cell.vertical_anchor = MSO_ANCHOR.MIDDLE
            p = cell.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT if j in align_right else PP_ALIGN.LEFT
            r = p.add_run()
            r.text = str(val)
            r.font.name, r.font.size, r.font.bold = BODY_FONT, Pt(font_size), i == 0
            r.font.color.rgb = WHITE if i == 0 else INK
    return shape


# --------------------------------------------------------------------------- deck
def build_deck(df: pd.DataFrame, asof: pd.Timestamp, src: Path, cfg: dict) -> Presentation:
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(13.333), Inches(7.5)
    blank = prs.slide_layouts[6]
    asof_txt = asof.strftime("%d %b %Y")
    subtitle = f"As of {asof_txt}   |   Source: {src.name}   |   Generated {datetime.now():%d %b %Y %H:%M}"

    s1 = prs.slides.add_slide(blank)
    slide_header(s1, "EOD Posting Reconciliation", subtitle)

    # ---------------- clean day: one slide
    if df.empty:
        verdict_banner(s1, True, "All postings reconciled: no breaks today",
                       "The EOD exceptions report contains no records. No action required.")
        kpi_tiles(s1, [("0", "Reconciliation breaks", GREEN), ("0", "Trades affected", GREEN),
                       ("0", "Counterparties affected", GREEN)])
        box(s1, 0.5, 4.75, 12.33, 1.0, TILE)
        text(s1, 0.8, 4.9, 11.7, 0.75, [
            [("Status: ", {"bold": True, "color": NAVY}), ("Clean. The reconciliation finished with zero exceptions.", {})],
            [("Next step: ", {"bold": True, "color": NAVY}), ("None. Report filed for the record.", {})],
        ], size=14)
        s1.notes_slide.notes_text_frame.text = f"{src.name} had no data rows, so all postings reconciled for {asof_txt}."
        return prs

    # ---------------- breaks: slide 1 verdict
    st = summarise(df, asof, cfg)
    n, groups, gcol = st["n"], st["groups"], st["group_col"]
    top_g, top_g_n = groups.index[0], int(groups.iloc[0])
    totals = ccy_totals(df, 5)
    verdict_banner(
        s1, False,
        f"Reconciliation breaks found: {n:,} posting{'s' if n != 1 else ''} did not reconcile",
        f"{st['trades']:,} trade{'s' if st['trades'] != 1 else ''} affected. "
        f"Largest concentration: {top_g} ({top_g_n:,} of {n:,} breaks).")
    oldest = st["oldest_days"]
    kpi_tiles(s1, [
        (f"{n:,}", "Postings not reconciled", RED),
        (f"{st['trades']:,}", "Trades affected", NAVY),
        (f"{st['cptys']:,}", "Counterparties affected", NAVY),
        ("-" if oldest is None else f"{oldest} day{'s' if oldest != 1 else ''}", "Oldest break (effective date)",
         RED if (oldest or 0) > 1 else NAVY),
    ])

    g = groups.head(6)
    if len(groups) > 6:
        g = pd.concat([groups.head(5), pd.Series({"Other": groups.iloc[5:].sum()})])
    text(s1, 0.5, 4.65, 7.4, 0.35, f"Breaks by {gcol.lower()}", size=14, bold=True, color=NAVY)
    bar_chart(s1, 0.4, 5.0, 7.6, 2.05, list(g.index), [int(v) for v in g.values], RED)

    rx, rw = 8.4, 4.43
    box(s1, rx, 4.65, rw, 2.4, TILE)
    text(s1, rx + 0.3, 4.8, rw - 0.6, 0.35, "Value of breaks, by currency", size=14, bold=True, color=NAVY)
    if totals:
        text(s1, rx + 0.3, 5.25, 0.9, 1.7, [c for c, _ in totals], size=14, bold=True)
        text(s1, rx + 1.2, 5.25, rw - 1.5, 1.7, [f"{v:,.0f}" for _, v in totals], size=14, align=PP_ALIGN.RIGHT)
    else:
        text(s1, rx + 0.3, 5.25, rw - 0.6, 1.7, "No numeric amounts in file", size=14)
    text(s1, 0.5, 7.12, 12.33, 0.25, "Absolute posting amounts. Detail on the next slide.", size=10, color=MUTED)

    # ---------------- slide 2: what the mismatches are
    s2 = prs.slides.add_slide(blank)
    slide_header(s2, "What did not reconcile", f"Breaks by {gcol.lower()}, then the largest individual breaks")
    rows = []
    for name in g.index:
        sub = df[df[gcol].replace("", "Unspecified") == name] if name != "Other" \
            else df[~df[gcol].replace("", "Unspecified").isin(groups.head(5).index)]
        ev = sub["Event Type"].replace("", "N/A").value_counts().head(2)
        rows.append([name, f"{len(sub):,}", f"{nuniq(sub['Trade Id']):,}",
                     ", ".join(f"{e} ({c})" for e, c in ev.items()),
                     "  |  ".join(f"{c} {compact(v)}" for c, v in ccy_totals(sub, 2)) or "-"])
    rh = 0.36
    y1 = 1.6
    table(s2, 0.5, y1, [2.3, 1.05, 1.05, 3.9, 4.03], rows,
          [gcol, "Breaks", "Trades", "Main event types", "Value"], row_h=rh, align_right=(1, 2))

    y2 = y1 + rh * (len(rows) + 1) + 0.35
    n_ex = min(cfg["max_example_rows"], n, int((7.1 - (y2 + 0.4)) / rh) - 1)
    status_col = "Matching" if df["Matching"].ne("").any() else "TradeStatus"
    if n_ex > 0:
        text(s2, 0.5, y2, 12.33, 0.3, "Largest individual breaks", size=14, bold=True, color=NAVY)
        top = df.assign(_abs=to_num(df["Amount"]).abs()).sort_values("_abs", ascending=False, na_position="last")
        ex_rows = []
        for _, r in top.head(n_ex).iterrows():
            amt = r["_abs"]
            ex_rows.append([r["Posting Id"] or "-", r["Trade Id"] or "-", r["Product Type"] or "-",
                            r["Event Type"] or "-", r[CPTY] or "-", r["Posting Currency"] or "-",
                            f"{to_num(pd.Series([r['Amount']])).iloc[0]:,.2f}" if pd.notna(amt) else (r["Amount"] or "blank"),
                            r[status_col] or "-"])
        table(s2, 0.5, y2 + 0.4, [1.3, 1.1, 1.5, 1.65, 1.75, 0.7, 2.0, 2.33], ex_rows,
              ["Posting Id", "Trade Id", "Product", "Event", "Counterparty", "Ccy", "Amount",
               "Matching" if status_col == "Matching" else "Trade status"], row_h=rh, align_right=(6,))

    notes = [f"{n} postings in {src.name} failed reconciliation for {asof_txt}."]
    notes += [f"{k}: {v}" for k, v in groups.items()]
    s1.notes_slide.notes_text_frame.text = "\n".join(notes)
    s2.notes_slide.notes_text_frame.text = f"Full list of breaks: {src.name}."
    return prs


# --------------------------------------------------------------------------- main
def pick_input(arg: str | None) -> Path:
    if arg:
        p = Path(arg)
        if not p.exists():
            raise SystemExit(f"ERROR: input file not found: {p}")
        return p
    csvs = sorted((ROOT / "input").glob("*.csv"), key=lambda p: p.stat().st_mtime)
    if not csvs:
        raise SystemExit("ERROR: no CSV given and none found in .\\input")
    return csvs[-1]


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description="EOD reconciliation exceptions -> management PPT")
    ap.add_argument("csv", nargs="?", help="EOD exceptions CSV (default: newest file in .\\input)")
    ap.add_argument("--asof", help="As-of date YYYY-MM-DD (default: latest Booking Date, else file date)")
    ap.add_argument("--out", default=str(ROOT / "output"), help="Output folder (default: .\\output)")
    args = ap.parse_args(argv)

    cfg = load_config()
    src = pick_input(args.csv)
    df = load_report(src)
    asof = resolve_asof(df, args.asof, src, cfg)

    out = Path(args.out)
    out.mkdir(parents=True, exist_ok=True)
    deck_path = out / f"Recon_Summary_{asof:%Y%m%d}.pptx"
    build_deck(df, asof, src, cfg).save(deck_path)

    print(f"Input   : {src}")
    print(f"As-of   : {asof:%Y-%m-%d}")
    result = "CLEAN - no breaks" if df.empty else f"{len(df):,} breaks across {nuniq(df['Trade Id']):,} trades"
    print(f"Result  : {result}")
    print(f"Deck    : {deck_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

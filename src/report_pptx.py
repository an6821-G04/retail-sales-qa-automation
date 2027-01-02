"""Module D2: Executive PowerPoint Presentation Generator (python-pptx + matplotlib)."""

from __future__ import annotations

import io
from datetime import datetime
from pathlib import Path
from typing import Any

import matplotlib

matplotlib.use("Agg")  # Thread-safe headless rendering alongside Tkinter/CustomTkinter
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches, Pt

from src.models import ValidationConfig

NAVY = RGBColor(0x1B, 0x36, 0x5D)
SLATE = RGBColor(0x2C, 0x52, 0x82)
GOLD = RGBColor(0xD6, 0x9E, 0x2E)
DARK_TEXT = RGBColor(0x1A, 0x20, 0x2C)
MUTED_TEXT = RGBColor(0x4A, 0x55, 0x68)
CARD_BG = RGBColor(0xF0, 0xF4, 0xF8)
ALERT_BG = RGBColor(0xFF, 0xF5, 0xF5)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
EMERALD = RGBColor(0x1E, 0x84, 0x49)
CORAL = RGBColor(0xC0, 0x39, 0x2B)

DAYS_ORDER = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def _add_slide_header(slide: Any, title_text: str, subtitle_text: str) -> None:
    """Render a consistent corporate header bar on content slides."""
    bar = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(0.95))
    bar.fill.solid()
    bar.fill.fore_color.rgb = NAVY
    bar.line.fill.background()

    accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0.95), Inches(13.333), Inches(0.06))
    accent.fill.solid()
    accent.fill.fore_color.rgb = GOLD
    accent.line.fill.background()

    tb = slide.shapes.add_textbox(Inches(0.5), Inches(0.12), Inches(12.3), Inches(0.75))
    tf = tb.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(22)
    p.font.bold = True
    p.font.color.rgb = WHITE

    p2 = tf.add_paragraph()
    p2.text = subtitle_text
    p2.font.size = Pt(11)
    p2.font.color.rgb = RGBColor(0xE2, 0xE8, 0xF0)


def _render_pareto_and_top_bottom_chart(
    master_df: pd.DataFrame,
    roster: dict[str, dict[str, str]],
) -> io.BytesIO:
    """Create a 2-panel figure: (Left) Top 10 vs Bottom 10 Store Sales, (Right) 60-Store Pareto Curve."""
    clean_df = master_df[master_df["Validation_Status"] == "PASS"] if not master_df.empty else master_df
    if not clean_df.empty:
        sales_by_store = (
            pd.to_numeric(clean_df["Reported_Sales"], errors="coerce")
            .fillna(0.0)
            .groupby(clean_df["Store_ID"])
            .sum()
        )
    else:
        sales_by_store = pd.Series(dtype=float)

    all_sids = sorted(set(roster.keys()) | set(sales_by_store.index.tolist()))
    if not all_sids:
        all_sids = ["S001"]

    store_records = []
    for sid in all_sids:
        sname = roster.get(sid, {}).get("Store_Name", sid)
        short_label = f"{sid} {sname[:14]}"
        store_records.append((sid, short_label, float(sales_by_store.get(sid, 0.0))))

    store_df = pd.DataFrame(store_records, columns=["Store_ID", "Label", "Clean_Sales"])
    store_df = store_df.sort_values(
        by=["Clean_Sales", "Store_ID"], ascending=[False, True]
    ).reset_index(drop=True)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.4, 5.2), dpi=150)
    fig.patch.set_facecolor("white")

    # Panel 1: Top 10 vs Bottom 10 Stores
    if len(store_df) >= 20:
        subset = pd.concat([store_df.head(10), store_df.tail(10)], ignore_index=True)
        colors = ["#1E8449"] * 10 + ["#C0392B"] * 10
    else:
        subset = store_df.copy()
        mid = max(1, len(subset) // 2)
        colors = ["#1E8449"] * mid + ["#C0392B"] * (len(subset) - mid)

    subset_rev = subset.iloc[::-1]
    colors_rev = colors[::-1]
    y_pos = np.arange(len(subset_rev))
    ax1.barh(y_pos, subset_rev["Clean_Sales"] / 1000.0, color=colors_rev, height=0.72, edgecolor="none")
    ax1.set_yticks(y_pos)
    ax1.set_yticklabels(subset_rev["Label"], fontsize=8)
    ax1.set_xlabel("Clean Validated Sales ($ Thousands)", fontsize=9, fontweight="bold", color="#1B365D")
    ax1.set_title("Top 10 (Green) vs. Bottom 10 (Red) Outlets", fontsize=11, fontweight="bold", color="#1B365D", pad=10)
    ax1.xaxis.set_major_formatter(mticker.FormatStrFormatter("$%.0fk"))
    ax1.grid(axis="x", linestyle="--", alpha=0.35)
    ax1.spines["top"].set_visible(False)
    ax1.spines["right"].set_visible(False)

    # Panel 2: Full Chain Pareto Curve
    x_idx = np.arange(1, len(store_df) + 1)
    total_chain = store_df["Clean_Sales"].sum()
    cum_pct = (store_df["Clean_Sales"].cumsum() / total_chain * 100.0) if total_chain > 0 else np.zeros(len(store_df))

    ax2.bar(x_idx, store_df["Clean_Sales"] / 1000.0, color="#2C5282", alpha=0.85, width=0.75, label="Store Sales ($k)")
    ax2.set_xlabel("Store Rank (Sorted by Clean Revenue)", fontsize=9, fontweight="bold", color="#1B365D")
    ax2.set_ylabel("Clean Sales ($ Thousands)", fontsize=9, fontweight="bold", color="#2C5282")
    ax2.yaxis.set_major_formatter(mticker.FormatStrFormatter("$%.0fk"))
    ax2.set_title(f"Full {len(store_df)}-Store Revenue Distribution & Pareto Curve", fontsize=11, fontweight="bold", color="#1B365D", pad=10)
    ax2.grid(axis="y", linestyle="--", alpha=0.3)
    ax2.spines["top"].set_visible(False)

    ax2_twin = ax2.twinx()
    ax2_twin.plot(x_idx, cum_pct, color="#D69E2E", linewidth=2.3, label="Cumulative %")
    ax2_twin.axhline(80.0, color="#C0392B", linestyle=":", linewidth=1.2, label="80% Pareto Line")
    ax2_twin.set_ylabel("Cumulative Share (%)", fontsize=9, fontweight="bold", color="#B7791F")
    ax2_twin.set_ylim(0, 105)
    ax2_twin.yaxis.set_major_formatter(mticker.FormatStrFormatter("%.0f%%"))
    ax2_twin.spines["top"].set_visible(False)

    fig.subplots_adjust(left=0.14, right=0.93, top=0.88, bottom=0.13, wspace=0.30)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=135)
    plt.close(fig)
    buf.seek(0)
    return buf


def _render_daily_and_category_chart(master_df: pd.DataFrame) -> io.BytesIO:
    """Create a 2-panel figure: (Left) Mon-Sun Daily Sales Trend, (Right) Category Mix."""
    clean_df = master_df[master_df["Validation_Status"] == "PASS"].copy() if not master_df.empty else master_df.copy()
    if not clean_df.empty:
        clean_df["_sales"] = pd.to_numeric(clean_df["Reported_Sales"], errors="coerce").fillna(0.0)
        dow_sales = clean_df.groupby("Day_of_Week")["_sales"].sum().reindex(DAYS_ORDER, fill_value=0.0)
        dow_orders = clean_df.groupby("Day_of_Week").size().reindex(DAYS_ORDER, fill_value=0)
        cat_sales = clean_df.groupby("Category")["_sales"].sum().sort_values(ascending=True)
    else:
        dow_sales = pd.Series(0.0, index=DAYS_ORDER)
        dow_orders = pd.Series(0, index=DAYS_ORDER)
        cat_sales = pd.Series([0.0], index=["Uncategorized"])

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(12.4, 5.1), dpi=150)
    fig.patch.set_facecolor("white")

    # Panel 1: Daily Sales & Order Trend
    short_days = [d[:3] for d in DAYS_ORDER]
    x = np.arange(len(short_days))
    bar_colors = ["#2C5282"] * 5 + ["#1B365D", "#1B365D"]
    ax1.bar(x, dow_sales.values / 1000.0, color=bar_colors, width=0.58, alpha=0.9)
    ax1.set_xticks(x)
    ax1.set_xticklabels(short_days, fontsize=9, fontweight="bold")
    ax1.set_ylabel("Clean Sales ($ Thousands)", fontsize=9, fontweight="bold", color="#1B365D")
    ax1.yaxis.set_major_formatter(mticker.FormatStrFormatter("$%.0fk"))
    ax1.set_title("Daily Clean Sales & Order Volume (Mon - Sun)", fontsize=11, fontweight="bold", color="#1B365D", pad=10)
    ax1.grid(axis="y", linestyle="--", alpha=0.35)
    ax1.spines["top"].set_visible(False)

    ax1_t = ax1.twinx()
    ax1_t.plot(x, dow_orders.values, color="#D69E2E", marker="o", linewidth=2.2)
    ax1_t.set_ylabel("Validated Orders", fontsize=9, fontweight="bold", color="#B7791F")
    ax1_t.spines["top"].set_visible(False)

    # Panel 2: Category Mix Breakdown
    total_cat = cat_sales.sum()
    y_c = np.arange(len(cat_sales))
    palette = plt.cm.Blues(np.linspace(0.45, 0.88, max(1, len(cat_sales))))
    bars = ax2.barh(y_c, cat_sales.values / 1000.0, color=palette, height=0.62)
    ax2.set_yticks(y_c)
    ax2.set_yticklabels(cat_sales.index.tolist(), fontsize=9, fontweight="bold")
    ax2.set_xlabel("Clean Sales ($ Thousands)", fontsize=9, fontweight="bold", color="#1B365D")
    ax2.xaxis.set_major_formatter(mticker.FormatStrFormatter("$%.0fk"))
    ax2.set_title("Sales Mix by Merchandise Category", fontsize=11, fontweight="bold", color="#1B365D", pad=10)
    ax2.grid(axis="x", linestyle="--", alpha=0.35)
    ax2.spines["top"].set_visible(False)
    ax2.spines["right"].set_visible(False)

    max_val = max(cat_sales.values / 1000.0) if len(cat_sales) > 0 else 1.0
    ax2.set_xlim(0, max_val * 1.24 if max_val > 0 else 10)
    for bar, raw_v in zip(bars, cat_sales.values):
        share = (raw_v / total_cat * 100.0) if total_cat > 0 else 0.0
        ax2.text(
            bar.get_width() + (max_val * 0.02 if max_val > 0 else 0.2),
            bar.get_y() + bar.get_height() / 2,
            f"${raw_v / 1000.0:,.1f}k ({share:.1f}%)",
            va="center",
            fontsize=8,
            color="#1A202C",
            fontweight="bold",
        )

    fig.subplots_adjust(left=0.09, right=0.96, top=0.88, bottom=0.13, wspace=0.46)
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=135)
    plt.close(fig)
    buf.seek(0)
    return buf


def generate_management_pptx(
    master_df: pd.DataFrame,
    anomalies_df: pd.DataFrame,
    manifest_df: pd.DataFrame,
    kpis: dict[str, Any],
    roster: dict[str, dict[str, str]],
    config: ValidationConfig,
    output_path: Path,
) -> Path:
    """Generate Weekly_Management_Review_YYYYMMDD.pptx executive presentation."""
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank_layout = prs.slide_layouts[6]

    period_label = f"{config.period_start.isoformat()} to {config.period_end.isoformat()}"

    # =========================================================================
    # SLIDE 1: Executive Cover
    # =========================================================================
    s1 = prs.slides.add_slide(blank_layout)
    bg = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(13.333), Inches(7.5))
    bg.fill.solid()
    bg.fill.fore_color.rgb = NAVY
    bg.line.fill.background()

    stripe = s1.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.9), Inches(2.1), Inches(0.14), Inches(2.9))
    stripe.fill.solid()
    stripe.fill.fore_color.rgb = GOLD
    stripe.line.fill.background()

    tb = s1.shapes.add_textbox(Inches(1.3), Inches(2.05), Inches(11.0), Inches(3.2))
    tf = tb.text_frame
    tf.word_wrap = True
    p0 = tf.paragraphs[0]
    p0.text = "WEEKLY REGIONAL SALES & DATA AUDIT REVIEW"
    p0.font.size = Pt(34)
    p0.font.bold = True
    p0.font.color.rgb = WHITE

    p1 = tf.add_paragraph()
    p1.text = f"Reporting Window: {period_label}"
    p1.font.size = Pt(18)
    p1.font.color.rgb = GOLD
    p1.space_before = Pt(14)

    p2 = tf.add_paragraph()
    p2.text = (
        f"Outlets Audited: {kpis.get('stores_submitted', 0)} / {kpis.get('stores_expected', 0)}   |   "
        f"Transactions Processed: {kpis.get('total_rows', 0):,}   |   "
        f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}"
    )
    p2.font.size = Pt(13)
    p2.font.color.rgb = RGBColor(0xCB, 0xD5, 0xE0)
    p2.space_before = Pt(22)

    # =========================================================================
    # SLIDE 2: Executive KPI Callouts & Audit Health Summary
    # =========================================================================
    s2 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s2,
        "Executive KPI Summary & Data Integrity Snapshot",
        f"Consolidated performance across {kpis.get('stores_submitted', 0)} reporting outlets ({period_label})",
    )

    hl_cnt = int(kpis.get("highlight_count", 0))
    hl_sub = f"{hl_cnt} Escalated | " if hl_cnt > 0 else ""
    cards = [
        ("GROSS REPORTED SALES", f"${kpis.get('gross_sales', 0.0):,.2f}", "Raw unadjusted store total"),
        ("CLEAN VALIDATED SALES", f"${kpis.get('clean_sales', 0.0):,.2f}", "Verified PASS transactions"),
        ("CLEAN ORDERS", f"{kpis.get('clean_orders', 0):,}", f"of {kpis.get('total_rows', 0):,} submitted rows"),
        ("CLEAN UNITS SOLD", f"{kpis.get('clean_units', 0):,}", "Total validated item volume"),
        ("AVG TRANSACTION VALUE", f"${kpis.get('atv', 0.0):,.2f}", "Clean Sales / Clean Orders"),
        ("DATA HEALTH SCORE", f"{kpis.get('health_score_pct', 0.0):.2f}%", f"{hl_sub}{kpis.get('error_count', 0)} Errors | {kpis.get('warning_count', 0)} Warnings"),
    ]

    for idx, (c_title, c_val, c_sub) in enumerate(cards):
        col = idx % 3
        row = idx // 3
        left = Inches(0.6 + col * 4.15)
        top = Inches(1.35 + row * 1.95)
        w = Inches(3.85)
        h = Inches(1.65)

        card = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, left, top, w, h)
        card.fill.solid()
        card.fill.fore_color.rgb = CARD_BG
        card.line.color.rgb = SLATE
        card.line.width = Pt(1.2)

        ctb = s2.shapes.add_textbox(left + Inches(0.18), top + Inches(0.14), w - Inches(0.36), h - Inches(0.24))
        ctf = ctb.text_frame
        ctf.word_wrap = True

        cp0 = ctf.paragraphs[0]
        cp0.text = c_title
        cp0.font.size = Pt(11)
        cp0.font.bold = True
        cp0.font.color.rgb = MUTED_TEXT

        cp1 = ctf.add_paragraph()
        cp1.text = c_val
        cp1.font.size = Pt(24)
        cp1.font.bold = True
        cp1.font.color.rgb = NAVY
        cp1.space_before = Pt(6)

        cp2 = ctf.add_paragraph()
        cp2.text = c_sub
        cp2.font.size = Pt(10)
        cp2.font.color.rgb = MUTED_TEXT
        cp2.space_before = Pt(6)

    # Bottom Executive Narrative Callout Box
    variance = kpis.get("gross_sales", 0.0) - kpis.get("clean_sales", 0.0)
    callout = s2.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(0.6), Inches(5.35), Inches(12.15), Inches(1.75))
    callout.fill.solid()
    callout.fill.fore_color.rgb = ALERT_BG
    callout.line.color.rgb = CORAL
    callout.line.width = Pt(1.2)

    ntb = s2.shapes.add_textbox(Inches(0.85), Inches(5.48), Inches(11.65), Inches(1.5))
    ntf = ntb.text_frame
    ntf.word_wrap = True
    np0 = ntf.paragraphs[0]
    np0.text = "Key Management Audit Takeaways (Zero Silent Data Modification)"
    np0.font.size = Pt(13)
    np0.font.bold = True
    np0.font.color.rgb = CORAL

    hl_note = f"{hl_cnt} escalated HIGHLIGHT item(s), " if hl_cnt > 0 else ""
    exposure_v = float(kpis.get("total_exposure", abs(variance)))
    bullets = [
        f"Audit Variance & Exposure: ${abs(variance):,.2f} net variance (${exposure_v:,.2f} gross exposure) isolated across {kpis.get('flagged_rows', 0)} flagged rows.",
        f"Exception Breakdown: {hl_note}{kpis.get('error_count', 0)} hard ERROR record(s) and {kpis.get('warning_count', 0)} statistical WARNING record(s) across {kpis.get('stores_with_anomalies', 0)} outlet(s).",
        "Action Ready: Full source-file and 1-indexed Excel row lineage exported to Anomaly_Audit_List for immediate store manager reconciliation.",
    ]
    for b_line in bullets:
        bp = ntf.add_paragraph()
        bp.text = f"•  {b_line}"
        bp.font.size = Pt(11)
        bp.font.color.rgb = DARK_TEXT
        bp.space_before = Pt(4)

    # =========================================================================
    # SLIDE 3: Top 10 vs. Bottom 10 Store Revenue & Chain Pareto Chart
    # =========================================================================
    s3 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s3,
        "Store Revenue Performance — Top 10 vs. Bottom 10 & Pareto Analysis",
        "Ranked on Clean Validated Sales to prevent distorted reporting figures from skewing outlet rankings",
    )
    pareto_buf = _render_pareto_and_top_bottom_chart(master_df, roster)
    s3.shapes.add_picture(pareto_buf, Inches(0.45), Inches(1.25), width=Inches(12.4))

    # =========================================================================
    # SLIDE 4: Daily Sales Trend & Category Mix Chart
    # =========================================================================
    s4 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s4,
        "Weekly Commercial Dynamics — Daily Sales Trend & Category Mix",
        f"Day-of-week trading rhythm and merchandise revenue share ({period_label})",
    )
    trend_buf = _render_daily_and_category_chart(master_df)
    s4.shapes.add_picture(trend_buf, Inches(0.45), Inches(1.28), width=Inches(12.4))

    # =========================================================================
    # SLIDE 5: Priority Store Compliance & Audit Follow-Up Table
    # =========================================================================
    s5 = prs.slides.add_slide(blank_layout)
    _add_slide_header(
        s5,
        "Store Data Compliance & Priority Audit Follow-Up",
        "Top outlets with flagged reporting anomalies requiring store manager verification",
    )

    if anomalies_df.empty:
        msg_box = s5.shapes.add_textbox(Inches(1.0), Inches(2.8), Inches(11.3), Inches(1.5))
        mp = msg_box.text_frame.paragraphs[0]
        mp.text = "100% Clean Audit — Zero ERROR or WARNING anomalies detected across all reporting outlets."
        mp.font.size = Pt(20)
        mp.font.bold = True
        mp.font.color.rgb = EMERALD
    else:
        grp = (
            anomalies_df.groupby(["Store_ID", "Store_Name", "Source_File", "Severity"])
            .size()
            .unstack(fill_value=0)
            .reset_index()
        )
        for col_s in ("HIGHLIGHT", "ERROR", "WARNING"):
            if col_s not in grp.columns:
                grp[col_s] = 0
        grp["Total"] = grp["HIGHLIGHT"] + grp["ERROR"] + grp["WARNING"]
        grp = grp.sort_values(
            by=["HIGHLIGHT", "ERROR", "Total", "Store_ID"],
            ascending=[False, False, False, True],
        )
        top_flagged = grp.head(12)

        rows_cnt = len(top_flagged) + 1
        tbl_shape = s5.shapes.add_table(rows_cnt, 7, Inches(0.6), Inches(1.35), Inches(12.1), Inches(0.42 * rows_cnt))
        table = tbl_shape.table
        col_widths = [Inches(1.1), Inches(2.5), Inches(3.4), Inches(1.3), Inches(1.2), Inches(1.3), Inches(1.3)]
        for i, w_val in enumerate(col_widths):
            table.columns[i].width = w_val

        t_headers = ["Store ID", "Outlet Name", "Source File", "Highlights", "Errors", "Warnings", "Total"]
        for c_idx, h_title in enumerate(t_headers):
            cell = table.cell(0, c_idx)
            cell.text = h_title
            cell.fill.solid()
            cell.fill.fore_color.rgb = NAVY
            p = cell.text_frame.paragraphs[0]
            p.font.size = Pt(11)
            p.font.bold = True
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.CENTER if c_idx >= 3 or c_idx == 0 else PP_ALIGN.LEFT

        violet_bg = RGBColor(0xED, 0xE9, 0xFE)
        for r_idx, row_data in enumerate(top_flagged.itertuples(index=False), start=1):
            vals = [
                str(row_data.Store_ID),
                str(row_data.Store_Name),
                str(row_data.Source_File),
                str(int(row_data.HIGHLIGHT)),
                str(int(row_data.ERROR)),
                str(int(row_data.WARNING)),
                str(int(row_data.Total)),
            ]
            row_bg = violet_bg if int(row_data.HIGHLIGHT) > 0 else (ALERT_BG if int(row_data.ERROR) > 0 else CARD_BG)
            for c_idx, val in enumerate(vals):
                cell = table.cell(r_idx, c_idx)
                cell.text = val
                cell.fill.solid()
                cell.fill.fore_color.rgb = row_bg
                p = cell.text_frame.paragraphs[0]
                p.font.size = Pt(10)
                p.font.color.rgb = DARK_TEXT
                p.alignment = PP_ALIGN.CENTER if c_idx >= 3 or c_idx == 0 else PP_ALIGN.LEFT

    output_path.parent.mkdir(parents=True, exist_ok=True)
    prs.save(output_path)
    return output_path

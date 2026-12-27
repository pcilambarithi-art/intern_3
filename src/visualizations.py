"""Automated visual summary generator for Retail Data Quality, Efficiency & BI Insights."""

from __future__ import annotations

from pathlib import Path
import time
from typing import Any

import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
import numpy as np
import pandas as pd
import seaborn as sns

sns.set_theme(style="whitegrid", context="notebook")
plt.rcParams.update(
    {
        "figure.dpi": 150,
        "savefig.dpi": 180,
        "axes.titlesize": 12.5,
        "axes.titleweight": "bold",
        "axes.labelsize": 10.5,
        "legend.frameon": True,
        "legend.facecolor": "white",
        "legend.framealpha": 0.92,
    }
)

PALETTE = {
    "navy": "#1D3557",
    "teal": "#2A9D8F",
    "amber": "#E9C46A",
    "orange": "#F4A261",
    "coral": "#E76F51",
    "slate": "#457B9D",
    "gray": "#6C757D",
    "light": "#A8DADC",
}


def _save_fig(fig: plt.Figure, path: Path) -> Path:
    fig.tight_layout()
    fig.savefig(path, bbox_inches="tight")
    plt.close(fig)
    return path


def _gbp_formatter(x: float, _pos: int) -> str:
    if abs(x) >= 1_000_000:
        return f"£{x / 1_000_000:.1f}M"
    if abs(x) >= 1_000:
        return f"£{x / 1_000:.0f}K"
    return f"£{x:,.0f}"


def generate_all_visualizations(
    pipeline_results: dict[str, Any],
    out_dir: str | Path,
    extra_timings: dict[str, float] | None = None,
) -> dict[str, Any]:
    """Generate all 8 high-resolution visual summary charts and return paths + runtime."""
    t0 = time.perf_counter()
    vis_dir = Path(out_dir)
    vis_dir.mkdir(parents=True, exist_ok=True)
    saved: list[Path] = []

    audit = pipeline_results["audit"]
    clean_df: pd.DataFrame = pipeline_results["clean_df"]
    quarantined_df: pd.DataFrame = pipeline_results["quarantined_df"]
    monthly_df: pd.DataFrame = pipeline_results["monthly_df"]
    country_df: pd.DataFrame = pipeline_results["country_df"]
    product_abc_df: pd.DataFrame = pipeline_results["product_abc_df"]
    rfm_df: pd.DataFrame = pipeline_results["rfm_df"]
    weekday_hour_df: pd.DataFrame = pipeline_results["weekday_hour_df"]

    # ── Chart 1: Data Quality Anomalies & Record Funnel ─────────────────────────
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.8))
    issues = pd.Series(
        {
            "Missing CustomerID (Preserved as Guest)": audit["raw_missing_customer_id"],
            "Leading/Trailing Whitespace in Desc": audit["raw_whitespace_descriptions"],
            "Multiple Internal Spaces in Desc": audit["raw_multispace_descriptions"],
            "Cancelled / Non-Positive Qty Rows": audit["quarantine_breakdown"].get("QUARANTINE_CANCELLED_OR_NONPOS_QTY", 0),
            "Inconsistent Desc Variants Unified": audit["description_variants_unified"],
            "Country Aliases Standardized": audit["raw_country_variants_standardized"],
            "Exact Duplicates Removed": audit["exact_duplicates_removed"],
            "Mixed-Case Descriptions Normalized": audit["raw_mixed_case_descriptions"],
            "Non-Product Fee/Voucher Rows": audit["quarantine_breakdown"].get("QUARANTINE_NON_PRODUCT_FEE", 0),
            "StockCode Case Variants Unified": audit["raw_stockcode_case_variants"],
            "Missing Desc Recovered via SKU": audit["missing_description_recovered_via_sku"],
            "Zero/Negative Price Write-Offs": audit["quarantine_breakdown"].get("QUARANTINE_ZERO_OR_NEGATIVE_PRICE", 0),
        }
    ).sort_values(ascending=True)

    colors_1 = [PALETTE["coral"] if "Quarantined" in k or "Cancelled" in k or "Removed" in k or "Write-Offs" in k or "Fee" in k else PALETTE["teal"] for k in issues.index]
    bars = axes[0].barh(issues.index, issues.values, color=colors_1, edgecolor="none")
    axes[0].set_title("Data Quality Issues Detected & Automated Fixes")
    axes[0].set_xlabel("Records Affected")
    axes[0].xaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    for bar in bars:
        w = bar.get_width()
        axes[0].text(w + 1800, bar.get_y() + bar.get_height() / 2, f"{int(w):,}", va="center", fontsize=8.5)
    axes[0].set_xlim(0, issues.max() * 1.18)

    funnel_labels = ["Raw CSV\nRecords", "After Exact\nDeduplication", "Clean Valid\nMerchandise", "Quarantined\nAnomalies"]
    funnel_vals = [
        audit["raw_rows"],
        audit["deduplicated_rows"],
        audit["clean_valid_rows"],
        audit["quarantined_total_rows"],
    ]
    funnel_colors = [PALETTE["slate"], PALETTE["navy"], PALETTE["teal"], PALETTE["coral"]]
    fbars = axes[1].bar(funnel_labels, funnel_vals, color=funnel_colors, width=0.58)
    axes[1].set_title("Record Retention & Completeness Funnel")
    axes[1].set_ylabel("Row Count")
    axes[1].yaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    for b in fbars:
        h = b.get_height()
        pct = h / audit["raw_rows"] * 100.0
        axes[1].text(b.get_x() + b.get_width() / 2, h + 10000, f"{int(h):,}\n({pct:.1f}%)", ha="center", va="bottom", fontsize=9, fontweight="bold")
    axes[1].set_ylim(0, audit["raw_rows"] * 1.29)
    axes[1].text(
        0.5, 0.93,
        f"Attribute Completeness: {audit['raw_completeness_pct']:.2f}% → {audit['clean_completeness_pct']:.2f}%",
        transform=axes[1].transAxes,
        ha="center",
        va="center",
        bbox=dict(boxstyle="round,pad=0.35", facecolor="#E8F5F3", edgecolor=PALETTE["teal"]),
        fontsize=9.5,
        fontweight="bold",
        color=PALETTE["navy"],
    )
    saved.append(_save_fig(fig, vis_dir / "01_data_quality_before_after_audit.png"))

    # ── Chart 2: Automation Efficiency & Stage Timings ──────────────────────────
    t_map = dict(audit["timings_sec"])
    if extra_timings:
        t_map.update(extra_timings)
    excel_sec = float(t_map.get("excel_export", 2.0))
    total_auto_sec = float(t_map["preprocessing_total"]) + excel_sec

    fig, axes = plt.subplots(1, 2, figsize=(13.5, 5.2))
    stage_names = [
        "1. Ingest &\nProfile",
        "2. Clean &\nQuarantine",
        "3. Marts &\nBI Export",
        "4. Formula\nExcel Report",
    ]
    stage_secs = [
        t_map["ingest_and_profile"],
        t_map["clean_and_deduplicate"],
        t_map["marts_and_star_schema"],
        excel_sec,
    ]
    sbars = axes[0].bar(stage_names, stage_secs, color=[PALETTE["slate"], PALETTE["navy"], PALETTE["teal"], PALETTE["amber"]], width=0.55)
    axes[0].set_title(f"Automated Pipeline Stage Timings (Total: {total_auto_sec:.2f}s)")
    axes[0].set_ylabel("Execution Time (Seconds)")
    for b in sbars:
        h = b.get_height()
        axes[0].text(b.get_x() + b.get_width() / 2, h + 0.4, f"{h:.2f}s", ha="center", va="bottom", fontweight="bold", fontsize=9.5)
    axes[0].set_ylim(0, max(stage_secs) * 1.22)

    # Modeled Manual vs Automated Workflow Comparison (in Minutes)
    workflows = ["Manual Spreadsheet\n& VLOOKUP Workflow\n(Modeled Estimate)", "Automated Python +\nExcel + BI Pipeline\n(Measured Runtime)"]
    mins = [315.0, round(total_auto_sec / 60.0, 2)]
    wbars = axes[1].bar(workflows, mins, color=[PALETTE["coral"], PALETTE["teal"]], width=0.45)
    axes[1].set_title("Reporting Efficiency: Manual vs. Automated Pipeline")
    axes[1].set_ylabel("Total Effort / Runtime (Minutes)")
    speedup = int(round((315.0 * 60.0) / max(total_auto_sec, 0.1)))
    axes[1].text(wbars[0].get_x() + wbars[0].get_width() / 2, mins[0] + 8, f"~{mins[0]:.0f} min\n(5.25 hrs)", ha="center", va="bottom", fontweight="bold")
    axes[1].text(wbars[1].get_x() + wbars[1].get_width() / 2, mins[1] + 8, f"{total_auto_sec:.2f} sec\n({mins[1]:.2f} min)\n~{speedup:,}x faster", ha="center", va="bottom", fontweight="bold", color=PALETTE["navy"])
    axes[1].set_ylim(0, 380)
    saved.append(_save_fig(fig, vis_dir / "02_automation_efficiency_benchmark.png"))

    # ── Chart 3: Monthly Revenue, Orders & Cancellation Trend ───────────────────
    fig, axes = plt.subplots(2, 1, figsize=(13, 7.6), sharex=True, gridspec_kw={"height_ratios": [1.3, 1.0]})
    x = np.arange(len(monthly_df))
    axes[0].plot(x, monthly_df["Gross_Merchandise_Revenue"], marker="o", linewidth=2.3, color=PALETTE["navy"], label="Gross Merchandise Revenue (£)")
    axes[0].plot(x, monthly_df["Net_Adjusted_Revenue"], marker="s", linewidth=2.0, linestyle="--", color=PALETTE["teal"], label="Net Adjusted Revenue (Ex-Wash Pairs)")
    axes[0].fill_between(x, monthly_df["Net_Adjusted_Revenue"], monthly_df["Gross_Merchandise_Revenue"], color=PALETTE["coral"], alpha=0.25, label="Wash-Order Gap (Jan & Dec 2011 Reversals)")
    axes[0].set_title("Monthly Merchandise Revenue Trajectory (Dec 2010 – Dec 2011)")
    axes[0].set_ylabel("Revenue (GBP)")
    axes[0].yaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    axes[0].legend(loc="upper left")

    axes[1].bar(x, monthly_df["Valid_Orders"], color=PALETTE["slate"], alpha=0.85, width=0.6, label="Valid Orders (Left Axis)")
    ax_r = axes[1].twinx()
    ax_r.plot(x, monthly_df["Cancellation_Rate_Pct"], color=PALETTE["coral"], marker="^", linewidth=2.0, label="Cancellation Rate % (Right Axis)")
    axes[1].set_title("Monthly Valid Order Volume vs. Cancellation Rate (%)")
    axes[1].set_ylabel("Valid Orders")
    ax_r.set_ylabel("Cancellation Rate (%)")
    ax_r.set_ylim(0, max(monthly_df["Cancellation_Rate_Pct"].max() * 1.25, 25))
    axes[1].set_xticks(x)
    axes[1].set_xticklabels(monthly_df["Month_Label"], rotation=25, ha="right")
    h1, l1 = axes[1].get_legend_handles_labels()
    h2, l2 = ax_r.get_legend_handles_labels()
    axes[1].legend(h1 + h2, l1 + l2, loc="upper left")
    saved.append(_save_fig(fig, vis_dir / "03_monthly_revenue_orders_trend.png"))

    # ── Chart 4: Country Performance & Return Rate ──────────────────────────────
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.8))
    intl = country_df[country_df["Country"] != "United Kingdom"].head(10).sort_values("Gross_Revenue", ascending=True)
    ibars = axes[0].barh(intl["Country"], intl["Gross_Revenue"], color=PALETTE["slate"])
    axes[0].set_title("Top 10 International Markets (Excluding UK = 85.1% Share)")
    axes[0].set_xlabel("Gross Merchandise Revenue (GBP)")
    axes[0].xaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    for b in ibars:
        w = b.get_width()
        axes[0].text(w + 4000, b.get_y() + b.get_height() / 2, f"£{w:,.0f}", va="center", fontsize=8.5)
    axes[0].set_xlim(0, intl["Gross_Revenue"].max() * 1.22)

    top_markets = country_df.head(10).sort_values("Return_Rate_Pct", ascending=True)
    rbars = axes[1].barh(top_markets["Country"], top_markets["Return_Rate_Pct"], color=[PALETTE["coral"] if v >= 20 else PALETTE["teal"] for v in top_markets["Return_Rate_Pct"]])
    axes[1].set_title("Order Return / Cancellation Rate (%) Across Top 10 Revenue Markets")
    axes[1].set_xlabel("Cancellation Rate (%)")
    for b in rbars:
        w = b.get_width()
        axes[1].text(w + 0.4, b.get_y() + b.get_height() / 2, f"{w:.1f}%", va="center", fontsize=8.5)
    axes[1].set_xlim(0, top_markets["Return_Rate_Pct"].max() * 1.18)
    saved.append(_save_fig(fig, vis_dir / "04_country_performance_and_returns.png"))

    # ── Chart 5: Product ABC Pareto & Top 12 SKUs ───────────────────────────────
    fig, axes = plt.subplots(1, 2, figsize=(14.5, 5.8))
    sku_pct = (np.arange(1, len(product_abc_df) + 1) / len(product_abc_df)) * 100.0
    cum_rev = product_abc_df["Cumulative_Revenue_Pct"].to_numpy()
    axes[0].plot(sku_pct, cum_rev, color=PALETTE["navy"], linewidth=2.4)
    class_a_pct = (product_abc_df["ABC_Class"] == "A (Top 80% Revenue)").mean() * 100.0
    class_b_pct = (product_abc_df["ABC_Class"] != "C (Long-Tail 5%)").mean() * 100.0
    axes[0].axvspan(0, class_a_pct, color=PALETTE["teal"], alpha=0.18, label=f"Class A: {class_a_pct:.1f}% SKUs → 80% Rev")
    axes[0].axvspan(class_a_pct, class_b_pct, color=PALETTE["amber"], alpha=0.22, label=f"Class B: {class_b_pct - class_a_pct:.1f}% SKUs → 15% Rev")
    axes[0].axvspan(class_b_pct, 100, color=PALETTE["gray"], alpha=0.12, label=f"Class C: {100 - class_b_pct:.1f}% SKUs → 5% Rev")
    axes[0].axhline(80, color=PALETTE["teal"], linestyle="--", linewidth=1.2)
    axes[0].axhline(95, color=PALETTE["orange"], linestyle="--", linewidth=1.2)
    axes[0].set_title(f"Product ABC Pareto Concentration ({len(product_abc_df):,} Valid SKUs)")
    axes[0].set_xlabel("Cumulative Share of SKUs (%)")
    axes[0].set_ylabel("Cumulative Share of Revenue (%)")
    axes[0].legend(loc="lower right", fontsize=9)

    top_skus = product_abc_df.head(12).sort_values("Total_Revenue", ascending=True)
    short_names = top_skus["Canonical_Description"].str.slice(0, 32)
    pbars = axes[1].barh(short_names, top_skus["Total_Revenue"], color=PALETTE["teal"])
    axes[1].set_title("Top 12 Revenue-Generating Merchandise SKUs")
    axes[1].set_xlabel("Gross Revenue (GBP)")
    axes[1].xaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    for b in pbars:
        w = b.get_width()
        axes[1].text(w + 2500, b.get_y() + b.get_height() / 2, f"£{w:,.0f}", va="center", fontsize=8.2)
    axes[1].set_xlim(0, top_skus["Total_Revenue"].max() * 1.22)
    saved.append(_save_fig(fig, vis_dir / "05_product_abc_pareto_analysis.png"))

    # ── Chart 6: Customer RFM Segmentation & Guest Checkout Split ───────────────
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.6))
    seg_summary = (
        rfm_df.groupby("Customer_Segment", as_index=False)
        .agg(Customers=("CustomerID", "count"), Revenue=("Monetary_Revenue", "sum"))
        .sort_values("Revenue", ascending=True)
    )
    seg_bars = axes[0].barh(seg_summary["Customer_Segment"], seg_summary["Revenue"], color=PALETTE["navy"])
    axes[0].set_title(f"Registered Customer Revenue by RFM Segment (n={len(rfm_df):,})")
    axes[0].set_xlabel("Registered Revenue (GBP)")
    axes[0].xaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    for b, cnt in zip(seg_bars, seg_summary["Customers"]):
        w = b.get_width()
        axes[0].text(w + 50000, b.get_y() + b.get_height() / 2, f"£{w / 1e6:.2f}M ({int(cnt):,} cust)", va="center", fontsize=8.5)
    axes[0].set_xlim(0, seg_summary["Revenue"].max() * 1.32)

    reg_rev = audit["gross_merchandise_revenue_gbp"] - audit["guest_revenue_gbp"]
    guest_rev = audit["guest_revenue_gbp"]
    split_labels = ["Registered Customers\n(Known CustomerID)", "Guest / Unregistered\n(Missing CustomerID Preserved)"]
    split_vals = [reg_rev, guest_rev]
    sb = axes[1].bar(split_labels, split_vals, color=[PALETTE["teal"], PALETTE["orange"]], width=0.5)
    axes[1].set_title("Impact of Missing CustomerID Preservation Strategy")
    axes[1].set_ylabel("Gross Merchandise Revenue (GBP)")
    axes[1].yaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    for b in sb:
        h = b.get_height()
        pct = h / audit["gross_merchandise_revenue_gbp"] * 100.0
        axes[1].text(b.get_x() + b.get_width() / 2, h + 150000, f"£{h / 1e6:.2f}M\n({pct:.1f}%)", ha="center", va="bottom", fontweight="bold")
    axes[1].set_ylim(0, max(split_vals) * 1.18)
    saved.append(_save_fig(fig, vis_dir / "06_customer_rfm_segmentation.png"))

    # ── Chart 7: Weekday x Hour Operational Heatmap ─────────────────────────────
    fig, axes = plt.subplots(1, 2, figsize=(14.5, 5.4), gridspec_kw={"width_ratios": [1.5, 1.0]})
    weekday_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    pivot_orders = (
        weekday_hour_df.pivot(index="Weekday_Name", columns="Hour_Of_Day", values="Orders")
        .reindex(weekday_order)
        .fillna(0)
    )
    sns.heatmap(pivot_orders, cmap="YlGnBu", linewidths=0.4, ax=axes[0], cbar_kws={"label": "Valid Orders"})
    axes[0].set_title("Operational Order Volume Heatmap (Weekday × Hour of Day)")
    axes[0].set_xlabel("Hour of Day (24h)")
    axes[0].set_ylabel("")

    day_rev = weekday_hour_df.groupby("Weekday_Name", observed=False)["Revenue"].sum()
    dbars = axes[1].bar(day_rev.index.astype(str), day_rev.values, color=PALETTE["slate"])
    axes[1].set_title("Total Revenue by Day of Week (Note: Zero Saturday Operations)")
    axes[1].set_ylabel("Gross Revenue (GBP)")
    axes[1].yaxis.set_major_formatter(mticker.FuncFormatter(_gbp_formatter))
    axes[1].tick_params(axis="x", rotation=25)
    for b in dbars:
        h = b.get_height()
        if h > 0:
            axes[1].text(b.get_x() + b.get_width() / 2, h + 30000, f"£{h / 1e6:.2f}M", ha="center", va="bottom", fontsize=8.5)
    axes[1].set_ylim(0, day_rev.max() * 1.15)
    saved.append(_save_fig(fig, vis_dir / "07_weekday_hour_sales_heatmap.png"))

    # ── Chart 8: Quarantine Breakdown & Line-Value Outlier Diagnostics ──────────
    fig, axes = plt.subplots(1, 2, figsize=(14, 5.5))
    q_agg = (
        quarantined_df.assign(Abs_Value=quarantined_df["Line_Total"].abs())
        .groupby("Record_Status", as_index=False)
        .agg(Rows=("InvoiceNo", "size"), Abs_GBP=("Abs_Value", "sum"))
        .sort_values("Rows", ascending=True)
    )
    q_labels = q_agg["Record_Status"].str.replace("QUARANTINE_", "", regex=False).str.replace("_", " ").str.title()
    qbars = axes[0].barh(q_labels, q_agg["Rows"], color=PALETTE["coral"])
    axes[0].set_title(f"Quarantined Anomaly Records Isolated (n={len(quarantined_df):,})")
    axes[0].set_xlabel("Quarantined Row Count")
    axes[0].xaxis.set_major_formatter(mticker.StrMethodFormatter("{x:,.0f}"))
    for b, gbp in zip(qbars, q_agg["Abs_GBP"]):
        w = b.get_width()
        axes[0].text(w + 180, b.get_y() + b.get_height() / 2, f"{int(w):,} rows (£{gbp / 1e3:,.0f}K abs)", va="center", fontsize=8.5)
    axes[0].set_xlim(0, q_agg["Rows"].max() * 1.42)

    normal_vals = clean_df.loc[~clean_df["Is_Wash_Order_Pair"], "Line_Total"]
    wash_vals = clean_df.loc[clean_df["Is_Wash_Order_Pair"], "Line_Total"]
    axes[1].hist(np.log10(normal_vals.clip(lower=0.01)), bins=45, color=PALETTE["slate"], alpha=0.85, label="Normal Merchandise Lines (log10 £)")
    if not wash_vals.empty:
        axes[1].hist(np.log10(wash_vals.clip(lower=0.01)), bins=20, color=PALETTE["coral"], alpha=0.90, label=f"Flagged Wash Pairs (n={len(wash_vals)})")
    axes[1].axvline(np.log10(audit["iqr_upper_threshold_gbp"]), color=PALETTE["amber"], linestyle="--", linewidth=2.0, label=f"IQR Upper Threshold (£{audit['iqr_upper_threshold_gbp']:.2f})")
    axes[1].set_yscale("log")
    axes[1].set_title("Log10 Line-Item Value Distribution & IQR / Wash Thresholds")
    axes[1].set_xlabel("log10(Line Total in GBP)  [e.g., 1=£10, 2=£100, 3=£1,000, 5=£100,000]")
    axes[1].set_ylabel("Transaction Line Frequency (Log Scale)")
    axes[1].annotate(
        "Reversed Bulk Washes\n(£77.2K & £168.5K)",
        xy=(4.88, 2),
        xytext=(3.65, 280),
        bbox=dict(boxstyle="round,pad=0.25", facecolor="white", edgecolor=PALETTE["coral"], alpha=0.92),
        arrowprops=dict(arrowstyle="->", color=PALETTE["coral"], lw=1.5),
        fontsize=8.5,
        fontweight="bold",
        color=PALETTE["coral"],
    )
    axes[1].legend(loc="upper right", fontsize=8.5)
    saved.append(_save_fig(fig, vis_dir / "08_outlier_and_anomaly_diagnostics.png"))

    elapsed = round(time.perf_counter() - t0, 3)
    return {"chart_paths": [str(p) for p in saved], "charts_sec": elapsed}

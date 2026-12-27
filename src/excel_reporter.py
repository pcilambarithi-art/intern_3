"""Automated multi-sheet Excel Executive Report generator using XlsxWriter.

Generates a richly formatted, formula-driven 7-sheet workbook
(`Retail_Automation_Executive_Report.xlsx`) with:
- Dynamic cross-sheet Excel formulas (SUM, AVERAGE, COUNTIF, SUMIF, IFERROR, RANK, IF)
- Structured Excel Tables with freeze panes and custom number/currency formatting
- Conditional formatting (data bars & color scales)
- Native embedded Excel charts (Monthly Trend, Top Markets, ABC Tiers, RFM Segments)
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import time
from typing import Any

import pandas as pd
import xlsxwriter


def _col_letter(idx: int) -> str:
    """Convert 0-based column index to Excel column letters (e.g. 0 -> A, 26 -> AA)."""
    letters = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        letters.append(chr(65 + rem))
    return "".join(reversed(letters))


def _auto_col_widths(ws: xlsxwriter.worksheet.Worksheet, df: pd.DataFrame, min_width: int = 12, max_width: int = 42, extra: int = 4) -> None:
    """Auto-fit worksheet column widths based on header and sample cell lengths."""
    sample = df.head(250)
    for col_idx, col_name in enumerate(df.columns):
        max_len = len(str(col_name))
        if not sample.empty:
            col_max = int(sample[col_name].astype(str).str.len().max())
            max_len = max(max_len, col_max)
        ws.set_column(col_idx, col_idx, min(max(max_len + extra, min_width), max_width))


def build_excel_executive_report(
    pipeline_results: dict[str, Any],
    output_path: str | Path,
) -> dict[str, Any]:
    """Build the 7-sheet automated Excel executive report and return generation metadata."""
    t0 = time.perf_counter()
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)

    audit: dict[str, Any] = pipeline_results["audit"]
    audit_steps_df: pd.DataFrame = pipeline_results["audit_steps_df"]
    monthly_df: pd.DataFrame = pipeline_results["monthly_df"]
    country_df: pd.DataFrame = pipeline_results["country_df"]
    product_abc_df: pd.DataFrame = pipeline_results["product_abc_df"]
    rfm_df: pd.DataFrame = pipeline_results["rfm_df"]
    quarantined_df: pd.DataFrame = pipeline_results["quarantined_df"]
    clean_df: pd.DataFrame = pipeline_results["clean_df"]

    wb = xlsxwriter.Workbook(str(out_file), {"nan_inf_to_errors": True})

    # Shared corporate formatting palette
    fmt_title = wb.add_format({"bold": True, "font_size": 16, "font_color": "#FFFFFF", "bg_color": "#1D3557", "valign": "vcenter", "indent": 1})
    fmt_subtitle = wb.add_format({"italic": True, "font_size": 10, "font_color": "#E2E8F0", "bg_color": "#264653", "valign": "vcenter", "indent": 1})
    fmt_section = wb.add_format({"bold": True, "font_size": 12, "font_color": "#1D3557", "bottom": 2, "bottom_color": "#2A9D8F", "valign": "vcenter"})
    fmt_header = wb.add_format({"bold": True, "font_size": 10, "font_color": "#FFFFFF", "bg_color": "#1D3557", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "text_wrap": True})
    fmt_kpi_label = wb.add_format({"bold": True, "font_size": 9, "font_color": "#475569", "bg_color": "#F1F5F9", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter"})
    fmt_kpi_currency = wb.add_format({"bold": True, "font_size": 14, "font_color": "#1D3557", "bg_color": "#FFFFFF", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "num_format": "£#,##0.00"})
    fmt_kpi_int = wb.add_format({"bold": True, "font_size": 14, "font_color": "#1D3557", "bg_color": "#FFFFFF", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "num_format": "#,##0"})
    fmt_kpi_pct = wb.add_format({"bold": True, "font_size": 14, "font_color": "#2A9D8F", "bg_color": "#FFFFFF", "border": 1, "border_color": "#CBD5E1", "align": "center", "valign": "vcenter", "num_format": "0.00%"})

    fmt_text = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "valign": "vcenter"})
    fmt_text_center = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "align": "center", "valign": "vcenter"})
    fmt_int = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "num_format": "#,##0", "valign": "vcenter"})
    fmt_currency = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "num_format": "£#,##0.00", "valign": "vcenter"})
    fmt_pct = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "num_format": "0.00%", "valign": "vcenter"})
    fmt_decimal = wb.add_format({"font_size": 10, "border": 1, "border_color": "#E2E8F0", "num_format": "0.00", "valign": "vcenter"})

    fmt_total_label = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "valign": "vcenter"})
    fmt_total_int = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "num_format": "#,##0", "valign": "vcenter"})
    fmt_total_decimal = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "num_format": "0.00", "valign": "vcenter"})
    fmt_total_currency = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "num_format": "£#,##0.00", "valign": "vcenter"})
    fmt_total_pct = wb.add_format({"bold": True, "font_size": 10, "bg_color": "#E2E8F0", "border": 1, "border_color": "#94A3B8", "num_format": "0.00%", "valign": "vcenter"})

    # Create all 7 worksheets upfront in exact presentation order
    ws_exec = wb.add_worksheet("Executive_Summary")
    ws_audit = wb.add_worksheet("Data_Quality_Audit")
    ws_monthly = wb.add_worksheet("Monthly_Trend_KPIs")
    ws_country = wb.add_worksheet("Country_Performance")
    ws_abc = wb.add_worksheet("Product_ABC_Summary")
    ws_rfm = wb.add_worksheet("Customer_RFM_Segments")
    ws_quar = wb.add_worksheet("Anomaly_Quarantine_Log")

    for ws in (ws_exec, ws_audit, ws_monthly, ws_country, ws_abc, ws_rfm, ws_quar):
        ws.hide_gridlines(2)

    # =========================================================================
    # SHEET 2: Data_Quality_Audit
    # =========================================================================
    ws_audit.merge_range("A1:F1", "Automated Data Quality & Preprocessing Audit", fmt_title)
    ws_audit.merge_range("A2:F2", f"Source: {audit['dataset_name']} | Generated: {datetime.now().strftime('%Y-%m-%d %H:%M')}", fmt_subtitle)
    ws_audit.set_row(0, 28)
    ws_audit.set_row(1, 20)

    ws_audit.write("A4", "1. Step-by-Step Preprocessing & Quarantine Funnel", fmt_section)
    audit_headers = ["Step", "Stage", "Automated Action", "Records Affected", "Remaining Valid Pool", "Status"]
    for c_idx, h in enumerate(audit_headers):
        ws_audit.write(5, c_idx, h, fmt_header)
    ws_audit.set_row(5, 24)

    audit_start_row = 6  # 0-based (Excel row 7)
    for r_idx, row in audit_steps_df.iterrows():
        er = audit_start_row + r_idx
        ws_audit.write_number(er, 0, int(row["Step"]), fmt_text_center)
        ws_audit.write_string(er, 1, str(row["Stage"]), fmt_text)
        ws_audit.write_string(er, 2, str(row["Action"]), fmt_text)
        ws_audit.write_number(er, 3, int(row["Records_Affected"]), fmt_int)
        ws_audit.write_number(er, 4, int(row["Remaining_Valid_Pool"]), fmt_int)
        ws_audit.write_string(er, 5, str(row["Status"]), fmt_text_center)

    audit_end_row = audit_start_row + len(audit_steps_df) - 1
    ws_audit.add_table(
        audit_start_row - 1, 0, audit_end_row, 5,
        {
            "name": "AuditFunnelTable",
            "style": "Table Style Medium 2",
            "columns": [{"header": h} for h in audit_headers],
        },
    )
    ws_audit.conditional_format(
        audit_start_row + 1, 3, audit_end_row, 3,
        {"type": "data_bar", "bar_color": "#2A9D8F"},
    )

    # Quarantine Breakdown table with live Excel formulas
    q_title_row = audit_end_row + 3
    ws_audit.write(q_title_row, 0, "2. Quarantine Isolation Breakdown", fmt_section)
    q_hdr_row = q_title_row + 2
    q_headers = ["Quarantine Category", "Records Isolated", "Share of Quarantined (%)"]
    for c_idx, h in enumerate(q_headers):
        ws_audit.write(q_hdr_row, c_idx, h, fmt_header)

    q_items = sorted(audit["quarantine_breakdown"].items(), key=lambda x: x[1], reverse=True)
    q_first = q_hdr_row + 1
    q_total_excel_row = q_first + len(q_items) + 1  # 1-based row number
    for idx, (label, cnt) in enumerate(q_items):
        r = q_first + idx
        er_1based = r + 1
        ws_audit.write_string(r, 0, label, fmt_text)
        ws_audit.write_number(r, 1, int(cnt), fmt_int)
        ws_audit.write_formula(r, 2, f"=IFERROR(B{er_1based}/$B${q_total_excel_row},0)", fmt_pct)

    q_tot_idx = q_first + len(q_items)
    ws_audit.write_string(q_tot_idx, 0, "Total Quarantined Records", fmt_total_label)
    ws_audit.write_formula(q_tot_idx, 1, f"=SUM(B{q_first + 1}:B{q_tot_idx})", fmt_total_int)
    ws_audit.write_formula(q_tot_idx, 2, f"=SUM(C{q_first + 1}:C{q_tot_idx})", fmt_total_pct)

    # Before vs After Quality Metrics table
    ba_hdr_row = q_tot_idx + 3
    ws_audit.write(ba_hdr_row - 2, 0, "3. Before vs. After Data Quality Metrics", fmt_section)
    ba_headers = ["Quality Metric", "Raw Dataset", "Cleaned Dataset", "Improvement / Delta"]
    for c_idx, h in enumerate(ba_headers):
        ws_audit.write(ba_hdr_row, c_idx, h, fmt_header)

    ba_rows = [
        ("Attribute Completeness (%)", audit["raw_completeness_pct"] / 100.0, audit["clean_completeness_pct"] / 100.0, "pct"),
        ("Exact Duplicate Records", audit["exact_duplicates_removed"], 0, "int"),
        ("Missing Descriptions", audit["raw_missing_description"], audit["missing_description_unmapped"], "int"),
        ("Whitespace / Multi-Space Anomalies", audit["raw_whitespace_descriptions"] + audit["raw_multispace_descriptions"], 0, "int"),
        ("StockCode Case Inconsistencies", audit["raw_stockcode_case_variants"], 0, "int"),
        ("Country Alias Variants (EIRE/RSA/USA)", audit["raw_country_variants_standardized"], 0, "int"),
    ]
    for idx, (metric, raw_v, clean_v, kind) in enumerate(ba_rows):
        r = ba_hdr_row + 1 + idx
        r1 = r + 1
        ws_audit.write_string(r, 0, metric, fmt_text)
        if kind == "pct":
            ws_audit.write_number(r, 1, raw_v, fmt_pct)
            ws_audit.write_number(r, 2, clean_v, fmt_pct)
            ws_audit.write_formula(r, 3, f"=C{r1}-B{r1}", fmt_pct)
        else:
            ws_audit.write_number(r, 1, int(raw_v), fmt_int)
            ws_audit.write_number(r, 2, int(clean_v), fmt_int)
            ws_audit.write_formula(r, 3, f"=C{r1}-B{r1}", fmt_int)

    ws_audit.set_column("A:A", 36)
    ws_audit.set_column("B:B", 28)
    ws_audit.set_column("C:C", 54)
    ws_audit.set_column("D:F", 22)
    ws_audit.freeze_panes(6, 0)

    # =========================================================================
    # SHEET 3: Monthly_Trend_KPIs
    # =========================================================================
    ws_monthly.merge_range("A1:M1", "Monthly Sales, Order Volume & Cancellation Trends (Dec 2010 – Dec 2011)", fmt_title)
    ws_monthly.merge_range("A2:M2", "Dynamic Excel formulas compute AOV, Cancellation Rate %, and MoM Revenue Growth %", fmt_subtitle)
    ws_monthly.set_row(0, 28)
    ws_monthly.set_row(1, 20)

    m_headers = [
        "Year_Month",
        "Month_Label",
        "Valid_Orders",
        "Line_Items",
        "Active_Customers",
        "Total_Units",
        "Gross_Merchandise_Revenue",
        "Net_Adjusted_Revenue",
        "Guest_Revenue",
        "Cancelled_Orders",
        "Avg_Order_Value",
        "Cancellation_Rate_Pct",
        "MoM_Growth_Pct",
    ]
    for c_idx, h in enumerate(m_headers):
        ws_monthly.write(3, c_idx, h, fmt_header)
    ws_monthly.set_row(3, 26)

    m_first = 4  # Excel row 5
    n_months = len(monthly_df)
    for idx, row in monthly_df.iterrows():
        r = m_first + idx
        r1 = r + 1
        ws_monthly.write_string(r, 0, str(row["Year_Month"]), fmt_text_center)
        ws_monthly.write_string(r, 1, str(row["Month_Label"]), fmt_text_center)
        ws_monthly.write_number(r, 2, int(row["Valid_Orders"]), fmt_int)
        ws_monthly.write_number(r, 3, int(row["Line_Items"]), fmt_int)
        ws_monthly.write_number(r, 4, int(row["Active_Customers"]), fmt_int)
        ws_monthly.write_number(r, 5, int(row["Total_Units"]), fmt_int)
        ws_monthly.write_number(r, 6, float(row["Gross_Merchandise_Revenue"]), fmt_currency)
        ws_monthly.write_number(r, 7, float(row["Net_Adjusted_Revenue"]), fmt_currency)
        ws_monthly.write_number(r, 8, float(row["Guest_Revenue"]), fmt_currency)
        ws_monthly.write_number(r, 9, int(row["Cancelled_Orders"]), fmt_int)
        # Dynamic Excel formulas
        ws_monthly.write_formula(r, 10, f"=IFERROR(G{r1}/C{r1},0)", fmt_currency)
        ws_monthly.write_formula(r, 11, f"=IFERROR(J{r1}/(C{r1}+J{r1}),0)", fmt_pct)
        if idx == 0:
            ws_monthly.write_string(r, 12, "Baseline", fmt_text_center)
        else:
            ws_monthly.write_formula(r, 12, f"=IFERROR((G{r1}-G{r1 - 1})/G{r1 - 1},0)", fmt_pct)

    m_last = m_first + n_months - 1
    m_tot = m_last + 1
    m_tot_1based = m_tot + 1
    ws_monthly.write_string(m_tot, 0, "TOTAL / AVG", fmt_total_label)
    ws_monthly.write_string(m_tot, 1, f"{n_months} Months", fmt_total_label)
    for col_i in (2, 3, 5, 9):
        cl = _col_letter(col_i)
        ws_monthly.write_formula(m_tot, col_i, f"=SUM({cl}{m_first + 1}:{cl}{m_last + 1})", fmt_total_int)
    ws_monthly.write_formula(m_tot, 4, f"=AVERAGE(E{m_first + 1}:E{m_last + 1})", fmt_total_int)
    for col_i in (6, 7, 8):
        cl = _col_letter(col_i)
        ws_monthly.write_formula(m_tot, col_i, f"=SUM({cl}{m_first + 1}:{cl}{m_last + 1})", fmt_total_currency)
    ws_monthly.write_formula(m_tot, 10, f"=IFERROR(G{m_tot_1based}/C{m_tot_1based},0)", fmt_total_currency)
    ws_monthly.write_formula(m_tot, 11, f"=IFERROR(J{m_tot_1based}/(C{m_tot_1based}+J{m_tot_1based}),0)", fmt_total_pct)
    ws_monthly.write_formula(m_tot, 12, f"=AVERAGE(M{m_first + 2}:M{m_last + 1})", fmt_total_pct)

    ws_monthly.conditional_format(m_first, 6, m_last, 6, {"type": "data_bar", "bar_color": "#1D3557"})
    ws_monthly.conditional_format(m_first + 1, 12, m_last, 12, {"type": "3_color_scale"})
    ws_monthly.set_column("A:B", 14)
    ws_monthly.set_column("C:F", 16)
    ws_monthly.set_column("G:I", 22)
    ws_monthly.set_column("J:M", 18)
    ws_monthly.freeze_panes(4, 2)

    chart_monthly = wb.add_chart({"type": "column"})
    chart_monthly.add_series(
        {
            "name": "Gross Revenue (£)",
            "categories": ["Monthly_Trend_KPIs", m_first, 1, m_last, 1],
            "values": ["Monthly_Trend_KPIs", m_first, 6, m_last, 6],
            "fill": {"color": "#1D3557"},
        }
    )
    chart_monthly.add_series(
        {
            "name": "Net Adjusted Revenue (£)",
            "categories": ["Monthly_Trend_KPIs", m_first, 1, m_last, 1],
            "values": ["Monthly_Trend_KPIs", m_first, 7, m_last, 7],
            "fill": {"color": "#2A9D8F"},
        }
    )
    chart_monthly.set_title({"name": "Monthly Gross vs. Net Adjusted Merchandise Revenue (£)"})
    chart_monthly.set_x_axis({"name": "Month"})
    chart_monthly.set_y_axis({"name": "Revenue (GBP)", "num_format": "£#,##0"})
    chart_monthly.set_size({"width": 780, "height": 340})
    ws_monthly.insert_chart(f"A{m_tot + 3}", chart_monthly)

    # =========================================================================
    # SHEET 4: Country_Performance
    # =========================================================================
    ws_country.merge_range("A1:K1", "Market & Country Performance Summary (38 Standardized Markets)", fmt_title)
    ws_country.merge_range("A2:K2", "Country aliases normalized (EIRE -> Ireland, RSA -> South Africa, USA -> United States)", fmt_subtitle)
    ws_country.set_row(0, 28)
    ws_country.set_row(1, 20)

    c_headers = [
        "Revenue_Rank",
        "Country",
        "Market_Region",
        "Valid_Orders",
        "Line_Items",
        "Registered_Customers",
        "Total_Units",
        "Gross_Revenue",
        "Revenue_Share_Pct",
        "Avg_Order_Value",
        "Return_Rate_Pct",
    ]
    for c_idx, h in enumerate(c_headers):
        ws_country.write(3, c_idx, h, fmt_header)
    ws_country.set_row(3, 24)

    c_first = 4
    n_countries = len(country_df)
    c_last = c_first + n_countries - 1
    c_tot = c_last + 1
    c_tot_1based = c_tot + 1

    for idx, row in country_df.iterrows():
        r = c_first + idx
        r1 = r + 1
        ws_country.write_formula(r, 0, f"=RANK(H{r1},$H${c_first + 1}:$H${c_last + 1})", fmt_text_center)
        ws_country.write_string(r, 1, str(row["Country"]), fmt_text)
        ws_country.write_string(r, 2, str(row["Market_Region"]), fmt_text)
        ws_country.write_number(r, 3, int(row["Valid_Orders"]), fmt_int)
        ws_country.write_number(r, 4, int(row["Line_Items"]), fmt_int)
        ws_country.write_number(r, 5, int(row["Registered_Customers"]), fmt_int)
        ws_country.write_number(r, 6, int(row["Total_Units"]), fmt_int)
        ws_country.write_number(r, 7, float(row["Gross_Revenue"]), fmt_currency)
        ws_country.write_formula(r, 8, f"=IFERROR(H{r1}/$H${c_tot_1based},0)", fmt_pct)
        ws_country.write_formula(r, 9, f"=IFERROR(H{r1}/D{r1},0)", fmt_currency)
        # Keep exact precomputed return rate against cancelled invoices
        ws_country.write_number(r, 10, float(row["Return_Rate_Pct"]) / 100.0, fmt_pct)

    ws_country.write_string(c_tot, 0, "-", fmt_total_label)
    ws_country.write_string(c_tot, 1, "TOTAL ALL MARKETS", fmt_total_label)
    ws_country.write_string(c_tot, 2, f"{country_df['Market_Region'].nunique()} Regions", fmt_total_label)
    for col_i in (3, 4, 5, 6):
        cl = _col_letter(col_i)
        ws_country.write_formula(c_tot, col_i, f"=SUM({cl}{c_first + 1}:{cl}{c_last + 1})", fmt_total_int)
    ws_country.write_formula(c_tot, 7, f"=SUM(H{c_first + 1}:H{c_last + 1})", fmt_total_currency)
    ws_country.write_formula(c_tot, 8, f"=SUM(I{c_first + 1}:I{c_last + 1})", fmt_total_pct)
    ws_country.write_formula(c_tot, 9, f"=IFERROR(H{c_tot_1based}/D{c_tot_1based},0)", fmt_total_currency)
    ws_country.write_formula(c_tot, 10, f"=AVERAGE(K{c_first + 1}:K{c_last + 1})", fmt_total_pct)

    ws_country.conditional_format(c_first, 7, c_last, 7, {"type": "data_bar", "bar_color": "#2A9D8F"})
    ws_country.set_column("A:A", 14)
    ws_country.set_column("B:C", 22)
    ws_country.set_column("D:G", 17)
    ws_country.set_column("H:K", 18)
    ws_country.freeze_panes(4, 2)

    chart_country = wb.add_chart({"type": "bar"})
    # Top 10 international markets (rows 2..11 of sorted Country_Performance, excluding UK row 1)
    chart_country.add_series(
        {
            "name": "Gross Revenue (£)",
            "categories": ["Country_Performance", c_first + 1, 1, min(c_first + 10, c_last), 1],
            "values": ["Country_Performance", c_first + 1, 7, min(c_first + 10, c_last), 7],
            "fill": {"color": "#457B9D"},
        }
    )
    chart_country.set_title({"name": "Top 10 International Markets (Excluding UK)"})
    chart_country.set_x_axis({"name": "Revenue (GBP)", "num_format": "£#,##0"})
    chart_country.set_y_axis({"reverse": True})
    chart_country.set_legend({"none": True})
    chart_country.set_size({"width": 520, "height": 340})
    ws_country.insert_chart("M4", chart_country)

    # =========================================================================
    # SHEET 5: Product_ABC_Summary
    # =========================================================================
    ws_abc.merge_range("A1:J1", "Product Catalog & ABC Pareto Revenue Classification (3,798 Valid SKUs)", fmt_title)
    ws_abc.merge_range("A2:J2", "Class A = Top 80% Cumulative Revenue | Class B = Next 15% | Class C = Long-Tail 5%", fmt_subtitle)
    ws_abc.set_row(0, 28)
    ws_abc.set_row(1, 20)

    # Top ABC Summary Box (Rows 4..8) using live COUNTIF / SUMIF formulas
    abc_tiers = ["A (Top 80% Revenue)", "B (Next 15% Revenue)", "C (Long-Tail 5%)"]
    p_first = 10  # Excel row 11
    n_skus = len(product_abc_df)
    p_last = p_first + n_skus - 1

    ws_abc.write("A4", "ABC Tier Summary (Live Formulas)", fmt_section)
    for c_idx, h in enumerate(["ABC_Class", "SKU_Count", "SKU_Share_Pct", "Total_Revenue", "Revenue_Share_Pct"]):
        ws_abc.write(4, c_idx, h, fmt_header)

    for i, tier in enumerate(abc_tiers):
        r = 5 + i
        r1 = r + 1
        ws_abc.write_string(r, 0, tier, fmt_text)
        ws_abc.write_formula(r, 1, f'=COUNTIF($J${p_first + 1}:$J${p_last + 1},A{r1})', fmt_int)
        ws_abc.write_formula(r, 2, f"=IFERROR(B{r1}/$B$9,0)", fmt_pct)
        ws_abc.write_formula(r, 3, f'=SUMIF($J${p_first + 1}:$J${p_last + 1},A{r1},$E${p_first + 1}:$E${p_last + 1})', fmt_currency)
        ws_abc.write_formula(r, 4, f"=IFERROR(D{r1}/$D$9,0)", fmt_pct)

    ws_abc.write_string(8, 0, "TOTAL CATALOG", fmt_total_label)
    ws_abc.write_formula(8, 1, "=SUM(B6:B8)", fmt_total_int)
    ws_abc.write_formula(8, 2, "=SUM(C6:C8)", fmt_total_pct)
    ws_abc.write_formula(8, 3, "=SUM(D6:D8)", fmt_total_currency)
    ws_abc.write_formula(8, 4, "=SUM(E6:E8)", fmt_total_pct)

    p_headers = [
        "SKU_Rank",
        "StockCode",
        "Canonical_Description",
        "Product_Category",
        "Total_Revenue",
        "Total_Units",
        "Order_Count",
        "Avg_Unit_Price",
        "Revenue_Share_Pct",
        "ABC_Class",
    ]
    for c_idx, h in enumerate(p_headers):
        ws_abc.write(p_first - 1, c_idx, h, fmt_header)
    ws_abc.set_row(p_first - 1, 24)

    for idx, row in product_abc_df.iterrows():
        r = p_first + idx
        r1 = r + 1
        ws_abc.write_number(r, 0, int(row["SKU_Rank"]), fmt_text_center)
        ws_abc.write_string(r, 1, str(row["StockCode"]), fmt_text_center)
        ws_abc.write_string(r, 2, str(row["Canonical_Description"]), fmt_text)
        ws_abc.write_string(r, 3, str(row["Product_Category"]), fmt_text)
        ws_abc.write_number(r, 4, float(row["Total_Revenue"]), fmt_currency)
        ws_abc.write_number(r, 5, int(row["Total_Units"]), fmt_int)
        ws_abc.write_number(r, 6, int(row["Order_Count"]), fmt_int)
        ws_abc.write_number(r, 7, float(row["Avg_Unit_Price"]), fmt_currency)
        ws_abc.write_formula(r, 8, f"=IFERROR(E{r1}/$D$9,0)", fmt_pct)
        ws_abc.write_string(r, 9, str(row["ABC_Class"]), fmt_text_center)

    ws_abc.add_table(
        p_first - 1, 0, p_last, 9,
        {
            "name": "ProductABCTable",
            "style": "Table Style Medium 9",
            "columns": [{"header": h} for h in p_headers],
        },
    )
    ws_abc.set_column("A:B", 14)
    ws_abc.set_column("C:C", 38)
    ws_abc.set_column("D:D", 22)
    ws_abc.set_column("E:I", 16)
    ws_abc.set_column("J:J", 22)
    ws_abc.freeze_panes(p_first, 2)

    chart_abc = wb.add_chart({"type": "column"})
    chart_abc.add_series(
        {
            "name": "Revenue (£)",
            "categories": ["Product_ABC_Summary", 5, 0, 7, 0],
            "values": ["Product_ABC_Summary", 5, 3, 7, 3],
            "fill": {"color": "#E76F51"},
        }
    )
    chart_abc.set_title({"name": "Revenue Concentration by ABC Tier"})
    chart_abc.set_y_axis({"num_format": "£#,##0"})
    chart_abc.set_legend({"none": True})
    chart_abc.set_size({"width": 430, "height": 200})
    ws_abc.insert_chart("G3", chart_abc)

    # =========================================================================
    # SHEET 6: Customer_RFM_Segments
    # =========================================================================
    ws_rfm.merge_range("A1:K1", "Registered Customer RFM Segmentation (Recency, Frequency, Monetary)", fmt_title)
    ws_rfm.merge_range("A2:K2", "4,334 Registered Customers segmented via quintile RFM scoring (Guest checkouts tracked separately)", fmt_subtitle)
    ws_rfm.set_row(0, 28)
    ws_rfm.set_row(1, 20)

    segments_order = [
        "Champions",
        "Loyal Customers",
        "Potential Loyalists",
        "New / Promising",
        "Need Attention",
        "At Risk",
        "Dormant / Lost",
    ]
    rfm_first = 14  # Excel row 15
    n_cust = len(rfm_df)
    rfm_last = rfm_first + n_cust - 1

    ws_rfm.write("A4", "RFM Segment Summary (Live COUNTIF / SUMIF Formulas)", fmt_section)
    for c_idx, h in enumerate(["Customer_Segment", "Customer_Count", "Customer_Share_Pct", "Total_Revenue", "Revenue_Share_Pct", "Avg_Spend_Per_Customer"]):
        ws_rfm.write(4, c_idx, h, fmt_header)

    for i, seg in enumerate(segments_order):
        r = 5 + i
        r1 = r + 1
        ws_rfm.write_string(r, 0, seg, fmt_text)
        ws_rfm.write_formula(r, 1, f'=COUNTIF($K${rfm_first + 1}:$K${rfm_last + 1},A{r1})', fmt_int)
        ws_rfm.write_formula(r, 2, f"=IFERROR(B{r1}/$B$13,0)", fmt_pct)
        ws_rfm.write_formula(r, 3, f'=SUMIF($K${rfm_first + 1}:$K${rfm_last + 1},A{r1},$F${rfm_first + 1}:$F${rfm_last + 1})', fmt_currency)
        ws_rfm.write_formula(r, 4, f"=IFERROR(D{r1}/$D$13,0)", fmt_pct)
        ws_rfm.write_formula(r, 5, f"=IFERROR(D{r1}/B{r1},0)", fmt_currency)

    ws_rfm.write_string(12, 0, "TOTAL REGISTERED", fmt_total_label)
    ws_rfm.write_formula(12, 1, "=SUM(B6:B12)", fmt_total_int)
    ws_rfm.write_formula(12, 2, "=SUM(C6:C12)", fmt_total_pct)
    ws_rfm.write_formula(12, 3, "=SUM(D6:D12)", fmt_total_currency)
    ws_rfm.write_formula(12, 4, "=SUM(E6:E12)", fmt_total_pct)
    ws_rfm.write_formula(12, 5, "=IFERROR(D13/B13,0)", fmt_total_currency)

    rfm_headers = [
        "CustomerID",
        "Country",
        "Market_Region",
        "Recency_Days",
        "Frequency_Orders",
        "Monetary_Revenue",
        "Avg_Order_Value",
        "R_Score",
        "F_Score",
        "M_Score",
        "Customer_Segment",
    ]
    for c_idx, h in enumerate(rfm_headers):
        ws_rfm.write(rfm_first - 1, c_idx, h, fmt_header)
    ws_rfm.set_row(rfm_first - 1, 24)

    for idx, row in rfm_df.iterrows():
        r = rfm_first + idx
        ws_rfm.write_string(r, 0, str(row["CustomerID"]), fmt_text_center)
        ws_rfm.write_string(r, 1, str(row["Country"]), fmt_text)
        ws_rfm.write_string(r, 2, str(row["Market_Region"]), fmt_text)
        ws_rfm.write_number(r, 3, int(row["Recency_Days"]), fmt_int)
        ws_rfm.write_number(r, 4, int(row["Frequency_Orders"]), fmt_int)
        ws_rfm.write_number(r, 5, float(row["Monetary_Revenue"]), fmt_currency)
        ws_rfm.write_number(r, 6, float(row["Avg_Order_Value"]), fmt_currency)
        ws_rfm.write_number(r, 7, int(row["R_Score"]), fmt_text_center)
        ws_rfm.write_number(r, 8, int(row["F_Score"]), fmt_text_center)
        ws_rfm.write_number(r, 9, int(row["M_Score"]), fmt_text_center)
        ws_rfm.write_string(r, 10, str(row["Customer_Segment"]), fmt_text_center)

    ws_rfm.add_table(
        rfm_first - 1, 0, rfm_last, 10,
        {
            "name": "RFMTable",
            "style": "Table Style Medium 4",
            "columns": [{"header": h} for h in rfm_headers],
        },
    )
    ws_rfm.set_column("A:A", 22)
    ws_rfm.set_column("B:C", 20)
    ws_rfm.set_column("D:G", 17)
    ws_rfm.set_column("H:J", 11)
    ws_rfm.set_column("K:K", 22)
    ws_rfm.freeze_panes(rfm_first, 1)

    chart_rfm = wb.add_chart({"type": "bar"})
    chart_rfm.add_series(
        {
            "name": "Segment Revenue (£)",
            "categories": ["Customer_RFM_Segments", 5, 0, 11, 0],
            "values": ["Customer_RFM_Segments", 5, 3, 11, 3],
            "fill": {"color": "#2A9D8F"},
        }
    )
    chart_rfm.set_title({"name": "Registered Customer Revenue by RFM Segment"})
    chart_rfm.set_x_axis({"num_format": "£#,##0"})
    chart_rfm.set_y_axis({"reverse": True})
    chart_rfm.set_legend({"none": True})
    chart_rfm.set_size({"width": 470, "height": 230})
    ws_rfm.insert_chart("H4", chart_rfm)

    # =========================================================================
    # SHEET 7: Anomaly_Quarantine_Log (Top 500 High-Impact Anomalies & Wash Pairs)
    # =========================================================================
    ws_quar.merge_range("A1:J1", "Quarantined Anomalies, Cancellations & Wash-Order Audit Register", fmt_title)
    ws_quar.merge_range("A2:J2", "Top 500 highest absolute-value anomalies and wash-order reversals isolated for governance", fmt_subtitle)
    ws_quar.set_row(0, 28)
    ws_quar.set_row(1, 20)

    wash_flagged = clean_df[clean_df["Is_Wash_Order_Pair"]].copy()
    wash_flagged["Record_Status"] = "FLAGGED_WASH_ORDER_PAIR"
    wash_flagged["Raw_Description_Trimmed"] = wash_flagged["Canonical_Description"]
    combined_anomalies = pd.concat(
        [
            quarantined_df[
                ["InvoiceNo", "StockCode", "Canonical_Description", "Quantity", "UnitPrice", "Line_Total", "InvoiceDate", "CustomerID", "Country", "Record_Status"]
            ],
            wash_flagged[
                ["InvoiceNo", "StockCode", "Canonical_Description", "Quantity", "UnitPrice", "Line_Total", "InvoiceDate", "CustomerID", "Country", "Record_Status"]
            ],
        ],
        ignore_index=True,
    )
    combined_anomalies["_abs_val"] = combined_anomalies["Line_Total"].abs()
    top_anomalies = combined_anomalies.sort_values("_abs_val", ascending=False).head(500).drop(columns=["_abs_val"]).reset_index(drop=True)

    qlog_headers = [
        "InvoiceNo",
        "StockCode",
        "Canonical_Description",
        "Quantity",
        "UnitPrice",
        "Line_Total",
        "InvoiceDate",
        "CustomerID",
        "Country",
        "Record_Status",
    ]
    for c_idx, h in enumerate(qlog_headers):
        ws_quar.write(3, c_idx, h, fmt_header)
    ws_quar.set_row(3, 24)

    for idx, row in top_anomalies.iterrows():
        r = 4 + idx
        ws_quar.write_string(r, 0, str(row["InvoiceNo"]), fmt_text_center)
        ws_quar.write_string(r, 1, str(row["StockCode"]), fmt_text_center)
        ws_quar.write_string(r, 2, str(row["Canonical_Description"]), fmt_text)
        ws_quar.write_number(r, 3, int(row["Quantity"]), fmt_int)
        ws_quar.write_number(r, 4, float(row["UnitPrice"]), fmt_currency)
        ws_quar.write_number(r, 5, float(row["Line_Total"]), fmt_currency)
        ws_quar.write_string(r, 6, str(row["InvoiceDate"])[:16], fmt_text_center)
        ws_quar.write_string(r, 7, str(row["CustomerID"]), fmt_text_center)
        ws_quar.write_string(r, 8, str(row["Country"]), fmt_text)
        ws_quar.write_string(r, 9, str(row["Record_Status"]), fmt_text)

    ws_quar.add_table(
        3, 0, 3 + len(top_anomalies), 9,
        {
            "name": "AnomalyRegisterTable",
            "style": "Table Style Medium 3",
            "columns": [{"header": h} for h in qlog_headers],
        },
    )
    ws_quar.set_column("A:B", 14)
    ws_quar.set_column("C:C", 36)
    ws_quar.set_column("D:F", 14)
    ws_quar.set_column("G:H", 19)
    ws_quar.set_column("I:I", 18)
    ws_quar.set_column("J:J", 34)
    ws_quar.freeze_panes(4, 0)

    # =========================================================================
    # SHEET 1: Executive_Summary (Cross-sheet KPI formulas + Executive Charts)
    # =========================================================================
    ws_exec.merge_range("A1:H1", "Automated Retail Data Preprocessing & Executive BI Summary", fmt_title)
    ws_exec.merge_range(
        "A2:H2",
        f"Dataset: {audit['dataset_name']} | Date Coverage: {audit['date_start']} to {audit['date_end']} | Python + Excel + Power BI Automation",
        fmt_subtitle,
    )
    ws_exec.set_row(0, 30)
    ws_exec.set_row(1, 20)

    # Executive KPI Cards (Row 4 labels, Row 5 live cross-sheet Excel formulas)
    ws_exec.write("A4", "1. Executive Business & Data Quality KPIs (Formula-Driven)", fmt_section)
    kpi_cards = [
        ("Gross Merchandise Revenue", f"=Monthly_Trend_KPIs!G{m_tot_1based}", fmt_kpi_currency),
        ("Net Adjusted Revenue (Ex-Wash)", f"=Monthly_Trend_KPIs!H{m_tot_1based}", fmt_kpi_currency),
        ("Valid Merchandise Orders", f"=Monthly_Trend_KPIs!C{m_tot_1based}", fmt_kpi_int),
        ("Average Order Value (AOV)", f"=Monthly_Trend_KPIs!K{m_tot_1based}", fmt_kpi_currency),
        ("Clean Records Retained", f"=Data_Quality_Audit!E{audit_end_row + 1}", fmt_kpi_int),
        ("Exact Duplicates Removed", "=Data_Quality_Audit!D8", fmt_kpi_int),
        ("Registered Customers (RFM)", "=Customer_RFM_Segments!B13", fmt_kpi_int),
        ("Class A Revenue Share (%)", "=Product_ABC_Summary!E6", fmt_kpi_pct),
    ]
    for idx, (label, formula, val_fmt) in enumerate(kpi_cards):
        row_offset = 5 if idx < 4 else 8
        col_span_start = (idx % 4) * 2
        c1 = _col_letter(col_span_start)
        c2 = _col_letter(col_span_start + 1)
        ws_exec.merge_range(f"{c1}{row_offset + 1}:{c2}{row_offset + 1}", label, fmt_kpi_label)
        ws_exec.merge_range(f"{c1}{row_offset + 2}:{c2}{row_offset + 2}", formula, val_fmt)
        ws_exec.set_row(row_offset, 18)
        ws_exec.set_row(row_offset + 1, 28)

    # Section 2: Automation Efficiency & Pipeline Benchmark
    ws_exec.write("A12", "2. Automation Efficiency & Pipeline Runtime Benchmark", fmt_section)
    eff_headers = ["Automation Stage", "Scope Processed", "Automated Runtime (s)", "Throughput (Rows/sec)", "Manual Spreadsheet Equivalent", "Efficiency Gain"]
    for c_idx, h in enumerate(eff_headers):
        ws_exec.write(13, c_idx, h, fmt_header)
    ws_exec.set_row(13, 24)

    timings = audit["timings_sec"]
    eff_rows = [
        ("1. Raw Ingestion & Quality Profiling", audit["raw_rows"], timings["ingest_and_profile"], 45.0),
        ("2. Deduplication, Text & SKU Cleaning", audit["raw_rows"], timings["clean_and_deduplicate"], 180.0),
        ("3. Marts, ABC/RFM & Power BI Export", audit["clean_valid_rows"], timings["marts_and_star_schema"], 90.0),
    ]
    for i, (stage_name, rows_proc, auto_sec, est_manual_min) in enumerate(eff_rows):
        r = 14 + i
        r1 = r + 1
        ws_exec.write_string(r, 0, stage_name, fmt_text)
        ws_exec.write_number(r, 1, int(rows_proc), fmt_int)
        ws_exec.write_number(r, 2, float(auto_sec), fmt_decimal)
        ws_exec.write_formula(r, 3, f"=IFERROR(B{r1}/C{r1},0)", fmt_int)
        ws_exec.write_string(r, 4, f"~{est_manual_min:.0f} min (manual audit/formulas)", fmt_text_center)
        ws_exec.write_formula(r, 5, f'=TEXT(ROUND(({est_manual_min}*60)/MAX(C{r1},0.01),0),"#,##0")&"x faster"', fmt_text_center)

    ws_exec.write_string(17, 0, "TOTAL END-TO-END PREPROCESSING", fmt_total_label)
    ws_exec.write_number(17, 1, int(audit["raw_rows"]), fmt_total_int)
    ws_exec.write_formula(17, 2, "=SUM(C15:C17)", fmt_total_decimal)
    ws_exec.write_formula(17, 3, "=IFERROR(B18/C18,0)", fmt_total_int)
    ws_exec.write_string(17, 4, "~315 min (5.25 hrs manual)", fmt_total_label)
    ws_exec.write_formula(17, 5, '=TEXT(ROUND((315*60)/MAX(C18,0.01),0),"#,##0")&"x faster"', fmt_total_label)

    # Embed 2 Executive Charts on Executive_Summary
    exec_chart_1 = wb.add_chart({"type": "line"})
    exec_chart_1.add_series(
        {
            "name": "Gross Revenue (£)",
            "categories": ["Monthly_Trend_KPIs", m_first, 1, m_last, 1],
            "values": ["Monthly_Trend_KPIs", m_first, 6, m_last, 6],
            "line": {"color": "#1D3557", "width": 2.5},
            "marker": {"type": "circle", "size": 5},
        }
    )
    exec_chart_1.add_series(
        {
            "name": "Net Adjusted Revenue (£)",
            "categories": ["Monthly_Trend_KPIs", m_first, 1, m_last, 1],
            "values": ["Monthly_Trend_KPIs", m_first, 7, m_last, 7],
            "line": {"color": "#2A9D8F", "width": 2.2, "dash_type": "dash"},
            "marker": {"type": "diamond", "size": 5},
        }
    )
    exec_chart_1.set_title({"name": "Monthly Revenue Trajectory (Gross vs. Ex-Wash)"})
    exec_chart_1.set_y_axis({"num_format": "£#,##0"})
    exec_chart_1.set_size({"width": 560, "height": 300})
    ws_exec.insert_chart("A20", exec_chart_1)

    exec_chart_2 = wb.add_chart({"type": "bar"})
    exec_chart_2.add_series(
        {
            "name": "Customer Segment Revenue (£)",
            "categories": ["Customer_RFM_Segments", 5, 0, 11, 0],
            "values": ["Customer_RFM_Segments", 5, 3, 11, 3],
            "fill": {"color": "#457B9D"},
        }
    )
    exec_chart_2.set_title({"name": "Revenue by Customer RFM Segment"})
    exec_chart_2.set_x_axis({"num_format": "£#,##0"})
    exec_chart_2.set_y_axis({"reverse": True})
    exec_chart_2.set_legend({"none": True})
    exec_chart_2.set_size({"width": 500, "height": 300})
    ws_exec.insert_chart("E20", exec_chart_2)

    ws_exec.set_column("A:A", 32)
    ws_exec.set_column("B:B", 18)
    ws_exec.set_column("C:D", 20)
    ws_exec.set_column("E:F", 26)
    ws_exec.set_column("G:H", 18)
    ws_exec.freeze_panes(3, 0)

    wb.close()
    elapsed = round(time.perf_counter() - t0, 3)
    return {
        "excel_path": str(out_file),
        "sheets": [
            "Executive_Summary",
            "Data_Quality_Audit",
            "Monthly_Trend_KPIs",
            "Country_Performance",
            "Product_ABC_Summary",
            "Customer_RFM_Segments",
            "Anomaly_Quarantine_Log",
        ],
        "excel_export_sec": elapsed,
        "file_size_kb": round(out_file.stat().st_size / 1024.0, 2),
    }


def export_uploaded_clean_excel(
    clean_df: pd.DataFrame,
    cleaning_summary: dict[str, Any],
    output_path: str | Path,
) -> Path:
    """Export any user-uploaded cleaned table with an automated Data Quality Summary tab."""
    out_file = Path(output_path)
    out_file.parent.mkdir(parents=True, exist_ok=True)
    with pd.ExcelWriter(out_file, engine="xlsxwriter") as writer:
        clean_df.to_excel(writer, sheet_name="Cleaned_Data", index=False)
        audit_df = pd.DataFrame(
            [{"Metric": k.replace("_", " ").title(), "Value": str(v)} for k, v in cleaning_summary.items()]
        )
        audit_df.to_excel(writer, sheet_name="Cleaning_Audit", index=False)
        for name, df in (("Cleaned_Data", clean_df), ("Cleaning_Audit", audit_df)):
            _auto_col_widths(writer.sheets[name], df)
    return out_file

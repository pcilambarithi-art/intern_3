"""Interactive Streamlit Studio for Automated Data Preprocessing, Excel/BI Reporting & Visual Summaries."""

from __future__ import annotations

import io
import json
from pathlib import Path
import tempfile

import pandas as pd
import streamlit as st

from src.excel_reporter import export_uploaded_clean_excel
from src.preprocessing_pipeline import clean_uploaded_dataframe

PROJECT_ROOT = Path(__file__).resolve().parent
DATASET_DIR = PROJECT_ROOT / "dataset"
REPORTS_DIR = PROJECT_ROOT / "reports"
VIS_DIR = PROJECT_ROOT / "visualizations"
POWERBI_DIR = PROJECT_ROOT / "powerbi"

st.set_page_config(
    page_title="Retail Data Automation & BI Studio",
    page_icon="🧹",
    layout="wide",
)


@st.cache_data
def load_dashboard_artifacts() -> dict:
    with open(DATASET_DIR / "cleaning_audit_summary.json", encoding="utf-8") as f:
        audit = json.load(f)
    return {
        "audit": audit,
        "audit_steps": pd.read_csv(DATASET_DIR / "cleaning_audit_steps.csv"),
        "monthly": pd.read_csv(DATASET_DIR / "monthly_kpi_summary.csv"),
        "country": pd.read_csv(DATASET_DIR / "country_performance_summary.csv"),
        "product_abc": pd.read_csv(DATASET_DIR / "product_abc_summary.csv"),
        "rfm": pd.read_csv(DATASET_DIR / "customer_rfm_segments.csv"),
        "quarantine_sample": pd.read_csv(DATASET_DIR / "quarantined_anomalies.csv", nrows=1000),
        "daily_fact": pd.read_csv(POWERBI_DIR / "fact_daily_sales_agg.csv"),
    }


def _demo_dirty_dataframe() -> pd.DataFrame:
    """Create a compact sample messy table demonstrating all automated cleaning features."""
    return pd.DataFrame(
        [
            {"Order_ID": "ORD-1001", "Order_Date": "2024-01-05", "Region": "  north america ", "Item": "  Coffee  Maker ", "Quantity": "2", "Unit_Price": "$45.00", "Total_Spent": "$90.00", "Payment": "Credit Card"},
            {"Order_ID": "ORD-1001", "Order_Date": "2024-01-05", "Region": "  north america ", "Item": "  Coffee  Maker ", "Quantity": "2", "Unit_Price": "$45.00", "Total_Spent": "$90.00", "Payment": "Credit Card"},
            {"Order_ID": "ORD-1002", "Order_Date": "01/08/2024", "Region": "EUROPE", "Item": "Wireless   Mouse", "Quantity": "UNKNOWN", "Unit_Price": "£25.50", "Total_Spent": "ERROR", "Payment": ""},
            {"Order_ID": "ORD-1003", "Order_Date": "2024/01/12", "Region": "Asia-Pacific", "Item": "USB-C Hub", "Quantity": "3", "Unit_Price": "$30.00", "Total_Spent": "$90.00", "Payment": "N/A"},
            {"Order_ID": "ORD-1004", "Order_Date": "Jan 15, 2024", "Region": "UNKNOWN", "Item": "Desk Lamp", "Quantity": "1", "Unit_Price": "ERROR", "Total_Spent": "$38.00", "Payment": "Digital Wallet"},
            {"Order_ID": "ORD-1005", "Order_Date": "2024-01-19", "Region": "Europe  ", "Item": "   laptop stand", "Quantity": "4", "Unit_Price": "$42.50", "Total_Spent": "$170.00", "Payment": "Cash"},
        ]
    )


data = load_dashboard_artifacts()
audit = data["audit"]

st.title("🧹 Automated Data Preprocessing, Excel/BI Reporting & Visual Studio")
st.caption(
    f"Source: {audit['dataset_name']} | Automated Cleaning, Deduplication, Quarantine Governance, "
    "Formula-Driven Excel Reporting & Power BI Star-Schema Warehouse"
)

k1, k2, k3, k4 = st.columns(4)
k1.metric(
    label="Gross Merchandise Revenue",
    value=f"£{audit['gross_merchandise_revenue_gbp']:,.2f}",
    delta=f"Net Ex-Wash: £{audit['net_adjusted_revenue_gbp']:,.2f}",
)
k2.metric(
    label="Clean Valid Records",
    value=f"{audit['clean_valid_rows']:,}",
    delta=f"{audit['clean_retention_pct']:.2f}% of {audit['raw_rows']:,} raw rows",
)
k3.metric(
    label="Duplicates & Anomalies Handled",
    value=f"{audit['exact_duplicates_removed'] + audit['quarantined_total_rows']:,}",
    delta=f"{audit['exact_duplicates_removed']:,} exact dups | {audit['quarantined_total_rows']:,} quarantined",
)
k4.metric(
    label="Attribute Completeness",
    value=f"{audit['clean_completeness_pct']:.2f}%",
    delta=f"+{audit['clean_completeness_pct'] - audit['raw_completeness_pct']:.2f}% vs {audit['raw_completeness_pct']:.2f}% raw",
)

tab_exec, tab_audit, tab_exports, tab_cleaner = st.tabs(
    [
        "📊 Executive Visual Summaries",
        "🧹 Data Quality Audit & Quarantine",
        "📥 Automated Excel & Power BI Exports",
        "⚡ Live CSV / Excel Auto-Cleaner",
    ]
)

with tab_exec:
    st.subheader("Interactive Market & Category Exploration")
    daily_fact = data["daily_fact"]
    f1, f2 = st.columns(2)
    with f1:
        selected_regions = st.multiselect(
            "Filter by Market Region",
            options=sorted(daily_fact["Market_Region"].unique()),
            default=sorted(daily_fact["Market_Region"].unique()),
        )
    with f2:
        selected_categories = st.multiselect(
            "Filter by Product Category",
            options=sorted(daily_fact["Product_Category"].unique()),
            default=sorted(daily_fact["Product_Category"].unique()),
        )

    filtered = daily_fact[
        daily_fact["Market_Region"].isin(selected_regions)
        & daily_fact["Product_Category"].isin(selected_categories)
    ]
    m1, m2, m3 = st.columns(3)
    m1.metric("Filtered Revenue", f"£{filtered['Total_Revenue'].sum():,.2f}")
    m2.metric("Filtered Line Items", f"{int(filtered['Line_Items'].sum()):,}")
    m3.metric("Filtered Units Sold", f"{int(filtered['Total_Units'].sum()):,}")

    st.divider()
    st.subheader("Automated Visual Summary Gallery")
    vis_pairs = [
        ("03_monthly_revenue_orders_trend.png", "Monthly Revenue, Orders & Cancellation Trajectory"),
        ("04_country_performance_and_returns.png", "Top International Markets & Return Rate Diagnostics"),
        ("05_product_abc_pareto_analysis.png", "Product ABC Pareto Concentration & Top SKUs"),
        ("06_customer_rfm_segmentation.png", "Registered Customer RFM Segments & Guest Checkout Split"),
        ("07_weekday_hour_sales_heatmap.png", "Operational Weekday × Hour Sales Heatmap"),
    ]
    for fname, title in vis_pairs:
        img_path = VIS_DIR / fname
        if img_path.exists():
            st.markdown(f"**{title}**")
            st.image(str(img_path), width="stretch")

with tab_audit:
    st.subheader("Step-by-Step Preprocessing & Quarantine Audit")
    st.dataframe(data["audit_steps"], width="stretch", hide_index=True)

    c_left, c_right = st.columns(2)
    with c_left:
        st.markdown("**Quarantine Isolation Breakdown**")
        q_df = pd.DataFrame(
            [
                {"Record_Status": k, "Quarantined_Rows": v}
                for k, v in audit["quarantine_breakdown"].items()
            ]
        ).sort_values("Quarantined_Rows", ascending=False)
        st.dataframe(q_df, width="stretch", hide_index=True)
    with c_right:
        st.markdown("**Key Standardization & Imputation Counters**")
        std_df = pd.DataFrame(
            [
                {"Issue Category": "Leading/trailing whitespace in Description", "Records": audit["raw_whitespace_descriptions"]},
                {"Issue Category": "Multiple internal spaces in Description", "Records": audit["raw_multispace_descriptions"]},
                {"Issue Category": "StockCode case variants (85123a -> 85123A)", "Records": audit["raw_stockcode_case_variants"]},
                {"Issue Category": "Missing Descriptions recovered via SKU lookup", "Records": audit["missing_description_recovered_via_sku"]},
                {"Issue Category": "Guest CustomerIDs preserved as surrogate key", "Records": audit["raw_missing_customer_id"]},
                {"Issue Category": "Country aliases standardized (EIRE/RSA/USA)", "Records": audit["raw_country_variants_standardized"]},
                {"Issue Category": "Reversed bulk wash-order pairs flagged", "Records": audit["wash_order_pairs_flagged"]},
            ]
        )
        st.dataframe(std_df, width="stretch", hide_index=True)

    st.markdown("**Sample Quarantined Anomaly Records**")
    q_sample = data["quarantine_sample"]
    status_filter = st.selectbox(
        "Filter Quarantine Category",
        options=["All"] + sorted(q_sample["Record_Status"].unique().tolist()),
    )
    q_view = q_sample if status_filter == "All" else q_sample[q_sample["Record_Status"] == status_filter]
    st.dataframe(q_view.head(100), width="stretch", hide_index=True)

    for fname in (
        "01_data_quality_before_after_audit.png",
        "02_automation_efficiency_benchmark.png",
        "08_outlier_and_anomaly_diagnostics.png",
    ):
        img_path = VIS_DIR / fname
        if img_path.exists():
            st.image(str(img_path), width="stretch")

with tab_exports:
    st.subheader("Download Automated Excel, Markdown & HTML Deliverables")
    excel_file = REPORTS_DIR / "Retail_Automation_Executive_Report.xlsx"
    md_file = REPORTS_DIR / "Executive_Summary_Report.md"
    html_file = REPORTS_DIR / "Data_Quality_Audit_Report.html"

    d1, d2, d3 = st.columns(3)
    with d1:
        if excel_file.exists():
            st.download_button(
                "📊 Download 7-Sheet Excel Workbook (.xlsx)",
                data=excel_file.read_bytes(),
                file_name=excel_file.name,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
            )
    with d2:
        if md_file.exists():
            st.download_button(
                "📝 Download Markdown Report (.md)",
                data=md_file.read_bytes(),
                file_name=md_file.name,
                mime="text/markdown",
            )
    with d3:
        if html_file.exists():
            st.download_button(
                "🌐 Download HTML Visual Report (.html)",
                data=html_file.read_bytes(),
                file_name=html_file.name,
                mime="text/html",
            )

    st.divider()
    st.subheader("Power BI Star-Schema Model Inventory")
    star_counts = audit["star_schema_counts"]
    st.dataframe(
        pd.DataFrame(
            [
                {"Star-Schema Table": k.replace("_rows", ""), "Row Count": v}
                for k, v in star_counts.items()
            ]
        ),
        width="stretch",
        hide_index=True,
    )
    with st.expander("View Power Query (M) Automation Script & DAX Measures"):
        pq_path = POWERBI_DIR / "power_query_transform.pq"
        dax_path = POWERBI_DIR / "measures.dax"
        if pq_path.exists():
            st.markdown("**`powerbi/power_query_transform.pq`**")
            st.code(pq_path.read_text(encoding="utf-8"), language="powerquery")
        if dax_path.exists():
            st.markdown("**`powerbi/measures.dax`**")
            st.code(dax_path.read_text(encoding="utf-8"), language="dax")

with tab_cleaner:
    st.subheader("Live CSV / Excel Auto-Cleaner")
    st.write(
        "Upload any messy CSV or Excel file — or test with the built-in messy sample dataset — to automatically "
        "deduplicate rows, trim whitespace, normalize `'UNKNOWN'`/`'ERROR'`/`'N/A'` tokens, coerce currency strings, "
        "impute missing values, and export both a clean CSV and formatted Excel report."
    )

    uploaded = st.file_uploader("Upload Messy CSV or Excel File", type=["csv", "xlsx", "xls"])
    use_demo = st.checkbox("Use Built-In Messy Retail Demo Table", value=uploaded is None)

    opt1, opt2, opt3, opt4 = st.columns(4)
    with opt1:
        opt_dups = st.checkbox("Remove Exact Duplicates", value=True)
    with opt2:
        opt_ws = st.checkbox("Trim & Collapse Whitespace", value=True)
    with opt3:
        opt_num = st.selectbox("Numeric Imputation", options=["median", "mean", "zero"], index=0)
    with opt4:
        opt_case = st.selectbox("Text Case Standardization", options=["none", "title", "upper", "lower"], index=1)

    source_df: pd.DataFrame | None = None
    if uploaded is not None:
        if uploaded.name.lower().endswith(".csv"):
            source_df = pd.read_csv(uploaded, dtype=str, keep_default_na=False)
        else:
            source_df = pd.read_excel(uploaded, dtype=str, keep_default_na=False)
    elif use_demo:
        source_df = _demo_dirty_dataframe()

    if source_df is not None:
        st.markdown("**Raw Input Preview**")
        st.dataframe(source_df.head(50), width="stretch", hide_index=True)

        if st.button("Run Automated Cleaning & Audit", type="primary"):
            cleaned_out, clean_summary = clean_uploaded_dataframe(
                source_df,
                drop_duplicates=opt_dups,
                trim_whitespace=opt_ws,
                numeric_impute_strategy=opt_num,
                categorical_fill_value="__MODE__",
                standardize_case=opt_case,
            )
            st.success(
                f"Cleaned **{clean_summary['initial_rows']:,} → {clean_summary['final_rows']:,} rows** "
                f"in `{clean_summary['runtime_sec']:.4f}s` | "
                f"Duplicates removed: `{clean_summary['duplicates_removed']}` | "
                f"Missing tokens normalized: `{clean_summary['missing_tokens_normalized']}` | "
                f"Cells imputed: `{clean_summary['imputed_numeric_cells'] + clean_summary['imputed_categorical_cells']}`"
            )
            st.markdown("**Cleaned Output Preview**")
            st.dataframe(cleaned_out.head(50), width="stretch", hide_index=True)

            dl1, dl2 = st.columns(2)
            with dl1:
                st.download_button(
                    "Download Cleaned CSV",
                    data=cleaned_out.to_csv(index=False).encode("utf-8"),
                    file_name="cleaned_output.csv",
                    mime="text/csv",
                )
            with dl2:
                with tempfile.TemporaryDirectory() as tmpdir:
                    tmp_xlsx = Path(tmpdir) / "cleaned_report.xlsx"
                    export_uploaded_clean_excel(cleaned_out, clean_summary, tmp_xlsx)
                    xlsx_bytes = tmp_xlsx.read_bytes()
                st.download_button(
                    "Download Cleaned Excel Workbook (.xlsx)",
                    data=xlsx_bytes,
                    file_name="cleaned_report.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )

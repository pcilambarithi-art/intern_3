"""Automated verification tests for data preprocessing, Star-Schema integrity, Excel formulas, reports, and Streamlit UI."""

from __future__ import annotations

import json
from pathlib import Path
import sys

import numpy as np
import openpyxl
import pandas as pd
from streamlit.testing.v1 import AppTest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
if str(PROJECT_ROOT) not in sys.path:
    sys.path.insert(0, str(PROJECT_ROOT))

from src.preprocessing_pipeline import clean_uploaded_dataframe


def test_cleaning_audit_and_completeness() -> None:
    dataset_dir = PROJECT_ROOT / "dataset"
    with open(dataset_dir / "cleaning_audit_summary.json", encoding="utf-8") as f:
        audit = json.load(f)

    assert audit["raw_rows"] == 541909
    assert audit["exact_duplicates_removed"] == 5268
    assert audit["deduplicated_rows"] == 536641
    assert audit["clean_valid_rows"] + audit["quarantined_total_rows"] == audit["deduplicated_rows"]
    assert audit["clean_completeness_pct"] == 100.0

    clean_df = pd.read_parquet(dataset_dir / "cleaned_retail_transactions.parquet")
    assert len(clean_df) == audit["clean_valid_rows"]
    assert int(clean_df["Quantity"].min()) > 0
    assert float(clean_df["UnitPrice"].min()) > 0
    assert (~clean_df["InvoiceNo"].str.startswith(("C", "A"))).all()
    assert (clean_df["StockCode"] == clean_df["StockCode"].str.upper()).all()
    assert not clean_df["Country"].isin(["EIRE", "RSA", "USA"]).any()

    expected_total = np.round(clean_df["Quantity"] * clean_df["UnitPrice"], 2)
    assert np.allclose(clean_df["Line_Total"], expected_total, atol=1e-6)
    assert abs(float(clean_df["Line_Total"].sum()) - audit["gross_merchandise_revenue_gbp"]) < 0.05
    assert int(clean_df["Is_Wash_Order_Pair"].sum()) == audit["wash_order_pairs_flagged"]
    print("[PASS] Verified raw-to-clean row conservation, arithmetic consistency, standardization & wash-order flags.")


def test_powerbi_star_schema_integrity() -> None:
    pbi = PROJECT_ROOT / "powerbi"
    fact = pd.read_parquet(pbi / "fact_sales.parquet")
    dim_date = pd.read_csv(pbi / "dim_date.csv")
    dim_prod = pd.read_csv(pbi / "dim_product.csv", dtype={"StockCode": str})
    dim_cust = pd.read_csv(pbi / "dim_customer.csv", dtype={"CustomerID": str})
    dim_geo = pd.read_csv(pbi / "dim_geography.csv")

    assert set(fact["DateKey"]).issubset(set(dim_date["DateKey"]))
    assert set(fact["StockCode"]).issubset(set(dim_prod["StockCode"]))
    assert set(fact["CustomerID"]).issubset(set(dim_cust["CustomerID"]))
    assert set(fact["GeographyKey"]).issubset(set(dim_geo["GeographyKey"]))
    assert "GUEST_UNREGISTERED" in set(dim_cust["CustomerID"])
    assert (pbi / "power_query_transform.pq").exists()
    assert (pbi / "measures.dax").exists()
    print("[PASS] Verified 100% Star-Schema referential integrity across fact_sales and all 4 dimensions.")


def test_excel_workbook_structure_and_formulas() -> None:
    xlsx_path = PROJECT_ROOT / "reports" / "Retail_Automation_Executive_Report.xlsx"
    assert xlsx_path.exists() and xlsx_path.stat().st_size > 50_000

    wb = openpyxl.load_workbook(xlsx_path, data_only=False)
    expected_sheets = [
        "Executive_Summary",
        "Data_Quality_Audit",
        "Monthly_Trend_KPIs",
        "Country_Performance",
        "Product_ABC_Summary",
        "Customer_RFM_Segments",
        "Anomaly_Quarantine_Log",
    ]
    assert wb.sheetnames == expected_sheets

    ws_exec = wb["Executive_Summary"]
    assert str(ws_exec["A7"].value).startswith("=Monthly_Trend_KPIs!")
    assert str(ws_exec["C7"].value).startswith("=Monthly_Trend_KPIs!")
    assert str(ws_exec["C18"].value) == "=SUM(C15:C17)"
    assert len(ws_exec._charts) == 2

    ws_monthly = wb["Monthly_Trend_KPIs"]
    assert str(ws_monthly["K5"].value).startswith("=IFERROR(")
    assert str(ws_monthly["G18"].value).startswith("=SUM(")
    assert len(ws_monthly._charts) == 1

    ws_abc = wb["Product_ABC_Summary"]
    assert str(ws_abc["B6"].value).startswith("=COUNTIF(")
    assert str(ws_abc["D6"].value).startswith("=SUMIF(")

    ws_rfm = wb["Customer_RFM_Segments"]
    assert str(ws_rfm["B6"].value).startswith("=COUNTIF(")
    assert str(ws_rfm["D6"].value).startswith("=SUMIF(")
    wb.close()
    print("[PASS] Verified 7-sheet Excel workbook structure, live formulas, and embedded native charts.")


def test_reports_and_visuals_exist() -> None:
    reports_dir = PROJECT_ROOT / "reports"
    vis_dir = PROJECT_ROOT / "visualizations"

    md_path = reports_dir / "Executive_Summary_Report.md"
    html_path = reports_dir / "Data_Quality_Audit_Report.html"
    assert md_path.exists() and md_path.stat().st_size > 2000
    assert html_path.exists() and html_path.stat().st_size > 2000

    charts = sorted(vis_dir.glob("*.png"))
    assert len(charts) == 8, f"Expected 8 PNG visualizations, found {len(charts)}"
    for c in charts:
        assert c.stat().st_size > 20_000, f"Chart {c.name} unexpectedly small"
    print("[PASS] Verified Markdown/HTML automated reports and all 8 high-resolution visual summary PNGs.")


def test_generic_uploaded_cleaner() -> None:
    dirty = pd.DataFrame(
        [
            {"ID": "1", "Date": "2024-01-05", "City": "  london ", "Amount": "$100.00", "Note": "OK"},
            {"ID": "1", "Date": "2024-01-05", "City": "  london ", "Amount": "$100.00", "Note": "OK"},
            {"ID": "2", "Date": "01/06/2024", "City": "UNKNOWN", "Amount": "ERROR", "Note": ""},
            {"ID": "3", "Date": "2024/01/07", "City": "Paris", "Amount": "£200.50", "Note": "Paid"},
        ]
    )
    cleaned, summary = clean_uploaded_dataframe(dirty, standardize_case="title")
    assert summary["duplicates_removed"] == 1
    assert summary["final_rows"] == 3
    assert summary["remaining_missing_cells"] == 0
    assert pd.api.types.is_numeric_dtype(cleaned["Amount"])
    assert pd.api.types.is_datetime64_any_dtype(cleaned["Date"])
    print("[PASS] Verified generic uploaded CSV/Excel cleaner deduplication, currency coercion, and imputation.")


def test_streamlit_app_renders_and_cleans() -> None:
    at = AppTest.from_file(str(PROJECT_ROOT / "app.py"), default_timeout=45)
    at.run()
    assert not at.exception, f"Streamlit raised exception: {at.exception}"
    assert len(at.title) >= 1 and "Automated Data Preprocessing" in at.title[0].value
    assert len(at.metric) >= 4

    at.button[0].click().run()
    assert not at.exception, f"Streamlit raised exception on auto-clean click: {at.exception}"
    assert len(at.success) == 1
    assert "Cleaned" in at.success[0].value
    print("[PASS] Verified Streamlit studio rendering and live demo auto-cleaning workflow with 0 exceptions.")


if __name__ == "__main__":
    test_cleaning_audit_and_completeness()
    test_powerbi_star_schema_integrity()
    test_excel_workbook_structure_and_formulas()
    test_reports_and_visuals_exist()
    test_generic_uploaded_cleaner()
    test_streamlit_app_renders_and_cleans()
    print("\nAll verification checks passed!")

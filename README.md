# Automated Data Preprocessing, Excel/BI Reporting & Visual Summaries

An end-to-end **Data Cleaning, Automation & Executive Reporting** system built on **541,909 real-world UK & international e-commerce transactions (`2010-12-01` to `2011-12-09`)** from the **UCI Online Retail** dataset.

The project demonstrates automated handling of **missing values, exact duplicates, whitespace/case inconsistencies, non-SKU administrative codes, cancellations, and wash-order anomalies**, coupled with a **7-sheet formula-driven Excel workbook (`XlsxWriter`)**, a **Power BI Star-Schema warehouse (`Parquet` + `CSV` + `Power Query M` + `DAX`)**, **8 high-resolution visual summaries**, **automated Markdown/HTML executive reports**, an executed **Jupyter Notebook**, automated tests (including live Excel COM formula checks), and an interactive **Streamlit** data-cleaning studio.

---

## Key Results Summary

### Data Quality & Automation Efficiency Audit (`541,909` Raw Records)

| Audit Metric | Raw Baseline | Cleaned Output | Automated Action / Outcome |
| :--- | :---: | :---: | :--- |
| **Total Records** | `541,909` | **`522,537` valid** (`96.43%`) | `5,268` exact duplicates dropped; `14,104` anomalies quarantined |
| **Attribute Completeness** | `96.85%` | **`100.00%`** | `1,344 / 1,454` missing descriptions recovered via `StockCode` lookup |
| **Missing `CustomerID`** | `135,080` (`24.9%`) | **`0` nulls** (`GUEST_UNREGISTERED`) | Preserved **£1,509,991.68 (`14.74%`)** of legitimate guest checkout sales |
| **Text & SKU Consistency** | `113,452` whitespace / `1,977` code case | **`0` inconsistencies** | Trimmed/collapsed spaces; uppercased `StockCode`s; unified `9,753` SKU variants |
| **Country Standardization** | `8,545` aliases (`EIRE`, `RSA`, `USA`) | **`38` clean markets** | Standardized country names & mapped `8` macro `Market_Region` groups |
| **End-to-End Runtime** | ~`315 min` manual est. | **`32.77 sec`** (`22,865` rows/sec) | Reproducible single-command pipeline (~**577x faster** than manual prep) |

### Business Performance Highlights

- **Merchandise Revenue:** **£10,247,219.32** gross across **`19,773` valid orders**, **`3,798` clean SKUs**, and **`4,334` registered customers** (`AOV = £518.24`); **£9,902,088.27** net adjusted after isolating **`279` bulk wash-order rows (`£345,131.05`)** reversed by matching credit notes (`581483/C581484` & `541431/C541433`).
- **Peak Seasonality & Geography:** Monthly sales peaked in **November 2011 (`£1,452,115.98`, `2,751` orders)**; the **United Kingdom (`85.14%`)**, **Netherlands (`£283,889.34`, `AOV = £3,052.57`)**, **Ireland (`£270,850.86`)**, **Germany (`£205,381.15`)**, and **France (`£184,493.00`)** led market revenue.
- **Product ABC Pareto Concentration:** **`815` Class A SKUs (`21.5%` of catalog)** generate **£8,196,905.39 (`79.99%` of revenue)**, led by `22423 — REGENCY CAKESTAND 3 TIER` (`£174,156.54`).
- **Customer RFM Segmentation:** **`943` Champions (`21.8%` of registered customers)** drive **£5,659,828.52 (`£6,001.94` avg spend)**, while **`734` At Risk (`£1,030,125.11`)** represent the primary retention priority.

### Visual Highlights

| Data Quality Audit & Record Funnel | Product ABC Pareto & Top SKUs |
| :---: | :---: |
| ![Data Quality Audit](visualizations/01_data_quality_before_after_audit.png) | ![Product ABC Pareto](visualizations/05_product_abc_pareto_analysis.png) |

---

## Project Structure

```text
intern_3/
├── dataset/
│   ├── online_retail_raw.csv                  # Raw UCI Online Retail dataset (541,909 rows)
│   ├── cleaned_retail_transactions.parquet    # Clean typed valid merchandise warehouse (522,537 rows)
│   ├── quarantined_anomalies.csv              # Isolated cancellations, fee codes, price & debt anomalies (14,104 rows)
│   ├── cleaning_audit_steps.csv               # 10-step preprocessing & quarantine funnel table
│   ├── cleaning_audit_summary.json            # Full data-quality counters & stage runtime metrics
│   ├── monthly_kpi_summary.csv                # Monthly revenue, orders, AOV, MoM growth & cancellation rate
│   ├── country_performance_summary.csv        # 38 standardized markets with revenue share & return rate
│   ├── product_abc_summary.csv                # 3,798 SKUs with Pareto ABC tiers (80/15/5%)
│   ├── customer_rfm_segments.csv              # 4,334 registered customers scored across R/F/M quintiles
│   └── weekday_hour_summary.csv               # Day-of-week x Hour-of-day operational matrix
├── powerbi/
│   ├── fact_sales.parquet                     # Star-schema fact table (522,537 rows)
│   ├── fact_daily_sales_agg.csv               # Lightweight daily x country x category CSV fact table
│   ├── dim_date.csv                           # Calendar dimension (305 days)
│   ├── dim_product.csv                        # Canonical SKU & ABC dimension (3,798 rows)
│   ├── dim_customer.csv                       # Registered RFM + GUEST_UNREGISTERED dimension (4,335 rows)
│   ├── dim_geography.csv                      # Standardized Country & Market Region dimension (38 rows)
│   ├── power_query_transform.pq               # Power Query (M) cleaning script for Excel / Power BI
│   ├── measures.dax                           # DAX KPI & time-intelligence measure library
│   └── PowerBI_Data_Model_Guide.md            # Star-schema relationship & setup documentation
├── reports/
│   ├── Retail_Automation_Executive_Report.xlsx # 7-sheet formula-driven Excel workbook with charts & tables
│   ├── Executive_Summary_Report.md            # Automated Markdown executive audit & KPI report
│   └── Data_Quality_Audit_Report.html         # Automated HTML visual report
├── visualizations/                            # 8 high-resolution PNG charts (180 DPI)
├── notebooks/
│   └── automated_data_preprocessing_and_reporting.ipynb # Executed end-to-end Jupyter notebook
├── src/
│   ├── __init__.py
│   ├── preprocessing_pipeline.py              # Vectorized cleaning, audit, RFM/ABC, Star-Schema & generic CSV cleaner
│   ├── excel_reporter.py                      # 7-sheet XlsxWriter formula workbook & uploaded-table exporter
│   ├── visualizations.py                      # 8 publication-grade visual summary generators
│   └── report_builder.py                      # Automated Markdown & HTML executive report generator
├── tests/
│   └── test_pipeline.py                       # Data integrity, Star-Schema, Excel formula & Streamlit AppTest suite
├── app.py                                     # Interactive Streamlit BI & Live CSV/Excel Auto-Cleaner Studio
├── run_pipeline.py                            # Single-command end-to-end automation entrypoint
├── requirements.txt
└── README.md
```

---

## Setup & How to Run Locally (Windows PowerShell)

1. **Create and activate a virtual environment:**
   ```powershell
   python -m venv .venv
   .\.venv\Scripts\Activate.ps1
   pip install -r requirements.txt
   ```

2. **Re-run the full automated preprocessing, Excel workbook, Power BI Star-Schema, and visual report pipeline:**
   ```powershell
   python run_pipeline.py
   ```

3. **Run automated verification tests (audit invariants, Star-Schema foreign keys, Excel formulas, reports & Streamlit AppTest):**
   ```powershell
   python tests\test_pipeline.py
   ```

4. **Launch the interactive Streamlit Data Automation & BI Studio (includes a live CSV/Excel Auto-Cleaner):**
   ```powershell
   streamlit run app.py
   ```
   Open `http://localhost:8501` in your browser.

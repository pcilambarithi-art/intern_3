# Automated Data Preprocessing, Cleaning & BI Executive Report

**Generated:** `2026-12-27 11:03:46`  
**Dataset:** UCI Online Retail Transactions (2010-12-01 to 2011-12-09)  
**Coverage:** `2010-12-01` to `2011-12-09`  
**Automation Stack:** Python (Pandas, PyArrow, XlsxWriter, Matplotlib/Seaborn, Streamlit) + Excel + Power BI Star-Schema

---

## 1. Executive Summary

This automated pipeline ingests **`541,909`** raw retail transaction rows, resolves missing values, deduplicates records, normalizes inconsistent codes/text/countries, isolates operational anomalies into a governance quarantine log, and builds a **7-sheet formula-driven Excel executive workbook**, **Power BI Star-Schema warehouse**, **8 publication-grade visual summaries**, and **automated Markdown/HTML executive reports** in **`32.77` seconds**.

### Core Audited KPIs

| Metric | Value | Business & Technical Significance |
| :--- | :---: | :--- |
| **Raw Records Ingested** | `541,909` | `8` columns (`InvoiceNo`, `StockCode`, `Description`, `Quantity`, `InvoiceDate`, `UnitPrice`, `CustomerID`, `Country`) |
| **Exact Duplicates Removed** | `5,268` | Eliminates double-counted ERP/POS batch writes (`536,641` unique rows remaining) |
| **Clean Valid Merchandise Rows** | `522,537` (`96.43%`) | Strict positive merchandise sales across `19,773` orders and `3,798` SKUs |
| **Quarantined Anomaly Rows** | `14,104` | Cancellations (`C`), zero/negative price write-offs, bad-debt (`A`), and non-SKU fees (`POST`, `M`, `DOT`, etc.) |
| **Attribute Completeness** | `96.85%` → **`100.00%`** | `1,344 / 1,454` missing descriptions recovered via SKU lookup; `135,080` guest rows preserved cleanly |
| **Gross Merchandise Revenue** | **£10,247,219.32** | Includes `£1,509,991.68` (`14.74%`) from guest/unregistered checkouts |
| **Net Adjusted Revenue (Ex-Wash)** | **£9,902,088.27** | Excludes `279` bulk wash-order rows (`£345,131.05`) offset by credit notes |
| **End-to-End Automation Runtime** | **`32.77 sec`** | Processes **`22,865` rows/sec** (~**577x faster** than ~5.25 hrs of manual spreadsheet prep) |

---

## 2. Data Quality Preprocessing & Quarantine Funnel

| Step | Stage | Automated Action | Records Affected | Remaining Pool | Status |
| :---: | :--- | :--- | :---: | :---: | :--- |
| 1 | Raw Ingestion | Load raw CSV with strict string typing | 541,909 | 541,909 | Baseline |
| 2 | Exact Deduplication | Drop exact duplicate line-item records | 5,268 | 536,641 | Removed Duplicates |
| 3 | Text & Code Standardization | Trim/collapse whitespace & uppercase StockCodes/Descriptions | 115,429 | 536,641 | Standardized |
| 4 | Missing Value Handling | Recover Description via StockCode lookup; label guest CustomerIDs | 136,424 | 536,641 | Imputed / Surrogate Key |
| 5 | Geography Normalization | Standardize EIRE/RSA/USA & assign 8 Market Regions | 8,545 | 536,641 | Enriched |
| 6 | Accounting Quarantine | Isolate InvoiceNo starting with 'A' (bad-debt adjustments) | 3 | 536,638 | Quarantined |
| 7 | Cancellation Quarantine | Isolate 'C' credit notes & non-positive Quantity rows | 10,587 | 526,051 | Quarantined |
| 8 | Price Anomaly Quarantine | Isolate zero/negative UnitPrice warehouse write-offs | 1,174 | 524,877 | Quarantined |
| 9 | Non-SKU Fee Isolation | Isolate Postage, Manual, Discount, Bank Charges, Vouchers | 2,340 | 522,537 | Quarantined |
| 10 | Wash-Order & Outlier Audit | Flag reversed bulk wash pairs & IQR > £38.40 lines | 41,399 | 522,537 | Flagged (Retained) |

### Key Data Quality Findings

1. **Preserving Missing `CustomerID` Avoids Silent £1.51M Revenue Loss:** Dropping rows with missing `CustomerID` (`135,080` rows, `24.9%` of raw data) is a common preprocessing mistake that would erase **£1,509,991.68 (`14.74%`)** of legitimate revenue. Assigning a surrogate key (`GUEST_UNREGISTERED`) preserves top-line accuracy while isolating registered customer RFM analytics (`4,334` known IDs).
2. **SKU Lookup Recovers `92.4%` of Missing Descriptions:** Out of `1,454` blank `Description` rows, `1,344` were deterministically recovered from canonical `StockCode` mappings; the remaining `110` zero-priced stock checks were tagged `UNMAPPED_STOCK_ITEM` and quarantined.
3. **Text & Code Standardization Eliminates Reporting Fragmentation:** Normalized `113,452` leading/trailing whitespace records, `22,290` multi-space strings, `1,977` lowercase `StockCode` variants (`85123a` → `85123A`), `9,753` inconsistent SKU description variants, and `8,545` country aliases (`EIRE` → `Ireland`, `RSA` → `South Africa`, `USA` → `United States`).
4. **Wash-Order Detection Protects Executive Revenue Reporting:** Two massive bulk orders (`Invoice 581483` for `£168,469.60` in Dec 2011 and `Invoice 541431` for `£77,183.60` in Jan 2011) were immediately reversed via credit notes (`C581484` & `C541433`). Our pipeline automatically detects and flags `279` bulk wash-order rows (`£345,131.05`) so both Gross and Net Adjusted KPIs remain transparent.

---

## 3. Business Performance Summaries

### 3.1 Monthly Revenue & Cancellation Trend (`Dec 2010 – Dec 2011`)

- **Peak Revenue Month:** **Nov 2011** (`£1,452,115.98` across `2,751` valid orders).
- *Note: Dec 2011 covers partial telemetry through `2011-12-09`.*

| Month | Valid Orders | Active Customers | Gross Revenue | Net Adjusted (Ex-Wash) | Avg Order Value | Cancellation Rate |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: |
| Dec 2010 | 1,550 | 884 | £775,638.36 | £772,852.00 | £500.41 | 17.38% |
| Jan 2011 | 1,081 | 739 | £670,380.24 | £569,961.20 | £620.15 | 19.39% |
| Feb 2011 | 1,093 | 757 | £507,799.87 | £505,592.23 | £464.59 | 16.69% |
| Mar 2011 | 1,440 | 973 | £689,833.51 | £685,147.81 | £479.05 | 18.09% |
| Apr 2011 | 1,235 | 853 | £515,377.99 | £511,976.01 | £417.31 | 16.27% |
| May 2011 | 1,668 | 1,054 | £739,953.00 | £737,390.00 | £443.62 | 15.84% |
| Jun 2011 | 1,525 | 990 | £737,558.98 | £732,951.91 | £483.65 | 17.75% |
| Jul 2011 | 1,452 | 946 | £688,219.34 | £683,977.22 | £473.98 | 15.68% |
| Aug 2011 | 1,339 | 933 | £724,216.50 | £715,485.94 | £540.86 | 17.19% |
| Sep 2011 | 1,818 | 1,259 | £1,028,320.38 | £1,021,187.12 | £565.63 | 15.48% |
| Oct 2011 | 2,005 | 1,361 | £1,103,314.25 | £1,075,293.05 | £550.28 | 15.29% |
| Nov 2011 | 2,751 | 1,660 | £1,452,115.98 | £1,444,294.46 | £527.85 | 13.82% |
| Dec 2011 | 816 | 614 | £614,490.92 | £445,979.32 | £753.05 | 15.18% |

### 3.2 Top 10 Geographic Markets

- **Domestic Core (`United Kingdom`):** `£8,724,443.67` (`85.14%` share across `17,901` orders).
- **Top International Market:** **Netherlands** (`£283,889.34`, `AOV = £3,052.57`).

| Rank | Country | Market Region | Valid Orders | Gross Revenue | Revenue Share | Return Rate |
| :---: | :--- | :--- | :---: | :---: | :---: | :---: |
| 1 | United Kingdom | United Kingdom | 17,901 | £8,724,443.67 | 85.14% | 15.85% |
| 2 | Netherlands | Western Europe | 93 | £283,889.34 | 2.77% | 6.06% |
| 3 | Ireland | Western Europe | 282 | £270,850.86 | 2.64% | 20.34% |
| 4 | Germany | Western Europe | 443 | £205,381.15 | 2.00% | 24.79% |
| 5 | France | Western Europe | 382 | £184,493.00 | 1.80% | 15.30% |
| 6 | Australia | Asia-Pacific | 56 | £138,103.81 | 1.35% | 17.65% |
| 7 | Spain | Southern Europe | 88 | £55,706.56 | 0.54% | 14.56% |
| 8 | Switzerland | Western Europe | 50 | £53,065.60 | 0.52% | 28.57% |
| 9 | Japan | Asia-Pacific | 19 | £37,416.37 | 0.36% | 32.14% |
| 10 | Belgium | Western Europe | 98 | £36,927.34 | 0.36% | 17.65% |

### 3.3 Product ABC Pareto Analysis (`3,798` SKUs)

- **Top Revenue SKU:** `22423` — `REGENCY CAKESTAND 3 TIER` (`£174,156.54`).

| ABC Tier | SKU Count (% of Catalog) | Total Revenue | Share of Revenue |
| :--- | :---: | :---: | :---: |
| A (Top 80% Revenue) | 815 (21.5%) | £8,196,905.39 | 79.99% |
| B (Next 15% Revenue) | 965 (25.4%) | £1,537,787.05 | 15.01% |
| C (Long-Tail 5%) | 2,018 (53.1%) | £512,526.88 | 5.00% |

### 3.4 Registered Customer RFM Segments (`4,334` Customers)

| Customer Segment | Customers (% of Registered) | Total Revenue | Avg Spend / Customer |
| :--- | :---: | :---: | :---: |
| Champions | 943 (21.8%) | £5,659,828.52 | £6,001.94 |
| At Risk | 734 (16.9%) | £1,030,125.11 | £1,403.44 |
| Loyal Customers | 507 (11.7%) | £898,136.95 | £1,771.47 |
| Potential Loyalists | 674 (15.6%) | £640,400.25 | £950.15 |
| Dormant / Lost | 832 (19.2%) | £188,284.66 | £226.30 |
| Need Attention | 334 (7.7%) | £181,104.50 | £542.23 |
| New / Promising | 310 (7.2%) | £139,347.65 | £449.51 |

---

## 4. Automation Efficiency & Deliverables Generated

| Stage | Measured Runtime | Output Artifact |
| :--- | :---: | :--- |
| Raw Ingestion & Profiling | `3.251 s` | `dataset/cleaning_audit_summary.json` |
| Cleaning, Deduplication & Quarantine | `16.890 s` | `dataset/cleaned_retail_transactions.parquet`, `dataset/quarantined_anomalies.csv` |
| Marts, ABC/RFM & Star-Schema | `3.470 s` | `powerbi/dim_*.csv`, `powerbi/fact_sales.parquet` |
| 7-Sheet Formula Excel Workbook | `1.917 s` | `reports/Retail_Automation_Executive_Report.xlsx` (`547.9 KB`) |
| 8 Visual Summary Charts | `7.148 s` | `visualizations/01_*.png` … `08_*.png` |
| **Total End-to-End Runtime** | **`32.77 s`** | **100% reproducible via `python run_pipeline.py`** |

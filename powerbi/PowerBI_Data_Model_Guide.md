# Power BI Star-Schema Model & Automation Guide

This folder provides a normalized **Star-Schema data model** generated directly by `src/preprocessing_pipeline.py`, alongside a **Power Query (`M`) transformation script** (`power_query_transform.pq`) and a **DAX KPI & Time-Intelligence measure library** (`measures.dax`).

---

## 1. Star-Schema Architecture

```text
                ┌──────────────────┐
                │    dim_date      │
                │  (PK: DateKey)   │
                └────────┬─────────┘
                         │ 1 : *
┌─────────────────┐ 1:*  ▼   *:1 ┌──────────────────┐
│   dim_product   ├─────► fact_sales ◄──────┤   dim_customer   │
│ (PK: StockCode) │      │ (500k+ rows) │   │ (PK: CustomerID) │
└─────────────────┘      └──────┬───────┘   └──────────────────┘
                                │ * : 1
                                ▼
                       ┌──────────────────┐
                       │  dim_geography   │
                       │ (PK: GeographyKey│
                       └──────────────────┘
```

### Table Inventory

| File | Role | Granularity / Grain | Key Columns |
| :--- | :--- | :--- | :--- |
| `fact_sales.parquet` | Fact Table (Full) | Valid clean line item | `InvoiceNo`, `DateKey`, `StockCode`, `CustomerID`, `GeographyKey`, `Line_Total` |
| `fact_daily_sales_agg.csv` | Fact Table (Lightweight CSV) | Daily × Country × Category | `DateKey`, `Country`, `Market_Region`, `Product_Category`, `Total_Revenue` |
| `dim_date.csv` | Date Dimension | 1 row per calendar day | `DateKey` (`YYYYMMDD`), `Year_Month`, `Quarter`, `Weekday_Name`, `Is_Weekend` |
| `dim_product.csv` | Product Dimension | 1 row per canonical `StockCode` | `StockCode`, `Canonical_Description`, `Product_Category`, `ABC_Class`, `SKU_Rank` |
| `dim_customer.csv` | Customer Dimension | 1 row per registered ID + `GUEST_UNREGISTERED` | `CustomerID`, `Customer_Type`, `Customer_Segment`, `Recency_Days`, `Monetary_Revenue` |
| `dim_geography.csv` | Geography Dimension | 1 row per standardized Country | `GeographyKey`, `Country`, `Market_Region` |

---

## 2. How to Connect in Power BI Desktop

1. **Option A — Connect to Pre-Cleaned Star-Schema (Recommended for Speed):**
   - Open Power BI Desktop → **Get Data** → load `fact_sales.parquet` (or `fact_daily_sales_agg.csv` for instant lightweight CSV loading) and the four `dim_*.csv` dimension tables.
   - Verify **Model View** relationships (all `1 : *` single-direction filters from dimensions to `fact_sales`):
     - `dim_date[DateKey]` → `fact_sales[DateKey]`
     - `dim_product[StockCode]` → `fact_sales[StockCode]`
     - `dim_customer[CustomerID]` → `fact_sales[CustomerID]`
     - `dim_geography[GeographyKey]` → `fact_sales[GeographyKey]`
   - Mark `dim_date` as a **Date Table** on `dim_date[Date]`.
   - Copy measures from [`measures.dax`](measures.dax) into a dedicated `_Measures` table.

2. **Option B — Native Power Query (`M`) Cleaning Directly from Raw CSV:**
   - Open **Transform Data → Advanced Editor** in Power BI Desktop (or Excel → **Data → Get Data → From Other Sources → Blank Query**).
   - Paste [`power_query_transform.pq`](power_query_transform.pq) and point `File.Contents(...)` to the absolute path of `dataset/online_retail_raw.csv`.

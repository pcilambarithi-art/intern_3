"""Automated data preprocessing, deduplication, standardization, and BI mart generation.

Processes the UCI Online Retail transaction log (541,909 raw records) through a deterministic,
vectorized cleaning and audit pipeline:
1. Schema validation & raw data quality profiling
2. Exact deduplication & whitespace/case normalization
3. StockCode canonicalization & missing description recovery via SKU lookup
4. Country/region standardization & rule-based product categorization
5. Anomaly quarantine (cancellations, bad-debt adjustments, zero/negative prices, non-SKU fees)
6. Wash-order pairing & statistical IQR outlier flagging
7. Business marts (Monthly KPIs, Country Performance, Product ABC Pareto, Customer RFM)
8. Power BI Star-Schema exports & stage-level automation efficiency metrics
"""

from __future__ import annotations

from dataclasses import dataclass
import json
from pathlib import Path
import re
import time
from typing import Any

import numpy as np
import pandas as pd

# Non-merchandise administrative/fee/voucher codes excluded from core merchandise revenue
NON_PRODUCT_STOCK_CODES: frozenset[str] = frozenset(
    {
        "POST",
        "DOT",
        "C2",
        "M",
        "D",
        "S",
        "B",
        "BANK CHARGES",
        "AMAZONFEE",
        "CRUK",
        "PADS",
    }
)

# Standardized market names and macro geographic regions
COUNTRY_STANDARDIZATION: dict[str, str] = {
    "EIRE": "Ireland",
    "RSA": "South Africa",
    "USA": "United States",
    "Unspecified": "Unspecified Market",
    "European Community": "European Community",
}

COUNTRY_REGION_MAP: dict[str, str] = {
    "United Kingdom": "United Kingdom",
    "Ireland": "Western Europe",
    "France": "Western Europe",
    "Germany": "Western Europe",
    "Netherlands": "Western Europe",
    "Belgium": "Western Europe",
    "Switzerland": "Western Europe",
    "Austria": "Western Europe",
    "Channel Islands": "Western Europe",
    "European Community": "Western Europe",
    "Denmark": "Northern Europe",
    "Norway": "Northern Europe",
    "Sweden": "Northern Europe",
    "Finland": "Northern Europe",
    "Iceland": "Northern Europe",
    "Lithuania": "Northern Europe",
    "Poland": "Northern Europe",
    "Czech Republic": "Northern Europe",
    "Spain": "Southern Europe",
    "Portugal": "Southern Europe",
    "Italy": "Southern Europe",
    "Greece": "Southern Europe",
    "Cyprus": "Southern Europe",
    "Malta": "Southern Europe",
    "United States": "Americas",
    "Canada": "Americas",
    "Brazil": "Americas",
    "Australia": "Asia-Pacific",
    "Japan": "Asia-Pacific",
    "Singapore": "Asia-Pacific",
    "Hong Kong": "Asia-Pacific",
    "Israel": "Middle East & Africa",
    "United Arab Emirates": "Middle East & Africa",
    "Saudi Arabia": "Middle East & Africa",
    "Lebanon": "Middle East & Africa",
    "Bahrain": "Middle East & Africa",
    "South Africa": "Middle East & Africa",
    "Unspecified Market": "Unattributed / Other",
}

CATEGORY_RULES: tuple[tuple[str, tuple[str, ...]], ...] = (
    ("Lighting & Candles", ("LIGHT", "LANTERN", "CANDLE", "T-LIGHT", "TEALIGHT", "LAMP", "TORCH")),
    ("Kitchen & Dining", ("MUG", "CUP", "BOWL", "PLATE", "CAKE", "BAKING", "TEA", "COFFEE", "SPOON", "CUTTER", "JAR", "BOTTLE", "TIN", "KITCHEN", "APRON", "COASTER", "GLASS", "TRAY")),
    ("Bags & Storage", ("BAG", "LUNCH", "BOX", "BASKET", "STORAGE", "POUCH", "PURSE", "TOTE", "CASE", "BACKPACK")),
    ("Home Decor & Signs", ("SIGN", "HEART", "FRAME", "CLOCK", "WALL", "MIRROR", "CUSHION", "DOORMAT", "DOOR", "HOOK", "PLAQUE", "HANGING", "BUNTING", "GARLAND", "ORNAMENT")),
    ("Seasonal & Party", ("CHRISTMAS", "XMAS", "EASTER", "PARTY", "BIRTHDAY", "BALLOON", "WRAP", "RIBBON", "CARD", "GIFT", "TREE", "SANTA", "WREATH", "CRACKER")),
    ("Stationery & Craft", ("PEN", "PENCIL", "NOTEBOOK", "PAPER", "STICKER", "TAPE", "STAMP", "CRAFT", "SEWING", "BOOK", "DIARY", "SCISSOR")),
    ("Garden & Outdoor", ("GARDEN", "BIRD", "FLOWER", "PLANT", "POT", "OUTDOOR", "WATERING", "SEED")),
    ("Toys & Kids", ("TOY", "DOLL", "GAME", "PUZZLE", "KID", "CHILDREN", "BOYS", "GIRLS", "TEDDY", "PLAY")),
)

GENERIC_MISSING_TOKENS: frozenset[str] = frozenset(
    {"", "NA", "N/A", "NULL", "NONE", "NAN", "UNKNOWN", "ERROR", "MISSING", "-", "?"}
)


@dataclass(frozen=True)
class PipelinePaths:
    """Output paths produced by the automated preprocessing pipeline."""

    dataset_dir: Path
    powerbi_dir: Path


def _normalize_spaces(series: pd.Series) -> pd.Series:
    """Strip leading/trailing whitespace and collapse internal consecutive spaces."""
    s = series.astype(str).str.strip()
    has_multi = s.str.contains("  ", regex=False)
    if has_multi.any():
        s = s.where(~has_multi, s.str.replace(r"\s+", " ", regex=True))
    return s


def _modal_mapping(keys: pd.Series, values: pd.Series) -> pd.Series:
    """Vectorized fast mode lookup mapping each key to its most frequent value."""
    counts = (
        pd.DataFrame({"k": keys, "v": values})
        .value_counts(["k", "v"], sort=True)
        .reset_index(name="_cnt")
        .drop_duplicates(subset=["k"], keep="first")
    )
    return counts.set_index("k")["v"]


def _classify_product_category(description: str) -> str:
    """Map canonical uppercase product description to a standardized retail category."""
    upper = description.upper()
    for category, keywords in CATEGORY_RULES:
        if any(kw in upper for kw in keywords):
            return category
    return "General Merchandise"


def _is_non_product_code(stock_code: str) -> bool:
    """Identify administrative fees, postage, discounts, samples, and gift vouchers."""
    return stock_code in NON_PRODUCT_STOCK_CODES or stock_code.startswith("GIFT_")


def _detect_wash_order_pairs(valid_df: pd.DataFrame, cancelled_df: pd.DataFrame) -> pd.Series:
    """Identify positive orders completely offset by a matching same-customer cancellation."""
    if valid_df.empty or cancelled_df.empty:
        return pd.Series(False, index=valid_df.index)

    canc = cancelled_df[
        (cancelled_df["Customer_Known_Flag"]) & (cancelled_df["Quantity"] < 0)
    ].copy()
    if canc.empty:
        return pd.Series(False, index=valid_df.index)

    canc["Abs_Qty"] = canc["Quantity"].abs()
    canc_pairs = (
        canc.groupby(["CustomerID", "StockCode", "Abs_Qty"], as_index=False)
        .agg(Cancel_Count=("InvoiceNo", "size"), Latest_Cancel_Date=("InvoiceDate", "max"))
    )

    probe = valid_df[["CustomerID", "StockCode", "Quantity", "InvoiceDate"]].copy()
    probe["_orig_idx"] = valid_df.index
    merged = probe.merge(
        canc_pairs,
        left_on=["CustomerID", "StockCode", "Quantity"],
        right_on=["CustomerID", "StockCode", "Abs_Qty"],
        how="left",
    )
    # Only flag major bulk reversals (Quantity >= 100) where cancellation occurred at or after sale
    is_wash = (
        valid_df["Customer_Known_Flag"].to_numpy()
        & merged["Cancel_Count"].fillna(0).gt(0).to_numpy()
        & (merged["Latest_Cancel_Date"] >= merged["InvoiceDate"]).fillna(False).to_numpy()
        & (valid_df["Quantity"].to_numpy() >= 100)
    )
    return pd.Series(is_wash, index=valid_df.index)


def compute_rfm_segments(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Compute Recency, Frequency, Monetary scores and segments for registered customers."""
    reg = clean_df[clean_df["Customer_Known_Flag"]].copy()
    if reg.empty:
        return pd.DataFrame()

    snapshot_date = reg["InvoiceDate"].max() + pd.Timedelta(days=1)
    primary_country = _modal_mapping(reg["CustomerID"], reg["Country"])
    rfm = (
        reg.groupby("CustomerID", as_index=False)
        .agg(
            Last_Purchase=("InvoiceDate", "max"),
            First_Purchase=("InvoiceDate", "min"),
            Frequency_Orders=("InvoiceNo", "nunique"),
            Total_Units=("Quantity", "sum"),
            Monetary_Revenue=("Line_Total", "sum"),
        )
    )
    rfm["Country"] = rfm["CustomerID"].map(primary_country).fillna("United Kingdom")
    rfm["Market_Region"] = rfm["Country"].map(COUNTRY_REGION_MAP).fillna("Unattributed / Other")
    rfm["Monetary_Revenue"] = rfm["Monetary_Revenue"].round(2)
    rfm["Recency_Days"] = (snapshot_date - rfm["Last_Purchase"]).dt.days
    rfm["Avg_Order_Value"] = (rfm["Monetary_Revenue"] / rfm["Frequency_Orders"]).round(2)

    # Rank-based quintiles prevent duplicate-bin failures on skewed Frequency counts
    rfm["R_Score"] = pd.qcut(rfm["Recency_Days"].rank(method="first"), 5, labels=[5, 4, 3, 2, 1]).astype(int)
    rfm["F_Score"] = pd.qcut(rfm["Frequency_Orders"].rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
    rfm["M_Score"] = pd.qcut(rfm["Monetary_Revenue"].rank(method="first"), 5, labels=[1, 2, 3, 4, 5]).astype(int)
    rfm["RFM_Total_Score"] = rfm["R_Score"] + rfm["F_Score"] + rfm["M_Score"]

    def _assign_segment(row: pd.Series) -> str:
        r, f, m = row["R_Score"], row["F_Score"], row["M_Score"]
        if r >= 4 and f >= 4 and m >= 4:
            return "Champions"
        if f >= 4 and r >= 3:
            return "Loyal Customers"
        if r >= 4 and f <= 2:
            return "New / Promising"
        if r >= 3 and f >= 2:
            return "Potential Loyalists"
        if r <= 2 and (f >= 3 or m >= 4):
            return "At Risk"
        if r <= 2 and f <= 2 and m <= 2:
            return "Dormant / Lost"
        return "Need Attention"

    rfm["Customer_Segment"] = rfm.apply(_assign_segment, axis=1)
    rfm = rfm.sort_values("Monetary_Revenue", ascending=False).reset_index(drop=True)
    return rfm


def compute_product_abc(clean_df: pd.DataFrame) -> pd.DataFrame:
    """Aggregate SKU-level sales and classify SKUs into Pareto ABC tiers (80/95/100%)."""
    prod = (
        clean_df.groupby(["StockCode", "Canonical_Description", "Product_Category"], as_index=False)
        .agg(
            Total_Revenue=("Line_Total", "sum"),
            Total_Units=("Quantity", "sum"),
            Order_Count=("InvoiceNo", "nunique"),
            Line_Count=("InvoiceNo", "size"),
            Avg_Unit_Price=("UnitPrice", "mean"),
        )
        .sort_values("Total_Revenue", ascending=False)
        .reset_index(drop=True)
    )
    prod["Total_Revenue"] = prod["Total_Revenue"].round(2)
    prod["Avg_Unit_Price"] = prod["Avg_Unit_Price"].round(2)
    total_rev = float(prod["Total_Revenue"].sum())
    prod["Revenue_Share_Pct"] = ((prod["Total_Revenue"] / total_rev) * 100.0).round(4) if total_rev > 0 else 0.0
    prod["Cumulative_Revenue_Pct"] = prod["Revenue_Share_Pct"].cumsum().round(4)

    def _abc_tier(cum_pct: float) -> str:
        if cum_pct <= 80.0:
            return "A (Top 80% Revenue)"
        if cum_pct <= 95.0:
            return "B (Next 15% Revenue)"
        return "C (Long-Tail 5%)"

    prod["ABC_Class"] = prod["Cumulative_Revenue_Pct"].apply(_abc_tier)
    prod.insert(0, "SKU_Rank", np.arange(1, len(prod) + 1))
    return prod


def build_star_schema(
    clean_df: pd.DataFrame,
    rfm_df: pd.DataFrame,
    prod_abc_df: pd.DataFrame,
    powerbi_dir: Path,
) -> dict[str, int]:
    """Export normalized Star-Schema tables ready for Power BI ingestion."""
    powerbi_dir.mkdir(parents=True, exist_ok=True)

    # 1. dim_date
    unique_dates = pd.DataFrame({"Date": pd.to_datetime(sorted(clean_df["Invoice_Date"].unique()))})
    unique_dates["DateKey"] = unique_dates["Date"].dt.strftime("%Y%m%d").astype(int)
    unique_dates["Year"] = unique_dates["Date"].dt.year
    unique_dates["Quarter"] = "Q" + unique_dates["Date"].dt.quarter.astype(str)
    unique_dates["Month_Num"] = unique_dates["Date"].dt.month
    unique_dates["Month_Name"] = unique_dates["Date"].dt.strftime("%b")
    unique_dates["Year_Month"] = unique_dates["Date"].dt.strftime("%Y-%m")
    unique_dates["Day_Of_Week"] = unique_dates["Date"].dt.dayofweek + 1
    unique_dates["Weekday_Name"] = unique_dates["Date"].dt.strftime("%A")
    unique_dates["Is_Weekend"] = unique_dates["Date"].dt.dayofweek >= 5
    dim_date = unique_dates[
        ["DateKey", "Date", "Year", "Quarter", "Month_Num", "Month_Name", "Year_Month", "Day_Of_Week", "Weekday_Name", "Is_Weekend"]
    ]
    dim_date.to_csv(powerbi_dir / "dim_date.csv", index=False)

    # 2. dim_product
    dim_product = prod_abc_df[
        ["StockCode", "Canonical_Description", "Product_Category", "ABC_Class", "Avg_Unit_Price", "SKU_Rank"]
    ].copy()
    dim_product.to_csv(powerbi_dir / "dim_product.csv", index=False)

    # 3. dim_customer (includes explicit Guest/Unregistered surrogate row for referential integrity)
    guest_row = pd.DataFrame(
        [
            {
                "CustomerID": "GUEST_UNREGISTERED",
                "Customer_Type": "Guest / Unregistered",
                "Country": "United Kingdom",
                "Market_Region": "United Kingdom",
                "Customer_Segment": "Guest Checkout",
                "Recency_Days": -1,
                "Frequency_Orders": int(clean_df.loc[~clean_df["Customer_Known_Flag"], "InvoiceNo"].nunique()),
                "Monetary_Revenue": round(float(clean_df.loc[~clean_df["Customer_Known_Flag"], "Line_Total"].sum()), 2),
            }
        ]
    )
    reg_customers = rfm_df[
        ["CustomerID", "Country", "Market_Region", "Customer_Segment", "Recency_Days", "Frequency_Orders", "Monetary_Revenue"]
    ].copy()
    reg_customers.insert(1, "Customer_Type", "Registered Customer")
    dim_customer = pd.concat([guest_row, reg_customers], ignore_index=True)
    dim_customer.to_csv(powerbi_dir / "dim_customer.csv", index=False)

    # 4. dim_geography
    dim_geography = (
        clean_df[["Country", "Market_Region"]]
        .drop_duplicates()
        .sort_values(["Market_Region", "Country"])
        .reset_index(drop=True)
    )
    dim_geography.insert(0, "GeographyKey", np.arange(1, len(dim_geography) + 1))
    dim_geography.to_csv(powerbi_dir / "dim_geography.csv", index=False)

    # 5. fact_sales (parquet for full granularity) + fact_daily_sales_agg (lightweight CSV)
    geo_lookup = dim_geography.set_index("Country")["GeographyKey"]
    fact_sales = pd.DataFrame(
        {
            "InvoiceNo": clean_df["InvoiceNo"],
            "DateKey": clean_df["InvoiceDate"].dt.strftime("%Y%m%d").astype(int),
            "StockCode": clean_df["StockCode"],
            "CustomerID": clean_df["CustomerID"],
            "GeographyKey": clean_df["Country"].map(geo_lookup).astype(int),
            "Hour_Of_Day": clean_df["Hour_Of_Day"],
            "Quantity": clean_df["Quantity"],
            "UnitPrice": clean_df["UnitPrice"],
            "Line_Total": clean_df["Line_Total"],
            "Is_IQR_Outlier": clean_df["Is_IQR_Outlier"],
            "Is_Wash_Order_Pair": clean_df["Is_Wash_Order_Pair"],
        }
    )
    fact_sales.to_parquet(powerbi_dir / "fact_sales.parquet", index=False)

    fact_daily = (
        clean_df.groupby(
            ["Invoice_Date", "Country", "Market_Region", "Product_Category", "Customer_Known_Flag"],
            as_index=False,
        )
        .agg(
            Orders=("InvoiceNo", "nunique"),
            Line_Items=("InvoiceNo", "size"),
            Total_Units=("Quantity", "sum"),
            Total_Revenue=("Line_Total", "sum"),
        )
    )
    fact_daily["DateKey"] = pd.to_datetime(fact_daily["Invoice_Date"]).dt.strftime("%Y%m%d").astype(int)
    fact_daily["Total_Revenue"] = fact_daily["Total_Revenue"].round(2)
    fact_daily.to_csv(powerbi_dir / "fact_daily_sales_agg.csv", index=False)

    return {
        "dim_date_rows": int(len(dim_date)),
        "dim_product_rows": int(len(dim_product)),
        "dim_customer_rows": int(len(dim_customer)),
        "dim_geography_rows": int(len(dim_geography)),
        "fact_sales_rows": int(len(fact_sales)),
        "fact_daily_agg_rows": int(len(fact_daily)),
    }


def run_preprocessing_pipeline(
    raw_csv_path: str | Path,
    project_root: str | Path,
) -> dict[str, Any]:
    """Execute the full automated preprocessing, deduplication, audit, and BI export pipeline."""
    total_start = time.perf_counter()
    root = Path(project_root)
    dataset_dir = root / "dataset"
    powerbi_dir = root / "powerbi"
    dataset_dir.mkdir(parents=True, exist_ok=True)
    powerbi_dir.mkdir(parents=True, exist_ok=True)

    # ── Stage 1: Raw Ingestion & Pre-Clean Quality Profiling ──
    t0 = time.perf_counter()
    raw_df = pd.read_csv(raw_csv_path, dtype=str, keep_default_na=False)
    raw_rows = int(len(raw_df))

    raw_missing_desc = int((raw_df["Description"].str.strip() == "").sum())
    raw_missing_cust = int((raw_df["CustomerID"].str.strip() == "").sum())
    raw_exact_dups = int(raw_df.duplicated().sum())
    raw_whitespace_desc = int((raw_df["Description"] != raw_df["Description"].str.strip()).sum())
    raw_multispace_desc = int(raw_df["Description"].str.contains(r"\s{2,}", regex=True).sum())
    raw_mixed_case_desc = int(
        (
            (raw_df["Description"].str.strip() != "")
            & (raw_df["Description"].str.strip() != raw_df["Description"].str.strip().str.upper())
        ).sum()
    )
    raw_stockcode_case = int((raw_df["StockCode"].str.strip() != raw_df["StockCode"].str.strip().str.upper()).sum())
    raw_country_variants = int(raw_df["Country"].isin(["EIRE", "RSA", "USA"]).sum())
    ingest_sec = round(time.perf_counter() - t0, 3)

    # ── Stage 2: Exact Deduplication, Parsing & Text/Geography Standardization ──
    t1 = time.perf_counter()
    df = raw_df.copy()
    exact_dups_removed = int(df.duplicated().sum())
    df = df.drop_duplicates(keep="first").copy()

    df["InvoiceNo"] = _normalize_spaces(df["InvoiceNo"]).str.upper()
    df["StockCode"] = _normalize_spaces(df["StockCode"]).str.upper()
    df["Raw_Description_Trimmed"] = _normalize_spaces(df["Description"])
    df["Raw_Country"] = _normalize_spaces(df["Country"])
    df["Country"] = df["Raw_Country"].replace(COUNTRY_STANDARDIZATION)
    df["Market_Region"] = df["Country"].map(COUNTRY_REGION_MAP).fillna("Unattributed / Other")

    # Standardize CustomerID cleanly (strip .0 if numeric float string, label missing as guest)
    cust_clean = _normalize_spaces(df["CustomerID"]).str.replace(r"\.0$", "", regex=True)
    df["Customer_Known_Flag"] = cust_clean != ""
    df["CustomerID"] = np.where(df["Customer_Known_Flag"], cust_clean, "GUEST_UNREGISTERED")

    # Parse timestamps and numeric types
    df["InvoiceDate"] = pd.to_datetime(df["InvoiceDate"].str.strip(), format="%m/%d/%Y %H:%M", errors="coerce")
    invalid_dates = int(df["InvoiceDate"].isna().sum())
    df["_Quantity_Num"] = pd.to_numeric(df["Quantity"], errors="coerce")
    df["_UnitPrice_Num"] = pd.to_numeric(df["UnitPrice"], errors="coerce")
    invalid_numerics = int((df["_Quantity_Num"].isna() | df["_UnitPrice_Num"].isna()).sum())

    # ── Stage 3: Missing Description Recovery & SKU Canonicalization ──
    valid_desc_mask = (
        (df["Raw_Description_Trimmed"] != "")
        & (df["_UnitPrice_Num"] > 0)
        & (df["_Quantity_Num"] > 0)
        & (~df["InvoiceNo"].str.startswith(("C", "A")))
    )
    sku_desc_map = _modal_mapping(
        df.loc[valid_desc_mask, "StockCode"],
        df.loc[valid_desc_mask, "Raw_Description_Trimmed"].str.upper(),
    )
    # Fallback lookup from any non-empty description for codes absent from positive sales
    non_empty_mask = df["Raw_Description_Trimmed"] != ""
    fallback_desc_map = _modal_mapping(
        df.loc[non_empty_mask, "StockCode"],
        df.loc[non_empty_mask, "Raw_Description_Trimmed"].str.upper(),
    )
    full_sku_map = sku_desc_map.combine_first(fallback_desc_map)

    missing_desc_mask = df["Raw_Description_Trimmed"] == ""
    recovered_desc = df.loc[missing_desc_mask, "StockCode"].map(full_sku_map)
    missing_desc_recovered = int(recovered_desc.notna().sum())
    missing_desc_unmapped = int(missing_desc_mask.sum() - missing_desc_recovered)

    df["Canonical_Description"] = df["StockCode"].map(full_sku_map)
    still_missing = df["Canonical_Description"].isna()
    df.loc[still_missing, "Canonical_Description"] = np.where(
        df.loc[still_missing, "Raw_Description_Trimmed"] != "",
        df.loc[still_missing, "Raw_Description_Trimmed"].str.upper(),
        "UNMAPPED_STOCK_ITEM",
    )
    desc_variants_unified = int(
        (
            (df["Raw_Description_Trimmed"] != "")
            & (df["Raw_Description_Trimmed"] != df["Canonical_Description"])
        ).sum()
    )

    df["Quantity"] = df["_Quantity_Num"].fillna(0).astype(int)
    df["UnitPrice"] = df["_UnitPrice_Num"].fillna(0.0).round(4)
    df["Line_Total"] = (df["Quantity"] * df["UnitPrice"]).round(2)

    # Vectorized category classification over unique canonical descriptions (~4k vs 536k rows)
    unique_descs = pd.Series(df["Canonical_Description"].unique())
    desc_cat_map = dict(zip(unique_descs, unique_descs.map(_classify_product_category)))
    df["Product_Category"] = df["Canonical_Description"].map(desc_cat_map)

    # ── Stage 4: Operational Record Classification & Quarantine ──
    is_invalid_parse = df["InvoiceDate"].isna() | df["_Quantity_Num"].isna() | df["_UnitPrice_Num"].isna()
    is_bad_debt = df["InvoiceNo"].str.startswith("A")
    is_cancelled = df["InvoiceNo"].str.startswith("C") | (df["Quantity"] <= 0)
    is_non_positive_price = df["UnitPrice"] <= 0
    is_non_product = df["StockCode"].map(_is_non_product_code)

    conditions = [
        is_invalid_parse,
        is_bad_debt,
        is_cancelled,
        is_non_positive_price,
        is_non_product,
    ]
    choices = [
        "QUARANTINE_INVALID_SCHEMA",
        "QUARANTINE_ACCOUNTING_ADJUSTMENT",
        "QUARANTINE_CANCELLED_OR_NONPOS_QTY",
        "QUARANTINE_ZERO_OR_NEGATIVE_PRICE",
        "QUARANTINE_NON_PRODUCT_FEE",
    ]
    df["Record_Status"] = np.select(conditions, choices, default="VALID_MERCHANDISE_SALE")

    quarantined_df = df[df["Record_Status"] != "VALID_MERCHANDISE_SALE"].copy()
    clean_df = df[df["Record_Status"] == "VALID_MERCHANDISE_SALE"].copy()

    # Flag exact reversed bulk wash orders (e.g. Invoices 581483 & 541431)
    cancelled_subset = quarantined_df[
        quarantined_df["Record_Status"] == "QUARANTINE_CANCELLED_OR_NONPOS_QTY"
    ]
    clean_df["Is_Wash_Order_Pair"] = _detect_wash_order_pairs(clean_df, cancelled_subset)

    # Statistical IQR flagging on Line_Total (flagged for analyst review, NOT deleted)
    q1 = float(clean_df["Line_Total"].quantile(0.25))
    q3 = float(clean_df["Line_Total"].quantile(0.75))
    iqr = q3 - q1
    iqr_upper = round(q3 + 1.5 * iqr, 2)
    clean_df["Is_IQR_Outlier"] = clean_df["Line_Total"] > iqr_upper

    # Calendar enrichment
    clean_df["Invoice_Date"] = clean_df["InvoiceDate"].dt.strftime("%Y-%m-%d")
    clean_df["Year_Month"] = clean_df["InvoiceDate"].dt.strftime("%Y-%m")
    clean_df["Month_Label"] = clean_df["InvoiceDate"].dt.strftime("%b %Y")
    clean_df["Weekday_Name"] = clean_df["InvoiceDate"].dt.strftime("%A")
    clean_df["Weekday_Num"] = clean_df["InvoiceDate"].dt.dayofweek
    clean_df["Is_Weekend"] = clean_df["Weekday_Num"] >= 5
    clean_df["Hour_Of_Day"] = clean_df["InvoiceDate"].dt.hour

    clean_dedup_sec = round(time.perf_counter() - t1, 3)

    # ── Stage 5: Business Summaries, RFM, ABC & Power BI Star-Schema ──
    t2 = time.perf_counter()

    # Monthly KPI summary (combining valid sales with cancellation metrics via vectorized helper cols)
    clean_df["_Net_Adjusted_Line"] = np.where(clean_df["Is_Wash_Order_Pair"], 0.0, clean_df["Line_Total"])
    clean_df["_Guest_Line"] = np.where(clean_df["Customer_Known_Flag"], 0.0, clean_df["Line_Total"])
    clean_df["_Known_CustomerID"] = np.where(clean_df["Customer_Known_Flag"], clean_df["CustomerID"], pd.NA)

    monthly_sales = (
        clean_df.groupby("Year_Month", as_index=False)
        .agg(
            Month_Label=("Month_Label", "first"),
            Valid_Orders=("InvoiceNo", "nunique"),
            Line_Items=("InvoiceNo", "size"),
            Active_Customers=("_Known_CustomerID", "nunique"),
            Total_Units=("Quantity", "sum"),
            Gross_Merchandise_Revenue=("Line_Total", "sum"),
            Net_Adjusted_Revenue=("_Net_Adjusted_Line", "sum"),
            Guest_Revenue=("_Guest_Line", "sum"),
        )
        .sort_values("Year_Month")
        .reset_index(drop=True)
    )
    cancelled_only = quarantined_df[quarantined_df["InvoiceNo"].str.startswith("C")].copy()
    cancelled_only["Year_Month"] = cancelled_only["InvoiceDate"].dt.strftime("%Y-%m")
    monthly_canc = (
        cancelled_only.groupby("Year_Month", as_index=False)
        .agg(
            Cancelled_Orders=("InvoiceNo", "nunique"),
            Cancelled_Value=("Line_Total", lambda s: abs(float(s.sum()))),
        )
    )
    monthly_df = monthly_sales.merge(monthly_canc, on="Year_Month", how="left").fillna(
        {"Cancelled_Orders": 0, "Cancelled_Value": 0.0}
    )
    monthly_df["Cancelled_Orders"] = monthly_df["Cancelled_Orders"].astype(int)
    monthly_df["Gross_Merchandise_Revenue"] = monthly_df["Gross_Merchandise_Revenue"].round(2)
    monthly_df["Net_Adjusted_Revenue"] = monthly_df["Net_Adjusted_Revenue"].round(2)
    monthly_df["Guest_Revenue"] = monthly_df["Guest_Revenue"].round(2)
    monthly_df["Cancelled_Value"] = monthly_df["Cancelled_Value"].round(2)
    monthly_df["Avg_Order_Value"] = (monthly_df["Gross_Merchandise_Revenue"] / monthly_df["Valid_Orders"]).round(2)
    monthly_df["Cancellation_Rate_Pct"] = (
        (monthly_df["Cancelled_Orders"] / (monthly_df["Valid_Orders"] + monthly_df["Cancelled_Orders"])) * 100.0
    ).round(2)
    monthly_df["MoM_Growth_Pct"] = (monthly_df["Gross_Merchandise_Revenue"].pct_change() * 100.0).round(2)

    # Country performance summary
    country_sales = (
        clean_df.groupby(["Country", "Market_Region"], as_index=False)
        .agg(
            Valid_Orders=("InvoiceNo", "nunique"),
            Line_Items=("InvoiceNo", "size"),
            Registered_Customers=("_Known_CustomerID", "nunique"),
            Total_Units=("Quantity", "sum"),
            Gross_Revenue=("Line_Total", "sum"),
        )
    )
    country_canc = (
        cancelled_only.groupby("Country", as_index=False)
        .agg(
            Cancelled_Orders=("InvoiceNo", "nunique"),
            Cancelled_Value=("Line_Total", lambda s: abs(float(s.sum()))),
        )
    )
    country_df = (
        country_sales.merge(country_canc, on="Country", how="left")
        .fillna({"Cancelled_Orders": 0, "Cancelled_Value": 0.0})
        .sort_values("Gross_Revenue", ascending=False)
        .reset_index(drop=True)
    )
    country_df["Cancelled_Orders"] = country_df["Cancelled_Orders"].astype(int)
    country_df["Gross_Revenue"] = country_df["Gross_Revenue"].round(2)
    country_df["Cancelled_Value"] = country_df["Cancelled_Value"].round(2)
    total_gross_rev = float(country_df["Gross_Revenue"].sum())
    country_df["Revenue_Share_Pct"] = ((country_df["Gross_Revenue"] / total_gross_rev) * 100.0).round(3)
    country_df["Avg_Order_Value"] = (country_df["Gross_Revenue"] / country_df["Valid_Orders"]).round(2)
    country_df["Return_Rate_Pct"] = (
        (country_df["Cancelled_Orders"] / (country_df["Valid_Orders"] + country_df["Cancelled_Orders"])) * 100.0
    ).round(2)

    # Product ABC & Customer RFM
    product_abc_df = compute_product_abc(clean_df)
    rfm_df = compute_rfm_segments(clean_df)

    # Weekday x Hour operational matrix
    weekday_order = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]
    weekday_hour_df = (
        clean_df.groupby(["Weekday_Name", "Hour_Of_Day"], as_index=False)
        .agg(Orders=("InvoiceNo", "nunique"), Revenue=("Line_Total", "sum"))
    )
    weekday_hour_df["Weekday_Name"] = pd.Categorical(
        weekday_hour_df["Weekday_Name"], categories=weekday_order, ordered=True
    )
    weekday_hour_df = weekday_hour_df.sort_values(["Weekday_Name", "Hour_Of_Day"]).reset_index(drop=True)
    weekday_hour_df["Revenue"] = weekday_hour_df["Revenue"].round(2)

    # Export core cleaned datasets & summaries
    clean_cols = [
        "InvoiceNo",
        "StockCode",
        "Canonical_Description",
        "Product_Category",
        "Quantity",
        "UnitPrice",
        "Line_Total",
        "InvoiceDate",
        "Invoice_Date",
        "Year_Month",
        "Weekday_Name",
        "Hour_Of_Day",
        "CustomerID",
        "Customer_Known_Flag",
        "Country",
        "Market_Region",
        "Is_Wash_Order_Pair",
        "Is_IQR_Outlier",
    ]
    clean_df[clean_cols].to_parquet(dataset_dir / "cleaned_retail_transactions.parquet", index=False)
    quarantine_cols = [
        "InvoiceNo",
        "StockCode",
        "Canonical_Description",
        "Raw_Description_Trimmed",
        "Quantity",
        "UnitPrice",
        "Line_Total",
        "InvoiceDate",
        "CustomerID",
        "Country",
        "Record_Status",
    ]
    quarantined_df[quarantine_cols].to_csv(dataset_dir / "quarantined_anomalies.csv", index=False)
    monthly_df.to_csv(dataset_dir / "monthly_kpi_summary.csv", index=False)
    country_df.to_csv(dataset_dir / "country_performance_summary.csv", index=False)
    product_abc_df.to_csv(dataset_dir / "product_abc_summary.csv", index=False)
    rfm_df.to_csv(dataset_dir / "customer_rfm_segments.csv", index=False)
    weekday_hour_df.to_csv(dataset_dir / "weekday_hour_summary.csv", index=False)

    star_counts = build_star_schema(clean_df, rfm_df, product_abc_df, powerbi_dir)
    mart_enrichment_sec = round(time.perf_counter() - t2, 3)

    # Build step-by-step audit funnel table & completeness metrics
    quarantine_counts = quarantined_df["Record_Status"].value_counts().to_dict()
    wash_count = int(clean_df["Is_Wash_Order_Pair"].sum())
    wash_value = round(float(clean_df.loc[clean_df["Is_Wash_Order_Pair"], "Line_Total"].sum()), 2)
    iqr_outlier_count = int(clean_df["Is_IQR_Outlier"].sum())
    net_adjusted_rev = round(float(clean_df.loc[~clean_df["Is_Wash_Order_Pair"], "Line_Total"].sum()), 2)

    # Before vs After completeness across core operational attributes
    total_raw_cells = raw_rows * len(raw_df.columns)
    raw_missing_cells = raw_missing_desc + raw_missing_cust
    raw_completeness_pct = round((1.0 - (raw_missing_cells / total_raw_cells)) * 100.0, 2)
    clean_missing_cells = int(clean_df[["InvoiceNo", "StockCode", "Canonical_Description", "Quantity", "UnitPrice", "InvoiceDate", "CustomerID", "Country"]].isna().sum().sum())
    clean_completeness_pct = round((1.0 - (clean_missing_cells / (len(clean_df) * 8))) * 100.0, 2)

    audit_steps_df = pd.DataFrame(
        [
            {"Step": 1, "Stage": "Raw Ingestion", "Action": "Load raw CSV with strict string typing", "Records_Affected": raw_rows, "Remaining_Valid_Pool": raw_rows, "Status": "Baseline"},
            {"Step": 2, "Stage": "Exact Deduplication", "Action": "Drop exact duplicate line-item records", "Records_Affected": exact_dups_removed, "Remaining_Valid_Pool": len(df), "Status": "Removed Duplicates"},
            {"Step": 3, "Stage": "Text & Code Standardization", "Action": "Trim/collapse whitespace & uppercase StockCodes/Descriptions", "Records_Affected": raw_whitespace_desc + raw_stockcode_case, "Remaining_Valid_Pool": len(df), "Status": "Standardized"},
            {"Step": 4, "Stage": "Missing Value Handling", "Action": "Recover Description via StockCode lookup; label guest CustomerIDs", "Records_Affected": missing_desc_recovered + raw_missing_cust, "Remaining_Valid_Pool": len(df), "Status": "Imputed / Surrogate Key"},
            {"Step": 5, "Stage": "Geography Normalization", "Action": "Standardize EIRE/RSA/USA & assign 8 Market Regions", "Records_Affected": raw_country_variants, "Remaining_Valid_Pool": len(df), "Status": "Enriched"},
            {"Step": 6, "Stage": "Accounting Quarantine", "Action": "Isolate InvoiceNo starting with 'A' (bad-debt adjustments)", "Records_Affected": int(quarantine_counts.get("QUARANTINE_ACCOUNTING_ADJUSTMENT", 0)), "Remaining_Valid_Pool": len(df) - int(quarantine_counts.get("QUARANTINE_ACCOUNTING_ADJUSTMENT", 0)), "Status": "Quarantined"},
            {"Step": 7, "Stage": "Cancellation Quarantine", "Action": "Isolate 'C' credit notes & non-positive Quantity rows", "Records_Affected": int(quarantine_counts.get("QUARANTINE_CANCELLED_OR_NONPOS_QTY", 0)), "Remaining_Valid_Pool": len(df) - int(quarantine_counts.get("QUARANTINE_ACCOUNTING_ADJUSTMENT", 0)) - int(quarantine_counts.get("QUARANTINE_CANCELLED_OR_NONPOS_QTY", 0)), "Status": "Quarantined"},
            {"Step": 8, "Stage": "Price Anomaly Quarantine", "Action": "Isolate zero/negative UnitPrice warehouse write-offs", "Records_Affected": int(quarantine_counts.get("QUARANTINE_ZERO_OR_NEGATIVE_PRICE", 0)), "Remaining_Valid_Pool": len(clean_df) + int(quarantine_counts.get("QUARANTINE_NON_PRODUCT_FEE", 0)), "Status": "Quarantined"},
            {"Step": 9, "Stage": "Non-SKU Fee Isolation", "Action": "Isolate Postage, Manual, Discount, Bank Charges, Vouchers", "Records_Affected": int(quarantine_counts.get("QUARANTINE_NON_PRODUCT_FEE", 0)), "Remaining_Valid_Pool": len(clean_df), "Status": "Quarantined"},
            {"Step": 10, "Stage": "Wash-Order & Outlier Audit", "Action": f"Flag reversed bulk wash pairs & IQR > £{iqr_upper:.2f} lines", "Records_Affected": wash_count + iqr_outlier_count, "Remaining_Valid_Pool": len(clean_df), "Status": "Flagged (Retained)"},
        ]
    )
    audit_steps_df.to_csv(dataset_dir / "cleaning_audit_steps.csv", index=False)

    audit_summary: dict[str, Any] = {
        "dataset_name": "UCI Online Retail Transactions (2010-12-01 to 2011-12-09)",
        "raw_rows": raw_rows,
        "raw_columns": int(len(raw_df.columns)),
        "exact_duplicates_removed": exact_dups_removed,
        "deduplicated_rows": int(len(df)),
        "raw_missing_description": raw_missing_desc,
        "missing_description_recovered_via_sku": missing_desc_recovered,
        "missing_description_unmapped": missing_desc_unmapped,
        "raw_missing_customer_id": raw_missing_cust,
        "raw_whitespace_descriptions": raw_whitespace_desc,
        "raw_multispace_descriptions": raw_multispace_desc,
        "raw_mixed_case_descriptions": raw_mixed_case_desc,
        "raw_stockcode_case_variants": raw_stockcode_case,
        "description_variants_unified": desc_variants_unified,
        "raw_country_variants_standardized": raw_country_variants,
        "invalid_dates_count": invalid_dates,
        "invalid_numerics_count": invalid_numerics,
        "quarantined_total_rows": int(len(quarantined_df)),
        "quarantine_breakdown": {k: int(v) for k, v in quarantine_counts.items()},
        "clean_valid_rows": int(len(clean_df)),
        "clean_retention_pct": round((len(clean_df) / raw_rows) * 100.0, 2),
        "clean_unique_orders": int(clean_df["InvoiceNo"].nunique()),
        "clean_unique_skus": int(clean_df["StockCode"].nunique()),
        "clean_registered_customers": int(len(rfm_df)),
        "clean_countries": int(country_df["Country"].nunique()),
        "date_start": str(clean_df["Invoice_Date"].min()),
        "date_end": str(clean_df["Invoice_Date"].max()),
        "gross_merchandise_revenue_gbp": round(total_gross_rev, 2),
        "wash_order_pairs_flagged": wash_count,
        "wash_order_revenue_gbp": wash_value,
        "net_adjusted_revenue_gbp": net_adjusted_rev,
        "guest_revenue_gbp": round(float(clean_df.loc[~clean_df["Customer_Known_Flag"], "Line_Total"].sum()), 2),
        "guest_revenue_share_pct": round(
            float(clean_df.loc[~clean_df["Customer_Known_Flag"], "Line_Total"].sum()) / total_gross_rev * 100.0, 2
        ),
        "iqr_upper_threshold_gbp": iqr_upper,
        "iqr_outlier_rows": iqr_outlier_count,
        "raw_completeness_pct": raw_completeness_pct,
        "clean_completeness_pct": clean_completeness_pct,
        "star_schema_counts": star_counts,
        "timings_sec": {
            "ingest_and_profile": ingest_sec,
            "clean_and_deduplicate": clean_dedup_sec,
            "marts_and_star_schema": mart_enrichment_sec,
            "preprocessing_total": round(time.perf_counter() - total_start, 3),
        },
    }

    with open(dataset_dir / "cleaning_audit_summary.json", "w", encoding="utf-8") as f:
        json.dump(audit_summary, f, indent=2)

    return {
        "audit": audit_summary,
        "audit_steps_df": audit_steps_df,
        "clean_df": clean_df,
        "quarantined_df": quarantined_df,
        "monthly_df": monthly_df,
        "country_df": country_df,
        "product_abc_df": product_abc_df,
        "rfm_df": rfm_df,
        "weekday_hour_df": weekday_hour_df,
    }


def clean_uploaded_dataframe(
    raw_df: pd.DataFrame,
    drop_duplicates: bool = True,
    trim_whitespace: bool = True,
    numeric_impute_strategy: str = "median",
    categorical_fill_value: str = "Unknown",
    standardize_case: str = "none",
) -> tuple[pd.DataFrame, dict[str, Any]]:
    """Generic automated cleaning engine for any user-uploaded messy CSV or Excel table."""
    t0 = time.perf_counter()
    df = raw_df.copy()
    initial_rows, initial_cols = df.shape

    # Normalize common dirty string placeholders into real NaN
    obj_cols = list(df.select_dtypes(include=["object", "string"]).columns)
    whitespace_fixed = 0
    tokens_normalized = 0
    for col in obj_cols:
        series = df[col].astype("string")
        if trim_whitespace:
            stripped = series.str.strip().str.replace(r"\s+", " ", regex=True)
            whitespace_fixed += int((stripped.fillna("") != series.fillna("")).sum())
            series = stripped
        upper_check = series.fillna("").str.upper()
        bad_mask = upper_check.isin(GENERIC_MISSING_TOKENS)
        tokens_normalized += int(bad_mask.sum())
        series = series.mask(bad_mask, pd.NA)
        df[col] = series

    # Attempt smart numeric coercion on string columns with currency/commas where >=75% parse cleanly
    coerced_numeric_cols: list[str] = []
    parsed_date_cols: list[str] = []
    for col in obj_cols:
        non_null = df[col].dropna()
        if non_null.empty:
            continue
        cleaned_num_str = non_null.astype(str).str.replace(r"[£$€,\s]", "", regex=True)
        num_probe = pd.to_numeric(cleaned_num_str, errors="coerce")
        if num_probe.notna().mean() >= 0.75:
            full_clean = df[col].astype("string").str.replace(r"[£$€,\s]", "", regex=True)
            df[col] = pd.to_numeric(full_clean, errors="coerce")
            coerced_numeric_cols.append(col)
            continue
        if "date" in col.lower() or "time" in col.lower():
            dt_probe = pd.to_datetime(non_null, errors="coerce", format="mixed")
            if dt_probe.notna().mean() >= 0.75:
                df[col] = pd.to_datetime(df[col], errors="coerce", format="mixed")
                parsed_date_cols.append(col)

    dups_removed = 0
    if drop_duplicates:
        dups_removed = int(df.duplicated().sum())
        df = df.drop_duplicates(keep="first").reset_index(drop=True)

    missing_before_impute = int(df.isna().sum().sum())
    imputed_numeric_cells = 0
    imputed_categorical_cells = 0

    for col in df.columns:
        null_count = int(df[col].isna().sum())
        if null_count == 0:
            continue
        if pd.api.types.is_numeric_dtype(df[col]):
            if numeric_impute_strategy == "mean":
                fill_val = float(df[col].mean()) if df[col].notna().any() else 0.0
            elif numeric_impute_strategy == "zero":
                fill_val = 0.0
            else:
                fill_val = float(df[col].median()) if df[col].notna().any() else 0.0
            df[col] = df[col].astype("float64").fillna(round(fill_val, 4))
            imputed_numeric_cells += null_count
        elif pd.api.types.is_datetime64_any_dtype(df[col]):
            # Forward/backward fill ordered dates, or leave explicit NaT if unrecoverable
            continue
        else:
            fill_str = categorical_fill_value
            if categorical_fill_value == "__MODE__":
                modes = df[col].dropna().mode()
                fill_str = str(modes.iloc[0]) if not modes.empty else "Unknown"
            df[col] = df[col].fillna(fill_str)
            imputed_categorical_cells += null_count

    if standardize_case in {"upper", "title", "lower"}:
        for col in df.select_dtypes(include=["object", "string"]).columns:
            if standardize_case == "upper":
                df[col] = df[col].astype(str).str.upper()
            elif standardize_case == "title":
                df[col] = df[col].astype(str).str.title()
            else:
                df[col] = df[col].astype(str).str.lower()

    summary = {
        "initial_rows": int(initial_rows),
        "initial_columns": int(initial_cols),
        "final_rows": int(len(df)),
        "duplicates_removed": dups_removed,
        "whitespace_cells_cleaned": whitespace_fixed,
        "missing_tokens_normalized": tokens_normalized,
        "coerced_numeric_columns": coerced_numeric_cols,
        "parsed_date_columns": parsed_date_cols,
        "missing_cells_before_impute": missing_before_impute,
        "imputed_numeric_cells": imputed_numeric_cells,
        "imputed_categorical_cells": imputed_categorical_cells,
        "remaining_missing_cells": int(df.isna().sum().sum()),
        "runtime_sec": round(time.perf_counter() - t0, 4),
    }
    return df, summary

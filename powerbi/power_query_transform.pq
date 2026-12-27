// ============================================================================
// Power Query (M) Automation Script for Excel Power Query & Power BI Desktop
// Mirrors the Python preprocessing pipeline directly from online_retail_raw.csv
// ============================================================================
let
    Source = Csv.Document(
        File.Contents("dataset\online_retail_raw.csv"),
        [Delimiter=",", Columns=8, Encoding=65001, QuoteStyle=QuoteStyle.Csv]
    ),
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),

    // 1. Trim whitespace and collapse extra spaces across text keys
    CleanedText = Table.TransformColumns(
        PromotedHeaders,
        {
            {"InvoiceNo", each Text.Upper(Text.Trim(_)), type text},
            {"StockCode", each Text.Upper(Text.Trim(_)), type text},
            {"Description", each Text.Trim(Text.Clean(_ ?? "")), type text},
            {"CustomerID", each Text.Trim(_ ?? ""), type text},
            {"Country", each Text.Trim(_), type text}
        }
    ),

    // 2. Remove exact duplicate line-item records
    Deduplicated = Table.Distinct(CleanedText),

    // 3. Enforce strict numeric and datetime types (en-US MM/dd/yyyy H:mm format)
    TypedColumns = Table.TransformColumnTypes(
        Deduplicated,
        {
            {"Quantity", Int64.Type},
            {"UnitPrice", type number},
            {"InvoiceDate", type datetime}
        },
        "en-US"
    ),

    // 4. Standardize country aliases (EIRE -> Ireland, RSA -> South Africa, USA -> United States)
    StandardizedCountry = Table.ReplaceValue(
        Table.ReplaceValue(
            Table.ReplaceValue(TypedColumns, "EIRE", "Ireland", Replacer.ReplaceValue, {"Country"}),
            "RSA", "South Africa", Replacer.ReplaceValue, {"Country"}
        ),
        "USA", "United States", Replacer.ReplaceValue, {"Country"}
    ),

    // 5. Handle missing CustomerID as explicit surrogate segment rather than dropping 25% of sales
    HandledGuestCustomers = Table.AddColumn(
        StandardizedCountry,
        "Customer_Clean",
        each if [CustomerID] = "" then "GUEST_UNREGISTERED" else Text.BeforeDelimiter([CustomerID], "."),
        type text
    ),

    // 6. Isolate valid merchandise sales (exclude cancellations, bad-debt 'A', <=0 price, non-SKU fees)
    NonProductCodes = {"POST", "DOT", "C2", "M", "D", "S", "B", "BANK CHARGES", "AMAZONFEE", "CRUK", "PADS"},
    FilteredValidSales = Table.SelectRows(
        HandledGuestCustomers,
        each not Text.StartsWith([InvoiceNo], "C")
            and not Text.StartsWith([InvoiceNo], "A")
            and [Quantity] > 0
            and [UnitPrice] > 0
            and not List.Contains(NonProductCodes, [StockCode])
            and not Text.StartsWith([StockCode], "GIFT_")
    ),

    // 7. Compute Line_Total and DateKey for Star-Schema relationships
    AddedLineTotal = Table.AddColumn(
        FilteredValidSales,
        "Line_Total",
        each Number.Round([Quantity] * [UnitPrice], 2),
        type number
    ),
    AddedDateKey = Table.AddColumn(
        AddedLineTotal,
        "DateKey",
        each Date.Year([InvoiceDate]) * 10000 + Date.Month([InvoiceDate]) * 100 + Date.Day([InvoiceDate]),
        Int64.Type
    )
in
    AddedDateKey

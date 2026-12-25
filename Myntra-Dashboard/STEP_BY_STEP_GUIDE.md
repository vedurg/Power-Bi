# Complete Line-by-Line Guide: Building the Myntra Sales & Product Analysis Dashboard in Power BI

This guide documents **every single step, line of code, data-cleaning rule, DAX formula, relationship, and visual setting** used to build the two-page **Myntra Sales & Product Analysis Dashboard** strictly from the dataset in `c:\POWER BI\Pr_2\Database`.

> **Generated Project Location:** `C:\Users\ASUS\.gemini\antigravity\scratch\Myntra_PowerBI_Project`  
> **Power BI Project Entry File:** `Myntra_Dashboard.pbip`  
> **Interactive Live Dataset Preview:** `preview\Myntra_Dashboard_Preview.html`

---

## Step 1: Audit the Dataset Before Loading Anything

Inspecting `c:\POWER BI\Pr_2\Database` reveals **6 CSV files**:

| File | Rows | Role in Model | Important Findings |
|---|---:|---|---|
| `myntra_orders_master.csv` | 180,000 | **Orders Fact Table** | Contains all 180,000 unique `Order_ID`s (`01-Jan-2023` to `01-May-2025`). |
| `myntra_festive_orders.csv` | 45,000 | *Do NOT append* | 100% subset of `myntra_orders_master.csv` (and overlaps ~11k rows each with summer/winter). |
| `myntra_summer_orders.csv` | 45,000 | *Do NOT append* | 100% subset of `myntra_orders_master.csv`. |
| `myntra_winter_orders.csv` | 45,000 | *Do NOT append* | 100% subset of `myntra_orders_master.csv`. |
| `myntra_product_catalog.csv` | 2,500 | **Product Dimension + Inventory** | 2,500 unique `SKU`s with `Base_Price`, `Season`, and stock columns `XS`, `S`, `M`, `L`, `XL`. |
| `myntra_web_catalog.csv` | 2,500 | **Web Rating Enrichment** | 1:1 on `SKU` with `Web_Rating` (`3.2–5.0`) and `Review_Count`. |

### Data Quality Issues Found & Fixed
1. **Mixed `Order_Date` formats in `myntra_orders_master.csv`:**
   - `174,677` rows are `YYYY-MM-DD` (e.g., `2024-11-11`)
   - `2,632` rows are `MM/DD/YYYY` (e.g., `02/18/2024`)
   - `2,691` rows are `DD-MM-YYYY` (e.g., `19-06-2023`)
   - **Fix:** Parse each row explicitly in Power Query M by inspecting `/` vs `-` position instead of using locale auto-detection (which would fail or swap day/month).
2. **Inconsistent `Brand_Name` casing and whitespace in `Orders`:**
   - Values like `" Nike "`, `"NIKE"`, `" US Polo "`, `"LEVIS"`, `" HRX "` appear alongside `"Nike"`, `"US Polo"`, `"Levis"`.
   - **Fix:** Trim whitespace and map lowercase keys to standardized brand names (`Nike`, `HRX`, `H&M`, `Zara`, `US Polo`, `Campus`, `Puma`, `Adidas`, `Roadster`, `Levis`).
3. **Duplicate `Product_Name` across different SKUs:**
   - `2,500` unique `SKU`s share `2,059` unique `Product_Name` values (384 names repeat across different brands/categories).
   - **Fix:** Join fact-to-dimension strictly on `SKU` (unique primary key), and rank Top 10 Products by `(Product_Name, Brand_Name, Category)`.
4. **Wide size columns (`XS`, `S`, `M`, `L`, `XL`):**
   - **Fix:** Unpivot those 5 columns into a normalized `Size_Inventory` table (`SKU`, `Size`, `Inventory_Units`, `Size_Sort`) so a bar chart can plot `Size` on the X-axis in proper clothing order (`XS → S → M → L → XL`).
5. **Partial final month (`May 2025`):**
   - `MAX(Order_Date)` is `2025-05-01` (only 1 day / 225 orders), whereas `Apr 2025` has a full month (`6,317` orders, `₹ 4.19 Cr`).
   - **Fix:** Compute MoM % dynamically against the **latest complete month** (`Apr-2025 vs Mar-2025`) so partial-day data never shows a misleading `-96%` drop.

---

## Step 2: Project Structure (`.pbip` + TMDL + PBIR)

Instead of a locked binary `.pbix`, the project is built in Microsoft's native **Power BI Project (`.pbip`)** format:

```text
Myntra_PowerBI_Project/
├── Myntra_Dashboard.pbip                          # Double-click in Power BI Desktop to open
├── STEP_BY_STEP_GUIDE.md                          # This guide
├── preview/
│   └── Myntra_Dashboard_Preview.html              # Interactive HTML preview from live CSVs
├── Myntra_Dashboard.SemanticModel/
│   ├── definition.pbism                           # TMDL v4.2 semantic model manifest
│   └── definition/
│       ├── database.tmdl                          # Compatibility level 1567
│       ├── model.tmdl                             # Model settings & table registry
│       ├── expressions.tmdl                       # DatabasePath Power Query parameter
│       ├── relationships.tmdl                     # Star-schema relationships
│       └── tables/
│           ├── Orders.tmdl                        # Fact table (180,000 rows)
│           ├── Product_Catalog.tmdl               # Product dimension (2,500 SKUs)
│           ├── Size_Inventory.tmdl                # Unpivoted size stock (12,500 rows)
│           ├── Date_Table.tmdl                    # DAX calendar table
│           └── _Measures.tmdl                     # Dedicated DAX measures table
└── Myntra_Dashboard.Report/
    ├── definition.pbir                            # Links report to SemanticModel
    ├── StaticResources/
    │   ├── SharedResources/BaseThemes/CY26SU11.json
    │   └── RegisteredResources/
    │       ├── Myntra_Theme.json                  # Custom colors & typography
    │       └── *.png                              # Logo, cart, rupee, calendar, nav icons
    └── definition/
        ├── version.json                           # PBIR v2.0.0
        ├── pages.json                             # Page order & active page
        ├── report.json                            # Theme & resource registration
        └── pages/
            ├── Page1_SalesOverview/               # Sales Overview visuals
            └── Page2_ProductAnalysis/             # Product Analysis visuals
```

---

## Step 3: Power Query M Transformations (Line-by-Line)

In Power BI Desktop, go to **Home → Transform data** (Power Query Editor) to configure these 4 items:

### 3.1 Parameter `DatabasePath`
1. **Home → Manage Parameters → New Parameter**.
2. Name: `DatabasePath`, Type: `Text`, Current Value: `C:\POWER BI\Pr_2\Database`.

```powerquery
"C:\POWER BI\Pr_2\Database" meta [IsParameterQuery=true, Type="Text", IsParameterQueryRequired=true]
```

### 3.2 `Orders` Query (`myntra_orders_master.csv`)
```powerquery
let
    // 1. Load master orders CSV using UTF-8 encoding (65001)
    Source = Csv.Document(File.Contents(DatabasePath & "\myntra_orders_master.csv"), [Delimiter=",", Columns=18, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    // 2. Promote first row to column headers
    PromotedHeaders = Table.PromoteHeaders(Source, [PromoteAllScalars=true]),
    // 3. Trim whitespace and standardize inconsistent Brand_Name casing
    CleanBrand = Table.TransformColumns(PromotedHeaders, {
        {"Brand_Name", each let t = Text.Trim(_), l = Text.Lower(t) in
            if l = "nike" then "Nike"
            else if l = "hrx" then "HRX"
            else if l = "h&m" then "H&M"
            else if l = "zara" then "Zara"
            else if l = "us polo" then "US Polo"
            else if l = "campus" then "Campus"
            else if l = "puma" then "Puma"
            else if l = "adidas" then "Adidas"
            else if l = "roadster" then "Roadster"
            else if l = "levis" then "Levis"
            else Text.Proper(t), type text},
        {"Category", Text.Trim, type text},
        {"City_Tier", Text.Trim, type text},
        {"Order_Status", Text.Trim, type text}
    }),
    // 4. Parse all 3 mixed date formats explicitly without locale errors
    ParseMixedOrderDate = Table.TransformColumns(CleanBrand, {
        {"Order_Date", each let s = Text.Trim(_) in
            if Text.Contains(s, "/") then Date.FromText(s, [Format="MM/dd/yyyy", Culture="en-US"])
            else if Text.PositionOf(s, "-") = 4 then Date.FromText(s, [Format="yyyy-MM-dd", Culture="en-US"])
            else Date.FromText(s, [Format="dd-MM-yyyy", Culture="en-US"]), type date},
        {"Delivered_Date", each Date.FromText(Text.Trim(_), [Format="yyyy-MM-dd", Culture="en-US"]), type date}
    }),
    // 5. Assign numeric and text types
    TypedColumns = Table.TransformColumnTypes(ParseMixedOrderDate, {
        {"Order_ID", type text}, {"SKU", type text}, {"Product_Name", type text},
        {"Gender", type text}, {"City", type text}, {"Return_Flag", type text},
        {"Quantity", Int64.Type}, {"Selling_Price", type number},
        {"Gross_Merchandise_Value", type number}, {"Discount", type number},
        {"Net_Revenue", type number}, {"Payment_Mode", type text}
    }),
    // 6. Add Delivery_Days helper column
    AddDeliveryDays = Table.AddColumn(TypedColumns, "Delivery_Days", each Duration.Days([Delivered_Date] - [Order_Date]), Int64.Type)
in
    AddDeliveryDays
```

### 3.3 `Product_Catalog` Query (`myntra_product_catalog.csv` + `myntra_web_catalog.csv`)
```powerquery
let
    ProdSrc = Csv.Document(File.Contents(DatabasePath & "\myntra_product_catalog.csv"), [Delimiter=",", Columns=12, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    ProdHeaders = Table.PromoteHeaders(ProdSrc, [PromoteAllScalars=true]),
    ProdTypes = Table.TransformColumnTypes(ProdHeaders, {
        {"SKU", type text}, {"Brand_Name", type text}, {"Gender", type text},
        {"Category", type text}, {"Product_Name", type text}, {"Base_Price", type number},
        {"XS", Int64.Type}, {"S", Int64.Type}, {"M", Int64.Type}, {"L", Int64.Type}, {"XL", Int64.Type},
        {"Season", type text}
    }),
    // Load Web Catalog and Left-Join ratings/reviews by SKU
    WebSrc = Csv.Document(File.Contents(DatabasePath & "\myntra_web_catalog.csv"), [Delimiter=",", Columns=6, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    WebHeaders = Table.PromoteHeaders(WebSrc, [PromoteAllScalars=true]),
    WebTrim = Table.SelectColumns(WebHeaders, {"SKU", "Web_Rating", "Review_Count"}),
    WebTypes = Table.TransformColumnTypes(WebTrim, {{"SKU", type text}, {"Web_Rating", type number}, {"Review_Count", Int64.Type}}),
    Merged = Table.NestedJoin(ProdTypes, {"SKU"}, WebTypes, {"SKU"}, "WebData", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "WebData", {"Web_Rating", "Review_Count"}, {"Web_Rating", "Review_Count"}),
    // Total stock per SKU and grouped category for clean Donut chart
    AddTotalStock = Table.AddColumn(Expanded, "Total_Stock", each [XS] + [S] + [M] + [L] + [XL], Int64.Type),
    AddCatGroup = Table.AddColumn(AddTotalStock, "Category_Group", each if List.Contains({"Kids Wear", "School Shoes", "Face Wash", "Lipstick"}, [Category]) then [Category] else "Others", type text),
    DropRawSizes = Table.RemoveColumns(AddCatGroup, {"XS", "S", "M", "L", "XL"})
in
    DropRawSizes
```

### 3.4 `Size_Inventory` Query (Unpivoted Stock by Size)
```powerquery
let
    ProdSrc = Csv.Document(File.Contents(DatabasePath & "\myntra_product_catalog.csv"), [Delimiter=",", Columns=12, Encoding=65001, QuoteStyle=QuoteStyle.None]),
    ProdHeaders = Table.PromoteHeaders(ProdSrc, [PromoteAllScalars=true]),
    SelectSizes = Table.SelectColumns(ProdHeaders, {"SKU", "XS", "S", "M", "L", "XL"}),
    Unpivoted = Table.UnpivotOtherColumns(SelectSizes, {"SKU"}, "Size", "Inventory_Units"),
    Typed = Table.TransformColumnTypes(Unpivoted, {{"SKU", type text}, {"Size", type text}, {"Inventory_Units", Int64.Type}}),
    AddSort = Table.AddColumn(Typed, "Size_Sort", each
        if [Size] = "XS" then 1
        else if [Size] = "S" then 2
        else if [Size] = "M" then 3
        else if [Size] = "L" then 4
        else 5, Int64.Type)
in
    AddSort
```

---

## Step 4: Star Schema Data Model & Relationships

In **Model View**, configure these three **Many-to-One (`*:1`), Single-Direction** relationships:

1. `Orders[SKU]` → `Product_Catalog[SKU]`
2. `Size_Inventory[SKU]` → `Product_Catalog[SKU]`
3. `Orders[Order_Date]` → `Date_Table[Date]`

### Modeling Best Practices Applied
- **Hide duplicate dimension columns on `Orders`:** Hide `Orders[Brand_Name]`, `Orders[Category]`, `Orders[Product_Name]`, and `Orders[Gender]` so every slicer and chart uses `Product_Catalog`. Because `Product_Catalog` filters both `Orders` and `Size_Inventory`, selecting a Brand or Category updates both Sales and Inventory visuals simultaneously.
- **Sort by Column:**
  - Select `Size_Inventory[Size]` → **Sort by column** → `Size_Sort` (`XS, S, M, L, XL`).
  - Select `Date_Table[Month_Name]` → **Sort by column** → `Month_Num`.
  - Select `Date_Table[Month_Year]` → **Sort by column** → `Month_Year_Sort`.

---

## Step 5: Calculated Date Table & DAX Measures (Line-by-Line)

### 5.1 Calculated Table: `Date_Table`
Go to **Modeling → New table**:
```dax
Date_Table =
ADDCOLUMNS(
    CALENDAR(MIN(Orders[Order_Date]), MAX(Orders[Order_Date])),
    "Year", YEAR([Date]),
    "Month_Num", MONTH([Date]),
    "Month_Name", FORMAT([Date], "MMM"),
    "Month_Year", FORMAT([Date], "MMM-yyyy"),
    "Month_Year_Sort", YEAR([Date]) * 100 + MONTH([Date]),
    "Quarter", "Q" & FORMAT([Date], "Q")
)
```

### 5.2 Dedicated `_Measures` Table
Create a blank measure container via **Modeling → New table**: `_Measures = ROW("_", 1)` (hide column `_`), then add each measure:

```dax
// 1. Core Volume & Revenue KPIs
Total Orders = COUNTROWS(Orders)
// Format: #,##0

Total Revenue = SUM(Orders[Net_Revenue])
// Format: ₹ #,##,##0

Total Revenue Cr = DIVIDE([Total Revenue], 10000000)
// Format: "₹ "0.00" Cr"

Total GMV Cr = DIVIDE(SUM(Orders[Gross_Merchandise_Value]), 10000000)
// Format: "₹ "0.00" Cr"

Total Products = DISTINCTCOUNT(Product_Catalog[SKU])
// Format: #,##0

Total Inventory Units = SUM(Size_Inventory[Inventory_Units])
// Format: #,##0

Average Order Value = DIVIDE([Total Revenue], [Total Orders])
// Format: ₹ #,##,##0

Return Rate % = DIVIDE(CALCULATE(COUNTROWS(Orders), Orders[Return_Flag] = "Yes"), [Total Orders])
// Format: 0.0%
```

```dax
// 2. Dynamic Header Date Stamp
Data As Of Label =
"Data as of: " & FORMAT(CALCULATE(MAX(Orders[Order_Date]), ALL(Orders)), "dd-MMM-yyyy")
```

```dax
// 3. Dynamic Month-over-Month KPI Subtitles (latest complete month vs prior month)
Orders MoM Label =
VAR MaxD = CALCULATE(MAX(Orders[Order_Date]), ALLSELECTED(Orders))
VAR LatestFullEnd = IF(MaxD = EOMONTH(MaxD, 0), MaxD, EOMONTH(MaxD, -1))
VAR LatestFullStart = DATE(YEAR(LatestFullEnd), MONTH(LatestFullEnd), 1)
VAR PrevEnd = EOMONTH(LatestFullEnd, -1)
VAR PrevStart = DATE(YEAR(PrevEnd), MONTH(PrevEnd), 1)
VAR CurrOrders = CALCULATE([Total Orders], DATESBETWEEN(Date_Table[Date], LatestFullStart, LatestFullEnd))
VAR PrevOrders = CALCULATE([Total Orders], DATESBETWEEN(Date_Table[Date], PrevStart, PrevEnd))
VAR Pct = DIVIDE(CurrOrders - PrevOrders, PrevOrders)
VAR Arrow = IF(Pct >= 0, "▲ ", "▼ ")
RETURN
IF(ISBLANK(PrevOrders), BLANK(), FORMAT(LatestFullEnd, "MMM-yyyy") & " vs " & FORMAT(PrevEnd, "MMM") & ": " & Arrow & FORMAT(ABS(Pct), "0.0%"))

Revenue MoM Label =
VAR MaxD = CALCULATE(MAX(Orders[Order_Date]), ALLSELECTED(Orders))
VAR LatestFullEnd = IF(MaxD = EOMONTH(MaxD, 0), MaxD, EOMONTH(MaxD, -1))
VAR LatestFullStart = DATE(YEAR(LatestFullEnd), MONTH(LatestFullEnd), 1)
VAR PrevEnd = EOMONTH(LatestFullEnd, -1)
VAR PrevStart = DATE(YEAR(PrevEnd), MONTH(PrevEnd), 1)
VAR CurrRev = CALCULATE([Total Revenue], DATESBETWEEN(Date_Table[Date], LatestFullStart, LatestFullEnd))
VAR PrevRev = CALCULATE([Total Revenue], DATESBETWEEN(Date_Table[Date], PrevStart, PrevEnd))
VAR Pct = DIVIDE(CurrRev - PrevRev, PrevRev)
VAR Arrow = IF(Pct >= 0, "▲ ", "▼ ")
RETURN
IF(ISBLANK(PrevRev), BLANK(), FORMAT(LatestFullEnd, "MMM-yyyy") & " vs " & FORMAT(PrevEnd, "MMM") & ": " & Arrow & FORMAT(ABS(Pct), "0.0%"))
```

```dax
// 4. Dynamic Top 10 Products Filter Measures (automatically omit rank > 10 rows)
Top 10 Revenue =
VAR CurrentRev = [Total Revenue]
VAR RankVal =
    RANKX(
        ALLSELECTED(Product_Catalog[Product_Name], Product_Catalog[Brand_Name], Product_Catalog[Category]),
        [Total Revenue],
        ,
        DESC,
        Dense
    )
RETURN
IF(RankVal <= 10 && NOT ISBLANK(CurrentRev), CurrentRev)
// Format: ₹ #,##,##0

Top 10 Orders =
IF(NOT ISBLANK([Top 10 Revenue]), [Total Orders])
// Format: #,##0
```

---

## Step 6: Custom Theme & Layout Shell

### 6.1 Color Palette (`Myntra_Theme.json`)
- **Canvas Background:** `#F3F5F9` (Light cool gray)
- **Header & Left Nav Rail:** `#0E1730` (Deep navy)
- **Active Nav / Purple Accent:** `#6D1ED4` & `#5B12B4`
- **Green Accent (Revenue / Delivered):** `#348B22`
- **Blue Accent (Category / City Tier / Shipped):** `#0F62FE` / `#0E5CD6`
- **Orange Accent (Brand / Tier 2 / Returned):** `#EE7611`
- **Teal Accent (Size Inventory):** `#007B7F`
- **Crimson Accent (Cancelled):** `#C82829`

### 6.2 Shared Shell Elements (`1280 × 720` Canvas)
1. **Left Navigation Rail:** Rectangle shape (`0, 0`, `76 × 720`, fill `#0E1730`).
2. **Top Header Bar:** Rectangle shape (`0, 0`, `1280 × 64`, fill `#0E1730`).
3. **Header Left:** Myntra M logo image + `"Myntra"` textbox (`18pt`, bold, white).
4. **Header Center:** Page icon + `"SALES OVERVIEW"` (Page 1) or `"PRODUCT ANALYSIS"` (Page 2) (`20pt`, bold, white).
5. **Header Right:** Calendar icon + Card visual bound to `[Data As Of Label]` (`Data as of: 01-May-2025`).
6. **Navigation Buttons:** `Action → Page navigation` pointing to `Page1_SalesOverview` and `Page2_ProductAnalysis`. Highlight the active page button with `#6D1ED4`.

---

## Step 7: Building Page 1 — `SALES OVERVIEW`

| Area | Visual Type | Fields Used | Key Formatting | Expected Unfiltered Value |
|---|---|---|---|---|
| Left Column (Top) | **Slicer** | `Product_Catalog[Brand_Name]` | Vertical list, Select All ON | 10 Brands |
| Left Column (Mid) | **Slicer** | `Product_Catalog[Category]` | Vertical list, Select All ON | 13 Categories |
| Left Column (Bot) | **Slicer** | `Orders[City_Tier]` | Vertical list, Select All ON | Tier 1, Tier 2, Tier 3 |
| Top Card 1 | **Card + Area Chart** | `[Total Orders]`, `[Orders MoM Label]`, `Date_Table[Month_Year]` | Purple `#6D1ED4` value, Cart badge, Sparkline with axes OFF | **180,000** (`Apr-2025 vs Mar: ▼ 4.8%`) |
| Top Card 2 | **Card + Area Chart** | `[Total Revenue Cr]`, `[Revenue MoM Label]`, `Date_Table[Month_Year]` | Green `#348B22` value, `₹` badge, Sparkline with axes OFF | **₹ 118.90 Cr** (`Apr-2025 vs Mar: ▼ 3.2%`) |
| Top Card 3 | **Donut Chart** | Legend: `Orders[City_Tier]`, Values: `[Total Orders]` | Blue `Tier 1`, Orange `Tier 2`, Green `Tier 3`, % labels | Tier 2: 50.0%, Tier 1: 37.5%, Tier 3: 12.6% |
| Bottom Left | **Clustered Column Chart** | X: `Product_Catalog[Category]`, Y: `[Total Orders]` | Blue `#0F62FE`, Sort Descending, Data labels ON | Kids Wear (23.9K) → Handbags (9.4K) |
| Bottom Right | **Clustered Bar Chart** | Y: `Product_Catalog[Brand_Name]`, X: `[Total Orders]` | Orange `#EE7611`, Sort Descending, Data labels ON | Nike (19.6K) → Levis (17.0K) |

---

## Step 8: Building Page 2 — `PRODUCT ANALYSIS`

| Area | Visual Type | Fields Used | Key Formatting | Expected Unfiltered Value |
|---|---|---|---|---|
| Top Row 1 | **Donut + Card** | `Product_Catalog[Category_Group]`, `[Total Products]` | 5 slices (Top 4 + Others) + Card below | **2,500** SKUs |
| Top Row 2 | **Clustered Column Chart** | X: `Size_Inventory[Size]`, Y: `[Total Inventory Units]` | Teal `#007B7F`, Sort Ascending by `Size_Sort` | XS 250.3K, S 372.1K, M 497.4K, L 376.7K, XL 248.9K |
| Top Row 3 | **Clustered Bar Chart** | Y: `Product_Catalog[Brand_Name]`, X: `[Total Revenue Cr]` | Purple `#6D1ED4`, Sort Descending | Nike `₹ 13.32 Cr` → Campus `₹ 10.96 Cr` |
| Top Row 4 | **Clustered Column Chart** | X: `Orders[City_Tier]`, Y: `[Total Revenue Cr]` | Blue `#0E5CD6`, Data labels ON | Tier 2 `₹ 59.33 Cr`, Tier 1 `₹ 44.64 Cr`, Tier 3 `₹ 14.93 Cr` |
| Bottom Left | **Table + Button** | `Product_Name`, `Brand_Name`, `Category`, `[Top 10 Orders]`, `[Top 10 Revenue]` | Purple header `#5B12B4`, white bold text, sorted desc; `← Back to Page 1` button (`Page navigation`) | #1 `Face Wash Product 17` (`₹ 19,61,809`) |
| Bottom Right | **Donut + Card** | `Orders[Order_Status]`, `[Total Orders]` | Delivered Green, Shipped Blue, Returned Orange, Cancelled Red + Total Orders card | **180,000** (~25% each status) |

---

## Step 9: Open, Refresh & Save as `.pbix` in Power BI Desktop

1. Open **Power BI Desktop** and open:
   `C:\Users\ASUS\.gemini\antigravity\scratch\Myntra_PowerBI_Project\Myntra_Dashboard.pbip`
2. If prompted on first load about data source privacy or refreshing external CSVs, click **Refresh** on the **Home** ribbon (all CSV paths point to `C:\POWER BI\Pr_2\Database`).
3. Verify the headline numbers match:
   - **Total Orders:** `180,000`
   - **Total Revenue:** `₹ 118.90 Cr`
   - **Total Products:** `2,500`
   - **Data as of:** `01-May-2025`
4. *(Optional)* To save a single-file binary workbook, go to **File → Save As** and choose **Power BI Desktop Files (`*.pbix`)**.

# PowerBI_IU1
Power BI dashboard
# Interactive Sales Dashboard — Power BI Build Guide

## Files and scope

| File | Use |
|---|---|
| `PowerBI_Sales_Dataset.csv` | Sales fact table, imported as **SalesData** |
| `PowerBI_Date_Dimension.csv` | Missing-value-free calendar, imported as **Calendar** and marked as the date table |
| `PowerBI_Sales_Dashboard.xlsx` | Optional Excel copy with **SalesData**, **Calendar**, **README**, **QA_Totals**, and **DAX_Measures** sheets |
| `PowerBI_Build_Guide.md` | This guide, including report layouts and verification totals |

The dataset is entirely fictional, spans **2024-01-01 through 2025-12-31**, and contains **1,500 unique orders**. All amounts are **Indian rupees (INR)**. It is for learning, not real business reporting.

You will need Power BI Desktop on Windows. Build this locally in a new report; save it as a new `.pbix` file. The CSVs have no missing values, and each order has exactly one row, so you should not need to clean or reshape the data.

For the **Excel import** route, use **Get data → Excel workbook**, select the workbook, and in the Navigator choose **SalesData** and **Calendar**. Choose the objects whose data preview shows the expected field names and 1,500/731 rows. If a worksheet/table choice is offered, the **SalesData** and **Calendar** tables are the intended import objects. The alternative CSV route below is deterministic; either import route must result in exactly 1,500 sales rows and 731 calendar rows.

## Build plan

1. Import the sales and calendar tables and set their data types.
2. Create only the Calendar-to-Sales date relationship.
3. Set the date-hierarchy/sorting options and create the DAX measures.
4. Build three report pages: **Sales Overview**, **Marketing Overview**, and **HR Overview**.
5. Add slicers only where the layouts below specify them; set up cross-highlighting/filtering, drill-down, and tooltips.
6. Validate the unfiltered totals and the North-region interaction test at the end.

## 1. Import and inspect

1. Open **Power BI Desktop → Home → Get data → Text/CSV**.
2. Select `PowerBI_Sales_Dataset.csv`. Preview it, confirm the header row and **1,500 rows**, then click **Load**. In **Data** view, the table should be **SalesData**. If it is named differently, right-click the table in **Data** pane and rename it to **SalesData** before using the DAX below.
3. Import `PowerBI_Date_Dimension.csv` by the same route. Rename that table to **Calendar** if necessary. It must have **731 rows**, beginning `2024-01-01` and ending `2025-12-31`.
4. Do not import `QA_Totals` or `DAX_Measures` into the report model; they are documentation/validation sheets only.
5. In **Data** view, select each column and set the type from **Column tools → Data type**. To change several columns in one go, use **Model view**, select them with Ctrl, then use **Properties**.

### SalesData types

| Columns | Type / format |
|---|---|
| `OrderDate` | Date, not Date/Time |
| `Quantity`, `DiscountPct` | `Quantity`: Whole number; `DiscountPct`: Decimal number, then **Percentage** with 2 decimals |
| `UnitPrice`, `UnitCost`, `GrossSales`, `NetSales`, `TotalCost`, `Profit` | Decimal number; currency **₹** and 2 decimal places |
| All other columns | Text |

Do **not** type or edit individual cells. Select the whole column before changing its type. In particular, verify that `NetSales` and `Profit` did not remain Text.

For `SalesData[OrderID]`, `Quantity`, and `OrderDate`, leave **Summarize by** as the appropriate default or **Don't summarize** if offered; the measures below will define the intended aggregations explicitly.

### Calendar types

| Columns | Type / format |
|---|---|
| `Date` | Date, not Date/Time |
| `Year`, `MonthNumber` | Whole number |
| `Quarter`, `Month`, `YearMonth` | Text |

### Set the date table and month ordering

1. In **Data** view, select the **Calendar** table.
2. Open **Table tools → Mark as date table → Mark as date table**.
3. Choose **Date** in the dialog and confirm. This enables the time-intelligence measure used below.
4. Still in **Data** view, select **Calendar[Month]**.
5. Choose **Column tools → Sort by column → MonthNumber**.
6. Sort `YearMonth` by its default lexical order (`2024-01`, `2024-02`, ...); do not sort it by `MonthNumber`.

The calendar is intentionally complete; do not replace it with a calendar made from `SalesData[OrderDate]` or an incomplete DAX calendar.

## 2. Model view

1. Open **Model view**. Find **Calendar** and **SalesData**.
2. Drag **Calendar[Date]** onto **SalesData[OrderDate]** if the relationship was not auto-detected.
3. In **Edit relationship**, choose:
   - Cardinality: **Many to one (*:1)** — SalesData is the many side, Calendar the one side.
   - Cross filter direction: **Single**.
   - Make this relationship active: **Yes**.
4. There should be exactly **one** active relationship: **Calendar[Date] (1) → SalesData[OrderDate] (*)**. There must be no direct relationship between the other columns, no many-to-many relationship, and no bidirectional filter.

Calendar will now filter SalesData. Category, Region, State, City, Product, Salesperson, CustomerSegment, and SalesChannel remain on SalesData; no additional dimension tables are necessary for this exercise.

## 3. Create and format measures

Open **Data view**. Use **Home → New measure** (or right-click **SalesData → New measure**), then enter each expression exactly, including the table names. These are **measures**, not calculated columns. Add them to **SalesData**, not Calendar.

```DAX
NetSales = SUM ( SalesData[NetSales] )
```

```DAX
GrossSales = SUM ( SalesData[GrossSales] )
```

```DAX
TotalCost = SUM ( SalesData[TotalCost] )
```

```DAX
Profit = SUM ( SalesData[Profit] )
```

```DAX
ProfitMarginPct = DIVIDE ( [Profit], [NetSales] )
```

```DAX
TotalQuantity = SUM ( SalesData[Quantity] )
```

```DAX
TotalOrders = DISTINCTCOUNT ( SalesData[OrderID] )
```

```DAX
AverageOrderValue = DIVIDE ( [NetSales], [TotalOrders] )
```

```DAX
NetSalesLY = CALCULATE ( [NetSales], SAMEPERIODLASTYEAR ( Calendar[Date] ) )
```

```DAX
NetSalesYoYPct = DIVIDE ( [NetSales] - [NetSalesLY], [NetSalesLY] )
```

```DAX
AverageDiscountPct = AVERAGE ( SalesData[DiscountPct] )
```

To save typing, the same formulas are listed on the workbook's **DAX_Measures** sheet.

Select each measure in **Data** view, then use **Measure tools**:

- `NetSales`, `GrossSales`, `TotalCost`, `Profit`, `NetSalesLY`, `AverageOrderValue`: **Currency**, **₹**, 2 decimal places. Use **Millions** display units for KPI cards if you prefer a compact display, stating the units in the title.
- `ProfitMarginPct`, `NetSalesYoYPct`, `AverageDiscountPct`: **Percentage**, 2 decimals.
- `TotalQuantity`, `TotalOrders`: **Whole number**, thousands separator on.

The `CV` (coefficient of variation) column often taught in this exercise is a **column tooltip**, not one of these DAX measures; it means the current value will differ as you hover over the visual. It is not a separate statistical metric to create.

Do not sum a field directly in a visual when a corresponding measure exists. Using the measures makes the model reusable and lets you validate the outputs.

## 4. Common report-page settings

For each page, use **Format page → Canvas background** and a light neutral background. Keep the layout aligned and readable; the suggested 16:9 canvas is available under **Format page → Canvas settings → Type → 16:9**.

Add a **Text box** title at the top of each page using the page names below. Add a small subtitle such as **Fictional learning data | 2024–2025 | INR** so viewers know it is synthetic.

### Interaction behavior

For every chart on a page, select it, go to **Format → Edit interactions**, then click each slicer on that page and set it to **Filter**. For charts and KPI cards, make sure the **Filter** icon is active. Keep cross-highlighting between ordinary charts unless you explicitly want full filtering of the other visuals.

Slicer selections affect cards as well as charts; this is how you test interactivity. No filters are needed on the Sales Overview page, other than the explicitly listed Year slicer.

### Choosing fields

The **Data** pane field wells in the **Visualizations** pane determine how Power BI displays a visual. Fields go only into the specified wells. Do not add `OrderID`, `OrderDate`, numeric cost/price columns, or other fields just because they exist.

## 5. Page 1 — Sales Overview

Add and name this page **Sales Overview**.

Slicer:
- **Year** slicer: field `Calendar[Year]`. Set **Selection controls → Single select = Off** so both years can be selected. Its numeric range is only **2024–2025**.

Top KPI cards (use **Card** visuals):

| Card | Value field |
|---|---|
| Net Sales | `NetSales` |
| Gross Sales | `GrossSales` |
| Profit | `Profit` |
| Profit Margin | `ProfitMarginPct` |
| Total Orders | `TotalOrders` |
| Total Quantity | `TotalQuantity` |

Charts:

| Visual | Axis / row | Value / column |
|---|---|---|
| **Clustered column chart**: Net Sales by Category | X-axis: `SalesData[Category]` | Y-axis: `NetSales` |
| **Clustered bar chart**: Profit by Product | Y-axis: `SalesData[Product]` | X-axis: `Profit` |
| **Line chart**: Net Sales by YearMonth | X-axis: `Calendar[YearMonth]` | Y-axis: `NetSales` |
| **Donut chart**: Net Sales by Region | Legend: `SalesData[Region]` | Values: `NetSales` |
| **Table**: Product performance | Columns: `SalesData[Product]`, `NetSales`, `Profit`, `ProfitMarginPct`, `TotalOrders` | No extra calculated columns |

The table should include its total row but should not show raw individual order rows on this overview page. Use a sort by **NetSales descending** via the table header. If desired, use **Format visual → Cell elements → Data bars** on `NetSales` in that table only.

Useful tooltip fields for the charts are `Profit` and `ProfitMarginPct`; keep currency and percentage formatting from the measures.

The YearMonth chart must use **Calendar[YearMonth]**, not `OrderDate` or `Calendar[Date]` directly: this avoids a misleading continuous hierarchy and makes sort order deterministic. If you use a different date visual, open its X-axis hierarchy and select **YearMonth** rather than descending to the raw dates.

## 6. Page 2 — Marketing Overview

Add this page and create:

Slicers:
- `SalesData[Region]`
- `SalesData[CustomerSegment]`

KPI cards:
- `NetSales`
- `Profit`
- `ProfitMarginPct`
- `TotalOrders`
- `AverageOrderValue`
- `AverageDiscountPct`

Charts:

| Visual | Field wells |
|---|---|
| **Stacked bar chart**: Net Sales by Sales Channel | Y-axis: `SalesData[SalesChannel]`; X-axis: `NetSales`; Legend: none |
| **Clustered column chart**: Net Sales by Region | X-axis: `SalesData[Region]`; Y-axis: `NetSales` |
| **Donut chart**: Net Sales by Customer Segment | Legend: `SalesData[CustomerSegment]`; Values: `NetSales` |
| **Matrix**: Product × Region | Rows: `SalesData[Product]`; Columns: `SalesData[Region]`; Values: `NetSales` (optional additional value: `Profit`) |

For the two card-style margin/YoY metrics, retain the percentage formatting. If a card appears as `21%` rather than `21.07%`, change its measure's decimal places in **Measure tools**, not by changing the underlying data.

## 7. Page 3 — HR Overview

Add this page and create:

Slicers:
- `SalesData[Region]`
- `SalesData[SalesChannel]`

KPI cards:
- `NetSales`
- `Profit`
- `ProfitMarginPct`
- `TotalOrders`
- `TotalQuantity`
- `AverageOrderValue`

Charts:

| Visual | Field wells |
|---|---|
| **Clustered bar chart**: Net Sales by Salesperson | Y-axis: `SalesData[Salesperson]`; X-axis: `NetSales` |
| **Clustered column chart**: Net Sales by City | X-axis: `SalesData[City]`; Y-axis: `NetSales` |
| **Line chart**: Net Sales by Month (all years) | X-axis: `Calendar[Month]`; Y-axis: `NetSales`; optionally add `Calendar[Year]` as Legend to separate 2024 and 2025 |

For the month trend, confirm **Calendar[Month]** is sorted by **MonthNumber**. If you skip this, months appear alphabetically and the trend is wrong. If you add Year to the legend, this visual shows two years; this is intentional for comparison, and you should disclose the combination in the title.

Detailed table, with **OrderID** not summarized:

- Columns: `SalesData[OrderID]`, `SalesData[OrderDate]`, `SalesData[Product]`, `SalesData[City]`, `SalesData[Salesperson]`, `NetSales`, `Profit`, `SalesData[Quantity]`.
- Ensure `OrderID` displays as **Don't summarize** (right-click its field in the Values well → **Don't summarize**).
- If Power BI shows an early 1900 date for `OrderDate`, its column type is wrong; return to **Data view** and correct **OrderDate** from Whole number to Date.

On this detailed table, via **Format visual → Cell elements**, enable **Data bars** for `NetSales` and a **color scale** for `Profit`. If you choose icon-based formatting, do not use icons or scales that suggest negative Profit is positive; negative values must remain visible and interpretable.

## 8. Layout, accessibility, and navigation

- Use a consistent style: dark navy titles, white cards, light grey page background, and a limited set of chart colors. Do not use red and green together as the only meaning-bearing distinction.
- Keep titles explicit: **Net Sales by Region**, **Profit by Product**， **Profit Margin (%)**, etc. Currency is INR; units label quantity cards.
- Align visuals with **Format → Align → Align top/left** and **Distribute horizontally/vertically**.
- Give charts descriptive alt text under **Format visual → General → Alt text**.
- Add **Buttons** or text for page navigation only if desired. A hidden navigation pane or bookmark is not necessary for this exercise; do not hide the slicers or require bookmarks for the basic dashboard to work.
- Keep legends visible only when they carry information. Turn off unnecessary background shadows and decorative images.
- Use **View → Selection** to check layering; keep slicers and KPI cards above charts.

## 9. Verification: unfiltered totals

Clear all slicers and selections on every page before testing these values. The small apparent difference between exact totals and a card showing millions is only display-unit rounding; inspect the underlying tooltip/value where needed.

| Measure | Exact value | Display |
|---|---:|---|
| Net Sales | 71,181,475.00 | ₹71.18M if millions display units |
| Gross Sales | 78,878,000.00 | ₹78.88M if millions display units |
| Total Cost | 56,185,100.00 | ₹56.19M if millions display units |
| Profit | 14,996,375.00 | ₹15.00M if millions display units |
| Profit Margin | 0.2106780591 | 21.07% when rounded to 2 decimals |
| Total Quantity | 3,363 | units |
| Total Orders | 1,500 | orders |
| Average Order Value | 47,454.32 (rounded from 47,454.3167) | INR |

These are also recorded on the **QA_Totals** workbook sheet. If your unfiltered values differ, check whether a slicer still has a selection, whether a visual field was set to Count instead of Sum, whether the date relationship is wrong, whether numeric columns imported as Text, or whether an unintended filter was applied.

## 10. Verification: interaction test

On either Marketing or HR Overview:

1. Clear every other filter/slicer selection first.
2. Select only **Region = North** on that page.
3. The Net Sales, Profit, Margin, Quantity, and Orders cards should change to:

| Metric | Expected |
|---|---:|
| Net Sales | ₹17,000,975.00 |
| Profit | ₹3,602,025.00 |
| Profit Margin | 21.18716721% → **21.19%** at 2 decimal places |
| Quantity | **820** units |
| Orders | **363** |

4. The non-Rupee counts should also update. If the cards remain unchanged, edit interactions on that slicer and enable filtering for those visuals.
5. Clear the Region filter and confirm the original totals return.

The interaction test is not a claim about real business performance; it is a fixed synthetic-data checksum.

## 11. Finishing touches

- Add a short report note stating that the data is fictional and contains Indian regional labels.
- Use **View → Sync slicers** only if you deliberately want the same filter on multiple pages. Otherwise, keep slicers local to each page for this exercise.
- Save frequently as `Sales_Dashboard_Learning.pbix`, separate from the CSVs.
- **File → Save** saves the report; **Export → Export to PDF** creates a static copy, not an interactive dashboard.
- If publishing to the Power BI service, be aware that you may need a work/school account and appropriate workspace permissions; the local report does not require publishing.

# Superstore Sales Dashboard - Excel Analytics Project

A comprehensive Excel-based analytics dashboard showcasing advanced data analysis, visualization, and formula techniques using retail superstore data.

##CB  Table of Contents

- [Project Overview](#project-overview)
- [Workbook Structure](#workbook-structure)
  - [1. Sales Dashboard](#1-sales-dashboard-main-view)
  - [2. Search (Order Lookup System)](#2-search-order-lookup-system)
  - [3. Summary Table (Regional Performance)](#3-summary-table-regional-performance)
  - [4. Loss Leaders (Bottom Performers)](#4-loss-leaders-bottom-performers)
  - [5. Profit Margin Heatmap](#5-profit-margin-heatmap)
  - [6. Monthly & Yearly Sale Trends](#6-monthly--yearly-sale-trends)
  - [7. Shipping Method (Profit Analysis)](#7-shipping-method-profit-analysis)
- [Key Excel Techniques Demonstrated](#key-excel-techniques-demonstrated)
- [Key Business Insights](#key-business-insights)
- [Conclusion](#conclusion)

---

## Project Overview

This project demonstrates proficiency in Excel data analysis through a multi-sheet dashboard analyzing sales performance, returns, profit margins, and regional trends across a fictional superstore. The workbook contains 9,994 order records spanning 2014-2017 with advanced formulas, pivot tables, and interactive components.

## Workbook Structure

### 1. **Sales Dashboard** (Main View)
The primary dashboard interface providing high-level KPIs and visualizations.

![Dashboard Overview](/images/Recording%202026-02-01%20233647.gif)

**Overview:**
The interactive dashboard provides a comprehensive 4-year (2014-2017) business snapshot with real-time filtering capabilities via the **Segment Slicer** (Consumer/Corporate/Home Office).

**Key Performance Indicators:**
- **Total Sales:** $2,297,201
- **Total Profit:** $286,397
- **Total Orders:** 9,994
- **Overall Profit Margin:** ~12.5%

**Visual Components:**

1. **Sales Over Time (Left Chart)** - Monthly trend analysis showing:
   - Seasonal patterns with November-December peaks
   - Year-over-year growth visible across all quarters
   - Interactive tooltips displaying exact values (shown: Nov 2015 = $75,973)

2. **Sales & Profit Margin Per Region (Right Chart)** - Dual-axis combo chart revealing:
   - **West** dominates with $725,458 in sales (highest volume)
   - **East** shows strong performance at $678,781
   - **Central** region struggles with negative profit margin (-9%)
   - Profit margins range from -9% to 19%, indicating significant regional performance variance

3. **Category Profit Cards (Bottom)** - At-a-glance profit breakdown:
   - **Technology:** $145,455 (highest contributor)
   - **Office Supplies:** $122,491 (consistent performer)
   - **Furniture:** $18,451 (lowest profitability)

**Dashboard Strengths:**
- Clean, professional design with blue color scheme
- Interactive filtering for segment-specific analysis
- Clear visual hierarchy with KPIs prominently displayed
- Combination of charts provides both temporal and regional insights
- Immediate identification of Central region as needing strategic intervention

This dashboard effectively communicates business health at a glance while enabling drill-down analysis through the segment slicer

---

### 2. **Search** (Order Lookup System)
An interactive order search system using advanced lookup formulas.

![Search](/images/search.png)

**Key Features:**
- Dynamic order search by Order ID
- Real-time data retrieval from multiple fields
- Return status indicator

**Formulas Used:**

#### `XLOOKUP` Functions (Cells B2:G2)
```excel
=XLOOKUP($A$2, Returned_Items[Order ID], Returned_Items[Customer Name], "Not Found")
```
**Purpose:** Searches for the Order ID in cell A2 within the Returned_Items table and returns the corresponding Customer Name. If not found, displays "Not Found".

**Why XLOOKUP?** More flexible than VLOOKUP - can search any column and return values from any direction.

**Similar formulas in cells C2-F2** retrieve:
- `C2`: Customer ID
- `D2`: Segment (Consumer/Corporate/Home Office)
- `E2`: Region (East/West/Central/South)
- `F2`: Category (Furniture/Office Supplies/Technology)

#### `IF` + `XLOOKUP` Combination (Cell G2)
```excel
=IF(XLOOKUP($A$2, Returned_Items[Order ID], Returned_Items[Returns.Column1], "NO")=0, "NO", "YES")
```
**Purpose:** Determines if an order was returned by checking the Returns column. If the return indicator is 0 or not found, displays "NO", otherwise "YES".

**Logic Flow:**
1. XLOOKUP finds the order and retrieves the returns indicator
2. IF checks if the value equals 0
3. Returns "NO" if not returned, "YES" if returned

---

### 3. **Summary Table** (Regional Performance)
Aggregates key metrics by region with calculated profit margins.

![Summary Table](/images/summary_table.png)

**Key Metrics:**
- Total Sales by Region
- Order Count
- Top Category per Region
- Profit Margin %

**Formulas Used:**

#### `SUMIFS` - Conditional Sum (Cell B2)
```excel
=SUMIFS(Orders!R:R, Orders!M:M, A2)
```
**Purpose:** Sums all sales (column R) from the Orders sheet where the region (column M) matches the region in cell A2 (West).

**Components:**
- `Orders!R:R` - Sum range (Sales column)
- `Orders!M:M` - Criteria range (Region column)
- `A2` - Criteria (specific region to match)

**Why SUMIFS?** Allows conditional summation based on multiple criteria (though only one used here).

#### `COUNTIF` - Count Orders (Cell C2)
```excel
=COUNTIF(Returned_Items[Region], A2)
```
**Purpose:** Counts how many orders exist for the region specified in A2.

**How it works:** Searches the entire Region column in Returned_Items table and counts cells matching A2.

#### Profit Margin Calculation (Cell E2)
```excel
=SUMIFS(Returned_Items[Profit], Returned_Items[Region], A2, Returned_Items[Returns.Column1], "") /
SUMIFS(Returned_Items[Sales], Returned_Items[Region], A2, Returned_Items[Returns.Column1], "")
```
**Purpose:** Calculates the profit margin percentage for non-returned items only.

**Logic Breakdown:**
1. **Numerator:** Sums profit for the region WHERE returns column is empty (non-returned orders)
2. **Denominator:** Sums sales for the same conditions
3. **Result:** Profit/Sales = Profit Margin %

**Why filter returns?** To show true profitability excluding returned items that have negative impact.

---

### 4. **Loss Leaders** (Bottom Performers)
*Identifies products with the highest profit losses.*

![Loss Leaders](/images/loss_leaders.png)

**Structure:**
- Product Name
- Profit Loss (negative values)

**Top Loss Leader:** 
- Lexmark MX611dhe Monochrome Laser Printer: **-$8,879.97**

**Analysis Method:** Likely uses filtering/sorting or ranking formulas to identify the worst-performing products. Contains array formulas for dynamic product name retrieval.

**Business Insight:** These products should be evaluated for discontinuation or pricing adjustments.

---

### 5. **Profit Margin Heatmap**
A pivot table-style heatmap showing profit margins by discount levels and categories.

![Profit Margin](/images/discount_profit.png)

**Structure:**
- Rows: Categories and Sub-categories
- Columns: Discount levels
- Values: Average profit margin %

**Key Insights:**
- **Furniture > Bookcases:** Highly discount-sensitive (margins turn negative at 50% discount)
- **Furniture > Chairs:** Maintains positive margins at lower discounts (10% = 22.2%)
- Shows correlation between discount depth and profitability

---

### 6. **Monthly & Yearly Sale Trends**
Pivot table showing sales patterns across years and months.

![Total Sales](/images/total_sales.png)

**Structure:**
- Rows: Months (Jan-Dec)
- Columns: Years (2014-2017) + Grand Total
- Values: Sum of Sales

**Sample Insights:**
- **March** is consistently the highest sales month ($205,005 total)
- **2017** shows strong growth with Q1 sales of $123,144
- **Seasonal patterns** visible across all years

---

### 7. **Shipping Method** (Profit Analysis)
Analyzes profit margins across different shipping methods and sub-categories.

![Shipping Method](/images/shipping.png)

**Structure:**
- Rows: Sub-categories (Accessories, Appliances, Art, etc.)
- Columns: Shipping methods (First Class, Same Day, Second Class, Standard Class)
- Values: Profit margin percentages

**Key Findings:**
- **Accessories:** Consistent margins (19-21%) across all shipping methods
- **Appliances:** Negative margins across most shipping methods (-16% to -22%)
- **Art:** Strong positive margins (21-24%) regardless of shipping

**Business Insight:** Shipping method has minimal impact on category profitability - product mix is the key driver.

---

**Key Formulas:**

#### `XLOOKUP` for Return Status (Column V, applied to all rows)
```excel
=XLOOKUP(B2, 'Returns'!A:A, 'Returns'!B:B, "Yes")
```
**Purpose:** Checks if the Order ID in column B exists in the Returns sheet.

**Logic:**
- Searches for Order ID in Returns sheet column A
- If found, returns the value from Returns column B ("Yes")
- If not found, returns "Yes" as default (this appears to be intentional for marking all as potentially returnable)

---

## Key Excel Techniques Demonstrated

### Advanced Formulas
- **XLOOKUP**: Modern replacement for VLOOKUP with more flexibility
- **SUMIFS**: Conditional summation with multiple criteria
- **COUNTIF**: Conditional counting
- **IF statements**: Logical testing and conditional returns
- **Array Formulas**: Dynamic calculations across ranges

### Data Analysis Features
- **Pivot Tables**: Multiple pivot tables for different analytical perspectives
- **Structured References**: Excel Table formulas (e.g., `Returned_Items[Column]`)
- **Named Ranges**: Organized data references
- **Calculated Fields**: Profit margin calculations
- **Cross-sheet References**: Formulas pulling data across multiple sheets

### Data Visualization
- **Heatmaps**: Visual profit margin analysis
- **Trend Analysis**: Time-series sales patterns
- **Comparative Analysis**: Regional and categorical comparisons

---

## Key Business Insights

### Sales Performance
- **Total Sales:** $2.3M+ (2014-2017)
- **Total Profit:** $286,397
- **Average Profit Margin:** ~12.5%
- **Return Rate:** ~3% (298 out of 9,994 orders)

### Regional Analysis
- **Top Region by Sales:** West (data shows in formulas)
- **Categories:** Technology leads profit contribution ($145K), followed by Office Supplies ($122K)

### Product Performance
- **Loss Leaders:** Technology products dominate negative performers
- **Profit Drivers:** Office Supplies and Accessories show consistent margins
- **Discount Sensitivity:** Higher discounts (>30%) often result in negative margins

### Operational Insights
- **Shipping Impact:** Minimal correlation between shipping method and profitability
- **Seasonal Trends:** Strong Q1 performance, particularly March
- **Category Mix:** Technology has high sales but also high losses from returns

---
## Conclusion

This Excel-based analysis reveals that while the Superstore enjoys strong seasonal peaks and solid performance in Technology and Office Supplies, profitability is eroded by high-return/loss items (e.g., Binders, certain Machines), overly aggressive discounts, and suboptimal shipping choices for bulky goods. By implementing the recommendations targeted inventory pruning, category-specific discount policies, regional focus on East/West/South, and shipping optimizations the business could significantly improve margins without major operational overhauls.
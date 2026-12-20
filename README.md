# Superstore Sales Analysis: End-to-End Data Analyst Project

An end-to-end analysis of the Superstore retail dataset: data inspection, cleaning, data modelling, KPI creation, business analysis, and visualization (Excel charts plus an interactive HTML dashboard).

> **Author:** Sathwik Shetty | [LinkedIn](https://www.linkedin.com/in/sathwik-shetty07/) | [GitHub](https://github.com/Im-Sathwik)  <!-- add your links -->

---

## Table of Contents
1. [Project Overview](#1-project-overview)
2. [Repository Contents](#2-repository-contents)
3. [Tools and Technologies](#3-tools-and-technologies)
4. [About the Dataset](#4-about-the-dataset)
5. [Phase 1: Dataset Inspection](#5-phase-1-dataset-inspection)
6. [Phase 2: Data Cleaning and Preparation](#6-phase-2-data-cleaning-and-preparation)
7. [Phase 3: Data Model and Relationships](#7-phase-3-data-model-and-relationships)
8. [Phase 4: KPIs and Metrics](#8-phase-4-kpis-and-metrics)
9. [Phase 5: Advanced Business Analysis](#9-phase-5-advanced-business-analysis)
10. [Phase 6: Business Questions and Answers](#10-phase-6-business-questions-and-answers)
11. [Phase 7: Visualization](#11-phase-7-visualization)
12. [Key Insights](#12-key-insights)
13. [Limitations](#13-limitations)
14. [How to Use This Project](#14-how-to-use-this-project)
15. [Skills Demonstrated](#15-skills-demonstrated)

---

## 1. Project Overview

**Objective:** Treat the Superstore workbook like a real business dataset. Inspect it, clean it without losing information, model it correctly, calculate KPIs, answer business questions with real numbers, and present the results visually.

**Scope covered in this project:**
- Dataset inspection and profiling
- Data-quality assessment and cleaning (fully documented)
- Data model and relationships
- Sales, profit, customer, product, regional, shipping and returns KPIs
- Trend, discount, correlation and concentration analysis
- 14 business questions answered with numbers and recommendations
- Visualization: native Excel charts and an interactive dashboard

**Headline numbers (cleaned data):**

| Metric | Value |
|---|---|
| Period | Jan 2023 to Dec 2026 |
| Order lines analysed | 10,192 |
| Total Sales | 2,326,154 |
| Total Profit | 292,273 |
| Profit Margin | 12.6% |
| Total Orders | 5,111 |
| Total Customers | 804 |
| Average Order Value | 455 |
| Return Rate (by orders) | 5.79% |
| Average Shipping Duration | 3.96 days |

---

## 2. Repository Contents

```
superstore-sales-analysis/
├── Superstore_Analysis.xlsx     # Main report: KPIs, charts, business answers (formula-driven)
├── Superstore_Dashboard.html    # Interactive dashboard (open in a browser)
└── README.md                    # This file
```

The cleaned dataset is included inside `Superstore_Analysis.xlsx` (the **Data** sheet), so these two files are all you need.

### What is inside `Superstore_Analysis.xlsx`

| Sheet | Contents |
|---|---|
| Executive_Summary | Headline KPIs (live formulas), definitions, key data decisions |
| Business_Answers | 14 business questions: answer, why it matters, recommendation |
| Sales | Yearly, quarterly, monthly sales; category, region, segment, ship mode; growth rates; charts |
| Profit | Profit by category, sub-category, region, segment; discount impact; charts |
| Products | Top 10 by sales, top 10 by profit, bottom 10 by profit; loss-making product count |
| Customers | Top 10 by sales and profit; segment distribution; sales concentration; charts |
| Regional | Regional comparison; top 10 states by sales; bottom 10 states by profit; all states; top cities |
| Shipping | Orders, sales, profit and duration by ship mode and region; charts |
| Returns | Return rate, returned sales, returns by category, region and ship mode; charts |
| Correlation | Pearson and Spearman correlations with interpretation |
| Data | Cleaned order lines plus helper columns (the source for every formula) |

---

## 3. Tools and Technologies

| Tool | Used for |
|---|---|
| **Python 3** | Main scripting language for the whole pipeline |
| **pandas** | Loading Excel sheets, profiling, cleaning, joins, group-by KPIs |
| **NumPy** | Numerical operations and conditional flags |
| **SciPy** | Pearson and Spearman correlation with significance tests |
| **xlrd** | Reading the legacy `.xls` source file |
| **openpyxl** | Writing Excel files: formulas, formatting, native Excel charts |
| **LibreOffice (headless)** | Recalculating all formulas and checking for formula errors |
| **Microsoft Excel** | Final report: formulas (SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, CORREL), charts |
| **HTML, CSS, JavaScript** | Interactive dashboard |
| **Chart.js 4.4.1** | Charts in the dashboard |
| **Playwright (headless Chromium)** | Testing the dashboard for errors and checking its totals |

---

## 4. About the Dataset

**Source file:** `sample_-_superstore.xls`, a retail dataset with three worksheets.

| Sheet | Rows | Description |
|---|---|---|
| Orders | 10,194 | One row per product line within an order (the main fact table) |
| Returns | 296 | Order IDs that were returned |
| People | 4 | Regional manager for each region |

**Key Orders columns:** Row ID, Order ID, Order Date, Ship Date, Ship Mode, Customer ID, Customer Name, Segment, Country/Region, City, State/Province, Postal Code, Region, Product ID, Category, Sub-Category, Product Name, Sales, Quantity, Discount, Profit.

**Added columns in the Data sheet:** Ship Days, Order Year, Order Quarter, Month Start, Returned, and flags for first line of order / customer / order-category / order-sub-category, and Future Dated.

**Grain of the data:** one row = one product line in one order. One order can have many rows.

---

## 5. Phase 1: Dataset Inspection

What was done:
1. Listed every worksheet in the workbook (did not assume only three existed). Confirmed **Orders, Returns, People**.
2. Counted rows and columns in each sheet.
3. Listed all column names and classified each one as a key, dimension, measure, date, or flag.
4. Confirmed the data covers **multiple years** (2023 to 2026).
5. Checked each column for missing values, data types, unique counts, and min/max values.
6. Wrote a **data dictionary** that explains every column and its role.
7. Confirmed the business context: a retailer selling Furniture, Office Supplies and Technology to Consumer, Corporate and Home Office customers across four regions.

**Output:** the column roles and data context are summarised in [Section 4](#4-about-the-dataset), and the data-quality findings are in Phase 2 below.

---

## 6. Phase 2: Data Cleaning and Preparation

The original data was **preserved**. Every change was logged, and nothing was invented.

### Checks performed
Missing values, duplicate rows, date formats and logic, numeric formats, leading/trailing spaces, category consistency, negative sales or quantity, negative profit, unusual discounts, future-dated records, customer and product consistency, and Order ID consistency.

### Findings and actions

| Issue | Finding | Action |
|---|---|---|
| Missing values | None in any sheet | None needed |
| Leading/trailing spaces | None found | Trim step run as a safety check |
| Exact duplicate rows | 2 rows identical in every field except Row ID | **Removed** (second copy kept out of the analysis; documented here) |
| Repeated Order IDs | Many, because one order has several products | **Kept** (this is normal, not duplication) |
| Same Order ID + Product ID | Some, with different quantities and sales | **Kept** (legitimate separate lines) |
| Negative profit | 1,900 lines | **Kept** (real business losses) |
| Discounts | Range 0% to 80%, all valid | Kept; high discounts analysed |
| Ship Date before Order Date | None | None needed |
| Future-dated orders | 151 lines (19 to 30 Dec 2026), about 29,191 in sales | **Flagged, not removed** (they follow the normal December pattern; sensitivity analysis provided) |
| Postal Code | Mixed text/number; US codes had lost leading zeros | Converted to text and restored 5-digit US codes |
| Canadian postal codes | Truncated to 3 characters in the source | Left as is and documented |
| Customer names | 5 Customer IDs share the name "Harry Olson" | Flagged, **not merged** (cannot verify) |
| Product IDs | 32 Product IDs map to more than one Product Name | Flagged; product rankings use Product Name |
| Country | Includes Canadian orders | Kept; flagged by Country/Region |

### Derived columns added
Ship Days (Ship Date minus Order Date), Order Year, Order Quarter, Month Start, Returned (Yes/No), Loss-Making Line flag, Future Dated flag, and helper flags for counting distinct orders and customers.

### Result
**10,194 rows became 10,192 rows.** The cleaned lines are the **Data** sheet in `Superstore_Analysis.xlsx`, and the key cleaning decisions are summarised on its **Executive_Summary** sheet.

---

## 7. Phase 3: Data Model and Relationships

```
  People (4 rows)                    Returns (296 rows)
  PK: Region                         PK: Order ID
       | 1                                | 1
       |                                  |
       | *                                | *
  +-------------------------------------------+
  |   ORDERS  (10,192 lines / 5,111 orders)   |
  |   PK: Row ID                              |
  |   FK: Region   -> People.Region           |
  |   FK: Order ID -> Returns.Order ID        |
  +-------------------------------------------+
```

| Relationship | Type | Integrity check |
|---|---|---|
| Orders to Returns (Order ID) | Many-to-one | All 296 returned Order IDs exist in Orders; no duplicate IDs in Returns |
| Orders to People (Region) | Many-to-one | All 4 regions matched; no orphan records |

**Rules followed:**
- Orders stays at its original **line level**; joining did not create extra rows (verified with an assertion in the code).
- Orders are counted with **distinct Order ID**, never with row counts.
- Returns is applied at **order level**.

---

## 8. Phase 4: KPIs and Metrics

### Definitions used

| KPI | Definition |
|---|---|
| Total Sales | SUM(Sales) |
| Total Profit | SUM(Profit) |
| Total Orders | Distinct count of Order ID |
| Total Customers | Distinct count of Customer ID |
| Total Quantity | SUM(Quantity) |
| Average Order Value | Total Sales / Total Orders |
| Profit Margin | Total Profit / Total Sales x 100 |
| Shipping Duration | Ship Date minus Order Date (days) |
| Return Rate | Returned distinct Order IDs / total distinct Order IDs |

**Distinct counts in Excel:** a helper column flags the first line of each order (and each customer), so a simple SUMIFS gives distinct counts. For Category and Sub-Category, a separate flag counts an order once per category, because one order can include several categories.

### KPI groups calculated

- **Sales:** total, orders, quantity, AOV, yearly / quarterly / monthly sales, year-over-year, quarter-over-quarter and month-over-month growth
- **Profitability:** profit and margin by category, sub-category, region and segment; loss-making products; discount impact
- **Customer:** total customers, top 10 by sales and profit, segment distribution, sales by segment, average orders per customer
- **Product:** sales and profit by category and sub-category, top 10 by sales, top 10 and bottom 10 by profit, loss-making products
- **Regional:** sales and profit by region, state and city; top 10 states by sales; bottom 10 states by profit; regional margin
- **Shipping:** orders, sales, profit and average duration by ship mode and region
- **Returns:** returned orders, return rate, returns by region, category and ship mode, sales on returned orders

In `Superstore_Analysis.xlsx`, these KPIs are **live formulas** (1,727 formulas, 0 errors) that point at the Data sheet. A few items use Python (Spearman correlation, loss-product counts, customer deciles) and are labelled as such.

---

## 9. Phase 5: Advanced Business Analysis

1. **Trends and seasonality:** Monthly, quarterly and yearly sales; growth rates; strong peaks in September and November to December.
2. **Profitability by product group:** Category, sub-category, and loss-making products.
3. **Discount analysis:** Profit margin compared across discount bands; lines with discounts above 20% are examined separately.
4. **Regional and state profitability:** Which regions and states make or lose money.
5. **Customer behaviour:** Top customers, segment profitability, orders per customer.
6. **Concentration (Pareto-style):** Share of sales by customer decile, to see how dependent the business is on top customers.
7. **Shipping efficiency:** Duration by ship mode and region, and whether speed relates to profit.
8. **Returned-order patterns:** By region, category and ship mode.
9. **Correlation analysis** (Pearson with Excel `CORREL`; Spearman with SciPy):
   - Sales vs Profit
   - Discount vs Profit
   - Quantity vs Sales
   - Shipping Duration vs Profit
10. **Sensitivity check:** Results with and without the 151 future-dated lines.

> **Important:** correlation shows association, not causation. Discount, product mix and region overlap, so a link between discount and profit may partly reflect which products get discounted.

---

## 10. Phase 6: Business Questions and Answers

All answers use real numbers from the cleaned data. Full text with recommendations is in the **Business_Answers** sheet.

| # | Question | Answer in brief |
|---|---|---|
| 1 | Which year had the highest sales? | 2026 (745,568). Without the future-dated lines it is 716,376, still the highest. |
| 2 | Which month had the highest revenue? | Highest single month: Nov 2026. Across years, November is the highest calendar month; February is the lowest. |
| 3 | Which category has the highest sales? | Technology (839,893) |
| 4 | Which category has the highest profit? | Technology (146,543). Furniture earns only about 2.6% margin. |
| 5 | Which sub-category loses the most? | Tables (about -17,753). Bookcases and Supplies also lose money. |
| 6 | Which region performs best? | West (sales 739,814; profit 110,799; margin 15.0%) |
| 7 | Which state has the highest sales? | California (457,688) |
| 8 | Who are the top 10 customers? | Listed in the Customers sheet; the top customer by sales has negative profit. |
| 9 | Which segment gives the most profit? | Consumer (largest); Home Office has the best margin. |
| 10 | Which ship mode is used most? | Standard Class (about 60% of orders) |
| 11 | Revenue on returned orders? | 180,504 (7.76% of sales) across 296 orders (5.79% of orders) |
| 12 | Does higher discount mean lower profit? | Yes: lines discounted above 20% lost about 136,009 in total (Spearman about -0.54). Association, not proof of cause. |
| 13 | Which products to investigate? | Largest product losses, plus high-sales products with zero or negative profit. |
| 14 | Where can the business improve? | Discount control, Furniture and Tables, loss-making states, Central region margin, West return rate. |

---

## 11. Phase 7: Visualization

### A. Native Excel charts (in `Superstore_Analysis.xlsx`)
- **Sales:** monthly sales line chart; yearly column chart; category bar; region bar; segment donut; ship mode column
- **Profit:** profit by category (bar); by sub-category (horizontal bar); by region (column); discount vs profit (scatter, average profit per line at each discount level)
- **Products:** top 10 and bottom 10 products by profit
- **Customers:** top 10 by sales and profit; customer segment distribution (donut); customer sales contribution by decile
- **Regional:** regional sales and profitability; top 10 states by sales; bottom 10 states by profit
- **Returns and shipping:** returned orders by category and region; return rate by region; orders and shipping duration by ship mode and region

### B. Interactive dashboard (`Superstore_Dashboard.html`)
- **Filters:** Year, Region, Segment, Category, and a checkbox to exclude the future-dated orders
- **KPI cards:** Sales, Profit, Margin, Orders, Customers, Quantity, AOV, Return Rate, Returned Sales, Avg Ship Days
- **24 charts in 5 sections:** Sales, Profit, Customers, Regional, Returns and Shipping
- **Design choices:** consistent blue palette; negative values shown in red; data labels; axis titles; no 3D charts; light and dark mode support
- **Quality checks:** tested in a headless browser; its totals match the Excel workbook

### Chart design rules followed
Meaningful titles, readable axis labels, relevant data labels, consistent colours, no unnecessary decoration, no 3D charts.

---

## 12. Key Insights

- **Growth:** Sales dipped slightly in 2024, then grew strongly in 2025 and 2026.
- **Seasonality:** Sales peak in September and November to December.
- **Furniture** has similar sales to the other categories but a very low margin (about 2.6%).
- **Discounts:** Lines discounted above 20% lost money overall.
- **Regions:** West is strongest; Central has the weakest margin (about 7.9%).
- **High sales does not mean high profit:** Texas is a top-3 state by sales but loses money.
- **Returns:** The West return rate (about 11.6%) is roughly four times the other regions (about 3%).
- **Shipping speed** shows no relationship with profit.

### Recommendations
1. Introduce approval rules for discounts above 20% and track margin by discount level.
2. Review Furniture pricing, supplier cost and discounting, especially Tables and Bookcases.
3. Investigate loss-making states, starting with Texas, Ohio, Pennsylvania and Illinois.
4. Find out why West returns are so high.
5. Review products with large losses; reprice or delist persistent losers.

---

## 13. Limitations

- The 151 future-dated lines (19 to 30 Dec 2026) are kept but flagged; ask the data owner whether they are real.
- Currency is not stated in the source; values are treated as plain currency units.
- Cost, shipping cost and return reasons are not in the dataset.
- Returns data has no dates or partial returns, so returned sales means the full value of returned orders.
- "State" analysis includes 10 Canadian provinces.
- Canadian postal codes are truncated in the source.
- No geographic map chart (not supported by the Excel library used); state rankings are used instead.
- Product Name was used as the product key because some Product IDs have several names.

---

## 14. How to Use This Project

1. **Excel report:** Download `Superstore_Analysis.xlsx` and open it. Start at **Executive_Summary**, then **Business_Answers**.
2. **Dashboard:** Download `Superstore_Dashboard.html` and open it in Chrome, Edge or Firefox. An internet connection is needed on first load because the chart library is loaded online.
3. **Check or extend the analysis:** Every KPI formula in the workbook points at its **Data** sheet (cleaned order lines plus helper columns such as Ship Days, Returned, Future Dated and the first-line flags). Filter or pivot that sheet to explore further.

---

## 15. Skills Demonstrated

- Data profiling and data-quality assessment
- Data cleaning with full documentation and audit trail
- Data modelling, joins and referential-integrity checks
- KPI design and correct distinct-count logic
- Advanced Excel (SUMIFS, COUNTIFS, AVERAGEIFS, SUMPRODUCT, CORREL, native charts)
- Python (pandas, NumPy, SciPy, openpyxl)
- Statistical analysis (Pearson and Spearman correlation, concentration analysis)
- Business storytelling: insights, recommendations and limitations
- Dashboard building with HTML, CSS, JavaScript and Chart.js

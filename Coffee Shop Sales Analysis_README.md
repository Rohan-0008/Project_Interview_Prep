# Coffee Shop Sales Analysis | Microsoft Excel

An evidence-based analysis of six months of coffee-shop transactions, using the versioned Excel dataset and a dashboard export to identify sales trends, product demand, store performance, and peak trading hours.

> **Scope note:** The committed workbook contains one raw-data worksheet only. It does **not** contain formulas, calculated columns, PivotTables, PivotCharts, slicers, or a dashboard sheet. The dashboard is available as a separate static PNG. This README validates its figures against the raw workbook and does not claim uninspectable Excel features as implemented.

## Table of Contents

- [Project Overview](#project-overview)
- [Executive Summary](#executive-summary)
- [STAR Method](#star-method)
- [Dataset Description](#dataset-description)
- [Business Questions Answered](#business-questions-answered)
- [Excel Data Cleaning and Preparation](#excel-data-cleaning-and-preparation)
- [Excel Functions and Features Used](#excel-functions-and-features-used)
- [Dashboard Explanation](#dashboard-explanation)
- [Key Performance Indicators](#key-performance-indicators)
- [Key Business Insights and Recommendations](#key-business-insights-and-recommendations)
- [Project Workflow](#project-workflow)
- [Dashboard Screenshot](#dashboard-screenshot)
- [Project Folder Structure](#project-folder-structure)
- [Challenges and Learnings](#challenges-and-learnings)
- [Interview Preparation - Quick Revision](#interview-preparation---quick-revision)
- [Future Improvements](#future-improvements)
- [Conclusion](#conclusion)

## Project Overview

| Item | Details |
|---|---|
| **Project** | Coffee Shop Sales Analysis |
| **One-line description** | Analysis of transaction-level coffee-shop sales to identify where, when, and what customers purchase. |
| **Business domain** | Retail food and beverage |
| **Technology** | Microsoft Excel |
| **Period covered** | 01-Jan-2023 to 30-Jun-2023 |
| **Data volume** | 149,116 transactions, 11 source columns |
| **Primary objectives** | Measure sales and quantities; compare stores, months, weekdays, hours, categories, products, and product sizes. |

## Executive Summary

The project analyzes **149,116** coffee-shop transactions worth **$698,812.33** across three stores during the first half of 2023. Source validation confirms that June was the highest-revenue month at **$166,485.88**, while February was lowest at **$76,145.19**. Coffee generated **$269,952.45 (38.63%)** of sales, and the 10:00 hour was the largest trading hour with **26,713** units and **$88,673.39** in sales. Hell's Kitchen led revenue, while Lower Manhattan produced the highest sales per transaction. The static dashboard screenshot is reconciled to the workbook; its underlying Excel objects are not present in the committed file.

## STAR Method

### Situation

A coffee-shop operator needs to understand revenue, demand timing, product mix, and store performance in order to staff effectively, plan inventory, and focus promotions. Transaction-level records alone make it difficult to identify peak hours, strongest product lines, or differences between locations.

### Task

The analysis needed to answer the following business questions:

- What are total sales, transaction count, quantity sold, average sales per transaction, and average quantity per transaction?
- Which months, weekdays, and hours drive the most revenue and quantity?
- Which product categories and products are most valuable?
- Which stores generate the most sales and customer traffic?
- How is order volume distributed across product sizes?

### Action

1. **Inspected the complete repository.** It contains one Excel workbook, a dashboard PNG, a two-page PDF project brief, and this README.
2. **Profiled all workbook content.** The workbook has one worksheet, `Transactions`, with 149,116 data rows and 11 columns. It has no formulas, Excel Tables, charts, images, PivotTables, PivotCharts, named ranges, filters, or freeze panes.
3. **Validated data quality.** There are no missing values, no exact duplicate rows, and no duplicate `transaction_id` values. The date range is 01-Jan-2023 to 30-Jun-2023.
4. **Recomputed analytical metrics from source data.** Sales were validated as `transaction_qty × unit_price`. Date, time, store, product category, product type, and product detail were used to create independent summaries for comparison with the dashboard image.
5. **Visually inspected the dashboard image.** Its KPI cards, hourly quantity line chart, category and size pies, store comparison, top-product chart, weekday chart, and month/day selection controls were reviewed and cross-checked against the workbook data.
6. **Documented limitations.** The separate dashboard image shows a polished Excel-style dashboard, but the underlying dashboard worksheet, formulas, PivotTables, PivotCharts, and slicers are absent from the versioned workbook. They cannot be verified as implemented in this repository.

### Result

| Finding | Numerical evidence | Business interpretation | Recommended action |
|---|---:|---|---|
| Total sales | **$698,812.33** from 149,116 transactions and 214,470 units | Establishes the six-month operating baseline. | Use these totals as controls in monthly refreshes and report both sales and quantity. |
| Strong end-of-period sales | June sales were **$166,485.88**, up **118.64%** from February's **$76,145.19** | Demand is much stronger late in the observed period. | Investigate drivers of May-June demand and ensure inventory/staff plans cover similar peaks. |
| Peak hour | 10:00 produced **26,713** units and **$88,673.39** sales | The late-morning period is the main operational bottleneck/opportunity. | Schedule staff and prepare high-demand products before 10:00. |
| Largest category | Coffee generated **$269,952.45 (38.63%)** | Coffee is the central revenue category. | Protect availability of coffee inputs and prioritize coffee-linked upsell offers. |
| Best store by revenue | Hell's Kitchen generated **$236,511.17** | It leads the three stores, although performance is closely clustered. | Study its mix and traffic practices for transferable ideas. |
| Highest value per transaction | Lower Manhattan achieved **$4.81** sales per transaction | It has the lowest footfall but the highest spend per transaction. | Test basket-building tactics from Lower Manhattan at the other stores. |

## Dataset Description

### Workbook structure

| Worksheet | Rows | Columns | Purpose |
|---|---:|---:|---|
| `Transactions` | 149,116 data rows | 11 | Raw transaction-level sales data. This is the only worksheet in the committed workbook. |

### Source fields

| Column | Stored type | Business meaning |
|---|---|---|
| `transaction_id` | Integer | Unique identifier for each transaction record. |
| `transaction_date` | Date | Date of the transaction; supports monthly and weekday analysis. |
| `transaction_time` | Time | Time of the transaction; supports hour-of-day analysis. |
| `transaction_qty` | Integer | Units purchased in the transaction. |
| `store_id` | Integer | Store identifier. |
| `store_location` | Text | Store name/location. |
| `product_id` | Integer | Product identifier. |
| `unit_price` | Decimal/currency | Unit selling price. |
| `product_category` | Text | Product category, such as Coffee or Tea. |
| `product_type` | Text | Product grouping, such as Barista Espresso. |
| `product_detail` | Text | Detailed product name; its `Lg`, `Rg`, and `Sm` suffixes support size analysis. |

### Data quality validation

| Check | Result | Why it matters |
|---|---:|---|
| Missing values | **0** across all 11 source columns | No source fields had to be imputed or removed. |
| Exact duplicate rows | **0** | Prevents duplicate sales/quantity totals. |
| Duplicate transaction IDs | **0** | Confirms the 149,116 transaction records are uniquely identified. |
| Date coverage | 01-Jan-2023 to 30-Jun-2023 | Defines the valid reporting period. |
| Sales reconciliation | `SUM(transaction_qty × unit_price)` = **$698,812.33** | Matches the dashboard's Total Sales KPI. |

## Business Questions Answered

1. What are total sales, transaction count, total quantity, average sales per transaction, and average quantity per transaction?
2. How do sales change from January through June?
3. Which month has the highest and lowest sales?
4. Which store has the most sales and transactions?
5. Which location achieves the highest sales per transaction?
6. Which product categories contribute the largest share of sales?
7. Which products are the top revenue contributors?
8. Which hours generate the most quantity and revenue?
9. Which weekday receives the most transactions and which generates the most sales?
10. How is transaction volume distributed across Large, Regular, Small, and unspecified-size products?

## Excel Data Cleaning and Preparation

### Verified source preparation

The committed `Transactions` worksheet is already a populated raw dataset. Inspection found no missing values, duplicate rows, or duplicate transaction IDs, and no formulas or calculated fields to audit. Therefore, this README does **not** claim that missing-value treatment, duplicate removal, data validation rules, date extraction, or calculated-column creation were performed in the saved workbook.

For source validation, the analysis used the following logical transformations outside the workbook:

| Validation transformation | Purpose | Result |
|---|---|---|
| `Sales = transaction_qty × unit_price` | Rebuild the monetary KPI from source values. | **$698,812.33**, matching the dashboard. |
| Date grouping | Group `transaction_date` into month and weekday. | Supports month and day-of-week comparisons. |
| Time grouping | Extract hour from `transaction_time`. | Identifies peak sales/quantity hours. |
| Size parsing | Interpret `Lg`, `Rg`, and `Sm` suffixes in `product_detail`; classify remaining entries as Not Defined. | Reconciles the dashboard's size-distribution visual. |

If this workbook is refreshed in Excel, these transformations should be made transparent through documented calculated columns or Power Query steps.

## Excel Functions and Features Used

### What is verifiable in the committed workbook

| Feature / function | Evidence | Documentation status |
|---|---|---|
| Raw worksheet | One populated `Transactions` sheet | Verified |
| Native date and time values | `transaction_date` and `transaction_time` source fields | Verified |
| Formulas | No formula cells | Not present |
| Calculated columns | No calculated columns | Not present |
| Excel Tables | No table objects | Not present |
| PivotTables / PivotCharts | No pivot cache, pivot table, or chart objects | Not present |
| Standard charts | No chart objects | Not present |
| Slicers / interactive filters | No slicer or filter objects | Not present |
| Named ranges | None | Not present |

The separate PNG shows dashboard-style month and day selection controls and several charts. However, because no corresponding worksheet objects are stored in `Coffee Shop Sales.xlsx`, the exact PivotTable configuration, formulas, slicer connections, chart source ranges, and formatting cannot be verified.

### Excel implementation examples for a reproducible rebuild

The following are **future rebuild examples**, not claimed as formulas currently stored in the workbook:

| Requirement | Suitable Excel approach |
|---|---|
| Sales by month | `SUMIFS` using a month/date criterion or a PivotTable grouping `transaction_date` by month |
| Transaction count by store | `COUNTIFS` on `store_location` or a PivotTable count of `transaction_id` |
| Total sales | A calculated `Sales` column as `=[@transaction_qty]*[@unit_price]`, then `SUM` or a PivotTable sum |
| Hourly demand | `HOUR([@transaction_time])` in a helper column, then a PivotTable by hour |
| Product-size grouping | A documented formula or Power Query rule that maps `Lg`, `Rg`, and `Sm` to full size labels |

## Dashboard Explanation

The dashboard visual is supplied as a static image. It is useful evidence of the intended presentation, but its underlying Excel objects are not available in the committed workbook.

| Dashboard component | Metric / visualization | Purpose | Business question |
|---|---|---|---|
| KPI cards | Total Sales, Total Footfall, Average Bill/Person, Avg Order/Person | Present headline performance at a glance. | What is the scale and average value of activity? |
| Hourly line chart | Quantity ordered by hour | Identifies trading peaks. | When should staffing and product preparation be highest? |
| Category pie chart | Sales share by product category | Shows revenue mix. | Which categories drive revenue? |
| Size pie chart | Order distribution by size | Shows order composition. | Which product sizes are most common? |
| Store comparison | Footfall and sales by Astoria, Hell's Kitchen, and Lower Manhattan | Compares location performance. | Which store leads sales and traffic? |
| Top-products chart | Sales for five highest-revenue product types | Focuses attention on key products. | Which products should be protected and promoted? |
| Weekday chart | Footfall by day of week | Shows weekly demand pattern. | Which days need the strongest coverage? |
| Month and day selectors | Dashboard selection controls shown in the PNG | Suggest intended filtering by month/day. | How can a manager focus the same view on a specific period or day? |

## Key Performance Indicators

| KPI | Calculation | Actual value | Business interpretation |
|---|---|---:|---|
| Total sales | `SUM(transaction_qty × unit_price)` | **$698,812.33** | Total sales for the six-month dataset. |
| Total transactions / footfall | `COUNT(transaction_id)` | **149,116** | Number of transaction records; the dashboard labels this as Footfall. |
| Quantity sold | `SUM(transaction_qty)` | **214,470** | Total units sold. |
| Average sales per transaction | Total sales ÷ transaction count | **$4.69** | Matches the dashboard's Average Bill/Person after rounding. |
| Average quantity per transaction | Total quantity ÷ transaction count | **1.44** | Matches the dashboard's Avg Order/Person after rounding. |
| Highest monthly sales | Maximum monthly sales | **June: $166,485.88** | Peak revenue month in the dataset. |
| Peak quantity hour | Maximum hourly quantity | **10:00: 26,713 units** | Peak operational demand hour. |
| Leading store revenue | Maximum store sales | **Hell's Kitchen: $236,511.17** | Highest-revenue location. |
| Leading category revenue | Maximum category sales | **Coffee: $269,952.45** | Largest product-category contribution. |

## Key Business Insights and Recommendations

1. **June is the strongest month.** Revenue reaches **$166,485.88**, compared with **$76,145.19** in February. This is a **118.64%** increase from the lowest to highest month. Plan capacity and stock around the May-June demand pattern, which accounts for **46.25%** of total sales.
2. **10:00 is the peak trading hour.** It produces **26,713** units and **$88,673.39** in sales, or **12.69%** of all revenue. The 07:00-10:00 window delivers **$320,069.26 (45.80%)** of total sales. Schedule baristas and pre-stage high-volume products before the morning rush.
3. **Coffee is the core category.** Coffee sales total **$269,952.45 (38.63%)**, ahead of Tea at **$196,405.95 (28.11%)**. Keep coffee inventory and equipment availability highly reliable, while using tea as the second-largest cross-sell category.
4. **Hell's Kitchen leads total sales, but Lower Manhattan leads transaction value.** Hell's Kitchen generates **$236,511.17** from 50,735 transactions; Lower Manhattan generates **$230,057.25** from fewer transactions but achieves the highest **$4.81** sales per transaction. Analyze Lower Manhattan's mix and bundles for transfer to other locations.
5. **Barista Espresso is the top product.** It generates **$91,406.20**. The five highest-revenue product types contribute **51.35%** of all sales, led by Barista Espresso, Brewed Chai tea, Hot chocolate, Gourmet brewed coffee, and Brewed Black tea. Protect availability of these items and feature them in promotions.
6. **Weekday demand is steady, with a modest Monday sales lead.** Monday sales are **$101,677.28**, the highest weekday result, while Friday has the highest transaction count at **21,701**. Monday sales are **4.94%** higher than Saturday. Use a consistent weekday staffing baseline rather than overreacting to small day-to-day differences.
7. **Regular size is the most common order size.** Regular accounts for **45,789 transactions (30.71%)**, narrowly ahead of Large at **44,885 (30.10%)** and Not Defined at **44,518 (29.85%)**. Standardize product-size capture so the large Not Defined share does not limit mix analysis.
8. **Small items are a minority.** Small size accounts for **13,924 transactions (9.34%)**. Test upgrade messaging from Small to Regular or Large where customer preference and pricing support it.

## Project Workflow

```text
Committed Excel source
    Transactions worksheet (149,116 rows)
        ↓
Source validation
    data completeness, uniqueness, date/time range
        ↓
Metric reconstruction
    sales = quantity × unit price
    month, weekday, hour, category, product, store, size summaries
        ↓
Static dashboard review
    PNG KPI cards and visuals cross-checked to source
        ↓
Business insights and recommendations
```

The repository does not contain a dashboard worksheet or PivotTable artifacts. A production version should preserve the full reproducible path: **raw data → documented cleaning/transformations → Excel Table → calculated fields/Power Query → PivotTables → PivotCharts → slicers → dashboard**.

## Dashboard Screenshot

![Coffee Shop Sales Dashboard](./Coffee_Shop_Sales_Dashboard.png)

*The versioned dashboard image is a static export. Its Total Sales, Total Footfall, average metrics, store sales, top products, category shares, weekday footfall, and hourly quantity findings reconcile to the raw transaction data.*

The project brief is also available as [Coffee Shop Sales Analysis.pdf](./Coffee%20Shop%20Sales%20Analysis.pdf). It presents the project objective and recommended business questions; it does not contain the dashboard.

## Project Folder Structure

```text
Coffee_Shop_Sales_Dashboard/
├── Coffee Shop Sales.xlsx                 # Raw workbook; one Transactions worksheet
├── Coffee_Shop_Sales_Dashboard.png        # Static dashboard screenshot
├── Coffee Shop Sales Analysis.pdf         # Project objective and recommended-analysis brief
└── README.md                              # Project documentation
```

## Challenges and Learnings

- **Separate presentation from implementation evidence.** The PNG shows a dashboard, while the committed workbook stores only raw data. I treated the workbook as the authoritative source and documented the dashboard as a static artifact.
- **Validate dashboard figures independently.** Rebuilding sales as quantity × unit price confirms the **$698,812.33** headline KPI, rather than relying only on a screenshot.
- **Inspect schema before claiming techniques.** No formulas, PivotTables, PivotCharts, charts, slicers, filters, or calculated columns are saved in the workbook. Accurate documentation must not infer implementation from the dashboard's visual appearance.
- **Define ambiguous labels.** The dashboard's "Footfall" equals the count of transaction records, not a separately supplied customer-visitor field. This distinction matters when interpreting conversion or customer behavior.
- **Preserve reproducibility.** A future Excel version should retain the dashboard sheet and its source objects so another analyst can refresh and audit the analysis.

## Interview Preparation - Quick Revision

### 60-second project explanation

> I analyzed six months of coffee-shop transaction data in Excel, covering 149,116 transaction records across three locations. I first checked the source for missing values, duplicate rows, duplicate transaction IDs, and date coverage. The source was complete and covered January through June 2023. I validated the headline sales metric by multiplying quantity by unit price, which produced $698,812.33 and matched the dashboard screenshot. I then analyzed monthly trends, store performance, product categories, top products, weekday demand, and hourly quantity. The key findings were that June was the top month, 10 AM was the peak hour, Coffee was the largest category, Hell's Kitchen led total sales, and Lower Manhattan had the highest sales per transaction. One important limitation is that the committed workbook contains only the raw Transactions sheet; the dashboard is supplied as a static image, so I documented only features that could be verified.

### Excel concept revision

| Concept | Project-specific explanation |
|---|---|
| Data profiling | Checked row count, field types, missing values, duplicate rows, and duplicate transaction IDs before analyzing results. |
| Native date/time fields | Used transaction date for month/weekday trends and transaction time for hour-of-day analysis. |
| Derived sales metric | Validated sales as quantity × unit price. The raw workbook does not retain this as a calculated column. |
| Grouped analysis | Summarized the source by month, hour, weekday, store, category, product type, and parsed size. |
| Dashboard validation | Cross-checked the static dashboard's KPIs and chart values against independently computed source summaries. |
| PivotTables, PivotCharts, slicers, formulas | Not present in the committed workbook. The PNG indicates they may have existed in a different workbook state, but they cannot be claimed as verified implementation. |

### Top 20 project-specific interview questions

1. **What business problem does the analysis address?**  
   It identifies sales drivers, peak demand periods, product mix, and store performance to support staffing, inventory, and promotion decisions.

2. **What period and volume does the source cover?**  
   01-Jan-2023 to 30-Jun-2023, with 149,116 transaction records.

3. **How did you calculate total sales?**  
   I summed `transaction_qty × unit_price` for each transaction record, yielding $698,812.33.

4. **What does the dashboard call Footfall?**  
   It equals the count of transaction records, 149,116. The source does not provide a separate visitor field.

5. **Were there missing values or duplicates?**  
   No. All 11 fields have zero missing values, with zero exact duplicate rows and zero duplicate transaction IDs.

6. **Which month performed best?**  
   June, with $166,485.88 in sales.

7. **Which month performed worst?**  
   February, with $76,145.19 in sales.

8. **What is the most important hour operationally?**  
   10:00, with 26,713 units and $88,673.39 in sales.

9. **Which product category leads sales?**  
   Coffee, with $269,952.45 or 38.63% of total sales.

10. **Which product type generates the most revenue?**  
    Barista Espresso at $91,406.20.

11. **Which store has the highest total sales?**  
    Hell's Kitchen, with $236,511.17.

12. **Which location has the highest sales per transaction?**  
    Lower Manhattan, at $4.81 per transaction.

13. **What weekday has the most transactions?**  
    Friday, with 21,701 transaction records.

14. **What weekday has the highest sales?**  
    Monday, with $101,677.28.

15. **What does size analysis show?**  
    Regular is the largest size group at 30.71% of transactions, but Not Defined is also 29.85%, indicating a classification-quality opportunity.

16. **Did the saved workbook use formulas?**  
    No. It contains no formula cells; sales reconstruction was performed to validate the dashboard, not claimed as a saved Excel formula.

17. **Did it use SUMIFS or COUNTIFS?**  
    Not in the committed workbook. In a rebuild, SUMIFS/COUNTIFS would be suitable for date-, store-, or category-level summaries.

18. **Did it use PivotTables or PivotCharts?**  
    No pivot artifacts or charts are stored in the workbook. The static dashboard suggests a possible prior implementation, but it is not verifiable.

19. **How would you make the dashboard refreshable?**  
    Convert the raw range to an Excel Table, add transparent calculated columns or Power Query transformations, build PivotTables/PivotCharts, connect slicers, and retain all dashboard sheets in version control.

20. **What decision would you make first from the findings?**  
    Staff and stock for the 07:00-10:00 demand window, especially the 10:00 peak, while protecting inventory of Coffee and the top five product types.

### Top 5 challenging follow-up questions

1. **Why is it risky to label transaction-record count as Footfall?**  
   A transaction count does not prove unique visitors. One customer could generate multiple records, and the source has no customer identifier.

2. **How would you validate a PivotTable total after a refresh?**  
   Independently calculate the same total from the source Table, compare it to the PivotTable result, and investigate any difference before publishing.

3. **How would you prevent the Not Defined size group from obscuring analysis?**  
   Create a documented mapping based on product detail, validate unmatched records, and retain an explicit Unknown/Not Defined category rather than silently assigning a size.

4. **What could explain June's higher sales?**  
   The source proves the increase but not its cause. I would check store-level volume, price/mix, promotions, local events, weather, operating hours, and comparable prior periods before attributing it.

5. **How would you distinguish higher traffic from higher spend per visit?**  
   Compare transaction count, quantity per transaction, and sales per transaction by store/month. This analysis already shows Lower Manhattan's higher $4.81 sales per transaction despite lower transaction volume.

### Resume bullet points

- Analyzed **149,116** coffee-shop transactions in Microsoft Excel, validating **$698.8K** total sales and **214.5K** units across three store locations.
- Reconciled a static sales dashboard to transaction-level source data, confirming KPI accuracy for total sales, transaction count, average sales per transaction, store revenue, and product performance.
- Identified **10:00** as the peak hour with **26,713** units and **$88.7K** sales, informing staffing and product-preparation recommendations.
- Quantified product and location concentration: Coffee contributed **38.63%** of sales, Barista Espresso generated **$91.4K**, and Hell's Kitchen led store revenue at **$236.5K**.

## Future Improvements

1. Preserve the full Excel dashboard worksheet, PivotTables, PivotCharts, slicers, formulas, and source ranges in the repository so the analysis can be refreshed and audited.
2. Convert the raw data range into an Excel Table and implement documented calculated columns for Sales, Month, Weekday, Hour, and Size.
3. Use Power Query to automate file ingestion, type enforcement, quality checks, and size classification.
4. Add a documented customer/loyalty identifier to distinguish visits from transactions and enable repeat-purchase analysis.
5. Add inventory, margin, discount/promotion, staffing, and operating-hours data to move from revenue reporting to profitability and capacity decisions.
6. Add forecast models for daily/hourly demand and inventory planning, clearly separating forecasts from observed results.
7. Create exception alerts for missing values, duplicate transaction IDs, invalid prices/quantities, and unmatched size values.

## Conclusion

The project provides a validated six-month view of coffee-shop performance: **$698,812.33** in sales from **149,116** transactions, with clear concentration in Coffee, morning demand, and a small group of products. It demonstrates the value of structured source validation and dashboard reconciliation. The next practical step is to retain a reproducible Excel dashboard build alongside the raw data so these insights can be refreshed reliably.

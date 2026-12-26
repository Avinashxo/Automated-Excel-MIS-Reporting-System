# Automated Excel MIS Reporting System

**Avinash Kumar** · Excel · Power Query (M) · PivotTables · VBA

This project turns 12 monthly CSV files into daily and monthly management reports for a simulated retail business. It covers 50,000 orders, 20 branches, 100 employees and 200 products for calendar year 2025.

A manager can compare sales against targets, investigate performance by region and category, and export a one-page dashboard PDF from Excel. All data is synthetic. Amounts are in Indian rupees (INR).

![Excel dashboard with annual KPIs, monthly sales versus target, gross profit and annual rankings](Screenshots/Dashboard.png)

## 2025 results

| Metric | Result |
| --- | ---: |
| Sales from delivered orders | ₹15,03,16,815 |
| Gross profit | ₹3,65,30,372 |
| Gross margin | 24.30% |
| Sales target | ₹18,31,16,000 |
| Target achievement | 82.09% |
| Shortfall | ₹3,27,99,185 |
| Average delivered order value | ₹3,340.15 |
| Cancellation rate | 6.02% |

### What the reports show

- **October came closest to target.** Sales reached ₹1,66,57,855, or 94.86% of target. No month reached 100%. Comparing delivered order counts and average order values across months can help explain the shortfall.
- **Gurugram led Chennai by just ₹3,290 in annual sales.** Chennai earned ₹23,734 more gross profit. The branch report makes it possible to compare profitability alongside revenue.
- **All five highest-selling products were chairs.** The category slicer lets a manager check whether furniture also leads on gross profit in each region.

## Explore the workbook

| Worksheet | What to look for |
| --- | --- |
| `Dashboard` | Select a month in C8 to update the monthly KPIs. The first KPI row, trend charts and Top 5 rankings cover the full year. |
| `Interactive_Analysis` | Filter the connected PivotTables and charts by Region, Category and Month. These slicers work independently of C8. |
| `Daily_MIS` | Review 365 daily summaries for sales, profit, order status and cancellation rate. |
| `Monthly_MIS` | Compare each month with its target and the previous month's sales. January has no prior month in this dataset. |
| `Employee_Performance` | Compare actual sales against 1,200 employee-month targets. |
| `Employee_Annual` | Review annual employee totals and sales ranks. |
| `Product_Performance` | Compare revenue, profit, quantity and cancellations across 200 products. |
| `Branch_Performance` | Compare 20 branches by sales rank, margin and average order value. |
| `Sales` | Inspect the consolidated order records and calculated columns. |

![Interactive branch and category charts with region, category and month slicers](Screenshots/Interactive_Analysis.png)

## How the reporting process works

1. **Import and clean.** Power Query combines the monthly files in `Sales/`, trims text, sets data types and standardizes the order fields.
2. **Enrich orders.** Left joins add employee, branch, product and customer details. The employee record provides the branch key.
3. **Aggregate before joining targets.** Grouping orders by employee and month before merging targets avoids counting the same target once per order.
4. **Build the reports.** Power Query groups sales by date, month, employee, product and branch. Excel uses `INDEX`, `MATCH` and `ROWS` for the month selector and ranked lists.
5. **Refresh and export.** The VBA macro refreshes worksheet queries and PivotTables, recalculates formulas and exports the dashboard as a timestamped PDF.

![Power Query Editor showing the sales transformation steps and reporting queries](Screenshots/Power_Query.png)

### Calculation rules

| Metric | Calculation |
| --- | --- |
| Sales | Delivered quantity × unit price × (1 − discount percentage ÷ 100) |
| Gross profit | Sales less the cost of delivered units |
| Gross margin | Total gross profit ÷ total sales |
| Average order value | Sales ÷ delivered orders |
| Cancellation rate | Cancelled orders ÷ all orders |
| Target gap | Actual sales − target. A negative value indicates a shortfall. |
| Month-over-month growth | (Current sales − previous sales) ÷ previous sales |

Each row represents one order. Pending and cancelled orders count toward order volume and contribute zero sales and gross profit. Annual percentages use annual totals.

## Run locally

Use desktop Excel for Windows with Power Query and VBA support. Download the complete repository and extract it before opening the workbook.

| Path | Contents |
| --- | --- |
| `Automated_Sales_MIS.xlsm` | Macro-enabled workbook |
| `Sales/` | January–December 2025 order files |
| `Masters/` | Employees, Products, Customers, Branches and Targets CSVs |
| `Screenshots/` | Three PNG previews embedded above |
| `Dashboard/` | Sample PDF export |
| `VBA/MIS_Automation.bas` | Exported VBA source for review |

1. Open `Automated_Sales_MIS.xlsm`. Review the VBA before enabling macros. The workbook already contains the macro, so importing the separate module again is unnecessary.
2. Go to **Data → Get Data → Data Source Settings**. Under **Data sources in current workbook**, select each old local path and choose **Change Source**. Point the folder source to your extracted `Sales/` directory and each master source to its matching CSV in `Masters/`.
3. If a path still points to the original computer, open **Data → Queries & Connections**, edit the affected query and check its **Source** step. Check the sample-file query as well.
4. Run **Data → Refresh All**. Confirm 50,000 orders and the annual sales total above. Save the workbook.
5. Choose a month in C8, then click **Refresh & Export PDF**. The macro `Refresh_Export_MIS` saves a one-page PDF beside the workbook. The sample PDF in `Dashboard/` is for preview.

## Verify the refresh

Start with the original 12 monthly files. If the separate test file is available, copy `Extra.csv` into `Sales/`. Otherwise, create it there as a CSV with the following two lines.

```csv
OrderID,DayKey,Employee,Product,Customer,Qty,DiscountPct,Status
TEST01,2025-12-31,E0001,P0001,C0001,1,0,Delivered
```

Run **Refresh & Export PDF** after each change. Compare the workbook and the newly exported PDF with these expected values.

| Test stage | Orders | Sales | Gross profit |
| --- | ---: | ---: | ---: |
| Original files | 50,000 | ₹15,03,16,815 | ₹3,65,30,372 |
| With one test order | 50,001 | ₹15,03,17,715 | ₹3,65,30,714 |
| After removing the test file | 50,000 | ₹15,03,16,815 | ₹3,65,30,372 |

Remove only the test file after the test. For an independent check, clear the slicers and confirm that the city PivotTable totals match the annual dashboard. The baseline has 45,003 delivered, 3,008 cancelled and 1,989 pending orders.

## Scope

The workbook is designed for one reporting year. Before adding another year, include year in the target keys and update the dashboard's 12-month lookup ranges. Keep order IDs unique and use the original CSV headers when adding batches.

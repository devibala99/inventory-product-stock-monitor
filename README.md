# Product Inventory Stock-Level Monitor

An Excel workbook I built to track stock levels for 200 products. It flags what is low or out of stock, shows stock value by category and supplier, lists what to reorder, and estimates the cash needed to place those orders.

Data as-of date: 27 October 2026. Days since restock are worked out from this fixed date (stored on the Summary sheet), not from today's date, so the numbers stay the same whenever you open the file.

## Why I built it
Checking 200 products by eye is slow and easy to get wrong. Running out of stock loses sales, and overstocking ties up money. I wanted one place that shows both problems and tells you what to order, from whom, and what it will cost.

## Dashboard
![Dashboard](screenshots/dashboard.png)

![Summary](screenshots/summary.png)

## What I found
- 73 of the 200 products need attention: 11 are out of stock and 62 are low.
- Personal Care has 22 of 24 products on alert (92%) and Electronics has 25 of 35 (71%).
- Placing all 73 orders needs about ₹30.26 lakh. Electronics is 66% of that (₹19.91 lakh). Personal Care has the highest alert rate but needs only 10% (₹3.03 lakh).
- Delta Retail Partners and Indigo Industrial Supply make up 54% of the order budget, and both have long delivery times (7 and 8 days).
- Jasmine General Trading has the most alerts of any supplier (10).
- Grocery and Stationery hold about 67% of all units but only about 37% of the stock value.
- Stock value is about ₹95.73 lakh today and would be about ₹1.26 crore after these orders arrive.

## What I did in Excel
- Cleaned the data with TRIM, UPPER and PROPER, removed duplicates, and added dropdown lists with Data Validation.
- Looked up supplier names, lead times, batch sizes and prices with XLOOKUP and INDEX-MATCH.
- Worked out stock status, stock value, reorder quantity, order quantity, order cost and days since restock with IFS, IF, CEILING, IFERROR and date subtraction.
- Built summaries by category and supplier with SUMIFS, COUNTIFS and AVERAGEIFS, plus check cells that should all show 0.
- Added conditional formatting, three PivotTables, charts and slicers.
- Built a dashboard with KPI cards (using named ranges) and a reorder list that updates by itself using FILTER.

## How the reorder rules work
- Quantity 0 is Out of Stock.
- Quantity below the reorder level is Low Stock.
- Anything else is In Stock.
- Suggested reorder quantity = (2 x reorder level) minus the current quantity. It is 0 for products that are In Stock.
- Final order quantity = the suggested quantity rounded up to whole batches of the supplier's standard reorder quantity (taken from Supplier_Master).
- Order cost = final order quantity x unit price.

## Sheets in the workbook
1. `Dashboard`: KPI cards and charts
2. `Summary`: category and supplier tables, money flow, totals and checks
3. `Pivot`: PivotTables, charts and slicers
4. `Reorder_List`: products that need reordering, with order quantities and cost
5. `Insights`: my business observations and where the evidence is
6. `Inventory_Data`: the main product table
7. `Supplier_Master`: supplier details
8. `Product_Master`: product reference prices
9. `Data_Dictionary`: what each column means
10. `Formula_Log`: the formulas I used

## The data
The 200 products are synthetic, generated for this project. They are not real company data. I added some mistakes on purpose (duplicate rows, extra spaces, wrong capital letters) so I could practise cleaning. I lost the original uncleaned file, so only the cleaned workbook is here. The report describes what was fixed.

## Files
- [Workbook](excel/inventory_stock_monitor.xlsx)
- [Report (PDF)](docs/Inventory_Stock_Monitor_Report.pdf)
- [Screenshots](screenshots/)

## How to open it
Open the workbook in Excel (Microsoft 365 or Excel 2021 or newer, because of the FILTER function). Start with the Dashboard and Summary sheets. If you change any data, go to the Pivot sheet and use Data, then Refresh All.

## Limits
- I used Excel Online, so there are no macros.
- The slicers are on the Pivot sheet and only filter PivotTable 3.
- There is no sales history, so the reorder levels are assumptions.
- Suppliers are assumed to ship in whole standard batches, which adds about 24% to the suggested order units.

## What I would do next
- Add macros to refresh and reset in desktop Excel.
- Connect the slicers to all the PivotTables.
- Test the reorder levels with real sales and supplier lead-time data.

# StockSphere 360 — Project Plan & SQL Server Learning Notes

## Excel work — validation and reconciliation summary

## Excel validation and reconciliation — recovered evidence and audit clarification (24 December 2026)

This section consolidates the Excel work that can be verified from the project conversation. It is intentionally separate from the SQL Server analysis. The user completed Excel source-data validation and reconciliation before moving to SQL Server; Excel is not to be restarted.

### Confirmed Excel checks and results

| Table / field | Excel validation or reconciliation | Confirmed result |
| --- | --- | --- |
| Products — Product_ID | COUNTIF-based occurrence/helper check was used to inspect whether an ID occurred more than once. | The specific ID occurrence shared in the conversation returned 1 (unique for that checked value). This is a checked-value result, not proof that every Product_ID in the column is unique. |
| Products — Product_Category | COUNTBLANK check. | 0 blank category values. |
| Products — Product_Name | Blank-value check was discussed and SQL also confirmed no blank Product_Name values. | SQL confirmed 0 blank Product_Name values. Preserve this as a SQL-confirmed result; do not relabel it as an independently reconciled Excel result unless the original Excel output is available. |
| Products — Product_Cost | Excel total compared with SQL Server total. | Both totals matched at 358.65 USD. |
| Products — Product_Price | Excel total compared with SQL Server total. | Both totals matched at 516.65 USD. |
| Sales — Sale_ID | COUNTIF/helper-column occurrence check and blank check. | The checked Sale_ID occurred once; blank Sale_ID count = 0. The exact helper-column formula text is not present in the recovered record. |
| Sales — Store_ID and Product_ID | Occurrence counts were reviewed. | Repeated Store_ID and Product_ID values are expected in a transaction table because multiple sales can belong to the same store and product. They are not standalone evidence of duplicate Sale_ID records. |
| Sales — Units | Excel completeness result compared with SQL Server. | 829,262 Sales rows; 829,262 non-NULL Units; 0 missing Units. Excel and SQL completeness results matched. |
| Sales — Units total | A separate total-units reconciliation was identified as still needing confirmation. | SQL total Units = 1,090,565. Do not mark this total as Excel-reconciled until the Excel total is checked against it. |
| Inventory — Store_ID | Missing-value check. | 0 missing Store_ID values. |
| Inventory — Product_ID | Missing-value check. | 0 missing Product_ID values. |
| Inventory — Stock_On_Hand | SQL-side validation and later stock analysis. | SQL confirmed 1,593 inventory rows, no unconvertible stock values, 77 zero-stock records, and no negative-stock records. The Excel total-stock cross-check was not confirmed in the recovered notes. |

### Reconciliation status

**Confirmed Excel-to-SQL matches**

- Products total Product_Cost: 358.65 USD.
- Products total Product_Price: 516.65 USD.
- Sales Units completeness: 829,262 populated Units out of 829,262 Sales rows (0 missing).

**Checks performed, but not a confirmed cross-system total reconciliation**

- Product_ID occurrence check for the specific ID shared.
- Product_Category blank check (0).
- Sale_ID occurrence and blank checks (checked ID occurred once; 0 blank Sale_ID).
- Inventory Store_ID and Product_ID missing-value checks (0 each).

**Keep open until original workbook/output is rechecked**

- Full-column uniqueness proof for Products.Product_ID and [Sales.Sale](http://Sales.Sale)_ID.
- Sales total Units reconciliation: compare Excel total with SQL total 1,090,565.
- Inventory total Stock_On_Hand reconciliation: compare Excel total with SQL total 29,742.
- Exact original Excel formula strings and helper-column layout for the checks above. The conversation record available during this recovery preserves the check types and several outputs, but not every formula's literal text or every screenshot/table. Do not fabricate missing formula text.

### Important distinction

The completed Excel stage was source-data validation and reconciliation. It is distinct from building Excel MIS reports or dashboards. The SQL Server stage now continues from the validated dataset; do not repeat Excel validation from scratch.

This section brings the Excel work to the top of the project notes so it is easy to find. It records the Excel checks and cross-checks completed during the source-data validation stage. It does not claim that the separate Excel MIS report/PivotTable deliverables have been built unless those outputs are explicitly confirmed.

### Excel checks completed and documented

| Table | Excel work recorded | Result / interpretation |
| --- | --- | --- |
| Products | Checked Product_ID occurrences using a COUNTIF helper check; checked blank Product_Category and Product_Name cells using COUNTBLANK; compared overall cost and retail-price totals with SQL Server. | The checked Product_ID occurrence was 1 (Unique); Product_Category blanks = 0; SQL confirmed Product_Name blanks = 0. Excel and SQL totals matched: Product_Cost = 358.65 USD and Product_Price = 516.65 USD. A single-row ID check is not a substitute for a full-column duplicate check. |
| Sales | Checked Sale_ID occurrences with a helper-column duplicate check; checked blank Sale_ID cells; reviewed Store_ID and Product_ID occurrence counts. | Sale_ID blank check = 0; the recorded checked ID occurred once. Repeated Store_ID and Product_ID values are expected in transaction data and are not, by themselves, duplicate sales. |
| Sales — Units | Compared the Units completeness result between Excel and SQL Server. | 829,262 Sales rows; 829,262 non-NULL Units; 0 missing Units. Excel and SQL completeness values matched. The overall Units sum (1,090,565) still needs its separate Excel-to-SQL total reconciliation. |
| Inventory | Checked Store_ID and Product_ID missing values and reviewed repeated-value counts. | Missing Store_ID = 0 and missing Product_ID = 0. Repeated IDs are expected because inventory is recorded by store-product combination. |
| Inventory — stock | SQL validation established 1,593 records, 0 missing stock values, 77 zero-stock records, and 0 negative-stock records. | The Excel total Stock_On_Hand cross-check was still pending in the recorded notes; do not mark the stock-unit total as reconciled until both Excel and SQL totals are compared. |

### What this means for the project

- Excel was used as a validation and reconciliation tool alongside SQL Server, not just as a file-import step.
- Confirmed Excel-to-SQL reconciliations: Products total cost and total price; Sales Units completeness.
- Recorded Excel checks: Product_ID occurrence sample, Product_Name/Product_Category blanks, Sale_ID occurrence and blanks, and missing Inventory Store_ID/Product_ID values.
- Checks that remain distinct or pending: full-column Product_ID uniqueness, Sales total Units reconciliation, and Inventory total Stock_On_Hand reconciliation.

### Excel MIS reporting deliverables — status

The project plan calls for inventory-focused Excel MIS reports such as stock by store, stock by product/category, zero-stock items, and inventory valuation. The notes currently document the validation/reconciliation work above, but do not yet contain confirmed outputs or screenshots for those separate MIS reports. Keep those report deliverables marked as pending until they are actually created and reviewed.

---

## Project setup

- **Database platform:** Microsoft SQL Server
- **Database name:** `StockSphere360_DB`
- **Current status:** Database created and source tables imported into SQL Server Management Studio (SSMS).
- **Project focus:** Retail inventory management, stock availability, product movement, store-level inventory, and inventory valuation.

## 1. Create and select the database

The following SQL was used to create the project database and set it as the active database:

```sql
CREATE DATABASE StockSphere360_DB;
GO

USE StockSphere360_DB;
GO
```

## 2. Verify imported tables

Run this query to list all base tables currently available in the selected database:

```sql
USE StockSphere360_DB;
GO

SELECT
    TABLE_SCHEMA,
    TABLE_NAME
FROM INFORMATION_SCHEMA.TABLES
WHERE TABLE_TYPE = 'BASE TABLE'
ORDER BY TABLE_NAME;
```

## 3. Check record counts

Run the following query to return a row count for each table:

```sql
USE StockSphere360_DB;
GO

EXEC sp_MSforeachtable
'SELECT ''?'' AS TableName, COUNT(*) AS TotalRecords FROM ?';
```

**Note:** `sp_MSforeachtable` is an undocumented SQL Server system procedure. If it does not run reliably in your SQL Server installation, we can replace it with a supported dynamic SQL approach.

## 4. Next steps

- [ ]  Run the table-list query and confirm all expected tables are present.
- [ ]  Run the record-count query and record the row counts.
- [ ]  Review table structures, columns, and data types.
- [ ]  Identify primary keys and relationships between tables.
- [ ]  Validate duplicates, missing values, and data consistency.
- [ ]  Build inventory-focused SQL reports and reconciliation checks.
- [ ]  Connect the validated SQL Server data to Power BI for dashboards.

## Working approach

Complete and verify one stage before moving to the next. Do not start reporting until the imported tables and their relationships are understood.

## 5. Preview imported source tables

Use these SELECT statements in SSMS to inspect the contents of each imported table:

```sql
SELECT * FROM products;

SELECT * FROM inventory;

SELECT * FROM sales;

SELECT * FROM stores;

SELECT * FROM data_dictionary;

SELECT * FROM calendar;
```

**Purpose:** Review the columns, sample values, and structure of each table before beginning data validation and relationship analysis.

**Tables to inspect:**

- `products` — product details and attributes.
- `inventory` — inventory or stock records.
- `sales` — sales transactions or sales records.
- `stores` — store information.
- `data_dictionary` — field definitions and dataset guidance.
- `calendar` — date and calendar attributes.

**Next action:** Run each query and review the output. We will use the actual column names and table structures to plan the validation checks.

## 6. Initial source-table review and confirmed data dictionary

The imported tables have now been previewed in SSMS. The field names below are taken from the dataset's `data_dictionary` table.

### Confirmed table and column definitions

| Table | Column | Description |
| --- | --- | --- |
| Products | Product_ID | Product ID |
| Products | Product_Name | Product name |
| Products | Product_Category | Product category |
| Products | Product_Cost | Product cost (USD) |
| Products | Product_Price | Product retail price (USD) |
| Inventory | Store_ID | Store ID |
| Inventory | Product_ID | Product ID |
| Inventory | Stock_On_Hand | Stock quantity for the product at the store |
| Stores | Store_ID | Store ID |
| Stores | Store_Name | Store name |
| Stores | Store_City | City where the store is located |
| Stores | Store_Location | Store location type within the city |
| Stores | Store_Open_Date | Date the store opened |
| Sales | Sale_ID | Sale ID |
| Sales | Date | Transaction date |
| Sales | Store_ID | Store ID |
| Sales | Product_ID | Product ID |
| Sales | Units | Units sold |
| Calendar | Date | Calendar date |

### Products — initial observations

- The preview shared contains 35 products, with Product_ID values from 1 to 35.
- Product attributes include name, category, cost, and retail price.
- Categories observed include Toys, Games, Art & Crafts, Sports & Outdoors, and Electronics.
- Formal checks for duplicate IDs, NULL values, and cost/price validity are still pending.

### Inventory — initial observations

- The table contains store-product stock records with three fields: Store_ID, Product_ID, and Stock_On_Hand.
- Store IDs observed range from 1 to 50; Product IDs range from 1 to 35.
- Some records have zero stock.
- Some store-product combinations are absent from the supplied preview. These are not automatically errors; validate the intended inventory grain and source rules before treating them as missing.
- Duplicate Store_ID + Product_ID combinations, NULL stock values, and stock totals are not yet validated.

### Stores — initial observations

- 50 store records were shared, with Store_ID values from 1 to 50.
- Fields are Store_ID, Store_Name, Store_City, Store_Location, and Store_Open_Date.
- Store location types observed include Residential, Commercial, Downtown, and Airport.
- Multiple stores operate in the same city, so Store_City is not a unique identifier.
- The city text `Cuidad de Mexico` appears in the supplied rows. This may be a spelling inconsistency for `Ciudad de Mexico`; verify against the source before making any correction.
- Store IDs, duplicate names, missing values, and opening-date validity still need formal checks.

### Calendar — initial observations

- The supplied dates run from 2022-01-01 through 2023-09-30.
- The range contains 638 calendar days if every date is present exactly once.
- The sequence appears continuous in the preview, but SQL validation is still required for row count, unique dates, NULLs, and missing dates.

Use this query to validate the Calendar table:

```sql
SELECT
    COUNT(*) AS Total_Rows,
    COUNT(DISTINCT [Date]) AS Unique_Dates,
    MIN([Date]) AS Start_Date,
    MAX([Date]) AS End_Date,
    COUNT([Date]) AS Non_Null_Dates
FROM Calendar;
```

Expected results for a complete, unique daily calendar covering the supplied range: 638 total rows, 638 unique dates, and 638 non-NULL dates.

### Sales — inspection pending

The Sales table is defined by the data dictionary as Sale_ID, Date, Store_ID, Product_ID, and Units. The first 10 transaction rows still need to be reviewed.

```sql
SELECT TOP 10 *
FROM Sales
ORDER BY Sale_ID;
```

### Current review status

- [x]  Confirmed the data dictionary and actual column names.
- [x]  Previewed Products.
- [x]  Previewed Inventory.
- [x]  Previewed Stores.
- [x]  Previewed Calendar.
- [ ]  Preview Sales and confirm its data types and sample values.
- [ ]  Validate row counts, primary/candidate keys, duplicates, NULLs, and value ranges.
- [ ]  Check referential integrity between Products, Stores, Inventory, Sales, and Calendar.
- [ ]  Confirm table grain and relationships before building reports.

**Important:** These are initial observations from the supplied previews, not completed data-quality results. No source data has been changed.

### Calendar date-list review — 23 December 2026

The date values shared from the Calendar table run in daily sequence from **2022-01-01 to 2023-09-30**, with no visible gaps in the supplied list.

- 2022: 365 days
- 2023-01-01 to 2023-09-30: 273 days
- Expected total: **638 dates**

This confirms the expected calendar coverage from the pasted date list. The aggregate SQL check should still be run in SSMS to confirm the actual table row count, distinct-date count, and NULL count.

## 7. Confirmed data dictionary clarification and validation approach

The data dictionary descriptions were reviewed again and clarified as follows:

- [**Stores.Store](http://Stores.Store)_City:** City in Mexico where the store is located.
- [**Stores.Store](http://Stores.Store)_Location:** Location in the city where the store is located.
- All other table and field definitions remain as listed in the confirmed data dictionary above.

### Calendar table inspection

The following query was used to display the Calendar table:

```sql
SELECT *
FROM Calendar;
```

The aggregate validation query to confirm the calendar coverage is:

```sql
SELECT
    COUNT(*) AS Total_Rows,
    COUNT(DISTINCT [Date]) AS Unique_Dates,
    MIN([Date]) AS Start_Date,
    MAX([Date]) AS End_Date
FROM Calendar;
```

### Agreed data-validation approach

Before creating reports or dashboards, validate the source data using **both SQL Server and Excel**.

**SQL Server validation**

- Check total row counts and distinct record counts.
- Check primary/candidate keys and duplicate records.
- Identify NULL and blank values.
- Check numeric and date ranges, including invalid or unexpected values.
- Validate relationships and unmatched IDs between Products, Inventory, Stores, Sales, and Calendar.
- Check the expected grain of each table and inventory store-product combinations.

**Excel validation**

- Cross-check row counts and key fields against SQL results.
- Use filters, conditional formatting, and suitable formulas to identify duplicates, blanks, invalid values, and outliers.
- Reconcile selected totals and category/store-level summaries against SQL query results.
- Keep the original source data unchanged; record findings before making any approved corrections.

**Working sequence:** Complete the SQL checks, perform corresponding Excel cross-checks, document issues and findings, and only then proceed to inventory-focused reporting and Power BI.

No data corrections have been made. Validation results are pending until the checks are run and reviewed.

## 8. Products table — validation progress (23 December 2026)

Products validation has started using SQL Server and Excel. The following checks and observations have been completed or attempted.

### Confirmed SQL checks

**1. Product name completeness**

Query:

```sql
SELECT
    COUNT(*) AS Total_Products,
    COUNT(Product_Name) AS Non_Null_Product_Names,
    SUM(CASE
        WHEN Product_Name IS NULL
             OR LTRIM(RTRIM(Product_Name)) = ''
        THEN 1
        ELSE 0
    END) AS Missing_Product_Names
FROM Products;
```

Observed result: Total_Products = 35, Non_Null_Product_Names = 35, Missing_Product_Names = 0.

Finding: All 35 products have a non-NULL, non-blank Product_Name.

**2. Selling price compared with product cost**

Query:

```sql
SELECT
    Product_ID,
    Product_Name,
    Product_Cost,
    Product_Price
FROM Products
WHERE Product_Price <= Product_Cost;
```

Observed result: No rows returned.

Finding: No product was found with Product_Price less than or equal to Product_Cost. All returned records therefore satisfy Product_Price > Product_Cost, based on this check.

**3. Product category-wise cost and price summary**

Query:

```sql
SELECT
    Product_Category,
    SUM(Product_Cost) AS Total_Cost,
    SUM(Product_Price) AS Total_Price
FROM Products
GROUP BY Product_Category
ORDER BY Total_Price DESC;
```

Observed results:

| Product Category | Total Cost (USD) | Total Price (USD) |
| --- | --- | --- |
| Toys | 104.91 | 143.91 |
| Sports & Outdoors | 71.93 | 106.93 |
| Art & Crafts | 71.92 | 104.92 |
| Games | 66.92 | 98.92 |
| Electronics | 42.97 | 61.97 |

Findings:

- Toys has the highest category-level total cost (104.91) and total price (143.91).
- Electronics has the lowest category-level total cost (42.97) and total price (61.97).
- These are sums of product-level cost and price fields by category. They are not inventory valuation or sales revenue.

### Excel cross-checks reported

- Product_ID row-level COUNTIF check returned 1 for the checked ID, with status "Unique". This confirms that the checked ID occurs once; a full-column review is still needed before concluding every Product_ID is unique.
- COUNTBLANK on Product_Category returned 0, indicating no blank category cells in the Excel table.
- COUNTBLANK on Product_Name was run; the corresponding SQL check confirms 0 missing or blank names.

### Checks still pending

- [ ]  Record the SQL result for missing/blank Product_Category values. The query was prepared, but its output has not yet been confirmed.
- [ ]  Complete a full-table Product_ID duplicate check, not just a single-row COUNTIF check.
- [ ]  Confirm missing Product_Cost and Product_Price values. The initial output was not fully visible; a clearer SQL result is still required.
- [ ]  Cross-check the category-wise SQL totals in Excel if needed.

Missing/blank category query:

```sql
SELECT
    COUNT(*) AS Total_Products,
    COUNT(Product_Category) AS Non_Null_Categories,
    SUM(CASE
        WHEN Product_Category IS NULL
             OR LTRIM(RTRIM(Product_Category)) = ''
        THEN 1
        ELSE 0
    END) AS Missing_Categories
FROM Products;
```

Missing cost and price query:

```sql
SELECT
    COUNT(*) AS Total_Products,
    SUM(CASE WHEN Product_Cost IS NULL THEN 1 ELSE 0 END) AS Missing_Cost,
    SUM(CASE WHEN Product_Price IS NULL THEN 1 ELSE 0 END) AS Missing_Price
FROM Products;
```

A no-row result from the price-versus-cost query is a successful check for that condition only; it does not replace NULL/blank checks. No source data has been modified.

### Products — overall cost and price reconciliation

The following SQL query was run to calculate overall product cost and retail price totals:

```sql
SELECT
    SUM(Product_Cost) AS Total_Cost,
    SUM(Product_Price) AS Total_Price
FROM Products;
```

Observed SQL results:

- Total_Cost: **358.65 USD**
- Total_Price: **516.65 USD**

The user also completed an Excel-to-SQL data reconciliation for these two totals and confirmed that both values match in Excel and SQL Server.

Finding: Overall Product_Cost and Product_Price totals are reconciled successfully between SQL Server and Excel. This confirms agreement for these two aggregate checks; it does not by itself establish that every individual row or all Products fields are fully validated.

## 9. Sales table — validation progress (23 December 2026)

### Excel checks completed

- Sale_ID duplicate check: the helper-column check was completed across the Sales table; the recorded sample result was 1 occurrence and the status was Unique.
- Sale_ID missing-value check: `COUNTBLANK(sales[Sale_ID])` returned 0. No blank Sale_ID cells were found.
- Store_ID and Product_ID occurrence counts were also reviewed. These fields are expected to repeat in a transaction table because a store can record many sales and a product can appear in many transactions. Their repeated counts are not, by themselves, duplicate-record errors.

### Validation interpretation

- Sale_ID is the transaction identifier and should be unique for every row.
- Store_ID and Product_ID are reference fields; repeated values are normal.
- No source data has been changed.

### SQL Server checks — next

- Confirm total rows, non-NULL Sale_ID values, and missing Sale_ID values.
- Check for duplicate Sale_ID values across the full table.
- Check for NULL or blank values in other required Sales fields (Date, Store_ID, Product_ID, Units) after the Sale_ID checks.

### Sales table — additional SQL Server results

**1. Sale_ID duplicate check**

Query:

```sql
SELECT
    Sale_ID,
    COUNT(*) AS Occurrence_Count
FROM Sales
GROUP BY Sale_ID
HAVING COUNT(*) > 1
ORDER BY Occurrence_Count DESC;
```

Observed result: No rows returned.

Finding: No repeated Sale_ID values were found. This confirms the duplicate check passed for Sale_ID. The separate NULL check is still required to confirm every row has an ID.

**2. Product_ID occurrence review**

The grouped query returned all 35 Product_ID values, each appearing multiple times in Sales. This is expected: products can be sold across many transactions. Repeated Product_ID values are not duplicate transaction records.

**3. Total units sold**

Query:

```sql
SELECT SUM(Units) AS Total_Units
FROM Sales;
```

Observed result: **1,090,565 total units**.

Finding: The sum of Units across the Sales table is 1,090,565. This is a baseline sales-volume measure; it should be cross-checked against Excel for reconciliation.

**Still pending:** Confirm SQL NULL counts for Sale_ID and the other required Sales fields, and reconcile Total_Units with Excel.

### Sales table — Units completeness and Excel-to-SQL reconciliation

SQL validation returned:

| Metric | Result |
| --- | --- |
| Total Sales rows | 829,262 |
| Non-NULL Units | 829,262 |
| Missing Units | 0 |

Finding: Every Sales row has a non-NULL Units value.

The user confirmed that the corresponding Excel and SQL Server values match. The Units completeness check is therefore reconciled between Excel and SQL Server.

Note: This check identifies NULL values only. Zero or negative Units values require a separate business-rule check.

## Inventory table — validation progress (23 December 2026)

### Excel validation

| Check | Result | Status |
| --- | --- | --- |
| Store_ID repeated-value occurrence count (sample checked) | 35 | Repeated values; expected in inventory |
| Product_ID repeated-value occurrence count (sample checked) | 50 | Repeated values; expected in inventory |
| Missing Store_ID values | 0 | No missing values |
| Missing Product_ID values | 0 | No missing values |

Repeated Store_ID and Product_ID values are expected because each store can stock multiple products and each product can be stocked at multiple stores. These individual-column repeats are not duplicate inventory records.

### SQL validation — duplicate store/product combinations

```sql
SELECT
    Store_ID,
    Product_ID,
    COUNT(*) AS Occurrence_Count
FROM Inventory
GROUP BY Store_ID, Product_ID
HAVING COUNT(*) > 1
ORDER BY Occurrence_Count DESC;
```

Result: no rows returned. No duplicate Store_ID + Product_ID combinations were found.

### SQL validation — stock quantity completeness and validity

```sql
SELECT
    COUNT(*) AS Total_Records,
    SUM(CASE WHEN Stock_On_Hand IS NULL THEN 1 ELSE 0 END) AS Missing_Stock,
    SUM(CASE WHEN Stock_On_Hand = 0 THEN 1 ELSE 0 END) AS Zero_Stock,
    SUM(CASE WHEN Stock_On_Hand < 0 THEN 1 ELSE 0 END) AS Negative_Stock
FROM Inventory;
```

| Check | Result | Interpretation |
| --- | --- | --- |
| Total inventory records | 1,593 | Total rows checked |
| Missing stock values | 0 | No missing stock values |
| Zero-stock records | 77 | Products with no stock at those store locations |
| Negative-stock records | 0 | No negative stock values |

### Pending — Excel and SQL reconciliation

Calculate `SUM(Stock_On_Hand)` in Excel and compare it with the SQL Server total:

```sql
SELECT SUM(Stock_On_Hand) AS Total_Stock
FROM Inventory;
```

Record both totals and confirm whether they match.

## 10. Session update — 23 December 2026

### Database platform decision

The project workflow moved to **PostgreSQL** after the Excel import difficulties encountered with SQL Server. The working database name remains `StockSphere360_DB`. Continue the project in PostgreSQL rather than maintaining parallel SQL Server and PostgreSQL workflows. SQL syntax should be adapted to PostgreSQL where needed.

### Validation progress consolidated

| Table | Confirmed progress | Remaining work |
| --- | --- | --- |
| Calendar | 638 dates expected and checked from 2022-01-01 to 2023-09-30; SQL output showed 638 total and 638 unique dates with no difference. | Retain as validated, and check relationships to Sales. |
| Products | 35 products; 35 non-blank product names; no products with selling price less than or equal to cost; category cost and price summaries completed. Overall cost = 358.65 USD and retail price = 516.65 USD; Excel and SQL totals match. | Finish full Product_ID duplicate check and confirm missing category, cost, and price counts. |
| Sales | 829,262 rows; Sale_ID duplicate query returned no rows; Excel Sale_ID blank check returned 0; Units has 829,262 non-NULL values; total Units = 1,090,565. Excel and SQL Units completeness values match. | Confirm missing Sale_ID, Date, Store_ID, and Product_ID values; reconcile total Units with Excel; check zero/negative Units and date range. |
| Inventory | 1,593 records; no duplicate Store_ID + Product_ID combinations; 0 missing stock values; 77 zero-stock records; 0 negative-stock records. Excel checks found no missing Store_ID or Product_ID values. | Calculate and reconcile total Stock_On_Hand between Excel and SQL. Check unmatched Store_ID and Product_ID references. |

### Important validation interpretation

- Repeated Store_ID and Product_ID values in Sales and Inventory are expected because these are reference fields in one-to-many or store-product records. Check the correct composite/business key rather than treating repeated individual IDs as duplicates.
- For Inventory, the candidate grain is one row per Store_ID + Product_ID combination.
- For Sales, Sale_ID is the transaction identifier and should be unique.
- A query returning no rows for a duplicate or invalid-condition check means no records met that condition; it does not replace separate NULL/blank checks.
- No source data has been modified. Findings are validation results, not data corrections.

### Next working session — Excel MIS reports, SQL analysis, and Power BI

Proceed in stages, based on available time. Do not rush into dashboard building before the reporting logic is checked.

1. **Excel MIS reports:** Build inventory-focused reports using PivotTables or suitable formulas. Start with stock by store, stock by product/category, zero-stock items, and inventory valuation using available product cost and stock quantities. Keep report totals traceable to the source tables.
2. **SQL analysis:** Complete remaining NULL, duplicate, range, and referential-integrity checks. Then write inventory queries for total stock, zero-stock products, stock by store, stock by category, and inventory valuation. Reconcile key totals with Excel.
3. **Power BI:** Once the Excel and SQL results agree, connect the validated tables, establish relationships, and build an inventory-focused dashboard with appropriate KPIs, visuals, and slicers.

### Session checkpoint

- [x]  Reviewed Products, Sales, Inventory, and Calendar validation progress.
- [x]  Confirmed key duplicate and completeness checks listed above.
- [x]  Agreed to continue with Excel MIS reporting, SQL analysis, and then Power BI.
- [ ]  Complete pending data-quality checks and reconciliations.
- [ ]  Build Excel inventory MIS reports.
- [ ]  Build and validate PostgreSQL inventory analysis queries.
- [ ]  Create the Power BI inventory dashboard.

**Working principle:** Excel reports and SQL outputs should reconcile before the Power BI dashboard is treated as final. If time is limited, finish one stage properly and continue the next stage in the following session.

## 10. StockSphere 360 — SQL Server business analysis session (24 December 2026)

### Confirmed working platform and project sequence

- SQL analysis is being performed in **Microsoft SQL Server Management Studio (SSMS)**, using T-SQL.
- Excel data validation and reconciliation have already been completed; do not repeat the Excel stage.
- Current sequence: **Excel validation/reconciliation (completed) → SQL Server business analysis → Power BI dashboards**.
- Power BI will use durable SQL Server tables/views as its data sources. Temporary tables, if used later for intermediate analysis, are session-scoped and should not be treated as persistent dashboard sources.
- Work one query at a time, interpret the result, then proceed.

### Query 1 — Monthly sales performance

**Business objective:** Analyse monthly units sold, sales revenue, product cost, and gross profit.

```sql
SELECT
    YEAR(s.[Date]) AS Sales_Year,
    MONTH(s.[Date]) AS Sales_Month,
    SUM(s.Units) AS Total_Units_Sold,
    SUM(s.Units * p.Product_Price) AS Sales_Revenue,
    SUM(s.Units * p.Product_Cost) AS Total_Cost,
    SUM(s.Units * (p.Product_Price - p.Product_Cost)) AS Gross_Profit
FROM Sales s
INNER JOIN Products p
    ON s.Product_ID = p.Product_ID
GROUP BY YEAR(s.[Date]), MONTH(s.[Date])
ORDER BY Sales_Year, Sales_Month;
```

**Observed result coverage:** January 2022 through September 2023.

**Findings from the returned monthly output:**

- Highest monthly revenue: March 2023, approximately **883,515.64**.
- Highest monthly units sold: March 2023, **69,336 units**.
- Highest monthly gross profit: December 2022, **246,078**.
- Lowest monthly revenue in the returned period: August 2022, approximately **489,422.73**.
- Revenue leadership and gross-profit leadership differ, so both measures should be monitored.
- These revenue and gross-profit calculations use the current Product_Cost and Product_Price master values applied to historical sales; treat them as an analytical estimate unless historical prices/costs are available.

### Query 2 — Product category performance

**Business objective:** Compare units, revenue, cost, gross profit, and gross-profit margin by category.

```sql
SELECT
    p.Product_Category,
    SUM(s.Units) AS Total_Units_Sold,
    CAST(SUM(s.Units * p.Product_Price) AS DECIMAL(18,2)) AS Sales_Revenue,
    CAST(SUM(s.Units * p.Product_Cost) AS DECIMAL(18,2)) AS Total_Cost,
    CAST(SUM(s.Units * (p.Product_Price - p.Product_Cost)) AS DECIMAL(18,2)) AS Gross_Profit,
    CAST(
        SUM(s.Units * (p.Product_Price - p.Product_Cost)) * 100.0
        / NULLIF(SUM(s.Units * p.Product_Price), 0)
        AS DECIMAL(10,2)
    ) AS Profit_Margin_Percentage
FROM Sales s
INNER JOIN Products p
    ON s.Product_ID = p.Product_ID
GROUP BY p.Product_Category
ORDER BY Sales_Revenue DESC;
```

**Observed results:**

| Category | Units sold | Sales revenue | Total cost | Gross profit | Margin |
| --- | --- | --- | --- | --- | --- |
| Toys | 267,200 | 5,093,241.00 | 4,013,714.00 | 1,079,527.00 | 21.20% |
| Art & Crafts | 325,574 | 2,705,364.26 | 1,952,010.26 | 753,354.00 | 27.85% |
| Electronics | 134,075 | 2,246,771.25 | 1,245,334.25 | 1,001,437.00 | 44.57% |
| Games | 194,673 | 2,226,836.27 | 1,552,843.27 | 673,993.00 | 30.27% |
| Sports & Outdoors | 169,043 | 2,172,359.57 | 1,666,641.57 | 505,718.00 | 23.28% |

**Business findings:**

- Toys leads category revenue and gross profit.
- Art & Crafts has the highest unit volume.
- Electronics has the highest gross-profit margin (44.57%).
- Sports & Outdoors has the lowest gross profit in this result.
- Revenue, gross profit, units, and margin provide different perspectives; do not treat them as interchangeable.

### Query 3 — Store-wise sales performance

**Business objective:** Rank stores by units sold, sales revenue, and gross profit.

```sql
SELECT
    st.Store_ID,
    st.Store_Name,
    st.Store_City,
    SUM(s.Units) AS Total_Units_Sold,
    CAST(SUM(s.Units * p.Product_Price) AS DECIMAL(18,2)) AS Sales_Revenue,
    CAST(SUM(s.Units * (p.Product_Price - p.Product_Cost)) AS DECIMAL(18,2)) AS Gross_Profit
FROM Sales s
INNER JOIN Products p
    ON s.Product_ID = p.Product_ID
INNER JOIN Stores st
    ON s.Store_ID = st.Store_ID
GROUP BY st.Store_ID, st.Store_Name, st.Store_City
ORDER BY Sales_Revenue DESC;
```

**Observed findings from the 50-store output:**

- Highest revenue, units sold, and gross profit: **Maven Toys Ciudad de Mexico 2** (Store_ID 31): 42,757 units, revenue **554,553.43**, gross profit **169,856**.
- Second-highest revenue store: **Maven Toys Guadalajara 3** (Store_ID 30): revenue **449,354.91**.
- Lowest revenue in the supplied output: **Maven Toys Campeche 2** (Store_ID 26): revenue **206,055.23**.
- Store-level comparisons can guide further investigation of local demand and product mix; sales alone do not explain the cause of performance differences.

### Query 4 — Inventory overview and NVARCHAR conversion

**Initial issue:** SQL Server returned error 8117 because `Inventory.Stock_On_Hand` is stored as `NVARCHAR(50)`; SUM cannot be applied directly to an NVARCHAR expression.

**Data-type check:**

```sql
SELECT DATA_TYPE, CHARACTER_MAXIMUM_LENGTH
FROM INFORMATION_SCHEMA.COLUMNS
WHERE TABLE_NAME = 'Inventory'
  AND COLUMN_NAME = 'Stock_On_Hand';
```

Observed result: `nvarchar`, length **50**.

**Conversion-quality check:**

```sql
SELECT Stock_On_Hand
FROM Inventory
WHERE TRY_CONVERT(DECIMAL(18,2), Stock_On_Hand) IS NULL;
```

Observed result: no rows. All existing Stock_On_Hand values in this check could be converted to numeric values.

**Corrected inventory overview query:**

```sql
SELECT
    COUNT(*) AS Total_Inventory_Records,
    COUNT(DISTINCT Store_ID) AS Total_Stores,
    COUNT(DISTINCT Product_ID) AS Total_Products,
    SUM(TRY_CONVERT(INT, Stock_On_Hand)) AS Total_Stock_Units,
    AVG(TRY_CONVERT(DECIMAL(18,2), Stock_On_Hand)) AS Average_Stock_Per_Record,
    MIN(TRY_CONVERT(INT, Stock_On_Hand)) AS Minimum_Stock,
    MAX(TRY_CONVERT(INT, Stock_On_Hand)) AS Maximum_Stock
FROM Inventory;
```

**Observed output:**

| Metric | Result |
| --- | --- |
| Inventory records | 1,593 |
| Distinct stores | 50 |
| Distinct products | 35 |
| Total stock units | 29,742 |
| Average stock per inventory record | 18.670433 |
| Minimum stock | 0 |
| Maximum stock | 139 |

**Interpretation:**

- Inventory contains 1,593 store-product records.
- The theoretical full grid is 50 × 35 = 1,750 store-product combinations. The difference is **157 combinations**; this is a prompt for a missing-combination investigation, not proof of an error. Some stores may not carry every product.
- Source column remains unchanged. Use TRY_CONVERT in analysis until a deliberate, approved schema change is considered.

### Query 5 — Store-level zero-stock records

An initial query grouped by product and returned products whose total stock across all stores was zero. It returned no rows. This means no product had zero aggregate stock across all its recorded store locations; it does **not** mean there are no store-level stockouts.

**Corrected store-product stockout query:**

```sql
SELECT
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,
    TRY_CONVERT(INT, i.Stock_On_Hand) AS Stock_On_Hand
FROM Inventory i
INNER JOIN Stores st
    ON i.Store_ID = st.Store_ID
INNER JOIN Products p
    ON i.Product_ID = p.Product_ID
WHERE TRY_CONVERT(INT, i.Stock_On_Hand) = 0
ORDER BY st.Store_Name, p.Product_Name;
```

Observed output: **77 zero-stock store-product records** (consistent with the earlier inventory validation result). These are local stockouts even when the product has stock elsewhere in the network.

### Query 6 — Products with the most store-level stockouts

**Business objective:** Count the number of stores with zero stock for each product.

```sql
SELECT
    p.Product_ID,
    p.Product_Name,
    p.Product_Category,
    COUNT(*) AS Zero_Stock_Store_Count
FROM Inventory i
INNER JOIN Products p
    ON i.Product_ID = p.Product_ID
WHERE TRY_CONVERT(INT, i.Stock_On_Hand) = 0
GROUP BY p.Product_ID, p.Product_Name, p.Product_Category
ORDER BY Zero_Stock_Store_Count DESC, p.Product_Name;
```

**Observed results:**

| Product | Category | Stores with zero stock |
| --- | --- | --- |
| Playfoam | Art & Crafts | 13 |
| Hot Wheels 5-Pack | Toys | 12 |
| Etch A Sketch | Art & Crafts | 7 |
| Dino Egg | Toys | 6 |
| Foam Disk Launcher | Sports & Outdoors | 6 |
| Mini Ping Pong Set | Sports & Outdoors | 6 |
| Action Figure | Toys | 5 |
| Animal Figures | Toys | 3 |
| Plush Pony | Toys | 3 |
| Teddy Bear | Toys | 3 |
| Chutes & Ladders | Games | 2 |
| Gamer Headphones | Electronics | 2 |
| Toy Robot | Electronics | 2 |
| Barrel O' Slime | Art & Crafts | 1 |
| Classic Dominoes | Games | 1 |
| Glass Marbles | Games | 1 |
| Jenga | Games | 1 |
| Mr. Potatohead | Toys | 1 |
| Splash Balls | Sports & Outdoors | 1 |
| Supersoaker Water Gun | Sports & Outdoors | 1 |

**Business findings:**

- Playfoam has the most zero-stock store records (13), followed by Hot Wheels 5-Pack (12).
- These are stockout-frequency indicators, not proof of high demand or fast movement.
- Replenishment decisions should compare zero stock with sales demand, recent product movement, and stock available at other stores.

### Query 7 — Category-wise stockout percentage (prepared; result pending)

**Business objective:** Compare the percentage of existing inventory records with zero stock by product category.

```sql
SELECT
    p.Product_Category,
    COUNT(*) AS Total_Inventory_Records,
    SUM(
        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0 THEN 1
            ELSE 0
        END
    ) AS Zero_Stock_Records,
    CAST(
        SUM(
            CASE
                WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0 THEN 1.0
                ELSE 0
            END
        ) * 100.0 / COUNT(*)
        AS DECIMAL(10,2)
    ) AS Stockout_Percentage,
    SUM(TRY_CONVERT(INT, i.Stock_On_Hand)) AS Total_Stock_Units
FROM Inventory i
INNER JOIN Products p
    ON i.Product_ID = p.Product_ID
GROUP BY p.Product_Category
ORDER BY Stockout_Percentage DESC;
```

**Status:** Query shared for execution; result has not yet been provided. The percentage denominator is the existing inventory records in each category, not all possible store-product combinations.

### Session checkpoint and next steps

- [x]  Monthly sales performance query and interpretation.
- [x]  Product category performance query and interpretation.
- [x]  Store-wise sales performance query and interpretation.
- [x]  Inventory overview; resolved NVARCHAR aggregation using TRY_CONVERT.
- [x]  Identified store-level zero-stock records.
- [x]  Ranked products by number of stores with zero stock.
- [ ]  Execute Query 7 and interpret category-wise stockout percentages.
- [ ]  Investigate missing store-product combinations (1,750 theoretical combinations vs 1,593 recorded inventory rows).
- [ ]  Analyse stock by store, product, and category.
- [ ]  Compare inventory availability with sales demand and product movement.
- [ ]  Calculate inventory valuation using stock quantity and product cost.
- [ ]  Build further SQL analysis using CTEs and window functions where useful.
- [ ]  Create durable SQL Server views for Power BI.
- [ ]  Build and validate the Power BI inventory and sales dashboards.

**Working principle:** A stockout count identifies where stock is zero, but replenishment recommendations require demand context. Keep findings, assumptions, and pending checks clearly separated.

### Query 7 — Category-wise stockout percentage (completed)

**Business objective:** Compare zero-stock frequency across product categories using the existing inventory records as the denominator.

**Query result:**

| Category | Inventory records | Zero-stock records | Stockout percentage | Total stock units |
| --- | --- | --- | --- | --- |
| Toys | 447 | 33 | 7.38% | 7,553 |
| Art & Crafts | 397 | 21 | 5.29% | 8,635 |
| Sports & Outdoors | 323 | 14 | 4.33% | 4,981 |
| Electronics | 149 | 4 | 2.68% | 2,418 |
| Games | 277 | 5 | 1.81% | 6,155 |

**Business findings:**

- Toys has the highest stockout percentage (7.38%) and the largest number of zero-stock records (33).
- Art & Crafts is second by stockout percentage (5.29%).
- Games has the lowest stockout percentage (1.81%), with 5 zero-stock records out of 277.
- These rates describe the proportion of existing inventory records with zero stock. They do not measure lost sales, demand, or the probability of a future stockout.
- Replenishment priority should be assessed by combining stockout frequency with product/store sales demand and available stock elsewhere.
- Query 7 is now completed; the category-wise stockout percentage task is no longer pending.

## SQL analysis — Query 8: Missing store-product inventory combinations

**Purpose:** Check coverage of the theoretical Store × Product grid. There are 50 stores and 35 products, so the theoretical maximum is 1,750 combinations. The Inventory table contains 1,593 records, leaving 157 combinations absent from the table. An absent combination is not automatically a data error; some stores may not carry every product. This query identifies the exact pairs for business review.

```sql
SELECT
    st.Store_ID,
    st.Store_Name,
    p.Product_ID,
    p.Product_Name,
    p.Product_Category
FROM Stores st
CROSS JOIN Products p
LEFT JOIN Inventory i
    ON i.Store_ID = st.Store_ID
   AND i.Product_ID = p.Product_ID
WHERE i.Store_ID IS NULL
ORDER BY st.Store_Name, p.Product_Name;
```

**Expected review:** The result should list 157 absent Store_ID + Product_ID pairs if all table counts remain unchanged and each existing Inventory pair is unique. Run the query in SSMS and share the result or row count before interpreting these as assortment gaps.

**Status:** Prepared — awaiting execution and result. Do not classify the missing combinations as stockouts; zero stock is a present Inventory record with Stock_On_Hand = 0, whereas a missing combination has no Inventory row.

## SQL analysis — Query 8: Missing store-product combinations (completed)

**Observed output:** The query returned the missing Store_ID + Product_ID pairs. The result contains 157 absent combinations, consistent with the theoretical grid of 50 stores × 35 products (1,750) minus 1,593 Inventory records, assuming the Inventory table has no duplicate store-product pairs.

**Pattern observed in the supplied result:**

- Many stores are missing the same six products: Chutes & Ladders, Classic Dominoes, Jenga, Mini Basketball Hoop, Monopoly, and Uno Card Game.
- Maven Toys Puebla 3 shows a different and broader assortment gap in the supplied output, including products across several categories.
- This pattern may reflect store-level product assortment rules. It is not enough, by itself, to label the missing rows as data errors.
- A missing Inventory row is not the same as a present row with Stock_On_Hand = 0. The latter was analysed separately in Queries 5–7.

**Interpretation:** Treat these as assortment/coverage gaps for business review. Before calling them errors, confirm whether every store is expected to carry all 35 products and whether the source system intentionally omits non-assorted products.

**Status:** Query 8 executed; result reviewed.

## SQL analysis — Query 9: Missing products by store (next)

**Business objective:** Count how many product combinations are absent from each store's Inventory records. This helps identify whether missing assortment is consistent across stores or concentrated in particular stores.

```sql
WITH Missing_Products AS
(
    SELECT
        st.Store_ID,
        st.Store_Name,
        p.Product_ID
    FROM Stores st
    CROSS JOIN Products p
    LEFT JOIN Inventory i
        ON i.Store_ID = st.Store_ID
       AND i.Product_ID = p.Product_ID
    WHERE i.Store_ID IS NULL
)
SELECT
    Store_ID,
    Store_Name,
    COUNT(*) AS Missing_Product_Count
FROM Missing_Products
GROUP BY Store_ID, Store_Name
ORDER BY Missing_Product_Count DESC, Store_Name;
```

**Status:** Prepared for execution in SSMS; output is pending. Review the store-level counts before deciding whether the pattern indicates a deliberate assortment policy or a data-quality issue.

### Query 9 — Missing products by store (completed)

**Observed result:** The query returned 25 stores with missing product combinations. The counts are:

| Store | Missing products |
| --- | --- |
| Maven Toys Puebla 3 (Store_ID 44) | 13 |
| Maven Toys Chilpancingo 1 (35) | 6 |
| Maven Toys Ciudad de Mexico 2 (31) | 6 |
| Maven Toys Ciudad de Mexico 4 (45) | 6 |
| Maven Toys Ciudad Victoria 1 (25) | 6 |
| Maven Toys Cuernavaca 1 (11) | 6 |
| Maven Toys Durango 1 (43) | 6 |
| Maven Toys Guadalajara 2 (3) | 6 |
| Maven Toys Guadalajara 3 (30) | 6 |
| Maven Toys Guadalajara 4 (46) | 6 |
| Maven Toys Guanajuato 1 (14) | 6 |
| Maven Toys Hermosillo 1 (32) | 6 |
| Maven Toys La Paz 1 (5) | 6 |
| Maven Toys Mexicali 2 (13) | 6 |
| Maven Toys Monterrey 1 (2) | 6 |
| Maven Toys Monterrey 4 (47) | 6 |
| Maven Toys Oaxaca 1 (27) | 6 |
| Maven Toys Puebla 2 (28) | 6 |
| Maven Toys Santiago 1 (21) | 6 |
| Maven Toys Toluca 1 (17) | 6 |
| Maven Toys Toluca 2 (40) | 6 |
| Maven Toys Tuxtla Gutierrez 1 (15) | 6 |
| Maven Toys Xalapa 1 (29) | 6 |
| Maven Toys Xalapa 2 (39) | 6 |
| Maven Toys Zacatecas 1 (20) | 6 |

**Key findings:**

- 24 stores have exactly 6 missing product combinations each.
- Maven Toys Puebla 3 has the largest gap, with 13 missing combinations.
- The 25 listed stores account for 157 missing combinations in total (24 × 6 + 13 = 157).
- The consistent six-product gap across 24 stores suggests a common assortment pattern may exist. Puebla 3's larger and different gap deserves separate review.
- These are missing Inventory rows, not confirmed zero-stock records or confirmed data errors. Validate the intended store assortment with the business/source rules before classifying them.

**Status:** Query 9 executed and result reviewed.

---

## SQL stored procedures — Power BI preparation

### Stored Procedure 1: Store-product inventory and sales summary

**Procedure name:** `dbo.usp_StoreProduct_InventorySales`

**Purpose:** Prepare a complete store-product-level dataset combining store details, product details, current inventory, and units sold within a user-selected date range. This output is intended as a reusable data source for the StockSphere 360 Power BI inventory and sales dashboard.

**SQL Server procedure:**

```sql
CREATE OR ALTER PROCEDURE dbo.usp_StoreProduct_InventorySales
    @StartDate DATE,
    @EndDate DATE
AS
BEGIN
    SET NOCOUNT ON;

    WITH SalesSummary AS
    (
        SELECT
            Store_ID,
            Product_ID,
            SUM(Units) AS Units_Sold
        FROM Sales
        WHERE [Date] >= @StartDate
          AND [Date] < DATEADD(DAY, 1, @EndDate)
        GROUP BY
            Store_ID,
            Product_ID
    )

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,
        i.Stock_On_Hand,
        COALESCE(s.Units_Sold, 0) AS Units_Sold
    FROM Stores st
    CROSS JOIN Products p
    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
       AND p.Product_ID = i.Product_ID
    LEFT JOIN SalesSummary s
        ON st.Store_ID = s.Store_ID
       AND p.Product_ID = s.Product_ID
    ORDER BY
        st.Store_ID,
        p.Product_ID;
END;
```

**Execution example:**

```sql
EXEC dbo.usp_StoreProduct_InventorySales
    @StartDate = '2022-01-01',
    @EndDate   = '2023-09-30';
```

**Output structure:**

| Column | Description |
| --- | --- |
| Store_ID | Unique store identifier |
| Store_Name | Store name |
| Store_City | Store city |
| Product_ID | Product identifier |
| Product_Name | Product name |
| Product_Category | Product category |
| Stock_On_Hand | Current recorded inventory quantity; remains NULL where an Inventory row is absent |
| Units_Sold | Total units sold for the selected date range; returns 0 where no matching sales exist |

**Result and validation notes:**

- The procedure was created and executed successfully in SQL Server; the result was returned and reviewed.
- The query generates the complete store-product combination set using a CROSS JOIN: 50 stores × 35 products = 1,750 combinations.
- LEFT JOINs preserve combinations even when no Inventory or SalesSummary record exists.
- A missing Inventory record remains NULL. It must not be interpreted automatically as zero stock.
- COALESCE converts only missing sales totals to 0.
- The date filter includes the full end date, including rows with a time component, by using an exclusive upper boundary of the following day.
- The procedure accepts start and end dates as parameters so the reporting period can be changed when the procedure is executed.

**Power BI use:** This result can support store-level and product-level inventory coverage, stock availability, and units-sold analysis. Further procedures can be designed for specific dashboard requirements after this output is validated in the reporting workflow.

**Status:** First stored procedure completed and executed. Next step: develop the next dashboard-focused stored procedure, one at a time.

### Stored Procedure 2: Store-wise inventory summary

**Procedure name:** `dbo.usp_Store_InventorySummary`

**Purpose:** Summarise recorded inventory at store level for Power BI comparisons. The procedure reports the number of product inventory records, total stock units, inventory value at product cost, potential retail value at product price, and the number of recorded zero-stock products.

**SQL Server procedure:**

```sql
CREATE OR ALTER PROCEDURE dbo.usp_Store_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        COUNT(i.Product_ID) AS Products_Recorded,
        SUM(v.Stock_Quantity) AS Total_Stock_Units,
        SUM(v.Stock_Quantity * p.Product_Cost)
            AS Inventory_Cost_Value,
        SUM(v.Stock_Quantity * p.Product_Price)
            AS Inventory_Retail_Value,
        SUM(CASE
            WHEN v.Stock_Quantity = 0 THEN 1
            ELSE 0
        END) AS Zero_Stock_Products
    FROM Stores st
    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
    LEFT JOIN Products p
        ON i.Product_ID = p.Product_ID
    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand)
            AS Stock_Quantity
    ) v
    GROUP BY
        st.Store_ID,
        st.Store_Name,
        st.Store_City
    ORDER BY
        Inventory_Cost_Value DESC;
END;
```

**Execution:**

```sql
EXEC dbo.usp_Store_InventorySummary;
```

**Data-type issue and resolution:**

- The first execution returned SQL Server error 8117 because `Inventory.Stock_On_Hand` is stored as NVARCHAR and cannot be passed directly to `SUM()`.
- The data-type check confirmed `Stock_On_Hand` is NVARCHAR; `Products.Product_Cost` and `Products.Product_Price` are FLOAT.
- Used `TRY_CONVERT(INT, i.Stock_On_Hand)` inside the procedure. This safely converts valid stock values for aggregation without changing the source table.
- Earlier conversion-quality validation returned no unconvertible stock values.

**Output fields:**

| Column | Meaning |
| --- | --- |
| Store_ID, Store_Name, Store_City | Store identification and location |
| Products_Recorded | Number of Inventory rows recorded for the store |
| Total_Stock_Units | Sum of recorded stock quantities |
| Inventory_Cost_Value | Recorded stock valued at Product_Cost |
| Inventory_Retail_Value | Recorded stock valued at Product_Price; indicative potential retail value, not realised sales |
| Zero_Stock_Products | Number of present Inventory rows with zero stock |

**Execution result and validation:**

- Procedure created and executed successfully; returned one summary row for each of the 50 stores.
- Product coverage: 25 stores have 35 recorded products, 24 stores have 29 recorded products, and Maven Toys Puebla 3 has 22 recorded products.
- Total product inventory records represented: 25 × 35 + 24 × 29 + 22 = 1,593.
- Total stock units across stores: 29,742, matching the previously validated Inventory total.
- Zero-stock product records across stores: 77, matching the previously validated stockout count.
- Results were ordered by Inventory_Cost_Value descending.
- Missing store-product combinations are not counted as zero-stock products. The procedure aggregates only existing Inventory rows.
- Inventory cost value uses Product_Cost; inventory retail value uses Product_Price. These are valuation estimates based on current recorded stock, not sales revenue.

**Status:** Completed, executed, and validated against the earlier inventory totals.

## Stored Procedure 3 — Product-wise Inventory Summary

**Procedure:** `dbo.usp_Product_InventorySummary`

**Business objective:** Summarise inventory by product to identify products with the highest recorded stock, inventory valuation, and zero-stock store frequency.

```sql
CREATE OR ALTER PROCEDURE dbo.usp_Product_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,
        COUNT(i.Store_ID) AS Stores_Recorded,
        SUM(v.Stock_Quantity) AS Total_Stock_Units,
        SUM(v.Stock_Quantity * p.Product_Cost) AS Inventory_Cost_Value,
        SUM(v.Stock_Quantity * p.Product_Price) AS Inventory_Retail_Value,
        SUM(CASE WHEN v.Stock_Quantity = 0 THEN 1 ELSE 0 END) AS Zero_Stock_Stores
    FROM Products p
    LEFT JOIN Inventory i ON p.Product_ID = i.Product_ID
    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand) AS Stock_Quantity
    ) v
    GROUP BY p.Product_ID, p.Product_Name, p.Product_Category
    ORDER BY Inventory_Cost_Value DESC;
END;
```

**Execution:** `EXEC dbo.usp_Product_InventorySummary;`

**Validation:** 35 product rows returned. Product-level totals reconcile with the store-level summary: 1,593 recorded inventory rows, 29,742 stock units, and 77 recorded zero-stock rows.

**Key findings:**

- Lego Bricks has the highest inventory cost value (39,118.82).
- Deck Of Cards has the highest recorded stock (2,738 units).
- Playfoam has the highest zero-stock store count (13), followed by Hot Wheels 5-Pack (12).
- Products recorded in only 25 or 26 stores have incomplete store coverage; absent inventory combinations are not assumed to be zero stock.

**Interpretation note:** Inventory retail value is an indicative potential retail valuation using Product_Price, not realised sales revenue. `Zero_Stock_Stores` counts only recorded inventory rows with zero stock.

## Stored Procedure 4 — Category-wise Inventory Summary

**Procedure:** `dbo.usp_Category_InventorySummary`

**Business objective:** Compare inventory quantity, valuation, store coverage, and recorded zero-stock frequency across product categories.

```sql
CREATE OR ALTER PROCEDURE dbo.usp_Category_InventorySummary
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        p.Product_Category,
        COUNT(DISTINCT p.Product_ID) AS Products_In_Category,
        COUNT(i.Store_ID) AS Inventory_Records,
        COUNT(DISTINCT i.Store_ID) AS Stores_Carrying_Category,
        SUM(v.Stock_Quantity) AS Total_Stock_Units,
        SUM(v.Stock_Quantity * p.Product_Cost) AS Inventory_Cost_Value,
        SUM(v.Stock_Quantity * p.Product_Price) AS Inventory_Retail_Value,
        SUM(CASE WHEN v.Stock_Quantity = 0 THEN 1 ELSE 0 END) AS Zero_Stock_Records
    FROM Products p
    LEFT JOIN Inventory i ON p.Product_ID = i.Product_ID
    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand) AS Stock_Quantity
    ) v
    GROUP BY p.Product_Category
    ORDER BY Inventory_Cost_Value DESC;
END;
```

**Execution:** `EXEC dbo.usp_Category_InventorySummary;`

**Validation:** 5 category rows returned. Totals reconcile with previous procedures: 35 products, 1,593 inventory records, 29,742 stock units, and 77 recorded zero-stock records. Total inventory cost value = 300,209.58; total indicative inventory retail value = 410,240.58 (minor floating-point representation may appear in individual category values).

**Key findings:**

- Toys has the highest inventory cost value (99,861.47).
- Art & Crafts has the highest stock quantity (8,635 units).
- Electronics has the fewest recorded zero-stock records (4), followed by Games (5).
- Each category is represented in all 50 stores, although individual products may be missing from some store inventory records.

**Interpretation note:** Inventory retail value is an indicative potential retail valuation using Product_Price, not realised sales revenue. Zero-stock counts include only recorded inventory rows with zero stock; missing product-store combinations are not treated as zero stock.

## Stored Procedure 5 — Store-wise Inventory Stockout Analysis

**Procedure:** `dbo.usp_Store_StockoutAnalysis`

**Business objective:** Identify stores with the highest recorded zero-stock product counts and compare stockout percentages using each store's recorded inventory products as the denominator.

```sql
CREATE OR ALTER PROCEDURE dbo.usp_Store_StockoutAnalysis
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        COUNT(i.Product_ID) AS Products_Recorded,
        SUM(CASE WHEN v.Stock_Quantity = 0 THEN 1 ELSE 0 END) AS Zero_Stock_Products,
        SUM(CASE WHEN v.Stock_Quantity > 0 THEN 1 ELSE 0 END) AS Products_In_Stock,
        CAST(
            100.0 * SUM(CASE WHEN v.Stock_Quantity = 0 THEN 1 ELSE 0 END)
            / NULLIF(COUNT(i.Product_ID), 0)
            AS DECIMAL(10,2)
        ) AS Stockout_Percentage
    FROM Stores st
    LEFT JOIN Inventory i ON st.Store_ID = i.Store_ID
    CROSS APPLY
    (
        SELECT TRY_CONVERT(INT, i.Stock_On_Hand) AS Stock_Quantity
    ) v
    GROUP BY st.Store_ID, st.Store_Name, st.Store_City
    ORDER BY Zero_Stock_Products DESC, Stockout_Percentage DESC;
END;
```

**Execution:** `EXEC dbo.usp_Store_StockoutAnalysis;`

**Validation:** 50 store rows returned. Products_Recorded totals 1,593; Zero_Stock_Products totals 77; Products_In_Stock totals 1,516. The store-level figures reconcile with the earlier inventory summaries.

**Key findings:**

- Maven Toys Mexicali 2 and Maven Toys La Paz 1 have the highest stockout percentage at 17.24% (5 zero-stock products out of 29 recorded products each).
- Puebla 3 has 3 zero-stock products out of 22 recorded products, giving 13.64%; its smaller recorded inventory coverage affects the percentage.
- Several stores show no recorded zero-stock products, but this does not mean all 35 products are present in those stores.

**Interpretation note:** Stockout_Percentage is calculated as recorded zero-stock products divided by Products_Recorded. Missing store-product combinations are excluded and are not treated as zero stock.

## Stored Procedure 6 — Product Replenishment Priority

**Procedure:** `dbo.usp_Product_ReplenishmentPriority`

**Business objective:** Identify store-product combinations that may need replenishment, while distinguishing missing inventory records from recorded zero stock.

**Business rule:** A minimum stock threshold of 20 units is used as an illustrative analytical assumption; it is not a reorder level supplied by the source dataset.

```sql
CREATE OR ALTER PROCEDURE dbo.usp_Product_ReplenishmentPriority
AS
BEGIN
    SET NOCOUNT ON;

    SELECT
        st.Store_ID,
        st.Store_Name,
        st.Store_City,
        p.Product_ID,
        p.Product_Name,
        p.Product_Category,
        TRY_CONVERT(INT, i.Stock_On_Hand) AS Current_Stock,
        20 AS Minimum_Stock_Threshold,
        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) IS NULL
                THEN 'Missing Inventory Record'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0
                THEN 'Out of Stock'
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20
                THEN 'Replenishment Required'
            ELSE 'Stock Available'
        END AS Replenishment_Status,
        CASE
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) IS NULL
                THEN NULL
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20
                THEN 20 - TRY_CONVERT(INT, i.Stock_On_Hand)
            ELSE 0
        END AS Suggested_Replenishment_Units
    FROM Stores st
    CROSS JOIN Products p
    LEFT JOIN Inventory i
        ON st.Store_ID = i.Store_ID
        AND p.Product_ID = i.Product_ID
    ORDER BY
        CASE
            WHEN i.Product_ID IS NULL THEN 1
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) = 0 THEN 2
            WHEN TRY_CONVERT(INT, i.Stock_On_Hand) < 20 THEN 3
            ELSE 4
        END,
        Suggested_Replenishment_Units DESC;
END;
```

**Execution:** `EXEC dbo.usp_Product_ReplenishmentPriority;`

**Output note:** The procedure returns up to 1,750 store-product combinations (50 stores × 35 products). Missing inventory combinations are labelled separately and are not treated as zero stock. The suggested replenishment quantity is based on the illustrative 20-unit threshold.

**Procedure 6 validation results:** 1,750 total store-product combinations; 77 Out of Stock; 1,012 Replenishment Required; 157 Missing Inventory Records; 504 Stock Available. These categories reconcile to 1,750 total combinations.

# Power BI Phase — Connection and Data Model Setup

## 1. Connect SQL Server to Power BI

- Open Power BI Desktop.
- Select **Home → Get Data → SQL Server**.
- Enter the SQL Server instance name and StockSphere database name used in SSMS.
- Choose **Import** connectivity mode.
- Authenticate using the same SQL Server authentication method/credentials used for the database.
- In Navigator, select the five base tables: `Products`, `Stores`, `Calendar`, `Sales`, and `Inventory`.
- Choose **Transform Data** to inspect the data before loading; then load the tables.

**Design decision:** Import the five base tables as the primary Power BI data sources. Keep the six stored procedures in SQL Server as reusable SQL analysis assets; selected procedures can be considered as separate Power BI sources later if there is a clear need.

## 2. Verify the model relationships

The five tables loaded successfully and Power BI displayed the expected relationships. Verify the following:

| Dimension table / key | Fact table / key | Expected relationship |
| --- | --- | --- |
| `Products[Product_ID]` | `Sales[Product_ID]` | One-to-many (1:*) |
| `Products[Product_ID]` | `Inventory[Product_ID]` | One-to-many (1:*) |
| `Stores[Store_ID]` | `Sales[Store_ID]` | One-to-many (1:*) |
| `Stores[Store_ID]` | `Inventory[Store_ID]` | One-to-many (1:*) |
| `Calendar[Date]` | `Sales[Date]` | One-to-many (1:*) |

Relationship settings to verify: active relationships and single-direction filtering from dimension to fact. Avoid many-to-many relationships for this model unless a justified modelling requirement emerges.

## 3. Mark Calendar as the date table

- Open Table view and select `Calendar`.
- Choose **Table tools → Mark as date table**.
- Select the `Date` column and confirm.

This prepares the calendar dimension for time-intelligence calculations.

## 4. Create a dedicated Measures table

- Select **Home → Enter data**.
- Create a column named `Dummy` and enter the value `1`.
- Name the table `Measures` and load it.
- In Data view, right-click `Dummy` and choose **Hide in report view**.
- Create and organise project DAX measures in this table.

## 5. Planned Power BI report pages

1. **Executive Overview:** sales performance, revenue, units sold, store performance and trends.
2. **Product & Category Analysis:** product performance, category contribution and sales trends.
3. **Inventory Analysis:** stock on hand, inventory valuation, zero stock and store-level inventory.
4. **Replenishment & Stockout Analysis:** replenishment priorities, missing inventory records and stockout percentages.

**Current progress:** SQL Server connection completed; five base tables loaded; expected relationships confirmed by the user; Calendar marked as date table. Dedicated Measures table is the next setup task, followed by DAX measures and report development.

## Power BI Setup Update — Measures Table Created

The dedicated `Measures` table has now been created in Power BI using **Home → Enter data**, with a `Dummy` column and one value (`1`). The `Dummy` column has been hidden in report view. This table will be used to organise the project's DAX measures.

**Next task:** Create and validate the first KPI measure, Total Sales Revenue.

## Power BI Phase — Initial DAX KPI Measures

The following 10 KPI measure definitions were prepared for the StockSphere 360 Power BI model and are intended to be created in the dedicated `Measures` table. The user has not yet confirmed which measures have been successfully created or validated in Power BI, so their implementation status remains **pending confirmation**.

### 1. Total Sales Revenue

```
Total Sales Revenue =
SUMX(
    Sales,
    Sales[Units] * RELATED(Products[Product_Price])
)
```

Calculates sales revenue by multiplying each sales row's units by the related product selling price.

### 2. Total Units Sold

```
Total Units Sold =
SUM(Sales[Units])
```

Calculates total units sold across all stores and dates. SQL reference total: 1,090,565 units.

### 3. Total Stores

```
Total Stores =
DISTINCTCOUNT(Stores[Store_ID])
```

Counts unique stores. Expected result: 50.

### 4. Total Products

```
Total Products =
DISTINCTCOUNT(Products[Product_ID])
```

Counts unique products. Expected result: 35.

### 5. Total Inventory Records

```
Total Inventory Records =
COUNTROWS(Inventory)
```

Counts recorded store-product inventory rows. Expected result: 1,593.

### 6. Total Stock Units

```
Total Stock Units =
SUMX(
    Inventory,
    VALUE(Inventory[Stock_On_Hand])
)
```

Converts the text stock quantity to a number and sums the recorded stock units. Expected result: 29,742.

### 7. Zero Stock Records

```
Zero Stock Records =
COUNTROWS(
    FILTER(
        Inventory,
        VALUE(Inventory[Stock_On_Hand]) = 0
    )
)
```

Counts recorded inventory rows with zero stock. Expected result: 77.

### 8. Inventory Cost Value

```
Inventory Cost Value =
SUMX(
    Inventory,
    VALUE(Inventory[Stock_On_Hand]) *
    RELATED(Products[Product_Cost])
)
```

Calculates recorded inventory quantity multiplied by product cost. SQL reference total: 300,209.58 (dataset currency is USD).

### 9. Inventory Retail Value

```
Inventory Retail Value =
SUMX(
    Inventory,
    VALUE(Inventory[Stock_On_Hand]) *
    RELATED(Products[Product_Price])
)
```

Calculates the indicative potential retail value of recorded stock. It is not realised sales revenue. SQL reference total: 410,240.58 (dataset currency is USD).

### 10. Products with Zero Stock

```
Products with Zero Stock =
CALCULATE(
    DISTINCTCOUNT(Inventory[Product_ID]),
    FILTER(
        Inventory,
        VALUE(Inventory[Stock_On_Hand]) = 0
    )
)
```

Counts distinct products that have zero stock in at least one store. This is a product count, not the number of zero-stock store-product records.

### Validation and modelling notes

- Create these measures in the dedicated `Measures` table using **Modeling → New measure**.
- The expected reference totals above come from the SQL validation work; confirm the corresponding Power BI results against them after creating the measures.
- `Inventory[Stock_On_Hand]` is stored as text in the source model, so the stock measures use `VALUE()` to convert it for calculation. The source data was previously checked for unconvertible stock values.
- The model uses the Products-to-Sales and Products-to-Inventory relationships so `RELATED(Products[Product_Price])` and `RELATED(Products[Product_Cost])` can retrieve product values.
- Missing store-product inventory combinations are not rows in the Inventory table. These measures aggregate recorded inventory rows only; they do not treat missing combinations as zero stock.
- Format revenue and inventory valuation measures as currency (USD) or an appropriate decimal format in Power BI.
- **Status:** Measure definitions documented; successful creation and Power BI result validation are still to be confirmed.

## Power BI DAX progress update — 24 December 2026 (break checkpoint)

The user worked through the Power BI measure-creation steps for the following six measures during this session:

1. `Total Stores` — `DISTINCTCOUNT(Stores[Store_ID])`; SQL/model reference: 50.
2. `Total Products` — `DISTINCTCOUNT(Products[Product_ID])`; reference: 35.
3. `Total Inventory Records` — `COUNTROWS(Inventory)`; reference: 1,593.
4. `Total Stock Units` — uses `SUMX(Inventory, VALUE(Inventory[Stock_On_Hand]))`; reference: 29,742.
5. `Zero Stock Records` — counts Inventory rows where converted Stock_On_Hand equals 0; reference: 77.
6. `Inventory Cost Value` — multiplies converted stock quantity by related Products[Product_Cost]; reference: USD 300,209.58.

**Important status note:** These are the measures whose creation instructions were completed in the session. The user has not yet shared screenshots or displayed card values, so the Power BI creation and result validation should still be checked when resuming. Do not mark the expected values as visually verified.

### Still to confirm / continue after the break

- Confirm whether `Total Sales Revenue` and `Total Units Sold` were created and validate their cards.
- Create and validate `Inventory Retail Value` (SQL reference: USD 410,240.58).
- Create and validate `Products with Zero Stock` (distinct products with zero stock in at least one store; this is not the count of zero-stock records).
- Continue checking each KPI against the SQL reference before starting dashboard visuals.

**Resume point:** Start by checking which measures are visible under the Measures table and validate the existing KPI cards. Continue one measure at a time; no need to rush.

## Portfolio packaging update — GitHub and LinkedIn (25 December 2026)

This section captures the current project state and the planned public portfolio presentation. It supplements the earlier Excel, SQL Server, and Power BI learning notes; it does not replace the detailed query and DAX records above.

### GitHub repository setup

**Recommended repository name:** `StockSphere-360-Retail-Sales-Inventory-Intelligence`

**Suggested repository description:**

> End-to-end retail analytics project using Excel 2021, SQL Server and Power BI to analyse 829K+ sales transactions, inventory availability, product performance and store operations through data validation, SQL analysis and three interactive dashboards.
> 

**Suggested GitHub topics:** `retail-analytics`, `excel`, `sql-server`, `power-bi`, `data-analytics`, `business-intelligence`, `inventory-management`, `sales-analysis`.

**Suggested repository structure (planned, not yet confirmed uploaded):**

```
StockSphere-360-Retail-Sales-Inventory-Intelligence/
├── README.md
├── Excel/
│   └── data-validation-and-reconciliation/
├── SQL/
│   ├── analytical-queries/
│   └── stored-procedures/
├── PowerBI/
│   └── StockSphere-360.pbix
├── Dashboard-Screenshots/
│   ├── executive-overview.png
│   ├── inventory-overview.png
│   └── store-performance.png
└── Documentation/
    └── StockSphere360_LinkedIn_Carousel.pdf
```

Only upload files that are final, safe to share, and actually available. Do not upload credentials, local connection details, or files whose redistribution rights are unclear. The repository has been planned here; creation and upload are still to be confirmed.

### Project summary for README

**StockSphere 360 — Retail Sales & Inventory Intelligence** is a portfolio project using the Maven Toys retail dataset. It demonstrates an end-to-end analytics workflow: Excel-based source validation and reconciliation, SQL Server analysis using analytical queries and reusable stored procedures, and Power BI data modelling, DAX measures, and interactive management dashboards.

**Technology stack:** Microsoft Excel 2021 | Microsoft SQL Server | SQL Server Management Studio (SSMS) | Power BI Desktop.

**Business focus:** retail sales performance, product/category analysis, inventory availability and valuation, stockout visibility, and store-level performance.

### Dataset and model

Five core tables are used in the Power BI model:

- `Sales`: Sale_ID, Date, Store_ID, Product_ID, Units.
- `Products`: Product_ID, Product_Name, Product_Category, Product_Cost, Product_Price.
- `Stores`: Store_ID, Store_Name, Store_City, Store_Location, Store_Open_Date.
- `Inventory`: Store_ID, Product_ID, Stock_On_Hand.
- `Calendar`: Date.

The SQL source database is `StockSphere360_DB`. The Power BI model uses Products and Stores as dimensions linked to both Sales and Inventory, and Calendar linked to Sales by Date. Inventory is a store-product snapshot, not a historical stock movement table.

**Dataset scale and verified reference totals:**

| Measure | Value |
| --- | --- |
| Stores | 50 |
| Products | 35 |
| Sales transaction rows | 829,262 |
| Total units sold | 1,090,565 |
| Inventory records | 1,593 |
| Recorded stock units | 29,742 |
| Recorded zero-stock records | 77 |
| Negative stock records | 0 |
| Inventory cost value | USD 300,209.58 |
| Indicative inventory retail value | USD 410,240.58 |

The product cost and retail-price totals are USD 358.65 and USD 516.65 respectively. These are sums of product master prices/costs, not inventory valuation totals.

### Excel stage — completed validation and reconciliation

Excel 2021 was used to inspect and validate the source workbook before analysis. Recorded checks include:

- Product category blanks: 0.
- Sales Sale_ID blank check: 0; the specifically checked ID occurred once. This is not a claim that a full-column uniqueness proof was completed.
- Inventory Store_ID missing values: 0.
- Inventory Product_ID missing values: 0.
- Sales Units completeness: 829,262 populated Units across 829,262 sales rows; 0 missing.
- Product total cost reconciled between Excel and SQL: USD 358.65.
- Product total retail price reconciled between Excel and SQL: USD 516.65.

**Reconciliation items still open in the recorded audit notes:** confirm Excel total Units against SQL total 1,090,565; confirm Excel total Stock_On_Hand against SQL total 29,742; and complete full-column uniqueness checks for Products.Product_ID and [Sales.Sale](http://Sales.Sale)_ID if these are to be claimed. The recorded Excel work is validation/reconciliation; separate Excel MIS report deliverables were not confirmed in the project notes.

### SQL Server stage — completed analysis

The project notes and portfolio presentation record 10 numbered analytical queries and 6 stored procedures.

Analysis topics include:

- Sales by month, category, store, and product, including gross profit.
- Inventory summaries by store, product, and category.
- Recorded zero-stock analysis.
- Store-product coverage using a store × product combination set with LEFT JOIN to identify missing inventory combinations.
- Store-level stockout counts and percentages.
- Replenishment prioritisation using an illustrative 20-unit threshold.

Stored procedures documented in the project include:

1. Store-wise inventory summary.
2. Store inventory coverage summary.
3. Product-wise inventory summary.
4. Category-wise inventory summary.
5. Store-wise stockout analysis.
6. Product replenishment priority.

**Important business-rule caveats:**

- A recorded zero-stock inventory row is different from a missing store-product inventory combination.
- The 20-unit replenishment threshold is an analytical assumption, not a source-provided reorder level.
- Historical sales cover January 2022 to September 2023; inventory is a separate snapshot. A sales-versus-inventory comparison is not a historical stock movement calculation.
- Inventory retail value is an indicative valuation at product retail price, not realised sales revenue.

### Power BI stage — three dashboard pages built

The Power BI report uses five tables: Sales, Products, Stores, Inventory, and Calendar. A dedicated Measures table was created to organise DAX measures. The report has three dashboard pages:

#### 1. Executive Overview

Purpose: provide a high-level view of retail business performance.

Recorded visuals and KPIs include total sales revenue, total stores, total units sold, total products, total profit, monthly sales trend, top five stores by sales, top ten products by sales, and slicers for relevant product/store dimensions.

#### 2. Inventory Overview

Purpose: monitor recorded stock, inventory valuation, and stock availability.

Recorded KPIs and visuals include total stock units, inventory retail value, inventory cost value, zero-stock records, estimated days of stock, units sold in the last 90 days, stores with lowest stock, stock by category, and product/store inventory details.

#### 3. Store Performance

Purpose: compare store-level sales and volume across locations.

Recorded KPIs and visuals include total sales revenue, total stores, average sales per store, average units sold per store, store-wise sales performance and contribution matrix, store sales and volume scatter chart, city-wise store sales ranking, and average daily sales analysis. The scatter chart compares total units sold with total sales revenue and uses product category as a colour/series grouping, with store-level detail.

The three-page report structure is built. Final formatting, slicer interaction checks, measure validation, and screenshot review should be completed before public release.

### Portfolio findings recorded in the LinkedIn carousel draft

The presentation draft reports the following business findings. Retain them in public documentation only after confirming that the final Power BI report uses the same filters, date range, and USD formatting:

- Sales revenue: USD 14.44M.
- Units sold: 1,090,565 (approximately 1.09M).
- Sales records: 829,262 (approximately 829K).
- Gross profit: USD 4.01M.
- Sales increased 30.9% for January–September 2023 compared with January–September 2022.
- Lego Bricks is the top product by sales: USD 2.39M.
- Colorbuds is the top product by profit: USD 835K.
- 77 recorded zero-stock inventory rows; Playfoam accounts for 13.

These are portfolio-presentation figures and should be cross-checked against the final PBIX before publication, especially because an earlier draft had inconsistent currency symbols.

### LinkedIn presentation

A 10-slide carousel titled **StockSphere 360 — Retail Analytics Case Study** was prepared as an editable PowerPoint file named `StockSphere360_LinkedIn_Carousel.pptx`. It covers:

1. Project cover and headline metrics.
2. Business questions and objectives.
3. Dataset and model.
4. Excel and SQL data-quality checks.
5. SQL analysis and stored procedures.
6. Executive Overview dashboard.
7. Inventory Overview dashboard.
8. Store Performance dashboard.
9. Verified findings.
10. Skills, conclusion, GitHub profile and target roles.

The carousel was reviewed and revisions were requested for currency consistency, slide 7 spacing, slide 8 label readability/stray visual elements, and slide 9 comparison labelling. The user subsequently reported that the presentation had been adjusted. The final revised file and final numeric consistency still need a last check before publication.

### Current status and next actions

- [x]  Excel source validation and selected Excel-to-SQL reconciliations documented.
- [x]  SQL Server database and source tables established.
- [x]  10 analytical SQL queries recorded as completed.
- [x]  6 stored procedures documented in the project presentation and project notes.
- [x]  Power BI model created with five core tables and a dedicated Measures table.
- [x]  Three Power BI dashboard pages built.
- [x]  10-slide LinkedIn carousel drafted and revised.
- [ ]  Complete final PBIX visual, DAX, currency, and slicer-interaction validation.
- [ ]  Confirm the open Excel-to-SQL total reconciliations if claiming them publicly.
- [ ]  Create the GitHub repository using the recommended name.
- [ ]  Upload final README, SQL scripts, PBIX, dashboard screenshots, and carousel PDF.
- [ ]  Verify the repository contents and copy its direct URL.
- [ ]  Publish the LinkedIn carousel with the direct repository link.

**Current overall status:** Core analysis and three-page Power BI report are built; portfolio packaging is in progress. GitHub repository creation and public release are not yet confirmed.

## Completion update — Power BI dashboards and cross-tool reconciliation (25 December 2026)

**User-confirmed status update:** All three Power BI dashboards are completed, and data reconciliation across Excel, SQL Server, and Power BI has also been completed. Update the earlier project status accordingly; the previous checklist items describing final Power BI validation and Excel-to-SQL reconciliation as pending are superseded by this confirmation.

### Confirmed completed work

- [x]  Executive Overview dashboard completed.
- [x]  Inventory Overview dashboard completed.
- [x]  Store Performance dashboard completed.
- [x]  Data reconciliation completed across Excel, SQL Server, and Power BI.
- [x]  Power BI dashboard build completed across all three report pages.

### Remaining portfolio tasks

- [ ]  Final review of the latest PBIX and presentation screenshots for visual consistency.
- [ ]  Create the GitHub repository.
- [ ]  Upload final README, Excel validation/reconciliation evidence, SQL analytical queries, stored procedures, PBIX, dashboard screenshots, and LinkedIn carousel PDF.
- [ ]  Verify repository contents and direct links.
- [ ]  Publish the LinkedIn carousel with the GitHub repository link.

**Current overall status:** Core analysis, cross-tool data reconciliation, and all three Power BI dashboards are completed. Remaining work is portfolio packaging and publication.
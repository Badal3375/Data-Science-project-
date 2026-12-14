# Excel-Based Data Analysis & Dashboard Project

## 1. Project overview
This project demonstrates an end-to-end data analysis workflow using Microsoft Excel. It covers data collection, preprocessing, validation, analysis, KPI reporting, and dashboard creation. The workbook contains a sample sales dataset, a cleaned-data validation layer, dropdown lists, KPI formulas, and charts.

> **Sample-data note:** The workbook includes 200 synthetic sales records for demonstration. Replace them with authorized business data before using the results for real decisions.

## 2. Objectives
- Collect structured data from CSV/Excel exports, forms, or business systems.
- Clean inconsistent, duplicate, missing, and incorrectly formatted values.
- Validate records using rules and Excel Data Validation.
- Calculate sales KPIs and summarize trends.
- Build a dashboard for category, region, and monthly performance.

## 3. Workbook structure
| Sheet | Purpose |
|---|---|
| `Dashboard` | KPI cards and charts for sales performance |
| `Raw_Data` | Input sheet for collected source records |
| `Cleaned_Data` | Formula-linked data and `VALID` / `CHECK` quality flag |
| `Lists` | Dropdown source values for validation |
| `Instructions` | Quick-start workflow inside the workbook |

## 4. Data collection
Possible sources:
1. Sales/ERP/CRM exports in CSV or XLSX format.
2. Approved Google Forms or Microsoft Forms exports.
3. Manually maintained transaction registers.
4. Public datasets, where the license permits reuse.

For each collection, document the source, extraction date, owner, date range, and any known limitations. Do not collect personal or confidential data without authorization.

### Required columns
`Order_ID, Order_Date, Customer_Name, Product, Category, Region, Quantity, Unit_Price, Sales, Payment_Mode, Order_Status`

## 5. Data preprocessing workflow
1. Keep an untouched copy of the original source.
2. Check column names and data types.
3. Remove duplicate transactions using `Order_ID`.
4. Trim leading/trailing spaces (`TRIM`).
5. Standardize labels (`PROPER`, `UPPER`, `LOWER`, Find & Replace).
6. Convert dates to real Excel dates.
7. Convert Quantity, Unit_Price, and Sales to numeric values.
8. Identify blank mandatory fields with `COUNTBLANK` or filters.
9. Recalculate Sales as `Quantity * Unit_Price`.
10. Review the `Validation_Flag` column and correct every `CHECK` row.

## 6. Data validation rules
- `Order_ID`: required and unique.
- `Order_Date`: valid Excel date.
- `Quantity`: whole number greater than zero.
- `Unit_Price`: decimal greater than or equal to zero.
- `Sales`: must equal Quantity multiplied by Unit_Price.
- `Region` and `Order_Status`: choose from dropdown lists.
- Mandatory text fields: must not be blank.

The workbook includes validation for quantity, price, region, and order status. The `Cleaned_Data` flag checks required fields, positive quantity, non-negative price, and the Sales calculation. Review uniqueness and date validity as part of the manual quality-control checklist.

## 7. Key Excel formulas

| Task | Formula example |
|---|---|
| Sales calculation | `=G2*H2` |
| Remove extra spaces | `=TRIM(C2)` |
| Check blank | `=IF(C2="","Missing","OK")` |
| Duplicate ID | `=IF(COUNTIF($A$2:A2,A2)>1,"Duplicate","Unique")` |
| Conditional status | `=IF(K2="Completed","True","False")` |
| Total sales | `=SUM(I2:I501)` |
| Count orders | `=COUNTA(A2:A501)` |
| Average order value | `=IFERROR(SUM(I2:I501)/COUNTA(A2:A501),0)` |
| Sales by region | `=SUMIFS($I$2:$I$501,$F$2:$F$501,"North")` |
| Completed orders | `=COUNTIF(K2:K501,"Completed")` |
| Lookup product category | `=XLOOKUP(D2,Product_Master[Product],Product_Master[Category],"Not found")` |
| Older Excel lookup | `=IFERROR(VLOOKUP(D2,$N$2:$O$20,2,FALSE),"Not found")` |
| Date month | `=TEXT(B2,"mmm")` |
| Year | `=YEAR(B2)` |
| Month number | `=MONTH(B2)` |
| Outlier flag (IQR method) | `=IF(OR(I2<Q1-1.5*IQR,I2>Q3+1.5*IQR),"Review","OK")` |

`Q1` and `IQR` in the last formula are placeholders: calculate Q1 with `QUARTILE.INC(range,1)` and IQR as `QUARTILE.INC(range,3)-QUARTILE.INC(range,1)`.

## 8. Dashboard KPIs
- **Total Sales:** sum of valid sales.
- **Total Orders:** count of valid order IDs.
- **Units Sold:** sum of valid quantities.
- **Average Order Value:** total sales divided by valid orders.
- **Category performance:** sales by product category.
- **Regional performance:** sales by region.
- **Monthly trend:** sales grouped by order month.

## 9. How to use the workbook
1. Open `Excel_Data_Analysis_Dashboard_Project.xlsx`.
2. Go to `Raw_Data`; replace the sample rows while keeping the column headings and order.
3. Paste new data under the header row. Do not paste over the header.
4. Check that date, quantity, unit price, sales, region, and order status are correctly formatted.
5. Review `Cleaned_Data` and filter `Validation_Flag` to `CHECK`.
6. Fix the source values in `Raw_Data` until the relevant records show `VALID`.
7. Open `Dashboard` and review the KPI cards and charts.
8. The template is preconfigured for 500 data rows. If you exceed this, copy the formulas in `Cleaned_Data` down and extend dashboard formula ranges.

## 10. Useful Excel shortcuts
| Shortcut | Action |
|---|---|
| `Ctrl + T` | Convert a range to an Excel Table |
| `Ctrl + Shift + L` | Turn filters on/off |
| `Alt + =` | AutoSum |
| `Ctrl + 1` | Format Cells |
| `Ctrl + ;` | Insert current date |
| `Ctrl + Shift + ;` | Insert current time |
| `Ctrl + E` | Flash Fill |
| `F4` | Repeat action / toggle cell reference while editing formula |
| `Ctrl + Arrow` | Move to edge of data region |
| `Ctrl + Shift + Arrow` | Select to edge of data region |
| `Alt + F1` | Create chart from selected data |
| `F11` | Create chart on a chart sheet |
| `Ctrl + H` | Find and Replace |
| `Ctrl + G` | Go To |

## 11. Power Query workflow (optional)
1. Select `Data` → `Get Data` → `From File` → `From Workbook` or `From Text/CSV`.
2. Select the source table/file and choose `Transform Data`.
3. In Power Query, set correct data types.
4. Use `Remove Rows` → `Remove Duplicates` on `Order_ID`.
5. Use `Transform` → `Format` → `Trim` and `Clean` on text columns.
6. Filter null/blank mandatory fields and inspect errors.
7. Add a custom column: `[Quantity] * [Unit_Price]`.
8. Select `Home` → `Close & Load`.
9. After updating the source, use `Data` → `Refresh All`.

## 12. PivotTable dashboard (optional extension)
1. Select the cleaned Excel Table.
2. Choose `Insert` → `PivotTable`.
3. Put `Category` in Rows and `Sales` in Values (Sum).
4. Create additional PivotTables for `Region` and `Order_Date` (group dates by Months and Years).
5. Insert PivotCharts.
6. Add Slicers for `Region`, `Category`, and `Order_Status`.
7. Use `Data` → `Refresh All` after replacing the source data.

## 13. Quality checklist
- [ ] Source data is preserved.
- [ ] Column names and data types are consistent.
- [ ] Duplicate Order_ID values are reviewed.
- [ ] Mandatory fields contain no blanks.
- [ ] Dates are valid and within the expected period.
- [ ] Quantity and Unit_Price are non-negative (quantity must be greater than zero).
- [ ] Sales equals Quantity × Unit_Price.
- [ ] All `CHECK` records have been investigated.
- [ ] Dashboard totals reconcile with the cleaned dataset.

## 14. Suggested resume description
**Excel-Based Sales Data Analysis & Interactive Dashboard**
Collected and organized sales data from structured sources, performed data preprocessing and validation, handled missing values and duplicate records, standardized data formats, and used Excel formulas, lookup functions, PivotTables, charts, and KPI reporting to build an interactive dashboard for analyzing sales trends, category performance, and regional insights.

## 15. Tools and skills
Microsoft Excel, Advanced Excel, Power Query, PivotTables, XLOOKUP/VLOOKUP, SUMIFS, COUNTIFS, IF, Conditional Formatting, Data Validation, Charts, KPI Reporting, Data Cleaning, Data Quality Checks, Dashboard Development.

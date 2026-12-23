# Café Sales Analysis using Microsoft Excel

## Project Overview

This project analyses café transaction data using Microsoft Excel. It demonstrates a practical workflow for preparing raw sales data, documenting data-cleaning steps, summarising sales performance with PivotTables, and presenting key metrics in an interactive-style dashboard.

The workbook includes the original dataset, a cleaned-data sheet, supporting lookup data, PivotTables, a dashboard, and a cleaning log.

## Project Objectives

- Inspect and prepare raw café transaction data for analysis.
- Identify and handle data-quality issues such as missing values, `ERROR`, and `UNKNOWN` entries.
- Use Excel formulas and lookup data to support data cleaning.
- Create derived date fields for time-based analysis.
- Summarise sales performance using PivotTables.
- Present headline performance metrics in an Excel dashboard.
- Maintain a cleaning log to document the data-preparation process.

## Tools and Excel Features

- Microsoft Excel
- Excel Tables
- Find and Replace
- `IF` and `ISBLANK`
- `VLOOKUP` and `XLOOKUP`
- `MEDIAN`
- `FILTER`
- PivotTables
- Dashboard visualisation

## Workbook Contents

The main workbook is `dirty cafe sales workbook.xlsx`.

| Worksheet | Description |
|---|---|
| `dirty cafe sales (raw)` | Original transaction data before cleaning. |
| `Sheet1` | Supporting worksheet included in the workbook. |
| `dirty cafe_sales (cleaned)` | Prepared transaction data with additional date-related fields. |
| `Pivot table` | Summary metrics and PivotTable-based sales analysis. |
| `Cafe Dashboard` | Dashboard displaying headline café sales metrics. |
| `Sheet3` | Item and price lookup table used during cleaning. |
| `cleaning log` | Records data issues, actions taken, formulas/functions used, and before/after counts. |

## Dataset Overview

The raw worksheet contains 10,000 transaction records and 8 populated source fields:

- Transaction ID
- Item
- Quantity
- Price Per Unit
- Total Spent
- Payment Method
- Location
- Transaction Date

The cleaned worksheet contains these transaction fields plus four derived date fields:

- `year`
- `month`
- `weekday`
- `is_weekend`

## Data Cleaning Process

The cleaning log documents the data-preparation work. The steps recorded in the workbook include:

1. **Handling invalid text values:** `ERROR` and other text placeholders were replaced with empty cells where appropriate.
2. **Filling missing item prices:** Used the item-to-price lookup table with `VLOOKUP`.
3. **Handling remaining missing prices:** Used median-based imputation in the documented cleaning steps.
4. **Deriving values:** Used transaction amount and quantity to calculate or recover missing values where the required inputs were available.
5. **Filling missing item names:** Used `XLOOKUP` with the item-price lookup table.
6. **Creating date attributes:** Added year, month, weekday, and weekend/weekday fields to support time-based summaries.

The exact treatment of each issue is recorded in the workbook's `cleaning log` worksheet.

## Analysis and Dashboard

The workbook's PivotTable and dashboard sheets contain the following headline measures:

- Total Revenue
- Total Transactions
- Total Quantity Sold
- Average Order Value

The current dashboard snapshot displays:

| Metric | Displayed value |
|---|---:|
| Total Revenue | 51,420.50 |
| Total Transactions | 5,761 |
| Total Quantity Sold | 17,471 |
| Average Order Value | 8.93 |

**Data validation note:** These are the values currently displayed in the workbook's PivotTable/dashboard snapshot. They have not been confirmed as reconciled to all 10,000 rows in the cleaned dataset. The cleaned sheet also retains some `UNKNOWN` values in categorical fields and missing transaction dates. Refresh and validate the PivotTables and dashboard, and document any exclusions or remaining data-quality limitations, before treating these figures as final business results.

## Project Structure

A suggested repository structure is:

```text
Cafe-Sales-Analysis-Excel/
│
├── README.md
├── Excel/
│   └── dirty cafe sales workbook.xlsx
├── Dashboard/
│   └── cafe-dashboard-screenshot.png
└── Documentation/
    └── cleaning-log-reference.png
```

The screenshot and documentation folders are optional. Add them only if you include those files in the repository.

## Key Skills Demonstrated

- Data cleaning and preparation
- Handling missing and invalid values
- Lookup-based data correction
- Formula-driven analysis
- Date and time feature creation
- PivotTable reporting
- KPI presentation
- Dashboard development
- Data-quality documentation

## How to View the Project

1. Download the Excel workbook from this repository.
2. Open it in Microsoft Excel.
3. Review the raw and cleaned data worksheets.
4. Refer to the cleaning log to understand the recorded preparation steps.
5. Explore the PivotTable and `Cafe Dashboard` worksheets.

For the best experience, open the workbook in desktop Microsoft Excel, where PivotTable and dashboard interactions are supported.

## Notes and Limitations

- Some categorical fields in the cleaned dataset still contain `UNKNOWN`.
- Some transaction dates remain missing.
- The dashboard/PivotTable snapshot currently does not reconcile to the full cleaned dataset. The displayed metrics are therefore presented as workbook values, not as independently validated totals.
- The workbook's cleaning log should be reviewed alongside the cleaned data when interpreting results.

## Author

**[Your Name]**

Data Analyst Portfolio Project | Microsoft Excel

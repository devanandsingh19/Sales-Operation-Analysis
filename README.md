# Sales Operations Analytics

## Overview

This project analyzes sales operations data using **Microsoft Excel** to generate insights across orders, customers, products, sales representatives, targets, regions, and product categories.

The project focuses on transforming raw operational data into meaningful business metrics using Excel formulas, helper columns, and PivotTables.

## Objectives

* Analyze revenue across regions, products, and sales representatives
* Identify top-performing sales representatives and products
* Compare actual revenue against targets
* Analyze customer segments and product categories
* Identify duplicate and inconsistent data
* Validate relationships between datasets
* Calculate profitability and profit margins
* Build PivotTables for business reporting

## Dataset Structure

The workbook contains multiple related sheets:

* **Orders** — order-level transactional data
* **Customers** — customer information and segments
* **Products** — product information, categories, and active/discontinued status
* **Sales_Reps** — sales representative information and regions
* **Targets** — revenue targets by sales representative and period

## Analysis Performed

### Data Quality

* Counted duplicate records
* Identified names with leading/trailing whitespace
* Standardized inconsistent city casing
* Checked for broken customer foreign keys
* Checked orders referencing discontinued products

### Revenue Analysis

* Calculated total revenue by sales representative
* Ranked sales representatives by revenue
* Identified top-performing products
* Analyzed revenue by sales region and product category
* Calculated category contribution as a percentage of regional revenue
* Compared actual revenue against targets

### Profitability

Calculated profit margin using:

```text
Profit Margin = (Unit Price - Unit Cost) / Unit Price
```

Analyzed average profit margin for specific customer/order segments.

### Excel Techniques Used

* `VLOOKUP`
* `INDEX`
* `MATCH`
* `SUMIF`
* `SUMIFS`
* `COUNTIF`
* `COUNTIFS`
* `SUMPRODUCT`
* `AVERAGEIFS`
* `LARGE`
* `RANK`
* `IF`
* `AND`
* `IFERROR`
* `TEXTJOIN`
* `TRIM`
* `SUBSTITUTE`
* PivotTables
* Calculated Fields
* Show Values As → `% of Row Total`

## Helper Columns

Because important attributes were stored on separate sheets, helper columns were added to the Orders dataset.

Examples:

### Product Category

```excel
=VLOOKUP(product_id,Products!$A$2:$B$1000,2,FALSE)
```

### Sales Region

```excel
=VLOOKUP(sales_rep_id,Sales_Reps!$A$2:$B$31,2,FALSE)
```

These fields enabled cross-sheet analysis through PivotTables and conditional aggregation.

## Key Business Questions

The analysis answers questions such as:

* Which sales representatives generate the most revenue?
* What are the top-performing products?
* What percentage of regional revenue comes from each category?
* How much revenue comes from discontinued products?
* Which orders contain broken customer references?
* How does actual revenue compare with targets?
* What is the average profit margin for selected markets?
* Which customer and product segments contribute the most revenue?

## Tools

* Microsoft Excel 2019
* PivotTables
* Excel formulas and functions

## Project Outcome

The project demonstrates how Excel can be used to perform a complete sales operations analysis—from **data quality checks and data enrichment to revenue analysis, ranking, profitability analysis, and business reporting**.

It also demonstrates practical use of relational concepts such as **foreign keys, lookups, aggregation, filtering, and dimensional analysis** within a spreadsheet environment.

## Files

* `Sales Operations Analytics.xlsx` — analysis workbook
* `README.md` — project documentation

## Author

**Dev Anand Singh**

Sales Operations Analytics | Excel | Data Analysis | Business Analytics

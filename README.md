# Revenue & Billing Reconciliation

An Excel 2019 project that reconciles CRM sales orders with ERP billing records, enriches transactions with product cost data, identifies revenue and billing exceptions, and presents an executive dashboard.

## Project Category

**Primary:** Financial Analytics / Revenue Assurance  
**Secondary:** Billing Reconciliation, Month-End Close Automation, Data Transformation, Business Intelligence

## Technologies and Tools

![Microsoft Excel](https://img.shields.io/badge/Microsoft_Excel-2019-217346)
![Power Query](https://img.shields.io/badge/Power_Query-Microsoft_Excel-yellow)
![Power Pivot](https://img.shields.io/badge/Power_Pivot-Data_Model-blue)
![DAX](https://img.shields.io/badge/DAX-Time_Intelligence-orange)
![PivotTables](https://img.shields.io/badge/PivotTables-Excel-green)
![CSV](https://img.shields.io/badge/Data_Source-CSV-lightgrey)

- **Microsoft Excel 2019**
- **Excel Tables** and structured references
- **Power Query** for extraction, transformation, merges, and folder ingestion
- **Power Pivot** for the Excel Data Model and relationships
- **DAX** for reconciliation measures and time intelligence
- **PivotTables**, KPI cards, slicers, charts, and conditional formatting
- **CSV** exports for CRM, ERP, and product master data
- **Excel formulas:** `INDEX/MATCH`, `SUMIFS`, `COUNTIFS`, and structured references

## Overview

The project compares sales activity from CRM exports with billing activity from ERP invoice exports. Product master data supplies product categories and cost-per-unit values for gross-profit analysis.

The reconciliation classifies each CRM order or ERP invoice into a meaningful exception state:

- **Matched:** CRM amount agrees with the ERP billed amount.
- **Amount Mismatch:** CRM and ERP values differ by more than $0.01.
- **Missing in ERP:** A CRM order has no corresponding ERP invoice.
- **Orphan Invoice:** An ERP invoice cannot be linked to a CRM order.

## Data Sources

| Source | Location | Purpose |
|---|---|---|
| CRM sales exports | [CRM_Exports/](CRM_Exports/) | Sales orders, quantities, regions, SKUs, discounts, and CRM amounts |
| ERP invoice exports | [ERP_Exports/](ERP_Exports/) | Invoices, order links, invoice dates, billed amounts, and statuses |
| Product master | [Product_Master/](Product_Master/) | SKUs, product names, categories, list prices, and unit costs |

The source folder structure supports 2024, 2025, and 2026 data, with additional annual files that can be processed through Power Query folder ingestion.

## Workbook Versions

| Workbook | Implemented capability |
|---|---|
| [Revenue_Billing_Data.xlsx](Revenue_Billing_Data.xlsx) | Base CRM, ERP, and product tables with Excel 2019 formulas, reconciliation fields, and KPI summary |
| [Revenue_Billing_V2.xlsx](Revenue_Billing_V2.xlsx) | Repeatable Power Query merge pipeline and merged reconciliation report |
| [Revenue_Billing_V3.xlsx](Revenue_Billing_V3.xlsx) | Folder-based Power Query ingestion for yearly or monthly CRM and ERP exports |
| [Revenue_Billing_V4.xlsx](Revenue_Billing_V4.xlsx) | Power Pivot data model, DAX measures, calculated columns, PivotTables, and executive dashboard |

## Key Features

### Excel 2019 Formula-Based Reconciliation

- Enriches CRM orders with product category and unit cost using `INDEX/MATCH`.
- Calculates gross profit by category and order.
- Links ERP billed amounts and invoice dates to CRM orders.
- Calculates billing variance and turnover aging.
- Flags missing, mismatched, matched, and orphan invoice records.
- Produces category and year summaries with `SUMIFS` and `COUNTIFS`.

### Power Query Data Integration

- Creates repeatable merge steps for product and ERP data.
- Supports left and full outer joins across source tables.
- Produces reconciliation status and aging fields in the transformed output.
- Combines multiple annual CSV files from a source folder.
- Refreshes the ingestion and reconciliation process with **Refresh All**.

### Power Pivot and DAX Analytics

- Uses a star-schema data model with CRM, ERP, product, and calendar tables.
- Defines calculated columns for billed amounts, variance, reconciliation status, aging, and audit flags.
- Adds MoM, QoQ, and YoY sales and variance analysis.
- Measures gross profit, order count, billing lag, unbilled orders, and orphan invoice value.

### Executive Dashboard

- Displays CRM sales, ERP billing, net variance, gross profit, and reconciliation exceptions.
- Uses PivotTables and DAX measures for dynamic reporting.
- Includes regional and annual analysis, trend charts, and reconciliation status views.
- Applies conditional formatting to status labels and non-zero variances.

## Core DAX Measures

```DAX
Total CRM Sales :=
SUM(CRM_Exports[CRM_Amount])

Total ERP Billed :=
SUM(ERP_Exports[Billed_Amount])

Net Variance :=
[Total CRM Sales] - [Total ERP Billed]

Total Gross Profit :=
SUMX(
    CRM_Exports,
    CRM_Exports[CRM_Amount]
        - (CRM_Exports[Qty] * RELATED(Product_Master[Cost_Per_Unit]))
)

Avg Billing Lag (Days) :=
AVERAGE(CRM_Exports[Aging_Days])

Unbilled Order Count :=
CALCULATE(
    COUNTROWS(CRM_Exports),
    CRM_Exports[Recon_Status] = "Missing in ERP"
)
```

## Time-Intelligence Measures

```DAX
Prior Month Sales :=
CALCULATE(
    [Total CRM Sales],
    DATEADD('Calendar'[Date], -1, MONTH)
)

MoM Sales $ Change :=
[Total CRM Sales] - [Prior Month Sales]

MoM Sales Growth % :=
DIVIDE([MoM Sales $ Change], [Prior Month Sales], 0)

Prior Quarter Sales :=
CALCULATE(
    [Total CRM Sales],
    DATEADD('Calendar'[Date], -1, QUARTER)
)

QoQ Sales $ Change :=
[Total CRM Sales] - [Prior Quarter Sales]

Prior Year Sales :=
CALCULATE(
    [Total CRM Sales],
    SAMEPERIODLASTYEAR('Calendar'[Date])
)

YoY Sales $ Change :=
[Total CRM Sales] - [Prior Year Sales]

YoY Sales Growth % :=
DIVIDE([YoY Sales $ Change], [Prior Year Sales], 0)
```

## Reconciliation Logic

```DAX
Order_Variance :=
CRM_Exports[CRM_Amount] - CRM_Exports[Billed_Amount]

Recon_Status :=
IF(
    ISBLANK(CRM_Exports[Billed_Amount]),
    "Missing in ERP",
    IF(
        ABS(CRM_Exports[Order_Variance]) > 0.01,
        "Amount Mismatch",
        "Matched"
    )
)
```

```DAX
Audit_Flag :=
IF(
    ISBLANK(
        LOOKUPVALUE(
            CRM_Exports[Order_ID],
            CRM_Exports[Order_ID],
            ERP_Exports[Order_ID]
        )
    ),
    "Orphan Invoice",
    "Linked"
)
```

## How to Refresh

1. Open [Revenue_Billing_V4.xlsx](Revenue_Billing_V4.xlsx) in Microsoft Excel 2019 or later.
2. Add or replace source files in [CRM_Exports/](CRM_Exports/) and [ERP_Exports/](ERP_Exports/).
3. Keep column names consistent across annual and monthly files.
4. Open **Data > Refresh All** to update Power Query connections and the data model.
5. Review the reconciliation status and PivotTable/dashboard outputs.

## Business Use Cases

- Detect month-end revenue leakage from CRM orders missing in ERP.
- Audit disputed or mismatched billing amounts.
- Identify orphan invoices that do not match valid CRM orders.
- Automate monthly and annual data ingestion.
- Monitor gross profit, billing lag, regional exposure, and revenue variances.
- Support repeatable, audit-friendly reconciliation processes.

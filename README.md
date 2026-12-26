# Executive Summary Dashboard | Microsoft Excel

**Author:** Nikhil Pentapalli  
**Training:** Frontlines Edutech (FLM) — Excel Project  
**Domain:** Sales Analytics | Business Intelligence | MIS Reporting

## 1. Project overview

This project transforms raw sales transaction data into an interactive executive dashboard using Microsoft Excel. It provides management with a consolidated view of regional profitability, customer segment performance, order quantity trends, annual sales, packing efficiency and weekday versus weekend sales.

## 2. Project objectives

- Clean and validate raw transaction data.
- Enrich the dataset using lookup and date functions.
- Summarize business performance using Pivot Tables and Pivot Charts.
- Build an interactive dashboard with shared slicers.
- Translate analytical results into actionable business insights.

## 3. Project files

| File | Description |
| --- | --- |
| `Excel - Post Assessment_Dataset_v1.00.xlsx` | Original source dataset |
| `Excel - Project Work_v1.00.pdf` | FLM project instructions and reference outputs |
| `Execuitive Summary Dashboard.xlsx` | Completed Excel workbook (original filename) |
| `README.md` | End-to-end project documentation |

## 4. Tools and techniques

Microsoft Excel, Excel Tables, Find and Replace, Remove Duplicates, VLOOKUP, XLOOKUP, TEXT, VALUE, IF, OR, Pivot Tables, Pivot Charts, Slicers, Report Connections and dashboard formatting.

## 5. End-to-end project workflow

```mermaid
flowchart TD
    A[Source dataset] --> B[Data understanding]
    B --> C[Data cleaning and validation]
    C --> D[Data transformation]
    D --> E[Pivot Tables]
    E --> F[Pivot Charts]
    F --> G[Executive Dashboard]
    G --> H[Slicers and report connections]
    H --> I[Final validation and business insights]
```

### Step 1 — Data understanding

The original workbook contains two sheets: `Orders` and `Other Info`. Orders contains transaction details, sales, profit, order quantity, product information, customer segment identifiers, regional codes and shipping dates. Other Info contains reference data used for lookup operations.

### Step 2 — Data cleaning

1. Rename `Table1` to `Sales_Data`.
2. Apply Green, Table Style Light 14.
3. Filter and delete blank table rows.
4. Remove duplicates using all 21 original columns.
5. Standardize `OfficeSupplies` to `Office Supplies` using Find and Replace (923 replacements expected by the project instructions).

| Data quality checkpoint | Count |
| --- | ---: |
| Original data rows (excluding header) | 8,411 |
| Blank rows removed | 5 |
| Rows after blank removal | 8,406 |
| Duplicate records removed | 7 |
| Final transaction records | 8,399 |
| Original columns | 21 |
| Final columns | 27 |

The final table occupies `A1:AA8400`. The assessment's row counts of 8,407 and 8,400 include the header.

### Step 3 — Data transformation and feature engineering

Six calculated columns were added to enrich the dataset. The following formulas use Excel's abbreviated structured-reference syntax, equivalent to the formulas stored in the completed workbook.

| Column | Field | Purpose |
| --- | --- | --- |
| V | Region Name | Convert region code into a region name |
| W | Customer Segment | Retrieve customer segment from its ID |
| X | Day Name | Extract abbreviated day of week |
| Y | Year | Extract numeric year without YEAR() |
| Z | Days To Pack | Calculate elapsed days between order and shipment |
| AA | Day Type | Classify orders as weekday or weekend |

**Region Name**

```excel
=VLOOKUP([@[Region_Code]],'Other Info'!$A$3:$C$8,2,0)
```

**Customer Segment**

```excel
=XLOOKUP([@[Customer Segment ID]],'Other Info'!$F$4:$F$7,'Other Info'!$E$4:$E$7)
```

**Day Name**

```excel
=TEXT([@[Order Date]],"ddd")
```

**Year**

```excel
=VALUE(TEXT([@[Order Date]],"yyyy"))
```

**Days To Pack**

```excel
=[@[Ship Date]]-[@[Order Date]]
```

**Day Type**

```excel
=IF(OR([@[Day Name]]="Sat",[@[Day Name]]="Sun"),"Weekend","Weekday")
```

### Step 4 — Pivot Table development

Create six Pivot Tables from `Sales_Data` on the `Pivot Tables & Pivot Charts` worksheet. Use a shared Pivot Cache so both slicers can control every report.

| Report | Rows | Values | Aggregation | Actual workbook range |
| --- | --- | --- | --- | --- |
| Profit by Region | Region Name | Profit | Sum | A3:B9 |
| Profit by Customer Segment | Customer Segment | Profit | Sum | A17:B22 |
| Daily Sales Trend | Day Name | Order Quantity | Sum | I3:J11 |
| Sales by Year | Year | Sales | Sum | I21:J26 |
| Average Days to Pack | Product Sub-Category | Days To Pack | Average | A32:B50 |
| Total Sales by Day Type | Day Type | Sales | Sum | A57:B60 |

Format profit as whole numbers, sales to two decimal places and average packing time to two decimal places. Arrange day names from Sunday through Saturday.

### Step 5 — Data visualization

| Visualization | Chart type | Business purpose |
| --- | --- | --- |
| Profit by Region | Clustered column | Compare regional profitability |
| Profit by Customer Segment | Clustered column | Identify profitable customer groups |
| Daily Sales Trend | Line | Compare order quantity by day of week |
| Sales by Year | Doughnut | Compare annual sales contribution |
| Average Days to Pack | Clustered column | Compare packing efficiency by sub-category |
| Total Sales by Day Type | Clustered bar | Compare weekday and weekend sales |

The Daily Sales Trend chart measures **order quantity**, not sales revenue. Packing time measures the order-to-ship interval, not delivery time.

### Step 6 — Dashboard design

Create a dedicated Dashboard worksheet, add the executive title, arrange the six visualizations, and use a consistent blue-based theme with readable chart titles and labels. The FLM reference uses A1:S23 as the dashboard area, a dark-blue title band, a light-blue separator and a pale-blue chart background.

### Step 7 — Interactive slicers

Insert slicers for **Order Priority** and **Ship Mode**. Open Report Connections for each slicer and select all six Pivot Tables. Both slicer caches in the final workbook contain connections to PivotTable1 through PivotTable6.

Order Priority options: Critical, High, Low, Medium, Not Specified.  
Ship Mode options: Delivery Truck, Express Air, Regular Air.

### Step 8 — Navigation and workbook organization

An additional Navigation worksheet was included beyond the original assessment requirements.

| Worksheet | Purpose |
| --- | --- |
| Navigation | Workbook navigation |
| Pivot Tables & Pivot Charts | Aggregated business reports |
| Dashboard | Executive-level visual reporting |
| Orders | Cleaned and transformed transactions |
| Other Info | Lookup reference data |

### Step 9 — Validation and quality assurance

Validate record counts, calculated columns and grand totals. Clear slicer filters before checking overall metrics. In Excel, select individual and combined slicer values, confirm all six charts respond, then clear filters and save.

## 6. Validated key performance indicators

| Metric | Result |
| --- | ---: |
| Total sales | 15,615,005.99 |
| Total profit | 1,521,767.96 |
| Total order quantity | 214,777 units |
| Average days to pack | 2.03 days |
| Transaction records | 8,399 |
| Weekday records | 5,958 |
| Weekend records | 2,441 |

Sales and profit are presented in source monetary units; no currency is assumed. Transaction records are not necessarily unique orders.

## 7. Key business insights

| Insight | Result |
| --- | --- |
| Highest-profit region | East — 369,051 (rounded) |
| Highest-profit customer segment | Corporate — 599,746 (rounded) |
| Highest order quantity by day | Friday — 31,324 units |
| Highest annual sales | 2009 — 4,383,579.75 |
| Longest average packing time | Envelopes — 2.27 days |
| Shortest average packing time | Scissors, Rulers and Trimmers — 1.71 days |
| Weekday sales | 10,917,700.42 (69.92%) |
| Weekend sales | 4,697,305.57 (30.08%) |

These findings suggest opportunities to investigate regional profit drivers, customer segment performance and packing delays. Weekday totals cover five days per week versus two weekend days, so the total sales comparison alone does not establish stronger sales per day.

## 8. How to use the dashboard

1. Download `Execuitive Summary Dashboard.xlsx`.
2. Open it in Microsoft Excel (Microsoft 365 or Excel 2021+ recommended for XLOOKUP).
3. Open the Dashboard worksheet.
4. Select Order Priority and/or Ship Mode to explore filtered results.
5. Clear the slicers to return to the overall business view.
6. If source records change, use Data > Refresh All and revalidate the totals.

## 9. Skills demonstrated

- Data cleaning and data quality validation
- Advanced Excel formulas and structured references
- Data transformation and analytical feature creation
- Pivot Table aggregation and interactive reporting
- Dashboard design and business data visualization
- Sales analytics, profitability analysis and MIS reporting
- Business insight interpretation and documentation

## 10. Verification scope and limitations

The final workbook's stored transaction values, six calculated-column formulas, six Pivot Tables, shared Pivot Cache and both slicer connection lists were inspected. The main KPI totals were recalculated from stored transaction values. Live slicer behavior and visual formatting should be checked in desktop Excel before submission. The final Pivot Table arrangement differs from the horizontal layout in the FLM reference, and the extra Navigation sheet is a project enhancement.

The dataset includes customer names. Before publishing the workbook or original training materials publicly, confirm permission to share them and remove or anonymize personal information as appropriate.

## 11. Conclusion

This project demonstrates an end-to-end Excel analytics workflow, converting raw sales records into a consolidated and interactive executive reporting solution. The dashboard supports business performance monitoring and provides a practical foundation for data-driven decision-making.

## 12. Acknowledgement

Thanks to Frontlines Edutech (FLM) for the Excel training, project dataset and assessment guidelines.

**Developed by Nikhil Pentapalli**

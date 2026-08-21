# Architecture and Formula Map

## Design objective

The workbook is a portable management-reporting layer for a small or midsize operation that already has order-level data but lacks a clean executive view. It separates editable inputs, source records, calculations, presentation, controls, and handoff instructions.

## Sheet responsibilities

| Sheet | Responsibility | Editable content |
|---|---|---|
| Inputs | Report dates, selected region, KPI targets, assumptions, target shares, and validation lists | Blue cells and lists |
| Data | Synthetic source rows plus nine formula-driven derived columns | Raw input columns only |
| Calculations | Monthly, regional, and channel aggregations | None |
| Dashboard | Eight KPI cards, two charts, and management decision signals | None |
| QA | Twelve reconciliation and validity checks | Tolerances only when policy changes |
| Guide | Update instructions, compatibility, delivery checklist, and limits | Documentation only |

## Data model

Each source row represents one order record. The source fields are:

- Order ID and dates
- Region, channel, product, segment, and owner
- Units, price, discount, and unit cost
- Order status and promise/delivery dates

Nine derived columns are formula-driven:

1. Month
2. Revenue
3. COGS
4. Gross Profit
5. Gross Margin
6. Delivery Days
7. On Time
8. Duplicate ID Count
9. Region Valid

## Formula definitions

Representative row formulas:

```excel
=IF(B5="","",DATE(YEAR(B5),MONTH(B5),1))
=IF(A5="","",ROUND(H5*I5*(1-J5),2))
=IF(A5="","",ROUND(H5*L5,2))
=IF(A5="","",K5-M5)
=IF(A5="","",IFERROR(N5/K5,0))
=IF(R5="","",R5-B5)
=IF(A5="","",IF(R5="","Pending",IF(R5<=Q5,"Yes","No")))
=IF(A5="","",COUNTIF($A$5:$A$300,A5))
=IF(D5="","",IF(COUNTIF('Inputs'!$I$4:$I$7,D5)=1,"Valid","Invalid"))
```

Commercial rollups exclude `Cancelled` records. The monthly revenue formula uses a bounded range and the selected-region control:

```excel
=SUMIFS(
  'Data'!$K$5:$K$300,
  'Data'!$C$5:$C$300,$A5,
  'Data'!$D$5:$D$300,IF('Inputs'!$B$6="All Regions","*",'Inputs'!$B$6),
  'Data'!$P$5:$P$300,"<>Cancelled"
)
```

## KPI definitions

| KPI | Definition |
|---|---|
| Revenue | Sum of non-cancelled row revenue |
| Target attainment | Revenue ÷ allocated revenue target |
| Gross margin | Non-cancelled gross profit ÷ non-cancelled revenue |
| On-time delivery | Delivered rows marked `Yes` ÷ delivered rows |
| Average delivery days | Sum of delivery days for delivered rows ÷ delivered row count |
| Orders | Count of non-cancelled orders |
| Open orders | Rows not `Delivered` and not `Cancelled` |
| Units | Units on non-cancelled orders |

## Dashboard charts

1. **Monthly revenue vs target** — line chart with text month labels and dollar-formatted axis.
2. **Regional revenue vs target** — bar chart comparing actual revenue with annual target allocation.

Both charts are native workbook objects whose series reference the formula-backed `Calculations` sheet.

## Control strategy

- Input validation constrains region selection, numeric targets, regional target shares, and source categories.
- Conditional formatting exposes positive/negative variances, delivery exceptions, invalid mappings, and QA failures.
- QA checks compare rollups directly with source formulas instead of accepting dashboard totals on trust.
- Formula ranges are bounded to rows 5:300 for performance and Google Sheets portability.

## Compatibility strategy

The workbook uses standard formulas shared by modern Excel and Google Sheets: `DATE`, `YEAR`, `MONTH`, `ROUND`, `IF`, `IFERROR`, `SUM`, `SUMIF`, `SUMIFS`, `COUNTIF`, `COUNTIFS`, `MAX`, `MIN`, and `ABS`.

It deliberately avoids VBA, macros, external links, volatile formulas, dynamic-array dependencies, Power Query, and platform-specific scripts.

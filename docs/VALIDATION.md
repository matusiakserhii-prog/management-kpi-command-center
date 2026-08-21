# Validation Report

Validation date: 2026-08-21 (Europe/Warsaw)

## Release verdict

**PASS — no known P0/P1 defects in the delivered demonstration.**

The final `.xlsx` was reopened with the spreadsheet artifact runtime after export and checked independently from the in-memory build state.

## Post-export evidence

| Control | Result |
|---|---:|
| Expected sheets | 6/6 present |
| Synthetic source rows | 192 |
| Non-cancelled KPI orders | 188 |
| Native Dashboard charts | 2 |
| QA checks | 12/12 PASS |
| Formula error matches | 0 |
| Duplicate ID exceptions | 0 |
| Invalid region mappings | 0 |
| Delivered rows missing dates | 0 |
| Revenue reconciliation delta | within $0.01 |
| Gross-profit identity delta | within $0.01 |

## Verified KPI snapshot

- Recognized revenue: **$2,376,283.45**
- Target attainment: **101.55%**
- Gross margin: **41.00%**
- On-time delivery: **80.43%**
- Average delivery days: **3.99**
- Non-cancelled orders: **188**
- Open orders: **4**
- Units: **6,960**

## Formula audit

Nine representative Data formulas and five high-impact aggregation formulas remained present after export. The verified formula groups cover:

- Date bucketing
- Revenue, cost, profit, and margin
- Delivery duration and SLA classification
- Duplicate and mapping controls
- Region-filtered monthly revenue and targets
- Total gross margin, on-time rate, and average delivery days

The formula-error scan matched zero instances of `#REF!`, `#DIV/0!`, `#VALUE!`, `#NAME?`, or `#N/A`.

## Visual QA

Current renders were inspected for every worksheet:

- `Inputs`: visible controls, assumptions, validation lists, and synthetic-data disclosure.
- `Data`: readable headers, filters, typed numbers/dates, derived columns, and conditional status colors.
- `Calculations`: readable monthly, regional, and channel tables with positive/negative variance treatment.
- `Dashboard`: eight visible KPI cards, readable month labels, two populated charts, and a management-focus block.
- `QA`: clear model status, 12 visible checks, tolerances, fix locations, purposes, and PASS states.
- `Guide`: unclipped four-step update workflow, workbook architecture, compatibility notes, delivery checklist, and production boundaries.

Five portfolio visuals were produced from those current workbook renders and verified at exactly 1000×750 pixels.

## Remaining limits

- The dataset is synthetic and is not proof of client results.
- Google Sheets compatibility is design-verified against shared formulas and native import conventions; a live account import was not performed.
- The workbook is intentionally bounded through row 300. Extend formulas, validation, tables, and aggregation ranges for larger datasets.
- No live connectors, scheduler, user authentication, approval workflow, or row-level security are included.
- Calendar days, USD currency, and the included KPI definitions are explicit demo assumptions that should be adapted during discovery.

Machine-readable evidence is stored in `verification/verification-summary.json`.

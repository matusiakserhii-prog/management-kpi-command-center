# Management KPI Command Center

An executive-ready Excel workbook that converts order-level operating data into a management scorecard for revenue, target attainment, gross margin, delivery performance, backlog, order volume, and unit volume. It is Google Sheets-ready by design; the included release was verified as `.xlsx`, not through a live Sheets account import.

> Independent synthetic demonstration. The dataset is fictional and the project does not claim results from a real client.

## What the workbook delivers

- Six documented worksheets: `Inputs`, `Data`, `Calculations`, `Dashboard`, `QA`, and `Guide`.
- A formula-driven executive dashboard with eight KPI cards and two native charts.
- Monthly, regional, and channel rollups controlled by a region selector.
- Visible targets, assumptions, data-validation lists, conditional formatting, and update instructions.
- A 12-check QA gate that reconciles source rows, duplicate IDs, region mappings, revenue, gross profit, delivery dates, service labels, target shares, selector validity, margin, and negative revenue.
- A standard `.xlsx` deliverable with no macros and bounded formulas through row 300.
- A layout designed to import as a native Google Sheet using **File → Import → Upload → Create new spreadsheet**.

## Verified demonstration results

The included synthetic model contains 192 source rows, of which 188 are non-cancelled orders used in commercial KPI rollups.

| KPI | Verified value |
|---|---:|
| Recognized revenue | $2,376,283.45 |
| Target attainment | 101.55% |
| Gross margin | 41.00% |
| On-time delivery | 80.43% |
| Average delivery days | 3.99 |
| Non-cancelled orders | 188 |
| Open orders | 4 |
| Units | 6,960 |

The post-export audit confirmed six expected worksheets, two native charts, 12/12 QA checks passing, and zero matched spreadsheet formula errors.

## Workbook flow

```text
Inputs ───────────────┐
                     ├──> Calculations ───> Dashboard
Data ──> row formulas┘            │
                                  └──> QA controls

Guide explains refresh, compatibility, and production boundaries.
```

## Core formulas

- `Revenue = Units × Unit Price × (1 − Discount)`
- `COGS = Units × Unit Cost`
- `Gross Profit = Revenue − COGS`
- `Gross Margin = Gross Profit ÷ Revenue`
- `Delivery Days = Delivered Date − Order Date`
- `On Time = Delivered Date ≤ Promised Date`
- Revenue, gross profit, orders, and units exclude `Cancelled` rows from commercial rollups.
- Monthly, regional, and channel views use bounded `SUMIFS`, `COUNTIFS`, and `COUNTIF` formulas.

No volatile formulas, external workbook links, VBA, macros, Power Query, or hidden live connections are used.

## Quick start

1. Open `deliverables/management-kpi-command-center.xlsx` in Microsoft Excel, or import it into a new Google Sheet.
2. Paste source values into the documented raw columns on `Data`.
3. Copy the gray derived formulas into any new rows up to row 300.
4. Update the blue assumptions and region selector on `Inputs`.
5. Review `Dashboard`, then confirm `QA!B3` displays `PASS`.

## Repository map

```text
.github/workflows/ci.yml     Active Linux release verification
deliverables/                 Final workbook
docs/                         Architecture, validation, and commercial copy
portfolio/                    Five Upwork-ready 1000×750 visuals
scripts/                      Reproducible workbook, audit, and visual builders
verification/                 Machine-readable build and post-export evidence
```

The workbook itself does not require Node.js or Python. The scripts document how this demonstration was built and verified in its original authoring environment.

## Portable build workflow

The repository does not depend on a particular parent directory:

- `scripts/build_workbook.mjs` writes the primary workbook to `deliverables/management-kpi-command-center.xlsx`.
- `scripts/verify_workbook.mjs` verifies that repository-local deliverable by default.
- `scripts/create_portfolio_images.py` writes the five images to `portfolio/`.
- If an ancestor already contains `outputs/demo4`, the scripts update that mirror automatically without recording its machine path.
- Set `KPI_COMMAND_CENTER_OUTPUT_DIR` to explicitly select another output mirror.
- Set `KPI_COMMAND_CENTER_WORKBOOK` only when the verifier should inspect an external workbook copy.

Workbook authoring requires a Node environment that provides `@oai/artifact-tool`; portfolio rendering requires Python with Pillow. End users only need the delivered `.xlsx`.

## Automated release verification

The active GitHub Actions workflow uses only Python's standard library. It verifies the workbook hash against both evidence files, checks the six-sheet and two-chart Open XML contract, requires at least 2,800 formula cells, rejects external links, VBA, encrypted or unsafe archive entries, confirms all five portfolio images are 1000×750, and then runs the repository privacy/archive audit. It does not require workbook-authoring credentials or private packages.

## Production boundaries

- The included data is synthetic and must be replaced before production use.
- The model has no live connectors, scheduled refresh, authentication, approval workflow, or row-level security.
- Currency is USD and delivery duration uses calendar days.
- The current bounded source capacity is 296 rows total (192 populated plus 104 available rows). Larger datasets require extending formulas and aggregation ranges.
- Native Google Sheets import is supported by the workbook design, but a live import was intentionally not performed during this build because no external account changes were authorized.
- Excel theme details and chart sizing can render slightly differently after Google Sheets import; review the imported dashboard once.

## License

MIT — see [LICENSE](LICENSE).

# Visible KPI alignment check

Current files checked after the final deterministic build:

- `renders/dashboard.png`
- `outputs/demo4/portfolio/01-cover-kpi-command-center.png`
- `outputs/demo4/portfolio/02-executive-dashboard.png`

Method: Tesseract OCR 5 (`eng`, page segmentation modes 6 and 11), followed by direct visual inspection.

| Visible claim | Evidence/README value | OCR / visual result |
|---|---:|---:|
| Revenue | $2,376,283.45 | `$2,376,283` visible in the workbook render; the cover now leads with `8 executive KPI cards` rather than a synthetic revenue hook |
| Target attainment | 101.55% | `101.6%` visible; `101.6% target` badge |
| Gross margin | 41.00% | `41.0%` visible |
| On-time delivery | 80.43% | `80.4%` visible; `80.4% on-time` badge |
| Average delivery days | 3.99 | `4.0` visible; `4.0-day cycle` badge |
| Source rows | 192 | `192 source rows` cover badge |
| Non-cancelled orders | 188 | `188` visible in Dashboard card |
| Open orders | 4 | `4` visible in Dashboard card |
| Units | 6,960 | `6,960` visible in Dashboard card |
| QA checks | 12/12 PASS | `12/12 QA PASS` cover badge and QA render |
| Native charts | 2 | `2 native charts` cover badge and two populated chart objects |
| Revenue variance | +$36,283 | `+$36.3K` executive action card |
| Margin gap | +3.0 percentage points | `+3.0 pp` executive action card |
| Delivery gap | -9.57 percentage points | `-9.6 pp` executive action card |
| Sheets wording | Live import not performed | `Google Sheets-ready` and `Sheets-ready design`; no claim of completed native delivery |

Result: **PASS — current workbook render, differentiated action-panel visual, portfolio claims, verification evidence, and README are aligned.**

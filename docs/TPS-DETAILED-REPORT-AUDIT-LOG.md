# TPS Detailed Report Implementation Audit Log

This log records implementation decisions and verification evidence for the TPS Data report-generation replacement. It is intentionally separate from the product changelog so the exact report scope can be audited later.

## 2026-12-11 — Reference verification

- Re-audited `Primark-Compliance-Report-Generator`, including `supplier_report.py`, `extract.py`, `routes.py`, report templates, metrics, actions, PDF lifecycle, and tests.
- Confirmed Primark generates supplier reports only. Factory data appears inside a supplier report; factory search resolves to associated suppliers. It does not expose a separate factory PDF/workbook.
- Applied the explicitly broader Matalan requirement: the new generator supports both supplier-wise and factory-wise reports.
- Re-audited the supplied Fakir Knitwears reference: eight PDF pages (three A4 portrait and five A4 landscape) and one 33-column raw-data Excel sheet.
- Decision: reproduce the reference's information density, mixed orientation, repeated headers/footers, and full transaction annexes, but use a distinct square/technical Matalan design rather than the rounded Primark visual language.

## 2026-12-11 — Shared report data contract

- Added `tps_reporting/data.py` as a read-only report data service.
- No database schema, import routine, core calculation, or source data was changed.
- Added deterministic supplier/factory name normalization; no fuzzy matching is used.
- Added supplier, factory, packaging-supplier, monthly, unmatched-name, Density-detail, and Tracker-detail contexts.
- Locked calculations to the documented formulas:
  - Total order = Density `number_cartons` sum.
  - Actual collected = Tracker `carton_qty` sum.
  - Variance = actual minus order.
  - Average monthly need = total order divided by inclusive calendar months.
- Added both supplier and factory report-subject options.

## 2026-12-11 — PDF renderer

- Added a standalone Jinja2/HTML/CSS/Playwright report renderer.
- Added local Manrope and DM Sans variable fonts plus their OFL licences from the official Google Fonts repository.
- Reused the exact project PACD and Matalan logo assets.
- Added offline inline SVG charts; no web chart service or runtime network request is used.
- Added A4 portrait overview/operations/methodology pages followed by A4 landscape Density and Tracker annexes.
- Added repeated logos, generated date, and automatic `Page x of y` footer.
- Added browser reuse/recycling and an installed-Chrome fallback for Windows development.
- Added Docker installation of pinned Playwright Chromium.

## 2026-12-11 — Excel renderer

- Added a nine-sheet workbook:
  1. Overview
  2. Supplier Comparison
  3. Factory Comparison
  4. Packaging Suppliers
  5. Monthly Requirements
  6. Density Detail
  7. Tracker Detail
  8. Unmatched Names
  9. Methodology
- Added PACD/Matalan logos, branded title/KPI areas, monthly chart, filters, frozen headers, table objects, conditional status/variance formatting, number formats, page setup, and dynamic source columns.
- Confirmed the Density and Tracker detail sheets are not capped at the on-screen 250-row limit.

## 2026-12-11 — TPS Data integration

- Removed the former TPS comparison cards, tabs, summary tables, and old workbook download implementation from `pages/10_TPS_Data.py`.
- Kept the report-period and packaging-supplier filters.
- Added Supplier/Factory report-type selection and searchable report-subject selection.
- Added paired PDF/Excel output for a single subject.
- Added ZIP output containing paired PDF/Excel files for multiple subjects.
- Added persistent report caching keyed by data revision, subject, period, packaging-supplier selection, output type, and report-template version.
- Added progress reporting and per-subject error collection.

## 2026-12-11 — Verification evidence

- Python compile validation passed for the TPS page and all `tps_reporting` modules.
- Dedicated unit suite: `5 passed`.
- Real-data supplier validation:
  - Subject: `DESIGN ARC ASIA LIMITED`
  - Density rows: 3,190
  - Tracker rows: 0
  - PDF: 93 pages, portrait pages followed by landscape pages
  - Excel: all nine sheets; Density Detail contains all 3,190 records
- Real-data factory validation:
  - Subject: `AR Tex Composite Ltd`
  - Density rows: 1,842
  - Tracker rows: 19
  - PDF: 56 pages, portrait pages followed by landscape pages
  - Excel: all nine sheets and both source-detail tables
- Visually inspected the factory PDF in Chrome. Confirmed logo proportions, Matalan palette, distinct technical/grid composition, readable KPIs/charts, page footer, and portrait-to-landscape transition.
- Loaded the TPS report-generator UI against the existing local database and confirmed 46 supplier and 73 factory subjects were available under the active filters.

## 2026-12-12 — Final verification

- Corrected the Factory selector's plural UI copy from `factorys` to `factories`; report calculations and source queries were unchanged.
- Re-ran the dedicated TPS report suite: `5 passed`.
- Re-ran Python compilation for the TPS page and every report-generation module: passed.
- Re-ran `git diff --check`: no whitespace errors.
- Re-confirmed the tracked change scope contains only the TPS page, report-runtime setup, project documentation, and changelog. No database, import, reconciliation, or non-TPS page implementation was modified.

## Guardrails

- No Git push was performed.
- `core.py`, database schema, imports, and non-TPS application pages were not changed.
- Primark contacts, signatures, ranking logic, compliance wording, logos, and colours were not copied.
- Generated validation artifacts remain under ignored `.local/` and are not source-controlled.

## 2026-12-12 — Background generation lifecycle

- Moved PDF/Excel rendering and ZIP creation out of the Streamlit page run into one process-wide worker.
- Added thread-safe progress snapshots so navigation and page reruns do not interrupt generation.
- Enforced one active Supplier-or-Factory job globally, including a race-safe conflict guard.
- Added a confirmation dialog that cancels the current job cooperatively before queuing a replacement.
- Preserved the completed ZIP and failure manifest for download when the user returns to TPS Data.
- Verified a real one-supplier job returned immediately, completed asynchronously and produced both `PDF/` and `Excel/` ZIP entries.

## 2026-12-12 — Generator paused pending methodology review

- Disabled the detailed per-entity generator with `REPORT_GENERATION_ENABLED = False`; no generator UI, worker, dialog or progress code executes.
- Preserved the complete generator and background-worker implementation for possible later reuse; no report-generation code was deleted.
- Added four interactive comparison cards: TPS allocation, Tracker actual, remaining against allocation and above allocation.
- Card selection filters both normalized-name Supplier and Factory tables without claiming that an uncollected balance was outsourced.
- Added one Excel download containing the same visible columns and active-card rows in `Supplier Comparison` and `Factory Comparison` sheets.
- Changed the comparison cache to retain the prepared dataset and both grouped tables in memory until the data revision, period or packaging-supplier filter changes; revision polling is reused for 30 seconds during rapid navigation.
- Added a compact red spinner around comparison preparation. Rebuilt the comparison table with separate borders and a solid sticky `thead` layer so scrolling row text cannot show through.

## 2026-12-12 — Bulk builder and intended comparison

- Fixed the report progress callback (`DeltaGenerator.progress`) that caused the reported build exception.
- Removed the obsolete packaging-supplier allocation cards, active-row table, chart and supplier-position section.
- Added the intended normalized-name comparison by supplier and factory: TPS allocated cartons, Tracker collected cartons, average monthly requirement, variance and status.
- Replaced the initial full-payload query with a cached lightweight entity catalog; full Density and Tracker details now load only after Build reports is submitted.
- Added one bulk selector: Supplier generates all filtered suppliers; Factory generates all filtered factories. One ZIP contains `PDF/` and `Excel/` folders.
- Removed the explanatory report-output card requested by the user.
- Verification: Python compilation passed, five dedicated report tests passed, and all ten application pages passed headless-browser smoke testing with zero Streamlit exceptions or load-error panels.

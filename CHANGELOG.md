# Changelog

All notable changes to the Matalan Carton Supply Report are documented here.

The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/), and this project uses [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

### Large Density imports

- Replaced synchronous, whole-file Density parsing with disk-backed import jobs, streaming CSV and read-only XLSX/XLSM parsing, bounded 2,000-row database batches and a separately resource-limited worker container.
- Automatically combined repeated SupplierCode/Supplier PO/Child PO/Line Code order lines, summing PO quantity and carton quantity while retaining every original occurrence in Density history.
- Used the last physical source occurrence for descriptive, date and workflow fields, while failed validation, worker interruption and failed final merge continue to leave active data unchanged.
- Added background validation/update percentage, estimated remaining time, stale-worker recovery, file/row/archive/payload/disk safety limits, ZIP-bomb checks, a shared staging volume, and matching 250 MB Streamlit/Nginx upload limits.
- Verified the streaming validator locally with a 121.2 MB, 400,000-row CSV using 4.1 MB peak traced Python allocation; repeated identities are now consolidated automatically before the atomic update.

### Embedded admin mode

- Added an explicit `?embedded=1` presentation mode for the unified Matalan admin portal. It hides only the duplicate Streamlit navigation sidebar while leaving every report page, calculation, upload, edit and download workflow unchanged; standalone navigation remains the default.

### UI alignment

- Matched the Dashboard carton-mix and Live Summary panels to one fixed desktop height, kept summary rows inside a scrollable table, normalized reconciliation heading/card spacing, and changed reconciliation card text to grey-black at rest and white on hover/selection. Added an optional Before October/After October on-screen Discrepancy view using the established 1 October 2026 cutoff; clicking the selected period again restores the complete view, while core queries and generated exports remain unchanged.
- Began the project-wide MatalanAllProject visual alignment. The centralized UI layer now supplies Manrope/DM Sans typography, a warm off-white canvas, deep-navy technical navigation, crimson actions and focus states, square controls and panels, ruled KPI strips, unified table/upload/alert surfaces, responsive behavior and reduced-motion support across every page.
- Replaced the application logo files with the exact PAC-D and Matalan brand assets used by `MatalanAllProject`; existing report and website references retain their stable target filenames.
- Matched the reference admin shell dimensions and behavior: 238px expanded/72px collapsed navigation, 82px desktop top bar, exact logo sizing, visible ADMIN/PROGRAMME labels and collapse control, a non-overlapping Logout row after navigation, and a calibrated page inset below the overlaid Streamlit header. No page workflow or data callback changed.
- Refined the shared navigation shell to match the Matalan admin reference: removed duplicate header logo/sidebar controls, restored a high-contrast directional collapse glyph, enlarged the minimal navigation icons, and added a reliable vector logout icon without changing page functionality.
- Tightened the navigation rail to the supplied side-by-side proportions, removed Streamlit's extra horizontal inset and navigation separator, matched the reference's light outline icon weight, and returned Logout to normal scroll flow after the final navigation item to prevent overlap.
- Left-aligned the Dashboard heading and replaced the TPS-specific boxed title strip with the shared report header; its compact row counter now updates from the active comparison dates and packaging-supplier selection.
- Reworked the TPS filter into a compact reference-inspired control: comparison dates and a live selected-supplier count share the top bar, while the searchable native supplier selector uses dense crimson chips with balanced row spacing.
- Compressed the TPS filter further: reduced date/search/chip heights, packed supplier chips without artificial justification gaps, removed the native trailing clear control, and added a functional clear-all × beside the selected count.
- Corrected the TPS zero-selection state so the native and custom search prompts never overlap and the empty chip area collapses to a single compact search row.
- Replaced the legacy TPS KPI cards, detail table and chart with a compact allocation-monitoring report. The TPS page now compares Density orders with Tracker collection by supplier and factory, calculates average monthly need and variance/status, exposes unmatched names, supports table search, and downloads all four views in one workbook; core storage and import workflows remain unchanged.
- Replaced that interim TPS comparison report with the final detailed report generator: supplier- and factory-wise PDF/Excel outputs, multi-subject ZIP downloads, Matalan/PACD-branded mixed-orientation PDFs, nine-sheet workbooks, monthly charts, operational comparisons, unmatched-name review, full Density/Tracker annexes, revision-aware caching and isolated report-generation tests. No import or database behaviour changed.
- Added the intended normalized-name TPS/Tracker comparison by supplier and factory, showing TPS allocated cartons, Tracker collected cartons, average monthly requirement, variance and status. The one-row bulk builder generates every supplier or every factory in one ZIP with separate `PDF/` and `Excel/` folders; full source details load only after submission and generated outputs are revision-cached.
- Consolidated bulk report feedback into one determinate progress bar that advances through data loading, each PDF, each Excel workbook and ZIP creation, then reports the completed file count.
- Moved bulk TPS generation to a process-wide single-worker background queue. Navigation no longer interrupts a build, progress/download state survives page changes, and a confirmed replacement cancels the active Supplier or Factory job before the other type can start.
- Replaced the read-only TPS comparison dataframes with lightweight server-rendered tables so supplier/factory rows appear with the section instead of waiting for a separate client-side grid initialization.
- Paused the detailed PDF/Excel generator behind a documented disabled feature flag while its allocation methodology is reviewed; all implementation remains preserved. Replaced its UI with four interactive allocation/actual/remaining/above-allocation cards and a two-sheet Supplier/Factory comparison workbook matching the visible tables.
- Reused the fully prepared TPS/Tracker dataset and supplier/factory comparison rows from an in-memory, revision-aware cache when navigating away and back. Added a small red comparison-loading spinner and rebuilt the table header as a solid sticky layer so scrolling rows cannot show through it.

### Added

- TPS Data under Manage, with supplier/date filters, clickable Approved/Not Approved/actual/remaining cards, card-filtered detail and Excel downloads, and a separately downloadable supplier supply-position table.
- Incremental Density CSV/XLSX imports with validation, persistent parse caching, active-row upserts and retained per-upload history.
- eBiz data page (Manage) to view, edit and delete eBiz rows; SO_1/SO_2 and the vendor key are recalculated on save.
- Tracker data deletes: selected rows, a supplier's shipment month (both sheets) or every row from one imported file, each with a confirmation step.
- PDF reports redesigned as statements: small logos, a shipping-mark box with supplier, period and row type, equal-weight totals, quiet tables, dates as `01 Aug 2026`, and "Sheet x of y". L and W are left out of PDFs only. Excel twins carry the same statement header.

### Changed

- Quarters: Q1 2026 is Dec 2025 – Mar 2026; later quarters are calendar quarters (Q4 2026 = Oct–Dec, Q1 2027 = Jan–Mar).
- Labels: PACD → PACD Rebate, Rebate rate → Matalan Rate; report headers read "PACD Rebate (4%)" and "Matalan Rebate (5%)".
- The browser tab shows "Matalan Carton Supply Report" while the app loads instead of "Streamlit".

- Responsive multipage website with grouped navigation for Dashboard, report building/live views, Tracker data, Rates, and Data import.
- Branded PACD/Matalan page shell using the existing left and right logo assets.
- Dashboard with live Summary-report KPIs, quarterly packaging-supplier volumes, Standard/Custom breakdown and Tracker-to-eBiz reconciliation.
- Dedicated live Cross Reference, Discrepancy Report and Rebate Report pages under Reports, including report-aligned filters, totals, detail tables and downloads.
- Editable tracker page for all imported `TRACK_STD` and `TRACK_CUS` source fields, with supplier filters and 250-row pagination.
- Transactional tracker-edit validation, including manual `YYYY-MM-DD` and `DD/MM/YYYY` dates and recalculation of supplier keys.
- Dockerfile, Docker Compose persistence, health check, and nginx reverse-proxy template for hosted deployment.

### Changed

- Rebate report has two types: all tracker rows, or only rows with an eBiz Sales Order # (blank and `0` left out). The second type's file name and title say "with SO#".
- Every PDF report has an Excel twin with the same rows and totals: Rebate report and Discrepancy report on their pages, and Full Tracker (PacD/Matalan) and Discrepancy in the Build reports ZIP and Reports folder.
- Storage moved from SQLite to PostgreSQL (psycopg 3). The connection comes from `DATABASE_URL`, which replaces `CARTON_DB`; production uses AWS RDS `database-1` over verified TLS.
- The hosted URL prefix is now `/carton-supply-report/` (Streamlit base path, Docker health check, nginx template).
- Pages no longer hold their database connection inside widget format functions, so open browser tabs do not keep connections open.
- `app.py` is now the website router; feature UI is separated into page modules.
- Dashboard spacing, KPI density and chart sizing were redesigned for a compact modern layout without overlapping graph content.
- Dashboard filters now select fiscal year and packaging suppliers; all dashboard Summary values use the same aggregation source as the generated Summary Excel workbook. `assets/favicon.png` is the browser tab icon.
- The fixed brand bar now includes an explicit responsive layout spacer, uses a larger Matalan logo, and cannot overlap dashboard content.
- The attribution is now a single compact chip fixed to the bottom-right of the viewport. It is rendered with the page header rather than as a footer section, reserves no document space, and page content scrolls behind it.
- `run.bat` now creates a virtual environment and installs requirements automatically before launch.
- Local and hosted report/database paths can be configured with `REPORTS_DIR` and `CARTON_DB`.
- SQLite schema v5 removes the out-of-scope assignment-management tables while preserving tracker, rate, date-correction and eBiz data.
- Test coverage includes schema migration, shared live-Summary calculations, reconciliation totals and page smoke coverage.

### Verification

- 89 automated checks pass (`python -m pytest check.py -q`).
- All eight website entry points load without exceptions.
- A live local server returned HTTP 200 and `ok` from `/_stcore/health`.

## [2.0.0] - 2026-10-19

The eBiz reconciliation release. Phase 2 features were completed on 2026-10-08 and published as v2.0.0 with the project documentation.

### Added

- eBiz export import for `.xlsx` and `.xlsm` files, with header detection in rows 1–10, required-column validation, optional columns, and vendor spellings merged into vendor keys.
- Sales Order splitting for `Order Number` values such as `7124561|7124562`, into `SO_1` and `SO_2`, with numeric values normalised to text.
- eBiz upload preview with rows, quantity, and total rebate per vendor, plus duplicate-vendor detection across files.
- Atomic **Replace all eBiz data** action: every existing eBiz row is deleted and the uploaded files are inserted in one transaction.
- Cross-reference matching of tracker rows against eBiz per Sales Order, including SO_1 matches, SO_2 fallback matches, eBiz-only orders, tracker rows without an SO#, and the statuses `Not in eBiz`, `Tracker > eBiz`, `Tracker < eBiz`, and `Match`.
- Discrepancy Report PDF with five sections: tracker orders not found in eBiz, tracker > eBiz, tracker < eBiz, tracker rows with no SO#, and eBiz orders not found in tracker.
- Cross Reference workbook with a tracker-vs-eBiz sheet per SO# and a separate sheet for eBiz orders missing from the tracker.
- Reports tab option to include the Discrepancy Report and Cross Reference in the build, zip bundle, and **Save all** output.
- Database schema version 3, adding the `ebiz` table while preserving existing tracker, rate, and date-correction data.
- Project documentation: `README.md`, `REQUIREMENTS.md`, `RELEASES.md`, `CHANGELOG.md`, and pinned dependencies in `requirements.txt`.

### Changed

- eBiz comparison deliberately ignores the fiscal-year and quarter filters because eBiz rows have no dates; all tracker rows for each selected supplier are compared.
- Discrepancy and Cross Reference reports are generated only for selected suppliers that have eBiz rows.
- Reports layout was adjusted for real tracker data.

### Fixed

- Vendor-less eBiz total and footer rows are skipped instead of being imported as data.
- Discrepancy Report and Cross Reference pagination, section bars, and table layout on real data.
- Discrepancy Report sections with no findings now print “No discrepancies found.”

### Verification

- 78 automated checks pass (`python -m pytest check.py -q`).

## [1.0.0] - 2026-10-07

The initial tracker reporting release.

### Added

- SQLite storage for `TRACK_STD` and `TRACK_CUS` tracker rows, with schema versioning and automatic creation of `carton.db`.
- Excel import with header-row detection, data cleaning, Excel error handling, date conversion, template-row skipping, and a cached-value guard.
- Multi-file tracker import with a preview of rows per sheet, supplier, and shipment month, plus replacement counts.
- Duplicate-file detection for the same sheet, supplier, and shipment month.
- Transactional replace-overlap import: for each supplier and shipment month, existing rows are replaced by the imported rows.
- Supplier identity rule that merges spelling variants by the upper-cased first word of the packaging supplier name.
- Date sanity checks for future dates, dates before 2020, text dates, day/month swaps, lost years, and PO dates outside the expected lead time.
- Editable suggested date corrections, saved in the database and reused automatically when the same rows are imported again, with an option to forget corrections.
- Date-effective PACD and Matalan rebate rates per carton type, editable on the Rates tab.
- Validation that rate rows use `STD`/`CUS`, valid dates, percentages between 0 and 100, unique effective dates, and that every dated shipment keeps a rate.
- Rate-aware views `v_std` and `v_cus` that calculate PACD, Matalan rebate, fiscal year, and quarter.
- Summary workbook with logos, supplier overview, quarter-by-carton-type sections, subtotals, grand totals, notes, and print setup.
- Full Tracker PDFs for PacD and Matalan with logos, repeated headers, quarter subtotals, grand totals, and page numbering.
- Tracker Raw Data workbooks, one per selected quarter, with Standard and Custom carton blocks.
- Shipment Tracking export with `TRACK_STD` and `TRACK_CUS` sheets for all dated rows of a supplier.
- Report zip bundle and **Save all** to `Reports/<Month>/<Supplier>/`.
- Windows launcher `run.bat`, bound to localhost.

### Changed

- Summary workbook changed from a basic table to a professional, print-ready report layout.
- Import supports several files at once, and reports can be built for several suppliers at once.

### Fixed

- Header row is found within rows 1–10 instead of assuming row 2.
- Supplier spelling variants merge correctly on import and re-import.
- Downloads are cleared when inputs change, preventing stale report files.
- Selections with no data show a clear message instead of writing empty reports.
- Missing rates are guarded on import and when saving rates.
- Startup is hardened for schema upgrades and existing databases.

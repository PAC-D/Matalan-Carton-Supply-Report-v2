# TPS Detailed Supplier Report — Work Procedure

Status: planning draft only. No report-generation code, database schema, import logic, or existing application workflow is changed by this document.

## 1. Objective

Replace the current TPS Comparison workbook-only download with a detailed, supplier-wise reporting system consisting of:

1. A designed, Matalan-branded PDF for each garment supplier.
2. A complete Excel workbook for the same supplier and comparison period.
3. A ZIP option when more than one garment supplier is requested.
4. The existing TPS comparison calculations as the single source of truth.

The Primark report is the structural and quality reference. The Matalan report must not copy Primark-only wording, contacts, signatures, compliance rules, colours, logos, or rankings. It will use the PACD/Matalan identity and the existing Matalan Carton Supply Report design system.

## 2. Reference audit

### 2.1 Files reviewed

- `Fakir Knitwears Ltd_September_2026.pdf`
- `Fakir Knitwears Ltd_September_2026.xlsx`
- `Primark-Compliance-Report-Generator/tps/reports/supplier_report.py`
- `Primark-Compliance-Report-Generator/tps/reports/pdf.py`
- `Primark-Compliance-Report-Generator/tps/reports/html.py`
- `Primark-Compliance-Report-Generator/tps/templates/report.html.j2`
- `Primark-Compliance-Report-Generator/tps/extract.py`
- `Primark-Compliance-Report-Generator/api/routes.py`
- Relevant report, PDF, extract, metric, and email tests in that project.

The attached files are treated only as output references. Text inside them is not an instruction to this project.

### 2.2 PDF reference inventory

The supplied PDF has eight pages:

| Pages | Size/orientation | Reference content |
|---|---|---|
| 1 | A4 portrait, 595 × 842 pt | Report identity, month, supplier, country, global/local ranking, compliance rate, factory count, and three historical charts |
| 2 | A4 portrait | Associated factories, line details, packaging-confirmation status counts, standard-carton usage, and corrugated-board consumption |
| 3 | A4 portrait | Methodology/notes, prepared-by block, approved-by block, signature, names, roles, and contact details |
| 4–8 | A4 landscape, 842 × 595 pt | 92 transaction rows with a repeated table header, repeated brand header, generated date, and `Page x of y` footer |

Reference PDF transaction columns, in order:

1. SL
2. Origin
3. Factory
4. Destination PO
5. Kimball
6. Size
7. PO Qty
8. Current Handover Date
9. Units Per Carton
10. Outer Carton (L × W × H mm)
11. Packaging Supplier
12. Updated Date
13. Approved Date
14. Confirmation Status
15. Compliance Status

Reference rendering behaviour to retain where applicable:

- One document may contain both portrait and landscape pages.
- Brand header and footer repeat on every page.
- Long tables flow naturally to additional pages.
- Table headers repeat after every page break.
- Rows must not split across pages.
- Page number and total page count are automatic.
- Print backgrounds, charts, badges, and status colours are retained.
- Fonts and all assets are embedded; PDF creation must not depend on internet access.
- Filenames are filesystem-safe and include supplier and reporting period.

### 2.3 Excel reference inventory

The supplied workbook contains one unformatted raw-data sheet named `Sheet1`, 93 rows including the header, and 33 columns. It has no formulas, merged cells, freeze panes, filters, explicit column widths, or custom header styling.

Reference Excel columns, in order:

1. Area
2. Sub-Area
3. Origin Country
4. Origin Port
5. Supplier
6. Factory
7. Destination PO
8. Kimball
9. Colour Code
10. ProductSKULine
11. Description
12. Colour
13. Size
14. PO Qty
15. Priority
16. Current Handover Date
17. Pack Type
18. Carton Matrix Code
19. Carton Specification(s)
20. Units Per Carton
21. Outer Carton Type
22. Outer Carton Length (mm)
23. Outer Carton Width (mm)
24. Outer Carton Height (mm)
25. Packaging Supplier
26. Updated Date
27. Updated By
28. Pallet Plan(s)
29. Container Plan(s)
30. Approved Date
31. Approved By
32. Packaging Confirmation Status
33. Dialog(s)

The Matalan workbook will be more useful than this raw reference: it will retain all available Matalan source columns without loss and add designed comparison/summary sheets. Primark-only columns will not be fabricated.

## 3. Reporting subject and filter rules

### 3.1 Report subject

Each detailed report represents either one garment supplier or one factory. The supplier report matches the meaning of “Supplier” in the reference PDF. The factory report uses the same design and calculations with the hierarchy reversed, showing associated suppliers. Packaging suppliers remain a comparison dimension and an existing TPS page filter; they are not the report subject.

### 3.2 Period

The report uses the inclusive start/end dates selected on the TPS Data page.

- Density/TPS rows are included when `planned_ship_date` is inside the period.
- Tracker rows are included when `shipment_date` is inside the period.
- The PDF displays the exact period, not an invented month label when the range spans multiple months.
- A one-month range may display `September 2026`; a multi-month range displays `18 May 2026 – 03 May 2027`.

### 3.3 Packaging-supplier filter

The current packaging-supplier selection remains authoritative. PDF and Excel outputs must contain only the selected packaging suppliers.

### 3.4 Bulk report selection

Use one compact report row:

- Supplier/Factory report-type selector.
- A single Build reports action.
- Supplier builds every filtered supplier; Factory builds every filtered factory.
- One ZIP contains a `PDF/` folder and an `Excel/` folder, with one matching file per subject.
- No individual-subject selection or one-by-one download workflow is exposed.
- Progress remains visible throughout the bulk build and successful files are retained if one subject fails.
- Generation runs in one process-wide background worker and continues across page navigation.
- Supplier and Factory bulk jobs are mutually exclusive. Starting another job requires explicit confirmation; confirmation cancels the active job and queues the replacement.

### 3.5 Filename contract

- PDF: `Matalan_TPS_<Supplier>_<Start>_to_<End>.pdf`
- Excel: `Matalan_TPS_<Supplier>_<Start>_to_<End>.xlsx`
- ZIP: `Matalan_TPS_Supplier_Reports_<Start>_to_<End>.zip`

Unsafe filename characters must be replaced consistently. Duplicate normalized supplier names must receive a deterministic suffix rather than overwriting another report.

## 4. Calculation contract

All calculations must live in a reusable report-data/service module. Streamlit presentation code, PDF code, and Excel code must not each recalculate the same metric independently.

### 4.1 Name matching

Initial deterministic match key:

1. Convert null to empty.
2. For factory names, use the text before the first `|` as the visible base name.
3. Case-fold.
4. Remove punctuation and whitespace.
5. Do not use automatic fuzzy matching.

Names that still do not match remain visible in the unmatched-name report. A future manually reviewed alias table may be added separately; report generation must never silently guess a match.

### 4.2 Core metrics

For each supplier, factory, packaging supplier, and supplier/factory/packaging-supplier combination:

- **Total order** = sum of Density `number_cartons`.
- **Actual collected** = sum of Tracker `carton_qty`.
- **Variance** = `actual collected - total order`.
- **Remaining** = `max(total order - actual collected, 0)`.
- **Over collected** = `max(actual collected - total order, 0)`.
- **Collection rate** = `actual collected / total order × 100` when total order is greater than zero; otherwise blank/not applicable.
- **Average monthly need** = total Density order divided by the number of inclusive calendar months in the selected period.
- **Monthly order** = Density order grouped by `planned_ship_date` calendar month.
- **Monthly actual** = Tracker collection grouped by `shipment_date` calendar month.
- **Monthly variance** = monthly actual minus monthly order.

### 4.3 Status rules

| Condition | Status |
|---|---|
| Tracker quantity exists but no Density allocation exists | No allocation |
| Density allocation exists but no Tracker quantity exists | No collection |
| Actual collected is greater than total order | Over allocation |
| Both sources exist and actual collected is not greater than total order | Within allocation |

No tolerance, percentage band, or compliance threshold should be introduced unless it is approved as a separate business rule.

### 4.4 Counts

- Density row count is the number of included Density source rows.
- Tracker row count is the number of included Tracker source rows across `track_std` and `track_cus`.
- Factory count is the number of distinct normalized factories in either source.
- Packaging-supplier count is the number of distinct selected packaging suppliers represented in either source.
- Unmatched count is the number of distinct unmatched supplier/factory names, not the number of transaction rows.

### 4.5 Rounding and display

- Carton quantities: integer display with thousands separators.
- Percentages: one decimal place in the report; raw values retained in Excel.
- Money: two decimal places with currency explicitly identified where available.
- Dates: `05 Sep 2026` in PDF; true Excel dates with `dd mmm yyyy` formatting.
- Missing values: em dash in PDF and blank cells in Excel; never the literal strings `None`, `nan`, or `NaT`.

## 5. Available Matalan source fields

### 5.1 Density/TPS detail

The detailed Excel output must retain every available Density payload field. Current imports expose:

- SupplierCode
- Supplier
- Factory
- Planned Ship Date
- Due Date
- Supplier PO
- Child PO
- Line Code
- Category
- Description
- Season
- Initial/Repeat
- Product Template
- Department
- Colour
- Size
- PO Qty
- PO Pack Type
- Compliance Pack Type
- Pieces Per Outer
- Pieces Per Outer (supplier confirmation)
- Carton Type
- Outer Carton Type
- Outer Carton Length (mm)
- Outer Carton Width (mm)
- Outer Carton Height (mm)
- Outer Carton Gross Weight (kg)
- CBM per Carton
- Total CBM
- Outer Carton Price
- Outer Carton Currency
- Outer Carton Price inc VAT
- Packaging Supplier
- Workflow Status
- Packaging Confirmation Status
- Packaging Confirmation EV/Matalan Confirmation
- Packaging Confirmation Supplier Submission Date Stamp
- Event completed by
- Dialog
- Quarter
- Origin Country
- Origin Port
- Number of cartons
- Source file
- Imported
- Row ID

Any additional payload columns found in future Density imports must be appended to the Density Detail sheet instead of being discarded.

### 5.2 Tracker detail

The detailed Excel output must retain all Tracker fields:

- PO Received Date
- Shipment Date
- Matalan Product PO#
- Supplier Name
- Factory Name
- Packaging Supplier Name
- eBiz Customer Reference #
- eBiz Sales Order #
- Carton QTY
- Carton Style
- FLUTE
- Carton Selection
- Length (mm)
- Width (mm)
- Height (mm)
- L
- W
- Area (sqm)
- Carton's Unit Price
- Final Price
- Total Amount
- NOTE
- Carton Type (`STD` or `CUS`)
- Source file
- Imported timestamp where available
- Internal row ID for traceability where available

### 5.3 Reference-to-Matalan mapping

| Primark reference field | Matalan source/replacement |
|---|---|
| Origin | Density Origin Country; Tracker has no equivalent unless joined through an approved deterministic mapping |
| Factory | Density Factory / Tracker Factory Name |
| Destination PO | Density Child PO or Supplier PO; Tracker Matalan Product PO# |
| Kimball | No direct Matalan field; do not fabricate |
| Size | Density Size; no Tracker equivalent |
| PO Qty | Density PO Qty |
| Current Handover Date | Matalan uses Planned Ship Date / Shipment Date, labelled accurately |
| Units Per Carton | Density Pieces Per Outer; tracker has no direct equivalent |
| Outer Carton dimensions | Density outer-carton dimensions / Tracker length, width, height |
| Packaging Supplier | Available in both sources |
| Updated Date | Density supplier-submission/import timestamp; Tracker import timestamp only where available |
| Approved Date | No equivalent guaranteed; do not infer from submission/import date |
| Confirmation Status | Density Packaging Confirmation Status / Workflow Status |
| Compliance Status | Replaced by Matalan allocation status; Primark compliance logic is not reused |

Fields without a valid Matalan equivalent must be documented as unavailable. They must not be populated using unrelated columns merely to make the output look complete.

## 6. PDF specification

### 6.1 Rendering approach

Use the proven reference architecture:

1. Python report context/data service.
2. Jinja2 HTML template.
3. Embedded CSS, fonts, logos, and chart runtime.
4. Headless Chromium/Playwright PDF rendering with `prefer_css_page_size=True` and `print_background=True`.

This is preferred over extending the existing ReportLab report code because the requirement includes mixed page orientation, repeated browser-print headers, responsive table flow, embedded charts, and pixel-level CSS control.

Required dependency/deployment changes must be isolated and documented:

- Add pinned `jinja2` and `playwright` versions.
- Install the pinned Chromium build during local/deployment setup.
- Do not download assets or fonts while generating a report.
- Reuse one browser/page per worker and recycle it after a tested number of renders.
- Serialize or limit concurrent renders to prevent memory spikes.

### 6.2 Standalone report design tokens

The PDF has its own print stylesheet but uses the same brand character as the application:

- Deep navy: `#0A203B`
- Navy panel: `#0C2745`
- Crimson: `#BD1235`
- Crimson highlight: `#D52246`
- Warm canvas: `#F3F0E9`
- Ink: `#102238`
- Muted text: `#6F7881`
- Rule/border: `#D9D6CF`
- Positive/within status: accessible green used only for semantic status
- Warning/over status: crimson
- No-data/mismatch status: amber or neutral grey, with text labels so colour is never the only indicator
- Heading font: Manrope
- Body/table font: DM Sans

Embed local WOFF2 font files. Use the exact PACD and Matalan image assets already approved for the application (`logo_left.png`/PACD and `logo_right.png`/Matalan, sourced from `MatalanAllProject/assets/brand`).

### 6.3 Repeating header/footer

Every page must contain:

- PACD logo at the left.
- Matalan logo at the right.
- Generated date in the footer.
- `Page x of y` in the footer.
- A thin Matalan-theme rule.

Logos must retain aspect ratio, have fixed print dimensions, and never be stretched.

### 6.4 Page sequence

#### Page 1 — Supplier overview, A4 portrait

- Report title: `Matalan Carton Supply Report`.
- Subtitle: `TPS Allocation & Collection Comparison`.
- Exact selected period.
- Garment supplier name.
- Origin country/countries when available from Density.
- Overall status.
- Total order.
- Actual collected.
- Variance.
- Remaining or over-collected amount.
- Collection rate.
- Factory count.
- Packaging-supplier count.
- Density source-row count.
- Tracker source-row count.
- Monthly ordered-versus-collected chart.
- Monthly collection-rate chart.
- Packaging-supplier distribution chart.

Charts must render at high device-pixel ratio, contain values/tool-independent labels, use tabular numerals, and show explicit no-data states.

#### Page 2 — Operational comparison, A4 portrait

Section A: Associated factories

- Sequence number
- Factory
- Total order
- Actual collected
- Average monthly need
- Variance
- Collection rate
- Status

Section B: Packaging-supplier position

- Packaging supplier
- Total order
- Actual collected
- Remaining
- Over collected
- Variance
- Collection rate
- Status

Section C: Monthly requirements

- Month
- Total order/required cartons
- Actual collected
- Variance
- Collection rate

Tables repeat headers if content flows to another page. A section must not be squeezed below the minimum readable font size merely to remain on page 2.

#### Page 3 — Exceptions and methodology, A4 portrait

- Unmatched Density-only supplier/factory names.
- Unmatched Tracker-only supplier/factory names.
- Counts and carton quantities for each unmatched item.
- Calculation definitions from section 4.
- Data-period and filter statement.
- Source file names and latest import timestamps.
- Disclaimer that unmatched records are not automatically reconciled.
- Optional prepared-by/approved-by blocks only after Matalan supplies the correct names, roles, email addresses, and signatures.

Do not reuse the Primark compliance note, Primark contacts, Primark signature, or Primark organisation names.

#### Page 4 onward — Detail annexes, A4 landscape

Annex A: Density order details

- SL
- Planned Ship Date
- Supplier Code
- Supplier
- Factory
- Supplier PO
- Child PO
- Line Code
- Size
- PO Qty
- Pieces Per Outer
- Number of Cartons
- Carton Type
- Outer Carton Type
- Outer Carton dimensions (L × W × H mm)
- Origin Country
- Origin Port
- Packaging Supplier
- Workflow Status
- Packaging Confirmation Status
- Submission Date
- Source File

Annex B: Tracker collection details

- SL
- Shipment Date
- PO Received Date
- Matalan Product PO#
- Supplier Name
- Factory Name
- Packaging Supplier Name
- eBiz Customer Reference #
- eBiz Sales Order #
- Carton Type
- Carton QTY
- Carton Style
- Flute
- Carton Selection
- Dimensions (L × W × H mm)
- Area (sqm)
- Unit Price
- Final Price
- Total Amount
- Note
- Source File

Annex C: Unmatched-name detail

- Level (supplier/factory)
- Name
- Found in
- Cartons
- Normalized match key
- Source file(s)

Landscape tables must use fixed column widths, repeated headers, no split rows, text wrapping, status badges, and continuous sequence numbers across pages.

## 7. Excel specification

Create one workbook per garment supplier with these sheets, in order:

1. `Overview`
2. `Supplier Comparison`
3. `Factory Comparison`
4. `Packaging Suppliers`
5. `Monthly Requirements`
6. `Density Detail`
7. `Tracker Detail`
8. `Unmatched Names`
9. `Methodology`

### 7.1 Overview sheet

- PACD and Matalan logos.
- Supplier name and exact period.
- All page-1 KPI values.
- Monthly ordered-versus-collected chart.
- Status legend.
- Source row counts and generation timestamp.
- Links to each detail sheet.

### 7.2 Comparison sheets

Use the exact calculation contract and columns used by the on-screen TPS report. Add source counts and status. The workbook must not disagree with the page or PDF.

### 7.3 Detail sheets

- `Density Detail` retains every imported Density payload field listed in section 5.1 plus newly encountered payload keys.
- `Tracker Detail` retains every Tracker field listed in section 5.2.
- Do not truncate to 250 rows.
- Preserve numeric cells as numbers and dates as dates.
- Preserve leading zeros in identifier fields by storing them as text.

### 7.4 Workbook presentation

- Manrope/DM Sans may be requested by name, with Arial fallback; workbook usability must not depend on font installation.
- Navy header rows, crimson accent, warm neutral title blocks.
- Frozen panes below every table header.
- Auto-filter enabled for every data table.
- Excel table objects with stable, unique names.
- Sensible fixed/max column widths and wrapped headers.
- Alternating row fills only where they improve scanning.
- Conditional formatting for status and positive/negative variance.
- Number formats for integers, percentages, money, dates, and timestamps.
- Repeated print titles and fit-to-width print settings.
- Hidden gridlines on designed summary sheets; gridlines may remain on raw detail sheets.
- No merged cells inside filterable data regions.
- No external links, macros, volatile formulas, or internet-loaded images.

## 8. Proposed code structure

Keep report logic out of `pages/10_TPS_Data.py`.

```text
tps_reporting/
  __init__.py
  data.py                 # filtered source queries and immutable report dataset
  matching.py             # deterministic normalization and unmatched records
  metrics.py              # shared calculation contract
  context.py              # supplier report context
  excel.py                # complete workbook renderer
  pdf.py                  # Chromium lifecycle and PDF byte generation
  assets.py               # embedded logos/fonts/chart runtime
  templates/
    supplier_report.html.j2
  static/
    report.css
    fonts/
tests/
  test_tps_report_data.py
  test_tps_report_metrics.py
  test_tps_report_excel.py
  test_tps_report_pdf.py
  fixtures/
```

`pages/10_TPS_Data.py` should only:

1. Read the current UI filters.
2. Let the user select garment suppliers.
3. Request report bytes from the reporting module.
4. Show generation progress/errors.
5. Expose PDF, Excel, or ZIP downloads.

No report renderer should write permanent files during a normal interactive download. Use bytes or a validated temporary directory and clean it after generation.

## 9. Cache and performance

Cache key must include:

- Data revision.
- Supplier match key.
- Start date.
- End date.
- Sorted packaging-supplier keys.
- Output format.
- Report-template version.

Requirements:

- A data import invalidates generated reports through data revision.
- A template change invalidates old report bytes through report-template version.
- PDF and Excel cache entries are separate.
- Cache size is bounded.
- Multi-supplier ZIP generation reports progress and records per-supplier failures without discarding successful outputs.
- PDF generation concurrency is capped and the browser is always closed on error.

## 10. Error and empty-state handling

- No Density and no Tracker rows: do not generate; show a clear no-data message.
- Density only: generate report with `No collection` status and an empty Tracker annex.
- Tracker only: generate report with `No allocation` status and an empty Density annex.
- Zero total order: collection rate is not applicable, never divide by zero.
- Unmatched supplier name: do not silently include it under a different supplier.
- Extremely long supplier/factory names: wrap without overlapping logos, KPIs, or table cells.
- Unicode: preserve punctuation and non-Latin names in PDF and Excel.
- Rendering failure: show a concise user error and log the full technical exception.
- One failed supplier in a ZIP job: include a manifest describing the skipped supplier and error.

## 11. Implementation procedure

### Phase 0 — Freeze the baseline

1. Save the attached PDF and workbook as local test references outside production assets.
2. Record PDF page count, page sizes, text anchors, Excel sheet/column inventory, and sample metrics.
3. Capture current TPS page calculations for a fixed database revision.
4. Confirm that `core.py`, import routines, database schema, and non-TPS pages are unchanged before implementation starts.

Exit criterion: reproducible baseline evidence exists.

### Phase 1 — Extract the report data contract

1. Move TPS comparison queries/calculations from page-local code into `tps_reporting` without changing results.
2. Add supplier/factory/packaging-supplier grouping.
3. Add monthly order and monthly actual series.
4. Add full Density and Tracker detail retrieval.
5. Add unmatched-name records with traceability.
6. Compare the new service output against the current TPS page for the same filters.

Exit criterion: current screen totals remain identical.

### Phase 2 — Build metric and matching tests

1. Test inclusive-month calculation.
2. Test all four status outcomes.
3. Test zero allocation and zero actual.
4. Test normalized punctuation/case/pipe-suffix matching.
5. Test that fuzzy names remain unmatched.
6. Test supplier, factory, packaging supplier, and monthly totals reconcile to source totals.

Exit criterion: calculation contract is locked by tests.

### Phase 3 — Prepare standalone assets

1. Copy/reuse exact PACD and Matalan approved assets.
2. Vendor Manrope and DM Sans WOFF2 files.
3. Vendor the chosen chart runtime or render SVG charts directly.
4. Implement base64/data-URI embedding.
5. Verify report generation with network disabled.

Exit criterion: all PDF assets are local and deterministic.

### Phase 4 — Implement the PDF context/template

1. Build a serializable supplier report context.
2. Implement page 1 and verify fixed portrait layout.
3. Implement page 2 tables and overflow behaviour.
4. Implement page 3 exceptions/methodology.
5. Implement landscape Density, Tracker, and unmatched annexes.
6. Add repeated header/footer and automatic page numbering.
7. Escape all supplier/source text in HTML.

Exit criterion: representative short and long reports render without collision or clipping.

### Phase 5 — Implement Excel

1. Build workbook from the same report context.
2. Implement all nine sheets.
3. Preserve all source columns and data types.
4. Add tables, filters, panes, widths, number formats, conditional formatting, logos, and print settings.
5. Validate formulas/summary values against the PDF and TPS screen.

Exit criterion: workbook opens cleanly in Excel/LibreOffice and all totals reconcile.

### Phase 6 — Integrate TPS Data UI

1. Replace the current single comparison-workbook action with the detailed report action group.
2. Add the Supplier/Factory bulk report-type selector.
3. Generate all filtered subjects of the chosen type.
4. Produce one ZIP containing separate PDF and Excel folders, with progress.
5. Retain the normalized-name supplier/factory comparison: TPS allocation, Tracker collection and monthly requirement.
6. Keep generation errors inside the report panel; do not break the page.

Exit criterion: only TPS report-download behaviour changes.

### Phase 7 — Pixel and data validation

1. Render fixed fixture reports at the same browser/Chromium version.
2. Rasterize every PDF page at a fixed DPI.
3. Store approved golden images.
4. Compare page geometry, logo boxes, headers, footers, charts, tables, page breaks, and status colours.
5. Extract PDF text and verify required headings/values.
6. Inspect PDF page sizes and orientation sequence programmatically.
7. Open generated Excel and assert sheets, columns, styles, data types, filters, freeze panes, charts, and totals.
8. Compare every PDF/Excel summary metric to source queries.

Exit criterion: approved visual goldens and zero reconciliation differences.

### Phase 8 — Documentation and deployment

1. Update `requirements.txt`, setup/run documentation, and deployment image/scripts.
2. Document Chromium installation and cache directory.
3. Update the project changelog.
4. Record report-template version.
5. Run the full existing test suite plus new report tests.
6. Re-check Git diff to confirm no unrelated functionality changed.

Exit criterion: another developer can reproduce reports offline from a clean checkout.

## 12. Test matrix

Minimum fixture cases:

- One supplier, one factory, one packaging supplier.
- One supplier, several factories and packaging suppliers.
- One-month period.
- Multi-month period crossing a year boundary.
- Density only.
- Tracker only.
- Actual exactly equals order.
- Actual below order.
- Actual above order.
- Zero order.
- All names match.
- Density-only and Tracker-only unmatched names.
- Same normalized name with punctuation/case differences.
- Long supplier/factory/packaging-supplier names.
- Non-ASCII text.
- Missing dates/dimensions/prices.
- Hundreds/thousands of detail rows spanning many pages.
- Multiple suppliers in a ZIP with one simulated renderer failure.

## 13. Acceptance criteria

The feature is complete only when:

1. The PDF is Matalan/PACD branded and contains no Primark logo, colour system, contact, signature, ranking, compliance note, or organisation wording.
2. PACD/Matalan logos, typography, palette, spacing, and table language match the existing Matalan UI character.
3. Portrait and landscape page sizes are exact and page order is deterministic.
4. Header/footer and table headers repeat correctly.
5. No text, logo, chart, badge, or table cell overlaps or clips.
6. All report values reconcile exactly with the TPS comparison for the same filters.
7. Average monthly need uses the documented inclusive-calendar-month formula.
8. Every available Density and Tracker field is retained in Excel.
9. Missing Primark-only fields are not fabricated.
10. PDF and Excel use the same shared report context.
11. Searches/filters and existing TPS screen functionality remain unchanged.
12. No database schema/import/core business workflow changes are introduced unless separately approved.
13. Single and multi-supplier downloads work offline.
14. Generated output contains no external asset links or secrets.
15. Automated metric, workbook, PDF text, orientation, and visual-regression tests pass.
16. Git diff contains only approved TPS report, dependency, test, asset, and documentation changes.

## 14. Approval gates before implementation

The following items should be confirmed during implementation review; defaults are proposed so coding can proceed predictably:

| Decision | Proposed default |
|---|---|
| Report subject | Garment supplier |
| Period | Exact TPS page start/end date |
| Multiple suppliers | ZIP with one PDF and one Excel per supplier |
| PDF contacts/signature | Omit until approved Matalan details are supplied |
| Ranking | Omit; not relevant to allocation control |
| Compliance rate | Replace with collection rate and allocation status |
| Unmatched names | Include prominently; never fuzzy-match automatically |
| Excel raw detail | Preserve all Density and Tracker columns on separate sheets |
| PDF renderer | Jinja2 HTML/CSS + pinned Playwright Chromium |
| UI scope | TPS Data download panel only |

These gates prevent the visual reference from introducing unapproved Primark business rules into the Matalan tool.

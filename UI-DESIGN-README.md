# Matalan Carton Supply Report UI design specification

This is the canonical visual specification for `Matalan-Carton-Supply-Report-v2`.
It documents how to make this application feel like the same product as
`MatalanAllProject`. It is an implementation contract, not a proposal.

The reference implementation was audited from:

- `MatalanAllProject/src/styles.css`
- `MatalanAllProject/src/App.jsx`
- `MatalanAllProject/src/Admin.jsx`
- `MatalanAllProject/src/Registration.jsx`
- `MatalanAllProject/public/label-generator/css/style.css`
- `MatalanAllProject/assets/brand/`

When this document and an older target-project design note disagree, this
document wins. In particular, `docs/dashboard-design-system.md` describes the
current pre-alignment UI and is retained only as historical implementation
context.

## 1. Product character

The application is an operational industrial workspace, not a consumer SaaS
dashboard or marketing site. It should look precise, engineered and calm.

The shared visual signature is:

- warm off-white work surfaces;
- deep navy structural areas;
- restrained crimson for actions, focus and selection;
- square geometry, fine rules and strong alignment;
- subtle technical grid patterns rather than decorative imagery;
- Manrope for display typography and DM Sans for working UI;
- PAC-D and Matalan branding kept separate and correctly proportioned;
- minimal, functional motion.

Do not mix the new system with the target application's existing bright-blue,
rounded dashboard language. Avoid large corner radii, soft floating cards,
multi-colour KPI gradients, pill-shaped controls, excessive shadows and
decorative empty space.

## 2. Which reference surface to follow

`MatalanAllProject` contains three related surfaces. Use them deliberately:

| Reference surface | Use in this application |
| --- | --- |
| Admin portal | Primary reference for the persistent shell, navigation, page headings, filters, KPIs, tables, detail panels and reports |
| Operations portal | Reference for a future entry/home page, brand header and tool cards |
| Registration | Reference for forms, validation, focus treatment, steppers, notices and success dialogs |

The Carton Supply Report is an authenticated multi-page operations tool, so its
normal pages should feel like the **Admin portal**. Do not reproduce the
Registration page's 40/60 illustrated split on reporting pages.

## 3. Canonical design tokens

Use these values exactly before introducing any semantic status colours.

```css
:root {
  --matalan-navy: #0a203b;
  --matalan-navy-deep: #06182e;
  --matalan-navy-panel: #0c2745;
  --matalan-navy-highlight: #173c61;

  --matalan-crimson: #bd1235;
  --matalan-crimson-bright: #d52246;
  --matalan-crimson-hover: #9f0d2b;

  --matalan-canvas: #f3f0e9;
  --matalan-surface: rgba(255, 255, 255, .46);
  --matalan-surface-strong: #ffffff;
  --matalan-ink: #102238;
  --matalan-text: #334356;
  --matalan-muted: #6f7881;
  --matalan-line: #d9d6cf;
  --matalan-control-line: #cbc9c3;
  --matalan-cyan: #77cfe8;

  --matalan-focus-ring: 0 0 0 3px rgba(189, 18, 53, .10);
  --matalan-overlay: rgba(6, 24, 46, .70);
}
```

### Colour roles

| Role | Rule |
| --- | --- |
| Navy | Navigation, structural bands, titles, key values and secondary actions |
| Deep navy | Sidebar and technical/illustration panels |
| Crimson | Primary action, current selection, focus, short accent rules and important emphasis |
| Off-white | Global page canvas; use instead of cool grey or pure white |
| White/translucent white | Data and form surfaces on the off-white canvas |
| Cyan | Rare technical accent on dark navy only; never the primary action colour |
| Muted colours | Supporting copy and metadata, never essential information by colour alone |

Functional statuses may use muted green, amber and red, but labels or icons must
also state the status. The reference uses `#718e78` for a normal status dot and
`#c27a2b`/`#9c5d1c` for review states.

### Background patterns

Dark structural panels use a faint engineering grid:

```css
background:
  linear-gradient(rgba(255,255,255,.026) 1px, transparent 1px),
  linear-gradient(90deg, rgba(255,255,255,.026) 1px, transparent 1px),
  var(--matalan-navy-deep);
background-size: 38px 38px;
```

Illustration/feature panels may use the stronger 42px version with a radial
navy glow. Light work surfaces may use a nearly invisible 64px vertical grid.
Never place a visible grid behind dense tables or body text.

## 4. Typography

Load the same Google font families and weights as the reference:

```css
@import url('https://fonts.googleapis.com/css2?family=DM+Sans:wght@400;500;600;700&family=Manrope:wght@500;600;700;800&display=swap');
```

Use a local/self-hosted copy in production if remote font access is unreliable.
Fallbacks are `Arial, sans-serif`, but the intended design is not considered
visually complete until Manrope and DM Sans render.

| Role | Family | Typical specification |
| --- | --- | --- |
| Page title | Manrope | 800, `clamp(2.35rem, 4vw, 3.8rem)`, line-height 1, tracking `-.05em` |
| Section/panel title | Manrope | 700, `1.05rem` to `1.15rem`, line-height 1.2–1.25, tracking `-.02em` |
| KPI value | Manrope | 800, `2.05rem`, line-height 1, tracking `-.04em`, tabular numerals |
| Body and controls | DM Sans | 400–700, `0.82rem` to `1rem`, line-height 1.4–1.6 |
| Navigation | DM Sans | 700, `0.9rem` |
| Eyebrow/metadata | DM Sans | 700, `0.68rem` to `0.7rem`, tracking `.14em`, uppercase |
| Table header | DM Sans | 700, `0.66rem`, tracking `.12em`, uppercase |

Rules:

- Never horizontally stretch or compress text.
- Use tight negative tracking only on Manrope headings and large figures.
- Use positive tracking only on short uppercase metadata.
- Keep operational body text at least 13px; important body copy should be
  14–16px.
- Keep headings short. Do not shrink a heading merely to force one line.

## 5. Application shell

### Desktop

Use a two-column shell:

- sidebar: 238px wide, collapsible to 72px;
- workspace: all remaining width, minimum width zero;
- sidebar: sticky, full viewport height, deep navy engineering grid;
- top bar: sticky, 82px high, warm translucent off-white, 1px bottom rule;
- page content: `46px clamp(26px, 3.5vw, 58px) 64px`;
- Matalan wordmark: right side of the top bar, approximately 112px wide;
- PAC-D logo: sidebar brand, approximately 82px wide.

The Streamlit sidebar should be restyled to behave like this shell rather than
remaining a stock Streamlit surface. Navigation items are 50px high, square,
and use a 2px crimson left rule for the active page. Hover changes the dark
surface slightly and moves the item no more than 2px.

### Header branding

Keep the two brands separate. PAC-D owns the navigation/sidebar; Matalan appears
in the top bar. Do not join the logos into one image, distort their aspect ratio,
or recolour the supplied raster files.

Current target assets are:

- `assets/logo_left.png` — PAC-D logo used by Streamlit navigation;
- `assets/logo_right.png` — Matalan wordmark used in the top header;
- `assets/favicon.png` — browser/app icon.

The reference raster assets are not byte-identical to the target assets, so
compare them visually during implementation. If exact reference logo artwork is
approved for reuse, copy it as a new source-controlled asset rather than
silently replacing report-generation assets that may depend on the current
files.

### Page heading

Use an unboxed heading area:

- crimson uppercase eyebrow above the title;
- large navy Manrope page title;
- actions aligned to the lower right on desktop;
- 30px gap between title and actions;
- 38px from the heading to the KPI strip, or 30px to the main data area.

Remove the current compact two-line rounded-badge dashboard heading pattern.
Counts that need emphasis should sit in the KPI strip or a square metadata box.

### Tablet and mobile

| Breakpoint | Behaviour |
| --- | --- |
| `<= 1180px` | Move sticky detail panels below the primary table; allow paired detail columns |
| `<= 900px` | Hide desktop sidebar; show a sticky 48px horizontal navigation row under a 72–82px top bar |
| `<= 640px` | Use 20px page insets; stack heading actions; use two KPI columns; let wide tables scroll inside their panel |

Never hide operational data solely to fit a smaller viewport. Reflow filters,
put secondary panels below primary content and preserve internal table scroll.

## 6. Layout and spacing

The system uses deliberate spacing, not a universal card grid.

- Main desktop content inset: 26–58px responsive.
- Section separation: 30–38px.
- Related control gap: 10–18px.
- Panel padding: 18–24px.
- Form row gap: 18–22px.
- Standard control height: 52px.
- Compact toolbar/search height: 42–44px.
- Primary action height: 50–54px.
- Borders: 1px; major section top rules may be 3px.
- Corners: 0px by default.
- Circular shapes are reserved for status dots, the success check and truly
  circular icon actions.

Shadows are exceptional. Use them for overlays, dropdowns and genuinely raised
toolbars, not every card. Separation should normally come from rules, surface
contrast and spacing.

## 7. Components

### Buttons

Primary buttons use a solid `#bd1235` fill, white DM Sans 700 text and square
corners. Hover uses `#9f0d2b` and may rise 1–2px. Focus uses a visible crimson
ring with a 3px offset where space permits.

Secondary buttons use transparent/off-white backgrounds, navy text and a muted
grey border. On hover they may invert to navy with white text. Destructive
actions start as a white/transparent surface with crimson border and text; they
become crimson only on hover/focus or confirmation.

Do not use gradients for ordinary buttons. Do not make buttons pill-shaped.

### Form controls and filters

- 52px high for normal inputs/selects; compact search/filter controls may be
  42–44px.
- Square corners and `1px solid #cbc9c3` borders.
- Translucent white background on the off-white canvas.
- Labels above the control in DM Sans 700.
- Crimson border plus `0 0 0 3px rgba(189,18,53,.10)` on focus.
- Custom select arrow in crimson, inset 16px from the right.
- Placeholder/muted value colour near `#91969a`.
- Textareas start around 94px and resize vertically.

Multi-select values should be compact square/near-square tokens, not gradient
pills. Selected state is communicated with a navy or crimson rule/fill and a
clear remove affordance.

### KPI strip

KPIs are a ruled strip, not independent rounded cards:

- grid columns divide with 1px vertical rules;
- top and bottom 1px rules span the entire group;
- each cell is at least 100–116px high with 19–24px padding;
- label is uppercase tracked metadata;
- value is navy Manrope 800;
- the primary KPI receives a 3px crimson left rule;
- at 900px use three columns when six metrics are shown;
- at 640px use two columns.

Do not alternate decorative navy/crimson gradient cards. Colour-filled KPI
tiles should be reserved for a genuinely exceptional state.

### Panels

Data panels use `rgba(255,255,255,.46)` with a 1px warm-grey border and square
corners. A panel header is approximately 76px high, padded 22px horizontally,
with a bottom rule. Avoid nested cards when a simple heading and divider work.

### Tables and data editors

- Use a transparent/surface table inside one bordered panel.
- Table header: 44px high, faint navy tint, uppercase tracked labels.
- Rows: approximately 67px for rich rows; compact datasets may use 48–56px.
- Cell padding: 10–15px.
- Use horizontal row rules rather than boxing every cell.
- Hover: very faint navy tint.
- Selected row: faint crimson tint plus a 3px crimson inset left marker.
- Quantities and currency use tabular figures and consistent alignment.
- Keep a meaningful empty state inside the table panel.
- Wide tables scroll within their own container, never the entire page.

Streamlit dataframes/editors should have their default rounded outer frame and
cool-blue header colours overridden to match these rules.

### Detail panel

On wide layouts, use a 310px sticky detail panel beside the main table. Its
header is 50px high, content groups are separated by horizontal rules, and the
selected entity may use a 42px square navy monogram. Below 1180px the panel
moves under the table and can become a two-column detail layout.

### Search and toolbars

Search is a 290px by 44px square field with a crimson line icon. Focus changes
the border to crimson and adds the standard focus ring. Keep toolbar actions
compact and align them with the page heading or panel header; do not place them
in detached floating rounded capsules.

### Alerts and notices

Use an off-white/white surface with a 3px crimson left rule for important
instructions. Keep success, warning and error colours semantic and muted.
Alerts require a text label or icon in addition to colour.

### Dialogs and confirmations

Use the deep navy overlay at 70% opacity with a restrained blur. Dialogs are
square off-white panels with a 4px crimson top rule and strong navy headings.
Only the success mark is circular.

### Charts

Charts live on off-white/white square panels and use the brand palette in this
order: navy, crimson, muted cyan, then accessible neutral/status colours.

- Remove rounded chart cards and decorative gradients.
- Use warm-grey grid lines and muted DM Sans labels.
- Avoid more series colours than the data requires.
- Never rely only on colour; retain legends, direct labels or patterns.
- Keep number formatting consistent with the related table/KPI.

### Icons

Use simple outline icons with round line caps/joins and approximately 1.6–1.8px
stroke. Icons inherit the current text colour. Crimson identifies actions;
muted cyan is allowed only on deep navy technical surfaces. Avoid emoji and
mixed icon families.

## 8. Page mapping for this repository

| Target page | Reference pattern |
| --- | --- |
| Dashboard | Admin page heading + ruled KPI strip + square data panels and tables |
| Build reports | Registration form controls inside admin panels; compact actions in panel header |
| Cross reference | Admin search/filter row + KPI strip + selectable table + sticky detail panel where useful |
| Discrepancy report | Admin KPI strip for categories + table panel; crimson marker for current category |
| Rebate report | Admin filters + KPI strip + financial table with tabular figures |
| Tracker data | Admin master table + 310px detail/edit panel |
| eBiz data | Admin master table + detail/edit panel |
| TPS data | Admin KPI strip, restrained charts, tables and drill-down detail |
| Rates | Registration-style square fields in an admin data panel |
| Data import | Registration-style upload/forms; status feedback in ruled admin panels |

Business behaviour, data calculations, navigation names, editor keys, report
generation and database workflows must not change as part of visual alignment.

## 9. Motion

Motion is functional and restrained:

- page/section entrance: 300–380ms, low-distance fade/translate;
- hover movement: no more than 1–3px;
- form step transition: about 300ms;
- technical illustration float: slow, low amplitude and nonessential;
- never animate table values, core data or continuously animate dashboard UI.

Always include:

```css
@media (prefers-reduced-motion: reduce) {
  html { scroll-behavior: auto; }
  *, *::before, *::after {
    animation-duration: .01ms !important;
    transition-duration: .01ms !important;
  }
}
```

## 10. Accessibility

- Preserve semantic headings, labels, tables, navigation and dialog roles.
- Every interactive element needs a visible keyboard focus state.
- Maintain WCAG AA contrast for text and controls.
- Never encode selection, discrepancy or status with colour alone.
- Controls need persistent labels; placeholder text is not a label.
- Use 44px minimum touch targets where practical.
- Announce asynchronous report/import states and validation errors.
- Preserve logical focus order when the desktop sidebar becomes mobile tabs.
- Logos need meaningful alternative text; decorative illustrations use empty
  alternative text.

## 11. Streamlit implementation notes

The shared implementation belongs in `web_ui.py` and `.streamlit/config.toml`,
not as page-specific copies. Prefer semantic helper classes such as
`mc-page-heading`, `mc-kpi-strip`, `mc-data-panel` and `mc-filter-bar`, then map
Streamlit test IDs only where framework markup leaves no alternative.

Required foundation changes:

1. Replace Inter with Manrope headings and DM Sans body/control text.
2. Replace the cool canvas `#F5F7FA` with `#f3f0e9`.
3. Replace primary blue `#002B61`/sky `#00AEEF` with navy `#0a203b` and crimson
   `#bd1235` for structure/action.
4. Change shared radii from 8–14px to 0px; retain circles only for the documented
   exceptions.
5. Remove decorative KPI/button gradients and most card shadows.
6. Restyle Streamlit navigation as the deep navy grid sidebar and preserve the
   PAC-D/Matalan brand placement.
7. Centralize responsive rules so every page uses the same shell and insets.

Because Streamlit DOM test IDs can change across versions, verify selectors
after dependency upgrades. A selector that no longer matches must fail
gracefully without hiding content or breaking navigation.

## 12. Migration sequence

Implement the alignment in this order to avoid a half-themed result:

1. Fonts, tokens, canvas and focus states.
2. Desktop/mobile application shell and branding.
3. Page heading, filters, buttons and form controls.
4. KPI strip and common panel/table treatment.
5. Data editors, uploads, dialogs, alerts and progress feedback.
6. Charts and page-specific exceptions.
7. Responsive, keyboard, reduced-motion and contrast review.

Do not restyle one page with a separate token set. Temporary compatibility CSS
should still resolve to the canonical tokens above.

## 13. Visual acceptance checklist

A page is aligned only when all of the following are true:

- [ ] Manrope headings and DM Sans operational text render.
- [ ] The global canvas is warm off-white, not cool blue-grey.
- [ ] Desktop navigation is deep navy with a subtle grid and crimson active rule.
- [ ] PAC-D is in navigation and Matalan is in the top bar without distortion.
- [ ] Headings, controls, panels, buttons and tables use square geometry.
- [ ] Crimson is the primary action/focus/selection colour; cyan is only a rare
      technical accent.
- [ ] KPI groups read as one ruled strip rather than floating gradient cards.
- [ ] Data panels are separated mostly by fine rules and surface contrast, not
      large shadows.
- [ ] Selected table rows have both a crimson marker and a surface change.
- [ ] Desktop, 900px and 640px layouts preserve every important workflow.
- [ ] Keyboard focus, contrast, labels and reduced-motion behaviour are verified.
- [ ] No business logic or report output changed during the visual work.

For final review, compare the running report beside the
`MatalanAllProject` Admin portal at the same viewport widths. The goal is not
pixel identity between React and Streamlit markup; the goal is immediate visual
identity through the same typography, palette, geometry, rhythm, brand placement
and interaction character.

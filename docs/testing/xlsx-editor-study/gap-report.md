# XLSX editor chrome — subject gap report (issue #269)

Subject: `XlsxToolbar variant="editor"` + `XlsxEditorRibbon` + `XlsxFormulaBar
variant="editor"` as composed by `XlsxViewer chromeVariant="editor"`
(`packages/vue-xlsx/src/components/XlsxViewer.vue:21-56`).

Reference: upstream `EditorToolbar` in
`tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx:1802-2456`.

The study stage is a fixed 1200 px chrome width at 1440 and the natural 390 px
width at mobile. The demo route uses 1406 px at 1440 (`.page` max-width 1440 +
17 px padding); both widths wrap at the same cluster boundary (format row ends
after the border control), so the findings are width-independent. Pixel sizes
below are CSS px (image px ÷ 2 at DPR 2).

## 1. Chrome sizes

| Viewport | Reference | Subject | Delta |
|---|---:|---:|---:|
| 1440×900 light | 1200×168 | 1200×171 | +3 height |
| 1440×900 dark | 1200×168 | 1200×171 | +3 |
| 390×844 light | 342×334 | 342×337 | +3 |
| 390×844 dark | 342×334 | 342×337 | +3 |
| 390×844 touch light | 342×334 | 342×350 | +16 |
| 390×844 touch dark | 342×334 | 342×350 | +16 |

The app bar (44) and format row (83 at 1200; 249 at 390) match exactly. Every
closed-chrome delta is the formula row, except the touch case where the
subject's visual 44 px controls add 16 px.

## 2. Findings

### F1. Formula row is 44 px, reference 41 px

- Reference: `border-t bg-background px-2 py-1` around one 32 px group
  (`xlsx-editor.tsx:2410-2453`): 1 + 4 + 4 + 32 = **41**.
- Subject: `XlsxFormulaBar` editor bar style adds **both** top and bottom
  borders plus 4/4 padding around a 32 px group
  (`packages/vue-xlsx/src/components/XlsxFormulaBar.vue:318-339`), and the
  rendered row is **44** (`.xlsx-formula-bar` measured in
  `capture-log.json`).
- The extra 3 px pushes the grid down by 3 px at every viewport. The old
  route geometry assertion only checked that fields stay **inside** the
  formula row (`verify-xlsx-chrome-interaction.py:369-376`); it never compared
  the row's own height to the reference.

Capture: [reference](captures/reference/1440x900/light/default.png) vs
[subject](captures/subject/1440x900/light/default.png).

### F2. App-bar overflow is a different menu

- Reference `EditorFileActionsMenu` has exactly **Download** and **Upload**
  (`xlsx-editor.tsx:1261-1318`); the popup is 184 px tall at 1440 and 350 px
  at 390.
- Subject `XlsxToolbar` puts a large host command catalog in the same menu:
  File label, Download, Export XLSX, Upload, Search workbook, Page setup,
  Name manager, Number format, Cut/Copy/Paste/Paste special, row/column
  structure, Chart/Comment/Hyperlink/Table/conditional/validation/freeze,
  print preview/page breaks
  (`XlsxToolbar.vue:429-538`, editor branch at 481-520).
- Measured popup: **884 px** at 1440 (reference 184), and 828 px at 390
  (reference 350). It extends past the viewport and is not portalled (the
  custom `v-show` panel at `XlsxToolbar.vue:142-176`).
- This is a deliberate host extension, not a regression: the commands are
  useful and their test ids are pinned. But it is **not** reference chrome and
  cannot be accepted as "the upstream app-bar menu". The old route audit's
  claim that the app-bar menu is covered did not compare its contents.

Capture: [reference](captures/reference/1440x900/light/appbar-menu.png) vs
[subject](captures/subject/1440x900/light/appbar-menu.png).

### F3. Menu rows are 36 px, reference 28 px

Every subject dropdown menu row (merge, border, alignment, app-bar) measures
**36 px** at 1440; reference rows measure **28 px**. The reference row class is
`min-h-8 ... sm:min-h-7` with 4 px block padding
(`registry/new-york-v4/ui/dropdown-menu.tsx:117-133`). The subject's
`.office-menu__item` declares the same intent
(`packages/vue-ui/src/styles/ui.css:940-955`) but the rendered content box is
taller; this is the same density family as the pre-#267 Select item issue.
Consequence: every menu is 4 rows × 8 px taller, and the border menu no longer
fits the same viewport slot.

### F4. Merge menu loses icons, casing, and the separator rhythm

Reference items (`xlsx-editor.tsx:984-1028`):

| Item | Icon | Label |
|---|---|---|
| 1 | TableCellsMerge | Merge & Center |
| 2 | TableRowsSplit | Merge Across |
| 3 | Grid3x3 | Merge Cells |
| — | — | separator |
| 4 | Grid2x2X | Unmerge Cells |

Subject (`XlsxEditorRibbon.vue:727-763`) passes only `label`/`onSelect`:

- no icons (OfficeMenuItems supports `icon`, `OfficeMenuItems.ts:127-130`);
- `Merge across`, `Merge cells`, `Unmerge` — sentence case and shorter copy;
- one separator before Unmerge, same as reference, but the 36 px rows make the
  menu 300 px vs 268.

Capture: [reference](captures/reference/1440x900/light/merge-menu-open.png) vs
[subject](captures/subject/1440x900/light/merge-menu-open.png).

### F5. Border menu loses per-item icons and the colour picker

Reference (`xlsx-editor.tsx:1097-1205`) renders seven icon rows (bottom, left,
top, right, all, outside, none), a separator, then a **Border color** submenu
whose panel is the upstream `ColorPickerPanel`.

Subject (`XlsxEditorRibbon.vue:685-725`) passes text-only items and a submenu
of five hex presets (`#111827`, `#000000`, `#DC2626`, `#2563EB`, `#16A34A`)
with a flat swatch row, not a colour panel. Menu height is 390 px vs 352.

### F6. Alignment menu loses icons

Reference items use `TextWrapGlyph` for all three rows
(`xlsx-editor.tsx:1238-1255`); subject `alignmentMenuItems` is text-only
(`XlsxEditorRibbon.vue:676-680`). Height 218 vs 194.

### F7. Font-size popup labels omit ` pt`

Reference renders `{size} pt` (`xlsx-editor.tsx:1948-1950`), e.g. `8 pt`,
`11 pt`. Subject maps the size to `String(value)` (`XlsxEditorRibbon.vue:403`),
so the popup shows `8`, `11`, etc. The popup dimensions are otherwise the same
(502 px at 1440); the changed-pixel ratio is 4.02 % because every row's text is
short by three characters.

Capture: [reference](captures/reference/1440x900/light/font-size-open.png) vs
[subject](captures/subject/1440x900/light/font-size-open.png).

### F8. Number-format popup loses the leading icons

Reference options carry Nº/currency/percent/calendar icons
(`xlsx-editor.tsx:341-376, 1076-1083`). Subject options are text-only
(`XlsxEditorRibbon.vue:498-504`); the trigger has the correct prefix icon, but
the menu rows do not. Same 250 px popup height, 4.32 % changed pixels.

Capture: [reference](captures/reference/1440x900/light/number-format-open.png)
vs [subject](captures/subject/1440x900/light/number-format-open.png).

### F9. Sheet popup is 37 px taller than the reference

Both sides show the same three sheets (`Assumptions`, `P&L`, `Notes`) with
28 px rows and one check. The subject popup measures **231 px**, reference
**194 px** at 1440. This is not row density; the extra height comes from the
Select content/viewport box. It should be resolved with the Select popup
sizing, not by adding sheet-specific padding.

Capture: [reference](captures/reference/1440x900/light/sheet-select-open.png)
vs [subject](captures/subject/1440x900/light/sheet-select-open.png).

### F10. Touch grows the visual chrome; upstream keeps it

- Reference at 390 touch: icon buttons remain 32 px visual, app bar 44,
  chrome 334. The 44 px target is an invisible `pointer-coarse:after` overlay
  (`button.tsx:13`, `toggle.tsx:22`).
- Subject: `.xlsx-toolbar__icon-button` gets `min-height/min-width: 44px`
  (`XlsxToolbar.vue:909-913`) and the zoom native select 44 px
  (`XlsxZoomCluster.vue:217-225`), so the format row grows by 16 px (chrome
  350 vs 334). The zoom cluster wraps differently at 390 touch.
- This is a visual density change, not just a hit-target change.

### F11. Colour and zoom open states are not comparable

- Reference text/fill colour opens a custom `ColorPicker` popover: a 212 px
  saturation/value plane, two vertical sliders, OKLCH/HSL/RGB channel groups, a
  hex field and a format select (`color-picker.tsx:883-1069`).
- Subject uses native `<input type="color">` (`XlsxEditorRibbon.vue:75-96`);
  Chromium opens an OS-level picker that is outside the page and cannot be
  captured.
- Reference zoom is a Base UI Select with a 7-option popup
  (`xlsx-editor.tsx:2361-2388`); subject covers an 84 px painted trigger with a
  native `<select>` (`XlsxZoomCluster.vue:1-56`), whose popup is also outside
  the page.

Both are marked **N/A / unknown** in this slice; they need a deliberate
decision (native control vs custom popover), not a pixel patch.

### F12. Closed-chrome residual is small but not zero

At 1440 the closed chrome differs by formula height (F1), menu-independent
icon antialiasing and the 3 px shift. The old route audit already saw this as
"format row 3.47 %, formula row 4.39 %" residual but treated it as glyph
antialiasing (`docs/design/xlsx-route-parity-242.md:158-160`). The state model
localizes it: F1 explains the 3 px formula band; F3/F4/F6/F7/F8 explain the
menu rows; the resting hierarchy and cluster order are correct.

## 3. What the old route-first audits missed

### L1 `xlsx-ribbon`

`tools/parity-fixtures/manifest.json` declares 4 states (`default`, `hover`,
`focus`, `disabled`) for a single **closed** format row. Its notes explicitly
exclude "select/dropdown popovers, the cell grid, pivot controls, the sheet
selector, the zoom cluster and the formula row". The reference is the static
`vendor/extend/xlsx-ribbon.tsx`, not `EditorToolbar`.

The L1 baseline even shows the correct `11 pt` (see
`tests/visual/extend/xlsx-ribbon/default/light-1440x900.png`), so it could not
catch the production ribbon's missing ` pt`. It also cannot catch F2-F10.

### L2 `/xlsx-editor`

`tools/parity-fixtures/routes.json` defines **no state list** for the route.
`docs/assets/visual-audit/242/xlsx/report.json` contains exactly six default
full-page captures (viewer/editor × 1440 light/dark + 390 light). The gate has
`fullPagePixels: false`, `chromePixels: false`, `geometry: false`; only
`consoleErrors` blocks.

`scripts/ci/verify-xlsx-chrome-interaction.py` drives the viewer toolbar,
context-menu keyboard, the number-format dialog and grid/formula geometry. It
opens the editor app-bar menu only to reach the number-format dialog; it never
opens font family/size, number format, sheet, merge, border, alignment or
colour popups. It asserts formula fields stay **inside** their row, not that
the row is 41 px (F1).

`docs/design/xlsx-route-parity-242.md:68-75` claims app bar/menu and
border/alignment/merge/number-format/sheet menus are covered, but the committed
evidence contains only the six default captures and the dialog/context-menu
artifacts. The claim is not backed by state screenshots.

### What the method adds

- 15 reference states (13 subject, 3 spec) × light/dark × 1440/390/touch =
  186 captures, including every popup and active-toggle state.
- A runtime log with control boxes, row heights, popup boxes, active toggles
  and menu-item text/height/icon counts.
- A 1200-wide chrome spec that matches the reference at 1.42 % changed pixels,
  proving the resting model is correct before any implementation.
- Localized causes for the old full-page residual bands.

## 4. Recommendation (study only)

Do not change product code in this task. If implementation is scheduled, the
order that follows from the state model is:

1. formula row height (F1) — 3 px affects every screenshot;
2. menu item density (F3) — shared by all menus;
3. menu content: merge copy/icons (F4), border icons/colour (F5), alignment
   icons (F6), font-size ` pt` (F7), number-format icons (F8);
4. sheet popup box (F9) and touch visual boxes (F10);
5. decide native vs custom colour/zoom popups (F11);
6. app-bar menu scope (F2): keep host commands as an explicit product
   extension, or move them out of the reference-shaped menu.

Each item has a reference capture and a spec row; no prose-only patch is
needed.

## 5. Unknowns

- Colour picker and zoom popup visuals (native controls on the subject).
- Read-only/disabled chrome: the reference editor is editable; no read-only
  visual was captured.
- Empty/loading/error chrome states: reference shows an upload/loading card,
  subject host shows its own states; outside the chrome slice.
- Popover placement when the trigger is near the viewport edge; only the
  default layout was captured.
- Keyboard menu navigation: behavior is covered by component tests, but no
  visual state capture per key.
- Actual touch pointer events: `hasTouch` CSS applies, but Playwright clicks
  still use mouse pointer events.
- Independent second reader: not performed.

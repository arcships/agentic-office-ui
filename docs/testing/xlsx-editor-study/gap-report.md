# XLSX editor chrome — subject gap report (issue #269)

Subject: `XlsxToolbar variant="editor"` + `XlsxEditorRibbon` + `XlsxFormulaBar
variant="editor"` as composed by `XlsxViewer chromeVariant="editor"`
(`packages/vue-xlsx/src/components/XlsxViewer.vue:21-56`).

Reference: upstream `EditorToolbar` in
`tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx:1802-2456`,
mounted in the full `XlsxEditorPreview`.

The study stage is a fixed 1200 px chrome width at 1440 and the natural 390 px
width at mobile. The demo route is 1406 px at 1440 (`.page` max-width 1440 +
17 px padding); **no 1406 capture was taken**, so this report does not assert
the wrap at the product width. Pixel sizes below are CSS px (image px ÷ 2 at
DPR 2).

## 0. Measurement correction

The first version of this report used the **capture clip height** as the popup
height. The clip includes the whole chrome above the popup and is clamped to the
viewport; it is not a popup measurement.

Every claim below uses `geometry.popups[].rect` / `metrics.popup` from
`captures/capture-log.json`, measured with `getBoundingClientRect()`.

| Claim | Old (clip) | Correct (measured popup) |
|---|---|---|
| app-bar menu | 884 vs 184 | **208×836 vs 160×66** |
| sheet popup | 231 vs 194 | **150×94 at y=145 vs 180×94 at y=108** |

The old numbers are still visible in `clip.height`; they are not used again.

## 1. Chrome sizes

| Viewport | App bar | Format row | Formula row | Stage |
|---|---:|---:|---:|---:|
| 1440 reference | 44 | 83 | 41 | 168 |
| 1440 subject | 44 | 83 | 44 | 171 |
| 390 reference | 44 | 249 | 41 | 334 |
| 390 subject | 44 | 249 | 44 | 337 |
| 390 touch reference | 44 | 249 | 41 | 334 |
| 390 touch subject | 45 | 261 | 44 | 350 |

The format rows are identical at every viewport. The closed-chrome delta is
only the 3 px formula row (F1). Touch adds 16 px to the subject (F10).

## 2. Findings

### F0. Format row is identical (83 / 249 / 261)

`getBoundingClientRect()` measures the same format row on both sides: 83 px at
1440, 249 px at 390 and 261 px at touch 390. Earlier computed-height values are
withdrawn; the rect values are authoritative. The format rows are identical;
the formula row is the only +3 (F1).

Capture: [reference](captures/reference/1440x900/light/default.png) vs
[subject](captures/subject/1440x900/light/default.png).

### F1. Formula row is 44 px; cause is the group box model plus a second rule

Measured parts:

| Part | Reference | Subject |
|---|---:|---:|
| row border-top | 1 | 1 |
| row border-bottom | 0 | 1 |
| row padding block | 4 + 4 | 4 + 4 |
| group rect | **32** | **34** |
| group `height` declaration | 32 | 32 |
| group `box-sizing` | border-box | **content-box** |
| group border | — (fields own 1 px borders) | 1 + 1 |
| **row rect** | **41** | **44** |

- Reference: `border-t bg-background px-2 py-1` around one 32 px group
  (`xlsx-editor.tsx:2410-2453`) = 1 + 8 + 32 = **41**.
- Subject `barStyle` adds **top and bottom** rules
  (`XlsxFormulaBar.vue:318-339`). The group declares `block-size: 2rem` but is
  content-box and has its own 1 px border
  (`XlsxFormulaBar.vue:547-562`), so its border box is **34**.
- Arithmetic: **1 + 8 + 34 + 1 = 44**. Keeping only the top rule would give
  **43**; making the group border-box would give **42**; the reference's
  **41** is 1 + 8 + 32 because its group has no border (the input cells carry
  the visible rules).

The code comment itself says "row itself is 41px" while the style produces 44;
that is the concrete divergence.

Capture: [reference](captures/reference/1440x900/light/default.png) vs
[subject](captures/subject/1440x900/light/default.png).

### F2. App-bar overflow is a 26-row command catalog, not the 2-row reference menu

Measured popup boxes:

| Side | Rows | Popup | max-height | 390 popup |
|---|---:|---|---:|---|
| reference | **2** | **160×66** | none | 160×74 |
| subject | **26** | **208×836** | **836 px** (`calc(100dvh - 64px)`) | 208×780 |

- Reference `EditorFileActionsMenu` has Download + Upload only
  (`xlsx-editor.tsx:1261-1318`).
- Subject `XlsxToolbar` carries File label plus Download, Export XLSX, Upload,
  Search workbook, Page setup, Name manager, Number format, clipboard, row and
  column structure, Chart/Comment/Hyperlink/Table/formatting/freeze, print
  preview and page breaks (`XlsxToolbar.vue:429-538, 481-520`).
- The menu is a custom `v-show` panel with `max-block-size: calc(100dvh - 64px)`
  and `overflow-y: auto` (`XlsxToolbar.vue:812-827`), not a portalled reference
  popup. Its 26 rows × 36 px exceed the cap, so it scrolls at 836 px.
- This is a deliberate host capability, not a pixel bug; it is also not the
  reference chrome. The old audit's app-bar screenshot did not compare rows.

Capture: [reference](captures/reference/1440x900/light/appbar-menu.png) vs
[subject](captures/subject/1440x900/light/appbar-menu.png).

### F3. Menu rows are 36 px, reference 28 px

Every measured subject menu row — app-bar, merge, border, alignment — is
**36 px**. Reference rows are **28 px**
(`registry/new-york-v4/ui/dropdown-menu.tsx:117-133`). Subject CSS declares the
same intent (`ui.css:940-955`), but the rendered content box is taller; the
app-bar's custom rows (`XlsxToolbar.vue:855-869`) measure the same 36 px.

Measured menu boxes at 1440:

| Menu | Reference | Subject |
|---|---|---|
| merge | 224×131 | 125×163 |
| border | 192×252 | 126×290 |
| alignment | 192×94 | 108×118 |

Subject dropdowns also cap at 288 px (`max-height: 288px` from the shared popup
CSS); reference menus have no max-height in these states.

### F4. Merge menu loses icons, casing, and the reference copy

Reference (`xlsx-editor.tsx:984-1028`) has four icon rows:

| Item | Icon | Label |
|---|---|---|
| 1 | TableCellsMerge | Merge & Center |
| 2 | TableRowsSplit | Merge Across |
| 3 | Grid3x3 | Merge Cells |
| 4 | Grid2x2X | Unmerge Cells |

Subject (`XlsxEditorRibbon.vue:727-763`) passes only label/onSelect:

- no icons, although `OfficeMenuItems` supports `entry.icon`
  (`OfficeMenuItems.ts:127-130`);
- `Merge across`, `Merge cells`, `Unmerge` — sentence case and shorter copy
  from the shared catalog (`office-interaction/src/i18n.ts:2727-2731`);
- 4 rows × 36 px make the popup 163 px vs 131.

Capture: [reference](captures/reference/1440x900/light/merge-menu-open.png) vs
[subject](captures/subject/1440x900/light/merge-menu-open.png).

### F5. Border menu loses per-item icons; colour submenu is a flat hex list

Reference (`xlsx-editor.tsx:1097-1205`): seven icon rows + separator + a
**Border color** submenu whose panel is the upstream `ColorPickerPanel`
(558×246 at 1440, colour plane + sliders + channel fields). Subject
(`XlsxEditorRibbon.vue:685-725`):

- text-only rows (no icons);
- `Outside borders` vs reference `Outside border`;
- submenu is a 85×190 list of five hex presets
  (`#111827`, `#000000`, `#DC2626`, `#2563EB`, `#16A34A`), not a colour panel.

Parent menu is 126×290 vs 192×252; the submenu opens at 1163.5,361 vs the
reference panel at 478,327.

### F6. Alignment menu loses icons

Reference rows use `TextWrapGlyph` (`xlsx-editor.tsx:1238-1255`); subject
`alignmentMenuItems` is text-only (`XlsxEditorRibbon.vue:676-680`). Popup
192×94 vs 108×118.

### F7. Font-size popup labels omit ` pt`

Reference renders `{size} pt` (`xlsx-editor.tsx:1948-1950`), popup 93×402 with
14 rows. Subject maps the size to `String(value)` (`XlsxEditorRibbon.vue:403`),
popup 78×402; every row is three characters short (`8` vs `8 pt`). Changed
pixels 4.02 %; row heights and count match.

Capture: [reference](captures/reference/1440x900/light/font-size-open.png) vs
[subject](captures/subject/1440x900/light/font-size-open.png).

### F8. Number-format popup loses the leading icons

Reference options carry Nº/currency/percent/calendar icons
(`xlsx-editor.tsx:341-376, 1076-1083`); popup 140×150, every row has an icon.
Subject options are text-only (`XlsxEditorRibbon.vue:498-504`); popup 132×150,
only the checked row has the indicator icon. Trigger prefix icon is present.
Changed pixels 4.36 %.

### F9. Sheet popup has the same size and rows, but a different placement

Both sides show three sheets, three 28 px rows, one check, popup height **94**
at 1440. The trigger is identical: **150×28 at (369,113)**.

| | Reference | Subject |
|---|---|---|
| popup at 1440 | **180×94 at (342,108)** | **150×94 at (369,145)** |
| popup at 390 | 180×106 at (174,231) | 150×106 at (201,272) |
| vertical relation | selected row aligned with trigger | opens **below** trigger |

The reference Select defaults to `alignItemWithTrigger = true`
(`registry/new-york-v4/ui/select.tsx:123-149`; Base UI
`SelectPositioner.js:47`), so the popup overlaps the trigger line and the
selected row sits where the trigger is. The subject `OfficeSelect` sets
`side="bottom"` with `sideOffset=4` and does not align an item to the trigger
(`OfficeSelect.vue:68-71, 373-381`), yielding y=145 = 113 + 28 + 4. The
reference popup is 30 px wider than the trigger; the subject popup is exactly
the 150 px trigger width.

This is a **placement/width** gap, not a size gap. The old 231 vs 194 claim was
the capture clip.

Capture: [reference](captures/reference/1440x900/light/sheet-select-open.png)
vs [subject](captures/subject/1440x900/light/sheet-select-open.png).

### F10. Touch grows the visual chrome; reference keeps 28/32 px boxes

- Reference icon buttons/selects are **28 px desktop, 32 px narrow**, and do
  **not** grow under `pointer: coarse`; the 44 px target is an invisible
  `::after` (`button.tsx:13`, `toggle.tsx:22`). Reference rows are 44/249/41 on
  both 390 mouse and 390 touch.
- Subject is 28/32 in the same closed states, but under coarse pointer its
  icon buttons get `min-height/min-width: 44px` (`XlsxToolbar.vue:909-913`) and
  the zoom select 44 px (`XlsxZoomCluster.vue:217-225`).
- Chrome growth breakdown at 390: **44/249/44 → 45/261/44**
  (app bar +1, format row +12, formula +0 = **+13**). Against the reference
  44/249/41, total delta is **+16** = formula +3 (F1) + touch +13.

Capture: [reference](captures/reference/390x844-touch/light/default.png) vs
[subject](captures/subject/390x844-touch/light/default.png).

### F11. Colour open states are reference-only

Reference text/fill colour opens the upstream `ColorPicker` popover:
**554×242** at (509,112) for text and (15,112) for fill; it contains the
saturation/value plane, two sliders, OKLCH/HSL/RGB channel groups, a hex field
and a format select (`color-picker.tsx:883-1069`). Subject uses a native
`<input type="color">` (`XlsxEditorRibbon.vue:75-96`); Chromium's OS picker is
outside the page and cannot be captured. Subject captures are marked N/A; the
reference captures exist and are part of the state table.

### F12. Number-format custom row is missing

The study workbook `tools/extend-reference/public/fixtures/xlsx-editor-study.xlsx`
gives B2 the custom format `0.0000`. Reference:

- trigger value `0.0000`;
- popup **140×178, 6 rows**, last row `0.0000` checked.

Subject:

- trigger value **`Number`** (classification collapses the custom format to
  the nearest preset);
- popup **132×150, 5 rows**; no custom row.

Reference has an explicit `!hasMatchingOption` row
(`xlsx-editor.tsx:1084-1091`); subject `numberFormatOptions` is the fixed
five-entry list (`XlsxEditorRibbon.vue:498-504`) and has no equivalent branch.

Capture: [reference](captures/reference/1440x900/light/number-format-custom-open.png)
vs [subject](captures/subject/1440x900/light/number-format-custom-open.png).

### F13. Name box is read-only on the reference, editable on the subject

| | Reference | Subject |
|---|---|---|
| `readOnly` | **true** | **false** |
| `role` | none (plain input) | `combobox` |
| `aria-autocomplete` | none | `list` |
| behaviour | displays active cell | editable name/range entry with defined-name list |

Reference: `readOnly` Input at `xlsx-editor.tsx:2412-2425`. Subject:
`XlsxFormulaBar.vue:11-50, 246-270`. The closed visual is the same; the
interaction contract differs.

Capture: [reference](captures/reference/1440x900/light/name-box-focus.png) vs
[subject](captures/subject/1440x900/light/name-box-focus.png).

### F14. Escape cancels only on the subject

After typing `=SUM(B2:B3)` and pressing Escape:

| | Value after Escape |
|---|---|
| reference | **`=SUM(B2:B3)`** (draft stays) |
| subject | **`Starting Customers`** (draft cancelled) |

Reference `EditorToolbar` handles only Enter in the formula input
(`xlsx-editor.tsx:2436-2449`). Subject handles Escape by restoring the initial
value and blurring (`XlsxFormulaBar.vue:467-477, 499-502`). Both captures are in
`formula-escape.png`.

### F15. No-selection and empty-cell states now covered

- **No selection:** both sides show an empty name box and a disabled formula
  input with the placeholder; style controls are disabled (reference 17
  disabled controls, subject 18). Row geometry matches except F1. The name
  box difference remains F13.
- **Empty cell:** both sides show `E5` and the placeholder
  "Select a cell, then enter a value or formula". Reference has 3 disabled
  controls (undo/redo + one style control), subject 1 (new-sheet/read-only
  cluster semantics differ); this is a disabled-state detail, not a formula-row
  geometry issue.
- **Read-only:** subject-only capture; reference editor has no reachable
  read-only state in this harness. The subject disables 27 controls and the
  formula input. Reference read-only remains unknown.

Captures: `no-selection.png`, `empty-cell.png`, `read-only.png`.

### F16. ToggleGroup pressed withdrawn; Button pressed states captured

The first version claimed `bold-active` and `center-active`. Those were hover,
not pressed: the reference `EditorToolbar` passes `value` to `ToggleGroup` but
its `ToggleGroupItem`s do not receive a `pressed` prop
(`xlsx-editor.tsx:1957-2023`), and the vendored ToggleGroup is a static adapter
that ignores the group value (`upstream/components/ui/toggle.tsx:7-15`).
Clicking Bold cannot set `data-pressed`; `capture-log` `activeToggles` was empty
for both old captures. Those two states and their spec claims are removed.

Other pressed surfaces are reachable and now captured:

- **Merge & Center**, with the fixture's A1:B1 merged region and A1 selected.
  Reference `activeToggles` is `["Merge & Center", "Merge cells options"]`;
  subject is `["Merge & Center"]` (`aria-pressed` on the main button). Both
  captures show the pressed surface; this is `merge-pressed`.
- **Pivot fields**, reference only. Clicking sets `aria-pressed=true`;
  `activeToggles` is `["Pivot fields"]`. The subject button emits a host event
  and has no local open state, so it is N/A in `pivot-fields-pressed`.

Remaining pressed unknown: the B/I/U/S and alignment **ToggleGroup** states
only.

## 3. What the old route-first audits missed

### L1 `xlsx-ribbon`

`tools/extend-reference/src/vendor/extend/xlsx-ribbon.tsx` is a resting-row
adaptation: its own header says popups are not rendered and pivot, sheet, zoom,
formula row and app-bar are not vendored (`:1-33`). The manifest declares four
closed states (`default`, `hover`, `focus`, `disabled`). Its
`ToggleGroupItem`s do receive `pressed` props, but the fixture's values are
false, so no pressed state is captured. The L1 surface also shows `11 pt`
because it passes `` `${fontSize} pt` `` (`xlsx-ribbon.tsx:188`), masking the
production `11`.

### L2 `/xlsx-editor`

`tools/parity-fixtures/routes.json` has no state list for the route. The 242
report contains exactly six default full-page captures (viewer/editor × 1440
light/dark + 390 light); the gate has `fullPagePixels: false`,
`chromePixels: false`, `geometry: false`.

`scripts/ci/verify-xlsx-chrome-interaction.py` opens the editor app-bar menu only
to reach the number-format dialog; it never opens font family/size, number
format, sheet, merge, border, alignment or colour popups. It asserts formula
fields stay inside their row, not that the row is 41 px.

`docs/design/xlsx-route-parity-242.md:68-75` claims menu states are covered;
the committed evidence has only the six default captures and dialog/context
artifacts. Its residual report (`:158-160`) lists format row 3.47/3.22 % and
formula row 4.39/4.13 % but does not localize them; F1/F3 explain them.

### What the corrected method adds

- **246 captures**: 21 states × light/dark × 1440/390/touch, with reference
  (20 states), subject (18) and spec (3); previews are not counted as states.
- Measured popup boxes, not clips.
- All state rows in one table, including color and border-color submenus,
  custom number format, no-selection, empty-cell, name-box focus and Escape.
- A 1200-wide resting spec that matches at 1.14–1.42 % changed pixels across
  default/no-selection/empty-cell.
- A withdrawn claim where the reference cannot render the state (pressed
  toggles), rather than a false comparison.

## 4. Recommendation (study only)

Do not change product code in this task. If implementation is scheduled:

1. F1 formula row: make the group border-box (32) and drop the bottom row rule
   → 41;
2. F3 menu row density;
3. menu content: F4 merge, F5 border/colour, F6 alignment, F7 ` pt`, F8 number
   icons;
4. F9 sheet popup placement and width; F12 custom number row;
5. F10 touch visual boxes and F13/F14 name-box/Escape interaction;
6. F2 decide whether the host command catalog is a product extension outside
   the reference-shaped menu;
7. F16 map only the remaining ToggleGroup pressed states; merge and pivot
   pressed tokens are already captured.

## 5. Unknowns

- Reference ToggleGroup pressed state for B/I/U/S and alignment (not
  reachable through the vendored static ToggleGroup). Merge and pivot pressed
  states are captured.
- Reference read-only editor state.
- Colour picker and zoom popups on the subject (native controls).
- Empty/loading/error chrome outside the slice.
- Popup placement at viewport edges other than the captured default.
- Menu keyboard visual states (behavior covered by component tests).
- Real touch pointer events (CSS `pointer: coarse` applied, mouse clicks used).
- Independent second reader: not done in this correction pass.

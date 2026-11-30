# XLSX editor learning — #269 Phase 1, first slice

Status: **study complete for the editor chrome slice; no product change.**
Worktree `/tmp/b269`, branch `study/269-xlsx-editor-learning`, base `d1199353`.

This is the corpus/learning record for
[#269](https://github.com/arcships/agentic-office-ui/issues/269), following the
method in [#264](https://github.com/arcships/agentic-office-ui/issues/264) and
the pilot in [#263](https://github.com/arcships/agentic-office-ui/issues/263).
It does not implement the editor. `XlsxViewer`, `XlsxToolbar`,
`XlsxEditorRibbon`, `XlsxFormulaBar` and the demo are untouched.

| Artifact | Purpose |
|---|---|
| [xlsx-editor-study/README.md](xlsx-editor-study/README.md) | build/capture/compare commands |
| [xlsx-editor-study/spec.md](xlsx-editor-study/spec.md) | semantic tree, constraints, tokens, states |
| [xlsx-editor-study/gap-report.md](xlsx-editor-study/gap-report.md) | subject findings and old-audit comparison |
| `tools/xlsx-study/spec/index.html` | simplified renderable chrome prototype |
| `tools/extend-reference/src/study/XlsxEditorStudy.tsx` | reference route (full upstream editor) |
| `tools/vue-reference/src/study/XlsxEditorChromeStudy.vue` | subject chrome route |
| `tools/xlsx-study/capture.mjs` | state capture |
| `tools/xlsx-study/compare.mjs` | comparison and side-by-side sheets |
| `docs/testing/xlsx-editor-study/captures/` | 246 captures + logs + report |

## 1. Slice boundary

The full XLSX editor is too large for one learning pass. The first slice is the
**chrome above the grid**:

- 44 px app bar: theme toggle, separator, workbook-actions menu;
- format row: undo/redo, font family/size, B/I/U/S, text/fill/no-fill,
  horizontal/vertical alignment, wrap, more-alignment, number format, borders,
  merge split button, pivot controls, sheet add/remove/select, zoom;
- 41 px formula row: name box, `fx`, formula input.

Excluded and marked as such: canvas grid, sheet tabs, context menus, authoring
dialogs, print preview, charts, images, pivot panel, deferred/loading/error
bodies. This boundary is the same one the reference route draws around
`EditorToolbar`; the grid is only mounted because the toolbar hooks need a real
workbook/selection.

## 2. Verdict

The resting chrome is close. At 1440 the app bar is 44 px; the format row is
83 px on both sides, and the formula row is 41 / 44. The stage is
168 / 171 px; at 390 it is 334 / 337. The formula row is the only closed-chrome
delta. The simplified spec reproduces the reference at **1.42 % changed pixels** in
default, **1.14 %** in no-selection and **1.29 %** in empty-cell (1 % fuzz),
with identical dimensions.

The **states** are not close:

- formula row is **44 px**; the group is **34 px** because `block-size: 2rem`
  is content-box plus a 1 px border, and the row adds both top and bottom
  rules (`1 + 8 + 34 + 1 = 44`; reference `1 + 8 + 32 = 41`) (F1);
- app-bar overflow is **26 rows / 208×836 / max-height 836** vs the reference
  **2 rows / 160×66** (F2);
- every menu row is **36 px** vs **28** (F3);
- merge/border/alignment menus omit icons and lose reference copy
  (`Merge across` vs `Merge Across`, `Unmerge` vs `Unmerge Cells`) (F4–F6);
- font-size popup labels omit ` pt` (F7);
- number-format popup rows omit the leading icons, and the custom `0.0000`
  row is missing entirely (F8, F12);
- sheet popup has the same **94 px** height and three 28 px rows, but opens at
  **y=145** vs **y=108** and 150 px wide vs 180 (F9);
- touch grows the visual controls to 44 px; reference keeps **28 desktop /
  32 narrow** and only extends an invisible hit target (F10);
- colour open states are reference-only (native input), and the name
  box/Escape interactions differ (F11/F13/F14).

`bold-active` and `center-active` were withdrawn: the reference ToggleGroup is
a static adapter and the editor does not pass `pressed`, so clicks only left a
hover (F16). Real **Merge & Center** (`data-pressed`, merged A1:B1) and
reference **Pivot fields** (`aria-pressed`) states are captured; only the
ToggleGroup pressed states remain unknown. The old audits were route-level
default screenshots and a closed format-row surface; they could not see
F1–F15.

## 3. Corpus

### 3.1 Repository files

`sha` is the first 12 hex characters of SHA-256. "Full" means read end-to-end;
"slice" means the shared file was read around the chrome boundary.

| File | Size / lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx` | 2836 | `e76641b77712` | Full |
| `tools/extend-reference/src/routes/XlsxEditorRoute.tsx` | 33 | `fa9ae960da4b` | Full |
| `apps/demo/src/pages/XlsxViewerPage.vue` | 454 | `0691e75cb3b9` | Full |
| `packages/vue-xlsx/src/components/XlsxViewer.vue` | 1150 | `c2eb2608f40b` | Full |
| `packages/vue-xlsx/src/components/XlsxToolbar.vue` | 924 | `057d7158053d` | Full |
| `packages/vue-xlsx/src/components/XlsxEditorRibbon.vue` | 973 | `bbb3c772dbe8` | Full |
| `packages/vue-xlsx/src/components/XlsxFormulaBar.vue` | 746 | `a0a09cf4ab10` | Full |
| `packages/vue-xlsx/src/components/XlsxZoomCluster.vue` | 227 | `079b1315ac16` | Full |
| `packages/office-interaction/src/i18n.ts` | 5403 | `f25a82c723f2` | XLSX copy: interfaces 840–1045, en 2621–2830, zh 4295–4500 |
| `tools/extend-reference/src/vendor/extend/xlsx-ribbon.tsx` | 424 | `214c598a883e` | Full (L1 reference component) |
| `tools/vue-reference/src/surfaces/XlsxRibbonSurface.vue` | 549 | `6fd82c3efb11` | Full (L1 subject surface) |
| `tools/vue-reference/src/study/xlsx-controller.ts` | 157 | `5f115c267017` | Full (study harness, not product) |
| `tools/extend-reference/public/fixtures/xlsx-editor-study.xlsx` | 8206 B | `2e362ba35196` | Binary fixture: B2 custom `0.0000`, A1:B1 merged |
| `packages/vue-ui/src/components/chrome/OfficeToolbar.vue` | 60 | `ad71c5dff5cb` | Full |
| `packages/vue-ui/src/components/chrome/OfficeToolbarGroup.vue` | 52 | `9396b1544f7e` | Full |
| `packages/vue-ui/src/components/chrome/OfficeToolbarSeparator.vue` | 27 | `90ea94160e48` | Full |
| `packages/vue-ui/src/styles/chrome.css` | 785 | `157fdea8ec74` | Full |
| `packages/vue-ui/src/components/ui/OfficeButton.vue` | 152 | `07ee2743473c` | Full |
| `packages/vue-ui/src/components/ui/OfficeIconButton.vue` | 75 | `ad64926aa4b9` | Full |
| `packages/vue-ui/src/components/ui/OfficeToggle.vue` | 60 | `48da73292873` | Full |
| `packages/vue-ui/src/components/ui/OfficeDropdownMenu.vue` | 160 | `e43c866d00ce` | Full |
| `packages/vue-ui/src/components/ui/OfficeMenuItems.ts` | 271 | `db45871d1fc4` | Full |
| `packages/vue-ui/src/components/ui/OfficeSelect.vue` | 449 | `f58a094c618a` | Full |
| `packages/vue-ui/src/styles/ui.css` | 2012 | `ec50e5fb86bc` | Select/menu 669–1098; shared metrics 1–165 |
| `packages/vue-ui/src/styles/tokens.css` | 165 | `f1e445e5f9af` | Full |
| `packages/vue-ui/src/styles/theme.css` | 163 | `583fca02c93a` | Full |
| `packages/vue-ui/src/components/OfficeIcon.vue` | 92 | `dabc9d62538f` | Full |
| `packages/vue-ui/src/icons.ts` | 200 | `bf9e3c1672df` | Full |
| `tests/component/xlsx-office-chrome.test.mjs` | 633 | `54e196bb9a98` | Full |
| `tests/visual/extend/manifest.json` | 10270 | `6d3170ae3fff` | xlsx-ribbon entry |
| `tools/parity-fixtures/manifest.json` | 1434 | `5bef791b9f92` | xlsx-ribbon entry |
| `tools/parity-fixtures/routes.json` | 698 | `56625b11ab62` | xlsx-editor entry |
| `tools/parity-fixtures/fixtures.json` | 495 | `2c436781f219` | `xlsxToolbar`/`xlsxRibbon`/`xlsxSheetTabs` |
| `scripts/ci/verify-xlsx-chrome-interaction.py` | 639 | `e4373ec3897c` | Full |
| `docs/design/xlsx-route-parity-242.md` | 165 | `62aadd57e5f6` | Full |
| `tools/extend-reference/src/styles/extend-globals.css` | 509 | `9c171ce38467` | Full |
| `tools/extend-reference/src/styles/parity.css` | 50 | `c856dcca959e` | Full |
| `tools/extend-reference/src/styles/route.css` | 29 | `76dad18e387e` | Full |
| `tools/extend-reference/src/route-main.tsx` | 13 | `6dc7f1a98610` | Full |
| `tools/extend-reference/src/RouteApp.tsx` | 56 | `ca3d32c8bbb6` | Full |

### 3.2 Upstream primitives

| File | Lines | sha | Role |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/ui/button.tsx` | 98 | `49595ae35af6` | icon-sm sizes, ghost/pressed |
| `tools/extend-reference/src/upstream/components/ui/toggle.tsx` | 111 | `3639e1a4400d` | ToggleGroupItem size sm |
| `tools/extend-reference/src/upstream/components/ui/group.tsx` | 102 | `7fe89f7c2e3d` | formula row group |
| `tools/extend-reference/src/upstream/components/ui/color-picker.tsx` | 1206 | `e2121b467647` | text/fill/border colour panel |
| `tools/extend-reference/src/upstream/components/ui/dropdown-menu.tsx` | 4 | `d73d9f14eceb` | re-export |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/dropdown-menu.tsx` | 347 | `083db3bef132` | menu popup/item geometry |
| `tools/extend-reference/src/upstream/components/ui/select.tsx` | 20 | `9d7df426713b` | re-export |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/select.tsx` | 283 | `d75041ba5a6e` | select trigger/popup (learned in #265) |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/input.tsx` | 70 | `ee33e867a6db` | formula name/input |
| `tools/extend-reference/src/upstream/components/ui/input.tsx` | 8 | `914f21b8b5ff` | re-export |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/separator.tsx` | 25 | `08e3d9df3868` | cluster separator |
| `tools/extend-reference/src/upstream/components/ui/separator.tsx` | 4 | `21fbb7f70d79` | re-export |
| `tools/extend-reference/src/upstream/registry/new-york-v4/ui/tooltip.tsx` | 95 | `70c9ee4ada9f` | toolbar tooltips |
| `tools/extend-reference/src/upstream/components/ui/tooltip.tsx` | 12 | `ce6bbd2c31c4` | re-export |
| `tools/extend-reference/src/upstream/components/icon-placeholder.tsx` | 361 | `81a8cf716df5` | Hugeicons mapping |
| `tools/extend-reference/src/upstream/lib/utils.ts` | 15 | `fdbd311ef934` | cn |

### 3.3 Primitive behavior

Path aliases:

- `BU` = `node_modules/.pnpm/@base-ui+react@1.4.1_.../node_modules/@base-ui/react/esm`
- `RK` = `node_modules/.pnpm/reka-ui@2.11.0_.../node_modules/reka-ui/dist`

| File | Lines | sha | Role |
|---|---:|---|---|
| `BU/menu/root/MenuRoot.js` | 417 | `ad6613c6bdad` | menu open/dismiss/list nav/typeahead |
| `BU/menu/popup/MenuPopup.js` | 124 | `b5313963db6e` | focus/return |
| `BU/menu/item/MenuItem.js` | 61 | `a9afe453d210` | item role/highlight |
| `BU/menu/positioner/MenuPositioner.js` | 259 | `ada2277acbbd` | collision/side/align |
| `BU/select/positioner/SelectPositioner.js` | 198 | `30713ac047cd` | `alignItemWithTrigger` default used by F9 |
| `RK/DropdownMenu/DropdownMenuContent.js` | 168 | `3ca7a2e3278a` | Reka menu content |
| `RK/DropdownMenu/DropdownMenuItem.js` | 50 | `1d8ed37803b2` | Reka item wrapper |
| `RK/Menu/MenuContent.js` | 146 | `d891bc64bd92` | Reka menu surface |
| `RK/Menu/MenuItem.js` | 89 | `11b2d7a82d55` | Reka item state |

Select/Reka select internals were read in the #265 pilot and re-read where the
editor selects depend on them (`OfficeSelect.vue:126-331` is the post-#267
version).

### 3.4 Tests, fixtures, old evidence

| Corpus | Count | Notes |
|---|---:|---|
| `tests/visual/extend/xlsx-ribbon` | 32 PNG | 4 states × 4 viewports × 2 themes |
| L1 xlsx-ribbon manifest | 1 | `core: false`, `gateStatus: blocking` |
| `tests/component/xlsx-office-chrome.test.mjs` | 633 lines | component contract, no pixels |
| `scripts/ci/verify-xlsx-chrome-interaction.py` | 639 lines | geometry/context menu/dialog |
| `docs/assets/visual-audit/242/xlsx` | 31 files | 6 default full-page captures + diffs |
| new chrome captures | 246 | 21 states: 20 reference / 18 subject / 3 spec × 6 viewport/theme combos |

Coverage statement: **the chrome slice is fully read**. Out-of-slice files
(`XlsxGrid`, `XlsxSheetTabs`, `XlsxContextMenu`, `XlsxAuthoringDialog`,
`XlsxChartsheetSurface`, `XlsxPrintPreview`, chart/image/drawing layers,
`xlsx-core` engine) are not claimed. The reference `XlsxViewer` was read in
full for its chrome order and body boundary; the grid implementation is a
separate slice.

## 4. Pass notes

### Pass 1 — structure and imports

The upstream editor is a single 2836-line file. `XlsxEditorPreview` fetches a
workbook, creates a controller and renders `XlsxEditorSurface`
(`xlsx-editor.tsx:2547-2836`). The surface is `EditorToolbar` + `XlsxViewer`
(with `showDefaultToolbar=false`) + `WorkbookSheetTabs`
(`:2459-2545`). `EditorToolbar` is three bands:

- app bar `min-h-11` (`:1803-1842`);
- format row `min-h-12 flex-wrap` (`:1843-2409`);
- formula row `border-t px-2 py-1` (`:2410-2453`).

The subject splits the same bands into `XlsxToolbar variant="editor"`,
`XlsxEditorRibbon` and `XlsxFormulaBar`, composed by `XlsxViewer`
(`XlsxViewer.vue:21-56`). There are no ribbon tabs: "ribbon" in this
repository names the format row, not an Excel tab strip.

`EditorToolbar` imports Select, DropdownMenu, ToggleGroup, ColorPicker, Input,
Group, Tooltip, Button and Separator. That primitive graph, not just the
2836-line file, is the corpus.

### Pass 2 — props, state, branches, events

`EditorToolbar` owns the live workbook/selection context
(`xlsx-editor.tsx:1335-1367`), selection-dependent `canStyleSelection`
(`:1386-1388`), merge/alignment/font/number-format derivation
(`:1408-1501`), formula draft/commit (`:1503-1514`), style application
(`:1516-1590`), border application (`:1592-1643`) and merge operations
(`:1663-1776`).

Subject equivalents: `XlsxEditorRibbon` `hasWorkbook`, `hasSelection`,
`isReadOnly`, `canStyleSelection` (`:409-416`), active style derivation
(`:422-496`), apply style (`:608-661`), menu item arrays (`:676-768`).
`XlsxFormulaBar` owns name-box combobox state, formula draft, caret and
reference highlighting (`:143-535`).

The AppBar menu is a plain array in `XlsxToolbar.vue:429-538`; the reference
menu is `EditorFileActionsMenu` with two items (`xlsx-editor.tsx:1261-1318`).
That asymmetry is the largest content difference in the slice.

### Pass 3 — layout, style, responsive

Metrics came from the source class lists and from computed styles:

- App bar 44 px, `px-3`, `border-b`; actions gap 4; icon-sm is 28 px at ≥640
  and 32 px below.
- Format row min 48, `px-3 py-2 gap-2`, wraps; separators 1×16 margin 4;
  selects 132/78/132/150/84 with 28/32 height and 9 px padding; merge split
  129 + 28; formula row 41.
- At 390 the format row wraps to seven lines and the chrome is 334 px.

The subject matches the wrap and almost all resting boxes, but its format row
is 83 px, its formula row is 44 px and its menus are 36 px rows. The formula
row's group is 34 px (`2rem` content-box + 1 px border each side), and the row
adds top and bottom rules: 1 + 8 + 34 + 1 = 44. The post-#267 `OfficeSelect`
consumes the trigger width and available height (`ui.css:830-838`), so the
editor's font/number/sheet selects inherit the new sizing; the sheet popup has
the same 94 px height but opens 37 px lower (F9).

### Pass 4 — tests, stories, old audits

`xlsx-office-chrome.test.mjs` pins which shared components/classes the chrome
renders and that the editor keeps its pivot/sheet/zoom/formula structure
(`:459-633`). It does not assert visual copy, menu icons or popup geometry.

`xlsx-ribbon` L1 has four closed-row states and explicitly excludes
"select/dropdown popovers, the grid, pivot controls, the sheet selector, the
zoom cluster and the formula row" (`manifest.json` notes). Its reference
component `vendor/extend/xlsx-ribbon.tsx` is a resting-row adaptation whose own
header says popups are not rendered and pivot/sheet/zoom/formula/app-bar are
not vendored (`:1-33`). The surface passes `` `${fontSize} pt` ``
(`xlsx-ribbon.tsx:188`), so its `11 pt` masks the production `11`. The fixture's pressed
values are false, so L1 never captures the pressed token either.

The L2 `/xlsx-editor` route has no state list; its evidence is six default
full-page captures (`docs/assets/visual-audit/242/xlsx/report.json`) plus a
geometry/dialog script. The docs claim menu states are covered, but the
artifacts are not there.

The shared catalog `office-interaction/src/i18n.ts` explains the menu copy:
`mergeAcross: "Merge across"`, `mergeCells: "Merge cells"`,
`unmerge: "Unmerge"` (`:2727-2731`), and the number-format labels
(`:2740-2746`). Those strings are the subject's source, not a hardcoded menu.

### Pass 5 — runtime capture

Twenty-one states were captured against the full upstream editor, the
production chrome fixture and the spec. Reference preparation selects A2,
A1 (merged), B2 (custom number format), E5 (empty cell), or nothing
(no-selection);
the subject controller mirrors those states. Runtime evidence
(`capture-log.json`) records every row box, the formula group box model, name
box/formula input attributes, **measured popup boxes** and menu item
text/height/icon counts.

This pass produced the concrete deltas F1–F16 in the gap report, plus F0 as
an identity check. It also
confirmed the wrapping model: at 1200 and at 390 both sides break at the same
cluster boundaries.

### Pass 6 — correction

The first pass assumed the old L1 ribbon's `11 pt` was the production state; it
is not. The first pass also treated the route's "geometry 0px" as chrome
parity; the formula row is 3 px taller. The model was corrected from runtime
metrics, not from the old prose.

### Pass 7 — G1 correction

The G1 review rejected the first study on four measurement/state errors; this
pass corrects them:

- **Popup heights:** use `geometry.popups[].rect`, not `clip.height`. The
  app-bar menu is 208×836 (26 rows, max-height 836) vs 160×66 (2 rows), not
  884 vs 184. The sheet popup is 150×94 at y=145 vs 180×94 at y=108, not
  231 vs 194.
- **Formula row:** measured group is 34 content-box incl. border; arithmetic
  is 1 + 8 + 34 + 1 = 44, not a generic 3 px diff.
- **Pressed states:** `bold-active`/`center-active` were hover; the reference
  editor does not set `data-pressed`. Both states and all spec claims are
  withdrawn.
- **Corpus/state gaps:** added i18n, L1 reference component, subject harness,
  the custom-format fixture, no-selection, empty-cell, number-format custom,
  name-box focus, formula Escape, read-only subject, and all color states.
  Dark/390/touch are capture axes, not states.
- **Touch:** reference is 28 desktop / 32 narrow; subject adds 44 px visual
  boxes only under coarse pointer. Chrome growth is +13 (app bar +1, format
  row +12) over its own narrow chrome, or +16 against the reference including
  the 3 px formula row.

## 5. Vocabulary that emerged

`XlsxViewer`, `chromeVariant`, `showDefaultToolbar`, `showRibbon`,
`showFormulaBar`, `XlsxToolbar variant="editor"`, `XlsxEditorRibbon`,
`XlsxFormulaBar variant="editor"`, `app bar`, `format row`, `formula row`,
`cluster`, `separator`, `icon-sm`, `ToggleGroupItem size="sm"`,
`SelectTrigger size="sm"`, `merge split button`, `workbook actions menu`,
`name box`, `fx`, `pointer-coarse`, `read-only`, `selection`.

Not imposed: ribbon tab, toolbar group label, command bar.

## 6. State graph

### 6.1 Entities

```
XlsxViewer (editor)
├─ AppBar (44)
│  ├─ ThemeToggle (28/32)
│  ├─ Separator
│  └─ WorkbookActionsMenu (Download/Upload reference; host extras subject)
├─ FormatRow (min 48, wraps)
│  ├─ Cluster(Undo, Redo)
│  ├─ Cluster(FontFamily 132, FontSize 78)
│  ├─ Cluster(Bold, Italic, Underline, Strikethrough)
│  ├─ Cluster(TextColor, FillColor, NoFill)
│  ├─ Cluster(Align H3, Align V3, Wrap, More)
│  ├─ Cluster(NumberFormat 132, Borders)
│  ├─ MergeSplit(129 + 28)
│  ├─ Cluster(InsertPivot, PivotFields)
│  ├─ Cluster(AddSheet, RemoveSheet, ActiveSheet 150)
│  └─ Cluster(ZoomOut, Zoom 84, ZoomIn)
├─ FormulaRow (41)
│  └─ Group(32): NameBox 92 | Fx 36 | Input
└─ Body / tabs (out of slice)
```

### 6.2 Visual states with evidence

All captures are under `docs/testing/xlsx-editor-study/captures/`.

| State | Evidence | What it proves |
|---|---|---|
| default | `xlsx-editor.tsx:1802-2456`; `1440x900/light/default.png` | app bar 44, format 83/83, formula 41/44 |
| no-selection | `:2431` disabled formula; `no-selection.png` | empty name box; style controls + formula disabled |
| empty-cell | `:2436` placeholder; `empty-cell.png` | E5; empty value; placeholder |
| merge-pressed | `:934-970`; `merge-pressed.png` | A1:B1 merged; ref `data-pressed` ×2, subject `aria-pressed` |
| pivot-fields-pressed | `:2250-2262`; `pivot-fields-pressed.png` | ref `aria-pressed`; subject N/A |
| appbar-menu | `:1261-1318`; `appbar-menu.png` | 2 rows 160×66 vs 26 rows 208×836 |
| font-family-open | `:1887-1920`; `font-family-open.png` | 132 trigger, 5 options, Arial check |
| font-size-open | `:1921-1954`; `font-size-open.png` | 14 options, `8 pt` vs `8` |
| number-format-open | `:1034-1095,2207-2211`; `number-format-open.png` | 5 options with leading icons |
| number-format-custom-open | `:1084-1091`; `number-format-custom-open.png` | 6th `0.0000` row; subject 5 |
| sheet-select-open | `:2310-2338`; `sheet-select-open.png` | 3 rows; ref y=108, subject y=145 |
| merge-menu-open | `:905-1032`; `merge-menu-open.png` | 4 icon rows + copy |
| border-menu-open | `:1097-1205`; `border-menu-open.png` | 7 icon rows + colour submenu |
| border-color-open | `:1120-1205`; `border-color-open.png` | ref 558×246 panel; subject 85×190 hex list |
| alignment-menu-open | `:1207-1259`; `alignment-menu-open.png` | 3 wrap-icon rows |
| text-color-open | `color-picker.tsx:883-1069`; `text-color-open.png` | ref 554×242 panel; subject N/A |
| fill-color-open | `color-picker.tsx:883-1069`; `fill-color-open.png` | ref 554×242 panel; subject N/A |
| formula-focus | `:2410-2453`; `formula-focus.png` | group focus/fields |
| formula-escape | `:2436-2449`; `formula-escape.png` | ref draft stays; subject cancels |
| name-box-focus | `:2412-2425`; `name-box-focus.png` | ref read-only; subject editable combobox |
| read-only | subject `:412-416`; `read-only.png` | subject-only; ref unknown |

Capture axes, not states: **viewport** 1440/390, **pointer** mouse/touch,
**theme** light/dark. `dark`, `390` and `touch` are not state rows.

There is no accepted **ToggleGroup** pressed state: the editor passes `value`
to a static ToggleGroup but no `pressed` to its items, so a click only leaves a
hover (F16). Button pressed states are accepted: `merge-pressed` (both sides)
and `pivot-fields-pressed` (reference only). The old `bold-active` and
`center-active` captures are deleted.

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| no selection | click cell | selection; style controls enabled | `canStyleSelection` `xlsx-editor.tsx:1388`; subject `XlsxEditorRibbon.vue:416` |
| selection | Bold/Italic/etc | style patch; ToggleGroup pressed attribute not rendered (F16) | `:1778-1800`, `:1957-2023` |
| selection | merged A1:B1 | Merge & Center `data-pressed`; subject `aria-pressed` | `:934-970`; `merge-pressed.png` |
| selection | Pivot fields | reference `aria-pressed`; subject N/A | `:2250-2262`; `pivot-fields-pressed.png` |
| selection | font family/size | Select popup; value applied | `:1887-1954` |
| selection | number format | Select popup; format applied | `:1034-1095` |
| selection | border trigger | DropdownMenu; preset applied | `:1097-1205` |
| selection | merge chevron | DropdownMenu; merge commands | `:905-1032` |
| selection | more alignment | DropdownMenu; wrap/shrink | `:1207-1259` |
| app bar | theme toggle | `onIsDarkChange` | `:1808-1833` |
| app bar | actions trigger | Download/Upload menu | `:1261-1318` |
| formula input | focus | draft seeded from cell | `:2436-2442` |
| formula input | Enter | commit | `:2443-2449` |
| formula input | Escape | reference leaves draft; subject cancels | `:2436-2449`; `XlsxFormulaBar.vue:499-502` |
| empty cell | selection | formula placeholder | `:2431-2450`; `empty-cell.png` |
| name box | focus | reference read-only; subject editable combobox | `:2412-2425`; `XlsxFormulaBar.vue:11-50` |
| viewport | resize | format row wraps | measured 390→249 px rect |
| read-only | host gate | style controls disabled | `xlsx-editor.tsx:1388`; subject `:412-416` |
| coarse pointer | media query | reference keeps 28/32 px + invisible 44 px target; subject 44 px visual | `button.tsx:13`, `toggle.tsx:22`; `XlsxToolbar.vue:909-913` |

Keyboard menu behavior is covered by the existing component/chrome suites
(`xlsx-office-chrome.test.mjs`, `verify-xlsx-chrome-interaction.py`), not by a
new visual probe in this slice.

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "The capture clip height is the popup height." | The clip includes chrome and is viewport-clamped. Measured app-bar popup is 208×836 vs 160×66; sheet popup is 150×94 at y=145 vs 180×94 at y=108. The old 884/184 and 231/194 were clips. | `capture-log.json` `geometry.popups` |
| "`bold-active` / `center-active` are pressed states." | The reference clicks only left hover; the vendored ToggleGroup is static and the editor passes no `pressed` prop. Both states were withdrawn. | `upstream/components/ui/toggle.tsx:7-15`; `capture-log` `activeToggles` |
| "The formula group is 32 px, so the row is 41 + something." | Subject group is 34 px: `2rem` content-box + 1 px border each side. Row = 1 + 8 + 34 + 1 = 44. | `XlsxFormulaBar.vue:547-562`; `formulaGroup` metrics |
| "The XLSX editor has ribbon tabs." | It has one format row, not tabs. "Ribbon" is the repo's name for that row. | `xlsx-editor.tsx:1843-2409` |
| "The L1 xlsx-ribbon surface covers the editor." | It covers 4 closed states and excludes popovers, pivot, sheet, zoom, formula and app-bar. | `manifest.json` notes; `xlsx-ribbon.tsx:1-33` |
| "L2 geometry 0 px means chrome parity." | No state list; six default full-page captures; geometry gate off. | `routes.json` xlsx-editor; `report.json` |
| "The production ribbon shows `11 pt`." | It shows `11`; only the L1 fixture/surface shows ` pt`. | `XlsxEditorRibbon.vue:403`; `xlsx-ribbon.tsx:188` |
| "Shared menu primitives mean shared menu content." | Icons/labels are caller data; the editor passes text only. | `OfficeMenuItems.ts:127-130`; `XlsxEditorRibbon.vue:676-763` |
| "Menu rows are 28 px because CSS says min 28." | Rendered rows are 36 px in the subject. | `capture-log.json` menuItems |
| "Touch target means 44 px visual." | Upstream keeps 28 desktop / 32 narrow and uses a transparent `::after`; subject grows the control. | `button.tsx:13`; `XlsxToolbar.vue:909-913` |
| "The formula row is 42 px." | Reference measures 41; subject 44. | `capture-log.json` `formula` |
| "The app-bar menu is the reference menu." | Reference has 2 rows; subject has 26 and an 836 px max-height. | `xlsx-editor.tsx:1261-1318`; `XlsxToolbar.vue:481-520` |
| "Colour/zoom can be compared as popups." | Both are native controls on the subject. | `XlsxEditorRibbon.vue:75-96`; `XlsxZoomCluster.vue:1-56` |
| "The name box is the same control." | Reference is a read-only display; subject is an editable combobox with Escape/defined-name logic. | `xlsx-editor.tsx:2412-2425`; `XlsxFormulaBar.vue:11-50` |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| ToggleGroup pressed token | Reference ToggleGroup is static and receives no `pressed`; click leaves hover only. Merge/Pivot pressed states are captured. | partial |
| Colour picker popup | Subject uses native `<input type=color>`; no page panel. | N/A / unknown |
| Zoom popup | Subject uses native `<select>` over a painted trigger. | N/A / unknown |
| Read-only chrome | Reference editor is editable; no reachable read-only visual capture. Subject-only state exists. | unknown |
| Empty/loading/error chrome | Reference shows upload/loading cards; subject host states; outside slice. | unknown |
| Popup collision at viewport edges | Only default placement captured. | unknown |
| Menu keyboard visual states | Behavior tested, no per-key screenshots. | partial |
| Real touch pointer events | `hasTouch` CSS, mouse-driven clicks. | partial |
| Product width 1406 vs study 1200 | No 1406 capture was taken, so the wrap at product width is unverified. | disclosed |
| Grid/tabs/chart/authoring | Outside this slice. | not studied |
| Independent second reader | No second reader in this task. | **not done** |

## 9. What the old route-first audits missed

1. **No state matrix.** L1 has four closed ribbon states; L2 has six default
   page captures. There is no font-size, number-format, sheet, merge, border,
   alignment or app-bar menu screenshot.
2. **No menu content assertion.** The shared menu primitive renders icons only
   if the caller passes them; the old audits never compared row content.
3. **No formula-row height check.** The geometry script checks fields stay
   inside the row, not that the row is 41 px.
4. **No ` pt` label check.** L1's fixture says `11 pt`, masking the production
   `11`.
5. **No pointer-coarse visual check.** The old touch case checks hit geometry,
   not the visual box.
6. **No colour/zoom open state.** Native controls make the subject
   incomparable; this was never recorded as an unknown.
7. **The 242 residual bands were not localized.** Format row 3.47/3.22 % and
   formula row 4.39/4.13 % were treated as glyph antialiasing; the state model
   shows the formula height and menu-content causes.

The full comparison is in [gap-report.md](xlsx-editor-study/gap-report.md).

## 10. Method assessment

**What worked**

- Reading the whole 2836-line editor found the real band structure, the
  two-item reference menu, the merge/border/alignment item arrays and the
  formula row's single border.
- Building a chrome-only subject route made the slice measurable without the
  grid; the reference still had a real workbook/selection.
- The state matrix produced fifteen concrete deltas (F1–F16), plus the F0
  identity check, including the popup-placement and custom-format cases the
  old default screenshots could not show.
- The spec prototype matched default/no-selection/empty-cell at 1.42 / 1.14 /
  1.29 % changed pixels with exact dimensions, so the model is renderable
  before any implementation.

**Cost**

- The upstream file is large; reading it in seven passes plus the primitive
  graph dominated the task.
- Two new harness routes and a chrome-only controller were needed because the
  reference toolbar hooks require a real `XlsxViewerProvider`.
- Menu selectors are label-based; the first capture pass missed popups until
  the script chose the first **visible** popup instead of the first DOM node.

**Stop condition**

- G0 corpus: satisfied for the chrome slice; out-of-slice files named.
- G1 model: all captured states have source and runtime evidence; unknown
  registry reviewed. Independent re-review is **requested but not completed**
  in this correction pass.
- G2 spec: prototype renders and matches default/no-selection/empty-cell at
  1.14–1.42 % changed pixels; popups are specified but not modeled. Satisfied
  for the resting chrome, partial for popup states.
- G3/G4 not attempted. No product code changed.

Next coherent slice, if the program continues: **grid + sheet tabs** or
**formula edit session**, chosen after this chrome slice is accepted. Do not
start the whole editor at once.

## 11. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"

node tools/xlsx-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark

node tools/xlsx-study/compare.mjs
```

Artifacts: `docs/testing/xlsx-editor-study/captures/{reference,subject,spec}`,
`captures/compare`, `captures/gap-report.json`, `captures/comparison.md`.

## 12. Evidence index

| Artifact | Link |
|---|---|
| reference chrome default | [default.png](xlsx-editor-study/captures/reference/1440x900/light/default.png) |
| subject chrome default | [default.png](xlsx-editor-study/captures/subject/1440x900/light/default.png) |
| spec chrome default | [default.png](xlsx-editor-study/captures/spec/1440x900/light/default.png) |
| reference vs subject default | [default.png](xlsx-editor-study/captures/compare/reference-subject/1440x900/light/default.png) |
| reference vs spec default | [default.png](xlsx-editor-study/captures/compare/reference-spec/1440x900/light/default.png) |
| no-selection | [reference](xlsx-editor-study/captures/reference/1440x900/light/no-selection.png) / [subject](xlsx-editor-study/captures/subject/1440x900/light/no-selection.png) |
| empty-cell | [reference](xlsx-editor-study/captures/reference/1440x900/light/empty-cell.png) / [subject](xlsx-editor-study/captures/subject/1440x900/light/empty-cell.png) |
| custom number format | [reference](xlsx-editor-study/captures/reference/1440x900/light/number-format-custom-open.png) / [subject](xlsx-editor-study/captures/subject/1440x900/light/number-format-custom-open.png) |
| sheet popup placement | [reference](xlsx-editor-study/captures/reference/1440x900/light/sheet-select-open.png) / [subject](xlsx-editor-study/captures/subject/1440x900/light/sheet-select-open.png) |
| border colour panel | [reference](xlsx-editor-study/captures/reference/1440x900/light/border-color-open.png) |
| formula Escape | [reference](xlsx-editor-study/captures/reference/1440x900/light/formula-escape.png) / [subject](xlsx-editor-study/captures/subject/1440x900/light/formula-escape.png) |
| comparison table | [comparison.md](xlsx-editor-study/captures/comparison.md) |
| capture evidence | [capture-log.json](xlsx-editor-study/captures/capture-log.json) |
| gap report | [gap-report.md](xlsx-editor-study/gap-report.md) |
| spec | [spec.md](xlsx-editor-study/spec.md) |

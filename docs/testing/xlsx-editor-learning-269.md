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
| `docs/testing/xlsx-editor-study/captures/` | 186 captures + logs + report |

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

The resting chrome is close. At 1440 the app bar is 44 px and the format row is
83 px on both sides; at 390 both wrap at the same cluster boundaries
(334 px reference, 337 px subject). The
simplified spec reproduces the reference at **1.42 % changed pixels** (1 %
fuzz) with identical capture dimensions, so the layout model is sound.

The **states** are not close:

- formula row is **44 px** vs reference **41** (F1);
- app-bar menu is **884 px** vs **184**, because the subject carries host
  commands the reference keeps out of the editor (F2);
- every menu row is **36 px** vs **28** (F3);
- merge/border/alignment menus omit icons and lose reference copy
  (`Merge across` vs `Merge Across`, `Unmerge` vs `Unmerge Cells`) (F4–F6);
- font-size popup labels omit ` pt` (F7);
- number-format popup rows omit the leading icons (F8);
- sheet popup is 231 px vs 194 (F9);
- touch grows the visual controls to 44 px and the chrome by 16 px; upstream
  keeps 36/32 px and extends only the hit target (F10);
- colour/zoom open states use native controls, so they are not comparable at
  all (F11).

This is the same pattern as the Select pilot: the resting object looks right,
and the state matrix exposes the actual design gap. The old audits were
route-level default screenshots and a closed format-row surface; they could not
see F2–F11.

## 3. Corpus

### 3.1 Repository files

`sha` is the first 12 hex characters of SHA-256. "Full" means read end-to-end;
"slice" means the shared file was read around the chrome boundary.

| File | Lines | sha | Read |
|---|---:|---|---|
| `tools/extend-reference/src/upstream/components/extend/xlsx-editor.tsx` | 2836 | `e76641b77712` | Full |
| `tools/extend-reference/src/routes/XlsxEditorRoute.tsx` | 33 | `fa9ae960da4b` | Full |
| `apps/demo/src/pages/XlsxViewerPage.vue` | 454 | `0691e75cb3b9` | Full |
| `packages/vue-xlsx/src/components/XlsxViewer.vue` | 1150 | `c2eb2608f40b` | Full |
| `packages/vue-xlsx/src/components/XlsxToolbar.vue` | 924 | `057d7158053d` | Full |
| `packages/vue-xlsx/src/components/XlsxEditorRibbon.vue` | 973 | `bbb3c772dbe8` | Full |
| `packages/vue-xlsx/src/components/XlsxFormulaBar.vue` | 746 | `a0a09cf4ab10` | Full |
| `packages/vue-xlsx/src/components/XlsxZoomCluster.vue` | 227 | `079b1315ac16` | Full |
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
| new chrome captures | 186 | 15 reference / 13 subject / 3 spec states × 6 viewport/theme combos |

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

The subject matches the wrap and almost all resting boxes, but its formula row
is 44 and its menus are 36 px rows. The post-#267 `OfficeSelect` already
consumes `--reka-select-trigger-width` and
`--reka-select-content-available-height` (`ui.css:830-838`), so the editor's
font/number/sheet selects inherit the new sizing; the remaining sheet-popup
delta is 37 px and is recorded as F9.

### Pass 4 — tests, stories, old audits

`xlsx-office-chrome.test.mjs` pins which shared components/classes the chrome
renders and that the editor keeps its pivot/sheet/zoom/formula structure
(`:459-633`). It does not assert visual copy, menu icons or popup geometry.

`xlsx-ribbon` L1 has four closed-row states and explicitly excludes
"select/dropdown popovers, the grid, pivot controls, the sheet selector, the
zoom cluster and the formula row" (`manifest.json` notes). Its fixture shows
`11 pt`, which the production ribbon omits.

The L2 `/xlsx-editor` route has no state list; its evidence is six default
full-page captures (`docs/assets/visual-audit/242/xlsx/report.json`) plus a
geometry/dialog script. The docs claim menu states are covered, but the
artifacts are not there.

### Pass 5 — runtime capture

Fifteen states were captured against the full upstream editor and the
production chrome fixture. The reference route clicks A2 to create a live
selection; the subject fixture gives the same A2/Starting Customers state.
Runtime evidence (`capture-log.json`) records every row box, active toggle,
popup box and menu item's text/height/icon count.

This pass produced the concrete deltas: F1–F11 in the gap report. It also
confirmed the wrapping model: at 1200 and at 390 both sides break at the same
cluster boundaries.

### Pass 6 — correction

The first pass assumed the old L1 ribbon's `11 pt` was the production state; it
is not. The first pass also treated the route's "geometry 0px" as chrome
parity; the formula row is 3 px taller. The model was corrected from runtime
metrics, not from the old prose.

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
| default | `xlsx-editor.tsx:1802-2456`; `1440x900/light/default.png` | app bar 44, format 83, formula 41 |
| bold-active | `:1957-2023`; `bold-active.png` | pressed toggle surface |
| center-active | `:2069-2127`; `center-active.png` | alignment pressed state |
| appbar-menu | `:1261-1318`; `appbar-menu.png` | Download/Upload only |
| font-family-open | `:1887-1920`; `font-family-open.png` | 132 trigger + 5 options |
| font-size-open | `:1921-1954`; `font-size-open.png` | 14 options, ` pt` suffix |
| number-format-open | `:1034-1095,2207-2211`; `number-format-open.png` | leading icons per option |
| sheet-select-open | `:2310-2338`; `sheet-select-open.png` | 3 sheets, check |
| merge-menu-open | `:905-1032`; `merge-menu-open.png` | icons + copy |
| border-menu-open | `:1097-1205`; `border-menu-open.png` | icon rows + colour submenu |
| alignment-menu-open | `:1207-1259`; `alignment-menu-open.png` | wrap icons |
| formula-focus | `:2410-2453`; `formula-focus.png` | group focus/fields |
| dark | `.dark` host; `1440x900/dark/` | token palette |
| 390 | `390x844/` | seven-line wrap |
| touch | `390x844-touch/` | pointer-coarse |

### 6.3 Transitions

| From | Event | To | Evidence |
|---|---|---|---|
| no selection | click cell | selection; style controls enabled | `canStyleSelection` `xlsx-editor.tsx:1388`; subject `XlsxEditorRibbon.vue:416` |
| selection | Bold/Italic/etc | pressed state + style patch | `:1778-1800`, `:1957-2023` |
| selection | font family/size | Select popup; value applied | `:1887-1954` |
| selection | number format | Select popup; format applied | `:1034-1095` |
| selection | border trigger | DropdownMenu; preset applied | `:1097-1205` |
| selection | merge chevron | DropdownMenu; merge commands | `:905-1032` |
| selection | more alignment | DropdownMenu; wrap/shrink | `:1207-1259` |
| app bar | theme toggle | `onIsDarkChange` | `:1808-1833` |
| app bar | actions trigger | Download/Upload menu | `:1261-1318` |
| formula input | focus | draft seeded from cell | `:2436-2442` |
| formula input | Enter | commit | `:2443-2449` |
| formula input | Escape | cancel | `XlsxFormulaBar.vue:499-502` |
| viewport | resize | format row wraps | measured 390→249 px row |
| read-only | host gate | style controls disabled | `xlsx-editor.tsx:1388`; subject `:412-416` |
| coarse pointer | media query | invisible 44 px target | `button.tsx:13`, `toggle.tsx:22` |

Keyboard menu behavior is covered by the existing component/chrome suites
(`xlsx-office-chrome.test.mjs`, `verify-xlsx-chrome-interaction.py`), not by a
new visual probe in this slice.

## 7. Rejected assumptions

| Assumption | Why it failed | Evidence |
|---|---|---|
| "The XLSX editor has ribbon tabs." | It has one format row, not tabs. "Ribbon" is the repo's name for that row. | `xlsx-editor.tsx:1843-2409` |
| "The L1 xlsx-ribbon surface covers the editor." | It covers 4 closed states and excludes popovers, pivot, sheet, zoom, formula. | `manifest.json` xlsx-ribbon notes |
| "L2 geometry 0 px means chrome parity." | No state list; six default full-page captures; geometry gate off. | `routes.json` xlsx-editor; `report.json` |
| "The production ribbon shows `11 pt`." | It shows `11`; only the L1 fixture/surface shows ` pt`. | `XlsxEditorRibbon.vue:403`; L1 PNG |
| "Shared menu primitives mean shared menu content." | Icons/labels are caller data; the editor passes text only. | `OfficeMenuItems.ts:127-130`; `XlsxEditorRibbon.vue:676-763` |
| "Menu rows are 28 px because CSS says min 28." | Rendered rows are 36 px in the subject. | `capture-log.json` menuItems |
| "Touch target means 44 px visual." | Upstream uses a transparent `::after`; subject grows the control. | `button.tsx:13`; `XlsxToolbar.vue:909-913` |
| "The formula row is 42 px." | Reference measures 41; subject 44. | `capture-log.json` |
| "The app-bar menu is the reference menu." | Reference has 2 items; subject has the host command catalog. | `xlsx-editor.tsx:1261-1318`; `XlsxToolbar.vue:481-520` |
| "Colour/zoom can be compared as popups." | Both are native controls on the subject. | `XlsxEditorRibbon.vue:75-96`; `XlsxZoomCluster.vue:1-56` |

## 8. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Colour picker popup | Subject uses native `<input type=color>`; no page panel. | N/A / unknown |
| Zoom popup | Subject uses native `<select>` over a painted trigger. | N/A / unknown |
| Read-only chrome | Reference editor is editable; no read-only visual capture. | unknown |
| Empty/loading/error chrome | Reference shows upload/loading cards; subject host states; outside slice. | unknown |
| Popup collision at viewport edges | Only default placement captured. | unknown |
| Menu keyboard visual states | Behavior tested, no per-key screenshots. | partial |
| Real touch pointer events | `hasTouch` CSS, mouse-driven clicks. | partial |
| Product width 1406 vs study 1200 | Both wrap at the same boundary; absolute x differs. | disclosed |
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
- The state matrix immediately produced ten concrete deltas that the old
  default screenshots could not show.
- The spec prototype matched the reference at 1.42 % changed pixels with exact
  dimensions, so the model is renderable before any implementation.

**Cost**

- The upstream file is large; reading it in six passes plus the primitive graph
  dominated the task.
- Two new harness routes and a chrome-only controller were needed because the
  reference toolbar hooks require a real `XlsxViewerProvider`.
- Menu selectors are label-based; the first capture pass missed popups until
  the script chose the first **visible** popup instead of the first DOM node.

**Stop condition**

- G0 corpus: satisfied for the chrome slice; out-of-slice files named.
- G1 model: all captured states have source and runtime evidence; unknown
  registry reviewed. Independent second reader **not** performed.
- G2 spec: prototype renders and matches resting chrome at 1.42 % changed
  pixels; popups are specified but not modeled in the prototype. Satisfied for
  the resting chrome, partial for popup states.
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
| comparison table | [comparison.md](xlsx-editor-study/captures/comparison.md) |
| capture evidence | [capture-log.json](xlsx-editor-study/captures/capture-log.json) |
| gap report | [gap-report.md](xlsx-editor-study/gap-report.md) |
| spec | [spec.md](xlsx-editor-study/spec.md) |

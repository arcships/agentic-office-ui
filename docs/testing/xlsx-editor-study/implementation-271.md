# XLSX editor chrome implementation report (issue #271)

Status: **implemented; 18 comparable study states are dimension-identical.**
Branch `feat/271-xlsx-chrome`, base `fc196e20` (the merged study from #269).
Product scope: `XlsxToolbar`, `XlsxEditorRibbon`, `XlsxFormulaBar`,
`XlsxZoomCluster`, the new `XlsxBorderColorPanel`, and the shared
`OfficeSelect`/`OfficeIcon`/menu primitives they consume.

## 1. Required items

| Requirement | Implementation | Evidence |
|---|---|---|
| Formula row 41 px, group border-box 32 | removed the row's bottom rule; `box-sizing: border-box` on the 32 px group | chrome 44 / 83 / **41**, group **32** |
| App-bar default menu is Download/Upload only | editor `menuActions` is two rows; repository extras moved to a host overflow | menu **160×66, 2 rows × 28** |
| Host extras go host-side | `openHostActions()` / `closeHostActions()` expose the host panel; it is not the default popup | extras remain addressable by test id |
| Menu rows 28 px | editor menu scope sets border-box rows and the reference 28/32 density | 28 desktop, 32 narrow/touch |
| Merge/border/alignment icons and copy | Hugeicons components on every row; `Merge Across`, `Merge Cells`, `Unmerge Cells`, `Outside border` | icon counts and labels match |
| Border colour panel | OKLCH chroma/lightness canvas, hue track, channel rows, hex field, format button | **558×246** at 1440; **379×246** at 390 |
| Font-size labels keep ` pt` | popup labels are `8 pt`…`48 pt`; the closed trigger still shows `11` | popup **93×402** desktop, **99×458** narrow |
| Font-family trigger fallback | `display-value` keeps the raw active font when it is outside the five popup options | `merge-pressed` / custom capture shows **Calibri** |
| Number-format icons and custom row | leading Hugeicons per row; custom `0.0000` row added when the cell format is not a preset | **140×150**; custom **140×178, 6 rows** |
| Sheet popup placement/width | `alignItemWithTrigger` on `OfficeSelect` (Reka item-aligned mode) | **180×94 at (342,108)** desktop; **180×106 at (174,231)** narrow |
| Touch keeps 28/32 visual boxes | removed coarse visual growth; invisible 44 px targets only | touch chrome **44 / 249 / 41** |
| Name-box read-only contract | editor name box is `readonly`, has no combobox role/autocomplete; viewer keeps its editable combobox | probe/capture `readOnly: true`, `role: null` |
| Escape behavior | editor leaves the formula draft untouched; viewer keeps the existing cancel behavior | `formula-escape` draft stays |
| Pressed Merge/Pivot | both merge buttons carry `data-pressed`; Pivot fields toggles a local pressed state and `aria-pressed` | `merge-pressed`, `pivot-fields-pressed` |

## 2. Before → after

Metrics are CSS px at DPR 2; popup sizes are measured `getBoundingClientRect()`
boxes, never the capture clip.

| Metric | Before | After |
|---|---:|---:|
| Chrome, 1440 (app / format / formula) | 44 / 83 / 44 | **44 / 83 / 41** |
| Chrome, 390 touch | 45 / 261 / 44 | **44 / 249 / 41** |
| Formula group | 34 content-box | **32 border-box** |
| App-bar menu | 208×836, 26 rows | **160×66, 2 rows** |
| Menu row height, desktop / narrow / touch | 36 / 40 / 52 | **28 / 32 / 32** |
| Merge / border / alignment menu width | 125 / 126 / 108 | **224 / 192 / 192** |
| Font-family popup | 176.5×150, rows 28 | **166.4×156, rows 28/30** |
| Font-size popup | 78×402, labels without ` pt` | **93×402 with ` pt`** |
| Number-format popup | 132×150, no icons | **140×150 with icons** |
| Number-format custom | 132×150, no custom row | **140×178, 6 rows** |
| Sheet popup | 150×94 at y=145 | **180×94 at (342,108)** |
| Border colour panel | 85×190 hex list | **558×246 OKLCH panel** |
| Trigger / item touch box | 44 px visual growth | **28 desktop / 32 narrow/touch** |

Visual replay:

- subject: **19 states × 6** viewport/theme combinations = 114 captures;
- reference: 20 states (read-only is subject-only) = 120 captures;
- spec: 3 resting states = 18 captures;
- total 252 captures.

All **18 comparable states are 6/6 same-size (108/108 cases)**. The worst
full-image changed-pixel median is 2.89 % (`number-format-custom-open`), and
the resting chrome is **0.42–0.80 %**, below the study prototype's 1.14–1.42 %.
Boxed comparisons that extend below the formula row include the reference grid
behind the popup, which the chrome-only subject does not render; measuring only
the popup boxes gives **0.07–0.36 %** changed pixels for menus/selects and
**0.81 %** for the new colour panel (plane/font anti-aliasing).

The two reference-only `text-color-open` / `fill-color-open` states remain
subject N/A because the subject uses native `<input type="color">`; the
subject-only `read-only` state has no reference editor. Both are recorded in
the study's existing unknown registry.

## 3. API decisions

- **Host overflow** — the editor ⋯ popup is the upstream two-row
  Download/Upload menu. The repository-only catalog (`Search workbook`, page
  setup, name manager, number format, clipboard, row/column, authoring, print)
  stays in a host panel opened by the exposed `openHostActions()`. The host
  owns the trigger; the default chrome stays reference-shaped.
- **Item-aligned Select** — `OfficeSelect` gained `alignItemWithTrigger`.
  Only the sheet selector sets it; all other editor selects remain popper.
- **Icons in primitives** — `OfficeIcon`, `OfficeSelectOption` and menu entries
  accept `hugeicon` data (the pinned upstream icon set), plus optional
  `iconComponent` for host components. The editor uses Hugeicons for menu
  rows, number formats and the colour panel.
- **Custom colour panel** — the panel lives in `XlsxBorderColorPanel.vue` and
  is attached through a submenu `content` VNode. It is not a new public
  primitive.

## 4. Harness note

`tools/vue-reference/src/study/xlsx-study.css` now maps `--office-font-sans`
to the loaded Fontsource family (`Geist Variable`), as the accepted parity
harness already does. Without it the subject falls back to system sans and
every text capture carries a large false residual.

## 5. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
node tools/xlsx-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/xlsx-study/compare.mjs
```

Checks run:

```bash
pnpm --filter @arcships/vue-ui typecheck
pnpm --filter @arcships/vue-xlsx typecheck
pnpm --filter @arcships/vue-ui build
pnpm --filter @arcships/vue-xlsx build
node --test tests/component/xlsx-*.test.mjs          # 503 pass
node --test tests/component/vue-ui-*.test.mjs       # 65 pass
node --test tests/unit/vue-ui-*.test.mjs tests/unit/xlsx-*.test.mjs  # 321 pass
pnpm lint:style                                      # 0 new
pnpm test:docs                                       # pass
```

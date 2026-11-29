# XLSX route-first parity (#242)

Pinned reference: `extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`,
`apps/v4/components/extend/xlsx-viewer.tsx` and `xlsx-editor.tsx`. The L2 route
reference mounts them through `tools/extend-reference/src/routes/XlsxViewerRoute.tsx`
and `XlsxEditorRoute.tsx`.

The product region is the component below the demo page header:

| Route | Product region | Reference route |
|---|---|---|
| `#/xlsx-viewer` | `.viewer-container` → `XlsxViewer` (`chromeVariant="viewer"`) | `/route.html?route=xlsx-viewer` |
| `#/xlsx-editor` | `.viewer-container` → `XlsxViewer` (`chromeVariant="editor"`) | `/route.html?route=xlsx-editor` |

Host page chrome (title, sample selector, status grid, diagnostics) is outside
the product region and is excluded from route captures.

## 1. `/xlsx-viewer` inventory

Upstream composition: `XlsxViewerPreview` → `XlsxWorkbookSurface`:

| Area | Upstream element / action | This repository |
|---|---|---|
| Toolbar | `WorkbookToolbar`: `min-h-12`, right aligned; zoom out, 84px zoom select, zoom in | `XlsxToolbar` (same row, same controls) |
| Toolbar | Search workbook popover trigger | `XlsxToolbar` search trigger/popover |
| Toolbar | `⋯` `WorkbookFileActionsMenu`: dark-mode checkbox, Download, Upload (route disables download/upload) | Same trigger; dark mode + file actions + host extras in the overflow |
| Formula bar | none | **none** (`showFormulaBar=false`) |
| Ribbon | none | **none** (`showRibbon=false`) |
| Status bar | none | **none** (`showStatusBar=false`) |
| Grid | canvas grid with 24px column header band, 40px row-header gutter | same metrics |
| Sheet tabs | `border-t bg-muted/40 px-3 py-2`, segmented track, white active pill, grey inactive labels | same (`XlsxSheetTabs`) |

The toolbar overflow keeps this repository's extra file/print actions after the
upstream actions; extras never change the resting row.

## 2. `/xlsx-editor` inventory

Upstream composition: `XlsxEditorPreview` → `XlsxEditorSurface`:

| Row | Upstream cluster (left → right) | This repository |
|---|---|---|
| App bar (44px) | theme toggle, separator, `⋯` `EditorFileActionsMenu` (Download → `exportXlsx`, Upload) | `XlsxToolbar variant="editor"`: theme toggle, separator, `⋯`; Download/Upload first, host extras after a separator |
| Format row | Undo, Redo | `XlsxEditorRibbon` — same order |
| | Font family select (132px), font size select (78px) | same (`OfficeSelect`, 132/78) |
| | Bold, Italic, Underline, Strikethrough | same (`OfficeToggle`, 28px squares) |
| | Text color, Fill color, No fill | same (swatch triggers + `DropletOff`) |
| | Align left/center/right, Align top/middle/bottom, Wrap text | same |
| | More alignment (`⋯`: Do not wrap, Shrink to fit, Do not shrink) | same overflow menu |
| | Number format select (132px, leading format glyph) | same (`OfficeSelect` + prefix slot) |
| | Cell borders (icon + colour bar; edge/group presets, border colour) | same trigger and presets; colour submenu uses preset swatches |
| | Merge & Center split button (icon + label ≥lg + chevron) | same split button and menu (Merge & Center, Merge Across, Merge Cells, Unmerge) |
| | Insert pivot table, Pivot fields | buttons render; clicks emit `pivot(insert|fields)`. Pivot authoring itself remains `not planned` for 0.8/0.9 (`docs/design/viewer-editor-architecture.md`) |
| | Add sheet, Remove active sheet, active sheet select (150px) | same, own flex line |
| | Zoom out, 84px zoom select, zoom in | same (`XlsxZoomCluster preset="editor"`) |
| Formula row (41px + 1px rule) | one 32px bordered group: 92px name box, `fx` 36px, flex input; `px-2 py-1` row, `border-t` | same structure; fields are 30px inside the 1px group border and cannot paint over the header band |
| Body | grid + sheet tabs | same |
| Status bar | none | **none** |

### Extras (never in the resting default region)

The lean row carries no clipboard, row/column structure, authoring, page setup,
name manager, number-format dialog or read-only switch. They stay in the
upstream `⋯` overflow (the upstream editor has one) in this order: page setup /
name manager / number format, clipboard, rows and columns, authoring, print
preview / page breaks. The demo page keeps its own read-only switch in the host
header.

### States covered

- Default, hover, focus and disabled/empty for both routes.
- App bar and `⋯` menu open; border, alignment, merge, number-format and sheet
  menus open; number-format and page-setup dialogs open.
- Light and dark at `1440x900` and `390x844` (plus the harness' `768x1024`).
- Formula and header-band geometry: both routes expose a 24px column-header
  canvas; the editor formula row is 42px including its closing rule and its
  fields stay inside the group.

## 3. Geometry decisions

- Sheet tabs are the upstream segmented control: `bg-muted` track, 2px padding,
  white active pill (`bg-background shadow-sm/5`, `dark:bg-input`), grey inactive
  labels, 32px triggers at `>=640px`.
- The editor format row, pivot cluster, sheet cluster and zoom cluster are
  direct flex children with upstream's `gap-2`; the line breaks are the same
  natural wraps as the pinned reference (pivot + sheet share row 3 at 390,
  zoom drops to row 4).
- The demo page now scopes its generic `.page` control styles away from
  `.product-region`, sets the reference host font (Geist Variable) and the
  reference card height (704/628 outer; 702/640 inner surface), and uses
  `overflow: clip` so focus cannot scroll the product surface.
- Grid dark palette follows the reference: body `#0f0f10`, header band and row
  header `#18181b`, gridline `#27272a`, gridline rules on a half-pixel back-off.

## 4. Evidence

- Route captures: `docs/assets/visual-audit/242/xlsx/`
  (`<route>-<theme>-<viewport>-{reference,before,after,diff-before,diff-after}.webp`).
  Pixel diff against the pinned reference route:

  | Route / viewport / theme | Before | After |
  |---|---|---|
  | `/xlsx-viewer` 1440 light | 38.27% | 6.28% |
  | `/xlsx-viewer` 1440 dark | 91.18% | 10.90% |
  | `/xlsx-viewer` 390 light | 38.15% | 6.84% |
  | `/xlsx-editor` 1440 light | 19.10% | 6.25% |
  | `/xlsx-editor` 1440 dark | 82.31% | 11.53% |
  | `/xlsx-editor` 390 light | 33.86% | 9.02% |

  The remaining delta is canvas text/gridline rasterisation; all landmarks land
  on the same offsets at 1440.
- Geometry: `output/xlsx-chrome/summary.json` (`editorGeometry`): header band
  24px, formula row 42px total, fields 30px with no host shadow.
- Component gates: xlsx unit 289/289, xlsx component 502/502, style guard
  0 new, icon policy PASS, `pnpm build` clean.
- Blackbox coverage after #242: workflows that drive the formula bar, format
  row, undo or the read-only ribbon now target `#/xlsx-editor` (the same page
  component with editor chrome); viewer-only checks stay on `#/xlsx-viewer`.
  The editor app-bar overflow exposes Search so those workflows keep the same
  capability without adding a resting control upstream does not have.
- L1 `xlsx-sheet-tabs` remains 24/24: the production component already matched
  the segmented reference; the route divergence came from the demo host's
  `.page` control rule, so no baseline recapture was needed (evidence above
  shows the route now paints the same segmented control).

## 5. Editor residual pass

- The format row now renders the upstream pivot command group after Merge &
  Center (`Insert pivot table`, `Pivot fields`); the editor re-emits them as the
  host-owned `pivot` event.
- Formula placeholder copy is the upstream `Select a cell, then enter a value or
  formula`; the editor input uses 72% of `--office-muted-foreground`, matching
  the reference's `placeholder:text-muted-foreground`.
- At 390 the editor keeps the reference's 508px grid minimum, so the tab strip
  starts at y=861 and stays clipped by the 626px card. The editor does not
  improve on the reference by revealing the tabs.
- Card top to first control is 8.5px on both the subject and the reference; the
  current master has no blank top band. The chrome suite now asserts the offset
  so a future wrapper cannot add one.
- Canvas gridlines are painted after cell fills at the reference's `floor(boundary) - 1`
  row/column, with the reference colours (`#e4e4e7` light, `#272728` dark). This
  removes the 1px half-covered line that dominated the old diff.
- The formula row uses the reference backgrounds (`--office-background` row,
  `#101010` group), no group shadow, asymmetric `#2f2f2f`/`#222222` dark borders,
  and the exact 91px name box / 1px input inset.
- The vertical alignment toggles start off when the active cell has no explicit
  vertical style, matching the reference instead of marking "bottom" active.
- Merge & Center now uses the upstream `text-xs font-medium` metrics
  (12px/16px, weight 500, normal letter spacing). The DOM label goes from
  102x20 to 91x16, exactly the reference's 91x16; the 129x28 split button and
  chevron position stay unchanged.
- The disabled formula input keeps `opacity: 1` inside editor chrome. The demo
  host's `input:disabled { opacity: 0.5 }` was dimming the placeholder; pixel
  contrast now matches exactly: light darkest 146 (was 200), dark lightest 97
  (was 56), with the same computed `0.72` muted token in both themes.
- The row-header gutter uses `#E4E4E7` light and `#2F2F32` dark (was
  `#D4D4D8`/`#27272A`), matching the reference canvas pixels
  `[228,228,231]` / `[47,47,50]`.
- Residual 1440 diff after this pass: light 2.80%, dark 6.31%. By band:
  app bar 0.07/0.10%, format row 3.47/3.22%, formula row 4.39/4.13%, grid
  3.08/8.48%, tabs 0.12/0.15%. The top blocks are glyph antialiasing and grid
  text; 3.65% of dark pixels differ by at most 2/255 at cell row edges (subpixel
  fill), and only 0.86% of either theme differs by more than 32/255. No layout
  landmarks or control offsets remain different at 1440.
- Evidence: `docs/assets/visual-audit/242/xlsx-residual/` and
  `output/xlsx-chrome/summary.json`.

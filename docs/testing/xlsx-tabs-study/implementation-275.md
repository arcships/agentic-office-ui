# XLSX sheet tabs implementation report (issue #275)

Status: **implemented.** Branch `feat/275-xlsx-tabs`, base `3a9f93b7` (the
merged #273 study). Product scope: `XlsxViewer`, `XlsxSheetTabs`,
`useXlsxViewerThumbnails`, plus the tabs study route and fixtures.

## 1. Required items

| Requirement | Implementation | Evidence |
|---|---|---|
| One-sheet default matches upstream `null` | `XlsxSheetTabs` renders nothing when `tabs.length <= 1`; `XlsxViewer` mirrors the guard. `showSingleSheetTabs` is the host opt-in. | one-sheet viewer test: no tablist by default, one tab with opt-in |
| Active-end transient horizontal scrollbar | custom 6 px overlay at the scroll area's bottom, 4 px inset, `foreground/20` thumb; shown on scroll and hidden after 320 ms. `showScrollbar=false` opts out. | `active-end` **0.00 % / 6-6**, `scrolled` **0.00 % / 6-6** |
| Verify preview with a real workbook | study `preview` state now loads `xlsx-tabs-preview.xlsx` through the production controller; card is 220 × 140.71875, trimmed to the used range, and uses the dark palette. | **6/6 same size**; reference card 220 × 140.71875 |
| Extensions stay host-side/non-default | `enableSheetManagement` (default false) gates drag/reorder, tab context menu, double-click rename and hidden-sheet unhide. `showSheetActions` remains the separate add/remove + prev/next opt-in. | viewer test: default wrappers are not draggable; opt-in enables drag |

### One-sheet rule

Before: a single-sheet workbook rendered a 57 px strip with one active tab.
After: `XlsxSheetTabs` returns no DOM for one tab, matching
`WorkbookSheetTabsInner` (`if (sheets.length <= 1) return null`). Hosts that
want the old one-tab row pass `showSingleSheetTabs`.

### Transient scrollbar

The old strip hid all scrollbars. The replacement mirrors the upstream
ScrollArea bar without changing layout:

- 6 px tall, 4 px inset from the viewport edges, thumb width/offset computed
  from `clientWidth` / `scrollWidth` / `scrollLeft`;
- rendered only while a scroll is active and for 320 ms afterwards, so
  `active-end` shows it at the 250 ms capture point and `scrolled` is settled
  again at 500 ms;
- dark mode uses the foreground token at 20 %, like `bg-foreground/20`;
- `showScrollbar=false` restores the old hidden behavior for hosts that want it.

### Preview

The subject study route previously used the chrome-only fake controller, so the
preview card could not render. The `preview` state now uses the production
`useXlsxViewerController` with a real three-sheet fixture. The card uses:

- width 220 px, inner 11:7 media area, 1 px border and the 12 px gap above the
  tab; measured **220 × 140.71875**, exactly the reference card;
- `trimToUsedRange` for thumbnails (the production default keeps its previous
  padded preview for other consumers), one default-height row of bottom inset,
  and the reference 3 px/2 px table offset; this gives the same A–D/rows 1–8
  crop and 596:376-like source aspect as the reference;
- cell styles resolved from the worksheet or row/column/cell style ids, with
  the table-style merge applied before painting: fill/background, font colour,
  bold/italic weight and currency/number bold runs;
- sheet-state row/column sizes (70.67 × 20 here) instead of the worksheet
  default 80 × 24, which was shrinking the whole preview;
- dark thumbnail palette (`#0f0f10` surface, `#18181b` headers, light cell
  text) so dark mode no longer paints a white sheet.

## 2. Before → after

Pixel values are CSS px at DPR 2; the capture clip is the strip plus preview or
menu when present.

| State | Before | After |
|---|---:|---:|
| default / active / hover / focus / overflow | 0.00 % | **0.00 % (6/6)** |
| active-end | 1.43–1.53 desktop / 0.33–0.35 mobile | **0.00 % (6/6)** |
| scrolled | 0.00 % | **0.00 % (6/6)** |
| one-sheet | 57 px strip, one tab | **no strip** (opt-in available) |
| preview | subject N/A | **6/6 same size**, 220 × 140.71875 card |
| preview changed px | 2.38 % / 3.15 % desktop, 7.25 % / 6.30 % mobile | **2.02 % / 3.05 % desktop, 6.00 % / 5.95 % mobile** |
| management extensions | drag/context/rename/hidden on by default | **off by default**; opt-in only |

The preview card geometry, crop, fills, header/font weights and palette now
match. The remaining preview residual is subpixel rasterization of the canvas
text and the exact table inset (2.02 %/3.05 % desktop, 6.00 %/5.95 % mobile
changed pixels); the card is 6/6 same-size and the thumbnails show the same
header fill, bold currency values and used-range crop.

## 3. State matrix

- 162 captures: 14 states × 6 viewport/theme/touch combinations;
- reference 8 states, subject 13, spec 6;
- subject N/A: `single-sheet` (now no strip, matching the reference);
- reference N/A: `drag`, `actions`, `hidden`, `single-sheet`, `context-menu`,
  `read-only`;
- preview is now captured on both sides.

Core and boundary states are pixel-identical where the reference has a
counterpart: default, active, hover, focus, overflow, scrolled and active-end
are all **6/6 same size at 0.00 % changed pixels**.

## 4. API decisions

- `showSingleSheetTabs` defaults `false`; `showSheetTabs=false` still removes
  the strip entirely.
- `showScrollbar` defaults `true`; the native scrollbar stays hidden so the
  overlay is the only bar.
- `enableSheetManagement` defaults `false`; `showSheetActions` is orthogonal and
  only controls prev/next and add/remove.
- `useXlsxViewerThumbnails` gained `trimToUsedRange` and `isDark`; the XLSX
  strip passes both, other consumers keep the previous padded/light behavior.

## 5. Verification

```bash
pnpm --filter @arcships/vue-xlsx typecheck
pnpm --filter @arcships/vue-ui build
pnpm --filter @arcships/vue-xlsx build
node --test tests/component/xlsx-*.test.mjs        # 505 pass
node --test tests/component/xlsx-sheet-tabs.test.mjs \
  tests/component/xlsx-viewer-tab-surface.test.mjs # one-sheet/management cases
node --test tests/unit/vue-ui-*.test.mjs tests/unit/xlsx-*.test.mjs  # 321 pass
pnpm lint:style                                      # 0 new
pnpm test:docs                                       # pass
node tools/tabs-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
node tools/tabs-study/compare.mjs
```

Fixtures: `tools/vue-reference/public/fixtures/xlsx-tabs-preview.xlsx` (the
three-sheet `xlsx-editor-study.xlsx` copied into the subject harness).

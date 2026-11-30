# DOCX editor chrome implementation — #279

Branch `feat/279-docx-chrome`, worktree `/tmp/b279`, base `5a81f081`. Implements
the #277 learning spec for the `DocxEditor` chrome.

## Changes

### App bar

- 44 px single row at every width; trailing actions overflow/clip like the
  reference instead of wrapping to a second row.
- Static page label is **112 × 20** (`min-w-28`, 20 px leading).
- Trailing actions use 8 px gaps and the reference separators; at 390 they
  start at the reference x and clip Import/Download.
- Theme button follows the shell theme (sun in dark) and `isDark` now drives
  `controller.documentTheme`.
- Tracked changes uses `FileDiffIcon`, comments uses `Comment01Icon` and the
  “Show comments” label, read-only uses `EditOffIcon`.
- Read-only no longer disables Import; only an active import does.

### Formatting row

- Reference order: undo/redo → style → font → size → spacing → six font
  toggles → text color/highlight/link → alignment → lists → Borders → insert
  image/table/columns → zoom.
- Widths: style 136, font 156, size 86, spacing 94, zoom 84, Borders 87,
  columns label 28 px high.
- Font toggles use Hugeicons; Bold exposes a focus tooltip with the reference
  placement.
- Borders is an icon + “Borders” trigger with a 224 × 421 checkbox menu. The
  checked row comes from the item's `checked` value (Reka's indicator context
  rendered an empty span) and the long labels use the reference `Border` suffix.
- Highlight opens a 176 × 215 menu with colour swatches and a checked “No
  highlight” row; text colour opens the 554 × 242 OKLCH ColorPicker panel.
- 390 wraps to **44 + 289 = 333**; coarse pointers keep 32 px visuals with an
  invisible 44 px hit rectangle.

### Page centring

The paper wrapper now also corrects for a min-width spacer wider than the
viewport. At 390 the 816 px paper centres on the 342 px stage at **x=-213**
(reference), instead of starting at +40.

### Host-owned surfaces

These are non-default and opt-in from the host:

| Prop | Surface |
|---|---|
| `show-style-preview` | paragraph style preview card |
| `show-page-setup` | page setup button + dialog |
| `show-find` | find bar + `Ctrl/Cmd+F` |
| `show-comment-tools` | new comment button |
| `show-list-depth` | indent/outdent buttons |
| `show-column-controls` | section-columns select (default is the static “1 col” label) |

The study route enables them per state; `apps/demo` opts in so existing demo
behaviour remains available.

## Open-state parity

All reference Select/menu/ColorPicker states are page-rendered. Measured
bounding boxes at 1440 / 390:

| State | Reference | Subject |
|---|---|---|
| style-open | 212×789 | 212×789 |
| style card | 262×143 | 262×143 |
| style-preview card | 262×127 | 262×127 |
| font-open | 166×186 / 182×208 | 166×186 / 182×208 |
| size-open | 93×402 / 99×458 | 93×402 / 99×458 |
| spacing-open | 94×206 / 94×234 | 94×206 / 94×234 |
| zoom-open | 96×262 / 103×298 | 96×262 / 103×298 |
| highlight-open | 176×215 / 176×243 | 176×215 / 176×243 |
| border-open | 224×421 / 224×525 | 224×421 / 224×525 |
| text-color-open | 554×242 / 380×242 | 554×242 / 380×242 |

The 390 style card flips below the hovered item and left of the popup, matching
the reference (x=62).

## After metrics

180 captures: 14 reference states + 16 subject states × 1440/390/touch ×
light/dark. Every paired state is **6/6 same size**.

| State | Before median | After median |
|---|---:|---:|
| default | 2.22 % | **0.78 %** |
| focus | 2.37 % | **0.84 %** |
| read-only | 1.70 % | **0.93 %** |
| comments | 2.25 % | **0.79 %** |
| tracked | 2.08 % | **1.04 %** |
| style-preview | different surface | **3.84 %** (same size) |
| style-open | subject N/A | **3.43 %** |
| font-open | subject N/A | **1.21 %** |
| size-open | subject N/A | **4.98 %** |
| spacing-open | subject N/A | **2.27 %** |
| zoom-open | subject N/A | **5.52 %** |
| highlight-open | subject N/A | **3.41 %** |
| border-open | subject N/A | **5.28 %** |
| text-color-open | subject N/A | **1.07 %** |

Core states are inside the simplified spec's 0.75–2.12 % range. Open-state
percentages include the document body in the enlarged clip union; the upstream
editor and the production renderer use structurally different header/footer
and annotation DOM, so those residuals are **not chrome-only icon AA**. The
production paragraph-style list also has 36 styles vs the reference's 50. The
popup boxes, checked rows and card placement match.

## Verification

```bash
pnpm --filter @arcships/office-interaction build
pnpm --filter @arcships/vue-ui build
pnpm --filter @arcships/vue-docx typecheck && pnpm --filter @arcships/vue-docx build
node --test tests/component/docx-*.test.mjs      # 450 pass
node --test tests/unit/*.test.mjs               # 1202 pass (Node suites)
pnpm lint:style
pnpm test:docs
```

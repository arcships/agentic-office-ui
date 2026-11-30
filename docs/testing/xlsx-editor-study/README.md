# XLSX editor chrome study (issue #269)

First slice of the XLSX editor learning phase: **the editor chrome**, meaning
the 44 px app bar, the wrapped format row, and the 41 px formula row. The grid,
sheet tabs, dialogs and authoring surfaces are outside this slice.

This directory is study tooling. It does not change the demo or any product
component.

## What is here

| Path | Purpose |
|---|---|
| `capture.mjs` | serves the two study routes, drives the chrome states, writes screenshots + runtime evidence |
| `compare.mjs` | pairs reference/subject/spec and writes `captures/gap-report.json` / `comparison.md` |
| `spec/index.html` | simplified plain-HTML chrome prototype |
| `spec/icons.svg` | Hugeicons sprite used by the prototype (MIT, generated from the pinned icon package) |
| `../../docs/testing/xlsx-editor-learning-269.md` | corpus, passes, state graph, rejected assumptions, unknowns |
| `../../docs/testing/xlsx-editor-study/spec.md` | semantic tree, constraints, tokens, states |
| `../../docs/testing/xlsx-editor-study/gap-report.md` | subject findings and old-audit comparison |
| `../../docs/testing/xlsx-editor-study/captures/` | 186 state captures + comparison sheets + logs |

## Study routes

```text
tools/extend-reference/xlsx-editor-study.html?theme=light
tools/vue-reference/xlsx-editor-study.html?state=default&theme=light
```

- Reference: mounts the full upstream `XlsxEditorPreview` (real workbook) and
  captures only the chrome.
- Subject: mounts the production `XlsxToolbar` (editor variant),
  `XlsxEditorRibbon` and `XlsxFormulaBar` with a chrome-only controller; the
  grid is intentionally absent so the slice is exactly chrome.
- Spec: plain HTML at `tools/xlsx-study/spec/index.html`; served from the repo
  root by the capture script.

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

## Capture

```bash
node tools/xlsx-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

- `390x844:touch` uses `hasTouch` + `isMobile` so `@media (pointer: coarse)`
  applies; `390x844` is narrow desktop-pointer.
- Reference preparation clicks cell A2 so the formula/name box and style
  controls have a live selection; the click is outside the captured clip.
- Menu states are opened by `aria-label` (reference and subject use the same
  English labels); the subject color inputs and native zoom select are marked
  N/A because they do not open an in-page popup.
- The capture log records row boxes/styles, active toggles, popup boxes and
  menu-item text/height/icon counts.

Playwright is resolved from `PLAYWRIGHT_MODULE` or the mise install at
`~/.local/share/mise/installs/playwright/latest/node_modules/playwright`.

## Compare

```bash
node tools/xlsx-study/compare.mjs
```

Writes `captures/comparison.md`, `captures/gap-report.json`, and side-by-side
PNGs under `captures/compare/reference-subject` and `reference-spec`. RMSE is
reported only when the dimensions match; a missing value is a layout
divergence.

## State ids

`default`, `bold-active`, `center-active`, `appbar-menu`,
`font-family-open`, `font-size-open`, `number-format-open`,
`sheet-select-open`, `merge-menu-open`, `border-menu-open`,
`border-color-open`, `alignment-menu-open`, `text-color-open`,
`fill-color-open`, `formula-focus`.

Subject N/A: `text-color-open`, `fill-color-open` (native `<input type=color>`
has no in-page panel). Spec only implements `default`, `bold-active` and
`center-active`.

## Limitations

- The reference capture ends at the formula row; grid/tabs are excluded.
- Menu opening is pointer-driven; keyboard menu navigation is covered by the
  existing component suite, not by these screenshots.
- The subject controller is a chrome-only fixture, not a loaded workbook; cell
  style state is supplied by the fixture (`bold-active` / `center-active`).
- Captures freeze animations; starting/ending frames are not reviewed.
- The color-picker and native zoom-select open states are not visually
  comparable; see the unknown registry.

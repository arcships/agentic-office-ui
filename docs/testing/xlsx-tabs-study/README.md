# XLSX sheet tabs study (issue #273)

Phase 1, second XLSX slice: **sheet tabs**. Reference is the upstream
`WorkbookSheetTabs` in `xlsx-viewer.tsx`; subject is the production
`XlsxSheetTabs.vue`.

This directory is study tooling. It does not change the demo or any product
component.

## What is here

| Path | Purpose |
|---|---|
| `capture.mjs` | serves reference/subject/spec, drives the tab states, writes screenshots + runtime evidence |
| `compare.mjs` | pairs reference/subject/spec and writes `captures/gap-report.json` / `comparison.md` |
| `spec/index.html` | simplified plain-HTML tab-strip prototype |
| `../../docs/testing/xlsx-tabs-learning-273.md` | corpus, passes, state graph, old-audit comparison, unknowns |
| `../../docs/testing/xlsx-tabs-study/spec.md` | semantic tree, constraints, tokens, states |
| `../../docs/testing/xlsx-tabs-study/gap-report.md` | subject findings and old-audit comparison |
| `../../docs/testing/xlsx-tabs-study/implementation-275.md` | product implementation report for #275 |
| `../../docs/testing/xlsx-tabs-study/captures/` | 162 captures + comparison sheets + logs |

## Routes

```text
tools/extend-reference/xlsx-tabs-study.html?theme=light
tools/vue-reference/xlsx-tabs-study.html?state=default&theme=light
tools/tabs-study/spec/index.html?state=default&theme=light
```

- Reference mounts the full `XlsxEditorPreview` so `WorkbookSheetTabs` receives
  the real workbook. `doc=overflow` selects the 15-sheet fixture.
- Subject mounts the production `XlsxSheetTabs` with a tabs-only controller.
  `state` selects active-end, overflow, scrolled, drag, actions, hidden,
  single-sheet, context-menu or read-only.
- Spec is plain HTML/CSS served from the `tools` root so `@fontsource` resolves.

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

## Capture

```bash
node tools/tabs-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

State ids: `default`, `active`, `active-end`, `hover`, `preview`, `focus`,
`overflow`, `scrolled`, `drag`, `actions`, `hidden`, `single-sheet`,
`context-menu`, `read-only`.

Reference N/A: `drag`, `actions`, `hidden`, `single-sheet`, `context-menu`,
`read-only` (upstream has no such UI; a one-sheet workbook renders no strip).
Subject N/A: `single-sheet` (the strip now returns `null` for one sheet, matching the reference). The `preview` state uses a real three-sheet workbook.
Spec: `default`, `active`, `hover`, `focus`, `overflow`, `scrolled`.

The capture scrolls the strip into view before clipping; the reference strip
sits below the editor body at 390. Captures use DPR 2 and hide animations.

## Compare

```bash
node tools/tabs-study/compare.mjs
```

Writes `captures/comparison.md`, `captures/gap-report.json`, and side-by-side
PNGs under `captures/compare/reference-subject` and `reference-spec`.

## Fixtures

- `tools/extend-reference/public/fixtures/xlsx-editor-study.xlsx` — 3 sheets.
- `tools/extend-reference/public/fixtures/xlsx-tabs-overflow.xlsx` — 15 sheets;
  generated with SheetJS for the overflow/scroll states.
- `tools/vue-reference/public/fixtures/xlsx-tabs-preview.xlsx` — the three-sheet
  workbook used by the subject `preview` state with the production controller.

## Limitations

- The management states still use the chrome-only controller; the `preview`
  state mounts the production controller and a real workbook.
- Drag is driven with synthetic `DragEvent`s, not a real pointer drag.
- The transient scrollbar is captured at the same 250 ms point as the reference;
  `active-end` and the settled `scrolled` state are both pixel-identical.
- Reference has no add/remove, hidden-tab, rename, drag or context-menu UI;
  those subject states have no reference counterpart.
- Chartsheet tabs, inline rename/error and the Unhide submenu are modelled in
  source/tests but not captured visually.
- Keyboard menu navigation is covered by component tests, not screenshots.

# PDF editor chrome study (issue #285)

Phase 2 PDF slice: **toolbar, ribbon/modes, panels, menus, search, page edit,
dialogs and zoom**. Reference is upstream `pdf-editor.tsx` / `PDFEditor`;
subject is `PdfEditor.vue`.

Study only. No product implementation.

## Artifacts

| Path | Purpose |
|---|---|
| `capture.mjs` | serves reference/subject/spec, drives 14 states, writes screenshots + runtime evidence |
| `compare.mjs` | pairs reference/subject/spec; writes `captures/gap-report.json` / `comparison.md` |
| `spec/index.html` | simplified toolbar + ribbon prototype (default/focus/mode-view) |
| `../../docs/testing/pdf-editor-learning-285.md` | corpus, passes, state graph, old-audit report, unknowns |
| `../../docs/testing/pdf-editor-study/spec.md` | semantic tree, constraints, states, subject mapping |
| `../../docs/testing/pdf-editor-study/gap-report.md` | measured deltas and old-audit gaps |
| `../../docs/testing/pdf-editor-study/captures/` | 180 captures + comparison sheets + logs |

## Routes

```text
tools/extend-reference/pdf-editor-study.html?theme=light
tools/vue-reference/pdf-editor-study.html?state=default&theme=light
tools/pdf-chrome/spec/index.html?state=default&theme=light
```

- Reference: `PDFEditor` with `sample.pdf`, `defaultMode="annotate"`,
  `defaultZoom="fit-width"`, 1200×720.
- Subject: production `PdfEditor` with the same fixture bytes, 1200×720.
- Spec: static toolbar + ribbon at 1200.

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

The subject route uses the production `PdfEditor` directly. PDFium is emitted by
the existing Vue reference WASM plugin.

## Capture

```bash
node tools/pdf-chrome/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

States: `default`, `focus`, `left-open`, `right-open`, `search-open`,
`more-open`, `zoom-open`, `page-edit`, `properties-dialog`,
`shortcuts-dialog`, `mode-view`, `mode-sign`, `mode-forms`, `mode-redact`.

- Reference: 14 states.
- Subject: 13 (`zoom-open` is a native select, not capturable).
- Spec: `default`, `focus`, `mode-view`.
- Focus is keyboard Tab to the Pages sidebar.
- Panels are opened from the Pages/Details toolbar buttons.
- Dialogs are opened from the More menu.

## Compare

```bash
node tools/pdf-chrome/compare.mjs
```

Writes `captures/comparison.md`, `captures/gap-report.json`, and side-by-side
PNGs for paired states.

## Fixture

`tools/extend-reference/public/fixtures/sample.pdf` and
`tools/vue-reference/public/samples/sample.pdf` — same bytes, 4652 bytes,
4 pages.

## Limitations

- Subject `zoom-open` is a native `<select>`; no page popup exists. Declared
  unknown / not applicable.
- Subject `search-open` and `more-open` are clipped by the toolbar viewport:
  captures show the ribbon where the popup should be. This is a finding.
- Dialogs are not pixel-paired: the subject uses a 420 px card over a backdrop; reference cards are 512 / 448 wide.
- Right panel at 390 differs by 1 px in clip width, so pixel comparison pairs
  desktop only.
- Toolbar hover, selection/annotation menus, print/security/signature/capture
  dialogs and fullscreen are not captured. Explicit unknowns.
- Disabled/loading states are not captured; the matrix waits for ready.
- The spec covers the closed toolbar/ribbon and view mode only; panels,
  popovers, dialogs and Sign/Forms modes are reference-harness states.

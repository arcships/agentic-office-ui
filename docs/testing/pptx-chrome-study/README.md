# PPTX viewer chrome study (issue #281)

Phase 2 PPTX slice: **viewer toolbar, zoom menu, thumbnail rail, notes,
sorter/present entry and menus**. Reference is the upstream `PptxToolbar` and
thumbnail rail in `pptx-viewer.tsx`; subject is `PptxViewer` /
`PptxViewerToolbar` / `PptxThumbnail`.

Study tooling only. No product implementation.

## What is here

| Path | Purpose |
|---|---|
| `capture.mjs` | serves reference/subject/spec, drives 9 states, writes screenshots + runtime evidence |
| `compare.mjs` | pairs reference/subject/spec and writes `captures/gap-report.json` / `comparison.md` |
| `spec/index.html` | simplified toolbar + focus prototype |
| `../../docs/testing/pptx-chrome-learning-281.md` | corpus, passes, state graph, old-audit report, unknowns |
| `../../docs/testing/pptx-chrome-study/spec.md` | semantic tree, constraints, states, subject mapping |
| `../../docs/testing/pptx-chrome-study/gap-report.md` | measured deltas, old-audit gaps |
| `../../docs/testing/pptx-chrome-study/implementation-283.md` | #283 product implementation and after-metrics |
| `../../docs/testing/pptx-chrome-study/captures/` | 102 captures + comparison sheets + logs |

## Routes

```text
tools/extend-reference/pptx-viewer-study.html?theme=light
tools/vue-reference/pptx-viewer-study.html?state=default&theme=light
tools/pptx-chrome/spec/index.html?state=default&theme=light
```

- Reference mounts `PptxViewerPreview` with the same 3-slide fixture, sidebar
  closed, download/upload enabled so the actions trigger exists.
- Subject mounts production `PptxViewer` with the same fixture bytes.
- Spec is the simplified upstream toolbar at 1200 px.

The production component now defaults the rail closed and the actions menu to
Download/Upload only. Notes, sorter, present, fullscreen and search are host
opt-ins; the study route enables just the extension required by a state.

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

The subject harness aliases `@arcships/pptx-core` (and `/browser`) to source,
extends the `@arcships/vue-ui` shim with `OfficeSpinner` /
`isInteractiveViewerTarget`, and imports `packages/vue-pptx/src/style.css`.

## Capture

```bash
node tools/pptx-chrome/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

States: `default`, `focus`, `zoom-open`, `actions-open`, `sidebar-open`,
`slide-edit`, `notes`, `sorter`, `present`.

- Reference: 6 states (`notes`, `sorter`, `present` have no upstream layout).
- Subject: 9 states.
- Spec: `default`, `focus`.

Focus is reached by keyboard Tab (reference once, subject twice to skip the
focusable viewer root). `slide-edit` clicks the slide-number control. Notes,
sorter and present are opened through the subject actions menu.

## Compare

```bash
node tools/pptx-chrome/compare.mjs
```

Writes `captures/comparison.md`, `captures/gap-report.json`, and side-by-side
PNGs under `captures/compare/reference-subject` / `reference-spec`.

## Fixtures

- `tools/extend-reference/public/fixtures/pptx-viewer.pptx` — 3 slides.
- `tools/vue-reference/public/fixtures/pptx-viewer.pptx` — same bytes.

## Limitations

- No upstream presenter, sorter or notes layout exists; those subject states
  are captured without a reference.
- The subject actions menu has six commands; the reference menu has only
  Download/Upload. The menus therefore do not pair by size.
- The upstream viewer has no modal dialog. The subject link context menu is not
  captured (unknown); the actions menu is the captured menu.
- Open Select/Dropdown popups are page-rendered; native OS menus do not exist in
  this slice.
- Touch is Chromium `hasTouch`; subject coarse-pointer CSS grows visual controls
  to 44 px, reference keeps 32 px with invisible hit-target pseudo-elements.
- Toolbar hover is **not captured**; explicit unknown.
- `search-open` is **not captured** (subject-only bar, no reference); explicit unknown.
- `disabled/loading` viewer is **not captured** (matrix waits for ready; loading is pre-chrome); explicit unknown.
- The simplified spec covers the closed toolbar and focus only; open menus and
  the thumbnail rail are reference-harness states, not prototyped.

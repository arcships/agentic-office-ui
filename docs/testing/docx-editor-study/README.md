# DOCX editor chrome study (issue #277)

Phase 2, DOCX slice: **editor app bar, formatting row, page/zoom controls,
reference popups and subject dialogs**. Reference is the upstream
`DocxEditorToolbar` in `docx-editor.tsx`; subject is `DocxToolbar.vue` inside
`DocxEditor.vue`.

Study tooling only. No product implementation.

## What is here

| Path | Purpose |
|---|---|
| `capture.mjs` | serves reference/subject/spec, drives 16 states, writes screenshots + runtime evidence |
| `compare.mjs` | pairs reference/subject/spec and writes `captures/gap-report.json` / `comparison.md` |
| `spec/index.html` | simplified plain-HTML app bar + formatting row prototype |
| `../../docs/testing/docx-editor-learning-277.md` | corpus, passes, state graph, old-audit report, unknowns |
| `../../docs/testing/docx-editor-study/spec.md` | semantic tree, constraints, states, subject mapping |
| `../../docs/testing/docx-editor-study/gap-report.md` | measured deltas, old-audit gaps |
| `../../docs/testing/docx-editor-study/implementation-279.md` | #279 product implementation and after-metrics |
| `../../docs/testing/docx-editor-study/captures/` | 150 captures + comparison sheets + logs |

## Routes

```text
tools/extend-reference/docx-editor-study.html?theme=light
tools/vue-reference/docx-editor-study.html?state=default&theme=light
tools/docx-study/spec/index.html?state=default&theme=light
```

- Reference mounts the full `DocxEditorPreview` on `/fixtures/docx-viewer.docx`
  (9 pages) or `?doc=review` on `review-threads.docx`.
- Subject mounts the production `DocxEditor` with the same fixture; `state`
  selects read-only, comments, tracked, page-setup, find or style-preview.
- Spec is the simplified 1200-wide reference chrome.

## Build

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
```

The subject harness aliases `@arcships/docx-core` to source and extends the
existing `@arcships/vue-ui` shim with `OfficeLiveStatus` and
`resolveOfficeMenuKeyCommand`.

## Capture

```bash
node tools/docx-study/capture.mjs \
  --app reference,subject,spec \
  --viewports 1440x900,390x844,390x844:touch \
  --themes light,dark
```

States: `default`, `focus`, `style-open`, `style-preview`, `font-open`,
`size-open`, `spacing-open`, `zoom-open`, `highlight-open`, `border-open`,
`text-color-open`, `read-only`, `comments`, `tracked`, `page-setup-dialog`,
`find-open`.

- Reference: 14 states (no `page-setup-dialog`, no `find-open`).
- Subject: all 16 states; the Select/menu/ColorPicker surfaces are page-rendered
  since #279, and page setup/find/style preview are host opt-ins.
- Spec: 3 states (`default`, `focus`, `read-only`).

The host page's `DocxEditorPage` extras (Find, Display for review, Accept/Reject
all, New, read-only toggle, export-bytes fixture) are outside the editor stage
and are documented, not captured as reference chrome.

## Compare

```bash
node tools/docx-study/compare.mjs
```

Writes `captures/comparison.md`, `captures/gap-report.json`, and side-by-side
PNGs under `captures/compare/reference-subject` / `reference-spec`.

## Fixtures

- `tools/extend-reference/public/fixtures/docx-viewer.docx` — 9 pages.
- `tools/extend-reference/public/fixtures/review-threads.docx` — comments/tracked.
- `tools/extend-reference/public/fixtures/review-comments.docx` — comments.
- Same three files under `tools/vue-reference/public/fixtures/`.

## Limitations

- Subject Selects and color inputs are native; their open popups are not
  page-rendered and cannot be captured. Reference Select/Dropdown/ColorPicker
  popups are captured.
- Subject read-only is a prop; the reference toggles an internal state.
- Touch is Chromium `hasTouch`, not a real device; subject coarse-pointer CSS
  responds to it, reference hit-target pseudo-elements do not change layout.
- Toolbar hover states are **not captured**; this is an explicit unknown.
- The review fixture is 1 page; comments/tracked captures show the toolbar state,
  not the full annotation gutter.
- Link editor, import file picker and export download are not page-visible
  states; only their resting/read-only buttons are captured.
- Chartsheets and the inline find bar's replace actions are not separate states.

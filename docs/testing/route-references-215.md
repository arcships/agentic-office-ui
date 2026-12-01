# Route references — #215

Reference routes for L3 visual audits. All use the pinned upstream source at
`70fe70c6f1e1eee53954c6923f3d9f583557a57e` and the public MIT viewer packages.

## URLs

| Route | Reference URL | Subject URL |
|---|---|---|
| DOCX editor | `/route.html?route=docx-editor&theme={theme}&height=702&doc=/fixtures/docx-viewer.docx` | `/#/docx-editor?theme={theme}` |
| DOCX viewer | `/route.html?route=docx-viewer&theme={theme}&zoom=100&height=702&doc=/fixtures/docx-viewer.docx` | `/#/docx-viewer?theme={theme}` |
| PPTX viewer | `/route.html?route=pptx-viewer&theme={theme}&zoom=100&height=708&doc=/fixtures/pptx-viewer.pptx` | `/#/pptx-viewer?theme={theme}` |
| XLSX editor | `/route.html?route=xlsx-editor&theme={theme}&height=626&doc=/fixtures/xlsx-viewer.xlsx` | `/#/xlsx-editor?theme={theme}` |
| XLSX viewer | `/route.html?route=xlsx-viewer&theme={theme}&height=626&doc=/fixtures/xlsx-viewer.xlsx` | `/#/xlsx-viewer?theme={theme}` |

Reference ready selector / product region: `[data-slot="component-preview"]`.
Subject ready selectors / regions: `[data-testid="docx-viewer"]`,
`[data-testid="pptx-viewer"]`, `[data-testid="xlsx-viewer"]`. Wait for the
subject's document-ready state (`Document ready`, `Slides ready`, or a rendered
grid) before capture; the fixture is loaded through the page's own sample/file
input exactly as a user would.

## Fixtures

- `tools/extend-reference/public/fixtures/docx-viewer.docx` — copy of
  `apps/demo/public/samples/demo.docx`.
- `tools/extend-reference/public/fixtures/pptx-viewer.pptx` — copy of
  `apps/demo/public/samples/deck-structure.pptx`.
- `tools/extend-reference/public/fixtures/xlsx-viewer.xlsx` — copy of
  `apps/demo/public/samples/financial-model.xlsx`.
- `tools/extend-reference/public/fixtures/csv-viewer.csv` — the same sample
  text as `apps/demo/src/pages/CsvViewerPage.vue` (`sales-pipeline.csv`).

The reference and subject must be captured with the same fixture bytes, locale,
theme, zoom and viewport. The host box is the subject page's 24px/17px padding
and the viewer height shown above; the docs code/props scaffolding is excluded.

## Known composition differences to audit

These are intentionally not normalized by the reference:

- DOCX: subject page-number input vs upstream text; zoom select chrome.
- PPTX: subject thumbnail rail default; subject slide canvas margins/scale;
  toolbar overflow.
- XLSX: subject authoring ribbon/formula/status chrome vs upstream viewer
  `XlsxViewerPreview`, which has only the viewer toolbar.
- CSV: Glide canvas reference vs native Vue DOM grid (#309); compare structure/behaviour,
  not pixels (#178 ADR).
- File system / schema builder: @pierre/trees + dnd-kit/diffs references;
  structural/behavioural comparison only, no pixel gate.

Findings go through the #212 discovery -> issue -> fix -> post-fix verification
flow; this document only defines the reference inputs.

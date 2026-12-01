# SmartArt recon — reference behavior and corpus (issue #295)

Study only. No product code.

- Decision: [ADR-295](adr-295-smartart-renderer.md)
- Implemented model contract for #297: [smartart-model-296](../smartart-model-296.md)
- Renderer/harness for #297: [smartart-renderer-297](../smartart-renderer-297.md)
- Learning notes/corpus: [learning-295-smartart.md](learning-295-smartart.md)
- Evidence: `captures/` (64 screenshots + `capture-log.json`)

## Short answer

The pinned reference does **not** use `drawing1.xml` or a full layout engine for
the corpus. It ignores the 2 authored drawing shapes and renders 3 semantic
fallback nodes (`Plan`, `设计`, `Deliver`) as equal pale rounded boxes in a
linear row. The subject renders the 2 authored `drawing1.xml` shapes in blue and
teal. All four process/cycle/hierarchy/list variants collapse to the same
3-node linear reference row.

Recommended path: **semantic flat fallback renderer**, ~12–17 dev days.
A full layout engine is not justified for reference parity.

## Reference states captured

| Dimension | Values |
|---|---|
| surface | browse, thumbnail; present **not available upstream** |
| zoom | 50, 100, 200 |
| viewport | 1440×900, 390×844, 390×844 touch |
| theme | light, dark |
| fixtures | process, cycle, hierarchy, list, complete drawing |

- Reference: **29 captures** (browse 18, thumbnail 6, topology 5).
- Subject: **35 captures** (browse 18, thumbnail 6, present 6, topology 5).
- Total **64**; `capture-log.json` includes DOM node ids/text/rects/fills,
  slide/viewer boxes, presence of `Deliver`, image/SVG counts and aria snapshots.

## Routes

```text
tools/extend-reference/.../route.html?route=pptx-viewer&doc=/fixtures/smartart-process.pptx&zoom=100&height=708
tools/vue-reference/pptx-viewer-study.html?doc=smartart-process.pptx&theme=light
```

The reference route is the pinned `PptxViewerPreview` (React PPTX 0.5.0).
The subject route is production `PptxViewer` + `pptx-core`/`@aiden0z`.

## Build and capture

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
node tools/smartart-recon/capture.mjs --app reference,subject
```

## Fixtures

| Fixture | Bytes | sha | Purpose |
|---|---:|---|---|
| `smartart-process.pptx` | 15536 | `607afb320805` | linear process |
| `smartart-list.pptx` | 15531 | `ca348be17a8b` | root + 3 children |
| `smartart-cycle.pptx` | 15551 | `c5ce6914da14` | cycle layout + cycle connections |
| `smartart-hierarchy.pptx` | 15538 | `e43eb59c4784` | hierarchy layout + parent/children |
| `smartart-drawing-complete.pptx` | 15574 | `e76ba47d466b` | 3-shape authored drawing |

The first four start from the 3-point `data1.xml` and change topology/layout;
the complete-drawing fixture adds a third shape to `drawing1.xml`. All copies
live under `tools/extend-reference/public/fixtures` and
`tools/vue-reference/public/fixtures`.

## Limitations

- Present is not a reference surface; subject present is captured but the
  SmartArt text is white on the white stage (blank screenshot).
- 390 is horizontally clipped on both sides; no fit behavior is proven.
- The reference fallback is inferred from DOM/geometry; package source for the
  Rust parser is not vendored.
- Real PowerPoint SmartArt drawings may take a different reference branch.
- Text fitting, many-node overflow, connectors and nested hierarchies are not
  characterized.
- Drawer/thumbnail states are 100 % only.

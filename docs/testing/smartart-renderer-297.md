# SmartArt renderer and visual harness (#297)

Status: **implemented**. Parent: #257. Model: [smartart-model-296](smartart-model-296.md).
Recon/ADR: [smartart-study](smartart-study/README.md).

## Integration

- `pptx-core/src/browser/smartart-render.ts`
  - `smartArtModelsForSlide(files, slidePath)` builds the semantic model from
    `PptxFiles.slides`, `slideRels` and `diagramDrawings`.
  - `applyPptxSmartArt(root, models, slidePath)` branches before the pinned
    `diagramDrawings` group: for `source: "data"` it clears the group's authored
    children and renders the semantic row; for `source: "drawing"` it leaves the
    pinned group intact.
- `browser.ts`
  - browse/present `onSlideRendered`: apply SmartArt **before**
    `applyPptxObjectMarkers`, so a frame host created for a missing group still
    receives `data-pptx-object-key`.
  - `renderThumbnail`: wraps the renderer handle's `ready` promise and applies
    the same model to the thumbnail root.
  - models are cached per slide for the lifetime of one open document.

## Rendered contract

- Boxes come from `model.boxes[]` in slide-local CSS px; the frame host keeps
  the pinned group's position/size and the boxes are positioned relative to it.
- Style comes from `PPTX_SMARTART_FALLBACK_STYLE`:
  fill `#E8EEF8`, `1px solid #5273A8`, text `#172033`, radius 10%,
  `text-align:center`, Arial/Arimo + Noto CJK stack, 10.2pt (13.6px) runs,
  line-height 1.035, `11.9334px` horizontal / `9.44882px` vertical padding.
- Runs are painted in model order. `a:br` / paragraph newlines fall back to one
  plain span so line breaks are never dropped.
- No connectors, layout algorithms or `layout1`/`quickStyle1`/`colors1`
  geometry are read.
- `source: "drawing"` keeps the pinned drawing. If the renderer produced no
  group or an empty group, a labelled `SmartArt` placeholder is shown.
- `status: "placeholder"` renders `placeholderLabel` inside the frame and keeps
  the full semantic `label` on `aria-label`.
- Host markers: `data-pptx-smartart` (`row`/`placeholder`), `data-pptx-smartart-source`,
  `data-pptx-smartart-label`, `data-pptx-smartart-reason`; boxes expose
  `data-pptx-smartart-node` and `data-pptx-smartart-model-id`.

### 390 clip

The renderer never scales to the viewport. At 390 the slide remains 960px wide;
the first box stays at slide-local x 102.299 (absolute `41+102.299=143.299`) and
the stage clips the rest, matching the reference. Measured subject/reference at
390/100 are both 239×113 with relative x 102/344/586.

### Playback identities

The pinned SmartArt frame group remains the identity host
(`ppt/slides/slide2.xml|slide|shape:5`). SmartArt child/level targets are still
unsupported by the playback parser; the renderer exposes node order and model
IDs but does not invent child object keys. The group follows existing
group-level playback effects.

### Present

The reference has no present surface (toolbar exposes Download/Upload only), so
there is no upstream present screenshot to compare. Subject present now paints
the semantic row; its size is the 960px slide letterboxed into the stage.

A pre-existing visibility bug made every present object inherit a hidden
baseline: `track-player` captured `getComputedStyle(...).visibility` while the
slide was being installed. The baseline now reads the object's own inline
visibility, so present content is visible from the first ready state. This was
required to verify SmartArt present output and fixes the same blank-slide issue
for all present content.

## Harness

`tools/smartart-recon/capture.mjs` now reads `.pptx-smartart__box` nodes and
their text/box styles in addition to the reference's
`data-rpv-node-id*="smartart"` nodes. It captures:

- browse 50/100/200 at 1440, 390 and 390 touch, light/dark;
- thumbnail 100 at 1440/390/touch, light/dark;
- subject present 100 at 1440/390/touch, light/dark;
- process/list/cycle/hierarchy/drawing-complete topologies at 1440 light.

Run (force the subject bundle after core changes; Turbo can restore an older
`tools/vue-reference/dist`):

```bash
node -e "import('./scripts/ci/reference-build.mjs').then(m=>process.exit(m.buildReferenceApp('@aou/vue-reference')?0:1))"
node tools/smartart-recon/capture.mjs --app reference,subject
```

Evidence: `docs/testing/smartart-study/captures/capture-log.json` and the
per-state screenshots.

## Verified

- Browse 100: subject/reference boxes both 239×113 at relative x 102/344/586;
  fill, border, radius, text color and run font match.
- Browse 50/200: both 119×57 / 477×227 after ratio geometry.
- Thumbnail: 3 nodes in main and 3 in the slide-2 thumbnail (6 total).
- Topologies: all five fixtures show `Plan / 设计 / Deliver` in a row.
- Present: 3 visible nodes; reference unavailable.
- Model/renderer unit tests; full PPTX unit/component suites; typecheck; build;
  docs and style checks.

## Unknowns

- Reference present is unavailable; subject present is a product decision.
- More than three points use the explicit `SmartArt: N nodes` placeholder;
  reference overflow behavior remains unknown.
- Real PowerPoint-complete authored drawings may choose the saved-drawing path;
  the corpus complete-drawing fixture still uses the semantic row.
- SmartArt child/level playback targets remain static (no child identities).
- Thumbnail typography inherits the thumbnail render scale; its 3-node row is
  verified structurally, not pixel-compared.

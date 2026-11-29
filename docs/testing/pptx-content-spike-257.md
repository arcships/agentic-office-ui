# PPTX content spike: SmartArt and video (#257)

Fixture: `apps/demo/public/samples/deck-structure.pptx`

- Slide 2: one `dgm:relIds` SmartArt frame (`ppt/diagrams/data1.xml`, `layout1.xml`, `quickStyle1.xml`, `colors1.xml`, incomplete `drawing1.xml` with only 2 of 3 cached shapes).
- Slide 3: one video picture placeholder (`p:pic` + `a:videoFile`, poster `ppt/media/poster.png`, 64×36 solid `#2563EB`; inert 32-byte `video1.mp4`).

## Observed output before this change

All measurements at 1440×900, 100% zoom.

| Surface | Our `@aiden0z/pptx-renderer` path | Upstream `@extend-ai/react-pptx` |
|---|---|---|
| SmartArt | 2 solid rounded boxes (blue/teal), labels `Plan` and `设计`, no `Deliver`; taken from the cached `drawing1.xml` | 3 light-accent rounded boxes with accent outlines, labels `Plan` / `设计` / `Deliver`, ~240px pitch, 13.6px text; built from data + layout + quick style + colors |
| Video | grey dashed stub with the text `Video` | poster image fills the 672×377.9 frame, black centred `Play` button, hidden `<video>` element (browse) |

## Build-vs-buy

### Adopt `@extend-ai/react-pptx`

Not viable as a drop-in:

- React component/runtime, WASM-backed parser and a normalized DOM model.
- Our `PptxPreviewSession` depends on the pinned renderer for object markers, lazy slides/media, search/highlight, playback track targets, media hosts and thumbnails.
- Replacing it means rewriting the parser/renderer boundary and most of `pptx-core`/`vue-pptx`; estimate weeks to months, with a large parity regression surface for already-passing routes.
- The upstream package is not published as a framework-agnostic renderer API that can be embedded alongside our session.

### Dedicated SmartArt library

No standalone, framework-agnostic SmartArt renderer is present in the workspace or exposed by the upstream package. Upstream SmartArt is integrated into its normalized renderer; it cannot be imported without the rest of that runtime.

### Implement SmartArt in our renderer

A general implementation needs:

- `dgm:dataModel` point/connection traversal.
- `dgm:layoutDef` algorithms (linear, transaction, snake, cycle, hierarchy, pyramid, …), constraints and sibling ordering.
- `quickStyle` / `colors` style-reference resolution (`fillRef`/`lnRef`/`fontRef` indexes and tints).
- Text fitting and cached-drawing fallback policy.

Estimate: **several weeks** for the common algorithm set, and an ongoing fixture corpus. A deliberately narrow linear-layout slice is **2–4 days** but would still diverge from upstream for non-linear diagrams and would override the cached drawing that currently covers decks without complete diagram data. Not a safe slice for this issue.

### Video

The poster/Play surface is safe and self-contained: resolve the poster relationship through the lazy archive, then replace the renderer's grey/dark fallback with the poster image and a centred Play button. Presentation mode still lets the playback controller create the real media element in the same object host. Implemented in `packages/pptx-core/src/browser/media-placeholders.ts`.

## Recommendation

- Keep the video poster/Play slice (browse parity).
- Track SmartArt as a dedicated renderer workstream; do not replace the core renderer or claim general SmartArt parity from a linear-only shortcut.

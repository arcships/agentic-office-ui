# SmartArt learning — #295 recon

Status: **recon complete; ADR proposed; no product implementation.**
Worktree `/tmp/b295`, branch `study/295-smartart-recon`, base `162245de`.

Parent: #257. Decision: [ADR-295](adr-295-smartart-renderer.md).
Evidence: [captures](captures/capture-log.json), [README](README.md).

## 1. Question

What does the pinned upstream actually render for SmartArt?

1. the precomputed `ppt/diagrams/drawing1.xml` fallback?
2. a full data/layout/quickStyle/colors layout engine?
3. a placeholder?

The answer determines whether issue B is a fallback renderer or a full engine.

## 2. Answer

**Reference: explicit semantic fallback row. Not drawing1, not a full engine,
not a placeholder.**

For the fixture, reference DOM is:

```html
<div data-rpv-node-id="5:smartart:fallback:1">Plan</div>
<div data-rpv-node-id="5:smartart:fallback:2">设计</div>
<div data-rpv-node-id="5:smartart:fallback:3">Deliver</div>
```

- 3 nodes, equal **239×113** at 100 %, x 342 / 584 / 826.
- Fill `rgb(232, 238, 248)`, radius `10%`, no connectors.
- The authored `drawing1.xml` has only 2 shapes (`Plan` `#2563EB`, `设计`
  `#0F766E`); `Deliver` exists only in `data1.xml`.
- A complete 3-shape `drawing1.xml` variant still renders the same 3 fallback
  boxes (no purple third shape).
- Process/list/cycle/hierarchy data/layout variants all render the same
  3-node row at the same coordinates.

**Subject: authored `drawing1.xml` fallback.** `@aiden0z/pptx-renderer` takes
the `diagramDrawings` branch and renders the 2 shapes, with the authored blue
and teal fills. It never reads `data1.xml`/`layout1.xml` for geometry.

**Present:** the reference has no present mode (toolbar actions are
Download/Upload only, `pptx-viewer.tsx:231-303`). Subject present has 2 DOM
nodes but paints white SmartArt text on the white stage; the screenshots are
blank.

## 3. Corpus

### 3.1 Upstream and renderers

| Item | Version/size | sha | Read |
|---|---|---|---|
| `tools/extend-reference/src/upstream/components/extend/pptx-viewer.tsx` | 1420 lines | `20716f470e2b` | Full (viewer/toolbar/thumbnail; SmartArt via ReactPptxViewer) |
| `@extend-ai/react-pptx` | 0.5.0; package 1755 B; `dist/index.js` 307662 B | pkg `4c7eb3e6dba2`; dist `6291788a3cb1` | README/CHANGELOG + DOM; minified package not line-readable |
| `@aiden0z/pptx-renderer` | 1.2.4; package 3763 B; browser dist 520747 B | pkg `46a31dd76632`; dist `56b03205309c` | Diagram drawing branch `gT`; package docs |
| patch `patches/@aiden0z__pptx-renderer@1.2.4.patch` | 4080 B | `2395be1f8010` | Full |
| `packages/pptx-core/src/archive.ts` | 155 | `42cdbe296926` | Full |
| `packages/pptx-core/src/browser.ts` | 665 | `ee0a4c9f7eee` | Import/parse integration |
| `packages/pptx-core/src/browser/playback-parser.ts` | 1204 | `22cd4cd8cc89` | SmartArt target/build sections |
| `packages/pptx-core/src/playback/targets.ts` | 268 | `713096f70b15` | SmartArt target mapping |

Relevant package facts:

- React PPTX README: “saved SmartArt drawings use the shared Rust OfficeArt
  renderer … semantic data without a supported saved drawing remains an
  explicit layout fallback.”
- Its rendered DOM for this corpus uses `smartart:fallback:*`, not an image or
  authored drawing group.
- `@aiden0z` `gT(e,t)` resolves `diagramDrawing` relationships, sorts by
  `dataN.xml` number and returns `vT(r,c)` (the `dsp:spTree` as a group). If no
  drawing exists it returns `undefined`; there is no semantic layout solver.
- The patch adds language handling, paragraph indices and node ids; it does not
  add SmartArt layout.

### 3.2 OOXML parts (`deck-structure.pptx`, 15533 B)

| Part | Bytes | sha | Content |
|---|---:|---|---|
| `ppt/diagrams/data1.xml` | 1120 | `9ee1f065cbd4` | doc point + Plan / 设计 / Deliver, chain connections |
| `ppt/diagrams/layout1.xml` | 484 | `b5775ae961ae` | one `lin` layout node, `rect`, `sibTrans` |
| `ppt/diagrams/quickStyle1.xml` | 652 | `9efc5d193f77` | one `node0` style label |
| `ppt/diagrams/colors1.xml` | 566 | `652507be01b8` | accent1 fill/line |
| `ppt/diagrams/drawing1.xml` | 1215 | `f2c59b0fcc8b` | 2 shapes only: Plan, 设计 |

`slide2.xml.rels` includes `rIdDgmData`, `rIdDgmLayout`, `rIdDgmQuick`,
`rIdDgmColors`, and `rIdDgmDrawing` (Microsoft 2007 diagramDrawing).

The drawing is incomplete (2 of 3 data points), but adding the third shape
does not change reference output.

### 3.3 Study fixtures

| Fixture | Bytes | sha | Data/layout |
|---|---:|---|---|
| `smartart-process.pptx` | 15536 | `607afb320805` | chain; `lin` |
| `smartart-list.pptx` | 15531 | `ca348be17a8b` | root→3 children; `lin` |
| `smartart-cycle.pptx` | 15551 | `c5ce6914da14` | cycle; `cycle`/ellipse |
| `smartart-hierarchy.pptx` | 15538 | `e43eb59c4784` | parent/children; `hierChild` |
| `smartart-drawing-complete.pptx` | 15574 | `e76ba47d466b` | 3-shape drawing |

All are copies of the generated deck with the diagram part replaced; the slide
frame stays 7,000,000×1,200,000 EMU.

## 4. State matrix and capture

64 captures: reference 29, subject 35.

| Surface | Reference | Subject |
|---|---|---|
| browse 50/100/200 × 1440/390/touch × light/dark | 18 | 18 |
| thumbnail 100 × 1440/390/touch × light/dark | 6 | 6 |
| present 100 × 1440/390/touch × light/dark | **not available** | 6 |
| topology (process/list/cycle/hierarchy/complete) 1440 light | 5 | 5 |

### 4.1 Browse geometry

Reference nodes:

| Zoom | Node size | Positions (x) | Viewport |
|---:|---|---|---|
| 50 | 119×57 | 531 / 652 / 773 | 1440 |
| 100 | 239×113 | 342 / 584 / 826 | 1440 |
| 200 | 477×227 | 246 / 729 / 1213 | 1440 |

Subject nodes:

| Zoom | Node size | Positions (x) | Viewport |
|---:|---|---|---|
| 50 | 105×42 | 432 / 547 | 1200 |
| 100 | 210×84 | 240 / 471 | 1200 |
| 200 | 420×168 | 232 / 694 | 1200 |

Reference viewer is 1392×710; subject viewer 1200×708 at 1440. At 390 both
viewers are 342 wide, while the slide is 960 (100 %) and overflows; the capture
shows only the left part of `Plan`.

### 4.2 Thumbnail

Reference sidebar renders slide-2 thumbnail with 3 fallback nodes (main + thumb
DOM: 6 nodes, `Deliver` true). Subject thumbnail shows the 2 authored shapes
(2 nodes, no `Deliver`).

### 4.3 Present

Reference has no present surface (toolbar actions are Download/Upload only).
Subject present is captured on all six axes: 2 authored nodes exist in DOM,
but their computed color is `rgb(244,244,245)` on a white stage; screenshots are
blank except the playback controls.

### 4.4 Topology

| Fixture | Reference | Subject |
|---|---|---|
| process | 3 nodes, 3 box row | 2 drawing shapes |
| list | 3 nodes, same row | 2 |
| cycle | 3 nodes, same row | 2 |
| hierarchy | 3 nodes, same row | 2 |
| complete drawing | 3 fallback nodes | 3 authored shapes |

Reference ignores both topology and the authored drawing for this corpus.

### 4.5 Accessibility

Reference aria snapshot for slide 2:
`region "Slide 2 of 3": ... Plan 设计 Deliver`.

Subject aria snapshot:
`text: ... Plan 设计` (no `Deliver`), with five `img` entries for text shapes.

### 4.6 Dark / touch

Reference fallback nodes keep `rgb(232,238,248)` on light and dark; subject
drawing colors stay authored. Touch matches 390. No layout change on pointer
coarse.

## 5. Code-path evidence

```text
Reference:
pptx-viewer.tsx:1376 ReactPptxViewer
  -> @extend-ai/react-pptx parser/renderer
  -> DOM data-rpv-node-id="5:smartart:fallback:N"
     (3 semantic nodes; drawing shapes not used)

Subject:
PptxViewer -> pptx-core/browser -> @aiden0z/pptx-renderer
  -> Pl(graphicFrame) -> hT(diagram) -> gT(...)
  -> diagramDrawings.get(drawingN.xml)
  -> vT(...) group of 2 dsp:sp shapes
```

`archive.ts:114` includes `files.diagramDrawings` in validated parts, but no
`data1.xml` model. The subject renderer selects the drawing by data number
(`gT` in browser dist), not by semantic geometry.

## 6. Old L1/L2 gaps

- `pptx-toolbar` 40/40 and `pptx-sorter` 24/24: chrome only; no SmartArt.
- `tools/pptx-chrome` and the #281 study: toolbar/rail/chrome; no content.
- `test-data/manifest.json` declares `pptx:smartart` for `deck-structure`; the
  fixture-corpus test only asserts the drawing part exists.
- `playback-parser`/`targets` recognize SmartArt timing targets; no render.
- No reference/PptxViewer SmartArt visual test existed. The current subject
  drawing output was never compared to the pinned reference.

## 7. Unknown registry

| Unknown | Why | Status |
|---|---|---|
| Real PowerPoint saved drawing | Synthetic drawing fallback even when complete; real `dsp` structures may be accepted | unknown |
| >3 points / overflow | Corpus has 3 points | unknown |
| Nested hierarchy/connectors | Fixtures are flat synthetic data | unknown |
| Text fitting/wrap/CJK beyond fixture | Only Plan/设计/Deliver captured | partial |
| Present parity | Reference has no present; subject currently blank | unknown/bug |
| Thumbnail fallback after implementation | Reference duplicates main+thumb; subject 2 | partial |
| Multiple diagrams per slide | Not in corpus | unknown |
| Reference version upgrades | 0.5.0 pinned | risk |
| Accessibility semantics for shape nodes | Reference exposes region text; no per-node roles | partial |
| 390 responsive fit | Both overflow; no fit mode | unknown |

## 8. Method assessment

**Worked**

- The DOM node ids `smartart:fallback` directly answer the fallback-vs-engine
  question.
- Comparing data nodes vs drawing shapes (2 vs 3) proves the source.
- A complete authored drawing still falling back isolates “missing shape” from
  “renderer branch”.
- Topology variants with different data/layout prove the reference flattens.

**Not proven**

- Whether a real PowerPoint-authored drawing triggers the saved-drawing branch.
- How the fallback scales beyond three nodes.
- Present behavior, because the reference has none.

## 9. Reproduce

```bash
pnpm --filter @aou/extend-reference build
node -e "import('./scripts/ci/reference-build.mjs').then(m => process.exit(m.buildReferenceApp('@aou/vue-reference') ? 0 : 1))"
node tools/smartart-recon/capture.mjs --app reference,subject
```

Screenshots: `captures/<app>/<state>-<zoom>/<viewport>/<theme>.png`.
DOM/aria: `captures/capture-log.json`.

## 10. Evidence index

| Artifact | Link |
|---|---|
| reference browse 100 1440 light | [png](captures/reference/browse-100-100/1440x900/light.png) |
| subject browse 100 1440 light | [png](captures/subject/browse-100-100/1440x900/light.png) |
| reference browse 50 | [png](captures/reference/browse-50-50/1440x900/light.png) |
| reference browse 200 | [png](captures/reference/browse-200-200/1440x900/light.png) |
| reference thumbnail | [png](captures/reference/thumbnail-100-100/1440x900/light.png) |
| subject present blank | [png](captures/subject/present-100-100/1440x900/light.png) |
| reference 390 | [png](captures/reference/browse-100-100/390x844/light.png) |
| reference complete drawing | [png](captures/reference/topology-drawing-complete-100/1440x900/light.png) |
| subject complete drawing | [png](captures/subject/topology-drawing-complete-100/1440x900/light.png) |
| ADR | [adr-295-smartart-renderer.md](adr-295-smartart-renderer.md) |
| matrix/DOM log | [capture-log.json](captures/capture-log.json) |

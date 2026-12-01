# ADR-295: SmartArt reference behavior and fallback path

- Status: **Proposed** (for #296 review)
- Issue: #295, parent #257
- Date: 2026-12-01
- Scope: reference behavior and implementation path only; no product code in this issue.

## Context

The previous spike said full SmartArt would need data/layout/quickStyle/color/text
fitting and “weeks”, without establishing what the pinned upstream renders.
`#295` asks whether the reference uses the precomputed
`ppt/diagrams/drawing1.xml` fallback, a full layout engine, or a placeholder.

Corpus and evidence live in
[README.md](README.md) and [learning-295-smartart.md](learning-295-smartart.md).

## Observation

The pinned reference (`extend-hq/ui@70fe70c6` + `@extend-ai/react-pptx@0.5.0`)
renders **3 equal rounded boxes in a horizontal row** for the SmartArt fixture.

- DOM node ids: `5:smartart:fallback:1`, `:2`, `:3`.
- Text: `Plan`, `设计`, `Deliver`.
- Geometry at 100 %: 239×113 px each at x 342 / 584 / 826.
- Fill: `rgb(232, 238, 248)`; radius `10%`; no connectors.
- Accessibility region contains `Plan 设计 Deliver`.

The authored `drawing1.xml` has only **2** shapes (`Plan` blue
`#2563EB`, `设计` teal `#0F766E`) and no `Deliver`. The reference shows three
nodes, so it is not rendering `drawing1.xml` as-is.

Adding a third complete shape to `drawing1.xml` did **not** change the result;
the reference still rendered 3 fallback nodes. This rules out “complete drawing
is used when present” for this corpus.

The subject (`@aiden0z/pptx-renderer@1.2.4` + patch) goes through the
`diagramDrawings` branch and renders exactly the 2 authored shapes. That is why
the subject shows 2 colored boxes while the reference shows 3 pale boxes.

The reference is not a full topology engine for these fixtures:

- process, cycle, hierarchy and list fixtures (different `data1` connections and
  `layout1` algorithms) all produce the same 3-node linear row;
- the row geometry is exactly the same across those variants;
- no connectors or topology-specific shapes appear.

The reference is also not a placeholder: it exposes the semantic node texts and
draws visible boxes. Its toolbar actions are Download/Upload only
(`pptx-viewer.tsx:231-303`), so there is no reference present surface to capture.

## Decision

**Implement the reference-compatible semantic fallback, not a full SmartArt
layout engine and not the `drawing1.xml` renderer as the primary path.**

The fallback should:

1. parse `ppt/diagrams/data1.xml` points (excluding the document point) and
   their text in data order;
2. render one flat row of equal-width rounded boxes inside the
   `p:graphicFrame` bounds;
3. use a neutral office card fill / 10 % radius / centered text, matching the
   reference fallback rather than layout/quickStyle/colors geometry;
4. expose the node texts in accessibility and DOM attributes;
5. explicitly label unsupported cases (missing/malformed data, no text, or a
   node count that cannot fit) instead of rendering blank.

Do **not** treat `drawing1.xml` as the parity source. It remains useful as a
conservative visual fallback when no semantic data exists, but using it as the
primary path reproduces the subject's current divergence.

## Supported / unsupported

| Case | Decision |
|---|---|
| process / list / cycle / hierarchy data | render flat semantic row (reference behavior; topology is flattened) |
| `drawing1.xml` complete or incomplete | ignored for reference parity; optional last-resort drawing fallback only |
| layout1 / quickStyle1 / colors1 | not solved; reference fallback does not use them for these fixtures |
| one or more points with text | render in data order |
| many points / overflow | fallback to explicit truncated/overflow treatment; exact reference behavior unknown |
| missing `data1.xml` or malformed points | explicit labeled placeholder; never silent blank |
| present mode | reference has no present surface; subject present currently paints white SmartArt text on a white stage (captured blank) |
| 390 | reference and subject both overflow horizontally; no fit-to-width SmartArt handling is proven |

## Effort for issue B

| Work | Estimate |
|---|---:|
| parse diagram data + slide relationships; expose points/text | 3–4 dev days |
| fallback model and equal-row layout in the frame | 3–4 |
| style/text fitting and DOM/accessibility instrumentation | 2–3 |
| renderer integration (branch before `drawing1` / override group) | 2–3 |
| visual harness and corpus fixtures | 2–3 |
| **Total** | **12–17 dev days (~2.5–3.5 weeks, one engineer)** |

Full data/layout/quickStyle/colors/text-fitting engine: **4–6+ engineer-weeks**
and still would not match the reference fallback for these fixtures. It is not
recommended for #296 parity.

## Risks

- The reference README says saved SmartArt drawings are supported; our synthetic
  drawing may not use the exact shape structure real PowerPoint produces. A real
  PowerPoint corpus could render differently.
- The reference fallback may change with a package upgrade; pin and re-capture.
- Real diagrams can have dozens of points, nested levels, connectors, or
  multiple diagrams per slide; the flat row will overflow.
- Text fitting/CJK/line breaks are not characterized beyond the fixture.
- The reference has no present mode; present parity needs a separate subject
  decision.
- 390 is horizontally clipped on both sides; no responsive fit is established.
- Thumbnail rendering duplicates the slide renderer; its fallback behavior must
  be verified after implementation.

## Consequences

- #296 should implement a small semantic fallback and a visible unsupported
  branch, not a layout solver.
- The current drawing-based subject output is not parity; it should be retained
  only as a secondary fallback.
- The existing `diagramDrawings` extraction in `pptx-core/archive.ts` is not
  sufficient; `data1.xml` and its slide relationship are the new source of
  truth.
- A future “better than reference” topology engine is a separate product
  decision, not part of #296.

## Evidence

- [Reference browse 100](captures/reference/browse-100-100/1440x900/light.png)
- [Subject browse 100](captures/subject/browse-100-100/1440x900/light.png)
- [Reference complete-drawing fixture](captures/reference/topology-drawing-complete-100/1440x900/light.png)
- [Reference 390 clipping](captures/reference/browse-100-100/390x844/light.png)
- [Subject present blank](captures/subject/present-100-100/1440x900/light.png)
- Full matrix and DOM: [captures/capture-log.json](captures/capture-log.json)

## Open questions

- Does any real PowerPoint `drawing1.xml` trigger the reference's saved-drawing
  path instead of the fallback?
- What is the reference's overflow/truncation rule above three points?
- How does the reference fallback handle nested hierarchy data and connectors?
- Should the subject intentionally diverge from the reference to honor topology?
- What is the expected present-mode SmartArt behavior when the reference has no
  present surface?

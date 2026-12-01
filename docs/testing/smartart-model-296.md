# SmartArt model contract (#296)

Status: **implemented in `pptx-core` only; renderer integration is #297.**
Parent: #257. Recon: [ADR-295](smartart-study/adr-295-smartart-renderer.md).

The model is browser-free: it never reads `window`, `document` or `DOMParser`.
It reads the slide part, its relationships and the `ppt/diagrams/*.xml` parts
that the pinned parser already exposes through `PptxFiles.diagramDrawings`.

Internal entry point for #297:

```ts
import {
  buildPptxSmartArtModels,
  PPTX_SMARTART_FALLBACK_STYLE,
} from "./smartart"
```

## Input

```ts
interface PptxSmartArtSource {
  slidePath: string                 // ppt/slides/slide2.xml
  slideXml: string
  slideRelsXml: string
  diagramParts: ReadonlyMap<string, string> // ppt/diagrams/... -> XML
  limits?: Partial<PptxSmartArtLimits>
}
```

Only frames whose `a:graphicData@uri` ends with `/diagram` and that carry a
`dgm:relIds` are modelled. The frame is the owner of `p:cNvPr@id/@name`; its
`p:xfrm` supplies `a:off`/`a:ext`. Multiple diagrams per slide are supported in
document order (up to `maxDiagramsPerSlide`).

## Units and geometry

All coordinates are **CSS pixels in slide space** (960×540 at 100%):
`px = EMU / 9525`. The model never applies viewer zoom, slide origin or viewport
scaling.

Reference row policy, exported as `PPTX_SMARTART_ROW_GEOMETRY`:

| Constant | Value |
|---|---:|
| `maxNodes` | 3 |
| `designWidth` | 700 units |
| `insetX` | 6 design units |
| `gap` | 3 design units |
| `insetYRatio` | 0.05 |
| `heightRatio` | 0.9 |

For `n` nodes (1–3):

```text
designBox = (700 - 2*6 - 3*(n-1)) / n
box.width = frame.width * designBox / 700
box.x(i)  = frame.x + frame.width * (6 + i*(designBox + 3)) / 700
box.y     = frame.y + frame.height * 0.05
box.height= frame.height * 0.9
```

For the fixture frame (`96,388.451,734.908,125.984` slide px) the three boxes
are `238.670×113.386` at slide-local x `102.299 / 344.119 / 585.939`. With the
1440 slide origin `x=240`, that is the measured reference box at
`342.297 / 584.109 / 825.922`, y `527.734` (rounded capture: `239×113` at
`342 / 584 / 826`, y `528`). Tests use a 0.1 px rounding tolerance.

### 390 clip contract

The model sets `layout.responsive = "none"` and `layout.clip = "viewport"` and
never rescales for a narrow viewer. At 390 the slide is still 960 px wide at
100%, the first box stays at slide-local x 102 (absolute `41+102=143`), and the
viewport clips the rest. This matches the captured reference 390 behavior.

## Data parsing

- `dgm:ptLst/dgm:pt` in **document order**; points with `type=doc`,
  `parTrans`, `sibTrans` or `pres` are excluded.
- `modelId` is preserved; missing IDs become `pt-<n>`.
- `dgm:t` paragraphs are read in order. `a:r` and `a:fld` become runs; `a:br`
  inserts a newline. Node text joins paragraphs with `\n` and trims the ends.
- Basic run properties: `b`, `i`, `u`, `strike`, `lang`/`altLang`, `sz`
  (hundredths of a point) and the first `latin`/`ea`/`cs` typeface.
- Connectors (`dgm:cxnLst`), `layout1.xml`, `quickStyle1.xml` and `colors1.xml`
  are **not read**; the reference flattens every corpus topology to the same
  row.
- `drawing1.xml` is a secondary fallback only. It is used when data is missing,
  malformed, over budget, or has no text, and only if it contains at least one
  `dsp:sp`. A complete drawing is ignored when semantic data is usable
  (`smartart-drawing-complete` still yields `source: "data"`).

## Status precedence

| Condition | `status` | `source` | `reason` | `boxes` |
|---|---|---|---|---|
| 1–3 data points, at least one text | `row` | `data` | — | 1–3 boxes |
| More than 3 data points | `placeholder` | `data` | `overflow` | none |
| Data missing | drawing usable → `drawing`; else `placeholder` | `drawing`/`none` | `missing-data` | none |
| Data XML malformed / wrong root / no `ptLst` | drawing usable → `drawing`; else `placeholder` | `drawing`/`none` | `malformed-data` | none |
| All point texts empty | drawing usable → `drawing`; else `placeholder` | `drawing`/`data` | `no-text` | none |
| Any parse budget exceeded | drawing usable → `drawing`; else `placeholder` | `drawing`/`none` | `budget` | none |
| Frame has no usable `p:xfrm` | `placeholder` | `data`/`none` | `missing-frame` | none |

A row never truncates to three and never guesses a topology. The reference
behavior above three points is unknown, so the model returns an explicit
labelled placeholder:

- `placeholderLabel`: `"SmartArt: N nodes"` for overflow, otherwise
  `"SmartArt"`.
- `PPTX_SMARTART_FALLBACK_STYLE.textAlign` is the literal `"center"`; #297
  must center box text (the ADR fallback is centered text). The same constant
  carries the measured border, text colour, font stack, run size, line-height
  and text-body padding.
- `label`: all non-empty node texts joined by spaces, or the placeholder label.
  This preserves the semantic text for accessibility even when box rendering is
  refused.
- `nodes` are still returned for overflow models and for drawing/no-text
  fallbacks whose data parse succeeded, so #297 can expose them without
  rendering boxes.

Malformed/missing data never produces a blank: the drawing fallback or the
labelled placeholder is always selected.

## Limits

Exported as `PPTX_SMARTART_LIMITS`; any point can be overridden per call.

| Limit | Default |
|---|---:|
| `maxSlideXmlBytes` | 8 MiB |
| `maxDiagramXmlBytes` | 2 MiB |
| `maxXmlElements` | 20,000 |
| `maxXmlDepth` | 64 |
| `maxXmlAttributes` | 2,000 |
| `maxXmlAttributeBytes` | 1 MiB |
| `maxXmlTextChars` | 1 MiB |
| `maxDiagramsPerSlide` | 16 |
| `maxPoints` | 64 |
| `maxRunsPerPoint` | 64 |
| `maxTextChars` | 8,192 per point |

The scanner rejects DTDs, duplicate attributes, mismatched/unclosed tags,
unknown entities and text outside the root. The model is deterministic: data
document order is the only ordering source, repeated calls are deep-equal, and
the model/arrays are frozen. Frames beyond `maxDiagramsPerSlide` become
`budget` placeholders instead of disappearing.

## Renderer contract for #297

1. Branch **before** the pinned renderer's `diagramDrawings` group so
   `source: "drawing"` keeps the existing drawing output and `source: "data"`
   uses the semantic row.
2. For `status: "row"`, render one box per `boxes[]` entry at the given
   slide-local rect, containing `nodes[box.nodeIndex].text`. Use the run
   properties for text styling.
3. Use `PPTX_SMARTART_FALLBACK_STYLE` for the reference card look:
   fill `#E8EEF8`, `1px solid #5273A8` border, text `#172033`,
   `textAlign: "center"`, radius 10% of the shorter box side, Arial/Arimo
   plus the Noto CJK/Arabic/Hebrew/Segoe UI Symbol stack at 10.2pt
   (13.6px), line-height 1.035. Explicit typefaces use the CJK fallback stack
   (`cjkFontFamily`) without Arial. Center every
   box label horizontally and vertically; the reference text-body padding is
   `11.9334px` horizontal / `9.44882px` vertical.
4. Do not render connectors. Do not consult layout/quickStyle/colors for
   geometry.
5. For `status: "placeholder"`, render `placeholderLabel` inside the frame and
   expose `label` as the accessible text.
6. For `status: "drawing"`, leave the pinned drawing group in place (or render
   its existing output); expose `label`.
7. Do not scale for the viewport. The renderer inherits the slide's existing
   390 clip behavior.
8. Thumbnails use the same model; present mode is a separate product decision
   because the pinned reference has no present surface.

## Fixture coverage

| Fixture | Expected |
|---|---|
| `smartart-process` | 3-node row, data source |
| `smartart-list` | 3-node row, data source |
| `smartart-cycle` | 3-node row, data source |
| `smartart-hierarchy` | 3-node row, data source |
| `smartart-drawing-complete` | 3-node row, data source (drawing ignored) |
| `deck-structure` slide 2 | 3-node row, `Plan / 设计 / Deliver` |

Tests: `tests/unit/pptx-smartart-model.test.mjs` covers all fixtures plus
missing `p:xfrm` (missing-frame placeholder), two diagrams in document order,
`a:br` / multi-paragraph / `a:fld` runs, `modelId` preservation,
`maxDiagramsPerSlide` and `maxRunsPerPoint` budget placeholders, overflow,
malformed/missing/no-text data, drawing fallback, determinism and browser-free
sources.

/** Units used by the model: CSS pixels on the slide (960×540 at 100%). */
export interface PptxSmartArtRect {
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

export interface PptxSmartArtRun {
  readonly text: string
  readonly bold?: boolean
  readonly italic?: boolean
  readonly underline?: boolean
  readonly strike?: string
  readonly language?: string
  readonly fontSizePt?: number
  /** First explicit typeface from `a:latin` / `a:ea` / `a:cs`. */
  readonly typeface?: string
}

export interface PptxSmartArtNode {
  /** Zero-based data-order index (document point order, document point excluded). */
  readonly index: number
  /** `modelId` from `dgm:pt`, or a deterministic fallback. */
  readonly modelId: string
  /** Trimmed text; paragraphs are joined with `\n`. */
  readonly text: string
  readonly runs: readonly PptxSmartArtRun[]
}

export interface PptxSmartArtBox {
  /** Zero-based row position. */
  readonly index: number
  /** Index into `nodes`. */
  readonly nodeIndex: number
  readonly x: number
  readonly y: number
  readonly width: number
  readonly height: number
}

export type PptxSmartArtStatus = "row" | "drawing" | "placeholder"

export type PptxSmartArtReason =
  | "missing-data"
  | "malformed-data"
  | "no-text"
  | "overflow"
  | "budget"
  | "missing-frame"

export type PptxSmartArtSource = "data" | "drawing" | "none"

export interface PptxSmartArtLayoutPolicy {
  readonly kind: "row"
  readonly maxNodes: 3
  /** More than `maxNodes` becomes a labelled placeholder; never guessed. */
  readonly overflow: "placeholder"
  /** The model never scales to the viewport. */
  readonly responsive: "none"
  /** A narrow viewport clips the slide edge, as the reference does at 390. */
  readonly clip: "viewport"
}

export interface PptxSmartArtModel {
  /** `p:cNvPr@id` from the owning `p:graphicFrame`. */
  readonly shapeId: string
  readonly name?: string
  /** Slide-local CSS pixels. Desktop x = slide origin (240 at 1440) + box.x. */
  readonly frame: PptxSmartArtRect
  readonly status: PptxSmartArtStatus
  /** Present for drawing/placeholder models. */
  readonly reason?: PptxSmartArtReason
  readonly source: PptxSmartArtSource
  readonly nodes: readonly PptxSmartArtNode[]
  readonly boxes: readonly PptxSmartArtBox[]
  /** Accessible text (`Plan 设计 Deliver`) or the placeholder label. */
  readonly label: string
  /** Renderer text for non-row states: `SmartArt` or `SmartArt: 4 nodes`. */
  readonly placeholderLabel?: string
  readonly layout: PptxSmartArtLayoutPolicy
}

/** Reference fallback visuals; #297 owns DOM/styling. */
export const PPTX_SMARTART_FALLBACK_STYLE = Object.freeze({
  fill: "#E8EEF8",
  textColor: "#000000",
  /** The ADR fallback centers every box label. */
  textAlign: "center" as const,
  /** Corner radius as a fraction of the shorter box side. */
  radius: 0.1,
})

/** Row geometry in slide CSS pixels at 100%. */
export const PPTX_SMARTART_ROW_GEOMETRY = Object.freeze({
  maxNodes: 3,
  insetX: 6,
  insetY: 6.5,
  gap: 3,
})

export const PPTX_SMARTART_LAYOUT_POLICY: PptxSmartArtLayoutPolicy = Object.freeze({
  kind: "row",
  maxNodes: 3,
  overflow: "placeholder",
  responsive: "none",
  clip: "viewport",
})

export interface PptxSmartArtLimits {
  readonly maxSlideXmlBytes: number
  readonly maxDiagramXmlBytes: number
  readonly maxXmlElements: number
  readonly maxXmlDepth: number
  readonly maxXmlAttributes: number
  readonly maxXmlAttributeBytes: number
  readonly maxXmlTextChars: number
  readonly maxDiagramsPerSlide: number
  readonly maxPoints: number
  readonly maxRunsPerPoint: number
  readonly maxTextChars: number
}

export const PPTX_SMARTART_LIMITS: PptxSmartArtLimits = Object.freeze({
  maxSlideXmlBytes: 8 * 1024 * 1024,
  maxDiagramXmlBytes: 2 * 1024 * 1024,
  maxXmlElements: 20_000,
  maxXmlDepth: 64,
  maxXmlAttributes: 2_000,
  maxXmlAttributeBytes: 1024 * 1024,
  maxXmlTextChars: 1024 * 1024,
  maxDiagramsPerSlide: 16,
  maxPoints: 64,
  maxRunsPerPoint: 64,
  maxTextChars: 8_192,
})

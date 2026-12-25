/**
 * Mutation helpers and typed annotation builders for `@embedpdf/models@2.14.4`.
 *
 * Coordinate convention:
 * `@arcships/vue-pdf` opens documents with `normalizeRotation: true`, so all
 * `PdfRenderRect` values are canonical 0-degree top-left page coordinates.
 * `@embedpdf/engines@2.14.4`'s `PdfEngine.createPageAnnotation` converts
 * device/canonical top-left rects (`{ origin: { x, y }, size: { width, height } }`)
 * into PDFium bottom-left coordinates internally via `convertDevicePointToPagePoint`.
 * We therefore pass canonical top-left rects straight into `@embedpdf/models`
 * without double-flipping Y.
 */

import {
  PdfAnnotationBorderStyle,
  PdfAnnotationLineEnding,
  PdfAnnotationName,
  PdfAnnotationSubtype,
  PdfStandardFont,
  PdfTextAlignment,
  PdfVerticalAlignment,
  type AnnotationContextMap,
  type ImageMimeType,
  type PdfAnnotationFlagName,
  type PdfAnnotationObject,
  type PdfPageGeometry,
  type Position,
  type Rect,
} from "@embedpdf/models"
import type { PdfRenderPageInfo, PdfRenderRect } from "./pdf-render-runtime"
import type { IncrementalAnnotationSpec, IncrementalAnnotationSubtype, PdfSaveMode } from "./pdf-save"

export type PdfAnnotationCreateKind =
  | "highlight"
  | "underline"
  | "strikeout"
  | "squiggly"
  | "text"
  | "freeText"
  | "square"
  | "circle"
  | "line"
  | "lineArrow"
  | "ink"
  | "stamp"
  | "redact"

export interface PdfAnnotationCreateBase {
  id?: string
  kind: PdfAnnotationCreateKind
  rect: PdfRenderRect
  contents?: string
  author?: string
  subject?: string
  color?: string
  strokeColor?: string
  strokeWidth?: number
  opacity?: number
  flags?: readonly PdfAnnotationFlagName[]
}

export interface PdfTextMarkupCreateInput extends PdfAnnotationCreateBase {
  kind: "highlight" | "underline" | "strikeout" | "squiggly"
  segmentRects?: readonly PdfRenderRect[]
}

export interface PdfStickyNoteCreateInput extends PdfAnnotationCreateBase {
  kind: "text"
  name?: PdfAnnotationName
}

export interface PdfFreeTextCreateInput extends PdfAnnotationCreateBase {
  kind: "freeText"
  contents: string
  fontSize?: number
  fontColor?: string
  fontFamily?: PdfStandardFont
  textAlign?: PdfTextAlignment
  verticalAlign?: PdfVerticalAlignment
  backgroundColor?: string
}

export interface PdfShapeCreateInput extends PdfAnnotationCreateBase {
  kind: "square" | "circle"
  fillColor?: string
  strokeStyle?: PdfAnnotationBorderStyle
}

export interface PdfLineCreateInput extends PdfAnnotationCreateBase {
  kind: "line" | "lineArrow"
  start: Position
  end: Position
  strokeStyle?: PdfAnnotationBorderStyle
  startEnding?: PdfAnnotationLineEnding
  endEnding?: PdfAnnotationLineEnding
}

export interface PdfInkCreateInput extends PdfAnnotationCreateBase {
  kind: "ink"
  strokes: readonly (readonly Position[])[]
}

export interface PdfStampCreateInput extends PdfAnnotationCreateBase {
  kind: "stamp"
  name?: PdfAnnotationName
  imageBytes?: ArrayBuffer
  mimeType?: ImageMimeType
  imageData?: ImageData
}

export interface PdfRedactCreateInput extends PdfAnnotationCreateBase {
  kind: "redact"
  segmentRects?: readonly PdfRenderRect[]
  overlayText?: string
  overlayColor?: string
  fontSize?: number
  fontColor?: string
}

export type PdfAnnotationCreateInput =
  | PdfTextMarkupCreateInput
  | PdfStickyNoteCreateInput
  | PdfFreeTextCreateInput
  | PdfShapeCreateInput
  | PdfLineCreateInput
  | PdfInkCreateInput
  | PdfStampCreateInput
  | PdfRedactCreateInput

export type PdfSaveStrategy =
  | "original-bytes"
  | "incremental-append"
  | "pdfium-save-as-copy"
  | "pdfium-rewrite"

export interface PdfSaveOptions {
  mode?: PdfSaveMode
  flatten?: boolean
  signal?: AbortSignal
}

export interface PdfSaveResult {
  bytes: Uint8Array
  strategy: PdfSaveStrategy
  byteLength: number
  signed: boolean
}

export interface PdfDocumentDirtyState {
  isDirty: boolean
  mutationCount: number
  hasRedactions: boolean
  signed: boolean
}

export interface BuiltPdfAnnotation {
  annotation: PdfAnnotationObject
  context?: AnnotationContextMap[PdfAnnotationSubtype.STAMP]
}

export function createPdfAnnotationId(prefix = "annot"): string {
  const suffix =
    typeof crypto !== "undefined" && typeof crypto.randomUUID === "function"
      ? crypto.randomUUID()
      : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 10)}`
  return `${prefix}-${suffix}`
}

export function toEmbedPdfRect(rect: PdfRenderRect): Rect {
  const width = Math.max(1, Number.isFinite(rect.width) ? Math.abs(rect.width) : 1)
  const height = Math.max(1, Number.isFinite(rect.height) ? Math.abs(rect.height) : 1)
  const x = Number.isFinite(rect.x) ? rect.x : 0
  const y = Number.isFinite(rect.y) ? rect.y : 0
  return {
    origin: { x, y },
    size: { width, height },
  }
}

export function parseHexColorToRgb(hex: string | undefined): [number, number, number] | undefined {
  if (!hex) return undefined
  const clean = hex.trim().replace(/^#/, "")
  if (clean.length === 3) {
    const r = Number.parseInt(clean[0] + clean[0], 16)
    const g = Number.parseInt(clean[1] + clean[1], 16)
    const b = Number.parseInt(clean[2] + clean[2], 16)
    if ([r, g, b].every(Number.isFinite)) return [r / 255, g / 255, b / 255]
  }
  if (clean.length === 6) {
    const r = Number.parseInt(clean.slice(0, 2), 16)
    const g = Number.parseInt(clean.slice(2, 4), 16)
    const b = Number.parseInt(clean.slice(4, 6), 16)
    if ([r, g, b].every(Number.isFinite)) return [r / 255, g / 255, b / 255]
  }
  return undefined
}

function clampOpacity(value: number | undefined, fallback: number): number {
  if (typeof value !== "number" || !Number.isFinite(value)) return fallback
  return Math.min(1, Math.max(0, value))
}

function computeBoundingRect(rects: readonly PdfRenderRect[], fallback: PdfRenderRect): PdfRenderRect {
  if (!rects.length) return fallback
  let left = Number.POSITIVE_INFINITY
  let top = Number.POSITIVE_INFINITY
  let right = Number.NEGATIVE_INFINITY
  let bottom = Number.NEGATIVE_INFINITY
  for (const r of rects) {
    left = Math.min(left, r.x)
    top = Math.min(top, r.y)
    right = Math.max(right, r.x + r.width)
    bottom = Math.max(bottom, r.y + r.height)
  }
  if (!Number.isFinite(left)) return fallback
  return { x: left, y: top, width: Math.max(1, right - left), height: Math.max(1, bottom - top) }
}

/**
 * Convert a typed `PdfAnnotationCreateInput` into an exact `@embedpdf/models`
 * annotation object ready for `PdfEngine.createPageAnnotation`.
 */
export function buildPdfAnnotationObject(
  page: PdfRenderPageInfo,
  input: PdfAnnotationCreateInput,
  defaultAuthor?: string,
): BuiltPdfAnnotation {
  const id = input.id?.trim() || createPdfAnnotationId(input.kind)
  const now = new Date()
  const baseFlags: PdfAnnotationFlagName[] = input.flags ? [...input.flags] : ["print"]
  const author = input.author ?? defaultAuthor
  const base = {
    id,
    pageIndex: page.index,
    rect: toEmbedPdfRect(input.rect),
    flags: baseFlags,
    created: now,
    modified: now,
    ...(author ? { author } : {}),
    ...(input.subject ? { subject: input.subject } : {}),
    ...(input.contents !== undefined ? { contents: input.contents } : {}),
  }

  switch (input.kind) {
    case "highlight":
    case "underline":
    case "strikeout":
    case "squiggly": {
      const segs = (input.segmentRects?.length ? input.segmentRects : [input.rect])
      const bounds = computeBoundingRect(segs, input.rect)
      const defaultColor =
        input.kind === "highlight" ? "#FFE066" :
        input.kind === "strikeout" ? "#E03131" :
        input.kind === "underline" ? "#1971C2" : "#2F9E44"
      const subtype =
        input.kind === "highlight" ? PdfAnnotationSubtype.HIGHLIGHT :
        input.kind === "underline" ? PdfAnnotationSubtype.UNDERLINE :
        input.kind === "strikeout" ? PdfAnnotationSubtype.STRIKEOUT :
        PdfAnnotationSubtype.SQUIGGLY
      const strokeColor = input.strokeColor ?? input.color ?? defaultColor
      return {
        annotation: {
          ...base,
          type: subtype,
          rect: toEmbedPdfRect(bounds),
          segmentRects: segs.map(toEmbedPdfRect),
          strokeColor,
          color: strokeColor,
          opacity: clampOpacity(input.opacity, input.kind === "highlight" ? 0.35 : 1),
        } as PdfAnnotationObject,
      }
    }
    case "text": {
      const strokeColor = input.strokeColor ?? input.color ?? "#FCC419"
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.TEXT,
          contents: input.contents ?? "",
          strokeColor,
          color: strokeColor,
          opacity: clampOpacity(input.opacity, 1),
          name: input.name ?? PdfAnnotationName.Comment,
          flags: input.flags ? [...input.flags] : ["print", "noZoom", "noRotate"],
        },
      }
    }
    case "freeText": {
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.FREETEXT,
          contents: input.contents,
          fontFamily: input.fontFamily ?? PdfStandardFont.Helvetica,
          fontSize: Number.isFinite(input.fontSize) && (input.fontSize as number) > 0 ? (input.fontSize as number) : 12,
          fontColor: input.fontColor ?? input.strokeColor ?? "#111827",
          textAlign: input.textAlign ?? PdfTextAlignment.Left,
          verticalAlign: input.verticalAlign ?? PdfVerticalAlignment.Top,
          opacity: clampOpacity(input.opacity, 1),
          color: input.backgroundColor ?? input.color ?? "transparent",
          strokeColor: input.strokeColor ?? "#374151",
          strokeWidth: input.strokeWidth ?? 0,
        },
      }
    }
    case "square":
    case "circle": {
      const subtype = input.kind === "square" ? PdfAnnotationSubtype.SQUARE : PdfAnnotationSubtype.CIRCLE
      return {
        annotation: {
          ...base,
          type: subtype,
          flags: baseFlags,
          strokeColor: input.strokeColor ?? "#1971C2",
          color: input.fillColor ?? input.color ?? "transparent",
          opacity: clampOpacity(input.opacity, 1),
          strokeWidth: input.strokeWidth ?? 2,
          strokeStyle: input.strokeStyle ?? PdfAnnotationBorderStyle.SOLID,
        },
      }
    }
    case "line":
    case "lineArrow": {
      const start = input.start
      const end = input.end
      const minX = Math.min(start.x, end.x)
      const minY = Math.min(start.y, end.y)
      const width = Math.max(2, Math.abs(end.x - start.x))
      const height = Math.max(2, Math.abs(end.y - start.y))
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.LINE,
          rect: toEmbedPdfRect({ x: minX, y: minY, width, height }),
          linePoints: { start, end },
          lineEndings: {
            start: input.startEnding ?? PdfAnnotationLineEnding.None,
            end: input.endEnding ?? (input.kind === "lineArrow" ? PdfAnnotationLineEnding.ClosedArrow : PdfAnnotationLineEnding.None),
          },
          strokeColor: input.strokeColor ?? "#1971C2",
          color: input.color ?? "transparent",
          opacity: clampOpacity(input.opacity, 1),
          strokeWidth: input.strokeWidth ?? 2,
          strokeStyle: input.strokeStyle ?? PdfAnnotationBorderStyle.SOLID,
        },
      }
    }
    case "ink": {
      const inkList = input.strokes.map((points) => ({ points: points.map((p) => ({ x: p.x, y: p.y })) }))
      let minX = Number.POSITIVE_INFINITY
      let minY = Number.POSITIVE_INFINITY
      let maxX = Number.NEGATIVE_INFINITY
      let maxY = Number.NEGATIVE_INFINITY
      for (const stroke of inkList) {
        for (const p of stroke.points) {
          minX = Math.min(minX, p.x)
          minY = Math.min(minY, p.y)
          maxX = Math.max(maxX, p.x)
          maxY = Math.max(maxY, p.y)
        }
      }
      const inkRect = Number.isFinite(minX)
        ? { x: minX, y: minY, width: Math.max(2, maxX - minX), height: Math.max(2, maxY - minY) }
        : input.rect
      const strokeColor = input.strokeColor ?? input.color ?? "#111827"
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.INK,
          rect: toEmbedPdfRect(inkRect),
          inkList,
          strokeColor,
          color: strokeColor,
          opacity: clampOpacity(input.opacity, 1),
          strokeWidth: input.strokeWidth ?? 2,
        },
      }
    }
    case "stamp": {
      let context: AnnotationContextMap[PdfAnnotationSubtype.STAMP] | undefined
      if (input.imageBytes) {
        context = {
          data: input.imageBytes,
          ...(input.mimeType ? { mimeType: input.mimeType } : {}),
        }
      } else if (input.imageData) {
        context = { imageData: input.imageData }
      }
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.STAMP,
          name: input.name ?? (context ? PdfAnnotationName.Image : PdfAnnotationName.Approved),
        },
        ...(context ? { context } : {}),
      }
    }
    case "redact": {
      const segs = input.segmentRects?.length ? input.segmentRects : [input.rect]
      const bounds = computeBoundingRect(segs, input.rect)
      return {
        annotation: {
          ...base,
          type: PdfAnnotationSubtype.REDACT,
          rect: toEmbedPdfRect(bounds),
          segmentRects: segs.map(toEmbedPdfRect),
          color: input.color ?? "#000000",
          overlayColor: input.overlayColor ?? "#000000",
          strokeColor: input.strokeColor ?? "#E03131",
          opacity: clampOpacity(input.opacity, 1),
          ...(input.overlayText ? { overlayText: input.overlayText } : {}),
          ...(input.fontSize ? { fontSize: input.fontSize } : {}),
          ...(input.fontColor ? { fontColor: input.fontColor } : {}),
        },
      }
    }
  }
}

/**
 * Translate a canonical-space `PdfAnnotationCreateInput` into a classic-xref
 * `IncrementalAnnotationSpec` (in PDF bottom-left coordinates). Returns `null`
 * for annotation kinds that require binary streams (ink, stamp, line endings).
 */
export function toIncrementalAnnotationSpec(
  page: PdfRenderPageInfo,
  id: string,
  input: PdfAnnotationCreateInput,
  defaultAuthor?: string,
): IncrementalAnnotationSpec | null {
  const subtypeMap: Partial<Record<PdfAnnotationCreateKind, IncrementalAnnotationSubtype>> = {
    text: "Text",
    freeText: "FreeText",
    highlight: "Highlight",
    underline: "Underline",
    strikeout: "StrikeOut",
    squiggly: "Squiggly",
    square: "Square",
    circle: "Circle",
    redact: "Redact",
  }
  const subtype = subtypeMap[input.kind]
  if (!subtype) return null

  const toPdfRect = (r: PdfRenderRect): [number, number, number, number] => [
    r.x,
    page.height - (r.y + r.height),
    r.x + r.width,
    page.height - r.y,
  ]

  const rect = toPdfRect(input.rect)
  const color = parseHexColorToRgb(input.strokeColor ?? input.color)
  const interiorColor =
    input.kind === "square" || input.kind === "circle"
      ? parseHexColorToRgb(input.fillColor ?? input.color)
      : input.kind === "freeText"
        ? parseHexColorToRgb(input.backgroundColor)
        : input.kind === "redact"
          ? parseHexColorToRgb(input.color ?? "#000000")
          : undefined

  let quadPoints: number[] | undefined
  if (
    input.kind === "highlight" ||
    input.kind === "underline" ||
    input.kind === "strikeout" ||
    input.kind === "squiggly" ||
    input.kind === "redact"
  ) {
    const segs = input.segmentRects?.length ? input.segmentRects : [input.rect]
    quadPoints = []
    for (const seg of segs) {
      const [llx, lly, urx, ury] = toPdfRect(seg)
      // PDF QuadPoints order: UL, UR, LL, LR
      quadPoints.push(llx, ury, urx, ury, llx, lly, urx, lly)
    }
  }

  return {
    id,
    pageIndex: page.index,
    subtype,
    rect,
    ...(input.contents !== undefined ? { contents: input.contents } : {}),
    ...((input.author ?? defaultAuthor) ? { author: input.author ?? defaultAuthor } : {}),
    ...(input.subject ? { subject: input.subject } : {}),
    ...(color ? { color } : {}),
    ...(interiorColor ? { interiorColor } : {}),
    ...(input.opacity !== undefined ? { opacity: input.opacity } : {}),
    ...(quadPoints ? { quadPoints } : {}),
    ...(input.kind === "freeText" && input.fontSize ? { fontSize: input.fontSize } : {}),
    ...(input.strokeWidth !== undefined ? { borderWidth: input.strokeWidth } : {}),
    ...(input.kind === "redact" && input.overlayText ? { overlayText: input.overlayText } : {}),
  }
}

/**
 * Resolve line-grouped canonical bounding rectangles for a `[charIndex, charIndex + charCount)`
 * slice from PDFium's `PdfPageGeometry`. Used by `highlight_text_range` and `mark_redaction`.
 */
export function resolveTextRangeRects(
  geometry: PdfPageGeometry,
  charIndex: number,
  charCount: number,
): PdfRenderRect[] {
  if (!Number.isFinite(charIndex) || !Number.isFinite(charCount) || charCount <= 0) return []
  const start = Math.max(0, Math.floor(charIndex))
  const end = start + Math.floor(charCount)
  const boxes: PdfRenderRect[] = []
  for (const run of geometry.runs) {
    const runStart = run.charStart
    const runEnd = run.charStart + run.glyphs.length
    if (runEnd <= start || runStart >= end) continue
    const from = Math.max(0, start - runStart)
    const to = Math.min(run.glyphs.length, end - runStart)
    for (let i = from; i < to; i++) {
      const g = run.glyphs[i]
      if (!g || g.flags === 2 || !(g.width > 0) || !(g.height > 0)) continue
      boxes.push({ x: g.x, y: g.y, width: g.width, height: g.height })
    }
  }
  if (!boxes.length) return []

  // Merge adjacent glyphs on the same visual baseline into clean line rects.
  const merged: PdfRenderRect[] = []
  for (const box of boxes) {
    const prev = merged[merged.length - 1]
    if (prev) {
      const prevCenterY = prev.y + prev.height / 2
      const boxCenterY = box.y + box.height / 2
      const tolerance = Math.max(prev.height, box.height) * 0.6
      if (Math.abs(prevCenterY - boxCenterY) <= tolerance) {
        const left = Math.min(prev.x, box.x)
        const top = Math.min(prev.y, box.y)
        const right = Math.max(prev.x + prev.width, box.x + box.width)
        const bottom = Math.max(prev.y + prev.height, box.y + box.height)
        prev.x = left
        prev.y = top
        prev.width = right - left
        prev.height = bottom - top
        continue
      }
    }
    merged.push({ ...box })
  }
  return merged
}

/**
 * Convert a PDFium annotation subtype enum value into a stable lowercase label.
 */
export function pdfAnnotationSubtypeLabel(type: PdfAnnotationSubtype | undefined): string {
  switch (type) {
    case PdfAnnotationSubtype.TEXT: return "text"
    case PdfAnnotationSubtype.LINK: return "link"
    case PdfAnnotationSubtype.FREETEXT: return "freeText"
    case PdfAnnotationSubtype.LINE: return "line"
    case PdfAnnotationSubtype.SQUARE: return "square"
    case PdfAnnotationSubtype.CIRCLE: return "circle"
    case PdfAnnotationSubtype.POLYGON: return "polygon"
    case PdfAnnotationSubtype.POLYLINE: return "polyline"
    case PdfAnnotationSubtype.HIGHLIGHT: return "highlight"
    case PdfAnnotationSubtype.UNDERLINE: return "underline"
    case PdfAnnotationSubtype.SQUIGGLY: return "squiggly"
    case PdfAnnotationSubtype.STRIKEOUT: return "strikeout"
    case PdfAnnotationSubtype.STAMP: return "stamp"
    case PdfAnnotationSubtype.INK: return "ink"
    case PdfAnnotationSubtype.WIDGET: return "widget"
    case PdfAnnotationSubtype.REDACT: return "redact"
    default: return "annotation"
  }
}

import { pdfCanonicalRectToDisplay, pdfQuarterTurns } from "./pdf-coordinate-transform"
import type {
  PdfPageTextLayer,
  PdfPageTextLayerGlyph,
  PdfRenderPageInfo,
  PdfRotation,
} from "./pdf-render-runtime"

/**
 * Matches CJK ideographs, Radicals, Kana, Hangul, CJK symbols/punctuation,
 * compatibility ideographs, and fullwidth forms commonly missing from PDFium
 * WASM when a PDF references non-embedded CID fonts (e.g. `STSong-Light`).
 */
export const CJK_GLYPH_PATTERN =
  /[\u2E80-\u2EFF\u2F00-\u2FDF\u3000-\u303F\u3040-\u309F\u30A0-\u30FF\u3100-\u312F\u3130-\u318F\u3200-\u32FF\u3300-\u33FF\u3400-\u4DBF\u4E00-\u9FFF\uAC00-\uD7AF\uF900-\uFAFF\uFE30-\uFE4F\uFF00-\uFFEF]/u

/**
 * Offline system CJK font stack. Produces zero network requests and satisfies
 * strict CSP (`default-src 'self'`).
 */
export const OFFLINE_CJK_FONT_STACK =
  '"PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans CJK SC", "Noto Sans SC", "WenQuanYi Micro Hei", "Source Han Sans SC", "SimHei", "SimSun", "Yu Gothic", "Malgun Gothic", sans-serif'

/** Minimum fraction of contrasting pixels inside a glyph box to treat it as already inked. */
const UNRENDERED_INK_RATIO_THRESHOLD = 0.01
/** Per-channel delta from the local background color to count a pixel as ink. */
const INK_CHANNEL_DELTA = 30
/** Alpha threshold below which pixels are treated as transparent. */
const INK_ALPHA_THRESHOLD = 20

export interface UnrenderedCjkGlyph {
  glyph: PdfPageTextLayerGlyph
  /** True when the local background around the glyph is dark (luminance <= 128). */
  darkBackground: boolean
}

export interface CompositeCjkFallbackOptions {
  /** User rotation added on top of the page's intrinsic `/Rotate`. */
  rotation: PdfRotation
  /** Optional abort signal checked before/after async decode and encode steps. */
  signal?: AbortSignal
}

function isCjkCandidateGlyph(glyph: PdfPageTextLayerGlyph): boolean {
  if (glyph.unmapped || !glyph.text) return false
  if (!(glyph.rect.width > 0) || !(glyph.rect.height > 0)) return false
  if (/^\s+$/u.test(glyph.text)) return false
  return CJK_GLYPH_PATTERN.test(glyph.text)
}

/** Fast check for whether a text layer contains any CJK glyphs eligible for fallback compositing. */
export function hasMissingCjkCandidateGlyphs(layer: PdfPageTextLayer | undefined): boolean {
  if (!layer || layer.glyphs.length === 0) return false
  return layer.glyphs.some(isCjkCandidateGlyph)
}

function sampleLocalBackground(
  pixels: Uint8ClampedArray,
  width: number,
  height: number,
  minX: number,
  minY: number,
  maxX: number,
  maxY: number,
): { r: number; g: number; b: number; luminance: number } {
  const corners = [
    [minX, minY],
    [maxX, minY],
    [minX, maxY],
    [maxX, maxY],
  ] as const
  let rSum = 0
  let gSum = 0
  let bSum = 0
  let count = 0
  for (const [cx, cy] of corners) {
    if (cx < 0 || cy < 0 || cx >= width || cy >= height) continue
    const offset = (cy * width + cx) * 4
    if (pixels[offset + 3] <= INK_ALPHA_THRESHOLD) continue
    rSum += pixels[offset]
    gSum += pixels[offset + 1]
    bSum += pixels[offset + 2]
    count += 1
  }
  if (count === 0) return { r: 255, g: 255, b: 255, luminance: 255 }
  const r = Math.round(rSum / count)
  const g = Math.round(gSum / count)
  const b = Math.round(bSum / count)
  const luminance = 0.2126 * r + 0.7152 * g + 0.0722 * b
  return { r, g, b, luminance }
}

/**
 * Inspect an RGBA bitmap buffer and return CJK glyphs whose display bounding
 * box contains virtually no contrasting ink pixels (leaving embedded CJK
 * fonts completely untouched).
 */
export function findUnrenderedCjkGlyphs(
  pixels: Uint8ClampedArray,
  width: number,
  height: number,
  pageInfo: PdfRenderPageInfo,
  layer: PdfPageTextLayer,
  userRotation: PdfRotation,
): UnrenderedCjkGlyph[] {
  if (!(width > 0) || !(height > 0) || pixels.length < width * height * 4) return []
  const quarterTurns = pdfQuarterTurns(pageInfo, userRotation)
  const displayWidth = quarterTurns % 2 ? pageInfo.height : pageInfo.width
  const displayHeight = quarterTurns % 2 ? pageInfo.width : pageInfo.height
  if (!(displayWidth > 0) || !(displayHeight > 0)) return []

  const scaleX = width / displayWidth
  const scaleY = height / displayHeight
  const missing: UnrenderedCjkGlyph[] = []

  for (const glyph of layer.glyphs) {
    if (!isCjkCandidateGlyph(glyph)) continue
    const displayed = pdfCanonicalRectToDisplay(pageInfo, glyph.rect, userRotation, 1)
    const minX = Math.max(0, Math.floor(displayed.x * scaleX))
    const minY = Math.max(0, Math.floor(displayed.y * scaleY))
    const maxX = Math.min(width - 1, Math.ceil((displayed.x + displayed.width) * scaleX) - 1)
    const maxY = Math.min(height - 1, Math.ceil((displayed.y + displayed.height) * scaleY) - 1)
    if (maxX < minX || maxY < minY) continue

    const bg = sampleLocalBackground(pixels, width, height, minX, minY, maxX, maxY)
    let inkPixels = 0
    let totalPixels = 0
    for (let y = minY; y <= maxY; y += 1) {
      for (let x = minX; x <= maxX; x += 1) {
        const offset = (y * width + x) * 4
        const a = pixels[offset + 3]
        totalPixels += 1
        if (a <= INK_ALPHA_THRESHOLD) continue
        if (
          Math.abs(pixels[offset] - bg.r) > INK_CHANNEL_DELTA ||
          Math.abs(pixels[offset + 1] - bg.g) > INK_CHANNEL_DELTA ||
          Math.abs(pixels[offset + 2] - bg.b) > INK_CHANNEL_DELTA
        ) {
          inkPixels += 1
        }
      }
    }
    if (totalPixels === 0) continue
    if (inkPixels / totalPixels < UNRENDERED_INK_RATIO_THRESHOLD) {
      missing.push({ glyph, darkBackground: bg.luminance <= 128 })
    }
  }

  return missing
}

interface CanvasLike {
  width: number
  height: number
  getContext(type: "2d", options?: { willReadFrequently?: boolean }): CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D | null
  convertToBlob?(options?: { type?: string }): Promise<Blob>
  toBlob?(callback: (blob: Blob | null) => void, type?: string): void
}

function createCanvas(width: number, height: number): CanvasLike | null {
  if (typeof OffscreenCanvas === "function") {
    return new OffscreenCanvas(width, height) as unknown as CanvasLike
  }
  if (typeof document !== "undefined" && typeof document.createElement === "function") {
    const canvas = document.createElement("canvas")
    canvas.width = width
    canvas.height = height
    return canvas as unknown as CanvasLike
  }
  return null
}

async function decodeBlobToDrawable(
  blob: Blob,
): Promise<{
  drawable: ImageBitmap | HTMLImageElement
  width: number
  height: number
  cleanup: () => void
} | null> {
  if (typeof createImageBitmap === "function") {
    const bitmap = await createImageBitmap(blob)
    return {
      drawable: bitmap,
      width: bitmap.width,
      height: bitmap.height,
      cleanup: () => bitmap.close?.(),
    }
  }
  if (typeof Image === "undefined" || typeof URL === "undefined" || typeof URL.createObjectURL !== "function") {
    return null
  }
  const url = URL.createObjectURL(blob)
  try {
    const image = new Image()
    image.src = url
    if (typeof image.decode === "function") {
      await image.decode()
    } else {
      await new Promise<void>((resolve, reject) => {
        image.onload = () => resolve()
        image.onerror = () => reject(new Error("Failed to decode rendered PDF image."))
      })
    }
    return {
      drawable: image,
      width: image.naturalWidth,
      height: image.naturalHeight,
      cleanup: () => URL.revokeObjectURL(url),
    }
  } catch {
    URL.revokeObjectURL(url)
    return null
  }
}

async function canvasToPngBlob(canvas: CanvasLike): Promise<Blob | null> {
  if (typeof canvas.convertToBlob === "function") {
    return canvas.convertToBlob({ type: "image/png" })
  }
  if (typeof canvas.toBlob === "function") {
    return new Promise<Blob | null>((resolve) => {
      canvas.toBlob!((result) => resolve(result), "image/png")
    })
  }
  return null
}

function applyPageCanvasTransform(
  ctx: CanvasRenderingContext2D | OffscreenCanvasRenderingContext2D,
  pageInfo: PdfRenderPageInfo,
  userRotation: PdfRotation,
  bitmapWidth: number,
  bitmapHeight: number,
): void {
  const quarterTurns = pdfQuarterTurns(pageInfo, userRotation)
  const displayWidth = quarterTurns % 2 ? pageInfo.height : pageInfo.width
  const displayHeight = quarterTurns % 2 ? pageInfo.width : pageInfo.height
  const sx = bitmapWidth / displayWidth
  const sy = bitmapHeight / displayHeight
  if (quarterTurns === 1) {
    ctx.setTransform(0, sy, -sx, 0, pageInfo.height * sx, 0)
  } else if (quarterTurns === 2) {
    ctx.setTransform(-sx, 0, 0, -sy, pageInfo.width * sx, pageInfo.height * sy)
  } else if (quarterTurns === 3) {
    ctx.setTransform(0, -sy, sx, 0, 0, pageInfo.width * sy)
  } else {
    ctx.setTransform(sx, 0, 0, sy, 0, 0)
  }
}

/**
 * Composite unrendered CJK glyphs onto a rasterized PDF page PNG using the
 * exact canonical PDFium glyph boxes and an offline system font stack.
 *
 * Returns the original `blob` untouched when:
 * - the page has no CJK glyphs,
 * - all CJK glyphs are already inked (embedded fonts),
 * - canvas/image decoding is unavailable (e.g. Node unit tests), or
 * - the operation is aborted or encounters a canvas error.
 */
export async function compositeUnrenderedCjkGlyphs(
  blob: Blob,
  pageInfo: PdfRenderPageInfo,
  layer: PdfPageTextLayer | undefined,
  options: CompositeCjkFallbackOptions,
): Promise<Blob> {
  if (options.signal?.aborted || !hasMissingCjkCandidateGlyphs(layer) || !layer) return blob
  if (typeof OffscreenCanvas !== "function" && (typeof document === "undefined" || typeof document.createElement !== "function")) {
    return blob
  }

  let decoded: Awaited<ReturnType<typeof decodeBlobToDrawable>> = null
  try {
    decoded = await decodeBlobToDrawable(blob)
    if (!decoded || options.signal?.aborted) return blob
    const { drawable, width, height } = decoded
    if (!(width > 0) || !(height > 0)) return blob

    const canvas = createCanvas(width, height)
    const ctx = canvas?.getContext("2d", { willReadFrequently: true })
    if (!canvas || !ctx) return blob

    ctx.drawImage(drawable as CanvasImageSource, 0, 0, width, height)
    const imageData = ctx.getImageData(0, 0, width, height)
    const missing = findUnrenderedCjkGlyphs(
      imageData.data,
      width,
      height,
      pageInfo,
      layer,
      options.rotation,
    )
    if (missing.length === 0 || options.signal?.aborted) return blob

    ctx.save()
    applyPageCanvasTransform(ctx, pageInfo, options.rotation, width, height)
    ctx.textAlign = "center"
    ctx.textBaseline = "middle"
    for (const { glyph, darkBackground } of missing) {
      const { x, y, width: gw, height: gh } = glyph.rect
      const fontSize = Math.max(1, Math.min(gh, gw > 0 ? gw * 1.05 : gh))
      ctx.font = `${fontSize}px ${OFFLINE_CJK_FONT_STACK}`
      ctx.fillStyle = darkBackground ? "#f8fafc" : "#111111"
      ctx.fillText(glyph.text, x + gw / 2, y + gh / 2)
    }
    ctx.restore()

    const composited = await canvasToPngBlob(canvas)
    return composited && composited.size > 0 ? composited : blob
  } catch {
    return blob
  } finally {
    decoded?.cleanup()
  }
}

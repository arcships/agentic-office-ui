import type { OfficeFormat } from "@arcships/office-interaction"
import { formatCanonicalHandle } from "./canonical-handle"
import {
  bytesToBase64,
  type BoxRect,
  type DualCoordinates,
  type MarkEntry,
  type NativeBox,
  type NativeCoordinateUnit,
  type PreviewRegion,
} from "./protocol"
import { findDocxBodyNodeSpans, parseXlsxSheets } from "./query-engine"
import type { ManagedOfficeSession } from "./runtime"
import {
  crc32,
  decodeUtf8,
  getXmlAttr,
  isZipBytes,
  unzipArchive,
  zlibStore,
} from "./zip-utils"

export interface PreviewBox {
  id: string
  type: string
  label?: string
  x: number
  y: number
  width: number
  height: number
  handle?: string
  dualCoordinates?: DualCoordinates
}

export interface PreviewCaptureHookResult {
  bytes: Uint8Array
  width: number
  height: number
  boxes?: PreviewBox[]
}

export type PreviewCaptureHook = (options: {
  pageIndex?: number
  width?: number
  height?: number
}) => Promise<PreviewCaptureHookResult> | PreviewCaptureHookResult

export interface CapturePreviewOptions {
  pageIndex?: number
  width?: number
  height?: number
  encoding?: "bytes" | "base64"
  includeDualCoordinates?: boolean
  annotateMarks?: boolean
  region?: PreviewRegion
  maxDimension?: number
  hook?: PreviewCaptureHook
  overrideBytes?: Uint8Array
}

export interface CapturePreviewResult {
  sessionId: string
  format: OfficeFormat
  pageIndex: number
  width: number
  height: number
  mimeType: "image/png"
  encoding: "bytes" | "base64"
  byteLength: number
  bytes?: Uint8Array<ArrayBuffer>
  base64?: string
  boxes: PreviewBox[]
  marks?: MarkEntry[]
  regionApplied?: boolean
  region?: PreviewRegion
  source: "hook" | "headless-wireframe"
}

const PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])

const DEFAULT_DOCX_PAGE_TWIPS = { width: 12_240, height: 15_840, margin: 1_440 }
const DEFAULT_PPTX_SLIDE_EMU = { width: 12_192_000, height: 6_858_000 }
const DEFAULT_OFD_PAGE_MM = { width: 210, height: 297 }
const DEFAULT_PDF_PAGE_PT = { width: 612, height: 792 }

function clamp01(value: number): number {
  if (!Number.isFinite(value)) return 0
  return Math.max(0, Math.min(1, value))
}

function buildDualCoordinates(
  pxBox: BoxRect,
  canvasW: number,
  canvasH: number,
  nativeBox: NativeBox,
): DualCoordinates {
  const safeW = Math.max(1, canvasW)
  const safeH = Math.max(1, canvasH)
  const x = clamp01(pxBox.x / safeW)
  const y = clamp01(pxBox.y / safeH)
  const width = clamp01(Math.min(pxBox.width / safeW, 1 - x))
  const height = clamp01(Math.min(pxBox.height / safeH, 1 - y))
  return {
    pxBox: { x: pxBox.x, y: pxBox.y, width: pxBox.width, height: pxBox.height },
    normBox: { x, y, width, height },
    nativeBox,
  }
}

function defaultNativeUnitForFormat(format: OfficeFormat): NativeCoordinateUnit {
  switch (format) {
    case "pptx":
      return "emu"
    case "ofd":
      return "mm"
    case "docx":
      return "twips"
    case "pdf":
    case "xlsx":
    default:
      return "pt"
  }
}

function defaultNativeSizeForFormat(format: OfficeFormat): { width: number; height: number; unit: NativeCoordinateUnit } {
  switch (format) {
    case "pptx":
      return { ...DEFAULT_PPTX_SLIDE_EMU, unit: "emu" }
    case "ofd":
      return { ...DEFAULT_OFD_PAGE_MM, unit: "mm" }
    case "docx":
      return { width: DEFAULT_DOCX_PAGE_TWIPS.width, height: DEFAULT_DOCX_PAGE_TWIPS.height, unit: "twips" }
    case "pdf":
    case "xlsx":
    default:
      return { ...DEFAULT_PDF_PAGE_PT, unit: defaultNativeUnitForFormat(format) }
  }
}

function ensureBoxDualCoords(
  box: PreviewBox,
  format: OfficeFormat,
  canvasW: number,
  canvasH: number,
): PreviewBox {
  if (box.dualCoordinates) return box
  const nativeSize = defaultNativeSizeForFormat(format)
  const nativeBox: NativeBox = {
    x: Math.round((box.x / Math.max(1, canvasW)) * nativeSize.width),
    y: Math.round((box.y / Math.max(1, canvasH)) * nativeSize.height),
    width: Math.round((box.width / Math.max(1, canvasW)) * nativeSize.width),
    height: Math.round((box.height / Math.max(1, canvasH)) * nativeSize.height),
    unit: nativeSize.unit,
  }
  return {
    ...box,
    dualCoordinates: buildDualCoordinates(
      { x: box.x, y: box.y, width: box.width, height: box.height },
      canvasW,
      canvasH,
      nativeBox,
    ),
  }
}

function normalizeRegion(raw: PreviewRegion): PreviewRegion {
  const x = clamp01(raw.x)
  const y = clamp01(raw.y)
  const maxW = Math.max(0.001, 1 - x)
  const maxH = Math.max(0.001, 1 - y)
  const width = Math.max(0.001, Math.min(maxW, Number.isFinite(raw.width) ? raw.width : maxW))
  const height = Math.max(0.001, Math.min(maxH, Number.isFinite(raw.height) ? raw.height : maxH))
  return { x, y, width, height }
}

function makePngChunk(type: string, data: Uint8Array): Uint8Array {
  const chunk = new Uint8Array(12 + data.byteLength)
  const view = new DataView(chunk.buffer)
  view.setUint32(0, data.byteLength, false)
  chunk[4] = type.charCodeAt(0)
  chunk[5] = type.charCodeAt(1)
  chunk[6] = type.charCodeAt(2)
  chunk[7] = type.charCodeAt(3)
  chunk.set(data, 8)
  const crc = crc32(chunk.subarray(4, 8 + data.byteLength))
  view.setUint32(8 + data.byteLength, crc, false)
  return chunk
}

/**
 * Pure TypeScript RGBA PNG encoder (signature + IHDR + stored zlib IDAT + IEND).
 * Generates 100% standards-compliant PNG bytes in browsers and Node.js with zero deps.
 */
export function encodeRgbaPng(width: number, height: number, rgba: Uint8Array): Uint8Array<ArrayBuffer> {
  const w = Math.max(1, Math.floor(width))
  const h = Math.max(1, Math.floor(height))
  const stride = w * 4
  const scanlines = new Uint8Array(h * (1 + stride))
  for (let y = 0; y < h; y += 1) {
    const outRow = y * (1 + stride)
    scanlines[outRow] = 0x00 // filter type None
    scanlines.set(rgba.subarray(y * stride, y * stride + stride), outRow + 1)
  }

  const ihdrData = new Uint8Array(13)
  const ihdrView = new DataView(ihdrData.buffer)
  ihdrView.setUint32(0, w, false)
  ihdrView.setUint32(4, h, false)
  ihdrData[8] = 8 // bit depth
  ihdrData[9] = 6 // color type RGBA
  ihdrData[10] = 0 // compression deflate
  ihdrData[11] = 0 // filter method 0
  ihdrData[12] = 0 // no interlace

  const ihdr = makePngChunk("IHDR", ihdrData)
  const idat = makePngChunk("IDAT", zlibStore(scanlines))
  const iend = makePngChunk("IEND", new Uint8Array(0))

  const totalLen = PNG_SIGNATURE.byteLength + ihdr.byteLength + idat.byteLength + iend.byteLength
  const out = new Uint8Array(new ArrayBuffer(totalLen))
  let offset = 0
  out.set(PNG_SIGNATURE, offset); offset += PNG_SIGNATURE.byteLength
  out.set(ihdr, offset); offset += ihdr.byteLength
  out.set(idat, offset); offset += idat.byteLength
  out.set(iend, offset)
  return out
}

function paethPredictor(a: number, b: number, c: number): number {
  const p = a + b - c
  const pa = Math.abs(p - a)
  const pb = Math.abs(p - b)
  const pc = Math.abs(p - c)
  if (pa <= pb && pa <= pc) return a
  if (pb <= pc) return b
  return c
}

/**
 * Pure TypeScript PNG decoder supporting 8-bit non-interlaced RGB/RGBA PNGs
 * using Web Streams `DecompressionStream("deflate")`. Returns `null` if the
 * PNG variant or runtime decompression stream is unavailable.
 */
async function decodeRgbaPng(
  pngBytes: Uint8Array,
): Promise<{ width: number; height: number; rgba: Uint8Array } | null> {
  if (pngBytes.byteLength < 33) return null
  for (let i = 0; i < PNG_SIGNATURE.byteLength; i += 1) {
    if (pngBytes[i] !== PNG_SIGNATURE[i]) return null
  }
  const view = new DataView(pngBytes.buffer, pngBytes.byteOffset, pngBytes.byteLength)
  let width = 0
  let height = 0
  let bitDepth = 0
  let colorType = 0
  let interlace = 0
  const idatParts: Uint8Array[] = []

  let offset = 8
  while (offset + 8 <= pngBytes.byteLength) {
    const len = view.getUint32(offset, false)
    const type = String.fromCharCode(
      pngBytes[offset + 4]!,
      pngBytes[offset + 5]!,
      pngBytes[offset + 6]!,
      pngBytes[offset + 7]!,
    )
    const dataStart = offset + 8
    const dataEnd = dataStart + len
    if (dataEnd + 4 > pngBytes.byteLength) break
    const data = pngBytes.subarray(dataStart, dataEnd)
    if (type === "IHDR" && len >= 13) {
      width = view.getUint32(dataStart, false)
      height = view.getUint32(dataStart + 4, false)
      bitDepth = data[8]!
      colorType = data[9]!
      interlace = data[12]!
    } else if (type === "IDAT") {
      idatParts.push(data)
    } else if (type === "IEND") {
      break
    }
    offset = dataEnd + 4
  }

  if (width <= 0 || height <= 0 || bitDepth !== 8 || interlace !== 0) return null
  if (colorType !== 6 && colorType !== 2) return null

  const DecompressionStreamCtor = (
    globalThis as {
      DecompressionStream?: new (format: string) => {
        readable: ReadableStream<Uint8Array>
        writable: WritableStream<Uint8Array>
      }
    }
  ).DecompressionStream
  if (typeof DecompressionStreamCtor !== "function") return null

  let idatTotal = 0
  for (const part of idatParts) idatTotal += part.byteLength
  const idatJoined = new Uint8Array(new ArrayBuffer(idatTotal))
  let pos = 0
  for (const part of idatParts) {
    idatJoined.set(part, pos)
    pos += part.byteLength
  }

  let raw: Uint8Array
  try {
    const ds = new DecompressionStreamCtor("deflate")
    const writer = ds.writable.getWriter()
    const reader = ds.readable.getReader()
    const writePromise = writer.write(idatJoined).then(() => writer.close())
    const chunks: Uint8Array[] = []
    let total = 0
    while (true) {
      const { value, done } = await reader.read()
      if (done) break
      if (value && value.byteLength > 0) {
        chunks.push(value)
        total += value.byteLength
      }
    }
    await writePromise
    raw = new Uint8Array(total)
    let outPos = 0
    for (const chunk of chunks) {
      raw.set(chunk, outPos)
      outPos += chunk.byteLength
    }
  } catch {
    return null
  }

  const bpp = colorType === 6 ? 4 : 3
  const stride = width * bpp
  if (raw.byteLength < height * (1 + stride)) return null

  const unfiltered = new Uint8Array(height * stride)
  for (let y = 0; y < height; y += 1) {
    const rowIn = y * (1 + stride)
    const filter = raw[rowIn]!
    const rowOut = y * stride
    const prevRowOut = (y - 1) * stride
    for (let x = 0; x < stride; x += 1) {
      const byte = raw[rowIn + 1 + x]!
      const left = x >= bpp ? unfiltered[rowOut + x - bpp]! : 0
      const up = y > 0 ? unfiltered[prevRowOut + x]! : 0
      const upLeft = y > 0 && x >= bpp ? unfiltered[prevRowOut + x - bpp]! : 0
      let val = byte
      if (filter === 1) val = (byte + left) & 0xff
      else if (filter === 2) val = (byte + up) & 0xff
      else if (filter === 3) val = (byte + Math.floor((left + up) / 2)) & 0xff
      else if (filter === 4) val = (byte + paethPredictor(left, up, upLeft)) & 0xff
      unfiltered[rowOut + x] = val
    }
  }

  if (colorType === 6) {
    return { width, height, rgba: unfiltered }
  }

  const rgba = new Uint8Array(width * height * 4)
  for (let i = 0, j = 0; i < width * height; i += 1, j += 3) {
    rgba[i * 4] = unfiltered[j]!
    rgba[i * 4 + 1] = unfiltered[j + 1]!
    rgba[i * 4 + 2] = unfiltered[j + 2]!
    rgba[i * 4 + 3] = 255
  }
  return { width, height, rgba }
}

function cropAndScaleRgba(
  rgba: Uint8Array,
  canvasW: number,
  canvasH: number,
  region: PreviewRegion,
  maxDimension?: number,
): {
  width: number
  height: number
  rgba: Uint8Array
  cropX: number
  cropY: number
  cropW: number
  cropH: number
  scaleX: number
  scaleY: number
} {
  const cropX = Math.max(0, Math.min(canvasW - 1, Math.floor(region.x * canvasW)))
  const cropY = Math.max(0, Math.min(canvasH - 1, Math.floor(region.y * canvasH)))
  const cropW = Math.max(1, Math.min(canvasW - cropX, Math.round(region.width * canvasW)))
  const cropH = Math.max(1, Math.min(canvasH - cropY, Math.round(region.height * canvasH)))

  let outW = cropW
  let outH = cropH
  if (typeof maxDimension === "number" && Number.isFinite(maxDimension) && maxDimension >= 1) {
    const cap = Math.floor(maxDimension)
    const longest = Math.max(outW, outH)
    if (longest > cap) {
      const ratio = cap / longest
      outW = Math.max(1, Math.round(outW * ratio))
      outH = Math.max(1, Math.round(outH * ratio))
    }
  }

  const out = new Uint8Array(outW * outH * 4)
  for (let dy = 0; dy < outH; dy += 1) {
    const sy = Math.min(canvasH - 1, cropY + Math.floor((dy * cropH) / outH))
    for (let dx = 0; dx < outW; dx += 1) {
      const sx = Math.min(canvasW - 1, cropX + Math.floor((dx * cropW) / outW))
      const srcIdx = (sy * canvasW + sx) * 4
      const dstIdx = (dy * outW + dx) * 4
      out[dstIdx] = rgba[srcIdx]!
      out[dstIdx + 1] = rgba[srcIdx + 1]!
      out[dstIdx + 2] = rgba[srcIdx + 2]!
      out[dstIdx + 3] = rgba[srcIdx + 3]!
    }
  }

  return {
    width: outW,
    height: outH,
    rgba: out,
    cropX,
    cropY,
    cropW,
    cropH,
    scaleX: outW / cropW,
    scaleY: outH / cropH,
  }
}

function drawRect(
  rgba: Uint8Array,
  canvasW: number,
  canvasH: number,
  x: number,
  y: number,
  w: number,
  h: number,
  fill: [number, number, number, number],
  border?: [number, number, number, number],
): void {
  const x0 = Math.max(0, Math.floor(x))
  const y0 = Math.max(0, Math.floor(y))
  const x1 = Math.min(canvasW - 1, Math.floor(x + w))
  const y1 = Math.min(canvasH - 1, Math.floor(y + h))
  if (x1 < x0 || y1 < y0) return

  for (let py = y0; py <= y1; py += 1) {
    for (let px = x0; px <= x1; px += 1) {
      const isBorder = Boolean(border && (px === x0 || px === x1 || py === y0 || py === y1))
      const color = isBorder ? border! : fill
      const i = (py * canvasW + px) * 4
      rgba[i] = color[0]
      rgba[i + 1] = color[1]
      rgba[i + 2] = color[2]
      rgba[i + 3] = color[3]
    }
  }
}

const BITMAP_FONT_3X5: Readonly<Record<string, readonly number[]>> = {
  "0": [0b111, 0b101, 0b101, 0b101, 0b111],
  "1": [0b010, 0b110, 0b010, 0b010, 0b111],
  "2": [0b111, 0b001, 0b111, 0b100, 0b111],
  "3": [0b111, 0b001, 0b111, 0b001, 0b111],
  "4": [0b101, 0b101, 0b111, 0b001, 0b001],
  "5": [0b111, 0b100, 0b111, 0b001, 0b111],
  "6": [0b111, 0b100, 0b111, 0b101, 0b111],
  "7": [0b111, 0b001, 0b001, 0b010, 0b010],
  "8": [0b111, 0b101, 0b111, 0b101, 0b111],
  "9": [0b111, 0b101, 0b111, 0b001, 0b111],
  "#": [0b010, 0b111, 0b010, 0b111, 0b010],
}

function drawMarkBadge(
  rgba: Uint8Array,
  canvasW: number,
  canvasH: number,
  x: number,
  y: number,
  markId: number,
): void {
  const label = `#${markId}`
  const padX = 2
  const padY = 1
  const glyphW = 3
  const glyphH = 5
  const gap = 1
  const badgeW = padX * 2 + label.length * glyphW + (label.length - 1) * gap
  const badgeH = padY * 2 + glyphH
  const bx = Math.max(0, Math.min(canvasW - badgeW - 1, Math.floor(x)))
  const by = Math.max(0, Math.min(canvasH - badgeH - 1, Math.floor(y)))
  drawRect(rgba, canvasW, canvasH, bx, by, badgeW, badgeH, [220, 38, 38, 255], [127, 29, 29, 255])

  let cursorX = bx + padX
  for (let i = 0; i < label.length; i += 1) {
    const ch = label[i]!
    const rows = BITMAP_FONT_3X5[ch]
    if (rows) {
      for (let ry = 0; ry < glyphH; ry += 1) {
        const mask = rows[ry]!
        for (let rx = 0; rx < glyphW; rx += 1) {
          if ((mask & (1 << (glyphW - 1 - rx))) !== 0) {
            const px = cursorX + rx
            const py = by + padY + ry
            if (px >= 0 && px < canvasW && py >= 0 && py < canvasH) {
              const idx = (py * canvasW + px) * 4
              rgba[idx] = 255
              rgba[idx + 1] = 255
              rgba[idx + 2] = 255
              rgba[idx + 3] = 255
            }
          }
        }
      }
    }
    cursorX += glyphW + gap
  }
}

function extractPptxBoxes(
  entries: Map<string, Uint8Array>,
  pageIndex: number,
  width: number,
  height: number,
): PreviewBox[] {
  const presBytes = entries.get("ppt/presentation.xml")
  let slideCx = DEFAULT_PPTX_SLIDE_EMU.width
  let slideCy = DEFAULT_PPTX_SLIDE_EMU.height
  if (presBytes) {
    const szMatch = /<p:sldSz\b([^>]*?)\/?\s*>/u.exec(decodeUtf8(presBytes))
    if (szMatch) {
      const cx = Number(getXmlAttr(szMatch[1] ?? "", "cx"))
      const cy = Number(getXmlAttr(szMatch[1] ?? "", "cy"))
      if (cx > 0) slideCx = cx
      if (cy > 0) slideCy = cy
    }
  }

  const slidePart = `ppt/slides/slide${pageIndex + 1}.xml`
  const slideBytes = entries.get(slidePart)
  if (!slideBytes) return []
  const xml = decodeUtf8(slideBytes)
  const boxes: PreviewBox[] = []
  // Match shapes, graphicFrames (tables), AND pic (images/video/audio media)
  const spRegex = /<p:(sp|graphicFrame|pic)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
  let m: RegExpExecArray | null
  while ((m = spRegex.exec(xml)) !== null) {
    const tag = m[1]!
    const body = m[2] ?? ""
    const cNvPr = /<p:cNvPr\b([^>]*?)\/?\s*>/u.exec(body)
    const id = cNvPr ? (getXmlAttr(cNvPr[1] ?? "", "id") ?? String(boxes.length + 1)) : String(boxes.length + 1)
    const label = cNvPr ? getXmlAttr(cNvPr[1] ?? "", "name") : undefined
    const xfrmMatch = (tag === "graphicFrame" ? /<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/u : /<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/u).exec(body)
    if (!xfrmMatch) continue
    const off = /<a:off\b([^>]*?)\/?\s*>/u.exec(xfrmMatch[1] ?? "")
    const ext = /<a:ext\b([^>]*?)\/?\s*>/u.exec(xfrmMatch[1] ?? "")
    if (!off || !ext) continue
    const ex = Number(getXmlAttr(off[1] ?? "", "x") ?? 0)
    const ey = Number(getXmlAttr(off[1] ?? "", "y") ?? 0)
    const ecx = Number(getXmlAttr(ext[1] ?? "", "cx") ?? 0)
    const ecy = Number(getXmlAttr(ext[1] ?? "", "cy") ?? 0)
    if (ecx <= 0 || ecy <= 0) continue

    const isVideo = tag === "pic" && body.includes("<a:videoFile")
    const isAudio = tag === "pic" && body.includes("<a:audioFile")
    const type = tag === "graphicFrame" ? "table" : isVideo ? "video" : isAudio ? "audio" : tag === "pic" ? "image" : "shape"
    const pxBox: BoxRect = {
      x: Math.round((ex / slideCx) * width),
      y: Math.round((ey / slideCy) * height),
      width: Math.max(4, Math.round((ecx / slideCx) * width)),
      height: Math.max(4, Math.round((ecy / slideCy) * height)),
    }
    const nativeBox: NativeBox = {
      x: ex,
      y: ey,
      width: ecx,
      height: ecy,
      unit: "emu",
    }
    const handle = formatCanonicalHandle({ format: "pptx", slideIndex: pageIndex, elementId: id })
    boxes.push({
      id,
      type,
      ...(label ? { label } : {}),
      ...pxBox,
      handle,
      dualCoordinates: buildDualCoordinates(pxBox, width, height, nativeBox),
    })
  }
  return boxes
}

function extractDocxBoxes(entries: Map<string, Uint8Array>, width: number, height: number): PreviewBox[] {
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) return []
  const xml = decodeUtf8(docBytes)

  let pageWTwips = DEFAULT_DOCX_PAGE_TWIPS.width
  let pageHTwips = DEFAULT_DOCX_PAGE_TWIPS.height
  let marginLeft = DEFAULT_DOCX_PAGE_TWIPS.margin
  let marginRight = DEFAULT_DOCX_PAGE_TWIPS.margin
  let marginTop = DEFAULT_DOCX_PAGE_TWIPS.margin

  const pgSzMatch = /<w:pgSz\b([^>]*?)\/?\s*>/u.exec(xml)
  if (pgSzMatch) {
    const w = Number(getXmlAttr(pgSzMatch[1] ?? "", "w:w"))
    const h = Number(getXmlAttr(pgSzMatch[1] ?? "", "w:h"))
    if (w > 0) pageWTwips = w
    if (h > 0) pageHTwips = h
  }
  const pgMarMatch = /<w:pgMar\b([^>]*?)\/?\s*>/u.exec(xml)
  if (pgMarMatch) {
    const l = Number(getXmlAttr(pgMarMatch[1] ?? "", "w:left"))
    const r = Number(getXmlAttr(pgMarMatch[1] ?? "", "w:right"))
    const t = Number(getXmlAttr(pgMarMatch[1] ?? "", "w:top"))
    if (l >= 0 && Number.isFinite(l)) marginLeft = l
    if (r >= 0 && Number.isFinite(r)) marginRight = r
    if (t >= 0 && Number.isFinite(t)) marginTop = t
  }

  const contentWTwips = Math.max(1_440, pageWTwips - marginLeft - marginRight)
  const nodes = findDocxBodyNodeSpans(xml)
  const boxes: PreviewBox[] = []
  let yTwips = marginTop
  const gapTwips = 240

  for (const node of nodes) {
    if (yTwips >= pageHTwips - 720) break
    const nodeHTwips = node.type === "tbl" ? 2_400 : node.isHeading ? 720 : 600
    const clampedHTwips = Math.min(nodeHTwips, pageHTwips - yTwips - 360)
    if (clampedHTwips <= 0) break

    const nativeBox: NativeBox = {
      x: marginLeft,
      y: yTwips,
      width: contentWTwips,
      height: clampedHTwips,
      unit: "twips",
    }
    const pxBox: BoxRect = {
      x: Math.round((nativeBox.x / pageWTwips) * width),
      y: Math.round((nativeBox.y / pageHTwips) * height),
      width: Math.max(4, Math.round((nativeBox.width / pageWTwips) * width)),
      height: Math.max(4, Math.round((nativeBox.height / pageHTwips) * height)),
    }
    const handle = formatCanonicalHandle({ format: "docx", nodeIndex: node.nodeIndex })
    boxes.push({
      id: handle,
      type: node.type === "tbl" ? "table" : node.isHeading ? "heading" : "paragraph",
      ...(node.text ? { label: node.text.slice(0, 64) } : {}),
      ...pxBox,
      handle,
      dualCoordinates: buildDualCoordinates(pxBox, width, height, nativeBox),
    })
    yTwips += clampedHTwips + gapTwips
  }
  return boxes
}

function extractOfdBoxes(entries: Map<string, Uint8Array>, pageIndex: number, width: number, height: number): PreviewBox[] {
  const pageBytes = entries.get(`Doc_0/Pages/Page_${pageIndex}/Content.xml`)
  if (!pageBytes) return []
  const xml = decodeUtf8(pageBytes)
  let pageW = DEFAULT_OFD_PAGE_MM.width
  let pageH = DEFAULT_OFD_PAGE_MM.height
  const pbMatch = /<(?:\w+:)?PhysicalBox[^>]*>\s*([0-9.\s-]+)\s*<\/(?:\w+:)?PhysicalBox>/iu.exec(xml)
  if (pbMatch) {
    const nums = pbMatch[1]!.trim().split(/\s+/u).map(Number)
    if (nums.length === 4 && nums[2]! > 0 && nums[3]! > 0) {
      pageW = nums[2]!
      pageH = nums[3]!
    }
  }
  const boxes: PreviewBox[] = []
  const objRegex = /<(?:\w+:)?(TextObject|ImageObject|PathObject)\b([^>]*?)\/?\s*>/giu
  let m: RegExpExecArray | null
  while ((m = objRegex.exec(xml)) !== null) {
    const type = m[1]!
    const attrs = m[2] ?? ""
    const id = getXmlAttr(attrs, "ID") ?? String(boxes.length + 1)
    const boundary = getXmlAttr(attrs, "Boundary")
    if (!boundary) continue
    const parts = boundary.trim().split(/\s+/u).map(Number)
    if (parts.length !== 4 || !parts.every(Number.isFinite)) continue
    const nativeBox: NativeBox = {
      x: parts[0]!,
      y: parts[1]!,
      width: parts[2]!,
      height: parts[3]!,
      unit: "mm",
    }
    const pxBox: BoxRect = {
      x: Math.round((nativeBox.x / pageW) * width),
      y: Math.round((nativeBox.y / pageH) * height),
      width: Math.max(4, Math.round((nativeBox.width / pageW) * width)),
      height: Math.max(4, Math.round((nativeBox.height / pageH) * height)),
    }
    const handle = formatCanonicalHandle({ format: "ofd", pageIndex, objectId: id })
    boxes.push({
      id,
      type: type.toLowerCase(),
      ...pxBox,
      handle,
      dualCoordinates: buildDualCoordinates(pxBox, width, height, nativeBox),
    })
  }
  return boxes
}

function renderWireframeRgba(
  width: number,
  height: number,
  boxes: readonly PreviewBox[],
  annotateMarks?: boolean,
): Uint8Array {
  const rgba = new Uint8Array(width * height * 4)
  // Fill crisp white background
  for (let i = 0; i < rgba.byteLength; i += 4) {
    rgba[i] = 255
    rgba[i + 1] = 255
    rgba[i + 2] = 255
    rgba[i + 3] = 255
  }
  // Outer page border
  drawRect(rgba, width, height, 0, 0, width - 1, height - 1, [255, 255, 255, 255], [203, 213, 225, 255])

  // Draw extracted boxes with semantic wireframe tints
  for (let i = 0; i < boxes.length; i += 1) {
    const box = boxes[i]!
    const fill: [number, number, number, number] =
      box.type === "table"
        ? [241, 245, 249, 255]
        : box.type === "shape"
          ? [239, 246, 255, 255]
          : box.type === "video" || box.type === "audio"
            ? [237, 233, 254, 255]
            : box.type === "imageobject" || box.type === "image"
              ? [254, 243, 199, 255]
              : [248, 250, 252, 255]
    const border: [number, number, number, number] =
      box.type === "table"
        ? [71, 85, 105, 255]
        : box.type === "shape"
          ? [37, 99, 235, 255]
          : box.type === "video" || box.type === "audio"
            ? [124, 58, 237, 255]
            : [148, 163, 184, 255]
    drawRect(rgba, width, height, box.x, box.y, box.width, box.height, fill, border)
    if (annotateMarks) {
      drawMarkBadge(rgba, width, height, box.x + 1, box.y + 1, i + 1)
    }
  }

  return rgba
}

function deriveCanonicalHandleFromBox(
  box: PreviewBox,
  format: OfficeFormat,
  pageIndex: number,
  fallbackIndex: number,
): string {
  if (typeof box.handle === "string" && box.handle.trim()) return box.handle.trim()
  const numericMatch = /(\d+)/u.exec(box.id || "")
  switch (format) {
    case "docx":
      return formatCanonicalHandle({ format: "docx", nodeIndex: fallbackIndex })
    case "pptx":
      return formatCanonicalHandle({
        format: "pptx",
        slideIndex: pageIndex,
        elementId: numericMatch ? numericMatch[1]! : String(fallbackIndex + 1),
      })
    case "ofd":
      return formatCanonicalHandle({
        format: "ofd",
        pageIndex,
        objectId: numericMatch ? numericMatch[1]! : String(fallbackIndex + 1),
      })
    case "pdf":
      return formatCanonicalHandle({
        format: "pdf",
        pageIndex,
        annotIndex: fallbackIndex,
      })
    case "xlsx":
    default:
      return formatCanonicalHandle({
        format: "xlsx",
        sheet: "Sheet1",
        range: `A${fallbackIndex + 1}`,
      })
  }
}

function buildMarksFromBoxes(boxes: readonly PreviewBox[], format: OfficeFormat, canvasW: number, canvasH: number): MarkEntry[] {
  const marks: MarkEntry[] = []
  for (let i = 0; i < boxes.length; i += 1) {
    const b = ensureBoxDualCoords(boxes[i]!, format, canvasW, canvasH)
    if (!b.handle) continue
    marks.push({
      markId: i + 1,
      handle: b.handle,
      ...(b.label ? { label: b.label } : {}),
      dualCoordinates: b.dualCoordinates!,
    })
  }
  return marks
}

function transformBoxesForCrop(
  boxes: readonly PreviewBox[],
  cropX: number,
  cropY: number,
  cropW: number,
  cropH: number,
  scaleX: number,
  scaleY: number,
  outW: number,
  outH: number,
): PreviewBox[] {
  const result: PreviewBox[] = []
  for (const box of boxes) {
    const ix0 = Math.max(box.x, cropX)
    const iy0 = Math.max(box.y, cropY)
    const ix1 = Math.min(box.x + box.width, cropX + cropW)
    const iy1 = Math.min(box.y + box.height, cropY + cropH)
    if (ix1 <= ix0 || iy1 <= iy0) continue
    const pxBox: BoxRect = {
      x: Math.round((ix0 - cropX) * scaleX),
      y: Math.round((iy0 - cropY) * scaleY),
      width: Math.max(1, Math.round((ix1 - ix0) * scaleX)),
      height: Math.max(1, Math.round((iy1 - iy0) * scaleY)),
    }
    result.push({
      ...box,
      ...pxBox,
      ...(box.dualCoordinates
        ? {
            dualCoordinates: buildDualCoordinates(
              pxBox,
              outW,
              outH,
              box.dualCoordinates.nativeBox,
            ),
          }
        : {}),
    })
  }
  return result
}

export async function captureSessionPreview(
  session: ManagedOfficeSession,
  options: CapturePreviewOptions = {},
): Promise<CapturePreviewResult> {
  const pageIndex = Math.max(0, Math.floor(options.pageIndex ?? 0))
  const encoding = options.encoding ?? "base64"
  const annotateMarks = options.annotateMarks === true
  const includeDualCoordinates = options.includeDualCoordinates === true || annotateMarks
  const requestedRegion = options.region ? normalizeRegion(options.region) : undefined

  if (typeof options.hook === "function") {
    const hooked = await options.hook({
      pageIndex,
      width: options.width,
      height: options.height,
    })
    let outBytes = new Uint8Array(new ArrayBuffer(hooked.bytes.byteLength))
    outBytes.set(hooked.bytes)
    let outW = hooked.width
    let outH = hooked.height
    let boxes = (hooked.boxes ?? []).map((b, idx) => {
      const withHandle =
        !b.handle && (includeDualCoordinates || annotateMarks)
          ? { ...b, handle: deriveCanonicalHandleFromBox(b, session.format, pageIndex, idx) }
          : b
      return includeDualCoordinates
        ? ensureBoxDualCoords(withHandle, session.format, outW, outH)
        : withHandle
    })
    let regionApplied = false

    if (requestedRegion) {
      const decoded = await decodeRgbaPng(outBytes)
      if (decoded) {
        const cropped = cropAndScaleRgba(
          decoded.rgba,
          decoded.width,
          decoded.height,
          requestedRegion,
          options.maxDimension,
        )
        outBytes = encodeRgbaPng(cropped.width, cropped.height, cropped.rgba)
        outW = cropped.width
        outH = cropped.height
        boxes = transformBoxesForCrop(
          boxes,
          cropped.cropX,
          cropped.cropY,
          cropped.cropW,
          cropped.cropH,
          cropped.scaleX,
          cropped.scaleY,
          outW,
          outH,
        )
        regionApplied = true
      }
    }

    const marks = annotateMarks ? buildMarksFromBoxes(boxes, session.format, outW, outH) : undefined
    return {
      sessionId: session.sessionId,
      format: session.format,
      pageIndex,
      width: outW,
      height: outH,
      mimeType: "image/png",
      encoding,
      byteLength: outBytes.byteLength,
      ...(encoding === "bytes" ? { bytes: outBytes } : { base64: bytesToBase64(outBytes) }),
      boxes,
      ...(marks ? { marks } : {}),
      ...(regionApplied ? { regionApplied: true, region: requestedRegion } : {}),
      source: "hook",
    }
  }

  const defaultW = session.format === "pptx" || session.format === "xlsx" ? 320 : 210
  const defaultH = session.format === "pptx" || session.format === "xlsx" ? 180 : 297
  const width = Math.max(32, Math.min(1280, Math.floor(options.width ?? defaultW)))
  const height = Math.max(32, Math.min(1280, Math.floor(options.height ?? defaultH)))

  let boxes: PreviewBox[] = []
  try {
    if (session.format !== "pdf") {
      const bytes = options.overrideBytes ?? (await session.toBytes())
      if (isZipBytes(bytes)) {
        const entries = await unzipArchive(bytes)
        if (session.format === "pptx") {
          boxes = extractPptxBoxes(entries, pageIndex, width, height)
        } else if (session.format === "docx") {
          boxes = extractDocxBoxes(entries, width, height)
        } else if (session.format === "ofd") {
          boxes = extractOfdBoxes(entries, pageIndex, width, height)
        } else if (session.format === "xlsx") {
          const sheets = parseXlsxSheets(entries)
          const firstSheet = sheets[0]?.name ?? "Sheet1"
          const headerHandle = formatCanonicalHandle({ format: "xlsx", sheet: firstSheet, range: "A1:D1" })
          const bodyHandle = formatCanonicalHandle({ format: "xlsx", sheet: firstSheet, range: "A2:D10" })
          boxes = [
            ensureBoxDualCoords(
              { id: "grid-header", type: "table", label: "Header", x: 16, y: 16, width: width - 32, height: 28, handle: headerHandle },
              "xlsx",
              width,
              height,
            ),
            ensureBoxDualCoords(
              { id: "grid-body", type: "table", label: "Sheet Grid", x: 16, y: 48, width: width - 32, height: height - 64, handle: bodyHandle },
              "xlsx",
              width,
              height,
            ),
          ]
        }
      }
    }
  } catch {
    boxes = []
  }

  if (boxes.length === 0) {
    boxes = [
      ensureBoxDualCoords(
        { id: "page-content", type: "content", label: `${session.format} page ${pageIndex + 1}`, x: 16, y: 16, width: width - 32, height: height - 32 },
        session.format,
        width,
        height,
      ),
    ]
  }

  const baseRgba = renderWireframeRgba(width, height, boxes, annotateMarks)
  let outW = width
  let outH = height
  let outRgba = baseRgba
  let outBoxes = boxes
  let regionApplied = false

  if (requestedRegion) {
    const cropped = cropAndScaleRgba(baseRgba, width, height, requestedRegion, options.maxDimension)
    outW = cropped.width
    outH = cropped.height
    outRgba = cropped.rgba
    outBoxes = transformBoxesForCrop(
      boxes,
      cropped.cropX,
      cropped.cropY,
      cropped.cropW,
      cropped.cropH,
      cropped.scaleX,
      cropped.scaleY,
      outW,
      outH,
    )
    regionApplied = true
  }

  const pngBytes = encodeRgbaPng(outW, outH, outRgba)
  const marks = annotateMarks ? buildMarksFromBoxes(outBoxes, session.format, outW, outH) : undefined

  return {
    sessionId: session.sessionId,
    format: session.format,
    pageIndex,
    width: outW,
    height: outH,
    mimeType: "image/png",
    encoding,
    byteLength: pngBytes.byteLength,
    ...(encoding === "bytes" ? { bytes: pngBytes } : { base64: bytesToBase64(pngBytes) }),
    boxes: outBoxes,
    ...(marks ? { marks } : {}),
    ...(regionApplied ? { regionApplied: true, region: requestedRegion } : {}),
    source: "headless-wireframe",
  }
}

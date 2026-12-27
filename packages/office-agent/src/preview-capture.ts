import type { OfficeFormat } from "@arcships/office-interaction"
import { bytesToBase64 } from "./protocol"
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
  source: "hook" | "headless-wireframe"
}

const PNG_SIGNATURE = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])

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

function extractPptxBoxes(entries: Map<string, Uint8Array>, pageIndex: number, width: number, height: number): PreviewBox[] {
  const presBytes = entries.get("ppt/presentation.xml")
  let slideCx = 12_192_000
  let slideCy = 6_858_000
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
  const spRegex = /<p:(sp|graphicFrame)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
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
    boxes.push({
      id,
      type: tag === "graphicFrame" ? "table" : "shape",
      ...(label ? { label } : {}),
      x: Math.round((ex / slideCx) * width),
      y: Math.round((ey / slideCy) * height),
      width: Math.max(4, Math.round((ecx / slideCx) * width)),
      height: Math.max(4, Math.round((ecy / slideCy) * height)),
    })
  }
  return boxes
}

function extractDocxBoxes(entries: Map<string, Uint8Array>, width: number, height: number): PreviewBox[] {
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) return []
  const xml = decodeUtf8(docBytes)
  const boxes: PreviewBox[] = []
  const marginX = Math.round(width * 0.08)
  const contentW = width - marginX * 2
  let y = Math.round(height * 0.06)
  const pRegex = /<w:(p|tbl)(?:\s[^>]*)?>([\s\S]*?)<\/w:\1>/gu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = pRegex.exec(xml)) !== null && y < height - 20) {
    idx += 1
    const tag = m[1]!
    const h = tag === "tbl" ? 48 : 20
    boxes.push({
      id: `${tag}-${idx}`,
      type: tag === "tbl" ? "table" : "paragraph",
      x: marginX,
      y,
      width: contentW,
      height: Math.min(h, height - y - 10),
    })
    y += h + 8
  }
  return boxes
}

function extractOfdBoxes(entries: Map<string, Uint8Array>, pageIndex: number, width: number, height: number): PreviewBox[] {
  const pageBytes = entries.get(`Doc_0/Pages/Page_${pageIndex}/Content.xml`)
  if (!pageBytes) return []
  const xml = decodeUtf8(pageBytes)
  let pageW = 210
  let pageH = 297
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
    boxes.push({
      id,
      type: type.toLowerCase(),
      x: Math.round((parts[0]! / pageW) * width),
      y: Math.round((parts[1]! / pageH) * height),
      width: Math.max(4, Math.round((parts[2]! / pageW) * width)),
      height: Math.max(4, Math.round((parts[3]! / pageH) * height)),
    })
  }
  return boxes
}

function renderWireframePng(width: number, height: number, boxes: readonly PreviewBox[]): Uint8Array<ArrayBuffer> {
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
  for (const box of boxes) {
    const fill: [number, number, number, number] =
      box.type === "table"
        ? [241, 245, 249, 255]
        : box.type === "shape"
          ? [239, 246, 255, 255]
          : box.type === "imageobject"
            ? [254, 243, 199, 255]
            : [248, 250, 252, 255]
    const border: [number, number, number, number] =
      box.type === "table"
        ? [71, 85, 105, 255]
        : box.type === "shape"
          ? [37, 99, 235, 255]
          : [148, 163, 184, 255]
    drawRect(rgba, width, height, box.x, box.y, box.width, box.height, fill, border)
  }

  return encodeRgbaPng(width, height, rgba)
}

export async function captureSessionPreview(
  session: ManagedOfficeSession,
  options: CapturePreviewOptions = {},
): Promise<CapturePreviewResult> {
  const pageIndex = Math.max(0, Math.floor(options.pageIndex ?? 0))
  const encoding = options.encoding ?? "base64"

  if (typeof options.hook === "function") {
    const hooked = await options.hook({
      pageIndex,
      width: options.width,
      height: options.height,
    })
    const standalone = new Uint8Array(new ArrayBuffer(hooked.bytes.byteLength))
    standalone.set(hooked.bytes)
    return {
      sessionId: session.sessionId,
      format: session.format,
      pageIndex,
      width: hooked.width,
      height: hooked.height,
      mimeType: "image/png",
      encoding,
      byteLength: standalone.byteLength,
      ...(encoding === "bytes" ? { bytes: standalone } : { base64: bytesToBase64(standalone) }),
      boxes: hooked.boxes ?? [],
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
          boxes = [
            { id: "grid-header", type: "table", label: "Header", x: 16, y: 16, width: width - 32, height: 28 },
            { id: "grid-body", type: "table", label: "Sheet Grid", x: 16, y: 48, width: width - 32, height: height - 64 },
          ]
        }
      }
    }
  } catch {
    boxes = []
  }

  if (boxes.length === 0) {
    boxes = [
      { id: "page-content", type: "content", label: `${session.format} page ${pageIndex + 1}`, x: 16, y: 16, width: width - 32, height: height - 32 },
    ]
  }

  const pngBytes = renderWireframePng(width, height, boxes)
  return {
    sessionId: session.sessionId,
    format: session.format,
    pageIndex,
    width,
    height,
    mimeType: "image/png",
    encoding,
    byteLength: pngBytes.byteLength,
    ...(encoding === "bytes" ? { bytes: pngBytes } : { base64: bytesToBase64(pngBytes) }),
    boxes,
    source: "headless-wireframe",
  }
}

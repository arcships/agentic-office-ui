/**
 * Clean-room `[MS-PPT]` (PowerPoint 97-2003 / WPS `.dps` / `.dpt`) binary reader.
 *
 * Uses `@arcships/office-runtime/cfb` (`openCfb`) to read the `PowerPoint Document`
 * and optional `Pictures` streams, iteratively walks 8-byte record headers with
 * strict bounds checks, and converts slides, text runs, shape geometry/fills/strokes,
 * and embedded PNG/JPEG/DIB/GIF BLIPs into an `EditablePptxDeck` plus a standard
 * `.pptx` ZIP archive (`exportPptxDeckBytes`).
 *
 * Zero DOM dependencies, zero new npm packages, Apache-2.0 clean-room.
 */

import { openCfb } from "@arcships/office-runtime/cfb"
import { OfficeLoadError } from "@arcships/office-runtime/errors"
import { createDefaultPptxTheme, createEditorId } from "../editor/factory"
import { exportPptxDeckBytes } from "../editor/exporter"
import {
  PPTX_EMU_PER_INCH,
  PPTX_EMU_PER_PT,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxFillStyle,
  type PptxImageElement,
  type PptxShapeElement,
  type PptxShapePreset,
  type PptxStrokeStyle,
  type PptxTextAlign,
  type PptxTextParagraph,
  type PptxTextRun,
  type PptxTextRunStyle,
  type PptxTextboxElement,
} from "../editor/model"

/** MS-PPT master coordinate unit: 1/576 inch (8 units = 1 pt). */
const MASTER_UNITS_PER_INCH = 576
const EMU_PER_MASTER_UNIT = PPTX_EMU_PER_INCH / MASTER_UNITS_PER_INCH // 1587.5

/** Record types per [MS-PPT] and [MS-ODRAW]. */
const RT_DOCUMENT = 0x03e8
const RT_DOCUMENT_ATOM = 0x03e9
const RT_SLIDE = 0x03ee
const RT_SLIDE_PERSIST_ATOM = 0x03f3
const RT_SLIDE_LIST_WITH_TEXT = 0x0ff0
const RT_USER_EDIT_ATOM = 0x0ff5
const RT_CURRENT_USER_ATOM = 0x0ff6
const RT_PERSIST_DIRECTORY_ATOM = 0x1772

const RT_TEXT_HEADER_ATOM = 0x0f9f
const RT_TEXT_CHARS_ATOM = 0x0fa0
const RT_STYLE_TEXT_PROP_ATOM = 0x0fa1
const RT_TEXT_BYTES_ATOM = 0x0fa8

const RT_OFFICE_ART_DG_CONTAINER = 0xf002
const RT_OFFICE_ART_SPGR_CONTAINER = 0xf003
const RT_OFFICE_ART_SP_CONTAINER = 0xf004
const RT_OFFICE_ART_SP = 0xf00a
const RT_OFFICE_ART_FOPT = 0xf00b
const RT_OFFICE_ART_TERTIARY_FOPT = 0xf122
const RT_OFFICE_ART_CLIENT_TEXTBOX = 0xf00d
const RT_OFFICE_ART_CHILD_ANCHOR = 0xf00f
const RT_OFFICE_ART_CLIENT_ANCHOR = 0xf010
const RT_DRAWING_CONTAINER = 0x040c

/** OfficeArt BLIP record types inside the `Pictures` stream. */
const RT_BLIP_EMF = 0xf01a
const RT_BLIP_WMF = 0xf01b
const RT_BLIP_PICT = 0xf01c
const RT_BLIP_JPEG = 0xf01d
const RT_BLIP_PNG = 0xf01e
const RT_BLIP_DIB = 0xf01f
const RT_BLIP_TIFF = 0xf029

/** Safety caps against crafted malformed inputs. */
const MAX_RECORD_DEPTH = 64
const MAX_RECORDS = 250_000
const MAX_SLIDES = 1_000
const MAX_BLIPS = 2_000

const DEFAULT_SCHEME_PALETTE = [
  "FFFFFF", // 0: background
  "1F2937", // 1: text
  "6B7280", // 2: shadow
  "111827", // 3: title text
  "2563EB", // 4: fills
  "0EA5E9", // 5: accent
  "7C3AED", // 6: accent & hyperlink
  "EF4444", // 7: accent & followed hyperlink
] as const

const LAYOUT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"

export type LegacyPptSourceFormat = "dps" | "dpt" | "ppt" | "pps" | "pot"

export interface LegacyPptParseOptions {
  /** Hint for source format metadata (defaults to `"ppt"`). */
  sourceFormat?: LegacyPptSourceFormat
  /** Optional document title fallback. */
  title?: string
  /** Optional maximum uncompressed bytes budget passed to `openCfb`. */
  maxUncompressedBytes?: number
}

export interface LegacyPptParseResult {
  deck: EditablePptxDeck
  /** Starter ECMA-376 `.pptx` ZIP archive generated from the parsed deck. */
  pptxBytes: Uint8Array
  sourceFormat: LegacyPptSourceFormat
  defaultExportFormat: "pptx"
  isConvertedFromLegacy: true
  slideCount: number
  imageCount: number
  warnings: string[]
}

interface RecordHeader {
  recVer: number
  recInstance: number
  recType: number
  recLen: number
  headerOffset: number
  payloadOffset: number
  payloadEnd: number
  isContainer: boolean
}

interface ExtractedBlip {
  index: number // 1-based matching OPT `pib`
  bytes: Uint8Array
  mimeType: string
  extension: string
}

interface ParsedTextStyle {
  paragraphRuns: Array<{ count: number; align?: PptxTextAlign }>
  charRuns: Array<{
    count: number
    fontSize?: number
    bold?: boolean
    italic?: boolean
    underline?: boolean
    color?: string
  }>
}

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

function masterUnitsToEmu(units: number): number {
  return Math.round(units * EMU_PER_MASTER_UNIT)
}

function readRecordHeader(
  view: DataView,
  offset: number,
  limit: number,
  warnings: string[],
): RecordHeader | undefined {
  if (offset < 0 || offset + 8 > limit) return undefined
  const verAndInst = view.getUint16(offset, true)
  const recVer = verAndInst & 0x0f
  const recInstance = (verAndInst >>> 4) & 0x0fff
  const recType = view.getUint16(offset + 2, true)
  const recLen = view.getUint32(offset + 4, true)
  const payloadOffset = offset + 8
  let payloadEnd = payloadOffset + recLen
  if (!Number.isSafeInteger(payloadEnd) || payloadEnd < payloadOffset) {
    warnings.push(`Truncated/overflow MS-PPT record 0x${recType.toString(16)} at offset ${offset}.`)
    return undefined
  }
  if (payloadEnd > limit) {
    warnings.push(`Record 0x${recType.toString(16)} at offset ${offset} exceeds stream boundary (${recLen} bytes).`)
    payloadEnd = limit
  }
  return {
    recVer,
    recInstance,
    recType,
    recLen: payloadEnd - payloadOffset,
    headerOffset: offset,
    payloadOffset,
    payloadEnd,
    isContainer: recVer === 0x0f,
  }
}

function bgrColorRefToHex(value: number, palette: readonly string[]): string | undefined {
  // High byte 0x08 references scheme color index; 0xFEFFFFFF means automatic/default text.
  if (value === 0xfeffffff) return undefined
  const flag = (value >>> 24) & 0xff
  if (flag === 0x08) {
    const idx = value & 0xff
    return palette[idx] ?? palette[1]
  }
  if (flag === 0x04) {
    // sRGB-like or palette index — treat lower 3 bytes as BGR only when non-zero flag is 0/2.
    return undefined
  }
  const r = value & 0xff
  const g = (value >>> 8) & 0xff
  const b = (value >>> 16) & 0xff
  return (
    r.toString(16).padStart(2, "0") +
    g.toString(16).padStart(2, "0") +
    b.toString(16).padStart(2, "0")
  ).toUpperCase()
}

function mapShapeTypeToPreset(shapeType: number): PptxShapePreset {
  switch (shapeType) {
    case 1: return "rect"
    case 2: return "roundRect"
    case 3: return "ellipse"
    case 4: return "diamond"
    case 5: return "triangle"
    case 6: return "rtTriangle"
    case 7: return "parallelogram"
    case 8: return "trapezoid"
    case 9: return "hexagon"
    case 13: return "rightArrow"
    case 15: return "pentagon"
    case 20: return "line"
    case 32:
    case 33:
    case 34:
    case 38: return "connector"
    case 52: return "chevron"
    case 66: return "leftArrow"
    case 67: return "downArrow"
    case 68: return "upArrow"
    case 187: return "star5"
    case 202: return "rect"
    default: return "rect"
  }
}

function mapDefaultShapeName(shapeType: number, index: number): string {
  switch (shapeType) {
    case 2: return `Rounded Rectangle ${index}`
    case 3: return `Oval ${index}`
    case 4: return `Diamond ${index}`
    case 5: return `Triangle ${index}`
    case 20: return `Line ${index}`
    case 75: return `Picture ${index}`
    case 202: return `TextBox ${index}`
    default: return `Shape ${index}`
  }
}

/**
 * Extract PNG/JPEG/DIB/GIF BLIPs from the optional `Pictures` stream.
 * Each BLIP is stored sequentially as an 8-byte record header + UID(s) + 1-byte tag + image bytes.
 */
function parsePicturesStream(
  pictures: Uint8Array | undefined,
  warnings: string[],
): ExtractedBlip[] {
  if (!pictures || pictures.byteLength < 8) return []
  const view = new DataView(pictures.buffer, pictures.byteOffset, pictures.byteLength)
  const blips: ExtractedBlip[] = []
  let offset = 0
  let safety = 0

  while (offset + 8 <= pictures.byteLength && blips.length < MAX_BLIPS && safety < MAX_RECORDS) {
    safety += 1
    const rec = readRecordHeader(view, offset, pictures.byteLength, warnings)
    if (!rec) break
    // Trailing zero-padding in CFB sector-aligned Pictures stream.
    if (rec.recType === 0 && rec.recLen === 0) break

    let mimeType = ""
    let extension = ""
    let hasSecondaryUid = false

    switch (rec.recType) {
      case RT_BLIP_PNG:
        mimeType = "image/png"
        extension = "png"
        hasSecondaryUid = (rec.recInstance & 0x01) === 1
        break
      case RT_BLIP_JPEG:
        mimeType = "image/jpeg"
        extension = "jpg"
        hasSecondaryUid = (rec.recInstance & 0x01) === 1
        break
      case RT_BLIP_DIB:
        mimeType = "image/bmp"
        extension = "bmp"
        hasSecondaryUid = (rec.recInstance & 0x01) === 1
        break
      case RT_BLIP_TIFF:
        mimeType = "image/tiff"
        extension = "tiff"
        hasSecondaryUid = (rec.recInstance & 0x01) === 1
        break
      case RT_BLIP_EMF:
      case RT_BLIP_WMF:
      case RT_BLIP_PICT:
        mimeType = rec.recType === RT_BLIP_EMF ? "image/x-emf" : "image/x-wmf"
        extension = rec.recType === RT_BLIP_EMF ? "emf" : "wmf"
        hasSecondaryUid = (rec.recInstance & 0x01) === 1
        break
      default:
        // Unknown record or trailing padding inside Pictures stream.
        if (rec.recType < 0xf018 || rec.recType > 0xf11a) {
          offset = rec.payloadEnd
          continue
        }
        break
    }

    if (mimeType) {
      const defaultSkip = hasSecondaryUid ? 33 : 17
      let dataStart = rec.payloadOffset + defaultSkip
      // Verify magic bytes for PNG / JPEG if header variant differs slightly.
      if (rec.recType === RT_BLIP_PNG) {
        const alt = findMagic(pictures, rec.payloadOffset, Math.min(rec.payloadEnd, rec.payloadOffset + 64), [0x89, 0x50, 0x4e, 0x47])
        if (alt >= 0) dataStart = alt
      } else if (rec.recType === RT_BLIP_JPEG) {
        const alt = findMagic(pictures, rec.payloadOffset, Math.min(rec.payloadEnd, rec.payloadOffset + 64), [0xff, 0xd8, 0xff])
        if (alt >= 0) dataStart = alt
      }
      if (dataStart < rec.payloadEnd) {
        const raw = pictures.slice(dataStart, rec.payloadEnd)
        blips.push({
          index: blips.length + 1,
          bytes: raw,
          mimeType,
          extension,
        })
      }
    }

    if (rec.payloadEnd <= offset) break
    offset = rec.payloadEnd
  }

  return blips
}

function findMagic(
  bytes: Uint8Array,
  start: number,
  end: number,
  magic: readonly number[],
): number {
  const max = end - magic.length
  for (let i = start; i <= max; i += 1) {
    let ok = true
    for (let j = 0; j < magic.length; j += 1) {
      if (bytes[i + j] !== magic[j]) {
        ok = false
        break
      }
    }
    if (ok) return i
  }
  return -1
}

/**
 * Parse `StyleTextPropAtom` (`0x0FA1`) paragraph and character style runs
 * following the exact `[MS-PPT]` §2.9.65 / §2.9.66 bitfield layout.
 */
function parseStyleTextPropAtom(
  bytes: Uint8Array,
  start: number,
  end: number,
  textLength: number,
  palette: readonly string[],
): ParsedTextStyle {
  const result: ParsedTextStyle = { paragraphRuns: [], charRuns: [] }
  if (start >= end) return result
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  let pos = start

  // 1. Paragraph style runs (cover textLength + 1 sentinel character).
  const targetLen = textLength + 1
  let covered = 0
  while (covered < targetLen && pos + 10 <= end) {
    const count = view.getUint32(pos, true)
    pos += 4
    // Skip indentLevel (2 bytes)
    pos += 2
    const mask = view.getUint32(pos, true)
    pos += 4

    if (count === 0 || pos > end) break

    let align: PptxTextAlign | undefined
    // Exact MS-PPT ParagraphMask field order:
    if (mask & 0x00000001) pos += 2 // bulletFlags
    if (mask & 0x00000080) pos += 2 // bulletChar
    if (mask & 0x00000010) pos += 2 // bulletFontRef
    if (mask & 0x00000040) pos += 2 // bulletSize
    if (mask & 0x00000020) pos += 4 // bulletColor
    if (mask & 0x00000800) {
      if (pos + 2 <= end) {
        const alignVal = view.getUint16(pos, true) & 0x0003
        align = alignVal === 1 ? "center" : alignVal === 2 ? "right" : alignVal === 3 ? "justify" : "left"
      }
      pos += 2
    }
    if (mask & 0x00001000) pos += 2 // lineSpacing
    if (mask & 0x00002000) pos += 2 // spaceBefore
    if (mask & 0x00004000) pos += 2 // spaceAfter
    if (mask & 0x00000100) pos += 2 // leftMargin
    if (mask & 0x00000400) pos += 2 // indent
    if (mask & 0x00008000) pos += 2 // defaultTabSize
    if (mask & 0x00100000) {
      // tabStops: uint16 count + count * 4 bytes
      if (pos + 2 <= end) {
        const tabCount = view.getUint16(pos, true)
        pos += 2 + Math.min(tabCount, 256) * 4
      } else {
        pos = end
      }
    }
    if (mask & 0x00010000) pos += 2 // fontAlign
    if (mask & 0x000e0000) pos += 2 // wrapFlags
    if (mask & 0x00200000) pos += 2 // textDirection

    if (pos > end) break
    result.paragraphRuns.push({ count, align })
    covered += count
  }

  // 2. Character style runs.
  covered = 0
  while (covered < targetLen && pos + 8 <= end) {
    const count = view.getUint32(pos, true)
    pos += 4
    const mask = view.getUint32(pos, true)
    pos += 4
    if (count === 0 || pos > end) break

    let bold: boolean | undefined
    let italic: boolean | undefined
    let underline: boolean | undefined
    let fontSize: number | undefined
    let color: string | undefined

    // Exact MS-PPT CharacterMask field order:
    if (mask & 0x0000ffff) {
      if (pos + 2 <= end) {
        const flags = view.getUint16(pos, true)
        if (mask & 0x00000001) bold = Boolean(flags & 0x0001)
        if (mask & 0x00000002) italic = Boolean(flags & 0x0002)
        if (mask & 0x00000004) underline = Boolean(flags & 0x0004)
      }
      pos += 2
    }
    if (mask & 0x00010000) pos += 2 // fontRef
    if (mask & 0x00200000) pos += 2 // oldEAFontRef
    if (mask & 0x00400000) pos += 2 // ansiFontRef
    if (mask & 0x00800000) pos += 2 // symbolFontRef
    if (mask & 0x00020000) {
      if (pos + 2 <= end) {
        const sz = view.getUint16(pos, true)
        if (sz > 0 && sz <= 400) fontSize = sz
      }
      pos += 2
    }
    if (mask & 0x00040000) {
      if (pos + 4 <= end) {
        const colorRef = view.getUint32(pos, true)
        color = bgrColorRefToHex(colorRef, palette)
      }
      pos += 4
    }
    if (mask & 0x00080000) pos += 2 // position

    if (pos > end) break
    result.charRuns.push({ count, fontSize, bold, italic, underline, color })
    covered += count
  }

  return result
}

function buildParagraphsFromText(
  rawText: string,
  style: ParsedTextStyle | undefined,
): PptxTextParagraph[] {
  // Normalize CR/CRLF line breaks used by [MS-PPT] into paragraphs.
  const normalized = rawText.replace(/\r\n/gu, "\r").replace(/\n/gu, "\r").replace(/\x0b/gu, "\r")
  const lines = normalized.split("\r")
  const paragraphs: PptxTextParagraph[] = []

  // Resolve per-character style lookup helper.
  const styleAt = (charIndex: number): PptxTextRunStyle => {
    if (!style || style.charRuns.length === 0) return {}
    let cursor = 0
    for (const run of style.charRuns) {
      if (charIndex < cursor + run.count) {
        return {
          ...(run.fontSize !== undefined ? { fontSize: run.fontSize } : {}),
          ...(run.bold !== undefined ? { bold: run.bold } : {}),
          ...(run.italic !== undefined ? { italic: run.italic } : {}),
          ...(run.underline !== undefined ? { underline: run.underline } : {}),
          ...(run.color ? { color: run.color } : {}),
        }
      }
      cursor += run.count
    }
    const last = style.charRuns[style.charRuns.length - 1]!
    return {
      ...(last.fontSize !== undefined ? { fontSize: last.fontSize } : {}),
      ...(last.bold !== undefined ? { bold: last.bold } : {}),
      ...(last.italic !== undefined ? { italic: last.italic } : {}),
      ...(last.underline !== undefined ? { underline: last.underline } : {}),
      ...(last.color ? { color: last.color } : {}),
    }
  }

  const alignAt = (charIndex: number): PptxTextAlign | undefined => {
    if (!style || style.paragraphRuns.length === 0) return undefined
    let cursor = 0
    for (const run of style.paragraphRuns) {
      if (charIndex < cursor + run.count) return run.align
      cursor += run.count
    }
    return style.paragraphRuns[style.paragraphRuns.length - 1]?.align
  }

  let charOffset = 0
  for (const line of lines) {
    const runs: PptxTextRun[] = []
    if (line.length === 0) {
      runs.push({ text: "", style: styleAt(charOffset) })
    } else if (!style || style.charRuns.length <= 1) {
      runs.push({ text: line, style: styleAt(charOffset) })
    } else {
      let local = 0
      while (local < line.length) {
        const s = styleAt(charOffset + local)
        const key = `${s.fontSize ?? ""}|${s.bold ?? ""}|${s.italic ?? ""}|${s.underline ?? ""}|${s.color ?? ""}`
        let end = local + 1
        while (end < line.length) {
          const next = styleAt(charOffset + end)
          const nextKey = `${next.fontSize ?? ""}|${next.bold ?? ""}|${next.italic ?? ""}|${next.underline ?? ""}|${next.color ?? ""}`
          if (nextKey !== key) break
          end += 1
        }
        runs.push({ text: line.slice(local, end), style: s })
        local = end
      }
    }
    const align = alignAt(charOffset)
    paragraphs.push({
      runs,
      ...(align ? { align } : {}),
    })
    charOffset += line.length + 1
  }

  return paragraphs
}

function decodeTextBytesAtom(bytes: Uint8Array, start: number, end: number): string {
  const slice = bytes.subarray(start, end)
  // Per [MS-PPT] §2.9.2, TextBytesAtom holds compressed single-byte Latin-1/Windows-1252 chars.
  // Some legacy WPS builds emit GBK/CP936 bytes when high bytes appear in pairs; try UTF-8/GBK only if needed.
  try {
    return new TextDecoder("latin1").decode(slice)
  } catch {
    let out = ""
    for (let i = 0; i < slice.byteLength; i += 1) {
      out += String.fromCharCode(slice[i]!)
    }
    return out
  }
}

interface ParsedFopt {
  pib?: number
  fill?: PptxFillStyle
  stroke?: PptxStrokeStyle
}

function parseFoptRecord(
  view: DataView,
  rec: RecordHeader,
  palette: readonly string[],
): ParsedFopt {
  const out: ParsedFopt = {}
  const propCount = rec.recInstance
  let fillColor: string | undefined
  let fFilled: boolean | undefined
  let lineColor: string | undefined
  let lineWidthEmu: number | undefined
  let fLine: boolean | undefined

  for (let i = 0; i < propCount; i += 1) {
    const pos = rec.payloadOffset + i * 6
    if (pos + 6 > rec.payloadEnd) break
    const pidRaw = view.getUint16(pos, true)
    const pid = pidRaw & 0x3fff
    const op = view.getUint32(pos + 2, true)

    switch (pid) {
      case 0x0104: // pib (1-based BLIP index)
        if (op > 0) out.pib = op
        break
      case 0x0181: // fillColor
        fillColor = bgrColorRefToHex(op, palette)
        break
      case 0x01bf: // fill boolean properties
        if (op & 0x00100000) fFilled = Boolean(op & 0x00000010)
        break
      case 0x01c0: // lineColor
        lineColor = bgrColorRefToHex(op, palette)
        break
      case 0x01cb: // lineWidth (EMU)
        if (op > 0 && op < 10_000_000) lineWidthEmu = op
        break
      case 0x01ff: // line boolean properties
        if (op & 0x00080000) fLine = Boolean(op & 0x00000008)
        break
      default:
        break
    }
  }

  if (fFilled === false) {
    out.fill = { type: "none" }
  } else if (fillColor) {
    out.fill = { type: "solid", color: fillColor }
  }

  if (fLine && lineColor) {
    out.stroke = {
      color: lineColor,
      widthEmu: lineWidthEmu ?? PPTX_EMU_PER_PT,
    }
  }

  return out
}

interface ParsedShapeResult {
  element: EditablePptxElement | undefined
  isImage: boolean
}

function parseSpContainer(
  bytes: Uint8Array,
  view: DataView,
  container: RecordHeader,
  blips: readonly ExtractedBlip[],
  palette: readonly string[],
  elementIndex: number,
  warnings: string[],
): ParsedShapeResult {
  let shapeId = String(elementIndex + 1)
  let shapeType = 0
  let flags = 0
  let box: { x: number; y: number; width: number; height: number } | undefined
  let fopt: ParsedFopt = {}
  let rawText: string | undefined
  let styleAtomRange: { start: number; end: number } | undefined

  let pos = container.payloadOffset
  let iter = 0
  while (pos + 8 <= container.payloadEnd && iter < MAX_RECORDS) {
    iter += 1
    const rec = readRecordHeader(view, pos, container.payloadEnd, warnings)
    if (!rec) break

    switch (rec.recType) {
      case RT_OFFICE_ART_SP:
        if (rec.recLen >= 8) {
          shapeId = String(view.getUint32(rec.payloadOffset, true))
          flags = view.getUint32(rec.payloadOffset + 4, true)
          shapeType = rec.recInstance
        }
        break
      case RT_OFFICE_ART_FOPT:
      case RT_OFFICE_ART_TERTIARY_FOPT: {
        const parsed = parseFoptRecord(view, rec, palette)
        if (parsed.pib !== undefined) fopt.pib = parsed.pib
        if (parsed.fill && !fopt.fill) fopt.fill = parsed.fill
        if (parsed.stroke && !fopt.stroke) fopt.stroke = parsed.stroke
        break
      }
      case RT_OFFICE_ART_CLIENT_ANCHOR: {
        if (rec.recLen === 8) {
          // 4 × int16: top, left, right, bottom (in 1/576 inch)
          const top = view.getInt16(rec.payloadOffset, true)
          const left = view.getInt16(rec.payloadOffset + 2, true)
          const right = view.getInt16(rec.payloadOffset + 4, true)
          const bottom = view.getInt16(rec.payloadOffset + 6, true)
          box = {
            x: masterUnitsToEmu(left),
            y: masterUnitsToEmu(top),
            width: Math.max(0, masterUnitsToEmu(right - left)),
            height: Math.max(0, masterUnitsToEmu(bottom - top)),
          }
        } else if (rec.recLen === 16) {
          // 4 × int32: top, left, right, bottom (in 1/576 inch)
          const top = view.getInt32(rec.payloadOffset, true)
          const left = view.getInt32(rec.payloadOffset + 4, true)
          const right = view.getInt32(rec.payloadOffset + 8, true)
          const bottom = view.getInt32(rec.payloadOffset + 12, true)
          box = {
            x: masterUnitsToEmu(left),
            y: masterUnitsToEmu(top),
            width: Math.max(0, masterUnitsToEmu(right - left)),
            height: Math.max(0, masterUnitsToEmu(bottom - top)),
          }
        }
        break
      }
      case RT_OFFICE_ART_CHILD_ANCHOR: {
        if (!box && rec.recLen === 16) {
          const left = view.getInt32(rec.payloadOffset, true)
          const top = view.getInt32(rec.payloadOffset + 4, true)
          const right = view.getInt32(rec.payloadOffset + 8, true)
          const bottom = view.getInt32(rec.payloadOffset + 12, true)
          box = {
            x: masterUnitsToEmu(left),
            y: masterUnitsToEmu(top),
            width: Math.max(0, masterUnitsToEmu(right - left)),
            height: Math.max(0, masterUnitsToEmu(bottom - top)),
          }
        }
        break
      }
      case RT_OFFICE_ART_CLIENT_TEXTBOX: {
        let tp = rec.payloadOffset
        let tIter = 0
        while (tp + 8 <= rec.payloadEnd && tIter < MAX_RECORDS) {
          tIter += 1
          const tr = readRecordHeader(view, tp, rec.payloadEnd, warnings)
          if (!tr) break
          if (tr.recType === RT_TEXT_CHARS_ATOM) {
            rawText = new TextDecoder("utf-16le").decode(bytes.subarray(tr.payloadOffset, tr.payloadEnd))
          } else if (tr.recType === RT_TEXT_BYTES_ATOM) {
            rawText = decodeTextBytesAtom(bytes, tr.payloadOffset, tr.payloadEnd)
          } else if (tr.recType === RT_STYLE_TEXT_PROP_ATOM) {
            styleAtomRange = { start: tr.payloadOffset, end: tr.payloadEnd }
          } else if (tr.recType === RT_TEXT_HEADER_ATOM) {
            // Kept for future placeholder classification.
          }
          if (tr.payloadEnd <= tp) break
          tp = tr.payloadEnd
        }
        break
      }
      default:
        break
    }

    if (rec.payloadEnd <= pos) break
    pos = rec.payloadEnd
  }

  // Skip group patriarch / deleted shapes / background placeholder without geometry.
  const isGroup = (flags & 0x0001) !== 0
  const isDeleted = (flags & 0x0008) !== 0
  const isBackground = (flags & 0x0400) !== 0
  if (isDeleted || isBackground || (isGroup && shapeType === 0) || !box || (box.width === 0 && box.height === 0)) {
    return { element: undefined, isImage: false }
  }

  // Picture frame (shapeType 75) or shape referencing a BLIP via `pib`.
  if (fopt.pib !== undefined && (shapeType === 75 || rawText === undefined)) {
    const blip = blips.find((b) => b.index === fopt.pib) ?? blips[fopt.pib - 1]
    if (blip) {
      const img: PptxImageElement = {
        type: "image",
        id: createEditorId("el"),
        shapeId,
        source: "slide",
        groupPath: [],
        name: mapDefaultShapeName(shapeType === 0 ? 75 : shapeType, elementIndex + 1),
        box,
        style: {},
        mediaPath: `ppt/media/image${blip.index}.${blip.extension}`,
        mimeType: blip.mimeType,
        bytes: blip.bytes,
        dirty: true,
      }
      return { element: img, isImage: true }
    }
  }

  const parsedStyle = rawText !== undefined && styleAtomRange
    ? parseStyleTextPropAtom(bytes, styleAtomRange.start, styleAtomRange.end, rawText.length, palette)
    : undefined
  const paragraphs = rawText !== undefined ? buildParagraphsFromText(rawText, parsedStyle) : undefined
  const firstAlign = paragraphs?.[0]?.align
  const firstRunStyle = paragraphs?.[0]?.runs[0]?.style

  if (shapeType === 202 || (shapeType === 0 && paragraphs)) {
    const tb: PptxTextboxElement = {
      type: "textbox",
      id: createEditorId("el"),
      shapeId,
      source: "slide",
      groupPath: [],
      name: `TextBox ${elementIndex + 1}`,
      box,
      style: {
        fill: fopt.fill ?? { type: "none" },
        ...(fopt.stroke ? { stroke: fopt.stroke } : {}),
        ...(firstAlign ? { textAlign: firstAlign } : {}),
        ...(firstRunStyle ? { text: firstRunStyle } : {}),
      },
      paragraphs: paragraphs ?? [{ runs: [{ text: "" }] }],
      dirty: true,
    }
    return { element: tb, isImage: false }
  }

  const shape: PptxShapeElement = {
    type: "shape",
    id: createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: mapDefaultShapeName(shapeType, elementIndex + 1),
    preset: mapShapeTypeToPreset(shapeType),
    box,
    style: {
      ...(fopt.fill ? { fill: fopt.fill } : {}),
      ...(fopt.stroke ? { stroke: fopt.stroke } : {}),
      ...(firstAlign ? { textAlign: firstAlign } : {}),
      ...(firstRunStyle ? { text: firstRunStyle } : {}),
    },
    ...(paragraphs ? { paragraphs } : {}),
    dirty: true,
  }
  return { element: shape, isImage: false }
}

/**
 * Iteratively walk a SlideContainer's drawing tree and collect shapes & images.
 */
function parseSlideContainer(
  bytes: Uint8Array,
  view: DataView,
  slideRec: RecordHeader,
  blips: readonly ExtractedBlip[],
  palette: readonly string[],
  warnings: string[],
): { elements: EditablePptxElement[]; imageCount: number } {
  const elements: EditablePptxElement[] = []
  let imageCount = 0

  interface StackItem {
    start: number
    end: number
    depth: number
  }
  const stack: StackItem[] = [{ start: slideRec.payloadOffset, end: slideRec.payloadEnd, depth: 0 }]
  let visited = 0

  while (stack.length > 0 && visited < MAX_RECORDS) {
    const frame = stack.pop()!
    if (frame.depth > MAX_RECORD_DEPTH) {
      warnings.push("MS-PPT container nesting exceeded maximum depth.")
      continue
    }
    let pos = frame.start
    const childContainers: StackItem[] = []

    while (pos + 8 <= frame.end && visited < MAX_RECORDS) {
      visited += 1
      const rec = readRecordHeader(view, pos, frame.end, warnings)
      if (!rec) break

      if (rec.recType === RT_OFFICE_ART_SP_CONTAINER) {
        const parsed = parseSpContainer(bytes, view, rec, blips, palette, elements.length, warnings)
        if (parsed.element) {
          elements.push(parsed.element)
          if (parsed.isImage) imageCount += 1
        }
      } else if (
        rec.recType === RT_DRAWING_CONTAINER ||
        rec.recType === RT_OFFICE_ART_DG_CONTAINER ||
        rec.recType === RT_OFFICE_ART_SPGR_CONTAINER
      ) {
        childContainers.push({ start: rec.payloadOffset, end: rec.payloadEnd, depth: frame.depth + 1 })
      }

      if (rec.payloadEnd <= pos) break
      pos = rec.payloadEnd
    }

    // Push in reverse so document order is preserved (LIFO stack).
    for (let i = childContainers.length - 1; i >= 0; i -= 1) {
      stack.push(childContainers[i]!)
    }
  }

  return { elements, imageCount }
}

/**
 * Resolve the current PersistDirectory map from `Current User` → `UserEditAtom` chain.
 * Returns `undefined` when the stream is absent or minimal (caller falls back to linear scan).
 */
function buildPersistDirectory(
  pptBytes: Uint8Array,
  view: DataView,
  currentUserBytes: Uint8Array | undefined,
  warnings: string[],
): Map<number, number> | undefined {
  if (!currentUserBytes || currentUserBytes.byteLength < 20) return undefined
  const cv = new DataView(currentUserBytes.buffer, currentUserBytes.byteOffset, currentUserBytes.byteLength)
  const recType = cv.getUint16(2, true)
  if (recType !== RT_CURRENT_USER_ATOM) return undefined
  let userEditOffset = cv.getUint32(16, true)
  if (userEditOffset === 0 || userEditOffset + 8 > pptBytes.byteLength) return undefined

  const persistMap = new Map<number, number>()
  const visitedOffsets = new Set<number>()

  // Walk newest-to-oldest UserEditAtom chain, keeping the newest offset for each persistId.
  while (userEditOffset > 0 && !visitedOffsets.has(userEditOffset) && visitedOffsets.size < 128) {
    visitedOffsets.add(userEditOffset)
    const uRec = readRecordHeader(view, userEditOffset, pptBytes.byteLength, warnings)
    if (!uRec || uRec.recType !== RT_USER_EDIT_ATOM || uRec.recLen < 24) break
    const offsetLastEdit = view.getUint32(uRec.payloadOffset + 8, true)
    const offsetPersistDirectory = view.getUint32(uRec.payloadOffset + 12, true)

    if (offsetPersistDirectory > 0 && offsetPersistDirectory + 8 <= pptBytes.byteLength) {
      const pRec = readRecordHeader(view, offsetPersistDirectory, pptBytes.byteLength, warnings)
      if (pRec && pRec.recType === RT_PERSIST_DIRECTORY_ATOM) {
        let p = pRec.payloadOffset
        while (p + 4 <= pRec.payloadEnd) {
          const header = view.getUint32(p, true)
          p += 4
          const persistId = header & 0x000fffff
          const cPersist = (header >>> 20) & 0x0fff
          for (let i = 0; i < cPersist && p + 4 <= pRec.payloadEnd; i += 1) {
            const targetOffset = view.getUint32(p, true)
            p += 4
            if (!persistMap.has(persistId + i)) {
              persistMap.set(persistId + i, targetOffset)
            }
          }
        }
      }
    }

    userEditOffset = offsetLastEdit
  }

  return persistMap.size > 0 ? persistMap : undefined
}

/**
 * Parse a legacy MS-PPT OLE2 container (`.ppt`, `.pps`, `.pot`, `.dps`, `.dpt`)
 * into an `EditablePptxDeck` and a valid starter `.pptx` ZIP archive.
 */
export function parseLegacyPptToDeck(
  input: ArrayBuffer | Uint8Array,
  options: LegacyPptParseOptions = {},
): LegacyPptParseResult {
  const bytes = toUint8Array(input)
  const sourceFormat: LegacyPptSourceFormat = options.sourceFormat ?? "ppt"
  const warnings: string[] = []

  const cfb = openCfb(bytes, {
    ...(options.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: options.maxUncompressedBytes } : {}),
  })

  if (!cfb.hasStream("PowerPoint Document")) {
    throw new OfficeLoadError({
      code: "CORRUPT_CFB",
      message: "OLE2 presentation is missing the required 'PowerPoint Document' stream.",
      phase: "legacy-ppt",
    })
  }

  const pptBytes = cfb.readStream("PowerPoint Document", options.maxUncompressedBytes)
  const view = new DataView(pptBytes.buffer, pptBytes.byteOffset, pptBytes.byteLength)

  const currentUserBytes = cfb.hasStream("Current User")
    ? cfb.readStream("Current User", options.maxUncompressedBytes)
    : undefined
  const picturesBytes = cfb.hasStream("Pictures")
    ? cfb.readStream("Pictures", options.maxUncompressedBytes)
    : undefined

  const blips = parsePicturesStream(picturesBytes, warnings)
  const persistMap = buildPersistDirectory(pptBytes, view, currentUserBytes, warnings)

  // Default 16:9 widescreen canvas (720 x 405 pt) if DocumentAtom is absent.
  let widthEmu = masterUnitsToEmu(5760)
  let heightEmu = masterUnitsToEmu(3240)
  const slidePersistIds: number[] = []
  const topLevelSlideOffsets: number[] = []

  // Iterative scan of top-level records in `PowerPoint Document`.
  let offset = 0
  let safety = 0
  while (offset + 8 <= pptBytes.byteLength && safety < MAX_RECORDS) {
    safety += 1
    const rec = readRecordHeader(view, offset, pptBytes.byteLength, warnings)
    if (!rec) break

    if (rec.recType === RT_DOCUMENT && rec.isContainer) {
      let dp = rec.payloadOffset
      while (dp + 8 <= rec.payloadEnd) {
        const sub = readRecordHeader(view, dp, rec.payloadEnd, warnings)
        if (!sub) break
        if (sub.recType === RT_DOCUMENT_ATOM && sub.recLen >= 8) {
          const w = view.getInt32(sub.payloadOffset, true)
          const h = view.getInt32(sub.payloadOffset + 4, true)
          if (w > 0 && h > 0 && w < 200_000 && h < 200_000) {
            widthEmu = masterUnitsToEmu(w)
            heightEmu = masterUnitsToEmu(h)
          }
        } else if (sub.recType === RT_SLIDE_LIST_WITH_TEXT && sub.isContainer && sub.recInstance === 0) {
          let sp = sub.payloadOffset
          while (sp + 8 <= sub.payloadEnd) {
            const sr = readRecordHeader(view, sp, sub.payloadEnd, warnings)
            if (!sr) break
            if (sr.recType === RT_SLIDE_PERSIST_ATOM && sr.recLen >= 4) {
              slidePersistIds.push(view.getUint32(sr.payloadOffset, true))
            }
            if (sr.payloadEnd <= sp) break
            sp = sr.payloadEnd
          }
        }
        if (sub.payloadEnd <= dp) break
        dp = sub.payloadEnd
      }
    } else if (rec.recType === RT_SLIDE && rec.isContainer) {
      topLevelSlideOffsets.push(rec.headerOffset)
    }

    if (rec.payloadEnd <= offset) break
    offset = rec.payloadEnd
  }

  // Resolve ordered slide container offsets via PersistDirectory when available.
  const orderedSlideOffsets: number[] = []
  if (persistMap && slidePersistIds.length > 0) {
    for (const pid of slidePersistIds) {
      const targetOff = persistMap.get(pid)
      if (targetOff !== undefined && targetOff + 8 <= pptBytes.byteLength) {
        const rec = readRecordHeader(view, targetOff, pptBytes.byteLength, warnings)
        if (rec && rec.recType === RT_SLIDE && rec.isContainer) {
          orderedSlideOffsets.push(targetOff)
        }
      }
    }
  }
  const slideOffsets = orderedSlideOffsets.length > 0 ? orderedSlideOffsets : topLevelSlideOffsets

  const theme = createDefaultPptxTheme()
  const deck: EditablePptxDeck = {
    id: createEditorId("deck"),
    title: options.title?.trim() || "Converted Presentation",
    widthEmu,
    heightEmu,
    theme,
    slides: [],
    media: new Map(),
    revision: 1,
    dirtySlideIds: new Set(),
    dirtyElementIds: new Set(),
    structureDirty: true,
    hasSourceArchive: false,
    sourceFormat,
    defaultExportFormat: "pptx",
    isConvertedFromLegacy: true,
  }

  for (const blip of blips) {
    deck.media.set(`ppt/media/image${blip.index}.${blip.extension}`, blip.bytes)
  }

  let totalImages = 0
  for (let i = 0; i < Math.min(slideOffsets.length, MAX_SLIDES); i += 1) {
    const slideOff = slideOffsets[i]!
    const slideRec = readRecordHeader(view, slideOff, pptBytes.byteLength, warnings)
    if (!slideRec) continue
    const parsed = parseSlideContainer(pptBytes, view, slideRec, blips, DEFAULT_SCHEME_PALETTE, warnings)
    totalImages += parsed.imageCount

    const slide: EditablePptxSlide = {
      id: createEditorId("slide"),
      sldId: 256 + i,
      relId: `rIdSlide${256 + i}`,
      partPath: `ppt/slides/slide${i + 1}.xml`,
      layoutPath: "ppt/slideLayouts/slideLayout1.xml",
      background: { fill: { type: "solid", color: "FFFFFF" } },
      elements: parsed.elements,
      relationships: [
        { id: "rId1", type: LAYOUT_REL_TYPE, target: "../slideLayouts/slideLayout1.xml" },
      ],
      dirty: true,
      dirtyBackground: true,
      isNew: true,
    }
    deck.slides.push(slide)
  }

  if (deck.slides.length === 0) {
    warnings.push("No SlideContainer records (0x03EE) were found in 'PowerPoint Document'.")
    deck.slides.push({
      id: createEditorId("slide"),
      sldId: 256,
      relId: "rIdSlide256",
      partPath: "ppt/slides/slide1.xml",
      layoutPath: "ppt/slideLayouts/slideLayout1.xml",
      background: { fill: { type: "solid", color: "FFFFFF" } },
      elements: [],
      relationships: [
        { id: "rId1", type: LAYOUT_REL_TYPE, target: "../slideLayouts/slideLayout1.xml" },
      ],
      dirty: true,
      dirtyBackground: true,
      isNew: true,
    })
  }

  const pptxBytes = exportPptxDeckBytes(deck, { mode: "rewrite" })

  return {
    deck,
    pptxBytes,
    sourceFormat,
    defaultExportFormat: "pptx",
    isConvertedFromLegacy: true,
    slideCount: deck.slides.length,
    imageCount: totalImages,
    warnings,
  }
}

export const parseLegacyPpt = parseLegacyPptToDeck

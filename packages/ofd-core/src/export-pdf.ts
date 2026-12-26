/// <reference path="./ambient.d.ts" />
/**
 * Clean-room pure TypeScript PDF 1.4 generator for OFD documents.
 * Produces standards-compliant `%PDF-1.4` bytes with exact mm->pt page sizes,
 * vector paths, CTM transforms, clip paths, raster/sub-OFD seal stamps,
 * and full Unicode/CJK Type0 CIDFont text operators (ASCII & `¥` on Helvetica `/F1`
 * with exact Adobe AFM metrics, CJK/non-ASCII on an optional embedded TrueType
 * `/CIDFontType2` + `/FontFile2` + `/CIDToGIDMap` or fallback `STSong-Light` `/F2`
 * with predefined `/Encoding /UniGB-UTF16-H` + embedded `/ToUnicode` CMap).
 */

import { decode as decodePng } from "fast-png"
import { zlibSync } from "fflate"
import { create as createFont, type FontkitFont } from "fontkit"
import { mmToPt } from "./geometry"
import { base64ToBytes } from "./media"
import type {
  OfdColor,
  OfdDocument,
  OfdLayer,
  OfdPathCommand,
  OfdRectMm,
} from "./types"

export interface ExportOfdAsPdfOptions {
  /** Optional TrueType (`sfnt`) font bytes to embed for CJK/non-ASCII text runs. */
  cjkFontBytes?: Uint8Array
  /** Whether to consider embedded TrueType fonts in `doc.fonts` (default: `true`). */
  embedDocumentFonts?: boolean
}

interface PdfObjectEntry {
  id: number
  body: Uint8Array
}

interface EmbeddedCidEntry {
  cid: number
  gid: number
  advanceWidth: number
}

interface EmbeddedTrueTypeContext {
  bytes: Uint8Array
  font: FontkitFont
  unitsPerEm: number
  baseFontName: string
  cidMap: Map<number, EmbeddedCidEntry>
  nextCid: number
}

const enc = new TextEncoder()

/** Optical separation buffer (in em) applied on `F1 <-> F2` script transitions when `deltaX` is absent. */
const MIXED_SCRIPT_GAP_EM = 0.06

/** Adobe Core14 Helvetica AFM glyph widths (in 1/1000 em) for ASCII 0x20..0x7E. */
const HELVETICA_AFM_WIDTHS_ASCII: readonly number[] = [
  // 0x20..0x2F: space ! " # $ % & ' ( ) * + , - . /
  278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
  // 0x30..0x39: 0..9
  556, 556, 556, 556, 556, 556, 556, 556, 556, 556,
  // 0x3A..0x40: : ; < = > ? @
  278, 278, 584, 584, 584, 556, 1015,
  // 0x41..0x5A: A..Z
  667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778, 667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611,
  // 0x5B..0x60: [ \ ] ^ _ `
  278, 278, 278, 469, 556, 333,
  // 0x61..0x7A: a..z
  556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556, 556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500,
  // 0x7B..0x7E: { | } ~
  334, 260, 334, 584,
]

function isTrueTypeSfnt(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 4) return false
  const magic = ((bytes[0] << 24) | (bytes[1] << 16) | (bytes[2] << 8) | bytes[3]) >>> 0
  return magic === 0x00010000 || magic === 0x74727565
}

function sanitizePdfFontName(raw: string | undefined): string {
  const cleaned = (raw ?? "").replace(/[^A-Za-z0-9_-]/gu, "")
  return cleaned.length > 0 ? cleaned : "EmbeddedCJK"
}

function codePointToUtf16Hex(cp: number): string {
  if (cp <= 0xffff) {
    return cp.toString(16).toUpperCase().padStart(4, "0")
  }
  const u = cp - 0x10000
  const high = 0xd800 + (u >> 10)
  const low = 0xdc00 + (u & 0x3ff)
  return (
    high.toString(16).toUpperCase().padStart(4, "0") +
    low.toString(16).toUpperCase().padStart(4, "0")
  )
}

function concatBytes(chunks: readonly Uint8Array[]): Uint8Array {
  let total = 0
  for (const c of chunks) total += c.byteLength
  const out = new Uint8Array(total)
  let offset = 0
  for (const c of chunks) {
    out.set(c, offset)
    offset += c.byteLength
  }
  return out
}

function fmt(n: number): string {
  if (!Number.isFinite(n)) return "0"
  return Number(n.toFixed(3)).toString()
}

function colorToRgb01(color: OfdColor | undefined): [number, number, number] {
  if (!color) return [0, 0, 0]
  return [color.r / 255, color.g / 255, color.b / 255]
}

function parseCssColor(css: string | undefined): [number, number, number] {
  if (!css) return [0.95, 0.85, 0.2]
  const hex = css.trim()
  if (/^#[0-9a-fA-F]{6}$/u.test(hex)) {
    return [
      parseInt(hex.slice(1, 3), 16) / 255,
      parseInt(hex.slice(3, 5), 16) / 255,
      parseInt(hex.slice(5, 7), 16) / 255,
    ]
  }
  const rgbMatch = css.match(/rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/u)
  if (rgbMatch) {
    return [Number(rgbMatch[1]) / 255, Number(rgbMatch[2]) / 255, Number(rgbMatch[3]) / 255]
  }
  return [0.95, 0.85, 0.2]
}

function isWinAnsiByteChar(code: number): boolean {
  return (code >= 0x20 && code <= 0x7e) || code === 0x00a5
}

function hasNonAsciiChars(text: string): boolean {
  for (let i = 0; i < text.length; i += 1) {
    if (!isWinAnsiByteChar(text.charCodeAt(i))) return true
  }
  return false
}

function escapePdfLiteralString(text: string): string {
  const bytes: string[] = []
  for (let i = 0; i < text.length; i += 1) {
    const code = text.charCodeAt(i)
    if (code === 0x00a5) {
      // WinAnsiEncoding (ISO 32000-1 Annex D): 0xA5 (octal 245) is `yen` (¥).
      bytes.push("\\245")
    } else if (code >= 0x20 && code <= 0x7e) {
      const ch = text[i]
      if (ch === "\\" || ch === "(" || ch === ")") {
        bytes.push(`\\${ch}`)
      } else {
        bytes.push(ch)
      }
    } else {
      bytes.push(" ")
    }
  }
  return `(${bytes.join("")})`
}

function encodePdfUtf16BeHexWithBom(text: string): string {
  const parts = ["FEFF"]
  for (let i = 0; i < text.length; i += 1) {
    parts.push(text.charCodeAt(i).toString(16).toUpperCase().padStart(4, "0"))
  }
  return `<${parts.join("")}>`
}

function encodeCidHex(
  text: string,
  usedCids: Set<number>,
  embedded: EmbeddedTrueTypeContext | null,
): string {
  const parts: string[] = []
  for (const ch of text) {
    const code = ch.codePointAt(0)
    if (code === undefined) continue
    usedCids.add(code)
    if (embedded) {
      const entry = getOrAssignEmbeddedCid(code, embedded)
      parts.push(entry.cid.toString(16).toUpperCase().padStart(4, "0"))
    } else {
      parts.push(codePointToUtf16Hex(code))
    }
  }
  return `<${parts.join("")}>`
}

function getOrAssignEmbeddedCid(
  codePoint: number,
  embedded: EmbeddedTrueTypeContext,
): EmbeddedCidEntry {
  const existing = embedded.cidMap.get(codePoint)
  if (existing) return existing
  const glyph = embedded.font.glyphForCodePoint?.(codePoint)
  const entry: EmbeddedCidEntry = {
    cid: embedded.nextCid,
    gid: glyph?.id ?? 0,
    advanceWidth: glyph?.advanceWidth ?? embedded.unitsPerEm,
  }
  embedded.nextCid += 1
  embedded.cidMap.set(codePoint, entry)
  return entry
}

function buildToUnicodeCMap(entries: ReadonlyArray<readonly [number, number]>): string {
  const blocks: string[] = []
  // PDF spec ISO 32000-1 §9.10.3: at most 100 entries per beginbfchar block.
  for (let i = 0; i < entries.length; i += 100) {
    const slice = entries.slice(i, i + 100)
    const lines = slice.map(([cid, codePoint]) => {
      const cidHex = cid.toString(16).toUpperCase().padStart(4, "0")
      const uniHex = codePointToUtf16Hex(codePoint)
      return `<${cidHex}> <${uniHex}>`
    })
    blocks.push(`${slice.length} beginbfchar\n${lines.join("\n")}\nendbfchar`)
  }
  return [
    "/CIDInit /ProcSet findresource begin",
    "12 dict begin",
    "begincmap",
    "/CIDSystemInfo << /Registry (Adobe) /Ordering (UCS) /Supplement 0 >> def",
    "/CMapName /Adobe-Identity-UCS def",
    "/CMapType 2 def",
    "1 begincodespacerange",
    "<0000> <FFFF>",
    "endcodespacerange",
    ...blocks,
    "endcmap",
    "CMapName currentdict /CMap defineresource pop",
    "end",
    "end",
  ].join("\n")
}

function encodePdfTextHexOrLiteral(text: string): { isUnicode: boolean; encoded: string } {
  if (!hasNonAsciiChars(text)) {
    return { isUnicode: false, encoded: escapePdfLiteralString(text) }
  }
  return { isUnicode: true, encoded: encodePdfUtf16BeHexWithBom(text) }
}

interface PdfTextRun {
  font: "F1" | "F2"
  text: string
}

/**
 * Split a mixed string into contiguous WinAnsi/ASCII runs (`/F1` Helvetica)
 * and non-ASCII/CJK runs (`/F2` STSong-Light `/UniGB-UTF16-H`) so digits,
 * invoice codes, punctuation, and `¥` never pass through Adobe-GB1 CID mapping.
 */
export function splitPdfTextRuns(text: string): PdfTextRun[] {
  const runs: PdfTextRun[] = []
  if (!text) return runs
  let curFont: "F1" | "F2" = isWinAnsiByteChar(text.charCodeAt(0)) ? "F1" : "F2"
  let start = 0
  for (let i = 1; i < text.length; i += 1) {
    const nextFont: "F1" | "F2" = isWinAnsiByteChar(text.charCodeAt(i)) ? "F1" : "F2"
    if (nextFont !== curFont) {
      runs.push({ font: curFont, text: text.slice(start, i) })
      curFont = nextFont
      start = i
    }
  }
  runs.push({ font: curFont, text: text.slice(start) })
  return runs
}

function estimateHelveticaCharWidthEm(code: number): number {
  if (code >= 0x20 && code <= 0x7e) {
    return HELVETICA_AFM_WIDTHS_ASCII[code - 0x20] / 1000
  }
  if (code === 0x00a5) return 556 / 1000
  return 0.556
}

function estimateF2CharWidthEm(
  codePoint: number,
  embedded: EmbeddedTrueTypeContext | null,
): number {
  if (embedded) {
    const entry = getOrAssignEmbeddedCid(codePoint, embedded)
    return entry.advanceWidth / embedded.unitsPerEm
  }
  return 1
}

function estimateRunAdvancePt(
  run: PdfTextRun,
  fontSizePt: number,
  embedded: EmbeddedTrueTypeContext | null,
): number {
  let em = 0
  if (run.font === "F2") {
    for (const ch of run.text) {
      const code = ch.codePointAt(0)
      if (code === undefined) continue
      em += estimateF2CharWidthEm(code, embedded)
    }
    return em * fontSizePt
  }
  for (let i = 0; i < run.text.length; i += 1) {
    em += estimateHelveticaCharWidthEm(run.text.charCodeAt(i))
  }
  return em * fontSizePt
}

function emitTextDrawOps(
  text: string,
  fontSizePt: number,
  usedCids: Set<number>,
  embedded: EmbeddedTrueTypeContext | null,
  deltaXMm?: readonly number[],
  scaleX = 1,
): string[] {
  if (!text) return []
  const ops: string[] = []

  // Respect GB/T 33190 per-glyph horizontal advances when DeltaX is provided.
  if (deltaXMm && deltaXMm.length > 0) {
    const chars = Array.from(text)
    let activeFont: "F1" | "F2" | null = null
    for (let i = 0; i < chars.length; i += 1) {
      const ch = chars[i]
      const cp = ch.codePointAt(0)
      if (cp === undefined) continue
      const font: "F1" | "F2" = isWinAnsiByteChar(cp) ? "F1" : "F2"
      if (font !== activeFont) {
        ops.push(`/${font} ${fmt(fontSizePt)} Tf`)
        activeFont = font
      }
      if (font === "F1") {
        ops.push(`${escapePdfLiteralString(ch)} Tj`)
      } else {
        ops.push(`${encodeCidHex(ch, usedCids, embedded)} Tj`)
      }
      if (i < chars.length - 1) {
        let adv: number
        if (i < deltaXMm.length && Number.isFinite(deltaXMm[i])) {
          adv = mmToPt(deltaXMm[i]) * scaleX
        } else {
          const nextCp = chars[i + 1].codePointAt(0)
          const nextFont: "F1" | "F2" =
            nextCp !== undefined && isWinAnsiByteChar(nextCp) ? "F1" : "F2"
          const baseEm =
            font === "F1"
              ? estimateHelveticaCharWidthEm(cp)
              : estimateF2CharWidthEm(cp, embedded)
          adv = (baseEm + (nextFont !== font ? MIXED_SCRIPT_GAP_EM : 0)) * fontSizePt
        }
        if (adv !== 0) {
          ops.push(`${fmt(adv)} 0 Td`)
        }
      }
    }
    return ops
  }

  const runs = splitPdfTextRuns(text)
  if (runs.length === 0) return []
  for (let i = 0; i < runs.length; i += 1) {
    const run = runs[i]
    if (run.font === "F1") {
      ops.push(`/F1 ${fmt(fontSizePt)} Tf`)
      ops.push(`${escapePdfLiteralString(run.text)} Tj`)
    } else {
      ops.push(`/F2 ${fmt(fontSizePt)} Tf`)
      ops.push(`${encodeCidHex(run.text, usedCids, embedded)} Tj`)
    }
    if (i < runs.length - 1) {
      const baseAdv = estimateRunAdvancePt(run, fontSizePt, embedded)
      const gapPt = runs[i + 1].font !== run.font ? MIXED_SCRIPT_GAP_EM * fontSizePt : 0
      const adv = baseAdv + gapPt
      if (adv > 0) {
        // Explicit inline positioning keeps mixed ASCII/CJK runs cleanly separated.
        ops.push(`${fmt(adv)} 0 Td`)
      }
    }
  }
  return ops
}

function collectLayerNonAsciiCodePoints(
  layers: readonly OfdLayer[],
  redactions: readonly OfdRectMm[],
  out: Set<number>,
): void {
  for (const layer of layers) {
    for (const obj of layer.objects) {
      if (obj.kind !== "text") continue
      const isRedacted = redactions.some(
        (r) =>
          obj.boundaryMm.x < r.x + r.width &&
          obj.boundaryMm.x + obj.boundaryMm.width > r.x &&
          obj.boundaryMm.y < r.y + r.height &&
          obj.boundaryMm.y + obj.boundaryMm.height > r.y,
      )
      if (isRedacted) continue
      for (const tc of obj.textCodes) {
        for (const ch of tc.text) {
          const cp = ch.codePointAt(0)
          if (cp !== undefined && !isWinAnsiByteChar(cp)) out.add(cp)
        }
      }
    }
  }
}

function collectDocumentNonAsciiCodePoints(doc: OfdDocument): Set<number> {
  const out = new Set<number>()
  for (const page of doc.pages) {
    const pageRedactions: OfdRectMm[] = [
      ...(doc.redactions?.filter((r) => r.pageIndex === page.pageIndex).map((r) => r.boundaryMm) ?? []),
      ...doc.annotations
        .filter((a) => a.pageIndex === page.pageIndex && a.type === "Redact")
        .map((a) => a.boundaryMm),
    ]
    for (const ref of page.templateRefs) {
      if (ref.zOrder === "Foreground") continue
      const tpl = doc.templates[ref.templateId]
      if (tpl) collectLayerNonAsciiCodePoints(tpl.layers, pageRedactions, out)
    }
    collectLayerNonAsciiCodePoints(page.layers, pageRedactions, out)
    for (const ref of page.templateRefs) {
      if (ref.zOrder !== "Foreground") continue
      const tpl = doc.templates[ref.templateId]
      if (tpl) collectLayerNonAsciiCodePoints(tpl.layers, pageRedactions, out)
    }
    for (const seal of doc.seals) {
      for (const stamp of seal.stampAnnots) {
        if (stamp.pageIndex !== page.pageIndex) continue
        if (seal.pictureType === "ofd" && seal.nestedOfd && seal.nestedOfd.pages.length > 0) {
          collectLayerNonAsciiCodePoints(seal.nestedOfd.pages[0].layers, [], out)
        }
      }
    }
    for (const annot of doc.annotations) {
      if (annot.pageIndex !== page.pageIndex || annot.type !== "FreeText" || !annot.remark) continue
      for (const ch of annot.remark) {
        const cp = ch.codePointAt(0)
        if (cp !== undefined && !isWinAnsiByteChar(cp)) out.add(cp)
      }
    }
  }
  return out
}

function resolveEmbeddedTrueType(
  doc: OfdDocument,
  options: ExportOfdAsPdfOptions | undefined,
  requiredCodePoints: Set<number>,
): EmbeddedTrueTypeContext | null {
  if (requiredCodePoints.size === 0) return null

  let candidate: Uint8Array | undefined
  if (options?.cjkFontBytes) {
    if (isTrueTypeSfnt(options.cjkFontBytes)) {
      candidate = options.cjkFontBytes
    }
  } else if (options?.embedDocumentFonts !== false) {
    candidate = Object.values(doc.fonts).find(
      (f) => f.fontFileBytes && isTrueTypeSfnt(f.fontFileBytes),
    )?.fontFileBytes
  }
  if (!candidate) return null

  try {
    const font = createFont(candidate)
    if (typeof font.glyphForCodePoint !== "function") return null
    for (const cp of requiredCodePoints) {
      const glyph = font.glyphForCodePoint(cp)
      if (!glyph || typeof glyph.id !== "number" || glyph.id <= 0) {
        return null
      }
    }
    const unitsPerEm = font.unitsPerEm && font.unitsPerEm > 0 ? font.unitsPerEm : 1000
    const baseFontName = sanitizePdfFontName(
      font.postscriptName ?? font.fullName ?? font.familyName,
    )
    return {
      bytes: candidate,
      font,
      unitsPerEm,
      baseFontName,
      cidMap: new Map(),
      nextCid: 1,
    }
  } catch {
    return null
  }
}

function pathCommandsToPdfOps(
  commands: readonly OfdPathCommand[],
  boxX: number,
  boxY: number,
  pageHeightPt: number,
  scaleX = 1,
  scaleY = 1,
): string {
  const ops: string[] = []
  let curX = 0
  let curY = 0
  const tx = (x: number) => fmt(boxX + x * scaleX)
  const ty = (y: number) => fmt(pageHeightPt - (boxY + y * scaleY))

  for (const cmd of commands) {
    switch (cmd.type) {
      case "M":
        ops.push(`${tx(cmd.x)} ${ty(cmd.y)} m`)
        curX = cmd.x
        curY = cmd.y
        break
      case "L":
        ops.push(`${tx(cmd.x)} ${ty(cmd.y)} l`)
        curX = cmd.x
        curY = cmd.y
        break
      case "Q": {
        const c1x = curX + (2 / 3) * (cmd.x1 - curX)
        const c1y = curY + (2 / 3) * (cmd.y1 - curY)
        const c2x = cmd.x + (2 / 3) * (cmd.x1 - cmd.x)
        const c2y = cmd.y + (2 / 3) * (cmd.y1 - cmd.y)
        ops.push(`${tx(c1x)} ${ty(c1y)} ${tx(c2x)} ${ty(c2y)} ${tx(cmd.x)} ${ty(cmd.y)} c`)
        curX = cmd.x
        curY = cmd.y
        break
      }
      case "B":
        ops.push(`${tx(cmd.x1)} ${ty(cmd.y1)} ${tx(cmd.x2)} ${ty(cmd.y2)} ${tx(cmd.x)} ${ty(cmd.y)} c`)
        curX = cmd.x
        curY = cmd.y
        break
      case "A":
        ops.push(`${tx(cmd.x)} ${ty(cmd.y)} l`)
        curX = cmd.x
        curY = cmd.y
        break
      case "C":
        ops.push("h")
        break
    }
  }
  return ops.join("\n")
}

interface ImageXObjectBuild {
  name: string
  objId: number
  width: number
  height: number
}

function buildImageXObject(
  bytes: Uint8Array,
  mimeType: string | undefined,
  addObject: (body: Uint8Array) => number,
  name: string,
): ImageXObjectBuild | null {
  try {
    if (mimeType === "image/jpeg" || (bytes[0] === 0xff && bytes[1] === 0xd8)) {
      let width = 100
      let height = 100
      for (let i = 2; i < bytes.length - 9; i += 1) {
        if (bytes[i] === 0xff && (bytes[i + 1] === 0xc0 || bytes[i + 1] === 0xc2)) {
          height = (bytes[i + 5] << 8) | bytes[i + 6]
          width = (bytes[i + 7] << 8) | bytes[i + 8]
          break
        }
      }
      const header = enc.encode(
        `<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8 /Filter /DCTDecode /Length ${bytes.byteLength} >>\nstream\n`,
      )
      const footer = enc.encode("\nendstream")
      const objId = addObject(concatBytes([header, bytes, footer]))
      return { name, objId, width, height }
    }

    if (mimeType === "image/png" || (bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47)) {
      const png = decodePng(bytes)
      const { width, height, channels, data } = png
      const pixelCount = width * height
      const rgb = new Uint8Array(pixelCount * 3)
      let alpha: Uint8Array | undefined

      if (channels === 4) {
        alpha = new Uint8Array(pixelCount)
        for (let i = 0; i < pixelCount; i += 1) {
          rgb[i * 3] = data[i * 4]
          rgb[i * 3 + 1] = data[i * 4 + 1]
          rgb[i * 3 + 2] = data[i * 4 + 2]
          alpha[i] = data[i * 4 + 3]
        }
      } else if (channels === 3) {
        for (let i = 0; i < pixelCount * 3; i += 1) {
          rgb[i] = data[i]
        }
      } else if (channels === 2) {
        alpha = new Uint8Array(pixelCount)
        for (let i = 0; i < pixelCount; i += 1) {
          const g = data[i * 2]
          rgb[i * 3] = g
          rgb[i * 3 + 1] = g
          rgb[i * 3 + 2] = g
          alpha[i] = data[i * 2 + 1]
        }
      } else {
        for (let i = 0; i < pixelCount; i += 1) {
          const g = data[i]
          rgb[i * 3] = g
          rgb[i * 3 + 1] = g
          rgb[i * 3 + 2] = g
        }
      }

      let smaskRef = ""
      if (alpha) {
        const sHeader = enc.encode(
          `<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceGray /BitsPerComponent 8 /Length ${alpha.byteLength} >>\nstream\n`,
        )
        const sFooter = enc.encode("\nendstream")
        const sId = addObject(concatBytes([sHeader, alpha, sFooter]))
        smaskRef = ` /SMask ${sId} 0 R`
      }

      const header = enc.encode(
        `<< /Type /XObject /Subtype /Image /Width ${width} /Height ${height} /ColorSpace /DeviceRGB /BitsPerComponent 8${smaskRef} /Length ${rgb.byteLength} >>\nstream\n`,
      )
      const footer = enc.encode("\nendstream")
      const objId = addObject(concatBytes([header, rgb, footer]))
      return { name, objId, width, height }
    }
  } catch {
    return null
  }
  return null
}

function renderLayersToPdfOps(
  layers: readonly OfdLayer[],
  pageHeightPt: number,
  offsetXPt: number,
  offsetYPt: number,
  scaleX: number,
  scaleY: number,
  imageMap: Map<string, ImageXObjectBuild>,
  registerImage: (key: string, bytes: Uint8Array, mimeType?: string) => ImageXObjectBuild | null,
  redactions: readonly OfdRectMm[],
  usedCids: Set<number>,
  embedded: EmbeddedTrueTypeContext | null,
): string[] {
  const ops: string[] = []

  for (const layer of layers) {
    for (const obj of layer.objects) {
      if (obj.kind === "path") {
        ops.push("q")
        const bx = offsetXPt + mmToPt(obj.boundaryMm.x) * scaleX
        const by = offsetYPt + mmToPt(obj.boundaryMm.y) * scaleY
        const [sr, sg, sb] = colorToRgb01(obj.strokeColor)
        const [fr, fg, fb] = colorToRgb01(obj.fillColor)
        ops.push(`${fmt(sr)} ${fmt(sg)} ${fmt(sb)} RG`)
        ops.push(`${fmt(fr)} ${fmt(fg)} ${fmt(fb)} rg`)
        ops.push(`${fmt(Math.max(0.2, mmToPt(obj.lineWidthMm) * ((scaleX + scaleY) / 2)))} w`)
        if (obj.effectiveCtm) {
          const [a, b, c, d, e, f] = obj.effectiveCtm
          ops.push(`1 0 0 -1 ${fmt(bx)} ${fmt(pageHeightPt - by)} cm`)
          ops.push(`${fmt(a)} ${fmt(b)} ${fmt(c)} ${fmt(d)} ${fmt(mmToPt(e) * scaleX)} ${fmt(mmToPt(f) * scaleY)} cm`)
          ops.push(pathCommandsToPdfOps(obj.commands, 0, 0, 0, mmToPt(1) * scaleX, -mmToPt(1) * scaleY))
        } else {
          ops.push(pathCommandsToPdfOps(obj.commands, bx, by, pageHeightPt, mmToPt(1) * scaleX, mmToPt(1) * scaleY))
        }
        if (obj.fill && obj.stroke) ops.push("B")
        else if (obj.fill) ops.push("f")
        else if (obj.stroke) ops.push("S")
        else ops.push("n")
        ops.push("Q")
      } else if (obj.kind === "text") {
        const isRedacted = redactions.some(
          (r) =>
            obj.boundaryMm.x < r.x + r.width &&
            obj.boundaryMm.x + obj.boundaryMm.width > r.x &&
            obj.boundaryMm.y < r.y + r.height &&
            obj.boundaryMm.y + obj.boundaryMm.height > r.y,
        )
        if (isRedacted) continue
        ops.push("q")
        const [fr, fg, fb] = colorToRgb01(obj.fillColor)
        ops.push(`${fmt(fr)} ${fmt(fg)} ${fmt(fb)} rg`)
        const fontSizePt = Math.max(4, mmToPt(obj.sizeMm) * scaleY)
        const bx = offsetXPt + mmToPt(obj.boundaryMm.x) * scaleX
        const by = offsetYPt + mmToPt(obj.boundaryMm.y) * scaleY
        if (obj.effectiveCtm) {
          const [a, b, c, d, e, f] = obj.effectiveCtm
          ops.push(`1 0 0 -1 ${fmt(bx)} ${fmt(pageHeightPt - by)} cm`)
          ops.push(`${fmt(a)} ${fmt(b)} ${fmt(c)} ${fmt(d)} ${fmt(mmToPt(e) * scaleX)} ${fmt(mmToPt(f) * scaleY)} cm`)
          for (const tc of obj.textCodes) {
            const drawOps = emitTextDrawOps(tc.text, fontSizePt, usedCids, embedded, tc.deltaX, scaleX)
            if (drawOps.length === 0) continue
            ops.push("BT")
            ops.push(`1 0 0 -1 ${fmt(mmToPt(tc.x) * scaleX)} ${fmt(mmToPt(tc.y) * scaleY)} Tm`)
            ops.push(...drawOps)
            ops.push("ET")
          }
        } else {
          for (const tc of obj.textCodes) {
            const textX = bx + mmToPt(tc.x) * scaleX
            const textY = pageHeightPt - (by + mmToPt(tc.y) * scaleY)
            const drawOps = emitTextDrawOps(tc.text, fontSizePt, usedCids, embedded, tc.deltaX, scaleX)
            if (drawOps.length === 0) continue
            ops.push("BT")
            ops.push(`1 0 0 1 ${fmt(textX)} ${fmt(textY)} Tm`)
            ops.push(...drawOps)
            ops.push("ET")
          }
        }
        ops.push("Q")
      } else if (obj.kind === "image" && obj.bytes) {
        const key = `media:${obj.resourceId}:${obj.id}`
        let img = imageMap.get(key) ?? null
        if (!img) {
          img = registerImage(key, obj.bytes, obj.mimeType)
        }
        if (img) {
          const x = offsetXPt + mmToPt(obj.boundaryMm.x) * scaleX
          const w = mmToPt(obj.boundaryMm.width) * scaleX
          const h = mmToPt(obj.boundaryMm.height) * scaleY
          const y = pageHeightPt - (offsetYPt + mmToPt(obj.boundaryMm.y) * scaleY + h)
          ops.push(`q ${fmt(w)} 0 0 ${fmt(h)} ${fmt(x)} ${fmt(y)} cm /${img.name} Do Q`)
        }
      }
    }
  }

  return ops
}

/**
 * Clean-room pure TypeScript export of an `OfdDocument` to standard `%PDF-1.4` bytes.
 * Uses Helvetica (`/F1`, `WinAnsiEncoding`) for ASCII & `¥` runs and a predefined
 * Adobe-GB1 Type0 CIDFont (`/F2`, `STSong-Light`, `/Encoding /UniGB-UTF16-H` +
 * embedded `/ToUnicode` CMap) for CJK/non-ASCII runs so both rasterizers (PDFium,
 * Chrome, Acrobat) and text extractors (`pdfjs-dist` without `cMapUrl`) match 100%.
 */
export function exportOfdAsPdf(
  doc: OfdDocument,
  options?: ExportOfdAsPdfOptions,
): Uint8Array {
  const objects: PdfObjectEntry[] = []
  let nextId = 1

  const reserveId = (): number => {
    const id = nextId
    nextId += 1
    return id
  }

  const setObject = (id: number, body: Uint8Array): void => {
    objects.push({ id, body })
  }

  const addObject = (body: Uint8Array): number => {
    const id = reserveId()
    setObject(id, body)
    return id
  }

  const catalogId = reserveId()
  const pagesId = reserveId()
  const fontId = addObject(
    enc.encode("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica /Encoding /WinAnsiEncoding >>"),
  )
  // Reserve Type0 CJK font objects; populated after scanning all pages so /ToUnicode covers every glyph.
  const cjkFontId = reserveId()
  const cjkDescendantId = reserveId()
  const cjkDescriptorId = reserveId()
  const cjkToUnicodeId = reserveId()
  const cjkFontFileId = reserveId()
  const cjkCidToGidId = reserveId()
  const usedCids = new Set<number>()
  const requiredCjkCodePoints = collectDocumentNonAsciiCodePoints(doc)
  const embeddedTrueType = resolveEmbeddedTrueType(doc, options, requiredCjkCodePoints)

  const pageIds: number[] = []
  const globalImages = new Map<string, ImageXObjectBuild>()
  let imgCounter = 0

  const registerImage = (key: string, bytes: Uint8Array, mimeType?: string): ImageXObjectBuild | null => {
    const existing = globalImages.get(key)
    if (existing) return existing
    imgCounter += 1
    const built = buildImageXObject(bytes, mimeType, addObject, `Im${imgCounter}`)
    if (built) globalImages.set(key, built)
    return built
  }

  for (const page of doc.pages) {
    const widthPt = mmToPt(page.widthMm)
    const heightPt = mmToPt(page.heightMm)
    const pageImages = new Map<string, ImageXObjectBuild>()
    const localRegister = (key: string, bytes: Uint8Array, mimeType?: string): ImageXObjectBuild | null => {
      const img = registerImage(key, bytes, mimeType)
      if (img) pageImages.set(img.name, img)
      return img
    }

    const pageRedactions: OfdRectMm[] = [
      ...(doc.redactions?.filter((r) => r.pageIndex === page.pageIndex).map((r) => r.boundaryMm) ?? []),
      ...doc.annotations
        .filter((a) => a.pageIndex === page.pageIndex && a.type === "Redact")
        .map((a) => a.boundaryMm),
    ]

    const ops: string[] = []
    ops.push(`1 1 1 rg 0 0 ${fmt(widthPt)} ${fmt(heightPt)} re f`)

    for (const ref of page.templateRefs) {
      if (ref.zOrder === "Foreground") continue
      const tpl = doc.templates[ref.templateId]
      if (!tpl) continue
      ops.push(...renderLayersToPdfOps(tpl.layers, heightPt, 0, 0, 1, 1, pageImages, localRegister, pageRedactions, usedCids, embeddedTrueType))
    }

    ops.push(...renderLayersToPdfOps(page.layers, heightPt, 0, 0, 1, 1, pageImages, localRegister, pageRedactions, usedCids, embeddedTrueType))

    for (const ref of page.templateRefs) {
      if (ref.zOrder !== "Foreground") continue
      const tpl = doc.templates[ref.templateId]
      if (!tpl) continue
      ops.push(...renderLayersToPdfOps(tpl.layers, heightPt, 0, 0, 1, 1, pageImages, localRegister, pageRedactions, usedCids, embeddedTrueType))
    }

    for (const seal of doc.seals) {
      for (const stamp of seal.stampAnnots) {
        if (stamp.pageIndex !== page.pageIndex) continue
        const sx = mmToPt(stamp.boundaryMm.x)
        const sy = mmToPt(stamp.boundaryMm.y)
        const sw = mmToPt(stamp.boundaryMm.width)
        const sh = mmToPt(stamp.boundaryMm.height)

        if (seal.pictureType === "ofd" && seal.nestedOfd && seal.nestedOfd.pages.length > 0) {
          const subPage = seal.nestedOfd.pages[0]
          const subW = Math.max(1, mmToPt(subPage.widthMm))
          const subH = Math.max(1, mmToPt(subPage.heightMm))
          ops.push(
            ...renderLayersToPdfOps(
              subPage.layers,
              heightPt,
              sx,
              sy,
              sw / subW,
              sh / subH,
              pageImages,
              localRegister,
              [],
              usedCids,
              embeddedTrueType,
            ),
          )
        } else if (seal.pictureBytes && (seal.pictureType === "png" || seal.pictureType === "jpg" || seal.pictureType === "jpeg")) {
          const mime = seal.pictureType === "png" ? "image/png" : "image/jpeg"
          const img = localRegister(`seal:${seal.signId}:${stamp.id}`, seal.pictureBytes, mime)
          if (img) {
            const pdfY = heightPt - (sy + sh)
            ops.push(`q ${fmt(sw)} 0 0 ${fmt(sh)} ${fmt(sx)} ${fmt(pdfY)} cm /${img.name} Do Q`)
          }
        } else {
          ops.push(`q 0.8 0.1 0.1 RG 1 w ${fmt(sx)} ${fmt(heightPt - (sy + sh))} ${fmt(sw)} ${fmt(sh)} re S Q`)
        }
      }
    }

    const pageAnnots = doc.annotations.filter((a) => a.pageIndex === page.pageIndex)
    const annotIds: number[] = []
    for (const annot of pageAnnots) {
      const ax = mmToPt(annot.boundaryMm.x)
      const aw = mmToPt(annot.boundaryMm.width)
      const ah = mmToPt(annot.boundaryMm.height)
      const ay = heightPt - (mmToPt(annot.boundaryMm.y) + ah)
      const [cr, cg, cb] = parseCssColor(annot.color)

      if (annot.type === "Redact") {
        ops.push(`q 0 0 0 rg ${fmt(ax)} ${fmt(ay)} ${fmt(aw)} ${fmt(ah)} re f Q`)
      } else if (annot.type === "Stamp" && annot.dataUrl && annot.dataUrl.startsWith("data:image/png;base64,")) {
        const raw = base64ToBytes(annot.dataUrl.slice("data:image/png;base64,".length))
        const img = localRegister(`annot-stamp:${annot.id}`, raw, "image/png")
        if (img) {
          ops.push(`q ${fmt(aw)} 0 0 ${fmt(ah)} ${fmt(ax)} ${fmt(ay)} cm /${img.name} Do Q`)
        }
      } else if (annot.type === "Rect" || annot.type === "Highlight") {
        ops.push(`q ${fmt(cr)} ${fmt(cg)} ${fmt(cb)} RG 1 w ${fmt(ax)} ${fmt(ay)} ${fmt(aw)} ${fmt(ah)} re S Q`)
      } else if (annot.type === "FreeText" && annot.remark) {
        const drawOps = emitTextDrawOps(annot.remark, 10, usedCids, embeddedTrueType)
        if (drawOps.length > 0) {
          ops.push(`q 0.06 0.09 0.16 rg BT 1 0 0 1 ${fmt(ax + 2)} ${fmt(ay + ah - 11)} Tm ${drawOps.join(" ")} ET Q`)
        }
      }

      if (annot.remark) {
        const contentEncoded = encodePdfTextHexOrLiteral(annot.remark).encoded
        annotIds.push(
          addObject(
            enc.encode(
              `<< /Type /Annot /Subtype /Text /Rect [${fmt(ax)} ${fmt(ay)} ${fmt(ax + aw)} ${fmt(ay + ah)}] /Contents ${contentEncoded} /F 4 >>`,
            ),
          ),
        )
      }
    }

    const contentStream = enc.encode(ops.join("\n"))
    const contentId = addObject(
      concatBytes([
        enc.encode(`<< /Length ${contentStream.byteLength} >>\nstream\n`),
        contentStream,
        enc.encode("\nendstream"),
      ]),
    )

    const fontDict = usedCids.size > 0
      ? `/Font << /F1 ${fontId} 0 R /F2 ${cjkFontId} 0 R >>`
      : `/Font << /F1 ${fontId} 0 R >>`
    const xObjectDict = pageImages.size > 0
      ? ` /XObject << ${[...pageImages.entries()].map(([n, img]) => `/${n} ${img.objId} 0 R`).join(" ")} >>`
      : ""
    const annotsDict = annotIds.length > 0
      ? ` /Annots [${annotIds.map((id) => `${id} 0 R`).join(" ")}]`
      : ""

    const pageId = addObject(
      enc.encode(
        `<< /Type /Page /Parent ${pagesId} 0 R /MediaBox [0 0 ${fmt(widthPt)} ${fmt(heightPt)}] /Resources << ${fontDict}${xObjectDict} >> /Contents ${contentId} 0 R${annotsDict} >>`,
      ),
    )
    pageIds.push(pageId)
  }

  // Finalize Type0 CJK font objects: embedded TrueType CIDFontType2 when available & covering all glyphs,
  // otherwise fallback to STSong-Light + predefined /UniGB-UTF16-H + /ToUnicode CMap.
  const hasCjk = usedCids.size > 0
  if (hasCjk && embeddedTrueType && embeddedTrueType.cidMap.size > 0) {
    const sortedEntries = [...embeddedTrueType.cidMap.entries()].sort((a, b) => a[1].cid - b[1].cid)
    const toUnicodeEntries = sortedEntries.map(([cp, info]) => [info.cid, cp] as const)
    const cmapStream = enc.encode(buildToUnicodeCMap(toUnicodeEntries))
    setObject(
      cjkToUnicodeId,
      concatBytes([
        enc.encode(`<< /Length ${cmapStream.byteLength} >>\nstream\n`),
        cmapStream,
        enc.encode("\nendstream"),
      ]),
    )

    const fontFileCompressed = zlibSync(embeddedTrueType.bytes)
    setObject(
      cjkFontFileId,
      concatBytes([
        enc.encode(
          `<< /Length ${fontFileCompressed.byteLength} /Length1 ${embeddedTrueType.bytes.byteLength} /Filter /FlateDecode >>\nstream\n`,
        ),
        fontFileCompressed,
        enc.encode("\nendstream"),
      ]),
    )

    const cidToGidRaw = new Uint8Array((sortedEntries.length + 1) * 2)
    for (const [, info] of sortedEntries) {
      const offset = info.cid * 2
      cidToGidRaw[offset] = (info.gid >> 8) & 0xff
      cidToGidRaw[offset + 1] = info.gid & 0xff
    }
    const cidToGidCompressed = zlibSync(cidToGidRaw)
    setObject(
      cjkCidToGidId,
      concatBytes([
        enc.encode(`<< /Length ${cidToGidCompressed.byteLength} /Filter /FlateDecode >>\nstream\n`),
        cidToGidCompressed,
        enc.encode("\nendstream"),
      ]),
    )

    const scale = 1000 / embeddedTrueType.unitsPerEm
    const bbox = embeddedTrueType.font.bbox
    const bboxStr = bbox
      ? `[${Math.round(bbox.minX * scale)} ${Math.round(bbox.minY * scale)} ${Math.round(bbox.maxX * scale)} ${Math.round(bbox.maxY * scale)}]`
      : "[0 -200 1000 900]"
    const ascent =
      typeof embeddedTrueType.font.ascent === "number"
        ? Math.round(embeddedTrueType.font.ascent * scale)
        : 880
    const descent =
      typeof embeddedTrueType.font.descent === "number"
        ? Math.round(embeddedTrueType.font.descent * scale)
        : -120
    const capHeight =
      typeof embeddedTrueType.font.capHeight === "number"
        ? Math.round(embeddedTrueType.font.capHeight * scale)
        : 700
    const widths = sortedEntries.map(([, info]) => Math.round(info.advanceWidth * scale))

    setObject(
      cjkDescriptorId,
      enc.encode(
        `<< /Type /FontDescriptor /FontName /${embeddedTrueType.baseFontName} /Flags 4 /FontBBox ${bboxStr} /ItalicAngle 0 /Ascent ${ascent} /Descent ${descent} /CapHeight ${capHeight} /StemV 80 /FontFile2 ${cjkFontFileId} 0 R >>`,
      ),
    )
    setObject(
      cjkDescendantId,
      enc.encode(
        `<< /Type /Font /Subtype /CIDFontType2 /BaseFont /${embeddedTrueType.baseFontName} /CIDSystemInfo << /Registry (Adobe) /Ordering (Identity) /Supplement 0 >> /FontDescriptor ${cjkDescriptorId} 0 R /DW 1000 /W [1 [${widths.join(" ")}]] /CIDToGIDMap ${cjkCidToGidId} 0 R >>`,
      ),
    )
    setObject(
      cjkFontId,
      enc.encode(
        `<< /Type /Font /Subtype /Type0 /BaseFont /${embeddedTrueType.baseFontName} /Encoding /Identity-H /DescendantFonts [${cjkDescendantId} 0 R] /ToUnicode ${cjkToUnicodeId} 0 R >>`,
      ),
    )
  } else if (hasCjk) {
    const toUnicodeEntries = [...usedCids]
      .sort((a, b) => a - b)
      .map((cp) => [cp, cp] as const)
    const cmapStream = enc.encode(buildToUnicodeCMap(toUnicodeEntries))
    setObject(
      cjkToUnicodeId,
      concatBytes([
        enc.encode(`<< /Length ${cmapStream.byteLength} >>\nstream\n`),
        cmapStream,
        enc.encode("\nendstream"),
      ]),
    )
    setObject(
      cjkDescriptorId,
      enc.encode(
        "<< /Type /FontDescriptor /FontName /STSong-Light /Flags 4 /FontBBox [0 -200 1000 900] /ItalicAngle 0 /Ascent 880 /Descent -120 /CapHeight 700 /StemV 80 >>",
      ),
    )
    setObject(
      cjkDescendantId,
      enc.encode(
        `<< /Type /Font /Subtype /CIDFontType0 /BaseFont /STSong-Light /CIDSystemInfo << /Registry (Adobe) /Ordering (GB1) /Supplement 4 >> /FontDescriptor ${cjkDescriptorId} 0 R /DW 1000 /W [32 126 500 165 165 550] >>`,
      ),
    )
    setObject(
      cjkFontId,
      enc.encode(
        `<< /Type /Font /Subtype /Type0 /BaseFont /STSong-Light /Encoding /UniGB-UTF16-H /DescendantFonts [${cjkDescendantId} 0 R] /ToUnicode ${cjkToUnicodeId} 0 R >>`,
      ),
    )
    setObject(cjkFontFileId, enc.encode("null"))
    setObject(cjkCidToGidId, enc.encode("null"))
  } else {
    // Emit empty null objects for unused reserved IDs so xref remains strictly valid.
    setObject(cjkFontId, enc.encode("null"))
    setObject(cjkDescendantId, enc.encode("null"))
    setObject(cjkDescriptorId, enc.encode("null"))
    setObject(cjkToUnicodeId, enc.encode("null"))
    setObject(cjkFontFileId, enc.encode("null"))
    setObject(cjkCidToGidId, enc.encode("null"))
  }

  setObject(
    pagesId,
    enc.encode(`<< /Type /Pages /Count ${pageIds.length} /Kids [${pageIds.map((id) => `${id} 0 R`).join(" ")}] >>`),
  )
  setObject(catalogId, enc.encode(`<< /Type /Catalog /Pages ${pagesId} 0 R >>`))

  const infoTitle = doc.docInfo.title
    ? ` /Title ${encodePdfTextHexOrLiteral(doc.docInfo.title).encoded}`
    : ""
  const infoId = addObject(
    enc.encode(`<< /Producer (arcships-ofd-core)${infoTitle} >>`),
  )

  objects.sort((a, b) => a.id - b.id)

  const header = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34, 0x0a, 0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a])
  const chunks: Uint8Array[] = [header]
  const offsets: number[] = new Array(nextId).fill(0)
  let cursor = header.byteLength

  for (const obj of objects) {
    offsets[obj.id] = cursor
    const prefix = enc.encode(`${obj.id} 0 obj\n`)
    const suffix = enc.encode("\nendobj\n")
    chunks.push(prefix, obj.body, suffix)
    cursor += prefix.byteLength + obj.body.byteLength + suffix.byteLength
  }

  const xrefOffset = cursor
  const xrefLines = [`xref\n0 ${nextId}\n`, "0000000000 65535 f \n"]
  for (let i = 1; i < nextId; i += 1) {
    xrefLines.push(`${String(offsets[i]).padStart(10, "0")} 00000 n \n`)
  }
  const trailer =
    `trailer\n<< /Size ${nextId} /Root ${catalogId} 0 R /Info ${infoId} 0 R >>\n` +
    `startxref\n${xrefOffset}\n%%EOF\n`

  chunks.push(enc.encode(xrefLines.join("") + trailer))
  return concatBytes(chunks)
}

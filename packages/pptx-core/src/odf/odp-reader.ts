/**
 * Clean-room ODF presentation (`.odp` / `.otp`) reader.
 *
 * Parses `content.xml` and `styles.xml` inside an ODF ZIP archive using `fflate`
 * and `@arcships/pptx-core`'s zero-dependency XML parser (`editor/xml.ts`).
 * Supports `draw:page`, `draw:frame` (`svg:x/y/width/height` in cm/mm/in/pt/px/pc),
 * `draw:text-box`, `draw:custom-shape` / basic shapes, `draw:image` (media
 * extracted safely from ZIP), `table:table` (with repeat caps against DoS),
 * and `draw:g` groups. Produces an `EditablePptxDeck` plus a standard `.pptx`
 * ZIP archive via `exportPptxDeckBytes`.
 *
 * Zero DOM dependencies, zero new npm packages, Apache-2.0 clean-room.
 */

import { strFromU8, unzipSync } from "fflate"
import { createDefaultPptxTheme, createEditorId } from "../editor/factory"
import { exportPptxDeckBytes } from "../editor/exporter"
import {
  PPTX_EMU_PER_INCH,
  PPTX_EMU_PER_PT,
  PPTX_EMU_PER_PX,
  normalizeHexColor,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxFillStyle,
  type PptxImageElement,
  type PptxShapeElement,
  type PptxShapePreset,
  type PptxStrokeStyle,
  type PptxTableCell,
  type PptxTableElement,
  type PptxTextAlign,
  type PptxTextParagraph,
  type PptxTextRun,
  type PptxTextRunStyle,
  type PptxTextboxElement,
} from "../editor/model"
import {
  parseXml,
  xmlAttr,
  xmlChildElements,
  xmlFindAll,
  xmlFindFirst,
  xmlFirstChild,
  type PptxXmlElement,
} from "../editor/xml"

const EMU_PER_CM = PPTX_EMU_PER_INCH / 2.54
const EMU_PER_MM = EMU_PER_CM / 10
const EMU_PER_PC = PPTX_EMU_PER_PT * 12

const LAYOUT_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"

/** Safety caps against crafted repeated rows/cols or deeply nested groups. */
const MAX_TABLE_ROWS = 200
const MAX_TABLE_COLS = 64
const MAX_GROUP_DEPTH = 16
const MAX_SPACE_REPEAT = 128

export type OdpSourceFormat = "odp" | "otp"

export interface OdpParseOptions {
  /** Hint for source format metadata (defaults to `"odp"`). */
  sourceFormat?: OdpSourceFormat
  /** Optional document title fallback. */
  title?: string
}

export interface OdpParseResult {
  deck: EditablePptxDeck
  /** Starter ECMA-376 `.pptx` ZIP archive generated from the parsed deck. */
  pptxBytes: Uint8Array
  sourceFormat: OdpSourceFormat
  defaultExportFormat: "pptx"
  isConvertedFromLegacy: true
  slideCount: number
  imageCount: number
  warnings: string[]
}

interface OdpResolvedStyle {
  textAlign?: PptxTextAlign
  fontSizePt?: number
  fontFamily?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  color?: string
  fill?: PptxFillStyle
  stroke?: PptxStrokeStyle
}

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

function normalizeZipPath(rawPath: string): string | undefined {
  const cleaned = rawPath.replace(/\\/gu, "/").replace(/^\.\//u, "").replace(/^\/+/u, "")
  if (!cleaned) return undefined
  const parts = cleaned.split("/")
  const out: string[] = []
  for (const part of parts) {
    if (!part || part === ".") continue
    if (part === "..") return undefined
    out.push(part)
  }
  return out.length > 0 ? out.join("/") : undefined
}

/** Convert an ODF length string (`cm`, `mm`, `in`, `pt`, `pc`, `px`) to EMU. */
export function odfLengthToEmu(raw: string | undefined): number | undefined {
  if (!raw) return undefined
  const match = /^\s*(-?\d+(?:\.\d+)?)\s*(cm|mm|in|pt|pc|px)?\s*$/iu.exec(raw)
  if (!match) return undefined
  const value = Number.parseFloat(match[1]!)
  if (!Number.isFinite(value)) return undefined
  const unit = (match[2] ?? "cm").toLowerCase()
  switch (unit) {
    case "in": return Math.round(value * PPTX_EMU_PER_INCH)
    case "cm": return Math.round(value * EMU_PER_CM)
    case "mm": return Math.round(value * EMU_PER_MM)
    case "pt": return Math.round(value * PPTX_EMU_PER_PT)
    case "pc": return Math.round(value * EMU_PER_PC)
    case "px": return Math.round(value * PPTX_EMU_PER_PX)
    default: return Math.round(value * EMU_PER_CM)
  }
}

function odfLengthToPt(raw: string | undefined): number | undefined {
  const emu = odfLengthToEmu(raw)
  if (emu === undefined) return undefined
  return Math.round((emu / PPTX_EMU_PER_PT) * 100) / 100
}

function parseColor(raw: string | undefined): string | undefined {
  if (!raw) return undefined
  const cleaned = raw.trim().replace(/^#/u, "")
  if (/^[0-9a-f]{6}$/iu.test(cleaned)) return cleaned.toUpperCase()
  return undefined
}

function mapTextAlign(raw: string | undefined): PptxTextAlign | undefined {
  switch (raw?.trim().toLowerCase()) {
    case "start":
    case "left": return "left"
    case "center": return "center"
    case "end":
    case "right": return "right"
    case "justify": return "justify"
    default: return undefined
  }
}

function detectMimeFromPath(path: string, bytes: Uint8Array): { mimeType: string; extension: string } {
  // Check magic bytes first.
  if (bytes.byteLength >= 4 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return { mimeType: "image/png", extension: "png" }
  }
  if (bytes.byteLength >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return { mimeType: "image/jpeg", extension: "jpg" }
  }
  if (bytes.byteLength >= 4 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return { mimeType: "image/gif", extension: "gif" }
  }
  const lower = path.toLowerCase()
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return { mimeType: "image/jpeg", extension: "jpg" }
  if (lower.endsWith(".gif")) return { mimeType: "image/gif", extension: "gif" }
  if (lower.endsWith(".svg")) return { mimeType: "image/svg+xml", extension: "svg" }
  if (lower.endsWith(".webp")) return { mimeType: "image/webp", extension: "webp" }
  return { mimeType: "image/png", extension: "png" }
}

function extractStyleMap(roots: readonly (PptxXmlElement | undefined)[]): Map<string, OdpResolvedStyle> {
  const map = new Map<string, OdpResolvedStyle>()
  for (const root of roots) {
    if (!root) continue
    for (const styleEl of xmlFindAll(root, "style")) {
      const name = xmlAttr(styleEl, "style:name") ?? xmlAttr(styleEl, "name")
      if (!name) continue
      const entry: OdpResolvedStyle = map.get(name) ? { ...map.get(name)! } : {}

      const pProps = xmlFirstChild(styleEl, "paragraph-properties")
      if (pProps) {
        const align = mapTextAlign(xmlAttr(pProps, "fo:text-align") ?? xmlAttr(pProps, "text-align"))
        if (align) entry.textAlign = align
      }

      const tProps = xmlFirstChild(styleEl, "text-properties")
      if (tProps) {
        const szPt = odfLengthToPt(xmlAttr(tProps, "fo:font-size") ?? xmlAttr(tProps, "font-size"))
        if (szPt !== undefined && szPt > 0) entry.fontSizePt = szPt
        const fontFamily = xmlAttr(tProps, "style:font-name") ?? xmlAttr(tProps, "fo:font-family")
        if (fontFamily) entry.fontFamily = fontFamily.replace(/^['"]|['"]$/gu, "")
        const color = parseColor(xmlAttr(tProps, "fo:color") ?? xmlAttr(tProps, "color"))
        if (color) entry.color = color
        const weight = xmlAttr(tProps, "fo:font-weight") ?? xmlAttr(tProps, "font-weight")
        if (weight === "bold" || weight === "700") entry.bold = true
        else if (weight === "normal" || weight === "400") entry.bold = false
        const fontStyle = xmlAttr(tProps, "fo:font-style") ?? xmlAttr(tProps, "font-style")
        if (fontStyle === "italic" || fontStyle === "oblique") entry.italic = true
        const underline = xmlAttr(tProps, "style:text-underline-style")
        if (underline && underline !== "none") entry.underline = true
      }

      const gProps = xmlFirstChild(styleEl, "graphic-properties")
      if (gProps) {
        const drawFill = xmlAttr(gProps, "draw:fill") ?? xmlAttr(gProps, "fill")
        const drawFillColor = parseColor(xmlAttr(gProps, "draw:fill-color") ?? xmlAttr(gProps, "fill-color"))
        if (drawFill === "none") entry.fill = { type: "none" }
        else if (drawFill === "solid" && drawFillColor) entry.fill = { type: "solid", color: drawFillColor }

        const drawStroke = xmlAttr(gProps, "draw:stroke") ?? xmlAttr(gProps, "stroke")
        const strokeColor = parseColor(xmlAttr(gProps, "svg:stroke-color") ?? xmlAttr(gProps, "stroke-color"))
        const strokeWidth = odfLengthToEmu(xmlAttr(gProps, "svg:stroke-width") ?? xmlAttr(gProps, "stroke-width"))
        if (drawStroke === "solid" && strokeColor) {
          entry.stroke = {
            color: strokeColor,
            ...(strokeWidth !== undefined && strokeWidth > 0 ? { widthEmu: strokeWidth } : {}),
          }
        }
      }

      map.set(name, entry)
    }
  }
  return map
}

function mergeRunStyle(base: OdpResolvedStyle | undefined, override: OdpResolvedStyle | undefined): PptxTextRunStyle {
  const fontSize = override?.fontSizePt ?? base?.fontSizePt
  const fontFamily = override?.fontFamily ?? base?.fontFamily
  const color = override?.color ?? base?.color
  const bold = override?.bold ?? base?.bold
  const italic = override?.italic ?? base?.italic
  const underline = override?.underline ?? base?.underline
  return {
    ...(fontSize !== undefined ? { fontSize } : {}),
    ...(fontFamily ? { fontFamily } : {}),
    ...(color ? { color } : {}),
    ...(bold !== undefined ? { bold } : {}),
    ...(italic !== undefined ? { italic } : {}),
    ...(underline !== undefined ? { underline } : {}),
  }
}

function extractInlineText(node: PptxXmlElement, styleMap: Map<string, OdpResolvedStyle>, baseStyle: OdpResolvedStyle | undefined): PptxTextRun[] {
  const runs: PptxTextRun[] = []

  const visit = (el: PptxXmlElement, currentStyle: OdpResolvedStyle | undefined): void => {
    for (const child of el.children) {
      if (child.kind === "text") {
        if (child.value.length > 0) {
          runs.push({ text: child.value, style: mergeRunStyle(baseStyle, currentStyle) })
        }
        continue
      }
      if (child.localName === "s") {
        const countRaw = xmlAttr(child, "text:c") ?? xmlAttr(child, "c")
        const count = countRaw ? Math.max(1, Math.min(MAX_SPACE_REPEAT, Number.parseInt(countRaw, 10) || 1)) : 1
        runs.push({ text: " ".repeat(count), style: mergeRunStyle(baseStyle, currentStyle) })
      } else if (child.localName === "tab") {
        runs.push({ text: "\t", style: mergeRunStyle(baseStyle, currentStyle) })
      } else if (child.localName === "line-break") {
        runs.push({ text: "\n", style: mergeRunStyle(baseStyle, currentStyle) })
      } else if (child.localName === "span") {
        const spanStyleName = xmlAttr(child, "text:style-name") ?? xmlAttr(child, "style-name")
        const spanStyle = spanStyleName ? styleMap.get(spanStyleName) : undefined
        const merged: OdpResolvedStyle = { ...currentStyle, ...spanStyle }
        visit(child, merged)
      } else {
        visit(child, currentStyle)
      }
    }
  }

  visit(node, baseStyle)
  if (runs.length === 0) runs.push({ text: "", style: mergeRunStyle(baseStyle, undefined) })
  return runs
}

function extractParagraphs(
  container: PptxXmlElement,
  styleMap: Map<string, OdpResolvedStyle>,
): PptxTextParagraph[] {
  const paragraphs: PptxTextParagraph[] = []
  for (const p of xmlFindAll(container, "p")) {
    const pStyleName = xmlAttr(p, "text:style-name") ?? xmlAttr(p, "style-name")
    const pStyle = pStyleName ? styleMap.get(pStyleName) : undefined
    const runs = extractInlineText(p, styleMap, pStyle)
    paragraphs.push({
      runs,
      ...(pStyle?.textAlign ? { align: pStyle.textAlign } : {}),
    })
  }
  return paragraphs
}

function readBox(el: PptxXmlElement): PptxBoxEmu {
  return {
    x: odfLengthToEmu(xmlAttr(el, "svg:x") ?? xmlAttr(el, "x")) ?? 0,
    y: odfLengthToEmu(xmlAttr(el, "svg:y") ?? xmlAttr(el, "y")) ?? 0,
    width: Math.max(0, odfLengthToEmu(xmlAttr(el, "svg:width") ?? xmlAttr(el, "width")) ?? 0),
    height: Math.max(0, odfLengthToEmu(xmlAttr(el, "svg:height") ?? xmlAttr(el, "height")) ?? 0),
  }
}

function mapCustomShapePreset(el: PptxXmlElement): PptxShapePreset {
  if (el.localName === "ellipse" || el.localName === "circle") return "ellipse"
  if (el.localName === "line" || el.localName === "connector") return "line"
  const geom = xmlFirstChild(el, "enhanced-geometry")
  const type = (xmlAttr(geom, "draw:type") ?? xmlAttr(geom, "type") ?? "").toLowerCase()
  if (type.includes("round-rect") || type.includes("roundrect")) return "roundRect"
  if (type.includes("ellipse") || type.includes("oval")) return "ellipse"
  if (type.includes("diamond")) return "diamond"
  if (type.includes("triangle")) return "triangle"
  if (type.includes("arrow")) return "rightArrow"
  return "rect"
}

function parseTableElement(
  tableEl: PptxXmlElement,
  box: PptxBoxEmu,
  name: string,
  shapeId: string,
  styleMap: Map<string, OdpResolvedStyle>,
): PptxTableElement {
  const colWidthsEmu: number[] = []
  for (const col of xmlChildElements(tableEl, "table-column")) {
    const repeat = Math.max(
      1,
      Math.min(
        MAX_TABLE_COLS - colWidthsEmu.length,
        Number.parseInt(xmlAttr(col, "table:number-columns-repeated") ?? "1", 10) || 1,
      ),
    )
    const widthStyleName = xmlAttr(col, "table:style-name")
    void widthStyleName
    for (let r = 0; r < repeat && colWidthsEmu.length < MAX_TABLE_COLS; r += 1) {
      colWidthsEmu.push(0)
    }
  }

  const rows: PptxTableCell[][] = []
  for (const rowEl of xmlChildElements(tableEl, "table-row")) {
    if (rows.length >= MAX_TABLE_ROWS) break
    const rowRepeat = Math.max(
      1,
      Math.min(
        MAX_TABLE_ROWS - rows.length,
        Number.parseInt(xmlAttr(rowEl, "table:number-rows-repeated") ?? "1", 10) || 1,
      ),
    )

    const cells: PptxTableCell[] = []
    for (const child of xmlChildElements(rowEl)) {
      if (cells.length >= MAX_TABLE_COLS) break
      if (child.localName === "covered-table-cell") {
        cells.push({ text: "", merged: true })
        continue
      }
      if (child.localName !== "table-cell") continue
      const colRepeat = Math.max(
        1,
        Math.min(
          MAX_TABLE_COLS - cells.length,
          Number.parseInt(xmlAttr(child, "table:number-columns-repeated") ?? "1", 10) || 1,
        ),
      )
      const colSpan = Number.parseInt(xmlAttr(child, "table:number-columns-spanned") ?? "1", 10) || 1
      const rowSpan = Number.parseInt(xmlAttr(child, "table:number-rows-spanned") ?? "1", 10) || 1
      const paras = extractParagraphs(child, styleMap)
      const text = paras.map((p) => p.runs.map((r) => r.text).join("")).join("\n")

      for (let r = 0; r < colRepeat && cells.length < MAX_TABLE_COLS; r += 1) {
        cells.push({
          text,
          ...(paras.length > 0 ? { paragraphs: paras } : {}),
          ...(colSpan > 1 && r === 0 ? { colSpan } : {}),
          ...(rowSpan > 1 && r === 0 ? { rowSpan } : {}),
        })
      }
    }

    for (let rr = 0; rr < rowRepeat && rows.length < MAX_TABLE_ROWS; rr += 1) {
      rows.push(cells.map((c) => ({ ...c })))
    }
  }

  const colCount = Math.max(1, colWidthsEmu.length, ...rows.map((r) => r.length))
  const rowCount = Math.max(1, rows.length)
  const evenColWidth = Math.max(1, Math.round(box.width / colCount))
  const evenRowHeight = Math.max(1, Math.round(box.height / rowCount))

  return {
    type: "table",
    id: createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name,
    box,
    style: {},
    rows,
    colWidthsEmu: Array.from({ length: colCount }, () => evenColWidth),
    rowHeightsEmu: Array.from({ length: rowCount }, () => evenRowHeight),
    headerRow: rows.length > 1,
    dirty: true,
  }
}

/**
 * Parse an ODF presentation ZIP archive (`.odp` / `.otp`) into an `EditablePptxDeck`
 * and a valid starter `.pptx` ZIP archive.
 */
export function parseOdpToDeck(
  input: ArrayBuffer | Uint8Array,
  options: OdpParseOptions = {},
): OdpParseResult {
  const rawBytes = toUint8Array(input)
  const sourceFormat: OdpSourceFormat = options.sourceFormat ?? "odp"
  const warnings: string[] = []
  const files = unzipSync(rawBytes)

  const contentBytes = files["content.xml"]
  if (!contentBytes) {
    throw new Error("ODF presentation archive is missing content.xml.")
  }

  const contentRoot = parseXml(strFromU8(contentBytes))
  if (!contentRoot) {
    throw new Error("Failed to parse ODF content.xml.")
  }
  const stylesRoot = files["styles.xml"] ? parseXml(strFromU8(files["styles.xml"])) : undefined
  const styleMap = extractStyleMap([stylesRoot, contentRoot])

  // Map style:page-layout name -> { widthEmu, heightEmu }.
  const pageLayouts = new Map<string, { widthEmu: number; heightEmu: number }>()
  if (stylesRoot) {
    for (const pl of xmlFindAll(stylesRoot, "page-layout")) {
      const name = xmlAttr(pl, "style:name") ?? xmlAttr(pl, "name")
      const props = xmlFirstChild(pl, "page-layout-properties")
      if (!name || !props) continue
      const w = odfLengthToEmu(xmlAttr(props, "fo:page-width") ?? xmlAttr(props, "page-width"))
      const h = odfLengthToEmu(xmlAttr(props, "fo:page-height") ?? xmlAttr(props, "page-height"))
      if (w && h && w > 0 && h > 0) {
        pageLayouts.set(name, { widthEmu: w, heightEmu: h })
      }
    }
  }

  // Map style:master-page name -> style:page-layout-name.
  const masterPageLayout = new Map<string, string>()
  if (stylesRoot) {
    for (const mp of xmlFindAll(stylesRoot, "master-page")) {
      const mpName = xmlAttr(mp, "style:name") ?? xmlAttr(mp, "name")
      const plName = xmlAttr(mp, "style:page-layout-name") ?? xmlAttr(mp, "page-layout-name")
      if (mpName && plName) masterPageLayout.set(mpName, plName)
    }
  }

  const body = xmlFindFirst(contentRoot, "body")
  const presentation = xmlFindFirst(body, "presentation")
  const drawPages = presentation ? xmlChildElements(presentation, "page") : []

  // Resolve slide dimensions from first draw:page's master-page layout, fallback to first layout / 720×405pt.
  let widthEmu = Math.round(720 * PPTX_EMU_PER_PT)
  let heightEmu = Math.round(405 * PPTX_EMU_PER_PT)
  const firstMasterName = drawPages[0]
    ? (xmlAttr(drawPages[0], "draw:master-page-name") ?? xmlAttr(drawPages[0], "master-page-name"))
    : undefined
  const firstLayoutName = firstMasterName ? masterPageLayout.get(firstMasterName) : undefined
  const resolvedLayout = (firstLayoutName ? pageLayouts.get(firstLayoutName) : undefined)
    ?? pageLayouts.values().next().value
  if (resolvedLayout) {
    widthEmu = resolvedLayout.widthEmu
    heightEmu = resolvedLayout.heightEmu
  }

  const deck: EditablePptxDeck = {
    id: createEditorId("deck"),
    title: options.title?.trim() || "Converted ODF Presentation",
    widthEmu,
    heightEmu,
    theme: createDefaultPptxTheme(),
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

  let mediaCounter = 0
  let totalImages = 0
  const mediaPathByHref = new Map<string, { mediaPath: string; mimeType: string; bytes: Uint8Array }>()

  const getOrExtractMedia = (href: string): { mediaPath: string; mimeType: string; bytes: Uint8Array } | undefined => {
    const normalized = normalizeZipPath(href)
    if (!normalized) {
      warnings.push(`Rejected unsafe ODF media path: ${href}`)
      return undefined
    }
    const cached = mediaPathByHref.get(normalized)
    if (cached) return cached
    const bytes = files[normalized]
    if (!bytes) {
      warnings.push(`Missing ODF media asset: ${normalized}`)
      return undefined
    }
    mediaCounter += 1
    const { mimeType, extension } = detectMimeFromPath(normalized, bytes)
    const mediaPath = `ppt/media/image${mediaCounter}.${extension}`
    deck.media.set(mediaPath, bytes)
    const record = { mediaPath, mimeType, bytes }
    mediaPathByHref.set(normalized, record)
    return record
  }

  const visitChildren = (
    container: PptxXmlElement,
    out: EditablePptxElement[],
    depth: number,
  ): void => {
    if (depth > MAX_GROUP_DEPTH) {
      warnings.push("ODF draw:g group nesting exceeded limit.")
      return
    }
    for (const child of xmlChildElements(container)) {
      const shapeId = String(out.length + 2)
      const name = xmlAttr(child, "draw:name") ?? xmlAttr(child, "name") ?? `${child.localName} ${out.length + 1}`
      const styleName = xmlAttr(child, "draw:style-name") ?? xmlAttr(child, "style-name")
      const resolvedStyle = styleName ? styleMap.get(styleName) : undefined

      if (child.localName === "frame") {
        const box = readBox(child)
        const textBox = xmlFirstChild(child, "text-box")
        const imageEl = xmlFirstChild(child, "image")
        const tableEl = xmlFirstChild(child, "table")

        if (imageEl) {
          const href = xmlAttr(imageEl, "xlink:href") ?? xmlAttr(imageEl, "href")
          const media = href ? getOrExtractMedia(href) : undefined
          if (media) {
            const img: PptxImageElement = {
              type: "image",
              id: createEditorId("el"),
              shapeId,
              source: "slide",
              groupPath: [],
              name,
              box,
              style: {},
              mediaPath: media.mediaPath,
              mimeType: media.mimeType,
              bytes: media.bytes,
              dirty: true,
            }
            out.push(img)
            totalImages += 1
            continue
          }
        }

        if (tableEl) {
          out.push(parseTableElement(tableEl, box, name, shapeId, styleMap))
          continue
        }

        if (textBox) {
          const paragraphs = extractParagraphs(textBox, styleMap)
          const tb: PptxTextboxElement = {
            type: "textbox",
            id: createEditorId("el"),
            shapeId,
            source: "slide",
            groupPath: [],
            name,
            box,
            style: {
              fill: resolvedStyle?.fill ?? { type: "none" },
              ...(resolvedStyle?.stroke ? { stroke: resolvedStyle.stroke } : {}),
              ...(resolvedStyle?.textAlign ? { textAlign: resolvedStyle.textAlign } : {}),
            },
            paragraphs: paragraphs.length > 0 ? paragraphs : [{ runs: [{ text: "" }] }],
            dirty: true,
          }
          out.push(tb)
          continue
        }
      } else if (
        child.localName === "custom-shape" ||
        child.localName === "rect" ||
        child.localName === "ellipse" ||
        child.localName === "circle" ||
        child.localName === "line" ||
        child.localName === "connector"
      ) {
        const box = readBox(child)
        const paragraphs = extractParagraphs(child, styleMap)
        const shape: PptxShapeElement = {
          type: "shape",
          id: createEditorId("el"),
          shapeId,
          source: "slide",
          groupPath: [],
          name,
          preset: mapCustomShapePreset(child),
          box,
          style: {
            ...(resolvedStyle?.fill ? { fill: resolvedStyle.fill } : {}),
            ...(resolvedStyle?.stroke ? { stroke: resolvedStyle.stroke } : {}),
            ...(resolvedStyle?.textAlign ? { textAlign: resolvedStyle.textAlign } : {}),
          },
          ...(paragraphs.length > 0 ? { paragraphs } : {}),
          dirty: true,
        }
        out.push(shape)
      } else if (child.localName === "g") {
        visitChildren(child, out, depth + 1)
      }
    }
  }

  for (let i = 0; i < drawPages.length; i += 1) {
    const page = drawPages[i]!
    const pageStyleName = xmlAttr(page, "draw:style-name") ?? xmlAttr(page, "style-name")
    const pageStyle = pageStyleName ? styleMap.get(pageStyleName) : undefined
    const elements: EditablePptxElement[] = []
    visitChildren(page, elements, 0)

    const slide: EditablePptxSlide = {
      id: createEditorId("slide"),
      sldId: 256 + i,
      relId: `rIdSlide${256 + i}`,
      partPath: `ppt/slides/slide${i + 1}.xml`,
      layoutPath: "ppt/slideLayouts/slideLayout1.xml",
      background: {
        fill: pageStyle?.fill?.type === "solid" && pageStyle.fill.color
          ? { type: "solid", color: normalizeHexColor(pageStyle.fill.color, "FFFFFF") }
          : { type: "solid", color: "FFFFFF" },
      },
      elements,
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
    warnings.push("No draw:page elements were found in ODF content.xml.")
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

export const parseOdp = parseOdpToDeck

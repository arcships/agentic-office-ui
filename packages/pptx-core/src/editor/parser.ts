/**
 * Pure-TypeScript parser for existing `.pptx` ZIP archives into `EditablePptxDeck`.
 *
 * Uses `fflate.unzipSync` (zero DOM, zero Node-fs dependencies). Preserves original
 * archive entry bytes, per-slide XML, `<p:timing>` animation trees, `<p:transition>`
 * blocks, and element-level raw XML fragments for byte-preserving export.
 */

import { strFromU8, unzipSync } from "fflate"
import {
  DEFAULT_PPTX_SLIDE_HEIGHT_EMU,
  DEFAULT_PPTX_SLIDE_WIDTH_EMU,
  normalizeHexColor,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxArchiveSnapshot,
  type PptxBodyInsetsEmu,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxChartElement,
  type PptxChartKind,
  type PptxChartSeries,
  type PptxElementStyle,
  type PptxFillStyle,
  type PptxGroupElement,
  type PptxImageElement,
  type PptxShapeElement,
  type PptxSlideBackground,
  type PptxSlideRelationship,
  type PptxStrokeStyle,
  type PptxTableCell,
  type PptxTableElement,
  type PptxTextboxElement,
  type PptxTextAlign,
  type PptxTextParagraph,
  type PptxTextRun,
  type PptxTextRunStyle,
  type PptxTheme,
  type PptxThemeColors,
  type PptxVerticalAlign,
} from "./model"
import { createDefaultPptxTheme, createEditorId } from "./factory"
import {
  parseXml,
  xmlAttr,
  xmlChildElements,
  xmlFindAll,
  xmlFindFirst,
  xmlFirstChild,
  xmlSliceRaw,
  xmlTextContent,
  type PptxXmlElement,
} from "./xml"

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

function normalizePartPath(path: string): string {
  return path.replace(/\\/gu, "/").replace(/^\/+/u, "")
}

export function relationshipsPathFor(partPath: string): string {
  const normalized = normalizePartPath(partPath)
  const slash = normalized.lastIndexOf("/")
  const dir = slash < 0 ? "" : normalized.slice(0, slash + 1)
  const file = slash < 0 ? normalized : normalized.slice(slash + 1)
  return `${dir}_rels/${file}.rels`
}

export function resolveRelativePartPath(ownerPath: string, target: string): string | undefined {
  const value = target.trim()
  if (!value || /^[a-z][a-z0-9+.-]*:/iu.test(value)) return undefined
  if (value.startsWith("/")) return normalizePartPath(value.slice(1).replace(/^\.\//u, ""))
  const segments = normalizePartPath(ownerPath).split("/").slice(0, -1)
  for (const seg of value.split("/")) {
    if (!seg || seg === ".") continue
    if (seg === "..") {
      if (segments.length === 0) return undefined
      segments.pop()
      continue
    }
    segments.push(seg)
  }
  return segments.length > 0 ? segments.join("/") : undefined
}

function parseIntAttr(node: PptxXmlElement | undefined, name: string): number | undefined {
  const raw = xmlAttr(node, name)
  if (raw === undefined || raw === "") return undefined
  const num = Number(raw)
  return Number.isFinite(num) ? num : undefined
}

function parseRels(xmlText: string | undefined): PptxSlideRelationship[] {
  if (!xmlText) return []
  const root = parseXml(xmlText)
  if (!root) return []
  const out: PptxSlideRelationship[] = []
  for (const rel of xmlChildElements(root, "Relationship")) {
    const id = xmlAttr(rel, "Id")
    const type = xmlAttr(rel, "Type")
    const target = xmlAttr(rel, "Target")
    if (!id || !type || !target) continue
    const targetMode = xmlAttr(rel, "TargetMode")
    out.push({
      id,
      type,
      target,
      ...(targetMode ? { targetMode } : {}),
    })
  }
  return out
}

function parseColorFromNode(node: PptxXmlElement | undefined, theme?: PptxTheme): { color: string; opacity?: number } | undefined {
  if (!node) return undefined
  const srgb = xmlFirstChild(node, "srgbClr")
  if (srgb) {
    const val = xmlAttr(srgb, "val")
    if (!val) return undefined
    const alphaNode = xmlFirstChild(srgb, "alpha")
    const alphaVal = parseIntAttr(alphaNode, "val")
    return {
      color: normalizeHexColor(val),
      ...(alphaVal !== undefined ? { opacity: Math.max(0, Math.min(1, alphaVal / 100_000)) } : {}),
    }
  }
  const scheme = xmlFirstChild(node, "schemeClr")
  if (scheme && theme) {
    const val = xmlAttr(scheme, "val")
    const mapped = mapSchemeColor(val, theme.colors)
    if (mapped) {
      const alphaNode = xmlFirstChild(scheme, "alpha")
      const alphaVal = parseIntAttr(alphaNode, "val")
      return {
        color: mapped,
        ...(alphaVal !== undefined ? { opacity: Math.max(0, Math.min(1, alphaVal / 100_000)) } : {}),
      }
    }
  }
  return undefined
}

function mapSchemeColor(token: string | undefined, colors: PptxThemeColors): string | undefined {
  switch (token) {
    case "dk1":
    case "tx1": return colors.dark1
    case "lt1":
    case "bg1": return colors.light1
    case "dk2":
    case "tx2": return colors.dark2
    case "lt2":
    case "bg2": return colors.light2
    case "accent1": return colors.accent1
    case "accent2": return colors.accent2
    case "accent3": return colors.accent3
    case "accent4": return colors.accent4
    case "accent5": return colors.accent5
    case "accent6": return colors.accent6
    case "hlink": return colors.hyperlink
    case "folHlink": return colors.followedHyperlink
    default: return undefined
  }
}

function parseFill(spPr: PptxXmlElement | undefined, theme?: PptxTheme): PptxFillStyle | undefined {
  if (!spPr) return undefined
  if (xmlFirstChild(spPr, "noFill")) return { type: "none" }
  const solid = xmlFirstChild(spPr, "solidFill")
  if (solid) {
    const parsed = parseColorFromNode(solid, theme)
    if (parsed) {
      return {
        type: "solid",
        color: parsed.color,
        ...(parsed.opacity !== undefined ? { opacity: parsed.opacity } : {}),
      }
    }
  }
  const grad = xmlFirstChild(spPr, "gradFill")
  if (grad) {
    const gsLst = xmlFirstChild(grad, "gsLst")
    const stops: Array<{ position: number; color: string; opacity?: number }> = []
    for (const gs of xmlChildElements(gsLst, "gs")) {
      const pos = (parseIntAttr(gs, "pos") ?? 0) / 100_000
      const parsed = parseColorFromNode(gs, theme)
      if (parsed) stops.push({ position: pos, color: parsed.color, ...(parsed.opacity !== undefined ? { opacity: parsed.opacity } : {}) })
    }
    const lin = xmlFirstChild(grad, "lin")
    const angle = lin ? (parseIntAttr(lin, "ang") ?? 0) / 60_000 : undefined
    return {
      type: "gradient",
      stops,
      ...(angle !== undefined ? { gradientAngle: angle } : {}),
    }
  }
  return undefined
}

function parseStroke(spPr: PptxXmlElement | undefined, theme?: PptxTheme): PptxStrokeStyle | undefined {
  const ln = xmlFirstChild(spPr, "ln")
  if (!ln) return undefined
  if (xmlFirstChild(ln, "noFill")) return undefined
  const widthEmu = parseIntAttr(ln, "w")
  const solid = xmlFirstChild(ln, "solidFill")
  const parsed = parseColorFromNode(solid, theme)
  if (!parsed) return undefined
  const prstDash = xmlAttr(xmlFirstChild(ln, "prstDash"), "val")
  const dash = prstDash === "dash" || prstDash === "dot" || prstDash === "dashDot" || prstDash === "lgDash"
    ? prstDash
    : "solid"
  return {
    color: parsed.color,
    ...(widthEmu !== undefined ? { widthEmu } : {}),
    ...(parsed.opacity !== undefined ? { opacity: parsed.opacity } : {}),
    ...(dash !== "solid" ? { dash } : {}),
  }
}

function parseBox(xfrm: PptxXmlElement | undefined): PptxBoxEmu {
  const off = xmlFirstChild(xfrm, "off")
  const ext = xmlFirstChild(xfrm, "ext")
  const rotRaw = parseIntAttr(xfrm, "rot")
  const flipH = xmlAttr(xfrm, "flipH") === "1" || xmlAttr(xfrm, "flipH") === "true"
  const flipV = xmlAttr(xfrm, "flipV") === "1" || xmlAttr(xfrm, "flipV") === "true"
  return {
    x: parseIntAttr(off, "x") ?? 0,
    y: parseIntAttr(off, "y") ?? 0,
    width: Math.max(0, parseIntAttr(ext, "cx") ?? 0),
    height: Math.max(0, parseIntAttr(ext, "cy") ?? 0),
    ...(rotRaw !== undefined ? { rotation: rotRaw / 60_000 } : {}),
    ...(flipH ? { flipH: true } : {}),
    ...(flipV ? { flipV: true } : {}),
  }
}

function parsePartialBox(xfrm: PptxXmlElement | undefined): Partial<PptxBoxEmu> | undefined {
  if (!xfrm) return undefined
  const off = xmlFirstChild(xfrm, "off")
  const ext = xmlFirstChild(xfrm, "ext")
  const x = parseIntAttr(off, "x")
  const y = parseIntAttr(off, "y")
  const cx = parseIntAttr(ext, "cx")
  const cy = parseIntAttr(ext, "cy")
  const rotRaw = parseIntAttr(xfrm, "rot")
  const flipHAttr = xmlAttr(xfrm, "flipH")
  const flipVAttr = xmlAttr(xfrm, "flipV")
  const out: Partial<PptxBoxEmu> = {}
  if (x !== undefined) out.x = x
  if (y !== undefined) out.y = y
  if (cx !== undefined) out.width = Math.max(0, cx)
  if (cy !== undefined) out.height = Math.max(0, cy)
  if (rotRaw !== undefined) out.rotation = rotRaw / 60_000
  if (flipHAttr === "1" || flipHAttr === "true") out.flipH = true
  if (flipVAttr === "1" || flipVAttr === "true") out.flipV = true
  return Object.keys(out).length > 0 ? out : undefined
}

function mergeBox(
  xfrm: PptxXmlElement | undefined,
  inherited?: Partial<PptxBoxEmu>,
): PptxBoxEmu {
  const local = parsePartialBox(xfrm)
  const rotation = local?.rotation ?? inherited?.rotation
  const flipH = local?.flipH ?? inherited?.flipH
  const flipV = local?.flipV ?? inherited?.flipV
  return {
    x: local?.x ?? inherited?.x ?? 0,
    y: local?.y ?? inherited?.y ?? 0,
    width: Math.max(0, local?.width ?? inherited?.width ?? 0),
    height: Math.max(0, local?.height ?? inherited?.height ?? 0),
    ...(rotation !== undefined ? { rotation } : {}),
    ...(flipH ? { flipH: true } : {}),
    ...(flipV ? { flipV: true } : {}),
  }
}

function resolveThemeFont(typeface: string | undefined, theme?: PptxTheme): string | undefined {
  if (!typeface) return undefined
  if (!theme) return typeface
  switch (typeface) {
    case "+mj-lt":
    case "+mj-ea":
    case "+mj-cs":
      return theme.majorFont
    case "+mn-lt":
    case "+mn-ea":
    case "+mn-cs":
      return theme.minorFont
    default:
      return typeface
  }
}

function parseAlign(val: string | undefined): PptxTextAlign | undefined {
  switch (val) {
    case "l": return "left"
    case "ctr": return "center"
    case "r": return "right"
    case "just":
    case "justLow":
    case "dist": return "justify"
    default: return undefined
  }
}

function parseVerticalAlign(val: string | undefined): PptxVerticalAlign | undefined {
  switch (val) {
    case "t": return "top"
    case "ctr": return "middle"
    case "b": return "bottom"
    default: return undefined
  }
}

function parseRunStyle(rPr: PptxXmlElement | undefined, theme?: PptxTheme): PptxTextRunStyle | undefined {
  if (!rPr) return undefined
  const style: PptxTextRunStyle = {}
  const sz = parseIntAttr(rPr, "sz")
  if (sz !== undefined) style.fontSize = sz / 100
  const b = xmlAttr(rPr, "b")
  if (b === "1" || b === "true") style.bold = true
  else if (b === "0" || b === "false") style.bold = false
  const i = xmlAttr(rPr, "i")
  if (i === "1" || i === "true") style.italic = true
  else if (i === "0" || i === "false") style.italic = false
  const u = xmlAttr(rPr, "u")
  if (u && u !== "none") style.underline = true
  const strike = xmlAttr(rPr, "strike")
  if (strike && strike !== "noStrike") style.strikethrough = true
  const spc = parseIntAttr(rPr, "spc")
  if (spc !== undefined) style.letterSpacing = spc / 100
  const solid = xmlFirstChild(rPr, "solidFill")
  const color = parseColorFromNode(solid, theme)
  if (color) style.color = color.color
  const latin = xmlFirstChild(rPr, "latin") ?? xmlFirstChild(rPr, "ea")
  const typeface = resolveThemeFont(xmlAttr(latin, "typeface"), theme)
  if (typeface) style.fontFamily = typeface
  return Object.keys(style).length > 0 ? style : undefined
}

interface ParsedParagraphDefaults {
  align?: PptxTextAlign
  lineSpacing?: number
  runStyle?: PptxTextRunStyle
}

/** Map of outline level (`0`..`8` for `lvl1pPr`..`lvl9pPr`, `-1` for `defPPr`) to defaults. */
type ParsedListStyle = Record<number, ParsedParagraphDefaults>

interface ParsedPlaceholderTemplate {
  type?: string
  idx?: string
  box?: Partial<PptxBoxEmu>
  fill?: PptxFillStyle
  stroke?: PptxStrokeStyle
  verticalAlign?: PptxVerticalAlign
  insets?: PptxBodyInsetsEmu
  lstStyle: ParsedListStyle
}

interface ParsedMasterPlaceholders {
  placeholders: ParsedPlaceholderTemplate[]
  txStyles: {
    titleStyle: ParsedListStyle
    bodyStyle: ParsedListStyle
    otherStyle: ParsedListStyle
  }
}

interface ParsedLayoutPlaceholders {
  masterPath?: string
  placeholders: ParsedPlaceholderTemplate[]
}

interface ResolvedPlaceholderInheritance {
  box?: Partial<PptxBoxEmu>
  fill?: PptxFillStyle
  stroke?: PptxStrokeStyle
  verticalAlign?: PptxVerticalAlign
  insets?: PptxBodyInsetsEmu
  lstStyles: Array<ParsedListStyle | undefined>
}

function parseParagraphDefaults(
  pPr: PptxXmlElement | undefined,
  theme?: PptxTheme,
): ParsedParagraphDefaults | undefined {
  if (!pPr) return undefined
  const align = parseAlign(xmlAttr(pPr, "algn"))
  const spcPct = parseIntAttr(xmlFirstChild(xmlFirstChild(pPr, "lnSpc"), "spcPct"), "val")
  const lineSpacing = spcPct !== undefined ? spcPct / 100_000 : undefined
  const runStyle = parseRunStyle(xmlFirstChild(pPr, "defRPr"), theme)
  if (!align && lineSpacing === undefined && !runStyle) return undefined
  return {
    ...(align ? { align } : {}),
    ...(lineSpacing !== undefined ? { lineSpacing } : {}),
    ...(runStyle ? { runStyle } : {}),
  }
}

function parseListStyle(
  container: PptxXmlElement | undefined,
  theme?: PptxTheme,
): ParsedListStyle {
  const out: ParsedListStyle = {}
  if (!container) return out
  const defPPr = parseParagraphDefaults(xmlFirstChild(container, "defPPr"), theme)
  if (defPPr) out[-1] = defPPr
  for (let lvl = 0; lvl < 9; lvl += 1) {
    const parsed = parseParagraphDefaults(xmlFirstChild(container, `lvl${lvl + 1}pPr`), theme)
    if (parsed) out[lvl] = parsed
  }
  return out
}

function resolveLevelDefaults(
  level: number,
  styles: ReadonlyArray<ParsedListStyle | undefined>,
): ParsedParagraphDefaults {
  const clamped = Math.max(0, Math.min(8, level))
  let align: PptxTextAlign | undefined
  let lineSpacing: number | undefined
  const mergedRunStyle: PptxTextRunStyle = {}
  // Collect candidates in highest-to-lowest priority order: level-specific first, then defPPr.
  const ordered: ParsedParagraphDefaults[] = []
  for (const s of styles) {
    if (s?.[clamped]) ordered.push(s[clamped]!)
  }
  for (const s of styles) {
    if (s?.[-1]) ordered.push(s[-1]!)
  }
  // Apply lowest-to-highest so higher-priority layers override lower ones.
  for (let i = ordered.length - 1; i >= 0; i -= 1) {
    const layer = ordered[i]!
    if (layer.align) align = layer.align
    if (layer.lineSpacing !== undefined) lineSpacing = layer.lineSpacing
    if (layer.runStyle) Object.assign(mergedRunStyle, layer.runStyle)
  }
  return {
    ...(align ? { align } : {}),
    ...(lineSpacing !== undefined ? { lineSpacing } : {}),
    ...(Object.keys(mergedRunStyle).length > 0 ? { runStyle: mergedRunStyle } : {}),
  }
}

function parseBodyProps(txBody: PptxXmlElement | undefined): {
  verticalAlign?: PptxVerticalAlign
  insets?: PptxBodyInsetsEmu
} {
  if (!txBody) return {}
  const bodyPr = xmlFirstChild(txBody, "bodyPr")
  const verticalAlign = parseVerticalAlign(xmlAttr(bodyPr, "anchor"))
  const lIns = parseIntAttr(bodyPr, "lIns")
  const tIns = parseIntAttr(bodyPr, "tIns")
  const rIns = parseIntAttr(bodyPr, "rIns")
  const bIns = parseIntAttr(bodyPr, "bIns")
  const insets = lIns !== undefined || tIns !== undefined || rIns !== undefined || bIns !== undefined
    ? {
      left: lIns ?? 91_440,
      top: tIns ?? 45_720,
      right: rIns ?? 91_440,
      bottom: bIns ?? 45_720,
    }
    : undefined
  return {
    ...(verticalAlign ? { verticalAlign } : {}),
    ...(insets ? { insets } : {}),
  }
}

function parsePlaceholderTemplates(
  root: PptxXmlElement | undefined,
  theme: PptxTheme,
): ParsedPlaceholderTemplate[] {
  const cSld = xmlFirstChild(root, "cSld")
  const spTree = xmlFirstChild(cSld, "spTree")
  if (!spTree) return []
  const templates: ParsedPlaceholderTemplate[] = []
  for (const child of xmlChildElements(spTree)) {
    if (child.localName !== "sp" && child.localName !== "cxnSp") continue
    const nvPrWrap = xmlFirstChild(child, child.localName === "cxnSp" ? "nvCxnSpPr" : "nvSpPr")
    const nvPr = xmlFirstChild(nvPrWrap, "nvPr")
    const ph = xmlFirstChild(nvPr, "ph")
    if (!ph) continue
    const type = xmlAttr(ph, "type")
    const idx = xmlAttr(ph, "idx")
    const spPr = xmlFirstChild(child, "spPr")
    const box = parsePartialBox(xmlFirstChild(spPr, "xfrm"))
    const fill = parseFill(spPr, theme)
    const stroke = parseStroke(spPr, theme)
    const txBody = xmlFirstChild(child, "txBody")
    const bodyProps = parseBodyProps(txBody)
    const lstStyle = parseListStyle(xmlFirstChild(txBody, "lstStyle"), theme)
    templates.push({
      ...(type !== undefined ? { type } : {}),
      ...(idx !== undefined ? { idx } : {}),
      ...(box ? { box } : {}),
      ...(fill ? { fill } : {}),
      ...(stroke ? { stroke } : {}),
      ...(bodyProps.verticalAlign ? { verticalAlign: bodyProps.verticalAlign } : {}),
      ...(bodyProps.insets ? { insets: bodyProps.insets } : {}),
      lstStyle,
    })
  }
  return templates
}

function parseMasterPlaceholders(xmlText: string | undefined, theme: PptxTheme): ParsedMasterPlaceholders | undefined {
  if (!xmlText) return undefined
  const root = parseXml(xmlText)
  if (!root) return undefined
  const txStylesNode = xmlFirstChild(root, "txStyles")
  return {
    placeholders: parsePlaceholderTemplates(root, theme),
    txStyles: {
      titleStyle: parseListStyle(xmlFirstChild(txStylesNode, "titleStyle"), theme),
      bodyStyle: parseListStyle(xmlFirstChild(txStylesNode, "bodyStyle"), theme),
      otherStyle: parseListStyle(xmlFirstChild(txStylesNode, "otherStyle"), theme),
    },
  }
}

function parseLayoutPlaceholders(
  xmlText: string | undefined,
  layoutPath: string,
  relsText: string | undefined,
  theme: PptxTheme,
): ParsedLayoutPlaceholders | undefined {
  if (!xmlText) return undefined
  const root = parseXml(xmlText)
  if (!root) return undefined
  let masterPath: string | undefined
  for (const rel of parseRels(relsText)) {
    if (rel.type.toLowerCase().endsWith("/slidemaster")) {
      masterPath = resolveRelativePartPath(layoutPath, rel.target)
      break
    }
  }
  return {
    ...(masterPath ? { masterPath } : {}),
    placeholders: parsePlaceholderTemplates(root, theme),
  }
}

function placeholderTypeCandidates(rawType: string | undefined): string[] {
  const t = (rawType ?? "").toLowerCase()
  if (!t) return ["body", "obj"]
  switch (t) {
    case "ctrtitle": return ["ctrtitle", "title"]
    case "title": return ["title", "ctrtitle"]
    case "subtitle": return ["subtitle", "body"]
    case "obj": return ["obj", "body"]
    case "body": return ["body", "obj"]
    default: return [t]
  }
}

function findPlaceholderTemplate(
  templates: readonly ParsedPlaceholderTemplate[],
  rawType: string | undefined,
  idx: string | undefined,
): ParsedPlaceholderTemplate | undefined {
  const candidates = placeholderTypeCandidates(rawType)
  if (idx !== undefined) {
    const byIdx = templates.filter((t) => t.idx === idx)
    if (byIdx.length > 0) {
      const typedMatch = byIdx.find((t) => {
        const tt = t.type?.toLowerCase()
        return tt !== undefined && candidates.includes(tt)
      })
      return typedMatch ?? byIdx[0]
    }
  }
  for (const cand of candidates) {
    const match = templates.find((t) => t.type?.toLowerCase() === cand)
    if (match) return match
    if (cand === "body") {
      const untyped = templates.find((t) => t.type === undefined)
      if (untyped) return untyped
    }
  }
  return undefined
}

function resolvePlaceholderInheritance(
  rawType: string | undefined,
  idx: string | undefined,
  layout: ParsedLayoutPlaceholders | undefined,
  master: ParsedMasterPlaceholders | undefined,
): ResolvedPlaceholderInheritance | undefined {
  const layoutTpl = layout ? findPlaceholderTemplate(layout.placeholders, rawType, idx) : undefined
  const masterTpl = master ? findPlaceholderTemplate(master.placeholders, rawType, idx) : undefined
  const normType = (rawType ?? layoutTpl?.type ?? masterTpl?.type ?? "body").toLowerCase()
  const txStyle = normType === "title" || normType === "ctrtitle"
    ? master?.txStyles.titleStyle
    : normType === "body" || normType === "subtitle" || normType === "obj"
      ? master?.txStyles.bodyStyle
      : master?.txStyles.otherStyle

  if (!layoutTpl && !masterTpl && !txStyle) return undefined

  let box: Partial<PptxBoxEmu> | undefined
  if (masterTpl?.box || layoutTpl?.box) {
    box = { ...masterTpl?.box, ...layoutTpl?.box }
  }
  const fill = layoutTpl?.fill ?? masterTpl?.fill
  const stroke = layoutTpl?.stroke ?? masterTpl?.stroke
  const verticalAlign = layoutTpl?.verticalAlign ?? masterTpl?.verticalAlign
  const insets = layoutTpl?.insets ?? masterTpl?.insets
  return {
    ...(box ? { box } : {}),
    ...(fill ? { fill } : {}),
    ...(stroke ? { stroke } : {}),
    ...(verticalAlign ? { verticalAlign } : {}),
    ...(insets ? { insets } : {}),
    lstStyles: [layoutTpl?.lstStyle, masterTpl?.lstStyle, txStyle],
  }
}

function parseTextBody(txBody: PptxXmlElement | undefined, theme?: PptxTheme): {
  paragraphs: PptxTextParagraph[]
  verticalAlign?: PptxVerticalAlign
  insets?: PptxBodyInsetsEmu
} {
  if (!txBody) return { paragraphs: [] }
  const { verticalAlign, insets } = parseBodyProps(txBody)

  const paragraphs: PptxTextParagraph[] = []
  for (const pNode of xmlChildElements(txBody, "p")) {
    const pPr = xmlFirstChild(pNode, "pPr")
    const align = parseAlign(xmlAttr(pPr, "algn"))
    const level = parseIntAttr(pPr, "lvl")
    const lnSpc = xmlFirstChild(pPr, "lnSpc")
    const spcPct = parseIntAttr(xmlFirstChild(lnSpc, "spcPct"), "val")
    const lineSpacing = spcPct !== undefined ? spcPct / 100_000 : undefined
    const spcBefPts = parseIntAttr(xmlFirstChild(xmlFirstChild(pPr, "spcBef"), "spcPts"), "val")
    const spcAftPts = parseIntAttr(xmlFirstChild(xmlFirstChild(pPr, "spcAft"), "spcPts"), "val")
    const buChar = xmlAttr(xmlFirstChild(pPr, "buChar"), "char")
    const buAutoNum = xmlFirstChild(pPr, "buAutoNum")
    const buNone = xmlFirstChild(pPr, "buNone")
    const bullet = buNone ? false : buChar ?? (buAutoNum ? true : undefined)

    const runs: PptxTextRun[] = []
    for (const child of pNode.children) {
      if (child.kind !== "element") continue
      if (child.localName === "r" || child.localName === "fld") {
        const tNode = xmlFirstChild(child, "t")
        const rPr = xmlFirstChild(child, "rPr")
        const style = parseRunStyle(rPr, theme)
        runs.push({
          text: xmlTextContent(tNode),
          ...(style ? { style } : {}),
        })
      } else if (child.localName === "br") {
        runs.push({ text: "\n" })
      }
    }

    if (runs.length === 0) {
      const endStyle = parseRunStyle(xmlFirstChild(pNode, "endParaRPr"), theme)
      runs.push({ text: "", ...(endStyle ? { style: endStyle } : {}) })
    }

    paragraphs.push({
      runs,
      ...(align ? { align } : {}),
      ...(level !== undefined ? { level } : {}),
      ...(lineSpacing !== undefined ? { lineSpacing } : {}),
      ...(spcBefPts !== undefined ? { spaceBefore: spcBefPts / 100 } : {}),
      ...(spcAftPts !== undefined ? { spaceAfter: spcAftPts / 100 } : {}),
      ...(bullet !== undefined ? { bullet } : {}),
    })
  }
  return {
    paragraphs,
    ...(verticalAlign ? { verticalAlign } : {}),
    ...(insets ? { insets } : {}),
  }
}

function parseCreationId(cNvPr: PptxXmlElement | undefined): string | undefined {
  if (!cNvPr) return undefined
  const creation = xmlFindFirst(cNvPr, "creationId")
  const id = xmlAttr(creation, "id")
  return id?.trim() || undefined
}

function parseThemeXml(xmlText: string | undefined): PptxTheme {
  const defaults = createDefaultPptxTheme()
  if (!xmlText) return defaults
  const root = parseXml(xmlText)
  if (!root) return defaults
  const name = xmlAttr(root, "name") ?? defaults.name
  const clrScheme = xmlFindFirst(root, "clrScheme")
  const colors: PptxThemeColors = { ...defaults.colors }
  if (clrScheme) {
    const readThemeHex = (tag: string, fallback: string): string => {
      const el = xmlFirstChild(clrScheme, tag)
      const srgb = xmlFirstChild(el, "srgbClr")
      const srgbVal = xmlAttr(srgb, "val")
      if (srgbVal) return normalizeHexColor(srgbVal, fallback)
      const sys = xmlFirstChild(el, "sysClr")
      const lastClr = xmlAttr(sys, "lastClr")
      if (lastClr) return normalizeHexColor(lastClr, fallback)
      return fallback
    }
    colors.dark1 = readThemeHex("dk1", colors.dark1)
    colors.light1 = readThemeHex("lt1", colors.light1)
    colors.dark2 = readThemeHex("dk2", colors.dark2)
    colors.light2 = readThemeHex("lt2", colors.light2)
    colors.accent1 = readThemeHex("accent1", colors.accent1)
    colors.accent2 = readThemeHex("accent2", colors.accent2)
    colors.accent3 = readThemeHex("accent3", colors.accent3)
    colors.accent4 = readThemeHex("accent4", colors.accent4)
    colors.accent5 = readThemeHex("accent5", colors.accent5)
    colors.accent6 = readThemeHex("accent6", colors.accent6)
    colors.hyperlink = readThemeHex("hlink", colors.hyperlink)
    colors.followedHyperlink = readThemeHex("folHlink", colors.followedHyperlink)
  }
  const fontScheme = xmlFindFirst(root, "fontScheme")
  const majorFont = xmlAttr(xmlFirstChild(xmlFirstChild(fontScheme, "majorFont"), "latin"), "typeface") ?? defaults.majorFont
  const minorFont = xmlAttr(xmlFirstChild(xmlFirstChild(fontScheme, "minorFont"), "latin"), "typeface") ?? defaults.minorFont
  return { name, colors, majorFont, minorFont }
}

function parseChartXml(xmlText: string): PptxChartData {
  const root = parseXml(xmlText)
  if (!root) {
    return { kind: "column", categories: [], series: [] }
  }
  const plotArea = xmlFindFirst(root, "plotArea")
  let kind: PptxChartKind = "column"
  let chartNode: PptxXmlElement | undefined

  if (plotArea) {
    for (const child of xmlChildElements(plotArea)) {
      if (child.localName === "barChart") {
        chartNode = child
        const dir = xmlAttr(xmlFirstChild(child, "barDir"), "val")
        kind = dir === "bar" ? "bar" : "column"
        break
      }
      if (child.localName === "lineChart") {
        chartNode = child
        kind = "line"
        break
      }
      if (child.localName === "pieChart") {
        chartNode = child
        kind = "pie"
        break
      }
      if (child.localName === "doughnutChart") {
        chartNode = child
        kind = "doughnut"
        break
      }
      if (child.localName === "areaChart") {
        chartNode = child
        kind = "area"
        break
      }
      if (child.localName === "scatterChart") {
        chartNode = child
        kind = "scatter"
        break
      }
    }
  }

  const titleNode = xmlFindFirst(root, "title")
  const titleText = titleNode
    ? xmlFindAll(titleNode, "t").map((t) => xmlTextContent(t)).join("").trim()
    : ""

  const categories: string[] = []
  const series: PptxChartSeries[] = []

  const extractStringCache = (container: PptxXmlElement | undefined): string[] => {
    if (!container) return []
    const pts = xmlFindAll(container, "pt")
    const out: string[] = []
    for (const pt of pts) {
      const idx = parseIntAttr(pt, "idx")
      const val = xmlTextContent(xmlFirstChild(pt, "v"))
      if (idx !== undefined && idx >= 0) out[idx] = val
      else out.push(val)
    }
    return out.map((v) => v ?? "")
  }

  const extractNumCache = (container: PptxXmlElement | undefined): number[] => {
    if (!container) return []
    const pts = xmlFindAll(container, "pt")
    const out: number[] = []
    for (const pt of pts) {
      const idx = parseIntAttr(pt, "idx")
      const raw = xmlTextContent(xmlFirstChild(pt, "v"))
      const num = Number(raw)
      const val = Number.isFinite(num) ? num : 0
      if (idx !== undefined && idx >= 0) out[idx] = val
      else out.push(val)
    }
    return out.map((v) => v ?? 0)
  }

  for (const ser of xmlChildElements(chartNode, "ser")) {
    const tx = xmlFirstChild(ser, "tx")
    const txV = xmlFindFirst(tx, "v")
    const name = txV ? xmlTextContent(txV) : `Series ${series.length + 1}`

    if (categories.length === 0) {
      const cat = xmlFirstChild(ser, "cat") ?? xmlFirstChild(ser, "xVal")
      const strCache = xmlFindFirst(cat, "strCache") ?? xmlFindFirst(cat, "strLit")
      const numCatCache = !strCache ? (xmlFindFirst(cat, "numCache") ?? xmlFindFirst(cat, "numLit")) : undefined
      const cats = strCache ? extractStringCache(strCache) : numCatCache ? extractNumCache(numCatCache).map(String) : []
      if (cats.length > 0) categories.push(...cats)
    }

    const valNode = xmlFirstChild(ser, "val") ?? xmlFirstChild(ser, "yVal")
    const numCache = xmlFindFirst(valNode, "numCache") ?? xmlFindFirst(valNode, "numLit")
    const values = extractNumCache(numCache)

    const spPr = xmlFirstChild(ser, "spPr")
    const color = parseColorFromNode(xmlFirstChild(spPr, "solidFill"))?.color

    series.push({
      name,
      values,
      ...(color ? { color } : {}),
    })
  }

  const showLegend = Boolean(xmlFindFirst(root, "legend"))
  return {
    kind,
    ...(titleText ? { title: titleText } : {}),
    categories,
    series,
    showLegend,
  }
}

function parseNotesText(xmlText: string | undefined): string | undefined {
  if (!xmlText) return undefined
  const root = parseXml(xmlText)
  if (!root) return undefined
  const nonContent = new Set(["sldimg", "sldnum", "hdr", "ftr", "dt"])
  const lines: string[] = []
  for (const sp of xmlFindAll(root, "sp")) {
    const ph = xmlFindFirst(sp, "ph")
    const phType = (xmlAttr(ph, "type") ?? "body").toLowerCase()
    if (nonContent.has(phType)) continue
    const txBody = xmlFirstChild(sp, "txBody")
    if (!txBody) continue
    for (const p of xmlChildElements(txBody, "p")) {
      const text = xmlFindAll(p, "t").map((t) => xmlTextContent(t)).join("").trim()
      if (text) lines.push(text)
    }
  }
  return lines.length > 0 ? lines.join("\n") : undefined
}

function guessMimeType(path: string): string {
  const lower = path.toLowerCase()
  if (lower.endsWith(".png")) return "image/png"
  if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) return "image/jpeg"
  if (lower.endsWith(".gif")) return "image/gif"
  if (lower.endsWith(".svg")) return "image/svg+xml"
  if (lower.endsWith(".webp")) return "image/webp"
  if (lower.endsWith(".bmp")) return "image/bmp"
  return "application/octet-stream"
}

function parseElement(
  node: PptxXmlElement,
  slideXml: string,
  slidePath: string,
  relsById: ReadonlyMap<string, PptxSlideRelationship>,
  archiveEntries: ReadonlyMap<string, Uint8Array>,
  theme: PptxTheme,
  groupPath: string[],
  usedElementIds: Set<string>,
  layoutPlaceholders?: ParsedLayoutPlaceholders,
  masterPlaceholders?: ParsedMasterPlaceholders,
): EditablePptxElement | undefined {
  const makeDurableId = (shapeId: string): string => {
    const base = `${slidePath}:${groupPath.length > 0 ? `${groupPath.join("/")}/` : ""}s${shapeId}`
    if (!usedElementIds.has(base)) {
      usedElementIds.add(base)
      return base
    }
    const unique = createEditorId("el")
    usedElementIds.add(unique)
    return unique
  }

  const rawXml = xmlSliceRaw(slideXml, node)

  if (node.localName === "sp" || node.localName === "cxnSp") {
    const nvPrWrap = xmlFirstChild(node, node.localName === "cxnSp" ? "nvCxnSpPr" : "nvSpPr")
    const cNvPr = xmlFirstChild(nvPrWrap, "cNvPr")
    const cNvSpPr = xmlFirstChild(nvPrWrap, "cNvSpPr")
    const nvPr = xmlFirstChild(nvPrWrap, "nvPr")
    const shapeId = xmlAttr(cNvPr, "id") ?? String(usedElementIds.size + 1)
    const name = xmlAttr(cNvPr, "name") ?? `Shape ${shapeId}`
    const creationId = parseCreationId(cNvPr)
    const ph = xmlFirstChild(nvPr, "ph")
    const rawPlaceholderType = xmlAttr(ph, "type")
    const placeholderIdx = xmlAttr(ph, "idx")
    const placeholderType = rawPlaceholderType ?? (ph ? "body" : undefined)
    const isTxBox = xmlAttr(cNvSpPr, "txBox") === "1" || xmlAttr(cNvSpPr, "txBox") === "true"

    const inherited = ph
      ? resolvePlaceholderInheritance(rawPlaceholderType, placeholderIdx, layoutPlaceholders, masterPlaceholders)
      : undefined

    const spPr = xmlFirstChild(node, "spPr")
    const xfrm = xmlFirstChild(spPr, "xfrm")
    const box = inherited ? mergeBox(xfrm, inherited.box) : parseBox(xfrm)
    const prstGeom = xmlFirstChild(spPr, "prstGeom")
    const preset = node.localName === "cxnSp"
      ? "connector"
      : xmlAttr(prstGeom, "prst") ?? "rect"

    const txBody = xmlFirstChild(node, "txBody")
    const parsedText = parseTextBody(txBody, theme)
    const fill = parseFill(spPr, theme) ?? inherited?.fill
    const stroke = parseStroke(spPr, theme) ?? inherited?.stroke
    const verticalAlign = parsedText.verticalAlign ?? inherited?.verticalAlign
    const insets = parsedText.insets ?? inherited?.insets

    let inheritedTextStyle: PptxTextRunStyle | undefined
    if (inherited && txBody) {
      const slideLstStyle = parseListStyle(xmlFirstChild(txBody, "lstStyle"), theme)
      const styleChain: ReadonlyArray<ParsedListStyle | undefined> = [slideLstStyle, ...inherited.lstStyles]
      for (let pIdx = 0; pIdx < parsedText.paragraphs.length; pIdx += 1) {
        const para = parsedText.paragraphs[pIdx]!
        const defaults = resolveLevelDefaults(para.level ?? 0, styleChain)
        if (!para.align && defaults.align) {
          para.align = defaults.align
        }
        if (para.lineSpacing === undefined && defaults.lineSpacing !== undefined) {
          para.lineSpacing = defaults.lineSpacing
        }
        if (defaults.runStyle) {
          if (pIdx === 0) inheritedTextStyle = defaults.runStyle
          for (const run of para.runs) {
            run.style = { ...defaults.runStyle, ...run.style }
          }
        }
      }
    }

    const firstAlign = parsedText.paragraphs[0]?.align
    const style: PptxElementStyle = {
      ...(fill ? { fill } : {}),
      ...(stroke ? { stroke } : {}),
      ...(firstAlign ? { textAlign: firstAlign } : {}),
      ...(verticalAlign ? { verticalAlign } : {}),
      ...(inheritedTextStyle ? { text: inheritedTextStyle } : {}),
      ...(insets ? { insets } : {}),
    }

    const role = placeholderType === "title" || placeholderType === "ctrTitle"
      ? "title"
      : placeholderType === "subTitle"
        ? "subtitle"
        : placeholderType === "ftr"
          ? "footer"
          : undefined

    const base = {
      id: makeDurableId(shapeId),
      shapeId,
      source: "slide" as const,
      groupPath: [...groupPath],
      ...(creationId ? { creationId } : {}),
      name,
      ...(role ? { role } : {}),
      ...(placeholderType ? { placeholderType } : {}),
      ...(placeholderIdx !== undefined ? { placeholderIdx } : {}),
      box,
      style,
      rawXml,
      dirty: false,
    }

    if (isTxBox) {
      const tb: PptxTextboxElement = {
        ...base,
        type: "textbox",
        paragraphs: parsedText.paragraphs,
      }
      return tb
    }

    const sh: PptxShapeElement = {
      ...base,
      type: "shape",
      preset,
      ...(txBody ? { paragraphs: parsedText.paragraphs } : {}),
    }
    return sh
  }

  if (node.localName === "pic") {
    const nvPicPr = xmlFirstChild(node, "nvPicPr")
    const cNvPr = xmlFirstChild(nvPicPr, "cNvPr")
    const shapeId = xmlAttr(cNvPr, "id") ?? String(usedElementIds.size + 1)
    const name = xmlAttr(cNvPr, "name") ?? `Picture ${shapeId}`
    const creationId = parseCreationId(cNvPr)
    const altText = xmlAttr(cNvPr, "descr")
    const spPr = xmlFirstChild(node, "spPr")
    const box = parseBox(xmlFirstChild(spPr, "xfrm"))
    const blipFill = xmlFirstChild(node, "blipFill")
    const blip = xmlFirstChild(blipFill, "blip")
    const relId = xmlAttr(blip, "embed") ?? xmlAttr(blip, "r:embed")
    const rel = relId ? relsById.get(relId) : undefined
    const mediaPath = rel && rel.targetMode !== "External"
      ? resolveRelativePartPath(slidePath, rel.target)
      : undefined
    const bytes = mediaPath ? archiveEntries.get(mediaPath) : undefined

    const img: PptxImageElement = {
      type: "image",
      id: makeDurableId(shapeId),
      shapeId,
      source: "slide",
      groupPath: [...groupPath],
      ...(creationId ? { creationId } : {}),
      name,
      ...(altText ? { altText } : {}),
      box,
      style: {},
      ...(relId ? { relId } : {}),
      ...(mediaPath ? { mediaPath, mimeType: guessMimeType(mediaPath) } : {}),
      ...(bytes ? { bytes } : {}),
      rawXml,
      dirty: false,
    }
    return img
  }

  if (node.localName === "graphicFrame") {
    const nvGraphicFramePr = xmlFirstChild(node, "nvGraphicFramePr")
    const cNvPr = xmlFirstChild(nvGraphicFramePr, "cNvPr")
    const shapeId = xmlAttr(cNvPr, "id") ?? String(usedElementIds.size + 1)
    const name = xmlAttr(cNvPr, "name") ?? `Graphic ${shapeId}`
    const creationId = parseCreationId(cNvPr)
    const box = parseBox(xmlFirstChild(node, "xfrm"))
    const graphicData = xmlFindFirst(node, "graphicData")
    const uri = xmlAttr(graphicData, "uri") ?? ""

    // Table
    const tbl = xmlFirstChild(graphicData, "tbl")
    if (tbl || uri.includes("/table")) {
      const tblPr = xmlFirstChild(tbl, "tblPr")
      const tblGrid = xmlFirstChild(tbl, "tblGrid")
      const colWidthsEmu = xmlChildElements(tblGrid, "gridCol").map((col) => parseIntAttr(col, "w") ?? 0)
      const rowHeightsEmu: number[] = []
      const rows: PptxTableCell[][] = []
      for (const tr of xmlChildElements(tbl, "tr")) {
        rowHeightsEmu.push(parseIntAttr(tr, "h") ?? 0)
        const cells: PptxTableCell[] = []
        for (const tc of xmlChildElements(tr, "tc")) {
          const txBody = xmlFirstChild(tc, "txBody")
          const parsed = parseTextBody(txBody, theme)
          const text = parsed.paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n")
          const gridSpan = parseIntAttr(tc, "gridSpan")
          const rowSpan = parseIntAttr(tc, "rowSpan")
          const hMerge = xmlAttr(tc, "hMerge") === "1" || xmlAttr(tc, "hMerge") === "true"
          const vMerge = xmlAttr(tc, "vMerge") === "1" || xmlAttr(tc, "vMerge") === "true"
          const tcPr = xmlFirstChild(tc, "tcPr")
          const fill = parseFill(tcPr, theme)
          cells.push({
            text,
            paragraphs: parsed.paragraphs,
            ...(gridSpan && gridSpan > 1 ? { colSpan: gridSpan } : {}),
            ...(rowSpan && rowSpan > 1 ? { rowSpan } : {}),
            ...(hMerge || vMerge ? { merged: true } : {}),
            ...(fill ? { fill } : {}),
          })
        }
        rows.push(cells)
      }
      const tableEl: PptxTableElement = {
        type: "table",
        id: makeDurableId(shapeId),
        shapeId,
        source: "slide",
        groupPath: [...groupPath],
        ...(creationId ? { creationId } : {}),
        name,
        box,
        style: {},
        rows,
        colWidthsEmu,
        rowHeightsEmu,
        headerRow: xmlAttr(tblPr, "firstRow") === "1",
        bandedRows: xmlAttr(tblPr, "bandRow") === "1",
        rawXml,
        dirty: false,
      }
      return tableEl
    }

    // Chart
    const chartRef = xmlFirstChild(graphicData, "chart")
    if (chartRef || uri.includes("/chart")) {
      const relId = xmlAttr(chartRef, "id") ?? xmlAttr(chartRef, "r:id")
      const rel = relId ? relsById.get(relId) : undefined
      const chartPath = rel ? resolveRelativePartPath(slidePath, rel.target) : undefined
      const chartBytes = chartPath ? archiveEntries.get(chartPath) : undefined
      const rawChartXml = chartBytes ? strFromU8(chartBytes) : undefined
      const data = rawChartXml
        ? parseChartXml(rawChartXml)
        : { kind: "column" as const, categories: [], series: [] }
      const chartEl: PptxChartElement = {
        type: "chart",
        id: makeDurableId(shapeId),
        shapeId,
        source: "slide",
        groupPath: [...groupPath],
        ...(creationId ? { creationId } : {}),
        name,
        box,
        style: {},
        ...(chartPath ? { chartPath } : {}),
        ...(relId ? { relId } : {}),
        data,
        ...(rawChartXml ? { rawChartXml } : {}),
        rawXml,
        dirty: false,
      }
      return chartEl
    }
  }

  if (node.localName === "grpSp") {
    const nvGrpSpPr = xmlFirstChild(node, "nvGrpSpPr")
    const cNvPr = xmlFirstChild(nvGrpSpPr, "cNvPr")
    const shapeId = xmlAttr(cNvPr, "id") ?? String(usedElementIds.size + 1)
    const name = xmlAttr(cNvPr, "name") ?? `Group ${shapeId}`
    const creationId = parseCreationId(cNvPr)
    const grpSpPr = xmlFirstChild(node, "grpSpPr")
    const xfrm = xmlFirstChild(grpSpPr, "xfrm")
    const box = parseBox(xfrm)
    const chOff = xmlFirstChild(xfrm, "chOff")
    const chExt = xmlFirstChild(xfrm, "chExt")
    const childBox = chOff || chExt
      ? {
        x: parseIntAttr(chOff, "x") ?? box.x,
        y: parseIntAttr(chOff, "y") ?? box.y,
        width: parseIntAttr(chExt, "cx") ?? box.width,
        height: parseIntAttr(chExt, "cy") ?? box.height,
      }
      : undefined
    const nextGroupPath = [...groupPath, shapeId]
    const children: EditablePptxElement[] = []
    for (const child of xmlChildElements(node)) {
      if (child.localName === "sp" || child.localName === "cxnSp" || child.localName === "pic" || child.localName === "graphicFrame" || child.localName === "grpSp") {
        const parsedChild = parseElement(
          child,
          slideXml,
          slidePath,
          relsById,
          archiveEntries,
          theme,
          nextGroupPath,
          usedElementIds,
          layoutPlaceholders,
          masterPlaceholders,
        )
        if (parsedChild) children.push(parsedChild)
      }
    }
    const groupEl: PptxGroupElement = {
      type: "group",
      id: makeDurableId(shapeId),
      shapeId,
      source: "slide",
      groupPath: [...groupPath],
      ...(creationId ? { creationId } : {}),
      name,
      box,
      ...(childBox ? { childBox } : {}),
      style: {},
      children,
      rawXml,
      dirty: false,
    }
    return groupEl
  }

  return undefined
}

function parseSlideBackground(bg: PptxXmlElement | undefined, theme: PptxTheme): PptxSlideBackground | undefined {
  if (!bg) return undefined
  const bgPr = xmlFirstChild(bg, "bgPr")
  if (!bgPr) return undefined
  const fill = parseFill(bgPr, theme)
  if (!fill) return undefined
  return { fill }
}

/**
 * Parse an existing `.pptx` ZIP archive into an editable `EditablePptxDeck`.
 * Raw archive bytes and slide XML are retained for byte-preserving export.
 */
export function parseEditablePptxDeck(bytes: ArrayBuffer | Uint8Array): EditablePptxDeck {
  const rawBytes = toUint8Array(bytes)
  const unzipped = unzipSync(rawBytes)
  const entries = new Map<string, Uint8Array>()
  const entryOrder: string[] = []
  for (const [name, data] of Object.entries(unzipped)) {
    const normalized = normalizePartPath(name)
    entries.set(normalized, data)
    entryOrder.push(normalized)
  }

  const readText = (path: string): string | undefined => {
    const data = entries.get(path)
    return data ? strFromU8(data) : undefined
  }

  const presentationXml = readText("ppt/presentation.xml")
  if (!presentationXml) {
    throw new Error("Invalid PPTX archive: missing ppt/presentation.xml")
  }
  const presentationRoot = parseXml(presentationXml)
  if (!presentationRoot) {
    throw new Error("Invalid PPTX archive: unable to parse ppt/presentation.xml")
  }

  const presentationRelsXml = readText("ppt/_rels/presentation.xml.rels")
  const presentationRels = parseRels(presentationRelsXml)
  const presRelsById = new Map(presentationRels.map((r) => [r.id, r]))

  const sldSz = xmlFirstChild(presentationRoot, "sldSz")
  const widthEmu = parseIntAttr(sldSz, "cx") ?? DEFAULT_PPTX_SLIDE_WIDTH_EMU
  const heightEmu = parseIntAttr(sldSz, "cy") ?? DEFAULT_PPTX_SLIDE_HEIGHT_EMU

  const slideMasterPaths = entryOrder.filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/u.test(p))
  const slideLayoutPaths = entryOrder.filter((p) => /^ppt\/slideLayouts\/slideLayout\d+\.xml$/u.test(p))
  const themePaths = entryOrder.filter((p) => /^ppt\/theme\/theme\d+\.xml$/u.test(p))

  const theme = parseThemeXml(themePaths[0] ? readText(themePaths[0]) : undefined)

  // Cache parsed slideLayout and slideMaster placeholder templates for inheritance.
  const layoutCache = new Map<string, ParsedLayoutPlaceholders | undefined>()
  const masterCache = new Map<string, ParsedMasterPlaceholders | undefined>()
  const getLayoutPlaceholders = (layoutPath: string | undefined): ParsedLayoutPlaceholders | undefined => {
    if (!layoutPath) return undefined
    if (layoutCache.has(layoutPath)) return layoutCache.get(layoutPath)
    const parsed = parseLayoutPlaceholders(
      readText(layoutPath),
      layoutPath,
      readText(relationshipsPathFor(layoutPath)),
      theme,
    )
    layoutCache.set(layoutPath, parsed)
    return parsed
  }
  const getMasterPlaceholders = (masterPath: string | undefined): ParsedMasterPlaceholders | undefined => {
    if (!masterPath) return undefined
    if (masterCache.has(masterPath)) return masterCache.get(masterPath)
    const parsed = parseMasterPlaceholders(readText(masterPath), theme)
    masterCache.set(masterPath, parsed)
    return parsed
  }

  // Title from docProps/core.xml if present
  let title = "Presentation"
  const coreXml = readText("docProps/core.xml")
  if (coreXml) {
    const coreRoot = parseXml(coreXml)
    const titleNode = xmlFindFirst(coreRoot, "title")
    const parsedTitle = xmlTextContent(titleNode).trim()
    if (parsedTitle) title = parsedTitle
  }

  // Embedded media map
  const media = new Map<string, Uint8Array>()
  for (const path of entryOrder) {
    if (path.startsWith("ppt/media/")) {
      const data = entries.get(path)
      if (data) media.set(path, data)
    }
  }

  // Parse slides in presentation order
  const sldIdLst = xmlFirstChild(presentationRoot, "sldIdLst")
  const slides: EditablePptxSlide[] = []
  const usedElementIds = new Set<string>()
  const originalSlideIds: string[] = []

  const sldIdNodes = sldIdLst ? xmlChildElements(sldIdLst, "sldId") : []
  for (let i = 0; i < sldIdNodes.length; i += 1) {
    const sldIdNode = sldIdNodes[i]!
    const sldId = parseIntAttr(sldIdNode, "id") ?? (256 + i)
    const relId = xmlAttr(sldIdNode, "r:id") ?? xmlAttr(sldIdNode, "id") ?? `rId${i + 1}`
    // Note: `p:sldId` has both `id="256"` and `r:id="rId2"`; prefer explicit `r:id`.
    const explicitRelId = sldIdNode.attributes["r:id"] ?? sldIdNode.attributeList.find((a) => a.prefix === "r" && a.localName === "id")?.value
    const resolvedRelId = explicitRelId ?? relId
    const rel = presRelsById.get(resolvedRelId)
    const partPath = rel
      ? resolveRelativePartPath("ppt/presentation.xml", rel.target) ?? `ppt/slides/slide${i + 1}.xml`
      : `ppt/slides/slide${i + 1}.xml`

    const originalBytes = entries.get(partPath)
    const originalXml = originalBytes ? strFromU8(originalBytes) : undefined
    const slideRoot = originalXml ? parseXml(originalXml) : undefined

    const slideRelsText = readText(relationshipsPathFor(partPath))
    const relationships = parseRels(slideRelsText)
    const relsById = new Map(relationships.map((r) => [r.id, r]))

    let layoutPath: string | undefined
    let notesPath: string | undefined
    for (const sr of relationships) {
      if (sr.type.toLowerCase().endsWith("/slidelayout")) {
        layoutPath = resolveRelativePartPath(partPath, sr.target)
      } else if (sr.type.toLowerCase().endsWith("/notesslide")) {
        notesPath = resolveRelativePartPath(partPath, sr.target)
      }
    }

    const layoutPlaceholders = getLayoutPlaceholders(layoutPath)
    const masterPlaceholders = getMasterPlaceholders(layoutPlaceholders?.masterPath)

    const cSld = xmlFirstChild(slideRoot, "cSld")
    const bgNode = xmlFirstChild(cSld, "bg")
    const background = parseSlideBackground(bgNode, theme)
    const spTree = xmlFirstChild(cSld, "spTree")

    const elements: EditablePptxElement[] = []
    if (spTree && originalXml) {
      for (const child of xmlChildElements(spTree)) {
        if (child.localName === "sp" || child.localName === "cxnSp" || child.localName === "pic" || child.localName === "graphicFrame" || child.localName === "grpSp") {
          const el = parseElement(
            child,
            originalXml,
            partPath,
            relsById,
            entries,
            theme,
            [],
            usedElementIds,
            layoutPlaceholders,
            masterPlaceholders,
          )
          if (el) elements.push(el)
        }
      }
    }

    const timingNode = xmlFirstChild(slideRoot, "timing")
    const transitionNode = xmlFirstChild(slideRoot, "transition")
    const clrMapOvrNode = xmlFirstChild(slideRoot, "clrMapOvr")
    const rawTimingXml = timingNode && originalXml ? xmlSliceRaw(originalXml, timingNode) : undefined
    const rawTransitionXml = transitionNode && originalXml ? xmlSliceRaw(originalXml, transitionNode) : undefined
    const rawColorMapOverrideXml = clrMapOvrNode && originalXml ? xmlSliceRaw(originalXml, clrMapOvrNode) : undefined
    const speakerNotes = notesPath ? parseNotesText(readText(notesPath)) : undefined
    const hidden = xmlAttr(slideRoot, "show") === "0" || xmlAttr(slideRoot, "show") === "false"

    const slideId = `slide-${sldId}`
    originalSlideIds.push(slideId)
    slides.push({
      id: slideId,
      sldId,
      relId: resolvedRelId,
      partPath,
      ...(layoutPath ? { layoutPath } : {}),
      ...(notesPath ? { notesPath } : {}),
      ...(speakerNotes !== undefined ? { speakerNotes } : {}),
      ...(hidden ? { hidden: true } : {}),
      ...(background ? { background } : {}),
      elements,
      relationships,
      ...(originalXml !== undefined ? { originalXml } : {}),
      ...(originalBytes ? { originalBytes } : {}),
      ...(rawTimingXml !== undefined ? { rawTimingXml } : {}),
      ...(rawTransitionXml !== undefined ? { rawTransitionXml } : {}),
      ...(rawColorMapOverrideXml !== undefined ? { rawColorMapOverrideXml } : {}),
      dirty: false,
      dirtyBackground: false,
      dirtyNotes: false,
      isNew: false,
    })
  }

  const archive: PptxArchiveSnapshot = {
    entries,
    entryOrder,
    presentationXml,
    ...(presentationRelsXml !== undefined ? { presentationRelsXml } : {}),
    ...(readText("[Content_Types].xml") !== undefined ? { contentTypesXml: readText("[Content_Types].xml") } : {}),
    slideMasterPaths,
    slideLayoutPaths,
    themePaths,
    originalSlideIds,
  }

  return {
    id: createEditorId("deck"),
    title,
    widthEmu,
    heightEmu,
    theme,
    slides,
    media,
    revision: 1,
    archive,
    dirtySlideIds: new Set(),
    dirtyElementIds: new Set(),
    structureDirty: false,
    hasSourceArchive: true,
  }
}

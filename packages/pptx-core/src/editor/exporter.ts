/**
 * Dirty-Slide Byte-Preserving & Full ECMA-376 Rewrite `.pptx` Exporter.
 *
 * Uses `fflate.zipSync` (zero DOM, zero Node-fs dependencies).
 *
 * - In `preserve` mode (default when `deck.archive` exists):
 *   - Copies every untouched ZIP entry (untouched slides, masters, layouts, themes,
 *     media, charts, etc.) byte-for-byte from `deck.archive.entries`.
 *   - On dirty slides that originated from the archive, patches only `<p:spTree>`
 *     (keeping unmodified shapes' `rawXml` verbatim) and `<p:bg>` (only when dirty),
 *     while keeping `<p:timing>`, `<p:transition>`, `<p:clrMapOvr>`, and outer XML
 *     byte-for-byte identical.
 * - In `rewrite` mode (or for blank decks without a source archive):
 *   - Emits a complete, clean ECMA-376 OOXML `.pptx` package compatible with
 *     Microsoft PowerPoint and `@arcships/pptx-core` preview/playback.
 */

import { strFromU8, strToU8, zipSync } from "fflate"
import {
  normalizeHexColor,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxChartData,
  type PptxChartElement,
  type PptxElementStyle,
  type PptxFillStyle,
  type PptxGroupElement,
  type PptxImageElement,
  type PptxShapeElement,
  type PptxSlideRelationship,
  type PptxStrokeStyle,
  type PptxTableElement,
  type PptxTextboxElement,
  type PptxTextParagraph,
  type PptxTheme,
} from "./model"
import { relationshipsPathFor } from "./parser"
import {
  escapeXmlAttr,
  escapeXmlText,
  parseXml,
  xmlAttr,
  xmlChildElements,
  xmlDeclaration,
  xmlFirstChild,
  xmlSliceRaw,
  xmlTagAttrString,
} from "./xml"

export type PptxExportMode = "preserve" | "rewrite"

export interface ExportPptxDeckOptions {
  mode?: PptxExportMode
  /** Compression level `0` (store) to `9` (best). Defaults to `6`. */
  level?: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9
}

const REL_TYPE_SLIDE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
const REL_TYPE_SLIDE_LAYOUT = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
const REL_TYPE_SLIDE_MASTER = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
const REL_TYPE_THEME = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
const REL_TYPE_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
const REL_TYPE_CHART = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
const REL_TYPE_NOTES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
const REL_TYPE_OFFICE_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
const REL_TYPE_CORE_PROPS = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
const REL_TYPE_EXT_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
const REL_TYPE_PRES_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps"
const REL_TYPE_VIEW_PROPS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps"
const REL_TYPE_TABLE_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles"

const CT_SLIDE = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
const CT_CHART = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
const CT_NOTES = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"

function serializeFillXml(fill: PptxFillStyle | undefined): string {
  if (!fill) return ""
  if (fill.type === "none") return `<a:noFill/>`
  if (fill.type === "solid") {
    const color = normalizeHexColor(fill.color, "2563EB")
    const alpha = fill.opacity !== undefined && fill.opacity < 1
      ? `<a:alpha val="${Math.round(Math.max(0, Math.min(1, fill.opacity)) * 100_000)}"/>`
      : ""
    return `<a:solidFill><a:srgbClr val="${color}">${alpha}</a:srgbClr></a:solidFill>`
  }
  if (fill.type === "gradient") {
    const stops = (fill.stops && fill.stops.length > 0 ? fill.stops : [
      { position: 0, color: "2563EB" },
      { position: 1, color: "0EA5E9" },
    ]).map((stop) => {
      const alpha = stop.opacity !== undefined && stop.opacity < 1
        ? `<a:alpha val="${Math.round(Math.max(0, Math.min(1, stop.opacity)) * 100_000)}"/>`
        : ""
      return `<a:gs pos="${Math.round(Math.max(0, Math.min(1, stop.position)) * 100_000)}"><a:srgbClr val="${normalizeHexColor(stop.color)}">${alpha}</a:srgbClr></a:gs>`
    }).join("")
    const ang = Math.round((fill.gradientAngle ?? 0) * 60_000)
    return `<a:gradFill><a:gsLst>${stops}</a:gsLst><a:lin ang="${ang}" scaled="1"/></a:gradFill>`
  }
  return ""
}

function serializeStrokeXml(stroke: PptxStrokeStyle | undefined): string {
  if (!stroke) return `<a:ln><a:noFill/></a:ln>`
  const w = stroke.widthEmu ?? 12_700
  const color = normalizeHexColor(stroke.color, "374151")
  const alpha = stroke.opacity !== undefined && stroke.opacity < 1
    ? `<a:alpha val="${Math.round(Math.max(0, Math.min(1, stroke.opacity)) * 100_000)}"/>`
    : ""
  const dash = stroke.dash && stroke.dash !== "solid" ? `<a:prstDash val="${escapeXmlAttr(stroke.dash)}"/>` : ""
  return `<a:ln w="${Math.round(w)}"><a:solidFill><a:srgbClr val="${color}">${alpha}</a:srgbClr></a:solidFill>${dash}</a:ln>`
}

function serializeXfrmXml(
  box: { x: number; y: number; width: number; height: number; rotation?: number; flipH?: boolean; flipV?: boolean },
  tagName = "a:xfrm",
  childBox?: { x: number; y: number; width: number; height: number },
): string {
  const attrs = xmlTagAttrString({
    rot: box.rotation !== undefined && box.rotation !== 0 ? Math.round(box.rotation * 60_000) : undefined,
    flipH: box.flipH ? "1" : undefined,
    flipV: box.flipV ? "1" : undefined,
  })
  const chXml = childBox
    ? `<a:chOff x="${Math.round(childBox.x)}" y="${Math.round(childBox.y)}"/><a:chExt cx="${Math.max(0, Math.round(childBox.width))}" cy="${Math.max(0, Math.round(childBox.height))}"/>`
    : ""
  return `<${tagName}${attrs}><a:off x="${Math.round(box.x)}" y="${Math.round(box.y)}"/><a:ext cx="${Math.max(0, Math.round(box.width))}" cy="${Math.max(0, Math.round(box.height))}"/>${chXml}</${tagName}>`
}

function alignToOoxml(align: string | undefined): string | undefined {
  switch (align) {
    case "left": return "l"
    case "center": return "ctr"
    case "right": return "r"
    case "justify": return "just"
    default: return undefined
  }
}

function vAlignToOoxml(align: string | undefined): string | undefined {
  switch (align) {
    case "top": return "t"
    case "middle": return "ctr"
    case "bottom": return "b"
    default: return undefined
  }
}

function serializeParagraphsXml(
  paragraphs: readonly PptxTextParagraph[],
  style: PptxElementStyle,
): string {
  const bodyAttrs = xmlTagAttrString({
    wrap: "square",
    rtlCol: "0",
    anchor: vAlignToOoxml(style.verticalAlign) ?? "t",
    ...(style.insets
      ? {
        lIns: Math.round(style.insets.left),
        tIns: Math.round(style.insets.top),
        rIns: Math.round(style.insets.right),
        bIns: Math.round(style.insets.bottom),
      }
      : {}),
  })
  const list = paragraphs.length > 0 ? paragraphs : [{ runs: [{ text: "" }] }]
  const pXml = list.map((para) => {
    const pPrAttrs = xmlTagAttrString({
      algn: alignToOoxml(para.align ?? style.textAlign),
      lvl: para.level !== undefined && para.level > 0 ? para.level : undefined,
    })
    const pPrChildren: string[] = []
    if (para.lineSpacing !== undefined && para.lineSpacing > 0) {
      pPrChildren.push(`<a:lnSpc><a:spcPct val="${Math.round(para.lineSpacing * 100_000)}"/></a:lnSpc>`)
    }
    if (para.spaceBefore !== undefined && para.spaceBefore > 0) {
      pPrChildren.push(`<a:spcBef><a:spcPts val="${Math.round(para.spaceBefore * 100)}"/></a:spcBef>`)
    }
    if (para.spaceAfter !== undefined && para.spaceAfter > 0) {
      pPrChildren.push(`<a:spcAft><a:spcPts val="${Math.round(para.spaceAfter * 100)}"/></a:spcAft>`)
    }
    if (para.bullet === false) {
      pPrChildren.push(`<a:buNone/>`)
    } else if (typeof para.bullet === "string") {
      pPrChildren.push(`<a:buChar char="${escapeXmlAttr(para.bullet)}"/>`)
    } else if (para.bullet === true) {
      pPrChildren.push(`<a:buChar char="•"/>`)
    }
    const pPr = pPrAttrs || pPrChildren.length > 0
      ? (pPrChildren.length > 0 ? `<a:pPr${pPrAttrs}>${pPrChildren.join("")}</a:pPr>` : `<a:pPr${pPrAttrs}/>`)
      : ""

    const runs = para.runs.length > 0 ? para.runs : [{ text: "" }]
    const rXml = runs.map((run) => {
      const rs = { ...style.text, ...run.style }
      const rPrAttrs = xmlTagAttrString({
        lang: "en-US",
        sz: rs.fontSize !== undefined ? Math.round(rs.fontSize * 100) : undefined,
        b: rs.bold !== undefined ? (rs.bold ? "1" : "0") : undefined,
        i: rs.italic !== undefined ? (rs.italic ? "1" : "0") : undefined,
        u: rs.underline ? "sng" : undefined,
        strike: rs.strikethrough ? "sngStrike" : undefined,
        spc: rs.letterSpacing !== undefined ? Math.round(rs.letterSpacing * 100) : undefined,
        dirty: "0",
      })
      const rPrChildren: string[] = []
      if (rs.color) {
        rPrChildren.push(`<a:solidFill><a:srgbClr val="${normalizeHexColor(rs.color)}"/></a:solidFill>`)
      }
      if (rs.fontFamily) {
        rPrChildren.push(`<a:latin typeface="${escapeXmlAttr(rs.fontFamily)}"/>`)
        rPrChildren.push(`<a:ea typeface="${escapeXmlAttr(rs.fontFamily)}"/>`)
      }
      const rPr = rPrChildren.length > 0 ? `<a:rPr${rPrAttrs}>${rPrChildren.join("")}</a:rPr>` : `<a:rPr${rPrAttrs}/>`
      return `<a:r>${rPr}<a:t>${escapeXmlText(run.text)}</a:t></a:r>`
    }).join("")
    return `<a:p>${pPr}${rXml}<a:endParaRPr lang="en-US" dirty="0"/></a:p>`
  }).join("")

  return `<p:txBody><a:bodyPr${bodyAttrs}/><a:lstStyle/>${pXml}</p:txBody>`
}

function serializeCreationIdExtLst(creationId: string | undefined): string {
  if (!creationId) return ""
  return `<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}"><a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" id="${escapeXmlAttr(creationId)}"/></a:ext></a:extLst>`
}

function serializeTextboxXml(el: PptxTextboxElement): string {
  const cNvPrExt = serializeCreationIdExtLst(el.creationId)
  const cNvPr = cNvPrExt
    ? `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}">${cNvPrExt}</p:cNvPr>`
    : `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"/>`
  const phXml = el.placeholderType
    ? `<p:ph type="${escapeXmlAttr(el.placeholderType)}"${el.placeholderIdx !== undefined ? ` idx="${escapeXmlAttr(el.placeholderIdx)}"` : ""}/>`
    : ""
  const fillXml = serializeFillXml(el.style.fill ?? { type: "none" })
  const strokeXml = el.style.stroke ? serializeStrokeXml(el.style.stroke) : ""
  return `<p:sp>`
    + `<p:nvSpPr>${cNvPr}<p:cNvSpPr txBox="1"/><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>`
    + `<p:spPr>${serializeXfrmXml(el.box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>${fillXml}${strokeXml}</p:spPr>`
    + serializeParagraphsXml(el.paragraphs, el.style)
    + `</p:sp>`
}

function serializeShapeXml(el: PptxShapeElement): string {
  const cNvPrExt = serializeCreationIdExtLst(el.creationId)
  const cNvPr = cNvPrExt
    ? `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}">${cNvPrExt}</p:cNvPr>`
    : `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"/>`
  const phXml = el.placeholderType
    ? `<p:ph type="${escapeXmlAttr(el.placeholderType)}"${el.placeholderIdx !== undefined ? ` idx="${escapeXmlAttr(el.placeholderIdx)}"` : ""}/>`
    : ""
  const preset = el.preset === "connector" ? "line" : (el.preset || "rect")
  const avLst = preset === "roundRect" && el.style.cornerRadius !== undefined
    ? `<a:avLst><a:gd name="adj" fmla="val ${Math.round(Math.max(0, Math.min(0.5, el.style.cornerRadius)) * 100_000)}"/></a:avLst>`
    : `<a:avLst/>`
  const fillXml = serializeFillXml(el.style.fill)
  const strokeXml = serializeStrokeXml(el.style.stroke)
  const txBodyXml = el.paragraphs ? serializeParagraphsXml(el.paragraphs, el.style) : ""
  if (el.preset === "connector") {
    return `<p:cxnSp>`
      + `<p:nvCxnSpPr>${cNvPr}<p:cNvCxnSpPr/><p:nvPr>${phXml}</p:nvPr></p:nvCxnSpPr>`
      + `<p:spPr>${serializeXfrmXml(el.box)}<a:prstGeom prst="line">${avLst}</a:prstGeom>${fillXml}${strokeXml}</p:spPr>`
      + `</p:cxnSp>`
  }
  return `<p:sp>`
    + `<p:nvSpPr>${cNvPr}<p:cNvSpPr/><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>`
    + `<p:spPr>${serializeXfrmXml(el.box)}<a:prstGeom prst="${escapeXmlAttr(preset)}">${avLst}</a:prstGeom>${fillXml}${strokeXml}</p:spPr>`
    + txBodyXml
    + `</p:sp>`
}

function serializeImageXml(el: PptxImageElement, relId: string): string {
  const cNvPrExt = serializeCreationIdExtLst(el.creationId)
  const descr = el.altText ? ` descr="${escapeXmlAttr(el.altText)}"` : ""
  const cNvPr = cNvPrExt
    ? `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"${descr}>${cNvPrExt}</p:cNvPr>`
    : `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"${descr}/>`
  return `<p:pic>`
    + `<p:nvPicPr>${cNvPr}<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>`
    + `<p:blipFill><a:blip r:embed="${escapeXmlAttr(relId)}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>`
    + `<p:spPr>${serializeXfrmXml(el.box)}<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>`
    + `</p:pic>`
}

function serializeTableXml(el: PptxTableElement): string {
  const cNvPrExt = serializeCreationIdExtLst(el.creationId)
  const cNvPr = cNvPrExt
    ? `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}">${cNvPrExt}</p:cNvPr>`
    : `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"/>`
  const colCount = Math.max(1, el.colWidthsEmu.length || (el.rows[0]?.length ?? 1))
  const colWidths = el.colWidthsEmu.length === colCount
    ? el.colWidthsEmu
    : Array.from({ length: colCount }, () => Math.max(1, Math.round(el.box.width / colCount)))
  const gridCols = colWidths.map((w) => `<a:gridCol w="${Math.max(1, Math.round(w))}"/>`).join("")
  const rowsXml = el.rows.map((row, rIdx) => {
    const rowH = el.rowHeightsEmu[rIdx] ?? Math.max(1, Math.round(el.box.height / Math.max(1, el.rows.length)))
    const cellsXml = row.map((cell) => {
      const tcAttrs = xmlTagAttrString({
        gridSpan: cell.colSpan && cell.colSpan > 1 ? cell.colSpan : undefined,
        rowSpan: cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : undefined,
        hMerge: cell.merged ? "1" : undefined,
      })
      const paras = cell.paragraphs && cell.paragraphs.length > 0
        ? cell.paragraphs
        : [{ runs: [{ text: cell.text, ...(cell.textStyle ? { style: cell.textStyle } : {}) }], ...(cell.align ? { align: cell.align } : {}) }]
      const txBody = serializeParagraphsXml(paras, {
        verticalAlign: cell.verticalAlign ?? "middle",
        textAlign: cell.align ?? "left",
        insets: { left: 91_440, top: 45_720, right: 91_440, bottom: 45_720 },
      }).replace(/^<p:txBody>/u, "<a:txBody>").replace(/<\/p:txBody>$/u, "</a:txBody>")
      const tcPrFill = serializeFillXml(cell.fill)
      const tcPr = `<a:tcPr>${tcPrFill}</a:tcPr>`
      return `<a:tc${tcAttrs}>${txBody}${tcPr}</a:tc>`
    }).join("")
    return `<a:tr h="${Math.max(1, Math.round(rowH))}">${cellsXml}</a:tr>`
  }).join("")
  const tblPrAttrs = xmlTagAttrString({
    firstRow: el.headerRow !== false ? "1" : "0",
    bandRow: el.bandedRows !== false ? "1" : "0",
  })
  const styleId = el.styleId ?? "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"
  return `<p:graphicFrame>`
    + `<p:nvGraphicFramePr>${cNvPr}<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`
    + serializeXfrmXml(el.box, "p:xfrm")
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">`
    + `<a:tbl><a:tblPr${tblPrAttrs}><a:tableStyleId>${escapeXmlText(styleId)}</a:tableStyleId></a:tblPr>`
    + `<a:tblGrid>${gridCols}</a:tblGrid>${rowsXml}</a:tbl>`
    + `</a:graphicData></a:graphic></p:graphicFrame>`
}

function serializeChartFrameXml(el: PptxChartElement, relId: string): string {
  const cNvPrExt = serializeCreationIdExtLst(el.creationId)
  const cNvPr = cNvPrExt
    ? `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}">${cNvPrExt}</p:cNvPr>`
    : `<p:cNvPr id="${escapeXmlAttr(el.shapeId)}" name="${escapeXmlAttr(el.name)}"/>`
  return `<p:graphicFrame>`
    + `<p:nvGraphicFramePr>${cNvPr}<p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>`
    + serializeXfrmXml(el.box, "p:xfrm")
    + `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">`
    + `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:id="${escapeXmlAttr(relId)}"/>`
    + `</a:graphicData></a:graphic></p:graphicFrame>`
}

export function serializeChartPartXml(data: PptxChartData, theme: PptxTheme): string {
  const palette = [
    theme.colors.accent1,
    theme.colors.accent2,
    theme.colors.accent3,
    theme.colors.accent4,
    theme.colors.accent5,
    theme.colors.accent6,
  ]
  const catPts = data.categories.map((cat, idx) => `<c:pt idx="${idx}"><c:v>${escapeXmlText(cat)}</c:v></c:pt>`).join("")
  const catXml = `<c:cat><c:strLit><c:ptCount val="${data.categories.length}"/>${catPts}</c:strLit></c:cat>`
  const serXml = data.series.map((s, sIdx) => {
    const color = normalizeHexColor(s.color ?? palette[sIdx % palette.length], "2563EB")
    const valPts = s.values.map((v, idx) => `<c:pt idx="${idx}"><c:v>${Number.isFinite(v) ? v : 0}</c:v></c:pt>`).join("")
    return `<c:ser>`
      + `<c:idx val="${sIdx}"/><c:order val="${sIdx}"/>`
      + `<c:tx><c:v>${escapeXmlText(s.name)}</c:v></c:tx>`
      + `<c:spPr><a:solidFill><a:srgbClr val="${color}"/></a:solidFill></c:spPr>`
      + catXml
      + `<c:val><c:numLit><c:formatCode>General</c:formatCode><c:ptCount val="${s.values.length}"/>${valPts}</c:numLit></c:val>`
      + `</c:ser>`
  }).join("")

  let chartBody: string
  if (data.kind === "bar" || data.kind === "column") {
    const dir = data.kind === "bar" ? "bar" : "col"
    chartBody = `<c:barChart><c:barDir val="${dir}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:barChart>`
      + `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>`
      + `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
  } else if (data.kind === "line") {
    chartBody = `<c:lineChart><c:grouping val="standard"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:lineChart>`
      + `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>`
      + `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
  } else if (data.kind === "area") {
    chartBody = `<c:areaChart><c:grouping val="standard"/>${serXml}<c:axId val="1"/><c:axId val="2"/></c:areaChart>`
      + `<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>`
      + `<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx>`
  } else if (data.kind === "doughnut") {
    chartBody = `<c:doughnutChart><c:varyColors val="1"/>${serXml}<c:holeSize val="50"/></c:doughnutChart>`
  } else {
    chartBody = `<c:pieChart><c:varyColors val="1"/>${serXml}</c:pieChart>`
  }

  const titleXml = data.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1400" b="1"/><a:t>${escapeXmlText(data.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`
    : `<c:autoTitleDeleted val="1"/>`
  const legendXml = data.showLegend !== false ? `<c:legend><c:legendPos val="b"/><c:overlay val="0"/></c:legend>` : ""

  return `${xmlDeclaration()}`
    + `<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">`
    + `<c:lang val="en-US"/>`
    + `<c:chart>${titleXml}<c:plotArea><c:layout/>${chartBody}</c:plotArea>${legendXml}<c:plotVisOnly val="1"/></c:chart>`
    + `</c:chartSpace>`
}

interface SlideExportContext {
  slide: EditablePptxSlide
  deck: EditablePptxDeck
  rels: PptxSlideRelationship[]
  relsDirty: boolean
  extraEntries: Map<string, Uint8Array>
  extraOverrides: Map<string, string>
  nextMediaIndex: () => number
  nextChartIndex: () => number
  nextNotesIndex: () => number
}

function nextRelId(rels: readonly PptxSlideRelationship[]): string {
  let max = 0
  for (const r of rels) {
    const match = /^rId(\d+)$/u.exec(r.id)
    if (match) max = Math.max(max, Number(match[1]))
  }
  return `rId${max + 1}`
}

function mediaExtension(mimeType: string | undefined): string {
  if (!mimeType) return "png"
  if (mimeType.includes("jpeg") || mimeType.includes("jpg")) return "jpg"
  if (mimeType.includes("gif")) return "gif"
  if (mimeType.includes("svg")) return "svg"
  if (mimeType.includes("webp")) return "webp"
  return "png"
}

function ensureImageRel(el: PptxImageElement, ctx: SlideExportContext): string {
  if (el.relId && !el.dirty) return el.relId
  let mediaPath = el.mediaPath
  if (!mediaPath && el.bytes) {
    const ext = mediaExtension(el.mimeType)
    mediaPath = `ppt/media/image${ctx.nextMediaIndex()}.${ext}`
    el.mediaPath = mediaPath
    ctx.extraEntries.set(mediaPath, el.bytes)
  } else if (mediaPath && el.bytes && !ctx.deck.archive?.entries.has(mediaPath)) {
    ctx.extraEntries.set(mediaPath, el.bytes)
  }
  const target = mediaPath ? `../media/${mediaPath.split("/").pop()}` : "../media/image1.png"
  if (el.relId && ctx.rels.some((r) => r.id === el.relId)) return el.relId
  const relId = nextRelId(ctx.rels)
  ctx.rels.push({ id: relId, type: REL_TYPE_IMAGE, target })
  ctx.relsDirty = true
  el.relId = relId
  return relId
}

function ensureChartRel(el: PptxChartElement, ctx: SlideExportContext): string {
  let chartPath = el.chartPath
  if (!chartPath) {
    chartPath = `ppt/charts/chart${ctx.nextChartIndex()}.xml`
    el.chartPath = chartPath
  }
  if (el.dirty || !el.rawChartXml) {
    const xml = serializeChartPartXml(el.data, ctx.deck.theme)
    ctx.extraEntries.set(chartPath, strToU8(xml))
    ctx.extraOverrides.set(`/${chartPath}`, CT_CHART)
  }
  if (el.relId && ctx.rels.some((r) => r.id === el.relId)) return el.relId
  const relId = nextRelId(ctx.rels)
  const target = `../charts/${chartPath.split("/").pop()}`
  ctx.rels.push({ id: relId, type: REL_TYPE_CHART, target })
  ctx.relsDirty = true
  el.relId = relId
  return relId
}

function serializeElementXml(el: EditablePptxElement, ctx: SlideExportContext, preserveRaw: boolean): string {
  if (preserveRaw && !el.dirty && el.rawXml) {
    return el.rawXml
  }
  switch (el.type) {
    case "textbox": return serializeTextboxXml(el)
    case "shape": return serializeShapeXml(el)
    case "image": return serializeImageXml(el, ensureImageRel(el, ctx))
    case "table": return serializeTableXml(el)
    case "chart": return serializeChartFrameXml(el, ensureChartRel(el, ctx))
    case "group": {
      const grp = el as PptxGroupElement
      const cNvPr = `<p:cNvPr id="${escapeXmlAttr(grp.shapeId)}" name="${escapeXmlAttr(grp.name)}"/>`
      const childBox = grp.childBox ?? { x: grp.box.x, y: grp.box.y, width: grp.box.width, height: grp.box.height }
      const childrenXml = grp.children.map((c) => serializeElementXml(c, ctx, preserveRaw)).join("")
      return `<p:grpSp>`
        + `<p:nvGrpSpPr>${cNvPr}<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
        + `<p:grpSpPr>${serializeXfrmXml(grp.box, "a:xfrm", childBox)}</p:grpSpPr>`
        + childrenXml
        + `</p:grpSp>`
    }
  }
}

function serializeSlideBgXml(slide: EditablePptxSlide): string {
  if (!slide.background) return ""
  const fillXml = serializeFillXml(slide.background.fill)
  if (!fillXml) return ""
  return `<p:bg><p:bgPr>${fillXml}<a:effectLst/></p:bgPr></p:bg>`
}

function serializeRelsXml(rels: readonly PptxSlideRelationship[]): string {
  const items = rels.map((r) => {
    const mode = r.targetMode ? ` TargetMode="${escapeXmlAttr(r.targetMode)}"` : ""
    return `<Relationship Id="${escapeXmlAttr(r.id)}" Type="${escapeXmlAttr(r.type)}" Target="${escapeXmlAttr(r.target)}"${mode}/>`
  }).join("")
  return `${xmlDeclaration()}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${items}</Relationships>`
}

function serializeNotesParagraphsXml(text: string): string {
  const lines = text.replace(/\r\n/gu, "\n").split("\n")
  return lines.map((line) => `<a:p><a:r><a:rPr lang="en-US" dirty="0"/><a:t>${escapeXmlText(line)}</a:t></a:r></a:p>`).join("")
}

function serializeNotesXml(text: string): string {
  const pXml = serializeNotesParagraphsXml(text)
  return `${xmlDeclaration()}`
    + `<p:notes xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:cSld><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes Placeholder"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>${pXml}</p:txBody></p:sp>`
    + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:notes>`
}

function patchNotesXml(existingXml: string | undefined, text: string): string {
  if (!existingXml) return serializeNotesXml(text)
  const root = parseXml(existingXml)
  const cSld = xmlFirstChild(root, "cSld")
  const spTree = xmlFirstChild(cSld, "spTree")
  if (!spTree) return serializeNotesXml(text)

  const shapes = xmlChildElements(spTree, "sp")
  // Prefer the body placeholder shape (notes text body).
  let targetSp = shapes.find((sp) => {
    const nvSpPr = xmlFirstChild(sp, "nvSpPr")
    const nvPr = xmlFirstChild(nvSpPr, "nvPr")
    const ph = xmlFirstChild(nvPr, "ph")
    const phType = xmlAttr(ph, "type")
    return phType === "body"
  })
  if (!targetSp) {
    targetSp = shapes.find((sp) => Boolean(xmlFirstChild(sp, "txBody")))
  }
  if (!targetSp) return serializeNotesXml(text)

  const txBody = xmlFirstChild(targetSp, "txBody")
  if (!txBody) return serializeNotesXml(text)

  const bodyPr = xmlFirstChild(txBody, "bodyPr")
  const lstStyle = xmlFirstChild(txBody, "lstStyle")
  const header = (bodyPr ? xmlSliceRaw(existingXml, bodyPr) : "<a:bodyPr/>")
    + (lstStyle ? xmlSliceRaw(existingXml, lstStyle) : "<a:lstStyle/>")
  const openTag = existingXml.slice(txBody.startOffset, txBody.innerStartOffset)
  const closeTag = `</${txBody.name}>`
  const newTxBody = `${openTag}${header}${serializeNotesParagraphsXml(text)}${closeTag}`
  return existingXml.slice(0, txBody.startOffset) + newTxBody + existingXml.slice(txBody.endOffset)
}

/**
 * Patch a dirty slide's original XML in-place:
 * - Preserves `<p:timing>`, `<p:transition>`, `<p:clrMapOvr>`, namespaces, and outer tags verbatim.
 * - Preserves untouched elements' `rawXml` verbatim.
 * - Only replaces `<p:spTree>` children (and `<p:bg>` if `dirtyBackground` is set).
 */
function patchSlideXmlPreservingTiming(slide: EditablePptxSlide, ctx: SlideExportContext): string {
  const original = slide.originalXml
  if (!original) return serializeFreshSlideXml(slide, ctx)
  const root = parseXml(original)
  const cSld = xmlFirstChild(root, "cSld")
  const spTree = xmlFirstChild(cSld, "spTree")
  if (!cSld || !spTree) return serializeFreshSlideXml(slide, ctx)

  const nvGrp = xmlFirstChild(spTree, "nvGrpSpPr")
  const grpSpPr = xmlFirstChild(spTree, "grpSpPr")
  const headerXml = (nvGrp ? xmlSliceRaw(original, nvGrp) : `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`)
    + (grpSpPr ? xmlSliceRaw(original, grpSpPr) : `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`)

  const shapesXml = slide.elements.map((el) => serializeElementXml(el, ctx, true)).join("")
  const openSpTree = original.slice(spTree.startOffset, spTree.innerStartOffset)
  const closeSpTree = `</${spTree.name}>`
  const newSpTree = `${openSpTree}${headerXml}${shapesXml}${closeSpTree}`

  // Replace spTree span first (higher offset).
  let patched = original.slice(0, spTree.startOffset) + newSpTree + original.slice(spTree.endOffset)

  // Patch <p:bg> only if background was explicitly modified.
  if (slide.dirtyBackground) {
    const newBg = serializeSlideBgXml(slide)
    const reParsed = parseXml(patched)
    const cSld2 = xmlFirstChild(reParsed, "cSld")
    const existingBg = xmlFirstChild(cSld2, "bg")
    if (existingBg) {
      patched = patched.slice(0, existingBg.startOffset) + newBg + patched.slice(existingBg.endOffset)
    } else if (cSld2 && newBg) {
      patched = patched.slice(0, cSld2.innerStartOffset) + newBg + patched.slice(cSld2.innerStartOffset)
    }
  }

  return patched
}

function serializeFreshSlideXml(slide: EditablePptxSlide, ctx: SlideExportContext): string {
  const showAttr = slide.hidden ? ` show="0"` : ""
  const bgXml = serializeSlideBgXml(slide)
  const shapesXml = slide.elements.map((el) => serializeElementXml(el, ctx, false)).join("")
  const clrMapOvr = slide.rawColorMapOverrideXml ?? `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`
  const transition = slide.rawTransitionXml ?? ""
  const timing = slide.rawTimingXml ?? ""
  return `${xmlDeclaration()}`
    + `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"${showAttr}>`
    + `<p:cSld>${bgXml}<p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + shapesXml
    + `</p:spTree></p:cSld>`
    + clrMapOvr
    + transition
    + timing
    + `</p:sld>`
}

function serializeThemeXml(theme: PptxTheme): string {
  const c = theme.colors
  return `${xmlDeclaration()}`
    + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="${escapeXmlAttr(theme.name)}">`
    + `<a:themeElements>`
    + `<a:clrScheme name="${escapeXmlAttr(theme.name)}">`
    + `<a:dk1><a:srgbClr val="${normalizeHexColor(c.dark1)}"/></a:dk1>`
    + `<a:lt1><a:srgbClr val="${normalizeHexColor(c.light1)}"/></a:lt1>`
    + `<a:dk2><a:srgbClr val="${normalizeHexColor(c.dark2)}"/></a:dk2>`
    + `<a:lt2><a:srgbClr val="${normalizeHexColor(c.light2)}"/></a:lt2>`
    + `<a:accent1><a:srgbClr val="${normalizeHexColor(c.accent1)}"/></a:accent1>`
    + `<a:accent2><a:srgbClr val="${normalizeHexColor(c.accent2)}"/></a:accent2>`
    + `<a:accent3><a:srgbClr val="${normalizeHexColor(c.accent3)}"/></a:accent3>`
    + `<a:accent4><a:srgbClr val="${normalizeHexColor(c.accent4)}"/></a:accent4>`
    + `<a:accent5><a:srgbClr val="${normalizeHexColor(c.accent5)}"/></a:accent5>`
    + `<a:accent6><a:srgbClr val="${normalizeHexColor(c.accent6)}"/></a:accent6>`
    + `<a:hlink><a:srgbClr val="${normalizeHexColor(c.hyperlink)}"/></a:hlink>`
    + `<a:folHlink><a:srgbClr val="${normalizeHexColor(c.followedHyperlink)}"/></a:folHlink>`
    + `</a:clrScheme>`
    + `<a:fontScheme name="${escapeXmlAttr(theme.name)}">`
    + `<a:majorFont><a:latin typeface="${escapeXmlAttr(theme.majorFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>`
    + `<a:minorFont><a:latin typeface="${escapeXmlAttr(theme.minorFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>`
    + `</a:fontScheme>`
    + `<a:fmtScheme name="${escapeXmlAttr(theme.name)}">`
    + `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>`
    + `<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>`
    + `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>`
    + `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>`
    + `</a:fmtScheme>`
    + `</a:themeElements></a:theme>`
}

function updateContentTypesXml(
  baseXml: string | undefined,
  overrides: ReadonlyMap<string, string>,
  extraDefaults: ReadonlyMap<string, string>,
): string {
  if (!baseXml) {
    const defaultsXml = Array.from(extraDefaults.entries())
      .map(([ext, ct]) => `<Default Extension="${escapeXmlAttr(ext)}" ContentType="${escapeXmlAttr(ct)}"/>`)
      .join("")
    const overridesXml = Array.from(overrides.entries())
      .map(([part, ct]) => `<Override PartName="${escapeXmlAttr(part)}" ContentType="${escapeXmlAttr(ct)}"/>`)
      .join("")
    return `${xmlDeclaration()}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaultsXml}${overridesXml}</Types>`
  }

  let result = baseXml
  const root = parseXml(result)
  const existingDefaults = new Set(
    xmlChildElements(root, "Default").map((el) => (xmlAttr(el, "Extension") ?? "").toLowerCase()),
  )
  const existingOverrides = new Set(
    xmlChildElements(root, "Override").map((el) => xmlAttr(el, "PartName") ?? ""),
  )
  const additions: string[] = []
  for (const [ext, ct] of extraDefaults) {
    if (!existingDefaults.has(ext.toLowerCase())) {
      additions.push(`<Default Extension="${escapeXmlAttr(ext)}" ContentType="${escapeXmlAttr(ct)}"/>`)
    }
  }
  for (const [part, ct] of overrides) {
    if (!existingOverrides.has(part)) {
      additions.push(`<Override PartName="${escapeXmlAttr(part)}" ContentType="${escapeXmlAttr(ct)}"/>`)
    }
  }
  if (additions.length === 0) return result
  const closeIdx = result.lastIndexOf("</Types>")
  if (closeIdx < 0) return result
  return result.slice(0, closeIdx) + additions.join("") + result.slice(closeIdx)
}

function patchPresentationXmlSlideList(presXml: string, deck: EditablePptxDeck): string {
  const root = parseXml(presXml)
  const sldIdLst = xmlFirstChild(root, "sldIdLst")
  const items = deck.slides
    .map((s) => `<p:sldId id="${s.sldId}" r:id="${escapeXmlAttr(s.relId)}"/>`)
    .join("")
  if (sldIdLst) {
    return presXml.slice(0, sldIdLst.startOffset)
      + `<p:sldIdLst>${items}</p:sldIdLst>`
      + presXml.slice(sldIdLst.endOffset)
  }
  const closeIdx = presXml.lastIndexOf("</p:presentation>")
  if (closeIdx < 0) return presXml
  return presXml.slice(0, closeIdx) + `<p:sldIdLst>${items}</p:sldIdLst>` + presXml.slice(closeIdx)
}

function patchPresentationRelsXml(presRelsXml: string, deck: EditablePptxDeck): string {
  const root = parseXml(presRelsXml)
  const existing = root ? xmlChildElements(root, "Relationship") : []
  const kept: PptxSlideRelationship[] = []
  for (const el of existing) {
    const type = xmlAttr(el, "Type") ?? ""
    if (type.toLowerCase().endsWith("/slide")) continue
    const id = xmlAttr(el, "Id")
    const target = xmlAttr(el, "Target")
    if (id && target) kept.push({ id, type, target, ...(xmlAttr(el, "TargetMode") ? { targetMode: xmlAttr(el, "TargetMode") } : {}) })
  }
  for (const slide of deck.slides) {
    kept.push({
      id: slide.relId,
      type: REL_TYPE_SLIDE,
      target: `slides/${slide.partPath.split("/").pop()}`,
    })
  }
  return serializeRelsXml(kept)
}

function detectImageDefaults(entries: ReadonlyMap<string, Uint8Array>): Map<string, string> {
  const defaults = new Map<string, string>([
    ["rels", "application/vnd.openxmlformats-package.relationships+xml"],
    ["xml", "application/xml"],
  ])
  for (const path of entries.keys()) {
    const lower = path.toLowerCase()
    if (lower.endsWith(".png")) defaults.set("png", "image/png")
    else if (lower.endsWith(".jpg") || lower.endsWith(".jpeg")) {
      defaults.set(lower.endsWith(".jpg") ? "jpg" : "jpeg", "image/jpeg")
    } else if (lower.endsWith(".gif")) defaults.set("gif", "image/gif")
    else if (lower.endsWith(".svg")) defaults.set("svg", "image/svg+xml")
    else if (lower.endsWith(".webp")) defaults.set("webp", "image/webp")
  }
  return defaults
}

function exportPreserveMode(deck: EditablePptxDeck, level: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9): Uint8Array {
  const archive = deck.archive!
  const out: Record<string, Uint8Array> = {}

  // Copy every untouched archive entry byte-for-byte first.
  for (const path of archive.entryOrder) {
    const bytes = archive.entries.get(path)
    if (bytes) out[path] = bytes
  }

  let mediaSeq = 1
  const nextMediaIndex = (): number => {
    while (out[`ppt/media/image${mediaSeq}.png`] || out[`ppt/media/image${mediaSeq}.jpg`] || out[`ppt/media/image${mediaSeq}.jpeg`] || out[`ppt/media/image${mediaSeq}.gif`]) {
      mediaSeq += 1
    }
    const idx = mediaSeq
    mediaSeq += 1
    return idx
  }
  let chartSeq = 1
  const nextChartIndex = (): number => {
    while (out[`ppt/charts/chart${chartSeq}.xml`]) chartSeq += 1
    const idx = chartSeq
    chartSeq += 1
    return idx
  }
  let notesSeq = 1
  const nextNotesIndex = (): number => {
    while (out[`ppt/notesSlides/notesSlide${notesSeq}.xml`]) notesSeq += 1
    const idx = notesSeq
    notesSeq += 1
    return idx
  }

  const extraOverrides = new Map<string, string>()

  const currentSlideIds = deck.slides.map((s) => s.id)
  const structureChanged = Boolean(deck.structureDirty)
    || currentSlideIds.length !== archive.originalSlideIds.length
    || currentSlideIds.some((id, idx) => id !== archive.originalSlideIds[idx])

  for (const slide of deck.slides) {
    const slideContentDirty = Boolean(slide.dirty || slide.dirtyBackground || slide.isNew)
    const notesDirty = Boolean(slide.dirtyNotes)
    if (!slideContentDirty && !notesDirty && slide.originalBytes && !slide.isNew) {
      // Untouched slide: preserve exact original bytes!
      out[slide.partPath] = slide.originalBytes
      continue
    }

    const ctx: SlideExportContext = {
      slide,
      deck,
      rels: slide.relationships.map((r) => ({ ...r })),
      relsDirty: Boolean(slide.isNew),
      extraEntries: new Map(),
      extraOverrides,
      nextMediaIndex,
      nextChartIndex,
      nextNotesIndex,
    }

    if (slideContentDirty || !slide.originalBytes) {
      const slideXml = slide.isNew || !slide.originalXml
        ? serializeFreshSlideXml(slide, ctx)
        : patchSlideXmlPreservingTiming(slide, ctx)
      out[slide.partPath] = strToU8(slideXml)
    } else {
      // Notes-only update: keep slide XML bytes 100% identical!
      out[slide.partPath] = slide.originalBytes
    }

    if (slide.isNew) {
      extraOverrides.set(`/${slide.partPath}`, CT_SLIDE)
    }

    // Speaker notes update
    if (notesDirty && slide.speakerNotes !== undefined) {
      const notesPath = slide.notesPath ?? `ppt/notesSlides/notesSlide${nextNotesIndex()}.xml`
      const existingNotesBytes = out[notesPath]
      const existingNotesXml = existingNotesBytes ? strFromU8(existingNotesBytes) : undefined
      slide.notesPath = notesPath
      out[notesPath] = strToU8(patchNotesXml(existingNotesXml, slide.speakerNotes))
      extraOverrides.set(`/${notesPath}`, CT_NOTES)
      const notesRelPath = relationshipsPathFor(notesPath)
      if (!out[notesRelPath]) {
        out[notesRelPath] = strToU8(serializeRelsXml([
          { id: "rId1", type: REL_TYPE_SLIDE, target: `../slides/${slide.partPath.split("/").pop()}` },
        ]))
      }
      const hasNotesRel = ctx.rels.some((r) => r.type.toLowerCase().endsWith("/notesslide"))
      if (!hasNotesRel) {
        ctx.rels.push({
          id: nextRelId(ctx.rels),
          type: REL_TYPE_NOTES,
          target: `../notesSlides/${notesPath.split("/").pop()}`,
        })
        ctx.relsDirty = true
      }
    }

    for (const [k, v] of ctx.extraEntries) {
      out[k] = v
    }
    if (ctx.relsDirty) {
      out[relationshipsPathFor(slide.partPath)] = strToU8(serializeRelsXml(ctx.rels))
    }
  }

  if (structureChanged) {
    if (archive.presentationXml) {
      out["ppt/presentation.xml"] = strToU8(patchPresentationXmlSlideList(archive.presentationXml, deck))
    }
    if (archive.presentationRelsXml) {
      out["ppt/_rels/presentation.xml.rels"] = strToU8(patchPresentationRelsXml(archive.presentationRelsXml, deck))
    }
  }

  if (extraOverrides.size > 0 || structureChanged) {
    const outMap = new Map(Object.entries(out))
    const defaults = detectImageDefaults(outMap)
    const ctXml = archive.contentTypesXml ?? (out["[Content_Types].xml"] ? strFromU8(out["[Content_Types].xml"]) : undefined)
    out["[Content_Types].xml"] = strToU8(updateContentTypesXml(ctXml, extraOverrides, defaults))
  }

  return zipSync(out, { level })
}

function exportRewriteMode(deck: EditablePptxDeck, level: 0 | 1 | 2 | 3 | 4 | 5 | 6 | 7 | 8 | 9): Uint8Array {
  const out: Record<string, Uint8Array> = {}
  const overrides = new Map<string, string>([
    ["/ppt/presentation.xml", "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"],
    ["/ppt/presProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"],
    ["/ppt/viewProps.xml", "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"],
    ["/ppt/tableStyles.xml", "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"],
    ["/ppt/theme/theme1.xml", "application/vnd.openxmlformats-officedocument.theme+xml"],
    ["/ppt/slideMasters/slideMaster1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"],
    ["/ppt/slideLayouts/slideLayout1.xml", "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"],
    ["/docProps/core.xml", "application/vnd.openxmlformats-package.core-properties+xml"],
    ["/docProps/app.xml", "application/vnd.openxmlformats-officedocument.extended-properties+xml"],
  ])

  let mediaSeq = 1
  const nextMediaIndex = (): number => {
    const idx = mediaSeq
    mediaSeq += 1
    return idx
  }
  let chartSeq = 1
  const nextChartIndex = (): number => {
    const idx = chartSeq
    chartSeq += 1
    return idx
  }
  let notesSeq = 1
  const nextNotesIndex = (): number => {
    const idx = notesSeq
    notesSeq += 1
    return idx
  }

  // Copy deck media assets first.
  for (const [path, bytes] of deck.media) {
    out[path] = bytes
  }

  // Package root rels
  out["_rels/.rels"] = strToU8(serializeRelsXml([
    { id: "rId1", type: REL_TYPE_OFFICE_DOC, target: "ppt/presentation.xml" },
    { id: "rId2", type: REL_TYPE_CORE_PROPS, target: "docProps/core.xml" },
    { id: "rId3", type: REL_TYPE_EXT_PROPS, target: "docProps/app.xml" },
  ]))

  // docProps
  const nowIso = new Date().toISOString()
  out["docProps/core.xml"] = strToU8(
    `${xmlDeclaration()}`
    + `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`
    + `<dc:title>${escapeXmlText(deck.title)}</dc:title>`
    + `<dc:creator>Arcships</dc:creator>`
    + `<dcterms:created xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:created>`
    + `<dcterms:modified xsi:type="dcterms:W3CDTF">${nowIso}</dcterms:modified>`
    + `</cp:coreProperties>`,
  )
  out["docProps/app.xml"] = strToU8(
    `${xmlDeclaration()}`
    + `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`
    + `<Application>Arcships PPTX Engine</Application>`
    + `<Slides>${deck.slides.length}</Slides>`
    + `</Properties>`,
  )

  // presProps, viewProps, tableStyles
  out["ppt/presProps.xml"] = strToU8(
    `${xmlDeclaration()}<p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
  )
  out["ppt/viewProps.xml"] = strToU8(
    `${xmlDeclaration()}<p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`,
  )
  out["ppt/tableStyles.xml"] = strToU8(
    `${xmlDeclaration()}<a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`,
  )

  // Theme
  out["ppt/theme/theme1.xml"] = strToU8(serializeThemeXml(deck.theme))

  // Slide master & blank layout
  out["ppt/slideMasters/slideMaster1.xml"] = strToU8(
    `${xmlDeclaration()}`
    + `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `</p:spTree></p:cSld>`
    + `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>`
    + `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>`
    + `<p:txStyles><p:titleStyle/><p:bodyStyle/><p:otherStyle/></p:txStyles>`
    + `</p:sldMaster>`,
  )
  out["ppt/slideMasters/_rels/slideMaster1.xml.rels"] = strToU8(serializeRelsXml([
    { id: "rId1", type: REL_TYPE_SLIDE_LAYOUT, target: "../slideLayouts/slideLayout1.xml" },
    { id: "rId2", type: REL_TYPE_THEME, target: "../theme/theme1.xml" },
  ]))
  out["ppt/slideLayouts/slideLayout1.xml"] = strToU8(
    `${xmlDeclaration()}`
    + `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">`
    + `<p:cSld name="Blank"><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`,
  )
  out["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] = strToU8(serializeRelsXml([
    { id: "rId1", type: REL_TYPE_SLIDE_MASTER, target: "../slideMasters/slideMaster1.xml" },
  ]))

  const presRels: PptxSlideRelationship[] = [
    { id: "rId1", type: REL_TYPE_SLIDE_MASTER, target: "slideMasters/slideMaster1.xml" },
    { id: "rId2", type: REL_TYPE_PRES_PROPS, target: "presProps.xml" },
    { id: "rId3", type: REL_TYPE_VIEW_PROPS, target: "viewProps.xml" },
    { id: "rId4", type: REL_TYPE_THEME, target: "theme/theme1.xml" },
    { id: "rId5", type: REL_TYPE_TABLE_STYLES, target: "tableStyles.xml" },
  ]
  const sldIdEntries: string[] = []

  for (let i = 0; i < deck.slides.length; i += 1) {
    const slide = deck.slides[i]!
    const partPath = `ppt/slides/slide${i + 1}.xml`
    const presRelId = `rId${6 + i}`
    const sldId = slide.sldId >= 256 ? slide.sldId : 256 + i
    presRels.push({ id: presRelId, type: REL_TYPE_SLIDE, target: `slides/slide${i + 1}.xml` })
    sldIdEntries.push(`<p:sldId id="${sldId}" r:id="${presRelId}"/>`)
    overrides.set(`/${partPath}`, CT_SLIDE)

    const ctx: SlideExportContext = {
      slide,
      deck,
      rels: [{ id: "rId1", type: REL_TYPE_SLIDE_LAYOUT, target: "../slideLayouts/slideLayout1.xml" }],
      relsDirty: true,
      extraEntries: new Map(),
      extraOverrides: overrides,
      nextMediaIndex,
      nextChartIndex,
      nextNotesIndex,
    }

    const slideXml = serializeFreshSlideXml(slide, ctx)
    out[partPath] = strToU8(slideXml)

    if (slide.speakerNotes !== undefined && slide.speakerNotes.length > 0) {
      const nIdx = nextNotesIndex()
      const notesPath = `ppt/notesSlides/notesSlide${nIdx}.xml`
      out[notesPath] = strToU8(serializeNotesXml(slide.speakerNotes))
      overrides.set(`/${notesPath}`, CT_NOTES)
      out[relationshipsPathFor(notesPath)] = strToU8(serializeRelsXml([
        { id: "rId1", type: REL_TYPE_SLIDE, target: `../slides/slide${i + 1}.xml` },
      ]))
      ctx.rels.push({ id: nextRelId(ctx.rels), type: REL_TYPE_NOTES, target: `../notesSlides/notesSlide${nIdx}.xml` })
    }

    for (const [k, v] of ctx.extraEntries) {
      out[k] = v
    }
    out[relationshipsPathFor(partPath)] = strToU8(serializeRelsXml(ctx.rels))
  }

  // Presentation XML & rels
  out["ppt/presentation.xml"] = strToU8(
    `${xmlDeclaration()}`
    + `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>`
    + `<p:sldIdLst>${sldIdEntries.join("")}</p:sldIdLst>`
    + `<p:sldSz cx="${Math.round(deck.widthEmu)}" cy="${Math.round(deck.heightEmu)}" type="screen16x9"/>`
    + `<p:notesSz cx="6858000" cy="9144000"/>`
    + `</p:presentation>`,
  )
  out["ppt/_rels/presentation.xml.rels"] = strToU8(serializeRelsXml(presRels))

  const defaults = detectImageDefaults(new Map(Object.entries(out)))
  out["[Content_Types].xml"] = strToU8(updateContentTypesXml(undefined, overrides, defaults))

  return zipSync(out, { level })
}

/**
 * Export an `EditablePptxDeck` to `.pptx` ZIP bytes.
 *
 * Defaults to `"preserve"` mode when the deck originated from `parseEditablePptxDeck`,
 * and `"rewrite"` mode for blank/generated decks.
 */
export function exportPptxDeckBytes(
  deck: EditablePptxDeck,
  options: ExportPptxDeckOptions = {},
): Uint8Array {
  const mode: PptxExportMode = options.mode ?? (deck.archive ? "preserve" : "rewrite")
  const level = options.level ?? 6
  if (mode === "preserve" && deck.archive) {
    return exportPreserveMode(deck, level)
  }
  return exportRewriteMode(deck, level)
}

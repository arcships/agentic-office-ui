import type { OfficeFormat } from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"
import type { ManagedOfficeSession } from "./runtime"
import {
  decodeUtf8,
  decodeXmlEntities,
  dirnameZip,
  getXmlAttr,
  isZipBytes,
  normalizeZipPath,
  resolvePackageRelativePath,
  unzipArchive,
} from "./zip-utils"

export interface QueryMatch {
  path: string
  type: string
  index?: number
  text?: string
  data?: Readonly<Record<string, unknown>>
}

export interface QueryResult {
  sessionId: string
  format: OfficeFormat
  selector: string
  count: number
  matches: QueryMatch[]
}

export interface GetResult {
  sessionId: string
  format: OfficeFormat
  selector: string
  found: boolean
  item: QueryMatch | null
}

export interface ParsedXlsxCellRef {
  sheet: string
  col: number // 0-based
  row: number // 0-based
  colLetters: string
  rowNumber: number // 1-based
  cellRef: string
}

export interface ParsedXlsxRangeRef {
  sheet: string
  start: ParsedXlsxCellRef
  end: ParsedXlsxCellRef
}

export const XLSX_MAX_COL = 16_384 // XFD
export const XLSX_MAX_ROW = 1_048_576

export function colLettersToIndex(letters: string): number {
  let idx = 0
  const upper = letters.toUpperCase()
  for (let i = 0; i < upper.length; i += 1) {
    const code = upper.charCodeAt(i)
    if (code < 65 || code > 90) return -1
    idx = idx * 26 + (code - 64)
  }
  return idx - 1
}

export function colIndexToLetters(index: number): string {
  let n = index + 1
  let out = ""
  while (n > 0) {
    const rem = (n - 1) % 26
    out = String.fromCharCode(65 + rem) + out
    n = Math.floor((n - 1) / 26)
  }
  return out
}

/**
 * Strictly parses an XLSX `Sheet!A1` or `'Sheet Name'!$A$1` reference.
 * Returns `null` if malformed or out of Excel bounds (e.g. `INVALID!999`).
 */
export function parseXlsxCellRef(rawRef: string): ParsedXlsxCellRef | null {
  const match = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)$/u.exec(rawRef.trim())
  if (!match) return null
  const sheet = (match[1] ? match[1].replace(/''/gu, "'") : match[2]!).trim()
  if (!sheet) return null
  const colLetters = match[3]!.toUpperCase()
  const rowNumber = Number(match[4])
  const col = colLettersToIndex(colLetters)
  if (col < 0 || col >= XLSX_MAX_COL) return null
  if (!Number.isInteger(rowNumber) || rowNumber < 1 || rowNumber > XLSX_MAX_ROW) return null
  return {
    sheet,
    col,
    row: rowNumber - 1,
    colLetters,
    rowNumber,
    cellRef: `${colLetters}${rowNumber}`,
  }
}

export function parseXlsxRangeRef(rawRef: string): ParsedXlsxRangeRef | null {
  const trimmed = rawRef.trim()
  const bangIdx = trimmed.lastIndexOf("!")
  if (bangIdx <= 0) return null
  const rawSheet = trimmed.slice(0, bangIdx).trim()
  const rangePart = trimmed.slice(bangIdx + 1).trim()
  const sheet = rawSheet.startsWith("'") && rawSheet.endsWith("'")
    ? rawSheet.slice(1, -1).replace(/''/gu, "'")
    : rawSheet
  if (!sheet) return null
  const halves = rangePart.split(":")
  if (halves.length === 1) {
    const c = parseXlsxCellRef(`${rawSheet}!${halves[0]}`)
    if (!c) return null
    return { sheet, start: c, end: c }
  }
  if (halves.length === 2) {
    const a = parseXlsxCellRef(`${rawSheet}!${halves[0]}`)
    const b = parseXlsxCellRef(`${rawSheet}!${halves[1]}`)
    if (!a || !b) return null
    return {
      sheet,
      start: a.row <= b.row && a.col <= b.col ? a : {
        ...a,
        row: Math.min(a.row, b.row),
        col: Math.min(a.col, b.col),
        rowNumber: Math.min(a.rowNumber, b.rowNumber),
        colLetters: colIndexToLetters(Math.min(a.col, b.col)),
        cellRef: `${colIndexToLetters(Math.min(a.col, b.col))}${Math.min(a.rowNumber, b.rowNumber)}`,
      },
      end: a.row <= b.row && a.col <= b.col ? b : {
        ...b,
        row: Math.max(a.row, b.row),
        col: Math.max(a.col, b.col),
        rowNumber: Math.max(a.rowNumber, b.rowNumber),
        colLetters: colIndexToLetters(Math.max(a.col, b.col)),
        cellRef: `${colIndexToLetters(Math.max(a.col, b.col))}${Math.max(a.rowNumber, b.rowNumber)}`,
      },
    }
  }
  return null
}

function extractXmlTagText(xml: string, localTagPattern: string): string {
  const parts: string[] = []
  const regex = new RegExp(`<(?:\\w+:)?(?:${localTagPattern})(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:\\w+:)?(?:${localTagPattern})>`, "gu")
  let m: RegExpExecArray | null
  while ((m = regex.exec(xml)) !== null) {
    parts.push(decodeXmlEntities(m[1] ?? ""))
  }
  return parts.join("")
}

function parseDocxParagraphs(xml: string): Array<{ index: number; text: string; style?: string; isHeading: boolean; raw: string }> {
  const out: Array<{ index: number; text: string; style?: string; isHeading: boolean; raw: string }> = []
  const bodyMatch = /<w:body(?:\s[^>]*)?>([\s\S]*)<\/w:body>/u.exec(xml)
  const body = bodyMatch ? bodyMatch[1]! : xml
  const regex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/gu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = regex.exec(body)) !== null) {
    idx += 1
    const inner = m[1] ?? ""
    const styleMatch = /<w:pStyle\b[^>]*\bw:val="([^"]+)"/u.exec(inner)
    const style = styleMatch?.[1]
    const isHeading = Boolean(style && /^Heading\d*$/iu.test(style))
    const text = extractXmlTagText(inner, "t")
    out.push({ index: idx, text, ...(style ? { style } : {}), isHeading, raw: m[0] })
  }
  return out
}

function parseDocxTables(xml: string): Array<{ index: number; rows: string[][]; text: string }> {
  const out: Array<{ index: number; rows: string[][]; text: string }> = []
  const regex = /<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/gu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = regex.exec(xml)) !== null) {
    idx += 1
    const rows: string[][] = []
    const trRegex = /<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/gu
    let tr: RegExpExecArray | null
    while ((tr = trRegex.exec(m[1] ?? "")) !== null) {
      const cells: string[] = []
      const tcRegex = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/gu
      let tc: RegExpExecArray | null
      while ((tc = tcRegex.exec(tr[1] ?? "")) !== null) {
        cells.push(extractXmlTagText(tc[1] ?? "", "t").trim())
      }
      rows.push(cells)
    }
    out.push({
      index: idx,
      rows,
      text: rows.map((r) => r.join(" | ")).join("\n"),
    })
  }
  return out
}

function parseDocxComments(entries: Map<string, Uint8Array>): Array<{ id: string; author?: string; text: string }> {
  const bytes = entries.get("word/comments.xml")
  if (!bytes) return []
  const xml = decodeUtf8(bytes)
  const comments: Array<{ id: string; author?: string; text: string }> = []
  const regex = /<w:comment\b([^>]*)>([\s\S]*?)<\/w:comment>/gu
  let m: RegExpExecArray | null
  while ((m = regex.exec(xml)) !== null) {
    const attrs = m[1] ?? ""
    const id = getXmlAttr(attrs, "w:id") ?? String(comments.length)
    const author = getXmlAttr(attrs, "w:author")
    const text = extractXmlTagText(m[2] ?? "", "t")
    comments.push({ id, ...(author ? { author } : {}), text })
  }
  return comments
}

function parseRelationshipsMap(xml: string): Map<string, string> {
  const map = new Map<string, string>()
  const regex = /<(?:\w+:)?Relationship\b([^>]*?)\/?\s*>/giu
  let m: RegExpExecArray | null
  while ((m = regex.exec(xml)) !== null) {
    const attrs = m[1] ?? ""
    const id = getXmlAttr(attrs, "Id")
    const target = getXmlAttr(attrs, "Target")
    if (id && target) map.set(id, target)
  }
  return map
}

export interface XlsxSheetInfo {
  index: number // 1-based
  name: string
  part: string
}

export function parseXlsxSheets(entries: Map<string, Uint8Array>): XlsxSheetInfo[] {
  const wbBytes = entries.get("xl/workbook.xml")
  const relsBytes = entries.get("xl/_rels/workbook.xml.rels")
  if (!wbBytes) return []
  const wbXml = decodeUtf8(wbBytes)
  const rels = relsBytes ? parseRelationshipsMap(decodeUtf8(relsBytes)) : new Map<string, string>()
  const sheets: XlsxSheetInfo[] = []
  const regex = /<(?:\w+:)?sheet\b([^>]*?)\/?\s*>/giu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = regex.exec(wbXml)) !== null) {
    idx += 1
    const attrs = m[1] ?? ""
    const name = getXmlAttr(attrs, "name") ?? `Sheet${idx}`
    const rId = getXmlAttr(attrs, "r:id") ?? ""
    const target = rels.get(rId)
    const part = target
      ? normalizeZipPath(resolvePackageRelativePath("xl", target))
      : `xl/worksheets/sheet${idx}.xml`
    sheets.push({ index: idx, name, part })
  }
  return sheets
}

export function parseXlsxSharedStrings(entries: Map<string, Uint8Array>): string[] {
  const bytes = entries.get("xl/sharedStrings.xml")
  if (!bytes) return []
  const xml = decodeUtf8(bytes)
  const strings: string[] = []
  const siRegex = /<(?:\w+:)?si(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?si>/giu
  let m: RegExpExecArray | null
  while ((m = siRegex.exec(xml)) !== null) {
    strings.push(extractXmlTagText(m[1] ?? "", "t"))
  }
  return strings
}

export interface XlsxCellData {
  ref: string
  row: number // 0-based
  col: number // 0-based
  value: string | number | boolean | null
  formula?: string
  type?: string
}

export function parseXlsxSheetCells(
  xml: string,
  sharedStrings: readonly string[],
): Map<string, XlsxCellData> {
  const cells = new Map<string, XlsxCellData>()
  const cellRegex = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/giu
  let m: RegExpExecArray | null
  while ((m = cellRegex.exec(xml)) !== null) {
    const attrs = m[1] ?? ""
    const inner = m[2] ?? ""
    const ref = getXmlAttr(attrs, "r")
    if (!ref) continue
    const coordMatch = /^([A-Za-z]+)(\d+)$/u.exec(ref)
    if (!coordMatch) continue
    const col = colLettersToIndex(coordMatch[1]!)
    const row = Number(coordMatch[2]) - 1
    const cellType = getXmlAttr(attrs, "t") ?? ""
    const fMatch = /<(?:\w+:)?f(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?f>/iu.exec(inner)
    const vMatch = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/iu.exec(inner)
    const formula = fMatch ? decodeXmlEntities(fMatch[1] ?? "") : undefined
    let value: string | number | boolean | null = null
    if (cellType === "s" && vMatch) {
      const idx = Number(vMatch[1])
      value = Number.isInteger(idx) && sharedStrings[idx] !== undefined ? sharedStrings[idx]! : ""
    } else if (cellType === "inlineStr") {
      value = extractXmlTagText(inner, "t")
    } else if (cellType === "b" && vMatch) {
      value = vMatch[1]!.trim() === "1"
    } else if (cellType === "str" || cellType === "e") {
      value = vMatch ? decodeXmlEntities(vMatch[1] ?? "") : ""
    } else if (vMatch) {
      const raw = vMatch[1]!.trim()
      const num = Number(raw)
      value = raw !== "" && Number.isFinite(num) ? num : decodeXmlEntities(raw)
    }
    cells.set(ref.toUpperCase(), {
      ref: ref.toUpperCase(),
      row,
      col,
      value,
      ...(formula !== undefined ? { formula } : {}),
      ...(cellType ? { type: cellType } : {}),
    })
  }
  return cells
}

function parsePptxSlideParts(entries: Map<string, Uint8Array>): Array<{ index: number; part: string; relsPart: string }> {
  const presBytes = entries.get("ppt/presentation.xml")
  const relsBytes = entries.get("ppt/_rels/presentation.xml.rels")
  if (!presBytes || !relsBytes) {
    return Array.from(entries.keys())
      .filter((k) => /^ppt\/slides\/slide\d+\.xml$/iu.test(k))
      .sort()
      .map((part, i) => ({
        index: i + 1,
        part,
        relsPart: `ppt/slides/_rels/${part.split("/").pop()}.rels`,
      }))
  }
  const presXml = decodeUtf8(presBytes)
  const rels = parseRelationshipsMap(decodeUtf8(relsBytes))
  const slides: Array<{ index: number; part: string; relsPart: string }> = []
  const sldIdRegex = /<p:sldId\b([^>]*?)\/?\s*>/gu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = sldIdRegex.exec(presXml)) !== null) {
    idx += 1
    const rId = getXmlAttr(m[1] ?? "", "r:id")
    const target = rId ? rels.get(rId) : undefined
    if (!target) continue
    const part = normalizeZipPath(resolvePackageRelativePath("ppt", target))
    const file = part.split("/").pop() ?? ""
    slides.push({
      index: idx,
      part,
      relsPart: `${dirnameZip(part)}/_rels/${file}.rels`,
    })
  }
  return slides
}

function parsePptxShapes(slideXml: string, slideIndex: number): QueryMatch[] {
  const matches: QueryMatch[] = []
  const spRegex = /<p:(sp|graphicFrame)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
  let m: RegExpExecArray | null
  let idx = 0
  while ((m = spRegex.exec(slideXml)) !== null) {
    idx += 1
    const tag = m[1]!
    const body = m[2] ?? ""
    const cNvPr = /<p:cNvPr\b([^>]*?)\/?\s*>/u.exec(body)
    const id = cNvPr ? (getXmlAttr(cNvPr[1] ?? "", "id") ?? String(idx)) : String(idx)
    const name = cNvPr ? (getXmlAttr(cNvPr[1] ?? "", "name") ?? id) : id
    const text = extractXmlTagText(body, "t").trim()
    const xfrmMatch = (tag === "graphicFrame" ? /<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/u : /<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/u).exec(body)
    let bounds: Record<string, number> | undefined
    if (xfrmMatch) {
      const off = /<a:off\b([^>]*?)\/?\s*>/u.exec(xfrmMatch[1] ?? "")
      const ext = /<a:ext\b([^>]*?)\/?\s*>/u.exec(xfrmMatch[1] ?? "")
      if (off && ext) {
        bounds = {
          x: Number(getXmlAttr(off[1] ?? "", "x") ?? 0),
          y: Number(getXmlAttr(off[1] ?? "", "y") ?? 0),
          cx: Number(getXmlAttr(ext[1] ?? "", "cx") ?? 0),
          cy: Number(getXmlAttr(ext[1] ?? "", "cy") ?? 0),
        }
      }
    }
    const isTable = tag === "graphicFrame" && body.includes("<a:tbl")
    matches.push({
      path: `slide[${slideIndex}]/${isTable ? "table" : "shape"}[${idx}]`,
      type: isTable ? "table" : "shape",
      index: idx,
      text,
      data: {
        id,
        name,
        slideIndex,
        ...(bounds ? { bounds } : {}),
      },
    })
  }
  return matches
}

function queryDocx(entries: Map<string, Uint8Array>, selector: string): QueryMatch[] {
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) return []
  const xml = decodeUtf8(docBytes)
  const s = selector.trim()

  // /body/p[N]
  const pIndexMatch = /^\/?body\/p\[(\d+)\]$/iu.exec(s)
  if (pIndexMatch) {
    const target = Number(pIndexMatch[1])
    const p = parseDocxParagraphs(xml).find((item) => item.index === target)
    if (!p) return []
    return [{ path: `/body/p[${p.index}]`, type: p.isHeading ? "heading" : "paragraph", index: p.index, text: p.text, data: { style: p.style ?? null } }]
  }

  // /body/tbl[N]
  const tblIndexMatch = /^\/?body\/tbl\[(\d+)\]$/iu.exec(s)
  if (tblIndexMatch) {
    const target = Number(tblIndexMatch[1])
    const t = parseDocxTables(xml).find((item) => item.index === target)
    if (!t) return []
    return [{ path: `/body/tbl[${t.index}]`, type: "table", index: t.index, text: t.text, data: { rows: t.rows } }]
  }

  // p:contains(text) or heading:contains(text)
  const containsMatch = /^(p|paragraph|heading):contains\(([\s\S]*)\)$/iu.exec(s)
  if (containsMatch) {
    const kind = containsMatch[1]!.toLowerCase()
    const needle = containsMatch[2]!.trim().replace(/^["']|["']$/gu, "").toLowerCase()
    return parseDocxParagraphs(xml)
      .filter((p) => (kind !== "heading" || p.isHeading) && p.text.toLowerCase().includes(needle))
      .map((p) => ({
        path: `/body/p[${p.index}]`,
        type: p.isHeading ? "heading" : "paragraph",
        index: p.index,
        text: p.text,
        data: { style: p.style ?? null },
      }))
  }

  if (/^headings?$/iu.test(s)) {
    return parseDocxParagraphs(xml)
      .filter((p) => p.isHeading)
      .map((p) => ({
        path: `/body/p[${p.index}]`,
        type: "heading",
        index: p.index,
        text: p.text,
        data: { style: p.style ?? null },
      }))
  }

  if (/^tables?$/iu.test(s)) {
    return parseDocxTables(xml).map((t) => ({
      path: `/body/tbl[${t.index}]`,
      type: "table",
      index: t.index,
      text: t.text,
      data: { rows: t.rows },
    }))
  }

  if (/^comments?$/iu.test(s)) {
    return parseDocxComments(entries).map((c, i) => ({
      path: `/comments/comment[${i + 1}]`,
      type: "comment",
      index: i + 1,
      text: c.text,
      data: { id: c.id, author: c.author ?? null },
    }))
  }

  if (/^(p|paragraphs?)$/iu.test(s)) {
    return parseDocxParagraphs(xml).map((p) => ({
      path: `/body/p[${p.index}]`,
      type: p.isHeading ? "heading" : "paragraph",
      index: p.index,
      text: p.text,
      data: { style: p.style ?? null },
    }))
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Unsupported DOCX selector: "${selector}".`)
}

function queryXlsx(entries: Map<string, Uint8Array>, selector: string): QueryMatch[] {
  const s = selector.trim()
  const sheets = parseXlsxSheets(entries)
  const sharedStrings = parseXlsxSharedStrings(entries)

  // /sheet[N]
  const sheetIdxMatch = /^\/?sheet\[(\d+)\]$/iu.exec(s)
  if (sheetIdxMatch) {
    const target = Number(sheetIdxMatch[1])
    const sheet = sheets.find((item) => item.index === target)
    if (!sheet) return []
    const xmlBytes = entries.get(sheet.part)
    const cells = xmlBytes ? parseXlsxSheetCells(decodeUtf8(xmlBytes), sharedStrings) : new Map()
    return [
      {
        path: `/sheet[${sheet.index}]`,
        type: "sheet",
        index: sheet.index,
        text: sheet.name,
        data: { name: sheet.name, part: sheet.part, cellCount: cells.size },
      },
    ]
  }

  // sheet:Name
  const sheetNameMatch = /^sheet:(.+)$/iu.exec(s)
  if (sheetNameMatch) {
    const wanted = sheetNameMatch[1]!.trim().replace(/^["']|["']$/gu, "").toLowerCase()
    const sheet = sheets.find((item) => item.name.toLowerCase() === wanted)
    if (!sheet) return []
    const xmlBytes = entries.get(sheet.part)
    const cells = xmlBytes ? parseXlsxSheetCells(decodeUtf8(xmlBytes), sharedStrings) : new Map()
    return [
      {
        path: `/sheet[${sheet.index}]`,
        type: "sheet",
        index: sheet.index,
        text: sheet.name,
        data: { name: sheet.name, part: sheet.part, cellCount: cells.size },
      },
    ]
  }

  // Sheet!A1 or Sheet!A1:B5
  const range = parseXlsxRangeRef(s)
  if (range) {
    const sheet = sheets.find((item) => item.name.toLowerCase() === range.sheet.toLowerCase())
    if (!sheet) {
      throw new OfficeAgentError("INVALID_PARAMS", `Sheet "${range.sheet}" not found in workbook.`)
    }
    const xmlBytes = entries.get(sheet.part)
    if (!xmlBytes) return []
    const cellMap = parseXlsxSheetCells(decodeUtf8(xmlBytes), sharedStrings)
    const matches: QueryMatch[] = []
    for (let r = range.start.row; r <= range.end.row; r += 1) {
      for (let c = range.start.col; c <= range.end.col; c += 1) {
        const ref = `${colIndexToLetters(c)}${r + 1}`
        const cell = cellMap.get(ref)
        matches.push({
          path: `${sheet.name}!${ref}`,
          type: "cell",
          text: cell && cell.value !== null ? String(cell.value) : "",
          data: {
            sheet: sheet.name,
            ref,
            row: r,
            col: c,
            value: cell?.value ?? null,
            ...(cell?.formula !== undefined ? { formula: cell.formula } : {}),
            ...(cell?.type ? { cellType: cell.type } : {}),
          },
        })
      }
    }
    return matches
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Unsupported XLSX selector: "${selector}".`)
}

function queryPptx(entries: Map<string, Uint8Array>, selector: string): QueryMatch[] {
  const s = selector.trim()
  const slides = parsePptxSlideParts(entries)

  // shape:contains(text)
  const containsMatch = /^shape:contains\(([\s\S]*)\)$/iu.exec(s)
  if (containsMatch) {
    const needle = containsMatch[1]!.trim().replace(/^["']|["']$/gu, "").toLowerCase()
    const matches: QueryMatch[] = []
    for (const slide of slides) {
      const bytes = entries.get(slide.part)
      if (!bytes) continue
      for (const shape of parsePptxShapes(decodeUtf8(bytes), slide.index)) {
        if ((shape.text ?? "").toLowerCase().includes(needle)) {
          matches.push(shape)
        }
      }
    }
    return matches
  }

  // slide[N] [shape|table|notes]
  const slideMatch = /^\/?slide\[(\d+)\](?:\s+(shapes?|tables?|notes?))?$/iu.exec(s)
  if (slideMatch) {
    const slideNum = Number(slideMatch[1])
    const sub = slideMatch[2]?.toLowerCase()
    const slide = slides.find((item) => item.index === slideNum)
    if (!slide) return []
    const slideBytes = entries.get(slide.part)
    if (!slideBytes) return []
    const slideXml = decodeUtf8(slideBytes)

    if (!sub) {
      const text = extractXmlTagText(slideXml, "t").trim()
      return [
        {
          path: `slide[${slide.index}]`,
          type: "slide",
          index: slide.index,
          text,
          data: { part: slide.part, hasTiming: slideXml.includes("<p:timing") },
        },
      ]
    }
    if (sub.startsWith("shape")) {
      return parsePptxShapes(slideXml, slide.index).filter((item) => item.type === "shape")
    }
    if (sub.startsWith("table")) {
      return parsePptxShapes(slideXml, slide.index).filter((item) => item.type === "table")
    }
    if (sub.startsWith("note")) {
      const relsBytes = entries.get(slide.relsPart)
      if (!relsBytes) return []
      const rels = parseRelationshipsMap(decodeUtf8(relsBytes))
      const notesMatches: QueryMatch[] = []
      for (const target of rels.values()) {
        if (!target.toLowerCase().includes("notesslide")) continue
        const notesPart = normalizeZipPath(resolvePackageRelativePath(dirnameZip(slide.part), target))
        const notesBytes = entries.get(notesPart)
        if (!notesBytes) continue
        const text = extractXmlTagText(decodeUtf8(notesBytes), "t").trim()
        notesMatches.push({
          path: `slide[${slide.index}] notes`,
          type: "notes",
          index: slide.index,
          text,
          data: { part: notesPart },
        })
      }
      return notesMatches
    }
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Unsupported PPTX selector: "${selector}".`)
}

function queryOfd(entries: Map<string, Uint8Array>, selector: string): QueryMatch[] {
  const s = selector.trim()
  const ofdBytes = entries.get("OFD.xml")
  const ofdXml = ofdBytes ? decodeUtf8(ofdBytes) : ""
  const docRootMatch = /<(?:\w+:)?DocRoot(?:\s[^>]*)?>\s*([^<]+?)\s*<\/(?:\w+:)?DocRoot>/iu.exec(ofdXml)
  const docRootPath = normalizeZipPath(docRootMatch?.[1] ?? "Doc_0/Document.xml")
  const docDir = dirnameZip(docRootPath)
  const docBytes = entries.get(docRootPath)
  const docXml = docBytes ? decodeUtf8(docBytes) : ""

  const pages: Array<{ index: number; part: string }> = []
  const pageRegex = /<(?:\w+:)?Page\b([^>]*?)\/?\s*>/giu
  let pm: RegExpExecArray | null
  let idx = 0
  while ((pm = pageRegex.exec(docXml)) !== null) {
    idx += 1
    const baseLoc = getXmlAttr(pm[1] ?? "", "BaseLoc")
    if (baseLoc) {
      pages.push({ index: idx, part: normalizeZipPath(resolvePackageRelativePath(docDir, baseLoc)) })
    }
  }

  if (/^seals?$/iu.test(s)) {
    const matches: QueryMatch[] = []
    for (const [k, bytes] of entries) {
      if (k.toLowerCase().endsWith("signature.xml")) {
        matches.push({
          path: k,
          type: "seal",
          text: decodeUtf8(bytes).slice(0, 200),
          data: { part: k },
        })
      }
    }
    return matches
  }

  if (/^annotations?$/iu.test(s)) {
    const matches: QueryMatch[] = []
    for (const [k, bytes] of entries) {
      if (k.toLowerCase().includes("annot") && k.toLowerCase().endsWith(".xml")) {
        matches.push({
          path: k,
          type: "annotation",
          text: extractXmlTagText(decodeUtf8(bytes), "Contents|Text|Remark").trim(),
          data: { part: k },
        })
      }
    }
    return matches
  }

  const pageMatch = /^\/?page\[(\d+)\](?:\s+(text))?$/iu.exec(s)
  if (pageMatch) {
    const num = Number(pageMatch[1])
    const page = pages.find((p) => p.index === num)
    if (!page) return []
    const pageBytes = entries.get(page.part)
    if (!pageBytes) return []
    const text = extractXmlTagText(decodeUtf8(pageBytes), "TextCode").trim()
    return [
      {
        path: pageMatch[2] ? `page[${page.index}] text` : `/page[${page.index}]`,
        type: pageMatch[2] ? "text" : "page",
        index: page.index,
        text,
        data: { part: page.part },
      },
    ]
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Unsupported OFD selector: "${selector}".`)
}

async function queryPdfViaSession(session: ManagedOfficeSession, selector: string): Promise<QueryMatch[]> {
  const s = selector.trim()
  const toolNames = new Set(session.getAgentTools().map((t) => t.name))

  if (/^seals?$/iu.test(s) && toolNames.has("check_pdf_signatures")) {
    const res = await session.callTool("check_pdf_signatures", {}, { mode: "immediate" })
    const data = res.results[0]?.data
    return [{ path: "seal", type: "seal", text: JSON.stringify(data ?? {}), data: (data && typeof data === "object" ? data : { value: data }) as Record<string, unknown> }]
  }

  if (/^annotations?$/iu.test(s) && toolNames.has("list_annotations")) {
    const res = await session.callTool("list_annotations", {}, { mode: "immediate" })
    const data = res.results[0]?.data
    if (Array.isArray(data)) {
      return data.map((item, i) => ({
        path: `annotation[${i + 1}]`,
        type: "annotation",
        index: i + 1,
        text: typeof item === "object" && item && "content" in item ? String((item as { content: unknown }).content ?? "") : "",
        data: typeof item === "object" && item ? (item as Record<string, unknown>) : { value: item },
      }))
    }
    return data ? [{ path: "annotation", type: "annotation", data: { value: data } }] : []
  }

  const pageMatch = /^\/?page\[(\d+)\](?:\s+(text))?$/iu.exec(s)
  if (pageMatch) {
    const pageIndex = Math.max(0, Number(pageMatch[1]) - 1)
    if (toolNames.has("read_page_text")) {
      const res = await session.callTool("read_page_text", { pageIndex }, { mode: "immediate" })
      const raw = res.results[0]?.data as { text?: string } | string | undefined
      const text = typeof raw === "string" ? raw : (raw?.text ?? "")
      return [{ path: pageMatch[2] ? `page[${pageIndex + 1}] text` : `/page[${pageIndex + 1}]`, type: pageMatch[2] ? "text" : "page", index: pageIndex + 1, text }]
    }
    return []
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Unsupported PDF selector: "${selector}".`)
}

export async function querySession(
  session: ManagedOfficeSession,
  selector: string,
  overrideBytes?: Uint8Array,
): Promise<QueryResult> {
  if (!selector || typeof selector !== "string") {
    throw new OfficeAgentError("INVALID_PARAMS", 'office/query requires a non-empty "selector" string.')
  }

  if (session.format === "pdf") {
    const matches = await queryPdfViaSession(session, selector)
    return {
      sessionId: session.sessionId,
      format: session.format,
      selector,
      count: matches.length,
      matches,
    }
  }

  const bytes = overrideBytes ?? (await session.toBytes())
  if (!isZipBytes(bytes)) {
    throw new OfficeAgentError("VALIDATION_FAILED", `Session "${session.sessionId}" bytes are not a valid ZIP package.`)
  }
  const entries = await unzipArchive(bytes)
  let matches: QueryMatch[]
  switch (session.format) {
    case "docx":
      matches = queryDocx(entries, selector)
      break
    case "xlsx":
      matches = queryXlsx(entries, selector)
      break
    case "pptx":
      matches = queryPptx(entries, selector)
      break
    case "ofd":
      matches = queryOfd(entries, selector)
      break
    default:
      throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Query not supported for format "${session.format}".`)
  }

  return {
    sessionId: session.sessionId,
    format: session.format,
    selector,
    count: matches.length,
    matches,
  }
}

export async function getSessionItem(
  session: ManagedOfficeSession,
  selector: string,
  overrideBytes?: Uint8Array,
): Promise<GetResult> {
  const res = await querySession(session, selector, overrideBytes)
  const item = res.matches[0] ?? null
  return {
    sessionId: session.sessionId,
    format: session.format,
    selector,
    found: item !== null,
    item,
  }
}

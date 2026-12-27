import type { OfficeFormat } from "@arcships/office-interaction"
import {
  colIndexToLetters,
  parseXlsxSharedStrings,
  parseXlsxSheetCells,
  parseXlsxSheets,
} from "./query-engine"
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

export type ExtractContentFormat = "markdown" | "json" | "text"

export interface ExtractContentResult {
  sessionId: string
  format: ExtractContentFormat
  sourceFormat: OfficeFormat
  contentType: string
  content: unknown
}

function contentTypeFor(format: ExtractContentFormat): string {
  switch (format) {
    case "markdown":
      return "text/markdown"
    case "json":
      return "application/json"
    case "text":
      return "text/plain"
  }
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

function extractDocxData(entries: Map<string, Uint8Array>): {
  blocks: Array<{ type: "heading" | "paragraph" | "table"; level?: number; text?: string; rows?: string[][] }>
} {
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) return { blocks: [] }
  const xml = decodeUtf8(docBytes)
  const bodyMatch = /<w:body(?:\s[^>]*)?>([\s\S]*)<\/w:body>/u.exec(xml)
  const body = bodyMatch ? bodyMatch[1]! : xml
  const blocks: Array<{ type: "heading" | "paragraph" | "table"; level?: number; text?: string; rows?: string[][] }> = []

  // Simple sequential scan for top-level <w:p> and <w:tbl>.
  let pos = 0
  while (pos < body.length) {
    const nextP = body.indexOf("<w:p", pos)
    const nextTbl = body.indexOf("<w:tbl", pos)
    if (nextP === -1 && nextTbl === -1) break
    const isTbl = nextTbl !== -1 && (nextP === -1 || nextTbl < nextP)
    if (isTbl) {
      const end = body.indexOf("</w:tbl>", nextTbl)
      if (end === -1) break
      const tblXml = body.slice(nextTbl, end + 8)
      const rows: string[][] = []
      const trRegex = /<w:tr(?:\s[^>]*)?>([\s\S]*?)<\/w:tr>/gu
      let tr: RegExpExecArray | null
      while ((tr = trRegex.exec(tblXml)) !== null) {
        const row: string[] = []
        const tcRegex = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/gu
        let tc: RegExpExecArray | null
        while ((tc = tcRegex.exec(tr[1] ?? "")) !== null) {
          row.push(extractXmlTagText(tc[1] ?? "", "t").trim())
        }
        rows.push(row)
      }
      blocks.push({ type: "table", rows })
      pos = end + 8
    } else {
      // Ensure this is <w:p> or <w:p ...>, not <w:pPr> or <w:pStyle>
      const after = body[nextP + 4]
      if (after !== ">" && after !== " " && after !== "\t" && after !== "\n" && after !== "\r" && after !== "/") {
        pos = nextP + 4
        continue
      }
      const closeSelf = body.indexOf("/>", nextP)
      const openEnd = body.indexOf(">", nextP)
      if (closeSelf !== -1 && closeSelf === openEnd - 1) {
        pos = openEnd + 1
        continue
      }
      const end = body.indexOf("</w:p>", nextP)
      if (end === -1) break
      const pXml = body.slice(nextP, end + 6)
      const text = extractXmlTagText(pXml, "t").trim()
      const styleMatch = /<w:pStyle\b[^>]*\bw:val="([^"]+)"/u.exec(pXml)
      const headingMatch = styleMatch ? /^Heading(\d*)$/iu.exec(styleMatch[1]!) : null
      if (text) {
        if (headingMatch) {
          const level = headingMatch[1] ? Math.min(6, Math.max(1, Number(headingMatch[1]))) : 1
          blocks.push({ type: "heading", level, text })
        } else {
          blocks.push({ type: "paragraph", text })
        }
      }
      pos = end + 6
    }
  }
  return { blocks }
}

function extractXlsxData(entries: Map<string, Uint8Array>): {
  sheets: Array<{ name: string; rows: Array<Array<string | number | boolean | null>> }>
} {
  const sheets = parseXlsxSheets(entries)
  const sharedStrings = parseXlsxSharedStrings(entries)
  return {
    sheets: sheets.map((s) => {
      const bytes = entries.get(s.part)
      if (!bytes) return { name: s.name, rows: [] }
      const cells = parseXlsxSheetCells(decodeUtf8(bytes), sharedStrings)
      let maxRow = -1
      let maxCol = -1
      for (const cell of cells.values()) {
        if (cell.row > maxRow) maxRow = cell.row
        if (cell.col > maxCol) maxCol = cell.col
      }
      if (maxRow < 0 || maxCol < 0) return { name: s.name, rows: [] }
      const rows: Array<Array<string | number | boolean | null>> = []
      for (let r = 0; r <= maxRow; r += 1) {
        const row: Array<string | number | boolean | null> = []
        for (let c = 0; c <= maxCol; c += 1) {
          const ref = `${colIndexToLetters(c)}${r + 1}`
          row.push(cells.get(ref)?.value ?? null)
        }
        rows.push(row)
      }
      return { name: s.name, rows }
    }),
  }
}

function extractPptxData(entries: Map<string, Uint8Array>): {
  slides: Array<{ index: number; text: string[]; notes?: string }>
} {
  const presBytes = entries.get("ppt/presentation.xml")
  const relsBytes = entries.get("ppt/_rels/presentation.xml.rels")
  const slidePaths: string[] = []
  if (presBytes && relsBytes) {
    const presXml = decodeUtf8(presBytes)
    const relsMap = new Map<string, string>()
    const relRegex = /<(?:\w+:)?Relationship\b([^>]*?)\/?\s*>/giu
    let rm: RegExpExecArray | null
    while ((rm = relRegex.exec(decodeUtf8(relsBytes))) !== null) {
      const id = getXmlAttr(rm[1] ?? "", "Id")
      const target = getXmlAttr(rm[1] ?? "", "Target")
      if (id && target) relsMap.set(id, target)
    }
    const sldRegex = /<p:sldId\b([^>]*?)\/?\s*>/gu
    let sm: RegExpExecArray | null
    while ((sm = sldRegex.exec(presXml)) !== null) {
      const rId = getXmlAttr(sm[1] ?? "", "r:id")
      const target = rId ? relsMap.get(rId) : undefined
      if (target) slidePaths.push(normalizeZipPath(resolvePackageRelativePath("ppt", target)))
    }
  } else {
    for (const k of entries.keys()) {
      if (/^ppt\/slides\/slide\d+\.xml$/iu.test(k)) slidePaths.push(k)
    }
    slidePaths.sort()
  }

  return {
    slides: slidePaths.map((part, i) => {
      const bytes = entries.get(part)
      const xml = bytes ? decodeUtf8(bytes) : ""
      const texts: string[] = []
      const pRegex = /<a:p(?:\s[^>]*)?>([\s\S]*?)<\/a:p>/gu
      let pm: RegExpExecArray | null
      while ((pm = pRegex.exec(xml)) !== null) {
        const line = extractXmlTagText(pm[1] ?? "", "t").trim()
        if (line) texts.push(line)
      }
      // Notes
      let notes: string | undefined
      const file = part.split("/").pop() ?? ""
      const relsPart = `${dirnameZip(part)}/_rels/${file}.rels`
      const sRelsBytes = entries.get(relsPart)
      if (sRelsBytes) {
        const relRegex = /<(?:\w+:)?Relationship\b([^>]*?)\/?\s*>/giu
        let rm: RegExpExecArray | null
        while ((rm = relRegex.exec(decodeUtf8(sRelsBytes))) !== null) {
          const target = getXmlAttr(rm[1] ?? "", "Target") ?? ""
          if (target.toLowerCase().includes("notesslide")) {
            const notesPath = normalizeZipPath(resolvePackageRelativePath(dirnameZip(part), target))
            const nBytes = entries.get(notesPath)
            if (nBytes) {
              const t = extractXmlTagText(decodeUtf8(nBytes), "t").trim()
              if (t) notes = t
            }
          }
        }
      }
      return { index: i + 1, text: texts, ...(notes ? { notes } : {}) }
    }),
  }
}

function extractOfdData(entries: Map<string, Uint8Array>): {
  pages: Array<{ index: number; text: string }>
} {
  const ofdBytes = entries.get("OFD.xml")
  const ofdXml = ofdBytes ? decodeUtf8(ofdBytes) : ""
  const docRootMatch = /<(?:\w+:)?DocRoot(?:\s[^>]*)?>\s*([^<]+?)\s*<\/(?:\w+:)?DocRoot>/iu.exec(ofdXml)
  const docRootPath = normalizeZipPath(docRootMatch?.[1] ?? "Doc_0/Document.xml")
  const docDir = dirnameZip(docRootPath)
  const docBytes = entries.get(docRootPath)
  const docXml = docBytes ? decodeUtf8(docBytes) : ""
  const pages: Array<{ index: number; text: string }> = []
  const pageRegex = /<(?:\w+:)?Page\b([^>]*?)\/?\s*>/giu
  let pm: RegExpExecArray | null
  let idx = 0
  while ((pm = pageRegex.exec(docXml)) !== null) {
    idx += 1
    const baseLoc = getXmlAttr(pm[1] ?? "", "BaseLoc")
    if (!baseLoc) continue
    const pagePath = normalizeZipPath(resolvePackageRelativePath(docDir, baseLoc))
    const pBytes = entries.get(pagePath)
    if (!pBytes) continue
    pages.push({ index: idx, text: extractXmlTagText(decodeUtf8(pBytes), "TextCode").trim() })
  }
  return { pages }
}

function formatMarkdownTable(rows: Array<Array<unknown>>): string {
  if (rows.length === 0) return ""
  const normalized = rows.map((row) => row.map((v) => (v === null || v === undefined ? "" : String(v).replace(/\|/gu, "\\|"))))
  const header = normalized[0]!
  const lines = [
    `| ${header.join(" | ")} |`,
    `| ${header.map(() => "---").join(" | ")} |`,
    ...normalized.slice(1).map((row) => `| ${row.join(" | ")} |`),
  ]
  return lines.join("\n")
}

export async function extractSessionContent(
  session: ManagedOfficeSession,
  outputFormat: ExtractContentFormat = "markdown",
  overrideBytes?: Uint8Array,
): Promise<ExtractContentResult> {
  const fmt: ExtractContentFormat =
    outputFormat === "json" || outputFormat === "text" ? outputFormat : "markdown"

  if (session.format === "pdf") {
    const toolNames = new Set(session.getAgentTools().map((t) => t.name))
    const pages: Array<{ index: number; text: string }> = []
    if (toolNames.has("read_page_text")) {
      let pageCount = 1
      if (toolNames.has("read_pdf_outline")) {
        try {
          const outlineRes = await session.callTool("read_pdf_outline", {}, { mode: "immediate" })
          const d = outlineRes.results[0]?.data as { pageCount?: number } | undefined
          if (d && typeof d.pageCount === "number" && d.pageCount > 0) pageCount = Math.min(d.pageCount, 50)
        } catch {
          // fallback to page 0
        }
      }
      for (let i = 0; i < pageCount; i += 1) {
        try {
          const res = await session.callTool("read_page_text", { pageIndex: i }, { mode: "immediate" })
          const d = res.results[0]?.data as { text?: string } | string | undefined
          pages.push({ index: i + 1, text: typeof d === "string" ? d : (d?.text ?? "") })
        } catch {
          break
        }
      }
    }
    const content =
      fmt === "json"
        ? { format: "pdf", pages }
        : fmt === "markdown"
          ? pages.map((p) => `## Page ${p.index}\n\n${p.text}`).join("\n\n")
          : pages.map((p) => p.text).join("\n\n")
    return {
      sessionId: session.sessionId,
      format: fmt,
      sourceFormat: "pdf",
      contentType: contentTypeFor(fmt),
      content,
    }
  }

  const bytes = overrideBytes ?? (await session.toBytes())
  if (!isZipBytes(bytes)) {
    const text = decodeUtf8(bytes)
    return {
      sessionId: session.sessionId,
      format: fmt,
      sourceFormat: session.format,
      contentType: contentTypeFor(fmt),
      content: fmt === "json" ? { format: session.format, text } : text,
    }
  }
  const entries = await unzipArchive(bytes)

  if (session.format === "docx") {
    const data = extractDocxData(entries)
    let content: unknown
    if (fmt === "json") {
      content = { format: "docx", blocks: data.blocks }
    } else if (fmt === "markdown") {
      content = data.blocks
        .map((b) => {
          if (b.type === "heading") return `${"#".repeat(b.level ?? 1)} ${b.text ?? ""}`
          if (b.type === "table") return formatMarkdownTable(b.rows ?? [])
          return b.text ?? ""
        })
        .filter(Boolean)
        .join("\n\n")
    } else {
      content = data.blocks
        .map((b) => (b.type === "table" ? (b.rows ?? []).map((r) => r.join("\t")).join("\n") : (b.text ?? "")))
        .filter(Boolean)
        .join("\n")
    }
    return { sessionId: session.sessionId, format: fmt, sourceFormat: "docx", contentType: contentTypeFor(fmt), content }
  }

  if (session.format === "xlsx") {
    const data = extractXlsxData(entries)
    let content: unknown
    if (fmt === "json") {
      content = { format: "xlsx", sheets: data.sheets }
    } else if (fmt === "markdown") {
      content = data.sheets.map((s) => `## ${s.name}\n\n${formatMarkdownTable(s.rows)}`).join("\n\n")
    } else {
      content = data.sheets
        .map((s) => `[${s.name}]\n${s.rows.map((r) => r.map((v) => v ?? "").join("\t")).join("\n")}`)
        .join("\n\n")
    }
    return { sessionId: session.sessionId, format: fmt, sourceFormat: "xlsx", contentType: contentTypeFor(fmt), content }
  }

  if (session.format === "pptx") {
    const data = extractPptxData(entries)
    let content: unknown
    if (fmt === "json") {
      content = { format: "pptx", slides: data.slides }
    } else if (fmt === "markdown") {
      content = data.slides
        .map((s) => {
          const body = s.text.join("\n")
          const notes = s.notes ? `\n\n> Notes: ${s.notes}` : ""
          return `## Slide ${s.index}\n\n${body}${notes}`
        })
        .join("\n\n")
    } else {
      content = data.slides
        .map((s) => `Slide ${s.index}\n${s.text.join("\n")}${s.notes ? `\nNotes: ${s.notes}` : ""}`)
        .join("\n\n")
    }
    return { sessionId: session.sessionId, format: fmt, sourceFormat: "pptx", contentType: contentTypeFor(fmt), content }
  }

  if (session.format === "ofd") {
    const data = extractOfdData(entries)
    let content: unknown
    if (fmt === "json") {
      content = { format: "ofd", pages: data.pages }
    } else if (fmt === "markdown") {
      content = data.pages.map((p) => `## Page ${p.index}\n\n${p.text}`).join("\n\n")
    } else {
      content = data.pages.map((p) => p.text).join("\n\n")
    }
    return { sessionId: session.sessionId, format: fmt, sourceFormat: "ofd", contentType: contentTypeFor(fmt), content }
  }

  return {
    sessionId: session.sessionId,
    format: fmt,
    sourceFormat: session.format,
    contentType: contentTypeFor(fmt),
    content: fmt === "json" ? { format: session.format } : "",
  }
}

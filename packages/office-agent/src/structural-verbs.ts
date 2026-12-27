import type { OfficeEditApplyMode, OfficeFormat } from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"
import { parseXlsxCellRef, parseXlsxSheets } from "./query-engine"
import type { ManagedOfficeSession } from "./runtime"
import {
  decodeUtf8,
  decodeXmlEntities,
  encodeUtf8,
  encodeXmlEntities,
  getXmlAttr,
  isZipBytes,
  replaceArchiveEntry,
  unzipArchive,
} from "./zip-utils"

export type StructuralVerb = "add" | "set" | "remove" | "move" | "swap" | "findReplace"

export interface MutateOp {
  verb: StructuralVerb
  target?: string
  after?: string
  before?: string
  to?: string
  with?: string
  value?: unknown
  node?: {
    type?: string
    text?: string
    style?: string
    level?: number
    [key: string]: unknown
  }
  find?: string
  replace?: string
}

export interface MutateOptions {
  mode?: OfficeEditApplyMode
  author?: string
  readOnly?: boolean
  getBytes?: () => Promise<Uint8Array>
  reloadBytes?: (bytes: Uint8Array) => Promise<string | undefined>
}

export interface MutateResult {
  ok: boolean
  verb: StructuralVerb
  format: OfficeFormat
  detail?: unknown
  revision?: string
}

export interface BatchResult {
  ok: boolean
  rolledBack: boolean
  count?: number
  failedIndex?: number
  error?: string
  errorCode?: string
  results: Array<{ index: number; ok: boolean; verb: string; detail?: unknown; error?: string; errorCode?: string }>
  revision?: string
}

const VALID_VERBS = new Set<StructuralVerb>(["add", "set", "remove", "move", "swap", "findReplace"])

function assertValidVerb(verb: unknown): StructuralVerb {
  if (typeof verb !== "string" || !VALID_VERBS.has(verb as StructuralVerb)) {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      `Invalid mutate verb "${String(verb)}". Expected one of: add, set, remove, move, swap, findReplace.`,
    )
  }
  return verb as StructuralVerb
}

function paragraphText(pXml: string): string {
  const parts: string[] = []
  const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gu
  let m: RegExpExecArray | null
  while ((m = tRegex.exec(pXml)) !== null) {
    parts.push(decodeXmlEntities(m[1] ?? ""))
  }
  return parts.join("")
}

interface XmlParagraphSpan {
  index: number // 1-based
  start: number // offset in full document.xml
  end: number // offset in full document.xml
  xml: string
  text: string
}

function findDocxParagraphSpans(docXml: string): XmlParagraphSpan[] {
  const bodyMatch = /<w:body(?:\s[^>]*)?>/u.exec(docXml)
  const bodyStart = bodyMatch ? bodyMatch.index + bodyMatch[0].length : 0
  const bodyEndIdx = docXml.lastIndexOf("</w:body>")
  const bodyEnd = bodyEndIdx >= 0 ? bodyEndIdx : docXml.length

  const spans: XmlParagraphSpan[] = []
  // Match top-level <w:p> inside <w:body> (skipping nested <w:p> inside <w:tbl>)
  let cursor = bodyStart
  let tblDepth = 0
  let pIndex = 0
  const tokenRegex = /<(\/?)w:(tbl|p)(?:\s[^>]*)?(\/?)>/gu
  tokenRegex.lastIndex = bodyStart

  let openPStart = -1
  let m: RegExpExecArray | null
  while ((m = tokenRegex.exec(docXml)) !== null && m.index < bodyEnd) {
    const isClose = m[1] === "/"
    const tag = m[2]!
    const isSelfClose = m[3] === "/"
    if (tag === "tbl") {
      if (!isSelfClose) {
        tblDepth += isClose ? -1 : 1
        if (tblDepth < 0) tblDepth = 0
      }
      continue
    }
    if (tblDepth > 0) continue
    if (isSelfClose) {
      pIndex += 1
      spans.push({
        index: pIndex,
        start: m.index,
        end: m.index + m[0].length,
        xml: m[0],
        text: "",
      })
    } else if (!isClose) {
      openPStart = m.index
    } else if (openPStart >= 0) {
      pIndex += 1
      const end = m.index + m[0].length
      const xml = docXml.slice(openPStart, end)
      spans.push({
        index: pIndex,
        start: openPStart,
        end,
        xml,
        text: paragraphText(xml),
      })
      openPStart = -1
    }
    cursor = m.index + m[0].length
    void cursor
  }
  return spans
}

function buildDocxParagraphXml(node: NonNullable<MutateOp["node"]>): string {
  const text = typeof node.text === "string" ? node.text : ""
  const escaped = encodeXmlEntities(text)
  const needsPreserve = /^\s|\s$|\s{2}/u.test(text)
  const tTag = needsPreserve ? `<w:t xml:space="preserve">${escaped}</w:t>` : `<w:t>${escaped}</w:t>`
  let styleVal = typeof node.style === "string" ? node.style : undefined
  if (!styleVal && node.type === "heading") {
    const lvl = typeof node.level === "number" && node.level >= 1 && node.level <= 6 ? Math.floor(node.level) : 1
    styleVal = `Heading${lvl}`
  }
  const pPr = styleVal ? `<w:pPr><w:pStyle w:val="${encodeXmlEntities(styleVal)}"/></w:pPr>` : ""
  return `<w:p>${pPr}<w:r>${tTag}</w:r></w:p>`
}

function resolveDocxAnchor(spans: readonly XmlParagraphSpan[], anchor: string): XmlParagraphSpan | undefined {
  const trimmed = anchor.trim()
  if (trimmed.startsWith("find:")) {
    const needle = trimmed.slice(5).toLowerCase()
    return spans.find((s) => s.text.toLowerCase().includes(needle))
  }
  const pMatch = /^\/?body\/p\[(\d+)\]$/iu.exec(trimmed)
  if (pMatch) {
    const target = Number(pMatch[1])
    return spans.find((s) => s.index === target)
  }
  const containsMatch = /^p:contains\(([\s\S]*)\)$/iu.exec(trimmed)
  if (containsMatch) {
    const needle = containsMatch[1]!.trim().replace(/^["']|["']$/gu, "").toLowerCase()
    return spans.find((s) => s.text.toLowerCase().includes(needle))
  }
  return undefined
}

async function mutateDocx(
  session: ManagedOfficeSession,
  op: MutateOp,
  options: MutateOptions,
): Promise<MutateResult> {
  const bytes = await (options.getBytes ? options.getBytes() : session.toBytes())
  const entries = await unzipArchive(bytes)
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) {
    throw new OfficeAgentError("VALIDATION_FAILED", "DOCX archive is missing word/document.xml.")
  }
  const docXml = decodeUtf8(docBytes)
  const spans = findDocxParagraphSpans(docXml)
  let nextXml = docXml
  let detail: unknown

  switch (op.verb) {
    case "add": {
      if (!op.node || typeof op.node !== "object") {
        throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "add" requires a "node" object.')
      }
      const newParaXml = buildDocxParagraphXml(op.node)
      if (op.after) {
        const anchor = resolveDocxAnchor(spans, op.after)
        if (!anchor) {
          throw new OfficeAgentError("INVALID_PARAMS", `Anchor "${op.after}" not found in DOCX document.`)
        }
        nextXml = docXml.slice(0, anchor.end) + newParaXml + docXml.slice(anchor.end)
        detail = { insertedAfterParagraph: anchor.index, text: op.node.text ?? "" }
      } else if (op.before) {
        const anchor = resolveDocxAnchor(spans, op.before)
        if (!anchor) {
          throw new OfficeAgentError("INVALID_PARAMS", `Anchor "${op.before}" not found in DOCX document.`)
        }
        nextXml = docXml.slice(0, anchor.start) + newParaXml + docXml.slice(anchor.start)
        detail = { insertedBeforeParagraph: anchor.index, text: op.node.text ?? "" }
      } else {
        const sectIdx = docXml.lastIndexOf("<w:sectPr")
        const bodyCloseIdx = docXml.lastIndexOf("</w:body>")
        const insertAt = sectIdx >= 0 && sectIdx < bodyCloseIdx ? sectIdx : bodyCloseIdx
        if (insertAt < 0) {
          throw new OfficeAgentError("VALIDATION_FAILED", "DOCX document.xml is missing </w:body>.")
        }
        nextXml = docXml.slice(0, insertAt) + newParaXml + docXml.slice(insertAt)
        detail = { appendedParagraph: true, text: op.node.text ?? "" }
      }
      break
    }

    case "set": {
      if (!op.target) throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "set" requires "target".')
      const span = resolveDocxAnchor(spans, op.target)
      if (!span) {
        throw new OfficeAgentError("INVALID_PARAMS", `Target "${op.target}" not found in DOCX document.`)
      }
      const nextText = op.value !== undefined ? String(op.value) : String(op.node?.text ?? "")
      const pPrMatch = /<w:pPr[\s\S]*?<\/w:pPr>/u.exec(span.xml)
      const pPr = pPrMatch ? pPrMatch[0] : ""
      const escaped = encodeXmlEntities(nextText)
      const needsPreserve = /^\s|\s$|\s{2}/u.test(nextText)
      const replacement = `<w:p>${pPr}<w:r><w:t${needsPreserve ? ' xml:space="preserve"' : ""}>${escaped}</w:t></w:r></w:p>`
      nextXml = docXml.slice(0, span.start) + replacement + docXml.slice(span.end)
      detail = { paragraphIndex: span.index, text: nextText }
      break
    }

    case "remove": {
      if (!op.target) throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "remove" requires "target".')
      const span = resolveDocxAnchor(spans, op.target)
      if (!span) {
        throw new OfficeAgentError("INVALID_PARAMS", `Target "${op.target}" not found in DOCX document.`)
      }
      nextXml = docXml.slice(0, span.start) + docXml.slice(span.end)
      detail = { removedParagraph: span.index }
      break
    }

    case "move": {
      if (!op.target) throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "move" requires "target".')
      const src = resolveDocxAnchor(spans, op.target)
      const destExpr = op.after ?? op.before ?? op.to
      if (!src || !destExpr) {
        throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "move" requires valid "target" and "after"/"before"/"to".')
      }
      const dest = resolveDocxAnchor(spans, destExpr)
      if (!dest) {
        throw new OfficeAgentError("INVALID_PARAMS", `Move destination "${destExpr}" not found.`)
      }
      if (src.index === dest.index) {
        return { ok: true, verb: "move", format: "docx", detail: { noop: true } }
      }
      const insertBefore = Boolean(op.before)
      const insertPos = insertBefore ? dest.start : dest.end
      if (src.start < insertPos) {
        nextXml =
          docXml.slice(0, src.start) +
          docXml.slice(src.end, insertPos) +
          src.xml +
          docXml.slice(insertPos)
      } else {
        nextXml =
          docXml.slice(0, insertPos) +
          src.xml +
          docXml.slice(insertPos, src.start) +
          docXml.slice(src.end)
      }
      detail = { movedParagraph: src.index, destination: destExpr }
      break
    }

    case "swap": {
      if (!op.target || !op.with) {
        throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "swap" requires "target" and "with".')
      }
      const a = resolveDocxAnchor(spans, op.target)
      const b = resolveDocxAnchor(spans, op.with)
      if (!a || !b) {
        throw new OfficeAgentError("INVALID_PARAMS", "Swap targets not found in DOCX document.")
      }
      if (a.index === b.index) {
        return { ok: true, verb: "swap", format: "docx", detail: { noop: true } }
      }
      const [first, second] = a.start < b.start ? [a, b] : [b, a]
      nextXml =
        docXml.slice(0, first.start) +
        second.xml +
        docXml.slice(first.end, second.start) +
        first.xml +
        docXml.slice(second.end)
      detail = { swapped: [a.index, b.index] }
      break
    }

    case "findReplace": {
      if (typeof op.find !== "string" || !op.find) {
        throw new OfficeAgentError("INVALID_PARAMS", 'DOCX "findReplace" requires non-empty "find".')
      }
      const replaceStr = typeof op.replace === "string" ? op.replace : ""
      let count = 0
      nextXml = docXml.replace(/<w:t(\s[^>]*)?>([\s\S]*?)<\/w:t>/gu, (full, attrs: string | undefined, rawText: string) => {
        const decoded = decodeXmlEntities(rawText)
        if (!decoded.includes(op.find!)) return full
        const pieces = decoded.split(op.find!)
        count += pieces.length - 1
        return `<w:t${attrs ?? ""}>${encodeXmlEntities(pieces.join(replaceStr))}</w:t>`
      })
      detail = { replacedCount: count, find: op.find, replace: replaceStr }
      break
    }
  }

  const nextBytes = await replaceArchiveEntry(bytes, "word/document.xml", encodeUtf8(nextXml))
  const revision = await options.reloadBytes?.(nextBytes)
  return { ok: true, verb: op.verb, format: "docx", detail, ...(revision ? { revision } : {}) }
}

function updateXlsxCellInXml(sheetXml: string, cellRef: string, rowNum: number, value: unknown): string {
  const upperRef = cellRef.toUpperCase()
  const isFormula = typeof value === "string" && value.startsWith("=")
  let cellXml: string
  if (isFormula) {
    cellXml = `<c r="${upperRef}"><f>${encodeXmlEntities((value as string).slice(1))}</f></c>`
  } else if (typeof value === "number" && Number.isFinite(value)) {
    cellXml = `<c r="${upperRef}"><v>${value}</v></c>`
  } else if (typeof value === "boolean") {
    cellXml = `<c r="${upperRef}" t="b"><v>${value ? 1 : 0}</v></c>`
  } else if (value === null || value === undefined) {
    cellXml = `<c r="${upperRef}"/>`
  } else {
    cellXml = `<c r="${upperRef}" t="inlineStr"><is><t>${encodeXmlEntities(String(value))}</t></is></c>`
  }

  const cellRegex = new RegExp(`<c\\b[^>]*\\br="${upperRef}"[^>]*(?:\\/>|>[\\s\\S]*?<\\/c>)`, "iu")
  if (cellRegex.test(sheetXml)) {
    return sheetXml.replace(cellRegex, cellXml)
  }

  const rowRegex = new RegExp(`(<row\\b[^>]*\\br="${rowNum}"[^>]*>)([\\s\\S]*?)(<\\/row>)`, "iu")
  if (rowRegex.test(sheetXml)) {
    return sheetXml.replace(rowRegex, (_full, open: string, inner: string, close: string) => `${open}${inner}${cellXml}${close}`)
  }

  const sheetDataClose = sheetXml.indexOf("</sheetData>")
  if (sheetDataClose >= 0) {
    const newRow = `<row r="${rowNum}">${cellXml}</row>`
    return sheetXml.slice(0, sheetDataClose) + newRow + sheetXml.slice(sheetDataClose)
  }
  return sheetXml
}

async function mutateXlsx(
  session: ManagedOfficeSession,
  op: MutateOp,
  options: MutateOptions,
): Promise<MutateResult> {
  if (op.verb === "set") {
    if (!op.target) {
      throw new OfficeAgentError("INVALID_PARAMS", 'XLSX "set" requires a "target" cell reference like "Summary!B2".')
    }
    const parsed = parseXlsxCellRef(op.target)
    if (!parsed) {
      throw new OfficeAgentError(
        "INVALID_PARAMS",
        `Invalid XLSX cell reference "${op.target}". Expected format "Sheet!A1".`,
      )
    }

    const bytes = await (options.getBytes ? options.getBytes() : session.toBytes())
    const entries = await unzipArchive(bytes)
    const sheets = parseXlsxSheets(entries)
    const sheet = sheets.find((s) => s.name.toLowerCase() === parsed.sheet.toLowerCase())
    if (!sheet) {
      throw new OfficeAgentError(
        "INVALID_PARAMS",
        `Sheet "${parsed.sheet}" does not exist in workbook.`,
      )
    }

    const toolNames = new Set(session.getAgentTools().map((t) => t.name))
    if (toolNames.has("write_cells")) {
      const res = await session.callTool(
        "write_cells",
        {
          sheet: sheet.name,
          cells: [{ cell: parsed.cellRef, value: op.value }],
        },
        { mode: options.mode ?? "immediate", author: options.author },
      )
      if (!res.applied || res.results.some((r) => !r.ok)) {
        const err = res.results.find((r) => !r.ok)
        throw new OfficeAgentError(
          err?.errorCode ?? res.errorCode ?? "TOOL_FAILED",
          err?.error ?? `Failed to write cell ${op.target}.`,
        )
      }
      return {
        ok: true,
        verb: "set",
        format: "xlsx",
        detail: { sheet: sheet.name, cell: parsed.cellRef, value: op.value },
        revision: res.documentRevision?.revision,
      }
    }

    const sheetBytes = entries.get(sheet.part)
    if (!sheetBytes) {
      throw new OfficeAgentError("VALIDATION_FAILED", `Worksheet XML "${sheet.part}" not found.`)
    }
    const nextSheetXml = updateXlsxCellInXml(decodeUtf8(sheetBytes), parsed.cellRef, parsed.rowNumber, op.value)
    const nextBytes = await replaceArchiveEntry(bytes, sheet.part, encodeUtf8(nextSheetXml))
    const revision = await options.reloadBytes?.(nextBytes)
    return {
      ok: true,
      verb: "set",
      format: "xlsx",
      detail: { sheet: sheet.name, cell: parsed.cellRef, value: op.value },
      ...(revision ? { revision } : {}),
    }
  }

  if (op.verb === "findReplace") {
    if (typeof op.find !== "string" || !op.find) {
      throw new OfficeAgentError("INVALID_PARAMS", 'XLSX "findReplace" requires non-empty "find".')
    }
    const bytes = await (options.getBytes ? options.getBytes() : session.toBytes())
    const entries = await unzipArchive(bytes)
    const ssBytes = entries.get("xl/sharedStrings.xml")
    let nextBytes = bytes
    let count = 0
    if (ssBytes) {
      const replaceStr = typeof op.replace === "string" ? op.replace : ""
      const ssXml = decodeUtf8(ssBytes).replace(/<t(\s[^>]*)?>([\s\S]*?)<\/t>/gu, (full, attrs: string | undefined, raw: string) => {
        const decoded = decodeXmlEntities(raw)
        if (!decoded.includes(op.find!)) return full
        const pieces = decoded.split(op.find!)
        count += pieces.length - 1
        return `<t${attrs ?? ""}>${encodeXmlEntities(pieces.join(replaceStr))}</t>`
      })
      nextBytes = await replaceArchiveEntry(bytes, "xl/sharedStrings.xml", encodeUtf8(ssXml))
    }
    const revision = await options.reloadBytes?.(nextBytes)
    return {
      ok: true,
      verb: "findReplace",
      format: "xlsx",
      detail: { replacedCount: count, find: op.find, replace: op.replace ?? "" },
      ...(revision ? { revision } : {}),
    }
  }

  throw new OfficeAgentError("INVALID_PARAMS", `Verb "${op.verb}" is not yet implemented for XLSX.`)
}

async function mutatePptx(
  session: ManagedOfficeSession,
  op: MutateOp,
  options: MutateOptions,
): Promise<MutateResult> {
  const toolNames = new Set(session.getAgentTools().map((t) => t.name))
  if (op.verb === "findReplace") {
    if (typeof op.find !== "string" || !op.find) {
      throw new OfficeAgentError("INVALID_PARAMS", 'PPTX "findReplace" requires non-empty "find".')
    }
    if (toolNames.has("search_replace_deck")) {
      const res = await session.callTool(
        "search_replace_deck",
        { find: op.find, replace: op.replace ?? "" },
        { mode: options.mode ?? "immediate", author: options.author },
      )
      if (!res.applied) {
        throw new OfficeAgentError(res.errorCode ?? "TOOL_FAILED", res.results[0]?.error ?? "search_replace_deck failed.")
      }
      return { ok: true, verb: "findReplace", format: "pptx", detail: res.results[0]?.data, revision: res.documentRevision?.revision }
    }
    const bytes = await (options.getBytes ? options.getBytes() : session.toBytes())
    const entries = await unzipArchive(bytes)
    let nextBytes = bytes
    let count = 0
    for (const [part, partBytes] of entries) {
      if (!/^ppt\/slides\/slide\d+\.xml$/iu.test(part)) continue
      const xml = decodeUtf8(partBytes)
      const replaced = xml.replace(/<a:t(\s[^>]*)?>([\s\S]*?)<\/a:t>/gu, (full, attrs: string | undefined, raw: string) => {
        const decoded = decodeXmlEntities(raw)
        if (!decoded.includes(op.find!)) return full
        const pieces = decoded.split(op.find!)
        count += pieces.length - 1
        return `<a:t${attrs ?? ""}>${encodeXmlEntities(pieces.join(op.replace ?? ""))}</a:t>`
      })
      if (replaced !== xml) {
        nextBytes = await replaceArchiveEntry(nextBytes, part, encodeUtf8(replaced))
      }
    }
    const revision = await options.reloadBytes?.(nextBytes)
    return { ok: true, verb: "findReplace", format: "pptx", detail: { replacedCount: count }, ...(revision ? { revision } : {}) }
  }

  if (op.verb === "add" && op.target === "slide" && toolNames.has("add_slide")) {
    const res = await session.callTool("add_slide", {}, { mode: options.mode ?? "immediate", author: options.author })
    if (!res.applied) {
      throw new OfficeAgentError(res.errorCode ?? "TOOL_FAILED", res.results[0]?.error ?? "add_slide failed.")
    }
    return { ok: true, verb: "add", format: "pptx", detail: res.results[0]?.data, revision: res.documentRevision?.revision }
  }

  if (op.verb === "remove" && op.target) {
    const m = /^\/?slide\[(\d+)\]$/iu.exec(op.target.trim())
    if (m && toolNames.has("delete_slide")) {
      const slideIndex = Number(m[1]) - 1
      const res = await session.callTool("delete_slide", { slideIndex }, { mode: options.mode ?? "immediate", author: options.author })
      if (!res.applied) {
        throw new OfficeAgentError(res.errorCode ?? "TOOL_FAILED", res.results[0]?.error ?? "delete_slide failed.")
      }
      return { ok: true, verb: "remove", format: "pptx", detail: res.results[0]?.data, revision: res.documentRevision?.revision }
    }
  }

  throw new OfficeAgentError("INVALID_PARAMS", `PPTX mutate verb "${op.verb}" with target "${op.target ?? ""}" is not supported.`)
}

async function mutateOfdOrPdf(
  session: ManagedOfficeSession,
  op: MutateOp,
  options: MutateOptions,
): Promise<MutateResult> {
  const toolNames = new Set(session.getAgentTools().map((t) => t.name))
  if (session.format === "ofd" && op.verb === "findReplace" && toolNames.has("replace_ofd_text_object")) {
    const res = await session.callTool(
      "replace_ofd_text_object",
      { pageIndex: 0, find: op.find, replacement: op.replace ?? "" },
      { mode: options.mode ?? "immediate", author: options.author },
    )
    if (!res.applied) {
      throw new OfficeAgentError(res.errorCode ?? "TOOL_FAILED", res.results[0]?.error ?? "replace_ofd_text_object failed.")
    }
    return { ok: true, verb: op.verb, format: "ofd", detail: res.results[0]?.data, revision: res.documentRevision?.revision }
  }
  throw new OfficeAgentError("INVALID_PARAMS", `Mutate verb "${op.verb}" is not supported for format "${session.format}".`)
}

export async function mutateSession(
  session: ManagedOfficeSession,
  rawOp: MutateOp,
  options: MutateOptions = {},
): Promise<MutateResult> {
  if (options.readOnly) {
    throw new OfficeAgentError("POLICY_DENIED", 'office/mutate is blocked because runtime policy is readOnly.')
  }
  const verb = assertValidVerb(rawOp?.verb)
  const op: MutateOp = { ...rawOp, verb }

  switch (session.format) {
    case "docx":
      return mutateDocx(session, op, options)
    case "xlsx":
      return mutateXlsx(session, op, options)
    case "pptx":
      return mutatePptx(session, op, options)
    case "ofd":
    case "pdf":
      return mutateOfdOrPdf(session, op, options)
    default:
      throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Mutate is not supported for format "${session.format}".`)
  }
}

export async function batchMutateSession(
  session: ManagedOfficeSession,
  ops: readonly MutateOp[],
  options: MutateOptions & { atomic?: boolean } = {},
): Promise<BatchResult> {
  if (options.readOnly) {
    throw new OfficeAgentError("POLICY_DENIED", 'office/batch is blocked because runtime policy is readOnly.')
  }
  if (!Array.isArray(ops)) {
    throw new OfficeAgentError("INVALID_PARAMS", 'office/batch requires an "ops" array.')
  }

  const atomic = options.atomic !== false
  const snapshotBytes =
    atomic && session.format !== "pdf"
      ? await (options.getBytes ? options.getBytes() : session.toBytes())
      : undefined
  const results: BatchResult["results"] = []
  let lastRevision: string | undefined

  for (let i = 0; i < ops.length; i += 1) {
    const op = ops[i]!
    try {
      const res = await mutateSession(session, op, options)
      lastRevision = res.revision ?? lastRevision
      results.push({ index: i, ok: true, verb: res.verb, detail: res.detail })
    } catch (error) {
      const message = error instanceof Error ? error.message : String(error)
      const errorCode = error instanceof OfficeAgentError ? error.code : "TOOL_FAILED"
      results.push({ index: i, ok: false, verb: String(op?.verb ?? ""), error: message, errorCode })

      if (atomic) {
        let rolledBack = false
        if (snapshotBytes && isZipBytes(snapshotBytes) && options.reloadBytes) {
          lastRevision = await options.reloadBytes(snapshotBytes)
          rolledBack = true
        }
        return {
          ok: false,
          rolledBack,
          failedIndex: i,
          error: message,
          errorCode,
          results,
          ...(lastRevision ? { revision: lastRevision } : {}),
        }
      }
      return {
        ok: false,
        rolledBack: false,
        failedIndex: i,
        error: message,
        errorCode,
        results,
        ...(lastRevision ? { revision: lastRevision } : {}),
      }
    }
  }

  return {
    ok: true,
    rolledBack: false,
    count: ops.length,
    results,
    ...(lastRevision ? { revision: lastRevision } : {}),
  }
}

export function extractDocxParagraphAttr(xml: string, attrName: string): string | undefined {
  return getXmlAttr(xml, attrName)
}

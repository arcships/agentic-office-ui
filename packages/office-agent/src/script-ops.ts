/**
 * Pure TypeScript, browser- and Node-safe 4-class embedded script & macro
 * governance (`listScripts`, `readScript`, `stripScripts`).
 *
 * - Class A: Declarative/evaluable (DOCX field codes, Power Query M, XLSX formulas, PPTX `<p:timing>`)
 * - Class B: Embedded plaintext scripts (PDF AcroForm JavaScript `/Names/JavaScript`, `/AA`, `/JS`)
 * - Class C: Binary macros & native components (`vbaProject.bin`, ActiveX, OLE)
 * - Class D: Agent-driven zero-eval batch DSL (see `batch-dsl.ts`)
 *
 * Strictly zero `eval`, zero `new Function`, zero Node builtins.
 */

import { OfficeAgentError } from "./protocol"
import type { V2DocumentFormat } from "./media-ops"
import { assertXmlWellFormed } from "./raw-xml"
import { extractVbaSourcesFromProjectBin, type ExtractedVbaSource } from "./vba-reader"
import {
  crc32,
  decodeUtf8,
  decodeXmlEntities,
  encodeUtf8,
  isPdfBytes,
  isZipBytes,
  normalizeZipPath,
  parseCentralDirectory,
  unzipArchive,
} from "./zip-utils"

export type ScriptClass = "A" | "B" | "C" | "D"

export interface ScriptEntry {
  id: string
  scriptClass: ScriptClass
  kind: string
  part?: string
  handle?: string
  summary: string
  readOnly: true
}

export interface ReadScriptTarget {
  part?: string
  id?: string
}

export interface ReadScriptResult {
  part: string
  scriptClass: ScriptClass
  readOnly: true
  sources: ExtractedVbaSource[] | string
}

export type StripScriptsKind = "vba" | "pdf_js" | "all_executable"

export interface StripScriptsResult {
  bytes: Uint8Array<ArrayBuffer>
  removedParts: string[]
  nextFormat?: V2DocumentFormat
  nextContentType?: string
}

// ---------------------------------------------------------------------------
// Content-Type mappings for macro-enabled -> macro-free conversion
// ---------------------------------------------------------------------------

const MACRO_TO_FREE_CONTENT_TYPE: Readonly<Record<string, { contentType: string; nextFormat: V2DocumentFormat }>> = Object.freeze({
  "application/vnd.ms-excel.sheet.macroEnabled.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml",
    nextFormat: "xlsx",
  },
  "application/vnd.ms-excel.template.macroEnabledTemplate.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml",
    nextFormat: "xlsx",
  },
  "application/vnd.ms-word.document.macroEnabled.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml",
    nextFormat: "docx",
  },
  "application/vnd.ms-word.template.macroEnabledTemplate.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml",
    nextFormat: "docx",
  },
  "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml",
    nextFormat: "pptx",
  },
  "application/vnd.ms-powerpoint.template.macroEnabledTemplate.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml",
    nextFormat: "pptx",
  },
  "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml": {
    contentType: "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml",
    nextFormat: "pptx",
  },
})

// ---------------------------------------------------------------------------
// Byte-preserving ZIP rewriter supporting removals + replacements
// ---------------------------------------------------------------------------

const EOCD_SIGNATURE = 0x06054b50
const CD_SIGNATURE = 0x02014b50
const LOCAL_FILE_SIGNATURE = 0x04034b50
const DATA_DESCRIPTOR_SIGNATURE = 0x08074b50

async function deflateRawIfAvailable(data: Uint8Array): Promise<Uint8Array | null> {
  const Ctor = (
    globalThis as {
      CompressionStream?: new (format: string) => {
        readable: ReadableStream<Uint8Array>
        writable: WritableStream<Uint8Array>
      }
    }
  ).CompressionStream
  if (typeof Ctor !== "function") return null
  const stream = new Ctor("deflate-raw")
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  const buf = new Uint8Array(new ArrayBuffer(data.byteLength))
  buf.set(data)
  const writePromise = writer
    .write(buf)
    .then(() => writer.close())
    .catch((err) => {
      void writer.abort(err)
      throw err
    })
  const chunks: Uint8Array[] = []
  let total = 0
  try {
    while (true) {
      const { value, done } = await reader.read()
      if (done) break
      if (!value || value.byteLength === 0) continue
      chunks.push(value)
      total += value.byteLength
    }
  } finally {
    await writePromise.catch(() => {})
  }
  const out = new Uint8Array(total)
  let off = 0
  for (const c of chunks) {
    out.set(c, off)
    off += c.byteLength
  }
  return out
}

function concatUint8Arrays(chunks: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  let total = 0
  for (const c of chunks) total += c.byteLength
  const out = new Uint8Array(new ArrayBuffer(total))
  let offset = 0
  for (const c of chunks) {
    out.set(c, offset)
    offset += c.byteLength
  }
  return out
}

/**
 * Rewrites a ZIP archive while removing `removeSet` entries and replacing
 * `replacements` entries. Every untouched entry's raw local header and
 * compressed payload bytes are copied verbatim (100% SHA-256 preserved).
 */
async function rewriteZipPreservingUntouched(
  bytes: Uint8Array,
  replacements: Map<string, Uint8Array>,
  removeSet: Set<string>,
): Promise<Uint8Array<ArrayBuffer>> {
  const { entries, commentBytes } = parseCentralDirectory(bytes)
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const bodyChunks: Uint8Array[] = []
  const cdChunks: Uint8Array[] = []
  let localOffset = 0

  for (const entry of entries) {
    const normLower = normalizeZipPath(entry.name).toLowerCase()
    if (removeSet.has(normLower)) {
      continue
    }

    const replacement = replacements.get(normLower)
    if (replacement) {
      const entryCrc = crc32(replacement)
      let method = 0
      let payload: Uint8Array = replacement
      if (replacement.byteLength > 0) {
        const deflated = await deflateRawIfAvailable(replacement)
        if (deflated && deflated.byteLength < replacement.byteLength) {
          method = 8
          payload = deflated
        }
      }
      const flags = (entry.flags & ~0x08) | 0x0800
      const lh = new Uint8Array(30 + entry.rawNameBytes.byteLength)
      const lhView = new DataView(lh.buffer)
      lhView.setUint32(0, LOCAL_FILE_SIGNATURE, true)
      lhView.setUint16(4, 20, true)
      lhView.setUint16(6, flags, true)
      lhView.setUint16(8, method, true)
      lhView.setUint16(10, entry.modTime, true)
      lhView.setUint16(12, entry.modDate, true)
      lhView.setUint32(14, entryCrc >>> 0, true)
      lhView.setUint32(18, payload.byteLength >>> 0, true)
      lhView.setUint32(22, replacement.byteLength >>> 0, true)
      lhView.setUint16(26, entry.rawNameBytes.byteLength, true)
      lhView.setUint16(28, 0, true)
      lh.set(entry.rawNameBytes, 30)

      const cd = new Uint8Array(46 + entry.rawNameBytes.byteLength + entry.commentBytes.byteLength)
      const cdView = new DataView(cd.buffer)
      cdView.setUint32(0, CD_SIGNATURE, true)
      cdView.setUint16(4, 20, true)
      cdView.setUint16(6, 20, true)
      cdView.setUint16(8, flags, true)
      cdView.setUint16(10, method, true)
      cdView.setUint16(12, entry.modTime, true)
      cdView.setUint16(14, entry.modDate, true)
      cdView.setUint32(16, entryCrc >>> 0, true)
      cdView.setUint32(20, payload.byteLength >>> 0, true)
      cdView.setUint32(24, replacement.byteLength >>> 0, true)
      cdView.setUint16(28, entry.rawNameBytes.byteLength, true)
      cdView.setUint16(30, 0, true)
      cdView.setUint16(32, entry.commentBytes.byteLength, true)
      cdView.setUint16(34, 0, true)
      cdView.setUint16(36, entry.internalAttrs, true)
      cdView.setUint32(38, entry.externalAttrs >>> 0, true)
      cdView.setUint32(42, localOffset >>> 0, true)
      cd.set(entry.rawNameBytes, 46)
      cd.set(entry.commentBytes, 46 + entry.rawNameBytes.byteLength)

      bodyChunks.push(lh, payload)
      localOffset += lh.byteLength + payload.byteLength
      cdChunks.push(cd)
    } else {
      const lh = entry.localHeaderOffset
      const lhNameLen = view.getUint16(lh + 26, true)
      const lhExtraLen = view.getUint16(lh + 28, true)
      const dataEnd = lh + 30 + lhNameLen + lhExtraLen + entry.compressedSize
      let descriptorEnd = dataEnd
      if ((entry.flags & 0x08) !== 0) {
        if (dataEnd + 16 <= bytes.byteLength && view.getUint32(dataEnd, true) === DATA_DESCRIPTOR_SIGNATURE) {
          descriptorEnd = dataEnd + 16
        } else if (dataEnd + 12 <= bytes.byteLength) {
          descriptorEnd = dataEnd + 12
        }
      }
      const verbatim = bytes.subarray(lh, descriptorEnd)

      const cd = new Uint8Array(
        46 + entry.rawNameBytes.byteLength + entry.extraBytes.byteLength + entry.commentBytes.byteLength,
      )
      const cdView = new DataView(cd.buffer)
      cdView.setUint32(0, CD_SIGNATURE, true)
      cdView.setUint16(4, 20, true)
      cdView.setUint16(6, 20, true)
      cdView.setUint16(8, entry.flags, true)
      cdView.setUint16(10, entry.method, true)
      cdView.setUint16(12, entry.modTime, true)
      cdView.setUint16(14, entry.modDate, true)
      cdView.setUint32(16, entry.crc32 >>> 0, true)
      cdView.setUint32(20, entry.compressedSize >>> 0, true)
      cdView.setUint32(24, entry.uncompressedSize >>> 0, true)
      cdView.setUint16(28, entry.rawNameBytes.byteLength, true)
      cdView.setUint16(30, entry.extraBytes.byteLength, true)
      cdView.setUint16(32, entry.commentBytes.byteLength, true)
      cdView.setUint16(34, entry.diskNumberStart, true)
      cdView.setUint16(36, entry.internalAttrs, true)
      cdView.setUint32(38, entry.externalAttrs >>> 0, true)
      cdView.setUint32(42, localOffset >>> 0, true)
      cd.set(entry.rawNameBytes, 46)
      cd.set(entry.extraBytes, 46 + entry.rawNameBytes.byteLength)
      cd.set(entry.commentBytes, 46 + entry.rawNameBytes.byteLength + entry.extraBytes.byteLength)

      bodyChunks.push(verbatim)
      localOffset += verbatim.byteLength
      cdChunks.push(cd)
    }
  }

  const cdBytes = concatUint8Arrays(cdChunks)
  const eocd = new Uint8Array(22 + commentBytes.byteLength)
  const eocdView = new DataView(eocd.buffer)
  eocdView.setUint32(0, EOCD_SIGNATURE, true)
  eocdView.setUint16(4, 0, true)
  eocdView.setUint16(6, 0, true)
  eocdView.setUint16(8, cdChunks.length, true)
  eocdView.setUint16(10, cdChunks.length, true)
  eocdView.setUint32(12, cdBytes.byteLength >>> 0, true)
  eocdView.setUint32(16, localOffset >>> 0, true)
  eocdView.setUint16(20, commentBytes.byteLength, true)
  eocd.set(commentBytes, 22)

  return concatUint8Arrays([...bodyChunks, cdBytes, eocd])
}

// ---------------------------------------------------------------------------
// Latin-1 lossless helpers for PDF byte manipulation
// ---------------------------------------------------------------------------

function bytesToLatin1(bytes: Uint8Array): string {
  let out = ""
  const chunkSize = 0x8000
  for (let i = 0; i < bytes.byteLength; i += chunkSize) {
    const end = Math.min(i + chunkSize, bytes.byteLength)
    const slice = bytes.subarray(i, end)
    let chunk = ""
    for (let j = 0; j < slice.byteLength; j += 1) {
      chunk += String.fromCharCode(slice[j]!)
    }
    out += chunk
  }
  return out
}

function latin1ToBytes(str: string): Uint8Array<ArrayBuffer> {
  const out = new Uint8Array(new ArrayBuffer(str.length))
  for (let i = 0; i < str.length; i += 1) {
    out[i] = str.charCodeAt(i) & 0xff
  }
  return out
}

// ---------------------------------------------------------------------------
// PDF JavaScript extraction & stripping
// ---------------------------------------------------------------------------

interface PdfJsSnippet {
  id: string
  kind: "pdf_names_js" | "pdf_widget_js" | "pdf_openaction_js" | "pdf_js"
  source: string
  objectNumber?: number
}

function readPdfLiteralString(pdf: string, startParenIdx: number): { value: string; endIdx: number } {
  let depth = 0
  let value = ""
  let i = startParenIdx
  while (i < pdf.length) {
    const ch = pdf[i]!
    if (ch === "\\") {
      const next = pdf[i + 1]
      if (next === "n") value += "\n"
      else if (next === "r") value += "\r"
      else if (next === "t") value += "\t"
      else if (next !== undefined) value += next
      i += 2
      continue
    }
    if (ch === "(") {
      depth += 1
      if (depth > 1) value += ch
    } else if (ch === ")") {
      depth -= 1
      if (depth === 0) return { value, endIdx: i + 1 }
      value += ch
    } else {
      value += ch
    }
    i += 1
  }
  return { value, endIdx: pdf.length }
}

function readPdfHexString(pdf: string, startAngleIdx: number): { value: string; endIdx: number } {
  const end = pdf.indexOf(">", startAngleIdx + 1)
  if (end === -1) return { value: "", endIdx: pdf.length }
  const hex = pdf.slice(startAngleIdx + 1, end).replace(/\s+/gu, "")
  let out = ""
  for (let i = 0; i + 1 < hex.length; i += 2) {
    const byte = parseInt(hex.slice(i, i + 2), 16)
    if (Number.isFinite(byte)) out += String.fromCharCode(byte)
  }
  return { value: out, endIdx: end + 1 }
}

function extractPdfJsSnippets(pdfText: string): PdfJsSnippet[] {
  const snippets: PdfJsSnippet[] = []
  let idx = 0

  // Walk indirect objects so we can skip binary stream payloads.
  const objRegex = /(\d+)\s+(\d+)\s+obj\b([\s\S]*?)endobj/gu
  let match: RegExpExecArray | null
  while ((match = objRegex.exec(pdfText)) !== null) {
    const objNum = Number(match[1])
    let body = match[3] ?? ""
    const streamPos = body.indexOf("stream")
    if (streamPos !== -1) {
      body = body.slice(0, streamPos)
    }

    const isNamesJs = body.includes("/Names") && body.includes("/JavaScript")
    const isAaJs = body.includes("/AA") && (body.includes("/JavaScript") || body.includes("/JS"))
    const isOpenAction = body.includes("/OpenAction") && (body.includes("/JavaScript") || body.includes("/JS"))

    const jsKeyRegex = /\/JS\s*/gu
    let jsMatch: RegExpExecArray | null
    while ((jsMatch = jsKeyRegex.exec(body)) !== null) {
      const valStart = jsMatch.index + jsMatch[0].length
      const ch = body[valStart]
      let code = ""
      if (ch === "(") {
        code = readPdfLiteralString(body, valStart).value
      } else if (ch === "<" && body[valStart + 1] !== "<") {
        code = readPdfHexString(body, valStart).value
      } else {
        const refMatch = /^(\d+\s+\d+\s+R)/u.exec(body.slice(valStart))
        code = refMatch ? `ref ${refMatch[1]}` : ""
      }
      idx += 1
      snippets.push({
        id: `pdf:js:${idx}`,
        kind: isNamesJs
          ? "pdf_names_js"
          : isAaJs
            ? "pdf_widget_js"
            : isOpenAction
              ? "pdf_openaction_js"
              : "pdf_js",
        source: code || "(JavaScript action)",
        objectNumber: objNum,
      })
    }

    if (snippets.length === 0 && (body.includes("/JavaScript") || isNamesJs)) {
      idx += 1
      snippets.push({
        id: `pdf:js:${idx}`,
        kind: isNamesJs ? "pdf_names_js" : "pdf_js",
        source: "(JavaScript reference)",
        objectNumber: objNum,
      })
    }
  }

  return snippets
}

/**
 * Finds the index just past the matching `>>` for a `<<` starting at `startIdx`.
 */
function findMatchingPdfDictEnd(text: string, startIdx: number): number {
  let depth = 0
  let i = startIdx
  while (i < text.length - 1) {
    const ch = text[i]!
    if (ch === "(") {
      i = readPdfLiteralString(text, i).endIdx
      continue
    }
    if (text[i] === "<" && text[i + 1] === "<") {
      depth += 1
      i += 2
      continue
    }
    if (text[i] === ">" && text[i + 1] === ">") {
      depth -= 1
      i += 2
      if (depth === 0) return i
      continue
    }
    i += 1
  }
  return -1
}

function removePdfKeyDictEntry(dictBody: string, key: string): string {
  let result = dictBody
  const keyRegex = new RegExp(`\\s*${escapeRegex(key)}\\s*<<`, "u")
  while (true) {
    const match = keyRegex.exec(result)
    if (!match) break
    const dictStart = match.index + match[0].length - 2
    const dictEnd = findMatchingPdfDictEnd(result, dictStart)
    if (dictEnd === -1) break
    result = result.slice(0, match.index) + result.slice(dictEnd)
  }
  return result
}

function stripPdfJavaScript(bytes: Uint8Array): { bytes: Uint8Array<ArrayBuffer>; removedParts: string[] } {
  const original = bytesToLatin1(bytes)
  const eol = original.includes("\r\n") ? "\r\n" : "\n"
  const headerEndMatch = /^%PDF-[0-9.]+\r?\n(?:%[^\r\n]*\r?\n)?/u.exec(original)
  const header = headerEndMatch ? headerEndMatch[0] : `%PDF-1.4${eol}`

  const removedParts: string[] = []
  const objects: Array<{ num: number; gen: number; rawBody: string }> = []

  const objRegex = /(\d+)\s+(\d+)\s+obj\r?\n?([\s\S]*?)endobj/gu
  let match: RegExpExecArray | null
  while ((match = objRegex.exec(original)) !== null) {
    const num = Number(match[1])
    const gen = Number(match[2])
    const fullBody = match[3] ?? ""

    // Split dictionary header from binary stream payload (if present).
    const streamIdx = fullBody.indexOf("stream")
    const hasStream = streamIdx !== -1 && /stream\r?\n/u.test(fullBody.slice(streamIdx))
    let dictPart = hasStream ? fullBody.slice(0, streamIdx) : fullBody
    const streamPart = hasStream ? fullBody.slice(streamIdx) : ""

    let modified = false

    // 1. Remove /Names << /JavaScript ... >> (or only the /JavaScript entry inside /Names).
    if (dictPart.includes("/JavaScript")) {
      const namesDictMatch = /\s*\/Names\s*<</u.exec(dictPart)
      if (namesDictMatch && num !== 0) {
        const dStart = namesDictMatch.index + namesDictMatch[0].length - 2
        const dEnd = findMatchingPdfDictEnd(dictPart, dStart)
        if (dEnd !== -1) {
          const inner = dictPart.slice(dStart + 2, dEnd - 2)
          if (inner.includes("/JavaScript")) {
            const strippedInner = inner.replace(/\s*\/JavaScript\s+\d+\s+\d+\s+R/gu, "").trim()
            if (strippedInner.length === 0) {
              dictPart = dictPart.slice(0, namesDictMatch.index) + dictPart.slice(dEnd)
            } else {
              dictPart = dictPart.slice(0, dStart + 2) + ` ${strippedInner} ` + dictPart.slice(dEnd - 2)
            }
            removedParts.push(`pdf:obj${num}:/Names/JavaScript`)
            modified = true
          }
        }
      }
    }

    // 2. Remove /AA << ... >> when it contains /JavaScript or /JS.
    if (dictPart.includes("/AA") && (dictPart.includes("/JavaScript") || dictPart.includes("/JS"))) {
      const next = removePdfKeyDictEntry(dictPart, "/AA")
      if (next !== dictPart) {
        dictPart = next
        removedParts.push(`pdf:obj${num}:/AA`)
        modified = true
      }
    }

    // 3. Remove /OpenAction << ... >> when it contains /JavaScript or /JS.
    if (dictPart.includes("/OpenAction") && (dictPart.includes("/JavaScript") || dictPart.includes("/JS"))) {
      const next = removePdfKeyDictEntry(dictPart, "/OpenAction")
      if (next !== dictPart) {
        dictPart = next
        removedParts.push(`pdf:obj${num}:/OpenAction`)
        modified = true
      }
    }

    // 4. Neutralize standalone JavaScript NameTree / action objects.
    if (dictPart.includes("/JavaScript") || dictPart.includes("/JS")) {
      dictPart = "<< >>"
      removedParts.push(`pdf:obj${num}:/JavaScript`)
      modified = true
    }

    const cleanedBody = modified
      ? `${dictPart.trim()}${eol}${streamPart}`
      : fullBody
    objects.push({ num, gen, rawBody: cleanedBody.trimEnd() + eol })
  }

  // Fallback if PDF lacked standard obj framing.
  if (objects.length === 0) {
    throw new OfficeAgentError("VALIDATION_FAILED", "Could not parse PDF indirect objects for JavaScript stripping.")
  }

  // Extract original Root object number from trailer.
  const rootMatch = /\/Root\s+(\d+\s+\d+\s+R)/u.exec(original)
  const rootRef = rootMatch?.[1] ?? "1 0 R"

  // Rebuild file and compute exact byte offsets for xref.
  const maxObjNum = objects.reduce((max, o) => Math.max(max, o.num), 0)
  const offsets = new Map<number, { offset: number; gen: number }>()
  let rebuilt = header
  for (const obj of objects) {
    offsets.set(obj.num, { offset: rebuilt.length, gen: obj.gen })
    rebuilt += `${obj.num} ${obj.gen} obj${eol}${obj.rawBody}endobj${eol}`
  }

  const xrefOffset = rebuilt.length
  const size = maxObjNum + 1
  rebuilt += `xref${eol}0 ${size}${eol}`
  // Standard PDF xref entry is always 20 bytes: 10-digit offset + ' ' + 5-digit gen + ' ' + 'f'|'n' + 2-byte EOL.
  rebuilt += `0000000000 65535 f \n`
  for (let n = 1; n <= maxObjNum; n += 1) {
    const info = offsets.get(n)
    if (info) {
      rebuilt += `${String(info.offset).padStart(10, "0")} ${String(info.gen).padStart(5, "0")} n \n`
    } else {
      rebuilt += `0000000000 65535 f \n`
    }
  }
  rebuilt += `trailer${eol}<< /Size ${size} /Root ${rootRef} >>${eol}startxref${eol}${xrefOffset}${eol}%%EOF${eol}`

  return {
    bytes: latin1ToBytes(rebuilt),
    removedParts,
  }
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

export async function listScripts(
  bytes: Uint8Array,
  format: V2DocumentFormat,
): Promise<ScriptEntry[]> {
  const items: ScriptEntry[] = []

  // PDF (Class B)
  if (format === "pdf" || isPdfBytes(bytes)) {
    const pdfText = bytesToLatin1(bytes)
    const snippets = extractPdfJsSnippets(pdfText)
    for (const s of snippets) {
      items.push({
        id: s.id,
        scriptClass: "B",
        kind: s.kind,
        part: "pdf",
        summary: s.source,
        readOnly: true,
      })
    }
    return items
  }

  if (!isZipBytes(bytes)) return items
  const entries = await unzipArchive(bytes)
  const paths = Array.from(entries.keys()).map((p) => normalizeZipPath(p)).sort()

  for (const part of paths) {
    const lower = part.toLowerCase()
    const raw = entries.get(part)!

    // Class C: Binary VBA projects, ActiveX, OLE embeddings.
    if (lower.endsWith("vbaproject.bin")) {
      items.push({
        id: `vba:${part}`,
        scriptClass: "C",
        kind: "vba_project",
        part,
        summary: `${part} (${raw.byteLength} bytes, read-only CFBF)`,
        readOnly: true,
      })
      continue
    }
    if (lower.includes("/activex/") || lower.startsWith("activex/")) {
      items.push({
        id: `activex:${part}`,
        scriptClass: "C",
        kind: "activex",
        part,
        summary: `ActiveX control ${part} (${raw.byteLength} bytes)`,
        readOnly: true,
      })
      continue
    }
    if (lower.includes("/embeddings/") || lower.startsWith("embeddings/")) {
      items.push({
        id: `ole:${part}`,
        scriptClass: "C",
        kind: "ole_embedding",
        part,
        summary: `Embedded OLE object ${part} (${raw.byteLength} bytes)`,
        readOnly: true,
      })
      continue
    }

    // Class A: DOCX field codes (<w:instrText>, <w:fldSimple>).
    if (
      (lower === "word/document.xml" || /^word\/(?:header|footer)\d*\.xml$/iu.test(lower) || lower === "word/footnotes.xml") &&
      (format === "docx" || format === "docm" || lower.startsWith("word/"))
    ) {
      const xml = decodeUtf8(raw)
      let fieldIdx = 0
      const instrRegex = /<w:instrText\b[^>]*>([\s\S]*?)<\/w:instrText>/gu
      let m: RegExpExecArray | null
      while ((m = instrRegex.exec(xml)) !== null) {
        const instr = decodeXmlEntities(m[1] ?? "").trim()
        if (!instr) continue
        fieldIdx += 1
        items.push({
          id: `docx:field:${fieldIdx}`,
          scriptClass: "A",
          kind: "docx_field_code",
          part,
          summary: instr,
          readOnly: true,
        })
      }
      const simpleRegex = /<w:fldSimple\b[^>]*\bw:instr\s*=\s*(?:"([^"]*)"|'([^']*)')/gu
      while ((m = simpleRegex.exec(xml)) !== null) {
        const instr = decodeXmlEntities(m[1] ?? m[2] ?? "").trim()
        if (!instr) continue
        fieldIdx += 1
        items.push({
          id: `docx:field:${fieldIdx}`,
          scriptClass: "A",
          kind: "docx_field_code",
          part,
          summary: instr,
          readOnly: true,
        })
      }
      continue
    }

    // Class A: Power Query M inside customXml/*.xml.
    if (lower.startsWith("customxml/") && lower.endsWith(".xml") && !lower.includes("itemprops")) {
      const xml = decodeUtf8(raw)
      if (/PowerQuery|section\s+Section\d+|shared\s+\w+\s*=\s*let/iu.test(xml)) {
        const sharedNames: string[] = []
        const sharedRegex = /shared\s+([A-Za-z0-9_]+)\s*=/gu
        let m: RegExpExecArray | null
        while ((m = sharedRegex.exec(xml)) !== null) {
          sharedNames.push(m[1]!)
        }
        const label = sharedNames.length > 0 ? sharedNames.join(", ") : part
        items.push({
          id: `pq:${part}`,
          scriptClass: "A",
          kind: "power_query_m",
          part,
          summary: `Power Query M: ${label}`,
          readOnly: true,
        })
      }
      continue
    }

    // Class A: XLSX/XLSM sheet formulas.
    if (/^xl\/worksheets\/sheet\d+\.xml$/iu.test(lower)) {
      const xml = decodeUtf8(raw)
      const formulas: string[] = []
      const fRegex = /<f(?:\s[^>]*)?>([\s\S]*?)<\/f>/gu
      let m: RegExpExecArray | null
      while ((m = fRegex.exec(xml)) !== null) {
        const f = decodeXmlEntities(m[1] ?? "").trim()
        if (f) formulas.push(f)
      }
      if (formulas.length > 0) {
        items.push({
          id: `xlsx:formulas:${part}`,
          scriptClass: "A",
          kind: "xlsx_formulas",
          part,
          summary: `${formulas.length} formula(s): ${formulas.slice(0, 5).join("; ")}`,
          readOnly: true,
        })
      }
      continue
    }

    // Class A: PPTX <p:timing> animations/media calls.
    if (/^ppt\/slides\/slide\d+\.xml$/iu.test(lower)) {
      const xml = decodeUtf8(raw)
      if (xml.includes("<p:timing")) {
        const slideNumMatch = /slide(\d+)\.xml$/iu.exec(part)
        const slideIndex = slideNumMatch ? Number(slideNumMatch[1]) - 1 : 0
        const animCount = (xml.match(/<p:animEffect\b/gu) ?? []).length
        const mediaCount = (xml.match(/<p:cMediaNode\b/gu) ?? []).length
        items.push({
          id: `pptx:timing:s${slideIndex}`,
          scriptClass: "A",
          kind: "pptx_timing",
          part,
          handle: `pptx:s${slideIndex}:timing`,
          summary: `Slide ${slideIndex + 1} timing (${animCount} animEffect, ${mediaCount} mediaNode)`,
          readOnly: true,
        })
      }
    }
  }

  return items
}

export async function readScript(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  target: ReadScriptTarget = {},
): Promise<ReadScriptResult> {
  // PDF JavaScript
  if (format === "pdf" || isPdfBytes(bytes)) {
    const snippets = extractPdfJsSnippets(bytesToLatin1(bytes))
    if (snippets.length === 0) {
      throw new OfficeAgentError("INVALID_PARAMS", "SCRIPT_NOT_FOUND: no PDF JavaScript found.", {
        data: { code: "SCRIPT_NOT_FOUND" },
      })
    }
    if (target.id) {
      const hit = snippets.find((s) => s.id === target.id)
      if (!hit) {
        throw new OfficeAgentError("INVALID_PARAMS", `SCRIPT_NOT_FOUND: "${target.id}" not found.`, {
          data: { code: "SCRIPT_NOT_FOUND", id: target.id },
        })
      }
      return { part: "pdf", scriptClass: "B", readOnly: true, sources: hit.source }
    }
    return {
      part: "pdf",
      scriptClass: "B",
      readOnly: true,
      sources: snippets.map((s) => s.source).join("\n"),
    }
  }

  if (!isZipBytes(bytes)) {
    throw new OfficeAgentError("INVALID_PARAMS", "SCRIPT_NOT_FOUND: archive is not a ZIP or PDF.", {
      data: { code: "SCRIPT_NOT_FOUND" },
    })
  }

  const entries = await unzipArchive(bytes)
  let part = target.part ? normalizeZipPath(target.part) : undefined

  if (!part && target.id) {
    if (target.id.startsWith("vba:")) part = target.id.slice(4)
    else if (target.id.startsWith("pq:")) part = target.id.slice(3)
    else if (target.id.startsWith("xlsx:formulas:")) part = target.id.slice("xlsx:formulas:".length)
  }

  if (!part) {
    // Default to any vbaProject.bin if present.
    part = Array.from(entries.keys()).find((k) => k.toLowerCase().endsWith("vbaproject.bin"))
  }

  if (!part || !entries.has(part)) {
    throw new OfficeAgentError("INVALID_PARAMS", `SCRIPT_NOT_FOUND: part "${part ?? target.id ?? ""}" not found.`, {
      data: { code: "SCRIPT_NOT_FOUND", part, id: target.id },
    })
  }

  const raw = entries.get(part)!
  const lower = part.toLowerCase()

  if (lower.endsWith("vbaproject.bin")) {
    const sources = extractVbaSourcesFromProjectBin(raw)
    return {
      part,
      scriptClass: "C",
      readOnly: true,
      sources,
    }
  }

  if (lower.startsWith("customxml/")) {
    return {
      part,
      scriptClass: "A",
      readOnly: true,
      sources: decodeUtf8(raw),
    }
  }

  if (lower.endsWith(".xml")) {
    return {
      part,
      scriptClass: "A",
      readOnly: true,
      sources: decodeUtf8(raw),
    }
  }

  throw new OfficeAgentError("INVALID_PARAMS", `SCRIPT_NOT_FOUND: unsupported script part "${part}".`, {
    data: { code: "SCRIPT_NOT_FOUND", part },
  })
}

export async function stripScripts(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  kind: StripScriptsKind,
): Promise<StripScriptsResult> {
  if (kind !== "vba" && kind !== "pdf_js" && kind !== "all_executable") {
    throw new OfficeAgentError("INVALID_PARAMS", `Unsupported stripScripts kind: "${String(kind)}".`)
  }

  // PDF JavaScript stripping.
  if (format === "pdf" || isPdfBytes(bytes)) {
    if (kind === "vba") {
      throw new OfficeAgentError("FORMAT_UNSUPPORTED", 'stripScripts({ kind: "vba" }) is not supported for PDF.')
    }
    const { bytes: nextBytes, removedParts } = stripPdfJavaScript(bytes)
    return {
      bytes: nextBytes,
      removedParts,
      nextFormat: "pdf",
    }
  }

  if (!isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `stripScripts is not supported for format "${format}".`)
  }
  if (kind === "pdf_js") {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", 'stripScripts({ kind: "pdf_js" }) is only supported for PDF.')
  }

  const entries = await unzipArchive(bytes)
  const removeSet = new Set<string>()
  const removedParts: string[] = []
  const replacements = new Map<string, Uint8Array>()

  for (const part of entries.keys()) {
    const norm = normalizeZipPath(part)
    const lower = norm.toLowerCase()
    const isVbaPart =
      lower.endsWith("vbaproject.bin") ||
      lower.endsWith("vbadata.xml") ||
      lower.endsWith("vbaprojectsignature.bin")
    const isActiveXPart = kind === "all_executable" && (lower.includes("/activex/") || lower.startsWith("activex/"))
    if (isVbaPart || isActiveXPart) {
      removeSet.add(lower)
      removedParts.push(norm)
    }
  }

  // Clean matching relationships from .rels parts.
  for (const [part, raw] of entries) {
    const norm = normalizeZipPath(part)
    const lower = norm.toLowerCase()
    if (!lower.endsWith(".rels") || removeSet.has(lower)) continue
    const xml = decodeUtf8(raw)
    const nextXml = xml.replace(/<Relationship\b[^>]*?\/?>/giu, (relTag) => {
      const lowerTag = relTag.toLowerCase()
      if (
        lowerTag.includes("/vbaproject") ||
        lowerTag.includes("/vbadata") ||
        lowerTag.includes("vbaproject.bin") ||
        lowerTag.includes("vbaprojectsignature") ||
        (kind === "all_executable" && lowerTag.includes("/activex"))
      ) {
        return ""
      }
      return relTag
    })
    if (nextXml !== xml) {
      assertXmlWellFormed(nextXml, norm)
      replacements.set(lower, encodeUtf8(nextXml))
    }
  }

  // Update [Content_Types].xml: remove Overrides for removed parts and convert macroEnabled main type to macro-free.
  let nextFormat: V2DocumentFormat | undefined
  let nextContentType: string | undefined
  const ctRaw = entries.get("[Content_Types].xml")
  if (ctRaw) {
    const ctXml = decodeUtf8(ctRaw)
    let nextCt = ctXml.replace(/<Override\b[^>]*?\/?>/giu, (tag) => {
      const partNameMatch = /\bPartName\s*=\s*(?:"([^"]*)"|'([^']*)')/iu.exec(tag)
      const partName = (partNameMatch?.[1] ?? partNameMatch?.[2] ?? "").replace(/^\/+/u, "").toLowerCase()
      if (partName && removeSet.has(partName)) {
        return ""
      }
      return tag
    })

    for (const [macroType, mapping] of Object.entries(MACRO_TO_FREE_CONTENT_TYPE)) {
      if (nextCt.includes(macroType)) {
        nextCt = nextCt.split(macroType).join(mapping.contentType)
        nextFormat = mapping.nextFormat
        nextContentType = mapping.contentType
      }
    }

    if (nextCt !== ctXml) {
      assertXmlWellFormed(nextCt, "[Content_Types].xml")
      replacements.set("[content_types].xml", encodeUtf8(nextCt))
    }
  }

  const nextBytes = await rewriteZipPreservingUntouched(bytes, replacements, removeSet)
  return {
    bytes: nextBytes,
    removedParts,
    nextFormat,
    nextContentType,
  }
}

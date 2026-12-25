/**
 * Local persistence and classic-xref PDF incremental-update helpers.
 *
 * `@embedpdf/engines@2.14.4` exposes `saveAsCopy(doc)` via
 * `PDFiumExt_SaveAsCopy`, which performs a full document rewrite (no
 * `FPDF_INCREMENTAL` flag). To preserve original PDF bytes and digital
 * signatures (`/ByteRange`) when saving simple annotation additions in
 * `incremental` mode, this module provides a clean classic-xref byte appender
 * that leaves `[0, originalBytes.length)` completely unchanged.
 */

export type PdfSaveMode = "preserve" | "incremental" | "rewrite"

export interface PdfSaveLocalOptions {
  mode?: PdfSaveMode
  signal?: AbortSignal
  fileName?: string
  mimeType?: string
  preferFileSystemAccess?: boolean
  fileHandle?: unknown
}

export interface PdfSaveLocalResult {
  method: "file-system-access" | "download-link" | "headless-noop"
  byteLength: number
  fileName: string
}

interface WritableLike {
  write(data: Uint8Array | ArrayBuffer | Blob): Promise<void>
  close(): Promise<void>
}

interface FileHandleLike {
  name?: string
  createWritable(): Promise<WritableLike>
}

interface SavePickerGlobal {
  showSaveFilePicker?: (options?: {
    suggestedName?: string
    types?: Array<{ description?: string; accept: Record<string, string[]> }>
  }) => Promise<FileHandleLike>
}

function isFileHandleLike(value: unknown): value is FileHandleLike {
  return (
    typeof value === "object" &&
    value !== null &&
    typeof (value as FileHandleLike).createWritable === "function"
  )
}

function toArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
}

function sanitizeSaveFileName(fileName: string | undefined, fallback = "document.pdf"): string {
  const trimmed = fileName?.trim()
  if (!trimmed) return fallback
  return trimmed.toLowerCase().endsWith(".pdf") ? trimmed : `${trimmed}.pdf`
}

/**
 * Persist PDF bytes to the user's local machine via the File System Access API
 * when available, falling back to an `<a download>` Blob URL or a headless
 * no-op in non-DOM environments. Structurally identical to
 * `@arcships/office-interaction`'s `saveBytesToLocal`.
 */
export async function savePdfBytesToLocal(
  bytes: Uint8Array,
  options: PdfSaveLocalOptions = {},
): Promise<PdfSaveLocalResult> {
  if (options.signal?.aborted) {
    if (typeof DOMException !== "undefined") {
      throw new DOMException("PDF save aborted.", "AbortError")
    }
    const error = new Error("PDF save aborted.")
    error.name = "AbortError"
    throw error
  }

  const fileName = sanitizeSaveFileName(options.fileName)
  const mimeType = options.mimeType?.trim() || "application/pdf"
  const preferFsa = options.preferFileSystemAccess !== false

  if (preferFsa) {
    let handle: FileHandleLike | undefined
    if (isFileHandleLike(options.fileHandle)) {
      handle = options.fileHandle
    } else {
      const picker = (globalThis as SavePickerGlobal).showSaveFilePicker
      if (typeof picker === "function") {
        handle = await picker({
          suggestedName: fileName,
          types: [{ description: "PDF Document", accept: { [mimeType]: [".pdf"] } }],
        })
      }
    }
    if (handle) {
      const writable = await handle.createWritable()
      await writable.write(bytes)
      await writable.close()
      return {
        method: "file-system-access",
        byteLength: bytes.byteLength,
        fileName: handle.name ? sanitizeSaveFileName(handle.name, fileName) : fileName,
      }
    }
  }

  const hasDom =
    typeof document !== "undefined" &&
    typeof document.createElement === "function" &&
    typeof URL !== "undefined" &&
    typeof URL.createObjectURL === "function" &&
    typeof Blob !== "undefined"

  if (!hasDom) {
    return {
      method: "headless-noop",
      byteLength: bytes.byteLength,
      fileName,
    }
  }

  const blob = new Blob([toArrayBuffer(bytes)], { type: mimeType })
  const url = URL.createObjectURL(blob)
  try {
    const anchor = document.createElement("a")
    anchor.href = url
    anchor.download = fileName
    anchor.rel = "noopener"
    document.body?.append(anchor)
    anchor.click()
    anchor.remove()
  } finally {
    if (typeof setTimeout === "function") {
      setTimeout(() => {
        try {
          URL.revokeObjectURL(url)
        } catch {
          // Best-effort revocation.
        }
      }, 0)
    } else {
      try {
        URL.revokeObjectURL(url)
      } catch {
        // Best-effort revocation.
      }
    }
  }

  return {
    method: "download-link",
    byteLength: bytes.byteLength,
    fileName,
  }
}

export type IncrementalAnnotationSubtype =
  | "Text"
  | "FreeText"
  | "Highlight"
  | "Underline"
  | "StrikeOut"
  | "Squiggly"
  | "Square"
  | "Circle"
  | "Redact"

export interface IncrementalAnnotationSpec {
  id: string
  pageIndex: number
  subtype: IncrementalAnnotationSubtype
  /** PDF bottom-left page-space rectangle `[llx, lly, urx, ury]`. */
  rect: readonly [number, number, number, number]
  contents?: string
  author?: string
  subject?: string
  /** Normalized RGB components in `[0, 1]`. */
  color?: readonly [number, number, number]
  /** Normalized interior RGB components in `[0, 1]`. */
  interiorColor?: readonly [number, number, number]
  opacity?: number
  /** PDF bottom-left quad points for markup/redact annotations (groups of 8). */
  quadPoints?: readonly number[]
  fontSize?: number
  borderWidth?: number
  overlayText?: string
}

const latin1Decoder = new TextDecoder("latin1")
const latin1Encoder = new TextEncoder()

function asciiBytes(text: string): Uint8Array {
  return latin1Encoder.encode(text)
}

function escapePdfLiteralString(value: string): string {
  return value
    .replace(/\\/g, "\\\\")
    .replace(/\(/g, "\\(")
    .replace(/\)/g, "\\)")
    .replace(/\r/g, "\\r")
    .replace(/\n/g, "\\n")
}

function encodePdfTextString(value: string): string {
  let ascii = true
  for (let i = 0; i < value.length; i++) {
    if (value.charCodeAt(i) > 0x7f) {
      ascii = false
      break
    }
  }
  if (ascii) return `(${escapePdfLiteralString(value)})`
  // UTF-16BE hex string with BOM (ISO 32000-1 §7.9.2.2)
  let hex = "FEFF"
  for (let i = 0; i < value.length; i++) {
    hex += value.charCodeAt(i).toString(16).toUpperCase().padStart(4, "0")
  }
  return `<${hex}>`
}

function formatNum(value: number): string {
  if (!Number.isFinite(value)) return "0"
  const rounded = Math.round(value * 1000) / 1000
  return Number.isInteger(rounded) ? String(rounded) : String(rounded)
}

function rgbToHex(color: readonly [number, number, number]): string {
  return color.map((c) => formatNum(Math.min(1, Math.max(0, c)))).join(" ")
}

/**
 * Detect whether a PDF contains an active `/ByteRange` digital signature
 * dictionary. Full rewrites invalidate these byte ranges.
 */
export function hasPdfByteRangeSignature(bytes: Uint8Array): boolean {
  const text = latin1Decoder.decode(bytes)
  return /\/ByteRange\s*\[\s*\d+\s+\d+\s+\d+\s+\d+\s*\]/.test(text)
}

interface ParsedClassicTrailer {
  prevXrefOffset: number
  size: number
  rootRef: string
  infoRef?: string
  idEntry?: string
}

interface IndirectObjectSpan {
  objNum: number
  genNum: number
  bodyStart: number
  bodyEnd: number
  dictText: string
}

function parseClassicTrailer(text: string): ParsedClassicTrailer | null {
  const startXrefMatch = [...text.matchAll(/startxref\s+(\d+)\s+%%EOF/g)].pop()
  if (!startXrefMatch) return null
  const prevXrefOffset = Number.parseInt(startXrefMatch[1], 10)
  if (!Number.isFinite(prevXrefOffset) || prevXrefOffset < 0 || prevXrefOffset >= text.length) {
    return null
  }
  // Require a classic `xref` table at startxref (compressed /XRef streams need full stream parsing).
  const sliceAtXref = text.slice(prevXrefOffset, Math.min(text.length, prevXrefOffset + 16))
  if (!/^xref\b/.test(sliceAtXref.trimStart())) return null

  const trailerMatch = [...text.slice(prevXrefOffset).matchAll(/trailer\s*<<([\s\S]*?)>>/g)].pop()
  if (!trailerMatch) return null
  const dict = trailerMatch[1]
  const sizeMatch = dict.match(/\/Size\s+(\d+)/)
  const rootMatch = dict.match(/\/Root\s+(\d+\s+\d+\s+R)/)
  if (!sizeMatch || !rootMatch) return null
  const size = Number.parseInt(sizeMatch[1], 10)
  if (!Number.isFinite(size) || size <= 0) return null
  const infoMatch = dict.match(/\/Info\s+(\d+\s+\d+\s+R)/)
  const idMatch = dict.match(/\/ID\s*(\[[\s\S]*?\])/)
  return {
    prevXrefOffset,
    size,
    rootRef: rootMatch[1],
    ...(infoMatch ? { infoRef: infoMatch[1] } : {}),
    ...(idMatch ? { idEntry: idMatch[1] } : {}),
  }
}

function indexLatestIndirectObjects(text: string): Map<number, IndirectObjectSpan> {
  const map = new Map<number, IndirectObjectSpan>()
  const headerRe = /(?:^|[\r\n])(\d+)\s+(\d+)\s+obj\b/g
  let match: RegExpExecArray | null
  while ((match = headerRe.exec(text)) !== null) {
    const objNum = Number.parseInt(match[1], 10)
    const genNum = Number.parseInt(match[2], 10)
    const bodyStart = match.index + match[0].length
    const endObjIdx = text.indexOf("endobj", bodyStart)
    if (endObjIdx === -1) continue
    const dictText = text.slice(bodyStart, endObjIdx)
    map.set(objNum, { objNum, genNum, bodyStart, bodyEnd: endObjIdx, dictText })
  }
  return map
}

function parseObjectRefNum(text: string): number | null {
  const match = text.match(/(\d+)\s+\d+\s+R/)
  return match ? Number.parseInt(match[1], 10) : null
}

function extractKidsRefs(dictText: string): number[] {
  const match = dictText.match(/\/Kids\s*\[([\s\S]*?)\]/)
  if (!match) return []
  const refs: number[] = []
  for (const refMatch of match[1].matchAll(/(\d+)\s+\d+\s+R/g)) {
    refs.push(Number.parseInt(refMatch[1], 10))
  }
  return refs
}

function collectPageObjNums(
  nodeObjNum: number,
  objects: Map<number, IndirectObjectSpan>,
  visited = new Set<number>(),
): number[] | null {
  if (visited.has(nodeObjNum)) return null
  visited.add(nodeObjNum)
  const span = objects.get(nodeObjNum)
  if (!span) return null
  if (/\/Type\s*\/Pages\b/.test(span.dictText)) {
    const kids = extractKidsRefs(span.dictText)
    const result: number[] = []
    for (const kid of kids) {
      const childPages = collectPageObjNums(kid, objects, visited)
      if (!childPages) return null
      result.push(...childPages)
    }
    return result
  }
  if (/\/Type\s*\/Page\b/.test(span.dictText)) {
    return [nodeObjNum]
  }
  return null
}

function buildIncrementalAnnotationDict(spec: IncrementalAnnotationSpec): string {
  const parts: string[] = [
    "/Type /Annot",
    `/Subtype /${spec.subtype}`,
    `/NM ${encodePdfTextString(spec.id)}`,
    `/Rect [${spec.rect.map(formatNum).join(" ")}]`,
    "/F 4",
  ]
  if (spec.contents !== undefined) parts.push(`/Contents ${encodePdfTextString(spec.contents)}`)
  if (spec.author !== undefined) parts.push(`/T ${encodePdfTextString(spec.author)}`)
  if (spec.subject !== undefined) parts.push(`/Subj ${encodePdfTextString(spec.subject)}`)
  if (spec.color) parts.push(`/C [${rgbToHex(spec.color)}]`)
  if (spec.interiorColor) parts.push(`/IC [${rgbToHex(spec.interiorColor)}]`)
  if (spec.opacity !== undefined) parts.push(`/CA ${formatNum(Math.min(1, Math.max(0, spec.opacity)))}`)
  if (spec.borderWidth !== undefined) parts.push(`/BS << /W ${formatNum(Math.max(0, spec.borderWidth))} >>`)
  if (spec.quadPoints && spec.quadPoints.length >= 8) {
    parts.push(`/QuadPoints [${spec.quadPoints.map(formatNum).join(" ")}]`)
  }
  if (spec.subtype === "FreeText") {
    const fontSize = spec.fontSize ?? 12
    const color = spec.color ? rgbToHex(spec.color) : "0 0 0"
    parts.push(`/DA (/Helv ${formatNum(fontSize)} Tf ${color} rg)`)
  }
  if (spec.subtype === "Redact" && spec.overlayText !== undefined) {
    parts.push(`/OverlayText ${encodePdfTextString(spec.overlayText)}`)
  }
  if (spec.subtype === "Text") {
    parts.push("/Name /Comment")
  }
  return `<< ${parts.join(" ")} >>`
}

function patchPageAnnotsDict(pageDictText: string, newAnnotRefs: readonly string[]): string | null {
  const trimmed = pageDictText.trim()
  if (!trimmed.startsWith("<<") || !trimmed.endsWith(">>")) return null
  if (/\/Annots\s*\[/.test(trimmed)) {
    return trimmed.replace(/\/Annots\s*\[([\s\S]*?)\]/, (_whole, inner: string) => {
      const existing = inner.trim()
      const joined = existing ? `${existing} ${newAnnotRefs.join(" ")}` : newAnnotRefs.join(" ")
      return `/Annots [${joined}]`
    })
  }
  // If /Annots is an indirect reference, refuse rather than corrupting shared array refs.
  if (/\/Annots\s+\d+\s+\d+\s+R/.test(trimmed)) return null
  return `${trimmed.slice(0, -2).trimEnd()} /Annots [${newAnnotRefs.join(" ")}] >>`
}

/**
 * Append a standards-compliant classic-xref PDF incremental update containing
 * newly created annotations onto `originalBytes`.
 *
 * Returns `null` when the original document uses compressed cross-reference
 * streams (`/Type /XRef`), indirect `/Annots` arrays, or cannot be parsed
 * safely — callers must never fake an incremental save when `null` is returned.
 */
export function appendPdfIncrementalUpdate(
  originalBytes: Uint8Array,
  annotations: readonly IncrementalAnnotationSpec[],
): Uint8Array | null {
  if (annotations.length === 0) return originalBytes.slice()

  const text = latin1Decoder.decode(originalBytes)
  const trailer = parseClassicTrailer(text)
  if (!trailer) return null

  const objects = indexLatestIndirectObjects(text)
  const rootObjNum = parseObjectRefNum(trailer.rootRef)
  if (rootObjNum === null) return null
  const catalogSpan = objects.get(rootObjNum)
  if (!catalogSpan) return null
  const pagesMatch = catalogSpan.dictText.match(/\/Pages\s+(\d+\s+\d+\s+R)/)
  if (!pagesMatch) return null
  const pagesRootNum = parseObjectRefNum(pagesMatch[1])
  if (pagesRootNum === null) return null
  const pageObjNums = collectPageObjNums(pagesRootNum, objects)
  if (!pageObjNums || pageObjNums.length === 0) return null

  const byPage = new Map<number, IncrementalAnnotationSpec[]>()
  for (const annotation of annotations) {
    if (annotation.pageIndex < 0 || annotation.pageIndex >= pageObjNums.length) return null
    const list = byPage.get(annotation.pageIndex) ?? []
    list.push(annotation)
    byPage.set(annotation.pageIndex, list)
  }

  let nextObjNum = trailer.size
  for (const objNum of objects.keys()) {
    if (objNum >= nextObjNum) nextObjNum = objNum + 1
  }

  const chunks: Uint8Array[] = [originalBytes]
  let cursor = originalBytes.byteLength
  const needsLeadingNewline =
    originalBytes.byteLength > 0 &&
    originalBytes[originalBytes.byteLength - 1] !== 0x0a &&
    originalBytes[originalBytes.byteLength - 1] !== 0x0d
  if (needsLeadingNewline) {
    const nl = asciiBytes("\n")
    chunks.push(nl)
    cursor += nl.byteLength
  }

  const xrefEntries: Array<{ objNum: number; genNum: number; offset: number }> = []
  const pushObject = (objNum: number, genNum: number, dictBody: string): void => {
    xrefEntries.push({ objNum, genNum, offset: cursor })
    const raw = asciiBytes(`${objNum} ${genNum} obj\n${dictBody}\nendobj\n`)
    chunks.push(raw)
    cursor += raw.byteLength
  }

  for (const [pageIndex, pageAnnotations] of byPage.entries()) {
    const pageObjNum = pageObjNums[pageIndex]
    const pageSpan = objects.get(pageObjNum)
    if (!pageSpan) return null
    const newRefs: string[] = []
    for (const annotation of pageAnnotations) {
      const annotObjNum = nextObjNum++
      newRefs.push(`${annotObjNum} 0 R`)
      pushObject(annotObjNum, 0, buildIncrementalAnnotationDict(annotation))
    }
    const updatedPageDict = patchPageAnnotsDict(pageSpan.dictText, newRefs)
    if (!updatedPageDict) return null
    pushObject(pageObjNum, pageSpan.genNum, updatedPageDict)
  }

  xrefEntries.sort((a, b) => a.objNum - b.objNum)

  const xrefOffset = cursor
  let xrefText = "xref\n"
  let i = 0
  while (i < xrefEntries.length) {
    let j = i + 1
    while (j < xrefEntries.length && xrefEntries[j].objNum === xrefEntries[j - 1].objNum + 1) {
      j++
    }
    xrefText += `${xrefEntries[i].objNum} ${j - i}\n`
    for (let k = i; k < j; k++) {
      const entry = xrefEntries[k]
      xrefText += `${String(entry.offset).padStart(10, "0")} ${String(entry.genNum).padStart(5, "0")} n \n`
    }
    i = j
  }

  const trailerParts: string[] = [
    `/Size ${nextObjNum}`,
    `/Root ${trailer.rootRef}`,
    `/Prev ${trailer.prevXrefOffset}`,
  ]
  if (trailer.infoRef) trailerParts.push(`/Info ${trailer.infoRef}`)
  if (trailer.idEntry) trailerParts.push(`/ID ${trailer.idEntry}`)
  xrefText += `trailer\n<< ${trailerParts.join(" ")} >>\nstartxref\n${xrefOffset}\n%%EOF\n`
  const trailerBytes = asciiBytes(xrefText)
  chunks.push(trailerBytes)
  cursor += trailerBytes.byteLength

  const output = new Uint8Array(cursor)
  let writeOffset = 0
  for (const chunk of chunks) {
    output.set(chunk, writeOffset)
    writeOffset += chunk.byteLength
  }
  return output
}

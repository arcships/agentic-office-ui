/**
 * PDF Agent tools & `OfficeEditableSession<"pdf">` implementation.
 *
 * The contract interfaces below are structurally identical to
 * `@arcships/office-interaction`'s `OfficeEditableSession` types so this
 * package compiles standalone and integrates seamlessly once the shared
 * contract lands.
 */

import {
  createOfficeTransactionId,
  validateOfficeAgentToolCall,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentToolParameterSchema,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditApplyMode,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeProposalStatus,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
  type OfficeSaveMode,
} from "@arcships/office-interaction"
import type { PdfAnnotationObject, PdfWidgetAnnoField } from "@embedpdf/models"
import {
  resolveTextRangeRects,
  type PdfAnnotationCreateInput,
  type PdfSaveOptions,
  type PdfSaveResult,
} from "./pdf-mutation-runtime"
import type {
  PdfFormFieldValue,
  PdfRenderAnnotation,
  PdfRenderDocument,
  PdfRenderRect,
  PdfRenderRuntime,
} from "./pdf-render-runtime"
import {
  savePdfBytesToLocal,
  hasPdfByteRangeSignature,
  type PdfSaveLocalOptions,
} from "./pdf-save"
import { readPdfPageLabels } from "./pdf-page-labels"
import {
  pdfPageBaseSignature,
  pdfPageContentSignature,
} from "./pdf-page-signature"
import type { PdfOutlineItem } from "./pdf-outline"
import { pdfNativeObjectType } from "./pdf-native-objects"

export type {
  OfficeAgentErrorCode,
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeDocumentRevision,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
}

export const PDF_AGENT_TOOLS: readonly OfficeAgentToolDefinition[] = [
  {
    name: "read_pdf_outline",
    format: "pdf",
    description: "Read the document bookmark/outline tree.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "read_page_text",
    format: "pdf",
    description: "Extract positioned text content for a single 0-based page index.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "list_annotations",
    format: "pdf",
    description: "List annotations (excluding form widgets) on one page or across the entire document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "list_form_fields",
    format: "pdf",
    description: "List AcroForm fields (widgets) on one page or across the entire document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "highlight_text_range",
    format: "pdf",
    description: "Highlight a text character range or explicit canonical rectangles on a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        charIndex: { type: "number", description: "0-based starting character index." },
        charCount: { type: "number", description: "Number of characters to highlight." },
        rects: { type: "array", description: "Optional explicit canonical rectangles {x,y,width,height}." },
        color: { type: "string", description: "Hex color such as #FFE066." },
        contents: { type: "string", description: "Optional review note attached to the highlight." },
        opacity: { type: "number", description: "Opacity between 0 and 1." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "add_review_comment",
    format: "pdf",
    description: "Place a sticky note / review comment annotation at a canonical point (x, y) or rectangle (rect) on a page. Accepts contents or content.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        x: { type: "number", description: "Canonical X coordinate." },
        y: { type: "number", description: "Canonical Y coordinate." },
        rect: { type: "object", description: "Optional canonical bounding box {x,y,width,height}." },
        contents: { type: "string", description: "Comment text." },
        content: { type: "string", description: "Alias for contents." },
        color: { type: "string", description: "Hex color such as #FCC419." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_free_text",
    format: "pdf",
    description: "Insert a visible FreeText annotation box onto a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        rect: { type: "object", description: "Canonical bounding box {x,y,width,height}." },
        contents: { type: "string", description: "Text to insert." },
        fontSize: { type: "number", description: "Font size in points." },
        fontColor: { type: "string", description: "Text hex color." },
        backgroundColor: { type: "string", description: "Optional background hex color." },
      },
      required: ["pageIndex", "rect", "contents"],
      additionalProperties: false,
    },
  },
  {
    name: "add_shape_annotation",
    format: "pdf",
    description: "Add a square, circle, line, or arrow shape annotation onto a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        shape: { type: "string", description: "square | circle | line | lineArrow" },
        rect: { type: "object", description: "Canonical bounding box {x,y,width,height}." },
        start: { type: "object", description: "Line start point {x,y} for line/lineArrow." },
        end: { type: "object", description: "Line end point {x,y} for line/lineArrow." },
        strokeColor: { type: "string", description: "Stroke hex color." },
        fillColor: { type: "string", description: "Optional interior hex color." },
        strokeWidth: { type: "number", description: "Stroke width in points." },
        contents: { type: "string", description: "Optional shape note." },
      },
      required: ["pageIndex", "shape"],
      additionalProperties: false,
    },
  },
  {
    name: "fill_form_fields",
    format: "pdf",
    description: "Fill one or more AcroForm fields by field name or annotation ID.",
    parameters: {
      type: "object",
      properties: {
        fields: {
          type: "array",
          description: "Array of { fieldName?, annotationId?, pageIndex?, value } entries.",
        },
      },
      required: ["fields"],
      additionalProperties: false,
    },
  },
  {
    name: "mark_redaction",
    format: "pdf",
    description: "Mark a text range or rectangle for redaction (reversible until apply_redactions runs).",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        rect: { type: "object", description: "Optional canonical rectangle {x,y,width,height}." },
        rects: { type: "array", description: "Optional array of canonical rectangles." },
        charIndex: { type: "number", description: "Optional starting character index." },
        charCount: { type: "number", description: "Optional character count." },
        overlayText: { type: "string", description: "Optional overlay text displayed after redaction." },
        content: { type: "string", description: "Optional alias for overlayText." },
        contents: { type: "string", description: "Optional alias for overlayText." },
        color: { type: "string", description: "Fill color after redaction (defaults to #000000)." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_redactions",
    format: "pdf",
    description: "Permanently apply pending redaction annotations on one page or across the document.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index. Omit to apply on all pages." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "read_page_labels",
    format: "pdf",
    description: "Read the PDF /PageLabels display labels for every page in the document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "check_pdf_signatures",
    format: "pdf",
    description: "Inspect digital signature presence (/ByteRange), signature form fields, and page content signatures.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "list_links",
    format: "pdf",
    description: "Extract link annotations (URI and internal destination links) and outline/bookmark links across one page or the whole document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "extract_pages",
    format: "pdf",
    description: "Extract a subset of 0-based pageIndexes into a new standalone PDF byte array and base64 payload.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndexes: {
          type: "array",
          description: "Ordered array of 0-based page indexes to extract.",
        },
      },
      required: ["pageIndexes"],
      additionalProperties: false,
    },
  },
]

const DEFAULT_PDF_AGENT_AUTHOR = "Agent"

const ASYNC_DISPOSE_SYMBOL: symbol = (() => {
  if (typeof Symbol !== "undefined") {
    const candidate: unknown = Reflect.get(Symbol, "asyncDispose")
    if (typeof candidate === "symbol") return candidate
  }
  return Symbol.for("Symbol.asyncDispose")
})()

function createDisposedSessionError(): Error & { code: OfficeAgentErrorCode } {
  const err = new Error("PDF agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode
  }
  err.code = "SESSION_DISPOSED"
  return err
}

function createId(prefix: string): string {
  return createOfficeTransactionId(prefix)
}

export function validatePdfAgentToolCall(
  definition: OfficeAgentToolDefinition,
  call: OfficeAgentToolCall,
): { ok: true } | { ok: false; error: string } {
  const result = validateOfficeAgentToolCall(definition, call)
  if (result.ok) return { ok: true }
  return { ok: false, error: result.errors.join("; ") }
}

function isRectLike(value: unknown): value is PdfRenderRect {
  if (!value || typeof value !== "object") return false
  const r = value as Partial<PdfRenderRect>
  return (
    typeof r.x === "number" && Number.isFinite(r.x) &&
    typeof r.y === "number" && Number.isFinite(r.y) &&
    typeof r.width === "number" && Number.isFinite(r.width) &&
    typeof r.height === "number" && Number.isFinite(r.height)
  )
}

function isPointLike(value: unknown): value is { x: number; y: number } {
  if (!value || typeof value !== "object") return false
  const p = value as { x?: unknown; y?: unknown }
  return (
    typeof p.x === "number" && Number.isFinite(p.x) &&
    typeof p.y === "number" && Number.isFinite(p.y)
  )
}

const PDF_BASE64_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

function bytesToBase64Pure(bytes: Uint8Array): string {
  let out = ""
  const len = bytes.length
  for (let i = 0; i < len; i += 3) {
    const b0 = bytes[i]!
    const hasB1 = i + 1 < len
    const hasB2 = i + 2 < len
    const b1 = hasB1 ? bytes[i + 1]! : 0
    const b2 = hasB2 ? bytes[i + 2]! : 0
    const triple = (b0 << 16) | (b1 << 8) | b2
    out += PDF_BASE64_CHARS[(triple >> 18) & 0x3f]!
    out += PDF_BASE64_CHARS[(triple >> 12) & 0x3f]!
    out += hasB1 ? PDF_BASE64_CHARS[(triple >> 6) & 0x3f]! : "="
    out += hasB2 ? PDF_BASE64_CHARS[triple & 0x3f]! : "="
  }
  return out
}

function bytesToLatin1(bytes: Uint8Array, start = 0, end = bytes.length): string {
  const chunks: string[] = []
  const chunkSize = 0x8000
  for (let i = start; i < end; i += chunkSize) {
    const sliceEnd = Math.min(end, i + chunkSize)
    const codes = new Array<number>(sliceEnd - i)
    for (let j = i; j < sliceEnd; j += 1) {
      codes[j - i] = bytes[j]!
    }
    chunks.push(String.fromCharCode(...codes))
  }
  return chunks.join("")
}

function latin1ToBytes(str: string): Uint8Array {
  const out = new Uint8Array(str.length)
  for (let i = 0; i < str.length; i += 1) {
    out[i] = str.charCodeAt(i) & 0xff
  }
  return out
}

function findAscii(bytes: Uint8Array, needle: string, from = 0): number {
  const nLen = needle.length
  if (nLen === 0) return Math.min(Math.max(0, from), bytes.length)
  const first = needle.charCodeAt(0)
  const limit = bytes.length - nLen
  for (let i = Math.max(0, from); i <= limit; i += 1) {
    if (bytes[i] !== first) continue
    let ok = true
    for (let j = 1; j < nLen; j += 1) {
      if (bytes[i + j] !== needle.charCodeAt(j)) {
        ok = false
        break
      }
    }
    if (ok) return i
  }
  return -1
}

interface ParsedClassicPdfObject {
  objNum: number
  gen: number
  headerText: string
  streamBytes?: Uint8Array
}

function isPdfWhitespace(byte: number | undefined): boolean {
  return byte === 0x00 || byte === 0x09 || byte === 0x0a || byte === 0x0c || byte === 0x0d || byte === 0x20
}

function isPdfTokenBoundary(byte: number | undefined): boolean {
  return byte === undefined || isPdfWhitespace(byte) || byte === 0x3c || byte === 0x3e || byte === 0x2f || byte === 0x5b || byte === 0x5d || byte === 0x28 || byte === 0x29
}

function parseClassicPdfObjects(bytes: Uint8Array): {
  objects: Map<number, ParsedClassicPdfObject>
  rootObjNum?: number
} {
  const objects = new Map<number, ParsedClassicPdfObject>()
  let cursor = 0
  const len = bytes.length

  while (cursor < len) {
    // Skip leading whitespace
    while (cursor < len && isPdfWhitespace(bytes[cursor])) cursor += 1
    // Skip comment lines
    if (bytes[cursor] === 0x25) {
      while (cursor < len && bytes[cursor] !== 0x0a && bytes[cursor] !== 0x0d) cursor += 1
      continue
    }
    // Check if position starts with "<digits> <digits> obj"
    const objStart = cursor
    if (bytes[cursor]! >= 0x30 && bytes[cursor]! <= 0x39) {
      let p = cursor
      while (p < len && bytes[p]! >= 0x30 && bytes[p]! <= 0x39) p += 1
      const objNumStr = bytesToLatin1(bytes, cursor, p)
      const ws1 = p
      while (p < len && isPdfWhitespace(bytes[p])) p += 1
      if (p > ws1 && p < len && bytes[p]! >= 0x30 && bytes[p]! <= 0x39) {
        const genStart = p
        while (p < len && bytes[p]! >= 0x30 && bytes[p]! <= 0x39) p += 1
        const genStr = bytesToLatin1(bytes, genStart, p)
        const ws2 = p
        while (p < len && isPdfWhitespace(bytes[p])) p += 1
        if (
          p > ws2
          && bytes[p] === 0x6f
          && bytes[p + 1] === 0x62
          && bytes[p + 2] === 0x6a
          && isPdfTokenBoundary(bytes[p + 3])
        ) {
          const objNum = Number.parseInt(objNumStr, 10)
          const gen = Number.parseInt(genStr, 10)
          const bodyStart = p + 3
          // Scan to "stream" or "endobj"
          let scan = bodyStart
          let foundEnd = -1
          let streamKeywordAt = -1
          while (scan < len) {
            const b = bytes[scan]
            if (b === 0x73 && bytes[scan + 1] === 0x74 && bytes[scan + 2] === 0x72 && bytes[scan + 3] === 0x65 && bytes[scan + 4] === 0x61 && bytes[scan + 5] === 0x6d) {
              if (isPdfTokenBoundary(bytes[scan - 1]) && (bytes[scan + 6] === 0x0a || bytes[scan + 6] === 0x0d)) {
                streamKeywordAt = scan
                break
              }
            }
            if (b === 0x65 && bytes[scan + 1] === 0x6e && bytes[scan + 2] === 0x64 && bytes[scan + 3] === 0x6f && bytes[scan + 4] === 0x62 && bytes[scan + 5] === 0x6a) {
              if (isPdfTokenBoundary(bytes[scan - 1]) && isPdfTokenBoundary(bytes[scan + 6])) {
                foundEnd = scan
                break
              }
            }
            scan += 1
          }

          if (streamKeywordAt >= 0) {
            const headerText = bytesToLatin1(bytes, bodyStart, streamKeywordAt).trim()
            let dataStart = streamKeywordAt + 6
            if (bytes[dataStart] === 0x0d && bytes[dataStart + 1] === 0x0a) dataStart += 2
            else if (bytes[dataStart] === 0x0a || bytes[dataStart] === 0x0d) dataStart += 1

            // Use literal /Length when available so binary data containing "endstream" is safe.
            const lenMatch = /\/Length\s+(\d+)(?!\s+\d+\s+R)\b/u.exec(headerText)
            let dataEnd = -1
            if (lenMatch) {
              const declared = Number.parseInt(lenMatch[1]!, 10)
              if (Number.isFinite(declared) && declared >= 0 && dataStart + declared <= len) {
                dataEnd = dataStart + declared
              }
            }
            if (dataEnd < 0) {
              const es = findAscii(bytes, "endstream", dataStart)
              if (es >= 0) {
                dataEnd = es
                if (dataEnd > dataStart && bytes[dataEnd - 1] === 0x0a) dataEnd -= 1
                if (dataEnd > dataStart && bytes[dataEnd - 1] === 0x0d) dataEnd -= 1
              }
            }
            if (dataEnd >= dataStart) {
              const endobjAt = findAscii(bytes, "endobj", dataEnd)
              objects.set(objNum, {
                objNum,
                gen,
                headerText,
                streamBytes: bytes.subarray(dataStart, dataEnd),
              })
              cursor = endobjAt >= 0 ? endobjAt + 6 : dataEnd + 9
              continue
            }
          } else if (foundEnd >= 0) {
            objects.set(objNum, {
              objNum,
              gen,
              headerText: bytesToLatin1(bytes, bodyStart, foundEnd).trim(),
            })
            cursor = foundEnd + 6
            continue
          }
        }
      }
    }
    // Advance to next line if not an object definition
    const nextNl = (() => {
      let q = objStart
      while (q < len && bytes[q] !== 0x0a && bytes[q] !== 0x0d) q += 1
      while (q < len && (bytes[q] === 0x0a || bytes[q] === 0x0d)) q += 1
      return q === objStart ? objStart + 1 : q
    })()
    cursor = nextNl
  }

  // Locate /Root from the last trailer dictionary or xref stream
  const fullTail = bytesToLatin1(bytes, Math.max(0, bytes.length - 65536), bytes.length)
  let rootObjNum: number | undefined
  const trailerMatches = [...fullTail.matchAll(/trailer\s*<<([\s\S]*?)>>/gu)]
  for (let i = trailerMatches.length - 1; i >= 0; i -= 1) {
    const m = /\/Root\s+(\d+)\s+\d+\s+R\b/u.exec(trailerMatches[i]![1]!)
    if (m) {
      rootObjNum = Number.parseInt(m[1]!, 10)
      break
    }
  }
  if (rootObjNum === undefined) {
    for (const [objNum, obj] of objects) {
      if (/\/Type\s*\/Catalog\b/u.test(obj.headerText)) {
        rootObjNum = objNum
        break
      }
    }
  }

  return { objects, rootObjNum }
}

function extractBalancedBracketValue(dictText: string, key: string): string | undefined {
  const keyIdx = dictText.indexOf(key)
  if (keyIdx < 0) return undefined
  let i = keyIdx + key.length
  while (i < dictText.length && /\s/u.test(dictText[i]!)) i += 1
  if (i >= dictText.length) return undefined
  const ch = dictText[i]!
  if (ch === "[") {
    let depth = 1
    let j = i + 1
    while (j < dictText.length && depth > 0) {
      if (dictText[j] === "[") depth += 1
      else if (dictText[j] === "]") depth -= 1
      j += 1
    }
    return depth === 0 ? dictText.slice(i, j) : undefined
  }
  if (ch === "<" && dictText[i + 1] === "<") {
    let depth = 1
    let j = i + 2
    while (j + 1 < dictText.length && depth > 0) {
      if (dictText[j] === "<" && dictText[j + 1] === "<") {
        depth += 1
        j += 2
      } else if (dictText[j] === ">" && dictText[j + 1] === ">") {
        depth -= 1
        j += 2
      } else {
        j += 1
      }
    }
    return depth === 0 ? dictText.slice(i, j) : undefined
  }
  const refMatch = /^(\d+\s+\d+\s+R)\b/u.exec(dictText.slice(i))
  if (refMatch) return refMatch[1]
  const numMatch = /^(-?\d+(?:\.\d+)?)\b/u.exec(dictText.slice(i))
  if (numMatch) return numMatch[1]
  return undefined
}

function stripParentEntry(dictText: string): string {
  return dictText.replace(/\/Parent\s+\d+\s+\d+\s+R\b/gu, "")
}

function collectIndirectRefs(text: string): number[] {
  const out: number[] = []
  for (const m of text.matchAll(/\b(\d+)\s+\d+\s+R\b/gu)) {
    out.push(Number.parseInt(m[1]!, 10))
  }
  return out
}

/**
 * Pure-TypeScript classic PDF page subset extractor (zero Vue, zero Node builtins, zero deps).
 * Extracts the ordered 0-based `pageIndexes` from `sourceBytes` into a valid `%PDF-1.4` byte array.
 */
export function extractPdfSubsetPages(
  sourceBytes: Uint8Array,
  pageIndexes: readonly number[],
): { ok: true; bytes: Uint8Array; pageIndexes: number[] } | { ok: false; error: string } {
  if (!Array.isArray(pageIndexes) || pageIndexes.length === 0) {
    return { ok: false, error: "pageIndexes must be a non-empty array of 0-based integers." }
  }
  if (sourceBytes.length < 5 || bytesToLatin1(sourceBytes, 0, 5) !== "%PDF-") {
    return { ok: false, error: "Source bytes do not start with a valid %PDF- header." }
  }

  const { objects, rootObjNum } = parseClassicPdfObjects(sourceBytes)
  if (rootObjNum === undefined || !objects.has(rootObjNum)) {
    return { ok: false, error: "Unable to locate PDF Catalog object (compressed object streams require runtime.extractPages)." }
  }
  const catalog = objects.get(rootObjNum)!
  const pagesRefMatch = /\/Pages\s+(\d+)\s+\d+\s+R\b/u.exec(catalog.headerText)
  if (!pagesRefMatch) {
    return { ok: false, error: "PDF Catalog is missing /Pages reference." }
  }
  const rootPagesObjNum = Number.parseInt(pagesRefMatch[1]!, 10)

  interface PageEntry {
    objNum: number
    inherited: Map<string, string>
  }
  const orderedPages: PageEntry[] = []
  const visitedNodes = new Set<number>()

  const walkPages = (nodeNum: number, inherited: Map<string, string>): void => {
    if (visitedNodes.has(nodeNum)) return
    visitedNodes.add(nodeNum)
    const node = objects.get(nodeNum)
    if (!node) return
    const nextInherited = new Map(inherited)
    for (const key of ["/MediaBox", "/CropBox", "/Resources", "/Rotate"]) {
      const val = extractBalancedBracketValue(node.headerText, key)
      if (val !== undefined) nextInherited.set(key, val)
    }
    const isPagesNode = /\/Type\s*\/Pages\b/u.test(node.headerText)
    const kidsVal = extractBalancedBracketValue(node.headerText, "/Kids")
    if (isPagesNode && kidsVal) {
      for (const kidNum of collectIndirectRefs(kidsVal)) {
        walkPages(kidNum, nextInherited)
      }
      return
    }
    if (/\/Type\s*\/Page\b/u.test(node.headerText)) {
      orderedPages.push({ objNum: nodeNum, inherited })
    }
  }
  walkPages(rootPagesObjNum, new Map())

  if (orderedPages.length === 0) {
    return { ok: false, error: "No extractable /Page objects found in PDF." }
  }

  const normalizedIndexes: number[] = []
  for (const raw of pageIndexes) {
    if (typeof raw !== "number" || !Number.isInteger(raw) || raw < 0 || raw >= orderedPages.length) {
      return { ok: false, error: `Page index ${String(raw)} is out of bounds (0..${orderedPages.length - 1}).` }
    }
    normalizedIndexes.push(raw)
  }

  const selectedEntries = normalizedIndexes.map((idx) => orderedPages[idx]!)
  const includedOrigNums: number[] = []
  const includedSet = new Set<number>()
  const queue: number[] = []

  const enqueueRef = (num: number): void => {
    if (includedSet.has(num) || !objects.has(num)) return
    includedSet.add(num)
    includedOrigNums.push(num)
    queue.push(num)
  }

  for (const entry of selectedEntries) {
    enqueueRef(entry.objNum)
    for (const val of entry.inherited.values()) {
      for (const ref of collectIndirectRefs(val)) enqueueRef(ref)
    }
  }

  while (queue.length > 0) {
    const currNum = queue.shift()!
    const curr = objects.get(currNum)
    if (!curr) continue
    const scanText = stripParentEntry(curr.headerText)
    for (const ref of collectIndirectRefs(scanText)) {
      enqueueRef(ref)
    }
  }

  // Reserve 1 = new Catalog, 2 = new Pages
  const remap = new Map<number, number>()
  let nextNewNum = 3
  for (const orig of includedOrigNums) {
    remap.set(orig, nextNewNum++)
  }

  const rewriteRefs = (text: string): string =>
    text.replace(/\b(\d+)\s+(\d+)\s+R\b/gu, (full, numStr: string) => {
      const mapped = remap.get(Number.parseInt(numStr, 10))
      return mapped !== undefined ? `${mapped} 0 R` : full
    })

  const parts: Uint8Array[] = []
  const offsets: number[] = [0] // index 0 unused (free head)
  let totalBytes = 0

  const pushBytes = (chunk: Uint8Array): void => {
    parts.push(chunk)
    totalBytes += chunk.byteLength
  }
  const pushAscii = (text: string): void => {
    pushBytes(latin1ToBytes(text))
  }

  pushAscii("%PDF-1.4\n")
  pushBytes(new Uint8Array([0x25, 0xe2, 0xe3, 0xcf, 0xd3, 0x0a]))

  // 1 0 obj: Catalog
  offsets[1] = totalBytes
  pushAscii("1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")

  // 2 0 obj: Pages
  const kidsRefs = selectedEntries.map((entry) => `${remap.get(entry.objNum)!} 0 R`).join(" ")
  offsets[2] = totalBytes
  pushAscii(`2 0 obj\n<< /Type /Pages /Count ${selectedEntries.length} /Kids [ ${kidsRefs} ] >>\nendobj\n`)

  const selectedInherited = new Map<number, Map<string, string>>()
  for (const entry of selectedEntries) {
    selectedInherited.set(entry.objNum, entry.inherited)
  }

  for (const origNum of includedOrigNums) {
    const newNum = remap.get(origNum)!
    const obj = objects.get(origNum)!
    let header = obj.headerText

    const inh = selectedInherited.get(origNum)
    if (inh) {
      if (/\/Parent\s+\d+\s+\d+\s+R\b/u.test(header)) {
        header = header.replace(/\/Parent\s+\d+\s+\d+\s+R\b/u, "/Parent 2 0 R")
      } else {
        const closeIdx = header.lastIndexOf(">>")
        if (closeIdx >= 0) header = `${header.slice(0, closeIdx)} /Parent 2 0 R >>${header.slice(closeIdx + 2)}`
      }
      for (const [key, val] of inh) {
        if (!header.includes(key)) {
          const closeIdx = header.lastIndexOf(">>")
          if (closeIdx >= 0) header = `${header.slice(0, closeIdx)} ${key} ${val} >>${header.slice(closeIdx + 2)}`
        }
      }
      header = rewriteRefs(header)
    } else {
      header = rewriteRefs(header)
    }

    offsets[newNum] = totalBytes
    if (obj.streamBytes !== undefined) {
      pushAscii(`${newNum} 0 obj\n${header}\nstream\n`)
      pushBytes(obj.streamBytes)
      pushAscii("\nendstream\nendobj\n")
    } else {
      pushAscii(`${newNum} 0 obj\n${header}\nendobj\n`)
    }
  }

  const xrefOffset = totalBytes
  const size = nextNewNum
  pushAscii(`xref\n0 ${size}\n`)
  pushAscii("0000000000 65535 f \n")
  for (let i = 1; i < size; i += 1) {
    const off = offsets[i] ?? 0
    pushAscii(`${String(off).padStart(10, "0")} 00000 n \n`)
  }
  pushAscii(`trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`)

  const out = new Uint8Array(totalBytes)
  let pos = 0
  for (const chunk of parts) {
    out.set(chunk, pos)
    pos += chunk.byteLength
  }
  return { ok: true, bytes: out, pageIndexes: normalizedIndexes }
}

function collectOutlineLinks(
  items: readonly PdfOutlineItem[],
  out: Array<{ title: string; pageIndex?: number; url?: string }>,
): void {
  for (const item of items) {
    if (item.url || item.pageIndex !== undefined) {
      out.push({
        title: item.title,
        ...(item.pageIndex !== undefined ? { pageIndex: item.pageIndex } : {}),
        ...(item.url !== undefined ? { url: item.url } : {}),
      })
    }
    if (item.children.length > 0) {
      collectOutlineLinks(item.children, out)
    }
  }
}

export interface PdfHistoryEntry {
  label: string
  undo: () => Promise<void> | void
  redo: () => Promise<void> | void
}

export interface PdfAgentSessionHost {
  getRuntime(): PdfRenderRuntime | undefined
  getDocument(): PdfRenderDocument | undefined
  onPageMutated?(pageIndex: number): void | Promise<void>
  fileName?: () => string | undefined
  author?: () => string | undefined
  sourceFormat?: () => string | undefined
  isConvertedFromLegacy?: () => boolean
}

export interface PdfAgentSessionOptions {
  defaultAuthor?: string
  defaultMode?: OfficeEditApplyMode
  fileName?: string
  sourceFormat?: string
  isConvertedFromLegacy?: boolean
  maxHistory?: number
}

export interface PdfEditableSession extends OfficeEditableSession<"pdf"> {
  recordMutation(entry: PdfHistoryEntry): void
  waitForIdle(): Promise<void>
  getProposals(): readonly OfficeEditProposal[]
  getLastSaveResult(): PdfSaveResult | undefined
  saveDocument(options?: PdfSaveOptions): Promise<PdfSaveResult>
  getDocumentRevision(): OfficeDocumentRevision
  dispose(): void
}

/**
 * Create an `OfficeEditableSession<"pdf">` backed by a `PdfRenderRuntime` and
 * an open `PdfRenderDocument`. Supports live `review` proposals (visible
 * PDFium annotations/values reverted cleanly on `rejectProposal` and committed
 * on `acceptProposal`), shared Undo/Redo across human and Agent edits, and
 * binary `toBytes()` / `saveToLocal()` export.
 */
export function createPdfAgentSession(
  host: PdfAgentSessionHost,
  options: PdfAgentSessionOptions = {},
): PdfEditableSession {
  const listeners = new Set<(state: OfficeEditableSessionState) => void>()
  const proposals = new Map<string, OfficeEditProposal>()
  const proposalCommitters = new Map<string, () => Promise<void>>()
  const proposalReverters = new Map<string, () => Promise<void>>()
  const proposalHistoryEntries = new Map<string, PdfHistoryEntry>()
  const undoStack: PdfHistoryEntry[] = []
  const redoStack: PdfHistoryEntry[] = []
  const maxHistory = Math.max(10, options.maxHistory ?? 100)
  const pendingAsync = new Set<Promise<unknown>>()
  let activeMutation: Promise<void> | null = null
  let transactionQueue: Promise<unknown> = Promise.resolve()
  let revisionCounter = 1
  let dirty = false
  let lastSaveResult: PdfSaveResult | undefined
  let disposed = false

  const getDocumentRevision = (): OfficeDocumentRevision => ({
    format: "pdf",
    documentId: host.getDocument()?.id ?? host.fileName?.() ?? options.fileName ?? "pdf-document",
    revision: String(revisionCounter),
  })

  const bumpRevision = (): void => {
    revisionCounter += 1
  }

  const emit = (): void => {
    if (disposed) return
    const snapshot = getState()
    for (const listener of listeners) {
      try {
        listener(snapshot)
      } catch {
        // One listener throwing must not break session state updates.
      }
    }
  }

  const enqueueMutation = (work: () => Promise<void> | void): Promise<void> => {
    const startSyncOrAsync = (): Promise<void> | null => {
      try {
        const result = work()
        if (result && typeof (result as Promise<void>).then === "function") {
          return (result as Promise<void>).catch(() => undefined)
        }
        return null
      } catch {
        return null
      }
    }
    if (!activeMutation) {
      const pending = startSyncOrAsync()
      if (!pending) return Promise.resolve()
      const tracked = pending.finally(() => {
        pendingAsync.delete(tracked)
        if (activeMutation === tracked) activeMutation = null
      })
      activeMutation = tracked
      pendingAsync.add(tracked)
      return tracked
    }
    const chained = activeMutation.then(() => startSyncOrAsync() ?? undefined)
    const tracked = chained.finally(() => {
      pendingAsync.delete(tracked)
      if (activeMutation === tracked) activeMutation = null
    })
    activeMutation = tracked
    pendingAsync.add(tracked)
    return tracked
  }

  const notifyPage = async (pageIndex: number): Promise<void> => {
    if (host.onPageMutated) await host.onPageMutated(pageIndex)
  }

  const requireContext = (): { runtime: PdfRenderRuntime; document: PdfRenderDocument } => {
    const runtime = host.getRuntime()
    const document = host.getDocument()
    if (!runtime || !document) {
      throw new Error("No PDF document is currently loaded.")
    }
    return { runtime, document }
  }

  const pushHistory = (entry: PdfHistoryEntry): void => {
    if (disposed) return
    undoStack.push(entry)
    if (undoStack.length > maxHistory) undoStack.shift()
    redoStack.length = 0
    dirty = true
    bumpRevision()
    emit()
  }

  const resolveSourceFormat = (): string =>
    host.sourceFormat?.() ?? options.sourceFormat ?? "pdf"
  const resolveConvertedFromLegacy = (): boolean =>
    host.isConvertedFromLegacy?.() ?? options.isConvertedFromLegacy ?? false

  const getState = (): OfficeEditableSessionState => {
    const pendingProposals = [...proposals.values()].filter((p) => p.status === "pending")
    return {
      format: "pdf",
      isDirty: dirty,
      canUndo: undoStack.length > 0,
      canRedo: redoStack.length > 0,
      pendingProposals,
      sourceFormat: resolveSourceFormat(),
      defaultExportFormat: "pdf",
      isConvertedFromLegacy: resolveConvertedFromLegacy(),
    }
  }

  const subscribe = (listener: (state: OfficeEditableSessionState) => void): (() => void) => {
    listeners.add(listener)
    return () => { listeners.delete(listener) }
  }

  const recordProposal = (
    batchId: string,
    author: string,
    summary: string,
    metadata: Record<string, unknown>,
    hooks: {
      commit?: () => Promise<void>
      revert?: () => Promise<void>
      historyEntry?: PdfHistoryEntry
    },
    preview?: { beforePreview?: string; afterPreview?: string },
  ): OfficeEditProposal => {
    const id = createId("pdf-prop")
    const proposal: OfficeEditProposal = {
      id,
      batchId,
      format: "pdf",
      status: "pending",
      summary,
      author,
      createdAt: new Date().toISOString(),
      ...(preview?.beforePreview !== undefined ? { beforePreview: preview.beforePreview } : {}),
      ...(preview?.afterPreview !== undefined ? { afterPreview: preview.afterPreview } : {}),
      metadata,
    }
    proposals.set(id, proposal)
    if (hooks.commit) proposalCommitters.set(id, hooks.commit)
    if (hooks.revert) proposalReverters.set(id, hooks.revert)
    if (hooks.historyEntry) proposalHistoryEntries.set(id, hooks.historyEntry)
    return proposal
  }

  const resolveMarkupRects = async (
    runtime: PdfRenderRuntime,
    document: PdfRenderDocument,
    pageIndex: number,
    args: Readonly<Record<string, unknown>>,
  ): Promise<PdfRenderRect[]> => {
    if (Array.isArray(args.rects)) {
      const explicit = args.rects.filter(isRectLike)
      if (explicit.length) return explicit
    }
    if (isRectLike(args.rect)) return [args.rect]
    if (typeof args.charIndex === "number" && typeof args.charCount === "number" && args.charCount > 0) {
      const geometry = await runtime.getPageTextGeometry(document, pageIndex)
      const resolved = resolveTextRangeRects(geometry, args.charIndex, args.charCount)
      if (resolved.length) return resolved
    }
    throw new Error("Provide either explicit rects/rect or a valid charIndex + charCount range.")
  }

  const applyCreatedAnnotation = async (
    runtime: PdfRenderRuntime,
    document: PdfRenderDocument,
    pageIndex: number,
    input: PdfAnnotationCreateInput,
    author: string,
    mode: OfficeEditApplyMode,
    batchId: string,
    summary: string,
  ): Promise<{ annotation: PdfRenderAnnotation; proposal?: OfficeEditProposal }> => {
    if (typeof runtime.createAnnotation !== "function") {
      throw new Error("Current PDF runtime does not support creating annotations.")
    }
    const created = await runtime.createAnnotation(document, pageIndex, input, { author })
    let currentId = created.id
    let savedRaw: PdfAnnotationObject | undefined =
      typeof runtime.getRawAnnotation === "function"
        ? await runtime.getRawAnnotation(document, pageIndex, currentId)
        : undefined
    await notifyPage(pageIndex)

    const removeCurrent = async (): Promise<void> => {
      if (typeof runtime.removeAnnotation !== "function") return
      if (!savedRaw && typeof runtime.getRawAnnotation === "function") {
        savedRaw = await runtime.getRawAnnotation(document, pageIndex, currentId)
      }
      await runtime.removeAnnotation(document, pageIndex, currentId)
      await notifyPage(pageIndex)
    }

    const restoreCurrent = async (): Promise<void> => {
      if (savedRaw && typeof runtime.restoreRawAnnotation === "function") {
        const restored = await runtime.restoreRawAnnotation(document, pageIndex, savedRaw)
        currentId = restored.id
      } else if (typeof runtime.createAnnotation === "function") {
        const recreated = await runtime.createAnnotation(document, pageIndex, { ...input, id: currentId }, { author })
        currentId = recreated.id
      }
      await notifyPage(pageIndex)
    }

    const historyEntry: PdfHistoryEntry = {
      label: summary,
      undo: removeCurrent,
      redo: restoreCurrent,
    }

    if (mode === "review") {
      dirty = true
      const proposal = recordProposal(
        batchId,
        author,
        summary,
        { pageIndex, annotationId: currentId, kind: input.kind },
        {
          revert: removeCurrent,
          historyEntry,
        },
        {
          afterPreview: input.contents ?? `${input.kind} on page ${pageIndex + 1}`,
        },
      )
      return { annotation: created, proposal }
    }
    pushHistory(historyEntry)
    return { annotation: created }
  }

  const executeCall = async (
    call: OfficeAgentToolCall,
    batchId: string,
    mode: OfficeEditApplyMode,
    author: string,
  ): Promise<{ result: OfficeAgentToolCallResult; proposal?: OfficeEditProposal }> => {
    const def = PDF_AGENT_TOOLS.find((tool) => tool.name === call.tool)
    if (!def) {
      return { result: { tool: call.tool, ok: false, error: `Unknown PDF agent tool "${call.tool}".` } }
    }
    const validation = validatePdfAgentToolCall(def, call)
    if (!validation.ok) {
      return { result: { tool: call.tool, ok: false, error: validation.error } }
    }

    const { runtime, document } = requireContext()
    const args = call.args

    switch (call.tool) {
      case "read_pdf_outline": {
        const outline = typeof runtime.getOutline === "function"
          ? await runtime.getOutline(document)
          : []
        return { result: { tool: call.tool, ok: true, data: outline } }
      }
      case "read_page_text": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        if (pageIndex < 0 || pageIndex >= document.pageCount) {
          return { result: { tool: call.tool, ok: false, error: `Page index ${pageIndex} is out of bounds.` } }
        }
        const layer = typeof runtime.getPageTextLayer === "function"
          ? await runtime.getPageTextLayer(document, pageIndex)
          : undefined
        const text = layer ? layer.glyphs.map((g) => g.text).join("") : ""
        return { result: { tool: call.tool, ok: true, data: { pageIndex, text, glyphCount: layer?.glyphs.length ?? 0 } } }
      }
      case "list_annotations": {
        if (typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: true, data: [] } }
        }
        const pages = typeof args.pageIndex === "number"
          ? [Math.trunc(args.pageIndex)]
          : Array.from({ length: document.pageCount }, (_, i) => i)
        const items: PdfRenderAnnotation[] = []
        for (const p of pages) {
          if (p < 0 || p >= document.pageCount) continue
          const annots = await runtime.getPageAnnotations(document, p)
          items.push(...annots.filter((a) => a.kind !== "widget"))
        }
        return { result: { tool: call.tool, ok: true, data: items } }
      }
      case "list_form_fields": {
        if (typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: true, data: [] } }
        }
        const pages = typeof args.pageIndex === "number"
          ? [Math.trunc(args.pageIndex)]
          : Array.from({ length: document.pageCount }, (_, i) => i)
        const fields: PdfRenderAnnotation[] = []
        for (const p of pages) {
          if (p < 0 || p >= document.pageCount) continue
          const annots = await runtime.getPageAnnotations(document, p)
          fields.push(...annots.filter((a) => a.kind === "widget"))
        }
        return { result: { tool: call.tool, ok: true, data: fields } }
      }
      case "highlight_text_range": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const rects = await resolveMarkupRects(runtime, document, pageIndex, args)
        const bounds = rects[0]
        const input: PdfAnnotationCreateInput = {
          kind: "highlight",
          rect: bounds,
          segmentRects: rects,
          color: typeof args.color === "string" ? args.color : "#FFE066",
          opacity: typeof args.opacity === "number" ? args.opacity : 0.35,
          ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Highlight on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "add_review_comment": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const contents = typeof args.contents === "string" && args.contents.length > 0
          ? args.contents
          : typeof args.content === "string" && args.content.length > 0
            ? args.content
            : ""
        if (!contents) {
          return { result: { tool: call.tool, ok: false, error: "add_review_comment requires contents or content.", errorCode: "INVALID_PARAMS" } }
        }
        let rect: PdfRenderRect
        if (isRectLike(args.rect)) {
          rect = args.rect
        } else if (typeof args.x === "number" && Number.isFinite(args.x) && typeof args.y === "number" && Number.isFinite(args.y)) {
          rect = { x: args.x, y: args.y, width: 24, height: 24 }
        } else {
          return { result: { tool: call.tool, ok: false, error: "add_review_comment requires rect {x,y,width,height} or x and y coordinates.", errorCode: "INVALID_PARAMS" } }
        }
        const input: PdfAnnotationCreateInput = {
          kind: "text",
          rect,
          contents,
          color: typeof args.color === "string" ? args.color : "#FCC419",
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Comment on page ${pageIndex + 1}: ${contents.slice(0, 48)}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "insert_free_text": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        if (!isRectLike(args.rect)) {
          return { result: { tool: call.tool, ok: false, error: "Invalid rect for insert_free_text." } }
        }
        const contents = args.contents as string
        const input: PdfAnnotationCreateInput = {
          kind: "freeText",
          rect: args.rect,
          contents,
          ...(typeof args.fontSize === "number" ? { fontSize: args.fontSize } : {}),
          ...(typeof args.fontColor === "string" ? { fontColor: args.fontColor } : {}),
          ...(typeof args.backgroundColor === "string" ? { backgroundColor: args.backgroundColor } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Insert text on page ${pageIndex + 1}: ${contents.slice(0, 40)}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "add_shape_annotation": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const shape = args.shape as string
        let input: PdfAnnotationCreateInput
        if (shape === "line" || shape === "lineArrow") {
          if (!isPointLike(args.start) || !isPointLike(args.end)) {
            return { result: { tool: call.tool, ok: false, error: `Shape "${shape}" requires start and end points.` } }
          }
          input = {
            kind: shape,
            rect: {
              x: Math.min(args.start.x, args.end.x),
              y: Math.min(args.start.y, args.end.y),
              width: Math.max(2, Math.abs(args.end.x - args.start.x)),
              height: Math.max(2, Math.abs(args.end.y - args.start.y)),
            },
            start: args.start,
            end: args.end,
            ...(typeof args.strokeColor === "string" ? { strokeColor: args.strokeColor } : {}),
            ...(typeof args.strokeWidth === "number" ? { strokeWidth: args.strokeWidth } : {}),
            ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          }
        } else if (shape === "square" || shape === "circle") {
          if (!isRectLike(args.rect)) {
            return { result: { tool: call.tool, ok: false, error: `Shape "${shape}" requires a valid rect.` } }
          }
          input = {
            kind: shape,
            rect: args.rect,
            ...(typeof args.strokeColor === "string" ? { strokeColor: args.strokeColor } : {}),
            ...(typeof args.fillColor === "string" ? { fillColor: args.fillColor } : {}),
            ...(typeof args.strokeWidth === "number" ? { strokeWidth: args.strokeWidth } : {}),
            ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          }
        } else {
          return { result: { tool: call.tool, ok: false, error: `Unsupported shape "${shape}".` } }
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Add ${shape} on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "fill_form_fields": {
        if (typeof runtime.setFormFieldValue !== "function" || typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: false, error: "Current PDF runtime does not support form writes." } }
        }
        const entries = args.fields as Array<{
          fieldName?: string
          annotationId?: string
          pageIndex?: number
          value: PdfFormFieldValue
        }>
        const updated: PdfRenderAnnotation[] = []
        const rollbacks: Array<() => Promise<void>> = []
        const reapplies: Array<() => Promise<void>> = []
        const previews: string[] = []
        const beforePreviews: string[] = []
        for (const entry of entries) {
          if (!entry || typeof entry !== "object") continue
          const searchPages = typeof entry.pageIndex === "number"
            ? [Math.trunc(entry.pageIndex)]
            : Array.from({ length: document.pageCount }, (_, i) => i)
          let target: PdfRenderAnnotation | undefined
          for (const p of searchPages) {
            const annots = await runtime.getPageAnnotations(document, p)
            target = annots.find((a) =>
              a.kind === "widget" &&
              (entry.annotationId ? a.id === entry.annotationId : a.fieldName === entry.fieldName),
            )
            if (target) break
          }
          if (!target) {
            return {
              result: {
                tool: call.tool,
                ok: false,
                error: `Form field "${entry.fieldName ?? entry.annotationId ?? ""}" was not found.`,
              },
            }
          }
          const pageIndex = target.pageIndex
          const annotId = target.id
          const prevValue: PdfFormFieldValue = target.fieldType === "checkbox"
            ? target.fieldValue === "Yes" || target.fieldValue === "true" || target.fieldValue === "On"
            : (target.fieldValue ?? "")
          const prevRaw = typeof runtime.getRawAnnotation === "function"
            ? await runtime.getRawAnnotation(document, pageIndex, annotId)
            : undefined
          const prevField = prevRaw && "field" in prevRaw ? (prevRaw.field as PdfWidgetAnnoField) : undefined
          const next = await runtime.setFormFieldValue(document, pageIndex, annotId, entry.value)
          await notifyPage(pageIndex)
          updated.push(next)
          beforePreviews.push(`${target.fieldName ?? annotId}=${String(prevValue)}`)
          previews.push(`${target.fieldName ?? annotId}=${String(entry.value)}`)

          rollbacks.push(async () => {
            if (prevField && typeof runtime.setFormFieldState === "function") {
              await runtime.setFormFieldState(document, pageIndex, annotId, prevField)
            } else if (typeof runtime.setFormFieldValue === "function") {
              await runtime.setFormFieldValue(document, pageIndex, annotId, prevValue)
            }
            await notifyPage(pageIndex)
          })
          reapplies.push(async () => {
            if (typeof runtime.setFormFieldValue === "function") {
              await runtime.setFormFieldValue(document, pageIndex, annotId, entry.value)
            }
            await notifyPage(pageIndex)
          })
        }

        const revertAll = async (): Promise<void> => {
          for (const fn of [...rollbacks].reverse()) await fn()
        }
        const reapplyAll = async (): Promise<void> => {
          for (const fn of reapplies) await fn()
        }
        const historyEntry: PdfHistoryEntry = {
          label: `Fill ${updated.length} form field(s)`,
          undo: revertAll,
          redo: reapplyAll,
        }
        if (mode === "review") {
          dirty = true
          const proposal = recordProposal(
            batchId,
            author,
            `Fill ${updated.length} form field(s): ${previews.join(", ")}`,
            { count: updated.length },
            { revert: revertAll, historyEntry },
            { beforePreview: beforePreviews.join(", "), afterPreview: previews.join(", ") },
          )
          return {
            result: { tool: call.tool, ok: true, data: updated, proposalId: proposal.id },
            proposal,
          }
        }
        pushHistory(historyEntry)
        return { result: { tool: call.tool, ok: true, data: updated } }
      }
      case "mark_redaction": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const rects = await resolveMarkupRects(runtime, document, pageIndex, args)
        const overlayText = typeof args.overlayText === "string"
          ? args.overlayText
          : typeof args.contents === "string"
            ? args.contents
            : typeof args.content === "string"
              ? args.content
              : undefined
        const input: PdfAnnotationCreateInput = {
          kind: "redact",
          rect: rects[0],
          segmentRects: rects,
          color: typeof args.color === "string" ? args.color : "#000000",
          ...(overlayText !== undefined ? { overlayText } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Mark redaction on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "apply_redactions": {
        if (typeof runtime.applyRedactions !== "function") {
          return { result: { tool: call.tool, ok: false, error: "Current PDF runtime does not support applying redactions." } }
        }
        const pageIndex = typeof args.pageIndex === "number" ? Math.trunc(args.pageIndex) : undefined
        if (mode === "review") {
          // Never permanently destroy content before explicit acceptance!
          const proposal = recordProposal(
            batchId,
            author,
            pageIndex !== undefined
              ? `Apply redactions on page ${pageIndex + 1}`
              : "Apply all pending redactions",
            { pageIndex, destructive: true },
            {
              commit: async () => {
                const res = await runtime.applyRedactions!(document, pageIndex)
                for (const p of res.appliedPages) await notifyPage(p)
                dirty = true
                emit()
              },
            },
            { afterPreview: "Permanently remove redacted content" },
          )
          return {
            result: { tool: call.tool, ok: true, data: { deferred: true, pageIndex }, proposalId: proposal.id },
            proposal,
          }
        }
        const applied = await runtime.applyRedactions(document, pageIndex)
        for (const p of applied.appliedPages) await notifyPage(p)
        if (applied.appliedPages.length > 0) dirty = true
        emit()
        return { result: { tool: call.tool, ok: true, data: applied } }
      }
      case "read_page_labels": {
        let labels: string[]
        if (typeof runtime.getPageLabels === "function") {
          labels = [...await runtime.getPageLabels(document)]
        } else {
          let bytes: Uint8Array | undefined
          if (typeof runtime.saveDocument === "function") {
            const saved = await runtime.saveDocument(document)
            bytes = saved.bytes
          } else if (typeof runtime.saveAsCopy === "function") {
            bytes = await runtime.saveAsCopy(document)
          }
          labels = bytes
            ? readPdfPageLabels(bytes, document.pageCount)
            : Array.from({ length: document.pageCount }, (_, i) => String(i + 1))
        }
        return {
          result: {
            tool: call.tool,
            ok: true,
            data: { pageCount: document.pageCount, labels },
          },
        }
      }
      case "check_pdf_signatures": {
        let hasByteRangeSignature = Boolean(lastSaveResult?.signed)
        try {
          let bytes: Uint8Array | undefined
          if (typeof runtime.saveDocument === "function") {
            const saved = await runtime.saveDocument(document)
            bytes = saved.bytes
            hasByteRangeSignature = hasByteRangeSignature || saved.signed
          } else if (typeof runtime.saveAsCopy === "function") {
            bytes = await runtime.saveAsCopy(document)
          }
          if (bytes) {
            hasByteRangeSignature = hasByteRangeSignature || hasPdfByteRangeSignature(bytes)
          }
        } catch {
          // Best-effort byte inspection; fall back to annotation/widget scan.
        }

        const signatureFields: Array<{
          id: string
          pageIndex: number
          fieldName?: string
          fieldValue?: string
          readOnly?: boolean
        }> = []
        if (typeof runtime.getPageAnnotations === "function") {
          for (let p = 0; p < document.pageCount; p += 1) {
            const annots = await runtime.getPageAnnotations(document, p)
            for (const a of annots) {
              if (a.kind === "widget" && a.fieldType === "signature") {
                signatureFields.push({
                  id: a.id,
                  pageIndex: a.pageIndex,
                  ...(a.fieldName !== undefined ? { fieldName: a.fieldName } : {}),
                  ...(a.fieldValue !== undefined ? { fieldValue: a.fieldValue } : {}),
                  ...(a.readOnly !== undefined ? { readOnly: a.readOnly } : {}),
                })
              }
            }
          }
        }

        const pageSignatures = document.pages.map((page) => ({
          pageIndex: page.index,
          baseSignature: pdfPageBaseSignature(page),
          contentSignature: pdfPageContentSignature(page),
        }))

        return {
          result: {
            tool: call.tool,
            ok: true,
            data: {
              signed: hasByteRangeSignature || signatureFields.some((f) => Boolean(f.fieldValue)),
              hasByteRangeSignature,
              signatureFieldCount: signatureFields.length,
              signatureFields,
              pageSignatures,
            },
          },
        }
      }
      case "list_links": {
        const links: Array<{
          id: string
          pageIndex: number
          rect: PdfRenderRect
          url?: string
          targetPageIndex?: number
          blocked?: boolean
        }> = []
        if (typeof runtime.getPageAnnotations === "function") {
          const pages = typeof args.pageIndex === "number"
            ? [Math.trunc(args.pageIndex)]
            : Array.from({ length: document.pageCount }, (_, i) => i)
          for (const p of pages) {
            if (p < 0 || p >= document.pageCount) continue
            const annots = await runtime.getPageAnnotations(document, p)
            for (const a of annots) {
              if (pdfNativeObjectType(a) === "link") {
                links.push({
                  id: a.id,
                  pageIndex: a.pageIndex,
                  rect: a.rect,
                  ...(a.url !== undefined ? { url: a.url } : {}),
                  ...(a.targetPageIndex !== undefined ? { targetPageIndex: a.targetPageIndex } : {}),
                  ...(a.blocked !== undefined ? { blocked: a.blocked } : {}),
                })
              }
            }
          }
        }
        const outlineLinks: Array<{ title: string; pageIndex?: number; url?: string }> = []
        if (typeof runtime.getOutline === "function") {
          const outline = await runtime.getOutline(document)
          collectOutlineLinks(outline, outlineLinks)
        }
        return {
          result: {
            tool: call.tool,
            ok: true,
            data: { linkCount: links.length, links, outlineLinks },
          },
        }
      }
      case "extract_pages": {
        const rawIndexes = args.pageIndexes
        if (!Array.isArray(rawIndexes) || rawIndexes.length === 0) {
          return {
            result: {
              tool: call.tool,
              ok: false,
              error: "pageIndexes must be a non-empty array of 0-based page indexes.",
              errorCode: "INVALID_PARAMS",
            },
          }
        }
        const runtimeAny = runtime as unknown as {
          extractPages?: (doc: PdfRenderDocument, pageIndexes: readonly number[]) => Promise<Uint8Array> | Uint8Array
        }
        if (typeof runtimeAny.extractPages === "function") {
          const subset = await runtimeAny.extractPages(document, rawIndexes as number[])
          const bytes = subset instanceof Uint8Array ? subset : new Uint8Array(subset)
          return {
            result: {
              tool: call.tool,
              ok: true,
              data: {
                pageIndexes: [...rawIndexes],
                pageCount: rawIndexes.length,
                bytes,
                base64: bytesToBase64Pure(bytes),
                byteLength: bytes.byteLength,
              },
            },
          }
        }

        let sourceBytes: Uint8Array | undefined
        if (typeof runtime.saveDocument === "function") {
          const saved = await runtime.saveDocument(document)
          sourceBytes = saved.bytes
        } else if (typeof runtime.saveAsCopy === "function") {
          sourceBytes = await runtime.saveAsCopy(document)
        }
        if (!sourceBytes) {
          return {
            result: {
              tool: call.tool,
              ok: false,
              error: "Current PDF runtime does not support exporting document bytes for extract_pages.",
              errorCode: "TOOL_FAILED",
            },
          }
        }

        const extracted = extractPdfSubsetPages(sourceBytes, rawIndexes as number[])
        if (!extracted.ok) {
          return {
            result: {
              tool: call.tool,
              ok: false,
              error: extracted.error,
              errorCode: "TOOL_FAILED",
            },
          }
        }

        return {
          result: {
            tool: call.tool,
            ok: true,
            data: {
              pageIndexes: extracted.pageIndexes,
              pageCount: extracted.pageIndexes.length,
              bytes: extracted.bytes,
              base64: bytesToBase64Pure(extracted.bytes),
              byteLength: extracted.bytes.byteLength,
            },
          },
        }
      }
      default:
        return { result: { tool: call.tool, ok: false, error: `Unhandled tool "${call.tool}".` } }
    }
  }

  const runAgentTransaction = async (
    txn: OfficeAgentTransactionInput,
    txOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> => {
    const batchId = txn.id?.trim() || createId("pdf-batch")
    const mode = txOptions.mode ?? options.defaultMode ?? "review"
    const author = txOptions.author ?? host.author?.() ?? options.defaultAuthor ?? DEFAULT_PDF_AGENT_AUTHOR

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: getDocumentRevision(),
        errorCode: "SESSION_DISPOSED",
      }
    }

    const currentRevision = getDocumentRevision()
    if (txn.expectedRevision !== undefined && txn.expectedRevision !== currentRevision.revision) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: currentRevision,
        errorCode: "REVISION_CONFLICT",
      }
    }

    const results: OfficeAgentToolCallResult[] = []
    const createdProposals: OfficeEditProposal[] = []
    let applied = false

    for (const call of txn.calls) {
      try {
        const { result, proposal } = await executeCall(call, batchId, mode, author)
        results.push(result)
        if (proposal) createdProposals.push(proposal)
        const def = PDF_AGENT_TOOLS.find((t) => t.name === call.tool)
        if (result.ok && def && !def.readOnly) applied = true
      } catch (error) {
        results.push({
          tool: call.tool,
          ok: false,
          error: error instanceof Error ? error.message : String(error),
          errorCode: "TOOL_FAILED",
        })
      }
    }

    if (applied || createdProposals.length > 0) {
      bumpRevision()
    }
    emit()
    const firstErrorCode =
      !applied && createdProposals.length === 0
        ? results.find((r) => !r.ok && r.errorCode)?.errorCode
        : undefined
    return {
      batchId,
      applied,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
      ...(firstErrorCode ? { errorCode: firstErrorCode } : {}),
    }
  }

  const applyAgentTransaction = (
    txn: OfficeAgentTransactionInput,
    txOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> => {
    const task = transactionQueue.then(
      () => runAgentTransaction(txn, txOptions),
      () => runAgentTransaction(txn, txOptions),
    )
    transactionQueue = task.then(
      () => undefined,
      () => undefined,
    )
    return task
  }

  const acceptProposal = (proposalId: string): boolean => {
    if (disposed) return false
    const proposal = proposals.get(proposalId)
    if (!proposal || proposal.status !== "pending") return false
    proposals.set(proposalId, { ...proposal, status: "accepted" })
    const committer = proposalCommitters.get(proposalId)
    const historyEntry = proposalHistoryEntries.get(proposalId)
    proposalCommitters.delete(proposalId)
    proposalReverters.delete(proposalId)
    proposalHistoryEntries.delete(proposalId)
    if (committer) {
      void enqueueMutation(committer)
    }
    if (historyEntry) {
      pushHistory(historyEntry)
    } else {
      dirty = true
      bumpRevision()
      emit()
    }
    return true
  }

  const rejectProposal = (proposalId: string): boolean => {
    if (disposed) return false
    const proposal = proposals.get(proposalId)
    if (!proposal || proposal.status !== "pending") return false
    proposals.set(proposalId, { ...proposal, status: "rejected" })
    const reverter = proposalReverters.get(proposalId)
    proposalCommitters.delete(proposalId)
    proposalReverters.delete(proposalId)
    proposalHistoryEntries.delete(proposalId)
    if (reverter) {
      void enqueueMutation(reverter)
    }
    bumpRevision()
    emit()
    return true
  }

  const acceptAllProposals = (batchId?: string): number => {
    if (disposed) return 0
    let count = 0
    for (const [id, proposal] of proposals.entries()) {
      if (proposal.status !== "pending") continue
      if (batchId && proposal.batchId !== batchId) continue
      if (acceptProposal(id)) count++
    }
    return count
  }

  const rejectAllProposals = (batchId?: string): number => {
    if (disposed) return 0
    const matchingIds: string[] = []
    for (const [id, proposal] of proposals.entries()) {
      if (proposal.status !== "pending") continue
      if (batchId && proposal.batchId !== batchId) continue
      matchingIds.push(id)
    }
    let count = 0
    for (let i = matchingIds.length - 1; i >= 0; i -= 1) {
      if (rejectProposal(matchingIds[i]!)) count++
    }
    return count
  }

  const undo = (): boolean => {
    if (disposed) return false
    const entry = undoStack.pop()
    if (!entry) return false
    redoStack.push(entry)
    void enqueueMutation(() => entry.undo())
    dirty = undoStack.length > 0 || dirty
    bumpRevision()
    emit()
    return true
  }

  const redo = (): boolean => {
    if (disposed) return false
    const entry = redoStack.pop()
    if (!entry) return false
    undoStack.push(entry)
    void enqueueMutation(() => entry.redo())
    dirty = true
    bumpRevision()
    emit()
    return true
  }

  const saveDocument = async (saveOptions: PdfSaveOptions = {}): Promise<PdfSaveResult> => {
    if (disposed) throw createDisposedSessionError()
    await waitForIdle()
    if (disposed) throw createDisposedSessionError()
    const { runtime, document } = requireContext()
    if (typeof runtime.saveDocument === "function") {
      const result = await runtime.saveDocument(document, saveOptions)
      lastSaveResult = result
      return result
    }
    if (typeof runtime.saveAsCopy === "function") {
      const bytes = await runtime.saveAsCopy(document, saveOptions)
      const result: PdfSaveResult = {
        bytes,
        strategy: saveOptions.mode === "rewrite" ? "pdfium-rewrite" : "pdfium-save-as-copy",
        byteLength: bytes.byteLength,
        signed: false,
      }
      lastSaveResult = result
      return result
    }
    throw new Error("Current PDF runtime does not support exporting document bytes.")
  }

  const toBytes = async (exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> => {
    const result = await saveDocument({
      mode: exportOptions.mode,
      signal: exportOptions.signal,
    })
    return result.bytes
  }

  const saveToLocal = async (localOptions: PdfSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> => {
    const bytes = await toBytes({ mode: localOptions.mode, signal: localOptions.signal })
    return savePdfBytesToLocal(bytes, {
      ...localOptions,
      fileName: localOptions.fileName ?? host.fileName?.() ?? options.fileName ?? "document.pdf",
    })
  }

  const waitForIdle = async (): Promise<void> => {
    while (pendingAsync.size > 0) {
      await Promise.allSettled([...pendingAsync])
    }
  }

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    listeners.clear()
    proposalCommitters.clear()
    proposalReverters.clear()
    proposalHistoryEntries.clear()
  }

  const session: PdfEditableSession = {
    format: "pdf",
    getState,
    subscribe,
    getAgentTools: () => PDF_AGENT_TOOLS,
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo,
    redo,
    toBytes,
    saveToLocal,
    recordMutation: pushHistory,
    waitForIdle,
    getProposals: () => [...proposals.values()],
    getLastSaveResult: () => lastSaveResult,
    saveDocument,
    getDocumentRevision,
    dispose,
  }

  Object.defineProperty(session, ASYNC_DISPOSE_SYMBOL, {
    value: () => Promise.resolve(dispose()),
    configurable: true,
    enumerable: false,
    writable: true,
  })

  return session
}

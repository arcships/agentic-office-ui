import {
  createOfficeTransactionId,
  formatOfficeEditableSessionError,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeFormat,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { detectSourceFormat } from "@arcships/office-runtime/source-format"
import { extractIWorkPreviewPdf, isIworkFormat } from "./iwork-preview"
import type { PreviewCaptureHook } from "./preview-capture"
import {
  OfficeAgentError,
  type OfficeAgentEvent,
  type OfficeAgentMutationContext,
  type OfficeAgentPolicy,
  type OfficeSessionSummary,
} from "./protocol"
import { colIndexToLetters } from "./query-engine"
import { createZipArchive, encodeXmlEntities } from "./zip-utils"

export type CreateDocumentSpec =
  | {
      format: "docx"
      markdown?: string
      spec?: Readonly<Record<string, unknown>>
      fileName?: string
    }
  | {
      format: "xlsx"
      sheets?: ReadonlyArray<{ name: string; rows?: ReadonlyArray<ReadonlyArray<unknown>> }>
      fileName?: string
    }
  | {
      format: "pptx"
      outline?: ReadonlyArray<{ title?: string; bullets?: readonly string[]; body?: string }>
      fileName?: string
    }
  | {
      format: "ofd"
      pages?: ReadonlyArray<{ title?: string; text?: string; lines?: readonly string[] }>
      fileName?: string
    }

export interface RuntimeInternals {
  reloadSessionFromBytes(sessionId: string, bytes: Uint8Array): Promise<string | undefined>
  getSessionBytes(sessionId: string): Promise<Uint8Array>
  getSessionOverrideBytes(sessionId: string): Uint8Array | undefined
  getCapturePreviewHook(sessionId: string): PreviewCaptureHook | undefined
}

const RUNTIME_INTERNALS = new WeakMap<OfficeAgentRuntime, RuntimeInternals>()

export function getRuntimeInternals(runtime: OfficeAgentRuntime): RuntimeInternals | undefined {
  return RUNTIME_INTERNALS.get(runtime)
}

export type OfficeSessionSourceObject = {
  bytes: Uint8Array | ArrayBuffer
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
}

export type OfficeSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | OfficeSessionSourceObject

export interface OfficeFormatLoaderContext {
  bytes: Uint8Array<ArrayBuffer>
  format: OfficeFormat
  sourceFormat: string
  defaultExportFormat: OfficeFormat
  isConvertedFromLegacy: boolean
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  documentId?: string
}

export type OfficeFormatLoader = (
  context: OfficeFormatLoaderContext,
) => Promise<OfficeEditableSession> | OfficeEditableSession

export type OfficeFormatLoaders = Record<OfficeFormat, OfficeFormatLoader>

export type OfficeFormatCreator = (
  spec: CreateDocumentSpec,
) => Promise<Uint8Array | ArrayBuffer> | Uint8Array | ArrayBuffer

export type OfficeFormatCreators = Partial<Record<"docx" | "xlsx" | "pptx" | "ofd", OfficeFormatCreator>>

export interface OfficeAgentRuntimeConfig {
  maxSessions?: number
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  policy?: OfficeAgentPolicy
  loaders?: Partial<OfficeFormatLoaders>
  creators?: OfficeFormatCreators
  wasmSources?: {
    xlsx?: unknown
    pdf?: string
  }
  onEvent?: (event: OfficeAgentEvent) => void
}

export interface OpenOfficeSessionOptions {
  sessionId?: string
  documentId?: string
  fileName?: string
  contentType?: string
  format?: OfficeFormat
  password?: string
  wasmSource?: unknown
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  metadata?: Readonly<Record<string, unknown>>
}

export interface AttachOfficeSessionOptions {
  sessionId?: string
  fileName?: string
  sourceFormat?: string
  defaultExportFormat?: OfficeFormat
  isConvertedFromLegacy?: boolean
  metadata?: Readonly<Record<string, unknown>>
  capturePreview?: PreviewCaptureHook
}

export interface ManagedOfficeSession extends OfficeEditableSession {
  readonly sessionId: string
  readonly attached: boolean
  readonly fileName?: string
  readonly createdAt: string
  readonly metadata?: Readonly<Record<string, unknown>>
  readonly disposed: boolean
  getSummary(): OfficeSessionSummary
  getInnerSession(): OfficeEditableSession
  callTool(
    tool: string,
    args?: Readonly<Record<string, unknown>>,
    options?: {
      id?: string
      mode?: OfficeEditApplyMode
      author?: string
      expectedRevision?: string
      target?: OfficeAgentToolCall["target"]
    },
  ): Promise<OfficeAgentTransactionResult>
  exportOfdAsPdf(): Promise<Uint8Array>
  [Symbol.asyncDispose](): Promise<void>
}

export interface OfficeAgentRuntime {
  open(source: OfficeSessionSource, options?: OpenOfficeSessionOptions): Promise<ManagedOfficeSession>
  create(spec: CreateDocumentSpec, options?: OpenOfficeSessionOptions): Promise<ManagedOfficeSession>
  attach(session: OfficeEditableSession, options?: AttachOfficeSessionOptions): ManagedOfficeSession
  detach(sessionId: string): boolean
  close(sessionId: string): Promise<boolean>
  getSession(sessionId: string): ManagedOfficeSession | undefined
  requireSession(sessionId: string): ManagedOfficeSession
  listSessions(): OfficeSessionSummary[]
  subscribe(listener: (event: OfficeAgentEvent) => void): () => void
  getPolicy(): OfficeAgentPolicy
  setPolicy(policy: OfficeAgentPolicy): void
  dispose(): Promise<void>
  [Symbol.asyncDispose](): Promise<void>
}

const DEFAULT_MAX_SESSIONS = 32
const SUPPORTED_FORMATS = new Set<OfficeFormat>(["docx", "xlsx", "pptx", "pdf", "ofd"])

function nowIso(): string {
  return new Date().toISOString()
}

function toStandaloneBytes(input: Uint8Array | ArrayBuffer): Uint8Array<ArrayBuffer> {
  if (input instanceof ArrayBuffer) {
    return new Uint8Array(input)
  }
  if (input.byteOffset === 0 && input.byteLength === input.buffer.byteLength && input.buffer instanceof ArrayBuffer) {
    return input as Uint8Array<ArrayBuffer>
  }
  const buffer = new ArrayBuffer(input.byteLength)
  const copy = new Uint8Array(buffer)
  copy.set(input)
  return copy
}

function isBlobLike(value: unknown): value is Blob {
  return (
    value !== null &&
    typeof value === "object" &&
    "arrayBuffer" in value &&
    typeof (value as { arrayBuffer?: unknown }).arrayBuffer === "function"
  )
}

async function normalizeSource(
  source: OfficeSessionSource,
  options: OpenOfficeSessionOptions,
): Promise<{
  bytes: Uint8Array<ArrayBuffer>
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
}> {
  if (source instanceof Uint8Array || source instanceof ArrayBuffer) {
    return {
      bytes: toStandaloneBytes(source),
      fileName: options.fileName,
      contentType: options.contentType,
      password: options.password,
      wasmSource: options.wasmSource,
    }
  }
  if (isBlobLike(source)) {
    const ab = await source.arrayBuffer()
    const maybeName = "name" in source && typeof (source as { name?: unknown }).name === "string"
      ? (source as { name: string }).name
      : undefined
    const maybeType = "type" in source && typeof (source as { type?: unknown }).type === "string" && (source as { type: string }).type
      ? (source as { type: string }).type
      : undefined
    return {
      bytes: toStandaloneBytes(ab),
      fileName: options.fileName ?? maybeName,
      contentType: options.contentType ?? maybeType,
      password: options.password,
      wasmSource: options.wasmSource,
    }
  }
  if (source && typeof source === "object" && "bytes" in source) {
    const raw = (source as OfficeSessionSourceObject).bytes
    if (!(raw instanceof Uint8Array) && !(raw instanceof ArrayBuffer)) {
      throw new OfficeAgentError("INVALID_PARAMS", "source.bytes must be a Uint8Array or ArrayBuffer.")
    }
    return {
      bytes: toStandaloneBytes(raw),
      fileName: options.fileName ?? source.fileName,
      contentType: options.contentType ?? source.contentType,
      password: options.password ?? source.password,
      wasmSource: options.wasmSource ?? source.wasmSource,
    }
  }
  throw new OfficeAgentError("INVALID_PARAMS", "Unsupported Office session source.")
}

async function importOptionalPeer(specifier: string): Promise<Record<string, unknown>> {
  try {
    return (await import(/* @vite-ignore */ specifier)) as Record<string, unknown>
  } catch (error) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `Optional peer package "${specifier}" could not be loaded. Install it or provide a custom loader in createOfficeAgentRuntime({ loaders }).`,
      { cause: error },
    )
  }
}

function createDefaultLoaders(): OfficeFormatLoaders {
  return {
    async docx(ctx) {
      const mod = await importOptionalPeer("@arcships/docx-core/agent")
      const factory = mod.createDocxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/docx-core/agent does not export createDocxAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async xlsx(ctx) {
      const mod = await importOptionalPeer("@arcships/xlsx-core/agent")
      const factory = mod.createXlsxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/xlsx-core/agent does not export createXlsxAgentSession.")
      }
      const source = {
        bytes: ctx.bytes,
        ...(ctx.fileName ? { fileName: ctx.fileName } : {}),
        ...(ctx.wasmSource !== undefined ? { wasmSource: ctx.wasmSource } : {}),
      }
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
        wasmSource: ctx.wasmSource,
      })) as OfficeEditableSession
    },
    async pptx(ctx) {
      const mod = await importOptionalPeer("@arcships/pptx-core/editor")
      const factory = mod.createPptxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/pptx-core/editor does not export createPptxAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async ofd(ctx) {
      const mod = await importOptionalPeer("@arcships/ofd-core/agent")
      const openFactory = mod.openOfdAgentSession
      const createFactory = mod.createOfdAgentSession
      const factory = typeof openFactory === "function" ? openFactory : createFactory
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/ofd-core/agent does not export openOfdAgentSession or createOfdAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async pdf(ctx) {
      const mod = await importOptionalPeer("@arcships/vue-pdf/headless")
      const factory = mod.createHeadlessPdfAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/vue-pdf/headless does not export createHeadlessPdfAgentSession.")
      }
      const source = {
        bytes: ctx.bytes,
        ...(ctx.fileName ? { fileName: ctx.fileName } : {}),
        ...(ctx.password !== undefined ? { password: ctx.password } : {}),
      }
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
        wasmUrl: typeof ctx.wasmSource === "string" ? ctx.wasmSource : undefined,
        password: ctx.password,
      })) as OfficeEditableSession
    },
  }
}

function createFallbackDocxFromMarkdown(markdown = ""): Promise<Uint8Array<ArrayBuffer>> {
  const lines = markdown.replace(/\r\n/gu, "\n").split("\n")
  const bodyParts: string[] = []
  let i = 0
  while (i < lines.length) {
    const line = lines[i]!.trim()
    if (!line) {
      i += 1
      continue
    }
    if (line.startsWith("|") && i + 1 < lines.length && /^\|[\s|:-]+\|$/u.test(lines[i + 1]!.trim())) {
      const tableLines: string[] = [line]
      i += 2 // skip separator
      while (i < lines.length && lines[i]!.trim().startsWith("|")) {
        tableLines.push(lines[i]!.trim())
        i += 1
      }
      const rowsXml = tableLines
        .map((rowLine) => {
          const cells = rowLine
            .replace(/^\||\|$/gu, "")
            .split("|")
            .map((c) => c.trim())
          const tcXml = cells
            .map((cell) => `<w:tc><w:tcPr/><w:p><w:r><w:t>${encodeXmlEntities(cell)}</w:t></w:r></w:p></w:tc>`)
            .join("")
          return `<w:tr>${tcXml}</w:tr>`
        })
        .join("")
      bodyParts.push(`<w:tbl><w:tblPr/><w:tblGrid/>${rowsXml}</w:tbl>`)
      continue
    }
    const headingMatch = /^(#{1,6})\s+(.*)$/u.exec(line)
    if (headingMatch) {
      const level = headingMatch[1]!.length
      bodyParts.push(
        `<w:p><w:pPr><w:pStyle w:val="Heading${level}"/></w:pPr><w:r><w:t>${encodeXmlEntities(headingMatch[2]!)}</w:t></w:r></w:p>`,
      )
    } else {
      // Minimal bold run split (**text**)
      const runs: string[] = []
      const boldRegex = /\*\*([^*]+)\*\*/gu
      let last = 0
      let bm: RegExpExecArray | null
      while ((bm = boldRegex.exec(line)) !== null) {
        if (bm.index > last) {
          const plain = line.slice(last, bm.index)
          runs.push(`<w:r><w:t xml:space="preserve">${encodeXmlEntities(plain)}</w:t></w:r>`)
        }
        runs.push(`<w:r><w:rPr><w:b/></w:rPr><w:t>${encodeXmlEntities(bm[1]!)}</w:t></w:r>`)
        last = bm.index + bm[0].length
      }
      if (last < line.length) {
        runs.push(`<w:r><w:t xml:space="preserve">${encodeXmlEntities(line.slice(last))}</w:t></w:r>`)
      }
      bodyParts.push(`<w:p>${runs.join("")}</w:p>`)
    }
    i += 1
  }
  if (bodyParts.length === 0) bodyParts.push("<w:p><w:r><w:t></w:t></w:r></w:p>")

  return createZipArchive({
    "[Content_Types].xml":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
      `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
      `<Default Extension="xml" ContentType="application/xml"/>` +
      `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
      `</Types>`,
    "_rels/.rels":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`,
    "word/_rels/document.xml.rels":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
      `</Relationships>`,
    "word/styles.xml":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/>`,
    "word/document.xml":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:body>${bodyParts.join("")}<w:sectPr/></w:body></w:document>`,
  })
}

function createFallbackXlsx(
  sheets: ReadonlyArray<{ name: string; rows?: ReadonlyArray<ReadonlyArray<unknown>> }> = [{ name: "Sheet1", rows: [] }],
): Promise<Uint8Array<ArrayBuffer>> {
  const normalizedSheets = sheets.length > 0 ? sheets : [{ name: "Sheet1", rows: [] }]
  const files: Record<string, string> = {}
  const overrides: string[] = [
    `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`,
    `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`,
  ]
  const wbRels: string[] = [
    `<Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>`,
  ]
  const sheetTags: string[] = []

  normalizedSheets.forEach((sheet, idx) => {
    const num = idx + 1
    const rId = `rId${num}`
    overrides.push(
      `<Override PartName="/xl/worksheets/sheet${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`,
    )
    wbRels.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet${num}.xml"/>`,
    )
    sheetTags.push(`<sheet name="${encodeXmlEntities(sheet.name)}" sheetId="${num}" r:id="${rId}"/>`)
    const rowsXml = (sheet.rows ?? [])
      .map((row, rIdx) => {
        const rNum = rIdx + 1
        const cellsXml = row
          .map((val, cIdx) => {
            const ref = `${colIndexToLetters(cIdx)}${rNum}`
            if (typeof val === "string" && val.startsWith("=")) {
              return `<c r="${ref}"><f>${encodeXmlEntities(val.slice(1))}</f></c>`
            }
            if (typeof val === "number" && Number.isFinite(val)) {
              return `<c r="${ref}"><v>${val}</v></c>`
            }
            if (typeof val === "boolean") {
              return `<c r="${ref}" t="b"><v>${val ? 1 : 0}</v></c>`
            }
            if (val === null || val === undefined) {
              return `<c r="${ref}"/>`
            }
            return `<c r="${ref}" t="inlineStr"><is><t>${encodeXmlEntities(String(val))}</t></is></c>`
          })
          .join("")
        return `<row r="${rNum}">${cellsXml}</row>`
      })
      .join("")
    files[`xl/worksheets/sheet${num}.xml`] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>${rowsXml}</sheetData></worksheet>`
  })

  files["[Content_Types].xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    overrides.join("") +
    `</Types>`
  files["_rels/.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>` +
    `</Relationships>`
  files["xl/_rels/workbook.xml.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    wbRels.join("") +
    `</Relationships>`
  files["xl/workbook.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">` +
    `<sheets>${sheetTags.join("")}</sheets></workbook>`
  files["xl/styles.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"/>`

  return createZipArchive(files)
}

function createFallbackPptx(
  outline: ReadonlyArray<{ title?: string; bullets?: readonly string[]; body?: string }> = [{ title: "Slide 1" }],
): Promise<Uint8Array<ArrayBuffer>> {
  const slides = outline.length > 0 ? outline : [{ title: "Slide 1" }]
  const files: Record<string, string> = {}
  const overrides: string[] = [
    `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`,
    `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`,
    `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`,
    `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`,
  ]
  const presRels: string[] = [
    `<Relationship Id="rIdMaster1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>`,
    `<Relationship Id="rIdTheme1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>`,
  ]
  const sldIds: string[] = []

  slides.forEach((slide, idx) => {
    const num = idx + 1
    const rId = `rId${num}`
    overrides.push(
      `<Override PartName="/ppt/slides/slide${num}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    )
    presRels.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${num}.xml"/>`,
    )
    sldIds.push(`<p:sldId id="${255 + num}" r:id="${rId}"/>`)
    const shapes: string[] = []
    if (slide.title) {
      shapes.push(
        `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
          `<p:spPr><a:xfrm><a:off x="685800" y="457200"/><a:ext cx="10820400" cy="914400"/></a:xfrm>` +
          `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
          `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="3200" b="1"/><a:t>${encodeXmlEntities(slide.title)}</a:t></a:r></a:p></p:txBody></p:sp>`,
      )
    }
    const bodyLines = [...(slide.bullets ?? []), ...(slide.body ? [slide.body] : [])]
    if (bodyLines.length > 0) {
      const paras = bodyLines
        .map((line) => `<a:p><a:r><a:rPr lang="en-US" sz="1800"/><a:t>${encodeXmlEntities(line)}</a:t></a:r></a:p>`)
        .join("")
      shapes.push(
        `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>` +
          `<p:spPr><a:xfrm><a:off x="685800" y="1600200"/><a:ext cx="10820400" cy="4200000"/></a:xfrm>` +
          `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/></p:spPr>` +
          `<p:txBody><a:bodyPr/><a:lstStyle/>${paras}</p:txBody></p:sp>`,
      )
    }
    files[`ppt/slides/slide${num}.xml`] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
      `<p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
      `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>` +
      `${shapes.join("")}</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`
    files[`ppt/slides/_rels/slide${num}.xml.rels`] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
      `</Relationships>`
  })

  files["ppt/theme/theme1.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">` +
    `<a:themeElements><a:clrScheme name="Office">` +
    `<a:dk1><a:srgbClr val="1F2937"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>` +
    `<a:dk2><a:srgbClr val="374151"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>` +
    `<a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="0EA5E9"/></a:accent2>` +
    `<a:accent3><a:srgbClr val="10B981"/></a:accent3><a:accent4><a:srgbClr val="F59E0B"/></a:accent4>` +
    `<a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="EF4444"/></a:accent6>` +
    `<a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>` +
    `</a:clrScheme><a:fontScheme name="Office">` +
    `<a:majorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>` +
    `<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>` +
    `</a:fontScheme><a:fmtScheme name="Office">` +
    `<a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>` +
    `<a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="38100"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>` +
    `<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>` +
    `<a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>` +
    `</a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`

  files["ppt/slideMasters/slideMaster1.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
    `<p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>` +
    `<p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>` +
    `<p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst></p:sldMaster>`
  files["ppt/slideMasters/_rels/slideMaster1.xml.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>` +
    `</Relationships>`

  files["ppt/slideLayouts/slideLayout1.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">` +
    `<p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>` +
    `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld>` +
    `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
  files["ppt/slideLayouts/_rels/slideLayout1.xml.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>` +
    `</Relationships>`

  files["[Content_Types].xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    overrides.join("") +
    `</Types>`
  files["_rels/.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>` +
    `</Relationships>`
  files["ppt/_rels/presentation.xml.rels"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    presRels.join("") +
    `</Relationships>`
  files["ppt/presentation.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">` +
    `<p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rIdMaster1"/></p:sldMasterIdLst>` +
    `<p:sldIdLst>${sldIds.join("")}</p:sldIdLst><p:sldSz cx="12192000" cy="6858000"/><p:notesSz cx="6858000" cy="9144000"/></p:presentation>`

  return createZipArchive(files)
}

function createFallbackOfd(
  pages: ReadonlyArray<{ title?: string; text?: string; lines?: readonly string[] }> = [{ text: "" }],
): Promise<Uint8Array<ArrayBuffer>> {
  const list = pages.length > 0 ? pages : [{ text: "" }]
  const files: Record<string, string> = {
    "OFD.xml":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD">` +
      `<ofd:DocBody><ofd:DocInfo/><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody></ofd:OFD>`,
    "Doc_0/PublicRes.xml":
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<ofd:Res xmlns:ofd="http://www.ofdspec.org/2016" BaseLoc="Res">` +
      `<ofd:Fonts><ofd:Font ID="1" FontName="SimSun" FamilyName="SimSun"/></ofd:Fonts></ofd:Res>`,
  }
  const pageRefs: string[] = []
  list.forEach((p, idx) => {
    pageRefs.push(`<ofd:Page ID="${idx + 1}" BaseLoc="Pages/Page_${idx}/Content.xml"/>`)
    const lines = [...(p.title ? [p.title] : []), ...(p.text ? [p.text] : []), ...(p.lines ?? [])]
    const objs = lines
      .map(
        (line, li) =>
          `<ofd:TextObject ID="${10 + li}" Boundary="20 ${20 + li * 10} 170 8" Font="1" Size="4">` +
          `<ofd:TextCode X="0" Y="5">${encodeXmlEntities(line)}</ofd:TextCode></ofd:TextObject>`,
      )
      .join("")
    files[`Doc_0/Pages/Page_${idx}/Content.xml`] =
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<ofd:Page xmlns:ofd="http://www.ofdspec.org/2016">` +
      `<ofd:Area><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:Area>` +
      `<ofd:Content><ofd:Layer ID="1" Type="Body">${objs}</ofd:Layer></ofd:Content></ofd:Page>`
  })
  files["Doc_0/Document.xml"] =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<ofd:Document xmlns:ofd="http://www.ofdspec.org/2016">` +
    `<ofd:CommonData><ofd:MaxUnitID>100</ofd:MaxUnitID><ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea>` +
    `<ofd:PublicRes>PublicRes.xml</ofd:PublicRes></ofd:CommonData>` +
    `<ofd:Pages>${pageRefs.join("")}</ofd:Pages></ofd:Document>`

  return createZipArchive(files)
}

async function synthesizeDocumentBytes(
  spec: CreateDocumentSpec,
  creators?: OfficeFormatCreators,
): Promise<Uint8Array<ArrayBuffer>> {
  const customCreator = creators?.[spec.format]
  if (typeof customCreator === "function") {
    const out = await customCreator(spec)
    if (out instanceof Uint8Array || out instanceof ArrayBuffer) {
      return toStandaloneBytes(out)
    }
  }
  switch (spec.format) {
    case "docx": {
      try {
        const mod = await importOptionalPeer("@arcships/docx-core/agent")
        if (spec.markdown !== undefined && typeof mod.createDocxFromMarkdown === "function") {
          const out = await mod.createDocxFromMarkdown(spec.markdown)
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
        }
        if (typeof mod.createDocxDocument === "function") {
          const out = await mod.createDocxDocument(spec.spec ?? {})
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
        }
      } catch {
        // Fallback to pure-TS minimal valid DOCX
      }
      return createFallbackDocxFromMarkdown(spec.markdown ?? "")
    }
    case "xlsx": {
      try {
        const mod = await importOptionalPeer("@arcships/xlsx-core/agent")
        if (spec.sheets && typeof mod.createXlsxFromJson === "function") {
          const out = await mod.createXlsxFromJson({ sheets: spec.sheets })
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
        }
        if (typeof mod.createBlankXlsxWorkbook === "function") {
          const out = await mod.createBlankXlsxWorkbook()
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
        }
      } catch {
        // Fallback to pure-TS minimal valid XLSX
      }
      return createFallbackXlsx(spec.sheets)
    }
    case "pptx": {
      try {
        const mod = await importOptionalPeer("@arcships/pptx-core/editor")
        const exporter = typeof mod.exportPptxDeckBytes === "function" ? mod.exportPptxDeckBytes : undefined
        if (spec.outline && typeof mod.createPptxFromOutline === "function") {
          const out = await mod.createPptxFromOutline(spec.outline)
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
          if (out && exporter) {
            const exported = exporter(out)
            if (exported instanceof Uint8Array || exported instanceof ArrayBuffer) return toStandaloneBytes(exported)
          }
        }
        if (typeof mod.createBlankPptxDeck === "function") {
          const out = await mod.createBlankPptxDeck()
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
          if (out && exporter) {
            const exported = exporter(out)
            if (exported instanceof Uint8Array || exported instanceof ArrayBuffer) return toStandaloneBytes(exported)
          }
        }
      } catch {
        // Fallback to pure-TS minimal valid PPTX
      }
      return createFallbackPptx(spec.outline)
    }
    case "ofd": {
      try {
        const mod = await importOptionalPeer("@arcships/ofd-core/agent")
        if (typeof mod.createOfdDocument === "function") {
          const out = await mod.createOfdDocument({ pages: spec.pages })
          if (out instanceof Uint8Array || out instanceof ArrayBuffer) return toStandaloneBytes(out)
        }
      } catch {
        // Fallback to pure-TS minimal valid OFD
      }
      return createFallbackOfd(spec.pages)
    }
    default:
      throw new OfficeAgentError(
        "FORMAT_UNSUPPORTED",
        `createDocument does not support format "${String((spec as { format?: unknown }).format)}".`,
      )
  }
}

function getInnerRevision(session: OfficeEditableSession): OfficeDocumentRevision | undefined {
  if (typeof session.getDocumentRevision === "function") {
    return session.getDocumentRevision()
  }
  return undefined
}

function makeDeniedTransactionResult(
  batchId: string,
  mode: OfficeEditApplyMode,
  calls: readonly OfficeAgentToolCall[],
  errorCode: OfficeAgentErrorCode,
  message: string,
  documentRevision?: OfficeDocumentRevision,
): OfficeAgentTransactionResult {
  const results: OfficeAgentToolCallResult[] = calls.map((call) => ({
    tool: call.tool,
    ok: false,
    error: message,
    errorCode,
  }))
  return {
    batchId,
    applied: false,
    mode,
    results,
    proposals: [],
    ...(documentRevision ? { documentRevision } : {}),
    errorCode,
  }
}

function hasPendingProposals(state: OfficeEditableSessionState): readonly OfficeEditProposal[] {
  return Array.isArray(state.pendingProposals) ? state.pendingProposals : []
}

export function createOfficeAgentRuntime(config: OfficeAgentRuntimeConfig = {}): OfficeAgentRuntime {
  const maxSessions =
    typeof config.maxSessions === "number" && Number.isFinite(config.maxSessions) && config.maxSessions > 0
      ? Math.floor(config.maxSessions)
      : DEFAULT_MAX_SESSIONS
  const defaultLoaders = createDefaultLoaders()
  const loaders: OfficeFormatLoaders = {
    docx: config.loaders?.docx ?? defaultLoaders.docx,
    xlsx: config.loaders?.xlsx ?? defaultLoaders.xlsx,
    pptx: config.loaders?.pptx ?? defaultLoaders.pptx,
    ofd: config.loaders?.ofd ?? defaultLoaders.ofd,
    pdf: config.loaders?.pdf ?? defaultLoaders.pdf,
  }

  let policy: OfficeAgentPolicy = { ...(config.policy ?? {}) }
  let runtimeDisposed = false
  const sessions = new Map<string, InternalSessionEntry>()
  const listeners = new Set<(event: OfficeAgentEvent) => void>()

  if (typeof config.onEvent === "function") {
    listeners.add(config.onEvent)
  }

  function emit(event: OfficeAgentEvent): void {
    if (listeners.size === 0) return
    for (const listener of [...listeners]) {
      try {
        listener(event)
      } catch {
        // Keep runtime resilient if an observer throws.
      }
    }
  }

  function assertRuntimeAlive(): void {
    if (runtimeDisposed) {
      throw new OfficeAgentError("SESSION_DISPOSED", "OfficeAgentRuntime has been disposed.")
    }
  }

  function assertSessionLimit(): void {
    if (sessions.size >= maxSessions) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        `Maximum session limit reached (${maxSessions}). Close or detach a session before opening another.`,
      )
    }
  }

  function checkToolAllowed(toolName: string, toolDef: OfficeAgentToolDefinition | undefined): string | undefined {
    const isReadOnlyTool = Boolean(toolDef?.readOnly)
    if (policy.readOnly && !isReadOnlyTool) {
      return `Tool "${toolName}" is blocked because runtime policy is readOnly.`
    }
    if (policy.deniedTools && policy.deniedTools.includes(toolName)) {
      return `Tool "${toolName}" is denied by runtime policy.`
    }
    if (policy.allowedTools && !policy.allowedTools.includes(toolName)) {
      return `Tool "${toolName}" is not listed in runtime policy allowedTools.`
    }
    return undefined
  }

  async function runBeforeMutateHook(context: OfficeAgentMutationContext): Promise<string | undefined> {
    if (typeof policy.onBeforeMutate !== "function") return undefined
    try {
      const verdict = await policy.onBeforeMutate(context)
      if (verdict === false) {
        return `Operation "${context.operation}" was rejected by onBeforeMutate policy hook.`
      }
      return undefined
    } catch (error) {
      return formatOfficeEditableSessionError(error, `Operation "${context.operation}" was rejected by policy hook.`)
    }
  }

  interface InternalSessionEntry {
    session: ManagedOfficeSession
    inner: OfficeEditableSession
    attached: boolean
    disposed: boolean
    overrideBytes?: Uint8Array<ArrayBuffer>
    revisionBump: number
    capturePreview?: PreviewCaptureHook
    reloadContext?: Omit<OfficeFormatLoaderContext, "bytes">
    detachOnly(): void
    disposeInternal(): Promise<void>
    reloadFromBytes(bytes: Uint8Array): Promise<string | undefined>
  }

  function wrapSession(
    innerInitial: OfficeEditableSession,
    meta: {
      sessionId: string
      attached: boolean
      fileName?: string
      sourceFormat?: string
      defaultExportFormat?: OfficeFormat
      isConvertedFromLegacy?: boolean
      metadata?: Readonly<Record<string, unknown>>
      capturePreview?: PreviewCaptureHook
      reloadContext?: Omit<OfficeFormatLoaderContext, "bytes">
    },
  ): InternalSessionEntry {
    let inner = innerInitial
    const createdAt = nowIso()
    const sourceFormat = meta.sourceFormat ?? inner.sourceFormat
    const defaultExportFormat = meta.defaultExportFormat ?? inner.defaultExportFormat ?? inner.format
    const isConvertedFromLegacy = meta.isConvertedFromLegacy ?? inner.isConvertedFromLegacy
    const frozenMetadata = meta.metadata ? Object.freeze({ ...meta.metadata }) : undefined
    let queue: Promise<unknown> = Promise.resolve()
    let entryDisposed = false
    let overrideBytes: Uint8Array<ArrayBuffer> | undefined
    let revisionBump = 0

    function getEffectiveRevision(): OfficeDocumentRevision | undefined {
      const base = getInnerRevision(inner)
      if (revisionBump === 0) return base
      const revStr = base?.revision ? `${base.revision}+xml${revisionBump}` : `xml-${revisionBump}`
      return {
        format: inner.format,
        documentId: base?.documentId ?? meta.sessionId,
        revision: revStr,
      }
    }

    function enqueue<T>(task: () => Promise<T> | T): Promise<T> {
      const next = queue.then(task, task)
      queue = next.then(
        () => undefined,
        () => undefined,
      )
      return next
    }

    function ensureAlive(): void {
      if (entryDisposed || runtimeDisposed) {
        throw new OfficeAgentError(
          "SESSION_DISPOSED",
          `Session "${meta.sessionId}" has been disposed.`,
        )
      }
    }

    function buildState(): OfficeEditableSessionState {
      const base = inner.getState()
      return {
        ...base,
        ...(sourceFormat !== undefined ? { sourceFormat } : {}),
        ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
        ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
      }
    }

    function buildSummary(): OfficeSessionSummary {
      const state = buildState()
      const rev = getEffectiveRevision()
      return {
        sessionId: meta.sessionId,
        format: inner.format,
        ...(sourceFormat !== undefined ? { sourceFormat } : {}),
        ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
        ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
        ...(meta.fileName !== undefined ? { fileName: meta.fileName } : {}),
        attached: meta.attached,
        isDirty: state.isDirty,
        canUndo: state.canUndo,
        canRedo: state.canRedo,
        pendingProposalCount: hasPendingProposals(state).length,
        ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
        ...(rev?.documentId !== undefined ? { documentId: rev.documentId } : {}),
        createdAt,
        ...(frozenMetadata !== undefined ? { metadata: frozenMetadata } : {}),
      }
    }

    function guardSimpleMutationSync(
      operation: OfficeAgentMutationContext["operation"],
      extra: Partial<OfficeAgentMutationContext> = {},
    ): void {
      ensureAlive()
      if (policy.readOnly) {
        throw new OfficeAgentError(
          "POLICY_DENIED",
          `Operation "${operation}" is blocked because runtime policy is readOnly.`,
        )
      }
      if (typeof policy.onBeforeMutate === "function") {
        const result = policy.onBeforeMutate({
          sessionId: meta.sessionId,
          format: inner.format,
          operation,
          ...extra,
        })
        if (result === false) {
          throw new OfficeAgentError(
            "POLICY_DENIED",
            `Operation "${operation}" was rejected by onBeforeMutate policy hook.`,
          )
        }
        if (result && typeof (result as Promise<unknown>).then === "function") {
          void (result as Promise<unknown>).catch(() => {})
        }
      }
    }

    async function guardSimpleMutationAsync(
      operation: OfficeAgentMutationContext["operation"],
      extra: Partial<OfficeAgentMutationContext> = {},
    ): Promise<void> {
      ensureAlive()
      if (policy.readOnly) {
        throw new OfficeAgentError(
          "POLICY_DENIED",
          `Operation "${operation}" is blocked because runtime policy is readOnly.`,
        )
      }
      const denied = await runBeforeMutateHook({
        sessionId: meta.sessionId,
        format: inner.format,
        operation,
        ...extra,
      })
      if (denied) {
        throw new OfficeAgentError("POLICY_DENIED", denied)
      }
    }

    function removeFromRegistry(emitEvent: "detached" | "closed"): void {
      const existed = sessions.delete(meta.sessionId)
      if (!existed) return
      if (emitEvent === "detached") {
        emit({
          type: "session:detached",
          sessionId: meta.sessionId,
          timestamp: nowIso(),
        })
      } else {
        emit({
          type: "session:closed",
          sessionId: meta.sessionId,
          wasAttached: meta.attached,
          timestamp: nowIso(),
        })
      }
    }

    async function disposeInternal(): Promise<void> {
      if (entryDisposed) return
      entryDisposed = true
      entry.disposed = true
      if (meta.attached) {
        removeFromRegistry("detached")
        return
      }
      removeFromRegistry("closed")
      if (typeof inner.dispose === "function") {
        await inner.dispose()
      }
    }

    const managed: ManagedOfficeSession = {
      get sessionId() {
        return meta.sessionId
      },
      get attached() {
        return meta.attached
      },
      get fileName() {
        return meta.fileName
      },
      get createdAt() {
        return createdAt
      },
      get metadata() {
        return frozenMetadata
      },
      get disposed() {
        return entryDisposed
      },
      get format() {
        return inner.format
      },
      get sourceFormat() {
        return sourceFormat
      },
      get defaultExportFormat() {
        return defaultExportFormat
      },
      get isConvertedFromLegacy() {
        return isConvertedFromLegacy
      },
      getSummary: buildSummary,
      getInnerSession() {
        return inner
      },
      getState() {
        return buildState()
      },
      subscribe(listener) {
        return inner.subscribe((state) => {
          listener({
            ...state,
            ...(sourceFormat !== undefined ? { sourceFormat } : {}),
            ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
            ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
          })
        })
      },
      getAgentTools() {
        return inner.getAgentTools()
      },
      getDocumentRevision() {
        return getEffectiveRevision()
      },
      applyAgentTransaction(txn: OfficeAgentTransactionInput, options?: { mode?: OfficeEditApplyMode; author?: string }) {
        return enqueue(async () => {
          const batchId = txn.id ?? createOfficeTransactionId("txn")
          const effectiveMode: OfficeEditApplyMode =
            policy.forceMode ?? options?.mode ?? config.defaultMode ?? "review"
          const author = options?.author ?? config.defaultAuthor ?? "agent"

          if (entryDisposed || runtimeDisposed) {
            return makeDeniedTransactionResult(
              batchId,
              effectiveMode,
              txn.calls,
              "SESSION_DISPOSED",
              `Session "${meta.sessionId}" has been disposed.`,
            )
          }

          const currentRevision = getEffectiveRevision()
          if (
            txn.expectedRevision !== undefined &&
            currentRevision?.revision !== txn.expectedRevision
          ) {
            const conflictResult = makeDeniedTransactionResult(
              batchId,
              effectiveMode,
              txn.calls,
              "REVISION_CONFLICT",
              `Expected revision "${txn.expectedRevision}", but current revision is "${currentRevision?.revision ?? "unknown"}".`,
              currentRevision,
            )
            emit({
              type: "transaction:applied",
              sessionId: meta.sessionId,
              batchId,
              applied: false,
              mode: effectiveMode,
              ...(currentRevision?.revision !== undefined ? { revision: currentRevision.revision } : {}),
              errorCode: "REVISION_CONFLICT",
              timestamp: nowIso(),
            })
            return conflictResult
          }

          const toolDefs = new Map(inner.getAgentTools().map((tool) => [tool.name, tool]))
          for (const call of txn.calls) {
            const toolDef = toolDefs.get(call.tool)
            const deniedMessage = checkToolAllowed(call.tool, toolDef)
            if (deniedMessage) {
              return makeDeniedTransactionResult(
                batchId,
                effectiveMode,
                txn.calls,
                "POLICY_DENIED",
                deniedMessage,
                currentRevision,
              )
            }
            if (!toolDef?.readOnly) {
              const hookMessage = await runBeforeMutateHook({
                sessionId: meta.sessionId,
                format: inner.format,
                operation: "applyTransaction",
                call,
                mode: effectiveMode,
                author,
                expectedRevision: txn.expectedRevision,
              })
              if (hookMessage) {
                return makeDeniedTransactionResult(
                  batchId,
                  effectiveMode,
                  txn.calls,
                  "POLICY_DENIED",
                  hookMessage,
                  currentRevision,
                )
              }
            }
          }

          const normalizedTxn: OfficeAgentTransactionInput = {
            ...txn,
            id: batchId,
          }
          const result = await inner.applyAgentTransaction(normalizedTxn, {
            mode: effectiveMode,
            author,
          })
          if (result.applied) {
            overrideBytes = undefined
            entry.overrideBytes = undefined
          }
          const nextRevision = result.documentRevision ?? getEffectiveRevision()
          emit({
            type: "transaction:applied",
            sessionId: meta.sessionId,
            batchId: result.batchId,
            applied: result.applied,
            mode: result.mode,
            ...(nextRevision?.revision !== undefined ? { revision: nextRevision.revision } : {}),
            ...(result.errorCode !== undefined ? { errorCode: result.errorCode } : {}),
            timestamp: nowIso(),
          })
          return result
        })
      },
      callTool(tool, args = {}, options = {}) {
        return managed.applyAgentTransaction(
          {
            id: options.id,
            calls: [
              {
                tool,
                args,
                ...(options.target !== undefined ? { target: options.target } : {}),
              },
            ],
            ...(options.expectedRevision !== undefined ? { expectedRevision: options.expectedRevision } : {}),
          },
          {
            mode: options.mode,
            author: options.author,
          },
        )
      },
      acceptProposal(proposalId) {
        guardSimpleMutationSync("acceptProposal", { proposalId })
        const ok = inner.acceptProposal(proposalId)
        if (ok) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "accept",
            proposalId,
            changedCount: 1,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      rejectProposal(proposalId) {
        guardSimpleMutationSync("rejectProposal", { proposalId })
        const ok = inner.rejectProposal(proposalId)
        if (ok) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "reject",
            proposalId,
            changedCount: 1,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      acceptAllProposals(batchId) {
        guardSimpleMutationSync("acceptAllProposals", { batchId })
        const count = inner.acceptAllProposals(batchId)
        if (count > 0) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "acceptAll",
            ...(batchId !== undefined ? { batchId } : {}),
            changedCount: count,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return count
      },
      rejectAllProposals(batchId) {
        guardSimpleMutationSync("rejectAllProposals", { batchId })
        const count = inner.rejectAllProposals(batchId)
        if (count > 0) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "rejectAll",
            ...(batchId !== undefined ? { batchId } : {}),
            changedCount: count,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return count
      },
      undo() {
        guardSimpleMutationSync("undo")
        const ok = inner.undo()
        const state = buildState()
        const rev = getInnerRevision(inner)
        if (ok) {
          emit({
            type: "history:changed",
            sessionId: meta.sessionId,
            action: "undo",
            applied: true,
            canUndo: state.canUndo,
            canRedo: state.canRedo,
            ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      redo() {
        guardSimpleMutationSync("redo")
        const ok = inner.redo()
        const state = buildState()
        const rev = getInnerRevision(inner)
        if (ok) {
          emit({
            type: "history:changed",
            sessionId: meta.sessionId,
            action: "redo",
            applied: true,
            canUndo: state.canUndo,
            canRedo: state.canRedo,
            ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      toBytes(options?: OfficeExportBytesOptions) {
        return enqueue(async () => {
          ensureAlive()
          if (overrideBytes) {
            return overrideBytes
          }
          return inner.toBytes(options)
        })
      },
      saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> {
        return enqueue(async () => {
          ensureAlive()
          return inner.saveToLocal(options)
        })
      },
      exportOfdAsPdf() {
        return enqueue(async () => {
          ensureAlive()
          const maybeExporter = (inner as { exportOfdAsPdf?: () => Uint8Array | Promise<Uint8Array> }).exportOfdAsPdf
          if (typeof maybeExporter !== "function") {
            throw new OfficeAgentError(
              "FORMAT_UNSUPPORTED",
              `Session "${meta.sessionId}" (${inner.format}) does not support exportOfdAsPdf().`,
            )
          }
          const result = await maybeExporter.call(inner)
          return toStandaloneBytes(result)
        })
      },
      dispose() {
        return enqueue(disposeInternal)
      },
      async [Symbol.asyncDispose]() {
        await enqueue(disposeInternal)
      },
    }

    // Keep unused helper reference suppressed for future async mutation entry points.
    void guardSimpleMutationAsync

    const entry: InternalSessionEntry = {
      session: managed,
      inner,
      attached: meta.attached,
      disposed: false,
      overrideBytes: undefined,
      revisionBump: 0,
      capturePreview: meta.capturePreview,
      reloadContext: meta.reloadContext,
      detachOnly() {
        if (entryDisposed) return
        entryDisposed = true
        entry.disposed = true
        removeFromRegistry("detached")
      },
      disposeInternal,
      reloadFromBytes(nextBytes: Uint8Array) {
        return enqueue(async () => {
          ensureAlive()
          const standalone = toStandaloneBytes(nextBytes)
          revisionBump += 1
          entry.revisionBump = revisionBump
          if (!meta.attached && meta.reloadContext) {
            try {
              const reloaded = await loaders[meta.reloadContext.format]({
                ...meta.reloadContext,
                bytes: standalone,
              })
              const prevInner = inner
              inner = reloaded
              entry.inner = reloaded
              overrideBytes = undefined
              entry.overrideBytes = undefined
              if (typeof prevInner.dispose === "function") {
                try {
                  await prevInner.dispose()
                } catch {
                  // Best-effort cleanup of replaced inner session
                }
              }
              return getEffectiveRevision()?.revision
            } catch {
              // Fallback: keep standalone override bytes so rawGet/query/toBytes stay consistent
            }
          }
          overrideBytes = standalone
          entry.overrideBytes = standalone
          return getEffectiveRevision()?.revision
        })
      },
    }

    return entry
  }

  const runtime: OfficeAgentRuntime = {
    async open(source, options = {}) {
      assertRuntimeAlive()
      assertSessionLimit()

      const sessionId = options.sessionId?.trim() || createOfficeTransactionId("sess")
      if (sessions.has(sessionId)) {
        throw new OfficeAgentError("INVALID_PARAMS", `Session id "${sessionId}" already exists.`)
      }

      const normalized = await normalizeSource(source, options)
      let targetFormat: OfficeFormat
      let sourceFormat: string
      let defaultExportFormat: OfficeFormat
      let isConvertedFromLegacy = false
      let loaderBytes = normalized.bytes

      if (options.format) {
        if (!SUPPORTED_FORMATS.has(options.format)) {
          throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Unsupported Office format "${String(options.format)}".`)
        }
        targetFormat = options.format
        sourceFormat = options.format
        defaultExportFormat = options.format
      } else {
        const detected = detectSourceFormat({
          bytes: normalized.bytes,
          fileName: normalized.fileName,
          contentType: normalized.contentType,
        })
        if (!detected) {
          throw new OfficeAgentError(
            "FORMAT_UNSUPPORTED",
            `Could not detect a supported Office format${normalized.fileName ? ` for "${normalized.fileName}"` : ""}.`,
          )
        }
        if (isIworkFormat(detected.format)) {
          const preview = await extractIWorkPreviewPdf(normalized.bytes, {
            fileName: normalized.fileName,
            detectedFormat: detected.format,
          })
          loaderBytes = preview.pdfBytes
          targetFormat = "pdf"
          sourceFormat = preview.sourceFormat
          defaultExportFormat = "pdf"
          isConvertedFromLegacy = true
        } else {
          targetFormat = detected.family
          sourceFormat = detected.format
          defaultExportFormat = detected.family
          isConvertedFromLegacy = detected.format !== detected.family
        }
      }

      const reloadContext: Omit<OfficeFormatLoaderContext, "bytes"> = {
        format: targetFormat,
        sourceFormat,
        defaultExportFormat,
        isConvertedFromLegacy,
        fileName: normalized.fileName,
        contentType: normalized.contentType,
        password: normalized.password,
        wasmSource:
          normalized.wasmSource ??
          (targetFormat === "xlsx"
            ? config.wasmSources?.xlsx
            : targetFormat === "pdf"
              ? config.wasmSources?.pdf
              : undefined),
        defaultMode: policy.forceMode ?? options.defaultMode ?? config.defaultMode,
        defaultAuthor: options.defaultAuthor ?? config.defaultAuthor,
        documentId: options.documentId ?? sessionId,
      }
      const loader = loaders[targetFormat]
      const inner = await loader({
        ...reloadContext,
        bytes: loaderBytes,
      })

      const entry = wrapSession(inner, {
        sessionId,
        attached: false,
        fileName: normalized.fileName,
        sourceFormat: isConvertedFromLegacy ? sourceFormat : (inner.sourceFormat ?? sourceFormat),
        defaultExportFormat: isConvertedFromLegacy ? defaultExportFormat : (inner.defaultExportFormat ?? defaultExportFormat),
        isConvertedFromLegacy: isConvertedFromLegacy || inner.isConvertedFromLegacy === true,
        metadata: options.metadata,
        reloadContext,
      })
      sessions.set(sessionId, entry)

      emit({
        type: "session:opened",
        session: entry.session.getSummary(),
        timestamp: nowIso(),
      })

      return entry.session
    },
    async create(spec, options = {}) {
      assertRuntimeAlive()
      if (policy.readOnly) {
        throw new OfficeAgentError("POLICY_DENIED", "runtime.create() is blocked because runtime policy is readOnly.")
      }
      const bytes = await synthesizeDocumentBytes(spec, config.creators)
      const fileName = options.fileName ?? spec.fileName ?? `untitled.${spec.format}`
      return runtime.open(bytes, {
        ...options,
        format: spec.format,
        fileName,
      })
    },
    attach(session, options = {}) {
      assertRuntimeAlive()
      assertSessionLimit()

      const sessionId = options.sessionId?.trim() || createOfficeTransactionId("ui")
      if (sessions.has(sessionId)) {
        throw new OfficeAgentError("INVALID_PARAMS", `Session id "${sessionId}" already exists.`)
      }

      const entry = wrapSession(session, {
        sessionId,
        attached: true,
        fileName: options.fileName,
        sourceFormat: options.sourceFormat,
        defaultExportFormat: options.defaultExportFormat,
        isConvertedFromLegacy: options.isConvertedFromLegacy,
        metadata: options.metadata,
        capturePreview: options.capturePreview,
      })
      sessions.set(sessionId, entry)

      emit({
        type: "session:attached",
        session: entry.session.getSummary(),
        timestamp: nowIso(),
      })

      return entry.session
    },
    detach(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) return false
      if (!entry.attached) {
        return false
      }
      entry.detachOnly()
      return true
    },
    async close(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) return false
      await entry.disposeInternal()
      return true
    },
    getSession(sessionId) {
      return sessions.get(sessionId)?.session
    },
    requireSession(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) {
        throw new OfficeAgentError("SESSION_NOT_FOUND", `Session "${sessionId}" was not found.`)
      }
      if (entry.disposed) {
        throw new OfficeAgentError("SESSION_DISPOSED", `Session "${sessionId}" has been disposed.`)
      }
      return entry.session
    },
    listSessions() {
      return Array.from(sessions.values()).map((entry) => entry.session.getSummary())
    },
    subscribe(listener) {
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    getPolicy() {
      return { ...policy }
    },
    setPolicy(nextPolicy) {
      policy = { ...nextPolicy }
    },
    async dispose() {
      if (runtimeDisposed) return
      const current = Array.from(sessions.values())
      for (const entry of current) {
        if (entry.attached) {
          entry.detachOnly()
        } else {
          await entry.disposeInternal()
        }
      }
      runtimeDisposed = true
      listeners.clear()
    },
    async [Symbol.asyncDispose]() {
      await runtime.dispose()
    },
  }

  RUNTIME_INTERNALS.set(runtime, {
    async reloadSessionFromBytes(sessionId, bytes) {
      const entry = sessions.get(sessionId)
      if (!entry) {
        throw new OfficeAgentError("SESSION_NOT_FOUND", `Session "${sessionId}" was not found.`)
      }
      return entry.reloadFromBytes(bytes)
    },
    async getSessionBytes(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) {
        throw new OfficeAgentError("SESSION_NOT_FOUND", `Session "${sessionId}" was not found.`)
      }
      return entry.session.toBytes()
    },
    getSessionOverrideBytes(sessionId) {
      return sessions.get(sessionId)?.overrideBytes
    },
    getCapturePreviewHook(sessionId) {
      return sessions.get(sessionId)?.capturePreview
    },
  })

  return runtime
}

export interface OpenSingleOfficeSessionOptions extends OpenOfficeSessionOptions {
  loaders?: Partial<OfficeFormatLoaders>
  policy?: OfficeAgentPolicy
  wasmSources?: OfficeAgentRuntimeConfig["wasmSources"]
  onEvent?: (event: OfficeAgentEvent) => void
}

/**
 * Convenience helper to open a single headless Office session backed by an
 * ephemeral runtime. Disposing the returned session also disposes the runtime.
 */
export async function openOfficeSession(
  source: OfficeSessionSource,
  options: OpenSingleOfficeSessionOptions = {},
): Promise<ManagedOfficeSession> {
  const runtime = createOfficeAgentRuntime({
    maxSessions: 1,
    defaultMode: options.defaultMode,
    defaultAuthor: options.defaultAuthor,
    policy: options.policy,
    loaders: options.loaders,
    wasmSources: options.wasmSources,
    onEvent: options.onEvent,
  })
  try {
    const session = await runtime.open(source, options)
    const originalDispose = typeof session.dispose === "function" ? session.dispose.bind(session) : undefined
    let closed = false
    const wrappedDispose = async () => {
      if (closed) return
      closed = true
      if (originalDispose) {
        await originalDispose()
      }
      await runtime.dispose()
    }
    return new Proxy(session, {
      get(target, prop, receiver) {
        if (prop === "dispose" || prop === Symbol.asyncDispose) {
          return wrappedDispose
        }
        return Reflect.get(target, prop, receiver)
      },
    })
  } catch (error) {
    await runtime.dispose()
    throw error
  }
}

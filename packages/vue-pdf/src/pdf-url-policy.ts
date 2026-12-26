import {
  loadOfficeSource,
  sanitizeOfficeUrl,
  toOfficeLoadError,
  validateAndDetectSourceFormat,
  type OfficeLoadError,
  type OfficeUrlPolicy,
} from "@arcships/office-runtime"
import { formatOfficeMessage, officeMessagesEn } from "@arcships/office-interaction"

export type PdfLoadErrorMessages = typeof officeMessagesEn.pdf.errors

export type PdfSource =
  | { kind: "url"; url: string }
  | { kind: "blob"; blob: Blob; fileName?: string }

export interface PdfUrlPolicy {
  enabled?: boolean
  baseUrl?: string
  allowRelativeUrl?: boolean
  allowedProtocols?: readonly string[]
  allowedOrigins?: readonly string[]
  allowHttpOnLocalhost?: boolean
  /**
   * Redirects are followed by the shared loader and the final response URL is
   * revalidated against this policy before bytes are accepted. Diagnostics and
   * errors only expose the final URL after query, fragment and credentials are
   * stripped.
   */
  fetch?: typeof fetch
}

export const DEFAULT_PDF_MAX_FILE_SIZE = 50 * 1024 * 1024

export interface PdfLoadOptions {
  signal?: AbortSignal
  /** Maximum accepted source size in bytes. Defaults to 50 MiB. */
  maxFileSize?: number
}

export type PdfLoadErrorCode =
  | "SOURCE_NOT_ALLOWED"
  | "FETCH_FAILED"
  | "INVALID_PDF"
  | "PDF_TOO_LARGE"
  | "ENCRYPTED"
  | "ABORTED"
  | "IWORK_PREVIEW_PDF_MISSING"

export interface PdfLoadError {
  code: PdfLoadErrorCode
  message: string
  sourceKind: PdfSource["kind"]
  url?: string
  actual?: number
  allowed?: number
}

export interface PdfVerifiedDocument {
  bytes: Uint8Array
  blob: Blob
  fileName: string
  sourceKind: PdfSource["kind"]
  resolvedUrl?: string
  sourceFormat?: string
  defaultExportFormat?: "pdf"
  isConvertedFromLegacy?: boolean
}

export interface PdfDiagnostic {
  type:
    | "load-start"
    | "load-success"
    | "load-error"
    | "load-cancelled"
    | "render-start"
    | "render-success"
    | "render-error"
    | "search-start"
    | "search-success"
    | "search-error"
    | "object-url-revoked"
    | "download"
  requestId: number
  taskId?: string
  runtimeId?: string
  sourceKind?: PdfSource["kind"]
  url?: string
  bytes?: number
  pageNumber?: number
  pageCount?: number
  zoom?: number
  rotation?: number
  matches?: number
  error?: PdfLoadError
}

export class PdfSourceError extends Error implements PdfLoadError {
  readonly code: PdfLoadErrorCode
  readonly sourceKind: PdfSource["kind"]
  readonly url?: string
  readonly actual?: number
  readonly allowed?: number

  constructor(error: PdfLoadError, options?: { cause?: unknown }) {
    super(error.message)
    if (options?.cause !== undefined) {
      (this as Error & { cause?: unknown }).cause = options.cause
    }
    this.name = "PdfSourceError"
    this.code = error.code
    this.sourceKind = error.sourceKind
    this.url = sanitizeOfficeUrl(error.url)
    this.actual = error.actual
    this.allowed = error.allowed
  }

  toJSON(): PdfLoadError {
    return {
      code: this.code,
      message: this.message,
      sourceKind: this.sourceKind,
      ...(this.url ? { url: this.url } : {}),
      ...(this.actual !== undefined ? { actual: this.actual } : {}),
      ...(this.allowed !== undefined ? { allowed: this.allowed } : {}),
    }
  }
}

function toOfficePolicy(policy: PdfUrlPolicy | undefined): OfficeUrlPolicy | undefined {
  if (!policy) return undefined
  return { ...policy, fetch: policy.fetch as OfficeUrlPolicy["fetch"] }
}

function mapOfficeCode(error: OfficeLoadError): PdfLoadErrorCode {
  switch (error.code) {
    case "SOURCE_NOT_ALLOWED": return "SOURCE_NOT_ALLOWED"
    case "FETCH_FAILED": return "FETCH_FAILED"
    case "LIMIT_EXCEEDED": return "PDF_TOO_LARGE"
    case "IWORK_PREVIEW_PDF_MISSING": return "IWORK_PREVIEW_PDF_MISSING"
    case "ABORTED":
    case "STALE_RESULT": return "ABORTED"
    default: return "INVALID_PDF"
  }
}

function pdfMessage(code: PdfLoadErrorCode, actual?: number, allowed?: number): string {
  const messages = officeMessagesEn.pdf.errors
  switch (code) {
    case "SOURCE_NOT_ALLOWED": return messages.sourceNotAllowed
    case "FETCH_FAILED": return messages.fetchFailed
    case "PDF_TOO_LARGE": return formatOfficeMessage(messages.tooLarge, {
      actual: actual ?? messages.unknown,
      allowed: allowed ?? messages.unknown,
    })
    case "IWORK_PREVIEW_PDF_MISSING": return officeMessagesEn.common.formatErrors.IWORK_PREVIEW_PDF_MISSING
    case "ABORTED": return messages.aborted
    case "ENCRYPTED": return messages.encrypted
    default: return messages.invalidPdf
  }
}

/** Resolve a PDF load error into localized copy for the active catalog. */
export function localizePdfErrorMessage(
  error: Pick<PdfLoadError, "code" | "actual" | "allowed">,
  messages: PdfLoadErrorMessages,
  formatErrors?: Partial<typeof officeMessagesEn.common.formatErrors>,
): string {
  switch (error.code) {
    case "SOURCE_NOT_ALLOWED": return messages.sourceNotAllowed
    case "FETCH_FAILED": return messages.fetchFailed
    case "PDF_TOO_LARGE": return formatOfficeMessage(messages.tooLarge, {
      actual: error.actual ?? messages.unknown,
      allowed: error.allowed ?? messages.unknown,
    })
    case "IWORK_PREVIEW_PDF_MISSING":
      return formatErrors?.IWORK_PREVIEW_PDF_MISSING
        ?? officeMessagesEn.common.formatErrors.IWORK_PREVIEW_PDF_MISSING
    case "ABORTED": return messages.aborted
    case "ENCRYPTED": return messages.encrypted
    default: return messages.invalidPdf
  }
}

function fromOfficeError(error: unknown, sourceKind: PdfSource["kind"], url?: string): PdfSourceError {
  const officeError = toOfficeLoadError(error, {
    fallbackCode: "INVALID_SOURCE",
    message: officeMessagesEn.pdf.errors.openFailed,
    format: "pdf",
    sourceKind: sourceKind === "blob" ? "file" : "url",
    url,
  })
  const code = mapOfficeCode(officeError)
  return new PdfSourceError({
    code,
    message: pdfMessage(code, officeError.actual, officeError.allowed),
    sourceKind,
    ...(officeError.url ? { url: officeError.url } : {}),
    ...(officeError.actual !== undefined ? { actual: officeError.actual } : {}),
    ...(officeError.allowed !== undefined ? { allowed: officeError.allowed } : {}),
  }, { cause: officeError })
}

function normalizeMaxFileSize(value: number | undefined): number {
  if (value === undefined) return DEFAULT_PDF_MAX_FILE_SIZE
  if (!Number.isFinite(value)) return DEFAULT_PDF_MAX_FILE_SIZE
  return Math.max(1, Math.floor(value))
}

function normalizeLoadOptions(value: AbortSignal | PdfLoadOptions | undefined): Required<Pick<PdfLoadOptions, "maxFileSize">> & Pick<PdfLoadOptions, "signal"> {
  const candidate = value as AbortSignal | undefined
  const isSignal = !!candidate && typeof candidate.aborted === "boolean" && typeof candidate.addEventListener === "function"
  const options = isSignal ? { signal: value as AbortSignal } : (value as PdfLoadOptions | undefined)
  return {
    signal: options?.signal,
    maxFileSize: normalizeMaxFileSize(options?.maxFileSize),
  }
}

function verifyPdfBytes(bytes: Uint8Array, sourceKind: PdfSource["kind"], url?: string): void {
  const isPdf =
    bytes.length >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  if (!isPdf) {
    throw new PdfSourceError({ code: "INVALID_PDF", message: officeMessagesEn.pdf.errors.invalidPdf, sourceKind, url })
  }
}

/**
 * CDNs and object stores commonly serve PDF bytes as application/octet-stream
 * or with no Content-Type at all. Only reject an explicitly wrong media type;
 * the %PDF- magic check below remains the authority for the actual bytes.
 */
const ACCEPTED_PDF_CONTENT_TYPES = new Set([
  "application/pdf",
  "application/x-pdf",
  "application/octet-stream",
  "binary/octet-stream",
])

const ACCEPTED_IWORK_CONTENT_TYPES = new Set([
  "application/vnd.apple.pages",
  "application/vnd.apple.numbers",
  "application/vnd.apple.keynote",
  "application/zip",
  "application/x-zip-compressed",
  "application/octet-stream",
  "binary/octet-stream",
])

function isIworkExtensionName(fileName: string | undefined): boolean {
  if (!fileName) return false
  const lower = fileName.trim().toLowerCase()
  return lower.endsWith(".pages") || lower.endsWith(".numbers") || lower.endsWith(".key")
}

function isIworkMime(contentType: string | undefined): boolean {
  const mime = contentType?.split(";", 1)[0]?.trim().toLowerCase()
  return Boolean(mime && ACCEPTED_IWORK_CONTENT_TYPES.has(mime) && mime.startsWith("application/vnd.apple."))
}

function toPdfExportFileName(fileName: string): string {
  const trimmed = fileName.trim()
  if (trimmed.toLowerCase().endsWith(".pdf")) return trimmed
  if (isIworkExtensionName(trimmed)) {
    return trimmed.replace(/\.(pages|numbers|key)$/i, ".pdf")
  }
  return `${trimmed}.pdf`
}

function rawFileNameFromUrl(rawUrl: string): string {
  let pathname: string
  try {
    pathname = new URL(rawUrl).pathname
  } catch {
    pathname = rawUrl.split("#", 1)[0]?.split("?", 1)[0] ?? rawUrl
  }
  const lastSegment = pathname.split("/").filter(Boolean).pop()
  let decoded = lastSegment || "document.pdf"
  try { decoded = decodeURIComponent(decoded) } catch { /* Keep safe escaped text. */ }
  return decoded
}

function rawFileNameFromBlob(source: Extract<PdfSource, { kind: "blob" }>): string {
  if (source.fileName?.trim()) return source.fileName.trim()
  const file = source.blob as File
  if (typeof file.name === "string" && file.name.trim()) return file.name.trim()
  return "document.pdf"
}

function isAcceptedPdfContentType(contentType: string | undefined): boolean {
  const mime = contentType?.split(";", 1)[0]?.trim().toLowerCase()
  return !mime || ACCEPTED_PDF_CONTENT_TYPES.has(mime)
}

function isAcceptedIworkContentType(contentType: string | undefined): boolean {
  const mime = contentType?.split(";", 1)[0]?.trim().toLowerCase()
  return !mime || ACCEPTED_IWORK_CONTENT_TYPES.has(mime)
}

function verifyPdfMime(contentType: string | undefined, sourceKind: PdfSource["kind"], url?: string): void {
  if (isAcceptedPdfContentType(contentType)) return
  throw new PdfSourceError({ code: "INVALID_PDF", message: officeMessagesEn.pdf.errors.invalidPdf, sourceKind, url })
}

function isEncryptedPdfError(error: unknown): boolean {
  return !!error && typeof error === "object" && (error as { code?: unknown }).code === "ENCRYPTED"
}

function fileNameFromUrl(rawUrl: string): string {
  return toPdfExportFileName(rawFileNameFromUrl(rawUrl))
}

function fileNameFromBlob(source: Extract<PdfSource, { kind: "blob" }>): string {
  return toPdfExportFileName(rawFileNameFromBlob(source))
}

export function toPdfLoadError(error: unknown, sourceKind: PdfSource["kind"], url?: string): PdfLoadError {
  if (error instanceof PdfSourceError) return error.toJSON()
  if (isEncryptedPdfError(error)) {
    return new PdfSourceError({
      code: "ENCRYPTED",
      message: pdfMessage("ENCRYPTED"),
      sourceKind,
      ...(url ? { url } : {}),
    }, { cause: error }).toJSON()
  }
  return fromOfficeError(error, sourceKind, url).toJSON()
}

/**
 * Compatibility adapter over office-runtime. PDF keeps its public Blob shape,
 * while URL validation, redirect revalidation, controlled fetch, cancellation
 * and query/fragment/credential redaction are shared with every office loader.
 */
export async function loadVerifiedPdfSource(
  source: PdfSource,
  policy: PdfUrlPolicy | undefined,
  optionsOrSignal?: AbortSignal | PdfLoadOptions,
): Promise<PdfVerifiedDocument> {
  const options = normalizeLoadOptions(optionsOrSignal)
  try {
    const rawName = source.kind === "blob"
      ? rawFileNameFromBlob(source)
      : rawFileNameFromUrl(source.url)
    const resolved = source.kind === "blob"
      ? await loadOfficeSource({
          kind: "file",
          name: rawName,
          file: {
            name: rawName,
            type: source.blob.type,
            size: source.blob.size,
            arrayBuffer: () => source.blob.arrayBuffer(),
          },
        }, { signal: options.signal, limits: { maxInputBytes: options.maxFileSize } })
      : await loadOfficeSource(
          { kind: "url", url: source.url },
          {
            signal: options.signal,
            limits: { maxInputBytes: options.maxFileSize },
            urlPolicy: toOfficePolicy(policy),
          },
        )

    const sourceKind = source.kind
    const finalName = sourceKind === "blob"
      ? rawName
      : rawFileNameFromUrl(resolved.resolvedUrl ?? source.url)
    const contentType = sourceKind === "blob" ? source.blob.type : resolved.contentType
    const rawBytes = new Uint8Array(resolved.buffer)

    const isIworkHint = isIworkExtensionName(finalName) || isIworkMime(contentType)
    const detected = isIworkHint || rawBytes.byteLength >= 4 && rawBytes[0] === 0x50 && rawBytes[1] === 0x4b
      ? validateAndDetectSourceFormat({
          bytes: rawBytes,
          fileName: finalName,
          contentType,
        })
      : undefined
    const isDetectedIwork =
      detected?.family === "pdf" &&
      (detected.format === "pages" || detected.format === "numbers" || detected.format === "key")

    if (isIworkHint || isDetectedIwork) {
      if (!isAcceptedIworkContentType(contentType)) {
        throw new PdfSourceError({
          code: "INVALID_PDF",
          message: officeMessagesEn.pdf.errors.invalidPdf,
          sourceKind,
          url: resolved.resolvedUrl,
        })
      }
      const { extractIworkPreviewPdf } = await import("./pdf/iwork-preview")
      const extracted = extractIworkPreviewPdf(rawBytes, {
        fileName: finalName,
        detectedFormat: detected?.format,
        sourceKind: sourceKind === "blob" ? "file" : "url",
        url: resolved.resolvedUrl,
        maxSingleEntryBytes: options.maxFileSize,
      })
      verifyPdfBytes(extracted.pdfBytes, sourceKind, resolved.resolvedUrl)
      const safePdfBytes = new Uint8Array(new ArrayBuffer(extracted.pdfBytes.byteLength))
      safePdfBytes.set(extracted.pdfBytes)
      return {
        bytes: safePdfBytes,
        blob: new Blob([safePdfBytes], { type: "application/pdf" }),
        fileName: toPdfExportFileName(finalName),
        sourceKind,
        ...(resolved.resolvedUrl ? { resolvedUrl: resolved.resolvedUrl } : {}),
        sourceFormat: extracted.sourceFormat,
        defaultExportFormat: "pdf",
        isConvertedFromLegacy: true,
      }
    }

    if (sourceKind === "blob") {
      const mime = source.blob.type.trim().toLowerCase()
      if (mime && !isAcceptedPdfContentType(mime)) {
        throw new PdfSourceError({ code: "INVALID_PDF", message: officeMessagesEn.pdf.errors.invalidPdf, sourceKind })
      }
    } else {
      verifyPdfMime(resolved.contentType, sourceKind, resolved.resolvedUrl)
    }
    const bytes = rawBytes
    verifyPdfBytes(bytes, sourceKind, resolved.resolvedUrl)
    return {
      bytes,
      blob: new Blob([bytes], { type: "application/pdf" }),
      fileName: sourceKind === "blob"
        ? fileNameFromBlob(source)
        : fileNameFromUrl(resolved.resolvedUrl ?? source.url),
      sourceKind,
      ...(resolved.resolvedUrl ? { resolvedUrl: resolved.resolvedUrl } : {}),
      sourceFormat: "pdf",
      defaultExportFormat: "pdf",
      isConvertedFromLegacy: false,
    }
  } catch (error) {
    if (error instanceof PdfSourceError) throw error
    throw fromOfficeError(error, source.kind, source.kind === "url" ? source.url : undefined)
  }
}

import { unzipSync, type UnzipFileInfo } from "fflate"
import { OfficeLoadError } from "@arcships/office-runtime"

export type IworkSourceFormat = "pages" | "numbers" | "key"
export type IworkSourceKind = "file" | "bytes" | "url"

export const IWORK_PREVIEW_PDF_ENTRY = "QuickLook/Preview.pdf"

export const IWORK_FILE_EXTENSIONS = [".pages", ".numbers", ".key"] as const

export const IWORK_FILE_MIME_TYPES = [
  "application/vnd.apple.pages",
  "application/vnd.apple.numbers",
  "application/vnd.apple.keynote",
] as const

export const DEFAULT_IWORK_MAX_SINGLE_ENTRY_BYTES = 128 * 1024 * 1024
export const DEFAULT_IWORK_MAX_ENTRIES = 10_000

const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d] as const // %PDF-

export interface IworkPreviewExtractOptions {
  /** Hint from filename extension or container detection. */
  fileName?: string
  detectedFormat?: string
  sourceKind?: IworkSourceKind
  url?: string
  /** Maximum permitted decompressed size for `QuickLook/Preview.pdf`. */
  maxSingleEntryBytes?: number
  /** Maximum archive entry count inspected before aborting. */
  maxEntries?: number
}

export interface IworkPreviewExtractResult {
  pdfBytes: Uint8Array<ArrayBuffer>
  sourceFormat: IworkSourceFormat
  defaultExportFormat: "pdf"
  isConvertedFromLegacy: true
  entryName: string
  byteLength: number
}

function normalizeEntryPath(rawName: string): string {
  return rawName.replace(/\\/gu, "/").replace(/^\.\//u, "")
}

function hasPdfMagicHeader(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= PDF_MAGIC.length &&
    PDF_MAGIC.every((value, index) => bytes[index] === value)
  )
}

export function isIworkFormat(value: string | undefined): value is IworkSourceFormat {
  return value === "pages" || value === "numbers" || value === "key"
}

export function isIworkFileName(fileName: string | undefined): boolean {
  if (!fileName) return false
  const lower = fileName.trim().toLowerCase()
  return IWORK_FILE_EXTENSIONS.some((ext) => lower.endsWith(ext))
}

export function resolveIworkSourceFormat(
  fileName?: string,
  detectedFormat?: string,
): IworkSourceFormat | undefined {
  if (isIworkFormat(detectedFormat)) return detectedFormat
  const lower = fileName?.trim().toLowerCase() ?? ""
  if (lower.endsWith(".pages")) return "pages"
  if (lower.endsWith(".numbers")) return "numbers"
  if (lower.endsWith(".key")) return "key"
  return undefined
}

function throwMissingPreview(
  message: string,
  options: IworkPreviewExtractOptions,
  cause?: unknown,
  actual?: number,
  allowed?: number,
): never {
  throw new OfficeLoadError({
    code: "IWORK_PREVIEW_PDF_MISSING",
    message,
    format: "pdf",
    sourceKind: options.sourceKind,
    phase: "iwork-preview",
    url: options.url,
    ...(actual !== undefined ? { actual } : {}),
    ...(allowed !== undefined ? { allowed } : {}),
    ...(cause !== undefined ? { cause } : {}),
  })
}

/**
 * Safely extract `QuickLook/Preview.pdf` from an Apple iWork ZIP archive
 * (`.pages`, `.numbers`, `.key`) using `fflate` `unzipSync` with entry-count
 * and single-entry decompression limits, verifying the `%PDF-` magic header.
 */
export function extractIworkPreviewPdf(
  bytes: Uint8Array,
  options: IworkPreviewExtractOptions = {},
): IworkPreviewExtractResult {
  const sourceFormat = resolveIworkSourceFormat(options.fileName, options.detectedFormat) ?? "pages"
  const maxSingleEntryBytes =
    typeof options.maxSingleEntryBytes === "number" && Number.isFinite(options.maxSingleEntryBytes)
      ? Math.max(1, Math.floor(options.maxSingleEntryBytes))
      : DEFAULT_IWORK_MAX_SINGLE_ENTRY_BYTES
  const maxEntries =
    typeof options.maxEntries === "number" && Number.isFinite(options.maxEntries)
      ? Math.max(1, Math.floor(options.maxEntries))
      : DEFAULT_IWORK_MAX_ENTRIES

  const targetLower = IWORK_PREVIEW_PDF_ENTRY.toLowerCase()
  let entryCount = 0
  let matchedEntryName: string | undefined
  let oversizedDeclared: number | undefined

  let extracted: Record<string, Uint8Array>
  try {
    extracted = unzipSync(bytes, {
      filter(file: UnzipFileInfo) {
        entryCount += 1
        if (entryCount > maxEntries) {
          throw new OfficeLoadError({
            code: "LIMIT_EXCEEDED",
            message: `Apple iWork archive exceeds maximum entry count (${maxEntries}).`,
            format: "pdf",
            sourceKind: options.sourceKind,
            phase: "iwork-preview",
            limit: "maxEntries",
            actual: entryCount,
            allowed: maxEntries,
            url: options.url,
          })
        }
        const normalized = normalizeEntryPath(file.name)
        if (normalized.toLowerCase() !== targetLower) return false
        if (typeof file.originalSize === "number" && file.originalSize > maxSingleEntryBytes) {
          oversizedDeclared = file.originalSize
          return false
        }
        matchedEntryName = file.name
        return true
      },
    })
  } catch (error) {
    if (error instanceof OfficeLoadError) throw error
    throwMissingPreview(
      "Apple iWork archive could not be unpacked to locate QuickLook/Preview.pdf.",
      options,
      error,
    )
  }

  if (oversizedDeclared !== undefined) {
    throw new OfficeLoadError({
      code: "LIMIT_EXCEEDED",
      message: `QuickLook/Preview.pdf exceeds maxSingleEntryBytes (${oversizedDeclared} > ${maxSingleEntryBytes}).`,
      format: "pdf",
      sourceKind: options.sourceKind,
      phase: "iwork-preview",
      limit: "maxSingleEntryBytes",
      actual: oversizedDeclared,
      allowed: maxSingleEntryBytes,
      url: options.url,
    })
  }

  const previewBytes = matchedEntryName ? extracted[matchedEntryName] : undefined
  if (!previewBytes || previewBytes.byteLength === 0) {
    throwMissingPreview(
      "Apple iWork archive does not contain a QuickLook/Preview.pdf snapshot.",
      options,
    )
  }

  if (previewBytes.byteLength > maxSingleEntryBytes) {
    throw new OfficeLoadError({
      code: "LIMIT_EXCEEDED",
      message: `QuickLook/Preview.pdf exceeds maxSingleEntryBytes (${previewBytes.byteLength} > ${maxSingleEntryBytes}).`,
      format: "pdf",
      sourceKind: options.sourceKind,
      phase: "iwork-preview",
      limit: "maxSingleEntryBytes",
      actual: previewBytes.byteLength,
      allowed: maxSingleEntryBytes,
      url: options.url,
    })
  }

  if (!hasPdfMagicHeader(previewBytes)) {
    throwMissingPreview(
      "Apple iWork QuickLook/Preview.pdf does not have a valid %PDF- header.",
      options,
    )
  }

  const copied = new Uint8Array(new ArrayBuffer(previewBytes.byteLength))
  copied.set(previewBytes)

  return {
    pdfBytes: copied,
    sourceFormat,
    defaultExportFormat: "pdf",
    isConvertedFromLegacy: true,
    entryName: matchedEntryName ?? IWORK_PREVIEW_PDF_ENTRY,
    byteLength: copied.byteLength,
  }
}

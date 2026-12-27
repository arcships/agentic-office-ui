import { OfficeAgentError } from "./protocol"

export type IworkSourceFormat = "pages" | "numbers" | "key"

export interface IworkPreviewExtractOptions {
  fileName?: string
  detectedFormat?: string
  maxSingleEntryBytes?: number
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

const IWORK_PREVIEW_PDF_ENTRY = "QuickLook/Preview.pdf"
const EOCD_SIGNATURE = 0x06054b50
const CD_SIGNATURE = 0x02014b50
const LOCAL_FILE_SIGNATURE = 0x04034b50
const MAX_ZIP_COMMENT_BYTES = 0xffff
const DEFAULT_MAX_SINGLE_ENTRY_BYTES = 128 * 1024 * 1024
const DEFAULT_MAX_ENTRIES = 10_000
const PDF_MAGIC = [0x25, 0x50, 0x44, 0x46, 0x2d] as const

const textDecoder = new TextDecoder("utf-8", { fatal: false })

function normalizeEntryPath(rawName: string): string {
  return rawName.replace(/\\/gu, "/").replace(/^\.\//u, "")
}

export function isIworkFormat(value: string | undefined): value is IworkSourceFormat {
  return value === "pages" || value === "numbers" || value === "key"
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

function hasPdfMagicHeader(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= PDF_MAGIC.length &&
    PDF_MAGIC.every((value, index) => bytes[index] === value)
  )
}

async function inflateRawBounded(
  compressed: Uint8Array,
  maxBytes: number,
): Promise<Uint8Array<ArrayBuffer>> {
  const DecompressionStreamCtor = (
    globalThis as {
      DecompressionStream?: new (format: string) => {
        readable: ReadableStream<Uint8Array>
        writable: WritableStream<Uint8Array>
      }
    }
  ).DecompressionStream

  if (typeof DecompressionStreamCtor !== "function") {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "DecompressionStream is unavailable in this runtime to inflate QuickLook/Preview.pdf.",
    )
  }

  const stream = new DecompressionStreamCtor("deflate-raw")
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()

  const writeBuffer = compressed.byteOffset === 0 && compressed.byteLength === compressed.buffer.byteLength
    ? (compressed as Uint8Array<ArrayBuffer>)
    : compressed.slice()

  const writePromise = writer
    .write(writeBuffer)
    .then(() => writer.close())
    .catch((error) => {
      void writer.abort(error)
      throw error
    })

  const chunks: Uint8Array[] = []
  let total = 0
  try {
    while (true) {
      const { value, done } = await reader.read()
      if (done) break
      if (!value || value.byteLength === 0) continue
      total += value.byteLength
      if (total > maxBytes) {
        await reader.cancel("QuickLook/Preview.pdf exceeds maxSingleEntryBytes")
        throw new OfficeAgentError(
          "POLICY_DENIED",
          `QuickLook/Preview.pdf exceeds maxSingleEntryBytes (${total} > ${maxBytes}).`,
        )
      }
      chunks.push(value)
    }
  } finally {
    await writePromise.catch(() => {})
  }

  const outBuffer = new ArrayBuffer(total)
  const out = new Uint8Array(outBuffer)
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.byteLength
  }
  return out
}

/**
 * Pure TypeScript Apple iWork `QuickLook/Preview.pdf` extractor supporting
 * stored (method 0) and deflate (method 8) ZIP entries using built-in Web Streams
 * `DecompressionStream("deflate-raw")` with zero external npm dependencies.
 */
export async function extractIWorkPreviewPdf(
  bytes: Uint8Array,
  options: IworkPreviewExtractOptions = {},
): Promise<IworkPreviewExtractResult> {
  const sourceFormat = resolveIworkSourceFormat(options.fileName, options.detectedFormat) ?? "pages"
  const maxSingleEntryBytes =
    typeof options.maxSingleEntryBytes === "number" && Number.isFinite(options.maxSingleEntryBytes)
      ? Math.max(1, Math.floor(options.maxSingleEntryBytes))
      : DEFAULT_MAX_SINGLE_ENTRY_BYTES
  const maxEntries =
    typeof options.maxEntries === "number" && Number.isFinite(options.maxEntries)
      ? Math.max(1, Math.floor(options.maxEntries))
      : DEFAULT_MAX_ENTRIES

  if (bytes.byteLength < 22) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork archive is truncated or invalid.",
    )
  }

  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const minOffset = Math.max(0, bytes.byteLength - 22 - MAX_ZIP_COMMENT_BYTES)
  let eocdOffset = -1
  for (let i = bytes.byteLength - 22; i >= minOffset; i -= 1) {
    if (view.getUint32(i, true) === EOCD_SIGNATURE) {
      const commentLen = view.getUint16(i + 20, true)
      if (i + 22 + commentLen === bytes.byteLength) {
        eocdOffset = i
        break
      }
    }
  }
  if (eocdOffset < 0) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork archive does not contain a valid ZIP central directory.",
    )
  }

  const entryCount = view.getUint16(eocdOffset + 10, true)
  if (entryCount > maxEntries) {
    throw new OfficeAgentError(
      "POLICY_DENIED",
      `Apple iWork archive exceeds maximum entry count (${entryCount} > ${maxEntries}).`,
    )
  }
  const cdSize = view.getUint32(eocdOffset + 12, true)
  const cdOffset = view.getUint32(eocdOffset + 16, true)
  if (cdOffset + cdSize > eocdOffset) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork ZIP central directory bounds are invalid.",
    )
  }

  const targetLower = IWORK_PREVIEW_PDF_ENTRY.toLowerCase()
  let cursor = cdOffset
  const cdEnd = cdOffset + cdSize
  let matched:
    | {
        name: string
        method: number
        compressedSize: number
        uncompressedSize: number
        localHeaderOffset: number
      }
    | undefined

  for (let i = 0; i < entryCount && cursor + 46 <= cdEnd; i += 1) {
    if (view.getUint32(cursor, true) !== CD_SIGNATURE) {
      throw new OfficeAgentError(
        "FORMAT_UNSUPPORTED",
        "Apple iWork ZIP central directory entry is corrupted.",
      )
    }
    const method = view.getUint16(cursor + 10, true)
    const compressedSize = view.getUint32(cursor + 20, true)
    const uncompressedSize = view.getUint32(cursor + 24, true)
    const nameLen = view.getUint16(cursor + 28, true)
    const extraLen = view.getUint16(cursor + 30, true)
    const commentLen = view.getUint16(cursor + 32, true)
    const localHeaderOffset = view.getUint32(cursor + 42, true)
    const next = cursor + 46 + nameLen + extraLen + commentLen
    if (next > cdEnd) {
      throw new OfficeAgentError(
        "FORMAT_UNSUPPORTED",
        "Apple iWork ZIP entry header exceeds central directory.",
      )
    }
    const name = textDecoder.decode(bytes.subarray(cursor + 46, cursor + 46 + nameLen))
    if (normalizeEntryPath(name).toLowerCase() === targetLower) {
      matched = { name, method, compressedSize, uncompressedSize, localHeaderOffset }
      break
    }
    cursor = next
  }

  if (!matched) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork archive does not contain a QuickLook/Preview.pdf snapshot.",
    )
  }
  if (matched.uncompressedSize > maxSingleEntryBytes) {
    throw new OfficeAgentError(
      "POLICY_DENIED",
      `QuickLook/Preview.pdf exceeds maxSingleEntryBytes (${matched.uncompressedSize} > ${maxSingleEntryBytes}).`,
    )
  }

  const lh = matched.localHeaderOffset
  if (lh + 30 > bytes.byteLength || view.getUint32(lh, true) !== LOCAL_FILE_SIGNATURE) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork ZIP local file header for QuickLook/Preview.pdf is invalid.",
    )
  }
  const lhNameLen = view.getUint16(lh + 26, true)
  const lhExtraLen = view.getUint16(lh + 28, true)
  const dataStart = lh + 30 + lhNameLen + lhExtraLen
  const dataEnd = dataStart + matched.compressedSize
  if (dataEnd > bytes.byteLength) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork QuickLook/Preview.pdf payload is truncated.",
    )
  }

  const payload = bytes.subarray(dataStart, dataEnd)
  let pdfBytes: Uint8Array<ArrayBuffer>
  if (matched.method === 0) {
    if (payload.byteLength > maxSingleEntryBytes) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        `QuickLook/Preview.pdf exceeds maxSingleEntryBytes (${payload.byteLength} > ${maxSingleEntryBytes}).`,
      )
    }
    const buffer = new ArrayBuffer(payload.byteLength)
    pdfBytes = new Uint8Array(buffer)
    pdfBytes.set(payload)
  } else if (matched.method === 8) {
    pdfBytes = await inflateRawBounded(payload, maxSingleEntryBytes)
  } else {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `Unsupported ZIP compression method (${matched.method}) for QuickLook/Preview.pdf.`,
    )
  }

  if (pdfBytes.byteLength === 0 || !hasPdfMagicHeader(pdfBytes)) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      "Apple iWork QuickLook/Preview.pdf does not have a valid %PDF- header.",
    )
  }

  return {
    pdfBytes,
    sourceFormat,
    defaultExportFormat: "pdf",
    isConvertedFromLegacy: true,
    entryName: matched.name,
    byteLength: pdfBytes.byteLength,
  }
}

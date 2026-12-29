import type { OfficeFormat } from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"

const EOCD_SIGNATURE = 0x06054b50
const CD_SIGNATURE = 0x02014b50
const LOCAL_FILE_SIGNATURE = 0x04034b50
const DATA_DESCRIPTOR_SIGNATURE = 0x08074b50
const MAX_ZIP_COMMENT_BYTES = 0xffff
const DEFAULT_MAX_ENTRIES = 10_000
const DEFAULT_MAX_TOTAL_BYTES = 256 * 1024 * 1024

const textEncoder = new TextEncoder()
const textDecoder = new TextDecoder("utf-8", { fatal: false })

export interface ZipEntryMeta {
  name: string
  rawNameBytes: Uint8Array
  flags: number
  method: number
  modTime: number
  modDate: number
  crc32: number
  compressedSize: number
  uncompressedSize: number
  diskNumberStart: number
  internalAttrs: number
  externalAttrs: number
  localHeaderOffset: number
  extraBytes: Uint8Array
  commentBytes: Uint8Array
}

export interface ZipReplaceOptions {
  compress?: boolean
  create?: boolean
}

const CRC32_TABLE = new Uint32Array(256)
for (let i = 0; i < 256; i += 1) {
  let c = i
  for (let k = 0; k < 8; k += 1) {
    c = (c & 1) !== 0 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
  }
  CRC32_TABLE[i] = c >>> 0
}

export function crc32(bytes: Uint8Array): number {
  let crc = 0xffffffff
  for (let i = 0; i < bytes.byteLength; i += 1) {
    crc = CRC32_TABLE[(crc ^ bytes[i]!) & 0xff]! ^ (crc >>> 8)
  }
  return (crc ^ 0xffffffff) >>> 0
}

export function adler32(bytes: Uint8Array): number {
  let a = 1
  let b = 0
  const mod = 65521
  for (let i = 0; i < bytes.byteLength; i += 1) {
    a = (a + bytes[i]!) % mod
    b = (b + a) % mod
  }
  return ((b << 16) | a) >>> 0
}

/**
 * Pure synchronous RFC 1950 zlib stream wrapping uncompressed DEFLATE stored blocks.
 * Works identically in browsers, workers, and Node.js with zero dependencies.
 */
export function zlibStore(data: Uint8Array): Uint8Array<ArrayBuffer> {
  const maxBlock = 65535
  const blockCount = data.byteLength === 0 ? 1 : Math.ceil(data.byteLength / maxBlock)
  const totalLen = 2 + blockCount * 5 + data.byteLength + 4
  const out = new Uint8Array(new ArrayBuffer(totalLen))
  let offset = 0
  // CMF=0x78 (deflate, 32K window), FLG=0x01 (check bits valid, no dict, fastest)
  out[offset++] = 0x78
  out[offset++] = 0x01

  if (data.byteLength === 0) {
    out[offset++] = 0x01 // BFINAL=1, BTYPE=00
    out[offset++] = 0x00
    out[offset++] = 0x00
    out[offset++] = 0xff
    out[offset++] = 0xff
  } else {
    let pos = 0
    while (pos < data.byteLength) {
      const len = Math.min(maxBlock, data.byteLength - pos)
      const isFinal = pos + len >= data.byteLength ? 1 : 0
      const nlen = (~len) & 0xffff
      out[offset++] = isFinal // BTYPE=00 (stored)
      out[offset++] = len & 0xff
      out[offset++] = (len >>> 8) & 0xff
      out[offset++] = nlen & 0xff
      out[offset++] = (nlen >>> 8) & 0xff
      out.set(data.subarray(pos, pos + len), offset)
      offset += len
      pos += len
    }
  }

  const checksum = adler32(data)
  out[offset++] = (checksum >>> 24) & 0xff
  out[offset++] = (checksum >>> 16) & 0xff
  out[offset++] = (checksum >>> 8) & 0xff
  out[offset++] = checksum & 0xff
  return out
}

export function encodeUtf8(value: string): Uint8Array<ArrayBuffer> {
  const encoded = textEncoder.encode(value)
  if (encoded.buffer instanceof ArrayBuffer && encoded.byteOffset === 0 && encoded.byteLength === encoded.buffer.byteLength) {
    return encoded as Uint8Array<ArrayBuffer>
  }
  const copy = new Uint8Array(new ArrayBuffer(encoded.byteLength))
  copy.set(encoded)
  return copy
}

export function decodeUtf8(bytes: Uint8Array): string {
  return textDecoder.decode(bytes)
}

export function toStandaloneUint8Array(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
  if (bytes.buffer instanceof ArrayBuffer && bytes.byteOffset === 0 && bytes.byteLength === bytes.buffer.byteLength) {
    return bytes as Uint8Array<ArrayBuffer>
  }
  const copy = new Uint8Array(new ArrayBuffer(bytes.byteLength))
  copy.set(bytes)
  return copy
}

export function isZipBytes(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  )
}

export function isPdfBytes(bytes: Uint8Array): boolean {
  return (
    bytes.byteLength >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  )
}

export function normalizeZipPath(rawPath: string): string {
  return rawPath.replace(/\\/gu, "/").replace(/^\.\//u, "")
}

/**
 * Validates that a ZIP part path is strictly relative, free of traversal
 * segments, leading slashes, backslashes, drive prefixes, and control chars.
 * Throws `OfficeAgentError("POLICY_DENIED", ...)` on violation.
 */
export function assertSafeZipPartPath(part: string): string {
  if (typeof part !== "string" || part.length === 0) {
    throw new OfficeAgentError("POLICY_DENIED", "ZIP part path must be a non-empty string.")
  }
  for (let i = 0; i < part.length; i += 1) {
    const code = part.charCodeAt(i)
    if (code < 0x20 || code === 0x7f) {
      throw new OfficeAgentError("POLICY_DENIED", `ZIP part path contains forbidden control character: "${part}".`)
    }
  }
  if (part.includes("\\")) {
    throw new OfficeAgentError("POLICY_DENIED", `ZIP part path must not contain backslashes: "${part}".`)
  }
  if (part.startsWith("/")) {
    throw new OfficeAgentError("POLICY_DENIED", `ZIP part path must not be absolute: "${part}".`)
  }
  if (/^[a-zA-Z]:/u.test(part)) {
    throw new OfficeAgentError("POLICY_DENIED", `ZIP part path must not contain drive prefix: "${part}".`)
  }
  const segments = part.split("/")
  for (const seg of segments) {
    if (seg === "..") {
      throw new OfficeAgentError("POLICY_DENIED", `ZIP path traversal is blocked: "${part}".`)
    }
  }
  const normalized = segments.filter((seg) => seg.length > 0 && seg !== ".").join("/")
  if (!normalized) {
    throw new OfficeAgentError("POLICY_DENIED", `ZIP part path resolves to empty path: "${part}".`)
  }
  return normalized
}

export function decodeXmlEntities(text: string): string {
  return text.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/gu, (match, entity: string) => {
    switch (entity) {
      case "amp":
        return "&"
      case "lt":
        return "<"
      case "gt":
        return ">"
      case "quot":
        return '"'
      case "apos":
        return "'"
      default:
        if (entity.startsWith("#x")) {
          const cp = parseInt(entity.slice(2), 16)
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : match
        }
        if (entity.startsWith("#")) {
          const cp = parseInt(entity.slice(1), 10)
          return Number.isFinite(cp) ? String.fromCodePoint(cp) : match
        }
        return match
    }
  })
}

export function encodeXmlEntities(text: string): string {
  return text
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;")
    .replace(/'/gu, "&apos;")
}

export function getXmlAttr(attrText: string, name: string): string | undefined {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
  const regex = new RegExp(`(?:^|\\s)${escaped}\\s*=\\s*(?:"([^"]*)"|'([^']*)')`, "u")
  const match = regex.exec(attrText)
  if (!match) return undefined
  return decodeXmlEntities(match[1] ?? match[2] ?? "")
}

export function detectPackageFormat(partNames: Iterable<string>): OfficeFormat | undefined {
  const set = new Set<string>()
  for (const name of partNames) {
    set.add(normalizeZipPath(name).toLowerCase())
  }
  if (set.has("ofd.xml")) return "ofd"
  for (const name of set) {
    if (name === "word/document.xml" || name.startsWith("word/")) return "docx"
  }
  for (const name of set) {
    if (name === "xl/workbook.xml" || name.startsWith("xl/")) return "xlsx"
  }
  for (const name of set) {
    if (name === "ppt/presentation.xml" || name.startsWith("ppt/")) return "pptx"
  }
  return undefined
}

function findEocdOffset(bytes: Uint8Array): number {
  if (bytes.byteLength < 22) {
    throw new OfficeAgentError("VALIDATION_FAILED", "Archive is truncated or not a valid ZIP file.")
  }
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const minOffset = Math.max(0, bytes.byteLength - 22 - MAX_ZIP_COMMENT_BYTES)
  for (let i = bytes.byteLength - 22; i >= minOffset; i -= 1) {
    if (view.getUint32(i, true) === EOCD_SIGNATURE) {
      const commentLen = view.getUint16(i + 20, true)
      if (i + 22 + commentLen <= bytes.byteLength) {
        return i
      }
    }
  }
  throw new OfficeAgentError("VALIDATION_FAILED", "ZIP End of Central Directory signature not found.")
}

export function parseCentralDirectory(
  bytes: Uint8Array,
  maxEntries = DEFAULT_MAX_ENTRIES,
): { entries: ZipEntryMeta[]; eocdOffset: number; commentBytes: Uint8Array } {
  const eocdOffset = findEocdOffset(bytes)
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const entryCount = view.getUint16(eocdOffset + 10, true)
  const cdSize = view.getUint32(eocdOffset + 12, true)
  const cdOffset = view.getUint32(eocdOffset + 16, true)
  const commentLen = view.getUint16(eocdOffset + 20, true)

  if (entryCount > maxEntries) {
    throw new OfficeAgentError("POLICY_DENIED", `ZIP exceeds maximum entry count (${entryCount} > ${maxEntries}).`)
  }
  if (cdOffset + cdSize > eocdOffset) {
    throw new OfficeAgentError("VALIDATION_FAILED", "ZIP central directory bounds are corrupted.")
  }

  const entries: ZipEntryMeta[] = []
  let cursor = cdOffset
  const cdEnd = cdOffset + cdSize

  for (let i = 0; i < entryCount && cursor + 46 <= cdEnd; i += 1) {
    if (view.getUint32(cursor, true) !== CD_SIGNATURE) {
      throw new OfficeAgentError("VALIDATION_FAILED", "ZIP central directory entry signature is invalid.")
    }
    const flags = view.getUint16(cursor + 8, true)
    const method = view.getUint16(cursor + 10, true)
    const modTime = view.getUint16(cursor + 12, true)
    const modDate = view.getUint16(cursor + 14, true)
    const entryCrc = view.getUint32(cursor + 16, true)
    const compressedSize = view.getUint32(cursor + 20, true)
    const uncompressedSize = view.getUint32(cursor + 24, true)
    const nameLen = view.getUint16(cursor + 28, true)
    const extraLen = view.getUint16(cursor + 30, true)
    const entryCommentLen = view.getUint16(cursor + 32, true)
    const diskNumberStart = view.getUint16(cursor + 34, true)
    const internalAttrs = view.getUint16(cursor + 36, true)
    const externalAttrs = view.getUint32(cursor + 38, true)
    const localHeaderOffset = view.getUint32(cursor + 42, true)

    const next = cursor + 46 + nameLen + extraLen + entryCommentLen
    if (next > cdEnd) {
      throw new OfficeAgentError("VALIDATION_FAILED", "ZIP central directory entry exceeds bounds.")
    }

    const rawNameBytes = bytes.subarray(cursor + 46, cursor + 46 + nameLen)
    const extraBytes = bytes.subarray(cursor + 46 + nameLen, cursor + 46 + nameLen + extraLen)
    const commentBytes = bytes.subarray(cursor + 46 + nameLen + extraLen, next)
    const name = normalizeZipPath(textDecoder.decode(rawNameBytes))

    entries.push({
      name,
      rawNameBytes,
      flags,
      method,
      modTime,
      modDate,
      crc32: entryCrc,
      compressedSize,
      uncompressedSize,
      diskNumberStart,
      internalAttrs,
      externalAttrs,
      localHeaderOffset,
      extraBytes,
      commentBytes,
    })
    cursor = next
  }

  const archiveCommentBytes = bytes.subarray(eocdOffset + 22, eocdOffset + 22 + commentLen)
  return { entries, eocdOffset, commentBytes: archiveCommentBytes }
}

async function inflateRaw(compressed: Uint8Array, maxBytes: number): Promise<Uint8Array<ArrayBuffer>> {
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
      "DecompressionStream is unavailable in this runtime to inflate ZIP entry.",
    )
  }

  const stream = new DecompressionStreamCtor("deflate-raw")
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  const writeBuf = toStandaloneUint8Array(compressed)

  const writePromise = writer
    .write(writeBuf)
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
        await reader.cancel("ZIP entry exceeds size budget")
        throw new OfficeAgentError("POLICY_DENIED", `ZIP entry exceeds maximum decompressed size (${total} > ${maxBytes}).`)
      }
      chunks.push(value)
    }
  } finally {
    await writePromise.catch(() => {})
  }

  const out = new Uint8Array(new ArrayBuffer(total))
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.byteLength
  }
  return out
}

async function deflateRaw(data: Uint8Array): Promise<Uint8Array<ArrayBuffer> | null> {
  const CompressionStreamCtor = (
    globalThis as {
      CompressionStream?: new (format: string) => {
        readable: ReadableStream<Uint8Array>
        writable: WritableStream<Uint8Array>
      }
    }
  ).CompressionStream
  if (typeof CompressionStreamCtor !== "function") return null

  const stream = new CompressionStreamCtor("deflate-raw")
  const writer = stream.writable.getWriter()
  const reader = stream.readable.getReader()
  const writeBuf = toStandaloneUint8Array(data)

  const writePromise = writer
    .write(writeBuf)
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
      chunks.push(value)
    }
  } finally {
    await writePromise.catch(() => {})
  }

  const out = new Uint8Array(new ArrayBuffer(total))
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.byteLength
  }
  return out
}

function getLocalEntryPayloadSlice(bytes: Uint8Array, entry: ZipEntryMeta): {
  localHeaderStart: number
  dataStart: number
  dataEnd: number
  descriptorEnd: number
} {
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const lh = entry.localHeaderOffset
  if (lh + 30 > bytes.byteLength || view.getUint32(lh, true) !== LOCAL_FILE_SIGNATURE) {
    throw new OfficeAgentError("VALIDATION_FAILED", `Invalid local file header for ZIP entry "${entry.name}".`)
  }
  const lhNameLen = view.getUint16(lh + 26, true)
  const lhExtraLen = view.getUint16(lh + 28, true)
  const dataStart = lh + 30 + lhNameLen + lhExtraLen
  const dataEnd = dataStart + entry.compressedSize
  if (dataEnd > bytes.byteLength) {
    throw new OfficeAgentError("VALIDATION_FAILED", `Payload truncated for ZIP entry "${entry.name}".`)
  }
  let descriptorEnd = dataEnd
  if ((entry.flags & 0x08) !== 0) {
    if (dataEnd + 16 <= bytes.byteLength && view.getUint32(dataEnd, true) === DATA_DESCRIPTOR_SIGNATURE) {
      descriptorEnd = dataEnd + 16
    } else if (dataEnd + 12 <= bytes.byteLength) {
      descriptorEnd = dataEnd + 12
    }
  }
  return { localHeaderStart: lh, dataStart, dataEnd, descriptorEnd }
}

export async function unzipArchive(
  bytes: Uint8Array,
  options?: { maxEntries?: number; maxTotalBytes?: number },
): Promise<Map<string, Uint8Array<ArrayBuffer>>> {
  const maxEntries = options?.maxEntries ?? DEFAULT_MAX_ENTRIES
  const maxTotalBytes = options?.maxTotalBytes ?? DEFAULT_MAX_TOTAL_BYTES
  const { entries } = parseCentralDirectory(bytes, maxEntries)
  const result = new Map<string, Uint8Array<ArrayBuffer>>()
  let totalBytes = 0

  for (const entry of entries) {
    if (entry.name.endsWith("/")) continue
    const { dataStart, dataEnd } = getLocalEntryPayloadSlice(bytes, entry)
    const compressed = bytes.subarray(dataStart, dataEnd)
    const remaining = maxTotalBytes - totalBytes
    let data: Uint8Array<ArrayBuffer>
    if (entry.method === 0) {
      if (compressed.byteLength > remaining) {
        throw new OfficeAgentError("POLICY_DENIED", `ZIP archive exceeds maximum total size (${maxTotalBytes}).`)
      }
      data = toStandaloneUint8Array(compressed)
    } else if (entry.method === 8) {
      data = await inflateRaw(compressed, remaining)
    } else {
      throw new OfficeAgentError(
        "FORMAT_UNSUPPORTED",
        `Unsupported ZIP compression method (${entry.method}) for "${entry.name}".`,
      )
    }
    totalBytes += data.byteLength
    result.set(entry.name, data)
  }

  return result
}

export async function readArchiveEntry(
  bytes: Uint8Array,
  partName: string,
): Promise<Uint8Array<ArrayBuffer> | undefined> {
  const target = normalizeZipPath(partName)
  const { entries } = parseCentralDirectory(bytes)
  const entry = entries.find((e) => e.name === target)
  if (!entry) return undefined
  const { dataStart, dataEnd } = getLocalEntryPayloadSlice(bytes, entry)
  const compressed = bytes.subarray(dataStart, dataEnd)
  if (entry.method === 0) {
    return toStandaloneUint8Array(compressed)
  }
  if (entry.method === 8) {
    return inflateRaw(compressed, DEFAULT_MAX_TOTAL_BYTES)
  }
  throw new OfficeAgentError(
    "FORMAT_UNSUPPORTED",
    `Unsupported ZIP compression method (${entry.method}) for "${entry.name}".`,
  )
}

function concatChunks(chunks: readonly Uint8Array[]): Uint8Array<ArrayBuffer> {
  let total = 0
  for (const chunk of chunks) total += chunk.byteLength
  const out = new Uint8Array(new ArrayBuffer(total))
  let offset = 0
  for (const chunk of chunks) {
    out.set(chunk, offset)
    offset += chunk.byteLength
  }
  return out
}

function writeLocalHeader(
  nameBytes: Uint8Array,
  flags: number,
  method: number,
  modTime: number,
  modDate: number,
  entryCrc: number,
  compressedSize: number,
  uncompressedSize: number,
): Uint8Array {
  const header = new Uint8Array(30 + nameBytes.byteLength)
  const view = new DataView(header.buffer)
  view.setUint32(0, LOCAL_FILE_SIGNATURE, true)
  view.setUint16(4, 20, true) // version needed
  view.setUint16(6, flags, true)
  view.setUint16(8, method, true)
  view.setUint16(10, modTime, true)
  view.setUint16(12, modDate, true)
  view.setUint32(14, entryCrc >>> 0, true)
  view.setUint32(18, compressedSize >>> 0, true)
  view.setUint32(22, uncompressedSize >>> 0, true)
  view.setUint16(26, nameBytes.byteLength, true)
  view.setUint16(28, 0, true) // extra len
  header.set(nameBytes, 30)
  return header
}

function writeCentralHeader(meta: {
  nameBytes: Uint8Array
  extraBytes: Uint8Array
  commentBytes: Uint8Array
  flags: number
  method: number
  modTime: number
  modDate: number
  crc32: number
  compressedSize: number
  uncompressedSize: number
  diskNumberStart: number
  internalAttrs: number
  externalAttrs: number
  localHeaderOffset: number
}): Uint8Array {
  const len = 46 + meta.nameBytes.byteLength + meta.extraBytes.byteLength + meta.commentBytes.byteLength
  const header = new Uint8Array(len)
  const view = new DataView(header.buffer)
  view.setUint32(0, CD_SIGNATURE, true)
  view.setUint16(4, 20, true) // version made by
  view.setUint16(6, 20, true) // version needed
  view.setUint16(8, meta.flags, true)
  view.setUint16(10, meta.method, true)
  view.setUint16(12, meta.modTime, true)
  view.setUint16(14, meta.modDate, true)
  view.setUint32(16, meta.crc32 >>> 0, true)
  view.setUint32(20, meta.compressedSize >>> 0, true)
  view.setUint32(24, meta.uncompressedSize >>> 0, true)
  view.setUint16(28, meta.nameBytes.byteLength, true)
  view.setUint16(30, meta.extraBytes.byteLength, true)
  view.setUint16(32, meta.commentBytes.byteLength, true)
  view.setUint16(34, meta.diskNumberStart, true)
  view.setUint16(36, meta.internalAttrs, true)
  view.setUint32(38, meta.externalAttrs >>> 0, true)
  view.setUint32(42, meta.localHeaderOffset >>> 0, true)
  header.set(meta.nameBytes, 46)
  header.set(meta.extraBytes, 46 + meta.nameBytes.byteLength)
  header.set(meta.commentBytes, 46 + meta.nameBytes.byteLength + meta.extraBytes.byteLength)
  return header
}

function writeEocd(
  entryCount: number,
  cdSize: number,
  cdOffset: number,
  commentBytes: Uint8Array,
): Uint8Array {
  const eocd = new Uint8Array(22 + commentBytes.byteLength)
  const view = new DataView(eocd.buffer)
  view.setUint32(0, EOCD_SIGNATURE, true)
  view.setUint16(4, 0, true)
  view.setUint16(6, 0, true)
  view.setUint16(8, entryCount, true)
  view.setUint16(10, entryCount, true)
  view.setUint32(12, cdSize >>> 0, true)
  view.setUint32(16, cdOffset >>> 0, true)
  view.setUint16(20, commentBytes.byteLength, true)
  eocd.set(commentBytes, 22)
  return eocd
}

/**
 * Replaces (or optionally creates) a single entry inside a ZIP archive while
 * copying EVERY untouched entry's raw local header + compressed payload bytes
 * verbatim, preserving exact SHA-256 byte-identity for all other parts.
 */
export async function replaceArchiveEntry(
  bytes: Uint8Array,
  partName: string,
  newContent: Uint8Array,
  options: ZipReplaceOptions = {},
): Promise<Uint8Array<ArrayBuffer>> {
  const target = normalizeZipPath(partName)
  const compress = options.compress ?? true
  const { entries, commentBytes } = parseCentralDirectory(bytes)

  const bodyChunks: Uint8Array[] = []
  const cdChunks: Uint8Array[] = []
  let localOffset = 0
  let replaced = false

  const preparePayload = async (raw: Uint8Array): Promise<{ method: number; payload: Uint8Array; crc: number }> => {
    const entryCrc = crc32(raw)
    if (compress && raw.byteLength > 0) {
      const deflated = await deflateRaw(raw)
      if (deflated && deflated.byteLength < raw.byteLength) {
        return { method: 8, payload: deflated, crc: entryCrc }
      }
    }
    return { method: 0, payload: raw, crc: entryCrc }
  }

  for (const entry of entries) {
    if (entry.name === target) {
      replaced = true
      const { method, payload, crc } = await preparePayload(newContent)
      const flags = (entry.flags & ~0x08) | 0x0800 // UTF-8, clear data descriptor flag
      const lh = writeLocalHeader(
        entry.rawNameBytes,
        flags,
        method,
        entry.modTime,
        entry.modDate,
        crc,
        payload.byteLength,
        newContent.byteLength,
      )
      const cd = writeCentralHeader({
        nameBytes: entry.rawNameBytes,
        extraBytes: new Uint8Array(0),
        commentBytes: entry.commentBytes,
        flags,
        method,
        modTime: entry.modTime,
        modDate: entry.modDate,
        crc32: crc,
        compressedSize: payload.byteLength,
        uncompressedSize: newContent.byteLength,
        diskNumberStart: 0,
        internalAttrs: entry.internalAttrs,
        externalAttrs: entry.externalAttrs,
        localHeaderOffset: localOffset,
      })
      bodyChunks.push(lh, payload)
      localOffset += lh.byteLength + payload.byteLength
      cdChunks.push(cd)
    } else {
      const { localHeaderStart, descriptorEnd } = getLocalEntryPayloadSlice(bytes, entry)
      const verbatimSlice = bytes.subarray(localHeaderStart, descriptorEnd)
      const cd = writeCentralHeader({
        nameBytes: entry.rawNameBytes,
        extraBytes: entry.extraBytes,
        commentBytes: entry.commentBytes,
        flags: entry.flags,
        method: entry.method,
        modTime: entry.modTime,
        modDate: entry.modDate,
        crc32: entry.crc32,
        compressedSize: entry.compressedSize,
        uncompressedSize: entry.uncompressedSize,
        diskNumberStart: entry.diskNumberStart,
        internalAttrs: entry.internalAttrs,
        externalAttrs: entry.externalAttrs,
        localHeaderOffset: localOffset,
      })
      bodyChunks.push(verbatimSlice)
      localOffset += verbatimSlice.byteLength
      cdChunks.push(cd)
    }
  }

  if (!replaced) {
    if (!options.create) {
      throw new OfficeAgentError("INVALID_PARAMS", `ZIP part "${target}" was not found in archive.`)
    }
    const nameBytes = encodeUtf8(target)
    const { method, payload, crc } = await preparePayload(newContent)
    const flags = 0x0800
    const lh = writeLocalHeader(nameBytes, flags, method, 0, 0, crc, payload.byteLength, newContent.byteLength)
    const cd = writeCentralHeader({
      nameBytes,
      extraBytes: new Uint8Array(0),
      commentBytes: new Uint8Array(0),
      flags,
      method,
      modTime: 0,
      modDate: 0,
      crc32: crc,
      compressedSize: payload.byteLength,
      uncompressedSize: newContent.byteLength,
      diskNumberStart: 0,
      internalAttrs: 0,
      externalAttrs: 0,
      localHeaderOffset: localOffset,
    })
    bodyChunks.push(lh, payload)
    localOffset += lh.byteLength + payload.byteLength
    cdChunks.push(cd)
  }

  const cdBytes = concatChunks(cdChunks)
  const eocd = writeEocd(cdChunks.length, cdBytes.byteLength, localOffset, commentBytes)
  return concatChunks([...bodyChunks, cdBytes, eocd])
}

/**
 * Builds a brand-new ZIP archive from a record of `{ path: bytes | string }`.
 * Uses stored mode (method 0) synchronously, or deflate when async `createZipArchive` is used.
 */
export async function createZipArchive(
  files: Readonly<Record<string, Uint8Array | string>>,
  options?: { compress?: boolean },
): Promise<Uint8Array<ArrayBuffer>> {
  const compress = options?.compress ?? true
  const bodyChunks: Uint8Array[] = []
  const cdChunks: Uint8Array[] = []
  let localOffset = 0

  for (const [rawName, rawValue] of Object.entries(files)) {
    const name = normalizeZipPath(rawName)
    const nameBytes = encodeUtf8(name)
    const data = typeof rawValue === "string" ? encodeUtf8(rawValue) : rawValue
    const entryCrc = crc32(data)
    let method = 0
    let payload: Uint8Array = data
    if (compress && data.byteLength > 0) {
      const deflated = await deflateRaw(data)
      if (deflated && deflated.byteLength < data.byteLength) {
        method = 8
        payload = deflated
      }
    }
    const flags = 0x0800
    const lh = writeLocalHeader(nameBytes, flags, method, 0, 0, entryCrc, payload.byteLength, data.byteLength)
    const cd = writeCentralHeader({
      nameBytes,
      extraBytes: new Uint8Array(0),
      commentBytes: new Uint8Array(0),
      flags,
      method,
      modTime: 0,
      modDate: 0,
      crc32: entryCrc,
      compressedSize: payload.byteLength,
      uncompressedSize: data.byteLength,
      diskNumberStart: 0,
      internalAttrs: 0,
      externalAttrs: 0,
      localHeaderOffset: localOffset,
    })
    bodyChunks.push(lh, payload)
    localOffset += lh.byteLength + payload.byteLength
    cdChunks.push(cd)
  }

  const cdBytes = concatChunks(cdChunks)
  const eocd = writeEocd(cdChunks.length, cdBytes.byteLength, localOffset, new Uint8Array(0))
  return concatChunks([...bodyChunks, cdBytes, eocd])
}

export function resolvePackageRelativePath(baseDir: string, target: string): string {
  const normalizedTarget = target.replace(/\\/gu, "/")
  const parts = normalizedTarget.startsWith("/")
    ? normalizedTarget.slice(1).split("/")
    : [...(baseDir ? baseDir.split("/") : []), ...normalizedTarget.split("/")]
  const resolved: string[] = []
  for (const part of parts) {
    if (!part || part === ".") continue
    if (part === "..") {
      if (resolved.length > 0) resolved.pop()
    } else {
      resolved.push(part)
    }
  }
  return resolved.join("/")
}

export function dirnameZip(path: string): string {
  const norm = normalizeZipPath(path)
  const idx = norm.lastIndexOf("/")
  return idx === -1 ? "" : norm.slice(0, idx)
}

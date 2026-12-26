import { unzipSync, zipSync } from "fflate"

export interface OfdZipLimits {
  maxEntries?: number
  maxSingleEntryBytes?: number
  maxTotalUncompressedBytes?: number
}

const DEFAULT_MAX_ENTRIES = 2000
const DEFAULT_MAX_SINGLE_ENTRY_BYTES = 32 * 1024 * 1024
const DEFAULT_MAX_TOTAL_BYTES = 128 * 1024 * 1024

export function normalizeZipPath(rawPath: string): string {
  const cleaned = rawPath.replaceAll("\\", "/").replace(/^\/+/u, "")
  const parts: string[] = []
  for (const segment of cleaned.split("/")) {
    if (!segment || segment === ".") continue
    if (segment === "..") {
      if (parts.length === 0) {
        throw new Error(`OFD archive path escapes root: ${rawPath}`)
      }
      parts.pop()
      continue
    }
    parts.push(segment)
  }
  return parts.join("/")
}

export function resolveOfdPath(baseFileOrDir: string, relativeOrAbsolute: string): string {
  const trimmed = relativeOrAbsolute.trim()
  if (!trimmed) return ""
  if (trimmed.startsWith("/")) {
    return normalizeZipPath(trimmed)
  }
  const normalizedBase = normalizeZipPath(baseFileOrDir)
  const slashIndex = normalizedBase.lastIndexOf("/")
  const baseDir = slashIndex >= 0 ? normalizedBase.slice(0, slashIndex) : ""
  return normalizeZipPath(baseDir ? `${baseDir}/${trimmed}` : trimmed)
}

export function resolveOfdDirPath(baseDir: string, relativeOrAbsolute: string): string {
  const trimmed = relativeOrAbsolute.trim()
  if (!trimmed) return ""
  if (trimmed.startsWith("/")) {
    return normalizeZipPath(trimmed)
  }
  const normalizedBase = normalizeZipPath(baseDir)
  return normalizeZipPath(normalizedBase ? `${normalizedBase}/${trimmed}` : trimmed)
}

export function unzipOfdSafe(
  bytes: Uint8Array,
  limits: OfdZipLimits = {},
): Record<string, Uint8Array> {
  const maxEntries = limits.maxEntries ?? DEFAULT_MAX_ENTRIES
  const maxSingleEntryBytes = limits.maxSingleEntryBytes ?? DEFAULT_MAX_SINGLE_ENTRY_BYTES
  const maxTotalBytes = limits.maxTotalUncompressedBytes ?? DEFAULT_MAX_TOTAL_BYTES

  let entryCount = 0
  let totalBytes = 0

  const rawFiles = unzipSync(bytes, {
    filter(file) {
      entryCount += 1
      if (entryCount > maxEntries) {
        throw new Error(`OFD archive exceeds maximum entry count (${maxEntries})`)
      }
      if (file.originalSize > maxSingleEntryBytes) {
        throw new Error(`OFD entry "${file.name}" exceeds maximum size (${maxSingleEntryBytes} bytes)`)
      }
      totalBytes += file.originalSize
      if (totalBytes > maxTotalBytes) {
        throw new Error(`OFD archive exceeds maximum uncompressed size (${maxTotalBytes} bytes)`)
      }
      return !file.name.endsWith("/")
    },
  })

  const normalized: Record<string, Uint8Array> = {}
  for (const [name, data] of Object.entries(rawFiles)) {
    const key = normalizeZipPath(name)
    if (!key) continue
    if (data.byteLength > maxSingleEntryBytes) {
      throw new Error(`OFD entry "${key}" exceeds maximum uncompressed size (${maxSingleEntryBytes} bytes)`)
    }
    normalized[key] = data
  }
  return normalized
}

export function zipOfdEntries(entries: Record<string, Uint8Array>): Uint8Array {
  const sortedKeys = Object.keys(entries).sort()
  const payload: Record<string, Uint8Array> = {}
  for (const key of sortedKeys) {
    payload[normalizeZipPath(key)] = entries[key]
  }
  return zipSync(payload, { level: 6 })
}

export function decodeUtf8(bytes: Uint8Array): string {
  return new TextDecoder("utf-8").decode(bytes)
}

export function encodeUtf8(text: string): Uint8Array {
  return new TextEncoder().encode(text)
}

export function findZipEntryCaseInsensitive(
  entries: Record<string, Uint8Array>,
  path: string,
): { path: string; bytes: Uint8Array } | undefined {
  const normalized = normalizeZipPath(path)
  if (entries[normalized]) {
    return { path: normalized, bytes: entries[normalized] }
  }
  const lower = normalized.toLowerCase()
  for (const [key, bytes] of Object.entries(entries)) {
    if (key.toLowerCase() === lower) {
      return { path: key, bytes }
    }
  }
  return undefined
}

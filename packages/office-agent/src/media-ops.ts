/**
 * Pure TypeScript, browser- and Node-safe embedded media lifecycle operations:
 *   listMedia -> inspectMedia -> sampleMedia -> extractMedia -> replaceMedia
 *   plus non-destructive OOXML playback metadata updates (`updateMediaPlayback`).
 *
 * Zero Node builtins, zero `eval`, zero external deps.
 */

import type { OfficeFormat } from "@arcships/office-interaction"
import { OfficeAgentError } from "./protocol"
import { assertXmlWellFormed, isSignedOfdPart } from "./raw-xml"
import {
  decodeUtf8,
  decodeXmlEntities,
  dirnameZip,
  encodeUtf8,
  getXmlAttr,
  isZipBytes,
  normalizeZipPath,
  replaceArchiveEntry,
  resolvePackageRelativePath,
  unzipArchive,
} from "./zip-utils"

export type V2DocumentFormat = OfficeFormat | "xlsm" | "docm" | "pptm"

export type MediaKind = "video" | "audio" | "image" | "captions" | "other"

export interface MediaBookmark {
  name: string
  timeMs: number
}

export interface MediaPlaybackInfo {
  trimStartMs?: number
  trimEndMs?: number
  fadeInMs?: number
  fadeOutMs?: number
  autoplay?: boolean
  loop?: boolean
  muted?: boolean
  volume?: number
  poster?: string
  captions?: string
}

export interface WebVttCue {
  startMs: number
  endMs: number
  text: string
}

export interface MediaItem {
  part: string
  kind: MediaKind
  mimeType: string
  byteLength: number
  sha256: string
  handle?: string
  slideIndex?: number
  elementId?: string
}

export interface MediaInspection extends MediaItem {
  playback?: MediaPlaybackInfo
  bookmarks?: MediaBookmark[]
  captions?: WebVttCue[]
  externalLinks?: string[]
}

export interface MediaTarget {
  part?: string
  handle?: string
}

export interface ExtractMediaOptions extends MediaTarget {
  encoding?: "bytes" | "base64"
}

export interface ExtractMediaResult {
  part: string
  mimeType: string
  byteLength: number
  sha256: string
  bytes?: Uint8Array
  base64?: string
}

export interface ReadMediaOptions extends MediaTarget {
  maxBytes?: number
}

export interface MediaContentBlock {
  type: "image" | "audio"
  data: string
  mimeType: string
}

export interface ReadMediaResult {
  part: string
  mimeType: string
  byteLength: number
  sha256: string
  mediaBlock: MediaContentBlock
}

export interface ReplaceMediaOptions extends MediaTarget {
  replacement: Uint8Array | string
  mimeType?: string
}

export interface ReplaceMediaResult {
  bytes: Uint8Array<ArrayBuffer>
  part: string
  oldSha256: string
  newSha256: string
  mimeType: string
}

export interface UpdateMediaPlaybackOptions extends MediaTarget {
  trimStartMs?: number
  trimEndMs?: number
  fadeInMs?: number
  fadeOutMs?: number
  autoplay?: boolean
  loop?: boolean
  muted?: boolean
  volume?: number
  poster?: string
  captions?: string
}

export interface UpdateMediaPlaybackResult {
  bytes: Uint8Array<ArrayBuffer>
  handle: string
  part?: string
  playback: MediaPlaybackInfo
}

export type MediaAsrHook = (input: {
  part: string
  mimeType: string
  bytes: Uint8Array
}) => Promise<string> | string

export type MediaFrameHook = (input: {
  part: string
  mimeType: string
  bytes: Uint8Array
  timestampsMs: number[]
}) => Promise<Array<{ timestampMs: number; mimeType: string; data: string }>> | Array<{ timestampMs: number; mimeType: string; data: string }>

export interface SampleMediaOptions extends MediaTarget {
  timestampsMs?: number[]
  includeCaptions?: boolean
  useAsrHook?: boolean
  asrHook?: MediaAsrHook
  frameHook?: MediaFrameHook
}

export interface SampleMediaResult {
  part: string
  captions: WebVttCue[]
  frames: Array<{ timestampMs: number; mimeType: string; data: string }>
  transcript?: string
  warnings: string[]
}

const DEFAULT_READ_MEDIA_MAX_BYTES = 20 * 1024 * 1024

// ---------------------------------------------------------------------------
// Pure-TS synchronous SHA-256 (FIPS 180-4) — browser & Node safe
// ---------------------------------------------------------------------------

const SHA256_K = new Uint32Array([
  0x428a2f98, 0x71374491, 0xb5c0fbcf, 0xe9b5dba5, 0x3956c25b, 0x59f111f1, 0x923f82a4, 0xab1c5ed5,
  0xd807aa98, 0x12835b01, 0x243185be, 0x550c7dc3, 0x72be5d74, 0x80deb1fe, 0x9bdc06a7, 0xc19bf174,
  0xe49b69c1, 0xefbe4786, 0x0fc19dc6, 0x240ca1cc, 0x2de92c6f, 0x4a7484aa, 0x5cb0a9dc, 0x76f988da,
  0x983e5152, 0xa831c66d, 0xb00327c8, 0xbf597fc7, 0xc6e00bf3, 0xd5a79147, 0x06ca6351, 0x14292967,
  0x27b70a85, 0x2e1b2138, 0x4d2c6dfc, 0x53380d13, 0x650a7354, 0x766a0abb, 0x81c2c92e, 0x92722c85,
  0xa2bfe8a1, 0xa81a664b, 0xc24b8b70, 0xc76c51a3, 0xd192e819, 0xd6990624, 0xf40e3585, 0x106aa070,
  0x19a4c116, 0x1e376c08, 0x2748774c, 0x34b0bcb5, 0x391c0cb3, 0x4ed8aa4a, 0x5b9cca4f, 0x682e6ff3,
  0x748f82ee, 0x78a5636f, 0x84c87814, 0x8cc70208, 0x90befffa, 0xa4506ceb, 0xbef9a3f7, 0xc67178f2,
])

function rotr(value: number, bits: number): number {
  return (value >>> bits) | (value << (32 - bits))
}

export function sha256Hex(bytes: Uint8Array): string {
  const len = bytes.byteLength
  const bitLenHi = Math.floor((len * 8) / 0x100000000)
  const bitLenLo = (len * 8) >>> 0
  const paddedLen = Math.ceil((len + 9) / 64) * 64
  const padded = new Uint8Array(paddedLen)
  padded.set(bytes, 0)
  padded[len] = 0x80
  const view = new DataView(padded.buffer)
  view.setUint32(paddedLen - 8, bitLenHi, false)
  view.setUint32(paddedLen - 4, bitLenLo, false)

  let h0 = 0x6a09e667
  let h1 = 0xbb67ae85
  let h2 = 0x3c6ef372
  let h3 = 0xa54ff53a
  let h4 = 0x510e527f
  let h5 = 0x9b05688c
  let h6 = 0x1f83d9ab
  let h7 = 0x5be0cd19
  const w = new Uint32Array(64)

  for (let offset = 0; offset < paddedLen; offset += 64) {
    for (let i = 0; i < 16; i += 1) {
      w[i] = view.getUint32(offset + i * 4, false)
    }
    for (let i = 16; i < 64; i += 1) {
      const s0 = rotr(w[i - 15]!, 7) ^ rotr(w[i - 15]!, 18) ^ (w[i - 15]! >>> 3)
      const s1 = rotr(w[i - 2]!, 17) ^ rotr(w[i - 2]!, 19) ^ (w[i - 2]! >>> 10)
      w[i] = (w[i - 16]! + s0 + w[i - 7]! + s1) >>> 0
    }

    let a = h0
    let b = h1
    let c = h2
    let d = h3
    let e = h4
    let f = h5
    let g = h6
    let h = h7

    for (let i = 0; i < 64; i += 1) {
      const S1 = rotr(e, 6) ^ rotr(e, 11) ^ rotr(e, 25)
      const ch = (e & f) ^ (~e & g)
      const temp1 = (h + S1 + ch + SHA256_K[i]! + w[i]!) >>> 0
      const S0 = rotr(a, 2) ^ rotr(a, 13) ^ rotr(a, 22)
      const maj = (a & b) ^ (a & c) ^ (b & c)
      const temp2 = (S0 + maj) >>> 0

      h = g
      g = f
      f = e
      e = (d + temp1) >>> 0
      d = c
      c = b
      b = a
      a = (temp1 + temp2) >>> 0
    }

    h0 = (h0 + a) >>> 0
    h1 = (h1 + b) >>> 0
    h2 = (h2 + c) >>> 0
    h3 = (h3 + d) >>> 0
    h4 = (h4 + e) >>> 0
    h5 = (h5 + f) >>> 0
    h6 = (h6 + g) >>> 0
    h7 = (h7 + h) >>> 0
  }

  return [h0, h1, h2, h3, h4, h5, h6, h7]
    .map((word) => word.toString(16).padStart(8, "0"))
    .join("")
}

// ---------------------------------------------------------------------------
// Pure-TS base64 helpers (browser & Node safe, zero Buffer)
// ---------------------------------------------------------------------------

const BASE64_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

export function bytesToBase64(bytes: Uint8Array): string {
  if (typeof globalThis.btoa === "function") {
    let binary = ""
    const chunkSize = 0x8000
    for (let i = 0; i < bytes.byteLength; i += chunkSize) {
      const end = Math.min(i + chunkSize, bytes.byteLength)
      const sub = bytes.subarray(i, end)
      for (let j = 0; j < sub.byteLength; j += 1) {
        binary += String.fromCharCode(sub[j]!)
      }
    }
    return globalThis.btoa(binary)
  }
  let out = ""
  for (let i = 0; i < bytes.byteLength; i += 3) {
    const b0 = bytes[i]!
    const b1 = i + 1 < bytes.byteLength ? bytes[i + 1]! : 0
    const b2 = i + 2 < bytes.byteLength ? bytes[i + 2]! : 0
    const triplet = (b0 << 16) | (b1 << 8) | b2
    out += BASE64_ALPHABET[(triplet >>> 18) & 63]!
    out += BASE64_ALPHABET[(triplet >>> 12) & 63]!
    out += i + 1 < bytes.byteLength ? BASE64_ALPHABET[(triplet >>> 6) & 63]! : "="
    out += i + 2 < bytes.byteLength ? BASE64_ALPHABET[triplet & 63]! : "="
  }
  return out
}

export function base64ToBytes(input: string): Uint8Array {
  const cleaned = input.replace(/^data:[^;,]+(?:;charset=[^;,]+)?;base64,/iu, "").replace(/\s+/gu, "")
  if (typeof globalThis.atob === "function") {
    const binary = globalThis.atob(cleaned)
    const out = new Uint8Array(binary.length)
    for (let i = 0; i < binary.length; i += 1) {
      out[i] = binary.charCodeAt(i)
    }
    return out
  }
  const rev = new Int16Array(128).fill(-1)
  for (let i = 0; i < BASE64_ALPHABET.length; i += 1) {
    rev[BASE64_ALPHABET.charCodeAt(i)] = i
  }
  const bytes: number[] = []
  for (let i = 0; i < cleaned.length; i += 4) {
    const c0 = rev[cleaned.charCodeAt(i)] ?? 0
    const c1 = rev[cleaned.charCodeAt(i + 1)] ?? 0
    const ch2 = cleaned[i + 2]
    const ch3 = cleaned[i + 3]
    const c2 = ch2 && ch2 !== "=" ? (rev[ch2.charCodeAt(0)] ?? 0) : 0
    const c3 = ch3 && ch3 !== "=" ? (rev[ch3.charCodeAt(0)] ?? 0) : 0
    const triplet = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3
    bytes.push((triplet >>> 16) & 0xff)
    if (ch2 && ch2 !== "=") bytes.push((triplet >>> 8) & 0xff)
    if (ch3 && ch3 !== "=") bytes.push(triplet & 0xff)
  }
  return Uint8Array.from(bytes)
}

// ---------------------------------------------------------------------------
// MIME types, part discovery, relationships
// ---------------------------------------------------------------------------

const EXTENSION_MIME: Readonly<Record<string, string>> = Object.freeze({
  webm: "video/webm",
  mp4: "video/mp4",
  m4v: "video/mp4",
  mov: "video/quicktime",
  avi: "video/x-msvideo",
  mkv: "video/x-matroska",
  wav: "audio/x-wav",
  mp3: "audio/mpeg",
  m4a: "audio/mp4",
  ogg: "audio/ogg",
  oga: "audio/ogg",
  flac: "audio/flac",
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  svg: "image/svg+xml",
  bmp: "image/bmp",
  tif: "image/tiff",
  tiff: "image/tiff",
  vtt: "text/vtt",
  srt: "application/x-subrip",
  ttml: "application/ttml+xml",
})

function getExtension(part: string): string {
  const slash = part.lastIndexOf("/")
  const base = slash === -1 ? part : part.slice(slash + 1)
  const dot = base.lastIndexOf(".")
  return dot === -1 ? "" : base.slice(dot + 1).toLowerCase()
}

function classifyMediaKind(mimeType: string, ext: string): MediaKind {
  const lower = mimeType.toLowerCase()
  if (lower.startsWith("video/") || ext === "webm" || ext === "mp4" || ext === "m4v" || ext === "mov" || ext === "avi" || ext === "mkv") {
    return "video"
  }
  if (lower.startsWith("audio/") || ext === "wav" || ext === "mp3" || ext === "m4a" || ext === "ogg" || ext === "oga" || ext === "flac") {
    return "audio"
  }
  if (lower.startsWith("image/") || ext === "png" || ext === "jpg" || ext === "jpeg" || ext === "gif" || ext === "webp" || ext === "svg" || ext === "bmp" || ext === "tif" || ext === "tiff") {
    return "image"
  }
  if (lower === "text/vtt" || lower === "application/x-subrip" || lower === "application/ttml+xml" || ext === "vtt" || ext === "srt" || ext === "ttml") {
    return "captions"
  }
  return "other"
}

function parseContentTypes(entries: Map<string, Uint8Array>): {
  defaults: Map<string, string>
  overrides: Map<string, string>
} {
  const defaults = new Map<string, string>()
  const overrides = new Map<string, string>()
  const ctBytes = entries.get("[Content_Types].xml")
  if (!ctBytes) return { defaults, overrides }
  const xml = decodeUtf8(ctBytes)

  const defRegex = /<Default\b([^>]*?)\/?>/giu
  let match: RegExpExecArray | null
  while ((match = defRegex.exec(xml)) !== null) {
    const ext = getXmlAttr(match[1] ?? "", "Extension")?.toLowerCase()
    const contentType = getXmlAttr(match[1] ?? "", "ContentType")
    if (ext && contentType) defaults.set(ext, contentType)
  }

  const ovrRegex = /<Override\b([^>]*?)\/?>/giu
  while ((match = ovrRegex.exec(xml)) !== null) {
    const partName = getXmlAttr(match[1] ?? "", "PartName")
    const contentType = getXmlAttr(match[1] ?? "", "ContentType")
    if (partName && contentType) {
      overrides.set(normalizeZipPath(partName.replace(/^\/+/u, "")).toLowerCase(), contentType)
    }
  }
  return { defaults, overrides }
}

function resolveMimeType(
  part: string,
  contentTypes: { defaults: Map<string, string>; overrides: Map<string, string> },
): string {
  const ovr = contentTypes.overrides.get(normalizeZipPath(part).toLowerCase())
  if (ovr) return ovr
  const ext = getExtension(part)
  if (ext) {
    const def = contentTypes.defaults.get(ext)
    if (def) return def
    const mapped = EXTENSION_MIME[ext]
    if (mapped) return mapped
  }
  return "application/octet-stream"
}

interface RelEntry {
  id: string
  type: string
  target: string
  targetMode?: string
  resolvedPart?: string
}

function parseRelationships(xml: string, ownerPart: string): RelEntry[] {
  const baseDir = dirnameZip(ownerPart)
  const rels: RelEntry[] = []
  const regex = /<Relationship\b([^>]*?)\/?>/giu
  let match: RegExpExecArray | null
  while ((match = regex.exec(xml)) !== null) {
    const attrs = match[1] ?? ""
    const id = getXmlAttr(attrs, "Id") ?? ""
    const type = getXmlAttr(attrs, "Type") ?? ""
    const target = getXmlAttr(attrs, "Target") ?? ""
    const targetMode = getXmlAttr(attrs, "TargetMode")
    if (!id) continue
    const entry: RelEntry = { id, type, target, targetMode }
    if (targetMode !== "External" && target && target !== "NULL") {
      entry.resolvedPart = resolvePackageRelativePath(baseDir, target)
    }
    rels.push(entry)
  }
  return rels
}

function isMediaPart(part: string, format: V2DocumentFormat): boolean {
  const lower = normalizeZipPath(part).toLowerCase()
  if (lower.startsWith("ppt/media/") || lower.startsWith("word/media/") || lower.startsWith("xl/media/")) {
    return true
  }
  if (format === "ofd" || lower.includes("/res/") || lower.startsWith("res/") || lower.includes("/attachs/") || lower.startsWith("attachs/")) {
    const ext = getExtension(lower)
    if (ext in EXTENSION_MIME) return true
  }
  return false
}

function getSlideNumbers(entries: Map<string, Uint8Array>): number[] {
  const nums: number[] = []
  for (const key of entries.keys()) {
    const match = /^ppt\/slides\/slide(\d+)\.xml$/iu.exec(normalizeZipPath(key))
    if (match) nums.push(Number(match[1]))
  }
  nums.sort((a, b) => a - b)
  return nums
}

interface SlidePicBinding {
  slideIndex: number
  elementId: string
  handle: string
  primaryParts: string[]
  posterPart?: string
  posterRelId?: string
  captionParts: string[]
  externalLinks: string[]
  picXml: string
}

function parseSlidePicBindings(entries: Map<string, Uint8Array>): SlidePicBinding[] {
  const bindings: SlidePicBinding[] = []
  for (const slideNum of getSlideNumbers(entries)) {
    const slidePart = `ppt/slides/slide${slideNum}.xml`
    const relsPart = `ppt/slides/_rels/slide${slideNum}.xml.rels`
    const slideBytes = entries.get(slidePart)
    if (!slideBytes) continue
    const slideXml = decodeUtf8(slideBytes)
    const relsBytes = entries.get(relsPart)
    const rels = relsBytes ? parseRelationships(decodeUtf8(relsBytes), slidePart) : []
    const relById = new Map(rels.map((r) => [r.id, r]))

    const picRegex = /<p:pic\b[\s\S]*?<\/p:pic>/gu
    let picMatch: RegExpExecArray | null
    while ((picMatch = picRegex.exec(slideXml)) !== null) {
      const picXml = picMatch[0]
      const cNvPrMatch = /<p:cNvPr\b([^>]*?)(?:\/?>)/u.exec(picXml)
      const elementId = cNvPrMatch ? getXmlAttr(cNvPrMatch[1] ?? "", "id") : undefined
      if (!elementId) continue

      const primaryParts: string[] = []
      const captionParts: string[] = []
      const externalLinks: string[] = []
      let posterPart: string | undefined
      let posterRelId: string | undefined

      const addRelRef = (rId: string | undefined, isPoster: boolean): void => {
        if (!rId) return
        const rel = relById.get(rId)
        if (!rel) return
        if (rel.targetMode === "External") {
          externalLinks.push(rel.target)
          return
        }
        if (!rel.resolvedPart) return
        if (isPoster) {
          posterPart = rel.resolvedPart
          posterRelId = rId
        } else if (getExtension(rel.resolvedPart) === "vtt") {
          if (!captionParts.includes(rel.resolvedPart)) captionParts.push(rel.resolvedPart)
        } else if (!primaryParts.includes(rel.resolvedPart)) {
          primaryParts.push(rel.resolvedPart)
        }
      }

      const vidLink = /<a:videoFile\b([^>]*?)\/?>/u.exec(picXml)
      if (vidLink) addRelRef(getXmlAttr(vidLink[1] ?? "", "r:link"), false)
      const audLink = /<a:audioFile\b([^>]*?)\/?>/u.exec(picXml)
      if (audLink) addRelRef(getXmlAttr(audLink[1] ?? "", "r:link"), false)

      const p14Regex = /<p14:media\b([^>]*?)(?:>|\/?>)/gu
      let p14Match: RegExpExecArray | null
      while ((p14Match = p14Regex.exec(picXml)) !== null) {
        addRelRef(getXmlAttr(p14Match[1] ?? "", "r:embed"), false)
        addRelRef(getXmlAttr(p14Match[1] ?? "", "r:link"), false)
      }

      const blipMatch = /<a:blip\b([^>]*?)(?:>|\/?>)/u.exec(picXml)
      if (blipMatch) {
        addRelRef(getXmlAttr(blipMatch[1] ?? "", "r:embed"), true)
      }

      bindings.push({
        slideIndex: slideNum - 1,
        elementId,
        handle: `pptx:s${slideNum - 1}:el${elementId}`,
        primaryParts,
        posterPart,
        posterRelId,
        captionParts,
        externalLinks,
        picXml,
      })
    }
  }
  return bindings
}

function buildMediaInventory(
  entries: Map<string, Uint8Array>,
  format: V2DocumentFormat,
): { items: MediaItem[]; bindings: SlidePicBinding[] } {
  const contentTypes = parseContentTypes(entries)
  const bindings = format === "pptx" || format === "pptm" ? parseSlidePicBindings(entries) : []

  // Map part -> primary binding (prefer video/audio/p14:media ownership over poster blip).
  const partOwner = new Map<string, { handle: string; slideIndex: number; elementId: string }>()
  for (const b of bindings) {
    for (const part of b.primaryParts) {
      if (!partOwner.has(part.toLowerCase())) {
        partOwner.set(part.toLowerCase(), {
          handle: b.handle,
          slideIndex: b.slideIndex,
          elementId: b.elementId,
        })
      }
    }
  }
  for (const b of bindings) {
    if (b.posterPart && !partOwner.has(b.posterPart.toLowerCase())) {
      partOwner.set(b.posterPart.toLowerCase(), {
        handle: b.handle,
        slideIndex: b.slideIndex,
        elementId: b.elementId,
      })
    }
  }

  const parts = Array.from(entries.keys())
    .map((p) => normalizeZipPath(p))
    .filter((p) => isMediaPart(p, format))
    .sort((a, b) => a.localeCompare(b))

  const items: MediaItem[] = parts.map((part) => {
    const data = entries.get(part)!
    const mimeType = resolveMimeType(part, contentTypes)
    const ext = getExtension(part)
    const kind = classifyMediaKind(mimeType, ext)
    const owner = partOwner.get(part.toLowerCase())
    const item: MediaItem = {
      part,
      kind,
      mimeType,
      byteLength: data.byteLength,
      sha256: sha256Hex(data),
    }
    if (owner) {
      item.handle = owner.handle
      item.slideIndex = owner.slideIndex
      item.elementId = owner.elementId
    }
    return item
  })

  return { items, bindings }
}

function parsePptxMediaHandle(raw: string): { slideIndex: number; elementId?: string; mediaId?: string } | null {
  const elMatch = /^pptx:s(\d+):el([A-Za-z0-9_-]+)$/u.exec(raw)
  if (elMatch) {
    return { slideIndex: Number(elMatch[1]), elementId: elMatch[2] }
  }
  const medMatch = /^pptx:s(\d+):media:([A-Za-z0-9_-]+)$/u.exec(raw)
  if (medMatch) {
    return { slideIndex: Number(medMatch[1]), mediaId: medMatch[2] }
  }
  return null
}

function resolveTargetItem(
  items: MediaItem[],
  bindings: SlidePicBinding[],
  target: MediaTarget,
): { item: MediaItem; binding?: SlidePicBinding } {
  if (target.part) {
    const norm = normalizeZipPath(target.part).toLowerCase()
    const item = items.find((m) => m.part.toLowerCase() === norm)
    if (!item) {
      throw new OfficeAgentError("INVALID_PARAMS", `MEDIA_NOT_FOUND: part "${target.part}" not found.`, {
        data: { code: "MEDIA_NOT_FOUND", part: target.part },
      })
    }
    const binding = bindings.find(
      (b) => b.primaryParts.some((p) => p.toLowerCase() === norm) || b.posterPart?.toLowerCase() === norm,
    )
    return { item, binding }
  }

  if (target.handle) {
    const parsed = parsePptxMediaHandle(target.handle)
    if (parsed?.elementId) {
      const binding = bindings.find(
        (b) => b.slideIndex === parsed.slideIndex && b.elementId === parsed.elementId,
      )
      if (binding) {
        const primary = binding.primaryParts[0] ?? binding.posterPart
        if (primary) {
          const item = items.find((m) => m.part.toLowerCase() === primary.toLowerCase())
          if (item) return { item, binding }
        }
      }
    }
    if (parsed?.mediaId) {
      const idxMatch = /^m(\d+)$/iu.exec(parsed.mediaId)
      if (idxMatch) {
        const onSlide = items.filter((m) => m.slideIndex === parsed.slideIndex)
        const idx = Number(idxMatch[1])
        const item = onSlide[idx] ?? onSlide[idx - 1]
        if (item) {
          const binding = bindings.find((b) => b.handle === item.handle)
          return { item, binding }
        }
      }
    }
    const byHandle = items.find((m) => m.handle === target.handle)
    if (byHandle) {
      const binding = bindings.find((b) => b.handle === target.handle)
      return { item: byHandle, binding }
    }
    throw new OfficeAgentError("INVALID_PARAMS", `MEDIA_NOT_FOUND: handle "${target.handle}" not found.`, {
      data: { code: "MEDIA_NOT_FOUND", handle: target.handle },
    })
  }

  throw new OfficeAgentError("INVALID_PARAMS", 'Media operation requires either "part" or "handle".', {
    data: { code: "MEDIA_NOT_FOUND" },
  })
}

// ---------------------------------------------------------------------------
// WebVTT parser
// ---------------------------------------------------------------------------

function parseVttTimestampMs(raw: string): number | null {
  const trimmed = raw.trim()
  const full = /^(\d{2,}):(\d{2}):(\d{2})[.,](\d{3})$/u.exec(trimmed)
  if (full) {
    return (
      Number(full[1]) * 3_600_000 +
      Number(full[2]) * 60_000 +
      Number(full[3]) * 1_000 +
      Number(full[4])
    )
  }
  const short = /^(\d{2}):(\d{2})[.,](\d{3})$/u.exec(trimmed)
  if (short) {
    return Number(short[1]) * 60_000 + Number(short[2]) * 1_000 + Number(short[3])
  }
  return null
}

export function parseWebVtt(vttText: string): WebVttCue[] {
  const cues: WebVttCue[] = []
  const normalized = vttText.replace(/\r\n/gu, "\n").replace(/\r/gu, "\n")
  const blocks = normalized.split(/\n{2,}/u)

  for (const block of blocks) {
    const lines = block
      .split("\n")
      .map((l) => l.trimEnd())
      .filter((l) => l.length > 0)
    if (lines.length === 0) continue
    if (lines[0]!.startsWith("WEBVTT") || lines[0]!.startsWith("NOTE")) continue

    let arrowIdx = -1
    for (let i = 0; i < lines.length; i += 1) {
      if (lines[i]!.includes("-->")) {
        arrowIdx = i
        break
      }
    }
    if (arrowIdx === -1) continue
    const timingLine = lines[arrowIdx]!
    const parts = timingLine.split("-->")
    if (parts.length < 2) continue
    const startMs = parseVttTimestampMs(parts[0]!)
    const endToken = parts[1]!.trim().split(/\s+/u)[0] ?? ""
    const endMs = parseVttTimestampMs(endToken)
    if (startMs === null || endMs === null) continue
    const text = lines.slice(arrowIdx + 1).join("\n").trim()
    cues.push({ startMs, endMs, text })
  }

  return cues
}

// ---------------------------------------------------------------------------
// Playback XML extraction
// ---------------------------------------------------------------------------

function findMediaNodeBlocksForShape(xml: string, elementId: string): Array<{ start: number; end: number; tag: string; content: string }> {
  const blocks: Array<{ start: number; end: number; tag: string; content: string }> = []
  const regex = /<p:(video|audio)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
  let match: RegExpExecArray | null
  while ((match = regex.exec(xml)) !== null) {
    const content = match[0]
    const tgtRegex = new RegExp(`<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${escapeRegex(elementId)}["']`, "u")
    if (tgtRegex.test(content)) {
      blocks.push({ start: match.index, end: match.index + content.length, tag: match[1]!, content })
    }
  }
  return blocks
}

function escapeRegex(value: string): string {
  return value.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
}

function readPlaybackFromSlideXml(
  slideXml: string,
  binding: SlidePicBinding,
): { playback: MediaPlaybackInfo; bookmarks: MediaBookmark[] } {
  const playback: MediaPlaybackInfo = {}
  const bookmarks: MediaBookmark[] = []

  // Read <p14:trim>, <p14:fade>, <p14:bmkLst> inside the element's <p:pic>.
  const trimMatch = /<p14:trim\b([^>]*?)\/?>/u.exec(binding.picXml)
  if (trimMatch) {
    const st = getXmlAttr(trimMatch[1] ?? "", "st")
    const end = getXmlAttr(trimMatch[1] ?? "", "end")
    if (st !== undefined && Number.isFinite(Number(st))) playback.trimStartMs = Number(st)
    if (end !== undefined && Number.isFinite(Number(end))) playback.trimEndMs = Number(end)
  }

  const fadeMatch = /<p14:fade\b([^>]*?)\/?>/u.exec(binding.picXml)
  if (fadeMatch) {
    const fadeIn = getXmlAttr(fadeMatch[1] ?? "", "in")
    const fadeOut = getXmlAttr(fadeMatch[1] ?? "", "out")
    if (fadeIn !== undefined && Number.isFinite(Number(fadeIn))) playback.fadeInMs = Number(fadeIn)
    if (fadeOut !== undefined && Number.isFinite(Number(fadeOut))) playback.fadeOutMs = Number(fadeOut)
  }

  const bmkRegex = /<p14:bmk\b([^>]*?)\/?>/gu
  let bmkMatch: RegExpExecArray | null
  while ((bmkMatch = bmkRegex.exec(binding.picXml)) !== null) {
    const name = getXmlAttr(bmkMatch[1] ?? "", "name") ?? ""
    const time = getXmlAttr(bmkMatch[1] ?? "", "time")
    if (time !== undefined && Number.isFinite(Number(time))) {
      bookmarks.push({ name, timeMs: Number(time) })
    }
  }

  if (binding.posterPart) playback.poster = binding.posterPart
  if (binding.captionParts[0]) playback.captions = binding.captionParts[0]

  // Read <p:cMediaNode> volume/mute/repeatCount from slide timing.
  const mediaNodes = findMediaNodeBlocksForShape(slideXml, binding.elementId)
  if (mediaNodes.length > 0) {
    const nodeXml = mediaNodes[0]!.content
    const cmnMatch = /<p:cMediaNode\b([^>]*?)>/u.exec(nodeXml)
    if (cmnMatch) {
      const vol = getXmlAttr(cmnMatch[1] ?? "", "vol")
      const mute = getXmlAttr(cmnMatch[1] ?? "", "mute")
      if (vol !== undefined && Number.isFinite(Number(vol))) {
        playback.volume = Number(vol) / 100000
      }
      if (mute !== undefined) {
        playback.muted = mute === "1" || mute.toLowerCase() === "true"
      } else {
        playback.muted = false
      }
    }
    const cTnMatch = /<p:cTn\b([^>]*?)\/?>/u.exec(nodeXml)
    if (cTnMatch) {
      const repeat = getXmlAttr(cTnMatch[1] ?? "", "repeatCount")
      playback.loop = repeat === "indefinite"
    }
  }

  // Read autoplay from innermost <p:par> with <p:cmd type="call" cmd="play"> targeting this shape.
  const parSpidRegex = new RegExp(`<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${escapeRegex(binding.elementId)}["']`, "u")
  const parRegex = /<p:par>\s*<p:cTn\b([^>]*?)>(?:(?!<p:par>)[\s\S])*?<\/p:par>/gu
  let parMatch: RegExpExecArray | null
  while ((parMatch = parRegex.exec(slideXml)) !== null) {
    const block = parMatch[0]
    if (block.includes('cmd="play"') && parSpidRegex.test(block)) {
      const nodeType = getXmlAttr(parMatch[1] ?? "", "nodeType")
      playback.autoplay = nodeType === "withEffect" || nodeType === "afterEffect"
      break
    }
  }

  return { playback, bookmarks }
}

function setOrRemoveXmlAttr(tagOpen: string, name: string, value: string | undefined): string {
  const attrRegex = new RegExp(`\\s+${escapeRegex(name)}\\s*=\\s*(?:"[^"]*"|'[^']*')`, "u")
  if (value === undefined) {
    return tagOpen.replace(attrRegex, "")
  }
  const replacement = ` ${name}="${value}"`
  if (attrRegex.test(tagOpen)) {
    return tagOpen.replace(attrRegex, replacement)
  }
  const closeIdx = tagOpen.endsWith("/>") ? tagOpen.length - 2 : tagOpen.length - 1
  return tagOpen.slice(0, closeIdx) + replacement + tagOpen.slice(closeIdx)
}

function updateP14MediaInPic(
  picXml: string,
  opts: UpdateMediaPlaybackOptions,
): string {
  const wantsTrim = opts.trimStartMs !== undefined || opts.trimEndMs !== undefined
  const wantsFade = opts.fadeInMs !== undefined || opts.fadeOutMs !== undefined
  if (!wantsTrim && !wantsFade) return picXml

  // Case 1: <p14:media ...>...</p14:media>
  const mediaBlockRegex = /<p14:media\b([^>]*?)>([\s\S]*?)<\/p14:media>/u
  const mediaSelfRegex = /<p14:media\b([^>]*?)\/>/u

  const applyChildren = (inner: string): string => {
    let next = inner

    if (wantsTrim) {
      const existingTrim = /<p14:trim\b([^>]*?)\/>/u.exec(next)
      let st = existingTrim ? getXmlAttr(existingTrim[1] ?? "", "st") : undefined
      let end = existingTrim ? getXmlAttr(existingTrim[1] ?? "", "end") : undefined
      if (opts.trimStartMs !== undefined) st = String(Math.max(0, Math.round(opts.trimStartMs)))
      if (opts.trimEndMs !== undefined) end = String(Math.max(0, Math.round(opts.trimEndMs)))
      const trimAttrs = [
        st !== undefined ? `st="${st}"` : "",
        end !== undefined ? `end="${end}"` : "",
      ].filter(Boolean).join(" ")
      const trimTag = `<p14:trim ${trimAttrs}/>`
      if (existingTrim) {
        next = next.replace(existingTrim[0], trimTag)
      } else {
        // OOXML CT_Media sequence: p14:trim precedes p14:fade, p14:bmkLst, p14:extLst.
        next = trimTag + next
      }
    }

    if (wantsFade) {
      const existingFade = /<p14:fade\b([^>]*?)\/>/u.exec(next)
      let fadeIn = existingFade ? getXmlAttr(existingFade[1] ?? "", "in") : undefined
      let fadeOut = existingFade ? getXmlAttr(existingFade[1] ?? "", "out") : undefined
      if (opts.fadeInMs !== undefined) fadeIn = String(Math.max(0, Math.round(opts.fadeInMs)))
      if (opts.fadeOutMs !== undefined) fadeOut = String(Math.max(0, Math.round(opts.fadeOutMs)))
      const fadeAttrs = [
        fadeIn !== undefined ? `in="${fadeIn}"` : "",
        fadeOut !== undefined ? `out="${fadeOut}"` : "",
      ].filter(Boolean).join(" ")
      const fadeTag = `<p14:fade ${fadeAttrs}/>`
      if (existingFade) {
        next = next.replace(existingFade[0], fadeTag)
      } else {
        const afterTrim = /<p14:trim\b[^>]*\/>/u.exec(next)
        if (afterTrim) {
          const insertPos = afterTrim.index + afterTrim[0].length
          next = next.slice(0, insertPos) + fadeTag + next.slice(insertPos)
        } else {
          next = fadeTag + next
        }
      }
    }

    return next
  }

  if (mediaBlockRegex.test(picXml)) {
    return picXml.replace(mediaBlockRegex, (_full, attrs: string, inner: string) => {
      return `<p14:media${attrs}>${applyChildren(inner)}</p14:media>`
    })
  }
  if (mediaSelfRegex.test(picXml)) {
    return picXml.replace(mediaSelfRegex, (_full, attrs: string) => {
      return `<p14:media${attrs}>${applyChildren("")}</p14:media>`
    })
  }
  return picXml
}

// ---------------------------------------------------------------------------
// Public API
// ---------------------------------------------------------------------------

export async function listMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
): Promise<MediaItem[]> {
  if (format === "pdf" || !isZipBytes(bytes)) return []
  const entries = await unzipArchive(bytes)
  return buildMediaInventory(entries, format).items
}

export async function inspectMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  target: MediaTarget,
): Promise<MediaInspection> {
  if (format === "pdf" || !isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Media inspection is not supported for format "${format}".`)
  }
  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item, binding } = resolveTargetItem(items, bindings, target)
  const inspection: MediaInspection = { ...item }

  if (item.kind === "captions") {
    const raw = entries.get(item.part)
    if (raw) inspection.captions = parseWebVtt(decodeUtf8(raw))
  }

  if (binding && (format === "pptx" || format === "pptm")) {
    const slidePart = `ppt/slides/slide${binding.slideIndex + 1}.xml`
    const slideBytes = entries.get(slidePart)
    if (slideBytes) {
      const { playback, bookmarks } = readPlaybackFromSlideXml(decodeUtf8(slideBytes), binding)
      inspection.playback = playback
      if (bookmarks.length > 0) inspection.bookmarks = bookmarks
    }
    if (binding.externalLinks.length > 0) {
      inspection.externalLinks = [...binding.externalLinks]
    }
    const vttPart = binding.captionParts[0] ?? items.find((m) => m.kind === "captions")?.part
    if (vttPart) {
      const vttBytes = entries.get(vttPart)
      if (vttBytes) inspection.captions = parseWebVtt(decodeUtf8(vttBytes))
    }
  }

  return inspection
}

export async function extractMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  target: ExtractMediaOptions,
): Promise<ExtractMediaResult> {
  if (format === "pdf" || !isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Media extraction is not supported for format "${format}".`)
  }
  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item } = resolveTargetItem(items, bindings, target)
  const raw = entries.get(item.part)
  if (!raw) {
    throw new OfficeAgentError("INVALID_PARAMS", `MEDIA_NOT_FOUND: part "${item.part}" missing from archive.`, {
      data: { code: "MEDIA_NOT_FOUND", part: item.part },
    })
  }
  const encoding = target.encoding ?? "bytes"
  const result: ExtractMediaResult = {
    part: item.part,
    mimeType: item.mimeType,
    byteLength: raw.byteLength,
    sha256: item.sha256,
  }
  if (encoding === "base64") {
    result.base64 = bytesToBase64(raw)
  } else {
    const copy = new Uint8Array(raw.byteLength)
    copy.set(raw)
    result.bytes = copy
  }
  return result
}

export async function readMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  target: ReadMediaOptions,
): Promise<ReadMediaResult> {
  if (format === "pdf" || !isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `readMedia is not supported for format "${format}".`)
  }
  const maxBytes = target.maxBytes ?? DEFAULT_READ_MEDIA_MAX_BYTES
  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item } = resolveTargetItem(items, bindings, target)

  if (item.kind !== "image" && item.kind !== "audio") {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `readMedia only supports image and audio media blocks; "${item.part}" is "${item.kind}" (${item.mimeType}).`,
    )
  }
  if (item.byteLength > maxBytes) {
    throw new OfficeAgentError(
      "POLICY_DENIED",
      `MEDIA_TOO_LARGE: "${item.part}" (${item.byteLength} bytes) exceeds maxBytes (${maxBytes}).`,
      { data: { code: "MEDIA_TOO_LARGE", byteLength: item.byteLength, maxBytes } },
    )
  }
  const raw = entries.get(item.part)
  if (!raw) {
    throw new OfficeAgentError("INVALID_PARAMS", `MEDIA_NOT_FOUND: part "${item.part}" missing.`, {
      data: { code: "MEDIA_NOT_FOUND", part: item.part },
    })
  }
  return {
    part: item.part,
    mimeType: item.mimeType,
    byteLength: raw.byteLength,
    sha256: item.sha256,
    mediaBlock: {
      type: item.kind,
      data: bytesToBase64(raw),
      mimeType: item.mimeType,
    },
  }
}

export async function replaceMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  target: ReplaceMediaOptions,
): Promise<ReplaceMediaResult> {
  if (format === "pdf" || !isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `replaceMedia is not supported for format "${format}".`)
  }
  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item } = resolveTargetItem(items, bindings, target)

  if (format === "ofd" && isSignedOfdPart(entries, item.part)) {
    throw new OfficeAgentError("POLICY_DENIED", `Refusing to replace signed OFD part "${item.part}".`)
  }

  const replacementBytes =
    typeof target.replacement === "string"
      ? base64ToBytes(target.replacement)
      : target.replacement

  if (replacementBytes.byteLength === 0) {
    throw new OfficeAgentError("INVALID_PARAMS", "Replacement media bytes must not be empty.")
  }

  const newSha256 = sha256Hex(replacementBytes)
  const nextBytes = await replaceArchiveEntry(bytes, item.part, replacementBytes, {
    compress: item.kind === "captions",
  })

  return {
    bytes: nextBytes,
    part: item.part,
    oldSha256: item.sha256,
    newSha256,
    mimeType: target.mimeType ?? item.mimeType,
  }
}

export async function updateMediaPlayback(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  opts: UpdateMediaPlaybackOptions,
): Promise<UpdateMediaPlaybackResult> {
  if ((format !== "pptx" && format !== "pptm") || !isZipBytes(bytes)) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `updateMediaPlayback is only supported for PPTX/PPTM archives (got "${format}").`,
    )
  }

  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item, binding } = resolveTargetItem(items, bindings, opts)

  if (!binding) {
    throw new OfficeAgentError(
      "INVALID_PARAMS",
      `Could not find slide <p:pic> element bound to "${opts.handle ?? opts.part}".`,
    )
  }

  const slidePart = `ppt/slides/slide${binding.slideIndex + 1}.xml`
  const slideRaw = entries.get(slidePart)
  if (!slideRaw) {
    throw new OfficeAgentError("INVALID_PARAMS", `Slide part "${slidePart}" not found.`)
  }
  let slideXml = decodeUtf8(slideRaw)

  // 1. Update <p14:trim> and <p14:fade> inside the matching <p:pic> only.
  const nextPicXml = updateP14MediaInPic(binding.picXml, opts)
  if (nextPicXml !== binding.picXml) {
    slideXml = slideXml.replace(binding.picXml, () => nextPicXml)
  }

  // 2. Update poster <a:blip r:embed="..."> if requested and a matching slide rel exists.
  if (opts.poster !== undefined) {
    const relsPart = `ppt/slides/_rels/slide${binding.slideIndex + 1}.xml.rels`
    const relsRaw = entries.get(relsPart)
    if (relsRaw) {
      const rels = parseRelationships(decodeUtf8(relsRaw), slidePart)
      const normPoster = normalizeZipPath(opts.poster).toLowerCase()
      const matchedRel = rels.find((r) => r.resolvedPart?.toLowerCase() === normPoster)
      if (matchedRel && binding.posterRelId && matchedRel.id !== binding.posterRelId) {
        const currentPic = updateP14MediaInPic(binding.picXml, opts)
        const updatedBlip = currentPic.replace(
          /<a:blip\b([^>]*?)(?:>|\/?>)/u,
          (tag) => setOrRemoveXmlAttr(tag, "r:embed", matchedRel.id),
        )
        slideXml = slideXml.replace(currentPic, () => updatedBlip)
      }
    }
  }

  // 3. Update ALL matching <p:video>/<p:audio> <p:cMediaNode> blocks (Choice + Fallback).
  //    Match each <p:video|audio>...</p:video|audio> individually so we never cross blocks.
  if (opts.volume !== undefined || opts.muted !== undefined || opts.loop !== undefined) {
    const spidTargetRegex = new RegExp(
      `<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${escapeRegex(binding.elementId)}["']`,
      "u",
    )
    slideXml = slideXml.replace(/<p:(video|audio)\b[^>]*>([\s\S]*?)<\/p:\1>/gu, (block) => {
      if (!spidTargetRegex.test(block)) return block
      let next = block
      if (opts.volume !== undefined || opts.muted !== undefined) {
        next = next.replace(/<p:cMediaNode\b[^>]*>/u, (tag) => {
          let updated = tag
          if (opts.volume !== undefined) {
            const clamped = Math.max(0, Math.min(1, opts.volume))
            updated = setOrRemoveXmlAttr(updated, "vol", String(Math.round(clamped * 100000)))
          }
          if (opts.muted !== undefined) {
            updated = setOrRemoveXmlAttr(updated, "mute", opts.muted ? "1" : undefined)
          }
          return updated
        })
      }
      if (opts.loop !== undefined) {
        next = next.replace(/<p:cTn\b[^>]*\/?>/u, (tag) =>
          setOrRemoveXmlAttr(tag, "repeatCount", opts.loop ? "indefinite" : undefined),
        )
      }
      return next
    })
  }

  // 4. Update autoplay via innermost <p:par> containing <p:cmd type="call" cmd="play"> nodeType (withEffect vs clickEffect).
  if (opts.autoplay !== undefined) {
    const spidTargetRegex = new RegExp(
      `<p:spTgt\\b[^>]*\\bspid\\s*=\\s*["']${escapeRegex(binding.elementId)}["']`,
      "u",
    )
    const parRegex = /<p:par>\s*<p:cTn\b[^>]*>(?:(?!<p:par>)[\s\S])*?<\/p:par>/gu
    slideXml = slideXml.replace(parRegex, (block) => {
      if (block.includes('cmd="play"') && spidTargetRegex.test(block)) {
        return block.replace(/<p:cTn\b[^>]*>/u, (tag) =>
          setOrRemoveXmlAttr(tag, "nodeType", opts.autoplay ? "withEffect" : "clickEffect"),
        )
      }
      return block
    })
  }

  assertXmlWellFormed(slideXml, slidePart)
  const nextBytes = await replaceArchiveEntry(bytes, slidePart, encodeUtf8(slideXml))

  // Re-read playback state from the updated slide XML.
  const updatedBindings = parseSlidePicBindings(
    new Map([
      ...entries,
      [slidePart, encodeUtf8(slideXml)],
    ]),
  )
  const updatedBinding = updatedBindings.find(
    (b) => b.slideIndex === binding.slideIndex && b.elementId === binding.elementId,
  ) ?? binding
  const { playback } = readPlaybackFromSlideXml(slideXml, updatedBinding)
  if (opts.captions !== undefined && playback.captions === undefined) {
    playback.captions = opts.captions
  }
  if (opts.poster !== undefined && playback.poster === undefined) {
    playback.poster = opts.poster
  }

  return {
    bytes: nextBytes,
    handle: binding.handle,
    part: item.part,
    playback,
  }
}

export async function sampleMedia(
  bytes: Uint8Array,
  format: V2DocumentFormat,
  opts: SampleMediaOptions,
): Promise<SampleMediaResult> {
  if (format === "pdf" || !isZipBytes(bytes)) {
    throw new OfficeAgentError("FORMAT_UNSUPPORTED", `sampleMedia is not supported for format "${format}".`)
  }
  const entries = await unzipArchive(bytes)
  const { items, bindings } = buildMediaInventory(entries, format)
  const { item, binding } = resolveTargetItem(items, bindings, opts)

  const warnings: string[] = []
  let captions: WebVttCue[] = []
  let frames: Array<{ timestampMs: number; mimeType: string; data: string }> = []
  let transcript: string | undefined

  if (opts.includeCaptions !== false) {
    if (item.kind === "captions") {
      const raw = entries.get(item.part)
      if (raw) captions = parseWebVtt(decodeUtf8(raw))
    } else {
      const candidatePart =
        binding?.captionParts[0] ??
        items.find((m) => m.kind === "captions")?.part
      if (candidatePart) {
        const raw = entries.get(candidatePart)
        if (raw) captions = parseWebVtt(decodeUtf8(raw))
      }
    }
  }

  if (opts.timestampsMs && opts.timestampsMs.length > 0) {
    if (typeof opts.frameHook === "function") {
      const raw = entries.get(item.part)
      if (raw) {
        frames = await opts.frameHook({
          part: item.part,
          mimeType: item.mimeType,
          bytes: raw,
          timestampsMs: opts.timestampsMs,
        })
      }
    } else {
      warnings.push("VIDEO_FRAME_SAMPLING_REQUIRES_HOST_HOOK")
    }
  }

  if (opts.useAsrHook) {
    if (typeof opts.asrHook === "function") {
      const raw = entries.get(item.part)
      if (raw) {
        try {
          transcript = await opts.asrHook({ part: item.part, mimeType: item.mimeType, bytes: raw })
        } catch (err) {
          warnings.push(`ASR_HOOK_FAILED: ${err instanceof Error ? err.message : String(err)}`)
        }
      }
    } else {
      warnings.push("ASR_HOOK_UNAVAILABLE")
    }
  }

  return {
    part: item.part,
    captions,
    frames,
    transcript,
    warnings,
  }
}

export function decodeXmlEntitiesForMedia(value: string): string {
  return decodeXmlEntities(value)
}

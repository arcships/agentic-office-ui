/// <reference path="./ambient.d.ts" />
import { decode as decodePng, encode as encodePng } from "fast-png"
import UTIF from "utif"

export interface DecodedMediaInfo {
  mimeType: string
  dataUrl: string
  widthPx?: number
  heightPx?: number
}

export function bytesToBase64(bytes: Uint8Array): string {
  let binary = ""
  const chunkSize = 0x8000
  for (let i = 0; i < bytes.length; i += chunkSize) {
    const chunk = bytes.subarray(i, Math.min(i + chunkSize, bytes.length))
    binary += String.fromCharCode(...chunk)
  }
  if (typeof globalThis.btoa === "function") {
    return globalThis.btoa(binary)
  }
  // Node.js fallback if global btoa is unavailable
  const nodeBuf = (globalThis as { Buffer?: { from(input: Uint8Array): { toString(enc: string): string } } }).Buffer
  if (nodeBuf) {
    return nodeBuf.from(bytes).toString("base64")
  }
  throw new Error("Base64 encoder is unavailable in this runtime")
}

export function base64ToBytes(base64: string): Uint8Array {
  const clean = base64.replace(/\s+/gu, "")
  if (typeof globalThis.atob === "function") {
    const binary = globalThis.atob(clean)
    const out = new Uint8Array(binary.length)
    for (let i = 0; i < binary.length; i += 1) {
      out[i] = binary.charCodeAt(i)
    }
    return out
  }
  const nodeBuf = (globalThis as { Buffer?: { from(input: string, enc: string): Uint8Array } }).Buffer
  if (nodeBuf) {
    return new Uint8Array(nodeBuf.from(clean, "base64"))
  }
  throw new Error("Base64 decoder is unavailable in this runtime")
}

export function detectImageMimeType(formatHint: string | undefined, bytes?: Uint8Array): string {
  if (bytes && bytes.length >= 8) {
    if (
      bytes[0] === 0x89 &&
      bytes[1] === 0x50 &&
      bytes[2] === 0x4e &&
      bytes[3] === 0x47
    ) {
      return "image/png"
    }
    if (bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
      return "image/jpeg"
    }
    if (bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
      return "image/gif"
    }
    if (bytes[0] === 0x42 && bytes[1] === 0x4d) {
      return "image/bmp"
    }
    if (
      (bytes[0] === 0x49 && bytes[1] === 0x49 && bytes[2] === 0x2a && bytes[3] === 0x00) ||
      (bytes[0] === 0x4d && bytes[1] === 0x4d && bytes[2] === 0x00 && bytes[3] === 0x2a)
    ) {
      return "image/tiff"
    }
  }
  const hint = (formatHint ?? "").trim().toLowerCase().replace(/^\./u, "")
  switch (hint) {
    case "png":
      return "image/png"
    case "jpg":
    case "jpeg":
      return "image/jpeg"
    case "gif":
      return "image/gif"
    case "bmp":
      return "image/bmp"
    case "tif":
    case "tiff":
      return "image/tiff"
    case "svg":
      return "image/svg+xml"
    case "webp":
      return "image/webp"
    default:
      return "application/octet-stream"
  }
}

export function decodeMediaBytes(bytes: Uint8Array, formatHint?: string): DecodedMediaInfo {
  const mimeType = detectImageMimeType(formatHint, bytes)

  if (mimeType === "image/png") {
    try {
      const png = decodePng(bytes)
      return {
        mimeType,
        dataUrl: `data:image/png;base64,${bytesToBase64(bytes)}`,
        widthPx: png.width,
        heightPx: png.height,
      }
    } catch {
      return {
        mimeType,
        dataUrl: `data:image/png;base64,${bytesToBase64(bytes)}`,
      }
    }
  }

  if (mimeType === "image/tiff") {
    try {
      const tiffBuf = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer
      const ifds = UTIF.decode(tiffBuf)
      if (ifds.length > 0) {
        const first = ifds[0]
        UTIF.decodeImage(tiffBuf, first, ifds)
        const width = first.width ?? first.t256 ?? 0
        const height = first.height ?? first.t257 ?? 0
        if (width > 0 && height > 0) {
          const rgba = UTIF.toRGBA8(first)
          const pngBytes = encodePng({
            width,
            height,
            data: rgba,
            channels: 4,
            depth: 8,
          })
          return {
            mimeType: "image/png",
            dataUrl: `data:image/png;base64,${bytesToBase64(pngBytes)}`,
            widthPx: width,
            heightPx: height,
          }
        }
      }
    } catch {
      // Fall back to raw data URL below.
    }
  }

  return {
    mimeType,
    dataUrl: `data:${mimeType};base64,${bytesToBase64(bytes)}`,
  }
}

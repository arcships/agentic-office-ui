/// <reference path="./ambient.d.ts" />
import { create as createFont } from "fontkit"
import type { OfdCGTransform, OfdFontResource } from "./types"

interface FontkitLike {
  stringForGlyph?(glyphId: number): string
  glyphForCodePoint?(codePoint: number): { id: number }
  hasGlyphForCodePoint?(codePoint: number): boolean
  familyName?: string
  fullName?: string
}

const fontCache = new WeakMap<Uint8Array, FontkitLike | null>()

function loadFont(bytes: Uint8Array): FontkitLike | null {
  if (fontCache.has(bytes)) return fontCache.get(bytes) ?? null
  try {
    const parsed = createFont(bytes) as unknown as FontkitLike
    fontCache.set(bytes, parsed)
    return parsed
  } catch {
    fontCache.set(bytes, null)
    return null
  }
}

/**
 * Resolve glyph IDs from an OFD `CGTransform` using an embedded font when available.
 * Falls back cleanly to the `TextCode` Unicode string when no font binary is embedded
 * or when glyph IDs cannot be mapped.
 */
export function resolveCGTransformText(
  transform: OfdCGTransform,
  font: OfdFontResource | undefined,
  fallbackText: string,
): string | undefined {
  if (!font?.fontFileBytes || transform.glyphs.length === 0) {
    return fallbackText.slice(
      transform.codePosition,
      transform.codePosition + (transform.codeCount || transform.glyphCount),
    ) || undefined
  }

  const parsed = loadFont(font.fontFileBytes)
  if (!parsed || typeof parsed.stringForGlyph !== "function") {
    return fallbackText.slice(
      transform.codePosition,
      transform.codePosition + (transform.codeCount || transform.glyphCount),
    ) || undefined
  }

  const parts: string[] = []
  for (const glyphId of transform.glyphs) {
    try {
      const ch = parsed.stringForGlyph(glyphId)
      if (ch) parts.push(ch)
    } catch {
      // Ignore unmapped glyph IDs.
    }
  }
  const resolved = parts.join("")
  if (resolved) return resolved
  return fallbackText.slice(
    transform.codePosition,
    transform.codePosition + (transform.codeCount || transform.glyphCount),
  ) || undefined
}

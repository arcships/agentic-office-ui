declare module "utif" {
  interface TiffIfd {
    width?: number
    height?: number
    subIFD?: TiffIfd[]
    t256?: number
    t257?: number
  }

  interface UtifModule {
    decode(buffer: ArrayBufferLike): TiffIfd[]
    decodeImage(buffer: ArrayBufferLike, image: TiffIfd, ifds?: TiffIfd[]): void
    toRGBA8(image: TiffIfd): Uint8Array
  }

  const UTIF: UtifModule
  export default UTIF
}

declare module "fontkit" {
  export interface FontkitGlyph {
    id: number
    advanceWidth?: number
  }

  export interface FontkitFont {
    familyName?: string
    fullName?: string
    postscriptName?: string
    unitsPerEm?: number
    ascent?: number
    descent?: number
    capHeight?: number
    bbox?: { minX: number; minY: number; maxX: number; maxY: number }
    stringForGlyph?(glyphId: number): string
    glyphForCodePoint?(codePoint: number): FontkitGlyph
    hasGlyphForCodePoint?(codePoint: number): boolean
  }

  export function create(buffer: Uint8Array, postscriptName?: string): FontkitFont
}

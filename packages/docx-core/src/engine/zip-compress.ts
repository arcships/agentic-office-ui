import { unzipSync, zipSync, type Zippable } from "fflate";

const ALREADY_COMPRESSED_EXT = /\.(?:png|jpe?g|gif|webp|avif|zip|gz|mp4|mov|webm|mp3|m4a|ogg|woff2)$/i;
const XML_OR_TEXT_PART = /(?:^\[Content_Types\]\.xml$|\.(?:xml|rels|txt|svg)$)/i;

/**
 * Default DEFLATE compression level used when writing `.docx` archives.
 * Matches standard Office Open XML packaging (avoiding 20x+ STORE bloat on
 * `word/styles.xml` and `word/stylesWithEffects.xml`).
 */
export const DOCX_ZIP_DEFLATE_LEVEL = 6 as const;

/**
 * Pack an OOXML archive using DEFLATE (level 6) for XML/text/compressible
 * parts and STORE (level 0) for already-compressed binary media.
 */
export function zipDocxArchive(archive: Record<string, Uint8Array>): Uint8Array {
  const entries: Zippable = {};
  for (const [name, data] of Object.entries(archive)) {
    const level = ALREADY_COMPRESSED_EXT.test(name) ? 0 : DOCX_ZIP_DEFLATE_LEVEL;
    entries[name] = [data, { level }];
  }
  return zipSync(entries);
}

/**
 * Inspect a ZIP byte buffer's local file headers and return `true` when any
 * XML/rels entry larger than 256 bytes is stored uncompressed (method 0).
 */
export function hasUncompressedXmlEntries(bytes: Uint8Array): boolean {
  let offset = 0;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  while (offset + 30 <= bytes.byteLength) {
    if (view.getUint32(offset, true) !== 0x04034b50) {
      break;
    }
    const method = view.getUint16(offset + 8, true);
    const compressedSize = view.getUint32(offset + 18, true);
    const uncompressedSize = view.getUint32(offset + 22, true);
    const nameLen = view.getUint16(offset + 26, true);
    const extraLen = view.getUint16(offset + 28, true);
    const nameEnd = offset + 30 + nameLen;
    if (nameEnd > bytes.byteLength) break;
    if (method === 0 && uncompressedSize > 256) {
      let name = "";
      for (let i = offset + 30; i < nameEnd; i += 1) {
        name += String.fromCharCode(bytes[i]!);
      }
      if (XML_OR_TEXT_PART.test(name)) {
        return true;
      }
    }
    const dataDescriptor = (view.getUint16(offset + 6, true) & 0x0008) !== 0;
    if (dataDescriptor && compressedSize === 0) {
      // Cannot walk further reliably without reading central directory.
      break;
    }
    offset = nameEnd + extraLen + compressedSize;
  }
  return false;
}

/**
 * Re-pack a serialized `.docx` buffer with DEFLATE compression when any XML/rels
 * entry was written uncompressed (e.g. STORE method 0 from the WASM serializer).
 */
export function ensureCompressedDocxZip(bytes: ArrayBuffer): ArrayBuffer {
  const input = new Uint8Array(bytes);
  if (!hasUncompressedXmlEntries(input)) {
    return bytes;
  }
  const archive = unzipSync(input);
  const compressed = zipDocxArchive(archive);
  return compressed.buffer.slice(
    compressed.byteOffset,
    compressed.byteOffset + compressed.byteLength,
  ) as ArrayBuffer;
}

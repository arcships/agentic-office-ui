// starter-ooxml.ts — Emit a valid minimal OOXML `.docx` package from any `DocModel`.
//
// Pure TypeScript, zero browser globals, zero extra dependencies. Used as the
// unified write/export target for `.wps/.wpt/.doc/.dot/.rtf/.mht/Word2003XML/.odt`
// so every imported document is directly editable by `DocxEditor` and
// `useDocxAgentSession` (`w:ins`/`w:del`) and exports as standard `PK\x03\x04` `.docx`.

import { strToU8, zipSync } from "fflate";
import type { OoxmlPackage, OoxmlPart } from "../engine/ooxml-core";
import type {
  DocModel,
  DocNode,
  ImageRunNode,
  ParagraphAlignment,
  ParagraphChildNode,
  ParagraphNode,
  TableCellNode,
  TableNode,
  TextStyle,
} from "../engine/types";

const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const PIC_NS = "http://schemas.openxmlformats.org/drawingml/2006/picture";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";

const DEFAULT_PAGE_WIDTH_TWIPS = 11906; // A4 width
const DEFAULT_PAGE_HEIGHT_TWIPS = 16838; // A4 height
const DEFAULT_MARGIN_TOP_TWIPS = 1440;
const DEFAULT_MARGIN_RIGHT_TWIPS = 1440;
const DEFAULT_MARGIN_BOTTOM_TWIPS = 1440;
const DEFAULT_MARGIN_LEFT_TWIPS = 1440;
const DEFAULT_HEADER_TWIPS = 851;
const DEFAULT_FOOTER_TWIPS = 992;
const EMU_PER_PIXEL = 9525;

export interface StarterMediaAsset {
  partName?: string;
  contentType: string;
  bytes: Uint8Array;
}

export interface ConvertedDocxImportResult {
  package: OoxmlPackage;
  model: DocModel;
  sourceFormat: string;
  defaultExportFormat: "docx";
  isConvertedFromLegacy: boolean;
  warnings: string[];
}

const MIME_TO_EXT: Readonly<Record<string, string>> = Object.freeze({
  "image/png": "png",
  "image/jpeg": "jpeg",
  "image/jpg": "jpeg",
  "image/gif": "gif",
  "image/bmp": "bmp",
  "image/webp": "webp",
  "image/svg+xml": "svg",
  "image/tiff": "tiff",
  "image/x-emf": "emf",
  "image/emf": "emf",
  "image/x-wmf": "wmf",
  "image/wmf": "wmf",
});

const EXT_TO_MIME: Readonly<Record<string, string>> = Object.freeze({
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  bmp: "image/bmp",
  webp: "image/webp",
  svg: "image/svg+xml",
  tif: "image/tiff",
  tiff: "image/tiff",
  emf: "image/x-emf",
  wmf: "image/x-wmf",
});

export function extensionForMimeType(contentType: string): string {
  const normalized = contentType.split(";", 1)[0]?.trim().toLowerCase() ?? "";
  return MIME_TO_EXT[normalized] ?? "png";
}

export function mimeTypeForExtension(fileNameOrExt: string): string {
  const cleaned = fileNameOrExt.includes(".")
    ? fileNameOrExt.slice(fileNameOrExt.lastIndexOf(".") + 1)
    : fileNameOrExt;
  return EXT_TO_MIME[cleaned.trim().toLowerCase()] ?? "application/octet-stream";
}

export function escapeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;")
    // Strip illegal XML 1.0 control characters (keep tab, LF, CR).
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "");
}

const BASE64_CHARS =
  "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";

export function bytesToBase64(bytes: Uint8Array): string {
  let out = "";
  for (let i = 0; i < bytes.length; i += 3) {
    const a = bytes[i] ?? 0;
    const b = bytes[i + 1];
    const c = bytes[i + 2];
    const triple = (a << 16) | ((b ?? 0) << 8) | (c ?? 0);
    out += BASE64_CHARS[(triple >> 18) & 63];
    out += BASE64_CHARS[(triple >> 12) & 63];
    out += b === undefined ? "=" : BASE64_CHARS[(triple >> 6) & 63];
    out += c === undefined ? "=" : BASE64_CHARS[triple & 63];
  }
  return out;
}

export function base64ToUint8Array(encoded: string): Uint8Array | undefined {
  const cleaned = encoded.replace(/\s+/g, "");
  if (!cleaned) return undefined;
  const padding = cleaned.endsWith("==") ? 2 : cleaned.endsWith("=") ? 1 : 0;
  const outLength = Math.floor((cleaned.length * 3) / 4) - padding;
  if (outLength <= 0) return new Uint8Array(0);
  const out = new Uint8Array(outLength);
  let ptr = 0;
  for (let i = 0; i < cleaned.length; i += 4) {
    const c0 = BASE64_CHARS.indexOf(cleaned[i] ?? "A");
    const c1 = BASE64_CHARS.indexOf(cleaned[i + 1] ?? "A");
    const c2 = cleaned[i + 2] === "=" ? 0 : BASE64_CHARS.indexOf(cleaned[i + 2] ?? "A");
    const c3 = cleaned[i + 3] === "=" ? 0 : BASE64_CHARS.indexOf(cleaned[i + 3] ?? "A");
    if (c0 < 0 || c1 < 0 || c2 < 0 || c3 < 0) return undefined;
    const triple = (c0 << 18) | (c1 << 12) | (c2 << 6) | c3;
    if (ptr < outLength) out[ptr++] = (triple >> 16) & 0xff;
    if (ptr < outLength) out[ptr++] = (triple >> 8) & 0xff;
    if (ptr < outLength) out[ptr++] = triple & 0xff;
  }
  return out;
}

export function bytesToDataUri(bytes: Uint8Array, contentType: string): string {
  const mime = contentType.split(";", 1)[0]?.trim().toLowerCase() || "image/png";
  if (mime === "image/svg+xml") {
    return `data:${mime};charset=utf-8,${encodeURIComponent(
      new TextDecoder("utf-8", { fatal: false }).decode(bytes),
    )}`;
  }
  return `data:${mime};base64,${bytesToBase64(bytes)}`;
}

/**
 * Decode bytes with a Windows code page or IANA charset name.
 * Maps CP936/GBK/GB2312 to `gb18030` (superset in WHATWG Encoding) and falls
 * back to UTF-8 then Latin-1 if the runtime lacks the requested decoder.
 */
export function decodeBytesWithCodePage(
  bytes: Uint8Array,
  codePageOrCharset?: string | number,
): string {
  if (bytes.byteLength === 0) return "";
  let label = "utf-8";
  if (typeof codePageOrCharset === "number") {
    switch (codePageOrCharset) {
      case 936:
      case 54936:
        label = "gb18030";
        break;
      case 950:
        label = "big5";
        break;
      case 932:
        label = "shift_jis";
        break;
      case 949:
        label = "euc-kr";
        break;
      case 1252:
      case 28591:
        label = "windows-1252";
        break;
      case 65001:
      default:
        label = codePageOrCharset === 65001 ? "utf-8" : "windows-1252";
        break;
    }
  } else if (typeof codePageOrCharset === "string") {
    const lower = codePageOrCharset.trim().toLowerCase();
    if (
      lower === "gb2312" ||
      lower === "gbk" ||
      lower === "gb_2312-80" ||
      lower === "csgb2312" ||
      lower === "cp936" ||
      lower === "ms936" ||
      lower === "gb18030"
    ) {
      label = "gb18030";
    } else if (lower === "big5" || lower === "cp950") {
      label = "big5";
    } else if (lower === "shift_jis" || lower === "sjis" || lower === "cp932") {
      label = "shift_jis";
    } else if (lower === "euc-kr" || lower === "ks_c_5601-1987" || lower === "cp949") {
      label = "euc-kr";
    } else if (lower === "windows-1252" || lower === "cp1252" || lower === "latin1" || lower === "iso-8859-1") {
      label = "windows-1252";
    } else if (lower) {
      label = lower;
    }
  }
  try {
    return new TextDecoder(label, { fatal: false }).decode(bytes);
  } catch {
    try {
      return new TextDecoder("utf-8", { fatal: false }).decode(bytes);
    } catch {
      let out = "";
      for (let i = 0; i < bytes.length; i += 1) {
        out += String.fromCharCode(bytes[i]!);
      }
      return out;
    }
  }
}

export function detectImageDimensions(
  bytes: Uint8Array,
  contentType: string,
): { widthPx?: number; heightPx?: number } {
  const mime = contentType.toLowerCase();
  if (
    (mime.includes("png") || (bytes.length >= 24 && bytes[0] === 0x89 && bytes[1] === 0x50)) &&
    bytes.length >= 24
  ) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    const w = view.getUint32(16, false);
    const h = view.getUint32(20, false);
    if (w > 0 && h > 0 && w <= 20000 && h <= 20000) {
      return { widthPx: w, heightPx: h };
    }
  }
  if (
    (mime.includes("jpeg") || mime.includes("jpg") || (bytes.length >= 4 && bytes[0] === 0xff && bytes[1] === 0xd8))
  ) {
    let offset = 2;
    while (offset + 9 < bytes.length) {
      if (bytes[offset] !== 0xff) {
        offset += 1;
        continue;
      }
      const marker = bytes[offset + 1]!;
      offset += 2;
      if (marker === 0xd8 || marker === 0xd9 || marker === 0x01 || (marker >= 0xd0 && marker <= 0xd7)) {
        continue;
      }
      const len = (bytes[offset]! << 8) | bytes[offset + 1]!;
      if (len < 2 || offset + len > bytes.length) break;
      if (
        (marker >= 0xc0 && marker <= 0xc3) ||
        (marker >= 0xc5 && marker <= 0xc7) ||
        (marker >= 0xc9 && marker <= 0xcb) ||
        (marker >= 0xcd && marker <= 0xcf)
      ) {
        const h = (bytes[offset + 3]! << 8) | bytes[offset + 4]!;
        const w = (bytes[offset + 5]! << 8) | bytes[offset + 6]!;
        if (w > 0 && h > 0 && w <= 20000 && h <= 20000) {
          return { widthPx: w, heightPx: h };
        }
        break;
      }
      offset += len;
    }
  }
  return {};
}

export interface ExtractedBinaryImage {
  bytes: Uint8Array;
  contentType: string;
  offset: number;
}

/**
 * Scan a binary stream (such as MS-DOC `Data`) for embedded PNG and JPEG
 * payloads using header signatures and structural end markers (`IEND` / `EOI`).
 */
export function extractEmbeddedImagesFromBytes(
  data: Uint8Array,
  maxImages = 64,
): ExtractedBinaryImage[] {
  const results: ExtractedBinaryImage[] = [];
  const view = new DataView(data.buffer, data.byteOffset, data.byteLength);
  let i = 0;

  while (i + 8 < data.length && results.length < maxImages) {
    // PNG signature: 89 50 4E 47 0D 0A 1A 0A
    if (
      data[i] === 0x89 &&
      data[i + 1] === 0x50 &&
      data[i + 2] === 0x4e &&
      data[i + 3] === 0x47 &&
      data[i + 4] === 0x0d &&
      data[i + 5] === 0x0a &&
      data[i + 6] === 0x1a &&
      data[i + 7] === 0x0a
    ) {
      let cursor = i + 8;
      let endOffset = -1;
      while (cursor + 12 <= data.length) {
        const chunkLen = view.getUint32(cursor, false);
        const type0 = data[cursor + 4];
        const type1 = data[cursor + 5];
        const type2 = data[cursor + 6];
        const type3 = data[cursor + 7];
        const next = cursor + 12 + chunkLen;
        if (next > data.length || chunkLen > 64 * 1024 * 1024) break;
        if (type0 === 0x49 && type1 === 0x45 && type2 === 0x4e && type3 === 0x44) {
          endOffset = next;
          break;
        }
        cursor = next;
      }
      if (endOffset > i) {
        results.push({
          bytes: data.slice(i, endOffset),
          contentType: "image/png",
          offset: i,
        });
        i = endOffset;
        continue;
      }
    }

    // JPEG signature: FF D8 FF (E0/E1/E2/DB/EE/FE)
    if (
      i + 4 < data.length &&
      data[i] === 0xff &&
      data[i + 1] === 0xd8 &&
      data[i + 2] === 0xff &&
      (data[i + 3] === 0xe0 ||
        data[i + 3] === 0xe1 ||
        data[i + 3] === 0xe2 ||
        data[i + 3] === 0xdb ||
        data[i + 3] === 0xee ||
        data[i + 3] === 0xfe)
    ) {
      let cursor = i + 2;
      let valid = false;
      let endOffset = -1;
      while (cursor + 4 < data.length) {
        if (data[cursor] !== 0xff) {
          cursor += 1;
          continue;
        }
        const marker = data[cursor + 1]!;
        if (marker === 0xff) {
          cursor += 1;
          continue;
        }
        if (marker === 0xd9) {
          endOffset = cursor + 2;
          break;
        }
        if (marker === 0xda) {
          // Inside entropy-coded scan data; search forward for EOI.
          valid = true;
          for (let j = cursor + 2; j + 1 < data.length; j += 1) {
            if (data[j] === 0xff && data[j + 1] === 0xd9) {
              endOffset = j + 2;
              break;
            }
          }
          break;
        }
        const segLen = view.getUint16(cursor + 2, false);
        if (segLen < 2 || cursor + 2 + segLen > data.length) break;
        cursor += 2 + segLen;
      }
      if (valid && endOffset > i + 16) {
        results.push({
          bytes: data.slice(i, endOffset),
          contentType: "image/jpeg",
          offset: i,
        });
        i = endOffset;
        continue;
      }
    }

    i += 1;
  }

  return results;
}

export function sniffImageContentType(bytes: Uint8Array, fallback = "image/png"): string {
  if (bytes.length >= 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) {
    return "image/png";
  }
  if (bytes.length >= 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff) {
    return "image/jpeg";
  }
  if (bytes.length >= 6 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) {
    return "image/gif";
  }
  if (bytes.length >= 2 && bytes[0] === 0x42 && bytes[1] === 0x4d) {
    return "image/bmp";
  }
  if (
    bytes.length >= 12 &&
    bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
    bytes[8] === 0x57 && bytes[9] === 0x45 && bytes[10] === 0x42 && bytes[11] === 0x50
  ) {
    return "image/webp";
  }
  return fallback;
}

function normalizeColorHex(color: string | undefined): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim().replace(/^#/, "");
  if (/^[0-9a-f]{6}$/i.test(trimmed)) return trimmed.toUpperCase();
  if (/^[0-9a-f]{3}$/i.test(trimmed)) {
    return trimmed
      .split("")
      .map((c) => c + c)
      .join("")
      .toUpperCase();
  }
  return undefined;
}

function mapAlignment(align: ParagraphAlignment | undefined): string | undefined {
  if (!align) return undefined;
  switch (align) {
    case "left":
    case "start":
      return "left";
    case "center":
      return "center";
    case "right":
    case "end":
      return "right";
    case "justify":
    case "both":
      return "both";
    case "distribute":
      return "distribute";
    default:
      return undefined;
  }
}

interface RelBuilder {
  rels: Array<{ id: string; type: string; target: string; targetMode?: "External" }>;
  mediaByPartName: Map<string, { relId: string; partName: string; contentType: string; bytes: Uint8Array }>;
  mediaExtensions: Set<string>;
  nextId: number;
  nextImageNumber: number;
  nextDrawingId: number;
}

function createRelBuilder(): RelBuilder {
  return {
    rels: [],
    mediaByPartName: new Map(),
    mediaExtensions: new Set(),
    nextId: 1,
    nextImageNumber: 1,
    nextDrawingId: 1,
  };
}

function addRel(
  builder: RelBuilder,
  type: string,
  target: string,
  targetMode?: "External",
): string {
  const id = `rId${builder.nextId++}`;
  builder.rels.push({ id, type, target, ...(targetMode ? { targetMode } : {}) });
  return id;
}

function registerMedia(
  builder: RelBuilder,
  bytes: Uint8Array,
  contentType: string,
  preferredPartName?: string,
): { relId: string; partName: string; contentType: string } {
  const mime = sniffImageContentType(bytes, contentType);
  const ext = extensionForMimeType(mime);
  const normalizedName =
    preferredPartName && preferredPartName.startsWith("word/media/")
      ? preferredPartName
      : `word/media/image${builder.nextImageNumber++}.${ext}`;

  const existing = builder.mediaByPartName.get(normalizedName);
  if (existing) {
    return {
      relId: existing.relId,
      partName: existing.partName,
      contentType: existing.contentType,
    };
  }
  builder.mediaExtensions.add(
    normalizedName.slice(normalizedName.lastIndexOf(".") + 1).toLowerCase(),
  );
  const target = normalizedName.replace(/^word\//, "");
  const relId = addRel(builder, `${REL_NS}/image`, target);
  builder.mediaByPartName.set(normalizedName, {
    relId,
    partName: normalizedName,
    contentType: mime,
    bytes,
  });
  return { relId, partName: normalizedName, contentType: mime };
}

function serializeRunProps(style: TextStyle | undefined): string {
  if (!style) return "";
  const parts: string[] = [];
  const asciiFont = style.fontFamilyAscii ?? style.fontFamily;
  const eastAsiaFont = style.fontFamilyEastAsia ?? style.fontFamily;
  if (asciiFont || eastAsiaFont || style.fontFamilyHAnsi || style.fontFamilyComplexScript) {
    const attrs: string[] = [];
    if (asciiFont) attrs.push(`w:ascii="${escapeXml(asciiFont)}"`);
    if (style.fontFamilyHAnsi ?? asciiFont) {
      attrs.push(`w:hAnsi="${escapeXml(style.fontFamilyHAnsi ?? asciiFont!)}"`);
    }
    if (eastAsiaFont) attrs.push(`w:eastAsia="${escapeXml(eastAsiaFont)}"`);
    if (style.fontFamilyComplexScript) {
      attrs.push(`w:cs="${escapeXml(style.fontFamilyComplexScript)}"`);
    }
    parts.push(`<w:rFonts ${attrs.join(" ")}/>`);
  }
  if (style.bold) parts.push("<w:b/>");
  if (style.italic) parts.push("<w:i/>");
  if (style.underline) {
    const val = style.underlineStyle ?? "single";
    parts.push(`<w:u w:val="${escapeXml(val)}"/>`);
  }
  if (style.strike) {
    parts.push(style.strikeStyle === "double" ? "<w:dstrike/>" : "<w:strike/>");
  }
  if (style.caps) parts.push("<w:caps/>");
  if (style.smallCaps) parts.push("<w:smallCaps/>");
  const colorHex = normalizeColorHex(style.color);
  if (colorHex) parts.push(`<w:color w:val="${colorHex}"/>`);
  if (style.highlight) parts.push(`<w:highlight w:val="${escapeXml(style.highlight)}"/>`);
  if (typeof style.fontSizePt === "number" && Number.isFinite(style.fontSizePt) && style.fontSizePt > 0) {
    const halfPts = Math.max(2, Math.min(3276, Math.round(style.fontSizePt * 2)));
    parts.push(`<w:sz w:val="${halfPts}"/><w:szCs w:val="${halfPts}"/>`);
  }
  if (style.verticalAlign === "superscript" || style.verticalAlign === "subscript") {
    parts.push(`<w:vertAlign w:val="${style.verticalAlign}"/>`);
  }
  return parts.length > 0 ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

function serializeImageRun(image: ImageRunNode, builder: RelBuilder): string {
  if (!image.data || image.data.byteLength === 0) {
    if (image.textBox?.paragraphs?.length) {
      return image.textBox.paragraphs
        .map((p) => p.segments.map((s) => `<w:r><w:t xml:space="preserve">${escapeXml(s.text)}</w:t></w:r>`).join(""))
        .join("<w:r><w:br/></w:r>");
    }
    return "";
  }
  const media = registerMedia(
    builder,
    image.data,
    image.contentType ?? "image/png",
    image.partName,
  );
  const dims = detectImageDimensions(image.data, media.contentType);
  const widthPx = Math.max(1, Math.round(image.widthPx ?? dims.widthPx ?? 160));
  const heightPx = Math.max(1, Math.round(image.heightPx ?? dims.heightPx ?? 96));
  const cx = widthPx * EMU_PER_PIXEL;
  const cy = heightPx * EMU_PER_PIXEL;
  const drawingId = builder.nextDrawingId++;
  const name = escapeXml(image.alt || `Image ${drawingId}`);
  return (
    `<w:r><w:drawing>` +
    `<wp:inline distT="0" distB="0" distL="0" distR="0" xmlns:wp="${WP_NS}">` +
    `<wp:extent cx="${cx}" cy="${cy}"/>` +
    `<wp:docPr id="${drawingId}" name="${name}"/>` +
    `<a:graphic xmlns:a="${A_NS}">` +
    `<a:graphicData uri="${PIC_NS}">` +
    `<pic:pic xmlns:pic="${PIC_NS}">` +
    `<pic:nvPicPr><pic:cNvPr id="${drawingId}" name="${name}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${media.relId}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>` +
    `</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>`
  );
}

function serializeTextRun(
  text: string,
  style: TextStyle | undefined,
  link: string | undefined,
  builder: RelBuilder,
): string {
  const rPr = serializeRunProps(style);
  const lines = text.split("\n");
  const pieces: string[] = [];
  for (let i = 0; i < lines.length; i += 1) {
    if (i > 0) pieces.push("<w:br/>");
    const line = lines[i]!;
    const tabs = line.split("\t");
    for (let j = 0; j < tabs.length; j += 1) {
      if (j > 0) pieces.push("<w:tab/>");
      const seg = tabs[j]!;
      if (seg.length > 0 || (lines.length === 1 && tabs.length === 1)) {
        pieces.push(`<w:t xml:space="preserve">${escapeXml(seg)}</w:t>`);
      }
    }
  }
  const runXml = `<w:r>${rPr}${pieces.join("")}</w:r>`;
  if (link && /^https?:|^mailto:/i.test(link.trim())) {
    const relId = addRel(builder, `${REL_NS}/hyperlink`, link.trim(), "External");
    return `<w:hyperlink r:id="${relId}">${runXml}</w:hyperlink>`;
  }
  return runXml;
}

function serializeChild(child: ParagraphChildNode, builder: RelBuilder): string {
  switch (child.type) {
    case "text":
      return serializeTextRun(child.text, child.style, child.link, builder);
    case "image":
      return serializeImageRun(child, builder);
    case "math":
      return `<w:r><w:t xml:space="preserve">${escapeXml(child.text)}</w:t></w:r>`;
    case "drawing":
      if (child.textBox?.paragraphs?.length) {
        const text = child.textBox.paragraphs
          .map((p) => p.segments.map((s) => s.text).join(""))
          .join("\n");
        return serializeTextRun(text, undefined, undefined, builder);
      }
      return "";
    case "form-field": {
      const text = child.value ?? child.placeholder;
      return text
        ? serializeTextRun(text, child.style, child.link, builder)
        : "";
    }
    default:
      return "";
  }
}

function serializeParagraph(paragraph: ParagraphNode, builder: RelBuilder): string {
  const pPrParts: string[] = [];
  const style = paragraph.style;
  if (style?.headingLevel && style.headingLevel >= 1 && style.headingLevel <= 6) {
    pPrParts.push(`<w:pStyle w:val="Heading${style.headingLevel}"/>`);
  } else if (style?.styleId) {
    pPrParts.push(`<w:pStyle w:val="${escapeXml(style.styleId)}"/>`);
  }
  const align = mapAlignment(style?.align);
  if (align) pPrParts.push(`<w:jc w:val="${align}"/>`);
  if (style?.spacing) {
    const attrs: string[] = [];
    if (style.spacing.beforeTwips !== undefined) attrs.push(`w:before="${Math.round(style.spacing.beforeTwips)}"`);
    if (style.spacing.afterTwips !== undefined) attrs.push(`w:after="${Math.round(style.spacing.afterTwips)}"`);
    if (style.spacing.lineTwips !== undefined) attrs.push(`w:line="${Math.round(style.spacing.lineTwips)}"`);
    if (style.spacing.lineRule) attrs.push(`w:lineRule="${style.spacing.lineRule}"`);
    if (attrs.length > 0) pPrParts.push(`<w:spacing ${attrs.join(" ")}/>`);
  }
  if (style?.indent) {
    const attrs: string[] = [];
    if (style.indent.leftTwips !== undefined) attrs.push(`w:left="${Math.round(style.indent.leftTwips)}"`);
    if (style.indent.rightTwips !== undefined) attrs.push(`w:right="${Math.round(style.indent.rightTwips)}"`);
    if (style.indent.firstLineTwips !== undefined) attrs.push(`w:firstLine="${Math.round(style.indent.firstLineTwips)}"`);
    if (style.indent.hangingTwips !== undefined) attrs.push(`w:hanging="${Math.round(style.indent.hangingTwips)}"`);
    if (attrs.length > 0) pPrParts.push(`<w:ind ${attrs.join(" ")}/>`);
  }
  if (style?.numbering) {
    pPrParts.push(
      `<w:numPr><w:ilvl w:val="${Math.max(0, Math.round(style.numbering.ilvl))}"/>` +
      `<w:numId w:val="${Math.max(1, Math.round(style.numbering.numId))}"/></w:numPr>`,
    );
  }
  if (style?.pageBreakBefore) pPrParts.push("<w:pageBreakBefore/>");
  if (style?.keepNext) pPrParts.push("<w:keepNext/>");
  if (style?.keepLines) pPrParts.push("<w:keepLines/>");
  const bg = normalizeColorHex(style?.backgroundColor);
  if (bg) pPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`);

  const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join("")}</w:pPr>` : "";
  const childrenXml = paragraph.children.map((child) => serializeChild(child, builder)).join("");
  return `<w:p>${pPr}${childrenXml || "<w:r><w:t/></w:r>"}</w:p>`;
}

function serializeTableCell(cell: TableCellNode, builder: RelBuilder): string {
  const tcPrParts: string[] = [];
  if (cell.style?.widthTwips && cell.style.widthTwips > 0) {
    tcPrParts.push(`<w:tcW w:w="${Math.round(cell.style.widthTwips)}" w:type="dxa"/>`);
  }
  if (cell.style?.gridSpan && cell.style.gridSpan > 1) {
    tcPrParts.push(`<w:gridSpan w:val="${Math.round(cell.style.gridSpan)}"/>`);
  }
  if (cell.style?.vMergeContinuation) {
    tcPrParts.push(`<w:vMerge/>`);
  } else if (cell.style?.rowSpan && cell.style.rowSpan > 1) {
    tcPrParts.push(`<w:vMerge w:val="restart"/>`);
  }
  const bg = normalizeColorHex(cell.style?.backgroundColor);
  if (bg) tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${bg}"/>`);
  if (cell.style?.verticalAlign) {
    tcPrParts.push(`<w:vAlign w:val="${cell.style.verticalAlign}"/>`);
  }
  const tcPr = tcPrParts.length > 0 ? `<w:tcPr>${tcPrParts.join("")}</w:tcPr>` : "";
  const body = cell.nodes.length > 0
    ? cell.nodes.map((node) => serializeDocNode(node, builder)).join("")
    : "<w:p><w:r><w:t/></w:r></w:p>";
  return `<w:tc>${tcPr}${body}</w:tc>`;
}

function serializeTable(table: TableNode, builder: RelBuilder): string {
  const maxCols = Math.max(
    1,
    table.style?.columnWidthsTwips?.length ?? 0,
    ...table.rows.map((row) =>
      row.cells.reduce((sum, cell) => sum + Math.max(1, cell.style?.gridSpan ?? 1), 0),
    ),
  );
  const defaultColWidth = Math.max(720, Math.floor(9026 / maxCols));
  const colWidths = table.style?.columnWidthsTwips?.length
    ? table.style.columnWidthsTwips
    : Array.from({ length: maxCols }, () => defaultColWidth);

  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${Math.max(240, Math.round(w))}"/>`).join("")}</w:tblGrid>`;
  const tblPr =
    `<w:tblPr>` +
    `<w:tblW w:w="0" w:type="auto"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="D0D7DE"/>` +
    `</w:tblBorders>` +
    (table.style?.bidiVisual ? "<w:bidiVisual/>" : "") +
    `</w:tblPr>`;

  const rowsXml = table.rows
    .map((row) => {
      const trPrParts: string[] = [];
      if (row.style?.isHeader) trPrParts.push("<w:tblHeader/>");
      if (row.style?.cantSplit) trPrParts.push("<w:cantSplit/>");
      if (row.style?.heightTwips) {
        trPrParts.push(`<w:trHeight w:val="${Math.round(row.style.heightTwips)}"/>`);
      }
      const trPr = trPrParts.length > 0 ? `<w:trPr>${trPrParts.join("")}</w:trPr>` : "";
      const cellsXml = row.cells.map((cell) => serializeTableCell(cell, builder)).join("");
      return `<w:tr>${trPr}${cellsXml}</w:tr>`;
    })
    .join("");

  return `<w:tbl>${tblPr}${tblGrid}${rowsXml}</w:tbl>`;
}

function serializeDocNode(node: DocNode, builder: RelBuilder): string {
  return node.type === "table"
    ? serializeTable(node, builder)
    : serializeParagraph(node, builder);
}

function serializeSectPr(
  sectionPropertiesXml: string | undefined,
  headerRelIds: readonly string[],
  footerRelIds: readonly string[],
): string {
  const refs = [
    ...headerRelIds.map((id) => `<w:headerReference w:type="default" r:id="${id}"/>`),
    ...footerRelIds.map((id) => `<w:footerReference w:type="default" r:id="${id}"/>`),
  ].join("");

  if (sectionPropertiesXml && /<w:sectPr\b/i.test(sectionPropertiesXml)) {
    if (!refs) return sectionPropertiesXml;
    return sectionPropertiesXml.replace(/(<w:sectPr\b[^>]*>)/i, `$1${refs}`);
  }
  return (
    `<w:sectPr>${refs}` +
    `<w:pgSz w:w="${DEFAULT_PAGE_WIDTH_TWIPS}" w:h="${DEFAULT_PAGE_HEIGHT_TWIPS}"/>` +
    `<w:pgMar w:top="${DEFAULT_MARGIN_TOP_TWIPS}" w:right="${DEFAULT_MARGIN_RIGHT_TWIPS}" ` +
    `w:bottom="${DEFAULT_MARGIN_BOTTOM_TWIPS}" w:left="${DEFAULT_MARGIN_LEFT_TWIPS}" ` +
    `w:header="${DEFAULT_HEADER_TWIPS}" w:footer="${DEFAULT_FOOTER_TWIPS}" w:gutter="0"/>` +
    `</w:sectPr>`
  );
}

function buildStylesXml(): string {
  const headings = [1, 2, 3, 4, 5, 6]
    .map((level) => {
      const sizes = [44, 32, 28, 24, 22, 20];
      const sz = sizes[level - 1]!;
      return (
        `<w:style w:type="paragraph" w:styleId="Heading${level}">` +
        `<w:name w:val="heading ${level}"/>` +
        `<w:basedOn w:val="Normal"/>` +
        `<w:pPr><w:outlineLvl w:val="${level - 1}"/><w:spacing w:before="200" w:after="100"/></w:pPr>` +
        `<w:rPr><w:b/><w:sz w:val="${sz}"/><w:szCs w:val="${sz}"/></w:rPr>` +
        `</w:style>`
      );
    })
    .join("");

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${WORD_NS}">` +
    `<w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="SimSun"/>` +
    `<w:sz w:val="22"/><w:szCs w:val="22"/>` +
    `</w:rPr></w:rPrDefault></w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal">` +
    `<w:name w:val="Normal"/></w:style>` +
    headings +
    `</w:styles>`
  );
}

function buildRelsXml(builder: RelBuilder): string {
  const items = builder.rels
    .map((rel) => {
      const mode = rel.targetMode ? ` TargetMode="${rel.targetMode}"` : "";
      return `<Relationship Id="${rel.id}" Type="${rel.type}" Target="${escapeXml(rel.target)}"${mode}/>`;
    })
    .join("");
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${PKG_REL_NS}">${items}</Relationships>`
  );
}

function buildContentTypesXml(
  mediaExtensions: ReadonlySet<string>,
  headerParts: readonly string[],
  footerParts: readonly string[],
): string {
  const defaults = [
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`,
    `<Default Extension="xml" ContentType="application/xml"/>`,
    ...[...mediaExtensions].sort().map(
      (ext) => `<Default Extension="${ext}" ContentType="${mimeTypeForExtension(ext)}"/>`,
    ),
  ].join("");
  const overrides = [
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>`,
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>`,
    ...headerParts.map(
      (part) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`,
    ),
    ...footerParts.map(
      (part) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`,
    ),
  ].join("");
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="${CONTENT_TYPES_NS}">${defaults}${overrides}</Types>`
  );
}

/**
 * Build a minimal, standards-compliant OOXML `.docx` `OoxmlPackage` from any
 * `DocModel` and optional media assets map/array.
 */
export function createStarterOoxmlPackage(
  model: DocModel,
  mediaAssets?: readonly StarterMediaAsset[] | ReadonlyMap<string, Uint8Array>,
): OoxmlPackage {
  const builder = createRelBuilder();
  const parts = new Map<string, OoxmlPart>();
  const binaryAssets = new Map<string, Uint8Array>();

  // Always link word/styles.xml.
  addRel(builder, `${REL_NS}/styles`, "styles.xml");

  // Register explicitly supplied media assets so unreferenced parts survive too.
  if (mediaAssets instanceof Map) {
    for (const [partName, bytes] of mediaAssets) {
      if (bytes.byteLength === 0) continue;
      const mime = sniffImageContentType(bytes, mimeTypeForExtension(partName));
      const normalized = partName.startsWith("word/media/")
        ? partName
        : `word/media/${partName.replace(/^\/+/, "")}`;
      registerMedia(builder, bytes, mime, normalized);
    }
  } else if (Array.isArray(mediaAssets)) {
    for (const asset of mediaAssets) {
      if (asset.bytes.byteLength === 0) continue;
      registerMedia(builder, asset.bytes, asset.contentType, asset.partName);
    }
  }

  // Emit header & footer parts if present.
  const headerRelIds: string[] = [];
  const footerRelIds: string[] = [];
  const headerParts: string[] = [];
  const footerParts: string[] = [];

  for (let i = 0; i < (model.metadata.headerSections?.length ?? 0); i += 1) {
    const section = model.metadata.headerSections[i]!;
    const partName = `word/header${i + 1}.xml`;
    const relId = addRel(builder, `${REL_NS}/header`, `header${i + 1}.xml`);
    const bodyXml = section.nodes.map((node) => serializeDocNode(node, builder)).join("");
    parts.set(partName, {
      name: partName,
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:hdr xmlns:w="${WORD_NS}" xmlns:r="${REL_NS}">${bodyXml || "<w:p/>"}</w:hdr>`,
    });
    headerRelIds.push(relId);
    headerParts.push(partName);
  }

  for (let i = 0; i < (model.metadata.footerSections?.length ?? 0); i += 1) {
    const section = model.metadata.footerSections[i]!;
    const partName = `word/footer${i + 1}.xml`;
    const relId = addRel(builder, `${REL_NS}/footer`, `footer${i + 1}.xml`);
    const bodyXml = section.nodes.map((node) => serializeDocNode(node, builder)).join("");
    parts.set(partName, {
      name: partName,
      content:
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:ftr xmlns:w="${WORD_NS}" xmlns:r="${REL_NS}">${bodyXml || "<w:p/>"}</w:ftr>`,
    });
    footerRelIds.push(relId);
    footerParts.push(partName);
  }

  const bodyNodesXml = model.nodes.map((node) => serializeDocNode(node, builder)).join("");
  const sectPrXml = serializeSectPr(
    model.metadata.sectionPropertiesXml,
    headerRelIds,
    footerRelIds,
  );
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${WORD_NS}" xmlns:r="${REL_NS}" xmlns:wp="${WP_NS}" xmlns:a="${A_NS}" xmlns:pic="${PIC_NS}">` +
    `<w:body>${bodyNodesXml || "<w:p><w:r><w:t/></w:r></w:p>"}${sectPrXml}</w:body>` +
    `</w:document>`;

  for (const [partName, entry] of builder.mediaByPartName) {
    binaryAssets.set(partName, entry.bytes);
  }

  parts.set("[Content_Types].xml", {
    name: "[Content_Types].xml",
    content: buildContentTypesXml(builder.mediaExtensions, headerParts, footerParts),
  });
  parts.set("_rels/.rels", {
    name: "_rels/.rels",
    content:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<Relationships xmlns="${PKG_REL_NS}">` +
      `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="word/document.xml"/>` +
      `</Relationships>`,
  });
  parts.set("word/document.xml", { name: "word/document.xml", content: documentXml });
  parts.set("word/styles.xml", { name: "word/styles.xml", content: buildStylesXml() });
  parts.set("word/_rels/document.xml.rels", {
    name: "word/_rels/document.xml.rels",
    content: buildRelsXml(builder),
  });

  return { parts, binaryAssets };
}

/** Pack an `OoxmlPackage` into a standard `PK\x03\x04` ZIP byte array. */
export function ooxmlPackageToZipBytes(pkg: OoxmlPackage): Uint8Array {
  const files: Record<string, [Uint8Array, { level: 0 | 6 }]> = {};
  for (const [name, part] of pkg.parts) {
    files[name] = [strToU8(part.content), { level: 6 }];
  }
  for (const [name, data] of pkg.binaryAssets) {
    const ext = name.slice(name.lastIndexOf(".") + 1).toLowerCase();
    const store = ext === "png" || ext === "jpg" || ext === "jpeg" || ext === "gif" || ext === "webp";
    files[name] = [data, { level: store ? 0 : 6 }];
  }
  return zipSync(files);
}

// mhtml-document.ts — Clean-room MHTML (`multipart/related`) and Word HTML parser.
//
// Zero browser globals, zero external dependencies, zero network fetches:
// - Parses `MIME-Version: 1.0` / `multipart/related; boundary="..."`.
// - Decodes Quoted-Printable directly to raw bytes, then applies the part
//   charset (`gb2312`/`gbk` -> `gb18030`).
// - Decodes Base64 embedded parts indexed by `Content-Location` and `Content-ID`.
// - Strips `<script>`, `<iframe>`, `<object>`, `<embed>`, `<style>`, `on*`
//   handlers, `javascript:` links, and drops all external `http(s)://` image URLs.
// - Preserves Word conditional `<![if !vml]><img ...><![endif]>` while stripping
//   VML duplicate comments `<!--[if gte vml 1]>...<![endif]-->`.
// - Always emits a clean `DocModel` + editable starter `OoxmlPackage`.

import { OfficeLoadError } from "@arcships/office-runtime";
import type {
  DocModel,
  DocNode,
  HeadingLevel,
  ImageRunNode,
  ParagraphAlignment,
  ParagraphChildNode,
  ParagraphNode,
  ParagraphStyle,
  TableCellNode,
  TableNode,
  TableRowNode,
  TextStyle,
} from "../engine/types";
import { normalizeDocModel } from "../engine/normalize";
import type { DocxRuntimeLimits } from "../resource-limits";
import {
  base64ToUint8Array,
  bytesToDataUri,
  createStarterOoxmlPackage,
  decodeBytesWithCodePage,
  detectImageDimensions,
  extensionForMimeType,
  mimeTypeForExtension,
  sniffImageContentType,
  type ConvertedDocxImportResult,
  type StarterMediaAsset,
} from "./starter-ooxml";

interface MimePart {
  contentType: string;
  charset?: string;
  transferEncoding: string;
  contentLocation?: string;
  contentId?: string;
  rawBytes: Uint8Array;
}

const STRIP_ELEMENT_NAMES = new Set([
  "script",
  "style",
  "iframe",
  "frame",
  "frameset",
  "object",
  "embed",
  "applet",
  "noscript",
  "template",
  "head",
  "svg",
]);

const VOID_ELEMENTS = new Set([
  "area",
  "base",
  "br",
  "col",
  "embed",
  "hr",
  "img",
  "input",
  "link",
  "meta",
  "param",
  "source",
  "track",
  "wbr",
]);

const HTML_ENTITIES: Readonly<Record<string, string>> = Object.freeze({
  nbsp: " ",
  lt: "<",
  gt: ">",
  amp: "&",
  quot: '"',
  apos: "'",
  copy: "©",
  reg: "®",
  trade: "™",
  mdash: "—",
  ndash: "–",
  hellip: "…",
  ldquo: "“",
  rdquo: "”",
  lsquo: "‘",
  rsquo: "’",
  middot: "·",
});

function bytesOf(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

/** True for MHTML (`MIME-Version:` + `multipart/related`) or Word HTML disguised as `.doc`. */
export function isMhtmlBytes(input: ArrayBuffer | Uint8Array): boolean {
  const bytes = bytesOf(input);
  const head = new TextDecoder("utf-8", { fatal: false }).decode(
    bytes.subarray(0, Math.min(8192, bytes.byteLength)),
  );
  const trimmed = head.replace(/^\ufeff/, "").trimStart();
  const lower = trimmed.toLowerCase();
  if (
    /^mime-version:/im.test(trimmed) &&
    (/multipart\/related/i.test(trimmed) || /content-type:\s*text\/html/i.test(trimmed))
  ) {
    return true;
  }
  return (
    (lower.startsWith("<html") || lower.startsWith("<!doctype html")) &&
    (lower.includes("urn:schemas-microsoft-com:office:word") || lower.includes('xmlns:w="'))
  );
}

function decodeHtmlEntities(value: string): string {
  return value.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (full, entity: string) => {
    if (entity.startsWith("#x") || entity.startsWith("#X")) {
      const cp = Number.parseInt(entity.slice(2), 16);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : full;
    }
    if (entity.startsWith("#")) {
      const cp = Number.parseInt(entity.slice(1), 10);
      return Number.isFinite(cp) ? String.fromCodePoint(cp) : full;
    }
    return HTML_ENTITIES[entity.toLowerCase()] ?? full;
  });
}

function decodeQuotedPrintableBytes(rawBytes: Uint8Array): Uint8Array {
  const out: number[] = [];
  for (let i = 0; i < rawBytes.length; i += 1) {
    const b = rawBytes[i]!;
    if (b === 0x3d /* '=' */) {
      // Soft line break: =\r\n or =\n
      if (rawBytes[i + 1] === 0x0d && rawBytes[i + 2] === 0x0a) {
        i += 2;
        continue;
      }
      if (rawBytes[i + 1] === 0x0a) {
        i += 1;
        continue;
      }
      const h1 = rawBytes[i + 1];
      const h2 = rawBytes[i + 2];
      if (h1 !== undefined && h2 !== undefined) {
        const pair = String.fromCharCode(h1, h2);
        if (/^[0-9a-fA-F]{2}$/.test(pair)) {
          out.push(Number.parseInt(pair, 16));
          i += 2;
          continue;
        }
      }
    }
    out.push(b);
  }
  return new Uint8Array(out);
}

function findHeaderBodySplit(part: Uint8Array): { headerEnd: number; bodyStart: number } {
  for (let i = 0; i < part.length - 1; i += 1) {
    if (part[i] === 0x0d && part[i + 1] === 0x0a && part[i + 2] === 0x0d && part[i + 3] === 0x0a) {
      return { headerEnd: i, bodyStart: i + 4 };
    }
    if (part[i] === 0x0a && part[i + 1] === 0x0a) {
      return { headerEnd: i, bodyStart: i + 2 };
    }
  }
  return { headerEnd: part.length, bodyStart: part.length };
}

function parseMimeHeaders(headerText: string): Map<string, string> {
  const headers = new Map<string, string>();
  const unfolded = headerText.replace(/\r?\n[ \t]+/g, " ");
  for (const line of unfolded.split(/\r?\n/)) {
    const colon = line.indexOf(":");
    if (colon <= 0) continue;
    const key = line.slice(0, colon).trim().toLowerCase();
    const val = line.slice(colon + 1).trim();
    headers.set(key, val);
  }
  return headers;
}

function splitBytesByBoundary(data: Uint8Array, boundary: Uint8Array): Uint8Array[] {
  const parts: Uint8Array[] = [];
  let start = 0;
  let i = 0;
  const bLen = boundary.length;
  while (i <= data.length - bLen) {
    let match = true;
    for (let j = 0; j < bLen; j += 1) {
      if (data[i + j] !== boundary[j]) {
        match = false;
        break;
      }
    }
    if (match) {
      if (i > start) parts.push(data.subarray(start, i));
      let next = i + bLen;
      if (data[next] === 0x2d && data[next + 1] === 0x2d) break; // closing `--`
      if (data[next] === 0x0d && data[next + 1] === 0x0a) next += 2;
      else if (data[next] === 0x0a) next += 1;
      start = next;
      i = next;
      continue;
    }
    i += 1;
  }
  return parts;
}

function parseMhtmlParts(rawBytes: Uint8Array): MimePart[] {
  const latin1 = new TextDecoder("latin1");
  const { headerEnd, bodyStart } = findHeaderBodySplit(rawBytes);
  const topHeaders = parseMimeHeaders(latin1.decode(rawBytes.subarray(0, headerEnd)));
  const contentTypeHeader = topHeaders.get("content-type") ?? "";
  const boundaryMatch = /boundary\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(contentTypeHeader);
  const boundaryStr = boundaryMatch?.[1] ?? boundaryMatch?.[2];

  if (!boundaryStr) {
    // Standalone HTML document disguised as `.doc`.
    const charsetMatch = /charset\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(contentTypeHeader);
    return [
      {
        contentType: contentTypeHeader.split(";", 1)[0]?.trim().toLowerCase() || "text/html",
        charset: charsetMatch?.[1] ?? charsetMatch?.[2],
        transferEncoding: (topHeaders.get("content-transfer-encoding") ?? "8bit").toLowerCase(),
        rawBytes: rawBytes.subarray(bodyStart === rawBytes.length ? 0 : bodyStart),
      },
    ];
  }

  const encoder = new TextEncoder();
  const boundaryBytes = encoder.encode(`--${boundaryStr}`);
  const chunks = splitBytesByBoundary(rawBytes, boundaryBytes);
  const parts: MimePart[] = [];

  for (const chunk of chunks.slice(1)) {
    const split = findHeaderBodySplit(chunk);
    const headers = parseMimeHeaders(latin1.decode(chunk.subarray(0, split.headerEnd)));
    const ctHeader = headers.get("content-type") ?? "application/octet-stream";
    const ct = ctHeader.split(";", 1)[0]?.trim().toLowerCase() || "application/octet-stream";
    const charsetMatch = /charset\s*=\s*(?:"([^"]+)"|([^\s;]+))/i.exec(ctHeader);
    const transferEncoding = (headers.get("content-transfer-encoding") ?? "8bit").toLowerCase();
    const contentLocation = headers.get("content-location")?.trim();
    const contentId = headers.get("content-id")?.trim().replace(/^<|>$/g, "");
    const rawBody = chunk.subarray(split.bodyStart);

    // Strip trailing CRLF introduced by the next boundary delimiter.
    let trimEnd = rawBody.length;
    if (trimEnd >= 2 && rawBody[trimEnd - 2] === 0x0d && rawBody[trimEnd - 1] === 0x0a) {
      trimEnd -= 2;
    } else if (trimEnd >= 1 && rawBody[trimEnd - 1] === 0x0a) {
      trimEnd -= 1;
    }
    const bodySlice = rawBody.subarray(0, trimEnd);
    let decodedBytes: Uint8Array;
    if (transferEncoding === "quoted-printable") {
      decodedBytes = decodeQuotedPrintableBytes(bodySlice);
    } else if (transferEncoding === "base64") {
      decodedBytes = base64ToUint8Array(latin1.decode(bodySlice)) ?? new Uint8Array(0);
    } else {
      decodedBytes = bodySlice;
    }

    parts.push({
      contentType: ct,
      charset: charsetMatch?.[1] ?? charsetMatch?.[2],
      transferEncoding,
      contentLocation,
      contentId,
      rawBytes: decodedBytes,
    });
  }

  return parts;
}

function indexEmbeddedMedia(parts: readonly MimePart[]): {
  lookup: Map<string, StarterMediaAsset>;
  allImages: StarterMediaAsset[];
} {
  const lookup = new Map<string, StarterMediaAsset>();
  const allImages: StarterMediaAsset[] = [];

  for (const part of parts) {
    if (!part.contentType.startsWith("image/") || part.rawBytes.byteLength === 0) continue;
    const contentType = sniffImageContentType(part.rawBytes, part.contentType);
    const ext = extensionForMimeType(contentType);
    const partName = `word/media/image${allImages.length + 1}.${ext}`;
    const asset: StarterMediaAsset = { partName, contentType, bytes: part.rawBytes };
    allImages.push(asset);

    if (part.contentLocation) {
      const loc = part.contentLocation.replace(/\\/g, "/");
      const lower = loc.toLowerCase();
      lookup.set(lower, asset);
      const base = lower.slice(lower.lastIndexOf("/") + 1);
      if (base) lookup.set(base, asset);
      // Also index `<folder>/<file>` suffix (e.g. `oa.files/image001.png`).
      const segments = lower.split("/").filter(Boolean);
      if (segments.length >= 2) {
        lookup.set(`${segments[segments.length - 2]}/${segments[segments.length - 1]}`, asset);
      }
    }
    if (part.contentId) {
      lookup.set(`cid:${part.contentId.toLowerCase()}`, asset);
      lookup.set(part.contentId.toLowerCase(), asset);
    }
  }

  return { lookup, allImages };
}

function sanitizeHref(href: string | undefined): string | undefined {
  if (!href) return undefined;
  const trimmed = href.trim();
  if (!trimmed) return undefined;
  const lower = trimmed.toLowerCase();
  if (lower.startsWith("javascript:") || lower.startsWith("vbscript:") || lower.startsWith("data:")) {
    return undefined;
  }
  if (/^https?:|^mailto:/i.test(trimmed)) return trimmed;
  return undefined;
}

function parseAttributes(attrText: string): Map<string, string> {
  const map = new Map<string, string>();
  const re = /([a-zA-Z_:][\w.:-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(attrText)) !== null) {
    const key = m[1]!.toLowerCase();
    // Strip all inline event handlers (`onclick`, `onerror`, `onload`, etc.).
    if (key.startsWith("on")) continue;
    const rawVal = m[2] ?? m[3] ?? m[4] ?? "";
    map.set(key, decodeHtmlEntities(rawVal));
  }
  return map;
}

function parseStyleAlign(styleText: string | undefined): ParagraphAlignment | undefined {
  if (!styleText) return undefined;
  const match = /text-align\s*:\s*([a-z]+)/i.exec(styleText);
  const val = match?.[1]?.toLowerCase();
  if (val === "center" || val === "right" || val === "left" || val === "justify") {
    return val;
  }
  return undefined;
}

function parseStyleColor(styleText: string | undefined): string | undefined {
  if (!styleText) return undefined;
  const match = /(?:^|;)\s*color\s*:\s*([^;]+)/i.exec(styleText);
  const raw = match?.[1]?.trim();
  if (!raw) return undefined;
  if (/^#[0-9a-f]{3,6}$/i.test(raw)) return raw;
  const rgb = /rgb\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)/i.exec(raw);
  if (rgb) {
    const hex = (v: string) =>
      Math.max(0, Math.min(255, Number.parseInt(v, 10))).toString(16).padStart(2, "0");
    return `#${hex(rgb[1]!)}${hex(rgb[2]!)}${hex(rgb[3]!)}`;
  }
  return undefined;
}

function parseStyleFontSizePt(styleText: string | undefined): number | undefined {
  if (!styleText) return undefined;
  const match = /font-size\s*:\s*(\d+(?:\.\d+)?)\s*(pt|px)/i.exec(styleText);
  if (!match) return undefined;
  const num = Number.parseFloat(match[1]!);
  if (!Number.isFinite(num) || num <= 0) return undefined;
  return match[2]!.toLowerCase() === "px" ? Number(((num * 72) / 96).toFixed(2)) : num;
}

function preprocessWordHtml(html: string): string {
  // Remove normal HTML comments (including Word's `<!--[if gte vml 1]>...<![endif]-->`
  // blocks), while keeping the non-VML HTML fallback inside `<![if !vml]>...<![endif]>`.
  return html
    .replace(/<!--[\s\S]*?-->/g, "")
    .replace(/<!\[if\b[^\]]*\]>/gi, "")
    .replace(/<!\[endif\]>/gi, "");
}

function resolveEmbeddedImage(
  src: string | undefined,
  attrs: Map<string, string>,
  mediaLookup: ReadonlyMap<string, StarterMediaAsset>,
  fallbackAssets: StarterMediaAsset[],
): ImageRunNode | undefined {
  if (!src) return undefined;
  const trimmed = src.trim();
  const lower = trimmed.toLowerCase();

  // Never fetch external http(s) resources!
  if (/^(?:https?:)?\/\//i.test(lower)) {
    return undefined;
  }

  let asset: StarterMediaAsset | undefined;
  if (lower.startsWith("data:image/")) {
    const m = /^data:(image\/[^;,]+)(?:;base64)?,(.+)$/i.exec(trimmed);
    if (m) {
      const bytes = base64ToUint8Array(m[2]!);
      if (bytes && bytes.byteLength > 0) {
        const contentType = sniffImageContentType(bytes, m[1]!.toLowerCase());
        const ext = extensionForMimeType(contentType);
        asset = {
          partName: `word/media/image${fallbackAssets.length + 1}.${ext}`,
          contentType,
          bytes,
        };
        fallbackAssets.push(asset);
      }
    }
  } else {
    const normalized = lower.replace(/\\/g, "/");
    asset = mediaLookup.get(normalized);
    if (!asset) {
      const segments = normalized.split("/").filter(Boolean);
      if (segments.length >= 2) {
        asset = mediaLookup.get(`${segments[segments.length - 2]}/${segments[segments.length - 1]}`);
      }
    }
    if (!asset) {
      const base = normalized.slice(normalized.lastIndexOf("/") + 1);
      asset = mediaLookup.get(base);
    }
    if (!asset && !lower.startsWith("cid:")) {
      const ext = normalized.slice(normalized.lastIndexOf(".") + 1);
      if (mimeTypeForExtension(ext).startsWith("image/")) {
        for (const [key, candidate] of mediaLookup) {
          if (key.endsWith(`/${normalized}`) || key.endsWith(normalized)) {
            asset = candidate;
            break;
          }
        }
      }
    }
  }

  if (!asset) return undefined;
  const dims = detectImageDimensions(asset.bytes, asset.contentType);
  const attrW = Number.parseInt(attrs.get("width") ?? "", 10);
  const attrH = Number.parseInt(attrs.get("height") ?? "", 10);
  return {
    type: "image",
    partName: asset.partName,
    contentType: asset.contentType,
    data: asset.bytes,
    src: bytesToDataUri(asset.bytes, asset.contentType),
    widthPx: Number.isFinite(attrW) && attrW > 0 ? attrW : (dims.widthPx ?? 160),
    heightPx: Number.isFinite(attrH) && attrH > 0 ? attrH : (dims.heightPx ?? 96),
    ...(attrs.get("alt") ? { alt: attrs.get("alt") } : {}),
  };
}

function parseHtmlToNodes(
  rawHtml: string,
  mediaLookup: ReadonlyMap<string, StarterMediaAsset>,
  extraAssets: StarterMediaAsset[],
): DocNode[] {
  const html = preprocessWordHtml(rawHtml);
  const bodyMatch = /<body\b[^>]*>([\s\S]*?)<\/body>/i.exec(html);
  const content = bodyMatch ? bodyMatch[1]! : html;

  const nodes: DocNode[] = [];
  let currentRuns: ParagraphChildNode[] = [];
  let currentParaStyle: ParagraphStyle = {};
  let paraActive = false;
  let activeLink: string | undefined;
  const styleStack: TextStyle[] = [{}];
  const currentStyle = (): TextStyle => styleStack[styleStack.length - 1]!;

  let skipTag: string | undefined;
  let skipDepth = 0;

  // Table stack (supports simple tables cleanly; flattens nested tables).
  let tableRows: TableRowNode[] = [];
  let currentRowCells: TableCellNode[] = [];
  let currentCellNodes: DocNode[] = [];
  let currentCellSpan = 1;
  let inTable = false;
  let inCell = false;

  const pushText = (rawText: string): void => {
    const decoded = decodeHtmlEntities(rawText).replace(/\r?\n/g, " ").replace(/[ \t]+/g, " ");
    if (!decoded) return;
    if (decoded === " " && currentRuns.length === 0) return;
    paraActive = true;
    const style = currentStyle();
    const hasStyle = Object.keys(style).length > 0;
    const prev = currentRuns[currentRuns.length - 1];
    if (
      prev &&
      prev.type === "text" &&
      prev.link === activeLink &&
      JSON.stringify(prev.style ?? null) === JSON.stringify(hasStyle ? style : null)
    ) {
      prev.text += decoded;
      return;
    }
    currentRuns.push({
      type: "text",
      text: decoded,
      ...(hasStyle ? { style: { ...style } } : {}),
      ...(activeLink ? { link: activeLink } : {}),
    });
  };

  const commitParagraph = (): void => {
    if (!paraActive && currentRuns.length === 0) return;
    // Trim trailing/leading whitespace on single-space noise paragraphs.
    const hasImage = currentRuns.some((c) => c.type === "image");
    const plain = currentRuns
      .map((c) => (c.type === "text" ? c.text : ""))
      .join("")
      .trim();
    if (!hasImage && plain.length === 0) {
      currentRuns = [];
      currentParaStyle = {};
      paraActive = false;
      return;
    }
    const para: ParagraphNode = {
      type: "paragraph",
      children: currentRuns.length > 0 ? currentRuns : [{ type: "text", text: "" }],
      ...(Object.keys(currentParaStyle).length > 0 ? { style: { ...currentParaStyle } } : {}),
    };
    currentRuns = [];
    currentParaStyle = {};
    paraActive = false;
    if (inCell) {
      currentCellNodes.push(para);
    } else {
      nodes.push(para);
    }
  };

  const tokenRe = /<(\/?)([a-zA-Z][\w:-]*)([\s\S]*?)(\/?)>/g;
  let lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = tokenRe.exec(content)) !== null) {
    if (!skipTag && match.index > lastIndex) {
      pushText(content.slice(lastIndex, match.index));
    }
    lastIndex = match.index + match[0].length;

    const isClosing = match[1] === "/";
    const tag = match[2]!.toLowerCase();
    const attrsText = match[3] ?? "";
    const isSelfClosing = match[4] === "/" || VOID_ELEMENTS.has(tag);

    if (skipTag) {
      if (tag === skipTag) {
        if (isClosing) {
          skipDepth -= 1;
          if (skipDepth <= 0) skipTag = undefined;
        } else if (!isSelfClosing) {
          skipDepth += 1;
        }
      }
      continue;
    }

    if (STRIP_ELEMENT_NAMES.has(tag)) {
      if (!isClosing && !isSelfClosing) {
        skipTag = tag;
        skipDepth = 1;
      }
      continue;
    }

    const attrs = isClosing ? new Map<string, string>() : parseAttributes(attrsText);

    if (!isClosing) {
      if (/^h[1-6]$/.test(tag)) {
        commitParagraph();
        currentParaStyle = {
          headingLevel: Number.parseInt(tag[1]!, 10) as HeadingLevel,
          ...(parseStyleAlign(attrs.get("style")) ? { align: parseStyleAlign(attrs.get("style")) } : {}),
        };
        paraActive = true;
      } else if (tag === "p") {
        commitParagraph();
        const align = parseStyleAlign(attrs.get("style")) ?? parseStyleAlign(`text-align:${attrs.get("align") ?? ""}`);
        currentParaStyle = align ? { align } : {};
      } else if (tag === "br") {
        pushText("\n");
      } else if (tag === "table") {
        commitParagraph();
        inTable = true;
        tableRows = [];
      } else if (tag === "tr" && inTable) {
        currentRowCells = [];
      } else if ((tag === "td" || tag === "th") && inTable) {
        inCell = true;
        currentCellNodes = [];
        currentCellSpan = Math.max(1, Number.parseInt(attrs.get("colspan") ?? "1", 10) || 1);
        if (tag === "th") {
          styleStack.push({ ...currentStyle(), bold: true });
        }
      } else if (tag === "img") {
        const imgNode = resolveEmbeddedImage(attrs.get("src"), attrs, mediaLookup, extraAssets);
        if (imgNode) {
          paraActive = true;
          currentRuns.push(imgNode);
        }
      } else if (tag === "b" || tag === "strong") {
        styleStack.push({ ...currentStyle(), bold: true });
      } else if (tag === "i" || tag === "em") {
        styleStack.push({ ...currentStyle(), italic: true });
      } else if (tag === "u") {
        styleStack.push({ ...currentStyle(), underline: true });
      } else if (tag === "s" || tag === "strike" || tag === "del") {
        styleStack.push({ ...currentStyle(), strike: true });
      } else if (tag === "a") {
        activeLink = sanitizeHref(attrs.get("href"));
      } else if (tag === "span" || tag === "font") {
        const nextStyle: TextStyle = { ...currentStyle() };
        const color = parseStyleColor(attrs.get("style")) ?? attrs.get("color");
        if (color) nextStyle.color = color;
        const sizePt = parseStyleFontSizePt(attrs.get("style"));
        if (sizePt) nextStyle.fontSizePt = sizePt;
        const styleStr = attrs.get("style") ?? "";
        if (/font-weight\s*:\s*(?:bold|[6-9]00)/i.test(styleStr)) nextStyle.bold = true;
        if (/font-style\s*:\s*italic/i.test(styleStr)) nextStyle.italic = true;
        styleStack.push(nextStyle);
      }
    } else {
      if (/^h[1-6]$/.test(tag) || tag === "p") {
        commitParagraph();
      } else if (tag === "td" || tag === "th") {
        commitParagraph();
        if (tag === "th" && styleStack.length > 1) styleStack.pop();
        if (currentCellNodes.length === 0) {
          currentCellNodes.push({ type: "paragraph", children: [{ type: "text", text: "" }] });
        }
        currentRowCells.push({
          type: "table-cell",
          nodes: currentCellNodes,
          ...(currentCellSpan > 1 ? { style: { gridSpan: currentCellSpan } } : {}),
        });
        currentCellNodes = [];
        currentCellSpan = 1;
        inCell = false;
      } else if (tag === "tr" && inTable) {
        if (currentRowCells.length > 0) {
          tableRows.push({ type: "table-row", cells: currentRowCells });
        }
        currentRowCells = [];
      } else if (tag === "table" && inTable) {
        if (currentRowCells.length > 0) {
          tableRows.push({ type: "table-row", cells: currentRowCells });
          currentRowCells = [];
        }
        if (tableRows.length > 0) {
          const maxCols = Math.max(
            1,
            ...tableRows.map((row) =>
              row.cells.reduce((sum, cell) => sum + Math.max(1, cell.style?.gridSpan ?? 1), 0),
            ),
          );
          const colWidth = Math.max(960, Math.floor(9026 / maxCols));
          const table: TableNode = {
            type: "table",
            style: { columnWidthsTwips: Array.from({ length: maxCols }, () => colWidth) },
            rows: tableRows,
          };
          nodes.push(table);
        }
        tableRows = [];
        inTable = false;
      } else if (
        tag === "b" ||
        tag === "strong" ||
        tag === "i" ||
        tag === "em" ||
        tag === "u" ||
        tag === "s" ||
        tag === "strike" ||
        tag === "del" ||
        tag === "span" ||
        tag === "font"
      ) {
        if (styleStack.length > 1) styleStack.pop();
      } else if (tag === "a") {
        activeLink = undefined;
      }
    }
  }

  if (!skipTag && lastIndex < content.length) {
    pushText(content.slice(lastIndex));
  }
  commitParagraph();

  return nodes.length > 0 ? nodes : [{ type: "paragraph", children: [{ type: "text", text: "" }] }];
}

/**
 * Parse an MHTML (`multipart/related`) or Word HTML document into a clean
 * `DocModel` and an editable starter OOXML `.docx` package.
 *
 * Strictly offline & sanitized: strips `<script>`, `<iframe>`, `on*` handlers,
 * `javascript:` URIs, and never fetches external `http(s)://` resources.
 */
export async function importMhtmlDocumentBuffer(
  input: ArrayBuffer | Uint8Array,
  _limits?: Readonly<DocxRuntimeLimits>,
  options?: { signal?: AbortSignal },
): Promise<ConvertedDocxImportResult> {
  if (options?.signal?.aborted) {
    throw new OfficeLoadError({
      code: "ABORTED",
      message: "MHTML document import was aborted.",
      phase: "parse",
    });
  }
  const bytes = bytesOf(input);
  const parts = parseMhtmlParts(bytes);
  const htmlPart = parts.find((p) => p.contentType.includes("html")) ?? parts[0];
  if (!htmlPart) {
    throw new OfficeLoadError({
      code: "INVALID_SOURCE",
      message: "MHTML container does not contain an HTML document part.",
      phase: "parse",
    });
  }

  // Detect charset from MIME header, falling back to `<meta charset=...>` inside ASCII head.
  let charset = htmlPart.charset;
  if (!charset) {
    const asciiHead = new TextDecoder("latin1").decode(
      htmlPart.rawBytes.subarray(0, Math.min(4096, htmlPart.rawBytes.byteLength)),
    );
    const metaMatch = /charset\s*=\s*["']?([a-zA-Z0-9_-]+)/i.exec(asciiHead);
    charset = metaMatch?.[1] ?? "utf-8";
  }

  const htmlText = decodeBytesWithCodePage(htmlPart.rawBytes, charset);
  const { lookup, allImages } = indexEmbeddedMedia(parts);
  const extraAssets: StarterMediaAsset[] = [];
  const nodes = parseHtmlToNodes(htmlText, lookup, extraAssets);

  const mediaAssets: StarterMediaAsset[] = [...allImages, ...extraAssets];
  const warnings: string[] = [];

  const rawModel: DocModel = {
    nodes,
    metadata: {
      sourceParts: 0,
      sourcePartNames: { document: "word/document.xml", origin: "document.mht" },
      sourceFormat: "mhtml",
      defaultExportFormat: "docx",
      isConvertedFromLegacy: true,
      warnings,
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
      sectionPropertiesXml:
        '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
        '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="851" w:footer="992" w:gutter="0"/></w:sectPr>',
    },
  };

  const pkg = createStarterOoxmlPackage(rawModel, mediaAssets);
  rawModel.metadata.sourceParts = pkg.parts.size;
  const model = normalizeDocModel(rawModel);

  return {
    package: pkg,
    model,
    sourceFormat: "mhtml",
    defaultExportFormat: "docx",
    isConvertedFromLegacy: true,
    warnings,
  };
}

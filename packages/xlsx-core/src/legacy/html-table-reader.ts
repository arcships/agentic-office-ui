import {
  buildXlsxBytesFromModel,
  type LegacyCellModel,
  type LegacyCellValue,
  type LegacyMergedRange,
  type LegacyWorkbookModel,
} from "./ooxml-builder";

const utf8Decoder = new TextDecoder("utf-8", { fatal: false });
const utf16LeDecoder = new TextDecoder("utf-16le", { fatal: false });
const utf16BeDecoder = new TextDecoder("utf-16be", { fatal: false });

const NAMED_ENTITIES: Record<string, string> = {
  amp: "&",
  lt: "<",
  gt: ">",
  quot: '"',
  apos: "'",
  nbsp: " ",
  copy: "©",
  reg: "®",
  trade: "™",
  mdash: "—",
  ndash: "–",
  hellip: "…",
  yen: "¥",
  euro: "€",
};

const DANGEROUS_TAG_BLOCK_RE = /<(script|style|iframe|object|embed|svg|noscript|template)\b[\s\S]*?<\/\1\s*>/gi;
const DANGEROUS_VOID_TAG_RE = /<(script|iframe|object|embed|link|meta|base|img)\b[^>]*\/?>/gi;
const HTML_COMMENT_RE = /<!--[\s\S]*?-->/g;
const ON_EVENT_ATTR_RE = /\s+on[a-z0-9_-]+\s*=\s*(?:"[^"]*"|'[^']*'|[^\s>]+)/gi;
const EXTERNAL_URL_ATTR_RE = /\s+(?:src|href|background|action|formaction|data|poster)\s*=\s*(?:"\s*(?:https?:|\/\/|ftp:|javascript:|vbscript:|data:)[^"]*"|'\s*(?:https?:|\/\/|ftp:|javascript:|vbscript:|data:)[^']*'|(?:\s*(?:https?:|\/\/|ftp:|javascript:|vbscript:|data:)[^\s>]+))/gi;

function decodeHtmlBytes(input: Uint8Array | string): string {
  if (typeof input === "string") return input.startsWith("\ufeff") ? input.slice(1) : input;
  let text: string;
  if (input.byteLength >= 2 && input[0] === 0xff && input[1] === 0xfe) {
    text = utf16LeDecoder.decode(input.subarray(2));
  } else if (input.byteLength >= 2 && input[0] === 0xfe && input[1] === 0xff) {
    text = utf16BeDecoder.decode(input.subarray(2));
  } else {
    text = utf8Decoder.decode(input);
    const charsetMatch = /charset\s*=\s*["']?([a-zA-Z0-9_-]+)/i.exec(text.slice(0, 2048));
    const charset = charsetMatch?.[1]?.toLowerCase();
    if (charset && (charset === "gbk" || charset === "gb2312" || charset === "gb18030")) {
      try {
        text = new TextDecoder(charset, { fatal: false }).decode(input);
      } catch {
        // Fallback to UTF-8 decoded text when host lacks legacy codec.
      }
    }
  }
  return text.startsWith("\ufeff") ? text.slice(1) : text;
}

function decodeHtmlEntities(raw: string): string {
  return raw.replace(/&(#x[0-9a-f]+|#\d+|[a-z]+);/gi, (match, entity: string) => {
    const lower = entity.toLowerCase();
    if (lower.startsWith("#x")) {
      const cp = parseInt(lower.slice(2), 16);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : match;
    }
    if (lower.startsWith("#")) {
      const cp = parseInt(lower.slice(1), 10);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff ? String.fromCodePoint(cp) : match;
    }
    return NAMED_ENTITIES[lower] ?? match;
  });
}

/**
 * Strips `<script>`, `<style>`, `<iframe>`, `<object>`, `<embed>`, `<svg>`,
 * inline `on*` event handlers, and external URL fetch attributes so untrusted
 * ERP HTML exports cannot execute scripts or trigger network requests.
 */
export function sanitizeHtmlTableMarkup(html: string): string {
  return html
    .replace(HTML_COMMENT_RE, "")
    .replace(DANGEROUS_TAG_BLOCK_RE, "")
    .replace(DANGEROUS_VOID_TAG_RE, (tag) => {
      // Preserve `<meta charset="...">` only for inspection prior to calling this.
      return tag.toLowerCase().startsWith("<meta") ? "" : "";
    })
    .replace(ON_EVENT_ATTR_RE, "")
    .replace(EXTERNAL_URL_ATTR_RE, "");
}

function parseAttributes(attrText: string): Map<string, string> {
  const attrs = new Map<string, string>();
  const re = /([a-zA-Z_:][a-zA-Z0-9_.:-]*)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;
  let match: RegExpExecArray | null;
  while ((match = re.exec(attrText)) !== null) {
    const name = match[1]!.toLowerCase();
    const rawVal = match[2] ?? match[3] ?? match[4] ?? "";
    attrs.set(name, decodeHtmlEntities(rawVal));
  }
  return attrs;
}

function stripTagsToText(fragment: string): string {
  const withBreaks = fragment
    .replace(/<br\s*\/?>/gi, "\n")
    .replace(/<\/(?:p|div|li|h[1-6])\s*>/gi, "\n");
  const plain = withBreaks.replace(/<[^>]+>/g, "");
  return decodeHtmlEntities(plain)
    .replace(/\r\n?/g, "\n")
    .replace(/\u00a0/g, " ")
    .trim();
}

function parseCellValue(
  text: string,
  attrs: Map<string, string>,
): LegacyCellValue {
  const xNum = attrs.get("x:num");
  const hasXNum = attrs.has("x:num");
  const isTextForced = attrs.get("x:str") !== undefined || /mso-number-format\s*:\s*['"]?@/i.test(attrs.get("style") ?? "");

  if (hasXNum) {
    const candidate = (xNum && xNum.trim().length > 0 ? xNum : text).replace(/,/g, "").trim();
    const n = Number(candidate);
    if (candidate !== "" && Number.isFinite(n)) return n;
  }

  if (!isTextForced && text !== "") {
    const cleaned = text.replace(/,/g, "").trim();
    if (/^-?(?:\d+\.?\d*|\.\d+)$/.test(cleaned)) {
      const n = Number(cleaned);
      if (Number.isFinite(n)) return n;
    }
    if (/^true$/i.test(text)) return true;
    if (/^false$/i.test(text)) return false;
  }

  return text;
}

function parseFormulaAttr(attrs: Map<string, string>): string | null {
  const raw = attrs.get("x:fmla") ?? attrs.get("data-formula");
  if (!raw) return null;
  const trimmed = raw.trim();
  if (!trimmed) return null;
  return trimmed.startsWith("=") ? trimmed : `=${trimmed}`;
}

function extractTitle(sanitizedHtml: string): string | undefined {
  const match = /<title\b[^>]*>([\s\S]*?)<\/title\s*>/i.exec(sanitizedHtml);
  if (!match) return undefined;
  const title = stripTagsToText(match[1]!);
  return title || undefined;
}

function parseSingleTable(
  tableInnerHtml: string,
  fallbackName: string,
): { name: string; cells: LegacyCellModel[]; mergedRanges: LegacyMergedRange[] } {
  const cells: LegacyCellModel[] = [];
  const mergedRanges: LegacyMergedRange[] = [];
  const occupied = new Set<string>();
  const rowRe = /<tr\b[^>]*>([\s\S]*?)<\/tr\s*>/gi;
  const cellRe = /<(td|th)\b([^>]*)>([\s\S]*?)<\/\1\s*>/gi;

  let rowIdx = 0;
  let rowMatch: RegExpExecArray | null;
  while ((rowMatch = rowRe.exec(tableInnerHtml)) !== null) {
    const rowHtml = rowMatch[1]!;
    let colIdx = 0;
    cellRe.lastIndex = 0;
    let cellMatch: RegExpExecArray | null;
    while ((cellMatch = cellRe.exec(rowHtml)) !== null) {
      while (occupied.has(`${rowIdx}:${colIdx}`)) colIdx += 1;
      const tag = cellMatch[1]!.toLowerCase();
      const attrs = parseAttributes(cellMatch[2] ?? "");
      const text = stripTagsToText(cellMatch[3] ?? "");
      const rawColSpan = parseInt(attrs.get("colspan") ?? "1", 10);
      const rawRowSpan = parseInt(attrs.get("rowspan") ?? "1", 10);
      const colSpan = Number.isFinite(rawColSpan) && rawColSpan > 1 ? Math.min(rawColSpan, 256) : 1;
      const rowSpan = Number.isFinite(rawRowSpan) && rawRowSpan > 1 ? Math.min(rawRowSpan, 1024) : 1;

      if (colSpan > 1 || rowSpan > 1) {
        mergedRanges.push({
          startRow: rowIdx,
          startCol: colIdx,
          endRow: rowIdx + rowSpan - 1,
          endCol: colIdx + colSpan - 1,
        });
        for (let dr = 0; dr < rowSpan; dr += 1) {
          for (let dc = 0; dc < colSpan; dc += 1) {
            if (dr !== 0 || dc !== 0) occupied.add(`${rowIdx + dr}:${colIdx + dc}`);
          }
        }
      }

      const formula = parseFormulaAttr(attrs);
      const value = parseCellValue(text, attrs);
      const styleAttr = attrs.get("style") ?? "";
      const isBold = tag === "th" || /font-weight\s*:\s*(?:bold|[6-9]00)/i.test(styleAttr);

      cells.push({
        row: rowIdx,
        col: colIdx,
        value,
        ...(formula ? { formula } : {}),
        ...(isBold ? { styleIndex: 1 } : {}),
      });

      colIdx += colSpan;
    }
    rowIdx += 1;
  }

  return { name: fallbackName, cells, mergedRanges };
}

export interface ParseHtmlTableOptions {
  /** Sheet name fallback when `<title>` is absent. */
  sheetName?: string;
}

/**
 * Parses an ERP HTML `<table>` file disguised as `.xls` into a normalized
 * workbook model. Sanitizes scripts/iframes/handlers and blocks all external
 * URL fetches.
 */
export function parseHtmlTableToWorkbookModel(
  input: Uint8Array | string,
  options?: ParseHtmlTableOptions,
): LegacyWorkbookModel {
  const decoded = decodeHtmlBytes(input);
  const rawTitle = extractTitle(decoded.replace(HTML_COMMENT_RE, "").replace(DANGEROUS_TAG_BLOCK_RE, ""));
  const sanitized = sanitizeHtmlTableMarkup(decoded);
  const baseName = options?.sheetName || rawTitle || "Sheet1";

  const tableRe = /<table\b[^>]*>([\s\S]*?)<\/table\s*>/gi;
  const sheets: LegacyWorkbookModel["sheets"] = [];
  let match: RegExpExecArray | null;
  let tableIndex = 0;
  while ((match = tableRe.exec(sanitized)) !== null) {
    tableIndex += 1;
    const sheetName = tableIndex === 1 ? baseName : `${baseName.slice(0, 26)}_${tableIndex}`;
    const parsed = parseSingleTable(match[1]!, sheetName);
    sheets.push(parsed);
  }

  if (sheets.length === 0) {
    sheets.push({ name: baseName, cells: [], mergedRanges: [] });
  }

  return {
    sourceFormat: "html-xls",
    sheets,
  };
}

/**
 * Converts an HTML `<table>` pseudo-`.xls` file into standard OOXML `.xlsx`
 * bytes (`PK\x03\x04`).
 */
export function convertHtmlTableToXlsxBytes(
  input: Uint8Array | string,
  options?: ParseHtmlTableOptions,
): Uint8Array {
  return buildXlsxBytesFromModel(parseHtmlTableToWorkbookModel(input, options));
}

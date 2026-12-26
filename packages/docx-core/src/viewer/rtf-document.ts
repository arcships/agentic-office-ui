// rtf-document.ts — Clean-room RTF 1.9.1 document parser.
//
// Extends the patterns from `editor/clipboard-rtf.ts` to full documents:
// - `\ansicpgN` (`936` -> `gb18030`!) contiguous `\'xx` byte decoding.
// - `\ucN` ANSI fallback skipping after `\uNNNN` Unicode escapes.
// - `\fonttbl`, `\colortbl`, bold/italic/underline/strike/size/color/align/headings.
// - `\trowd` / `\cellx` / `\intbl` / `\cell` / `\row` tables (including Word's
//   end-of-row `\trowd...\row` block pattern).
// - `{\*\shppict{\pict ... \pngblip|\jpegblip ...}}` & standalone `\pict` hex images.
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
  bytesToDataUri,
  createStarterOoxmlPackage,
  decodeBytesWithCodePage,
  detectImageDimensions,
  extensionForMimeType,
  sniffImageContentType,
  type ConvertedDocxImportResult,
  type StarterMediaAsset,
} from "./starter-ooxml";

const RTF_SKIP_DESTINATIONS = new Set([
  "fonttbl",
  "colortbl",
  "stylesheet",
  "info",
  "object",
  "header",
  "headerl",
  "headerr",
  "headerf",
  "footer",
  "footerl",
  "footerr",
  "footerf",
  "footnote",
  "annotation",
  "generator",
  "listtable",
  "listoverridetable",
  "themedata",
  "colorschememapping",
  "latentstyles",
  "datastore",
  "xmlnstbl",
  "rsidtbl",
  "pgptbl",
  "pnseclvl",
  "defchp",
  "defpap",
  "filetbl",
  "revtbl",
  "xmlname",
  "mmathpr",
  "wgrffmtfilter",
  "fchars",
  "lchars",
  "nonshppict",
  "picprop",
  "blipuid",
  "panose",
  "falt",
  "field",
  "fldinst",
  "company",
  "operator",
  "bkmkstart",
  "bkmkend",
  "userprops",
]);

interface RtfGroupState {
  style: TextStyle;
  align?: ParagraphAlignment;
  headingLevel?: HeadingLevel;
  inTable: boolean;
  skip: boolean;
  starPending: boolean;
  inPict: boolean;
  ucSkip: number;
  leftIndentTwips?: number;
  firstLineTwips?: number;
}

function bytesOf(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

/** True when `input` begins with an RTF header (`{\rtf`). */
export function isRtfBytes(input: ArrayBuffer | Uint8Array): boolean {
  const bytes = bytesOf(input);
  const head = new TextDecoder("latin1").decode(bytes.subarray(0, Math.min(64, bytes.byteLength)));
  const trimmed = head.replace(/^\ufeff/, "").trimStart();
  return trimmed.startsWith("{\\rtf1") || trimmed.startsWith("{\\rtf");
}

function findMatchingBrace(source: string, openIndex: number): number {
  let depth = 0;
  for (let i = openIndex; i < source.length; i += 1) {
    const ch = source[i]!;
    if (ch === "\\") {
      i += 1;
      continue;
    }
    if (ch === "{") depth += 1;
    else if (ch === "}") {
      depth -= 1;
      if (depth === 0) return i;
    }
  }
  return source.length - 1;
}

function parseColorTable(source: string): Array<string | undefined> {
  const start = source.indexOf("{\\colortbl");
  if (start < 0) return [];
  const end = findMatchingBrace(source, start);
  const body = source.slice(start + 1, end);
  const colors: Array<string | undefined> = [undefined];
  for (const entry of body.split(";").slice(1)) {
    const r = /\\red(\d+)/.exec(entry)?.[1];
    const g = /\\green(\d+)/.exec(entry)?.[1];
    const b = /\\blue(\d+)/.exec(entry)?.[1];
    if (r === undefined || g === undefined || b === undefined) {
      colors.push(undefined);
      continue;
    }
    const ch = (v: string) =>
      Math.max(0, Math.min(255, Number.parseInt(v, 10))).toString(16).padStart(2, "0");
    colors.push(`#${ch(r)}${ch(g)}${ch(b)}`.toUpperCase());
  }
  return colors;
}

function decodeHexBytes(raw: string): Uint8Array {
  const hex = raw.replace(/[^0-9a-fA-F]/g, "");
  const len = Math.floor(hex.length / 2);
  const out = new Uint8Array(len);
  for (let i = 0; i < len; i += 1) {
    out[i] = Number.parseInt(hex.slice(i * 2, i * 2 + 2), 16);
  }
  return out;
}

function twipsToPx(twips: number): number {
  return Math.max(1, Math.round((twips / 20) * (96 / 72)));
}

function parsePictGroup(
  pictRaw: string,
  mediaAssets: StarterMediaAsset[],
): ImageRunNode | undefined {
  const isPng = /\\pngblip\b/i.test(pictRaw);
  const isJpeg = /\\jpegblip\b/i.test(pictRaw);
  if (!isPng && !isJpeg) return undefined;

  // Strip nested sub-groups such as {\*\picprop ...} and {\*\blipuid ...}.
  let cleaned = "";
  let pos = 1; // skip opening '{'
  while (pos < pictRaw.length) {
    const ch = pictRaw[pos]!;
    if (ch === "{") {
      const end = findMatchingBrace(pictRaw, pos);
      pos = end + 1;
      continue;
    }
    if (ch === "}") break;
    cleaned += ch;
    pos += 1;
  }

  const wGoalMatch = /\\picwgoal(\d+)/i.exec(cleaned);
  const hGoalMatch = /\\pichgoal(\d+)/i.exec(cleaned);
  const wScale = /\\picscalex(\d+)/i.exec(cleaned);
  const hScale = /\\picscaley(\d+)/i.exec(cleaned);

  // Locate start of hex payload: skip the blip control word and any trailing
  // sibling control words (such as `\bliptag123456`).
  const blipMatch = /\\(?:pngblip|jpegblip)\b((?:\s*\\[a-zA-Z]+-?\d*)*)\s*([0-9a-fA-F\r\n\s]+)/i.exec(cleaned);
  let hexText = blipMatch?.[2] ?? "";
  if (hexText.replace(/\s+/g, "").length < 32) {
    const fallback = cleaned.match(/([0-9a-fA-F\r\n\s]{32,})\s*$/);
    hexText = fallback?.[1] ?? "";
  }
  const data = decodeHexBytes(hexText);
  if (data.byteLength < 16) return undefined;

  const contentType = sniffImageContentType(data, isPng ? "image/png" : "image/jpeg");
  const ext = extensionForMimeType(contentType);
  const partName = `word/media/image${mediaAssets.length + 1}.${ext}`;
  mediaAssets.push({ partName, contentType, bytes: data });

  const dims = detectImageDimensions(data, contentType);
  let widthPx = wGoalMatch ? twipsToPx(Number.parseInt(wGoalMatch[1]!, 10)) : (dims.widthPx ?? 160);
  let heightPx = hGoalMatch ? twipsToPx(Number.parseInt(hGoalMatch[1]!, 10)) : (dims.heightPx ?? 96);
  if (wScale) widthPx = Math.max(1, Math.round(widthPx * (Number.parseInt(wScale[1]!, 10) / 100)));
  if (hScale) heightPx = Math.max(1, Math.round(heightPx * (Number.parseInt(hScale[1]!, 10) / 100)));

  return {
    type: "image",
    partName,
    contentType,
    data,
    src: bytesToDataUri(data, contentType),
    widthPx,
    heightPx,
  };
}

function parseFontTable(source: string, defaultCodePage: number): Map<number, string> {
  const map = new Map<number, string>();
  const start = source.indexOf("{\\fonttbl");
  if (start < 0) return map;
  const end = findMatchingBrace(source, start);
  const body = source.slice(start, end + 1);
  let pos = 1;
  while (pos < body.length) {
    const nextOpen = body.indexOf("{", pos);
    if (nextOpen < 0) break;
    const close = findMatchingBrace(body, nextOpen);
    const entry = body.slice(nextOpen + 1, close);
    const idMatch = /\\f(\d+)/.exec(entry);
    if (idMatch) {
      const id = Number.parseInt(idMatch[1]!, 10);
      const charsetMatch = /\\fcharset(\d+)/.exec(entry);
      const cp = charsetMatch?.[1] === "134" ? 936 : defaultCodePage;
      // Strip nested groups ({\*\panose ...}, {\*\falt ...}) and control words.
      let stripped = "";
      let p = 0;
      while (p < entry.length) {
        if (entry[p] === "{") {
          p = findMatchingBrace(entry, p) + 1;
          continue;
        }
        stripped += entry[p]!;
        p += 1;
      }
      const rawName = stripped
        .replace(/\\[a-zA-Z]+-?\d* ?/g, "")
        .replace(/;/g, "")
        .trim();
      if (rawName) {
        const bytes: number[] = [];
        for (let k = 0; k < rawName.length; k += 1) {
          if (rawName[k] === "\\" && rawName[k + 1] === "'") {
            const code = Number.parseInt(rawName.slice(k + 2, k + 4), 16);
            if (Number.isFinite(code)) bytes.push(code);
            k += 3;
          } else {
            bytes.push(rawName.charCodeAt(k));
          }
        }
        const decoded = decodeBytesWithCodePage(new Uint8Array(bytes), cp).trim();
        if (decoded) map.set(id, decoded);
      }
    }
    pos = close + 1;
  }
  return map;
}

/**
 * Parse an RTF 1.9.1 document (including `\ansicpg936` GBK, `\uN` Unicode,
 * `\trowd/\cellx/\intbl/\cell/\row` tables, and `\pict` PNG/JPEG images) into
 * a `DocModel` and an editable starter OOXML `.docx` package.
 */
export async function importRtfDocumentBuffer(
  input: ArrayBuffer | Uint8Array,
  _limits?: Readonly<DocxRuntimeLimits>,
  options?: { signal?: AbortSignal },
): Promise<ConvertedDocxImportResult> {
  if (options?.signal?.aborted) {
    throw new OfficeLoadError({
      code: "ABORTED",
      message: "RTF document import was aborted.",
      phase: "parse",
    });
  }
  const sourceBytes = bytesOf(input);
  const source = new TextDecoder("latin1").decode(sourceBytes);

  const ansicpgMatch = /\\ansicpg(\d+)/i.exec(source);
  const codePage = ansicpgMatch ? Number.parseInt(ansicpgMatch[1]!, 10) : 1252;
  const colorTable = parseColorTable(source);
  const fontTable = parseFontTable(source, codePage);
  const warnings: string[] = [];
  const mediaAssets: StarterMediaAsset[] = [];

  const nodes: DocNode[] = [];
  let currentRuns: ParagraphChildNode[] = [];
  let pendingHexBytes: number[] = [];
  let pendingStyleForBytes: TextStyle | undefined;
  let currentAlign: ParagraphAlignment | undefined;
  let currentHeading: HeadingLevel | undefined;
  let currentLeftIndent: number | undefined;
  let currentFirstLine: number | undefined;
  let paragraphOpened = false;

  // Table accumulator
  let activeTableRows: TableRowNode[] = [];
  let currentRowCells: TableCellNode[] = [];
  let currentCellParas: ParagraphNode[] = [];
  let currentCellXs: number[] = [];
  let lastRowCellXs: number[] = [];
  let inTableParagraph = false;

  const stack: RtfGroupState[] = [
    {
      style: {},
      inTable: false,
      skip: false,
      starPending: false,
      inPict: false,
      ucSkip: 1,
    },
  ];
  const current = (): RtfGroupState => stack[stack.length - 1]!;

  const appendText = (text: string, style?: TextStyle): void => {
    if (!text) return;
    paragraphOpened = true;
    const cleanedStyle = style && Object.keys(style).length > 0 ? { ...style } : undefined;
    const prev = currentRuns[currentRuns.length - 1];
    if (
      prev &&
      prev.type === "text" &&
      JSON.stringify(prev.style ?? null) === JSON.stringify(cleanedStyle ?? null)
    ) {
      prev.text += text;
      return;
    }
    currentRuns.push({
      type: "text",
      text,
      ...(cleanedStyle ? { style: cleanedStyle } : {}),
    });
  };

  const flushPendingHex = (): void => {
    if (pendingHexBytes.length === 0) return;
    const decoded = decodeBytesWithCodePage(new Uint8Array(pendingHexBytes), codePage);
    pendingHexBytes = [];
    appendText(decoded, pendingStyleForBytes);
    pendingStyleForBytes = undefined;
  };

  const makeParagraph = (): ParagraphNode => {
    const pStyle: ParagraphStyle = {};
    if (currentHeading) pStyle.headingLevel = currentHeading;
    if (currentAlign) pStyle.align = currentAlign;
    if (currentLeftIndent || currentFirstLine) {
      pStyle.indent = {
        ...(currentLeftIndent ? { leftTwips: currentLeftIndent } : {}),
        ...(currentFirstLine ? { firstLineTwips: currentFirstLine } : {}),
      };
    }
    const para: ParagraphNode = {
      type: "paragraph",
      children: currentRuns.length > 0 ? currentRuns : [{ type: "text", text: "" }],
      ...(Object.keys(pStyle).length > 0 ? { style: pStyle } : {}),
    };
    currentRuns = [];
    currentAlign = undefined;
    currentHeading = undefined;
    currentLeftIndent = undefined;
    currentFirstLine = undefined;
    paragraphOpened = false;
    return para;
  };

  const flushTable = (): void => {
    if (activeTableRows.length === 0) return;
    const maxCols = Math.max(1, ...activeTableRows.map((r) => r.cells.length));
    const colWidths: number[] = [];
    if (lastRowCellXs.length >= maxCols) {
      let prev = 0;
      for (let i = 0; i < maxCols; i += 1) {
        const x = lastRowCellXs[i]!;
        colWidths.push(Math.max(480, x - prev));
        prev = x;
      }
    } else {
      const w = Math.max(720, Math.floor(9026 / maxCols));
      for (let i = 0; i < maxCols; i += 1) colWidths.push(w);
    }
    nodes.push({
      type: "table",
      style: { columnWidthsTwips: colWidths },
      rows: activeTableRows,
    });
    activeTableRows = [];
    lastRowCellXs = [];
  };

  const flushParagraph = (): void => {
    flushPendingHex();
    const hasContent =
      currentRuns.some((r) => r.type !== "text" || r.text.length > 0) || paragraphOpened;
    if (!hasContent) return;
    const para = makeParagraph();
    if (inTableParagraph || current().inTable) {
      currentCellParas.push(para);
      return;
    }
    flushTable();
    const isWhitespaceOnly =
      para.children.every((c) => c.type === "text" && c.text.trim().length === 0);
    if (!isWhitespaceOnly) nodes.push(para);
  };

  const flushCell = (): void => {
    flushPendingHex();
    if (currentRuns.length > 0 || paragraphOpened) {
      currentCellParas.push(makeParagraph());
    }
    if (currentCellParas.length === 0) {
      currentCellParas.push({ type: "paragraph", children: [{ type: "text", text: "" }] });
    }
    currentRowCells.push({
      type: "table-cell",
      nodes: currentCellParas,
    });
    currentCellParas = [];
  };

  const flushRow = (): void => {
    flushPendingHex();
    if (currentRowCells.length === 0 && (currentRuns.length > 0 || currentCellParas.length > 0)) {
      flushCell();
    }
    if (currentRowCells.length > 0) {
      activeTableRows.push({ type: "table-row", cells: currentRowCells });
      if (currentCellXs.length > 0) lastRowCellXs = [...currentCellXs];
      currentRowCells = [];
    }
    currentCellParas = [];
    currentRuns = [];
    paragraphOpened = false;
    inTableParagraph = false;
  };

  let index = 0;
  let pendingHighSurrogate: number | undefined;

  while (index < source.length) {
    const ch = source[index]!;

    if (ch === "{") {
      flushPendingHex();
      const parent = current();
      stack.push({
        ...parent,
        style: { ...parent.style },
        starPending: false,
      });
      index += 1;
      continue;
    }

    if (ch === "}") {
      flushPendingHex();
      if (stack.length > 1) stack.pop();
      index += 1;
      continue;
    }

    if (ch !== "\\") {
      if (ch !== "\r" && ch !== "\n") {
        if (!current().skip) {
          flushPendingHex();
          appendText(ch, current().style);
        }
      }
      index += 1;
      continue;
    }

    const next = source[index + 1];
    if (next === undefined) break;

    if (!/[a-zA-Z]/.test(next)) {
      index += 2;
      const state = current();
      if (next === "'") {
        const hex = source.slice(index, index + 2);
        index += 2;
        if (!state.skip) {
          const byte = Number.parseInt(hex, 16);
          if (Number.isFinite(byte)) {
            if (pendingHexBytes.length === 0) pendingStyleForBytes = { ...state.style };
            pendingHexBytes.push(byte);
          }
        }
        continue;
      }
      flushPendingHex();
      switch (next) {
        case "*":
          state.starPending = true;
          break;
        case "\\":
        case "{":
        case "}":
          if (!state.skip) appendText(next, state.style);
          break;
        case "~":
          if (!state.skip) appendText("\u00a0", state.style);
          break;
        default:
          break;
      }
      continue;
    }

    // Control word: letters + optional signed integer + optional single space delimiter.
    let wordEnd = index + 1;
    while (wordEnd < source.length && /[a-zA-Z]/.test(source[wordEnd]!)) wordEnd += 1;
    const word = source.slice(index + 1, wordEnd).toLowerCase();
    let paramEnd = wordEnd;
    if (source[paramEnd] === "-" || /\d/.test(source[paramEnd] ?? "")) {
      paramEnd += 1;
      while (paramEnd < source.length && /\d/.test(source[paramEnd]!)) paramEnd += 1;
    }
    const paramText = source.slice(wordEnd, paramEnd);
    const param = paramText ? Number.parseInt(paramText, 10) : undefined;
    index = source[paramEnd] === " " ? paramEnd + 1 : paramEnd;

    const state = current();

    // Handle star-destination prefixes (`{\*\shppict ...}`, etc.).
    if (state.starPending) {
      state.starPending = false;
      if (word === "shppict") {
        // Enter shppict so its nested \pict image is decoded!
        continue;
      }
      state.skip = true;
      continue;
    }

    if (word === "pict" && !state.skip) {
      flushPendingHex();
      // Find opening '{' of this exact `\pict` group (not an outer `{\*\shppict` group).
      const groupStart = source.lastIndexOf("{", Math.max(0, index - word.length - 1));
      if (groupStart >= 0) {
        const groupEnd = findMatchingBrace(source, groupStart);
        const pictRaw = source.slice(groupStart, groupEnd + 1);
        const imageNode = parsePictGroup(pictRaw, mediaAssets);
        if (imageNode) {
          paragraphOpened = true;
          currentRuns.push(imageNode);
        }
        // Jump past the closing '}' of the `\pict` group and pop its state.
        if (stack.length > 1) stack.pop();
        index = groupEnd + 1;
        continue;
      }
    }

    if (RTF_SKIP_DESTINATIONS.has(word)) {
      state.skip = true;
      continue;
    }

    if (state.skip) continue;

    switch (word) {
      case "uc":
        if (param !== undefined && param >= 0) state.ucSkip = param;
        break;
      case "u": {
        flushPendingHex();
        if (param !== undefined) {
          const code = param < 0 ? param + 65536 : param;
          if (code >= 0xd800 && code <= 0xdbff) {
            pendingHighSurrogate = code;
          } else if (code >= 0xdc00 && code <= 0xdfff && pendingHighSurrogate !== undefined) {
            appendText(String.fromCharCode(pendingHighSurrogate, code), state.style);
            pendingHighSurrogate = undefined;
          } else {
            pendingHighSurrogate = undefined;
            appendText(String.fromCharCode(code), state.style);
          }
          // Skip `ucSkip` ANSI fallback representations after `\uN`.
          let toSkip = state.ucSkip;
          while (toSkip > 0 && index < source.length) {
            if (source[index] === "\\" && source[index + 1] === "'") {
              index += 4;
            } else if (source[index] === "{" || source[index] === "}") {
              break;
            } else {
              index += 1;
            }
            toSkip -= 1;
          }
        }
        break;
      }
      case "par":
        flushParagraph();
        break;
      case "pard":
        flushPendingHex();
        state.align = undefined;
        state.inTable = false;
        state.headingLevel = undefined;
        inTableParagraph = false;
        currentAlign = undefined;
        currentHeading = undefined;
        currentLeftIndent = undefined;
        currentFirstLine = undefined;
        break;
      case "line":
        flushPendingHex();
        appendText("\n", state.style);
        break;
      case "tab":
        flushPendingHex();
        appendText("\t", state.style);
        break;
      case "trowd":
        flushPendingHex();
        currentCellXs = [];
        break;
      case "cellx":
        if (param !== undefined && param > 0) currentCellXs.push(param);
        break;
      case "intbl":
        state.inTable = true;
        inTableParagraph = true;
        break;
      case "cell":
        flushCell();
        break;
      case "row":
        flushRow();
        break;
      case "b":
        flushPendingHex();
        state.style.bold = param !== 0;
        break;
      case "i":
        flushPendingHex();
        state.style.italic = param !== 0;
        break;
      case "ul":
        flushPendingHex();
        state.style.underline = param !== 0;
        break;
      case "ulnone":
        flushPendingHex();
        state.style.underline = false;
        break;
      case "strike":
      case "striked":
        flushPendingHex();
        state.style.strike = param !== 0;
        break;
      case "fs":
        flushPendingHex();
        if (param !== undefined && param > 0) {
          state.style.fontSizePt = Math.max(1, Math.min(400, param / 2));
        }
        break;
      case "cf":
        flushPendingHex();
        state.style.color = param !== undefined ? colorTable[param] : undefined;
        break;
      case "highlight":
        flushPendingHex();
        state.style.highlight = param !== undefined ? colorTable[param] : undefined;
        break;
      case "f":
        flushPendingHex();
        if (param !== undefined && fontTable.has(param)) {
          state.style.fontFamily = fontTable.get(param);
        }
        break;
      case "plain":
        flushPendingHex();
        state.style = {};
        break;
      case "qc":
        state.align = "center";
        currentAlign = "center";
        break;
      case "qr":
        state.align = "right";
        currentAlign = "right";
        break;
      case "qj":
        state.align = "justify";
        currentAlign = "justify";
        break;
      case "ql":
        state.align = "left";
        currentAlign = "left";
        break;
      case "li":
        if (param !== undefined) currentLeftIndent = param;
        break;
      case "fi":
        if (param !== undefined) currentFirstLine = param;
        break;
      case "s":
        if (param !== undefined && param >= 1 && param <= 6) {
          currentHeading = param as HeadingLevel;
        }
        break;
      case "outlinelevel":
        if (param !== undefined && param >= 0 && param <= 5) {
          currentHeading = (param + 1) as HeadingLevel;
        }
        break;
      default:
        break;
    }
  }

  flushPendingHex();
  flushParagraph();
  flushTable();

  if (nodes.length === 0) {
    nodes.push({ type: "paragraph", children: [{ type: "text", text: "" }] });
  }

  const rawModel: DocModel = {
    nodes,
    metadata: {
      sourceParts: 0,
      sourcePartNames: { document: "word/document.xml", origin: "document.rtf" },
      sourceFormat: "rtf",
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
    sourceFormat: "rtf",
    defaultExportFormat: "docx",
    isConvertedFromLegacy: true,
    warnings,
  };
}

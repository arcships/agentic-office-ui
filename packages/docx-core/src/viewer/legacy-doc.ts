// legacy-doc.ts — Clean-room MS-DOC (`.doc`, `.dot`, `.wps`, `.wpt`) binary parser.
//
// Reads OLE2 compound binary containers via `@arcships/office-runtime`'s `openCfb`:
// - FIB (`WordDocument` header): `wIdent`, `fWhichTblStm`, `ccpText`, `ccpFtn`,
//   `ccpHdd`, `fcClx`, `lcbClx`, `fcPlcfHdd`, `lcbPlcfHdd`, `fcPlcfBtePapx`,
//   `lcbPlcfBtePapx`, `fcPlcfBteChpx`, `lcbPlcfBteChpx`.
// - `0Table`/`1Table` `Clx` PieceTable (8-bit compressed CP936/CP1252 & UTF-16LE).
// - `PlcfBtePapx`/`PlcfBteChpx` FKP SPRMs (alignment, heading style, bold,
//   italic, font size, color).
// - `PlcfHdd` header/footer stories.
// - Table cell/row topology (`\x07` cell mark, `\x07\x07` row mark).
// - `Data` stream embedded PNG/JPEG pictures mapped to `\x01` inline markers.
// - Graceful WPS97 plain-text fallback when `Clx` is missing.
//
// Always emits a clean `DocModel` + editable starter `OoxmlPackage`.

import { isCfbBytes, OfficeLoadError, openCfb } from "@arcships/office-runtime";
import type {
  DocModel,
  DocNode,
  FooterSection,
  HeaderSection,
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
  extractEmbeddedImagesFromBytes,
  type ConvertedDocxImportResult,
  type StarterMediaAsset,
} from "./starter-ooxml";

const DEFAULT_MAX_CFB_STREAM_BYTES = 64 * 1024 * 1024;
const WORD_ICO_COLORS: Readonly<Record<number, string>> = Object.freeze({
  1: "#000000",
  2: "#0000FF",
  3: "#00FFFF",
  4: "#00FF00",
  5: "#FF00FF",
  6: "#FF0000",
  7: "#FFFF00",
  8: "#FFFFFF",
  9: "#000080",
  10: "#008080",
  11: "#008000",
  12: "#800080",
  13: "#800000",
  14: "#808000",
  15: "#808080",
  16: "#C0C0C0",
});

interface TextPiece {
  cpStart: number;
  cpEnd: number;
  fcStart: number;
  compressed: boolean;
  text: string;
}

interface CharPropRun {
  fcStart: number;
  fcEnd: number;
  style: TextStyle;
}

interface ParaPropRun {
  fcStart: number;
  fcEnd: number;
  istd: number;
  align?: ParagraphAlignment;
  indentLeftTwips?: number;
  firstLineTwips?: number;
}

function bytesOf(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

/** True when `bytes` is an OLE2 CFB container carrying a `WordDocument` stream. */
export function isLegacyDocBytes(input: ArrayBuffer | Uint8Array): boolean {
  const bytes = bytesOf(input);
  if (!isCfbBytes(bytes) || bytes.byteLength < 512) return false;
  try {
    const cfb = openCfb(bytes);
    if (cfb.hasStream("EncryptionInfo") || cfb.hasStream("EncryptedPackage")) return false;
    return cfb.hasStream("WordDocument");
  } catch {
    return false;
  }
}

function parsePieceTable(
  wordDoc: Uint8Array,
  tableStream: Uint8Array,
  fcClx: number,
  lcbClx: number,
  codePage: number,
): TextPiece[] {
  if (lcbClx <= 0 || fcClx + lcbClx > tableStream.byteLength) return [];
  const clx = tableStream.subarray(fcClx, fcClx + lcbClx);
  const clxView = new DataView(clx.buffer, clx.byteOffset, clx.byteLength);
  let pos = 0;

  // Skip optional Prc entries (clxt === 0x01).
  while (pos < clx.byteLength && clx[pos] === 0x01) {
    if (pos + 3 > clx.byteLength) return [];
    const cbGrpprl = clxView.getUint16(pos + 1, true);
    pos += 3 + cbGrpprl;
  }

  // Expect Pcdt (clxt === 0x02).
  if (pos + 5 > clx.byteLength || clx[pos] !== 0x02) return [];
  const lcb = clxView.getUint32(pos + 1, true);
  if (pos + 5 + lcb > clx.byteLength || lcb < 12) return [];

  const plc = clx.subarray(pos + 5, pos + 5 + lcb);
  const plcView = new DataView(plc.buffer, plc.byteOffset, plc.byteLength);
  const pieceCount = Math.floor((lcb - 4) / 12);
  if (pieceCount <= 0) return [];

  const pieces: TextPiece[] = [];
  for (let i = 0; i < pieceCount; i += 1) {
    const cpStart = plcView.getUint32(i * 4, true);
    const cpEnd = plcView.getUint32((i + 1) * 4, true);
    if (cpEnd < cpStart) continue;
    const charLen = cpEnd - cpStart;
    const pcdOffset = (pieceCount + 1) * 4 + i * 8;
    const fcRaw = plcView.getUint32(pcdOffset + 2, true);
    const compressed = (fcRaw & 0x40000000) !== 0;
    const fcBase = fcRaw & 0x3fffffff;

    let text = "";
    let fcStart = fcBase;
    if (compressed) {
      fcStart = Math.floor(fcBase / 2);
      const byteLen = Math.min(charLen, Math.max(0, wordDoc.byteLength - fcStart));
      const slice = wordDoc.subarray(fcStart, fcStart + byteLen);
      const hasHighBytes = slice.some((b) => b >= 0x80);
      const effectiveCp = hasHighBytes && codePage === 936 ? 936 : 1252;
      text = decodeBytesWithCodePage(slice, effectiveCp);
    } else {
      const byteLen = Math.min(charLen * 2, Math.max(0, wordDoc.byteLength - fcStart));
      const slice = wordDoc.subarray(fcStart, fcStart + byteLen);
      text = decodeBytesWithCodePage(slice, "utf-16le");
    }

    pieces.push({ cpStart, cpEnd, fcStart, compressed, text });
  }
  return pieces;
}

function sprmOperandSize(sprm: number, data: Uint8Array, offset: number): number {
  const spra = (sprm >> 13) & 0x07;
  switch (spra) {
    case 0:
    case 1:
      return 1;
    case 2:
    case 4:
    case 5:
      return 2;
    case 3:
      return 4;
    case 6: {
      if (offset >= data.byteLength) return 0;
      const len = data[offset]!;
      return 1 + len;
    }
    case 7:
      return 3;
    default:
      return 0;
  }
}

function parseChpxSprms(grpprl: Uint8Array): TextStyle {
  const style: TextStyle = {};
  const view = new DataView(grpprl.buffer, grpprl.byteOffset, grpprl.byteLength);
  let pos = 0;
  while (pos + 2 <= grpprl.byteLength) {
    const sprm = view.getUint16(pos, true);
    pos += 2;
    const opSize = sprmOperandSize(sprm, grpprl, pos);
    if (pos + opSize > grpprl.byteLength) break;
    switch (sprm) {
      case 0x0835: // sprmCFBold
        if (opSize >= 1) style.bold = (grpprl[pos]! & 0x01) !== 0;
        break;
      case 0x0836: // sprmCFItalic
        if (opSize >= 1) style.italic = (grpprl[pos]! & 0x01) !== 0;
        break;
      case 0x2a3e: // sprmCKul
        if (opSize >= 1) style.underline = grpprl[pos]! > 0;
        break;
      case 0x0837: // sprmCFStrike
        if (opSize >= 1) style.strike = (grpprl[pos]! & 0x01) !== 0;
        break;
      case 0x4a43: // sprmCHps (half-points)
        if (opSize >= 2) {
          const halfPts = view.getUint16(pos, true);
          if (halfPts > 0 && halfPts <= 1600) style.fontSizePt = halfPts / 2;
        }
        break;
      case 0x2a42: // sprmCIco
        if (opSize >= 1) {
          const color = WORD_ICO_COLORS[grpprl[pos]!];
          if (color) style.color = color;
        }
        break;
      case 0x6870: // sprmCCv (COLORREF RGB)
        if (opSize >= 4) {
          const r = grpprl[pos]!.toString(16).padStart(2, "0");
          const g = grpprl[pos + 1]!.toString(16).padStart(2, "0");
          const b = grpprl[pos + 2]!.toString(16).padStart(2, "0");
          style.color = `#${r}${g}${b}`.toUpperCase();
        }
        break;
      default:
        break;
    }
    pos += opSize;
  }
  return style;
}

function mapPapJc(jc: number): ParagraphAlignment | undefined {
  switch (jc) {
    case 0:
      return "left";
    case 1:
      return "center";
    case 2:
      return "right";
    case 3:
      return "justify";
    case 4:
      return "distribute";
    default:
      return undefined;
  }
}

function parsePapxSprms(
  istd: number,
  grpprl: Uint8Array,
): Omit<ParaPropRun, "fcStart" | "fcEnd"> {
  const result: Omit<ParaPropRun, "fcStart" | "fcEnd"> = { istd };
  const view = new DataView(grpprl.buffer, grpprl.byteOffset, grpprl.byteLength);
  let pos = 0;
  while (pos + 2 <= grpprl.byteLength) {
    const sprm = view.getUint16(pos, true);
    pos += 2;
    const opSize = sprmOperandSize(sprm, grpprl, pos);
    if (pos + opSize > grpprl.byteLength) break;
    switch (sprm) {
      case 0x2403: // sprmPJc8
      case 0x2461: // sprmPJc
        if (opSize >= 1) result.align = mapPapJc(grpprl[pos]!);
        break;
      case 0x845e: // sprmPDxaLeft
        if (opSize >= 2) result.indentLeftTwips = view.getInt16(pos, true);
        break;
      case 0x8460: // sprmPDxaLeft1
        if (opSize >= 2) result.firstLineTwips = view.getInt16(pos, true);
        break;
      default:
        break;
    }
    pos += opSize;
  }
  return result;
}

function parseChpxRuns(
  wordDoc: Uint8Array,
  tableStream: Uint8Array,
  fcPlcfBteChpx: number,
  lcbPlcfBteChpx: number,
): CharPropRun[] {
  if (lcbPlcfBteChpx < 8 || fcPlcfBteChpx + lcbPlcfBteChpx > tableStream.byteLength) {
    return [];
  }
  const plc = tableStream.subarray(fcPlcfBteChpx, fcPlcfBteChpx + lcbPlcfBteChpx);
  const view = new DataView(plc.buffer, plc.byteOffset, plc.byteLength);
  const count = Math.floor((lcbPlcfBteChpx - 4) / 8);
  const runs: CharPropRun[] = [];

  for (let i = 0; i < count; i += 1) {
    const pnFkp = view.getUint32((count + 1) * 4 + i * 4, true) & 0x3fffff;
    const fkpOff = pnFkp * 512;
    if (fkpOff + 512 > wordDoc.byteLength) continue;
    const crun = wordDoc[fkpOff + 511]!;
    if (crun === 0 || crun * 5 + 4 > 511) continue;
    const fkpView = new DataView(wordDoc.buffer, wordDoc.byteOffset + fkpOff, 512);
    for (let j = 0; j < crun; j += 1) {
      const fcStart = fkpView.getUint32(j * 4, true);
      const fcEnd = fkpView.getUint32((j + 1) * 4, true);
      const bOffset = wordDoc[fkpOff + (crun + 1) * 4 + j]!;
      if (bOffset === 0) continue;
      const chpxOff = fkpOff + bOffset * 2;
      if (chpxOff >= fkpOff + 511) continue;
      const cb = wordDoc[chpxOff]!;
      const grpprl = wordDoc.subarray(chpxOff + 1, Math.min(fkpOff + 511, chpxOff + 1 + cb));
      const style = parseChpxSprms(grpprl);
      if (Object.keys(style).length > 0) {
        runs.push({ fcStart, fcEnd, style });
      }
    }
  }
  return runs;
}

function parsePapxRuns(
  wordDoc: Uint8Array,
  tableStream: Uint8Array,
  fcPlcfBtePapx: number,
  lcbPlcfBtePapx: number,
): ParaPropRun[] {
  if (lcbPlcfBtePapx < 8 || fcPlcfBtePapx + lcbPlcfBtePapx > tableStream.byteLength) {
    return [];
  }
  const plc = tableStream.subarray(fcPlcfBtePapx, fcPlcfBtePapx + lcbPlcfBtePapx);
  const view = new DataView(plc.buffer, plc.byteOffset, plc.byteLength);
  const count = Math.floor((lcbPlcfBtePapx - 4) / 8);
  const runs: ParaPropRun[] = [];

  for (let i = 0; i < count; i += 1) {
    const pnFkp = view.getUint32((count + 1) * 4 + i * 4, true) & 0x3fffff;
    const fkpOff = pnFkp * 512;
    if (fkpOff + 512 > wordDoc.byteLength) continue;
    const crun = wordDoc[fkpOff + 511]!;
    if (crun === 0 || crun * 17 + 4 > 511) continue;
    const fkpView = new DataView(wordDoc.buffer, wordDoc.byteOffset + fkpOff, 512);
    for (let j = 0; j < crun; j += 1) {
      const fcStart = fkpView.getUint32(j * 4, true);
      const fcEnd = fkpView.getUint32((j + 1) * 4, true);
      const bxOff = fkpOff + (crun + 1) * 4 + j * 13;
      const bOffset = wordDoc[bxOff]!;
      if (bOffset === 0) continue;
      const papxOff = fkpOff + bOffset * 2;
      if (papxOff + 2 >= fkpOff + 511) continue;
      let cb = wordDoc[papxOff]!;
      let grpprlStart = papxOff + 1;
      let grpprlLen = 0;
      if (cb === 0) {
        cb = wordDoc[papxOff + 1]!;
        grpprlStart = papxOff + 2;
        grpprlLen = Math.max(0, cb * 2);
      } else {
        grpprlLen = Math.max(0, cb * 2 - 1);
      }
      if (grpprlStart + 2 > fkpOff + 511) continue;
      const istd = new DataView(wordDoc.buffer, wordDoc.byteOffset + grpprlStart, 2).getUint16(0, true);
      const sprmBytes = wordDoc.subarray(
        grpprlStart + 2,
        Math.min(fkpOff + 511, grpprlStart + grpprlLen),
      );
      runs.push({
        fcStart,
        fcEnd,
        ...parsePapxSprms(istd, sprmBytes),
      });
    }
  }
  return runs;
}

function cpToFc(pieces: readonly TextPiece[], cp: number): number | undefined {
  for (const piece of pieces) {
    if (cp >= piece.cpStart && cp < piece.cpEnd) {
      const delta = cp - piece.cpStart;
      return piece.fcStart + (piece.compressed ? delta : delta * 2);
    }
  }
  return undefined;
}

function styleAtCp(
  pieces: readonly TextPiece[],
  chpxRuns: readonly CharPropRun[],
  cp: number,
): TextStyle | undefined {
  const fc = cpToFc(pieces, cp);
  if (fc === undefined) return undefined;
  let merged: TextStyle | undefined;
  for (const run of chpxRuns) {
    if (fc >= run.fcStart && fc < run.fcEnd) {
      merged = { ...(merged ?? {}), ...run.style };
    }
  }
  return merged;
}

function paragraphStyleAtCp(
  pieces: readonly TextPiece[],
  papxRuns: readonly ParaPropRun[],
  cp: number,
): ParagraphStyle | undefined {
  const fc = cpToFc(pieces, cp);
  if (fc === undefined) return undefined;
  const match = papxRuns.find((run) => fc >= run.fcStart && fc < run.fcEnd);
  if (!match) return undefined;
  const style: ParagraphStyle = {};
  if (match.istd >= 1 && match.istd <= 6) {
    style.headingLevel = match.istd as HeadingLevel;
  } else if (match.istd >= 7 && match.istd <= 9) {
    style.headingLevel = 6;
  }
  if (match.align) style.align = match.align;
  if (match.indentLeftTwips || match.firstLineTwips) {
    style.indent = {
      ...(match.indentLeftTwips ? { leftTwips: match.indentLeftTwips } : {}),
      ...(match.firstLineTwips ? { firstLineTwips: match.firstLineTwips } : {}),
    };
  }
  return Object.keys(style).length > 0 ? style : undefined;
}

function sanitizeControlChars(text: string): string {
  return text.replace(/[\u0000\u0002-\u0006\u0008\u000e-\u001e]/g, "");
}

function extractStoriesFromPlcfHdd(
  fullText: string,
  ccpText: number,
  ccpFtn: number,
  ccpHdd: number,
  tableStream: Uint8Array,
  fcPlcfHdd: number,
  lcbPlcfHdd: number,
): { headerTexts: string[]; footerTexts: string[] } {
  const headerTexts: string[] = [];
  const footerTexts: string[] = [];
  if (ccpHdd <= 0 || lcbPlcfHdd < 8 || fcPlcfHdd + lcbPlcfHdd > tableStream.byteLength) {
    return { headerTexts, footerTexts };
  }
  const base = ccpText + ccpFtn;
  const view = new DataView(tableStream.buffer, tableStream.byteOffset + fcPlcfHdd, lcbPlcfHdd);
  const cpCount = Math.floor(lcbPlcfHdd / 4);
  const cps: number[] = [];
  for (let i = 0; i < cpCount; i += 1) {
    cps.push(view.getUint32(i * 4, true));
  }
  const cleanStory = (idx: number): string => {
    if (idx + 1 >= cps.length) return "";
    const start = base + cps[idx]!;
    const end = Math.min(fullText.length, base + cps[idx + 1]!);
    if (end <= start) return "";
    return sanitizeControlChars(fullText.slice(start, end))
      .replace(/[\r\n\x07\x0c]+/g, " ")
      .trim();
  };

  // Standard MS-DOC PlcfHdd story indexes:
  // 0..5 = footnote/endnote separators; 6 = even hdr, 7 = odd/default hdr,
  // 8 = even ftr, 9 = odd/default ftr, 10 = first hdr, 11 = first ftr.
  const hDefault = cleanStory(7) || cleanStory(10) || cleanStory(6);
  const fDefault = cleanStory(9) || cleanStory(11) || cleanStory(8);
  if (hDefault) headerTexts.push(hDefault);
  if (fDefault) footerTexts.push(fDefault);
  return { headerTexts, footerTexts };
}

function buildTextRunsWithStyles(
  rawText: string,
  cpStart: number,
  pieces: readonly TextPiece[],
  chpxRuns: readonly CharPropRun[],
  mediaAssets: readonly StarterMediaAsset[],
  imageCursor: { value: number },
): ParagraphChildNode[] {
  const children: ParagraphChildNode[] = [];
  let currentText = "";
  let currentStyle: TextStyle | undefined;
  let currentStyleKey = "";

  const flushText = (): void => {
    if (currentText.length === 0) return;
    children.push({
      type: "text",
      text: currentText,
      ...(currentStyle && Object.keys(currentStyle).length > 0 ? { style: currentStyle } : {}),
    });
    currentText = "";
  };

  for (let i = 0; i < rawText.length; i += 1) {
    const ch = rawText[i]!;
    if (ch === "\x01") {
      flushText();
      const asset = mediaAssets[imageCursor.value];
      if (asset) {
        imageCursor.value += 1;
        const dims = detectImageDimensions(asset.bytes, asset.contentType);
        const imageNode: ImageRunNode = {
          type: "image",
          partName: asset.partName,
          contentType: asset.contentType,
          data: asset.bytes,
          src: bytesToDataUri(asset.bytes, asset.contentType),
          widthPx: dims.widthPx ?? 160,
          heightPx: dims.heightPx ?? 96,
        };
        children.push(imageNode);
      }
      continue;
    }
    const cleaned = sanitizeControlChars(ch).replace(/\x0b/g, "\n");
    if (!cleaned) continue;
    const style = chpxRuns.length > 0 ? styleAtCp(pieces, chpxRuns, cpStart + i) : undefined;
    const styleKey = style ? JSON.stringify(style) : "";
    if (styleKey !== currentStyleKey) {
      flushText();
      currentStyle = style;
      currentStyleKey = styleKey;
    }
    currentText += cleaned;
  }
  flushText();
  return children.length > 0 ? children : [{ type: "text", text: "" }];
}

function buildBodyNodes(
  bodyText: string,
  pieces: readonly TextPiece[],
  papxRuns: readonly ParaPropRun[],
  chpxRuns: readonly CharPropRun[],
  mediaAssets: readonly StarterMediaAsset[],
): DocNode[] {
  const nodes: DocNode[] = [];
  const imageCursor = { value: 0 };

  let tableRows: TableRowNode[] = [];
  let currentCells: TableCellNode[] = [];
  let currentCellParas: ParagraphNode[] = [];
  let cellTextStart = 0;

  const flushTable = (): void => {
    if (tableRows.length === 0) return;
    const maxCols = Math.max(1, ...tableRows.map((row) => row.cells.length));
    const colWidth = Math.max(960, Math.floor(9026 / maxCols));
    const table: TableNode = {
      type: "table",
      style: {
        columnWidthsTwips: Array.from({ length: maxCols }, () => colWidth),
      },
      rows: tableRows,
    };
    nodes.push(table);
    tableRows = [];
  };

  let cursor = 0;
  let lineStart = 0;
  while (cursor <= bodyText.length) {
    const ch = cursor < bodyText.length ? bodyText[cursor] : "\r";
    if (ch === "\x07") {
      // Cell terminator (\x07). Two consecutive \x07 marks end the table row.
      const cellRaw = bodyText.slice(cellTextStart, cursor);
      const cellParaSegments = cellRaw.split(/\r/);
      for (const seg of cellParaSegments) {
        const children = buildTextRunsWithStyles(seg, cellTextStart, pieces, chpxRuns, mediaAssets, imageCursor);
        currentCellParas.push({ type: "paragraph", children });
      }
      if (currentCellParas.length === 0) {
        currentCellParas.push({ type: "paragraph", children: [{ type: "text", text: "" }] });
      }
      if (cursor > cellTextStart || currentCells.length === 0) {
        currentCells.push({ type: "table-cell", nodes: currentCellParas });
      }
      currentCellParas = [];

      if (cursor + 1 < bodyText.length && bodyText[cursor + 1] === "\x07") {
        // End of row: if the row trailing cell was empty because of \x07\x07, push row now.
        if (currentCells.length > 0) {
          tableRows.push({ type: "table-row", cells: currentCells });
        }
        currentCells = [];
        cursor += 2;
        cellTextStart = cursor;
        lineStart = cursor;
        continue;
      }

      cursor += 1;
      cellTextStart = cursor;
      lineStart = cursor;
      continue;
    }

    if (ch === "\r" || ch === "\x0c") {
      // Look ahead: if this paragraph terminates inside a table (contains \x07 before next \r),
      // let the \x07 branch handle it.
      const nextBell = bodyText.indexOf("\x07", cursor + 1);
      const nextCr = bodyText.indexOf("\r", cursor + 1);
      const isInsideTableCell =
        currentCells.length > 0 && nextBell >= 0 && (nextCr < 0 || nextBell < nextCr);
      if (isInsideTableCell) {
        cursor += 1;
        continue;
      }

      if (currentCells.length > 0) {
        tableRows.push({ type: "table-row", cells: currentCells });
        currentCells = [];
      }
      flushTable();

      const rawLine = bodyText.slice(lineStart, cursor);
      const hasImageMarker = rawLine.includes("\x01");
      const cleanedCheck = sanitizeControlChars(rawLine).replace(/\x01/g, "").trim();
      if (cleanedCheck.length > 0 || hasImageMarker) {
        const children = buildTextRunsWithStyles(rawLine, lineStart, pieces, chpxRuns, mediaAssets, imageCursor);
        const pStyle = papxRuns.length > 0 ? paragraphStyleAtCp(pieces, papxRuns, lineStart) : undefined;
        nodes.push({
          type: "paragraph",
          children,
          ...(pStyle ? { style: pStyle } : {}),
        });
      }

      cursor += 1;
      lineStart = cursor;
      cellTextStart = cursor;
      continue;
    }

    cursor += 1;
  }

  if (currentCells.length > 0) {
    tableRows.push({ type: "table-row", cells: currentCells });
  }
  flushTable();

  // If the Data stream carried pictures without inline `\x01` markers, append them so none are lost.
  while (imageCursor.value < mediaAssets.length) {
    const asset = mediaAssets[imageCursor.value++]!;
    const dims = detectImageDimensions(asset.bytes, asset.contentType);
    nodes.push({
      type: "paragraph",
      children: [
        {
          type: "image",
          partName: asset.partName,
          contentType: asset.contentType,
          data: asset.bytes,
          src: bytesToDataUri(asset.bytes, asset.contentType),
          widthPx: dims.widthPx ?? 160,
          heightPx: dims.heightPx ?? 96,
        },
      ],
    });
  }

  return nodes.length > 0 ? nodes : [{ type: "paragraph", children: [{ type: "text", text: "" }] }];
}

function fallbackExtractReadableText(wordDoc: Uint8Array): string {
  const decoded = decodeBytesWithCodePage(wordDoc, "utf-16le");
  const segments = decoded.match(/[\u4e00-\u9fff\u3000-\u303f\uff00-\uffefA-Za-z0-9.,;:!?'"()\-—/·\s〔〕]{4,}/g) ?? [];
  const filtered = segments
    .map((s) => s.trim())
    .filter((s) => s.length >= 4 && !/^[A-Za-z0-9\s]+$/.test(s));
  return filtered.join("\r");
}

function detectCodePageFromWordDoc(wordDoc: Uint8Array, view: DataView): number {
  if (wordDoc.byteLength >= 8) {
    const lid = view.getUint16(6, true);
    // 0x0804 = zh-CN, 0x0404 = zh-TW, 0x0411 = ja-JP, 0x0412 = ko-KR
    if (lid === 0x0804 || lid === 0x1004) return 936;
  }
  return 936;
}

/**
 * Parse a legacy MS-DOC / WPS binary container (`.doc`, `.dot`, `.wps`, `.wpt`)
 * into a clean `DocModel` and an editable starter OOXML `.docx` package.
 */
export async function importLegacyDocBuffer(
  input: ArrayBuffer | Uint8Array,
  limits?: Readonly<DocxRuntimeLimits>,
  options?: { sourceFormat?: string; signal?: AbortSignal },
): Promise<ConvertedDocxImportResult> {
  if (options?.signal?.aborted) {
    throw new OfficeLoadError({
      code: "ABORTED",
      message: "Legacy document import was aborted.",
      phase: "parse",
    });
  }
  const bytes = bytesOf(input);
  const maxStreamBytes = limits?.maxSingleEntryBytes ?? DEFAULT_MAX_CFB_STREAM_BYTES;
  const cfb = openCfb(bytes, { maxUncompressedBytes: maxStreamBytes });

  if (cfb.hasStream("EncryptionInfo") || cfb.hasStream("EncryptedPackage")) {
    throw new OfficeLoadError({
      code: "PASSWORD_REQUIRED",
      message: "Encrypted legacy Word/WPS documents require a password.",
      phase: "parse",
    });
  }
  if (!cfb.hasStream("WordDocument")) {
    throw new OfficeLoadError({
      code: "INVALID_SOURCE",
      message: "OLE2 container does not contain a WordDocument stream.",
      phase: "parse",
    });
  }

  const warnings: string[] = [];
  const wordDoc = cfb.readStream("WordDocument", maxStreamBytes);
  if (wordDoc.byteLength < 0x01b0) {
    throw new OfficeLoadError({
      code: "CORRUPT_CFB",
      message: "WordDocument FIB header is truncated.",
      phase: "parse",
    });
  }

  const fibView = new DataView(wordDoc.buffer, wordDoc.byteOffset, wordDoc.byteLength);
  const wIdent = fibView.getUint16(0, true);
  if (wIdent !== 0xa5ec && wIdent !== 0xa5dc && wIdent !== 0xa697 && wIdent !== 0xa699) {
    warnings.push(`Unexpected MS-DOC wIdent 0x${wIdent.toString(16)}; attempting recovery.`);
  }
  const flags = fibView.getUint16(10, true);
  const fEncrypted = (flags & 0x0100) !== 0;
  if (fEncrypted) {
    throw new OfficeLoadError({
      code: "PASSWORD_REQUIRED",
      message: "Password-protected MS-DOC file is encrypted.",
      phase: "parse",
    });
  }
  const tblStreamName = (flags & 0x0200) !== 0 ? "1Table" : "0Table";
  const tableStream = cfb.hasStream(tblStreamName)
    ? cfb.readStream(tblStreamName, maxStreamBytes)
    : cfb.hasStream("0Table")
      ? cfb.readStream("0Table", maxStreamBytes)
      : cfb.hasStream("1Table")
        ? cfb.readStream("1Table", maxStreamBytes)
        : new Uint8Array(0);

  const ccpText = Math.max(0, fibView.getInt32(0x004c, true));
  const ccpFtn = Math.max(0, fibView.getInt32(0x0050, true));
  const ccpHdd = Math.max(0, fibView.getInt32(0x0054, true));
  const fcPlcfHdd = fibView.getUint32(0x00f2, true);
  const lcbPlcfHdd = fibView.getUint32(0x00f6, true);
  const fcPlcfBteChpx = fibView.getUint32(0x00fa, true);
  const lcbPlcfBteChpx = fibView.getUint32(0x00fe, true);
  const fcPlcfBtePapx = fibView.getUint32(0x0102, true);
  const lcbPlcfBtePapx = fibView.getUint32(0x0106, true);
  const fcClx = fibView.getUint32(0x01a2, true);
  const lcbClx = fibView.getUint32(0x01a6, true);

  const codePage = detectCodePageFromWordDoc(wordDoc, fibView);
  const pieces = tableStream.byteLength > 0
    ? parsePieceTable(wordDoc, tableStream, fcClx, lcbClx, codePage)
    : [];

  let fullText = pieces.map((p) => p.text).join("");
  if (!fullText.trim()) {
    warnings.push("Missing or empty MS-DOC piece table; using WPS97 text fallback.");
    fullText = fallbackExtractReadableText(wordDoc);
  }

  const chpxRuns = pieces.length > 0
    ? parseChpxRuns(wordDoc, tableStream, fcPlcfBteChpx, lcbPlcfBteChpx)
    : [];
  const papxRuns = pieces.length > 0
    ? parsePapxRuns(wordDoc, tableStream, fcPlcfBtePapx, lcbPlcfBtePapx)
    : [];

  const bodyEnd = ccpText > 0 && ccpText <= fullText.length ? ccpText : fullText.length;
  const bodyText = fullText.slice(0, bodyEnd);

  // Extract embedded PNG/JPEG pictures from the `Data` stream.
  const mediaAssets: StarterMediaAsset[] = [];
  if (cfb.hasStream("Data")) {
    const dataStream = cfb.readStream("Data", maxStreamBytes);
    const extracted = extractEmbeddedImagesFromBytes(dataStream);
    for (let i = 0; i < extracted.length; i += 1) {
      const img = extracted[i]!;
      const ext = extensionForMimeType(img.contentType);
      mediaAssets.push({
        partName: `word/media/image${i + 1}.${ext}`,
        contentType: img.contentType,
        bytes: img.bytes,
      });
    }
  }

  const { headerTexts, footerTexts } = extractStoriesFromPlcfHdd(
    fullText,
    ccpText,
    ccpFtn,
    ccpHdd,
    tableStream,
    fcPlcfHdd,
    lcbPlcfHdd,
  );
  const headerSections: HeaderSection[] = headerTexts.map((text, idx) => ({
    partName: `word/header${idx + 1}.xml`,
    referenceType: "default",
    nodes: [{ type: "paragraph", children: [{ type: "text", text }] }],
  }));
  const footerSections: FooterSection[] = footerTexts.map((text, idx) => ({
    partName: `word/footer${idx + 1}.xml`,
    referenceType: "default",
    nodes: [{ type: "paragraph", children: [{ type: "text", text }] }],
  }));

  const nodes = buildBodyNodes(bodyText, pieces, papxRuns, chpxRuns, mediaAssets);
  const sourceFormat = options?.sourceFormat ?? "doc";

  const rawModel: DocModel = {
    nodes,
    metadata: {
      sourceParts: 0,
      sourcePartNames: { document: "word/document.xml", origin: "WordDocument" },
      sourceFormat,
      defaultExportFormat: "docx",
      isConvertedFromLegacy: true,
      warnings,
      headerSections,
      footerSections,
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
    sourceFormat,
    defaultExportFormat: "docx",
    isConvertedFromLegacy: true,
    warnings,
  };
}

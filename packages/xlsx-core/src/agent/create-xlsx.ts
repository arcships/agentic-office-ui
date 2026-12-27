import { strToU8, unzipSync } from "fflate";
import { buildXlsxBytesFromModel, type LegacyCellModel, type LegacySheetModel } from "../legacy/ooxml-builder";
import { columnLabel, rangeToA1 } from "../core";
import {
  getChildElements,
  getLocalElements,
  parseWorkbookSheets,
  parseXml,
  readArchiveText,
} from "../images";
import type { XlsxHeadlessAgentSession } from "./session";

export interface CreateBlankXlsxWorkbookOptions {
  /** Worksheet tab name (defaults to `"Sheet1"`). */
  sheetName?: string;
}

export interface XlsxJsonSheetSpec {
  name: string;
  rows: Array<Array<string | number | boolean | null>>;
  columnWidths?: number[];
}

export interface CreateXlsxFromJsonSpec {
  sheets: XlsxJsonSheetSpec[];
}

export type XlsxExtractFormat = "markdown" | "json" | "text";

export interface XlsxExtractedSheet {
  name: string;
  usedRange: string | null;
  rows: Array<Array<string | number | boolean | null>>;
}

export interface XlsxExtractedWorkbook {
  sheets: XlsxExtractedSheet[];
}

/**
 * Create a valid minimal OOXML `.xlsx` workbook with a single empty worksheet.
 */
export function createBlankXlsxWorkbook(
  options: CreateBlankXlsxWorkbookOptions = {},
): Uint8Array {
  const sheetName = options.sheetName?.trim() || "Sheet1";
  return buildXlsxBytesFromModel({
    sheets: [{ name: sheetName, cells: [] }],
  });
}

/**
 * Create a valid OOXML `.xlsx` workbook from structured JSON sheet rows.
 *
 * String values starting with `=` (length > 1) are emitted as real OOXML `<f>`
 * formula elements (with the leading `=` stripped so Excel evaluates them on open).
 */
export function createXlsxFromJson(spec: CreateXlsxFromJsonSpec): Uint8Array {
  const rawSheets = Array.isArray(spec?.sheets) && spec.sheets.length > 0
    ? spec.sheets
    : [{ name: "Sheet1", rows: [] }];

  const sheets: LegacySheetModel[] = rawSheets.map((sheetSpec, sheetIdx) => {
    const cells: LegacyCellModel[] = [];
    const rows = Array.isArray(sheetSpec.rows) ? sheetSpec.rows : [];
    for (let rowIdx = 0; rowIdx < rows.length; rowIdx += 1) {
      const row = rows[rowIdx];
      if (!Array.isArray(row)) continue;
      for (let colIdx = 0; colIdx < row.length; colIdx += 1) {
        const raw = row[colIdx];
        if (raw === null || raw === undefined) continue;
        if (typeof raw === "string") {
          const trimmed = raw.trim();
          if (trimmed.length > 1 && trimmed.startsWith("=")) {
            cells.push({
              row: rowIdx,
              col: colIdx,
              formula: trimmed.slice(1),
            });
            continue;
          }
          cells.push({ row: rowIdx, col: colIdx, value: raw });
          continue;
        }
        if (typeof raw === "number" || typeof raw === "boolean") {
          cells.push({ row: rowIdx, col: colIdx, value: raw });
          continue;
        }
        cells.push({ row: rowIdx, col: colIdx, value: String(raw) });
      }
    }

    const colWidthsChars: Record<number, number> = {};
    if (Array.isArray(sheetSpec.columnWidths)) {
      sheetSpec.columnWidths.forEach((width, colIdx) => {
        if (typeof width === "number" && Number.isFinite(width) && width > 0) {
          colWidthsChars[colIdx] = width;
        }
      });
    }

    return {
      name: sheetSpec.name?.trim() || `Sheet${sheetIdx + 1}`,
      cells,
      colWidthsChars: Object.keys(colWidthsChars).length > 0 ? colWidthsChars : undefined,
    };
  });

  return buildXlsxBytesFromModel({ sheets });
}

function columnLettersToIndex(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

function parseCellCoords(ref: string): { row: number; col: number } | null {
  const match = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!match) return null;
  const col = columnLettersToIndex(match[1]!);
  const row = Number.parseInt(match[2]!, 10) - 1;
  if (col < 0 || row < 0) return null;
  return { row, col };
}

function parseSharedStrings(archive: Record<string, Uint8Array>): string[] {
  const xml = readArchiveText(archive, "xl/sharedStrings.xml");
  if (!xml) return [];
  const doc = parseXml(xml);
  if (!doc?.documentElement) return [];
  return getLocalElements(doc, "si").map((si) =>
    getLocalElements(si, "t")
      .map((t) => t.textContent ?? "")
      .join(""),
  );
}

function extractWorkbookFromBytes(bytes: Uint8Array): XlsxExtractedWorkbook {
  const archive = unzipSync(bytes);
  const sharedStrings = parseSharedStrings(archive);
  const sheets = parseWorkbookSheets(archive).filter((s) => s.kind === "worksheet");

  const extracted: XlsxExtractedSheet[] = sheets.map((sheet) => {
    const xml = readArchiveText(archive, sheet.path);
    if (!xml) {
      return { name: sheet.name, usedRange: null, rows: [] };
    }
    const doc = parseXml(xml);
    if (!doc?.documentElement) {
      return { name: sheet.name, usedRange: null, rows: [] };
    }
    const sheetData = getLocalElements(doc, "sheetData")[0];
    if (!sheetData) {
      return { name: sheet.name, usedRange: null, rows: [] };
    }

    const rowMap = new Map<number, Map<number, string | number | boolean | null>>();
    let minRow = Infinity;
    let minCol = Infinity;
    let maxRow = -1;
    let maxCol = -1;

    for (const rowNode of getChildElements(sheetData, "row")) {
      const rowAttr = Number.parseInt(rowNode.getAttribute("r") ?? "0", 10);
      const fallbackRow = rowAttr > 0 ? rowAttr - 1 : 0;
      for (const cNode of getChildElements(rowNode, "c")) {
        const ref = cNode.getAttribute("r") ?? "";
        const coords = parseCellCoords(ref) ?? { row: fallbackRow, col: 0 };
        const cellType = cNode.getAttribute("t") ?? "";
        const vNode = getChildElements(cNode, "v")[0];
        const isNode = getChildElements(cNode, "is")[0];
        const fNode = getChildElements(cNode, "f")[0];

        let value: string | number | boolean | null = null;
        if (cellType === "s" && vNode) {
          const idx = Number.parseInt((vNode.textContent ?? "").trim(), 10);
          value = sharedStrings[idx] ?? "";
        } else if (cellType === "inlineStr" && isNode) {
          value = getLocalElements(isNode, "t")
            .map((t) => t.textContent ?? "")
            .join("");
        } else if (cellType === "b" && vNode) {
          value = (vNode.textContent ?? "").trim() === "1";
        } else if (cellType === "str" || cellType === "e") {
          value = vNode?.textContent ?? "";
        } else if (vNode) {
          const rawText = (vNode.textContent ?? "").trim();
          const num = Number(rawText);
          value = rawText !== "" && Number.isFinite(num) ? num : rawText;
        } else if (fNode) {
          value = `=${(fNode.textContent ?? "").trim()}`;
        }

        if (value === null) continue;
        let colMap = rowMap.get(coords.row);
        if (!colMap) {
          colMap = new Map();
          rowMap.set(coords.row, colMap);
        }
        colMap.set(coords.col, value);
        if (coords.row < minRow) minRow = coords.row;
        if (coords.col < minCol) minCol = coords.col;
        if (coords.row > maxRow) maxRow = coords.row;
        if (coords.col > maxCol) maxCol = coords.col;
      }
    }

    if (maxRow < 0 || maxCol < 0) {
      return { name: sheet.name, usedRange: null, rows: [] };
    }

    const rows: Array<Array<string | number | boolean | null>> = [];
    for (let r = minRow; r <= maxRow; r += 1) {
      const colMap = rowMap.get(r);
      const rowValues: Array<string | number | boolean | null> = [];
      for (let c = minCol; c <= maxCol; c += 1) {
        rowValues.push(colMap?.get(c) ?? null);
      }
      rows.push(rowValues);
    }

    const usedRange = rangeToA1({
      start: { row: minRow, col: minCol },
      end: { row: maxRow, col: maxCol },
    });
    return { name: sheet.name, usedRange, rows };
  });

  return { sheets: extracted };
}

function escapeMarkdownCell(value: string | number | boolean | null): string {
  if (value === null || value === undefined) return "";
  return String(value).replace(/\|/g, "\\|").replace(/\r?\n/g, " ");
}

function formatWorkbookAsMarkdown(workbook: XlsxExtractedWorkbook): string {
  const sections: string[] = [];
  for (const sheet of workbook.sheets) {
    const lines: string[] = [`## ${sheet.name}`];
    if (sheet.rows.length === 0) {
      lines.push("(empty)");
    } else {
      const colCount = sheet.rows.reduce((max, row) => Math.max(max, row.length), 0);
      const header = sheet.rows[0]!;
      lines.push(
        `| ${Array.from({ length: colCount }, (_, i) => escapeMarkdownCell(header[i] ?? columnLabel(i))).join(" | ")} |`,
      );
      lines.push(`| ${Array.from({ length: colCount }, () => "---").join(" | ")} |`);
      for (let r = 1; r < sheet.rows.length; r += 1) {
        const row = sheet.rows[r]!;
        lines.push(
          `| ${Array.from({ length: colCount }, (_, i) => escapeMarkdownCell(row[i] ?? null)).join(" | ")} |`,
        );
      }
    }
    sections.push(lines.join("\n"));
  }
  return sections.join("\n\n");
}

function formatWorkbookAsText(workbook: XlsxExtractedWorkbook): string {
  const sections: string[] = [];
  for (const sheet of workbook.sheets) {
    const lines: string[] = [`=== ${sheet.name} ===`];
    for (const row of sheet.rows) {
      lines.push(row.map((cell) => (cell === null || cell === undefined ? "" : String(cell))).join("\t"));
    }
    sections.push(lines.join("\n"));
  }
  return sections.join("\n\n");
}

function isHeadlessSession(value: unknown): value is XlsxHeadlessAgentSession {
  return Boolean(value && typeof value === "object" && typeof (value as XlsxHeadlessAgentSession).toBytes === "function");
}

/**
 * Extract structured workbook content as Markdown tables, JSON string, or plain TSV text.
 */
export async function extractXlsxContent(
  bytesOrSession: Uint8Array | ArrayBuffer | XlsxHeadlessAgentSession,
  format: XlsxExtractFormat = "markdown",
): Promise<string> {
  const bytes = isHeadlessSession(bytesOrSession)
    ? await bytesOrSession.toBytes()
    : bytesOrSession instanceof ArrayBuffer
      ? new Uint8Array(bytesOrSession)
      : bytesOrSession;

  const workbook = extractWorkbookFromBytes(bytes);
  if (format === "json") {
    return JSON.stringify(workbook, null, 2);
  }
  if (format === "text") {
    return formatWorkbookAsText(workbook);
  }
  return formatWorkbookAsMarkdown(workbook);
}

// Keep unused import check clean when tree-shaking
void strToU8;

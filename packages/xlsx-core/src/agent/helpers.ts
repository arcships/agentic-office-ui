import { columnLabel, rangeToA1 } from "../core";
import type {
  XlsxCellAddress,
  XlsxCellAlignmentInput,
  XlsxCellBorderEdgeInput,
  XlsxCellRange,
  XlsxCellStyleColorInput,
  XlsxCellStyleInput,
} from "../types";
import type {
  XlsxAgentCellDiff,
  XlsxAgentCellSnapshot,
  XlsxAgentNormalizedCell,
  XlsxAgentNormalizedRange,
} from "./types";

let nextGeneratedId = 1;

export function createXlsxAgentId(prefix = "xlsx-agent"): string {
  const id = nextGeneratedId;
  nextGeneratedId += 1;
  return `${prefix}-${Date.now().toString(36)}-${id.toString(36)}`;
}

function splitSheetPrefix(reference: string): { sheetName?: string; localRef: string } {
  const trimmed = reference.trim();
  const bangIndex = trimmed.lastIndexOf("!");
  if (bangIndex < 0) {
    return { localRef: trimmed };
  }
  const rawSheet = trimmed.slice(0, bangIndex).trim();
  const localRef = trimmed.slice(bangIndex + 1).trim();
  if (rawSheet.startsWith("'") && rawSheet.endsWith("'") && rawSheet.length >= 2) {
    return { sheetName: rawSheet.slice(1, -1).replace(/''/g, "'"), localRef };
  }
  return { sheetName: rawSheet || undefined, localRef };
}

function parseSingleCellToken(token: string): XlsxCellAddress | null {
  const cleaned = token.trim().replace(/\$/g, "");
  const match = /^([A-Za-z]+)(\d+)$/.exec(cleaned);
  if (!match) return null;
  const colLetters = match[1]!.toUpperCase();
  const rowNumber = Number(match[2]);
  if (!Number.isInteger(rowNumber) || rowNumber < 1) return null;
  let col = 0;
  for (let i = 0; i < colLetters.length; i += 1) {
    col = col * 26 + (colLetters.charCodeAt(i) - 64);
  }
  return { row: rowNumber - 1, col: col - 1 };
}

export function normalizeXlsxAgentCell(
  input: string | XlsxCellAddress,
): XlsxAgentNormalizedCell | null {
  if (typeof input === "string") {
    const { sheetName, localRef } = splitSheetPrefix(input);
    const cell = parseSingleCellToken(localRef);
    if (!cell) return null;
    return {
      sheetName,
      cell,
      a1: `${columnLabel(cell.col)}${cell.row + 1}`,
    };
  }
  if (
    !input
    || !Number.isInteger(input.row)
    || !Number.isInteger(input.col)
    || input.row < 0
    || input.col < 0
  ) {
    return null;
  }
  return {
    cell: { row: input.row, col: input.col },
    a1: `${columnLabel(input.col)}${input.row + 1}`,
  };
}

export function normalizeXlsxAgentRange(
  input: string | XlsxCellRange,
): XlsxAgentNormalizedRange | null {
  if (typeof input === "string") {
    const { sheetName, localRef } = splitSheetPrefix(input);
    const parts = localRef.split(":");
    if (parts.length > 2 || parts.length === 0) return null;
    const start = parseSingleCellToken(parts[0]!);
    const end = parts.length === 2 ? parseSingleCellToken(parts[1]!) : start;
    if (!start || !end) return null;
    const range: XlsxCellRange = {
      start: {
        row: Math.min(start.row, end.row),
        col: Math.min(start.col, end.col),
      },
      end: {
        row: Math.max(start.row, end.row),
        col: Math.max(start.col, end.col),
      },
    };
    return { sheetName, range, a1: rangeToA1(range) };
  }
  if (!input || !input.start || !input.end) return null;
  if (
    !Number.isInteger(input.start.row)
    || !Number.isInteger(input.start.col)
    || !Number.isInteger(input.end.row)
    || !Number.isInteger(input.end.col)
  ) {
    return null;
  }
  const range: XlsxCellRange = {
    start: {
      row: Math.max(0, Math.min(input.start.row, input.end.row)),
      col: Math.max(0, Math.min(input.start.col, input.end.col)),
    },
    end: {
      row: Math.max(0, Math.max(input.start.row, input.end.row)),
      col: Math.max(0, Math.max(input.start.col, input.end.col)),
    },
  };
  return { range, a1: rangeToA1(range) };
}

export function countRangeCells(range: XlsxCellRange): number {
  const rows = Math.max(0, Math.max(range.start.row, range.end.row) - Math.min(range.start.row, range.end.row) + 1);
  const cols = Math.max(0, Math.max(range.start.col, range.end.col) - Math.min(range.start.col, range.end.col) + 1);
  return rows * cols;
}

export function expandRangeCells(
  range: XlsxCellRange,
  maxCells = 5000,
): XlsxCellAddress[] {
  const normalized = normalizeXlsxAgentRange(range);
  if (!normalized) return [];
  const { start, end } = normalized.range;
  const cells: XlsxCellAddress[] = [];
  for (let row = start.row; row <= end.row; row += 1) {
    for (let col = start.col; col <= end.col; col += 1) {
      if (cells.length >= maxCells) return cells;
      cells.push({ row, col });
    }
  }
  return cells;
}

function valuesEqual(a: unknown, b: unknown): boolean {
  if (Object.is(a, b)) return true;
  if ((a === null || a === undefined || a === "") && (b === null || b === undefined || b === "")) {
    return true;
  }
  return false;
}

export function computeXlsxCellDiffs(
  before: readonly XlsxAgentCellSnapshot[],
  after: readonly XlsxAgentCellSnapshot[],
): XlsxAgentCellDiff[] {
  const beforeByKey = new Map<string, XlsxAgentCellSnapshot>();
  for (const entry of before) {
    beforeByKey.set(`${entry.row}:${entry.col}`, entry);
  }
  const diffs: XlsxAgentCellDiff[] = [];
  for (const next of after) {
    const prev = beforeByKey.get(`${next.row}:${next.col}`);
    const beforeFormula = prev?.formula ?? null;
    const afterFormula = next.formula ?? null;
    const beforeValue = prev?.value ?? null;
    const afterValue = next.value ?? null;
    const beforeDisplay = prev?.displayValue ?? "";
    const afterDisplay = next.displayValue ?? "";
    if (
      beforeFormula !== afterFormula
      || !valuesEqual(beforeValue, afterValue)
      || beforeDisplay !== afterDisplay
    ) {
      diffs.push({
        row: next.row,
        col: next.col,
        a1: next.a1,
        beforeValue,
        afterValue,
        beforeFormula,
        afterFormula,
        beforeDisplay,
        afterDisplay,
      });
    }
  }
  return diffs;
}

function formatPreviewValue(formula: string | null, display: string, value: unknown): string {
  if (formula) {
    const shown = display && display !== formula ? ` (${display})` : "";
    return `${formula}${shown}`;
  }
  if (display) return display;
  if (value === null || value === undefined || value === "") return "(empty)";
  return String(value);
}

export function formatXlsxDiffPreview(
  diffs: readonly XlsxAgentCellDiff[],
  maxItems = 4,
): { beforePreview: string; afterPreview: string } {
  if (diffs.length === 0) {
    return { beforePreview: "", afterPreview: "" };
  }
  const slice = diffs.slice(0, maxItems);
  const remaining = diffs.length - slice.length;
  const suffix = remaining > 0 ? ` (+${remaining} more)` : "";
  const beforeParts = slice.map(
    (d) => `${d.a1}: ${formatPreviewValue(d.beforeFormula, d.beforeDisplay, d.beforeValue)}`,
  );
  const afterParts = slice.map(
    (d) => `${d.a1}: ${formatPreviewValue(d.afterFormula, d.afterDisplay, d.afterValue)}`,
  );
  return {
    beforePreview: `${beforeParts.join("; ")}${suffix}`,
    afterPreview: `${afterParts.join("; ")}${suffix}`,
  };
}

export function normalizeXlsxHexColor(input: string): string | null {
  const trimmed = input.trim().replace(/^#/, "").toUpperCase();
  if (/^[0-9A-F]{3}$/.test(trimmed)) {
    const expanded = trimmed
      .split("")
      .map((ch) => ch + ch)
      .join("");
    return `FF${expanded}`;
  }
  if (/^[0-9A-F]{6}$/.test(trimmed)) {
    return `FF${trimmed}`;
  }
  if (/^[0-9A-F]{8}$/.test(trimmed)) {
    return trimmed;
  }
  return null;
}

export function normalizeXlsxColorInput(
  input: string | XlsxCellStyleColorInput | undefined | null,
): XlsxCellStyleColorInput | undefined {
  if (!input) return undefined;
  if (typeof input === "object") return input;
  const argb = normalizeXlsxHexColor(input);
  if (!argb) return undefined;
  return { hex: argb };
}

export function buildXlsxCellStyleInputFromArgs(
  args: Readonly<Record<string, unknown>>,
): XlsxCellStyleInput {
  const style: XlsxCellStyleInput = {};

  const font: NonNullable<XlsxCellStyleInput["font"]> = {};
  if (typeof args.bold === "boolean") font.bold = args.bold;
  if (typeof args.italic === "boolean") font.italic = args.italic;
  if (typeof args.strikethrough === "boolean") font.strikethrough = args.strikethrough;
  if (typeof args.underline === "string") {
    font.underline = args.underline as NonNullable<XlsxCellStyleInput["font"]>["underline"];
  }
  if (typeof args.fontName === "string" && args.fontName.trim()) {
    font.name = args.fontName.trim();
  }
  if (typeof args.fontSize === "number" && Number.isFinite(args.fontSize) && args.fontSize > 0) {
    font.size = args.fontSize;
  }
  const fontColor = normalizeXlsxColorInput(args.fontColor as string | undefined);
  if (fontColor) font.color = fontColor;
  if (Object.keys(font).length > 0) {
    style.font = font;
  }

  const fillColor = normalizeXlsxColorInput(
    (args.fillColor ?? args.backgroundColor) as string | undefined,
  );
  if (fillColor) {
    style.fill = { fillType: "solid", color: fillColor };
  }

  if (args.borderStyle || args.borderColor) {
    const edge: XlsxCellBorderEdgeInput = {
      style: (typeof args.borderStyle === "string" ? args.borderStyle : "thin") as XlsxCellBorderEdgeInput["style"],
    };
    const borderColor = normalizeXlsxColorInput(args.borderColor as string | undefined);
    if (borderColor) edge.color = borderColor;
    const preset = typeof args.borderPreset === "string" ? args.borderPreset : "all";
    if (preset === "none") {
      const noneEdge: XlsxCellBorderEdgeInput = { style: "none" };
      style.border = { left: noneEdge, right: noneEdge, top: noneEdge, bottom: noneEdge };
    } else if (preset === "left") {
      style.border = { left: edge };
    } else if (preset === "right") {
      style.border = { right: edge };
    } else if (preset === "top") {
      style.border = { top: edge };
    } else if (preset === "bottom") {
      style.border = { bottom: edge };
    } else {
      style.border = { left: edge, right: edge, top: edge, bottom: edge };
    }
  }

  const alignment: XlsxCellAlignmentInput = {};
  if (typeof args.horizontalAlign === "string") {
    alignment.horizontal = args.horizontalAlign as XlsxCellAlignmentInput["horizontal"];
  }
  if (typeof args.verticalAlign === "string") {
    alignment.vertical = args.verticalAlign as XlsxCellAlignmentInput["vertical"];
  }
  if (typeof args.wrapText === "boolean") {
    alignment.wrapText = args.wrapText;
  }
  if (Object.keys(alignment).length > 0) {
    style.alignment = alignment;
  }

  if (typeof args.numberFormat === "string" && args.numberFormat.trim()) {
    style.numberFormat = {
      formatType: "custom",
      formatString: args.numberFormat.trim(),
    };
  }

  return style;
}

export function boundingRangeForCells(cells: readonly XlsxCellAddress[]): XlsxCellRange | null {
  if (cells.length === 0) return null;
  let minRow = cells[0]!.row;
  let maxRow = cells[0]!.row;
  let minCol = cells[0]!.col;
  let maxCol = cells[0]!.col;
  for (let i = 1; i < cells.length; i += 1) {
    const cell = cells[i]!;
    if (cell.row < minRow) minRow = cell.row;
    if (cell.row > maxRow) maxRow = cell.row;
    if (cell.col < minCol) minCol = cell.col;
    if (cell.col > maxCol) maxCol = cell.col;
  }
  return {
    start: { row: minRow, col: minCol },
    end: { row: maxRow, col: maxCol },
  };
}

import { strToU8, unzipSync, zipSync } from "fflate";
import { columnLabel } from "../core";
import {
  getChildElements,
  getLocalElements,
  parseA1RangeReference,
  parseWorkbookSheets,
  parseXml,
  readArchiveText,
  serializeXml,
  type ArchiveEntries,
} from "../images";
import {
  XLSX_MAX_COLUMNS,
  XLSX_MAX_ROWS,
  remapA1References,
  remapAxisIndexForStructure,
  remapRangeForStructure,
  shiftWorkbookSheetStructure,
  type XlsxStructureChange,
} from "../authoring";

const CELL_REF_TOKEN = /(\$?)([A-Za-z]{1,3})(\$?)(\d{1,7})/y;
const SHEET_PREFIX_TOKEN = /(?:'(?:[^']|'')+'|[A-Za-z_][A-Za-z0-9_.]*)!/y;

function colLettersToIndex(letters: string): number {
  let index = 0;
  for (const ch of letters.toUpperCase()) {
    index = index * 26 + (ch.charCodeAt(0) - 64);
  }
  return index - 1;
}

function sameSheetName(a: string, b: string): boolean {
  return a.trim().toLowerCase() === b.trim().toLowerCase();
}

function parseCellToken(text: string, index: number) {
  CELL_REF_TOKEN.lastIndex = index;
  const match = CELL_REF_TOKEN.exec(text);
  if (!match) return null;
  const before = index > 0 ? text[index - 1] : "";
  const after = text[index + match[0].length] ?? "";
  if (before && /[A-Za-z0-9_.$]/.test(before)) return null;
  if (after && /[A-Za-z0-9_(!]/.test(after)) return null;
  const col = colLettersToIndex(match[2]!);
  const row = Number.parseInt(match[4]!, 10) - 1;
  if (col < 0 || col >= XLSX_MAX_COLUMNS || row < 0 || row >= XLSX_MAX_ROWS) return null;
  return {
    col,
    row,
    colAnchor: match[1] === "$",
    rowAnchor: match[3] === "$",
    token: match[0],
  };
}

function readSheetPrefix(text: string, index: number) {
  SHEET_PREFIX_TOKEN.lastIndex = index;
  const match = SHEET_PREFIX_TOKEN.exec(text);
  if (!match) return null;
  const raw = match[0].slice(0, -1);
  const name = raw.startsWith("'") ? raw.slice(1, -1).replace(/''/g, "'") : raw;
  return { length: match[0].length, name };
}

function formatCellToken(
  col: number,
  row: number,
  colAnchor: boolean,
  rowAnchor: boolean,
): string {
  return `${colAnchor ? "$" : ""}${columnLabel(col)}${rowAnchor ? "$" : ""}${row + 1}`;
}

/**
 * Remaps A1 references in a formula for a row/column insert or delete.
 *
 * Unlike the base `remapA1References`, when inserting immediately AFTER the
 * trailing edge of a multi-cell range (`end === change.index - 1`, e.g.
 * inserting Row 5 right before a Total row containing `=SUM(B2:B4)`), the
 * range expands to include the newly inserted row/column (`=SUM(B2:B5)`).
 * Single-cell references like `Forecast!B5` still shift normally (`Forecast!B6`).
 */
export function remapFormulaWithBoundaryExpansion(
  formula: string,
  change: XlsxStructureChange,
  options: { sheetName?: string; skipUnqualified?: boolean } = {},
): string {
  if (change.kind !== "insert") {
    return remapA1References(formula, change, options);
  }

  let result = "";
  let index = 0;
  while (index < formula.length) {
    const ch = formula[index] ?? "";
    if (ch === "\"") {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === "\"") {
          if (formula[end + 1] === "\"") {
            end += 2;
            continue;
          }
          end += 1;
          break;
        }
        end += 1;
      }
      result += formula.slice(index, end);
      index = end;
      continue;
    }

    const prefix = readSheetPrefix(formula, index);
    if (prefix) {
      const startRef = parseCellToken(formula, index + prefix.length);
      if (startRef) {
        const shouldRemap = !options.sheetName || sameSheetName(prefix.name, options.sheetName);
        const tokenStart = index + prefix.length;
        const afterStart = tokenStart + startRef.token.length;
        if (formula[afterStart] === ":") {
          const endRef = parseCellToken(formula, afterStart + 1);
          if (endRef) {
            const fullEnd = afterStart + 1 + endRef.token.length;
            const replacement = shouldRemap
              ? remapInsertRange(startRef, endRef, change)
              : formula.slice(tokenStart, fullEnd);
            result += formula.slice(index, tokenStart) + replacement;
            index = fullEnd;
            continue;
          }
        }
        const replacement = shouldRemap
          ? remapInsertSingle(startRef, change)
          : startRef.token;
        result += formula.slice(index, tokenStart) + replacement;
        index = afterStart;
        continue;
      }
    }

    if (ch === "'") {
      let end = index + 1;
      while (end < formula.length) {
        if (formula[end] === "'") {
          if (formula[end + 1] === "'") {
            end += 2;
            continue;
          }
          end += 1;
          break;
        }
        end += 1;
      }
      result += formula.slice(index, end);
      index = end;
      continue;
    }

    const startRef = parseCellToken(formula, index);
    if (startRef) {
      const afterStart = index + startRef.token.length;
      if (formula[afterStart] === ":") {
        const endRef = parseCellToken(formula, afterStart + 1);
        if (endRef) {
          const fullEnd = afterStart + 1 + endRef.token.length;
          result += options.skipUnqualified
            ? formula.slice(index, fullEnd)
            : remapInsertRange(startRef, endRef, change);
          index = fullEnd;
          continue;
        }
      }
      result += options.skipUnqualified
        ? startRef.token
        : remapInsertSingle(startRef, change);
      index = afterStart;
      continue;
    }

    result += ch;
    index += 1;
  }
  return result;
}

function remapInsertSingle(
  ref: { col: number; row: number; colAnchor: boolean; rowAnchor: boolean },
  change: XlsxStructureChange,
): string {
  const row = change.axis === "row"
    ? (ref.row >= change.index ? ref.row + change.count : ref.row)
    : ref.row;
  const col = change.axis === "column"
    ? (ref.col >= change.index ? ref.col + change.count : ref.col)
    : ref.col;
  return formatCellToken(col, row, ref.colAnchor, ref.rowAnchor);
}

function remapInsertRange(
  startRef: { col: number; row: number; colAnchor: boolean; rowAnchor: boolean },
  endRef: { col: number; row: number; colAnchor: boolean; rowAnchor: boolean },
  change: XlsxStructureChange,
): string {
  const startAxis = change.axis === "row" ? startRef.row : startRef.col;
  const endAxis = change.axis === "row" ? endRef.row : endRef.col;
  const lo = Math.min(startAxis, endAxis);
  const hi = Math.max(startAxis, endAxis);
  // Expand multi-cell range when inserting right after its trailing edge (e.g. SUM(B2:B4) + insert row 5 -> SUM(B2:B5)).
  const expandTrailing = hi > lo && hi === change.index - 1;
  const mapVal = (val: number) => {
    if (val >= change.index) return val + change.count;
    if (expandTrailing && val === hi) return val + change.count;
    return val;
  };
  const nextStartRow = change.axis === "row" ? mapVal(startRef.row) : startRef.row;
  const nextStartCol = change.axis === "column" ? mapVal(startRef.col) : startRef.col;
  const nextEndRow = change.axis === "row" ? mapVal(endRef.row) : endRef.row;
  const nextEndCol = change.axis === "column" ? mapVal(endRef.col) : endRef.col;
  return `${formatCellToken(nextStartCol, nextStartRow, startRef.colAnchor, startRef.rowAnchor)}:${formatCellToken(nextEndCol, nextEndRow, endRef.colAnchor, endRef.rowAnchor)}`;
}

function remapCellsAndSheetGeometry(
  doc: XMLDocument,
  change: XlsxStructureChange,
  targetSheetName: string,
): void {
  const sheetData = getLocalElements(doc, "sheetData")[0];
  if (sheetData) {
    const rows = getChildElements(sheetData, "row");
    for (const rowNode of rows) {
      const rAttr = Number.parseInt(rowNode.getAttribute("r") ?? "0", 10);
      if (rAttr <= 0) continue;
      const rowIdx = rAttr - 1;

      if (change.axis === "row") {
        const nextRowIdx = remapAxisIndexForStructure(rowIdx, change);
        if (nextRowIdx === null) {
          sheetData.removeChild(rowNode);
          continue;
        }
        rowNode.setAttribute("r", String(nextRowIdx + 1));
        for (const cNode of getChildElements(rowNode, "c")) {
          const ref = cNode.getAttribute("r") ?? "";
          const match = /^([A-Za-z]+)(\d+)$/.exec(ref);
          if (match) {
            cNode.setAttribute("r", `${match[1]}${nextRowIdx + 1}`);
          }
          remapCellFormula(cNode, change, { sheetName: targetSheetName, skipUnqualified: false });
        }
      } else {
        for (const cNode of getChildElements(rowNode, "c")) {
          const ref = cNode.getAttribute("r") ?? "";
          const match = /^([A-Za-z]+)(\d+)$/.exec(ref);
          if (!match) continue;
          const colIdx = colLettersToIndex(match[1]!);
          const nextColIdx = remapAxisIndexForStructure(colIdx, change);
          if (nextColIdx === null) {
            rowNode.removeChild(cNode);
            continue;
          }
          cNode.setAttribute("r", `${columnLabel(nextColIdx)}${match[2]}`);
          remapCellFormula(cNode, change, { sheetName: targetSheetName, skipUnqualified: false });
        }
      }
    }
  }

  // Shift <cols> for column insertions/deletions.
  if (change.axis === "column") {
    const colsContainer = getLocalElements(doc, "cols")[0];
    if (colsContainer) {
      for (const colNode of getChildElements(colsContainer, "col")) {
        const min = Number.parseInt(colNode.getAttribute("min") ?? "0", 10) - 1;
        const max = Number.parseInt(colNode.getAttribute("max") ?? "0", 10) - 1;
        if (min < 0 || max < min) continue;
        const nextRange = remapRangeForStructure(
          { start: { row: 0, col: min }, end: { row: 0, col: max } },
          change,
        );
        if (!nextRange) {
          colsContainer.removeChild(colNode);
          continue;
        }
        colNode.setAttribute("min", String(nextRange.start.col + 1));
        colNode.setAttribute("max", String(nextRange.end.col + 1));
      }
    }
  }

  // Shift <mergeCells>.
  const mergeContainer = getLocalElements(doc, "mergeCells")[0];
  if (mergeContainer) {
    let remaining = 0;
    for (const mc of getChildElements(mergeContainer, "mergeCell")) {
      const ref = mc.getAttribute("ref") ?? "";
      const parsed = parseA1RangeReference(ref);
      if (!parsed) {
        remaining += 1;
        continue;
      }
      const next = remapRangeForStructure(parsed, change);
      if (!next || (next.start.row === next.end.row && next.start.col === next.end.col)) {
        mergeContainer.removeChild(mc);
        continue;
      }
      mc.setAttribute(
        "ref",
        `${columnLabel(next.start.col)}${next.start.row + 1}:${columnLabel(next.end.col)}${next.end.row + 1}`,
      );
      remaining += 1;
    }
    if (remaining === 0) {
      mergeContainer.parentNode?.removeChild(mergeContainer);
    } else {
      mergeContainer.setAttribute("count", String(remaining));
    }
  }

  // Shift <autoFilter>.
  const autoFilter = getLocalElements(doc, "autoFilter")[0];
  if (autoFilter) {
    const ref = autoFilter.getAttribute("ref") ?? "";
    const parsed = parseA1RangeReference(ref);
    if (parsed) {
      const next = remapRangeForStructure(parsed, change);
      if (!next) {
        autoFilter.parentNode?.removeChild(autoFilter);
      } else {
        autoFilter.setAttribute(
          "ref",
          `${columnLabel(next.start.col)}${next.start.row + 1}:${columnLabel(next.end.col)}${next.end.row + 1}`,
        );
      }
    }
  }

  // Update <dimension>.
  const dimension = getLocalElements(doc, "dimension")[0];
  if (dimension) {
    const ref = dimension.getAttribute("ref") ?? "";
    const parsed = parseA1RangeReference(ref);
    if (parsed) {
      const next = remapRangeForStructure(parsed, change);
      if (next) {
        dimension.setAttribute(
          "ref",
          `${columnLabel(next.start.col)}${next.start.row + 1}:${columnLabel(next.end.col)}${next.end.row + 1}`,
        );
      }
    }
  }
}

function remapCellFormula(
  cNode: Element,
  change: XlsxStructureChange,
  options: { sheetName?: string; skipUnqualified?: boolean },
): boolean {
  let changed = false;
  for (const fNode of getChildElements(cNode, "f")) {
    const text = fNode.textContent ?? "";
    if (!text) continue;
    const next = remapFormulaWithBoundaryExpansion(text, change, options);
    if (next !== text) {
      fNode.textContent = next;
      changed = true;
    }
  }
  if (changed) {
    // Drop stale cached <v> so Excel and duke-sheets-wasm recompute cleanly.
    for (const vNode of getChildElements(cNode, "v")) {
      cNode.removeChild(vNode);
    }
  }
  return changed;
}

/**
 * Insert or delete rows or columns inside saved XLSX bytes, shifting cell
 * positions, geometry, authored sheet objects, cross-sheet formulas, and
 * workbook defined names.
 */
export function applyWorkbookRowColShift(
  bytes: Uint8Array,
  workbookSheetIndex: number,
  change: XlsxStructureChange,
): Uint8Array | null {
  let archive: ArchiveEntries;
  try {
    archive = unzipSync(bytes);
  } catch {
    return null;
  }
  const allSheets = parseWorkbookSheets(archive);
  const worksheets = allSheets.filter((s) => s.kind === "worksheet");
  const targetSheet = worksheets[workbookSheetIndex];
  if (!targetSheet) {
    return null;
  }

  // 1. Shift target worksheet XML cells, formulas, cols, merges, dimension, autoFilter.
  const targetXml = readArchiveText(archive, targetSheet.path);
  if (!targetXml) return null;
  const targetDoc = parseXml(targetXml);
  if (!targetDoc?.documentElement) return null;
  remapCellsAndSheetGeometry(targetDoc, change, targetSheet.name);
  archive[targetSheet.path] = strToU8(serializeXml(targetDoc));

  // 2. Shift authored sheet metadata (comments, hyperlinks, CF, DV, freeze panes, tables).
  shiftWorkbookSheetStructure(
    {
      archive,
      sheetPathsByWorkbookSheetIndex: worksheets.map((s) => s.path),
    },
    workbookSheetIndex,
    change,
    { sheetName: targetSheet.name },
  );

  // 3. Remap cross-sheet formulas referencing targetSheet on every other worksheet.
  for (let i = 0; i < worksheets.length; i += 1) {
    if (i === workbookSheetIndex) continue;
    const sheet = worksheets[i]!;
    const xml = readArchiveText(archive, sheet.path);
    if (!xml || !xml.toLowerCase().includes(targetSheet.name.toLowerCase())) {
      continue;
    }
    const doc = parseXml(xml);
    if (!doc?.documentElement) continue;
    let sheetChanged = false;
    for (const cNode of getLocalElements(doc, "c")) {
      if (remapCellFormula(cNode, change, { sheetName: targetSheet.name, skipUnqualified: true })) {
        sheetChanged = true;
      }
    }
    if (sheetChanged) {
      archive[sheet.path] = strToU8(serializeXml(doc));
    }
  }

  // 4. Remap definedNames referencing targetSheet in xl/workbook.xml.
  const wbXml = readArchiveText(archive, "xl/workbook.xml");
  if (wbXml) {
    const wbDoc = parseXml(wbXml);
    if (wbDoc?.documentElement) {
      let wbChanged = false;
      for (const dn of getLocalElements(wbDoc, "definedName")) {
        const text = dn.textContent ?? "";
        if (!text) continue;
        const next = remapFormulaWithBoundaryExpansion(text, change, {
          sheetName: targetSheet.name,
          skipUnqualified: true,
        });
        if (next !== text) {
          dn.textContent = next;
          wbChanged = true;
        }
      }
      if (wbChanged) {
        archive["xl/workbook.xml"] = strToU8(serializeXml(wbDoc));
      }
    }
  }

  return zipSync(archive, { level: 6 });
}

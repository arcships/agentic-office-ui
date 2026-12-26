import { DOMParser } from "@xmldom/xmldom";
import { strFromU8, unzipSync } from "fflate";
import {
  buildXlsxBytesFromModel,
  type LegacyCellModel,
  type LegacyCellValue,
  type LegacyEmbeddedImage,
  type LegacyMergedRange,
  type LegacyWorkbookModel,
} from "../legacy/ooxml-builder";

const DEFAULT_MAX_ROWS = 100_000;
const DEFAULT_MAX_COLS = 16_384;
const DEFAULT_MAX_REPEAT_MATERIALIZE = 1_000;

interface XmlAttrLike {
  readonly name: string;
  readonly localName: string | null;
  readonly value: string;
}

interface XmlNodeLike {
  readonly nodeType: number;
  readonly firstChild: XmlNodeLike | null;
  readonly nextSibling: XmlNodeLike | null;
  readonly textContent: string | null;
}

interface XmlElementLike extends XmlNodeLike {
  readonly localName: string | null;
  readonly attributes: {
    readonly length: number;
    item(index: number): XmlAttrLike | null;
  };
}

function getAttr(el: XmlElementLike, localName: string): string | null {
  for (let i = 0; i < el.attributes.length; i += 1) {
    const attr = el.attributes.item(i);
    if (!attr) continue;
    if (attr.localName === localName || attr.name === localName || attr.name.endsWith(`:${localName}`)) {
      return attr.value;
    }
  }
  return null;
}

function childElements(parent: XmlNodeLike): XmlElementLike[] {
  const out: XmlElementLike[] = [];
  for (let node = parent.firstChild; node; node = node.nextSibling) {
    if (node.nodeType === 1) out.push(node as XmlElementLike);
  }
  return out;
}

function firstDescendant(parent: XmlNodeLike, localName: string): XmlElementLike | null {
  const stack: XmlNodeLike[] = [parent];
  while (stack.length > 0) {
    const current = stack.shift()!;
    for (let node = current.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 1) {
        const el = node as XmlElementLike;
        if (el.localName === localName) return el;
        stack.push(el);
      }
    }
  }
  return null;
}

function allDescendants(parent: XmlElementLike, localName: string): XmlElementLike[] {
  const out: XmlElementLike[] = [];
  const stack: XmlElementLike[] = [parent];
  while (stack.length > 0) {
    const current = stack.shift()!;
    for (let node = current.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 1) {
        const el = node as XmlElementLike;
        if (el.localName === localName) out.push(el);
        stack.push(el);
      }
    }
  }
  return out;
}

function quoteSheetNameIfNeeded(name: string): string {
  const cleaned = name.replace(/^'+|'+$/g, "");
  if (/[^A-Za-z0-9_\u4e00-\u9fff\u3040-\u30ff\uac00-\ud7af]/.test(cleaned)) {
    return `'${cleaned.replace(/'/g, "''")}'`;
  }
  return cleaned;
}

function convertSingleOpenFormulaRef(ref: string): string {
  const trimmed = ref.trim();
  const dotIdx = trimmed.lastIndexOf(".");
  if (dotIdx < 0) return trimmed;
  const sheetPart = trimmed.slice(0, dotIdx);
  const cellPart = trimmed.slice(dotIdx + 1);
  if (!sheetPart) return cellPart;
  return `${quoteSheetNameIfNeeded(sheetPart)}!${cellPart}`;
}

/**
 * Translates an ODF OpenFormula expression (e.g. `of:=SUM([.B2:.B4])`,
 * `of:=[部门预算.B5]+[部门预算.C5]`, `of:=IF([.A1]>0;[.B1];0)`) into Excel A1
 * notation. Preserves double-quoted string literals verbatim.
 */
export function convertOpenFormulaToA1(rawFormula: string): string {
  const trimmed = rawFormula.trim();
  if (!trimmed) return "";
  const withoutPrefix = trimmed.replace(/^of:/i, "");
  const body = withoutPrefix.startsWith("=") ? withoutPrefix.slice(1) : withoutPrefix;

  let out = "";
  let inString = false;
  let inBracket = false;
  let bracketBuf = "";

  for (let i = 0; i < body.length; i += 1) {
    const ch = body[i]!;
    if (inString) {
      out += ch;
      if (ch === '"') {
        if (body[i + 1] === '"') {
          out += '"';
          i += 1;
        } else {
          inString = false;
        }
      }
      continue;
    }

    if (inBracket) {
      if (ch === "]") {
        const colonIdx = bracketBuf.indexOf(":");
        if (colonIdx >= 0) {
          const left = convertSingleOpenFormulaRef(bracketBuf.slice(0, colonIdx));
          const rightRaw = bracketBuf.slice(colonIdx + 1);
          // For same-sheet ranges like [.B2:.B4], emit B2:B4 rather than B2:Sheet!B4
          const right = rightRaw.trim().startsWith(".")
            ? rightRaw.trim().slice(1)
            : convertSingleOpenFormulaRef(rightRaw);
          out += `${left}:${right}`;
        } else {
          out += convertSingleOpenFormulaRef(bracketBuf);
        }
        bracketBuf = "";
        inBracket = false;
      } else {
        bracketBuf += ch;
      }
      continue;
    }

    if (ch === '"') {
      inString = true;
      out += ch;
      continue;
    }
    if (ch === "[") {
      inBracket = true;
      bracketBuf = "";
      continue;
    }
    // OpenFormula uses `;` as function argument separator.
    if (ch === ";") {
      out += ",";
      continue;
    }
    out += ch;
  }

  return `=${out}`;
}

function readCellText(cellEl: XmlElementLike): string {
  const paragraphs = childElements(cellEl).filter((el) => el.localName === "p");
  if (paragraphs.length === 0) return "";
  return paragraphs.map((p) => p.textContent ?? "").join("\n");
}

function parseOdsCellValue(cellEl: XmlElementLike): { value: LegacyCellValue; hasContent: boolean } {
  const valueType = (getAttr(cellEl, "value-type") ?? "").toLowerCase();
  const text = readCellText(cellEl);
  const formula = getAttr(cellEl, "formula");
  const hasDraw = allDescendants(cellEl, "image").length > 0;

  if (valueType === "float" || valueType === "currency" || valueType === "percentage") {
    const rawNum = getAttr(cellEl, "value");
    if (rawNum !== null && rawNum.trim() !== "") {
      const n = Number(rawNum);
      if (Number.isFinite(n)) return { value: n, hasContent: true };
    }
  }
  if (valueType === "boolean") {
    const rawBool = (getAttr(cellEl, "boolean-value") ?? "").toLowerCase();
    return { value: rawBool === "true" || rawBool === "1", hasContent: true };
  }
  if (valueType === "date") {
    const dateVal = getAttr(cellEl, "date-value") ?? text;
    return { value: dateVal, hasContent: dateVal.length > 0 };
  }
  if (text.length > 0) {
    return { value: text, hasContent: true };
  }
  if (formula || hasDraw) {
    return { value: null, hasContent: true };
  }
  return { value: null, hasContent: false };
}

function inferMimeAndExt(path: string): { mimeType: string; extension: string } {
  const ext = path.split(".").pop()?.toLowerCase() ?? "png";
  if (ext === "jpg" || ext === "jpeg") return { mimeType: "image/jpeg", extension: "jpg" };
  if (ext === "gif") return { mimeType: "image/gif", extension: "gif" };
  if (ext === "webp") return { mimeType: "image/webp", extension: "webp" };
  if (ext === "svg") return { mimeType: "image/svg+xml", extension: "svg" };
  return { mimeType: "image/png", extension: "png" };
}

function isRowEmpty(rowEl: XmlElementLike): boolean {
  for (const child of childElements(rowEl)) {
    if (child.localName !== "table-cell") continue;
    const { hasContent } = parseOdsCellValue(child);
    if (hasContent) return false;
  }
  return true;
}

export interface ParseOdsOptions {
  /** Maximum rows retained per worksheet (protects against sparse 1M-row bombs). */
  maxRows?: number;
  /** Maximum columns retained per worksheet. */
  maxCols?: number;
  /** Maximum repeated non-empty rows/cells materialized per run. */
  maxRepeatMaterialize?: number;
}

/**
 * Parses an ODF spreadsheet (`.ods` / `.ots`) archive into a normalized
 * workbook model with OpenFormula-to-A1 translation, merged cell extraction,
 * embedded image extraction, and sparse repetition capping so 1,048,575 empty
 * repeated rows never exhaust memory.
 */
export function parseOdsToWorkbookModel(
  bytes: Uint8Array,
  options?: ParseOdsOptions,
): LegacyWorkbookModel {
  const maxRows = Math.max(1, options?.maxRows ?? DEFAULT_MAX_ROWS);
  const maxCols = Math.max(1, options?.maxCols ?? DEFAULT_MAX_COLS);
  const maxRepeat = Math.max(1, options?.maxRepeatMaterialize ?? DEFAULT_MAX_REPEAT_MATERIALIZE);

  const archive = unzipSync(bytes);
  const contentBytes = archive["content.xml"];
  if (!contentBytes) {
    throw new Error("ODF spreadsheet archive is missing content.xml.");
  }

  const parser = new DOMParser({
    onError: () => {
      // Handled by documentElement check.
    },
  });
  const doc = parser.parseFromString(strFromU8(contentBytes), "application/xml");
  const spreadsheetEl = firstDescendant(doc as unknown as XmlNodeLike, "spreadsheet");
  if (!spreadsheetEl) {
    throw new Error("ODF content.xml does not contain <office:spreadsheet>.");
  }

  const sheets: LegacyWorkbookModel["sheets"] = [];
  const tables = childElements(spreadsheetEl).filter((el) => el.localName === "table");

  tables.forEach((tableEl, tableIdx) => {
    const name = getAttr(tableEl, "name") || `Sheet${tableIdx + 1}`;
    const cells: LegacyCellModel[] = [];
    const mergedRanges: LegacyMergedRange[] = [];
    const images: LegacyEmbeddedImage[] = [];

    let rowIdx = 0;
    const tableChildren = childElements(tableEl);
    for (const rowEl of tableChildren) {
      if (rowEl.localName !== "table-row") continue;
      if (rowIdx >= maxRows) break;

      const rawRowsRepeat = parseInt(getAttr(rowEl, "number-rows-repeated") ?? "1", 10);
      const rowsRepeat = Number.isFinite(rawRowsRepeat) && rawRowsRepeat > 0 ? rawRowsRepeat : 1;

      if (isRowEmpty(rowEl)) {
        // Never materialize empty repeated rows (e.g. 1,048,575 trailing blank rows in Calc/Excel).
        rowIdx = Math.min(maxRows, rowIdx + rowsRepeat);
        continue;
      }

      const materializeRows = Math.min(rowsRepeat, maxRepeat, maxRows - rowIdx);
      for (let rStep = 0; rStep < materializeRows; rStep += 1) {
        const currentRow = rowIdx + rStep;
        let colIdx = 0;

        for (const cellEl of childElements(rowEl)) {
          if (colIdx >= maxCols) break;
          const isCovered = cellEl.localName === "covered-table-cell";
          if (!isCovered && cellEl.localName !== "table-cell") continue;

          const rawColsRepeat = parseInt(getAttr(cellEl, "number-columns-repeated") ?? "1", 10);
          const colsRepeat = Number.isFinite(rawColsRepeat) && rawColsRepeat > 0 ? rawColsRepeat : 1;

          if (isCovered) {
            colIdx = Math.min(maxCols, colIdx + colsRepeat);
            continue;
          }

          const { value, hasContent } = parseOdsCellValue(cellEl);
          const rawFormula = getAttr(cellEl, "formula");
          const formula = rawFormula ? convertOpenFormulaToA1(rawFormula) : null;

          if (!hasContent && !formula) {
            colIdx = Math.min(maxCols, colIdx + colsRepeat);
            continue;
          }

          const colSpan = Math.max(1, parseInt(getAttr(cellEl, "number-columns-spanned") ?? "1", 10) || 1);
          const rowSpan = Math.max(1, parseInt(getAttr(cellEl, "number-rows-spanned") ?? "1", 10) || 1);
          if (colSpan > 1 || rowSpan > 1) {
            mergedRanges.push({
              startRow: currentRow,
              startCol: colIdx,
              endRow: currentRow + rowSpan - 1,
              endCol: colIdx + colSpan - 1,
            });
          }

          // Extract embedded images inside the cell (`draw:frame > draw:image[@xlink:href]`).
          for (const imgEl of allDescendants(cellEl, "image")) {
            const href = getAttr(imgEl, "href");
            if (!href || /^(?:https?:|\/\/)/i.test(href)) continue;
            const normalizedHref = href.replace(/^\.\//, "").replace(/^\/+/, "");
            const imgBytes = archive[normalizedHref];
            if (!imgBytes) continue;
            const { mimeType, extension } = inferMimeAndExt(normalizedHref);
            images.push({
              name: normalizedHref.split("/").pop() || "image",
              bytes: imgBytes,
              mimeType,
              extension,
              anchorCol: colIdx,
              anchorRow: currentRow,
            });
          }

          const materializeCols = Math.min(colsRepeat, maxRepeat, maxCols - colIdx);
          for (let cStep = 0; cStep < materializeCols; cStep += 1) {
            cells.push({
              row: currentRow,
              col: colIdx + cStep,
              value,
              ...(formula ? { formula } : {}),
            });
          }

          colIdx = Math.min(maxCols, colIdx + colsRepeat);
        }
      }

      rowIdx = Math.min(maxRows, rowIdx + materializeRows);
    }

    sheets.push({
      name,
      cells,
      mergedRanges,
      ...(images.length > 0 ? { images } : {}),
    });
  });

  return {
    sourceFormat: "ods",
    sheets,
  };
}

/**
 * Converts an ODF spreadsheet (`.ods` / `.ots`) archive into standard OOXML
 * `.xlsx` bytes (`PK\x03\x04`).
 */
export function convertOdsToXlsxBytes(
  bytes: Uint8Array,
  options?: ParseOdsOptions,
): Uint8Array {
  return buildXlsxBytesFromModel(parseOdsToWorkbookModel(bytes, options));
}

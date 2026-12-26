import { DOMParser } from "@xmldom/xmldom";
import { columnLabel } from "../core";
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

function decodeXmlBytes(input: Uint8Array | string): string {
  if (typeof input === "string") return input.startsWith("\ufeff") ? input.slice(1) : input;
  let text: string;
  if (input.byteLength >= 2 && input[0] === 0xff && input[1] === 0xfe) {
    text = utf16LeDecoder.decode(input.subarray(2));
  } else if (input.byteLength >= 2 && input[0] === 0xfe && input[1] === 0xff) {
    text = utf16BeDecoder.decode(input.subarray(2));
  } else {
    text = utf8Decoder.decode(input);
  }
  return text.startsWith("\ufeff") ? text.slice(1) : text;
}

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
    if (attr.localName === localName || attr.name === localName || attr.name === `ss:${localName}`) {
      return attr.value;
    }
  }
  return null;
}

function childElementsByLocal(parent: XmlNodeLike, localName: string): XmlElementLike[] {
  const out: XmlElementLike[] = [];
  for (let node = parent.firstChild; node; node = node.nextSibling) {
    if (node.nodeType === 1) {
      const el = node as XmlElementLike;
      if (el.localName === localName) out.push(el);
    }
  }
  return out;
}

const R1C1_REF_RE = /(^|[^A-Za-z0-9_])R(?:\[(-?\d+)\]|(\d+))?C(?:\[(-?\d+)\]|(\d+))?(?![A-Za-z0-9_])/g;

/**
 * Translates an Excel 2003 SpreadsheetML R1C1 formula (e.g. `=RC[-1]*2`,
 * `=SUM(R[-2]C:R[-1]C)`, `=R1C1+R2C[-1]`) to A1 notation relative to the given
 * 0-based `(row, col)` cell coordinate. String literals are preserved verbatim.
 */
export function convertR1C1ToA1Formula(formula: string, row: number, col: number): string {
  const trimmed = formula.trim();
  if (!trimmed) return "";
  const body = trimmed.startsWith("=") ? trimmed.slice(1) : trimmed;

  // Split around double-quoted string literals so references inside strings are untouched.
  const parts: string[] = [];
  let cursor = 0;
  let inString = false;
  for (let i = 0; i < body.length; i += 1) {
    if (body[i] === '"') {
      if (inString && body[i + 1] === '"') {
        i += 1;
        continue;
      }
      parts.push(body.slice(cursor, i + (inString ? 1 : 0)));
      cursor = i + (inString ? 1 : 0);
      inString = !inString;
    }
  }
  parts.push(body.slice(cursor));

  const converted = parts.map((segment, idx) => {
    // Odd segments are string literals `"..."`.
    if (idx % 2 === 1) return segment;
    return segment.replace(
      R1C1_REF_RE,
      (
        match,
        prefix: string,
        rRel: string | undefined,
        rAbs: string | undefined,
        cRel: string | undefined,
        cAbs: string | undefined,
      ) => {
        const hasR = rRel !== undefined || rAbs !== undefined;
        const hasC = cRel !== undefined || cAbs !== undefined;
        // Avoid matching lone identifier letters like "RC" only if surrounded by word chars
        // (already guarded by prefix/lookahead), and compute 0-based target row/col.
        const targetRow = rRel !== undefined
          ? row + parseInt(rRel, 10)
          : rAbs !== undefined
            ? parseInt(rAbs, 10) - 1
            : row;
        const targetCol = cRel !== undefined
          ? col + parseInt(cRel, 10)
          : cAbs !== undefined
            ? parseInt(cAbs, 10) - 1
            : col;
        if (targetRow < 0 || targetCol < 0) return match;
        const colDollar = cAbs !== undefined && hasC ? "$" : "";
        const rowDollar = rAbs !== undefined && hasR ? "$" : "";
        return `${prefix}${colDollar}${columnLabel(targetCol)}${rowDollar}${targetRow + 1}`;
      },
    );
  }).join("");

  return `=${converted}`;
}

function parseDataValue(cellEl: XmlElementLike): LegacyCellValue {
  const dataEl = childElementsByLocal(cellEl, "Data")[0];
  if (!dataEl) return null;
  const typeAttr = (getAttr(dataEl, "Type") ?? "String").toLowerCase();
  const text = dataEl.textContent ?? "";

  if (typeAttr === "number") {
    const num = Number(text.trim());
    return Number.isFinite(num) ? num : text;
  }
  if (typeAttr === "boolean") {
    const trimmed = text.trim().toLowerCase();
    return trimmed === "1" || trimmed === "true";
  }
  return text;
}

/**
 * Parses an Excel 2003 Flat XML (SpreadsheetML) file into a normalized
 * workbook model with `ss:Index`, `ss:MergeAcross`/`ss:MergeDown`, `ss:Type`,
 * and R1C1-to-A1 formula translation.
 */
export function parseExcelXml2003ToWorkbookModel(
  input: Uint8Array | string,
): LegacyWorkbookModel {
  const xml = decodeXmlBytes(input);
  const parser = new DOMParser({
    onError: () => {
      // Errors handled via missing documentElement below.
    },
  });
  const doc = parser.parseFromString(xml, "application/xml");
  const root = doc.documentElement as unknown as XmlElementLike | null;
  if (!root) {
    throw new Error("Invalid Excel 2003 XML document.");
  }

  const worksheetEls = childElementsByLocal(root, "Worksheet");
  const sheets: LegacyWorkbookModel["sheets"] = [];

  worksheetEls.forEach((wsEl, wsIdx) => {
    const name = getAttr(wsEl, "Name") || `Sheet${wsIdx + 1}`;
    const cells: LegacyCellModel[] = [];
    const mergedRanges: LegacyMergedRange[] = [];
    const tableEl = childElementsByLocal(wsEl, "Table")[0];

    if (tableEl) {
      let rowIdx = 0;
      for (const rowEl of childElementsByLocal(tableEl, "Row")) {
        const rowIndexAttr = getAttr(rowEl, "Index");
        if (rowIndexAttr) {
          const parsedRow = parseInt(rowIndexAttr, 10);
          if (Number.isFinite(parsedRow) && parsedRow >= 1) rowIdx = parsedRow - 1;
        }

        let colIdx = 0;
        for (const cellEl of childElementsByLocal(rowEl, "Cell")) {
          const colIndexAttr = getAttr(cellEl, "Index");
          if (colIndexAttr) {
            const parsedCol = parseInt(colIndexAttr, 10);
            if (Number.isFinite(parsedCol) && parsedCol >= 1) colIdx = parsedCol - 1;
          }

          const mergeAcross = Math.max(0, parseInt(getAttr(cellEl, "MergeAcross") ?? "0", 10) || 0);
          const mergeDown = Math.max(0, parseInt(getAttr(cellEl, "MergeDown") ?? "0", 10) || 0);
          if (mergeAcross > 0 || mergeDown > 0) {
            mergedRanges.push({
              startRow: rowIdx,
              startCol: colIdx,
              endRow: rowIdx + mergeDown,
              endCol: colIdx + mergeAcross,
            });
          }

          const rawFormula = getAttr(cellEl, "Formula");
          const formula = rawFormula ? convertR1C1ToA1Formula(rawFormula, rowIdx, colIdx) : null;
          const value = parseDataValue(cellEl);
          if (formula || value !== null) {
            cells.push({
              row: rowIdx,
              col: colIdx,
              value,
              ...(formula ? { formula } : {}),
            });
          }

          colIdx += 1 + mergeAcross;
        }

        rowIdx += 1;
      }
    }

    sheets.push({ name, cells, mergedRanges });
  });

  return {
    sourceFormat: "excel-xml-2003",
    sheets,
  };
}

/**
 * Converts an Excel 2003 Flat XML (SpreadsheetML) file into standard OOXML
 * `.xlsx` bytes (`PK\x03\x04`).
 */
export function convertExcelXml2003ToXlsxBytes(
  input: Uint8Array | string,
): Uint8Array {
  return buildXlsxBytesFromModel(parseExcelXml2003ToWorkbookModel(input));
}

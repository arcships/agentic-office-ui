import { strToU8, zipSync } from "fflate";
import { columnLabel } from "../core";

export type LegacyCellValue = string | number | boolean | null;

export interface LegacyCellModel {
  row: number; // 0-based
  col: number; // 0-based
  value?: LegacyCellValue;
  formula?: string | null;
  styleIndex?: number;
}

export interface LegacyMergedRange {
  startRow: number; // 0-based
  startCol: number; // 0-based
  endRow: number; // 0-based
  endCol: number; // 0-based
}

export interface LegacyEmbeddedImage {
  name: string;
  bytes: Uint8Array;
  mimeType: string;
  extension: string;
  anchorCol: number; // 0-based
  anchorRow: number; // 0-based
  widthPx?: number;
  heightPx?: number;
}

export interface LegacySheetModel {
  name: string;
  cells: LegacyCellModel[];
  mergedRanges?: LegacyMergedRange[];
  rightToLeft?: boolean;
  images?: LegacyEmbeddedImage[];
  rowHeightsPt?: Record<number, number>;
  colWidthsChars?: Record<number, number>;
}

export interface LegacyWorkbookModel {
  sheets: LegacySheetModel[];
  sourceFormat?: string;
}

const SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CONTENT_TYPES_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const XDR_NS = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
const A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main";
const EMU_PER_PX = 9525;

function escapeXml(value: string): string {
  return value
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&apos;");
}

/**
 * Strips XML 1.0 illegal control characters while preserving tab, LF, and CR.
 */
function sanitizeXmlText(value: string): string {
  let out = "";
  for (let i = 0; i < value.length; i += 1) {
    const code = value.charCodeAt(i);
    if (
      code === 0x09
      || code === 0x0a
      || code === 0x0d
      || (code >= 0x20 && code <= 0xd7ff)
      || (code >= 0xe000 && code <= 0xfffd)
    ) {
      out += value[i]!;
    }
  }
  return out;
}

function sanitizeSheetName(raw: string, used: Set<string>, fallbackIndex: number): string {
  const cleaned = raw
    .replace(/[\\/*?:\[\]]/g, " ")
    .replace(/^'+|'+$/g, "")
    .trim();
  const base = (cleaned || `Sheet${fallbackIndex + 1}`).slice(0, 31);
  let candidate = base;
  let counter = 2;
  while (used.has(candidate.toLowerCase())) {
    const suffix = ` (${counter})`;
    candidate = `${base.slice(0, 31 - suffix.length)}${suffix}`;
    counter += 1;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

function cellRef(row: number, col: number): string {
  return `${columnLabel(col)}${row + 1}`;
}

function buildMinimalStylesXml(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<styleSheet xmlns="${SPREADSHEET_NS}">`
    + `<fonts count="2">`
    + `<font><sz val="11"/><name val="Calibri"/></font>`
    + `<font><b/><sz val="11"/><name val="Calibri"/></font>`
    + `</fonts>`
    + `<fills count="2">`
    + `<fill><patternFill patternType="none"/></fill>`
    + `<fill><patternFill patternType="gray125"/></fill>`
    + `</fills>`
    + `<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>`
    + `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>`
    + `<cellXfs count="2">`
    + `<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>`
    + `<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" applyFont="1"/>`
    + `</cellXfs>`
    + `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>`
    + `</styleSheet>`;
}

/**
 * Builds a standards-compliant OOXML `.xlsx` archive (`PK\x03\x04`) from a
 * normalized {@link LegacyWorkbookModel}. Pure browser / Node safe with zero
 * external dependencies beyond `fflate`.
 */
export function buildXlsxBytesFromModel(model: LegacyWorkbookModel): Uint8Array {
  const sheets = model.sheets.length > 0
    ? model.sheets
    : [{ name: "Sheet1", cells: [] }];

  const archive: Record<string, Uint8Array> = {};
  const usedSheetNames = new Set<string>();
  const sheetNames: string[] = [];
  const mediaExtContentTypes = new Map<string, string>();
  const drawingParts: string[] = [];
  let mediaCounter = 0;

  sheets.forEach((sheet, sheetIdx) => {
    const sheetNum = sheetIdx + 1;
    const sheetName = sanitizeSheetName(sheet.name, usedSheetNames, sheetIdx);
    sheetNames.push(sheetName);

    const rowMap = new Map<number, LegacyCellModel[]>();
    let maxRow = 0;
    let maxCol = 0;
    let hasCells = false;

    for (const cell of sheet.cells) {
      if (cell.row < 0 || cell.col < 0) continue;
      hasCells = true;
      if (cell.row > maxRow) maxRow = cell.row;
      if (cell.col > maxCol) maxCol = cell.col;
      let list = rowMap.get(cell.row);
      if (!list) {
        list = [];
        rowMap.set(cell.row, list);
      }
      list.push(cell);
    }

    const merges = (sheet.mergedRanges ?? []).filter(
      (m) => m.endRow >= m.startRow && m.endCol >= m.startCol
        && (m.endRow > m.startRow || m.endCol > m.startCol),
    );
    for (const m of merges) {
      if (m.endRow > maxRow) maxRow = m.endRow;
      if (m.endCol > maxCol) maxCol = m.endCol;
    }

    const dimRef = hasCells || merges.length > 0 ? `A1:${cellRef(maxRow, maxCol)}` : "A1";

    const sortedRows = Array.from(rowMap.keys()).sort((a, b) => a - b);
    const rowsXml = sortedRows.map((rowIdx) => {
      const cells = (rowMap.get(rowIdx) ?? []).sort((a, b) => a.col - b.col);
      const height = sheet.rowHeightsPt?.[rowIdx];
      const htAttr = height && Number.isFinite(height) && height > 0
        ? ` ht="${height.toFixed(2)}" customHeight="1"`
        : "";
      const cellsXml = cells.map((cell) => {
        const ref = cellRef(cell.row, cell.col);
        const sAttr = cell.styleIndex ? ` s="${cell.styleIndex}"` : "";
        const rawFormula = typeof cell.formula === "string" && cell.formula.trim().length > 0
          ? sanitizeXmlText(cell.formula.trim().replace(/^=/, ""))
          : null;
        const val = cell.value;

        if (rawFormula) {
          if (typeof val === "number" && Number.isFinite(val)) {
            return `<c r="${ref}"${sAttr}><f>${escapeXml(rawFormula)}</f><v>${val}</v></c>`;
          }
          if (typeof val === "boolean") {
            return `<c r="${ref}" t="b"${sAttr}><f>${escapeXml(rawFormula)}</f><v>${val ? 1 : 0}</v></c>`;
          }
          if (typeof val === "string") {
            return `<c r="${ref}" t="str"${sAttr}><f>${escapeXml(rawFormula)}</f><v>${escapeXml(sanitizeXmlText(val))}</v></c>`;
          }
          return `<c r="${ref}"${sAttr}><f>${escapeXml(rawFormula)}</f></c>`;
        }

        if (val === null || val === undefined) {
          return sAttr ? `<c r="${ref}"${sAttr}/>` : "";
        }
        if (typeof val === "number" && Number.isFinite(val)) {
          return `<c r="${ref}"${sAttr}><v>${val}</v></c>`;
        }
        if (typeof val === "boolean") {
          return `<c r="${ref}" t="b"${sAttr}><v>${val ? 1 : 0}</v></c>`;
        }
        const text = sanitizeXmlText(String(val));
        const needsPreserve = /^\s|\s$|[\r\n\t]/.test(text);
        const spaceAttr = needsPreserve ? ` xml:space="preserve"` : "";
        return `<c r="${ref}" t="inlineStr"${sAttr}><is><t${spaceAttr}>${escapeXml(text)}</t></is></c>`;
      }).join("");
      return `<row r="${rowIdx + 1}"${htAttr}>${cellsXml}</row>`;
    }).join("");

    const colsEntries = sheet.colWidthsChars ? Object.entries(sheet.colWidthsChars) : [];
    const colsXml = colsEntries.length > 0
      ? `<cols>${colsEntries
        .map(([colStr, w]) => {
          const c = Number(colStr) + 1;
          return `<col min="${c}" max="${c}" width="${w.toFixed(2)}" customWidth="1"/>`;
        })
        .join("")}</cols>`
      : "";

    const mergeXml = merges.length > 0
      ? `<mergeCells count="${merges.length}">${merges
        .map((m) => `<mergeCell ref="${cellRef(m.startRow, m.startCol)}:${cellRef(m.endRow, m.endCol)}"/>`)
        .join("")}</mergeCells>`
      : "";

    let drawingTag = "";
    const images = sheet.images ?? [];
    if (images.length > 0) {
      const drawingPath = `xl/drawings/drawing${sheetNum}.xml`;
      const drawingRelsPath = `xl/drawings/_rels/drawing${sheetNum}.xml.rels`;
      drawingParts.push(`/${drawingPath}`);
      const anchors: string[] = [];
      const rels: string[] = [];

      images.forEach((img, imgIdx) => {
        mediaCounter += 1;
        const ext = img.extension.replace(/^\./, "").toLowerCase() || "png";
        const mediaPath = `xl/media/image${mediaCounter}.${ext}`;
        archive[mediaPath] = img.bytes;
        mediaExtContentTypes.set(ext, img.mimeType || "image/png");
        const rId = `rId${imgIdx + 1}`;
        rels.push(
          `<Relationship Id="${rId}" Type="${REL_NS}/image" Target="../media/image${mediaCounter}.${ext}"/>`,
        );
        const cx = Math.round(Math.max(16, img.widthPx ?? 120) * EMU_PER_PX);
        const cy = Math.round(Math.max(16, img.heightPx ?? 90) * EMU_PER_PX);
        anchors.push(
          `<xdr:oneCellAnchor>`
          + `<xdr:from><xdr:col>${Math.max(0, img.anchorCol)}</xdr:col><xdr:colOff>0</xdr:colOff>`
          + `<xdr:row>${Math.max(0, img.anchorRow)}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>`
          + `<xdr:ext cx="${cx}" cy="${cy}"/>`
          + `<xdr:pic>`
          + `<xdr:nvPicPr><xdr:cNvPr id="${imgIdx + 2}" name="${escapeXml(sanitizeXmlText(img.name || `Image ${imgIdx + 1}`))}"/>`
          + `<xdr:cNvPicPr/></xdr:nvPicPr>`
          + `<xdr:blipFill><a:blip r:embed="${rId}"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>`
          + `<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>`
          + `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr>`
          + `</xdr:pic><xdr:clientData/></xdr:oneCellAnchor>`,
        );
      });

      archive[drawingPath] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<xdr:wsDr xmlns:xdr="${XDR_NS}" xmlns:a="${A_NS}" xmlns:r="${REL_NS}">`
        + anchors.join("")
        + `</xdr:wsDr>`,
      );
      archive[drawingRelsPath] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="${PKG_REL_NS}">${rels.join("")}</Relationships>`,
      );
      archive[`xl/worksheets/_rels/sheet${sheetNum}.xml.rels`] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
        + `<Relationships xmlns="${PKG_REL_NS}">`
        + `<Relationship Id="rId1" Type="${REL_NS}/drawing" Target="../drawings/drawing${sheetNum}.xml"/>`
        + `</Relationships>`,
      );
      drawingTag = `<drawing r:id="rId1"/>`;
    }

    const rtlAttr = sheet.rightToLeft ? ` rightToLeft="1"` : "";
    const selectedAttr = sheetIdx === 0 ? ` tabSelected="1"` : "";
    const sheetXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
      + `<worksheet xmlns="${SPREADSHEET_NS}" xmlns:r="${REL_NS}">`
      + `<dimension ref="${dimRef}"/>`
      + `<sheetViews><sheetView${selectedAttr}${rtlAttr} workbookViewId="0"/></sheetViews>`
      + `<sheetFormatPr defaultRowHeight="15"/>`
      + colsXml
      + `<sheetData>${rowsXml}</sheetData>`
      + mergeXml
      + drawingTag
      + `</worksheet>`;
    archive[`xl/worksheets/sheet${sheetNum}.xml`] = strToU8(sheetXml);
  });

  archive["xl/styles.xml"] = strToU8(buildMinimalStylesXml());

  const wbSheetsXml = sheetNames
    .map((name, idx) => `<sheet name="${escapeXml(sanitizeXmlText(name))}" sheetId="${idx + 1}" r:id="rId${idx + 1}"/>`)
    .join("");
  archive["xl/workbook.xml"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<workbook xmlns="${SPREADSHEET_NS}" xmlns:r="${REL_NS}">`
    + `<sheets>${wbSheetsXml}</sheets>`
    + `</workbook>`,
  );

  const wbRelsXml = sheetNames
    .map((_, idx) => `<Relationship Id="rId${idx + 1}" Type="${REL_NS}/worksheet" Target="worksheets/sheet${idx + 1}.xml"/>`)
    .join("")
    + `<Relationship Id="rId${sheetNames.length + 1}" Type="${REL_NS}/styles" Target="styles.xml"/>`;
  archive["xl/_rels/workbook.xml.rels"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<Relationships xmlns="${PKG_REL_NS}">${wbRelsXml}</Relationships>`,
  );

  archive["_rels/.rels"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<Relationships xmlns="${PKG_REL_NS}">`
    + `<Relationship Id="rId1" Type="${REL_NS}/officeDocument" Target="xl/workbook.xml"/>`
    + `</Relationships>`,
  );

  const mediaDefaults = Array.from(mediaExtContentTypes.entries())
    .map(([ext, ct]) => `<Default Extension="${escapeXml(ext)}" ContentType="${escapeXml(ct)}"/>`)
    .join("");
  const sheetOverrides = sheetNames
    .map((_, idx) => `<Override PartName="/xl/worksheets/sheet${idx + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`)
    .join("");
  const drawingOverrides = drawingParts
    .map((path) => `<Override PartName="${path}" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`)
    .join("");
  archive["[Content_Types].xml"] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<Types xmlns="${CONTENT_TYPES_NS}">`
    + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
    + `<Default Extension="xml" ContentType="application/xml"/>`
    + mediaDefaults
    + `<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>`
    + `<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>`
    + sheetOverrides
    + drawingOverrides
    + `</Types>`,
  );

  return zipSync(archive, { level: 6 });
}

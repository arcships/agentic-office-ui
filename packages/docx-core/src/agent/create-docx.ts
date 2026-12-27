import { zipDocxArchive } from "../engine/zip-compress";
import { escapeXmlText } from "../engine/document-xml-patch";
import type { HeadingLevel, ParagraphAlignment } from "../engine/types";

const UTF8_ENCODER = new TextEncoder();

const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const CP_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const DC_NS = "http://purl.org/dc/elements/1.1/";
const DCTERMS_NS = "http://purl.org/dc/terms/";
const XSI_NS = "http://www.w3.org/2001/XMLSchema-instance";
const EP_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";

const DEFAULT_PAGE_WIDTH_TWIPS = 12240; // US Letter
const DEFAULT_PAGE_HEIGHT_TWIPS = 15840;
const DEFAULT_MARGIN_TWIPS = 1440; // 1 inch

export interface DocxCreateRunSpec {
  text: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  color?: string;
  highlight?: string;
  fontSizePt?: number;
  fontFamily?: string;
}

export interface DocxCreateParagraphSpec {
  text?: string;
  runs?: readonly DocxCreateRunSpec[];
  headingLevel?: HeadingLevel;
  styleId?: string;
  align?: ParagraphAlignment;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  code?: boolean;
  color?: string;
  fontSizePt?: number;
  fontFamily?: string;
  numbering?: { numId: number; ilvl: number };
  spaceBeforeTwips?: number;
  spaceAfterTwips?: number;
  lineTwips?: number;
  keepNext?: boolean;
  pageBreakBefore?: boolean;
  blockquote?: boolean;
  codeBlock?: boolean;
  borderBottom?: boolean;
}

export type DocxCreateTableCellInput =
  | string
  | DocxCreateParagraphSpec
  | {
      text?: string;
      runs?: readonly DocxCreateRunSpec[];
      paragraphs?: ReadonlyArray<string | DocxCreateParagraphSpec>;
      bold?: boolean;
      italic?: boolean;
      align?: ParagraphAlignment;
      fill?: string;
      widthTwips?: number;
      gridSpan?: number;
    };

export interface DocxCreateTableSpec {
  rows: ReadonlyArray<ReadonlyArray<DocxCreateTableCellInput>>;
  headerRow?: boolean;
  columnWidthsTwips?: readonly number[];
  widthTwips?: number;
}

export type DocxCreateBlockSpec =
  | ({ type: "paragraph" } & DocxCreateParagraphSpec)
  | ({ type: "table" } & DocxCreateTableSpec);

export interface DocxCreatePageSetupSpec {
  pageWidthTwips?: number;
  pageHeightTwips?: number;
  orientation?: "portrait" | "landscape";
  marginTopTwips?: number;
  marginBottomTwips?: number;
  marginLeftTwips?: number;
  marginRightTwips?: number;
  headerTwips?: number;
  footerTwips?: number;
  gutterTwips?: number;
  headerText?: string;
  footerText?: string;
}

export interface DocxCreateSectionSpec extends DocxCreatePageSetupSpec {
  paragraphs?: ReadonlyArray<string | DocxCreateParagraphSpec>;
  tables?: readonly DocxCreateTableSpec[];
  blocks?: readonly DocxCreateBlockSpec[];
}

export interface DocxCreateSpec extends DocxCreatePageSetupSpec {
  title?: string;
  author?: string;
  subject?: string;
  created?: string;
  paragraphs?: ReadonlyArray<string | DocxCreateParagraphSpec>;
  tables?: readonly DocxCreateTableSpec[];
  blocks?: readonly DocxCreateBlockSpec[];
  sections?: readonly DocxCreateSectionSpec[];
}

export interface DocxFromMarkdownOptions extends DocxCreatePageSetupSpec {
  title?: string;
  author?: string;
  subject?: string;
  created?: string;
}

function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, "&quot;");
}

function stripHash(color: string | undefined): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (!trimmed) return undefined;
  return trimmed.startsWith("#") ? trimmed.slice(1) : trimmed;
}

function serializeCreateRunRPr(run: DocxCreateRunSpec): string {
  const parts: string[] = [];
  if (run.code) {
    const font = run.fontFamily ?? "Consolas";
    parts.push(
      `<w:rFonts w:ascii="${escapeXmlAttr(font)}" w:hAnsi="${escapeXmlAttr(font)}" w:eastAsia="${escapeXmlAttr(font)}" w:cs="${escapeXmlAttr(font)}"/>`,
    );
  } else if (run.fontFamily) {
    parts.push(
      `<w:rFonts w:ascii="${escapeXmlAttr(run.fontFamily)}" w:hAnsi="${escapeXmlAttr(run.fontFamily)}" w:eastAsia="${escapeXmlAttr(run.fontFamily)}" w:cs="${escapeXmlAttr(run.fontFamily)}"/>`,
    );
  }
  if (run.bold === true) parts.push("<w:b/>");
  if (run.italic === true) parts.push("<w:i/>");
  if (run.strike === true) parts.push("<w:strike/>");
  const color = stripHash(run.color);
  if (color) parts.push(`<w:color w:val="${escapeXmlAttr(color)}"/>`);
  if (typeof run.fontSizePt === "number" && Number.isFinite(run.fontSizePt) && run.fontSizePt > 0) {
    const halfPts = Math.round(run.fontSizePt * 2);
    parts.push(`<w:sz w:val="${halfPts}"/>`);
    parts.push(`<w:szCs w:val="${halfPts}"/>`);
  } else if (run.code) {
    parts.push('<w:sz w:val="20"/>');
    parts.push('<w:szCs w:val="20"/>');
  }
  if (run.highlight) {
    parts.push(`<w:highlight w:val="${escapeXmlAttr(run.highlight)}"/>`);
  }
  if (run.underline === true) {
    parts.push('<w:u w:val="single"/>');
  }
  if (run.code) {
    parts.push('<w:shd w:val="clear" w:color="auto" w:fill="F1F5F9"/>');
  }
  return parts.length > 0 ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

function serializeCreateRunXml(run: DocxCreateRunSpec): string {
  const rPr = serializeCreateRunRPr(run);
  const text = run.text;
  if (!text) return "";
  const segments = text.split(/(\t|\n)/);
  const inner: string[] = [];
  for (const segment of segments) {
    if (!segment) continue;
    if (segment === "\t") inner.push("<w:tab/>");
    else if (segment === "\n") inner.push("<w:br/>");
    else inner.push(`<w:t xml:space="preserve">${escapeXmlText(segment)}</w:t>`);
  }
  return `<w:r>${rPr}${inner.join("")}</w:r>`;
}

function normalizeParagraphSpec(
  input: string | DocxCreateParagraphSpec,
): DocxCreateParagraphSpec {
  return typeof input === "string" ? { text: input } : input;
}

function serializeParagraphXml(
  spec: DocxCreateParagraphSpec,
  sectionBreakXml?: string,
): string {
  const pPrParts: string[] = [];
  const styleId =
    spec.styleId ??
    (spec.headingLevel !== undefined
      ? `Heading${Math.max(1, Math.min(6, Math.round(spec.headingLevel)))}`
      : spec.numbering
        ? "ListParagraph"
        : undefined);
  if (styleId) {
    pPrParts.push(`<w:pStyle w:val="${escapeXmlAttr(styleId)}"/>`);
  }
  if (spec.keepNext) pPrParts.push("<w:keepNext/>");
  if (spec.pageBreakBefore) pPrParts.push("<w:pageBreakBefore/>");
  if (spec.numbering) {
    pPrParts.push(
      `<w:numPr><w:ilvl w:val="${Math.max(0, Math.round(spec.numbering.ilvl))}"/><w:numId w:val="${Math.max(1, Math.round(spec.numbering.numId))}"/></w:numPr>`,
    );
  }
  if (spec.blockquote || spec.borderBottom) {
    const borders: string[] = [];
    if (spec.blockquote) {
      borders.push('<w:left w:val="single" w:sz="18" w:space="8" w:color="94A3B8"/>');
    }
    if (spec.borderBottom) {
      borders.push('<w:bottom w:val="single" w:sz="6" w:space="4" w:color="CBD5E1"/>');
    }
    pPrParts.push(`<w:pBdr>${borders.join("")}</w:pBdr>`);
  }
  if (spec.codeBlock) {
    pPrParts.push('<w:shd w:val="clear" w:color="auto" w:fill="F8FAFC"/>');
  }
  if (
    spec.spaceBeforeTwips !== undefined ||
    spec.spaceAfterTwips !== undefined ||
    spec.lineTwips !== undefined
  ) {
    const attrs: string[] = [];
    if (spec.spaceBeforeTwips !== undefined) {
      attrs.push(`w:before="${Math.round(spec.spaceBeforeTwips)}"`);
    }
    if (spec.spaceAfterTwips !== undefined) {
      attrs.push(`w:after="${Math.round(spec.spaceAfterTwips)}"`);
    }
    if (spec.lineTwips !== undefined) {
      attrs.push(`w:line="${Math.round(spec.lineTwips)}" w:lineRule="auto"`);
    }
    if (attrs.length > 0) pPrParts.push(`<w:spacing ${attrs.join(" ")}/>`);
  }
  if (spec.blockquote) {
    pPrParts.push('<w:ind w:left="480"/>');
  }
  if (spec.align) {
    pPrParts.push(`<w:jc w:val="${escapeXmlAttr(spec.align)}"/>`);
  }
  if (spec.headingLevel !== undefined) {
    pPrParts.push(`<w:outlineLvl w:val="${Math.max(0, Math.min(5, Math.round(spec.headingLevel) - 1))}"/>`);
  }
  if (sectionBreakXml) {
    pPrParts.push(sectionBreakXml);
  }
  const pPr = pPrParts.length > 0 ? `<w:pPr>${pPrParts.join("")}</w:pPr>` : "";

  let runsXml = "";
  if (spec.runs && spec.runs.length > 0) {
    runsXml = spec.runs.map((run) => serializeCreateRunXml(run)).join("");
  } else if (typeof spec.text === "string" && spec.text.length > 0) {
    runsXml = serializeCreateRunXml({
      text: spec.text,
      bold: spec.bold,
      italic: spec.italic,
      underline: spec.underline,
      strike: spec.strike,
      code: spec.code ?? spec.codeBlock,
      color: spec.color ?? (spec.blockquote ? "475569" : undefined),
      fontSizePt: spec.fontSizePt,
      fontFamily: spec.fontFamily,
    });
  }

  return `<w:p>${pPr}${runsXml}</w:p>`;
}

function resolvePageGeometry(setup: DocxCreatePageSetupSpec): {
  widthTwips: number;
  heightTwips: number;
  orientation: "portrait" | "landscape";
  marginTop: number;
  marginBottom: number;
  marginLeft: number;
  marginRight: number;
  headerTwips: number;
  footerTwips: number;
  gutterTwips: number;
} {
  let widthTwips =
    typeof setup.pageWidthTwips === "number" && Number.isFinite(setup.pageWidthTwips)
      ? Math.max(720, Math.round(setup.pageWidthTwips))
      : DEFAULT_PAGE_WIDTH_TWIPS;
  let heightTwips =
    typeof setup.pageHeightTwips === "number" && Number.isFinite(setup.pageHeightTwips)
      ? Math.max(720, Math.round(setup.pageHeightTwips))
      : DEFAULT_PAGE_HEIGHT_TWIPS;
  const orientation: "portrait" | "landscape" =
    setup.orientation === "landscape"
      ? "landscape"
      : setup.orientation === "portrait"
        ? "portrait"
        : widthTwips > heightTwips
          ? "landscape"
          : "portrait";
  if (orientation === "landscape" && widthTwips < heightTwips) {
    const tmp = widthTwips;
    widthTwips = heightTwips;
    heightTwips = tmp;
  } else if (orientation === "portrait" && widthTwips > heightTwips) {
    const tmp = widthTwips;
    widthTwips = heightTwips;
    heightTwips = tmp;
  }
  return {
    widthTwips,
    heightTwips,
    orientation,
    marginTop: setup.marginTopTwips !== undefined ? Math.max(0, Math.round(setup.marginTopTwips)) : DEFAULT_MARGIN_TWIPS,
    marginBottom: setup.marginBottomTwips !== undefined ? Math.max(0, Math.round(setup.marginBottomTwips)) : DEFAULT_MARGIN_TWIPS,
    marginLeft: setup.marginLeftTwips !== undefined ? Math.max(0, Math.round(setup.marginLeftTwips)) : DEFAULT_MARGIN_TWIPS,
    marginRight: setup.marginRightTwips !== undefined ? Math.max(0, Math.round(setup.marginRightTwips)) : DEFAULT_MARGIN_TWIPS,
    headerTwips: setup.headerTwips !== undefined ? Math.max(0, Math.round(setup.headerTwips)) : 708,
    footerTwips: setup.footerTwips !== undefined ? Math.max(0, Math.round(setup.footerTwips)) : 708,
    gutterTwips: setup.gutterTwips !== undefined ? Math.max(0, Math.round(setup.gutterTwips)) : 0,
  };
}

function serializeSectPrXml(
  setup: DocxCreatePageSetupSpec,
  refs: { headerRelId?: string; footerRelId?: string } = {},
): string {
  const g = resolvePageGeometry(setup);
  const parts: string[] = [];
  if (refs.headerRelId) {
    parts.push(`<w:headerReference w:type="default" r:id="${escapeXmlAttr(refs.headerRelId)}"/>`);
  }
  if (refs.footerRelId) {
    parts.push(`<w:footerReference w:type="default" r:id="${escapeXmlAttr(refs.footerRelId)}"/>`);
  }
  const orientAttr = g.orientation === "landscape" ? ' w:orient="landscape"' : "";
  parts.push(`<w:pgSz w:w="${g.widthTwips}" w:h="${g.heightTwips}"${orientAttr}/>`);
  parts.push(
    `<w:pgMar w:top="${g.marginTop}" w:right="${g.marginRight}" w:bottom="${g.marginBottom}" w:left="${g.marginLeft}" w:header="${g.headerTwips}" w:footer="${g.footerTwips}" w:gutter="${g.gutterTwips}"/>`,
  );
  parts.push('<w:cols w:space="720"/>');
  return `<w:sectPr>${parts.join("")}</w:sectPr>`;
}

function serializeTableXml(spec: DocxCreateTableSpec, availableWidthTwips: number): string {
  const rows = spec.rows;
  if (!rows || rows.length === 0) return "";
  const colCount = rows.reduce((max, row) => {
    const rowCols = row.reduce((sum, cell) => {
      if (cell && typeof cell === "object" && "gridSpan" in cell && typeof cell.gridSpan === "number") {
        return sum + Math.max(1, Math.round(cell.gridSpan));
      }
      return sum + 1;
    }, 0);
    return Math.max(max, rowCols);
  }, 1);

  const tableWidth =
    typeof spec.widthTwips === "number" && Number.isFinite(spec.widthTwips) && spec.widthTwips > 0
      ? Math.round(spec.widthTwips)
      : Math.max(1440, availableWidthTwips);
  const defaultColWidth = Math.max(720, Math.floor(tableWidth / colCount));
  const colWidths = Array.from({ length: colCount }, (_, i) => {
    const custom = spec.columnWidthsTwips?.[i];
    return typeof custom === "number" && Number.isFinite(custom) && custom > 0
      ? Math.round(custom)
      : defaultColWidth;
  });

  const tblPr =
    `<w:tblPr>` +
    `<w:tblStyle w:val="TableGrid"/>` +
    `<w:tblW w:w="${colWidths.reduce((a, b) => a + b, 0)}" w:type="dxa"/>` +
    `<w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `</w:tblBorders>` +
    `</w:tblPr>`;

  const tblGrid = `<w:tblGrid>${colWidths.map((w) => `<w:gridCol w:w="${w}"/>`).join("")}</w:tblGrid>`;

  const rowsXml = rows
    .map((row, rowIndex) => {
      const isHeader = spec.headerRow === true && rowIndex === 0;
      const trPr = isHeader ? "<w:trPr><w:tblHeader/></w:trPr>" : "";
      let colCursor = 0;
      const cellsXml = row
        .map((cell) => {
          const isObj = cell !== null && typeof cell === "object";
          const gridSpan =
            isObj && "gridSpan" in cell && typeof cell.gridSpan === "number"
              ? Math.max(1, Math.round(cell.gridSpan))
              : 1;
          const cellWidth =
            isObj && "widthTwips" in cell && typeof cell.widthTwips === "number"
              ? Math.round(cell.widthTwips)
              : colWidths
                  .slice(colCursor, colCursor + gridSpan)
                  .reduce((a, b) => a + b, 0) || defaultColWidth;
          colCursor += gridSpan;

          const fill =
            isObj && "fill" in cell && typeof cell.fill === "string"
              ? stripHash(cell.fill)
              : isHeader
                ? "F1F5F9"
                : undefined;

          const tcPrParts = [`<w:tcW w:w="${cellWidth}" w:type="dxa"/>`];
          if (gridSpan > 1) tcPrParts.push(`<w:gridSpan w:val="${gridSpan}"/>`);
          if (fill) {
            tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(fill)}"/>`);
          }
          const tcPr = `<w:tcPr>${tcPrParts.join("")}</w:tcPr>`;

          let paragraphsXml = "";
          if (typeof cell === "string") {
            paragraphsXml = serializeParagraphXml({ text: cell, bold: isHeader });
          } else if ("paragraphs" in cell && Array.isArray(cell.paragraphs) && cell.paragraphs.length > 0) {
            paragraphsXml = cell.paragraphs
              .map((p) => {
                const norm = normalizeParagraphSpec(p);
                return serializeParagraphXml(isHeader ? { ...norm, bold: norm.bold ?? true } : norm);
              })
              .join("");
          } else {
            const pSpec = cell as DocxCreateParagraphSpec;
            const runs = pSpec.runs?.map((r) => (isHeader ? { ...r, bold: r.bold ?? true } : r));
            paragraphsXml = serializeParagraphXml({
              ...pSpec,
              ...(runs ? { runs } : {}),
              bold: isHeader ? (pSpec.bold ?? true) : pSpec.bold,
            });
          }
          return `<w:tc>${tcPr}${paragraphsXml || "<w:p/>"}</w:tc>`;
        })
        .join("");
      return `<w:tr>${trPr}${cellsXml}</w:tr>`;
    })
    .join("");

  return `<w:tbl>${tblPr}${tblGrid}${rowsXml}</w:tbl>`;
}

function buildStylesXml(): string {
  const headingDefs: Array<{ level: number; sizeHalfPt: number; before: number; after: number; color: string }> = [
    { level: 1, sizeHalfPt: 36, before: 280, after: 120, color: "1F4E79" },
    { level: 2, sizeHalfPt: 30, before: 240, after: 100, color: "2E5C8A" },
    { level: 3, sizeHalfPt: 26, before: 200, after: 80, color: "1E293B" },
    { level: 4, sizeHalfPt: 24, before: 160, after: 60, color: "334155" },
    { level: 5, sizeHalfPt: 22, before: 120, after: 60, color: "475569" },
    { level: 6, sizeHalfPt: 20, before: 120, after: 40, color: "64748B" },
  ];
  const headingsXml = headingDefs
    .map(
      (h) =>
        `<w:style w:type="paragraph" w:styleId="Heading${h.level}">` +
        `<w:name w:val="heading ${h.level}"/>` +
        `<w:basedOn w:val="Normal"/>` +
        `<w:next w:val="Normal"/>` +
        `<w:pPr><w:keepNext/><w:spacing w:before="${h.before}" w:after="${h.after}"/><w:outlineLvl w:val="${h.level - 1}"/></w:pPr>` +
        `<w:rPr><w:b/><w:color w:val="${h.color}"/><w:sz w:val="${h.sizeHalfPt}"/><w:szCs w:val="${h.sizeHalfPt}"/></w:rPr>` +
        `</w:style>`,
    )
    .join("");

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${WORD_NS}">` +
    `<w:docDefaults>` +
    `<w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="Microsoft YaHei" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>` +
    `<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault>` +
    `</w:docDefaults>` +
    `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>` +
    headingsXml +
    `<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:pPr><w:ind w:left="720"/><w:contextualSpacing/></w:pPr></w:style>` +
    `<w:style w:type="table" w:default="1" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:tblPr><w:tblBorders>` +
    `<w:top w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:left w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:bottom w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:right w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:insideH w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `<w:insideV w:val="single" w:sz="4" w:space="0" w:color="BFBFBF"/>` +
    `</w:tblBorders></w:tblPr></w:style>` +
    `</w:styles>`
  );
}

function buildFontTableXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:fonts xmlns:w="${WORD_NS}">` +
    `<w:font w:name="Calibri"/>` +
    `<w:font w:name="Microsoft YaHei"/>` +
    `<w:font w:name="Consolas"/>` +
    `</w:fonts>`
  );
}

function buildSettingsXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:settings xmlns:w="${WORD_NS}">` +
    `<w:zoom w:percent="100"/>` +
    `<w:defaultTabStop w:val="720"/>` +
    `<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>` +
    `</w:settings>`
  );
}

function buildNumberingXml(): string {
  const levels = (numFmt: "bullet" | "decimal", lvlText: (i: number) => string): string =>
    Array.from({ length: 4 }, (_, i) => {
      const left = 720 * (i + 1);
      return (
        `<w:lvl w:ilvl="${i}">` +
        `<w:start w:val="1"/>` +
        `<w:numFmt w:val="${numFmt}"/>` +
        `<w:lvlText w:val="${escapeXmlAttr(lvlText(i))}"/>` +
        `<w:lvlJc w:val="left"/>` +
        `<w:pPr><w:ind w:left="${left}" w:hanging="360"/></w:pPr>` +
        `</w:lvl>`
      );
    }).join("");

  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:numbering xmlns:w="${WORD_NS}">` +
    `<w:abstractNum w:abstractNumId="0">${levels("bullet", (i) => (i % 2 === 0 ? "•" : "◦"))}</w:abstractNum>` +
    `<w:abstractNum w:abstractNumId="1">${levels("decimal", (i) => `%${i + 1}.`)}</w:abstractNum>` +
    `<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>` +
    `<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>` +
    `</w:numbering>`
  );
}

function buildCorePropsXml(spec: DocxCreateSpec): string {
  const iso = spec.created ?? new Date().toISOString();
  const title = spec.title ?? "Document";
  const author = spec.author ?? "Arcships Office Agent";
  const subject = spec.subject ? `<dc:subject>${escapeXmlText(spec.subject)}</dc:subject>` : "";
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<cp:coreProperties xmlns:cp="${CP_NS}" xmlns:dc="${DC_NS}" xmlns:dcterms="${DCTERMS_NS}" xmlns:xsi="${XSI_NS}">` +
    `<dc:title>${escapeXmlText(title)}</dc:title>` +
    subject +
    `<dc:creator>${escapeXmlText(author)}</dc:creator>` +
    `<dcterms:created xsi:type="dcterms:W3CDTF">${escapeXmlText(iso)}</dcterms:created>` +
    `<dcterms:modified xsi:type="dcterms:W3CDTF">${escapeXmlText(iso)}</dcterms:modified>` +
    `</cp:coreProperties>`
  );
}

function buildAppPropsXml(): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Properties xmlns="${EP_NS}">` +
    `<Application>ArcshipsOfficeAgent</Application>` +
    `<AppVersion>1.0000</AppVersion>` +
    `</Properties>`
  );
}

function sectionBlocks(section: DocxCreateSectionSpec): DocxCreateBlockSpec[] {
  if (section.blocks && section.blocks.length > 0) {
    return [...section.blocks];
  }
  const blocks: DocxCreateBlockSpec[] = [];
  for (const p of section.paragraphs ?? []) {
    blocks.push({ type: "paragraph", ...normalizeParagraphSpec(p) });
  }
  for (const tbl of section.tables ?? []) {
    blocks.push({ type: "table", ...tbl });
  }
  return blocks;
}

/**
 * Create a valid minimal OOXML `.docx` archive from blank or a structured spec.
 * Pure JS (zero Node builtins, zero WASM, zero Vue). Opens cleanly in MS Word
 * 16.0 with zero repair dialogs.
 */
export function createDocxDocument(spec: DocxCreateSpec = {}): Uint8Array {
  const sections: DocxCreateSectionSpec[] =
    spec.sections && spec.sections.length > 0
      ? [...spec.sections]
      : [
          {
            paragraphs: spec.paragraphs,
            tables: spec.tables,
            blocks: spec.blocks,
            pageWidthTwips: spec.pageWidthTwips,
            pageHeightTwips: spec.pageHeightTwips,
            orientation: spec.orientation,
            marginTopTwips: spec.marginTopTwips,
            marginBottomTwips: spec.marginBottomTwips,
            marginLeftTwips: spec.marginLeftTwips,
            marginRightTwips: spec.marginRightTwips,
            headerTwips: spec.headerTwips,
            footerTwips: spec.footerTwips,
            gutterTwips: spec.gutterTwips,
            headerText: spec.headerText,
            footerText: spec.footerText,
          },
        ];

  let usesNumbering = false;
  const bodyParts: string[] = [];
  const extraParts: Record<string, string> = {};
  const extraRels: Array<{ id: string; type: string; target: string }> = [];
  const extraOverrides: Array<{ partName: string; contentType: string }> = [];
  let nextRelId = 4; // rId1=styles, rId2=settings, rId3=fontTable
  let headerCounter = 0;
  let footerCounter = 0;

  sections.forEach((section, secIndex) => {
    const g = resolvePageGeometry(section);
    const availableWidth = Math.max(1440, g.widthTwips - g.marginLeft - g.marginRight);
    const isLast = secIndex === sections.length - 1;
    const refs: { headerRelId?: string; footerRelId?: string } = {};

    if (typeof section.headerText === "string") {
      headerCounter += 1;
      const partName = `word/header${headerCounter}.xml`;
      const relId = `rId${nextRelId++}`;
      refs.headerRelId = relId;
      extraParts[partName] =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:hdr xmlns:w="${WORD_NS}">${serializeParagraphXml({ text: section.headerText, align: "right" })}</w:hdr>`;
      extraRels.push({
        id: relId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header",
        target: `header${headerCounter}.xml`,
      });
      extraOverrides.push({
        partName: `/${partName}`,
        contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
      });
    }
    if (typeof section.footerText === "string") {
      footerCounter += 1;
      const partName = `word/footer${footerCounter}.xml`;
      const relId = `rId${nextRelId++}`;
      refs.footerRelId = relId;
      extraParts[partName] =
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<w:ftr xmlns:w="${WORD_NS}">${serializeParagraphXml({ text: section.footerText, align: "center" })}</w:ftr>`;
      extraRels.push({
        id: relId,
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer",
        target: `footer${footerCounter}.xml`,
      });
      extraOverrides.push({
        partName: `/${partName}`,
        contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml",
      });
    }

    const blocks = sectionBlocks(section);
    if (blocks.length === 0) {
      blocks.push({ type: "paragraph", text: "" });
    }
    for (const block of blocks) {
      if (block.type === "paragraph" && block.numbering) {
        usesNumbering = true;
      }
    }

    const sectPrXml = serializeSectPrXml(section, refs);
    if (isLast) {
      for (const block of blocks) {
        bodyParts.push(
          block.type === "paragraph"
            ? serializeParagraphXml(block)
            : serializeTableXml(block, availableWidth),
        );
      }
      // OOXML requires a paragraph in the body (never ending directly on a table without trailing p).
      if (blocks[blocks.length - 1]?.type === "table") {
        bodyParts.push("<w:p/>");
      }
      bodyParts.push(sectPrXml);
    } else {
      // Mid-document section break sits inside the final paragraph's <w:pPr>.
      let lastParagraphIdx = -1;
      for (let i = blocks.length - 1; i >= 0; i -= 1) {
        if (blocks[i]!.type === "paragraph") {
          lastParagraphIdx = i;
          break;
        }
      }
      blocks.forEach((block, idx) => {
        if (block.type === "paragraph") {
          bodyParts.push(
            serializeParagraphXml(block, idx === lastParagraphIdx ? sectPrXml : undefined),
          );
        } else {
          bodyParts.push(serializeTableXml(block, availableWidth));
        }
      });
      if (lastParagraphIdx < 0) {
        bodyParts.push(serializeParagraphXml({ text: "" }, sectPrXml));
      }
    }
  });

  if (usesNumbering) {
    const relId = `rId${nextRelId++}`;
    extraParts["word/numbering.xml"] = buildNumberingXml();
    extraRels.push({
      id: relId,
      type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering",
      target: "numbering.xml",
    });
    extraOverrides.push({
      partName: "/word/numbering.xml",
      contentType: "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml",
    });
  }

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${WORD_NS}" xmlns:r="${REL_NS}">` +
    `<w:body>${bodyParts.join("")}</w:body>` +
    `</w:document>`;

  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${PKG_REL_NS}">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable" Target="fontTable.xml"/>` +
    extraRels
      .map(
        (rel) =>
          `<Relationship Id="${escapeXmlAttr(rel.id)}" Type="${escapeXmlAttr(rel.type)}" Target="${escapeXmlAttr(rel.target)}"/>`,
      )
      .join("") +
    `</Relationships>`;

  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="${PKG_REL_NS}">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>` +
    `<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>` +
    `</Relationships>`;

  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="${CT_NS}">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>` +
    `<Override PartName="/word/fontTable.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"/>` +
    extraOverrides
      .map(
        (o) =>
          `<Override PartName="${escapeXmlAttr(o.partName)}" ContentType="${escapeXmlAttr(o.contentType)}"/>`,
      )
      .join("") +
    `<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>` +
    `<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>` +
    `</Types>`;

  const archive: Record<string, Uint8Array> = {
    "[Content_Types].xml": UTF8_ENCODER.encode(contentTypesXml),
    "_rels/.rels": UTF8_ENCODER.encode(rootRelsXml),
    "word/_rels/document.xml.rels": UTF8_ENCODER.encode(docRelsXml),
    "word/document.xml": UTF8_ENCODER.encode(documentXml),
    "word/styles.xml": UTF8_ENCODER.encode(buildStylesXml()),
    "word/settings.xml": UTF8_ENCODER.encode(buildSettingsXml()),
    "word/fontTable.xml": UTF8_ENCODER.encode(buildFontTableXml()),
    "docProps/core.xml": UTF8_ENCODER.encode(buildCorePropsXml(spec)),
    "docProps/app.xml": UTF8_ENCODER.encode(buildAppPropsXml()),
  };
  for (const [partName, content] of Object.entries(extraParts)) {
    archive[partName] = UTF8_ENCODER.encode(content);
  }

  return zipDocxArchive(archive);
}

// ── Markdown parser ───────────────────────────────────────────────────────────

function parseInlineMarkdown(
  input: string,
  inherited: Omit<DocxCreateRunSpec, "text"> = {},
): DocxCreateRunSpec[] {
  const runs: DocxCreateRunSpec[] = [];
  const pushText = (text: string, style: Omit<DocxCreateRunSpec, "text">): void => {
    if (!text) return;
    const prev = runs[runs.length - 1];
    if (
      prev &&
      prev.bold === style.bold &&
      prev.italic === style.italic &&
      prev.code === style.code &&
      prev.strike === style.strike &&
      prev.underline === style.underline
    ) {
      prev.text += text;
      return;
    }
    runs.push({ text, ...style });
  };

  let i = 0;
  while (i < input.length) {
    // Inline code: `code`
    if (input[i] === "`") {
      const end = input.indexOf("`", i + 1);
      if (end > i + 1) {
        pushText(input.slice(i + 1, end), { ...inherited, code: true });
        i = end + 1;
        continue;
      }
    }
    // Bold + italic: ***text*** or ___text___
    if (input.startsWith("***", i) || input.startsWith("___", i)) {
      const marker = input.slice(i, i + 3);
      const end = input.indexOf(marker, i + 3);
      if (end > i + 3) {
        runs.push(...parseInlineMarkdown(input.slice(i + 3, end), { ...inherited, bold: true, italic: true }));
        i = end + 3;
        continue;
      }
    }
    // Bold: **text** or __text__
    if (input.startsWith("**", i) || input.startsWith("__", i)) {
      const marker = input.slice(i, i + 2);
      const end = input.indexOf(marker, i + 2);
      if (end > i + 2) {
        runs.push(...parseInlineMarkdown(input.slice(i + 2, end), { ...inherited, bold: true }));
        i = end + 2;
        continue;
      }
    }
    // Strikethrough: ~~text~~
    if (input.startsWith("~~", i)) {
      const end = input.indexOf("~~", i + 2);
      if (end > i + 2) {
        runs.push(...parseInlineMarkdown(input.slice(i + 2, end), { ...inherited, strike: true }));
        i = end + 2;
        continue;
      }
    }
    // Italic: *text* or _text_
    if ((input[i] === "*" || input[i] === "_") && input[i + 1] !== " ") {
      const marker = input[i]!;
      const end = input.indexOf(marker, i + 1);
      if (end > i + 1 && input[end - 1] !== " ") {
        runs.push(...parseInlineMarkdown(input.slice(i + 1, end), { ...inherited, italic: true }));
        i = end + 1;
        continue;
      }
    }
    // Backslash escape
    if (input[i] === "\\" && i + 1 < input.length) {
      pushText(input[i + 1]!, inherited);
      i += 2;
      continue;
    }
    pushText(input[i]!, inherited);
    i += 1;
  }

  return runs.length > 0 ? runs : [{ text: "", ...inherited }];
}

function splitMarkdownTableRow(line: string): string[] {
  let trimmed = line.trim();
  if (trimmed.startsWith("|")) trimmed = trimmed.slice(1);
  if (trimmed.endsWith("|")) trimmed = trimmed.slice(0, -1);
  const cells: string[] = [];
  let current = "";
  for (let i = 0; i < trimmed.length; i += 1) {
    if (trimmed[i] === "\\" && trimmed[i + 1] === "|") {
      current += "|";
      i += 1;
    } else if (trimmed[i] === "|") {
      cells.push(current.trim());
      current = "";
    } else {
      current += trimmed[i]!;
    }
  }
  cells.push(current.trim());
  return cells;
}

function isTableSeparatorRow(line: string): boolean {
  const trimmed = line.trim();
  if (!trimmed.includes("|") && !trimmed.includes("-")) return false;
  const cells = splitMarkdownTableRow(trimmed);
  return cells.length > 0 && cells.every((c) => /^:?-{2,}:?$/.test(c));
}

function isBlockStarter(line: string, nextLine: string | undefined): boolean {
  if (/^#{1,6}\s+/.test(line)) return true;
  if (/^```/.test(line)) return true;
  if (/^\s*[-*+]\s+/.test(line)) return true;
  if (/^\s*\d+\.\s+/.test(line)) return true;
  if (/^>\s?/.test(line)) return true;
  if (/^(?:---+|\*\*\*+|___+)\s*$/.test(line.trim())) return true;
  if (line.includes("|") && nextLine !== undefined && isTableSeparatorRow(nextLine)) return true;
  return false;
}

/**
 * Parse Markdown (headings `#`–`######`, paragraphs with `**bold**` / `*italic*`
 * / `` `code` `` / `~~strike~~`, bullet & numbered lists, GFM tables, fenced
 * code blocks, blockquotes, and horizontal rules) and emit valid OOXML `.docx`
 * bytes.
 */
export function createDocxFromMarkdown(
  markdown: string,
  options: DocxFromMarkdownOptions = {},
): Uint8Array {
  const lines = markdown.replace(/\r\n?/g, "\n").split("\n");
  const blocks: DocxCreateBlockSpec[] = [];
  let inferredTitle = options.title;

  let i = 0;
  while (i < lines.length) {
    const line = lines[i]!;
    const nextLine = lines[i + 1];

    if (line.trim() === "") {
      i += 1;
      continue;
    }

    // Fenced code block
    const fenceMatch = /^```(\w*)\s*$/.exec(line.trim());
    if (fenceMatch) {
      i += 1;
      const codeLines: string[] = [];
      while (i < lines.length && !/^```\s*$/.test(lines[i]!.trim())) {
        codeLines.push(lines[i]!);
        i += 1;
      }
      if (i < lines.length) i += 1;
      blocks.push({
        type: "paragraph",
        text: codeLines.join("\n"),
        codeBlock: true,
        spaceBeforeTwips: 60,
        spaceAfterTwips: 120,
      });
      continue;
    }

    // ATX Heading
    const headingMatch = /^(#{1,6})\s+(.+?)\s*#*\s*$/.exec(line);
    if (headingMatch) {
      const level = headingMatch[1]!.length as HeadingLevel;
      const content = headingMatch[2]!;
      if (!inferredTitle && level === 1) {
        inferredTitle = content.replace(/[*_`~]/g, "").trim();
      }
      blocks.push({
        type: "paragraph",
        headingLevel: level,
        runs: parseInlineMarkdown(content),
      });
      i += 1;
      continue;
    }

    // Horizontal rule
    if (/^(?:---+|\*\*\*+|___+)\s*$/.test(line.trim())) {
      blocks.push({
        type: "paragraph",
        text: "",
        borderBottom: true,
        spaceBeforeTwips: 80,
        spaceAfterTwips: 80,
      });
      i += 1;
      continue;
    }

    // GFM Markdown table
    if (line.includes("|") && nextLine !== undefined && isTableSeparatorRow(nextLine)) {
      const headerCells = splitMarkdownTableRow(line);
      const dataRows: string[][] = [];
      i += 2; // skip header + separator
      while (i < lines.length && lines[i]!.trim() !== "" && lines[i]!.includes("|")) {
        dataRows.push(splitMarkdownTableRow(lines[i]!));
        i += 1;
      }
      const colCount = Math.max(
        headerCells.length,
        ...dataRows.map((r) => r.length),
      );
      const normalizeRow = (cells: string[], isHeader: boolean): DocxCreateTableCellInput[] =>
        Array.from({ length: colCount }, (_, colIdx) => ({
          runs: parseInlineMarkdown(cells[colIdx] ?? "", isHeader ? { bold: true } : {}),
        }));
      blocks.push({
        type: "table",
        headerRow: true,
        rows: [
          normalizeRow(headerCells, true),
          ...dataRows.map((r) => normalizeRow(r, false)),
        ],
      });
      continue;
    }

    // Bullet list item
    const bulletMatch = /^(\s*)[-*+]\s+(.*)$/.exec(line);
    if (bulletMatch) {
      const ilvl = Math.min(3, Math.floor(bulletMatch[1]!.length / 2));
      blocks.push({
        type: "paragraph",
        numbering: { numId: 1, ilvl },
        runs: parseInlineMarkdown(bulletMatch[2]!),
        spaceAfterTwips: 60,
      });
      i += 1;
      continue;
    }

    // Numbered list item
    const orderedMatch = /^(\s*)\d+\.\s+(.*)$/.exec(line);
    if (orderedMatch) {
      const ilvl = Math.min(3, Math.floor(orderedMatch[1]!.length / 2));
      blocks.push({
        type: "paragraph",
        numbering: { numId: 2, ilvl },
        runs: parseInlineMarkdown(orderedMatch[2]!),
        spaceAfterTwips: 60,
      });
      i += 1;
      continue;
    }

    // Blockquote
    if (/^>\s?/.test(line)) {
      const quoteLines: string[] = [];
      while (i < lines.length && /^>\s?/.test(lines[i]!)) {
        quoteLines.push(lines[i]!.replace(/^>\s?/, ""));
        i += 1;
      }
      blocks.push({
        type: "paragraph",
        blockquote: true,
        runs: parseInlineMarkdown(quoteLines.join(" "), { italic: true, color: "475569" }),
      });
      continue;
    }

    // Plain paragraph (join consecutive non-blank non-block lines)
    const paraLines: string[] = [line];
    i += 1;
    while (i < lines.length && lines[i]!.trim() !== "" && !isBlockStarter(lines[i]!, lines[i + 1])) {
      paraLines.push(lines[i]!);
      i += 1;
    }
    blocks.push({
      type: "paragraph",
      runs: parseInlineMarkdown(paraLines.join(" ")),
    });
  }

  return createDocxDocument({
    ...options,
    title: inferredTitle,
    blocks,
  });
}

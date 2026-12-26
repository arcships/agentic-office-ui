import { unzipSync } from "fflate";
import { zipDocxArchive } from "../engine/zip-compress";
import {
  buildDocumentSourceGraph,
  type DocumentSourceGraph,
  type SourceElement,
} from "../blocks/source-graph";
import {
  escapeXmlText,
  extractRunProperties,
} from "../engine/document-xml-patch";
import type { OoxmlPackage } from "../engine/ooxml-core";
import { paragraphSectionPropertiesXml } from "../engine/section-break";
import { serializeDocx } from "../engine/serializer";
import type {
  DocModel,
  DocNode,
  FormFieldRunNode,
  ParagraphChildNode,
  ParagraphNode,
  ParagraphStyle,
  TableBorderSet,
  TableBorderStyle,
  TableCellNode,
  TableNode,
  TableRowNode,
  TextRunNode,
  TextStyle,
} from "../engine/types";
import type {
  DocxBytePreservingExportOptions,
  DocxBytePreservingExportResult,
} from "./types";

const UTF8_ENCODER = new TextEncoder();
const UTF8_DECODER = new TextDecoder("utf-8", { fatal: false });
const DOCUMENT_PART = "word/document.xml";

function toUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, "&quot;");
}

function stripLeadingHash(color: string | undefined): string | undefined {
  if (!color) return undefined;
  const trimmed = color.trim();
  if (!trimmed) return undefined;
  return trimmed.startsWith("#") ? trimmed.slice(1) : trimmed;
}

function isUtf16Xml(bytes: Uint8Array): boolean {
  if (bytes.byteLength < 2) return false;
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return true;
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return true;
  if (
    bytes.byteLength >= 4 &&
    ((bytes[0] === 0x00 && bytes[1] === 0x3c && bytes[2] === 0x00 && bytes[3] === 0x3f) ||
      (bytes[0] === 0x3c && bytes[1] === 0x00 && bytes[2] === 0x3f && bytes[3] === 0x00))
  ) {
    return true;
  }
  return false;
}

function isOpenDocument(model: DocModel): boolean {
  const docPart = model.metadata.sourcePartNames?.document;
  return typeof docPart === "string" && docPart.toLowerCase() === "content.xml";
}

function isTextPart(name: string): boolean {
  if (name === "[Content_Types].xml") return true;
  const dot = name.lastIndexOf(".");
  if (dot < 0) return false;
  const ext = name.slice(dot + 1).toLowerCase();
  return ext === "xml" || ext === "rels" || ext === "txt";
}

function archiveToSourceGraph(archive: Record<string, Uint8Array>): DocumentSourceGraph {
  const parts = new Map<string, { name: string; content: string }>();
  const binaryAssets = new Map<string, Uint8Array>();
  for (const [name, data] of Object.entries(archive)) {
    if (name.endsWith("/")) continue;
    if (isTextPart(name)) {
      parts.set(name, { name, content: UTF8_DECODER.decode(data) });
    } else {
      binaryAssets.set(name, data);
    }
  }
  return buildDocumentSourceGraph({ parts, binaryAssets });
}

function findTopLevelBodyBlocks(
  graph: DocumentSourceGraph,
): SourceElement[] | undefined {
  const docPart = graph.parts.find((part) => part.name === DOCUMENT_PART);
  if (!docPart || docPart.error || !docPart.root) return undefined;
  const docElement = docPart.root.children.find(
    (child) => child.kind === "element" && child.name === "document",
  );
  if (!docElement) return undefined;
  const bodyElement = docElement.children.find(
    (child) => child.kind === "element" && child.name === "body",
  );
  if (!bodyElement) return undefined;
  return bodyElement.children.filter(
    (child) =>
      child.kind === "element" && (child.name === "p" || child.name === "tbl"),
  );
}

// ── Minimal OOXML block serializers (used ONLY for dirty blocks) ──

function extractParagraphPropertiesXml(sourceXml: string | undefined): string {
  if (!sourceXml) return "";
  const match = /<w:pPr\b[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/i.exec(sourceXml);
  return match ? match[0] : "";
}

function extractParagraphOpenTag(sourceXml: string | undefined): string {
  if (!sourceXml) return "<w:p>";
  const match = /^<w:p\b[^>]*>/i.exec(sourceXml.trimStart());
  return match ? match[0] : "<w:p>";
}

function extractTablePropertiesXml(sourceXml: string | undefined): string {
  if (!sourceXml) return "";
  const tblPr = /<w:tblPr\b[\s\S]*?<\/w:tblPr>|<w:tblPr\b[^>]*\/>/i.exec(sourceXml);
  const tblGrid = /<w:tblGrid\b[\s\S]*?<\/w:tblGrid>|<w:tblGrid\b[^>]*\/>/i.exec(sourceXml);
  return `${tblPr ? tblPr[0] : ""}${tblGrid ? tblGrid[0] : ""}`;
}

export function serializeTextStyleToRPr(style?: TextStyle): string {
  if (!style) return "";
  const parts: string[] = [];

  if (
    style.fontFamily ||
    style.fontFamilyAscii ||
    style.fontFamilyHAnsi ||
    style.fontFamilyEastAsia ||
    style.fontFamilyComplexScript
  ) {
    const attrs: string[] = [];
    const ascii = style.fontFamilyAscii ?? style.fontFamily;
    const hAnsi = style.fontFamilyHAnsi ?? style.fontFamily;
    if (ascii) attrs.push(`w:ascii="${escapeXmlAttr(ascii)}"`);
    if (hAnsi) attrs.push(`w:hAnsi="${escapeXmlAttr(hAnsi)}"`);
    if (style.fontFamilyEastAsia) {
      attrs.push(`w:eastAsia="${escapeXmlAttr(style.fontFamilyEastAsia)}"`);
    }
    if (style.fontFamilyComplexScript) {
      attrs.push(`w:cs="${escapeXmlAttr(style.fontFamilyComplexScript)}"`);
    }
    if (style.fontHint) {
      attrs.push(`w:hint="${escapeXmlAttr(style.fontHint)}"`);
    }
    if (attrs.length > 0) parts.push(`<w:rFonts ${attrs.join(" ")}/>`);
  }

  if (style.bold === true) parts.push("<w:b/>");
  else if (style.bold === false) parts.push('<w:b w:val="0"/>');

  if (style.italic === true) parts.push("<w:i/>");
  else if (style.italic === false) parts.push('<w:i w:val="0"/>');

  if (style.caps) parts.push("<w:caps/>");
  if (style.smallCaps) parts.push("<w:smallCaps/>");

  if (style.strike === true) {
    parts.push(style.strikeStyle === "double" ? "<w:dstrike/>" : "<w:strike/>");
  } else if (style.strike === false) {
    parts.push('<w:strike w:val="0"/>');
  }

  const color = stripLeadingHash(style.color);
  if (color) {
    parts.push(`<w:color w:val="${escapeXmlAttr(color)}"/>`);
  }

  if (typeof style.characterSpacingTwips === "number" && Number.isFinite(style.characterSpacingTwips)) {
    parts.push(`<w:spacing w:val="${Math.round(style.characterSpacingTwips)}"/>`);
  }
  if (typeof style.characterScalePercent === "number" && Number.isFinite(style.characterScalePercent)) {
    parts.push(`<w:w w:val="${Math.round(style.characterScalePercent)}"/>`);
  }

  if (typeof style.fontSizePt === "number" && Number.isFinite(style.fontSizePt) && style.fontSizePt > 0) {
    const halfPts = Math.round(style.fontSizePt * 2);
    parts.push(`<w:sz w:val="${halfPts}"/>`);
    const csHalfPts =
      typeof style.fontSizeCsPt === "number" && Number.isFinite(style.fontSizeCsPt) && style.fontSizeCsPt > 0
        ? Math.round(style.fontSizeCsPt * 2)
        : halfPts;
    parts.push(`<w:szCs w:val="${csHalfPts}"/>`);
  }

  if (style.highlight) {
    parts.push(`<w:highlight w:val="${escapeXmlAttr(style.highlight)}"/>`);
  }

  if (style.underline === true) {
    parts.push(`<w:u w:val="${escapeXmlAttr(style.underlineStyle ?? "single")}"/>`);
  } else if (style.underline === false) {
    parts.push('<w:u w:val="none"/>');
  }

  const bgColor = stripLeadingHash(style.backgroundColor);
  if (bgColor) {
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(bgColor)}"/>`);
  }

  if (style.verticalAlign === "superscript" || style.verticalAlign === "subscript") {
    parts.push(`<w:vertAlign w:val="${style.verticalAlign}"/>`);
  }

  if (style.rightToLeft || style.direction === "rtl") {
    parts.push("<w:rtl/>");
  }

  return parts.length > 0 ? `<w:rPr>${parts.join("")}</w:rPr>` : "";
}

export function serializeParagraphStyleToPPr(
  style?: ParagraphStyle,
  sectionPropertiesXml?: string,
): string {
  const parts: string[] = [];
  if (style?.styleId) {
    parts.push(`<w:pStyle w:val="${escapeXmlAttr(style.styleId)}"/>`);
  }
  if (style?.keepNext) parts.push("<w:keepNext/>");
  if (style?.keepLines) parts.push("<w:keepLines/>");
  if (style?.pageBreakBefore) parts.push("<w:pageBreakBefore/>");
  if (style?.widowControl !== undefined) {
    parts.push(style.widowControl ? "<w:widowControl/>" : '<w:widowControl w:val="0"/>');
  }
  if (style?.numbering) {
    parts.push(
      `<w:numPr><w:ilvl w:val="${Math.round(style.numbering.ilvl)}"/><w:numId w:val="${Math.round(style.numbering.numId)}"/></w:numPr>`,
    );
  }
  if (style?.contextualSpacing) parts.push("<w:contextualSpacing/>");
  if (style?.spacing) {
    const attrs: string[] = [];
    if (style.spacing.beforeTwips !== undefined) {
      attrs.push(`w:before="${Math.round(style.spacing.beforeTwips)}"`);
    }
    if (style.spacing.afterTwips !== undefined) {
      attrs.push(`w:after="${Math.round(style.spacing.afterTwips)}"`);
    }
    if (style.spacing.lineTwips !== undefined) {
      attrs.push(`w:line="${Math.round(style.spacing.lineTwips)}"`);
    }
    if (style.spacing.lineRule) {
      attrs.push(`w:lineRule="${escapeXmlAttr(style.spacing.lineRule)}"`);
    }
    if (style.spacing.beforeAutoSpacing) attrs.push('w:beforeAutospacing="1"');
    if (style.spacing.afterAutoSpacing) attrs.push('w:afterAutospacing="1"');
    if (attrs.length > 0) parts.push(`<w:spacing ${attrs.join(" ")}/>`);
  }
  if (style?.indent) {
    const attrs: string[] = [];
    if (style.indent.leftTwips !== undefined) {
      attrs.push(`w:left="${Math.round(style.indent.leftTwips)}"`);
    }
    if (style.indent.rightTwips !== undefined) {
      attrs.push(`w:right="${Math.round(style.indent.rightTwips)}"`);
    }
    if (style.indent.firstLineTwips !== undefined) {
      attrs.push(`w:firstLine="${Math.round(style.indent.firstLineTwips)}"`);
    }
    if (style.indent.hangingTwips !== undefined) {
      attrs.push(`w:hanging="${Math.round(style.indent.hangingTwips)}"`);
    }
    if (attrs.length > 0) parts.push(`<w:ind ${attrs.join(" ")}/>`);
  }
  if (style?.direction === "rtl") {
    parts.push("<w:bidi/>");
  }
  if (style?.align) {
    parts.push(`<w:jc w:val="${escapeXmlAttr(style.align)}"/>`);
  }
  const bg = stripLeadingHash(style?.backgroundColor);
  if (bg) {
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(bg)}"/>`);
  }
  if (style?.headingLevel !== undefined && !style.styleId) {
    parts.push(`<w:outlineLvl w:val="${Math.max(0, style.headingLevel - 1)}"/>`);
  }
  if (sectionPropertiesXml) {
    parts.push(sectionPropertiesXml);
  }
  return parts.length > 0 ? `<w:pPr>${parts.join("")}</w:pPr>` : "";
}

function serializeTextContentRuns(
  text: string,
  rPr: string,
  tagName: "w:t" | "w:delText" = "w:t",
): string {
  if (!text) return "";
  const segments = text.split(/(\t|\n)/);
  const inner: string[] = [];
  for (const segment of segments) {
    if (!segment) continue;
    if (segment === "\t") {
      inner.push("<w:tab/>");
    } else if (segment === "\n") {
      inner.push("<w:br/>");
    } else {
      inner.push(`<${tagName} xml:space="preserve">${escapeXmlText(segment)}</${tagName}>`);
    }
  }
  return `<w:r>${rPr}${inner.join("")}</w:r>`;
}

export function serializeTextRunXml(
  run: TextRunNode,
  tagName: "w:t" | "w:delText" = "w:t",
): string {
  const rPr = serializeTextStyleToRPr(run.style);
  if (run.noteReference) {
    const refTag =
      run.noteReference.kind === "endnote"
        ? "w:endnoteReference"
        : "w:footnoteReference";
    return `<w:r>${rPr}<${refTag} w:id="${Math.round(run.noteReference.id)}"/></w:r>`;
  }
  return serializeTextContentRuns(run.text, rPr, tagName);
}

function serializeFormFieldXml(field: FormFieldRunNode): string | undefined {
  if (field.sourceXml) {
    // Only reuse sourceXml when caller didn't clear it after mutation.
    return field.sourceXml;
  }
  const rPr = serializeTextStyleToRPr(field.style);
  const aliasXml = field.title ? `<w:alias w:val="${escapeXmlAttr(field.title)}"/>` : "";
  const tagXml = field.tag ? `<w:tag w:val="${escapeXmlAttr(field.tag)}"/>` : "";
  const idXml = field.id !== undefined ? `<w:id w:val="${Math.round(field.id)}"/>` : "";
  let kindXml = "<w:text/>";
  let displayText = field.value ?? "";
  if (field.fieldType === "checkbox") {
    const checkedVal = field.checked ? "1" : "0";
    kindXml = `<w14:checkbox><w14:checked w14:val="${checkedVal}"/></w14:checkbox>`;
    displayText = field.checked
      ? (field.checkedSymbol ?? "☒")
      : (field.uncheckedSymbol ?? "☐");
  } else if (field.fieldType === "date") {
    kindXml = field.value
      ? `<w:date w:fullDate="${escapeXmlAttr(field.value)}"/>`
      : "<w:date/>";
  } else if (field.fieldType === "dropdown") {
    const items = (field.options ?? [])
      .map((opt) => {
        const val = opt.value ?? opt.displayText;
        return `<w:listItem w:displayText="${escapeXmlAttr(opt.displayText)}" w:value="${escapeXmlAttr(val)}"/>`;
      })
      .join("");
    kindXml = `<w:dropDownList>${items}</w:dropDownList>`;
  }
  const contentText = displayText || field.placeholder || "";
  return (
    `<w:sdt><w:sdtPr>${aliasXml}${tagXml}${idXml}${kindXml}</w:sdtPr>` +
    `<w:sdtContent><w:r>${rPr}<w:t xml:space="preserve">${escapeXmlText(contentText)}</w:t></w:r></w:sdtContent>` +
    `</w:sdt>`
  );
}

function serializeChildXml(child: ParagraphChildNode): string | undefined {
  switch (child.type) {
    case "text":
      return serializeTextRunXml(child);
    case "form-field":
      return serializeFormFieldXml(child);
    case "drawing":
      return child.sourceXml || undefined;
    case "math":
      return child.sourceXml || undefined;
    case "image":
      return child.sourceXml ?? child.textBoxSourceXml ?? undefined;
  }
}

function canBytePreserveNode(node: DocNode): boolean {
  if (node.type === "paragraph") {
    if (node.sourceXml) return true;
    for (const child of node.children) {
      if (child.type === "image" && !child.sourceXml && !child.textBoxSourceXml) {
        return false;
      }
      if ((child.type === "drawing" || child.type === "math") && !child.sourceXml) {
        return false;
      }
    }
    return true;
  }
  if (node.sourceXml) return true;
  for (const row of node.rows) {
    for (const cell of row.cells) {
      for (const child of cell.nodes) {
        if (!canBytePreserveNode(child)) return false;
      }
    }
  }
  return true;
}

function serializeBorderEdge(tag: string, border: TableBorderStyle | undefined): string {
  if (!border) return "";
  const attrs = [`w:val="${escapeXmlAttr(border.type)}"`];
  if (border.sizeEighthPt !== undefined) {
    attrs.push(`w:sz="${Math.round(border.sizeEighthPt)}"`);
  }
  const color = stripLeadingHash(border.color);
  if (color) {
    attrs.push(`w:color="${escapeXmlAttr(color)}"`);
  }
  return `<${tag} ${attrs.join(" ")}/>`;
}

function serializeBorderSet(wrapperTag: string, borders: TableBorderSet | undefined): string {
  if (!borders) return "";
  const inner = [
    serializeBorderEdge("w:top", borders.top),
    serializeBorderEdge("w:left", borders.left),
    serializeBorderEdge("w:bottom", borders.bottom),
    serializeBorderEdge("w:right", borders.right),
    serializeBorderEdge("w:insideH", borders.insideH),
    serializeBorderEdge("w:insideV", borders.insideV),
    serializeBorderEdge("w:tl2br", borders.tl2br),
    serializeBorderEdge("w:tr2bl", borders.tr2bl),
  ].join("");
  return inner ? `<${wrapperTag}>${inner}</${wrapperTag}>` : "";
}

function serializeParagraphBlockXml(
  paragraph: ParagraphNode,
  originalSliceXml?: string,
): string {
  // Exact XML already synthesized (e.g. review-mode tracked changes or accepted/rejected revisions).
  if (paragraph.sourceXml && /^<w:p\b/i.test(paragraph.sourceXml.trimStart())) {
    return paragraph.sourceXml;
  }

  const openTag = extractParagraphOpenTag(originalSliceXml);
  const sectionBreakXml = paragraphSectionPropertiesXml(paragraph);
  let pPrXml = serializeParagraphStyleToPPr(paragraph.style, sectionBreakXml);
  // If no explicit style was mutated away from the original and we have an original pPr,
  // prefer the serialized pPr when style is present; keep original pPr if style is absent.
  if (!pPrXml && originalSliceXml) {
    pPrXml = extractParagraphPropertiesXml(originalSliceXml);
  } else if (originalSliceXml && paragraph.style?.styleId === undefined) {
    // Preserve untouched original pPr attributes (rsid/pStyle/etc.) when only text changed.
    const origPPr = extractParagraphPropertiesXml(originalSliceXml);
    if (origPPr && !paragraph.style?.align && paragraph.style?.headingLevel === undefined) {
      pPrXml = origPPr;
    }
  }

  const bodyParts: string[] = [];
  for (const child of paragraph.children) {
    const serialized = serializeChildXml(child);
    if (serialized) bodyParts.push(serialized);
  }

  // Fallback: preserve original run properties when paragraph has a single unstyled text run
  // and the original XML had formatting inside <w:rPr>.
  if (
    bodyParts.length === 1 &&
    paragraph.children.length === 1 &&
    paragraph.children[0]?.type === "text" &&
    !paragraph.children[0].style &&
    originalSliceXml
  ) {
    const firstRunMatch = /<w:r\b[\s\S]*?<\/w:r>/i.exec(originalSliceXml);
    const origRPr = firstRunMatch ? extractRunProperties(firstRunMatch[0]) : "";
    if (origRPr) {
      bodyParts[0] = serializeTextContentRuns(paragraph.children[0].text, origRPr);
    }
  }

  return `${openTag}${pPrXml}${bodyParts.join("")}</w:p>`;
}

function serializeTableCellXml(cell: TableCellNode): string {
  const tcPrParts: string[] = [];
  if (cell.style?.widthTwips !== undefined) {
    tcPrParts.push(`<w:tcW w:w="${Math.round(cell.style.widthTwips)}" w:type="dxa"/>`);
  }
  if (cell.style?.gridSpan !== undefined && cell.style.gridSpan > 1) {
    tcPrParts.push(`<w:gridSpan w:val="${Math.round(cell.style.gridSpan)}"/>`);
  }
  if (cell.style?.vMergeContinuation) {
    tcPrParts.push("<w:vMerge/>");
  } else if (cell.style?.rowSpan !== undefined && cell.style.rowSpan > 1) {
    tcPrParts.push('<w:vMerge w:val="restart"/>');
  }
  tcPrParts.push(serializeBorderSet("w:tcBorders", cell.style?.borders));
  const bg = stripLeadingHash(cell.style?.backgroundColor);
  if (bg) {
    tcPrParts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXmlAttr(bg)}"/>`);
  }
  if (cell.style?.marginTwips) {
    const m = cell.style.marginTwips;
    const margins = [
      m.topTwips !== undefined ? `<w:top w:w="${Math.round(m.topTwips)}" w:type="dxa"/>` : "",
      m.leftTwips !== undefined ? `<w:left w:w="${Math.round(m.leftTwips)}" w:type="dxa"/>` : "",
      m.bottomTwips !== undefined ? `<w:bottom w:w="${Math.round(m.bottomTwips)}" w:type="dxa"/>` : "",
      m.rightTwips !== undefined ? `<w:right w:w="${Math.round(m.rightTwips)}" w:type="dxa"/>` : "",
    ].join("");
    if (margins) tcPrParts.push(`<w:tcMar>${margins}</w:tcMar>`);
  }
  if (cell.style?.verticalAlign) {
    tcPrParts.push(`<w:vAlign w:val="${escapeXmlAttr(cell.style.verticalAlign)}"/>`);
  }
  const tcPr = tcPrParts.length > 0 ? `<w:tcPr>${tcPrParts.join("")}</w:tcPr>` : "";
  const contentXml = cell.nodes
    .map((child) =>
      child.type === "paragraph"
        ? serializeParagraphBlockXml(child)
        : serializeTableBlockXml(child),
    )
    .join("");
  return `<w:tc>${tcPr}${contentXml || "<w:p/>"}</w:tc>`;
}

function serializeTableRowXml(row: TableRowNode): string {
  const trPrParts: string[] = [];
  if (row.style?.cantSplit) trPrParts.push("<w:cantSplit/>");
  if (row.style?.isHeader) trPrParts.push("<w:tblHeader/>");
  if (row.style?.heightTwips !== undefined) {
    const rule = row.style.heightRule ?? "atLeast";
    trPrParts.push(`<w:trHeight w:val="${Math.round(row.style.heightTwips)}" w:hRule="${escapeXmlAttr(rule)}"/>`);
  }
  const trPr = trPrParts.length > 0 ? `<w:trPr>${trPrParts.join("")}</w:trPr>` : "";
  const cellsXml = row.cells.map((cell) => serializeTableCellXml(cell)).join("");
  return `<w:tr>${trPr}${cellsXml}</w:tr>`;
}

function serializeTableBlockXml(table: TableNode, originalSliceXml?: string): string {
  if (table.sourceXml && /^<w:tbl\b/i.test(table.sourceXml.trimStart())) {
    return table.sourceXml;
  }

  let headerXml = extractTablePropertiesXml(originalSliceXml);
  if (!headerXml) {
    const tblPrParts: string[] = [];
    if (table.style?.styleId) {
      tblPrParts.push(`<w:tblStyle w:val="${escapeXmlAttr(table.style.styleId)}"/>`);
    }
    if (table.style?.bidiVisual) {
      tblPrParts.push("<w:bidiVisual/>");
    }
    if (table.style?.widthTwips !== undefined) {
      tblPrParts.push(`<w:tblW w:w="${Math.round(table.style.widthTwips)}" w:type="dxa"/>`);
    }
    if (table.style?.indentTwips !== undefined) {
      tblPrParts.push(`<w:tblInd w:w="${Math.round(table.style.indentTwips)}" w:type="dxa"/>`);
    }
    tblPrParts.push(serializeBorderSet("w:tblBorders", table.style?.borders));
    if (table.style?.layout) {
      tblPrParts.push(`<w:tblLayout w:type="${escapeXmlAttr(table.style.layout)}"/>`);
    }
    if (table.style?.cellSpacingTwips !== undefined) {
      tblPrParts.push(`<w:tblCellSpacing w:w="${Math.round(table.style.cellSpacingTwips)}" w:type="dxa"/>`);
    }
    if (table.style?.cellMarginTwips) {
      const m = table.style.cellMarginTwips;
      const margins = [
        m.topTwips !== undefined ? `<w:top w:w="${Math.round(m.topTwips)}" w:type="dxa"/>` : "",
        m.leftTwips !== undefined ? `<w:left w:w="${Math.round(m.leftTwips)}" w:type="dxa"/>` : "",
        m.bottomTwips !== undefined ? `<w:bottom w:w="${Math.round(m.bottomTwips)}" w:type="dxa"/>` : "",
        m.rightTwips !== undefined ? `<w:right w:w="${Math.round(m.rightTwips)}" w:type="dxa"/>` : "",
      ].join("");
      if (margins) tblPrParts.push(`<w:tblCellMar>${margins}</w:tblCellMar>`);
    }
    const tblPr = tblPrParts.length > 0 ? `<w:tblPr>${tblPrParts.join("")}</w:tblPr>` : "<w:tblPr/>";
    const gridCols = (table.style?.columnWidthsTwips ?? [])
      .filter((w) => Number.isFinite(w) && w > 0)
      .map((w) => `<w:gridCol w:w="${Math.round(w)}"/>`)
      .join("");
    const tblGrid = gridCols ? `<w:tblGrid>${gridCols}</w:tblGrid>` : "";
    headerXml = `${tblPr}${tblGrid}`;
  }

  const rowsXml = table.rows.map((row) => serializeTableRowXml(row)).join("");
  if (table.style?.bidiVisual && !/<w:bidiVisual\b/i.test(headerXml)) {
    if (/<w:tblPr\b[^>]*\/>/i.test(headerXml)) {
      headerXml = headerXml.replace(
        /<w:tblPr\b([^>]*)\/>/i,
        "<w:tblPr$1><w:bidiVisual/></w:tblPr>",
      );
    } else if (/<w:tblPr\b[^>]*>/i.test(headerXml)) {
      headerXml = headerXml.replace(
        /<w:tblPr\b([^>]*)>/i,
        "<w:tblPr$1><w:bidiVisual/>",
      );
    }
  }
  return `<w:tbl>${headerXml}${rowsXml}</w:tbl>`;
}

function serializeDirtyTopLevelNode(node: DocNode, originalSliceXml?: string): string {
  return node.type === "paragraph"
    ? serializeParagraphBlockXml(node, originalSliceXml)
    : serializeTableBlockXml(node, originalSliceXml);
}

function spliceUtf8Bytes(
  source: Uint8Array,
  replacements: ReadonlyArray<{ start: number; end: number; bytes: Uint8Array }>,
): Uint8Array {
  if (replacements.length === 0) return source;
  const sorted = [...replacements].sort((a, b) => a.start - b.start);
  let totalLength = 0;
  let cursor = 0;
  for (const rep of sorted) {
    totalLength += rep.start - cursor;
    totalLength += rep.bytes.byteLength;
    cursor = rep.end;
  }
  totalLength += source.byteLength - cursor;

  const out = new Uint8Array(totalLength);
  let readCursor = 0;
  let writeCursor = 0;
  for (const rep of sorted) {
    const gap = source.subarray(readCursor, rep.start);
    out.set(gap, writeCursor);
    writeCursor += gap.byteLength;
    out.set(rep.bytes, writeCursor);
    writeCursor += rep.bytes.byteLength;
    readCursor = rep.end;
  }
  const tail = source.subarray(readCursor);
  out.set(tail, writeCursor);
  return out;
}

function collectDirtyIndexes(
  model: DocModel,
  blocks: readonly SourceElement[],
  docBytes: Uint8Array,
  explicitDirty?: ReadonlySet<number> | readonly number[],
): number[] {
  const dirtySet = new Set<number>();
  if (explicitDirty) {
    for (const idx of explicitDirty) {
      if (Number.isInteger(idx) && idx >= 0 && idx < model.nodes.length) {
        dirtySet.add(idx);
      }
    }
  }
  for (let i = 0; i < model.nodes.length; i += 1) {
    const node = model.nodes[i]!;
    if (dirtySet.has(i)) continue;
    if (node.sourceXml === undefined) {
      dirtySet.add(i);
      continue;
    }
    if (!explicitDirty) {
      // When caller did not track dirty indexes explicitly, detect nodes whose
      // sourceXml was replaced (e.g. review-mode tracked-change XML).
      const block = blocks[i]!;
      const originalSlice = UTF8_DECODER.decode(
        docBytes.subarray(block.byteStart, block.byteEnd),
      );
      if (node.sourceXml !== originalSlice) {
        dirtySet.add(i);
      }
    }
  }
  return [...dirtySet].sort((a, b) => a - b);
}

function hasUnserializedCommentAddition(
  model: DocModel,
  archive: Record<string, Uint8Array>,
): boolean {
  const comments = model.metadata.comments;
  const existingBytes = archive["word/comments.xml"];
  if (!comments || comments.length === 0) {
    if (!existingBytes) return false;
    const existingXml = UTF8_DECODER.decode(existingBytes);
    return /<w:comment\b/i.test(existingXml);
  }
  if (!existingBytes) return true;
  const existingXml = UTF8_DECODER.decode(existingBytes);
  const existingCount = existingXml.match(/<w:comment\b/gi)?.length ?? 0;
  if (existingCount !== comments.length) return true;
  for (const comment of comments) {
    if (!new RegExp(`\\bw:id="${comment.id}"`).test(existingXml)) {
      return true;
    }
  }
  return false;
}

async function runFullSerializeFallback(
  model: DocModel,
  options: DocxBytePreservingExportOptions,
  fallbackReason: string,
): Promise<DocxBytePreservingExportResult> {
  let basePackage: OoxmlPackage | undefined = options.basePackage;
  if (!basePackage && options.baseBytes) {
    const { parseDocx } = await import("../engine/ooxml-core");
    const raw = toUint8Array(options.baseBytes);
    const buffer = raw.buffer.slice(raw.byteOffset, raw.byteOffset + raw.byteLength) as ArrayBuffer;
    basePackage = await parseDocx(buffer);
  }
  const arrayBuffer = await serializeDocx(model, basePackage);
  return {
    bytes: new Uint8Array(arrayBuffer),
    strategy: "full-serialize",
    splicedBlockCount: 0,
    preservedPartCount: 0,
    fallbackReason,
  };
}

/**
 * Dirty-Block Byte-Preserving `.docx` export.
 *
 * Splices ONLY re-serialized dirty top-level `<w:p>` / `<w:tbl>` blocks into
 * the original `word/document.xml` UTF-8 bytes using `DocumentSourceGraph` byte
 * offsets, keeping untouched blocks and all other ZIP archive entries
 * byte-for-byte identical.
 *
 * Falls back cleanly to `serializeDocx(model, basePackage)` whenever structural
 * counts change, package-level parts (like `word/comments.xml` or new
 * headers/footers) are added, or no `baseBytes` are supplied.
 */
export async function exportDocxBytePreservingDetailed(
  model: DocModel,
  options: DocxBytePreservingExportOptions = {},
): Promise<DocxBytePreservingExportResult> {
  if (isOpenDocument(model)) {
    throw new Error("OpenDocument text files are view-only and cannot be exported as DOCX.");
  }
  if (options.forceFullSerialize) {
    return runFullSerializeFallback(model, options, "forced-full-serialize");
  }
  if (!options.baseBytes) {
    return runFullSerializeFallback(model, options, "missing-base-bytes");
  }

  const baseUint8 = toUint8Array(options.baseBytes);
  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(baseUint8);
  } catch {
    return runFullSerializeFallback(model, options, "invalid-base-zip");
  }

  const docBytes = archive[DOCUMENT_PART];
  if (!docBytes) {
    return runFullSerializeFallback(model, options, "missing-document-xml");
  }
  if (isUtf16Xml(docBytes)) {
    return runFullSerializeFallback(model, options, "utf16-document-xml");
  }
  if (hasUnserializedCommentAddition(model, archive)) {
    return runFullSerializeFallback(model, options, "comments-part-modified");
  }

  const graph = options.sourceGraph ?? archiveToSourceGraph(archive);
  const bodyBlocks = findTopLevelBodyBlocks(graph);
  if (!bodyBlocks) {
    return runFullSerializeFallback(model, options, "unindexed-document-body");
  }
  if (bodyBlocks.length !== model.nodes.length) {
    return runFullSerializeFallback(model, options, "top-level-block-count-changed");
  }
  for (let i = 0; i < bodyBlocks.length; i += 1) {
    const expectedTag = model.nodes[i]!.type === "paragraph" ? "p" : "tbl";
    if (bodyBlocks[i]!.name !== expectedTag) {
      return runFullSerializeFallback(model, options, "top-level-block-kind-mismatch");
    }
  }

  const dirtyIndexes = collectDirtyIndexes(
    model,
    bodyBlocks,
    docBytes,
    options.dirtyNodeIndexes,
  );
  if (dirtyIndexes.length === 0) {
    const preservedPartCount = Object.keys(archive).filter((k) => k !== DOCUMENT_PART).length;
    return {
      bytes: baseUint8.slice(),
      strategy: "byte-preserving",
      splicedBlockCount: 0,
      preservedPartCount,
    };
  }

  const replacements: Array<{ start: number; end: number; bytes: Uint8Array }> = [];
  for (const nodeIndex of dirtyIndexes) {
    const node = model.nodes[nodeIndex]!;
    if (!canBytePreserveNode(node)) {
      return runFullSerializeFallback(model, options, `dirty-node-requires-wasm:${nodeIndex}`);
    }
    const block = bodyBlocks[nodeIndex]!;
    const originalSliceXml = UTF8_DECODER.decode(
      docBytes.subarray(block.byteStart, block.byteEnd),
    );
    const nextXml = serializeDirtyTopLevelNode(node, originalSliceXml);
    replacements.push({
      start: block.byteStart,
      end: block.byteEnd,
      bytes: UTF8_ENCODER.encode(nextXml),
    });
  }

  const nextDocBytes = spliceUtf8Bytes(docBytes, replacements);
  const nextArchive: Record<string, Uint8Array> = {};
  let preservedPartCount = 0;
  for (const [name, data] of Object.entries(archive)) {
    if (name === DOCUMENT_PART) {
      nextArchive[name] = nextDocBytes;
    } else {
      nextArchive[name] = data;
      preservedPartCount += 1;
    }
  }

  return {
    bytes: zipDocxArchive(nextArchive),
    strategy: "byte-preserving",
    splicedBlockCount: replacements.length,
    preservedPartCount,
  };
}

export async function exportDocxBytePreserving(
  model: DocModel,
  options: DocxBytePreservingExportOptions = {},
): Promise<Uint8Array> {
  const result = await exportDocxBytePreservingDetailed(model, options);
  return result.bytes;
}

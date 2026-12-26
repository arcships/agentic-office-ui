// word-xml2003.ts — Clean-room Word 2003 XML (`<w:wordDocument>`) & Flat OPC parser.
//
// Zero browser globals: uses `@xmldom/xmldom` `DOMParser` (already a core dep)
// after `validateOfficeXmlText` rejects XXE/DOCTYPE/entity attacks.
// - Handles `<?mso-application progid="Word.Document"?>` / `<w:wordDocument>`
//   including `<w:binData>` Base64 images, `<wx:sect>`/`<wx:sub-section>`,
//   paragraphs, runs, tables, styles, and `<w:sectPr>` (incl. `w:line-pitch`).
// - Handles `<pkg:package>` Flat OPC packages directly into `OoxmlPackage`.
// - Always emits a clean `DocModel` + editable starter `OoxmlPackage`.

import { DOMParser, type Document as XmlDocument, type Element as XmlElement, type Node as XmlNode } from "@xmldom/xmldom";
import { OfficeLoadError, validateOfficeXmlText } from "@arcships/office-runtime";
import type { OoxmlPackage, OoxmlPart } from "../engine/ooxml-core";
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
import { resolveDocxRuntimeLimits, type DocxRuntimeLimits } from "../resource-limits";
import {
  base64ToUint8Array,
  bytesToDataUri,
  createStarterOoxmlPackage,
  detectImageDimensions,
  extensionForMimeType,
  mimeTypeForExtension,
  sniffImageContentType,
  type ConvertedDocxImportResult,
  type StarterMediaAsset,
} from "./starter-ooxml";

function bytesOf(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

/** True for Word 2003 Flat XML (`<w:wordDocument>`) or Flat OPC (`<pkg:package>`). */
export function isWordXml2003Bytes(input: ArrayBuffer | Uint8Array): boolean {
  const bytes = bytesOf(input);
  const head = new TextDecoder("utf-8", { fatal: false }).decode(
    bytes.subarray(0, Math.min(8192, bytes.byteLength)),
  );
  const lower = head.replace(/^\ufeff/, "").trimStart().toLowerCase();
  return (
    lower.includes('progid="word.document"') ||
    lower.includes("<w:worddocument") ||
    (lower.includes("<pkg:package") && lower.includes("wordprocessingml"))
  );
}

function localName(node: XmlNode): string {
  const el = node as XmlElement;
  return (el.localName ?? el.nodeName ?? "").replace(/^[^:]+:/, "");
}

function isElement(node: XmlNode): node is XmlElement {
  return node.nodeType === 1;
}

function attr(el: XmlElement, name: string): string | undefined {
  const direct = el.getAttribute(`w:${name}`) ?? el.getAttribute(name);
  if (direct) return direct;
  const attrs = el.attributes;
  if (!attrs) return undefined;
  for (let i = 0; i < attrs.length; i += 1) {
    const a = attrs[i]!;
    const aLocal = (a.localName ?? a.name).replace(/^[^:]+:/, "");
    if (aLocal === name) return a.value;
  }
  return undefined;
}

function childElements(parent: XmlNode): XmlElement[] {
  const out: XmlElement[] = [];
  for (let i = 0; i < parent.childNodes.length; i += 1) {
    const child = parent.childNodes[i]!;
    if (isElement(child)) out.push(child);
  }
  return out;
}

function firstChild(parent: XmlNode, name: string): XmlElement | undefined {
  return childElements(parent).find((el) => localName(el) === name);
}

function onOffFlag(el: XmlElement): boolean {
  const val = attr(el, "val")?.trim().toLowerCase();
  if (!val) return true;
  return val !== "0" && val !== "false" && val !== "off" && val !== "none";
}

function parseRunStyle(rPr: XmlElement | undefined): TextStyle | undefined {
  if (!rPr) return undefined;
  const style: TextStyle = {};
  for (const child of childElements(rPr)) {
    const name = localName(child);
    switch (name) {
      case "b":
        style.bold = onOffFlag(child);
        break;
      case "i":
        style.italic = onOffFlag(child);
        break;
      case "u": {
        const val = attr(child, "val")?.toLowerCase();
        style.underline = val !== "none" && val !== "0" && val !== "false";
        break;
      }
      case "strike":
        style.strike = onOffFlag(child);
        break;
      case "dstrike":
        if (onOffFlag(child)) {
          style.strike = true;
          style.strikeStyle = "double";
        }
        break;
      case "sz": {
        const halfPts = Number.parseInt(attr(child, "val") ?? "", 10);
        if (Number.isFinite(halfPts) && halfPts > 0) style.fontSizePt = halfPts / 2;
        break;
      }
      case "color": {
        const hex = attr(child, "val");
        if (hex && /^[0-9a-f]{6}$/i.test(hex)) style.color = `#${hex.toUpperCase()}`;
        break;
      }
      case "rFonts": {
        const ascii = attr(child, "ascii");
        const eastAsia = attr(child, "fareast") ?? attr(child, "eastAsia");
        if (ascii) style.fontFamilyAscii = ascii;
        if (eastAsia) style.fontFamilyEastAsia = eastAsia;
        style.fontFamily = eastAsia ?? ascii ?? style.fontFamily;
        break;
      }
      default:
        break;
    }
  }
  return Object.keys(style).length > 0 ? style : undefined;
}

function mapAlignment(val: string | undefined): ParagraphAlignment | undefined {
  if (!val) return undefined;
  const lower = val.toLowerCase();
  if (lower === "center" || lower === "right" || lower === "left") return lower;
  if (lower === "both" || lower === "justify") return "justify";
  if (lower === "distribute") return "distribute";
  return undefined;
}

function collectBinData(doc: XmlDocument): Map<string, StarterMediaAsset> {
  const map = new Map<string, StarterMediaAsset>();
  const all = doc.getElementsByTagName("*");
  let idx = 1;
  for (let i = 0; i < all.length; i += 1) {
    const el = all[i]!;
    if (localName(el) !== "binData") continue;
    const name = attr(el, "name");
    if (!name) continue;
    const encoded = el.textContent ?? "";
    const bytes = base64ToUint8Array(encoded);
    if (!bytes || bytes.byteLength === 0) continue;
    const ext = name.includes(".") ? name.slice(name.lastIndexOf(".") + 1).toLowerCase() : "png";
    const contentType = sniffImageContentType(bytes, mimeTypeForExtension(ext));
    const finalExt = extensionForMimeType(contentType);
    const asset: StarterMediaAsset = {
      partName: `word/media/image${idx++}.${finalExt}`,
      contentType,
      bytes,
    };
    map.set(name, asset);
    map.set(name.toLowerCase(), asset);
  }
  return map;
}

function collectHeadingStyleIds(doc: XmlDocument): Map<string, HeadingLevel> {
  const map = new Map<string, HeadingLevel>();
  const all = doc.getElementsByTagName("*");
  for (let i = 0; i < all.length; i += 1) {
    const el = all[i]!;
    if (localName(el) !== "style") continue;
    const styleId = attr(el, "styleId");
    const nameEl = firstChild(el, "name");
    const nameVal = nameEl ? attr(nameEl, "val") ?? "" : "";
    const headingMatch = /^heading\s*([1-6])$/i.exec(nameVal.trim())
      ?? /^heading\s*([1-6])$/i.exec(styleId ?? "");
    if (styleId && headingMatch) {
      map.set(styleId, Number.parseInt(headingMatch[1]!, 10) as HeadingLevel);
    }
  }
  return map;
}

function parsePictImage(
  pictEl: XmlElement,
  binDataMap: ReadonlyMap<string, StarterMediaAsset>,
): ImageRunNode | undefined {
  const all = pictEl.getElementsByTagName("*");
  for (let i = 0; i < all.length; i += 1) {
    const el = all[i]!;
    if (localName(el) !== "imagedata") continue;
    const src = el.getAttribute("src") ?? el.getAttribute("r:id");
    if (!src) continue;
    const asset = binDataMap.get(src) ?? binDataMap.get(src.toLowerCase());
    if (!asset) continue;
    const dims = detectImageDimensions(asset.bytes, asset.contentType);
    return {
      type: "image",
      partName: asset.partName,
      contentType: asset.contentType,
      data: asset.bytes,
      src: bytesToDataUri(asset.bytes, asset.contentType),
      widthPx: dims.widthPx ?? 160,
      heightPx: dims.heightPx ?? 96,
    };
  }
  return undefined;
}

function parseParagraph(
  pEl: XmlElement,
  binDataMap: ReadonlyMap<string, StarterMediaAsset>,
  headingStyles: ReadonlyMap<string, HeadingLevel>,
): ParagraphNode {
  const style: ParagraphStyle = {};
  const pPr = firstChild(pEl, "pPr");
  if (pPr) {
    const pStyleEl = firstChild(pPr, "pStyle");
    const styleVal = pStyleEl ? attr(pStyleEl, "val") : undefined;
    if (styleVal) {
      if (headingStyles.has(styleVal)) {
        style.headingLevel = headingStyles.get(styleVal);
      } else if (/^[1-6]$/.test(styleVal)) {
        style.headingLevel = Number.parseInt(styleVal, 10) as HeadingLevel;
      } else {
        style.styleId = styleVal;
      }
    }
    const jcEl = firstChild(pPr, "jc");
    const align = mapAlignment(jcEl ? attr(jcEl, "val") : undefined);
    if (align) style.align = align;
    const indEl = firstChild(pPr, "ind");
    if (indEl) {
      const left = Number.parseInt(attr(indEl, "left") ?? "", 10);
      const firstLine = Number.parseInt(attr(indEl, "first-line") ?? attr(indEl, "firstLine") ?? "", 10);
      if (Number.isFinite(left) || Number.isFinite(firstLine)) {
        style.indent = {
          ...(Number.isFinite(left) ? { leftTwips: left } : {}),
          ...(Number.isFinite(firstLine) ? { firstLineTwips: firstLine } : {}),
        };
      }
    }
  }

  const children: ParagraphChildNode[] = [];
  const collectRun = (runEl: XmlElement): void => {
    const rPr = parseRunStyle(firstChild(runEl, "rPr"));
    for (const child of childElements(runEl)) {
      const name = localName(child);
      if (name === "t") {
        const text = child.textContent ?? "";
        if (text) {
          children.push({
            type: "text",
            text,
            ...(rPr ? { style: { ...rPr } } : {}),
          });
        }
      } else if (name === "tab") {
        children.push({ type: "text", text: "\t", ...(rPr ? { style: { ...rPr } } : {}) });
      } else if (name === "br") {
        children.push({ type: "text", text: "\n", ...(rPr ? { style: { ...rPr } } : {}) });
      } else if (name === "pict") {
        const img = parsePictImage(child, binDataMap);
        if (img) children.push(img);
      }
    }
  };

  for (const child of childElements(pEl)) {
    const name = localName(child);
    if (name === "r") {
      collectRun(child);
    } else if (name === "hlink") {
      for (const inner of childElements(child)) {
        if (localName(inner) === "r") collectRun(inner);
      }
    }
  }

  return {
    type: "paragraph",
    children: children.length > 0 ? children : [{ type: "text", text: "" }],
    ...(Object.keys(style).length > 0 ? { style } : {}),
  };
}

function parseTable(
  tblEl: XmlElement,
  binDataMap: ReadonlyMap<string, StarterMediaAsset>,
  headingStyles: ReadonlyMap<string, HeadingLevel>,
): TableNode {
  const columnWidthsTwips: number[] = [];
  const tblGrid = firstChild(tblEl, "tblGrid");
  if (tblGrid) {
    for (const gridCol of childElements(tblGrid)) {
      if (localName(gridCol) !== "gridCol") continue;
      const w = Number.parseInt(attr(gridCol, "w") ?? "", 10);
      if (Number.isFinite(w) && w > 0) columnWidthsTwips.push(w);
    }
  }

  const rows: TableRowNode[] = [];
  for (const child of childElements(tblEl)) {
    if (localName(child) !== "tr") continue;
    const cells: TableCellNode[] = [];
    for (const tcEl of childElements(child)) {
      if (localName(tcEl) !== "tc") continue;
      const tcPr = firstChild(tcEl, "tcPr");
      const gridSpanEl = tcPr ? firstChild(tcPr, "gridSpan") : undefined;
      const gridSpan = gridSpanEl ? Number.parseInt(attr(gridSpanEl, "val") ?? "1", 10) : 1;
      const tcWEl = tcPr ? firstChild(tcPr, "tcW") : undefined;
      const widthTwips = tcWEl ? Number.parseInt(attr(tcWEl, "w") ?? "", 10) : undefined;
      const cellNodes = parseContainerChildren(tcEl, binDataMap, headingStyles);
      cells.push({
        type: "table-cell",
        nodes: cellNodes.length > 0
          ? cellNodes
          : [{ type: "paragraph", children: [{ type: "text", text: "" }] }],
        ...(gridSpan > 1 || (widthTwips && widthTwips > 0)
          ? {
              style: {
                ...(gridSpan > 1 ? { gridSpan } : {}),
                ...(widthTwips && widthTwips > 0 ? { widthTwips } : {}),
              },
            }
          : {}),
      });
    }
    if (cells.length > 0) rows.push({ type: "table-row", cells });
  }

  return {
    type: "table",
    ...(columnWidthsTwips.length > 0 ? { style: { columnWidthsTwips } } : {}),
    rows,
  };
}

function parseContainerChildren(
  container: XmlElement,
  binDataMap: ReadonlyMap<string, StarterMediaAsset>,
  headingStyles: ReadonlyMap<string, HeadingLevel>,
): DocNode[] {
  const nodes: DocNode[] = [];
  for (const child of childElements(container)) {
    const name = localName(child);
    if (name === "p") {
      nodes.push(parseParagraph(child, binDataMap, headingStyles));
    } else if (name === "tbl") {
      nodes.push(parseTable(child, binDataMap, headingStyles));
    } else if (name === "sect" || name === "sub-section") {
      nodes.push(...parseContainerChildren(child, binDataMap, headingStyles));
    }
  }
  return nodes;
}

function parseSectionPropsXml(body: XmlElement): string | undefined {
  const all = body.getElementsByTagName("*");
  for (let i = all.length - 1; i >= 0; i -= 1) {
    const el = all[i]!;
    if (localName(el) !== "sectPr") continue;
    const pgSz = firstChild(el, "pgSz");
    const pgMar = firstChild(el, "pgMar");
    const docGrid = firstChild(el, "docGrid");
    const w = pgSz ? attr(pgSz, "w") ?? "11906" : "11906";
    const h = pgSz ? attr(pgSz, "h") ?? "16838" : "16838";
    const top = pgMar ? attr(pgMar, "top") ?? "1440" : "1440";
    const right = pgMar ? attr(pgMar, "right") ?? "1440" : "1440";
    const bottom = pgMar ? attr(pgMar, "bottom") ?? "1440" : "1440";
    const left = pgMar ? attr(pgMar, "left") ?? "1440" : "1440";
    const header = pgMar ? attr(pgMar, "header") ?? "851" : "851";
    const footer = pgMar ? attr(pgMar, "footer") ?? "992" : "992";
    const gridType = docGrid ? attr(docGrid, "type") : undefined;
    const linePitch = docGrid ? attr(docGrid, "line-pitch") ?? attr(docGrid, "linePitch") : undefined;
    const gridTag =
      gridType || linePitch
        ? `<w:docGrid${gridType ? ` w:type="${gridType}"` : ""}${linePitch ? ` w:linePitch="${linePitch}"` : ""}/>`
        : "";
    return (
      `<w:sectPr><w:pgSz w:w="${w}" w:h="${h}"/>` +
      `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" w:header="${header}" w:footer="${footer}" w:gutter="0"/>` +
      `${gridTag}</w:sectPr>`
    );
  }
  return undefined;
}

async function importFlatOpcPackage(doc: XmlDocument): Promise<ConvertedDocxImportResult> {
  const parts = new Map<string, OoxmlPart>();
  const binaryAssets = new Map<string, Uint8Array>();
  const partEls = doc.getElementsByTagName("*");
  for (let i = 0; i < partEls.length; i += 1) {
    const el = partEls[i]!;
    if (localName(el) !== "part") continue;
    const rawName = (el.getAttribute("pkg:name") ?? el.getAttribute("name") ?? "").replace(/^\/+/, "");
    if (!rawName) continue;
    const xmlData = firstChild(el, "xmlData");
    if (xmlData) {
      const inner = childElements(xmlData)[0];
      if (inner) {
        parts.set(rawName, { name: rawName, content: inner.toString() });
      }
      continue;
    }
    const binData = firstChild(el, "binaryData");
    if (binData) {
      const decoded = base64ToUint8Array(binData.textContent ?? "");
      if (decoded) binaryAssets.set(rawName, decoded);
    }
  }
  const pkg: OoxmlPackage = { parts, binaryAssets };
  const { buildDocModel } = await import("../engine/doc-model");
  const model = await buildDocModel(pkg);
  model.metadata.sourceFormat = "word-xml-2003";
  model.metadata.defaultExportFormat = "docx";
  model.metadata.isConvertedFromLegacy = true;
  return {
    package: pkg,
    model,
    sourceFormat: "word-xml-2003",
    defaultExportFormat: "docx",
    isConvertedFromLegacy: true,
    warnings: model.metadata.warnings ?? [],
  };
}

/**
 * Parse a Word 2003 XML (`<w:wordDocument>`) or Flat OPC (`<pkg:package>`)
 * document into a clean `DocModel` and an editable starter OOXML `.docx` package.
 */
export async function importWordXml2003Buffer(
  input: ArrayBuffer | Uint8Array,
  limits?: Readonly<DocxRuntimeLimits>,
  options?: { signal?: AbortSignal },
): Promise<ConvertedDocxImportResult> {
  if (options?.signal?.aborted) {
    throw new OfficeLoadError({
      code: "ABORTED",
      message: "Word 2003 XML import was aborted.",
      phase: "parse",
    });
  }
  const bytes = bytesOf(input);
  const xmlText = new TextDecoder("utf-8", { fatal: false }).decode(bytes).replace(/^\ufeff/, "");
  const effectiveLimits = resolveDocxRuntimeLimits(limits);
  validateOfficeXmlText("word-xml-2003.xml", xmlText, effectiveLimits, bytes.byteLength);

  const parser = new DOMParser();
  const doc = parser.parseFromString(xmlText, "application/xml");
  const rootEl = doc.documentElement;
  if (!rootEl) {
    throw new OfficeLoadError({
      code: "INVALID_SOURCE",
      message: "Word 2003 XML document has no root element.",
      phase: "parse",
    });
  }
  const rootName = localName(rootEl);

  if (rootName === "package") {
    return importFlatOpcPackage(doc);
  }

  const binDataMap = collectBinData(doc);
  const headingStyles = collectHeadingStyleIds(doc);
  const bodyEl = firstChild(rootEl, "body");
  if (!bodyEl) {
    throw new OfficeLoadError({
      code: "INVALID_SOURCE",
      message: "Word 2003 XML document is missing <w:body>.",
      phase: "parse",
    });
  }

  const parsedNodes = parseContainerChildren(bodyEl, binDataMap, headingStyles);
  // Drop trailing empty spacer paragraph Word 2003 inserts right after a table.
  const nodes = parsedNodes.length > 0
    ? parsedNodes
    : [{ type: "paragraph" as const, children: [{ type: "text" as const, text: "" }] }];
  const mediaAssets: StarterMediaAsset[] = [];
  const seenParts = new Set<string>();
  for (const asset of binDataMap.values()) {
    if (asset.partName && !seenParts.has(asset.partName)) {
      seenParts.add(asset.partName);
      mediaAssets.push(asset);
    }
  }

  const rawModel: DocModel = {
    nodes,
    metadata: {
      sourceParts: 0,
      sourcePartNames: { document: "word/document.xml", origin: "wordDocument.xml" },
      sourceFormat: "word-xml-2003",
      defaultExportFormat: "docx",
      isConvertedFromLegacy: true,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
      sectionPropertiesXml:
        parseSectionPropsXml(bodyEl) ??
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
    sourceFormat: "word-xml-2003",
    defaultExportFormat: "docx",
    isConvertedFromLegacy: true,
    warnings: [],
  };
}

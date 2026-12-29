import { DOMParser, type Document as XmlDocument, type Element as XmlElement, type Node as XmlNode } from "@xmldom/xmldom";
import { unzipSync } from "fflate";
import { paragraphTextContent } from "../engine/paragraph-text";
import type { DocModel, DocNode, ParagraphNode, TableNode } from "../engine/types";

const UTF8_DECODER = new TextDecoder("utf-8", { fatal: false });

export type DocxValidationIssueCode =
  | "INVALID_ZIP"
  | "MISSING_PART"
  | "MALFORMED_XML"
  | "MISSING_CONTENT_TYPE"
  | "BROKEN_RELATIONSHIP"
  | "BROKEN_TABLE"
  | "EMPTY_HEADING";

export interface DocxValidationIssue {
  code: DocxValidationIssueCode;
  severity: "error" | "warning";
  part?: string;
  message: string;
  details?: Record<string, unknown>;
}

export interface DocxValidationResult {
  valid: boolean;
  issues: DocxValidationIssue[];
  summary: {
    errorCount: number;
    warningCount: number;
    partCount: number;
  };
}

export type DocxExtractFormat = "markdown" | "json" | "text";

export interface DocxExtractedContent {
  format: "docx";
  paragraphs: Array<{
    nodeIndex: number;
    paragraphIndex: number;
    text: string;
    headingLevel?: number;
    styleId?: string;
  }>;
  tables: Array<{
    nodeIndex: number;
    tableIndex: number;
    rows: string[][];
  }>;
  headers: string[];
  footers: string[];
  comments: Array<{ id: number; author?: string; text: string; parentId?: number; resolved?: boolean }>;
  markdown: string;
  text: string;
}

function toUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function isDocModel(value: unknown): value is DocModel {
  return (
    value !== null &&
    typeof value === "object" &&
    "nodes" in value &&
    Array.isArray((value as { nodes?: unknown }).nodes) &&
    "metadata" in value &&
    typeof (value as { metadata?: unknown }).metadata === "object" &&
    (value as { metadata?: unknown }).metadata !== null
  );
}

function parseXmlStrict(xml: string): { doc?: XmlDocument; error?: string } {
  const errors: string[] = [];
  const parser = new DOMParser({
    onError: (level, message) => {
      if (level === "error" || level === "fatalError") {
        errors.push(String(message));
      }
    },
  });
  try {
    const doc = parser.parseFromString(xml, "text/xml");
    if (errors.length > 0) {
      return { error: errors[0]! };
    }
    if (!doc || !doc.documentElement) {
      return { error: "Missing document root element." };
    }
    return { doc };
  } catch (err) {
    return { error: err instanceof Error ? err.message : String(err) };
  }
}

function normalizeZipPath(baseDir: string, target: string): string {
  const cleanTarget = target.split("#")[0]!.replace(/\\/g, "/");
  const raw = cleanTarget.startsWith("/")
    ? cleanTarget.slice(1)
    : `${baseDir}${cleanTarget}`;
  const segments = raw.split("/");
  const stack: string[] = [];
  for (const seg of segments) {
    if (!seg || seg === ".") continue;
    if (seg === "..") {
      stack.pop();
    } else {
      stack.push(seg);
    }
  }
  return stack.join("/");
}

function relsSourceBaseDir(relsPartName: string): string {
  // e.g. "_rels/.rels" -> ""
  //      "word/_rels/document.xml.rels" -> "word/"
  const idx = relsPartName.lastIndexOf("/_rels/");
  if (idx >= 0) {
    return `${relsPartName.slice(0, idx)}/`;
  }
  return "";
}

function childElementsByLocalName(el: XmlElement, localName: string): XmlElement[] {
  const out: XmlElement[] = [];
  const children = el.childNodes;
  for (let i = 0; i < children.length; i += 1) {
    const child = children[i]!;
    if (child.nodeType !== 1) continue;
    const ce = child as XmlElement;
    if ((ce.localName ?? ce.tagName.split(":").pop()) === localName) {
      out.push(ce);
    }
  }
  return out;
}

function descendantText(el: XmlElement): string {
  let text = "";
  const walk = (node: XmlNode): void => {
    if (node.nodeType === 1) {
      const elem = node as XmlElement;
      const local = elem.localName ?? elem.tagName.split(":").pop();
      if (local === "t") {
        text += elem.textContent ?? "";
        return;
      }
      if (local === "tab") {
        text += "\t";
        return;
      }
      if (local === "br") {
        text += "\n";
        return;
      }
      for (let i = 0; i < elem.childNodes.length; i += 1) {
        walk(elem.childNodes[i]!);
      }
    }
  };
  walk(el as XmlNode);
  return text;
}

function headingLevelFromParagraphEl(p: XmlElement): number | undefined {
  const pPr = childElementsByLocalName(p, "pPr")[0];
  if (!pPr) return undefined;
  const pStyle = childElementsByLocalName(pPr, "pStyle")[0];
  const val = pStyle?.getAttribute("w:val") ?? pStyle?.getAttribute("val");
  if (val) {
    const m = /^heading\s*([1-6])$/i.exec(val.trim());
    if (m) return Number.parseInt(m[1]!, 10);
  }
  const outlineLvl = childElementsByLocalName(pPr, "outlineLvl")[0];
  const oVal = outlineLvl?.getAttribute("w:val") ?? outlineLvl?.getAttribute("val");
  if (oVal !== null && oVal !== undefined && oVal !== "") {
    const parsed = Number.parseInt(oVal, 10);
    if (Number.isFinite(parsed) && parsed >= 0 && parsed <= 5) return parsed + 1;
  }
  return undefined;
}

const REQUIRED_MAIN_CONTENT_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";

/**
 * Validate raw `.docx` bytes for structural & OOXML integrity.
 * Detects `INVALID_ZIP`, `MALFORMED_XML` (F02), `BROKEN_RELATIONSHIP` (F01),
 * `MISSING_CONTENT_TYPE` (F03), `BROKEN_TABLE` (F04), and `EMPTY_HEADING` (F04).
 */
export function validateDocxBytes(bytes: Uint8Array | ArrayBuffer): DocxValidationResult {
  const issues: DocxValidationIssue[] = [];
  let archive: Record<string, Uint8Array>;
  try {
    archive = unzipSync(toUint8Array(bytes));
  } catch (err) {
    issues.push({
      code: "INVALID_ZIP",
      severity: "error",
      message: `Invalid ZIP archive: ${err instanceof Error ? err.message : String(err)}`,
    });
    return { valid: false, issues, summary: { errorCount: 1, warningCount: 0, partCount: 0 } };
  }

  const partNames = Object.keys(archive).filter((k) => !k.endsWith("/"));
  const lowerPartMap = new Map<string, string>(
    partNames.map((name) => [name.toLowerCase(), name]),
  );

  // Check required core parts
  if (!lowerPartMap.has("[content_types].xml")) {
    issues.push({
      code: "MISSING_CONTENT_TYPE",
      severity: "error",
      part: "[Content_Types].xml",
      message: "Missing [Content_Types].xml part.",
    });
  }
  if (!lowerPartMap.has("word/document.xml")) {
    issues.push({
      code: "MISSING_PART",
      severity: "error",
      part: "word/document.xml",
      message: "Missing word/document.xml main document part.",
    });
  }

  // Parse all XML and .rels parts strictly
  const parsedDocs = new Map<string, XmlDocument>();
  for (const partName of partNames) {
    const lower = partName.toLowerCase();
    if (!lower.endsWith(".xml") && !lower.endsWith(".rels")) continue;
    const xml = UTF8_DECODER.decode(archive[partName]!);
    const parsed = parseXmlStrict(xml);
    if (parsed.error || !parsed.doc) {
      issues.push({
        code: "MALFORMED_XML",
        severity: "error",
        part: partName,
        message: `Malformed XML in ${partName}: ${parsed.error ?? "parse error"}`,
      });
    } else {
      parsedDocs.set(partName, parsed.doc);
    }
  }

  // Check [Content_Types].xml (F03)
  const ctPartName = lowerPartMap.get("[content_types].xml");
  const ctDoc = ctPartName ? parsedDocs.get(ctPartName) : undefined;
  if (ctDoc?.documentElement) {
    const defaults = new Set<string>();
    const overrides = new Map<string, string>();
    for (const d of childElementsByLocalName(ctDoc.documentElement, "Default")) {
      const ext = d.getAttribute("Extension")?.trim().toLowerCase();
      if (ext) defaults.add(ext);
    }
    for (const o of childElementsByLocalName(ctDoc.documentElement, "Override")) {
      const pn = o.getAttribute("PartName")?.trim().replace(/^\/+/, "").toLowerCase();
      const ct = o.getAttribute("ContentType")?.trim() ?? "";
      if (pn) overrides.set(pn, ct);
    }

    const docMainOverride = overrides.get("word/document.xml");
    if (!docMainOverride) {
      issues.push({
        code: "MISSING_CONTENT_TYPE",
        severity: "error",
        part: "[Content_Types].xml",
        message: `Missing Override content type for /word/document.xml (expected ${REQUIRED_MAIN_CONTENT_TYPE}).`,
        details: { targetPart: "word/document.xml" },
      });
    }

    // Verify all parts have either an Override or a Default extension mapping.
    for (const partName of partNames) {
      const lower = partName.toLowerCase();
      if (lower === "[content_types].xml") continue;
      if (overrides.has(lower)) continue;
      const dot = lower.lastIndexOf(".");
      const ext = dot >= 0 ? lower.slice(dot + 1) : "";
      if (!ext || !defaults.has(ext)) {
        issues.push({
          code: "MISSING_CONTENT_TYPE",
          severity: "error",
          part: "[Content_Types].xml",
          message: `No ContentType mapping for part ${partName}.`,
          details: { targetPart: partName },
        });
      }
    }
  }

  // Check relationships in every .rels part (F01)
  for (const partName of partNames) {
    if (!partName.toLowerCase().endsWith(".rels")) continue;
    const relsDoc = parsedDocs.get(partName);
    if (!relsDoc?.documentElement) continue;
    const baseDir = relsSourceBaseDir(partName);
    const relEls = childElementsByLocalName(relsDoc.documentElement, "Relationship");
    for (const rel of relEls) {
      const mode = rel.getAttribute("TargetMode")?.trim().toLowerCase();
      if (mode === "external") continue;
      const target = rel.getAttribute("Target")?.trim() ?? "";
      const id = rel.getAttribute("Id")?.trim() ?? "";
      if (!target) {
        issues.push({
          code: "BROKEN_RELATIONSHIP",
          severity: "error",
          part: partName,
          message: `Relationship ${id || "(unknown)"} has empty Target.`,
          details: { relationshipId: id },
        });
        continue;
      }
      const resolved = normalizeZipPath(baseDir, target);
      if (!lowerPartMap.has(resolved.toLowerCase())) {
        issues.push({
          code: "BROKEN_RELATIONSHIP",
          severity: "error",
          part: partName,
          message: `Relationship ${id || "(unknown)"} targets missing part "${resolved}" (raw target "${target}").`,
          details: { relationshipId: id, target, resolvedPart: resolved },
        });
      }
    }
  }

  // Check document structure: BROKEN_TABLE & EMPTY_HEADING (F04)
  const mainPartName = lowerPartMap.get("word/document.xml");
  const mainDoc = mainPartName ? parsedDocs.get(mainPartName) : undefined;
  if (mainDoc?.documentElement) {
    const body = childElementsByLocalName(mainDoc.documentElement, "body")[0];
    if (body) {
      const tables = mainDoc.getElementsByTagNameNS("*", "tbl");
      for (let t = 0; t < tables.length; t += 1) {
        const tbl = tables[t] as XmlElement;
        const rows = childElementsByLocalName(tbl, "tr");
        if (rows.length === 0) {
          issues.push({
            code: "BROKEN_TABLE",
            severity: "error",
            part: "word/document.xml",
            message: `Table ${t} has no <w:tr> rows.`,
            details: { tableIndex: t },
          });
          continue;
        }
        for (let r = 0; r < rows.length; r += 1) {
          const row = rows[r]!;
          const cells = childElementsByLocalName(row, "tc");
          if (cells.length === 0) {
            issues.push({
              code: "BROKEN_TABLE",
              severity: "error",
              part: "word/document.xml",
              message: `Table ${t} row ${r} has no <w:tc> cells.`,
              details: { tableIndex: t, rowIndex: r },
            });
            continue;
          }
          for (let c = 0; c < cells.length; c += 1) {
            const cell = cells[c]!;
            const paras = childElementsByLocalName(cell, "p");
            const nestedTables = childElementsByLocalName(cell, "tbl");
            if (paras.length === 0 && nestedTables.length === 0) {
              issues.push({
                code: "BROKEN_TABLE",
                severity: "error",
                part: "word/document.xml",
                message: `Table ${t} cell (${r}, ${c}) is missing required <w:p> block element.`,
                details: { tableIndex: t, rowIndex: r, cellIndex: c },
              });
            }
          }
        }
      }

      const bodyParas = childElementsByLocalName(body, "p");
      bodyParas.forEach((p, idx) => {
        const level = headingLevelFromParagraphEl(p);
        if (level !== undefined && descendantText(p).trim().length === 0) {
          issues.push({
            code: "EMPTY_HEADING",
            severity: "warning",
            part: "word/document.xml",
            message: `Body paragraph ${idx} has Heading${level} style but empty text.`,
            details: { paragraphIndex: idx, headingLevel: level },
          });
        }
      });
    }
  }

  const errorCount = issues.filter((i) => i.severity === "error").length;
  const warningCount = issues.filter((i) => i.severity === "warning").length;
  return {
    valid: errorCount === 0,
    issues,
    summary: { errorCount, warningCount, partCount: partNames.length },
  };
}

// ── Structured content extraction (T31 / C1.06) ───────────────────────────────

function formatTableAsMarkdown(rows: string[][]): string {
  if (rows.length === 0) return "";
  const colCount = rows.reduce((max, r) => Math.max(max, r.length), 0);
  const escapeCell = (s: string) => s.replace(/\|/g, "\\|").replace(/\n/g, " ").trim();
  const header = Array.from({ length: colCount }, (_, i) => escapeCell(rows[0]?.[i] ?? ""));
  const sep = Array.from({ length: colCount }, () => "---");
  const lines = [`| ${header.join(" | ")} |`, `| ${sep.join(" | ")} |`];
  for (let r = 1; r < rows.length; r += 1) {
    const row = Array.from({ length: colCount }, (_, i) => escapeCell(rows[r]?.[i] ?? ""));
    lines.push(`| ${row.join(" | ")} |`);
  }
  return lines.join("\n");
}

function extractFromDocModel(model: DocModel): DocxExtractedContent {
  const paragraphs: DocxExtractedContent["paragraphs"] = [];
  const tables: DocxExtractedContent["tables"] = [];
  const mdBlocks: string[] = [];
  const textBlocks: string[] = [];
  let pIdx = 0;
  let tIdx = 0;

  model.nodes.forEach((node: DocNode, nodeIndex: number) => {
    if (node.type === "paragraph") {
      const p = node as ParagraphNode;
      const text = paragraphTextContent(p);
      paragraphs.push({
        nodeIndex,
        paragraphIndex: pIdx,
        text,
        ...(p.style?.headingLevel ? { headingLevel: p.style.headingLevel } : {}),
        ...(p.style?.styleId ? { styleId: p.style.styleId } : {}),
      });
      if (text.trim().length > 0) {
        textBlocks.push(text);
        if (p.style?.headingLevel) {
          mdBlocks.push(`${"#".repeat(p.style.headingLevel)} ${text}`);
        } else if (p.style?.numbering) {
          mdBlocks.push(`- ${text}`);
        } else {
          mdBlocks.push(text);
        }
      }
      pIdx += 1;
    } else {
      const tbl = node as TableNode;
      const rows = tbl.rows.map((row) =>
        row.cells.map((cell) =>
          cell.nodes
            .filter((cn): cn is ParagraphNode => cn.type === "paragraph")
            .map((cp) => paragraphTextContent(cp))
            .join("\n"),
        ),
      );
      tables.push({ nodeIndex, tableIndex: tIdx, rows });
      mdBlocks.push(formatTableAsMarkdown(rows));
      textBlocks.push(rows.map((r) => r.join("\t")).join("\n"));
      tIdx += 1;
    }
  });

  const headers = (model.metadata.headerSections ?? [])
    .map((h) =>
      h.nodes
        .filter((n): n is ParagraphNode => n.type === "paragraph")
        .map((p) => paragraphTextContent(p))
        .filter((t) => t.trim().length > 0)
        .join("\n"),
    )
    .filter((t) => t.length > 0);
  const footers = (model.metadata.footerSections ?? [])
    .map((f) =>
      f.nodes
        .filter((n): n is ParagraphNode => n.type === "paragraph")
        .map((p) => paragraphTextContent(p))
        .filter((t) => t.trim().length > 0)
        .join("\n"),
    )
    .filter((t) => t.length > 0);
  const comments = (model.metadata.comments ?? []).map((c) => ({
    id: c.id,
    author: c.author,
    text: c.text,
    ...(c.parentId !== undefined ? { parentId: c.parentId } : {}),
    ...(c.resolved ? { resolved: true } : {}),
  }));

  return {
    format: "docx",
    paragraphs,
    tables,
    headers,
    footers,
    comments,
    markdown: mdBlocks.filter(Boolean).join("\n\n"),
    text: textBlocks.filter(Boolean).join("\n"),
  };
}

function extractFromDocxBytes(bytes: Uint8Array): DocxExtractedContent {
  const archive = unzipSync(bytes);
  const docBytes = archive["word/document.xml"];
  if (!docBytes) {
    throw new Error("Invalid DOCX: missing word/document.xml");
  }
  const parsed = parseXmlStrict(UTF8_DECODER.decode(docBytes));
  if (!parsed.doc?.documentElement) {
    throw new Error(`Invalid DOCX XML: ${parsed.error ?? "parse error"}`);
  }

  const paragraphs: DocxExtractedContent["paragraphs"] = [];
  const tables: DocxExtractedContent["tables"] = [];
  const mdBlocks: string[] = [];
  const textBlocks: string[] = [];
  let nodeIndex = 0;
  let pIdx = 0;
  let tIdx = 0;

  const body = childElementsByLocalName(parsed.doc.documentElement, "body")[0];
  if (body) {
    for (let i = 0; i < body.childNodes.length; i += 1) {
      const child = body.childNodes[i]!;
      if (child.nodeType !== 1) continue;
      const el = child as XmlElement;
      const local = el.localName ?? el.tagName.split(":").pop();
      if (local === "p") {
        const text = descendantText(el);
        const headingLevel = headingLevelFromParagraphEl(el);
        const pPr = childElementsByLocalName(el, "pPr")[0];
        const pStyle = pPr ? childElementsByLocalName(pPr, "pStyle")[0] : undefined;
        const styleId = pStyle?.getAttribute("w:val") ?? pStyle?.getAttribute("val") ?? undefined;
        const hasNum = pPr ? childElementsByLocalName(pPr, "numPr").length > 0 : false;
        paragraphs.push({
          nodeIndex,
          paragraphIndex: pIdx,
          text,
          ...(headingLevel !== undefined ? { headingLevel } : {}),
          ...(styleId ? { styleId } : {}),
        });
        if (text.trim().length > 0) {
          textBlocks.push(text);
          if (headingLevel !== undefined) {
            mdBlocks.push(`${"#".repeat(headingLevel)} ${text}`);
          } else if (hasNum) {
            mdBlocks.push(`- ${text}`);
          } else {
            mdBlocks.push(text);
          }
        }
        nodeIndex += 1;
        pIdx += 1;
      } else if (local === "tbl") {
        const rows = childElementsByLocalName(el, "tr").map((tr) =>
          childElementsByLocalName(tr, "tc").map((tc) =>
            childElementsByLocalName(tc, "p")
              .map((p) => descendantText(p))
              .join("\n"),
          ),
        );
        tables.push({ nodeIndex, tableIndex: tIdx, rows });
        mdBlocks.push(formatTableAsMarkdown(rows));
        textBlocks.push(rows.map((r) => r.join("\t")).join("\n"));
        nodeIndex += 1;
        tIdx += 1;
      }
    }
  }

  const readStoryTexts = (pattern: RegExp): string[] => {
    const out: string[] = [];
    for (const partName of Object.keys(archive).sort()) {
      if (!pattern.test(partName.toLowerCase())) continue;
      const p = parseXmlStrict(UTF8_DECODER.decode(archive[partName]!));
      if (!p.doc?.documentElement) continue;
      const text = childElementsByLocalName(p.doc.documentElement, "p")
        .map((pel) => descendantText(pel))
        .filter((t) => t.trim().length > 0)
        .join("\n");
      if (text) out.push(text);
    }
    return out;
  };

  const headers = readStoryTexts(/^word\/header\d*\.xml$/);
  const footers = readStoryTexts(/^word\/footer\d*\.xml$/);
  const comments: DocxExtractedContent["comments"] = [];
  if (archive["word/comments.xml"]) {
    const cp = parseXmlStrict(UTF8_DECODER.decode(archive["word/comments.xml"]));
    if (cp.doc?.documentElement) {
      for (const cEl of childElementsByLocalName(cp.doc.documentElement, "comment")) {
        const rawId = cEl.getAttribute("w:id") ?? cEl.getAttribute("id") ?? "";
        const id = Number.parseInt(rawId, 10);
        if (!Number.isFinite(id)) continue;
        const author = cEl.getAttribute("w:author") ?? cEl.getAttribute("author") ?? undefined;
        const text = childElementsByLocalName(cEl, "p")
          .map((pel) => descendantText(pel))
          .join("\n");
        comments.push({ id, author, text });
      }
    }
  }

  return {
    format: "docx",
    paragraphs,
    tables,
    headers,
    footers,
    comments,
    markdown: mdBlocks.filter(Boolean).join("\n\n"),
    text: textBlocks.filter(Boolean).join("\n"),
  };
}

/**
 * Extract structured content from raw `.docx` bytes or a `DocModel` in
 * `"markdown"`, `"text"`, or `"json"` format (used by `office/extractContent` / T31).
 */
export function extractDocxContent(
  bytesOrModel: Uint8Array | ArrayBuffer | DocModel,
  format: "markdown" | "text",
): string;
export function extractDocxContent(
  bytesOrModel: Uint8Array | ArrayBuffer | DocModel,
  format: "json",
): DocxExtractedContent;
export function extractDocxContent(
  bytesOrModel: Uint8Array | ArrayBuffer | DocModel,
  format?: DocxExtractFormat,
): string | DocxExtractedContent;
export function extractDocxContent(
  bytesOrModel: Uint8Array | ArrayBuffer | DocModel,
  format: DocxExtractFormat = "markdown",
): string | DocxExtractedContent {
  const extracted = isDocModel(bytesOrModel)
    ? extractFromDocModel(bytesOrModel)
    : extractFromDocxBytes(toUint8Array(bytesOrModel));
  if (format === "json") return extracted;
  if (format === "text") return extracted.text;
  return extracted.markdown;
}

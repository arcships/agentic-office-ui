// doc-model aggregation — builds DocModel from OOXML packages/bytes.
// Ported from upstream doc-model/src/index.ts (commit 6f70b92).

import type { OoxmlPackage } from "./ooxml-core";
import {
  mapsToWasmPackage,
  wasmBuildDocModelFromPackage,
  wasmPackageToMaps,
} from "./wasm";
import { parseDocx } from "./ooxml-core";

import { normalizeDocModel } from "./normalize";
import { resolveDocxRuntimeLimits } from "../resource-limits";
import { parseDocumentBackground } from "./page-background";
import { attachDocumentDefaults } from "./document-defaults";
import { parseNoteProperties } from "./note-properties";
import { enrichDocModelFormFields } from "./form-field-enrichment";
import { enrichDocModelDrawingObjects } from "./drawing-object-model";
import { enrichDocModelTypography } from "./model-enrichment";
import { parseParagraphCommentRanges } from "./comment-ranges";
import type {
  DocModel,
  DocNode,
  DocumentNoteProperties,
  ParagraphNode,
} from "./types";

function collectModelParagraphsInOrder(
  nodes: readonly DocNode[],
  out: ParagraphNode[]
): void {
  for (const node of nodes) {
    if (node.type === "paragraph") {
      out.push(node);
      continue;
    }
    for (const row of node.rows) {
      for (const cell of row.cells) {
        collectModelParagraphsInOrder(cell.nodes as DocNode[], out);
      }
    }
  }
}

function paragraphPlainTextForCommentRange(node: ParagraphNode): string {
  let text = "";
  for (const child of node.children) {
    if (child.type === "text") {
      text += child.text;
    }
  }
  return text;
}

/**
 * Recovers block-level `<w:commentRangeStart>` / `<w:commentRangeEnd>` markers
 * placed outside `<w:p>` (direct children of `<w:body>`, `<w:tc>`, or
 * `<w:sdtContent>`). Per-paragraph `sourceXml` never contains those sibling
 * markers, so without this pass those comments fall back to `nodeIndex: 0`
 * with no inline highlight.
 */
function attachBlockLevelCommentRangesForNodes(
  nodes: readonly DocNode[],
  partXml: string | undefined
): void {
  if (!partXml || !/commentRange(?:Start|End)\b/i.test(partXml)) {
    return;
  }

  const paragraphs: ParagraphNode[] = [];
  collectModelParagraphsInOrder(nodes, paragraphs);
  if (paragraphs.length === 0) {
    return;
  }

  // Scan outermost `<w:p>` elements and comment range markers outside
  // `<w:txbxContent>` and `<mc:Fallback>` in document order.
  const tokenPattern =
    /<(\/?)(?:w:txbxContent|mc:Fallback|w:p)\b[^>]*?(\/?)>|<w:commentRange(Start|End)\b[^>]*\bw:id=["'](-?\d+)["'][^>]*\/?>/gi;
  let skipDepth = 0;
  let pDepth = 0;
  let paragraphCursor = 0;
  const openBlockIds = new Set<number>();
  const pendingPointIds: number[] = [];
  const blockIdsByParagraphIndex = new Map<number, Set<number>>();
  const pointIdsByParagraphIndex = new Map<number, Set<number>>();

  let match: RegExpExecArray | null;
  while ((match = tokenPattern.exec(partXml)) !== null) {
    const raw = match[0];
    const isClose = match[1] === "/";
    const isSelfClose = match[2] === "/";
    const markerKind = match[3];

    if (markerKind) {
      if (skipDepth > 0 || pDepth > 0) {
        continue;
      }
      const commentId = Number.parseInt(match[4] ?? "", 10);
      if (!Number.isFinite(commentId)) continue;
      if (markerKind.toLowerCase() === "start") {
        openBlockIds.add(commentId);
      } else {
        if (openBlockIds.has(commentId)) {
          openBlockIds.delete(commentId);
          // Range opened and closed outside <w:p> without covering any paragraph:
          // remember it so we attach a point anchor to the next paragraph.
          let coveredAny = false;
          for (const set of blockIdsByParagraphIndex.values()) {
            if (set.has(commentId)) {
              coveredAny = true;
              break;
            }
          }
          if (!coveredAny) {
            pendingPointIds.push(commentId);
          }
        }
      }
      continue;
    }

    if (/^<\/?(?:w:txbxContent|mc:Fallback)\b/i.test(raw)) {
      if (isClose) {
        skipDepth = Math.max(0, skipDepth - 1);
      } else if (!isSelfClose) {
        skipDepth += 1;
      }
      continue;
    }

    if (skipDepth > 0) {
      continue;
    }

    // <w:p> open / close / self-closing
    if (isClose) {
      pDepth = Math.max(0, pDepth - 1);
      continue;
    }

    if (pDepth === 0) {
      const pIdx = paragraphCursor;
      paragraphCursor += 1;
      if (openBlockIds.size > 0) {
        const bucket = blockIdsByParagraphIndex.get(pIdx) ?? new Set<number>();
        openBlockIds.forEach((id) => bucket.add(id));
        blockIdsByParagraphIndex.set(pIdx, bucket);
      }
      if (pendingPointIds.length > 0) {
        const bucket = pointIdsByParagraphIndex.get(pIdx) ?? new Set<number>();
        pendingPointIds.forEach((id) => bucket.add(id));
        pointIdsByParagraphIndex.set(pIdx, bucket);
        pendingPointIds.length = 0;
      }
    }

    if (!isSelfClose) {
      pDepth += 1;
    }
  }

  if (pendingPointIds.length > 0 && paragraphCursor > 0) {
    const lastIdx = Math.min(paragraphCursor - 1, paragraphs.length - 1);
    const bucket = pointIdsByParagraphIndex.get(lastIdx) ?? new Set<number>();
    pendingPointIds.forEach((id) => bucket.add(id));
    pointIdsByParagraphIndex.set(lastIdx, bucket);
  }

  if (blockIdsByParagraphIndex.size === 0 && pointIdsByParagraphIndex.size === 0) {
    return;
  }

  const applyToParagraph = (
    paragraph: ParagraphNode,
    fullIds: ReadonlySet<number> | undefined,
    pointIds: ReadonlySet<number> | undefined
  ): void => {
    const text = paragraphPlainTextForCommentRange(paragraph);
    const existing = paragraph.commentRanges
      ? [...paragraph.commentRanges]
      : paragraph.sourceXml
      ? parseParagraphCommentRanges(paragraph.sourceXml, text.length)
      : [];
    const existingIds = new Set(existing.map((range) => range.commentId));
    let changed = false;

    if (fullIds) {
      for (const commentId of fullIds) {
        if (existingIds.has(commentId)) continue;
        existing.push({
          commentId,
          start: 0,
          end: text.length,
          anchorText: text.length > 0 ? text : undefined,
        });
        existingIds.add(commentId);
        changed = true;
      }
    }
    if (pointIds) {
      for (const commentId of pointIds) {
        if (existingIds.has(commentId)) continue;
        existing.push({
          commentId,
          start: 0,
          end: 0,
          anchorText: undefined,
        });
        existingIds.add(commentId);
        changed = true;
      }
    }

    if (changed) {
      existing.sort(
        (left, right) =>
          left.start - right.start || left.commentId - right.commentId
      );
      paragraph.commentRanges = existing;
    }
  };

  const touchedIndexes = new Set<number>([
    ...blockIdsByParagraphIndex.keys(),
    ...pointIdsByParagraphIndex.keys(),
  ]);
  for (const pIdx of touchedIndexes) {
    const paragraph = paragraphs[pIdx];
    if (!paragraph) continue;
    applyToParagraph(
      paragraph,
      blockIdsByParagraphIndex.get(pIdx),
      pointIdsByParagraphIndex.get(pIdx)
    );
  }
}

function attachBlockLevelCommentRanges(
  model: DocModel,
  pkg: OoxmlPackage
): DocModel {
  attachBlockLevelCommentRangesForNodes(
    model.nodes,
    pkg.parts.get(DOCUMENT_PART)?.content
  );
  for (const header of model.metadata.headerSections ?? []) {
    if (header.partName) {
      attachBlockLevelCommentRangesForNodes(
        header.nodes,
        pkg.parts.get(header.partName)?.content
      );
    }
  }
  for (const footer of model.metadata.footerSections ?? []) {
    if (footer.partName) {
      attachBlockLevelCommentRangesForNodes(
        footer.nodes,
        pkg.parts.get(footer.partName)?.content
      );
    }
  }
  return model;
}

export * from "./types";
export {
  cloneDocModel,
  cloneDocModelNodes,
  cloneDocModelSectionLists,
  cloneDocModelShallow,
  cloneDocNode,
} from "./clone";
export { normalizeDocModel } from "./normalize";

const SETTINGS_PART = "word/settings.xml";
const DOCUMENT_PART = "word/document.xml";

/**
 * The WASM model builder does not surface w:footnotePr / w:endnotePr, so the
 * document-wide note properties are read from word/settings.xml here. Section
 * level overrides stay in metadata.sections[].sectionPropertiesXml.
 */
function attachDocumentNoteProperties(
  model: DocModel,
  pkg: OoxmlPackage,
): DocModel {
  if (model.metadata.noteProperties) {
    return model;
  }
  const settingsXml = pkg.parts.get(SETTINGS_PART)?.content;
  const noteProperties: DocumentNoteProperties | undefined =
    parseNoteProperties(settingsXml);
  if (!noteProperties) {
    return model;
  }
  return {
    ...model,
    metadata: { ...model.metadata, noteProperties },
  };
}

/**
 * The WASM model builder only surfaces the solid w:background colour. Pattern
 * and shading fills need the raw document XML, so they are attached here
 * before normalization (both the main-thread and Worker import paths call
 * buildDocModel).
 */
function attachSectionMarginsFromRawDocument(
  model: DocModel,
  pkg: OoxmlPackage,
): DocModel {
  const documentXml = pkg.parts.get(DOCUMENT_PART)?.content;
  if (!documentXml) return model;
  const sectPrs = [...documentXml.matchAll(/<w:sectPr[\s\S]*?<\/w:sectPr>/g)].map((m) => m[0]);
  if (sectPrs.length === 0) return model;
  const pgMarBySect = sectPrs.map((sectPr) => sectPr.match(/<w:pgMar[^>]*>/)?.[0]);
  const metadata = { ...model.metadata };
  const sections = (metadata.sections ?? []).map((section, index) => {
    const pg = pgMarBySect[index] ?? pgMarBySect[pgMarBySect.length - 1];
    if (!pg || !section.sectionPropertiesXml?.includes("<w:pgMar")) return section;
    if (section.sectionPropertiesXml.includes(pg)) return section;
    return { ...section, sectionPropertiesXml: section.sectionPropertiesXml.replace(/<w:pgMar[^>]*>/, pg) };
  });
  metadata.sections = sections;
  const lastPg = pgMarBySect[pgMarBySect.length - 1];
  if (lastPg && metadata.sectionPropertiesXml?.includes("<w:pgMar") && !metadata.sectionPropertiesXml.includes(lastPg)) {
    metadata.sectionPropertiesXml = metadata.sectionPropertiesXml.replace(/<w:pgMar[^>]*>/, lastPg);
  }
  return { ...model, metadata };
}

function attachDocumentBackground(
  model: DocModel,
  pkg: OoxmlPackage,
): DocModel {
  const documentXml = pkg.parts.get(DOCUMENT_PART)?.content;
  const background = parseDocumentBackground(documentXml);
  if (!background) return model;

  const metadata = { ...model.metadata };
  if (!metadata.documentBackgroundColor && background.color) {
    metadata.documentBackgroundColor = background.color;
  }
  if (background.pattern) {
    metadata.documentBackgroundPattern = background.pattern;
  }
  return { ...model, metadata };
}

export async function buildDocModel(pkg: OoxmlPackage): Promise<DocModel> {
  const wasmPackage = mapsToWasmPackage({
    parts: pkg.parts,
    binaryAssets: pkg.binaryAssets,
  });
  const model = (await wasmBuildDocModelFromPackage(wasmPackage)) as DocModel;
  enrichDocModelFormFields(model);
  enrichDocModelTypography(model, pkg);
  return normalizeDocModel(
    attachBlockLevelCommentRanges(
      attachDocumentDefaults(
        attachDocumentBackground(
          attachSectionMarginsFromRawDocument(
            attachDocumentNoteProperties(
              enrichDocModelDrawingObjects(model, pkg),
              pkg,
            ),
            pkg,
          ),
          pkg,
        ),
        pkg,
      ),
      pkg,
    ),
  );
}

export async function buildDocModelFromBytes(
  bytes: ArrayBuffer | Uint8Array,
  options?: { fileName?: string },
): Promise<{
  package: OoxmlPackage;
  model: DocModel;
  sourceFormat?: string;
  defaultExportFormat?: "docx";
  isConvertedFromLegacy?: boolean;
}> {
  const payload = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  const buffer = payload.buffer.slice(
    payload.byteOffset,
    payload.byteOffset + payload.byteLength,
  ) as ArrayBuffer;
  // Route non-OOXML formats (.odt, .wps, .wpt, .doc, .dot, .rtf, .mht, Word 2003 XML)
  // through lazily imported clean-room converters producing editable starter `.docx`.
  const dispatch = await import("../viewer/format-dispatch");
  const converted = await dispatch.tryImportNonOoxmlDocument(
    buffer,
    resolveDocxRuntimeLimits(undefined),
    { fileName: options?.fileName },
  );
  if (converted) {
    return {
      package: converted.package,
      model: converted.model,
      sourceFormat: converted.sourceFormat,
      defaultExportFormat: converted.defaultExportFormat,
      isConvertedFromLegacy: converted.isConvertedFromLegacy,
    };
  }
  const pkg = await parseDocx(buffer);
  const model = await buildDocModel(pkg);
  return { package: pkg, model };
}

import type {
  DocModel,
  DocNode,
  ImageRunNode,
  ParagraphChildNode,
  ParagraphNode,
  TableCellContentNode,
  TableNode
} from "./types";
import { parseFloatingAnchorProperties } from "./anchor-properties";
import { parseParagraphCommentRanges } from "./comment-ranges";
import { sectionBreakFromSourceXml } from "./section-break";

function extractBalancedTagBlocks(
  xml: string,
  tagName: string
): Array<{ start: number; end: number }> {
  if (!xml || !xml.includes(`<${tagName}`)) {
    return [];
  }
  const escaped = tagName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const pattern = new RegExp(`<(\\/?)${escaped}\\b[^>]*?(\\/?)>`, "gi");
  const stack: number[] = [];
  const ranges: Array<{ start: number; end: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = pattern.exec(xml)) !== null) {
    const isClosing = match[1] === "/";
    const isSelfClosing = match[2] === "/";
    if (isClosing) {
      const start = stack.pop();
      if (start !== undefined && stack.length === 0) {
        ranges.push({ start, end: match.index + match[0].length });
      }
      continue;
    }
    if (isSelfClosing) {
      if (stack.length === 0) {
        ranges.push({ start: match.index, end: match.index + match[0].length });
      }
      continue;
    }
    stack.push(match.index);
  }
  return ranges;
}

function stripBalancedTagBlocks(xml: string, tagName: string): string {
  const ranges = extractBalancedTagBlocks(xml, tagName);
  if (ranges.length === 0) {
    return xml;
  }
  let result = "";
  let cursor = 0;
  for (const range of ranges) {
    if (range.start > cursor) {
      result += xml.slice(cursor, range.start);
    }
    cursor = Math.max(cursor, range.end);
  }
  return result + xml.slice(cursor);
}

/**
 * True only when the paragraph's own `<w:pPr>/<w:rPr>` contains a `<w:del>`
 * paragraph-mark revision (excluding `<w:pPrChange>` / `<w:rPrChange>` history
 * snapshots and body `<w:del>` content runs).
 *
 * The WASM importer currently sets `paragraphMarkDeleted: true` whenever a
 * paragraph has `<w:pPr><w:rPr>` followed anywhere later in `<w:p>` by a body
 * `<w:del>`. Checking the balanced `<w:pPr>/<w:rPr>` subtree eliminates those
 * false positives.
 */
export function sourceXmlHasDeletedParagraphMark(
  sourceXml: string | undefined
): boolean {
  if (!sourceXml || !/<w:pPr\b/i.test(sourceXml) || !/<w:del\b/i.test(sourceXml)) {
    return false;
  }
  const innerParagraphXml = sourceXml.replace(/^<w:p\b[^>]*>/i, "");
  for (const pPrRange of extractBalancedTagBlocks(innerParagraphXml, "w:pPr")) {
    const pPrXml = stripBalancedTagBlocks(
      innerParagraphXml.slice(pPrRange.start, pPrRange.end),
      "w:pPrChange"
    );
    const innerPPr = pPrXml.replace(/^<w:pPr\b[^>]*>/i, "");
    for (const rPrRange of extractBalancedTagBlocks(innerPPr, "w:rPr")) {
      const rPrXml = stripBalancedTagBlocks(
        innerPPr.slice(rPrRange.start, rPrRange.end),
        "w:rPrChange"
      );
      if (/<w:del\b[^>]*\/?>/i.test(rPrXml)) {
        return true;
      }
    }
  }
  return false;
}

function normalizeUint8Array(value: unknown): Uint8Array | undefined {
  if (value instanceof Uint8Array) {
    return value;
  }
  if (Array.isArray(value)) {
    return Uint8Array.from(value as number[]);
  }
  return undefined;
}

function normalizeParagraphChild(child: ParagraphChildNode): ParagraphChildNode {
  if (child.type !== "image") {
    return child;
  }

  const image = child as ImageRunNode;
  const data = normalizeUint8Array(image.data);
  const anchorProperties = image.floating
    ? parseFloatingAnchorProperties(image.sourceXml)
    : undefined;
  const floating = anchorProperties
    ? { ...image.floating, ...anchorProperties }
    : image.floating;
  const dataChanged = data !== image.data;
  const floatingChanged = floating !== image.floating;
  if (!dataChanged && !floatingChanged) {
    return child;
  }

  return {
    ...image,
    data,
    floating
  };
}

function normalizeTableCellContent(node: TableCellContentNode): TableCellContentNode {
  if (node.type === "table") {
    return normalizeDocNode(node) as TableCellContentNode;
  }

  return normalizeDocNode(node) as ParagraphNode;
}

function paragraphModelTextLength(node: ParagraphNode): number {
  let length = 0;
  for (const child of node.children) {
    if (child.type === "text") {
      length += child.text.length;
    }
  }
  return length;
}

/**
 * Captures `w:commentRangeStart` / `w:commentRangeEnd` as character offsets the
 * first time a parsed paragraph is normalized. The offsets live on the model so
 * highlights and comment cards survive the edits that clear `sourceXml`.
 */
function normalizeParagraphCommentRanges(
  node: ParagraphNode
): ParagraphNode["commentRanges"] {
  if (node.commentRanges) {
    return node.commentRanges;
  }
  if (!node.sourceXml || !/commentRange|commentReference/i.test(node.sourceXml)) {
    return undefined;
  }

  const ranges = parseParagraphCommentRanges(
    node.sourceXml,
    paragraphModelTextLength(node)
  );
  return ranges.length > 0 ? ranges : undefined;
}

function normalizeDocNode(node: DocNode): DocNode {
  if (node.type === "paragraph") {
    const paragraphMarkDeleted =
      node.paragraphMarkDeleted === true &&
      node.sourceXml &&
      !sourceXmlHasDeletedParagraphMark(node.sourceXml)
        ? undefined
        : node.paragraphMarkDeleted;
    return {
      ...node,
      paragraphMarkDeleted,
      sectionBreak:
        node.sectionBreak ?? sectionBreakFromSourceXml(node.sourceXml),
      commentRanges: normalizeParagraphCommentRanges(node),
      children: node.children.map(normalizeParagraphChild)
    };
  }

  return rebuildTable(node);
}

const MULTI_PARA_COMMENT_MARKER_PATTERN =
  /<w:commentRange(Start|End)\b[^>]*\bw:id=["'](-?\d+)["'][^>]*\/?>/gi;

function paragraphPlainText(node: ParagraphNode): string {
  let text = "";
  for (const child of node.children) {
    if (child.type === "text") {
      text += child.text;
    }
  }
  return text;
}

function walkParagraphsInNodes(
  nodes: DocNode[],
  visit: (paragraph: ParagraphNode) => void
): void {
  for (const node of nodes) {
    if (node.type === "paragraph") {
      visit(node);
      continue;
    }
    for (const row of node.rows) {
      for (const cell of row.cells) {
        walkParagraphsInNodes(cell.nodes as DocNode[], visit);
      }
    }
  }
}

/**
 * Propagates multi-paragraph comment ranges onto intermediate paragraphs that
 * lie completely between `<w:commentRangeStart w:id="X"/>` (in an earlier
 * paragraph) and `<w:commentRangeEnd w:id="X"/>` (in a later paragraph), so
 * middle paragraphs also receive inline comment highlights.
 */
function propagateMultiParagraphCommentRanges(nodes: DocNode[]): void {
  const openCommentIds = new Set<number>();

  walkParagraphsInNodes(nodes, (paragraph) => {
    const sourceXml = paragraph.sourceXml ?? "";
    const entryOpenIds = openCommentIds.size > 0 ? [...openCommentIds] : [];
    const ownCommentIds = new Set<number>();

    if (sourceXml && /commentRange/i.test(sourceXml)) {
      const scanXml = stripBalancedTagBlocks(sourceXml, "w:txbxContent");
      for (const match of scanXml.matchAll(MULTI_PARA_COMMENT_MARKER_PATTERN)) {
        const kind = (match[1] ?? "").toLowerCase();
        const commentId = Number.parseInt(match[2] ?? "", 10);
        if (!Number.isFinite(commentId)) continue;
        ownCommentIds.add(commentId);
        if (kind === "start") {
          openCommentIds.add(commentId);
        } else {
          openCommentIds.delete(commentId);
        }
      }
    }

    if (entryOpenIds.length === 0) {
      return;
    }

    const existingIds = new Set(
      (paragraph.commentRanges ?? []).map((range) => range.commentId)
    );
    const missingIds = entryOpenIds.filter(
      (id) => !ownCommentIds.has(id) && !existingIds.has(id)
    );
    if (missingIds.length === 0) {
      return;
    }

    const text = paragraphPlainText(paragraph);
    const additions = missingIds.map((commentId) => ({
      commentId,
      start: 0,
      end: text.length,
      anchorText: text.length > 0 ? text : undefined,
    }));
    const merged = [...(paragraph.commentRanges ?? []), ...additions].sort(
      (left, right) => left.start - right.start || left.commentId - right.commentId
    );
    paragraph.commentRanges = merged;
  });
}

/**
 * `w:tblGrid` widths of a table's stored markup, including the zero-width
 * columns the model builder drops from `columnWidthsTwips`.
 */
function sourceGridWidths(sourceXml: string): number[] | undefined {
  const grid = /<w:tblGrid\b[^>]*>([\s\S]*?)<\/w:tblGrid>/i.exec(sourceXml);
  if (!grid) return undefined;
  const widths: number[] = [];
  for (const match of grid[1].matchAll(/<w:gridCol\b[^>]*>/gi)) {
    const value = /\bw:w="(\d+)"/i.exec(match[0]);
    if (!value) return undefined;
    widths.push(Number(value[1]));
  }
  return widths.length > 0 ? widths : undefined;
}

/**
 * The model builder keeps cell spans in logical columns but drops zero-width
 * grid columns from `columnWidthsTwips`, which leaves a collapsed table with a
 * grid that disagrees with its own spans. Reattach the logical grid and the
 * collapsed-column marker so `prepareModelForSerialization` can project the
 * table after an edit; the stored markup still describes the table verbatim.
 *
 * Only a grid whose non-zero widths match what the builder kept is trusted, so
 * an unrelated `w:tblGrid` is never forced onto the model.
 */
function normalizeTableGridProvenance(table: TableNode): TableNode {
  const sourceXml = table.sourceXml;
  if (!sourceXml) return table;
  const style = table.style ?? {};
  let changed = false;
  let nextStyle = style;

  const widths = sourceGridWidths(sourceXml);
  if (widths && style.collapsedGridColumns === undefined) {
    const zeroColumns: number[] = [];
    const physicalWidths: number[] = [];
    widths.forEach((width, index) => {
      if (width === 0) zeroColumns.push(index);
      else physicalWidths.push(width);
    });
    const modelPhysical = (style.columnWidthsTwips ?? []).filter(
      (width) => width > 0
    );
    if (
      zeroColumns.length > 0 &&
      physicalWidths.length === modelPhysical.length &&
      physicalWidths.every((width, index) => width === modelPhysical[index])
    ) {
      nextStyle = {
        ...nextStyle,
        columnWidthsTwips: widths.slice(),
        collapsedGridColumns: zeroColumns
      };
      changed = true;
    }
  }

  if (nextStyle.styleId === undefined) {
    const styleId = /<w:tblStyle\b[^>]*w:val="([^"]+)"/i.exec(sourceXml)?.[1]?.trim();
    if (styleId) {
      nextStyle = {
        ...nextStyle,
        styleId,
        sourceStyleId: nextStyle.sourceStyleId ?? styleId
      };
      changed = true;
    }
  }

  return changed ? { ...table, style: nextStyle } : table;
}

function rebuildTable(node: TableNode): TableNode {
  return normalizeTableGridProvenance({
    ...node,
    rows: node.rows.map((row) => ({
      ...row,
      cells: row.cells.map((cell) => ({
        ...cell,
        nodes: cell.nodes.map(normalizeTableCellContent)
      }))
    }))
  });
}

export function normalizeDocModel(model: DocModel): DocModel {
  const nodes = model.nodes.map(normalizeDocNode);
  propagateMultiParagraphCommentRanges(nodes);
  const headerSections = model.metadata.headerSections.map((section) => {
    const sectionNodes = section.nodes.map(normalizeDocNode);
    propagateMultiParagraphCommentRanges(sectionNodes);
    return {
      ...section,
      nodes: sectionNodes
    };
  });
  const footerSections = model.metadata.footerSections.map((section) => {
    const sectionNodes = section.nodes.map(normalizeDocNode);
    propagateMultiParagraphCommentRanges(sectionNodes);
    return {
      ...section,
      nodes: sectionNodes
    };
  });
  const sections = normalizeDocumentSections(
    nodes,
    model.metadata,
    headerSections,
    footerSections
  );

  return {
    ...model,
    nodes,
    metadata: {
      ...model.metadata,
      headerSections,
      footerSections,
      sections,
      footnotes: model.metadata.footnotes?.map((note) => ({
        ...note,
        nodes: note.nodes?.map(normalizeDocNode)
      })),
      endnotes: model.metadata.endnotes?.map((note) => ({
        ...note,
        nodes: note.nodes?.map(normalizeDocNode)
      }))
    }
  };
}

/**
 * Rebuild metadata.sections from preserved paragraph markers when the importer
 * (or an older snapshot) did not provide section metadata. Existing imported
 * section entries stay authoritative.
 */
function normalizeDocumentSections(
  nodes: DocNode[],
  metadata: DocModel["metadata"],
  headerSections: DocModel["metadata"]["headerSections"],
  footerSections: DocModel["metadata"]["footerSections"]
): DocModel["metadata"]["sections"] {
  const normalizedSections = metadata.sections?.map((section) => ({
    ...section,
    headerSections: section.headerSections.map((header) => {
      const sectionNodes = header.nodes.map(normalizeDocNode);
      propagateMultiParagraphCommentRanges(sectionNodes);
      return {
        ...header,
        nodes: sectionNodes
      };
    }),
    footerSections: section.footerSections.map((footer) => {
      const sectionNodes = footer.nodes.map(normalizeDocNode);
      propagateMultiParagraphCommentRanges(sectionNodes);
      return {
        ...footer,
        nodes: sectionNodes
      };
    })
  }));

  if (normalizedSections && normalizedSections.length > 0) {
    return normalizedSections;
  }

  const markers: Array<{ startNodeIndex: number; sectionPropertiesXml: string }> = [];
  nodes.forEach((node, nodeIndex) => {
    if (node.type === "paragraph" && node.sectionBreak) {
      markers.push({
        startNodeIndex: nodeIndex + 1,
        sectionPropertiesXml: node.sectionBreak.sectionPropertiesXml
      });
    }
  });

  if (markers.length === 0) {
    return normalizedSections;
  }

  const sections: NonNullable<DocModel["metadata"]["sections"]> = [];
  let startNodeIndex = 0;
  for (const marker of markers) {
    sections.push({
      startNodeIndex,
      sectionPropertiesXml: marker.sectionPropertiesXml,
      headerSections,
      footerSections
    });
    startNodeIndex = marker.startNodeIndex;
  }
  sections.push({
    startNodeIndex,
    sectionPropertiesXml: metadata.sectionPropertiesXml,
    headerSections,
    footerSections
  });

  return sections;
}

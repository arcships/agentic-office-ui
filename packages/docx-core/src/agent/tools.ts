import {
  validateOfficeAgentToolCall,
  type DocxObjectLocator,
  type OfficeAgentToolCall,
  type OfficeAgentToolDefinition,
  type OfficeEditApplyMode,
} from "@arcships/office-interaction";
import { createDocxObjectIndex } from "../docx-object-index";
import { addDocumentComment, replyToDocumentComment } from "../editor/comment-ops";
import { collectTrackedChangesFromModel } from "../editor/helpers/tracked-changes";
import { paragraphText } from "../editor/helpers/paragraph-inspect";
import { paragraphLocationKey } from "../editor/helpers/text-mutation";
import type { ParagraphLocation } from "../editor/helpers/editor-types";
import {
  cloneDocModelShallow,
  cloneDocNode,
  cloneParagraph,
  cloneTextRun,
} from "../engine/clone";
import { remapParagraphCommentRanges } from "../engine/comment-ranges";
import { escapeXmlText } from "../engine/document-xml-patch";
import { paragraphTextContent } from "../engine/paragraph-text";
import {
  invalidateParagraphSourceXml,
  paragraphSectionPropertiesXml,
  shiftDocumentSectionStartNodeIndexes,
} from "../engine/section-break";
import type {
  DocModel,
  DocNode,
  FormFieldRunNode,
  HeadingLevel,
  ParagraphAlignment,
  ParagraphChildNode,
  ParagraphNode,
  TableCellNode,
  TableNode,
  TextRunNode,
  TextStyle,
} from "../engine/types";
import {
  serializeParagraphStyleToPPr,
  serializeTextRunXml,
  serializeTextStyleToRPr,
} from "./byte-preserving-export";
import type {
  DocxAgentToolExecutionOptions,
  DocxAgentToolExecutionResult,
  DocxAgentToolName,
  DocxAgentToolValidationResult,
} from "./types";

// ── Parameter schema building blocks ──────────────────────────────────────────

const NODE_INDEX_PROP = {
  type: "integer",
  minimum: 0,
  description: "Zero-based index into document body nodes (model.nodes).",
} as const;

const PARAGRAPH_INDEX_PROP = {
  type: "integer",
  minimum: 0,
  description: "Zero-based index among top-level body paragraphs.",
} as const;

const TABLE_INDEX_PROP = {
  type: "integer",
  minimum: 0,
  description: "Zero-based index among top-level body tables.",
} as const;

const SOURCE_ID_PROP = {
  type: "string",
  description: "Optional DocumentSourceGraph / object-index source node ID.",
} as const;

const LOCATOR_PROP = {
  type: "object",
  description: "Optional DocxObjectLocator addressing a paragraph, table, or range.",
} as const;

const MODE_PROP = {
  type: "string",
  enum: ["review", "immediate"],
  description: 'Apply mode: "review" emits OOXML tracked changes; "immediate" edits directly.',
} as const;

// ── 11 Typed Tool Definitions ─────────────────────────────────────────────────

const RAW_DOCX_AGENT_TOOLS: OfficeAgentToolDefinition[] = [
  {
    name: "read_document_outline",
    format: "docx",
    readOnly: true,
    description:
      "Return a concise outline of the DOCX document: headings, paragraph summaries, tables, sections, comments, form fields, and tracked changes.",
    parameters: {
      type: "object",
      properties: {
        includeTables: {
          type: "boolean",
          description: "Include table summaries (defaults to true).",
        },
        includeComments: {
          type: "boolean",
          description: "Include comment summaries (defaults to true).",
        },
        includeFormFields: {
          type: "boolean",
          description: "Include form field inventory (defaults to true).",
        },
        includeTrackedChanges: {
          type: "boolean",
          description: "Include tracked change summaries (defaults to true).",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "read_paragraphs",
    format: "docx",
    readOnly: true,
    description:
      "Read paragraph text, styles, runs, tracked changes, and comments for selected paragraphs or a range.",
    parameters: {
      type: "object",
      properties: {
        nodeIndexes: {
          type: "array",
          description: "Explicit body node indexes to read.",
        },
        startIndex: {
          type: "integer",
          minimum: 0,
          description: "Start body node index (or paragraph index when rangeByParagraph=true).",
        },
        count: {
          type: "integer",
          minimum: 1,
          maximum: 500,
          description: "Maximum number of paragraphs to return (defaults to 20).",
        },
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        includeRuns: {
          type: "boolean",
          description: "Include individual text/form-field/drawing runs (defaults to false).",
        },
        includeStyles: {
          type: "boolean",
          description: "Include paragraph style objects (defaults to true).",
        },
        includeTrackedChanges: {
          type: "boolean",
          description: "Include tracked changes anchored to each paragraph (defaults to true).",
        },
        includeComments: {
          type: "boolean",
          description: "Include comments anchored to each paragraph (defaults to true).",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "read_table",
    format: "docx",
    readOnly: true,
    description:
      "Read rows and cell contents of a body table addressed by tableIndex, nodeIndex, sourceId, or DocxObjectLocator.",
    parameters: {
      type: "object",
      properties: {
        tableIndex: TABLE_INDEX_PROP,
        nodeIndex: NODE_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        startRow: {
          type: "integer",
          minimum: 0,
          description: "First row index to return (defaults to 0).",
        },
        maxRows: {
          type: "integer",
          minimum: 1,
          maximum: 500,
          description: "Maximum rows to return (defaults to 100).",
        },
        includeCellStyles: {
          type: "boolean",
          description: "Include cell style metadata (defaults to false).",
        },
      },
      additionalProperties: false,
    },
  },
  {
    name: "replace_paragraph_text",
    format: "docx",
    readOnly: false,
    description:
      'Replace full paragraph text or matching substrings. In "review" mode emits live OOXML w:del/w:ins tracked changes in memory.',
    parameters: {
      type: "object",
      properties: {
        nodeIndex: NODE_INDEX_PROP,
        paragraphIndex: PARAGRAPH_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        text: {
          type: "string",
          description: "Replacement text.",
        },
        searchText: {
          type: "string",
          minLength: 1,
          description: "Optional substring to replace inside the paragraph instead of the whole paragraph.",
        },
        matchAll: {
          type: "boolean",
          description: "Replace all occurrences of searchText (defaults to false).",
        },
        mode: MODE_PROP,
      },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_paragraph",
    format: "docx",
    readOnly: false,
    description:
      'Insert a new paragraph at a specified body position. In "review" mode marks the inserted content with OOXML w:ins.',
    parameters: {
      type: "object",
      properties: {
        text: {
          type: "string",
          description: "Plain text of the inserted paragraph.",
        },
        index: {
          type: "integer",
          minimum: 0,
          description: "Exact insertion index into model.nodes.",
        },
        afterNodeIndex: NODE_INDEX_PROP,
        beforeNodeIndex: NODE_INDEX_PROP,
        headingLevel: {
          type: "integer",
          minimum: 1,
          maximum: 6,
          description: "Optional heading level (1-6).",
        },
        styleId: {
          type: "string",
          description: "Optional OOXML paragraph styleId.",
        },
        align: {
          type: "string",
          enum: ["left", "center", "right", "justify", "both", "distribute", "start", "end"],
          description: "Optional paragraph alignment.",
        },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        mode: MODE_PROP,
      },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "delete_paragraph",
    format: "docx",
    readOnly: false,
    description:
      'Delete a top-level paragraph. In "review" mode wraps content in OOXML w:del and marks the paragraph mark deleted.',
    parameters: {
      type: "object",
      properties: {
        nodeIndex: NODE_INDEX_PROP,
        paragraphIndex: PARAGRAPH_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        mode: MODE_PROP,
      },
      additionalProperties: false,
    },
  },
  {
    name: "format_text_range",
    format: "docx",
    readOnly: false,
    description:
      'Apply run and/or paragraph formatting to a character range in a paragraph. In "review" mode emits w:rPrChange / w:pPrChange.',
    parameters: {
      type: "object",
      properties: {
        nodeIndex: NODE_INDEX_PROP,
        paragraphIndex: PARAGRAPH_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        start: {
          type: "integer",
          minimum: 0,
          description: "Inclusive UTF-16 start offset (defaults to 0).",
        },
        end: {
          type: "integer",
          minimum: 0,
          description: "Exclusive UTF-16 end offset (defaults to paragraph length).",
        },
        bold: { type: "boolean" },
        italic: { type: "boolean" },
        underline: { type: "boolean" },
        strike: { type: "boolean" },
        color: { type: "string" },
        highlight: { type: "string" },
        fontFamily: { type: "string" },
        fontSizePt: { type: "number", minimum: 1 },
        link: { type: "string" },
        align: {
          type: "string",
          enum: ["left", "center", "right", "justify", "both", "distribute", "start", "end"],
        },
        headingLevel: {
          type: "integer",
          minimum: 1,
          maximum: 6,
        },
        mode: MODE_PROP,
      },
      additionalProperties: false,
    },
  },
  {
    name: "edit_table_cells",
    format: "docx",
    readOnly: false,
    description:
      'Edit one or more table cell texts. In "review" mode emits OOXML w:del/w:ins inside each edited cell paragraph.',
    parameters: {
      type: "object",
      properties: {
        tableIndex: TABLE_INDEX_PROP,
        nodeIndex: NODE_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        cells: {
          type: "array",
          minItems: 1,
          description: "Array of { rowIndex, cellIndex, text, paragraphIndex? } edits.",
        },
        mode: MODE_PROP,
      },
      required: ["cells"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_table_row",
    format: "docx",
    readOnly: false,
    description:
      'Insert a row into a body table with optional initial cell values. In "review" mode wraps inserted cell text in OOXML w:ins.',
    parameters: {
      type: "object",
      properties: {
        tableIndex: TABLE_INDEX_PROP,
        nodeIndex: NODE_INDEX_PROP,
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        rowIndex: {
          type: "integer",
          minimum: 0,
          description: "Reference row index (defaults to last row).",
        },
        position: {
          type: "string",
          enum: ["above", "below"],
          description: 'Insert "above" or "below" rowIndex (defaults to "below").',
        },
        values: {
          type: "array",
          description: "Optional plain-text values for each cell of the inserted row.",
        },
        mode: MODE_PROP,
      },
      additionalProperties: false,
    },
  },
  {
    name: "add_comment",
    format: "docx",
    readOnly: false,
    description:
      "Add a comment anchored to a paragraph or table cell text range (or reply to an existing comment via parentId).",
    parameters: {
      type: "object",
      properties: {
        nodeIndex: NODE_INDEX_PROP,
        paragraphIndex: PARAGRAPH_INDEX_PROP,
        tableIndex: TABLE_INDEX_PROP,
        rowIndex: { type: "integer", minimum: 0 },
        cellIndex: { type: "integer", minimum: 0 },
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        start: { type: "integer", minimum: 0 },
        end: { type: "integer", minimum: 0 },
        text: {
          type: "string",
          minLength: 1,
          description: "Comment body text.",
        },
        author: { type: "string" },
        initials: { type: "string" },
        date: { type: "string" },
        parentId: {
          type: "integer",
          minimum: 0,
          description: "If set, append a reply to the specified comment id.",
        },
      },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "set_form_field",
    format: "docx",
    readOnly: false,
    description:
      "Set value or checked state of a DOCX form field (text, date, dropdown, or checkbox), addressed by fieldTag/fieldName/fieldTitle/fieldId or location.",
    parameters: {
      type: "object",
      properties: {
        nodeIndex: NODE_INDEX_PROP,
        paragraphIndex: PARAGRAPH_INDEX_PROP,
        tableIndex: TABLE_INDEX_PROP,
        rowIndex: { type: "integer", minimum: 0 },
        cellIndex: { type: "integer", minimum: 0 },
        childIndex: { type: "integer", minimum: 0 },
        fieldTag: { type: "string" },
        fieldName: { type: "string" },
        fieldTitle: { type: "string" },
        fieldId: { type: "integer" },
        sourceId: SOURCE_ID_PROP,
        locator: LOCATOR_PROP,
        value: { type: "string" },
        checked: { type: "boolean" },
        mode: MODE_PROP,
      },
      additionalProperties: false,
    },
  },
];

export const DOCX_AGENT_TOOLS: readonly OfficeAgentToolDefinition[] = Object.freeze(
  RAW_DOCX_AGENT_TOOLS.map((tool) => Object.freeze(tool)),
);

const TOOL_MAP = new Map<string, OfficeAgentToolDefinition>(
  DOCX_AGENT_TOOLS.map((tool) => [tool.name, tool]),
);

export function getDocxAgentToolDefinition(
  name: string,
): OfficeAgentToolDefinition | undefined {
  return TOOL_MAP.get(name);
}

export function validateDocxAgentToolCall(
  call: OfficeAgentToolCall,
): DocxAgentToolValidationResult {
  const definition = TOOL_MAP.get(call.tool);
  if (!definition) {
    return { ok: false, errors: [`Unknown DOCX agent tool: "${call.tool}"`] };
  }
  const base = validateOfficeAgentToolCall(definition, call);
  if (!base.ok) return base;

  const extraErrors: string[] = [];
  const args = call.args;

  if (call.tool === "edit_table_cells") {
    const cells = args.cells;
    if (!Array.isArray(cells) || cells.length === 0) {
      extraErrors.push('parameter "cells" must be a non-empty array');
    } else {
      cells.forEach((entry, idx) => {
        if (!entry || typeof entry !== "object" || Array.isArray(entry)) {
          extraErrors.push(`cells[${idx}] must be an object`);
          return;
        }
        const item = entry as Record<string, unknown>;
        if (!Number.isInteger(item.rowIndex) || (item.rowIndex as number) < 0) {
          extraErrors.push(`cells[${idx}].rowIndex must be a non-negative integer`);
        }
        if (!Number.isInteger(item.cellIndex) || (item.cellIndex as number) < 0) {
          extraErrors.push(`cells[${idx}].cellIndex must be a non-negative integer`);
        }
        if (typeof item.text !== "string") {
          extraErrors.push(`cells[${idx}].text must be a string`);
        }
        if (
          item.paragraphIndex !== undefined &&
          (!Number.isInteger(item.paragraphIndex) || (item.paragraphIndex as number) < 0)
        ) {
          extraErrors.push(`cells[${idx}].paragraphIndex must be a non-negative integer`);
        }
      });
    }
  }

  if (call.tool === "set_form_field") {
    if (args.value === undefined && args.checked === undefined) {
      extraErrors.push('at least one of "value" or "checked" is required');
    }
  }

  if (call.tool === "read_paragraphs" && Array.isArray(args.nodeIndexes)) {
    args.nodeIndexes.forEach((v, idx) => {
      if (!Number.isInteger(v) || (v as number) < 0) {
        extraErrors.push(`nodeIndexes[${idx}] must be a non-negative integer`);
      }
    });
  }

  if (call.tool === "format_text_range") {
    if (
      typeof args.start === "number" &&
      typeof args.end === "number" &&
      args.end < args.start
    ) {
      extraErrors.push('"end" must be >= "start"');
    }
  }

  return extraErrors.length === 0
    ? base
    : { ok: false, errors: [...base.errors, ...extraErrors] };
}

// ── Revision ID allocator & XML helpers ───────────────────────────────────────

function escapeXmlAttr(value: string): string {
  return escapeXmlText(value).replace(/"/g, "&quot;");
}

function scanMaxRevisionId(model: DocModel): number {
  let maxId = 0;
  const scanXml = (xml: string | undefined): void => {
    if (!xml) return;
    for (const match of xml.matchAll(/<w:(?:ins|del|moveFrom|moveTo|rPrChange|pPrChange|tblPrChange|trPrChange|tcPrChange|cellIns|cellDel)\b[^>]*\bw:id="(\d+)"/gi)) {
      const id = Number.parseInt(match[1] ?? "", 10);
      if (Number.isFinite(id) && id > maxId) maxId = id;
    }
  };
  const visitNodes = (nodes: readonly DocNode[]): void => {
    for (const node of nodes) {
      scanXml(node.sourceXml);
      if (node.type === "table") {
        for (const row of node.rows) {
          for (const cell of row.cells) {
            visitNodes(cell.nodes);
          }
        }
      }
    }
  };
  visitNodes(model.nodes);
  return maxId;
}

function createRevisionIdGenerator(
  model: DocModel,
  external?: () => number,
): () => number {
  if (external) return external;
  let counter = Math.max(1000, scanMaxRevisionId(model));
  return () => {
    counter += 1;
    return counter;
  };
}

function extractParagraphOpenTag(sourceXml: string | undefined): string {
  if (!sourceXml) return "<w:p>";
  const match = /^<w:p\b[^>]*>/i.exec(sourceXml.trimStart());
  return match ? match[0] : "<w:p>";
}

function extractParagraphPPr(paragraph: ParagraphNode): string {
  const sourceXml = paragraph.sourceXml;
  if (sourceXml) {
    const match = /<w:pPr\b[\s\S]*?<\/w:pPr>|<w:pPr\b[^>]*\/>/i.exec(sourceXml);
    if (match) return match[0];
  }
  return serializeParagraphStyleToPPr(
    paragraph.style,
    paragraphSectionPropertiesXml(paragraph),
  );
}

function computeTextDiff(
  oldText: string,
  newText: string,
): { prefix: string; removed: string; inserted: string; suffix: string } {
  if (oldText === newText) {
    return { prefix: oldText, removed: "", inserted: "", suffix: "" };
  }
  let prefixLen = 0;
  const maxPrefix = Math.min(oldText.length, newText.length);
  while (prefixLen < maxPrefix && oldText[prefixLen] === newText[prefixLen]) {
    prefixLen += 1;
  }
  let suffixLen = 0;
  const maxSuffix = Math.min(oldText.length - prefixLen, newText.length - prefixLen);
  while (
    suffixLen < maxSuffix &&
    oldText[oldText.length - 1 - suffixLen] === newText[newText.length - 1 - suffixLen]
  ) {
    suffixLen += 1;
  }
  return {
    prefix: oldText.slice(0, prefixLen),
    removed: oldText.slice(prefixLen, oldText.length - suffixLen),
    inserted: newText.slice(prefixLen, newText.length - suffixLen),
    suffix: suffixLen > 0 ? oldText.slice(oldText.length - suffixLen) : "",
  };
}

function firstTextStyle(paragraph: ParagraphNode): TextStyle | undefined {
  for (const child of paragraph.children) {
    if (child.type === "text" && child.style) return { ...child.style };
  }
  return undefined;
}

function buildReviewDiffParagraph(
  paragraph: ParagraphNode,
  oldText: string,
  newText: string,
  diff: { prefix: string; removed: string; inserted: string; suffix: string },
  meta: { author: string; date: string; nextRevisionId: () => number },
): { paragraph: ParagraphNode; expectedAnchors: string[] } {
  const baseStyle = firstTextStyle(paragraph);
  const openTag = extractParagraphOpenTag(paragraph.sourceXml);
  const pPr = extractParagraphPPr(paragraph);
  const expectedAnchors: string[] = [];

  const nextChildren: ParagraphChildNode[] = [];
  const xmlParts: string[] = [];

  const pushVisibleText = (text: string): void => {
    if (!text) return;
    const run: TextRunNode = {
      type: "text",
      text,
      ...(baseStyle ? { style: { ...baseStyle } } : {}),
    };
    nextChildren.push(run);
    xmlParts.push(serializeTextRunXml(run, "w:t"));
  };

  pushVisibleText(diff.prefix);

  if (diff.removed) {
    const delId = meta.nextRevisionId();
    expectedAnchors.push(`deletion-${delId}`);
    const delRun: TextRunNode = {
      type: "text",
      text: diff.removed,
      ...(baseStyle ? { style: { ...baseStyle } } : {}),
    };
    xmlParts.push(
      `<w:del w:id="${delId}" w:author="${escapeXmlAttr(meta.author)}" w:date="${escapeXmlAttr(meta.date)}">` +
        serializeTextRunXml(delRun, "w:delText") +
        `</w:del>`,
    );
  }

  if (diff.inserted) {
    const insId = meta.nextRevisionId();
    expectedAnchors.push(`insertion-${insId}`);
    const insRun: TextRunNode = {
      type: "text",
      text: diff.inserted,
      ...(baseStyle ? { style: { ...baseStyle } } : {}),
    };
    nextChildren.push(insRun);
    xmlParts.push(
      `<w:ins w:id="${insId}" w:author="${escapeXmlAttr(meta.author)}" w:date="${escapeXmlAttr(meta.date)}">` +
        serializeTextRunXml(insRun, "w:t") +
        `</w:ins>`,
    );
  }

  pushVisibleText(diff.suffix);

  if (nextChildren.length === 0) {
    nextChildren.push({
      type: "text",
      text: "",
      ...(baseStyle ? { style: { ...baseStyle } } : {}),
    });
  }

  const nextParagraph: ParagraphNode = {
    ...paragraph,
    children: nextChildren,
    commentRanges: remapParagraphCommentRanges(oldText, newText, paragraph.commentRanges),
    sourceXml: `${openTag}${pPr}${xmlParts.join("")}</w:p>`,
  };
  return { paragraph: nextParagraph, expectedAnchors };
}

function resolveRevisionIdsByAnchors(
  model: DocModel,
  location: ParagraphLocation,
  anchors: readonly string[],
): string[] {
  if (anchors.length === 0) return [];
  const anchorSet = new Set(anchors);
  const locationKey = paragraphLocationKey(location);
  return collectTrackedChangesFromModel(model)
    .filter(
      (change) =>
        paragraphLocationKey(change.location) === locationKey &&
        change.inlineAnchorId !== undefined &&
        anchorSet.has(change.inlineAnchorId),
    )
    .map((change) => change.id);
}

// ── Addressing & locator resolution ───────────────────────────────────────────

function bodyParagraphNodeIndexes(model: DocModel): number[] {
  const out: number[] = [];
  for (let i = 0; i < model.nodes.length; i += 1) {
    if (model.nodes[i]?.type === "paragraph") out.push(i);
  }
  return out;
}

function bodyTableNodeIndexes(model: DocModel): number[] {
  const out: number[] = [];
  for (let i = 0; i < model.nodes.length; i += 1) {
    if (model.nodes[i]?.type === "table") out.push(i);
  }
  return out;
}

function resolveSourceIdToNodeIndex(model: DocModel, sourceId: string): number | undefined {
  const index = createDocxObjectIndex({
    model,
    revision: { format: "docx", documentId: "agent", revision: "0" },
  });
  const block = index.blockBySourceId.get(sourceId);
  if (!block) return undefined;
  const firstSegment = block.details.modelPath?.[0];
  if (firstSegment && Number.isInteger(firstSegment.index)) {
    return firstSegment.index;
  }
  return block.details.nodeIndex;
}

function resolveLocatorToLocation(
  model: DocModel,
  locator: unknown,
): { nodeIndex: number; rowIndex?: number; cellIndex?: number; paragraphIndex?: number } | undefined {
  if (!locator || typeof locator !== "object") return undefined;
  const loc = locator as Partial<DocxObjectLocator> & {
    nodeIndex?: number;
    paragraphIndex?: number;
    tableIndex?: number;
    sourceId?: string;
  };
  if (typeof loc.nodeIndex === "number" && Number.isInteger(loc.nodeIndex)) {
    return { nodeIndex: loc.nodeIndex };
  }
  if (typeof loc.sourceId === "string" && loc.sourceId.trim()) {
    const resolved = resolveSourceIdToNodeIndex(model, loc.sourceId.trim());
    return resolved !== undefined ? { nodeIndex: resolved } : undefined;
  }
  if (loc.kind === "structure" && Array.isArray(loc.path) && loc.path.length > 0) {
    const first = loc.path[0]!;
    if (first.kind === "paragraph") {
      return { nodeIndex: first.index };
    }
    if (first.kind === "table") {
      const row = loc.path[1]?.kind === "row" ? loc.path[1].index : undefined;
      const cell = loc.path[2]?.kind === "cell" ? loc.path[2].index : undefined;
      const para = loc.path[3]?.kind === "paragraph" ? loc.path[3].index : undefined;
      return { nodeIndex: first.index, rowIndex: row, cellIndex: cell, paragraphIndex: para };
    }
  }
  if (loc.kind === "text-range" && loc.start) {
    const first = loc.start.path?.[0];
    if (first?.kind === "paragraph") return { nodeIndex: first.index };
    if (first?.kind === "table") {
      return {
        nodeIndex: first.index,
        rowIndex: loc.start.path[1]?.kind === "row" ? loc.start.path[1].index : undefined,
        cellIndex: loc.start.path[2]?.kind === "cell" ? loc.start.path[2].index : undefined,
        paragraphIndex: loc.start.path[3]?.kind === "paragraph" ? loc.start.path[3].index : undefined,
      };
    }
  }
  if (typeof loc.tableIndex === "number" && Number.isInteger(loc.tableIndex)) {
    const tables = bodyTableNodeIndexes(model);
    const nodeIndex = tables[loc.tableIndex];
    if (nodeIndex !== undefined) return { nodeIndex };
  }
  if (typeof loc.paragraphIndex === "number" && Number.isInteger(loc.paragraphIndex)) {
    const paras = bodyParagraphNodeIndexes(model);
    const nodeIndex = paras[loc.paragraphIndex];
    if (nodeIndex !== undefined) return { nodeIndex };
  }
  return undefined;
}

function resolveParagraphNodeIndex(
  model: DocModel,
  args: Readonly<Record<string, unknown>>,
): { nodeIndex: number; paragraph: ParagraphNode; paragraphIndex: number } | { error: string } {
  const paras = bodyParagraphNodeIndexes(model);
  let nodeIndex: number | undefined;

  if (typeof args.nodeIndex === "number" && Number.isInteger(args.nodeIndex)) {
    nodeIndex = args.nodeIndex;
  } else if (typeof args.sourceId === "string" && args.sourceId.trim()) {
    nodeIndex = resolveSourceIdToNodeIndex(model, args.sourceId.trim());
    if (nodeIndex === undefined) {
      return { error: `Source ID not found: "${args.sourceId}"` };
    }
  } else if (args.locator !== undefined) {
    const resolved = resolveLocatorToLocation(model, args.locator);
    if (!resolved) {
      return { error: "Could not resolve paragraph locator." };
    }
    nodeIndex = resolved.nodeIndex;
  } else if (typeof args.paragraphIndex === "number" && Number.isInteger(args.paragraphIndex)) {
    nodeIndex = paras[args.paragraphIndex];
    if (nodeIndex === undefined) {
      return { error: `Paragraph index out of range: ${args.paragraphIndex}` };
    }
  }

  if (nodeIndex === undefined) {
    return { error: "Specify nodeIndex, paragraphIndex, sourceId, or locator." };
  }
  const node = model.nodes[nodeIndex];
  if (!node || node.type !== "paragraph") {
    return { error: `Body node ${nodeIndex} is not a paragraph.` };
  }
  const paragraphIndex = paras.indexOf(nodeIndex);
  return { nodeIndex, paragraph: node, paragraphIndex };
}

function resolveTableNodeIndex(
  model: DocModel,
  args: Readonly<Record<string, unknown>>,
): { nodeIndex: number; table: TableNode; tableIndex: number } | { error: string } {
  const tables = bodyTableNodeIndexes(model);
  let nodeIndex: number | undefined;

  if (typeof args.nodeIndex === "number" && Number.isInteger(args.nodeIndex)) {
    nodeIndex = args.nodeIndex;
  } else if (typeof args.sourceId === "string" && args.sourceId.trim()) {
    nodeIndex = resolveSourceIdToNodeIndex(model, args.sourceId.trim());
    if (nodeIndex === undefined) {
      return { error: `Source ID not found: "${args.sourceId}"` };
    }
  } else if (args.locator !== undefined) {
    const resolved = resolveLocatorToLocation(model, args.locator);
    if (!resolved) {
      return { error: "Could not resolve table locator." };
    }
    nodeIndex = resolved.nodeIndex;
  } else if (typeof args.tableIndex === "number" && Number.isInteger(args.tableIndex)) {
    nodeIndex = tables[args.tableIndex];
    if (nodeIndex === undefined) {
      return { error: `Table index out of range: ${args.tableIndex}` };
    }
  }

  if (nodeIndex === undefined) {
    return { error: "Specify tableIndex, nodeIndex, sourceId, or locator." };
  }
  const node = model.nodes[nodeIndex];
  if (!node || node.type !== "table") {
    return { error: `Body node ${nodeIndex} is not a table.` };
  }
  return { nodeIndex, table: node, tableIndex: tables.indexOf(nodeIndex) };
}

function cellPlainText(cell: TableCellNode): string {
  return cell.nodes
    .map((child) => (child.type === "paragraph" ? paragraphText(child) : ""))
    .filter((t) => t.length > 0)
    .join("\n");
}

function tableColumnCount(table: TableNode): number {
  return table.rows.reduce(
    (max, row) =>
      Math.max(
        max,
        row.cells.reduce((sum, cell) => sum + (cell.style?.gridSpan ?? 1), 0),
      ),
    0,
  );
}

function collectFormFields(model: DocModel): Array<{
  location: ParagraphLocation & { childIndex: number };
  field: FormFieldRunNode;
}> {
  const results: Array<{
    location: ParagraphLocation & { childIndex: number };
    field: FormFieldRunNode;
  }> = [];
  model.nodes.forEach((node, nodeIndex) => {
    if (node.type === "paragraph") {
      node.children.forEach((child, childIndex) => {
        if (child.type === "form-field") {
          results.push({ location: { kind: "paragraph", nodeIndex, childIndex }, field: child });
        }
      });
      return;
    }
    node.rows.forEach((row, rowIndex) => {
      row.cells.forEach((cell, cellIndex) => {
        cell.nodes.forEach((cellNode, paragraphIndex) => {
          if (cellNode.type !== "paragraph") return;
          cellNode.children.forEach((child, childIndex) => {
            if (child.type === "form-field") {
              results.push({
                location: {
                  kind: "table-cell",
                  tableIndex: nodeIndex,
                  rowIndex,
                  cellIndex,
                  paragraphIndex,
                  childIndex,
                },
                field: child,
              });
            }
          });
        });
      });
    });
  });
  return results;
}

function truncatePreview(text: string, limit = 120): string {
  const compact = text.replace(/\s+/g, " ").trim();
  return compact.length > limit ? `${compact.slice(0, limit - 1)}…` : compact;
}

function replaceTextInRunsPreserveStyle(
  paragraph: ParagraphNode,
  oldText: string,
  newText: string,
): ParagraphChildNode[] {
  const textIndices: number[] = [];
  const runs: TextRunNode[] = [];
  paragraph.children.forEach((child, idx) => {
    if (child.type === "text") {
      textIndices.push(idx);
      runs.push(cloneTextRun(child));
    }
  });
  if (runs.length === 0) {
    return [...paragraph.children, { type: "text", text: newText }];
  }
  const diff = computeTextDiff(oldText, newText);
  const removeStart = diff.prefix.length;
  const removeEnd = oldText.length - diff.suffix.length;

  let cursor = 0;
  let inserted = false;
  const nextRuns: TextRunNode[] = [];
  for (const run of runs) {
    const start = cursor;
    const end = start + run.text.length;
    cursor = end;
    if (end <= removeStart || start >= removeEnd) {
      if (!inserted && start === removeStart && diff.inserted) {
        nextRuns.push({
          type: "text",
          text: diff.inserted,
          ...(run.style ? { style: { ...run.style } } : {}),
        });
        inserted = true;
      }
      nextRuns.push(run);
      continue;
    }
    const before = run.text.slice(0, Math.max(0, removeStart - start));
    const after = run.text.slice(Math.min(run.text.length, Math.max(0, removeEnd - start)));
    if (before) nextRuns.push({ ...run, text: before });
    if (!inserted && diff.inserted) {
      nextRuns.push({
        type: "text",
        text: diff.inserted,
        ...(run.style ? { style: { ...run.style } } : {}),
      });
      inserted = true;
    }
    if (after) nextRuns.push({ ...run, text: after });
  }
  if (!inserted && diff.inserted) {
    const lastStyle = runs[runs.length - 1]?.style;
    nextRuns.push({
      type: "text",
      text: diff.inserted,
      ...(lastStyle ? { style: { ...lastStyle } } : {}),
    });
  }

  const mergedRuns: TextRunNode[] = [];
  for (const run of nextRuns) {
    const prev = mergedRuns[mergedRuns.length - 1];
    if (
      prev &&
      !prev.noteReference &&
      !run.noteReference &&
      prev.link === run.link &&
      JSON.stringify(prev.style ?? {}) === JSON.stringify(run.style ?? {})
    ) {
      prev.text += run.text;
    } else {
      mergedRuns.push(run);
    }
  }

  const nonTextChildren = paragraph.children.filter((c) => c.type !== "text");
  if (nonTextChildren.length === 0) {
    return mergedRuns.length > 0 ? mergedRuns : [{ type: "text", text: "" }];
  }
  // Keep non-text children in original order, placing updated runs at the first text slot.
  const out: ParagraphChildNode[] = [];
  let emittedRuns = false;
  paragraph.children.forEach((child) => {
    if (child.type === "text") {
      if (!emittedRuns) {
        out.push(...mergedRuns);
        emittedRuns = true;
      }
    } else {
      out.push(child);
    }
  });
  return out;
}

function splitParagraphChildrenAtOffsets(
  children: readonly ParagraphChildNode[],
  start: number,
  end: number,
): { children: ParagraphChildNode[]; selectedTextIndexes: number[] } {
  const out: ParagraphChildNode[] = [];
  const selectedTextIndexes: number[] = [];
  let cursor = 0;

  for (const child of children) {
    if (child.type !== "text") {
      out.push(child);
      continue;
    }
    const len = child.text.length;
    const cStart = cursor;
    const cEnd = cStart + len;
    cursor = cEnd;

    if (len === 0 || cEnd <= start || cStart >= end) {
      out.push(cloneTextRun(child));
      continue;
    }

    const localStart = Math.max(0, start - cStart);
    const localEnd = Math.min(len, end - cStart);
    if (localStart > 0) {
      out.push({
        ...cloneTextRun(child),
        text: child.text.slice(0, localStart),
      });
    }
    if (localEnd > localStart) {
      selectedTextIndexes.push(out.length);
      out.push({
        ...cloneTextRun(child),
        text: child.text.slice(localStart, localEnd),
      });
    }
    if (localEnd < len) {
      out.push({
        ...cloneTextRun(child),
        text: child.text.slice(localEnd),
      });
    }
  }

  return { children: out, selectedTextIndexes };
}

function resolveMode(
  args: Readonly<Record<string, unknown>>,
  options: DocxAgentToolExecutionOptions,
): OfficeEditApplyMode {
  if (args.mode === "immediate" || args.mode === "review") return args.mode;
  return options.mode ?? "review";
}

// ── Main executor ─────────────────────────────────────────────────────────────

export function executeDocxAgentToolCall(
  model: DocModel,
  call: OfficeAgentToolCall,
  options: DocxAgentToolExecutionOptions = {},
): DocxAgentToolExecutionResult {
  const validation = validateDocxAgentToolCall(call);
  if (!validation.ok) {
    return {
      tool: call.tool,
      ok: false,
      model,
      error: validation.errors.join("; "),
    };
  }

  const args = call.args;
  const mode = resolveMode(args, options);
  const author = options.author?.trim() || "agent";
  const date = options.date?.trim() || new Date().toISOString();
  const nextRevisionId = createRevisionIdGenerator(model, options.nextRevisionId);

  switch (call.tool as DocxAgentToolName) {
    case "read_document_outline": {
      const includeTables = args.includeTables !== false;
      const includeComments = args.includeComments !== false;
      const includeFormFields = args.includeFormFields !== false;
      const includeTrackedChanges = args.includeTrackedChanges !== false;

      const allChanges = includeTrackedChanges ? collectTrackedChangesFromModel(model) : [];
      const changesByNode = new Map<number, number>();
      for (const ch of allChanges) {
        changesByNode.set(ch.nodeIndex, (changesByNode.get(ch.nodeIndex) ?? 0) + 1);
      }

      const headings: Array<Record<string, unknown>> = [];
      const paragraphs: Array<Record<string, unknown>> = [];
      const tables: Array<Record<string, unknown>> = [];
      let pIdx = 0;
      let tIdx = 0;

      model.nodes.forEach((node, nodeIndex) => {
        if (node.type === "paragraph") {
          const text = paragraphText(node);
          const entry: Record<string, unknown> = {
            nodeIndex,
            paragraphIndex: pIdx,
            textPreview: truncatePreview(text),
            charLength: text.length,
            ...(node.style?.styleId ? { styleId: node.style.styleId } : {}),
            ...(node.style?.headingLevel ? { headingLevel: node.style.headingLevel } : {}),
            ...(changesByNode.get(nodeIndex) ? { trackedChangeCount: changesByNode.get(nodeIndex) } : {}),
            ...(node.commentRanges?.length ? { commentCount: node.commentRanges.length } : {}),
            ...(node.paragraphMarkDeleted ? { paragraphMarkDeleted: true } : {}),
            ...(paragraphSectionPropertiesXml(node) ? { hasSectionBreak: true } : {}),
          };
          paragraphs.push(entry);
          if (node.style?.headingLevel) {
            headings.push({
              nodeIndex,
              paragraphIndex: pIdx,
              level: node.style.headingLevel,
              text: truncatePreview(text),
            });
          }
          pIdx += 1;
        } else if (includeTables) {
          tables.push({
            nodeIndex,
            tableIndex: tIdx,
            rowCount: node.rows.length,
            colCount: tableColumnCount(node),
            headerPreview: node.rows[0]
              ? node.rows[0].cells.map((c) => truncatePreview(cellPlainText(c), 40))
              : [],
            ...(changesByNode.get(nodeIndex) ? { trackedChangeCount: changesByNode.get(nodeIndex) } : {}),
          });
          tIdx += 1;
        } else {
          tIdx += 1;
        }
      });

      const data: Record<string, unknown> = {
        nodeCount: model.nodes.length,
        paragraphCount: pIdx,
        tableCount: tIdx,
        sectionCount: Math.max(1, model.metadata.sections?.length ?? 1),
        headings,
        paragraphs,
      };
      if (includeTables) data.tables = tables;
      if (includeComments) {
        data.comments = (model.metadata.comments ?? []).map((c) => ({
          id: c.id,
          author: c.author,
          text: c.text,
          parentId: c.parentId,
          resolved: c.resolved === true,
        }));
      }
      if (includeFormFields) {
        data.formFields = collectFormFields(model).map(({ location, field }) => ({
          location,
          fieldType: field.fieldType,
          tag: field.tag,
          name: field.widget?.name,
          title: field.title,
          id: field.id,
          value: field.value,
          checked: field.checked,
        }));
      }
      if (includeTrackedChanges) {
        data.trackedChanges = allChanges.map((ch) => ({
          id: ch.id,
          kind: ch.kind,
          author: ch.author,
          text: ch.text,
          nodeIndex: ch.nodeIndex,
        }));
      }
      return { tool: call.tool, ok: true, model, data };
    }

    case "read_paragraphs": {
      const includeRuns = args.includeRuns === true;
      const includeStyles = args.includeStyles !== false;
      const includeTrackedChanges = args.includeTrackedChanges !== false;
      const includeComments = args.includeComments !== false;
      const paras = bodyParagraphNodeIndexes(model);

      let targetIndexes: number[];
      if (Array.isArray(args.nodeIndexes)) {
        targetIndexes = (args.nodeIndexes as number[]).filter(
          (idx) => idx >= 0 && idx < model.nodes.length && model.nodes[idx]?.type === "paragraph",
        );
      } else if (typeof args.sourceId === "string" && args.sourceId.trim()) {
        const resolved = resolveSourceIdToNodeIndex(model, args.sourceId.trim());
        if (resolved === undefined || model.nodes[resolved]?.type !== "paragraph") {
          return { tool: call.tool, ok: false, model, error: `Paragraph sourceId not found: "${args.sourceId}"` };
        }
        targetIndexes = [resolved];
      } else if (args.locator !== undefined) {
        const resolved = resolveLocatorToLocation(model, args.locator);
        if (!resolved || model.nodes[resolved.nodeIndex]?.type !== "paragraph") {
          return { tool: call.tool, ok: false, model, error: "Could not resolve paragraph locator." };
        }
        targetIndexes = [resolved.nodeIndex];
      } else {
        const start = typeof args.startIndex === "number" ? args.startIndex : 0;
        const count = typeof args.count === "number" ? args.count : 20;
        targetIndexes = paras.filter((idx) => idx >= start).slice(0, count);
      }

      const changes = includeTrackedChanges ? collectTrackedChangesFromModel(model) : [];
      const commentMap = new Map((model.metadata.comments ?? []).map((c) => [c.id, c]));

      const items = targetIndexes.map((nodeIndex) => {
        const node = model.nodes[nodeIndex] as ParagraphNode;
        const entry: Record<string, unknown> = {
          nodeIndex,
          paragraphIndex: paras.indexOf(nodeIndex),
          text: paragraphText(node),
          hasSourceXml: node.sourceXml !== undefined,
        };
        if (includeStyles && node.style) entry.style = node.style;
        if (includeRuns) entry.runs = node.children;
        if (includeTrackedChanges) {
          entry.trackedChanges = changes
            .filter((ch) => ch.nodeIndex === nodeIndex)
            .map((ch) => ({
              id: ch.id,
              kind: ch.kind,
              author: ch.author,
              date: ch.date,
              text: ch.text,
            }));
        }
        if (includeComments) {
          entry.comments = (node.commentRanges ?? []).map((r) => ({
            commentId: r.commentId,
            start: r.start,
            end: r.end,
            text: commentMap.get(r.commentId)?.text,
            author: commentMap.get(r.commentId)?.author,
          }));
        }
        return entry;
      });

      return { tool: call.tool, ok: true, model, data: { paragraphs: items, totalParagraphs: paras.length } };
    }

    case "read_table": {
      const target = resolveTableNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const startRow = typeof args.startRow === "number" ? args.startRow : 0;
      const maxRows = typeof args.maxRows === "number" ? args.maxRows : 100;
      const includeCellStyles = args.includeCellStyles === true;

      const rows = target.table.rows.slice(startRow, startRow + maxRows).map((row, relIdx) => {
        const rowIndex = startRow + relIdx;
        return {
          rowIndex,
          isHeader: row.style?.isHeader === true,
          cells: row.cells.map((cell, cellIndex) => ({
            cellIndex,
            text: cellPlainText(cell),
            gridSpan: cell.style?.gridSpan ?? 1,
            rowSpan: cell.style?.rowSpan ?? 1,
            paragraphs: cell.nodes
              .filter((n): n is ParagraphNode => n.type === "paragraph")
              .map((p) => paragraphText(p)),
            ...(includeCellStyles && cell.style ? { style: cell.style } : {}),
          })),
        };
      });

      return {
        tool: call.tool,
        ok: true,
        model,
        data: {
          tableIndex: target.tableIndex,
          nodeIndex: target.nodeIndex,
          rowCount: target.table.rows.length,
          colCount: tableColumnCount(target.table),
          rows,
        },
      };
    }

    case "replace_paragraph_text": {
      const target = resolveParagraphNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const oldText = paragraphTextContent(target.paragraph);
      const replacementText = String(args.text);
      const searchText = typeof args.searchText === "string" ? args.searchText : undefined;
      const matchAll = args.matchAll === true;

      let newText: string;
      if (searchText !== undefined) {
        if (!oldText.includes(searchText)) {
          return {
            tool: call.tool,
            ok: false,
            model,
            error: `Text "${searchText}" not found in paragraph ${target.nodeIndex}.`,
          };
        }
        newText = matchAll
          ? oldText.split(searchText).join(replacementText)
          : oldText.replace(searchText, replacementText);
      } else {
        newText = replacementText;
      }

      if (newText === oldText) {
        return {
          tool: call.tool,
          ok: true,
          model,
          data: {
            nodeIndex: target.nodeIndex,
            paragraphIndex: target.paragraphIndex,
            changed: false,
            text: newText,
          },
        };
      }

      const beforeNodeSnapshot = cloneDocNode(target.paragraph);
      const nextModel = cloneDocModelShallow(model);
      const hasNonTextChildren = target.paragraph.children.some((c) => c.type !== "text");

      if (mode === "review" && !hasNonTextChildren) {
        const diff =
          searchText !== undefined && !matchAll
            ? (() => {
                const matchIndex = oldText.indexOf(searchText);
                return {
                  prefix: oldText.slice(0, matchIndex),
                  removed: searchText,
                  inserted: replacementText,
                  suffix: oldText.slice(matchIndex + searchText.length),
                };
              })()
            : computeTextDiff(oldText, newText);
        const { paragraph: nextParagraph, expectedAnchors } = buildReviewDiffParagraph(
          cloneParagraph(target.paragraph),
          oldText,
          newText,
          diff,
          { author, date, nextRevisionId },
        );
        nextModel.nodes[target.nodeIndex] = nextParagraph;
        const revisionIds = resolveRevisionIdsByAnchors(
          nextModel,
          { kind: "paragraph", nodeIndex: target.nodeIndex },
          expectedAnchors,
        );
        return {
          tool: call.tool,
          ok: true,
          model: nextModel,
          data: {
            nodeIndex: target.nodeIndex,
            paragraphIndex: target.paragraphIndex,
            changed: true,
            mode,
            text: newText,
            revisionIds,
          },
          mutation: {
            dirtyNodeIndexes: [target.nodeIndex],
            structuralChange: false,
            requiresPackageFallback: false,
            revisionIds,
            targetNodeIndex: target.nodeIndex,
            summary: `Replace text in paragraph ${target.paragraphIndex + 1}`,
            beforePreview: truncatePreview(oldText),
            afterPreview: truncatePreview(newText),
            rollbackKind: "inline-revision",
            beforeNodeSnapshot,
          },
        };
      }

      // Immediate mode (or paragraph with non-text children like form-field/image).
      const nextParagraph = cloneParagraph(target.paragraph);
      nextParagraph.children = replaceTextInRunsPreserveStyle(nextParagraph, oldText, newText);
      nextParagraph.commentRanges = remapParagraphCommentRanges(
        oldText,
        newText,
        nextParagraph.commentRanges,
      );
      invalidateParagraphSourceXml(nextParagraph);
      nextModel.nodes[target.nodeIndex] = nextParagraph;

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          nodeIndex: target.nodeIndex,
          paragraphIndex: target.paragraphIndex,
          changed: true,
          mode,
          text: newText,
          revisionIds: [],
        },
        mutation: {
          dirtyNodeIndexes: [target.nodeIndex],
          structuralChange: false,
          requiresPackageFallback: false,
          revisionIds: [],
          targetNodeIndex: target.nodeIndex,
          summary: `Replace text in paragraph ${target.paragraphIndex + 1}`,
          beforePreview: truncatePreview(oldText),
          afterPreview: truncatePreview(newText),
          rollbackKind: "snapshot",
          beforeNodeSnapshot,
        },
      };
    }

    case "insert_paragraph": {
      const text = String(args.text);
      let insertAt = model.nodes.length;
      if (typeof args.index === "number" && Number.isInteger(args.index)) {
        insertAt = Math.max(0, Math.min(model.nodes.length, args.index));
      } else if (typeof args.afterNodeIndex === "number" && Number.isInteger(args.afterNodeIndex)) {
        insertAt = Math.max(0, Math.min(model.nodes.length, args.afterNodeIndex + 1));
      } else if (typeof args.beforeNodeIndex === "number" && Number.isInteger(args.beforeNodeIndex)) {
        insertAt = Math.max(0, Math.min(model.nodes.length, args.beforeNodeIndex));
      }

      const runStyle: TextStyle | undefined =
        args.bold !== undefined || args.italic !== undefined
          ? {
              ...(args.bold !== undefined ? { bold: Boolean(args.bold) } : {}),
              ...(args.italic !== undefined ? { italic: Boolean(args.italic) } : {}),
            }
          : undefined;
      const run: TextRunNode = {
        type: "text",
        text,
        ...(runStyle ? { style: runStyle } : {}),
      };
      const style: ParagraphNode["style"] =
        args.headingLevel !== undefined || args.styleId !== undefined || args.align !== undefined
          ? {
              ...(args.headingLevel !== undefined
                ? { headingLevel: args.headingLevel as HeadingLevel }
                : {}),
              ...(typeof args.styleId === "string" && args.styleId.trim()
                ? { styleId: args.styleId.trim() }
                : {}),
              ...(typeof args.align === "string"
                ? { align: args.align as ParagraphAlignment }
                : {}),
            }
          : undefined;

      const newParagraph: ParagraphNode = {
        type: "paragraph",
        ...(style ? { style } : {}),
        children: [run],
      };

      const expectedAnchors: string[] = [];
      if (mode === "review") {
        const insId = nextRevisionId();
        const pPr = serializeParagraphStyleToPPr(style);
        const insXml =
          text.length > 0
            ? `<w:ins w:id="${insId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}">${serializeTextRunXml(run, "w:t")}</w:ins>`
            : "";
        if (text.length > 0) expectedAnchors.push(`insertion-${insId}`);
        newParagraph.sourceXml = `<w:p>${pPr}${insXml}</w:p>`;
      }

      const nextModel = cloneDocModelShallow(model);
      nextModel.nodes = [...model.nodes];
      nextModel.nodes.splice(insertAt, 0, newParagraph);
      shiftDocumentSectionStartNodeIndexes(nextModel, insertAt, 1);

      const revisionIds = resolveRevisionIdsByAnchors(
        nextModel,
        { kind: "paragraph", nodeIndex: insertAt },
        expectedAnchors,
      );

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          nodeIndex: insertAt,
          mode,
          text,
          revisionIds,
        },
        mutation: {
          dirtyNodeIndexes: [insertAt],
          structuralChange: true,
          requiresPackageFallback: true,
          revisionIds,
          targetNodeIndex: insertAt,
          summary: `Insert paragraph at position ${insertAt + 1}`,
          afterPreview: truncatePreview(text),
          rollbackKind: "insert-paragraph",
        },
      };
    }

    case "delete_paragraph": {
      const target = resolveParagraphNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const oldText = paragraphTextContent(target.paragraph);
      const beforeNodeSnapshot = cloneDocNode(target.paragraph);
      const nextModel = cloneDocModelShallow(model);

      if (mode === "review") {
        const delId = nextRevisionId();
        const openTag = extractParagraphOpenTag(target.paragraph.sourceXml);
        const pPr = extractParagraphPPr(target.paragraph);
        const delInner = oldText
          ? `<w:del w:id="${delId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}">${serializeTextRunXml({ type: "text", text: oldText, style: firstTextStyle(target.paragraph) }, "w:delText")}</w:del>`
          : "";
        const deletedParagraph: ParagraphNode = {
          ...cloneParagraph(target.paragraph),
          paragraphMarkDeleted: true,
          children: [{ type: "text", text: "" }],
          sourceXml: `${openTag}${pPr}${delInner}</w:p>`,
        };
        nextModel.nodes[target.nodeIndex] = deletedParagraph;
        const revisionIds = oldText
          ? resolveRevisionIdsByAnchors(
              nextModel,
              { kind: "paragraph", nodeIndex: target.nodeIndex },
              [`deletion-${delId}`],
            )
          : [];
        return {
          tool: call.tool,
          ok: true,
          model: nextModel,
          data: {
            nodeIndex: target.nodeIndex,
            paragraphIndex: target.paragraphIndex,
            mode,
            deleted: true,
            revisionIds,
          },
          mutation: {
            dirtyNodeIndexes: [target.nodeIndex],
            structuralChange: false,
            requiresPackageFallback: false,
            revisionIds,
            targetNodeIndex: target.nodeIndex,
            summary: `Delete paragraph ${target.paragraphIndex + 1}`,
            beforePreview: truncatePreview(oldText),
            rollbackKind: "delete-paragraph",
            beforeNodeSnapshot,
          },
        };
      }

      // Immediate deletion
      if (model.nodes.length <= 1) {
        const empty: ParagraphNode = { type: "paragraph", children: [{ type: "text", text: "" }] };
        nextModel.nodes = [empty];
        return {
          tool: call.tool,
          ok: true,
          model: nextModel,
          data: { nodeIndex: 0, paragraphIndex: 0, mode, deleted: true, revisionIds: [] },
          mutation: {
            dirtyNodeIndexes: [0],
            structuralChange: false,
            requiresPackageFallback: false,
            revisionIds: [],
            targetNodeIndex: 0,
            summary: "Clear last paragraph",
            beforePreview: truncatePreview(oldText),
            rollbackKind: "snapshot",
            beforeNodeSnapshot,
          },
        };
      }

      nextModel.nodes = model.nodes.filter((_, idx) => idx !== target.nodeIndex);
      shiftDocumentSectionStartNodeIndexes(nextModel, target.nodeIndex + 1, -1);
      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          nodeIndex: target.nodeIndex,
          paragraphIndex: target.paragraphIndex,
          mode,
          deleted: true,
          revisionIds: [],
        },
        mutation: {
          dirtyNodeIndexes: [],
          structuralChange: true,
          requiresPackageFallback: true,
          revisionIds: [],
          targetNodeIndex: target.nodeIndex,
          summary: `Delete paragraph ${target.paragraphIndex + 1}`,
          beforePreview: truncatePreview(oldText),
          rollbackKind: "snapshot",
          beforeNodeSnapshot,
        },
      };
    }

    case "format_text_range": {
      const target = resolveParagraphNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const beforeNodeSnapshot = cloneDocNode(target.paragraph);
      const oldText = paragraphTextContent(target.paragraph);
      const start = Math.max(
        0,
        Math.min(oldText.length, typeof args.start === "number" ? args.start : 0),
      );
      const end = Math.max(
        start,
        Math.min(oldText.length, typeof args.end === "number" ? args.end : oldText.length),
      );

      const stylePatch: TextStyle = {};
      if (args.bold !== undefined) stylePatch.bold = Boolean(args.bold);
      if (args.italic !== undefined) stylePatch.italic = Boolean(args.italic);
      if (args.underline !== undefined) stylePatch.underline = Boolean(args.underline);
      if (args.strike !== undefined) stylePatch.strike = Boolean(args.strike);
      if (typeof args.color === "string") stylePatch.color = args.color;
      if (typeof args.highlight === "string") stylePatch.highlight = args.highlight;
      if (typeof args.fontFamily === "string") stylePatch.fontFamily = args.fontFamily;
      if (typeof args.fontSizePt === "number") stylePatch.fontSizePt = args.fontSizePt;
      const hasRunPatch = Object.keys(stylePatch).length > 0 || typeof args.link === "string";
      const hasParaPatch = args.align !== undefined || args.headingLevel !== undefined;

      const nextModel = cloneDocModelShallow(model);
      const nextParagraph = cloneParagraph(target.paragraph);
      const prevStyle = firstTextStyle(target.paragraph);
      const prevAlign = target.paragraph.style?.align;

      if (hasRunPatch) {
        const split = splitParagraphChildrenAtOffsets(nextParagraph.children, start, end);
        for (const idx of split.selectedTextIndexes) {
          const child = split.children[idx];
          if (child?.type !== "text") continue;
          if (Object.keys(stylePatch).length > 0) {
            child.style = { ...(child.style ?? {}), ...stylePatch };
          }
          if (typeof args.link === "string") {
            child.link = args.link || undefined;
          }
        }
        nextParagraph.children = split.children;
      }

      if (hasParaPatch) {
        nextParagraph.style = {
          ...(nextParagraph.style ?? {}),
          ...(typeof args.align === "string"
            ? { align: args.align as ParagraphAlignment }
            : {}),
          ...(args.headingLevel !== undefined
            ? { headingLevel: args.headingLevel as HeadingLevel }
            : {}),
        };
      }

      const expectedAnchors: string[] = [];
      if (mode === "review" && !nextParagraph.children.some((c) => c.type !== "text")) {
        const openTag = extractParagraphOpenTag(target.paragraph.sourceXml);
        let pPr = serializeParagraphStyleToPPr(
          nextParagraph.style,
          paragraphSectionPropertiesXml(nextParagraph),
        );
        if (hasParaPatch) {
          const pPrRevId = nextRevisionId();
          expectedAnchors.push(`paragraph-format-change-${pPrRevId}`);
          const prevPPrInner = prevAlign ? `<w:jc w:val="${escapeXmlAttr(prevAlign)}"/>` : "";
          const pPrChange = `<w:pPrChange w:id="${pPrRevId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}"><w:pPr>${prevPPrInner}</w:pPr></w:pPrChange>`;
          pPr = pPr
            ? pPr.replace(/<\/w:pPr>$/, `${pPrChange}</w:pPr>`)
            : `<w:pPr>${pPrChange}</w:pPr>`;
        }

        const rPrRevId = hasRunPatch ? nextRevisionId() : undefined;
        if (rPrRevId !== undefined) expectedAnchors.push(`format-change-${rPrRevId}`);
        const prevRPr = serializeTextStyleToRPr(prevStyle) || "<w:rPr/>";
        const rPrChange =
          rPrRevId !== undefined
            ? `<w:rPrChange w:id="${rPrRevId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}">${prevRPr}</w:rPrChange>`
            : "";

        const runsXml = nextParagraph.children
          .map((child) => {
            if (child.type !== "text") return "";
            let runXml = serializeTextRunXml(child, "w:t");
            if (rPrChange && child.text.length > 0) {
              if (/<w:rPr>/.test(runXml)) {
                runXml = runXml.replace(/<\/w:rPr>/, `${rPrChange}</w:rPr>`);
              } else {
                runXml = runXml.replace(/^<w:r>/, `<w:r><w:rPr>${rPrChange}</w:rPr>`);
              }
            }
            return runXml;
          })
          .join("");
        nextParagraph.sourceXml = `${openTag}${pPr}${runsXml}</w:p>`;
      } else {
        invalidateParagraphSourceXml(nextParagraph);
      }

      nextModel.nodes[target.nodeIndex] = nextParagraph;
      const revisionIds = resolveRevisionIdsByAnchors(
        nextModel,
        { kind: "paragraph", nodeIndex: target.nodeIndex },
        expectedAnchors,
      );

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          nodeIndex: target.nodeIndex,
          paragraphIndex: target.paragraphIndex,
          start,
          end,
          mode,
          revisionIds,
        },
        mutation: {
          dirtyNodeIndexes: [target.nodeIndex],
          structuralChange: false,
          requiresPackageFallback: false,
          revisionIds,
          targetNodeIndex: target.nodeIndex,
          summary: `Format text range [${start}, ${end}) in paragraph ${target.paragraphIndex + 1}`,
          beforePreview: truncatePreview(oldText.slice(start, end)),
          afterPreview: truncatePreview(oldText.slice(start, end)),
          rollbackKind: "format-range",
          beforeNodeSnapshot,
        },
      };
    }

    case "edit_table_cells": {
      const target = resolveTableNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const edits = args.cells as Array<{
        rowIndex: number;
        cellIndex: number;
        text: string;
        paragraphIndex?: number;
      }>;

      const beforeNodeSnapshot = cloneDocNode(target.table);
      const nextModel = cloneDocModelShallow(model);
      const nextTable = cloneDocNode(target.table) as TableNode;
      const allRevisionIds: string[] = [];
      const pendingAnchors: Array<{ location: ParagraphLocation; anchors: string[] }> = [];
      const beforeParts: string[] = [];
      const afterParts: string[] = [];

      for (const edit of edits) {
        const row = nextTable.rows[edit.rowIndex];
        const cell = row?.cells[edit.cellIndex];
        if (!cell) {
          return {
            tool: call.tool,
            ok: false,
            model,
            error: `Cell (${edit.rowIndex}, ${edit.cellIndex}) out of range in table ${target.tableIndex}.`,
          };
        }
        const paragraphs = cell.nodes.filter((n): n is ParagraphNode => n.type === "paragraph");
        const pIdx = edit.paragraphIndex ?? 0;
        let paragraph = paragraphs[pIdx];
        if (!paragraph) {
          paragraph = { type: "paragraph", children: [{ type: "text", text: "" }] };
          cell.nodes.push(paragraph);
        }
        const oldText = paragraphTextContent(paragraph);
        const newText = edit.text;
        beforeParts.push(oldText);
        afterParts.push(newText);

        if (mode === "review" && !paragraph.children.some((c) => c.type !== "text")) {
          const diff = computeTextDiff(oldText, newText);
          const { paragraph: updated, expectedAnchors } = buildReviewDiffParagraph(
            paragraph,
            oldText,
            newText,
            diff,
            { author, date, nextRevisionId },
          );
          const cellNodeIdx = cell.nodes.indexOf(paragraph);
          if (cellNodeIdx >= 0) cell.nodes[cellNodeIdx] = updated;
          pendingAnchors.push({
            location: {
              kind: "table-cell",
              tableIndex: target.nodeIndex,
              rowIndex: edit.rowIndex,
              cellIndex: edit.cellIndex,
              paragraphIndex: pIdx,
            },
            anchors: expectedAnchors,
          });
        } else {
          paragraph.children = replaceTextInRunsPreserveStyle(paragraph, oldText, newText);
          paragraph.commentRanges = remapParagraphCommentRanges(
            oldText,
            newText,
            paragraph.commentRanges,
          );
          invalidateParagraphSourceXml(paragraph);
        }
      }

      nextTable.sourceXml = undefined;
      nextModel.nodes[target.nodeIndex] = nextTable;

      for (const item of pendingAnchors) {
        allRevisionIds.push(...resolveRevisionIdsByAnchors(nextModel, item.location, item.anchors));
      }

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          tableIndex: target.tableIndex,
          nodeIndex: target.nodeIndex,
          editedCount: edits.length,
          mode,
          revisionIds: allRevisionIds,
        },
        mutation: {
          dirtyNodeIndexes: [target.nodeIndex],
          structuralChange: false,
          requiresPackageFallback: false,
          revisionIds: allRevisionIds,
          targetNodeIndex: target.nodeIndex,
          summary: `Edit ${edits.length} cell(s) in table ${target.tableIndex + 1}`,
          beforePreview: truncatePreview(beforeParts.join(" | ")),
          afterPreview: truncatePreview(afterParts.join(" | ")),
          rollbackKind: "inline-revision",
          beforeNodeSnapshot,
        },
      };
    }

    case "insert_table_row": {
      const target = resolveTableNodeIndex(model, args);
      if ("error" in target) {
        return { tool: call.tool, ok: false, model, error: target.error };
      }
      const beforeNodeSnapshot = cloneDocNode(target.table);
      const nextModel = cloneDocModelShallow(model);
      const nextTable = cloneDocNode(target.table) as TableNode;

      const refRowIndex =
        typeof args.rowIndex === "number"
          ? Math.max(0, Math.min(Math.max(0, nextTable.rows.length - 1), args.rowIndex))
          : Math.max(0, nextTable.rows.length - 1);
      const position = args.position === "above" ? "above" : "below";
      const insertAt = nextTable.rows.length === 0 ? 0 : position === "above" ? refRowIndex : refRowIndex + 1;
      const templateRow = nextTable.rows[refRowIndex];
      const cellCount = templateRow ? templateRow.cells.length : Math.max(1, tableColumnCount(nextTable));
      const values = Array.isArray(args.values)
        ? args.values.map((v) => (v === null || v === undefined ? "" : String(v)))
        : [];

      const pendingAnchors: Array<{ location: ParagraphLocation; anchors: string[] }> = [];
      const cells: TableCellNode[] = Array.from({ length: cellCount }, (_, cellIndex) => {
        const text = values[cellIndex] ?? "";
        const templateCell = templateRow?.cells[cellIndex];
        const paragraph: ParagraphNode = {
          type: "paragraph",
          children: [{ type: "text", text }],
        };
        if (mode === "review" && text.length > 0) {
          const insId = nextRevisionId();
          paragraph.sourceXml =
            `<w:p><w:ins w:id="${insId}" w:author="${escapeXmlAttr(author)}" w:date="${escapeXmlAttr(date)}">` +
            serializeTextRunXml({ type: "text", text }, "w:t") +
            `</w:ins></w:p>`;
          pendingAnchors.push({
            location: {
              kind: "table-cell",
              tableIndex: target.nodeIndex,
              rowIndex: insertAt,
              cellIndex,
              paragraphIndex: 0,
            },
            anchors: [`insertion-${insId}`],
          });
        }
        return {
          type: "table-cell",
          ...(templateCell?.style?.widthTwips !== undefined
            ? { style: { widthTwips: templateCell.style.widthTwips } }
            : {}),
          nodes: [paragraph],
        };
      });

      nextTable.rows.splice(insertAt, 0, { type: "table-row", cells });
      nextTable.sourceXml = undefined;
      nextModel.nodes[target.nodeIndex] = nextTable;

      const revisionIds: string[] = [];
      for (const item of pendingAnchors) {
        revisionIds.push(...resolveRevisionIdsByAnchors(nextModel, item.location, item.anchors));
      }

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          tableIndex: target.tableIndex,
          nodeIndex: target.nodeIndex,
          rowIndex: insertAt,
          mode,
          revisionIds,
        },
        mutation: {
          dirtyNodeIndexes: [target.nodeIndex],
          structuralChange: false,
          requiresPackageFallback: false,
          revisionIds,
          targetNodeIndex: target.nodeIndex,
          insertedRowIndex: insertAt,
          summary: `Insert row ${insertAt + 1} in table ${target.tableIndex + 1}`,
          afterPreview: truncatePreview(values.join(" | ")),
          rollbackKind: "insert-table-row",
          beforeNodeSnapshot,
        },
      };
    }

    case "add_comment": {
      const text = String(args.text).trim();
      const commentAuthor = typeof args.author === "string" && args.author.trim()
        ? args.author.trim()
        : author;
      const initials = typeof args.initials === "string" && args.initials.trim()
        ? args.initials.trim()
        : options.initials;
      const commentDate = typeof args.date === "string" && args.date.trim()
        ? args.date.trim()
        : date;

      if (typeof args.parentId === "number" && Number.isInteger(args.parentId)) {
        const replied = replyToDocumentComment(model, args.parentId, text, {
          author: commentAuthor,
          initials,
          date: commentDate,
        });
        if (!replied) {
          return {
            tool: call.tool,
            ok: false,
            model,
            error: `Parent comment ${args.parentId} not found or reply text empty.`,
          };
        }
        return {
          tool: call.tool,
          ok: true,
          model: replied.model,
          data: { commentId: replied.commentId, parentId: args.parentId },
          mutation: {
            dirtyNodeIndexes: [],
            structuralChange: false,
            requiresPackageFallback: true,
            revisionIds: [],
            commentId: replied.commentId,
            summary: `Reply to comment ${args.parentId}`,
            afterPreview: truncatePreview(text),
            rollbackKind: "add-comment",
          },
        };
      }

      let location: ParagraphLocation;
      let targetNodeIndex: number;
      if (args.tableIndex !== undefined || args.rowIndex !== undefined || args.cellIndex !== undefined) {
        const tableTarget = resolveTableNodeIndex(model, args);
        if ("error" in tableTarget) {
          return { tool: call.tool, ok: false, model, error: tableTarget.error };
        }
        targetNodeIndex = tableTarget.nodeIndex;
        location = {
          kind: "table-cell",
          tableIndex: tableTarget.nodeIndex,
          rowIndex: typeof args.rowIndex === "number" ? args.rowIndex : 0,
          cellIndex: typeof args.cellIndex === "number" ? args.cellIndex : 0,
          paragraphIndex: typeof args.paragraphIndex === "number" ? args.paragraphIndex : 0,
        };
      } else {
        const paraTarget = resolveParagraphNodeIndex(model, args);
        if ("error" in paraTarget) {
          return { tool: call.tool, ok: false, model, error: paraTarget.error };
        }
        targetNodeIndex = paraTarget.nodeIndex;
        location = { kind: "paragraph", nodeIndex: paraTarget.nodeIndex };
      }

      const start = typeof args.start === "number" ? args.start : 0;
      let end = typeof args.end === "number" ? args.end : start;
      if (args.end === undefined) {
        const node = model.nodes[targetNodeIndex];
        if (node?.type === "paragraph") {
          end = paragraphTextContent(node).length;
        }
      }

      const added = addDocumentComment(model, {
        range: {
          start: { location, offset: start },
          end: { location, offset: Math.max(start, end) },
        },
        text,
        author: commentAuthor,
        initials,
        date: commentDate,
      });
      if (!added) {
        return {
          tool: call.tool,
          ok: false,
          model,
          error: "Could not anchor comment to the requested range.",
        };
      }

      return {
        tool: call.tool,
        ok: true,
        model: added.model,
        data: { commentId: added.commentId, nodeIndex: targetNodeIndex },
        mutation: {
          dirtyNodeIndexes: [targetNodeIndex],
          structuralChange: false,
          requiresPackageFallback: true,
          revisionIds: [],
          commentId: added.commentId,
          targetNodeIndex,
          summary: `Add comment on node ${targetNodeIndex + 1}`,
          afterPreview: truncatePreview(text),
          rollbackKind: "add-comment",
        },
      };
    }

    case "set_form_field": {
      const allFields = collectFormFields(model);
      let matched = allFields.find(({ location, field }) => {
        if (typeof args.fieldId === "number" && field.id !== args.fieldId) return false;
        if (typeof args.fieldTag === "string" && field.tag !== args.fieldTag) return false;
        if (typeof args.fieldName === "string" && field.widget?.name !== args.fieldName) return false;
        if (typeof args.fieldTitle === "string" && field.title !== args.fieldTitle) return false;
        if (typeof args.childIndex === "number" && location.childIndex !== args.childIndex) return false;
        if (typeof args.nodeIndex === "number") {
          const locNode = location.kind === "paragraph" ? location.nodeIndex : location.tableIndex;
          if (locNode !== args.nodeIndex) return false;
        }
        if (typeof args.tableIndex === "number") {
          if (location.kind !== "table-cell") return false;
          const tables = bodyTableNodeIndexes(model);
          if (tables[args.tableIndex] !== location.tableIndex) return false;
        }
        if (typeof args.rowIndex === "number") {
          if (location.kind !== "table-cell" || location.rowIndex !== args.rowIndex) return false;
        }
        if (typeof args.cellIndex === "number") {
          if (location.kind !== "table-cell" || location.cellIndex !== args.cellIndex) return false;
        }
        if (typeof args.paragraphIndex === "number") {
          if (location.kind === "paragraph") {
            const paras = bodyParagraphNodeIndexes(model);
            if (paras[args.paragraphIndex] !== location.nodeIndex) return false;
          } else if (location.paragraphIndex !== args.paragraphIndex) {
            return false;
          }
        }
        return true;
      });

      if (!matched) {
        return {
          tool: call.tool,
          ok: false,
          model,
          error: "Matching form field not found.",
        };
      }

      const targetNodeIndex =
        matched.location.kind === "paragraph"
          ? matched.location.nodeIndex
          : matched.location.tableIndex;
      const beforeNodeSnapshot = cloneDocNode(model.nodes[targetNodeIndex]!);

      if (
        matched.field.fieldType === "text" &&
        typeof args.value === "string" &&
        matched.field.widget?.text?.maxLength !== undefined &&
        args.value.length > matched.field.widget.text.maxLength
      ) {
        return {
          tool: call.tool,
          ok: false,
          model,
          error: `Value exceeds field maxLength (${matched.field.widget.text.maxLength}).`,
        };
      }

      if (
        matched.field.fieldType === "dropdown" &&
        typeof args.value === "string" &&
        matched.field.options &&
        matched.field.options.length > 0
      ) {
        const valid = matched.field.options.some(
          (opt) => opt.value === args.value || opt.displayText === args.value,
        );
        if (!valid) {
          return {
            tool: call.tool,
            ok: false,
            model,
            error: `Value "${args.value}" is not in dropdown options.`,
          };
        }
      }

      const nextModel = cloneDocModelShallow(model);
      const nextNode = cloneDocNode(model.nodes[targetNodeIndex]!);
      let nextParagraph: ParagraphNode;
      if (nextNode.type === "paragraph") {
        nextParagraph = nextNode;
      } else {
        const loc = matched.location as Extract<ParagraphLocation, { kind: "table-cell" }>;
        nextParagraph = nextNode.rows[loc.rowIndex]!.cells[loc.cellIndex]!.nodes[
          loc.paragraphIndex
        ] as ParagraphNode;
      }

      const nextField = nextParagraph.children[matched.location.childIndex] as FormFieldRunNode;
      const beforePreview =
        nextField.fieldType === "checkbox"
          ? String(Boolean(nextField.checked))
          : String(nextField.value ?? "");

      if (args.checked !== undefined) {
        nextField.checked = Boolean(args.checked);
      }
      if (typeof args.value === "string") {
        nextField.value = args.value;
      }
      nextField.sourceXml = undefined;
      invalidateParagraphSourceXml(nextParagraph);
      if (nextNode.type === "table") {
        nextNode.sourceXml = undefined;
      }
      nextModel.nodes[targetNodeIndex] = nextNode;

      const afterPreview =
        nextField.fieldType === "checkbox"
          ? String(Boolean(nextField.checked))
          : String(nextField.value ?? "");

      return {
        tool: call.tool,
        ok: true,
        model: nextModel,
        data: {
          location: matched.location,
          fieldType: nextField.fieldType,
          value: nextField.value,
          checked: nextField.checked,
        },
        mutation: {
          dirtyNodeIndexes: [targetNodeIndex],
          structuralChange: false,
          requiresPackageFallback: false,
          revisionIds: [],
          targetNodeIndex,
          summary: `Update form field "${nextField.tag ?? nextField.widget?.name ?? nextField.title ?? nextField.fieldType}"`,
          beforePreview,
          afterPreview,
          rollbackKind: "form-field",
          beforeNodeSnapshot,
        },
      };
    }

    default:
      return {
        tool: call.tool,
        ok: false,
        model,
        error: `Unsupported DOCX agent tool: "${call.tool}"`,
      };
  }
}

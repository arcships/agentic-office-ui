import type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeEditApplyMode,
} from "@arcships/office-interaction";
import type { DocumentSourceGraph } from "../blocks/source-graph";
import type { OoxmlPackage } from "../engine/ooxml-core";
import type { DocModel, DocNode } from "../engine/types";

export const DOCX_AGENT_TOOL_NAMES = Object.freeze([
  "read_document_outline",
  "read_paragraphs",
  "read_table",
  "replace_paragraph_text",
  "insert_paragraph",
  "delete_paragraph",
  "format_text_range",
  "edit_table_cells",
  "insert_table_row",
  "add_comment",
  "set_form_field",
  "merge_template",
  "set_page_setup",
  "set_header_footer",
  "insert_section_break",
  "reply_comment",
  "resolve_comment",
  "delete_comment",
  "search_replace",
  "set_paragraph_style",
  "insert_table",
  "delete_table_row",
  "move_node",
] as const);

export type DocxAgentToolName = (typeof DOCX_AGENT_TOOL_NAMES)[number];

export interface DocxAgentToolValidationResult {
  ok: boolean;
  errors: readonly string[];
}

export interface DocxAgentToolExecutionOptions {
  /** Apply edits as OOXML tracked changes ("review") or directly ("immediate"). Defaults to "review". */
  mode?: OfficeEditApplyMode;
  /** Author name stamped on tracked changes and comments. Defaults to "agent". */
  author?: string;
  /** Initials stamped on comments (derived from author when omitted). */
  initials?: string;
  /** Optional ISO-8601 timestamp for deterministic tracked changes and comments. */
  date?: string;
  /** Optional next revision id allocator (shared across calls in a batch/session). */
  nextRevisionId?: () => number;
}

export interface DocxAgentToolMutationMeta {
  /** Top-level `model.nodes` indexes mutated or inserted by this tool call. */
  dirtyNodeIndexes: number[];
  /** True when top-level node count or ordering changed (e.g. insert/delete paragraph). */
  structuralChange: boolean;
  /** True when package-level parts changed (e.g. word/comments.xml). */
  requiresPackageFallback: boolean;
  /** Real `DocxTrackedChange.id` values emitted in review mode. */
  revisionIds: string[];
  /** Comment id added by `add_comment` (for clean rejection rollback). */
  commentId?: number;
  /** Primary paragraph or table node index targeted by the tool call. */
  targetNodeIndex?: number;
  /** Table row index inserted by `insert_table_row` (for clean rejection rollback). */
  insertedRowIndex?: number;
  /** Human-readable one-line summary of the edit. */
  summary: string;
  /** Plain-text excerpt before the edit. */
  beforePreview?: string;
  /** Plain-text excerpt after the edit. */
  afterPreview?: string;
  /** Kind of rollback semantics for proposals. */
  rollbackKind:
    | "inline-revision"
    | "insert-paragraph"
    | "delete-paragraph"
    | "format-range"
    | "insert-table-row"
    | "add-comment"
    | "form-field"
    | "snapshot";
  /** Optional pre-mutation clone of the single targeted node (when not structural). */
  beforeNodeSnapshot?: DocNode;
}

export interface DocxAgentToolExecutionResult {
  tool: string;
  ok: boolean;
  /** Updated model (identical reference to input for read-only tools or failures). */
  model: DocModel;
  data?: unknown;
  error?: string;
  /** Present when a mutating tool succeeded. */
  mutation?: DocxAgentToolMutationMeta;
}

export interface DocxBytePreservingExportOptions {
  /** Original `.docx` package bytes (enables exact UTF-8 byte-preserving splicing). */
  baseBytes?: Uint8Array | ArrayBuffer;
  /** Pre-parsed base package for full `serializeDocx` fallback. */
  basePackage?: OoxmlPackage;
  /** Top-level `model.nodes` indexes mutated since import. */
  dirtyNodeIndexes?: ReadonlySet<number> | readonly number[];
  /** Force full `serializeDocx` fallback (e.g. comment or header/footer part changes). */
  forceFullSerialize?: boolean;
  /** Optional pre-built source graph matching `baseBytes`. */
  sourceGraph?: DocumentSourceGraph;
}

export type DocxExportStrategy = "byte-preserving" | "full-serialize";

export interface DocxBytePreservingExportResult {
  bytes: Uint8Array;
  strategy: DocxExportStrategy;
  /** Number of top-level `<w:p>` / `<w:tbl>` blocks spliced into `word/document.xml`. */
  splicedBlockCount: number;
  /** Number of non-document ZIP archive entries copied untouched. */
  preservedPartCount: number;
  /** Reason full `serializeDocx` fallback was taken, when applicable. */
  fallbackReason?: string;
}

export type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeEditApplyMode,
};

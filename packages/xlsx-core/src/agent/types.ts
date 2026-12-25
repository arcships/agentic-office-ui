import type {
  OfficeDocumentRevision,
  OfficeFormat,
  OfficeObjectReference,
} from "@arcships/office-interaction";
import type { XlsxCellAddress, XlsxCellRange } from "../types";

export type OfficeEditApplyMode = "review" | "immediate";
export type OfficeProposalStatus = "pending" | "accepted" | "rejected";
export type OfficeSaveMode = "preserve" | "incremental" | "rewrite";

export interface OfficeEditProposal {
  id: string;
  batchId: string;
  format: OfficeFormat;
  status: OfficeProposalStatus;
  summary: string;
  author: string;
  createdAt: string;
  target?: OfficeObjectReference;
  beforePreview?: string;
  afterPreview?: string;
  metadata?: Readonly<Record<string, unknown>>;
}

export interface OfficeAgentToolParameterSchema {
  type: "object";
  properties: Readonly<Record<string, Readonly<Record<string, unknown>>>>;
  required?: readonly string[];
  additionalProperties?: boolean;
}

export interface OfficeAgentToolDefinition {
  name: string;
  format: OfficeFormat;
  description: string;
  readOnly?: boolean;
  parameters: OfficeAgentToolParameterSchema;
}

export interface OfficeAgentToolCall {
  id?: string;
  tool: string;
  args: Readonly<Record<string, unknown>>;
  target?: OfficeObjectReference;
}

export interface OfficeAgentTransactionInput {
  id?: string;
  calls: readonly OfficeAgentToolCall[];
  description?: string;
}

export interface OfficeAgentToolCallResult {
  tool: string;
  ok: boolean;
  data?: unknown;
  error?: string;
  proposalId?: string;
}

export interface OfficeAgentTransactionResult {
  batchId: string;
  applied: boolean;
  mode: OfficeEditApplyMode;
  results: readonly OfficeAgentToolCallResult[];
  proposals: readonly OfficeEditProposal[];
  documentRevision?: OfficeDocumentRevision;
}

export interface OfficeExportBytesOptions {
  mode?: OfficeSaveMode;
  signal?: AbortSignal;
}

export interface OfficeSaveLocalOptions extends OfficeExportBytesOptions {
  fileName?: string;
  mimeType?: string;
  preferFileSystemAccess?: boolean;
  fileHandle?: unknown;
}

export interface OfficeSaveLocalResult {
  method: "file-system-access" | "download-link" | "headless-noop";
  byteLength: number;
  fileName: string;
}

export interface OfficeEditableSessionState {
  format: OfficeFormat;
  isDirty: boolean;
  canUndo: boolean;
  canRedo: boolean;
  pendingProposals: readonly OfficeEditProposal[];
}

export interface OfficeEditableSession<TFormat extends OfficeFormat = OfficeFormat> {
  readonly format: TFormat;
  getState(): OfficeEditableSessionState;
  subscribe(listener: (state: OfficeEditableSessionState) => void): () => void;
  getAgentTools(): readonly OfficeAgentToolDefinition[];
  applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    options?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult>;
  acceptProposal(proposalId: string): boolean;
  rejectProposal(proposalId: string): boolean;
  acceptAllProposals(batchId?: string): number;
  rejectAllProposals(batchId?: string): number;
  undo(): boolean;
  redo(): boolean;
  toBytes(options?: OfficeExportBytesOptions): Promise<Uint8Array>;
  saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult>;
}

export type XlsxAgentToolName =
  | "read_workbook_summary"
  | "read_range"
  | "write_cells"
  | "format_range"
  | "apply_conditional_heatmap"
  | "insert_or_update_chart"
  | "create_table"
  | "set_data_validation"
  | "set_freeze_panes"
  | "add_comment";

export interface XlsxAgentCellSnapshot {
  row: number;
  col: number;
  a1: string;
  value: unknown;
  formula: string | null;
  displayValue: string;
  numberFormat?: string | null;
}

export interface XlsxAgentCellDiff {
  row: number;
  col: number;
  a1: string;
  beforeValue: unknown;
  afterValue: unknown;
  beforeFormula: string | null;
  afterFormula: string | null;
  beforeDisplay: string;
  afterDisplay: string;
}

export interface XlsxAgentNormalizedRange {
  sheetName?: string;
  range: XlsxCellRange;
  a1: string;
}

export interface XlsxAgentNormalizedCell {
  sheetName?: string;
  cell: XlsxCellAddress;
  a1: string;
}

export interface XlsxAgentToolValidationResult {
  valid: boolean;
  errors: string[];
}

export interface XlsxAgentProposalMetadata {
  tool: XlsxAgentToolName;
  sheetIndex: number;
  sheetName: string;
  range?: XlsxCellRange;
  a1?: string;
  diffs?: readonly XlsxAgentCellDiff[];
  chartId?: string;
  tableName?: string;
  commentText?: string;
  [key: string]: unknown;
}

/**
 * Framework-neutral adapter interface for executing XLSX Agent tools against
 * any workbook engine / controller implementation.
 */
export interface XlsxAgentToolAdapter {
  executeTool(call: OfficeAgentToolCall): Promise<OfficeAgentToolCallResult> | OfficeAgentToolCallResult;
}

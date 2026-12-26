import type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
} from "@arcships/office-interaction";
import type { XlsxCellAddress, XlsxCellRange } from "../types";

export type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
};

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

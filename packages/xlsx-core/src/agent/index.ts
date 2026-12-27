export {
  XLSX_AGENT_TOOLS,
  getXlsxAgentToolDefinition,
  isXlsxAgentToolName,
  validateXlsxAgentToolCall,
} from "./tools";

export {
  boundingRangeForCells,
  buildXlsxCellStyleInputFromArgs,
  computeXlsxCellDiffs,
  countRangeCells,
  createXlsxAgentId,
  expandRangeCells,
  formatXlsxDiffPreview,
  normalizeXlsxAgentCell,
  normalizeXlsxAgentRange,
  normalizeXlsxColorInput,
  normalizeXlsxHexColor,
} from "./helpers";

export {
  createXlsxAgentSession,
  createXlsxAgentSessionFromDriver,
} from "./session";

export {
  createBlankXlsxWorkbook,
  createXlsxFromJson,
  extractXlsxContent,
} from "./create-xlsx";
export type {
  CreateBlankXlsxWorkbookOptions,
  CreateXlsxFromJsonSpec,
  XlsxExtractFormat,
  XlsxExtractedSheet,
  XlsxExtractedWorkbook,
  XlsxJsonSheetSpec,
} from "./create-xlsx";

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
  XlsxAgentCellDiff,
  XlsxAgentCellSnapshot,
  XlsxAgentNormalizedCell,
  XlsxAgentNormalizedRange,
  XlsxAgentProposalMetadata,
  XlsxAgentToolAdapter,
  XlsxAgentToolName,
  XlsxAgentToolValidationResult,
} from "./types";

export type {
  XlsxAgentCellMutationSnapshot,
  XlsxAgentDriver,
  XlsxAgentRecalculateResult,
  XlsxDriverSessionOptions,
  XlsxHeadlessAgentSession,
  XlsxHeadlessSessionOptions,
  XlsxHeadlessSessionSource,
} from "./session";

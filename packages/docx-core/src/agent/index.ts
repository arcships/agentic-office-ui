export {
  DOCX_AGENT_TOOL_NAMES,
  type DocxAgentToolName,
  type DocxAgentToolValidationResult,
  type DocxAgentToolExecutionOptions,
  type DocxAgentToolExecutionResult,
  type DocxAgentToolMutationMeta,
  type DocxBytePreservingExportOptions,
  type DocxBytePreservingExportResult,
  type DocxExportStrategy,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeEditApplyMode,
} from "./types";

export {
  DOCX_AGENT_TOOLS,
  getDocxAgentToolDefinition,
  validateDocxAgentToolCall,
  executeDocxAgentToolCall,
} from "./tools";

export {
  exportDocxBytePreserving,
  exportDocxBytePreservingDetailed,
  serializeParagraphStyleToPPr,
  serializeTextRunXml,
  serializeTextStyleToRPr,
} from "./byte-preserving-export";

export {
  createDocxAgentSession,
  type DocxHeadlessSessionOptions,
  type DocxHeadlessSessionSource,
  type HeadlessDocxAgentSession,
} from "./session";

export { shiftDocumentSectionStartNodeIndexes } from "../engine/section-break";

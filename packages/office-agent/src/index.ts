export * from "./protocol"
export {
  extractIWorkPreviewPdf,
  isIworkFormat,
  resolveIworkSourceFormat,
  type IworkPreviewExtractOptions,
  type IworkPreviewExtractResult,
  type IworkSourceFormat,
} from "./iwork-preview"
export {
  createOfficeAgentRuntime,
  openOfficeSession,
  type AttachOfficeSessionOptions,
  type CreateDocumentSpec,
  type ManagedOfficeSession,
  type OfficeAgentRuntime,
  type OfficeAgentRuntimeConfig,
  type OfficeFormatCreator,
  type OfficeFormatCreators,
  type OfficeFormatLoader,
  type OfficeFormatLoaderContext,
  type OfficeFormatLoaders,
  type OfficeSessionSource,
  type OfficeSessionSourceObject,
  type OpenOfficeSessionOptions,
  type OpenSingleOfficeSessionOptions,
} from "./runtime"
export {
  createOfficeAgentBridge,
  type OfficeAgentBridge,
  type OfficeAgentBridgeOptions,
  type OfficeAgentToolWithSession,
  type OfficeBinaryPayload,
} from "./bridge"
export {
  describeOfficeAgent,
  type CompactToolDescriptor,
  type DescribeOptions,
  type OfficeAgentDescription,
} from "./describe"
export {
  extractSessionContent,
  type ExtractContentFormat,
  type ExtractContentResult,
} from "./extract-content"
export {
  captureSessionPreview,
  encodeRgbaPng,
  type CapturePreviewOptions,
  type CapturePreviewResult,
  type PreviewBox,
  type PreviewCaptureHook,
  type PreviewCaptureHookResult,
} from "./preview-capture"
export {
  colIndexToLetters,
  colLettersToIndex,
  getSessionItem,
  parseXlsxCellRef,
  parseXlsxRangeRef,
  querySession,
  type GetResult,
  type ParsedXlsxCellRef,
  type ParsedXlsxRangeRef,
  type QueryMatch,
  type QueryResult,
} from "./query-engine"
export {
  assertXmlWellFormed,
  collectSignedOfdParts,
  isSignedOfdPart,
  rawGet,
  rawListParts,
  rawSet,
  validateXmlWellFormed,
  type RawGetResult,
  type RawPartInfo,
  type RawSetInput,
  type RawSetResult,
  type XmlWellFormedResult,
} from "./raw-xml"
export {
  batchMutateSession,
  mutateSession,
  type BatchResult,
  type MutateOp,
  type MutateOptions,
  type MutateResult,
  type StructuralVerb,
} from "./structural-verbs"
export {
  validateDocumentBytes,
  type ValidationIssue,
  type ValidationReport,
  type ValidationSeverity,
} from "./validator"
export {
  dispatchLlmToolCall,
  formatNamespacedToolName,
  parseNamespacedToolName,
  toAnthropicTools,
  toGeminiTools,
  toOpenAITools,
  type AnthropicToolDefinition,
  type DispatchLlmToolCallInput,
  type GeminiFunctionDeclaration,
  type GeminiToolsPayload,
  type LlmToolAdapterOptions,
  type OpenAIToolDefinition,
} from "./llm-adapters"
export * from "./transports"

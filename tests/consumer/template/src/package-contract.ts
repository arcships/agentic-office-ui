import {
  bundledDocxWasmUrl,
  createDocxPageReferenceDraft,
  createDocxRegionReferenceDraft,
  createDocxTextReferenceDraft,
  createDocxRuntime,
  describeDocxReference,
  resolveDocxReference,
  setWasmSource as setLegacyDocxWasmSource,
  type DocModel,
  type DocxOfficeReferenceDraft,
  type DocxReferenceContext,
} from "@arcships/docx-core";
import {
  createDocxDocument,
  createDocxFromMarkdown,
  extractDocxContent,
  mergeDocxTemplate,
  validateDocxBytes,
} from "@arcships/docx-core/agent";
import {
  cloneDocModel,
  layoutDocument,
  type DocModel as PureDocModel,
} from "@arcships/docx-core/core";
import {
  DocxImportError,
  createDocxRuntime as createDocxRuntimeFromSubpath,
  type DocxFileLike,
  type DocxImportDiagnostic,
  type DocxImportDiagnosticType,
  type DocxImportErrorCode,
  type DocxImportOptions,
  type DocxImportResult,
  type DocxImportSource,
  type DocxImportWorkerTimings,
  type DocxRuntime,
  type DocxRuntimeConfig,
  type DocxRuntimeLimits,
  type DocxRuntimeLoader,
  type DocxSource,
  type DocxUrlPolicy,
} from "@arcships/docx-core/runtime";
import { bundledDocxWasmUrl as docxWasmFromSubpath } from "@arcships/docx-core/wasm-url";
import {
  bundledXlsxWasmUrl,
  canUseConfiguredWasmSourceInWorker,
  createXlsxCellReferenceDraft,
  createXlsxChartReferenceDraft,
  createXlsxRangeReferenceDraft,
  createXlsxRegionReferenceDraft,
  createXlsxWorksheetReferenceDraft,
  describeXlsxReference,
  getConfiguredWorkerWasmSource,
  getSheetsWasmModule,
  resolveXlsxReference,
  setWasmSource as setLegacyXlsxWasmSource,
  type XlsxOfficeReferenceDraft,
  type XlsxReferenceContext,
  type XlsxReferenceSheet,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import { columnLabel, rangeToA1, type XlsxChart } from "@arcships/xlsx-core/core";
import {
  createBlankXlsxWorkbook,
  createXlsxFromJson,
  extractXlsxContent,
} from "@arcships/xlsx-core/agent";
import {
  XlsxRuntimeError,
  createXlsxRuntime,
  type XlsxRuntime,
  type XlsxRuntimeConfig,
  type XlsxRuntimeDiagnostic,
  type XlsxRuntimeErrorCode,
  type XlsxRuntimeParseOptions,
} from "@arcships/xlsx-core/runtime";
import { bundledXlsxWasmUrl as xlsxWasmFromSubpath } from "@arcships/xlsx-core/wasm-url";
import {
  createPptxObjectReferenceDraft,
  createPptxRegionReferenceDraft,
  createPptxSlideReferenceDraft,
  describePptxReference,
  pptxReferenceKindForObject,
  resolvePptxReference,
  type PptxObjectReferenceOptions,
  type PptxOfficeReferenceDraft,
  type PptxReferenceContext,
} from "@arcships/pptx-core";
import {
  createPptxDocumentSession,
  createPptxPreviewSession,
  type PptxDocumentSession,
  type PptxDocumentSessionOptions,
  type PptxPreviewSession,
  type PptxPreviewSessionOptions,
  type PptxPreviewSource,
} from "@arcships/pptx-core/browser";
import {
  createPptxFromOutline,
  extractPptxContent,
} from "@arcships/pptx-core/editor";
import {
  DocxContextMenu,
  DocxDragOverlay,
  DocxEditorViewer,
  DocxFormFieldLayer,
  DocxImageLayer,
  DocxPageBody,
  DocxPageFooter,
  DocxPageHeader,
  DocxPageSurface,
  DocxPageWrapper,
  DocxParagraphHost,
  DocxTableHost,
  DocxThumbnailPanel,
  DocxToolbar,
  DocxTrackedChangeGutter,
  DocxViewer,
  DocxViewerRoot,
  createDocxViewerPageSurfaceRegistry,
  ensureDocxViewerPageSurfaceRegistry,
  notifyDocxViewerPageSurfaceListeners,
  renderParagraphRuns,
  renderStaticHtml,
  subscribeDocxViewerPageSurfaces,
  useDocxViewerThumbnails,
  type DocxViewerThumbnails,
  type UseDocxEditorOptions,
  type UseDocxViewerThumbnailsOptions,
} from "@arcships/vue-docx";
import {
  MemoChartSvg,
  MemoSurfaceChartComposite,
  XlsxChartOverlay,
  XlsxContextMenu,
  XlsxFormulaBar,
  XlsxGrid,
  XlsxImageLayer,
  XlsxRibbon,
  XlsxSelectionOverlay,
  XlsxSheetTabs,
  XlsxToolbar,
  XlsxViewer,
  useXlsxViewerController,
  type ChartLayout,
  type ChartRendererPalette,
  type ChartSvgProps,
  type LegendItem,
  type XlsxDiagnostic,
} from "@arcships/vue-xlsx";
import { MemoChartSvg as MemoChartSvgFromSubpath } from "@arcships/vue-xlsx/chart";
import {
  buildRegionMapLegendItems,
  normalizeRegionMapKey,
} from "@arcships/vue-xlsx/map";
import { MemoSurfaceChartComposite as MemoSurfaceChartCompositeFromSubpath } from "@arcships/vue-xlsx/webgl";
import {
  DEFAULT_PDF_MAX_FILE_SIZE,
  PdfViewer,
  bundledPdfiumWasmUrl,
  createPdfPageReferenceDraft,
  createPdfRegionReferenceDraft,
  createPdfTextReferenceDraft,
  createPdfRenderRuntime,
  describePdfReference,
  normalizePdfReferenceRect,
  resolvePdfReference,
  type PdfDiagnostic,
  type PdfLoadOptions,
  type PdfOfficeReferenceDraft,
  type PdfReferenceContext,
  type PdfRenderDocument,
  type PdfRenderRuntime,
  type PdfRenderRuntimeConfig,
  type PdfSource,
} from "@arcships/vue-pdf";
import {
  PDF_AGENT_TOOLS,
  createHeadlessPdfAgentSession,
  createPdfAgentSession,
  type HeadlessPdfAgentSession,
  type HeadlessPdfSessionOptions,
  type HeadlessPdfSessionSource,
} from "@arcships/vue-pdf/headless";
import {
  PptxStage,
  PptxThumbnail,
  PptxViewer,
  usePptxDocument,
  usePptxPlayback,
  type PptxPreviewDocument,
  type PptxStageExpose,
  type UsePptxDocumentReturn,
  type UsePptxPlaybackReturn,
} from "@arcships/vue-pptx";
import {
  createOfdDocumentModel,
  exportOfdAsPdf,
  exportOfdBytes,
  parseOfdBytes,
  type OfdDocument,
  type OfdEditableModel,
} from "@arcships/ofd-core";
import {
  decodeSeSeal,
  sha256Hex,
  type OfdAnnotation,
  type OfdSaveMode,
  type OfdSealInfo,
} from "@arcships/ofd-core/core";
import {
  OFD_AGENT_TOOLS,
  createOfdAgentSession as createOfdCoreAgentSession,
  createOfdDocument,
  openOfdAgentSession,
  type OfdAgentSessionOptions as OfdCoreAgentSessionOptions,
  type OfdEditableSession as OfdCoreEditableSession,
} from "@arcships/ofd-core/agent";
import {
  OFFICE_AGENT_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_METHODS,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  extractVbaSourcesFromProjectBin,
  formatCanonicalHandle,
  openOfficeSession,
  parseCanonicalHandle,
  toAnthropicToolResult,
  toAnthropicTools,
  toGeminiToolResult,
  toGeminiTools,
  toOpenAIToolResult,
  toOpenAITools,
} from "@arcships/office-agent";
import {
  base64ToBytes,
  bytesToBase64,
  type McpJsonRpcRequest,
  type McpJsonRpcResponse,
  type OfficeAgentEvent,
  type OfficeAgentPolicy,
  type OfficeAgentRpcMethod,
  type OfficeSessionSummary,
} from "@arcships/office-agent/protocol";
import {
  attachBroadcastChannelBridge,
  attachMessagePortBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  createBroadcastChannelClient,
  createMcpHandler,
  createMessagePortClient,
  mountGlobalBridge,
  registerWebMcpTools,
} from "@arcships/office-agent/transports";
import {
  OfdEditor,
  OfdPageCanvas,
  OfdViewer,
  createOfdAgentSession,
  useOfdAgentSession,
  type OfdAgentSessionOptions,
  type OfdEditableSession,
} from "@arcships/vue-ofd";
import {
  FileUpload,
  OfficeObjectOutlineLayer,
  OfficeRegionSelector,
  type FileUploadRejection,
  type FileUploadRejectionCode,
  type OfficeObjectOutline,
  type OfficeObjectOutlineLayerProps,
  type OfficeRegionSelectorProps,
} from "@arcships/vue-ui";
import {
  OfficeInteractionValidationError,
  applyOfficeSelectionKeyboard,
  confirmOfficeCandidate,
  createOfficeCandidateNavigationState,
  createOfficeReferenceId,
  createOfficeSelectionSessionState,
  parseOfficeObjectReference,
  parseOfficeReferenceConfirmEvent,
  reduceOfficeCandidateNavigation,
  reduceOfficeSelectionSession,
  type OfficeCandidateNavigationState,
  type OfficeObjectReference,
  type OfficeReferenceConfirmEvent,
  type OfficeSelectionCancelEvent,
  type OfficeSelectionKeyboardResult,
  type OfficeSelectionSessionState,
} from "@arcships/office-interaction";

export const publicRuntimeExports = {
  OfficeInteractionValidationError,
  applyOfficeSelectionKeyboard,
  confirmOfficeCandidate,
  createOfficeCandidateNavigationState,
  createOfficeReferenceId,
  createOfficeSelectionSessionState,
  parseOfficeObjectReference,
  parseOfficeReferenceConfirmEvent,
  reduceOfficeCandidateNavigation,
  reduceOfficeSelectionSession,
  OfficeObjectOutlineLayer,
  OfficeRegionSelector,
  bundledDocxWasmUrl,
  createDocxPageReferenceDraft,
  createDocxRegionReferenceDraft,
  createDocxTextReferenceDraft,
  bundledXlsxWasmUrl,
  createXlsxCellReferenceDraft,
  createXlsxChartReferenceDraft,
  createXlsxRangeReferenceDraft,
  createXlsxRegionReferenceDraft,
  createXlsxWorksheetReferenceDraft,
  cloneDocModel,
  columnLabel,
  createDocxRuntime,
  createDocxRuntimeFromSubpath,
  describeDocxReference,
  describeXlsxReference,
  createXlsxRuntime,
  DocxImportError,
  docxWasmFromSubpath,
  layoutDocument,
  rangeToA1,
  xlsxWasmFromSubpath,
  XlsxRuntimeError,
  DocxViewer,
  XlsxViewer,
  useXlsxViewerController,
  PdfViewer,
  DEFAULT_PDF_MAX_FILE_SIZE,
  bundledPdfiumWasmUrl,
  createPdfPageReferenceDraft,
  createPdfRegionReferenceDraft,
  createPdfTextReferenceDraft,
  createPdfRenderRuntime,
  describePdfReference,
  normalizePdfReferenceRect,
  resolveDocxReference,
  resolvePdfReference,
  resolveXlsxReference,
  createPptxObjectReferenceDraft,
  createPptxRegionReferenceDraft,
  createPptxSlideReferenceDraft,
  describePptxReference,
  pptxReferenceKindForObject,
  resolvePptxReference,
  createPptxDocumentSession,
  createPptxPreviewSession,
  PptxStage,
  PptxThumbnail,
  PptxViewer,
  usePptxDocument,
  usePptxPlayback,
  createOfdDocumentModel,
  exportOfdAsPdf,
  exportOfdBytes,
  parseOfdBytes,
  decodeSeSeal,
  sha256Hex,
  createDocxDocument,
  createDocxFromMarkdown,
  extractDocxContent,
  mergeDocxTemplate,
  validateDocxBytes,
  createBlankXlsxWorkbook,
  createXlsxFromJson,
  extractXlsxContent,
  createPptxFromOutline,
  extractPptxContent,
  OFD_AGENT_TOOLS,
  createOfdCoreAgentSession,
  createOfdDocument,
  openOfdAgentSession,
  OfdEditor,
  OfdPageCanvas,
  OfdViewer,
  createOfdAgentSession,
  useOfdAgentSession,
  PDF_AGENT_TOOLS,
  createHeadlessPdfAgentSession,
  createPdfAgentSession,
  OFFICE_AGENT_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_METHODS,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  openOfficeSession,
  toAnthropicTools,
  toAnthropicToolResult,
  toGeminiTools,
  toGeminiToolResult,
  toOpenAITools,
  toOpenAIToolResult,
  parseCanonicalHandle,
  formatCanonicalHandle,
  extractVbaSourcesFromProjectBin,
  base64ToBytes,
  bytesToBase64,
  attachBroadcastChannelBridge,
  attachMessagePortBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  createBroadcastChannelClient,
  createMcpHandler,
  createMessagePortClient,
  mountGlobalBridge,
  registerWebMcpTools,
  MemoChartSvgFromSubpath,
  buildRegionMapLegendItems,
  normalizeRegionMapKey,
  MemoSurfaceChartCompositeFromSubpath,
  FileUpload,
};

// These names were already public in 0.1.x. They remain executable through
// 0.x while declarations steer new consumers to the high-level APIs.
export const legacyPublicExports = {
  setLegacyDocxWasmSource,
  setLegacyXlsxWasmSource,
  canUseConfiguredWasmSourceInWorker,
  getConfiguredWorkerWasmSource,
  getSheetsWasmModule,
  DocxEditorViewer,
  DocxViewerRoot,
  DocxPageWrapper,
  DocxPageSurface,
  DocxPageHeader,
  DocxPageFooter,
  DocxPageBody,
  DocxParagraphHost,
  DocxTableHost,
  DocxImageLayer,
  DocxFormFieldLayer,
  DocxTrackedChangeGutter,
  DocxContextMenu,
  DocxToolbar,
  DocxThumbnailPanel,
  DocxDragOverlay,
  renderParagraphRuns,
  renderStaticHtml,
  useDocxViewerThumbnails,
  createDocxViewerPageSurfaceRegistry,
  ensureDocxViewerPageSurfaceRegistry,
  subscribeDocxViewerPageSurfaces,
  notifyDocxViewerPageSurfaceListeners,
  MemoChartSvg,
  MemoSurfaceChartComposite,
  XlsxGrid,
  XlsxToolbar,
  XlsxRibbon,
  XlsxFormulaBar,
  XlsxSheetTabs,
  XlsxChartOverlay,
  XlsxImageLayer,
  XlsxSelectionOverlay,
  XlsxContextMenu,
};

export type PublicTypeExports = {
  officeCandidates: OfficeCandidateNavigationState;
  officeReference: OfficeObjectReference;
  officeReferenceConfirm: OfficeReferenceConfirmEvent;
  officeSelectionCancel: OfficeSelectionCancelEvent;
  officeSelectionKeyboard: OfficeSelectionKeyboardResult;
  officeSelectionSession: OfficeSelectionSessionState;
  officeObjectOutline: OfficeObjectOutline;
  officeObjectOutlineProps: OfficeObjectOutlineLayerProps;
  officeRegionSelectorProps: OfficeRegionSelectorProps;
  document: DocModel;
  docxOfficeReferenceDraft: DocxOfficeReferenceDraft;
  docxReferenceContext: DocxReferenceContext;
  workbook: XlsxViewerController;
  xlsxOfficeReferenceDraft: XlsxOfficeReferenceDraft;
  xlsxReferenceContext: XlsxReferenceContext;
  xlsxReferenceSheet: XlsxReferenceSheet;
  pptxOfficeReferenceDraft: PptxOfficeReferenceDraft;
  pptxObjectReferenceOptions: PptxObjectReferenceOptions;
  pptxReferenceContext: PptxReferenceContext;
  pptxDocumentSession: PptxDocumentSession;
  pptxDocumentSessionOptions: PptxDocumentSessionOptions;
  pptxPreviewSession: PptxPreviewSession;
  pptxPreviewSessionOptions: PptxPreviewSessionOptions;
  pptxPreviewSource: PptxPreviewSource;
  pptxPreviewDocument: PptxPreviewDocument;
  pptxStageExpose: PptxStageExpose;
  pptxDocumentComposable: UsePptxDocumentReturn;
  pptxPlaybackComposable: UsePptxPlaybackReturn;
  ofdDocument: OfdDocument;
  ofdEditableModel: OfdEditableModel;
  ofdAnnotation: OfdAnnotation;
  ofdSaveMode: OfdSaveMode;
  ofdSealInfo: OfdSealInfo;
  ofdAgentSessionOptions: OfdAgentSessionOptions;
  ofdEditableSession: OfdEditableSession;
  ofdCoreAgentSessionOptions: OfdCoreAgentSessionOptions;
  ofdCoreEditableSession: OfdCoreEditableSession;
  headlessPdfAgentSession: HeadlessPdfAgentSession;
  headlessPdfSessionOptions: HeadlessPdfSessionOptions;
  headlessPdfSessionSource: HeadlessPdfSessionSource;
  mcpJsonRpcRequest: McpJsonRpcRequest;
  mcpJsonRpcResponse: McpJsonRpcResponse;
  officeAgentEvent: OfficeAgentEvent;
  officeAgentPolicy: OfficeAgentPolicy;
  officeAgentRpcMethod: OfficeAgentRpcMethod;
  officeSessionSummary: OfficeSessionSummary;
  docxEditorOptions: UseDocxEditorOptions;
  xlsxDiagnostic: XlsxDiagnostic;
  pdfSource: PdfSource;
  pdfDiagnostic: PdfDiagnostic;
  pdfLoadOptions: PdfLoadOptions;
  pdfOfficeReferenceDraft: PdfOfficeReferenceDraft;
  pdfReferenceContext: PdfReferenceContext;
  pdfRenderDocument: PdfRenderDocument;
  pdfRenderRuntime: PdfRenderRuntime;
  pdfRenderRuntimeConfig: PdfRenderRuntimeConfig;
  pureDocument: PureDocModel;
  pureWorkbookChart: XlsxChart;
  docxFile: DocxFileLike;
  docxSource: DocxSource;
  docxUrlPolicy: DocxUrlPolicy;
  docxRuntimeLimits: DocxRuntimeLimits;
  docxRuntimeConfig: DocxRuntimeConfig;
  docxRuntimeLoader: DocxRuntimeLoader;
  docxRuntime: DocxRuntime;
  docxImportSource: DocxImportSource;
  docxImportErrorCode: DocxImportErrorCode;
  docxImportResult: DocxImportResult;
  docxImportDiagnosticType: DocxImportDiagnosticType;
  docxImportDiagnostic: DocxImportDiagnostic;
  docxImportOptions: DocxImportOptions;
  docxImportTimings: DocxImportWorkerTimings;
  xlsxRuntime: XlsxRuntime;
  xlsxRuntimeConfig: XlsxRuntimeConfig;
  xlsxRuntimeDiagnostic: XlsxRuntimeDiagnostic;
  xlsxRuntimeErrorCode: XlsxRuntimeErrorCode;
  xlsxRuntimeParseOptions: XlsxRuntimeParseOptions;
  legacyDocxViewerThumbnails: DocxViewerThumbnails;
  legacyDocxViewerThumbnailOptions: UseDocxViewerThumbnailsOptions;
  legacyChartPalette: ChartRendererPalette;
  legacyChartProps: ChartSvgProps;
  legacyChartLayout: ChartLayout;
  legacyLegendItem: LegendItem;
  fileUploadRejection: FileUploadRejection;
  fileUploadRejectionCode: FileUploadRejectionCode;
  validationFailedRpcCode: typeof OFFICE_AGENT_RPC_ERROR_CODES.VALIDATION_FAILED;
  unauthorizedRpcCode: typeof OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED;
};

/**
 * @arcships/vue-pdf
 *
 * Vue 3 PDF viewer component with PDFium-based rendering.
 */

export type {
  OfficeDocumentRevision,
  OfficeObjectReference,
  OfficeReferenceCandidateChange,
  OfficeReferenceConfirmEvent,
  OfficeReferenceError,
  OfficeReferenceResolveEvent,
  OfficeReferenceSurfaceExposed,
  OfficeReferenceSurfaceProps,
  OfficeRegionDraftChange,
  OfficeSelectionCancelEvent,
  OfficeSelectionMode,
} from "@arcships/office-interaction"

// PDF viewer
export { default as PdfViewer } from "./components/PdfViewer.vue"
/**
 * Editable PDF shell: upstream toolbar/ribbon, page canvas, side panels and
 * dialogs on top of the shipped PDFium raster pipeline.
 */
export { default as PdfEditor } from "./components/PdfEditor.vue"
/**
 * Minimal embeddable PDF renderer with vertical scroll through all pages.
 * Toolbar-free by default — hosts own all controls. Set `showToolbar` to render
 * the shared `PdfViewerToolbar` (page, zoom, rotate, sidebar, search, download,
 * print); layout stays host-controlled through `pageLayout`, so its menu items
 * are disabled. A bookmark outline is shown when the document has one, and page
 * thumbnails use the shared viewer strip; both can be disabled through
 * `showOutline` / `showThumbnails`. Renders every page as a stacked image in a
 * scrollable container.
 *
 * @example
 * ```vue
 * <PdfSurface
 *   ref="surfaceRef"
 *   :source="{ kind: 'url', url: '/doc.pdf' }"
 *   :show-toolbar="true"
 *   @document-load-success="pages = $event"
 * />
 * // surfaceRef.value.scrollToPage(3)
 * ```
 */
export { default as PdfSurface } from "./components/PdfSurface.vue"
export {
  PDF_FILE_ACCEPT,
  PDF_FILE_EXTENSIONS,
  PDF_FILE_MIME_TYPES,
  isSupportedPdfFileName,
  pdfFileExtension,
} from "./pdf-file-types"
export {
  DEFAULT_PDF_MAX_FILE_SIZE,
  PdfSourceError,
  loadVerifiedPdfSource,
  localizePdfErrorMessage,
  toPdfLoadError,
} from "./pdf-url-policy"
export type { PdfLoadErrorMessages } from "./pdf-url-policy"
export {
  bundledPdfiumWasmUrl,
  createPdfRenderRuntime,
  disposeSharedPdfiumEngines,
} from "./pdf/pdf-render-runtime"
export {
  CJK_GLYPH_PATTERN,
  OFFLINE_CJK_FONT_STACK,
  compositeUnrenderedCjkGlyphs,
  findUnrenderedCjkGlyphs,
  hasMissingCjkCandidateGlyphs,
} from "./pdf/pdf-cjk-fallback"
export type {
  CompositeCjkFallbackOptions,
  UnrenderedCjkGlyph,
} from "./pdf/pdf-cjk-fallback"
export type { PdfOutlineItem } from "./pdf/pdf-outline"
export {
  DEFAULT_PDF_MAX_RENDER_PIXELS,
  MAX_PDF_RENDER_DPR,
  MAX_PDF_RENDER_SCALE,
  PdfRenderError,
  resolvePdfFormFieldValue,
  resolvePdfPageRenderParameters,
} from "./pdf/pdf-render-runtime"
export {
  createPdfBehaviorReferenceDraft,
  createPdfNativeObjectReferenceDraft,
  createPdfPageReferenceDraft,
  createPdfRegionReferenceDraft,
  createPdfTextReferenceDraft,
  createPdfVisualObjectReferenceDraft,
  describePdfBehavior,
  describePdfNativeObject,
  describePdfReference,
  describePdfVisualObject,
  normalizePdfReferenceRect,
  resolvePdfBehaviorRecords,
  resolvePdfReference,
} from "./pdf/pdf-reference-adapter"
export type {
  PdfOfficeReference,
  PdfOfficeReferenceDraft,
  PdfReferenceContext,
  PdfReferenceDescriptorLabels,
  PdfTextReferenceSelection,
} from "./pdf/pdf-reference-adapter"
export {
  createPdfBehaviorLabels,
  createPdfBehaviorRecords,
  PDF_BEHAVIOR_REFERENCE_KIND,
  pdfBehaviorLocatorValue,
  pdfNativeObjectType,
} from "./pdf/pdf-native-objects"
export type {
  PdfAttachmentSource,
  PdfBehaviorKind,
  PdfBehaviorLabels,
  PdfBehaviorRecord,
  PdfBehaviorSource,
  PdfLayerSource,
  PdfPermissionsSource,
  PdfSignatureSource,
  PdfVisualObjectDetection,
  PdfVisualObjectProvider,
} from "./pdf/pdf-native-objects"
export {
  createPdfObjectRegistry,
  pdfBehaviorObjectDescriptor,
  pdfBehaviorReferenceKind,
  pdfNativeObjectDescriptor,
  pdfVisualObjectDescriptor,
  withPdfVisualPage,
  PDF_BEHAVIOR_OBJECT_PROVIDER,
  PDF_NATIVE_OBJECT_PROVIDER,
  PDF_STAGE2_KINDS,
  PDF_STAGE4_KINDS,
  PDF_VISUAL_KINDS,
  PDF_VISUAL_OBJECT_PROVIDER,
} from "./pdf/pdf-object-index"
export type { PdfVisualObjectRecord } from "./pdf/pdf-object-index"
export type {
  PdfAnnotationAppearancePatch,
  PdfFormFieldDescriptor,
  PdfFormFieldOption,
  PdfFormFieldType,
  PdfFormFieldValue,
  PdfOpenDocumentOptions,
  PdfPageRenderOptions,
  PdfPageRenderParameters,
  PdfPageTextLayer,
  PdfPageTextLayerGlyph,
  PdfPasswordHandler,
  PdfPasswordRequest,
  PdfRenderAnnotation,
  PdfRenderDocument,
  PdfRenderErrorCode,
  PdfRenderPageInfo,
  PdfRenderRect,
  PdfRenderRuntime,
  PdfRenderRuntimeConfig,
  PdfRotation,
  PdfSearchHit,
  PdfSearchState,
  PdfSearchStatus,
  PdfSelectionSegment,
  PdfSelectionState,
  PdfThumbnailRenderOptions,
} from "./pdf/pdf-render-runtime"
export type { PageTextSlice, PdfPageGeometry } from "@embedpdf/models"
export type {
  PdfDiagnostic,
  PdfLoadError,
  PdfLoadErrorCode,
  PdfLoadOptions,
  PdfSource,
  PdfUrlPolicy,
  PdfVerifiedDocument,
} from "./pdf-url-policy"

/** Page layout modes (continuous / single / spread) and their row geometry. */
export {
  PDF_PAGE_LAYOUTS,
  isPdfSpreadLayout,
  normalizePdfPageLayout,
  pdfPageAtPoint,
  pdfPageIndexAtOffset,
  pdfPageLayoutRows,
  pdfRowIndexAtOffset,
  pdfRowsInViewport,
  pdfSnapTopForRow,
  pdfSpreadPagePair,
  pdfSpreadStepPage,
  resolvePdfPageLayoutMetrics,
} from "./pdf/pdf-page-layout"
export type {
  PdfPageDisplaySize,
  PdfPageLayout,
  PdfPageLayoutMetrics,
  PdfPageLayoutOptions,
  PdfPageLayoutRow,
} from "./pdf/pdf-page-layout"

export {
  PDF_AGENT_TOOLS,
  createPdfAgentSession,
  validatePdfAgentToolCall,
} from "./pdf/pdf-agent"
export type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
  OfficeEditProposal,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
  PdfAgentSessionHost,
  PdfAgentSessionOptions,
  PdfEditableSession,
  PdfHistoryEntry,
} from "./pdf/pdf-agent"
export { usePdfAgentSession } from "./pdf/usePdfAgentSession"
export {
  DEFAULT_IWORK_MAX_ENTRIES,
  DEFAULT_IWORK_MAX_SINGLE_ENTRY_BYTES,
  IWORK_FILE_EXTENSIONS,
  IWORK_FILE_MIME_TYPES,
  IWORK_PREVIEW_PDF_ENTRY,
  extractIworkPreviewPdf,
  isIworkFileName,
  isIworkFormat,
  resolveIworkSourceFormat,
} from "./pdf/iwork-preview"
export type {
  IworkPreviewExtractOptions,
  IworkPreviewExtractResult,
  IworkSourceFormat,
} from "./pdf/iwork-preview"
export {
  buildPdfAnnotationObject,
  createPdfAnnotationId,
  parseHexColorToRgb,
  pdfAnnotationSubtypeLabel,
  resolveTextRangeRects,
  toEmbedPdfRect,
  toIncrementalAnnotationSpec,
} from "./pdf/pdf-mutation-runtime"
export type {
  BuiltPdfAnnotation,
  PdfAnnotationCreateBase,
  PdfAnnotationCreateInput,
  PdfAnnotationCreateKind,
  PdfDocumentDirtyState,
  PdfFreeTextCreateInput,
  PdfInkCreateInput,
  PdfLineCreateInput,
  PdfRedactCreateInput,
  PdfSaveOptions,
  PdfSaveResult,
  PdfSaveStrategy,
  PdfShapeCreateInput,
  PdfStampCreateInput,
  PdfStickyNoteCreateInput,
  PdfTextMarkupCreateInput,
} from "./pdf/pdf-mutation-runtime"
export {
  appendPdfIncrementalUpdate,
  hasPdfByteRangeSignature,
  savePdfBytesToLocal,
} from "./pdf/pdf-save"
export type {
  IncrementalAnnotationSpec,
  IncrementalAnnotationSubtype,
  PdfSaveLocalOptions,
  PdfSaveLocalResult,
  PdfSaveMode,
} from "./pdf/pdf-save"

export type {
  PdfEditorFeatureFlags,
  PdfEditorLeftPanel,
  PdfEditorMode,
  PdfEditorProps,
  PdfEditorRightPanel,
  PdfViewerProps,
  PdfZoomLevel,
} from "./types"

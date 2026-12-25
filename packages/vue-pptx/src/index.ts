import PptxViewerComponent from "./PptxViewer.vue"
import "./style.css"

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

export const PptxViewer = PptxViewerComponent
export { default as PptxEditor } from "./PptxEditor.vue"
export { default as PptxEditorStage } from "./PptxEditorStage.vue"
export { default as PptxThumbnail } from "./PptxThumbnail.vue"
export { default as PptxStage } from "./PptxStage.vue"
export { default as PptxLinkMenu } from "./PptxLinkMenu.vue"
export {
  PPTX_FILE_ACCEPT,
  PPTX_FILE_EXTENSIONS,
  PPTX_FILE_MIME_TYPES,
  isSupportedPptxFileName,
  pptxFileExtension,
} from "./pptx-file-types"
export { usePptxDocument } from "./composables/usePptxDocument"
export { usePptxPlayback } from "./composables/usePptxPlayback"
export { usePptxEditor } from "./composables/usePptxEditor"
export { usePptxAgentSession } from "./composables/usePptxAgentSession"
export type {
  PptxEditorLayoutScriptOutcome,
  PptxEditorSource,
  UsePptxEditorOptions,
  UsePptxEditorReturn,
} from "./composables/usePptxEditor"
export type {
  PptxAgentSession,
  UsePptxAgentSessionOptions,
} from "./composables/usePptxAgentSession"
export type { PptxEditorMode } from "./PptxEditor.vue"
export {
  PPTX_FONT_FAMILIES,
  PPTX_SHAPE_PRESETS,
  computeSnapGuides,
  elementBoxToRectPx,
  getShapeSvgSpec,
  pptxFillToCss,
  pptxHexToCss,
  type RectPx,
  type ShapeSvgSpec,
  type SnapGuide,
  type SnapResult,
} from "./editor-geometry"

export type {
  PptxDocumentState,
  PptxSearchState,
  PptxSearchStatus,
  PptxStageContextMenu,
  PptxStageExpose,
  PptxStageLinkActivate,
  PptxStageObjectClick,
  PptxStageSelection,
  PptxStageTarget,
  UsePptxDocumentOptions,
  UsePptxDocumentReturn,
  UsePptxPlaybackOptions,
  UsePptxPlaybackReturn,
} from "./headless-types"

export type {
  PptxCapabilityReport,
  PptxFeatureDisposition,
  PptxFeatureRecord,
  PptxObjectHyperlink,
  PptxObjectIdentity,
  PptxPlaybackDocument,
  PptxPlaybackErrorCode,
  PptxPlaybackSlide,
  PptxPlaybackWarning,
  PptxPreviewDocument,
  PptxPreviewErrorCode,
  PptxPreviewLimits,
  PptxPreviewWarning,
  PptxSearchResult,
  PptxSlideInfo,
} from "@arcships/pptx-core"
export type {
  PptxActionRequest,
  PptxApproximationPolicy,
  PptxDocumentSession,
  PptxDocumentSessionFactory,
  PptxDocumentSessionOptions,
  PptxFileLike,
  PptxPlaybackController,
  PptxPlaybackControllerOptions,
  PptxPlaybackEvent,
  PptxPlaybackSnapshot,
  PptxPlaybackStatus,
  PptxPreviewOpenOptions,
  PptxPreviewSession,
  PptxPreviewSessionFactory,
  PptxPreviewSessionOptions,
  PptxPreviewSource,
} from "@arcships/pptx-core/browser"

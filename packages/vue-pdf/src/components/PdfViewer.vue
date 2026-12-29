<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import type { PdfPageGeometry, Position } from "@embedpdf/models"
import { expandToWordBoundary, glyphAt, rectsWithinSlice } from "@embedpdf/plugin-selection"
import { createTouchGestureTracker, nextDoubleTapZoom } from "@arcships/office-runtime/touch-gestures"
import {
  createLatestTaskCoordinator,
  createOfficeTaskSequence,
  sanitizeOfficeUrl,
  type OfficeSource,
  type OfficeUrlPolicy,
} from "@arcships/office-runtime"
import {
  DEFAULT_PDF_MAX_FILE_SIZE,
  loadVerifiedPdfSource,
  localizePdfErrorMessage,
  toPdfLoadError,
  type PdfDiagnostic,
  type PdfLoadError,
  type PdfSource,
} from "../pdf-url-policy"
import {
  createPdfRenderRuntime,
  type PdfRenderDocument,
  type PdfRenderRect,
  type PdfRenderRuntime,
  type PdfRotation,
  type PdfSearchHit,
  type PdfSelectionState,
  type PdfPageTextLayer,
  type PdfPageTextLayerGlyph,
} from "../pdf/pdf-render-runtime"
import {
  pdfCanonicalRectToDisplay,
  pdfCanonicalToDisplayTransform,
  pdfDisplayPointToCanonical,
} from "../pdf/pdf-coordinate-transform"
import {
  nearestGlyphWithinContainingRun,
  wordRangeFromCharacterTexts,
} from "../pdf/pdf-selection-interaction"
import { hasUnmappedPdfText } from "../pdf/pdf-selection-range"
import {
  normalizePdfPageLayout,
  pdfPageIndexAtOffset,
  pdfSpreadPagePair,
  resolvePdfPageLayoutMetrics,
  type PdfPageLayout,
} from "../pdf/pdf-page-layout"
import { currentRenderDpr, watchDevicePixelRatio } from "../pdf/pdf-device-pixel-ratio"
import type { PdfViewerProps, PdfZoomLevel } from "../types"
import { formatOfficeMessage } from "@arcships/office-interaction"
import {
  DocumentViewerSidebar,
  DocumentViewerSidebarSkeleton,
  OfficeButton,
  OfficeEmptyState,
  OfficeErrorState,
  OfficeIcon,
  OfficeLoadingState,
  OfficePopover,
  OfficeStatusBar,
  isEditableViewerTarget,
  useViewerKeys,
  useFileDrop,
  FILE_DROP_OUTLINE,
} from "@arcships/vue-ui"
import type { ViewerKeyCommand } from "@arcships/vue-ui"
import { providePdfMessages } from "../i18n"
import { PDF_FILE_EXTENSIONS, PDF_FILE_MIME_TYPES } from "../pdf-file-types"
import { usePdfThumbnails } from "../composables/use-pdf-thumbnails"
import PdfThumbnailStrip from "./PdfThumbnailStrip.vue"
import PdfViewerToolbar from "./PdfViewerToolbar.vue"

const props = withDefaults(defineProps<PdfViewerProps>(), {
  src: undefined,
  source: undefined,
  urlPolicy: undefined,
  runtime: undefined,
  pdfiumWasmUrl: undefined,
  maxFileSize: DEFAULT_PDF_MAX_FILE_SIZE,
  password: undefined,
  onPassword: undefined,
  fileName: undefined,
  defaultZoom: 1,
  minZoom: 0.5,
  maxZoom: 2,
  pageLayout: null,
  defaultPageLayout: "single" as PdfPageLayout,
  className: "",
  showToolbar: true,
  showDownload: true,
  showRotateControls: true,
  showPrint: true,
  showStatusBar: false,
  minHeight: undefined,
  isDark: false,
  locale: "en",
  messages: undefined,
})

const emit = defineEmits<{
  "document-load-success": [numPages: number]
  "document-load-error": [error: PdfLoadError]
  "active-page-change": [pageNumber: number]
  "zoom-change": [zoom: number]
  "rotation-change": [rotation: PdfRotation]
  "page-count-change": [numPages: number]
  /** The toolbar page-layout control changed; hosts can drive the prop. */
  "update:pageLayout": [layout: PdfPageLayout]
  diagnostic: [event: PdfDiagnostic]
  selectionChange: [selection: PdfSelectionState]
  /** A supported PDF was dropped; the viewer loaded it through `load()`. */
  fileDrop: [file: File]
}>()

const m = providePdfMessages(() => props.locale, () => props.messages)

const zoomOptions = [0.5, 0.75, 1, 1.25, 1.5, 2]
const MIN_ZOOM_LIMIT = 0.1
const MAX_ZOOM_LIMIT = 8

function clampZoom(value: number): number {
  const lower = Math.max(MIN_ZOOM_LIMIT, Number.isFinite(props.minZoom) ? props.minZoom : 0.5)
  const upper = Math.min(MAX_ZOOM_LIMIT, Number.isFinite(props.maxZoom) ? props.maxZoom : 2)
  return Math.min(upper, Math.max(lower, value))
}

function isFitZoom(value: PdfZoomLevel | undefined): value is "fit-width" | "fit-page" {
  return value === "fit-width" || value === "fit-page"
}

const zoom = ref(isFitZoom(props.defaultZoom) ? 1 : clampZoom(props.defaultZoom))
const rotation = ref<PdfRotation>(0)
/** Pixel ratio the current page bitmap was rendered at; re-renders on display change. */
const renderDpr = ref(currentRenderDpr())
const activePage = ref(1)
/** Upstream `PDFViewer` starts with the thumbnail sidebar closed (`useState(false)`). */
const showThumbnails = ref(false)
const searchDraft = ref("")
const viewerRef = ref<HTMLElement | null>(null)
const frameRef = ref<HTMLElement | null>(null)
const pageImageRef = ref<HTMLElement | null>(null)
const toolbarRef = ref<InstanceType<typeof PdfViewerToolbar> | null>(null)
const searchResult = ref("")
const searchHits = ref<readonly PdfSearchHit[]>([])
const searchHitIndex = ref(-1)
const loadError = ref<PdfLoadError | null>(null)
/** A file dropped on the viewer; wins over the `source`/`src` props until they change. */
const droppedSource = ref<PdfSource | null>(null)
const dropError = ref("")
const loadErrorMessage = computed(() => loadError.value
  ? localizePdfErrorMessage(loadError.value, m.value.pdf.errors, m.value.common.formatErrors)
  : "")
const pageRenderError = ref("")
const downloadError = ref("")
const isLoading = ref(false)
const numPages = ref(0)
const verifiedBlob = ref<Blob | null>(null)
const loadedFileName = ref("")
const sourceFormat = ref<string>("pdf")
const defaultExportFormat = "pdf" as const
const isConvertedFromLegacy = ref(false)
const renderDocument = ref<PdfRenderDocument | null>(null)
const pageImageUrl = ref("")
const pageRenderState = ref<"idle" | "rendering" | "rendered" | "error">("idle")
const renderedPageNumber = ref(0)
const renderedZoom = ref(1)
const renderedRotation = ref<PdfRotation>(0)
const thumbnailPipeline = usePdfThumbnails({
  onRevoke: () => emitDiagnostic({ type: "object-url-revoked" }),
})
const thumbnailUrls = thumbnailPipeline.urls
const printPageUrls = ref<Record<number, string>>({})
const printMode = ref(false)
const selectionState = ref<PdfSelectionState>({ kind: "none" })
/** Viewport point of the last committed text selection; anchors the selection toolbar. */
const selectionAnchor = ref<{ x: number; y: number } | null>(null)
const selectionCopied = ref(false)
/**
 * Reka overlays need a real DOM. Node component tests mount the viewer with a
 * host renderer, so the floating toolbar only mounts in a browser.
 */
const overlaysAvailable = typeof window !== "undefined" && typeof document !== "undefined"
const pageTextLayer = ref<PdfPageTextLayer | null>(null)
let textLayerRequest = 0
const selectionRects = ref<readonly PdfRenderRect[]>([])

/** Drag threshold before a single-page selection starts, in CSS px. */
const PDF_VIEWER_SELECTION_DRAG_THRESHOLD_PX = 4
/** Print pages are rasterized above 1x so the print snapshot stays sharp. */
const PRINT_RENDER_SCALE = 1.5
const selectionGeometries = new Map<number, PdfPageGeometry>()
const selectionGeometryRequests = new Map<number, Promise<PdfPageGeometry>>()
const characterTextCache = new Map<number, Map<number, string>>()
let selectionRequest = 0
interface ViewerSelectionGesture {
  request: number
  pageIndex: number
  pointerId: number
  layer: HTMLElement
  down: { x: number; y: number }
  latest: { x: number; y: number }
  pointerActive: boolean
  thresholdExceeded: boolean
  geometry?: PdfPageGeometry
  anchor?: number
  focus?: number
}
let selectionGesture: ViewerSelectionGesture | null = null
let selectionClickCandidate = false

let latestRequestId = 0
let latestTaskId: string | undefined
let renderGeneration = 0
let searchGeneration = 0
let renderAbort: AbortController | undefined
let searchAbort: AbortController | undefined
let printAbort: AbortController | undefined
let printGeneration = 0
let printMediaQuery: MediaQueryList | undefined
let printPageStyle: HTMLStyleElement | undefined
let stopPrintDetection: (() => void) | undefined
let runtimeForDocument: PdfRenderRuntime | undefined
let ownedRuntime: PdfRenderRuntime | undefined
let ownedRuntimeWasmUrl: string | undefined
let unmounted = false
let stopDprWatch: (() => void) | undefined

const pdfRuntimeId = `pdf-controller-${
  typeof crypto !== "undefined" && typeof crypto.randomUUID === "function"
    ? crypto.randomUUID()
    : `${Date.now()}-${Math.random().toString(36).slice(2)}`
}`
const pdfTaskSequence = createOfficeTaskSequence(pdfRuntimeId)
const pdfLoadCoordinator = createLatestTaskCoordinator(pdfTaskSequence)

const effectiveSource = computed<PdfSource | undefined>(() => {
  if (droppedSource.value) return droppedSource.value
  if (props.source) return props.source
  if (props.src) return { kind: "url", url: props.src }
  return undefined
})

// ── Drag-and-drop file import ──────────────────────────────────────
// A dropped PDF becomes the effective source, so it loads through the same
// `load()` pipeline as the `source`/`src` props and the file picker.
const fileDrop = useFileDrop({
  accept: { extensions: PDF_FILE_EXTENSIONS, mimeTypes: PDF_FILE_MIME_TYPES },
  onFile: (file) => {
    dropError.value = ""
    emit("fileDrop", file)
    droppedSource.value = { kind: "blob", blob: file, fileName: file.name }
  },
  onReject: () => {
    dropError.value = m.value.pdf.viewer.unsupportedDrop
  },
})
const { isDragOver, onDragEnter, onDragOver, onDragLeave, onDrop } = fileDrop

const viewerState = computed(() => {
  if (!effectiveSource.value) return "idle"
  if (isLoading.value || pageRenderState.value === "rendering") return "loading"
  if (loadError.value || pageRenderState.value === "error") return "error"
  return renderDocument.value && pageImageUrl.value ? "ready" : "idle"
})
const controlsDisabled = computed(() => !renderDocument.value || !!loadError.value)
/** Encrypted documents get their own unlock state instead of a generic error. */
const encryptedError = computed(() => loadError.value?.code === "ENCRYPTED")
const errorTitle = computed(() =>
  encryptedError.value ? m.value.pdf.errors.encrypted : m.value.common.chrome.errorTitle
)
const errorDetail = computed(() =>
  encryptedError.value
    ? m.value.pdf.viewer.passwordRequired
    : loadError.value
      ? `${loadError.value.code}: ${loadErrorMessage.value}`
      : ""
)
const statusBarStatus = computed(() => {
  if (viewerState.value === "loading") return m.value.pdf.viewer.opening
  if (viewerState.value === "error") return loadErrorMessage.value
  return ""
})
/** Thumbnails are still rasterizing; show the shared sidebar skeleton above them. */
const thumbnailsLoading = computed(() =>
  !!renderDocument.value && Object.keys(thumbnailUrls.value).length === 0
)
const pdfPageLabels = ref<readonly string[]>([])
const renderedPage = computed(() => renderDocument.value?.pages[renderedPageNumber.value - 1])
const renderedDisplayZoom = ref(1)

const pageImageStyle = computed(() => {
  const document = renderDocument.value
  const page = document?.pages[renderedPageNumber.value - 1]
  if (!page) return undefined
  const quarterTurns = ((page.rotation + renderedRotation.value) / 90) % 4
  const width = (quarterTurns % 2 ? page.height : page.width) * renderedDisplayZoom.value
  return { width: `${Math.max(1, Math.round(width))}px` }
})
const printPageEntries = computed(() =>
  Object.entries(printPageUrls.value)
    .map(([page, url]) => ({ page: Number(page), url }))
    .filter((entry) => Number.isFinite(entry.page) && Boolean(entry.url))
    .sort((left, right) => left.page - right.page)
)

// ── Page layout (single / continuous / spread) ─────────────────────
// The active page owns the one interactive stage (bitmap, text layer, search
// hits, selection). The other pages are sized placeholders inside the same
// scroll content, and in a spread the facing page is rasterized next to it.
const PDF_VIEWER_ROW_GAP_PX = 16
const PDF_VIEWER_COLUMN_GAP_PX = 16
/** Placeholder window painted before the viewer has measured its scroll frame. */
const PDF_PLACEHOLDER_FALLBACK_VIEWPORT_PX = 1200
const internalPageLayout = ref<PdfPageLayout>(normalizePdfPageLayout(props.defaultPageLayout))
const pageLayoutMode = computed<PdfPageLayout>(() =>
  props.pageLayout == null
    ? internalPageLayout.value
    : normalizePdfPageLayout(props.pageLayout)
)
const viewerScrollTop = ref(0)
const viewerViewportHeight = ref(0)
const viewerViewportWidth = ref(0)
const spreadZoomOverride = ref(false)

/** Natural display dimensions of a page at scale 1 with current user rotation. */
function viewerPageBaseSize(pageIndex: number): { width: number; height: number } {
  const page = renderDocument.value?.pages[pageIndex]
  if (!page) return { width: 1, height: 1 }
  const quarterTurns = ((page.rotation + rotation.value) / 90) % 4
  return {
    width: quarterTurns % 2 ? page.height : page.width,
    height: quarterTurns % 2 ? page.width : page.height,
  }
}

/** Side-by-side scale that fits both facing spread pages inside the viewport width. */
const spreadAutoFitScale = computed<number | null>(() => {
  if (pageLayoutMode.value !== "spread" || printMode.value) return null
  const doc = renderDocument.value
  if (!doc || doc.pageCount <= 0) return null
  const width = viewerViewportWidth.value
  if (!(width > 0)) return null
  const pair = pdfSpreadPagePair(doc.pageCount, activePage.value - 1)
  if (pair.length === 0) return null
  const pairWidth = pair.reduce((sum, idx) => sum + viewerPageBaseSize(idx).width, 0)
    + PDF_VIEWER_COLUMN_GAP_PX * Math.max(0, pair.length - 1)
  const availableWidth = Math.max(1, width - 52)
  if (!(pairWidth > 0)) return null
  return Math.max(MIN_ZOOM_LIMIT, Math.min(MAX_ZOOM_LIMIT, availableWidth / pairWidth))
})

/** Effective render/layout scale: fits spread pairs side-by-side unless user zoomed manually. */
const effectiveZoom = computed<number>(() => {
  if (pageLayoutMode.value === "spread" && !printMode.value && !spreadZoomOverride.value) {
    const fit = spreadAutoFitScale.value
    if (fit !== null) return Math.min(zoom.value, fit)
  }
  return zoom.value
})

/** On-screen size of a page at the current effective zoom and user rotation. */
function viewerPageSize(pageIndex: number): { width: number; height: number } {
  const base = viewerPageBaseSize(pageIndex)
  const round = pageLayoutMode.value === "spread" ? Math.floor : Math.round
  return {
    width: Math.max(1, round(base.width * effectiveZoom.value)),
    height: Math.max(1, round(base.height * effectiveZoom.value)),
  }
}

const viewerLayoutMetrics = computed(() =>
  resolvePdfPageLayoutMetrics({
    pageCount: renderDocument.value?.pageCount ?? 0,
    layout: pageLayoutMode.value,
    pageSize: viewerPageSize,
    rowGap: PDF_VIEWER_ROW_GAP_PX,
    columnGap: PDF_VIEWER_COLUMN_GAP_PX,
    paddingTop: 0,
    print: printMode.value,
  })
)

/** True when pages are laid out in a scrollable stack instead of one stage. */
const isStackedLayout = computed(() =>
  pageLayoutMode.value !== "single" && Boolean(renderDocument.value) && !printMode.value
)

/** Scroll content: every page is a row (or a facing pair) inside this box. */
const pageStackStyle = computed<Record<string, string> | undefined>(() => {
  if (!isStackedLayout.value) return undefined
  const metrics = viewerLayoutMetrics.value
  const stackWidth = `${Math.max(0, metrics.maxRowWidthPx)}px`
  return {
    height: `${Math.max(0, metrics.totalHeightPx)}px`,
    minWidth: stackWidth,
    width: stackWidth,
    position: "relative",
  }
})

function pageLayoutLeft(pageIndex: number): number {
  const metrics = viewerLayoutMetrics.value
  const rowIndex = metrics.pageGridRows[pageIndex] ?? 0
  const row = metrics.rows[rowIndex - 1]
  const offset = metrics.pageLefts[pageIndex] ?? 0
  if (!row) return offset
  return (metrics.maxRowWidthPx - row.widthPx) / 2 + offset
}

/** Placement of a page box inside the scroll content. */
function pageBoxStyle(pageNumber: number): Record<string, string> | undefined {
  if (!isStackedLayout.value) return undefined
  const pageIndex = pageNumber - 1
  const metrics = viewerLayoutMetrics.value
  return {
    position: "absolute",
    top: `${metrics.pageOffsets[pageIndex] ?? 0}px`,
    left: `${pageLayoutLeft(pageIndex)}px`,
    width: `${metrics.pageWidths[pageIndex] ?? 1}px`,
    height: `${metrics.pageHeights[pageIndex] ?? 1}px`,
  }
}

/** Bitmap width for a page rendered at `scale` (mirrors `pageImageStyle`). */
function pageBitmapStyle(pageNumber: number, scale: number): Record<string, string> | undefined {
  const page = renderDocument.value?.pages[pageNumber - 1]
  if (!page) return undefined
  const quarterTurns = ((page.rotation + rotation.value) / 90) % 4
  const width = (quarterTurns % 2 ? page.height : page.width) * scale
  return { width: `${Math.max(1, Math.round(width))}px` }
}

/** A stale bitmap must never paint inside the new page's box. */
const activeBitmapVisible = computed(() =>
  renderedPageNumber.value === activePage.value
)
/** Hides (but keeps mounted) the previous bitmap while another page rasterizes. */
const pageRenderStyle = computed<Record<string, string> | undefined>(() =>
  activeBitmapVisible.value ? undefined : { display: "none" }
)

/** Page rendered next to the active page while a spread is shown. */
const facingPageNumber = computed(() => {
  if (pageLayoutMode.value !== "spread" || printMode.value) return 0
  const count = renderDocument.value?.pageCount ?? 0
  if (count <= 0) return 0
  const pair = pdfSpreadPagePair(count, activePage.value - 1)
  const facingIndex = pair.find((index) => index + 1 !== activePage.value)
  return facingIndex === undefined ? 0 : facingIndex + 1
})
const facingPageUrl = ref("")
const facingPageState = ref<"idle" | "rendering" | "rendered" | "error">("idle")
let facingRenderAbort: AbortController | undefined
let facingRenderGeneration = 0

function replaceFacingImage(nextUrl = ""): void {
  const previous = facingPageUrl.value
  facingPageUrl.value = nextUrl
  if (previous && previous !== nextUrl) revokeObjectUrl(previous)
}

async function renderFacingPage(): Promise<void> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  const pageNumber = facingPageNumber.value
  const generation = ++facingRenderGeneration
  facingRenderAbort?.abort()
  facingRenderAbort = undefined
  if (!document || !runtime || !pageNumber) {
    replaceFacingImage()
    facingPageState.value = "idle"
    return
  }
  const controller = new AbortController()
  facingRenderAbort = controller
  facingPageState.value = "rendering"
  let candidate = ""
  try {
    const blob = await runtime.renderPage(document, pageNumber - 1, {
      scale: effectiveZoom.value,
      rotation: rotation.value,
      dpr: renderDpr.value,
      signal: controller.signal,
    })
    if (controller.signal.aborted || generation !== facingRenderGeneration) return
    candidate = URL.createObjectURL(blob)
    await confirmImageDecodes(candidate)
    if (controller.signal.aborted || generation !== facingRenderGeneration) return
    replaceFacingImage(candidate)
    candidate = ""
    facingPageState.value = "rendered"
  } catch (error) {
    if (controller.signal.aborted || generation !== facingRenderGeneration || isAbortError(error)) return
    facingPageState.value = "error"
    replaceFacingImage()
  } finally {
    if (candidate) revokeObjectUrl(candidate)
    if (facingRenderAbort === controller) facingRenderAbort = undefined
  }
}

// ── Scroll-driven active page (continuous / spread) ────────────────
let frameScrollFrame: number | undefined

function onFrameScroll(): void {
  if (!isStackedLayout.value) return
  if (frameScrollFrame !== undefined) return
  const flush = () => {
    frameScrollFrame = undefined
    const frame = frameRef.value
    if (!frame) return
    const top = typeof frame.scrollTop === "number" ? frame.scrollTop : 0
    const height = typeof frame.clientHeight === "number" ? frame.clientHeight : 0
    const width = typeof frame.clientWidth === "number" ? frame.clientWidth : 0
    viewerScrollTop.value = top
    viewerViewportHeight.value = height
    if (width > 0) viewerViewportWidth.value = width
    const pageIndex = pdfPageIndexAtOffset(viewerLayoutMetrics.value.rows, top, height)
    const page = pageIndex + 1
    if (page >= 1 && page <= numPages.value && page !== activePage.value) {
      setActivePage(page, { reveal: false })
    }
  }
  if (typeof requestAnimationFrame === "function") {
    frameScrollFrame = requestAnimationFrame(flush)
    return
  }
  flush()
}

/**
 * Switch layout mode and stay on the page the reader is looking at.
 * The scroll offset has to follow: a spread row starts at its left page, so
 * keeping the raw offset would slide the reader onto the previous spread.
 */
function setPageLayout(mode: PdfPageLayout): void {
  const next = normalizePdfPageLayout(mode)
  if (next === pageLayoutMode.value) return
  if (props.pageLayout == null) internalPageLayout.value = next
  emit("update:pageLayout", next)
  void nextTick(() => scrollFrameToActivePage())
}

function scrollFrameToActivePage(): void {
  const frame = frameRef.value
  if (!frame || !isStackedLayout.value) return
  const metrics = viewerLayoutMetrics.value
  const rowIndex = metrics.pageGridRows[activePage.value - 1] ?? 1
  const row = metrics.rows[rowIndex - 1]
  if (!row) return
  if (typeof frame.scrollTo === "function") frame.scrollTo({ top: row.topPx, behavior: "auto" })
  else frame.scrollTop = row.topPx
}

function measureFrameViewport(): void {
  const frame = frameRef.value
  if (!frame) return
  if (typeof frame.clientWidth === "number" && frame.clientWidth > 0) {
    viewerViewportWidth.value = frame.clientWidth
  }
  if (typeof frame.clientHeight === "number" && frame.clientHeight > 0) {
    viewerViewportHeight.value = frame.clientHeight
  }
}

// Switching modes keeps the active page: the scroll offset follows the row
// that page now lives in (and returns to the top in single-page mode).
watch(pageLayoutMode, (next) => {
  if (next === "spread") {
    spreadZoomOverride.value = false
    measureFrameViewport()
  }
  void nextTick(() => {
    measureFrameViewport()
    scrollFrameToActivePage()
  })
})

/** Page boxes painted around the visible window (they are decoration only). */
const placeholderPages = computed(() => {
  if (!isStackedLayout.value || pageLayoutMode.value === "spread") return []
  const metrics = viewerLayoutMetrics.value
  // Before the frame has been measured (first paint, SSR, headless host) a
  // bounded fallback window is painted instead of every page.
  const viewport = viewerViewportHeight.value > 0
    ? viewerViewportHeight.value
    : PDF_PLACEHOLDER_FALLBACK_VIEWPORT_PX
  const from = viewerScrollTop.value - viewport
  const to = viewerScrollTop.value + viewport * 2
  const rows = metrics.rows.filter((row) => row.topPx + row.heightPx >= from && row.topPx <= to)
  const pages: number[] = []
  for (const row of rows) {
    for (const pageIndex of row.pageIndexes) {
      const page = pageIndex + 1
      if (page !== activePage.value) pages.push(page)
    }
  }
  return pages
})
const viewerMinHeightStyle = computed(() => {
  const value = props.minHeight
  const outline = isDragOver.value ? FILE_DROP_OUTLINE : undefined
  if (value === undefined) return outline ? { outline } : undefined
  const style: Record<string, string> = { minHeight: typeof value === "number" ? `${value}px` : value }
  if (outline) style.outline = outline
  return style
})

function cn(...classes: (string | undefined | null | false)[]): string {
  return classes.filter(Boolean).join(" ")
}

function isAbortError(error: unknown): boolean {
  return error instanceof Error && (error.name === "AbortError" || /aborted|cancelled/i.test(error.message))
}

// ── Single-page text selection ───────────────────────────────────────

function selectionRectStyle(rect: PdfRenderRect): Record<string, string> {
  const page = renderedPage.value
  const displayed = page
    ? pdfCanonicalRectToDisplay(page, rect, renderedRotation.value, renderedDisplayZoom.value)
    : rect
  return {
    left: `${displayed.x}px`,
    top: `${displayed.y}px`,
    width: `${displayed.width}px`,
    height: `${displayed.height}px`,
  }
}

// ── Accessible text layer ────────────────────────────────────────────

async function loadPageTextLayer(pageNumber: number): Promise<void> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  const request = ++textLayerRequest
  if (!document || !runtime || typeof runtime.getPageTextLayer !== "function") {
    pageTextLayer.value = null
    return
  }
  try {
    const layer = await runtime.getPageTextLayer(document, pageNumber - 1)
    if (request !== textLayerRequest || renderDocument.value !== document || runtimeForDocument !== runtime) return
    // Image-only pages have no glyphs. An empty text layer would still mount a
    // selectable overlay, so treat "no glyphs" as "no selectable text".
    pageTextLayer.value = layer.glyphs.length > 0 ? layer : null
  } catch {
    if (request === textLayerRequest) pageTextLayer.value = null
  }
}

const textLayerTransform = computed(() => {
  const page = renderedPage.value
  if (!page) return ""
  return pdfCanonicalToDisplayTransform(page, renderedRotation.value, renderedDisplayZoom.value)
})

const textLayerStyle = computed<Record<string, string> | undefined>(() => {
  const layer = pageTextLayer.value
  if (!layer) return undefined
  return {
    width: `${layer.width}px`,
    height: `${layer.height}px`,
    transform: textLayerTransform.value,
  }
})

function textGlyphStyle(glyph: PdfPageTextLayerGlyph): Record<string, string> {
  return {
    left: `${glyph.rect.x}px`,
    top: `${glyph.rect.y}px`,
    width: `${glyph.rect.width}px`,
    height: `${glyph.rect.height}px`,
    fontSize: `${glyph.rect.height}px`,
  }
}

function emitSelection(next: PdfSelectionState): void {
  selectionState.value = next
  emit("selectionChange", next)
}

function clearSelection(): void {
  selectionRequest += 1
  selectionClickCandidate = false
  selectionGesture = null
  selectionRects.value = []
  selectionAnchor.value = null
  selectionCopied.value = false
  if (selectionState.value.kind === "none") return
  emitSelection({ kind: "none" })
}

const selectionAnchorStyle = computed<Record<string, string> | undefined>(() =>
  selectionAnchor.value
    ? {
        left: `${selectionAnchor.value.x}px`,
        top: `${selectionAnchor.value.y}px`,
      }
    : undefined
)

/** Close the floating selection toolbar when the reader dismisses it. */
function onSelectionPopoverOpen(open: boolean): void {
  if (!open) clearSelection()
}

async function copySelection(): Promise<void> {
  if (selectionState.value.kind !== "text") return
  const text = selectionState.value.text
  const clipboard = typeof navigator !== "undefined" ? navigator.clipboard : undefined
  if (!clipboard?.writeText) {
    selectionCopied.value = false
    return
  }
  try {
    await clipboard.writeText(text)
    selectionCopied.value = true
  } catch {
    selectionCopied.value = false
  }
}

function selectionPageIndex(): number {
  return Math.max(0, renderedPageNumber.value - 1)
}

function pageGeometry(pageIndex: number): Promise<PdfPageGeometry> {
  const cached = selectionGeometries.get(pageIndex)
  if (cached) return Promise.resolve(cached)
  const pending = selectionGeometryRequests.get(pageIndex)
  if (pending) return pending
  const document = renderDocument.value
  const runtime = runtimeForDocument
  if (!document || !runtime) return Promise.reject(new Error("PDF document is not ready."))
  let request: Promise<PdfPageGeometry>
  request = runtime.getPageTextGeometry(document, pageIndex)
    .then((geometry) => {
      if (renderDocument.value === document && runtimeForDocument === runtime) {
        selectionGeometries.set(pageIndex, geometry)
      }
      return geometry
    })
    .finally(() => {
      if (selectionGeometryRequests.get(pageIndex) === request) selectionGeometryRequests.delete(pageIndex)
    })
  selectionGeometryRequests.set(pageIndex, request)
  return request
}

function selectionPoint(event: { clientX: number; clientY: number }, layer: HTMLElement): Position | null {
  const page = renderedPage.value
  if (!page) return null
  const bounds = layer.getBoundingClientRect()
  return pdfDisplayPointToCanonical(
    page,
    { x: event.clientX - bounds.left, y: event.clientY - bounds.top },
    renderedRotation.value,
    renderedDisplayZoom.value,
  )
}

function resolveSelectionChar(geometry: PdfPageGeometry, point: Position, previous = -1): number {
  const direct = glyphAt(geometry, point)
  return direct >= 0 ? direct : nearestGlyphWithinContainingRun(geometry, point, previous)
}

function updateSelectionRects(geometry: PdfPageGeometry, anchor: number, focus: number): void {
  selectionRects.value = rectsWithinSlice(geometry, Math.min(anchor, focus), Math.max(anchor, focus))
    .map((rect) => ({
      x: rect.origin.x,
      y: rect.origin.y,
      width: rect.size.width,
      height: rect.size.height,
    }))
}

function beginViewerSelection(gesture: ViewerSelectionGesture): void {
  if (gesture.thresholdExceeded) return
  gesture.thresholdExceeded = true
  selectionRects.value = []
  if (selectionState.value.kind !== "none") emitSelection({ kind: "none" })
}

function updateViewerGesture(gesture: ViewerSelectionGesture, point: { x: number; y: number }): void {
  gesture.latest = point
  if (gesture.thresholdExceeded) return
  if (Math.hypot(point.x - gesture.down.x, point.y - gesture.down.y) < PDF_VIEWER_SELECTION_DRAG_THRESHOLD_PX) return
  beginViewerSelection(gesture)
}

function flushViewerSelection(gesture: ViewerSelectionGesture): void {
  if (selectionGesture !== gesture || !gesture.thresholdExceeded || !gesture.geometry) return
  if (gesture.anchor === undefined) {
    const downPoint = selectionPoint({ clientX: gesture.down.x, clientY: gesture.down.y }, gesture.layer)
    gesture.anchor = downPoint ? resolveSelectionChar(gesture.geometry, downPoint) : -1
  }
  if (gesture.anchor < 0) return
  const latestPoint = selectionPoint({ clientX: gesture.latest.x, clientY: gesture.latest.y }, gesture.layer)
  if (!latestPoint) return
  const resolved = resolveSelectionChar(gesture.geometry, latestPoint, gesture.focus ?? gesture.anchor)
  const focus = resolved >= 0 ? resolved : (gesture.focus ?? gesture.anchor)
  if (focus === gesture.focus && selectionRects.value.length > 0) return
  gesture.focus = focus
  updateSelectionRects(gesture.geometry, gesture.anchor, focus)
}

async function commitViewerSelection(gesture: ViewerSelectionGesture): Promise<void> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  if (!document || !runtime) return
  const from = Math.min(gesture.anchor ?? -1, gesture.focus ?? -1)
  const to = Math.max(gesture.anchor ?? -1, gesture.focus ?? -1)
  const request = gesture.request
  if (from < 0 || to < from) {
    clearSelection()
    return
  }
  const range = { pageIndex: gesture.pageIndex, charIndex: from, charCount: to - from + 1 }
  try {
    const [text] = await runtime.getTextSlices(document, [range])
    if (request !== selectionRequest || renderDocument.value !== document || runtimeForDocument !== runtime) return
    if (!text || hasUnmappedPdfText(text)) {
      emitSelection({ kind: "unavailable", pageIndex: gesture.pageIndex, reason: text ? "unicode-map" : "empty" })
      selectionRects.value = []
      return
    }
    emitSelection({ kind: "text", range, text, rects: [...selectionRects.value] })
    selectionCopied.value = false
    selectionAnchor.value = { x: gesture.latest.x, y: gesture.latest.y }
  } catch {
    if (request === selectionRequest) emitSelection({ kind: "unavailable", pageIndex: gesture.pageIndex, reason: "empty" })
  }
}

function onSelectionPointerDown(event: PointerEvent): void {
  if (!event.isPrimary || event.button !== 0) return
  const layer = event.currentTarget as HTMLElement
  viewerRef.value?.focus()
  selectionGesture = null
  selectionClickCandidate = false
  const pageIndex = selectionPageIndex()
  const request = ++selectionRequest
  const gesture: ViewerSelectionGesture = {
    request,
    pageIndex,
    pointerId: event.pointerId,
    layer,
    down: { x: event.clientX, y: event.clientY },
    latest: { x: event.clientX, y: event.clientY },
    pointerActive: true,
    thresholdExceeded: false,
  }
  selectionGesture = gesture
  layer.setPointerCapture?.(event.pointerId)
  const cached = selectionGeometries.get(pageIndex)
  if (cached) {
    gesture.geometry = cached
    return
  }
  void pageGeometry(pageIndex)
    .then((geometry) => {
      if (selectionGesture !== gesture || request !== selectionRequest) return
      gesture.geometry = geometry
      if (!gesture.thresholdExceeded) return
      flushViewerSelection(gesture)
      if (!gesture.pointerActive) void commitViewerSelection(gesture)
    })
    .catch(() => {
      if (selectionGesture !== gesture || request !== selectionRequest) return
      if (layer.hasPointerCapture?.(event.pointerId)) layer.releasePointerCapture?.(event.pointerId)
      clearSelection()
    })
}

function onSelectionPointerMove(event: PointerEvent): void {
  const gesture = selectionGesture
  if (!gesture || gesture.pointerId !== event.pointerId) return
  updateViewerGesture(gesture, { x: event.clientX, y: event.clientY })
  if (gesture.thresholdExceeded && gesture.geometry) flushViewerSelection(gesture)
}

function onSelectionPointerUp(event: PointerEvent): void {
  const gesture = selectionGesture
  if (!gesture || gesture.pointerId !== event.pointerId) return
  updateViewerGesture(gesture, { x: event.clientX, y: event.clientY })
  gesture.pointerActive = false
  const layer = event.currentTarget as HTMLElement
  if (layer.hasPointerCapture?.(event.pointerId)) layer.releasePointerCapture?.(event.pointerId)
  if (!gesture.thresholdExceeded) {
    selectionGesture = null
    clearSelection()
    selectionClickCandidate = true
    return
  }
  selectionClickCandidate = false
  if (gesture.geometry) void commitViewerSelection(gesture)
}

function onSelectionPointerCancel(event: PointerEvent): void {
  if (selectionGesture?.pointerId !== event.pointerId) return
  clearSelection()
}

async function characterTextsForRange(pageIndex: number, from: number, to: number, request: number): Promise<readonly string[] | null> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  if (!document || !runtime) return null
  let cache = characterTextCache.get(pageIndex)
  if (!cache) {
    cache = new Map<number, string>()
    characterTextCache.set(pageIndex, cache)
  }
  const missing = []
  for (let charIndex = from; charIndex <= to; charIndex++) {
    if (!cache.has(charIndex)) missing.push({ pageIndex, charIndex, charCount: 1 })
  }
  if (missing.length > 0) {
    const texts = await runtime.getTextSlices(document, missing)
    if (request !== selectionRequest || renderDocument.value !== document || runtimeForDocument !== runtime) return null
    for (let index = 0; index < missing.length; index++) cache.set(missing[index].charIndex, texts[index] ?? "")
  }
  return Array.from({ length: to - from + 1 }, (_, index) => cache!.get(from + index) ?? "")
}

async function onSelectionClick(event: MouseEvent): Promise<void> {
  const isNativeDoubleClick = selectionClickCandidate && event.button === 0 && event.detail === 2
  selectionClickCandidate = false
  if (!isNativeDoubleClick) return
  event.preventDefault()
  const pageIndex = selectionPageIndex()
  const layer = event.currentTarget as HTMLElement
  const request = ++selectionRequest
  selectionRects.value = []
  if (selectionState.value.kind !== "none") emitSelection({ kind: "none" })
  try {
    const geometry = await pageGeometry(pageIndex)
    if (request !== selectionRequest) return
    const point = selectionPoint(event, layer)
    const charIndex = point ? resolveSelectionChar(geometry, point) : -1
    if (charIndex < 0) return
    const candidate = expandToWordBoundary(geometry, charIndex)
    if (!candidate) return
    const texts = await characterTextsForRange(pageIndex, candidate.from, candidate.to, request)
    const Segmenter = (Intl as typeof Intl & {
      Segmenter?: new (
        locales?: string | readonly string[],
        options?: { granularity: "word" },
      ) => { segment(input: string): Iterable<{ index: number; segment: string; isWordLike?: boolean }> }
    }).Segmenter
    if (!texts || request !== selectionRequest || !Segmenter) return
    const range = wordRangeFromCharacterTexts(candidate.from, charIndex, texts, new Segmenter(undefined, { granularity: "word" }))
    if (!range) return
    updateSelectionRects(geometry, range.from, range.to)
    selectionGesture = {
      request,
      pageIndex,
      pointerId: -1,
      layer,
      down: { x: event.clientX, y: event.clientY },
      latest: { x: event.clientX, y: event.clientY },
      pointerActive: false,
      thresholdExceeded: true,
      geometry,
      anchor: range.from,
      focus: range.to,
    }
    await commitViewerSelection(selectionGesture)
  } catch {
    // A failed word lookup must not revive a stale or partial selection.
  }
}

function onViewerCopy(event: ClipboardEvent): void {
  if (selectionState.value.kind !== "text" || !event.clipboardData) return
  event.preventDefault?.()
  event.clipboardData.setData("text/plain", selectionState.value.text)
}

function getDownloadFileName(): string {
  if (props.fileName?.trim()) return props.fileName.toLowerCase().endsWith(".pdf") ? props.fileName : `${props.fileName}.pdf`
  if (loadedFileName.value) return loadedFileName.value
  if (effectiveSource.value?.kind === "blob") {
    const file = effectiveSource.value.blob as File
    if (typeof file.name === "string" && file.name.trim()) {
      return file.name.toLowerCase().endsWith(".pdf") ? file.name : `${file.name}.pdf`
    }
  }
  const raw =
    (effectiveSource.value?.kind === "url" ? effectiveSource.value.url.split(/[?#]/)[0]?.split("/").pop() : undefined) ||
    "document.pdf"
  return raw.toLowerCase().endsWith(".pdf") ? raw : `${raw}.pdf`
}

function emitDiagnostic(event: Omit<PdfDiagnostic, "requestId" | "taskId">): void {
  emit("diagnostic", {
    ...event,
    requestId: latestRequestId,
    taskId: latestTaskId,
    runtimeId: runtimeForDocument?.runtimeId,
  })
}

function revokeObjectUrl(url: string): void {
  if (!url) return
  try {
    URL.revokeObjectURL(url)
    emitDiagnostic({ type: "object-url-revoked" })
  } catch {
    // The URL is already unusable; local state is still cleared below.
  }
}

function replacePageImage(nextUrl = ""): void {
  const previous = pageImageUrl.value
  pageImageUrl.value = nextUrl
  if (previous && previous !== nextUrl) revokeObjectUrl(previous)
}

function clearThumbnails(): void {
  thumbnailPipeline.clear()
}

function clearPrintPages(): void {
  printGeneration++
  printAbort?.abort()
  printAbort = undefined
  for (const url of Object.values(printPageUrls.value)) revokeObjectUrl(url)
  printPageUrls.value = {}
}

// Print must include every page, so print mode replaces the lazy single-page
// raster with a complete page cache before the print snapshot is taken.
async function renderPrintPages(requestId: number): Promise<void> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  if (!document || !runtime || !printMode.value) return
  const generation = ++printGeneration
  printAbort?.abort()
  const controller = new AbortController()
  printAbort = controller
  for (let pageIndex = 0; pageIndex < document.pageCount; pageIndex++) {
    if (
      controller.signal.aborted ||
      generation !== printGeneration ||
      requestId !== latestRequestId ||
      document.id !== renderDocument.value?.id
    ) return
    if (printPageUrls.value[pageIndex + 1]) continue
    let url = ""
    try {
      const blob = await runtime.renderPage(document, pageIndex, {
        scale: PRINT_RENDER_SCALE,
        rotation: rotation.value,
        dpr: 1,
        signal: controller.signal,
      })
      if (
        controller.signal.aborted ||
        generation !== printGeneration ||
        requestId !== latestRequestId ||
        document.id !== renderDocument.value?.id
      ) return
      url = URL.createObjectURL(blob)
      printPageUrls.value = { ...printPageUrls.value, [pageIndex + 1]: url }
      url = ""
    } catch (error) {
      if (controller.signal.aborted || generation !== printGeneration || isAbortError(error)) return
      // A failed page must not abort the rest of the print set.
    } finally {
      if (url) revokeObjectUrl(url)
    }
  }
  if (printAbort === controller) printAbort = undefined
}

function setPrintMode(enabled: boolean): void {
  if (printMode.value === enabled) {
    if (enabled) void renderPrintPages(latestRequestId)
    return
  }
  printMode.value = enabled
  if (enabled) void renderPrintPages(latestRequestId)
  else clearPrintPages()
}

function syncPrintPageSize(): void {
  if (typeof document === "undefined" || typeof document.createElement !== "function") return
  const page = renderDocument.value?.pages[0]
  if (!page || page.width <= 0 || page.height <= 0) {
    printPageStyle?.remove?.()
    printPageStyle = undefined
    return
  }
  const quarterTurns = ((page.rotation + rotation.value) / 90) % 4
  const width = quarterTurns % 2 ? page.height : page.width
  const height = quarterTurns % 2 ? page.width : page.height
  if (!printPageStyle) {
    printPageStyle = document.createElement("style")
    if (printPageStyle.dataset) printPageStyle.dataset.officePrintPage = "pdf"
    document.head?.append(printPageStyle)
  }
  printPageStyle.textContent = `@page { size: ${Math.round(width)}px ${Math.round(height)}px; margin: 0; }`
}

function onPrintMediaChange(event: MediaQueryListEvent): void {
  setPrintMode(event.matches)
}

function onBeforePrint(): void {
  setPrintMode(true)
}

function onAfterPrint(): void {
  setPrintMode(false)
}

function setupPrintDetection(): void {
  if (typeof window === "undefined") return
  printMediaQuery = typeof window.matchMedia === "function" ? window.matchMedia("print") : undefined
  if (printMediaQuery) {
    if (typeof printMediaQuery.addEventListener === "function") {
      printMediaQuery.addEventListener("change", onPrintMediaChange)
    } else {
      printMediaQuery.addListener?.(onPrintMediaChange)
    }
    if (printMediaQuery.matches) setPrintMode(true)
  }
  if (typeof window.addEventListener === "function") {
    window.addEventListener("beforeprint", onBeforePrint)
    window.addEventListener("afterprint", onAfterPrint)
  }
  stopPrintDetection = () => {
    if (printMediaQuery) {
      if (typeof printMediaQuery.removeEventListener === "function") {
        printMediaQuery.removeEventListener("change", onPrintMediaChange)
      } else {
        printMediaQuery.removeListener?.(onPrintMediaChange)
      }
    }
    printMediaQuery = undefined
    if (typeof window.removeEventListener === "function") {
      window.removeEventListener("beforeprint", onBeforePrint)
      window.removeEventListener("afterprint", onAfterPrint)
    }
    printPageStyle?.remove?.()
    printPageStyle = undefined
    clearPrintPages()
  }
}

async function printAllPages(): Promise<void> {
  if (!renderDocument.value) return
  printMode.value = true
  await renderPrintPages(latestRequestId)
  if (typeof window !== "undefined" && typeof window.print === "function") window.print()
}

function cancelRenderWork(): void {
  renderGeneration++
  renderAbort?.abort()
  renderAbort = undefined
  facingRenderGeneration++
  facingRenderAbort?.abort()
  facingRenderAbort = undefined
  searchGeneration++
  searchAbort?.abort()
  searchAbort = undefined
}

function resetSearch(): void {
  searchResult.value = ""
  searchHits.value = []
  searchHitIndex.value = -1
}

function clearSearchAndRestoreFocus(): void {
  toolbarRef.value?.closeSearch()
  searchDraft.value = ""
  searchGeneration++
  searchAbort?.abort()
  searchAbort = undefined
  resetSearch()
  viewerRef.value?.focus({ preventScroll: true })
}

function clearSearchResults(): void {
  searchDraft.value = ""
  searchGeneration++
  searchAbort?.abort()
  searchAbort = undefined
  resetSearch()
  void nextTick(() => toolbarRef.value?.focusSearch())
}

function onViewerKeydown(event: KeyboardEvent): void {
  // The print shortcut is PDF-specific, but it still follows the shared
  // scope rules: never fire from a focused input/textarea/select or when a
  // child already handled the key.
  if (event.defaultPrevented || isEditableViewerTarget(event.target)) return
  if ((event.ctrlKey || event.metaKey) && event.key.toLocaleLowerCase() === "p") {
    event.preventDefault()
    void printAllPages()
    return
  }
  viewerKeys.onKeydown(event)
}

/**
 * PDF keyboard map (shared with DOCX and PPTX through `useViewerKeys`):
 * PageDown/PageUp move one page, Home/End jump to the first/last page,
 * Ctrl/Cmd +/−/0 zoom, Ctrl/Cmd+F focuses search and Escape clears the
 * search before falling back to the current selection.
 */
const viewerKeys = useViewerKeys({
  pageNavigation: true,
  zoom: true,
  search: () => props.showToolbar,
  escape: true,
  onCommand: onViewerKeyCommand,
})

function onViewerKeyCommand(command: ViewerKeyCommand): boolean {
  switch (command) {
    case "page-next":
      return goToPage(activePage.value + 1)
    case "page-previous":
      return goToPage(activePage.value - 1)
    case "page-first":
      return goToPage(1)
    case "page-last":
      return goToPage(numPages.value)
    case "zoom-in":
      return stepZoom(1)
    case "zoom-out":
      return stepZoom(-1)
    case "zoom-reset":
      if (zoom.value === 1) return false
      applyZoom(1)
      return true
    case "search":
      if (!props.showToolbar) return false
      toolbarRef.value?.openSearch()
      return true
    case "escape":
      if (searchDraft.value || searchHits.value.length) {
        clearSearchAndRestoreFocus()
        return true
      }
      if (selectionState.value.kind !== "none") {
        clearSelection()
        return true
      }
      return false
    default:
      return false
  }
}

function goToPage(page: number): boolean {
  if (!renderDocument.value || numPages.value < 1) return false
  const target = Math.min(numPages.value, Math.max(1, page))
  if (target === activePage.value) return false
  setActivePage(target)
  return true
}

function stepZoom(direction: 1 | -1): boolean {
  const next = direction > 0
    ? zoomOptions.find((value) => value > zoom.value)
    : [...zoomOptions].reverse().find((value) => value < zoom.value)
  if (next === undefined) return false
  applyZoom(next)
  return true
}

async function releaseCurrentDocument(options: { closeDocument?: boolean } = {}): Promise<void> {
  cancelRenderWork()
  toolbarRef.value?.closeSearch()
  clearSelection()
  textLayerRequest += 1
  pageTextLayer.value = null
  selectionGeometries.clear()
  selectionGeometryRequests.clear()
  characterTextCache.clear()
  pendingAnchor = undefined
  replacePageImage()
  replaceFacingImage()
  facingPageState.value = "idle"
  clearThumbnails()
  pdfPageLabels.value = []
  clearPrintPages()
  pageRenderState.value = "idle"
  pageRenderError.value = ""
  renderedPageNumber.value = 0
  const document = renderDocument.value
  const runtime = runtimeForDocument
  renderDocument.value = null
  runtimeForDocument = undefined
  numPages.value = 0
  activePage.value = 1
  verifiedBlob.value = null
  loadedFileName.value = ""
  resetSearch()
  if (document && runtime && options.closeDocument !== false) await runtime.closeDocument(document)
}

async function selectRuntime(): Promise<PdfRenderRuntime> {
  if (props.runtime) {
    if (ownedRuntime) {
      const runtime = ownedRuntime
      ownedRuntime = undefined
      ownedRuntimeWasmUrl = undefined
      await runtime.dispose()
    }
    return props.runtime
  }
  const wasmUrl = props.pdfiumWasmUrl?.trim() || undefined
  if (!ownedRuntime || ownedRuntimeWasmUrl !== wasmUrl) {
    if (ownedRuntime) await ownedRuntime.dispose()
    ownedRuntime = createPdfRenderRuntime({
      wasmUrl,
      password: props.password,
      onPassword: props.onPassword,
      reuseEngine: true,
    })
    ownedRuntimeWasmUrl = wasmUrl
  }
  return ownedRuntime
}

function createLinkedAbort(parent?: AbortSignal): { controller: AbortController; unlink: () => void } {
  const controller = new AbortController()
  const abort = () => controller.abort()
  if (parent?.aborted) controller.abort()
  else parent?.addEventListener("abort", abort, { once: true })
  return { controller, unlink: () => parent?.removeEventListener("abort", abort) }
}

async function confirmImageDecodes(url: string): Promise<void> {
  if (typeof Image === "undefined") return
  const image = new Image()
  image.src = url
  if (typeof image.decode === "function") await image.decode()
  else {
    await new Promise<void>((resolve, reject) => {
      image.onload = () => resolve()
      image.onerror = () => reject(new Error("Rendered PDF page is not a decodable image."))
    })
  }
  if (image.naturalWidth <= 0 || image.naturalHeight <= 0) {
    throw new Error("Rendered PDF page has no visible pixels.")
  }
}

/**
 * Viewport-center anchor of the rendered page. The bitmap only resizes once the
 * replacement arrives, so the anchor is held until that render lands.
 */
type PageAnchor = { xRatio: number; yRatio: number; clientX: number; clientY: number }

let pendingAnchor: (PageAnchor & { zoom: number; rotation: PdfRotation }) | undefined

function clampRatio(value: number): number {
  return Math.min(1, Math.max(0, value))
}

function measureAnchor(): PageAnchor | undefined {
  const frame = frameRef.value
  const image = pageImageRef.value
  if (!frame || !image) return undefined
  if (typeof frame.getBoundingClientRect !== "function" || typeof image.getBoundingClientRect !== "function") return undefined
  const rect = image.getBoundingClientRect()
  if (!(rect.width > 0) || !(rect.height > 0)) return undefined
  const frameRect = frame.getBoundingClientRect()
  const clientX = frameRect.left + frameRect.width / 2
  const clientY = frameRect.top + frameRect.height / 2
  return {
    xRatio: clampRatio((clientX - rect.left) / rect.width),
    yRatio: clampRatio((clientY - rect.top) / rect.height),
    clientX,
    clientY,
  }
}

async function restoreAnchor(zoomValue: number, rotationValue: PdfRotation): Promise<void> {
  const anchor = pendingAnchor
  if (!anchor || anchor.zoom !== zoomValue || anchor.rotation !== rotationValue) return
  pendingAnchor = undefined
  await nextTick()
  await nextPaint()
  const frame = frameRef.value
  const image = pageImageRef.value
  if (!frame || !image) return
  if (typeof frame.getBoundingClientRect !== "function" || typeof image.getBoundingClientRect !== "function") return
  const rect = image.getBoundingClientRect()
  const scrollLeft = typeof frame.scrollLeft === "number" ? frame.scrollLeft : 0
  const scrollTop = typeof frame.scrollTop === "number" ? frame.scrollTop : 0
  frame.scrollLeft = scrollLeft + rect.left + rect.width * anchor.xRatio - anchor.clientX
  frame.scrollTop = scrollTop + rect.top + rect.height * anchor.yRatio - anchor.clientY
}

function nextPaint(): Promise<void> {
  return new Promise((resolve) => {
    if (typeof requestAnimationFrame === "function") requestAnimationFrame(() => resolve())
    else setTimeout(resolve, 0)
  })
}

let userZoomOverride = false
let autoMobileFitApplied = false

function applyZoom(next: number | undefined): void {
  if (next === undefined) return
  const clamped = clampZoom(next)
  if (pageLayoutMode.value === "spread") spreadZoomOverride.value = true
  userZoomOverride = true
  autoMobileFitApplied = false
  if (clamped === zoom.value) return
  fitMode.value = null
  const anchor = measureAnchor()
  pendingAnchor = anchor ? { ...anchor, zoom: clamped, rotation: rotation.value } : undefined
  zoom.value = clamped
}

/** Fit modes derive the zoom from the scroll frame every time it is measured. */
const fitMode = ref<"fit-width" | "fit-page" | null>(isFitZoom(props.defaultZoom) ? props.defaultZoom : null)

const isMobileContainer = computed(() =>
  viewerViewportWidth.value > 0 && viewerViewportWidth.value <= 640,
)

const statusBarViewModes = computed(() => [
  { id: "single", label: m.value.pdf.viewer.pageLayoutSingle, icon: "file-text" },
  { id: "continuous", label: m.value.pdf.viewer.pageLayoutContinuous, icon: "layers" },
  { id: "spread", label: m.value.pdf.viewer.pageLayoutSpread, icon: "columns-2" },
])

const statusBarMinZoomPct = computed(() =>
  Math.round(Math.max(MIN_ZOOM_LIMIT, Number.isFinite(props.minZoom) ? props.minZoom : 0.5) * 100),
)

const statusBarMaxZoomPct = computed(() =>
  Math.round(Math.min(MAX_ZOOM_LIMIT, Number.isFinite(props.maxZoom) ? props.maxZoom : 2) * 100),
)

const statusBarZoomLabel = computed(() =>
  fitMode.value === "fit-width" && isMobileContainer.value
    ? m.value.pdf.editor.toolbar.fitWidth
    : undefined,
)

function onStatusBarZoom(percent: number): void {
  applyZoom(percent / 100)
}

function onStatusBarResetZoom(): void {
  if (isMobileContainer.value) {
    if (fitMode.value === "fit-width") {
      applyZoom(1)
    } else if (Math.abs(zoom.value - 1) < 0.05) {
      applyZoom(2)
    } else {
      setFitMode("fit-width")
    }
    return
  }
  if (Math.abs(zoom.value - 1) < 0.05) {
    setFitMode("fit-width")
  } else {
    applyZoom(1)
  }
}

const DESKTOP_FIT_WIDTH_MAX_ZOOM = 1.35

function computeFitZoom(mode: "fit-width" | "fit-page"): number | null {
  const frame = frameRef.value
  const pages = renderDocument.value?.pages
  const page = pages?.[Math.max(0, activePage.value - 1)] ?? pages?.[0]
  if (!frame || !page || !page.width || !page.height) return null
  if (frame.clientWidth <= 0 || (mode === "fit-page" && frame.clientHeight <= 0)) return null
  const quarterTurns = ((page.rotation + rotation.value) / 90) % 4
  const displayWidth = quarterTurns % 2 ? page.height : page.width
  const displayHeight = quarterTurns % 2 ? page.width : page.height
  const padX = frame.clientWidth <= 640 ? 16 : 48
  const padY = frame.clientWidth <= 640 ? 20 : 48
  const availableWidth = Math.max(1, frame.clientWidth - padX)
  const availableHeight = Math.max(1, frame.clientHeight - padY)
  const widthZoom = availableWidth / displayWidth
  if (mode === "fit-width") {
    return frame.clientWidth > 640 ? Math.min(widthZoom, DESKTOP_FIT_WIDTH_MAX_ZOOM) : widthZoom
  }
  return Math.min(widthZoom, availableHeight / displayHeight)
}

function syncMobileAutoFitZoom(): void {
  const frame = frameRef.value
  if (!frame || !renderDocument.value || frame.clientWidth <= 0) return
  if (frame.clientWidth <= 640) {
    if (!userZoomOverride && !fitMode.value) {
      autoMobileFitApplied = true
      fitMode.value = "fit-width"
    }
    applyFitZoom()
  } else if (autoMobileFitApplied) {
    autoMobileFitApplied = false
    if (!isFitZoom(props.defaultZoom)) {
      fitMode.value = null
      zoom.value = clampZoom(props.defaultZoom)
    } else {
      applyFitZoom()
    }
  } else {
    applyFitZoom()
  }
}

function applyFitZoom(): void {
  if (!fitMode.value) return
  const next = computeFitZoom(fitMode.value)
  if (next === null) return
  const clamped = clampZoom(next)
  if (Math.abs(clamped - zoom.value) < 0.0005) return
  zoom.value = clamped
}

function applyInitialZoom(): void {
  userZoomOverride = false
  autoMobileFitApplied = false
  const frame = frameRef.value
  if (frame && frame.clientWidth > 0 && frame.clientWidth <= 640 && !fitMode.value) {
    autoMobileFitApplied = true
    fitMode.value = "fit-width"
  }
  if (fitMode.value) {
    applyFitZoom()
    return
  }
  const next = clampZoom(props.defaultZoom as number)
  if (next !== zoom.value) zoom.value = next
}

function setFitMode(mode: "fit-width" | "fit-page" | null): void {
  autoMobileFitApplied = false
  fitMode.value = mode
  if (mode) applyFitZoom()
}

const touchGestures = createTouchGestureTracker({
  getZoom: () => zoom.value,
  onZoom: (next) => { zoom.value = next },
  onDoubleTap: () => { zoom.value = nextDoubleTapZoom(zoom.value) },
})

function onTouchPointerDown(event: PointerEvent): void { touchGestures.pointerDown(event) }
function onTouchPointerMove(event: PointerEvent): void { touchGestures.pointerMove(event) }
function onTouchPointerUp(event: PointerEvent): void { touchGestures.pointerUp(event) }
function onTouchPointerCancel(event: PointerEvent): void { touchGestures.pointerCancel(event) }

function rotateBy(direction: 1 | -1): void {
  const anchor = measureAnchor()
  const next = (((rotation.value + direction * 90) % 360) + 360) % 360 as PdfRotation
  pendingAnchor = anchor ? { ...anchor, zoom: zoom.value, rotation: next } : undefined
  rotation.value = next
}

function setActivePage(page: number, options: { reveal?: boolean } = {}): void {
  const next = Math.max(1, Math.min(numPages.value || 1, Math.trunc(page) || 1))
  const changed = next !== activePage.value
  if (changed) pendingAnchor = undefined
  activePage.value = next
  emit("active-page-change", next)
  // Continuous and spread layouts scroll; a toolbar, thumbnail, keyboard or
  // search jump has to bring the new page's row into view. Scroll tracking
  // passes `reveal: false` so the reader's own scroll is never fought.
  if (changed && options.reveal !== false) scrollFrameToActivePage()
}

const pendingDownloadRevokes = new Map<string, ReturnType<typeof setTimeout>>()

function flushDownloadRevokes(): void {
  for (const [url, timer] of pendingDownloadRevokes) {
    clearTimeout(timer)
    revokeObjectUrl(url)
  }
  pendingDownloadRevokes.clear()
}

async function handleDownload(): Promise<void> {
  if (!verifiedBlob.value) return
  downloadError.value = ""
  try {
    const url = URL.createObjectURL(verifiedBlob.value)
    const anchor = document.createElement("a")
    anchor.href = url
    anchor.download = getDownloadFileName()
    anchor.rel = "noopener"
    document.body.append(anchor)
    anchor.click()
    anchor.remove()
    const timer = setTimeout(() => {
      pendingDownloadRevokes.delete(url)
      revokeObjectUrl(url)
    }, 0)
    pendingDownloadRevokes.set(url, timer)
    emitDiagnostic({
      type: "download",
      sourceKind: effectiveSource.value?.kind,
      bytes: verifiedBlob.value.size,
    })
  } catch (error) {
    downloadError.value = error instanceof Error ? error.message : String(error)
  }
}

async function renderCurrentPage(
  requestId: number,
  parentSignal?: AbortSignal,
  failDocumentOnError = false,
): Promise<void> {
  const document = renderDocument.value
  const runtime = runtimeForDocument
  if (!document || !runtime) return
  const pageNumber = activePage.value
  const renderZoom = zoom.value
  const renderScale = effectiveZoom.value
  const renderRotation = rotation.value
  const renderDprValue = renderDpr.value
  const generation = ++renderGeneration
  renderAbort?.abort()
  const { controller, unlink } = createLinkedAbort(parentSignal)
  renderAbort = controller
  pageRenderError.value = ""
  // The previous bitmap stays mounted while this render runs, so the stage
  // never collapses to an empty white box between pages or zoom steps.
  pageRenderState.value = "rendering"
  emitDiagnostic({
    type: "render-start",
    pageNumber,
    pageCount: document.pageCount,
    zoom: renderScale,
    rotation: renderRotation,
  })
  let candidateUrl = ""
  try {
    const blob = await runtime.renderPage(document, pageNumber - 1, {
      scale: renderScale,
      rotation: renderRotation,
      dpr: renderDprValue,
      signal: controller.signal,
    })
    if (
      controller.signal.aborted ||
      generation !== renderGeneration ||
      requestId !== latestRequestId ||
      document.id !== renderDocument.value?.id
    ) return
    candidateUrl = URL.createObjectURL(blob)
    await confirmImageDecodes(candidateUrl)
    if (
      controller.signal.aborted ||
      generation !== renderGeneration ||
      requestId !== latestRequestId ||
      document.id !== renderDocument.value?.id
    ) return
    replacePageImage(candidateUrl)
    candidateUrl = ""
    renderedPageNumber.value = pageNumber
    renderedZoom.value = renderZoom
    renderedDisplayZoom.value = renderScale
    renderedRotation.value = renderRotation
    pageRenderState.value = "rendered"
    void loadPageTextLayer(pageNumber)
    void restoreAnchor(renderZoom, renderRotation)
    emitDiagnostic({
      type: "render-success",
      pageNumber,
      pageCount: document.pageCount,
      zoom: renderScale,
      rotation: renderRotation,
      bytes: blob.size,
    })
  } catch (error) {
    if (controller.signal.aborted || generation !== renderGeneration || requestId !== latestRequestId || isAbortError(error)) return
    pageRenderState.value = "error"
    pageRenderError.value = m.value.pdf.viewer.renderFailed
    // A stale bitmap no longer describes the current page or zoom.
    pendingAnchor = undefined
    replacePageImage()
    const source = effectiveSource.value
    const normalized = toPdfLoadError(error, source?.kind ?? "blob", source?.kind === "url" ? source.url : undefined)
    emitDiagnostic({ type: "render-error", pageNumber, pageCount: document.pageCount, error: normalized })
    if (failDocumentOnError) throw error
  } finally {
    if (candidateUrl) revokeObjectUrl(candidateUrl)
    unlink()
    if (renderAbort === controller) renderAbort = undefined
  }
}

async function loadPdfNavigation(
  runtime: PdfRenderRuntime,
  document: PdfRenderDocument,
  requestId: number,
): Promise<void> {
  pdfPageLabels.value = []
  if (typeof runtime.getPageLabels !== "function") return
  try {
    const labels = await runtime.getPageLabels(document)
    if (requestId !== latestRequestId || document.id !== renderDocument.value?.id) return
    pdfPageLabels.value = labels
  } catch {
    // Page labels are a navigation aid; a document without them still renders.
  }
}

async function submitSearch(): Promise<void> {
  const query = searchDraft.value.trim()
  const document = renderDocument.value
  const runtime = runtimeForDocument
  searchAbort?.abort()
  const generation = ++searchGeneration
  searchHits.value = []
  searchHitIndex.value = -1
  if (!query) {
    searchResult.value = ""
    return
  }
  if (!document || !runtime) return
  const controller = new AbortController()
  searchAbort = controller
  searchResult.value = m.value.pdf.viewer.searchSearching
  emitDiagnostic({ type: "search-start" })
  try {
    const hits = await runtime.search(document, query, { signal: controller.signal })
    if (
      controller.signal.aborted ||
      generation !== searchGeneration ||
      document.id !== renderDocument.value?.id
    ) return
    searchHits.value = hits
    if (hits.length) {
      searchHitIndex.value = 0
      setActivePage(hits[0].pageIndex + 1)
      searchResult.value = formatOfficeMessage(m.value.pdf.viewer.searchResultCount, {
        current: 1,
        total: hits.length,
      })
    } else {
      searchResult.value = m.value.pdf.viewer.searchNoResults
    }
    emitDiagnostic({ type: "search-success", matches: hits.length })
  } catch (error) {
    if (controller.signal.aborted || generation !== searchGeneration || isAbortError(error)) return
    searchResult.value = m.value.pdf.viewer.searchError
    const source = effectiveSource.value
    emitDiagnostic({
      type: "search-error",
      error: toPdfLoadError(error, source?.kind ?? "blob", source?.kind === "url" ? source.url : undefined),
    })
  } finally {
    if (searchAbort === controller) searchAbort = undefined
  }
}

function moveSearch(delta: number): void {
  if (!searchHits.value.length) return
  const next = (searchHitIndex.value + delta + searchHits.value.length) % searchHits.value.length
  searchHitIndex.value = next
  const hit = searchHits.value[next]
  setActivePage(hit.pageIndex + 1)
  searchResult.value = formatOfficeMessage(m.value.pdf.viewer.searchResultCount, {
    current: next + 1,
    total: searchHits.value.length,
  })
}

function toOfficeSource(source: PdfSource): OfficeSource {
  return source.kind === "url"
    ? { kind: "url", url: source.url }
    : {
        kind: "file",
        name: source.fileName,
        file: {
          name: source.fileName,
          size: source.blob.size,
          type: source.blob.type,
          arrayBuffer: () => source.blob.arrayBuffer(),
        },
      }
}

async function load(): Promise<void> {
  const source = effectiveSource.value
  const requestId = ++latestRequestId
  pdfLoadCoordinator.cancel()
  latestTaskId = undefined
  isLoading.value = !!source
  loadError.value = null
  dropError.value = ""
  downloadError.value = ""
  rotation.value = 0
  zoom.value = isFitZoom(props.defaultZoom) ? 1 : clampZoom(props.defaultZoom)
  await releaseCurrentDocument()
  if (requestId !== latestRequestId || unmounted) return
  if (!source) {
    isLoading.value = false
    return
  }

  const task = pdfLoadCoordinator.start(toOfficeSource(source), {
    urlPolicy: props.urlPolicy as OfficeUrlPolicy | undefined,
  })
  latestTaskId = task.context.taskId
  emitDiagnostic({
    type: "load-start",
    sourceKind: source.kind,
    url: source.kind === "url" ? sanitizeOfficeUrl(source.url) : undefined,
  })
  let openedDocument: PdfRenderDocument | undefined
  let selectedRuntime: PdfRenderRuntime | undefined
  try {
    const verified = await loadVerifiedPdfSource(source, props.urlPolicy, {
      signal: task.signal,
      maxFileSize: props.maxFileSize,
    })
    task.assertCurrent()
    selectedRuntime = await selectRuntime()
    task.assertCurrent()
    const content = verified.bytes.buffer.slice(
      verified.bytes.byteOffset,
      verified.bytes.byteOffset + verified.bytes.byteLength,
    ) as ArrayBuffer
    openedDocument = await selectedRuntime.openDocument(content, {
      signal: task.signal,
      password: props.password,
      onPassword: props.onPassword,
    })
    task.assertCurrent()
    if (openedDocument.pageCount <= 0) throw new Error(m.value.pdf.viewer.invalidPdf)
    runtimeForDocument = selectedRuntime
    renderDocument.value = openedDocument
    numPages.value = openedDocument.pageCount
    activePage.value = 1
    verifiedBlob.value = verified.blob
    loadedFileName.value = verified.fileName
    sourceFormat.value = verified.sourceFormat ?? "pdf"
    isConvertedFromLegacy.value = Boolean(verified.isConvertedFromLegacy)
    // Wait for Vue to mount the scroll frame (`v-else-if="renderDocument"`) so
    // fit-width/fit-page resolves against the real viewport width before the
    // first page render.
    await nextTick()
    task.assertCurrent()
    applyInitialZoom()
    await renderCurrentPage(requestId, task.signal, true)
    task.assertCurrent()
    emit("document-load-success", openedDocument.pageCount)
    emit("active-page-change", 1)
    emitDiagnostic({
      type: "load-success",
      sourceKind: verified.sourceKind,
      url: verified.resolvedUrl,
      bytes: verified.bytes.byteLength,
      pageNumber: 1,
      pageCount: openedDocument.pageCount,
    })
    void thumbnailPipeline.load(selectedRuntime, openedDocument)
    void loadPdfNavigation(selectedRuntime, openedDocument, requestId)
    if (printMode.value) void renderPrintPages(requestId)
  } catch (error) {
    if (openedDocument && selectedRuntime) {
      await selectedRuntime.closeDocument(openedDocument)
    }
    if (!task.isCurrent() || requestId !== latestRequestId || isAbortError(error)) return
    const normalized = toPdfLoadError(error, source.kind, source.kind === "url" ? source.url : undefined)
    const localizedError = {
      ...normalized,
      message: localizePdfErrorMessage(normalized, m.value.pdf.errors, m.value.common.formatErrors),
    }
    loadError.value = localizedError
    pageRenderState.value = "error"
    replacePageImage()
    replaceFacingImage()
    clearThumbnails()
    verifiedBlob.value = null
    numPages.value = 0
    renderDocument.value = null
    runtimeForDocument = undefined
    emit("document-load-error", localizedError)
    emitDiagnostic({ type: "load-error", sourceKind: source.kind, error: localizedError })
  } finally {
    if (task.isCurrent() && requestId === latestRequestId) {
      isLoading.value = false
      if (
        renderDocument.value &&
        Math.abs(renderedDisplayZoom.value - effectiveZoom.value) >= 0.0005
      ) {
        void renderCurrentPage(requestId)
      }
    }
    task.finish()
  }
}

// A host-owned source supersedes a file dropped earlier; the load watcher below
// then picks up the props path again.
watch(
  () => [props.src, props.source],
  () => { droppedSource.value = null },
)
watch(
  () => [effectiveSource.value, props.urlPolicy, props.runtime, props.pdfiumWasmUrl, props.maxFileSize],
  () => void load(),
  { immediate: true },
)
watch([activePage, effectiveZoom, rotation, renderDpr], () => {
  clearSelection()
  if (renderDocument.value && !isLoading.value) void renderCurrentPage(latestRequestId)
})
// A spread always shows its facing page rasterized; the page mode, zoom,
// rotation or display scale decides which page that is.
watch(
  [facingPageNumber, effectiveZoom, rotation, renderDpr, renderDocument],
  () => { void renderFacingPage() },
)
watch([zoom, rotation, renderDpr], () => {
  if (!printMode.value) return
  clearPrintPages()
  void renderPrintPages(latestRequestId)
})
watch([renderDocument, rotation], syncPrintPageSize, { immediate: true })
watch(zoom, (value) => emit("zoom-change", value))
watch(rotation, (value) => emit("rotation-change", value))
watch(numPages, (value) => emit("page-count-change", value))

let frameResizeObserver: ResizeObserver | undefined

let attachedTouchFrame: HTMLElement | null = null

function detachTouchListeners(): void {
  if (!attachedTouchFrame) return
  attachedTouchFrame.removeEventListener("pointerdown", onTouchPointerDown)
  attachedTouchFrame.removeEventListener("pointermove", onTouchPointerMove)
  attachedTouchFrame.removeEventListener("pointerup", onTouchPointerUp)
  attachedTouchFrame.removeEventListener("pointercancel", onTouchPointerCancel)
  attachedTouchFrame = null
}

function attachFrameObserver(): void {
  const element = frameRef.value
  if (attachedTouchFrame !== element) {
    detachTouchListeners()
    if (element) {
      element.addEventListener("pointerdown", onTouchPointerDown, { passive: true })
      element.addEventListener("pointermove", onTouchPointerMove, { passive: true })
      element.addEventListener("pointerup", onTouchPointerUp)
      element.addEventListener("pointercancel", onTouchPointerCancel)
      attachedTouchFrame = element
    }
  }
  if (!element) return
  measureFrameViewport()
  if (typeof ResizeObserver === "function") {
    frameResizeObserver?.disconnect()
    frameResizeObserver = new ResizeObserver(() => {
      measureFrameViewport()
      syncMobileAutoFitZoom()
    })
    frameResizeObserver.observe(element)
  }
}

watch(frameRef, () => {
  attachFrameObserver()
})

onMounted(() => {
  setupPrintDetection()
  stopDprWatch = watchDevicePixelRatio((next) => { renderDpr.value = next })
  attachFrameObserver()
})

onBeforeUnmount(() => {
  unmounted = true
  stopPrintDetection?.()
  stopPrintDetection = undefined
  stopDprWatch?.()
  stopDprWatch = undefined
  frameResizeObserver?.disconnect()
  frameResizeObserver = undefined
  touchGestures.reset()
  flushDownloadRevokes()
  detachTouchListeners()
  latestRequestId++
  replaceFacingImage()
  facingRenderAbort?.abort()
  facingRenderAbort = undefined
  if (frameScrollFrame !== undefined && typeof cancelAnimationFrame === "function") {
    cancelAnimationFrame(frameScrollFrame)
  }
  frameScrollFrame = undefined
  latestTaskId = undefined
  pdfLoadCoordinator.dispose()
  pdfTaskSequence.dispose()
  thumbnailPipeline.dispose()
  const runtime = ownedRuntime
  ownedRuntime = undefined
  const closeDocument = !runtime || runtimeForDocument !== runtime
  void releaseCurrentDocument({ closeDocument }).finally(() => runtime?.dispose())
})

async function refreshPageInPlace(pageIndex?: number): Promise<void> {
  const doc = renderDocument.value
  const runtime = runtimeForDocument
  if (!doc || !runtime) return
  const target = pageIndex ?? activePage.value - 1
  if (target < 0 || target >= doc.pageCount) return
  selectionGeometries.delete(target)
  selectionGeometryRequests.delete(target)
  characterTextCache.delete(target)
  if (target === activePage.value - 1) {
    await renderCurrentPage(latestRequestId)
  } else if (target === facingPageNumber.value - 1) {
    await renderFacingPage()
  }
  void thumbnailPipeline.refreshPage(runtime, doc, target)
}

defineExpose({
  thumbnailUrls,
  setActivePage,
  clearSelection,
  getSelectionState: () => selectionState.value,
  getZoom: () => zoom.value,
  setZoom: (value: number) => applyZoom(value),
  setFitMode,
  zoomBy: (direction: 1 | -1) => stepZoom(direction),
  getRotation: () => rotation.value,
  rotateBy,
  getPageCount: () => numPages.value,
  getActivePage: () => activePage.value,
  getSourceFormat: () => sourceFormat.value,
  getDefaultExportFormat: () => defaultExportFormat,
  isConvertedFromLegacy: () => isConvertedFromLegacy.value,
  sourceFormat,
  defaultExportFormat,
  getRuntime: () => runtimeForDocument,
  getRenderDocument: () => renderDocument.value,
  getPageAnnotations: async (pageIndex?: number) => {
    const doc = renderDocument.value
    const runtime = runtimeForDocument
    if (!doc || !runtime || typeof runtime.getPageAnnotations !== "function") return []
    return runtime.getPageAnnotations(doc, pageIndex ?? activePage.value - 1)
  },
  refreshPage: refreshPageInPlace,
  download: handleDownload,
  print: printAllPages,
  search: async (query: string) => {
    searchDraft.value = query
    await submitSearch()
    return searchResult.value
  },
})
</script>

<template>
  <div
    ref="viewerRef"
    :class="cn('pdf-viewer', props.isDark && 'pdf-viewer--dark', printMode && 'pdf-viewer--print', props.className)"
    :style="viewerMinHeightStyle"
    :data-office-theme="props.isDark ? 'dark' : 'light'"
    data-office-app="pdf"
    :data-file-drop-active="isDragOver ? 'true' : undefined"
    :data-zoom="zoom"
    :data-fit-mode="fitMode ?? undefined"
    data-testid="pdf-viewer"
    tabindex="0"
    @keydown="onViewerKeydown"
    @copy="onViewerCopy"
    @dragenter="onDragEnter"
    @dragover="onDragOver"
    @dragleave="onDragLeave"
    @drop="onDrop"
  >
    <PdfViewerToolbar
      v-if="props.showToolbar"
      ref="toolbarRef"
      :active-page="activePage"
      :total-pages="numPages"
      :disabled="controlsDisabled"
      :sidebar-open="showThumbnails"
      :zoom="zoom"
      :page-layout="pageLayoutMode"
      :file-name="getDownloadFileName()"
      :show-download="props.showDownload"
      :show-print="props.showPrint"
      :show-rotate-controls="props.showRotateControls"
      :can-download="!!verifiedBlob && !loadError"
      :search-query="searchDraft"
      :search-result="searchResult"
      :search-has-hits="searchHits.length > 0"
      @toggle-sidebar="showThumbnails = !showThumbnails"
      @select-page="setActivePage"
      @update:zoom="applyZoom"
      @rotate="rotateBy"
      @update:page-layout="setPageLayout"
      @update:search-query="searchDraft = $event"
      @submit-search="submitSearch"
      @search-previous="moveSearch(-1)"
      @search-next="moveSearch(1)"
      @search-close="clearSearchAndRestoreFocus"
      @clear-search="clearSearchResults"
      @download="handleDownload"
      @print="printAllPages"
    />

    <div data-testid="pdf-status" class="pdf-status" :data-state="viewerState" role="status" aria-live="polite" aria-atomic="true">{{ viewerState }}</div>
    <div v-if="dropError" data-testid="pdf-drop-error" class="pdf-drop-error" role="alert">{{ dropError }}</div>
    <OfficeEmptyState
      v-if="!effectiveSource"
      class="pdf-state pdf-state--empty"
      data-testid="pdf-empty"
      :title="m.pdf.viewer.noPdf"
      icon="file-text"
    />
    <OfficeLoadingState
      v-else-if="isLoading && !renderDocument"
      class="pdf-state pdf-state--loading"
      data-testid="pdf-loading"
      :title="m.pdf.viewer.opening"
    />
    <OfficeErrorState
      v-else-if="loadError"
      class="pdf-state pdf-state--error"
      data-testid="load-error"
      :data-error-code="loadError.code"
      :data-encrypted="encryptedError ? 'true' : undefined"
      :title="errorTitle"
      :description="errorDetail"
      :icon="encryptedError ? 'lock' : 'triangle-alert'"
      :show-retry="false"
    />
    <div
      v-else-if="renderDocument"
      data-testid="pdf-document"
      class="pdf-body"
      :data-page-count="numPages"
      :data-active-page="activePage"
      :data-zoom="zoom"
      :data-rotation="rotation"
    >
      <DocumentViewerSidebar
        :open="showThumbnails"
        :close-on-escape="false"
        flush
        :label="m.pdf.viewer.thumbnails"
        class="pdf-sidebar"
        data-testid="pdf-thumbnails-sidebar"
        @update:open="showThumbnails = $event"
      >
        <DocumentViewerSidebarSkeleton v-if="thumbnailsLoading" variant="thumbnail" />
        <PdfThumbnailStrip
          :pageCount="numPages"
          :labels="pdfPageLabels"
          :urls="thumbnailUrls"
          :activePage="activePage"
          :label="m.pdf.viewer.thumbnails"
          :thumbnailAlt="m.pdf.viewer.thumbnailAlt"
          :pageLabel="m.pdf.viewer.pageLabel"
          :page-sizes="renderDocument?.pages ?? []"
          @select="setActivePage"
        />
      </DocumentViewerSidebar>
      <div
        ref="frameRef"
        class="pdf-frame-wrap"
        role="region"
        :aria-label="getDownloadFileName()"
        :data-page-layout="pageLayoutMode"
        :data-spread-scale="pageLayoutMode === 'spread' ? effectiveZoom : undefined"
        tabindex="0"
        @scroll.passive="onFrameScroll"
      >
        <div
          class="pdf-page-stack"
          :class="{ 'pdf-page-stack--stacked': isStackedLayout }"
          :style="pageStackStyle"
        >
          <div
            v-for="page in placeholderPages"
            :key="`placeholder-${page}`"
            class="pdf-page-box"
            data-testid="pdf-page-placeholder"
            :data-page-number="page"
            :style="pageBoxStyle(page)"
          >{{ formatOfficeMessage(m.pdf.viewer.pageLabel, { page }) }}</div>
          <div
            data-testid="pdf-page"
            class="pdf-page-stage"
            :class="{ 'pdf-page-stage--stacked': isStackedLayout }"
            :style="isStackedLayout ? pageBoxStyle(activePage) : undefined"
            :data-page-number="activePage"
            :data-page-rotation="renderedPage?.rotation ?? 0"
            :data-render-state="pageRenderState"
          >
            <div v-if="pageRenderState === 'rendering'" class="page-loading">{{ formatOfficeMessage(m.pdf.viewer.renderingPage, { page: activePage }) }}</div>
            <div v-if="pageRenderError" class="pdf-error page-error">{{ pageRenderError }}</div>
            <div v-if="pageImageUrl" data-testid="pdf-page-render" class="pdf-page-render" :style="pageRenderStyle">
              <img
                ref="pageImageRef"
                data-testid="pdf-page-image"
                class="pdf-page-image"
                :src="pageImageUrl"
                :style="pageImageStyle"
                :alt="formatOfficeMessage(m.pdf.viewer.pageAlt, { page: renderedPageNumber })"
              />
              <div
                v-if="pageTextLayer"
                class="pdf-viewer__text-layer"
                data-testid="pdf-text-layer"
                :data-text-transform="textLayerTransform"
                :style="textLayerStyle"
              >
                <span
                  v-for="glyph in pageTextLayer.glyphs"
                  :key="`glyph-${glyph.charIndex}`"
                  class="pdf-viewer__text-glyph"
                  :class="{ 'pdf-viewer__text-glyph--unmapped': glyph.unmapped }"
                  :data-char-index="glyph.charIndex"
                  :aria-hidden="glyph.unmapped ? 'true' : undefined"
                  :style="textGlyphStyle(glyph)"
                >{{ glyph.text }}</span>
              </div>
              <div
                class="pdf-viewer__selection-layer"
                data-testid="pdf-selection-layer"
                role="region"
                :aria-label="m.pdf.viewer.selectionLayer"
                @pointerdown="onSelectionPointerDown"
                @pointermove="onSelectionPointerMove"
                @pointerup="onSelectionPointerUp"
                @pointercancel="onSelectionPointerCancel"
                @click="onSelectionClick"
              >
                <div
                  v-for="(rect, rectIndex) in selectionRects"
                  :key="rectIndex"
                  class="pdf-viewer__selection-rect"
                  :style="selectionRectStyle(rect)"
                />
              </div>
              <slot
                name="page-overlay"
                :page="renderedPage"
                :page-index="renderedPageNumber - 1"
                :page-number="renderedPageNumber"
                :zoom="renderedZoom"
                :rotation="renderedRotation"
              />
            </div>
          </div>
          <div
            v-if="facingPageNumber"
            class="pdf-page-box pdf-page-facing"
            data-testid="pdf-facing-page"
            :data-page-number="facingPageNumber"
            :data-render-state="facingPageState"
            :style="pageBoxStyle(facingPageNumber)"
          >
            <img
              v-if="facingPageUrl"
              data-testid="pdf-facing-page-image"
              class="pdf-page-image"
              :src="facingPageUrl"
              :style="pageBitmapStyle(facingPageNumber, effectiveZoom)"
              :alt="formatOfficeMessage(m.pdf.viewer.pageAlt, { page: facingPageNumber })"
            />
            <span v-else class="pdf-page-box__label">{{ formatOfficeMessage(m.pdf.viewer.pageLabel, { page: facingPageNumber }) }}</span>
          </div>
        </div>
      </div>
    </div>
    <div
      v-if="printPageEntries.length"
      class="pdf-print-pages"
      data-testid="pdf-print-pages"
      aria-hidden="true"
    >
      <figure
        v-for="entry in printPageEntries"
        :key="entry.page"
        class="pdf-print-page"
        data-testid="pdf-print-page"
        :data-page-number="entry.page"
      >
        <img :src="entry.url" :alt="formatOfficeMessage(m.pdf.viewer.pageAlt, { page: entry.page })" />
      </figure>
    </div>
    <div v-if="downloadError" class="download-error">{{ downloadError }}</div>
    <OfficeStatusBar
      v-if="props.showStatusBar"
      class="pdf-status-bar"
      data-testid="pdf-status-bar"
      :page="activePage"
      :total-pages="numPages"
      :status="statusBarStatus"
      :file-name="isMobileContainer ? undefined : getDownloadFileName()"
      :busy="viewerState === 'loading'"
      :view-modes="statusBarViewModes"
      :active-view-mode="pageLayoutMode"
      :zoom="Math.round(zoom * 100)"
      :zoom-label="statusBarZoomLabel"
      :min-zoom="statusBarMinZoomPct"
      :max-zoom="statusBarMaxZoomPct"
      :zoom-step="10"
      :fit-label="m.pdf.editor.toolbar.fitWidth"
      :is-mobile="isMobileContainer"
      :show-nav-toggle="isMobileContainer"
      :show-inspector-toggle="false"
      :nav-label="m.pdf.viewer.thumbnails"
      @update:active-view-mode="setPageLayout($event as PdfPageLayout)"
      @update:zoom="onStatusBarZoom"
      @fit="onStatusBarResetZoom"
      @toggle-nav="showThumbnails = !showThumbnails"
    />
    <OfficePopover
      v-if="overlaysAvailable && selectionState.kind === 'text' && selectionAnchor"
      :open="true"
      side="top"
      align="center"
      :side-offset="8"
      content-class="pdf-selection-popover"
      data-testid="pdf-selection-popover"
      @update:open="onSelectionPopoverOpen"
    >
      <template #trigger>
        <span class="pdf-selection-anchor" :style="selectionAnchorStyle" aria-hidden="true" />
      </template>
      <div
        class="pdf-selection-popover__body"
        data-testid="pdf-selection-popover"
        role="toolbar"
        :aria-label="m.pdf.viewer.selectionActions"
      >
        <p class="pdf-selection-popover__text">{{ selectionState.text }}</p>
        <div class="pdf-selection-popover__actions">
          <span
            v-if="selectionCopied"
            class="pdf-selection-popover__status"
            role="status"
          >{{ m.pdf.viewer.copiedSelection }}</span>
          <OfficeButton
            variant="outline"
            size="sm"
            data-testid="pdf-selection-copy"
            @click="copySelection"
          >
            <OfficeIcon name="copy" />
            {{ m.pdf.viewer.copySelection }}
          </OfficeButton>
        </div>
      </div>
    </OfficePopover>
  </div>
</template>

<style scoped>
.pdf-viewer {
  --pdf-bg: var(--office-background);
  --pdf-fg: #111;
  --pdf-border: #e5e5e5;
  --pdf-control-bg: #fff;
  --pdf-control-border: #d4d4d4;
  /* Upstream paints the page area with `bg-muted/30` over the app background
     (`--background`). Keep the tint translucent so it composites over the
     viewer shell exactly like the reference; the rendered surfaces are
     #fcfcfc (light) and #0d0d0d (dark). */
  --pdf-canvas-bg: color-mix(in oklab, var(--office-muted) 30%, transparent);
  --pdf-panel-bg: #fafafa;
  --pdf-muted: #737373;
  --pdf-link: #1d4ed8;
  --pdf-page-bg: #fff;
  /* The pinned upstream PDF page has a flat edge with a 1px hairline; the
     viewer must not add a drop shadow (#213). Hosts may still override this
     custom property. */
  --pdf-page-shadow: none;
  /* Upstream softens the page raster with `blur-[0.35px]`; a filter does not
     change the image box, so the page geometry contract stays intact. */
  --pdf-page-softening: blur(0.35px);
  --pdf-page-filter: var(--pdf-page-softening);
  container: pdf-viewer / inline-size;
  display: flex; flex-direction: column; height: 100%; min-height: 0; background: var(--pdf-bg); color: var(--pdf-fg);
}
.pdf-viewer--dark {
  --pdf-fg: #e5e7eb;
  --pdf-border: #334155;
  --pdf-control-bg: #1e293b;
  --pdf-control-border: #475569;
  --pdf-panel-bg: #111827;
  --pdf-muted: #94a3b8;
  --pdf-link: #93c5fd;
  --pdf-page-shadow: none;
  /* Upstream does not invert page content in dark mode (#199). The legacy
     `--pdf-dark-page-filter` hook still lets a host opt into a filter. */
  --pdf-page-filter: var(--pdf-dark-page-filter, var(--pdf-page-softening));
}
/* Keyboard focus lands on the viewer root; keep a visible ring around it. */
.pdf-viewer:focus-visible { outline: 2px solid var(--pdf-link); outline-offset: -2px; }
/* The toolbar keeps the public `.pdf-toolbar` hook for print/touch rules. Its
   default row is implemented by `PdfViewerToolbar` against the pinned Extend
   reference; this scoped rule only keeps the print hook working. */
.pdf-toolbar { min-height: 48px; }
.pdf-status { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); clip-path: inset(50%); white-space: nowrap; }
.pdf-status-bar { flex: 0 0 auto; }
.pdf-drop-error { padding: 8px 12px; font-size: 12px; color: #b91c1c; border-bottom: 1px solid var(--pdf-border); background: rgba(220, 38, 38, 0.08); }
.pdf-state {
  flex: 1 1 auto;
  min-height: 0;
  display: flex;
  align-items: center;
  justify-content: center;
  width: 100%;
  box-sizing: border-box;
}
.download-error { padding: 8px 12px; font-size: 12px; color: #b91c1c; border-top: 1px solid var(--pdf-border); }
.pdf-body { display: flex; position: relative; min-height: 0; flex: 1; min-width: 0; overflow: hidden; background: var(--pdf-canvas-bg); }
.pdf-sidebar { --pdf-border: var(--office-border); }
.pdf-frame-wrap { flex: 1; min-width: 0; min-height: 0; overflow: auto; position: relative; padding: 24px; touch-action: pan-x pan-y; }
.pdf-frame-wrap:focus-visible { outline: 2px solid var(--pdf-link); outline-offset: -2px; }
/* Single-page mode paints one stage exactly like before; the stack wrapper only
   exists so continuous and spread modes share the same template. */
.pdf-page-stack { display: contents; }
.pdf-page-stack--stacked { display: block; margin: auto; }
.pdf-page-stage { display: flex; width: max-content; min-width: 100%; min-height: 100%; align-items: flex-start; justify-content: center; position: relative; }
.pdf-page-stage--stacked { width: auto; min-height: 0; min-width: 0; overflow: hidden; }
/* Sized page boxes: the active stage and the spread's facing page. */
.pdf-page-box {
  align-items: center;
  border: 1px solid var(--pdf-border);
  box-sizing: border-box;
  display: flex;
  justify-content: center;
  overflow: hidden;
  box-shadow: var(--pdf-page-shadow);
  background: var(--pdf-page-bg);
  color: var(--pdf-muted);
  font-size: 12px;
}
.pdf-page-facing { position: absolute; }
.pdf-page-box__label { padding: 4px 8px; }
.pdf-page-render { position: relative; width: fit-content; margin: auto; }
.pdf-viewer__text-layer { left: 0; position: absolute; top: 0; transform-origin: 0 0; pointer-events: none; user-select: text; z-index: 1; }
.pdf-viewer__text-glyph {
  color: transparent;
  -webkit-text-fill-color: transparent;
  line-height: 1;
  overflow: hidden;
  pointer-events: none;
  position: absolute;
  user-select: text;
  white-space: pre;
}
.pdf-viewer__text-glyph--unmapped { user-select: none; }
.pdf-viewer__selection-layer { inset: 0; position: absolute; cursor: text; touch-action: pan-x pan-y; z-index: 2; }
.pdf-viewer__selection-rect { background: rgba(37, 99, 235, .34); box-sizing: border-box; position: absolute; }
.pdf-page-image { display: block; max-width: none; height: auto; border: 0; background: var(--pdf-page-bg); box-shadow: var(--pdf-page-shadow); filter: var(--pdf-page-filter); }
.page-loading { position: absolute; z-index: 2; top: 12px; left: 50%; transform: translateX(-50%); border: 1px solid var(--pdf-control-border); border-radius: 999px; background: var(--pdf-control-bg); color: var(--pdf-link); padding: 5px 12px; font-size: 12px; white-space: nowrap; }
.page-error { min-height: 0; min-width: min(300px, 100%); border-radius: 8px; background: var(--pdf-control-bg); padding: 24px; box-shadow: 0 2px 8px rgb(0 0 0 / 12%); }
/* Floating text-selection toolbar. The zero-size fixed anchor is the Reka
   popover trigger, so the surface opens next to the pointer that ended the
   selection without owning any page geometry. */
.pdf-selection-anchor {
  position: fixed;
  inline-size: 0;
  block-size: 0;
  pointer-events: none;
}
.pdf-selection-popover { max-inline-size: min(22rem, calc(100vw - 2rem)); }
.pdf-selection-popover__body {
  display: flex;
  flex-direction: column;
  gap: var(--office-ui-space-2);
  min-inline-size: 0;
}
.pdf-selection-popover__text {
  max-block-size: 4.5rem;
  margin: 0;
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
}
.pdf-selection-popover__actions {
  display: flex;
  align-items: center;
  justify-content: flex-end;
  gap: var(--office-ui-space-2);
}
.pdf-selection-popover__status {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}
.pdf-print-pages { display: none; }
@container pdf-viewer (max-width: 760px) {
  .pdf-body { flex-direction: column; }
  /* Upstream keeps the 24px scroll content padding at every width (#199). */
}
@container pdf-viewer (max-width: 640px) {
  .pdf-frame-wrap { padding: 10px 8px; }
}

@media print {
  .pdf-viewer { height: auto !important; min-height: 0 !important; overflow: visible !important; background: #fff !important; color: #000 !important; }
  .pdf-toolbar, .pdf-thumbnails, .pdf-sidebar, .pdf-status, .pdf-status-bar, .download-error, .page-loading { display: none !important; }
  .pdf-viewer--print .pdf-body { display: none !important; }
  .pdf-body { display: block !important; min-height: 0 !important; background: #fff !important; }
  .pdf-frame-wrap { overflow: visible !important; min-height: 0 !important; padding: 0 !important; }
  .pdf-page-stage { display: block !important; min-height: 0 !important; }
  .pdf-page-render { width: auto !important; margin: 0 auto; }
  .pdf-print-pages { display: block !important; }
  .pdf-print-page {
    break-after: page;
    margin: 0;
    padding: 0;
  }
  .pdf-print-page:last-child { break-after: auto; }
  .pdf-print-page img {
    display: block;
    width: 100% !important;
    max-width: 100% !important;
    height: auto !important;
    filter: none !important;
  }
  .pdf-page-image {
    width: 100% !important;
    max-width: 100% !important;
    height: auto !important;
    filter: none !important;
    box-shadow: none !important;
  }
}

@media (pointer: coarse) {
  .pdf-toolbar :deep(button),
  .pdf-toolbar :deep(select),
  .pdf-toolbar :deep(input) {
    min-height: 44px;
  }
  .pdf-toolbar :deep(button) {
    min-width: 44px;
  }
}
</style>

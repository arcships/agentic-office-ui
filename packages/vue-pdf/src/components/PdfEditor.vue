<script setup lang="ts">
/**
 * PDF editor studio (Design System v2).
 *
 * Full 3-pane workspace built directly on `@arcships/vue-ui` v2 chrome:
 * - Top: `OfficeRibbon variant="ribbon"` (PDF Crimson accent)
 * - Left: `OfficeNavPane` (thumbnails, outline, attachments, pages)
 * - Center: `PdfViewer` + interactive annotation/form/signature/redaction
 *   overlay + contextual `OfficeSelectionOverlay kind="region"`
 * - Right: `OfficeInspectorPane` (properties, comments/proposals, redactions,
 *   stamps, signatures, forms)
 * - Bottom: unified `OfficeStatusBar` (view modes, zoom slider, fit width)
 */
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { formatOfficeMessage, type OfficeMessages } from "@arcships/office-interaction"
import {
  OfficeButton,
  OfficeIcon,
  OfficeIconButton,
  OfficeInspectorPane,
  OfficeNavPane,
  OfficeRibbon,
  OfficeSelectionOverlay,
  OfficeStatusBar,
  SignaturePad,
} from "@arcships/vue-ui"
import type {
  OfficeInspectorPresentation,
  OfficeInspectorTab,
  OfficeNavTab,
  OfficeRibbonGroup,
  OfficeRibbonItem,
  OfficeRibbonTab,
  OfficeSelectionActionItem,
  OfficeStatusViewMode,
} from "@arcships/vue-ui"
import { providePdfMessages } from "../i18n"
import PdfOutlinePanel from "./PdfOutlinePanel.vue"
import PdfViewer from "./PdfViewer.vue"
import {
  pdfCanonicalRectToDisplay,
  pdfDisplayPointToCanonical,
} from "../pdf/pdf-coordinate-transform"
import type { PdfOutlineItem } from "../pdf/pdf-outline"
import type { PdfPageLayout } from "../pdf/pdf-page-layout"
import { usePdfAgentSession } from "../pdf/usePdfAgentSession"
import type {
  OfficeSaveLocalOptions,
  OfficeSaveMode,
  PdfEditableSession,
} from "../pdf/pdf-agent"
import type { PdfAnnotationCreateInput } from "../pdf/pdf-mutation-runtime"
import type {
  PdfFormFieldValue,
  PdfRenderAnnotation,
  PdfRenderPageInfo,
  PdfRenderRect,
  PdfRotation,
  PdfSearchHit,
} from "../pdf/pdf-render-runtime"
import type {
  PdfEditorFeatureFlags,
  PdfEditorLeftPanel,
  PdfEditorMode,
  PdfEditorProps,
  PdfEditorRightPanel,
} from "../types"

const props = withDefaults(defineProps<PdfEditorProps>(), {
  src: undefined,
  urlPolicy: undefined,
  fileName: undefined,
  className: "",
  defaultZoom: "fit-width",
  defaultMode: "view",
  annotationAuthor: "Guest",
  features: () => ({}),
  showToolbar: true,
  showUpload: true,
  showDownload: true,
  isDark: false,
  locale: "en",
})

const emit = defineEmits<{
  "document-load-success": [info: { numPages: number; fileName: string }]
  "document-load-error": [message: string]
  "active-page-change": [pageNumber: number]
  "mode-change": [mode: PdfEditorMode]
  save: [buffer: ArrayBuffer, fileName: string]
}>()

const m = providePdfMessages(() => props.locale, () => undefined)
const ui = computed(() => (m.value as OfficeMessages).pdf.editor)
const displayFileName = computed(() => props.fileName ?? "document.pdf")

function t(key: string): string {
  const value = key
    .split(".")
    .reduce<unknown>(
      (current, part) =>
        current && typeof current === "object"
          ? (current as Record<string, unknown>)[part]
          : undefined,
      m.value,
    )
  return typeof value === "string" ? value : key
}

const resolvedFeatures = computed<PdfEditorFeatureFlags>(() => ({
  annotate: true,
  forms: true,
  sign: true,
  redact: true,
  stamps: true,
  capture: true,
  print: true,
  fullscreen: true,
  security: true,
  ...props.features,
}))

const modes: { id: PdfEditorMode; labelKey: string; icon: string }[] = [
  { id: "view", labelKey: "pdf.editor.modes.view", icon: "eye" },
  { id: "annotate", labelKey: "pdf.editor.modes.annotate", icon: "pen" },
  { id: "sign", labelKey: "pdf.editor.modes.sign", icon: "signature" },
  { id: "forms", labelKey: "pdf.editor.modes.forms", icon: "text-cursor-input" },
  { id: "redact", labelKey: "pdf.editor.modes.redact", icon: "eye-off" },
]

const annotationGroups: {
  id: string
  tools: { id: string; labelKey: string; hintKey?: string; icon: string }[]
}[] = [
  {
    id: "markup",
    tools: [
      { id: "highlight", labelKey: "pdf.editor.tools.highlight",
        hintKey: "pdf.editor.hints.selectTextToHighlight", icon: "highlighter" },
      { id: "underline", labelKey: "pdf.editor.tools.underline",
        hintKey: "pdf.editor.hints.selectTextToUnderline", icon: "underline" },
      { id: "strikeout", labelKey: "pdf.editor.tools.strikethrough",
        hintKey: "pdf.editor.hints.selectTextToStrikeThrough", icon: "strikethrough" },
      { id: "squiggly", labelKey: "pdf.editor.tools.squiggly",
        hintKey: "pdf.editor.hints.selectTextForSquiggly", icon: "waves" },
    ],
  },
  {
    id: "draw",
    tools: [
      { id: "ink", labelKey: "pdf.editor.tools.pen",
        hintKey: "pdf.editor.hints.drawFreehand", icon: "pen" },
      { id: "inkHighlighter", labelKey: "pdf.editor.tools.highlighterPen",
        hintKey: "pdf.editor.hints.drawTranslucentHighlighter", icon: "paintbrush" },
    ],
  },
  {
    id: "text",
    tools: [
      { id: "freeText", labelKey: "pdf.editor.tools.textBox",
        hintKey: "pdf.editor.hints.clickOrDragToAddText", icon: "type" },
      { id: "freeTextCallout", labelKey: "pdf.editor.tools.callout",
        hintKey: "pdf.editor.hints.dragToAddCallout", icon: "message-circle" },
      { id: "textComment", labelKey: "pdf.editor.tools.stickyNote",
        hintKey: "pdf.editor.hints.clickToAddNote", icon: "sticky-note" },
    ],
  },
  {
    id: "shapes",
    tools: [
      { id: "square", labelKey: "pdf.editor.tools.rectangle", icon: "square" },
      { id: "circle", labelKey: "pdf.editor.tools.ellipse", icon: "circle" },
      { id: "line", labelKey: "pdf.editor.tools.line", icon: "minus" },
      { id: "lineArrow", labelKey: "pdf.editor.tools.arrow", icon: "arrow-up-right" },
      { id: "polyline", labelKey: "pdf.editor.tools.polyline",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: "spline" },
      { id: "polygon", labelKey: "pdf.editor.tools.polygon",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: "pentagon" },
    ],
  },
  {
    id: "insert",
    tools: [
      { id: "stamp", labelKey: "pdf.editor.tools.image",
        hintKey: "pdf.editor.hints.clickPageToPlaceImage", icon: "image" },
      { id: "link", labelKey: "pdf.editor.tools.linkArea",
        hintKey: "pdf.editor.hints.dragToAddLink", icon: "link-2" },
      { id: "insertText", labelKey: "pdf.editor.tools.insertTextMark",
        hintKey: "pdf.editor.hints.selectTextInsertionPoint", icon: "text-cursor" },
      { id: "replaceText", labelKey: "pdf.editor.tools.replaceTextMark",
        hintKey: "pdf.editor.hints.selectTextReplacement", icon: "replace" },
    ],
  },
]

const viewer = ref<InstanceType<typeof PdfViewer> | null>(null)
const rootRef = ref<HTMLElement | null>(null)
const moreRoot = ref<HTMLElement | null>(null)
const searchRoot = ref<HTMLElement | null>(null)
const uploadInput = ref<HTMLInputElement | null>(null)
const rootWidth = ref(0)
type PdfRibbonTabId = "home" | "annotate" | "edit" | "forms" | "redact" | "page"
const mode = ref<PdfEditorMode>(props.defaultMode)
const activeRibbonTab = ref<PdfRibbonTabId>(
  props.defaultMode === "view"
    ? "home"
    : props.defaultMode === "forms"
      ? "forms"
      : props.defaultMode === "redact"
        ? "redact"
        : "annotate",
)
const ribbonCollapsed = ref(false)
const leftPanel = ref<PdfEditorLeftPanel | null>(null)
const rightPanel = ref<PdfEditorRightPanel | null>(null)
let lastBreakpoint: "desktop" | "tablet" | "mobile" | null = null
const pageLayout = ref<PdfPageLayout>("single")
const activePage = ref(1)
const pageCount = ref(0)
const zoom = ref(1)
const rotation = ref(0)
const markerColor = ref("#ef4444")
const markerSwatches = ["#ef4444", "#facc15", "#2563eb", "#16a34a"] as const
const statusNote = ref("")
const documentState = ref<"loading" | "ready" | "error">("loading")
const source = ref<{ kind: "url"; url: string } | undefined>(
  props.src ? { kind: "url", url: props.src } : undefined,
)
const activeTool = ref<string | null>(null)
const formDesignMode = ref(false)
const searchOpen = ref(false)
const searchQuery = ref("")
const searchResult = ref("")
const searchHits = ref<readonly PdfSearchHit[]>([])
const searchHitIndex = ref(-1)
let searchGeneration = 0
let searchAbort: AbortController | undefined
const moreOpen = ref(false)
const dialog = ref<"properties" | "shortcuts" | "signature" | null>(null)
const appliedRedactions = ref(0)
const annotationsList = ref<readonly PdfRenderAnnotation[]>([])
const formFieldsList = ref<readonly PdfRenderAnnotation[]>([])
const pendingRedactList = ref<readonly PdfRenderAnnotation[]>([])
const outlineItems = ref<readonly PdfOutlineItem[]>([])
const selectedAnnotationId = ref<string | null>(null)
const savedSignatures = ref<string[]>([])
const activeSignatureDataUrl = ref<string | null>(null)
const draftSignatureDataUrl = ref<string | null>(null)
const mutationError = ref("")
const isMutating = ref(false)

interface OverlayDragState {
  pointerId: number
  start: { x: number; y: number }
  current: { x: number; y: number }
  points: Array<{ x: number; y: number }>
  page: PdfRenderPageInfo
  pageIndex: number
  zoom: number
  rotation: PdfRotation
}
const overlayDrag = ref<OverlayDragState | null>(null)

const nonDrawingTools = new Set(["hand", "zoomArea", "capture"])
const interactiveOverlayActive = computed(() =>
  activeTool.value !== null && !nonDrawingTools.has(activeTool.value),
)

const selectedAnnotation = computed(() =>
  selectedAnnotationId.value
    ? annotationsList.value.find((item) => item.id === selectedAnnotationId.value) ?? null
    : null,
)

const agentSession = usePdfAgentSession(
  {
    getRuntime: () => viewer.value?.getRuntime(),
    getDocument: () => viewer.value?.getRenderDocument() ?? undefined,
    onPageMutated: async (pageIndex) => {
      await viewer.value?.refreshPage(pageIndex)
      await refreshDocumentMetadataLists()
    },
    fileName: () => displayFileName.value,
    author: () => props.annotationAuthor,
    sourceFormat: () => viewer.value?.getSourceFormat() ?? "pdf",
    isConvertedFromLegacy: () => viewer.value?.isConvertedFromLegacy() ?? false,
  },
  {
    defaultAuthor: props.annotationAuthor,
    defaultMode: "review",
    fileName: props.fileName ?? "document.pdf",
  },
)

const canUndo = agentSession.canUndo
const canRedo = agentSession.canRedo
const pendingProposals = agentSession.pendingProposals

async function refreshDocumentMetadataLists(): Promise<void> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc) {
    annotationsList.value = []
    formFieldsList.value = []
    pendingRedactList.value = []
    outlineItems.value = []
    appliedRedactions.value = 0
    return
  }
  if (typeof runtime.getOutline === "function") {
    try {
      outlineItems.value = await runtime.getOutline(doc)
    } catch {
      outlineItems.value = []
    }
  } else {
    outlineItems.value = []
  }
  if (typeof runtime.getPageAnnotations !== "function") {
    annotationsList.value = []
    formFieldsList.value = []
    pendingRedactList.value = []
    appliedRedactions.value = 0
    return
  }
  const allAnnots: PdfRenderAnnotation[] = []
  const allFields: PdfRenderAnnotation[] = []
  const allRedacts: PdfRenderAnnotation[] = []
  for (let i = 0; i < doc.pageCount; i++) {
    try {
      const pageItems = await runtime.getPageAnnotations(doc, i)
      for (const item of pageItems) {
        if (item.kind === "widget") {
          allFields.push(item)
        } else if (item.subtype === "redact") {
          allRedacts.push(item)
          allAnnots.push(item)
        } else if (item.kind !== "link") {
          allAnnots.push(item)
        }
      }
    } catch {
      // Ignore transient read errors on individual pages.
    }
  }
  annotationsList.value = allAnnots
  formFieldsList.value = allFields
  pendingRedactList.value = allRedacts
  appliedRedactions.value = allRedacts.length
}

async function dataUrlToBytes(dataUrl: string): Promise<{ bytes: ArrayBuffer; mimeType: "image/png" | "image/jpeg" }> {
  const match = dataUrl.match(/^data:(image\/(?:png|jpeg));base64,(.+)$/)
  if (!match) throw new Error("Unsupported signature image format.")
  const mimeType = match[1] as "image/png" | "image/jpeg"
  const binary = atob(match[2])
  const buffer = new ArrayBuffer(binary.length)
  const view = new Uint8Array(buffer)
  for (let i = 0; i < binary.length; i++) view[i] = binary.charCodeAt(i)
  return { bytes: buffer, mimeType }
}

async function createAnnotationAt(
  pageIndex: number,
  input: PdfAnnotationCreateInput,
): Promise<PdfRenderAnnotation | undefined> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc || typeof runtime.createAnnotation !== "function") return undefined
  isMutating.value = true
  mutationError.value = ""
  try {
    const resolvedInput: PdfAnnotationCreateInput = input.color
      ? input
      : { ...input, color: markerColor.value }
    const created = await runtime.createAnnotation(doc, pageIndex, resolvedInput, {
      author: props.annotationAuthor,
    })
    const createdId = created.id
    const savedRaw = typeof runtime.getRawAnnotation === "function"
      ? await runtime.getRawAnnotation(doc, pageIndex, createdId)
      : undefined
    let currentId = createdId
    agentSession.recordMutation({
      label: `Add ${input.kind} on page ${pageIndex + 1}`,
      undo: async () => {
        if (typeof runtime.removeAnnotation === "function") {
          await runtime.removeAnnotation(doc, pageIndex, currentId)
          await viewer.value?.refreshPage(pageIndex)
          await refreshDocumentMetadataLists()
        }
      },
      redo: async () => {
        if (savedRaw && typeof runtime.restoreRawAnnotation === "function") {
          const restored = await runtime.restoreRawAnnotation(doc, pageIndex, savedRaw)
          currentId = restored.id
        } else if (typeof runtime.createAnnotation === "function") {
          const recreated = await runtime.createAnnotation(doc, pageIndex, { ...input, id: currentId }, { author: props.annotationAuthor })
          currentId = recreated.id
        }
        await viewer.value?.refreshPage(pageIndex)
        await refreshDocumentMetadataLists()
      },
    })
    await viewer.value?.refreshPage(pageIndex)
    await refreshDocumentMetadataLists()
    return created
  } catch (error) {
    mutationError.value = error instanceof Error ? error.message : String(error)
    return undefined
  } finally {
    isMutating.value = false
  }
}

async function removeAnnotationById(pageIndex: number, annotationId: string): Promise<boolean> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc || typeof runtime.removeAnnotation !== "function") return false
  isMutating.value = true
  mutationError.value = ""
  try {
    const savedRaw = typeof runtime.getRawAnnotation === "function"
      ? await runtime.getRawAnnotation(doc, pageIndex, annotationId)
      : undefined
    const ok = await runtime.removeAnnotation(doc, pageIndex, annotationId)
    if (ok) {
      if (selectedAnnotationId.value === annotationId) selectedAnnotationId.value = null
      let currentId = annotationId
      if (savedRaw) {
        agentSession.recordMutation({
          label: `Delete annotation on page ${pageIndex + 1}`,
          undo: async () => {
            if (typeof runtime.restoreRawAnnotation === "function") {
              const restored = await runtime.restoreRawAnnotation(doc, pageIndex, savedRaw)
              currentId = restored.id
              await viewer.value?.refreshPage(pageIndex)
              await refreshDocumentMetadataLists()
            }
          },
          redo: async () => {
            if (typeof runtime.removeAnnotation === "function") {
              await runtime.removeAnnotation(doc, pageIndex, currentId)
              await viewer.value?.refreshPage(pageIndex)
              await refreshDocumentMetadataLists()
            }
          },
        })
      }
      await viewer.value?.refreshPage(pageIndex)
      await refreshDocumentMetadataLists()
    }
    return ok
  } catch (error) {
    mutationError.value = error instanceof Error ? error.message : String(error)
    return false
  } finally {
    isMutating.value = false
  }
}

async function deleteSelectedAnnotation(): Promise<void> {
  const id = selectedAnnotationId.value
  if (!id) return
  const target = annotationsList.value.find((item) => item.id === id)
  if (!target) return
  await removeAnnotationById(target.pageIndex, target.id)
}

async function updateFormField(
  field: PdfRenderAnnotation,
  value: PdfFormFieldValue,
): Promise<PdfRenderAnnotation | undefined> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc || typeof runtime.setFormFieldValue !== "function") return undefined
  isMutating.value = true
  mutationError.value = ""
  try {
    const prevValue: PdfFormFieldValue = field.fieldType === "checkbox"
      ? field.fieldValue === "Yes" || field.fieldValue === "true" || field.fieldValue === "On"
      : (field.fieldValue ?? "")
    const updated = await runtime.setFormFieldValue(doc, field.pageIndex, field.id, value)
    agentSession.recordMutation({
      label: `Edit field ${field.fieldName ?? field.id}`,
      undo: async () => {
        if (typeof runtime.setFormFieldValue === "function") {
          await runtime.setFormFieldValue(doc, field.pageIndex, field.id, prevValue)
          await viewer.value?.refreshPage(field.pageIndex)
          await refreshDocumentMetadataLists()
        }
      },
      redo: async () => {
        if (typeof runtime.setFormFieldValue === "function") {
          await runtime.setFormFieldValue(doc, field.pageIndex, field.id, value)
          await viewer.value?.refreshPage(field.pageIndex)
          await refreshDocumentMetadataLists()
        }
      },
    })
    await viewer.value?.refreshPage(field.pageIndex)
    await refreshDocumentMetadataLists()
    return updated
  } catch (error) {
    mutationError.value = error instanceof Error ? error.message : String(error)
    return undefined
  } finally {
    isMutating.value = false
  }
}

async function clearFormFieldValues(): Promise<void> {
  for (const field of formFieldsList.value) {
    if (field.readOnly) continue
    if (field.fieldType === "checkbox") {
      await updateFormField(field, false)
    } else if (field.fieldType === "text") {
      await updateFormField(field, "")
    }
  }
}

function handleUndo(): void {
  agentSession.undo()
}

function handleRedo(): void {
  agentSession.redo()
}

function handleSignatureConfirm(dataUrl: string | null): void {
  if (!dataUrl) return
  if (!savedSignatures.value.includes(dataUrl)) {
    savedSignatures.value = [...savedSignatures.value, dataUrl]
  }
  activeSignatureDataUrl.value = dataUrl
  draftSignatureDataUrl.value = null
  dialog.value = null
  activeTool.value = "signature"
}

function onOverlayPointerDown(
  event: PointerEvent,
  page: PdfRenderPageInfo | undefined,
  pageIndex: number,
  pageZoom: number,
  pageRotation: PdfRotation,
): void {
  if (!interactiveOverlayActive.value || !page || event.button !== 0) return
  const target = event.currentTarget as HTMLElement | null
  if (!target) return
  const bounds = target.getBoundingClientRect()
  const point = pdfDisplayPointToCanonical(
    page,
    { x: event.clientX - bounds.left, y: event.clientY - bounds.top },
    pageRotation,
    pageZoom,
  )
  target.setPointerCapture?.(event.pointerId)
  overlayDrag.value = {
    pointerId: event.pointerId,
    start: point,
    current: point,
    points: [point],
    page,
    pageIndex,
    zoom: pageZoom,
    rotation: pageRotation,
  }
}

function onOverlayPointerMove(event: PointerEvent): void {
  const drag = overlayDrag.value
  if (!drag || drag.pointerId !== event.pointerId) return
  const target = event.currentTarget as HTMLElement | null
  if (!target) return
  const bounds = target.getBoundingClientRect()
  const point = pdfDisplayPointToCanonical(
    drag.page,
    { x: event.clientX - bounds.left, y: event.clientY - bounds.top },
    drag.rotation,
    drag.zoom,
  )
  drag.current = point
  if (activeTool.value === "ink" || activeTool.value === "inkHighlighter") {
    drag.points.push(point)
  }
}

async function onOverlayPointerUp(event: PointerEvent): Promise<void> {
  const drag = overlayDrag.value
  if (!drag || drag.pointerId !== event.pointerId) return
  overlayDrag.value = null
  const tool = activeTool.value
  if (!tool) return

  const minX = Math.min(drag.start.x, drag.current.x)
  const minY = Math.min(drag.start.y, drag.current.y)
  const width = Math.abs(drag.current.x - drag.start.x)
  const height = Math.abs(drag.current.y - drag.start.y)
  const rect: PdfRenderRect = {
    x: minX,
    y: minY,
    width: Math.max(width, 24),
    height: Math.max(height, 16),
  }

  const selection = viewer.value?.getSelectionState()
  const selectedRects =
    selection?.kind === "text" && selection.range.pageIndex === drag.pageIndex && selection.rects.length
      ? selection.rects
      : undefined

  if (tool === "highlight" || tool === "underline" || tool === "strikeout" || tool === "squiggly") {
    const segs = selectedRects ?? [rect]
    await createAnnotationAt(drag.pageIndex, {
      kind: tool,
      rect: segs[0],
      segmentRects: segs,
    })
    viewer.value?.clearSelection()
    return
  }
  if (tool === "textComment") {
    await createAnnotationAt(drag.pageIndex, {
      kind: "text",
      rect: { x: drag.start.x, y: drag.start.y, width: 24, height: 24 },
      contents: m.value.pdf.editor.tools.stickyNote,
    })
    return
  }
  if (tool === "freeText" || tool === "freeTextCallout") {
    await createAnnotationAt(drag.pageIndex, {
      kind: "freeText",
      rect: { x: minX, y: minY, width: Math.max(width, 140), height: Math.max(height, 36) },
      contents: m.value.pdf.editor.tools.textBox,
    })
    return
  }
  if (tool === "square" || tool === "circle") {
    await createAnnotationAt(drag.pageIndex, {
      kind: tool,
      rect: { x: minX, y: minY, width: Math.max(width, 40), height: Math.max(height, 32) },
    })
    return
  }
  if (tool === "line" || tool === "lineArrow") {
    await createAnnotationAt(drag.pageIndex, {
      kind: tool,
      rect,
      start: drag.start,
      end: drag.current,
    })
    return
  }
  if (tool === "ink" || tool === "inkHighlighter") {
    if (drag.points.length < 2) return
    await createAnnotationAt(drag.pageIndex, {
      kind: "ink",
      rect,
      strokes: [drag.points],
      strokeWidth: tool === "inkHighlighter" ? 10 : 2,
      opacity: tool === "inkHighlighter" ? 0.35 : 1,
    })
    return
  }
  if (tool === "redact" || tool === "redactSelection" || tool === "redactArea") {
    const segs = selectedRects ?? [rect]
    await createAnnotationAt(drag.pageIndex, {
      kind: "redact",
      rect: segs[0],
      segmentRects: segs,
    })
    viewer.value?.clearSelection()
    return
  }
  if (tool === "regionSelect") {
    const hit = annotationsList.value.find((item) => {
      if (item.pageIndex !== drag.pageIndex || !item.rect) return false
      return (
        drag.start.x >= item.rect.x &&
        drag.start.x <= item.rect.x + item.rect.width &&
        drag.start.y >= item.rect.y &&
        drag.start.y <= item.rect.y + item.rect.height
      )
    })
    if (hit) {
      selectedAnnotationId.value = hit.id
      rightPanel.value = "properties"
    } else {
      await createAnnotationAt(drag.pageIndex, {
        kind: "highlight",
        rect,
        segmentRects: [rect],
        color: markerColor.value,
      })
    }
    return
  }
  if (tool === "signature" || tool === "initials" || tool === "stamp") {
    const sigUrl = activeSignatureDataUrl.value
    if (!sigUrl && (tool === "signature" || tool === "initials")) {
      dialog.value = "signature"
      return
    }
    if (sigUrl) {
      const { bytes, mimeType } = await dataUrlToBytes(sigUrl)
      await createAnnotationAt(drag.pageIndex, {
        kind: "stamp",
        rect: { x: minX, y: minY, width: Math.max(width, 140), height: Math.max(height, 56) },
        imageBytes: bytes,
        mimeType,
      })
    } else {
      await createAnnotationAt(drag.pageIndex, {
        kind: "stamp",
        rect: { x: minX, y: minY, width: Math.max(width, 120), height: Math.max(height, 44) },
      })
    }
  }
}

function selectedAnnotationStyle(
  page: PdfRenderPageInfo | undefined,
  pageIndex: number,
  pageZoom: number,
  pageRotation: PdfRotation,
): Record<string, string> | null {
  const sel = selectedAnnotation.value
  if (!sel || !page || sel.pageIndex !== pageIndex || !sel.rect) return null
  const display = pdfCanonicalRectToDisplay(page, sel.rect, pageRotation, pageZoom)
  return {
    left: `${display.x}px`,
    top: `${display.y}px`,
    width: `${Math.max(48, display.width)}px`,
    height: `${Math.max(24, display.height)}px`,
  }
}

const selectionActions = computed<OfficeSelectionActionItem[]>(() => [
  { id: "hl", label: m.value.common.chrome.selHighlight, icon: "highlighter" },
  { id: "comment", label: m.value.common.chrome.selComment, icon: "message-square-plus" },
  { id: "redact", label: m.value.common.chrome.selRedact, icon: "eye-off" },
  { id: "copy-ref", label: m.value.common.chrome.selCopyRef, icon: "copy" },
  { id: "delete", label: m.value.common.chrome.selDelete, icon: "trash", danger: true },
  { id: "cancel", label: m.value.common.chrome.selCancel, icon: "x" },
])

async function onSelectionAction(actionId: string): Promise<void> {
  const sel = selectedAnnotation.value
  if (actionId === "cancel") {
    selectedAnnotationId.value = null
    return
  }
  if (!sel) return
  if (actionId === "comment") {
    rightPanel.value = "comments"
    return
  }
  if (actionId === "delete") {
    await deleteSelectedAnnotation()
    return
  }
  if (actionId === "hl" && sel.rect) {
    await createAnnotationAt(sel.pageIndex, {
      kind: "highlight",
      rect: sel.rect,
      segmentRects: [sel.rect],
    })
    return
  }
  if (actionId === "redact" && sel.rect) {
    await createAnnotationAt(sel.pageIndex, {
      kind: "redact",
      rect: sel.rect,
      segmentRects: [sel.rect],
    })
    rightPanel.value = "redactions"
    return
  }
  if (actionId === "copy-ref") {
    const label = `${displayFileName.value} · ${ui.value.toolbar.page} ${sel.pageIndex + 1} · ${sel.subtype ?? sel.kind}${sel.contents ? `: ${sel.contents}` : ""}`
    try {
      await navigator.clipboard?.writeText(label)
    } catch {
      // Clipboard may be unavailable in non-secure contexts.
    }
  }
}

const overlayPreviewStyle = computed<Record<string, string> | null>(() => {
  const drag = overlayDrag.value
  if (!drag || activeTool.value === "ink" || activeTool.value === "inkHighlighter") return null
  const left = Math.min(drag.start.x, drag.current.x) * drag.zoom
  const top = Math.min(drag.start.y, drag.current.y) * drag.zoom
  const width = Math.max(2, Math.abs(drag.current.x - drag.start.x) * drag.zoom)
  const height = Math.max(2, Math.abs(drag.current.y - drag.start.y) * drag.zoom)
  return {
    left: `${left}px`,
    top: `${top}px`,
    width: `${width}px`,
    height: `${height}px`,
  }
})

const overlayInkPath = computed<string>(() => {
  const drag = overlayDrag.value
  if (!drag || (activeTool.value !== "ink" && activeTool.value !== "inkHighlighter")) return ""
  if (drag.points.length < 2) return ""
  return drag.points
    .map((p, idx) => `${idx === 0 ? "M" : "L"}${(p.x * drag.zoom).toFixed(1)},${(p.y * drag.zoom).toFixed(1)}`)
    .join(" ")
})

const pageEditing = ref(false)
const pageInputRef = ref<HTMLInputElement | null>(null)
const zoomMenuOpen = ref(false)
const zoomSelection = ref<string>("fit-width")
const zoomPopupStyle = ref<Record<string, string>>({})
const searchPopupStyle = ref<Record<string, string>>({})
const morePopupStyle = ref<Record<string, string>>({})
const zoomRoot = ref<HTMLElement | null>(null)
const zoomPopup = ref<HTMLElement | null>(null)
const searchPopup = ref<HTMLElement | null>(null)
const searchInput = ref<HTMLInputElement | null>(null)
const morePopup = ref<HTMLElement | null>(null)
const metadata = ref({
  title: "",
  author: "",
  subject: "",
  keywords: "",
  creator: "",
  producer: "",
})

const resolvedUrlPolicy = computed(() => {
  if (props.urlPolicy) return props.urlPolicy
  if (typeof window === "undefined") return undefined
  return {
    baseUrl: window.location.href,
    allowRelativeUrl: true,
    allowedProtocols: [window.location.protocol],
    allowedOrigins: [window.location.origin],
  }
})

const compact = computed(() => rootWidth.value > 0 && rootWidth.value <= 640)
const isTablet = computed(() => rootWidth.value > 640 && rootWidth.value <= 960)
const controlsDisabled = computed(() => pageCount.value < 1)
const zoomPercent = computed(() => Math.round(zoom.value * 100))
const canZoomOut = computed(() => !controlsDisabled.value && zoom.value > 0.1)
const canZoomIn = computed(() => !controlsDisabled.value && zoom.value < 8)
const pageInput = ref("1")
const thumbnailUrls = computed<Record<number, string>>(
  () => (viewer.value?.thumbnailUrls as Record<number, string> | undefined) ?? {},
)
const pageEditAria = computed(() => ui.value.toolbar.editPageAria.replace("{page}", String(activePage.value)))

const zoomPresets = [0.25, 0.5, 0.75, 1, 1.25, 1.5, 2, 3, 4]
const zoomOptions = computed(() => {
  const options: { value: string; label: string }[] = [
    { value: "fit-page", label: ui.value.toolbar.fitPage },
    { value: "fit-width", label: ui.value.toolbar.fitWidth },
    { value: "automatic", label: ui.value.toolbar.automatic },
  ]
  const rounded = Math.round(zoom.value * 100) / 100
  const presets = zoomPresets.includes(rounded)
    ? zoomPresets
    : [...zoomPresets, rounded].sort((left, right) => left - right)
  for (const preset of presets) {
    options.push({ value: String(preset), label: `${Math.round(preset * 100)}%` })
  }
  return options
})

const layoutOptions = computed<{ id: PdfPageLayout; label: string; icon: string }[]>(() => [
  { id: "single", label: m.value.pdf.viewer.pageLayoutSingle, icon: "file-text" },
  { id: "continuous", label: m.value.pdf.viewer.pageLayoutContinuous, icon: "layers" },
  { id: "spread", label: m.value.pdf.viewer.pageLayoutSpread, icon: "columns-2" },
])

const statusBarViewModes = computed<OfficeStatusViewMode[]>(() =>
  layoutOptions.value.map((opt) => ({
    id: opt.id,
    label: opt.label,
    icon: opt.icon,
  })),
)

const inspectorPresentation = computed<OfficeInspectorPresentation>(() => {
  if (compact.value) return "bottom-sheet"
  if (isTablet.value) return "overlay-right"
  return "docked"
})

const inspectorScopeLabel = computed(() =>
  selectedAnnotation.value
    ? `${displayFileName.value} · ${ui.value.toolbar.page} ${selectedAnnotation.value.pageIndex + 1} · ${selectedAnnotation.value.subtype ?? selectedAnnotation.value.kind}`
    : `${displayFileName.value} · ${ui.value.toolbar.page} ${activePage.value}`,
)

const inspectorActiveTab = computed<"properties" | "comments">(() =>
  rightPanel.value === "comments" ? "comments" : "properties",
)

const activePageDimensions = computed(() => {
  const sel = selectedAnnotation.value
  if (sel?.rect) {
    return {
      width: Math.round(sel.rect.width),
      height: Math.round(sel.rect.height),
      page: sel.pageIndex + 1,
      isSelection: true,
    }
  }
  const page = viewer.value?.getRenderDocument()?.pages[activePage.value - 1]
  if (page) {
    return {
      width: Math.round(page.width),
      height: Math.round(page.height),
      page: activePage.value,
      isSelection: false,
    }
  }
  return {
    width: 595,
    height: 842,
    page: activePage.value,
    isSelection: false,
  }
})

const statusLeftItems = computed<string[]>(() => {
  const items: string[] = []
  if (pageCount.value > 0) {
    items.push(
      formatOfficeMessage(m.value.pdf.refine.pageIndicator, {
        current: activePage.value,
        total: pageCount.value,
      }),
    )
  }
  items.push(m.value.pdf.refine.pdfiumNative)
  if (appliedRedactions.value > 0) {
    items.push(ui.value.badge.pending.replace("{count}", String(appliedRedactions.value)))
  } else {
    items.push(statusNote.value || m.value.pdf.refine.ready)
  }
  return items
})

const statusBadgeText = computed(() => {
  if (mutationError.value) return m.value.pdf.refine.error
  if (documentState.value === "loading") return m.value.pdf.refine.loading
  return m.value.pdf.refine.incrementalSave
})

const statusBarText = computed(() => {
  if (documentState.value === "loading") return m.value.pdf.viewer.opening
  if (mutationError.value) return undefined
  if (isMutating.value) return m.value.common.loading
  return undefined
})

const navTabs = computed<OfficeNavTab[]>(() => [
  { id: "thumbnails", label: m.value.common.chrome.navPages, icon: "gallery-thumbnails" },
  { id: "outline", label: m.value.common.chrome.navOutline, icon: "list-tree" },
  {
    id: "annotations",
    label: m.value.common.chrome.navAnnotations,
    icon: "message-square",
    badge: annotationsList.value.length || undefined,
  },
])

const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  {
    id: "properties",
    label: m.value.common.chrome.inspectorProperties,
    icon: "sliders",
  },
  {
    id: "comments",
    label: m.value.common.chrome.navAnnotations,
    icon: "message-square",
    badge: annotationsList.value.length + pendingProposals.value.length || undefined,
  },
])

function toolLabel(tool: { labelKey: string; hintKey?: string }): string {
  return tool.hintKey ? `${t(tool.labelKey)} · ${t(tool.hintKey)}` : t(tool.labelKey)
}

function toRibbonToolItem(
  tool: { id: string; labelKey: string; hintKey?: string; icon: string },
  size: "sm" | "lg" = "sm",
): OfficeRibbonItem {
  return {
    id: tool.id,
    label: t(tool.labelKey),
    ariaLabel: toolLabel(tool),
    icon: tool.icon,
    size,
    active: activeTool.value === tool.id,
    pressed: activeTool.value === tool.id,
    disabled: controlsDisabled.value || !resolvedFeatures.value.annotate,
  }
}

const ribbonTabs = computed<OfficeRibbonTab[]>(() => {
  const selectItem: OfficeRibbonItem = {
    id: "select",
    label: ui.value.tools.select,
    ariaLabel: ui.value.tools.select,
    icon: "cursor-arrow",
    size: "lg",
    active: activeTool.value === null,
    pressed: activeTool.value === null,
  }

  const annotateGroups: OfficeRibbonGroup[] = [
    {
      id: "mark",
      label: m.value.pdf.refine.groupMarkup,
      items: [
        {
          id: "highlight",
          label: ui.value.tools.highlight,
          ariaLabel: toolLabel(annotationGroups[0].tools[0]),
          icon: "highlighter",
          size: "lg",
          active: activeTool.value === "highlight",
          pressed: activeTool.value === "highlight",
          disabled: controlsDisabled.value || !resolvedFeatures.value.annotate,
        },
        {
          id: "ink",
          label: ui.value.tools.pen,
          ariaLabel: toolLabel(annotationGroups[1].tools[0]),
          icon: "pen",
          size: "lg",
          active: activeTool.value === "ink",
          pressed: activeTool.value === "ink",
          disabled: controlsDisabled.value || !resolvedFeatures.value.annotate,
        },
        {
          id: "textComment",
          label: m.value.pdf.refine.note,
          ariaLabel: toolLabel(annotationGroups[2].tools[2]),
          icon: "sticky-note",
          size: "lg",
          active: activeTool.value === "textComment",
          pressed: activeTool.value === "textComment",
          disabled: controlsDisabled.value || !resolvedFeatures.value.annotate,
        },
        {
          id: "stamps",
          label: m.value.pdf.refine.stamp,
          ariaLabel: ui.value.tools.rubberStamps,
          icon: "rubber-stamp",
          size: "lg",
          active: rightPanel.value === "stamps",
          pressed: rightPanel.value === "stamps",
          disabled: controlsDisabled.value || !resolvedFeatures.value.stamps,
        },
        {
          id: "signature",
          label: m.value.pdf.refine.sign,
          ariaLabel: ui.value.tools.signature,
          icon: "signature",
          size: "lg",
          active: activeTool.value === "signature" || rightPanel.value === "signatures",
          pressed: activeTool.value === "signature" || rightPanel.value === "signatures",
          disabled: controlsDisabled.value || !resolvedFeatures.value.sign,
        },
      ],
    },
    {
      id: "forms-q",
      label: m.value.pdf.refine.groupSecurityForms,
      items: [
        {
          id: "redact",
          label: m.value.pdf.refine.redact,
          ariaLabel: ui.value.tools.redact,
          icon: "shield",
          size: "lg",
          active: activeTool.value === "redact",
          pressed: activeTool.value === "redact",
          disabled: controlsDisabled.value || !resolvedFeatures.value.redact,
        },
        {
          id: "freeText",
          label: ui.value.tools.textBox,
          ariaLabel: toolLabel(annotationGroups[2].tools[0]),
          icon: "text-cursor-input",
          size: "lg",
          active: activeTool.value === "freeText",
          pressed: activeTool.value === "freeText",
          disabled: controlsDisabled.value || !resolvedFeatures.value.annotate,
        },
        {
          id: "regionSelect",
          label: m.value.pdf.refine.regionSelect,
          ariaLabel: m.value.pdf.refine.regionSelect,
          icon: "square",
          size: "lg",
          active: activeTool.value === "regionSelect",
          pressed: activeTool.value === "regionSelect",
          disabled: controlsDisabled.value,
        },
      ],
    },
    {
      id: "export-q",
      label: m.value.pdf.refine.groupPageExport,
      items: [
        {
          id: "rotate-cw",
          label: m.value.pdf.refine.rotate,
          ariaLabel: ui.value.toolbar.rotateClockwise,
          icon: "rotate-cw",
          size: "lg",
          disabled: controlsDisabled.value,
        },
        {
          id: "print",
          label: m.value.pdf.refine.print,
          ariaLabel: ui.value.menu.print,
          icon: "printer",
          size: "lg",
          disabled: controlsDisabled.value || !resolvedFeatures.value.print,
        },
        {
          id: "save",
          label: m.value.pdf.refine.export,
          ariaLabel: ui.value.toolbar.download,
          icon: "download",
          size: "lg",
          disabled: controlsDisabled.value,
        },
      ],
    },
  ]

  const editGroups: OfficeRibbonGroup[] = [
    {
      id: "edit-select",
      label: ui.value.tools.select,
      items: [selectItem],
    },
    {
      id: "edit-markup",
      label: m.value.common.chrome.groupTools,
      rows: [
        [
          toRibbonToolItem(annotationGroups[0].tools[1], "sm"),
          toRibbonToolItem(annotationGroups[0].tools[2], "sm"),
        ],
        [
          toRibbonToolItem(annotationGroups[0].tools[3], "sm"),
          toRibbonToolItem(annotationGroups[1].tools[1], "sm"),
        ],
      ],
    },
    {
      id: "edit-text",
      label: ui.value.tools.textBox,
      rows: [
        [
          toRibbonToolItem(annotationGroups[2].tools[1], "sm"),
          toRibbonToolItem(annotationGroups[4].tools[2], "sm"),
        ],
        [
          toRibbonToolItem(annotationGroups[4].tools[3], "sm"),
          toRibbonToolItem(annotationGroups[4].tools[1], "sm"),
        ],
      ],
    },
    {
      id: "edit-shapes",
      label: ui.value.tools.rectangle,
      rows: [
        annotationGroups[3].tools.slice(0, 3).map((tool) => toRibbonToolItem(tool, "sm")),
        annotationGroups[3].tools.slice(3, 6).map((tool) => toRibbonToolItem(tool, "sm")),
      ],
    },
    {
      id: "edit-insert",
      label: m.value.common.chrome.groupReview,
      items: [
        toRibbonToolItem(annotationGroups[4].tools[0], "lg"),
        {
          id: "delete-selected",
          label: ui.value.tools.deleteSelected,
          ariaLabel: ui.value.tools.deleteSelected,
          icon: "trash",
          size: "lg",
          variant: "danger",
          disabled: controlsDisabled.value || !selectedAnnotationId.value,
        },
      ],
      rows: [
        [
          {
            id: "comments",
            label: ui.value.tools.comments,
            ariaLabel: ui.value.tools.comments,
            icon: "message-square-plus",
            size: "sm",
            testId: "pdf-editor-comments",
            active: rightPanel.value === "comments",
            pressed: rightPanel.value === "comments",
          },
        ],
        [
          {
            id: "properties",
            label: ui.value.tools.properties,
            ariaLabel: ui.value.tools.properties,
            icon: "sliders",
            size: "sm",
            active: rightPanel.value === "properties",
            pressed: rightPanel.value === "properties",
          },
        ],
      ],
    },
  ]

  const homeTools: OfficeRibbonItem[] = [
    selectItem,
    {
      id: "hand",
      label: ui.value.tools.handTool,
      ariaLabel: ui.value.tools.handTool,
      icon: "hand",
      size: "lg",
      active: activeTool.value === "hand",
      pressed: activeTool.value === "hand",
    },
    {
      id: "search",
      label: ui.value.toolbar.search,
      ariaLabel: ui.value.toolbar.search,
      icon: "search",
      size: "lg",
      shortcut: "Ctrl+F",
      active: searchOpen.value,
      pressed: searchOpen.value,
      disabled: controlsDisabled.value,
    },
    {
      id: "rotate-cw",
      label: m.value.pdf.refine.rotate,
      ariaLabel: ui.value.toolbar.rotateClockwise,
      icon: "rotate-cw",
      size: "lg",
      disabled: controlsDisabled.value,
    },
    {
      id: "zoomArea",
      label: ui.value.tools.zoomToArea,
      ariaLabel: ui.value.tools.zoomToArea,
      icon: "zoom-in",
      size: "lg",
      active: activeTool.value === "zoomArea",
      pressed: activeTool.value === "zoomArea",
    },
    ...(resolvedFeatures.value.capture
      ? [{
          id: "capture",
          label: ui.value.tools.captureArea,
          ariaLabel: ui.value.tools.captureArea,
          icon: "camera",
          size: "lg" as const,
          active: activeTool.value === "capture",
          pressed: activeTool.value === "capture",
        }]
      : []),
  ]

  const formsGroups: OfficeRibbonGroup[] = [
    {
      id: "forms-mode",
      slotName: "group-forms-mode",
      label: ui.value.panels.forms,
      items: [
        selectItem,
        {
          id: "forms-fill",
          label: ui.value.panels.fill,
          ariaLabel: ui.value.panels.fill,
          icon: "edit",
          active: !formDesignMode.value,
        },
        {
          id: "forms-design",
          label: ui.value.panels.design,
          ariaLabel: ui.value.panels.design,
          icon: "sliders",
          active: formDesignMode.value,
        },
      ],
    },
    ...(formDesignMode.value
      ? [{
          id: "forms-fields",
          label: ui.value.panels.formFields,
          items: [
            { id: "formTextField", label: ui.value.tools.textField, ariaLabel: ui.value.tools.textField, icon: "text-cursor-input", size: "lg" as const, active: activeTool.value === "formTextField" },
            { id: "formCheckbox", label: ui.value.tools.checkbox, ariaLabel: ui.value.tools.checkbox, icon: "checkbox", size: "lg" as const, active: activeTool.value === "formCheckbox" },
            { id: "formRadioButton", label: ui.value.tools.radioButton, ariaLabel: ui.value.tools.radioButton, icon: "circle-dot", size: "lg" as const, active: activeTool.value === "formRadioButton" },
            { id: "formCombobox", label: ui.value.tools.combobox, ariaLabel: ui.value.tools.combobox, icon: "chevrons-up-down", size: "lg" as const, active: activeTool.value === "formCombobox" },
            { id: "formListbox", label: ui.value.tools.listbox, ariaLabel: ui.value.tools.listbox, icon: "list", size: "lg" as const, active: activeTool.value === "formListbox" },
          ],
        }]
      : []),
    {
      id: "forms-review",
      label: m.value.common.chrome.groupReview,
      items: [
        {
          id: "delete-selected",
          label: ui.value.tools.deleteSelected,
          ariaLabel: ui.value.tools.deleteSelected,
          icon: "trash",
          size: "lg",
          variant: "danger",
          disabled: controlsDisabled.value || !selectedAnnotationId.value,
        },
        {
          id: "forms-panel",
          label: ui.value.panels.formFields,
          ariaLabel: ui.value.panels.formFields,
          icon: "text-cursor-input",
          size: "lg",
          active: rightPanel.value === "forms",
        },
        {
          id: "properties",
          label: ui.value.tools.properties,
          ariaLabel: ui.value.tools.properties,
          icon: "sliders",
          size: "lg",
          active: rightPanel.value === "properties",
        },
      ],
    },
  ]

  return [
    {
      id: "home",
      label: m.value.common.chrome.tabHome,
      groups: [
        {
          id: "home-tools",
          label: m.value.common.chrome.groupNavigation,
          items: homeTools,
        },
        {
          id: "view-layout",
          slotName: "group-view-layout",
          label: ui.value.menu.pageLayout,
          items: layoutOptions.value.map((opt) => ({
            id: `layout:${opt.id}`,
            label: opt.label,
            ariaLabel: opt.label,
            icon: opt.icon,
            active: pageLayout.value === opt.id,
          })),
        },
      ],
    },
    {
      id: "annotate",
      label: m.value.common.chrome.tabAnnotate,
      groups: annotateGroups,
    },
    {
      id: "edit",
      label: m.value.pdf.refine.tabEdit,
      groups: editGroups,
    },
    {
      id: "forms",
      label: m.value.common.chrome.tabForms,
      groups: formsGroups,
    },
    {
      id: "redact",
      label: m.value.common.chrome.tabRedact,
      groups: [
        {
          id: "redact-tools",
          label: t(modes[4].labelKey),
          items: [
            selectItem,
            {
              id: "redact",
              label: ui.value.tools.redact,
              ariaLabel: ui.value.tools.redact,
              icon: "eye-off",
              size: "lg",
              active: activeTool.value === "redact",
              pressed: activeTool.value === "redact",
            },
            {
              id: "redactSelection",
              label: ui.value.tools.markText,
              ariaLabel: ui.value.tools.markText,
              icon: "strikethrough",
              size: "lg",
              active: activeTool.value === "redactSelection",
              pressed: activeTool.value === "redactSelection",
            },
            {
              id: "redactArea",
              label: ui.value.tools.markArea,
              ariaLabel: ui.value.tools.markArea,
              icon: "text-cursor",
              size: "lg",
              active: activeTool.value === "redactArea",
              pressed: activeTool.value === "redactArea",
            },
          ],
        },
        {
          id: "redact-apply",
          slotName: "group-redact-apply",
          label: ui.value.panels.redactions,
          items: [
            {
              id: "apply-redactions",
              label: ui.value.badge.applyAll,
              icon: "check",
              disabled: appliedRedactions.value === 0 || isMutating.value,
            },
            {
              id: "clear-redactions",
              label: ui.value.badge.clear,
              icon: "x",
              disabled: appliedRedactions.value === 0 || isMutating.value,
            },
          ],
        },
      ],
    },
    {
      id: "page",
      label: m.value.common.chrome.tabPage,
      groups: [
        {
          id: "page-organize",
          label: ui.value.panels.organize,
          items: [
            {
              id: "rotate-ccw",
              label: m.value.pdf.refine.rotateLeft,
              ariaLabel: ui.value.toolbar.rotateCounterclockwise,
              icon: "rotate-ccw",
              size: "lg",
              disabled: controlsDisabled.value,
            },
            {
              id: "rotate-cw",
              label: m.value.pdf.refine.rotateRight,
              ariaLabel: ui.value.toolbar.rotateClockwise,
              icon: "rotate-cw",
              size: "lg",
              disabled: controlsDisabled.value,
            },
            {
              id: "flatten",
              label: m.value.pdf.refine.flatten,
              ariaLabel: ui.value.menu.flattenAnnotations,
              icon: "layers",
              size: "lg",
              disabled: controlsDisabled.value,
            },
          ],
        },
        {
          id: "page-output",
          label: m.value.pdf.refine.groupFileOutput,
          items: [
            ...(props.showUpload
              ? [{
                  id: "open-pdf",
                  label: m.value.pdf.refine.open,
                  ariaLabel: ui.value.menu.openPdf,
                  icon: "upload",
                  size: "lg" as const,
                }]
              : []),
            {
              id: "print",
              label: m.value.pdf.refine.print,
              ariaLabel: ui.value.menu.print,
              icon: "printer",
              size: "lg",
              disabled: controlsDisabled.value || !resolvedFeatures.value.print,
            },
            {
              id: "save",
              label: m.value.pdf.refine.export,
              ariaLabel: ui.value.toolbar.download,
              icon: "download",
              size: "lg",
              disabled: controlsDisabled.value,
            },
            {
              id: "doc-properties",
              label: ui.value.tools.properties,
              ariaLabel: ui.value.menu.documentProperties,
              icon: "info",
              size: "lg",
              disabled: controlsDisabled.value,
            },
            {
              id: "shortcuts",
              label: m.value.pdf.refine.shortcuts,
              ariaLabel: ui.value.menu.keyboardShortcuts,
              icon: "keyboard",
              size: "lg",
            },
          ],
        },
      ],
    },
  ]
})

function onRibbonCommand(id: string): void {
  if (id === "undo") {
    handleUndo()
    return
  }
  if (id === "redo") {
    handleRedo()
    return
  }
  if (id === "save") {
    void download()
    return
  }
  if (id === "print") {
    print()
    return
  }
  if (id === "search") {
    toggleSearch()
    return
  }
  if (id === "rotate-cw") {
    viewer.value?.rotateBy(1)
    statusNote.value = m.value.pdf.refine.rotatedCw
    return
  }
  if (id === "rotate-ccw") {
    viewer.value?.rotateBy(-1)
    statusNote.value = m.value.pdf.refine.rotatedCcw
    return
  }
  if (id === "flatten") {
    void flattenCurrentPage()
    return
  }
  if (id === "open-pdf") {
    uploadInput.value?.click()
    return
  }
  if (id === "doc-properties") {
    dialog.value = "properties"
    return
  }
  if (id === "shortcuts") {
    dialog.value = "shortcuts"
    return
  }
  if (id === "signature") {
    rightPanel.value = "signatures"
    if (!activeSignatureDataUrl.value) {
      dialog.value = "signature"
    } else {
      toggleTool("signature")
    }
    return
  }
  if (id === "select") {
    activeTool.value = null
    return
  }
  if (id === "stamps") {
    toggleRightPanel("stamps")
    return
  }
  if (id === "delete-selected") {
    void deleteSelectedAnnotation()
    return
  }
  if (id === "comments") {
    toggleRightPanel("comments")
    return
  }
  if (id === "properties") {
    toggleRightPanel("properties")
    return
  }
  if (id === "signatures") {
    toggleRightPanel("signatures")
    return
  }
  if (id === "forms-panel") {
    toggleRightPanel("forms")
    return
  }
  if (id === "forms-fill") {
    setFormDesignMode(false)
    return
  }
  if (id === "forms-design") {
    setFormDesignMode(true)
    return
  }
  if (id === "apply-redactions") {
    void applyRedactions()
    return
  }
  if (id === "clear-redactions") {
    void clearPendingRedactions()
    return
  }
  if (id.startsWith("layout:")) {
    pageLayout.value = id.slice("layout:".length) as PdfPageLayout
    return
  }
  toggleTool(id)
}

let uploadedObjectUrl: string | undefined

function revokeUploadedObjectUrl(): void {
  if (!uploadedObjectUrl) return
  const url = uploadedObjectUrl
  uploadedObjectUrl = undefined
  try {
    URL.revokeObjectURL(url)
  } catch {
    // Best-effort revocation.
  }
}

watch(
  () => props.src,
  (next) => {
    revokeUploadedObjectUrl()
    source.value = next ? { kind: "url", url: next } : undefined
    documentState.value = next ? "loading" : "ready"
  },
)

watch(
  () => props.defaultMode,
  (next) => {
    mode.value = next
    activeRibbonTab.value = next === "view"
      ? "home"
      : next === "forms"
        ? "forms"
        : next === "redact"
          ? "redact"
          : "annotate"
  },
)

watch(activePage, (page) => { pageInput.value = String(page) })

function applyDefaultPanelsForWidth(width: number): void {
  if (!(width > 0)) return
  const bp: "desktop" | "tablet" | "mobile" = width <= 640 ? "mobile" : width <= 960 ? "tablet" : "desktop"
  if (bp === lastBreakpoint) return
  lastBreakpoint = bp
  if (bp === "desktop") {
    if (leftPanel.value === null) leftPanel.value = "thumbnails"
    if (rightPanel.value === null) rightPanel.value = "properties"
  } else {
    leftPanel.value = null
    rightPanel.value = null
  }
}

let resizeObserver: ResizeObserver | undefined

onMounted(() => {
  if (typeof document !== "undefined") {
    document.addEventListener("keydown", onDocumentKeydown)
  }
  const element = rootRef.value
  if (!element) return
  const initialWidth = element.clientWidth || (typeof window !== "undefined" && window.innerWidth > 0 ? window.innerWidth : 0)
  rootWidth.value = initialWidth
  applyDefaultPanelsForWidth(initialWidth)
  if (typeof ResizeObserver === "function") {
    resizeObserver = new ResizeObserver((entries) => {
      const entry = entries[0]
      if (!entry) return
      rootWidth.value = entry.contentRect.width
      applyDefaultPanelsForWidth(entry.contentRect.width)
    })
    resizeObserver.observe(element)
  }
  document.addEventListener("pointerdown", onDocumentPointerDown)
})

onBeforeUnmount(() => {
  revokeUploadedObjectUrl()
  searchGeneration++
  searchAbort?.abort()
  searchAbort = undefined
  resizeObserver?.disconnect()
  resizeObserver = undefined
  if (typeof document !== "undefined") {
    document.removeEventListener("keydown", onDocumentKeydown)
    document.removeEventListener("pointerdown", onDocumentPointerDown)
  }
})

function onDocumentKeydown(event: KeyboardEvent): void {
  if (event.key !== "Escape") return
  if (dialog.value !== null) {
    event.preventDefault()
    dialog.value = null
    return
  }
  if (searchOpen.value) {
    event.preventDefault()
    closeSearch()
    return
  }
  if (moreOpen.value) {
    event.preventDefault()
    moreOpen.value = false
    return
  }
  if (zoomMenuOpen.value) {
    event.preventDefault()
    zoomMenuOpen.value = false
  }
}

function onDocumentPointerDown(event: PointerEvent): void {
  const target = event.target as Node | null
  if (moreOpen.value && moreRoot.value && target && !moreRoot.value.contains(target)
    && !morePopup.value?.contains(target)) {
    moreOpen.value = false
  }
  if (searchOpen.value && searchRoot.value && target && !searchRoot.value.contains(target)
    && !searchPopup.value?.contains(target)) {
    searchOpen.value = false
  }
  if (zoomMenuOpen.value && zoomRoot.value && target && !zoomRoot.value.contains(target)
    && !zoomPopup.value?.contains(target)) {
    zoomMenuOpen.value = false
  }
}

function onRibbonTabChange(tabId: string): void {
  const nextTab = tabId as PdfRibbonTabId
  activeRibbonTab.value = nextTab
  if (nextTab === "home" || nextTab === "page") {
    setMode("view")
  } else if (nextTab === "annotate" || nextTab === "edit") {
    setMode("annotate")
  } else if (nextTab === "forms") {
    setMode("forms")
  } else if (nextTab === "redact") {
    setMode("redact")
  }
}

function setMode(next: PdfEditorMode): void {
  if (mode.value === next) return
  mode.value = next
  activeTool.value = null
  if (next === "annotate") {
    if (rightPanel.value !== "comments") rightPanel.value = "properties"
  } else if (next === "sign") rightPanel.value = "signatures"
  else if (next === "forms") rightPanel.value = "forms"
  else if (next === "redact") rightPanel.value = "redactions"
  emit("mode-change", next)
}

function toggleLeftPanel(panel: PdfEditorLeftPanel): void {
  leftPanel.value = leftPanel.value === panel ? null : panel
}

function toggleRightPanel(panel: PdfEditorRightPanel): void {
  rightPanel.value = rightPanel.value === panel ? null : panel
}

function toggleTool(toolId: string): void {
  activeTool.value = activeTool.value === toolId ? null : toolId
}

function setFormDesignMode(value: boolean): void {
  formDesignMode.value = value
  if (!value) activeTool.value = null
}

function onOutlineActivate(item: PdfOutlineItem): void {
  if (item.pageIndex !== undefined) {
    viewer.value?.setActivePage(item.pageIndex + 1)
  }
}

function commitPage(): void {
  const parsed = Number.parseInt(pageInput.value, 10)
  if (!Number.isInteger(parsed) || pageCount.value < 1) {
    pageInput.value = String(activePage.value)
    return
  }
  const next = Math.min(Math.max(parsed, 1), pageCount.value)
  pageInput.value = String(next)
  viewer.value?.setActivePage(next)
}

function startPageEdit(): void {
  if (controlsDisabled.value) return
  pageInput.value = String(activePage.value)
  pageEditing.value = true
  void nextTick(() => {
    pageInputRef.value?.focus()
    pageInputRef.value?.select()
  })
}

function finishPageEdit(): void {
  pageEditing.value = false
}

function stepZoom(direction: -1 | 1): void {
  if (controlsDisabled.value) return
  const current = zoom.value
  const next = direction < 0
    ? [...zoomPresets].reverse().find((preset) => preset < current - 0.001)
    : zoomPresets.find((preset) => preset > current + 0.001)
  if (next !== undefined) viewer.value?.setZoom(next)
}

function selectZoom(value: string): void {
  zoomSelection.value = value
  zoomMenuOpen.value = false
  if (value === "fit-width" || value === "fit-page") {
    viewer.value?.setFitMode(value)
    return
  }
  if (value === "automatic") {
    viewer.value?.setFitMode("fit-width")
    return
  }
  const numeric = Number(value)
  if (Number.isFinite(numeric)) viewer.value?.setZoom(numeric)
}

function popupPosition(element: HTMLElement | null, width: number): Record<string, string> {
  if (!element) {
    return {
      position: "fixed",
      top: "124px",
      right: "24px",
      width: `${width}px`,
    }
  }
  const rect = element.getBoundingClientRect()
  const left = Math.max(6, Math.min(rect.right - width, window.innerWidth - width - 6))
  return {
    position: "fixed",
    top: `${Math.round(rect.bottom + 4)}px`,
    left: `${Math.round(left)}px`,
    width: `${width}px`,
  }
}

function toggleSearch(): void {
  if (!searchOpen.value) {
    searchPopupStyle.value = popupPosition(searchRoot.value, 288)
    moreOpen.value = false
    zoomMenuOpen.value = false
  }
  searchOpen.value = !searchOpen.value
  if (searchOpen.value) {
    void nextTick(() => searchInput.value?.focus())
  }
}

function toggleMore(): void {
  if (!moreOpen.value) {
    morePopupStyle.value = popupPosition(moreRoot.value, 240)
    searchOpen.value = false
    zoomMenuOpen.value = false
  }
  moreOpen.value = !moreOpen.value
}

function toggleZoomMenu(): void {
  if (!controlsDisabled.value && !zoomMenuOpen.value) {
    const width = compact.value ? 134 : 124
    const rect = zoomRoot.value?.getBoundingClientRect()
    zoomPopupStyle.value = rect
      ? {
          position: "fixed",
          top: `${Math.round(rect.bottom + 4)}px`,
          left: `${Math.round(rect.left)}px`,
          width: `${width}px`,
        }
      : {}
    searchOpen.value = false
    moreOpen.value = false
  }
  zoomMenuOpen.value = !zoomMenuOpen.value
}

function onDocumentLoadSuccess(pages: number): void {
  pageCount.value = pages
  documentState.value = "ready"
  if (props.defaultZoom === "fit-width" || props.defaultZoom === "fit-page") {
    void nextTick(() => viewer.value?.setFitMode(props.defaultZoom as "fit-width" | "fit-page"))
  }
  void refreshDocumentMetadataLists()
  emit("document-load-success", { numPages: pages, fileName: props.fileName ?? "document.pdf" })
}

function onDocumentLoadError(error: { message?: string } | string): void {
  documentState.value = "error"
  emit("document-load-error", typeof error === "string" ? error : error?.message ?? m.value.pdf.errors.openFailed)
}

function onActivePageChange(page: number): void {
  activePage.value = page
  emit("active-page-change", page)
}

async function submitSearch(): Promise<void> {
  const query = searchQuery.value.trim()
  searchAbort?.abort()
  const generation = ++searchGeneration
  searchHits.value = []
  searchHitIndex.value = -1
  if (!query) {
    searchResult.value = ""
    return
  }
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (runtime && doc && typeof runtime.search === "function") {
    const controller = new AbortController()
    searchAbort = controller
    searchResult.value = m.value.pdf.viewer.searchSearching
    try {
      const hits = await runtime.search(doc, query, { signal: controller.signal })
      if (controller.signal.aborted || generation !== searchGeneration) return
      searchHits.value = hits
      if (hits.length) {
        searchHitIndex.value = 0
        viewer.value?.setActivePage(hits[0].pageIndex + 1)
        searchResult.value = formatOfficeMessage(m.value.pdf.viewer.searchResultCount, {
          current: 1,
          total: hits.length,
        })
      } else {
        searchResult.value = m.value.pdf.viewer.searchNoResults
      }
    } catch {
      if (controller.signal.aborted || generation !== searchGeneration) return
      searchResult.value = m.value.pdf.viewer.searchError
    } finally {
      if (searchAbort === controller) searchAbort = undefined
    }
    return
  }
  searchResult.value = await viewer.value?.search(query) ?? ""
}

function moveSearch(delta: -1 | 1): void {
  if (!searchHits.value.length) return
  const next = (searchHitIndex.value + delta + searchHits.value.length) % searchHits.value.length
  searchHitIndex.value = next
  const hit = searchHits.value[next]
  viewer.value?.setActivePage(hit.pageIndex + 1)
  searchResult.value = formatOfficeMessage(m.value.pdf.viewer.searchResultCount, {
    current: next + 1,
    total: searchHits.value.length,
  })
}

function closeSearch(): void {
  searchGeneration++
  searchAbort?.abort()
  searchAbort = undefined
  searchHits.value = []
  searchHitIndex.value = -1
  searchOpen.value = false
  searchQuery.value = ""
  searchResult.value = ""
}

async function toggleFullscreen(): Promise<void> {
  moreOpen.value = false
  try {
    if (document.fullscreenElement) {
      await document.exitFullscreen?.()
    } else {
      await rootRef.value?.requestFullscreen?.()
    }
  } catch {
    // Fullscreen may be blocked or unsupported in headless contexts.
  }
}

function exportAnnotationsJson(): void {
  moreOpen.value = false
  const json = JSON.stringify(annotationsList.value, null, 2)
  const blob = new Blob([json], { type: "application/json;charset=utf-8" })
  const url = URL.createObjectURL(blob)
  try {
    const link = document.createElement("a")
    link.href = url
    link.download = `${displayFileName.value}-annotations.json`
    document.body.appendChild(link)
    link.click()
    link.remove()
    statusNote.value = ui.value.menu.exportAnnotations
  } finally {
    window.setTimeout(() => URL.revokeObjectURL(url), 1000)
  }
}

function onFileChange(event: Event): void {
  const file = (event.target as HTMLInputElement | null)?.files?.[0]
  if (!file) return
  const nextUrl = URL.createObjectURL(file)
  revokeUploadedObjectUrl()
  uploadedObjectUrl = nextUrl
  source.value = { kind: "url", url: nextUrl }
  documentState.value = "loading"
  ;(event.target as HTMLInputElement).value = ""
}

async function applyRedactions(): Promise<void> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc || typeof runtime.applyRedactions !== "function") return
  isMutating.value = true
  mutationError.value = ""
  try {
    const result = await runtime.applyRedactions(doc)
    for (const p of result.appliedPages) {
      await viewer.value?.refreshPage(p)
    }
    await refreshDocumentMetadataLists()
  } catch (error) {
    mutationError.value = error instanceof Error ? error.message : String(error)
  } finally {
    isMutating.value = false
    moreOpen.value = false
  }
}

async function clearPendingRedactions(): Promise<void> {
  for (const redact of [...pendingRedactList.value]) {
    await removeAnnotationById(redact.pageIndex, redact.id)
  }
  moreOpen.value = false
}

async function flattenCurrentPage(pageIndex?: number): Promise<boolean> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (!runtime || !doc || typeof runtime.flattenPage !== "function") return false
  isMutating.value = true
  mutationError.value = ""
  try {
    const ok = await runtime.flattenPage(doc, pageIndex)
    await viewer.value?.refreshPage(pageIndex ?? activePage.value - 1)
    await refreshDocumentMetadataLists()
    return ok
  } catch (error) {
    mutationError.value = error instanceof Error ? error.message : String(error)
    return false
  } finally {
    isMutating.value = false
    moreOpen.value = false
  }
}

async function toBytes(options: { mode?: OfficeSaveMode; signal?: AbortSignal } = {}): Promise<Uint8Array> {
  return agentSession.toBytes(options)
}

async function saveToLocal(options: OfficeSaveLocalOptions = {}) {
  const result = await agentSession.saveToLocal({
    fileName: options.fileName ?? displayFileName.value,
    ...options,
  })
  return result
}

async function download(): Promise<void> {
  const runtime = viewer.value?.getRuntime()
  const doc = viewer.value?.getRenderDocument()
  if (runtime && doc && typeof runtime.saveDocument === "function") {
    try {
      const bytes = await agentSession.toBytes({ mode: "preserve" })
      emit("save", bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer, displayFileName.value)
      await agentSession.saveToLocal({ fileName: displayFileName.value, mode: "preserve" })
      moreOpen.value = false
      return
    } catch (error) {
      mutationError.value = error instanceof Error ? error.message : String(error)
    }
  }
  await viewer.value?.download()
  moreOpen.value = false
}

function print(): void {
  void viewer.value?.print()
  moreOpen.value = false
}

defineExpose<{
  agentSession: PdfEditableSession
  applyAgentTransaction: PdfEditableSession["applyAgentTransaction"]
  acceptProposal: PdfEditableSession["acceptProposal"]
  rejectProposal: PdfEditableSession["rejectProposal"]
  acceptAllProposals: PdfEditableSession["acceptAllProposals"]
  rejectAllProposals: PdfEditableSession["rejectAllProposals"]
  undo: () => boolean
  redo: () => boolean
  toBytes: typeof toBytes
  saveToLocal: typeof saveToLocal
  createAnnotation: typeof createAnnotationAt
  removeAnnotation: typeof removeAnnotationById
  setFormFieldValue: (pageIndex: number, annotationId: string, value: PdfFormFieldValue) => Promise<PdfRenderAnnotation | undefined>
  applyRedactions: (pageIndex?: number) => Promise<void>
  flattenPage: typeof flattenCurrentPage
  getAnnotations: (pageIndex?: number) => Promise<readonly PdfRenderAnnotation[]>
  getFormFields: (pageIndex?: number) => Promise<readonly PdfRenderAnnotation[]>
  refreshPage: (pageIndex?: number) => Promise<void>
  getSourceFormat: () => string
  getDefaultExportFormat: () => "pdf"
  isConvertedFromLegacy: () => boolean
  getState: PdfEditableSession["getState"]
}>({
  agentSession: agentSession.session,
  applyAgentTransaction: agentSession.applyAgentTransaction,
  acceptProposal: agentSession.acceptProposal,
  rejectProposal: agentSession.rejectProposal,
  acceptAllProposals: agentSession.acceptAllProposals,
  rejectAllProposals: agentSession.rejectAllProposals,
  undo: agentSession.undo,
  redo: agentSession.redo,
  toBytes,
  saveToLocal,
  createAnnotation: createAnnotationAt,
  removeAnnotation: removeAnnotationById,
  setFormFieldValue: async (pageIndex, annotationId, value) => {
    const field = formFieldsList.value.find((f) => f.pageIndex === pageIndex && f.id === annotationId)
    if (field) return updateFormField(field, value)
    const runtime = viewer.value?.getRuntime()
    const doc = viewer.value?.getRenderDocument()
    if (!runtime || !doc || typeof runtime.setFormFieldValue !== "function") return undefined
    const updated = await runtime.setFormFieldValue(doc, pageIndex, annotationId, value)
    await viewer.value?.refreshPage(pageIndex)
    await refreshDocumentMetadataLists()
    return updated
  },
  applyRedactions: async () => { await applyRedactions() },
  flattenPage: flattenCurrentPage,
  getAnnotations: async (pageIndex) => {
    if (pageIndex === undefined) return annotationsList.value
    return annotationsList.value.filter((a) => a.pageIndex === pageIndex)
  },
  getFormFields: async (pageIndex) => {
    if (pageIndex === undefined) return formFieldsList.value
    return formFieldsList.value.filter((f) => f.pageIndex === pageIndex)
  },
  refreshPage: async (pageIndex) => { await viewer.value?.refreshPage(pageIndex) },
  getSourceFormat: () => viewer.value?.getSourceFormat() ?? "pdf",
  getDefaultExportFormat: () => viewer.value?.getDefaultExportFormat() ?? "pdf",
  isConvertedFromLegacy: () => viewer.value?.isConvertedFromLegacy() ?? false,
  getState: () => agentSession.session.getState(),
})
</script>

<template>
  <div
    ref="rootRef"
    data-slot="pdf-editor"
    data-testid="pdf-editor"
    :data-mode="mode"
    :data-state="documentState"
    :data-office-theme="props.isDark ? 'dark' : 'light'"
    data-office-app="pdf"
    :aria-busy="documentState === 'loading'"
    :class="['pdf-editor', props.className]"
  >
    <div class="pdf-editor__root" tabindex="-1">
      <input
        ref="uploadInput"
        type="file"
        accept="application/pdf,.pdf"
        class="pdf-editor__sr-only"
        tabindex="-1"
        @change="onFileChange"
      />

      <OfficeRibbon
        v-if="props.showToolbar"
        variant="ribbon"
        :tabs="ribbonTabs"
        :active-tab="activeRibbonTab"
        :collapsed="ribbonCollapsed"
        :nav-open="leftPanel !== null"
        :inspector-open="rightPanel !== null"
        :is-mobile="compact"
        :file-name="displayFileName"
        :app-badge="m.common.descriptors.pdf"
        :can-undo="canUndo && !controlsDisabled"
        :can-redo="canRedo && !controlsDisabled"
        :can-save="!controlsDisabled"
        :nav-label="ui.toolbar.pagesSidebar"
        :inspector-label="ui.toolbar.detailsPanel"
        :undo-label="ui.toolbar.undo"
        :redo-label="ui.toolbar.redo"
        :save-label="ui.toolbar.download"
        @update:active-tab="onRibbonTabChange($event)"
        @update:collapsed="ribbonCollapsed = $event"
        @toggle-nav="toggleLeftPanel('thumbnails')"
        @toggle-inspector="toggleRightPanel('properties')"
        @command="onRibbonCommand"
      >
        <template #quick-access>
          <button
            type="button"
            class="office-ribbon__qa-labeled"
            :class="{ 'office-ribbon__qa-labeled--active': leftPanel !== null }"
            :aria-label="ui.toolbar.pagesSidebar"
            :aria-pressed="leftPanel !== null"
            :title="ui.toolbar.pagesSidebar"
            @click="toggleLeftPanel('thumbnails')"
          >
            <OfficeIcon :name="leftPanel !== null ? 'panel-left-close' : 'panel-left-open'" :size="14" />
            <span>{{ ui.toolbar.pagesSidebar }}</span>
          </button>
          <span class="office-ribbon__qa-sep" aria-hidden="true" />
          <button
            v-if="props.showDownload"
            type="button"
            class="office-ribbon__qa-btn"
            :aria-label="ui.toolbar.download"
            :title="ui.toolbar.download"
            :disabled="controlsDisabled"
            @click="download"
          >
            <OfficeIcon name="save" :size="14" />
          </button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :aria-label="ui.toolbar.undo"
            :title="ui.toolbar.undo"
            :disabled="controlsDisabled || !canUndo"
            @click="handleUndo"
          >
            <OfficeIcon name="undo-2" :size="14" />
          </button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :aria-label="ui.toolbar.redo"
            :title="ui.toolbar.redo"
            :disabled="controlsDisabled || !canRedo"
            @click="handleRedo"
          >
            <OfficeIcon name="redo-2" :size="14" />
          </button>
        </template>

        <template #meta>
          <span class="office-ribbon__app-badge">{{ m.common.descriptors.pdf }}</span>
          <span class="office-ribbon__file-name pdf-editor-meta__file" :title="displayFileName">{{ displayFileName }}</span>
          <button
            type="button"
            class="office-ribbon__qa-labeled"
            :class="{ 'office-ribbon__qa-labeled--active': rightPanel !== null }"
            :aria-label="ui.toolbar.detailsPanel"
            :aria-pressed="rightPanel !== null"
            :title="ui.toolbar.detailsPanel"
            @click="toggleRightPanel('properties')"
          >
            <OfficeIcon name="sliders" :size="14" />
            <span>{{ ui.toolbar.detailsPanel }}</span>
          </button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :aria-label="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
            :aria-expanded="!ribbonCollapsed"
            :title="ribbonCollapsed ? m.common.chrome.expandRibbon : m.common.chrome.collapseRibbon"
            data-testid="office-ribbon-collapse-toggle"
            @click="ribbonCollapsed = !ribbonCollapsed"
          >
            <OfficeIcon :name="ribbonCollapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
          </button>
        </template>

        <template #group-view-layout>
          <div class="pdf-editor-layout-switch" role="group" :aria-label="ui.menu.pageLayout">
            <button
              v-for="opt in layoutOptions"
              :key="opt.id"
              type="button"
              class="office-ribbon__btn office-ribbon__btn--sm"
              :class="{ 'office-ribbon__btn--active': pageLayout === opt.id }"
              :aria-pressed="pageLayout === opt.id"
              :title="opt.label"
              @click="pageLayout = opt.id"
            >
              <OfficeIcon :name="opt.icon" :size="14" />
              <span>{{ opt.label }}</span>
            </button>
          </div>
        </template>

        <template #group-forms-mode>
          <div class="pdf-editor-forms-slot">
            <button
              type="button"
              class="office-ribbon__btn office-ribbon__btn--sm"
              :class="{ 'office-ribbon__btn--active': activeTool === null }"
              :aria-label="ui.tools.select"
              :aria-pressed="activeTool === null"
              @click="activeTool = null"
            >
              <OfficeIcon name="cursor-arrow" :size="14" />
              <span>{{ ui.tools.select }}</span>
            </button>
            <div class="pdf-editor-form-mode" role="group" :aria-label="ui.panels.forms">
              <button
                type="button"
                class="pdf-editor-form-mode__button"
                :class="{ 'pdf-editor-form-mode__button--active': !formDesignMode }"
                :aria-label="ui.panels.fill"
                :aria-pressed="!formDesignMode"
                @click="setFormDesignMode(false)"
              >{{ ui.panels.fill }}</button>
              <button
                type="button"
                class="pdf-editor-form-mode__button"
                :class="{ 'pdf-editor-form-mode__button--active': formDesignMode }"
                :aria-label="ui.panels.design"
                :aria-pressed="formDesignMode"
                @click="setFormDesignMode(true)"
              >{{ ui.panels.design }}</button>
            </div>
          </div>
        </template>

        <template #group-redact-apply>
          <div class="pdf-editor-redact-slot">
            <span class="pdf-editor-badge">{{ ui.badge.pending.replace("{count}", String(appliedRedactions)) }}</span>
            <OfficeButton size="sm" :disabled="appliedRedactions === 0 || isMutating" @click="applyRedactions">{{ ui.badge.applyAll }}</OfficeButton>
            <OfficeButton size="sm" variant="ghost" :disabled="appliedRedactions === 0 || isMutating" @click="clearPendingRedactions">{{ ui.badge.clear }}</OfficeButton>
          </div>
        </template>
      </OfficeRibbon>

      <div class="pdf-editor__workspace">
        <OfficeNavPane
          :open="leftPanel !== null"
          :presentation="compact ? 'overlay' : 'docked'"
          :tabs="navTabs"
          :active-tab="leftPanel ?? 'thumbnails'"
          :title="ui.toolbar.pagesSidebar"
          :close-label="ui.panels.closeSidebar"
          class="pdf-editor__nav"
          @update:active-tab="leftPanel = $event as PdfEditorLeftPanel"
          @close="leftPanel = null"
        >
          <div
            v-if="leftPanel === 'thumbnails'"
            class="pdf-editor-thumbs"
            role="listbox"
            :aria-label="ui.panels.pages"
          >
            <button
              v-for="page in pageCount"
              :key="page"
              type="button"
              class="pdf-editor-thumb"
              role="option"
              :aria-selected="activePage === page"
              :aria-label="formatOfficeMessage(m.pdf.viewer.pageLabel, { page })"
              :data-active="activePage === page ? 'true' : undefined"
              @click="viewer?.setActivePage(page)"
            >
              <span class="pdf-editor-thumb__image">
                <img
                  v-if="thumbnailUrls[page]"
                  :src="thumbnailUrls[page]"
                  :alt="formatOfficeMessage(m.pdf.viewer.thumbnailAlt, { page })"
                />
                <span v-else class="pdf-editor-thumb__placeholder" />
              </span>
              <span class="pdf-editor-thumb__label">{{ page }}</span>
            </button>
          </div>
          <PdfOutlinePanel
            v-else-if="leftPanel === 'outline' && outlineItems.length > 0"
            :items="outlineItems"
            :active-page-index="activePage - 1"
            :label="ui.panels.outline"
            @activate="onOutlineActivate"
          />
          <div v-else-if="leftPanel === 'annotations'" class="pdf-editor-notes">
            <template v-if="annotationsList.length">
              <button
                v-for="annot in annotationsList"
                :key="annot.id"
                type="button"
                class="pdf-editor-note-card"
                :data-selected="selectedAnnotationId === annot.id ? 'true' : undefined"
                @click="selectedAnnotationId = annot.id; viewer?.setActivePage(annot.pageIndex + 1)"
              >
                <span class="pdf-editor-note-card__title">{{ annot.subtype ?? annot.kind }} · {{ ui.toolbar.page }} {{ annot.pageIndex + 1 }}</span>
                <span v-if="annot.contents" class="pdf-editor-note-card__body">{{ annot.contents }}</span>
              </button>
            </template>
            <p v-else class="pdf-editor-panel__hint">{{ ui.panels.noCommentsDescription }}</p>
          </div>
          <p v-else-if="leftPanel" class="pdf-editor-panel__hint">{{ t(`pdf.editor.panels.${leftPanel}`) }}</p>
        </OfficeNavPane>

        <div class="pdf-editor__document">
          <PdfViewer
            ref="viewer"
            :source="source"
            :url-policy="resolvedUrlPolicy"
            :class-name="'pdf-editor-viewer'"
            :show-toolbar="false"
            :show-status-bar="false"
            :page-layout="pageLayout"
            :default-zoom="props.defaultZoom"
            :min-zoom="0.1"
            :max-zoom="8"
            :file-name="props.fileName"
            :is-dark="props.isDark"
            :locale="props.locale"
            @document-load-success="onDocumentLoadSuccess"
            @document-load-error="onDocumentLoadError"
            @active-page-change="onActivePageChange"
            @update:page-layout="pageLayout = $event"
            @zoom-change="zoom = $event"
            @rotation-change="rotation = $event"
          >
            <template #page-overlay="{ page, pageIndex, zoom: pageZoom, rotation: pageRotation }">
              <div
                v-if="selectedAnnotation && selectedAnnotationStyle(page, pageIndex, pageZoom, pageRotation)"
                class="pdf-editor-sel-wrap"
                :style="selectedAnnotationStyle(page, pageIndex, pageZoom, pageRotation) ?? undefined"
              >
                <OfficeSelectionOverlay
                  kind="region"
                  :label="`${selectedAnnotation.subtype ?? selectedAnnotation.kind} · ${ui.toolbar.page} ${selectedAnnotation.pageIndex + 1}`"
                  :compact="compact"
                  :inline="true"
                  :actions="selectionActions"
                  @action="onSelectionAction"
                />
              </div>
              <div
                v-if="interactiveOverlayActive && page"
                class="pdf-editor-overlay"
                data-testid="pdf-editor-overlay"
                :data-tool="activeTool ?? undefined"
                @pointerdown.stop="onOverlayPointerDown($event, page, pageIndex, pageZoom, pageRotation)"
                @pointermove.stop="onOverlayPointerMove"
                @pointerup.stop="onOverlayPointerUp"
              >
                <div
                  v-if="overlayPreviewStyle"
                  class="pdf-editor-overlay__box"
                  :class="{ 'pdf-editor-overlay__box--redact': activeTool?.startsWith('redact') }"
                  :style="overlayPreviewStyle"
                />
                <svg v-if="overlayInkPath" class="pdf-editor-overlay__ink" aria-hidden="true">
                  <path :d="overlayInkPath" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" />
                </svg>
              </div>
            </template>
          </PdfViewer>
        </div>

        <OfficeInspectorPane
          v-if="rightPanel"
          :presentation="inspectorPresentation"
          :tabs="inspectorTabs"
          :active-tab="inspectorActiveTab"
          :title="ui.toolbar.detailsPanel"
          :scope-label="inspectorScopeLabel"
          :close-label="ui.panels.closeDetails"
          class="pdf-editor__inspector"
          @update:active-tab="rightPanel = $event as PdfEditorRightPanel"
          @close="rightPanel = null"
        >
          <div v-if="inspectorActiveTab === 'properties'" class="pdf-editor-inspector-sec">
            <div class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ m.pdf.refine.markerColor }}</div>
              <div class="pdf-editor-colors">
                <button
                  v-for="color in markerSwatches"
                  :key="color"
                  type="button"
                  class="pdf-editor-color-swatch"
                  :class="{ 'pdf-editor-color-swatch--active': markerColor === color }"
                  :style="{ background: color }"
                  :aria-label="`${m.pdf.refine.colorLabel} ${color}`"
                  :aria-pressed="markerColor === color"
                  @click="markerColor = color"
                />
                <label class="pdf-editor-color-custom" :title="m.pdf.refine.customColor">
                  <input
                    v-model="markerColor"
                    type="color"
                    :aria-label="m.pdf.refine.customColor"
                  />
                  <span class="pdf-editor-color-custom__preview" :style="{ background: markerColor }" />
                </label>
              </div>
            </div>

            <div class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ m.pdf.refine.selectionDimensions }}</div>
              <div class="pdf-editor-prop-row">
                <span>{{ m.pdf.refine.size }}</span>
                <code class="pdf-editor-prop-code">{{ activePageDimensions.width }} × {{ activePageDimensions.height }} pt</code>
              </div>
              <div class="pdf-editor-prop-row">
                <span>{{ m.pdf.refine.page }}</span>
                <code class="pdf-editor-prop-code">{{ formatOfficeMessage(m.pdf.refine.pageBadge, { page: activePageDimensions.page }) }}</code>
              </div>
              <template v-if="selectedAnnotation">
                <div class="pdf-editor-prop-row">
                  <span>{{ m.pdf.refine.type }}</span>
                  <code class="pdf-editor-prop-code">{{ selectedAnnotation.subtype ?? selectedAnnotation.kind }}</code>
                </div>
                <div class="pdf-editor-panel__action pdf-editor-panel__action--row">
                  <OfficeButton size="sm" variant="outline" @click="rightPanel = 'comments'">{{ ui.panels.comments }}</OfficeButton>
                  <OfficeButton size="sm" variant="ghost" @click="deleteSelectedAnnotation">{{ ui.tools.deleteSelected }}</OfficeButton>
                </div>
              </template>
            </div>

            <div v-if="mode === 'sign' || rightPanel === 'signatures'" class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ ui.panels.signatures }}</div>
              <OfficeButton size="sm" class="pdf-editor-panel__action-button" @click="dialog = 'signature'">
                <OfficeIcon name="plus" :size="14" />
                {{ ui.panels.createSignature }}
              </OfficeButton>
              <div v-if="savedSignatures.length" class="pdf-editor-list">
                <button
                  v-for="(sig, idx) in savedSignatures"
                  :key="idx"
                  type="button"
                  class="pdf-editor-signature-item"
                  :data-active="activeSignatureDataUrl === sig ? 'true' : undefined"
                  @click="activeSignatureDataUrl = sig; activeTool = 'signature'"
                >
                  <img :src="sig" :alt="ui.panels.signatures" />
                </button>
              </div>
              <p v-else class="pdf-editor-prop-hint">{{ ui.panels.noSignaturesDescription }}</p>
            </div>

            <div v-if="mode === 'forms' || rightPanel === 'forms'" class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ ui.panels.formFields }}</div>
              <div class="pdf-editor-design-mode">
                <div>
                  <strong>{{ ui.panels.designMode }}</strong>
                  <p>{{ ui.panels.designModeDescription }}</p>
                </div>
                <button
                  type="button"
                  class="pdf-editor-switch"
                  :class="{ 'pdf-editor-switch--on': formDesignMode }"
                  role="switch"
                  :aria-checked="formDesignMode"
                  :aria-label="ui.panels.designMode"
                  @click="setFormDesignMode(!formDesignMode)"
                />
              </div>
              <div class="pdf-editor-panel__action pdf-editor-panel__action--row">
                <OfficeButton size="sm" variant="outline" @click="download">
                  <OfficeIcon name="download" :size="14" />{{ ui.panels.exportValues }}
                </OfficeButton>
                <OfficeButton size="sm" variant="outline" :disabled="!formFieldsList.length || isMutating" @click="clearFormFieldValues">{{ ui.panels.clearValues }}</OfficeButton>
              </div>
              <div v-if="formFieldsList.length" class="pdf-editor-list">
                <label v-for="field in formFieldsList" :key="field.id" class="pdf-editor-field">
                  <span>{{ field.fieldName ?? field.id }}</span>
                  <input
                    v-if="field.fieldType === 'checkbox'"
                    type="checkbox"
                    :checked="field.fieldValue === 'Yes' || field.fieldValue === 'true' || field.fieldValue === 'On'"
                    :disabled="field.readOnly"
                    @change="updateFormField(field, ($event.target as HTMLInputElement).checked)"
                  />
                  <select
                    v-else-if="(field.fieldType === 'combobox' || field.fieldType === 'listbox' || field.fieldType === 'radio') && field.options?.length"
                    :value="field.fieldValue ?? ''"
                    :disabled="field.readOnly"
                    @change="updateFormField(field, ($event.target as HTMLSelectElement).value)"
                  >
                    <option v-for="opt in field.options" :key="opt.label" :value="opt.label">{{ opt.label }}</option>
                  </select>
                  <input
                    v-else
                    type="text"
                    :value="field.fieldValue ?? ''"
                    :disabled="field.readOnly"
                    @change="updateFormField(field, ($event.target as HTMLInputElement).value)"
                  />
                </label>
              </div>
              <p v-else class="pdf-editor-prop-hint">{{ ui.panels.noFormFieldsDescription }}</p>
            </div>

            <div v-if="mode === 'redact' || rightPanel === 'redactions'" class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ ui.panels.redactions }}</div>
              <template v-if="pendingRedactList.length">
                <div class="pdf-editor-panel__action pdf-editor-panel__action--row">
                  <OfficeButton size="sm" :disabled="isMutating" @click="applyRedactions">{{ ui.badge.applyAll }}</OfficeButton>
                  <OfficeButton size="sm" variant="outline" :disabled="isMutating" @click="clearPendingRedactions">{{ ui.badge.clear }}</OfficeButton>
                </div>
                <div class="pdf-editor-list">
                  <div v-for="redact in pendingRedactList" :key="redact.id" class="pdf-editor-list-item">
                    <div class="pdf-editor-list-item__meta">
                      <span class="pdf-editor-list-item__author">{{ ui.tools.redact }} · p.{{ redact.pageIndex + 1 }}</span>
                      <p v-if="redact.overlayText">{{ redact.overlayText }}</p>
                    </div>
                    <OfficeIconButton
                      size="icon-sm"
                      variant="ghost"
                      :label="ui.tools.deleteSelected"
                      @click="removeAnnotationById(redact.pageIndex, redact.id)"
                    >
                      <OfficeIcon name="trash" :size="14" />
                    </OfficeIconButton>
                  </div>
                </div>
              </template>
              <p v-else class="pdf-editor-prop-hint">{{ ui.panels.noRedactionsDescription }}</p>
            </div>

            <div v-if="rightPanel === 'stamps'" class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ ui.panels.stamps }}</div>
              <OfficeButton
                v-if="resolvedFeatures.stamps"
                size="sm"
                variant="outline"
                class="pdf-editor-panel__action-button"
                :disabled="controlsDisabled"
                @click="activeTool = 'stamp'"
              >
                <OfficeIcon name="image" :size="14" />
                {{ ui.tools.image }}
              </OfficeButton>
            </div>

            <div class="pdf-editor-prop-card">
              <div class="pdf-editor-prop-title">{{ m.pdf.refine.securityExport }}</div>
              <p class="pdf-editor-prop-hint">{{ m.pdf.refine.incrementalHint }}</p>
            </div>
          </div>

          <div v-else class="pdf-editor-inspector-sec">
            <template v-if="pendingProposals.length || annotationsList.length">
              <div v-if="pendingProposals.length" class="pdf-editor-proposals">
                <div class="pdf-editor-proposals__head">
                  <strong>{{ ui.badge.pending.replace("{count}", String(pendingProposals.length)) }}</strong>
                  <div class="pdf-editor-proposals__actions">
                    <OfficeButton size="sm" variant="outline" @click="agentSession.acceptAllProposals()">{{ m.pdf.refine.acceptAll }}</OfficeButton>
                    <OfficeButton size="sm" variant="ghost" @click="agentSession.rejectAllProposals()">{{ m.pdf.refine.rejectAll }}</OfficeButton>
                  </div>
                </div>
                <div
                  v-for="prop in pendingProposals"
                  :key="prop.id"
                  class="pdf-editor-list-item"
                  :data-testid="`pdf-proposal-${prop.id}`"
                >
                  <div class="pdf-editor-list-item__meta">
                    <span class="pdf-editor-list-item__author">{{ prop.author }}</span>
                    <p>{{ prop.summary }}</p>
                  </div>
                  <div class="pdf-editor-list-item__actions">
                    <OfficeButton size="sm" variant="outline" @click="agentSession.acceptProposal(prop.id)">Accept</OfficeButton>
                    <OfficeButton size="sm" variant="ghost" @click="agentSession.rejectProposal(prop.id)">Reject</OfficeButton>
                  </div>
                </div>
              </div>
              <div v-if="annotationsList.length" class="pdf-editor-list">
                <div
                  v-for="annot in annotationsList"
                  :key="annot.id"
                  class="pdf-editor-list-item"
                  :data-selected="selectedAnnotationId === annot.id ? 'true' : undefined"
                  @click="selectedAnnotationId = annot.id; viewer?.setActivePage(annot.pageIndex + 1)"
                >
                  <div class="pdf-editor-list-item__meta">
                    <span class="pdf-editor-list-item__author">{{ annot.subtype ?? annot.kind }} · p.{{ annot.pageIndex + 1 }}</span>
                    <p v-if="annot.contents">{{ annot.contents }}</p>
                  </div>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.deleteSelected"
                    @click.stop="removeAnnotationById(annot.pageIndex, annot.id)"
                  >
                    <OfficeIcon name="trash" :size="14" />
                  </OfficeIconButton>
                </div>
              </div>
            </template>
            <div v-else class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><OfficeIcon name="message-square" :size="18" /></span>
              <strong>{{ ui.panels.noComments }}</strong>
              <p>{{ ui.panels.noCommentsDescription }}</p>
            </div>
          </div>
        </OfficeInspectorPane>
      </div>

      <OfficeStatusBar
        class="pdf-editor__status-bar"
        data-testid="pdf-editor-status-bar"
        :left-items="statusLeftItems"
        :status-badge="statusBadgeText"
        :status-ok="!mutationError"
        :status="statusBarText"
        :error="mutationError || undefined"
        :busy="documentState === 'loading' || isMutating"
        :view-modes="statusBarViewModes"
        :active-view-mode="pageLayout"
        :zoom="zoomPercent"
        :min-zoom="30"
        :max-zoom="200"
        :zoom-step="5"
        :fit-label="ui.toolbar.fitWidth"
        :is-mobile="compact"
        :nav-label="ui.toolbar.pagesSidebar"
        :inspector-label="ui.toolbar.detailsPanel"
        @update:active-view-mode="pageLayout = $event as PdfPageLayout"
        @update:zoom="viewer?.setZoom($event / 100)"
        @fit="viewer?.setFitMode('fit-width')"
        @toggle-nav="toggleLeftPanel('thumbnails')"
        @toggle-inspector="toggleRightPanel('properties')"
      />

      <Teleport to="body">
        <div
          class="pdf-editor-portal office-ui"
          :data-office-theme="props.isDark ? 'dark' : 'light'"
          data-office-app="pdf"
        >
          <form
            v-if="searchOpen"
            ref="searchPopup"
            class="pdf-editor-search"
            role="search"
            data-slot="popover-content"
            :style="searchPopupStyle"
            @submit.prevent="submitSearch"
            @keydown.esc.stop.prevent="closeSearch"
          >
            <input
              ref="searchInput"
              v-model="searchQuery"
              class="pdf-editor-search__input"
              type="text"
              autocomplete="off"
              spellcheck="false"
              :placeholder="ui.toolbar.searchPlaceholder"
              :aria-label="ui.toolbar.search"
            />
            <div class="pdf-editor-search__row">
              <span class="pdf-editor-search__result" role="status">
                {{ searchResult || ui.toolbar.searchHint }}
              </span>
              <div class="pdf-editor-search__actions">
                <button
                  type="button"
                  class="pdf-editor-search__icon"
                  :aria-label="ui.toolbar.previousResult"
                  :disabled="searchHits.length === 0"
                  @click="moveSearch(-1)"
                >
                  <OfficeIcon name="chevron-left" :size="14" />
                </button>
                <button
                  type="button"
                  class="pdf-editor-search__icon"
                  :aria-label="ui.toolbar.nextResult"
                  :disabled="searchHits.length === 0"
                  @click="moveSearch(1)"
                >
                  <OfficeIcon name="chevron-right" :size="14" />
                </button>
                <OfficeButton size="sm" variant="outline" type="button" @click="closeSearch">
                  {{ ui.toolbar.clearSearch }}
                </OfficeButton>
              </div>
            </div>
          </form>

          <div
            v-if="moreOpen"
            ref="morePopup"
            class="pdf-editor-menu"
            role="menu"
            :aria-label="ui.toolbar.moreActions"
            :style="morePopupStyle"
          >
            <div class="pdf-editor-menu__label">{{ displayFileName }}</div>
            <button v-if="props.showUpload" type="button" class="pdf-editor-menu__item" role="menuitem" @click="uploadInput?.click(); moreOpen = false">
              <OfficeIcon name="upload" :size="15" /><span>{{ ui.menu.openPdf }}</span>
            </button>
            <button v-if="props.showDownload" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="download">
              <OfficeIcon name="download" :size="15" /><span>{{ ui.menu.download }}</span><kbd>⌘S</kbd>
            </button>
            <button v-if="resolvedFeatures.print" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="print">
              <OfficeIcon name="printer" :size="15" /><span>{{ ui.menu.print }}</span><kbd>⌘P</kbd>
            </button>
            <button v-if="resolvedFeatures.capture" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="moreOpen = false; toggleTool('capture')">
              <OfficeIcon name="camera" :size="15" /><span>{{ ui.menu.captureArea }}</span>
            </button>
            <button v-if="resolvedFeatures.fullscreen" type="button" class="pdf-editor-menu__item" role="menuitem" @click="void toggleFullscreen()">
              <OfficeIcon name="fullscreen" :size="15" /><span>{{ ui.menu.fullScreen }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="dialog = 'properties'; moreOpen = false">
              <OfficeIcon name="info" :size="15" /><span>{{ ui.menu.documentProperties }}</span>
            </button>
            <button v-if="resolvedFeatures.security" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="dialog = 'properties'; moreOpen = false">
              <OfficeIcon name="shield" :size="15" /><span>{{ ui.menu.security }}</span>
            </button>
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="flattenCurrentPage()">
              <OfficeIcon name="layers" :size="15" /><span>{{ ui.menu.flattenAnnotations }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="exportAnnotationsJson()">
              <OfficeIcon name="download" :size="15" /><span>{{ ui.menu.exportAnnotations }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <div class="pdf-editor-menu__label">{{ ui.menu.pageLayout }}</div>
            <button
              type="button"
              class="pdf-editor-menu__item pdf-editor-menu__item--radio"
              role="menuitemradio"
              :aria-checked="pageLayout === 'single'"
              @click="pageLayout = 'single'; moreOpen = false"
            >
              <span class="pdf-editor-menu__radio" />{{ ui.menu.singlePage }}
            </button>
            <button
              type="button"
              class="pdf-editor-menu__item pdf-editor-menu__item--radio"
              role="menuitemradio"
              :aria-checked="pageLayout === 'continuous'"
              @click="pageLayout = 'continuous'; moreOpen = false"
            >
              <span class="pdf-editor-menu__radio" />{{ m.pdf.viewer.pageLayoutContinuous }}
            </button>
            <button
              type="button"
              class="pdf-editor-menu__item pdf-editor-menu__item--radio"
              role="menuitemradio"
              :aria-checked="pageLayout === 'spread'"
              @click="pageLayout = 'spread'; moreOpen = false"
            >
              <span class="pdf-editor-menu__radio" />{{ ui.menu.twoPages }}
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" @click="dialog = 'shortcuts'; moreOpen = false">
              <OfficeIcon name="keyboard" :size="15" /><span>{{ ui.menu.keyboardShortcuts }}</span>
            </button>
          </div>

          <div
            v-if="zoomMenuOpen"
            ref="zoomPopup"
            class="pdf-editor-zoom-menu"
            data-slot="select-popup"
            role="listbox"
            :aria-label="ui.toolbar.zoomLevel"
            :style="zoomPopupStyle"
          >
            <button
              v-for="option in zoomOptions"
              :key="option.value"
              type="button"
              class="pdf-editor-zoom-menu__item"
              role="option"
              :aria-selected="zoomSelection === option.value"
              @click="selectZoom(option.value)"
            >
              <span class="pdf-editor-zoom-menu__check">
                <OfficeIcon v-if="zoomSelection === option.value" name="check" :size="13" />
              </span>
              <span>{{ option.label }}</span>
            </button>
          </div>

          <div
            v-if="dialog"
            class="pdf-editor-dialog"
            role="dialog"
            aria-modal="true"
            :aria-label="dialog === 'properties' ? ui.dialogs.documentProperties : dialog === 'signature' ? ui.panels.createSignature : ui.dialogs.keyboardShortcuts"
            @click.self="dialog = null"
          >
            <div class="pdf-editor-dialog__viewport" @click.self="dialog = null">
              <div class="pdf-editor-dialog__card" :class="{ 'pdf-editor-dialog__card--shortcuts': dialog === 'shortcuts' }">
                <div class="pdf-editor-dialog__head">
                  <div>
                    <h2>{{ dialog === "properties" ? ui.dialogs.documentProperties : dialog === "signature" ? ui.panels.createSignature : ui.dialogs.keyboardShortcuts }}</h2>
                    <p v-if="dialog === 'properties'">{{ displayFileName }}</p>
                  </div>
                  <button type="button" class="pdf-editor-dialog__close" :aria-label="ui.dialogs.close" @click="dialog = null">
                    <OfficeIcon name="x" :size="15" />
                  </button>
                </div>
                <div v-if="dialog === 'signature'" class="pdf-editor-dialog__body">
                  <SignaturePad
                    v-model="draftSignatureDataUrl"
                    mode="draw"
                    show-cancel
                    show-confirm
                    @cancel="dialog = null"
                    @confirm="handleSignatureConfirm"
                  />
                </div>
                <div v-else-if="dialog === 'properties'" class="pdf-editor-dialog__body">
                  <section class="pdf-editor-dialog__section">
                    <h3>{{ ui.dialogs.description }}</h3>
                    <label
                      v-for="field in [
                        ['title', ui.dialogs.title],
                        ['author', ui.dialogs.author],
                        ['subject', ui.dialogs.subject],
                        ['keywords', ui.dialogs.keywords],
                        ['creator', ui.dialogs.creator],
                        ['producer', ui.dialogs.producer],
                      ]"
                      :key="field[0]"
                      class="pdf-editor-field"
                    >
                      <span>{{ field[1] }}</span>
                      <input v-model="metadata[field[0] as keyof typeof metadata]" type="text" />
                    </label>
                  </section>
                  <section class="pdf-editor-dialog__section">
                    <h3>{{ ui.dialogs.details }}</h3>
                    <dl class="pdf-editor-details">
                      <div><dt>{{ ui.dialogs.pages }}</dt><dd>{{ pageCount }}</dd></div>
                      <div><dt>{{ ui.dialogs.pageSize }}</dt><dd>595 × 842 pt</dd></div>
                      <div><dt>{{ ui.dialogs.security }}</dt><dd>{{ ui.dialogs.noProtection }}</dd></div>
                    </dl>
                  </section>
                </div>
                <div v-else class="pdf-editor-dialog__body pdf-editor-dialog__body--shortcuts">
                  <section
                    v-for="group in [
                      { title: ui.dialogs.groupDocument, rows: [
                        [ui.menu.download, 'Ctrl+S'], [ui.menu.print, 'Ctrl+P'], [ui.toolbar.search, 'Ctrl+F'], [ui.toolbar.undo, 'Ctrl+Z'], [ui.toolbar.redo, 'Ctrl+Shift+Z'],
                      ] },
                      { title: ui.dialogs.groupView, rows: [
                        [ui.toolbar.zoomIn, 'Ctrl+='], [ui.toolbar.zoomOut, 'Ctrl+-'], [ui.toolbar.fitPage, 'Ctrl+0'], [ui.tools.handTool, 'H'], [ui.tools.select, 'V'],
                      ] },
                      { title: ui.dialogs.groupEditing, rows: [
                        [ui.dialogs.shortcutCancel, 'Esc'], [ui.dialogs.shortcutDelete, 'Delete'], [ui.dialogs.shortcutSelectAll, 'Ctrl+A'],
                      ] },
                    ]"
                    :key="group.title"
                    class="pdf-editor-dialog__section"
                  >
                    <h3>{{ group.title }}</h3>
                    <dl class="pdf-editor-shortcuts">
                      <div v-for="row in group.rows" :key="row[0]"><dt>{{ row[0] }}</dt><dd><kbd>{{ row[1] }}</kbd></dd></div>
                    </dl>
                  </section>
                </div>
                <div v-if="dialog !== 'signature'" class="pdf-editor-dialog__foot">
                  <template v-if="dialog === 'properties'">
                    <OfficeButton size="sm" variant="outline" @click="dialog = null">{{ ui.dialogs.cancel }}</OfficeButton>
                    <OfficeButton size="sm" @click="dialog = null">{{ ui.dialogs.save }}</OfficeButton>
                  </template>
                  <OfficeButton v-else size="sm" @click="dialog = null">{{ ui.dialogs.done }}</OfficeButton>
                </div>
              </div>
            </div>
          </div>
        </div>
      </Teleport>
    </div>
  </div>
</template>

<style scoped>
.pdf-editor,
.pdf-editor * {
  box-sizing: border-box;
}

.pdf-editor {
  display: flex;
  flex-direction: column;
  inline-size: 100%;
  block-size: 100%;
  max-block-size: 100%;
  min-block-size: 0;
  overflow: hidden;
  background: var(--office-background);
  color: var(--office-foreground);
  font-family: inherit;
}

.pdf-editor__root {
  position: relative;
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  min-block-size: 0;
  outline: none;
}

.pdf-editor__sr-only {
  position: absolute;
  inline-size: 1px;
  block-size: 1px;
  overflow: hidden;
  clip: rect(0 0 0 0);
  clip-path: inset(50%);
  white-space: nowrap;
}

.pdf-editor__workspace {
  position: relative;
  display: flex;
  flex: 1 1 auto;
  min-inline-size: 0;
  min-block-size: 0;
  overflow: hidden;
  background: var(--office-canvas);
}

.pdf-editor__document {
  position: relative;
  display: flex;
  flex: 1 1 auto;
  min-inline-size: 0;
  min-block-size: 0;
  overflow: hidden;
}

.pdf-editor__document :deep(.pdf-editor-viewer) {
  --pdf-bg: var(--office-canvas);
  --pdf-canvas-bg: var(--office-canvas);
  --pdf-page-bg: var(--office-paper);
  --pdf-page-shadow: var(--office-shadow-paper);

  inline-size: 100%;
  block-size: 100%;
}

.pdf-editor__nav :deep(.office-nav-pane__tabs--grid) {
  display: flex;
}

.pdf-editor__nav :deep(.office-nav-pane__tab) {
  padding-inline: 4px;
}

.pdf-editor__status-bar {
  flex: 0 0 auto;
}

.pdf-editor-meta__file {
  max-inline-size: 148px;
}

.pdf-editor-group {
  display: inline-flex;
  flex: none;
  align-items: center;
  gap: 2px;
}

.pdf-editor-page {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  white-space: nowrap;
}

.pdf-editor-page__label,
.pdf-editor-page__total {
  color: var(--office-muted-foreground);
}

.pdf-editor-page__button,
.pdf-editor-page__input {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-inline-size: 30px;
  block-size: 24px;
  padding: 0 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  text-align: center;
}

.pdf-editor-page__button {
  cursor: pointer;
}

.pdf-editor-page__button:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.pdf-editor-page__button:focus-visible,
.pdf-editor-page__input:focus-visible {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-editor-page__button:disabled {
  cursor: not-allowed;
  opacity: 0.55;
}

.pdf-editor-zoom {
  position: relative;
  display: inline-flex;
}

.pdf-editor-zoom__trigger {
  display: inline-flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
  min-inline-size: 58px;
  padding: 0 7px;
  font-variant-numeric: tabular-nums;
  font-weight: 500;
}

.pdf-editor-zoom__trigger:disabled {
  cursor: not-allowed;
  opacity: 0.55;
}

.pdf-editor-popover-wrap {
  position: relative;
  display: inline-flex;
}

.pdf-editor-layout-switch {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.pdf-editor-forms-slot,
.pdf-editor-redact-slot {
  display: inline-flex;
  align-items: center;
  gap: 8px;
}

.pdf-editor-form-mode {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  padding: 2px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
}

.pdf-editor-form-mode__button {
  block-size: 24px;
  padding-inline: 10px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.pdf-editor-form-mode__button--active {
  background: var(--office-panel-surface);
  color: var(--office-app-accent);
  box-shadow: var(--office-shadow-card);
  font-weight: 600;
}

.pdf-editor-badge {
  display: inline-flex;
  align-items: center;
  padding: 2px 8px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  white-space: nowrap;
}

.pdf-editor-thumbs {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-thumb {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  inline-size: 100%;
  padding: 6px;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.pdf-editor-thumb:hover {
  background: var(--office-chrome-card-hover);
}

.pdf-editor-thumb[data-active="true"] {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
}

.pdf-editor-thumb__image {
  display: flex;
  align-items: center;
  justify-content: center;
  inline-size: 100%;
  aspect-ratio: 3 / 4;
  overflow: hidden;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-panel-surface);
}

.pdf-editor-thumb__image img {
  inline-size: 100%;
  block-size: 100%;
  object-fit: contain;
}

.pdf-editor-thumb__placeholder {
  inline-size: 100%;
  block-size: 100%;
  background: var(--office-muted);
  opacity: 0.35;
}

.pdf-editor-thumb__label {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
}

.pdf-editor-panel__hint {
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-inspector-sec {
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.pdf-editor-notes {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.pdf-editor-note-card {
  display: flex;
  flex: 0 0 auto;
  flex-direction: column;
  gap: 3px;
  inline-size: 100%;
  padding: 8px 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-inline-start: 2.5px solid var(--office-app-accent);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  color: var(--office-foreground);
  text-align: start;
  cursor: pointer;
  transition: border-color var(--office-transition-fast), background-color var(--office-transition-fast);
}

.pdf-editor-note-card:hover {
  background: var(--office-chrome-card-hover);
}

.pdf-editor-note-card[data-selected="true"] {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
}

.pdf-editor-note-card__title {
  font-size: var(--office-text-2xs);
  font-weight: 600;
}

.pdf-editor-note-card__body {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  line-height: 1.4;
}

.pdf-editor-prop-card {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px 12px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
}

.pdf-editor-prop-title {
  color: var(--office-foreground);
  font-size: var(--office-text-2xs);
  font-weight: 600;
}

.pdf-editor-prop-row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
}

.pdf-editor-prop-code {
  color: var(--office-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
}

.pdf-editor-prop-hint {
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  line-height: 1.45;
}

.pdf-editor-colors {
  display: flex;
  align-items: center;
  gap: 8px;
}

.pdf-editor-color-swatch {
  inline-size: 24px;
  block-size: 24px;
  padding: 0;
  border: 2px solid transparent;
  border-radius: var(--office-radius-full);
  cursor: pointer;
}

.pdf-editor-color-swatch--active {
  border-color: var(--office-foreground);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-editor-color-custom {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 24px;
  block-size: 24px;
  border: var(--office-hairline) dashed var(--office-border-strong);
  border-radius: var(--office-radius-full);
  overflow: hidden;
  cursor: pointer;
}

.pdf-editor-color-custom input[type="color"] {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  opacity: 0;
  cursor: pointer;
}

.pdf-editor-color-custom__preview {
  inline-size: 14px;
  block-size: 14px;
  border-radius: var(--office-radius-full);
}

.pdf-editor-panel__action {
  display: flex;
  flex-direction: column;
  gap: 6px;
}

.pdf-editor-panel__action--row {
  flex-direction: row;
  flex-wrap: wrap;
}

.pdf-editor-panel__action-button {
  inline-size: 100%;
}

.pdf-editor-empty {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 6px;
  padding: 20px 12px;
  text-align: center;
}

.pdf-editor-empty__icon {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 36px;
  block-size: 36px;
  border-radius: var(--office-radius-full);
  background: var(--office-field-bg);
  color: var(--office-muted-foreground);
}

.pdf-editor-empty strong {
  color: var(--office-foreground);
  font-size: var(--office-text-sm);
  font-weight: 600;
}

.pdf-editor-empty p {
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-sm);
}

.pdf-editor-design-mode {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 8px 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
}

.pdf-editor-design-mode strong {
  font-size: var(--office-text-sm);
  font-weight: 600;
}

.pdf-editor-design-mode p {
  margin: 2px 0 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}

.pdf-editor-switch {
  position: relative;
  flex: none;
  inline-size: 32px;
  block-size: 18px;
  padding: 0;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-full);
  background: var(--office-muted);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.pdf-editor-switch--on {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent);
}

.pdf-editor-switch::after {
  content: "";
  position: absolute;
  inset-block-start: 2px;
  inset-inline-start: 2px;
  inline-size: 14px;
  block-size: 14px;
  border-radius: var(--office-radius-full);
  background: var(--office-background);
  box-shadow: var(--office-shadow-card);
  transition: transform var(--office-transition-fast);
}

.pdf-editor-switch--on::after {
  transform: translateX(14px);
}

/* ── Live editing & selection overlays ────────────────────────────────── */
.pdf-editor-sel-wrap {
  position: absolute;
  z-index: 5;
  pointer-events: none;
}

.pdf-editor-sel-wrap :deep(button) {
  pointer-events: auto;
}

.pdf-editor-overlay {
  position: absolute;
  inset: 0;
  z-index: 4;
  color: var(--office-app-accent);
  cursor: crosshair;
  touch-action: none;
}

.pdf-editor-overlay__box {
  position: absolute;
  border: 1.5px solid var(--office-app-accent);
  background: var(--office-app-accent-soft);
  pointer-events: none;
}

.pdf-editor-overlay__box--redact {
  border-color: var(--office-destructive);
  background: color-mix(in oklab, var(--office-destructive) 24%, transparent);
}

.pdf-editor-overlay__ink {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  color: var(--office-foreground);
  pointer-events: none;
}

.pdf-editor-proposals,
.pdf-editor-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-proposals__head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  font-size: var(--office-text-xs);
}

.pdf-editor-proposals__actions,
.pdf-editor-list-item__actions {
  display: flex;
  align-items: center;
  gap: 4px;
}

.pdf-editor-list-item {
  display: flex;
  align-items: flex-start;
  justify-content: space-between;
  gap: 8px;
  padding: 8px 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  font-size: var(--office-text-xs);
  cursor: pointer;
}

.pdf-editor-list-item[data-selected="true"] {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
}

.pdf-editor-list-item__meta {
  flex: 1 1 auto;
  min-inline-size: 0;
}

.pdf-editor-list-item__meta p {
  margin: 2px 0 0;
  color: var(--office-foreground);
  word-break: break-word;
}

.pdf-editor-list-item__author {
  color: var(--office-muted-foreground);
  font-weight: 500;
}

.pdf-editor-signature-item {
  display: flex;
  align-items: center;
  justify-content: center;
  inline-size: 100%;
  padding: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  cursor: pointer;
}

.pdf-editor-signature-item[data-active="true"] {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
}

.pdf-editor-signature-item img {
  max-inline-size: 100%;
  max-block-size: 56px;
  object-fit: contain;
}

.pdf-editor-field {
  display: flex;
  flex-direction: column;
  gap: 4px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-field input:not([type="checkbox"]),
.pdf-editor-field select {
  inline-size: 100%;
  block-size: 28px;
  padding: 0 9px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.pdf-editor-field input:not([type="checkbox"]):hover:not(:disabled),
.pdf-editor-field select:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.pdf-editor-field input:not([type="checkbox"]):focus-visible,
.pdf-editor-field select:focus-visible {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-editor-field input[type="checkbox"] {
  inline-size: 16px;
  block-size: 16px;
  accent-color: var(--office-app-accent);
  cursor: pointer;
}

/* ── Portalled search, menu, zoom & dialog ────────────────────────────── */
.pdf-editor-search,
.pdf-editor-menu,
.pdf-editor-zoom-menu {
  z-index: 80;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-panel-surface);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-pop);
}

.pdf-editor-search {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 8px;
}

.pdf-editor-search__input {
  inline-size: 100%;
  block-size: 28px;
  padding: 0 9px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-search__input:focus-visible {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-editor-search__row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
}

.pdf-editor-search__result {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-search__actions {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.pdf-editor-search__icon {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 26px;
  block-size: 26px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
}

.pdf-editor-search__icon:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.pdf-editor-menu,
.pdf-editor-zoom-menu {
  display: flex;
  flex-direction: column;
  gap: 1px;
  padding: 4px;
}

.pdf-editor-menu__label {
  padding: 6px 8px;
  overflow: hidden;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-editor-menu__sep {
  block-size: var(--office-hairline);
  margin: 4px -4px;
  background: var(--office-border);
}

.pdf-editor-menu__item,
.pdf-editor-zoom-menu__item {
  display: flex;
  align-items: center;
  gap: 8px;
  inline-size: 100%;
  min-block-size: 28px;
  padding: 4px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  text-align: start;
  cursor: pointer;
}

.pdf-editor-menu__item kbd {
  margin-inline-start: auto;
  color: var(--office-muted-foreground);
  font-family: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-menu__item:hover:not(:disabled),
.pdf-editor-zoom-menu__item:hover {
  background: var(--office-chrome-card-hover);
}

.pdf-editor-menu__item:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.pdf-editor-menu__radio {
  inline-size: 12px;
  block-size: 12px;
  border: var(--office-hairline) solid var(--office-border-strong);
  border-radius: var(--office-radius-full);
}

.pdf-editor-menu__item[aria-checked="true"] .pdf-editor-menu__radio {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent);
}

.pdf-editor-zoom-menu__check {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 14px;
  color: var(--office-app-accent);
}

.pdf-editor-dialog {
  position: fixed;
  inset: 0;
  z-index: 90;
  background: color-mix(in oklab, var(--office-foreground) 32%, transparent);
  backdrop-filter: blur(4px);
  pointer-events: auto;
}

.pdf-editor-dialog__viewport {
  display: grid;
  inline-size: 100%;
  block-size: 100%;
  grid-template-rows: 1fr auto 3fr;
  justify-items: center;
  padding: 16px;
}

.pdf-editor-dialog__card {
  display: flex;
  flex-direction: column;
  grid-row: 2;
  inline-size: min(512px, 100%);
  max-block-size: 100%;
  min-block-size: 0;
  overflow: hidden;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xl);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-pop);
}

.pdf-editor-dialog__card--shortcuts {
  inline-size: min(448px, 100%);
}

.pdf-editor-dialog__head {
  display: flex;
  flex: none;
  align-items: flex-start;
  justify-content: space-between;
  gap: 12px;
  padding: 16px 20px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
}

.pdf-editor-dialog__head h2 {
  margin: 0;
  color: var(--office-foreground);
  font-size: var(--office-text-base);
  font-weight: 600;
}

.pdf-editor-dialog__head p {
  margin: 4px 0 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-dialog__close {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 28px;
  block-size: 28px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
}

.pdf-editor-dialog__close:hover {
  background: var(--office-chrome-card-hover);
}

.pdf-editor-dialog__body {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  gap: 14px;
  min-block-size: 0;
  overflow: auto;
  padding: 16px 20px;
}

.pdf-editor-dialog__section {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-dialog__section h3 {
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
}

.pdf-editor-details,
.pdf-editor-shortcuts {
  display: flex;
  flex-direction: column;
  gap: 6px;
  margin: 0;
  font-size: var(--office-text-xs);
}

.pdf-editor-details > div,
.pdf-editor-shortcuts > div {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
}

.pdf-editor-details dt {
  flex: none;
  inline-size: 72px;
  color: var(--office-muted-foreground);
}

.pdf-editor-details dd {
  flex: 1 1 auto;
  margin: 0;
}

.pdf-editor-shortcuts {
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
}

.pdf-editor-shortcuts > div {
  block-size: 28px;
  padding: 0 12px;
  border-block-end: var(--office-hairline) solid var(--office-border);
  font-size: var(--office-text-sm);
}

.pdf-editor-shortcuts > div:last-child {
  border-block-end: 0;
}

.pdf-editor-shortcuts dd {
  display: flex;
  gap: 4px;
  margin: 0;
}

.pdf-editor-shortcuts kbd {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  block-size: 20px;
  padding: 0 5px;
  border-radius: var(--office-radius-sm);
  background: var(--office-muted);
  font-family: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-dialog__foot {
  display: flex;
  flex: none;
  justify-content: flex-end;
  gap: 8px;
  padding: 10px 20px;
  border-block-start: var(--office-hairline) solid var(--office-border-subtle);
}

@media (max-width: 1120px) {
  .pdf-editor-meta__file,
  .pdf-editor-page__label {
    display: none;
  }
}

@media (max-width: 1280px) {
  .pdf-editor :deep(.office-ribbon__qa-labeled span) {
    display: none;
  }
}

@media (max-width: 639px) {
  .pdf-editor-dialog__viewport {
    grid-template-rows: 1fr auto;
    padding: 0;
    padding-block-start: 48px;
  }

  .pdf-editor-dialog__card {
    inline-size: 100%;
    border-inline: 0;
    border-block-end: 0;
    border-radius: 0;
  }
}
</style>

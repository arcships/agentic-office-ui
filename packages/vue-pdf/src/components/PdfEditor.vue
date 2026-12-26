<script setup lang="ts">
/**
 * PDF editor shell (issue #250).
 *
 * Layout source: `extend-hq/ui@70fe70c6` `apps/v4/components/extend/pdf-editor.tsx`
 * (`PDFEditor`, :4069) and its shared toolbar/ribbon primitives. The default
 * annotate state mirrors the upstream docs preview: a 48px toolbar, a 45px
 * ribbon (`49px` stacked below 640px), no side panels, and the page rendered at
 * `fit-width`. Editing commands are staged on top of the shipped `PdfViewer`
 * raster pipeline; the PDF engine remains EmbedPDF/PDFium.
 */
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import {
  ArrowDown01Icon,
  ArrowLeft01Icon,
  ArrowRight01Icon,
  ArrowUpDownIcon,
  ArrowUpRight01Icon,
  Book01Icon,
  BrushIcon,
  BubbleChatIcon,
  Camera01Icon,
  Cancel01Icon,
  CheckmarkSquare01Icon,
  ChevronLeftIcon,
  ChevronRightIcon,
  CircleIcon,
  CommentAdd01Icon,
  Cursor01Icon,
  CursorTextIcon,
  Delete02Icon,
  Download01Icon,
  FullScreenIcon,
  GridViewIcon,
  HandIcon,
  HighlighterIcon,
  Image01Icon,
  InformationCircleIcon,
  InputTextIcon,
  KeyboardIcon,
  Layers01Icon,
  LeftToRightListBulletIcon,
  Link02Icon,
  ListTreeIcon,
  MessageMultiple01Icon,
  MinusSignCircleIcon,
  MinusSignIcon,
  MoreHorizontalIcon,
  PaperclipIcon,
  Pen01Icon,
  PlusSignCircleIcon,
  PlusSignIcon,
  PolygonIcon,
  PrinterIcon,
  RadioButtonIcon,
  Redo02Icon,
  ReplaceIcon,
  RotateClockwiseIcon,
  Search01Icon,
  Shield01Icon,
  SidebarLeftIcon,
  SidebarRightIcon,
  SignatureIcon,
  SlidersHorizontalIcon,
  SplinePointerIcon,
  SquareIcon,
  Stamp01Icon,
  StampIcon,
  StickyNote01Icon,
  TextIcon,
  TextStrikethroughIcon,
  TextUnderlineIcon,
  Tick02Icon,
  Undo02Icon,
  UnfoldMoreIcon,
  Upload01Icon,
  ViewIcon,
  ViewOffIcon,
  WaveIcon,
  ZoomInAreaIcon,
} from "@hugeicons/core-free-icons"
import { resolveOfficeMessages, type OfficeMessages } from "@arcships/office-interaction"
import { HugeIcon, OfficeButton, OfficeIconButton, SignaturePad } from "@arcships/vue-ui"
import PdfViewer from "./PdfViewer.vue"
import { pdfDisplayPointToCanonical } from "../pdf/pdf-coordinate-transform"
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
} from "../pdf/pdf-render-runtime"
import type {
  PdfEditorFeatureFlags,
  PdfEditorLeftPanel,
  PdfEditorMode,
  PdfEditorProps,
  PdfEditorRightPanel,
  PdfZoomLevel,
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

const m = computed<OfficeMessages>(() => resolveOfficeMessages(props.locale, undefined))
const ui = computed(() => m.value.pdf.editor)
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

const modes: { id: PdfEditorMode; labelKey: string; icon: typeof ViewIcon }[] = [
  { id: "view", labelKey: "pdf.editor.modes.view", icon: ViewIcon },
  { id: "annotate", labelKey: "pdf.editor.modes.annotate", icon: Pen01Icon },
  { id: "sign", labelKey: "pdf.editor.modes.sign", icon: SignatureIcon },
  { id: "forms", labelKey: "pdf.editor.modes.forms", icon: InputTextIcon },
  { id: "redact", labelKey: "pdf.editor.modes.redact", icon: ViewOffIcon },
]

const annotationGroups: {
  id: string
  tools: { id: string; labelKey: string; hintKey?: string; icon: typeof ViewIcon }[]
}[] = [
  {
    id: "markup",
    tools: [
      { id: "highlight", labelKey: "pdf.editor.tools.highlight",
        hintKey: "pdf.editor.hints.selectTextToHighlight", icon: HighlighterIcon },
      { id: "underline", labelKey: "pdf.editor.tools.underline",
        hintKey: "pdf.editor.hints.selectTextToUnderline", icon: TextUnderlineIcon },
      { id: "strikeout", labelKey: "pdf.editor.tools.strikethrough",
        hintKey: "pdf.editor.hints.selectTextToStrikeThrough", icon: TextStrikethroughIcon },
      { id: "squiggly", labelKey: "pdf.editor.tools.squiggly",
        hintKey: "pdf.editor.hints.selectTextForSquiggly", icon: WaveIcon },
    ],
  },
  {
    id: "draw",
    tools: [
      { id: "ink", labelKey: "pdf.editor.tools.pen",
        hintKey: "pdf.editor.hints.drawFreehand", icon: Pen01Icon },
      { id: "inkHighlighter", labelKey: "pdf.editor.tools.highlighterPen",
        hintKey: "pdf.editor.hints.drawTranslucentHighlighter", icon: BrushIcon },
    ],
  },
  {
    id: "text",
    tools: [
      { id: "freeText", labelKey: "pdf.editor.tools.textBox",
        hintKey: "pdf.editor.hints.clickOrDragToAddText", icon: TextIcon },
      { id: "freeTextCallout", labelKey: "pdf.editor.tools.callout",
        hintKey: "pdf.editor.hints.dragToAddCallout", icon: BubbleChatIcon },
      { id: "textComment", labelKey: "pdf.editor.tools.stickyNote",
        hintKey: "pdf.editor.hints.clickToAddNote", icon: StickyNote01Icon },
    ],
  },
  {
    id: "shapes",
    tools: [
      { id: "square", labelKey: "pdf.editor.tools.rectangle", icon: SquareIcon },
      { id: "circle", labelKey: "pdf.editor.tools.ellipse", icon: CircleIcon },
      { id: "line", labelKey: "pdf.editor.tools.line", icon: MinusSignIcon },
      { id: "lineArrow", labelKey: "pdf.editor.tools.arrow", icon: ArrowUpRight01Icon },
      { id: "polyline", labelKey: "pdf.editor.tools.polyline",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: SplinePointerIcon },
      { id: "polygon", labelKey: "pdf.editor.tools.polygon",
        hintKey: "pdf.editor.hints.clickToAddPoints", icon: PolygonIcon },
    ],
  },
  {
    id: "insert",
    tools: [
      { id: "stamp", labelKey: "pdf.editor.tools.image",
        hintKey: "pdf.editor.hints.clickPageToPlaceImage", icon: Image01Icon },
      { id: "link", labelKey: "pdf.editor.tools.linkArea",
        hintKey: "pdf.editor.hints.dragToAddLink", icon: Link02Icon },
      { id: "insertText", labelKey: "pdf.editor.tools.insertTextMark",
        hintKey: "pdf.editor.hints.selectTextInsertionPoint", icon: CursorTextIcon },
      { id: "replaceText", labelKey: "pdf.editor.tools.replaceTextMark",
        hintKey: "pdf.editor.hints.selectTextReplacement", icon: ReplaceIcon },
    ],
  },
]

const viewer = ref<InstanceType<typeof PdfViewer> | null>(null)
const rootRef = ref<HTMLElement | null>(null)
const toolbarScroll = ref<HTMLElement | null>(null)
const ribbonScroll = ref<HTMLElement | null>(null)
const moreRoot = ref<HTMLElement | null>(null)
const searchRoot = ref<HTMLElement | null>(null)
const uploadInput = ref<HTMLInputElement | null>(null)
const rootWidth = ref(0)
const mode = ref<PdfEditorMode>(props.defaultMode)
const leftPanel = ref<PdfEditorLeftPanel | null>(null)
const rightPanel = ref<PdfEditorRightPanel | null>(null)
const activePage = ref(1)
const pageCount = ref(0)
const zoom = ref(1)
const rotation = ref(0)
const documentState = ref<"loading" | "ready" | "error">("loading")
const source = ref<{ kind: "url"; url: string } | undefined>(
  props.src ? { kind: "url", url: props.src } : undefined,
)
const activeTool = ref<string | null>(null)
const formDesignMode = ref(false)
const searchOpen = ref(false)
const searchQuery = ref("")
const searchResult = ref("")
const moreOpen = ref(false)
const dialog = ref<"properties" | "shortcuts" | "signature" | null>(null)
const appliedRedactions = ref(0)
const annotationsList = ref<readonly PdfRenderAnnotation[]>([])
const formFieldsList = ref<readonly PdfRenderAnnotation[]>([])
const pendingRedactList = ref<readonly PdfRenderAnnotation[]>([])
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
  if (!runtime || !doc || typeof runtime.getPageAnnotations !== "function") {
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
    const created = await runtime.createAnnotation(doc, pageIndex, input, {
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
      contents: "Note",
    })
    return
  }
  if (tool === "freeText" || tool === "freeTextCallout") {
    await createAnnotationAt(drag.pageIndex, {
      kind: "freeText",
      rect: { x: minX, y: minY, width: Math.max(width, 140), height: Math.max(height, 36) },
      contents: "Text",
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
  title: "anonymous",
  author: "anonymous",
  subject: "unspecified",
  keywords: "",
  creator: "unspecified",
  producer: "ReportLab PDF Library - (opensource)",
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
  (next) => { mode.value = next },
)

watch(activePage, (page) => { pageInput.value = String(page) })

let resizeObserver: ResizeObserver | undefined

/**
 * Reproduce the upstream ScrollArea edge fade: when the toolbar/ribbon row
 * overflows, the last `min(24px, overflow)` pixels fade out. Reference uses
 * `mask-r-from-[calc(100%-min(1.5rem,overflow))]`.
 */
function updateScrollFades(): void {
  for (const element of [toolbarScroll.value, ribbonScroll.value]) {
    if (!element || typeof element.scrollWidth !== "number") continue
    const overflow = Math.max(0, element.scrollWidth - element.clientWidth)
    const fade = Math.min(24, overflow)
    element.style.setProperty("--pdf-editor-fade-right", `${fade}px`)
    element.dataset.scrollFade = fade > 0 ? "right" : "none"
  }
}

function scheduleFadeUpdate(): void {
  void nextTick(() => {
    if (typeof requestAnimationFrame === "function") {
      requestAnimationFrame(() => updateScrollFades())
    } else {
      updateScrollFades()
    }
  })
}

watch([mode, pageCount, rootWidth], scheduleFadeUpdate)

onMounted(() => {
  const element = rootRef.value
  if (!element) return
  rootWidth.value = element.clientWidth
  if (typeof ResizeObserver === "function") {
    resizeObserver = new ResizeObserver((entries) => {
      const entry = entries[0]
      if (entry) rootWidth.value = entry.contentRect.width
      updateScrollFades()
    })
    resizeObserver.observe(element)
  }
  scheduleFadeUpdate()
  document.addEventListener("pointerdown", onDocumentPointerDown)
})

onBeforeUnmount(() => {
  revokeUploadedObjectUrl()
  resizeObserver?.disconnect()
  resizeObserver = undefined
  document.removeEventListener("pointerdown", onDocumentPointerDown)
})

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
  if (moreOpen.value && morePopup.value?.contains(target)) return
}

function setMode(next: PdfEditorMode): void {
  if (mode.value === next) return
  mode.value = next
  activeTool.value = null
  // Upstream opens the mode's detail panel when the user switches mode; the
  // initial render starts with every panel closed.
  if (next === "annotate") rightPanel.value = "properties"
  else if (next === "view") rightPanel.value = null
  else if (next === "sign") rightPanel.value = "signatures"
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
  if (!element) return {}
  const rect = element.getBoundingClientRect()
  const left = Math.max(5, Math.min(rect.right - width, window.innerWidth - width - 5))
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
    const width = compact.value ? 134 : 123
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
  // Resolve fit modes after the document has produced a page box and the
  // host has finished laying the editor out; the first render can run before
  // the scroll frame reports its final width.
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
  if (!query) {
    searchResult.value = ""
    return
  }
  searchResult.value = await viewer.value?.search(query) ?? ""
}

function closeSearch(): void {
  searchOpen.value = false
  searchQuery.value = ""
  searchResult.value = ""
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

const leftTabs: { id: PdfEditorLeftPanel; labelKey: string; icon: typeof ViewIcon }[] = [
  { id: "thumbnails", labelKey: "pdf.editor.panels.pages", icon: GridViewIcon },
  { id: "outline", labelKey: "pdf.editor.panels.outline", icon: ListTreeIcon },
  { id: "attachments", labelKey: "pdf.editor.panels.files", icon: PaperclipIcon },
  { id: "pages", labelKey: "pdf.editor.panels.organize", icon: Layers01Icon },
]

const rightTabs: { id: PdfEditorRightPanel; labelKey: string; icon: typeof ViewIcon }[] = [
  { id: "properties", labelKey: "pdf.editor.panels.properties", icon: SlidersHorizontalIcon },
  { id: "comments", labelKey: "pdf.editor.panels.comments", icon: MessageMultiple01Icon },
  { id: "redactions", labelKey: "pdf.editor.panels.redactions", icon: ViewOffIcon },
  { id: "stamps", labelKey: "pdf.editor.panels.stamps", icon: Stamp01Icon },
  { id: "signatures", labelKey: "pdf.editor.panels.signatures", icon: SignatureIcon },
  { id: "forms", labelKey: "pdf.editor.panels.formFields", icon: InputTextIcon },
]
</script>

<template>
  <div
    ref="rootRef"
    data-slot="pdf-editor"
    data-testid="pdf-editor"
    :data-mode="mode"
    :data-state="documentState"
    :data-office-theme="props.isDark ? 'dark' : 'light'"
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

      <fieldset v-if="props.showToolbar" :disabled="controlsDisabled" class="pdf-editor__fieldset">
        <div
          data-slot="pdf-editor-toolbar"
          class="pdf-editor-toolbar"
          :class="{ 'pdf-editor-toolbar--compact': compact }"
        >
          <div class="pdf-editor-toolbar__start" :class="{ 'pdf-editor-toolbar__start--compact': compact }">
            <span class="pdf-editor-tooltip-wrap">
              <OfficeIconButton
                size="icon-sm"
                variant="ghost"
                :label="ui.toolbar.pagesSidebar"
                :active="leftPanel !== null"
                :disabled="controlsDisabled"
                @click="toggleLeftPanel('thumbnails')"
              >
                <HugeIcon :icon="SidebarLeftIcon" class="pdf-editor-icon" />
              </OfficeIconButton>
              <span class="pdf-editor-tooltip" aria-hidden="true">{{ ui.toolbar.pagesSidebar }}</span>
            </span>
            <div class="pdf-editor-page">
              <span>{{ ui.toolbar.page }}</span>
              <input
                v-if="pageEditing"
                ref="pageInputRef"
                v-model="pageInput"
                class="pdf-editor-page__input"
                type="number"
                inputmode="numeric"
                min="1"
                :max="pageCount || 1"
                :disabled="controlsDisabled"
                :aria-label="ui.toolbar.pageNumber"
                @change="commitPage"
                @blur="finishPageEdit"
                @keydown.enter.prevent="commitPage(); finishPageEdit()"
                @keydown.esc.prevent="pageInput = String(activePage); finishPageEdit()"
              />
              <button
                v-else
                type="button"
                class="pdf-editor-page__button"
                :aria-label="pageEditAria"
                :disabled="controlsDisabled"
                @click="startPageEdit"
              >{{ activePage }}</button>
              <span>{{ ui.toolbar.of }} {{ pageCount || 0 }}</span>
            </div>
          </div>

          <div
            class="pdf-editor-toolbar__scroll"
            :class="{ 'pdf-editor-toolbar__scroll--compact': compact }"
          >
            <div
              ref="toolbarScroll"
              class="pdf-editor-toolbar__viewport"
            >
            <div
              class="pdf-editor-toolbar__row"
              :class="{ 'pdf-editor-toolbar__row--compact': compact }"
            >
              <div class="pdf-editor-group">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.undo"
                  :disabled="controlsDisabled || !canUndo"
                  @click="handleUndo"
                >
                  <HugeIcon :icon="Undo02Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.redo"
                  :disabled="controlsDisabled || !canRedo"
                  @click="handleRedo"
                >
                  <HugeIcon :icon="Redo02Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <div class="pdf-editor-group">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.zoomOut"
                  :disabled="!canZoomOut"
                  @click="stepZoom(-1)"
                >
                  <HugeIcon :icon="MinusSignCircleIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span
                  ref="zoomRoot"
                  class="pdf-editor-zoom"
                  :data-disabled="controlsDisabled ? 'true' : undefined"
                >
                  <button
                    type="button"
                    class="pdf-editor-zoom__trigger"
                    :disabled="controlsDisabled"
                    :aria-label="ui.toolbar.zoomLevel"
                    :aria-expanded="zoomMenuOpen"
                    aria-haspopup="listbox"
                    @click="toggleZoomMenu"
                  >
                    <span class="pdf-editor-zoom__value">{{ zoomPercent }}%</span>
                    <HugeIcon :icon="ArrowDown01Icon" class="pdf-editor-zoom__icon" />
                  </button>
                </span>
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.zoomIn"
                  :disabled="!canZoomIn"
                  @click="stepZoom(1)"
                >
                  <HugeIcon :icon="PlusSignCircleIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <div class="pdf-editor-group">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.rotateCounterclockwise"
                  :disabled="controlsDisabled"
                  @click="viewer?.rotateBy(-1)"
                >
                  <HugeIcon :icon="RotateClockwiseIcon" class="pdf-editor-icon pdf-editor-icon--mirror" />
                </OfficeIconButton>
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.rotateClockwise"
                  :disabled="controlsDisabled"
                  @click="viewer?.rotateBy(1)"
                >
                  <HugeIcon :icon="RotateClockwiseIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </div>
              <span class="pdf-editor-sep" role="separator" />
              <span ref="searchRoot" class="pdf-editor-popover-wrap">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.search"
                  :active="searchOpen"
                  :disabled="controlsDisabled"
                  :aria-expanded="searchOpen"
                  @click="toggleSearch"
                >
                  <HugeIcon :icon="Search01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </span>
              <OfficeIconButton
                size="icon-sm"
                variant="ghost"
                :label="ui.toolbar.detailsPanel"
                :active="rightPanel !== null"
                :disabled="controlsDisabled"
                @click="toggleRightPanel('properties')"
              >
                <HugeIcon :icon="SidebarRightIcon" class="pdf-editor-icon" />
              </OfficeIconButton>
              <span class="pdf-editor-sep" role="separator" />
              <OfficeIconButton
                v-if="props.showDownload"
                size="icon-sm"
                variant="ghost"
                :label="ui.toolbar.download"
                :disabled="controlsDisabled"
                @click="download"
              >
                <HugeIcon :icon="Download01Icon" class="pdf-editor-icon" />
              </OfficeIconButton>
              <span ref="moreRoot" class="pdf-editor-popover-wrap">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.toolbar.moreActions"
                  :active="moreOpen"
                  aria-haspopup="menu"
                  :aria-expanded="moreOpen"
                  @click="toggleMore"
                >
                  <HugeIcon :icon="MoreHorizontalIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </span>
            </div>
            </div>
          </div>
        </div>

        <div data-slot="pdf-editor-ribbon" class="pdf-editor-ribbon">
          <div class="pdf-editor-mode" :class="{ 'pdf-editor-mode--compact': compact }">
            <button
              v-for="entry in modes"
              :key="entry.id"
              type="button"
              class="pdf-editor-mode__button"
              :class="{ 'pdf-editor-mode__button--active': mode === entry.id }"
              :aria-pressed="mode === entry.id"
              :title="t(entry.labelKey)"
              @click="setMode(entry.id)"
            >
              <HugeIcon :icon="entry.icon" class="pdf-editor-mode__icon" />
              <span v-if="!compact">{{ t(entry.labelKey) }}</span>
            </button>
          </div>
          <span class="pdf-editor-sep pdf-editor-sep--mode" role="separator" />
          <div ref="ribbonScroll" class="pdf-editor-ribbon__scroll">
            <div
              class="pdf-editor-ribbon__row"
              :class="{ 'pdf-editor-ribbon__row--compact': compact }"
            >
              <template v-if="mode === 'annotate'">
                <OfficeIconButton
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.tools.select"
                  :active="activeTool === null"
                  :disabled="controlsDisabled"
                  @click="activeTool = null"
                >
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <template v-for="group in annotationGroups" :key="group.id">
                  <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                  <OfficeIconButton
                    v-for="tool in group.tools"
                    :key="tool.id"
                    size="icon-sm"
                    variant="ghost"
                    :label="tool.hintKey ? `${t(tool.labelKey)} · ${t(tool.hintKey)}` : t(tool.labelKey)"
                    :active="activeTool === tool.id"
                    :disabled="controlsDisabled || !resolvedFeatures.annotate"
                    @click="toggleTool(tool.id)"
                  >
                    <HugeIcon :icon="tool.icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </template>
                <OfficeIconButton
                  v-if="resolvedFeatures.stamps"
                  size="icon-sm"
                  variant="ghost"
                  :label="ui.tools.rubberStamps"
                  :active="rightPanel === 'stamps'"
                  :disabled="controlsDisabled"
                  @click="toggleRightPanel('stamps')"
                >
                  <HugeIcon :icon="StampIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <div class="pdf-editor-ribbon__tail">
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.deleteSelected"
                    :disabled="controlsDisabled || !selectedAnnotationId"
                    @click="deleteSelectedAnnotation"
                  >
                    <HugeIcon :icon="Delete02Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.comments"
                    data-testid="pdf-editor-comments"
                    :active="rightPanel === 'comments'"
                    :disabled="controlsDisabled"
                    @click="toggleRightPanel('comments')"
                  >
                    <HugeIcon :icon="CommentAdd01Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.properties"
                    :active="rightPanel === 'properties'"
                    :disabled="controlsDisabled"
                    @click="toggleRightPanel('properties')"
                  >
                    <HugeIcon :icon="SlidersHorizontalIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </div>
              </template>
              <template v-else-if="mode === 'view'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.handTool" @click="toggleTool('hand')">
                  <HugeIcon :icon="HandIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.zoomToArea" @click="toggleTool('zoomArea')">
                  <HugeIcon :icon="ZoomInAreaIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton v-if="resolvedFeatures.capture" size="icon-sm" variant="ghost" :label="ui.tools.captureArea" @click="toggleTool('capture')">
                  <HugeIcon :icon="Camera01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <span class="pdf-editor-ribbon__select"><HugeIcon :icon="Book01Icon" class="pdf-editor-icon" />Single page</span>
                <span class="pdf-editor-ribbon__select">Scroll down</span>
              </template>
              <template v-else-if="mode === 'sign'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.signature" :active="activeTool === 'signature'" @click="toggleTool('signature')">
                  <HugeIcon :icon="SignatureIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.initials" :active="activeTool === 'initials'" @click="toggleTool('initials')">
                  <HugeIcon :icon="TextIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
              </template>
              <template v-else-if="mode === 'forms'">
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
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
                <template v-if="formDesignMode">
                  <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.textField" :active="activeTool === 'formTextField'" @click="toggleTool('formTextField')">
                    <HugeIcon :icon="InputTextIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.checkbox" :active="activeTool === 'formCheckbox'" @click="toggleTool('formCheckbox')">
                    <HugeIcon :icon="CheckmarkSquare01Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.radioButton" :active="activeTool === 'formRadioButton'" @click="toggleTool('formRadioButton')">
                    <HugeIcon :icon="RadioButtonIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.combobox" :active="activeTool === 'formCombobox'" @click="toggleTool('formCombobox')">
                    <HugeIcon :icon="UnfoldMoreIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.listbox" :active="activeTool === 'formListbox'" @click="toggleTool('formListbox')">
                    <HugeIcon :icon="LeftToRightListBulletIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </template>
                <div class="pdf-editor-ribbon__tail">
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.deleteSelected"
                    :disabled="controlsDisabled || !selectedAnnotationId"
                    @click="deleteSelectedAnnotation"
                  >
                    <HugeIcon :icon="Delete02Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.panels.formFields"
                    :active="rightPanel === 'forms'"
                    @click="toggleRightPanel('forms')"
                  >
                    <HugeIcon :icon="InputTextIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.properties"
                    :active="rightPanel === 'properties'"
                    @click="toggleRightPanel('properties')"
                  >
                    <HugeIcon :icon="SlidersHorizontalIcon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </div>
              </template>
              <template v-else>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.select" :active="activeTool === null" @click="activeTool = null">
                  <HugeIcon :icon="Cursor01Icon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.redact" @click="toggleTool('redact')">
                  <HugeIcon :icon="ViewOffIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.markText" @click="toggleTool('redactSelection')">
                  <HugeIcon :icon="TextStrikethroughIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <OfficeIconButton size="icon-sm" variant="ghost" :label="ui.tools.markArea" @click="toggleTool('redactArea')">
                  <HugeIcon :icon="CursorTextIcon" class="pdf-editor-icon" />
                </OfficeIconButton>
                <span class="pdf-editor-sep pdf-editor-sep--ribbon" role="separator" />
                <span class="pdf-editor-badge">{{ t("pdf.editor.badge.pending").replace("{count}", String(appliedRedactions)) }}</span>
                <OfficeButton size="sm" :disabled="appliedRedactions === 0 || isMutating" @click="applyRedactions">{{ ui.badge.applyAll }}</OfficeButton>
                <OfficeButton size="sm" variant="ghost" :disabled="appliedRedactions === 0 || isMutating" @click="clearPendingRedactions">{{ ui.badge.clear }}</OfficeButton>
              </template>
            </div>
          </div>
        </div>
      </fieldset>

      <div class="pdf-editor__workspace">
        <aside v-if="leftPanel" class="pdf-editor__side pdf-editor__side--left" data-slot="pdf-editor-left-panel">
          <div class="pdf-editor-panel__tabs">
            <div class="pdf-editor-panel__tab-list" role="tablist" :aria-label="ui.toolbar.pagesSidebar">
              <button
                v-for="tab in leftTabs"
                :key="tab.id"
                type="button"
                class="pdf-editor-panel__tab pdf-editor-panel__tab--icon"
                role="tab"
                :title="t(tab.labelKey)"
                :aria-label="t(tab.labelKey)"
                :aria-selected="leftPanel === tab.id"
                :data-active="leftPanel === tab.id ? 'true' : undefined"
                @click="leftPanel = tab.id"
              >
                <HugeIcon :icon="tab.icon" class="pdf-editor-icon" />
              </button>
            </div>
            <button type="button" class="pdf-editor-panel__close" :aria-label="ui.panels.closeSidebar" @click="leftPanel = null">
              <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
            </button>
          </div>
          <div
            v-if="leftPanel === 'thumbnails'"
            class="pdf-editor-panel__body pdf-editor-panel__body--thumbnails"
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
              :aria-label="`Page ${page}`"
              :data-active="activePage === page ? 'true' : undefined"
              @click="viewer?.setActivePage(page)"
            >
              <span class="pdf-editor-thumb__image">
                <img v-if="thumbnailUrls[page]" :src="thumbnailUrls[page]" :alt="`Page ${page}`" />
                <span v-else class="pdf-editor-thumb__placeholder" />
              </span>
              <span class="pdf-editor-thumb__label">{{ page }}</span>
            </button>
          </div>
          <div v-else class="pdf-editor-panel__body">
            <p class="pdf-editor-panel__hint">{{ t(`pdf.editor.panels.${leftPanel}`) }}</p>
          </div>
        </aside>

        <div class="pdf-editor__document">
          <PdfViewer
            ref="viewer"
            :source="source"
            :url-policy="resolvedUrlPolicy"
            :class-name="'pdf-editor-viewer'"
            :show-toolbar="false"
            :show-status-bar="false"
            :default-zoom="props.defaultZoom"
            :min-zoom="0.1"
            :max-zoom="8"
            :file-name="props.fileName"
            :is-dark="props.isDark"
            :locale="props.locale"
            @document-load-success="onDocumentLoadSuccess"
            @document-load-error="onDocumentLoadError"
            @active-page-change="onActivePageChange"
            @zoom-change="zoom = $event"
            @rotation-change="rotation = $event"
          >
            <template #page-overlay="{ page, pageIndex, zoom: pageZoom, rotation: pageRotation }">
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

        <aside v-if="rightPanel" class="pdf-editor__side pdf-editor__side--right" data-slot="pdf-editor-right-panel">
          <div class="pdf-editor-panel__tabs">
            <div class="pdf-editor-panel__tab-list" role="tablist" :aria-label="ui.toolbar.detailsPanel">
              <button
                v-for="tab in rightTabs"
                :key="tab.id"
                type="button"
                class="pdf-editor-panel__tab pdf-editor-panel__tab--icon"
                role="tab"
                :title="t(tab.labelKey)"
                :aria-label="t(tab.labelKey)"
                :aria-selected="rightPanel === tab.id"
                :data-active="rightPanel === tab.id ? 'true' : undefined"
                @click="rightPanel = tab.id"
              >
                <HugeIcon :icon="tab.icon" class="pdf-editor-icon" />
              </button>
            </div>
            <button type="button" class="pdf-editor-panel__close" :aria-label="ui.panels.closeDetails" @click="rightPanel = null">
              <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
            </button>
          </div>
          <div v-if="rightPanel === 'properties'" class="pdf-editor-panel__body pdf-editor-panel__body--empty">
            <div class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><HugeIcon :icon="SlidersHorizontalIcon" /></span>
              <strong>{{ ui.panels.nothingSelected }}</strong>
              <p>{{ ui.panels.nothingSelectedDescription }}</p>
            </div>
          </div>
          <div v-else-if="rightPanel === 'comments'" class="pdf-editor-panel__body" :class="{ 'pdf-editor-panel__body--empty': !annotationsList.length && !pendingProposals.length }">
            <template v-if="pendingProposals.length || annotationsList.length">
              <div v-if="pendingProposals.length" class="pdf-editor-proposals">
                <div class="pdf-editor-proposals__head">
                  <strong>Pending ({{ pendingProposals.length }})</strong>
                  <div class="pdf-editor-proposals__actions">
                    <OfficeButton size="sm" variant="outline" @click="agentSession.acceptAllProposals()">Accept all</OfficeButton>
                    <OfficeButton size="sm" variant="ghost" @click="agentSession.rejectAllProposals()">Reject all</OfficeButton>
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
                  @click="selectedAnnotationId = annot.id"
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
                    <HugeIcon :icon="Delete02Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </div>
              </div>
            </template>
            <div v-else class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><HugeIcon :icon="MessageMultiple01Icon" /></span>
              <strong>{{ ui.panels.noComments }}</strong>
              <p>{{ ui.panels.noCommentsDescription }}</p>
            </div>
          </div>
          <div v-else-if="rightPanel === 'redactions'" class="pdf-editor-panel__body" :class="{ 'pdf-editor-panel__body--empty': !pendingRedactList.length }">
            <template v-if="pendingRedactList.length">
              <div class="pdf-editor-panel__action pdf-editor-panel__action--row">
                <OfficeButton size="sm" :disabled="isMutating" @click="applyRedactions">{{ ui.badge.applyAll }}</OfficeButton>
                <OfficeButton size="sm" variant="outline" :disabled="isMutating" @click="clearPendingRedactions">{{ ui.badge.clear }}</OfficeButton>
              </div>
              <div class="pdf-editor-list">
                <div v-for="redact in pendingRedactList" :key="redact.id" class="pdf-editor-list-item">
                  <div class="pdf-editor-list-item__meta">
                    <span class="pdf-editor-list-item__author">Redaction · p.{{ redact.pageIndex + 1 }}</span>
                    <p v-if="redact.overlayText">{{ redact.overlayText }}</p>
                  </div>
                  <OfficeIconButton
                    size="icon-sm"
                    variant="ghost"
                    :label="ui.tools.deleteSelected"
                    @click="removeAnnotationById(redact.pageIndex, redact.id)"
                  >
                    <HugeIcon :icon="Delete02Icon" class="pdf-editor-icon" />
                  </OfficeIconButton>
                </div>
              </div>
            </template>
            <div v-else class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><HugeIcon :icon="ViewOffIcon" /></span>
              <strong>{{ ui.panels.noRedactions }}</strong>
              <p>{{ ui.panels.noRedactionsDescription }}</p>
            </div>
          </div>
          <div v-else-if="rightPanel === 'signatures'" class="pdf-editor-panel__body pdf-editor-panel__body--empty pdf-editor-panel__body--signatures">
            <div class="pdf-editor-panel__action">
              <OfficeButton size="sm" class="pdf-editor-panel__action-button" @click="dialog = 'signature'">
                <HugeIcon :icon="PlusSignIcon" class="pdf-editor-icon" />
                {{ ui.panels.createSignature }}
              </OfficeButton>
            </div>
            <div v-if="savedSignatures.length" class="pdf-editor-list">
              <button
                v-for="(sig, idx) in savedSignatures"
                :key="idx"
                type="button"
                class="pdf-editor-signature-item"
                :data-active="activeSignatureDataUrl === sig ? 'true' : undefined"
                @click="activeSignatureDataUrl = sig; activeTool = 'signature'"
              >
                <img :src="sig" alt="Signature" />
              </button>
            </div>
            <div v-else class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><HugeIcon :icon="SignatureIcon" /></span>
              <strong>{{ ui.panels.noSignatures }}</strong>
              <p>{{ ui.panels.noSignaturesDescription }}</p>
            </div>
          </div>
          <div v-else-if="rightPanel === 'forms'" class="pdf-editor-panel__body pdf-editor-panel__body--forms" :class="{ 'pdf-editor-panel__body--empty': !formFieldsList.length }">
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
                <HugeIcon :icon="Download01Icon" class="pdf-editor-icon" />{{ ui.panels.exportValues }}
              </OfficeButton>
              <OfficeButton size="sm" variant="outline">
                <HugeIcon :icon="Upload01Icon" class="pdf-editor-icon" />{{ ui.panels.importValues }}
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
            <div v-else class="pdf-editor-empty">
              <span class="pdf-editor-empty__icon"><HugeIcon :icon="InputTextIcon" /></span>
              <strong>{{ ui.panels.noFormFields }}</strong>
              <p>{{ ui.panels.noFormFieldsDescription }}</p>
            </div>
          </div>
          <div v-else class="pdf-editor-panel__body">
            <p class="pdf-editor-panel__hint">{{ t(`pdf.editor.panels.${rightPanel}`) }}</p>
          </div>
        </aside>
      </div>

      <Teleport to="body">
        <div
          class="pdf-editor-portal office-ui"
          :data-office-theme="props.isDark ? 'dark' : 'light'"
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
                <button type="button" class="pdf-editor-search__icon" :aria-label="ui.toolbar.previousResult" :disabled="!searchResult">
                  <HugeIcon :icon="ChevronLeftIcon" class="pdf-editor-icon" />
                </button>
                <button type="button" class="pdf-editor-search__icon" :aria-label="ui.toolbar.nextResult" :disabled="!searchResult">
                  <HugeIcon :icon="ChevronRightIcon" class="pdf-editor-icon" />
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
              <HugeIcon :icon="Upload01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.openPdf }}</span>
            </button>
            <button v-if="props.showDownload" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="download">
              <HugeIcon :icon="Download01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.download }}</span><kbd>⌘S</kbd>
            </button>
            <button v-if="resolvedFeatures.print" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="print">
              <HugeIcon :icon="PrinterIcon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.print }}</span><kbd>⌘P</kbd>
            </button>
            <button v-if="resolvedFeatures.capture" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="moreOpen = false; toggleTool('capture')">
              <HugeIcon :icon="Camera01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.captureArea }}</span>
            </button>
            <button v-if="resolvedFeatures.fullscreen" type="button" class="pdf-editor-menu__item" role="menuitem" @click="moreOpen = false">
              <HugeIcon :icon="FullScreenIcon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.fullScreen }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="dialog = 'properties'; moreOpen = false">
              <HugeIcon :icon="InformationCircleIcon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.documentProperties }}</span>
            </button>
            <button v-if="resolvedFeatures.security" type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="moreOpen = false">
              <HugeIcon :icon="Shield01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.security }}</span>
            </button>
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="flattenCurrentPage()">
              <HugeIcon :icon="Layers01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.flattenAnnotations }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="moreOpen = false">
              <HugeIcon :icon="Download01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.exportAnnotations }}</span>
            </button>
            <button type="button" class="pdf-editor-menu__item" role="menuitem" :disabled="controlsDisabled" @click="moreOpen = false">
              <HugeIcon :icon="Upload01Icon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.importAnnotations }}</span>
            </button>
            <div class="pdf-editor-menu__sep" />
            <div class="pdf-editor-menu__label pdf-editor-menu__label--page">{{ ui.menu.pageLayout }}</div>
            <button type="button" class="pdf-editor-menu__item pdf-editor-menu__item--radio" role="menuitemradio" aria-checked="true" @click="moreOpen = false">
              <span class="pdf-editor-menu__radio" />{{ ui.menu.singlePage }}
            </button>
            <button type="button" class="pdf-editor-menu__item pdf-editor-menu__item--radio" role="menuitemradio" aria-checked="false" @click="moreOpen = false">
              <span class="pdf-editor-menu__radio" />{{ ui.menu.twoPages }}
            </button>
            <button type="button" class="pdf-editor-menu__item pdf-editor-menu__item--radio" role="menuitemradio" aria-checked="false" @click="moreOpen = false">
              <span class="pdf-editor-menu__radio" />{{ ui.menu.twoPagesCover }}
            </button>
            <div class="pdf-editor-menu__sep" />
            <button type="button" class="pdf-editor-menu__item" role="menuitem" @click="dialog = 'shortcuts'; moreOpen = false">
              <HugeIcon :icon="KeyboardIcon" class="pdf-editor-menu__icon" /><span>{{ ui.menu.keyboardShortcuts }}</span>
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
                <HugeIcon v-if="zoomSelection === option.value" :icon="Tick02Icon" class="pdf-editor-zoom-menu__tick" />
              </span>
              <span>{{ option.label }}</span>
            </button>
          </div>

          <div v-if="dialog" class="pdf-editor-dialog" role="dialog" aria-modal="true" :aria-label="dialog === 'properties' ? ui.dialogs.documentProperties : dialog === 'signature' ? ui.panels.createSignature : ui.dialogs.keyboardShortcuts">
            <div class="pdf-editor-dialog__viewport">
              <div class="pdf-editor-dialog__card" :class="{ 'pdf-editor-dialog__card--shortcuts': dialog === 'shortcuts' }">
                <div class="pdf-editor-dialog__head">
                  <div>
                    <h2>{{ dialog === "properties" ? ui.dialogs.documentProperties : dialog === "signature" ? ui.panels.createSignature : ui.dialogs.keyboardShortcuts }}</h2>
                    <p v-if="dialog === 'properties'">{{ displayFileName }}</p>
                  </div>
                  <button type="button" class="pdf-editor-panel__close" :aria-label="ui.dialogs.close" @click="dialog = null">
                    <HugeIcon :icon="Cancel01Icon" class="pdf-editor-icon" />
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
                    <label v-for="field in [
                      ['title', ui.dialogs.title],
                      ['author', ui.dialogs.author],
                      ['subject', ui.dialogs.subject],
                      ['keywords', ui.dialogs.keywords],
                      ['creator', ui.dialogs.creator],
                      ['producer', ui.dialogs.producer],
                    ]" :key="field[0]" class="pdf-editor-field">
                      <span>{{ field[1] }}</span>
                      <input v-model="metadata[field[0] as keyof typeof metadata]" type="text" />
                    </label>
                  </section>
                  <section class="pdf-editor-dialog__section">
                    <h3>{{ ui.dialogs.details }}</h3>
                    <dl class="pdf-editor-details">
                      <div><dt>{{ ui.dialogs.pages }}</dt><dd>{{ pageCount }}</dd></div>
                      <div><dt>{{ ui.dialogs.pageSize }}</dt><dd>595 × 842 pt</dd></div>
                      <div><dt>{{ ui.dialogs.created }}</dt><dd>Jan 1, 2000, 8:00 AM</dd></div>
                      <div><dt>{{ ui.dialogs.modified }}</dt><dd>Jan 1, 2000, 8:00 AM</dd></div>
                      <div><dt>{{ ui.dialogs.security }}</dt><dd>{{ ui.dialogs.noProtection }}</dd></div>
                    </dl>
                  </section>
                </div>
                <div v-else class="pdf-editor-dialog__body pdf-editor-dialog__body--shortcuts">
                  <section v-for="group in [
                    { title: ui.dialogs.groupDocument, rows: [
                      ['Download', 'Ctrl+S'], ['Print', 'Ctrl+P'], ['Search', 'Ctrl+F'], ['Undo', 'Ctrl+Z'], ['Redo', 'Ctrl+Shift+Z'],
                    ] },
                    { title: ui.dialogs.groupView, rows: [
                      ['Zoom in', 'Ctrl+='], ['Zoom out', 'Ctrl+-'], ['Fit page', 'Ctrl+0'], ['Hand tool', 'H'], ['Select tool', 'V'],
                    ] },
                    { title: ui.dialogs.groupEditing, rows: [
                      [ui.dialogs.shortcutCancel, 'Esc'], [ui.dialogs.shortcutDelete, 'Delete'], [ui.dialogs.shortcutSelectAll, 'Ctrl+A'],
                    ] },
                  ]" :key="group.title" class="pdf-editor-dialog__section">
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
  height: 100%;
  max-height: 100%;
  min-height: 0;
  width: 100%;
  flex-direction: column;
  overflow: hidden;
  background: var(--office-background);
  color: var(--office-foreground);
  font-family: inherit;
  /* Upstream docs set `antialiased` on <body> and keep the default font
     feature set; the demo shell inherits CSS feature flags instead. */
  -webkit-font-smoothing: antialiased;
  -moz-osx-font-smoothing: grayscale;
  font-feature-settings: normal;
}

.pdf-editor__root {
  position: relative;
  display: flex;
  height: 100%;
  min-height: 0;
  flex: 1;
  flex-direction: column;
  outline: none;
}

.pdf-editor__fieldset {
  display: contents;
  min-width: 0;
  margin: 0;
  padding: 0;
  border: 0;
}

.pdf-editor__sr-only {
  position: absolute;
  width: 1px;
  height: 1px;
  overflow: hidden;
  clip: rect(0 0 0 0);
  clip-path: inset(50%);
  white-space: nowrap;
}

/* ── Toolbar ───────────────────────────────────────────────────────────── */
.pdf-editor-toolbar {
  display: flex;
  min-height: 48px;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  border-bottom: 1px solid var(--office-border);
  background: var(--office-background);
  padding: 8px 12px;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
}

.pdf-editor-toolbar--compact {
  gap: 0;
  padding: 0;
}

.pdf-editor-toolbar__start {
  display: flex;
  min-width: 0;
  align-items: center;
  gap: 8px;
}

.pdf-editor-toolbar__start--compact {
  width: 100%;
  padding: 8px 12px;
}

.pdf-editor-toolbar__scroll {
  min-width: 0;
  flex: 1 1 0%;
  height: 31px;
}

.pdf-editor-toolbar__viewport {
  height: 100%;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.pdf-editor-toolbar__viewport::-webkit-scrollbar {
  display: none;
}

/* Upstream ScrollArea always renders its mask utilities, even when the row
   does not overflow. Keep the mask unconditional: besides the right-edge
   fade it forces Chromium to composite the row and use grayscale text AA,
   which is what the reference viewport does at every width. */
.pdf-editor-toolbar__viewport,
.pdf-editor-ribbon__scroll {
  mask-image: linear-gradient(
    to right,
    black calc(100% - var(--pdf-editor-fade-right, 0px)),
    transparent
  );
}

.pdf-editor-toolbar__scroll--compact {
  height: 48px;
  width: 100%;
  flex: none;
  border-top: 1px solid var(--office-border);
}

.pdf-editor-toolbar__scroll--compact .pdf-editor-toolbar__viewport {
  height: 47px;
}

.pdf-editor-toolbar__row {
  display: flex;
  width: max-content;
  min-width: 100%;
  height: 28px;
  align-items: center;
  justify-content: flex-end;
  gap: 4px;
}

.pdf-editor-toolbar__row--compact {
  height: 47px;
  justify-content: flex-start;
  padding: 8px 12px;
}

.pdf-editor-group {
  display: flex;
  flex: none;
  align-items: center;
  gap: 2px;
}

.pdf-editor-icon {
  display: block;
  width: 16px;
  height: 16px;
  flex-shrink: 0;
  opacity: 0.8;
}

.pdf-editor .office-icon-button[data-active="true"] {
  box-shadow: inset 0 0 0 var(--office-border-width) color-mix(in oklab, var(--office-ring) 40%, transparent);
}

.pdf-editor-icon--mirror {
  transform: scaleX(-1);
}

.pdf-editor-sep {
  flex: none;
  width: 1px;
  height: 16px;
  margin: 0 4px;
  background: var(--office-border);
}

.pdf-editor-sep--ribbon {
  margin: 0 4px;
}

.pdf-editor-sep--mode {
  margin: 0 6px;
}

.pdf-editor-tooltip-wrap {
  position: relative;
  display: inline-flex;
}

.pdf-editor-tooltip {
  display: none;
  position: absolute;
  inset-block-start: calc(100% + 4px);
  inset-inline-start: 50%;
  z-index: 80;
  box-sizing: border-box;
  padding: 4px 8px;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
  white-space: nowrap;
  translate: -50% 0;
  box-shadow:
    0 1px 0 0 color-mix(in srgb, black 4%, transparent),
    0 4px 6px -1px color-mix(in srgb, black 5%, transparent),
    0 2px 4px -2px color-mix(in srgb, black 5%, transparent);
}

.pdf-editor-tooltip-wrap:has(:focus-visible) > .pdf-editor-tooltip {
  display: block;
}

.pdf-editor-page {
  display: flex;
  align-items: center;
  color: var(--office-primary);
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
  white-space: nowrap;
}

.pdf-editor-page__button {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 32px;
  padding: 0 9px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-lg);
  background: transparent;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-base);
  font-weight: 400;
  cursor: text;
}

.pdf-editor-page__input:focus {
  outline: none;
  box-shadow:
    0 0 0 1px var(--office-background),
    0 0 0 3px var(--office-ring);
}

.pdf-editor-page__input {
  width: 56px;
  min-width: 56px;
  height: 32px;
  margin: 0 4px;
  padding: 0;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-base);
  text-align: center;
  appearance: textfield;
  cursor: text;
}

.pdf-editor-page__input::-webkit-outer-spin-button,
.pdf-editor-page__input::-webkit-inner-spin-button {
  margin: 0;
  appearance: none;
}

@media (min-width: 640px) {
  .pdf-editor-page__button,
  .pdf-editor-page__input {
    height: 28px;
    font-size: var(--office-text-sm);
  }
}

.pdf-editor-zoom {
  position: relative;
  display: inline-flex;
  flex: none;
  width: 104px;
  min-width: 104px;
  height: 32px;
}

.pdf-editor-zoom__trigger {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  width: 100%;
  height: 100%;
  margin: 0;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-lg);
  background: var(--office-background);
  background: light-dark(
    var(--office-background),
    color-mix(in oklab, var(--office-input) 32%, transparent)
  );
  background-clip: padding-box;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-sm);
  text-align: start;
  box-shadow:
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    color-mix(in oklab, black 5%, transparent) 0 var(--office-border-width) calc(var(--office-border-width) * 2) 0;
  cursor: pointer;
}

@media (min-width: 640px) {
  .pdf-editor-zoom {
    height: 28px;
  }

  .pdf-editor-zoom__trigger {
    font-size: var(--office-text-sm);
  }
}

.pdf-editor-zoom__trigger::before {
  content: "";
  position: absolute;
  inset: 0;
  border-radius: calc(var(--office-radius-lg) - var(--office-border-width));
  box-shadow: 0 var(--office-border-width) 0 0 color-mix(in srgb, black 4%, transparent);
  pointer-events: none;
}

.pdf-editor-zoom__value {
  flex: 1 1 0%;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-editor-zoom__icon {
  flex: none;
  width: 18px;
  height: 18px;
  margin-inline-end: -4px;
  opacity: 0.8;
}

@media (min-width: 640px) {
  .pdf-editor-zoom__icon {
    width: 16px;
    height: 16px;
  }
}

.pdf-editor-zoom__native {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  margin: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: transparent;
  font: inherit;
  appearance: none;
  outline: none;
  cursor: pointer;
}

[data-office-theme="dark"] .pdf-editor-zoom__trigger {
  background-clip: border-box;
}

[data-office-theme="dark"] .pdf-editor-zoom__trigger::before {
  box-shadow: 0 calc(var(--office-border-width) * -1) 0 0 color-mix(in oklab, white 6%, transparent);
}

.pdf-editor-zoom[data-disabled="true"] .pdf-editor-zoom__trigger {
  opacity: 0.64;
  box-shadow: none;
}

.pdf-editor-popover-wrap {
  position: relative;
  display: inline-flex;
}

.pdf-editor-portal {
  position: fixed;
  inset: 0;
  z-index: 50;
  pointer-events: none;
}

.pdf-editor-search,
.pdf-editor-menu,
.pdf-editor-zoom-menu {
  position: fixed;
  z-index: 70;
  box-sizing: border-box;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  background-clip: padding-box;
  color: var(--office-popover-foreground);
  box-shadow:
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 0 0 0 transparent,
    0 4px 6px -1px color-mix(in srgb, black 5%, transparent),
    0 2px 4px -2px color-mix(in srgb, black 5%, transparent);
  pointer-events: auto;
}

.pdf-editor-search::before,
.pdf-editor-menu::before,
.pdf-editor-zoom-menu::before {
  content: "";
  position: absolute;
  inset: 0;
  border-radius: calc(var(--office-radius-lg) - 1px);
  box-shadow: 0 1px 0 0 color-mix(in srgb, black 4%, transparent);
  pointer-events: none;
}

.pdf-editor-search {
  display: flex;
  flex-direction: column;
  gap: 12px;
  padding: 14px;
}

.pdf-editor-search__input:focus {
  outline: none;
  box-shadow:
    0 0 0 1px var(--office-background),
    0 0 0 3px var(--office-ring);
}

.pdf-editor-search__input {
  height: 32px;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
}

.pdf-editor-search__row {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  height: 28px;
}

.pdf-editor-search__result {
  flex: 1 1 auto;
  min-width: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-search__actions {
  display: flex;
  flex: none;
  align-items: center;
  gap: 4px;
}

.pdf-editor-search__icon {
  display: inline-flex;
  width: 28px;
  height: 28px;
  align-items: center;
  justify-content: center;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  cursor: pointer;
}

.pdf-editor-search__icon:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.pdf-editor-menu {
  display: flex;
  flex-direction: column;
  padding: 4px;
}

.pdf-editor-menu__label {
  display: flex;
  height: 28px;
  align-items: center;
  overflow: hidden;
  padding: 0 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-editor-menu__item {
  display: flex;
  height: 28px;
  flex: none;
  align-items: center;
  gap: 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  padding: 0 8px;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  text-align: start;
  white-space: nowrap;
  cursor: pointer;
}

.pdf-editor-menu__item:hover:not(:disabled) {
  background: var(--office-accent);
}

.pdf-editor-menu__item:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.pdf-editor-menu__icon {
  width: 16px;
  height: 16px;
  flex: none;
  opacity: 0.8;
}

.pdf-editor-menu__item kbd {
  margin-inline-start: auto;
  color: var(--office-muted-foreground);
  font-family: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-menu__item--radio {
  gap: 8px;
}

.pdf-editor-menu__radio {
  width: 8px;
  height: 8px;
  flex: none;
  border: 1px solid color-mix(in oklab, var(--office-muted-foreground) 55%, transparent);
  border-radius: var(--office-radius-full);
}

.pdf-editor-menu__sep {
  height: 1px;
  flex: none;
  margin: 4px -4px;
  background: var(--office-border);
}

.pdf-editor-zoom-menu {
  display: flex;
  flex-direction: column;
  padding: 4px;
}

.pdf-editor-zoom-menu__item {
  display: flex;
  height: 28px;
  flex: none;
  align-items: center;
  gap: 6px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  padding: 0 8px;
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  text-align: start;
  cursor: pointer;
}

.pdf-editor-zoom-menu__item[aria-selected="true"] {
  background: var(--office-accent);
}

.pdf-editor-zoom-menu__check {
  display: inline-flex;
  width: 16px;
  height: 16px;
  flex: none;
  align-items: center;
  justify-content: center;
}

.pdf-editor-zoom-menu__tick {
  width: 14px;
  height: 14px;
}

@media (max-width: 639px) {
  .pdf-editor-search {
    padding: 14px;
  }

  .pdf-editor-search__input {
    height: 40px;
  }

  .pdf-editor-menu__label,
  .pdf-editor-menu__label--page {
    height: 28px;
  }

  .pdf-editor-menu__item {
    height: auto;
    min-height: 32px;
    padding-block: 4px;
    line-height: var(--office-leading-base);
    white-space: normal;
  }

  .pdf-editor-menu__item > span {
    max-inline-size: 160px;
  }

  .pdf-editor-zoom-menu__item {
    height: 32px;
  }
}

/* ── Ribbon ────────────────────────────────────────────────────────────── */
.pdf-editor-ribbon {
  display: flex;
  min-height: 40px;
  align-items: center;
  gap: 4px;
  border-bottom: 1px solid var(--office-border);
  background: color-mix(in oklab, var(--office-muted) 30%, transparent);
  padding: 6px 12px;
}

.pdf-editor-mode {
  display: flex;
  flex: none;
  align-items: center;
  gap: 2px;
  border-radius: var(--office-radius-lg);
  background: var(--office-muted);
  padding: 2px;
}

.pdf-editor-form-mode {
  display: inline-flex;
  flex: none;
  align-items: center;
  gap: 2px;
  border-radius: var(--office-radius-lg);
  background: var(--office-muted);
  padding: 2px;
}

.pdf-editor-form-mode__button {
  display: inline-flex;
  height: 24px;
  flex-shrink: 0;
  align-items: center;
  justify-content: center;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 8px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
}

.pdf-editor-form-mode__button--active {
  border-color: var(--office-primary);
  background: var(--office-primary);
  color: var(--office-primary-foreground);
}

.pdf-editor-mode__button {
  display: inline-flex;
  height: 24px;
  flex-shrink: 0;
  align-items: center;
  justify-content: center;
  gap: 6px;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 7px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
}

.pdf-editor-mode__button--active {
  border-color: var(--office-primary);
  background: var(--office-primary);
  color: var(--office-primary-foreground);
  box-shadow:
    inset 0 var(--office-border-width) 0 color-mix(in srgb, white 16%, transparent),
    0 var(--office-border-width) calc(var(--office-border-width) * 2) color-mix(in oklab, var(--office-primary) 24%, transparent);
}

.pdf-editor-mode__icon {
  width: 14px;
  height: 14px;
  flex-shrink: 0;
  margin-inline: -2px;
  opacity: 0.8;
}

.pdf-editor-mode--compact .pdf-editor-mode__button {
  width: 28px;
  height: 28px;
  gap: 0;
  padding: 0;
}

.pdf-editor-ribbon__scroll {
  min-width: 0;
  flex: 1 1 0%;
  align-self: stretch;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.pdf-editor-ribbon__scroll::-webkit-scrollbar {
  display: none;
}

.pdf-editor-ribbon__row {
  display: flex;
  width: max-content;
  min-width: 100%;
  height: 32px;
  align-items: center;
  gap: 2px;
  padding: 2px 0;
}

.pdf-editor-ribbon__row--compact {
  height: 36px;
}

.pdf-editor-ribbon__tail {
  display: flex;
  align-items: center;
  gap: 2px;
  margin-inline-start: auto;
}

.pdf-editor-ribbon__select {
  display: inline-flex;
  height: 28px;
  align-items: center;
  gap: 6px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-lg);
  background: var(--office-background);
  padding: 0 9px;
  font-size: var(--office-text-sm);
}

.pdf-editor-badge {
  display: inline-flex;
  height: 20px;
  align-items: center;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-full);
  padding: 0 8px;
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
}

/* ── Workspace / panels ────────────────────────────────────────────────── */
.pdf-editor__workspace {
  position: relative;
  display: flex;
  min-height: 0;
  flex: 1;
  overflow: hidden;
  background: color-mix(in oklab, var(--office-muted) 30%, transparent);
}

.pdf-editor__document {
  position: relative;
  display: flex;
  height: 100%;
  min-height: 0;
  min-width: 0;
  flex: 1;
  flex-direction: column;
  overflow: hidden;
}

/* The editor owns its side panels; the viewer's internal thumbnail drawer
   would otherwise paint its closed-state shadow into the workspace. */
.pdf-editor :deep(.pdf-sidebar) {
  display: none;
}

.pdf-editor__side {
  display: flex;
  height: 100%;
  min-height: 0;
  flex-direction: column;
  overflow: hidden;
  background: var(--office-sidebar);
}

.pdf-editor__side--left {
  width: 224px;
  flex: none;
  border-right: 1px solid var(--office-border);
}

.pdf-editor__side--right {
  width: 336px;
  flex: none;
  border-left: 1px solid var(--office-border);
}

@media (max-width: 639px) {
  .pdf-editor__side--right {
    width: 335px;
  }

  .pdf-editor-panel__tabs {
    min-height: 41px;
  }

  .pdf-editor-panel__tab--icon,
  .pdf-editor-panel__close {
    width: 32px;
    height: 32px;
  }
}

.pdf-editor-panel__tabs {
  display: flex;
  min-height: 37px;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
  border-bottom: 1px solid var(--office-border);
  padding: 4px 6px;
}

.pdf-editor-panel__tab-list {
  display: flex;
  min-width: 0;
  align-items: center;
  gap: 2px;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.pdf-editor-panel__tab-list::-webkit-scrollbar {
  display: none;
}

.pdf-editor-panel__tab {
  display: inline-flex;
  height: 28px;
  flex: none;
  align-items: center;
  justify-content: center;
  border: 1px solid transparent;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 8px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  cursor: pointer;
}

.pdf-editor-panel__tab--icon {
  width: 28px;
  padding: 0;
}

.pdf-editor-panel__tab[data-active="true"] {
  background: var(--office-accent);
  color: var(--office-accent-foreground);
}

.pdf-editor-panel__close {
  display: inline-flex;
  width: 28px;
  height: 28px;
  align-items: center;
  justify-content: center;
  margin-inline-start: auto;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
}

.pdf-editor-panel__body {
  min-height: 0;
  flex: 1;
  overflow: auto;
  padding: 12px;
}

.pdf-editor-panel__body--empty {
  display: flex;
  flex-direction: column;
  padding: 0;
}

.pdf-editor-panel__body--thumbnails {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 12px;
  padding: 32px 30px 16px 16px;
}

.pdf-editor-panel__hint {
  margin: 0 0 12px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-thumb {
  display: flex;
  width: 124px;
  height: 170px;
  flex: none;
  flex-direction: column;
  align-items: center;
  justify-content: space-between;
  gap: 0;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  padding: 0 8px;
  color: var(--office-muted-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  cursor: default;
}

.pdf-editor-thumb:hover,
.pdf-editor-thumb[data-active="true"] {
  background: var(--office-sidebar-accent);
}

.pdf-editor-thumb[data-active="true"] {
  color: var(--office-foreground);
}

.pdf-editor-thumb__image {
  display: flex;
  width: 108px;
  height: 146px;
  flex: none;
  align-items: center;
  justify-content: center;
  overflow: hidden;
  border-radius: var(--office-radius-md);
}

.pdf-editor-thumb__image img {
  display: block;
  width: 92px;
  height: 130px;
  border-radius: var(--office-radius-sm);
  object-fit: contain;
}

.pdf-editor-thumb__placeholder {
  display: block;
  width: 92px;
  height: 130px;
  border-radius: var(--office-radius-sm);
  background: var(--office-background);
}

.pdf-editor-thumb__label {
  display: flex;
  width: 100%;
  height: 24px;
  flex: none;
  align-items: center;
  justify-content: center;
  font-variant-numeric: tabular-nums;
  line-height: var(--office-leading-xs);
}

.pdf-editor-empty {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 8px;
  padding: 40px 16px;
  text-align: center;
}

.pdf-editor-empty__icon {
  display: grid;
  width: 40px;
  height: 40px;
  place-items: center;
  border-radius: var(--office-radius-full);
  background: var(--office-muted);
  color: var(--office-muted-foreground);
}

.pdf-editor-empty__icon svg {
  width: 20px;
  height: 20px;
}

.pdf-editor-empty strong {
  color: var(--office-foreground);
  font-size: var(--office-text-sm);
  font-weight: 500;
}

.pdf-editor-empty p {
  max-width: 224px;
  margin: 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}

.pdf-editor-panel__action {
  flex: none;
  border-bottom: 1px solid var(--office-border);
  padding: 8px 12px;
}

.pdf-editor-panel__action-button {
  width: 100%;
}

.pdf-editor-panel__body--signatures,
.pdf-editor-panel__body--forms {
  padding: 0;
}

.pdf-editor-panel__body--forms {
  display: block;
}

.pdf-editor-panel__action--row {
  display: flex;
  height: 40px;
  flex-wrap: nowrap;
  gap: 4px;
  overflow: hidden;
}

.pdf-editor-panel__action--row .office-button {
  height: 24px;
  min-height: 24px;
  padding-inline: 8px;
  font-size: var(--office-text-xs);
}

.pdf-editor-design-mode {
  display: flex;
  height: 70px;
  align-items: flex-start;
  justify-content: space-between;
  gap: 12px;
  margin-block-end: 8px;
  overflow: hidden;
  padding: 8px 12px;
}

.pdf-editor-design-mode strong {
  font-size: var(--office-text-sm);
  font-weight: 500;
}

.pdf-editor-design-mode p {
  margin: 2px 0 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
}

.pdf-editor-switch {
  position: relative;
  width: 32px;
  height: 18px;
  flex: none;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-full);
  background: var(--office-muted);
  padding: 0;
  cursor: pointer;
}

.pdf-editor-switch--on {
  border-color: var(--office-primary);
  background: var(--office-primary);
}

.pdf-editor-switch::after {
  content: "";
  position: absolute;
  inset-block-start: 2px;
  inset-inline-start: 2px;
  width: 14px;
  height: 14px;
  border-radius: var(--office-radius-full);
  background: var(--office-background);
  box-shadow: 0 1px 2px 0 color-mix(in srgb, black 12%, transparent);
}

.pdf-editor-switch--on::after {
  transform: translateX(14px);
}

.pdf-editor-props {
  margin: 0;
}

.pdf-editor-props h3 {
  margin: 0 0 8px;
  font-size: var(--office-text-xs);
  font-weight: 600;
  color: var(--office-muted-foreground);
}

.pdf-editor-props dl,
.pdf-editor-props {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-props > div {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  font-size: var(--office-text-xs);
}

.pdf-editor-props dt {
  color: var(--office-muted-foreground);
}

.pdf-editor-props dd {
  margin: 0;
  text-align: end;
}

.pdf-editor-props kbd {
  display: inline-flex;
  min-width: 20px;
  height: 20px;
  align-items: center;
  justify-content: center;
  border-radius: var(--office-radius-sm);
  background: var(--office-muted);
  padding: 0 4px;
  font-family: inherit;
  font-size: var(--office-text-xs);
}

@media (max-width: 639px) {
  .pdf-editor-panel__tabs {
    min-height: 41px;
  }

  .pdf-editor-panel__tab--icon,
  .pdf-editor-panel__close {
    width: 32px;
    height: 32px;
  }
}

.pdf-editor-dialog {
  position: fixed;
  inset: 0;
  z-index: 90;
  background: color-mix(in srgb, black 32%, transparent);
  backdrop-filter: blur(4px);
  pointer-events: auto;
}

.pdf-editor-dialog__viewport {
  display: grid;
  width: 100%;
  height: 100%;
  grid-template-rows: 1fr auto 3fr;
  justify-items: center;
  box-sizing: border-box;
  padding: 16px;
}

.pdf-editor-dialog__card {
  display: flex;
  width: 512px;
  height: 699px;
  max-width: 100%;
  max-height: 100%;
  min-height: 0;
  flex-direction: column;
  grid-row: 2;
  overflow: hidden;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-xl);
  background: var(--office-popover);
  box-shadow:
    0 1px 0 0 color-mix(in srgb, black 4%, transparent),
    0 10px 15px -3px color-mix(in srgb, black 10%, transparent),
    0 4px 6px -4px color-mix(in srgb, black 10%, transparent);
}

.pdf-editor-dialog__card--shortcuts {
  width: 448px;
  height: 670px;
  max-width: 100%;
}

.pdf-editor-dialog__head {
  display: flex;
  flex: none;
  align-items: flex-start;
  justify-content: space-between;
  gap: 12px;
  padding: 16px 24px;
}

.pdf-editor-dialog__head h2 {
  margin: 0;
  color: var(--office-foreground);
  font-size: var(--office-text-base);
  font-weight: 500;
  line-height: var(--office-leading-sm);
}

.pdf-editor-dialog__head p {
  margin: 4px 0 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-dialog__body {
  display: flex;
  min-height: 0;
  flex: 1;
  flex-direction: column;
  gap: 16px;
  overflow: auto;
  padding: 0 24px 12px;
}

.pdf-editor-dialog__body--shortcuts {
  gap: 16px;
}

.pdf-editor-dialog__section h3 {
  margin: 0 0 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  font-weight: 500;
}

.pdf-editor-dialog__body--shortcuts .pdf-editor-dialog__section {
  gap: 8px;
}

.pdf-editor-dialog__body--shortcuts .pdf-editor-dialog__section h3 {
  margin-block-end: 0;
}

.pdf-editor-dialog__section {
  display: flex;
  flex-direction: column;
  gap: 8px;
}

.pdf-editor-field {
  display: flex;
  flex-direction: column;
  gap: 4px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-editor-field input {
  width: 100%;
  height: 28px;
  padding: 0 9px;
  border: 1px solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
}

.pdf-editor-details,
.pdf-editor-shortcuts {
  display: flex;
  margin: 0;
  flex-direction: column;
  gap: 6px;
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
  width: 72px;
  flex: none;
  color: var(--office-muted-foreground);
}

.pdf-editor-details dd {
  margin: 0;
  flex: 1;
}

.pdf-editor-shortcuts {
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-lg);
}

.pdf-editor-shortcuts > div {
  height: 28px;
  border-bottom: 1px solid var(--office-border);
  padding: 0 12px;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
}

.pdf-editor-shortcuts > div:last-child {
  border-bottom: 0;
}

.pdf-editor-shortcuts dt {
  margin: 0;
}

.pdf-editor-shortcuts dd {
  display: flex;
  gap: 4px;
  margin: 0;
}

.pdf-editor-shortcuts kbd {
  display: inline-flex;
  height: 20px;
  align-items: center;
  justify-content: center;
  border-radius: var(--office-radius-sm);
  background: var(--office-muted);
  padding: 0 4px;
  font-family: inherit;
  font-size: var(--office-text-xs);
}

.pdf-editor-dialog__foot {
  display: flex;
  flex: none;
  justify-content: flex-end;
  gap: 8px;
  border-top: 1px solid var(--office-border);
  padding: 8px 16px;
}

.pdf-editor-dialog__card--shortcuts .pdf-editor-dialog__foot {
  border-top: 0;
}

@media (max-width: 639px) {
  .pdf-editor-dialog__viewport {
    grid-template-rows: 1fr auto;
    padding: 0;
    padding-top: 48px;
  }

  .pdf-editor-dialog__card {
    width: 100%;
    height: calc(100dvh - 70px);
    max-width: none;
    max-height: calc(100dvh - 70px);
    border-inline: 0;
    border-bottom: 0;
    border-radius: 0;
  }

  .pdf-editor-dialog__card--shortcuts {
    height: calc(100dvh - 167px);
    max-height: calc(100dvh - 167px);
  }

  .pdf-editor-dialog__foot {
    flex-direction: column-reverse;
    gap: 8px;
    padding: 16px;
  }

  .pdf-editor-dialog__foot .office-button {
    width: 100%;
  }
}

/* ── Live editing overlay & panels ─────────────────────────────────────── */
.pdf-editor-overlay {
  position: absolute;
  inset: 0;
  z-index: 4;
  cursor: crosshair;
  touch-action: none;
  color: var(--office-primary);
}

.pdf-editor-overlay__box {
  position: absolute;
  border: 1.5px solid var(--office-primary);
  background: color-mix(in oklab, var(--office-primary) 16%, transparent);
  pointer-events: none;
}

.pdf-editor-overlay__box--redact {
  border-color: var(--office-destructive);
  background: color-mix(in oklab, var(--office-destructive) 24%, transparent);
}

.pdf-editor-overlay__ink {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  pointer-events: none;
  color: var(--office-foreground);
}

.pdf-editor-proposals,
.pdf-editor-list {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 12px;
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
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  padding: 8px 10px;
  font-size: var(--office-text-xs);
}

.pdf-editor-list-item[data-selected="true"] {
  border-color: var(--office-primary);
}

.pdf-editor-list-item__meta {
  min-width: 0;
  flex: 1;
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
  width: 100%;
  border: 1px solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  padding: 8px;
  cursor: pointer;
}

.pdf-editor-signature-item[data-active="true"] {
  border-color: var(--office-primary);
}

.pdf-editor-signature-item img {
  max-width: 100%;
  max-height: 56px;
  object-fit: contain;
}
</style>

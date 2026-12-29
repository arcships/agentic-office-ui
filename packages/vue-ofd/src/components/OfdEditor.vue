<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import {
  formatOfficeMessage,
  saveBytesToLocal,
  type OfficeMessagesOverride,
} from "@arcships/office-interaction"
import {
  createOfdDocumentModel,
  parseOfdBytes,
  verifyOfdSeals,
  type OfdDocument,
  type OfdEditableModel,
  type OfdSealVerificationResult,
  type OfdSealVerificationStatus,
  type OfdSealVerifier,
  type OfdTextObject,
} from "@arcships/ofd-core"
import {
  OfficeEmptyState,
  OfficeErrorState,
  OfficeIcon,
  OfficeInspectorPane,
  OfficeNavPane,
  OfficeRibbon,
  OfficeStatusBar,
  SignaturePad,
  useOfficeTheme,
  type OfficeInspectorTab,
  type OfficeNavTab,
  type OfficeRibbonTab,
} from "@arcships/vue-ui"
import { createOfdAgentSession, type OfdEditableSession } from "../agent/ofd-agent"
import { useOfdViewport } from "../composables/useOfdViewport"
import { provideOfdMessages } from "../i18n"
import OfdPageCanvas from "./OfdPageCanvas.vue"

export interface OfdEditorProps {
  source?: Uint8Array | ArrayBuffer | OfdDocument | null
  fileName?: string
  locale?: string
  messages?: OfficeMessagesOverride
  initialZoom?: number
  fitWidthByDefault?: boolean
  isDark?: boolean
  verifySealSignature?: OfdSealVerifier
}

const props = withDefaults(defineProps<OfdEditorProps>(), {
  source: null,
  fileName: "document.ofd",
  locale: undefined,
  messages: undefined,
  initialZoom: 1,
  fitWidthByDefault: true,
  isDark: false,
  verifySealSignature: undefined,
})

const emit = defineEmits<{
  (e: "loaded", doc: OfdDocument): void
  (e: "error", err: Error): void
  (e: "session-change", session: OfdEditableSession | null): void
  (e: "seal-verified", results: Record<string, OfdSealVerificationResult>): void
}>()

const m = provideOfdMessages(
  () => props.locale,
  () => props.messages,
)

const isZh = computed(() => (props.locale ?? "zh-CN").toLowerCase().startsWith("zh"))

const themeCtx = useOfficeTheme()
const resolvedTheme = computed(() =>
  props.isDark || themeCtx.isDark.value ? "dark" : "light",
)

const modelRef = shallowRef<OfdEditableModel | null>(null)
const sessionRef = shallowRef<OfdEditableSession | null>(null)
const sealVerifications = shallowRef<Record<string, OfdSealVerificationResult>>({})
let verifySeq = 0
const renderTick = ref(0)
const loadError = ref<string | null>(null)
const currentPageIndex = ref(0)
const shellRef = ref<HTMLElement | null>(null)
const canvasScrollRef = ref<HTMLElement | null>(null)
const sidebarOpen = ref(true)
const inspectorOpen = ref(true)
const inspectorTab = ref<"props" | "verify">("props")
const activeRibbonTab = ref("seals")
const ribbonCollapsed = ref(false)
const stampModalOpen = ref(false)
const stampModalMode = ref<"stamp" | "sign">("stamp")
const stampDataUrl = ref("")
const stampModalTitle = computed(() =>
  stampModalMode.value === "sign"
    ? (isZh.value ? "手写签名" : "Add Signature")
    : m.value.ofd.annotations.addStamp,
)
const statusNotice = ref<string | null>(null)
const navTab = ref<"seals" | "pages" | "outline">("seals")
const viewMode = ref<"single" | "spread">("single")

const inlineEdit = ref<{
  pageIndex: number
  objectId: string
  text: string
} | null>(null)

const isDirty = ref(false)
const canUndo = ref(false)
const canRedo = ref(false)
const pendingProposals = shallowRef<ReturnType<OfdEditableSession["getState"]>["pendingProposals"]>([])

let unsubSession: (() => void) | null = null

const doc = computed(() => {
  void renderTick.value
  return modelRef.value?.document ?? null
})
const pageCount = computed(() => doc.value?.pages.length ?? 0)
const activePage = computed(() => doc.value?.pages[currentPageIndex.value] ?? null)
const spreadNextPage = computed(() =>
  viewMode.value === "spread" && doc.value
    ? doc.value.pages[currentPageIndex.value + 1] ?? null
    : null,
)
const isSigned = computed(() => (doc.value?.seals.length ?? 0) > 0)
const contentMutated = computed(() => Boolean(doc.value?.contentMutated))
const sealCount = computed(() => doc.value?.seals.length ?? 0)

const sealSummaryState = computed<"unsigned" | "structural" | "verified" | "invalid" | "untrusted">(() => {
  if (!isSigned.value) return "unsigned"
  const seals = doc.value?.seals ?? []
  const results = seals.map((s) => sealVerifications.value[s.signId]?.status).filter(Boolean)
  if (results.length === 0) return "structural"
  if (results.includes("invalid")) return "invalid"
  if (results.includes("untrusted")) return "untrusted"
  if (results.length === seals.length && results.every((r) => r === "verified")) return "verified"
  return "structural"
})

const viewport = useOfdViewport({
  shellRef,
  canvasScrollRef,
  activePage,
  initialZoom: () => props.initialZoom,
  fitWidthByDefault: () => props.fitWidthByDefault,
  onBreakpointChange: (bp) => {
    const isDesk = bp === "desktop"
    sidebarOpen.value = isDesk
    inspectorOpen.value = isDesk
  },
})

const {
  breakpoint,
  isMobile,
  inspectorPresentation,
  zoomMode,
  effectiveZoomPct,
  zoom,
  setZoomPct,
  zoomIn,
  zoomOut,
  resetZoom,
  fitWidth,
  cycleZoomPreset,
} = viewport

function sealVerificationBadgeClass(status: OfdSealVerificationStatus): string {
  if (status === "verified") return "ofd-badge ofd-badge--success"
  if (status === "invalid") return "ofd-badge ofd-badge--destructive"
  if (status === "untrusted") return "ofd-badge ofd-badge--warning"
  return "ofd-badge"
}

function sealVerificationIcon(status: OfdSealVerificationStatus): string {
  if (status === "verified") return "circle-check"
  if (status === "invalid") return "circle-x"
  if (status === "untrusted") return "triangle-alert"
  return "info"
}

function runSealVerification(targetDoc: OfdDocument | null): void {
  const seq = ++verifySeq
  sealVerifications.value = {}
  if (!targetDoc || !props.verifySealSignature || targetDoc.seals.length === 0) {
    return
  }
  void verifyOfdSeals(targetDoc, props.verifySealSignature).then((results) => {
    if (seq !== verifySeq) return
    sealVerifications.value = results
    emit("seal-verified", results)
  })
}

function onDocumentKeydown(event: KeyboardEvent): void {
  if (event.key === "Escape" && stampModalOpen.value) {
    event.preventDefault()
    stampModalOpen.value = false
  }
}

onMounted(() => {
  if (typeof document !== "undefined") {
    document.addEventListener("keydown", onDocumentKeydown)
  }
})

onBeforeUnmount(() => {
  if (typeof document !== "undefined") {
    document.removeEventListener("keydown", onDocumentKeydown)
  }
  verifySeq += 1
  unsubSession?.()
  unsubSession = null
  sessionRef.value?.dispose()
})

function syncFromSession(session: OfdEditableSession): void {
  const s = session.getState()
  isDirty.value = s.isDirty
  canUndo.value = s.canUndo
  canRedo.value = s.canRedo
  pendingProposals.value = s.pendingProposals
  renderTick.value += 1
}

function loadSource(src: OfdEditorProps["source"]): void {
  unsubSession?.()
  unsubSession = null
  sessionRef.value?.dispose()
  sessionRef.value = null
  modelRef.value = null
  loadError.value = null
  inlineEdit.value = null
  statusNotice.value = null

  if (!src) {
    runSealVerification(null)
    emit("session-change", null)
    return
  }

  try {
    const parsed = src instanceof Uint8Array
      ? parseOfdBytes(src)
      : src instanceof ArrayBuffer
        ? parseOfdBytes(new Uint8Array(src))
        : src
    const model = createOfdDocumentModel(parsed)
    const session = createOfdAgentSession(model, {
      documentId: props.fileName.replace(/\.ofd$/iu, ""),
      onModelChange: () => {
        renderTick.value += 1
      },
    })
    modelRef.value = model
    sessionRef.value = session
    currentPageIndex.value = 0
    unsubSession = session.subscribe(() => syncFromSession(session))
    syncFromSession(session)
    emit("loaded", model.document)
    emit("session-change", session)
    runSealVerification(model.document)
  } catch (err) {
    const error = err instanceof Error ? err : new Error(String(err))
    runSealVerification(null)
    loadError.value = error.message || m.value.ofd.states.invalidOfd
    emit("error", error)
    emit("session-change", null)
  }
}

watch(
  () => props.source,
  (next) => loadSource(next),
  { immediate: true },
)

watch(
  () => props.verifySealSignature,
  () => {
    if (modelRef.value?.document) runSealVerification(modelRef.value.document)
  },
)

function goToPage(index: number): void {
  if (!doc.value) return
  currentPageIndex.value = Math.max(0, Math.min(doc.value.pages.length - 1, index))
}

function addHighlight(): void {
  const model = modelRef.value
  if (!model) return
  model.addAnnotation({
    type: "Highlight",
    pageIndex: currentPageIndex.value,
    boundaryMm: { x: 20, y: 24, width: 64, height: 10 },
    remark: m.value.ofd.annotations.addHighlight,
    creator: m.value.ofd.annotations.authorLabel,
  })
  statusNotice.value = m.value.ofd.annotations.addHighlight
  inspectorOpen.value = true
  inspectorTab.value = "props"
}

function addComment(): void {
  const model = modelRef.value
  if (!model) return
  model.addAnnotation({
    type: "Comment",
    pageIndex: currentPageIndex.value,
    boundaryMm: { x: 110, y: 28, width: 58, height: 14 },
    remark: m.value.ofd.annotations.addText,
    creator: m.value.ofd.annotations.authorLabel,
  })
  statusNotice.value = m.value.ofd.annotations.addText
  inspectorOpen.value = true
  inspectorTab.value = "props"
}

function addFreeText(): void {
  const model = modelRef.value
  if (!model) return
  model.addAnnotation({
    type: "FreeText",
    pageIndex: currentPageIndex.value,
    boundaryMm: { x: 24, y: 48, width: 64, height: 12 },
    remark: m.value.ofd.editor.addAnnotation,
    creator: m.value.ofd.annotations.authorLabel,
  })
  statusNotice.value = m.value.ofd.editor.addAnnotation
  inspectorOpen.value = true
  inspectorTab.value = "props"
}

function startTextEdit(): void {
  if (!activePage.value) return
  if (isSigned.value) {
    statusNotice.value = m.value.ofd.editor.unsignedTextEditBlockedBySeal
    inspectorOpen.value = true
    inspectorTab.value = "props"
    return
  }
  const firstText = activePage.value.layers
    .flatMap((layer) => layer.objects)
    .find((obj): obj is OfdTextObject => obj.kind === "text")
  if (firstText) {
    inlineEdit.value = {
      pageIndex: activePage.value.pageIndex,
      objectId: firstText.id,
      text: firstText.text,
    }
    statusNotice.value = m.value.ofd.editor.unsignedTextEditTitle
  } else {
    addFreeText()
  }
}

function addRedaction(): void {
  const model = modelRef.value
  if (!model) return
  model.redactRegion(currentPageIndex.value, { x: 20, y: 66, width: 48, height: 9 })
  statusNotice.value = isZh.value ? "已添加脱敏遮罩" : "Redaction added"
  inspectorOpen.value = true
  inspectorTab.value = "props"
}

function openStampModal(mode: "stamp" | "sign"): void {
  stampModalMode.value = mode
  stampDataUrl.value = ""
  stampModalOpen.value = true
}

function confirmStamp(): void {
  const model = modelRef.value
  if (!model || !stampDataUrl.value) return
  const label = stampModalTitle.value
  model.addAnnotation({
    type: "Stamp",
    pageIndex: currentPageIndex.value,
    boundaryMm: { x: 120, y: 80, width: 42, height: 22 },
    dataUrl: stampDataUrl.value,
    remark: label,
  })
  stampModalOpen.value = false
  stampDataUrl.value = ""
  statusNotice.value = label
  inspectorOpen.value = true
  inspectorTab.value = "props"
}

function onTextDblClick(payload: { pageIndex: number; obj: OfdTextObject }): void {
  if (isSigned.value) {
    statusNotice.value = m.value.ofd.editor.unsignedTextEditBlockedBySeal
    return
  }
  inlineEdit.value = {
    pageIndex: payload.pageIndex,
    objectId: payload.obj.id,
    text: payload.obj.text,
  }
}

function applyInlineEdit(): void {
  const edit = inlineEdit.value
  const model = modelRef.value
  if (!edit || !model) return
  model.replaceTextObject(edit.pageIndex, edit.objectId, edit.text)
  inlineEdit.value = null
}

function undo(): void {
  sessionRef.value?.undo()
}

function redo(): void {
  sessionRef.value?.redo()
}

async function saveIncremental(): Promise<void> {
  const session = sessionRef.value
  if (!session) return
  const bytes = await session.toBytes({ mode: "incremental" })
  await saveBytesToLocal(bytes, {
    fileName: props.fileName.endsWith(".ofd") ? props.fileName : `${props.fileName}.ofd`,
    mimeType: "application/ofd",
  })
  statusNotice.value = m.value.ofd.editor.saved
}

async function saveRewrite(): Promise<void> {
  const session = sessionRef.value
  if (!session) return
  const bytes = await session.toBytes({ mode: "rewrite" })
  await saveBytesToLocal(bytes, {
    fileName: props.fileName.endsWith(".ofd") ? props.fileName : `${props.fileName}.ofd`,
    mimeType: "application/ofd",
  })
  statusNotice.value = m.value.ofd.editor.exported
}

async function exportPdf(): Promise<void> {
  const session = sessionRef.value
  if (!session) return
  const pdfBytes = session.exportOfdAsPdf()
  await saveBytesToLocal(pdfBytes, {
    fileName: `${props.fileName.replace(/\.ofd$/iu, "")}.pdf`,
    mimeType: "application/pdf",
  })
  statusNotice.value = m.value.ofd.editor.exported
}

function removeAnnotation(id: string): void {
  modelRef.value?.removeAnnotation(id)
}

function acceptProposal(id: string): void {
  sessionRef.value?.acceptProposal(id)
}

function rejectProposal(id: string): void {
  sessionRef.value?.rejectProposal(id)
}

function verifyAllSeals(): void {
  if (modelRef.value?.document) {
    runSealVerification(modelRef.value.document)
  }
  inspectorOpen.value = true
  inspectorTab.value = "verify"
  statusNotice.value = isSigned.value
    ? (isZh.value ? "已执行印章核验" : "Seal verification executed")
    : (isZh.value ? "无电子签章 · 可直接编辑" : "Unsigned · Editable")
}

const ribbonTabs = computed<OfficeRibbonTab[]>(() => [
  {
    id: "view",
    label: isZh.value ? "查看" : "View",
    groups: [
      {
        id: "pages",
        label: isZh.value ? "浏览" : "Browse",
        items: [
          {
            id: "prev-page",
            label: isZh.value ? "上一页" : "Prev",
            icon: "chevron-left",
            size: "lg",
            disabled: !doc.value || currentPageIndex.value <= 0,
          },
          {
            id: "next-page",
            label: isZh.value ? "下一页" : "Next",
            icon: "chevron-right",
            size: "lg",
            disabled: !doc.value || currentPageIndex.value >= pageCount.value - 1,
          },
          {
            id: "fit-width",
            label: isZh.value ? "适宽" : "Fit",
            icon: "move-horizontal",
            size: "lg",
            active: zoomMode.value === "fit-width",
            disabled: !doc.value,
          },
          {
            id: "zoom-in",
            label: isZh.value ? "放大" : "Zoom In",
            icon: "zoom-in",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "zoom-out",
            label: isZh.value ? "缩小" : "Zoom Out",
            icon: "zoom-out",
            size: "lg",
            disabled: !doc.value,
          },
        ],
      },
      {
        id: "layout",
        label: isZh.value ? "页面视图" : "Layout",
        items: [
          {
            id: "mode-single",
            label: isZh.value ? "单页" : "Single",
            icon: "file-text",
            size: "lg",
            active: viewMode.value === "single",
          },
          {
            id: "mode-spread",
            label: isZh.value ? "双页" : "Spread",
            icon: "columns-2",
            size: "lg",
            active: viewMode.value === "spread",
            disabled: pageCount.value < 2,
          },
        ],
      },
    ],
  },
  {
    id: "seals",
    label: isZh.value ? "电子签章" : "Signatures",
    groups: [
      {
        id: "seals-group",
        label: isZh.value ? "签章与验签" : "Seals & Verify",
        items: [
          {
            id: "verify-seals",
            label: isZh.value ? "全部验签" : "Verify All",
            icon: "shield-check",
            size: "lg",
            active: true,
            disabled: !doc.value,
          },
          {
            id: "stamp",
            label: isZh.value ? "加盖公章" : "Add Stamp",
            icon: "rubber-stamp",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "sign",
            label: isZh.value ? "手写签名/墨迹" : "Sign / Ink",
            icon: "signature",
            size: "lg",
            disabled: !doc.value,
          },
        ],
      },
      {
        id: "layout-edit",
        label: isZh.value ? "版式编辑" : "Layout Edit",
        items: [
          {
            id: "highlight",
            label: isZh.value ? "高亮/批注" : "Highlight",
            icon: "highlighter",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "comment",
            label: isZh.value ? "文字批注" : "Comment",
            icon: "message-square-plus",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "edit-text",
            label: isZh.value ? "编辑文本" : "Edit Text",
            icon: "type",
            size: "lg",
            disabled: !doc.value,
          },
        ],
      },
      {
        id: "output-view",
        label: isZh.value ? "输出与视图" : "Output & View",
        items: [
          {
            id: "save-incremental",
            label: isZh.value ? "增量保存" : "Incremental",
            icon: "save",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "export-pdf",
            label: isZh.value ? "转 PDF" : "To PDF",
            icon: "file-output",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "toggle-inspector",
            label: isZh.value ? "属性面板" : "Inspector",
            icon: "sliders",
            size: "lg",
            active: inspectorOpen.value,
          },
        ],
      },
    ],
  },
  {
    id: "export",
    label: isZh.value ? "导出" : "Export",
    groups: [
      {
        id: "output",
        label: isZh.value ? "输出" : "Output",
        items: [
          {
            id: "save-incremental",
            label: isZh.value ? "增量保存" : "Incremental",
            icon: "save",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "save-rewrite",
            label: isZh.value ? "重写导出" : "Rewrite",
            icon: "download",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "export-pdf",
            label: isZh.value ? "转 PDF" : "To PDF",
            icon: "file-output",
            size: "lg",
            disabled: !doc.value,
          },
        ],
      },
      {
        id: "advanced",
        label: isZh.value ? "安全与批注" : "Security",
        items: [
          {
            id: "redact",
            label: isZh.value ? "区域脱敏" : "Redact",
            icon: "eye-off",
            size: "lg",
            disabled: !doc.value,
          },
          {
            id: "freetext",
            label: isZh.value ? "自由文本" : "Free Text",
            icon: "type",
            size: "lg",
            disabled: !doc.value,
          },
        ],
      },
    ],
  },
])

const mobileQuickActions = computed(() => [
  {
    id: "verify-seals",
    label: isZh.value ? "验签" : "Verify",
    icon: "shield-check",
    active: true,
    disabled: !doc.value,
  },
  {
    id: "highlight",
    label: isZh.value ? "高亮" : "Highlight",
    icon: "highlighter",
    disabled: !doc.value,
  },
  {
    id: "comment",
    label: isZh.value ? "批注" : "Comment",
    icon: "message-square-plus",
    disabled: !doc.value,
  },
  {
    id: "stamp",
    label: isZh.value ? "公章" : "Stamp",
    icon: "rubber-stamp",
    disabled: !doc.value,
  },
])

function handleRibbonCommand(id: string): void {
  switch (id) {
    case "save":
    case "save-incremental":
      void saveIncremental()
      break
    case "save-rewrite":
      void saveRewrite()
      break
    case "export-pdf":
      void exportPdf()
      break
    case "undo":
      undo()
      break
    case "redo":
      redo()
      break
    case "prev-page":
      goToPage(currentPageIndex.value - 1)
      break
    case "next-page":
      goToPage(currentPageIndex.value + 1)
      break
    case "fit-width":
      fitWidth()
      break
    case "zoom-100":
      resetZoom()
      break
    case "zoom-200":
      setZoomPct(200)
      break
    case "zoom-out":
      zoomOut()
      break
    case "zoom-in":
      zoomIn()
      break
    case "mode-single":
      viewMode.value = "single"
      break
    case "mode-spread":
      viewMode.value = "spread"
      break
    case "highlight":
      addHighlight()
      break
    case "comment":
      addComment()
      break
    case "freetext":
      addFreeText()
      break
    case "edit-text":
      startTextEdit()
      break
    case "stamp":
      openStampModal("stamp")
      break
    case "sign":
      openStampModal("sign")
      break
    case "redact":
      addRedaction()
      break
    case "verify-seals":
    case "show-seals":
      verifyAllSeals()
      break
    case "toggle-inspector":
      inspectorOpen.value = !inspectorOpen.value
      break
  }
}

const navTabs = computed<OfficeNavTab[]>(() => [
  {
    id: "seals",
    label: isZh.value ? "验签" : "Verify",
    icon: "shield-check",
  },
  {
    id: "pages",
    label: isZh.value ? "页面" : "Pages",
    icon: "gallery-thumbnails",
  },
  {
    id: "outline",
    label: isZh.value ? "大纲" : "Outline",
    icon: "list-tree",
  },
])

const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  {
    id: "props",
    label: isZh.value ? "签章与版式" : "Properties",
    icon: "sliders",
  },
  {
    id: "verify",
    label: sealCount.value > 0
      ? `${isZh.value ? "验签详情" : "Verification"} (${sealCount.value})`
      : (isZh.value ? "验签详情" : "Verification"),
    icon: "shield-check",
  },
])

const pageIndicatorText = computed(() =>
  isZh.value
    ? `第 ${pageCount.value ? currentPageIndex.value + 1 : 0} / ${pageCount.value} 页`
    : formatOfficeMessage(m.value.ofd.viewer.pageIndicator, {
        current: pageCount.value ? currentPageIndex.value + 1 : 0,
        total: pageCount.value,
      }),
)

const statusLeftItems = computed(() => {
  const items = [pageIndicatorText.value, "GB/T 33190-2016"]
  if (statusNotice.value) items.push(statusNotice.value)
  else if (isDirty.value) items.push(m.value.ofd.editor.dirtyIndicator)
  else if (isSigned.value) items.push(isZh.value ? "签章已检测" : "Seal detected")
  else items.push(isZh.value ? "可直接编辑" : "Editable")
  return items
})

const statusBadgeText = computed(() => {
  if (contentMutated.value) return isZh.value ? "内容已修改" : "Modified"
  switch (sealSummaryState.value) {
    case "verified":
      return isZh.value ? "签章有效" : "Seal valid"
    case "invalid":
      return isZh.value ? "签章无效" : "Seal invalid"
    case "untrusted":
      return isZh.value ? "证书未受信任" : "Untrusted CA"
    case "structural":
      return isZh.value ? "已签章 · 结构校验" : "Sealed · Structural"
    default:
      return isZh.value ? "无电子签章" : "Unsigned"
  }
})

const statusBadgeOk = computed(() =>
  !contentMutated.value && sealSummaryState.value !== "invalid" && sealSummaryState.value !== "untrusted",
)

const statusViewModes = computed(() => [
  { id: "single", label: isZh.value ? "单页" : "Single", icon: "file-text" },
  { id: "spread", label: isZh.value ? "双页" : "Spread", icon: "columns-2" },
])

const sealStatusText = computed(() => {
  switch (sealSummaryState.value) {
    case "verified":
      return isZh.value ? "有效" : "Valid"
    case "invalid":
      return isZh.value ? "无效" : "Invalid"
    case "untrusted":
      return isZh.value ? "未受信任" : "Untrusted"
    case "structural":
      return isZh.value ? "结构校验" : "Structural"
    default:
      return isZh.value ? "无电子签章" : "None"
  }
})

const zoomDisplayLabel = computed(() =>
  zoomMode.value === "fit-width"
    ? m.value.ofd.viewer.fitWidth
    : `${effectiveZoomPct.value}%`,
)

defineExpose({
  getSession: () => sessionRef.value,
  getModel: () => modelRef.value,
  undo,
  redo,
  toBytes: (mode?: "incremental" | "rewrite") =>
    sessionRef.value ? sessionRef.value.toBytes({ mode }) : Promise.resolve(new Uint8Array()),
  saveToLocal: () => sessionRef.value?.saveToLocal(),
  exportOfdAsPdf: () => (sessionRef.value ? sessionRef.value.exportOfdAsPdf() : new Uint8Array()),
})
</script>

<template>
  <div
    ref="shellRef"
    class="ofd-shell"
    data-ofd-component="editor"
    data-office-app="ofd"
    :data-office-theme="resolvedTheme"
    :data-ofd-bp="breakpoint"
  >
    <OfficeRibbon
      :tabs="ribbonTabs"
      :active-tab="activeRibbonTab"
      :collapsed="ribbonCollapsed"
      :nav-open="sidebarOpen"
      :inspector-open="inspectorOpen"
      :is-mobile="isMobile"
      :can-save="Boolean(doc)"
      :can-undo="canUndo"
      :can-redo="canRedo"
      :quick-actions="mobileQuickActions"
      :file-name="props.fileName"
      app-badge="OFD"
      :label="m.ofd.toolbar.label"
      :nav-label="m.common.chrome.navigation"
      :inspector-label="m.common.chrome.inspector"
      :save-label="m.ofd.editor.exportIncremental"
      :undo-label="m.ofd.editor.undo"
      :redo-label="m.ofd.editor.redo"
      @update:active-tab="activeRibbonTab = $event"
      @update:collapsed="ribbonCollapsed = $event"
      @toggle-nav="sidebarOpen = !sidebarOpen"
      @toggle-inspector="inspectorOpen = !inspectorOpen"
      @command="handleRibbonCommand"
    />

    <div v-if="loadError" class="ofd-state-host">
      <OfficeErrorState
        icon="circle-x"
        :title="m.ofd.viewer.errorTitle"
        :description="loadError"
        :show-retry="false"
      />
    </div>

    <div v-else-if="!doc" class="ofd-state-host">
      <OfficeEmptyState
        icon="file-text"
        :title="m.ofd.states.noDocument"
        description=""
      />
    </div>

    <div v-else class="ofd-workspace">
      <OfficeNavPane
        :open="sidebarOpen"
        :tabs="navTabs"
        :active-tab="navTab"
        :presentation="breakpoint === 'desktop' ? 'docked' : 'overlay'"
        :title="isZh ? '签章与导航' : m.ofd.thumbnails.label"
        :close-label="m.vueUi.primitives.close"
        @update:active-tab="navTab = $event as 'seals' | 'pages' | 'outline'"
        @close="sidebarOpen = false"
      >
        <div class="ofd-sidebar__body">
          <template v-if="navTab === 'pages'">
            <button
              v-for="p in doc.pages"
              :key="p.id"
              type="button"
              class="ofd-thumb"
              :class="{ 'ofd-thumb--active': p.pageIndex === currentPageIndex }"
              @click="goToPage(p.pageIndex); if (breakpoint !== 'desktop') sidebarOpen = false"
            >
              <div class="ofd-thumb__sheet">
                <OfdPageCanvas :doc="doc" :page="p" :zoom="0.18" :annotations="doc.annotations" is-thumbnail />
              </div>
              <span class="ofd-thumb-label">
                {{ formatOfficeMessage(m.ofd.thumbnails.pageLabel, { page: p.pageIndex + 1 }) }}
              </span>
            </button>
          </template>

          <template v-else-if="navTab === 'outline'">
            <OfficeEmptyState
              v-if="doc.outlines.length === 0"
              compact
              icon="list-tree"
              :title="isZh ? '暂无大纲' : 'No outline'"
              description=""
            />
            <button
              v-for="item in doc.outlines"
              :key="item.title"
              type="button"
              class="ofd-outline-btn"
              @click="item.pageIndex !== undefined && goToPage(item.pageIndex); if (breakpoint !== 'desktop') sidebarOpen = false"
            >
              <OfficeIcon name="chevron-right" :size="12" />
              <span>{{ item.title }}</span>
            </button>
          </template>

          <template v-else>
            <div
              class="ofd-seal-card"
              :class="{
                'ofd-seal-card--ok': sealSummaryState === 'verified',
                'ofd-seal-card--warn': sealSummaryState === 'structural' || sealSummaryState === 'untrusted',
                'ofd-seal-card--error': sealSummaryState === 'invalid' || contentMutated,
                'ofd-seal-card--neutral': sealSummaryState === 'unsigned',
              }"
            >
              <div class="ofd-seal-card__head">
                <OfficeIcon
                  :name="contentMutated || sealSummaryState === 'invalid' ? 'circle-x' : sealSummaryState === 'unsigned' ? 'info' : 'shield-check'"
                  :size="16"
                />
                <strong>
                  {{
                    contentMutated
                      ? (isZh ? '内容已修改 · 签章可能失效' : 'Modified · Seal may be broken')
                      : sealSummaryState === 'verified'
                        ? (isZh ? '签章有效' : 'Signature valid')
                        : sealSummaryState === 'invalid'
                          ? (isZh ? '签章无效' : 'Signature invalid')
                          : sealSummaryState === 'untrusted'
                            ? (isZh ? '证书未受信任' : 'Untrusted certificate')
                            : sealSummaryState === 'structural'
                              ? (isZh ? '检测到电子印章' : 'Electronic seal detected')
                              : (isZh ? '无电子签章 · 可直接编辑' : 'No seal · Editable')
                  }}
                </strong>
              </div>
              <div class="ofd-seal-meta">
                {{ isZh ? '标准：GB/T 33190-2016' : 'Standard: GB/T 33190-2016' }}
              </div>
              <div class="ofd-seal-meta">
                {{
                  isSigned
                    ? (isZh ? `共 ${sealCount} 枚印章` : `${sealCount} seal(s)`)
                    : (isZh ? '无签名锁定，支持原位文本修订' : 'Unlocked for inline text edits')
                }}
              </div>
              <div class="ofd-seal-meta">
                {{
                  sealSummaryState === 'verified'
                    ? (isZh ? '摘要：SM3 / SM2 验签通过' : 'Digest: SM3 / SM2 verified')
                    : isSigned
                      ? (isZh ? '校验：仅结构与字节摘要' : 'Check: structural digest only')
                      : (isZh ? '导出：支持增量保存与转 PDF' : 'Export: incremental OFD & PDF')
                }}
              </div>
            </div>
            <div class="ofd-hint-card">
              <strong>{{ isZh ? '无损编辑提示' : 'Non-destructive Editing' }}</strong>
              <span>{{ isSigned ? m.ofd.states.sealedDocumentWarning : m.ofd.editor.unsignedTextEditHint }}</span>
            </div>
          </template>
        </div>
      </OfficeNavPane>

      <div
        ref="canvasScrollRef"
        class="ofd-canvas-scroll"
        :class="{ 'ofd-canvas-scroll--mobile': isMobile }"
        role="region"
        :aria-label="props.fileName"
      >
        <div class="ofd-canvas-inner">
          <div
            v-if="activePage"
            class="ofd-canvas-pages"
            :class="{ 'ofd-canvas-pages--spread': viewMode === 'spread' && spreadNextPage }"
          >
            <div class="ofd-page-frame">
              <OfdPageCanvas
                :doc="doc"
                :page="activePage"
                :zoom="zoom"
                :annotations="doc.annotations"
                :editable-text="!isSigned"
                @text-dblclick="onTextDblClick"
                @seal-click="() => { inspectorOpen = true; inspectorTab = 'verify' }"
              />

              <div v-if="inlineEdit" class="ofd-inline-editor" data-ofd-inline-editor>
                <input
                  v-model="inlineEdit.text"
                  type="text"
                  class="ofd-input"
                  :aria-label="m.ofd.editor.unsignedTextEditTitle"
                />
                <button type="button" class="ofd-btn ofd-btn--sm ofd-btn--primary" @click="applyInlineEdit">
                  <OfficeIcon name="check" :size="12" />
                  <span>{{ m.ofd.editor.editText }}</span>
                </button>
                <button type="button" class="ofd-btn ofd-btn--sm" @click="inlineEdit = null">
                  {{ m.vueUi.primitives.close }}
                </button>
              </div>
            </div>

            <div v-if="spreadNextPage" class="ofd-page-frame">
              <OfdPageCanvas
                :doc="doc"
                :page="spreadNextPage"
                :zoom="zoom"
                :annotations="doc.annotations"
                :editable-text="!isSigned"
                @text-dblclick="onTextDblClick"
                @seal-click="() => { inspectorOpen = true; inspectorTab = 'verify' }"
              />
            </div>
          </div>
        </div>
      </div>

      <OfficeInspectorPane
        v-if="inspectorOpen"
        :tabs="inspectorTabs"
        :active-tab="inspectorTab"
        :presentation="inspectorPresentation"
        :title="isZh ? '签章与版式' : m.ofd.toolbar.seals"
        :scope-label="`${props.fileName} · ${isZh ? '电子公文' : 'GB/T 33190-2016'}`"
        :close-label="m.vueUi.primitives.close"
        @update:active-tab="inspectorTab = $event as 'props' | 'verify'"
        @close="inspectorOpen = false"
      >
        <template v-if="inspectorTab === 'props'">
          <div class="ofd-prop-sec">
            <div class="ofd-prop-title">{{ isZh ? '文档合规信息' : 'Compliance' }}</div>
            <div class="ofd-kv">
              <span class="ofd-kv-key">{{ isZh ? '格式标准' : 'Standard' }}</span>
              <strong>GB/T 33190-2016</strong>
            </div>
            <div class="ofd-kv">
              <span class="ofd-kv-key">{{ isZh ? '总页数' : 'Pages' }}</span>
              <strong>{{ isZh ? `${pageCount} 页` : pageCount }}</strong>
            </div>
            <div class="ofd-kv">
              <span class="ofd-kv-key">{{ isZh ? '印章状态' : 'Seal Status' }}</span>
              <strong
                :class="{
                  'ofd-text-ok': sealSummaryState === 'verified',
                  'ofd-text-warn': sealSummaryState === 'structural' || sealSummaryState === 'untrusted',
                  'ofd-text-danger': sealSummaryState === 'invalid' || contentMutated,
                }"
              >{{ sealStatusText }}</strong>
            </div>
            <div v-if="isDirty" class="ofd-kv">
              <span class="ofd-kv-key">{{ isZh ? '变更状态' : 'Status' }}</span>
              <span class="ofd-badge ofd-badge--accent">{{ m.ofd.editor.dirtyIndicator }}</span>
            </div>
          </div>

          <div class="ofd-prop-sec">
            <div class="ofd-prop-title">{{ isZh ? '无损编辑提示' : 'Editing Hint' }}</div>
            <p class="ofd-note">
              {{ isSigned ? m.ofd.states.sealedDocumentWarning : m.ofd.editor.unsignedTextEditHint }}
            </p>
            <div v-if="statusNotice" class="ofd-badge ofd-badge--accent">{{ statusNotice }}</div>
          </div>

          <div class="ofd-prop-sec">
            <div class="ofd-prop-title">
              {{ isZh ? '快捷批注与编辑' : 'Quick Actions' }}
            </div>
            <div class="ofd-quick-grid">
              <button type="button" class="ofd-btn ofd-btn--sm" @click="addHighlight">
                <OfficeIcon name="highlighter" :size="12" />
                <span>{{ isZh ? '高亮' : 'Highlight' }}</span>
              </button>
              <button type="button" class="ofd-btn ofd-btn--sm" @click="addComment">
                <OfficeIcon name="message-square-plus" :size="12" />
                <span>{{ isZh ? '批注' : 'Comment' }}</span>
              </button>
              <button type="button" class="ofd-btn ofd-btn--sm" @click="startTextEdit">
                <OfficeIcon name="type" :size="12" />
                <span>{{ isZh ? '改字' : 'Edit Text' }}</span>
              </button>
              <button type="button" class="ofd-btn ofd-btn--sm" @click="openStampModal('stamp')">
                <OfficeIcon name="rubber-stamp" :size="12" />
                <span>{{ isZh ? '盖章' : 'Stamp' }}</span>
              </button>
            </div>
          </div>

          <div v-if="pendingProposals.length > 0" class="ofd-prop-sec">
            <div class="ofd-prop-title">
              {{ isZh ? `待审阅修订 (${pendingProposals.length})` : `Proposals (${pendingProposals.length})` }}
            </div>
            <div v-for="prop in pendingProposals" :key="prop.id" class="ofd-proposal-card">
              <div class="ofd-card-title">{{ prop.summary }}</div>
              <div v-if="prop.beforePreview" class="ofd-card-note">{{ prop.beforePreview }}</div>
              <div v-if="prop.afterPreview" class="ofd-card-note">{{ prop.afterPreview }}</div>
              <div class="ofd-proposal-actions">
                <button type="button" class="ofd-btn ofd-btn--sm ofd-btn--primary" @click="acceptProposal(prop.id)">
                  {{ m.ofd.editor.editText }}
                </button>
                <button type="button" class="ofd-btn ofd-btn--sm" @click="rejectProposal(prop.id)">
                  {{ m.ofd.annotations.delete }}
                </button>
              </div>
            </div>
          </div>

          <div v-if="doc.annotations.length > 0" class="ofd-prop-sec">
            <div class="ofd-prop-title">
              {{ isZh ? `批注记录 (${doc.annotations.length})` : `Annotations (${doc.annotations.length})` }}
            </div>
            <div v-for="annot in doc.annotations" :key="annot.id" class="ofd-card">
              <div class="ofd-card-head">
                <div class="ofd-card-title">
                  <span>{{ annot.type }} · {{ formatOfficeMessage(m.ofd.seals.pageLabel, { page: annot.pageIndex + 1 }) }}</span>
                </div>
                <button
                  type="button"
                  class="ofd-btn ofd-btn--sm"
                  @click="removeAnnotation(annot.id)"
                >
                  <OfficeIcon name="trash" :size="12" />
                  <span>{{ m.ofd.annotations.delete }}</span>
                </button>
              </div>
              <div v-if="annot.remark" class="ofd-card-note">{{ annot.remark }}</div>
            </div>
          </div>
        </template>

        <template v-else>
          <div class="ofd-disclaimer" data-ofd-seal-disclaimer>
            <OfficeIcon name="info" :size="13" />
            <span>{{ m.ofd.seals.structuralOnlyDisclaimer }}</span>
          </div>
          <OfficeEmptyState
            v-if="doc.seals.length === 0"
            compact
            icon="shield-check"
            :title="m.ofd.seals.empty"
            description=""
          />
          <div
            v-for="seal in doc.seals"
            :key="seal.signId"
            class="ofd-card"
            :data-ofd-seal-card="seal.signId"
          >
            <div class="ofd-card-head">
              <div class="ofd-card-title">
                <OfficeIcon name="shield-check" :size="14" color="var(--office-app-accent)" />
                <span>{{ seal.sealName || seal.signId }}</span>
              </div>
              <span class="ofd-badge ofd-badge--warning">
                {{ seal.pictureType === 'ofd' ? m.ofd.seals.subOfdSeal : m.ofd.seals.rasterSeal }}
              </span>
            </div>
            <div v-if="seal.providerName" class="ofd-kv">
              <span class="ofd-kv-key">{{ m.ofd.seals.signerLabel }}</span>
              <span>{{ seal.providerName }}</span>
            </div>
            <div v-if="seal.signatureDateTime" class="ofd-kv">
              <span class="ofd-kv-key">{{ m.ofd.seals.signTimeLabel }}</span>
              <span>{{ seal.signatureDateTime }}</span>
            </div>
            <template v-if="sealVerifications[seal.signId]">
              <span
                :class="sealVerificationBadgeClass(sealVerifications[seal.signId].status)"
                :data-ofd-seal-verification-status="sealVerifications[seal.signId].status"
              >
                <OfficeIcon :name="sealVerificationIcon(sealVerifications[seal.signId].status)" :size="12" />
                <span>{{ sealVerifications[seal.signId].status }}</span>
              </span>
              <div v-if="sealVerifications[seal.signId].signerName" class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.seals.signerLabel }}</span>
                <span>{{ sealVerifications[seal.signId].signerName }}</span>
              </div>
              <div v-if="sealVerifications[seal.signId].issuerName" class="ofd-kv">
                <span class="ofd-kv-key">CA</span>
                <span>{{ sealVerifications[seal.signId].issuerName }}</span>
              </div>
              <div v-if="sealVerifications[seal.signId].reason" class="ofd-kv">
                <span class="ofd-card-note">{{ sealVerifications[seal.signId].reason }}</span>
              </div>
            </template>
          </div>
          <div v-if="doc.annotations.length > 0" class="ofd-prop-sec">
            <div class="ofd-prop-title">
              {{ isZh ? `批注记录 (${doc.annotations.length})` : `Annotations (${doc.annotations.length})` }}
            </div>
            <div v-for="annot in doc.annotations" :key="annot.id" class="ofd-card">
              <div class="ofd-card-head">
                <div class="ofd-card-title">
                  <span>{{ annot.type }} · {{ formatOfficeMessage(m.ofd.seals.pageLabel, { page: annot.pageIndex + 1 }) }}</span>
                </div>
                <button
                  type="button"
                  class="ofd-btn ofd-btn--sm"
                  @click="removeAnnotation(annot.id)"
                >
                  <OfficeIcon name="trash" :size="12" />
                  <span>{{ m.ofd.annotations.delete }}</span>
                </button>
              </div>
              <div v-if="annot.remark" class="ofd-card-note">{{ annot.remark }}</div>
            </div>
          </div>
        </template>
      </OfficeInspectorPane>
    </div>

    <OfficeStatusBar
      :left-items="statusLeftItems"
      :status-badge="statusBadgeText"
      :status-ok="statusBadgeOk"
      :view-modes="statusViewModes"
      :active-view-mode="viewMode"
      :zoom="effectiveZoomPct"
      :zoom-label="zoomDisplayLabel"
      :min-zoom="30"
      :max-zoom="200"
      :zoom-step="10"
      :fit-label="m.ofd.viewer.fitWidth"
      :is-mobile="isMobile"
      :show-nav-toggle="true"
      :show-inspector-toggle="true"
      :label="m.common.chrome.statusBar"
      @update:active-view-mode="viewMode = $event as 'single' | 'spread'"
      @update:zoom="setZoomPct"
      @fit="cycleZoomPreset"
      @toggle-nav="sidebarOpen = !sidebarOpen"
      @toggle-inspector="inspectorOpen = !inspectorOpen"
    />

    <div
      v-if="stampModalOpen"
      class="ofd-modal-backdrop"
      role="dialog"
      aria-modal="true"
      :aria-label="stampModalTitle"
      @click.self="stampModalOpen = false"
    >
      <div class="ofd-modal">
        <div class="ofd-modal__head">
          <span>{{ stampModalTitle }}</span>
          <button
            type="button"
            class="ofd-btn ofd-btn--icon"
            :aria-label="m.vueUi.primitives.close"
            @click="stampModalOpen = false"
          >
            <OfficeIcon name="x" :size="15" />
          </button>
        </div>
        <SignaturePad
          @update:signature="(data: string | null) => { stampDataUrl = data ?? '' }"
          @confirm="(data: string | null) => { stampDataUrl = data ?? ''; confirmStamp() }"
        />
        <div class="ofd-modal-actions">
          <button type="button" class="ofd-btn" @click="stampModalOpen = false">
            {{ m.vueUi.primitives.close }}
          </button>
          <button
            type="button"
            class="ofd-btn ofd-btn--primary"
            :disabled="!stampDataUrl"
            @click="confirmStamp"
          >
            {{ stampModalTitle }}
          </button>
        </div>
      </div>
    </div>
  </div>
</template>

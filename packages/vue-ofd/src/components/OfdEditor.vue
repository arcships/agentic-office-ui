<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import {
  formatOfficeMessage,
  saveBytesToLocal,
  type OfficeMessagesOverride,
} from "@arcships/office-interaction"
import {
  MM_TO_PX_96,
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
import { SignaturePad } from "@arcships/vue-ui"
import { createOfdAgentSession, type OfdEditableSession } from "../agent/ofd-agent"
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

const modelRef = shallowRef<OfdEditableModel | null>(null)
const sessionRef = shallowRef<OfdEditableSession | null>(null)
const sealVerifications = shallowRef<Record<string, OfdSealVerificationResult>>({})
let verifySeq = 0
const renderTick = ref(0)
const loadError = ref<string | null>(null)
const currentPageIndex = ref(0)
const zoom = ref(props.initialZoom)
const zoomMode = ref<"fit-width" | "manual">(props.fitWidthByDefault ? "fit-width" : "manual")
const canvasScrollRef = ref<HTMLElement | null>(null)
const sidebarOpen = ref(true)
let resizeObserver: ResizeObserver | null = null

function applyFitWidth(): void {
  if (zoomMode.value !== "fit-width") return
  const el = canvasScrollRef.value
  const page = activePage.value
  if (!el || !page) return
  const naturalWidth = page.widthMm * MM_TO_PX_96
  if (naturalWidth <= 0) return
  const available = Math.max(120, el.clientWidth - 36)
  zoom.value = Math.min(2, Math.max(0.3, Math.floor((available / naturalWidth) * 100) / 100))
}

onMounted(() => {
  if (typeof ResizeObserver !== "undefined") {
    resizeObserver = new ResizeObserver(() => applyFitWidth())
    if (canvasScrollRef.value) resizeObserver.observe(canvasScrollRef.value)
  }
  applyFitWidth()
})

function sealVerificationBadgeClass(status: OfdSealVerificationStatus): string {
  if (status === "verified") return "ofd-badge ofd-badge--success"
  if (status === "invalid") return "ofd-badge ofd-badge--destructive"
  if (status === "untrusted") return "ofd-badge ofd-badge--warning"
  return "ofd-badge"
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

onBeforeUnmount(() => {
  verifySeq += 1
  resizeObserver?.disconnect()
  resizeObserver = null
})
const inspectorTab = ref<"annotations" | "proposals" | "seals">("annotations")
const stampModalOpen = ref(false)
const stampDataUrl = ref("")
const statusNotice = ref<string | null>(null)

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

const doc = computed(() => {
  void renderTick.value
  return modelRef.value?.document ?? null
})
const pageCount = computed(() => doc.value?.pages.length ?? 0)
const activePage = computed(() => doc.value?.pages[currentPageIndex.value] ?? null)
const isSigned = computed(() => (doc.value?.seals.length ?? 0) > 0)
const contentMutated = computed(() => Boolean(doc.value?.contentMutated))

watch(
  [activePage, canvasScrollRef, sidebarOpen],
  () => {
    if (resizeObserver && canvasScrollRef.value) {
      resizeObserver.observe(canvasScrollRef.value)
    }
    requestAnimationFrame(() => applyFitWidth())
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
  inspectorTab.value = "annotations"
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
  inspectorTab.value = "annotations"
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
  inspectorTab.value = "annotations"
}

function addRedaction(): void {
  const model = modelRef.value
  if (!model) return
  model.redactRegion(currentPageIndex.value, { x: 20, y: 66, width: 48, height: 9 })
  inspectorTab.value = "annotations"
}

function confirmStamp(): void {
  const model = modelRef.value
  if (!model || !stampDataUrl.value) return
  model.addAnnotation({
    type: "Stamp",
    pageIndex: currentPageIndex.value,
    boundaryMm: { x: 120, y: 80, width: 42, height: 22 },
    dataUrl: stampDataUrl.value,
    remark: m.value.ofd.annotations.addStamp,
  })
  stampModalOpen.value = false
  stampDataUrl.value = ""
  inspectorTab.value = "annotations"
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
  <div class="ofd-shell" data-ofd-component="editor" :data-office-theme="props.isDark ? 'dark' : 'light'">
    <div class="ofd-toolbar" role="toolbar" :aria-label="m.ofd.toolbar.label">
      <div class="ofd-toolbar-group">
        <button type="button" class="ofd-btn" :class="{ 'ofd-btn--active': sidebarOpen }" @click="sidebarOpen = !sidebarOpen">
          {{ m.ofd.toolbar.thumbnails }}
        </button>
        <button type="button" class="ofd-btn" :disabled="currentPageIndex <= 0" @click="goToPage(currentPageIndex - 1)">&lsaquo;</button>
        <span class="ofd-badge">
          {{ formatOfficeMessage(m.ofd.viewer.pageIndicator, { current: pageCount ? currentPageIndex + 1 : 0, total: pageCount }) }}
        </span>
        <button type="button" class="ofd-btn" :disabled="currentPageIndex >= pageCount - 1" @click="goToPage(currentPageIndex + 1)">&rsaquo;</button>
      </div>

      <div class="ofd-toolbar-group">
        <button type="button" class="ofd-btn" :disabled="!canUndo" @click="undo">{{ m.ofd.editor.undo }}</button>
        <button type="button" class="ofd-btn" :disabled="!canRedo" @click="redo">{{ m.ofd.editor.redo }}</button>
      </div>

      <div class="ofd-toolbar-group">
        <button type="button" class="ofd-btn" :disabled="!doc" @click="addHighlight">{{ m.ofd.annotations.addHighlight }}</button>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="addComment">{{ m.ofd.annotations.addText }}</button>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="addFreeText">{{ m.ofd.editor.addAnnotation }}</button>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="stampModalOpen = true">{{ m.ofd.annotations.addStamp }}</button>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="addRedaction">{{ m.ofd.annotations.addInk }}</button>
      </div>

      <div class="ofd-toolbar-spacer" />

      <div class="ofd-toolbar-group">
        <span v-if="isDirty" class="ofd-badge ofd-badge--warning">{{ m.ofd.editor.dirtyIndicator }}</span>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="saveIncremental">
          {{ m.ofd.editor.exportIncremental }}
        </button>
        <button type="button" class="ofd-btn" :disabled="!doc" @click="saveRewrite">
          {{ m.ofd.editor.exportRewrite }}
        </button>
        <button type="button" class="ofd-btn ofd-btn--primary" :disabled="!doc" @click="exportPdf">
          {{ m.ofd.editor.exportPdf }}
        </button>
      </div>
    </div>

    <div
      v-if="doc"
      class="ofd-banner"
      :class="contentMutated ? 'ofd-banner--mutated' : isSigned ? 'ofd-banner--signed' : 'ofd-banner--unsigned'"
      role="status"
      data-ofd-mode-banner
    >
      <span v-if="isSigned">{{ m.ofd.states.sealedDocumentWarning }}</span>
      <span v-else>{{ m.ofd.editor.unsignedTextEditHint }}</span>
      <span v-if="statusNotice" class="ofd-badge">{{ statusNotice }}</span>
    </div>

    <div v-if="loadError" class="ofd-empty" role="alert">
      <div>
        <strong>{{ m.ofd.viewer.errorTitle }}</strong>
        <p>{{ loadError }}</p>
      </div>
    </div>

    <div v-else-if="!doc" class="ofd-empty">
      {{ m.ofd.states.noDocument }}
    </div>

    <div v-else class="ofd-workspace">
      <aside v-if="sidebarOpen" class="ofd-sidebar" :aria-label="m.ofd.thumbnails.label">
        <button
          v-for="p in doc.pages"
          :key="p.id"
          type="button"
          class="ofd-thumb"
          :class="{ 'ofd-thumb--active': p.pageIndex === currentPageIndex }"
          @click="goToPage(p.pageIndex)"
        >
          <OfdPageCanvas :doc="doc" :page="p" :zoom="0.18" :annotations="doc.annotations" is-thumbnail />
          <span class="ofd-thumb-label">{{ formatOfficeMessage(m.ofd.thumbnails.pageLabel, { page: p.pageIndex + 1 }) }}</span>
        </button>
      </aside>

      <main ref="canvasScrollRef" class="ofd-canvas-scroll">
        <div v-if="activePage" class="ofd-page-frame">
          <OfdPageCanvas
            :doc="doc"
            :page="activePage"
            :zoom="zoom"
            :annotations="doc.annotations"
            :editable-text="!isSigned"
            @text-dblclick="onTextDblClick"
          />

          <div v-if="inlineEdit" class="ofd-inline-editor" data-ofd-inline-editor>
            <input v-model="inlineEdit.text" type="text" class="ofd-input" :aria-label="m.ofd.editor.unsignedTextEditTitle" />
            <button type="button" class="ofd-btn ofd-btn--primary" @click="applyInlineEdit">{{ m.ofd.editor.editText }}</button>
            <button type="button" class="ofd-btn" @click="inlineEdit = null">{{ m.vueUi.primitives.close }}</button>
          </div>
        </div>
      </main>

      <aside class="ofd-inspector">
        <div class="ofd-inspector-tabs" role="tablist">
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'annotations' }"
            @click="inspectorTab = 'annotations'"
          >
            {{ m.ofd.toolbar.annotations }} ({{ doc.annotations.length }})
          </button>
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'proposals' }"
            @click="inspectorTab = 'proposals'"
          >
            {{ m.ofd.editor.editText }} ({{ pendingProposals.length }})
          </button>
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'seals' }"
            @click="inspectorTab = 'seals'"
          >
            {{ m.ofd.toolbar.seals }} ({{ doc.seals.length }})
          </button>
        </div>

        <div class="ofd-inspector-body">
          <template v-if="inspectorTab === 'annotations'">
            <div v-if="doc.annotations.length === 0">{{ m.ofd.annotations.empty }}</div>
            <div v-for="annot in doc.annotations" :key="annot.id" class="ofd-card">
              <div class="ofd-card-title">{{ annot.type }} · {{ formatOfficeMessage(m.ofd.seals.pageLabel, { page: annot.pageIndex + 1 }) }}</div>
              <div v-if="annot.remark">{{ annot.remark }}</div>
              <button type="button" class="ofd-btn" @click="removeAnnotation(annot.id)">{{ m.ofd.annotations.delete }}</button>
            </div>
          </template>

          <template v-else-if="inspectorTab === 'proposals'">
            <div v-if="pendingProposals.length === 0">{{ m.ofd.annotations.empty }}</div>
            <div v-for="prop in pendingProposals" :key="prop.id" class="ofd-proposal-card">
              <div class="ofd-card-title">{{ prop.summary }}</div>
              <div v-if="prop.beforePreview">{{ prop.beforePreview }}</div>
              <div v-if="prop.afterPreview">{{ prop.afterPreview }}</div>
              <div class="ofd-proposal-actions">
                <button type="button" class="ofd-btn ofd-btn--primary" @click="acceptProposal(prop.id)">{{ m.ofd.editor.editText }}</button>
                <button type="button" class="ofd-btn" @click="rejectProposal(prop.id)">{{ m.ofd.annotations.delete }}</button>
              </div>
            </div>
          </template>

          <template v-else>
            <div class="ofd-disclaimer">{{ m.ofd.seals.structuralOnlyDisclaimer }}</div>
            <div v-if="doc.seals.length === 0">{{ m.ofd.seals.empty }}</div>
            <div v-for="seal in doc.seals" :key="seal.signId" class="ofd-card" :data-ofd-seal-card="seal.signId">
              <div class="ofd-card-title">{{ seal.sealName || seal.signId }}</div>
              <span class="ofd-badge ofd-badge--warning">
                {{ seal.pictureType === 'ofd' ? m.ofd.seals.subOfdSeal : m.ofd.seals.rasterSeal }}
              </span>
              <template v-if="sealVerifications[seal.signId]">
                <span
                  :class="sealVerificationBadgeClass(sealVerifications[seal.signId].status)"
                  :data-ofd-seal-verification-status="sealVerifications[seal.signId].status"
                >
                  {{ sealVerifications[seal.signId].status }}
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
                  <span>{{ sealVerifications[seal.signId].reason }}</span>
                </div>
              </template>
            </div>
          </template>
        </div>
      </aside>
    </div>

    <div v-if="stampModalOpen" class="ofd-modal-backdrop" role="dialog" aria-modal="true">
      <div class="ofd-modal">
        <strong>{{ m.ofd.annotations.addStamp }}</strong>
        <SignaturePad @update:signature="(data: string | null) => { stampDataUrl = data ?? '' }" @confirm="(data: string | null) => { stampDataUrl = data ?? ''; confirmStamp() }" />
        <div class="ofd-modal-actions">
          <button type="button" class="ofd-btn" @click="stampModalOpen = false">{{ m.vueUi.primitives.close }}</button>
          <button type="button" class="ofd-btn ofd-btn--primary" :disabled="!stampDataUrl" @click="confirmStamp">
            {{ m.ofd.annotations.addStamp }}
          </button>
        </div>
      </div>
    </div>
  </div>
</template>

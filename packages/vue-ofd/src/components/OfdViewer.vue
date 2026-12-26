<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import {
  formatOfficeMessage,
  saveBytesToLocal,
  type OfficeMessagesOverride,
} from "@arcships/office-interaction"
import {
  MM_TO_PX_96,
  exportOfdAsPdf,
  exportOfdBytes,
  parseOfdBytes,
  verifyOfdSeals,
  type OfdDocument,
  type OfdOutlineItem,
  type OfdSealInfo,
  type OfdSealVerificationResult,
  type OfdSealVerificationStatus,
  type OfdSealVerifier,
} from "@arcships/ofd-core"
import { provideOfdMessages } from "../i18n"
import OfdPageCanvas from "./OfdPageCanvas.vue"

export interface OfdViewerProps {
  source?: Uint8Array | ArrayBuffer | OfdDocument | null
  fileName?: string
  locale?: string
  messages?: OfficeMessagesOverride
  initialZoom?: number
  fitWidthByDefault?: boolean
  isDark?: boolean
  showSidebar?: boolean
  showInspector?: boolean
  defaultInspectorTab?: "seals" | "customTags" | "outlines" | "attachments"
  verifySealSignature?: OfdSealVerifier
}

const props = withDefaults(defineProps<OfdViewerProps>(), {
  source: null,
  fileName: "document.ofd",
  locale: undefined,
  messages: undefined,
  initialZoom: 1,
  fitWidthByDefault: true,
  isDark: false,
  showSidebar: true,
  showInspector: true,
  defaultInspectorTab: "seals",
  verifySealSignature: undefined,
})

const emit = defineEmits<{
  (e: "loaded", doc: OfdDocument): void
  (e: "error", err: Error): void
  (e: "page-change", pageIndex: number): void
  (e: "seal-click", seal: OfdSealInfo): void
  (e: "seal-verified", results: Record<string, OfdSealVerificationResult>): void
}>()

const m = provideOfdMessages(
  () => props.locale,
  () => props.messages,
)

const doc = shallowRef<OfdDocument | null>(null)
const sealVerifications = shallowRef<Record<string, OfdSealVerificationResult>>({})
let verifySeq = 0
const loadError = ref<string | null>(null)
const currentPageIndex = ref(0)
const zoom = ref(props.initialZoom)
const zoomMode = ref<"fit-width" | "manual">(props.fitWidthByDefault ? "fit-width" : "manual")
const canvasScrollRef = ref<HTMLElement | null>(null)
const sidebarOpen = ref(props.showSidebar)
const inspectorOpen = ref(props.showInspector)
const inspectorTab = ref<"seals" | "customTags" | "outlines" | "attachments">(props.defaultInspectorTab)
const searchQuery = ref("")
const copiedKey = ref<string | null>(null)
let resizeObserver: ResizeObserver | null = null

function applyFitWidth(): void {
  if (zoomMode.value !== "fit-width") return
  const el = canvasScrollRef.value
  const page = activePage.value
  if (!el || !page) return
  const naturalWidth = page.widthMm * MM_TO_PX_96
  if (naturalWidth <= 0) return
  const available = Math.max(120, el.clientWidth - 36)
  const next = Math.min(2, Math.max(0.3, Math.floor((available / naturalWidth) * 100) / 100))
  zoom.value = next
}

onMounted(() => {
  if (typeof ResizeObserver !== "undefined") {
    resizeObserver = new ResizeObserver(() => {
      applyFitWidth()
    })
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

function loadSource(src: OfdViewerProps["source"]): void {
  loadError.value = null
  if (!src) {
    doc.value = null
    runSealVerification(null)
    return
  }
  try {
    let parsed: OfdDocument
    if (src instanceof Uint8Array) {
      parsed = parseOfdBytes(src)
    } else if (src instanceof ArrayBuffer) {
      parsed = parseOfdBytes(new Uint8Array(src))
    } else {
      parsed = src
    }
    doc.value = parsed
    currentPageIndex.value = 0
    if (parsed.seals.length > 0 && props.defaultInspectorTab === "seals") {
      inspectorTab.value = "seals"
    } else if (Object.keys(parsed.customTags).length > 0 && parsed.seals.length === 0) {
      inspectorTab.value = "customTags"
    }
    emit("loaded", parsed)
    runSealVerification(parsed)
  } catch (err) {
    const error = err instanceof Error ? err : new Error(String(err))
    doc.value = null
    runSealVerification(null)
    loadError.value = error.message || m.value.ofd.states.invalidOfd
    emit("error", error)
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
    if (doc.value) runSealVerification(doc.value)
  },
)

const pageCount = computed(() => doc.value?.pages.length ?? 0)
const activePage = computed(() => doc.value?.pages[currentPageIndex.value] ?? null)
const customTagEntries = computed(() => Object.entries(doc.value?.customTags ?? {}))
const hasSeals = computed(() => (doc.value?.seals.length ?? 0) > 0)

watch(
  [activePage, canvasScrollRef, sidebarOpen, inspectorOpen],
  () => {
    if (resizeObserver && canvasScrollRef.value) {
      resizeObserver.observe(canvasScrollRef.value)
    }
    requestAnimationFrame(() => applyFitWidth())
  },
)

function goToPage(index: number): void {
  if (!doc.value) return
  const clamped = Math.max(0, Math.min(doc.value.pages.length - 1, index))
  currentPageIndex.value = clamped
  emit("page-change", clamped)
}

function zoomIn(): void {
  zoomMode.value = "manual"
  zoom.value = Math.min(3, Math.round((zoom.value + 0.15) * 100) / 100)
}

function zoomOut(): void {
  zoomMode.value = "manual"
  zoom.value = Math.max(0.3, Math.round((zoom.value - 0.15) * 100) / 100)
}

function resetZoom(): void {
  zoomMode.value = "manual"
  zoom.value = 1
}

function fitWidth(): void {
  zoomMode.value = "fit-width"
  applyFitWidth()
}

function onOutlineClick(item: OfdOutlineItem): void {
  if (item.pageIndex !== undefined) {
    goToPage(item.pageIndex)
  }
}

async function copyTagValue(key: string, value: string): Promise<void> {
  try {
    await navigator.clipboard?.writeText(value)
    copiedKey.value = key
    window.setTimeout(() => {
      if (copiedKey.value === key) copiedKey.value = null
    }, 1500)
  } catch {
    // Ignore clipboard unavailability in headless environments.
  }
}

async function downloadOfd(): Promise<void> {
  if (!doc.value) return
  const bytes = exportOfdBytes(doc.value, { mode: "incremental" })
  await saveBytesToLocal(bytes, {
    fileName: props.fileName.endsWith(".ofd") ? props.fileName : `${props.fileName}.ofd`,
    mimeType: "application/ofd",
  })
}

async function downloadPdf(): Promise<void> {
  if (!doc.value) return
  const pdfBytes = exportOfdAsPdf(doc.value)
  const baseName = props.fileName.replace(/\.ofd$/iu, "")
  await saveBytesToLocal(pdfBytes, {
    fileName: `${baseName}.pdf`,
    mimeType: "application/pdf",
  })
}

defineExpose({
  getDocument: () => doc.value,
  goToPage,
  exportOfdBytes: (mode: "incremental" | "rewrite" = "incremental") =>
    doc.value ? exportOfdBytes(doc.value, { mode }) : new Uint8Array(),
  exportOfdAsPdf: () => (doc.value ? exportOfdAsPdf(doc.value) : new Uint8Array()),
})
</script>

<template>
  <div class="ofd-shell" data-ofd-component="viewer" :data-office-theme="props.isDark ? 'dark' : 'light'">
    <div class="ofd-toolbar" role="toolbar" :aria-label="m.ofd.toolbar.label">
      <div class="ofd-toolbar-group">
        <button
          type="button"
          class="ofd-btn"
          :class="{ 'ofd-btn--active': sidebarOpen }"
          :aria-label="m.ofd.toolbar.toggleSidebar"
          @click="sidebarOpen = !sidebarOpen"
        >
          {{ m.ofd.toolbar.thumbnails }}
        </button>
        <button
          type="button"
          class="ofd-btn"
          :disabled="currentPageIndex <= 0"
          :aria-label="m.ofd.toolbar.previousPage"
          @click="goToPage(currentPageIndex - 1)"
        >
          &lsaquo;
        </button>
        <span class="ofd-badge" data-ofd-page-indicator>
          {{ formatOfficeMessage(m.ofd.viewer.pageIndicator, { current: pageCount ? currentPageIndex + 1 : 0, total: pageCount }) }}
        </span>
        <button
          type="button"
          class="ofd-btn"
          :disabled="currentPageIndex >= pageCount - 1"
          :aria-label="m.ofd.toolbar.nextPage"
          @click="goToPage(currentPageIndex + 1)"
        >
          &rsaquo;
        </button>
      </div>

      <div class="ofd-toolbar-group">
        <button type="button" class="ofd-btn" :aria-label="m.ofd.viewer.zoomOut" @click="zoomOut">−</button>
        <button type="button" class="ofd-btn" :aria-label="m.ofd.viewer.actualSize" @click="resetZoom">
          {{ Math.round(zoom * 100) }}%
        </button>
        <button type="button" class="ofd-btn" :aria-label="m.ofd.viewer.zoomIn" @click="zoomIn">+</button>
        <button
          type="button"
          class="ofd-btn"
          :class="{ 'ofd-btn--active': zoomMode === 'fit-width' }"
          :aria-label="m.ofd.viewer.fitWidth"
          @click="fitWidth"
        >
          {{ m.ofd.viewer.fitWidth }}
        </button>
      </div>

      <input
        v-model="searchQuery"
        type="search"
        class="ofd-input"
        :placeholder="m.ofd.toolbar.searchPlaceholder"
        :aria-label="m.ofd.toolbar.searchPlaceholder"
      />

      <div class="ofd-toolbar-spacer" />

      <div class="ofd-toolbar-group">
        <button type="button" class="ofd-btn" :disabled="!doc" @click="downloadOfd">
          {{ m.ofd.editor.exportIncremental }}
        </button>
        <button type="button" class="ofd-btn ofd-btn--primary" :disabled="!doc" @click="downloadPdf">
          {{ m.ofd.editor.exportPdf }}
        </button>
        <button
          type="button"
          class="ofd-btn"
          :class="{ 'ofd-btn--active': inspectorOpen }"
          @click="inspectorOpen = !inspectorOpen"
        >
          {{ m.ofd.toolbar.seals }}
        </button>
      </div>
    </div>

    <div v-if="hasSeals" class="ofd-banner ofd-banner--signed" role="status" data-ofd-signed-banner>
      <span>{{ m.ofd.viewer.signedReadOnlyNotice }}</span>
    </div>

    <div v-if="loadError" class="ofd-empty" role="alert">
      <div>
        <strong>{{ m.ofd.viewer.errorTitle }}</strong>
        <p>{{ loadError }}</p>
      </div>
    </div>

    <div v-else-if="!doc" class="ofd-empty">
      <div>
        <strong>{{ m.ofd.viewer.emptyTitle }}</strong>
        <p>{{ m.ofd.viewer.emptyDescription }}</p>
      </div>
    </div>

    <div v-else-if="doc.pages.length === 0" class="ofd-empty">
      {{ m.ofd.states.noPages }}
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
            :search-query="searchQuery"
            @seal-click="(seal) => { inspectorOpen = true; inspectorTab = 'seals'; emit('seal-click', seal) }"
          />
        </div>
      </main>

      <aside v-if="inspectorOpen" class="ofd-inspector">
        <div class="ofd-inspector-tabs" role="tablist">
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'seals' }"
            :aria-selected="inspectorTab === 'seals'"
            @click="inspectorTab = 'seals'"
          >
            {{ m.ofd.toolbar.seals }} ({{ doc.seals.length }})
          </button>
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'customTags' }"
            :aria-selected="inspectorTab === 'customTags'"
            @click="inspectorTab = 'customTags'"
          >
            {{ m.ofd.toolbar.customTags }}
          </button>
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'outlines' }"
            :aria-selected="inspectorTab === 'outlines'"
            @click="inspectorTab = 'outlines'"
          >
            {{ m.ofd.toolbar.outlines }}
          </button>
          <button
            type="button"
            role="tab"
            class="ofd-inspector-tab"
            :class="{ 'ofd-inspector-tab--active': inspectorTab === 'attachments' }"
            :aria-selected="inspectorTab === 'attachments'"
            @click="inspectorTab = 'attachments'"
          >
            {{ m.ofd.toolbar.attachments }}
          </button>
        </div>

        <div class="ofd-inspector-body">
          <!-- Electronic Seals Panel -->
          <template v-if="inspectorTab === 'seals'">
            <div class="ofd-disclaimer" data-ofd-seal-disclaimer>
              {{ m.ofd.seals.structuralOnlyDisclaimer }}
            </div>
            <div v-if="doc.seals.length === 0">{{ m.ofd.seals.empty }}</div>
            <div v-for="seal in doc.seals" :key="seal.signId" class="ofd-card" :data-ofd-seal-card="seal.signId">
              <div class="ofd-card-title">{{ seal.sealName || seal.signId }}</div>
              <img
                v-if="seal.pictureDataUrl && seal.pictureType !== 'ofd'"
                :src="seal.pictureDataUrl"
                :alt="seal.sealName || seal.signId"
                class="ofd-seal-thumb"
              />
              <span class="ofd-badge ofd-badge--warning">
                {{ seal.pictureType === 'ofd' ? m.ofd.seals.subOfdSeal : m.ofd.seals.rasterSeal }}
              </span>
              <div class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.seals.sealIdLabel }}</span>
                <span>{{ seal.signId }}</span>
              </div>
              <div v-if="seal.providerName" class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.seals.signerLabel }}</span>
                <span>{{ seal.providerName }}</span>
              </div>
              <div v-if="seal.signatureDateTime" class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.seals.signTimeLabel }}</span>
                <span>{{ seal.signatureDateTime }}</span>
              </div>
              <div class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.seals.digestLabel }}</span>
                <span>{{ (seal.structuralDigests[seal.signaturePath] ?? '').slice(0, 12) }}…</span>
              </div>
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

          <!-- CustomTags Structured Invoice Inspector -->
          <template v-else-if="inspectorTab === 'customTags'">
            <div v-if="customTagEntries.length === 0">{{ m.ofd.customTags.empty }}</div>
            <div v-else class="ofd-card" data-ofd-custom-tags>
              <div class="ofd-card-title">{{ m.ofd.customTags.invoiceSection }}</div>
              <div v-for="[key, val] in customTagEntries" :key="key" class="ofd-kv">
                <span class="ofd-kv-key">{{ key }}</span>
                <button type="button" class="ofd-outline-btn" @click="copyTagValue(key, val)">
                  {{ copiedKey === key ? m.ofd.customTags.copied : val }}
                </button>
              </div>
            </div>
          </template>

          <!-- Outlines -->
          <template v-else-if="inspectorTab === 'outlines'">
            <div v-if="doc.outlines.length === 0">{{ m.ofd.thumbnails.empty }}</div>
            <button
              v-for="item in doc.outlines"
              :key="item.title"
              type="button"
              class="ofd-outline-btn"
              @click="onOutlineClick(item)"
            >
              {{ item.title }}
            </button>
          </template>

          <!-- Attachments -->
          <template v-else>
            <div v-if="doc.attachments.length === 0">{{ m.ofd.thumbnails.empty }}</div>
            <div v-for="att in doc.attachments" :key="att.id" class="ofd-card">
              <div class="ofd-card-title">{{ att.name }}</div>
              <div class="ofd-kv">
                <span class="ofd-kv-key">{{ m.ofd.customTags.tagName }}</span>
                <span>{{ att.format ?? att.id }}</span>
              </div>
            </div>
          </template>
        </div>
      </aside>
    </div>
  </div>
</template>

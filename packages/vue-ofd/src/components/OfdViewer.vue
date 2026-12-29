<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from "vue"
import {
  formatOfficeMessage,
  saveBytesToLocal,
  type OfficeMessagesOverride,
} from "@arcships/office-interaction"
import {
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
import {
  OfficeEmptyState,
  OfficeErrorState,
  OfficeIcon,
  OfficeInspectorPane,
  OfficeNavPane,
  OfficeRibbon,
  OfficeStatusBar,
  useOfficeTheme,
  type OfficeInspectorTab,
  type OfficeNavTab,
} from "@arcships/vue-ui"
import { useOfdViewport } from "../composables/useOfdViewport"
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

const themeCtx = useOfficeTheme()
const resolvedTheme = computed(() =>
  props.isDark || themeCtx.isDark.value ? "dark" : "light",
)

const doc = shallowRef<OfdDocument | null>(null)
const sealVerifications = shallowRef<Record<string, OfdSealVerificationResult>>({})
let verifySeq = 0
const loadError = ref<string | null>(null)
const currentPageIndex = ref(0)
const shellRef = ref<HTMLElement | null>(null)
const canvasScrollRef = ref<HTMLElement | null>(null)
const sidebarOpen = ref(props.showSidebar)
const inspectorOpen = ref(props.showInspector)
const inspectorTab = ref<"seals" | "customTags" | "outlines" | "attachments">(
  props.defaultInspectorTab,
)
const copiedKey = ref<string | null>(null)
const navTab = ref("pages")

const pageCount = computed(() => doc.value?.pages.length ?? 0)
const activePage = computed(() => doc.value?.pages[currentPageIndex.value] ?? null)
const customTagEntries = computed(() => Object.entries(doc.value?.customTags ?? {}))
const hasSeals = computed(() => (doc.value?.seals.length ?? 0) > 0)

const viewport = useOfdViewport({
  shellRef,
  canvasScrollRef,
  activePage,
  initialZoom: () => props.initialZoom,
  fitWidthByDefault: () => props.fitWidthByDefault,
  onBreakpointChange: (bp) => {
    const isDesk = bp === "desktop"
    sidebarOpen.value = isDesk ? props.showSidebar : false
    inspectorOpen.value = isDesk ? props.showInspector : false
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

onBeforeUnmount(() => {
  verifySeq += 1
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

function goToPage(index: number): void {
  if (!doc.value) return
  const clamped = Math.max(0, Math.min(doc.value.pages.length - 1, index))
  currentPageIndex.value = clamped
  emit("page-change", clamped)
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

const searchOpen = ref(false)
const searchQuery = ref("")
const OFD_APP_BADGE = "OFD"

const navTabs = computed<OfficeNavTab[]>(() => [
  {
    id: "pages",
    label: m.value.ofd.thumbnails.label,
    icon: "layout-grid",
  },
])

const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  {
    id: "seals",
    label: `${m.value.ofd.toolbar.seals} (${doc.value?.seals.length ?? 0})`,
    icon: "shield-check",
  },
  {
    id: "customTags",
    label: m.value.ofd.toolbar.customTags,
    icon: "braces",
  },
  {
    id: "outlines",
    label: m.value.ofd.toolbar.outlines,
    icon: "list-tree",
  },
  {
    id: "attachments",
    label: m.value.ofd.toolbar.attachments,
    icon: "paperclip",
  },
])

const pageIndicatorText = computed(() =>
  formatOfficeMessage(m.value.ofd.viewer.pageIndicator, {
    current: pageCount.value ? currentPageIndex.value + 1 : 0,
    total: pageCount.value,
  }),
)

const zoomDisplayLabel = computed(() =>
  zoomMode.value === "fit-width"
    ? m.value.ofd.viewer.fitWidth
    : `${effectiveZoomPct.value}%`,
)

defineExpose({
  getDocument: () => doc.value,
  goToPage,
  exportOfdBytes: (mode: "incremental" | "rewrite" = "incremental") =>
    doc.value ? exportOfdBytes(doc.value, { mode }) : new Uint8Array(),
  exportOfdAsPdf: () => (doc.value ? exportOfdAsPdf(doc.value) : new Uint8Array()),
})
</script>

<template>
  <div
    ref="shellRef"
    class="ofd-shell"
    data-ofd-component="viewer"
    data-office-app="ofd"
    :data-office-theme="resolvedTheme"
    :data-ofd-bp="breakpoint"
  >
    <OfficeRibbon
      variant="viewer"
      :nav-open="sidebarOpen"
      :inspector-open="inspectorOpen"
      :is-mobile="isMobile"
      :show-quick-access="false"
      :show-nav-toggle="true"
      :show-inspector-toggle="false"
      :file-name="props.fileName"
      :app-badge="OFD_APP_BADGE"
      :label="m.ofd.toolbar.label"
      :nav-label="m.ofd.toolbar.thumbnails"
      :inspector-label="m.ofd.toolbar.seals"
      @toggle-nav="sidebarOpen = !sidebarOpen"
      @toggle-inspector="inspectorOpen = !inspectorOpen"
    >
      <template #viewer-center>
        <div v-if="!isMobile" class="ofd-header-controls">
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="!doc || currentPageIndex <= 0"
            :aria-label="m.ofd.toolbar.previousPage"
            :title="m.ofd.toolbar.previousPage"
            @click="goToPage(currentPageIndex - 1)"
          >
            <OfficeIcon name="chevron-left" :size="14" />
          </button>
          <span class="ofd-header-page" data-ofd-page-indicator>{{ pageIndicatorText }}</span>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="!doc || currentPageIndex >= pageCount - 1"
            :aria-label="m.ofd.toolbar.nextPage"
            :title="m.ofd.toolbar.nextPage"
            @click="goToPage(currentPageIndex + 1)"
          >
            <OfficeIcon name="chevron-right" :size="14" />
          </button>
          <span class="ofd-header-sep" aria-hidden="true" />
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="!doc"
            :aria-label="m.common.zoom.out"
            :title="m.common.zoom.out"
            @click="zoomOut"
          >
            <OfficeIcon name="zoom-out" :size="14" />
          </button>
          <button
            type="button"
            class="office-ribbon__qa-labeled ofd-header-zoom"
            :disabled="!doc"
            :aria-label="m.common.zoom.level"
            @click="cycleZoomPreset"
          >{{ zoomDisplayLabel }}</button>
          <button
            type="button"
            class="office-ribbon__qa-btn"
            :disabled="!doc"
            :aria-label="m.common.zoom.in"
            :title="m.common.zoom.in"
            @click="zoomIn"
          >
            <OfficeIcon name="zoom-in" :size="14" />
          </button>
        </div>
      </template>

      <template #meta>
        <button
          type="button"
          class="office-ribbon__qa-btn"
          :class="{ 'office-ribbon__qa-btn--active': searchOpen }"
          :aria-label="m.common.search.placeholder"
          :aria-pressed="searchOpen"
          :title="m.common.search.placeholder"
          @click="searchOpen = !searchOpen"
        >
          <OfficeIcon name="search" :size="14" />
        </button>
        <button
          v-if="!isMobile"
          type="button"
          class="office-ribbon__qa-btn"
          :disabled="!doc"
          :aria-label="m.ofd.editor.exportIncremental"
          :title="m.ofd.editor.exportIncremental"
          @click="downloadOfd"
        >
          <OfficeIcon name="save" :size="14" />
        </button>
        <button
          type="button"
          class="office-ribbon__qa-btn"
          :disabled="!doc"
          :aria-label="m.ofd.editor.exportPdf"
          :title="m.ofd.editor.exportPdf"
          @click="downloadPdf"
        >
          <OfficeIcon name="file-output" :size="14" />
        </button>
        <button
          type="button"
          class="office-ribbon__qa-labeled"
          :class="{ 'office-ribbon__qa-labeled--active': inspectorOpen }"
          :aria-label="m.ofd.toolbar.seals"
          :aria-pressed="inspectorOpen"
          :title="m.ofd.toolbar.seals"
          @click="inspectorOpen = !inspectorOpen"
        >
          <OfficeIcon :name="inspectorOpen ? 'panel-right-close' : 'panel-right-open'" :size="14" />
          <span class="office-ribbon__viewer-toggle-label">{{ m.ofd.toolbar.seals }}</span>
        </button>
      </template>
    </OfficeRibbon>

    <div
      v-if="hasSeals"
      class="ofd-banner ofd-banner--signed"
      role="status"
      data-ofd-signed-banner
    >
      <OfficeIcon name="lock" :size="13" />
      <span class="ofd-banner__text">{{ m.ofd.viewer.signedReadOnlyNotice }}</span>
    </div>

    <div
      v-if="searchOpen"
      class="ofd-subbar"
    >
      <div class="ofd-search" :class="{ 'ofd-search--mobile': isMobile }">
        <OfficeIcon name="search" :size="13" />
        <input
          v-model="searchQuery"
          type="search"
          class="ofd-search__input"
          :placeholder="m.ofd.toolbar.searchPlaceholder"
          :aria-label="m.ofd.toolbar.searchPlaceholder"
        />
        <button
          v-if="searchQuery"
          type="button"
          class="ofd-search__clear"
          :aria-label="m.vueUi.primitives.close"
          @click="searchQuery = ''"
        >
          <OfficeIcon name="x" :size="11" />
        </button>
      </div>
    </div>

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
        :title="m.ofd.viewer.emptyTitle"
        :description="m.ofd.viewer.emptyDescription"
      />
    </div>

    <div v-else-if="doc.pages.length === 0" class="ofd-state-host">
      <OfficeEmptyState
        icon="file-text"
        :title="m.ofd.states.noPages"
        description=""
      />
    </div>

    <div v-else class="ofd-workspace">
      <OfficeNavPane
        :open="sidebarOpen"
        :tabs="navTabs"
        :active-tab="navTab"
        :presentation="breakpoint === 'desktop' ? 'docked' : 'overlay'"
        :title="m.ofd.thumbnails.label"
        :close-label="m.vueUi.primitives.close"
        @update:active-tab="navTab = $event"
        @close="sidebarOpen = false"
      >
        <div class="ofd-sidebar__body">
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
        </div>
      </div>

      <OfficeInspectorPane
        v-if="inspectorOpen"
        :tabs="inspectorTabs"
        :active-tab="inspectorTab"
        :presentation="inspectorPresentation"
        :title="m.ofd.seals.label"
        :scope-label="`${props.fileName} · GB/T 33190-2016`"
        :close-label="m.vueUi.primitives.close"
        @update:active-tab="inspectorTab = $event as 'seals' | 'customTags' | 'outlines' | 'attachments'"
        @close="inspectorOpen = false"
      >
        <!-- Electronic Seals Panel -->
        <template v-if="inspectorTab === 'seals'">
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
            <img
              v-if="seal.pictureDataUrl && seal.pictureType !== 'ofd'"
              :src="seal.pictureDataUrl"
              :alt="seal.sealName || seal.signId"
              class="ofd-seal-thumb"
            />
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
        </template>

        <!-- CustomTags Structured Invoice Inspector -->
        <template v-else-if="inspectorTab === 'customTags'">
          <OfficeEmptyState
            v-if="customTagEntries.length === 0"
            compact
            icon="braces"
            :title="m.ofd.customTags.empty"
            description=""
          />
          <div v-else class="ofd-card" data-ofd-custom-tags>
            <div class="ofd-card-title">
              <OfficeIcon name="braces" :size="14" color="var(--office-app-accent)" />
              <span>{{ m.ofd.customTags.invoiceSection }}</span>
            </div>
            <div v-for="[key, val] in customTagEntries" :key="key" class="ofd-kv">
              <span class="ofd-kv-key">{{ key }}</span>
              <button type="button" class="ofd-copy-btn" @click="copyTagValue(key, val)">
                <span>{{ copiedKey === key ? m.ofd.customTags.copied : val }}</span>
                <OfficeIcon :name="copiedKey === key ? 'check' : 'copy'" :size="11" />
              </button>
            </div>
          </div>
        </template>

        <!-- Outlines -->
        <template v-else-if="inspectorTab === 'outlines'">
          <OfficeEmptyState
            v-if="doc.outlines.length === 0"
            compact
            icon="list-tree"
            :title="m.ofd.thumbnails.empty"
            description=""
          />
          <button
            v-for="item in doc.outlines"
            :key="item.title"
            type="button"
            class="ofd-outline-btn"
            @click="onOutlineClick(item)"
          >
            <OfficeIcon name="chevron-right" :size="12" />
            <span>{{ item.title }}</span>
          </button>
        </template>

        <!-- Attachments -->
        <template v-else>
          <OfficeEmptyState
            v-if="doc.attachments.length === 0"
            compact
            icon="paperclip"
            :title="m.ofd.thumbnails.empty"
            description=""
          />
          <div v-for="att in doc.attachments" :key="att.id" class="ofd-card">
            <div class="ofd-card-title">
              <OfficeIcon name="paperclip" :size="13" />
              <span>{{ att.name }}</span>
            </div>
            <div class="ofd-kv">
              <span class="ofd-kv-key">{{ m.ofd.customTags.tagName }}</span>
              <span>{{ att.format ?? att.id }}</span>
            </div>
          </div>
        </template>
      </OfficeInspectorPane>
    </div>

    <OfficeStatusBar
      :zoom="effectiveZoomPct"
      :zoom-label="zoomDisplayLabel"
      :min-zoom="30"
      :max-zoom="200"
      :zoom-step="10"
      :fit-label="m.ofd.viewer.fitWidth"
      :is-mobile="isMobile"
      :show-nav-toggle="false"
      :show-inspector-toggle="false"
      :label="m.common.chrome.statusBar"
      @update:zoom="setZoomPct"
      @fit="cycleZoomPreset"
    >
      <template #start>
        <div class="ofd-status-pager">
          <button
            type="button"
            class="ofd-btn ofd-btn--icon"
            :disabled="!doc || currentPageIndex <= 0"
            :aria-label="m.ofd.toolbar.previousPage"
            @click="goToPage(currentPageIndex - 1)"
          >
            <OfficeIcon name="chevron-left" :size="13" />
          </button>
          <span class="ofd-status-pager__indicator" data-ofd-page-indicator>
            {{ pageIndicatorText }}
          </span>
          <button
            type="button"
            class="ofd-btn ofd-btn--icon"
            :disabled="!doc || currentPageIndex >= pageCount - 1"
            :aria-label="m.ofd.toolbar.nextPage"
            @click="goToPage(currentPageIndex + 1)"
          >
            <OfficeIcon name="chevron-right" :size="13" />
          </button>
        </div>
        <template v-if="!isMobile">
          <span class="ofd-status-sep" aria-hidden="true" />
          <span class="ofd-status-meta">GB/T 33190-2016</span>
          <span
            v-if="hasSeals"
            class="ofd-status-badge ofd-status-badge--warn"
          >
            <OfficeIcon name="shield-check" :size="11" />
            <span>{{ m.ofd.toolbar.seals }} ({{ doc?.seals.length ?? 0 }})</span>
          </span>
        </template>
      </template>
    </OfficeStatusBar>
  </div>
</template>

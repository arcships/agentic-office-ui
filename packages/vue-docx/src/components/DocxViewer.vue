<template>
  <div
    ref="viewerRef"
    class="docx-viewer"
    :class="[{ 'docx-viewer--dark': darkTheme }, className]"
    :style="viewerRootStyle"
    data-testid="docx-viewer"
    :data-state="viewerState"
    :data-file-drop-active="isDragOver ? 'true' : undefined"
    :data-office-theme="darkTheme ? 'dark' : 'light'"
    data-office-app="docx"
    data-office-density="comfortable"
    :data-show-tracked-changes="String(effectiveShowTrackedChanges)"
    :data-show-comments="String(effectiveShowComments)"
    :data-view-only="viewOnlyReason ? 'true' : undefined"
    tabindex="0"
    @keydown="onViewerKeydown"
    @dragenter="onDragEnter"
    @dragover="onDragOver"
    @dragleave="onDragLeave"
    @drop="onDrop"
  >
    <input
      ref="uploadInputRef"
      class="docx-viewer__file-input"
      type="file"
      :accept="DOCX_FILE_ACCEPT"
      @change="onUploadChange"
    />

    <OfficeLiveStatus
      test-id="docx-live-status"
      :message="liveStatusMessage"
      :busy="liveStatusBusy"
    />

    <DocxViewerToolbar
      v-if="showToolbar"
      ref="toolbarRef"
      :can-download="Boolean(effectiveFile) && !viewOnlyReason"
      :current-page="currentPage"
      :disabled="isLoading || Boolean(error) || !renderableModel"
      :file-name="displayFileName"
      :is-dark="darkTheme"
      :sidebar-open="sidebarOpen"
      :show-upload="showUpload"
      :show-download="showDownload"
      :show-file-name="toolbarFileName"
      :show-search="toolbarSearch"
      :show-view-controls="toolbarViewControls"
      :show-review-controls="toolbarReviewControls"
      :show-tracked-changes="effectiveShowTrackedChanges"
      :revision-display="effectiveRevisionDisplay"
      :show-comments="effectiveShowComments"
      :tracked-change-count="viewerTrackedChanges.length"
      :comment-count="viewerComments.length"
      :total-pages="totalPages"
      :zoom="zoomPercent"
      :view-mode="effectiveViewMode"
      :fit-mode="fitMode"
      :search-query="searchQuery"
      :search-case-sensitive="searchOptions.caseSensitive"
      :search-whole-word="searchOptions.wholeWord"
      :search-regex="searchOptions.regex"
      :search-result-count="searchState.matches.length"
      :search-result-index="searchState.activeIndex"
      @download="downloadFile"
      @select-page="selectPage"
      @toggle-sidebar="sidebarOpen = !sidebarOpen"
      @toggle-tracked-changes="toggleTrackedChanges"
      @toggle-comments="toggleComments"
      @update:revision-display="setRevisionDisplay"
      @update:search-query="searchQuery = $event"
      @update:search-case-sensitive="setSearchOption('caseSensitive', $event)"
      @update:search-whole-word="setSearchOption('wholeWord', $event)"
      @update:search-regex="setSearchOption('regex', $event)"
      @search-next="selectSearchResult(1)"
      @search-previous="selectSearchResult(-1)"
      @search-close="closeSearch"
      @toggle-theme="toggleTheme"
      @update:zoom="applyToolbarZoom"
      @update:view-mode="setViewMode"
      @update:fit-mode="setFitMode"
      @upload="uploadInputRef?.click()"
    />

    <div
      v-if="viewOnlyReason"
      class="docx-viewer__view-only"
      data-testid="docx-view-only-reason"
      role="note"
    >
      {{ viewOnlyReason }}
    </div>

    <div
      v-if="dropError"
      class="docx-viewer__drop-error"
      data-testid="docx-drop-error"
      role="alert"
    >
      {{ dropError }}
    </div>

    <div class="docx-viewer__body">
      <div
        v-if="isDragOver"
        class="docx-viewer__drop-overlay"
        data-testid="docx-drop-overlay"
        aria-hidden="true"
      >
        <div class="docx-viewer__drop-badge">{{ m.docx.dragOverlay.drop }}</div>
      </div>

      <OfficeNavPane
        :open="Boolean(sidebarOpen && renderableModel)"
        :presentation="viewerNavPresentation"
        :tabs="viewerNavTabs"
        :active-tab="viewerNavTab"
        :title="m.common.chrome.navigation"
        :close-label="m.common.chrome.closeNavigation"
        @update:active-tab="viewerNavTab = $event as 'outline' | 'pages'"
        @close="sidebarOpen = false"
      >
        <div v-if="viewerNavTab === 'outline'" class="docx-viewer-outline" data-testid="docx-viewer-outline">
          <button
            v-for="heading in viewerHeadings"
            :key="heading.index"
            type="button"
            class="docx-viewer-outline__item"
            :style="{ paddingInlineStart: `${8 + (heading.level - 1) * 12}px` }"
            :title="heading.text"
            @click="onSelectViewerHeading(heading.index)"
          >
            <span class="docx-viewer-outline__text">{{ heading.text }}</span>
          </button>
          <p v-if="viewerHeadings.length === 0" class="docx-viewer-outline__empty">
            {{ m.common.chrome.noOutline }}
          </p>
        </div>
        <DocxThumbnailPanel
          v-else-if="renderableModel"
          :model="renderableModel"
          :layout-options="layoutOptions"
          :is-dark="darkTheme"
          :current-page="currentPage"
          :total-pages="totalPages"
          :show-toggle="false"
          mode="inline"
          @select-page="selectPageIndex"
        />
      </OfficeNavPane>

      <div
        ref="contentRef"
        class="docx-viewer__content"
        role="region"
        :aria-label="displayFileName || m.docx.thumbnail.pages"
      >
        <DocxHorizontalRuler
          v-if="showRuler && renderableModel"
          :surface-el="contentRef"
        />
        <div v-if="isLoading" class="docx-viewer-state" data-testid="docx-loading-state">
          <OfficeLoadingState
            compact
            :title="m.docx.viewer.loadingTitle"
            :description="m.docx.viewer.loadingDetail"
          />
        </div>

        <div
          v-else-if="error"
          class="docx-viewer-state docx-viewer-state--error"
          data-testid="load-error"
          :data-error-code="errorCode(error)"
          :data-error-phase="errorDetail(error, 'phase')"
          :data-error-limit="errorDetail(error, 'limit')"
          :data-error-actual="errorNumber(error, 'actual')"
          :data-error-allowed="errorNumber(error, 'allowed')"
        >
          <OfficeErrorState
            compact
            :title="m.docx.viewer.errorTitle"
            :show-retry="false"
          >
            <template v-if="errorCode(error)" #description>
              <span class="docx-viewer-error-code">{{ errorCode(error) }}</span>
              <span>{{ error.message }}</span>
            </template>
            <template #actions>
              <OfficeButton
                v-if="showUpload"
                variant="outline"
                size="sm"
                @click="uploadInputRef?.click()"
              >{{ m.docx.viewer.chooseAnother }}</OfficeButton>
            </template>
          </OfficeErrorState>
        </div>

        <div v-else-if="!renderableModel" class="docx-viewer-state docx-viewer-state--empty">
          <OfficeEmptyState
            compact
            icon="file-text"
            :title="m.docx.viewer.emptyTitle"
            :description="effectiveEmptyState"
          >
            <template #actions>
              <OfficeButton
                v-if="showUpload"
                variant="outline"
                size="sm"
                @click="uploadInputRef?.click()"
              >{{ m.docx.viewer.chooseFile }}</OfficeButton>
            </template>
          </OfficeEmptyState>
        </div>

        <DocxDocumentSurface
          v-else
          ref="documentSurfaceRef"
          :model="renderableModel"
          :layout-options="layoutOptions"
          :theme="darkTheme ? 'dark' : 'light'"
          :zoom="fitMode === 'none' ? zoomPercent / 100 : undefined"
          :fit-mode="fitMode === 'none' ? null : fitMode"
          :view-mode="effectiveViewMode"
          :spread-auto-fit="spreadAutoFit"
          :editable="false"
          :show-tracked-changes="effectiveShowTrackedChanges"
          :revision-display="effectiveRevisionDisplay"
          :show-comments="effectiveShowComments"
          :render-comment-card="renderCommentCard"
          :render-tracked-change-card="renderTrackedChangeCard"
          :locale="locale"
          :messages="messages"
          @page-count-change="onPageCountChange"
          @visible-page-range="onVisiblePageRange"
          @search-state-change="onSearchStateChange"
          @request-page-reveal="emit('requestPageReveal', $event)"
          @bookmark-missing="emit('bookmarkMissing', $event)"
          @update:zoom="onSurfaceZoom"
        />
      </div>
    </div>

    <OfficeStatusBar
      v-if="renderableModel"
      class="docx-viewer-statusbar"
      :page="currentPage"
      :total-pages="totalPages"
      :left-items="viewerStatusItems"
      :view-modes="viewerStatusViewModes"
      :active-view-mode="effectiveViewMode"
      :zoom="zoomPercent"
      :zoom-label="fitMode === 'width' ? m.common.chrome.fitWidth : undefined"
      :min-zoom="50"
      :max-zoom="200"
      :zoom-step="10"
      :fit-label="m.common.chrome.fitWidth"
      :file-name="displayFileName"
      :is-mobile="isNarrowContainer"
      :show-nav-toggle="true"
      :show-inspector-toggle="false"
      @update:active-view-mode="setViewMode($event as DocxViewMode)"
      @update:zoom="applyToolbarZoom"
      @fit="setFitMode(fitMode === 'width' ? 'none' : 'width')"
      @toggle-nav="sidebarOpen = !sidebarOpen"
    />
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import type { DocModel, DocxImportResult, DocxRevisionDisplay, DocxRuntime, DocxRuntimeLoader, LayoutOptions } from "@arcships/docx-core"
import {
  collectCommentsFromModel,
  collectTrackedChangesFromModel,
  createDocxRuntime,
  DocxImportError,
  isOpenDocumentModel,
  primeCommentAnchors,
} from "@arcships/docx-core"
import type { DocxSearchOptions, DocxSearchState } from "../composables/useDocxSearch"
import {
  DOCX_FILE_ACCEPT,
  isSupportedDocxFileName,
  SUPPORTED_DOCUMENT_FILE_EXTENSIONS,
  SUPPORTED_DOCUMENT_FILE_MIME_TYPES,
} from "../composables/docx-file-types"
import {
  FILE_DROP_OUTLINE,
  OfficeButton,
  OfficeEmptyState,
  OfficeErrorState,
  OfficeLiveStatus,
  OfficeLoadingState,
  OfficeNavPane,
  OfficeStatusBar,
  useFileDrop,
  useViewerKeys,
} from "@arcships/vue-ui"
import type {
  OfficeNavPresentation,
  OfficeNavTab,
  OfficeStatusViewMode,
  ViewerKeyCommand,
} from "@arcships/vue-ui"
import type { OfficeLocale, OfficeMessagesOverride } from "@arcships/office-interaction"
import DocxDocumentSurface from "./DocxDocumentSurface.vue"
import DocxHorizontalRuler from "./DocxHorizontalRuler.vue"
import {
  normalizeDocxFitMode,
  normalizeDocxViewMode,
  type DocxFitMode,
  type DocxViewMode,
} from "../composables/docx-view-mode"
import DocxThumbnailPanel from "./DocxThumbnailPanel.vue"
import DocxViewerToolbar from "./DocxViewerToolbar.vue"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { provideDocxMessages } from "../i18n"
import type { DocxBookmarkRevealResult } from "../composables/docx-bookmarks"

const props = withDefaults(
  defineProps<{
    file?: ArrayBuffer
    model?: DocModel
    className?: string
    layoutOptions?: LayoutOptions
    emptyState?: string
    runtime?: DocxRuntime
    fileName?: string
    showToolbar?: boolean
    /** Show the dynamic horizontal ruler above the paper canvas (desktop/tablet). */
    showRuler?: boolean
    showUpload?: boolean
    showDownload?: boolean
    /**
     * Opt-in: keep the find field inline in the toolbar row. The default row
     * matches the upstream Extend toolbar, where find lives in the actions
     * menu and on Ctrl/Cmd+F.
     */
    toolbarSearch?: boolean
    /** Opt-in: show the document file name in the toolbar row. */
    toolbarFileName?: boolean
    /** Opt-in: expose page-layout and fit commands in the actions menu. */
    toolbarViewControls?: boolean
    /** Opt-in: expose the review-display command in the actions menu. */
    toolbarReviewControls?: boolean
    defaultThumbnailsOpen?: boolean
    defaultZoom?: number
    /** Optional minimum height; the viewer itself does not impose one. */
    minHeight?: string | number
    isDark?: boolean
    defaultShowTrackedChanges?: boolean
    defaultShowComments?: boolean
    /**
     * Review display when `revisionDisplay` is uncontrolled. Defaults to
     * `inline`, showing insertions and deletions in the text flow and keeping
     * the right gutter for comments.
     */
    defaultRevisionDisplay?: DocxRevisionDisplay
    /** `null` follows the internal state; display only, export keeps revisions. */
    revisionDisplay?: DocxRevisionDisplay | null
    showTrackedChanges?: boolean | null
    showComments?: boolean | null
    /**
     * Page layout: `continuous` scrolling, `single` page at a time, or
     * two-page `spread`s. `null` follows the internal toolbar state.
     */
    viewMode?: import("../composables/docx-view-mode").DocxViewMode | null
    /** View mode used while `viewMode` is uncontrolled. Defaults to continuous. */
    defaultViewMode?: import("../composables/docx-view-mode").DocxViewMode
    /** Fit the paper to the viewport instead of using the zoom factor. */
    fitMode?: import("../composables/docx-view-mode").DocxFitMode | null
    /** Fit mode used while `fitMode` is uncontrolled. Defaults to `none` (zoom factor). */
    defaultFitMode?: import("../composables/docx-view-mode").DocxFitMode | "none"
    locale?: OfficeLocale
    messages?: OfficeMessagesOverride
    /** Host renderer that replaces comment cards in the page gutter. */
    renderCommentCard?: (
      props: import("@arcships/docx-core").DocxCommentCardRenderProps
    ) => unknown
    /** Host renderer that replaces tracked-change cards in the page gutter. */
    renderTrackedChangeCard?: (
      props: import("@arcships/docx-core").DocxTrackedChangeCardRenderProps
    ) => unknown
  }>(),
  {
    emptyState: undefined,
    fileName: "document.docx",
    showToolbar: true,
    showRuler: true,
    showUpload: true,
    showDownload: true,
    defaultThumbnailsOpen: false,
    defaultZoom: 100,
    minHeight: undefined,
    isDark: false,
    defaultShowTrackedChanges: true,
    defaultShowComments: true,
    defaultRevisionDisplay: "inline" as DocxRevisionDisplay,
    revisionDisplay: null,
    showTrackedChanges: null,
    showComments: null,
    viewMode: null,
    defaultViewMode: "continuous" as import("../composables/docx-view-mode").DocxViewMode,
    fitMode: null,
    defaultFitMode: "none" as const,
    toolbarSearch: false,
    toolbarFileName: false,
    toolbarViewControls: false,
    toolbarReviewControls: false,
    locale: "en",
    messages: undefined,
  },
)

const emit = defineEmits<{
  (event: "load-start"): void
  (event: "load-success", result: DocxImportResult): void
  (event: "load-error", error: Error): void
  (event: "file-selected", file: File): void
  (event: "update:isDark", isDark: boolean): void
  (event: "update:showTrackedChanges", visible: boolean): void
  (event: "update:showComments", visible: boolean): void
  (event: "update:revisionDisplay", display: DocxRevisionDisplay): void
  (event: "searchStateChange", state: DocxSearchState): void
  (event: "update:viewMode", mode: DocxViewMode): void
  (event: "update:fitMode", mode: DocxFitMode | "none"): void
  /** A bookmark reveal needs `pageIndex` mounted/visible in the host. */
  (event: "requestPageReveal", pageIndex: number): void
  /** An internal link named a bookmark this document does not contain. */
  (event: "bookmarkMissing", name: string): void
}>()

const DOCX_ZOOM_OPTIONS = [50, 75, 100, 125, 150, 175, 200]

const isLoading = ref(false)
const m = provideDocxMessages(() => props.locale, () => props.messages)
const error = ref<Error | undefined>()
const parsedModel = ref<DocModel | undefined>()
const layoutLimitExceeded = ref(false)
const pendingLoadResult = shallowRef<DocxImportResult | undefined>()
const internalFile = ref<ArrayBuffer | undefined>()
const internalFileName = ref("")
const uploadInputRef = ref<HTMLInputElement>()
const viewerRef = ref<HTMLElement>()
const contentRef = ref<HTMLElement | null>(null)
const toolbarRef = ref<InstanceType<typeof DocxViewerToolbar>>()
const documentSurfaceRef = ref<InstanceType<typeof DocxDocumentSurface>>()
const currentPage = ref(1)
const totalPages = ref(0)
const sidebarOpen = ref(props.defaultThumbnailsOpen)
const viewerNavTab = ref<"outline" | "pages">("pages")
const viewerContainerWidth = ref(0)
const viewerNavPresentation = computed<OfficeNavPresentation>(() =>
  viewerContainerWidth.value > 0 && viewerContainerWidth.value < 960 ? "overlay" : "docked",
)
const viewerNavTabs = computed<OfficeNavTab[]>(() => [
  { id: "outline", label: m.value.common.chrome.navOutline, icon: "list-tree" },
  { id: "pages", label: m.value.common.chrome.navPages, icon: "gallery-thumbnails" },
])
const viewerHeadings = computed(() => {
  const model = renderableModel.value
  if (!model) return []
  const out: Array<{ index: number; level: number; text: string }> = []
  model.nodes.forEach((node, index) => {
    if (node.type !== "paragraph") return
    const match = /^Heading([1-9])$/.exec(node.style?.styleId ?? "")
    const level = node.style?.headingLevel ?? (match ? Number(match[1]) : undefined)
    if (!level) return
    const text = node.children
      .map((child) => (child.type === "text" ? child.text : ""))
      .join("")
      .trim()
    if (text) out.push({ index, level, text })
  })
  return out
})
function onSelectViewerHeading(nodeIndex: number): void {
  const model = renderableModel.value
  if (!model) return
  const approxPage = Math.min(
    Math.max(0, totalPages.value - 1),
    Math.floor((nodeIndex / Math.max(1, model.nodes.length)) * Math.max(1, totalPages.value)),
  )
  selectPageIndex(approxPage)
}
const viewerWordCount = computed(() => {
  const model = renderableModel.value
  if (!model) return 0
  let count = 0
  for (const node of model.nodes) {
    if (node.type !== "paragraph") continue
    const text = node.children
      .map((child) => (child.type === "text" ? child.text : ""))
      .join("")
      .trim()
    if (text) count += text.replace(/\s+/g, "").length
  }
  return count
})
const viewerStatusItems = computed<string[]>(() => {
  const model = renderableModel.value
  if (!model) return []
  return [
    `${viewerWordCount.value} ${m.value.docx.refine.wordsUnit}`,
    `${model.nodes.length} ${m.value.docx.refine.blocksUnit}`,
  ]
})
const viewerStatusViewModes = computed<OfficeStatusViewMode[]>(() => [
  { id: "continuous", label: m.value.docx.toolbar.viewModeContinuous, icon: "file-text" },
  { id: "single", label: m.value.docx.toolbar.viewModeSingle, icon: "square" },
  { id: "spread", label: m.value.docx.toolbar.viewModeSpread, icon: "columns-2" },
])
const zoomPercent = ref(normalizeZoom(props.defaultZoom))
const darkTheme = ref(props.isDark)
const dropError = ref("")
const activeObjectUrls = new Set<string>()

function revokeTrackedObjectUrls(): void {
  for (const url of activeObjectUrls) {
    try {
      URL.revokeObjectURL(url)
    } catch {
      // Best-effort cleanup.
    }
  }
  activeObjectUrls.clear()
}

const fileDrop = useFileDrop({
  accept: {
    extensions: SUPPORTED_DOCUMENT_FILE_EXTENSIONS,
    mimeTypes: SUPPORTED_DOCUMENT_FILE_MIME_TYPES,
  },
  onFile: async (file) => {
    dropError.value = ""
    await loadDroppedOrSelectedFile(file)
  },
  onReject: () => {
    dropError.value = m.value.docx.viewer.unsupportedFile
  },
})
const { isDragOver, onDragEnter, onDragOver, onDragLeave, onDrop } = fileDrop

const minHeightStyle = computed(() => {
  const value = props.minHeight
  if (value === undefined) return undefined
  return { minHeight: typeof value === "number" ? `${value}px` : value }
})
const viewerRootStyle = computed(() => ({
  ...minHeightStyle.value,
  outline: isDragOver.value ? FILE_DROP_OUTLINE : undefined,
}))
const internalShowTrackedChanges = ref(props.defaultShowTrackedChanges)
const internalShowComments = ref(props.defaultShowComments)
const internalRevisionDisplay = ref<DocxRevisionDisplay>(
  props.defaultRevisionDisplay
)
const internalViewMode = ref<DocxViewMode>(normalizeDocxViewMode(props.defaultViewMode))
const spreadAutoFit = ref(true)
const internalFitMode = ref<DocxFitMode | "none">(
  normalizeDocxFitMode(props.defaultFitMode) ?? "none"
)
const searchQuery = ref("")
const searchOptions = ref<Required<DocxSearchOptions>>({
  caseSensitive: false,
  wholeWord: false,
  regex: false,
})
const searchState = shallowRef<DocxSearchState>({
  status: "idle",
  query: "",
  matches: [],
  activeIndex: -1,
})

const effectiveFile = computed(() => internalFile.value ?? props.file)
const resolvedModel = computed(() => props.model ?? parsedModel.value)
const renderableModel = computed(() => layoutLimitExceeded.value ? undefined : resolvedModel.value)
const displayFileName = computed(() => internalFileName.value || props.fileName)
const effectiveEmptyState = computed(() => props.emptyState ?? m.value.docx.viewer.emptyDetail)
const viewOnlyReason = computed(() =>
  renderableModel.value && isOpenDocumentModel(renderableModel.value)
    ? m.value.docx.viewer.viewOnlyReason
    : undefined
)
const effectiveShowTrackedChanges = computed(() => props.showTrackedChanges ?? internalShowTrackedChanges.value)
const effectiveShowComments = computed(() => props.showComments ?? internalShowComments.value)
const effectiveRevisionDisplay = computed(
  () => props.revisionDisplay ?? internalRevisionDisplay.value
)
const effectiveViewMode = computed<DocxViewMode>(() =>
  props.viewMode == null ? internalViewMode.value : normalizeDocxViewMode(props.viewMode)
)
const fitMode = computed<DocxFitMode | "none">(() =>
  props.fitMode === null || props.fitMode === undefined
    ? internalFitMode.value
    : normalizeDocxFitMode(props.fitMode) ?? "none"
)
const viewerTrackedChanges = computed(() => renderableModel.value ? collectTrackedChangesFromModel(renderableModel.value) : [])
const viewerComments = computed(() => renderableModel.value ? collectCommentsFromModel(renderableModel.value) : [])
const viewerState = computed(() => {
  if (isLoading.value || pendingLoadResult.value) return "loading"
  if (error.value) return "error"
  if (renderableModel.value) return "ready"
  return "idle"
})

const liveStatusBusy = computed(() => viewerState.value === "loading")

// The viewer used to reveal its state to sighted users only: loading, page and
// error transitions were never announced. A single stable live region now
// carries every state change for assistive technology.
const liveStatusMessage = computed(() => {
  if (viewerState.value === "loading") return m.value.docx.viewer.live.loading
  if (error.value) return formatOfficeMessage(m.value.docx.viewer.live.error, { message: error.value.message })
  if (!renderableModel.value) return m.value.docx.viewer.emptyTitle
  const total = totalPages.value
  if (total <= 0) return m.value.docx.viewer.live.ready
  const page = Math.min(Math.max(currentPage.value, 1), total)
  return formatOfficeMessage(m.value.docx.viewer.live.readyPages, { page, total })
})

const ownedRuntime = createDocxRuntime()
let loaderRuntime: DocxRuntime = props.runtime ?? ownedRuntime
let runtimeLoader: DocxRuntimeLoader = loaderRuntime.createLoader()

function resolveRuntimeLoader(): DocxRuntimeLoader {
  const nextRuntime = props.runtime ?? ownedRuntime
  if (nextRuntime !== loaderRuntime) {
    runtimeLoader.dispose()
    loaderRuntime = nextRuntime
    runtimeLoader = loaderRuntime.createLoader()
  }
  return runtimeLoader
}

watch(
  () => props.file,
  () => {
    internalFile.value = undefined
    internalFileName.value = ""
  },
)

watch(() => props.isDark, (value) => { darkTheme.value = value })
watch(() => props.defaultZoom, (value) => { zoomPercent.value = normalizeZoom(value) })
watch(() => props.defaultShowTrackedChanges, (value) => {
  if (props.showTrackedChanges == null) internalShowTrackedChanges.value = value
})
watch(() => props.defaultShowComments, (value) => {
  if (props.showComments == null) internalShowComments.value = value
})
watch(() => props.defaultRevisionDisplay, (value) => {
  if (props.revisionDisplay == null) internalRevisionDisplay.value = value
})
watch(() => props.defaultViewMode, (value) => {
  if (props.viewMode == null) internalViewMode.value = normalizeDocxViewMode(value)
})
watch(() => props.defaultFitMode, (value) => {
  if (props.fitMode == null) internalFitMode.value = normalizeDocxFitMode(value) ?? "none"
})
watch(effectiveViewMode, (nextMode) => {
  if (nextMode === "spread") {
    spreadAutoFit.value = true
  }
  void nextTick(keepCurrentPageVisible)
})

watch(
  [
    searchQuery,
    () => searchOptions.value.caseSensitive,
    () => searchOptions.value.wholeWord,
    () => searchOptions.value.regex,
    () => Boolean(renderableModel.value),
  ],
  async ([query], _previous, onCleanup) => {
    let current = true
    onCleanup(() => { current = false })
    await nextTick()
    if (!current) return
    const surface = documentSurfaceRef.value
    if (!surface || !renderableModel.value) {
      searchState.value = { status: "idle", query: "", matches: [], activeIndex: -1 }
      return
    }
    if (!query.trim()) {
      surface.clearSearch()
      return
    }
    // Model edits are refreshed by the surface itself (which keeps the active
    // result); this watcher only restarts the search when the query/options
    // change or the document first becomes available.
    void surface.search(query, searchOptions.value).catch(ignoreReplacedSearch)
  },
  { flush: "post" },
)

function setSearchOption(key: keyof DocxSearchOptions, value: boolean): void {
  searchOptions.value = { ...searchOptions.value, [key]: value }
}

function ignoreReplacedSearch(error: unknown): void {
  if (error instanceof Error && error.name === "AbortError") return
  // Non-abort failures are published by the surface through searchStateChange.
}

function onSearchStateChange(next: DocxSearchState): void {
  searchState.value = next
  emit("searchStateChange", next)
}

function selectSearchResult(direction: -1 | 1): void {
  if (!searchState.value.matches.length) return
  const task = direction > 0
    ? documentSurfaceRef.value?.searchNext()
    : documentSurfaceRef.value?.searchPrevious()
  void task?.catch(ignoreReplacedSearch)
}

function onViewerKeydown(event: KeyboardEvent): void {
  viewerKeys.onKeydown(event)
}

/**
 * DOCX keyboard map (shared with PDF and PPTX through `useViewerKeys`):
 * PageDown/PageUp move one page, Home/End jump to the first/last page,
 * Ctrl/Cmd +/−/0 zoom, Ctrl/Cmd+F focuses search and Escape closes it.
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
      return goToPage(currentPage.value + 1)
    case "page-previous":
      return goToPage(currentPage.value - 1)
    case "page-first":
      return goToPage(1)
    case "page-last":
      return goToPage(totalPages.value)
    case "zoom-in":
      return stepZoom(1)
    case "zoom-out":
      return stepZoom(-1)
    case "zoom-reset":
      if (fitMode.value === "none" && zoomPercent.value === 100 && !spreadAutoFit.value) return false
      if (fitMode.value !== "none") setFitMode("none")
      spreadAutoFit.value = false
      zoomPercent.value = 100
      return true
    case "search":
      if (!props.showToolbar) return false
      toolbarRef.value?.focusSearch()
      return true
    case "escape":
      if (!searchQuery.value && searchState.value.status === "idle") return false
      closeSearch()
      return true
    default:
      return false
  }
}

function goToPage(page: number): boolean {
  if (totalPages.value < 1) return false
  const target = Math.min(totalPages.value, Math.max(1, page))
  if (target === currentPage.value) return false
  selectPage(target)
  return true
}

function stepZoom(direction: 1 | -1): boolean {
  const next = direction > 0
    ? DOCX_ZOOM_OPTIONS.find((option) => option > zoomPercent.value)
    : [...DOCX_ZOOM_OPTIONS].reverse().find((option) => option < zoomPercent.value)
  if (next === undefined) return false
  // Zooming by keyboard leaves fit mode, exactly like the toolbar control.
  if (fitMode.value !== "none") setFitMode("none")
  spreadAutoFit.value = false
  zoomPercent.value = next
  return true
}

function closeSearch(): void {
  searchQuery.value = ""
  documentSurfaceRef.value?.clearSearch()
  void nextTick(() => viewerRef.value?.focus())
}

watch(
  () => [effectiveFile.value, props.runtime, props.model] as const,
  async ([newFile], _oldValue, onCleanup) => {
    let active = true
    onCleanup(() => { active = false })
    const loader = resolveRuntimeLoader()
    pendingLoadResult.value = undefined
    layoutLimitExceeded.value = false
    dropError.value = ""
    revokeTrackedObjectUrls()
    currentPage.value = 1
    totalPages.value = 0

    if (!newFile) {
      loader.cancel()
      parsedModel.value = undefined
      error.value = undefined
      isLoading.value = false
      return
    }
    if (props.model) {
      loader.cancel()
      parsedModel.value = undefined
      error.value = undefined
      isLoading.value = false
      return
    }

    isLoading.value = true
    error.value = undefined
    emit("load-start")
    try {
      const result = await loader.load(newFile, { transferBuffer: false })
      if (!active) return
      primeCommentAnchors(result.model)
      pendingLoadResult.value = result
      parsedModel.value = result.model
    } catch (cause) {
      if (!active) return
      const normalized = cause instanceof Error ? cause : new Error(m.value.docx.viewer.parseError)
      parsedModel.value = undefined
      error.value = normalized
      pendingLoadResult.value = undefined
      emit("load-error", normalized)
    } finally {
      if (active) isLoading.value = false
    }
  },
  { immediate: true },
)

function onPageCountChange(count: number): void {
  const allowed = loaderRuntime.limits?.maxDocxPages
  if (allowed !== undefined && count > allowed) {
    const normalized = new DocxImportError(
      "LIMIT_EXCEEDED",
      formatOfficeMessage(m.value.docx.viewer.pageLimitExceeded, { count, allowed }),
      { phase: "layout", limit: "maxDocxPages", actual: count, allowed },
    )
    pendingLoadResult.value = undefined
    layoutLimitExceeded.value = true
    parsedModel.value = undefined
    error.value = normalized
    emit("load-error", normalized)
    return
  }

  totalPages.value = Math.max(0, count)
  if (pendingLoadResult.value) {
    const result = pendingLoadResult.value
    pendingLoadResult.value = undefined
    emit("load-success", result)
  }
}

function onVisiblePageRange(range: { startPageIndex: number; endPageIndex: number }): void {
  if (range.endPageIndex < range.startPageIndex) return
  if (effectiveViewMode.value === "spread") {
    // A spread always renders a page pair; keep the page the reader selected
    // as long as it is part of the visible pair.
    const pageIndex = currentPage.value - 1
    if (pageIndex >= range.startPageIndex && pageIndex <= range.endPageIndex) return
    currentPage.value = range.startPageIndex + 1
    return
  }
  currentPage.value = Math.floor((range.startPageIndex + range.endPageIndex) / 2) + 1
}

function keepCurrentPageVisible(): void {
  if (totalPages.value < 1) return
  const pageIndex = Math.min(Math.max(0, currentPage.value - 1), totalPages.value - 1)
  documentSurfaceRef.value?.scrollToPage(pageIndex)
}

function setViewMode(mode: DocxViewMode): void {
  const next = normalizeDocxViewMode(mode)
  if (next === effectiveViewMode.value) return
  if (props.viewMode == null) internalViewMode.value = next
  emit("update:viewMode", next)
  // The row layout changes; stay on the page the reader was looking at.
  void nextTick(keepCurrentPageVisible)
}

function setFitMode(mode: DocxFitMode | "none"): void {
  userOverrodeFitMode.value = true
  const next = mode === "width" || mode === "page" ? mode : "none"
  if (next === fitMode.value) return
  if (props.fitMode == null) internalFitMode.value = next
  emit("update:fitMode", next)
}

/** Toolbar zoom is the new truth: leaving fit mode applies the chosen factor. */
function applyToolbarZoom(value: number): void {
  userOverrodeFitMode.value = true
  if (fitMode.value !== "none") setFitMode("none")
  spreadAutoFit.value = false
  zoomPercent.value = Math.min(200, Math.max(50, Math.round(value)))
}

function onSurfaceZoom(zoom: number): void {
  userOverrodeFitMode.value = true
  if (fitMode.value !== "none") setFitMode("none")
  spreadAutoFit.value = false
  zoomPercent.value = Math.min(200, Math.max(50, Math.round(zoom * 100)))
}

function selectPage(page: number): void {
  selectPageIndex(page - 1)
}

function selectPageIndex(pageIndex: number): void {
  documentSurfaceRef.value?.scrollToPage(pageIndex)
  currentPage.value = pageIndex + 1
}

async function loadDroppedOrSelectedFile(file: File): Promise<void> {
  if (!isSupportedDocxFileName(file.name)) {
    internalFile.value = undefined
    const unsupported = new Error(m.value.docx.viewer.unsupportedFile)
    error.value = unsupported
    emit("load-error", unsupported)
    return
  }
  dropError.value = ""
  emit("file-selected", file)

  const allowed = loaderRuntime.limits?.maxInputBytes
  if (allowed !== undefined && Number.isFinite(file.size) && file.size > allowed) {
    const limitError = new DocxImportError(
      "LIMIT_EXCEEDED",
      formatOfficeMessage(m.value.docx.viewer.fileTooLarge, { actual: file.size, allowed }),
      { phase: "input", limit: "maxInputBytes", actual: file.size, allowed },
    )
    error.value = limitError
    emit("load-error", limitError)
    return
  }

  let buffer: ArrayBuffer
  try {
    buffer = await file.arrayBuffer()
  } catch (cause) {
    const message = cause instanceof Error ? cause.message : String(cause)
    const readError = new Error(`Failed to read ${file.name}: ${message}`, { cause })
    error.value = readError
    emit("load-error", readError)
    return
  }

  internalFileName.value = file.name
  internalFile.value = buffer
}

async function onUploadChange(event: Event): Promise<void> {
  const input = event.target as HTMLInputElement
  const file = input.files?.[0]
  input.value = ""
  if (!file) return
  await loadDroppedOrSelectedFile(file)
}

function downloadFile(): void {
  if (viewOnlyReason.value) return
  const bytes = effectiveFile.value
  if (!bytes) return
  const extension = /\.([^.]+)$/.exec(displayFileName.value)?.[1]?.toLowerCase()
  const mimeType = extension === "docm"
    ? "application/vnd.ms-word.document.macroEnabled.12"
    : extension === "dotx"
      ? "application/vnd.openxmlformats-officedocument.wordprocessingml.template"
      : extension === "dotm"
        ? "application/vnd.ms-word.template.macroEnabled.12"
        : "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  const url = URL.createObjectURL(new Blob([bytes], {
    type: mimeType,
  }))
  activeObjectUrls.add(url)
  const anchor = document.createElement("a")
  anchor.href = url
  anchor.download = displayFileName.value || "document.docx"
  anchor.click()
  queueMicrotask(() => {
    if (!activeObjectUrls.delete(url)) return
    URL.revokeObjectURL(url)
  })
}

function toggleTheme(): void {
  darkTheme.value = !darkTheme.value
  emit("update:isDark", darkTheme.value)
}

function toggleTrackedChanges(): void {
  const visible = !effectiveShowTrackedChanges.value
  if (props.showTrackedChanges == null) internalShowTrackedChanges.value = visible
  emit("update:showTrackedChanges", visible)
}

function toggleComments(): void {
  const visible = !effectiveShowComments.value
  if (props.showComments == null) internalShowComments.value = visible
  emit("update:showComments", visible)
}

function setRevisionDisplay(display: DocxRevisionDisplay): void {
  if (props.revisionDisplay == null) internalRevisionDisplay.value = display
  emit("update:revisionDisplay", display)
}

function normalizeZoom(value: number): number {
  return DOCX_ZOOM_OPTIONS.reduce((closest, option) =>
    Math.abs(option - value) < Math.abs(closest - value) ? option : closest,
  100)
}

const isNarrowContainer = ref(false)
const userOverrodeFitMode = ref(false)
let narrowObserver: ResizeObserver | undefined

function updateNarrowContainer(width: number): void {
  if (!Number.isFinite(width) || width <= 0) return
  viewerContainerWidth.value = width
  const narrow = width <= 640
  const enteredNarrow = narrow && !isNarrowContainer.value
  isNarrowContainer.value = narrow
  if (enteredNarrow && !userOverrodeFitMode.value && props.fitMode == null) {
    internalFitMode.value = "width"
  }
}

onMounted(() => {
  const el = viewerRef.value
  if (!el) return
  if (typeof el.clientWidth === "number" && el.clientWidth > 0) {
    updateNarrowContainer(el.clientWidth)
  }
  if (typeof globalThis.ResizeObserver === "function") {
    narrowObserver = new globalThis.ResizeObserver((entries) => {
      const entry = entries[0]
      if (entry) updateNarrowContainer(entry.contentRect.width)
    })
    narrowObserver.observe(el)
  }
})

onBeforeUnmount(() => {
  narrowObserver?.disconnect()
  narrowObserver = undefined
  revokeTrackedObjectUrls()
  runtimeLoader.dispose()
  ownedRuntime.dispose()
})

function errorCode(value: Error): string | undefined {
  const code = (value as Error & { code?: unknown }).code
  return typeof code === "string" ? code : undefined
}

function errorDetail(value: Error, key: "phase" | "limit"): string | undefined {
  const detail = (value as Error & Record<typeof key, unknown>)[key]
  return typeof detail === "string" ? detail : undefined
}

function errorNumber(value: Error, key: "actual" | "allowed"): number | undefined {
  const detail = (value as Error & Record<typeof key, unknown>)[key]
  return typeof detail === "number" ? detail : undefined
}

defineExpose({
  /** Reveals an internal `#bookmark` target in this document. */
  revealBookmark(name: string): Promise<DocxBookmarkRevealResult> {
    return documentSurfaceRef.value?.revealBookmark(name) ??
      Promise.resolve({ status: "missing", name: name.replace(/^#/, "") })
  },
})
</script>

<style scoped>
/* Route-level inset: the reference viewer toolbar is 90 px tall at the 390 px
   route (two 28 px rows plus the wrap gap). Scoped to the composed viewer so
   the standalone toolbar surface keeps its own intrinsic height. */
@media (max-width: 480px) {
  .docx-viewer .docx-viewer-toolbar {
    padding-block: 10px;
  }
}

.docx-viewer {
  --docx-border: var(--office-chrome-rule, var(--office-border));
  --docx-foreground: var(--office-foreground);
  --docx-toolbar-bg: var(--office-chrome-bg, var(--office-background));
  container: docx-shell / inline-size;
  background: var(--office-canvas, var(--office-muted));
  border: var(--office-hairline) solid var(--office-chrome-rule, var(--office-border));
  border-radius: var(--office-radius-lg);
  color: var(--office-foreground);
  display: flex;
  flex-direction: column;
  height: 100%;
  min-width: 0;
  overflow: hidden;
  width: 100%;
}
.docx-viewer--dark {
  --docx-border: var(--office-chrome-rule, var(--office-border));
  --docx-foreground: var(--office-foreground);
  --docx-toolbar-bg: var(--office-chrome-bg, var(--office-background));
  background: var(--office-canvas, var(--office-background));
}
/* The viewer root is the keyboard focus target; make that focus visible. */
.docx-viewer:focus-visible {
  outline: 2px solid #2563eb;
  outline-offset: -2px;
}
.docx-viewer--dark:focus-visible { outline-color: #60a5fa; }
.docx-viewer__file-input { display: none; }
.docx-viewer__view-only {
  background: #fff7ed;
  border-bottom: 1px solid #fed7aa;
  color: #9a3412;
  flex-shrink: 0;
  font-size: 12px;
  line-height: 1.5;
  padding: 8px 14px;
}
.docx-viewer--dark .docx-viewer__view-only {
  background: #431407;
  border-bottom-color: #7c2d12;
  color: #fdba74;
}
.docx-viewer__drop-error {
  background: #fef2f2;
  border-bottom: 1px solid #fecaca;
  color: #b91c1c;
  flex-shrink: 0;
  font-size: var(--office-text-xs);
  line-height: 1.5;
  padding: 8px 14px;
}
.docx-viewer--dark .docx-viewer__drop-error {
  background: #450a0a;
  border-bottom-color: color-mix(in oklch, var(--office-destructive) 55%, var(--office-background));
  color: var(--office-destructive-foreground);
}
.docx-viewer__drop-overlay {
  align-items: center;
  background: rgba(37, 99, 235, 0.08);
  display: flex;
  inset: 0;
  justify-content: center;
  pointer-events: none;
  position: absolute;
  z-index: 30;
}
.docx-viewer__drop-badge {
  background: var(--office-popover);
  border: 1px solid color-mix(in oklch, var(--office-info) 35%, var(--office-background));
  border-radius: var(--office-radius-md);
  box-shadow: var(--office-shadow-md);
  color: var(--office-info-foreground);
  font-size: var(--office-text-sm);
  font-weight: 600;
  padding: 10px 18px;
}
.docx-viewer--dark .docx-viewer__drop-badge {
  background: var(--office-popover);
  border-color: var(--office-info);
  color: var(--office-info-foreground);
}
.docx-viewer__body { display: flex; flex: 1; min-height: 0; min-width: 0; position: relative; }
.docx-viewer__content { display: flex; flex-direction: column; flex: 1; min-height: 0; min-width: 0; position: relative; }
.docx-viewer-outline {
  display: flex;
  flex-direction: column;
  gap: 2px;
}
.docx-viewer-outline__item {
  display: flex;
  align-items: center;
  flex: 0 0 auto;
  flex-shrink: 0;
  block-size: auto;
  inline-size: 100%;
  min-block-size: 30px;
  padding: 5px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-xs);
  line-height: 1.45;
  overflow: visible;
  text-align: start;
}
.docx-viewer-outline__item:hover {
  background: var(--office-chrome-card-hover);
}
.docx-viewer-outline__text {
  display: block;
  line-height: 1.45;
  padding-block: 1px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-viewer-outline__empty {
  margin: 4px 6px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  line-height: var(--office-leading-xs);
}
.docx-viewer-state {
  align-items: center;
  color: var(--office-muted-foreground);
  display: flex;
  flex: 1;
  justify-content: center;
  min-height: 260px;
  padding: var(--office-ui-space-8, 32px);
}
.docx-viewer-state--error { color: var(--office-destructive-foreground); }
.docx-viewer-error-code { display: block; font-family: var(--office-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace); font-weight: 600; margin-bottom: var(--office-ui-space-1, 4px); }

@media print {
  .docx-viewer {
    background: white !important;
    color: black !important;
    border: 0 !important;
    border-radius: 0 !important;
    height: auto !important;
    min-height: 0 !important;
    overflow: visible !important;
  }
  .docx-viewer__file-input,
  .docx-viewer__view-only,
  .docx-viewer-toolbar,
  .docx-viewer-statusbar,
  .docx-thumbnail-panel { display: none !important; }
  .docx-viewer__body,
  .docx-viewer__content { display: block !important; overflow: visible !important; }
  .docx-viewer-state { min-height: 0 !important; padding: 0 !important; }
}
</style>

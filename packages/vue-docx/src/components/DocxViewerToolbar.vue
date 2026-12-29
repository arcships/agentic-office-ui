<script setup lang="ts">
/**
 * DOCX viewer reading header built on Design System v2 `OfficeRibbon variant="viewer"`.
 * Preserves all 22 data-testids, all 18 emits, focused page draft input,
 * gesture zoom options, inline/popover search, and actions menu.
 */
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import {
  OfficeIcon,
  OfficeIconButton,
  OfficeRibbon,
  OfficeSearchPopover,
} from "@arcships/vue-ui"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useDocxMessages } from "../i18n"

const props = withDefaults(
  defineProps<{
    canDownload: boolean
    disabled: boolean
    fileName: string
    isDark: boolean
    sidebarOpen: boolean
    showTrackedChanges: boolean
    revisionDisplay: import("@arcships/docx-core").DocxRevisionDisplay
    showComments: boolean
    trackedChangeCount: number
    commentCount: number
    currentPage: number
    totalPages: number
    zoom: number
    /** Current page layout mode; the toolbar renders it as a segmented control. */
    viewMode?: import("../composables/docx-view-mode").DocxViewMode
    /** Current fit mode; `none` means the zoom factor is authoritative. */
    fitMode?: import("../composables/docx-view-mode").DocxFitMode | "none"
    searchQuery: string
    searchResultCount: number
    searchResultIndex: number
    searchCaseSensitive?: boolean
    searchWholeWord?: boolean
    searchRegex?: boolean
    showUpload?: boolean
    showDownload?: boolean
    /**
     * Opt-in: show the document file name next to the thumbnails toggle.
     */
    showFileName?: boolean
    /**
     * Opt-in: keep the find field inline in the row. Off by default; the
     * actions menu and Ctrl/Cmd+F open the same find popover either way.
     */
    showSearch?: boolean
    /** Opt-in: expose the view-mode and fit controls in the actions menu. */
    showViewControls?: boolean
    /** Opt-in: expose the review-display control in the actions menu. */
    showReviewControls?: boolean
  }>(),
  {
    showUpload: true,
    showDownload: true,
    searchCaseSensitive: false,
    searchWholeWord: false,
    searchRegex: false,
    viewMode: "continuous",
    fitMode: "none",
    showFileName: false,
    showSearch: false,
    showViewControls: false,
    showReviewControls: false,
  },
)

const emit = defineEmits<{
  download: []
  upload: []
  toggleSidebar: []
  toggleTheme: []
  toggleTrackedChanges: []
  toggleComments: []
  "update:revisionDisplay": [display: import("@arcships/docx-core").DocxRevisionDisplay]
  selectPage: [page: number]
  "update:zoom": [zoom: number]
  "update:viewMode": [mode: import("../composables/docx-view-mode").DocxViewMode]
  "update:fitMode": [mode: import("../composables/docx-view-mode").DocxFitMode | "none"]
  "update:searchQuery": [query: string]
  "update:searchCaseSensitive": [value: boolean]
  "update:searchWholeWord": [value: boolean]
  "update:searchRegex": [value: boolean]
  searchNext: []
  searchPrevious: []
  searchClose: []
}>()

const zoomOptions = [50, 75, 100, 125, 150, 175, 200]
const viewModes = ["continuous", "single", "spread"] as const
const revisionDisplays = ["inline", "balloons", "none"] as const

const m = useDocxMessages()
const APP_BADGE = "DOCX"

const displayPage = computed(() => {
  const total = Math.max(0, Math.trunc(props.totalPages) || 0)
  if (total < 1) return 1
  return Math.min(Math.max(Math.trunc(props.currentPage) || 1, 1), total)
})
const displayTotal = computed(() =>
  props.totalPages > 0 ? String(props.totalPages) : "-",
)
const zoomPercent = computed(() => Math.round(props.zoom))
const zoomDisplayLabel = computed(() =>
  props.fitMode === "width" ? m.value.docx.toolbar.fitWidth : `${zoomPercent.value}%`,
)
const zoomSelectOptions = computed(() => {
  const current = Math.round(props.zoom * 100) / 100
  if (zoomOptions.includes(current)) return zoomOptions
  return [...zoomOptions, current].sort((left, right) => left - right)
})
const canZoomOut = computed(
  () => !props.disabled && props.zoom > zoomOptions[0]!,
)
const canZoomIn = computed(
  () => !props.disabled && props.zoom < zoomOptions[zoomOptions.length - 1]!,
)
const viewModeLabels = computed<Record<string, string>>(() => ({
  continuous: m.value.docx.toolbar.viewModeContinuous,
  single: m.value.docx.toolbar.viewModeSingle,
  spread: m.value.docx.toolbar.viewModeSpread,
}))
const revisionDisplayLabels = computed<Record<string, string>>(() => ({
  inline: m.value.docx.toolbar.revisionDisplayInline,
  balloons: m.value.docx.toolbar.revisionDisplayBalloons,
  none: m.value.docx.toolbar.revisionDisplayNone,
}))
const trackedChangesLabel = computed(() =>
  formatOfficeMessage(
    props.showTrackedChanges
      ? m.value.docx.toolbar.trackedChangesHide
      : m.value.docx.toolbar.trackedChangesShow,
    { count: props.trackedChangeCount },
  ),
)
const commentsLabel = computed(() =>
  formatOfficeMessage(
    props.showComments
      ? m.value.docx.toolbar.commentsHide
      : m.value.docx.toolbar.commentsShow,
    { count: props.commentCount },
  ),
)
const themeToggleLabel = computed(() =>
  props.isDark ? m.value.docx.toolbar.lightThemeAction : m.value.docx.toolbar.darkThemeAction,
)

// ── Page number: draft while focused, commit on Enter/blur ─────────
const pageDraft = ref(String(displayPage.value))
const pageFocused = ref(false)
watch(displayPage, (page) => {
  if (!pageFocused.value) pageDraft.value = String(page)
})

function commitPageDraft(): void {
  const parsed = Number.parseInt(String(pageDraft.value).trim(), 10)
  if (!Number.isInteger(parsed) || props.totalPages < 1) {
    pageDraft.value = String(displayPage.value)
    return
  }
  const next = Math.min(Math.max(parsed, 1), props.totalPages)
  pageDraft.value = String(next)
  if (next !== displayPage.value) emit("selectPage", next)
}

function onPageFocus(event?: FocusEvent): void {
  pageFocused.value = true
  ;(event?.target as HTMLInputElement | null)?.select?.()
}

function onPageBlur(): void {
  pageFocused.value = false
  commitPageDraft()
}

function onPageKeydown(event: KeyboardEvent): void {
  if (event.key === "Enter") {
    event.preventDefault()
    commitPageDraft()
  } else if (event.key === "Escape") {
    event.preventDefault()
    pageFocused.value = false
    pageDraft.value = String(displayPage.value)
  }
}

// ── Zoom ───────────────────────────────────────────────────────────
function stepZoom(direction: -1 | 1): void {
  if (props.disabled) return
  const next = direction < 0
    ? [...zoomOptions].reverse().find((option) => option < props.zoom)
    : zoomOptions.find((option) => option > props.zoom)
  if (next !== undefined) emit("update:zoom", next)
}

function onZoomSelect(event: Event): void {
  const next = Number((event.target as HTMLSelectElement | null)?.value)
  if (Number.isFinite(next)) emit("update:zoom", next)
}

// ── Find ───────────────────────────────────────────────────────────
const searchOpen = ref(false)
const searchPopoverRef = ref<InstanceType<typeof OfficeSearchPopover>>()
const searchStatusText = computed(() =>
  props.searchResultCount
    ? `${props.searchResultIndex + 1}/${props.searchResultCount}`
    : props.searchQuery
      ? "0/0"
      : "",
)

function openSearch(): void {
  if (props.disabled) return
  actionsOpen.value = false
  if (!props.showSearch) searchOpen.value = true
  void nextTick(() => searchPopoverRef.value?.focus())
}

function closeSearch(): void {
  if (!searchOpen.value) return
  searchOpen.value = false
  emit("searchClose")
}

// ── Actions menu ───────────────────────────────────────────────────
const actionsOpen = ref(false)
const actionsRoot = ref<HTMLElement | null>(null)

function toggleActions(): void {
  if (actionsOpen.value) {
    actionsOpen.value = false
    return
  }
  searchOpen.value = false
  actionsOpen.value = true
}

function closeActions(): void {
  actionsOpen.value = false
}

function runAction(action: "download" | "upload" | "theme" | "comments" | "trackedChanges"): void {
  if (action === "download") emit("download")
  else if (action === "upload") emit("upload")
  else if (action === "theme") emit("toggleTheme")
  else if (action === "comments") emit("toggleComments")
  else emit("toggleTrackedChanges")
  closeActions()
}

function selectViewMode(mode: import("../composables/docx-view-mode").DocxViewMode): void {
  if (props.disabled) return
  emit("update:viewMode", mode)
  closeActions()
}

function selectFitMode(
  mode: import("../composables/docx-view-mode").DocxFitMode | "none",
): void {
  if (props.disabled) return
  emit("update:fitMode", mode)
  closeActions()
}

function selectRevisionDisplay(
  display: import("@arcships/docx-core").DocxRevisionDisplay,
): void {
  if (props.disabled) return
  emit("update:revisionDisplay", display)
  closeActions()
}

function findInDocument(): void {
  openSearch()
}

function onDocumentPointerDown(event: PointerEvent): void {
  const target = event.target as Node | null
  if (actionsOpen.value && actionsRoot.value && target && !actionsRoot.value.contains(target)) {
    closeActions()
  }
}

watch(actionsOpen, (open) => {
  if (typeof document === "undefined") return
  const method = open ? "addEventListener" : "removeEventListener"
  if (typeof document[method] !== "function") return
  document[method]("pointerdown", onDocumentPointerDown as EventListener)
})

onBeforeUnmount(() => {
  if (typeof document !== "undefined" && typeof document.removeEventListener === "function") {
    document.removeEventListener("pointerdown", onDocumentPointerDown as EventListener)
  }
})

async function focusSearch(): Promise<void> {
  openSearch()
  await nextTick()
  searchPopoverRef.value?.focus()
}

defineExpose({
  focusSearch,
  closeSearch,
  closeActions,
})
</script>

<template>
  <div
    class="docx-viewer-toolbar"
    role="toolbar"
    :aria-label="m.common.chrome.readingHeader"
    data-testid="docx-viewer-toolbar"
    :data-office-theme="isDark ? 'dark' : 'light'"
    data-office-app="docx"
    data-office-density="comfortable"
    @keydown.esc.stop="closeActions(); closeSearch()"
  >
    <OfficeRibbon
      variant="viewer"
      :nav-open="sidebarOpen"
      :show-nav-toggle="false"
      :show-inspector-toggle="false"
      app-badge="DOCX"
      :file-name="showFileName ? fileName : ''"
    >
      <template #quick-access>
        <div class="docx-viewer-toolbar__leading">
          <OfficeIconButton
            variant="ghost"
            size="icon-sm"
            class="docx-viewer-toolbar__icon-button"
            data-testid="docx-sidebar-toggle"
            :aria-pressed="sidebarOpen"
            :label="m.docx.toolbar.toggleThumbnails"
            :disabled="disabled"
            @click="emit('toggleSidebar')"
          >
            <OfficeIcon :name="sidebarOpen ? 'panel-left-close' : 'panel-left-open'" :size="15" />
          </OfficeIconButton>
          <span class="office-ribbon__app-badge">{{ APP_BADGE }}</span>
          <span v-if="showFileName" class="docx-viewer-toolbar__file" :title="fileName">{{ fileName }}</span>
        </div>
      </template>

      <template #viewer-center>
        <div class="docx-viewer-toolbar__center">
          <div class="docx-viewer-toolbar__page">
            <span>{{ m.common.page.label }}</span>
            <span
              class="docx-viewer-toolbar__page-control"
              :data-disabled="disabled || totalPages < 1 ? 'true' : undefined"
            >
              <span class="docx-viewer-toolbar__page-display" aria-hidden="true">{{ displayPage }}</span>
              <input
                class="docx-viewer-toolbar__page-input"
                type="text"
                inputmode="numeric"
                pattern="[0-9]*"
                autocomplete="off"
                v-model="pageDraft"
                :disabled="disabled || totalPages < 1"
                :aria-label="m.common.page.label"
                data-testid="docx-page-current"
                @input="pageFocused = true"
                @focus="onPageFocus"
                @change="commitPageDraft"
                @blur="onPageBlur"
                @keydown="onPageKeydown"
              />
            </span>
            <span class="docx-viewer-toolbar__page-total" data-testid="docx-page-total">{{ m.common.page.of }} {{ displayTotal }}</span>
          </div>

          <span v-if="showSearch" class="docx-viewer-toolbar__search">
            <OfficeSearchPopover
              ref="searchPopoverRef"
              inline
              :model-value="searchQuery"
              :result-count="searchResultCount"
              :active-index="searchResultIndex"
              :status-text="searchStatusText"
              :case-sensitive="searchCaseSensitive"
              :whole-word="searchWholeWord"
              :regex="searchRegex"
              :show-options="true"
              :disabled="disabled"
              :placeholder="m.docx.toolbar.searchPlaceholder"
              input-type="search"
              test-id-prefix="docx-search"
              @update:model-value="emit('update:searchQuery', $event)"
              @update:case-sensitive="emit('update:searchCaseSensitive', $event)"
              @update:whole-word="emit('update:searchWholeWord', $event)"
              @update:regex="emit('update:searchRegex', $event)"
              @previous="emit('searchPrevious')"
              @next="emit('searchNext')"
              @close="closeSearch"
            />
          </span>
        </div>
      </template>

      <template #meta>
        <div class="docx-viewer-toolbar__trailing">
          <div class="docx-viewer-toolbar__group">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              class="docx-viewer-toolbar__icon-button"
              data-testid="docx-zoom-out"
              :label="m.common.zoom.out"
              :disabled="!canZoomOut"
              @click="stepZoom(-1)"
            >
              <OfficeIcon name="circle-minus" :size="15" />
            </OfficeIconButton>
            <span class="docx-viewer-toolbar__zoom" :data-disabled="disabled ? 'true' : undefined">
              <button
                type="button"
                class="docx-viewer-toolbar__zoom-trigger"
                :disabled="disabled"
                tabindex="-1"
                aria-hidden="true"
              >
                <span class="docx-viewer-toolbar__zoom-value">{{ zoomDisplayLabel }}</span>
                <OfficeIcon name="chevron-down" :size="12" class="docx-viewer-toolbar__zoom-icon" />
              </button>
              <select
                class="docx-viewer-toolbar__zoom-native"
                :value="zoom"
                :disabled="disabled"
                :aria-label="m.common.zoom.level"
                data-testid="docx-zoom-select"
                @change="onZoomSelect"
              >
                <option v-for="value in zoomSelectOptions" :key="value" :value="value">
                  {{ value }}%
                </option>
              </select>
            </span>
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              class="docx-viewer-toolbar__icon-button"
              data-testid="docx-zoom-in"
              :label="m.common.zoom.in"
              :disabled="!canZoomIn"
              @click="stepZoom(1)"
            >
              <OfficeIcon name="circle-plus" :size="15" />
            </OfficeIconButton>
          </div>

          <div class="docx-viewer-toolbar__separator" role="separator" aria-orientation="vertical" />

          <span ref="actionsRoot" class="docx-viewer-toolbar__actions-wrap">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              class="docx-viewer-toolbar__icon-button"
              data-testid="docx-toolbar-actions"
              :label="m.docx.toolbar.openActions"
              :active="actionsOpen"
              aria-haspopup="menu"
              :aria-expanded="actionsOpen"
              @click="toggleActions"
            >
              <OfficeIcon name="more-horizontal" :size="15" />
            </OfficeIconButton>

            <div
              v-if="actionsOpen"
              class="docx-viewer-toolbar__popover docx-viewer-toolbar__menu"
              role="menu"
              :aria-label="m.docx.toolbar.openActions"
              data-testid="docx-actions-menu"
              @keydown.esc.stop.prevent="closeActions"
            >
              <button
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitem"
                data-testid="docx-find"
                :disabled="disabled"
                @click="findInDocument"
              >
                <OfficeIcon name="search" :size="14" />
                <span>{{ m.docx.toolbar.searchPlaceholder }}</span>
              </button>
              <div class="docx-viewer-toolbar__menu-separator" role="separator" />
              <button
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitemcheckbox"
                data-testid="docx-show-comments"
                :aria-checked="showComments"
                :disabled="disabled"
                @click="runAction('comments')"
              >
                <OfficeIcon name="message-square" :size="14" class="docx-viewer-toolbar__menu-icon" />
                <span>{{ commentsLabel }}</span>
                <OfficeIcon v-if="showComments" name="check" :size="13" class="docx-viewer-toolbar__menu-check" />
              </button>
              <button
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitemcheckbox"
                data-testid="docx-show-tracked-changes"
                :aria-checked="showTrackedChanges"
                :disabled="disabled"
                @click="runAction('trackedChanges')"
              >
                <OfficeIcon name="file-diff" :size="14" class="docx-viewer-toolbar__menu-icon" />
                <span>{{ trackedChangesLabel }}</span>
                <OfficeIcon v-if="showTrackedChanges" name="check" :size="13" class="docx-viewer-toolbar__menu-check" />
              </button>

              <template v-if="showReviewControls">
                <div class="docx-viewer-toolbar__menu-separator" role="separator" />
                <div
                  class="docx-viewer-toolbar__menu-group"
                  role="group"
                  :aria-label="m.docx.toolbar.revisionDisplay"
                  data-testid="docx-revision-display"
                >
                  <button
                    v-for="display in revisionDisplays"
                    :key="display"
                    type="button"
                    class="docx-viewer-toolbar__menu-item"
                    role="menuitemradio"
                    :aria-checked="display === revisionDisplay"
                    :data-display-active="display === revisionDisplay ? 'true' : undefined"
                    :data-testid="`docx-revision-display-${display}`"
                    :disabled="disabled"
                    @click="selectRevisionDisplay(display)"
                  >
                    <span>{{ revisionDisplayLabels[display] }}</span>
                  </button>
                </div>
              </template>

              <template v-if="showViewControls">
                <div class="docx-viewer-toolbar__menu-separator" role="separator" />
                <div
                  class="docx-viewer-toolbar__menu-group"
                  role="group"
                  :aria-label="m.docx.toolbar.viewMode"
                  data-testid="docx-view-mode"
                >
                  <button
                    v-for="mode in viewModes"
                    :key="mode"
                    type="button"
                    class="docx-viewer-toolbar__menu-item"
                    role="menuitemradio"
                    :aria-checked="mode === viewMode"
                    :data-view-mode-active="mode === viewMode ? 'true' : undefined"
                    :data-testid="`docx-view-mode-${mode}`"
                    :disabled="disabled"
                    @click="selectViewMode(mode)"
                  >
                    <span>{{ viewModeLabels[mode] }}</span>
                  </button>
                </div>
                <button
                  type="button"
                  class="docx-viewer-toolbar__menu-item"
                  role="menuitemradio"
                  data-testid="docx-fit-width"
                  :aria-checked="fitMode === 'width'"
                  :disabled="disabled"
                  @click="selectFitMode(fitMode === 'width' ? 'none' : 'width')"
                >
                  <OfficeIcon name="move-horizontal" :size="14" class="docx-viewer-toolbar__menu-icon" />
                  <span>{{ m.docx.toolbar.fitWidth }}</span>
                </button>
                <button
                  type="button"
                  class="docx-viewer-toolbar__menu-item"
                  role="menuitemradio"
                  data-testid="docx-fit-page"
                  :aria-checked="fitMode === 'page'"
                  :disabled="disabled"
                  @click="selectFitMode(fitMode === 'page' ? 'none' : 'page')"
                >
                  <OfficeIcon name="move-vertical" :size="14" class="docx-viewer-toolbar__menu-icon" />
                  <span>{{ m.docx.toolbar.fitPage }}</span>
                </button>
              </template>

              <div class="docx-viewer-toolbar__menu-separator" role="separator" />
              <button
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitemcheckbox"
                data-testid="docx-theme-toggle"
                :aria-checked="isDark"
                :disabled="disabled"
                @click="runAction('theme')"
              >
                <OfficeIcon
                  :name="isDark ? 'sun' : 'moon'"
                  :size="14"
                  class="docx-viewer-toolbar__menu-icon"
                />
                <span>{{ themeToggleLabel }}</span>
                <OfficeIcon v-if="isDark" name="check" :size="13" class="docx-viewer-toolbar__menu-check" />
              </button>
              <button
                v-if="showUpload"
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitem"
                data-testid="docx-upload"
                @click="runAction('upload')"
              >
                <OfficeIcon name="upload" :size="14" />
                <span>{{ m.docx.toolbar.upload }}</span>
              </button>
              <button
                v-if="showDownload"
                type="button"
                class="docx-viewer-toolbar__menu-item"
                role="menuitem"
                data-testid="docx-download"
                :disabled="disabled || !canDownload"
                @click="runAction('download')"
              >
                <OfficeIcon name="download" :size="14" />
                <span>{{ m.docx.toolbar.download }}</span>
              </button>
            </div>
          </span>
        </div>
      </template>
    </OfficeRibbon>

    <div
      v-if="searchOpen && !showSearch"
      class="docx-viewer-toolbar__popover docx-viewer-toolbar__find"
      role="search"
      :aria-label="m.docx.toolbar.searchPlaceholder"
      data-testid="docx-find-popover"
    >
      <OfficeSearchPopover
        ref="searchPopoverRef"
        inline
        :model-value="searchQuery"
        :result-count="searchResultCount"
        :active-index="searchResultIndex"
        :status-text="searchStatusText"
        :case-sensitive="searchCaseSensitive"
        :whole-word="searchWholeWord"
        :regex="searchRegex"
        :show-options="true"
        :disabled="disabled"
        :placeholder="m.docx.toolbar.searchPlaceholder"
        input-type="search"
        test-id-prefix="docx-search"
        @update:model-value="emit('update:searchQuery', $event)"
        @update:case-sensitive="emit('update:searchCaseSensitive', $event)"
        @update:whole-word="emit('update:searchWholeWord', $event)"
        @update:regex="emit('update:searchRegex', $event)"
        @previous="emit('searchPrevious')"
        @next="emit('searchNext')"
        @close="closeSearch"
      />
    </div>
  </div>
</template>

<style scoped>
.docx-viewer-toolbar,
.docx-viewer-toolbar * {
  box-sizing: border-box;
}

.docx-viewer-toolbar {
  position: relative;
  flex: 0 0 auto;
  min-inline-size: 0;
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
}

.docx-viewer-toolbar__leading,
.docx-viewer-toolbar__center,
.docx-viewer-toolbar__trailing {
  display: flex;
  align-items: center;
  gap: 6px;
  min-inline-size: 0;
}

.docx-viewer-toolbar__center {
  flex-wrap: nowrap;
  justify-content: center;
}

.docx-viewer-toolbar__trailing {
  justify-content: flex-end;
  gap: 4px;
}

.docx-viewer-toolbar__file {
  max-inline-size: 13.75rem;
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.docx-viewer-toolbar__page {
  display: flex;
  align-items: center;
  gap: 2px;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}

.docx-viewer-toolbar__page-control {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  block-size: 26px;
  flex: none;
  padding: 0 8px;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
  color: inherit;
  font: inherit;
  cursor: text;
}

.docx-viewer-toolbar__page-display {
  display: block;
  pointer-events: none;
}

.docx-viewer-toolbar__page-input {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  margin: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: transparent;
  font: inherit;
  text-align: center;
  cursor: text;
}

.docx-viewer-toolbar__page-control:hover:not([data-disabled="true"]) {
  background: var(--office-chrome-card-hover);
}

.docx-viewer-toolbar__page-control:focus-within {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring, var(--office-ring));
  outline-offset: var(--office-ring-offset-width);
}

.docx-viewer-toolbar__page-control[data-disabled="true"] {
  cursor: not-allowed;
  opacity: 0.6;
}

.docx-viewer-toolbar__page-total {
  color: var(--office-muted-foreground);
}

.docx-viewer-toolbar__group {
  display: flex;
  flex: none;
  align-items: center;
  gap: 3px;
}

.docx-viewer-toolbar__separator {
  flex: none;
  inline-size: var(--office-hairline);
  block-size: 16px;
  margin: 0 4px;
  background: var(--office-border);
}

.docx-viewer-toolbar__zoom {
  position: relative;
  display: inline-flex;
  flex: none;
  inline-size: auto;
  min-inline-size: 76px;
  max-inline-size: 112px;
  block-size: 26px;
}

.docx-viewer-toolbar__zoom-trigger {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
  inline-size: 100%;
  block-size: 100%;
  margin: 0;
  padding: 0 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  text-align: start;
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.docx-viewer-toolbar__zoom-trigger:hover {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.docx-viewer-toolbar__zoom-value {
  flex: 1 1 0%;
  min-inline-size: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-variant-numeric: tabular-nums;
}

.docx-viewer-toolbar__zoom-icon {
  flex: none;
  opacity: 0.75;
}

.docx-viewer-toolbar__zoom-native {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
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

.docx-viewer-toolbar__zoom-native:disabled {
  display: none;
}

.docx-viewer-toolbar__zoom-native option {
  color: var(--office-foreground);
  background: var(--office-popover);
}

.docx-viewer-toolbar__zoom[data-disabled="true"] .docx-viewer-toolbar__zoom-trigger {
  cursor: not-allowed;
  opacity: 0.72;
}

.docx-viewer-toolbar__zoom:focus-within .docx-viewer-toolbar__zoom-trigger {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring, var(--office-ring));
  outline-offset: var(--office-ring-offset-width);
}

.docx-viewer-toolbar__search {
  display: flex;
  align-items: center;
  flex: 0 1 auto;
  min-inline-size: 0;
}

.docx-viewer-toolbar__actions-wrap {
  position: relative;
  display: inline-flex;
}

.docx-viewer-toolbar__popover {
  position: absolute;
  inset-block-start: calc(100% + 6px);
  inset-inline-end: 0;
  z-index: 50;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-pop);
}

.docx-viewer-toolbar__find {
  inset-inline-end: 12px;
  inline-size: 288px;
  max-inline-size: calc(100vw - 24px);
  padding: 8px;
}

.docx-viewer-toolbar__menu {
  display: flex;
  flex-direction: column;
  gap: 1px;
  inline-size: 240px;
  max-inline-size: calc(100vw - 24px);
  padding: 4px;
}

.docx-viewer-toolbar__menu-group {
  display: flex;
  flex-direction: column;
  gap: 1px;
}

.docx-viewer-toolbar__menu-separator {
  block-size: var(--office-hairline);
  margin: 4px -4px;
  background: var(--office-border);
}

.docx-viewer-toolbar__menu-item {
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
  font-size: var(--office-text-xs);
  text-align: start;
  cursor: pointer;
}

.docx-viewer-toolbar__menu-item:hover:not(:disabled),
.docx-viewer-toolbar__menu-item:focus-visible {
  background: var(--office-chrome-card-hover, var(--office-accent));
  color: var(--office-foreground);
  outline: none;
}

.docx-viewer-toolbar__menu-item[data-view-mode-active="true"],
.docx-viewer-toolbar__menu-item[data-display-active="true"] {
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.docx-viewer-toolbar__menu-item:disabled {
  cursor: not-allowed;
  opacity: 0.6;
}

.docx-viewer-toolbar__menu-check {
  margin-inline-start: auto;
  color: var(--office-app-accent);
}

@container docx-shell (max-width: 720px) {
  .docx-viewer-toolbar__file {
    display: none;
  }

  .docx-viewer-toolbar__center {
    gap: 4px;
  }
}

@container docx-shell (max-width: 460px) {
  .docx-viewer-toolbar__zoom {
    min-inline-size: 64px;
    max-inline-size: 96px;
  }

  .docx-viewer-toolbar__zoom-trigger {
    padding-inline: 6px;
  }

  .docx-viewer-toolbar__separator {
    margin-inline: 2px;
  }
}

@media (pointer: coarse) {
  .docx-viewer-toolbar button {
    min-block-size: 44px;
    min-inline-size: 44px;
  }

  .docx-viewer-toolbar select,
  .docx-viewer-toolbar input {
    min-block-size: 44px;
    min-inline-size: 44px;
  }

  .docx-viewer-toolbar__zoom,
  .docx-viewer-toolbar__zoom-trigger,
  .docx-viewer-toolbar__page-control {
    min-block-size: 44px;
  }
}
</style>

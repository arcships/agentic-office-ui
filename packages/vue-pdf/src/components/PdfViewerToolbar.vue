<script setup lang="ts">
/**
 * PDF viewer reading header (Design System v2).
 *
 * Built on `OfficeRibbon variant="viewer"` while preserving the public
 * `.pdf-toolbar` hooks, all 26 `data-testid`s, all 14 emits, and keyboard
 * escape/search/menu contracts shared by `PdfViewer` and `PdfSurface`.
 */
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import {
  OfficeButton,
  OfficeIcon,
  OfficeIconButton,
  OfficeRibbon,
} from "@arcships/vue-ui"
import { usePdfMessages } from "../i18n"
import type { PdfPageLayout } from "../pdf/pdf-page-layout"

export interface PdfViewerToolbarProps {
  activePage: number
  totalPages: number
  disabled?: boolean
  sidebarOpen: boolean
  /** Disable the sidebar toggle when the surface has no navigation content. */
  sidebarDisabled?: boolean
  /** Zoom factor; 1 = 100%. */
  zoom: number
  pageLayout: PdfPageLayout
  fileName: string
  showDownload?: boolean
  showPrint?: boolean
  showRotateControls?: boolean
  canDownload?: boolean
  /**
   * Disable the layout group. Surfaces whose layout is host-controlled (for
   * example `PdfSurface.pageLayout`) pass `true` so the menu cannot diverge
   * from the host's prop.
   */
  pageLayoutDisabled?: boolean
  /** Controlled search draft. */
  searchQuery?: string
  /** Announced compact search count, for example `1 / 1`. */
  searchResult?: string
  /** Disable the previous/next hit buttons when there are no hits. */
  searchHasHits?: boolean
}

const props = withDefaults(defineProps<PdfViewerToolbarProps>(), {
  disabled: false,
  sidebarDisabled: false,
  showDownload: true,
  showPrint: true,
  showRotateControls: true,
  canDownload: false,
  pageLayoutDisabled: false,
  searchQuery: "",
  searchResult: "",
  searchHasHits: false,
})

const emit = defineEmits<{
  toggleSidebar: []
  selectPage: [page: number]
  "update:zoom": [zoom: number]
  rotate: [direction: 1 | -1]
  "update:pageLayout": [layout: PdfPageLayout]
  "update:searchQuery": [query: string]
  submitSearch: []
  searchPrevious: []
  searchNext: []
  searchClose: []
  clearSearch: []
  download: []
  print: []
  /** Escape was pressed with neither search nor the actions menu open. */
  escape: []
}>()

const m = usePdfMessages()

const zoomOptions = [0.5, 0.75, 1, 1.25, 1.5, 2]
const pageLayouts: readonly PdfPageLayout[] = ["continuous", "single", "spread"]
const layoutLabels = computed<Record<PdfPageLayout, string>>(() => ({
  continuous: m.value.pdf.viewer.pageLayoutContinuous,
  single: m.value.pdf.viewer.pageLayoutSingle,
  spread: m.value.pdf.viewer.pageLayoutSpread,
}))
const layoutIcons: Record<PdfPageLayout, "list" | "file-text" | "columns-2"> = {
  continuous: "list",
  single: "file-text",
  spread: "columns-2",
}

const displayPage = computed(() => {
  const total = Math.max(0, Math.trunc(props.totalPages) || 0)
  if (total < 1) return 1
  return Math.min(Math.max(Math.trunc(props.activePage) || 1, 1), total)
})
const displayTotal = computed(() =>
  props.totalPages > 0 ? String(props.totalPages) : "–",
)
const zoomPercent = computed(() => Math.round(props.zoom * 100))
const canZoomOut = computed(
  () => !props.disabled && props.zoom > zoomOptions[0],
)
const canZoomIn = computed(
  () => !props.disabled && props.zoom < zoomOptions[zoomOptions.length - 1],
)

const pageInput = ref(String(displayPage.value))
const pageFocused = ref(false)
watch(displayPage, (page) => {
  if (!pageFocused.value) pageInput.value = String(page)
})

const searchDraft = ref(props.searchQuery)
watch(
  () => props.searchQuery,
  (query) => {
    if (query !== searchDraft.value) searchDraft.value = query
  },
)
watch(searchDraft, (query) => {
  if (query !== props.searchQuery) emit("update:searchQuery", query)
})

const searchOpen = ref(false)
const actionsOpen = ref(false)
const searchRoot = ref<HTMLElement | null>(null)
const actionsRoot = ref<HTMLElement | null>(null)
const searchInput = ref<HTMLInputElement | null>(null)

function commitPage(raw: string | number = pageInput.value): void {
  const parsed = Number.parseInt(String(raw).trim(), 10)
  if (!Number.isInteger(parsed) || props.totalPages < 1) {
    pageInput.value = String(displayPage.value)
    return
  }
  const next = Math.min(Math.max(parsed, 1), props.totalPages)
  pageInput.value = String(next)
  if (next !== displayPage.value) emit("selectPage", next)
}

function onPageFocus(event: FocusEvent): void {
  pageFocused.value = true
  ;(event.target as HTMLInputElement | null)?.select?.()
}

function onPageBlur(): void {
  pageFocused.value = false
  commitPage()
}

function onPageKeydown(event: KeyboardEvent): void {
  if (props.disabled) return
  switch (event.key) {
    case "Enter":
      event.preventDefault()
      commitPage()
      break
    case "Escape":
      event.preventDefault()
      pageInput.value = String(displayPage.value)
      break
    case "ArrowUp":
      event.preventDefault()
      if (displayPage.value < (props.totalPages || 0)) {
        emit("selectPage", displayPage.value + 1)
      }
      break
    case "ArrowDown":
      event.preventDefault()
      if (displayPage.value > 1) emit("selectPage", displayPage.value - 1)
      break
    case "Home":
      event.preventDefault()
      if (props.totalPages > 0) emit("selectPage", 1)
      break
    case "End":
      event.preventDefault()
      if (props.totalPages > 0) emit("selectPage", props.totalPages)
      break
    default:
      break
  }
}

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

function selectLayout(layout: PdfPageLayout): void {
  if (props.disabled || props.pageLayoutDisabled) return
  closeActions()
  if (layout !== props.pageLayout) emit("update:pageLayout", layout)
}

function openSearch(): void {
  if (props.disabled) return
  actionsOpen.value = false
  searchOpen.value = true
  void nextTick(() => searchInput.value?.focus())
}

function closeSearch(): void {
  if (!searchOpen.value) return
  searchOpen.value = false
  emit("searchClose")
}

function toggleSearch(): void {
  if (searchOpen.value) closeSearch()
  else openSearch()
}

function submitSearch(): void {
  if (props.disabled) return
  emit("submitSearch")
}

function openActions(): void {
  if (props.disabled) return
  searchOpen.value = false
  actionsOpen.value = true
}

function closeActions(): void {
  actionsOpen.value = false
}

function toggleActions(): void {
  if (actionsOpen.value) closeActions()
  else openActions()
}

/**
 * Escape closes the toolbar's own overlays. When none is open the event is
 * forwarded so a narrow surface can close its overlay sidebar.
 */
function onToolbarEscape(): void {
  const hadOverlay = searchOpen.value || actionsOpen.value
  closeActions()
  closeSearch()
  if (!hadOverlay) emit("escape")
}

function runAction(action: "download" | "print" | "first" | "previous" | "next" | "last"): void {
  if (action === "download") emit("download")
  else if (action === "print") emit("print")
  else if (action === "first") emit("selectPage", 1)
  else if (action === "previous") emit("selectPage", displayPage.value - 1)
  else if (action === "next") emit("selectPage", displayPage.value + 1)
  else if (props.totalPages > 0) emit("selectPage", props.totalPages)
  closeActions()
  void nextTick(() => {
    const root = actionsRoot.value
    if (!root || typeof root.querySelector !== "function") return
    root.querySelector<HTMLButtonElement>("button")?.focus()
  })
}

function onDocumentPointerDown(event: PointerEvent): void {
  const target = event.target as Node | null
  if (searchOpen.value && searchRoot.value && target && !searchRoot.value.contains(target)) {
    closeSearch()
  }
  if (actionsOpen.value && actionsRoot.value && target && !actionsRoot.value.contains(target)) {
    closeActions()
  }
}

watch([searchOpen, actionsOpen], ([search, actions]) => {
  if (typeof document === "undefined") return
  const method = search || actions ? "addEventListener" : "removeEventListener"
  if (typeof document[method] !== "function") return
  document[method]("pointerdown", onDocumentPointerDown as EventListener)
})

onBeforeUnmount(() => {
  if (typeof document !== "undefined" && typeof document.removeEventListener === "function") {
    document.removeEventListener("pointerdown", onDocumentPointerDown as EventListener)
  }
})

defineExpose({
  openSearch,
  closeSearch,
  focusSearch: () => searchInput.value?.focus(),
  closeActions,
})
</script>

<template>
  <div
    class="pdf-toolbar"
    role="toolbar"
    :aria-label="m.common.chrome.toolbar"
    data-testid="pdf-toolbar"
    @keydown.esc.stop.prevent="onToolbarEscape"
  >
    <OfficeRibbon
      variant="viewer"
      class="pdf-toolbar__ribbon"
      :label="m.common.chrome.readingHeader"
      :file-name="fileName"
      :nav-open="sidebarOpen"
      :show-inspector-toggle="false"
      :show-quick-access="false"
    >
      <template #quick-access>
        <div class="pdf-toolbar__leading">
          <span class="pdf-toolbar__tooltip-trigger">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              data-testid="pdf-sidebar-toggle"
              :label="m.pdf.viewer.toggleThumbnails"
              :active="sidebarOpen"
              :disabled="disabled || sidebarDisabled"
              @click="emit('toggleSidebar')"
            >
              <OfficeIcon name="sidebar" :size="15" class="pdf-toolbar__icon" />
            </OfficeIconButton>
          </span>
          <span class="office-ribbon__app-badge" aria-hidden="true">{{ m.common.descriptors.pdf }}</span>
          <span class="office-ribbon__file-name" :title="fileName">{{ fileName }}</span>
        </div>
      </template>

      <template #viewer-center>
        <div class="pdf-toolbar__page">
          <span class="pdf-toolbar__page-label">{{ m.common.page.label }}</span>
          <span
            class="pdf-toolbar__page-control"
            :data-disabled="disabled ? 'true' : undefined"
          >
            <span class="pdf-toolbar__page-display" aria-hidden="true">{{ displayPage }}</span>
            <input
              v-model="pageInput"
              class="office-ui pdf-toolbar__page-input"
              type="number"
              inputmode="numeric"
              pattern="[0-9]*"
              min="1"
              :max="totalPages || 1"
              :disabled="disabled"
              :aria-label="m.pdf.viewer.pageInput"
              data-testid="pdf-page-input"
              @focus="onPageFocus"
              @blur="onPageBlur"
              @change="commitPage()"
              @keydown="onPageKeydown"
            />
          </span>
          <span class="pdf-toolbar__page-total">
            {{ m.common.page.of }}
            <span data-testid="pdf-page-count">{{ displayTotal }}</span>
          </span>
        </div>
      </template>

      <template #meta>
        <div class="pdf-toolbar__trailing">
          <template v-if="showRotateControls">
            <div class="pdf-toolbar__group">
              <span class="pdf-toolbar__tooltip-trigger">
                <OfficeIconButton
                  variant="ghost"
                  size="icon-sm"
                  data-testid="pdf-rotate-counterclockwise"
                  :label="m.pdf.viewer.rotateCounterclockwise"
                  :disabled="disabled"
                  @click="emit('rotate', -1)"
                >
                  <OfficeIcon name="rotate-ccw" :size="15" class="pdf-toolbar__icon" />
                </OfficeIconButton>
              </span>
              <span class="pdf-toolbar__tooltip-trigger">
                <OfficeIconButton
                  variant="ghost"
                  size="icon-sm"
                  data-testid="pdf-rotate"
                  :label="m.pdf.viewer.rotateClockwise"
                  :disabled="disabled"
                  @click="emit('rotate', 1)"
                >
                  <OfficeIcon name="rotate-cw" :size="15" class="pdf-toolbar__icon" />
                </OfficeIconButton>
              </span>
            </div>
            <div class="pdf-toolbar__separator" role="separator" aria-orientation="vertical" />
          </template>

          <div class="pdf-toolbar__group">
            <span class="pdf-toolbar__tooltip-trigger">
              <OfficeIconButton
                variant="ghost"
                size="icon-sm"
                data-testid="pdf-zoom-out"
                :label="m.common.zoom.out"
                :disabled="!canZoomOut"
                @click="stepZoom(-1)"
              >
                <OfficeIcon name="circle-minus" :size="15" class="pdf-toolbar__icon" />
              </OfficeIconButton>
            </span>
            <span class="pdf-toolbar__zoom" :data-disabled="disabled ? 'true' : undefined">
              <button
                type="button"
                class="office-ui pdf-toolbar__zoom-trigger"
                :disabled="disabled"
                tabindex="-1"
                aria-hidden="true"
              >
                <span class="pdf-toolbar__zoom-value">{{ zoomPercent }}%</span>
                <OfficeIcon name="chevron-down" :size="13" class="pdf-toolbar__zoom-icon" />
              </button>
              <select
                class="office-ui pdf-toolbar__zoom-native"
                :value="zoom"
                :disabled="disabled"
                :aria-label="m.common.zoom.level"
                data-testid="pdf-zoom-select"
                @change="onZoomSelect"
              >
                <option v-for="value in zoomOptions" :key="value" :value="value">
                  {{ Math.round(value * 100) }}%
                </option>
              </select>
            </span>
            <span class="pdf-toolbar__tooltip-trigger">
              <OfficeIconButton
                variant="ghost"
                size="icon-sm"
                data-testid="pdf-zoom-in"
                :label="m.common.zoom.in"
                :disabled="!canZoomIn"
                @click="stepZoom(1)"
              >
                <OfficeIcon name="circle-plus" :size="15" class="pdf-toolbar__icon" />
              </OfficeIconButton>
            </span>
          </div>

          <div class="pdf-toolbar__separator" role="separator" aria-orientation="vertical" />

          <span ref="searchRoot" class="pdf-toolbar__search-wrap">
            <span class="pdf-toolbar__tooltip-trigger">
              <OfficeIconButton
                variant="ghost"
                size="icon-sm"
                data-testid="pdf-search-toggle"
                :label="m.pdf.viewer.searchPlaceholder"
                :active="searchOpen"
                :disabled="disabled"
                @click="toggleSearch"
              >
                <OfficeIcon name="search" :size="15" class="pdf-toolbar__icon" />
              </OfficeIconButton>
            </span>
            <form
              v-if="searchOpen"
              class="pdf-toolbar__popover pdf-toolbar__search"
              role="search"
              @submit.prevent="submitSearch"
              @keydown.esc.stop.prevent="closeSearch()"
            >
              <div class="pdf-toolbar__search-row">
                <input
                  ref="searchInput"
                  v-model="searchDraft"
                  class="office-ui office-input pdf-toolbar__search-input"
                  type="text"
                  autocomplete="off"
                  spellcheck="false"
                  :disabled="disabled"
                  :aria-label="m.pdf.viewer.searchLabel"
                  :placeholder="m.pdf.viewer.searchPlaceholder"
                  data-testid="pdf-search-input"
                  @keydown.enter.prevent="submitSearch"
                />
                <OfficeButton
                  variant="outline"
                  size="sm"
                  type="submit"
                  data-testid="pdf-search-submit"
                  :disabled="disabled || !searchDraft.trim()"
                >{{ m.pdf.viewer.search }}</OfficeButton>
              </div>
              <div class="pdf-toolbar__search-row">
                <span
                  class="pdf-toolbar__search-result"
                  data-testid="pdf-search-result"
                  role="status"
                  aria-live="polite"
                  aria-atomic="true"
                >{{ searchResult }}</span>
                <OfficeIconButton
                  variant="outline"
                  size="icon-sm"
                  data-testid="pdf-search-prev"
                  :label="m.common.search.previous"
                  :disabled="!searchHasHits"
                  @click="emit('searchPrevious')"
                >
                  <OfficeIcon name="chevron-left" :size="14" />
                </OfficeIconButton>
                <OfficeIconButton
                  variant="outline"
                  size="icon-sm"
                  data-testid="pdf-search-next"
                  :label="m.common.search.next"
                  :disabled="!searchHasHits"
                  @click="emit('searchNext')"
                >
                  <OfficeIcon name="chevron-right" :size="14" />
                </OfficeIconButton>
              </div>
              <div class="pdf-toolbar__search-row pdf-toolbar__search-row--clear">
                <OfficeButton
                  variant="outline"
                  size="sm"
                  type="button"
                  data-testid="pdf-search-clear"
                  @click="emit('clearSearch')"
                >{{ m.pdf.viewer.searchClear }}</OfficeButton>
              </div>
            </form>
          </span>

          <div class="pdf-toolbar__separator" role="separator" aria-orientation="vertical" />

          <span ref="actionsRoot" class="pdf-toolbar__actions-wrap">
            <span class="pdf-toolbar__tooltip-trigger">
              <OfficeIconButton
                variant="ghost"
                size="icon-sm"
                data-testid="pdf-actions"
                :label="m.pdf.viewer.moreActions"
                :active="actionsOpen"
                :disabled="disabled"
                aria-haspopup="menu"
                :aria-expanded="actionsOpen"
                @click="toggleActions"
              >
                <OfficeIcon name="more-horizontal" :size="15" class="pdf-toolbar__icon" />
              </OfficeIconButton>
            </span>
            <div
              v-if="actionsOpen"
              class="pdf-toolbar__popover pdf-toolbar__menu"
              role="menu"
              :aria-label="m.pdf.viewer.moreActions"
              data-testid="pdf-actions-menu"
              @keydown.esc.stop.prevent="closeActions"
            >
              <div class="pdf-toolbar__menu-label" role="presentation">
                <span>{{ m.common.chrome.fileName }}</span>
                <span class="pdf-toolbar__menu-file">{{ fileName }}</span>
              </div>
              <div class="pdf-toolbar__menu-separator" role="separator" />
              <div
                class="pdf-toolbar__menu-group"
                role="group"
                :aria-label="m.pdf.viewer.pageLayout"
                :data-layout-disabled="pageLayoutDisabled ? 'true' : undefined"
                data-testid="pdf-page-layout"
              >
                <button
                  v-for="layout in pageLayouts"
                  :key="layout"
                  type="button"
                  class="pdf-toolbar__menu-item"
                  role="menuitemradio"
                  :aria-checked="layout === pageLayout"
                  :data-layout-active="layout === pageLayout ? 'true' : undefined"
                  :data-testid="`pdf-page-layout-${layout}`"
                  :disabled="disabled || pageLayoutDisabled"
                  @click="selectLayout(layout)"
                >
                  <OfficeIcon :name="layoutIcons[layout]" :size="15" />
                  <span>{{ layoutLabels[layout] }}</span>
                </button>
              </div>
              <div class="pdf-toolbar__menu-separator" role="separator" />
              <button
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-previous-page"
                :disabled="disabled || displayPage <= 1"
                @click="runAction('previous')"
              >{{ m.common.page.previous }}</button>
              <button
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-next-page"
                :disabled="disabled || displayPage >= (props.totalPages || 0)"
                @click="runAction('next')"
              >{{ m.common.page.next }}</button>
              <button
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-first-page"
                :disabled="disabled || displayPage <= 1"
                @click="runAction('first')"
              >{{ m.common.page.first }}</button>
              <button
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-last-page"
                :disabled="disabled || props.totalPages < 1 || displayPage >= props.totalPages"
                @click="runAction('last')"
              >{{ m.common.page.last }}</button>
              <div class="pdf-toolbar__menu-separator" role="separator" />
              <button
                v-if="showPrint"
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-print"
                :disabled="disabled"
                @click="runAction('print')"
              >
                <OfficeIcon name="printer" :size="15" />
                <span>{{ m.pdf.viewer.print }}</span>
              </button>
              <button
                v-if="showDownload"
                type="button"
                class="pdf-toolbar__menu-item"
                role="menuitem"
                data-testid="pdf-download"
                :disabled="disabled || !canDownload"
                @click="runAction('download')"
              >
                <OfficeIcon name="download" :size="15" />
                <span>{{ m.pdf.viewer.download }}</span>
              </button>
            </div>
          </span>
        </div>
      </template>
    </OfficeRibbon>
  </div>
</template>

<style scoped>
.pdf-toolbar,
.pdf-toolbar * {
  box-sizing: border-box;
}

.pdf-toolbar {
  position: relative;
  display: flex;
  flex: 0 0 auto;
  flex-wrap: wrap;
  align-items: stretch;
  inline-size: 100%;
  min-inline-size: 0;
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
}

.pdf-toolbar__ribbon {
  flex: 1 1 auto;
  inline-size: 100%;
  min-inline-size: 0;
}

.pdf-toolbar__leading,
.pdf-toolbar__trailing {
  display: flex;
  align-items: center;
  min-inline-size: 0;
}

.pdf-toolbar__leading {
  gap: 6px;
}

.pdf-toolbar__trailing {
  flex-wrap: wrap;
  justify-content: flex-end;
  gap: 4px;
}

.pdf-toolbar__leading :deep(.office-icon-button),
.pdf-toolbar__trailing :deep(.office-icon-button) {
  inline-size: 26px;
  block-size: 26px;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-sm);
  color: var(--office-icon-ink);
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.pdf-toolbar__leading :deep(.office-icon-button:hover:not(:disabled)),
.pdf-toolbar__trailing :deep(.office-icon-button:hover:not(:disabled)) {
  border-color: var(--office-border);
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.pdf-toolbar__tooltip-trigger {
  display: inline-flex;
}

.pdf-toolbar__icon {
  display: block;
  flex-shrink: 0;
  opacity: 0.86;
}

.pdf-toolbar :deep(.office-icon-button[data-active="true"]) {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  box-shadow: var(--office-shadow-card);
}

.pdf-toolbar__page {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-sm);
  white-space: nowrap;
}

.pdf-toolbar__page-label,
.pdf-toolbar__page-total {
  color: var(--office-muted-foreground);
}

.pdf-toolbar__page-control {
  position: relative;
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  min-inline-size: 32px;
  block-size: 26px;
  padding: 0 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  cursor: text;
}

.pdf-toolbar__page-display {
  display: block;
  line-height: 1.2;
  pointer-events: none;
}

.pdf-toolbar__page-input {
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
  appearance: textfield;
  cursor: text;
}

.pdf-toolbar__page-input::-webkit-outer-spin-button,
.pdf-toolbar__page-input::-webkit-inner-spin-button {
  margin: 0;
  appearance: none;
}

.pdf-toolbar__page-control:hover:not([data-disabled="true"]) {
  border-color: var(--office-border-strong);
  background: var(--office-chrome-card-hover);
}

.pdf-toolbar__page-control:focus-within {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-toolbar__page-control[data-disabled="true"] {
  cursor: not-allowed;
  opacity: 0.55;
}

.pdf-toolbar__page-input:disabled {
  cursor: not-allowed;
}

.pdf-toolbar__group {
  display: flex;
  flex: none;
  align-items: center;
  gap: 2px;
}

.pdf-toolbar__separator {
  flex: none;
  inline-size: var(--office-hairline);
  block-size: 16px;
  margin: 0 3px;
  background: var(--office-chrome-divider);
}

.pdf-toolbar__zoom {
  position: relative;
  display: inline-flex;
  flex: none;
  inline-size: 86px;
  min-inline-size: 86px;
  block-size: 26px;
}

.pdf-toolbar__zoom-trigger {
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
  font-variant-numeric: tabular-nums;
  font-weight: 500;
  line-height: var(--office-leading-sm);
  text-align: start;
  cursor: pointer;
}

.pdf-toolbar__zoom-value {
  flex: 1 1 0%;
  min-inline-size: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-toolbar__zoom-icon {
  flex: none;
  opacity: 0.72;
}

.pdf-toolbar__zoom-native {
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

.pdf-toolbar__zoom-native:disabled {
  display: none;
}

.pdf-toolbar__zoom-native option {
  background: var(--office-popover);
  color: var(--office-foreground);
}

.pdf-toolbar__zoom[data-disabled="true"] .pdf-toolbar__zoom-trigger {
  cursor: not-allowed;
  opacity: 0.72;
}

.pdf-toolbar__zoom:focus-within .pdf-toolbar__zoom-trigger {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-toolbar__search-wrap,
.pdf-toolbar__actions-wrap {
  position: relative;
  display: inline-flex;
}

.pdf-toolbar__popover {
  position: absolute;
  inset-block-start: calc(100% + 6px);
  inset-inline-end: 0;
  z-index: 50;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-panel-surface);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-pop);
}

.pdf-toolbar__search {
  display: flex;
  flex-direction: column;
  gap: 8px;
  inline-size: 288px;
  max-inline-size: calc(100vw - 24px);
  padding: 8px;
}

.pdf-toolbar__search-row {
  display: flex;
  align-items: center;
  gap: 4px;
  min-inline-size: 0;
}

.pdf-toolbar__search-row--clear {
  justify-content: flex-end;
}

.pdf-toolbar__search-input {
  flex: 1 1 auto;
  min-inline-size: 0;
  block-size: 28px;
  padding: 0 9px;
  border: var(--office-hairline) solid var(--office-input);
  border-radius: var(--office-radius-md);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
}

.pdf-toolbar__search-input:focus-visible {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pdf-toolbar__search-result {
  flex: 1 1 auto;
  min-inline-size: 0;
  overflow: hidden;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-toolbar__menu {
  display: flex;
  flex-direction: column;
  gap: 1px;
  inline-size: 224px;
  max-inline-size: calc(100vw - 24px);
  padding: 4px;
}

.pdf-toolbar__menu-group {
  display: flex;
  flex-direction: column;
  gap: 1px;
}

.pdf-toolbar__menu-label {
  display: flex;
  align-items: baseline;
  gap: 6px;
  min-inline-size: 0;
  padding: 6px 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
}

.pdf-toolbar__menu-file {
  min-inline-size: 0;
  overflow: hidden;
  color: var(--office-foreground);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.pdf-toolbar__menu-separator {
  block-size: var(--office-hairline);
  margin: 4px -4px;
  background: var(--office-border);
}

.pdf-toolbar__menu-item {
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

.pdf-toolbar__menu-item:hover:not(:disabled),
.pdf-toolbar__menu-item:focus-visible {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
  outline: none;
}

.pdf-toolbar__menu-item[data-layout-active="true"] {
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.pdf-toolbar__menu-item:disabled {
  cursor: not-allowed;
  opacity: 0.55;
}

@media (max-width: 780px) {
  .pdf-toolbar__leading :deep(.office-ribbon__file-name) {
    display: none;
  }
}

@media (max-width: 639px) {
  .pdf-toolbar :deep(.office-ribbon__viewer-bar) {
    flex-wrap: wrap;
    gap: 4px 6px;
    padding-inline: 8px;
  }

  .pdf-toolbar :deep(.office-ribbon__viewer-left) {
    flex: 0 0 auto;
  }

  .pdf-toolbar :deep(.office-ribbon__viewer-center) {
    flex: 0 0 auto;
  }

  .pdf-toolbar :deep(.office-ribbon__viewer-meta) {
    flex: 1 1 100%;
    justify-content: flex-start;
  }

  .pdf-toolbar__leading :deep(.office-ribbon__app-badge),
  .pdf-toolbar__page-label {
    display: none;
  }

  .pdf-toolbar__zoom {
    inline-size: 80px;
    min-inline-size: 80px;
  }
}

@media (pointer: coarse) {
  .pdf-toolbar button,
  .pdf-toolbar select,
  .pdf-toolbar input {
    min-block-size: 36px;
    min-inline-size: 36px;
  }

  .pdf-toolbar__zoom-native {
    inset-block-start: 50%;
    inset-block-end: auto;
    block-size: 36px;
    translate: 0 -50%;
  }
}

@media print {
  .pdf-toolbar {
    display: none !important;
  }
}
</style>

<script setup lang="ts">
/**
 * PowerPoint viewer toolbar (Design System v2).
 *
 * Built on `OfficeRibbon variant="viewer"` with the PPTX Vermilion semantic
 * accent (`data-office-app="pptx"`). Preserves every public prop, emit, and
 * `data-testid` contract expected by hosts and the component test suite.
 */
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import { OfficeIcon, OfficeIconButton, OfficeRibbon, OfficeSelect } from "@arcships/vue-ui"
import type { OfficeSelectOption } from "@arcships/vue-ui"
import type { PptxZoomMode } from "./headless-types"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { usePptxMessages } from "./i18n"

export interface PptxViewerToolbarProps {
  /** Zero-based index of the active slide. */
  activeSlideIndex: number
  /** Slide count; `0` renders the `of -` empty state. */
  slideCount: number
  /** Disables every navigation/zoom control (loading, empty, error states). */
  disabled?: boolean
  /** Thumbnail rail is open. */
  sidebarOpen?: boolean
  /** Render the thumbnail rail toggle (host `show-sidebar`). */
  showSidebarToggle?: boolean
  /** Active slide is hidden; renders the hidden marker. */
  hiddenSlide?: boolean
  /** Resolved zoom percentage (100 = actual size). */
  zoom: number
  /** Active viewport-relative zoom preset. */
  zoomMode?: PptxZoomMode | null
  /** Percent presets offered by the zoom select. */
  zoomOptions?: number[]
  /** Allows the zoom select to change the zoom. */
  canZoom?: boolean
  /** File actions: Download / Upload. */
  showDownload?: boolean
  showUpload?: boolean
  downloadDisabled?: boolean
  isPreparingDownload?: boolean
  /** Browse layout toggle is available (`show-view-mode`). */
  showViewMode?: boolean
  /** Current browse layout. */
  viewMode?: "single" | "sorter"
  /** Presentation mode toggle is available. */
  showPresentToggle?: boolean
  /** Speaker-notes toggle is available. */
  showNotesToggle?: boolean
  /** Notes/presenter rail is open. */
  notesOpen?: boolean
  /** Fullscreen command is available. */
  showFullscreenControl?: boolean
  /** The viewer currently owns fullscreen. */
  fullscreen?: boolean
  /** Find-in-slides command is available. */
  showSearch?: boolean
  /** The find bar below the toolbar is open. */
  searchOpen?: boolean
  /** Show the focused-control tooltip. Viewer routes opt in. */
  showFocusTooltip?: boolean
  /** Theme used by portalled menus. */
  theme?: "light" | "dark"
  /** Presentation file name displayed in the viewer header. */
  fileName?: string
  /** Accessible label of the toolbar. */
  label?: string
  /** Extra classes merged on the root. */
  class?: string
}

const props = withDefaults(defineProps<PptxViewerToolbarProps>(), {
  disabled: false,
  sidebarOpen: false,
  showSidebarToggle: true,
  hiddenSlide: false,
  zoomMode: null,
  zoomOptions: () => [50, 75, 100, 125, 150, 200],
  canZoom: true,
  showDownload: true,
  showUpload: true,
  downloadDisabled: false,
  isPreparingDownload: false,
  showViewMode: false,
  viewMode: "single",
  showPresentToggle: false,
  showNotesToggle: false,
  notesOpen: false,
  showFullscreenControl: false,
  fullscreen: false,
  showSearch: false,
  searchOpen: false,
  showFocusTooltip: false,
  theme: "light",
  fileName: "",
  label: undefined,
  class: "",
})

const emit = defineEmits<{
  toggleSidebar: []
  selectSlide: [slideIndex: number]
  "update:zoom": [zoom: number | PptxZoomMode]
  "update:viewMode": [mode: "single" | "sorter"]
  present: []
  "update:notesOpen": [open: boolean]
  toggleFullscreen: []
  toggleSearch: []
  download: []
  upload: []
}>()

const m = usePptxMessages()
// The DOM-free component renderer has no document; keep the native fallback
// there and use the Reka menu in a real browser.
const canUseSelectMenu = typeof document !== "undefined" && Boolean(document.body)

const zoomPercent = computed(() => Math.round(props.zoom))
const zoomPresets = computed(() => {
  const values = new Set<number>(props.zoomOptions)
  values.add(zoomPercent.value)
  return [...values].filter((value) => Number.isFinite(value)).sort((left, right) => left - right)
})
const zoomDisplayValue = computed(() => {
  if (props.zoomMode === "fit-width") return m.value.pptx.editor.fitShort
  if (props.zoomMode === "fit-page") return m.value.common.zoom.fitPage
  return `${zoomPercent.value}%`
})
const zoomSelectValue = computed(() => props.zoomMode ?? String(zoomPercent.value))
const zoomMenuOptions = computed<OfficeSelectOption[]>(() => [
  { value: "fit-page", label: m.value.common.zoom.fitPage },
  { value: "fit-width", label: m.value.common.zoom.fitWidth },
  { value: "automatic", label: m.value.common.zoom.automatic },
  ...zoomPresets.value.map((value) => ({
    value: String(value),
    label: formatOfficeMessage(m.value.common.zoom.percent, { value }),
  })),
])
const canZoomOut = computed(
  () => !props.disabled && zoomPercent.value > (zoomPresets.value[0] ?? zoomPercent.value),
)
const canZoomIn = computed(
  () => !props.disabled && zoomPercent.value < (zoomPresets.value[zoomPresets.value.length - 1] ?? zoomPercent.value),
)

const total = computed(() => Math.max(0, Math.trunc(props.slideCount) || 0))
const displaySlide = computed(() => {
  if (total.value < 1) return 1
  return Math.min(Math.max(Math.trunc(props.activeSlideIndex) + 1, 1), total.value)
})
const displayTotal = computed(() => (total.value > 0 ? String(total.value) : "-"))
const canGoPrevious = computed(() => !props.disabled && total.value > 0 && displaySlide.value > 1)
const canGoNext = computed(() => !props.disabled && total.value > 0 && displaySlide.value < total.value)
const slideButtonLabel = computed(() =>
  formatOfficeMessage(m.value.pptx.viewer.editSlideNumber, { number: displaySlide.value }))

// ── Slide number editing ──────────────────────────────────────────────────
const editingSlide = ref(false)
const draftSlide = ref<string | number>(String(displaySlide.value))
const slideInput = ref<HTMLInputElement | null>(null)

watch(displaySlide, (value) => {
  if (!editingSlide.value) draftSlide.value = String(value)
})

function startEditing(): void {
  if (props.disabled || total.value < 1) return
  actionsOpen.value = false
  draftSlide.value = String(displaySlide.value)
  editingSlide.value = true
  void nextTick(() => {
    slideInput.value?.focus()
    slideInput.value?.select()
  })
}

function commitSlide(raw: string | number | null | undefined = draftSlide.value): void {
  const parsed = Number.parseInt(String(raw ?? "").trim(), 10)
  if (!Number.isInteger(parsed) || total.value < 1) {
    draftSlide.value = String(displaySlide.value)
    return
  }
  const next = Math.min(Math.max(parsed, 1), total.value)
  draftSlide.value = String(next)
  if (next !== displaySlide.value) emit("selectSlide", next - 1)
}

function stopEditing(): void {
  if (!editingSlide.value) return
  editingSlide.value = false
  commitSlide()
}

function onSlideKeydown(event: KeyboardEvent): void {
  if (event.key === "Enter") {
    event.preventDefault()
    stopEditing()
  } else if (event.key === "Escape") {
    event.preventDefault()
    draftSlide.value = String(displaySlide.value)
    editingSlide.value = false
  }
}

function stepSlide(direction: -1 | 1): void {
  if (props.disabled || total.value < 1) return
  const next = Math.min(Math.max(displaySlide.value + direction, 1), total.value)
  if (next !== displaySlide.value) emit("selectSlide", next - 1)
}

// ── Zoom ──────────────────────────────────────────────────────────────────
function stepZoom(direction: -1 | 1): void {
  if (props.disabled) return
  const presets = zoomPresets.value
  const next = direction < 0
    ? [...presets].reverse().find((value) => value < zoomPercent.value)
    : presets.find((value) => value > zoomPercent.value)
  if (typeof next === "number") emit("update:zoom", next)
}

function onZoomSelect(event: Event): void {
  const next = Number((event.target as HTMLSelectElement | null)?.value)
  if (Number.isFinite(next)) emit("update:zoom", next)
}

function onZoomMenu(value: string): void {
  if (value === "fit-page" || value === "fit-width" || value === "automatic") {
    emit("update:zoom", value)
    return
  }
  const next = Number(value)
  if (Number.isFinite(next)) emit("update:zoom", next)
}

// ── Actions menu ──────────────────────────────────────────────────────────
const actionsOpen = ref(false)
const actionsRoot = ref<HTMLElement | null>(null)

const showLayoutCommand = computed(() => props.showViewMode)
const hasActions = computed(
  () => props.showDownload || props.showUpload
    || props.showViewMode || props.showNotesToggle
    || props.showFullscreenControl || props.showSearch,
)
const hasExtraActions = computed(
  () => props.showViewMode || props.showNotesToggle
    || props.showFullscreenControl || props.showSearch,
)

function toggleActions(): void {
  if (props.disabled && !props.showSearch) return
  actionsOpen.value = !actionsOpen.value
}

function closeActions(): void {
  actionsOpen.value = false
}

function runLayout(mode: "single" | "sorter"): void {
  closeActions()
  if (props.viewMode !== mode) emit("update:viewMode", mode)
}

function runPresent(): void {
  closeActions()
  emit("present")
}

function runNotes(): void {
  closeActions()
  emit("update:notesOpen", !props.notesOpen)
}

function runFullscreen(): void {
  closeActions()
  emit("toggleFullscreen")
}

function runSearch(): void {
  closeActions()
  emit("toggleSearch")
}

function runDownload(): void {
  closeActions()
  emit("download")
}

function runUpload(): void {
  closeActions()
  emit("upload")
}

function onDocumentPointerDown(event: PointerEvent): void {
  if (!actionsOpen.value) return
  const target = event.target as Node | null
  if (target && actionsRoot.value && !actionsRoot.value.contains(target)) closeActions()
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

defineExpose({ closeActions })
</script>

<template>
  <div
    class="pptx-toolbar"
    :class="props.class"
    role="toolbar"
    :aria-label="props.label ?? m.pptx.viewer.toolbar"
    data-testid="pptx-viewer-toolbar"
    data-pptx-toolbar
    @keydown.esc.stop.prevent="closeActions"
  >
    <OfficeRibbon
      variant="viewer"
      :show-nav-toggle="false"
      :show-inspector-toggle="false"
      :show-quick-access="false"
      :label="props.label ?? m.pptx.viewer.toolbar"
    >
      <template #quick-access>
        <template v-if="props.showSidebarToggle">
          <span class="pptx-toolbar__tooltip-trigger">
            <button
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': props.sidebarOpen }"
              data-testid="pptx-sidebar-toggle"
              :aria-label="m.pptx.viewer.toggleThumbnails"
              :aria-pressed="props.sidebarOpen"
              :title="m.pptx.viewer.toggleThumbnails"
              :disabled="props.disabled"
              @click="emit('toggleSidebar')"
            >
              <OfficeIcon :name="props.sidebarOpen ? 'panel-left-close' : 'panel-left-open'" :size="14" />
              <span class="office-ribbon__viewer-toggle-label">{{ m.common.chrome.navSlides }}</span>
            </button>
            <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.pptx.viewer.toggleThumbnails }}</span>
          </span>
        </template>
        <span class="office-ribbon__app-badge">{{ m.pptx.presentHud.formatBadge }}</span>
        <span
          v-if="props.fileName"
          class="office-ribbon__file-name office-ribbon__viewer-file"
          :title="props.fileName"
        >{{ props.fileName }}</span>
      </template>

      <template #viewer-center>
        <div class="pptx-toolbar__nav-cluster">
          <span class="pptx-toolbar__tooltip-trigger">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              data-testid="pptx-previous-slide"
              :label="m.pptx.viewer.previousSlide"
              :disabled="!canGoPrevious"
              @click="stepSlide(-1)"
            >
              <OfficeIcon name="chevron-left" class="pptx-toolbar__icon" />
            </OfficeIconButton>
            <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.pptx.viewer.previousSlide }}</span>
          </span>

          <div class="pptx-toolbar__slide" data-testid="pptx-page-counter">
            <span class="pptx-toolbar__slide-prefix">{{ m.pptx.viewer.slideLabel }}</span>
            <span class="pptx-toolbar__slide-control" :data-disabled="props.disabled || total < 1 ? 'true' : undefined">
              <input
                v-if="editingSlide"
                ref="slideInput"
                v-model="draftSlide"
                class="pptx-toolbar__slide-input"
                type="number"
                inputmode="numeric"
                pattern="[0-9]*"
                min="1"
                :max="total || 1"
                :aria-label="m.pptx.viewer.slideNumberInput"
                data-testid="office-page-input"
                @blur="stopEditing"
                @change="commitSlide()"
                @keydown="onSlideKeydown"
              />
              <button
                v-else
                type="button"
                class="pptx-toolbar__slide-display"
                :aria-label="slideButtonLabel"
                :disabled="props.disabled || total < 1"
                data-testid="office-page-input"
                @click="startEditing"
              >{{ displaySlide }}</button>
            </span>
            <span class="pptx-toolbar__slide-total">
              {{ m.common.page.of }}
              <span data-testid="office-page-total">{{ displayTotal }}</span>
            </span>
          </div>

          <span class="pptx-toolbar__tooltip-trigger">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              data-testid="pptx-next-slide"
              :label="m.pptx.viewer.nextSlide"
              :disabled="!canGoNext"
              @click="stepSlide(1)"
            >
              <OfficeIcon name="chevron-right" class="pptx-toolbar__icon" />
            </OfficeIconButton>
            <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.pptx.viewer.nextSlide }}</span>
          </span>

          <span
            v-if="props.hiddenSlide"
            class="pptx-toolbar__hidden"
            data-testid="pptx-hidden-badge"
          >{{ m.pptx.viewer.hiddenSlide }}</span>
        </div>
      </template>

      <template #meta>
        <div class="pptx-toolbar__group">
          <span class="pptx-toolbar__tooltip-trigger">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              data-testid="pptx-zoom-out"
              :label="m.common.zoom.out"
              :disabled="!canZoomOut"
              @click="stepZoom(-1)"
            >
              <OfficeIcon name="circle-minus" class="pptx-toolbar__icon" />
            </OfficeIconButton>
            <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.common.zoom.out }}</span>
          </span>
          <span
            class="pptx-toolbar__zoom"
            :data-disabled="props.disabled || !props.canZoom ? 'true' : undefined"
            data-testid="pptx-zoom-select"
          >
            <span class="pptx-toolbar__zoom-reset-wrap" data-testid="pptx-zoom-reset">
              <OfficeSelect
                v-if="canUseSelectMenu"
                :model-value="zoomSelectValue"
                :options="zoomMenuOptions"
                :display-value="zoomDisplayValue"
                value-class="pptx-toolbar__zoom-value"
                class="pptx-toolbar__zoom-trigger"
                size="sm"
                align="end"
                :side-offset="4"
                :disabled="props.disabled || !props.canZoom"
                :aria-label="m.common.zoom.level"
                :content-theme="props.theme"
                content-class="pptx-toolbar__zoom-menu"
                @update:model-value="onZoomMenu"
              />
              <select
                v-else
                class="pptx-toolbar__zoom-native"
                :value="zoomPercent"
                :disabled="props.disabled || !props.canZoom"
                :aria-label="m.common.zoom.level"
                @change="onZoomSelect"
              >
                <option v-for="value in zoomPresets" :key="value" :value="value">
                  {{ formatOfficeMessage(m.common.zoom.percent, { value }) }}
                </option>
              </select>
            </span>
          </span>
          <span class="pptx-toolbar__tooltip-trigger">
            <OfficeIconButton
              variant="ghost"
              size="icon-sm"
              data-testid="pptx-zoom-in"
              :label="m.common.zoom.in"
              :disabled="!canZoomIn"
              @click="stepZoom(1)"
            >
              <OfficeIcon name="circle-plus" class="pptx-toolbar__icon" />
            </OfficeIconButton>
            <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.common.zoom.in }}</span>
          </span>
        </div>

        <button
          v-if="props.showPresentToggle"
          type="button"
          class="office-ribbon__btn office-ribbon__btn--sm office-ribbon__btn--accent pptx-toolbar__present-cta"
          data-testid="pptx-view-mode-present"
          :disabled="props.disabled"
          :aria-label="m.pptx.viewer.viewModePresent"
          @click="runPresent"
        >
          <OfficeIcon name="play" :size="13" />
          <span class="pptx-toolbar__present-cta-label">{{ m.pptx.viewer.viewModePresent }}</span>
        </button>

        <template v-if="hasActions">
          <span class="pptx-toolbar__divider" aria-hidden="true" />
          <span
            ref="actionsRoot"
            class="pptx-toolbar__actions-wrap"
            :data-menu-open="actionsOpen ? 'true' : undefined"
          >
            <span class="pptx-toolbar__tooltip-trigger">
              <OfficeIconButton
                variant="ghost"
                size="icon-sm"
                data-testid="pptx-actions"
                :label="m.pptx.viewer.moreActions"
                :active="actionsOpen"
                aria-haspopup="menu"
                :aria-expanded="actionsOpen"
                @click="toggleActions"
              >
                <OfficeIcon name="more-horizontal" class="pptx-toolbar__icon" />
              </OfficeIconButton>
              <span v-if="props.showFocusTooltip" class="pptx-toolbar__tooltip" aria-hidden="true">{{ m.pptx.viewer.moreActions }}</span>
            </span>
            <div
              v-if="actionsOpen"
              class="pptx-toolbar__menu"
              role="menu"
              :aria-label="m.pptx.viewer.moreActions"
              data-testid="pptx-actions-menu"
            >
              <button
                v-if="props.showDownload"
                type="button"
                class="pptx-toolbar__menu-item"
                role="menuitem"
                data-testid="pptx-download"
                :disabled="props.disabled || props.downloadDisabled || props.isPreparingDownload"
                :aria-busy="props.isPreparingDownload ? 'true' : undefined"
                @click="runDownload"
              >
                <OfficeIcon name="download" class="pptx-toolbar__icon" />
                <span>{{ m.pptx.viewer.download }}</span>
              </button>
              <button
                v-if="props.showUpload"
                type="button"
                class="pptx-toolbar__menu-item"
                role="menuitem"
                data-testid="pptx-upload"
                :disabled="props.disabled"
                @click="runUpload"
              >
                <OfficeIcon name="upload" class="pptx-toolbar__icon" />
                <span>{{ m.pptx.viewer.upload }}</span>
              </button>
              <div
                v-if="hasExtraActions && (props.showDownload || props.showUpload)"
                class="pptx-toolbar__menu-separator"
                role="separator"
              />
              <template v-if="showLayoutCommand">
                <button
                  type="button"
                  class="pptx-toolbar__menu-item"
                  role="menuitemcheckbox"
                  :aria-checked="props.viewMode === 'single'"
                  :data-checked="props.viewMode === 'single' ? 'true' : undefined"
                  data-testid="pptx-view-mode-single"
                  @click="runLayout('single')"
                >
                  <OfficeIcon name="file-text" />
                  <span>{{ m.pptx.viewer.viewModeSingle }}</span>
                  <OfficeIcon v-if="props.viewMode === 'single'" name="check" class="pptx-toolbar__menu-check" />
                </button>
                <button
                  type="button"
                  class="pptx-toolbar__menu-item"
                  role="menuitemcheckbox"
                  :aria-checked="props.viewMode === 'sorter'"
                  :data-checked="props.viewMode === 'sorter' ? 'true' : undefined"
                  data-testid="pptx-view-mode-sorter"
                  @click="runLayout('sorter')"
                >
                  <OfficeIcon name="layout-grid" />
                  <span>{{ m.pptx.viewer.viewModeSorter }}</span>
                  <OfficeIcon v-if="props.viewMode === 'sorter'" name="check" class="pptx-toolbar__menu-check" />
                </button>
                <div class="pptx-toolbar__menu-separator" role="separator" />
              </template>

              <button
                v-if="props.showNotesToggle"
                type="button"
                class="pptx-toolbar__menu-item"
                role="menuitemcheckbox"
                :aria-checked="props.notesOpen"
                :data-checked="props.notesOpen ? 'true' : undefined"
                data-testid="pptx-notes-toggle"
                :disabled="props.disabled"
                @click="runNotes"
              >
                <OfficeIcon name="sticky-note" />
                <span>{{ m.pptx.viewer.notesToggle }}</span>
                <OfficeIcon v-if="props.notesOpen" name="check" class="pptx-toolbar__menu-check" />
              </button>

              <button
                v-if="props.showFullscreenControl"
                type="button"
                class="pptx-toolbar__menu-item"
                role="menuitem"
                data-testid="pptx-toolbar-fullscreen"
                @click="runFullscreen"
              >
                <OfficeIcon :name="props.fullscreen ? 'minimize' : 'maximize'" />
                <span>{{ m.pptx.viewer.fullscreen }}</span>
              </button>

              <template v-if="props.showSearch">
                <div v-if="props.showNotesToggle || props.showFullscreenControl" class="pptx-toolbar__menu-separator" role="separator" />
                <button
                  type="button"
                  class="pptx-toolbar__menu-item"
                  role="menuitem"
                  data-testid="pptx-search-toggle"
                  :aria-expanded="props.searchOpen"
                  :disabled="props.disabled"
                  @click="runSearch"
                >
                  <OfficeIcon name="search" />
                  <span>{{ m.pptx.viewer.searchPlaceholder }}</span>
                </button>
              </template>
            </div>
          </span>
        </template>
      </template>
    </OfficeRibbon>
  </div>
</template>

<style scoped>
.pptx-toolbar,
.pptx-toolbar * {
  box-sizing: border-box;
}

.pptx-toolbar {
  position: relative;
  flex: 0 0 auto;
  font-family: var(--office-font-sans);
}

.pptx-toolbar__nav-cluster {
  display: inline-flex;
  align-items: center;
  gap: 4px;
}

.pptx-toolbar__tooltip-trigger {
  position: relative;
  display: inline-flex;
}

.pptx-toolbar__actions-wrap[data-menu-open="true"] .pptx-toolbar__tooltip-trigger::after {
  display: none;
}

.pptx-toolbar__tooltip-trigger:has(:focus-visible) > .pptx-toolbar__tooltip {
  display: block;
}

.pptx-toolbar__tooltip {
  display: none;
  position: absolute;
  inset-block-start: calc(100% + 4px);
  inset-inline-start: 50%;
  z-index: 60;
  padding: 4px 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-float);
  font-size: var(--office-text-xs);
  line-height: var(--office-leading-xs);
  white-space: nowrap;
  translate: -50% 0;
  pointer-events: none;
}

.pptx-toolbar__icon {
  display: block;
  inline-size: 15px;
  block-size: 15px;
  flex-shrink: 0;
}

.pptx-toolbar__divider {
  flex: 0 0 var(--office-hairline);
  inline-size: var(--office-hairline);
  block-size: 16px;
  margin-inline: 2px;
  background: var(--office-chrome-divider);
}

.pptx-toolbar__group {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 2px;
}

.pptx-toolbar__slide {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  line-height: var(--office-leading-xs);
  white-space: nowrap;
}

.pptx-toolbar__slide-prefix {
  color: var(--office-muted-foreground);
}

.pptx-toolbar__slide-control {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}

.pptx-toolbar__slide-display {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-inline-size: 28px;
  block-size: 26px;
  margin: 0;
  padding: 0 7px;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.pptx-toolbar__slide-display:hover:not(:disabled) {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.pptx-toolbar__slide-display:focus-visible,
.pptx-toolbar__slide-input:focus-visible,
.pptx-toolbar__present-cta:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.pptx-toolbar__slide-display:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.pptx-toolbar__slide-input {
  block-size: 26px;
  inline-size: 46px;
  min-inline-size: 46px;
  margin: 0 2px;
  padding: 0 6px;
  border: var(--office-hairline) solid var(--office-border-strong);
  border-radius: var(--office-radius-sm);
  background: var(--office-background);
  color: var(--office-foreground);
  font: inherit;
  font-size: var(--office-text-xs);
  text-align: center;
  appearance: textfield;
}

.pptx-toolbar__slide-input::-webkit-outer-spin-button,
.pptx-toolbar__slide-input::-webkit-inner-spin-button {
  margin: 0;
  appearance: none;
}

.pptx-toolbar__slide-total {
  color: var(--office-muted-foreground);
}

.pptx-toolbar__zoom {
  position: relative;
  display: inline-flex;
  flex: 0 0 auto;
  min-inline-size: 92px;
  block-size: 26px;
}

.pptx-toolbar__zoom-reset-wrap {
  display: contents;
}

.pptx-toolbar__zoom :deep(.pptx-toolbar__zoom-trigger) {
  position: relative;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
  inline-size: 100%;
  min-inline-size: 92px;
  block-size: 100%;
  margin: 0;
  padding: 0 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  box-shadow: var(--office-shadow-xs);
  font: inherit;
  font-size: var(--office-text-xs);
  font-variant-numeric: tabular-nums;
  line-height: var(--office-leading-xs);
  text-align: start;
  cursor: pointer;
}

.pptx-toolbar__zoom-native {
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

.pptx-toolbar__zoom-native:disabled {
  display: none;
}

.pptx-toolbar__zoom :deep(.pptx-toolbar__zoom-value) {
  flex: 1 1 auto;
  min-inline-size: 0;
  white-space: nowrap;
}

.pptx-toolbar__zoom[data-disabled="true"] :deep(.pptx-toolbar__zoom-trigger) {
  opacity: 0.5;
  box-shadow: none;
  cursor: not-allowed;
}

.pptx-toolbar__hidden {
  display: inline-flex;
  align-items: center;
  block-size: 20px;
  padding: 0 7px;
  border: var(--office-hairline) solid var(--office-app-accent-ring);
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-weight: 600;
  white-space: nowrap;
}

.pptx-toolbar__present-cta {
  padding-inline: 10px;
  font-weight: 600;
}

.pptx-toolbar__actions-wrap {
  position: relative;
  display: inline-flex;
}

.pptx-toolbar__menu {
  position: absolute;
  inset-block-start: calc(100% + 4px);
  inset-inline-end: 0;
  z-index: 40;
  display: flex;
  flex-direction: column;
  inline-size: 11.5rem;
  padding: 4px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-popover);
  color: var(--office-popover-foreground);
  box-shadow: var(--office-shadow-pop);
}

.pptx-toolbar__menu-item {
  display: flex;
  align-items: center;
  gap: 8px;
  min-block-size: 28px;
  margin: 0;
  padding: 4px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: inherit;
  font: inherit;
  font-size: var(--office-text-sm);
  line-height: var(--office-leading-sm);
  text-align: start;
  white-space: nowrap;
  cursor: default;
  user-select: none;
}

.pptx-toolbar__menu-item:hover:not(:disabled),
.pptx-toolbar__menu-item:focus-visible {
  background: var(--office-accent);
  color: var(--office-accent-foreground);
  outline: none;
}

.pptx-toolbar__menu-item:disabled {
  pointer-events: none;
  opacity: 0.55;
}

.pptx-toolbar__menu-item > svg.office-icon {
  inline-size: 15px;
  block-size: 15px;
  flex-shrink: 0;
  opacity: 0.85;
}

.pptx-toolbar__menu-check {
  margin-inline-start: auto;
}

.pptx-toolbar__menu-separator {
  block-size: var(--office-hairline);
  margin: 4px -4px;
  background: var(--office-border);
}

@media (max-width: 640px) {
  .pptx-toolbar__slide-prefix {
    display: none;
  }

  .pptx-toolbar__present-cta {
    padding-inline: 8px;
  }

  .pptx-toolbar__zoom {
    min-inline-size: 80px;
  }

  .pptx-toolbar__zoom :deep(.pptx-toolbar__zoom-trigger) {
    min-inline-size: 80px;
    padding-inline: 6px;
  }

  .pptx-toolbar__menu-item {
    min-block-size: 32px;
  }
}
</style>

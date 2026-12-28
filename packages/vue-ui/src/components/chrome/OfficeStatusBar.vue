<script setup lang="ts">
import { computed } from "vue"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useOfficeUiMessages } from "../../i18n"
import OfficeIcon from "../OfficeIcon.vue"
import OfficeSpinner from "../ui/OfficeSpinner.vue"
import { officeClass } from "../ui/types"

export interface OfficeStatusViewMode {
  id: string
  label: string
  icon: string
}

export interface OfficeStatusBarProps {
  /** Current page, 1-based. Rendered with `totalPages` when both are given. */
  page?: number
  totalPages?: number
  /** Short status text, for example "Saved" or "Rendering page 3". */
  status?: string
  fileName?: string
  /** Error text; rendered in the destructive colour with `role="alert"`. */
  error?: string
  /** Warning text; rendered in the warning colour as a status message. */
  warning?: string
  /** Show the loading spinner and default the status to `common.loading`. */
  busy?: boolean
  /**
   * Accessible name of the bar. Defaults to `common.chrome.statusBar`
   * ("Document status").
   */
  label?: string
  /** Extra classes merged on the root. */
  class?: string
  /** Optional v2 structured status items displayed on the left. */
  leftItems?: string[]
  /** Optional v2 status badge text. */
  statusBadge?: string
  /** Optional v2 status badge tone. */
  statusOk?: boolean
  /** Optional v2 segmented view mode options. */
  viewModes?: OfficeStatusViewMode[]
  /** Active v2 view mode id. */
  activeViewMode?: string
  /** Current zoom percentage for v2 zoom controls. */
  zoom?: number
  /** Custom zoom label (e.g. "Fit width" or "100%"). */
  zoomLabel?: string
  /** Minimum zoom percentage. */
  minZoom?: number
  /** Maximum zoom percentage. */
  maxZoom?: number
  /** Zoom step delta for minus/plus buttons. */
  zoomStep?: number
  /** Optional fit-width button label (emits `fit` when clicked). */
  fitLabel?: string
  /** Compact mobile layout with guaranteed non-clipping zoom controls. */
  isMobile?: boolean
  /** Show mobile navigation toggle button. */
  showNavToggle?: boolean
  /** Show mobile inspector toggle button. */
  showInspectorToggle?: boolean
  /** Accessible label for navigation toggle. */
  navLabel?: string
  /** Accessible label for inspector toggle. */
  inspectorLabel?: string
}

const props = withDefaults(defineProps<OfficeStatusBarProps>(), {
  page: undefined,
  totalPages: undefined,
  status: undefined,
  fileName: undefined,
  error: undefined,
  warning: undefined,
  busy: false,
  label: undefined,
  class: "",
  leftItems: undefined,
  statusBadge: undefined,
  statusOk: true,
  viewModes: undefined,
  activeViewMode: undefined,
  zoom: undefined,
  zoomLabel: undefined,
  minZoom: 30,
  maxZoom: 200,
  zoomStep: 10,
  fitLabel: undefined,
  isMobile: false,
  showNavToggle: true,
  showInspectorToggle: true,
  navLabel: undefined,
  inspectorLabel: undefined,
})

const emit = defineEmits<{
  "update:activeViewMode": [mode: string]
  "update:zoom": [value: number]
  fit: []
  "toggle-nav": []
  "toggle-inspector": []
}>()

const m = useOfficeUiMessages()
const resolvedNavLabel = computed(() => props.navLabel ?? m.value.common.chrome.navigation)
const resolvedInspectorLabel = computed(() => props.inspectorLabel ?? m.value.common.chrome.inspector)

const hasV2Layout = computed(
  () =>
    props.leftItems !== undefined ||
    props.statusBadge !== undefined ||
    (props.viewModes !== undefined && props.viewModes.length > 0) ||
    props.zoom !== undefined ||
    props.isMobile,
)

const classes = computed(() =>
  officeClass(
    "office-ui",
    "office-status-bar",
    hasV2Layout.value && "office-status-bar--v2",
    props.isMobile && "office-status-bar--mobile",
    (props.error || props.warning) && "office-status-bar--attention",
    props.class,
  ),
)

const pageLabel = computed(() => {
  if (typeof props.page !== "number" || typeof props.totalPages !== "number") {
    return ""
  }
  const current = Math.min(Math.max(props.page, 1), Math.max(props.totalPages, 1))
  if (props.isMobile && hasV2Layout.value) {
    return `${current}/${props.totalPages}`
  }
  return formatOfficeMessage(m.value.common.page.indicator, {
    current,
    total: props.totalPages,
  })
})

const statusText = computed(() => {
  if (props.status) return props.status
  if (props.busy) return m.value.common.loading
  return ""
})
const warningText = computed(
  () => `${m.value.common.chrome.warning}: ${props.warning ?? ""}`,
)
const errorText = computed(
  () => `${m.value.common.chrome.error}: ${props.error ?? ""}`,
)

function clampZoom(value: number): number {
  return Math.max(props.minZoom, Math.min(props.maxZoom, value))
}

function stepZoom(delta: number): void {
  if (typeof props.zoom !== "number") return
  emit("update:zoom", clampZoom(props.zoom + delta))
}

function onSliderInput(event: Event): void {
  const val = Number((event.target as HTMLInputElement).value)
  if (Number.isFinite(val)) emit("update:zoom", clampZoom(val))
}

function onFitClick(): void {
  emit("fit")
  if (typeof props.zoom === "number" && !props.fitLabel) {
    emit("update:zoom", 100)
  }
}
</script>

<template>
  <footer
    :class="classes"
    :aria-label="props.label ?? m.common.chrome.statusBar"
    data-slot="status-bar"
    data-testid="office-status-bar"
  >
    <div class="office-status-bar__group office-status-bar__start">
      <slot name="start">
        <template v-if="props.isMobile && hasV2Layout">
          <span
            v-if="props.leftItems?.[0]"
            class="office-status-bar__item office-status-bar__item--strong"
          >{{ props.leftItems[0] }}</span>
          <span
            v-else-if="pageLabel"
            class="office-status-bar__page office-status-bar__item--strong"
            data-slot="status-page"
            data-testid="office-status-bar-page"
          >{{ pageLabel }}</span>
          <button
            v-if="props.showNavToggle"
            type="button"
            class="office-status-bar__mob-btn"
            :aria-label="resolvedNavLabel"
            data-testid="office-status-bar-nav-toggle"
            @click="emit('toggle-nav')"
          >
            <OfficeIcon name="list-tree" :size="13" />
            <span>{{ resolvedNavLabel }}</span>
          </button>
          <button
            v-if="props.showInspectorToggle"
            type="button"
            class="office-status-bar__mob-btn"
            :aria-label="resolvedInspectorLabel"
            data-testid="office-status-bar-inspector-toggle"
            @click="emit('toggle-inspector')"
          >
            <OfficeIcon name="sliders" :size="13" />
            <span>{{ resolvedInspectorLabel }}</span>
          </button>
        </template>
        <template v-else>
          <span
            v-if="pageLabel"
            class="office-status-bar__page"
            data-slot="status-page"
            data-testid="office-status-bar-page"
          >{{ pageLabel }}</span>
          <span
            v-for="(item, index) in props.leftItems"
            :key="index"
            class="office-status-bar__item"
          >{{ item }}</span>
          <span
            v-if="props.statusBadge"
            class="office-status-bar__badge"
            :class="props.statusOk ? 'office-status-bar__badge--ok' : 'office-status-bar__badge--warn'"
            data-slot="status-badge"
          >
            <OfficeIcon :name="props.statusOk ? 'circle-check' : 'triangle-alert'" :size="12" />
            <span>{{ props.statusBadge }}</span>
          </span>
          <span
            v-if="statusText"
            class="office-status-bar__status"
            role="status"
            aria-live="polite"
            data-slot="status-text"
            data-testid="office-status-bar-status"
          >
            <OfficeSpinner v-if="props.busy" size="xs" :label="null" />
            <span>{{ statusText }}</span>
          </span>
          <span
            v-if="props.warning"
            class="office-status-bar__message office-status-bar__message--warning"
            role="status"
            :aria-label="warningText"
            data-slot="status-warning"
            data-testid="office-status-bar-warning"
          >
            <OfficeIcon name="triangle-alert" />
            <span class="office-status-bar__message-label">{{ m.common.chrome.warning }}</span>
            <span>{{ props.warning }}</span>
          </span>
          <span
            v-if="props.error"
            class="office-status-bar__message office-status-bar__message--error"
            role="alert"
            :aria-label="errorText"
            data-slot="status-error"
            data-testid="office-status-bar-error"
          >
            <OfficeIcon name="circle-x" />
            <span class="office-status-bar__message-label">{{ m.common.chrome.error }}</span>
            <span>{{ props.error }}</span>
          </span>
        </template>
      </slot>
    </div>
    <div class="office-status-bar__group office-status-bar__end">
      <slot name="end">
        <div
          v-if="!props.isMobile && props.viewModes && props.viewModes.length > 0"
          class="office-status-bar__view-switch"
          role="group"
          :aria-label="m.common.chrome.viewMode"
          data-slot="status-view-modes"
        >
          <button
            v-for="mode in props.viewModes"
            :key="mode.id"
            type="button"
            class="office-status-bar__view-btn"
            :class="{ 'office-status-bar__view-btn--active': mode.id === props.activeViewMode }"
            :title="mode.label"
            :aria-label="mode.label"
            :aria-pressed="mode.id === props.activeViewMode"
            @click="emit('update:activeViewMode', mode.id)"
          >
            <OfficeIcon :name="mode.icon" :size="13" />
          </button>
        </div>

        <div
          v-if="typeof props.zoom === 'number'"
          class="office-status-bar__zoom"
          data-slot="status-zoom"
        >
          <button
            type="button"
            class="office-status-bar__zoom-btn"
            :aria-label="m.common.zoom.out"
            :title="m.common.zoom.out"
            data-testid="office-status-bar-zoom-out"
            @click="stepZoom(-props.zoomStep)"
          >
            <OfficeIcon name="minus" :size="props.isMobile ? 13 : 12" />
          </button>
          <input
            v-if="!props.isMobile"
            type="range"
            class="office-status-bar__zoom-slider"
            :min="props.minZoom"
            :max="props.maxZoom"
            :step="props.zoomStep"
            :value="props.zoom"
            :aria-label="m.common.chrome.zoomSlider"
            data-testid="office-status-bar-zoom-slider"
            @input="onSliderInput"
          />
          <button
            type="button"
            class="office-status-bar__zoom-pct"
            :title="props.fitLabel ?? m.common.chrome.resetZoom"
            data-testid="office-status-bar-zoom-pct"
            @click="onFitClick"
          >{{ props.zoomLabel ?? `${props.zoom}%` }}</button>
          <button
            type="button"
            class="office-status-bar__zoom-btn"
            :aria-label="m.common.zoom.in"
            :title="m.common.zoom.in"
            data-testid="office-status-bar-zoom-in"
            @click="stepZoom(props.zoomStep)"
          >
            <OfficeIcon name="plus" :size="props.isMobile ? 13 : 12" />
          </button>
        </div>

        <span
          v-if="props.fileName"
          class="office-status-bar__file"
          :title="props.fileName"
          data-slot="status-file"
          data-testid="office-status-bar-file"
        >
          <span class="office-status-bar__file-label">{{ m.common.chrome.fileName }}</span>
          <span class="office-status-bar__file-name">{{ props.fileName }}</span>
        </span>
      </slot>
    </div>
  </footer>
</template>

<style>
.office-status-bar--v2 {
  flex: 0 0 30px;
  flex-wrap: nowrap;
  block-size: 30px;
  padding-block: 0;
  padding-inline: 12px;
  border-block-start: var(--office-hairline) solid var(--office-status-rule);
  background: var(--office-status-bg);
  font-size: var(--office-text-2xs);
  user-select: none;
}

.office-status-bar--v2 .office-status-bar__group {
  flex-wrap: nowrap;
}

.office-status-bar--v2 .office-status-bar__end {
  flex: 0 0 auto;
}

.office-status-bar--mobile {
  flex: 0 0 40px;
  block-size: 40px;
  padding-inline: 8px;
  gap: 4px;
}

.office-status-bar--mobile .office-status-bar__start {
  flex: 1 1 auto;
  min-inline-size: 0;
  overflow: hidden;
  gap: 4px;
}

.office-status-bar--mobile .office-status-bar__end {
  flex: 0 0 auto;
  gap: 2px;
}

.office-status-bar__item {
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
}

.office-status-bar__item--strong {
  max-inline-size: 56px;
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-micro);
  font-weight: 600;
  text-overflow: ellipsis;
}

.office-status-bar__mob-btn {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 3px;
  block-size: 26px;
  padding-inline: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
}

.office-status-bar--mobile .office-status-bar__mob-btn {
  padding-inline: 5px;
  gap: 3px;
  font-size: var(--office-text-micro);
}

.office-status-bar__badge {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 1px 7px;
  border-radius: var(--office-radius-full);
  font-size: var(--office-text-micro);
  font-weight: 600;
  white-space: nowrap;
}

.office-status-bar__badge--ok {
  background: color-mix(in oklab, var(--office-success) 18%, transparent);
  color: var(--office-success-foreground);
}

.office-status-bar__badge--warn {
  background: color-mix(in oklab, var(--office-warning) 18%, transparent);
  color: var(--office-warning-foreground);
}

.office-status-bar__view-switch {
  display: flex;
  align-items: center;
  gap: 2px;
  padding: 2px;
  border-radius: var(--office-radius-sm);
  background: color-mix(in oklab, var(--office-foreground) 5%, transparent);
}

.office-status-bar__view-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 24px;
  block-size: 20px;
  border: 0;
  border-radius: var(--office-radius-xs);
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
}

.office-status-bar__view-btn:hover {
  color: var(--office-foreground);
}

.office-status-bar__view-btn--active {
  background: var(--office-chrome-card);
  color: var(--office-app-accent);
  box-shadow: var(--office-shadow-xs);
}

.office-status-bar__zoom {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 3px;
}

.office-status-bar__zoom-btn {
  display: inline-flex;
  flex: 0 0 22px;
  align-items: center;
  justify-content: center;
  inline-size: 22px;
  block-size: 22px;
  border: 0;
  border-radius: var(--office-radius-xs);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
}

.office-status-bar__zoom-btn:hover {
  background: var(--office-chrome-card-hover);
}

.office-status-bar--mobile .office-status-bar__zoom {
  gap: 1px;
}

.office-status-bar--mobile .office-status-bar__zoom-btn {
  flex: 0 0 22px;
  inline-size: 22px;
  block-size: 22px;
}

.office-status-bar--mobile .office-status-bar__zoom-pct {
  min-inline-size: 32px;
  padding: 2px 3px;
  font-size: var(--office-text-micro);
}

.office-status-bar__zoom-slider {
  inline-size: 92px;
  block-size: 3px;
  border-radius: var(--office-radius-full);
  background: var(--office-zoom-track);
  cursor: pointer;
  appearance: none;
  outline: none;
}

.office-status-bar__zoom-slider::-webkit-slider-thumb {
  inline-size: 12px;
  block-size: 12px;
  border: 0;
  border-radius: var(--office-radius-full);
  background: var(--office-zoom-knob);
  box-shadow: var(--office-zoom-knob-shadow);
  appearance: none;
}

.office-status-bar__zoom-pct {
  flex: 0 0 auto;
  min-inline-size: 38px;
  padding: 2px 4px;
  border: 0;
  border-radius: var(--office-radius-xs);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  white-space: nowrap;
}

.office-status-bar__zoom-pct:hover {
  background: var(--office-chrome-card-hover);
}

.office-status-bar__mob-btn:focus-visible,
.office-status-bar__view-btn:focus-visible,
.office-status-bar__zoom-btn:focus-visible,
.office-status-bar__zoom-pct:focus-visible,
.office-status-bar__zoom-slider:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
</style>

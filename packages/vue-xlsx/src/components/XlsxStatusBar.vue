<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'" app="xlsx">
    <!--
      Layout source: Extend's status strip (`file-system.tsx`): a 28px
      `aria-live` footer with `border-t bg-muted/40 px-3 text-xs` and centred
      `gap-1` segments. The pinned XLSX viewer has no status bar of its own, so
      the spreadsheet keeps its address/stat semantics inside that strip.
    -->
    <OfficeStatusBar class="xlsx-status-bar" data-testid="xlsx-status-bar">
      <template #start>
        <span
          v-if="address"
          class="xlsx-status-bar__address"
          data-testid="xlsx-status-range"
          :title="m.xlsx.statusBar.range"
        >{{ address }}</span>
        <span
          v-else
          class="xlsx-status-bar__address xlsx-status-bar__address--empty"
          data-testid="xlsx-status-ready"
        >{{ m.xlsx.statusBar.ready }}</span>
        <span
          v-if="summary && summary.count > 0"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-count"
          :data-stat-value="summary.count"
        >{{ m.xlsx.statusBar.count }}: {{ summary.count }}</span>
        <span
          v-if="summary && summary.numericCount > 0 && summary.numericCount !== summary.count"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-numeric-count"
          :data-stat-value="summary.numericCount"
        >{{ m.xlsx.statusBar.numericalCount }}: {{ summary.numericCount }}</span>
        <span
          v-if="sumText"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-sum"
          :data-stat-value="sumText"
        >{{ m.xlsx.statusBar.sum }}: {{ sumText }}</span>
        <span
          v-if="averageText"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-average"
          :data-stat-value="averageText"
        >{{ m.xlsx.statusBar.average }}: {{ averageText }}</span>
        <span
          v-if="minText"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-min"
          :data-stat-value="minText"
        >{{ m.xlsx.statusBar.min }}: {{ minText }}</span>
        <span
          v-if="maxText"
          class="xlsx-status-bar__stat"
          data-testid="xlsx-status-max"
          :data-stat-value="maxText"
        >{{ m.xlsx.statusBar.max }}: {{ maxText }}</span>
        <span
          v-if="summary?.truncated"
          class="xlsx-status-bar__stat xlsx-status-bar__truncated"
          data-testid="xlsx-status-truncated"
          :title="truncatedTitle"
          :aria-label="truncatedTitle"
        >…</span>
        <span
          v-if="note"
          class="xlsx-status-bar__note"
          data-testid="xlsx-status-note"
        >{{ note }}</span>
        <span
          class="xlsx-status-bar__badge office-status-bar__badge office-status-bar__badge--ok"
          data-testid="xlsx-status-engine-badge"
        >
          <OfficeIcon name="circle-check" :size="12" />
          <span>{{ engineBadgeLabel }}</span>
        </span>
      </template>
      <template #end>
        <div
          class="xlsx-status-bar__view-switch"
          role="group"
          :aria-label="m.common.chrome.viewMode"
          data-testid="xlsx-status-view-modes"
        >
          <button
            v-for="mode in viewModes"
            :key="mode.id"
            type="button"
            class="xlsx-status-bar__view-btn"
            :class="{ 'xlsx-status-bar__view-btn--active': activeViewMode === mode.id }"
            :title="mode.label"
            :aria-label="mode.label"
            :aria-pressed="activeViewMode === mode.id"
            :data-testid="`xlsx-view-mode-${mode.id}`"
            @click="selectViewMode(mode.id)"
          >
            <OfficeIcon :name="mode.icon" :size="13" />
          </button>
        </div>
        <div
          v-if="hasZoomControl"
          class="xlsx-status-bar__zoom"
          role="group"
          :aria-label="m.common.zoom.level"
          data-testid="xlsx-status-zoom"
        >
          <button
            type="button"
            class="xlsx-status-bar__zoom-btn"
            data-testid="xlsx-status-zoom-out"
            :disabled="controller.canZoomOut === false"
            :aria-label="m.common.zoom.out"
            :title="m.common.zoom.out"
            @click="stepZoom(-10)"
          >
            <OfficeIcon name="minus" :size="12" />
          </button>
          <input
            type="range"
            class="xlsx-status-bar__zoom-slider"
            data-testid="xlsx-status-zoom-slider"
            min="50"
            max="200"
            step="5"
            :value="clampedSliderZoom"
            :aria-label="m.common.chrome.zoomSlider"
            @input="onZoomSliderInput"
          />
          <button
            type="button"
            class="xlsx-status-bar__zoom-btn"
            data-testid="xlsx-status-zoom-in"
            :disabled="controller.canZoomIn === false"
            :aria-label="m.common.zoom.in"
            :title="m.common.zoom.in"
            @click="stepZoom(10)"
          >
            <OfficeIcon name="plus" :size="12" />
          </button>
          <button
            type="button"
            class="xlsx-status-bar__zoom-label"
            data-testid="xlsx-status-zoom-toggle"
            :aria-label="m.common.zoom.level"
            :title="m.common.chrome.resetZoom"
            @click="resetZoom"
          >{{ zoomDisplayLabel }}</button>
        </div>
      </template>
    </OfficeStatusBar>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, ref } from "vue";
import { formatOfficeMessage } from "@arcships/office-interaction";
import type { XlsxViewerController } from "@arcships/xlsx-core";
import { OfficeIcon, OfficeStatusBar, OfficeThemeProvider, type OfficeIconName } from "@arcships/vue-ui";
import { useXlsxMessages } from "../i18n";
import { normalizeRange } from "../composables/selection";
import { useXlsxSelectionStats } from "../composables/selection-stats";
import { formatSelectionStatValue } from "./selection-status-format";

const props = defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
}>();

const m = useXlsxMessages();
const stats = useXlsxSelectionStats(() => props.controller);
const summary = computed(() => stats.summary.value);

const address = computed(() => props.controller.selectedRangeAddress ?? props.controller.activeCellAddress ?? "");

const sumText = computed(() => formatSelectionStatValue(
  summary.value?.sum,
  summary.value?.numberFormat,
  props.controller.locale,
));
const averageText = computed(() => formatSelectionStatValue(
  summary.value?.average,
  summary.value?.numberFormat,
  props.controller.locale,
));
const minText = computed(() => formatSelectionStatValue(
  summary.value?.min,
  summary.value?.numberFormat,
  props.controller.locale,
));
const maxText = computed(() => formatSelectionStatValue(
  summary.value?.max,
  summary.value?.numberFormat,
  props.controller.locale,
));

const truncatedTitle = computed(() => formatOfficeMessage(
  m.value.xlsx.statusBar.truncated,
  { count: stats.request.value?.maxCells ?? summary.value?.cellCount ?? 0 },
));

const note = computed(() => {
  const selection = props.controller.selection;
  if (!selection) return "";
  if (stats.filtered.value) return m.value.xlsx.statusBar.filtered;
  const range = normalizeRange(selection);
  const multiCell = range.start.row !== range.end.row || range.start.col !== range.end.col;
  return multiCell ? m.value.xlsx.statusBar.selected : "";
});

const engineBadgeLabel = computed(() => m.value.xlsx.refine.engineSynced);

type XlsxViewMode = "normal" | "break" | "page";
const localViewMode = ref<XlsxViewMode>("normal");
const activeViewMode = computed<XlsxViewMode>(() => {
  if (props.controller.isPrintPreviewOpen) return "page";
  if (props.controller.isPageBreakPreview) return "break";
  return localViewMode.value;
});
const viewModes = computed<Array<{ id: XlsxViewMode; label: string; icon: OfficeIconName }>>(() => [
  { id: "normal", label: m.value.xlsx.refine.viewNormal, icon: "layout-grid" },
  { id: "break", label: m.value.xlsx.refine.viewBreak, icon: "columns-2" },
  { id: "page", label: m.value.xlsx.refine.viewPage, icon: "file-text" },
]);

function selectViewMode(mode: XlsxViewMode): void {
  localViewMode.value = mode;
  if (mode === "page") {
    props.controller.setPageBreakPreview?.(false);
    props.controller.openPrintPreview?.();
  } else if (mode === "break") {
    if (props.controller.isPrintPreviewOpen) props.controller.closePrintPreview?.();
    props.controller.setPageBreakPreview?.(true);
  } else {
    if (props.controller.isPrintPreviewOpen) props.controller.closePrintPreview?.();
    props.controller.setPageBreakPreview?.(false);
  }
}

const hasZoomControl = computed(
  () => typeof props.controller.zoomScale === "number" && typeof props.controller.setZoomScale === "function",
);
const roundedZoom = computed(() => Math.round(props.controller.zoomScale ?? 100));
const clampedSliderZoom = computed(() => Math.max(50, Math.min(200, roundedZoom.value)));
const zoomDisplayLabel = computed(() => `${roundedZoom.value}%`);

function stepZoom(delta: number): void {
  if (!hasZoomControl.value) return;
  const next = Math.max(50, Math.min(200, roundedZoom.value + delta));
  props.controller.setZoomScale(next);
}

function onZoomSliderInput(event: Event): void {
  if (!hasZoomControl.value) return;
  const value = Number((event.target as HTMLInputElement).value);
  if (Number.isFinite(value)) props.controller.setZoomScale(Math.max(50, Math.min(200, value)));
}

function resetZoom(): void {
  if (!hasZoomControl.value) return;
  props.controller.setZoomScale(100);
}
</script>

<style scoped>
/*
 * Geometry and colour come from Extend's status strip; `OfficeStatusBar`
 * supplies the slots, `role` and aria wiring, and these rules map its shell
 * onto that strip (`h-7 px-3 justify-center gap-1 text-xs`).
 */
.xlsx-status-bar.office-status-bar {
  flex: 0 0 30px;
  justify-content: space-between;
  gap: 10px;
  block-size: 30px;
  min-block-size: 30px;
  padding: 0 12px;
  border-block-start: var(--office-hairline) solid var(--office-status-rule);
  background: var(--office-status-bg);
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
  line-height: 1;
}

/* Scrollable stats segment so narrow/mobile containers never truncate the
 * selection address (e.g. B2:D5) or aggregate figures. */
.xlsx-status-bar :deep(.office-status-bar__start) {
  flex: 1 1 auto;
  flex-wrap: nowrap;
  justify-content: flex-start;
  align-items: center;
  min-inline-size: 0;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
  white-space: nowrap;
  gap: 8px;
}

.xlsx-status-bar :deep(.office-status-bar__start)::-webkit-scrollbar {
  display: none;
}

.xlsx-status-bar :deep(.office-status-bar__end) {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 8px;
}

.xlsx-status-bar__badge {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 4px;
  padding: 2px 7px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-weight: 600;
  line-height: 1;
  white-space: nowrap;
}

.xlsx-status-bar__view-switch {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  padding: 2px;
  border-radius: var(--office-radius-sm);
  background: color-mix(in oklab, var(--office-foreground) 5%, transparent);
}

.xlsx-status-bar__view-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 24px;
  block-size: 20px;
  padding: 0;
  border: 0;
  border-radius: var(--office-radius-xs);
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
}

.xlsx-status-bar__view-btn:hover {
  color: var(--office-foreground);
}

.xlsx-status-bar__view-btn--active {
  background: var(--office-chrome-card);
  color: var(--office-app-accent);
  box-shadow: var(--office-shadow-xs);
}

.xlsx-status-bar__zoom {
  display: inline-flex;
  flex: none;
  align-items: center;
  gap: 4px;
}

.xlsx-status-bar__zoom-btn,
.xlsx-status-bar__zoom-label {
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  block-size: 22px;
  padding: 0 4px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  font-family: inherit;
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
  cursor: pointer;
}

.xlsx-status-bar__zoom-btn {
  inline-size: 22px;
  padding: 0;
}

.xlsx-status-bar__zoom-slider {
  inline-size: 92px;
  block-size: 3px;
  border-radius: var(--office-radius-full);
  background: var(--office-zoom-track);
  cursor: pointer;
  appearance: none;
  outline: none;
}

.xlsx-status-bar__zoom-slider::-webkit-slider-thumb {
  inline-size: 12px;
  block-size: 12px;
  border: 0;
  border-radius: var(--office-radius-full);
  background: var(--office-zoom-knob);
  box-shadow: var(--office-zoom-knob-shadow);
  appearance: none;
}

.xlsx-status-bar__zoom-label {
  min-inline-size: 40px;
  color: var(--office-foreground);
  font-weight: 600;
}

.xlsx-status-bar__zoom-btn:hover:not(:disabled),
.xlsx-status-bar__zoom-label:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.xlsx-status-bar__zoom-btn:disabled {
  cursor: default;
  opacity: 0.4;
}

@container xlsx-viewer (max-width: 720px) {
  .xlsx-status-bar__badge,
  .xlsx-status-bar__zoom-slider {
    display: none;
  }
}

@container xlsx-viewer (max-width: 560px) {
  .xlsx-status-bar__view-switch {
    display: none;
  }
}

/* The segments keep the reference's box model (default flex item, normal white
 * space) so they shrink the same way when the strip is narrower than the text. */
.xlsx-status-bar__address--empty {
  color: var(--office-muted-foreground);
}

.xlsx-status-bar__note {
  color: inherit;
}

.xlsx-status-bar__truncated {
  cursor: help;
}
</style>

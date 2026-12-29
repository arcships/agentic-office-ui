<template>
  <div
    v-if="hasPendingProposals"
    class="xlsx-proposal-overlay"
    data-testid="xlsx-proposal-overlay"
    :data-proposal-count="activeProposals.length"
    :style="layerStyle"
  >
    <div
      v-for="pane in panes"
      :key="pane.key"
      class="xlsx-proposal-overlay__pane"
      :data-grid-pane="pane.key"
      :style="pane.style"
    >
      <div
        v-for="item in pane.items"
        :key="item.key"
        class="xlsx-proposal-overlay__box"
        data-testid="xlsx-proposal-highlight"
        :data-proposal-id="item.proposal.id"
        :data-proposal-batch="item.proposal.batchId"
        :data-range="item.address"
        :style="item.style"
        @mouseenter="hoveredProposalId = item.proposal.id"
        @mouseleave="onBoxLeave(item.proposal.id)"
      >
        <div
          v-if="item.isPrimary"
          class="xlsx-proposal-overlay__card"
          :class="{ 'xlsx-proposal-overlay__card--expanded': hoveredProposalId === item.proposal.id }"
          data-testid="xlsx-proposal-tooltip"
          :data-proposal-id="item.proposal.id"
          role="region"
          :aria-label="item.proposal.summary"
        >
          <div class="xlsx-proposal-overlay__summary">
            <span class="xlsx-proposal-overlay__badge">{{ item.address }}</span>
            <span class="xlsx-proposal-overlay__title">{{ item.proposal.summary }}</span>
          </div>
          <div
            v-if="item.proposal.beforePreview || item.proposal.afterPreview"
            class="xlsx-proposal-overlay__diff"
          >
            <span
              v-if="item.proposal.beforePreview"
              class="xlsx-proposal-overlay__before"
              data-testid="xlsx-proposal-before"
            >
              {{ item.proposal.beforePreview }}
            </span>
            <span class="xlsx-proposal-overlay__arrow" aria-hidden="true">→</span>
            <span
              v-if="item.proposal.afterPreview"
              class="xlsx-proposal-overlay__after"
              data-testid="xlsx-proposal-after"
            >
              {{ item.proposal.afterPreview }}
            </span>
          </div>
          <div class="xlsx-proposal-overlay__actions">
            <button
              type="button"
              class="xlsx-proposal-overlay__btn xlsx-proposal-overlay__btn--accept"
              data-testid="xlsx-proposal-accept"
              :aria-label="formatOfficeMessage(m.xlsx.proposal.acceptAria, { summary: item.proposal.summary })"
              @click.stop="onAccept(item.proposal.id)"
            >
              {{ m.xlsx.proposal.accept }}
            </button>
            <button
              type="button"
              class="xlsx-proposal-overlay__btn xlsx-proposal-overlay__btn--reject"
              data-testid="xlsx-proposal-reject"
              :aria-label="formatOfficeMessage(m.xlsx.proposal.rejectAria, { summary: item.proposal.summary })"
              @click.stop="onReject(item.proposal.id)"
            >
              {{ m.xlsx.proposal.reject }}
            </button>
          </div>
        </div>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, ref, type CSSProperties } from "vue";
import { formatOfficeMessage } from "@arcships/office-interaction";
import {
  parseA1RangeReference,
  rangeToA1,
  type OfficeEditProposal,
  type XlsxCellRange,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import { useXlsxMessages } from "../i18n";
import { gridBodyLayerStyle } from "./grid-metrics";
import {
  createRangeHighlightLayout,
  type RangeHighlightSegment,
} from "./range-highlight-geometry";

const props = defineProps<{
  controller: XlsxViewerController;
  proposals: readonly OfficeEditProposal[];
  scrollLeft?: number;
  scrollTop?: number;
  viewportWidth?: number;
  viewportHeight?: number;
}>();

const emit = defineEmits<{
  accept: [proposalId: string];
  reject: [proposalId: string];
}>();

const hoveredProposalId = ref<string | null>(null);
const m = useXlsxMessages();
const layerStyle = gridBodyLayerStyle;

function extractProposalRange(proposal: OfficeEditProposal): XlsxCellRange | null {
  const metaRange = proposal.metadata?.range as XlsxCellRange | undefined;
  if (metaRange && metaRange.start && metaRange.end) {
    return metaRange;
  }
  const locator = proposal.target?.locator;
  if (locator?.type === "format" && locator.format === "xlsx") {
    const value = locator.value;
    if (value.kind === "range" && typeof value.a1 === "string") {
      return parseA1RangeReference(value.a1);
    }
  }
  return null;
}

function extractProposalSheetIndex(proposal: OfficeEditProposal): number | null {
  const metaIndex = proposal.metadata?.sheetIndex;
  if (typeof metaIndex === "number" && Number.isInteger(metaIndex)) {
    return metaIndex;
  }
  const locator = proposal.target?.locator;
  if (locator?.type === "format" && locator.format === "xlsx") {
    const value = locator.value;
    if ("sheet" in value && typeof value.sheet?.index === "number") {
      const idx = props.controller.sheets.findIndex(
        (sheet) => sheet.workbookSheetIndex === value.sheet.index,
      );
      return idx >= 0 ? idx : value.sheet.index;
    }
  }
  return null;
}

const activeProposals = computed(() => {
  const activeSheetIndex = props.controller.activeSheetIndex;
  return props.proposals.filter((proposal) => {
    if (proposal.status !== "pending") return false;
    const sheetIndex = extractProposalSheetIndex(proposal);
    if (sheetIndex !== null && sheetIndex !== activeSheetIndex) return false;
    return extractProposalRange(proposal) !== null;
  });
});

const hasPendingProposals = computed(() => activeProposals.value.length > 0);

const layout = computed(() => createRangeHighlightLayout(
  props.controller.activeSheet,
  props.controller.zoomScale,
  props.scrollLeft ?? 0,
  props.scrollTop ?? 0,
));

interface ProposalOverlayItem extends RangeHighlightSegment {
  address: string;
  isPrimary: boolean;
  key: string;
  proposal: OfficeEditProposal;
  style: CSSProperties;
}

const items = computed<ProposalOverlayItem[]>(() => {
  const viewport = (props.viewportWidth ?? 0) > 0 && (props.viewportHeight ?? 0) > 0
    ? { height: props.viewportHeight ?? 0, width: props.viewportWidth ?? 0 }
    : undefined;

  return activeProposals.value.flatMap((proposal) => {
    const range = extractProposalRange(proposal);
    if (!range) return [];
    const segments = layout.value.resolve(range, viewport);
    const address = rangeToA1(range);
    return segments.map((segment, segIdx) => ({
      ...segment,
      address,
      isPrimary: segIdx === 0,
      key: `${proposal.id}:${segment.pane}:${segIdx}`,
      proposal,
      style: {
        height: `${segment.rect.height}px`,
        left: `${segment.rect.left}px`,
        top: `${segment.rect.top}px`,
        width: `${segment.rect.width}px`,
      },
    }));
  });
});

const panes = computed(() => layout.value.panes.map((pane) => ({
  ...pane,
  items: items.value.filter((item) => item.pane === pane.key),
})));

function onBoxLeave(proposalId: string) {
  if (hoveredProposalId.value === proposalId) {
    hoveredProposalId.value = null;
  }
}

function onAccept(proposalId: string) {
  emit("accept", proposalId);
}

function onReject(proposalId: string) {
  emit("reject", proposalId);
}
</script>

<style scoped>
.xlsx-proposal-overlay {
  isolation: isolate;
  pointer-events: none;
  position: absolute;
  z-index: 3;
}

.xlsx-proposal-overlay__pane {
  overflow: visible;
  pointer-events: none;
  position: absolute;
}

.xlsx-proposal-overlay__box {
  background-color: color-mix(in oklab, var(--office-info) 12%, transparent);
  border: 2px dashed var(--office-info);
  border-radius: var(--office-radius-sm);
  box-sizing: border-box;
  pointer-events: auto;
  position: absolute;
}

.xlsx-proposal-overlay__card {
  background-color: var(--office-panel-surface);
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  box-shadow: var(--office-shadow-pop);
  color: var(--office-popover-foreground);
  display: flex;
  flex-direction: column;
  font-family: var(--office-font-sans);
  font-size: var(--office-text-xs);
  gap: 0.25rem;
  left: 0;
  line-height: var(--office-leading-xs);
  max-width: 18rem;
  min-width: 12rem;
  padding: 0.375rem 0.5rem;
  pointer-events: auto;
  position: absolute;
  top: calc(100% + 0.25rem);
  z-index: 4;
}

.xlsx-proposal-overlay__summary {
  align-items: center;
  display: flex;
  gap: 0.375rem;
}

.xlsx-proposal-overlay__badge {
  background-color: color-mix(in oklab, var(--office-info) 15%, transparent);
  border-radius: var(--office-radius-sm);
  color: var(--office-info-foreground);
  font-family: var(--office-font-mono);
  font-weight: 600;
  padding: 0.0625rem 0.25rem;
  white-space: nowrap;
}

.xlsx-proposal-overlay__title {
  font-weight: 500;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-proposal-overlay__diff {
  align-items: center;
  background-color: var(--office-muted);
  border-radius: var(--office-radius-sm);
  display: flex;
  flex-wrap: wrap;
  font-family: var(--office-font-mono);
  gap: 0.25rem;
  padding: 0.25rem 0.375rem;
}

.xlsx-proposal-overlay__before {
  color: var(--office-destructive-foreground);
  text-decoration: line-through;
}

.xlsx-proposal-overlay__arrow {
  color: var(--office-muted-foreground);
}

.xlsx-proposal-overlay__after {
  color: var(--office-success-foreground);
  font-weight: 600;
}

.xlsx-proposal-overlay__actions {
  display: flex;
  gap: 0.25rem;
  justify-content: flex-end;
}

.xlsx-proposal-overlay__btn {
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  cursor: pointer;
  font-family: var(--office-font-sans);
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: var(--office-leading-xs);
  padding: 0.125rem 0.5rem;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.xlsx-proposal-overlay__btn--accept {
  background-color: var(--office-success);
  border-color: var(--office-success);
  color: var(--office-primary-foreground);
}

.xlsx-proposal-overlay__btn--reject {
  background-color: var(--office-destructive-contrast);
  border-color: var(--office-destructive-contrast);
  color: var(--office-destructive-contrast-foreground);
}
</style>

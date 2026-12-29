<template>
  <OfficeInspectorPane
    class="xlsx-inspector"
    :presentation="presentation"
    :active-tab="activeTab"
    :scope-label="scopeLabel"
    :tabs="inspectorTabs"
    :title="m.common.chrome.inspector"
    :close-label="m.common.chrome.closeInspector"
    @update:active-tab="onTabChange"
    @close="emit('close')"
  >
    <template v-if="activeTab === 'format'">
      <!-- Card 1: Number Format -->
      <section class="xlsx-inspector__card-panel" data-testid="xlsx-inspector-number-card">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.ribbon.numberFormat }}</h3>
          <button
            type="button"
            class="xlsx-inspector__text-link"
            data-testid="xlsx-inspector-number-more"
            :disabled="controlsDisabled"
            @click="emit('authoring', 'numberFormat')"
          >
            {{ moreLabel }}
          </button>
        </div>
        <div class="xlsx-inspector__grid-2">
          <button
            v-for="item in quickNumberFormatButtons"
            :key="item.key"
            type="button"
            class="xlsx-inspector__seg"
            :class="{ 'xlsx-inspector__seg--active': numberFormatValue === item.key }"
            :disabled="controlsDisabled"
            :data-testid="`xlsx-inspector-numfmt-${item.key}`"
            @click="applyNumberFormat(item.key)"
          >
            {{ item.label }}
          </button>
        </div>
        <select
          class="office-ui xlsx-inspector__select"
          :value="numberFormatValue"
          :aria-label="m.xlsx.ribbon.numberFormat"
          data-testid="xlsx-inspector-numfmt-select"
          :disabled="controlsDisabled"
          @change="onNumberFormatSelect"
        >
          <option v-for="item in allNumberFormatOptions" :key="item.key" :value="item.key">
            {{ item.label }}
          </option>
        </select>
      </section>

      <!-- Card 2: Font & Alignment -->
      <section class="xlsx-inspector__card-panel" data-testid="xlsx-inspector-font-card">
        <h3 class="xlsx-inspector__title">{{ fontAndAlignLabel }}</h3>
        <div class="xlsx-inspector__font-selects">
          <select
            class="office-ui xlsx-inspector__select xlsx-inspector__font-family"
            :value="fontFamilyValue"
            :aria-label="m.xlsx.ribbon.fontFamily"
            :disabled="controlsDisabled"
            @change="onFontFamilySelect"
          >
            <option value="Calibri">Calibri</option>
            <option value="Aptos">Aptos</option>
            <option value="Arial">Arial</option>
            <option value="Georgia">Georgia</option>
            <option value="Times New Roman">Times New Roman</option>
            <option value="Courier New">Courier New</option>
          </select>
          <select
            class="office-ui xlsx-inspector__select xlsx-inspector__font-size"
            :value="fontSizeValue"
            :aria-label="m.xlsx.ribbon.fontSize"
            data-testid="xlsx-inspector-font-size"
            :disabled="controlsDisabled"
            @change="onFontSizeSelect"
          >
            <option v-if="!fontSizes.includes(fontSizeValue)" :value="fontSizeValue">{{ fontSizeValue }}</option>
            <option v-for="size in fontSizes" :key="size" :value="size">{{ size }}</option>
          </select>
        </div>
        <div class="xlsx-inspector__row">
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': fontState.bold }"
            :aria-pressed="fontState.bold"
            :aria-label="m.xlsx.ribbon.bold"
            :title="m.xlsx.ribbon.bold"
            :disabled="controlsDisabled"
            @click="applyFont({ bold: !fontState.bold })"
          >
            <OfficeIcon name="bold" :size="14" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': fontState.italic }"
            :aria-pressed="fontState.italic"
            :aria-label="m.xlsx.ribbon.italic"
            :title="m.xlsx.ribbon.italic"
            :disabled="controlsDisabled"
            @click="applyFont({ italic: !fontState.italic })"
          >
            <OfficeIcon name="italic" :size="14" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': fontState.underline }"
            :aria-pressed="fontState.underline"
            :aria-label="m.xlsx.ribbon.underline"
            :title="m.xlsx.ribbon.underline"
            :disabled="controlsDisabled"
            @click="applyFont({ underline: fontState.underline ? 'none' : 'single' })"
          >
            <OfficeIcon name="underline" :size="14" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': fontState.strikethrough }"
            :aria-pressed="fontState.strikethrough"
            :aria-label="m.xlsx.ribbon.strikethrough"
            :title="m.xlsx.ribbon.strikethrough"
            :disabled="controlsDisabled"
            @click="applyFont({ strikethrough: !fontState.strikethrough })"
          >
            <OfficeIcon name="strikethrough" :size="14" />
          </button>
        </div>
        <div class="xlsx-inspector__color-row">
          <label class="xlsx-inspector__color" :title="m.xlsx.ribbon.textColor">
            <OfficeIcon name="baseline" :size="14" />
            <i class="xlsx-inspector__swatch" :style="{ backgroundColor: textColor }" />
            <input
              v-model="textColor"
              type="color"
              :aria-label="m.xlsx.ribbon.textColor"
              :disabled="controlsDisabled"
              @change="applyTextColor"
            />
          </label>
          <label class="xlsx-inspector__color" :title="m.xlsx.ribbon.fillColor">
            <OfficeIcon name="paint-bucket" :size="14" />
            <i class="xlsx-inspector__swatch" :style="{ backgroundColor: fillColor }" />
            <input
              v-model="fillColor"
              type="color"
              :aria-label="m.xlsx.ribbon.fillColor"
              :disabled="controlsDisabled"
              @change="applyFillColor"
            />
          </label>
          <button
            type="button"
            class="xlsx-inspector__icon-btn xlsx-inspector__icon-btn--compact"
            :aria-label="m.xlsx.ribbon.noFill"
            :title="m.xlsx.ribbon.noFill"
            :disabled="controlsDisabled"
            @click="applyStyle({ fill: { fillType: 'none' } })"
          >
            <OfficeIcon name="droplet-off" :size="14" />
          </button>
        </div>
        <div class="xlsx-inspector__row">
          <button
            v-for="item in hAlignButtons"
            :key="item.value"
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': alignmentState.horizontal === item.value }"
            :aria-pressed="alignmentState.horizontal === item.value"
            :aria-label="item.label"
            :title="item.label"
            :disabled="controlsDisabled"
            @click="applyAlignment({ horizontal: item.value })"
          >
            <OfficeIcon :name="item.icon" :size="14" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': alignmentState.wrapText }"
            :aria-pressed="alignmentState.wrapText"
            :aria-label="m.xlsx.ribbon.wrapText"
            :title="m.xlsx.ribbon.wrapText"
            :disabled="controlsDisabled"
            @click="applyAlignment({ wrapText: !alignmentState.wrapText })"
          >
            <OfficeIcon name="wrap-text" :size="14" />
          </button>
        </div>
        <div class="xlsx-inspector__row">
          <button
            v-for="item in vAlignButtons"
            :key="item.value"
            type="button"
            class="xlsx-inspector__icon-btn"
            :class="{ 'xlsx-inspector__icon-btn--active': alignmentState.vertical === item.value }"
            :aria-pressed="alignmentState.vertical === item.value"
            :aria-label="item.label"
            :title="item.label"
            :disabled="controlsDisabled"
            @click="applyAlignment({ vertical: item.value })"
          >
            <OfficeIcon :name="item.icon" :size="14" />
          </button>
        </div>
      </section>

      <!-- Card 3: Cell Structure (5-icon row + borders) -->
      <section class="xlsx-inspector__card-panel" data-testid="xlsx-inspector-structure-card">
        <h3 class="xlsx-inspector__title">{{ cellStructureLabel }}</h3>
        <div class="xlsx-inspector__row">
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :title="m.xlsx.ribbon.insertRowBelow"
            :aria-label="m.xlsx.ribbon.insertRowBelow"
            data-testid="xlsx-inspector-insert-row"
            :disabled="controlsDisabled || !hasActiveCell"
            @click="insertRow('below')"
          >
            <OfficeIcon name="row-insert-below" :size="15" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :title="m.xlsx.ribbon.deleteRow"
            :aria-label="m.xlsx.ribbon.deleteRow"
            data-testid="xlsx-inspector-delete-row"
            :disabled="controlsDisabled || !hasActiveCell"
            @click="deleteRow"
          >
            <OfficeIcon name="row-delete" :size="15" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :title="m.xlsx.ribbon.insertColumnRight"
            :aria-label="m.xlsx.ribbon.insertColumnRight"
            data-testid="xlsx-inspector-insert-col"
            :disabled="controlsDisabled || !hasActiveCell"
            @click="insertColumn('right')"
          >
            <OfficeIcon name="column-insert" :size="15" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :title="m.xlsx.ribbon.deleteColumn"
            :aria-label="m.xlsx.ribbon.deleteColumn"
            data-testid="xlsx-inspector-delete-col"
            :disabled="controlsDisabled || !hasActiveCell"
            @click="deleteColumn"
          >
            <OfficeIcon name="column-delete" :size="15" />
          </button>
          <button
            type="button"
            class="xlsx-inspector__icon-btn"
            :title="m.xlsx.ribbon.mergeAndCenter"
            :aria-label="m.xlsx.ribbon.mergeAndCenter"
            data-testid="xlsx-inspector-merge"
            :disabled="controlsDisabled || !hasSelection"
            @click="controller.mergeAndCenterSelection?.()"
          >
            <OfficeIcon name="merge-cells" :size="15" />
          </button>
        </div>
        <div class="xlsx-inspector__grid-3">
          <button
            v-for="preset in borderGridPresets"
            :key="preset.preset"
            type="button"
            class="xlsx-inspector__border-btn"
            :title="preset.label"
            :aria-label="preset.label"
            :disabled="controlsDisabled"
            @click="applyBorders(preset.preset)"
          >
            <OfficeIcon :name="preset.icon" :size="15" />
          </button>
        </div>
      </section>

      <!-- Card 4: Conditional Formatting -->
      <section class="xlsx-inspector__card-panel" data-testid="xlsx-inspector-conditional-card">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.authoring.conditional.title }}</h3>
          <button
            type="button"
            class="xlsx-inspector__mini-btn"
            data-testid="xlsx-inspector-conditional-add"
            :disabled="controlsDisabled || !hasSelection"
            :aria-label="addRuleLabel"
            :title="addRuleLabel"
            @click="emit('authoring', 'conditional')"
          >
            <OfficeIcon name="plus" :size="13" />
          </button>
        </div>
        <div v-if="conditionalRules.length === 0" class="xlsx-inspector__empty">
          {{ m.xlsx.authoring.conditional.empty }}
        </div>
        <button
          v-for="(rule, index) in conditionalRules"
          :key="`cf-${index}-${rule.kind}`"
          type="button"
          class="xlsx-inspector__cf-item"
          data-testid="xlsx-inspector-conditional-rule"
          @click="emit('authoring', 'conditional')"
        >
          <i class="xlsx-inspector__cf-dot" :style="{ backgroundColor: cfSwatchColor(rule.kind) }" />
          <span class="xlsx-inspector__cf-label">{{ cfSummary(rule) }}</span>
        </button>
      </section>
    </template>

    <template v-else>
      <section class="xlsx-inspector__card-panel">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.authoring.comment.title }} ({{ comments.length }})</h3>
          <button
            type="button"
            class="xlsx-inspector__mini-btn"
            :disabled="controlsDisabled || !hasActiveCell"
            :aria-label="m.xlsx.authoring.comment.title"
            @click="emit('authoring', 'comment')"
          >
            <OfficeIcon name="plus" :size="13" />
          </button>
        </div>
        <div v-if="comments.length === 0" class="xlsx-inspector__empty">
          {{ m.xlsx.statusBar.ready }}
        </div>
        <button
          v-for="(comment, index) in comments"
          :key="`comment-${comment.cell.row}-${comment.cell.col}-${index}`"
          type="button"
          class="xlsx-inspector__card"
          data-testid="xlsx-inspector-comment"
          @click="jumpToCell(comment.cell)"
        >
          <span class="xlsx-inspector__card-head">
            <strong>{{ comment.author || m.xlsx.authoring.comment.author }}</strong>
            <span class="xlsx-inspector__tag">{{ formatCellAddress(comment.cell) }}</span>
          </span>
          <span class="xlsx-inspector__card-body">{{ comment.text }}</span>
        </button>
      </section>

      <section class="xlsx-inspector__card-panel">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.authoring.chart.title }} ({{ charts.length }})</h3>
          <button
            type="button"
            class="xlsx-inspector__mini-btn"
            :disabled="controlsDisabled"
            :aria-label="m.xlsx.authoring.chart.title"
            @click="emit('authoring', 'chart', { mode: 'insert' })"
          >
            <OfficeIcon name="plus" :size="13" />
          </button>
        </div>
        <div
          v-for="chart in charts"
          :key="chart.id"
          class="xlsx-inspector__card xlsx-inspector__card--chart"
          data-testid="xlsx-inspector-chart"
        >
          <button
            type="button"
            class="xlsx-inspector__card-main"
            @click="selectChart(chart.id)"
          >
            <span class="xlsx-inspector__card-head">
              <strong>{{ chart.title || m.xlsx.chart.ariaLabel }}</strong>
              <span class="xlsx-inspector__tag">{{ chart.chartType }}</span>
            </span>
          </button>
          <div class="xlsx-inspector__card-actions">
            <button
              type="button"
              class="xlsx-inspector__mini-btn"
              data-testid="xlsx-inspector-chart-edit"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.authoring.chart.editMode"
              :title="m.xlsx.authoring.chart.editMode"
              @click="editChart(chart.id)"
            >
              <OfficeIcon name="pencil" :size="12" />
            </button>
            <button
              type="button"
              class="xlsx-inspector__mini-btn xlsx-inspector__mini-btn--danger"
              data-testid="xlsx-inspector-chart-delete"
              :disabled="controlsDisabled"
              :aria-label="m.xlsx.authoring.chart.delete"
              :title="m.xlsx.authoring.chart.delete"
              @click="deleteChart(chart.id)"
            >
              <OfficeIcon name="trash" :size="12" />
            </button>
          </div>
        </div>
      </section>

      <section class="xlsx-inspector__card-panel">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.authoring.table.title }} ({{ tables.length }})</h3>
          <button
            type="button"
            class="xlsx-inspector__mini-btn"
            :disabled="controlsDisabled || !hasSelection"
            :aria-label="m.xlsx.authoring.table.title"
            @click="emit('authoring', 'table')"
          >
            <OfficeIcon name="plus" :size="13" />
          </button>
        </div>
        <button
          v-for="table in tables"
          :key="table.name"
          type="button"
          class="xlsx-inspector__card"
          data-testid="xlsx-inspector-table"
          @click="jumpToRangeString(table.reference)"
        >
          <span class="xlsx-inspector__card-head">
            <strong>{{ table.name }}</strong>
            <span class="xlsx-inspector__tag">{{ table.reference }}</span>
          </span>
        </button>
      </section>

      <section class="xlsx-inspector__card-panel">
        <div class="xlsx-inspector__sec-head">
          <h3 class="xlsx-inspector__title">{{ m.xlsx.authoring.names.title }} ({{ definedNames.length }})</h3>
          <button
            type="button"
            class="xlsx-inspector__mini-btn"
            :disabled="controlsDisabled"
            :aria-label="m.xlsx.authoring.names.title"
            @click="emit('authoring', 'names')"
          >
            <OfficeIcon name="plus" :size="13" />
          </button>
        </div>
        <button
          v-for="entry in definedNames"
          :key="`${entry.scope}:${entry.sheetName ?? ''}:${entry.name}`"
          type="button"
          class="xlsx-inspector__card"
          data-testid="xlsx-inspector-name"
          @click="jumpToDefinedName(entry)"
        >
          <span class="xlsx-inspector__card-head">
            <strong>{{ entry.name }}</strong>
            <span class="xlsx-inspector__tag">{{ entry.range }}</span>
          </span>
        </button>
      </section>
    </template>
  </OfficeInspectorPane>
</template>

<script setup lang="ts">
import { computed, ref, watch } from "vue";
import {
  resolveWorkbookColor,
  resolveWorkbookFillStyle,
  type XlsxBorderPreset,
  type XlsxCellAddress,
  type XlsxCellAlignmentInput,
  type XlsxCellFontStyleInput,
  type XlsxCellStyleInput,
  type XlsxConditionalFormatRule,
  type XlsxDefinedName,
  type XlsxResolvedCellStyle,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import {
  OfficeIcon,
  OfficeInspectorPane,
  type OfficeIconName,
  type OfficeInspectorPresentation,
  type OfficeInspectorTab,
} from "@arcships/vue-ui";
import { classifyNumberFormat } from "../composables/cell-input";
import { resolveNamedRangeTarget } from "../composables/formula-reference-highlight";
import { columnLabel, parseA1RangeReference } from "../composables/selection";
import { formatOfficeMessage } from "@arcships/office-interaction";
import { useXlsxMessages } from "../i18n";
import type { XlsxAuthoringDialogKind, XlsxAuthoringDialogOptions } from "./authoring-dialog";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  presentation?: OfficeInspectorPresentation;
  activeTab?: "format" | "objects";
  readOnly?: boolean;
}>(), {
  presentation: "docked",
  activeTab: "format",
  readOnly: false,
});

const emit = defineEmits<{
  "update:activeTab": [tab: "format" | "objects"];
  close: [];
  authoring: [kind: XlsxAuthoringDialogKind, options?: XlsxAuthoringDialogOptions];
}>();

const m = useXlsxMessages();

const fontSizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48];
const textColor = ref("#18181b");
const fillColor = ref("#fff2cc");

const hasWorkbook = computed(() => props.controller.tabs.length > 0);
const hasActiveCell = computed(() => Boolean(props.controller.activeCell));
const hasSelection = computed(() => Boolean(props.controller.selection));
const controlsDisabled = computed(
  () => props.readOnly || props.controller.isEditingLocked === true || !hasWorkbook.value,
);

const comments = computed(() => {
  void props.controller.revision;
  return props.controller.activeSheet?.comments ?? [];
});
const charts = computed(() => {
  void props.controller.revision;
  return props.controller.charts ?? [];
});
const tables = computed(() => {
  void props.controller.revision;
  return props.controller.tables ?? [];
});
const definedNames = computed<XlsxDefinedName[]>(() => {
  void props.controller.revision;
  return props.controller.definedNames ?? [];
});
const conditionalRules = computed<XlsxConditionalFormatRule[]>(() => {
  void props.controller.revision;
  return (props.controller.getConditionalFormatRules?.() ?? []) as XlsxConditionalFormatRule[];
});

const objectCount = computed(
  () => comments.value.length + charts.value.length + tables.value.length + definedNames.value.length,
);

const inspectorTabs = computed<OfficeInspectorTab[]>(() => [
  { id: "format", label: m.value.xlsx.refine.inspectorFormatTab, icon: "sliders" },
  {
    id: "objects",
    label: m.value.xlsx.refine.inspectorObjectsTab,
    icon: "message-square",
    badge: objectCount.value > 0 ? objectCount.value : undefined,
  },
]);

const fontAndAlignLabel = computed(() => m.value.xlsx.refine.fontAndAlign);
const cellStructureLabel = computed(() => m.value.xlsx.refine.cellStructure);
const moreLabel = computed(() => m.value.xlsx.refine.more);
const addRuleLabel = computed(() => m.value.xlsx.refine.addRule);

const scopeLabel = computed(() => {
  const file = props.controller.displayFileName || "";
  const range = props.controller.selectedRangeAddress ?? props.controller.activeCellAddress ?? "";
  if (file && range) {
    const isRange = range.includes(":");
    const target = formatOfficeMessage(
      isRange ? m.value.xlsx.refine.scopeRange : m.value.xlsx.refine.scopeCell,
      { range },
    );
    return `${file} · ${target}`;
  }
  return file || range;
});

function onTabChange(tabId: string): void {
  emit("update:activeTab", tabId === "objects" ? "objects" : "format");
}

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" ? value as Record<string, unknown> : {};
}

const activeCellStyle = computed<XlsxResolvedCellStyle>(() => {
  void props.controller.revision;
  const cell = props.controller.activeCell;
  const sheet = props.controller.activeSheet;
  if (!cell || !sheet) return {};
  if (!props.controller.isWorkerBacked) {
    const worksheet = props.controller.getActiveWorksheet?.();
    if (worksheet) {
      try {
        const style = worksheet.getCellStyleAt(cell.row, cell.col) as XlsxResolvedCellStyle | null | undefined;
        if (style) return style;
      } catch {
        // Row/column style fallback below.
      } finally {
        worksheet.free?.();
      }
    }
  }
  const rowStyleId = sheet.rowStyleIds[cell.row];
  const columnStyleId = sheet.colStyleIds[cell.col];
  return sheet.styleById[rowStyleId ?? columnStyleId ?? -1] ?? {};
});

const activeFont = computed(() => asRecord(activeCellStyle.value.font));
const activeAlignment = computed(() => asRecord(activeCellStyle.value.alignment));
const fontFamilyValue = computed(() =>
  typeof activeFont.value.name === "string" && activeFont.value.name.trim()
    ? activeFont.value.name
    : "Calibri",
);
const fontSizeValue = computed(() =>
  typeof activeFont.value.size === "number" && Number.isFinite(activeFont.value.size)
    ? activeFont.value.size
    : 11,
);
const fontState = computed(() => ({
  bold: activeFont.value.bold === true,
  italic: activeFont.value.italic === true,
  underline: Boolean(activeFont.value.underline && activeFont.value.underline !== "none"),
  strikethrough: activeFont.value.strikethrough === true,
}));
const alignmentState = computed(() => ({
  horizontal: typeof activeAlignment.value.horizontal === "string" ? activeAlignment.value.horizontal : "general",
  vertical: typeof activeAlignment.value.vertical === "string" ? activeAlignment.value.vertical : "bottom",
  wrapText: activeAlignment.value.wrapText === true,
}));

const numberFormatValue = computed(() => {
  switch (classifyNumberFormat(asRecord(activeCellStyle.value.numberFormat))) {
    case "percent": return "percent";
    case "currency": return "currency";
    case "date":
    case "time": return "date";
    case "text": return "text";
    case "general": return "general";
    default: return "number";
  }
});

const selectedTextColor = computed(() => resolveWorkbookColor(
  asRecord(activeFont.value.color),
  props.controller.activeSheet?.themePalette,
) ?? "#18181b");
const selectedFillColor = computed(() => resolveWorkbookFillStyle(
  asRecord(activeCellStyle.value.fill),
  props.controller.activeSheet?.themePalette,
).backgroundColor ?? "#ffffff");

watch(selectedTextColor, (v) => { textColor.value = v; }, { immediate: true });
watch(selectedFillColor, (v) => { fillColor.value = v; }, { immediate: true });

const numberFormats = {
  general: { numberFormat: { formatType: "general" as const } },
  number: { numberFormat: { formatType: "custom" as const, formatString: "#,##0.00" } },
  currency: { numberFormat: { formatType: "custom" as const, formatString: "$#,##0.00" } },
  percent: { numberFormat: { formatType: "custom" as const, formatString: "0.00%" } },
  date: { numberFormat: { formatType: "custom" as const, formatString: "m/d/yyyy" } },
  text: { numberFormat: { formatType: "custom" as const, formatString: "@" } },
};

const quickNumberFormatButtons = computed(() => [
  { key: "general" as const, label: m.value.xlsx.ribbon.numberFormats.general },
  { key: "currency" as const, label: `${m.value.xlsx.ribbon.numberFormats.currency} $` },
  { key: "percent" as const, label: `${m.value.xlsx.ribbon.numberFormats.percent} %` },
  { key: "date" as const, label: m.value.xlsx.ribbon.numberFormats.date },
]);

const allNumberFormatOptions = computed(() => [
  { key: "general" as const, label: m.value.xlsx.ribbon.numberFormats.general },
  { key: "number" as const, label: m.value.xlsx.ribbon.numberFormats.number },
  { key: "currency" as const, label: m.value.xlsx.ribbon.numberFormats.currency },
  { key: "percent" as const, label: m.value.xlsx.ribbon.numberFormats.percent },
  { key: "date" as const, label: m.value.xlsx.ribbon.numberFormats.date },
  { key: "text" as const, label: m.value.xlsx.ribbon.numberFormats.text },
]);

const hAlignButtons = computed(() => [
  { value: "left" as const, label: m.value.xlsx.ribbon.alignLeft, icon: "align-left" as OfficeIconName },
  { value: "center" as const, label: m.value.xlsx.ribbon.alignCenter, icon: "align-center" as OfficeIconName },
  { value: "right" as const, label: m.value.xlsx.ribbon.alignRight, icon: "align-right" as OfficeIconName },
]);

const vAlignButtons = computed(() => [
  { value: "top" as const, label: m.value.xlsx.ribbon.alignTop, icon: "align-start-vertical" as OfficeIconName },
  { value: "center" as const, label: m.value.xlsx.ribbon.alignMiddle, icon: "align-center-vertical" as OfficeIconName },
  { value: "bottom" as const, label: m.value.xlsx.ribbon.alignBottom, icon: "align-end-vertical" as OfficeIconName },
]);

const borderGridPresets = computed<Array<{ preset: XlsxBorderPreset; icon: OfficeIconName; label: string }>>(() => [
  { preset: "all", icon: "border-all", label: m.value.xlsx.ribbon.allBorders },
  { preset: "top", icon: "border-top", label: m.value.xlsx.ribbon.topBorder },
  { preset: "bottom", icon: "border-bottom", label: m.value.xlsx.ribbon.bottomBorder },
  { preset: "left", icon: "border-left", label: m.value.xlsx.ribbon.leftBorder },
  { preset: "right", icon: "border-right", label: m.value.xlsx.ribbon.rightBorder },
  { preset: "none", icon: "border-none", label: m.value.xlsx.ribbon.noBorders },
]);

function applyStyle(style: XlsxCellStyleInput): void {
  if (controlsDisabled.value || !props.controller.activeCell) return;
  if (props.controller.selection) props.controller.setRangeStyle(props.controller.selection, style);
  else props.controller.setSelectedCellStyle(style);
}

function applyNumberFormat(key: keyof typeof numberFormats): void {
  applyStyle(numberFormats[key]);
}

function onNumberFormatSelect(event: Event): void {
  const key = (event.target as HTMLSelectElement).value as keyof typeof numberFormats;
  applyNumberFormat(key in numberFormats ? key : "general");
}

function onFontFamilySelect(event: Event): void {
  applyFont({ name: (event.target as HTMLSelectElement).value });
}

function onFontSizeSelect(event: Event): void {
  applyFont({ size: Number((event.target as HTMLSelectElement).value) });
}

function applyFont(font: XlsxCellFontStyleInput): void {
  applyStyle({ font });
}

function applyAlignment(alignment: XlsxCellAlignmentInput): void {
  applyStyle({ alignment });
}

function applyTextColor(): void {
  applyFont({ color: { colorType: "rgb", hex: textColor.value.slice(1).toUpperCase() } });
}

function applyFillColor(): void {
  applyStyle({ fill: { fillType: "solid", color: { colorType: "rgb", hex: fillColor.value.slice(1).toUpperCase() } } });
}

function applyBorders(preset: XlsxBorderPreset): void {
  if (controlsDisabled.value) return;
  props.controller.setSelectionBorders?.({ preset });
}

function selectionBounds() {
  const cell = props.controller.activeCell;
  const sel = props.controller.selection;
  if (sel) {
    const startRow = Math.min(sel.start.row, sel.end.row);
    const endRow = Math.max(sel.start.row, sel.end.row);
    const startCol = Math.min(sel.start.col, sel.end.col);
    const endCol = Math.max(sel.start.col, sel.end.col);
    return {
      startRow,
      endRow,
      startCol,
      endCol,
      rowCount: endRow - startRow + 1,
      colCount: endCol - startCol + 1,
    };
  }
  if (!cell) return null;
  return {
    startRow: cell.row,
    endRow: cell.row,
    startCol: cell.col,
    endCol: cell.col,
    rowCount: 1,
    colCount: 1,
  };
}

function insertRow(position: "above" | "below"): void {
  if (controlsDisabled.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.insertRows?.(position === "below" ? bounds.endRow + 1 : bounds.startRow, bounds.rowCount);
}

function deleteRow(): void {
  if (controlsDisabled.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.deleteRows?.(bounds.startRow, bounds.rowCount);
}

function insertColumn(position: "left" | "right"): void {
  if (controlsDisabled.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.insertColumns?.(position === "right" ? bounds.endCol + 1 : bounds.startCol, bounds.colCount);
}

function deleteColumn(): void {
  if (controlsDisabled.value) return;
  const bounds = selectionBounds();
  if (!bounds) return;
  props.controller.deleteColumns?.(bounds.startCol, bounds.colCount);
}

function cfSwatchColor(kind: string): string {
  if (kind === "dataBar") return "var(--office-app-accent)";
  if (kind === "iconSet") return "var(--office-warning)";
  return "var(--office-destructive)";
}

function cfSummary(rule: XlsxConditionalFormatRule): string {
  const kindLabel = rule.kind === "dataBar"
    ? m.value.xlsx.authoring.conditional.kindDataBar
    : rule.kind === "iconSet"
      ? m.value.xlsx.authoring.conditional.kindIconSet
      : m.value.xlsx.authoring.conditional.kindColorScale;
  const ranges = rule.ranges
    .map((r) => {
      const s = formatCellAddress(r.start);
      const e = formatCellAddress(r.end);
      return s === e ? s : `${s}:${e}`;
    })
    .join(", ");
  return ranges ? `${kindLabel} · ${ranges}` : kindLabel;
}

function formatCellAddress(cell: XlsxCellAddress): string {
  return `${columnLabel(cell.col)}${cell.row + 1}`;
}

function jumpToCell(cell: XlsxCellAddress): void {
  props.controller.selectCell?.(cell);
}

function selectChart(id: string): void {
  props.controller.selectChart?.(id);
}

function editChart(id: string): void {
  if (controlsDisabled.value) return;
  props.controller.selectChart?.(id);
  emit("authoring", "chart", { chartId: id, mode: "edit" });
}

function deleteChart(id: string): void {
  if (controlsDisabled.value) return;
  props.controller.deleteChart?.(id);
}

function jumpToRangeString(refString: string): void {
  const parsed = parseA1RangeReference(refString.replace(/\$/g, ""));
  if (parsed) props.controller.selectRange?.(parsed);
}

function jumpToDefinedName(entry: XlsxDefinedName): void {
  const target = resolveNamedRangeTarget(
    entry.range,
    entry.sheetName ?? props.controller.activeSheet?.name ?? null,
  );
  if (!target) return;
  if (target.sheetName && target.sheetName.toLowerCase() !== props.controller.activeSheet?.name.toLowerCase()) {
    const idx = props.controller.sheets.findIndex(
      (sheet) => sheet.name.toLowerCase() === target.sheetName!.toLowerCase(),
    );
    if (idx >= 0) props.controller.setActiveSheetIndex(idx);
  }
  props.controller.selectRange?.(target.range);
}
</script>

<style scoped>
.xlsx-inspector__card-panel {
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
}

.xlsx-inspector__sec-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
}

.xlsx-inspector__title {
  margin: 0;
  color: var(--office-foreground);
  font-size: var(--office-text-2xs);
  font-weight: 600;
  line-height: 1.2;
}

.xlsx-inspector__text-link {
  padding: 0;
  border: 0;
  background: transparent;
  color: var(--office-app-accent);
  cursor: pointer;
  font-size: var(--office-text-micro);
  font-weight: 600;
}

.xlsx-inspector__text-link:hover:not(:disabled) {
  text-decoration: underline;
}

.xlsx-inspector__grid-2 {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 5px;
}

.xlsx-inspector__grid-3 {
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  gap: 4px;
}

.xlsx-inspector__font-selects {
  display: flex;
  align-items: center;
  gap: 5px;
}

.xlsx-inspector__select {
  block-size: 26px;
  padding: 0 20px 0 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-2xs);
  cursor: pointer;
}

.xlsx-inspector__font-family {
  flex: 1 1 auto;
  min-inline-size: 0;
}

.xlsx-inspector__font-size {
  flex: 0 0 64px;
  inline-size: 64px;
  min-inline-size: 64px;
  padding: 0 18px 0 8px;
  font-variant-numeric: tabular-nums;
}

.xlsx-inspector__row {
  display: flex;
  gap: 4px;
}

.xlsx-inspector__seg {
  block-size: 26px;
  padding-inline: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.xlsx-inspector__seg:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
}

.xlsx-inspector__seg--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.xlsx-inspector__icon-btn,
.xlsx-inspector__border-btn {
  display: inline-flex;
  flex: 1 1 0;
  align-items: center;
  justify-content: center;
  min-inline-size: 28px;
  block-size: 28px;
  padding: 0;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-icon-ink);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.xlsx-inspector__icon-btn--compact {
  flex: 0 0 30px;
}

.xlsx-inspector__icon-btn:hover:not(:disabled),
.xlsx-inspector__border-btn:hover:not(:disabled) {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.xlsx-inspector__icon-btn--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.xlsx-inspector__color-row {
  display: flex;
  align-items: center;
  gap: 4px;
}

.xlsx-inspector__color {
  position: relative;
  display: inline-flex;
  flex: 1 1 0;
  align-items: center;
  justify-content: center;
  gap: 6px;
  min-inline-size: 0;
  block-size: 28px;
  padding-inline: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-icon-ink);
  cursor: pointer;
  overflow: hidden;
}

.xlsx-inspector__swatch {
  inline-size: 14px;
  block-size: 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
}

.xlsx-inspector__color input {
  position: absolute;
  inset: 0;
  opacity: 0;
  cursor: pointer;
}

.xlsx-inspector__cf-item {
  display: flex;
  align-items: center;
  gap: 8px;
  inline-size: 100%;
  padding: 5px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  text-align: start;
}

.xlsx-inspector__cf-item:hover {
  background: var(--office-chrome-card-hover);
}

.xlsx-inspector__cf-dot {
  flex: 0 0 10px;
  inline-size: 10px;
  block-size: 10px;
  border-radius: var(--office-radius-xs);
}

.xlsx-inspector__cf-label {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-inspector__mini-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 22px;
  block-size: 22px;
  padding: 0;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-icon-ink);
  cursor: pointer;
}

.xlsx-inspector__mini-btn:hover:not(:disabled) {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.xlsx-inspector__card {
  display: flex;
  flex-direction: column;
  gap: 4px;
  inline-size: 100%;
  padding: 7px 9px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  cursor: pointer;
  text-align: start;
  transition: border-color var(--office-transition-fast);
}

.xlsx-inspector__card:hover {
  border-color: var(--office-app-accent-ring);
}

.xlsx-inspector__card--chart {
  flex-direction: row;
  align-items: center;
  gap: 6px;
}

.xlsx-inspector__card-main {
  flex: 1 1 auto;
  min-inline-size: 0;
  padding: 0;
  border: 0;
  background: transparent;
  color: inherit;
  cursor: pointer;
  font: inherit;
  text-align: start;
}

.xlsx-inspector__card-actions {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 4px;
}

.xlsx-inspector__mini-btn--danger:hover:not(:disabled) {
  border-color: var(--office-destructive);
  background: color-mix(in oklab, var(--office-destructive) 12%, transparent);
  color: var(--office-destructive);
}

.xlsx-inspector__card-head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 6px;
  font-size: var(--office-text-2xs);
}

.xlsx-inspector__tag {
  padding: 1px 5px;
  border-radius: var(--office-radius-xs);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-micro);
}

.xlsx-inspector__card-body {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  line-height: 1.4;
}

.xlsx-inspector__empty {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
}

.xlsx-inspector__seg:disabled,
.xlsx-inspector__select:disabled,
.xlsx-inspector__text-link:disabled,
.xlsx-inspector__icon-btn:disabled,
.xlsx-inspector__border-btn:disabled,
.xlsx-inspector__mini-btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}
</style>

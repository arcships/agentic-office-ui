<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
    <!--
      Upstream `EditorToolbar` format row (`xlsx-editor.tsx` ~L1840-L2270) and
      its sheet/zoom row, rebuilt on the production Office primitives. The row
      keeps the upstream cluster order; commands this repository adds on top of
      the pinned reference stay in the app-bar overflow, not in this row.
    -->
    <div class="xlsx-editor-ribbon" data-testid="xlsx-format-toolbar">
      <div class="xlsx-editor-ribbon__row">
        <div class="xlsx-editor-ribbon__cluster">
          <OfficeIconButton
            data-testid="xlsx-undo"
            :label="m.xlsx.ribbon.undo"
            size="icon-sm"
            :disabled="!controller.canUndo || isReadOnly"
            @click="controller.undo()"
          >
            <HugeIcon :icon="Undo02Icon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
          <OfficeIconButton
            data-testid="xlsx-redo"
            :label="m.xlsx.ribbon.redo"
            size="icon-sm"
            :disabled="!controller.canRedo || isReadOnly"
            @click="controller.redo()"
          >
            <HugeIcon :icon="Redo02Icon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <OfficeSelect
            size="sm"
            :model-value="fontFamilyValue"
            :options="fontFamilyOptions"
            :aria-label="m.xlsx.ribbon.fontFamily"
            :disabled="!canStyleSelection"
            class="xlsx-editor-ribbon__select xlsx-editor-ribbon__select--font"
            @update:model-value="setFontFamily"
          />
          <OfficeSelect
            size="sm"
            :model-value="String(fontSizeValue)"
            :options="fontSizeOptions"
            :aria-label="m.xlsx.ribbon.fontSize"
            :disabled="!canStyleSelection"
            class="xlsx-editor-ribbon__select xlsx-editor-ribbon__select--size"
            @update:model-value="setFontSize"
          />
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <OfficeToggle
            v-for="toggle in fontToggles"
            :key="toggle.value"
            :label="toggle.label"
            size="sm"
            class="xlsx-editor-ribbon__toggle"
            :disabled="isReadOnly"
            :model-value="fontState[toggle.value]"
            @update:model-value="toggleFont(toggle.value, $event)"
          >
            <HugeIcon :icon="toggle.icon" class="xlsx-editor-ribbon__icon" />
          </OfficeToggle>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <label class="xlsx-editor-ribbon__color" :title="m.xlsx.ribbon.textColor">
            <HugeIcon :icon="TextColorIcon" class="xlsx-editor-ribbon__icon" />
            <span aria-hidden="true" class="xlsx-editor-ribbon__swatch" :style="{ backgroundColor: textColor }" />
            <input
              v-model="textColor"
              type="color"
              :aria-label="m.xlsx.ribbon.textColor"
              :disabled="!canStyleSelection"
              @change="applyTextColor"
            />
          </label>
          <label class="xlsx-editor-ribbon__color" :title="m.xlsx.ribbon.fillColor">
            <HugeIcon :icon="PaintBucketIcon" class="xlsx-editor-ribbon__icon" />
            <span aria-hidden="true" class="xlsx-editor-ribbon__swatch" :style="{ backgroundColor: fillColor }" />
            <input
              v-model="fillColor"
              type="color"
              :aria-label="m.xlsx.ribbon.fillColor"
              :disabled="!canStyleSelection"
              @change="applyFillColor"
            />
          </label>
          <OfficeIconButton
            data-testid="xlsx-ribbon-no-fill"
            :label="m.xlsx.ribbon.noFill"
            size="icon-sm"
            :disabled="!canStyleSelection"
            @click="applyStyle({ fill: { fillType: 'none' } })"
          >
            <HugeIcon :icon="DropletOffIcon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <div class="xlsx-editor-ribbon__cluster">
            <OfficeToggle
              v-for="toggle in horizontalToggles"
              :key="toggle.value"
              :label="toggle.label"
              size="sm"
              class="xlsx-editor-ribbon__toggle"
              :disabled="!canStyleSelection"
              :model-value="alignmentState.horizontal === toggle.value"
              @click="applyAlignment({ horizontal: toggle.value })"
            >
              <HugeIcon :icon="toggle.icon" class="xlsx-editor-ribbon__icon" />
            </OfficeToggle>
          </div>
          <div class="xlsx-editor-ribbon__cluster">
            <OfficeToggle
              v-for="toggle in verticalToggles"
              :key="toggle.value"
              :label="toggle.label"
              size="sm"
              class="xlsx-editor-ribbon__toggle"
              :disabled="!canStyleSelection"
              :model-value="alignmentState.vertical === toggle.value"
              @click="applyAlignment({ vertical: toggle.value })"
            >
              <HugeIcon :icon="toggle.icon" class="xlsx-editor-ribbon__icon" />
            </OfficeToggle>
          </div>
          <OfficeIconButton
            data-testid="xlsx-ribbon-wrap-text"
            :label="m.xlsx.ribbon.wrapText"
            size="icon-sm"
            :disabled="!canStyleSelection"
            @click="applyStyle({ alignment: { wrapText: true } })"
          >
            <HugeIcon :icon="TextWrapIcon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
          <OfficeDropdownMenu
            :items="alignmentMenuItems"
            :disabled="!canStyleSelection"
            align="start"
            content-class="xlsx-editor-ribbon__menu"
            :content-data="{ 'data-testid': 'xlsx-ribbon-more-alignment-menu' }"
          >
            <template #trigger>
              <OfficeIconButton
                data-testid="xlsx-ribbon-more-alignment"
                :label="m.xlsx.ribbon.moreAlignment"
                size="icon-sm"
                :disabled="!canStyleSelection"
              >
                <HugeIcon :icon="MoreHorizontalIcon" class="xlsx-editor-ribbon__icon" />
              </OfficeIconButton>
            </template>
          </OfficeDropdownMenu>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <OfficeSelect
            size="sm"
            :model-value="numberFormatValue"
            :options="numberFormatOptions"
            :aria-label="m.xlsx.ribbon.numberFormat"
            :disabled="!canStyleSelection"
            class="xlsx-editor-ribbon__select xlsx-editor-ribbon__select--number"
            @update:model-value="setNumberFormat"
          >
            <template #prefix>
              <HugeIcon :icon="numberFormatIcon" class="xlsx-editor-ribbon__icon xlsx-editor-ribbon__select-icon" />
            </template>
          </OfficeSelect>
          <OfficeDropdownMenu
            :items="borderMenuItems"
            :disabled="!canStyleSelection"
            align="start"
            content-class="xlsx-editor-ribbon__menu xlsx-editor-ribbon__menu--wide"
            :content-data="{ 'data-testid': 'xlsx-ribbon-border-menu' }"
          >
            <template #trigger>
              <button
                type="button"
                class="xlsx-editor-ribbon__border-trigger"
                :aria-label="m.xlsx.ribbon.cellBorders"
                :disabled="!canStyleSelection"
              >
                <HugeIcon :icon="BorderAll01Icon" class="xlsx-editor-ribbon__icon" />
                <span
                  aria-hidden="true"
                  class="xlsx-editor-ribbon__swatch xlsx-editor-ribbon__swatch--bordered"
                  :style="{ backgroundColor: borderColor }"
                />
              </button>
            </template>
          </OfficeDropdownMenu>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster">
          <div class="xlsx-editor-ribbon__merge">
            <OfficeButton
              data-testid="xlsx-ribbon-merge-and-center"
              class="xlsx-editor-ribbon__merge-main"
              :variant="isMerged ? 'secondary' : 'ghost'"
              size="sm"
              :aria-label="m.xlsx.ribbon.mergeAndCenter"
              :aria-pressed="isMerged ? 'true' : undefined"
              :disabled="!hasSelection || isReadOnly || !canMergeSelectedCells"
              @click="mergeAndCenter"
            >
              <HugeIcon :icon="PathfinderMergeIcon" class="xlsx-editor-ribbon__icon" />
              <span class="xlsx-editor-ribbon__merge-label">{{ m.xlsx.ribbon.mergeAndCenter }}</span>
            </OfficeButton>
            <OfficeDropdownMenu
              :items="mergeMenuItems"
              :disabled="!hasSelection || isReadOnly"
              align="start"
              content-class="xlsx-editor-ribbon__menu xlsx-editor-ribbon__menu--merge"
              :content-data="{ 'data-testid': 'xlsx-ribbon-merge-menu' }"
            >
              <template #trigger>
                <button
                  type="button"
                  class="xlsx-editor-ribbon__merge-toggle"
                  :aria-label="m.xlsx.ribbon.mergeCellsOptions"
                  :disabled="!hasSelection || isReadOnly"
                >
                  <HugeIcon :icon="ChevronDownIcon" class="xlsx-editor-ribbon__merge-chevron" />
                </button>
              </template>
            </OfficeDropdownMenu>
          </div>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div
          role="group"
          :aria-label="m.xlsx.ribbon.pivotControls"
          class="xlsx-editor-ribbon__cluster"
        >
          <OfficeIconButton
            data-testid="xlsx-ribbon-insert-pivot"
            :label="m.xlsx.ribbon.insertPivotTable"
            size="icon-sm"
            :disabled="!hasWorkbook || isReadOnly"
            @click="emit('pivot', 'insert')"
          >
            <HugeIcon :icon="TableIcon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
          <OfficeIconButton
            data-testid="xlsx-ribbon-pivot-fields"
            :label="m.xlsx.ribbon.pivotFields"
            size="icon-sm"
            :disabled="!hasWorkbook"
            @click="emit('pivot', 'fields')"
          >
            <HugeIcon :icon="ColumnsThreeCogIcon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div
          role="group"
          :aria-label="m.xlsx.ribbon.sheets"
          class="xlsx-editor-ribbon__cluster"
        >
          <OfficeIconButton
            data-testid="xlsx-ribbon-add-sheet"
            :label="m.xlsx.toolbar.addSheet"
            size="icon-sm"
            :disabled="!hasWorkbook || isReadOnly"
            @click="controller.addSheet()"
          >
            <HugeIcon :icon="PlusIcon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
          <OfficeIconButton
            data-testid="xlsx-ribbon-remove-sheet"
            :label="m.xlsx.toolbar.removeSheet"
            size="icon-sm"
            :disabled="controller.sheets.length <= 1 || isReadOnly"
            @click="controller.removeActiveSheet()"
          >
            <HugeIcon :icon="Delete02Icon" class="xlsx-editor-ribbon__icon" />
          </OfficeIconButton>
          <OfficeSelect
            size="sm"
            :model-value="String(controller.activeSheetIndex)"
            :options="sheetOptions"
            :aria-label="m.xlsx.toolbar.activeSheet"
            :disabled="!hasWorkbook"
            class="xlsx-editor-ribbon__select xlsx-editor-ribbon__select--sheet"
            @update:model-value="selectSheet"
          />
        </div>

        <span class="xlsx-editor-ribbon__separator" role="separator" aria-orientation="vertical" />

        <div class="xlsx-editor-ribbon__cluster xlsx-editor-ribbon__zoom">
          <XlsxZoomCluster :controller="controller" preset="editor" />
        </div>
      </div>
    </div>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, ref } from "vue";
import type {
  XlsxCellAlignmentInput,
  XlsxCellFontStyleInput,
  XlsxCellRange,
  XlsxCellStyleInput,
  XlsxResolvedCellStyle,
  XlsxViewerController,
} from "@arcships/xlsx-core";
import {
  AlignBoxBottomCenterIcon,
  AlignBoxMiddleCenterIcon,
  AlignBoxTopCenterIcon,
  BorderAll01Icon,
  Calendar03Icon,
  ChevronDownIcon,
  ColumnsThreeCogIcon,
  Delete02Icon,
  DollarCircleIcon,
  DropletOffIcon,
  MoreHorizontalIcon,
  PaintBucketIcon,
  PathfinderMergeIcon,
  PercentIcon,
  PlusIcon,
  Redo02Icon,
  TextAlignCenterIcon,
  TextAlignLeft01Icon,
  TextAlignRight01Icon,
  TextBoldIcon,
  TextColorIcon,
  TextItalicIcon,
  TextNumberSignIcon,
  TextStrikethroughIcon,
  TextUnderlineIcon,
  TableIcon,
  TextWrapIcon,
  Undo02Icon,
} from "@hugeicons/core-free-icons";
import {
  HugeIcon,
  OfficeButton,
  OfficeDropdownMenu,
  OfficeIconButton,
  OfficeSelect,
  OfficeThemeProvider,
  OfficeToggle,
  type OfficeMenuEntry,
  type OfficeSelectOption,
} from "@arcships/vue-ui";
import { classifyNumberFormat } from "../composables/cell-input";
import { XLSX_BORDER_PRESETS } from "../composables/border-presets";
import { useXlsxMessages } from "../i18n";
import XlsxZoomCluster from "./XlsxZoomCluster.vue";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  readOnly?: boolean;
}>(), {
  isDark: false,
  readOnly: undefined,
});

const emit = defineEmits<{
  /** Pivot authoring is a host-provided capability; the row keeps upstream's commands. */
  pivot: [action: "insert" | "fields"];
}>();

const m = useXlsxMessages();

/** Upstream `EditorToolbar` defaults. */
const DEFAULT_FONT_FAMILY = "Arial";
const DEFAULT_FONT_SIZE = 11;
const DEFAULT_TEXT_COLOR = "#111827";
const DEFAULT_FILL_COLOR = "#fde68a";
const DEFAULT_BORDER_COLOR = "#111827";

const FONT_FAMILY_OPTIONS = ["Arial", "Times New Roman", "Georgia", "Helvetica", "Courier New"];
const FONT_SIZE_OPTIONS = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 32, 36, 48];

const fontFamilyOptions: OfficeSelectOption[] = FONT_FAMILY_OPTIONS.map((value) => ({ value, label: value }));
const fontSizeOptions: OfficeSelectOption[] = FONT_SIZE_OPTIONS.map((value) => ({ value: String(value), label: String(value) }));

const textColor = ref(DEFAULT_TEXT_COLOR);
const fillColor = ref(DEFAULT_FILL_COLOR);
const borderColor = ref(DEFAULT_BORDER_COLOR);

const hasWorkbook = computed(() => props.controller.sheets.length > 0);
const hasSelection = computed(() => Boolean(props.controller.selection));
const hasActiveCell = computed(() => Boolean(props.controller.activeCell));
const isReadOnly = computed(() => props.readOnly === true
  || props.controller.isEditingLocked === true
  || (props.readOnly === undefined && props.controller.readOnly));
/** Upstream `canStyleSelection`: a live cell/range and a writable sheet. */
const canStyleSelection = computed(() => (hasSelection.value || hasActiveCell.value) && !isReadOnly.value);

function asRecord(value: unknown): Record<string, unknown> {
  return value && typeof value === "object" ? value as Record<string, unknown> : {};
}

const activeCellStyle = computed<XlsxResolvedCellStyle>(() => {
  // The controller revision is the public invalidation signal after a style edit.
  props.controller.revision;
  const cell = props.controller.activeCell;
  const sheet = props.controller.activeSheet;
  if (!cell || !sheet) return {};

  if (!props.controller.isWorkerBacked) {
    const worksheet = props.controller.getActiveWorksheet();
    if (worksheet) {
      try {
        const style = worksheet.getCellStyleAt(cell.row, cell.col) as XlsxResolvedCellStyle | null | undefined;
        if (style) return style;
      } catch {
        // Row/column styles below remain a useful public fallback.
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

const fontState = computed(() => ({
  bold: activeFont.value.bold === true,
  italic: activeFont.value.italic === true,
  underline: Boolean(activeFont.value.underline && activeFont.value.underline !== "none"),
  strikethrough: activeFont.value.strikethrough === true,
}));

const fontFamilyValue = computed(() => {
  if (!hasActiveCell.value) return DEFAULT_FONT_FAMILY;
  const name = activeFont.value.name;
  return typeof name === "string" && name.trim() ? name : DEFAULT_FONT_FAMILY;
});

const fontSizeValue = computed(() => {
  if (!hasActiveCell.value) return DEFAULT_FONT_SIZE;
  const size = activeFont.value.size;
  return typeof size === "number" && Number.isFinite(size) ? size : DEFAULT_FONT_SIZE;
});

const alignmentState = computed(() => ({
  horizontal: typeof activeAlignment.value.horizontal === "string" ? activeAlignment.value.horizontal : "general",
  // The reference leaves every vertical toggle off when the style has no
  // explicit vertical alignment; do not mark "bottom" active by default.
  vertical: typeof activeAlignment.value.vertical === "string" ? activeAlignment.value.vertical : undefined,
}));

type NumberFormatKey = "general" | "number" | "currency" | "percent" | "date" | "text";

const numberFormatValue = computed<NumberFormatKey>(() => {
  if (!hasActiveCell.value) return "general";
  switch (classifyNumberFormat(asRecord(activeCellStyle.value.numberFormat))) {
    case "percent":
      return "percent";
    case "currency":
      return "currency";
    case "date":
    case "time":
      return "date";
    case "text":
      return "text";
    case "general":
      return "general";
    default:
      return "number";
  }
});

const numberFormatOptions: OfficeSelectOption[] = [
  { value: "general", label: m.value.xlsx.ribbon.numberFormats.general },
  { value: "number", label: m.value.xlsx.ribbon.numberFormats.number },
  { value: "currency", label: m.value.xlsx.ribbon.numberFormats.currency },
  { value: "percent", label: m.value.xlsx.ribbon.numberFormats.percent },
  { value: "date", label: m.value.xlsx.ribbon.numberFormats.date },
];

const numberFormatIcon = computed(() => {
  switch (numberFormatValue.value) {
    case "currency":
      return DollarCircleIcon;
    case "percent":
      return PercentIcon;
    case "date":
      return Calendar03Icon;
    default:
      return TextNumberSignIcon;
  }
});

const numberFormatStyles: Record<NumberFormatKey, XlsxCellStyleInput> = {
  general: { numberFormat: { formatType: "general" } },
  number: { numberFormat: { formatType: "custom", formatString: "#,##0.00" } },
  currency: { numberFormat: { formatType: "custom", formatString: "$#,##0.00" } },
  percent: { numberFormat: { formatType: "custom", formatString: "0.00%" } },
  date: { numberFormat: { formatType: "custom", formatString: "m/d/yyyy" } },
  text: { numberFormat: { formatType: "custom", formatString: "@" } },
};

const fontToggles = [
  { value: "bold" as const, label: m.value.xlsx.ribbon.bold, icon: TextBoldIcon },
  { value: "italic" as const, label: m.value.xlsx.ribbon.italic, icon: TextItalicIcon },
  { value: "underline" as const, label: m.value.xlsx.ribbon.underline, icon: TextUnderlineIcon },
  { value: "strikethrough" as const, label: m.value.xlsx.ribbon.strikethrough, icon: TextStrikethroughIcon },
];

const horizontalToggles = [
  { value: "left" as const, label: m.value.xlsx.ribbon.alignLeft, icon: TextAlignLeft01Icon },
  { value: "center" as const, label: m.value.xlsx.ribbon.alignCenter, icon: TextAlignCenterIcon },
  { value: "right" as const, label: m.value.xlsx.ribbon.alignRight, icon: TextAlignRight01Icon },
];

const verticalToggles = [
  { value: "top" as const, label: m.value.xlsx.ribbon.alignTop, icon: AlignBoxTopCenterIcon },
  { value: "center" as const, label: m.value.xlsx.ribbon.alignMiddle, icon: AlignBoxMiddleCenterIcon },
  { value: "bottom" as const, label: m.value.xlsx.ribbon.alignBottom, icon: AlignBoxBottomCenterIcon },
];

function normalizeRange(range: XlsxCellRange): XlsxCellRange {
  return {
    start: { row: Math.min(range.start.row, range.end.row), col: Math.min(range.start.col, range.end.col) },
    end: { row: Math.max(range.start.row, range.end.row), col: Math.max(range.start.col, range.end.col) },
  };
}

function rangesIntersect(a: XlsxCellRange, b: XlsxCellRange): boolean {
  const first = normalizeRange(a);
  const second = normalizeRange(b);
  return first.start.row <= second.end.row
    && first.end.row >= second.start.row
    && first.start.col <= second.end.col
    && first.end.col >= second.start.col;
}

const activeRange = computed<XlsxCellRange | null>(() => {
  if (props.controller.selection) return normalizeRange(props.controller.selection);
  if (!props.controller.activeCell) return null;
  return { start: props.controller.activeCell, end: props.controller.activeCell };
});

const selectionIntersectsMerge = computed(() => {
  const range = activeRange.value;
  if (!range) return false;
  const merged = props.controller.activeSheet?.mergedRegions ?? [];
  return merged.some((region) => rangesIntersect(range, region));
});

const selectionIsSingleCell = computed(() => {
  const range = activeRange.value;
  return range ? range.start.row === range.end.row && range.start.col === range.end.col : true;
});

const selectionSpansMultipleColumns = computed(() => {
  const range = activeRange.value;
  return range ? range.start.col !== range.end.col : false;
});

const canMergeSelectedCells = computed(() => Boolean(
  props.controller.selection
  && !isReadOnly.value
  && !selectionIntersectsMerge.value
  && !selectionIsSingleCell.value
));

const canMergeAcross = computed(() => Boolean(
  props.controller.selection
  && !isReadOnly.value
  && !selectionIntersectsMerge.value
  && selectionSpansMultipleColumns.value
));

const canUnmergeSelectedCells = computed(() => Boolean(
  props.controller.selection
  && !isReadOnly.value
  && selectionIntersectsMerge.value
));

const isMerged = computed(() => selectionIntersectsMerge.value);

function applyStyle(style: XlsxCellStyleInput): boolean {
  if (isReadOnly.value) return false;
  const selection = props.controller.selection;
  if (selection) {
    if (!selectionIsSingleCell.value) {
      props.controller.setRangeStyle(selection, style);
      return true;
    }
    if (props.controller.activeCell) {
      props.controller.setSelectedCellStyle(style);
      return true;
    }
    props.controller.setCellStyle(normalizeRange(selection).start, style);
    return true;
  }
  if (props.controller.activeCell) {
    props.controller.setSelectedCellStyle(style);
    return true;
  }
  return false;
}

function setFontFamily(value: string): void {
  if (value) applyStyle({ font: { name: value } });
}

function setFontSize(value: string): void {
  const size = Number(value);
  if (Number.isFinite(size)) applyStyle({ font: { size } });
}

function toggleFont(kind: keyof typeof fontState.value, pressed: boolean): void {
  const font: XlsxCellFontStyleInput = kind === "underline"
    ? { underline: pressed ? "single" : "none" }
    : { [kind]: pressed };
  applyStyle({ font });
}

function applyAlignment(alignment: XlsxCellAlignmentInput): void {
  applyStyle({ alignment });
}

function applyTextColor(): void {
  applyStyle({ font: { color: { colorType: "rgb", hex: textColor.value.slice(1).toUpperCase() } } });
}

function applyFillColor(): void {
  applyStyle({ fill: { fillType: "solid", color: { colorType: "rgb", hex: fillColor.value.slice(1).toUpperCase() } } });
}

function setNumberFormat(value: string): void {
  const key = (value || "general") as NumberFormatKey;
  applyStyle(numberFormatStyles[key] ?? numberFormatStyles.general);
}

function applyBorders(preset: (typeof XLSX_BORDER_PRESETS)[number]): void {
  if (isReadOnly.value) return;
  const color = { colorType: "rgb" as const, hex: borderColor.value.replace("#", "").toUpperCase() };
  if (typeof props.controller.setSelectionBorders === "function") {
    props.controller.setSelectionBorders({ preset, color });
  }
}

function mergeAndCenter(): void {
  if (isReadOnly.value) return;
  props.controller.mergeAndCenterSelection?.();
}

const alignmentMenuItems = computed<OfficeMenuEntry[]>(() => [
  { type: "item", id: "no-wrap", label: m.value.xlsx.ribbon.doNotWrap, onSelect: () => applyStyle({ alignment: { wrapText: false } }) },
  { type: "item", id: "shrink", label: m.value.xlsx.ribbon.shrinkToFit, onSelect: () => applyStyle({ alignment: { shrinkToFit: true } }) },
  { type: "item", id: "no-shrink", label: m.value.xlsx.ribbon.doNotShrink, onSelect: () => applyStyle({ alignment: { shrinkToFit: false } }) },
]);

const borderEdgeActions = ["bottom", "left", "top", "right"] as const;
const borderGroupActions = ["all", "outside", "none"] as const;

const borderMenuItems = computed<OfficeMenuEntry[]>(() => {
  const edgeLabels: Record<(typeof borderEdgeActions)[number], string> = {
    bottom: m.value.xlsx.ribbon.bottomBorder,
    left: m.value.xlsx.ribbon.leftBorder,
    top: m.value.xlsx.ribbon.topBorder,
    right: m.value.xlsx.ribbon.rightBorder,
  };
  const groupLabels: Record<(typeof borderGroupActions)[number], string> = {
    all: m.value.xlsx.ribbon.allBorders,
    outside: m.value.xlsx.ribbon.outsideBorders,
    none: m.value.xlsx.ribbon.noBorders,
  };
  return [
    ...borderEdgeActions.map((action) => ({
      type: "item" as const,
      id: `border-${action}`,
      label: edgeLabels[action],
      onSelect: () => applyBorders(action),
    })),
    { type: "separator" },
    ...borderGroupActions.map((action) => ({
      type: "item" as const,
      id: `border-${action}`,
      label: groupLabels[action],
      onSelect: () => applyBorders(action),
    })),
    { type: "separator" },
    {
      type: "sub",
      id: "border-color",
      label: m.value.xlsx.ribbon.borderColor,
      items: [
        { type: "item", id: "border-color-default", label: DEFAULT_BORDER_COLOR, onSelect: () => { borderColor.value = DEFAULT_BORDER_COLOR; applyBorders("all"); } },
        { type: "item", id: "border-color-black", label: "#000000", onSelect: () => { borderColor.value = "#000000"; applyBorders("all"); } },
        { type: "item", id: "border-color-red", label: "#DC2626", onSelect: () => { borderColor.value = "#DC2626"; applyBorders("all"); } },
        { type: "item", id: "border-color-blue", label: "#2563EB", onSelect: () => { borderColor.value = "#2563EB"; applyBorders("all"); } },
        { type: "item", id: "border-color-green", label: "#16A34A", onSelect: () => { borderColor.value = "#16A34A"; applyBorders("all"); } },
      ],
    },
  ];
});

const mergeMenuItems = computed<OfficeMenuEntry[]>(() => [
  {
    type: "item",
    id: "merge-and-center",
    label: m.value.xlsx.ribbon.mergeAndCenter,
    disabled: !canMergeSelectedCells.value,
    onSelect: mergeAndCenter,
  },
  {
    type: "item",
    id: "merge-across",
    label: m.value.xlsx.ribbon.mergeAcross,
    disabled: !canMergeAcross.value,
    onSelect: () => {
      if (!isReadOnly.value) props.controller.mergeAcrossSelection?.();
    },
  },
  {
    type: "item",
    id: "merge-cells",
    label: m.value.xlsx.ribbon.mergeCells,
    disabled: !canMergeSelectedCells.value,
    onSelect: () => {
      if (!isReadOnly.value) props.controller.mergeSelection?.();
    },
  },
  { type: "separator" },
  {
    type: "item",
    id: "unmerge",
    label: m.value.xlsx.ribbon.unmerge,
    disabled: !canUnmergeSelectedCells.value,
    onSelect: () => {
      if (!isReadOnly.value) props.controller.unmergeSelection();
    },
  },
]);

const sheetOptions = computed<OfficeSelectOption[]>(() => props.controller.sheets.map((sheet, index) => ({
  value: String(index),
  label: sheet.name,
})));

function selectSheet(value: string): void {
  const sheetIndex = Number(value);
  if (!Number.isFinite(sheetIndex)) return;
  const tabIndex = props.controller.tabs.findIndex((tab) => tab.kind === "sheet" && tab.sheetIndex === sheetIndex);
  if (tabIndex >= 0) props.controller.setActiveTabIndex(tabIndex);
}
</script>

<style scoped>
/*
 * Upstream `EditorToolbar` row: `flex min-h-12 flex-wrap items-center gap-2
 * border-b bg-background px-3 py-2`; each cluster is `flex shrink-0
 * items-center gap-1`; separators are `mx-1 h-4 self-center`.
 */
.xlsx-editor-ribbon {
  flex: 0 0 auto;
  border-block-end: var(--office-border-width) solid var(--office-border);
  background: var(--office-background);
}

.xlsx-editor-ribbon__row {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  min-block-size: 3rem;
  padding: 8px 12px;
}

.xlsx-editor-ribbon__cluster {
  display: flex;
  flex: none;
  align-items: center;
  gap: 4px;
}

.xlsx-editor-ribbon__separator {
  flex: none;
  align-self: center;
  inline-size: 1px;
  block-size: 16px;
  margin-inline: 4px;
  background: var(--office-border);
}

.xlsx-editor-ribbon__icon {
  display: block;
  flex-shrink: 0;
  inline-size: 1rem;
  block-size: 1rem;
}

/* `OfficeSelect` forwards the class to its trigger, which is rendered by the
 * child component; use `:deep()` so the fixed upstream widths apply. Do not add
 * a generic `inline-size` here: it would outrank the per-control widths. */
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__select--font) { inline-size: 132px; min-inline-size: 132px; flex: none; }
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__select--size) { inline-size: 78px; min-inline-size: 78px; flex: none; }
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__select--number) { inline-size: 132px; min-inline-size: 132px; flex: none; }
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__select--sheet) { inline-size: 150px; min-inline-size: 150px; flex: none; }

/* Upstream `ToggleGroupItem size="sm"` is a 28px square with no inline
 * padding; `OfficeToggle--sm` keeps its shared 10px padding, so pin it here
 * exactly like the L1 ribbon surface does. */
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__toggle.office-toggle) {
  flex: none;
  inline-size: var(--office-ui-height-sm);
  block-size: var(--office-ui-height-sm);
  padding-inline: 0;
}

.xlsx-editor-ribbon__select-icon {
  margin-inline-end: -2px;
  opacity: 0.85;
}

.xlsx-editor-ribbon__color {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  box-sizing: border-box;
  flex: none;
  inline-size: 28px;
  block-size: 28px;
  border: 0;
  border-radius: var(--office-radius-lg);
  color: var(--office-foreground);
  cursor: pointer;
}

.xlsx-editor-ribbon__color:hover {
  background: var(--office-accent);
}

.xlsx-editor-ribbon__color input {
  position: absolute;
  inset: 0;
  inline-size: 100%;
  block-size: 100%;
  opacity: 0;
  cursor: pointer;
}

.xlsx-editor-ribbon__swatch {
  position: absolute;
  right: 4px;
  bottom: 4px;
  inline-size: 16px;
  block-size: 4px;
  border: 1px solid var(--office-background);
  border-radius: var(--office-radius-full);
}

.xlsx-editor-ribbon__swatch--bordered {
  border-color: var(--office-background);
}

.xlsx-editor-ribbon__border-trigger {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 28px;
  block-size: 28px;
  padding: 0;
  border: var(--office-border-width) solid transparent;
  border-radius: var(--office-radius-lg);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
}

.xlsx-editor-ribbon__border-trigger:hover:not(:disabled) {
  background: var(--office-accent);
}

.xlsx-editor-ribbon__border-trigger:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.xlsx-editor-ribbon__merge {
  display: inline-flex;
  flex: none;
  overflow: hidden;
  border: var(--office-border-width) solid transparent;
  border-radius: var(--office-radius-lg);
}

.xlsx-editor-ribbon__merge-main {
  block-size: 28px;
  padding-inline: 10px;
  border: 0;
  border-start-end-radius: 0;
  border-end-end-radius: 0;
}

.xlsx-editor-ribbon__merge-label {
  display: none;
  /* Upstream merge trigger is `text-xs font-medium` (12px/16px), not the
   * 14px OfficeButton size-sm default. The 129px split button is unchanged. */
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: 1rem;
}

.xlsx-editor-ribbon__merge-toggle {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 28px;
  block-size: 28px;
  padding: 0;
  border: 0;
  border-start-start-radius: 0;
  border-end-start-radius: 0;
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
}

.xlsx-editor-ribbon__merge-toggle:hover:not(:disabled) {
  background: var(--office-accent);
}

.xlsx-editor-ribbon__merge-toggle:disabled {
  cursor: not-allowed;
  opacity: 0.5;
}

.xlsx-editor-ribbon__merge-chevron {
  inline-size: 0.875rem;
  block-size: 0.875rem;
}

.xlsx-editor-ribbon__zoom {
  gap: 4px;
}

@media (min-width: 1024px) {
  .xlsx-editor-ribbon__merge-main { inline-size: 129px; min-inline-size: 129px; }
  .xlsx-editor-ribbon__merge-label { display: inline; }
}
</style>

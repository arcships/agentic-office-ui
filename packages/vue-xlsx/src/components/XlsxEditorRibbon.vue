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
            :display-value="fontFamilyValue"
            :options="fontFamilyOptions"
            :aria-label="m.xlsx.ribbon.fontFamily"
            :disabled="!canStyleSelection"
            class="xlsx-editor-ribbon__select xlsx-editor-ribbon__select--font"
            @update:model-value="setFontFamily"
          />
          <OfficeSelect
            size="sm"
            :model-value="String(fontSizeValue)"
            :display-value="String(fontSizeValue)"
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
            :align="narrowViewport ? 'end' : 'start'"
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
              :data-pressed="isMerged ? '' : undefined"
              :disabled="!hasSelection || isReadOnly || !canMergeSelectedCells"
              @click="mergeAndCenter"
            >
              <HugeIcon :icon="PathfinderMergeIcon" class="xlsx-editor-ribbon__icon" />
              <span class="xlsx-editor-ribbon__merge-label">{{ m.xlsx.ribbon.mergeAndCenter }}</span>
            </OfficeButton>
            <OfficeDropdownMenu
              :items="mergeMenuItems"
              :disabled="!hasSelection || isReadOnly"
              :align="narrowViewport ? 'end' : 'start'"
              content-class="xlsx-editor-ribbon__menu xlsx-editor-ribbon__menu--merge"
              :content-data="{ 'data-testid': 'xlsx-ribbon-merge-menu' }"
            >
              <template #trigger>
                <button
                  type="button"
                  class="xlsx-editor-ribbon__merge-toggle"
                  :class="{ 'xlsx-editor-ribbon__merge-toggle--pressed': isMerged }"
                  :aria-label="m.xlsx.ribbon.mergeCellsOptions"
                  :data-pressed="isMerged ? '' : undefined"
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
            :variant="pivotFieldsOpen ? 'secondary' : 'ghost'"
            :aria-pressed="pivotFieldsOpen ? 'true' : undefined"
            :data-pressed="pivotFieldsOpen ? '' : undefined"
            :disabled="!hasWorkbook"
            @click="togglePivotFields"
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
            :model-value="activeTabSelectValue"
            :options="sheetOptions"
            :aria-label="m.xlsx.toolbar.activeSheet"
            :disabled="!hasWorkbook && controller.tabs.length === 0"
            align-item-with-trigger
            content-class="xlsx-editor-ribbon__sheet-content"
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
import { computed, h, onBeforeUnmount, onMounted, ref } from "vue";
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
  BorderBottom01Icon,
  BorderLeft01Icon,
  BorderNone01Icon,
  BorderRight01Icon,
  BorderTop01Icon,
  Calendar03Icon,
  CellsIcon,
  ChevronDownIcon,
  ChevronRightIcon,
  ColumnsThreeCogIcon,
  Delete02Icon,
  DollarCircleIcon,
  DropletOffIcon,
  Grid2X2XIcon,
  MoreHorizontalIcon,
  PaintBucketIcon,
  PathfinderMergeIcon,
  PercentIcon,
  PlusIcon,
  TableRowsSplitIcon,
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
import XlsxBorderColorPanel from "./XlsxBorderColorPanel.vue";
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

const fontFamilyOptions: OfficeSelectOption[] = FONT_FAMILY_OPTIONS.map((value) => ({
  value,
  label: value,
  // The reference leaves the default row on the base Geist face; the system
  // Arial fallback has taller metrics and would add a pixel to that row.
  fontFamily: value === "Arial" ? undefined : value,
}));
const fontSizeOptions: OfficeSelectOption[] = FONT_SIZE_OPTIONS.map((value) => ({ value: String(value), label: `${value} pt` }));

const textColor = ref(DEFAULT_TEXT_COLOR);
const fillColor = ref(DEFAULT_FILL_COLOR);
const borderColor = ref(DEFAULT_BORDER_COLOR);

const narrowViewport = ref(typeof window !== "undefined" && window.innerWidth < 640);
function updateNarrowViewport(): void {
  if (typeof window !== "undefined") narrowViewport.value = window.innerWidth < 640;
}
onMounted(() => window.addEventListener("resize", updateNarrowViewport));
onBeforeUnmount(() => window.removeEventListener("resize", updateNarrowViewport));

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

const numberFormatStyles: Record<NumberFormatKey, XlsxCellStyleInput> = {
  general: { numberFormat: { formatType: "general" } },
  number: { numberFormat: { formatType: "custom", formatString: "#,##0.00" } },
  currency: { numberFormat: { formatType: "custom", formatString: "$#,##0.00" } },
  percent: { numberFormat: { formatType: "custom", formatString: "0.00%" } },
  date: { numberFormat: { formatType: "custom", formatString: "m/d/yyyy" } },
  text: { numberFormat: { formatType: "custom", formatString: "@" } },
};

/** The custom format string on the active cell, when it is not a named preset. */
const customNumberFormatCode = computed(() => {
  if (!hasActiveCell.value) return "";
  const format = asRecord(activeCellStyle.value.numberFormat);
  const code = typeof format.formatString === "string" ? format.formatString.trim() : "";
  if (!code || /^general$/i.test(code)) return "";
  return Object.values(numberFormatStyles).some(
    (style) => style.numberFormat?.formatString === code,
  ) ? "" : code;
});

const numberFormatValue = computed<string>(() => {
  if (!hasActiveCell.value) return "general";
  if (customNumberFormatCode.value) return customNumberFormatCode.value;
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

const numberFormatOptions = computed<OfficeSelectOption[]>(() => {
  const options: OfficeSelectOption[] = [
    { value: "general", label: m.value.xlsx.ribbon.numberFormats.general, hugeicon: TextNumberSignIcon },
    { value: "number", label: m.value.xlsx.ribbon.numberFormats.number, hugeicon: TextNumberSignIcon },
    { value: "currency", label: m.value.xlsx.ribbon.numberFormats.currency, hugeicon: DollarCircleIcon },
    { value: "percent", label: m.value.xlsx.ribbon.numberFormats.percent, hugeicon: PercentIcon },
    { value: "date", label: m.value.xlsx.ribbon.numberFormats.date, hugeicon: Calendar03Icon },
  ];
  if (customNumberFormatCode.value) {
    options.push({
      value: customNumberFormatCode.value,
      label: customNumberFormatCode.value,
      hugeicon: TextNumberSignIcon,
    });
  }
  return options;
});

const numberFormatIcon = computed(() => {
  if (customNumberFormatCode.value) return TextNumberSignIcon;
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
  const preset = numberFormatStyles[key];
  if (preset) {
    applyStyle(preset);
    return;
  }
  if (value) applyStyle({ numberFormat: { formatType: "custom", formatString: value } });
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

const pivotFieldsOpen = ref(false);

function togglePivotFields(): void {
  pivotFieldsOpen.value = !pivotFieldsOpen.value;
  emit("pivot", "fields");
}

const alignmentMenuItems = computed<OfficeMenuEntry[]>(() => [
  { type: "item", id: "no-wrap", label: m.value.xlsx.ribbon.doNotWrap, hugeicon: TextWrapIcon, onSelect: () => applyStyle({ alignment: { wrapText: false } }) },
  { type: "item", id: "shrink", label: m.value.xlsx.ribbon.shrinkToFit, hugeicon: TextWrapIcon, onSelect: () => applyStyle({ alignment: { shrinkToFit: true } }) },
  { type: "item", id: "no-shrink", label: m.value.xlsx.ribbon.doNotShrink, hugeicon: TextWrapIcon, onSelect: () => applyStyle({ alignment: { shrinkToFit: false } }) },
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
  const edgeIcons: Record<(typeof borderEdgeActions)[number], typeof BorderAll01Icon> = {
    bottom: BorderBottom01Icon,
    left: BorderLeft01Icon,
    top: BorderTop01Icon,
    right: BorderRight01Icon,
  };
  const groupLabels: Record<(typeof borderGroupActions)[number], string> = {
    all: m.value.xlsx.ribbon.allBorders,
    outside: m.value.xlsx.ribbon.outsideBorders,
    none: m.value.xlsx.ribbon.noBorders,
  };
  const groupIcons: Record<(typeof borderGroupActions)[number], typeof BorderAll01Icon> = {
    all: BorderAll01Icon,
    outside: BorderAll01Icon,
    none: BorderNone01Icon,
  };
  return [
    ...borderEdgeActions.map((action) => ({
      type: "item" as const,
      id: `border-${action}`,
      label: edgeLabels[action],
      hugeicon: edgeIcons[action],
      onSelect: () => applyBorders(action),
    })),
    { type: "separator" },
    ...borderGroupActions.map((action) => ({
      type: "item" as const,
      id: `border-${action}`,
      label: groupLabels[action],
      hugeicon: groupIcons[action],
      onSelect: () => applyBorders(action),
    })),
    { type: "separator" },
    {
      type: "sub",
      id: "border-color",
      label: m.value.xlsx.ribbon.borderColor,
      hugeicon: TextColorIcon,
      swatchColor: borderColor.value,
      chevronIcon: ChevronRightIcon,
      contentClass: "xlsx-editor-ribbon__menu xlsx-editor-ribbon__menu--color",
      contentTestId: "xlsx-ribbon-border-color-panel",
      side: narrowViewport.value ? "bottom" : "left",
      align: "start",
      items: [],
      content: () => h(XlsxBorderColorPanel, {
        color: borderColor.value,
        onChange: (value: string) => {
          borderColor.value = value;
        },
      }),
    },
  ];
});

const mergeMenuItems = computed<OfficeMenuEntry[]>(() => [
  {
    type: "item",
    id: "merge-and-center",
    label: m.value.xlsx.ribbon.mergeAndCenter,
    hugeicon: PathfinderMergeIcon,
    disabled: !canMergeSelectedCells.value,
    onSelect: mergeAndCenter,
  },
  {
    type: "item",
    id: "merge-across",
    label: m.value.xlsx.ribbon.mergeAcross,
    hugeicon: TableRowsSplitIcon,
    disabled: !canMergeAcross.value,
    onSelect: () => {
      if (!isReadOnly.value) props.controller.mergeAcrossSelection?.();
    },
  },
  {
    type: "item",
    id: "merge-cells",
    label: m.value.xlsx.ribbon.mergeCells,
    hugeicon: CellsIcon,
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
    hugeicon: Grid2X2XIcon,
    disabled: !canUnmergeSelectedCells.value,
    onSelect: () => {
      if (!isReadOnly.value) props.controller.unmergeSelection();
    },
  },
]);

const activeTabSelectValue = computed(() => {
  if (props.controller.tabs.length > 0 && Number.isInteger(props.controller.activeTabIndex) && props.controller.activeTabIndex >= 0) {
    return String(props.controller.activeTabIndex);
  }
  return String(props.controller.activeSheetIndex);
});

const sheetOptions = computed<OfficeSelectOption[]>(() => {
  if (props.controller.tabs.length > 0) {
    return props.controller.tabs.map((tab, index) => ({
      value: String(index),
      label: tab.name,
    }));
  }
  return props.controller.sheets.map((sheet, index) => ({
    value: String(index),
    label: sheet.name,
  }));
});

function selectSheet(value: string): void {
  const index = Number(value);
  if (!Number.isFinite(index)) return;
  if (props.controller.tabs.length > 0) {
    if (index >= 0 && index < props.controller.tabs.length) {
      props.controller.setActiveTabIndex(index);
    }
    return;
  }
  const tabIndex = props.controller.tabs.findIndex((tab) => tab.kind === "sheet" && tab.sheetIndex === index);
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

.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__toggle.office-toggle[data-state="on"]),
.xlsx-editor-ribbon :deep(.xlsx-editor-ribbon__toggle.office-toggle[aria-pressed="true"]) {
  background: color-mix(in oklab, var(--office-primary) 14%, transparent);
  color: var(--office-foreground);
  outline: 1px solid color-mix(in oklab, var(--office-primary) 26%, transparent);
  outline-offset: -1px;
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
  position: relative;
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

.xlsx-editor-ribbon__merge-toggle--pressed,
.xlsx-editor-ribbon__merge-toggle--pressed:hover:not(:disabled) {
  background: var(--office-secondary);
  color: var(--office-secondary-foreground);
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

@media (max-width: 639.98px) {
  .xlsx-editor-ribbon__color,
  .xlsx-editor-ribbon__border-trigger {
    inline-size: var(--office-control-height-sm);
    block-size: var(--office-control-height-sm);
  }

  .xlsx-editor-ribbon__merge-toggle {
    inline-size: 24px;
  }
}

@media (pointer: coarse) {
  /* Invisible 44 px targets; the visual control keeps its 28/32 px box. */
  .xlsx-editor-ribbon__color::after,
  .xlsx-editor-ribbon__border-trigger::after,
  .xlsx-editor-ribbon__merge-toggle::after {
    content: "";
    position: absolute;
    inset-block-start: 50%;
    inset-inline-start: 50%;
    inline-size: 2.75rem;
    block-size: 2.75rem;
    translate: -50% -50%;
    pointer-events: none;
  }
}

@media (min-width: 1024px) {
  .xlsx-editor-ribbon__merge-main { inline-size: 129px; min-inline-size: 129px; }
  .xlsx-editor-ribbon__merge-label { display: inline; }
}
</style>

<style>
/*
 * Editor dropdowns are portalled outside this component, so these rules are
 * deliberately global and scoped by the content class the caller passes.
 * The shared `office-menu__item` is content-box and grows to 36/40/52 px; the
 * reference rows are 28 px desktop and 32 px at narrow/touch.
 */
.xlsx-editor-ribbon__menu {
  box-sizing: border-box;
  inline-size: 12rem;
  min-inline-size: 12rem;
  max-block-size: none;
  box-shadow: var(--office-ui-shadow-lg);
}

.xlsx-editor-ribbon__menu--merge {
  inline-size: 14rem;
  min-inline-size: 14rem;
}

.xlsx-editor-ribbon__menu--color {
  inline-size: auto;
  min-inline-size: 0;
  max-inline-size: calc(100vw - 11px);
  max-block-size: none;
  padding: 12px;
}

@media (min-width: 640px) {
  /* Reka's submenu wrapper sits 1 px inside the parent; the reference leaves a
   * 4 px gap on the left. Shift only where the panel has room. */
  .xlsx-editor-ribbon__menu--color {
    translate: -4px 0;
  }
}

@media (max-width: 639.98px) {
  /* The narrow placement clamps to the viewport edge; the reference leaves a
   * 6 px inline and 4 px block gap. */
  .xlsx-editor-ribbon__menu--color {
    translate: 6px 4px;
  }
}

.xlsx-editor-ribbon__sheet-content {
  /* 150 px trigger + the reference's 30 px item-aligned spread. */
  min-inline-size: 11.25rem;
}

.xlsx-editor-ribbon__menu .office-menu__item {
  box-sizing: border-box;
  min-block-size: var(--office-ui-height-sm);
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
}

@media (min-width: 640px) {
  .xlsx-editor-ribbon__menu .office-menu__item {
    font-size: var(--office-text-sm);
    line-height: var(--office-leading-sm);
  }
}

@media (max-width: 639.98px) {
  .xlsx-editor-ribbon__menu .office-menu__sub-trigger .office-menu__item-label {
    max-inline-size: 4.5rem;
    white-space: normal;
  }
}

.xlsx-editor-ribbon__menu .office-menu__item-icon {
  flex: none;
}

.xlsx-editor-ribbon__menu .office-menu__sub-trigger::after {
  margin-inline-start: var(--office-ui-space-2);
}

.xlsx-editor-ribbon__menu .office-menu__sub-trigger--icon::after {
  content: none;
}

.xlsx-editor-ribbon__menu .office-menu__item-chevron {
  flex: none;
  inline-size: var(--office-icon-size);
  block-size: var(--office-icon-size);
}

.xlsx-editor-ribbon__menu .office-menu__item-swatch {
  flex: none;
  inline-size: 1.25rem;
  block-size: 0.75rem;
  margin-inline-start: auto;
  border: var(--office-border-width) solid var(--office-border);
  border-radius: var(--office-radius-full);
}
</style>

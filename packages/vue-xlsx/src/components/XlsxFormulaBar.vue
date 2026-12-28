<template>
  <div
    class="xlsx-formula-bar"
    :class="{
      'xlsx-formula-bar--editor': isEditorChrome,
      'xlsx-formula-bar--expanded': formulaExpanded,
    }"
    :style="barStyle"
    :data-formula-reference-count="formulaReferenceRanges.length || undefined"
    :data-formula-reference-ranges="formulaReferenceRangeList || undefined"
    :data-formula-reference-active="activeFormulaReferenceAddress || undefined"
  >
    <div class="xlsx-formula-bar__group">
    <div class="xlsx-formula-bar__name-box-wrap">
      <input
        class="xlsx-formula-bar__name-box"
        :class="{ 'office-ui': isEditorChrome }"
        data-testid="xlsx-name-box"
        :value="nameBoxFocused ? nameBoxDraft : nameBoxValue"
        :aria-expanded="showNameBoxList ? 'true' : 'false'"
        aria-autocomplete="list"
        role="combobox"
        :aria-label="m.xlsx.formulaBar.goToName"
        :title="m.xlsx.formulaBar.goToName"
        @blur="onNameBoxBlur"
        @focus="onNameBoxFocus"
        @input="onNameBoxInput"
        @keydown="onNameBoxKeydown"
      />
      <div
        v-if="showNameBoxList"
        class="xlsx-formula-bar__name-box-list"
        data-testid="xlsx-name-box-list"
        role="listbox"
        :aria-label="m.xlsx.formulaBar.definedNames"
      >
        <button
          v-for="(entry, index) in nameBoxMatches"
          :key="`${entry.scope}:${entry.sheetName ?? ''}:${entry.name}`"
          type="button"
          class="xlsx-formula-bar__name-box-option"
          :class="{ 'xlsx-formula-bar__name-box-option--active': index === nameBoxActiveIndex }"
          data-name-box-option
          :data-name="entry.name"
          :data-scope="entry.scope"
          :data-sheet-name="entry.sheetName || undefined"
          role="option"
          :aria-selected="index === nameBoxActiveIndex ? 'true' : 'false'"
          @mousedown.prevent
          @click="onNameBoxOption(entry)"
        >
          <span class="xlsx-formula-bar__name-box-option-name">{{ entry.name }}</span>
          <span v-if="entry.scope === 'sheet' && entry.sheetName" class="xlsx-formula-bar__name-box-option-scope">{{ entry.sheetName }}</span>
        </button>
      </div>
    </div>
    <span class="xlsx-formula-bar__fx">fx</span>
    <div class="xlsx-formula-bar__field">
      <!-- The input keeps its native caret, selection and IME behaviour; this
           backdrop only paints the reference text in Excel's colours. -->
      <div
        v-if="showReferenceHighlight"
        class="xlsx-formula-bar__reference-layer"
        data-testid="xlsx-formula-reference-highlight"
        aria-hidden="true"
        :data-formula-reference-count="formulaReferenceRanges.length"
        :data-formula-reference-ranges="formulaReferenceRangeList"
        :data-formula-reference-active="activeFormulaReferenceAddress || undefined"
        :style="referenceLayerStyle"
      >
        <span class="xlsx-formula-bar__reference-text" :style="referenceTextStyle"><span
          v-for="(segment, index) in referenceSegments"
          :key="index"
          :data-formula-reference="segment.reference?.rangeAddress"
          :data-formula-reference-active="segment.active ? 'true' : undefined"
          :style="segment.color ? { color: segment.color, textDecoration: segment.active ? 'underline' : undefined } : undefined"
        >{{ segment.text }}</span></span>
      </div>
      <textarea
        v-if="formulaExpanded"
        ref="formulaInputRef"
        class="xlsx-formula-bar__formula-input xlsx-formula-bar__formula-textarea"
        :class="{ 'office-ui': isEditorChrome }"
        data-testid="xlsx-formula-input"
        :disabled="!hasFormulaTarget || isReadOnly"
        :value="formulaDraft"
        :placeholder="m.xlsx.formulaBar.placeholder"
        :style="formulaInputStyle"
        rows="3"
        @blur="onFormulaBlur"
        @focus="onFormulaFocus"
        @input="onFormulaInput"
        @keydown="onFormulaKeydown"
        @keyup="syncFormulaCaret"
        @click="syncFormulaCaret"
        @select="syncFormulaCaret"
        @scroll="syncFormulaScroll"
        @compositionstart="onFormulaCompositionStart"
        @compositionend="onFormulaCompositionEnd"
      />
      <input
        v-else
        ref="formulaInputRef"
        class="xlsx-formula-bar__formula-input"
        :class="{ 'office-ui': isEditorChrome }"
        data-testid="xlsx-formula-input"
        :disabled="!hasFormulaTarget || isReadOnly"
        :value="formulaDraft"
        :placeholder="m.xlsx.formulaBar.placeholder"
        :style="formulaInputStyle"
        @blur="onFormulaBlur"
        @focus="onFormulaFocus"
        @input="onFormulaInput"
        @keydown="onFormulaKeydown"
        @keyup="syncFormulaCaret"
        @click="syncFormulaCaret"
        @select="syncFormulaCaret"
        @scroll="syncFormulaScroll"
        @compositionstart="onFormulaCompositionStart"
        @compositionend="onFormulaCompositionEnd"
      />
    </div>
    <button
      type="button"
      class="office-ui xlsx-formula-bar__expand-btn"
      data-testid="xlsx-formula-expand"
      :aria-expanded="formulaExpanded ? 'true' : 'false'"
      :aria-label="formulaExpanded ? m.xlsx.formulaBar.collapse : m.xlsx.formulaBar.expand"
      :title="formulaExpanded ? m.xlsx.formulaBar.collapse : m.xlsx.formulaBar.expand"
      @click="formulaExpanded = !formulaExpanded"
    >
      <OfficeIcon :name="formulaExpanded ? 'chevron-up' : 'chevron-down'" :size="14" />
    </button>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch, type CSSProperties } from "vue";
import type { XlsxDefinedName, XlsxViewerController } from "@arcships/xlsx-core";
import { OfficeIcon } from "@arcships/vue-ui";
import { useXlsxMessages } from "../i18n";
import {
  collectFormulaReferences,
  formulaReferenceSegments,
  resolveNamedRangeTarget,
  type FormulaReferenceCollection,
} from "../composables/formula-reference-highlight";
import { parseA1RangeReference } from "../composables/selection";
import {
  createNamedRangeResolver,
  FORMULA_REFERENCE_OWNER_FORMULA_BAR,
  useFormulaReferenceEditing,
} from "../composables/useFormulaReferenceEditing";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  readOnly?: boolean;
  /**
   * `viewer` (default) keeps the accepted `/xlsx-viewer` composition: a name
   * box, the `fx` glyph and the formula input as three separate controls.
   * `editor` is the upstream `EditorToolbar` formula row: one bordered group
   * whose name box, `fx` and input are separated by dividers inside it.
   *
   * The editor fields also carry the shared `office-ui` scope class: hosts style
   * bare `.page` form controls (the demo page gives every non-`office-ui` input
   * a 36px min-height, a border and a shadow), which overflowed the 32px group
   * and painted its shadow over the grid's column-header band. The viewer keeps
   * the accepted host styling and is pixel-frozen, so only the editor row opts
   * out of it.
   */
  variant?: "viewer" | "editor";
}>(), {
  isDark: false,
  readOnly: undefined,
  variant: "viewer",
});

const isEditorChrome = computed(() => props.variant === "editor");

const formulaInputRef = ref<HTMLInputElement | HTMLTextAreaElement | null>(null);
const formulaExpanded = ref(false);
const m = useXlsxMessages();
const formulaDraft = ref("");
const formulaInitialValue = ref("");
const formulaCaret = ref(0);
const formulaScrollLeft = ref(0);
const focusedField = ref<"formula" | null>(null);
const isFormulaComposing = ref(false);
let commitFormulaOnCompositionEnd = false;

const formulaReferenceEditing = useFormulaReferenceEditing(props.controller);
const resolveFormulaReferenceName = createNamedRangeResolver(props.controller);
const EMPTY_FORMULA_REFERENCES: FormulaReferenceCollection = {
  activeIndex: -1,
  activeReference: null,
  references: [],
};

const isReadOnly = computed(() => props.readOnly === true || props.controller.isEditingLocked === true || (props.readOnly === undefined && props.controller.readOnly));

const hasFormulaTarget = computed(() => {
  const addr = props.controller.activeCellAddress;
  const sf = props.controller.selectedFormulaTarget;
  return !!addr || sf?.kind === "chartSeries";
});

const nameBoxValue = computed(() => {
  const sf = props.controller.selectedFormulaTarget;
  if (sf?.kind === "chartSeries") {
    return `SERIES ${sf.seriesIndex + 1}`;
  }
  return props.controller.activeCellAddress ?? "";
});

// ── Name box ────────────────────────────────────────────────────────────
// The name box lists the workbook's defined names and navigates to the range
// they resolve to; typing an A1 address or range also jumps there, matching
// Excel. The list is a plain combobox so hosts stay free to restyle it.
const nameBoxFocused = ref(false);
const nameBoxDraft = ref("");
const nameBoxActiveIndex = ref(-1);
const definedNames = computed<XlsxDefinedName[]>(() => {
  // The list must recompute when `defineNamedRange()` bumps the workbook
  // revision; the engine's named-range array is not reactive by itself.
  void props.controller.revision;
  return props.controller.definedNames ?? [];
});
// The name box seeds itself with the active cell (`B2`) so a host can read the
// current address. That seed is not a filter: while the draft is an A1 address
// or range, list every defined name (the usual Excel behaviour) instead of
// hiding all of them for not containing "B2".
function isA1AddressQuery(value: string) {
  const trimmed = value.trim();
  return trimmed.length > 0 && parseA1RangeReference(trimmed.replace(/\$/g, "")) !== null;
}
const nameBoxMatches = computed(() => {
  // `defineNamedRange()` updates the engine list and bumps `revision`; without
  // reading it here an open list never notices a name added while it is shown.
  void props.controller.revision;
  const query = nameBoxDraft.value.trim().toLowerCase();
  if (!query || isA1AddressQuery(query)) {
    return definedNames.value;
  }
  return definedNames.value.filter((entry) =>
    entry.name.toLowerCase().includes(query)
  );
});
const showNameBoxList = computed(() => nameBoxFocused.value && nameBoxMatches.value.length > 0);

watch(nameBoxValue, (value) => {
  if (!nameBoxFocused.value) {
    nameBoxDraft.value = value;
  }
}, { immediate: true });

function onNameBoxFocus() {
  nameBoxFocused.value = true;
  nameBoxDraft.value = nameBoxValue.value;
  nameBoxActiveIndex.value = -1;
}

function onNameBoxBlur() {
  nameBoxFocused.value = false;
  nameBoxDraft.value = nameBoxValue.value;
  nameBoxActiveIndex.value = -1;
}

function onNameBoxInput(event: Event) {
  nameBoxDraft.value = (event.target as HTMLInputElement).value;
  nameBoxActiveIndex.value = -1;
}

async function onNameBoxKeydown(event: KeyboardEvent) {
  if (event.key === "ArrowDown" || event.key === "ArrowUp") {
    if (nameBoxMatches.value.length === 0) return;
    event.preventDefault();
    const delta = event.key === "ArrowDown" ? 1 : -1;
    const next = nameBoxActiveIndex.value + delta;
    nameBoxActiveIndex.value = next < 0
      ? nameBoxMatches.value.length - 1
      : next % nameBoxMatches.value.length;
    return;
  }
  if (event.key === "Escape") {
    event.preventDefault();
    nameBoxDraft.value = nameBoxValue.value;
    nameBoxActiveIndex.value = -1;
    (event.target as HTMLInputElement).blur();
    return;
  }
  if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault();
    const active = nameBoxMatches.value[nameBoxActiveIndex.value];
    if (active) {
      await goToDefinedName(active);
    } else {
      await commitNameBoxText(nameBoxDraft.value);
    }
    nameBoxDraft.value = nameBoxValue.value;
    nameBoxActiveIndex.value = -1;
  }
}

async function onNameBoxOption(entry: XlsxDefinedName) {
  if (await goToDefinedName(entry)) {
    nameBoxDraft.value = nameBoxValue.value;
    nameBoxActiveIndex.value = -1;
  }
}

async function selectRangeOnSheet(
  sheetName: string | null | undefined,
  range: { start: { col: number; row: number }; end: { col: number; row: number } },
) {
  const targetSheet = sheetName?.toLowerCase();
  if (targetSheet && targetSheet !== props.controller.activeSheet?.name.toLowerCase()) {
    const index = props.controller.sheets.findIndex(
      (sheet) => sheet.name.toLowerCase() === targetSheet,
    );
    if (index >= 0) {
      props.controller.setActiveSheetIndex(index);
      // The navigation domain still watches `activeTabIndex` and clears the
      // selection when the tab change flushes. Select only after that watcher
      // ran, otherwise a cross-sheet defined name lands on an empty selection.
      await nextTick();
    }
  }
  props.controller.selectRange(range);
}

async function goToDefinedName(entry: XlsxDefinedName) {
  const target = resolveNamedRangeTarget(
    entry.range,
    entry.sheetName ?? props.controller.activeSheet?.name ?? null,
  );
  if (!target) return false;
  await selectRangeOnSheet(target.sheetName, target.range);
  return true;
}

async function commitNameBoxText(text: string) {
  const trimmed = text.trim();
  if (!trimmed) return false;
  const entry = definedNames.value.find(
    (candidate) => candidate.name.toLowerCase() === trimmed.toLowerCase(),
  );
  if (entry) {
    return goToDefinedName(entry);
  }
  const range = parseA1RangeReference(trimmed.replace(/\$/g, ""));
  if (!range) return false;
  props.controller.selectRange(range);
  return true;
}

const barStyle = computed<CSSProperties>(() => {
  if (isEditorChrome.value) {
    return {
      backgroundColor: "var(--office-panel-surface, var(--office-background))",
      borderBottom: "var(--office-hairline) solid var(--office-border)",
      display: "flex",
      alignItems: "center",
      flexShrink: "0",
      padding: "0 10px",
    };
  }
  return {
    alignItems: "center",
    backgroundColor: "var(--office-panel-surface, var(--office-background))",
    borderBottom: "var(--office-hairline) solid var(--office-border)",
    display: "flex",
    flexShrink: "0",
    gap: "6px",
    padding: "0 10px",
  };
});

// ── Formula reference highlighting ────────────────────────────────────
// The references are parsed from the draft at the caret, never from the
// workbook, so typing a half-finished `=SUM(A1:A` stays harmless until commit.
const formulaReferences = computed<FormulaReferenceCollection>(() => {
  if (
    focusedField.value !== "formula"
    || !formulaReferenceEditing.session.active.value
    || formulaReferenceEditing.session.owner.value !== FORMULA_REFERENCE_OWNER_FORMULA_BAR
  ) return EMPTY_FORMULA_REFERENCES;
  return collectFormulaReferences(formulaDraft.value, formulaCaret.value, {
    activeSheetName: props.controller.activeSheet?.name ?? null,
    resolveName: resolveFormulaReferenceName,
  });
});
const showReferenceHighlight = computed(() =>
  formulaReferences.value.references.length > 0 && !isFormulaComposing.value,
);
const formulaReferenceRanges = computed(() => formulaReferences.value.references);
const formulaReferenceRangeList = computed(() =>
  formulaReferenceRanges.value.map((reference) => reference.rangeAddress).join(" "),
);
const activeFormulaReferenceAddress = computed(
  () => formulaReferences.value.activeReference?.rangeAddress ?? "",
);
const referenceSegments = computed(() =>
  formulaReferenceSegments(
    formulaDraft.value,
    formulaReferences.value.references,
    formulaReferences.value.activeIndex,
  ),
);
const referenceLayerStyle = computed<CSSProperties>(() => ({
  alignItems: "center",
  border: isEditorChrome.value ? "0" : "1px solid transparent",
  boxSizing: "border-box",
  color: props.isDark ? "#e4e4e7" : "#18181b",
  display: "flex",
  fontFamily: "var(--office-font-mono)",
  fontSize: "var(--office-text-xs)",
  height: isEditorChrome.value ? "var(--xlsx-formula-editor-field-block-size)" : "26px",
  inset: "0",
  lineHeight: isEditorChrome.value ? "var(--xlsx-formula-editor-field-block-size)" : undefined,
  overflow: "hidden",
  padding: isEditorChrome.value ? "0 6px" : "0 8px",
  pointerEvents: "none",
  position: "absolute",
  whiteSpace: "pre",
}));
const referenceTextStyle = computed<CSSProperties>(() => ({
  display: "inline-block",
  transform: `translateX(${-formulaScrollLeft.value}px)`,
  whiteSpace: "pre",
}));
const formulaInputStyle = computed<CSSProperties>(() => ({
  position: "relative",
  zIndex: "1",
  ...(showReferenceHighlight.value
    ? { caretColor: props.isDark ? "#e4e4e7" : "#18181b", color: "transparent" }
    : {}),
}));
function readFormulaCaret(input: HTMLInputElement | HTMLTextAreaElement | null = formulaInputRef.value): number {
  const value = input?.selectionStart;
  if (typeof value === "number" && Number.isFinite(value)) {
    return Math.max(0, Math.min(value, formulaDraft.value.length));
  }
  return formulaDraft.value.length;
}

function syncFormulaScroll(event?: Event) {
  const input = (event?.target as HTMLInputElement | HTMLTextAreaElement | null) ?? formulaInputRef.value;
  formulaScrollLeft.value = input?.scrollLeft ?? 0;
}

function syncFormulaCaret(event?: Event) {
  const input = (event?.target as HTMLInputElement | HTMLTextAreaElement | null) ?? formulaInputRef.value;
  formulaCaret.value = readFormulaCaret(input);
  syncFormulaScroll();
  if (focusedField.value === "formula") {
    formulaReferenceEditing.update(
      FORMULA_REFERENCE_OWNER_FORMULA_BAR,
      formulaDraft.value,
      formulaCaret.value,
    );
  }
}

// Sync formula draft from controller when not focused
watch(
  () => [props.controller.selectedFormula, props.controller.selectedValue, props.controller.activeCellAddress],
  () => {
    if (focusedField.value === "formula") return;
    formulaDraft.value = props.controller.selectedFormula || props.controller.selectedValue;
  },
  { immediate: true }
);

function onFormulaFocus() {
  formulaInitialValue.value = formulaDraft.value;
  focusedField.value = "formula";
  formulaCaret.value = readFormulaCaret();
  syncFormulaScroll();
  formulaReferenceEditing.begin(
    FORMULA_REFERENCE_OWNER_FORMULA_BAR,
    formulaDraft.value,
    formulaCaret.value,
  );
}

function onFormulaBlur() {
  formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
  commitFormula();
  focusedField.value = null;
}

function onFormulaInput(event: Event) {
  const target = event.target as HTMLInputElement | HTMLTextAreaElement;
  formulaDraft.value = target.value;
  formulaCaret.value = readFormulaCaret(target);
  formulaScrollLeft.value = target.scrollLeft ?? 0;
  formulaReferenceEditing.update(
    FORMULA_REFERENCE_OWNER_FORMULA_BAR,
    formulaDraft.value,
    formulaCaret.value,
  );
}

/** Drops the draft back to the cell's value, like Escape in Excel. */
function cancelFormulaEdit() {
  formulaDraft.value = formulaInitialValue.value;
  formulaCaret.value = formulaDraft.value.length;
  formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
  focusedField.value = null;
  formulaInputRef.value?.blur();
}

function commitFormula(nextFormula?: string) {
  const resolvedFormula = nextFormula ?? formulaDraft.value;
  if (!hasFormulaTarget.value) return;
  if (resolvedFormula === formulaInitialValue.value) return;
  props.controller.setSelectedFormula(resolvedFormula);
  // The blur that follows Enter must not write the same formula a second time.
  formulaInitialValue.value = resolvedFormula;
}

function onFormulaKeydown(event: KeyboardEvent) {
  if (isFormulaComposing.value || event.isComposing || event.keyCode === 229) {
    // Let the IME consume the key. Enter confirms the composition; remember it
    // so the formula is committed once the final composition text is in place.
    if (event.key === "Enter") commitFormulaOnCompositionEnd = true;
    return;
  }

  if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault();
    formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
    commitFormula();
    focusedField.value = null;
    formulaInputRef.value?.blur();
  } else if (event.key === "Escape") {
    event.preventDefault();
    cancelFormulaEdit();
  }
}

function onFormulaCompositionStart() {
  isFormulaComposing.value = true;
  commitFormulaOnCompositionEnd = false;
}

function onFormulaCompositionEnd() {
  isFormulaComposing.value = false;
  if (!commitFormulaOnCompositionEnd) {
    void nextTick(syncFormulaCaret);
    return;
  }
  commitFormulaOnCompositionEnd = false;
  // The final composition text lands via @input before this tick completes.
  void nextTick(() => {
    formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
    commitFormula();
    focusedField.value = null;
    formulaInputRef.value?.blur();
  });
}

watch(isReadOnly, (readOnly) => {
  if (!readOnly) return;
  formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
  if (focusedField.value === "formula") focusedField.value = null;
});

onBeforeUnmount(() => {
  formulaReferenceEditing.end(FORMULA_REFERENCE_OWNER_FORMULA_BAR);
});
</script>

<style scoped>
/*
 * Sleek 32px flush formula bar (GenOffice × Kubai v2).
 * Name box pill + hairline divider + green italic `fx` + clean flex input +
 * compact expand chevron.
 */
.xlsx-formula-bar__group { display: contents; }

.xlsx-formula-bar {
  box-sizing: border-box;
  flex: 1 1 auto;
  inline-size: 100%;
  min-block-size: 32px;
  max-inline-size: 100%;
  min-inline-size: 0;
  overflow: visible;
}

.xlsx-formula-bar--editor {
  --xlsx-formula-editor-field-block-size: 30px;
  box-sizing: border-box;
  min-block-size: 32px;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__group {
  display: flex;
  align-items: center;
  gap: 6px;
  box-sizing: border-box;
  inline-size: 100%;
  max-inline-size: 100%;
  min-inline-size: 0;
  block-size: 31px;
  border: 0;
  border-radius: 0;
  background: transparent;
  overflow: visible;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__name-box-wrap {
  flex: none;
  display: flex;
  align-items: center;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__name-box {
  border: 0;
  border-radius: var(--office-radius-sm);
  opacity: 1;
  block-size: 22px;
  box-sizing: border-box;
  inline-size: 64px;
  min-inline-size: 64px;
  padding: 0 6px;
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-2xs);
  font-weight: 600;
  line-height: 22px;
  text-align: center;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__name-box:focus {
  outline: none;
  box-shadow: var(--office-shadow-xs);
}

.xlsx-formula-bar--editor .xlsx-formula-bar__fx {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: none;
  block-size: 18px;
  inline-size: 28px;
  border: 0;
  border-inline-start: var(--office-hairline) solid var(--office-border);
  padding-inline-start: 4px;
  background: transparent;
  color: var(--office-app-accent);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  font-style: italic;
  font-weight: 700;
  line-height: 1;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__field {
  align-self: stretch;
  flex: 1 1 0%;
  overflow: hidden;
  min-inline-size: 0;
  min-block-size: 0;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__formula-input {
  border: 0;
  border-radius: 0;
  block-size: var(--xlsx-formula-editor-field-block-size);
  box-sizing: border-box;
  padding: 0 6px;
  background: transparent;
  color: var(--office-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  line-height: var(--xlsx-formula-editor-field-block-size);
}

.xlsx-formula-bar--editor .xlsx-formula-bar__formula-input:focus {
  border-color: transparent;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__formula-input:disabled {
  opacity: 1;
}

.xlsx-formula-bar--editor .xlsx-formula-bar__formula-input::placeholder {
  color: color-mix(in oklab, var(--office-muted-foreground) 72%, transparent);
  opacity: 1;
}

.xlsx-formula-bar__name-box {
  background: var(--office-field-bg);
  border: 0;
  border-radius: var(--office-radius-sm);
  color: var(--office-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-2xs);
  font-weight: 600;
  height: 22px;
  outline: none;
  padding: 0 6px;
  text-align: center;
  width: 64px;
  flex-shrink: 0;
}
.xlsx-formula-bar__name-box-wrap { flex-shrink: 0; position: relative; }
.xlsx-formula-bar__name-box-list {
  background: var(--office-popover);
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  box-shadow: var(--office-shadow-pop);
  display: flex;
  flex-direction: column;
  left: 0;
  max-height: 240px;
  min-width: 180px;
  overflow-y: auto;
  position: absolute;
  top: calc(100% + 2px);
  z-index: 40;
}
.xlsx-formula-bar__name-box-option {
  align-items: baseline;
  background: transparent;
  border: 0;
  color: var(--office-popover-foreground);
  cursor: pointer;
  display: flex;
  font: inherit;
  font-size: var(--office-text-xs);
  gap: 8px;
  justify-content: space-between;
  padding: 4px 8px;
  text-align: left;
  white-space: nowrap;
}
.xlsx-formula-bar__name-box-option:hover,
.xlsx-formula-bar__name-box-option--active { background: var(--office-app-accent-soft, var(--office-accent)); color: var(--office-app-accent, var(--office-foreground)); }
.xlsx-formula-bar__name-box-option-scope { color: var(--office-muted-foreground); font-size: var(--office-text-micro, var(--office-text-xs)); }

.xlsx-formula-bar__fx {
  align-items: center;
  color: var(--office-app-accent, var(--office-muted-foreground));
  display: flex;
  flex-shrink: 0;
  font-family: var(--office-font-mono);
  font-size: var(--office-text-2xs, var(--office-text-xs));
  font-style: italic;
  font-weight: 600;
  height: 26px;
  justify-content: center;
  width: 26px;
}

.xlsx-formula-bar__formula-input {
  background: transparent;
  border: 0;
  border-radius: 0;
  color: var(--office-foreground);
  flex: 1;
  font-family: var(--office-font-mono);
  font-size: var(--office-text-xs);
  height: 26px;
  outline: none;
  padding: 0 6px;
  min-width: 0;
  width: 100%;
}

.xlsx-formula-bar__expand-btn {
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  inline-size: 24px;
  block-size: 22px;
  margin-inline-end: 0;
  padding: 0;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
  align-self: center;
}

.xlsx-formula-bar__expand-btn:hover {
  background: var(--office-chrome-card-hover, var(--office-accent));
  color: var(--office-foreground);
}

.xlsx-formula-bar__expand-btn:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent, var(--office-ring));
  outline-offset: -1px;
}

.xlsx-formula-bar__formula-textarea {
  resize: vertical;
  min-block-size: 4.5rem;
  block-size: auto;
  padding-block: 6px;
  line-height: var(--office-leading-sm);
}

.xlsx-formula-bar--expanded.xlsx-formula-bar--editor .xlsx-formula-bar__group {
  block-size: auto;
  min-block-size: 31px;
  align-items: flex-start;
  padding-block: 4px;
}

.xlsx-formula-bar--expanded.xlsx-formula-bar--editor .xlsx-formula-bar__formula-textarea {
  block-size: auto;
  min-block-size: 4.5rem;
  line-height: var(--office-leading-sm);
}

.xlsx-formula-bar--expanded.xlsx-formula-bar--editor .xlsx-formula-bar__fx {
  align-self: flex-start;
  margin-block-start: 2px;
}

.xlsx-formula-bar__field {
  display: flex;
  flex: 1 1 0%;
  min-width: 0;
  min-inline-size: 0;
  position: relative;
}

@container xlsx-viewer (max-width: 480px) {
  .xlsx-formula-bar__name-box,
  .xlsx-formula-bar--editor .xlsx-formula-bar__name-box {
    inline-size: 62px;
    padding: 0 6px;
  }

  .xlsx-formula-bar--editor .xlsx-formula-bar__fx {
    inline-size: 28px;
  }

  .xlsx-formula-bar--editor .xlsx-formula-bar__formula-input {
    padding: 0 6px;
  }
}

.xlsx-formula-bar__reference-layer {
  left: 0;
  right: 0;
  top: 0;
  bottom: 0;
}

.xlsx-formula-bar__reference-text {
  display: inline-block;
  white-space: pre;
}

.xlsx-formula-bar__formula-input:focus {
  border-color: var(--office-app-accent, var(--office-ring));
}

.xlsx-formula-bar__formula-input:disabled {
  opacity: 0.5;
  cursor: not-allowed;
}

@media (pointer: coarse) {
  .xlsx-formula-bar:not(.xlsx-formula-bar--editor) button,
  .xlsx-formula-bar:not(.xlsx-formula-bar--editor) input,
  .xlsx-formula-bar:not(.xlsx-formula-bar--editor) select {
    min-height: 44px;
  }
}
</style>

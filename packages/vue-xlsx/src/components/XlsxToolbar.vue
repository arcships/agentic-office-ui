<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'">
    <!--
      `xlsx-toolbar--dark` stays as a dark-mode marker: the visual-matrix
      harness and the blackbox suites assert it, while every colour now comes
      from the Office tokens the provider sets on this subtree.
    -->
    <OfficeToolbar
      :class="toolbarClasses"
      data-testid="xlsx-toolbar"
    >
      <template #trailing>
        <!--
          Editor chrome: the zoom cluster moves into the editor toolbar row
          (upstream `EditorToolbar` keeps only the workbook theme toggle and the
          actions menu in its 44px app bar). The search panel is still available
          from the app-bar overflow, so the editor keeps the capability without
          adding a resting control upstream does not have.
        -->
        <template v-if="!isEditorChrome">
          <XlsxZoomCluster :controller="controller" />

          <OfficeToolbarSeparator class="xlsx-toolbar__separator" />
        </template>

        <div v-if="!isEditorChrome || searchOpen" class="xlsx-toolbar__search-wrap">
          <OfficeIconButton
            v-if="!isEditorChrome"
            class="xlsx-toolbar__icon-button"
            :label="m.xlsx.toolbar.search"
            size="icon-sm"
            data-testid="xlsx-search-toggle"
            :active="searchOpen"
            :aria-expanded="searchOpen"
            :disabled="controlsDisabled"
            @click="toggleSearch"
          >
            <HugeIcon :icon="Search01Icon" class="xlsx-toolbar__icon" />
          </OfficeIconButton>
          <div v-if="searchOpen" class="xlsx-toolbar__search-panel" data-testid="xlsx-search-panel">
            <OfficeFindBar
              ref="findBarRef"
              :query="searchQuery"
              :status="searchState.status"
              :active-index="searchState.activeIndex"
              :result-count="results.length"
              input-test-id="xlsx-search-input"
              :placeholder="m.xlsx.toolbar.searchPlaceholder"
              :case-sensitive="searchCaseSensitive ?? false"
              :whole-word="searchWholeWord ?? false"
              :regex="searchRegex ?? false"
              :show-replace="!controller.readOnly"
              :replacement="replaceText"
              :replace-disabled="!canReplace"
              :replace-all-disabled="!canReplaceAll"
              :replace-status="replaceStatus"
              @update:query="onSearchQuery"
              @update:case-sensitive="onSearchOption('caseSensitive', $event)"
              @update:whole-word="onSearchOption('wholeWord', $event)"
              @update:regex="onSearchOption('regex', $event)"
              @update:replacement="replaceText = $event"
              @previous="selectRelativeResult(-1)"
              @next="selectRelativeResult(1)"
              @close="closeSearch"
              @replace="replaceActiveMatch"
              @replace-all="replaceAllMatches"
            />
            <div v-if="searchOpen && !controller.readOnly" class="xlsx-toolbar__replace-options">
              <label class="xlsx-toolbar__replace-option">
                <input
                  type="checkbox"
                  data-testid="xlsx-replace-whole-cell"
                  :checked="replaceWholeCell"
                  @change="replaceWholeCell = ($event.target as HTMLInputElement).checked"
                />
                <span>{{ m.common.search.wholeCell }}</span>
              </label>
              <label class="xlsx-toolbar__replace-option">
                <input
                  type="checkbox"
                  data-testid="xlsx-replace-formulas"
                  :checked="replaceFormulas"
                  @change="replaceFormulas = ($event.target as HTMLInputElement).checked"
                />
                <span>{{ m.common.search.formulas }}</span>
              </label>
            </div>
            <div v-if="results.length" class="xlsx-toolbar__search-results">
              <button
                v-for="(result, index) in results"
                :key="`${result.workbookSheetIndex}:${result.address}:${result.start}:${index}`"
                type="button"
                class="xlsx-toolbar__search-result"
                :class="{ active: index === searchState.activeIndex }"
                @click="selectResult(index)"
              >
                <strong>{{ result.sheetName }}!{{ result.address }}</strong>
                <span>
                  {{ result.text.slice(0, result.start) }}<mark>{{ result.text.slice(result.start, result.end) }}</mark>{{ result.text.slice(result.end) }}
                </span>
              </button>
            </div>
          </div>
        </div>

        <OfficeToolbarSeparator v-if="!isEditorChrome" class="xlsx-toolbar__separator" />

        <!-- Upstream `EditorToolbar` app bar: workbook theme toggle, separator, ⋯ menu. -->
        <template v-if="isEditorChrome">
          <OfficeIconButton
            class="xlsx-toolbar__icon-button"
            :label="themeToggleLabel"
            size="icon-sm"
            data-testid="xlsx-workbook-theme"
            :aria-pressed="isDark ? 'true' : 'false'"
            @click="emit('toggleTheme')"
          >
            <HugeIcon :icon="isDark ? Sun03Icon : Moon02Icon" class="xlsx-toolbar__icon" />
          </OfficeIconButton>
          <OfficeToolbarSeparator class="xlsx-toolbar__separator" />
        </template>

        <div ref="actionsRoot" class="xlsx-toolbar__actions-wrap">
          <OfficeIconButton
            class="xlsx-toolbar__icon-button"
            :label="m.xlsx.toolbar.moreActions"
            size="icon-sm"
            data-testid="xlsx-toolbar-actions"
            aria-haspopup="menu"
            :aria-expanded="actionsOpen || hostActionsOpen"
            :active="actionsOpen || hostActionsOpen"
            @click="toggleActions"
          >
            <HugeIcon :icon="MoreHorizontalIcon" class="xlsx-toolbar__icon" />
          </OfficeIconButton>
          <!--
            The editor default menu is the upstream two rows (Download/Upload).
            Repository-only commands live in a host-side panel opened through
            the exposed `openHostActions()`; both sections stay in the DOM so
            hosts and component harnesses can address their test ids.
          -->
          <div
            v-show="actionsOpen || hostActionsOpen"
            class="xlsx-toolbar__menu"
            :class="{
              'xlsx-toolbar__menu--editor': isEditorChrome && !hostActionsOpen,
              'xlsx-toolbar__host-menu': hostActionsOpen,
            }"
            role="menu"
            :aria-label="m.xlsx.toolbar.moreActions"
            data-testid="xlsx-toolbar-menu"
            @keydown="onMenuKeydown"
          >
            <template v-if="!isEditorChrome">
              <div class="xlsx-toolbar__menu-label" role="presentation">
                <span>{{ m.common.chrome.fileName }}</span>
                <span class="xlsx-toolbar__menu-file">{{ displayFileName }}</span>
              </div>
              <div class="xlsx-toolbar__menu-separator" role="separator" />
            </template>
            <div v-show="!hostActionsOpen" class="xlsx-toolbar__menu-section" role="presentation" data-testid="xlsx-toolbar-menu-primary">
              <button
                v-for="action in menuActions"
                :key="action.testId ?? action.label"
                v-show="!action.separator"
                type="button"
                class="xlsx-toolbar__menu-item"
                :role="action.separator ? 'separator' : action.checked === undefined ? 'menuitem' : 'menuitemcheckbox'"
                :aria-checked="action.separator || action.checked === undefined ? undefined : action.checked"
                :data-testid="action.separator ? undefined : action.testId"
                :disabled="action.disabled"
                @click="runAction(action)"
              >
                <HugeIcon v-if="action.hugeicon" :icon="action.hugeicon" class="xlsx-toolbar__menu-icon" />
                <OfficeIcon v-else-if="action.icon" :name="action.icon" />
                <span>{{ action.label }}</span>
              </button>
            </div>
            <div v-show="hostActionsOpen" class="xlsx-toolbar__menu-section" role="presentation" data-testid="xlsx-toolbar-host-menu">
              <button
                v-for="action in hostMenuActions"
                :key="action.testId ?? action.label"
                v-show="!action.separator"
                type="button"
                class="xlsx-toolbar__menu-item"
                :role="action.separator ? 'separator' : action.checked === undefined ? 'menuitem' : 'menuitemcheckbox'"
                :aria-checked="action.separator || action.checked === undefined ? undefined : action.checked"
                :data-testid="action.separator ? undefined : action.testId"
                :disabled="action.disabled"
                @click="runAction(action)"
              >
                <OfficeIcon v-if="action.icon" :name="action.icon" />
                <span>{{ action.label }}</span>
              </button>
            </div>
            <p
              v-if="controller.lastExportWarning"
              class="xlsx-toolbar__export-warning"
              data-testid="xlsx-export-warning"
              role="status"
            >{{ controller.lastExportWarning }}</p>
          </div>
        </div>
      </template>
    </OfficeToolbar>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue";
import { formatOfficeMessage } from "@arcships/office-interaction";
import type { XlsxViewerController } from "@arcships/xlsx-core";
import {
  Download01Icon,
  Moon02Icon,
  MoreHorizontalIcon,
  Search01Icon,
  Sun03Icon,
  Upload01Icon,
} from "@hugeicons/core-free-icons";
import {
  HugeIcon,
  OfficeFindBar,
  OfficeIcon,
  OfficeIconButton,
  OfficeThemeProvider,
  OfficeToolbar,
  OfficeToolbarSeparator,
  type HugeIconData,
  type OfficeIconName,
} from "@arcships/vue-ui";
import { useXlsxSearch, type XlsxSearchOptions, type XlsxSurfaceSearch } from "../composables/useXlsxSearch";
import { useXlsxMessages } from "../i18n";
import type { XlsxAuthoringDialogKind } from "./authoring-dialog";
import XlsxZoomCluster from "./XlsxZoomCluster.vue";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  search?: XlsxSurfaceSearch;
  showUpload?: boolean;
  /**
   * `viewer` (default) is the upstream `/xlsx-viewer` app row: zoom, search and
   * the workbook actions menu. `editor` is the upstream `EditorToolbar` app bar:
   * a 44 px strip with the workbook theme toggle and the actions menu only; the
   * zoom cluster moves into the editor toolbar row and the authoring commands the
   * upstream app bar keeps in its menu land here too.
   */
  variant?: "viewer" | "editor";
}>(), {
  isDark: false,
  search: undefined,
  showUpload: false,
  variant: "viewer",
});

const emit = defineEmits<{
  searchClose: [];
  upload: [];
  toggleTheme: [];
  /** Authoring dialog the app-bar overflow opens (editor chrome only). */
  authoring: [kind: XlsxAuthoringDialogKind];
}>();

const isEditorChrome = computed(() => props.variant === "editor");
const themeToggleLabel = computed(() =>
  props.isDark ? m.value.xlsx.toolbar.useLightWorkbook : m.value.xlsx.toolbar.useDarkWorkbook,
);
const toolbarClasses = computed(() => {
  const classes = ["xlsx-toolbar"];
  if (props.isDark) classes.push("xlsx-toolbar--dark");
  if (isEditorChrome.value) classes.push("xlsx-toolbar--editor");
  return classes.join(" ");
});
const m = useXlsxMessages();
const searchOpen = ref(false);
const findBarRef = ref<InstanceType<typeof OfficeFindBar> | null>(null);
const searchQuery = ref("");
const searchCaseSensitive = ref<boolean | undefined>();
const searchWholeWord = ref<boolean | undefined>();
const searchRegex = ref<boolean | undefined>();
const searchOptions = computed<XlsxSearchOptions>(() => ({
  ...(searchCaseSensitive.value === undefined ? {} : { caseSensitive: searchCaseSensitive.value }),
  ...(searchWholeWord.value === undefined ? {} : { wholeWord: searchWholeWord.value }),
  ...(searchRegex.value === undefined ? {} : { regex: searchRegex.value }),
}));
const ownedSearch = useXlsxSearch(() => props.controller);
const effectiveSearch = computed(() => props.search ?? ownedSearch);
const searchState = computed(() => effectiveSearch.value.searchState.value);
const results = computed(() => searchState.value.matches);

const replaceText = ref("");
const replaceWholeCell = ref(false);
const replaceFormulas = ref(true);
const replaceStatus = ref("");
const activeMatch = computed(() => {
  const match = searchState.value.matches[searchState.value.activeIndex];
  return match;
});
const canReplace = computed(
  () => !props.controller.readOnly && Boolean(activeMatch.value),
);
const canReplaceAll = computed(
  () => !props.controller.readOnly && results.value.length > 0,
);

function replaceMessage(count: number): string {
  if (count <= 0) return m.value.common.search.noResults;
  return formatOfficeMessage(m.value.common.search.replaced, { count });
}

/** Re-run the query so the result list follows the cells the command rewrote. */
async function refreshAfterReplace(): Promise<void> {
  // `useXlsxSearch` drops its results as soon as the workbook revision moves,
  // so wait for that flush and then search again.
  await nextTick();
  if (!searchQuery.value.trim()) return;
  await effectiveSearch.value.search(searchQuery.value, searchOptions.value).catch(() => undefined);
}

async function replaceActiveMatch(): Promise<void> {
  const match = activeMatch.value;
  if (!match || props.controller.readOnly) return;
  const result = props.controller.replaceInSheet(searchQuery.value, replaceText.value, {
    matchCase: searchCaseSensitive.value === true,
    wholeCell: replaceWholeCell.value,
    formula: replaceFormulas.value,
    sheetIndex: match.sheetIndex,
    occurrence: { cell: match.cell, start: match.start, end: match.end },
  });
  replaceStatus.value = replaceMessage(result.replacedOccurrences);
  await refreshAfterReplace();
}

async function replaceAllMatches(): Promise<void> {
  if (props.controller.readOnly || !searchQuery.value.trim()) return;
  const result = props.controller.replaceInSheet(searchQuery.value, replaceText.value, {
    matchCase: searchCaseSensitive.value === true,
    wholeCell: replaceWholeCell.value,
    formula: replaceFormulas.value,
  });
  replaceStatus.value = replaceMessage(result.replacedOccurrences);
  await refreshAfterReplace();
}

const displayFileName = computed(() => props.controller.displayFileName);
const zoomPercent = computed(() => Math.round(props.controller.zoomScale));
/** Upstream disables search while the workbook is loading, failed or empty. */
const controlsDisabled = computed(
  () =>
    Boolean(props.controller.isLoading)
    || Boolean(props.controller.error)
    || (props.controller.sheets?.length ?? 0) === 0,
);

const hasSelection = computed(() => Boolean(props.controller.selection));
const hasActiveCell = computed(() => Boolean(props.controller.activeCell));
const isFrozen = computed(() => Boolean(props.controller.freezePanes));
const isReadOnly = computed(() => props.controller.isEditingLocked === true || props.controller.readOnly === true);

function insertRow(position: "above" | "below"): void {
  const cell = props.controller.activeCell;
  if (!cell) return;
  props.controller.insertRows?.(cell.row + (position === "below" ? 1 : 0));
}

function deleteRow(): void {
  const cell = props.controller.activeCell;
  if (!cell) return;
  props.controller.deleteRows?.(cell.row);
}

function insertColumn(position: "left" | "right"): void {
  const cell = props.controller.activeCell;
  if (!cell) return;
  props.controller.insertColumns?.(cell.col + (position === "right" ? 1 : 0));
}

function deleteColumn(): void {
  const cell = props.controller.activeCell;
  if (!cell) return;
  props.controller.deleteColumns?.(cell.col);
}
function onZoomChange(event: Event): void {
  const value = Number((event.target as HTMLSelectElement).value);
  if (Number.isFinite(value)) props.controller.setZoomScale(value);
}

function toggleSearch(): void {
  if (searchOpen.value) closeSearch();
  else openSearch();
}

function openSearch(): void {
  closeActions();
  searchOpen.value = true;
  void nextTick(() => findBarRef.value?.focus());
}

function closeSearch(): void {
  searchOpen.value = false;
  searchQuery.value = "";
  replaceText.value = "";
  replaceStatus.value = "";
  effectiveSearch.value.clearSearch();
  emit("searchClose");
}

function onSearchQuery(query: string): void {
  searchQuery.value = query;
  replaceStatus.value = "";
  void effectiveSearch.value.search(query, searchOptions.value).catch(() => undefined);
}

function onSearchOption(
  key: "caseSensitive" | "wholeWord" | "regex",
  value: boolean,
): void {
  if (key === "caseSensitive") searchCaseSensitive.value = value;
  else if (key === "wholeWord") searchWholeWord.value = value;
  else searchRegex.value = value;
  if (searchQuery.value.trim()) onSearchQuery(searchQuery.value);
}

function selectRelativeResult(direction: 1 | -1): void {
  if (direction === 1) void effectiveSearch.value.searchNext().catch(() => undefined);
  else void effectiveSearch.value.searchPrevious().catch(() => undefined);
}

function selectResult(index: number): void {
  void effectiveSearch.value.activateSearchMatch(index).catch(() => undefined);
}

watch(() => searchState.value.query, (query) => {
  if (query !== searchQuery.value.trim()) searchQuery.value = query;
});

/**
 * Workbook actions menu.
 *
 * Upstream (`xlsx-viewer.tsx`, `WorkbookFileActionsMenu`) keeps every command
 * that is not zoom or search behind the `...` trigger. The commands and their
 * `data-testid`s are unchanged; only their location moved.
 */
interface ToolbarMenuAction {
  testId?: string;
  label?: string;
  icon?: OfficeIconName;
  hugeicon?: HugeIconData;
  checked?: boolean;
  disabled?: boolean;
  separator?: boolean;
  run?: () => void;
}

const actionsOpen = ref(false);
const hostActionsOpen = ref(false);
const actionsRoot = ref<HTMLElement | null>(null);

const menuActions = computed<ToolbarMenuAction[]>(() => {
  const controller = props.controller;
  const actions: ToolbarMenuAction[] = [];
  const separator = () => actions.push({ separator: true });

  if (isEditorChrome.value) {
    // Upstream `EditorFileActionsMenu`: Download + Upload only.
    actions.push({
      testId: "xlsx-toolbar-download",
      label: m.value.xlsx.toolbar.download,
      hugeicon: Download01Icon,
      disabled: !controller.canExport,
      run: () => controller.exportXlsx(),
    });
    actions.push({
      testId: "xlsx-toolbar-upload",
      label: m.value.xlsx.toolbar.upload,
      hugeicon: Upload01Icon,
      run: () => emit("upload"),
    });
    return actions;
  }

  // Upstream `WorkbookFileActionsMenu`: the viewer overflow starts with the
  // workbook dark-mode checkbox, then the file actions.
  actions.push({
    testId: "xlsx-toolbar-dark-mode",
    label: m.value.xlsx.toolbar.darkMode,
    icon: "moon",
    checked: props.isDark,
    run: () => emit("toggleTheme"),
  });
  separator();

  if (controller.canDownload) {
    actions.push({
      testId: "xlsx-toolbar-download",
      label: m.value.xlsx.toolbar.download,
      icon: "download",
      run: () => controller.download(),
    });
  }
  if (controller.canExport) {
    actions.push({
      testId: "xlsx-toolbar-export",
      label: m.value.xlsx.toolbar.export,
      icon: "save",
      run: () => controller.exportXlsx(),
    });
  }
  if (props.showUpload) {
    actions.push({
      testId: "xlsx-toolbar-upload",
      label: m.value.xlsx.toolbar.upload,
      icon: "upload",
      run: () => emit("upload"),
    });
  }

  if (controller.activeSheet) {
    actions.push({
      testId: "xlsx-toolbar-print-preview",
      label: m.value.xlsx.toolbar.printPreview,
      icon: "printer",
      run: () => controller.openPrintPreview(),
    });
    actions.push({
      testId: "xlsx-toolbar-page-breaks",
      label: m.value.xlsx.toolbar.pageBreaks,
      icon: "layout-grid",
      checked: controller.isPageBreakPreview,
      run: () => controller.setPageBreakPreview(!controller.isPageBreakPreview),
    });
  }
  return actions;
});

/**
 * Commands this repository adds on top of the pinned reference. They are
 * host-side: the default app-bar popup stays the upstream two-row menu and a
 * host opens this panel through `openHostActions()`.
 */
const hostMenuActions = computed<ToolbarMenuAction[]>(() => {
  if (!isEditorChrome.value) return [];
  const controller = props.controller;
  const actions: ToolbarMenuAction[] = [];
  const separator = () => actions.push({ separator: true });

  actions.push(
    { testId: "xlsx-toolbar-search", label: m.value.xlsx.toolbar.search, icon: "search", disabled: controlsDisabled.value, run: () => openSearch() },
    { testId: "xlsx-toolbar-page-setup", label: m.value.xlsx.toolbar.pageSetup, icon: "layout-grid", disabled: Boolean(controller.isEditingLocked), run: () => emit("authoring", "pageSetup") },
    { testId: "xlsx-toolbar-names", label: m.value.xlsx.toolbar.nameManager, icon: "list", disabled: Boolean(controller.isEditingLocked), run: () => emit("authoring", "names") },
    { testId: "xlsx-toolbar-number-format", label: m.value.xlsx.toolbar.numberFormatDialog, icon: "hash", disabled: Boolean(controller.isEditingLocked) || !controller.activeCell, run: () => emit("authoring", "numberFormat") },
  );
  separator();
  actions.push(
    { testId: "xlsx-toolbar-cut", label: m.value.xlsx.ribbon.cut, icon: "copy", disabled: !hasSelection.value || isReadOnly.value, run: () => controller.cutSelection?.() },
    { testId: "xlsx-toolbar-copy", label: m.value.xlsx.ribbon.copy, icon: "copy", disabled: !hasSelection.value || isReadOnly.value, run: () => void controller.copySelectionToClipboard?.() },
    { testId: "xlsx-toolbar-paste", label: m.value.xlsx.ribbon.paste, icon: "copy", disabled: !hasActiveCell.value || isReadOnly.value, run: () => void controller.pasteFromClipboard?.() },
    { testId: "xlsx-toolbar-paste-special", label: m.value.xlsx.ribbon.pasteSpecial, icon: "copy", disabled: !hasSelection.value || isReadOnly.value, run: () => emit("authoring", "pasteSpecial") },
  );
  separator();
  actions.push(
    { testId: "xlsx-toolbar-insert-row-above", label: m.value.xlsx.ribbon.insertRowAbove, icon: "plus", disabled: !hasActiveCell.value || isReadOnly.value, run: () => insertRow("above") },
    { testId: "xlsx-toolbar-insert-row-below", label: m.value.xlsx.ribbon.insertRowBelow, icon: "plus", disabled: !hasActiveCell.value || isReadOnly.value, run: () => insertRow("below") },
    { testId: "xlsx-toolbar-delete-row", label: m.value.xlsx.ribbon.deleteRow, icon: "trash-2", disabled: !hasActiveCell.value || isReadOnly.value, run: () => deleteRow() },
    { testId: "xlsx-toolbar-insert-column-left", label: m.value.xlsx.ribbon.insertColumnLeft, icon: "plus", disabled: !hasActiveCell.value || isReadOnly.value, run: () => insertColumn("left") },
    { testId: "xlsx-toolbar-insert-column-right", label: m.value.xlsx.ribbon.insertColumnRight, icon: "plus", disabled: !hasActiveCell.value || isReadOnly.value, run: () => insertColumn("right") },
    { testId: "xlsx-toolbar-delete-column", label: m.value.xlsx.ribbon.deleteColumn, icon: "trash-2", disabled: !hasActiveCell.value || isReadOnly.value, run: () => deleteColumn() },
  );
  separator();
  actions.push(
    { testId: "xlsx-toolbar-chart", label: m.value.xlsx.authoring.chart.title, icon: "image", disabled: isReadOnly.value, run: () => emit("authoring", "chart") },
    { testId: "xlsx-toolbar-comment", label: m.value.xlsx.authoring.comment.title, icon: "sticky-note", disabled: isReadOnly.value, run: () => emit("authoring", "comment") },
    { testId: "xlsx-toolbar-hyperlink", label: m.value.xlsx.authoring.hyperlink.title, icon: "link", disabled: isReadOnly.value, run: () => emit("authoring", "hyperlink") },
    { testId: "xlsx-toolbar-table", label: m.value.xlsx.authoring.table.title, icon: "table", disabled: isReadOnly.value, run: () => emit("authoring", "table") },
    { testId: "xlsx-toolbar-conditional", label: m.value.xlsx.authoring.conditional.title, icon: "settings", disabled: isReadOnly.value, run: () => emit("authoring", "conditional") },
    { testId: "xlsx-toolbar-validation", label: m.value.xlsx.authoring.validation.title, icon: "settings", disabled: isReadOnly.value, run: () => emit("authoring", "validation") },
    { testId: "xlsx-toolbar-freeze", label: isFrozen.value ? m.value.xlsx.authoring.freeze.unfreeze : m.value.xlsx.authoring.freeze.freezeHere, icon: "layout-grid", disabled: isReadOnly.value, run: () => controller.toggleFreezePanesAtActiveCell?.() },
  );
  separator();
  if (controller.activeSheet) {
    actions.push(
      { testId: "xlsx-toolbar-print-preview", label: m.value.xlsx.toolbar.printPreview, icon: "printer", run: () => controller.openPrintPreview() },
      { testId: "xlsx-toolbar-page-breaks", label: m.value.xlsx.toolbar.pageBreaks, icon: "layout-grid", checked: controller.isPageBreakPreview, run: () => controller.setPageBreakPreview(!controller.isPageBreakPreview) },
    );
  }
  return actions;
});

function openActions(): void {
  closeSearch();
  hostActionsOpen.value = false;
  actionsOpen.value = true;
}

function closeActions(): void {
  const wasOpen = actionsOpen.value || hostActionsOpen.value;
  actionsOpen.value = false;
  hostActionsOpen.value = false;
  if (wasOpen) void nextTick(() => focusActionsTrigger());
}

function openHostActions(): void {
  closeSearch();
  actionsOpen.value = false;
  hostActionsOpen.value = true;
}

function closeHostActions(): void {
  closeActions();
}

function toggleActions(): void {
  if (actionsOpen.value) closeActions();
  else openActions();
}

function focusActionsTrigger(): void {
  const root = actionsRoot.value;
  if (!root || typeof root.querySelector !== "function") return;
  root.querySelector<HTMLButtonElement>("[data-testid='xlsx-toolbar-actions']")?.focus();
}

function runAction(action: ToolbarMenuAction): void {
  if (action.disabled || action.separator) return;
  actionsOpen.value = false;
  hostActionsOpen.value = false;
  action.run?.();
  void nextTick(() => focusActionsTrigger());
}

function menuItems(): HTMLButtonElement[] {
  const root = actionsRoot.value;
  if (!root || typeof root.querySelectorAll !== "function") return [];
  return Array.from(
    root.querySelectorAll<HTMLButtonElement>(".xlsx-toolbar__menu-item:not(:disabled):not([role='separator'])"),
  ).filter((element) => element.getClientRects().length > 0 || element.offsetParent !== null);
}

function onMenuKeydown(event: KeyboardEvent): void {
  const items = menuItems();
  if (!items.length) return;
  const current = items.indexOf(event.target as HTMLButtonElement);
  switch (event.key) {
    case "Escape":
      event.preventDefault();
      closeActions();
      break;
    case "Tab":
      closeActions();
      break;
    case "ArrowDown":
      event.preventDefault();
      items[(current + 1 + items.length) % items.length]?.focus();
      break;
    case "ArrowUp":
      event.preventDefault();
      items[(current - 1 + items.length) % items.length]?.focus();
      break;
    case "Home":
      event.preventDefault();
      items[0]?.focus();
      break;
    case "End":
      event.preventDefault();
      items[items.length - 1]?.focus();
      break;
    default:
      break;
  }
}

/** Close the menu on a pointer press outside the trigger/panel pair. */
function onDocumentPointerDown(event: PointerEvent): void {
  if (!actionsOpen.value && !hostActionsOpen.value) return;
  const root = actionsRoot.value;
  const target = event.target as Node | null;
  if (!root || !target || root.contains(target)) return;
  actionsOpen.value = false;
  hostActionsOpen.value = false;
}

watch([actionsOpen, hostActionsOpen], ([primaryOpen, hostOpen]) => {
  if (typeof document === "undefined") return;
  const method = primaryOpen || hostOpen ? "addEventListener" : "removeEventListener";
  if (typeof document[method] !== "function") return;
  document[method]("pointerdown", onDocumentPointerDown as EventListener);
});

onBeforeUnmount(() => {
  if (typeof document !== "undefined" && typeof document.removeEventListener === "function") {
    document.removeEventListener("pointerdown", onDocumentPointerDown as EventListener);
  }
});

defineExpose({ openSearch, closeSearch, openActions, closeActions, openHostActions, closeHostActions });
</script>

<style scoped>
/*
 * Layout source: `tools/extend-reference/src/vendor/extend/xlsx-toolbar.tsx`
 * (Extend `WorkbookToolbar`, pinned 70fe70c6) — `min-h-12 flex-wrap px-3 py-2
 * gap-2 border-b`, a `gap-1` cluster on the right, then zoom / separator /
 * search / separator / workbook actions. The shared `OfficeToolbar` supplies
 * exactly that shell, so this block only covers the spreadsheet-specific
 * pieces (zoom select, search popover, actions menu).
 */
.xlsx-toolbar {
  /* A chrome row never shrinks: the viewer is a flex column and a squeezed
   * toolbar would clip a wrapped second row instead of growing. */
  flex: 0 0 auto;
}

/*
 * Upstream's row inherits the page type scale (16px / 24px) while the shared
 * `OfficeToolbar` sets `text-sm`; keep the row's own metrics at the reference
 * values so the computed style and the wrapped-line height match.
 */
.xlsx-toolbar.office-toolbar {
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
}

/*
 * The toolbar has no leading cluster, and an empty flex item still takes a
 * wrapped line of its own (plus the row gap) on a narrow host. Hide it while it
 * is empty so the row is one line, exactly like the reference's single
 * `ml-auto` cluster.
 */
.xlsx-toolbar :deep(.office-toolbar__leading:empty) {
  display: none;
}

/* Upstream's cluster is `ml-auto`: the row is right-aligned even when the
 * leading cluster is not rendered. */
.xlsx-toolbar :deep(.office-toolbar__trailing) {
  margin-inline-start: auto;
}

.xlsx-toolbar__icon {
  display: block;
  flex-shrink: 0;
  opacity: 0.8;
}

/*
 * Editor app bar (upstream `EditorToolbar`): `min-h-11` = 44 px with a single 1 px
 * rule, an empty flexible leading spacer and the theme/actions cluster on the
 * right. The viewer row keeps its own 48 px metrics.
 */
.xlsx-toolbar--editor.office-toolbar {
  min-block-size: 2.75rem;
  padding: 0 var(--office-ui-space-3, 0.75rem);
}

.xlsx-toolbar__search-wrap {
  position: relative;
  display: inline-flex;
}

.xlsx-toolbar__search-panel {
  background: var(--office-popover, #fff);
  border: var(--office-border-width, 1px) solid var(--office-border, #e4e4e7);
  border-radius: var(--office-radius-lg, 0.625rem);
  box-shadow:
    0 12px 32px color-mix(in oklab, var(--office-foreground, #18181b) 16%, transparent);
  color: var(--office-popover-foreground, #18181b);
  padding: var(--office-ui-space-3, 0.75rem);
  position: absolute;
  inset-block-start: 32px;
  inset-inline-end: 0;
  inline-size: 288px;
  z-index: 40;
}

.xlsx-toolbar__search-panel label {
  display: flex;
  flex-direction: column;
  font-size: var(--office-text-xs);
  font-weight: 600;
  gap: 6px;
}

.xlsx-toolbar__search-panel input:not([type="checkbox"]) {
  background: var(--office-background, #fff);
  border: var(--office-border-width, 1px) solid var(--office-input, #d4d4d8);
  border-radius: var(--office-radius-md, 0.5rem);
  color: inherit;
  font: inherit;
  height: 34px;
  padding-inline: 10px;
}

.xlsx-toolbar__search-panel input:focus-visible {
  border-color: var(--office-ring, #a1a1aa);
  outline: 2px solid color-mix(in oklab, var(--office-ring, #a1a1aa) 40%, transparent);
  outline-offset: var(--office-ring-offset-width, 1px);
}

.xlsx-toolbar__search-results {
  max-height: 240px;
  overflow: auto;
}

.xlsx-toolbar__search-result {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: var(--office-radius-sm);
  color: inherit;
  cursor: pointer;
  display: flex;
  font: inherit;
  gap: var(--office-ui-space-2, 0.5rem);
  padding: 7px 8px;
  text-align: start;
  inline-size: 100%;
}

.xlsx-toolbar__search-result:hover,
.xlsx-toolbar__search-result.active {
  background: var(--office-accent, #f4f4f5);
}

.xlsx-toolbar__search-result strong {
  flex: 0 0 96px;
  font-size: var(--office-text-xs);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-toolbar__search-result span {
  font-size: var(--office-text-xs);
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-toolbar__search-result mark {
  background: color-mix(in oklab, var(--office-warning, #fde047) 70%, transparent);
  color: inherit;
  padding: 0;
}

.xlsx-toolbar__replace-options {
  display: flex;
  flex-wrap: wrap;
  gap: 10px;
  padding-block-start: 8px;
}

.xlsx-toolbar__replace-option {
  align-items: center;
  display: flex;
  flex-direction: row;
  font-size: var(--office-text-xs);
  gap: 5px;
}

.xlsx-toolbar__search-panel .xlsx-toolbar__replace-option {
  flex-direction: row;
}

.xlsx-toolbar__replace-option input {
  height: 14px;
  width: 14px;
}

/* ── Workbook actions menu (upstream `WorkbookFileActionsMenu`) ──────────── */
.xlsx-toolbar__actions-wrap {
  position: relative;
  display: inline-flex;
}

.xlsx-toolbar__menu {
  position: absolute;
  inset-block-start: calc(var(--office-ui-height-sm) + var(--office-ui-space-1));
  inset-inline-end: 0;
  z-index: 40;
  display: flex;
  max-block-size: none;
  min-inline-size: 13rem;
  flex-direction: column;
  gap: 0;
  overflow-y: auto;
  padding: 4px;
  border: var(--office-border-width, 1px) solid var(--office-border, #e4e4e7);
  border-radius: var(--office-radius-lg, 0.625rem);
  background: var(--office-popover, #fff);
  color: var(--office-popover-foreground, #18181b);
  box-shadow: var(--office-ui-shadow-lg, var(--office-shadow-md));
}

/* Upstream `EditorFileActionsMenu`: w-40 = 160px, no max-height. */
.xlsx-toolbar__menu--editor {
  inline-size: 10rem;
  min-inline-size: 10rem;
}

/* Host-side command catalog; opened through `openHostActions()`. */
.xlsx-toolbar__host-menu {
  min-inline-size: 13rem;
  max-block-size: calc(100dvh - 64px);
}

.xlsx-toolbar__menu-section {
  display: flex;
  flex-direction: column;
  gap: 0;
}

.xlsx-toolbar__menu-label {
  display: flex;
  min-inline-size: 0;
  flex-direction: column;
  gap: 2px;
  padding: 6px 8px;
  color: var(--office-muted-foreground, #52525b);
  font-size: var(--office-text-xs);
}

.xlsx-toolbar__menu-file {
  overflow: hidden;
  color: var(--office-foreground, #18181b);
  font-size: var(--office-text-sm);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-toolbar__menu-separator {
  block-size: var(--office-border-width, 1px);
  margin: 4px -4px;
  background: var(--office-border, #e4e4e7);
}

.xlsx-toolbar__menu-item {
  display: flex;
  align-items: center;
  gap: var(--office-ui-space-2, 0.5rem);
  box-sizing: border-box;
  inline-size: 100%;
  min-block-size: var(--office-ui-height-sm);
  padding: 4px 8px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: inherit;
  font: inherit;
  font-size: var(--office-text-base);
  line-height: var(--office-leading-base);
  text-align: start;
  cursor: pointer;
}

@media (min-width: 640px) {
  .xlsx-toolbar__menu-item {
    font-size: var(--office-text-sm);
    line-height: var(--office-leading-sm);
  }
}

.xlsx-toolbar__menu-icon {
  display: block;
  flex: none;
  inline-size: var(--office-icon-size);
  block-size: var(--office-icon-size);
}

.xlsx-toolbar__menu-item:hover:not(:disabled),
.xlsx-toolbar__menu-item:focus-visible {
  background: var(--office-accent, #f4f4f5);
  outline: none;
}

.xlsx-toolbar__menu-item:disabled {
  cursor: not-allowed;
  opacity: 0.64;
}

.xlsx-toolbar__menu-item .office-icon {
  flex: none;
  opacity: 0.8;
}

.xlsx-toolbar__export-warning {
  margin: 0;
  padding: 6px 8px;
  color: var(--office-warning-foreground);
  font-size: var(--office-text-xs);
}

/*
 * Narrow hosts: the actions cluster scrolls instead of growing the row past
 * the grid, and the popovers stay inside the viewport.
 */
@container xlsx-viewer (max-width: 620px) {
  .xlsx-toolbar__search-wrap,
  .xlsx-toolbar__actions-wrap {
    position: static;
  }

  .xlsx-toolbar__search-panel {
    inline-size: min(288px, calc(100vw - 24px));
  }
}

@media (pointer: coarse) {
  .xlsx-toolbar__search-panel input:not([type="checkbox"]),
  .xlsx-toolbar__search-result {
    min-height: 44px;
  }

  .xlsx-toolbar__search-result {
    padding-block: 10px;
  }
}
</style>

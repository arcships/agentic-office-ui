<template>
  <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'" app="xlsx">
  <div
    v-if="controller.tabs.length > 1 || showSingleSheetTabs"
    ref="stripRef"
    class="xlsx-sheettabs"
    :class="{ 'xlsx-sheettabs--actions': showSheetActions }"
    data-testid="xlsx-sheet-tabs"
  >
    <button
      type="button"
      class="xlsx-sheettabs__icon-btn"
      data-testid="xlsx-sheet-directory-toggle"
      :title="m.xlsx.sheetTabs.tabListLabel"
      :aria-label="m.xlsx.sheetTabs.tabListLabel"
      :aria-expanded="directoryOpen ? 'true' : 'false'"
      @click="toggleDirectory"
    >
      <OfficeIcon name="list" :size="13" />
    </button>
    <button
      v-if="!isReadOnly"
      type="button"
      class="xlsx-sheettabs__icon-btn"
      data-testid="xlsx-sheet-add-quick"
      :title="m.xlsx.sheetTabs.add"
      :aria-label="m.xlsx.sheetTabs.add"
      @click="controller.addSheet?.()"
    >
      <OfficeIcon name="plus" :size="13" />
    </button>
    <button
      v-if="showSheetActions"
      type="button"
      class="xlsx-sheettabs__nav-btn"
      :disabled="activeTabIndex <= 0"
      :title="m.xlsx.sheetTabs.previous"
      :aria-label="m.xlsx.sheetTabs.previous"
      @click="prevTab"
    >
      <OfficeIcon name="chevron-left" :size="15" />
    </button>
    <div
      v-if="directoryOpen"
      class="xlsx-sheettabs__directory"
      role="menu"
      data-testid="xlsx-sheet-directory"
      :style="directoryStyle"
    >
      <button
        v-for="(tab, idx) in controller.tabs"
        :key="`dir-${tab.id ?? idx}`"
        type="button"
        role="menuitem"
        class="xlsx-sheettabs__menu-item xlsx-sheettabs__dir-item"
        :class="{ 'xlsx-sheettabs__dir-item--active': idx === activeTabIndex }"
        @click="selectFromDirectory(idx)"
      >
        <span class="xlsx-sheettabs__tab-dot" :style="{ backgroundColor: sheetTabColor(idx) }" aria-hidden="true" />
        <span>{{ tab.name }}</span>
      </button>
    </div>
    <div
      class="xlsx-sheettabs__scroll-area"
      :data-has-overflow-x="overflowing ? '' : undefined"
    >
    <div
      ref="scrollRef"
      class="xlsx-sheettabs__scroll"
      :data-has-overflow-x="overflowing ? '' : undefined"
      @scroll="onScroll"
    >
    <div class="xlsx-sheettabs__row">
    <div
      ref="listRef"
      class="xlsx-sheettabs__list"
      role="tablist"
      aria-orientation="horizontal"
      :aria-label="m.xlsx.sheetTabs.tabListLabel"
    >
      <div
        v-for="(tab, index) in controller.tabs"
        :key="tab.id ?? index"
        class="xlsx-sheettabs__tab-wrapper"
        :class="{
          'xlsx-sheettabs__tab-wrapper--draggable': canMoveSheets,
          'xlsx-sheettabs__tab-wrapper--dragging': draggingTabIndex === index,
        }"
        :data-dragging="draggingTabIndex === index ? 'true' : undefined"
        :draggable="canMoveSheets && renamingTabIndex !== index"
        :ref="(el) => setTabWrapperRef(index, el)"
        @dragstart="onTabDragStart(index, $event)"
        @dragover="onTabDragOver(index, $event)"
        @drop="onTabDrop(index, $event)"
        @dragend="cancelDrag"
        @focusin="onTabFocus(index)"
        @focusout="onTabFocusOut(index)"
        @keydown="onTabDragKeydown"
        @mouseenter="onTabHover(index, $event)"
        @mouseleave="onTabLeave"
        @contextmenu="onTabContextMenu(index, $event)"
      >
        <div
          v-if="dropSlot === index || (dropSlot === controller.tabs.length && index === controller.tabs.length - 1)"
          class="xlsx-sheettabs__drop-indicator"
          :class="{ 'xlsx-sheettabs__drop-indicator--after': dropSlot === controller.tabs.length }"
          data-testid="xlsx-sheet-drop-indicator"
          :data-drop-slot="dropSlot"
          aria-hidden="true"
        />
        <input
          v-if="renamingTabIndex === index"
          ref="renameInputRef"
          class="xlsx-sheettabs__rename-input"
          data-testid="xlsx-sheet-rename-input"
          type="text"
          :aria-invalid="renameError ? 'true' : 'false'"
          :aria-label="m.xlsx.sheetTabs.renameLabel"
          :maxlength="maxSheetNameLength"
          :style="renameInputStyle(index)"
          :value="renameDraft"
          @blur="onRenameBlur"
          @click.stop
          @dblclick.stop
          @input="onRenameInput"
          @keydown.enter.prevent.stop="commitRename"
          @keydown.esc.prevent.stop="cancelRename"
        />
        <button
          v-else
          :ref="(el) => setTabButtonRef(index, el)"
          :id="tabDomId(index)"
          class="xlsx-sheettabs__tab"
          data-testid="xlsx-sheet-tab"
          :data-sheet-name="tab.name"
          :data-visibility="tab.kind === 'sheet' ? tab.visibility ?? 'visible' : undefined"
          role="tab"
          :aria-selected="index === activeTabIndex"
          :aria-controls="panelId"
          :tabindex="tabStopIndex(index)"
          :class="{
            'xlsx-sheettabs__tab--active': index === activeTabIndex,
            'xlsx-sheettabs__tab--hidden': canManageSheets && tab.kind === 'sheet' && tab.visibility === 'hidden',
          }"
          :title="tabTitle(tab)"
          @click="onTabClick(index)"
          @dblclick="onTabDblClick(tab, index)"
          @keydown="onTabKeydown(index, tab, $event)"
        >
          <span class="xlsx-sheettabs__tab-dot" :style="{ backgroundColor: sheetTabColor(index) }" aria-hidden="true" />
          <span class="xlsx-sheettabs__tab-name">{{ tab.name }}</span>
        </button>
        <button
          v-if="canManageSheets && tab.kind === 'sheet' && tab.visibility === 'hidden'"
          type="button"
          class="xlsx-sheettabs__unhide-btn"
          data-testid="xlsx-unhide-sheet-tab"
          :data-sheet-name="tab.name"
          :title="m.xlsx.sheetTabs.unhide"
          :aria-label="`${m.xlsx.sheetTabs.unhide} ${tab.name}`"
          @click.stop="unhideTabFromStrip(tab)"
        >
          <OfficeIcon name="eye" :size="14" />
        </button>
        <div
          v-if="hoveredTabIndex === index && renamingTabIndex !== index && thumbnailComputed[index]"
          class="xlsx-sheettabs__thumbnail"
          :style="thumbnailPopupStyle"
        >
          <div class="xlsx-sheettabs__thumbnail-media">
            <canvas
              :ref="(el) => setThumbnailCanvas(index, el)"
              :height="thumbnailComputed[index]?.height"
              :width="thumbnailComputed[index]?.width"
            />
          </div>
        </div>
      </div>
      <button
        v-if="showSheetActions && !isReadOnly"
        type="button"
        class="xlsx-sheettabs__add-btn"
        data-testid="xlsx-add-sheet"
        :title="m.xlsx.sheetTabs.add"
        :aria-label="m.xlsx.sheetTabs.add"
        @click="controller.addSheet()"
      >
        <OfficeIcon name="plus" :size="15" />
      </button>
      <button
        v-if="showSheetActions && !isReadOnly"
        type="button"
        class="xlsx-sheettabs__remove-btn"
        data-testid="xlsx-remove-sheet"
        :disabled="!canRemoveActiveSheet"
        :title="m.xlsx.sheetTabs.remove"
        :aria-label="m.xlsx.sheetTabs.remove"
        @click="removeActiveSheet"
      >
        <OfficeIcon name="trash" :size="15" />
      </button>
    </div>
    </div>
    </div>
    <div
      v-if="showScrollbar && overflowing && scrollbarVisible"
      class="xlsx-sheettabs__scrollbar"
      aria-hidden="true"
    >
      <div class="xlsx-sheettabs__scrollbar-thumb" :style="scrollbarThumbStyle" />
    </div>
    </div>
    <button
      v-if="showSheetActions"
      type="button"
      class="xlsx-sheettabs__nav-btn"
      :disabled="activeTabIndex >= controller.tabs.length - 1"
      :title="m.xlsx.sheetTabs.next"
      :aria-label="m.xlsx.sheetTabs.next"
      @click="nextTab"
    >
      <OfficeIcon name="chevron-right" :size="15" />
    </button>
    <div
      v-if="renameError"
      class="xlsx-sheettabs__rename-error"
      data-testid="xlsx-sheet-rename-error"
      role="alert"
      :style="renameErrorStyle"
    >
      {{ renameError }}
    </div>
    <div
      v-if="moveError"
      class="xlsx-sheettabs__rename-error"
      data-testid="xlsx-sheet-move-error"
      role="alert"
      :style="moveErrorStyle"
    >
      {{ moveError }}
    </div>
    <div
      v-if="visibilityError"
      class="xlsx-sheettabs__rename-error"
      data-testid="xlsx-sheet-visibility-error"
      role="alert"
      :style="visibilityErrorStyle"
    >
      {{ visibilityError }}
    </div>
    <div
      v-if="tabMenu"
      class="xlsx-sheettabs__menu-backdrop"
      data-testid="xlsx-sheet-tab-menu-backdrop"
      @contextmenu.prevent="closeTabMenu"
      @pointerdown="closeTabMenu"
    />
    <div
      v-if="tabMenu"
      class="xlsx-sheettabs__menu"
      data-testid="xlsx-sheet-tab-menu"
      role="menu"
      :aria-label="m.xlsx.sheetTabs.menuLabel"
      :style="tabMenuStyle"
      @keydown.esc="closeTabMenu"
    >
      <button
        v-if="!isReadOnly"
        type="button"
        class="xlsx-sheettabs__menu-item"
        data-testid="xlsx-insert-sheet"
        role="menuitem"
        @click="insertSheetFromMenu"
      >
        {{ m.xlsx.sheetTabs.add }}
      </button>
      <button
        v-if="!isReadOnly"
        type="button"
        class="xlsx-sheettabs__menu-item"
        data-testid="xlsx-delete-sheet"
        role="menuitem"
        :disabled="!canRemoveActiveSheet"
        @click="deleteSheetFromMenu"
      >
        {{ m.xlsx.sheetTabs.remove }}
      </button>
      <div class="xlsx-sheettabs__menu-separator" role="separator" />
      <button
        type="button"
        class="xlsx-sheettabs__menu-item"
        data-testid="xlsx-rename-sheet"
        role="menuitem"
        @click="renameFromMenu"
      >
        {{ m.xlsx.sheetTabs.rename }}
      </button>
      <button
        type="button"
        class="xlsx-sheettabs__menu-item"
        data-testid="xlsx-hide-sheet"
        role="menuitem"
        :disabled="!canHideMenuTab"
        @click="hideFromMenu"
      >
        {{ m.xlsx.sheetTabs.hide }}
      </button>
      <button
        type="button"
        class="xlsx-sheettabs__menu-item"
        data-testid="xlsx-unhide-menu"
        role="menuitem"
        aria-haspopup="menu"
        :aria-expanded="unhideMenuOpen ? 'true' : 'false'"
        :disabled="controller.hiddenSheets.length === 0"
        @click="toggleUnhideMenu"
      >
        {{ m.xlsx.sheetTabs.unhide }}
      </button>
      <div
        v-if="unhideMenuOpen"
        class="xlsx-sheettabs__submenu"
        data-testid="xlsx-unhide-sheet-menu"
        role="menu"
        :aria-label="m.xlsx.sheetTabs.unhide"
      >
        <button
          v-for="sheet in controller.hiddenSheets"
          :key="sheet.workbookSheetIndex"
          type="button"
          class="xlsx-sheettabs__menu-item xlsx-sheettabs__menu-item--submenu"
          data-testid="xlsx-unhide-sheet"
          :data-sheet-name="sheet.name"
          role="menuitem"
          @click="unhideFromMenu(sheet)"
        >
          {{ sheet.name }}
        </button>
        <span
          v-if="controller.hiddenSheets.length === 0"
          class="xlsx-sheettabs__menu-empty"
        >
          {{ m.xlsx.sheetTabs.noHiddenSheets }}
        </span>
      </div>
    </div>
  </div>
  </OfficeThemeProvider>
</template>

<script setup lang="ts">
import { computed, ref, watch, nextTick, onMounted, onUnmounted, type CSSProperties } from "vue";
import type {
  XlsxHiddenSheet,
  XlsxSheetNameIssue,
  XlsxViewerController,
  XlsxWorkbookTab,
  XlsxSheetThumbnail,
  UseXlsxViewerThumbnailsOptions,
} from "@arcships/xlsx-core";
import { XLSX_MAX_SHEET_NAME_LENGTH } from "@arcships/xlsx-core";
import { useXlsxViewerThumbnails } from "../composables/useXlsxViewerThumbnails";
import { OfficeIcon, OfficeThemeProvider } from "@arcships/vue-ui";
import { useXlsxMessages } from "../i18n";
import { nextXlsxDomId } from "./dom-ids";

const props = withDefaults(defineProps<{
  controller: XlsxViewerController;
  isDark?: boolean;
  readOnly?: boolean;
  /** DOM id of the worksheet panel this tab strip controls, used by `aria-controls`. */
  panelId?: string;
  thumbnailOptions?: UseXlsxViewerThumbnailsOptions;
  /**
   * Render Excel's extra sheet controls (previous/next arrows, add and remove
   * buttons). Off by default: the pinned Extend strip only shows the sheet
   * tabs and scrolls horizontally; hosts that keep the older Excel chrome can
   * turn it back on.
   */
  showSheetActions?: boolean;
  /**
   * Enables the subject-only sheet-management affordances: drag/reorder, tab
   * context menu, double-click rename and the hidden-sheet unhide control.
   * Off by default so the resting strip stays upstream-shaped; hosts that keep
   * Excel's management surface opt in. The prev/next and add/remove buttons
   * remain controlled separately by `showSheetActions`.
   */
  enableSheetManagement?: boolean;
  /**
   * Renders the transient horizontal scrollbar while the strip is scrolling.
   * On by default to match the upstream ScrollArea; hosts that hide native
   * scrollbars can opt out.
   */
  showScrollbar?: boolean;
  /**
   * Keeps a single-sheet strip visible. Off by default because upstream returns
   * `null` for a workbook with one sheet; hosts that want Excel's one-tab row
   * can opt in.
   */
  showSingleSheetTabs?: boolean;
}>(), {
  isDark: false,
  readOnly: false,
  panelId: undefined,
  thumbnailOptions: undefined,
  showSheetActions: false,
  enableSheetManagement: false,
  showScrollbar: true,
  showSingleSheetTabs: false,
});

const activeTabIndex = computed(() => props.controller.activeTabIndex);
const isReadOnly = computed(() => props.controller.isEditingLocked === true || props.controller.readOnly || props.readOnly === true);
// Renaming a protected sheet is allowed, like Excel; only read-only mode blocks it.
const canRenameSheets = computed(() => props.controller.readOnly !== true && props.readOnly !== true);
// Hiding, unhiding and renaming are worksheet management actions; sheet
// protection does not block them, matching Excel. The management UI itself is
// a host opt-in and stays out of the default strip.
const canManageSheets = computed(() => canRenameSheets.value && props.enableSheetManagement === true);
const canMoveSheets = computed(() => canManageSheets.value && props.controller.tabs.length > 1);
const m = useXlsxMessages();
const canRemoveActiveSheet = computed(() => Boolean(props.controller.activeSheet) && props.controller.sheets.length > 1);
const maxSheetNameLength = XLSX_MAX_SHEET_NAME_LENGTH;
const SHEET_TAB_COLORS = ["#4fa16b", "#3276cd", "#d97706", "#ef4444", "#8b5cf6"] as const;
function sheetTabColor(index: number): string {
  return SHEET_TAB_COLORS[index % SHEET_TAB_COLORS.length]!;
}

// Accessibility state. `focusedTabIndex` is the roving tab stop; `null` means
// the strip does not own focus, so the active tab is the tab stop instead.
const stripRef = ref<HTMLElement | null>(null);
const focusedTabIndex = ref<number | null>(null);
const tabButtonRefs = ref<Map<number, HTMLElement>>(new Map());
const tabIdPrefix = nextXlsxDomId("xlsx-sheet-tab");

const { prefetchThumbnails, thumbnails: thumbnailComputedRaw } = useXlsxViewerThumbnails(
  () => props.controller,
  {
    includeHeaders: true,
    resolution: { maxHeight: 360, maxWidth: 560 },
    ...props.thumbnailOptions,
    isDark: () => props.isDark === true,
    trimToUsedRange: true,
  },
);

const thumbnailComputed = computed(() => (thumbnailComputedRaw as unknown as XlsxSheetThumbnail[]));

const hoveredTabIndex = ref<number | null>(null);
const thumbnailCanvasRefs = ref<Map<number, HTMLCanvasElement | null>>(new Map());
const popupX = ref(0);
const popupY = ref(0);
// Upstream opens the preview after a 500ms hover and closes it 80ms after the
// pointer leaves the strip, so a pointer sweeping across the tabs never flashes
// a card.
const PREVIEW_OPEN_DELAY_MS = 500;
const PREVIEW_CLOSE_DELAY_MS = 80;
let popupTimer: ReturnType<typeof setTimeout> | null = null;
let previewOpenTimer: ReturnType<typeof setTimeout> | null = null;

function clearPreviewOpenTimer(): void {
  if (previewOpenTimer) clearTimeout(previewOpenTimer);
  previewOpenTimer = null;
}

// Inline rename state. The tab id, not the index, identifies the editor so a
// sheet added or removed underneath the input cannot retarget the commit.
const renamingTabId = ref<string | null>(null);
const renamingTabIndex = computed(() => {
  if (renamingTabId.value === null) return -1;
  return props.controller.tabs.findIndex((tab) => tab.id === renamingTabId.value);
});
const renameDraft = ref("");
const renameError = ref<string | null>(null);
// The message is positioned against the editor and fixed to the viewport, so
// the scrollable tab list cannot clip it.
const renameAnchor = ref<{ left: number; top: number } | null>(null);
// Vue collects element refs inside `v-for` into an array, so the single
// inline editor is read back through this helper.
const renameInputRef = ref<HTMLInputElement | HTMLInputElement[] | null>(null);
const tabMenu = ref<{ tabId: string; x: number; y: number } | null>(null);
const directoryOpen = ref(false);
const directoryAnchor = ref<{ left: number; top: number } | null>(null);
const unhideMenuOpen = ref(false);

function toggleDirectory(event: MouseEvent): void {
  if (directoryOpen.value) {
    directoryOpen.value = false;
    return;
  }
  const rect = (event.currentTarget as HTMLElement | null)?.getBoundingClientRect?.();
  directoryAnchor.value = rect ? { left: rect.left, top: rect.top } : null;
  directoryOpen.value = true;
}

function selectFromDirectory(index: number): void {
  directoryOpen.value = false;
  props.controller.setActiveTabIndex(index);
}

const directoryStyle = computed<CSSProperties>(() => ({
  left: `${directoryAnchor.value?.left ?? 8}px`,
  top: `${directoryAnchor.value?.top ?? 0}px`,
  transform: "translateY(calc(-100% - 4px))",
}));
const visibilityError = ref<string | null>(null);
const visibilityErrorAnchor = ref<{ left: number; top: number } | null>(null);
const menuTab = computed<XlsxWorkbookTab | null>(() => {
  const menu = tabMenu.value;
  if (!menu) return null;
  return props.controller.tabs.find((tab) => tab.id === menu.tabId) ?? null;
});
const visibleSheetCount = computed(() => (
  props.controller.sheets.filter((sheet) => sheet.visibility === "visible").length
));
const canHideMenuTab = computed(() => {
  const tab = menuTab.value;
  if (!tab) return false;
  if (tab.visibility && tab.visibility !== "visible") return false;
  return resolveTabWorkbookSheetIndex(tab) !== null && visibleSheetCount.value > 1;
});

// Drag-to-reorder state. `dropSlot` is an insertion slot in `tabs` (0 through
// `tabs.length`), not a tab index, so dropping on the right half of a tab
// targets the gap after it.
const draggingTabIndex = ref<number | null>(null);
const dropSlot = ref<number | null>(null);
const moveError = ref<string | null>(null);
const moveErrorAnchor = ref<{ left: number; top: number } | null>(null);
const tabWrapperRefs = ref<Map<number, HTMLElement>>(new Map());
let dragKeydownTarget: Document | null = null;

// Prefetch tuning: one pending idle warm-up at most, for the hovered tab and
// its immediate neighbours. Sweeping the pointer across the strip cancels the
// previous task instead of queueing every tab, and no workspace is read until
// something actually points at it.
const THUMBNAIL_PREFETCH_RADIUS = 1;
type IdleHandle = number | ReturnType<typeof setTimeout>;
const idleHost = globalThis as {
  cancelIdleCallback?: (handle: number) => void;
  requestIdleCallback?: (callback: () => void, options?: { timeout: number }) => number;
};
let prefetchHandle: IdleHandle | null = null;

function cancelScheduledPrefetch(): void {
  if (prefetchHandle === null) return;
  if (typeof prefetchHandle === "number" && idleHost.cancelIdleCallback) {
    idleHost.cancelIdleCallback(prefetchHandle);
  } else {
    clearTimeout(prefetchHandle as ReturnType<typeof setTimeout>);
  }
  prefetchHandle = null;
}

function scheduleHoverPrefetch(index: number): void {
  cancelScheduledPrefetch();
  const tabCount = props.controller.tabs.length;
  const sheetIndices: number[] = [];
  for (let offset = -THUMBNAIL_PREFETCH_RADIUS; offset <= THUMBNAIL_PREFETCH_RADIUS; offset += 1) {
    const candidate = index + offset;
    if (candidate >= 0 && candidate < tabCount) sheetIndices.push(candidate);
  }
  const run = () => {
    prefetchHandle = null;
    prefetchThumbnails(sheetIndices);
  };
  prefetchHandle = typeof idleHost.requestIdleCallback === "function"
    ? idleHost.requestIdleCallback(run, { timeout: 200 })
    : setTimeout(run, 0);
}

const thumbnailPopupStyle = computed<CSSProperties>(() => ({
  left: `${popupX.value}px`,
  position: "fixed",
  top: `${popupY.value}px`,
  zIndex: 9999,
  transform: "translate(-50%, calc(-100% - 11px))",
  inlineSize: "220px",
  overflow: "hidden",
  backgroundColor: "var(--office-panel-surface)",
  border: "var(--office-hairline) solid var(--office-border)",
  borderRadius: "var(--office-radius-lg)",
  boxShadow: "var(--office-shadow-pop)",
  padding: "0",
  backdropFilter: "blur(12px)",
  pointerEvents: "none",
}));

function setThumbnailCanvas(index: number, el: unknown) {
  const canvas = el as HTMLCanvasElement | null;
  thumbnailCanvasRefs.value.set(index, canvas);
}

function onTabHover(index: number, event: MouseEvent) {
  if (popupTimer) clearTimeout(popupTimer);
  scheduleHoverPrefetch(index);
  const rect = (event.currentTarget as HTMLElement).getBoundingClientRect();

  const reveal = () => {
    popupX.value = rect.left + rect.width / 2;
    popupY.value = rect.top;
    hoveredTabIndex.value = index;

    nextTick(() => {
      const canvas = thumbnailCanvasRefs.value.get(index);
      const thumb = thumbnailComputed.value[index];
      if (canvas && thumb) {
        thumb.paint(canvas as HTMLCanvasElement);
      }
    });
  };

  // An open preview follows the pointer from tab to tab immediately; the delay
  // only guards against opening one while the pointer is just passing through.
  if (hoveredTabIndex.value !== null) {
    clearPreviewOpenTimer();
    reveal();
    return;
  }

  clearPreviewOpenTimer();
  previewOpenTimer = setTimeout(reveal, PREVIEW_OPEN_DELAY_MS);
}

function setTabButtonRef(index: number, el: unknown) {
  const element = el as HTMLElement | null;
  if (element) {
    tabButtonRefs.value.set(index, element);
  } else {
    tabButtonRefs.value.delete(index);
  }
}

function tabDomId(index: number): string {
  return `${tabIdPrefix}-${index}`;
}

/** Roving tabindex: one tab is in the page tab order, the one holding focus. */
function tabStopIndex(index: number): number {
  const tabCount = props.controller.tabs.length;
  const stop = focusedTabIndex.value ?? activeTabIndex.value;
  const normalized = stop >= 0 && stop < tabCount ? stop : 0;
  return index === normalized ? 0 : -1;
}

function focusTab(index: number) {
  tabButtonRefs.value.get(index)?.focus?.();
}

function activeElementIsInStrip(): boolean {
  // Only a tab that received focus arms the follow-focus rule; the prev/next
  // arrow buttons live in the same strip but must keep their own focus.
  if (focusedTabIndex.value === null) return false;
  const root = stripRef.value;
  if (!root || typeof root.contains !== "function") return true;
  const active = typeof document !== "undefined" ? document.activeElement : null;
  return !active || root.contains(active);
}

/**
 * After a switch, the roving tab stop follows the newly active tab. Focus only
 * moves when the strip already owns it — Ctrl+PageDown from the grid must not
 * pull keyboard focus out of the sheet.
 */
function syncFocusWithActiveTab(index: number) {
  if (!activeElementIsInStrip()) return;
  focusedTabIndex.value = index;
  focusTab(index);
}

/** Scroll only the strip: `nearest` on both axes keeps the page and grid still. */
function scrollTabIntoView(index: number) {
  if (index < 0) return;
  tabWrapperRefs.value.get(index)?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
}

function onTabFocus(index: number) {
  focusedTabIndex.value = index;
  // Keyboard users reach the same preview; warm it without opening the popup.
  scheduleHoverPrefetch(index);
}

function onTabFocusOut(index: number) {
  // A focusin on the next tab arrives right after this focusout and restores
  // the roving stop; focus moving to the strip arrows leaves it cleared.
  if (focusedTabIndex.value === index) focusedTabIndex.value = null;
}

function onTabLeave() {
  cancelScheduledPrefetch();
  clearPreviewOpenTimer();
  popupTimer = setTimeout(() => {
    hoveredTabIndex.value = null;
  }, PREVIEW_CLOSE_DELAY_MS);
}

function onTabClick(index: number) {
  props.controller.setActiveTabIndex(index);
}

/** Hidden tabs are labelled as such; normal tabs keep the default tooltip. */
function tabTitle(tab: XlsxWorkbookTab) {
  return canManageSheets.value && tab.kind === "sheet" && tab.visibility === "hidden"
    ? m.value.xlsx.sheetTabs.hiddenTab
    : undefined;
}

function onTabDblClick(tab: XlsxWorkbookTab, index: number) {
  if (!canManageSheets.value) return;
  startRename(tab, index);
}

function setTabWrapperRef(index: number, el: unknown) {
  const element = el as HTMLElement | null;
  if (element) {
    tabWrapperRefs.value.set(index, element);
  } else {
    tabWrapperRefs.value.delete(index);
  }
}

function removeDragKeydownListener() {
  if (!dragKeydownTarget) return;
  dragKeydownTarget.removeEventListener("keydown", onTabDragKeydown, true);
  dragKeydownTarget = null;
}

function addDragKeydownListener() {
  removeDragKeydownListener();
  if (typeof document === "undefined" || typeof document.addEventListener !== "function") return;
  dragKeydownTarget = document;
  dragKeydownTarget.addEventListener("keydown", onTabDragKeydown, true);
}

/** Esc cancels a drag in progress, whether the key lands on the strip or not. */
function onTabDragKeydown(event: KeyboardEvent) {
  if (event.key !== "Escape" || draggingTabIndex.value === null) return;
  event.preventDefault?.();
  event.stopPropagation?.();
  cancelDrag();
}

function cancelDrag() {
  draggingTabIndex.value = null;
  dropSlot.value = null;
  removeDragKeydownListener();
}

function showMoveError(message: string, index: number) {
  moveError.value = message;
  const rect = tabWrapperRefs.value.get(index)?.getBoundingClientRect?.();
  moveErrorAnchor.value = rect ? { left: rect.left, top: rect.top } : null;
}

function onTabDragStart(index: number, event: DragEvent) {
  if (!canMoveSheets.value || renamingTabIndex.value === index) {
    event.preventDefault?.();
    return;
  }
  closeTabMenu();
  cancelDrag();
  moveError.value = null;
  moveErrorAnchor.value = null;
  draggingTabIndex.value = index;
  dropSlot.value = null;
  if (event.dataTransfer) {
    event.dataTransfer.effectAllowed = "move";
    try {
      event.dataTransfer.setData("text/plain", props.controller.tabs[index]?.name ?? "");
    } catch {
      // Some platform drag implementations refuse custom payloads; the move
      // itself does not depend on them.
    }
  }
  addDragKeydownListener();
}

function onTabDragOver(index: number, event: DragEvent) {
  if (draggingTabIndex.value === null) return;
  event.preventDefault?.();
  if (event.dataTransfer) event.dataTransfer.dropEffect = "move";
  const rect = (event.currentTarget as HTMLElement | null)?.getBoundingClientRect?.();
  const isAfter = rect
    ? event.clientX >= rect.left + rect.width / 2
    : false;
  dropSlot.value = isAfter ? index + 1 : index;
}

function onTabDrop(index: number, event: DragEvent) {
  if (draggingTabIndex.value === null) return;
  event.preventDefault?.();
  const fromIndex = draggingTabIndex.value;
  const insertionSlot = dropSlot.value ?? index;
  const toIndex = insertionSlot > fromIndex ? insertionSlot - 1 : insertionSlot;
  cancelDrag();
  if (toIndex === fromIndex) return;
  if (!props.controller.moveSheet(fromIndex, toIndex)) {
    showMoveError(m.value.xlsx.sheetTabs.moveFailed, toIndex);
    return;
  }
  // The strip re-renders at the new index; keep the moved tab visible once the
  // keyed wrappers have moved with it.
  void nextTick(() => {
    tabWrapperRefs.value.get(toIndex)?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
  });
}

function renameErrorMessage(issue: XlsxSheetNameIssue) {
  const messages = m.value.xlsx;
  switch (issue) {
    case "empty":
      return messages.sheetTabs.renameEmpty;
    case "too-long":
      return messages.sheetTabs.renameTooLong;
    case "duplicate":
      return messages.sheetTabs.renameDuplicate;
    case "apostrophe":
      return messages.sheetTabs.renameApostrophe;
    case "invalid-characters":
    default:
      return messages.diagnostics.sheetNameInvalid;
  }
}

function closeRename() {
  renamingTabId.value = null;
  renameDraft.value = "";
  renameError.value = null;
  renameAnchor.value = null;
}

function refreshRenameAnchor() {
  const target = renameInputRef.value;
  const input = Array.isArray(target) ? target[0] : target;
  const rect = input?.getBoundingClientRect?.();
  renameAnchor.value = rect ? { left: rect.left, top: rect.top } : null;
}

function showRenameError(message: string) {
  renameError.value = message;
  refreshRenameAnchor();
}

function startRename(tab: XlsxWorkbookTab, index: number) {
  if (!canRenameSheets.value || tab.kind !== "sheet" || typeof tab.sheetIndex !== "number") {
    return;
  }
  closeTabMenu();
  props.controller.setActiveTabIndex(index);
  renamingTabId.value = tab.id;
  renameDraft.value = tab.name;
  renameError.value = null;
  void nextTick(() => {
    const target = renameInputRef.value;
    const input = Array.isArray(target) ? target[0] : target;
    input?.focus();
    input?.select();
    refreshRenameAnchor();
  });
}

function commitRename() {
  const index = renamingTabIndex.value;
  const tab = index >= 0 ? props.controller.tabs[index] : null;
  if (!tab || tab.kind !== "sheet" || typeof tab.sheetIndex !== "number") {
    closeRename();
    return;
  }
  const issue = props.controller.getSheetNameError(renameDraft.value, tab.sheetIndex);
  if (issue) {
    showRenameError(renameErrorMessage(issue));
    return;
  }
  if (!props.controller.renameSheet(tab.sheetIndex, renameDraft.value)) {
    showRenameError(m.value.xlsx.sheetTabs.renameFailed);
    return;
  }
  closeRename();
}

function cancelRename() {
  closeRename();
}

function onRenameInput(event: Event) {
  renameDraft.value = (event.target as HTMLInputElement | null)?.value ?? "";
  renameError.value = null;
}

function onRenameBlur() {
  // Blur commits, matching Excel; a rejected name keeps the editor open with
  // the reason visible instead of dropping the edit silently.
  if (renamingTabId.value === null) return;
  commitRename();
}

function onTabContextMenu(index: number, event: MouseEvent) {
  const tab = props.controller.tabs[index];
  if (!canManageSheets.value || !tab || tab.kind !== "sheet") {
    closeTabMenu();
    return;
  }
  event.preventDefault();
  props.controller.setActiveTabIndex(index);
  unhideMenuOpen.value = false;
  visibilityError.value = null;
  tabMenu.value = { tabId: tab.id, x: event.clientX, y: event.clientY };
}

function onTabKeydown(index: number, tab: XlsxWorkbookTab, event: KeyboardEvent) {
  // Keyboard users reach the same menu with the ContextMenu key or Shift+F10.
  if (event.key === "ContextMenu" || (event.shiftKey && event.key === "F10")) {
    if (!canManageSheets.value || tab.kind !== "sheet") {
      return;
    }
    event.preventDefault();
    const rect = (event.currentTarget as HTMLElement | null)?.getBoundingClientRect?.();
    props.controller.setActiveTabIndex(index);
    unhideMenuOpen.value = false;
    visibilityError.value = null;
    tabMenu.value = { tabId: tab.id, x: rect?.left ?? 0, y: rect?.bottom ?? 0 };
    return;
  }

  // Arrow keys move the roving focus without changing the sheet; Enter/Space
  // commit the choice. Modifier combinations stay with the browser.
  if (event.altKey || event.ctrlKey || event.metaKey) return;
  const tabCount = props.controller.tabs.length;
  if (tabCount === 0) return;

  let targetIndex: number | null = null;
  switch (event.key) {
    case "ArrowLeft":
      targetIndex = index === 0 ? tabCount - 1 : index - 1;
      break;
    case "ArrowRight":
      targetIndex = index === tabCount - 1 ? 0 : index + 1;
      break;
    case "Home":
      targetIndex = 0;
      break;
    case "End":
      targetIndex = tabCount - 1;
      break;
    case "Enter":
    case " ":
    case "Spacebar":
    case "Space":
      event.preventDefault();
      focusedTabIndex.value = index;
      props.controller.setActiveTabIndex(index);
      focusTab(index);
      return;
    default:
      return;
  }

  event.preventDefault();
  focusedTabIndex.value = targetIndex;
  focusTab(targetIndex);
}

function closeTabMenu() {
  tabMenu.value = null;
  unhideMenuOpen.value = false;
}

/** Workbook sheet index for a tab, or null when the tab owns no worksheet. */
function resolveTabWorkbookSheetIndex(tab: XlsxWorkbookTab): number | null {
  if (typeof tab.workbookSheetIndex === "number") {
    return tab.workbookSheetIndex;
  }
  if (typeof tab.sheetIndex === "number") {
    return props.controller.sheets[tab.sheetIndex]?.workbookSheetIndex ?? null;
  }
  return null;
}

function showVisibilityError(message: string, anchor: { left: number; top: number } | null) {
  visibilityError.value = message;
  visibilityErrorAnchor.value = anchor;
}

function menuAnchor(): { left: number; top: number } | null {
  const menu = tabMenu.value;
  return menu ? { left: menu.x, top: menu.y } : null;
}

function hideFromMenu() {
  const menu = tabMenu.value;
  const index = menu ? props.controller.tabs.findIndex((tab) => tab.id === menu.tabId) : -1;
  const tab = index >= 0 ? props.controller.tabs[index] : null;
  const anchor = menuAnchor();
  closeTabMenu();
  if (!tab) return;
  const workbookSheetIndex = resolveTabWorkbookSheetIndex(tab);
  if (
    workbookSheetIndex === null
    || !props.controller.setSheetVisibility(workbookSheetIndex, "hidden")
  ) {
    showVisibilityError(m.value.xlsx.sheetTabs.hideFailed, anchor);
  }
}

function toggleUnhideMenu() {
  unhideMenuOpen.value = !unhideMenuOpen.value;
}

function unhideFromMenu(sheet: XlsxHiddenSheet) {
  const anchor = menuAnchor();
  closeTabMenu();
  if (!props.controller.setSheetVisibility(sheet.workbookSheetIndex, "visible")) {
    showVisibilityError(m.value.xlsx.sheetTabs.unhideFailed, anchor);
  }
}

function unhideTabFromStrip(tab: XlsxWorkbookTab) {
  const workbookSheetIndex = resolveTabWorkbookSheetIndex(tab);
  const index = props.controller.tabs.indexOf(tab);
  const rect = index >= 0 ? tabWrapperRefs.value.get(index)?.getBoundingClientRect?.() : null;
  if (
    workbookSheetIndex === null
    || !props.controller.setSheetVisibility(workbookSheetIndex, "visible")
  ) {
    showVisibilityError(
      m.value.xlsx.sheetTabs.unhideFailed,
      rect ? { left: rect.left, top: rect.top } : null,
    );
  }
}

function renameFromMenu() {
  const menu = tabMenu.value;
  closeTabMenu();
  if (!menu) return;
  const index = props.controller.tabs.findIndex((tab) => tab.id === menu.tabId);
  const tab = index >= 0 ? props.controller.tabs[index] : null;
  if (tab) startRename(tab, index);
}

/**
 * The default strip no longer renders Excel's add/remove buttons (#160), so the
 * tab menu carries the same commands; `showSheetActions` restores the buttons.
 */
function insertSheetFromMenu() {
  closeTabMenu();
  if (isReadOnly.value) return;
  props.controller.addSheet();
}

function deleteSheetFromMenu() {
  closeTabMenu();
  if (isReadOnly.value || !canRemoveActiveSheet.value) return;
  props.controller.removeActiveSheet();
}

function removeActiveSheet() {
  if (!canRemoveActiveSheet.value || isReadOnly.value) return;
  props.controller.removeActiveSheet();
}

function prevTab() {
  if (activeTabIndex.value > 0) {
    props.controller.setActiveTabIndex(activeTabIndex.value - 1);
  }
}

function nextTab() {
  if (activeTabIndex.value < props.controller.tabs.length - 1) {
    props.controller.setActiveTabIndex(activeTabIndex.value + 1);
  }
}

const tabsStyle = computed<CSSProperties>(() => ({}));

/**
 * Upstream swaps the 40px viewport for 50px as soon as the strip overflows
 * (`has-[[data-slot=scroll-area-viewport][data-has-overflow-x]]:h-[50px]`), so
 * the scrollbar gutter never clips the tabs.
 */
const scrollRef = ref<HTMLElement | null>(null);
const listRef = ref<HTMLElement | null>(null);
const overflowing = ref(false);
const scrollbarVisible = ref(false);
const scrollMetrics = ref({ clientWidth: 0, scrollLeft: 0, scrollWidth: 0 });
let scrollObserver: ResizeObserver | null = null;
let listObserver: ResizeObserver | null = null;
let scrollbarHideTimer: ReturnType<typeof setTimeout> | null = null;
const SCROLLBAR_HIDE_DELAY_MS = 320;

function clearScrollbarHideTimer(): void {
  if (scrollbarHideTimer) clearTimeout(scrollbarHideTimer);
  scrollbarHideTimer = null;
}

function updateScrollMetrics(): void {
  const element = scrollRef.value;
  if (!element) return;
  scrollMetrics.value = {
    clientWidth: element.clientWidth,
    scrollLeft: element.scrollLeft,
    scrollWidth: element.scrollWidth,
  };
}

function measureOverflow(): void {
  const element = scrollRef.value;
  if (!element) return;
  if (typeof element.scrollWidth !== "number" || typeof element.clientWidth !== "number") return;
  overflowing.value = element.scrollWidth - element.clientWidth > 1;
  updateScrollMetrics();
  if (!overflowing.value) {
    clearScrollbarHideTimer();
    scrollbarVisible.value = false;
  }
}

function onScroll(): void {
  updateScrollMetrics();
  if (!props.showScrollbar || !overflowing.value) return;
  scrollbarVisible.value = true;
  clearScrollbarHideTimer();
  scrollbarHideTimer = setTimeout(() => {
    scrollbarVisible.value = false;
    scrollbarHideTimer = null;
  }, SCROLLBAR_HIDE_DELAY_MS);
}

const scrollbarThumbStyle = computed<CSSProperties>(() => {
  const { clientWidth, scrollLeft, scrollWidth } = scrollMetrics.value;
  if (clientWidth <= 0 || scrollWidth <= clientWidth) return {};
  const trackWidth = Math.max(0, clientWidth - 8);
  const thumbWidth = Math.max(8, (trackWidth * clientWidth) / scrollWidth);
  const maxOffset = Math.max(0, trackWidth - thumbWidth);
  const offset = scrollWidth > clientWidth
    ? (scrollLeft / (scrollWidth - clientWidth)) * maxOffset
    : 0;
  return {
    inlineSize: `${thumbWidth}px`,
    transform: `translateX(${offset}px)`,
  };
});

/**
 * Overflow drives a 10px layout change (40px → 50px viewport), so it must not
 * depend on whether the first measurement ran before or after the web font
 * swapped in. A font swap changes the tab widths but not the scroll element's
 * own box, so observing only the scroller leaves a stale `overflowing` value
 * (the #191 CI flake: the same cell captured at 684x162 and 684x182). Observe
 * the tab list too and re-measure once fonts are ready.
 */
function observeTabList(): void {
  const list = listRef.value;
  const HostResizeObserver = (globalThis as { ResizeObserver?: typeof ResizeObserver }).ResizeObserver;
  if (!list || typeof HostResizeObserver !== "function" || listObserver) return;
  listObserver = new HostResizeObserver(() => measureOverflow());
  listObserver.observe(list);
}

async function measureOverflowAfterFonts(): Promise<void> {
  const fonts = (globalThis as { document?: Document }).document?.fonts;
  if (!fonts || typeof fonts.ready?.then !== "function") return;
  try {
    await fonts.ready;
  } catch {
    return;
  }
  measureOverflow();
}

onMounted(() => {
  measureOverflow();
  // Child tabs can settle a frame after mount; measure again once laid out.
  void nextTick(() => measureOverflow());
  observeTabList();
  void measureOverflowAfterFonts();
  const element = scrollRef.value;
  const HostResizeObserver = (globalThis as { ResizeObserver?: typeof ResizeObserver }).ResizeObserver;
  if (!element || typeof HostResizeObserver !== "function") return;
  scrollObserver = new HostResizeObserver(() => measureOverflow());
  scrollObserver.observe(element);
});

watch(() => props.controller.tabs, () => {
  void nextTick(() => measureOverflow());
});

function renameInputStyle(index: number): CSSProperties {
  void index;
  return {
    cursor: "text",
    fontFamily: "inherit",
    minWidth: "72px",
    outline: "2px solid var(--office-ring, #2563eb)",
    outlineOffset: "-1px",
  };
}

const renameErrorStyle = computed<CSSProperties>(() => ({
  backgroundColor: "var(--office-destructive-foreground, #b91c1c)",
  borderRadius: "var(--office-radius-sm, 4px)",
  color: "var(--office-primary-foreground, #ffffff)",
  fontSize: "var(--office-text-xs, 11px)",
  left: `${renameAnchor.value?.left ?? 0}px`,
  maxWidth: "260px",
  padding: "4px 8px",
  position: "fixed",
  top: `${renameAnchor.value?.top ?? 0}px`,
  transform: "translateY(calc(-100% - 8px))",
  whiteSpace: "normal",
  zIndex: 9998,
}));

const moveErrorStyle = computed<CSSProperties>(() => ({
  backgroundColor: "var(--office-destructive-foreground, #b91c1c)",
  borderRadius: "var(--office-radius-sm, 4px)",
  color: "var(--office-primary-foreground, #ffffff)",
  fontSize: "var(--office-text-xs, 11px)",
  left: `${moveErrorAnchor.value?.left ?? 0}px`,
  maxWidth: "260px",
  padding: "4px 8px",
  position: "fixed",
  top: `${moveErrorAnchor.value?.top ?? 0}px`,
  transform: "translateY(calc(-100% - 8px))",
  whiteSpace: "normal",
  zIndex: 9998,
}));

const visibilityErrorStyle = computed<CSSProperties>(() => ({
  backgroundColor: "var(--office-destructive-foreground, #b91c1c)",
  borderRadius: "var(--office-radius-sm, 4px)",
  color: "var(--office-primary-foreground, #ffffff)",
  fontSize: "var(--office-text-xs, 11px)",
  left: `${visibilityErrorAnchor.value?.left ?? 0}px`,
  maxWidth: "260px",
  padding: "4px 8px",
  position: "fixed",
  top: `${visibilityErrorAnchor.value?.top ?? 0}px`,
  transform: "translateY(calc(-100% - 8px))",
  whiteSpace: "normal",
  zIndex: 9998,
}));

const tabMenuStyle = computed<CSSProperties>(() => ({
  backgroundColor: "var(--office-popover, #ffffff)",
  border: "1px solid var(--office-border, #e4e4e7)",
  borderRadius: "var(--office-radius-lg, 8px)",
  boxShadow: "0 4px 16px rgba(0,0,0,0.16)",
  left: `${tabMenu.value?.x ?? 0}px`,
  padding: "4px",
  position: "fixed",
  top: `${tabMenu.value?.y ?? 0}px`,
  zIndex: 9999,
}));

// A switch can come from the strip, the prev/next arrows, the controller, or a
// restored workbook. Keep the active tab visible inside the strip and keep the
// roving tab stop on it without stealing focus from the grid.
watch(activeTabIndex, (index) => {
  void nextTick(() => {
    scrollTabIntoView(index);
    syncFocusWithActiveTab(index);
  });
}, { immediate: true });

// A sheet added or removed under the editor must not leave it pointing at a
// different tab, and a rebuilt tab strip closes a stale context menu.
watch(renamingTabIndex, (index) => {
  if (index < 0 && renamingTabId.value !== null) closeRename();
});
watch(() => props.controller.tabs, () => {
  closeTabMenu();
  cancelDrag();
});
// Losing edit rights (the host flips readOnly mid-edit) must not leave a live
// editor that can only fail on commit.
watch(canRenameSheets, (allowed) => {
  if (!allowed) {
    closeRename();
    closeTabMenu();
    cancelDrag();
  }
});

onUnmounted(() => {
  cancelScheduledPrefetch();
  clearScrollbarHideTimer();
  cancelDrag();
  clearPreviewOpenTimer();
  if (popupTimer) clearTimeout(popupTimer);
  scrollObserver?.disconnect();
  scrollObserver = null;
  listObserver?.disconnect();
  listObserver = null;
});
</script>

<style scoped>
/*
 * Layout source: `tools/extend-reference/src/vendor/extend/xlsx-sheet-tabs.tsx`
 * (Extend `WorkbookSheetTabsInner`, pinned 70fe70c6): a `border-t bg-muted/40
 * px-3 py-2` strip, a horizontally scrolling 40px viewport (50px when the tabs
 * overflow), and the `sm` TabsList (`bg-muted`, `p-0.5`, `rounded-lg`) with
 * `max-w-48` triggers whose active state is the sliding indicator's
 * `bg-background shadow-sm/5 dark:bg-input`.
 */
.xlsx-sheettabs {
  display: flex;
  flex: 0 0 30px;
  align-items: center;
  gap: 4px;
  block-size: 30px;
  padding: 0 8px;
  border-block-start: var(--office-hairline) solid var(--office-border);
  background: var(--office-chrome-bg);
  user-select: none;
}

.xlsx-sheettabs__icon-btn {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  justify-content: center;
  inline-size: 24px;
  block-size: 24px;
  padding: 0;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
}

.xlsx-sheettabs__icon-btn:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.xlsx-sheettabs__directory {
  position: fixed;
  z-index: 9999;
  display: flex;
  flex-direction: column;
  min-inline-size: 160px;
  max-block-size: 240px;
  padding: 4px;
  overflow-y: auto;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-pop);
}

.xlsx-sheettabs__dir-item {
  display: inline-flex;
  align-items: center;
  gap: 7px;
}

.xlsx-sheettabs__dir-item--active {
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.xlsx-sheettabs__scroll-area {
  position: relative;
  flex: 1 1 0%;
  min-inline-size: 0;
  block-size: 100%;
}

.xlsx-sheettabs__scroll {
  display: flex;
  align-items: center;
  block-size: 100%;
  inline-size: 100%;
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
}

.xlsx-sheettabs--actions {
  display: flex;
  align-items: center;
  gap: 2px;
}

.xlsx-sheettabs--actions .xlsx-sheettabs__scroll-area {
  flex: 1 1 0%;
  min-inline-size: 0;
}

.xlsx-sheettabs__scroll::-webkit-scrollbar {
  display: none;
}

/* Keep a compact 30px strip even when tabs overflow horizontally. */
.xlsx-sheettabs__scroll-area[data-has-overflow-x] {
  block-size: 100%;
}

/* Upstream ScrollArea's transient horizontal bar: 4px thumb, subtle overlay. */
.xlsx-sheettabs__scrollbar {
  position: absolute;
  inset-inline: 4px;
  inset-block-end: 1px;
  block-size: 3px;
  pointer-events: none;
}

.xlsx-sheettabs__scrollbar-thumb {
  block-size: 100%;
  border-radius: var(--office-radius-full);
  background: color-mix(in oklab, var(--office-foreground) 20%, transparent);
}

.xlsx-sheettabs__row {
  display: flex;
  align-items: center;
  block-size: 100%;
}

.xlsx-sheettabs__list {
  position: relative;
  display: flex;
  flex: none;
  align-items: center;
  justify-content: flex-start;
  inline-size: fit-content;
  gap: 2px;
  padding: 0;
  background: transparent;
  color: var(--office-muted-foreground);
  scroll-behavior: smooth;
}

.xlsx-sheettabs__tab-wrapper {
  position: relative;
  display: flex;
  flex-shrink: 0;
}

.xlsx-sheettabs__tab-wrapper--draggable {
  cursor: grab;
}

.xlsx-sheettabs__tab-wrapper--dragging {
  opacity: 0.45;
}

.xlsx-sheettabs__drop-indicator {
  background: var(--office-ring);
  border-radius: 1px;
  bottom: 2px;
  left: -2px;
  pointer-events: none;
  position: absolute;
  top: 2px;
  width: 2px;
  z-index: 2;
}

.xlsx-sheettabs__drop-indicator--after {
  left: auto;
  right: -2px;
}

.xlsx-sheettabs__tab {
  position: relative;
  display: inline-flex;
  flex: none;
  align-items: center;
  justify-content: center;
  gap: 6px;
  max-inline-size: 12rem;
  block-size: 24px;
  padding: 0 11px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-muted-foreground);
  font-family: inherit;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  line-height: 1;
  white-space: nowrap;
  outline: none;
  cursor: pointer;
  transition:
    color var(--office-transition-fast),
    background-color var(--office-transition-fast),
    box-shadow var(--office-transition-fast);
}

.xlsx-sheettabs__tab:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.xlsx-sheettabs__tab--active {
  color: var(--office-foreground);
  background: var(--office-chrome-card);
  font-weight: 600;
  box-shadow: var(--office-shadow-card);
}

.xlsx-sheettabs__tab--active:hover {
  color: var(--office-foreground);
}

.xlsx-sheettabs__tab:focus-visible {
  /* Upstream `focus-visible:ring-2 ring-ring`: a 2px ring outside the trigger. */
  box-shadow: 0 0 0 2px var(--office-ring);
}

.xlsx-sheettabs__tab-dot {
  flex: none;
  inline-size: 7px;
  block-size: 7px;
  border-radius: var(--office-radius-full);
}

.xlsx-sheettabs__tab-name {
  overflow: hidden;
  text-overflow: ellipsis;
}

/* Hidden tabs stay in the strip only when the host asks for them; they are
   visibly different from a normal tab so "hide" is not mistaken for "delete". */
.xlsx-sheettabs__tab--hidden {
  font-style: italic;
  opacity: 0.55;
}

.xlsx-sheettabs__unhide-btn {
  align-items: center;
  background: transparent;
  border: 1px solid transparent;
  border-radius: 4px;
  color: inherit;
  cursor: pointer;
  display: flex;
  height: 22px;
  justify-content: center;
  opacity: 0.7;
  padding: 0;
  width: 22px;
}

.xlsx-sheettabs__unhide-btn:hover {
  background: rgba(128, 128, 128, 0.15);
  opacity: 1;
}

.xlsx-sheettabs__unhide-btn svg {
  fill: none;
  height: 14px;
  stroke: currentColor;
  stroke-linecap: round;
  stroke-linejoin: round;
  stroke-width: 1.8;
  width: 14px;
}

.xlsx-sheettabs__submenu {
  border-top: 1px solid rgba(128, 128, 128, 0.25);
  margin-top: 4px;
  padding-top: 4px;
}

.xlsx-sheettabs__menu-item--submenu {
  padding-left: 20px;
}

.xlsx-sheettabs__menu-empty {
  display: block;
  font-size: 11px;
  opacity: 0.6;
  padding: 4px 10px 4px 20px;
}

.xlsx-sheettabs__rename-input {
  box-sizing: border-box;
}

.xlsx-sheettabs__rename-error {
  /* The bubble paints its own colours through `renameErrorStyle`; this block
   * only owns the box so the token layer stays the single colour source. */
  border-radius: var(--office-radius-sm);
  font-size: var(--office-text-xs);
  max-width: 260px;
  padding: 4px 8px;
  white-space: normal;
  z-index: 9998;
}

.xlsx-sheettabs__menu-backdrop {
  inset: 0;
  position: fixed;
  z-index: 9998;
}

.xlsx-sheettabs__menu {
  min-width: 140px;
}

/* Separates the sheet insert/delete group from rename/hide/unhide. */
.xlsx-sheettabs__menu-separator {
  block-size: var(--office-border-width);
  margin: 4px 0;
  background: var(--office-border);
}

.xlsx-sheettabs__menu-item {
  background: transparent;
  border: none;
  border-radius: var(--office-radius-sm);
  color: inherit;
  cursor: pointer;
  display: block;
  font-family: inherit;
  font-size: var(--office-text-xs);
  padding: 6px 10px;
  text-align: left;
  width: 100%;
}

.xlsx-sheettabs__menu-item:hover {
  background: rgba(128, 128, 128, 0.15);
}

.xlsx-sheettabs__menu-item:disabled {
  cursor: default;
  opacity: 0.4;
}

.xlsx-sheettabs__thumbnail {
  display: block;
}

.xlsx-sheettabs__thumbnail-media {
  position: relative;
  inline-size: 100%;
  aspect-ratio: 11 / 7;
  overflow: hidden;
}

.xlsx-sheettabs__thumbnail canvas {
  position: absolute;
  inset: 0;
  inset-block-start: 2px;
  inset-inline-start: 3px;
  display: block;
  inline-size: auto !important;
  block-size: 100% !important;
}

.xlsx-sheettabs__add-btn,
.xlsx-sheettabs__remove-btn {
  align-items: center;
  background: transparent;
  border: 1px solid transparent;
  border-radius: var(--office-radius-sm);
  color: inherit;
  cursor: pointer;
  display: flex;
  font-family: inherit;
  font-size: var(--office-text-base);
  height: 28px;
  justify-content: center;
  width: 28px;
}

.xlsx-sheettabs__add-btn:hover,
.xlsx-sheettabs__remove-btn:hover:not(:disabled) {
  background: rgba(128, 128, 128, 0.15);
}

.xlsx-sheettabs__remove-btn:disabled {
  cursor: default;
  opacity: 0.3;
}

.xlsx-sheettabs__nav-btn {
  align-items: center;
  background: transparent;
  border: none;
  border-radius: var(--office-radius-sm);
  color: inherit;
  cursor: pointer;
  display: flex;
  flex-shrink: 0;
  font-size: var(--office-text-base);
  height: 28px;
  justify-content: center;
  width: 24px;
}

.xlsx-sheettabs__nav-btn:hover:not(:disabled) {
  background: rgba(128, 128, 128, 0.15);
}

.xlsx-sheettabs__nav-btn:disabled {
  cursor: default;
  opacity: 0.3;
}

.xlsx-sheettabs__nav-btn svg,
.xlsx-sheettabs__add-btn svg,
.xlsx-sheettabs__remove-btn svg {
  fill: none;
  height: 16px;
  stroke: currentColor;
  stroke-linecap: round;
  stroke-linejoin: round;
  stroke-width: 1.8;
  width: 16px;
}

@media (pointer: coarse) {
  .xlsx-sheettabs__nav-btn,
  .xlsx-sheettabs__add-btn,
  .xlsx-sheettabs__remove-btn {
    min-height: 44px;
    min-width: 44px;
  }
}
</style>

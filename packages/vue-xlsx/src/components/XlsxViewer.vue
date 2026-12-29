<template>
  <div
    ref="viewerRef"
    class="xlsx-viewer"
    :class="{
      'xlsx-viewer--print-preview': controller.isPrintPreviewOpen,
      'xlsx-viewer--editor': chromeVariant === 'editor',
    }"
    data-testid="xlsx-viewer"
    :data-state="controller.isLoading ? 'loading' : controller.error || controller.sourceError ? 'error' : controller.isLoadDeferred ? 'deferred' : controller.activeSheet || controller.activeTab?.kind === 'chartsheet' ? 'ready' : 'empty'"
    :data-file-drop-active="isDragOver ? 'true' : undefined"
    :style="viewerStyle"
    @keydown="onKeydown"
    @dragenter="onDragEnter"
    @dragover="onDragOver"
    @dragleave="onDragLeave"
    @drop="onDrop"
    tabindex="0"
  >
    <OfficeThemeProvider :theme="isDark ? 'dark' : 'light'" :locale="locale" :messages="messages" app="xlsx">
    <XlsxRibbon
      v-if="showRibbon || showDefaultToolbar"
      ref="ribbonRef"
      :controller="controller"
      :is-dark="isDark ?? false"
      :read-only="effectiveReadOnly"
      :variant="showRibbon ? (chromeVariant === 'editor' ? 'editor' : 'ribbon') : 'viewer'"
      :chrome-variant="chromeVariant"
      :search="surfaceSearch"
      :show-upload="showUpload"
      :show-inspector-toggle="Boolean(controller.activeSheet)"
      :inspector-open="inspectorOpen"
      :show-grid-lines="effectiveShowGridLines"
      :show-read-only-toggle="showRibbon && chromeVariant !== 'editor'"
      :is-mobile="isMobileViewport"
      @authoring="openAuthoring"
      @start-formula-edit="onStartFormulaEdit"
      @pivot="onPivot"
      @upload="emit('upload')"
      @toggle-theme="emit('toggleTheme')"
      @toggle-inspector="toggleInspector"
      @toggle-gridlines="toggleGridlines"
      @search-close="viewerRef?.focus()"
      @update:read-only="onReadOnlyChange"
    >
      <template v-if="showFormulaBar" #subbar>
        <XlsxFormulaBar
          :controller="controller"
          :is-dark="isDark ?? false"
          :read-only="effectiveReadOnly"
          :variant="chromeVariant"
        />
      </template>
    </XlsxRibbon>
    <XlsxFormulaBar
      v-else-if="showFormulaBar"
      :controller="controller"
      :is-dark="isDark ?? false"
      :read-only="effectiveReadOnly"
      :variant="chromeVariant"
    />
    <div
      v-if="controller.calculationStatus"
      class="xlsx-viewer__calculation-status"
      data-testid="xlsx-calculation-status"
      role="status"
    >
      <slot
        name="calculation-status"
        :status="controller.calculationStatus"
      >
        {{ calculationMessage }}
      </slot>
    </div>
    <OfficeLiveStatus
      test-id="xlsx-live-status"
      :message="liveStatusMessage"
      :busy="controller.isLoading"
    />
    <div
      v-if="dropError"
      class="xlsx-viewer__drop-error"
      data-testid="xlsx-drop-error"
      role="alert"
    >
      {{ dropError }}
    </div>
    <div class="xlsx-viewer__workspace">
    <div ref="bodyRef" class="xlsx-viewer__body">
      <div
        v-if="controller.isLoading"
        class="xlsx-viewer__loading"
      >
        <slot name="loading">
          <OfficeLoadingState
            :title="m.xlsx.viewer.loading"
            description=""
          />
        </slot>
      </div>
      <div
        v-else-if="controller.error || controller.sourceError"
        class="xlsx-viewer__error"
      >
        <slot
          name="error"
          :error="localizedError"
        >
          <OfficeErrorState
            :error="localizedError?.message"
            :show-retry="false"
          />
        </slot>
      </div>
      <XlsxChartsheetSurface
        v-else-if="controller.activeTab?.kind === 'chartsheet'"
        :controller="controller"
        :is-dark="isDark ?? false"
      />
      <div
        v-else-if="controller.isLoadDeferred"
        class="xlsx-viewer__deferred"
        data-testid="xlsx-deferred-load"
      >
        <slot
          name="deferredLoad"
          :file-name="deferredLoadFileName"
          :bytes="deferredLoadBytes"
          :size-label="deferredLoadSizeLabel"
          :resume="onDeferredResume"
          :cancel="onDeferredCancel"
        >
          <div
            class="xlsx-viewer__deferred-card"
          >
            <div class="xlsx-viewer__deferred-title">{{ m.xlsx.viewer.deferredTitle }}</div>
            <div
              class="xlsx-viewer__deferred-file"
              data-testid="xlsx-deferred-file-name"
            >
              {{ deferredLoadFileName }}
            </div>
            <div
              class="xlsx-viewer__deferred-size"
              data-testid="xlsx-deferred-size"
            >
              {{ formatOfficeMessage(m.xlsx.viewer.deferredDetail, { size: deferredLoadSizeLabel }) }}
            </div>
            <div class="xlsx-viewer__deferred-actions">
              <button
                type="button"
                class="xlsx-viewer__deferred-button xlsx-viewer__deferred-button--primary"
                data-testid="xlsx-deferred-continue"
                :disabled="controller.canLoadDeferred === false"
                @click="onDeferredResume"
              >
                {{ m.xlsx.viewer.resumeParsing }}
              </button>
              <button
                type="button"
                class="xlsx-viewer__deferred-button"
                data-testid="xlsx-deferred-cancel"
                @click="onDeferredCancel"
              >
                {{ m.xlsx.viewer.cancel }}
              </button>
            </div>
          </div>
        </slot>
      </div>
      <div
        v-else-if="!controller.activeSheet"
        class="xlsx-viewer__empty"
      >
        <slot name="empty">
          <OfficeEmptyState
            :title="m.xlsx.viewer.empty"
            description=""
            icon="table"
          />
        </slot>
      </div>
      <template v-else>
        <XlsxGrid
          ref="gridRef"
          :id="gridId"
          :controller="controller"
          :get-cell-style="getCellStyle"
          :is-dark="isDark ?? false"
          :read-only="effectiveReadOnly"
          :selection-color="selectionColor"
          :selection-fill-color="selectionFillColor"
          :render-mode="renderMode"
          :show-grid-lines-override="showGridLinesOverride"
          @cell-double-click="onCellDoubleClick"
          @viewport-change="gridViewport = $event"
        >
          <template
            v-if="$slots['table-header-menu']"
            #table-header-menu="headerMenuProps"
          >
            <slot name="table-header-menu" v-bind="headerMenuProps" />
          </template>
        </XlsxGrid>
        <XlsxRangeHighlightLayer
          :controller="controller"
          :scroll-left="gridViewport.scrollLeft"
          :scroll-top="gridViewport.scrollTop"
          :viewport-width="gridViewport.width"
          :viewport-height="gridViewport.height"
        />
        <XlsxProposalOverlay
          v-if="activeProposals.length > 0"
          :controller="controller"
          :proposals="activeProposals"
          :scroll-left="gridViewport.scrollLeft"
          :scroll-top="gridViewport.scrollTop"
          :viewport-width="gridViewport.width"
          :viewport-height="gridViewport.height"
          @accept="onProposalAccept"
          @reject="onProposalReject"
        />
        <XlsxChartOverlay
          :controller="controller"
          @chart-context-menu="onChartContextMenu"
          :is-dark="isDark ?? false"
          :scroll-left="gridViewport.scrollLeft"
          :scroll-top="gridViewport.scrollTop"
          :viewport-width="gridViewport.width"
          :viewport-height="gridViewport.height"
        />
        <XlsxImageLayer
          :controller="controller"
          :show-images="showImages ?? true"
          :scroll-left="gridViewport.scrollLeft"
          :scroll-top="gridViewport.scrollTop"
          :viewport-width="gridViewport.width"
          :viewport-height="gridViewport.height"
          @drawing-context-menu="onDrawingContextMenu"
        />
        <XlsxDrawingLayer
          :controller="controller"
          :scroll-left="gridViewport.scrollLeft"
          :scroll-top="gridViewport.scrollTop"
          :viewport-width="gridViewport.width"
          :viewport-height="gridViewport.height"
          @drawing-context-menu="onDrawingContextMenu"
        />
        <XlsxSelectionOverlay
          :controller="controller"
          :get-cell-style="getCellStyle"
          :selection-color="selectionColor"
          :selection-fill-color="selectionFillColor"
        />
        <XlsxContextMenu
          ref="contextMenuRef"
          :controller="controller"
          :target-element="gridElement"
          :suppress-context-menu="touchGestures.shouldSuppressContextMenu"
          @authoring="openAuthoring"
        />
      </template>
      <XlsxPrintPreview
        v-if="controller.isPrintPreviewOpen"
        :controller="controller"
        :is-dark="isDark ?? false"
        @close="controller.closePrintPreview()"
      />
    </div>
    <XlsxInspectorPane
      v-if="inspectorOpen && controller.activeSheet"
      :controller="controller"
      :presentation="inspectorPresentation"
      :active-tab="inspectorTab"
      :read-only="effectiveReadOnly"
      @update:active-tab="inspectorTab = $event"
      @close="closeInspector"
      @authoring="openAuthoring"
    />
    </div>
    <XlsxAuthoringDialog
      v-if="authoringKind"
      :controller="controller"
      :kind="authoringKind"
      :is-dark="isDark ?? false"
      :initial-chart-family="authoringOptions.chartFamily"
      :initial-chart-mode="authoringOptions.mode"
      @close="closeAuthoring"
    />
    <XlsxSheetTabs
      v-if="showSheetTabs && controller.tabs.length > 0 && (controller.tabs.length > 1 || showSingleSheetTabs)"
      :controller="controller"
      :is-dark="isDark ?? false"
      :read-only="effectiveReadOnly"
      :panel-id="controller.activeSheet ? gridId : undefined"
      :show-sheet-actions="showSheetActions"
      :enable-sheet-management="enableSheetManagement"
      :show-scrollbar="showScrollbar"
      :show-single-sheet-tabs="showSingleSheetTabs"
    />
    <XlsxStatusBar
      v-if="showStatusBar && controller.activeSheet"
      :controller="controller"
      :is-dark="isDark ?? false"
    />
    </OfficeThemeProvider>
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch, type CSSProperties } from "vue";
import { clampSurfaceZoom, nextSurfaceZoom } from "@arcships/office-runtime/gesture-zoom";
import { createTouchGestureTracker, nextDoubleTapZoom } from "@arcships/office-runtime/touch-gestures";
import type { XlsxViewerController, XlsxCellAddress, XlsxCellStyleContext, XlsxWorkbookTab } from "@arcships/xlsx-core";
import type { OfficeLocale, OfficeMessagesOverride } from "@arcships/office-interaction";
import XlsxGrid from "./XlsxGrid.vue";
import XlsxRibbon from "./XlsxRibbon.vue";
import XlsxFormulaBar from "./XlsxFormulaBar.vue";
import XlsxInspectorPane from "./XlsxInspectorPane.vue";
import XlsxSheetTabs from "./XlsxSheetTabs.vue";
import XlsxStatusBar from "./XlsxStatusBar.vue";
import type { OfficeInspectorPresentation } from "@arcships/vue-ui";
import XlsxRangeHighlightLayer from "./XlsxRangeHighlightLayer.vue";
import XlsxChartOverlay from "./XlsxChartOverlay.vue";
import XlsxImageLayer from "./XlsxImageLayer.vue";
import XlsxDrawingLayer from "./XlsxDrawingLayer.vue";
import XlsxSelectionOverlay from "./XlsxSelectionOverlay.vue";
import XlsxContextMenu from "./XlsxContextMenu.vue";
import XlsxAuthoringDialog from "./XlsxAuthoringDialog.vue";
import XlsxPrintPreview from "./XlsxPrintPreview.vue";
import type { XlsxAuthoringDialogKind, XlsxAuthoringDialogOptions } from "./authoring-dialog";
import XlsxChartsheetSurface from "./XlsxChartsheetSurface.vue";
import { formatBinaryBytes } from "../composables/formatting";
import { OfficeLiveStatus } from "@arcships/vue-ui";
import {
  OfficeEmptyState,
  OfficeErrorState,
  OfficeLoadingState,
  OfficeThemeProvider,
} from "@arcships/vue-ui";
import { FILE_DROP_OUTLINE, useFileDrop } from "@arcships/vue-ui";
import { XLSX_FILE_EXTENSIONS, XLSX_FILE_MIME_TYPES } from "../composables/xlsx-file-types";
import { useXlsxSearch, type XlsxSearchState } from "../composables/useXlsxSearch";
import { formatOfficeMessage } from "@arcships/office-interaction";
import { provideXlsxMessages } from "../i18n";
import { localizeXlsxLoadError } from "../errors";
import { nextXlsxDomId } from "./dom-ids";
import type { XlsxGridRenderMode } from "./grid-dom";
import XlsxProposalOverlay from "./XlsxProposalOverlay.vue";
import type { OfficeEditProposal } from "@arcships/xlsx-core";
import type { XlsxAgentSession } from "../composables/useXlsxAgentSession";

const props = withDefaults(
  defineProps<{
    controller: XlsxViewerController;
    getCellStyle?: ((cell: XlsxCellAddress, context?: XlsxCellStyleContext) => Partial<CSSProperties> | undefined) | null;
    height?: string;
    /** Optional minimum height; the viewer itself does not impose one. */
    minHeight?: string | number;
    isDark?: boolean | null;
    rounded?: boolean;
    readOnly?: boolean;
    selectionColor?: string;
    selectionFillColor?: string;
    /**
     * Grid body renderer. `canvas` (default) paints the visible range into the
     * grid canvases; `dom` renders the same window as real `role="gridcell"`
     * elements with selectable text. Use `dom` as the accessibility mode, for
     * browser find on cell values, as a canvas fallback, or to inspect the
     * visible window while debugging. Switching modes keeps the scroll position
     * and the controller's selection.
     */
    renderMode?: XlsxGridRenderMode;
    /**
     * Chrome composition. `viewer` (default) is the upstream viewer split:
     * app row, grid and sheet tabs; hosts opt into the full Excel ribbon and
     * formula bar with `showRibbon` / `showFormulaBar`. `editor` renders the
     * upstream `EditorToolbar`: a 44px app bar with the workbook theme toggle
     * and actions menu, the lean format row plus the sheet/zoom row, and the
     * one-container formula row.
     */
    chromeVariant?: "viewer" | "editor";
    showDefaultToolbar?: boolean;
    showRibbon?: boolean;
    showFormulaBar?: boolean;
    showImages?: boolean;
    /**
     * Renders the sheet tab strip. Hiding it keeps the workbook state and the
     * rest of the chrome (grid, ribbon, formula bar); sheets can then only be
     * switched by host UI or `controller.setActiveTabIndex()`.
     */
    showSheetTabs?: boolean;
    /**
     * Renders Excel's extra sheet controls (previous/next arrows, add and remove
     * buttons) next to the tab strip. Off by default: the pinned Extend strip
     * only shows the tabs and scrolls horizontally, and the same commands live
     * in the tab context menu (`xlsx-insert-sheet` / `xlsx-delete-sheet`).
     */
    showSheetActions?: boolean;
    /**
     * Enables the subject-only sheet-management extensions (drag/reorder, tab
     * context menu, double-click rename and hidden-sheet unhide). Off by
     * default so a host that wants the upstream strip does not get Excel's
     * management surface implicitly.
     */
    enableSheetManagement?: boolean;
    /**
     * Renders the transient horizontal scrollbar while the strip is scrolling,
     * matching the upstream ScrollArea. Set `false` to hide scrollbars.
     */
    showScrollbar?: boolean;
    /**
     * Keeps a one-tab strip for a single-sheet workbook. Off by default because
     * upstream returns `null` when `sheets.length <= 1`.
     */
    showSingleSheetTabs?: boolean;
    /**
     * Renders the selection status bar under the sheet tabs. It shows the
     * selected cell/range, non-empty and numeric counts, sum, average, min and
     * max, and marks filtered or budget-truncated selections.
     */
    showStatusBar?: boolean;
    /**
     * Controlled active tab, as an index into `controller.tabs` (worksheets and
     * chartsheets interleaved). Leave `undefined` to let the controller own the
     * active tab; a number is mirrored onto the controller and reported back
     * through `update:activeTabIndex` when the viewer switches.
     */
    activeTabIndex?: number;
    showUpload?: boolean;
    /** Enables trackpad, pinch and double-tap zoom for the composite viewer. */
    enableGestureZoom?: boolean;
    /**
     * Locale for the built-in UI copy and, unless `documentLocale` is set, for
     * number and date formats that name no locale of their own.
     *
     * Built-in UI copy ships in `"en"` and `"zh-CN"`; other BCP-47 tags such
     * as `"de-DE"` keep the English UI copy while formatting numbers and dates
     * for that locale.
     */
    locale?: OfficeLocale;
    /**
     * Overrides the locale used by number and date formats that name none of
     * their own (`[$-407]`-style sections always win). Defaults to `locale`.
     */
    documentLocale?: string;
    messages?: OfficeMessagesOverride;
    /** Optional L1 Agent session for rendering pending proposal diff overlays. */
    agentSession?: XlsxAgentSession | null;
    /** Optional raw pending proposals list when not using `agentSession`. */
    proposals?: readonly OfficeEditProposal[];
  }>(),
  {
    getCellStyle: null,
    height: "100%",
    minHeight: undefined,
    isDark: false,
    rounded: true,
    readOnly: false,
    selectionColor: undefined,
    selectionFillColor: undefined,
    renderMode: "canvas",
    chromeVariant: "viewer",
    showDefaultToolbar: true,
    showRibbon: true,
    showFormulaBar: true,
    showImages: true,
    showSheetTabs: true,
    showSheetActions: false,
    enableSheetManagement: false,
    showScrollbar: true,
    showSingleSheetTabs: false,
    showStatusBar: true,
    showUpload: false,
    enableGestureZoom: true,
    locale: "en",
    documentLocale: undefined,
    messages: undefined,
    agentSession: null,
    proposals: undefined,
  }
);

const emit = defineEmits<{
  cellDoubleClick: [cell: XlsxCellAddress];
  upload: [];
  /** Editor app bar asked for the workbook theme to flip (host owns the theme). */
  toggleTheme: [];
  /** Editor format row pivot command; pivot authoring is a host capability. */
  pivot: [action: "insert" | "fields"];
  /**
   * A supported workbook was dropped on the viewer. The controller has already
   * started loading it through the same pipeline as the file picker; hosts
   * listen to refresh their own file label.
   */
  fileDrop: [file: File];
  /** Committed tab switch: `tab` is the full entry, so `kind` stays readable. */
  tabChange: [tab: XlsxWorkbookTab];
  "update:activeTabIndex": [index: number];
  "update:readOnly": [value: boolean];
  searchStateChange: [state: XlsxSearchState];
  "load-deferred": [payload: XlsxDeferredLoadPayload];
  "deferred-resumed": [payload: XlsxDeferredLoadPayload];
  "deferred-cancel": [payload: XlsxDeferredLoadPayload];
  proposalAccept: [proposalId: string];
  proposalReject: [proposalId: string];
}>();

type XlsxDeferredLoadPayload = { fileName: string; bytes: number };

const effectiveReadOnly = computed(() => props.readOnly || props.controller.isEditingLocked === true || props.controller.readOnly);
const activeProposals = computed<readonly OfficeEditProposal[]>(() =>
  props.agentSession ? props.agentSession.pendingProposals.value : (props.proposals ?? []),
);
function onProposalAccept(proposalId: string) {
  if (props.agentSession) {
    props.agentSession.acceptProposal(proposalId);
  }
  emit("proposalAccept", proposalId);
}
function onProposalReject(proposalId: string) {
  if (props.agentSession) {
    props.agentSession.rejectProposal(proposalId);
  }
  emit("proposalReject", proposalId);
}
const m = provideXlsxMessages(() => props.locale, () => props.messages);

// ── Drag-and-drop file import ──────────────────────────────────────
// Dropping a workbook replaces the current source through
// `controller.loadFile()`, so size limits, URL policy and the Worker path all
// stay identical to a file chosen in the dialog.
const dropError = ref("");
const fileDrop = useFileDrop({
  accept: { extensions: XLSX_FILE_EXTENSIONS, mimeTypes: XLSX_FILE_MIME_TYPES },
  onFile: async (file) => {
    dropError.value = "";
    emit("fileDrop", file);
    await props.controller.loadFile?.(file);
  },
  onReject: () => {
    dropError.value = m.value.xlsx.viewer.unsupportedDrop;
  },
});
const { isDragOver, onDragEnter, onDragOver, onDragLeave, onDrop } = fileDrop;
// A host-driven load replaces whatever the last rejected drop reported.
watch(() => props.controller.displayFileName, () => { dropError.value = ""; });
const localizedError = computed(() => {
  const sourceError = props.controller.sourceError;
  if (sourceError) {
    return { ...sourceError, message: localizeXlsxLoadError(sourceError, m.value.xlsx.errors) };
  }
  const error = props.controller.error;
  return error ? { ...error, message: error.message } : null;
});
const calculationMessage = computed(() => {
  const status = props.controller.calculationStatus;
  if (!status) return "";
  if (status.reason === "unresolved-sheet-refs") return m.value.xlsx.calculation.sheetMissing;
  if (status.reason === "recovery-snapshot-unavailable") return m.value.xlsx.calculation.snapshotUnavailable;
  return m.value.xlsx.calculation.failed;
});

// Number/date formats without a `[$-…]` section follow the host locale. The
// dedicated `documentLocale` prop wins; otherwise the viewer locale applies,
// except for the default "en" so a controller created with its own locale is
// not reset. Once a locale has been applied, switching back to the default
// resets the controller to its en-US default.
let hasAppliedDocumentLocale = false;
const effectiveDocumentLocale = computed(() => props.documentLocale ?? (props.locale === "en" ? undefined : props.locale));
watch(
  effectiveDocumentLocale,
  (locale) => {
    if (locale === undefined && !hasAppliedDocumentLocale) return;
    hasAppliedDocumentLocale = locale !== undefined;
    props.controller.setDocumentLocale?.(locale);
  },
  { immediate: true },
);

const deferredLoadBytes = computed(() => props.controller.deferredLoadFileSize ?? 0);
const deferredLoadSizeLabel = computed(() => formatBinaryBytes(deferredLoadBytes.value));
const deferredLoadFileName = computed(() => props.controller.displayFileName?.trim() || m.value.xlsx.viewer.deferredUntitled);
const deferredLoadPayload = computed<XlsxDeferredLoadPayload>(() => ({
  fileName: deferredLoadFileName.value,
  bytes: deferredLoadBytes.value,
}));

function onDeferredResume() {
  if (!props.controller.isLoadDeferred) return;
  emit("deferred-resumed", deferredLoadPayload.value);
  props.controller.continueDeferredLoad();
}

function onDeferredCancel() {
  if (!props.controller.isLoadDeferred) return;
  emit("deferred-cancel", deferredLoadPayload.value);
  props.controller.cancelDeferredLoad?.();
}

watch(
  () => props.controller.isLoadDeferred,
  (deferred) => {
    if (deferred) emit("load-deferred", deferredLoadPayload.value);
  },
  { immediate: true },
);

// Loading, error and sheet switches were rendered visually only. This live
// region is the shared Office announcement channel for workbook state; the
// selected cell is announced by XlsxSelectionOverlay.
const liveStatusMessage = computed(() => {
  if (props.controller.isLoading) return m.value.xlsx.viewer.live.loading;
  if (props.controller.error || props.controller.sourceError) return formatOfficeMessage(m.value.xlsx.viewer.live.error, { message: localizedError.value?.message ?? props.controller.error?.message ?? "" });
  const sheet = props.controller.activeSheet;
  if (sheet) return formatOfficeMessage(m.value.xlsx.viewer.live.sheetReady, { name: sheet.name });
  if (props.controller.activeTab?.kind === "chartsheet") return m.value.xlsx.viewer.live.chartsheetReady;
  return m.value.xlsx.viewer.live.empty;
});

type GridInstance = InstanceType<typeof XlsxGrid>;
const viewerRef = ref<HTMLElement | null>(null);
const bodyRef = ref<HTMLElement | null>(null);
const ribbonRef = ref<InstanceType<typeof XlsxRibbon> | null>(null);
const gridRef = ref<GridInstance | null>(null);
const viewerWidth = ref(0);
const viewerHeight = ref(0);
const inspectorOpen = ref(false);
const inspectorUserToggled = ref(false);
const inspectorTab = ref<"format" | "objects">("format");
const showGridLinesOverride = ref<boolean | null>(null);
let viewerResizeObserver: ResizeObserver | undefined;

const effectiveShowGridLines = computed(
  () => showGridLinesOverride.value ?? (props.controller.activeSheet?.showGridLines !== false),
);
const isMobileViewport = computed(() => viewerWidth.value > 0 && viewerWidth.value <= 640);
const inspectorPresentation = computed<OfficeInspectorPresentation>(() => {
  if (viewerWidth.value > 0 && viewerWidth.value <= 640) return "bottom-sheet";
  if (viewerWidth.value > 0 && viewerWidth.value <= 960) return "overlay-right";
  return "docked";
});

function syncViewerSize(): void {
  const el = viewerRef.value;
  if (!el) return;
  const rect = el.getBoundingClientRect?.();
  const w = Math.round(rect?.width || el.clientWidth || 0);
  const h = Math.round(rect?.height || el.clientHeight || 0);
  if (w > 0) viewerWidth.value = w;
  if (h > 0) viewerHeight.value = h;
  const canAutoOpenInspector =
    !effectiveReadOnly.value && props.chromeVariant === "editor" && w >= 1180 && h >= 600;
  if (!inspectorUserToggled.value) {
    inspectorOpen.value = canAutoOpenInspector;
  }
}

function toggleInspector(): void {
  inspectorUserToggled.value = true;
  inspectorOpen.value = !inspectorOpen.value;
}

function closeInspector(): void {
  inspectorUserToggled.value = true;
  inspectorOpen.value = false;
}

function toggleGridlines(): void {
  showGridLinesOverride.value = !effectiveShowGridLines.value;
}
const contextMenuRef = ref<{
  openAt(clientX: number, clientY: number, target?: unknown): boolean
  openForChart(chartId: string, clientX: number, clientY: number): boolean
  openForDrawing(kind: "image" | "shape", id: string, clientX: number, clientY: number): boolean
} | null>(null);
const gridViewport = ref({ height: 0, scrollLeft: 0, scrollTop: 0, width: 0 });
const authoringKind = ref<XlsxAuthoringDialogKind | null>(null);
const authoringOptions = ref<XlsxAuthoringDialogOptions>({});
// The tab strip points `aria-controls` at this id; both are unique per viewer.
const gridId = nextXlsxDomId("xlsx-grid");

// ── Sheet tab surface (controlled index + switch notification) ─────
// `activeTabIndex` is an index into `controller.tabs`, not into `sheets`:
// worksheets and chartsheets share one strip. `undefined` keeps the controller
// authoritative, which is the behavior every existing host already gets.
const controlledTabIndex = computed<number | undefined>(() => {
  const index = props.activeTabIndex;
  return typeof index === "number" && Number.isFinite(index) ? Math.trunc(index) : undefined;
});

// Set while the host's controlled index is being written to the controller, so
// that a host-driven restore is not reported back as a user switch.
let pendingControlledIndex: number | null = null;

function syncControlledTabIndex(): void {
  const index = controlledTabIndex.value;
  if (index === undefined) return;
  if (index === props.controller.activeTabIndex) return;
  // An out-of-range index is ignored, exactly like `setActiveTabIndex()`.
  if (index < 0 || index >= props.controller.tabs.length) return;
  pendingControlledIndex = index;
  props.controller.setActiveTabIndex(index);
  // The controller commits synchronously; the marker only has to survive the
  // flush that emits the events below.
  void nextTick(() => {
    if (pendingControlledIndex === index) pendingControlledIndex = null;
  });
}

// A controlled value can arrive before the workbook is parsed, so the first
// tabs of a load are the other moment it can be mirrored onto the controller.
watch(controlledTabIndex, syncControlledTabIndex, { immediate: true });
watch(
  () => props.controller.tabs.length > 0,
  (hasTabs) => {
    if (hasTabs) syncControlledTabIndex();
  },
);

// `tabChange` reports committed switches only. Tabs are rebuilt into new
// objects for renames, visibility changes, reorders and removals, so the active
// tab is compared by what identifies the sheet rather than by tab object or
// index: a rename keeps the tab id (the workbook slot), while a reorder or a
// slot shift keeps the name.
const activeTabKey = computed(() => {
  const tab = props.controller.activeTab;
  return tab ? `${tab.index}:${tab.kind}:${tab.id}:${tab.name}` : null;
});

let reportedTab: { count: number; tab: XlsxWorkbookTab } | null = null;

// A reload clears the strip and starts a new workbook; the next tab it shows is
// an opening tab again, not a switch. Declared before the tab watcher so a
// flush that replaces one workbook with another clears the previous tab first.
watch(
  () => props.controller.tabs.length,
  (count) => {
    if (count === 0) reportedTab = null;
  },
);

function isSameSheet(next: XlsxWorkbookTab, count: number): boolean {
  const previous = reportedTab;
  if (!previous || previous.tab.kind !== next.kind) return false;
  if (previous.tab.name === next.name) return true;
  // A rename keeps the tab id and does not change how many tabs are shown; a
  // removal can hand that id to a neighbouring sheet, so it also needs the
  // count to stay put before the id counts as the same sheet.
  return previous.tab.id === next.id && previous.count === count;
}

watch(
  activeTabKey,
  () => {
    const tab = props.controller.activeTab;
    if (!tab) return;
    const count = props.controller.tabs.length;
    const openingTab = reportedTab === null;
    const sameSheet = isSameSheet(tab, count);
    reportedTab = { count, tab };
    // The workbook's opening tab is not a switch, and neither is a tab the host
    // itself selected through `activeTabIndex`.
    if (openingTab || sameSheet || pendingControlledIndex === props.controller.activeTabIndex) return;
    emit("tabChange", tab);
  },
  { immediate: true },
);

watch(
  () => props.controller.activeTabIndex,
  (index) => {
    // A value the host already passed in needs no echo.
    if (index === controlledTabIndex.value) return;
    emit("update:activeTabIndex", index);
  },
);

/**
 * Element that opened the authoring dialog. Closing returns focus to it so the
 * spreadsheet keeps the keyboard after an Escape/backdrop dismissal.
 */
let authoringInvoker: HTMLElement | null = null;

function openAuthoring(kind: XlsxAuthoringDialogKind, options?: XlsxAuthoringDialogOptions) {
  authoringInvoker = typeof document === "undefined"
    ? null
    : (document.activeElement as HTMLElement | null);
  authoringOptions.value = options ?? {};
  if (options?.chartId) {
    props.controller.selectChart?.(options.chartId);
  }
  authoringKind.value = kind;
}

async function closeAuthoring(): Promise<void> {
  authoringKind.value = null;
  authoringOptions.value = {};
  const target = authoringInvoker ?? viewerRef.value;
  authoringInvoker = null;
  await nextTick();
  target?.focus?.();
}

function onPivot(action: "insert" | "fields"): void {
  emit("pivot", action);
  const ext = props.controller as XlsxViewerController & {
    createPivotSummarySheet?: () => boolean;
  };
  if (action === "insert") {
    ext.createPivotSummarySheet?.();
  } else if (action === "fields") {
    inspectorUserToggled.value = true;
    inspectorTab.value = "objects";
    inspectorOpen.value = true;
  }
}

function onStartFormulaEdit(cell: XlsxCellAddress, initialValue: string): void {
  if (effectiveReadOnly.value) return;
  const grid = gridRef.value as (GridInstance & {
    startEdit?: (target: XlsxCellAddress, value?: string) => void;
  }) | null;
  grid?.startEdit?.(cell, initialValue);
}
const gridElement = computed<HTMLElement | null>(() => gridRef.value?.scrollContainer ?? null);
const surfaceSearch = useXlsxSearch(
  () => props.controller,
  {
    scrollToCell: async (cell) => {
      await nextTick();
      gridRef.value?.scrollToCell(cell);
    },
  },
);

const viewerStyle = computed<CSSProperties>(() => ({
  blockSize: props.height,
  borderRadius: props.rounded ? "12px" : "0px",
  display: "flex",
  flex: "1 1 auto",
  flexDirection: "column",
  inlineSize: "100%",
  isolation: "isolate",
  maxHeight: props.height === "100%" ? "100%" : "none",
  maxWidth: "100%",
  minHeight: typeof props.minHeight === "number" ? `${props.minHeight}px` : props.minHeight ?? "0px",
  minWidth: "0px",
  /* `clip` keeps a focused descendant (grid, formula input) from scrolling the
   * viewer root itself; the grid owns the only scroll container. */
  overflow: "clip",
  position: "relative",
  width: "100%",
  backgroundColor: props.isDark ? "#0f0f10" : "#ffffff",
  color: props.isDark ? "#e4e4e7" : "#18181b",
  outline: isDragOver.value ? FILE_DROP_OUTLINE : "none",
}));

let printPageStyle: HTMLStyleElement | undefined;

function syncPrintPageSize(): void {
  const browserDocument = globalThis.document;
  if (!browserDocument) return;
  const layout = props.controller.printLayout;
  const firstPage = props.controller.isPrintPreviewOpen ? layout?.pages[0] : undefined;
  if (firstPage) {
    if (!printPageStyle || printPageStyle.isConnected === false) {
      printPageStyle = browserDocument.createElement("style");
      if (printPageStyle.dataset) printPageStyle.dataset.officePrintPage = "xlsx";
      browserDocument.head.append(printPageStyle);
    }
    printPageStyle.textContent = `@page { size: ${(firstPage.widthPx / 96).toFixed(2)}in ${(firstPage.heightPx / 96).toFixed(2)}in; margin: 0; }`;
    return;
  }
  const sheet = props.controller.activeSheet;
  if (!sheet || sheet.maxUsedCol < sheet.minUsedCol || sheet.maxUsedRow < sheet.minUsedRow) {
    printPageStyle?.remove?.();
    printPageStyle = undefined;
    return;
  }
  let width = 0;
  for (let column = sheet.minUsedCol; column <= sheet.maxUsedCol; column++) {
    width += sheet.colWidths[column] ?? sheet.defaultColWidthPx;
  }
  let height = 0;
  for (let row = sheet.minUsedRow; row <= sheet.maxUsedRow; row++) {
    height += sheet.rowHeights[row] ?? sheet.defaultRowHeightPx;
  }
  if (width <= 0 || height <= 0) return;
  if (!printPageStyle) {
    printPageStyle = browserDocument.createElement("style");
    if (printPageStyle.dataset) printPageStyle.dataset.officePrintPage = "xlsx";
    browserDocument.head.append(printPageStyle);
  }
  printPageStyle.textContent = `@page { size: ${Math.round(width)}px ${Math.round(height)}px; margin: 0; }`;
}

watch(
  () => [
    props.controller.activeSheet?.name,
    props.controller.activeSheet?.minUsedCol,
    props.controller.activeSheet?.maxUsedCol,
    props.controller.activeSheet?.minUsedRow,
    props.controller.activeSheet?.maxUsedRow,
    props.controller.isPrintPreviewOpen,
    props.controller.printLayout?.pages[0]?.widthPx,
    props.controller.printLayout?.pages[0]?.heightPx,
  ] as const,
  syncPrintPageSize,
  { immediate: true },
);

/** True while the inline cell editor owns the keyboard. */
function isCellEditorOpen(event: KeyboardEvent): boolean {
  const grid = gridRef.value as (GridInstance & { isEditingCell?: boolean }) | null;
  if (grid?.isEditingCell === true) return true;
  const target = event.target as { closest?: (selector: string) => unknown } | null;
  if (!target || typeof target.closest !== "function") return false;
  try {
    return Boolean(target.closest('[data-testid="xlsx-cell-editor"]'));
  } catch {
    return false;
  }
}

/** True while a text field (formula bar, name box) owns Escape. */
function isTextInputOpen(event: KeyboardEvent): boolean {
  const target = event.target as { closest?: (selector: string) => unknown } | null;
  if (!target || typeof target.closest !== "function") return false;
  try {
    return Boolean(target.closest("input, textarea, [contenteditable='true']"));
  } catch {
    return false;
  }
}

function onKeydown(event: KeyboardEvent) {
  if (event.key === "Escape" && props.controller.isPrintPreviewOpen) {
    event.preventDefault();
    props.controller.closePrintPreview();
    return;
  }
  if (
    (props.showDefaultToolbar || props.showRibbon)
    && (event.ctrlKey || event.metaKey)
    && event.key.toLocaleLowerCase() === "f"
  ) {
    event.preventDefault();
    ribbonRef.value?.openSearch();
    return;
  }

  if (!props.controller) return;

  // Escape cancels a pending cut wherever the focus sits, mirroring the grid's
  // own handler. Drawings keep their own pending cut without a cell range, so
  // the controller, not `cutState`, decides whether anything was cancelled.
  // The inline editor and the formula bar own Escape while they
  // are open, exactly like they own the other grid shortcuts.
  if (
    event.key === "Escape"
    && !isCellEditorOpen(event)
    && !isTextInputOpen(event)
    && props.controller.cancelCut?.()
  ) {
    event.preventDefault();
    return;
  }

  // Excel's sheet-switching shortcut. It is a navigation key, so read-only
  // viewers keep it, but an open cell editor owns every key including this one.
  if ((event.ctrlKey || event.metaKey) && (event.key === "PageUp" || event.key === "PageDown")) {
    const tabs = props.controller.tabs ?? [];
    if (tabs.length === 0 || isCellEditorOpen(event)) return;
    event.preventDefault();
    const offset = event.key === "PageDown" ? 1 : -1;
    const current = props.controller.activeTabIndex;
    const next = Math.min(Math.max(current + offset, 0), tabs.length - 1);
    if (next !== current) props.controller.setActiveTabIndex(next);
    return;
  }

  if (effectiveReadOnly.value) return;
  if (isCellEditorOpen(event)) return;

  if ((event.ctrlKey || event.metaKey) && event.key === "z") {
    event.preventDefault();
    props.controller.undo();
    return;
  }
  if ((event.ctrlKey || event.metaKey) && event.key === "y") {
    event.preventDefault();
    props.controller.redo();
    return;
  }
}

function onCellDoubleClick(cell: XlsxCellAddress) {
  emit("cellDoubleClick", cell);
}

function onReadOnlyChange(value: boolean) {
  emit("update:readOnly", value);
}

// ── Gesture zoom (composite viewer) ─────────────────────────────────
type GridZoomAnchor = NonNullable<ReturnType<GridInstance["captureZoomAnchor"]>>;

let pendingAnchor: { anchor: GridZoomAnchor; requestedZoom: number; token: number } | undefined;
let pendingZoom: number | undefined;
let gestureToken = 0;

function currentZoom(): number {
  return clampSurfaceZoom(props.controller.zoomScale / 100);
}

function requestViewerZoom(nextZoom: number, clientX: number, clientY: number): void {
  if (props.enableGestureZoom === false) return;
  const current = currentZoom();
  const target = clampSurfaceZoom(nextZoom);
  if (target === (pendingZoom ?? current)) return;
  const token = ++gestureToken;
  const anchor = gridRef.value?.captureZoomAnchor(clientX, clientY) ?? null;
  pendingZoom = target;
  pendingAnchor = anchor ? { anchor, requestedZoom: target, token } : undefined;
  props.controller.setZoomScale(target * 100);
}

const touchGestures = createTouchGestureTracker({
  isEnabled: () => props.enableGestureZoom !== false,
  isDoubleTapEnabled: () => effectiveReadOnly.value,
  getZoom: currentZoom,
  onZoom: (zoom, center) => requestViewerZoom(zoom, center.clientX, center.clientY),
  onDoubleTap: (pointer) => requestViewerZoom(nextDoubleTapZoom(currentZoom()), pointer.clientX, pointer.clientY),
  onLongPress: (pointer) => {
    contextMenuRef.value?.openAt(pointer.clientX, pointer.clientY, pointer.target);
  },
});

function onChartContextMenu(payload: { chartId: string; clientX: number; clientY: number }): void {
  contextMenuRef.value?.openForChart(payload.chartId, payload.clientX, payload.clientY);
}

function onDrawingContextMenu(payload: {
  id: string;
  kind: "image" | "shape";
  clientX: number;
  clientY: number;
}): void {
  contextMenuRef.value?.openForDrawing(payload.kind, payload.id, payload.clientX, payload.clientY);
}

function onTouchPointerDown(event: PointerEvent): void { touchGestures.pointerDown(event); }
function onTouchPointerMove(event: PointerEvent): void { touchGestures.pointerMove(event); }
function onTouchPointerUp(event: PointerEvent): void { touchGestures.pointerUp(event); }
function onTouchPointerCancel(event: PointerEvent): void { touchGestures.pointerCancel(event); }

function onWheel(event: WheelEvent): void {
  if (props.enableGestureZoom === false || event.defaultPrevented) return;
  // Chrome/Edge report trackpad pinch as ctrl+wheel; macOS reports Cmd+wheel
  // for explicit zoom shortcuts. Both must stay inside the viewer.
  if (!event.ctrlKey && !event.metaKey) return;
  event.preventDefault();
  requestViewerZoom(
    nextSurfaceZoom(pendingZoom ?? currentZoom(), event.deltaY, event.deltaMode),
    event.clientX,
    event.clientY,
  );
}

watch(() => props.controller.zoomScale, (value) => {
  if (typeof value !== "number" || !Number.isFinite(value)) return;
  const normalized = clampSurfaceZoom(value / 100);
  const restore = pendingAnchor?.requestedZoom === normalized ? pendingAnchor : undefined;
  pendingAnchor = undefined;
  pendingZoom = undefined;
  if (!restore) {
    gestureToken += 1;
    return;
  }
  void nextTick().then(() => {
    const apply = () => {
      if (restore.token === gestureToken) gridRef.value?.restoreZoomAnchor(restore.anchor);
    };
    if (typeof requestAnimationFrame === "function") requestAnimationFrame(apply);
    else apply();
  });
});

watch(() => props.controller.activeTabIndex, () => {
  gestureToken += 1;
  pendingAnchor = undefined;
  pendingZoom = undefined;
});

onMounted(() => {
  syncViewerSize();
  if (typeof ResizeObserver !== "undefined" && viewerRef.value) {
    viewerResizeObserver = new ResizeObserver(syncViewerSize);
    viewerResizeObserver.observe(viewerRef.value);
  }
  const element = bodyRef.value;
  if (!element) return;
  element.addEventListener("pointerdown", onTouchPointerDown, { passive: true });
  element.addEventListener("pointermove", onTouchPointerMove, { passive: true });
  element.addEventListener("pointerup", onTouchPointerUp);
  element.addEventListener("pointercancel", onTouchPointerCancel);
  element.addEventListener("wheel", onWheel, { passive: false });
});

onBeforeUnmount(() => {
  viewerResizeObserver?.disconnect();
  viewerResizeObserver = undefined;
  printPageStyle?.remove?.();
  printPageStyle = undefined;
  gestureToken += 1;
  touchGestures.reset();
  const element = bodyRef.value;
  element?.removeEventListener("pointerdown", onTouchPointerDown);
  element?.removeEventListener("pointermove", onTouchPointerMove);
  element?.removeEventListener("pointerup", onTouchPointerUp);
  element?.removeEventListener("pointercancel", onTouchPointerCancel);
  element?.removeEventListener("wheel", onWheel);
});

watch(surfaceSearch.searchState, (next) => {
  emit("searchStateChange", next);
}, { immediate: true });

defineExpose({
  search: surfaceSearch.search,
  activateSearchMatch: surfaceSearch.activateSearchMatch,
  searchNext: surfaceSearch.searchNext,
  searchPrevious: surfaceSearch.searchPrevious,
  clearSearch: surfaceSearch.clearSearch,
  getSearchState: surfaceSearch.getSearchState,
  scrollToCell: async (cell: XlsxCellAddress) => {
    await nextTick();
    gridRef.value?.scrollToCell(cell);
  },
});
</script>

<style scoped>
.xlsx-viewer {
  container: xlsx-viewer / inline-size;
  font-family: var(--office-font-sans, -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif);
  font-size: 12px;
}
/* The viewer root is focusable for keyboard users; keep that focus visible. */
.xlsx-viewer:focus-visible { outline: 2px solid #2563eb; outline-offset: -2px; }

.xlsx-viewer__workspace {
  display: flex;
  flex: 1 1 auto;
  min-height: 0;
  min-width: 0;
  position: relative;
  overflow: hidden;
}

.xlsx-viewer__body {
  display: flex;
  flex: 1;
  min-height: 360px;
  min-width: 0;
  position: relative;
  touch-action: pan-x pan-y;
}

/* The pinned editor keeps a 25-row (508px) grid minimum at phone widths, so its
 * tab strip starts at y=861 and is clipped by the 626px route card. Keep that
 * reference behaviour instead of shrinking the body to reveal the tabs. */
@media (max-width: 639.98px) {
  .xlsx-viewer--editor .xlsx-viewer__body {
    min-height: 508px;
  }
}

.xlsx-viewer__loading,
.xlsx-viewer__error,
.xlsx-viewer__empty {
  align-items: center;
  display: flex;
  flex: 1;
  justify-content: center;
}

.xlsx-viewer__calculation-status {
  background: rgba(245, 158, 11, 0.12);
  border-block-end: 1px solid rgba(245, 158, 11, 0.35);
  color: inherit;
  font-size: 12px;
  line-height: 1.4;
  padding: 6px 12px;
}

.xlsx-viewer__drop-error {
  background: rgba(220, 38, 38, 0.12);
  border-block-end: 1px solid rgba(220, 38, 38, 0.35);
  color: inherit;
  font-size: 12px;
  line-height: 1.4;
  padding: 6px 12px;
}

.xlsx-viewer__loading-text,
.xlsx-viewer__error-text,
.xlsx-viewer__empty-text {
  opacity: 0.6;
}

.xlsx-viewer__deferred {
  align-items: center;
  display: flex;
  flex: 1;
  justify-content: center;
  min-height: 0;
  min-width: 0;
  padding: 24px;
}

.xlsx-viewer__deferred-card {
  background: var(--office-popover, #ffffff);
  border: var(--office-border-width, 1px) solid var(--office-border, #d4d4d8);
  border-radius: var(--office-radius-lg, 12px);
  box-shadow: 0 12px 32px color-mix(in oklab, var(--office-foreground, #18181b) 12%, transparent);
  display: flex;
  flex-direction: column;
  gap: 10px;
  max-width: 420px;
  padding: 20px;
  text-align: center;
  width: 100%;
}

.xlsx-viewer__deferred-title {
  font-size: 14px;
  font-weight: 600;
}

.xlsx-viewer__deferred-file {
  font-weight: 600;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.xlsx-viewer__deferred-size {
  color: var(--office-muted-foreground, #71717a);
  line-height: 1.5;
}

.xlsx-viewer__deferred-actions {
  display: flex;
  gap: 8px;
  justify-content: center;
  margin-top: 4px;
}

.xlsx-viewer__deferred-button {
  background: transparent;
  border: var(--office-border-width, 1px) solid var(--office-input, #d4d4d8);
  border-radius: var(--office-radius-md, 7px);
  color: inherit;
  cursor: pointer;
  font: inherit;
  font-size: var(--office-text-xs, 0.75rem);
  padding: 7px 16px;
}

.xlsx-viewer__deferred-button:hover:not(:disabled) {
  background: rgba(113, 113, 122, 0.12);
}

.xlsx-viewer__deferred-button--primary {
  background: var(--office-primary, #2563eb);
  border-color: var(--office-primary, #2563eb);
  color: var(--office-primary-foreground, #ffffff);
}

.xlsx-viewer__deferred-button--primary:hover:not(:disabled) {
  background: color-mix(in oklab, var(--office-primary, #2563eb) 88%, transparent);
}

.xlsx-viewer__deferred-button:disabled {
  cursor: default;
  opacity: 0.5;
}

.xlsx-viewer__deferred-button:focus-visible {
  outline: 2px solid var(--office-ring, #2563eb);
  outline-offset: 2px;
}

@media print {
  .xlsx-toolbar { display: none !important; }
  .xlsx-viewer {
    border-radius: 0 !important;
    height: auto !important;
    min-height: 0 !important;
    overflow: visible !important;
  }
  .xlsx-toolbar,
  .xlsx-ribbon,
  .xlsx-formula-bar,
  .xlsx-sheet-tabs,
  .xlsx-status-bar,
  .xlsx-context-menu,
  .xlsx-grid__edit-input,
  .xlsx-grid__edit-mirror,
  .xlsx-grid__comment-popover,
  .xlsx-viewer__deferred,
  .xlsx-viewer__calculation-status,
  .xlsx-live-status { display: none !important; }
  .xlsx-viewer__body { display: block !important; overflow: visible !important; }
  .xlsx-viewer--print-preview .xlsx-viewer__body > :not(.xlsx-print-preview) { display: none !important; }
  .xlsx-viewer--print-preview { background: #ffffff !important; }
}
</style>

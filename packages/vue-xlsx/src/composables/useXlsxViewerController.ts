import { ref, computed, watch, onUnmounted, shallowRef, nextTick } from "vue";
import { formatOfficeMessage, officeMessagesEn } from "@arcships/office-interaction";
import {
  createLatestTaskCoordinator,
  createOfficeTaskSequence,
  sanitizeOfficeUrl,
  type OfficeLoadTask,
  type OfficeSource,
  type OfficeUrlPolicy,
} from "@arcships/office-runtime";
import type { Workbook } from "@arcships/xlsx-core";
import type {
  UseXlsxViewerControllerOptions,
  XlsxCellAddress,
  XlsxCellEditRequest,
  XlsxCellRange,
  XlsxChart,
  XlsxChartElementSelection,
  XlsxChartsheet,
  XlsxDataValidation,
  XlsxDataValidationFeedback,
  XlsxFormControl,
  XlsxHighlightRangesOptions,
  XlsxImage,
  XlsxNamedRange,
  XlsxRangeHighlight,
  XlsxShape,
  XlsxSheetData,
  XlsxTable,
  XlsxTableSortState,
  XlsxLoadError,
  XlsxLoadFileSource,
  XlsxSourceState,
  XlsxViewerController,
  XlsxWorkbookTab,
  XlsxDiagnostic,
  XlsxRuntime
} from "@arcships/xlsx-core";
import {
  XlsxWorkerClient,
  XlsxWorkerError,
  applyWorkbookDefinedNames,
  createXlsxRuntime,
  validateXlsxArchive,
  loadWorkbookChartAssets,
  mergeWorkbookImageAssets,
  mergeWorkbookSheetAuthoringAssets,
  normalizeWorkbookDefinedNames,
  parseDispImgFormula,
  revokeWorkbookImageAssets,
  safeCalculate,
  toDefinedNameSummary,
  trackXlsxWorkbookLifetime,
  type SafeCalculateSkipReason,
  type WorkbookChartAssets,
  type WorkbookImageAssets,
  type WorkbookImageSheetOrigin,
  type XlsxCellNumberFormatInput
} from "@arcships/xlsx-core";
import {
  DEFAULT_DEFER_LOADING_ABOVE_BYTES,
  DEFAULT_HISTORY_MAX_BYTES,
  DEFAULT_MAX_FILE_SIZE_BYTES,
  DEFAULT_ZOOM_TAB_KEY,
  MAX_ZOOM_SCALE,
  MIN_ZOOM_SCALE,
  isAbortError,
  createHistoryBudget,
  HISTORY_LIMIT,
  pushHistoryEntry,
  scheduleLowPriorityTask,
  type CellMutationState,
  type HistoryEntry,
  type RangeCellMutation,
  type SelectionSnapshot,
  type SnapshotHistoryEntry,
  type XlsxCalculationOutcome,
  type XlsxCalculationStatus
} from "./internal";
import {
  clampZoomScale,
  resolveDefaultZoomScale,
  resolveNextZoomScale,
  buildSheetList,
  buildVisibleSheetIndexMap,
  convertCsvBufferToXlsx,
  convertNormalizedSpreadsheetBuffer,
  convertXlsbBufferToXlsx,
  resolveWorkbookSource,
  parseWorkbookBuffer,
  createHistoryDomain
} from "./workbook-state";
import { createEditingDomain } from "./editing";
import { createReplaceDomain } from "./replace";
import { createSheetOrderDomain } from "./sheet-order";
import { createSheetVisibilityDomain } from "./sheet-visibility";
import { createStructureDomain } from "./structure";
import { createPrintDomain } from "./print";
import { createAuthoringDomain } from "./authoring";
import { createDataOpsDomain } from "./data-ops";
import { createClipboardDomain } from "./clipboard";
import { createAutoFilterDomain } from "./auto-filter";
import {
  createChartImageDomain,
  loadWorkbookImageAssets,
  shouldSkipXmlParsingForWorkbook
} from "./chart-controller";
import { createNavigationDomain } from "./navigation";
import {
  XLSX_RANGE_HIGHLIGHT_DEFAULT_COLOR,
  collectChartRangeHighlights,
  normalizeHighlightRange
} from "./chart-range-highlight";
import {
  XlsxFileSizeLimitExceededError,
  createWorkbookTooLargeError,
  decodeHtmlEntities,
  fileStem,
  preflightWorkbookBuffer,
  resolveDisplayFileName,
  sanitizeSavedWorkbookBytes
} from "./formatting";
import { cellAddressToA1, parseA1RangeReference, rangeToA1 } from "./selection";
import { normalizeDocumentLocale } from "./number-locale";
import {
  checkCellValueAgainstDataValidation,
  findDataValidationForCell,
  isSheetEditingLocked,
  resolveDataValidationListOptions
} from "./validation";
import { toXlsxLoadError } from "@arcships/xlsx-core";
import { registerXlsxControllerAgentHooks } from "./agent-internal";
import { rebuildWorkbookFromBytes } from "./workbook-rebuild";

type DeferredWorkbookLoad = {
  buffer: ArrayBuffer;
  fileName?: string;
  inputFormat: "csv" | "xlsb" | "tsv" | "legacy" | "workbook";
  csvConverted?: boolean;
  xlsbConverted?: boolean;
  legacyNormalized?: boolean;
  isOle2Biff8?: boolean;
  /** Original source bytes retained for download and input-size diagnostics. */
  sourceBuffer: ArrayBuffer;
  requestId: number;
  resolvedUrl?: string;
  sourceKind: "file" | "url";
  state: "deferred" | "running" | "settled";
  task: OfficeLoadTask;
  archiveValidated?: boolean;
};

const WORKER_CELL_SNAPSHOT_CACHE_MAX_ENTRIES = 512;

type WorkerCellSnapshot = {
  displayValue: string;
  formula: string;
  numberFormat?: XlsxCellNumberFormatInput | null;
};

/** Bounded LRU for Worker cell snapshots; browsing a sheet must not grow forever. */
class WorkerCellSnapshotCache extends Map<string, WorkerCellSnapshot> {
  private readonly maxEntries: number;

  constructor(maxEntries = WORKER_CELL_SNAPSHOT_CACHE_MAX_ENTRIES) {
    super();
    this.maxEntries = maxEntries;
  }

  override get(key: string) {
    const value = super.get(key);
    if (value !== undefined) {
      super.delete(key);
      super.set(key, value);
    }
    return value;
  }

  override set(key: string, value: WorkerCellSnapshot) {
    super.delete(key);
    super.set(key, value);
    while (this.size > this.maxEntries) {
      const oldest = this.keys().next().value;
      if (oldest === undefined) break;
      super.delete(oldest);
    }
    return this;
  }
}

export function useXlsxViewerController(options: UseXlsxViewerControllerOptions): XlsxViewerController {
  const {
    allowProtectedSheetEditing = false,
    allowResizeInReadOnly = true,
    createWorker,
    deferLoadingAboveBytes = DEFAULT_DEFER_LOADING_ABOVE_BYTES,
    file,
    fileName,
    historyMaxBytes = DEFAULT_HISTORY_MAX_BYTES,
    historyMaxEntries = HISTORY_LIMIT,
    locale: configuredLocale,
    maxFileSizeBytes: configuredMaxFileSizeBytes,
    onDiagnostic,
    readOnly: initialRequestedReadOnly = false,
    readOnlyAboveBytes = 0,
    runtime: configuredRuntime,
    showHiddenSheets: configuredShowHiddenSheets,
    skipXmlParsing: configuredSkipXmlParsing,
    src,
    urlPolicy,
    useWorker = true,
    workerUrl,
  } = options;
  const ownsXlsxRuntime = configuredRuntime === undefined;
  const historyBudget = createHistoryBudget(historyMaxEntries, historyMaxBytes);
  const maxFileSizeBytes = configuredMaxFileSizeBytes
    ?? configuredRuntime?.limits?.maxInputBytes
    ?? DEFAULT_MAX_FILE_SIZE_BYTES;
  const xlsxRuntime = (configuredRuntime as XlsxRuntime | undefined) ?? createXlsxRuntime({
    createWorker,
    workerUrl,
    limits: { maxInputBytes: maxFileSizeBytes },
  });
  const sourceInputLimits = [maxFileSizeBytes, xlsxRuntime.limits?.maxInputBytes]
    .filter((value): value is number => typeof value === "number" && Number.isFinite(value) && value > 0);
  const sourceMaxInputBytes = sourceInputLimits.length > 0
    ? Math.min(...sourceInputLimits)
    : undefined;
  const showHiddenSheetsMode = ref(configuredShowHiddenSheets ?? xlsxRuntime.parseOptions.showHiddenSheets ?? false);
  const skipXmlParsing = configuredSkipXmlParsing ?? xlsxRuntime.parseOptions.skipXmlParsing ?? false;

  // The initial source is captured once, but drag-and-drop import replaces it
  // later. Keeping it in refs lets `loadFile()` reuse the exact load watcher
  // below instead of growing a second loading path.
  const sourceFile = shallowRef<ArrayBuffer | undefined>(file);
  const sourceUrl = ref<string | undefined>(src);
  const sourceFileName = ref<string | undefined>(fileName);
  // Bumped when the same bytes are loaded again, so a repeated `loadFile()`
  // still reloads instead of silently matching the previous shallow ref.
  const sourceRevision = ref(0);

  // ═══════════════════════════════════════════════════════════════════
  // State
  // ═══════════════════════════════════════════════════════════════════
  const isLoading = ref(Boolean(sourceFile.value ?? sourceUrl.value));
  const error = ref<Error | null>(null);
  const sourceState = ref<XlsxSourceState>(sourceFile.value || sourceUrl.value ? "loading" : "idle");
  const sourceError = ref<XlsxLoadError | null>(null);
  const workbook = ref<Workbook | null>(null);
  const sheets = ref<XlsxSheetData[]>([]);
  const chartsByWorkbookSheetIndex = ref<XlsxChart[][]>([]);
  const chartsheets = ref<XlsxChartsheet[]>([]);
  const tabs = ref<XlsxWorkbookTab[]>([]);
  const isChartsLoading = ref(false);
  const workerTablesByWorkbookSheetIndex = ref<XlsxTable[][]>([]);
  const formControlsByWorkbookSheetIndex = ref<XlsxFormControl[][]>([]);
  const imagesByWorkbookSheetIndex = ref<XlsxImage[][]>([]);
  const shapesByWorkbookSheetIndex = ref<XlsxShape[][]>([]);
  const activeSheetIndex = ref(0);
  const activeTabIndex = ref(0);
  const zoomScaleOverridesByTabId = ref<Record<string, number>>({});
  const activeCell = ref<XlsxCellAddress | null>(null);
  const selection = ref<XlsxCellRange | null>(null);
  const selectedChartId = ref<string | null>(null);
  const selectedChartElement = ref<XlsxChartElementSelection | null>(null);
  const manualHighlightedRanges = ref<XlsxRangeHighlight[]>([]);
  const chartHighlightsSuppressed = ref(false);
  const selectedImageId = ref<string | null>(null);
  const selectedShapeId = ref<string | null>(null);
  const revision = ref(0);
  const selectionAnchorRef = shallowRef<XlsxCellAddress | null>(null);
  const undoStackRef = shallowRef<HistoryEntry[]>([]);
  const redoStackRef = shallowRef<HistoryEntry[]>([]);
  const isApplyingHistoryRef = shallowRef(false);
  const historyRevision = ref(0);
  const shouldAutoCalculate = ref(false);
  const calculationStatus = ref<XlsxCalculationStatus | null>(null);
  let autoCalculateDisabledByFailure = false;
  const workerCellSnapshotRevision = ref(0);
  const isWorkerBacked = ref(false);
  const sortState = ref<XlsxTableSortState | null>(null);
  const forcedReadOnly = ref(false);
  const editRequestRef = ref<XlsxCellEditRequest | null>(null);
  const definedNameOverridesRef = ref<Record<string, XlsxNamedRange>>({});
  const removedDefinedNamesRef = ref<string[]>([]);
  const dataValidationFeedback = ref<XlsxDataValidationFeedback | null>(null);
  const lastExportWarning = ref<string | null>(null);
  const detectedSourceFormat = ref<string | undefined>(undefined);
  const isConvertedFromLegacy = ref(false);
  const deferredBufferRef = shallowRef<ArrayBuffer | null>(null);
  const deferredLoadRequestIdRef = shallowRef<number | null>(null);
  const deferredLoadRef = shallowRef<DeferredWorkbookLoad | null>(null);
  const sourceBufferRef = shallowRef<ArrayBuffer | null>(null);
  const deferredLoadFileSize = ref<number | null>(null);
  const imageAssetsRef = shallowRef<WorkbookImageAssets | null>(null);
  const chartAssetsRef = shallowRef<WorkbookChartAssets | null>(null);
  const chartLoadRequestTokenRef = shallowRef(0);
  const chartDisplayFallbackCleanupRef = shallowRef<(() => void) | null>(null);
  const sheetOriginsRef = shallowRef<Array<WorkbookImageSheetOrigin | null>>([]);
  const workerClientRef = shallowRef<XlsxWorkerClient | null>(null);
  const workerCellSnapshotCacheRef = shallowRef<Map<string, WorkerCellSnapshot>>(new WorkerCellSnapshotCache());
  const documentLocale = ref(normalizeDocumentLocale(configuredLocale));
  let latestLoadRequestId = 0;
  const xlsxRuntimeId = xlsxRuntime.id;
  const xlsxTaskSequence = createOfficeTaskSequence(xlsxRuntimeId);
  const xlsxLoadCoordinator = createLatestTaskCoordinator(xlsxTaskSequence);
  const disposedWorkbooks = new WeakSet<object>();
  let activeWorksheetHandle: {
    workbook: Workbook;
    workbookSheetIndex: number;
    worksheet: ReturnType<Workbook["getSheet"]>;
  } | null = null;

  function isCurrentLoadRequest(requestId: number): boolean {
    return requestId === latestLoadRequestId;
  }
  function getCurrentLoadRequestId(): number {
    return latestLoadRequestId;
  }

  function reportDiagnostic(diagnostic: XlsxDiagnostic) {
    try {
      onDiagnostic?.({
        ...diagnostic,
        ...(diagnostic.url ? { url: sanitizeOfficeUrl(diagnostic.url) } : {}),
      });
    } catch {
      // Host diagnostics must not alter workbook loading.
    }
  }
  function setExportWarning(message: string | null) {
    lastExportWarning.value = message;
    if (!message) return;
    reportDiagnostic({
      type: "export-warning",
      requestId: latestLoadRequestId,
      sourceKind: sourceUrl.value ? "url" : "file",
      message,
    });
  }

  function reportImageDecodeError(imageId: string, message = officeMessagesEn.xlsx.diagnostics.imageDecodeFailed) {
    reportDiagnostic({
      type: "image-decode-error",
      requestId: latestLoadRequestId,
      sourceKind: sourceUrl.value ? "url" : "file",
      imageId,
      error: {
        code: "IMAGE_DECODE_FAILED",
        message,
        sourceKind: sourceUrl.value ? "url" : "file",
        phase: "image-decode",
      },
    });
  }

  /**
   * Select the locale used by number and date formats that name none of their
   * own (`[$-…]` wins over this value) and repaint the workbook.
   */
  function setDocumentLocale(nextLocale?: string) {
    const normalized = normalizeDocumentLocale(nextLocale);
    if (normalized === documentLocale.value) return;
    documentLocale.value = normalized;
    revision.value = revision.value + 1;
  }

  // ═══════════════════════════════════════════════════════════════════
  // Computed
  // ═══════════════════════════════════════════════════════════════════
  const displayFileName = computed(() => resolveDisplayFileName(sourceUrl.value, sourceFileName.value));
  const shouldDeferLoading = deferLoadingAboveBytes > 0;
  // Read through the options object so hosts may provide a reactive getter.
  // Plain boolean options retain the existing one-time configuration behavior.
  const requestedReadOnly = computed(() => Boolean(options.readOnly ?? initialRequestedReadOnly));
  const readOnly = computed(() => requestedReadOnly.value || forcedReadOnly.value);
  const canResizeReadOnly = computed(() => requestedReadOnly.value && allowResizeInReadOnly && !forcedReadOnly.value);
  const workerSupported = useWorker && typeof Worker !== "undefined";
  const canUseWorkerForRequestedReadOnly = initialRequestedReadOnly;

  const activeTab = computed(() => tabs.value[activeTabIndex.value] ?? null);
  const activeSheet = computed(() => {
    const tab = activeTab.value;
    return tab?.kind === "sheet" ? sheets.value[tab.sheetIndex ?? -1] ?? null : null;
  });
  const printDomain = createPrintDomain({ activeSheet, revision });
  const isActiveSheetProtected = computed(() => activeSheet.value?.protection?.enabled === true);
  const isEditingLocked = computed(() => isSheetEditingLocked(
    readOnly.value,
    isActiveSheetProtected.value,
    allowProtectedSheetEditing
  ));
  watch(() => activeSheet.value?.workbookSheetIndex, () => { dataValidationFeedback.value = null; });
  const activeZoomTabKey = computed(() => activeTab.value?.id ?? DEFAULT_ZOOM_TAB_KEY);
  const defaultZoomScale = computed(() => resolveDefaultZoomScale(activeTab.value, activeSheet.value));
  const zoomScale = computed(() => clampZoomScale(zoomScaleOverridesByTabId.value[activeZoomTabKey.value] ?? defaultZoomScale.value));
  const canZoomIn = computed(() => zoomScale.value < MAX_ZOOM_SCALE);
  const canZoomOut = computed(() => zoomScale.value > MIN_ZOOM_SCALE);
  const isLoadDeferred = computed(() => deferredLoadFileSize.value !== null);
  const canLoadDeferred = computed(() => !isLoading.value && isLoadDeferred.value);
  const canUndo = computed(() => {
    historyRevision.value;
    return !isEditingLocked.value && !isApplyingHistoryRef.value && undoStackRef.value.length > 0;
  });
  const canRedo = computed(() => {
    historyRevision.value;
    return !isEditingLocked.value && !isApplyingHistoryRef.value && redoStackRef.value.length > 0;
  });
  const visibleSheetIndexByWorkbookSheetIndex = computed(() => new Map(sheets.value.map((sheet, index) => [sheet.workbookSheetIndex, index])));
  const deferredMetadataCell = computed(() => activeCell.value);
  const deferredMetadataSheet = computed(() => activeSheet.value);

  // ═══════════════════════════════════════════════════════════════════
  // Helpers (need defined before they can go on ctx)
  // ═══════════════════════════════════════════════════════════════════
  function shouldForceReadOnlyForBuffer(bufferByteLength: number) {
    return !requestedReadOnly.value && readOnlyAboveBytes > 0 && bufferByteLength > readOnlyAboveBytes;
  }
  function shouldUseWorkerForReadOnlyLoad(willForceReadOnly: boolean) {
    return workerSupported && (willForceReadOnly || canUseWorkerForRequestedReadOnly);
  }
  function disposeWorkerClient() { workerClientRef.value?.dispose(); workerClientRef.value = null; }
  function getWorkerClient() {
    if (!workerClientRef.value) {
      workerClientRef.value = xlsxRuntime.createWorkerClient();
    }
    return workerClientRef.value;
  }
  function releaseActiveWorksheetHandle(targetWorkbook?: Workbook | null) {
    const handle = activeWorksheetHandle;
    if (!handle || (targetWorkbook && handle.workbook !== targetWorkbook)) return;
    activeWorksheetHandle = null;
    try {
      handle.worksheet.free();
    } catch {
      // The tracked workbook still performs ordered best-effort cleanup.
    }
  }
  function disposeWorkbook(target: Workbook | null | undefined) {
    if (!target || disposedWorkbooks.has(target)) return;
    releaseActiveWorksheetHandle(target);
    disposedWorkbooks.add(target);
    try {
      target.free();
    } catch {
      // WASM resources are best-effort on teardown; the instance is never reused.
    }
  }
  function replaceWorkbook(nextWorkbook: Workbook | null) {
    const previousWorkbook = workbook.value;
    if (previousWorkbook === nextWorkbook) return;
    workbook.value = nextWorkbook;
    // A loaded or restored workbook already carries its own names; the Name
    // Manager overlay only applies to edits made after the load.
    definedNameOverridesRef.value = {};
    removedDefinedNamesRef.value = [];
    editRequestRef.value = null;
    disposeWorkbook(previousWorkbook);
  }
  function discardWorkbookLoadResult(
    nextImageAssets: WorkbookImageAssets | null,
    nextWorkbook: Workbook | null,
  ) {
    revokeWorkbookImageAssets(nextImageAssets);
    disposeWorkbook(nextWorkbook);
  }
  function clearDeferredLoad(expected?: DeferredWorkbookLoad) {
    const current = deferredLoadRef.value;
    if (!current || (expected && current !== expected)) return;
    deferredLoadRef.value = null;
    deferredBufferRef.value = null;
    deferredLoadRequestIdRef.value = null;
    deferredLoadFileSize.value = null;
  }
  function clearImageAssets() {
    revokeWorkbookImageAssets(imageAssetsRef.value);
    imageAssetsRef.value = null;
    sheetOriginsRef.value = [];
    formControlsByWorkbookSheetIndex.value = [];
    imagesByWorkbookSheetIndex.value = [];
    shapesByWorkbookSheetIndex.value = [];
  }
  function clearChartAssets() {
    manualHighlightedRanges.value = [];
    chartLoadRequestTokenRef.value += 1;
    chartDisplayFallbackCleanupRef.value?.();
    chartDisplayFallbackCleanupRef.value = null;
    chartAssetsRef.value = null;
    chartsByWorkbookSheetIndex.value = [];
    chartsheets.value = [];
    tabs.value = [];
    isChartsLoading.value = false;
  }
  function setImageAssets(assets: WorkbookImageAssets | null) {
    revokeWorkbookImageAssets(imageAssetsRef.value);
    imageAssetsRef.value = assets;
    sheetOriginsRef.value = assets?.sheetOrigins.slice() ?? [];
    formControlsByWorkbookSheetIndex.value = assets?.formControlsByWorkbookSheetIndex ?? [];
    imagesByWorkbookSheetIndex.value = assets?.imagesByWorkbookSheetIndex ?? [];
    shapesByWorkbookSheetIndex.value = assets?.shapesByWorkbookSheetIndex ?? [];
  }
  function setWorkerImageAssets(snapshot: {
    formControlsByWorkbookSheetIndex?: XlsxFormControl[][];
    imagesByWorkbookSheetIndex?: XlsxImage[][];
    objectUrls?: string[];
    shapesByWorkbookSheetIndex?: XlsxShape[][];
    sheets: XlsxSheetData[];
  }) {
    const formControls = snapshot.formControlsByWorkbookSheetIndex ?? [];
    const images = snapshot.imagesByWorkbookSheetIndex ?? [];
    const shapes = snapshot.shapesByWorkbookSheetIndex ?? [];
    const workbookSheetCount = Math.max(
      formControls.length,
      images.length,
      shapes.length,
      ...snapshot.sheets.map((sheet) => sheet.workbookSheetIndex + 1),
      0,
    );
    setImageAssets({
      archive: {},
      chartsheetOrigins: [],
      formControlOriginsById: new Map(),
      formControlsByWorkbookSheetIndex: formControls,
      imageOriginsById: new Map(),
      imagesByWorkbookSheetIndex: images,
      namedCellStyleByName: {},
      objectUrls: snapshot.objectUrls ?? [],
      shapeOriginsById: new Map(),
      shapesByWorkbookSheetIndex: shapes,
      sheetPathsByWorkbookSheetIndex: [],
      sheetOrigins: Array.from({ length: workbookSheetCount }, () => null),
      sheetStatesByWorkbookSheetIndex: Array.from({ length: workbookSheetCount }, () => null),
      styleById: {},
      tableMetadataByWorkbookSheetIndex: Array.from({ length: workbookSheetCount }, () => []),
      tableStyleByName: {},
      themePalette: { colorsByIndex: {} },
    });
  }
  function revokeWorkerSnapshotObjectUrls(snapshot: { objectUrls?: string[] }) {
    for (const objectUrl of snapshot.objectUrls ?? []) {
      if (objectUrl.startsWith("blob:")) URL.revokeObjectURL(objectUrl);
    }
    snapshot.objectUrls?.splice(0, snapshot.objectUrls.length);
  }
  function setChartAssets(assets: WorkbookChartAssets | null) {
    // Any authoritative chart reload invalidates an in-flight Worker hydration.
    // Otherwise a Worker result parsed from the original bytes can overwrite
    // charts that were already refreshed after an edit.
    chartLoadRequestTokenRef.value += 1;
    chartAssetsRef.value = assets;
    chartsByWorkbookSheetIndex.value = assets?.chartsByWorkbookSheetIndex ?? [];
    chartsheets.value = assets?.chartsheets ?? [];
    tabs.value = assets?.tabs ?? [];
    isChartsLoading.value = false;
  }
  function hasIncompleteWorkerChartSnapshot(snapshot: { chartsByWorkbookSheetIndex: XlsxChart[][] }) {
    for (const sheetCharts of snapshot.chartsByWorkbookSheetIndex) {
      for (const chart of sheetCharts) {
        if (chart.chartType !== "Bubble") continue;
        for (const series of chart.series) {
          const pointCount = Math.max(series.values.length, series.categories.length);
          if (pointCount <= 1) continue;
          const numericBubbleSizes = (series.bubbleSizes ?? []).filter((v): v is number => typeof v === "number" && Number.isFinite(v));
          if (numericBubbleSizes.length < pointCount) return true;
        }
      }
    }
    return false;
  }
  function ensureChartAssetsHydrated(targetWorkbook: Workbook | null, targetSheets: XlsxSheetData[]) {
    const currentAssets = chartAssetsRef.value;
    if (currentAssets && (currentAssets.chartOriginsById.size > 0 || !targetWorkbook || !imageAssetsRef.value)) return currentAssets;
    if (!targetWorkbook || !imageAssetsRef.value) return chartAssetsRef.value;
    const assets = loadWorkbookChartAssets(targetWorkbook, imageAssetsRef.value, buildVisibleSheetIndexMap(targetSheets), showHiddenSheetsMode.value);
    chartAssetsRef.value = assets;
    return assets;
  }
  function startChartDisplayHydration(buffer: ArrayBuffer, targetWorkbook: Workbook, targetSheets: XlsxSheetData[]) {
    const effectiveSkipXmlParsing = shouldSkipXmlParsingForWorkbook(new Uint8Array(buffer), skipXmlParsing);
    const visibleMap = buildVisibleSheetIndexMap(targetSheets);
    const quickAssets = loadWorkbookChartAssets(targetWorkbook, imageAssetsRef.value, visibleMap, showHiddenSheetsMode.value);
    setChartAssets(quickAssets);
    if (effectiveSkipXmlParsing) return;
    isChartsLoading.value = true;
    const requestToken = chartLoadRequestTokenRef.value + 1;
    chartLoadRequestTokenRef.value = requestToken;
    chartDisplayFallbackCleanupRef.value?.();
    chartDisplayFallbackCleanupRef.value = null;
    let workerSettled = false;
    const applyWorkerResult = (result: { chartsByWorkbookSheetIndex: XlsxChart[][]; chartsheets: XlsxChartsheet[]; tabs: XlsxWorkbookTab[] }) => {
      if (workerSettled || requestToken !== chartLoadRequestTokenRef.value) return;
      workerSettled = true;
      chartsByWorkbookSheetIndex.value = result.chartsByWorkbookSheetIndex;
      chartsheets.value = result.chartsheets;
      tabs.value = result.tabs;
      isChartsLoading.value = false;
    };
    const finishWorkerFailure = (error: unknown) => {
      if (workerSettled || requestToken !== chartLoadRequestTokenRef.value) return;
      workerSettled = true;
      isChartsLoading.value = false;
      disposeWorkerClient();
      reportDiagnostic({
        type: "worker-error",
        requestId: latestLoadRequestId,
        sourceKind: sourceUrl.value ? "url" : "file",
        url: sourceUrl.value,
        error: toXlsxLoadError(error, sourceUrl.value ? "url" : "file", sourceUrl.value),
      });
    };
    const runMainThreadFallback = () => {
      chartDisplayFallbackCleanupRef.value = scheduleLowPriorityTask(() => {
        if (requestToken !== chartLoadRequestTokenRef.value) return;
        try {
          const hydratedAssets = loadWorkbookChartAssets(targetWorkbook, imageAssetsRef.value, visibleMap, showHiddenSheetsMode.value);
          if (requestToken !== chartLoadRequestTokenRef.value) return;
          setChartAssets(hydratedAssets);
        } catch { if (requestToken !== chartLoadRequestTokenRef.value) return; setChartAssets(quickAssets); }
        finally { if (requestToken === chartLoadRequestTokenRef.value) isChartsLoading.value = false; }
      });
    };
    if (!workerSupported) { runMainThreadFallback(); return; }
    void getWorkerClient().parseCharts(buffer, effectiveSkipXmlParsing, showHiddenSheetsMode.value)
      .then((result) => {
        const quickChartCount = quickAssets.chartsByWorkbookSheetIndex.reduce((total, charts) => total + charts.length, 0);
        const workerChartCount = result.chartsByWorkbookSheetIndex.reduce((total, charts) => total + charts.length, 0);
        if (workerChartCount < quickChartCount || hasIncompleteWorkerChartSnapshot(result)) {
          finishWorkerFailure(new XlsxWorkerError(
            "WORKER_FAILED",
            officeMessagesEn.xlsx.diagnostics.chartDataIncomplete,
            { phase: "chart" },
          ));
          return;
        }
        applyWorkerResult(result);
      })
      .catch((error: unknown) => {
        if (isAbortError(error)) return;
        finishWorkerFailure(error);
      });
  }
  function createParseTimeoutError(maxParseMs: number, actual: number) {
    return new XlsxWorkerError(
      "TIMEOUT",
      formatOfficeMessage(officeMessagesEn.xlsx.diagnostics.parseTimeout, { ms: maxParseMs }),
      {
        phase: "parse",
        limit: "maxParseMs",
        actual,
        allowed: maxParseMs,
      },
    );
  }
  async function loadWorkbookOnMainThread(buffer: ArrayBuffer) {
    const parsePromise = (async () => {
      const nextParsedWorkbook = await parseWorkbookBuffer(buffer);
      try {
        const bytes = new Uint8Array(buffer);
        const nextImageAssets = loadWorkbookImageAssets(bytes, nextParsedWorkbook.workbook, shouldSkipXmlParsingForWorkbook(bytes, skipXmlParsing));
        return { imageAssets: nextImageAssets, parsedWorkbook: nextParsedWorkbook };
      } catch (error) {
        disposeWorkbook(nextParsedWorkbook.workbook);
        throw error;
      }
    })();

    const maxParseMs = xlsxRuntime.limits?.maxParseMs;
    if (maxParseMs === undefined || maxParseMs <= 0) return parsePromise;

    const startedAt = Date.now();
    let timedOut = false;
    let timeout: ReturnType<typeof setTimeout> | undefined;
    const timeoutPromise = new Promise<never>((_resolve, reject) => {
      timeout = setTimeout(() => {
        timedOut = true;
        reject(createParseTimeoutError(maxParseMs, Math.max(maxParseMs + 1, Date.now() - startedAt)));
      }, maxParseMs);
    });
    try {
      const result = await Promise.race([parsePromise, timeoutPromise]);
      const elapsed = Date.now() - startedAt;
      // The synchronous WASM parse cannot be interrupted, so also enforce the
      // budget once it returns instead of only racing module initialization.
      if (elapsed > maxParseMs) {
        discardWorkbookLoadResult(result.imageAssets, result.parsedWorkbook.workbook);
        throw createParseTimeoutError(maxParseMs, elapsed);
      }
      return result;
    } finally {
      if (timeout !== undefined) clearTimeout(timeout);
      if (timedOut) {
        void parsePromise.then((result) => {
          discardWorkbookLoadResult(result.imageAssets, result.parsedWorkbook.workbook);
        }).catch(() => {
          // Late failures after the timeout need no further cleanup.
        });
      }
    }
  }
  function refreshWorkbookState(targetWorkbook: Workbook) {
    const nextSheets = buildSheetList(
      targetWorkbook, imageAssetsRef.value?.sheetStatesByWorkbookSheetIndex,
      imageAssetsRef.value?.themePalette, imageAssetsRef.value?.styleById,
      imageAssetsRef.value?.namedCellStyleByName, imageAssetsRef.value?.tableStyleByName, showHiddenSheetsMode.value
    );
    sheets.value = nextSheets;
    setChartAssets(loadWorkbookChartAssets(targetWorkbook, imageAssetsRef.value, buildVisibleSheetIndexMap(nextSheets), showHiddenSheetsMode.value));
    revision.value = revision.value + 1;
  }
  async function refreshChartData() {
    if (!isWorkerBacked.value) {
      if (!workbook.value) return false;
      refreshWorkbookState(workbook.value);
      return true;
    }
    try {
      const result = await getWorkerClient().refreshCharts(showHiddenSheetsMode.value);
      chartsByWorkbookSheetIndex.value = result.chartsByWorkbookSheetIndex;
      chartsheets.value = result.chartsheets;
      tabs.value = result.tabs;
      revision.value = revision.value + 1;
      return true;
    } catch (error) {
      reportDiagnostic({
        type: "worker-error",
        requestId: latestLoadRequestId,
        sourceKind: sourceUrl.value ? "url" : "file",
        url: sourceUrl.value,
        error: toXlsxLoadError(error, sourceUrl.value ? "url" : "file", sourceUrl.value),
      });
      return false;
    }
  }
  // Set by switchToSheet(..., { preserveSelection: true }) and consumed by the
  // tab watcher, which otherwise resets sheet-scoped state on every tab change.
  // The marker expires with the flush that runs the watcher, so a switch that
  // never changes the tab cannot leak into a later user tab click.
  const preservedTabSwitchIndexRef = shallowRef(-1);
  function consumePreservedTabSwitch(nextTabIndex: number) {
    const preservedTabIndex = preservedTabSwitchIndexRef.value;
    if (preservedTabIndex < 0) return false;
    preservedTabSwitchIndexRef.value = -1;
    return preservedTabIndex === nextTabIndex;
  }
  function resolveSheetTabIndex(visibleSheetIndex: number) {
    const targetSheet = sheets.value[visibleSheetIndex];
    if (!targetSheet) return -1;
    const tabIndexBySheetIndex = tabs.value.findIndex(
      (tab) => tab.kind === "sheet" && tab.sheetIndex === visibleSheetIndex,
    );
    if (tabIndexBySheetIndex >= 0) return tabIndexBySheetIndex;
    return tabs.value.findIndex(
      (tab) => tab.kind === "sheet" && tab.workbookSheetIndex === targetSheet.workbookSheetIndex,
    );
  }
  function switchToSheet(visibleSheetIndex: number, options?: { preserveSelection?: boolean }) {
    if (visibleSheetIndex < 0 || visibleSheetIndex >= sheets.value.length) return;
    activeSheetIndex.value = visibleSheetIndex;
    const nextTabIndex = resolveSheetTabIndex(visibleSheetIndex);
    if (nextTabIndex < 0 || nextTabIndex === activeTabIndex.value) return;
    if (options?.preserveSelection) {
      preservedTabSwitchIndexRef.value = nextTabIndex;
      void nextTick(() => {
        if (preservedTabSwitchIndexRef.value === nextTabIndex) preservedTabSwitchIndexRef.value = -1;
      });
    }
    activeTabIndex.value = nextTabIndex;
  }
  function activateTab(tabIndex: number, options?: { preserveSelection?: boolean }) {
    if (tabIndex < 0 || tabIndex >= tabs.value.length) return;
    const tab = tabs.value[tabIndex];
    if (tab?.kind === "sheet" && typeof tab.sheetIndex === "number") {
      switchToSheet(tab.sheetIndex, options);
      return;
    }
    if (tabIndex === activeTabIndex.value) return;
    if (options?.preserveSelection) {
      preservedTabSwitchIndexRef.value = tabIndex;
      void nextTick(() => {
        if (preservedTabSwitchIndexRef.value === tabIndex) preservedTabSwitchIndexRef.value = -1;
      });
    }
    activeTabIndex.value = tabIndex;
  }
  function restoreActiveSheetAndTab(visibleSheetIndex: number, tabIndex?: number) {
    if (visibleSheetIndex < 0 || visibleSheetIndex >= sheets.value.length) return;
    const resolvedTabIndex = tabIndex !== undefined && tabs.value[tabIndex]
      ? tabIndex
      : resolveSheetTabIndex(visibleSheetIndex);
    if (resolvedTabIndex < 0) {
      switchToSheet(visibleSheetIndex);
      return;
    }
    if (resolvedTabIndex === activeTabIndex.value) {
      activeSheetIndex.value = visibleSheetIndex;
      return;
    }
    preservedTabSwitchIndexRef.value = resolvedTabIndex;
    void nextTick(() => {
      if (preservedTabSwitchIndexRef.value === resolvedTabIndex) preservedTabSwitchIndexRef.value = -1;
    });
    activeSheetIndex.value = visibleSheetIndex;
    activeTabIndex.value = resolvedTabIndex;
  }
  function getInternalActiveWorksheet() {
    const activeWorkbook = workbook.value;
    const workbookSheetIndex = activeSheet.value?.workbookSheetIndex;
    if (!activeWorkbook || workbookSheetIndex === undefined) {
      releaseActiveWorksheetHandle();
      return null;
    }
    if (
      activeWorksheetHandle?.workbook === activeWorkbook &&
      activeWorksheetHandle.workbookSheetIndex === workbookSheetIndex
    ) {
      return activeWorksheetHandle.worksheet;
    }
    releaseActiveWorksheetHandle();
    const worksheet = activeWorkbook.getSheet(workbookSheetIndex);
    activeWorksheetHandle = { workbook: activeWorkbook, workbookSheetIndex, worksheet };
    return worksheet;
  }
  function readValidationRangeValues(reference: string): string[] | null {
    const activeWorkbook = workbook.value;
    if (!activeWorkbook) return null;

    const bangIndex = reference.lastIndexOf("!");
    const rawSheetName = bangIndex >= 0 ? reference.slice(0, bangIndex) : null;
    const rangeReference = (bangIndex >= 0 ? reference.slice(bangIndex + 1) : reference).replace(/\$/g, "");
    const range = parseA1RangeReference(rangeReference);
    if (!range) return null;

    let worksheet: ReturnType<Workbook["getSheet"]> | null = null;
    let ownsWorksheet = false;
    if (rawSheetName) {
      const sheetName = rawSheetName.replace(/^'|'$/g, "").replace(/''/g, "'");
      try {
        worksheet = activeWorkbook.getSheetByName(sheetName) ?? null;
      } catch {
        return null;
      }
      ownsWorksheet = true;
    } else {
      worksheet = getInternalActiveWorksheet();
    }
    if (!worksheet) return null;

    try {
      const values: string[] = [];
      for (let row = range.start.row; row <= range.end.row; row += 1) {
        for (let col = range.start.col; col <= range.end.col; col += 1) {
          const value = worksheet.getFormattedValueAt(row, col);
          if (value) values.push(value);
        }
      }
      return values;
    } catch {
      return null;
    } finally {
      if (ownsWorksheet) {
        try { worksheet.free(); } catch { /* best-effort cleanup */ }
      }
    }
  }

  function getCellDataValidation(cell?: XlsxCellAddress | null): XlsxDataValidation | null {
    return findDataValidationForCell(activeSheet.value?.dataValidations, cell ?? activeCell.value);
  }

  function getDataValidationListOptions(validation: XlsxDataValidation): string[] {
    return resolveDataValidationListOptions(validation, {
      getNamedRange: (name) => workbook.value?.getNamedRange(name) ?? null,
      readRangeValues: readValidationRangeValues
    });
  }

  function checkCellValue(cell: XlsxCellAddress, value: string) {
    return checkCellValueAgainstDataValidation(activeSheet.value, cell, value, {
      getNamedRange: (name) => workbook.value?.getNamedRange(name) ?? null,
      readRangeValues: readValidationRangeValues
    });
  }

  function setValidationFeedback(feedback: XlsxDataValidationFeedback | null) {
    dataValidationFeedback.value = feedback;
  }

  function dismissValidationFeedback() {
    dataValidationFeedback.value = null;
  }

  function hasFormulaCells(targetWorkbook: Workbook): boolean {
    for (let index = 0; index < targetWorkbook.sheetCount; index += 1) {
      let worksheet;
      try {
        worksheet = targetWorkbook.getSheet(index);
      } catch {
        continue;
      }
      try {
        if (worksheet.formulaCount > 0) return true;
      } finally {
        worksheet.free();
      }
    }
    return false;
  }
  function calculationMessage(reason: SafeCalculateSkipReason | "recovery-snapshot-unavailable"): string {
    if (reason === "unresolved-sheet-refs") {
      return officeMessagesEn.xlsx.calculation.sheetMissing;
    }
    if (reason === "recovery-snapshot-unavailable") {
      return officeMessagesEn.xlsx.calculation.snapshotUnavailable;
    }
    return officeMessagesEn.xlsx.calculation.failed;
  }
  function noteCalculationResult(result: {
    calculated: boolean;
    skipReason: SafeCalculateSkipReason | "recovery-snapshot-unavailable" | null;
  }) {
    if (result.calculated) {
      calculationStatus.value = null;
      return;
    }
    if (!result.skipReason) return;
    calculationStatus.value = {
      reason: result.skipReason,
      message: calculationMessage(result.skipReason)
    };
    shouldAutoCalculate.value = false;
    autoCalculateDisabledByFailure = true;
  }
  function resumeAutoCalculate() {
    if (!autoCalculateDisabledByFailure) return;
    autoCalculateDisabledByFailure = false;
    shouldAutoCalculate.value = true;
  }
  function recalculateWorkbookSafely(targetWorkbook: Workbook): XlsxCalculationOutcome {
    const WorkbookConstructor = targetWorkbook.constructor as typeof Workbook;
    let snapshot: Uint8Array | null = null;
    if (hasFormulaCells(targetWorkbook)) {
      try {
        snapshot = createSavedWorkbookBytes(targetWorkbook);
      } catch (error) {
        console.warn("[xlsx] failed to snapshot workbook before recalculation", error);
        noteCalculationResult({ calculated: false, skipReason: "recovery-snapshot-unavailable" });
        return { calculated: false, safeToRefresh: true };
      }
    }

    const result = safeCalculate(targetWorkbook, snapshot ? {
      // The snapshot contains the mutation that triggered this recalculation,
      // so rebuilding from it keeps the edit while replacing the trapped WASM
      // instance with a readable one.
      reparse: () => trackXlsxWorkbookLifetime(WorkbookConstructor.fromBytes(snapshot as Uint8Array))
    } : {});
    if (result.workbook !== targetWorkbook) {
      replaceWorkbook(result.workbook);
    }
    noteCalculationResult({ calculated: result.calculated, skipReason: result.skipReason });
    if (!result.calculated && result.skipReason === "calculate-trapped" && result.workbook === targetWorkbook) {
      // The reparse itself failed; the trapped instance must never be read.
      replaceWorkbook(null);
      return { calculated: false, safeToRefresh: false };
    }
    return { calculated: result.calculated, safeToRefresh: true };
  }
  function maybeRecalculateWorkbook(targetWorkbook: Workbook) {
    if (!shouldAutoCalculate.value) return true;
    return recalculateWorkbookSafely(targetWorkbook).safeToRefresh;
  }
  function createSavedWorkbookBytes(targetWorkbook: Workbook, reportSanitizationWarning = false) {
    const sanitized = sanitizeSavedWorkbookBytes(targetWorkbook.saveXlsxBytes());
    if (sanitized.error) {
      console.warn("[xlsx] failed to sanitize saved workbook XML", sanitized.error);
      if (reportSanitizationWarning) {
        setExportWarning(officeMessagesEn.xlsx.diagnostics.exportXmlEscapeFailed);
      }
    }
    // Authored objects (freeze pane, comments, hyperlinks, conditional formats,
    // data validations, tables) live in the source archive; the engine's saved
    // bytes carry the authoritative cells, so merge the authoring fragments in
    // before the drawing parts are rebuilt.
    const authored = mergeWorkbookSheetAuthoringAssets(
      sanitized.bytes,
      imageAssetsRef.value?.archive ?? null
    );
    const merged = mergeWorkbookImageAssets(authored, imageAssetsRef.value, sheetOriginsRef.value);
    // The engine cannot delete a defined name, so Name Manager edits (and the
    // deletions in particular) are written into the saved workbook part.
    const hasNameEdits = Object.keys(definedNameOverridesRef.value).length > 0
      || removedDefinedNamesRef.value.length > 0;
    const named = hasNameEdits
      ? applyWorkbookDefinedNames(merged, resolveEffectiveNamedRanges(targetWorkbook))
      : merged;
    // AutoFilter criteria are view state until export; writing them here is
    // what keeps an applied or cleared filter on the next reload.
    return autoFilterDomain.applyToSavedBytes(named);
  }
  function resolveEffectiveNamedRanges(targetWorkbook: Workbook | null): XlsxNamedRange[] {
    if (!targetWorkbook) return [];
    const base = normalizeWorkbookDefinedNames(targetWorkbook.namedRanges);
    const removed = new Set(removedDefinedNamesRef.value.map((name) => name.toLowerCase()));
    const overrides = definedNameOverridesRef.value;
    const byName = new Map<string, XlsxNamedRange>();
    for (const entry of base) {
      const key = entry.name.toLowerCase();
      if (removed.has(key)) continue;
      byName.set(key, overrides[key] ?? entry);
    }
    for (const [key, entry] of Object.entries(overrides)) {
      if (!removed.has(key)) byName.set(key, entry);
    }
    return [...byName.values()].sort((left, right) => left.name.localeCompare(right.name));
  }
  function captureCellMutationState(cell: XlsxCellAddress) {
    const worksheet = getInternalActiveWorksheet();
    if (!worksheet) return null;
    const cellValue = worksheet.getCellAt(cell.row, cell.col);
    try {
      return {
        formula: worksheet.getFormulaAt(cell.row, cell.col) ?? null,
        style: worksheet.getCellStyleAt(cell.row, cell.col),
        value: cellValue.toJs()
      };
    } finally {
      cellValue.free();
    }
  }
  /**
   * Records the pre-mutation workbook as one undo step.
   *
   * `precomputedBytes` lets a mutation that already serialized the workbook
   * reuse those bytes instead of saving a second identical snapshot.
   */
  function recordHistoryBeforeMutation(precomputedBytes?: Uint8Array) {
    if (isApplyingHistoryRef.value || !workbook.value) return;
    pushHistoryEntry(undoStackRef.value, {
      kind: "snapshot", activeCell: activeCell.value, activeSheetIndex: activeSheetIndex.value,
      activeTabIndex: activeTabIndex.value,
      bytes: precomputedBytes ?? createSavedWorkbookBytes(workbook.value), selection: selection.value
    }, historyBudget);
    redoStackRef.value = [];
    historyRevision.value = historyRevision.value + 1;
  }
  function recordCellEditHistory(cell: XlsxCellAddress, before: CellMutationState, after: CellMutationState) {
    if (!activeSheet.value || isApplyingHistoryRef.value) return;
    pushHistoryEntry(undoStackRef.value, {
      kind: "cell-edit", activeCellAfter: cell, activeCellBefore: activeCell.value,
      after, before, cell,
      selectionAfter: { start: cell, end: cell }, selectionBefore: selection.value,
      sheetIndex: activeSheet.value.workbookSheetIndex
    }, historyBudget);
    redoStackRef.value = [];
    historyRevision.value = historyRevision.value + 1;
  }
  function recordRangeEditHistory(
    mutations: RangeCellMutation[],
    selectionAfter: XlsxCellRange | null,
    activeCellAfter: XlsxCellAddress | null,
    before?: SelectionSnapshot
  ) {
    if (!activeSheet.value || isApplyingHistoryRef.value || mutations.length === 0) return;
    pushHistoryEntry(undoStackRef.value, {
      kind: "range-edit", activeCellAfter, activeCellBefore: before ? before.activeCell : activeCell.value,
      mutations, selectionAfter, selectionBefore: before ? before.selection : selection.value,
      sheetIndex: activeSheet.value.workbookSheetIndex
    }, historyBudget);
    redoStackRef.value = [];
    historyRevision.value = historyRevision.value + 1;
  }

  function isCurrentWorkbookLoad(load: DeferredWorkbookLoad) {
    return load.task.isCurrent() && isCurrentLoadRequest(load.requestId);
  }

  async function executeWorkbookLoad(load: DeferredWorkbookLoad) {
    const { requestId, resolvedUrl, sourceBuffer, sourceKind, task } = load;
    if (!isCurrentWorkbookLoad(load)) return;
    if (maxFileSizeBytes > 0 && sourceBuffer.byteLength > maxFileSizeBytes) {
      throw new XlsxFileSizeLimitExceededError(sourceBuffer.byteLength, maxFileSizeBytes);
    }
    if (load.inputFormat === "csv" && !load.csvConverted) {
      load.buffer = await convertCsvBufferToXlsx(sourceBuffer);
      load.csvConverted = true;
      detectedSourceFormat.value = "csv";
      isConvertedFromLegacy.value = true;
      if (!isCurrentWorkbookLoad(load)) return;
    }
    const sourceHead = new Uint8Array(sourceBuffer, 0, Math.min(sourceBuffer.byteLength, 4));
    const isStandardZipWorkbook = load.inputFormat === "workbook"
      && sourceHead.byteLength >= 4
      && sourceHead[0] === 0x50 && sourceHead[1] === 0x4b
      && sourceHead[2] === 0x03 && sourceHead[3] === 0x04;
    if (isStandardZipWorkbook && !load.legacyNormalized) {
      load.legacyNormalized = true;
      detectedSourceFormat.value = "xlsx";
      isConvertedFromLegacy.value = false;
    } else if ((load.inputFormat === "tsv" || load.inputFormat === "legacy" || load.inputFormat === "workbook") && !load.legacyNormalized) {
      const normalized = await convertNormalizedSpreadsheetBuffer(sourceBuffer, load.fileName ?? sourceFileName.value);
      load.legacyNormalized = true;
      load.isOle2Biff8 = normalized.isOle2Biff8;
      if (normalized.sourceFormat) detectedSourceFormat.value = normalized.sourceFormat;
      isConvertedFromLegacy.value = normalized.isConvertedFromLegacy;
      if (normalized.convertedToXlsx || normalized.isOle2Biff8) {
        load.buffer = normalized.buffer;
        load.archiveValidated = normalized.convertedToXlsx;
      }
      if (!isCurrentWorkbookLoad(load)) return;
    }
    if (load.inputFormat === "xlsb" && !load.xlsbConverted) {
      validateXlsxArchive(sourceBuffer, xlsxRuntime.limits, task.signal);
      load.buffer = await convertXlsbBufferToXlsx(sourceBuffer);
      load.xlsbConverted = true;
      load.archiveValidated = false;
      detectedSourceFormat.value = "xlsb";
      isConvertedFromLegacy.value = true;
      if (!isCurrentWorkbookLoad(load)) return;
    }
    const buffer = load.buffer;
    if (!load.archiveValidated && !load.isOle2Biff8) {
      validateXlsxArchive(buffer, xlsxRuntime.limits, task.signal);
      load.archiveValidated = true;
    }
    if (!load.isOle2Biff8) {
      const preflight = preflightWorkbookBuffer(buffer);
      if (preflight?.tooLarge) throw createWorkbookTooLargeError(preflight);
    }

    const willForceReadOnly = shouldForceReadOnlyForBuffer(sourceBuffer.byteLength);
    forcedReadOnly.value = willForceReadOnly;
    const shouldUseWorkerForLoad = shouldUseWorkerForReadOnlyLoad(willForceReadOnly);
    const effectiveSkipXmlParsing = shouldSkipXmlParsingForWorkbook(new Uint8Array(buffer), skipXmlParsing);

    if (shouldUseWorkerForLoad) {
      const client = getWorkerClient();
      const terminateOwnedWorker = () => {
        if (workerClientRef.value === client) disposeWorkerClient();
      };
      task.signal.addEventListener("abort", terminateOwnedWorker, { once: true });
      try {
        const snapshot = await client.loadWorkbook(
          buffer,
          effectiveSkipXmlParsing,
          showHiddenSheetsMode.value,
          task.signal,
        );
        if (!isCurrentWorkbookLoad(load)) {
          revokeWorkerSnapshotObjectUrls(snapshot);
          return;
        }
        if (!effectiveSkipXmlParsing && hasIncompleteWorkerChartSnapshot(snapshot)) {
          revokeWorkerSnapshotObjectUrls(snapshot);
          // Treat this as a Worker defect, not a workbook failure: the catch
          // below reports a diagnostic and retries on the main thread.
          throw new XlsxWorkerError(
            "WORKER_FAILED",
            officeMessagesEn.xlsx.diagnostics.chartDataIncomplete,
            { phase: "chart" },
          );
        }
        replaceWorkbook(null);
        setWorkerImageAssets(snapshot);
        sheets.value = snapshot.sheets;
        chartsByWorkbookSheetIndex.value = snapshot.chartsByWorkbookSheetIndex;
        chartsheets.value = snapshot.chartsheets;
        tabs.value = snapshot.tabs;
        chartLoadRequestTokenRef.value += 1;
        chartAssetsRef.value = null;
        workerTablesByWorkbookSheetIndex.value = snapshot.tablesByWorkbookSheetIndex;
        shouldAutoCalculate.value = false;
        calculationStatus.value = null;
        autoCalculateDisabledByFailure = false;
        isWorkerBacked.value = true;
        sourceBufferRef.value = sourceBuffer;
        sortState.value = null;
        isChartsLoading.value = false;
        isLoading.value = false;
        sourceState.value = "ready";
        sourceError.value = null;
        load.state = "settled";
        reportDiagnostic({
          type: "load-success",
          requestId,
          taskId: task.context.taskId,
          sourceKind,
          url: resolvedUrl,
          bytes: sourceBuffer.byteLength,
        });
        return;
      } catch (workerError) {
        if (!isCurrentWorkbookLoad(load) || isAbortError(workerError)) throw workerError;
        disposeWorkerClient();
        reportDiagnostic({
          type: "worker-error",
          requestId,
          taskId: task.context.taskId,
          sourceKind,
          url: resolvedUrl,
          error: toXlsxLoadError(workerError, sourceKind, resolvedUrl),
        });
        if (
          workerError instanceof XlsxWorkerError
          && (workerError.code === "LIMIT_EXCEEDED" || workerError.code === "INVALID_SOURCE")
        ) {
          throw workerError;
        }
        // A Worker-side failure (protocol error, timeout, incomplete chart
        // payload) must not fail a legal workbook: retry once on the main
        // thread, which is also where non-Worker loads normally run.
      } finally {
        task.signal.removeEventListener("abort", terminateOwnedWorker);
      }
    }

    const { imageAssets: nextImageAssets, parsedWorkbook: nextParsedWorkbook } = await loadWorkbookOnMainThread(buffer);
    let committed = false;
    try {
      if (!isCurrentWorkbookLoad(load)) return;
      const nextSheets = buildSheetList(
        nextParsedWorkbook.workbook,
        nextImageAssets.sheetStatesByWorkbookSheetIndex,
        nextImageAssets.themePalette,
        nextImageAssets.styleById,
        nextImageAssets.namedCellStyleByName,
        nextImageAssets.tableStyleByName,
        showHiddenSheetsMode.value,
      );
      if (!isCurrentWorkbookLoad(load)) return;
      setImageAssets(nextImageAssets);
      replaceWorkbook(nextParsedWorkbook.workbook);
      committed = true;
      sheets.value = nextSheets;
      startChartDisplayHydration(buffer, nextParsedWorkbook.workbook, nextSheets);
      shouldAutoCalculate.value = nextParsedWorkbook.shouldAutoCalculate;
      autoCalculateDisabledByFailure = false;
      noteCalculationResult({
        calculated: nextParsedWorkbook.shouldAutoCalculate,
        skipReason: nextParsedWorkbook.calculationSkipReason
      });
      workerTablesByWorkbookSheetIndex.value = [];
      isWorkerBacked.value = false;
      sourceBufferRef.value = sourceBuffer;
      sortState.value = null;
      isLoading.value = false;
      sourceState.value = "ready";
      sourceError.value = null;
      load.state = "settled";
      reportDiagnostic({
        type: "load-success",
        requestId,
        taskId: task.context.taskId,
        sourceKind,
        url: resolvedUrl,
        bytes: sourceBuffer.byteLength,
      });
    } finally {
      if (!committed) {
        discardWorkbookLoadResult(nextImageAssets, nextParsedWorkbook.workbook);
      }
    }
  }

  function handleWorkbookLoadFailure(load: DeferredWorkbookLoad, nextError: unknown) {
    if (!isCurrentWorkbookLoad(load)) return;
    const { requestId, resolvedUrl, sourceKind, task } = load;
    load.state = "settled";
    if (isAbortError(nextError)) {
      const cancelledError = toXlsxLoadError(nextError, sourceKind, resolvedUrl);
      isLoading.value = false;
      sourceState.value = "idle";
      sourceError.value = cancelledError;
      reportDiagnostic({
        type: "load-cancelled",
        requestId,
        taskId: task.context.taskId,
        sourceKind,
        url: resolvedUrl,
        error: cancelledError,
      });
      return;
    }
    replaceWorkbook(null);
    sheets.value = [];
    clearChartAssets();
    workerTablesByWorkbookSheetIndex.value = [];
    clearImageAssets();
    shouldAutoCalculate.value = false;
    calculationStatus.value = null;
    autoCalculateDisabledByFailure = false;
    isWorkerBacked.value = false;
    sourceBufferRef.value = null;
    sortState.value = null;
    const loadError = toXlsxLoadError(nextError, sourceKind, resolvedUrl);
    error.value = nextError instanceof Error ? nextError : new Error(loadError.message);
    isLoading.value = false;
    sourceState.value = "error";
    sourceError.value = loadError;
    reportDiagnostic({
      type: "load-error",
      requestId,
      taskId: task.context.taskId,
      sourceKind,
      url: resolvedUrl,
      error: loadError,
    });
  }

  function continueDeferredWorkbookLoad() {
    const load = deferredLoadRef.value;
    if (!load || load.state !== "deferred" || !isCurrentWorkbookLoad(load)) return;
    load.state = "running";
    isLoading.value = true;
    error.value = null;
    sourceState.value = "loading";
    sourceError.value = null;
    reportDiagnostic({
      type: "load-resumed",
      requestId: load.requestId,
      taskId: load.task.context.taskId,
      sourceKind: load.sourceKind,
      url: load.resolvedUrl,
      bytes: load.sourceBuffer.byteLength,
    });
    void executeWorkbookLoad(load)
      .catch((nextError: unknown) => handleWorkbookLoadFailure(load, nextError))
      .finally(() => {
        clearDeferredLoad(load);
        load.task.finish();
      });
  }

  function cancelDeferredWorkbookLoad() {
    const load = deferredLoadRef.value;
    if (!load || load.state !== "deferred" || !isCurrentWorkbookLoad(load)) return;
    load.state = "settled";
    clearDeferredLoad(load);
    replaceWorkbook(null);
    sheets.value = [];
    clearChartAssets();
    workerTablesByWorkbookSheetIndex.value = [];
    clearImageAssets();
    error.value = null;
    isLoading.value = false;
    isWorkerBacked.value = false;
    sourceState.value = "idle";
    sourceError.value = null;
    sourceBufferRef.value = null;
    activeSheetIndex.value = 0;
    activeTabIndex.value = 0;
    activeCell.value = null;
    selection.value = null;
    selectedChartId.value = null;
    selectedChartElement.value = null;
    selectedImageId.value = null;
    selectedShapeId.value = null;
    selectionAnchorRef.value = null;
    sortState.value = null;
    reportDiagnostic({
      type: "load-cancelled",
      requestId: load.requestId,
      taskId: load.task.context.taskId,
      sourceKind: load.sourceKind,
      url: load.resolvedUrl,
      bytes: load.sourceBuffer.byteLength,
    });
    load.task.finish();
  }

  // ═══════════════════════════════════════════════════════════════════
  // Lifecycle
  // ═══════════════════════════════════════════════════════════════════
  onUnmounted(() => {
    latestLoadRequestId += 1;
    xlsxLoadCoordinator.dispose();
    xlsxTaskSequence.dispose();
    if (ownsXlsxRuntime) xlsxRuntime.dispose();
    const deferredLoad = deferredLoadRef.value;
    clearDeferredLoad(deferredLoad ?? undefined);
    deferredLoad?.task.finish();
    sourceBufferRef.value = null;
    sourceState.value = "idle";
    sourceError.value = null;
    isApplyingHistoryRef.value = false;
    chartDisplayFallbackCleanupRef.value?.();
    chartDisplayFallbackCleanupRef.value = null;
    revokeWorkbookImageAssets(imageAssetsRef.value);
    imageAssetsRef.value = null;
    replaceWorkbook(null);
    disposeWorkerClient();
  });

  // ═══════════════════════════════════════════════════════════════════
  // Loading watcher
  // ═══════════════════════════════════════════════════════════════════
  watch([sourceFile, sourceUrl, sourceRevision], (_value, _oldValue, onCleanup) => {
    const file = sourceFile.value;
    const src = sourceUrl.value;
    const fileName = sourceFileName.value;
    if (!file && !src) {
      latestLoadRequestId += 1;
      xlsxLoadCoordinator.cancel();
      const deferredLoad = deferredLoadRef.value;
      clearDeferredLoad(deferredLoad ?? undefined);
      deferredLoad?.task.finish();
      disposeWorkerClient();
      forcedReadOnly.value = false;
      replaceWorkbook(null); sheets.value = []; clearChartAssets();
      workerTablesByWorkbookSheetIndex.value = []; clearImageAssets();
      error.value = null; sourceState.value = "idle"; sourceError.value = null; isLoading.value = false; isWorkerBacked.value = false;
      lastExportWarning.value = null;
      sourceBufferRef.value = null;
      activeSheetIndex.value = 0; activeTabIndex.value = 0;
      activeCell.value = null; selection.value = null;
      selectedChartId.value = null; selectedChartElement.value = null; selectedImageId.value = null; selectedShapeId.value = null;
      selectionAnchorRef.value = null;
      undoStackRef.value = []; redoStackRef.value = []; isApplyingHistoryRef.value = false; historyRevision.value = 0;
      shouldAutoCalculate.value = false;
      calculationStatus.value = null;
      autoCalculateDisabledByFailure = false;
      workerCellSnapshotCacheRef.value.clear(); workerCellSnapshotRevision.value = 0;
      sortState.value = null; zoomScaleOverridesByTabId.value = {}; revision.value = 0;
      return;
    }
    const requestId = ++latestLoadRequestId;
    const sourceKind = src ? "url" as const : "file" as const;
    const officeSource: OfficeSource = src
      ? { kind: "url", url: src, name: fileName }
      : { kind: "bytes", bytes: file as ArrayBuffer, name: fileName };
    const loadTask = xlsxLoadCoordinator.start(officeSource, {
      limits: { maxInputBytes: sourceMaxInputBytes },
      resources: {
        workerUrl: xlsxRuntime.workerUrl,
        wasmUrl: typeof xlsxRuntime.wasmSource === "string" ? xlsxRuntime.wasmSource : undefined,
      },
      urlPolicy: urlPolicy as OfficeUrlPolicy | undefined,
    });
    isLoading.value = true; error.value = null; sourceState.value = "loading"; sourceError.value = null; clearImageAssets(); clearChartAssets();
    lastExportWarning.value = null;
    replaceWorkbook(null);
    sheets.value = [];
    workerTablesByWorkbookSheetIndex.value = []; isWorkerBacked.value = false;
    deferredLoadRef.value = null; deferredBufferRef.value = null; deferredLoadRequestIdRef.value = null; sourceBufferRef.value = null; deferredLoadFileSize.value = null;
    activeSheetIndex.value = 0; activeTabIndex.value = 0;
    activeCell.value = null; selection.value = null;
    selectedChartId.value = null; selectedChartElement.value = null; selectedImageId.value = null; selectedShapeId.value = null;
    selectionAnchorRef.value = null;
    undoStackRef.value = []; redoStackRef.value = []; isApplyingHistoryRef.value = false; historyRevision.value = 0;
    shouldAutoCalculate.value = false;
    calculationStatus.value = null;
    autoCalculateDisabledByFailure = false;
    workerCellSnapshotCacheRef.value.clear(); workerCellSnapshotRevision.value = 0;
    sortState.value = null; zoomScaleOverridesByTabId.value = {}; revision.value = 0;
    disposeWorkerClient();
    reportDiagnostic({ type: "load-start", requestId, taskId: loadTask.context.taskId, sourceKind, url: src });

    const activeLoad: DeferredWorkbookLoad = {
      buffer: new ArrayBuffer(0),
      inputFormat: "workbook",
      sourceBuffer: new ArrayBuffer(0),
      requestId,
      resolvedUrl: src,
      sourceKind,
      state: "running",
      task: loadTask,
    };
    let handedToDeferredLoad = false;

    void resolveWorkbookSource(
      { file, fileName, src, urlPolicy },
      loadTask.signal,
      { maxInputBytes: sourceMaxInputBytes },
    )
      .then(async (resolvedSource) => {
        const sourceBuffer = resolvedSource.buffer;
        activeLoad.buffer = sourceBuffer;
        activeLoad.fileName = resolvedSource.fileName ?? fileName;
        activeLoad.inputFormat = resolvedSource.inputFormat;
        activeLoad.sourceBuffer = sourceBuffer;
        activeLoad.resolvedUrl = resolvedSource.resolvedUrl;
        activeLoad.sourceKind = resolvedSource.sourceKind;
        if (!isCurrentWorkbookLoad(activeLoad)) return;
        if (maxFileSizeBytes > 0 && sourceBuffer.byteLength > maxFileSizeBytes) {
          throw new XlsxFileSizeLimitExceededError(sourceBuffer.byteLength, maxFileSizeBytes);
        }
        if (resolvedSource.inputFormat !== "csv" && resolvedSource.inputFormat !== "tsv" && resolvedSource.inputFormat !== "legacy") {
          const headBytes = new Uint8Array(sourceBuffer, 0, Math.min(sourceBuffer.byteLength, 8));
          const isZipMagic = headBytes.length >= 4
            && headBytes[0] === 0x50 && headBytes[1] === 0x4b
            && headBytes[2] === 0x03 && headBytes[3] === 0x04;
          if (isZipMagic) {
            validateXlsxArchive(sourceBuffer, xlsxRuntime.limits, loadTask.signal);
            activeLoad.archiveValidated = resolvedSource.inputFormat === "workbook";
            if (resolvedSource.inputFormat === "workbook") {
              const preflight = preflightWorkbookBuffer(sourceBuffer);
              if (preflight?.tooLarge) throw createWorkbookTooLargeError(preflight);
            }
          }
        }
        if (shouldDeferLoading && sourceBuffer.byteLength > deferLoadingAboveBytes) {
          activeLoad.state = "deferred";
          handedToDeferredLoad = true;
          deferredLoadRef.value = activeLoad;
          deferredBufferRef.value = sourceBuffer;
          deferredLoadRequestIdRef.value = requestId;
          deferredLoadFileSize.value = sourceBuffer.byteLength;
          replaceWorkbook(null);
          sheets.value = [];
          clearChartAssets();
          workerTablesByWorkbookSheetIndex.value = [];
          isLoading.value = false;
          reportDiagnostic({
            type: "load-deferred",
            requestId,
            taskId: loadTask.context.taskId,
            sourceKind: activeLoad.sourceKind,
            url: activeLoad.resolvedUrl,
            bytes: sourceBuffer.byteLength,
          });
          return;
        }
        await executeWorkbookLoad(activeLoad);
      })
      .catch((nextError: unknown) => handleWorkbookLoadFailure(activeLoad, nextError))
      .finally(() => {
        if (!handedToDeferredLoad) loadTask.finish();
      });
    onCleanup(() => {
      const shouldReportCancellation = loadTask.isCurrent() && activeLoad.state !== "settled";
      xlsxLoadCoordinator.cancel();
      disposeWorkerClient();
      if (deferredLoadRef.value === activeLoad) {
        clearDeferredLoad(activeLoad);
        loadTask.finish();
      }
      if (shouldReportCancellation) {
        reportDiagnostic({
          type: "load-cancelled",
          requestId,
          taskId: loadTask.context.taskId,
          sourceKind: activeLoad.sourceKind,
          url: activeLoad.resolvedUrl,
        });
      }
    });
  }, { immediate: true });

  // ═══════════════════════════════════════════════════════════════════
  // Domain ctx and factories
  // ═══════════════════════════════════════════════════════════════════
  // Placeholder for setChartSeriesFormula — will be replaced by chartDomain
  let _setChartSeriesFormula: (chartId: string, seriesIndex: number, formula: string) => boolean = () => false;
  const selectedFormulaTarget = computed<{ kind: "chartSeries"; chartId: string; seriesId: string; seriesIndex: number } | { kind: "cell"; cell: XlsxCellAddress | null }>(() => {
    const sf = selectedFormula.value;
    const el = selectedChartElement.value;
    if (sf && el && el.kind !== "chart") {
      return { kind: "chartSeries", chartId: el.chartId, seriesId: el.seriesId, seriesIndex: el.seriesIndex };
    }
    return { kind: "cell", cell: deferredMetadataCell.value };
  });

  const ctx = {
    get file() { return sourceFile.value; },
    get src() { return sourceUrl.value; },
    get fileName() { return sourceFileName.value; },
    maxFileSizeBytes, deferLoadingAboveBytes, skipXmlParsing,
    get showHiddenSheets() { return showHiddenSheetsMode.value; },
    setShowHiddenSheetsMode: (includeHidden: boolean) => { showHiddenSheetsMode.value = includeHidden; },
    workerSupported, shouldDeferLoading, canUseWorkerForRequestedReadOnly, requestedReadOnly: initialRequestedReadOnly,
    isLoading, error, sourceState, sourceError, workbook, sheets, chartsByWorkbookSheetIndex, chartsheets, tabs,
    isChartsLoading, workerTablesByWorkbookSheetIndex, formControlsByWorkbookSheetIndex,
    imagesByWorkbookSheetIndex, shapesByWorkbookSheetIndex, activeSheetIndex, activeTabIndex,
    zoomScaleOverridesByTabId, activeCell, selection, selectedChartId, selectedChartElement,
    selectedImageId, selectedShapeId, revision, selectionAnchorRef, undoStackRef, redoStackRef, historyBudget,
    isApplyingHistoryRef, historyRevision, shouldAutoCalculate, workerCellSnapshotRevision,
    isWorkerBacked, sortState, forcedReadOnly, editRequestRef, definedNameOverridesRef, removedDefinedNamesRef,
    dataValidationFeedback, deferredBufferRef, deferredLoadRequestIdRef, sourceBufferRef, deferredLoadFileSize,
    imageAssetsRef, chartAssetsRef, chartLoadRequestTokenRef, chartDisplayFallbackCleanupRef,
    sheetOriginsRef, workerClientRef, workerCellSnapshotCacheRef, locale: documentLocale,
    activeTab, activeSheet, deferredMetadataCell, deferredMetadataSheet,
    activeZoomTabKey, defaultZoomScale, zoomScale, canZoomIn, canZoomOut,
    readOnly, isActiveSheetProtected, isEditingLocked, canResizeReadOnly, displayFileName, visibleSheetIndexByWorkbookSheetIndex,
    refreshWorkbookState, maybeRecalculateWorkbook,
    switchToSheet, consumePreservedTabSwitch, activateTab, restoreActiveSheetAndTab,
    recalculateWorkbookSafely, resumeAutoCalculate, calculationStatus, noteCalculationResult,
    getActiveWorksheet: getInternalActiveWorksheet,
    setChartAssets, setImageAssets, clearImageAssets, clearChartAssets,
    getWorkerClient, disposeWorkerClient, replaceWorkbook, disposeWorkbook, discardWorkbookLoadResult,
    isCurrentLoadRequest, getCurrentLoadRequestId, continueDeferredWorkbookLoad, cancelDeferredWorkbookLoad,
    startChartDisplayHydration, loadWorkbookOnMainThread,
    hasIncompleteWorkerChartSnapshot,
    ensureChartAssetsHydrated,
    shouldForceReadOnlyForBuffer, shouldUseWorkerForReadOnlyLoad,
    createSavedWorkbookBytes, captureCellMutationState,
    checkCellValue, getCellDataValidation, getDataValidationListOptions,
    setValidationFeedback, dismissValidationFeedback,
    lastExportWarning, setExportWarning,
    recordHistoryBeforeMutation, recordCellEditHistory, recordRangeEditHistory,
    selectedFormulaTarget,
    get setChartSeriesFormula() { return _setChartSeriesFormula; },
    set setChartSeriesFormula(v: typeof _setChartSeriesFormula) { _setChartSeriesFormula = v; },
  };

  // Initialize domains (order matters — navigation registers watchers, editing depends on ctx)
  const navigationDomain = createNavigationDomain(ctx);
  const clipboardDomain = createClipboardDomain(ctx);
  const autoFilterDomain = createAutoFilterDomain(ctx, clipboardDomain.getCellDisplayValue);
  const chartImageDomain = createChartImageDomain(ctx);
  const historyDomain = createHistoryDomain(ctx);
  const editingDomain = createEditingDomain(ctx);
  const replaceDomain = createReplaceDomain(ctx);
  const sheetOrderDomain = createSheetOrderDomain(ctx);
  const sheetVisibilityDomain = createSheetVisibilityDomain(ctx);
  const structureDomain = createStructureDomain(ctx);
  const authoringDomain = createAuthoringDomain(ctx);
  const dataOpsDomain = createDataOpsDomain(ctx, {
    authoringDomain,
    autoFilterDomain,
    sortTable: historyDomain.sortTable,
  });

  // Replace placeholder with actual implementation from chart domain
  _setChartSeriesFormula = chartImageDomain.setChartSeriesFormula;

  /**
   * Chart source ranges follow the selected chart element. They are kept
   * separate from host-supplied ranges so a search overlay calling
   * `highlightRanges()` never overwrites what the chart selection shows, and
   * deselecting the chart still clears its own ranges.
   */
  const chartSourceHighlightRanges = computed<XlsxRangeHighlight[]>(() => {
    const chart = chartImageDomain.selectedChart.value;
    if (!chart || chartHighlightsSuppressed.value) return [];
    return collectChartRangeHighlights(chart, {
      fallbackSheetIndex: chart.sheetIndex ?? activeSheetIndex.value,
      resolveNamedRange: (name) => {
        const override = definedNameOverridesRef.value[name];
        if (override) return override.refersTo;
        if (removedDefinedNamesRef.value.some((removed) => removed.toLocaleLowerCase() === name.toLocaleLowerCase())) {
          return null;
        }
        try {
          const defined = workbook.value?.getNamedRange(name);
          return typeof defined === "string" && defined.length > 0 ? defined : null;
        } catch {
          return null;
        }
      },
      selection: selectedChartElement.value,
      sheets: sheets.value.map((sheet, index) => ({
        index,
        name: sheet.name,
        workbookSheetIndex: sheet.workbookSheetIndex
      }))
    });
  });

  const highlightedRanges = computed<XlsxRangeHighlight[]>(() => [
    ...chartSourceHighlightRanges.value,
    ...manualHighlightedRanges.value
  ]);

  function highlightRanges(
    ranges: readonly XlsxCellRange[],
    options: XlsxHighlightRangesOptions = {}
  ) {
    const sheetIndex = options.sheetIndex ?? activeSheetIndex.value;
    if (!Number.isSafeInteger(sheetIndex) || sheetIndex < 0) {
      throw new TypeError("XLSX highlight ranges require a non-negative worksheet index");
    }
    const color = options.color?.trim() || XLSX_RANGE_HIGHLIGHT_DEFAULT_COLOR;
    const role = options.role ?? "custom";
    manualHighlightedRanges.value = ranges.map((range, index) => ({
      color,
      ...(options.id ? { id: ranges.length > 1 ? `${options.id}:${index}` : options.id } : {}),
      ...(options.label ? { label: options.label } : {}),
      range: normalizeHighlightRange(range),
      role,
      sheetIndex
    }));
  }

  /**
   * A new chart/series selection restores the source highlights a previous
   * `clearHighlightedRanges()` hid without changing the selection itself.
   */
  watch(
    () => [selectedChartId.value, selectedChartElement.value],
    () => { chartHighlightsSuppressed.value = false; }
  );

  function clearHighlightedRanges() {
    manualHighlightedRanges.value = [];
    // `clearHighlightedRanges()` clears *everything* currently painted; the
    // chart stays selected, and the next selection change re-enables its
    // source ranges.
    chartHighlightsSuppressed.value = true;
  }

  function downloadSource() {
    const sourceBuffer = sourceBufferRef.value;
    if (!sourceBuffer) return;
    historyDomain.download();
    reportDiagnostic({
      type: "download",
      requestId: latestLoadRequestId,
      sourceKind: sourceUrl.value ? "url" : "file",
      url: sourceUrl.value,
      bytes: sourceBuffer.byteLength,
    });
  }

  // ═══════════════════════════════════════════════════════════════════
  // Additional watchers (worker cell snapshot)
  // ═══════════════════════════════════════════════════════════════════
  watch(
    () => [deferredMetadataCell.value, deferredMetadataSheet.value, isWorkerBacked.value],
    (_value, _oldValue, onCleanup) => {
      if (!isWorkerBacked.value || !deferredMetadataSheet.value || !deferredMetadataCell.value) return;
      const cacheKey = `${deferredMetadataSheet.value.workbookSheetIndex}:${deferredMetadataCell.value.row}:${deferredMetadataCell.value.col}`;
      if (workerCellSnapshotCacheRef.value.has(cacheKey)) return;
      let isCurrent = true;
      const controller = new AbortController();
      void historyDomain.getCellSnapshotAsync(
        deferredMetadataSheet.value.workbookSheetIndex,
        deferredMetadataCell.value.row,
        deferredMetadataCell.value.col,
        controller.signal,
      )
        .then((snapshot) => {
          if (!isCurrent) return;
          workerCellSnapshotCacheRef.value.set(cacheKey, snapshot);
          workerCellSnapshotRevision.value = workerCellSnapshotRevision.value + 1;
        })
        .catch((error: unknown) => {
          if (!isCurrent || isAbortError(error)) return;
          // Transient Worker failures must not be cached as a permanent empty
          // cell. Recreate the client so the next selection can retry.
          disposeWorkerClient();
        });
      onCleanup(() => {
        isCurrent = false;
        controller.abort();
      });
    }
  );

  // ═══════════════════════════════════════════════════════════════════
  // Computed (post-domains — depend on domain results)
  // ═══════════════════════════════════════════════════════════════════
  const activeCellAddress = computed(() => activeCell.value ? cellAddressToA1(activeCell.value) : null);
  const selectedRangeAddress = computed(() => selection.value ? rangeToA1(selection.value) : null);
  const selectedValue = computed(() => {
    workerCellSnapshotRevision.value;
    return clipboardDomain.getCellDisplayValue(deferredMetadataCell.value);
  });
  const selectedCellFormula = computed(() => {
    workerCellSnapshotRevision.value;
    return clipboardDomain.getCellFormula(deferredMetadataCell.value);
  });
  const selectedChartFormula = computed(() => {
    if (!selectedChartElement.value || selectedChartElement.value.kind === "chart" || selectedChartElement.value.seriesIndex < 0) return null;
    return chartImageDomain.getChartSeriesFormula(selectedChartElement.value.chartId, selectedChartElement.value.seriesIndex);
  });
  const selectedFormula = computed(() => selectedChartFormula.value ?? selectedCellFormula.value);

  // ═══════════════════════════════════════════════════════════════════
  // Replace the source (drag-and-drop import)
  // ═══════════════════════════════════════════════════════════════════
  /**
   * Loads a new local workbook through the same pipeline as the `file` option.
   *
   * Drag-and-drop import calls this with the dropped `File`, so the dropped
   * workbook goes through the same size limits, URL policy, deferred-load
   * threshold and Worker path as one picked in the file dialog.
   */
  async function loadFile(source: XlsxLoadFileSource, name?: string): Promise<void> {
    const buffer = source instanceof ArrayBuffer ? source : await source.arrayBuffer();
    const declaredName = source instanceof ArrayBuffer ? undefined : source.name;
    sourceFileName.value = name ?? (typeof declaredName === "string" ? declaredName : sourceFileName.value);
    // Dropping a file replaces a URL source; clearing the URL and setting the
    // bytes in one tick makes the loading watcher run exactly once.
    sourceUrl.value = undefined;
    sourceFile.value = buffer;
    sourceRevision.value += 1;
  }

  // ═══════════════════════════════════════════════════════════════════
  // Return composed controller
  // ═══════════════════════════════════════════════════════════════════
  const controller: XlsxViewerController = {
    get activeCell() { return activeCell.value; },
    get activeCellAddress() { return activeCellAddress.value; },
    get activeSheet() { return activeSheet.value; },
    get activeSheetIndex() { return activeSheetIndex.value; },
    get activeTab() { return activeTab.value; },
    get activeTabIndex() { return activeTabIndex.value; },
    addSheet: editingDomain.addSheet,
    addConditionalFormatRule: authoringDomain.addConditionalFormatRule,
    cancelCut: clipboardDomain.cancelCut,
    copyDrawing: clipboardDomain.copyDrawing,
    copySelectionToClipboard: clipboardDomain.copySelectionToClipboard,
    createTable: authoringDomain.createTable,
    cutDrawing: clipboardDomain.cutDrawing,
    cutSelection: clipboardDomain.cutSelection,
    get cutState() { return clipboardDomain.cutState.value; },
    deleteColumns: structureDomain.deleteColumns,
    deleteConditionalFormatRule: authoringDomain.deleteConditionalFormatRule,
    deleteNamedRange: structureDomain.deleteNamedRange,
    deleteRows: structureDomain.deleteRows,
    get editRequest() { return editRequestRef.value; },
    editCell: editingDomain.editCell,
    get freezePanes() { return authoringDomain.freezePanes.value; },
    getCellComment: authoringDomain.getCellComment,
    getCellHyperlink: authoringDomain.getCellHyperlink,
    getConditionalFormatRules: authoringDomain.getConditionalFormatRules,
    getNamedRanges: structureDomain.getNamedRanges,
    getTableAtCell: authoringDomain.getTableAtCell,
    insertChart: authoringDomain.insertChart,
    insertColumns: structureDomain.insertColumns,
    insertRows: structureDomain.insertRows,
    mergeAcrossSelection: structureDomain.mergeAcrossSelection,
    pasteSpecialFromClipboard: clipboardDomain.pasteSpecialFromClipboard,
    pasteSpecialStructuredData: clipboardDomain.pasteSpecialStructuredData,
    removeTable: authoringDomain.removeTable,
    selectAll: structureDomain.selectAll,
    selectColumn: structureDomain.selectColumn,
    selectRow: structureDomain.selectRow,
    setCellComment: authoringDomain.setCellComment,
    setCellHyperlink: authoringDomain.setCellHyperlink,
    setFreezePanes: authoringDomain.setFreezePanes,
    setPageSetup: authoringDomain.setPageSetup,
    setNamedRange: structureDomain.setNamedRange,
    setSelectionDataValidation: authoringDomain.setSelectionDataValidation,
    setSelectionNumberFormat: editingDomain.setSelectionNumberFormat,
    toggleFreezePanesAtActiveCell: authoringDomain.toggleFreezePanesAtActiveCell,
    updateConditionalFormatRule: authoringDomain.updateConditionalFormatRule,
    get canRedo() { return canRedo.value; },
    get canDownload() { return sourceState.value === "ready" && sourceBufferRef.value !== null; },
    get canExport() {
      return sourceState.value === "ready"
        && !isLoading.value
        && sourceBufferRef.value !== null
        && workbook.value !== null;
    },
    get canLoadDeferred() { return canLoadDeferred.value; },
    get calculationStatus() { return calculationStatus.value; },
    get canUndo() { return canUndo.value; },
    get canZoomIn() { return canZoomIn.value; },
    get canZoomOut() { return canZoomOut.value; },
    get charts() { return chartImageDomain.charts.value; },
    get chartsheets() { return chartsheets.value; },
    get highlightedRanges() { return highlightedRanges.value; },
    highlightRanges,
    clearHighlightedRanges,
    clearSelectedChart: chartImageDomain.clearSelectedChart,
    clearSelectedChartElement: chartImageDomain.clearSelectedChartElement,
    changeChartType: chartImageDomain.changeChartType,
    clearSelectedCells: editingDomain.clearSelectedCells,
    clearSelectedImage: chartImageDomain.clearSelectedImage,
    clearSelection: editingDomain.clearSelection,
    continueDeferredLoad: navigationDomain.continueDeferredLoad,
    cancelDeferredLoad: navigationDomain.cancelDeferredLoad,
    get defaultZoomScale() { return defaultZoomScale.value; },
    get deferredLoadFileSize() { return deferredLoadFileSize.value; },
    defineNamedRange: editingDomain.defineNamedRange,
    get displayFileName() { return displayFileName.value; },
    download: downloadSource,
    exportCsv: historyDomain.exportCsv,
    exportXlsx: historyDomain.exportXlsx,
    get error() { return error.value; },
    fillSelection: editingDomain.fillSelection,
    get formControls() { return chartImageDomain.formControls.value; },
    getFormControlById: chartImageDomain.getFormControlById,
    getFormControlItems: chartImageDomain.getFormControlItems,
    addFormControl: chartImageDomain.addFormControl,
    updateFormControl: chartImageDomain.updateFormControl,
    removeFormControl: chartImageDomain.removeFormControl,
    getChartById: chartImageDomain.getChartById,
    getChartSeriesFormula: chartImageDomain.getChartSeriesFormula,
    getChartsheetById: chartImageDomain.getChartsheetById,
    getImageById: chartImageDomain.getImageById,
    getShapeById: chartImageDomain.getShapeById,
    getSheetCharts: chartImageDomain.getSheetCharts,
    getSheetFormControls: chartImageDomain.getSheetFormControls,
    getSheetImages: chartImageDomain.getSheetImages,
    getSheetShapes: chartImageDomain.getSheetShapes,
    get file() { return sourceFile.value; },
    getClipboardData: clipboardDomain.getClipboardData,
    findCells: (query: string) => {
      const sheet = activeSheet.value
      if (!sheet || !query.trim()) return []
      const q = query.trim().toLowerCase()
      const results: XlsxCellAddress[] = []
      const minRow = sheet.minUsedRow ?? 0
      const maxRow = sheet.maxUsedRow ?? -1
      const minCol = sheet.minUsedCol ?? 0
      const maxCol = sheet.maxUsedCol ?? -1
      for (let r = minRow; r <= maxRow; r++) {
        for (let c = minCol; c <= maxCol; c++) {
          const cell: XlsxCellAddress = { row: r, col: c }
          const value = clipboardDomain.getCellDisplayValue(cell)
          if (typeof value === "string" && value.toLowerCase().includes(q)) {
            results.push(cell)
          }
        }
      }
      return results
    },
    getCellDisplayValue: clipboardDomain.getCellDisplayValue,
    getCellFormula: clipboardDomain.getCellFormula,
    getCellRuns: clipboardDomain.getCellRuns,
    getCellDataValidation,
    getDataValidationListOptions,
    get getCellSnapshotAsync() { return isWorkerBacked.value ? historyDomain.getCellSnapshotAsync : undefined; },
    getActiveWorksheet() {
      if (!workbook.value || !activeSheet.value) return null;
      return workbook.value.getSheet(activeSheet.value.workbookSheetIndex);
    },
    get getRowsBatchAsync() { return isWorkerBacked.value ? historyDomain.getRowsBatchAsync : undefined; },
    get getSelectionStatsAsync() { return isWorkerBacked.value ? historyDomain.getSelectionStatsAsync : undefined; },
    get images() { return chartImageDomain.images.value; },
    get isLoadDeferred() { return isLoadDeferred.value; },
    get isLoading() { return isLoading.value; },
    get isActiveSheetProtected() { return isActiveSheetProtected.value; },
    get isPageBreakPreview() { return printDomain.isPageBreakPreview.value; },
    get isPrintPreviewOpen() { return printDomain.isPrintPreviewOpen.value; },
    setPageBreakPreview: printDomain.setPageBreakPreview,
    openPrintPreview: printDomain.openPrintPreview,
    closePrintPreview: printDomain.closePrintPreview,
    print: printDomain.print,
    getPrintLayout: printDomain.getPrintLayout,
    get printLayout() { return printDomain.printLayout.value; },
    get printPages() { return printDomain.printPages.value; },
    get isEditingLocked() { return isEditingLocked.value; },
    get isChartsLoading() { return isChartsLoading.value; },
    get isWorkerBacked() { return isWorkerBacked.value; },
    get lastExportWarning() { return lastExportWarning.value; },
    get sourceFormat() { return detectedSourceFormat.value; },
    defaultExportFormat: "xlsx" as const,
    get isConvertedFromLegacy() { return isConvertedFromLegacy.value; },
    get cellImagesById() { return imageAssetsRef.value?.cellImages?.byId ?? {}; },
    getCellImage(cell: XlsxCellAddress) {
      const formula = clipboardDomain.getCellFormula(cell);
      const parsed = parseDispImgFormula(formula);
      if (!parsed) return null;
      const record = imageAssetsRef.value?.cellImages?.byId[parsed.id] ?? null;
      return { id: parsed.id, mode: parsed.mode, record };
    },
    loadFile,
    get maxConcurrentImageDecodes() { return xlsxRuntime.limits?.maxConcurrentImageDecodes ?? 4; },
    get sourceState() { return sourceState.value; },
    get sourceError() { return sourceError.value; },
    reportImageDecodeError,
    mergeSelection: editingDomain.mergeSelection,
    mergeAndCenterSelection: editingDomain.mergeAndCenterSelection,
    maxZoomScale: MAX_ZOOM_SCALE,
    minZoomScale: MIN_ZOOM_SCALE,
    moveChartBy: chartImageDomain.moveChartBy,
    moveImageBy: chartImageDomain.moveImageBy,
    moveSheet: sheetOrderDomain.moveSheet,
    moveShapeBy: chartImageDomain.moveShapeBy,
    deleteChart: chartImageDomain.deleteChart,
    deleteImage: chartImageDomain.deleteImage,
    deleteShape: chartImageDomain.deleteShape,
    deleteSelectedDrawing: chartImageDomain.deleteSelectedDrawing,
    duplicateDrawing: clipboardDomain.duplicateDrawing,
    pasteDrawing: clipboardDomain.pasteDrawing,
    pasteFromClipboard: clipboardDomain.pasteFromClipboard,
    pasteStructuredClipboardData: clipboardDomain.pasteStructuredClipboardData,
    pasteText: clipboardDomain.pasteText,
    removeActiveSheet: editingDomain.removeActiveSheet,
    renameSheet: editingDomain.renameSheet,
    renameActiveSheet: editingDomain.renameActiveSheet,
    getSheetNameError: editingDomain.getSheetNameError,
    get hiddenSheets() { return sheetVisibilityDomain.hiddenSheets.value; },
    getSheetVisibility: sheetVisibilityDomain.getSheetVisibility,
    setSheetVisibility: sheetVisibilityDomain.setSheetVisibility,
    get showHiddenSheets() { return showHiddenSheetsMode.value; },
    setShowHiddenSheets: sheetVisibilityDomain.setShowHiddenSheets,
    get readOnly() { return readOnly.value; },
    get locale() { return documentLocale.value; },
    setDocumentLocale,
    get dataValidationFeedback() { return dataValidationFeedback.value; },
    dismissDataValidationFeedback: dismissValidationFeedback,
    recalculate: historyDomain.recalculate,
    refreshChartData,
    redo: historyDomain.redo,
    resetZoom: navigationDomain.resetZoom,
    get revision() { return revision.value; },
    resizeChartBy: chartImageDomain.resizeChartBy,
    resizeImageBy: chartImageDomain.resizeImageBy,
    resizeShapeBy: chartImageDomain.resizeShapeBy,
    resizeColumn: historyDomain.resizeColumn,
    resizeRow: historyDomain.resizeRow,
    setCellFormula: editingDomain.setCellFormula,
    setCellStyle: editingDomain.setCellStyle,
    setCellValue: editingDomain.setCellValue,
    replaceInSheet: replaceDomain.replaceInSheet,
    commitCellInput: editingDomain.commitCellInput,
    commitSelectionInput: editingDomain.commitSelectionInput,
    setRangeStyle: editingDomain.setRangeStyle,
    setSelectionBorders: editingDomain.setSelectionBorders,
    setSelectedFormula: editingDomain.setSelectedFormula,
    setZoomScale: navigationDomain.setZoomScale,
    setChartRect: chartImageDomain.setChartRect,
    setChartSeriesFormula: chartImageDomain.setChartSeriesFormula,
    setImageRect: chartImageDomain.setImageRect,
    setShapeRect: chartImageDomain.setShapeRect,
    get selectedChart() { return chartImageDomain.selectedChart.value; },
    get selectedChartElement() { return selectedChartElement.value; },
    get selectedChartFormula() { return selectedChartFormula.value; },
    get selectedChartId() { return selectedChartId.value; },
    get selectedCellFormula() { return selectedCellFormula.value; },
    get selectedFormula() { return selectedFormula.value; },
    get selectedFormulaTarget() { return selectedFormulaTarget.value; },
    get selectedImage() { return chartImageDomain.selectedImage.value; },
    get selectedImageId() { return selectedImageId.value; },
    get selectedShape() { return chartImageDomain.selectedShape.value; },
    get selectedShapeId() { return selectedShapeId.value; },
    get selectedRangeAddress() { return selectedRangeAddress.value; },
    get selectedValue() { return selectedValue.value; },
    selectCell: editingDomain.selectCell,
    selectChart: chartImageDomain.selectChart,
    selectChartElement: chartImageDomain.selectChartElement,
    selectImage: chartImageDomain.selectImage,
    selectShape: chartImageDomain.selectShape,
    clearSelectedShape: chartImageDomain.clearSelectedShape,
    selectRange: editingDomain.selectRange,
    get selection() { return selection.value; },
    setActiveSheetIndex: navigationDomain.setActiveSheetIndex,
    setActiveTabIndex: navigationDomain.setActiveTabIndex,
    setSelectedCellFormula: editingDomain.setSelectedCellFormula,
    setSelectedCellStyle: editingDomain.setSelectedCellStyle,
    setSelectedCellValue: editingDomain.setSelectedCellValue,
    get sheets() { return sheets.value; },
    get shapes() { return chartImageDomain.shapes.value; },
    get src() { return sourceUrl.value; },
    get sortState() { return sortState.value; },
    sortTable: historyDomain.sortTable,
    get autoFilterRanges() { return autoFilterDomain.autoFilterRanges.value; },
    get autoFilterStates() { return autoFilterDomain.autoFilterStates.value; },
    get hiddenAutoFilterRows() { return autoFilterDomain.hiddenRows.value; },
    getAutoFilterColumnValues: autoFilterDomain.getAutoFilterColumnValues,
    applyAutoFilterValues: autoFilterDomain.applyAutoFilterValues,
    clearAutoFilter: autoFilterDomain.clearAutoFilter,
    sortAutoFilter: autoFilterDomain.sortAutoFilter,
    sortActiveColumn: dataOpsDomain.sortActiveColumn,
    toggleSelectionAutoFilter: dataOpsDomain.toggleSelectionAutoFilter,
    createPivotSummarySheet: dataOpsDomain.createPivotSummarySheet,
    get tabs() { return tabs.value; },
    get tables() { return historyDomain.tables.value; },
    get definedNames() {
      // Worker-backed loads have no main-thread workbook, so the Name Manager
      // cannot answer. The Worker's sheet snapshot carries the same defined
      // names; fall back to it instead of reporting an empty list.
      if (!workbook.value) {
        return activeSheet.value?.definedNames ?? [];
      }
      return structureDomain.getNamedRanges()
        .filter((entry) => !entry.name.toLowerCase().startsWith("_xlnm."))
        .map((entry) => toDefinedNameSummary(entry, sheets.value));
    },
    get pivotTables() { return activeSheet.value?.pivotTables ?? []; },
    get hasPivotTable() { return (activeSheet.value?.pivotTables?.length ?? 0) > 0; },
    get slicers() { return activeSheet.value?.slicers ?? []; },
    undo: historyDomain.undo,
    unmergeSelection: editingDomain.unmergeSelection,
    updateChart: chartImageDomain.updateChart,
    get workbook() { return workbook.value; },
    zoomIn: navigationDomain.zoomIn,
    zoomOut: navigationDomain.zoomOut,
    get zoomScale() { return zoomScale.value; }
  };

  registerXlsxControllerAgentHooks(controller, {
    createSavedWorkbookBytes(reportSanitizationWarning = false) {
      if (!workbook.value) {
        throw new Error("No workbook is currently loaded.");
      }
      return createSavedWorkbookBytes(workbook.value, reportSanitizationWarning);
    },
    getWorkbook() {
      return workbook.value;
    },
    getImageAssets() {
      return imageAssetsRef.value;
    },
    getChartAssets() {
      return chartAssetsRef.value;
    },
    recalculateInPlace() {
      if (!workbook.value) {
        return { calculated: false, safeToRefresh: false, skipReason: "no-workbook" };
      }
      const outcome = recalculateWorkbookSafely(workbook.value);
      if (outcome.calculated) {
        resumeAutoCalculate();
      }
      return {
        calculated: outcome.calculated,
        safeToRefresh: outcome.safeToRefresh,
        skipReason: calculationStatus.value?.reason ?? null,
      };
    },
    refreshWorkbookState() {
      if (workbook.value) {
        refreshWorkbookState(workbook.value);
      }
    },
    restoreWorkbookFromBytes(bytes, restoreOptions) {
      const rebuild = rebuildWorkbookFromBytes(ctx, bytes);
      if (!rebuild) {
        return false;
      }
      noteCalculationResult({
        calculated: rebuild.calculation.calculated,
        skipReason: rebuild.calculation.skipReason,
      });
      if (rebuild.calculation.calculated) {
        resumeAutoCalculate();
      }
      setImageAssets(rebuild.imageAssets);
      replaceWorkbook(rebuild.workbook);
      sheets.value = rebuild.sheets;
      setChartAssets(rebuild.chartAssets);
      if (
        typeof restoreOptions?.activeSheetIndex === "number"
        && restoreOptions.activeSheetIndex >= 0
        && restoreOptions.activeSheetIndex < rebuild.sheets.length
      ) {
        switchToSheet(restoreOptions.activeSheetIndex);
      }
      revision.value = revision.value + 1;
      return true;
    },
    getSheetByIndex(sheetIndex) {
      return sheets.value[sheetIndex] ?? null;
    },
    bumpRevision() {
      revision.value = revision.value + 1;
    },
    getDocumentId() {
      return displayFileName.value || "xlsx-workbook";
    },
  });

  return controller;
}

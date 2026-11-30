/**
 * Sheet-tabs-only controller for the XLSX tabs study (issue #273).
 *
 * Production XlsxSheetTabs reads tabs/sheets/hiddenSheets and calls the
 * controller for switch, reorder, add/remove, rename and visibility. This
 * harness controller supplies those public values so the strip can be driven
 * without booting a workbook; it is not a product path.
 */
import { reactive } from "vue";
import type { XlsxSheetData, XlsxViewerController, XlsxWorkbookTab } from "@arcships/xlsx-core";

const BASE_NAMES = ["Assumptions", "P&L", "Notes"];
const OVERFLOW_NAMES = [
  "Assumptions", "P&L", "Notes", "Revenue Model", "Cash Flow", "Scenarios",
  "Inputs", "Outputs", "Charts", "Summary", "Archive", "Validation",
  "Forecast", "Budget", "Actuals",
];

export interface TabsStudyOptions {
  count?: number;
  activeIndex?: number;
  hidden?: boolean;
  readOnly?: boolean;
}

function sheet(name: string, workbookSheetIndex: number, visibility: "visible" | "hidden" = "visible"): XlsxSheetData {
  return {
    colStyleIds: [],
    maxUsedCol: 3,
    maxUsedRow: 6,
    name,
    rowStyleIds: [0],
    styleById: [{}],
    visibleCols: [0, 1, 2, 3],
    visibleRows: [0, 1, 2, 3],
    visibility,
    workbookSheetIndex,
  } as unknown as XlsxSheetData;
}

function tab(name: string, index: number, visibility: "visible" | "hidden" = "visible"): XlsxWorkbookTab {
  return {
    id: `sheet-${index}`,
    kind: "sheet",
    name,
    sheetIndex: index,
    visibility,
    workbookSheetIndex: index,
  } as unknown as XlsxWorkbookTab;
}

export function createTabsStudyController(options: TabsStudyOptions = {}): XlsxViewerController {
  const names = (options.count ?? 3) > BASE_NAMES.length
    ? OVERFLOW_NAMES.slice(0, options.count ?? OVERFLOW_NAMES.length)
    : BASE_NAMES.slice(0, options.count ?? BASE_NAMES.length);
  const initialHidden = options.hidden ? 1 : -1;
  let tabs = names.map((name, index) => tab(name, index, index === initialHidden ? "hidden" : "visible"));
  let sheets = names.map((name, index) => sheet(name, index, index === initialHidden ? "hidden" : "visible"));
  let activeIndex = Math.min(Math.max(options.activeIndex ?? 0, 0), tabs.length - 1);
  if (tabs[activeIndex]?.visibility === "hidden") activeIndex = 0;
  let hiddenSheets = sheets
    .filter((entry) => entry.visibility === "hidden")
    .map((entry) => ({ name: entry.name, workbookSheetIndex: entry.workbookSheetIndex, visibility: "hidden" as const }));

  const sync = () => {
    controller.activeTabIndex = activeIndex;
    controller.activeTab = tabs[activeIndex] ?? null;
    controller.activeSheet = sheets[activeIndex] ?? null;
    controller.activeSheetIndex = activeIndex;
    controller.hiddenSheets = hiddenSheets;
    controller.tabs = tabs;
    controller.sheets = sheets;
  };
  const noop = () => undefined;
  const controller = reactive({
    activeCell: { col: 0, row: 1 },
    activeCellAddress: "A2",
    activeSheet: sheets[activeIndex],
    activeSheetIndex: activeIndex,
    activeTab: tabs[activeIndex],
    activeTabIndex: activeIndex,
    addSheet: (name?: string) => {
      const next = name ?? `Sheet ${tabs.length + 1}`;
      const index = tabs.length;
      tabs = [...tabs, tab(next, index)];
      sheets = [...sheets, sheet(next, index)];
      activeIndex = index;
      sync();
    },
    canDownload: true,
    canExport: true,
    canRedo: true,
    canUndo: true,
    canZoomIn: true,
    canZoomOut: true,
    clearSelection: noop,
    definedNames: [],
    displayFileName: "xlsx-tabs-study.xlsx",
    download: noop,
    exportXlsx: noop,
    freezePanes: null,
    getActiveWorksheet: () => null,
    getSheetNameError: () => null,
    getSheetVisibility: (workbookSheetIndex: number) =>
      sheets.find((entry) => entry.workbookSheetIndex === workbookSheetIndex)?.visibility ?? "visible",
    hiddenAutoFilterRows: [],
    hiddenSheets,
    isEditingLocked: Boolean(options.readOnly),
    isLoading: false,
    isPageBreakPreview: false,
    isWorkerBacked: true,
    lastExportWarning: "",
    locale: "en",
    moveSheet: (from: number, to: number) => {
      if (from === to || from < 0 || to < 0 || from >= tabs.length || to >= tabs.length) return false;
      const [movedTab] = tabs.splice(from, 1);
      const [movedSheet] = sheets.splice(from, 1);
      tabs.splice(to, 0, movedTab);
      sheets.splice(to, 0, movedSheet);
      if (activeIndex === from) activeIndex = to;
      else if (from < activeIndex && to >= activeIndex) activeIndex -= 1;
      else if (from > activeIndex && to <= activeIndex) activeIndex += 1;
      sync();
      return true;
    },
    openPrintPreview: noop,
    readOnly: Boolean(options.readOnly),
    removeActiveSheet: () => {
      if (sheets.length <= 1) return;
      tabs.splice(activeIndex, 1);
      sheets.splice(activeIndex, 1);
      activeIndex = Math.min(activeIndex, tabs.length - 1);
      sync();
    },
    renameSheet: (index: number, name: string) => {
      const target = sheets.find((entry) => entry.workbookSheetIndex === index);
      if (!target) return false;
      target.name = name;
      const matching = tabs.find((entry) => entry.workbookSheetIndex === index);
      if (matching) matching.name = name;
      sync();
      return true;
    },
    replaceInSheet: () => ({ replacedOccurrences: 0 }),
    revision: 1,
    selectedFormula: "",
    selectedRangeAddress: "A2",
    selectedValue: "Starting Customers",
    selection: null,
    setActiveSheetIndex: (index: number) => { activeIndex = index; sync(); },
    setActiveTabIndex: (index: number) => { activeIndex = index; sync(); },
    setPageBreakPreview: noop,
    setSheetVisibility: (workbookSheetIndex: number, visibility: "visible" | "hidden") => {
      const target = sheets.find((entry) => entry.workbookSheetIndex === workbookSheetIndex);
      if (!target) return false;
      target.visibility = visibility;
      const matching = tabs.find((entry) => entry.workbookSheetIndex === workbookSheetIndex);
      if (matching) matching.visibility = visibility;
      hiddenSheets = sheets
        .filter((entry) => entry.visibility === "hidden")
        .map((entry) => ({ name: entry.name, workbookSheetIndex: entry.workbookSheetIndex, visibility: "hidden" as const }));
      if (visibility === "hidden" && tabs[activeIndex]?.workbookSheetIndex === workbookSheetIndex) {
        activeIndex = Math.max(0, tabs.findIndex((entry) => entry.visibility !== "hidden"));
      }
      if (visibility === "visible") activeIndex = tabs.findIndex((entry) => entry.workbookSheetIndex === workbookSheetIndex);
      sync();
      return true;
    },
    setZoomScale: noop,
    sheets,
    tabs,
    zoomIn: noop,
    zoomOut: noop,
    zoomScale: 100,
    ...(options.readOnly ? {} : {}),
  } as unknown as XlsxViewerController);
  sync();
  return controller;
}

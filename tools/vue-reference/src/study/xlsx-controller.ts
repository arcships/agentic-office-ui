/**
 * Chrome-only controller for the XLSX editor study.
 *
 * The subject slice renders the production toolbar/ribbon/formula components,
 * not the grid. This controller supplies the public `XlsxViewerController`
 * values those components read, so the chrome state can be captured without
 * booting the spreadsheet engine. It is harness code, not a product path.
 */
import type {
  XlsxCellAddress,
  XlsxSheetData,
  XlsxViewerController,
  XlsxWorkbookTab,
} from "@arcships/xlsx-core";

const SHEETS = ["Assumptions", "P&L", "Notes"];

function sheet(name: string, workbookSheetIndex: number, bold: boolean, center: boolean): XlsxSheetData {
  return {
    colStyleIds: [],
    maxUsedCol: 3,
    maxUsedRow: 12,
    name,
    rowStyleIds: [0],
    styleById: [
      {
        ...(bold ? { font: { bold: true } } : {}),
        ...(center ? { alignment: { horizontal: "center" } } : {}),
      },
    ],
    visibleCols: [0, 1, 2, 3],
    visibleRows: [0, 1, 2, 3],
    workbookSheetIndex,
  } as unknown as XlsxSheetData;
}

function tabs(): XlsxWorkbookTab[] {
  return SHEETS.map((name, index) => ({
    id: `sheet-${index}`,
    kind: "sheet",
    name,
    sheetIndex: index,
    visibility: "visible",
    workbookSheetIndex: index,
  })) as unknown as XlsxWorkbookTab[];
}

export interface StudyState {
  bold?: boolean;
  center?: boolean;
}

export function createXlsxStudyController(state: StudyState = {}): XlsxViewerController {
  const workbookTabs = tabs();
  const sheets = SHEETS.map((name, index) => sheet(name, index, Boolean(state.bold), Boolean(state.center)));
  const activeCell: XlsxCellAddress = { col: 0, row: 1 };
  const noop = () => undefined;

  return {
    activeCell,
    activeCellAddress: "A2",
    activeSheet: sheets[0],
    activeSheetIndex: 0,
    activeTab: workbookTabs[0],
    activeTabIndex: 0,
    addSheet: noop,
    canDownload: true,
    canExport: true,
    canRedo: true,
    canUndo: true,
    canZoomIn: true,
    canZoomOut: true,
    clearSelection: noop,
    displayFileName: "xlsx-viewer.xlsx",
    download: noop,
    exportXlsx: noop,
    freezePanes: null,
    getActiveWorksheet: () => null,
    getSheetNameError: () => null,
    hiddenAutoFilterRows: [],
    hiddenSheets: [],
    isEditingLocked: false,
    isLoading: false,
    isPageBreakPreview: false,
    isWorkerBacked: true,
    lastExportWarning: "",
    locale: "en",
    moveSheet: () => true,
    openPrintPreview: noop,
    readOnly: false,
    removeActiveSheet: noop,
    renameSheet: () => true,
    replaceInSheet: () => ({ replacedOccurrences: 0 }),
    revision: 1,
    selectedFormula: "",
    selectedRangeAddress: "A2",
    selectedValue: "Starting Customers",
    selection: { start: activeCell, end: activeCell },
    setActiveSheetIndex: noop,
    setActiveTabIndex: noop,
    setPageBreakPreview: noop,
    setSheetVisibility: () => true,
    setZoomScale: noop,
    sheets,
    tabs: workbookTabs,
    zoomIn: noop,
    zoomOut: noop,
    zoomScale: 100,
  } as unknown as XlsxViewerController;
}

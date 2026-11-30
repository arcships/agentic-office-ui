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

function sheet(name: string, workbookSheetIndex: number): XlsxSheetData {
  return {
    colStyleIds: [],
    maxUsedCol: 3,
    maxUsedRow: 12,
    name,
    rowStyleIds: [0],
    styleById: [{}],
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

const EMPTY_CELL: XlsxCellAddress = { col: 4, row: 4 };
const CUSTOM_CELL: XlsxCellAddress = { col: 1, row: 1 };

export interface StudyState {
  noSelection?: boolean;
  emptyCell?: boolean;
  customNumberFormat?: boolean;
  mergePressed?: boolean;
  readOnly?: boolean;
}

export function createXlsxStudyController(state: StudyState = {}): XlsxViewerController {
  const workbookTabs = tabs();
  let sheets = SHEETS.map((name, index) => sheet(name, index));
  const noop = () => undefined;

  let activeCell: XlsxCellAddress | null = { col: 0, row: 1 };
  let activeCellAddress = "A2";
  let selectedValue = "Starting Customers";
  let selection: { start: XlsxCellAddress; end: XlsxCellAddress } | null = {
    start: activeCell,
    end: activeCell,
  };

  if (state.noSelection) {
    activeCell = null;
    activeCellAddress = "";
    selectedValue = "";
    selection = null;
  } else if (state.emptyCell) {
    activeCell = EMPTY_CELL;
    activeCellAddress = "E5";
    selectedValue = "";
    selection = { start: EMPTY_CELL, end: EMPTY_CELL };
  } else if (state.mergePressed) {
    activeCell = { col: 0, row: 0 };
    activeCellAddress = "A1";
    selectedValue = "Driver";
    selection = { start: activeCell, end: activeCell };
    sheets = sheets.map((entry, index) => index === 0
      ? {
          ...entry,
          mergedRegions: [{ start: { row: 0, col: 0 }, end: { row: 0, col: 1 } }],
          rowStyleIds: [0],
          styleById: [{ font: { name: "Calibri", size: 11 } }],
        } as unknown as XlsxSheetData
      : entry);
  } else if (state.customNumberFormat) {
    activeCell = CUSTOM_CELL;
    activeCellAddress = "B2";
    selectedValue = "120.0000";
    selection = { start: CUSTOM_CELL, end: CUSTOM_CELL };
    sheets = sheets.map((entry, index) => index === 0
      ? {
          ...entry,
          rowStyleIds: [0, 1],
          styleById: [
            { font: { name: "Calibri", size: 11 } },
            {
              font: { name: "Calibri", size: 11 },
              numberFormat: { formatType: "custom", formatString: "0.0000" },
            },
          ],
        } as unknown as XlsxSheetData
      : entry);
  }

  return {
    activeCell,
    activeCellAddress,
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
    definedNames: [],
    displayFileName: state.customNumberFormat ? "xlsx-editor-study.xlsx" : "xlsx-viewer.xlsx",
    download: noop,
    exportXlsx: noop,
    freezePanes: null,
    getActiveWorksheet: () => null,
    getSheetNameError: () => null,
    hiddenAutoFilterRows: [],
    hiddenSheets: [],
    isEditingLocked: Boolean(state.readOnly),
    isLoading: false,
    isPageBreakPreview: false,
    isWorkerBacked: true,
    lastExportWarning: "",
    locale: "en",
    moveSheet: () => true,
    openPrintPreview: noop,
    readOnly: Boolean(state.readOnly),
    removeActiveSheet: noop,
    renameSheet: () => true,
    replaceInSheet: () => ({ replacedOccurrences: 0 }),
    revision: 1,
    selectedFormula: "",
    selectedRangeAddress: activeCellAddress,
    selectedValue,
    selection,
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

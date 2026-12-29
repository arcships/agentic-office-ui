import {
  loadWorkbookChartAssets,
  setWorkbookAutoFilter,
  type Workbook,
  type XlsxAutoFilterRange,
  type XlsxCellRange,
  type XlsxTableSortDirection,
} from "@arcships/xlsx-core";
import type { XlsxAuthoringDomain } from "./authoring";
import type { XlsxAutoFilterDomain } from "./auto-filter";
import { decodeHtmlEntities } from "./formatting";
import { loadWorkbookImageAssets } from "./image-assets";
import { resolveCellFallbackStyle, type XlsxControllerContext } from "./internal";
import {
  cellAddressToA1,
  columnLabel,
  normalizeRange,
  rangeContainsCell,
  rangeToA1,
  resolveContiguousDataRange,
} from "./selection";
import { sortWorksheetRange } from "./sorting";
import { buildSheetList, buildVisibleSheetIndexMap } from "./workbook-state";

type Worksheet = ReturnType<Workbook["getSheet"]>;

function readCellText(worksheet: Worksheet, row: number, col: number): string {
  const formatted = worksheet.getFormattedValueAt(row, col);
  if (typeof formatted === "string" && formatted.trim().length > 0) {
    return decodeHtmlEntities(formatted).trim();
  }
  const handle = worksheet.getCellAt(row, col);
  try {
    const value = handle.toJs();
    if (value === null || value === undefined) {
      return "";
    }
    return String(value).trim();
  } finally {
    handle.free();
  }
}

function readCellNumber(worksheet: Worksheet, row: number, col: number): number | null {
  const calculated = worksheet.getCalculatedValueAt(row, col);
  try {
    if (calculated.is_number) {
      const n = calculated.asNumber();
      if (typeof n === "number" && Number.isFinite(n)) {
        return n;
      }
    }
    if (calculated.is_empty || calculated.is_boolean) {
      return null;
    }
  } finally {
    calculated.free();
  }

  const handle = worksheet.getCellAt(row, col);
  try {
    const raw = handle.toJs();
    if (typeof raw === "number" && Number.isFinite(raw)) {
      return raw;
    }
    if (typeof raw === "string") {
      const cleaned = raw.trim().replace(/[$,%\s]/g, "");
      if (cleaned.length > 0 && /^-?\d+(?:\.\d+)?$/.test(cleaned)) {
        const parsed = Number(cleaned);
        if (Number.isFinite(parsed)) {
          return parsed;
        }
      }
    }
  } finally {
    handle.free();
  }
  return null;
}

function rangesIntersect(left: XlsxCellRange, right: XlsxCellRange) {
  return left.start.row <= right.end.row
    && left.end.row >= right.start.row
    && left.start.col <= right.end.col
    && left.end.col >= right.start.col;
}

function detectHeaderRow(worksheet: Worksheet, range: XlsxCellRange, sortCol: number): boolean {
  if (range.end.row <= range.start.row) {
    return false;
  }

  let firstRowTextCount = 0;
  let firstRowNumberCount = 0;
  for (let col = range.start.col; col <= range.end.col; col += 1) {
    const text = readCellText(worksheet, range.start.row, col);
    if (!text) {
      continue;
    }
    if (readCellNumber(worksheet, range.start.row, col) !== null) {
      firstRowNumberCount += 1;
    } else {
      firstRowTextCount += 1;
    }
  }

  let bodyNumberCount = 0;
  const maxProbeRow = Math.min(range.end.row, range.start.row + 10);
  for (let row = range.start.row + 1; row <= maxProbeRow; row += 1) {
    for (let col = range.start.col; col <= range.end.col; col += 1) {
      if (readCellNumber(worksheet, row, col) !== null) {
        bodyNumberCount += 1;
        break;
      }
    }
    if (bodyNumberCount > 0) {
      break;
    }
  }

  if (firstRowTextCount > 0 && firstRowNumberCount === 0 && bodyNumberCount > 0) {
    return true;
  }

  // Also treat the top row as a header when the sort column itself has text
  // above a numeric value.
  const topSortText = readCellText(worksheet, range.start.row, sortCol);
  if (
    topSortText.length > 0
    && readCellNumber(worksheet, range.start.row, sortCol) === null
    && readCellNumber(worksheet, range.start.row + 1, sortCol) !== null
  ) {
    return true;
  }

  return false;
}

export interface XlsxDataOpsDeps {
  authoringDomain: XlsxAuthoringDomain;
  autoFilterDomain: XlsxAutoFilterDomain;
  sortTable: (tableName: string, columnIndex: number, direction: XlsxTableSortDirection) => void;
}

export function createDataOpsDomain(ctx: XlsxControllerContext, deps: XlsxDataOpsDeps) {
  function resolveActiveRangeForDataOp(
    worksheet: Worksheet,
    options?: { allowSheetFallback?: boolean }
  ): XlsxCellRange | null {
    const selection = ctx.selection.value ? normalizeRange(ctx.selection.value) : null;
    if (
      selection
      && (selection.start.row !== selection.end.row || selection.start.col !== selection.end.col)
    ) {
      return selection;
    }
    const sheet = ctx.activeSheet.value;
    const anchor = ctx.activeCell.value ?? selection?.start ?? null;
    if (anchor) {
      const block = resolveContiguousDataRange(worksheet, anchor, {
        maxCol: sheet?.maxUsedCol,
        maxRow: sheet?.maxUsedRow,
      });
      if (block) {
        return block;
      }
    }
    if (
      options?.allowSheetFallback
      && sheet
      && sheet.maxUsedRow >= sheet.minUsedRow
      && sheet.maxUsedCol >= sheet.minUsedCol
    ) {
      return {
        start: { row: sheet.minUsedRow, col: sheet.minUsedCol },
        end: { row: sheet.maxUsedRow, col: sheet.maxUsedCol },
      };
    }
    return null;
  }

  function sortActiveColumn(direction: XlsxTableSortDirection): boolean {
    if (direction !== "ascending" && direction !== "descending") {
      return false;
    }
    const workbook = ctx.workbook.value;
    const activeSheet = ctx.activeSheet.value;
    const worksheet = ctx.getActiveWorksheet();
    if (
      ctx.readOnly.value
      || ctx.isEditingLocked.value
      || !workbook
      || !activeSheet
      || !worksheet
    ) {
      return false;
    }
    const activeCell = ctx.activeCell.value ?? ctx.selection.value?.start ?? null;
    if (!activeCell) {
      return false;
    }

    // 1. Inside an AutoFilter range -> sort the AutoFilter directly.
    const autoFilter = deps.autoFilterDomain.autoFilterRanges.value.find((range) =>
      rangeContainsCell(range, activeCell)
    );
    if (autoFilter) {
      return deps.autoFilterDomain.sortAutoFilter(
        autoFilter.reference,
        activeCell.col - autoFilter.start.col,
        direction
      );
    }

    // 2. Inside a Table -> sort the Table directly.
    const table = deps.authoringDomain.getTableAtCell(activeCell);
    if (table) {
      const columnIndex = activeCell.col - table.start.col;
      if (columnIndex < 0 || columnIndex > table.end.col - table.start.col) {
        return false;
      }
      deps.sortTable(table.name, columnIndex, direction);
      return true;
    }

    // 3. Free range / contiguous non-empty block.
    const range = resolveActiveRangeForDataOp(worksheet);
    if (!range || range.end.row <= range.start.row) {
      return false;
    }
    const sortCol = Math.max(range.start.col, Math.min(range.end.col, activeCell.col));
    const hasHeader = detectHeaderRow(worksheet, range, sortCol);
    const dataStartRow = range.start.row + (hasHeader ? 1 : 0);
    if (dataStartRow > range.end.row) {
      return false;
    }

    const sortBody: XlsxCellRange = {
      start: { row: dataStartRow, col: range.start.col },
      end: { row: range.end.row, col: range.end.col },
    };
    if ((activeSheet.mergedRegions ?? []).some((region) => rangesIntersect(region, sortBody))) {
      return false;
    }

    const mutations = sortWorksheetRange(
      worksheet,
      {
        startRow: dataStartRow,
        endRow: range.end.row,
        startCol: range.start.col,
        endCol: range.end.col,
        sortCol,
      },
      direction,
      resolveCellFallbackStyle(activeSheet)
    );
    const rangeRef = rangeToA1(range);
    if (mutations === null) {
      ctx.sortState.value = {
        columnIndex: sortCol - range.start.col,
        direction,
        rangeReference: rangeRef,
        tableName: rangeRef,
      };
      return true;
    }

    ctx.recalculateWorkbookSafely(workbook);
    ctx.refreshWorkbookState(workbook);
    ctx.sortState.value = {
      columnIndex: sortCol - range.start.col,
      direction,
      rangeReference: rangeRef,
      tableName: rangeRef,
    };
    ctx.recordRangeEditHistory(mutations, ctx.selection.value, ctx.activeCell.value);
    return true;
  }

  function updateSheetAutoFilterRanges(nextRanges: XlsxAutoFilterRange[]) {
    const activeSheet = ctx.activeSheet.value;
    const assets = ctx.imageAssetsRef.value;
    if (!activeSheet) {
      return;
    }
    const workbookSheetIndex = activeSheet.workbookSheetIndex;
    const sheetState = assets?.sheetStatesByWorkbookSheetIndex[workbookSheetIndex];
    if (assets && sheetState) {
      assets.sheetStatesByWorkbookSheetIndex[workbookSheetIndex] = {
        ...sheetState,
        autoFilterRanges: nextRanges,
      };
    }
    ctx.sheets.value = ctx.sheets.value.map((sheet) =>
      sheet.workbookSheetIndex === workbookSheetIndex
        ? { ...sheet, autoFilterRanges: nextRanges }
        : sheet
    );
    ctx.revision.value = ctx.revision.value + 1;
  }

  function toggleSelectionAutoFilter(): boolean {
    if (!deps.authoringDomain.canAuthor()) {
      return false;
    }
    const activeSheet = ctx.activeSheet.value;
    const assets = ctx.imageAssetsRef.value;
    const worksheet = ctx.getActiveWorksheet();
    if (!activeSheet || !assets || !worksheet) {
      return false;
    }
    const workbookSheetIndex = activeSheet.workbookSheetIndex;
    const existingRanges = activeSheet.autoFilterRanges ?? [];
    const activeCell = ctx.activeCell.value ?? ctx.selection.value?.start ?? null;

    // If inside an existing worksheet AutoFilter, toggle it off.
    const existingWorksheetFilter = activeCell
      ? existingRanges.find(
          (range) => range.source === "worksheet" && rangeContainsCell(range, activeCell)
        )
      : null;
    if (existingWorksheetFilter) {
      ctx.recordHistoryBeforeMutation();
      deps.autoFilterDomain.clearAutoFilter(existingWorksheetFilter.reference);
      if (!setWorkbookAutoFilter(assets, workbookSheetIndex, null)) {
        return false;
      }
      updateSheetAutoFilterRanges(
        existingRanges.filter((range) => range.source !== "worksheet")
      );
      return true;
    }

    const targetRange = resolveActiveRangeForDataOp(worksheet);
    if (!targetRange) {
      return false;
    }

    ctx.recordHistoryBeforeMutation();
    if (!setWorkbookAutoFilter(assets, workbookSheetIndex, targetRange)) {
      return false;
    }
    const nextWorksheetFilter: XlsxAutoFilterRange = {
      columns: [],
      dataEndRow: targetRange.end.row,
      end: targetRange.end,
      headerRowCount: 1,
      reference: rangeToA1(targetRange),
      source: "worksheet",
      start: targetRange.start,
    };
    const nextRanges = [
      ...existingRanges.filter((range) => range.source !== "worksheet"),
      nextWorksheetFilter,
    ];
    updateSheetAutoFilterRanges(nextRanges);
    return true;
  }

  function createPivotSummarySheet(): boolean {
    const workbook = ctx.workbook.value;
    const activeSheet = ctx.activeSheet.value;
    const worksheet = ctx.getActiveWorksheet();
    if (
      ctx.readOnly.value
      || ctx.isEditingLocked.value
      || !workbook
      || !activeSheet
      || !worksheet
    ) {
      return false;
    }

    const range = resolveActiveRangeForDataOp(worksheet, { allowSheetFallback: true });
    if (
      !range
      || range.end.row <= range.start.row
      || range.end.col < range.start.col
    ) {
      return false;
    }

    const colCount = range.end.col - range.start.col + 1;
    const headers: string[] = [];
    for (let offset = 0; offset < colCount; offset += 1) {
      const text = readCellText(worksheet, range.start.row, range.start.col + offset);
      headers.push(text || `Column ${offset + 1}`);
    }

    // Identify numeric value columns among columns 1..colCount-1.
    const valueColOffsets: number[] = [];
    for (let offset = 1; offset < colCount; offset += 1) {
      let hasNumber = false;
      for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
        if (readCellNumber(worksheet, row, range.start.col + offset) !== null) {
          hasNumber = true;
          break;
        }
      }
      if (hasNumber) {
        valueColOffsets.push(offset);
      }
    }

    type PivotBucket = {
      count: number;
      label: string;
      sums: number[];
    };
    const buckets = new Map<string, PivotBucket>();
    for (let row = range.start.row + 1; row <= range.end.row; row += 1) {
      const rawLabel = readCellText(worksheet, row, range.start.col);
      const label = rawLabel || "(Blank)";
      let bucket = buckets.get(label);
      if (!bucket) {
        bucket = {
          count: 0,
          label,
          sums: valueColOffsets.map(() => 0),
        };
        buckets.set(label, bucket);
      }
      bucket.count += 1;
      for (let i = 0; i < valueColOffsets.length; i += 1) {
        const value = readCellNumber(worksheet, row, range.start.col + valueColOffsets[i]);
        if (value !== null) {
          bucket.sums[i] += value;
        }
      }
    }

    if (buckets.size === 0) {
      return false;
    }

    ctx.recordHistoryBeforeMutation();

    const baseName = "Pivot Summary";
    let candidate = baseName;
    let counter = 2;
    while (workbook.sheetIndex(candidate) !== undefined) {
      candidate = `${baseName} ${counter}`;
      counter += 1;
    }

    workbook.addSheet(candidate);
    const pivotSheetIndex = workbook.sheetIndex(candidate);
    if (pivotSheetIndex === undefined) {
      return false;
    }

    const pivotSheet = workbook.getSheet(pivotSheetIndex);
    try {
      const outputHeaders = [
        headers[0],
        "Count",
        ...valueColOffsets.map((offset) => `Sum of ${headers[offset]}`),
      ];

      const headerStyle = {
        border: {
          bottom: { color: { colorType: "rgb", hex: "94A3B8" }, style: "thin" },
        },
        fill: { color: { colorType: "rgb", hex: "E2E8F0" }, fillType: "solid" },
        font: { bold: true, color: { colorType: "rgb", hex: "0F172A" } },
      };

      const totalStyle = {
        border: {
          top: { color: { colorType: "rgb", hex: "94A3B8" }, style: "thin" },
        },
        fill: { color: { colorType: "rgb", hex: "F1F5F9" }, fillType: "solid" },
        font: { bold: true },
      };

      for (let col = 0; col < outputHeaders.length; col += 1) {
        pivotSheet.setCell(cellAddressToA1({ row: 0, col }), outputHeaders[col]);
        pivotSheet.setCellStyleAt(0, col, headerStyle);
        pivotSheet.setColumnWidth(col, col === 0 ? 22 : 16);
      }

      let rowIndex = 1;
      for (const bucket of buckets.values()) {
        pivotSheet.setCell(cellAddressToA1({ row: rowIndex, col: 0 }), bucket.label);
        pivotSheet.setCell(cellAddressToA1({ row: rowIndex, col: 1 }), bucket.count);
        for (let i = 0; i < valueColOffsets.length; i += 1) {
          pivotSheet.setCell(cellAddressToA1({ row: rowIndex, col: 2 + i }), bucket.sums[i]);
        }
        rowIndex += 1;
      }

      const lastDataRowNumber = rowIndex; // 1-based Excel row number of the last grouped row
      pivotSheet.setCell(cellAddressToA1({ row: rowIndex, col: 0 }), "Grand Total");
      pivotSheet.setCellStyleAt(rowIndex, 0, totalStyle);
      for (let col = 1; col < outputHeaders.length; col += 1) {
        const colLetter = columnLabel(col);
        pivotSheet.setFormula(
          cellAddressToA1({ row: rowIndex, col }),
          `=SUM(${colLetter}2:${colLetter}${lastDataRowNumber})`
        );
        pivotSheet.setCellStyleAt(rowIndex, col, totalStyle);
      }
    } finally {
      pivotSheet.free();
    }

    ctx.recalculateWorkbookSafely(workbook);

    const savedBytes = ctx.createSavedWorkbookBytes(workbook);
    const nextImageAssets = loadWorkbookImageAssets(savedBytes, workbook);
    ctx.setImageAssets(nextImageAssets);
    const nextSheets = buildSheetList(
      workbook,
      nextImageAssets.sheetStatesByWorkbookSheetIndex,
      nextImageAssets.themePalette,
      nextImageAssets.styleById,
      nextImageAssets.namedCellStyleByName,
      nextImageAssets.tableStyleByName,
      ctx.showHiddenSheets
    );
    ctx.sheets.value = nextSheets;
    ctx.setChartAssets(
      loadWorkbookChartAssets(
        workbook,
        nextImageAssets,
        buildVisibleSheetIndexMap(nextSheets),
        ctx.showHiddenSheets
      )
    );
    const visibleIndex = nextSheets.findIndex((sheet) => sheet.name === candidate);
    ctx.switchToSheet(visibleIndex >= 0 ? visibleIndex : 0);
    ctx.revision.value = ctx.revision.value + 1;
    return true;
  }

  return {
    createPivotSummarySheet,
    sortActiveColumn,
    toggleSelectionAutoFilter,
  };
}

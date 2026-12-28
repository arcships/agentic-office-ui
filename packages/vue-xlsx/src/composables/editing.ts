import type { Workbook } from "@arcships/xlsx-core";
import type {
  XlsxBorderPresetInput,
  XlsxCellAddress,
  XlsxCellNumberFormatInput,
  XlsxCellRange,
  XlsxCellStyleInput,
  XlsxSheetNameIssue
} from "@arcships/xlsx-core";
import {
  extrapolateLinearFillValue,
  resolveLinearFillStep,
} from "../components/grid-fill-handle";
import {
  applyWorkbookSheetRename,
  loadWorkbookChartAssets,
  resolveWorksheetMergedRegions,
  validateWorksheetName
} from "@arcships/xlsx-core";
import { officeMessagesEn } from "@arcships/office-interaction";
import { cellAddressToA1, normalizeRange, rangeContainsCell, rangeToA1 } from "./selection";
import { shiftFormulaReferences } from "./formula-references";
import { buildSelectionBorderPlan, resolveBorderEdge } from "./border-presets";
import { commitWorkbookRebuild, rebuildWorkbookFromBytes } from "./workbook-rebuild";
import {
  applyCellMutationState,
  cloneCellStyle,
  coerceUserEnteredValue,
  normalizeCellValue,
  pushHistoryEntry,
  type CellMutationState,
  type HistoryEntry
} from "./internal";
import { buildSheetList, buildVisibleSheetIndexMap } from "./workbook-state";
import { loadWorkbookImageAssets } from "./image-assets";
import { canonicalizeFormula, resolveCellInput, resolveFormulaNumberFormat } from "./cell-input";
import { resolveEffectiveCellNumberFormat } from "./formatting";
import type { XlsxControllerContext } from "./internal";

export { applyCellMutationState, cloneCellStyle, coerceUserEnteredValue, normalizeCellValue, pushHistoryEntry };
export type { CellMutationState, HistoryEntry };

export function createEditingDomain(ctx: XlsxControllerContext) {
  function selectCell(cell: XlsxCellAddress, options?: { extend?: boolean }) {
    ctx.selectedChartId.value = null;
    ctx.selectedChartElement.value = null;
    ctx.selectedImageId.value = null;
    ctx.activeCell.value = cell;
    if (options?.extend && ctx.selectionAnchorRef.value) {
      ctx.selection.value = normalizeRange({ start: ctx.selectionAnchorRef.value, end: cell });
      return;
    }

    ctx.selectionAnchorRef.value = cell;
    ctx.selection.value = { start: cell, end: cell };
  }

  function selectRange(range: XlsxCellRange) {
    const normalized = normalizeRange(range);
    ctx.selectedChartId.value = null;
    ctx.selectedChartElement.value = null;
    ctx.selectedImageId.value = null;
    ctx.selectionAnchorRef.value = normalized.start;
    ctx.activeCell.value = normalized.end;
    ctx.selection.value = normalized;
  }

  function clearSelection() {
    ctx.selectionAnchorRef.value = null;
    ctx.activeCell.value = null;
    ctx.selection.value = null;
    ctx.selectedChartId.value = null;
    ctx.selectedChartElement.value = null;
    ctx.selectedImageId.value = null;
  }

  let editRequestToken = 0;

  /**
   * Asks the grid to open its inline editor on a cell.
   *
   * The request is data, not a callback, so the grid can be mounted later (or
   * replaced) and still pick the edit up. The token makes a second request for
   * the same cell observable.
   */
  function editCell(cell?: XlsxCellAddress | null) {
    const target = cell ?? ctx.activeCell.value;
    if (!target || ctx.isEditingLocked.value) {
      return false;
    }
    if (cell) {
      selectCell(target);
    }
    editRequestToken += 1;
    ctx.editRequestRef.value = { cell: target, token: editRequestToken };
    return true;
  }

  function clearSelectedCells() {
    const worksheet = ctx.getActiveWorksheet();
    const targetRange = ctx.selection.value ?? (ctx.activeCell.value ? { start: ctx.activeCell.value, end: ctx.activeCell.value } : null);
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value || !targetRange) {
      return;
    }

    const normalized = normalizeRange(targetRange);
    const mutations: import("./internal").RangeCellMutation[] = [];
    for (let row = normalized.start.row; row <= normalized.end.row; row += 1) {
      for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
        if (worksheet.isMergedSecondary(row, col)) {
          continue;
        }

        const cell = { row, col };
        const before = ctx.captureCellMutationState(cell);
        if (!before) {
          continue;
        }

        worksheet.setCell(cellAddressToA1({ row, col }), "");
        const after = ctx.captureCellMutationState(cell);
        if (!after) {
          continue;
        }
        mutations.push({
          after,
          before,
          cell
        });
      }
    }

    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.recordRangeEditHistory(mutations, normalized, ctx.activeCell.value ?? normalized.start);
  }

  /**
   * Resolves and writes one user entry, validation included.
   *
   * The write is history-free and does not recalculate, so callers can record
   * one entry per cell (`setCellValue`) or one entry for a whole range
   * (`commitSelectionInput`) and recalculate once at the end.
   *
   * @returns `true` when the entry was accepted and written.
   */
  function writeCellValue(cell: XlsxCellAddress, value: string) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return false;
    }

    const validationCheck = ctx.checkCellValue(cell, value);
    ctx.setValidationFeedback(validationCheck.feedback);
    if (!validationCheck.accepted) {
      return false;
    }

    const input = resolveCellInput(value, {
      date1904: worksheet.date1904 === true,
      locale: ctx.locale.value,
      numberFormat: resolveEffectiveCellNumberFormat(
        worksheet.getCellStyleAt(cell.row, cell.col),
        ctx.activeSheet.value,
        cell.row,
        cell.col
      )
    });
    const address = cellAddressToA1(cell);
    if (input.kind === "formula") {
      worksheet.setFormula(address, input.formula);
    } else {
      worksheet.setCell(address, input.value);
    }
    if (input.numberFormat) {
      worksheet.setCellStyleAt(cell.row, cell.col, { numberFormat: input.numberFormat });
    }
    return true;
  }

  function setCellValue(cell: XlsxCellAddress, value: string) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return;
    }

    const before = ctx.captureCellMutationState(cell);
    if (!before) {
      return;
    }

    if (!writeCellValue(cell, value)) {
      return;
    }

    const after = ctx.captureCellMutationState(cell);
    if (!after) {
      return;
    }
    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.recordCellEditHistory(cell, before, after);
  }

  /**
   * Writes one entry into every cell of the selection as a single undo step.
   *
   * This is Excel's fill: with a multi-cell selection active, a confirmed
   * entry lands in the whole range instead of only the active cell. Input
   * follows `commitCellInput`'s rules and formulas are copied verbatim, so a
   * filled `=A1` keeps pointing at A1 instead of shifting per cell.
   *
   * @returns How many cells were written.
   */
  function commitSelectionInput(input: string) {
    const worksheet = ctx.getActiveWorksheet();
    const range = ctx.selection.value;
    const active = ctx.activeCell.value;
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value || !range || !active) {
      return 0;
    }

    const text = input ?? "";
    const normalized = normalizeRange(range);
    const mutations: import("./internal").RangeCellMutation[] = [];
    for (let row = normalized.start.row; row <= normalized.end.row; row += 1) {
      for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
        if (worksheet.isMergedSecondary(row, col)) {
          continue;
        }

        const cell = { row, col };
        const before = ctx.captureCellMutationState(cell);
        if (!before) {
          continue;
        }
        if (!writeCellValue(cell, text)) {
          continue;
        }
        const after = ctx.captureCellMutationState(cell);
        if (!after) {
          continue;
        }
        mutations.push({
          after,
          before,
          cell
        });
      }
    }

    if (mutations.length === 0) {
      return 0;
    }
    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.recordRangeEditHistory(mutations, normalized, active);
    return mutations.length;
  }

  function setCellFormula(cell: XlsxCellAddress, formula: string) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return;
    }

    const before = ctx.captureCellMutationState(cell);
    if (!before) {
      return;
    }

    const trimmedFormula = canonicalizeFormula(formula);
    if (!trimmedFormula) {
      worksheet.setCell(cellAddressToA1(cell), "");
    } else {
      worksheet.setFormula(cellAddressToA1(cell), trimmedFormula);
      const numberFormat = resolveFormulaNumberFormat(
        trimmedFormula,
        resolveEffectiveCellNumberFormat(
          worksheet.getCellStyleAt(cell.row, cell.col),
          ctx.activeSheet.value,
          cell.row,
          cell.col
        ),
        ctx.locale.value
      );
      if (numberFormat) {
        worksheet.setCellStyleAt(cell.row, cell.col, { numberFormat });
      }
    }
    const after = ctx.captureCellMutationState(cell);
    if (!after) {
      return;
    }
    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.recordCellEditHistory(cell, before, after);
  }

  function readCellRawValue(cell: XlsxCellAddress) {
    const worksheet = ctx.getActiveWorksheet();
    if (!worksheet) {
      return null;
    }

    const cellValue = worksheet.getCellAt(cell.row, cell.col);
    try {
      return normalizeCellValue(cellValue.toJs());
    } finally {
      cellValue.free();
    }
  }

  /**
   * Commits user-entered text as either a formula or a value.
   *
   * Inline editing and the formula bar both feed raw user text in here, so a
   * cell that holds `=SUM(A1:B1)` keeps its formula unless the user actually
   * types a value. Text that already matches the cell's formula or coerced
   * value is dropped without touching the workbook or the undo history.
   */
  function commitCellInput(cell: XlsxCellAddress, input: string) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return false;
    }

    const text = input ?? "";
    const trimmedText = text.trim();
    if (trimmedText.length > 1 && trimmedText.startsWith("=")) {
      if ((worksheet.getFormulaAt(cell.row, cell.col) ?? "") === trimmedText) {
        return false;
      }

      setCellFormula(cell, trimmedText);
      return true;
    }

    const resolved = resolveCellInput(text, {
      date1904: worksheet.date1904 === true,
      locale: ctx.locale.value,
      numberFormat: resolveEffectiveCellNumberFormat(
        worksheet.getCellStyleAt(cell.row, cell.col),
        ctx.activeSheet.value,
        cell.row,
        cell.col
      )
    });
    if (resolved.kind === "value" && Object.is(resolved.value, readCellRawValue(cell))) {
      return false;
    }

    setCellValue(cell, text);
    return true;
  }

  function setCellStyle(cell: XlsxCellAddress, style: XlsxCellStyleInput) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return;
    }

    const before = ctx.captureCellMutationState(cell);
    if (!before) {
      return;
    }

    worksheet.setCellStyleAt(cell.row, cell.col, style);
    const after = ctx.captureCellMutationState(cell);
    if (!after) {
      return;
    }

    ctx.refreshWorkbookState(ctx.workbook.value);
    ctx.recordCellEditHistory(cell, before, after);
  }

  function setSelectedCellValue(value: string) {
    if (!ctx.activeCell.value) {
      return;
    }

    setCellValue(ctx.activeCell.value, value);
  }

  function setSelectedCellFormula(formula: string) {
    if (!ctx.activeCell.value) {
      return;
    }

    setCellFormula(ctx.activeCell.value, formula);
  }

  function setSelectedFormula(formula: string) {
    const selectedFormulaTarget = ctx.selectedFormulaTarget.value;
    if (selectedFormulaTarget?.kind === "chartSeries") {
      return ctx.setChartSeriesFormula(selectedFormulaTarget.chartId, selectedFormulaTarget.seriesIndex, formula);
    }

    if (!ctx.activeCell.value) {
      return false;
    }

    return commitCellInput(ctx.activeCell.value, formula);
  }

  function setSelectedCellStyle(style: XlsxCellStyleInput) {
    if (!ctx.activeCell.value) {
      return;
    }

    setCellStyle(ctx.activeCell.value, style);
  }

  /**
   * Applies one style patch to every cell of a range as a single undo step.
   *
   * @returns How many cells changed; 0 when the sheet is locked or the range
   *   holds no readable cell state.
   */
  function applyRangeStylePatch(range: XlsxCellRange, style: XlsxCellStyleInput) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return 0;
    }

    const normalized = normalizeRange(range);
    const beforeStates: Array<{ before: CellMutationState; cell: XlsxCellAddress }> = [];
    for (let row = normalized.start.row; row <= normalized.end.row; row += 1) {
      for (let col = normalized.start.col; col <= normalized.end.col; col += 1) {
        const cell = { row, col };
        const before = ctx.captureCellMutationState(cell);
        if (!before) {
          continue;
        }
        beforeStates.push({
          before,
          cell
        });
      }
    }

    if (beforeStates.length === 0) {
      return 0;
    }

    worksheet.setRangeStyle(rangeToA1(normalized), style);
    const mutations: import("./internal").RangeCellMutation[] = [];
    for (const mutation of beforeStates) {
      const after = ctx.captureCellMutationState(mutation.cell);
      if (!after) {
        continue;
      }
      mutations.push({
        after,
        before: mutation.before,
        cell: mutation.cell
      });
    }

    ctx.refreshWorkbookState(ctx.workbook.value);
    ctx.recordRangeEditHistory(mutations, ctx.selection.value, ctx.activeCell.value);
    return mutations.length;
  }

  function setRangeStyle(range: XlsxCellRange, style: XlsxCellStyleInput) {
    applyRangeStylePatch(range, style);
  }

  /**
   * Copies the engine's merge list into the parsed sheet state, which is what
   * the overlays and the structure commands read. The engine owns the actual
   * geometry; the state only mirrors it.
   */
  function syncMergedRegions(worksheet: ReturnType<Workbook["getSheet"]>) {
    const workbookSheetIndex = ctx.activeSheet.value?.workbookSheetIndex ?? -1;
    const assets = ctx.imageAssetsRef.value;
    if (workbookSheetIndex < 0 || !assets) {
      return;
    }
    const state = assets.sheetStatesByWorkbookSheetIndex[workbookSheetIndex];
    if (!state) {
      return;
    }
    assets.sheetStatesByWorkbookSheetIndex[workbookSheetIndex] = {
      ...state,
      mergedRegions: resolveWorksheetMergedRegions(worksheet)
    };
  }

  /**
   * Applies one number format to the selection as a single undo step.
   *
   * @returns `true` when at least one cell changed.
   */
  function setSelectionNumberFormat(format: XlsxCellNumberFormatInput) {
    const targetRange = ctx.selection.value
      ?? (ctx.activeCell.value ? { start: ctx.activeCell.value, end: ctx.activeCell.value } : null);
    if (!targetRange) {
      return false;
    }
    return applyRangeStylePatch(normalizeRange(targetRange), { numberFormat: format }) > 0;
  }

  /**
   * Draws a border preset on the selection as one undo step.
   *
   * Uniform presets go through the engine's range call; `outside` needs one
   * patch per perimeter cell so the inside of the range keeps its borders.
   */
  function setSelectionBorders(input?: XlsxBorderPresetInput) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value) {
      return false;
    }

    const targetRange = ctx.selection.value
      ?? (ctx.activeCell.value ? { start: ctx.activeCell.value, end: ctx.activeCell.value } : null);
    if (!targetRange) {
      return false;
    }

    const normalized = normalizeRange(targetRange);
    const plan = buildSelectionBorderPlan(input?.preset ?? "all", normalized, resolveBorderEdge(input));
    if (plan.kind === "range") {
      return applyRangeStylePatch(normalized, plan.style) > 0;
    }

    const mutations: import("./internal").RangeCellMutation[] = [];
    for (const patch of plan.patches) {
      const before = ctx.captureCellMutationState(patch.cell);
      if (!before) {
        continue;
      }
      worksheet.setCellStyleAt(patch.cell.row, patch.cell.col, patch.style);
      const after = ctx.captureCellMutationState(patch.cell);
      if (!after) {
        continue;
      }
      mutations.push({
        after,
        before,
        cell: patch.cell
      });
    }

    if (mutations.length === 0) {
      return false;
    }

    ctx.refreshWorkbookState(ctx.workbook.value);
    ctx.recordRangeEditHistory(mutations, ctx.selection.value ?? normalized, ctx.activeCell.value);
    return true;
  }

  function fillSelection(targetRange: XlsxCellRange) {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value || !ctx.selection.value) {
      return;
    }

    const beforeSnapshot = {
      activeCell: ctx.activeCell.value,
      selection: ctx.selection.value
    };
    const sourceRange = normalizeRange(ctx.selection.value);
    const nextRange = normalizeRange(targetRange);
    const sourceHeight = sourceRange.end.row - sourceRange.start.row + 1;
    const sourceWidth = sourceRange.end.col - sourceRange.start.col + 1;

    if (sourceHeight <= 0 || sourceWidth <= 0) {
      return;
    }

    const fillVerticalOnly = nextRange.start.col === sourceRange.start.col
      && nextRange.end.col === sourceRange.end.col
      && (nextRange.start.row < sourceRange.start.row || nextRange.end.row > sourceRange.end.row);
    const fillHorizontalOnly = nextRange.start.row === sourceRange.start.row
      && nextRange.end.row === sourceRange.end.row
      && (nextRange.start.col < sourceRange.start.col || nextRange.end.col > sourceRange.end.col);

    const readRawValue = (row: number, col: number): unknown => {
      if (worksheet.getFormulaAt(row, col)) return null;
      const cellVal = worksheet.getCellAt(row, col);
      try {
        return cellVal.toJs();
      } finally {
        cellVal.free();
      }
    };

    const columnLinearSeries = new Map<number, { base: number; step: number }>();
    if (fillVerticalOnly && sourceHeight >= 2) {
      for (let col = sourceRange.start.col; col <= sourceRange.end.col; col += 1) {
        const values = Array.from({ length: sourceHeight }, (_, i) => readRawValue(sourceRange.start.row + i, col));
        const step = resolveLinearFillStep(values);
        if (step !== null) {
          columnLinearSeries.set(col, { base: values[0] as number, step });
        }
      }
    }

    const rowLinearSeries = new Map<number, { base: number; step: number }>();
    if (fillHorizontalOnly && sourceWidth >= 2) {
      for (let row = sourceRange.start.row; row <= sourceRange.end.row; row += 1) {
        const values = Array.from({ length: sourceWidth }, (_, i) => readRawValue(row, sourceRange.start.col + i));
        const step = resolveLinearFillStep(values);
        if (step !== null) {
          rowLinearSeries.set(row, { base: values[0] as number, step });
        }
      }
    }

    const mutations: import("./internal").RangeCellMutation[] = [];
    for (let row = nextRange.start.row; row <= nextRange.end.row; row += 1) {
      for (let col = nextRange.start.col; col <= nextRange.end.col; col += 1) {
        if (rangeContainsCell(sourceRange, { row, col })) {
          continue;
        }

        const targetCell = { row, col };
        const before = ctx.captureCellMutationState(targetCell);
        if (!before) {
          continue;
        }

        const colSeries = columnLinearSeries.get(col);
        const rowSeries = rowLinearSeries.get(row);
        const sourceRow = sourceRange.start.row + ((row - sourceRange.start.row) % sourceHeight + sourceHeight) % sourceHeight;
        const sourceCol = sourceRange.start.col + ((col - sourceRange.start.col) % sourceWidth + sourceWidth) % sourceWidth;
        const sourceFormula = worksheet.getFormulaAt(sourceRow, sourceCol);
        const sourceStyle = cloneCellStyle(worksheet.getCellStyleAt(sourceRow, sourceCol));

        if (colSeries) {
          worksheet.setCell(
            cellAddressToA1(targetCell),
            extrapolateLinearFillValue(colSeries.base, colSeries.step, row - sourceRange.start.row),
          );
        } else if (rowSeries) {
          worksheet.setCell(
            cellAddressToA1(targetCell),
            extrapolateLinearFillValue(rowSeries.base, rowSeries.step, col - sourceRange.start.col),
          );
        } else if (sourceFormula) {
          // Fill tiles the source range, so each copy shifts its relative
          // references by the distance from the cell it was copied from.
          worksheet.setFormula(
            cellAddressToA1(targetCell),
            shiftFormulaReferences(sourceFormula, row - sourceRow, col - sourceCol)
          );
        } else {
          const sourceCellValue = worksheet.getCellAt(sourceRow, sourceCol);
          try {
            worksheet.setCell(
              cellAddressToA1(targetCell),
              normalizeCellValue(sourceCellValue.toJs())
            );
          } finally {
            sourceCellValue.free();
          }
        }

        if (sourceStyle && typeof sourceStyle === "object") {
          worksheet.setCellStyleAt(targetCell.row, targetCell.col, sourceStyle);
        }

        const after = ctx.captureCellMutationState(targetCell);
        if (!after) {
          continue;
        }
        mutations.push({
          after,
          before,
          cell: targetCell
        });
      }
    }

    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.selection.value = nextRange;
    ctx.activeCell.value = nextRange.end;
    ctx.selectionAnchorRef.value = nextRange.start;
    ctx.recordRangeEditHistory(mutations, nextRange, nextRange.end, beforeSnapshot);
  }

  function mergeSelection() {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.selection.value || !ctx.workbook.value) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    worksheet.mergeCells(rangeToA1(ctx.selection.value));
    syncMergedRegions(worksheet);
    ctx.refreshWorkbookState(ctx.workbook.value);
  }

  /**
   * Merges the selection and centres its text both ways.
   *
   * The merge and the alignment share one snapshot entry, so a single undo
   * restores the sheet. A one-cell selection is only centred, because Excel
   * never writes a one-cell merge region.
   */
  function mergeAndCenterSelection() {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.selection.value || !ctx.workbook.value) {
      return;
    }

    const normalized = normalizeRange(ctx.selection.value);
    ctx.recordHistoryBeforeMutation();
    if (normalized.start.row !== normalized.end.row || normalized.start.col !== normalized.end.col) {
      worksheet.mergeCells(rangeToA1(normalized));
    }
    worksheet.setRangeStyle(rangeToA1(normalized), {
      alignment: { horizontal: "center", vertical: "center" }
    });
    syncMergedRegions(worksheet);
    ctx.refreshWorkbookState(ctx.workbook.value);
  }

  function unmergeSelection() {
    const worksheet = ctx.getActiveWorksheet();
    if (ctx.isEditingLocked.value || !worksheet || !ctx.selection.value || !ctx.workbook.value) {
      return;
    }

    // The engine only removes a merge whose range matches the argument exactly,
    // and clicking a merged cell selects its anchor cell alone (`A7`), so
    // `unmergeCells("A7")` was a silent no-op. Unmerge every merge the selection
    // touches, by its own range, and leave the former region selected so the
    // same multi-cell selection can merge again.
    const selection = normalizeRange(ctx.selection.value);
    const merges = (ctx.activeSheet.value?.mergedRegions ?? resolveWorksheetMergedRegions(worksheet))
      .filter((region) => region.start.row <= selection.end.row
        && region.end.row >= selection.start.row
        && region.start.col <= selection.end.col
        && region.end.col >= selection.start.col);
    if (merges.length === 0) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    for (const region of merges) {
      worksheet.unmergeCells(rangeToA1(region));
    }
    syncMergedRegions(worksheet);
    ctx.refreshWorkbookState(ctx.workbook.value);
    const start = {
      row: Math.min(...merges.map((region) => region.start.row)),
      col: Math.min(...merges.map((region) => region.start.col)),
    };
    const end = {
      row: Math.max(...merges.map((region) => region.end.row)),
      col: Math.max(...merges.map((region) => region.end.col)),
    };
    ctx.selectionAnchorRef.value = start;
    ctx.activeCell.value = start;
    ctx.selection.value = { start, end };
  }

  function addSheet(name?: string) {
    if (ctx.readOnly.value || !ctx.workbook.value) {
      return;
    }

    const explicitName = name?.trim();
    const baseName = explicitName || officeMessagesEn.xlsx.sheetTabs.defaultName;
    if (/[\\/:*?\[\]]/.test(baseName)) {
      throw new Error(officeMessagesEn.xlsx.diagnostics.sheetNameInvalid);
    }

    ctx.recordHistoryBeforeMutation();
    let candidate = explicitName
      ? baseName
      : `${baseName} ${ctx.workbook.value.sheetCount + 1}`;
    let counter = explicitName ? 2 : ctx.workbook.value.sheetCount + 2;
    while (ctx.workbook.value.sheetIndex(candidate) !== undefined) {
      candidate = `${baseName} ${counter}`;
      counter += 1;
    }

    ctx.workbook.value.addSheet(candidate);
    // Re-materialize the package so the new worksheet part, its relationships
    // and its empty drawing slot exist in the authoring archive. Without this
    // a drawing copied onto the new sheet has no sheet part to attach to.
    const savedBytes = ctx.createSavedWorkbookBytes(ctx.workbook.value);
    const nextImageAssets = loadWorkbookImageAssets(savedBytes, ctx.workbook.value);
    ctx.setImageAssets(nextImageAssets);
    const nextSheets = buildSheetList(
      ctx.workbook.value,
      nextImageAssets.sheetStatesByWorkbookSheetIndex,
      nextImageAssets.themePalette,
      nextImageAssets.styleById,
      nextImageAssets.namedCellStyleByName,
      nextImageAssets.tableStyleByName,
      ctx.showHiddenSheets
    );
    ctx.sheets.value = nextSheets;
    ctx.setChartAssets(loadWorkbookChartAssets(
      ctx.workbook.value,
      nextImageAssets,
      buildVisibleSheetIndexMap(nextSheets),
      ctx.showHiddenSheets
    ));
    const nextIndex = nextSheets.findIndex((sheet) => sheet.name === candidate);
    ctx.switchToSheet(nextIndex >= 0 ? nextIndex : 0);
    ctx.revision.value = ctx.revision.value + 1;
  }

  function removeActiveSheet() {
    const activeSheetData = ctx.activeSheet.value;
    if (ctx.isEditingLocked.value || !ctx.workbook.value || !activeSheetData || ctx.sheets.value.length <= 1) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    const removedVisibleIndex = ctx.sheets.value.findIndex(
      (sheet) => sheet.workbookSheetIndex === activeSheetData.workbookSheetIndex
    );
    ctx.workbook.value.removeSheet(activeSheetData.workbookSheetIndex);
    ctx.sheetOriginsRef.value = ctx.sheetOriginsRef.value.filter((_, index) => index !== activeSheetData.workbookSheetIndex);
    ctx.imagesByWorkbookSheetIndex.value = ctx.imagesByWorkbookSheetIndex.value.filter((_, index) => index !== activeSheetData.workbookSheetIndex);
    ctx.shapesByWorkbookSheetIndex.value = ctx.shapesByWorkbookSheetIndex.value.filter((_, index) => index !== activeSheetData.workbookSheetIndex);
    if (ctx.imageAssetsRef.value) {
      ctx.imageAssetsRef.value.sheetStatesByWorkbookSheetIndex = ctx.imageAssetsRef.value.sheetStatesByWorkbookSheetIndex.filter(
        (_, index) => index !== activeSheetData.workbookSheetIndex
      );
    }
    const nextSheets = buildSheetList(
      ctx.workbook.value,
      ctx.imageAssetsRef.value?.sheetStatesByWorkbookSheetIndex,
      ctx.imageAssetsRef.value?.themePalette,
      ctx.imageAssetsRef.value?.styleById,
      ctx.imageAssetsRef.value?.namedCellStyleByName,
      ctx.imageAssetsRef.value?.tableStyleByName,
      ctx.showHiddenSheets
    );
    ctx.sheets.value = nextSheets;
    if (ctx.imageAssetsRef.value) {
      ctx.setChartAssets(loadWorkbookChartAssets(ctx.workbook.value, ctx.imageAssetsRef.value, buildVisibleSheetIndexMap(nextSheets), ctx.showHiddenSheets));
    }
    // The removed sheet's selection must not follow us onto its successor, and
    // the successor has to own both the tab and the sheet index: deleting a
    // middle sheet keeps the tab index but shifts which sheet it points at.
    clearSelection();
    const nextIndex = Math.max(
      0,
      Math.min(removedVisibleIndex >= 0 ? removedVisibleIndex : ctx.activeSheetIndex.value, nextSheets.length - 1)
    );
    ctx.switchToSheet(nextIndex);
    ctx.revision.value = ctx.revision.value + 1;
  }

  function takenSheetNames(workbook: Workbook, ignoredWorkbookSheetIndex: number) {
    const names = workbook.sheetNames.filter((_, index) => index !== ignoredWorkbookSheetIndex);
    for (const chartsheet of ctx.chartsheets.value) {
      if (chartsheet.name) names.push(chartsheet.name);
    }
    return names;
  }

  /**
   * Explains why a worksheet name would be rejected before anything changes.
   *
   * The sheet at `index` is left out of the uniqueness check so Excel's
   * case-only rename (`Sheet1` → `SHEET1`) stays possible.
   */
  function getSheetNameError(name: string, index?: number): XlsxSheetNameIssue | null {
    const workbook = ctx.workbook.value;
    if (!workbook || typeof name !== "string") {
      return null;
    }
    const ignoredWorkbookSheetIndex = index === undefined
      ? -1
      : ctx.sheets.value[index]?.workbookSheetIndex ?? -1;
    return validateWorksheetName(name, takenSheetNames(workbook, ignoredWorkbookSheetIndex));
  }

  /**
   * Renames a worksheet and keeps the workbook model, the tab strip and the
   * exported bytes in agreement.
   *
   * The engine exposes no rename setter, so the rename is written into the
   * saved workbook (name plus every formula, defined name and link that points
   * at the sheet) and parsed back into a fresh workbook instance. The previous
   * workbook is already a history snapshot, so undo restores it unchanged.
   */
  function renameSheet(index: number, name: string): boolean {
    const workbook = ctx.workbook.value;
    const targetSheet = ctx.sheets.value[index];
    if (
      !workbook
      || !targetSheet
      || ctx.readOnly.value
      || ctx.isApplyingHistoryRef.value
      || typeof name !== "string"
    ) {
      return false;
    }

    const nextName = name.trim();
    if (getSheetNameError(nextName, index)) {
      return false;
    }

    const workbookSheetIndex = targetSheet.workbookSheetIndex;
    if (workbook.sheetNames[workbookSheetIndex] === nextName) {
      return true;
    }

    const originalBytes = ctx.createSavedWorkbookBytes(workbook);
    const renamedBytes = applyWorkbookSheetRename(originalBytes, workbookSheetIndex, nextName);
    if (!renamedBytes) {
      return false;
    }

    const rebuild = rebuildWorkbookFromBytes(ctx, renamedBytes);
    if (!rebuild) {
      return false;
    }

    // The pre-rename bytes are the history entry, so the undo snapshot and the
    // rename share one save instead of re-serializing the workbook twice.
    commitWorkbookRebuild(ctx, rebuild, originalBytes);
    return true;
  }

  /** Renames the worksheet behind the active tab; chartsheet tabs never rename. */
  function renameActiveSheet(name: string): boolean {
    const activeTab = ctx.tabs.value[ctx.activeTabIndex.value];
    if (!activeTab || activeTab.kind !== "sheet" || typeof activeTab.sheetIndex !== "number") {
      return false;
    }
    return renameSheet(activeTab.sheetIndex, name);
  }

  function defineNamedRange(name: string, range?: XlsxCellRange | null) {
    if (ctx.readOnly.value || !ctx.workbook.value) {
      return;
    }

    const trimmed = name.trim();
    if (!trimmed) {
      return;
    }

    const targetRange = range ?? ctx.selection.value;
    if (!targetRange) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    ctx.workbook.value.defineName(trimmed, rangeToA1(targetRange));
    ctx.revision.value = ctx.revision.value + 1;
  }

  return {
    selectCell,
    selectRange,
    clearSelection,
    editCell,
    clearSelectedCells,
    setCellValue,
    setCellFormula,
    setCellStyle,
    commitCellInput,
    commitSelectionInput,
    setSelectedCellValue,
    setSelectedCellFormula,
    setSelectedFormula,
    setSelectedCellStyle,
    setRangeStyle,
    setSelectionNumberFormat,
    setSelectionBorders,
    fillSelection,
    mergeSelection,
    mergeAndCenterSelection,
    unmergeSelection,
    addSheet,
    removeActiveSheet,
    renameSheet,
    renameActiveSheet,
    getSheetNameError,
    defineNamedRange
  };
}

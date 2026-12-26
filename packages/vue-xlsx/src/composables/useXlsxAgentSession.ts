import { shallowRef, type ShallowRef } from "vue";
import {
  XLSX_AGENT_TOOLS,
  boundingRangeForCells,
  buildXlsxCellStyleInputFromArgs,
  columnLabel,
  computeXlsxCellDiffs,
  createXlsxAgentId,
  expandRangeCells,
  formatXlsxDiffPreview,
  getXlsxAgentToolDefinition,
  normalizeXlsxAgentCell,
  normalizeXlsxAgentRange,
  parseDispImgFormula,
  rangeToA1,
  setWorkbookCellImage,
  setWorkbookDataValidation,
  validateXlsxAgentToolCall,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeEditApplyMode,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
  type Workbook,
  type XlsxAgentCellSnapshot,
  type XlsxAgentProposalMetadata,
  type XlsxCellAddress,
  type XlsxCellRange,
  type XlsxCellStyleInput,
  type XlsxChartFamily,
  type XlsxConditionalFormatDraft,
  type XlsxDataValidationInput,
  type XlsxImageRect,
  type XlsxSheetData,
  type XlsxViewerController,
} from "@arcships/xlsx-core";
import {
  saveBytesToLocal,
  type OfficeDocumentRevision,
  type OfficeObjectReference,
} from "@arcships/office-interaction";
import {
  getXlsxControllerAgentHooks,
  type XlsxAgentCellMutationSnapshot,
} from "./agent-internal";

const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const DEFAULT_SAVE_FILE_NAME = "workbook.xlsx";
const DEFAULT_READ_MAX_CELLS = 2000;
const DEFAULT_WRITE_MAX_CELLS = 10000;

function createAbortError(message = "Operation aborted"): Error {
  const err = new Error(message);
  err.name = "AbortError";
  return err;
}

function throwIfAborted(signal?: AbortSignal): void {
  if (signal?.aborted) {
    throw createAbortError();
  }
}

function ensureXlsxFileName(fileName: string | undefined): string {
  const trimmed = fileName?.trim();
  if (!trimmed) return DEFAULT_SAVE_FILE_NAME;
  return /\.[a-z0-9]+$/i.test(trimmed) ? trimmed : `${trimmed}.xlsx`;
}

function toExactUint8Array(bytes: Uint8Array): Uint8Array {
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return copy;
}

function cloneStyleValue<T>(style: T): T {
  if (style === null || style === undefined || typeof style !== "object") {
    return style;
  }
  try {
    return JSON.parse(JSON.stringify(style)) as T;
  } catch {
    return style;
  }
}

function normalizeCellWriteValue(value: unknown): string | number | boolean {
  if (value === null || value === undefined) return "";
  if (typeof value === "number") return Number.isFinite(value) ? value : "";
  if (typeof value === "boolean") return value;
  if (typeof value === "string") return value;
  return String(value);
}

function canonicalizeFormula(formula: string): string {
  const trimmed = formula.trim();
  if (!trimmed) return "";
  return trimmed.startsWith("=") ? trimmed : `=${trimmed}`;
}

function extractNumberFormatString(style: unknown): string | null {
  if (!style || typeof style !== "object") return null;
  const nf = (style as { numberFormat?: unknown }).numberFormat;
  if (!nf || typeof nf !== "object") return null;
  const fmt = (nf as { formatString?: unknown }).formatString;
  return typeof fmt === "string" && fmt.length > 0 ? fmt : null;
}

function cellValueToJs(value: unknown): unknown {
  if (value === null || value === undefined) return null;
  if (typeof value === "number" || typeof value === "string" || typeof value === "boolean") {
    return value;
  }
  return String(value);
}

function buildXlsxObjectReference(options: {
  documentId: string;
  revision: string;
  sheet: XlsxSheetData;
  range?: XlsxCellRange;
  chartId?: string;
}): OfficeObjectReference {
  const sheetLocator = {
    name: options.sheet.name,
    index: options.sheet.workbookSheetIndex,
  };
  const baseReliability = {
    semantic: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    boundary: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    hierarchy: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    relocation: { level: "exact" as const, score: 1, reasonCodes: [] as const },
  };
  const document: OfficeDocumentRevision & { format: "xlsx" } = {
    format: "xlsx",
    documentId: options.documentId,
    revision: options.revision,
  };
  if (options.chartId) {
    return {
      schemaVersion: 1,
      referenceId: createXlsxAgentId("ref-chart"),
      document,
      kind: "chart",
      source: "native",
      locator: {
        type: "format",
        format: "xlsx",
        value: {
          kind: "drawing",
          sheet: sheetLocator,
          objectType: "chart",
          id: options.chartId,
        },
      },
      reliability: baseReliability,
    };
  }
  if (options.range) {
    const isSingle = options.range.start.row === options.range.end.row
      && options.range.start.col === options.range.end.col;
    return {
      schemaVersion: 1,
      referenceId: createXlsxAgentId("ref-range"),
      document,
      kind: isSingle ? "cell" : "cell-range",
      source: "native",
      locator: {
        type: "format",
        format: "xlsx",
        value: {
          kind: "range",
          sheet: sheetLocator,
          a1: rangeToA1(options.range),
        },
      },
      reliability: baseReliability,
    };
  }
  return {
    schemaVersion: 1,
    referenceId: createXlsxAgentId("ref-sheet"),
    document,
    kind: "worksheet",
    source: "native",
    locator: {
      type: "format",
      format: "xlsx",
      value: {
        kind: "worksheet",
        sheet: sheetLocator,
      },
    },
    reliability: baseReliability,
  };
}

/**
 * Save `.xlsx` bytes locally via the shared `@arcships/office-interaction`
 * `saveBytesToLocal` pipeline with `.xlsx` filename and MIME defaults.
 */
export async function saveXlsxBytesToLocal(
  bytes: Uint8Array,
  options: OfficeSaveLocalOptions = {},
): Promise<OfficeSaveLocalResult> {
  return saveBytesToLocal(bytes, {
    ...options,
    fileName: ensureXlsxFileName(options.fileName),
    mimeType: options.mimeType?.trim() || XLSX_MIME_TYPE,
  });
}

type CellRollbackRecord = {
  kind: "cells";
  sheetIndex: number;
  workbookSheetIndex: number;
  snapshots: XlsxAgentCellMutationSnapshot[];
  styleOnly: boolean;
  recalculate: boolean;
};

type BytesRollbackRecord = {
  kind: "bytes";
  sheetIndex: number;
  beforeBytes: Uint8Array;
};

type PendingProposalRecord = {
  proposal: OfficeEditProposal;
  call: OfficeAgentToolCall;
  rollback: CellRollbackRecord | BytesRollbackRecord | null;
  undoEntry: UndoEntry | null;
};

type AtomicUndoEntry =
  | {
      kind: "bytes";
      beforeBytes: Uint8Array;
      afterBytes: Uint8Array;
      activeSheetIndex: number;
    }
  | {
      kind: "cells";
      sheetIndex: number;
      workbookSheetIndex: number;
      before: XlsxAgentCellMutationSnapshot[];
      after: XlsxAgentCellMutationSnapshot[];
      styleOnly: boolean;
      recalculate: boolean;
    };

type UndoEntry =
  | AtomicUndoEntry
  | {
      kind: "batch";
      entries: AtomicUndoEntry[];
    };

export interface UseXlsxAgentSessionOptions {
  /** Default document identifier for ObjectReference targets. */
  documentId?: string;
  /** Default file name for `saveToLocal`. */
  fileName?: string;
  /** Maximum number of undo entries tracked by the session. */
  maxUndoEntries?: number;
}

export interface XlsxAgentSession extends OfficeEditableSession<"xlsx"> {
  /** Reactive list of pending proposals (convenience for Vue overlays). */
  readonly pendingProposals: ShallowRef<readonly OfficeEditProposal[]>;
  /** All tracked proposals in chronological order. */
  getProposals(): readonly OfficeEditProposal[];
  /** Clear accepted/rejected proposal history (keeps pending proposals). */
  clearResolvedProposals(): void;
}

export function useXlsxAgentSession(
  controller: XlsxViewerController,
  options: UseXlsxAgentSessionOptions = {},
): XlsxAgentSession {
  const maxUndoEntries = Math.max(1, options.maxUndoEntries ?? 50);
  const listeners = new Set<(state: OfficeEditableSessionState) => void>();
  const pendingRecords: PendingProposalRecord[] = [];
  const allProposals: OfficeEditProposal[] = [];
  const proposalById = new Map<string, OfficeEditProposal>();
  const undoStack: UndoEntry[] = [];
  const redoStack: UndoEntry[] = [];
  const pendingProposalsRef = shallowRef<readonly OfficeEditProposal[]>([]);
  let isDirty = false;
  let mutationCounter = 0;

  function getHooks() {
    return getXlsxControllerAgentHooks(controller);
  }

  function getDocumentId(): string {
    return options.documentId
      ?? getHooks()?.getDocumentId()
      ?? controller.displayFileName
      ?? "xlsx-document";
  }

  function currentRevisionString(): string {
    return String(controller.revision ?? mutationCounter);
  }

  function buildState(): OfficeEditableSessionState {
    const pending = pendingRecords.map((record) => record.proposal);
    return {
      format: "xlsx",
      sourceFormat: controller.sourceFormat,
      defaultExportFormat: controller.defaultExportFormat ?? "xlsx",
      isConvertedFromLegacy: controller.isConvertedFromLegacy ?? false,
      isDirty,
      canUndo: undoStack.length > 0 || controller.canUndo === true,
      canRedo: redoStack.length > 0 || controller.canRedo === true,
      pendingProposals: pending,
    };
  }

  function notify(): void {
    const pending = pendingRecords.map((record) => record.proposal);
    pendingProposalsRef.value = pending;
    const snapshot = buildState();
    for (const listener of listeners) {
      try {
        listener(snapshot);
      } catch {
        // Isolate listener failures from session state transitions.
      }
    }
  }

  function getWorkbook(): Workbook | null {
    return getHooks()?.getWorkbook() ?? controller.workbook ?? null;
  }

  function resolveTargetSheet(args: Readonly<Record<string, unknown>>, refSheetName?: string): {
    sheet: XlsxSheetData;
    visibleIndex: number;
  } | null {
    const sheets = controller.sheets ?? [];
    if (sheets.length === 0) return null;

    if (typeof args.sheetIndex === "number" && Number.isInteger(args.sheetIndex)) {
      const sheet = sheets[args.sheetIndex];
      if (sheet) return { sheet, visibleIndex: args.sheetIndex };
      return null;
    }

    const nameCandidate = typeof args.sheet === "string" && args.sheet.trim()
      ? args.sheet.trim()
      : refSheetName?.trim();
    if (nameCandidate) {
      const lower = nameCandidate.toLowerCase();
      const idx = sheets.findIndex((s) => s.name.toLowerCase() === lower);
      if (idx >= 0) return { sheet: sheets[idx]!, visibleIndex: idx };
      return null;
    }

    const activeIdx = controller.activeSheetIndex ?? 0;
    const active = controller.activeSheet ?? sheets[activeIdx] ?? sheets[0];
    if (!active) return null;
    const foundIdx = sheets.findIndex((s) => s.workbookSheetIndex === active.workbookSheetIndex);
    return { sheet: active, visibleIndex: foundIdx >= 0 ? foundIdx : activeIdx };
  }

  function withWorksheet<T>(
    workbookSheetIndex: number,
    fn: (worksheet: ReturnType<Workbook["getSheet"]>, workbook: Workbook) => T,
  ): T {
    const workbook = getWorkbook();
    if (!workbook) {
      throw new Error("No workbook is currently loaded.");
    }
    const worksheet = workbook.getSheet(workbookSheetIndex);
    try {
      return fn(worksheet, workbook);
    } finally {
      if (typeof worksheet?.free === "function") {
        worksheet.free();
      }
    }
  }

  function withActiveSheet<T>(targetVisibleIndex: number, fn: () => T): T {
    const previousIndex = controller.activeSheetIndex;
    const switched = targetVisibleIndex !== previousIndex
      && typeof controller.setActiveSheetIndex === "function";
    if (switched) {
      controller.setActiveSheetIndex(targetVisibleIndex);
    }
    try {
      return fn();
    } finally {
      if (switched) {
        controller.setActiveSheetIndex(previousIndex);
      }
    }
  }

  function captureCellSnapshots(
    workbookSheetIndex: number,
    cells: readonly XlsxCellAddress[],
  ): { full: XlsxAgentCellSnapshot[]; rollback: XlsxAgentCellMutationSnapshot[] } {
    return withWorksheet(workbookSheetIndex, (ws) => {
      const full: XlsxAgentCellSnapshot[] = [];
      const rollback: XlsxAgentCellMutationSnapshot[] = [];
      for (const cell of cells) {
        const a1 = `${columnLabel(cell.col)}${cell.row + 1}`;
        const cellHandle = ws.getCellAt(cell.row, cell.col);
        let rawVal: unknown = null;
        try {
          rawVal = cellValueToJs(cellHandle.toJs());
        } finally {
          if (typeof cellHandle?.free === "function") {
            cellHandle.free();
          }
        }
        const formula = ws.getFormulaAt(cell.row, cell.col) ?? null;
        const style = typeof ws.getCellStyleAt === "function"
          ? cloneStyleValue(ws.getCellStyleAt(cell.row, cell.col))
          : null;
        let displayValue = "";
        if (typeof ws.getFormattedValueAt === "function") {
          displayValue = ws.getFormattedValueAt(cell.row, cell.col) ?? "";
        }
        if (!displayValue && typeof ws.getCalculatedValueAt === "function") {
          const calc = ws.getCalculatedValueAt(cell.row, cell.col);
          try {
            if (calc.is_error) {
              displayValue = calc.asError() ?? "";
            } else if (!calc.is_empty) {
              displayValue = calc.toString();
            }
          } finally {
            if (typeof calc?.free === "function") {
              calc.free();
            }
          }
        }
        if (!displayValue && rawVal !== null && rawVal !== undefined && rawVal !== "") {
          displayValue = String(rawVal);
        }
        const dispImg = parseDispImgFormula(formula);
        if (dispImg) {
          // Never expose engine #VALUE!/#NAME? errors or literal =DISPIMG(...) as display text.
          displayValue = "";
        }
        full.push({
          row: cell.row,
          col: cell.col,
          a1,
          value: rawVal,
          formula,
          displayValue,
          numberFormat: extractNumberFormatString(style),
          ...(dispImg ? { cellImageId: dispImg.id, cellImageMode: dispImg.mode } : {}),
        });
        rollback.push({
          row: cell.row,
          col: cell.col,
          a1,
          formula,
          value: rawVal,
          style: style as XlsxCellStyleInput | Record<string, unknown> | null,
        });
      }
      return { full, rollback };
    });
  }

  function applyCellSnapshots(
    workbookSheetIndex: number,
    snapshots: readonly XlsxAgentCellMutationSnapshot[],
    styleOnly: boolean,
    recalculate: boolean,
  ): void {
    withWorksheet(workbookSheetIndex, (ws) => {
      for (const snap of snapshots) {
        if (!styleOnly) {
          if (snap.formula && snap.formula.trim()) {
            ws.setFormula(snap.a1, canonicalizeFormula(snap.formula));
          } else {
            ws.setCell(snap.a1, normalizeCellWriteValue(snap.value));
          }
        }
        if (typeof ws.setCellStyleAt === "function" && snap.style && typeof snap.style === "object") {
          ws.setCellStyleAt(snap.row, snap.col, cloneStyleValue(snap.style) as XlsxCellStyleInput);
        }
      }
    });
    const hooks = getHooks();
    if (recalculate) {
      if (hooks) {
        hooks.recalculateInPlace();
        hooks.refreshWorkbookState();
      } else {
        controller.recalculate();
      }
    } else if (hooks) {
      hooks.refreshWorkbookState();
    }
  }

  function captureSavedBytes(): Uint8Array | null {
    const hooks = getHooks();
    if (hooks) {
      try {
        return toExactUint8Array(hooks.createSavedWorkbookBytes(false));
      } catch {
        return null;
      }
    }
    const workbook = getWorkbook();
    if (workbook && typeof workbook.saveXlsxBytes === "function") {
      try {
        return toExactUint8Array(workbook.saveXlsxBytes());
      } catch {
        return null;
      }
    }
    return null;
  }

  function pushUndo(entry: UndoEntry): void {
    undoStack.push(entry);
    while (undoStack.length > maxUndoEntries) {
      undoStack.shift();
    }
    redoStack.length = 0;
  }

  // ── Tool Execution ────────────────────────────────────────────────

  function executeReadWorkbookSummary(args: Readonly<Record<string, unknown>>): OfficeAgentToolCallResult {
    const includeCharts = args.includeCharts !== false;
    const includeTables = args.includeTables !== false;
    const includeNamedRanges = args.includeNamedRanges !== false;

    const sheets = (controller.sheets ?? []).map((sheet, index) => {
      const hasUsed = sheet.maxUsedRow >= 0 && sheet.maxUsedCol >= 0;
      const usedRange = hasUsed
        ? rangeToA1({
            start: { row: Math.max(0, sheet.minUsedRow), col: Math.max(0, sheet.minUsedCol) },
            end: { row: sheet.maxUsedRow, col: sheet.maxUsedCol },
          })
        : null;
      const charts = typeof controller.getSheetCharts === "function"
        ? controller.getSheetCharts(index)
        : [];
      const sheetTableMeta = includeTables
        ? getHooks()?.getImageAssets()?.tableMetadataByWorkbookSheetIndex?.[sheet.workbookSheetIndex]
        : undefined;
      const tables = includeTables
        ? (sheetTableMeta
            ? sheetTableMeta.map((t) => ({
                name: t.name,
                range: t.reference || (t.start && t.end ? rangeToA1({ start: t.start, end: t.end }) : ""),
                columnCount: t.columns?.length ?? 0,
              }))
            : index === controller.activeSheetIndex
              ? (controller.tables ?? []).map((t) => ({
                  name: t.name,
                  range: t.reference || rangeToA1({ start: t.start, end: t.end }),
                  columnCount: t.columns?.length ?? 0,
                }))
              : [])
        : [];
      const entry: Record<string, unknown> = {
        index,
        workbookSheetIndex: sheet.workbookSheetIndex,
        name: sheet.name,
        visibility: sheet.visibility,
        rowCount: sheet.rowCount,
        colCount: sheet.colCount,
        usedRange,
        freezePanes: sheet.freezePanes ?? null,
        commentCount: sheet.comments?.length ?? 0,
        conditionalFormatCount: sheet.conditionalFormatRules?.length ?? 0,
        dataValidationCount: sheet.dataValidations?.length ?? 0,
        hasPivotTable: Boolean(sheet.hasPivotTable || (sheet.pivotTables?.length ?? 0) > 0),
        pivotTableCount: sheet.pivotTables?.length ?? 0,
        slicerCount: sheet.slicers?.length ?? 0,
        chartCount: charts.length,
      };
      if (includeCharts) {
        entry.charts = charts.map((c) => ({
          id: c.id,
          chartType: c.chartType,
          title: c.title ?? null,
          seriesCount: c.series?.length ?? 0,
        }));
      }
      if (includeTables) {
        entry.tables = tables;
      }
      return entry;
    });

    const summary: Record<string, unknown> = {
      fileName: controller.displayFileName ?? options.fileName ?? DEFAULT_SAVE_FILE_NAME,
      activeSheetIndex: controller.activeSheetIndex,
      sheetCount: sheets.length,
      sheets,
      hasPivotTable: sheets.some((s) => Boolean(s.hasPivotTable)),
    };

    if (includeNamedRanges) {
      summary.namedRanges = (controller.definedNames ?? []).map((dn) => ({
        name: dn.name,
        range: dn.range,
        scope: dn.scope,
        sheetName: dn.sheetName ?? null,
      }));
    }

    return {
      tool: "read_workbook_summary",
      ok: true,
      data: summary,
    };
  }

  function executeReadRange(args: Readonly<Record<string, unknown>>): OfficeAgentToolCallResult {
    const rawRange = String(args.range ?? "");
    const normalized = normalizeXlsxAgentRange(rawRange);
    if (!normalized) {
      return { tool: "read_range", ok: false, error: `Invalid range reference: "${rawRange}"` };
    }
    const target = resolveTargetSheet(args, normalized.sheetName);
    if (!target) {
      return { tool: "read_range", ok: false, error: "Target worksheet not found." };
    }
    const includeFormulas = args.includeFormulas !== false;
    const includeNumberFormats = args.includeNumberFormats !== false;
    const maxCells = typeof args.maxCells === "number" && args.maxCells > 0
      ? Math.min(Math.floor(args.maxCells), 10000)
      : DEFAULT_READ_MAX_CELLS;

    const cells = expandRangeCells(normalized.range, maxCells);
    const { full } = captureCellSnapshots(target.sheet.workbookSheetIndex, cells);
    const dataCells = full.map((c) => {
      const item: Record<string, unknown> = {
        a1: c.a1,
        row: c.row,
        col: c.col,
        value: c.value,
        displayValue: c.displayValue,
      };
      if (includeFormulas && c.formula) {
        item.formula = c.formula;
      }
      if (includeNumberFormats && c.numberFormat) {
        item.numberFormat = c.numberFormat;
      }
      if (c.cellImageId) {
        item.cellImageId = c.cellImageId;
        item.cellImageMode = c.cellImageMode ?? 1;
      }
      return item;
    });

    return {
      tool: "read_range",
      ok: true,
      data: {
        sheet: target.sheet.name,
        sheetIndex: target.visibleIndex,
        range: normalized.a1,
        cellCount: dataCells.length,
        truncated: (normalized.range.end.row - normalized.range.start.row + 1)
          * (normalized.range.end.col - normalized.range.start.col + 1) > maxCells,
        cells: dataCells,
      },
    };
  }

  type MutationExecOutcome = {
    result: OfficeAgentToolCallResult;
    summary: string;
    targetSheet: XlsxSheetData;
    targetRange?: XlsxCellRange;
    chartId?: string;
    beforePreview?: string;
    afterPreview?: string;
    metadata: XlsxAgentProposalMetadata;
    rollback: CellRollbackRecord | BytesRollbackRecord | null;
    undoEntry: UndoEntry | null;
  };

  function executeMutationTool(
    call: OfficeAgentToolCall,
    mode: OfficeEditApplyMode,
  ): MutationExecOutcome | { error: string } {
    const args = call.args;

    switch (call.tool) {
      case "write_cells": {
        const writes: Array<{ cell: XlsxCellAddress; a1: string; value?: unknown; formula?: string; refSheetName?: string }> = [];
        if (Array.isArray(args.cells)) {
          for (const rawItem of args.cells) {
            if (!rawItem || typeof rawItem !== "object") {
              return { error: "Each item in 'cells' must be an object with 'cell'." };
            }
            const item = rawItem as { cell?: unknown; value?: unknown; formula?: unknown };
            const norm = normalizeXlsxAgentCell(String(item.cell ?? ""));
            if (!norm) {
              return { error: `Invalid cell reference: "${String(item.cell ?? "")}"` };
            }
            writes.push({
              cell: norm.cell,
              a1: norm.a1,
              value: item.value,
              formula: typeof item.formula === "string" ? item.formula : undefined,
              refSheetName: norm.sheetName,
            });
          }
        }
        if (args.range && Array.isArray(args.values)) {
          const normRange = normalizeXlsxAgentRange(String(args.range));
          if (!normRange) {
            return { error: `Invalid range reference: "${String(args.range)}"` };
          }
          const rows = args.values as unknown[];
          for (let r = 0; r < rows.length; r += 1) {
            const row = rows[r];
            if (!Array.isArray(row)) continue;
            for (let c = 0; c < row.length; c += 1) {
              if (writes.length >= DEFAULT_WRITE_MAX_CELLS) break;
              const cell = {
                row: normRange.range.start.row + r,
                col: normRange.range.start.col + c,
              };
              const a1 = `${columnLabel(cell.col)}${cell.row + 1}`;
              const rawVal = row[c];
              if (typeof rawVal === "string" && rawVal.trim().length > 1 && rawVal.trim().startsWith("=")) {
                writes.push({
                  cell,
                  a1,
                  formula: rawVal.trim(),
                  refSheetName: normRange.sheetName,
                });
              } else {
                writes.push({
                  cell,
                  a1,
                  value: rawVal,
                  refSheetName: normRange.sheetName,
                });
              }
            }
          }
        }
        if (writes.length === 0) {
          return { error: "write_cells requires non-empty 'cells' or 'range' + 'values'." };
        }
        const target = resolveTargetSheet(args, writes[0]!.refSheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const uniqueCells = Array.from(
          new Map(writes.map((w) => [`${w.cell.row}:${w.cell.col}`, w.cell])).values(),
        );
        const before = captureCellSnapshots(target.sheet.workbookSheetIndex, uniqueCells);

        withWorksheet(target.sheet.workbookSheetIndex, (ws) => {
          for (const write of writes) {
            if (write.formula !== undefined) {
              const canonical = canonicalizeFormula(write.formula);
              if (canonical) {
                ws.setFormula(write.a1, canonical);
              } else {
                ws.setCell(write.a1, "");
              }
            } else if (
              typeof write.value === "string"
              && write.value.trim().length > 1
              && write.value.trim().startsWith("=")
            ) {
              ws.setFormula(write.a1, canonicalizeFormula(write.value));
            } else {
              ws.setCell(write.a1, normalizeCellWriteValue(write.value));
            }
          }
        });

        const hooks = getHooks();
        let recalculated = false;
        if (hooks) {
          const calcOutcome = hooks.recalculateInPlace();
          recalculated = calcOutcome.calculated;
          hooks.refreshWorkbookState();
        } else {
          controller.recalculate();
          recalculated = true;
        }

        const after = captureCellSnapshots(target.sheet.workbookSheetIndex, uniqueCells);
        const diffs = computeXlsxCellDiffs(before.full, after.full);
        const { beforePreview, afterPreview } = formatXlsxDiffPreview(diffs);
        const range = boundingRangeForCells(uniqueCells) ?? { start: uniqueCells[0]!, end: uniqueCells[0]! };
        const a1 = rangeToA1(range);

        return {
          result: {
            tool: "write_cells",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: a1,
              updatedCount: uniqueCells.length,
              changedCount: diffs.length,
              recalculated,
              diffs,
            },
          },
          summary: `Update ${uniqueCells.length} cell(s) in ${target.sheet.name}!${a1}`,
          targetSheet: target.sheet,
          targetRange: range,
          beforePreview: beforePreview || undefined,
          afterPreview: afterPreview || undefined,
          metadata: {
            tool: "write_cells",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range,
            a1,
            diffs,
          },
          rollback: mode === "review"
            ? {
                kind: "cells",
                sheetIndex: target.visibleIndex,
                workbookSheetIndex: target.sheet.workbookSheetIndex,
                snapshots: before.rollback,
                styleOnly: false,
                recalculate: true,
              }
            : null,
          undoEntry: {
            kind: "cells",
            sheetIndex: target.visibleIndex,
            workbookSheetIndex: target.sheet.workbookSheetIndex,
            before: before.rollback,
            after: after.rollback,
            styleOnly: false,
            recalculate: true,
          },
        };
      }

      case "format_range": {
        const normRange = normalizeXlsxAgentRange(String(args.range ?? ""));
        if (!normRange) {
          return { error: `Invalid range reference: "${String(args.range ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normRange.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const styleInput = buildXlsxCellStyleInputFromArgs(args);
        if (Object.keys(styleInput).length === 0) {
          return { error: "format_range requires at least one style property." };
        }
        const cells = expandRangeCells(normRange.range, DEFAULT_WRITE_MAX_CELLS);
        const before = captureCellSnapshots(target.sheet.workbookSheetIndex, cells);

        withWorksheet(target.sheet.workbookSheetIndex, (ws) => {
          ws.setRangeStyle(normRange.a1, styleInput);
        });
        const hooks = getHooks();
        if (hooks) {
          hooks.refreshWorkbookState();
        }
        const after = captureCellSnapshots(target.sheet.workbookSheetIndex, cells);
        const styleSummary = Object.keys(styleInput).join(", ");

        return {
          result: {
            tool: "format_range",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: normRange.a1,
              applied: styleInput,
            },
          },
          summary: `Format ${target.sheet.name}!${normRange.a1} (${styleSummary})`,
          targetSheet: target.sheet,
          targetRange: normRange.range,
          beforePreview: `${normRange.a1}: existing style`,
          afterPreview: `${normRange.a1}: ${styleSummary}`,
          metadata: {
            tool: "format_range",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range: normRange.range,
            a1: normRange.a1,
          },
          rollback: mode === "review"
            ? {
                kind: "cells",
                sheetIndex: target.visibleIndex,
                workbookSheetIndex: target.sheet.workbookSheetIndex,
                snapshots: before.rollback,
                styleOnly: true,
                recalculate: false,
              }
            : null,
          undoEntry: {
            kind: "cells",
            sheetIndex: target.visibleIndex,
            workbookSheetIndex: target.sheet.workbookSheetIndex,
            before: before.rollback,
            after: after.rollback,
            styleOnly: true,
            recalculate: false,
          },
        };
      }

      case "apply_conditional_heatmap": {
        const normRange = normalizeXlsxAgentRange(String(args.range ?? ""));
        if (!normRange) {
          return { error: `Invalid range reference: "${String(args.range ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normRange.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const beforeBytes = captureSavedBytes();
        const kind = (args.kind ?? "colorScale") as XlsxConditionalFormatDraft["kind"];
        const draft: XlsxConditionalFormatDraft = {
          kind,
          ranges: [normRange.range],
          colors: Array.isArray(args.colors)
            ? args.colors.filter((c): c is string => typeof c === "string")
            : undefined,
          iconSet: typeof args.iconSet === "string" ? args.iconSet : undefined,
          showValue: typeof args.showValue === "boolean" ? args.showValue : undefined,
          reverse: typeof args.reverse === "boolean" ? args.reverse : undefined,
          thresholds: Array.isArray(args.thresholds)
            ? args.thresholds as XlsxConditionalFormatDraft["thresholds"]
            : undefined,
        };
        const ok = withActiveSheet(target.visibleIndex, () => controller.addConditionalFormatRule(draft));
        if (!ok) {
          return { error: "Failed to apply conditional formatting rule (sheet may be read-only or worker-backed)." };
        }
        const afterBytes = captureSavedBytes();

        return {
          result: {
            tool: "apply_conditional_heatmap",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: normRange.a1,
              kind,
            },
          },
          summary: `Apply ${kind} conditional format on ${target.sheet.name}!${normRange.a1}`,
          targetSheet: target.sheet,
          targetRange: normRange.range,
          beforePreview: `${normRange.a1}: no ${kind} rule`,
          afterPreview: `${normRange.a1}: ${kind} rule`,
          metadata: {
            tool: "apply_conditional_heatmap",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range: normRange.range,
            a1: normRange.a1,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "insert_or_update_chart": {
        const beforeBytes = captureSavedBytes();
        const chartIdArg = typeof args.chartId === "string" && args.chartId.trim()
          ? args.chartId.trim()
          : undefined;

        if (chartIdArg) {
          const existing = controller.getChartById(chartIdArg);
          if (!existing) {
            return { error: `Chart "${chartIdArg}" not found.` };
          }
          const targetSheetIndex = existing.sheetIndex ?? controller.activeSheetIndex;
          const targetSheet = controller.sheets[targetSheetIndex] ?? controller.activeSheet;
          if (!targetSheet) {
            return { error: "Target worksheet for chart not found." };
          }
          const originalChartPath = existing.chartPath;
          let activeChartId = existing.id;

          if (typeof args.chartType === "string" && args.chartType.trim()) {
            const changed = controller.changeChartType(activeChartId, args.chartType.trim());
            if (!changed) {
              return { error: `Failed to change chart type to "${args.chartType.trim()}".` };
            }
            const refreshed = (controller.getSheetCharts(targetSheetIndex) ?? [])
              .find((c) => c.chartPath === originalChartPath);
            if (refreshed) {
              activeChartId = refreshed.id;
            } else if (controller.selectedChartId) {
              activeChartId = controller.selectedChartId;
            }
          }

          if (typeof args.title === "string") {
            controller.updateChart(activeChartId, { title: args.title });
          }

          if (args.bounds && typeof args.bounds === "object") {
            const bounds = args.bounds as Partial<XlsxImageRect>;
            const current = controller.getChartById(activeChartId);
            if (current && typeof controller.setChartRect === "function") {
              controller.setChartRect(activeChartId, {
                left: Number(bounds.left ?? 0),
                top: Number(bounds.top ?? 0),
                width: Number(bounds.width ?? 400),
                height: Number(bounds.height ?? 260),
              });
            }
          }

          const updated = controller.getChartById(activeChartId);
          const afterBytes = captureSavedBytes();
          const detailParts: string[] = [];
          if (args.chartType) detailParts.push(`type=${String(args.chartType)}`);
          if (args.title !== undefined) detailParts.push(`title="${String(args.title)}"`);
          if (args.bounds) detailParts.push("bounds updated");

          return {
            result: {
              tool: "insert_or_update_chart",
              ok: true,
              data: {
                action: "update",
                chartId: updated?.id ?? activeChartId,
                chartType: updated?.chartType ?? args.chartType,
                title: updated?.title ?? args.title,
                sheetIndex: targetSheetIndex,
              },
            },
            summary: `Update chart "${updated?.title || activeChartId}" (${detailParts.join(", ")})`,
            targetSheet,
            chartId: updated?.id ?? activeChartId,
            beforePreview: `chart ${existing.chartType}${existing.title ? ` "${existing.title}"` : ""}`,
            afterPreview: `chart ${updated?.chartType ?? existing.chartType}${(updated?.title ?? args.title) ? ` "${String(updated?.title ?? args.title)}"` : ""}`,
            metadata: {
              tool: "insert_or_update_chart",
              sheetIndex: targetSheetIndex,
              sheetName: targetSheet.name,
              chartId: updated?.id ?? activeChartId,
            },
            rollback: mode === "review" && beforeBytes
              ? { kind: "bytes", sheetIndex: targetSheetIndex, beforeBytes }
              : null,
            undoEntry: beforeBytes && afterBytes
              ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: targetSheetIndex }
              : null,
          };
        }

        // Insert new chart
        const normRange = args.range ? normalizeXlsxAgentRange(String(args.range)) : null;
        if (args.range && !normRange) {
          return { error: `Invalid range reference: "${String(args.range)}"` };
        }
        const target = resolveTargetSheet(args, normRange?.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const family = (args.family ?? "bar") as XlsxChartFamily;
        const inserted = withActiveSheet(target.visibleIndex, () => controller.insertChart({
          family,
          hasHeaderColumn: args.hasHeaderColumn !== false,
          hasHeaderRow: args.hasHeaderRow !== false,
          range: normRange?.range,
          title: typeof args.title === "string" ? args.title : undefined,
        }));
        if (!inserted) {
          return { error: "Failed to insert chart (ensure a valid data range and editable main-thread workbook)." };
        }
        const afterBytes = captureSavedBytes();

        return {
          result: {
            tool: "insert_or_update_chart",
            ok: true,
            data: {
              action: "insert",
              chartId: inserted.id,
              chartType: inserted.chartType,
              title: inserted.title ?? null,
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: normRange?.a1 ?? null,
            },
          },
          summary: `Insert ${family} chart on ${target.sheet.name}${normRange ? ` (${normRange.a1})` : ""}`,
          targetSheet: target.sheet,
          targetRange: normRange?.range,
          chartId: inserted.id,
          beforePreview: "no chart",
          afterPreview: `${inserted.chartType}${inserted.title ? ` "${inserted.title}"` : ""}`,
          metadata: {
            tool: "insert_or_update_chart",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range: normRange?.range,
            a1: normRange?.a1,
            chartId: inserted.id,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "create_table": {
        const normRange = normalizeXlsxAgentRange(String(args.range ?? ""));
        if (!normRange) {
          return { error: `Invalid range reference: "${String(args.range ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normRange.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const beforeBytes = captureSavedBytes();
        const table = withActiveSheet(target.visibleIndex, () => controller.createTable({
          hasHeaders: args.hasHeaders !== false,
          name: typeof args.name === "string" ? args.name : undefined,
          range: normRange.range,
          styleName: typeof args.styleName === "string" ? args.styleName : undefined,
        }));
        if (!table) {
          return { error: "Failed to create table." };
        }
        const afterBytes = captureSavedBytes();

        return {
          result: {
            tool: "create_table",
            ok: true,
            data: {
              name: table.name,
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: normRange.a1,
            },
          },
          summary: `Create table "${table.name}" on ${target.sheet.name}!${normRange.a1}`,
          targetSheet: target.sheet,
          targetRange: normRange.range,
          beforePreview: `${normRange.a1}: plain range`,
          afterPreview: `${normRange.a1}: table "${table.name}"`,
          metadata: {
            tool: "create_table",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range: normRange.range,
            a1: normRange.a1,
            tableName: table.name,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "set_data_validation": {
        const normRange = normalizeXlsxAgentRange(String(args.range ?? ""));
        if (!normRange) {
          return { error: `Invalid range reference: "${String(args.range ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normRange.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const beforeBytes = captureSavedBytes();
        const validationType = String(args.validationType);
        let ok = false;

        if (validationType === "none") {
          const hooks = getHooks();
          const assets = hooks?.getImageAssets();
          if (assets?.archive) {
            const nextValidations = setWorkbookDataValidation(
              assets,
              target.sheet.workbookSheetIndex,
              [normRange.range],
              null,
            );
            ok = Boolean(nextValidations);
            if (ok && hooks) {
              const sheetState = assets.sheetStatesByWorkbookSheetIndex[target.sheet.workbookSheetIndex];
              if (sheetState && nextValidations) {
                assets.sheetStatesByWorkbookSheetIndex[target.sheet.workbookSheetIndex] = {
                  ...sheetState,
                  dataValidations: nextValidations,
                };
              }
              hooks.refreshWorkbookState();
            }
          } else {
            ok = withActiveSheet(target.visibleIndex, () => {
              controller.selectRange(normRange.range);
              return controller.setSelectionDataValidation(null);
            });
          }
        } else {
          const input: XlsxDataValidationInput = {
            validationType: validationType as XlsxDataValidationInput["validationType"],
            ranges: [normRange.range],
            allowBlank: typeof args.allowBlank === "boolean" ? args.allowBlank : true,
            showDropdown: typeof args.showDropdown === "boolean" ? args.showDropdown : true,
            listSource: typeof args.listSource === "string" ? args.listSource : undefined,
            operator: typeof args.operator === "string" ? args.operator : undefined,
            value1: typeof args.value1 === "string" ? args.value1 : undefined,
            value2: typeof args.value2 === "string" ? args.value2 : undefined,
            inputMessage: typeof args.inputMessage === "string" ? args.inputMessage : undefined,
            errorMessage: typeof args.errorMessage === "string" ? args.errorMessage : undefined,
          };
          ok = withActiveSheet(target.visibleIndex, () => controller.setSelectionDataValidation(input));
        }

        if (!ok) {
          return { error: "Failed to apply data validation rule." };
        }
        const afterBytes = captureSavedBytes();

        return {
          result: {
            tool: "set_data_validation",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              range: normRange.a1,
              validationType,
            },
          },
          summary: validationType === "none"
            ? `Clear data validation on ${target.sheet.name}!${normRange.a1}`
            : `Set ${validationType} validation on ${target.sheet.name}!${normRange.a1}`,
          targetSheet: target.sheet,
          targetRange: normRange.range,
          beforePreview: `${normRange.a1}: previous validation`,
          afterPreview: `${normRange.a1}: ${validationType}`,
          metadata: {
            tool: "set_data_validation",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range: normRange.range,
            a1: normRange.a1,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "set_freeze_panes": {
        const target = resolveTargetSheet(args);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const beforeBytes = captureSavedBytes();
        const prevFreeze = target.sheet.freezePanes ?? null;
        const row = typeof args.row === "number" ? Math.max(0, Math.floor(args.row)) : 0;
        const col = typeof args.col === "number" ? Math.max(0, Math.floor(args.col)) : 0;
        const nextFreeze = row > 0 || col > 0 ? { row, col } : null;

        const ok = withActiveSheet(target.visibleIndex, () => controller.setFreezePanes(nextFreeze));
        if (!ok) {
          // If already equal, treat as idempotent no-op? Return clear error only when authoring unavailable.
          const same = (prevFreeze?.row ?? 0) === row && (prevFreeze?.col ?? 0) === col;
          if (!same) {
            return { error: "Failed to update freeze panes." };
          }
        }
        const afterBytes = captureSavedBytes();

        return {
          result: {
            tool: "set_freeze_panes",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              freezePanes: nextFreeze,
            },
          },
          summary: nextFreeze
            ? `Freeze ${nextFreeze.row} row(s), ${nextFreeze.col} col(s) on ${target.sheet.name}`
            : `Unfreeze panes on ${target.sheet.name}`,
          targetSheet: target.sheet,
          beforePreview: prevFreeze ? `row=${prevFreeze.row}, col=${prevFreeze.col}` : "unfrozen",
          afterPreview: nextFreeze ? `row=${nextFreeze.row}, col=${nextFreeze.col}` : "unfrozen",
          metadata: {
            tool: "set_freeze_panes",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "add_comment": {
        const normCell = normalizeXlsxAgentCell(String(args.cell ?? ""));
        if (!normCell) {
          return { error: `Invalid cell reference: "${String(args.cell ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normCell.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const beforeBytes = captureSavedBytes();
        const prevComment = target.sheet.comments?.find(
          (c) => c.cell.row === normCell.cell.row && c.cell.col === normCell.cell.col,
        ) ?? null;
        const text = String(args.text ?? "").trim();
        const author = typeof args.author === "string" && args.author.trim()
          ? args.author.trim()
          : undefined;
        const input = text ? { text, author } : null;
        const ok = withActiveSheet(target.visibleIndex, () =>
          controller.setCellComment(normCell.cell, input),
        );
        if (!ok) {
          return { error: input ? "Failed to add comment." : "No existing comment to remove." };
        }
        const afterBytes = captureSavedBytes();
        const range: XlsxCellRange = { start: normCell.cell, end: normCell.cell };

        return {
          result: {
            tool: "add_comment",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              cell: normCell.a1,
              text: input?.text ?? null,
              author: input?.author ?? null,
            },
          },
          summary: input
            ? `Add comment on ${target.sheet.name}!${normCell.a1}`
            : `Remove comment on ${target.sheet.name}!${normCell.a1}`,
          targetSheet: target.sheet,
          targetRange: range,
          beforePreview: prevComment ? prevComment.text : "(no comment)",
          afterPreview: input ? input.text : "(removed)",
          metadata: {
            tool: "add_comment",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range,
            a1: normCell.a1,
            commentText: input?.text,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      case "set_cell_image": {
        const normCell = normalizeXlsxAgentCell(String(args.cell ?? ""));
        if (!normCell) {
          return { error: `Invalid cell reference: "${String(args.cell ?? "")}"` };
        }
        const target = resolveTargetSheet(args, normCell.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const rawDataUrl = String(args.dataUrl ?? "").trim();
        const dataUrlMatch = /^data:([^;,]+);base64,(.+)$/i.exec(rawDataUrl);
        if (!dataUrlMatch) {
          return { error: "Parameter 'dataUrl' must be a base64 data URL (e.g. 'data:image/png;base64,...')." };
        }
        const mimeType = typeof args.mimeType === "string" && args.mimeType.trim()
          ? args.mimeType.trim()
          : dataUrlMatch[1]!;
        let imageBytes: Uint8Array;
        try {
          const binary = atob(dataUrlMatch[2]!);
          imageBytes = new Uint8Array(binary.length);
          for (let i = 0; i < binary.length; i += 1) {
            imageBytes[i] = binary.charCodeAt(i);
          }
        } catch {
          return { error: "Failed to decode base64 image payload." };
        }
        const imgMode: 0 | 1 = args.mode === 0 ? 0 : 1;
        const imageId = typeof args.imageId === "string" && args.imageId.trim()
          ? args.imageId.trim()
          : `ID_${createXlsxAgentId("CELLIMG").replace(/[^A-Za-z0-9_]/g, "_")}`;
        const description = typeof args.description === "string" ? args.description : undefined;
        const formula = `=DISPIMG("${imageId}",${imgMode})`;

        const beforeBytes = captureSavedBytes();
        const { rollback: beforeSnapshots } = captureCellSnapshots(target.sheet.workbookSheetIndex, [normCell.cell]);
        const hooks = getHooks();
        const imageAssets = hooks?.getImageAssets();
        if (!imageAssets) {
          return { error: "Workbook image assets are unavailable for set_cell_image." };
        }
        setWorkbookCellImage(imageAssets, {
          id: imageId,
          bytes: imageBytes,
          mimeType,
          description,
          mode: imgMode,
        });
        withWorksheet(target.sheet.workbookSheetIndex, (ws) => {
          ws.setFormula(normCell.a1, formula);
        });
        if (hooks) {
          hooks.recalculateInPlace();
          hooks.refreshWorkbookState();
        } else {
          controller.recalculate();
        }
        const afterBytes = captureSavedBytes();
        const range: XlsxCellRange = { start: normCell.cell, end: normCell.cell };
        const prevSnap = beforeSnapshots[0];

        return {
          result: {
            tool: "set_cell_image",
            ok: true,
            data: {
              sheet: target.sheet.name,
              sheetIndex: target.visibleIndex,
              cell: normCell.a1,
              imageId,
              mode: imgMode,
              formula,
              mimeType,
            },
          },
          summary: `Set cell image ${imageId} at ${target.sheet.name}!${normCell.a1}`,
          targetSheet: target.sheet,
          targetRange: range,
          beforePreview: prevSnap?.formula ?? prevSnap?.value?.toString() ?? "(empty)",
          afterPreview: formula,
          metadata: {
            tool: "set_cell_image",
            sheetIndex: target.visibleIndex,
            sheetName: target.sheet.name,
            range,
            a1: normCell.a1,
            cellImageId: imageId,
            cellImageMode: imgMode,
          },
          rollback: mode === "review" && beforeBytes
            ? { kind: "bytes", sheetIndex: target.visibleIndex, beforeBytes }
            : null,
          undoEntry: beforeBytes && afterBytes
            ? { kind: "bytes", beforeBytes, afterBytes, activeSheetIndex: target.visibleIndex }
            : null,
        };
      }

      default:
        return { error: `Unsupported XLSX agent tool: "${call.tool}"` };
    }
  }

  function applyRollback(rollback: CellRollbackRecord | BytesRollbackRecord | null): boolean {
    if (!rollback) return false;
    if (rollback.kind === "cells") {
      applyCellSnapshots(
        rollback.workbookSheetIndex,
        rollback.snapshots,
        rollback.styleOnly,
        rollback.recalculate,
      );
      return true;
    }
    const hooks = getHooks();
    if (!hooks) return false;
    return hooks.restoreWorkbookFromBytes(rollback.beforeBytes, {
      activeSheetIndex: rollback.sheetIndex,
    });
  }

  function replayPendingFrom(index: number): void {
    for (let i = index; i < pendingRecords.length; i += 1) {
      const record = pendingRecords[i]!;
      const outcome = executeMutationTool(record.call, "review");
      if (!("error" in outcome)) {
        record.rollback = outcome.rollback;
        record.undoEntry = outcome.undoEntry;
      }
    }
  }

  // ── Session Public API ────────────────────────────────────────────

  async function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const mode: OfficeEditApplyMode = txnOptions.mode ?? "review";
    const author = txnOptions.author?.trim() || "agent";
    const batchId = txn.id?.trim() || createXlsxAgentId("batch");
    const results: OfficeAgentToolCallResult[] = [];
    const createdProposals: OfficeEditProposal[] = [];
    let anyApplied = false;

    for (const call of txn.calls) {
      const definition = getXlsxAgentToolDefinition(call.tool);
      const validation = validateXlsxAgentToolCall(definition ?? call.tool, call);
      if (!definition || !validation.valid) {
        results.push({
          tool: call.tool,
          ok: false,
          error: validation.errors.join("; "),
        });
        continue;
      }

      try {
        if (definition.readOnly) {
          const readResult = call.tool === "read_workbook_summary"
            ? executeReadWorkbookSummary(call.args)
            : executeReadRange(call.args);
          results.push(readResult);
          continue;
        }

        const outcome = executeMutationTool(call, mode);
        if ("error" in outcome) {
          results.push({ tool: call.tool, ok: false, error: outcome.error });
          continue;
        }

        anyApplied = true;
        isDirty = true;
        mutationCounter += 1;

        const proposalId = createXlsxAgentId("prop");
        const target = call.target ?? buildXlsxObjectReference({
          documentId: getDocumentId(),
          revision: currentRevisionString(),
          sheet: outcome.targetSheet,
          range: outcome.targetRange,
          chartId: outcome.chartId,
        });
        const proposal: OfficeEditProposal = {
          id: proposalId,
          batchId,
          format: "xlsx",
          status: mode === "review" ? "pending" : "accepted",
          summary: outcome.summary,
          author,
          createdAt: new Date().toISOString(),
          target,
          beforePreview: outcome.beforePreview,
          afterPreview: outcome.afterPreview,
          metadata: outcome.metadata,
        };

        allProposals.push(proposal);
        proposalById.set(proposalId, proposal);
        createdProposals.push(proposal);

        if (mode === "review") {
          pendingRecords.push({
            proposal,
            call,
            rollback: outcome.rollback,
            undoEntry: outcome.undoEntry,
          });
        } else if (outcome.undoEntry) {
          pushUndo(outcome.undoEntry);
        }

        results.push({
          ...outcome.result,
          proposalId,
        });
      } catch (err) {
        results.push({
          tool: call.tool,
          ok: false,
          error: err instanceof Error ? err.message : String(err),
        });
      }
    }

    if (anyApplied) {
      notify();
    }

    return {
      batchId,
      applied: anyApplied,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: {
        format: "xlsx",
        documentId: getDocumentId(),
        revision: currentRevisionString(),
      },
    };
  }

  function acceptProposal(proposalId: string): boolean {
    const idx = pendingRecords.findIndex((record) => record.proposal.id === proposalId);
    if (idx < 0) return false;
    const record = pendingRecords[idx]!;
    pendingRecords.splice(idx, 1);
    const updated: OfficeEditProposal = { ...record.proposal, status: "accepted" };
    record.proposal = updated;
    proposalById.set(proposalId, updated);
    const histIdx = allProposals.findIndex((p) => p.id === proposalId);
    if (histIdx >= 0) allProposals[histIdx] = updated;
    if (record.undoEntry) {
      pushUndo(record.undoEntry);
    }
    isDirty = true;
    notify();
    return true;
  }

  function rejectProposal(proposalId: string): boolean {
    const idx = pendingRecords.findIndex((record) => record.proposal.id === proposalId);
    if (idx < 0) return false;
    const record = pendingRecords[idx]!;
    const hasLaterPending = idx < pendingRecords.length - 1;
    const rollback = record.rollback;

    pendingRecords.splice(idx, 1);
    const updated: OfficeEditProposal = { ...record.proposal, status: "rejected" };
    record.proposal = updated;
    proposalById.set(proposalId, updated);
    const histIdx = allProposals.findIndex((p) => p.id === proposalId);
    if (histIdx >= 0) allProposals[histIdx] = updated;

    if (rollback) {
      applyRollback(rollback);
      if (rollback.kind === "bytes" && hasLaterPending) {
        replayPendingFrom(idx);
      }
    }

    notify();
    return true;
  }

  function acceptAllProposals(batchId?: string): number {
    const acceptedEntries: AtomicUndoEntry[] = [];
    const acceptedRecords: PendingProposalRecord[] = [];
    for (let i = 0; i < pendingRecords.length; i += 1) {
      const record = pendingRecords[i]!;
      if (batchId && record.proposal.batchId !== batchId) continue;
      acceptedRecords.push(record);
      if (record.undoEntry) {
        if (record.undoEntry.kind === "batch") {
          acceptedEntries.push(...record.undoEntry.entries);
        } else {
          acceptedEntries.push(record.undoEntry);
        }
      }
    }
    if (acceptedRecords.length === 0) return 0;
    const acceptedIds = new Set(acceptedRecords.map((r) => r.proposal.id));
    for (let i = pendingRecords.length - 1; i >= 0; i -= 1) {
      const record = pendingRecords[i]!;
      if (!acceptedIds.has(record.proposal.id)) continue;
      pendingRecords.splice(i, 1);
      const updated: OfficeEditProposal = { ...record.proposal, status: "accepted" };
      proposalById.set(updated.id, updated);
      const histIdx = allProposals.findIndex((p) => p.id === updated.id);
      if (histIdx >= 0) allProposals[histIdx] = updated;
    }
    if (acceptedEntries.length === 1) {
      pushUndo(acceptedEntries[0]!);
    } else if (acceptedEntries.length > 1) {
      pushUndo({ kind: "batch", entries: acceptedEntries });
    }
    isDirty = true;
    notify();
    return acceptedRecords.length;
  }

  function rejectAllProposals(batchId?: string): number {
    const indices: number[] = [];
    for (let i = 0; i < pendingRecords.length; i += 1) {
      const record = pendingRecords[i]!;
      if (!batchId || record.proposal.batchId === batchId) {
        indices.push(i);
      }
    }
    if (indices.length === 0) return 0;

    // Roll back strictly in reverse (LIFO) order so snapshots restore cleanly.
    const removed = new Set(indices);
    let earliestBytesOrigIdx = -1;
    for (let i = 0; i < indices.length; i += 1) {
      const idx = indices[i]!;
      const record = pendingRecords[idx]!;
      const updated: OfficeEditProposal = { ...record.proposal, status: "rejected" };
      proposalById.set(updated.id, updated);
      const histIdx = allProposals.findIndex((p) => p.id === updated.id);
      if (histIdx >= 0) allProposals[histIdx] = updated;
      if (earliestBytesOrigIdx < 0 && record.rollback?.kind === "bytes") {
        earliestBytesOrigIdx = idx;
      }
    }

    const remainingWithOrigIdx: Array<{ origIdx: number; record: PendingProposalRecord }> = [];
    for (let i = 0; i < pendingRecords.length; i += 1) {
      if (!removed.has(i)) {
        remainingWithOrigIdx.push({ origIdx: i, record: pendingRecords[i]! });
      }
    }

    if (earliestBytesOrigIdx >= 0) {
      // Restore the earliest bytes snapshot directly (single rebuild), then roll back
      // any rejected cell-level proposals that came strictly before it (LIFO),
      // and replay only surviving proposals that originally came AFTER that snapshot.
      applyRollback(pendingRecords[earliestBytesOrigIdx]!.rollback);
      for (let i = indices.length - 1; i >= 0; i -= 1) {
        const idx = indices[i]!;
        if (idx >= earliestBytesOrigIdx) continue;
        applyRollback(pendingRecords[idx]!.rollback);
      }
      const replayStartIdx = remainingWithOrigIdx.findIndex(
        (entry) => entry.origIdx > earliestBytesOrigIdx,
      );
      pendingRecords.length = 0;
      pendingRecords.push(...remainingWithOrigIdx.map((entry) => entry.record));
      if (replayStartIdx >= 0) {
        replayPendingFrom(replayStartIdx);
      }
    } else {
      // All rejected proposals are fast in-memory cell rollbacks (LIFO order).
      const toRollback = indices.map((idx) => pendingRecords[idx]!.rollback);
      for (let i = toRollback.length - 1; i >= 0; i -= 1) {
        applyRollback(toRollback[i] ?? null);
      }
      pendingRecords.length = 0;
      pendingRecords.push(...remainingWithOrigIdx.map((entry) => entry.record));
    }

    notify();
    return indices.length;
  }

  function applyAtomicUndo(entry: AtomicUndoEntry, direction: "undo" | "redo"): boolean {
    if (entry.kind === "cells") {
      applyCellSnapshots(
        entry.workbookSheetIndex,
        direction === "undo" ? entry.before : entry.after,
        entry.styleOnly,
        entry.recalculate,
      );
      return true;
    }
    const hooks = getHooks();
    if (!hooks) return false;
    return hooks.restoreWorkbookFromBytes(
      direction === "undo" ? entry.beforeBytes : entry.afterBytes,
      { activeSheetIndex: entry.activeSheetIndex },
    );
  }

  function undo(): boolean {
    if (undoStack.length > 0) {
      const entry = undoStack.pop()!;
      if (entry.kind === "batch") {
        let ok = true;
        for (let i = entry.entries.length - 1; i >= 0; i -= 1) {
          if (!applyAtomicUndo(entry.entries[i]!, "undo")) {
            ok = false;
            break;
          }
        }
        if (ok) {
          redoStack.push(entry);
          notify();
          return true;
        }
        undoStack.push(entry);
        return false;
      }
      if (applyAtomicUndo(entry, "undo")) {
        redoStack.push(entry);
        notify();
        return true;
      }
      undoStack.push(entry);
      return false;
    }
    if (controller.canUndo) {
      controller.undo();
      notify();
      return true;
    }
    return false;
  }

  function redo(): boolean {
    if (redoStack.length > 0) {
      const entry = redoStack.pop()!;
      if (entry.kind === "batch") {
        let ok = true;
        for (let i = 0; i < entry.entries.length; i += 1) {
          if (!applyAtomicUndo(entry.entries[i]!, "redo")) {
            ok = false;
            break;
          }
        }
        if (ok) {
          undoStack.push(entry);
          notify();
          return true;
        }
        redoStack.push(entry);
        return false;
      }
      if (applyAtomicUndo(entry, "redo")) {
        undoStack.push(entry);
        notify();
        return true;
      }
      redoStack.push(entry);
      return false;
    }
    if (controller.canRedo) {
      controller.redo();
      notify();
      return true;
    }
    return false;
  }

  async function toBytes(exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> {
    throwIfAborted(exportOptions.signal);
    const bytes = captureSavedBytes();
    if (!bytes) {
      throw new Error("No workbook bytes are available to export.");
    }
    throwIfAborted(exportOptions.signal);
    return bytes;
  }

  async function saveToLocal(saveOptions: OfficeSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> {
    throwIfAborted(saveOptions.signal);
    const bytes = await toBytes({ mode: saveOptions.mode, signal: saveOptions.signal });
    const fileName = saveOptions.fileName ?? options.fileName ?? controller.displayFileName;
    const result = await saveXlsxBytesToLocal(bytes, { ...saveOptions, fileName });
    if (result.method !== "headless-noop") {
      isDirty = false;
      notify();
    }
    return result;
  }

  return {
    format: "xlsx",
    get sourceFormat() { return controller.sourceFormat; },
    defaultExportFormat: "xlsx",
    get isConvertedFromLegacy() { return controller.isConvertedFromLegacy ?? false; },
    pendingProposals: pendingProposalsRef,
    getState: buildState,
    subscribe(listener) {
      listeners.add(listener);
      return () => {
        listeners.delete(listener);
      };
    },
    getAgentTools(): readonly OfficeAgentToolDefinition[] {
      return XLSX_AGENT_TOOLS;
    },
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo,
    redo,
    toBytes,
    saveToLocal,
    getProposals(): readonly OfficeEditProposal[] {
      return [...allProposals];
    },
    clearResolvedProposals(): void {
      const pendingIds = new Set(pendingRecords.map((r) => r.proposal.id));
      for (let i = allProposals.length - 1; i >= 0; i -= 1) {
        if (!pendingIds.has(allProposals[i]!.id)) {
          proposalById.delete(allProposals[i]!.id);
          allProposals.splice(i, 1);
        }
      }
      notify();
    },
  };
}

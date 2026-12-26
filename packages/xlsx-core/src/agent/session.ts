import {
  saveBytesToLocal,
  type OfficeAgentErrorCode,
  type OfficeDocumentRevision,
  type OfficeObjectReference,
} from "@arcships/office-interaction";
import type { Workbook, Worksheet } from "@arcships/duke-sheets-wasm";
import { DOMParser as XmldomParser, Node as XmldomNode, XMLSerializer as XmldomSerializer } from "@xmldom/xmldom";
import { columnLabel, rangeToA1 } from "../core";
import {
  addWorkbookConditionalFormatRule,
  addWorkbookTable,
  createConditionalFormatRuleFromDraft,
  mergeWorkbookSheetAuthoringAssets,
  normalizeWorkbookDefinedNames,
  setWorkbookCellComment,
  setWorkbookDataValidation,
  setWorkbookFreezePanes,
  type XlsxCellCommentInput,
} from "../authoring";
import {
  changeWorkbookChartType,
  insertWorkbookChart,
  isWorksheetTabListed,
  loadWorkbookChartAssets,
  updateWorkbookChartAnchor,
  updateWorkbookChartDefinition,
  type WorkbookChartAssets,
} from "../charts";
import {
  mergeWorkbookImageAssets,
  normalizeWorkbookTableMetadata,
  parseA1RangeReference,
  parseDispImgFormula,
  parseWorkbookImageAssets,
  rectToImageAnchor,
  resolveOfficeColumnWidthPixels,
  resolveOfficeDefaultColumnWidthPixels,
  resolveWorksheetDefaultRowHeightPixels,
  resolveWorksheetHiddenCols,
  resolveWorksheetHiddenRows,
  resolveWorksheetMergeMetadata,
  revokeWorkbookImageAssets,
  setWorkbookCellImage,
  type WorkbookImageAssets,
  type WorkbookImageSheetOrigin,
} from "../images";
import { toDefinedNameSummary } from "../defined-names";
import { resolveWorksheetPrintState } from "../print";
import { safeCalculate } from "../safe-calculate";
import { normalizeTypedDateCells } from "../typed-dates";
import { trackXlsxWorkbookLifetime } from "../workbook-lifetime";
import { initWasm, type XlsxWasmSource } from "../wasm";
import type {
  XlsxCellAddress,
  XlsxCellRange,
  XlsxCellStyleInput,
  XlsxChart,
  XlsxChartFamily,
  XlsxChartInsertInput,
  XlsxConditionalFormatDraft,
  XlsxDataValidation,
  XlsxDataValidationInput,
  XlsxDefinedName,
  XlsxFreezePanes,
  XlsxImageRect,
  XlsxSheetData,
  XlsxSheetVisibility,
  XlsxTable,
  XlsxTableCreateInput,
} from "../types";
import {
  boundingRangeForCells,
  buildXlsxCellStyleInputFromArgs,
  computeXlsxCellDiffs,
  createXlsxAgentId,
  expandRangeCells,
  formatXlsxDiffPreview,
  normalizeXlsxAgentCell,
  normalizeXlsxAgentRange,
} from "./helpers";
import { XLSX_AGENT_TOOLS, getXlsxAgentToolDefinition, validateXlsxAgentToolCall } from "./tools";
import type {
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  XlsxAgentCellSnapshot,
  XlsxAgentProposalMetadata,
} from "./types";

const XLSX_MIME_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
const DEFAULT_SAVE_FILE_NAME = "workbook.xlsx";
const DEFAULT_READ_MAX_CELLS = 2000;
const DEFAULT_WRITE_MAX_CELLS = 10000;
const DEFAULT_ROW_HEIGHT_PX = 20;
const MIN_ROW_HEIGHT_PX = 16;
const DEFAULT_ZOOM_SCALE = 100;
const RANGE_REF_PATTERN = /^(?:'(?:[^']|'')+'|[^!]+)?!?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?$/;

export interface XlsxAgentCellMutationSnapshot {
  row: number;
  col: number;
  a1: string;
  formula: string | null;
  value: unknown;
  style: XlsxCellStyleInput | Record<string, unknown> | null;
}

export interface XlsxAgentRecalculateResult {
  calculated: boolean;
  safeToRefresh: boolean;
  skipReason?: string | null;
}

/**
 * Seam between the framework-neutral XLSX Agent session engine and either a
 * Vue `XlsxViewerController` adapter or an in-memory headless `Workbook` driver.
 */
export interface XlsxAgentDriver {
  getWorkbook(): Workbook | null;
  getImageAssets(): WorkbookImageAssets | null;
  getChartAssets(): WorkbookChartAssets | null;
  getSheets(): readonly XlsxSheetData[];
  getActiveSheetIndex(): number;
  getRevision(): string | number;
  getDocumentId(): string;
  getFileName?(): string | undefined;
  getSourceFormat?(): string | undefined;
  getDefaultExportFormat?(): "xlsx" | undefined;
  isConvertedFromLegacy?(): boolean;
  createSavedWorkbookBytes(reportSanitizationWarning?: boolean): Uint8Array;
  recalculateInPlace(): XlsxAgentRecalculateResult;
  refreshWorkbookState(): void;
  restoreWorkbookFromBytes(bytes: Uint8Array, options?: { activeSheetIndex?: number }): boolean;
  getSheetByIndex(sheetIndex: number): XlsxSheetData | null;
  bumpRevision(): void;
  getActiveSheet?(): XlsxSheetData | null;
  setActiveSheetIndex?(index: number): void;
  getSheetCharts?(sheetIndex: number): readonly XlsxChart[];
  getChartById?(chartId: string): XlsxChart | null;
  getSelectedChartId?(): string | null;
  getTables?(): readonly XlsxTable[];
  getDefinedNames?(): readonly XlsxDefinedName[];
  addConditionalFormatRule?(draft: XlsxConditionalFormatDraft): boolean;
  insertChart?(input: XlsxChartInsertInput): XlsxChart | null;
  updateChart?(chartId: string, patch: Partial<XlsxChart>): boolean;
  changeChartType?(chartId: string, chartTypeId: string): boolean;
  setChartRect?(chartId: string, rect: XlsxImageRect): boolean;
  createTable?(input: XlsxTableCreateInput): XlsxTable | null;
  setDataValidation?(range: XlsxCellRange, input: XlsxDataValidationInput | null): boolean;
  setFreezePanes?(freeze: XlsxFreezePanes | null): boolean;
  setCellComment?(cell: XlsxCellAddress, input: XlsxCellCommentInput | null): boolean;
  canControllerUndo?(): boolean;
  canControllerRedo?(): boolean;
  controllerUndo?(): boolean | void;
  controllerRedo?(): boolean | void;
  dispose?(): Promise<void> | void;
}

export interface XlsxDriverSessionOptions {
  /** Default document identifier for ObjectReference targets. */
  documentId?: string;
  /** Default file name for `saveToLocal`. */
  fileName?: string;
  /** Maximum number of undo entries tracked by the session. */
  maxUndoEntries?: number;
}

export interface XlsxHeadlessAgentSession extends OfficeEditableSession<"xlsx"> {
  /** All tracked proposals in chronological order. */
  getProposals(): readonly OfficeEditProposal[];
  /** Clear accepted/rejected proposal history (keeps pending proposals). */
  clearResolvedProposals(): void;
  /** Return the current document revision metadata. */
  getDocumentRevision(): OfficeDocumentRevision;
  /** Dispose the session and release any driver-owned resources. */
  dispose(): Promise<void>;
}

export type XlsxHeadlessSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | {
      bytes: Uint8Array | ArrayBuffer;
      fileName?: string;
      wasmSource?: XlsxWasmSource;
    };

export interface XlsxHeadlessSessionOptions extends XlsxDriverSessionOptions {
  /** Optional WASM binary/URL/Module source forwarded to `initWasm`. */
  wasmSource?: XlsxWasmSource;
  /** Include hidden/veryHidden sheets in the session sheet list. */
  showHiddenSheets?: boolean;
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

function createCodedError(code: OfficeAgentErrorCode, message: string): Error & { code: OfficeAgentErrorCode } {
  const err = new Error(message) as Error & { code: OfficeAgentErrorCode };
  err.code = code;
  return err;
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

function decodeBase64Bytes(base64: string): Uint8Array {
  if (typeof atob === "function") {
    const binary = atob(base64);
    const out = new Uint8Array(binary.length);
    for (let i = 0; i < binary.length; i += 1) {
      out[i] = binary.charCodeAt(i);
    }
    return out;
  }
  const BufferCtor = (globalThis as { Buffer?: { from(input: string, enc: string): Uint8Array } }).Buffer;
  if (BufferCtor) {
    return toExactUint8Array(BufferCtor.from(base64, "base64"));
  }
  throw new Error("Base64 decoding is unavailable in this environment.");
}

function isZipWorkbook(bytes: Uint8Array): boolean {
  return bytes.byteLength >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b;
}

function isCsvFileName(fileName?: string): boolean {
  return typeof fileName === "string" && /\.csv$/i.test(fileName.trim());
}

function decodeCsvText(bytes: Uint8Array): string {
  if (bytes.byteLength >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le", { fatal: true }).decode(bytes);
  }
  if (bytes.byteLength >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be", { fatal: true }).decode(bytes);
  }
  return new TextDecoder("utf-8", { fatal: true }).decode(bytes);
}

function normalizeVisibility(raw: unknown): XlsxSheetVisibility {
  const value = typeof raw === "string" ? raw.trim().toLowerCase() : "";
  if (value === "veryhidden" || value === "very_hidden") return "veryHidden";
  if (value === "hidden") return "hidden";
  return "visible";
}

function normalizeRange(range: XlsxCellRange): XlsxCellRange {
  return {
    start: {
      row: Math.max(0, Math.min(range.start.row, range.end.row)),
      col: Math.max(0, Math.min(range.start.col, range.end.col)),
    },
    end: {
      row: Math.max(0, Math.max(range.start.row, range.end.row)),
      col: Math.max(0, Math.max(range.start.col, range.end.col)),
    },
  };
}

function formatListValidationSource(raw: string | undefined): string {
  const trimmed = raw?.trim() ?? "";
  if (!trimmed) return "";
  if (trimmed.startsWith("=")) return trimmed.slice(1).trim();
  if (trimmed.startsWith("\"") && trimmed.endsWith("\"") && trimmed.length >= 2) return trimmed;
  if (RANGE_REF_PATTERN.test(trimmed)) return trimmed;
  return `"${trimmed.replace(/"/g, "\"\"")}"`;
}

function ensureXmlGlobals(): void {
  const scope = globalThis as Record<string, unknown>;
  if (typeof scope.DOMParser === "undefined") {
    scope.DOMParser = XmldomParser;
  }
  if (typeof scope.XMLSerializer === "undefined") {
    scope.XMLSerializer = XmldomSerializer;
  }
  if (typeof scope.Node === "undefined") {
    scope.Node = XmldomNode;
  }
}

function attachAsyncDispose(target: object, dispose: () => Promise<void>): void {
  const asyncDisposeSym = (Symbol as typeof Symbol & { asyncDispose?: symbol }).asyncDispose;
  if (typeof asyncDisposeSym === "symbol") {
    Object.defineProperty(target, asyncDisposeSym, {
      configurable: true,
      enumerable: false,
      value: () => dispose(),
    });
  }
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
 * Create a zero-Vue XLSX Agent session backed by any `XlsxAgentDriver`.
 */
export function createXlsxAgentSessionFromDriver(
  driver: XlsxAgentDriver,
  options: XlsxDriverSessionOptions = {},
): XlsxHeadlessAgentSession {
  const maxUndoEntries = Math.max(1, options.maxUndoEntries ?? 50);
  const listeners = new Set<(state: OfficeEditableSessionState) => void>();
  const pendingRecords: PendingProposalRecord[] = [];
  const allProposals: OfficeEditProposal[] = [];
  const proposalById = new Map<string, OfficeEditProposal>();
  const undoStack: UndoEntry[] = [];
  const redoStack: UndoEntry[] = [];
  let isDirty = false;
  let disposed = false;
  let mutationCounter = 0;
  let txnQueue: Promise<void> = Promise.resolve();

  function getDocumentId(): string {
    return options.documentId
      ?? driver.getDocumentId()
      ?? driver.getFileName?.()
      ?? "xlsx-document";
  }

  function currentRevisionString(): string {
    return String(driver.getRevision() ?? mutationCounter);
  }

  function getDocumentRevision(): OfficeDocumentRevision {
    return {
      format: "xlsx",
      documentId: getDocumentId(),
      revision: currentRevisionString(),
    };
  }

  function buildState(): OfficeEditableSessionState {
    const pending = pendingRecords.map((record) => record.proposal);
    return {
      format: "xlsx",
      sourceFormat: driver.getSourceFormat?.(),
      defaultExportFormat: driver.getDefaultExportFormat?.() ?? "xlsx",
      isConvertedFromLegacy: driver.isConvertedFromLegacy?.() ?? false,
      isDirty,
      canUndo: !disposed && (undoStack.length > 0 || driver.canControllerUndo?.() === true),
      canRedo: !disposed && (redoStack.length > 0 || driver.canControllerRedo?.() === true),
      pendingProposals: pending,
    };
  }

  function notify(): void {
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
    return driver.getWorkbook();
  }

  function resolveTargetSheet(args: Readonly<Record<string, unknown>>, refSheetName?: string): {
    sheet: XlsxSheetData;
    visibleIndex: number;
  } | null {
    const sheets = driver.getSheets() ?? [];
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

    const activeIdx = driver.getActiveSheetIndex() ?? 0;
    const active = driver.getActiveSheet?.() ?? sheets[activeIdx] ?? sheets[0];
    if (!active) return null;
    const foundIdx = sheets.findIndex((s) => s.workbookSheetIndex === active.workbookSheetIndex);
    return { sheet: active, visibleIndex: foundIdx >= 0 ? foundIdx : activeIdx };
  }

  function withWorksheet<T>(
    workbookSheetIndex: number,
    fn: (worksheet: Worksheet, workbook: Workbook) => T,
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
    const previousIndex = driver.getActiveSheetIndex();
    const switched = targetVisibleIndex !== previousIndex
      && typeof driver.setActiveSheetIndex === "function";
    if (switched) {
      driver.setActiveSheetIndex!(targetVisibleIndex);
    }
    try {
      return fn();
    } finally {
      if (switched) {
        driver.setActiveSheetIndex!(previousIndex);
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
    if (recalculate) {
      driver.recalculateInPlace();
    }
    driver.refreshWorkbookState();
  }

  function captureSavedBytes(): Uint8Array | null {
    try {
      return toExactUint8Array(driver.createSavedWorkbookBytes(false));
    } catch {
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
  }

  function pushUndo(entry: UndoEntry): void {
    undoStack.push(entry);
    while (undoStack.length > maxUndoEntries) {
      undoStack.shift();
    }
    redoStack.length = 0;
  }

  function getSheetCharts(visibleSheetIndex: number): readonly XlsxChart[] {
    if (typeof driver.getSheetCharts === "function") {
      return driver.getSheetCharts(visibleSheetIndex);
    }
    const sheet = driver.getSheetByIndex(visibleSheetIndex);
    if (!sheet) return [];
    return driver.getChartAssets()?.chartsByWorkbookSheetIndex[sheet.workbookSheetIndex] ?? [];
  }

  function getChartById(chartId: string): XlsxChart | null {
    if (typeof driver.getChartById === "function") {
      return driver.getChartById(chartId);
    }
    const chartAssets = driver.getChartAssets();
    if (!chartAssets) return null;
    for (const sheetCharts of chartAssets.chartsByWorkbookSheetIndex) {
      const match = sheetCharts.find((c) => c.id === chartId);
      if (match) return match;
    }
    return null;
  }

  // ── Tool Execution ────────────────────────────────────────────────

  function executeReadWorkbookSummary(args: Readonly<Record<string, unknown>>): OfficeAgentToolCallResult {
    const includeCharts = args.includeCharts !== false;
    const includeTables = args.includeTables !== false;
    const includeNamedRanges = args.includeNamedRanges !== false;
    const activeIndex = driver.getActiveSheetIndex();

    const sheets = (driver.getSheets() ?? []).map((sheet, index) => {
      const hasUsed = sheet.maxUsedRow >= 0 && sheet.maxUsedCol >= 0;
      const usedRange = hasUsed
        ? rangeToA1({
            start: { row: Math.max(0, sheet.minUsedRow), col: Math.max(0, sheet.minUsedCol) },
            end: { row: sheet.maxUsedRow, col: sheet.maxUsedCol },
          })
        : null;
      const charts = getSheetCharts(index);
      const sheetTableMeta = includeTables
        ? driver.getImageAssets()?.tableMetadataByWorkbookSheetIndex?.[sheet.workbookSheetIndex]
        : undefined;
      const tables = includeTables
        ? (sheetTableMeta
            ? sheetTableMeta.map((t) => ({
                name: t.name,
                range: t.reference || (t.start && t.end ? rangeToA1({ start: t.start, end: t.end }) : ""),
                columnCount: t.columns?.length ?? 0,
              }))
            : index === activeIndex
              ? (driver.getTables?.() ?? []).map((t) => ({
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
      fileName: driver.getFileName?.() ?? options.fileName ?? DEFAULT_SAVE_FILE_NAME,
      activeSheetIndex: activeIndex,
      sheetCount: sheets.length,
      sheets,
      hasPivotTable: sheets.some((s) => Boolean(s.hasPivotTable)),
    };

    if (includeNamedRanges) {
      const sheetsList = driver.getSheets() ?? [];
      const definedNames = driver.getDefinedNames?.()
        ?? normalizeWorkbookDefinedNames(getWorkbook()?.namedRanges ?? []).map((entry) =>
          toDefinedNameSummary(entry, sheetsList),
        );
      summary.namedRanges = definedNames.map((dn) => ({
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

        const calcOutcome = driver.recalculateInPlace();
        const recalculated = calcOutcome.calculated;
        driver.refreshWorkbookState();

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
        driver.refreshWorkbookState();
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
        const ok = driver.addConditionalFormatRule
          ? withActiveSheet(target.visibleIndex, () => driver.addConditionalFormatRule!(draft))
          : false;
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
          const existing = getChartById(chartIdArg);
          if (!existing) {
            return { error: `Chart "${chartIdArg}" not found.` };
          }
          const targetSheetIndex = existing.sheetIndex ?? driver.getActiveSheetIndex();
          const targetSheet = driver.getSheetByIndex(targetSheetIndex) ?? driver.getActiveSheet?.() ?? null;
          if (!targetSheet) {
            return { error: "Target worksheet for chart not found." };
          }
          const originalChartPath = existing.chartPath;
          let activeChartId = existing.id;

          if (typeof args.chartType === "string" && args.chartType.trim()) {
            const changed = driver.changeChartType
              ? driver.changeChartType(activeChartId, args.chartType.trim())
              : false;
            if (!changed) {
              return { error: `Failed to change chart type to "${args.chartType.trim()}".` };
            }
            const refreshed = getSheetCharts(targetSheetIndex)
              .find((c) => c.chartPath === originalChartPath);
            if (refreshed) {
              activeChartId = refreshed.id;
            } else {
              const selectedChartId = driver.getSelectedChartId?.();
              if (selectedChartId) {
                activeChartId = selectedChartId;
              }
            }
          }

          if (typeof args.title === "string") {
            driver.updateChart?.(activeChartId, { title: args.title });
          }

          if (args.bounds && typeof args.bounds === "object") {
            const bounds = args.bounds as Partial<XlsxImageRect>;
            const current = getChartById(activeChartId);
            if (current && typeof driver.setChartRect === "function") {
              driver.setChartRect(activeChartId, {
                left: Number(bounds.left ?? 0),
                top: Number(bounds.top ?? 0),
                width: Number(bounds.width ?? 400),
                height: Number(bounds.height ?? 260),
              });
            }
          }

          const updated = getChartById(activeChartId);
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

        const normRange = args.range ? normalizeXlsxAgentRange(String(args.range)) : null;
        if (args.range && !normRange) {
          return { error: `Invalid range reference: "${String(args.range)}"` };
        }
        const target = resolveTargetSheet(args, normRange?.sheetName);
        if (!target) {
          return { error: "Target worksheet not found." };
        }
        const family = (args.family ?? "bar") as XlsxChartFamily;
        const inserted = driver.insertChart
          ? withActiveSheet(target.visibleIndex, () => driver.insertChart!({
              family,
              hasHeaderColumn: args.hasHeaderColumn !== false,
              hasHeaderRow: args.hasHeaderRow !== false,
              range: normRange?.range,
              title: typeof args.title === "string" ? args.title : undefined,
            }))
          : null;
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
        const table = driver.createTable
          ? withActiveSheet(target.visibleIndex, () => driver.createTable!({
              hasHeaders: args.hasHeaders !== false,
              name: typeof args.name === "string" ? args.name : undefined,
              range: normRange.range,
              styleName: typeof args.styleName === "string" ? args.styleName : undefined,
            }))
          : null;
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
          const assets = driver.getImageAssets();
          if (assets?.archive) {
            const nextValidations = setWorkbookDataValidation(
              assets,
              target.sheet.workbookSheetIndex,
              [normRange.range],
              null,
            );
            ok = Boolean(nextValidations);
            if (ok) {
              const sheetState = assets.sheetStatesByWorkbookSheetIndex[target.sheet.workbookSheetIndex];
              if (sheetState && nextValidations) {
                assets.sheetStatesByWorkbookSheetIndex[target.sheet.workbookSheetIndex] = {
                  ...sheetState,
                  dataValidations: nextValidations,
                };
              }
              driver.refreshWorkbookState();
            }
          } else if (driver.setDataValidation) {
            ok = withActiveSheet(target.visibleIndex, () =>
              driver.setDataValidation!(normRange.range, null),
            );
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
          ok = driver.setDataValidation
            ? withActiveSheet(target.visibleIndex, () =>
                driver.setDataValidation!(normRange.range, input),
              )
            : false;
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

        const ok = driver.setFreezePanes
          ? withActiveSheet(target.visibleIndex, () => driver.setFreezePanes!(nextFreeze))
          : false;
        if (!ok) {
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
        const ok = driver.setCellComment
          ? withActiveSheet(target.visibleIndex, () =>
              driver.setCellComment!(normCell.cell, input),
            )
          : false;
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
          imageBytes = decodeBase64Bytes(dataUrlMatch[2]!);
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
        const imageAssets = driver.getImageAssets();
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
        driver.recalculateInPlace();
        driver.refreshWorkbookState();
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
    return driver.restoreWorkbookFromBytes(rollback.beforeBytes, {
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

  async function executeAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const mode: OfficeEditApplyMode = txnOptions.mode ?? "review";
    const author = txnOptions.author?.trim() || "agent";
    const batchId = txn.id?.trim() || createXlsxAgentId("batch");

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "SESSION_DISPOSED",
        documentRevision: getDocumentRevision(),
      };
    }

    if (txn.expectedRevision !== undefined && txn.expectedRevision !== currentRevisionString()) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "REVISION_CONFLICT",
        documentRevision: getDocumentRevision(),
      };
    }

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
          errorCode: "INVALID_PARAMS",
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
          results.push({
            tool: call.tool,
            ok: false,
            errorCode: "TOOL_FAILED",
            error: outcome.error,
          });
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
          errorCode: "TOOL_FAILED",
          error: err instanceof Error ? err.message : String(err),
        });
      }
    }

    if (anyApplied) {
      driver.bumpRevision();
      notify();
    }

    return {
      batchId,
      applied: anyApplied,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
    };
  }

  function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const run = txnQueue.then(() => executeAgentTransaction(txn, txnOptions));
    txnQueue = run.then(
      () => undefined,
      () => undefined,
    );
    return run;
  }

  function acceptProposal(proposalId: string): boolean {
    if (disposed) return false;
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
    if (disposed) return false;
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
      driver.bumpRevision();
    }

    notify();
    return true;
  }

  function acceptAllProposals(batchId?: string): number {
    if (disposed) return 0;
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
    if (disposed) return 0;
    const indices: number[] = [];
    for (let i = 0; i < pendingRecords.length; i += 1) {
      const record = pendingRecords[i]!;
      if (!batchId || record.proposal.batchId === batchId) {
        indices.push(i);
      }
    }
    if (indices.length === 0) return 0;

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
      const toRollback = indices.map((idx) => pendingRecords[idx]!.rollback);
      for (let i = toRollback.length - 1; i >= 0; i -= 1) {
        applyRollback(toRollback[i] ?? null);
      }
      pendingRecords.length = 0;
      pendingRecords.push(...remainingWithOrigIdx.map((entry) => entry.record));
    }

    driver.bumpRevision();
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
    return driver.restoreWorkbookFromBytes(
      direction === "undo" ? entry.beforeBytes : entry.afterBytes,
      { activeSheetIndex: entry.activeSheetIndex },
    );
  }

  function undo(): boolean {
    if (disposed) return false;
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
          driver.bumpRevision();
          notify();
          return true;
        }
        undoStack.push(entry);
        return false;
      }
      if (applyAtomicUndo(entry, "undo")) {
        redoStack.push(entry);
        driver.bumpRevision();
        notify();
        return true;
      }
      undoStack.push(entry);
      return false;
    }
    if (driver.canControllerUndo?.()) {
      driver.controllerUndo?.();
      driver.bumpRevision();
      notify();
      return true;
    }
    return false;
  }

  function redo(): boolean {
    if (disposed) return false;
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
          driver.bumpRevision();
          notify();
          return true;
        }
        redoStack.push(entry);
        return false;
      }
      if (applyAtomicUndo(entry, "redo")) {
        undoStack.push(entry);
        driver.bumpRevision();
        notify();
        return true;
      }
      redoStack.push(entry);
      return false;
    }
    if (driver.canControllerRedo?.()) {
      driver.controllerRedo?.();
      driver.bumpRevision();
      notify();
      return true;
    }
    return false;
  }

  async function toBytes(exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> {
    if (disposed) {
      throw createCodedError("SESSION_DISPOSED", "XLSX agent session has been disposed.");
    }
    throwIfAborted(exportOptions.signal);
    const bytes = captureSavedBytes();
    if (!bytes) {
      throw new Error("No workbook bytes are available to export.");
    }
    throwIfAborted(exportOptions.signal);
    return bytes;
  }

  async function saveToLocal(saveOptions: OfficeSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> {
    if (disposed) {
      throw createCodedError("SESSION_DISPOSED", "XLSX agent session has been disposed.");
    }
    throwIfAborted(saveOptions.signal);
    const bytes = await toBytes({ mode: saveOptions.mode, signal: saveOptions.signal });
    const fileName = saveOptions.fileName ?? options.fileName ?? driver.getFileName?.();
    const result = await saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: ensureXlsxFileName(fileName),
      mimeType: saveOptions.mimeType?.trim() || XLSX_MIME_TYPE,
    });
    if (result.method !== "headless-noop") {
      isDirty = false;
      notify();
    }
    return result;
  }

  async function dispose(): Promise<void> {
    if (disposed) return;
    disposed = true;
    pendingRecords.length = 0;
    undoStack.length = 0;
    redoStack.length = 0;
    await driver.dispose?.();
    notify();
    listeners.clear();
  }

  const session: XlsxHeadlessAgentSession = {
    format: "xlsx",
    get sourceFormat() { return driver.getSourceFormat?.(); },
    defaultExportFormat: "xlsx",
    get isConvertedFromLegacy() { return driver.isConvertedFromLegacy?.() ?? false; },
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
    getDocumentRevision,
    dispose,
  };

  attachAsyncDispose(session, dispose);
  return session;
}

// ── Headless in-memory Workbook driver & factory ────────────────────

function createEmptyImageAssets(workbook: Workbook): WorkbookImageAssets {
  return {
    archive: {},
    chartsheetOrigins: Array.from({ length: workbook.chartsheetCount }, () => null as WorkbookImageSheetOrigin | null),
    formControlOriginsById: new Map(),
    formControlsByWorkbookSheetIndex: Array.from({ length: workbook.sheetCount }, () => []),
    imageOriginsById: new Map(),
    imagesByWorkbookSheetIndex: Array.from({ length: workbook.sheetCount }, () => []),
    namedCellStyleByName: {},
    objectUrls: [],
    shapeOriginsById: new Map(),
    shapesByWorkbookSheetIndex: Array.from({ length: workbook.sheetCount }, () => []),
    sheetPathsByWorkbookSheetIndex: [],
    sheetOrigins: Array.from({ length: workbook.sheetCount }, () => null as WorkbookImageSheetOrigin | null),
    sheetStatesByWorkbookSheetIndex: Array.from({ length: workbook.sheetCount }, () => null),
    styleById: {},
    tableMetadataByWorkbookSheetIndex: Array.from({ length: workbook.sheetCount }, () => []),
    tableStyleByName: {},
    themePalette: { colorsByIndex: {} },
  };
}

function buildHeadlessSheetList(
  workbook: Workbook,
  imageAssets: WorkbookImageAssets | null,
  showHiddenSheets: boolean,
): XlsxSheetData[] {
  const sheets: XlsxSheetData[] = [];
  const sheetStates = imageAssets?.sheetStatesByWorkbookSheetIndex;
  const themePalette = imageAssets?.themePalette ?? { colorsByIndex: {} };
  const styleById = imageAssets?.styleById ?? {};
  const namedCellStyleByName = imageAssets?.namedCellStyleByName ?? {};
  const tableStyleByName = imageAssets?.tableStyleByName ?? {};

  for (let index = 0; index < workbook.sheetCount; index += 1) {
    const worksheet = workbook.getSheet(index);
    try {
      const sheetState = sheetStates?.[index] ?? null;
      const visibility = normalizeVisibility(worksheet.visibility);
      if (!isWorksheetTabListed(visibility, showHiddenSheets)) continue;

      const printState = resolveWorksheetPrintState(sheetState, worksheet);
      const mergeMetadata = resolveWorksheetMergeMetadata(worksheet);
      const defaultColWidthPx = sheetState?.defaultColWidthPx
        ?? resolveOfficeDefaultColumnWidthPixels(null, sheetState?.columnDigitWidthPt);
      const defaultRowHeightPx = resolveWorksheetDefaultRowHeightPixels(
        worksheet,
        sheetState?.defaultRowHeightPx ?? DEFAULT_ROW_HEIGHT_PX,
      );
      const zoomScaleRaw = typeof sheetState?.zoomScale === "number"
        ? sheetState.zoomScale
        : typeof worksheet.zoomScale === "number"
          ? worksheet.zoomScale
          : DEFAULT_ZOOM_SCALE;
      const zoomScale = Math.min(400, Math.max(25, Math.round(zoomScaleRaw || DEFAULT_ZOOM_SCALE)));

      const rawUsedRange = worksheet.usedRange() as [number, number, number, number] | null;
      if (!rawUsedRange) {
        sheets.push({
          autoFilterRanges: sheetState?.autoFilterRanges ?? [],
          definedNames: sheetState?.definedNames ?? [],
          pivotTables: sheetState?.pivotTables ?? [],
          hasPivotTable: (sheetState?.pivotTables?.length ?? 0) > 0,
          slicers: sheetState?.slicers ?? [],
          cachedFormulaValues: sheetState?.cachedFormulaValues ?? {},
          cellStyleIds: sheetState?.cellStyleIds,
          columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
          columnDigitWidthPt: sheetState?.columnDigitWidthPt,
          colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
          colStyleIds: sheetState?.colStyleIds ?? {},
          conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
          hyperlinks: sheetState?.hyperlinks ?? [],
          comments: sheetState?.comments ?? [],
          dataValidations: sheetState?.dataValidations ?? [],
          ...printState,
          defaultColWidthPx,
          defaultRowHeightPx,
          freezePanes: sheetState?.freezePanes ?? null,
          hasHorizontalMerges: mergeMetadata.hasHorizontalMerges,
          hasVerticalMerges: mergeMetadata.hasVerticalMerges,
          maxHorizontalMergeEndCol: mergeMetadata.maxHorizontalMergeEndCol,
          maxVerticalMergeEndRow: mergeMetadata.maxVerticalMergeEndRow,
          mergedRegions: sheetState?.mergedRegions ?? [],
          hiddenCols: [],
          hiddenRows: [],
          minUsedCol: -1,
          minUsedRow: -1,
          maxUsedCol: -1,
          maxUsedRow: -1,
          name: worksheet.name,
          visibility,
          namedCellStyleByName,
          rowCount: 0,
          colCount: 0,
          rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
          rowStyleIds: sheetState?.rowStyleIds ?? {},
          rightToLeft: sheetState?.rightToLeft ?? false,
          styleById,
          sparklines: sheetState?.sparklines ?? [],
          tableStyleByName,
          visibleRows: [],
          visibleCols: [],
          colWidths: [],
          rowHeights: [],
          showGridLines: sheetState?.showGridLines ?? true,
          themePalette,
          workbookSheetIndex: index,
          zoomScale,
        });
        continue;
      }

      const [minRow, minCol, maxRow, maxCol] = rawUsedRange;
      const hiddenRows = resolveWorksheetHiddenRows(worksheet, maxRow);
      const hiddenCols = resolveWorksheetHiddenCols(worksheet, maxCol);
      const hiddenRowSet = new Set(hiddenRows);
      const hiddenColSet = new Set(hiddenCols);
      const visibleRows = Array.from({ length: maxRow + 1 }, (_, r) => r).filter((r) => !hiddenRowSet.has(r));
      const visibleCols = Array.from({ length: maxCol + 1 }, (_, c) => c).filter((c) => !hiddenColSet.has(c));
      const rowHeights = visibleRows.map((row) => {
        const h = worksheet.getRowHeight(row);
        return h !== undefined && h !== null
          ? Math.max(Math.round(h * 1.33), MIN_ROW_HEIGHT_PX)
          : sheetState?.rowHeightOverridesPx?.[row] ?? defaultRowHeightPx;
      });
      const colWidths = visibleCols.map((col) => {
        const w = worksheet.getColumnWidth(col);
        return w !== undefined && w !== null
          ? resolveOfficeColumnWidthPixels(w, sheetState?.columnDigitWidthPt)
          : sheetState?.colWidthOverridesPx?.[col] ?? defaultColWidthPx;
      });

      sheets.push({
        autoFilterRanges: sheetState?.autoFilterRanges ?? [],
        definedNames: sheetState?.definedNames ?? [],
        pivotTables: sheetState?.pivotTables ?? [],
        hasPivotTable: (sheetState?.pivotTables?.length ?? 0) > 0,
        slicers: sheetState?.slicers ?? [],
        cachedFormulaValues: sheetState?.cachedFormulaValues ?? {},
        cellStyleIds: sheetState?.cellStyleIds,
        columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
        columnDigitWidthPt: sheetState?.columnDigitWidthPt,
        colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
        colStyleIds: sheetState?.colStyleIds ?? {},
        conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
        hyperlinks: sheetState?.hyperlinks ?? [],
        comments: sheetState?.comments ?? [],
        dataValidations: sheetState?.dataValidations ?? [],
        ...printState,
        defaultColWidthPx,
        defaultRowHeightPx,
        freezePanes: sheetState?.freezePanes ?? null,
        hasHorizontalMerges: mergeMetadata.hasHorizontalMerges,
        hasVerticalMerges: mergeMetadata.hasVerticalMerges,
        maxHorizontalMergeEndCol: mergeMetadata.maxHorizontalMergeEndCol,
        maxVerticalMergeEndRow: mergeMetadata.maxVerticalMergeEndRow,
        mergedRegions: sheetState?.mergedRegions ?? [],
        hiddenCols,
        hiddenRows,
        minUsedCol: minCol,
        minUsedRow: minRow,
        maxUsedCol: maxCol,
        maxUsedRow: maxRow,
        name: worksheet.name,
        visibility,
        namedCellStyleByName,
        rowCount: visibleRows.length,
        colCount: visibleCols.length,
        rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
        rowStyleIds: sheetState?.rowStyleIds ?? {},
        rightToLeft: sheetState?.rightToLeft ?? false,
        showGridLines: sheetState?.showGridLines ?? true,
        styleById,
        sparklines: sheetState?.sparklines ?? [],
        tableStyleByName,
        themePalette,
        workbookSheetIndex: index,
        zoomScale,
        visibleRows,
        visibleCols,
        colWidths,
        rowHeights,
      });
    } finally {
      worksheet.free();
    }
  }

  return sheets;
}

function buildVisibleSheetIndexMap(sheets: readonly XlsxSheetData[]): Map<number, number> {
  return new Map(sheets.map((sheet, index) => [sheet.workbookSheetIndex, index]));
}

function parseWorkbookFromBytes(
  wasmModule: typeof import("@arcships/duke-sheets-wasm"),
  bytes: Uint8Array,
  isOle2Biff8: boolean,
): Workbook {
  const parseBytes = isZipWorkbook(bytes) && !isOle2Biff8
    ? normalizeTypedDateCells(bytes)
    : bytes;
  const initialWorkbook = trackXlsxWorkbookLifetime(wasmModule.Workbook.fromBytes(parseBytes));
  const calc = safeCalculate(initialWorkbook, {
    reparse: () => trackXlsxWorkbookLifetime(wasmModule.Workbook.fromBytes(parseBytes)),
  });
  if (calc.workbook !== initialWorkbook) {
    try {
      initialWorkbook.free();
    } catch {
      // Trapped WASM instance may reject free().
    }
  }
  return calc.workbook;
}

async function resolveHeadlessSource(
  source: XlsxHeadlessSessionSource,
): Promise<{ bytes: Uint8Array; fileName?: string; wasmSource?: XlsxWasmSource }> {
  if (source instanceof Uint8Array) {
    return { bytes: source };
  }
  if (source instanceof ArrayBuffer) {
    return { bytes: new Uint8Array(source) };
  }
  if (typeof Blob !== "undefined" && source instanceof Blob) {
    const ab = await source.arrayBuffer();
    const blobName = "name" in source && typeof (source as { name?: unknown }).name === "string"
      ? (source as { name: string }).name
      : undefined;
    return { bytes: new Uint8Array(ab), fileName: blobName };
  }
  if (source && typeof source === "object" && "bytes" in source) {
    const wrapped = source as {
      bytes: Uint8Array | ArrayBuffer;
      fileName?: string;
      wasmSource?: XlsxWasmSource;
    };
    const raw = wrapped.bytes instanceof Uint8Array
      ? wrapped.bytes
      : new Uint8Array(wrapped.bytes);
    return {
      bytes: raw,
      fileName: wrapped.fileName,
      wasmSource: wrapped.wasmSource,
    };
  }
  throw new TypeError("Unsupported XLSX session source.");
}

async function loadHeadlessWasm(
  wasmSource?: XlsxWasmSource,
): Promise<typeof import("@arcships/duke-sheets-wasm")> {
  if (wasmSource !== undefined) {
    try {
      return await initWasm(wasmSource);
    } catch {
      // Singleton WASM runtime already initialized; reuse it.
      return initWasm();
    }
  }
  return initWasm();
}

async function normalizeHeadlessSourceBytes(
  input: Uint8Array,
  fileName?: string,
): Promise<{
  bytes: Uint8Array;
  sourceFormat: string | undefined;
  defaultExportFormat: "xlsx";
  isConvertedFromLegacy: boolean;
  isOle2Biff8: boolean;
}> {
  const { inspectSpreadsheetSource, validateAndPrepareOle2Biff8 } = await import("../legacy/source-detector");
  const inspection = inspectSpreadsheetSource(input, fileName);
  const format = inspection.sourceFormat;

  if (format === "html-xls") {
    const { convertHtmlTableToXlsxBytes } = await import("../legacy/html-table-reader");
    return {
      bytes: convertHtmlTableToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      isOle2Biff8: false,
    };
  }
  if (format === "excel-xml-2003") {
    const { convertExcelXml2003ToXlsxBytes } = await import("../legacy/excel-xml2003");
    return {
      bytes: convertExcelXml2003ToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      isOle2Biff8: false,
    };
  }
  if (format === "ods" || format === "ots") {
    const { convertOdsToXlsxBytes } = await import("../odf/ods-reader");
    return {
      bytes: convertOdsToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      isOle2Biff8: false,
    };
  }
  if (format === "tsv" || format === "tab") {
    const { convertTsvToXlsxBytes } = await import("../legacy/tsv-reader");
    return {
      bytes: convertTsvToXlsxBytes(input, { delimiter: "\t" }),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      isOle2Biff8: false,
    };
  }
  if (inspection.isOle2Biff8) {
    const prepared = validateAndPrepareOle2Biff8(input);
    return {
      bytes: prepared.bytes,
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      isOle2Biff8: true,
    };
  }

  return {
    bytes: input,
    sourceFormat: format,
    defaultExportFormat: "xlsx",
    isConvertedFromLegacy: inspection.isConvertedFromLegacy,
    isOle2Biff8: false,
  };
}

/**
 * Open a spreadsheet source (`.xlsx`, `.xlsm`, `.xls`, `.et`, `.ett`, `.ods`,
 * `.ots`, `.csv`, `.tsv`, `.tab`, `.html`, `.xml`) directly in memory and
 * return a zero-Vue `XlsxHeadlessAgentSession`.
 */
export async function createXlsxAgentSession(
  source: XlsxHeadlessSessionSource,
  options: XlsxHeadlessSessionOptions = {},
): Promise<XlsxHeadlessAgentSession> {
  ensureXmlGlobals();
  const resolved = await resolveHeadlessSource(source);
  const wasmModule = await loadHeadlessWasm(options.wasmSource ?? resolved.wasmSource);
  const fileName = options.fileName ?? resolved.fileName;
  const showHiddenSheets = options.showHiddenSheets === true;

  let canonicalBytes: Uint8Array;
  let sourceFormat: string | undefined;
  let defaultExportFormat: "xlsx" = "xlsx";
  let isConvertedFromLegacy = false;
  let isOle2Biff8 = false;

  if (isCsvFileName(fileName)) {
    const csv = decodeCsvText(resolved.bytes);
    let csvWorkbook: Workbook | undefined;
    try {
      csvWorkbook = trackXlsxWorkbookLifetime(wasmModule.Workbook.fromCsvString(csv));
      canonicalBytes = toExactUint8Array(csvWorkbook.saveXlsxBytes());
    } finally {
      csvWorkbook?.free();
    }
    sourceFormat = "csv";
    defaultExportFormat = "xlsx";
    isConvertedFromLegacy = true;
  } else {
    const normalized = await normalizeHeadlessSourceBytes(resolved.bytes, fileName);
    canonicalBytes = normalized.bytes;
    sourceFormat = normalized.sourceFormat;
    defaultExportFormat = normalized.defaultExportFormat;
    isConvertedFromLegacy = normalized.isConvertedFromLegacy;
    isOle2Biff8 = normalized.isOle2Biff8;
  }

  let workbook: Workbook | null = parseWorkbookFromBytes(wasmModule, canonicalBytes, isOle2Biff8);
  let imageAssets: WorkbookImageAssets | null = isZipWorkbook(canonicalBytes) && !isOle2Biff8
    ? parseWorkbookImageAssets(canonicalBytes)
    : createEmptyImageAssets(workbook);
  let sheets: XlsxSheetData[] = buildHeadlessSheetList(workbook, imageAssets, showHiddenSheets);
  let chartAssets: WorkbookChartAssets | null = loadWorkbookChartAssets(
    workbook,
    imageAssets,
    buildVisibleSheetIndexMap(sheets),
    showHiddenSheets,
  );
  let activeSheetIndex = 0;
  let revision = 0;

  function patchSheetState(
    workbookSheetIndex: number,
    patch: Partial<NonNullable<WorkbookImageAssets["sheetStatesByWorkbookSheetIndex"][number]>>,
  ): void {
    if (!imageAssets) return;
    const prev = imageAssets.sheetStatesByWorkbookSheetIndex[workbookSheetIndex];
    if (prev) {
      imageAssets.sheetStatesByWorkbookSheetIndex[workbookSheetIndex] = { ...prev, ...patch };
    }
  }

  function refreshState(): void {
    if (!workbook) return;
    sheets = buildHeadlessSheetList(workbook, imageAssets, showHiddenSheets);
    chartAssets = loadWorkbookChartAssets(
      workbook,
      imageAssets,
      buildVisibleSheetIndexMap(sheets),
      showHiddenSheets,
    );
    if (activeSheetIndex >= sheets.length) {
      activeSheetIndex = Math.max(0, sheets.length - 1);
    }
  }

  function findChartById(chartId: string): XlsxChart | null {
    if (!chartAssets) return null;
    for (const sheetCharts of chartAssets.chartsByWorkbookSheetIndex) {
      const found = sheetCharts.find((c) => c.id === chartId);
      if (found) return found;
    }
    return null;
  }

  function readHeaderNames(workbookSheetIndex: number, range: XlsxCellRange): string[] {
    if (!workbook) return [];
    const ws = workbook.getSheet(workbookSheetIndex);
    try {
      const names: string[] = [];
      for (let col = range.start.col; col <= range.end.col; col += 1) {
        const val = ws.getFormattedValueAt(range.start.row, col)?.trim();
        names.push(val || `Column ${col - range.start.col + 1}`);
      }
      return names;
    } finally {
      ws.free();
    }
  }

  const driver: XlsxAgentDriver = {
    getWorkbook: () => workbook,
    getImageAssets: () => imageAssets,
    getChartAssets: () => chartAssets,
    getSheets: () => sheets,
    getActiveSheetIndex: () => activeSheetIndex,
    getActiveSheet: () => sheets[activeSheetIndex] ?? null,
    setActiveSheetIndex(index: number) {
      if (index >= 0 && index < sheets.length) {
        activeSheetIndex = index;
      }
    },
    getRevision: () => revision,
    getDocumentId: () => options.documentId ?? fileName ?? DEFAULT_SAVE_FILE_NAME,
    getFileName: () => fileName,
    getSourceFormat: () => sourceFormat,
    getDefaultExportFormat: () => defaultExportFormat,
    isConvertedFromLegacy: () => isConvertedFromLegacy,
    getSheetByIndex: (index) => sheets[index] ?? null,
    bumpRevision() {
      revision += 1;
    },
    getSheetCharts(visibleSheetIndex: number) {
      const sheet = sheets[visibleSheetIndex];
      if (!sheet || !chartAssets) return [];
      return chartAssets.chartsByWorkbookSheetIndex[sheet.workbookSheetIndex] ?? [];
    },
    getChartById: findChartById,
    getTables() {
      const active = sheets[activeSheetIndex];
      if (!active) return [];
      const meta = imageAssets?.tableMetadataByWorkbookSheetIndex[active.workbookSheetIndex];
      if (meta?.length) {
        return normalizeWorkbookTableMetadata(meta);
      }
      if (!workbook) return [];
      const ws = workbook.getSheet(active.workbookSheetIndex);
      try {
        const rawTables = (ws.tables ?? []) as Array<Record<string, unknown>>;
        return rawTables.flatMap((t, idx) => {
          const ref = typeof t.reference === "string" ? t.reference : "";
          const parsed = parseA1RangeReference(ref);
          if (!parsed) return [];
          const cols = Array.isArray(t.columns) ? t.columns : [];
          return [{
            name: typeof t.name === "string" ? t.name : `Table${idx + 1}`,
            displayName: typeof t.displayName === "string" ? t.displayName : `Table${idx + 1}`,
            reference: ref,
            start: parsed.start,
            end: parsed.end,
            headerRowCount: typeof t.headerRowCount === "number" ? t.headerRowCount : 1,
            totalsRowCount: typeof t.totalsRowCount === "number" ? t.totalsRowCount : 0,
            totalsRowShown: Boolean(t.totalsRowShown),
            columns: cols.map((c, ci) => ({
              id: typeof (c as { id?: unknown }).id === "number" ? (c as { id: number }).id : ci + 1,
              index: ci,
              name: typeof (c as { name?: unknown }).name === "string" ? (c as { name: string }).name : `Column ${ci + 1}`,
            })),
          }];
        });
      } finally {
        ws.free();
      }
    },
    getDefinedNames() {
      return normalizeWorkbookDefinedNames(workbook?.namedRanges ?? []).map((entry) =>
        toDefinedNameSummary(entry, sheets),
      );
    },
    createSavedWorkbookBytes() {
      if (!workbook) {
        throw new Error("No workbook is currently loaded.");
      }
      const raw = toExactUint8Array(workbook.saveXlsxBytes());
      const authored = mergeWorkbookSheetAuthoringAssets(raw, imageAssets?.archive ?? null);
      return mergeWorkbookImageAssets(authored, imageAssets, imageAssets?.sheetOrigins ?? []);
    },
    recalculateInPlace() {
      if (!workbook) {
        return { calculated: false, safeToRefresh: false, skipReason: "no-workbook" };
      }
      const outcome = safeCalculate(workbook);
      return {
        calculated: outcome.calculated,
        safeToRefresh: true,
        skipReason: outcome.skipReason,
      };
    },
    refreshWorkbookState: refreshState,
    restoreWorkbookFromBytes(bytes, restoreOptions) {
      let nextWorkbook: Workbook | null = null;
      let nextImageAssets: WorkbookImageAssets | null = null;
      try {
        nextWorkbook = parseWorkbookFromBytes(wasmModule, bytes, false);
        nextImageAssets = isZipWorkbook(bytes)
          ? parseWorkbookImageAssets(bytes)
          : createEmptyImageAssets(nextWorkbook);
        const nextSheets = buildHeadlessSheetList(nextWorkbook, nextImageAssets, showHiddenSheets);
        const nextChartAssets = loadWorkbookChartAssets(
          nextWorkbook,
          nextImageAssets,
          buildVisibleSheetIndexMap(nextSheets),
          showHiddenSheets,
        );
        const prevWorkbook = workbook;
        const prevImageAssets = imageAssets;
        workbook = nextWorkbook;
        imageAssets = nextImageAssets;
        sheets = nextSheets;
        chartAssets = nextChartAssets;
        if (
          typeof restoreOptions?.activeSheetIndex === "number"
          && restoreOptions.activeSheetIndex >= 0
          && restoreOptions.activeSheetIndex < nextSheets.length
        ) {
          activeSheetIndex = restoreOptions.activeSheetIndex;
        } else if (activeSheetIndex >= nextSheets.length) {
          activeSheetIndex = Math.max(0, nextSheets.length - 1);
        }
        revision += 1;
        revokeWorkbookImageAssets(prevImageAssets);
        if (prevWorkbook && prevWorkbook !== nextWorkbook) {
          try {
            prevWorkbook.free();
          } catch {
            // Best-effort cleanup.
          }
        }
        return true;
      } catch {
        revokeWorkbookImageAssets(nextImageAssets);
        if (nextWorkbook) {
          try {
            nextWorkbook.free();
          } catch {
            // Best-effort cleanup.
          }
        }
        return false;
      }
    },
    addConditionalFormatRule(draft) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !imageAssets) return false;
      const existing = sheet.conditionalFormatRules ?? [];
      const rule = createConditionalFormatRuleFromDraft(draft, draft.ranges, existing.length + 1);
      if (!rule) return false;
      const nextRules = addWorkbookConditionalFormatRule(imageAssets, sheet.workbookSheetIndex, rule);
      if (!nextRules) return false;
      patchSheetState(sheet.workbookSheetIndex, { conditionalFormatRules: nextRules });
      refreshState();
      return true;
    },
    setFreezePanes(freeze) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !imageAssets) return false;
      const next = freeze && (freeze.row > 0 || freeze.col > 0)
        ? { row: Math.max(0, Math.floor(freeze.row)), col: Math.max(0, Math.floor(freeze.col)) }
        : null;
      if (!setWorkbookFreezePanes(imageAssets, sheet.workbookSheetIndex, next)) return false;
      patchSheetState(sheet.workbookSheetIndex, { freezePanes: next });
      refreshState();
      return true;
    },
    setCellComment(cell, input) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !imageAssets) return false;
      const text = input?.text?.trim() ?? "";
      if (input && !text) return false;
      const comments = setWorkbookCellComment(
        imageAssets,
        sheet.workbookSheetIndex,
        cell,
        input ? { text, author: input.author?.trim() || undefined } : null,
      );
      if (!comments) return false;
      patchSheetState(sheet.workbookSheetIndex, { comments });
      refreshState();
      return true;
    },
    setDataValidation(range, input) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !imageAssets) return false;
      const normalizedRange = normalizeRange(range);
      let validation: XlsxDataValidation | null = null;
      if (input) {
        const listSource = input.validationType === "list"
          ? formatListValidationSource(input.listSource)
          : input.listSource?.trim();
        validation = {
          allowBlank: input.allowBlank ?? true,
          errorMessage: input.errorMessage?.trim() || undefined,
          errorStyle: "stop",
          inputMessage: input.inputMessage?.trim() || undefined,
          listSource: listSource || undefined,
          operator: input.operator,
          ranges: [normalizedRange],
          showDropdown: input.validationType === "list" ? input.showDropdown ?? true : undefined,
          showErrorAlert: true,
          showInputMessage: Boolean(input.inputMessage?.trim()),
          validationType: input.validationType,
          value1: input.validationType === "list" ? undefined : input.value1?.trim() || undefined,
          value2: input.validationType === "list" ? undefined : input.value2?.trim() || undefined,
        };
        if (!validation.listSource && !validation.value1 && !validation.value2) return false;
      }
      const nextValidations = setWorkbookDataValidation(
        imageAssets,
        sheet.workbookSheetIndex,
        [normalizedRange],
        validation,
      );
      if (!nextValidations) return false;
      patchSheetState(sheet.workbookSheetIndex, { dataValidations: nextValidations });
      refreshState();
      return true;
    },
    createTable(input) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !imageAssets || !input.range) return null;
      const range = normalizeRange(input.range);
      const hasHeaders = input.hasHeaders !== false;
      const columnNames = hasHeaders ? readHeaderNames(sheet.workbookSheetIndex, range) : [];
      const result = addWorkbookTable(imageAssets, sheet.workbookSheetIndex, {
        columnNames,
        hasHeaders,
        name: input.name,
        range,
        styleName: input.styleName,
      });
      if (!result) return null;
      refreshState();
      return result.table;
    },
    insertChart(input) {
      const sheet = sheets[activeSheetIndex];
      if (!sheet || !workbook || !imageAssets || !input.range) return null;
      const range = normalizeRange(input.range);
      const result = insertWorkbookChart(imageAssets, sheet.workbookSheetIndex, {
        family: input.family ?? "bar",
        hasHeaderColumn: input.hasHeaderColumn ?? true,
        hasHeaderRow: input.hasHeaderRow ?? true,
        range,
        sheetName: sheet.name,
        title: input.title,
      });
      if (!result) return null;
      refreshState();
      return chartAssets?.chartsByWorkbookSheetIndex[sheet.workbookSheetIndex]
        ?.find((chart) => chart.chartPath === result.chartPath) ?? null;
    },
    updateChart(chartId, patch) {
      if (!imageAssets || !chartAssets) return false;
      const ok = updateWorkbookChartDefinition(imageAssets, chartAssets, chartId, patch);
      if (ok) refreshState();
      return ok;
    },
    changeChartType(chartId, chartTypeId) {
      if (!imageAssets || !chartAssets) return false;
      const ok = changeWorkbookChartType(imageAssets, chartAssets, chartId, chartTypeId);
      if (ok) refreshState();
      return ok;
    },
    setChartRect(chartId, rect) {
      if (!imageAssets || !chartAssets) return false;
      const chart = findChartById(chartId);
      if (!chart) return false;
      const sheet = sheets[chart.sheetIndex] ?? sheets[activeSheetIndex];
      if (!sheet) return false;
      const anchor = rectToImageAnchor(rect, chart.anchor, {
        contentOffsetLeft: 0,
        contentOffsetTop: 0,
        getColumnWidthPx: (col) => sheet.colWidthOverridesPx[col] ?? sheet.defaultColWidthPx,
        getRowHeightPx: (row) => sheet.rowHeightOverridesPx[row] ?? sheet.defaultRowHeightPx,
      });
      const ok = updateWorkbookChartAnchor(imageAssets, chartAssets, chartId, anchor);
      if (ok) refreshState();
      return ok;
    },
    dispose() {
      revokeWorkbookImageAssets(imageAssets);
      imageAssets = null;
      chartAssets = null;
      sheets = [];
      const toFree = workbook;
      workbook = null;
      if (toFree) {
        try {
          toFree.free();
        } catch {
          // Best-effort cleanup.
        }
      }
    },
  };

  return createXlsxAgentSessionFromDriver(driver, {
    documentId: options.documentId,
    fileName,
    maxUndoEntries: options.maxUndoEntries,
  });
}

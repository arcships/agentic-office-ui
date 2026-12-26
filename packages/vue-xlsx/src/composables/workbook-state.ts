import { computed } from "vue";
import { formatOfficeMessage, officeMessagesEn } from "@arcships/office-interaction";
import type { Workbook } from "@arcships/xlsx-core";
import {
  getSheetsWasmModule,
  isWorksheetTabListed,
  loadWorkbookChartAssets,
  mergeWorkbookImageAssets,
  normalizeSpreadsheetToXlsxBytes,
  normalizeTypedDateCells,
  normalizeWorkbookTableMetadata,
  pxToSheetColumnWidth,
  resolveContentSheetAxisPixels,
  resolveOfficeColumnWidthPixels,
  resolveOfficeDefaultColumnWidthPixels,
  resolveWorksheetDefaultRowHeightPixels,
  resolveWorksheetHiddenCols,
  resolveWorksheetHiddenRows,
  resolveWorksheetMergeMetadata,
  resolveWorksheetPrintState,
  resolveSheetRowHeightPixels,
  revokeWorkbookImageAssets,
  safeCalculate,
  trackXlsxWorkbookLifetime,
  type SafeCalculateSkipReason,
  type XlsxAutoFilterRange,
  type XlsxCellRange,
  type XlsxCellTextRun,
  type XlsxCellHyperlink,
  type XlsxCellComment,
  type XlsxConditionalFormatRule,
  type XlsxDataValidation,
  type XlsxDefinedName,
  type XlsxFreezePanes,
  type XlsxPageBreak,
  type XlsxPageMargins,
  type XlsxPageSetup,
  type XlsxPivotTable,
  type XlsxPrintOptions,
  type XlsxPrintTitles,
  type XlsxResolvedCellStyle,
  type XlsxSelectionStatsQuery,
  type XlsxSelectionSummary,
  type XlsxSheetData,
  type XlsxSheetVisibility,
  type XlsxSlicer,
  type XlsxSparkline,
  type XlsxTable,
  type XlsxTableSortDirection,
  type XlsxTableStyleDefinition,
  type XlsxThemePalette,
  type XlsxRuntimeLimits,
  type XlsxWorkbookTab
} from "@arcships/xlsx-core";
import type { UseXlsxViewerControllerOptions } from "@arcships/xlsx-core";
import {
  DEFAULT_ROW_HEIGHT,
  DEFAULT_ZOOM_SCALE,
  DEFAULT_ZOOM_TAB_KEY,
  FORMULA_COUNT_THRESHOLD,
  MAX_ZOOM_SCALE,
  MIN_ROW_HEIGHT_PX,
  MIN_ZOOM_SCALE,
  XLSX_MIME_TYPE,
  CSV_MIME_TYPE,
  ZOOM_STEP,
  normalizeWorksheetVisibility,
  createAbortError,
  isAbortError,
  pushHistoryEntry,
  type HistoryEntry,
  type SnapshotHistoryEntry,
  type CellEditHistoryEntry,
  type RangeEditHistoryEntry
} from "./internal";
import { parseWorksheetDataValidations, parseWorksheetFreezePanes, parseWorksheetSheetProtection, parseA1RangeReference, rangeToA1, cellAddressToA1, normalizeRange } from "./selection";
import {
  XlsxFileSizeLimitExceededError,
  cloneBytes,
  createWorkbookTooLargeError,
  fileStem,
  pxToSheetRowHeight,
  preflightWorkbookBuffer,
  resolveDisplayFileName
} from "./formatting";
import { applyCellMutationState, resolveCellFallbackStyle } from "./internal";
import { captureSortableRows, sortSortableRows, sortableRowsMoved, writeSortedRows } from "./sorting";
import { loadWorkbookImageAssets } from "./image-assets";
import { downloadArrayBuffer, downloadBytes, downloadText } from "./clipboard";
import type { XlsxControllerContext } from "./internal";
import { loadVerifiedXlsxSource } from "@arcships/xlsx-core";

export {
  resolveDisplayFileName,
  XlsxFileSizeLimitExceededError,
  createWorkbookTooLargeError,
  preflightWorkbookBuffer,
  normalizeWorksheetVisibility
};

export function clampZoomScale(zoomScale: number) {
  if (!Number.isFinite(zoomScale)) {
    return DEFAULT_ZOOM_SCALE;
  }

  return Math.min(MAX_ZOOM_SCALE, Math.max(MIN_ZOOM_SCALE, Math.round(zoomScale)));
}

export function resolveDefaultZoomScale(activeTab: XlsxWorkbookTab | null, activeSheet: XlsxSheetData | null) {
  if (activeTab?.kind !== "sheet") {
    return DEFAULT_ZOOM_SCALE;
  }

  return clampZoomScale(activeSheet?.zoomScale ?? DEFAULT_ZOOM_SCALE);
}

export function resolveWorksheetZoomScale(
  worksheet: ReturnType<Workbook["getSheet"]>,
  sheetState?: Record<string, unknown> | null
) {
  const candidates = [
    typeof sheetState?.zoomScale === "number" ? sheetState.zoomScale : undefined,
    typeof worksheet.zoomScale === "number" ? worksheet.zoomScale : undefined
  ];
  const value = candidates.find((entry): entry is number => typeof entry === "number" && Number.isFinite(entry) && entry > 0);
  return clampZoomScale(value ?? DEFAULT_ZOOM_SCALE);
}

export function resolveNextZoomScale(currentZoomScale: number, direction: 1 | -1) {
  if (direction > 0) {
    return Math.min(
      MAX_ZOOM_SCALE,
      currentZoomScale % ZOOM_STEP === 0
        ? currentZoomScale + ZOOM_STEP
        : Math.ceil(currentZoomScale / ZOOM_STEP) * ZOOM_STEP
    );
  }

  return Math.max(
    MIN_ZOOM_SCALE,
    currentZoomScale % ZOOM_STEP === 0
      ? currentZoomScale - ZOOM_STEP
      : Math.floor(currentZoomScale / ZOOM_STEP) * ZOOM_STEP
  );
}

export { DEFAULT_ZOOM_TAB_KEY, MAX_ZOOM_SCALE, MIN_ZOOM_SCALE };

export function resolveSheetDisplayUsedRange(
  usedRange: [number, number, number, number],
  sheetState?: {
    maxContentCol?: number;
    maxContentRow?: number;
    maxHorizontalMergeEndCol?: number;
    maxVerticalMergeEndRow?: number;
    mergedRegions?: XlsxCellRange[];
    minContentCol?: number;
    minContentRow?: number;
  } | null
): [number, number, number, number] {
  const [minRow, minCol, maxRow, maxCol] = usedRange;
  const maxContentRow = sheetState?.maxContentRow ?? -1;
  const maxContentCol = sheetState?.maxContentCol ?? -1;
  const maxVerticalMergeEndRow = sheetState?.maxVerticalMergeEndRow ?? -1;
  const maxHorizontalMergeEndCol = sheetState?.maxHorizontalMergeEndCol ?? -1;
  const maxMeaningfulRow = Math.max(maxContentRow, maxVerticalMergeEndRow);
  const maxMeaningfulCol = Math.max(maxContentCol, maxHorizontalMergeEndCol);

  if (maxMeaningfulRow < 0 && maxMeaningfulCol < 0) {
    return usedRange;
  }

  return [
    sheetState?.minContentRow !== undefined && sheetState.minContentRow >= 0 ? Math.min(minRow, sheetState.minContentRow) : minRow,
    sheetState?.minContentCol !== undefined && sheetState.minContentCol >= 0 ? Math.min(minCol, sheetState.minContentCol) : minCol,
    maxMeaningfulRow >= 0
      ? (maxContentRow >= 0 ? Math.min(maxRow, maxMeaningfulRow) : Math.max(maxRow, maxMeaningfulRow))
      : maxRow,
    maxMeaningfulCol >= 0
      ? (maxContentCol >= 0 ? Math.min(maxCol, maxMeaningfulCol) : Math.max(maxCol, maxMeaningfulCol))
      : maxCol
  ];
}

/**
 * Runs of a sheet, or `undefined` when no cell is rich.
 *
 * Painters ask for the runs of every visible cell, so a plain sheet must not
 * even allocate an A1 key: `undefined` short-circuits that lookup.
 */
function hasRichTextCells(runs: Record<string, XlsxCellTextRun[]> | undefined) {
  return runs && Object.keys(runs).length > 0 ? runs : undefined;
}

/** Per-cell rotation/shrink flags, or `undefined` when every cell inherits. */
function hasCellTextLayouts(
  layouts: Record<string, { shrinkToFit?: boolean; textRotation?: number }> | undefined,
) {
  return layouts && Object.keys(layouts).length > 0 ? layouts : undefined;
}

export function buildSheetList(
  workbook: Workbook,
  sheetStatesByWorkbookSheetIndex?: Array<{
    autoFilterRanges?: XlsxAutoFilterRange[];
    cachedFormulaValues?: Record<string, string>;
    cellStyleIds?: Record<string, number>;
    cellTextLayouts?: Record<string, { shrinkToFit?: boolean; textRotation?: number }>;
    columnWidthCharacterWidthPx?: number;
    columnDigitWidthPt?: number;
    colWidthOverridesPx?: Record<number, number>;
    colStyleIds?: Record<number, number>;
    conditionalFormatRules?: XlsxConditionalFormatRule[];
    dataValidations?: XlsxDataValidation[];
    definedNames?: XlsxDefinedName[];
    pivotTables?: XlsxPivotTable[];
    slicers?: XlsxSlicer[];
    freezePanes?: XlsxFreezePanes | null;
    hyperlinks?: XlsxCellHyperlink[];
    comments?: XlsxCellComment[];
    defaultColWidthPx?: number;
    defaultRowHeightPx?: number;
    hasHorizontalMerges?: boolean;
    hasVerticalMerges?: boolean;
    maxHorizontalMergeEndCol?: number;
    maxVerticalMergeEndRow?: number;
    mergedRegions?: XlsxCellRange[];
    maxContentCol?: number;
    maxContentRow?: number;
    minContentCol?: number;
    minContentRow?: number;
    hiddenCols?: number[];
    hiddenRows?: number[];
    richTextCells?: Record<string, XlsxCellTextRun[]>;
    rowHeightOverridesPx?: Record<number, number>;
    rowStyleIds?: Record<number, number>;
    rightToLeft?: boolean;
    showGridLines: boolean;
    sparklines?: XlsxSparkline[];
    pageSetup?: XlsxPageSetup;
    printOptions?: XlsxPrintOptions;
    pageMargins?: XlsxPageMargins;
    rowBreaks?: XlsxPageBreak[];
    colBreaks?: XlsxPageBreak[];
    printAreas?: XlsxCellRange[];
    printTitles?: XlsxPrintTitles;
  } | null>,
  themePalette?: XlsxThemePalette | null,
  styleById?: Record<number, XlsxResolvedCellStyle> | null,
  namedCellStyleByName?: Record<string, XlsxResolvedCellStyle> | null,
  tableStyleByName?: Record<string, XlsxTableStyleDefinition> | null,
  showHiddenSheets = false
): XlsxSheetData[] {
  const sheets: XlsxSheetData[] = [];

  for (let index = 0; index < workbook.sheetCount; index += 1) {
    const worksheet = workbook.getSheet(index);
    try {
      const sheetState = sheetStatesByWorkbookSheetIndex?.[index] ?? null;
      const printState = resolveWorksheetPrintState(sheetState, worksheet);
      const mergeMetadata = resolveWorksheetMergeMetadata(worksheet);
      const effectiveSheetState = { ...sheetState, ...mergeMetadata };
      // The parsed sheet state is authoritative for the default width: the
      // engine reports Excel's synthetic 8.43 for sheets without an explicit
      // `defaultColWidth`, while the XML's `baseColWidth` is what Excel lays out.
      // Without a parsed state Excel's own default (8 characters) applies.
      const defaultColWidthPx = sheetState?.defaultColWidthPx
        ?? resolveOfficeDefaultColumnWidthPixels(null, sheetState?.columnDigitWidthPt);
      const defaultRowHeightPx = resolveWorksheetDefaultRowHeightPixels(
        worksheet,
        sheetState?.defaultRowHeightPx ?? DEFAULT_ROW_HEIGHT
      );
      const visibility = normalizeWorksheetVisibility(worksheet.visibility);
      if (!isWorksheetTabListed(visibility, showHiddenSheets)) continue;

      const usedRange = worksheet.usedRange() as [number, number, number, number] | null;
      if (!usedRange) {
        sheets.push({
          autoFilterRanges: sheetState?.autoFilterRanges ?? [],
          definedNames: sheetState?.definedNames ?? [],
          pivotTables: sheetState?.pivotTables ?? [],
          hasPivotTable: (sheetState?.pivotTables?.length ?? 0) > 0,
          slicers: sheetState?.slicers ?? [],
          cachedFormulaValues: sheetState?.cachedFormulaValues ?? {},
          cellStyleIds: sheetState?.cellStyleIds,
          cellTextLayouts: hasCellTextLayouts(sheetState?.cellTextLayouts),
          columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
          richTextCells: hasRichTextCells(sheetState?.richTextCells),
          colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
          colStyleIds: sheetState?.colStyleIds ?? {},
          conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
          hyperlinks: sheetState?.hyperlinks ?? [],
          comments: sheetState?.comments ?? [],
          dataValidations: sheetState?.dataValidations ?? parseWorksheetDataValidations(worksheet),
          ...printState,
          defaultColWidthPx,
          defaultRowHeightPx,
          freezePanes: resolveSheetFreezePanes(sheetState, worksheet),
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
          protection: parseWorksheetSheetProtection(worksheet),
          namedCellStyleByName: namedCellStyleByName ?? {},
          rowCount: 0,
          colCount: 0,
          rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
          rowStyleIds: sheetState?.rowStyleIds ?? {},
          rightToLeft: sheetState?.rightToLeft ?? false,
          styleById: styleById ?? {},
          sparklines: sheetState?.sparklines ?? [],
          tableStyleByName: tableStyleByName ?? {},
          visibleRows: [],
          visibleCols: [],
          colWidths: [],
          rowHeights: [],
          showGridLines: sheetState?.showGridLines ?? true,
          themePalette: themePalette ?? { colorsByIndex: {} },
          workbookSheetIndex: index,
          zoomScale: resolveWorksheetZoomScale(worksheet, sheetState)
        });
        continue;
      }

      const [minRow, minCol, maxRow, maxCol] = resolveSheetDisplayUsedRange(
        usedRange,
        effectiveSheetState
      );
      const hiddenRows = resolveWorksheetHiddenRows(worksheet, maxRow);
      const hiddenCols = resolveWorksheetHiddenCols(worksheet, maxCol);
      const hiddenRowSet = new Set(hiddenRows);
      const hiddenColSet = new Set(hiddenCols);
      const visibleRows = Array.from(
        { length: maxRow + 1 },
        (_, row) => row
      ).filter((row) => !hiddenRowSet.has(row));
      const visibleCols = Array.from(
        { length: maxCol + 1 },
        (_, col) => col
      ).filter((col) => !hiddenColSet.has(col));
      const rowHeights = visibleRows.map((row) => {
        const height = worksheet.getRowHeight(row);
        return height !== undefined && height !== null
          ? Math.max(Math.round(height * 1.33), MIN_ROW_HEIGHT_PX)
          : sheetState?.rowHeightOverridesPx?.[row] ?? defaultRowHeightPx;
      });
      const colWidths = visibleCols.map((col) => {
        const width = worksheet.getColumnWidth(col);
        return width !== undefined && width !== null
          ? resolveOfficeColumnWidthPixels(width, sheetState?.columnDigitWidthPt)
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
        cellTextLayouts: hasCellTextLayouts(sheetState?.cellTextLayouts),
        columnWidthCharacterWidthPx: sheetState?.columnWidthCharacterWidthPx,
        columnDigitWidthPt: sheetState?.columnDigitWidthPt,
        richTextCells: hasRichTextCells(sheetState?.richTextCells),
        colWidthOverridesPx: sheetState?.colWidthOverridesPx ?? {},
        colStyleIds: sheetState?.colStyleIds ?? {},
        conditionalFormatRules: sheetState?.conditionalFormatRules ?? [],
        hyperlinks: sheetState?.hyperlinks ?? [],
        comments: sheetState?.comments ?? [],
        dataValidations: sheetState?.dataValidations ?? parseWorksheetDataValidations(worksheet),
        ...printState,
        defaultColWidthPx,
        defaultRowHeightPx,
        freezePanes: resolveSheetFreezePanes(sheetState, worksheet),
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
        protection: parseWorksheetSheetProtection(worksheet),
        namedCellStyleByName: namedCellStyleByName ?? {},
        rowCount: visibleRows.length,
        colCount: visibleCols.length,
        rowHeightOverridesPx: sheetState?.rowHeightOverridesPx ?? {},
        rowStyleIds: sheetState?.rowStyleIds ?? {},
        rightToLeft: sheetState?.rightToLeft ?? false,
        showGridLines: sheetState?.showGridLines ?? true,
        styleById: styleById ?? {},
        sparklines: sheetState?.sparklines ?? [],
        tableStyleByName: tableStyleByName ?? {},
        themePalette: themePalette ?? { colorsByIndex: {} },
        workbookSheetIndex: index,
        zoomScale: resolveWorksheetZoomScale(worksheet, sheetState),
        visibleRows,
        visibleCols,
        colWidths,
        rowHeights
      });
    } finally {
      worksheet.free();
    }
  }

  return sheets;
}

/**
 * Frozen panes come from the worksheet XML when it was parsed (authored panes,
 * XML-authoritative freeze) and from the workbook engine otherwise.
 */
function resolveSheetFreezePanes(
  sheetState: { freezePanes?: XlsxFreezePanes | null } | null | undefined,
  worksheet: ReturnType<Workbook["getSheet"]>
) {
  return sheetState?.freezePanes !== undefined
    ? sheetState.freezePanes
    : parseWorksheetFreezePanes(worksheet);
}

export function buildVisibleSheetIndexMap(sheets: XlsxSheetData[]) {
  return new Map(sheets.map((sheet, index) => [sheet.workbookSheetIndex, index]));
}

export { resolveInheritedCellStyle } from "./formatting";

export function mapWorksheetTables(worksheet: ReturnType<Workbook["getSheet"]> | null): XlsxTable[] {
  const rawTables = (worksheet?.tables ?? []) as Array<Record<string, unknown>>;
  return rawTables.flatMap((table, index) => {
    const rawColumns = Array.isArray(table.columns) ? table.columns : [];
    const rawName = typeof table.name === "string"
      ? table.name
      : formatOfficeMessage(officeMessagesEn.xlsx.table.defaultName, { number: index + 1 });
    const rawDisplayName =
      typeof table.displayName === "string"
        ? table.displayName
        : typeof table.name === "string"
          ? table.name
          : formatOfficeMessage(officeMessagesEn.xlsx.table.defaultName, { number: index + 1 });
    const rawReference = typeof table.reference === "string" ? table.reference : "";
    const reference = rawReference;
    const parsedRange = parseA1RangeReference(reference);
    if (!parsedRange) {
      return [];
    }

    return [{
      columns: rawColumns.map((column, columnIndex) => ({
        id: typeof (column as { id?: unknown }).id === "number" ? ((column as { id?: number }).id ?? columnIndex + 1) : columnIndex + 1,
        index: columnIndex,
        name: typeof (column as { name?: unknown }).name === "string"
          ? ((column as { name?: string }).name ?? formatOfficeMessage(officeMessagesEn.xlsx.table.defaultColumn, { number: columnIndex + 1 }))
          : formatOfficeMessage(officeMessagesEn.xlsx.table.defaultColumn, { number: columnIndex + 1 })
      })),
      displayName: rawDisplayName,
      end: parsedRange.end,
      headerRowCount: resolveWorkbookTableCount(table.headerRowCount, 1),
      headerRowCellStyle: typeof table.headerRowCellStyle === "string" ? table.headerRowCellStyle : undefined,
      name: rawName,
      reference,
      start: parsedRange.start,
      styleInfo: table.styleInfo as XlsxTable["styleInfo"] | undefined,
      totalsRowCount: resolveWorkbookTableCount(table.totalsRowCount, 0),
      totalsRowShown: resolveWorkbookTableBoolean(table.totalsRowShown)
    }];
  });
}

export function resolveWorkbookTableCount(value: unknown, fallback: number) {
  if (typeof value === "number" && Number.isFinite(value) && value >= 0) {
    return value;
  }

  if (typeof value === "string") {
    const parsed = Number.parseInt(value, 10);
    if (Number.isFinite(parsed) && parsed >= 0) {
      return parsed;
    }
  }

  return fallback;
}

export function resolveWorkbookTableBoolean(value: unknown) {
  if (typeof value === "boolean") {
    return value;
  }

  if (typeof value === "number") {
    return value !== 0;
  }

  if (typeof value === "string") {
    const normalized = value.trim().toLowerCase();
    if (normalized === "0" || normalized === "false" || normalized === "") {
      return false;
    }
    if (normalized === "1" || normalized === "true") {
      return true;
    }
  }

  return false;
}

export interface ResolvedWorkbookSource {
  buffer: ArrayBuffer;
  fileName?: string;
  inputFormat: "csv" | "xlsb" | "tsv" | "legacy" | "workbook";
  resolvedUrl?: string;
  sourceKind: "file" | "url";
}

function isCsvSpreadsheetSource(fileName?: string): boolean {
  return typeof fileName === "string" && /\.csv$/i.test(fileName.trim());
}

function isTsvSpreadsheetSource(fileName?: string): boolean {
  return typeof fileName === "string" && /\.(?:tsv|tab)$/i.test(fileName.trim());
}

function isLegacySpreadsheetSource(fileName?: string): boolean {
  return typeof fileName === "string" && /\.(?:et|ett|xls|xlt|ods|ots)$/i.test(fileName.trim());
}

function isXlsbSpreadsheetSource(fileName?: string): boolean {
  return typeof fileName === "string" && /\.xlsb$/i.test(fileName.trim());
}

export async function resolveWorkbookSource(
  { file, fileName, src, urlPolicy }: Pick<UseXlsxViewerControllerOptions, "file" | "fileName" | "src" | "urlPolicy">,
  signal?: AbortSignal,
  limits?: Pick<XlsxRuntimeLimits, "maxInputBytes">
): Promise<ResolvedWorkbookSource> {

  if (signal?.aborted) {
    throw createAbortError();
  }

  if (file) {
    return {
      buffer: file,
      ...(fileName ? { fileName } : {}),
      inputFormat: isCsvSpreadsheetSource(fileName)
        ? "csv"
        : isTsvSpreadsheetSource(fileName)
          ? "tsv"
          : isXlsbSpreadsheetSource(fileName)
            ? "xlsb"
            : isLegacySpreadsheetSource(fileName)
              ? "legacy"
              : "workbook",
      sourceKind: "file"
    };
  } else if (src) {
    return loadVerifiedXlsxSource(src, urlPolicy, signal, limits);
  }

  throw new Error(officeMessagesEn.xlsx.diagnostics.fileOrSrcRequired);
}

/** Preserved public helper for callers that only need the loaded bytes. */
export async function resolveWorkbookBuffer(
  options: Pick<UseXlsxViewerControllerOptions, "file" | "fileName" | "src" | "urlPolicy">,
  signal?: AbortSignal,
  limits?: Pick<XlsxRuntimeLimits, "maxInputBytes">
): Promise<ArrayBuffer> {
  return (await resolveWorkbookSource(options, signal, limits)).buffer;
}

function csvTextDecoder(buffer: ArrayBuffer): TextDecoder {
  const bytes = new Uint8Array(buffer);
  if (bytes.byteLength >= 2 && bytes[0] === 0xff && bytes[1] === 0xfe) {
    return new TextDecoder("utf-16le", { fatal: true });
  }
  if (bytes.byteLength >= 2 && bytes[0] === 0xfe && bytes[1] === 0xff) {
    return new TextDecoder("utf-16be", { fatal: true });
  }
  return new TextDecoder("utf-8", { fatal: true });
}

/** Converts a CSV source into canonical XLSX bytes for the existing parse pipeline. */
export async function convertCsvBufferToXlsx(buffer: ArrayBuffer): Promise<ArrayBuffer> {
  let csv: string;
  try {
    csv = csvTextDecoder(buffer).decode(buffer);
  } catch (cause) {
    throw new Error(officeMessagesEn.xlsx.diagnostics.csvEncoding, { cause });
  }

  const wasmModule = await getSheetsWasmModule();
  let csvWorkbook: Workbook | undefined;
  try {
    csvWorkbook = trackXlsxWorkbookLifetime(wasmModule.Workbook.fromCsvString(csv));
    const bytes = csvWorkbook.saveXlsxBytes();
    const output = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(output).set(bytes);
    return output;
  } catch (cause) {
    throw new Error(officeMessagesEn.xlsx.diagnostics.csvParseFailed, { cause });
  } finally {
    csvWorkbook?.free();
  }
}

/** Converts XLSB into canonical XLSX bytes for the existing WASM pipeline. */
export async function convertNormalizedSpreadsheetBuffer(
  buffer: ArrayBuffer,
  fileName?: string,
): Promise<{
  buffer: ArrayBuffer;
  sourceFormat: string | undefined;
  defaultExportFormat: "xlsx";
  isConvertedFromLegacy: boolean;
  convertedToXlsx: boolean;
  isOle2Biff8: boolean;
}> {
  const normalized = await normalizeSpreadsheetToXlsxBytes(new Uint8Array(buffer), fileName);
  const out = new ArrayBuffer(normalized.bytes.byteLength);
  new Uint8Array(out).set(normalized.bytes);
  return {
    buffer: out,
    sourceFormat: normalized.sourceFormat,
    defaultExportFormat: normalized.defaultExportFormat,
    isConvertedFromLegacy: normalized.isConvertedFromLegacy,
    convertedToXlsx: normalized.convertedToXlsx,
    isOle2Biff8: normalized.isOle2Biff8,
  };
}

export async function convertXlsbBufferToXlsx(buffer: ArrayBuffer): Promise<ArrayBuffer> {
  try {
    const XLSX = await import("xlsx");
    const workbook = XLSX.read(buffer, {
      type: "array",
      cellDates: true,
      cellStyles: true,
    });
    const bytes = XLSX.write(workbook, {
      bookType: "xlsx",
      type: "array",
      compression: true,
    }) as ArrayBuffer | Uint8Array;
    if (bytes instanceof ArrayBuffer) return bytes;
    const output = new ArrayBuffer(bytes.byteLength);
    new Uint8Array(output).set(bytes);
    return output;
  } catch (cause) {
    throw new Error(officeMessagesEn.xlsx.diagnostics.xlsbParseFailed, { cause });
  }
}

export async function parseWorkbookBuffer(buffer: ArrayBuffer): Promise<{
  shouldAutoCalculate: boolean;
  calculationSkipReason: SafeCalculateSkipReason | null;
  workbook: Workbook;
}> {
  const wasmModule = await getSheetsWasmModule();
  const bytes = normalizeTypedDateCells(new Uint8Array(buffer));
  const initialWorkbook = trackXlsxWorkbookLifetime(
    wasmModule.Workbook.fromBytes(bytes)
  );
  let totalFormulas = 0;

  for (let index = 0; index < initialWorkbook.sheetCount; index += 1) {
    const worksheet = initialWorkbook.getSheet(index);
    try {
      totalFormulas += worksheet.formulaCount;
    } finally {
      worksheet.free();
    }
  }

  const shouldAutoCalculate = totalFormulas <= FORMULA_COUNT_THRESHOLD;
  if (!shouldAutoCalculate) {
    return { shouldAutoCalculate, calculationSkipReason: null, workbook: initialWorkbook };
  }

  const result = safeCalculate(initialWorkbook, {
    reparse: () => trackXlsxWorkbookLifetime(
      wasmModule.Workbook.fromBytes(bytes)
    )
  });
  if (result.workbook !== initialWorkbook) {
    try {
      initialWorkbook.free();
    } catch {
      // A trapped WASM workbook may reject cleanup; it is never reused.
    }
  }

  return {
    shouldAutoCalculate: result.calculated,
    calculationSkipReason: result.skipReason,
    workbook: result.workbook
  };
}

export type { XlsxSheetVisibility };

const MACRO_ENABLED_SPREADSHEET = /\.(xlsm|xltm)$/i;

function macroLossWarning(fileName: string) {
  return MACRO_ENABLED_SPREADSHEET.test(fileName.trim())
    ? officeMessagesEn.xlsx.diagnostics.macroLoss
    : null;
}

const CSV_FORMULA_PREFIX_RE = /^[=+\-@\t\r]/;

export interface EscapeCsvFieldOptions {
  /** Neutralizes leading formula-injection characters (`=`, `+`, `-`, `@`, `\t`, `\r`) with a leading apostrophe. Defaults to `true`. */
  neutralizeFormulas?: boolean;
}

export function escapeCsvField(value: string, options: EscapeCsvFieldOptions = {}) {
  const neutralizeFormulas = options.neutralizeFormulas !== false;
  const safeValue = neutralizeFormulas && CSV_FORMULA_PREFIX_RE.test(value)
    ? `'${value}`
    : value;
  return /[",\r\n]/.test(safeValue) ? `"${safeValue.replace(/"/g, '""')}"` : safeValue;
}

/** Serializes one worksheet the same way the WASM CSV writer does, for any sheet index. */
export function saveWorksheetCsvString(worksheet: ReturnType<Workbook["getSheet"]>) {
  const usedRange = worksheet.usedRange() as [number, number, number, number] | null;
  if (!Array.isArray(usedRange) || usedRange.length !== 4) {
    return "";
  }

  const [startRow, startCol, endRow, endCol] = usedRange;
  const rows: string[] = [];
  for (let row = startRow; row <= endRow; row += 1) {
    const fields: string[] = [];
    for (let col = startCol; col <= endCol; col += 1) {
      const cell = worksheet.getCalculatedValueAt(row, col);
      try {
        if (cell.is_empty) {
          fields.push("");
        } else if (cell.is_error) {
          fields.push(escapeCsvField(cell.asError() ?? "#ERROR!"));
        } else if (cell.is_boolean) {
          fields.push(cell.asBoolean() ? "TRUE" : "FALSE");
        } else if (cell.is_number) {
          const value = cell.asNumber();
          fields.push(value === undefined ? "" : String(value));
        } else {
          fields.push(escapeCsvField(cell.asText() ?? ""));
        }
      } finally {
        cell.free();
      }
    }
    rows.push(fields.join(","));
  }

  return rows.length > 0 ? `${rows.join("\r\n")}\r\n` : "";
}

export function createHistoryDomain(ctx: XlsxControllerContext) {
  let historyRestoreToken = 0;
  const tables = computed(() => {
    const workbookSheetIndex = ctx.activeSheet.value?.workbookSheetIndex ?? -1;
    if (ctx.isWorkerBacked.value) {
      return ctx.workerTablesByWorkbookSheetIndex.value[workbookSheetIndex] ?? [];
    }
    const parsed = ctx.imageAssetsRef.value?.tableMetadataByWorkbookSheetIndex[workbookSheetIndex];
    return parsed?.length
      ? normalizeWorkbookTableMetadata(parsed)
      : mapWorksheetTables(ctx.getActiveWorksheet());
  })

  function getCellSnapshotAsync(workbookSheetIndex: number, row: number, col: number, signal?: AbortSignal) {
    if (!ctx.isWorkerBacked.value) {
      return Promise.resolve({
        displayValue: "",
        formula: ""
      });
    }

    return ctx.getWorkerClient().getCellSnapshot(workbookSheetIndex, row, col, signal);
  }

  function getRowsBatchAsync(workbookSheetIndex: number, startRow: number, rowCount: number, signal?: AbortSignal) {
    if (!ctx.isWorkerBacked.value) {
      return Promise.resolve(null);
    }

    return ctx.getWorkerClient().getRowsBatch(workbookSheetIndex, startRow, rowCount, signal);
  }

  function getSelectionStatsAsync(
    workbookSheetIndex: number,
    query: XlsxSelectionStatsQuery,
    signal?: AbortSignal
  ): Promise<XlsxSelectionSummary | null> {
    if (!ctx.isWorkerBacked.value) {
      return Promise.resolve(null);
    }

    return ctx.getWorkerClient().getSelectionStats(workbookSheetIndex, query, signal);
  }

  function createHistoryEntry(): SnapshotHistoryEntry | null {
    if (!ctx.workbook.value) {
      return null;
    }

    return {
      kind: "snapshot",
      activeCell: ctx.activeCell.value,
      activeSheetIndex: ctx.activeSheetIndex.value,
      activeTabIndex: ctx.activeTabIndex.value,
      bytes: ctx.createSavedWorkbookBytes(ctx.workbook.value),
      selection: ctx.selection.value
    };
  }

  async function restoreHistoryEntry(
    entry: SnapshotHistoryEntry,
    token: number,
    loadRequestId: number,
  ): Promise<boolean> {
    let nextWorkbook: Workbook | null = null;
    let nextImageAssets: ReturnType<typeof loadWorkbookImageAssets> | null = null;
    let committed = false;
    try {
      const wasmModule = await getSheetsWasmModule();
      if (token !== historyRestoreToken || !ctx.isCurrentLoadRequest(loadRequestId)) return false;
      nextWorkbook = trackXlsxWorkbookLifetime(
        wasmModule.Workbook.fromBytes(cloneBytes(entry.bytes))
      );
      const calculation = safeCalculate(nextWorkbook, {
        reparse: () => trackXlsxWorkbookLifetime(
          wasmModule.Workbook.fromBytes(cloneBytes(entry.bytes))
        )
      });
      if (calculation.workbook !== nextWorkbook) {
        try {
          nextWorkbook.free();
        } catch {
          // A trapped WASM workbook may reject cleanup; it is never reused.
        }
        nextWorkbook = calculation.workbook;
      }
      ctx.noteCalculationResult({
        calculated: calculation.calculated,
        skipReason: calculation.skipReason
      });
      if (calculation.calculated) {
        ctx.resumeAutoCalculate();
      }
      nextImageAssets = loadWorkbookImageAssets(entry.bytes, nextWorkbook, ctx.skipXmlParsing);
      const nextSheets = buildSheetList(
        nextWorkbook,
        nextImageAssets.sheetStatesByWorkbookSheetIndex,
        nextImageAssets.themePalette,
        nextImageAssets.styleById,
        nextImageAssets.namedCellStyleByName,
        nextImageAssets.tableStyleByName,
        ctx.showHiddenSheets,
      );
      const nextChartAssets = loadWorkbookChartAssets(
        nextWorkbook,
        nextImageAssets,
        buildVisibleSheetIndexMap(nextSheets),
        ctx.showHiddenSheets,
      );
      if (token !== historyRestoreToken || !ctx.isCurrentLoadRequest(loadRequestId)) return false;
      const nextSheetIndex = Math.max(0, Math.min(entry.activeSheetIndex, Math.max(0, nextSheets.length - 1)));

      ctx.error.value = null;
      ctx.isLoading.value = false;
      ctx.setImageAssets(nextImageAssets);
      ctx.replaceWorkbook(nextWorkbook);
      committed = true;
      ctx.sheets.value = nextSheets;
      ctx.setChartAssets(nextChartAssets);
      // Restore the sheet and its tab together, then reinstate the selection that
      // belongs to it; the tab watcher must not reset what we restore here.
      ctx.restoreActiveSheetAndTab(nextSheetIndex, entry.activeTabIndex);
      ctx.activeCell.value = entry.activeCell;
      ctx.selection.value = entry.selection;
      ctx.selectionAnchorRef.value = entry.selection ? normalizeRange(entry.selection).start : entry.activeCell;
      ctx.revision.value = ctx.revision.value + 1;
      return true;
    } finally {
      if (!committed) ctx.discardWorkbookLoadResult(nextImageAssets, nextWorkbook);
    }
  }

  function startSnapshotHistoryRestore(
    entry: SnapshotHistoryEntry,
    currentSnapshot: SnapshotHistoryEntry | null,
    direction: "undo" | "redo",
  ) {
    const token = ++historyRestoreToken;
    const loadRequestId = ctx.getCurrentLoadRequestId();
    ctx.isApplyingHistoryRef.value = true;
    ctx.historyRevision.value = ctx.historyRevision.value + 1;
    void restoreHistoryEntry(entry, token, loadRequestId)
      .then((restored) => {
        if (!restored || token !== historyRestoreToken || !ctx.isCurrentLoadRequest(loadRequestId)) return;
        if (currentSnapshot) {
          pushHistoryEntry(
            direction === "undo" ? ctx.redoStackRef.value : ctx.undoStackRef.value,
            currentSnapshot,
            ctx.historyBudget,
          );
        }
        ctx.historyRevision.value = ctx.historyRevision.value + 1;
      })
      .catch((restoreError: unknown) => {
        if (token !== historyRestoreToken || !ctx.isCurrentLoadRequest(loadRequestId)) return;
        pushHistoryEntry(
          direction === "undo" ? ctx.undoStackRef.value : ctx.redoStackRef.value,
          entry,
          ctx.historyBudget,
        );
        ctx.error.value = restoreError instanceof Error
          ? restoreError
          : new Error("Could not restore workbook history.");
        ctx.historyRevision.value = ctx.historyRevision.value + 1;
      })
      .finally(() => {
        if (token === historyRestoreToken) ctx.isApplyingHistoryRef.value = false;
      });
  }

  function applyCellEditHistoryEntry(entry: CellEditHistoryEntry, direction: "undo" | "redo") {
    if (!ctx.workbook.value) {
      return;
    }

    const worksheet = ctx.workbook.value.getSheet(entry.sheetIndex);
    const visibleSheetIndex = ctx.sheets.value.findIndex((sheet) => sheet.workbookSheetIndex === entry.sheetIndex);
    const targetState = direction === "undo" ? entry.before : entry.after;

    ctx.isApplyingHistoryRef.value = true;
    try {
      applyCellMutationState(
        worksheet,
        entry.cell,
        targetState,
        resolveCellFallbackStyle(visibleSheetIndex >= 0 ? ctx.sheets.value[visibleSheetIndex] : null)
      );
      if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
        ctx.refreshWorkbookState(ctx.workbook.value);
      }

      const nextActiveCell = direction === "undo" ? entry.activeCellBefore : entry.activeCellAfter;
      const nextSelection = direction === "undo" ? entry.selectionBefore : entry.selectionAfter;
      if (visibleSheetIndex >= 0) ctx.switchToSheet(visibleSheetIndex, { preserveSelection: true });
      ctx.activeCell.value = nextActiveCell;
      ctx.selection.value = nextSelection;
      ctx.selectionAnchorRef.value = nextSelection ? normalizeRange(nextSelection).start : nextActiveCell;
    } finally {
      ctx.isApplyingHistoryRef.value = false;
      worksheet.free();
    }
  }

  function applyRangeEditHistoryEntry(entry: RangeEditHistoryEntry, direction: "undo" | "redo") {
    if (!ctx.workbook.value) {
      return;
    }

    const worksheet = ctx.workbook.value.getSheet(entry.sheetIndex);
    const visibleSheetIndex = ctx.sheets.value.findIndex((sheet) => sheet.workbookSheetIndex === entry.sheetIndex);

    ctx.isApplyingHistoryRef.value = true;
    try {
      const sheet = visibleSheetIndex >= 0 ? ctx.sheets.value[visibleSheetIndex] : null;
      for (const mutation of entry.mutations) {
        applyCellMutationState(
          worksheet,
          mutation.cell,
          direction === "undo" ? mutation.before : mutation.after,
          resolveCellFallbackStyle(sheet)
        );
      }
      if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
        ctx.refreshWorkbookState(ctx.workbook.value);
      }

      const nextActiveCell = direction === "undo" ? entry.activeCellBefore : entry.activeCellAfter;
      const nextSelection = direction === "undo" ? entry.selectionBefore : entry.selectionAfter;
      if (visibleSheetIndex >= 0) ctx.switchToSheet(visibleSheetIndex, { preserveSelection: true });
      ctx.activeCell.value = nextActiveCell;
      ctx.selection.value = nextSelection;
      ctx.selectionAnchorRef.value = nextSelection ? normalizeRange(nextSelection).start : nextActiveCell;
    } finally {
      ctx.isApplyingHistoryRef.value = false;
      worksheet.free();
    }
  }

  function sortTable(tableName: string, columnIndex: number, direction: XlsxTableSortDirection) {
    if (ctx.readOnly.value) {
      return;
    }

    const worksheet = ctx.getActiveWorksheet();
    const targetTable = tables.value.find((table) => table.name === tableName || table.displayName === tableName);
    if (ctx.isEditingLocked.value || !worksheet || !ctx.workbook.value || !ctx.activeSheet.value || !targetTable) {
      return;
    }

    const dataStartRow = targetTable.start.row + Math.max(targetTable.headerRowCount, 1);
    const totalsRowOffset = targetTable.totalsRowShown ? Math.max(targetTable.totalsRowCount, 1) : 0;
    const dataEndRow = targetTable.end.row - totalsRowOffset;
    const startCol = targetTable.start.col;
    const endCol = targetTable.end.col;
    const sortCol = startCol + columnIndex;

    if (columnIndex < 0 || sortCol > endCol || dataStartRow > dataEndRow) {
      return;
    }

    const rows = captureSortableRows(worksheet, {
      startRow: dataStartRow,
      endRow: dataEndRow,
      startCol,
      endCol,
      sortCol
    });
    const sortedRows = sortSortableRows(rows, direction);

    if (!sortableRowsMoved(rows, sortedRows)) {
      ctx.sortState.value = { columnIndex, direction, tableName: targetTable.name };
      return;
    }

    const mutations = writeSortedRows(
      worksheet,
      rows,
      sortedRows,
      { startCol, endCol },
      dataStartRow,
      resolveCellFallbackStyle(ctx.activeSheet.value)
    );

    if (ctx.maybeRecalculateWorkbook(ctx.workbook.value)) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
    ctx.sortState.value = { columnIndex, direction, tableName: targetTable.name };
    ctx.recordRangeEditHistory(mutations, ctx.selection.value, ctx.activeCell.value);
  }

  function download() {
    const sourceBuffer = ctx.sourceBufferRef.value;
    if (!sourceBuffer) return;
    downloadArrayBuffer(sourceBuffer, ctx.displayFileName.value);
  }

  function exportXlsx() {
    const targetWorkbook = ctx.workbook.value;
    if (!targetWorkbook || ctx.isLoading.value || ctx.sourceState.value !== "ready") {
      return;
    }

    ctx.setExportWarning(macroLossWarning(ctx.displayFileName.value));
    downloadBytes(ctx.createSavedWorkbookBytes(targetWorkbook, true), `${fileStem(ctx.displayFileName.value)}.xlsx`, XLSX_MIME_TYPE);
  }

  function exportCsv() {
    const targetWorkbook = ctx.workbook.value;
    const activeSheet = ctx.activeSheet.value;
    if (!targetWorkbook || !activeSheet || ctx.isLoading.value || ctx.sourceState.value !== "ready") {
      return;
    }

    const worksheet = targetWorkbook.getSheet(activeSheet.workbookSheetIndex);
    let csv = "";
    try {
      csv = saveWorksheetCsvString(worksheet);
    } finally {
      worksheet.free();
    }
    downloadText(csv, `${fileStem(ctx.displayFileName.value)}-${activeSheet.name}.csv`, CSV_MIME_TYPE);
  }

  function recalculate() {
    const targetWorkbook = ctx.workbook.value;
    if (!targetWorkbook) {
      return;
    }

    const outcome = ctx.recalculateWorkbookSafely(targetWorkbook);
    if (outcome.calculated) {
      ctx.resumeAutoCalculate();
    }
    if (outcome.safeToRefresh && ctx.workbook.value) {
      ctx.refreshWorkbookState(ctx.workbook.value);
    }
  }

  function applyReadOnlyResizeOverride(axis: "column" | "row", actualIndex: number, sizePx: number) {
    if (!ctx.activeSheet.value) {
      return;
    }

    const contentSizePx = resolveContentSheetAxisPixels(sizePx, ctx.activeSheet.value.showGridLines);
    const targetWorkbookSheetIndex = ctx.activeSheet.value.workbookSheetIndex;
    ctx.sheets.value = ctx.sheets.value.map((sheet) => {
      if (sheet.workbookSheetIndex !== targetWorkbookSheetIndex) {
        return sheet;
      }

      if (axis === "column") {
        const nextColWidthOverridesPx = {
          ...sheet.colWidthOverridesPx,
          [actualIndex]: contentSizePx
        };
        const nextColWidths = [...sheet.colWidths];
        const visibleColIndex = sheet.visibleCols.indexOf(actualIndex);
        if (visibleColIndex >= 0) {
          nextColWidths[visibleColIndex] = contentSizePx;
        }

        return {
          ...sheet,
          colWidthOverridesPx: nextColWidthOverridesPx,
          colWidths: nextColWidths
        };
      }

      const nextRowHeightOverridesPx = {
        ...sheet.rowHeightOverridesPx,
        [actualIndex]: contentSizePx
      };
      const nextRowHeights = [...sheet.rowHeights];
      const visibleRowIndex = sheet.visibleRows.indexOf(actualIndex);
      if (visibleRowIndex >= 0) {
        nextRowHeights[visibleRowIndex] = contentSizePx;
      }

      return {
        ...sheet,
        rowHeightOverridesPx: nextRowHeightOverridesPx,
        rowHeights: nextRowHeights
      };
    });
    ctx.revision.value = ctx.revision.value + 1;
  }

  function resizeColumn(col: number, widthPx: number) {
    const resizeAllowedInReadOnly = ctx.canResizeReadOnly.value && !ctx.isActiveSheetProtected.value;
    if ((ctx.isEditingLocked.value && !resizeAllowedInReadOnly) || !ctx.activeSheet.value) {
      return;
    }

    if (ctx.isWorkerBacked.value) {
      applyReadOnlyResizeOverride("column", col, widthPx);
      return;
    }

    if (!ctx.workbook.value) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    const worksheet = ctx.getActiveWorksheet();
    if (!worksheet) return;
    worksheet.setColumnWidth(
      col,
      pxToSheetColumnWidth(resolveContentSheetAxisPixels(widthPx, ctx.activeSheet.value.showGridLines))
    );
    ctx.refreshWorkbookState(ctx.workbook.value);
  }

  function resizeRow(row: number, heightPx: number) {
    const resizeAllowedInReadOnly = ctx.canResizeReadOnly.value && !ctx.isActiveSheetProtected.value;
    if ((ctx.isEditingLocked.value && !resizeAllowedInReadOnly) || !ctx.activeSheet.value) {
      return;
    }

    if (ctx.isWorkerBacked.value) {
      applyReadOnlyResizeOverride("row", row, heightPx);
      return;
    }

    if (!ctx.workbook.value) {
      return;
    }

    ctx.recordHistoryBeforeMutation();
    const worksheet = ctx.getActiveWorksheet();
    if (!worksheet) return;
    worksheet.setRowHeight(
      row,
      pxToSheetRowHeight(resolveContentSheetAxisPixels(heightPx, ctx.activeSheet.value.showGridLines))
    );
    ctx.refreshWorkbookState(ctx.workbook.value);
  }

  function undo() {
    if (ctx.isEditingLocked.value || ctx.isApplyingHistoryRef.value || !ctx.workbook.value || ctx.undoStackRef.value.length === 0) {
      return;
    }

    const entry = ctx.undoStackRef.value.pop();
    if (!entry) {
      return;
    }

    if (entry.kind === "cell-edit") {
      pushHistoryEntry(ctx.redoStackRef.value, entry, ctx.historyBudget);
      ctx.historyRevision.value = ctx.historyRevision.value + 1;
      applyCellEditHistoryEntry(entry, "undo");
      return;
    }

    if (entry.kind === "range-edit") {
      pushHistoryEntry(ctx.redoStackRef.value, entry, ctx.historyBudget);
      ctx.historyRevision.value = ctx.historyRevision.value + 1;
      applyRangeEditHistoryEntry(entry, "undo");
      return;
    }

    const currentSnapshot = createHistoryEntry();
    startSnapshotHistoryRestore(entry, currentSnapshot, "undo");
  }

  function redo() {
    if (ctx.isEditingLocked.value || ctx.isApplyingHistoryRef.value || !ctx.workbook.value || ctx.redoStackRef.value.length === 0) {
      return;
    }

    const entry = ctx.redoStackRef.value.pop();
    if (!entry) {
      return;
    }

    if (entry.kind === "cell-edit") {
      pushHistoryEntry(ctx.undoStackRef.value, entry, ctx.historyBudget);
      ctx.historyRevision.value = ctx.historyRevision.value + 1;
      applyCellEditHistoryEntry(entry, "redo");
      return;
    }

    if (entry.kind === "range-edit") {
      pushHistoryEntry(ctx.undoStackRef.value, entry, ctx.historyBudget);
      ctx.historyRevision.value = ctx.historyRevision.value + 1;
      applyRangeEditHistoryEntry(entry, "redo");
      return;
    }

    const currentSnapshot = createHistoryEntry();
    startSnapshotHistoryRestore(entry, currentSnapshot, "redo");
  }

  return {
    tables,
    getCellSnapshotAsync,
    getRowsBatchAsync,
    getSelectionStatsAsync,
    sortTable,
    download,
    exportXlsx,
    exportCsv,
    recalculate,
    resizeColumn,
    resizeRow,
    undo,
    redo
  };
}

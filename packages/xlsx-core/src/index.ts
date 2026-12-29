export type { Workbook, Worksheet } from "@arcships/duke-sheets-wasm";
export { initWasm, setWasmSource, canUseConfiguredWasmSourceInWorker, getConfiguredWorkerWasmSource, getSheetsWasmModule } from "./wasm";
export type { XlsxWasmSource, WorkerWasmSource } from "./wasm";
export { bundledXlsxWasmUrl } from "./wasm-asset";

export {
  XLSX_SELECTION_STATS_CELL_LIMIT,
  summarizeSelectionValues,
} from "./selection-stats";
export type {
  XlsxSelectionStatsQuery,
  XlsxSelectionSummary,
  XlsxSelectionSummaryOptions,
} from "./selection-stats";

export { safeCalculate, tryRecalculate } from "./safe-calculate";
export type { SafeCalculateSkipReason, SafeCalculateResult, SafeCalculateOptions } from "./safe-calculate";
export { normalizeTypedDateCells, parseIsoDateCell } from "./typed-dates";
export { trackXlsxWorkbookLifetime } from "./workbook-lifetime";

export { XlsxWorkerClient, XlsxWorkerError, createBundledXlsxWorker } from "./worker-client";
export type { WorkbookAutoFilterOverrides } from "./authoring";
export type { XlsxWorkerClientOptions, XlsxWorkerErrorCode } from "./worker-client";
export { createXlsxRuntime } from "./runtime/xlsx-runtime";
export {
  DEFAULT_XLSX_RUNTIME_LIMITS,
  resolveXlsxRuntimeLimits,
  validateXlsxArchive,
} from "./resource-limits";
export type {
  XlsxArchiveEntry,
  XlsxArchiveValidationResult,
  XlsxImageBudgetSnapshot,
  XlsxRuntimeLimits,
} from "./resource-limits";
export type {
  XlsxRuntime,
  XlsxRuntimeConfig,
  XlsxRuntimeDiagnostic,
  XlsxRuntimeParseOptions,
} from "./runtime/xlsx-runtime";

export {
  BUILTIN_TABLE_STYLES,
  findTableAtCell,
  mergeTableStyle,
  resolveBuiltinTableStyle,
  resolveTableCellStyle,
  withTableCellStyle,
} from "./table-styles";

export {
  resolveWorkbookColor,
  resolveWorkbookFillColor,
  resolveWorkbookFillStyle,
} from "./colors";

export {
  definedNamesForWorksheet,
  parseWorkbookDefinedNames,
  toDefinedNameSummary,
} from "./defined-names";
export type { WorkbookDefinedNameMetadata } from "./defined-names";

export {
  listPivotParts,
  parseWorksheetPivotTables,
  parseWorksheetSlicers,
} from "./pivot";

export {
  DEFAULT_PAGE_MARGINS,
  DEFAULT_PAGE_SETUP,
  DEFAULT_PRINT_OPTIONS,
  PAPER_SIZES,
  buildPrintPageGrid,
  buildWorkbookPrintLayouts,
  buildWorksheetPrintLayout,
  defaultPrintTitles,
  parseWorkbookPrintMetadata,
  parseWorksheetPrintState,
  resolvePageMarginsPx,
  resolvePaperPixelSize,
  resolvePaperSize,
  resolveWorksheetPrintState,
} from "./print";
export type {
  WorkbookPrintMetadata,
  WorksheetPrintSource,
  WorksheetPrintState,
} from "./print";

export {
  resolveWorksheetDefaultColumnWidthPixels,
  resolveWorksheetDefaultRowHeightPixels,
  resolveWorksheetHiddenRows,
  resolveWorksheetHiddenCols,
  resolveWorksheetMergeMetadata,
  resolveWorksheetMergedRegions,
  revokeWorkbookImageAssets,
  parseWorkbookStructureAssets,
  parseWorkbookChartStyleAssets,
  parseWorkbookImageAssets,
  normalizeWorkbookTableMetadata,
  composeAutoFilterRanges,
  validateXlsxImageAssets,
  updateWorkbookImageAnchor,
  updateWorkbookShapeAnchor,
  deleteWorkbookImage,
  deleteWorkbookShape,
  setWorkbookCellImage,
  parseDispImgFormula,
  parseWpsCellImagesArchive,
  resolveWpsCellImagesPartPath,
  WPS_CELL_IMAGE_REL_TYPE,
  WPS_CELL_IMAGE_CONTENT_TYPE,
  WPS_ET_CUSTOM_DATA_NS,
  cloneWorkbookDrawing,
  createDrawingClipboardGroup,
  createDrawingClipboardItem,
  removeWorkbookDrawing,
  addWorkbookFormControl,
  updateWorkbookFormControl,
  deleteWorkbookFormControl,
  mergeWorkbookImageAssets,
  emuToPixels,
  pixelsToEmu,
  pxToSheetColumnWidth,
  measureOfficeDigitWidthPt,
  resolveOfficeColumnWidthPixels,
  resolveOfficeDefaultColumnWidthPixels,
  resolveSheetColumnWidthPixels,
  resolveSheetColumnWidthPx,
  resolveSheetRowHeightPixels,
  resolveSheetRowHeightPx,
  createAnchoredRectCache,
  parseA1CellReference,
  parseA1RangeReference,
  parseSheetState,
  parseWorksheetFreezePanesDocument,
  parseRichTextRuns,
  parseSharedStringRichText,
  resolveRichTextRuns,
  richTextRunsToPlainText,
  resolveRenderedSheetAxisPixels,
  resolveContentSheetAxisPixels,
  anchorToAbsoluteRect,
  rectToImageAnchor,
  resizeImageRect,
  buildPresetShapePath,
  isStrokeOnlyShapeGeometry,
} from "./images";
export type {
  PresetShapeAdjustments,
  PresetShapeGeometry,
  WorkbookFormControlOrigin,
  WorkbookImageOrigin,
  WorkbookShapeOrigin,
  WorkbookImageSheetOrigin,
  WorkbookTableMetadata,
  WorkbookImageAssets,
  WorkbookStructureAssets,
  WorkbookSheetState,
  WorkbookChartStyleAssets,
  WorkbookDrawingCloneOptions,
  WorkbookDrawingCloneResult,
  WorkbookDrawingCloneSource,
} from "./images";

export {
  buildChartSeriesFormula,
  parseChartSeriesFormula,
  applyChartSeriesFormula,
  refreshChartDataFromWorkbook,
  loadWorkbookChartAssets,
  insertWorkbookChart,
  resolveChartTypeForFamily,
  updateWorkbookChartAnchor,
  updateWorkbookChartDefinition,
  deleteWorkbookChart,
  isWorksheetTabListed,
  changeWorkbookChartType,
  chartTypeOptions,
  chartTypeFamilies,
  resolveChartTypeOption,
  chartTypeUnavailable,
  matchesChartType,
} from "./charts";
export {
  CHART_EMBEDDED_IMAGE_MAX_BYTES,
  CHART_EMBEDDED_IMAGE_TOTAL_MAX_BYTES,
  CHART_USER_SHAPES_MAX_BYTES,
  parseChartUserShapes,
  readChartEmbeddedMedia,
  sniffChartImageMime,
} from "./charts";
export type {
  ChartTypeOption,
  ChartEmbeddedMedia,
  ChartEmbeddedMediaOptions,
  ChartUserShapeParseOptions,
  ParsedChartSeriesFormula,
  WorkbookChartOrigin,
  WorkbookChartAssets,
  XlsxChartFamily,
  XlsxChartInsertResult,
  XlsxChartInsertSpec,
} from "./charts";

export {
  XLSX_MAX_COLUMNS,
  XLSX_MAX_ROWS,
  XLSX_MAX_SHEET_NAME_LENGTH,
  addWorkbookConditionalFormatRule,
  addWorkbookTable,
  applyWorkbookDefinedNames,
  applyWorkbookAutoFilterOverrides,
  applyWorkbookSheetOrder,
  applyWorkbookSheetRename,
  applyWorkbookSheetVisibility,
  createConditionalFormatRuleFromDraft,
  deleteWorkbookConditionalFormatRule,
  deleteWorkbookTable,
  mergeWorkbookSheetAuthoringAssets,
  normalizeWorkbookDefinedNames,
  readWorkbookDefinedNames,
  readWorkbookSheetAuthoringState,
  remapA1References,
  remapAxisIndexForStructure,
  remapCellForStructure,
  remapConditionalFormatRuleForStructure,
  remapDataValidationForStructure,
  remapDefinedNameForStructure,
  remapFreezePanesForStructure,
  remapImageAnchorForStructure,
  remapRangeForStructure,
  remapRangesForStructure,
  remapSparklineForStructure,
  remapTableForStructure,
  renameSheetInFormula,
  replaceWorkbookConditionalFormatRules,
  replaceWorkbookDataValidations,
  resolvePageSetupInput,
  setWorkbookAutoFilter,
  setWorkbookCellComment,
  setWorkbookCellHyperlink,
  setWorkbookDataValidation,
  setWorkbookFreezePanes,
  setWorkbookPageSetup,
  shiftWorkbookSheetStructure,
  updateWorkbookConditionalFormatRule,
  updateWorkbookTableRange,
  validateWorksheetName,
} from "./authoring";
export type {
  WorkbookAuthoringAssets,
  WorkbookSheetAuthoringState,
  XlsxPageSetupInput,
  XlsxResolvedPageSetupInput,
  XlsxStructureAxis,
  XlsxStructureChange,
  XlsxTableInsertInput,
} from "./authoring";

// Types — all data model types
export type {
  UseXlsxViewerControllerOptions,
  XlsxRuntimeLike,
  XlsxUrlPolicy,
  XlsxSourceKind,
  XlsxSourceState,
  XlsxLoadErrorCode,
  XlsxLoadError,
  XlsxDiagnostic,
  XlsxCellAddress,
  XlsxCellAlignmentInput,
  XlsxCellBorderEdgeInput,
  XlsxCellBorderStyleInput,
  XlsxBorderPreset,
  XlsxBorderPresetInput,
  XlsxCellFillStyleInput,
  XlsxCellFontStyleInput,
  XlsxCellGradientStopInput,
  XlsxCellNumberFormatInput,
  XlsxCellProtectionInput,
  XlsxCellEditRequest,
  XlsxNamedRange,
  XlsxPasteSpecialOptions,
  XlsxCellRange,
  XlsxCellHyperlink,
  XlsxCellComment,
  XlsxHighlightRangesOptions,
  XlsxRangeHighlight,
  XlsxRangeHighlightRole,
  XlsxCellTextRun,
  XlsxCellTextRunFont,
  XlsxCellCommentInput,
  XlsxCellHyperlinkInput,
  XlsxCellStyleColorInput,
  XlsxCellStyleContext,
  XlsxCellStyleInput,
  XlsxChart,
  XlsxChartAxis,
  XlsxChartDataLabels,
  XlsxChartDrawing,
  XlsxChartElementSelection,
  XlsxChartLegend,
  XlsxChartLoadingRenderProps,
  XlsxChartPointDataLabel,
  XlsxChartPointStyle,
  XlsxChartReference,
  XlsxChartSeries,
  XlsxChartTypeGroup,
  XlsxChartUserShape,
  XlsxChartUserShapeFill,
  XlsxChartUserShapeStroke,
  XlsxChartWall,
  XlsxChartsheet,
  XlsxClipboardData,
  XlsxClipboardCutState,
  XlsxDrawingClipboardItem,
  XlsxDrawingClipboardKind,
  XlsxConditionalColorScaleRule,
  XlsxConditionalDataBarRule,
  XlsxConditionalFormatIcon,
  XlsxConditionalFormatRule,
  XlsxConditionalFormatValueObject,
  XlsxConditionalFormatDraft,
  XlsxConditionalIconSetRule,
  XlsxDataValidation,
  XlsxDataValidationFeedback,
  XlsxDataValidationMessageKey,
  XlsxFileTooLargeRenderProps,
  XlsxFormControl,
  XlsxFormControlInput,
  XlsxFormControlKind,
  XlsxFreezePanes,
  XlsxCellImageMode,
  XlsxCellImageRecord,
  WpsCellImagesState,
  ParsedDispImgFormula,
  XlsxImage,
  XlsxImageAnchor,
  XlsxImageMarker,
  XlsxImageRect,
  XlsxImageRenderProps,
  XlsxImageResizeHandlePosition,
  XlsxImageSelectionRenderProps,
  XlsxImageSourceRect,
  XlsxPageOrientation,
  XlsxPageOrder,
  XlsxPageSetup,
  XlsxPrintOptions,
  XlsxPageMargins,
  XlsxPageBreak,
  XlsxAxisRange,
  XlsxPrintTitles,
  XlsxPaperSize,
  XlsxPrintPage,
  XlsxPrintLayout,
  XlsxPrintLayoutOptions,
  XlsxPrintPageGridCell,
  XlsxPrintPageGridAxis,
  XlsxPrintPageGrid,
  XlsxResolvedCellStyle,
  XlsxReplaceInSheetOptions,
  XlsxReplaceResult,
  XlsxScrollerRenderProps,
  XlsxShape,
  XlsxShapeFill,
  XlsxShapeParagraph,
  XlsxShapeStroke,
  XlsxShapeTextBox,
  XlsxShapeTextRun,
  XlsxSheetData,
  XlsxSheetProtection,
  XlsxSheetProtectionAction,
  XlsxSheetThumbnail,
  XlsxSheetThumbnailResolution,
  XlsxSheetVisibility,
  XlsxSparkline,
  XlsxAutoFilterColumn,
  XlsxAutoFilterColumnState,
  XlsxAutoFilterRange,
  XlsxAutoFilterRowData,
  XlsxAutoFilterSnapshot,
  XlsxAutoFilterState,
  XlsxAutoFilterValueOption,
  XlsxTable,
  XlsxTableColumn,
  XlsxTableHeaderMenuRenderProps,
  XlsxTableSortDirection,
  XlsxTableSortState,
  XlsxTableStyleDefinition,
  XlsxTableStyleInfo,
  XlsxPivotAggregation,
  XlsxPivotShowAs,
  XlsxPivotFieldAxis,
  XlsxPivotFieldItem,
  XlsxPivotField,
  XlsxPivotDataField,
  XlsxPivotSource,
  XlsxPivotTable,
  XlsxSlicerItem,
  XlsxSlicer,
  XlsxDefinedName,
  XlsxViewerPivot,
  XlsxThemePalette,
  XlsxChartInsertInput,
  XlsxTableCreateInput,
  XlsxDataValidationInput,
  XlsxViewerAuthoring,
  XlsxWorkbookTab,
  XlsxHiddenSheet,
  XlsxSheetNameIssue,
  XlsxViewerController,
  XlsxLoadFileSource,
  XlsxViewerEditing,
  XlsxViewerImages,
  XlsxViewerCharts,
  XlsxViewerSelection,
  XlsxViewerThumbnails,
  UseXlsxViewerThumbnailsOptions,
  XlsxViewerZoom,
  XlsxViewerTables,
} from "./types";

export {
  XlsxSourceError,
  loadVerifiedXlsxSource,
  resolveAllowedXlsxUrl,
  toXlsxLoadError,
} from "./runtime/xlsx-url-policy";
export type { ResolvedXlsxSource } from "./runtime/xlsx-url-policy";

import {
  columnLabel as coreColumnLabel,
  rangeToA1 as coreRangeToA1,
} from "./core";
import type { XlsxCellAddress, XlsxCellRange } from "./types";

export function columnLabel(col: number): string {
  return coreColumnLabel(col);
}

export function rangeToA1(range: XlsxCellRange): string {
  return coreRangeToA1(range);
}

export {
  createXlsxBehaviorReferenceDraft,
  createXlsxCellReferenceDraft,
  createXlsxChartElementReferenceDraft,
  createXlsxChartReferenceDraft,
  createXlsxColumnReferenceDraft,
  createXlsxCommentReferenceDraft,
  createXlsxDrawingReferenceDraft,
  createXlsxRangeReferenceDraft,
  createXlsxRegionReferenceDraft,
  createXlsxRowReferenceDraft,
  createXlsxTableCellReferenceDraft,
  createXlsxTableReferenceDraft,
  createXlsxTableRowReferenceDraft,
  createXlsxWorksheetReferenceDraft,
  describeXlsxBehavior,
  describeXlsxChart,
  describeXlsxChartElement,
  describeXlsxComment,
  describeXlsxDrawing,
  describeXlsxReference,
  describeXlsxTable,
  describeXlsxTableCell,
  describeXlsxTableRow,
  resolveXlsxReference,
} from "./reference-adapter";
export type {
  XlsxChartElementTarget,
  XlsxOfficeReference,
  XlsxOfficeReferenceDraft,
  XlsxReferenceCellSnapshot,
  XlsxReferenceComment,
  XlsxReferenceContext,
  XlsxReferenceDrawing,
  XlsxReferenceSheet,
  XlsxReferenceTable,
  XlsxTableSubObjectTarget,
} from "./reference-adapter";
export {
  createXlsxBehaviorRecords,
  xlsxBehaviorSheetLocator,
  XLSX_BEHAVIOR_REFERENCE_KIND,
} from "./xlsx-behaviors";
export type {
  XlsxBehaviorRecord,
  XlsxBehaviorScope,
  XlsxBehaviorSheet,
  XlsxBehaviorSource,
  XlsxConditionalFormatSource,
  XlsxDataValidationSource,
  XlsxDefinedNameSource,
  XlsxFormulaCell,
  XlsxProtectionSource,
  XlsxBehaviorReferenceKind,
} from "./xlsx-behaviors";
export {
  createXlsxObjectRegistry,
  rankXlsxObjectCandidates,
  withXlsxBehaviors,
  xlsxBehaviorRecordsFromSource,
  xlsxChartObjectId,
  xlsxCommentDescriptor,
  xlsxDrawingDescriptor,
  xlsxObjectCandidateZIndex,
  xlsxStructuralObjectReliability,
  xlsxTableDescriptor,
  XLSX_BEHAVIOR_OBJECT_PROVIDER,
  XLSX_CHART_OBJECT_PROVIDER,
  XLSX_COMMENT_OBJECT_PROVIDER,
  XLSX_DRAWING_OBJECT_PROVIDER,
  XLSX_STAGE2_KINDS,
  XLSX_STAGE3_KINDS,
  XLSX_STAGE4_KINDS,
  XLSX_TABLE_OBJECT_PROVIDER,
} from "./xlsx-object-index";

export {
  XLSX_AGENT_TOOLS,
  boundingRangeForCells,
  buildXlsxCellStyleInputFromArgs,
  computeXlsxCellDiffs,
  countRangeCells,
  createBlankXlsxWorkbook,
  createXlsxAgentId,
  createXlsxAgentSession,
  createXlsxAgentSessionFromDriver,
  createXlsxFromJson,
  expandRangeCells,
  extractXlsxContent,
  formatXlsxDiffPreview,
  getXlsxAgentToolDefinition,
  isXlsxAgentToolName,
  normalizeXlsxAgentCell,
  normalizeXlsxAgentRange,
  normalizeXlsxColorInput,
  normalizeXlsxHexColor,
  validateXlsxAgentToolCall,
} from "./agent";
export type {
  CreateBlankXlsxWorkbookOptions,
  CreateXlsxFromJsonSpec,
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
  XlsxAgentCellDiff,
  XlsxAgentCellMutationSnapshot,
  XlsxAgentCellSnapshot,
  XlsxAgentDriver,
  XlsxAgentNormalizedCell,
  XlsxAgentNormalizedRange,
  XlsxAgentProposalMetadata,
  XlsxAgentRecalculateResult,
  XlsxAgentToolAdapter,
  XlsxAgentToolName,
  XlsxAgentToolValidationResult,
  XlsxDriverSessionOptions,
  XlsxExtractFormat,
  XlsxExtractedSheet,
  XlsxExtractedWorkbook,
  XlsxHeadlessAgentSession,
  XlsxHeadlessSessionOptions,
  XlsxHeadlessSessionSource,
  XlsxJsonSheetSpec,
} from "./agent";

// ── Lazy legacy / ODF / tabular format converters (0 KB initial bundle) ──

export type {
  LegacyCellModel,
  LegacyCellValue,
  LegacyEmbeddedImage,
  LegacyMergedRange,
  LegacySheetModel,
  LegacyWorkbookModel,
} from "./legacy/ooxml-builder";
export type {
  LegacySpreadsheetFormat,
  SpreadsheetSourceInspection,
} from "./legacy/source-detector";
export type { ParseHtmlTableOptions } from "./legacy/html-table-reader";
export type { ParseOdsOptions } from "./odf/ods-reader";

export async function inspectSpreadsheetSourceLazy(
  bytes: Uint8Array,
  fileName?: string,
  contentType?: string,
) {
  const mod = await import("./legacy/source-detector");
  return mod.inspectSpreadsheetSource(bytes, fileName, contentType);
}

export async function convertHtmlTableToXlsxBytesLazy(
  input: Uint8Array | string,
  options?: import("./legacy/html-table-reader").ParseHtmlTableOptions,
): Promise<Uint8Array> {
  const mod = await import("./legacy/html-table-reader");
  return mod.convertHtmlTableToXlsxBytes(input, options);
}

export async function convertExcelXml2003ToXlsxBytesLazy(
  input: Uint8Array | string,
): Promise<Uint8Array> {
  const mod = await import("./legacy/excel-xml2003");
  return mod.convertExcelXml2003ToXlsxBytes(input);
}

export async function convertOdsToXlsxBytesLazy(
  bytes: Uint8Array,
  options?: import("./odf/ods-reader").ParseOdsOptions,
): Promise<Uint8Array> {
  const mod = await import("./odf/ods-reader");
  return mod.convertOdsToXlsxBytes(bytes, options);
}

export async function convertTsvToXlsxBytesLazy(
  input: Uint8Array | string,
  options?: { sheetName?: string; delimiter?: string },
): Promise<Uint8Array> {
  const mod = await import("./legacy/tsv-reader");
  return mod.convertTsvToXlsxBytes(input, options);
}

export interface NormalizedSpreadsheetSource {
  /** Canonical bytes ready for `Workbook.fromBytes()` (XLSX or validated OLE2 BIFF8). */
  bytes: Uint8Array;
  /** Detected source format (e.g. `"xlsx"`, `"et"`, `"ett"`, `"xls"`, `"html-xls"`, `"excel-xml-2003"`, `"ods"`, `"tsv"`). */
  sourceFormat: string | undefined;
  /** Always `"xlsx"` for standard export. */
  defaultExportFormat: "xlsx";
  /** `true` when converted from legacy/non-OOXML format. */
  isConvertedFromLegacy: boolean;
  /** `true` when `bytes` were converted into a fresh OOXML `.xlsx` package. */
  convertedToXlsx: boolean;
  /** `true` when source is an OLE2 BIFF8 compound file. */
  isOle2Biff8: boolean;
}

/**
 * Magic-first spreadsheet normalizer with zero initial bundle overhead.
 * Rejects corrupted/encrypted/cloud-pointer files via `OfficeLoadError`,
 * dynamically imports the matching legacy/ODF/HTML/XML/TSV reader on demand,
 * and returns canonical bytes ready for `duke-sheets-wasm`.
 */
export async function normalizeSpreadsheetToXlsxBytes(
  input: Uint8Array,
  fileName?: string,
  contentType?: string,
): Promise<NormalizedSpreadsheetSource> {
  const { inspectSpreadsheetSource, validateAndPrepareOle2Biff8 } = await import("./legacy/source-detector");
  const inspection = inspectSpreadsheetSource(input, fileName, contentType);
  const format = inspection.sourceFormat;

  if (format === "html-xls") {
    const { convertHtmlTableToXlsxBytes } = await import("./legacy/html-table-reader");
    return {
      bytes: convertHtmlTableToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      convertedToXlsx: true,
      isOle2Biff8: false,
    };
  }
  if (format === "excel-xml-2003") {
    const { convertExcelXml2003ToXlsxBytes } = await import("./legacy/excel-xml2003");
    return {
      bytes: convertExcelXml2003ToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      convertedToXlsx: true,
      isOle2Biff8: false,
    };
  }
  if (format === "ods" || format === "ots") {
    const { convertOdsToXlsxBytes } = await import("./odf/ods-reader");
    return {
      bytes: convertOdsToXlsxBytes(input),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      convertedToXlsx: true,
      isOle2Biff8: false,
    };
  }
  if (format === "tsv" || format === "tab") {
    const { convertTsvToXlsxBytes } = await import("./legacy/tsv-reader");
    return {
      bytes: convertTsvToXlsxBytes(input, { delimiter: "\t" }),
      sourceFormat: format,
      defaultExportFormat: "xlsx",
      isConvertedFromLegacy: true,
      convertedToXlsx: true,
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
      convertedToXlsx: false,
      isOle2Biff8: true,
    };
  }

  return {
    bytes: input,
    sourceFormat: format,
    defaultExportFormat: "xlsx",
    isConvertedFromLegacy: inspection.isConvertedFromLegacy,
    convertedToXlsx: false,
    isOle2Biff8: false,
  };
}

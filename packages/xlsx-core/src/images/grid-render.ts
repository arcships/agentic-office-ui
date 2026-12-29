import { resolveWorkbookColor } from "../colors";
import type {
  WpsCellImagesState,
  XlsxAutoFilterColumn,
  XlsxAutoFilterRange,
  XlsxCellAddress,
  XlsxCellTextRun,
  XlsxConditionalDataBarRule,
  XlsxConditionalFormatIcon,
  XlsxConditionalFormatRule,
  XlsxConditionalFormatValueObject,
  XlsxConditionalIconSetRule,
  XlsxCellRange,
  XlsxCellHyperlink,
  XlsxCellComment,
  XlsxDataValidation,
  XlsxDefinedName,
  XlsxFormControl,
  XlsxFreezePanes,
  XlsxImage,
  XlsxPageBreak,
  XlsxPageMargins,
  XlsxPageSetup,
  XlsxPivotTable,
  XlsxPrintOptions,
  XlsxPrintTitles,
  XlsxResolvedCellStyle,
  XlsxShape,
  XlsxSlicer,
  XlsxSparkline,
  XlsxTable,
  XlsxTableStyleDefinition,
  XlsxThemePalette,
} from "../types";
import {
  type ArchiveEntries,
  type ContentTypesState,
  DRAWING_REL_TYPE,
  REL_NS,
  type RelationshipRecord,
  type WorkbookFormControlOrigin,
  type WorkbookImageOrigin,
  type WorkbookImageSheetOrigin,
  type WorkbookShapeOrigin,
  getChildElements,
  getFirstChild,
  getFirstDescendant,
  getLocalElements,
  getRelationshipId,
  parseA1CellReference,
  parseA1RangeReference,
  parseColumnReference,
  parseContentTypes,
  parseRelationships,
  parseXml,
  readArchiveText,
  relsPathForDocument,
} from "./image-parser";
import {
  parseInlineRichTextCell,
  parseSharedStringRichText,
} from "./rich-text";
import {
  measureColumnCharacterWidthPx,
  measureOfficeDigitWidthPt,
  MIN_COL_WIDTH_PX,
  MIN_ROW_HEIGHT_PX,
  resolveOfficeColumnWidthPixels,
  resolveOfficeDefaultColumnWidthPixels,
  resolveWorksheetDefaultRowHeightPixels,
} from "./column-width";
import {
  type ThemeState,
  buildThemePalette,
  hasEnabledSpreadsheetFlag,
  parseSpreadsheetAlignment,
  parseSpreadsheetColor,
  parseSpreadsheetFont,
  parseSpreadsheetFill,
  parseSpreadsheetBorder,
  parseWorkbookStyles,
  parseWorkbookTheme,
} from "./theme-palette";
import {
  parseWorkbookPrintMetadata,
  parseWorksheetPrintState,
} from "../print/page-setup";
import { definedNamesForWorksheet, parseWorkbookDefinedNames } from "../defined-names";
import { parseWorksheetPivotTables, parseWorksheetSlicers } from "../pivot";

// ── Types ───────────────────────────────────────────────────────────────────

type WorkbookSheetInfo = {
  kind: "chartsheet" | "worksheet";
  name: string;
  path: string;
};

export type WorkbookSheetState = {
  /**
   * `<autoFilter>` definitions of the worksheet. Table filters are appended by
   * `composeAutoFilterRanges` once the table parts are parsed.
   */
  autoFilterRanges?: XlsxAutoFilterRange[];
  /** Workbook and sheet-scoped defined names visible on this worksheet. */
  definedNames?: XlsxDefinedName[];
  /** Pivot tables anchored on this worksheet. */
  pivotTables?: XlsxPivotTable[];
  /** Slicers attached to this worksheet's pivot tables. */
  slicers?: XlsxSlicer[];
  cachedFormulaValues: Record<string, string>;
  /**
   * Explicit cell style ids (`<c r="A1" s="3">`), keyed by A1 address. The
   * table-style resolver uses the referenced `styleById` record's declared
   * subtrees to decide which cell formatting overrides the table style.
   */
  cellStyleIds?: Record<string, number>;
  /**
   * Cells whose explicit style carries rotation or shrink-to-fit alignment,
   * keyed by A1 address. Only these cells need the extra map; renderers fall
   * back to row/column styles for every other cell.
   */
  cellTextLayouts?: Record<string, { shrinkToFit?: boolean; textRotation?: number }>;
  /**
   * Frozen split counts read from the worksheet XML. `undefined` when the
   * archive was not parsed, `null` when the sheet declares no frozen pane.
   */
  freezePanes?: XlsxFreezePanes | null;
  columnWidthCharacterWidthPx?: number;
  /**
   * Widest digit of the workbook's default font, in points. A stored column
   * width counts those digits, so every stored-width conversion needs it.
   */
  columnDigitWidthPt?: number;
  colWidthOverridesPx: Record<number, number>;
  colStyleIds: Record<number, number>;
  conditionalFormatRules: XlsxConditionalFormatRule[];
  hyperlinks: XlsxCellHyperlink[];
  comments: XlsxCellComment[];
  dataValidations?: XlsxDataValidation[];
  defaultColWidthPx: number;
  defaultRowHeightPx: number;
  hasHorizontalMerges: boolean;
  hasVerticalMerges: boolean;
  maxHorizontalMergeEndCol: number;
  maxVerticalMergeEndRow: number;
  mergedRegions: XlsxCellRange[];
  maxContentCol: number;
  maxContentRow: number;
  minContentCol: number;
  minContentRow: number;
  hiddenCols: number[];
  hiddenRows: number[];
  /** Print fields parsed from `pageSetup`; `undefined` when XML was skipped. */
  pageSetup?: XlsxPageSetup;
  /** Print fields parsed from `printOptions`; `undefined` when XML was skipped. */
  printOptions?: XlsxPrintOptions;
  /** Page margins parsed from `pageMargins`; `undefined` when XML was skipped. */
  pageMargins?: XlsxPageMargins;
  rowBreaks?: XlsxPageBreak[];
  colBreaks?: XlsxPageBreak[];
  /** Areas from `_xlnm.Print_Area`; empty means the whole used range prints. */
  printAreas?: XlsxCellRange[];
  /** Repeated rows/columns from `_xlnm.Print_Titles`. */
  printTitles?: XlsxPrintTitles;
  rowHeightOverridesPx: Record<number, number>;
  rowStyleIds: Record<number, number>;
  /** Rich-text runs per A1 address for cells that store several formatted runs. */
  richTextCells: Record<string, XlsxCellTextRun[]>;
  /**
   * `<sheetView rightToLeft="1">`: Excel's right-to-left sheet view. The grid
   * mirrors column order, headers and frozen panes; the data model is
   * unchanged.
   */
  rightToLeft: boolean;
  showGridLines: boolean;
  sparklines: XlsxSparkline[];
  zoomScale: number;
};

type ParseWorkbookStructureOptions = {
  includeCachedFormulaValues?: boolean;
  themePalette?: XlsxThemePalette | null;
  /**
   * Resolved cell styles, so the parser only records cells whose alignment
   * actually needs rotation or shrink-to-fit handling.
   */
  styleById?: Record<number, XlsxResolvedCellStyle> | null;
  /**
   * Runs of `xl/sharedStrings.xml`, indexed by shared-string id.
   *
   * `parseWorkbookStructureAssetsFromArchive` parses the table once and passes
   * it to every worksheet; callers that re-parse a single sheet (structure
   * edits) may omit it and let `parseSheetState` read the archive itself.
   */
  sharedStringRuns?: ReadonlyArray<XlsxCellTextRun[] | null>;
};

export type WorkbookTableMetadata = {
  autoFilter?: XlsxAutoFilterRange;
  columns?: XlsxTable["columns"];
  displayName?: string;
  end?: XlsxCellAddress;
  headerRowCount?: number;
  headerRowCellStyle?: string;
  name?: string;
  reference?: string;
  start?: XlsxCellAddress;
  styleInfo?: XlsxTable["styleInfo"];
  totalsRowCount?: number;
  totalsRowShown?: boolean;
};

export type WorkbookImageAssets = {
  archive: ArchiveEntries;
  /**
   * WPS `xl/cellimages.xml` entries keyed by `xdr:cNvPr@name`, referenced by
   * `=DISPIMG("ID", mode)` cell formulas. Preserved verbatim on export.
   */
  cellImages?: WpsCellImagesState | null;
  /**
   * Drawing attachments for chartsheets, indexed by chartsheet index.
   * Worksheet drawings live in `sheetOrigins`, indexed by worksheet index;
   * workbook.xml tab order is never used for these arrays. Optional so assets
   * built by older hosts stay valid.
   */
  chartsheetOrigins?: Array<WorkbookImageSheetOrigin | null>;
  formControlOriginsById: Map<string, WorkbookFormControlOrigin>;
  formControlsByWorkbookSheetIndex: XlsxFormControl[][];
  imageOriginsById: Map<string, WorkbookImageOrigin>;
  imagesByWorkbookSheetIndex: XlsxImage[][];
  namedCellStyleByName: Record<string, XlsxResolvedCellStyle>;
  objectUrls: string[];
  shapeOriginsById: Map<string, WorkbookShapeOrigin>;
  shapesByWorkbookSheetIndex: XlsxShape[][];
  sheetPathsByWorkbookSheetIndex: string[];
  sheetStatesByWorkbookSheetIndex: Array<WorkbookSheetState | null>;
  sheetOrigins: Array<WorkbookImageSheetOrigin | null>;
  styleById: Record<number, XlsxResolvedCellStyle>;
  tableMetadataByWorkbookSheetIndex: WorkbookTableMetadata[][];
  tableStyleByName: Record<string, XlsxTableStyleDefinition>;
  themePalette: XlsxThemePalette;
};

export type WorkbookStructureAssets = Pick<
  WorkbookImageAssets,
  | "namedCellStyleByName"
  | "sheetStatesByWorkbookSheetIndex"
  | "styleById"
  | "tableMetadataByWorkbookSheetIndex"
  | "tableStyleByName"
  | "themePalette"
>;

export type WorkbookChartStyleAssets = Pick<
  WorkbookImageAssets,
  | "archive"
  | "chartsheetOrigins"
  | "sheetOrigins"
  | "themePalette"
> & {
  /**
   * Sheet metrics used to normalise `chartUserShapes` anchors to chart-relative
   * fractions. Optional so hand-built asset objects from older hosts stay valid;
   * `parseWorkbookChartStyleAssets` and `parseWorkbookImageAssets` provide it.
   */
  sheetStatesByWorkbookSheetIndex?: WorkbookImageAssets["sheetStatesByWorkbookSheetIndex"];
};

// ── Sparklines ─────────────────────────────────────────────────────────────

function parseSheetSparklines(
  document: XMLDocument,
  themePalette?: XlsxThemePalette | null
) {
  const sparklines: XlsxSparkline[] = [];

  for (const groupNode of getLocalElements(document, "sparklineGroup")) {
    const rawType = groupNode.getAttribute("type");
    const sparklineType: XlsxSparkline["type"] = rawType === "column"
      ? "column"
      : rawType === "stacked"
        ? "winLoss"
        : "line";

    const markersNode = getFirstChild(groupNode, "markers");
    const negativeNode = getFirstChild(groupNode, "negative");
    const colorSeries = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorSeries")), themePalette);
    const colorNegative = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorNegative")), themePalette);
    const colorMarkers = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorMarkers")), themePalette);
    const colorFirst = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorFirst")), themePalette);
    const colorLast = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorLast")), themePalette);
    const colorHigh = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorHigh")), themePalette);
    const colorLow = resolveWorkbookColor(parseSpreadsheetColor(getFirstChild(groupNode, "colorLow")), themePalette);
    const sparklineCollectionNode = getFirstChild(groupNode, "sparklines");
    if (!sparklineCollectionNode) {
      continue;
    }

    for (const sparklineNode of getChildElements(sparklineCollectionNode, "sparkline")) {
      const formula = getFirstChild(sparklineNode, "f")?.textContent ?? "";
      const targetReference = getFirstChild(sparklineNode, "sqref")?.textContent ?? "";
      const range = parseFormulaRangeReference(formula);
      const target = parseFormulaCellReference(targetReference);
      if (!range || !target) {
        continue;
      }

      sparklines.push({
        color: colorSeries ?? undefined,
        firstColor: colorFirst ?? undefined,
        highColor: colorHigh ?? undefined,
        lastColor: colorLast ?? undefined,
        lowColor: colorLow ?? undefined,
        markerColor: colorMarkers ?? undefined,
        markers: hasEnabledSpreadsheetFlag(markersNode),
        negative: hasEnabledSpreadsheetFlag(negativeNode),
        negativeColor: colorNegative ?? undefined,
        range,
        target,
        type: sparklineType
      });
    }
  }

  return sparklines;
}

// ── Formula reference helpers ──────────────────────────────────────────────

function stripSheetNameFromFormulaReference(reference: string) {
  const trimmed = reference.trim();
  const bangIndex = trimmed.lastIndexOf("!");
  return bangIndex >= 0 ? trimmed.slice(bangIndex + 1) : trimmed;
}

function parseFormulaCellReference(reference: string) {
  const normalized = stripSheetNameFromFormulaReference(reference).split(/\s+/)[0] ?? "";
  return parseA1CellReference(normalized);
}

function parseFormulaRangeReference(reference: string) {
  return parseA1RangeReference(stripSheetNameFromFormulaReference(reference));
}

// ── Conditional formatting ─────────────────────────────────────────────────

function parseSqrefRanges(sqref: string | null | undefined): XlsxCellRange[] {
  if (!sqref) {
    return [];
  }

  return sqref
    .trim()
    .split(/\s+/)
    .flatMap((reference) => {
      const range = parseA1RangeReference(reference);
      return range ? [range] : [];
    });
}

// ── Data validation ────────────────────────────────────────────────────────

function parseBooleanAttribute(node: Element, name: string, fallback: boolean): boolean {
  const value = node.getAttribute(name);
  if (value === null) {
    return fallback;
  }
  return value !== "0" && value.toLocaleLowerCase() !== "false";
}

function parseSheetDataValidations(document: Document): XlsxDataValidation[] {
  return getLocalElements(document, "dataValidation").flatMap((node) => {
    if (node.namespaceURI && node.namespaceURI !== SPREADSHEET_NS) {
      return [];
    }
    const ranges = parseSqrefRanges(node.getAttribute("sqref"));
    const validationType = node.getAttribute("type");
    if (!validationType || ranges.length === 0) {
      return [];
    }

    const isList = validationType.toLocaleLowerCase() === "list";
    const formula1 = getFirstChild(node, "formula1")?.textContent?.trim() || undefined;
    const formula2 = getFirstChild(node, "formula2")?.textContent?.trim() || undefined;
    return [{
      allowBlank: node.hasAttribute("allowBlank")
        ? parseBooleanAttribute(node, "allowBlank", true)
        : undefined,
      errorMessage: node.getAttribute("error") ?? undefined,
      errorStyle: node.getAttribute("errorStyle") ?? "stop",
      errorTitle: node.getAttribute("errorTitle") ?? undefined,
      inputMessage: node.getAttribute("prompt") ?? undefined,
      inputTitle: node.getAttribute("promptTitle") ?? undefined,
      listSource: isList ? formula1 : undefined,
      operator: node.getAttribute("operator") ?? undefined,
      ranges,
      showDropdown: isList ? !parseBooleanAttribute(node, "showDropDown", false) : undefined,
      showErrorAlert: parseBooleanAttribute(node, "showErrorMessage", true),
      showInputMessage: parseBooleanAttribute(node, "showInputMessage", false),
      validationType,
      value1: isList ? undefined : formula1,
      value2: isList ? undefined : formula2,
    } satisfies XlsxDataValidation];
  });
}

function parseConditionalFormatValueObject(node: Element | null): XlsxConditionalFormatValueObject | null {
  if (!node) {
    return null;
  }

  const type = node.getAttribute("type");
  if (!type) {
    return null;
  }

  const rawValue = node.getAttribute("val") ?? getFirstChild(node, "f")?.textContent ?? undefined;
  const numericValue = rawValue !== undefined ? Number(rawValue) : Number.NaN;
  const isFormula = type.trim().toLowerCase() === "formula";
  return {
    type,
    value: Number.isFinite(numericValue)
      ? numericValue
      : isFormula && rawValue !== undefined && rawValue.trim().length > 0
        ? rawValue.trim()
        : undefined
  };
}

function parseSpreadsheetBooleanAttribute(node: Element | null, name: string) {
  if (!node) {
    return undefined;
  }

  const value = node.getAttribute(name);
  if (value === null) {
    return undefined;
  }

  return value !== "0" && value !== "false";
}

function parseStandardConditionalFormatRule(
  cfRuleNode: Element,
  ranges: XlsxCellRange[]
): (XlsxConditionalFormatRule & { id?: string }) | null {
  const type = cfRuleNode.getAttribute("type");
  const rawPriority = Number(cfRuleNode.getAttribute("priority") ?? Number.NaN);
  const priority = Number.isFinite(rawPriority) ? rawPriority : Number.MAX_SAFE_INTEGER;

  if (type === "colorScale") {
    const colorScaleNode = getFirstChild(cfRuleNode, "colorScale");
    if (!colorScaleNode) {
      return null;
    }

    const cfvos = getChildElements(colorScaleNode, "cfvo")
      .map((node) => parseConditionalFormatValueObject(node))
      .filter((value): value is XlsxConditionalFormatValueObject => Boolean(value));
    const colors = getChildElements(colorScaleNode, "color")
      .map((node) => parseSpreadsheetColor(node))
      .filter((value): value is Record<string, unknown> => Boolean(value));
    if (cfvos.length === 0 || colors.length === 0) {
      return null;
    }

    return {
      cfvos,
      colors,
      kind: "colorScale",
      priority,
      ranges
    };
  }

  if (type === "dataBar") {
    const dataBarNode = getFirstChild(cfRuleNode, "dataBar");
    if (!dataBarNode) {
      return null;
    }

    const cfvos = getChildElements(dataBarNode, "cfvo")
      .map((node) => parseConditionalFormatValueObject(node))
      .filter((value): value is XlsxConditionalFormatValueObject => Boolean(value));
    if (cfvos.length === 0) {
      return null;
    }

    const extId = getFirstDescendant(cfRuleNode, "id")?.textContent?.trim() || undefined;
    return {
      cfvos,
      color: parseSpreadsheetColor(getFirstChild(dataBarNode, "color")),
      kind: "dataBar",
      priority,
      ranges,
      id: extId
    };
  }

  if (type === "iconSet") {
    const iconSetNode = getFirstChild(cfRuleNode, "iconSet");
    if (!iconSetNode) {
      return null;
    }

    const iconSetName = iconSetNode.getAttribute("iconSet");
    const cfvos = getChildElements(iconSetNode, "cfvo")
      .map((node) => parseConditionalFormatValueObject(node))
      .filter((value): value is XlsxConditionalFormatValueObject => Boolean(value));
    if (!iconSetName || cfvos.length === 0) {
      return null;
    }

    return {
      cfvos,
      icons: cfvos.map((_, index) => ({
        iconId: index,
        iconSet: iconSetName
      })),
      kind: "iconSet",
      priority,
      ranges,
      reverse: parseSpreadsheetBooleanAttribute(iconSetNode, "reverse"),
      showValue: parseSpreadsheetBooleanAttribute(iconSetNode, "showValue")
    };
  }

  return null;
}

function parseExtendedConditionalFormatRule(
  cfRuleNode: Element,
  ranges: XlsxCellRange[]
): (XlsxConditionalFormatRule & { id?: string }) | null {
  const type = cfRuleNode.getAttribute("type");
  const ruleId = cfRuleNode.getAttribute("id") ?? undefined;
  const rawPriority = Number(cfRuleNode.getAttribute("priority") ?? Number.NaN);
  const priority = Number.isFinite(rawPriority) ? rawPriority : Number.MAX_SAFE_INTEGER;

  if (type === "dataBar") {
    const dataBarNode = getFirstChild(cfRuleNode, "dataBar");
    if (!dataBarNode) {
      return null;
    }

    const cfvos = getChildElements(dataBarNode, "cfvo")
      .map((node) => parseConditionalFormatValueObject(node))
      .filter((value): value is XlsxConditionalFormatValueObject => Boolean(value));
    if (cfvos.length === 0) {
      return null;
    }

    return {
      axisColor: parseSpreadsheetColor(getFirstChild(dataBarNode, "axisColor")),
      border: parseSpreadsheetBooleanAttribute(dataBarNode, "border"),
      borderColor: parseSpreadsheetColor(getFirstChild(dataBarNode, "borderColor")),
      cfvos,
      color: parseSpreadsheetColor(getFirstChild(dataBarNode, "fillColor")),
      gradient: parseSpreadsheetBooleanAttribute(dataBarNode, "gradient"),
      kind: "dataBar",
      maxLength: Number(dataBarNode.getAttribute("maxLength") ?? Number.NaN),
      minLength: Number(dataBarNode.getAttribute("minLength") ?? Number.NaN),
      negativeBarBorderColorSameAsPositive: parseSpreadsheetBooleanAttribute(dataBarNode, "negativeBarBorderColorSameAsPositive"),
      negativeBorderColor: parseSpreadsheetColor(getFirstChild(dataBarNode, "negativeBorderColor")),
      negativeFillColor: parseSpreadsheetColor(getFirstChild(dataBarNode, "negativeFillColor")),
      priority,
      ranges,
      showValue: parseSpreadsheetBooleanAttribute(dataBarNode, "showValue"),
      id: ruleId
    };
  }

  if (type === "iconSet") {
    const iconSetNode = getFirstChild(cfRuleNode, "iconSet");
    if (!iconSetNode) {
      return null;
    }

    const cfvos = getChildElements(iconSetNode, "cfvo")
      .map((node) => parseConditionalFormatValueObject(node))
      .filter((value): value is XlsxConditionalFormatValueObject => Boolean(value));
    const icons = getChildElements(iconSetNode, "cfIcon")
      .map((iconNode) => {
        const iconSet = iconNode.getAttribute("iconSet");
        const rawIconId = Number(iconNode.getAttribute("iconId") ?? Number.NaN);
        if (!iconSet || !Number.isFinite(rawIconId)) {
          return null;
        }

        return {
          iconId: rawIconId,
          iconSet
        } satisfies XlsxConditionalFormatIcon;
      })
      .filter((icon): icon is XlsxConditionalFormatIcon => Boolean(icon));

    if (cfvos.length === 0 || icons.length === 0) {
      return null;
    }

    return {
      cfvos,
      icons,
      kind: "iconSet",
      priority,
      ranges,
      reverse: parseSpreadsheetBooleanAttribute(iconSetNode, "reverse"),
      showValue: parseSpreadsheetBooleanAttribute(iconSetNode, "showValue"),
      id: ruleId
    };
  }

  return null;
}

function mergeConditionalFormatRule(
  baseRule: XlsxConditionalFormatRule & { id?: string },
  extendedRule: XlsxConditionalFormatRule & { id?: string }
) {
  if (baseRule.kind !== extendedRule.kind) {
    return baseRule;
  }

  if (baseRule.kind === "colorScale" && extendedRule.kind === "colorScale") {
    return {
      ...baseRule,
      ...extendedRule,
      cfvos: extendedRule.cfvos.length > 0 ? extendedRule.cfvos : baseRule.cfvos,
      colors: extendedRule.colors.length > 0 ? extendedRule.colors : baseRule.colors,
      priority: Number.isFinite(extendedRule.priority) ? extendedRule.priority : baseRule.priority,
      ranges: extendedRule.ranges.length > 0 ? extendedRule.ranges : baseRule.ranges
    };
  }

  if (baseRule.kind === "dataBar" && extendedRule.kind === "dataBar") {
    const merged: XlsxConditionalDataBarRule & { id?: string } = {
      ...baseRule,
      ...extendedRule,
      axisColor: extendedRule.axisColor ?? baseRule.axisColor,
      border: extendedRule.border ?? baseRule.border,
      cfvos: extendedRule.cfvos.length > 0 ? extendedRule.cfvos : baseRule.cfvos,
      color: extendedRule.color ?? baseRule.color,
      negativeBarBorderColorSameAsPositive: extendedRule.negativeBarBorderColorSameAsPositive ?? baseRule.negativeBarBorderColorSameAsPositive,
      negativeBorderColor: extendedRule.negativeBorderColor ?? baseRule.negativeBorderColor,
      negativeFillColor: extendedRule.negativeFillColor ?? baseRule.negativeFillColor,
      priority: Number.isFinite(extendedRule.priority) ? extendedRule.priority : baseRule.priority,
      ranges: extendedRule.ranges.length > 0 ? extendedRule.ranges : baseRule.ranges
    };
    return merged;
  }

  if (baseRule.kind === "iconSet" && extendedRule.kind === "iconSet") {
    const merged: XlsxConditionalIconSetRule & { id?: string } = {
      ...baseRule,
      ...extendedRule,
      cfvos: extendedRule.cfvos.length > 0 ? extendedRule.cfvos : baseRule.cfvos,
      icons: extendedRule.icons.length > 0 ? extendedRule.icons : baseRule.icons,
      priority: Number.isFinite(extendedRule.priority) ? extendedRule.priority : baseRule.priority,
      ranges: extendedRule.ranges.length > 0 ? extendedRule.ranges : baseRule.ranges
    };
    return merged;
  }

  return baseRule;
}

import { SPREADSHEET_NS } from "./image-parser";

function parseConditionalFormatRules(document: Document) {
  const standardRules: Array<XlsxConditionalFormatRule & { id?: string }> = [];
  const extendedRules: Array<XlsxConditionalFormatRule & { id?: string }> = [];

  getLocalElements(document, "conditionalFormatting").forEach((conditionalFormattingNode) => {
    const isExtended = conditionalFormattingNode.namespaceURI !== SPREADSHEET_NS;
    const ranges = isExtended
      ? parseSqrefRanges(getFirstChild(conditionalFormattingNode, "sqref")?.textContent ?? "")
      : parseSqrefRanges(conditionalFormattingNode.getAttribute("sqref"));

    getChildElements(conditionalFormattingNode, "cfRule").forEach((cfRuleNode) => {
      const parsedRule = isExtended
        ? parseExtendedConditionalFormatRule(cfRuleNode, ranges)
        : parseStandardConditionalFormatRule(cfRuleNode, ranges);
      if (parsedRule) {
        if (isExtended) {
          extendedRules.push(parsedRule);
        } else {
          standardRules.push(parsedRule);
        }
      }
    });
  });

  const mergedRules: XlsxConditionalFormatRule[] = [];
  const usedExtendedRuleIds = new Set<string>();
  const extendedRulesById = new Map(
    extendedRules
      .filter((rule) => typeof rule.id === "string" && rule.id.length > 0)
      .map((rule) => [rule.id as string, rule])
  );

  standardRules.forEach((rule) => {
    const matchingExtendedRule = rule.id ? extendedRulesById.get(rule.id) : undefined;
    if (matchingExtendedRule) {
      usedExtendedRuleIds.add(rule.id as string);
      mergedRules.push(mergeConditionalFormatRule(rule, matchingExtendedRule));
      return;
    }

    mergedRules.push(rule);
  });

  extendedRules.forEach((rule) => {
    if (rule.id && usedExtendedRuleIds.has(rule.id)) {
      return;
    }

    mergedRules.push(rule);
  });

  return mergedRules
    .map((rule) => {
      const nextRule = { ...rule } as XlsxConditionalFormatRule & { id?: string };
      delete nextRule.id;
      return nextRule;
    })
    .filter((rule) => rule.ranges.length > 0)
    .sort((left, right) => left.priority - right.priority);
}

function parseCellHyperlinks(archive: ArchiveEntries, path: string, document: Document): XlsxCellHyperlink[] {
  const rawRelationships = new Map<string, string>();
  const relsXml = readArchiveText(archive, relsPathForDocument(path));
  const relsDocument = relsXml ? parseXml(relsXml) : null;
  if (relsDocument) {
    for (const node of getLocalElements(relsDocument, "Relationship")) {
      const id = node.getAttribute("Id");
      const target = node.getAttribute("Target");
      if (id && target) rawRelationships.set(id, target);
    }
  }
  const hyperlinks: XlsxCellHyperlink[] = [];
  for (const node of getLocalElements(document, "hyperlink")) {
    const cell = parseA1CellReference(node.getAttribute("ref")?.split(":")[0] ?? "");
    const relationshipId = getRelationshipId(node);
    const location = node.getAttribute("location");
    const target = relationshipId ? rawRelationships.get(relationshipId) : location ? `#${location}` : undefined;
    if (!cell || !target) continue;
    hyperlinks.push({ cell, target, tooltip: node.getAttribute("tooltip") ?? undefined });
  }
  return hyperlinks;
}

function parseCellComments(archive: ArchiveEntries, path: string): XlsxCellComment[] {
  const relationships = parseRelationships(archive, relsPathForDocument(path), path);
  const commentsRelationship = [...relationships.values()].find((entry) => entry.type.endsWith("/comments"));
  if (!commentsRelationship) return [];
  const commentsXml = readArchiveText(archive, commentsRelationship.target);
  const commentsDocument = commentsXml ? parseXml(commentsXml) : null;
  if (!commentsDocument) return [];
  const authors = getLocalElements(commentsDocument, "author").map((node) => node.textContent ?? "");
  return getLocalElements(commentsDocument, "comment").flatMap((node) => {
    const cell = parseA1CellReference(node.getAttribute("ref") ?? "");
    if (!cell) return [];
    const authorId = Number(node.getAttribute("authorId") ?? Number.NaN);
    const text = getFirstChild(node, "text")?.textContent ?? "";
    const author = Number.isFinite(authorId) ? authors[authorId] : undefined;
    return [{ cell, text, author: author || undefined }];
  });
}

// ── Freeze panes ───────────────────────────────────────────────────────────

/**
 * Read the frozen split counts declared by a worksheet part. Used by the sheet
 * model so XML authoring and the workbook engine report the same value.
 */
export function parseWorksheetFreezePanesDocument(document: Document): XlsxFreezePanes | null {
  const pane = getLocalElements(document, "pane")[0];
  if (!pane) {
    return null;
  }
  const state = pane.getAttribute("state");
  if (state && state !== "frozen" && state !== "frozenSplit") {
    return null;
  }
  const topLeft = parseA1CellReference(pane.getAttribute("topLeftCell") ?? "");
  const rawRow = Number(pane.getAttribute("ySplit") ?? Number.NaN);
  const rawCol = Number(pane.getAttribute("xSplit") ?? Number.NaN);
  const row = Number.isFinite(rawRow) ? Math.max(0, Math.floor(rawRow)) : topLeft?.row ?? 0;
  const col = Number.isFinite(rawCol) ? Math.max(0, Math.floor(rawCol)) : topLeft?.col ?? 0;
  return row > 0 || col > 0 ? { row, col } : null;
}

// ── Sheet state parsing ────────────────────────────────────────────────────

/** Text-layout flags of a resolved style, or `null` when it inherits plain layout. */
function textLayoutOfStyle(
  style: XlsxResolvedCellStyle | undefined,
): { shrinkToFit?: boolean; textRotation?: number } | null {
  const alignment = style?.alignment;
  if (!alignment) return null;
  const layout: { shrinkToFit?: boolean; textRotation?: number } = {};
  const rawRotation = alignment.rotation ?? alignment.textRotation;
  if (typeof rawRotation === "number" && Number.isFinite(rawRotation)
    && rawRotation >= 0 && rawRotation <= 180 && rawRotation !== 0) {
    layout.textRotation = rawRotation;
  }
  if (alignment.shrinkToFit === true) {
    layout.shrinkToFit = true;
  }
  return layout.textRotation !== undefined || layout.shrinkToFit ? layout : null;
}

export function parseSheetState(
  archive: ArchiveEntries,
  path: string,
  options?: ParseWorkbookStructureOptions & {
    defaultFont?: {
      family?: string;
      sizePt?: number;
    } | null;
  }
): WorkbookSheetState | null {
  const xml = readArchiveText(archive, path);
  if (!xml) {
    return null;
  }

  const document = parseXml(xml);
  if (!document) {
    return null;
  }

  const includeCachedFormulaValues = options?.includeCachedFormulaValues ?? true;
  const autoFilterRanges = parseWorksheetAutoFilter(document);
  const cachedFormulaValues: Record<string, string> = {};
  const conditionalFormatRules = parseConditionalFormatRules(document);
  const dataValidations = parseSheetDataValidations(document);
  const printState = parseWorksheetPrintState(document);
  const hyperlinks = parseCellHyperlinks(archive, path, document);
  const comments = parseCellComments(archive, path);
  const sparklines = parseSheetSparklines(document, options?.themePalette);
  const mergedRegions = getLocalElements(document, "mergeCell")
    .map((node) => parseA1RangeReference(node.getAttribute("ref") ?? ""))
    .filter((range): range is XlsxCellRange => range !== null);
  const hasHorizontalMerges = mergedRegions.some((range) => range.end.col > range.start.col);
  const hasVerticalMerges = mergedRegions.some((range) => range.end.row > range.start.row);
  const freezePanes = parseWorksheetFreezePanesDocument(document);
  const sheetFormatNode = getLocalElements(document, "sheetFormatPr")[0] ?? null;
  const sheetViewNode = getLocalElements(document, "sheetView")[0] ?? null;
  const rowHeightOverridesPx: Record<number, number> = {};
  const colWidthOverridesPx: Record<number, number> = {};
  const rowStyleIds: Record<number, number> = {};
  const colStyleIds: Record<number, number> = {};
  const cellStyleIds: Record<string, number> = {};
  const cellTextLayouts: Record<string, { shrinkToFit?: boolean; textRotation?: number }> = {};
  let minContentCol = Number.POSITIVE_INFINITY;
  let minContentRow = Number.POSITIVE_INFINITY;
  let maxContentCol = -1;
  let maxContentRow = -1;
  const columnWidthCharacterWidthPx = measureColumnCharacterWidthPx(
    options?.defaultFont?.family,
    options?.defaultFont?.sizePt
  );
  // Column widths are stored in characters of the default font and Excel lays
  // them out in points, so the grid needs the digit width in points as well as
  // the pixel advance above.
  const columnDigitWidthPt = measureOfficeDigitWidthPt(
    options?.defaultFont?.family,
    options?.defaultFont?.sizePt
  );

  const defaultRowHeight = Number(sheetFormatNode?.getAttribute("defaultRowHeight") ?? 15);
  const defaultColWidthPx = resolveOfficeDefaultColumnWidthPixels({
    baseColWidth: Number(sheetFormatNode?.getAttribute("baseColWidth") ?? Number.NaN),
    defaultColWidth: Number(sheetFormatNode?.getAttribute("defaultColWidth") ?? Number.NaN),
  }, columnDigitWidthPt);
  const rawZoomScale = Number(
    sheetViewNode?.getAttribute("zoomScale")
    ?? sheetViewNode?.getAttribute("zoomScaleNormal")
    ?? Number.NaN
  );
  const zoomScale = Number.isFinite(rawZoomScale) && rawZoomScale > 0
    ? rawZoomScale
    : 100;
  const trackContentCell = (cellRef: string | null) => {
    if (!cellRef) {
      return;
    }

    const cell = parseA1CellReference(cellRef);
    if (!cell) {
      return;
    }

    minContentCol = Math.min(minContentCol, cell.col);
    minContentRow = Math.min(minContentRow, cell.row);
    maxContentCol = Math.max(maxContentCol, cell.col);
    maxContentRow = Math.max(maxContentRow, cell.row);
  };
  const isMeaningfulCellNode = (cellNode: Element) => {
    if (getFirstChild(cellNode, "f") || getFirstChild(cellNode, "is")) {
      return true;
    }

    const valueNode = getFirstChild(cellNode, "v");
    return Boolean(valueNode && (valueNode.textContent ?? "").length > 0);
  };
  // Shared strings are parsed once per archive and reused by every worksheet;
  // a single-sheet re-parse (structure edits) reads the part itself.
  const sharedStringRuns = options?.sharedStringRuns
    ?? parseSharedStringRichText(archive);
  const richTextCells: Record<string, XlsxCellTextRun[]> = {};
  const trackRichTextCell = (cellRef: string | null, cellNode: Element) => {
    if (!cellRef) {
      return;
    }

    const cellType = cellNode.getAttribute("t");
    let runs: XlsxCellTextRun[] | null = null;
    if (cellType === "s") {
      const sharedStringIndex = Number.parseInt(
        getFirstChild(cellNode, "v")?.textContent ?? "",
        10
      );
      if (Number.isFinite(sharedStringIndex) && sharedStringIndex >= 0) {
        runs = sharedStringRuns[sharedStringIndex] ?? null;
      }
    } else if (cellType === "inlineStr") {
      runs = parseInlineRichTextCell(cellNode);
    }

    if (runs && runs.length > 1) {
      richTextCells[cellRef] = runs;
    }
  };

  getLocalElements(document, "row").forEach((rowNode) => {
    const rowIndex = Number(rowNode.getAttribute("r") ?? 0) - 1;
    const height = Number(rowNode.getAttribute("ht") ?? Number.NaN);
    const styleId = Number(rowNode.getAttribute("s") ?? Number.NaN);
    if (rowIndex >= 0 && Number.isFinite(height)) {
      rowHeightOverridesPx[rowIndex] = Math.max(MIN_ROW_HEIGHT_PX, Math.round(height * 1.33));
    }
    if (rowIndex >= 0 && Number.isFinite(styleId)) {
      rowStyleIds[rowIndex] = styleId;
    }

    getChildElements(rowNode, "c").forEach((cellNode) => {
      const cellRef = cellNode.getAttribute("r");
      if (isMeaningfulCellNode(cellNode)) {
        trackContentCell(cellRef);
      }
      trackRichTextCell(cellRef, cellNode);

      const cellStyleId = Number(cellNode.getAttribute("s") ?? Number.NaN);
      if (cellRef && Number.isFinite(cellStyleId)) {
        if (cellStyleId > 0) {
          cellStyleIds[cellRef] = cellStyleId;
        }
        const textLayout = textLayoutOfStyle(options?.styleById?.[cellStyleId]);
        if (textLayout) {
          cellTextLayouts[cellRef] = textLayout;
        }
      }

      if (includeCachedFormulaValues) {
        const formulaNode = getFirstChild(cellNode, "f");
        const valueNode = getFirstChild(cellNode, "v");
        if (formulaNode && valueNode && cellRef) {
          cachedFormulaValues[cellRef] = valueNode.textContent ?? "";
        }
      }
    });
  });

  const maxMetadataCol = Math.max(maxContentCol, 0) + 256;
  getLocalElements(document, "col").forEach((colNode) => {
    const min = Number(colNode.getAttribute("min") ?? 0) - 1;
    const max = Number(colNode.getAttribute("max") ?? 0) - 1;
    const width = Number(colNode.getAttribute("width") ?? Number.NaN);
    const styleId = Number(colNode.getAttribute("style") ?? Number.NaN);
    if (!Number.isFinite(width)) {
      if (!Number.isFinite(styleId)) {
        return;
      }
    }

    for (let col = min; col <= Math.min(max, maxMetadataCol); col += 1) {
      if (col >= 0) {
        if (Number.isFinite(width)) {
          const widthPx = resolveOfficeColumnWidthPixels(width, columnDigitWidthPt);
          colWidthOverridesPx[col] = widthPx;
        }
        if (Number.isFinite(styleId)) {
          colStyleIds[col] = styleId;
        }
      }
    }
  });

  return {
    autoFilterRanges,
    cachedFormulaValues,
    cellStyleIds: Object.keys(cellStyleIds).length > 0 ? cellStyleIds : undefined,
    cellTextLayouts: Object.keys(cellTextLayouts).length > 0 ? cellTextLayouts : undefined,
    freezePanes,
    richTextCells,
    columnWidthCharacterWidthPx,
    columnDigitWidthPt,
    colWidthOverridesPx,
    colStyleIds,
    conditionalFormatRules,
    dataValidations,
    hyperlinks,
    comments,
    defaultColWidthPx,
    defaultRowHeightPx: Math.max(MIN_ROW_HEIGHT_PX, Math.round(defaultRowHeight * 1.33)),
    hasHorizontalMerges,
    hasVerticalMerges,
    maxHorizontalMergeEndCol: hasHorizontalMerges
      ? Math.max(...mergedRegions.filter((range) => range.end.col > range.start.col).map((range) => range.end.col))
      : -1,
    maxVerticalMergeEndRow: hasVerticalMerges
      ? Math.max(...mergedRegions.filter((range) => range.end.row > range.start.row).map((range) => range.end.row))
      : -1,
    mergedRegions,
    maxContentCol,
    maxContentRow,
    minContentCol: Number.isFinite(minContentCol) ? minContentCol : -1,
    minContentRow: Number.isFinite(minContentRow) ? minContentRow : -1,
    hiddenCols: [],
    hiddenRows: [],
    pageSetup: printState.pageSetup,
    printOptions: printState.printOptions,
    pageMargins: printState.pageMargins,
    rowBreaks: printState.rowBreaks,
    colBreaks: printState.colBreaks,
    rowHeightOverridesPx,
    rowStyleIds,
    rightToLeft: sheetViewNode ? parseBooleanAttribute(sheetViewNode, "rightToLeft", false) : false,
    showGridLines: (sheetViewNode?.getAttribute("showGridLines") ?? "1") !== "0",
    sparklines,
    zoomScale
  };
}

// ── Workbook sheets ────────────────────────────────────────────────────────

export function parseWorkbookSheets(archive: ArchiveEntries) {
  const workbookXml = readArchiveText(archive, "xl/workbook.xml");
  if (!workbookXml) {
    return [];
  }

  const workbookDocument = parseXml(workbookXml);
  if (!workbookDocument) {
    return [];
  }

  const workbookRelationships = parseRelationships(archive, "xl/_rels/workbook.xml.rels", "xl/workbook.xml");
  const sheets: WorkbookSheetInfo[] = [];

  for (const sheetNode of getLocalElements(workbookDocument, "sheet")) {
    const relationshipId = getRelationshipId(sheetNode);
    if (!relationshipId) {
      continue;
    }

    const relationship = workbookRelationships.get(relationshipId);
    if (!relationship) {
      continue;
    }

    const isChartsheet = relationship.type.endsWith("/chartsheet")
      || relationship.target.startsWith("xl/chartsheets/");
    sheets.push({
      kind: isChartsheet ? "chartsheet" : "worksheet",
      name: sheetNode.getAttribute("name") ?? `Sheet ${sheets.length + 1}`,
      path: relationship.target
    });
  }

  return sheets;
}

function parseWorkbookTableCount(value: string | null, fallback: number): number {
  const parsed = Number.parseInt(value ?? "", 10);
  return Number.isFinite(parsed) && parsed >= 0 ? parsed : fallback;
}

function parseWorkbookTableFlag(value: string | null, fallback = false): boolean {
  if (value === null) return fallback;
  return value === "1" || value.toLowerCase() === "true";
}

function formatAutoFilterCellReference(cell: XlsxCellAddress) {
  let letters = "";
  let col = cell.col;
  do {
    letters = String.fromCharCode(65 + (col % 26)) + letters;
    col = Math.floor(col / 26) - 1;
  } while (col >= 0);
  return `${letters}${cell.row + 1}`;
}

function formatAutoFilterRangeReference(range: XlsxCellRange) {
  return `${formatAutoFilterCellReference(range.start)}:${formatAutoFilterCellReference(range.end)}`;
}

/**
 * Reads the `filterColumn` children of one `<autoFilter>` element.
 *
 * Value filters contribute their allowed values and the `blank` flag. Custom
 * filters keep their literal operands so the header menu can show the stored
 * criterion; the first version does not evaluate comparison operators.
 */
function parseAutoFilterColumns(node: Element): XlsxAutoFilterColumn[] {
  return getChildElements(node, "filterColumn").flatMap((columnNode, index) => {
    const rawColumnId = columnNode.getAttribute("colId");
    const parsedColumnId = rawColumnId === null ? index : Number.parseInt(rawColumnId, 10);
    const columnIndex = Number.isFinite(parsedColumnId) && parsedColumnId >= 0 ? parsedColumnId : index;
    const filtersNode = getChildElements(columnNode, "filters")[0];
    const customFiltersNode = getChildElements(columnNode, "customFilters")[0];
    const values: string[] = [];
    let includeBlank = false;
    if (filtersNode) {
      for (const filterNode of getChildElements(filtersNode, "filter")) {
        const value = filterNode.getAttribute("val");
        if (value !== null) {
          values.push(value);
        }
      }
      includeBlank = parseWorkbookTableFlag(filtersNode.getAttribute("blank"));
    }
    if (customFiltersNode) {
      for (const customFilter of getChildElements(customFiltersNode, "customFilter")) {
        const value = customFilter.getAttribute("val");
        if (value !== null) {
          values.push(value);
        }
      }
    }
    return [{
      columnIndex,
      includeBlank,
      showButton: parseWorkbookTableFlag(
        columnNode.getAttribute("showButton"),
        !parseWorkbookTableFlag(columnNode.getAttribute("hiddenButton"))
      ),
      values: [...new Set(values)]
    }];
  });
}

function parseAutoFilterDefinition(
  node: Element,
  fallbackRange: XlsxCellRange,
  options: {
    dataEndRow: number;
    headerRowCount: number;
    source: "table" | "worksheet";
    tableName?: string;
  }
): XlsxAutoFilterRange[] {
  const declaredRanges = parseSqrefRanges(node.getAttribute("ref"));
  const ranges = declaredRanges.length > 0 ? declaredRanges : [fallbackRange];
  const columns = parseAutoFilterColumns(node);
  return ranges.map((range, index) => ({
    columns: index === 0 ? columns : [],
    dataEndRow: Math.min(options.dataEndRow, range.end.row),
    end: range.end,
    headerRowCount: options.headerRowCount,
    reference: formatAutoFilterRangeReference(range),
    source: options.source,
    start: range.start,
    ...(options.tableName ? { tableName: options.tableName } : {})
  }));
}

function parseWorksheetAutoFilter(document: Document): XlsxAutoFilterRange[] {
  const nodes = getLocalElements(document, "autoFilter");
  return nodes.flatMap((node) => {
    const reference = node.getAttribute("ref") ?? "";
    const declaredRange = parseSqrefRanges(reference)[0] ?? null;
    if (!declaredRange) {
      return [];
    }
    return parseAutoFilterDefinition(node, declaredRange, {
      dataEndRow: declaredRange.end.row,
      headerRowCount: 1,
      source: "worksheet"
    });
  });
}

/**
 * Appends each table's `<autoFilter>` to the ranges a sheet already declares.
 *
 * A worksheet and its table can describe the same filter range; the table
 * definition wins because it carries the table name the sort and header menu
 * need.
 */
export function composeAutoFilterRanges(
  worksheetRanges: readonly XlsxAutoFilterRange[] | null | undefined,
  tables: readonly { autoFilter?: XlsxAutoFilterRange; name?: string }[] | null | undefined
): XlsxAutoFilterRange[] {
  const composed: XlsxAutoFilterRange[] = [];
  const byReference = new Set<string>();
  for (const table of tables ?? []) {
    if (!table.autoFilter || byReference.has(table.autoFilter.reference)) {
      continue;
    }
    byReference.add(table.autoFilter.reference);
    composed.push({
      ...table.autoFilter,
      source: "table",
      ...(table.name ?? table.autoFilter.tableName ? { tableName: table.name ?? table.autoFilter.tableName } : {})
    });
  }
  for (const range of worksheetRanges ?? []) {
    if (byReference.has(range.reference)) {
      continue;
    }
    byReference.add(range.reference);
    composed.push(range);
  }
  return composed;
}

export function parseWorksheetTableMetadata(
  archive: ArchiveEntries,
  sheetPath: string
): WorkbookTableMetadata[] {
  const sheetXml = readArchiveText(archive, sheetPath);
  const sheetDocument = sheetXml ? parseXml(sheetXml) : null;
  if (!sheetDocument) return [];

  const relationships = parseRelationships(
    archive,
    relsPathForDocument(sheetPath),
    sheetPath
  );
  const tables: WorkbookTableMetadata[] = [];
  for (const tablePart of getLocalElements(sheetDocument, "tablePart")) {
    const relationshipId = getRelationshipId(tablePart);
    const relationship = relationshipId ? relationships.get(relationshipId) : undefined;
    const tableXml = relationship ? readArchiveText(archive, relationship.target) : null;
    const tableDocument = tableXml ? parseXml(tableXml) : null;
    const tableNode = tableDocument
      ? getLocalElements(tableDocument, "table")[0]
      : undefined;
    if (!tableNode) continue;

    const reference = tableNode.getAttribute("ref") ?? "";
    const range = parseA1RangeReference(reference);
    if (!range) continue;
    const columns = getLocalElements(tableNode, "tableColumn").map(
      (column, columnIndex) => ({
        id: parseWorkbookTableCount(column.getAttribute("id"), columnIndex + 1),
        index: columnIndex,
        name: column.getAttribute("name") ?? `Column ${columnIndex + 1}`,
      })
    );
    const styleNode = getLocalElements(tableNode, "tableStyleInfo")[0];
    const name = tableNode.getAttribute("name") ?? `Table${tables.length + 1}`;
    const headerRowCount = parseWorkbookTableCount(
      tableNode.getAttribute("headerRowCount"),
      1
    );
    const totalsRowCount = parseWorkbookTableCount(
      tableNode.getAttribute("totalsRowCount"),
      0
    );
    const totalsRowShown = parseWorkbookTableFlag(
      tableNode.getAttribute("totalsRowShown")
    );
    const autoFilterNode = getChildElements(tableNode, "autoFilter")[0];
    const autoFilter = autoFilterNode
      ? parseAutoFilterDefinition(autoFilterNode, range, {
          dataEndRow: range.end.row - (totalsRowShown ? Math.max(totalsRowCount, 1) : 0),
          headerRowCount,
          source: "table",
          tableName: name
        })[0]
      : undefined;
    tables.push({
      autoFilter,
      columns,
      displayName: tableNode.getAttribute("displayName") ?? name,
      end: range.end,
      headerRowCount,
      headerRowCellStyle: tableNode.getAttribute("headerRowCellStyle") ?? undefined,
      name,
      reference,
      start: range.start,
      styleInfo: styleNode
        ? {
            name: styleNode.getAttribute("name") ?? undefined,
            showColumnStripes: parseWorkbookTableFlag(styleNode.getAttribute("showColumnStripes")),
            showFirstColumn: parseWorkbookTableFlag(styleNode.getAttribute("showFirstColumn")),
            showLastColumn: parseWorkbookTableFlag(styleNode.getAttribute("showLastColumn")),
            showRowStripes: parseWorkbookTableFlag(styleNode.getAttribute("showRowStripes")),
          }
        : undefined,
      totalsRowCount,
      totalsRowShown,
    });
  }
  return tables;
}

export function normalizeWorkbookTableMetadata(
  metadata: readonly WorkbookTableMetadata[]
): XlsxTable[] {
  return metadata.flatMap((table, index) => {
    const reference = table.reference ?? "";
    const range = table.start && table.end
      ? { start: table.start, end: table.end }
      : parseA1RangeReference(reference);
    if (!range) return [];
    const columnCount = Math.max(1, range.end.col - range.start.col + 1);
    return [{
      autoFilter: table.autoFilter,
      columns: table.columns?.length
        ? table.columns
        : Array.from({ length: columnCount }, (_, columnIndex) => ({
            id: columnIndex + 1,
            index: columnIndex,
            name: `Column ${columnIndex + 1}`,
          })),
      displayName: table.displayName ?? table.name ?? `Table ${index + 1}`,
      end: range.end,
      headerRowCount: table.headerRowCount ?? 1,
      headerRowCellStyle: table.headerRowCellStyle,
      name: table.name ?? `Table${index + 1}`,
      reference,
      start: range.start,
      styleInfo: table.styleInfo,
      totalsRowCount: table.totalsRowCount ?? 0,
      totalsRowShown: table.totalsRowShown ?? false,
    }];
  });
}

// ── Workbook structure assets ──────────────────────────────────────────────

export function parseWorkbookStructureAssetsFromArchive(
  archive: ArchiveEntries,
  options?: ParseWorkbookStructureOptions
): WorkbookStructureAssets & {
  contentTypes: ContentTypesState;
  theme: ThemeState;
  workbookSheets: WorkbookSheetInfo[];
  /** Workbook slots restricted to worksheets, in worksheet-index order. */
  worksheetSheets: WorkbookSheetInfo[];
  /** Workbook slots restricted to chartsheets, in chartsheet-index order. */
  chartsheetSheets: WorkbookSheetInfo[];
} {
  const contentTypes = parseContentTypes(archive);
  const workbookSheets = parseWorkbookSheets(archive);
  // Chartsheets occupy workbook.xml slots but the engine, `XlsxSheetData` and
  // every `workbookSheetIndex`-keyed asset array count worksheets only. Keep
  // the tab-slot list for `localSheetId` metadata and index the per-worksheet
  // state by worksheet order instead.
  const worksheetTabIndexes = workbookSheets.flatMap((sheet, tabIndex) =>
    sheet.kind === "worksheet" ? [tabIndex] : []
  );
  const worksheetSheets = worksheetTabIndexes.map((tabIndex) => workbookSheets[tabIndex]);
  const chartsheetSheets = workbookSheets.filter((sheet) => sheet.kind === "chartsheet");
  const theme = parseWorkbookTheme(archive);
  const { defaultFont, indexedColors, namedCellStyleByName, styleById, tableStyleByName } = parseWorkbookStyles(archive);
  const themePalette = buildThemePalette(theme, indexedColors);
  const printMetadata = parseWorkbookPrintMetadata(archive, workbookSheets);
  const sharedStringRuns = parseSharedStringRichText(archive);
  const sheetStates = worksheetSheets.map((sheet) => parseSheetState(archive, sheet.path, {
    ...options,
    defaultFont,
    styleById,
    themePalette,
    sharedStringRuns
  }));
  const tableMetadataByWorkbookSheetIndex = worksheetSheets.map((sheet) =>
    parseWorksheetTableMetadata(archive, sheet.path)
  );
  const definedNameMetadata = parseWorkbookDefinedNames(archive, workbookSheets);
  const pivotTablesByWorkbookSheetIndex = worksheetSheets.map((sheet) =>
    parseWorksheetPivotTables(archive, sheet.path)
  );
  const slicersByWorkbookSheetIndex = worksheetSheets.map((sheet, worksheetIndex) =>
    parseWorksheetSlicers(archive, sheet.path, worksheetIndex)
  );
  return {
    contentTypes,
    namedCellStyleByName,
    sheetStatesByWorkbookSheetIndex: sheetStates.map((state, worksheetIndex) => {
      if (!state) {
        return state;
      }
      const workbookTabIndex = worksheetTabIndexes[worksheetIndex] ?? worksheetIndex;
      const definedNames = definedNamesForWorksheet(definedNameMetadata, workbookTabIndex);
      const pivotTables = pivotTablesByWorkbookSheetIndex[worksheetIndex] ?? [];
      return {
        ...state,
        ...printMetadata[workbookTabIndex],
        autoFilterRanges: composeAutoFilterRanges(
          state.autoFilterRanges,
          tableMetadataByWorkbookSheetIndex[worksheetIndex]
        ),
        definedNames,
        pivotTables,
        slicers: slicersByWorkbookSheetIndex[worksheetIndex] ?? []
      };
    }),
    styleById,
    tableMetadataByWorkbookSheetIndex,
    tableStyleByName,
    theme,
    themePalette,
    workbookSheets,
    worksheetSheets,
    chartsheetSheets
  };
}

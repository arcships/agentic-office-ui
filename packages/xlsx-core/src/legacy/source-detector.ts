import { isCfbBytes, openCfb } from "@arcships/office-runtime/cfb";
import { validateAndDetectSourceFormat } from "@arcships/office-runtime/source-format";

export interface DetectedSpreadsheetFormat {
  readonly family: "xlsx" | "docx" | "pptx" | "pdf" | "ofd";
  readonly format: string;
  readonly confidence: "high" | "medium" | "low";
  readonly evidence: readonly string[];
}

export type LegacySpreadsheetFormat =
  | "et"
  | "ett"
  | "xls"
  | "xlt"
  | "html-xls"
  | "excel-xml-2003"
  | "ods"
  | "ots"
  | "tsv"
  | "tab"
  | "csv";

const LEGACY_FORMATS = new Set<string>([
  "et",
  "ett",
  "xls",
  "xlt",
  "html-xls",
  "excel-xml-2003",
  "ods",
  "ots",
  "tsv",
  "tab",
  "csv",
]);

const OLE2_BIFF8_FORMATS = new Set<string>(["et", "ett", "xls", "xlt"]);

export interface SpreadsheetSourceInspection {
  detection: DetectedSpreadsheetFormat | undefined;
  sourceFormat: string | undefined;
  defaultExportFormat: "xlsx";
  isConvertedFromLegacy: boolean;
  isOle2Biff8: boolean;
  biffStreamName?: "Workbook" | "Book";
}

/**
 * Inspects raw spreadsheet bytes with 5-level magic-first sniffing and strict
 * negative-file rejection (`WPS_CLOUD_POINTER`, `PASSWORD_REQUIRED`,
 * `UNSUPPORTED_DRM`, `CORRUPT_CFB`). Distinguishes true OLE2 BIFF8 files
 * (`.et`/`.ett`/`.xls`/`.xlt`) from disguised OOXML ZIP containers.
 */
export function inspectSpreadsheetSource(
  bytes: Uint8Array,
  fileName?: string,
  contentType?: string,
): SpreadsheetSourceInspection {
  const detection = validateAndDetectSourceFormat({
    bytes,
    fileName,
    contentType,
  });
  const sourceFormat = detection?.format;
  const isOle2 = Boolean(
    sourceFormat
    && OLE2_BIFF8_FORMATS.has(sourceFormat)
    && isCfbBytes(bytes),
  );
  let biffStreamName: "Workbook" | "Book" | undefined;
  if (isOle2) {
    const cfb = openCfb(bytes);
    if (cfb.hasStream("Workbook")) biffStreamName = "Workbook";
    else if (cfb.hasStream("Book")) biffStreamName = "Book";
  }

  return {
    detection,
    sourceFormat,
    defaultExportFormat: "xlsx",
    isConvertedFromLegacy: Boolean(sourceFormat && LEGACY_FORMATS.has(sourceFormat)),
    isOle2Biff8: isOle2,
    ...(biffStreamName ? { biffStreamName } : {}),
  };
}

/**
 * Normalizes an OLE2 BIFF8 workbook buffer for `Workbook.fromBytes()`.
 * Validates the MS-CFB container structure (rejecting cyclic FAT chains and
 * encrypted/DRM packages) before returning a safe copy.
 */
export function validateAndPrepareOle2Biff8(bytes: Uint8Array): {
  bytes: Uint8Array;
  streamName: "Workbook" | "Book";
} {
  const cfb = openCfb(bytes);
  const streamName = cfb.hasStream("Workbook")
    ? "Workbook"
    : cfb.hasStream("Book")
      ? "Book"
      : null;
  if (!streamName) {
    throw new Error("OLE2 compound file does not contain a Workbook or Book stream.");
  }
  const copy = new Uint8Array(bytes.byteLength);
  copy.set(bytes);
  return { bytes: copy, streamName };
}

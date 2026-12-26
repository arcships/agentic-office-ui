import type { XlsxCellNumberFormatInput } from "@arcships/xlsx-core";

export type XlsxNumberFormatCategory =
  | "number"
  | "currency"
  | "percent"
  | "date"
  | "text"
  | "custom";

export type XlsxNumberFormatOptions = {
  category: XlsxNumberFormatCategory;
  /** Decimal places for numeric/currency/percent formats; clamped to 0–10. */
  decimals?: number;
  /** Custom Excel format code, used by the `custom` category. */
  customPattern?: string;
  /** Thousands separator for numeric/currency formats. */
  thousands?: boolean;
};

const MAX_DECIMALS = 10;

export function clampNumberFormatDecimals(value: unknown) {
  const parsed = Math.floor(Number(value));
  if (!Number.isFinite(parsed)) {
    return 2;
  }
  return Math.max(0, Math.min(MAX_DECIMALS, parsed));
}

/**
 * Builds the Excel format code for the Format Cells dialog.
 *
 * The number/currency categories always spell the decimal places out, so the
 * exported XLSX shows exactly the precision the user picked instead of Excel's
 * "General" fallback.
 */
const GENERAL_FORMAT_CODE = "General";
const TEXT_FORMAT_CODE = "Text";

export function buildNumberFormatPattern(options: XlsxNumberFormatOptions) {
  const decimals = clampNumberFormatDecimals(options.decimals);
  const digits = decimals > 0 ? `0.${"0".repeat(decimals)}` : "0";
  const grouped = options.thousands === false ? digits : digits.replace(/^0/, "#,##0");
  switch (options.category) {
    case "currency":
      return `$${grouped}`;
    case "percent":
      return `0${decimals > 0 ? `.${"0".repeat(decimals)}` : ""}%`;
    case "date":
      return "m/d/yyyy";
    case "text":
      return "@";
    case "custom": {
      const pattern = options.customPattern?.trim() ?? "";
      return pattern || GENERAL_FORMAT_CODE;
    }
    case "number":
    default:
      return grouped;
  }
}

/** Maps the dialog's choices onto the controller's number-format input. */
export function resolveNumberFormatInput(
  options: XlsxNumberFormatOptions
): XlsxCellNumberFormatInput {
  if (options.category === "custom" && !options.customPattern?.trim()) {
    return { formatType: "general" };
  }
  return { formatString: buildNumberFormatPattern(options), formatType: "custom" };
}

function formatCustomPreview(pattern: string): string {
  const trimmed = pattern.trim();
  if (!trimmed) return GENERAL_FORMAT_CODE;
  if (/^general$/i.test(trimmed)) return "1234.5";
  if (trimmed === "@") return TEXT_FORMAT_CODE;
  const primarySection = trimmed.split(";")[0] ?? trimmed;
  // Strip bracketed locale/color tokens like `[$-407]` or `[Red]`.
  const cleaned = primarySection.replace(/\[[^\]]*\]/g, "");
  // Extract literal quoted chunks as placeholders so numeric token matching
  // does not get confused by characters inside quotes (e.g. `" USD"`).
  const literals: string[] = [];
  const tokenized = cleaned.replace(/"([^"]*)"/g, (_match, text: string) => {
    const idx = literals.length;
    literals.push(text);
    return `\u0000${idx}\u0000`;
  });
  const numberMatch = /([#,0]+(?:\.[0#]+)?)(%)?/.exec(tokenized);
  if (!numberMatch) {
    return trimmed;
  }
  const [fullToken, numericMask, percentSign] = numberMatch;
  const isPercent = Boolean(percentSign);
  const useGrouping = numericMask.includes(",");
  const decimalPart = numericMask.split(".")[1] ?? "";
  const minDecimals = (decimalPart.match(/0/g) ?? []).length;
  const maxDecimals = decimalPart.length;
  const sample = isPercent ? 0.12345 : 1234.5;
  const formattedNumber = new Intl.NumberFormat("en-US", {
    maximumFractionDigits: maxDecimals,
    minimumFractionDigits: minDecimals,
    style: isPercent ? "percent" : "decimal",
    useGrouping,
  }).format(sample);
  return tokenized
    .replace(fullToken, formattedNumber)
    .replace(/\u0000(\d+)\u0000/g, (_match, idx: string) => literals[Number(idx)] ?? "")
    .replace(/\\(.)/g, "$1")
    .trim();
}

/**
 * Renders a representative value with the chosen format, for the dialog's
 * preview line. Custom numeric patterns format a representative sample value
 * (e.g. `#,##0.00" USD"` -> `1,234.50 USD`) instead of repeating the raw code.
 */
export function buildNumberFormatPreview(options: XlsxNumberFormatOptions) {
  const decimals = clampNumberFormatDecimals(options.decimals);
  const useGrouping = options.thousands !== false;
  switch (options.category) {
    case "currency":
      return new Intl.NumberFormat("en-US", {
        currency: "USD",
        maximumFractionDigits: decimals,
        minimumFractionDigits: decimals,
        style: "currency",
        useGrouping
      }).format(1234.567);
    case "percent":
      return new Intl.NumberFormat("en-US", {
        maximumFractionDigits: decimals,
        minimumFractionDigits: decimals,
        style: "percent"
      }).format(0.12345);
    case "date":
      return "3/14/2026";
    case "text":
      return TEXT_FORMAT_CODE;
    case "custom":
      return formatCustomPreview(options.customPattern ?? "");
    case "number":
    default:
      return new Intl.NumberFormat("en-US", {
        maximumFractionDigits: decimals,
        minimumFractionDigits: decimals,
        useGrouping
      }).format(1234.567);
  }
}

/** A1 range reference for the current selection, e.g. `Sheet1!$A$1:$C$3`. */
export function formatDefinedNameRange(sheetName: string, address: string | null | undefined) {
  const range = (address ?? "").trim();
  if (!range) {
    return "";
  }
  const escapedSheet = sheetName.replace(/'/g, "''");
  const [start, end] = range.split(":");
  const absolute = (part: string) => {
    const match = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec((part ?? "").trim());
    return match ? `$${match[2].toUpperCase()}$${match[4]}` : (part ?? "").trim();
  };
  const absoluteRange = end ? `${absolute(start)}:${absolute(end)}` : absolute(start);
  return `'${escapedSheet}'!${absoluteRange}`;
}

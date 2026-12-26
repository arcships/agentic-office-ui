import { buildXlsxBytesFromModel, type LegacyCellModel, type LegacyWorkbookModel } from "./ooxml-builder";

const utf8Decoder = new TextDecoder("utf-8", { fatal: false });
const utf16LeDecoder = new TextDecoder("utf-16le", { fatal: false });
const utf16BeDecoder = new TextDecoder("utf-16be", { fatal: false });

function decodeText(input: Uint8Array | string): string {
  if (typeof input === "string") return input.startsWith("\ufeff") ? input.slice(1) : input;
  let text: string;
  if (input.byteLength >= 2 && input[0] === 0xff && input[1] === 0xfe) {
    text = utf16LeDecoder.decode(input.subarray(2));
  } else if (input.byteLength >= 2 && input[0] === 0xfe && input[1] === 0xff) {
    text = utf16BeDecoder.decode(input.subarray(2));
  } else {
    text = utf8Decoder.decode(input);
  }
  return text.startsWith("\ufeff") ? text.slice(1) : text;
}

/**
 * RFC 4180 delimited text parser supporting quoted fields containing embedded
 * delimiters (e.g. tabs inside quoted TSV fields), escaped double quotes (`""`),
 * and CRLF/LF/CR newlines.
 */
export function parseDelimitedRows(text: string, delimiter = "\t"): string[][] {
  const rows: string[][] = [];
  let row: string[] = [];
  let field = "";
  let inQuotes = false;

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i]!;
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          inQuotes = false;
        }
      } else {
        field += ch;
      }
      continue;
    }

    if (ch === '"' && field.length === 0) {
      inQuotes = true;
      continue;
    }
    if (ch === delimiter) {
      row.push(field);
      field = "";
      continue;
    }
    if (ch === "\r" || ch === "\n") {
      if (ch === "\r" && text[i + 1] === "\n") i += 1;
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
      continue;
    }
    field += ch;
  }

  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }

  // Drop trailing completely empty line from final newline.
  while (rows.length > 0 && rows[rows.length - 1]!.length === 1 && rows[rows.length - 1]![0] === "") {
    rows.pop();
  }

  return rows;
}

function coerceDelimitedValue(raw: string): string | number | boolean {
  const trimmed = raw.trim();
  if (trimmed === "") return "";
  if (/^-?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?$/.test(trimmed)) {
    const num = Number(trimmed);
    if (Number.isFinite(num)) return num;
  }
  if (/^true$/i.test(trimmed)) return true;
  if (/^false$/i.test(trimmed)) return false;
  return raw;
}

/**
 * Parses `.tsv` / `.tab` bytes (or text) into a normalized workbook model.
 */
export function parseTsvToWorkbookModel(
  input: Uint8Array | string,
  options?: { sheetName?: string; delimiter?: string },
): LegacyWorkbookModel {
  const delimiter = options?.delimiter ?? "\t";
  const text = decodeText(input);
  const rows = parseDelimitedRows(text, delimiter);
  const cells: LegacyCellModel[] = [];

  for (let r = 0; r < rows.length; r += 1) {
    const cols = rows[r]!;
    for (let c = 0; c < cols.length; c += 1) {
      const val = cols[c]!;
      cells.push({
        row: r,
        col: c,
        value: coerceDelimitedValue(val),
        ...(r === 0 ? { styleIndex: 1 } : {}),
      });
    }
  }

  return {
    sourceFormat: delimiter === "\t" ? "tsv" : "csv",
    sheets: [
      {
        name: options?.sheetName || "Sheet1",
        cells,
      },
    ],
  };
}

/** Converts `.tsv` / `.tab` bytes into standard OOXML `.xlsx` bytes. */
export function convertTsvToXlsxBytes(
  input: Uint8Array | string,
  options?: { sheetName?: string; delimiter?: string },
): Uint8Array {
  return buildXlsxBytesFromModel(parseTsvToWorkbookModel(input, options));
}

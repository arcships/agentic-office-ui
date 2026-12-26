/// <reference path="./papaparse.d.ts" />
// Upstream-compatible CSV parsing for the viewer (#298).
//
// The reference block parses with papaparse (`header: true`,
// `skipEmptyLines: "greedy"`), keeps `__parsed_extra` as `Extra N` columns and
// only surfaces an error when the parse produced no rows. The public
// `parseCsvText()` helper keeps its richer diagnostics; the viewer uses this
// path so the default grid matches the pinned reference row-for-row.

import Papa from "papaparse"
import type { CsvParseResult } from "./csv"

function toDisplayString(value: unknown): string {
  return value === null || value === undefined ? "" : String(value)
}

function normalizeHeaderTitle(header: string, index: number): string {
  const trimmed = header.trim()
  return trimmed.length > 0 ? trimmed : `Column ${index + 1}`
}

export function parseCsvTextUpstream(
  text: string,
  options: { delimiter?: string } = {},
): CsvParseResult {
  if (text.trim().length === 0) {
    return {
      headers: [],
      rows: [],
      delimiter: options.delimiter || ",",
      sourceHeaderCount: 0,
      columnCount: 0,
      error: null,
    }
  }
  const results = Papa.parse<Record<string, unknown>>(text, {
    header: true,
    skipEmptyLines: "greedy",
    ...(options.delimiter ? { delimiter: options.delimiter } : {}),
  })
  const objectRows = Array.isArray(results.data)
    ? results.data.filter(
        (row): row is Record<string, unknown> =>
          !!row && typeof row === "object" && !Array.isArray(row),
      )
    : []
  const metaFields = Array.isArray(results.meta.fields)
    ? results.meta.fields.map((field) => String(field))
    : []
  const fieldKeys =
    metaFields.length > 0
      ? metaFields
      : Object.keys(objectRows[0] ?? {}).filter(
          (key) => key !== "__parsed_extra",
        )
  const extraColumnCount = objectRows.reduce((maxCount, row) => {
    const extras = row.__parsed_extra
    return Array.isArray(extras) ? Math.max(maxCount, extras.length) : maxCount
  }, 0)
  const headers = [
    ...fieldKeys.map((field: string, index: number) => normalizeHeaderTitle(field, index)),
    ...Array.from(
      { length: extraColumnCount },
      (_value: unknown, index: number) => `Extra ${index + 1}`,
    ),
  ]
  const rows = objectRows.map((row: Record<string, unknown>) => {
    const baseValues = fieldKeys.map((fieldKey: string) => toDisplayString(row[fieldKey]))
    const extras = Array.isArray(row.__parsed_extra)
      ? row.__parsed_extra.map(toDisplayString)
      : []
    const paddedExtras =
      extras.length >= extraColumnCount
        ? extras.slice(0, extraColumnCount)
        : [
            ...extras,
            ...Array.from({ length: extraColumnCount - extras.length }, () => ""),
          ]
    return [...baseValues, ...paddedExtras]
  })
  const errors = Array.isArray(results.errors) ? results.errors : []
  const quoteError =
    errors.find(
      (entry) =>
        entry &&
        (entry.type === "Quotes" ||
          entry.code === "MissingQuotes" ||
          entry.code === "InvalidQuotes"),
    ) ?? null
  const firstError = errors.length > 0 ? errors[0] : null
  const fatalError = quoteError ?? (rows.length === 0 ? firstError : null)
  const delimiter = results.meta.delimiter || ","

  if (fatalError) {
    return {
      headers: [],
      rows: [],
      delimiter,
      sourceHeaderCount: 0,
      columnCount: 0,
      error: {
        code: "PARSE_ERROR",
        detail: fatalError.message ? String(fatalError.message) : "",
      },
    }
  }

  return {
    headers,
    rows,
    delimiter,
    sourceHeaderCount: fieldKeys.length,
    columnCount: headers.length,
    error: null,
  }
}

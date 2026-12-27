export type CanonicalHandleFormat = "docx" | "xlsx" | "xlsm" | "pptx" | "ofd" | "pdf"

export interface CanonicalHandle {
  format: CanonicalHandleFormat
  raw: string
  // DOCX
  nodeIndex?: number // docx:n3 -> 3
  tableIndex?: number // docx:t0:r1:c2:p0 -> 0
  rowIndex?: number
  colIndex?: number
  paragraphIndex?: number
  // XLSX / XLSM
  sheet?: string // xlsx:Summary!B2:B5 (unescaped sheet name)
  range?: string // B2:B5 or B2
  // PPTX
  slideIndex?: number // pptx:s0:el3 / pptx:s0:media:m1
  elementId?: string
  mediaId?: string
  // OFD / PDF
  pageIndex?: number // ofd:p0:obj3 / pdf:p0:annot2
  objectId?: string
  annotIndex?: number
}

const XLSX_MAX_COL = 16_384 // XFD
const XLSX_MAX_ROW = 1_048_576

function isNonNegativeIntToken(token: string): boolean {
  return /^(?:0|[1-9]\d*)$/u.test(token)
}

function parseNonNegativeInt(token: string): number | null {
  if (!isNonNegativeIntToken(token)) return null
  const value = Number(token)
  if (!Number.isSafeInteger(value) || value < 0) return null
  return value
}

function colLettersToZeroBasedIndex(letters: string): number {
  let idx = 0
  const upper = letters.toUpperCase()
  for (let i = 0; i < upper.length; i += 1) {
    const code = upper.charCodeAt(i)
    if (code < 65 || code > 90) return -1
    idx = idx * 26 + (code - 64)
  }
  return idx - 1
}

function isValidA1CellToken(cell: string): boolean {
  const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/u.exec(cell)
  if (!m) return false
  const col = colLettersToZeroBasedIndex(m[1]!)
  const row = Number(m[2])
  if (col < 0 || col >= XLSX_MAX_COL) return false
  if (!Number.isInteger(row) || row < 1 || row > XLSX_MAX_ROW) return false
  return true
}

function isValidA1RangeToken(range: string): boolean {
  const halves = range.split(":")
  if (halves.length === 1) return isValidA1CellToken(halves[0]!)
  if (halves.length === 2) return isValidA1CellToken(halves[0]!) && isValidA1CellToken(halves[1]!)
  return false
}

/**
 * Formats an Excel sheet name for use in `xlsx:<sheet>!<range>` / `xlsm:<sheet>!<range>`.
 * Quotes with single quotes and doubles embedded single quotes when needed.
 */
export function formatSheetTokenForHandle(sheet: string): string {
  if (/^[A-Za-z0-9_.\u0080-\uffff]+$/u.test(sheet) && !/^\d+$/u.test(sheet)) {
    return sheet
  }
  return `'${sheet.replace(/'/gu, "''")}'`
}

/**
 * Parses a v2 `CanonicalHandle` string into its structured representation.
 * Returns `null` if `raw` does not conform to any canonical handle grammar.
 *
 * Supported grammars (all indices 0-based):
 * - `docx:n3`
 * - `docx:t0:r1:c2:p0`
 * - `xlsx:Model!B2:B5` / `xlsx:Model!B2` / `xlsx:'My Sheet'!A1:C3` (and `xlsm:` alias)
 * - `pptx:s0:el5`
 * - `pptx:s0:media:m1`
 * - `ofd:p0:obj3`
 * - `pdf:p0:annot2`
 */
export function parseCanonicalHandle(raw: string): CanonicalHandle | null {
  if (typeof raw !== "string") return null
  const trimmed = raw.trim()
  if (!trimmed) return null

  // DOCX top-level body node: docx:n{nodeIndex}
  const docxNodeMatch = /^docx:n(\d+)$/u.exec(trimmed)
  if (docxNodeMatch) {
    const nodeIndex = parseNonNegativeInt(docxNodeMatch[1]!)
    if (nodeIndex === null) return null
    return {
      format: "docx",
      raw: trimmed,
      nodeIndex,
    }
  }

  // DOCX table cell paragraph: docx:t{t}:r{r}:c{c}:p{p}
  const docxCellMatch = /^docx:t(\d+):r(\d+):c(\d+):p(\d+)$/u.exec(trimmed)
  if (docxCellMatch) {
    const tableIndex = parseNonNegativeInt(docxCellMatch[1]!)
    const rowIndex = parseNonNegativeInt(docxCellMatch[2]!)
    const colIndex = parseNonNegativeInt(docxCellMatch[3]!)
    const paragraphIndex = parseNonNegativeInt(docxCellMatch[4]!)
    if (tableIndex === null || rowIndex === null || colIndex === null || paragraphIndex === null) {
      return null
    }
    return {
      format: "docx",
      raw: trimmed,
      tableIndex,
      rowIndex,
      colIndex,
      paragraphIndex,
    }
  }

  // XLSX / XLSM cell or range: xlsx:Sheet!B2:B5 or xlsx:'My Sheet'!A1
  const xlsxMatch = /^(xlsx|xlsm):(?:'((?:[^']|'')+)'|([^'!]+))!([A-Za-z0-9:$]+)$/u.exec(trimmed)
  if (xlsxMatch) {
    const format = xlsxMatch[1] as "xlsx" | "xlsm"
    const quotedSheet = xlsxMatch[2]
    const unquotedSheet = xlsxMatch[3]
    const sheet = quotedSheet !== undefined ? quotedSheet.replace(/''/gu, "'") : unquotedSheet!
    const range = xlsxMatch[4]!
    if (!sheet || !isValidA1RangeToken(range)) return null
    return {
      format,
      raw: trimmed,
      sheet,
      range,
    }
  }

  // PPTX slide media: pptx:s{slideIndex}:media:{mediaId}
  const pptxMediaMatch = /^pptx:s(\d+):media:([A-Za-z0-9_.-]+)$/u.exec(trimmed)
  if (pptxMediaMatch) {
    const slideIndex = parseNonNegativeInt(pptxMediaMatch[1]!)
    const mediaId = pptxMediaMatch[2]!
    if (slideIndex === null || !mediaId) return null
    return {
      format: "pptx",
      raw: trimmed,
      slideIndex,
      mediaId,
    }
  }

  // PPTX slide element: pptx:s{slideIndex}:el{elementId}
  const pptxElMatch = /^pptx:s(\d+):el([A-Za-z0-9_-]+)$/u.exec(trimmed)
  if (pptxElMatch) {
    const slideIndex = parseNonNegativeInt(pptxElMatch[1]!)
    const elementId = pptxElMatch[2]!
    if (slideIndex === null || !elementId) return null
    return {
      format: "pptx",
      raw: trimmed,
      slideIndex,
      elementId,
    }
  }

  // OFD page object: ofd:p{pageIndex}:obj{objectId}
  const ofdObjMatch = /^ofd:p(\d+):obj([A-Za-z0-9_-]+)$/u.exec(trimmed)
  if (ofdObjMatch) {
    const pageIndex = parseNonNegativeInt(ofdObjMatch[1]!)
    const objectId = ofdObjMatch[2]!
    if (pageIndex === null || !objectId) return null
    return {
      format: "ofd",
      raw: trimmed,
      pageIndex,
      objectId,
    }
  }

  // PDF page annotation: pdf:p{pageIndex}:annot{annotIndex}
  const pdfAnnotMatch = /^pdf:p(\d+):annot(\d+)$/u.exec(trimmed)
  if (pdfAnnotMatch) {
    const pageIndex = parseNonNegativeInt(pdfAnnotMatch[1]!)
    const annotIndex = parseNonNegativeInt(pdfAnnotMatch[2]!)
    if (pageIndex === null || annotIndex === null) return null
    return {
      format: "pdf",
      raw: trimmed,
      pageIndex,
      annotIndex,
    }
  }

  return null
}

function assertNonNegativeInt(value: unknown, field: string): number {
  if (typeof value !== "number" || !Number.isSafeInteger(value) || value < 0) {
    throw new RangeError(`CanonicalHandle field "${field}" must be a non-negative integer.`)
  }
  return value
}

/**
 * Formats a structured `CanonicalHandle` back into its canonical string form.
 * Forms a lossless bijection with `parseCanonicalHandle`.
 */
export function formatCanonicalHandle(handle: Omit<CanonicalHandle, "raw"> | CanonicalHandle): string {
  if (!handle || typeof handle !== "object") {
    throw new TypeError("CanonicalHandle must be an object.")
  }

  switch (handle.format) {
    case "docx": {
      if (handle.nodeIndex !== undefined) {
        return `docx:n${assertNonNegativeInt(handle.nodeIndex, "nodeIndex")}`
      }
      if (
        handle.tableIndex !== undefined &&
        handle.rowIndex !== undefined &&
        handle.colIndex !== undefined &&
        handle.paragraphIndex !== undefined
      ) {
        const t = assertNonNegativeInt(handle.tableIndex, "tableIndex")
        const r = assertNonNegativeInt(handle.rowIndex, "rowIndex")
        const c = assertNonNegativeInt(handle.colIndex, "colIndex")
        const p = assertNonNegativeInt(handle.paragraphIndex, "paragraphIndex")
        return `docx:t${t}:r${r}:c${c}:p${p}`
      }
      throw new TypeError(
        "DOCX CanonicalHandle requires either nodeIndex or tableIndex+rowIndex+colIndex+paragraphIndex.",
      )
    }

    case "xlsx":
    case "xlsm": {
      if (typeof handle.sheet !== "string" || !handle.sheet) {
        throw new TypeError(`${handle.format.toUpperCase()} CanonicalHandle requires a non-empty "sheet".`)
      }
      if (typeof handle.range !== "string" || !isValidA1RangeToken(handle.range)) {
        throw new RangeError(`${handle.format.toUpperCase()} CanonicalHandle requires a valid A1 "range".`)
      }
      return `${handle.format}:${formatSheetTokenForHandle(handle.sheet)}!${handle.range}`
    }

    case "pptx": {
      const s = assertNonNegativeInt(handle.slideIndex, "slideIndex")
      if (handle.mediaId !== undefined) {
        if (typeof handle.mediaId !== "string" || !/^[A-Za-z0-9_.-]+$/u.test(handle.mediaId)) {
          throw new RangeError('PPTX CanonicalHandle "mediaId" contains invalid characters.')
        }
        return `pptx:s${s}:media:${handle.mediaId}`
      }
      if (handle.elementId !== undefined) {
        if (typeof handle.elementId !== "string" || !/^[A-Za-z0-9_-]+$/u.test(handle.elementId)) {
          throw new RangeError('PPTX CanonicalHandle "elementId" contains invalid characters.')
        }
        return `pptx:s${s}:el${handle.elementId}`
      }
      throw new TypeError('PPTX CanonicalHandle requires "elementId" or "mediaId".')
    }

    case "ofd": {
      const p = assertNonNegativeInt(handle.pageIndex, "pageIndex")
      if (typeof handle.objectId !== "string" || !/^[A-Za-z0-9_-]+$/u.test(handle.objectId)) {
        throw new RangeError('OFD CanonicalHandle "objectId" contains invalid characters.')
      }
      return `ofd:p${p}:obj${handle.objectId}`
    }

    case "pdf": {
      const p = assertNonNegativeInt(handle.pageIndex, "pageIndex")
      const a = assertNonNegativeInt(handle.annotIndex, "annotIndex")
      return `pdf:p${p}:annot${a}`
    }

    default:
      throw new RangeError(`Unsupported CanonicalHandle format: "${String((handle as { format?: unknown }).format)}".`)
  }
}

export function isCanonicalHandle(raw: string): boolean {
  return parseCanonicalHandle(raw) !== null
}

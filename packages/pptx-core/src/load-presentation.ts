/**
 * Unified dynamic presentation loader routing OOXML (`.pptx`/`.ppsx`/`.potx`/macro),
 * legacy OLE2 `[MS-PPT]` (`.dps`/`.dpt`/`.ppt`/`.pps`/`.pot`), and ODF (`.odp`/`.otp`)
 * using magic-first detection from `@arcships/office-runtime/source-format`.
 *
 * Legacy and ODF readers are loaded lazily via dynamic `import()` so the initial
 * bundle size does not grow for standard `.pptx` workflows.
 */

import { OfficeLoadError } from "@arcships/office-runtime/errors"
import { validateAndDetectSourceFormat } from "@arcships/office-runtime/source-format"
import type { EditablePptxDeck } from "./editor/model"
import { parseEditablePptxDeck } from "./editor/parser"
import type { LegacyPptSourceFormat } from "./legacy/ppt-reader"
import type { OdpSourceFormat } from "./odf/odp-reader"

export interface LoadPptxPresentationOptions {
  fileName?: string
  contentType?: string
  /** Optional title fallback for converted presentations. */
  title?: string
  /** Optional CFB uncompressed stream budget for legacy `.ppt`/`.dps`/`.dpt`. */
  maxUncompressedBytes?: number
}

export interface LoadedPptxPresentation {
  deck: EditablePptxDeck
  /** Starter ECMA-376 `.pptx` archive generated when converting legacy/ODF formats. */
  pptxBytes?: Uint8Array
  sourceFormat: string
  defaultExportFormat: "pptx"
  isConvertedFromLegacy: boolean
  warnings: string[]
}

const LEGACY_PPT_FORMATS = new Set<string>(["dps", "dpt", "ppt", "pps", "pot"])
const ODF_PPT_FORMATS = new Set<string>(["odp", "otp"])

function toUint8Array(input: ArrayBuffer | Uint8Array): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input)
}

function titleFromFileName(fileName: string | undefined): string | undefined {
  if (!fileName) return undefined
  const base = fileName.replace(/^.*[/\\]/u, "").replace(/\.[^.]+$/u, "").trim()
  return base || undefined
}

/**
 * Detect container format via magic bytes and load into an `EditablePptxDeck`.
 * Dynamically imports legacy `[MS-PPT]` and ODF `.odp`/`.otp` readers on demand.
 */
export async function loadPptxPresentation(
  input: ArrayBuffer | Uint8Array,
  options: LoadPptxPresentationOptions = {},
): Promise<LoadedPptxPresentation> {
  const bytes = toUint8Array(input)
  const detected = validateAndDetectSourceFormat({
    bytes,
    ...(options.fileName ? { fileName: options.fileName } : {}),
    ...(options.contentType ? { contentType: options.contentType } : {}),
  })

  if (!detected || detected.family !== "pptx") {
    throw new OfficeLoadError({
      code: "INVALID_SOURCE",
      format: "pptx",
      message: detected
        ? `Expected a presentation file (pptx/dps/dpt/ppt/odp/otp), got "${detected.format}" (${detected.family}).`
        : "Unrecognized presentation container format.",
      phase: "format-detect",
    })
  }

  const title = options.title ?? titleFromFileName(options.fileName)

  if (LEGACY_PPT_FORMATS.has(detected.format)) {
    const { parseLegacyPptToDeck } = await import("./legacy/ppt-reader")
    const result = parseLegacyPptToDeck(bytes, {
      sourceFormat: detected.format as LegacyPptSourceFormat,
      ...(title ? { title } : {}),
      ...(options.maxUncompressedBytes !== undefined ? { maxUncompressedBytes: options.maxUncompressedBytes } : {}),
    })
    return {
      deck: result.deck,
      pptxBytes: result.pptxBytes,
      sourceFormat: result.sourceFormat,
      defaultExportFormat: "pptx",
      isConvertedFromLegacy: true,
      warnings: result.warnings,
    }
  }

  if (ODF_PPT_FORMATS.has(detected.format)) {
    const { parseOdpToDeck } = await import("./odf/odp-reader")
    const result = parseOdpToDeck(bytes, {
      sourceFormat: detected.format as OdpSourceFormat,
      ...(title ? { title } : {}),
    })
    return {
      deck: result.deck,
      pptxBytes: result.pptxBytes,
      sourceFormat: result.sourceFormat,
      defaultExportFormat: "pptx",
      isConvertedFromLegacy: true,
      warnings: result.warnings,
    }
  }

  const deck = parseEditablePptxDeck(bytes)
  deck.sourceFormat = detected.format
  deck.defaultExportFormat = "pptx"
  deck.isConvertedFromLegacy = false
  return {
    deck,
    sourceFormat: detected.format,
    defaultExportFormat: "pptx",
    isConvertedFromLegacy: false,
    warnings: [],
  }
}

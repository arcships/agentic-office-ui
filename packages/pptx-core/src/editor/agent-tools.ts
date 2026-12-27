/**
 * Framework-neutral Agent Tool definitions and executor for `@arcships/pptx-core/editor`.
 *
 * Schemas are structurally compatible with `@arcships/office-interaction`'s
 * `OfficeAgentToolDefinition` / `OfficeAgentToolCall` / `OfficeAgentToolCallResult`
 * so hosts can wire PPTX editing directly into any `OfficeEditableSession<"pptx">`.
 */

import {
  cloneEditableValue,
  flattenSlideElements,
  getElementPlainText,
  paragraphsToText,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxElementStyle,
  type PptxTableCell,
  type PptxTextParagraph,
} from "./model"
import {
  createBlankPptxSlide,
  createChartElement,
  createImageElement,
  createShapeElement,
  createTableElement,
  createTextboxElement,
} from "./factory"
import {
  runPptxTransaction,
  type PptxOpLog,
  type PptxTransactionMode,
  type PptxTransactionOp,
} from "./journal"
import { auditPptxDeckLayout, auditPptxSlideLayout } from "./layout-audit"
import { runSafeLayoutScript } from "./script-sandbox"

export interface PptxAgentToolParameterSchema {
  type: "object"
  properties: Readonly<Record<string, Readonly<Record<string, unknown>>>>
  required?: readonly string[]
  additionalProperties?: boolean
}

export interface PptxAgentToolDefinition {
  name: string
  format: "pptx"
  description: string
  readOnly?: boolean
  parameters: PptxAgentToolParameterSchema
}

export interface PptxAgentToolCall {
  id?: string
  tool: string
  args: Readonly<Record<string, unknown>>
}

export interface PptxAgentToolCallResult {
  tool: string
  ok: boolean
  data?: unknown
  error?: string
  proposalId?: string
}

export interface ExecutePptxAgentToolOptions {
  opLog?: PptxOpLog
  mode?: PptxTransactionMode
  author?: string
}

const BOX_SCHEMA = {
  type: "object",
  properties: {
    x: { type: "number" },
    y: { type: "number" },
    width: { type: "number" },
    height: { type: "number" },
    rotation: { type: "number" },
  },
  required: ["x", "y", "width", "height"],
}

export const PPTX_AGENT_TOOLS: readonly PptxAgentToolDefinition[] = Object.freeze<PptxAgentToolDefinition[]>([
  {
    name: "read_deck_outline",
    format: "pptx",
    description: "Read a compact outline of all slides, dimensions, and element summaries.",
    readOnly: true,
    parameters: { type: "object", properties: {}, additionalProperties: false },
  },
  {
    name: "read_slide",
    format: "pptx",
    description: "Read full details of one slide by slideId or zero-based slideIndex.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "audit_layout",
    format: "pptx",
    description: "Run typography and geometry layout checks (overflow, overlap, out-of-bounds, tiny font, empty title) with suggested fix boxes.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "add_slide",
    format: "pptx",
    description: "Insert a new blank slide at the given index (or append to the end).",
    parameters: {
      type: "object",
      properties: {
        index: { type: "number" },
        backgroundColor: { type: "string" },
        speakerNotes: { type: "string" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "delete_slide",
    format: "pptx",
    description: "Delete a slide by slideId.",
    parameters: {
      type: "object",
      properties: { slideId: { type: "string" } },
      required: ["slideId"],
      additionalProperties: false,
    },
  },
  {
    name: "reorder_slides",
    format: "pptx",
    description: "Move a slide from fromIndex to toIndex.",
    parameters: {
      type: "object",
      properties: {
        fromIndex: { type: "number" },
        toIndex: { type: "number" },
      },
      required: ["fromIndex", "toIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "add_textbox",
    format: "pptx",
    description: "Add a textbox element to a slide (accepts slideId or slideIndex, and box or flat x/y/cx/cy/width/height).",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        text: { type: "string" },
        box: BOX_SCHEMA,
        x: { type: "number" },
        y: { type: "number" },
        cx: { type: "number" },
        cy: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        fontSize: { type: "number" },
        color: { type: "string" },
        bold: { type: "boolean" },
        align: { type: "string", enum: ["left", "center", "right", "justify"] },
        role: { type: "string" },
      },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "add_shape",
    format: "pptx",
    description: "Add a geometric shape or connector to a slide (accepts slideId or slideIndex, and box or flat x/y/cx/cy/width/height).",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        preset: { type: "string" },
        text: { type: "string" },
        box: BOX_SCHEMA,
        x: { type: "number" },
        y: { type: "number" },
        cx: { type: "number" },
        cy: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        style: { type: "object" },
        role: { type: "string" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "add_table",
    format: "pptx",
    description: "Add a table element with rows and columns to a slide.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        box: BOX_SCHEMA,
        x: { type: "number" },
        y: { type: "number" },
        cx: { type: "number" },
        cy: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        rows: { type: "array" },
        headerRow: { type: "boolean" },
      },
      required: ["rows"],
      additionalProperties: false,
    },
  },
  {
    name: "update_element_text",
    format: "pptx",
    description: "Update the text content of a textbox or shape.",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        shapeId: { type: ["string", "number"] },
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        text: { type: "string" },
      },
      required: ["text"],
      additionalProperties: false,
    },
  },
  {
    name: "update_element_geometry",
    format: "pptx",
    description: "Update position, size, or rotation of an element (accepts elementId or shapeId, and box or flat x/y/cx/cy/width/height).",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        shapeId: { type: ["string", "number"] },
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        box: { type: "object" },
        x: { type: "number" },
        y: { type: "number" },
        cx: { type: "number" },
        cy: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        rotation: { type: "number" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "update_element_style",
    format: "pptx",
    description: "Update fill, stroke, typography, or alignment styles of an element.",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        shapeId: { type: ["string", "number"] },
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        style: { type: "object" },
      },
      required: ["style"],
      additionalProperties: false,
    },
  },
  {
    name: "update_table_cell",
    format: "pptx",
    description: "Update text or style of a single table cell (auto-selects first table on slideIndex when elementId is omitted).",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        shapeId: { type: ["string", "number"] },
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        row: { type: "number" },
        col: { type: "number" },
        text: { type: "string" },
        cell: { type: "object" },
      },
      required: ["row", "col"],
      additionalProperties: false,
    },
  },
  {
    name: "update_chart_data",
    format: "pptx",
    description: "Update categories, series, title, or chart kind on a chart element.",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        data: { type: "object" },
      },
      required: ["elementId", "data"],
      additionalProperties: false,
    },
  },
  {
    name: "delete_element",
    format: "pptx",
    description: "Delete an element from its slide.",
    parameters: {
      type: "object",
      properties: { elementId: { type: "string" } },
      required: ["elementId"],
      additionalProperties: false,
    },
  },
  {
    name: "run_layout_script",
    format: "pptx",
    description: "Run a safe, sandboxed (zero-eval) layout script against one slide using layout primitives.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        script: { type: "string" },
      },
      required: ["slideId", "script"],
      additionalProperties: false,
    },
  },
  {
    name: "land_generated_pages",
    format: "pptx",
    description: "Create one or more complete slides from structured page specs (streaming page-by-page generation).",
    parameters: {
      type: "object",
      properties: {
        pages: { type: "array" },
        insertIndex: { type: "number" },
      },
      required: ["pages"],
      additionalProperties: false,
    },
  },
  {
    name: "update_speaker_notes",
    format: "pptx",
    description: "Update or create speaker notes for a slide without modifying slide XML bytes.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        text: { type: "string" },
        notes: { type: "string" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "add_image",
    format: "pptx",
    description: "Embed an image (dataUrl or base64) onto a slide at EMU coordinates.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        dataUrl: { type: "string" },
        base64: { type: "string" },
        mimeType: { type: "string" },
        box: BOX_SCHEMA,
        x: { type: "number" },
        y: { type: "number" },
        cx: { type: "number" },
        cy: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        altText: { type: "string" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "duplicate_slide",
    format: "pptx",
    description: "Duplicate an existing slide and insert the copy at insertAtIndex (defaults right after the source slide).",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        slideIndex: { type: "number" },
        insertAtIndex: { type: "number" },
        insertIndex: { type: "number" },
      },
      additionalProperties: false,
    },
  },
  {
    name: "merge_template",
    format: "pptx",
    description: "Replace {{key}} placeholders (including split across text runs) in slide shapes, tables, and speaker notes, leaving untouched slides byte-identical.",
    parameters: {
      type: "object",
      properties: {
        data: { type: "object" },
      },
      required: ["data"],
      additionalProperties: false,
    },
  },
  {
    name: "search_replace_deck",
    format: "pptx",
    description: "Find and replace text across shapes, tables, and speaker notes (split-run safe), optionally scoped to one slide.",
    parameters: {
      type: "object",
      properties: {
        find: { type: "string" },
        replacement: { type: "string" },
        matchCase: { type: "boolean" },
        slideIndex: { type: "number" },
        slideId: { type: "string" },
      },
      required: ["find", "replacement"],
      additionalProperties: false,
    },
  },
])

export interface GeneratedPptxPageSpec {
  backgroundColor?: string
  speakerNotes?: string
  elements: Array<
    | { type: "textbox"; text: string; box: PptxBoxEmu; fontSize?: number; color?: string; bold?: boolean; role?: string; align?: "left" | "center" | "right" | "justify"; style?: PptxElementStyle }
    | { type: "shape"; preset?: string; text?: string; box: PptxBoxEmu; style?: PptxElementStyle; role?: string }
    | { type: "table"; box: PptxBoxEmu; rows: (string | PptxTableCell)[][]; headerRow?: boolean }
    | { type: "chart"; box: PptxBoxEmu; data: PptxChartData }
  >
}

const BASE64_CHARS = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"

function decodeBase64Pure(raw: string): Uint8Array {
  const cleaned = raw.replace(/[^A-Za-z0-9+/=]/gu, "")
  if (cleaned.length === 0) return new Uint8Array(0)
  const pad = cleaned.endsWith("==") ? 2 : cleaned.endsWith("=") ? 1 : 0
  const outLen = Math.max(0, Math.floor((cleaned.length * 3) / 4) - pad)
  const out = new Uint8Array(outLen)
  let outIdx = 0
  for (let i = 0; i < cleaned.length; i += 4) {
    const c1 = BASE64_CHARS.indexOf(cleaned[i]!)
    const c2 = BASE64_CHARS.indexOf(cleaned[i + 1]!)
    const c3 = cleaned[i + 2] === "=" ? 0 : BASE64_CHARS.indexOf(cleaned[i + 2]!)
    const c4 = cleaned[i + 3] === "=" ? 0 : BASE64_CHARS.indexOf(cleaned[i + 3]!)
    if (c1 < 0 || c2 < 0 || c3 < 0 || c4 < 0) continue
    const n = (c1 << 18) | (c2 << 12) | (c3 << 6) | c4
    if (outIdx < outLen) out[outIdx++] = (n >> 16) & 0xff
    if (outIdx < outLen) out[outIdx++] = (n >> 8) & 0xff
    if (outIdx < outLen) out[outIdx++] = n & 0xff
  }
  return out
}

function parseImageArgs(args: Readonly<Record<string, unknown>>): { bytes: Uint8Array; mimeType: string; dataUrl?: string } | { error: string } {
  const rawDataUrl = typeof args.dataUrl === "string" ? args.dataUrl.trim() : undefined
  const rawBase64 = typeof args.base64 === "string" ? args.base64.trim() : undefined
  const explicitMime = typeof args.mimeType === "string" ? args.mimeType.trim() : undefined

  if (rawDataUrl) {
    const match = /^data:([^;,]+)?(?:;base64)?,([\s\S]*)$/iu.exec(rawDataUrl)
    if (!match) {
      return { error: "Invalid dataUrl for add_image" }
    }
    const mimeType = explicitMime || match[1] || "image/png"
    const bytes = decodeBase64Pure(match[2] ?? "")
    if (bytes.byteLength === 0) return { error: "Empty image data in dataUrl" }
    return { bytes, mimeType, dataUrl: rawDataUrl }
  }

  if (rawBase64) {
    const mimeType = explicitMime || "image/png"
    const bytes = decodeBase64Pure(rawBase64)
    if (bytes.byteLength === 0) return { error: "Empty image data in base64" }
    return { bytes, mimeType }
  }

  return { error: "add_image requires dataUrl or base64" }
}

function resolveSlideFromArgs(
  deck: EditablePptxDeck,
  args: Readonly<Record<string, unknown>>,
): { slide: EditablePptxSlide; index: number } | undefined {
  if (typeof args.slideId === "string" && args.slideId.trim()) {
    const idx = deck.slides.findIndex((s) => s.id === args.slideId)
    return idx >= 0 ? { slide: deck.slides[idx]!, index: idx } : undefined
  }
  const idx = typeof args.slideIndex === "number" && Number.isFinite(args.slideIndex)
    ? Math.trunc(args.slideIndex)
    : 0
  const slide = deck.slides[idx]
  return slide ? { slide, index: idx } : undefined
}

function resolveBoxFromArgs(
  args: Readonly<Record<string, unknown>>,
  fallback: PptxBoxEmu = { x: 685_800, y: 685_800, width: 3_657_600, height: 1_828_800 },
): PptxBoxEmu {
  if (args.box && typeof args.box === "object") {
    const b = args.box as Partial<PptxBoxEmu> & { cx?: number; cy?: number }
    return {
      x: typeof b.x === "number" ? b.x : fallback.x,
      y: typeof b.y === "number" ? b.y : fallback.y,
      width: typeof b.width === "number" ? b.width : typeof b.cx === "number" ? b.cx : fallback.width,
      height: typeof b.height === "number" ? b.height : typeof b.cy === "number" ? b.cy : fallback.height,
      ...(typeof b.rotation === "number" ? { rotation: b.rotation } : {}),
    }
  }
  return {
    x: typeof args.x === "number" ? args.x : fallback.x,
    y: typeof args.y === "number" ? args.y : fallback.y,
    width: typeof args.width === "number" ? args.width : typeof args.cx === "number" ? args.cx : fallback.width,
    height: typeof args.height === "number" ? args.height : typeof args.cy === "number" ? args.cy : fallback.height,
    ...(typeof args.rotation === "number" ? { rotation: args.rotation } : {}),
  }
}

function resolvePartialBoxFromArgs(args: Readonly<Record<string, unknown>>): Partial<PptxBoxEmu> {
  const src = args.box && typeof args.box === "object"
    ? (args.box as Record<string, unknown>)
    : args
  const out: Partial<PptxBoxEmu> = {}
  if (typeof src.x === "number") out.x = src.x
  if (typeof src.y === "number") out.y = src.y
  if (typeof src.width === "number") out.width = src.width
  else if (typeof src.cx === "number") out.width = src.cx
  if (typeof src.height === "number") out.height = src.height
  else if (typeof src.cy === "number") out.height = src.cy
  if (typeof src.rotation === "number") out.rotation = src.rotation
  if (typeof src.flipH === "boolean") out.flipH = src.flipH
  if (typeof src.flipV === "boolean") out.flipV = src.flipV
  return out
}

function resolveElementIdFromArgs(
  deck: EditablePptxDeck,
  args: Readonly<Record<string, unknown>>,
): string | undefined {
  if (typeof args.elementId === "string" && args.elementId.trim()) {
    return args.elementId.trim()
  }
  if (args.shapeId !== undefined && args.shapeId !== null && String(args.shapeId).trim() !== "") {
    const targetShapeId = String(args.shapeId).trim()
    const scopedSlide = (typeof args.slideId === "string" || typeof args.slideIndex === "number")
      ? resolveSlideFromArgs(deck, args)?.slide
      : undefined
    const slides = scopedSlide ? [scopedSlide] : deck.slides
    for (const slide of slides) {
      for (const el of flattenSlideElements(slide)) {
        if (el.shapeId === targetShapeId || el.id === targetShapeId) {
          return el.id
        }
      }
    }
  }
  return undefined
}

function escapeRegExp(str: string): string {
  return str.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
}

interface TextMatchSpan {
  start: number
  end: number
  replacement: string
}

/**
 * Replace all matches inside a list of paragraphs while safely handling matches
 * split across multiple `<a:r>` runs and preserving the formatting of the first
 * intersecting run.
 */
function replaceInParagraphsSplitRun(
  paragraphs: readonly PptxTextParagraph[],
  findMatches: (text: string) => TextMatchSpan[],
): { paragraphs: PptxTextParagraph[]; matchCount: number } {
  let totalMatches = 0
  let anyChanged = false
  const nextParas = paragraphs.map((para) => {
    const fullText = para.runs.map((r) => r.text).join("")
    const matches = findMatches(fullText)
    if (matches.length === 0) return para

    anyChanged = true
    totalMatches += matches.length

    const clonedRuns = para.runs.map((r) => ({
      text: r.text,
      ...(r.style ? { style: cloneEditableValue(r.style) } : {}),
    }))

    // Apply from right to left so character offsets remain valid.
    const sorted = [...matches].sort((a, b) => b.start - a.start)
    for (const m of sorted) {
      if (m.end < m.start) continue
      let pos = 0
      let replaced = false
      for (let i = 0; i < clonedRuns.length; i += 1) {
        const run = clonedRuns[i]!
        const runStart = pos
        const runEnd = pos + run.text.length
        pos = runEnd
        if (runEnd <= m.start) continue
        if (runStart >= m.end) break

        const localStart = Math.max(0, m.start - runStart)
        const localEnd = Math.min(run.text.length, m.end - runStart)
        if (!replaced) {
          run.text = run.text.slice(0, localStart) + m.replacement + run.text.slice(localEnd)
          replaced = true
        } else {
          run.text = run.text.slice(0, localStart) + run.text.slice(localEnd)
        }
      }
    }

    const nonEmpty = clonedRuns.filter((r) => r.text.length > 0)
    return {
      ...cloneEditableValue(para),
      runs: nonEmpty.length > 0 ? nonEmpty : [{ text: "", ...(clonedRuns[0]?.style ? { style: clonedRuns[0].style } : {}) }],
    }
  })

  return {
    paragraphs: anyChanged ? nextParas : (paragraphs as PptxTextParagraph[]),
    matchCount: totalMatches,
  }
}

function collectDeckReplacementOps(
  slides: readonly EditablePptxSlide[],
  findMatches: (text: string) => TextMatchSpan[],
): { ops: PptxTransactionOp[]; matchCount: number; replacedSlideIds: string[] } {
  const ops: PptxTransactionOp[] = []
  let totalMatches = 0
  const replacedSlideSet = new Set<string>()

  const visitElement = (slide: EditablePptxSlide, el: EditablePptxElement): void => {
    if ((el.type === "textbox" || el.type === "shape") && el.paragraphs && el.paragraphs.length > 0) {
      const res = replaceInParagraphsSplitRun(el.paragraphs, findMatches)
      if (res.matchCount > 0) {
        totalMatches += res.matchCount
        replacedSlideSet.add(slide.id)
        ops.push({ type: "update_element_text", elementId: el.id, paragraphs: res.paragraphs })
      }
      return
    }
    if (el.type === "table") {
      for (let r = 0; r < el.rows.length; r += 1) {
        const row = el.rows[r]!
        for (let c = 0; c < row.length; c += 1) {
          const cell = row[c]!
          const cellParas = cell.paragraphs && cell.paragraphs.length > 0
            ? cell.paragraphs
            : [{ runs: [{ text: cell.text, ...(cell.textStyle ? { style: cell.textStyle } : {}) }], ...(cell.align ? { align: cell.align } : {}) }]
          const res = replaceInParagraphsSplitRun(cellParas, findMatches)
          if (res.matchCount > 0) {
            totalMatches += res.matchCount
            replacedSlideSet.add(slide.id)
            ops.push({
              type: "update_table_cell",
              elementId: el.id,
              row: r,
              col: c,
              cell: {
                text: paragraphsToText(res.paragraphs),
                paragraphs: res.paragraphs,
              },
            })
          }
        }
      }
      return
    }
    if (el.type === "group") {
      for (const child of el.children) visitElement(slide, child)
    }
  }

  for (const slide of slides) {
    for (const el of slide.elements) {
      visitElement(slide, el)
    }
    if (slide.speakerNotes !== undefined && slide.speakerNotes.length > 0) {
      const matches = findMatches(slide.speakerNotes)
      if (matches.length > 0) {
        totalMatches += matches.length
        replacedSlideSet.add(slide.id)
        let nextNotes = slide.speakerNotes
        for (const m of [...matches].sort((a, b) => b.start - a.start)) {
          nextNotes = nextNotes.slice(0, m.start) + m.replacement + nextNotes.slice(m.end)
        }
        ops.push({ type: "set_speaker_notes", slideId: slide.id, notes: nextNotes })
      }
    }
  }

  return {
    ops,
    matchCount: totalMatches,
    replacedSlideIds: [...replacedSlideSet],
  }
}

export function executePptxAgentToolCall(
  deck: EditablePptxDeck,
  call: PptxAgentToolCall,
  options: ExecutePptxAgentToolOptions = {},
): PptxAgentToolCallResult {
  const args = call.args ?? {}
  const author = options.author ?? "agent"
  const mode = options.mode ?? "immediate"

  try {
    switch (call.tool) {
      case "read_deck_outline":
        return {
          tool: call.tool,
          ok: true,
          data: {
            deckId: deck.id,
            title: deck.title,
            widthEmu: deck.widthEmu,
            heightEmu: deck.heightEmu,
            slideCount: deck.slides.length,
            revision: deck.revision,
            slides: deck.slides.map((s, index) => ({
              id: s.id,
              index,
              partPath: s.partPath,
              elementCount: s.elements.length,
              hasNotes: Boolean(s.speakerNotes),
              hasTiming: Boolean(s.rawTimingXml),
              elements: s.elements.map((el) => ({
                id: el.id,
                type: el.type,
                name: el.name,
                role: el.role,
                text: getElementPlainText(el).slice(0, 120),
                box: el.box,
              })),
            })),
          },
        }

      case "read_slide": {
        const slideId = typeof args.slideId === "string" ? args.slideId : undefined
        const slideIndex = typeof args.slideIndex === "number" ? args.slideIndex : undefined
        const idx = slideId
          ? deck.slides.findIndex((s) => s.id === slideId)
          : slideIndex !== undefined
            ? slideIndex
            : 0
        const slide = deck.slides[idx]
        if (!slide) return { tool: call.tool, ok: false, error: "Slide not found" }
        return {
          tool: call.tool,
          ok: true,
          data: {
            id: slide.id,
            index: idx,
            partPath: slide.partPath,
            background: slide.background,
            speakerNotes: slide.speakerNotes,
            elements: slide.elements.map((el) => ({
              id: el.id,
              shapeId: el.shapeId,
              type: el.type,
              name: el.name,
              role: el.role,
              box: el.box,
              style: el.style,
              text: getElementPlainText(el),
              ...(el.type === "table" ? { rows: el.rows } : {}),
              ...(el.type === "chart" ? { data: el.data } : {}),
            })),
          },
        }
      }

      case "audit_layout": {
        if (typeof args.slideId === "string") {
          const idx = deck.slides.findIndex((s) => s.id === args.slideId)
          if (idx < 0) return { tool: call.tool, ok: false, error: `Slide not found: ${args.slideId}` }
          const issues = auditPptxSlideLayout(deck.slides[idx]!, deck, idx)
          return { tool: call.tool, ok: true, data: { slideId: args.slideId, issueCount: issues.length, issues } }
        }
        return { tool: call.tool, ok: true, data: auditPptxDeckLayout(deck) }
      }

      case "add_slide": {
        const res = runPptxTransaction(deck, [{
          type: "add_slide",
          index: typeof args.index === "number" ? args.index : undefined,
          backgroundColor: typeof args.backgroundColor === "string" ? args.backgroundColor : undefined,
          speakerNotes: typeof args.speakerNotes === "string" ? args.speakerNotes : undefined,
        }], { author, mode, opLog: options.opLog, description: "add_slide" })
        return { tool: call.tool, ok: res.ok, data: { slideId: res.createdIds[0], revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "delete_slide": {
        const res = runPptxTransaction(deck, [{
          type: "delete_slide",
          slideId: String(args.slideId),
        }], { author, mode, opLog: options.opLog, description: "delete_slide" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "reorder_slides": {
        const res = runPptxTransaction(deck, [{
          type: "reorder_slides",
          fromIndex: Number(args.fromIndex),
          toIndex: Number(args.toIndex),
        }], { author, mode, opLog: options.opLog, description: "reorder_slides" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "add_textbox": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const { slide } = resolved
        const el = createTextboxElement(slide, {
          text: String(args.text ?? ""),
          box: resolveBoxFromArgs(args),
          fontSize: typeof args.fontSize === "number" ? args.fontSize : undefined,
          color: typeof args.color === "string" ? args.color : undefined,
          bold: typeof args.bold === "boolean" ? args.bold : undefined,
          align: args.align as "left" | "center" | "right" | "justify" | undefined,
          role: typeof args.role === "string" ? args.role : undefined,
        })
        const res = runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: el }], {
          author,
          mode,
          opLog: options.opLog,
          description: "add_textbox",
        })
        return { tool: call.tool, ok: res.ok, data: { elementId: el.id, revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "add_shape": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const { slide } = resolved
        const el = createShapeElement(slide, {
          preset: typeof args.preset === "string" ? args.preset : "rect",
          text: typeof args.text === "string" ? args.text : undefined,
          box: resolveBoxFromArgs(args),
          style: args.style as PptxElementStyle | undefined,
          role: typeof args.role === "string" ? args.role : undefined,
        })
        const res = runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: el }], {
          author,
          mode,
          opLog: options.opLog,
          description: "add_shape",
        })
        return { tool: call.tool, ok: res.ok, data: { elementId: el.id, revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "add_table": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const { slide } = resolved
        const el = createTableElement(slide, {
          box: resolveBoxFromArgs(args),
          rows: args.rows as (string | PptxTableCell)[][],
          headerRow: typeof args.headerRow === "boolean" ? args.headerRow : true,
        })
        const res = runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: el }], {
          author,
          mode,
          opLog: options.opLog,
          description: "add_table",
        })
        return { tool: call.tool, ok: res.ok, data: { elementId: el.id, revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_element_text": {
        const elementId = resolveElementIdFromArgs(deck, args)
        if (!elementId) return { tool: call.tool, ok: false, error: "Element not found (provide elementId or shapeId)" }
        const res = runPptxTransaction(deck, [{
          type: "update_element_text",
          elementId,
          text: String(args.text ?? ""),
        }], { author, mode, opLog: options.opLog, description: "update_element_text" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_element_geometry": {
        const elementId = resolveElementIdFromArgs(deck, args)
        if (!elementId) return { tool: call.tool, ok: false, error: `Element not found: ${String(args.elementId ?? args.shapeId ?? "")}` }
        const box = resolvePartialBoxFromArgs(args)
        const res = runPptxTransaction(deck, [{
          type: "update_element_geometry",
          elementId,
          box,
        }], { author, mode, opLog: options.opLog, description: "update_element_geometry" })
        return { tool: call.tool, ok: res.ok, data: { elementId, revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_element_style": {
        const elementId = resolveElementIdFromArgs(deck, args)
        if (!elementId) return { tool: call.tool, ok: false, error: "Element not found (provide elementId or shapeId)" }
        const res = runPptxTransaction(deck, [{
          type: "update_element_style",
          elementId,
          style: args.style as Partial<PptxElementStyle>,
        }], { author, mode, opLog: options.opLog, description: "update_element_style" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_table_cell": {
        let elementId = resolveElementIdFromArgs(deck, args)
        if (!elementId) {
          const resolved = resolveSlideFromArgs(deck, args)
          const firstTable = resolved
            ? flattenSlideElements(resolved.slide).find((el) => el.type === "table")
            : undefined
          elementId = firstTable?.id
        }
        if (!elementId) {
          return { tool: call.tool, ok: false, error: "Table element not found on slide" }
        }
        const res = runPptxTransaction(deck, [{
          type: "update_table_cell",
          elementId,
          row: Number(args.row),
          col: Number(args.col),
          text: typeof args.text === "string" ? args.text : undefined,
          cell: args.cell as Partial<PptxTableCell> | undefined,
        }], { author, mode, opLog: options.opLog, description: "update_table_cell" })
        return { tool: call.tool, ok: res.ok, data: { elementId, revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_chart_data": {
        const res = runPptxTransaction(deck, [{
          type: "update_chart_data",
          elementId: String(args.elementId),
          data: args.data as Partial<PptxChartData>,
        }], { author, mode, opLog: options.opLog, description: "update_chart_data" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "delete_element": {
        const res = runPptxTransaction(deck, [{
          type: "delete_element",
          elementId: String(args.elementId),
        }], { author, mode, opLog: options.opLog, description: "delete_element" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "run_layout_script": {
        const slide = deck.slides.find((s) => s.id === args.slideId)
        if (!slide) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId)}` }
        const scriptResult = runSafeLayoutScript(String(args.script ?? ""), slide, deck)
        if (!scriptResult.ok) {
          return { tool: call.tool, ok: false, error: scriptResult.errors.join("; "), data: { stepsUsed: scriptResult.stepsUsed } }
        }
        const res = runPptxTransaction(deck, scriptResult.ops, {
          author,
          mode,
          opLog: options.opLog,
          description: `run_layout_script(${scriptResult.ops.length} ops)`,
        })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { opsApplied: scriptResult.ops.length, stepsUsed: scriptResult.stepsUsed, logs: scriptResult.logs, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "land_generated_pages": {
        const pages = Array.isArray(args.pages) ? (args.pages as GeneratedPptxPageSpec[]) : []
        if (pages.length === 0) return { tool: call.tool, ok: false, error: "pages must be a non-empty array" }
        const baseIndex = typeof args.insertIndex === "number" ? args.insertIndex : deck.slides.length
        const usedPaths = new Set(deck.slides.map((s) => s.partPath))
        if (deck.archive) {
          for (const key of deck.archive.entries.keys()) {
            if (key.startsWith("ppt/slides/slide") && key.endsWith(".xml")) usedPaths.add(key)
          }
        }
        let maxSldId = 255
        for (const s of deck.slides) {
          if (s.sldId > maxSldId) maxSldId = s.sldId
        }
        let pathSeq = 1
        const ops = pages.map((page, offset) => {
          while (usedPaths.has(`ppt/slides/slide${pathSeq}.xml`)) pathSeq += 1
          const partPath = `ppt/slides/slide${pathSeq}.xml`
          usedPaths.add(partPath)
          maxSldId += 1
          const slide = createBlankPptxSlide(deck, {
            backgroundColor: page.backgroundColor,
            speakerNotes: page.speakerNotes,
          })
          slide.sldId = maxSldId
          slide.relId = `rIdSlide${maxSldId}`
          slide.partPath = partPath
          for (const spec of page.elements ?? []) {
            if (spec.type === "textbox") {
              slide.elements.push(createTextboxElement(slide, spec))
            } else if (spec.type === "shape") {
              slide.elements.push(createShapeElement(slide, spec))
            } else if (spec.type === "table") {
              slide.elements.push(createTableElement(slide, spec))
            } else if (spec.type === "chart") {
              slide.elements.push(createChartElement(slide, spec))
            }
          }
          return { type: "add_slide" as const, index: baseIndex + offset, slide }
        })
        const res = runPptxTransaction(deck, ops, {
          author,
          mode,
          opLog: options.opLog,
          description: `land_generated_pages(${pages.length})`,
        })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { createdSlideIds: res.createdIds, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "update_speaker_notes": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const text = typeof args.text === "string"
          ? args.text
          : typeof args.notes === "string"
            ? args.notes
            : ""
        const res = runPptxTransaction(deck, [{
          type: "set_speaker_notes",
          slideId: resolved.slide.id,
          notes: text,
        }], { author, mode, opLog: options.opLog, description: "update_speaker_notes" })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { slideId: resolved.slide.id, slideIndex: resolved.index, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "add_image": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const img = parseImageArgs(args)
        if ("error" in img) return { tool: call.tool, ok: false, error: img.error }
        const el = createImageElement(resolved.slide, {
          box: resolveBoxFromArgs(args, { x: 914_400, y: 914_400, width: 3_657_600, height: 2_743_200 }),
          bytes: img.bytes,
          mimeType: img.mimeType,
          ...(img.dataUrl ? { dataUrl: img.dataUrl } : {}),
          ...(typeof args.altText === "string" ? { altText: args.altText } : {}),
        })
        const res = runPptxTransaction(deck, [{
          type: "add_element",
          slideId: resolved.slide.id,
          element: el,
        }], { author, mode, opLog: options.opLog, description: "add_image" })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { elementId: el.id, slideId: resolved.slide.id, mimeType: img.mimeType, byteLength: img.bytes.byteLength, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "duplicate_slide": {
        const resolved = resolveSlideFromArgs(deck, args)
        if (!resolved) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex ?? 0)}` }
        const insertIndex = typeof args.insertAtIndex === "number"
          ? Math.trunc(args.insertAtIndex)
          : typeof args.insertIndex === "number"
            ? Math.trunc(args.insertIndex)
            : resolved.index + 1
        const res = runPptxTransaction(deck, [{
          type: "duplicate_slide",
          slideId: resolved.slide.id,
          insertIndex,
        }], { author, mode, opLog: options.opLog, description: "duplicate_slide" })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { slideId: res.createdIds[0], insertIndex, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "merge_template": {
        const data = args.data && typeof args.data === "object"
          ? (args.data as Record<string, unknown>)
          : undefined
        if (!data) return { tool: call.tool, ok: false, error: "data must be an object" }

        const entries = Object.entries(data).map(([k, v]) => [k, v === undefined || v === null ? "" : String(v)] as const)
        if (entries.length === 0) {
          return { tool: call.tool, ok: true, data: { matchCount: 0, replacedSlideIds: [], revision: deck.revision } }
        }
        const valueByKey = new Map(entries)
        const pattern = new RegExp(
          `\\{\\{\\s*(${entries.map(([k]) => escapeRegExp(k)).join("|")})\\s*\\}\\}`,
          "gu",
        )
        const findMatches = (text: string): TextMatchSpan[] => {
          const out: TextMatchSpan[] = []
          pattern.lastIndex = 0
          let m: RegExpExecArray | null
          while ((m = pattern.exec(text)) !== null) {
            const key = m[1]!
            if (!valueByKey.has(key)) continue
            out.push({ start: m.index, end: m.index + m[0].length, replacement: valueByKey.get(key)! })
          }
          return out
        }

        const collected = collectDeckReplacementOps(deck.slides, findMatches)
        if (collected.ops.length === 0) {
          return { tool: call.tool, ok: true, data: { matchCount: 0, replacedSlideIds: [], revision: deck.revision } }
        }
        const res = runPptxTransaction(deck, collected.ops, {
          author,
          mode,
          opLog: options.opLog,
          description: `merge_template(${collected.matchCount} replacements)`,
        })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { matchCount: collected.matchCount, replacedSlideIds: collected.replacedSlideIds, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      case "search_replace_deck": {
        const find = typeof args.find === "string" ? args.find : ""
        if (!find) return { tool: call.tool, ok: false, error: "find must be a non-empty string" }
        const replacement = typeof args.replacement === "string" ? args.replacement : String(args.replacement ?? "")
        const matchCase = args.matchCase !== false
        const scoped = (typeof args.slideId === "string" || typeof args.slideIndex === "number")
          ? resolveSlideFromArgs(deck, args)
          : undefined
        if ((typeof args.slideId === "string" || typeof args.slideIndex === "number") && !scoped) {
          return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId ?? args.slideIndex)}` }
        }
        const targetSlides = scoped ? [scoped.slide] : deck.slides
        const flags = matchCase ? "gu" : "giu"
        const regex = new RegExp(escapeRegExp(find), flags)
        const findMatches = (text: string): TextMatchSpan[] => {
          const out: TextMatchSpan[] = []
          regex.lastIndex = 0
          let m: RegExpExecArray | null
          while ((m = regex.exec(text)) !== null) {
            out.push({ start: m.index, end: m.index + m[0].length, replacement })
            if (m[0].length === 0) break
          }
          return out
        }

        const collected = collectDeckReplacementOps(targetSlides, findMatches)
        if (collected.ops.length === 0) {
          return { tool: call.tool, ok: true, data: { matchCount: 0, replacedSlideIds: [], revision: deck.revision } }
        }
        const res = runPptxTransaction(deck, collected.ops, {
          author,
          mode,
          opLog: options.opLog,
          description: `search_replace_deck(${collected.matchCount} replacements)`,
        })
        return {
          tool: call.tool,
          ok: res.ok,
          data: { matchCount: collected.matchCount, replacedSlideIds: collected.replacedSlideIds, revision: res.revision },
          error: res.errors[0],
          proposalId: res.proposal?.id,
        }
      }

      default:
        return { tool: call.tool, ok: false, error: `Unknown PPTX agent tool: ${call.tool}` }
    }
  } catch (error) {
    return {
      tool: call.tool,
      ok: false,
      error: error instanceof Error ? error.message : String(error),
    }
  }
}

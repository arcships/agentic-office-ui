/**
 * Framework-neutral Agent Tool definitions and executor for `@arcships/pptx-core/editor`.
 *
 * Schemas are structurally compatible with `@arcships/office-interaction`'s
 * `OfficeAgentToolDefinition` / `OfficeAgentToolCall` / `OfficeAgentToolCallResult`
 * so hosts can wire PPTX editing directly into any `OfficeEditableSession<"pptx">`.
 */

import {
  getElementPlainText,
  type EditablePptxDeck,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxElementStyle,
  type PptxTableCell,
} from "./model"
import {
  createBlankPptxSlide,
  createChartElement,
  createShapeElement,
  createTableElement,
  createTextboxElement,
} from "./factory"
import {
  runPptxTransaction,
  type PptxOpLog,
  type PptxTransactionMode,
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
    description: "Add a textbox element to a slide.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        text: { type: "string" },
        box: BOX_SCHEMA,
        fontSize: { type: "number" },
        color: { type: "string" },
        bold: { type: "boolean" },
        align: { type: "string", enum: ["left", "center", "right", "justify"] },
        role: { type: "string" },
      },
      required: ["slideId", "text", "box"],
      additionalProperties: false,
    },
  },
  {
    name: "add_shape",
    format: "pptx",
    description: "Add a geometric shape or connector to a slide.",
    parameters: {
      type: "object",
      properties: {
        slideId: { type: "string" },
        preset: { type: "string" },
        text: { type: "string" },
        box: BOX_SCHEMA,
        style: { type: "object" },
        role: { type: "string" },
      },
      required: ["slideId", "box"],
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
        box: BOX_SCHEMA,
        rows: { type: "array" },
        headerRow: { type: "boolean" },
      },
      required: ["slideId", "box", "rows"],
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
        text: { type: "string" },
      },
      required: ["elementId", "text"],
      additionalProperties: false,
    },
  },
  {
    name: "update_element_geometry",
    format: "pptx",
    description: "Update position, size, or rotation of an element.",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        box: { type: "object" },
      },
      required: ["elementId", "box"],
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
        style: { type: "object" },
      },
      required: ["elementId", "style"],
      additionalProperties: false,
    },
  },
  {
    name: "update_table_cell",
    format: "pptx",
    description: "Update text or style of a single table cell.",
    parameters: {
      type: "object",
      properties: {
        elementId: { type: "string" },
        row: { type: "number" },
        col: { type: "number" },
        text: { type: "string" },
        cell: { type: "object" },
      },
      required: ["elementId", "row", "col"],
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
        const slide = deck.slides.find((s) => s.id === args.slideId)
        if (!slide) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId)}` }
        const el = createTextboxElement(slide, {
          text: String(args.text ?? ""),
          box: args.box as PptxBoxEmu,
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
        const slide = deck.slides.find((s) => s.id === args.slideId)
        if (!slide) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId)}` }
        const el = createShapeElement(slide, {
          preset: typeof args.preset === "string" ? args.preset : "rect",
          text: typeof args.text === "string" ? args.text : undefined,
          box: args.box as PptxBoxEmu,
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
        const slide = deck.slides.find((s) => s.id === args.slideId)
        if (!slide) return { tool: call.tool, ok: false, error: `Slide not found: ${String(args.slideId)}` }
        const el = createTableElement(slide, {
          box: args.box as PptxBoxEmu,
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
        const res = runPptxTransaction(deck, [{
          type: "update_element_text",
          elementId: String(args.elementId),
          text: String(args.text ?? ""),
        }], { author, mode, opLog: options.opLog, description: "update_element_text" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_element_geometry": {
        const res = runPptxTransaction(deck, [{
          type: "update_element_geometry",
          elementId: String(args.elementId),
          box: args.box as Partial<PptxBoxEmu>,
        }], { author, mode, opLog: options.opLog, description: "update_element_geometry" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_element_style": {
        const res = runPptxTransaction(deck, [{
          type: "update_element_style",
          elementId: String(args.elementId),
          style: args.style as Partial<PptxElementStyle>,
        }], { author, mode, opLog: options.opLog, description: "update_element_style" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
      }

      case "update_table_cell": {
        const res = runPptxTransaction(deck, [{
          type: "update_table_cell",
          elementId: String(args.elementId),
          row: Number(args.row),
          col: Number(args.col),
          text: typeof args.text === "string" ? args.text : undefined,
          cell: args.cell as Partial<PptxTableCell> | undefined,
        }], { author, mode, opLog: options.opLog, description: "update_table_cell" })
        return { tool: call.tool, ok: res.ok, data: { revision: res.revision }, error: res.errors[0], proposalId: res.proposal?.id }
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

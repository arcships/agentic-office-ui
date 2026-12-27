/**
 * Structured content extraction for PPTX presentations (Markdown, JSON, plain text).
 * Zero DOM and zero Node builtin dependencies.
 */

import {
  getElementPlainText,
  type EditablePptxDeck,
  type EditablePptxElement,
  type PptxTableElement,
} from "./model"
import { parseEditablePptxDeck } from "./parser"

export type PptxExtractFormat = "markdown" | "json" | "text"

export interface PptxExtractedElement {
  id: string
  shapeId: string
  type: EditablePptxElement["type"]
  name: string
  role?: string
  text: string
  rows?: string[][]
}

export interface PptxExtractedSlide {
  index: number
  id: string
  partPath: string
  title?: string
  text: string
  elements: PptxExtractedElement[]
  tables: string[][][]
  notes?: string
}

export interface PptxExtractedContent {
  title: string
  slideCount: number
  widthEmu: number
  heightEmu: number
  slides: PptxExtractedSlide[]
}

export type PptxExtractInput =
  | Uint8Array
  | ArrayBuffer
  | EditablePptxDeck
  | { getDeck(): EditablePptxDeck }

function resolveDeck(input: PptxExtractInput): EditablePptxDeck {
  if (input instanceof Uint8Array || input instanceof ArrayBuffer) {
    return parseEditablePptxDeck(input)
  }
  if (input && typeof input === "object" && "getDeck" in input && typeof input.getDeck === "function") {
    return input.getDeck()
  }
  return input as EditablePptxDeck
}

function escapeMarkdownCell(cell: string): string {
  return cell.replace(/\|/gu, "\\|").replace(/\r?\n/gu, " ").trim()
}

function tableToMarkdown(rows: readonly (readonly string[])[]): string {
  if (rows.length === 0) return ""
  const colCount = Math.max(1, ...rows.map((r) => r.length))
  const padRow = (r: readonly string[]) =>
    Array.from({ length: colCount }, (_, i) => escapeMarkdownCell(r[i] ?? ""))
  const header = padRow(rows[0]!)
  const lines = [
    `| ${header.join(" | ")} |`,
    `| ${header.map(() => "---").join(" | ")} |`,
  ]
  for (let i = 1; i < rows.length; i += 1) {
    lines.push(`| ${padRow(rows[i]!).join(" | ")} |`)
  }
  return lines.join("\n")
}

function extractTableRows(table: PptxTableElement): string[][] {
  return table.rows.map((row) => row.filter((c) => !c.merged).map((c) => c.text))
}

function buildStructuredContent(deck: EditablePptxDeck): PptxExtractedContent {
  const slides: PptxExtractedSlide[] = deck.slides.map((slide, index) => {
    const tables: string[][][] = []
    const elements: PptxExtractedElement[] = slide.elements.map((el) => {
      const text = getElementPlainText(el)
      if (el.type === "table") {
        const rows = extractTableRows(el)
        tables.push(rows)
        return {
          id: el.id,
          shapeId: el.shapeId,
          type: el.type,
          name: el.name,
          ...(el.role ? { role: el.role } : {}),
          text,
          rows,
        }
      }
      return {
        id: el.id,
        shapeId: el.shapeId,
        type: el.type,
        name: el.name,
        ...(el.role ? { role: el.role } : {}),
        text,
      }
    })

    const titleEl = elements.find((e) => e.role === "title" && e.text.trim())
      ?? elements.find((e) => e.name.toLowerCase().includes("title") && e.text.trim())
      ?? elements.find((e) => (e.type === "textbox" || e.type === "shape") && e.text.trim())

    const textParts = elements.map((e) => e.text.trim()).filter(Boolean)
    if (slide.speakerNotes?.trim()) {
      textParts.push(slide.speakerNotes.trim())
    }

    return {
      index,
      id: slide.id,
      partPath: slide.partPath,
      ...(titleEl ? { title: titleEl.text.trim() } : {}),
      text: textParts.join("\n"),
      elements,
      tables,
      ...(slide.speakerNotes !== undefined ? { notes: slide.speakerNotes } : {}),
    }
  })

  return {
    title: deck.title,
    slideCount: deck.slides.length,
    widthEmu: deck.widthEmu,
    heightEmu: deck.heightEmu,
    slides,
  }
}

export function extractPptxContent(
  bytesOrSession: PptxExtractInput,
  format?: "markdown",
): string
export function extractPptxContent(
  bytesOrSession: PptxExtractInput,
  format: "text",
): string
export function extractPptxContent(
  bytesOrSession: PptxExtractInput,
  format: "json",
): PptxExtractedContent
export function extractPptxContent(
  bytesOrSession: PptxExtractInput,
  format?: PptxExtractFormat,
): string | PptxExtractedContent
export function extractPptxContent(
  bytesOrSession: PptxExtractInput,
  format: PptxExtractFormat = "markdown",
): string | PptxExtractedContent {
  const deck = resolveDeck(bytesOrSession)
  const content = buildStructuredContent(deck)

  if (format === "json") {
    return content
  }

  if (format === "text") {
    const sections: string[] = []
    if (content.title) sections.push(content.title)
    for (const slide of content.slides) {
      const lines = [`--- Slide ${slide.index + 1} ---`]
      if (slide.text) lines.push(slide.text)
      sections.push(lines.join("\n"))
    }
    return sections.join("\n\n")
  }

  // markdown
  const sections: string[] = [`# ${content.title || "Presentation"}`]
  for (const slide of content.slides) {
    const heading = slide.title ? `## Slide ${slide.index + 1}: ${slide.title}` : `## Slide ${slide.index + 1}`
    const body: string[] = [heading]
    for (const el of slide.elements) {
      if (el.type === "table" && el.rows) {
        body.push(tableToMarkdown(el.rows))
      } else if (el.text.trim()) {
        if (slide.title && el.text.trim() === slide.title && el.type === "textbox") continue
        body.push(el.text.trim())
      }
    }
    if (slide.notes?.trim()) {
      body.push(`> Notes: ${slide.notes.trim().replace(/\r?\n/gu, "\n> ")}`)
    }
    sections.push(body.join("\n\n"))
  }
  return sections.join("\n\n")
}

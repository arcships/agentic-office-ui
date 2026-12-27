/**
 * Factories for creating blank editable PPTX decks, slides, themes, and elements.
 */

import {
  DEFAULT_PPTX_SLIDE_HEIGHT_EMU,
  DEFAULT_PPTX_SLIDE_WIDTH_EMU,
  nextDeckSlidePartPath,
  nextDeckSldId,
  nextSlideShapeId,
  normalizeHexColor,
  pxToEmu,
  textToParagraphs,
  type EditablePptxDeck,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxChartElement,
  type PptxElementStyle,
  type PptxImageElement,
  type PptxShapeElement,
  type PptxShapePreset,
  type PptxTableCell,
  type PptxTableElement,
  type PptxTextboxElement,
  type PptxTextParagraph,
  type PptxTheme,
} from "./model"

let idCounter = 0

export function createEditorId(prefix: string): string {
  idCounter += 1
  const rand = Math.floor(Math.random() * 0xfffff).toString(36).padStart(4, "0")
  return `${prefix}-${idCounter.toString(36)}-${rand}`
}

export function createDefaultPptxTheme(partial: Partial<PptxTheme> = {}): PptxTheme {
  return {
    name: partial.name ?? "Arcships Default",
    majorFont: partial.majorFont ?? "Calibri",
    minorFont: partial.minorFont ?? "Calibri",
    colors: {
      dark1: "1F2937",
      light1: "FFFFFF",
      dark2: "374151",
      light2: "F3F4F6",
      accent1: "2563EB",
      accent2: "0EA5E9",
      accent3: "10B981",
      accent4: "F59E0B",
      accent5: "8B5CF6",
      accent6: "EF4444",
      hyperlink: "2563EB",
      followedHyperlink: "7C3AED",
      ...partial.colors,
    },
  }
}

export interface CreateBlankPptxDeckOptions {
  id?: string
  title?: string
  widthEmu?: number
  heightEmu?: number
  theme?: Partial<PptxTheme>
  slideCount?: number
  backgroundColor?: string
}

export function createBlankPptxSlide(
  deck: EditablePptxDeck,
  options: {
    id?: string
    backgroundColor?: string
    speakerNotes?: string
    layoutPath?: string
  } = {},
): EditablePptxSlide {
  const partPath = nextDeckSlidePartPath(deck)
  const sldId = nextDeckSldId(deck)
  const id = options.id ?? createEditorId("slide")
  const relId = `rIdSlide${sldId}`
  const bgColor = normalizeHexColor(options.backgroundColor ?? deck.theme.colors.light1, "FFFFFF")
  return {
    id,
    sldId,
    relId,
    partPath,
    layoutPath: options.layoutPath ?? "ppt/slideLayouts/slideLayout1.xml",
    ...(options.speakerNotes !== undefined ? { speakerNotes: options.speakerNotes } : {}),
    background: {
      fill: { type: "solid", color: bgColor },
    },
    elements: [],
    relationships: [
      {
        id: "rId1",
        type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout",
        target: "../slideLayouts/slideLayout1.xml",
      },
    ],
    dirty: true,
    dirtyBackground: true,
    isNew: true,
  }
}

export function createBlankPptxDeck(options: CreateBlankPptxDeckOptions = {}): EditablePptxDeck {
  const widthEmu = options.widthEmu ?? DEFAULT_PPTX_SLIDE_WIDTH_EMU
  const heightEmu = options.heightEmu ?? DEFAULT_PPTX_SLIDE_HEIGHT_EMU
  if (!Number.isFinite(widthEmu) || widthEmu <= 0 || !Number.isFinite(heightEmu) || heightEmu <= 0) {
    throw new RangeError("Slide dimensions must be positive finite numbers.")
  }
  const theme = createDefaultPptxTheme(options.theme)
  const deck: EditablePptxDeck = {
    id: options.id ?? createEditorId("deck"),
    title: options.title?.trim() || "Untitled Presentation",
    widthEmu: Math.round(widthEmu),
    heightEmu: Math.round(heightEmu),
    theme,
    slides: [],
    media: new Map(),
    revision: 1,
    dirtySlideIds: new Set(),
    dirtyElementIds: new Set(),
    structureDirty: true,
    hasSourceArchive: false,
  }
  const count = options.slideCount ?? 1
  for (let i = 0; i < count; i += 1) {
    const slide = createBlankPptxSlide(deck, {
      backgroundColor: options.backgroundColor,
    })
    deck.slides.push(slide)
    deck.dirtySlideIds.add(slide.id)
  }
  return deck
}

export interface PptxOutlineSlideSpec {
  title: string
  subtitle?: string
  bullets?: string[]
  table?: string[][]
  notes?: string
  backgroundColor?: string
}

export interface CreatePptxFromOutlineOptions extends Omit<CreateBlankPptxDeckOptions, "slideCount"> {}

/**
 * Create a structured, multi-slide editable PPTX deck from an outline array.
 * Emits non-overlapping OOXML layout boxes compatible with MS PowerPoint 16.0.
 */
export function createPptxFromOutline(
  outline: readonly PptxOutlineSlideSpec[],
  options: CreatePptxFromOutlineOptions = {},
): EditablePptxDeck {
  const firstTitle = outline[0]?.title?.trim()
  const deck = createBlankPptxDeck({
    ...options,
    title: options.title ?? (firstTitle || "Untitled Presentation"),
    slideCount: 0,
  })

  if (outline.length === 0) {
    const blank = createBlankPptxSlide(deck, { backgroundColor: options.backgroundColor })
    deck.slides.push(blank)
    deck.dirtySlideIds.add(blank.id)
    return deck
  }

  const marginX = Math.round(deck.widthEmu * 0.06)
  const marginTop = Math.round(deck.heightEmu * 0.065)
  const marginBottom = Math.round(deck.heightEmu * 0.065)
  const gap = Math.round(deck.heightEmu * 0.025)
  const contentW = Math.max(1, deck.widthEmu - marginX * 2)

  for (const spec of outline) {
    const slide = createBlankPptxSlide(deck, {
      backgroundColor: spec.backgroundColor ?? options.backgroundColor,
      ...(spec.notes !== undefined ? { speakerNotes: spec.notes } : {}),
    })
    if (spec.notes !== undefined) {
      slide.dirtyNotes = true
    }

    const hasBullets = Boolean(spec.bullets && spec.bullets.length > 0)
    const hasTable = Boolean(spec.table && spec.table.length > 0)
    const isTitleOnly = !hasBullets && !hasTable

    if (isTitleOnly) {
      const titleH = Math.round(deck.heightEmu * 0.18)
      const titleY = spec.subtitle
        ? Math.round(deck.heightEmu * 0.30)
        : Math.round((deck.heightEmu - titleH) / 2)
      slide.elements.push(createTextboxElement(slide, {
        role: "title",
        name: "Title",
        text: spec.title,
        fontSize: 36,
        bold: true,
        color: deck.theme.colors.dark1,
        align: spec.subtitle ? "center" : "center",
        box: { x: marginX, y: titleY, width: contentW, height: titleH },
      }))
      if (spec.subtitle) {
        slide.elements.push(createTextboxElement(slide, {
          role: "subtitle",
          name: "Subtitle",
          text: spec.subtitle,
          fontSize: 20,
          color: deck.theme.colors.dark2,
          align: "center",
          box: { x: marginX, y: titleY + titleH + gap, width: contentW, height: Math.round(deck.heightEmu * 0.12) },
        }))
      }
    } else {
      const titleH = Math.round(deck.heightEmu * 0.13)
      slide.elements.push(createTextboxElement(slide, {
        role: "title",
        name: "Title",
        text: spec.title,
        fontSize: 28,
        bold: true,
        color: deck.theme.colors.dark1,
        box: { x: marginX, y: marginTop, width: contentW, height: titleH },
      }))
      let cursorY = marginTop + titleH + gap

      if (spec.subtitle) {
        const subH = Math.round(deck.heightEmu * 0.08)
        slide.elements.push(createTextboxElement(slide, {
          role: "subtitle",
          name: "Subtitle",
          text: spec.subtitle,
          fontSize: 16,
          color: deck.theme.colors.dark2,
          box: { x: marginX, y: cursorY, width: contentW, height: subH },
        }))
        cursorY += subH + gap
      }

      const remainingH = Math.max(pxToEmu(120), deck.heightEmu - marginBottom - cursorY)

      if (hasBullets && hasTable) {
        const bulletsH = Math.max(pxToEmu(80), Math.round((remainingH - gap) * 0.45))
        const tableY = cursorY + bulletsH + gap
        const tableH = Math.max(pxToEmu(80), deck.heightEmu - marginBottom - tableY)
        const bulletParas: PptxTextParagraph[] = spec.bullets!.map((line) => ({
          bullet: true,
          spaceAfter: 6,
          lineSpacing: 1.2,
          runs: [{ text: line, style: { fontSize: 16, fontFamily: deck.theme.minorFont, color: deck.theme.colors.dark1 } }],
        }))
        slide.elements.push(createTextboxElement(slide, {
          role: "body",
          name: "Content",
          paragraphs: bulletParas,
          fontSize: 16,
          color: deck.theme.colors.dark1,
          box: { x: marginX, y: cursorY, width: contentW, height: bulletsH },
        }))
        slide.elements.push(createTableElement(slide, {
          name: "Table",
          box: { x: marginX, y: tableY, width: contentW, height: tableH },
          rows: spec.table!,
          headerRow: true,
        }))
      } else if (hasBullets) {
        const bulletParas: PptxTextParagraph[] = spec.bullets!.map((line) => ({
          bullet: true,
          spaceAfter: 8,
          lineSpacing: 1.25,
          runs: [{ text: line, style: { fontSize: 18, fontFamily: deck.theme.minorFont, color: deck.theme.colors.dark1 } }],
        }))
        slide.elements.push(createTextboxElement(slide, {
          role: "body",
          name: "Content",
          paragraphs: bulletParas,
          fontSize: 18,
          color: deck.theme.colors.dark1,
          box: { x: marginX, y: cursorY, width: contentW, height: remainingH },
        }))
      } else if (hasTable) {
        slide.elements.push(createTableElement(slide, {
          name: "Table",
          box: { x: marginX, y: cursorY, width: contentW, height: remainingH },
          rows: spec.table!,
          headerRow: true,
        }))
      }
    }

    deck.slides.push(slide)
    deck.dirtySlideIds.add(slide.id)
  }

  return deck
}

export interface CreateTextboxInput {
  id?: string
  name?: string
  role?: string
  text?: string
  paragraphs?: PptxTextParagraph[]
  box: PptxBoxEmu
  style?: PptxElementStyle
  fontSize?: number
  fontFamily?: string
  bold?: boolean
  italic?: boolean
  color?: string
  align?: "left" | "center" | "right" | "justify"
}

export function createTextboxElement(
  slide: EditablePptxSlide,
  input: CreateTextboxInput,
): PptxTextboxElement {
  const shapeId = nextSlideShapeId(slide)
  const fontSize = input.fontSize ?? input.style?.text?.fontSize ?? 18
  const color = normalizeHexColor(input.color ?? input.style?.text?.color, "1F2937")
  const paragraphs = input.paragraphs
    ? input.paragraphs
    : textToParagraphs(input.text ?? "", {
      align: input.align ?? input.style?.textAlign ?? "left",
      runStyle: {
        fontSize,
        fontFamily: input.fontFamily ?? input.style?.text?.fontFamily ?? "Calibri",
        bold: input.bold ?? input.style?.text?.bold,
        italic: input.italic ?? input.style?.text?.italic,
        color,
      },
    })
  return {
    type: "textbox",
    id: input.id ?? createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: input.name ?? `TextBox ${shapeId}`,
    ...(input.role ? { role: input.role } : {}),
    box: { ...input.box },
    style: {
      fill: { type: "none" },
      verticalAlign: "top",
      insets: {
        left: pxToEmu(8),
        top: pxToEmu(4),
        right: pxToEmu(8),
        bottom: pxToEmu(4),
      },
      ...input.style,
      text: {
        fontSize,
        fontFamily: input.fontFamily ?? "Calibri",
        color,
        ...input.style?.text,
        ...(input.bold !== undefined ? { bold: input.bold } : {}),
        ...(input.italic !== undefined ? { italic: input.italic } : {}),
      },
      ...(input.align ? { textAlign: input.align } : {}),
    },
    paragraphs,
    dirty: true,
  }
}

export interface CreateShapeInput {
  id?: string
  name?: string
  role?: string
  preset?: PptxShapePreset
  text?: string
  paragraphs?: PptxTextParagraph[]
  box: PptxBoxEmu
  style?: PptxElementStyle
}

export function createShapeElement(
  slide: EditablePptxSlide,
  input: CreateShapeInput,
): PptxShapeElement {
  const shapeId = nextSlideShapeId(slide)
  const preset = input.preset ?? "rect"
  const isLine = preset === "line" || preset === "connector"
  const paragraphs = input.paragraphs
    ? input.paragraphs
    : input.text !== undefined
      ? textToParagraphs(input.text, {
        align: input.style?.textAlign ?? "center",
        runStyle: {
          fontSize: input.style?.text?.fontSize ?? 14,
          fontFamily: input.style?.text?.fontFamily ?? "Calibri",
          color: normalizeHexColor(input.style?.text?.color, "FFFFFF"),
          bold: input.style?.text?.bold,
          italic: input.style?.text?.italic,
        },
      })
      : undefined
  return {
    type: "shape",
    id: input.id ?? createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: input.name ?? `${preset} ${shapeId}`,
    ...(input.role ? { role: input.role } : {}),
    preset,
    box: { ...input.box },
    style: {
      fill: isLine ? { type: "none" } : { type: "solid", color: "2563EB" },
      stroke: isLine ? { color: "374151", widthEmu: 19_050 } : undefined,
      verticalAlign: "middle",
      textAlign: "center",
      ...input.style,
    },
    ...(paragraphs ? { paragraphs } : {}),
    dirty: true,
  }
}

export interface CreateTableInput {
  id?: string
  name?: string
  box: PptxBoxEmu
  rows: (string | PptxTableCell)[][]
  headerRow?: boolean
  bandedRows?: boolean
  style?: PptxElementStyle
}

export function createTableElement(
  slide: EditablePptxSlide,
  input: CreateTableInput,
): PptxTableElement {
  const shapeId = nextSlideShapeId(slide)
  const rowCount = Math.max(1, input.rows.length)
  const colCount = Math.max(1, ...input.rows.map((r) => r.length))
  const colWidth = Math.max(1, Math.round(input.box.width / colCount))
  const rowHeight = Math.max(1, Math.round(input.box.height / rowCount))
  const normalizedRows: PptxTableCell[][] = input.rows.map((row) => {
    const out: PptxTableCell[] = []
    for (let c = 0; c < colCount; c += 1) {
      const cell = row[c]
      if (typeof cell === "string") out.push({ text: cell })
      else if (cell) out.push({ ...cell })
      else out.push({ text: "" })
    }
    return out
  })
  return {
    type: "table",
    id: input.id ?? createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: input.name ?? `Table ${shapeId}`,
    box: { ...input.box },
    style: { ...input.style },
    rows: normalizedRows,
    colWidthsEmu: Array.from({ length: colCount }, () => colWidth),
    rowHeightsEmu: Array.from({ length: rowCount }, () => rowHeight),
    headerRow: input.headerRow ?? true,
    bandedRows: input.bandedRows ?? true,
    dirty: true,
  }
}

export interface CreateChartInput {
  id?: string
  name?: string
  box: PptxBoxEmu
  data: PptxChartData
  style?: PptxElementStyle
}

export function createChartElement(
  slide: EditablePptxSlide,
  input: CreateChartInput,
): PptxChartElement {
  const shapeId = nextSlideShapeId(slide)
  return {
    type: "chart",
    id: input.id ?? createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: input.name ?? `Chart ${shapeId}`,
    box: { ...input.box },
    style: { ...input.style },
    data: {
      ...input.data,
      categories: [...input.data.categories],
      series: input.data.series.map((s) => ({ ...s, values: [...s.values] })),
    },
    dirty: true,
  }
}

export interface CreateImageInput {
  id?: string
  name?: string
  box: PptxBoxEmu
  mediaPath?: string
  mimeType?: string
  bytes?: Uint8Array
  dataUrl?: string
  altText?: string
  style?: PptxElementStyle
}

export function createImageElement(
  slide: EditablePptxSlide,
  input: CreateImageInput,
): PptxImageElement {
  const shapeId = nextSlideShapeId(slide)
  return {
    type: "image",
    id: input.id ?? createEditorId("el"),
    shapeId,
    source: "slide",
    groupPath: [],
    name: input.name ?? `Picture ${shapeId}`,
    box: { ...input.box },
    style: { ...input.style },
    ...(input.mediaPath ? { mediaPath: input.mediaPath } : {}),
    ...(input.mimeType ? { mimeType: input.mimeType } : {}),
    ...(input.bytes ? { bytes: new Uint8Array(input.bytes) } : {}),
    ...(input.dataUrl ? { dataUrl: input.dataUrl } : {}),
    ...(input.altText ? { altText: input.altText } : {}),
    dirty: true,
  }
}

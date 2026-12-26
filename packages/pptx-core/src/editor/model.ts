/**
 * Pure-TypeScript editable PPTX AST and durable element identity mapping.
 *
 * Clean-room Apache-2.0 data model usable in Node, browser, and workers with
 * zero DOM or third-party runtime dependencies.
 */

import type { PptxObjectLocator } from "@arcships/office-interaction"
import { createPptxObjectKey } from "../playback/identity"
import type { PptxObjectSource } from "../playback/types"

/** Standard OOXML conversion constants. */
export const PPTX_EMU_PER_PX = 9_525
export const PPTX_EMU_PER_PT = 12_700
export const PPTX_EMU_PER_INCH = 914_400

/** Default 16:9 widescreen slide canvas (13.333in x 7.5in = 1280px x 720px @ 96dpi). */
export const DEFAULT_PPTX_SLIDE_WIDTH_EMU = 12_192_000
export const DEFAULT_PPTX_SLIDE_HEIGHT_EMU = 6_858_000

/** Convert CSS pixels (96dpi) to EMU. */
export function pxToEmu(px: number): number {
  return Math.round(px * PPTX_EMU_PER_PX)
}

/** Convert EMU to CSS pixels (96dpi). */
export function emuToPx(emu: number): number {
  return emu / PPTX_EMU_PER_PX
}

/** Convert typographic points to EMU. */
export function ptToEmu(pt: number): number {
  return Math.round(pt * PPTX_EMU_PER_PT)
}

/** Convert EMU to typographic points. */
export function emuToPt(emu: number): number {
  return emu / PPTX_EMU_PER_PT
}

export type PptxShapePreset =
  | "rect"
  | "roundRect"
  | "ellipse"
  | "triangle"
  | "rtTriangle"
  | "diamond"
  | "parallelogram"
  | "trapezoid"
  | "pentagon"
  | "hexagon"
  | "chevron"
  | "rightArrow"
  | "leftArrow"
  | "upArrow"
  | "downArrow"
  | "line"
  | "connector"
  | "star5"
  | "cloud"
  | "calloutRect"
  | (string & {})

export type PptxTextAlign = "left" | "center" | "right" | "justify"
export type PptxVerticalAlign = "top" | "middle" | "bottom"

export interface PptxBoxEmu {
  x: number
  y: number
  width: number
  height: number
  rotation?: number
  flipH?: boolean
  flipV?: boolean
}

export interface PptxTextRunStyle {
  fontFamily?: string
  /** Font size in typographic points (pt). */
  fontSize?: number
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strikethrough?: boolean
  /** Hex color without leading `#`, e.g. `"1F2937"`. */
  color?: string
  letterSpacing?: number
}

export interface PptxTextRun {
  text: string
  style?: PptxTextRunStyle
}

export interface PptxTextParagraph {
  runs: PptxTextRun[]
  align?: PptxTextAlign
  /** Line spacing multiplier (e.g. `1.2`). */
  lineSpacing?: number
  /** Space before paragraph in points. */
  spaceBefore?: number
  /** Space after paragraph in points. */
  spaceAfter?: number
  level?: number
  bullet?: boolean | string
}

export interface PptxFillStyle {
  type: "none" | "solid" | "gradient"
  /** Hex color without leading `#` (for `solid`). */
  color?: string
  /** Opacity in `[0, 1]`. */
  opacity?: number
  /** Optional gradient stops (for `gradient`). */
  stops?: Array<{ position: number; color: string; opacity?: number }>
  gradientAngle?: number
}

export interface PptxStrokeStyle {
  color: string
  /** Width in EMU. */
  widthEmu?: number
  dash?: "solid" | "dash" | "dot" | "dashDot" | "lgDash"
  opacity?: number
}

export interface PptxBodyInsetsEmu {
  left: number
  top: number
  right: number
  bottom: number
}

export interface PptxElementStyle {
  fill?: PptxFillStyle
  stroke?: PptxStrokeStyle
  opacity?: number
  textAlign?: PptxTextAlign
  verticalAlign?: PptxVerticalAlign
  /** Default text run style (used when runs omit explicit style). */
  text?: PptxTextRunStyle
  /** Inner text padding in EMU. */
  insets?: PptxBodyInsetsEmu
  /** Corner radius ratio in `[0, 0.5]` for `roundRect`. */
  cornerRadius?: number
  shadow?: boolean
}

export interface PptxElementBase {
  /** Durable editor element identifier (unique across the deck). */
  id: string
  /** OOXML `cNvPr/@id` numeric string within its slide. */
  shapeId: string
  /** Slide source layer (usually `"slide"`). */
  source: PptxObjectSource
  /** Parent group shapeId chain for nested elements. */
  groupPath: string[]
  /** Optional OOXML creation ID GUID (`{...}`). */
  creationId?: string
  /** OOXML shape name (`cNvPr/@name`). */
  name: string
  /** Optional semantic role hint (`"title" | "subtitle" | "body" | "footer" | "background" | ...`). */
  role?: string
  /** Placeholder type if present (`"title" | "ctrTitle" | "subTitle" | "body" | ...`). */
  placeholderType?: string
  /** Placeholder index attribute (`p:ph/@idx`) if present. */
  placeholderIdx?: string
  /** Geometry in EMU relative to slide canvas (or enclosing group). */
  box: PptxBoxEmu
  /** Styling properties. */
  style: PptxElementStyle
  /** Original raw XML fragment when parsed from an existing `.pptx`. */
  rawXml?: string
  /** Whether this element was modified or created since parse/last clean export. */
  dirty?: boolean
  /** Visibility flag (optional editor helper). */
  hidden?: boolean
  /** Z-order lock or background marker. */
  locked?: boolean
}

export interface PptxTextboxElement extends PptxElementBase {
  type: "textbox"
  paragraphs: PptxTextParagraph[]
}

export interface PptxShapeElement extends PptxElementBase {
  type: "shape"
  preset: PptxShapePreset
  paragraphs?: PptxTextParagraph[]
}

export interface PptxImageElement extends PptxElementBase {
  type: "image"
  /** Package media path such as `"ppt/media/image1.png"`. */
  mediaPath?: string
  /** Original relationship ID on the slide when parsed from an archive. */
  relId?: string
  /** Optional MIME type (e.g. `"image/png"`). */
  mimeType?: string
  /** Optional embedded raw bytes (used for new images or standalone edits). */
  bytes?: Uint8Array
  /** Optional data URL fallback. */
  dataUrl?: string
  altText?: string
  crop?: { left: number; top: number; right: number; bottom: number }
}

export interface PptxTableCell {
  text: string
  paragraphs?: PptxTextParagraph[]
  rowSpan?: number
  colSpan?: number
  /** True when covered by an earlier merged cell. */
  merged?: boolean
  fill?: PptxFillStyle
  textStyle?: PptxTextRunStyle
  align?: PptxTextAlign
  verticalAlign?: PptxVerticalAlign
}

export interface PptxTableElement extends PptxElementBase {
  type: "table"
  rows: PptxTableCell[][]
  colWidthsEmu: number[]
  rowHeightsEmu: number[]
  headerRow?: boolean
  bandedRows?: boolean
  styleId?: string
}

export type PptxChartKind = "bar" | "column" | "line" | "pie" | "doughnut" | "area" | "scatter"

export interface PptxChartSeries {
  name: string
  values: number[]
  color?: string
}

export interface PptxChartData {
  kind: PptxChartKind
  title?: string
  categories: string[]
  series: PptxChartSeries[]
  showLegend?: boolean
  showDataLabels?: boolean
}

export interface PptxChartElement extends PptxElementBase {
  type: "chart"
  chartPath?: string
  relId?: string
  data: PptxChartData
  /** Preserved raw chart XML when parsed from an existing package. */
  rawChartXml?: string
}

export interface PptxGroupElement extends PptxElementBase {
  type: "group"
  /** Child coordinate space extents (OOXML `a:chOff`/`a:chExt`). */
  childBox?: PptxBoxEmu
  children: EditablePptxElement[]
}

export type EditablePptxElement =
  | PptxTextboxElement
  | PptxShapeElement
  | PptxImageElement
  | PptxTableElement
  | PptxChartElement
  | PptxGroupElement

export interface PptxSlideBackground {
  fill: PptxFillStyle
  mediaPath?: string
}

export interface PptxSlideRelationship {
  id: string
  type: string
  target: string
  targetMode?: string
}

export interface EditablePptxSlide {
  /** Durable slide identifier (stable across reorder). */
  id: string
  /** Numeric OOXML `p:sldId/@id` (unique, >= 256). */
  sldId: number
  /** Relationship ID in `ppt/_rels/presentation.xml.rels`. */
  relId: string
  /** Part path in package, e.g. `"ppt/slides/slide1.xml"`. */
  partPath: string
  /** Optional slide layout part path (e.g. `"ppt/slideLayouts/slideLayout1.xml"`). */
  layoutPath?: string
  /** Optional speaker notes part path. */
  notesPath?: string
  /** Editable speaker notes plain text. */
  speakerNotes?: string
  /** Hidden slide flag (`show="0"`). */
  hidden?: boolean
  /** Background definition. */
  background?: PptxSlideBackground
  /** Ordered elements (bottom z-order to top z-order). */
  elements: EditablePptxElement[]
  /** Parsed slide relationships. */
  relationships: PptxSlideRelationship[]
  /** Original slide XML string when parsed from an existing `.pptx`. */
  originalXml?: string
  /** Original slide XML bytes when parsed from an existing `.pptx`. */
  originalBytes?: Uint8Array
  /** Verbatim `<p:timing>...</p:timing>` block preserved from original slide XML. */
  rawTimingXml?: string
  /** Verbatim `<p:transition>...</p:transition>` block preserved from original slide XML. */
  rawTransitionXml?: string
  /** Verbatim `<p:clrMapOvr>...</p:clrMapOvr>` block preserved from original slide XML. */
  rawColorMapOverrideXml?: string
  /** Slide-level dirty flags for byte-preserving export. */
  dirty?: boolean
  dirtyBackground?: boolean
  dirtyNotes?: boolean
  /** True when the slide was newly created (no original XML to preserve). */
  isNew?: boolean
}

export interface PptxThemeColors {
  dark1: string
  light1: string
  dark2: string
  light2: string
  accent1: string
  accent2: string
  accent3: string
  accent4: string
  accent5: string
  accent6: string
  hyperlink: string
  followedHyperlink: string
}

export interface PptxTheme {
  name: string
  colors: PptxThemeColors
  majorFont: string
  minorFont: string
}

export interface PptxArchiveSnapshot {
  /** Original ZIP entries keyed by normalized path, unmodified Uint8Array bytes. */
  readonly entries: ReadonlyMap<string, Uint8Array>
  /** Original entry ordering so byte-preserving export stays predictable. */
  readonly entryOrder: readonly string[]
  /** Original `ppt/presentation.xml` text. */
  readonly presentationXml?: string
  /** Original `ppt/_rels/presentation.xml.rels` text. */
  readonly presentationRelsXml?: string
  /** Original `[Content_Types].xml` text. */
  readonly contentTypesXml?: string
  /** Slide master part paths discovered in the archive. */
  readonly slideMasterPaths: readonly string[]
  /** Slide layout part paths discovered in the archive. */
  readonly slideLayoutPaths: readonly string[]
  /** Theme part paths discovered in the archive. */
  readonly themePaths: readonly string[]
  /** Original slide ID list order (for detecting structural changes). */
  readonly originalSlideIds: readonly string[]
}

export interface EditablePptxDeck {
  /** Deck identifier. */
  id: string
  /** Deck title metadata. */
  title: string
  /** Slide width in EMU. */
  widthEmu: number
  /** Slide height in EMU. */
  heightEmu: number
  /** Active theme palette and typography. */
  theme: PptxTheme
  /** Ordered slides. */
  slides: EditablePptxSlide[]
  /** Embedded media assets keyed by package path (`ppt/media/...`). */
  media: Map<string, Uint8Array>
  /** Monotonic revision counter bumped on every committed mutation. */
  revision: number
  /** Source archive snapshot when parsed from an existing `.pptx`. */
  archive?: PptxArchiveSnapshot
  /** Slide IDs modified since parse or last clean save. */
  dirtySlideIds: Set<string>
  /** Element IDs modified since parse or last clean save. */
  dirtyElementIds: Set<string>
  /** True when presentation-level slide structure (add/delete/reorder) changed. */
  structureDirty?: boolean
  /** True when `deck` originated from `parseEditablePptxDeck`. */
  readonly hasSourceArchive: boolean
  /** Detected source container format (e.g. `"pptx"`, `"dps"`, `"dpt"`, `"ppt"`, `"odp"`). */
  sourceFormat?: string
  /** Standard export target format for this session. */
  defaultExportFormat?: "pptx"
  /** True when loaded from a non-OOXML legacy/ODF format converted into editable PPTX AST. */
  isConvertedFromLegacy?: boolean
}

export interface PptxElementLookupResult {
  slide: EditablePptxSlide
  slideIndex: number
  element: EditablePptxElement
  /** Ancestor group chain, outermost first. */
  ancestors: PptxGroupElement[]
  /** Parent container array containing `element`. */
  siblings: EditablePptxElement[]
  indexInSiblings: number
}

/** Extract plain text from paragraph list. */
export function paragraphsToText(paragraphs: readonly PptxTextParagraph[] | undefined): string {
  if (!paragraphs || paragraphs.length === 0) return ""
  return paragraphs.map((p) => p.runs.map((r) => r.text).join("")).join("\n")
}

/** Create paragraph list from plain text, preserving default run style if provided. */
export function textToParagraphs(
  text: string,
  options: {
    align?: PptxTextAlign
    lineSpacing?: number
    spaceBefore?: number
    spaceAfter?: number
    runStyle?: PptxTextRunStyle
    bullet?: boolean | string
  } = {},
): PptxTextParagraph[] {
  const lines = text.replace(/\r\n/gu, "\n").replace(/\r/gu, "\n").split("\n")
  return lines.map((line) => ({
    runs: [{
      text: line,
      ...(options.runStyle ? { style: { ...options.runStyle } } : {}),
    }],
    ...(options.align ? { align: options.align } : {}),
    ...(options.lineSpacing !== undefined ? { lineSpacing: options.lineSpacing } : {}),
    ...(options.spaceBefore !== undefined ? { spaceBefore: options.spaceBefore } : {}),
    ...(options.spaceAfter !== undefined ? { spaceAfter: options.spaceAfter } : {}),
    ...(options.bullet !== undefined ? { bullet: options.bullet } : {}),
  }))
}

/** Extract plain text of any editable element (for search, outline, previews). */
export function getElementPlainText(element: EditablePptxElement): string {
  if (element.type === "textbox" || element.type === "shape") {
    return paragraphsToText(element.paragraphs)
  }
  if (element.type === "table") {
    return element.rows
      .map((row) => row.filter((c) => !c.merged).map((c) => c.text).join("\t"))
      .join("\n")
  }
  if (element.type === "chart") {
    return element.data.title ?? `${element.data.kind} chart`
  }
  if (element.type === "image") {
    return element.altText ?? element.name
  }
  if (element.type === "group") {
    return element.children.map((c) => getElementPlainText(c)).filter(Boolean).join(" ")
  }
  return ""
}

/** Map an editable element and its owning slide 1:1 to a canonical `PptxObjectKey`. */
export function editorElementToObjectKey(
  slide: Pick<EditablePptxSlide, "partPath">,
  element: Pick<EditablePptxElement, "source" | "shapeId" | "groupPath">,
): string {
  return createPptxObjectKey({
    slidePath: slide.partPath,
    source: element.source,
    shapeId: element.shapeId,
    groupPath: element.groupPath,
  })
}

/** Flatten all elements on a slide (including elements nested inside groups). */
export function flattenSlideElements(slide: EditablePptxSlide): EditablePptxElement[] {
  const result: EditablePptxElement[] = []
  const visit = (list: readonly EditablePptxElement[]): void => {
    for (const el of list) {
      result.push(el)
      if (el.type === "group") visit(el.children)
    }
  }
  visit(slide.elements)
  return result
}

/** Find an element by durable `element.id` across a single slide (recursing into groups). */
export function findElementInSlide(
  slide: EditablePptxSlide,
  slideIndex: number,
  elementId: string,
): PptxElementLookupResult | undefined {
  const search = (
    list: EditablePptxElement[],
    ancestors: PptxGroupElement[],
  ): PptxElementLookupResult | undefined => {
    for (let i = 0; i < list.length; i += 1) {
      const el = list[i]!
      if (el.id === elementId) {
        return {
          slide,
          slideIndex,
          element: el,
          ancestors,
          siblings: list,
          indexInSiblings: i,
        }
      }
      if (el.type === "group") {
        const nested = search(el.children, [...ancestors, el])
        if (nested) return nested
      }
    }
    return undefined
  }
  return search(slide.elements, [])
}

/** Find an element by durable `element.id` anywhere in the deck. */
export function findElementInDeck(
  deck: EditablePptxDeck,
  elementId: string,
): PptxElementLookupResult | undefined {
  for (let i = 0; i < deck.slides.length; i += 1) {
    const found = findElementInSlide(deck.slides[i]!, i, elementId)
    if (found) return found
  }
  return undefined
}

/** Resolve an element on a deck by `PptxObjectKey`. */
export function resolveEditorElementByObjectKey(
  deck: EditablePptxDeck,
  objectKey: string,
): PptxElementLookupResult | undefined {
  for (let i = 0; i < deck.slides.length; i += 1) {
    const slide = deck.slides[i]!
    const search = (
      list: EditablePptxElement[],
      ancestors: PptxGroupElement[],
    ): PptxElementLookupResult | undefined => {
      for (let j = 0; j < list.length; j += 1) {
        const el = list[j]!
        try {
          if (editorElementToObjectKey(slide, el) === objectKey) {
            return {
              slide,
              slideIndex: i,
              element: el,
              ancestors,
              siblings: list,
              indexInSiblings: j,
            }
          }
        } catch {
          // Ignore malformed element keys during scan.
        }
        if (el.type === "group") {
          const nested = search(el.children, [...ancestors, el])
          if (nested) return nested
        }
      }
      return undefined
    }
    const found = search(slide.elements, [])
    if (found) return found
  }
  return undefined
}

/**
 * Resolve an editable slide/element from an `@arcships/office-interaction`
 * `PptxObjectLocator` so preview-mode selections map 1:1 to editor mutations.
 */
export function resolveEditorElementByLocator(
  deck: EditablePptxDeck,
  locator: PptxObjectLocator,
): { slide: EditablePptxSlide; slideIndex: number; element?: EditablePptxElement; lookup?: PptxElementLookupResult } | undefined {
  const slideRef = locator.slide
  let slideIndex = -1
  if (slideRef.slideId) {
    slideIndex = deck.slides.findIndex((s) => s.id === slideRef.slideId || s.partPath === slideRef.slideId)
  }
  if (slideIndex < 0 && slideRef.index >= 0 && slideRef.index < deck.slides.length) {
    slideIndex = slideRef.index
  }
  if (slideIndex < 0) return undefined
  const slide = deck.slides[slideIndex]!

  if (locator.kind === "slide" || locator.kind === "behavior") {
    return { slide, slideIndex }
  }

  const obj = locator.object
  // 1. Exact objectKey match across deck / slide.
  const byKey = resolveEditorElementByObjectKey(deck, obj.objectKey)
  if (byKey) {
    return { slide: byKey.slide, slideIndex: byKey.slideIndex, element: byKey.element, lookup: byKey }
  }

  // 2. Fallback by shapeId + source + groupPath within the resolved slide.
  const matchShape = (
    list: EditablePptxElement[],
    ancestors: PptxGroupElement[],
  ): PptxElementLookupResult | undefined => {
    for (let i = 0; i < list.length; i += 1) {
      const el = list[i]!
      const sameGroup = el.groupPath.length === obj.groupPath.length
        && el.groupPath.every((g, idx) => g === obj.groupPath[idx])
      if (el.shapeId === obj.shapeId && el.source === obj.source && sameGroup) {
        return {
          slide,
          slideIndex,
          element: el,
          ancestors,
          siblings: list,
          indexInSiblings: i,
        }
      }
      if (el.type === "group") {
        const nested = matchShape(el.children, [...ancestors, el])
        if (nested) return nested
      }
    }
    return undefined
  }
  const byShape = matchShape(slide.elements, [])
  if (byShape) {
    return { slide, slideIndex, element: byShape.element, lookup: byShape }
  }
  return undefined
}

/** Deep clone a value containing plain objects, arrays, and Uint8Array buffers. */
export function cloneEditableValue<T>(value: T): T {
  if (value === null || typeof value !== "object") return value
  if (value instanceof Uint8Array) return new Uint8Array(value) as unknown as T
  if (Array.isArray(value)) return value.map((item) => cloneEditableValue(item)) as unknown as T
  const copy: Record<string, unknown> = {}
  for (const [k, v] of Object.entries(value as Record<string, unknown>)) {
    copy[k] = cloneEditableValue(v)
  }
  return copy as T
}

export function cloneEditableElement(element: EditablePptxElement): EditablePptxElement {
  return cloneEditableValue(element)
}

export function cloneEditableSlide(slide: EditablePptxSlide): EditablePptxSlide {
  return cloneEditableValue(slide)
}

/** Compute the highest numeric `shapeId` currently used on a slide. */
export function nextSlideShapeId(slide: EditablePptxSlide): string {
  let maxId = 1
  for (const el of flattenSlideElements(slide)) {
    const num = Number.parseInt(el.shapeId, 10)
    if (Number.isFinite(num) && num > maxId) maxId = num
  }
  return String(maxId + 1)
}

/** Compute the next unused numeric `p:sldId/@id` (>= 256) in a deck. */
export function nextDeckSldId(deck: EditablePptxDeck): number {
  let maxId = 255
  for (const slide of deck.slides) {
    if (slide.sldId > maxId) maxId = slide.sldId
  }
  return maxId + 1
}

/** Compute the next unused slide file path such as `"ppt/slides/slide3.xml"`. */
export function nextDeckSlidePartPath(deck: EditablePptxDeck): string {
  const used = new Set(deck.slides.map((s) => s.partPath))
  if (deck.archive) {
    for (const key of deck.archive.entries.keys()) {
      if (key.startsWith("ppt/slides/slide") && key.endsWith(".xml")) used.add(key)
    }
  }
  let n = 1
  while (used.has(`ppt/slides/slide${n}.xml`)) n += 1
  return `ppt/slides/slide${n}.xml`
}

/** Normalize hex color strings to 6-digit uppercase without leading `#`. */
export function normalizeHexColor(color: string | undefined, fallback = "000000"): string {
  if (!color) return fallback
  const cleaned = color.trim().replace(/^#/u, "").toUpperCase()
  if (/^[0-9A-F]{6}$/u.test(cleaned)) return cleaned
  if (/^[0-9A-F]{3}$/u.test(cleaned)) {
    return `${cleaned[0]}${cleaned[0]}${cleaned[1]}${cleaned[1]}${cleaned[2]}${cleaned[2]}`
  }
  return fallback
}

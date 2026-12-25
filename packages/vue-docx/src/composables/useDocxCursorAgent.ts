import { computed, ref, type ComputedRef, type Ref } from "vue"
import type {
  DocModel,
  DocxEditorController,
  DocxRevisionDisplay,
  DocxTextRange,
  DocxTextRangeLocation,
  ParagraphNode,
  PretextVariableWidthLayout,
} from "@arcships/docx-core"
import {
  DOCX_CLIPBOARD_MIME,
  compareTextRangeBoundaries,
  getParagraphAtLocation,
  paragraphIsList,
  paragraphText,
  resolveCaretRectAtOffset,
  resolveSelectionRects,
  reviewDisplayParagraph,
} from "@arcships/docx-core"
import {
  paragraphDisplayOffsetToSourceOffset,
  paragraphSourceOffsetToDisplayOffset,
  sourceTextRangeToDisplayTextRange,
} from "./editor-selection"
import {
  domPointAtTextOffset,
  type DocxPointerSelectionBounds,
} from "./docx-pointer-selection"

// ── Public types ────────────────────────────────────────────────────

/** Caret geometry in coordinates relative to the editor surface. */
export interface DocxCaretRect {
  x: number
  y: number
  height: number
  width?: number
}

/** Selection highlight rectangle in coordinates relative to the editor surface. */
export interface DocxSelectionRect {
  x: number
  y: number
  width: number
  height: number
  key?: string
}

/** Composition state emitted while a CJK IME session is active. */
export interface DocxCursorCompositionState {
  active: boolean
  text: string
}

/** Options accepted by `useDocxCursorAgent`. */
export interface DocxCursorAgentOptions {
  /** Active editor controller getter. */
  controller: () => DocxEditorController | undefined
  /** Editor surface element used as the origin for `(x, y)` coordinates. */
  surfaceEl?: () => HTMLElement | undefined
  /** Whether editing is enabled (defaults to `true`). */
  editable?: () => boolean
  /** Whether the surface is explicitly read-only (defaults to `false`). */
  readOnly?: () => boolean
  /** Optional explicit caret rectangle override (e.g. from Pretext layout). */
  caretRect?: () => DocxCaretRect | undefined
  /** Optional explicit selection rectangles override. */
  selectionRects?: () => readonly DocxSelectionRect[] | undefined
  /** Active revision display mode (defaults to `"inline"`). */
  revisionDisplay?: () => DocxRevisionDisplay
  /** Whether to add `surfaceEl.scrollLeft`/`scrollTop` to client rects. */
  useScrollOffset?: boolean
  /** Called whenever the computed caret rectangle changes. */
  onCaretChange?: (rect: DocxCaretRect | undefined) => void
  /** Called whenever the computed selection rectangles change. */
  onSelectionRectsChange?: (rects: DocxSelectionRect[]) => void
  /** Called when IME composition starts, updates, or commits. */
  onCompositionChange?: (state: DocxCursorCompositionState) => void
  /** Called when the hidden IME textarea gains or loses focus. */
  onFocusChange?: (focused: boolean) => void
}

/** Return API of `useDocxCursorAgent`. */
export interface DocxCursorAgentApi {
  textareaRef: Ref<HTMLTextAreaElement | undefined>
  caretRect: Ref<DocxCaretRect | undefined>
  selectionRects: Ref<DocxSelectionRect[]>
  isComposing: Ref<boolean>
  compositionText: Ref<string>
  isFocused: Ref<boolean>
  isEditable: ComputedRef<boolean>
  textareaStyle: ComputedRef<Record<string, string>>
  focus: () => void
  blur: () => void
  setCaretRect: (rect: DocxCaretRect | undefined) => void
  setSelectionRects: (rects: DocxSelectionRect[]) => void
  syncFromController: () => void
  handleInput: (event: Event) => void
  handleKeydown: (event: KeyboardEvent) => void
  handleCompositionStart: (event?: CompositionEvent) => void
  handleCompositionUpdate: (event: CompositionEvent) => void
  handleCompositionEnd: (event: CompositionEvent) => void
  handlePaste: (event: ClipboardEvent) => void
  handleCopy: (event: ClipboardEvent) => void
  handleCut: (event: ClipboardEvent) => void
  handleFocus: () => void
  handleBlur: () => void
}

// ── Pretext geometry adapters ───────────────────────────────────────

/**
 * Map a Pretext caret rect into surface-relative `DocxCaretRect` coordinates.
 */
export function resolveDocxCaretRectFromPretext(
  layout: PretextVariableWidthLayout,
  offset: number,
  origin: { x: number; y: number } = { x: 0, y: 0 },
): DocxCaretRect | undefined {
  const rect = resolveCaretRectAtOffset(layout, offset)
  if (!rect) return undefined
  return {
    x: origin.x + rect.left,
    y: origin.y + rect.top,
    height: Math.max(1, rect.height),
    width: rect.width,
  }
}

/**
 * Map Pretext multi-line selection rects into surface-relative rectangles.
 */
export function resolveDocxSelectionRectsFromPretext(
  layout: PretextVariableWidthLayout,
  startOffset: number,
  endOffset: number,
  origin: { x: number; y: number } = { x: 0, y: 0 },
): DocxSelectionRect[] {
  return resolveSelectionRects(layout, startOffset, endOffset).map((rect, index) => ({
    x: origin.x + rect.left,
    y: origin.y + rect.top,
    width: Math.max(1, rect.width),
    height: Math.max(1, rect.height),
    key: `pretext-${index}`,
  }))
}

// ── DOM offset & rect helpers ───────────────────────────────────────

function queryHostForLocation(
  root: HTMLElement,
  location: DocxTextRangeLocation,
): HTMLElement | undefined {
  if (typeof root.querySelector !== "function") return undefined
  if (location.kind === "paragraph") {
    return (
      root.querySelector<HTMLElement>(
        `[data-docx-paragraph-host='true'][data-docx-paragraph-node-index='${location.nodeIndex}']`,
      ) ?? undefined
    )
  }
  return (
    root.querySelector<HTMLElement>(
      `[data-docx-table-cell-paragraph-host='true']` +
        `[data-docx-table-index='${location.tableIndex}']` +
        `[data-docx-table-row-index='${location.rowIndex}']` +
        `[data-docx-table-cell-index='${location.cellIndex}']` +
        `[data-docx-paragraph-index='${location.paragraphIndex}']`,
    ) ?? undefined
  )
}

function isIgnoredOverlayElement(element: Element | null | undefined): boolean {
  if (!element?.classList) return false
  return (
    element.classList.contains("docx-paragraph-mirror") ||
    element.classList.contains("docx-cursor-agent__input") ||
    Boolean(element.closest?.(".docx-cursor-agent"))
  )
}

function domPointInsideSpan(
  span: Element,
  localOffset: number,
): DocxPointerSelectionBounds | undefined {
  const doc = span.ownerDocument
  const walker = doc?.createTreeWalker?.(span, 4 /* SHOW_TEXT */)
  if (!walker) {
    const first = span.firstChild
    return first ? { node: first, offset: Math.max(0, Math.min(localOffset, (first.textContent ?? "").length)) } : undefined
  }
  let remaining = Math.max(0, Math.round(localOffset))
  let lastText: Node | undefined
  let node: Node | null = walker.currentNode
  while ((node = walker.nextNode())) {
    if (isIgnoredOverlayElement(node.parentElement)) continue
    lastText = node
    const length = (node.textContent ?? "").length
    if (remaining <= length) {
      return { node, offset: remaining }
    }
    remaining -= length
  }
  if (lastText) {
    return { node: lastText, offset: (lastText.textContent ?? "").length }
  }
  return { node: span, offset: 0 }
}

/**
 * Resolve a character offset inside a paragraph or table-cell host to a DOM
 * boundary, preferring `[data-docx-text-start]`/`[data-docx-text-end]` spans
 * emitted by `renderParagraphRuns`.
 */
export function resolveDocxDomPointForOffset(
  host: HTMLElement,
  offset: number,
  edge: "start" | "end" = "end",
): DocxPointerSelectionBounds | undefined {
  const safeOffset = Math.max(0, Math.round(offset))
  const spans = typeof host.querySelectorAll === "function"
    ? Array.from(host.querySelectorAll("[data-docx-text-start][data-docx-text-end]"))
    : []

  if (spans.length > 0) {
    let bestSpan: Element | undefined
    let bestStart = 0
    let lastSpan: Element | undefined
    let lastEnd = -1

    for (const span of spans) {
      if (isIgnoredOverlayElement(span)) continue
      const rawStart = Number(span.getAttribute("data-docx-text-start"))
      const rawEnd = Number(span.getAttribute("data-docx-text-end"))
      if (!Number.isFinite(rawStart) || !Number.isFinite(rawEnd)) continue
      if (rawEnd >= lastEnd) {
        lastSpan = span
        lastEnd = rawEnd
      }
      if (safeOffset < rawStart || safeOffset > rawEnd) continue
      if (edge === "start" && safeOffset === rawEnd && rawEnd > rawStart) {
        // Keep searching so the boundary snaps to the start of the next run.
        bestSpan = span
        bestStart = rawStart
        continue
      }
      bestSpan = span
      bestStart = rawStart
      if (edge === "end" || safeOffset < rawEnd) break
    }

    if (bestSpan) {
      const point = domPointInsideSpan(bestSpan, safeOffset - bestStart)
      if (point) return point
    }
    if (lastSpan && safeOffset >= lastEnd && lastEnd >= 0) {
      const spanStart = Number(lastSpan.getAttribute("data-docx-text-start")) || 0
      const point = domPointInsideSpan(lastSpan, Math.max(0, lastEnd - spanStart))
      if (point) return point
    }
  }

  return domPointAtTextOffset(host, safeOffset)
}

function surfaceOriginOffset(
  root: HTMLElement,
  useScrollOffset: boolean,
): { left: number; top: number; scrollLeft: number; scrollTop: number } {
  const rect = typeof root.getBoundingClientRect === "function"
    ? root.getBoundingClientRect()
    : { left: 0, top: 0 }
  return {
    left: rect.left ?? 0,
    top: rect.top ?? 0,
    scrollLeft: useScrollOffset ? root.scrollLeft ?? 0 : 0,
    scrollTop: useScrollOffset ? root.scrollTop ?? 0 : 0,
  }
}

function normalizeDisplayRange(
  range: DocxTextRange,
  model?: DocModel,
  revisionDisplay: DocxRevisionDisplay = "inline",
): DocxTextRange {
  const mapped = model
    ? sourceTextRangeToDisplayTextRange(model, revisionDisplay, range)
    : range
  if (compareTextRangeBoundaries(mapped.start, mapped.end) <= 0) {
    return mapped
  }
  return { start: mapped.end, end: mapped.start }
}

function collectRangeHosts(
  root: HTMLElement,
  startLocation: DocxTextRangeLocation,
  endLocation: DocxTextRangeLocation,
): Array<{ host: HTMLElement; location: DocxTextRangeLocation }> {
  const sameLocation =
    startLocation.kind === endLocation.kind &&
    (startLocation.kind === "paragraph"
      ? startLocation.nodeIndex === (endLocation as { nodeIndex: number }).nodeIndex
      : startLocation.tableIndex === (endLocation as { tableIndex: number }).tableIndex &&
        startLocation.rowIndex === (endLocation as { rowIndex: number }).rowIndex &&
        startLocation.cellIndex === (endLocation as { cellIndex: number }).cellIndex &&
        startLocation.paragraphIndex === (endLocation as { paragraphIndex: number }).paragraphIndex)

  if (sameLocation) {
    const host = queryHostForLocation(root, startLocation)
    return host ? [{ host, location: startLocation }] : []
  }

  if (startLocation.kind === "paragraph" && endLocation.kind === "paragraph") {
    const hosts: Array<{ host: HTMLElement; location: DocxTextRangeLocation }> = []
    for (let index = startLocation.nodeIndex; index <= endLocation.nodeIndex; index += 1) {
      const location: DocxTextRangeLocation = { kind: "paragraph", nodeIndex: index }
      const host = queryHostForLocation(root, location)
      if (host) hosts.push({ host, location })
    }
    return hosts
  }

  const startHost = queryHostForLocation(root, startLocation)
  const endHost = queryHostForLocation(root, endLocation)
  const result: Array<{ host: HTMLElement; location: DocxTextRangeLocation }> = []
  if (startHost) result.push({ host: startHost, location: startLocation })
  if (endHost && endHost !== startHost) result.push({ host: endHost, location: endLocation })
  return result
}

function hostDisplayTextLength(
  host: HTMLElement,
  location: DocxTextRangeLocation,
  model?: DocModel,
  revisionDisplay: DocxRevisionDisplay = "inline",
): number {
  if (model) {
    const { paragraph } = getParagraphAtLocation(model, location)
    if (paragraph) {
      return paragraphText(reviewDisplayParagraph(paragraph, revisionDisplay)).length
    }
  }
  const spans = typeof host.querySelectorAll === "function"
    ? Array.from(host.querySelectorAll("[data-docx-text-end]"))
    : []
  let maxEnd = 0
  for (const span of spans) {
    if (isIgnoredOverlayElement(span)) continue
    const rawEnd = Number(span.getAttribute("data-docx-text-end"))
    if (Number.isFinite(rawEnd) && rawEnd > maxEnd) maxEnd = rawEnd
  }
  if (maxEnd > 0) return maxEnd
  return (host.textContent ?? "").length
}

/**
 * Compute multi-line selection highlight rectangles relative to `root` using
 * `[data-docx-text-start]`/`[data-docx-text-end]` character-offset spans with
 * a text-node fallback.
 */
export function resolveDocxSelectionRectsFromDom(
  root: HTMLElement,
  range: DocxTextRange,
  model?: DocModel,
  revisionDisplay: DocxRevisionDisplay = "inline",
  options: { useScrollOffset?: boolean } = {},
): DocxSelectionRect[] {
  const doc = root.ownerDocument
  if (!doc || typeof doc.createRange !== "function") return []

  const normalized = normalizeDisplayRange(range, model, revisionDisplay)
  if (compareTextRangeBoundaries(normalized.start, normalized.end) === 0) {
    return []
  }

  const origin = surfaceOriginOffset(root, options.useScrollOffset ?? true)
  const hosts = collectRangeHosts(root, normalized.start.location, normalized.end.location)
  const rects: DocxSelectionRect[] = []

  hosts.forEach((entry, hostIndex) => {
    const isFirst = hostIndex === 0
    const isLast = hostIndex === hosts.length - 1
    const startOffset = isFirst ? normalized.start.offset : 0
    const endOffset = isLast
      ? normalized.end.offset
      : hostDisplayTextLength(entry.host, entry.location, model, revisionDisplay)
    if (endOffset <= startOffset) return

    const startPoint = resolveDocxDomPointForOffset(entry.host, startOffset, "start")
    const endPoint = resolveDocxDomPointForOffset(entry.host, endOffset, "end")
    if (!startPoint || !endPoint) return

    const domRange = doc.createRange()
    try {
      domRange.setStart(startPoint.node, startPoint.offset)
      domRange.setEnd(endPoint.node, endPoint.offset)
    } catch {
      return
    }

    const clientRects = typeof domRange.getClientRects === "function"
      ? Array.from(domRange.getClientRects())
      : []

    clientRects.forEach((rect, rectIndex) => {
      if (!Number.isFinite(rect.width) || !Number.isFinite(rect.height)) return
      if (rect.width <= 0 || rect.height <= 0) return
      rects.push({
        x: rect.left - origin.left + origin.scrollLeft,
        y: rect.top - origin.top + origin.scrollTop,
        width: rect.width,
        height: rect.height,
        key: `sel-${hostIndex}-${rectIndex}`,
      })
    })
  })

  return rects
}

/**
 * Compute the active caret `(x, y, height)` rectangle relative to `root` from
 * the collapsed focus boundary of `range`.
 */
export function resolveDocxCaretRectFromDom(
  root: HTMLElement,
  range: DocxTextRange,
  model?: DocModel,
  revisionDisplay: DocxRevisionDisplay = "inline",
  options: { useScrollOffset?: boolean } = {},
): DocxCaretRect | undefined {
  const doc = root.ownerDocument
  if (!doc || typeof doc.createRange !== "function") return undefined

  const mapped = model
    ? sourceTextRangeToDisplayTextRange(model, revisionDisplay, range)
    : range
  const target = mapped.end
  const host = queryHostForLocation(root, target.location)
  if (!host) return undefined

  const origin = surfaceOriginOffset(root, options.useScrollOffset ?? true)
  const point = resolveDocxDomPointForOffset(host, target.offset, "end")
  if (!point) return undefined

  const domRange = doc.createRange()
  try {
    domRange.setStart(point.node, point.offset)
    domRange.setEnd(point.node, point.offset)
  } catch {
    return undefined
  }

  const clientRects = typeof domRange.getClientRects === "function"
    ? Array.from(domRange.getClientRects())
    : []
  const rect =
    clientRects.find((item) => item.height > 0) ??
    (typeof domRange.getBoundingClientRect === "function"
      ? domRange.getBoundingClientRect()
      : undefined)

  if (rect && Number.isFinite(rect.left) && Number.isFinite(rect.top) && rect.height > 0) {
    return {
      x: rect.left - origin.left + origin.scrollLeft,
      y: rect.top - origin.top + origin.scrollTop,
      height: Math.max(1, rect.height),
    }
  }

  // Empty paragraph fallback: anchor at the paragraph box origin.
  const hostRect = typeof host.getBoundingClientRect === "function"
    ? host.getBoundingClientRect()
    : undefined
  if (!hostRect || hostRect.height <= 0) return undefined
  return {
    x: hostRect.left - origin.left + origin.scrollLeft,
    y: hostRect.top - origin.top + origin.scrollTop,
    height: Math.max(1, hostRect.height),
  }
}

// ── UTF-16 character stepping helpers ───────────────────────────────

function prevCharBoundary(text: string, offset: number): number {
  const safe = Math.max(0, Math.min(offset, text.length))
  if (safe === 0) return 0
  if (safe >= 2) {
    const low = text.charCodeAt(safe - 1)
    const high = text.charCodeAt(safe - 2)
    if (low >= 0xdc00 && low <= 0xdfff && high >= 0xd800 && high <= 0xdbff) {
      return safe - 2
    }
  }
  return safe - 1
}

function nextCharBoundary(text: string, offset: number): number {
  const safe = Math.max(0, Math.min(offset, text.length))
  if (safe >= text.length) return text.length
  if (safe + 1 < text.length) {
    const high = text.charCodeAt(safe)
    const low = text.charCodeAt(safe + 1)
    if (high >= 0xd800 && high <= 0xdbff && low >= 0xdc00 && low <= 0xdfff) {
      return safe + 2
    }
  }
  return safe + 1
}

function findAdjacentParagraphNodeIndex(
  model: DocModel,
  fromIndex: number,
  direction: -1 | 1,
): number | undefined {
  let index = fromIndex + direction
  while (index >= 0 && index < model.nodes.length) {
    if (model.nodes[index]?.type === "paragraph") return index
    index += direction
  }
  return undefined
}

function firstAndLastBodyParagraphRange(
  model: DocModel,
): DocxTextRange | undefined {
  let firstIndex: number | undefined
  let lastIndex: number | undefined
  for (let i = 0; i < model.nodes.length; i += 1) {
    if (model.nodes[i]?.type !== "paragraph") continue
    if (firstIndex === undefined) firstIndex = i
    lastIndex = i
  }
  if (firstIndex === undefined || lastIndex === undefined) return undefined
  const lastParagraph = model.nodes[lastIndex] as ParagraphNode
  return {
    start: { location: { kind: "paragraph", nodeIndex: firstIndex }, offset: 0 },
    end: {
      location: { kind: "paragraph", nodeIndex: lastIndex },
      offset: paragraphText(lastParagraph).length,
    },
  }
}

function collapsedRange(
  location: DocxTextRangeLocation,
  offset: number,
): DocxTextRange {
  return {
    start: { location, offset },
    end: { location, offset },
  }
}

function cloneBoundary(boundary: DocxTextRange["start"]): DocxTextRange["start"] {
  const loc = boundary.location
  return {
    location:
      loc.kind === "paragraph"
        ? { kind: "paragraph", nodeIndex: loc.nodeIndex }
        : {
            kind: "table-cell",
            tableIndex: loc.tableIndex,
            rowIndex: loc.rowIndex,
            cellIndex: loc.cellIndex,
            paragraphIndex: loc.paragraphIndex,
          },
    offset: boundary.offset,
  }
}

function orderedRange(
  anchor: DocxTextRange["start"],
  focus: DocxTextRange["start"],
): DocxTextRange {
  return compareTextRangeBoundaries(anchor, focus) <= 0
    ? { start: cloneBoundary(anchor), end: cloneBoundary(focus) }
    : { start: cloneBoundary(focus), end: cloneBoundary(anchor) }
}

// ── Main composable ─────────────────────────────────────────────────

/**
 * Headless controller for the Monaco / canvas-editor style 1×1px hidden IME
 * `<textarea>` that follows the active caret's `(x, y)` coordinates on the
 * DOCX editor surface.
 */
export function useDocxCursorAgent(
  options: DocxCursorAgentOptions,
): DocxCursorAgentApi {
  const textareaRef = ref<HTMLTextAreaElement | undefined>()
  const caretRect = ref<DocxCaretRect | undefined>(options.caretRect?.())
  const selectionRects = ref<DocxSelectionRect[]>(
    options.selectionRects?.() ? [...options.selectionRects()!] : [],
  )
  const isComposing = ref(false)
  const compositionText = ref("")
  const isFocused = ref(false)

  let compositionRange: DocxTextRange | undefined
  let selectionAnchor: DocxTextRange["start"] | undefined

  const isEditable = computed(() => {
    const editable = options.editable ? options.editable() : true
    const readOnly = options.readOnly ? options.readOnly() : false
    const controller = options.controller()
    const viewOnly = Boolean(controller?.viewOnlyReason)
    return editable && !readOnly && !viewOnly
  })

  const textareaStyle = computed<Record<string, string>>(() => {
    const rect = caretRect.value
    const x = rect && Number.isFinite(rect.x) ? Math.round(rect.x) : 0
    const y = rect && Number.isFinite(rect.y) ? Math.round(rect.y) : 0
    return {
      position: "absolute",
      left: `${x}px`,
      top: `${y}px`,
      width: "1px",
      height: "1px",
      padding: "0",
      margin: "0",
      border: "0",
      outline: "none",
      resize: "none",
      overflow: "hidden",
      opacity: "0",
      background: "transparent",
      color: "transparent",
      caretColor: "transparent",
      pointerEvents: "none",
      whiteSpace: "pre",
      zIndex: "2",
    }
  })

  function effectiveRevisionDisplay(): DocxRevisionDisplay {
    return options.revisionDisplay?.() ?? "inline"
  }

  function setCaretRect(rect: DocxCaretRect | undefined): void {
    caretRect.value = rect
    options.onCaretChange?.(rect)
  }

  function setSelectionRects(rects: DocxSelectionRect[]): void {
    selectionRects.value = rects
    options.onSelectionRectsChange?.(rects)
  }

  function activeRangeOrFallback(
    controller: DocxEditorController,
  ): DocxTextRange | undefined {
    if (controller.activeTextRange) return controller.activeTextRange
    const sel = controller.selection
    if (sel.kind === "paragraph") {
      const node = controller.model.nodes[sel.nodeIndex]
      if (node?.type === "paragraph") {
        return collapsedRange(
          { kind: "paragraph", nodeIndex: sel.nodeIndex },
          paragraphText(node).length,
        )
      }
    } else if (sel.kind === "table-cell") {
      const location: DocxTextRangeLocation = {
        kind: "table-cell",
        tableIndex: sel.tableIndex,
        rowIndex: sel.rowIndex,
        cellIndex: sel.cellIndex,
        paragraphIndex: 0,
      }
      const { paragraph } = getParagraphAtLocation(controller.model, location)
      if (paragraph) {
        return collapsedRange(location, paragraphText(paragraph).length)
      }
    }
    return undefined
  }

  function syncFromController(): void {
    const explicitCaret = options.caretRect?.()
    const explicitRects = options.selectionRects?.()
    if (explicitCaret !== undefined) {
      setCaretRect(explicitCaret)
    }
    if (explicitRects !== undefined) {
      setSelectionRects([...explicitRects])
    }

    const controller = options.controller()
    const root = options.surfaceEl?.()
    if (!controller || !root) return
    const range = activeRangeOrFallback(controller)
    if (!range) {
      if (explicitCaret === undefined) setCaretRect(undefined)
      if (explicitRects === undefined) setSelectionRects([])
      return
    }
    const revisionDisplay = effectiveRevisionDisplay()
    const rectOpts = { useScrollOffset: options.useScrollOffset ?? true }
    if (explicitCaret === undefined) {
      const nextCaret = resolveDocxCaretRectFromDom(
        root,
        range,
        controller.model,
        revisionDisplay,
        rectOpts,
      )
      setCaretRect(nextCaret)
    }
    if (explicitRects === undefined) {
      const nextRects = resolveDocxSelectionRectsFromDom(
        root,
        range,
        controller.model,
        revisionDisplay,
        rectOpts,
      )
      setSelectionRects(nextRects)
    }
  }

  function focus(): void {
    if (!isEditable.value) return
    textareaRef.value?.focus?.({ preventScroll: true })
  }

  function blur(): void {
    textareaRef.value?.blur?.()
  }

  function clearTextareaValue(): void {
    const el = textareaRef.value
    if (el && el.value !== "") {
      el.value = ""
    }
  }

  function commitTextAtRange(
    controller: DocxEditorController,
    rawText: string,
    targetRange?: DocxTextRange,
  ): boolean {
    if (!isEditable.value) return false
    const text = rawText.replace(/\r\n?/g, "\n")
    if (!text) return false
    const range = targetRange ?? activeRangeOrFallback(controller)
    if (!range) return false

    const expanded = compareTextRangeBoundaries(range.start, range.end) < 0
    if (expanded) {
      const nextRange = controller.replaceExpandedSelection(text, range)
      if (nextRange) {
        controller.setActiveTextRange(nextRange, { preservePendingRunStyle: true })
        selectionAnchor = undefined
        syncFromController()
        return true
      }
      return false
    }

    const location = range.start.location
    const { paragraph } = getParagraphAtLocation(controller.model, location)
    if (!paragraph) return false
    const current = paragraphText(paragraph)
    const offset = Math.max(0, Math.min(range.start.offset, current.length))
    const nextText = `${current.slice(0, offset)}${text}${current.slice(offset)}`
    const nextOffset = offset + text.length
    const nextCaret = collapsedRange(location, nextOffset)

    if (location.kind === "paragraph") {
      controller.commitParagraphText(location.nodeIndex, nextText)
      controller.setActiveTextRange(nextCaret, { preservePendingRunStyle: true })
      selectionAnchor = undefined
      syncFromController()
      return true
    }

    if (location.paragraphIndex === 0) {
      controller.commitTableCellText(
        location.tableIndex,
        location.rowIndex,
        location.cellIndex,
        nextText,
      )
      controller.setActiveTextRange(nextCaret, { preservePendingRunStyle: true })
      selectionAnchor = undefined
      syncFromController()
      return true
    }

    void controller.pasteClipboardData({ text }).then(() => {
      syncFromController()
    })
    return true
  }

  function deleteCharacterRange(
    controller: DocxEditorController,
    range: DocxTextRange,
  ): boolean {
    if (!isEditable.value) return false
    const nextRange = controller.deleteExpandedSelection(range)
    if (nextRange) {
      controller.setActiveTextRange(nextRange)
      selectionAnchor = undefined
      syncFromController()
      return true
    }
    return false
  }

  function handleBackspaceOrDelete(
    controller: DocxEditorController,
    direction: "backward" | "forward",
  ): boolean {
    if (!isEditable.value) return false
    const range = activeRangeOrFallback(controller)
    if (!range) return false

    if (compareTextRangeBoundaries(range.start, range.end) < 0) {
      return deleteCharacterRange(controller, range)
    }

    const location = range.start.location
    const { paragraph } = getParagraphAtLocation(controller.model, location)
    if (!paragraph) return false
    const text = paragraphText(paragraph)
    const offset = Math.max(0, Math.min(range.start.offset, text.length))

    if (direction === "backward") {
      if (offset > 0) {
        const startOffset = prevCharBoundary(text, offset)
        return deleteCharacterRange(controller, {
          start: { location, offset: startOffset },
          end: { location, offset },
        })
      }
      if (location.kind === "paragraph") {
        const prevIndex = findAdjacentParagraphNodeIndex(
          controller.model,
          location.nodeIndex,
          -1,
        )
        if (prevIndex === undefined) return false
        const prevNode = controller.model.nodes[prevIndex] as ParagraphNode
        return deleteCharacterRange(controller, {
          start: {
            location: { kind: "paragraph", nodeIndex: prevIndex },
            offset: paragraphText(prevNode).length,
          },
          end: { location, offset: 0 },
        })
      }
      return false
    }

    if (offset < text.length) {
      const endOffset = nextCharBoundary(text, offset)
      return deleteCharacterRange(controller, {
        start: { location, offset },
        end: { location, offset: endOffset },
      })
    }
    if (location.kind === "paragraph") {
      const nextIndex = findAdjacentParagraphNodeIndex(
        controller.model,
        location.nodeIndex,
        1,
      )
      if (nextIndex === undefined) return false
      return deleteCharacterRange(controller, {
        start: { location, offset: text.length },
        end: {
          location: { kind: "paragraph", nodeIndex: nextIndex },
          offset: 0,
        },
      })
    }
    return false
  }

  function moveCaretHorizontal(
    controller: DocxEditorController,
    direction: -1 | 1,
    extend: boolean,
  ): boolean {
    const range = activeRangeOrFallback(controller)
    if (!range) return false

    if (!extend && compareTextRangeBoundaries(range.start, range.end) < 0) {
      const target = direction < 0 ? range.start : range.end
      selectionAnchor = undefined
      controller.setActiveTextRange(collapsedRange(target.location, target.offset))
      syncFromController()
      return true
    }

    const focusBoundary = extend ? range.end : direction < 0 ? range.start : range.end
    const anchorBoundary = extend
      ? (selectionAnchor ?? range.start)
      : undefined
    const location = focusBoundary.location
    const { paragraph } = getParagraphAtLocation(controller.model, location)
    if (!paragraph) return false
    const text = paragraphText(paragraph)
    const offset = Math.max(0, Math.min(focusBoundary.offset, text.length))

    let nextFocus: DocxTextRange["start"] | undefined
    if (direction < 0) {
      if (offset > 0) {
        nextFocus = { location, offset: prevCharBoundary(text, offset) }
      } else if (location.kind === "paragraph") {
        const prevIndex = findAdjacentParagraphNodeIndex(
          controller.model,
          location.nodeIndex,
          -1,
        )
        if (prevIndex !== undefined) {
          const prevNode = controller.model.nodes[prevIndex] as ParagraphNode
          nextFocus = {
            location: { kind: "paragraph", nodeIndex: prevIndex },
            offset: paragraphText(prevNode).length,
          }
        }
      }
    } else if (offset < text.length) {
      nextFocus = { location, offset: nextCharBoundary(text, offset) }
    } else if (location.kind === "paragraph") {
      const nextIndex = findAdjacentParagraphNodeIndex(
        controller.model,
        location.nodeIndex,
        1,
      )
      if (nextIndex !== undefined) {
        nextFocus = {
          location: { kind: "paragraph", nodeIndex: nextIndex },
          offset: 0,
        }
      }
    }

    if (!nextFocus) return false
    if (extend && anchorBoundary) {
      selectionAnchor = anchorBoundary
      controller.setActiveTextRange(orderedRange(anchorBoundary, nextFocus))
    } else {
      selectionAnchor = undefined
      controller.setActiveTextRange(collapsedRange(nextFocus.location, nextFocus.offset))
    }
    syncFromController()
    return true
  }

  function moveCaretVertical(
    controller: DocxEditorController,
    direction: -1 | 1,
    extend: boolean,
  ): boolean {
    const range = activeRangeOrFallback(controller)
    if (!range) return false

    const focusBoundary = extend ? range.end : direction < 0 ? range.start : range.end
    const anchorBoundary = extend
      ? (selectionAnchor ?? range.start)
      : undefined
    const location = focusBoundary.location
    if (location.kind !== "paragraph") return false

    const nextIndex = findAdjacentParagraphNodeIndex(
      controller.model,
      location.nodeIndex,
      direction,
    )
    if (nextIndex === undefined) return false

    const nextNode = controller.model.nodes[nextIndex] as ParagraphNode
    const nextLength = paragraphText(nextNode).length
    const nextFocus: DocxTextRange["start"] = {
      location: { kind: "paragraph", nodeIndex: nextIndex },
      offset: Math.max(0, Math.min(focusBoundary.offset, nextLength)),
    }

    if (extend && anchorBoundary) {
      selectionAnchor = anchorBoundary
      controller.setActiveTextRange(orderedRange(anchorBoundary, nextFocus))
    } else {
      selectionAnchor = undefined
      controller.setActiveTextRange(collapsedRange(nextFocus.location, nextFocus.offset))
    }
    syncFromController()
    return true
  }

  function moveCaretLineEdge(
    controller: DocxEditorController,
    edge: "home" | "end",
    extend: boolean,
  ): boolean {
    const range = activeRangeOrFallback(controller)
    if (!range) return false

    const focusBoundary = extend ? range.end : edge === "home" ? range.start : range.end
    const anchorBoundary = extend
      ? (selectionAnchor ?? range.start)
      : undefined
    const location = focusBoundary.location
    const { paragraph } = getParagraphAtLocation(controller.model, location)
    if (!paragraph) return false
    const nextOffset = edge === "home" ? 0 : paragraphText(paragraph).length
    const nextFocus: DocxTextRange["start"] = { location, offset: nextOffset }

    if (extend && anchorBoundary) {
      selectionAnchor = anchorBoundary
      controller.setActiveTextRange(orderedRange(anchorBoundary, nextFocus))
    } else {
      selectionAnchor = undefined
      controller.setActiveTextRange(collapsedRange(nextFocus.location, nextFocus.offset))
    }
    syncFromController()
    return true
  }

  // ── DOM event handlers ────────────────────────────────────────────

  function handleCompositionStart(_event?: CompositionEvent): void {
    isComposing.value = true
    compositionText.value = ""
    const controller = options.controller()
    if (controller) {
      compositionRange = activeRangeOrFallback(controller)
      controller.beginSelectionSession("composition")
    }
    options.onCompositionChange?.({ active: true, text: "" })
  }

  function handleCompositionUpdate(event: CompositionEvent): void {
    const next = event.data ?? textareaRef.value?.value ?? ""
    compositionText.value = next
    options.onCompositionChange?.({ active: true, text: next })
  }

  function handleCompositionEnd(event: CompositionEvent): void {
    const controller = options.controller()
    const committed = event.data ?? textareaRef.value?.value ?? compositionText.value
    const targetRange = compositionRange
    isComposing.value = false
    compositionText.value = ""
    compositionRange = undefined
    clearTextareaValue()

    if (controller) {
      if (isEditable.value && committed) {
        commitTextAtRange(controller, committed, targetRange)
      }
      controller.clearSelectionSession("composition")
    }
    options.onCompositionChange?.({ active: false, text: "" })
  }

  function handleInput(event: Event): void {
    if (!isEditable.value || isComposing.value) return
    const inputEvent = event as InputEvent
    if (inputEvent.isComposing) return
    const controller = options.controller()
    if (!controller) return

    const el = (event.target as HTMLTextAreaElement | null) ?? textareaRef.value
    const text =
      typeof inputEvent.data === "string" && inputEvent.data.length > 0
        ? inputEvent.data
        : el?.value ?? ""

    clearTextareaValue()
    if (el && el !== textareaRef.value) el.value = ""
    if (!text) return
    commitTextAtRange(controller, text)
  }

  function handleKeydown(event: KeyboardEvent): void {
    if (isComposing.value || event.isComposing) return
    const controller = options.controller()
    if (!controller) return

    const mod = event.ctrlKey || event.metaKey
    const key = event.key.toLowerCase()

    // Read-only safe shortcuts: Select All and Copy remain allowed.
    if (mod && key === "a") {
      event.preventDefault()
      const allRange = firstAndLastBodyParagraphRange(controller.model)
      if (allRange) {
        selectionAnchor = cloneBoundary(allRange.start)
        controller.setActiveTextRange(allRange)
        syncFromController()
      }
      return
    }
    if (mod && key === "c") {
      event.preventDefault()
      void controller.copy()
      return
    }

    // Navigation stays available even in read-only mode.
    if (!mod && event.key === "ArrowLeft") {
      event.preventDefault()
      moveCaretHorizontal(controller, -1, event.shiftKey)
      return
    }
    if (!mod && event.key === "ArrowRight") {
      event.preventDefault()
      moveCaretHorizontal(controller, 1, event.shiftKey)
      return
    }
    if (!mod && event.key === "ArrowUp") {
      event.preventDefault()
      moveCaretVertical(controller, -1, event.shiftKey)
      return
    }
    if (!mod && event.key === "ArrowDown") {
      event.preventDefault()
      moveCaretVertical(controller, 1, event.shiftKey)
      return
    }
    if (!mod && event.key === "Home") {
      event.preventDefault()
      moveCaretLineEdge(controller, "home", event.shiftKey)
      return
    }
    if (!mod && event.key === "End") {
      event.preventDefault()
      moveCaretLineEdge(controller, "end", event.shiftKey)
      return
    }

    // Read-only guard: block every mutating command below.
    if (!isEditable.value) {
      if (
        event.key === "Backspace" ||
        event.key === "Delete" ||
        event.key === "Enter" ||
        (mod && (key === "x" || key === "v" || key === "z" || key === "y" || key === "b" || key === "i" || key === "u"))
      ) {
        event.preventDefault()
      }
      return
    }

    if (mod) {
      if (key === "x") {
        event.preventDefault()
        const range = activeRangeOrFallback(controller)
        void controller.copy()
        if (range && compareTextRangeBoundaries(range.start, range.end) < 0) {
          deleteCharacterRange(controller, range)
        }
        return
      }
      if (key === "v") {
        // When a real paste event follows, handlePaste handles it; if triggered
        // programmatically without a ClipboardEvent, fallback via controller.paste().
        return
      }
      if (key === "z" && !event.shiftKey) {
        event.preventDefault()
        controller.undo()
        syncFromController()
        return
      }
      if ((key === "z" && event.shiftKey) || key === "y") {
        event.preventDefault()
        controller.redo()
        syncFromController()
        return
      }
      if (key === "b") {
        event.preventDefault()
        controller.toggleBold()
        return
      }
      if (key === "i") {
        event.preventDefault()
        controller.toggleItalic()
        return
      }
      if (key === "u") {
        event.preventDefault()
        controller.toggleUnderline()
        return
      }
      return
    }

    if (event.key === "Backspace") {
      event.preventDefault()
      handleBackspaceOrDelete(controller, "backward")
      return
    }
    if (event.key === "Delete") {
      event.preventDefault()
      handleBackspaceOrDelete(controller, "forward")
      return
    }

    if (event.key === "Enter") {
      event.preventDefault()
      if (event.shiftKey) {
        commitTextAtRange(controller, "\n")
        return
      }
      const range = activeRangeOrFallback(controller)
      if (!range || range.start.location.kind !== "paragraph") return
      const nodeIndex = range.start.location.nodeIndex
      const node = controller.model.nodes[nodeIndex]
      if (!node || node.type !== "paragraph") return
      const text = paragraphText(node)
      const revisionDisplay = effectiveRevisionDisplay()
      const startOffset =
        range.start.location.kind === "paragraph" &&
        range.start.location.nodeIndex === nodeIndex
          ? paragraphSourceOffsetToDisplayOffset(node, revisionDisplay, range.start.offset)
          : 0
      const endOffset =
        range.end.location.kind === "paragraph" &&
        range.end.location.nodeIndex === nodeIndex
          ? paragraphSourceOffsetToDisplayOffset(node, revisionDisplay, range.end.offset)
          : startOffset
      const displayStart = Math.max(0, Math.min(startOffset, text.length))
      const displayEnd = Math.max(displayStart, Math.min(endOffset, text.length))
      const sourceStart = paragraphDisplayOffsetToSourceOffset(node, revisionDisplay, displayStart)
      const sourceEnd = paragraphDisplayOffsetToSourceOffset(node, revisionDisplay, displayEnd)
      const target = { kind: "paragraph" as const, nodeIndex }
      const result = paragraphIsList(node, text)
        ? controller.insertListItemAfterSelection(text, sourceStart, sourceEnd, target)
        : controller.splitParagraphAtSelection(text, sourceStart, sourceEnd, target)
      if (result) {
        selectionAnchor = undefined
        syncFromController()
      }
      return
    }

    if (event.key === "Tab" && !event.altKey) {
      const range = activeRangeOrFallback(controller)
      if (!range || range.start.location.kind !== "paragraph") return
      const node = controller.model.nodes[range.start.location.nodeIndex]
      if (!node || node.type !== "paragraph") return
      if (!paragraphIsList(node, paragraphText(node))) return
      event.preventDefault()
      controller.adjustSelectedListDepth(event.shiftKey ? -1 : 1)
      syncFromController()
    }
  }

  function handlePaste(event: ClipboardEvent): void {
    if (!isEditable.value) {
      event.preventDefault()
      return
    }
    const controller = options.controller()
    if (!controller) return
    const clipboard = event.clipboardData
    const sources = {
      internal: clipboard?.getData(DOCX_CLIPBOARD_MIME) ?? "",
      html: clipboard?.getData("text/html") ?? "",
      rtf: clipboard?.getData("text/rtf") ?? "",
      text: clipboard?.getData("text/plain") ?? "",
    }
    if (!sources.internal && !sources.html && !sources.rtf && !sources.text) {
      return
    }
    event.preventDefault()
    void controller
      .pasteClipboardData({
        internal: sources.internal || undefined,
        html: sources.html || undefined,
        rtf: sources.rtf || undefined,
        text: sources.text || undefined,
      })
      .then(() => {
        clearTextareaValue()
        syncFromController()
      })
  }

  function handleCopy(event: ClipboardEvent): void {
    const controller = options.controller()
    if (!controller) return
    if (event.clipboardData) {
      event.preventDefault()
      controller.writeSelectionToClipboardData(event.clipboardData)
      return
    }
    void controller.copy()
  }

  function handleCut(event: ClipboardEvent): void {
    if (!isEditable.value) {
      event.preventDefault()
      return
    }
    const controller = options.controller()
    if (!controller) return
    event.preventDefault()
    if (event.clipboardData) {
      controller.writeSelectionToClipboardData(event.clipboardData)
    } else {
      void controller.copy()
    }
    const range = activeRangeOrFallback(controller)
    if (range && compareTextRangeBoundaries(range.start, range.end) < 0) {
      deleteCharacterRange(controller, range)
    }
  }

  function handleFocus(): void {
    isFocused.value = true
    syncFromController()
    options.onFocusChange?.(true)
  }

  function handleBlur(): void {
    isFocused.value = false
    if (isComposing.value) {
      isComposing.value = false
      compositionText.value = ""
      compositionRange = undefined
      options.controller()?.clearSelectionSession("composition")
      options.onCompositionChange?.({ active: false, text: "" })
    }
    options.onFocusChange?.(false)
  }

  return {
    textareaRef,
    caretRect,
    selectionRects,
    isComposing,
    compositionText,
    isFocused,
    isEditable,
    textareaStyle,
    focus,
    blur,
    setCaretRect,
    setSelectionRects,
    syncFromController,
    handleInput,
    handleKeydown,
    handleCompositionStart,
    handleCompositionUpdate,
    handleCompositionEnd,
    handlePaste,
    handleCopy,
    handleCut,
    handleFocus,
    handleBlur,
  }
}

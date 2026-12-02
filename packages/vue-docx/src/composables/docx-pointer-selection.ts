// Pointer drag selection bridge for the contenteditable paragraph hosts.
//
// The editor renders one `contenteditable` host per paragraph, so a browser
// drag that leaves the host it started in normally collapses back onto that
// host. The reference composer selects across paragraphs because its rendered
// text is not editable (see analysis/docx/textarea-architecture.md, Option B).
//
// Until the input surface is reworked, this bridge keeps the pointer drag but
// extends the *native* selection across hosts manually:
//
//   pointerdown in host A -> remember the caret boundary at the press point
//   pointermove over host B -> build a Range(A .. B) and set it on the document
//   pointerup -> hand the range to the controller and suppress the click that
//                would otherwise re-select the paragraph under the pointer
//
// Typing, Enter, undo and IME stay on the per-paragraph contenteditable path.

export interface DocxPointerSelectionBounds {
  node: Node
  offset: number
}

export interface DocxPointerSelectionOptions {
  /** Explicit anchor (host text point), used when the press lands on an overlay. */
  anchorPoint?: DocxPointerSelectionBounds
  /** Element the drag started in (a paragraph host). */
  host: HTMLElement
  /** Container that owns every host taking part in the selection. */
  root: HTMLElement
  /** Event that started the drag; only its coordinates and pointerId are read. */
  event: {
    pointerId?: number
    clientX?: number
    clientY?: number
  }
  /** Called after the native selection was extended, so the host can sync. */
  onExtend?: () => void
  /** Called once when the drag ends, with whether it actually crossed a host. */
  onEnd?: (extended: boolean) => void
}

const HOST_SELECTOR = "[data-docx-paragraph-host='true']"
/** Drags shorter than this never leave the host, so the click is a plain caret. */
const DRAG_THRESHOLD_PX = 4

let clickSuppressed = false

// Diagnostics for the drag bridge. Enabled by setting
// `globalThis.__DOCX_SELECTION_DEBUG = true` before the drag starts; the log is
// read with `globalThis.__docxSelectionLog()`.
const traceEntries: unknown[] = []
function trace(entry: Record<string, unknown>): void {
  if (!(globalThis as { __DOCX_SELECTION_DEBUG?: boolean }).__DOCX_SELECTION_DEBUG) {
    return
  }
  traceEntries.push({ t: Math.round(performance.now()), ...entry })
  if (traceEntries.length > 200) traceEntries.shift()
}
;(globalThis as { __docxSelectionLog?: () => unknown }).__docxSelectionLog =
  () => traceEntries

/**
 * True exactly once after a drag that crossed a paragraph host. The page body
 * consumes it so the click that follows a drag cannot re-select the paragraph.
 */
export function consumeDocxPointerSelectionClick(): boolean {
  const value = clickSuppressed
  clickSuppressed = false
  return value
}

/** Test seam: forget any pending suppression. */
export function resetDocxPointerSelectionState(): void {
  clickSuppressed = false
}

function ownerDocument(host: HTMLElement): Document | undefined {
  return host.ownerDocument ?? (typeof document === "undefined" ? undefined : document)
}

function boundaryAtPoint(
  doc: Document,
  host: HTMLElement,
  x: number,
  y: number
): DocxPointerSelectionBounds | undefined {
  const withCaret = doc as Document & {
    caretRangeFromPoint?: (x: number, y: number) => Range | null
    caretPositionFromPoint?: (
      x: number,
      y: number
    ) => { offsetNode: Node; offset: number } | null
  }
  try {
    const range = withCaret.caretRangeFromPoint?.(x, y)
    if (range) {
      return { node: range.startContainer, offset: range.startOffset }
    }
    const position = withCaret.caretPositionFromPoint?.(x, y)
    if (position?.offsetNode) {
      return { node: position.offsetNode, offset: position.offset }
    }
  } catch {
    // Fall through to the host start.
  }
  const fallback = host.firstChild
  return fallback ? { node: fallback, offset: 0 } : undefined
}

/**
 * Resolve a character offset inside a paragraph host to a DOM point, skipping
 * the mirror overlay (its text is not part of the rendered text nodes).
 */
export function domPointAtTextOffset(
  host: HTMLElement,
  offset: number
): DocxPointerSelectionBounds | undefined {
  const walker = host.ownerDocument?.createTreeWalker?.(host, 4 /* SHOW_TEXT */)
  if (!walker) {
    const first = host.firstChild
    return first ? { node: first, offset: 0 } : undefined
  }
  let remaining = Math.max(0, Math.round(offset))
  let node: Node | null = walker.currentNode
  while ((node = walker.nextNode())) {
    if (node.parentElement?.classList?.contains("docx-paragraph-mirror")) continue
    const length = (node.textContent ?? "").length
    if (remaining <= length) return { node, offset: remaining }
    remaining -= length
  }
  return { node: host, offset: 0 }
}

function hostAtPoint(
  doc: Document,
  root: HTMLElement,
  x: number,
  y: number
): HTMLElement | undefined {
  const hit = doc.elementFromPoint?.(x, y) as HTMLElement | null | undefined
  const host = hit?.closest?.(HOST_SELECTOR)
  return host && root.contains(host) ? (host as HTMLElement) : undefined
}

/**
 * Start a pointer drag selection. Returns a cleanup function that removes the
 * listeners without applying anything (used when the host unmounts mid-drag).
 */
export function beginDocxPointerSelection(
  options: DocxPointerSelectionOptions
): () => void {
  const doc = ownerDocument(options.host)
  const selection = doc?.getSelection?.()
  if (!doc || !selection) {
    return () => {}
  }

  const startX = options.event.clientX ?? 0
  const startY = options.event.clientY ?? 0
  const anchor =
    options.anchorPoint ?? boundaryAtPoint(doc, options.host, startX, startY)
  if (!anchor) {
    return () => {}
  }

  let extended = false
  let finished = false
  let moveCount = 0
  trace({
    phase: "begin",
    anchorNode: anchor.node.nodeName,
    anchorOffset: anchor.offset,
    anchorIsTextarea: (anchor.node as Element)?.classList?.contains?.("docx-paragraph-mirror") ?? false,
    active: doc.activeElement?.tagName ?? null,
  })

  const applyRange = (bounds: DocxPointerSelectionBounds): boolean => {
    const range = doc.createRange()
    try {
      range.setStart(anchor.node, anchor.offset)
      range.setEnd(bounds.node, bounds.offset)
    } catch (error) {
      trace({ phase: "applyRange", ok: false, error: String(error).slice(0, 80) })
      return false
    }
    selection.removeAllRanges()
    selection.addRange(range)
    const after = doc.getSelection?.()
    trace({
      phase: "applyRange",
      ok: true,
      rangeCount: after?.rangeCount ?? -1,
      anchorNode: after?.anchorNode?.nodeName ?? null,
      anchorText: (after?.anchorNode as Text | undefined)?.data?.slice?.(0, 12) ?? null,
      focusNode: after?.focusNode?.nodeName ?? null,
      rects: after?.rangeCount ? after.getRangeAt(0).getClientRects().length : 0,
      active: doc.activeElement?.tagName ?? null,
    })
    options.onExtend?.()
    return true
  }

  const move = (event: PointerEvent): void => {
    if (
      options.event.pointerId !== undefined &&
      event.pointerId !== options.event.pointerId
    ) {
      return
    }
    if (
      !extended &&
      Math.hypot(event.clientX - startX, event.clientY - startY) <
        DRAG_THRESHOLD_PX
    ) {
      return
    }
    moveCount += 1
    const target = hostAtPoint(doc, options.root, event.clientX, event.clientY)
    const hit = doc.elementFromPoint?.(event.clientX, event.clientY) as HTMLElement | null
    trace({
      phase: "move",
      n: moveCount,
      x: Math.round(event.clientX),
      y: Math.round(event.clientY),
      hitTag: hit?.tagName ?? null,
      hitClass: (hit as HTMLElement | null)?.className ?? null,
      targetHost: target?.getAttribute("data-docx-paragraph-node-index") ?? null,
    })
    if (!target || target === options.host) {
      return
    }
    const bounds = boundaryAtPoint(
      doc,
      target,
      event.clientX,
      event.clientY
    )
    if (!bounds) {
      return
    }
    extended = applyRange(bounds)
  }

  const finish = (): void => {
    if (finished) return
    finished = true
    window.removeEventListener("pointermove", move, true)
    window.removeEventListener("pointerup", up, true)
    window.removeEventListener("pointercancel", cancel, true)
    if (extended) {
      // The click that follows pointerup must not collapse the new range.
      clickSuppressed = true
    }
    options.onEnd?.(extended)
  }

  const up = (): void => finish()
  const cancel = (): void => {
    finished = true
    window.removeEventListener("pointermove", move, true)
    window.removeEventListener("pointerup", up, true)
    window.removeEventListener("pointercancel", cancel, true)
    options.onEnd?.(false)
  }

  window.addEventListener("pointermove", move, { capture: true, passive: true })
  window.addEventListener("pointerup", up, true)
  window.addEventListener("pointercancel", cancel, true)
  return cancel
}

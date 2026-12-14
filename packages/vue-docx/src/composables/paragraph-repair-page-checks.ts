interface ParagraphRepairPageBounds {
  readonly bodyTop: number
  readonly paperBottom: number
  readonly paperPaddingBottom: number
  readonly bodyPaddingBottom: number
  readonly footerTop?: number
}

export function resolveParagraphRepairBodyEnd(bounds: ParagraphRepairPageBounds) {
  const { bodyTop, paperBottom, paperPaddingBottom, bodyPaddingBottom, footerTop = paperBottom } = bounds
  if (![bodyTop, paperBottom, paperPaddingBottom, bodyPaddingBottom, footerTop].every(Number.isFinite) ||
    paperPaddingBottom < 0 || bodyPaddingBottom < 0) return null
  const end = Math.min(paperBottom - paperPaddingBottom - bodyPaddingBottom, footerTop) - bodyTop
  return Number.isFinite(end) && end > 0 ? end : null
}

/** Estimates direct-flow child bottoms; does not replace the post-layout check. */
export function projectParagraphRepairBottom(
  bottoms: readonly number[],
  edits: readonly { readonly childIndex: number; readonly delta: number }[],
) {
  if (!bottoms.length) return null
  const deltas = new Map<number, number>()
  for (const { childIndex, delta } of edits) {
    if (!Number.isSafeInteger(childIndex) || childIndex < 0 || childIndex >= bottoms.length ||
      !Number.isFinite(delta) || deltas.has(childIndex)) return null
    deltas.set(childIndex, delta)
  }
  let shift = 0
  let bottom = -Infinity
  for (let i = 0; i < bottoms.length; i++) {
    shift += deltas.get(i) ?? 0
    const projected = bottoms[i] + shift
    if (!Number.isFinite(projected)) return null
    bottom = Math.max(bottom, projected)
  }
  return bottom
}

/** The caller must pair snapshots of the same unaffected host. */
export function preservesParagraphRepairNeighbor(
  before: { readonly mask: readonly number[]; readonly paperOverflow: number },
  after: { readonly mask: readonly number[]; readonly paperOverflow: number },
) {
  if (!Number.isSafeInteger(before.paperOverflow) || !Number.isSafeInteger(after.paperOverflow) ||
    after.paperOverflow < 0 || before.paperOverflow < after.paperOverflow ||
    before.mask.length !== after.mask.length) return false
  for (let i = 0; i < before.mask.length; i++) {
    const a = before.mask[i], b = after.mask[i]
    if ((a !== 0 && a !== 1 && a !== 2) || (b !== 0 && b !== 1 && b !== 2) || b < a) return false
  }
  return true
}

/** Reads one mounted page from this viewer, never a nested or detached page. */
export function readParagraphRepairPage(root: HTMLElement, pageIndex: number) {
  const view = root.ownerDocument.defaultView
  if (!root.isConnected || !view || !Number.isSafeInteger(pageIndex) || pageIndex < 0) return null
  const owned = (element: HTMLElement) => element.closest(".docx-viewer-root") === root
  const wrappers = Array.from(root.querySelectorAll<HTMLElement>(
    '[data-docx-page-wrapper][data-docx-page-index="' + pageIndex + '"]',
  )).filter(owned)
  if (wrappers.length !== 1) return null
  const [wrapper] = wrappers
  const inPage = (element: HTMLElement) => owned(element) && element.closest("[data-docx-page-wrapper]") === wrapper
  const papers = Array.from(wrapper.querySelectorAll<HTMLElement>("[data-docx-page-surface]")).filter(inPage)
  if (papers.length !== 1) return null
  const [paper] = papers
  const inPaper = (element: HTMLElement) => inPage(element) && element.closest("[data-docx-page-surface]") === paper
  const bodies = Array.from(paper.querySelectorAll<HTMLElement>("[data-docx-page-body]")).filter(inPaper)
  const footers = Array.from(paper.querySelectorAll<HTMLElement>("[data-docx-page-footer]")).filter(inPaper)
  if (bodies.length !== 1 || footers.length > 1) return null
  const [body] = bodies
  const bodyTop = body.getBoundingClientRect().top
  const margin = Number.parseFloat(view.getComputedStyle(paper).paddingBottom)
  const reserve = Number.parseFloat(view.getComputedStyle(body).paddingBottom)
  const end = resolveParagraphRepairBodyEnd({
    bodyTop,
    paperBottom: paper.getBoundingClientRect().bottom,
    paperPaddingBottom: margin,
    bodyPaddingBottom: reserve,
    footerTop: footers[0]?.getBoundingClientRect().top,
  })
  if (end === null) return null
  const children = Array.from(body.children, (element) => ({
    element,
    bottom: element.getBoundingClientRect().bottom - bodyTop,
  }))
  const bottom = projectParagraphRepairBottom(children.map((child) => child.bottom), [])
  if (bottom === null || !Number.isFinite(end - bottom)) return null
  return { wrapper, paper, body, end, margin, reserve, children, remaining: end - bottom }
}

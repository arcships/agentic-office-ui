interface ParagraphSliceMask {
  readonly pageIndex: number
  /** 0: outside; 1: clipped; 2: complete. Indexed by non-whitespace UTF-16 position. */
  readonly mask: readonly number[]
}

/** Checks measured vertical boxes, not glyphs, horizontal visibility, or source text identity. */
export function checkParagraphRepairCoverage(
  count: number,
  pages: readonly number[],
  slices: readonly ParagraphSliceMask[],
) {
  if (!Number.isSafeInteger(count) || count <= 0 || !pages.length || pages.length !== slices.length) return null
  const remaining = new Set(pages)
  if (remaining.size !== pages.length || pages.some((p) => !Number.isSafeInteger(p) || p < 0)) return null
  for (const { pageIndex, mask } of slices) {
    if (!remaining.delete(pageIndex) || mask.length !== count) return null
  }
  const hits = new Uint8Array(count)
  for (const { mask } of slices) {
    for (let i = 0; i < count; i++) {
      const value = mask[i]
      if (value === 2) hits[i] = hits[i] === 0 ? 1 : 2
      else if (value === 1) hits[i] = 2
      else if (value !== 0) return null
    }
  }
  let unique = 0
  for (const hit of hits) if (hit === 1) unique++
  return { count, unique }
}

interface ParagraphCoverageTarget {
  readonly node: number
  readonly text: string
  readonly pages: readonly number[]
}

interface ParagraphCoveragePage {
  readonly pageIndex: number
  readonly masks: readonly { readonly node: number; readonly mask: readonly number[] }[]
}

/** Expected nodes and pages come from the model and plan, never from observed masks. */
export function checkParagraphRepairGroupCoverage(
  targets: readonly ParagraphCoverageTarget[],
  measurements: readonly ParagraphCoveragePage[],
) {
  const expectedPages = new Set(targets.flatMap(({ pages }) => pages))
  const observedPages = new Set(measurements.map(({ pageIndex }) => pageIndex))
  const nodeIds = new Set(targets.map(({ node }) => node))
  const slices = new Map<number, ParagraphSliceMask[]>()
  for (const { pageIndex, masks } of measurements) {
    for (const { node, mask } of masks) {
      if (!nodeIds.has(node)) continue
      const list = slices.get(node) ?? []
      list.push({ pageIndex, mask })
      slices.set(node, list)
    }
  }
  const coverage = targets.map(({ node, text, pages }) => {
    let count = 0
    for (let i = 0; i < text.length; i++) if (text[i].trim()) count++
    const result = checkParagraphRepairCoverage(count, pages, slices.get(node) ?? [])
    return { node, count, unique: result?.unique ?? 0 }
  })
  const complete = targets.length > 0 && nodeIds.size === targets.length &&
    targets.every(({ node }) => Number.isSafeInteger(node) && node >= 0) &&
    observedPages.size === measurements.length && observedPages.size === expectedPages.size &&
    [...expectedPages].every((page) => observedPages.has(page)) &&
    coverage.every(({ count, unique }) => count > 0 && unique === count)
  return { complete, coverage }
}

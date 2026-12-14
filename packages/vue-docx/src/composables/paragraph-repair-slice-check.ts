interface ParagraphLineSnapshot {
  readonly text: string
  readonly charTops: readonly number[]
}

function indexLines(tops: readonly number[]) {
  if (!tops.length) return null
  for (const top of tops) if (!Number.isFinite(top)) return null
  return new Map([...new Set(tops)].sort((a, b) => a - b).map((top, index) => [top, index]))
}

/** Checks that the same positions still occupy the same lines after a crop. */
export function matchesParagraphRepairSlice(
  before: ParagraphLineSnapshot,
  after: ParagraphLineSnapshot & { readonly mask: readonly number[]; readonly paperOverflow: number },
  startLine: number,
  endLine: number,
) {
  if (!Number.isSafeInteger(startLine) || !Number.isSafeInteger(endLine) || startLine < 0 || endLine <= startLine ||
    before.text !== after.text || before.charTops.length !== after.charTops.length ||
    after.charTops.length !== after.mask.length || after.paperOverflow !== 0) return false
  const baseline = indexLines(before.charTops)
  const trial = indexLines(after.charTops)
  if (!baseline || !trial || baseline.size !== trial.size || endLine > baseline.size) return false
  for (let i = 0; i < after.mask.length; i++) {
    const line = baseline.get(before.charTops[i])!
    if (trial.get(after.charTops[i]) !== line || after.mask[i] !== (line >= startLine && line < endLine ? 2 : 0)) return false
  }
  return true
}

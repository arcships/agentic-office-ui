import { projectParagraphRepairBottom } from "./paragraph-repair-page-checks"

interface SliceGeometry {
  readonly nodeIndex: number
  readonly plannedStartLine: number
  readonly startLine: number
  readonly endLine: number
  readonly lineCount: number
  readonly leading: number
  readonly pitch: number
  readonly measuredLineCount: number
  readonly measuredPitch: number
  readonly childIndex: number
  readonly currentHeight: number
  readonly removedMarginTop: number
}

/** A conservative flow estimate; a successful projection still needs a DOM trial. */
export function prepareParagraphRepairWindows(
  bottoms: readonly number[],
  limit: number | null,
  slices: readonly SliceGeometry[],
) {
  const invalid = { failure: "stale", projected: null, windows: [] } as const
  if (!slices.length) return invalid
  const windows = [], edits = []
  for (const s of slices) {
    if (![s.nodeIndex, s.plannedStartLine, s.startLine, s.endLine, s.lineCount, s.leading]
      .every((n) => Number.isSafeInteger(n) && n >= 0) || s.endLine <= s.startLine ||
      s.endLine > s.lineCount || !Number.isSafeInteger(s.startLine + s.leading) || s.measuredLineCount !== s.lineCount ||
      ![s.pitch, s.measuredPitch, s.currentHeight, s.removedMarginTop].every(Number.isFinite) ||
      s.pitch <= 0 || s.measuredPitch <= 0 || Math.abs(s.pitch - s.measuredPitch) > 0.1 || s.currentHeight < 0) return invalid
    const heightPx = s.pitch * (s.endLine - s.startLine)
    const offsetPx = -s.pitch * (s.startLine + s.leading)
    if (!Number.isFinite(heightPx) || heightPx <= 0 || !Number.isFinite(offsetPx)) return invalid
    windows.push({ nodeIndex: s.nodeIndex, plannedStartLine: s.plannedStartLine, heightPx, offsetPx })
    edits.push({ childIndex: s.childIndex, delta: heightPx - s.currentHeight - s.removedMarginTop })
  }
  const projected = projectParagraphRepairBottom(bottoms, edits)
  if (limit === null || !Number.isFinite(limit) || limit <= 0 || projected === null || projected > limit) {
    return { failure: "budget", projected, windows: [] } as const
  }
  return { failure: null, projected, windows }
}

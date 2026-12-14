import { readParagraphRepairCandidate } from "./paragraph-repair-candidate"
import type { runMountedParagraphRepairGroup } from "./paragraph-repair-mounted-group"

type MountedGroup = Parameters<typeof runMountedParagraphRepairGroup>[0]
type ReadBudget = Parameters<typeof readParagraphRepairCandidate>[5]

interface Candidate {
  readonly nodeIndex: number
  readonly text: string
  readonly offsets: readonly number[]
  readonly pages: readonly number[]
  readonly plannedCuts: readonly number[]
}

interface GroupReadBudget extends ReadBudget {
  readonly maxSliceReads: number
  readonly maxTotalCodeUnits: number
}

type AlignCuts = (planned: readonly number[], lineCount: number, leading: number,
  measured: readonly number[]) => readonly number[] | undefined

/** Read all candidates within one budget and return no partial group. */
export async function measureParagraphRepairGroup(
  root: HTMLElement,
  candidates: readonly Candidate[],
  budget: GroupReadBudget,
  alignCuts: AlignCuts,
): Promise<Pick<MountedGroup, "pages" | "expected"> | null> {
  const current = () => root.isConnected && !budget.signal?.aborted && budget.isCurrent()
  const { maxPages, maxCodeUnitsPerPage, maxSliceReads, maxTotalCodeUnits } = budget
  if (!current() || !candidates.length || ![maxPages, maxCodeUnitsPerPage, maxSliceReads, maxTotalCodeUnits]
    .every(limit => Number.isSafeInteger(limit) && limit > 0) || candidates.length > maxSliceReads) return null
  const nodes = new Set<number>(), pageSet = new Set<number>()
  const input: Candidate[] = []
  let remainingReads = maxSliceReads, remainingUnits = maxTotalCodeUnits
  for (const candidate of candidates) {
    const { nodeIndex, pages, offsets, text, plannedCuts } = candidate
    // Charge the worst-case DOM text read, even if a candidate later fails.
    const units = pages.length * maxCodeUnitsPerPage
    if (!Number.isSafeInteger(nodeIndex) || nodeIndex < 0 || nodes.has(nodeIndex) ||
      pages.length < 2 || pages.length > remainingReads || units > remainingUnits ||
      text.length > maxCodeUnitsPerPage || offsets.length > text.length || plannedCuts.length !== pages.length + 1 ||
      pages.some((p, i) => !Number.isSafeInteger(p) || p < 0 || (i > 0 && p <= pages[i - 1]))) return null
    nodes.add(nodeIndex)
    pages.forEach(page => pageSet.add(page))
    if (pageSet.size > maxPages) return null
    remainingReads -= pages.length
    remainingUnits -= units
    input.push({ ...candidate, pages: [...pages], offsets: [...offsets], plannedCuts: [...plannedCuts] })
  }

  const slicesByPage = new Map<number, MountedGroup["pages"][number]["slices"][number][]>()
  const expected: MountedGroup["expected"][number][] = []
  for (const [index, { nodeIndex, text, offsets, pages, plannedCuts }] of input.entries()) {
    if (index > 0) await budget.yieldBetweenPages()
    if (!current()) return null
    const measured = await readParagraphRepairCandidate(root, nodeIndex, pages, text, offsets, budget)
    if (!measured || !current()) return null
    const { lineCount, leading, pitch, cuts } = measured
    const aligned = alignCuts(plannedCuts, lineCount, leading, cuts)
    if (!aligned || aligned.length !== pages.length + 1 || aligned[0] !== 0 || aligned.at(-1) !== lineCount ||
      aligned.some((cut, i) => !Number.isSafeInteger(cut) || (i > 0 && cut <= aligned[i - 1]))) return null
    for (const [i, page] of pages.entries()) {
      const slices = slicesByPage.get(page) ?? []
      slices.push({ nodeIndex, plannedStartLine: plannedCuts[i], startLine: aligned[i], endLine: aligned[i + 1], lineCount, leading, pitch })
      slicesByPage.set(page, slices)
    }
    expected.push({ node: nodeIndex, text, pages })
  }
  return current() ? {
    pages: [...slicesByPage].sort(([a], [b]) => a - b).map(([pageIndex, slices]) => ({ pageIndex, slices })),
    expected,
  } : null
}

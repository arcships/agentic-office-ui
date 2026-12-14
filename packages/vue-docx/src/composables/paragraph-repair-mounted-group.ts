import { runParagraphRepairGroupTrial } from "./paragraph-repair-group-trial"
import { createParagraphRepairSnapshotReader } from "./paragraph-repair-page-snapshot"
import { prepareParagraphRepairPage } from "./paragraph-repair-prepare-page"

type GroupTrial = Parameters<typeof runParagraphRepairGroupTrial>
type Reader = Parameters<typeof createParagraphRepairSnapshotReader>

interface MountedGroup {
  readonly root: HTMLElement
  readonly state: GroupTrial[0]
  readonly layout: GroupTrial[1]
  readonly pages: readonly {
    readonly pageIndex: number
    readonly slices: Parameters<typeof prepareParagraphRepairPage>[2]
  }[]
  readonly expected: GroupTrial[4]
  readonly flush: GroupTrial[5]
  readonly signal: AbortSignal
  readonly budget: Reader[2]
  readonly maxFurnitureNodes: number
  readonly maxBodyElements: number
}

/** Runs one already-mounted group; does not mount pages or alter pagination. */
export async function runMountedParagraphRepairGroup(group: MountedGroup) {
  const { root, state, layout, pages, expected, signal, flush } = group
  const current = () => root.isConnected && !signal.aborted && state.captureLayout() === layout
  if (!current() || pages.length === 0 || pages.length > group.budget.pages) return false
  const pageIndexes = new Set(pages.map(({ pageIndex }) => pageIndex))
  const expectedIndexes = new Set(expected.flatMap(({ pages }) => pages))
  if (pageIndexes.size !== pages.length || pageIndexes.size !== expectedIndexes.size ||
    [...pageIndexes].some(index => !Number.isSafeInteger(index) || index < 0 || !expectedIndexes.has(index))) return false

  const { maxFurnitureNodes, maxBodyElements } = group
  const baseline = createParagraphRepairSnapshotReader(root, true, group.budget, { maxFurnitureNodes, maxBodyElements })
  const prepared: GroupTrial[2][number][] = []
  const decisions: GroupTrial[3][number][] = []
  for (const { pageIndex, slices } of pages) {
    if (!current()) return false
    const before = baseline(pageIndex)
    if (!before) return false
    const result = prepareParagraphRepairPage(pageIndex, before, slices)
    if (result.failure !== null) return false
    prepared.push(result.page)
    decisions.push(result.decision)
  }
  if (!current()) return false
  const inspect = createParagraphRepairSnapshotReader(root, true, group.budget, { maxFurnitureNodes })
  const restore = createParagraphRepairSnapshotReader(root, true, group.budget, { maxFurnitureNodes })
  return runParagraphRepairGroupTrial(state, layout, prepared, decisions, expected, flush,
    pageIndex => current() ? inspect(pageIndex) : null,
    pageIndex => current() ? restore(pageIndex) : null,
    undefined, signal)
}

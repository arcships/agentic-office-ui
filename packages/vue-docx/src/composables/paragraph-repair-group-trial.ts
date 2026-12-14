import { checkParagraphRepairGroupCoverage } from "./paragraph-repair-coverage"
import { checkParagraphRepairPage, matchesParagraphRepairRestoration } from "./paragraph-repair-page-validation"
import { runParagraphRepairTrial } from "./paragraph-repair-trial"

type Snapshot = Parameters<typeof checkParagraphRepairPage>[0]
type Targets = Parameters<typeof checkParagraphRepairPage>[2]
type Observation = Omit<Snapshot, "hosts"> & {
  readonly hosts: readonly (Snapshot["hosts"][number] & { readonly node: number })[]
}
type TrialArgs = Parameters<typeof runParagraphRepairTrial>

interface PreparedPage {
  readonly pageIndex: number
  readonly before: Observation
  readonly targets: Targets
}

/** Owns inspection and restoration gates; reads must be synchronous within each flush. */
export async function runParagraphRepairGroupTrial(
  state: TrialArgs[0],
  layout: TrialArgs[1],
  pages: readonly PreparedPage[],
  decisions: TrialArgs[3],
  expected: Parameters<typeof checkParagraphRepairGroupCoverage>[0],
  flush: TrialArgs[4],
  inspect: (pageIndex: number) => Observation | null,
  readRestored: (pageIndex: number) => Snapshot | null,
  onInspect?: (pageIndex: number, failure: ReturnType<typeof checkParagraphRepairPage> | "missing") => void,
  signal?: AbortSignal,
) {
  if (signal?.aborted) return false
  const prepared = [...pages]
  const expectedSnapshot = expected.map((target) => ({ ...target, pages: [...target.pages] }))
  const byPage = new Map(decisions.map((decision) => [decision.pageIndex, decision]))
  for (const { pageIndex, before, targets } of prepared) {
    const decision = byPage.get(pageIndex)
    const nodes = new Map(before.hosts.map(({ host, node }) => [host, node]))
    const targetNodes = new Set(targets.map(({ host }) => nodes.get(host)))
    const expectedNodes = new Set(expectedSnapshot.filter(({ pages }) => pages.includes(pageIndex)).map(({ node }) => node))
    if (!decision?.accepted || decision.windows.length !== targets.length ||
      targetNodes.size !== targets.length || expectedNodes.size !== targets.length ||
      new Set(decision.windows.map(({ nodeIndex }) => nodeIndex)).size !== targets.length ||
      decision.windows.some(({ nodeIndex }) => !targetNodes.has(nodeIndex)) ||
      [...expectedNodes].some((node) => !targetNodes.has(node))) return false
  }
  return runParagraphRepairTrial(state, layout, prepared.map(({ pageIndex }) => pageIndex), decisions, flush, () => {
    const observations = []
    let accepted = true
    for (const { pageIndex, before, targets } of prepared) {
      if (signal?.aborted) return false
      const after = inspect(pageIndex)
      const failure = after ? checkParagraphRepairPage(before, after, targets) : "missing"
      onInspect?.(pageIndex, failure)
      if (failure || !after) accepted = false
      if (after) observations.push({ pageIndex, masks: after.hosts })
    }
    return accepted && checkParagraphRepairGroupCoverage(expectedSnapshot, observations).complete
  }, () => prepared.every(({ pageIndex, before }) => {
    const restored = readRestored(pageIndex)
    return !!restored && matchesParagraphRepairRestoration(before, restored)
  }), signal)
}

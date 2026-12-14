interface RepairAnchorContext {
  readonly layout: object
  readonly inputVersion: number
  readonly pageIndex: number
  readonly paperTopPx: number
}

/** Count extra pages before mounting: a group must fit in its entirety. */
export function canMountParagraphRepairGroup(
  group: readonly number[],
  visiblePages: readonly number[],
  maxGroupPages: number,
  maxMountedPages: number,
): boolean {
  const mountCount = new Set([...group, ...visiblePages]).size
  return group.length > 0 && group.length <= maxGroupPages && mountCount <= maxMountedPages
}

/** Use user input, not the scroll event: native layout anchoring also emits scroll. */
export function resolveParagraphRepairScrollDelta(
  before: RepairAnchorContext,
  after: RepairAnchorContext,
): number | undefined {
  if (before.layout !== after.layout || before.inputVersion !== after.inputVersion ||
    before.pageIndex !== after.pageIndex || !Number.isFinite(before.paperTopPx) ||
    !Number.isFinite(after.paperTopPx)) return undefined
  const delta = after.paperTopPx - before.paperTopPx
  return Number.isFinite(delta) ? delta : undefined
}

interface RepairMeasurementContext {
  readonly root: object | null
  readonly plan: object
  readonly model: object
  readonly generation: object
  readonly width: number
}

/** Recheck after yielding; an unmounted viewer can still retain its model and plan. */
export function isParagraphRepairMeasurementCurrent(
  before: RepairMeasurementContext,
  current: RepairMeasurementContext,
): boolean {
  return before.root !== null && before.root === current.root &&
    before.plan === current.plan && before.model === current.model &&
    before.generation === current.generation && Number.isFinite(before.width) &&
    before.width > 0 && before.width === current.width
}

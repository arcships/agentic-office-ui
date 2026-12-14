import { preservesParagraphRepairNeighbor } from "./paragraph-repair-page-checks"
import { matchesParagraphRepairSlice } from "./paragraph-repair-slice-check"

interface HostSnapshot {
  readonly host: object
  readonly text: string
  readonly charTops: readonly number[]
  readonly mask: readonly number[]
  readonly paperOverflow: number
}

interface TargetSlice {
  readonly host: object
  readonly startLine: number
  readonly endLine: number
}

interface PageSnapshot {
  readonly remaining: number | null
  readonly end: number | null
  readonly children: readonly { readonly element: object; readonly bottom: number }[]
  readonly hosts: readonly HostSnapshot[]
}

export function checkParagraphRepairPage(
  beforePage: PageSnapshot,
  afterPage: PageSnapshot,
  targets: readonly TargetSlice[],
) {
  const { remaining, hosts: after } = afterPage
  const { hosts: before } = beforePage
  if (remaining === null || !Number.isFinite(remaining) || remaining < 0) return "budget"
  if (!targets.length || before.length !== after.length) return "hosts"
  const baseline = new Map(before.map((row) => [row.host, row]))
  const measured = new Map(after.map((row) => [row.host, row]))
  const expected = new Map(targets.map((target) => [target.host, target]))
  if (baseline.size !== before.length || measured.size !== after.length || expected.size !== targets.length ||
    targets.some(({ host }) => !baseline.has(host)) || before.some(({ host }) => !measured.has(host))) return "hosts"
  if (beforePage.children.length !== afterPage.children.length ||
    beforePage.children.some(({ element }, i) => element !== afterPage.children[i].element)) return "children"
  for (const [host, row] of baseline) {
    const current = measured.get(host)!
    const target = expected.get(host)
    if (target) {
      if (!matchesParagraphRepairSlice(row, current, target.startLine, target.endLine)) return "slice"
    } else if (row.text !== current.text || !preservesParagraphRepairNeighbor(row, current)) return "neighbor"
  }
  return null
}

/** Compares body-relative geometry; a scroll offset is not part of the snapshot. */
export function matchesParagraphRepairRestoration(before: PageSnapshot, after: PageSnapshot) {
  if (before.remaining === null || before.end === null ||
    !Number.isFinite(before.remaining) || !Number.isFinite(before.end) ||
    before.remaining !== after.remaining || before.end !== after.end ||
    before.children.length !== after.children.length || before.hosts.length !== after.hosts.length) return false
  if (!before.children.every(({ element, bottom }, i) => Number.isFinite(bottom) &&
    after.children[i].element === element && after.children[i].bottom === bottom)) return false
  const measured = new Map(after.hosts.map((row) => [row.host, row]))
  if (measured.size !== after.hosts.length || new Set(before.hosts.map((row) => row.host)).size !== before.hosts.length) return false
  return before.hosts.every((row) => {
    const current = measured.get(row.host)
    return current && row.text === current.text && row.paperOverflow === current.paperOverflow &&
      preservesParagraphRepairNeighbor(row, current) &&
      row.mask.every((value, i) => value === current.mask[i]) &&
      row.charTops.length === current.charTops.length &&
      row.charTops.every((top, i) => Number.isFinite(top) && top === current.charTops[i])
  })
}

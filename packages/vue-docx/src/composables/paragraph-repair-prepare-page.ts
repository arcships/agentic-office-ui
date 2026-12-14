import type { readParagraphRepairPageSnapshot } from "./paragraph-repair-page-snapshot"
import { prepareParagraphRepairWindows } from "./paragraph-repair-window-plan"

type Snapshot = NonNullable<ReturnType<typeof readParagraphRepairPageSnapshot>>
type Slice = Omit<Parameters<typeof prepareParagraphRepairWindows>[2][number],
  "measuredLineCount" | "measuredPitch" | "childIndex" | "currentHeight" | "removedMarginTop">

/** Bind measured line intervals to the exact direct hosts in a live baseline. */
export function prepareParagraphRepairPage(pageIndex: number, before: Snapshot, slices: readonly Slice[]) {
  const stale = { failure: "stale", projected: null } as const
  const { body, paper, wrapper, children, hosts, end } = before
  const view = body.ownerDocument.defaultView
  if (!view || !Number.isSafeInteger(pageIndex) || pageIndex < 0 ||
    wrapper.dataset.docxPageIndex !== String(pageIndex) || !body.isConnected ||
    body.parentElement !== paper || !wrapper.contains(paper) ||
    body.children.length !== children.length ||
    children.some(({ element }, i) => body.children[i] !== element)) return stale

  const geometry = [], targets = []
  const seen = new Set<number>()
  for (const slice of slices) {
    if (seen.has(slice.nodeIndex)) return stale
    seen.add(slice.nodeIndex)
    const matches = hosts.filter(({ node }) => node === slice.nodeIndex)
    if (matches.length !== 1) return stale
    const [measured] = matches
    const { host } = measured
    const childIndex = children.findIndex(({ element }) => element === host)
    if (childIndex < 0 || host.parentElement !== body ||
      host.dataset.docxParagraphNodeIndex !== String(slice.nodeIndex) ||
      !host.matches('[data-docx-paragraph-host="true"]') || host.isContentEditable) return stale
    geometry.push({
      ...slice,
      measuredLineCount: measured.lineCount,
      measuredPitch: measured.pitch,
      childIndex,
      currentHeight: host.getBoundingClientRect().height,
      removedMarginTop: slice.plannedStartLine > 0 ? Number.parseFloat(view.getComputedStyle(host).marginTop) : 0,
    })
    targets.push({ host, startLine: slice.startLine, endLine: slice.endLine })
  }
  const { failure, projected, windows } = prepareParagraphRepairWindows(children.map(({ bottom }) => bottom), end, geometry)
  if (failure) return { failure, projected }
  return {
    failure: null,
    projected,
    page: { pageIndex, before, targets },
    decision: { pageIndex, accepted: true as const, windows },
  }
}

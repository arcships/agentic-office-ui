import { resolveParagraphRepairLineCuts } from "./paragraph-repair-line-cuts"
import { readParagraphRepairPage } from "./paragraph-repair-page-checks"
import { readParagraphRepairTextBoxes } from "./paragraph-repair-text-boxes"

type LineCuts = NonNullable<ReturnType<typeof resolveParagraphRepairLineCuts>>

interface CandidateReadBudget {
  readonly maxPages: number
  readonly maxCodeUnitsPerPage: number
  readonly isCurrent: () => boolean
  readonly yieldBetweenPages: () => Promise<unknown>
  readonly signal?: AbortSignal
}

/** Read the full text of each existing slice without mounting or changing any page. */
export async function readParagraphRepairCandidate(
  root: HTMLElement,
  nodeIndex: number,
  pageIndexes: readonly number[],
  modelText: string,
  offsets: readonly number[],
  budget: CandidateReadBudget,
): Promise<LineCuts | null> {
  const current = () => !budget.signal?.aborted && root.isConnected && budget.isCurrent()
  const { maxPages, maxCodeUnitsPerPage, yieldBetweenPages } = budget
  if (!Number.isSafeInteger(maxPages) || !Number.isSafeInteger(maxCodeUnitsPerPage) ||
    pageIndexes.length > maxPages || modelText.length > maxCodeUnitsPerPage ||
    offsets.length > modelText.length || !current()) return null
  const pages = [...pageIndexes]
  const breakOffsets = [...offsets]
  if (!Number.isSafeInteger(nodeIndex) || nodeIndex < 0 || pages.length < 2 ||
    pages.some((page, i) => !Number.isSafeInteger(page) || page < 0 ||
      (i > 0 && page <= pages[i - 1]))) return null

  const selector = `[data-docx-paragraph-node-index="${nodeIndex}"]`
  let result: LineCuts | undefined
  for (const [i, pageIndex] of pages.entries()) {
    if (i > 0) await yieldBetweenPages()
    if (!current()) return null
    const page = readParagraphRepairPage(root, pageIndex)
    if (!page) return null
    const hosts = Array.from(page.body.querySelectorAll<HTMLElement>(selector)).filter((host) =>
      host.closest(".docx-viewer-root") === root &&
      host.closest("[data-docx-page-body]") === page.body &&
      host.closest("[data-docx-page-surface]") === page.paper)
    if (hosts.length !== 1 || hosts[0].parentElement !== page.body) return null
    const measured = readParagraphRepairTextBoxes(hosts[0], page.paper, false, maxCodeUnitsPerPage)
    const cuts = measured && resolveParagraphRepairLineCuts(modelText, breakOffsets, measured)
    if (!cuts) return null
    if (result && (result.lineCount !== cuts.lineCount || result.pitch !== cuts.pitch ||
      result.leading !== cuts.leading || result.cuts.length !== cuts.cuts.length ||
      result.cuts.some((cut, i) => cut !== cuts.cuts[i]))) return null
    result = cuts
  }
  return current() ? result ?? null : null
}

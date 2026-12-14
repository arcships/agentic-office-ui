import { supportsParagraphRepairBodyFlow } from "./paragraph-repair-body-flow"
import { supportsParagraphRepairFurniture } from "./paragraph-repair-furniture"
import { readParagraphRepairPage } from "./paragraph-repair-page-checks"
import { readParagraphRepairTextBoxes } from "./paragraph-repair-text-boxes"

interface SnapshotBudget {
  pages: number
  hosts: number
  codeUnits: number
}

interface SnapshotGuard {
  readonly maxFurnitureNodes: number
  readonly maxBodyElements?: number
}

/** Share limits across all reads in one phase; retire the reader after failure. */
export function createParagraphRepairSnapshotReader(
  root: HTMLElement,
  mergeAscii: boolean,
  limits: Readonly<SnapshotBudget>,
  guard?: SnapshotGuard,
) {
  const remaining = { ...limits }
  let retired = ![remaining.pages, remaining.hosts, remaining.codeUnits].every(
    (limit) => Number.isSafeInteger(limit) && limit >= 0,
  )
  return (pageIndex: number) => {
    if (retired || remaining.pages === 0) return null
    remaining.pages--
    const snapshot = readPageSnapshot(root, pageIndex, mergeAscii, remaining, guard)
    if (!snapshot) retired = true
    return snapshot
  }
}

/** Re-enumerates the mounted body on every read. Nested page trees are excluded. */
export function readParagraphRepairPageSnapshot(root: HTMLElement, pageIndex: number, mergeAscii = false) {
  return readPageSnapshot(root, pageIndex, mergeAscii)
}

function readPageSnapshot(
  root: HTMLElement,
  pageIndex: number,
  mergeAscii: boolean,
  budget?: SnapshotBudget,
  guard?: SnapshotGuard,
) {
  const page = readParagraphRepairPage(root, pageIndex)
  if (!page || (guard && (!supportsParagraphRepairFurniture(page, guard.maxFurnitureNodes) ||
    (guard.maxBodyElements !== undefined && !supportsParagraphRepairBodyFlow(page, guard.maxBodyElements))))) return null
  const hosts = []
  for (const host of page.body.querySelectorAll<HTMLElement>("[data-docx-paragraph-node-index]")) {
    if (host.closest(".docx-viewer-root") !== root ||
      host.closest("[data-docx-page-body]") !== page.body ||
      host.closest("[data-docx-page-surface]") !== page.paper) continue
    // Notes can use negative indices; they are still neighbors to protect.
    const rawIndex = host.dataset.docxParagraphNodeIndex
    const node = Number(rawIndex)
    if (!rawIndex || String(node) !== rawIndex || !Number.isSafeInteger(node)) return null
    if (budget) {
      if (budget.hosts === 0) return null
      budget.hosts--
    }
    const measured = readParagraphRepairTextBoxes(host, page.paper, mergeAscii, budget?.codeUnits)
    if (!measured) return null
    if (budget) budget.codeUnits -= measured.text.length
    hosts.push({ host, node, ...measured })
  }
  return { ...page, hosts }
}

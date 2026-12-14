import type { readParagraphRepairPage } from "./paragraph-repair-page-checks"

type Page = NonNullable<ReturnType<typeof readParagraphRepairPage>>
const header = "data-docx-page-header"
const footer = "data-docx-page-footer"

/** Known furniture must stay outside the usable vertical body band. */
export function supportsParagraphRepairFurniture({ paper, body, end }: Page, maxNodes: number) {
  const doc = paper.ownerDocument
  const view = doc.defaultView
  if (!view || body.parentElement !== paper || !Number.isSafeInteger(maxNodes) || maxNodes < 1) return false
  const top = body.getBoundingClientRect().top
  const bottom = top + end
  if (!Number.isFinite(top) || !Number.isFinite(bottom) || bottom <= top) return false
  const seen = new Set<string>()
  const range = doc.createRange()
  let count = 0
  for (const furniture of paper.children) {
    if (furniture === body) continue
    const isHeader = furniture.hasAttribute(header)
    const isFooter = furniture.hasAttribute(footer)
    const part = isHeader ? header : footer
    if (isHeader === isFooter || seen.has(part)) return false
    seen.add(part)
    const outside = (rect: DOMRect) => Number.isFinite(rect.top) && Number.isFinite(rect.bottom) &&
      rect.top <= rect.bottom && (rect.width === 0 || rect.height === 0 ||
        (isHeader ? rect.bottom <= top : rect.top >= bottom))
    const walker = doc.createTreeWalker(furniture, view.NodeFilter.SHOW_ELEMENT | view.NodeFilter.SHOW_TEXT)
    for (let node: Node | null = furniture; node; node = walker.nextNode()) {
      if (++count > maxNodes) return false
      if (node.nodeType === 1) {
        const element = node as Element
        if (!Array.from(element.getClientRects()).every(outside)) return false
      } else if (node.textContent?.trim()) {
        range.selectNodeContents(node)
        if (!Array.from(range.getClientRects()).every(outside)) return false
      }
    }
  }
  return true
}

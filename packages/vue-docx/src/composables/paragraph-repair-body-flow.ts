import type { readParagraphRepairPage } from "./paragraph-repair-page-checks"

type Page = NonNullable<ReturnType<typeof readParagraphRepairPage>>
const inlineTags = new Set(["DIV", "SPAN", "BR", "A", "SUP", "SUB", "ARTICLE", "B", "I", "U", "S", "STRONG", "EM"])

/** Reject flows that cannot be verified by direct-child geometry and text ranges. */
export function supportsParagraphRepairBodyFlow({ body }: Page, maxElements: number) {
  const view = body.ownerDocument.defaultView
  if (!view || !body.isConnected || !Number.isSafeInteger(maxElements) || maxElements < 1) return false
  const columnFlow = (style: CSSStyleDeclaration) => style.columnCount === "auto" &&
    style.columnWidth === "auto" && style.writingMode === "horizontal-tb" && style.transform === "none"
  const style = view.getComputedStyle(body)
  if (!columnFlow(style) || style.display !== "flex" || style.flexDirection !== "column" ||
    style.flexWrap !== "nowrap") return false

  for (const child of body.children) {
    if (!child.matches('[data-docx-paragraph-host="true"], [data-docx-notes-kind]')) return false
    const computed = view.getComputedStyle(child)
    if (computed.display !== "block" || computed.order !== "0") return false
  }
  const walker = body.ownerDocument.createTreeWalker(body, view.NodeFilter.SHOW_ELEMENT)
  let count = 0
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const element = node as Element
    if (++count > maxElements || (!inlineTags.has(element.tagName) &&
      !element.matches('section[data-docx-notes-kind]')) ||
      element.matches('.docx-viewer-root, [contenteditable]:not([contenteditable="false"])')) return false
    const computed = view.getComputedStyle(element)
    if (!columnFlow(computed) || computed.float !== "none" || computed.position !== "static") return false
  }
  return true
}

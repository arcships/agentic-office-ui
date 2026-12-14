/** Measures vertical Range boxes against the host and paper, not glyph ink. */
export function readParagraphRepairTextBoxes(host: HTMLElement, paper: HTMLElement, mergeAscii = false, maxCodeUnits = Infinity) {
  const doc = host.ownerDocument
  const view = doc.defaultView
  if (!view || !host.isConnected || host.closest("[data-docx-page-surface]") !== paper) return null
  const hb = host.getBoundingClientRect()
  const pb = paper.getBoundingClientRect()
  if (![hb.top, hb.bottom, pb.top, pb.bottom].every(Number.isFinite) || hb.bottom < hb.top || pb.bottom <= pb.top) return null
  const overflow = view.getComputedStyle(host).overflowY
  const clips = overflow === "hidden" || overflow === "clip"
  const range = doc.createRange()
  const walker = doc.createTreeWalker(host, view.NodeFilter.SHOW_TEXT)
  const mask: number[] = [], charTops: number[] = []
  const lines = new Set<number>()
  let paperOverflow = 0, rangeReads = 0, mergedChars = 0
  let valid = true
  let codeUnits = 0
  const textNodes: string[] = []
  const account = (box: DOMRect, count: number) => {
    const y = box.top - hb.top
    if (![y, box.bottom, box.height].every(Number.isFinite) || box.bottom < box.top || box.height < 0) {
      valid = false
      return
    }
    lines.add(y)
    const top = clips ? Math.max(box.top, hb.top) : box.top
    const bottom = clips ? Math.min(box.bottom, hb.bottom) : box.bottom
    const hit = Math.max(0, Math.min(bottom, pb.bottom) - Math.max(top, pb.top))
    if (bottom > top + 0.1 && (top < pb.top - 0.75 || bottom > pb.bottom + 0.75)) paperOverflow += count
    const state = hit >= box.height - 0.75 && hit > 0 ? 2 : hit > 0.1 ? 1 : 0
    for (let i = 0; i < count; i++) {
      mask.push(state)
      charTops.push(y)
    }
  }
  for (let node = walker.nextNode(); node; node = walker.nextNode()) {
    const target = node as Text
    const text = target.data
    codeUnits += text.length
    if (codeUnits > maxCodeUnits) return null
    textNodes.push(text)
    const select = (start: number, end: number) => {
      range.setStart(target, start)
      range.setEnd(target, end)
      rangeReads++
    }
    const collect = (start: number, end: number) => {
      while (start < end && !text[start].trim()) start++
      while (end > start && !text[end - 1].trim()) end--
      if (start === end) return
      select(start, end)
      if (end - start === 1) {
        account(range.getBoundingClientRect(), 1)
        return
      }
      const rects = range.getClientRects()
      if (rects.length === 1 && rects[0].height > 0) {
        const count = text.slice(start, end).replaceAll(" ", "").length
        account(rects[0], count)
        mergedChars += count
        return
      }
      const mid = start + Math.floor((end - start) / 2)
      collect(start, mid)
      collect(mid, end)
    }
    // Non-ASCII text stays on the scalar path.
    if (mergeAscii && /^[ -~]+$/.test(text)) collect(0, text.length)
    else for (let i = 0; i < text.length; i++) {
      if (!text[i].trim()) continue
      select(i, i + 1)
      account(range.getBoundingClientRect(), 1)
    }
  }
  if (!valid) return null
  const tops = [...lines].sort((a, b) => a - b)
  const pitch = tops.length < 2 ? 0 : tops[1] - tops[0]
  return { text: textNodes.join(""), mask, charTops, paperOverflow, lineCount: tops.length, pitch, rangeReads, mergedChars }
}

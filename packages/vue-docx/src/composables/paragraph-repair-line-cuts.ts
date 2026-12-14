/** Resolve explicit model break offsets against one complete rendered paragraph. */
export function resolveParagraphRepairLineCuts(
  modelText: string,
  offsets: readonly number[],
  measured: { readonly text: string; readonly charTops: readonly number[] },
) {
  const { text, charTops } = measured
  if (modelText.length !== text.length || offsets.length === 0 || offsets.some((offset, i) =>
    !Number.isSafeInteger(offset) || offset < 0 || offset >= text.length ||
    modelText.charCodeAt(offset) !== 10 || (i > 0 && offset <= offsets[i - 1]))) return null

  const topsByOffset = new Map<number, number>()
  let position = 0
  for (let i = 0; i < text.length; i++) {
    if (modelText[i] !== text[i] && !(modelText.charCodeAt(i) === 9 && text.charCodeAt(i) === 160)) return null
    if (!text[i].trim()) continue
    const top = charTops[position++]
    if (!Number.isFinite(top)) return null
    topsByOffset.set(i, top)
  }
  if (position !== charTops.length) return null
  const lines = [...new Set(charTops)].sort((a, b) => a - b)
  const pitch = lines[1] - lines[0]
  if (!Number.isFinite(pitch) || !(pitch > 0) ||
    lines.some((top, i) => i > 0 && Math.abs(top - lines[i - 1] - pitch) > 0.1)) return null
  const lineByTop = new Map(lines.map((top, i) => [top, i]))

  let leading = 0
  while (offsets[leading] === leading) leading++
  const cuts: number[] = []
  for (const offset of offsets.slice(leading)) {
    let a = offset + 1, b = offset - 1
    while (a < text.length && !topsByOffset.has(a)) a++
    while (b >= 0 && !topsByOffset.has(b)) b--
    if (a === text.length || b < 0) return null
    const next = lineByTop.get(topsByOffset.get(a)!)!
    const prev = lineByTop.get(topsByOffset.get(b)!)!
    if (next !== prev + 1 || (cuts.length && next <= cuts[cuts.length - 1])) return null
    cuts.push(next)
  }
  return { lineCount: lines.length, pitch, leading, cuts }
}

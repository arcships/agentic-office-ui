/** Match measured explicit breaks to existing cuts without deciding page ownership. */
export function alignMeasuredParagraphBreakCuts(
  plannedCuts: readonly number[],
  measuredLineCount: number,
  leadingBreakLines: number,
  measuredExplicitCuts: readonly number[],
): number[] | undefined {
  if (
    plannedCuts.length < 3 || plannedCuts[0] !== 0 ||
    !Number.isSafeInteger(measuredLineCount) || measuredLineCount < 2 ||
    !Number.isSafeInteger(leadingBreakLines) || leadingBreakLines < 0 ||
    plannedCuts.at(-1) !== measuredLineCount + leadingBreakLines ||
    !plannedCuts.every((cut, i) => Number.isSafeInteger(cut) && (i === 0 || cut > plannedCuts[i - 1])) ||
    !measuredExplicitCuts.length ||
    !measuredExplicitCuts.every((cut, i) => Number.isSafeInteger(cut) && cut > 0 &&
      cut < measuredLineCount && (i === 0 || cut > measuredExplicitCuts[i - 1]))
  ) return undefined;

  const cuts = [...plannedCuts];
  cuts[cuts.length - 1] = measuredLineCount;
  const matched = new Set<number>();
  for (const cut of measuredExplicitCuts) {
    let slot = -1;
    for (let i = 1; i < plannedCuts.length - 1; i++) {
      if (Math.abs(plannedCuts[i] - cut) > 1) continue;
      if (slot !== -1 || matched.has(i)) return undefined;
      slot = i;
    }
    if (slot === -1) return undefined;
    matched.add(slot);
    cuts[slot] = cut;
  }
  return cuts.every((cut, i) => i === 0 || cut > cuts[i - 1]) ? cuts : undefined;
}

/** Pages linked by a paragraph must use the same repair decision. */
export function groupParagraphRepairPages(
  pagesByParagraph: readonly (readonly number[])[],
): number[][] {
  const parent = new Map<number, number>();
  function root(page: number): number {
    let top = page;
    while (parent.get(top) !== top) top = parent.get(top)!;
    while (page !== top) {
      const next = parent.get(page)!;
      parent.set(page, top);
      page = next;
    }
    return top;
  }

  for (const pages of pagesByParagraph) {
    for (const page of pages) {
      if (!Number.isSafeInteger(page) || page < 0) {
        throw new RangeError("Paragraph repair requires non-negative integer page indexes");
      }
      if (!parent.has(page)) parent.set(page, page);
      parent.set(root(page), root(pages[0]));
    }
  }

  const byRoot = new Map<number, number[]>();
  for (const page of [...parent.keys()].sort((a, b) => a - b)) {
    const key = root(page);
    const group = byRoot.get(key) ?? [];
    group.push(page);
    byRoot.set(key, group);
  }
  return [...byRoot.values()];
}

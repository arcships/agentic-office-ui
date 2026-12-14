import type { DocModel } from "../engine/types";
import type { DocumentPageNodeSegment } from "./page-segmentation-core";
import { alignExplicitParagraphPageBreaks } from "./explicit-page-break-alignment";
import { groupParagraphRepairPages } from "./paragraph-repair-groups";

interface PlannedSlice {
  pageIndex: number;
  range: NonNullable<DocumentPageNodeSegment["paragraphLineRange"]>;
}

interface RepairCandidate {
  nodeIndex: number;
  markers: NonNullable<ReturnType<typeof alignExplicitParagraphPageBreaks>>;
  slices: PlannedSlice[];
}

/** Identify complete existing page slices; never assign a paragraph to new pages. */
export function collectExplicitParagraphRepairCandidates(
  nodes: DocModel["nodes"],
  pages: readonly (readonly DocumentPageNodeSegment[])[],
) {
  const slicesByNode = new Map<number, PlannedSlice[]>();
  const unslicedNodes = new Set<number>();
  for (const [pageIndex, segments] of pages.entries()) {
    for (const { nodeIndex, paragraphLineRange: range } of segments) {
      if (!range) {
        unslicedNodes.add(nodeIndex);
        continue;
      }
      const slices = slicesByNode.get(nodeIndex) ?? [];
      slices.push({ pageIndex, range });
      slicesByNode.set(nodeIndex, slices);
    }
  }

  const candidates: RepairCandidate[] = [];
  for (const [nodeIndex, slices] of slicesByNode) {
    const node = nodes[nodeIndex];
    if (node?.type !== "paragraph" || unslicedNodes.has(nodeIndex) || slices.length < 2) continue;
    const total = slices[0].range.totalLineCount;
    let nextStart = 0;
    let previousPage = -1;
    if (!slices.every(({ pageIndex, range }) => {
      if (pageIndex <= previousPage || range.totalLineCount !== total ||
        range.startLineIndex !== nextStart || !Number.isSafeInteger(range.endLineIndex) ||
        range.endLineIndex <= nextStart || range.endLineIndex > total) return false;
      nextStart = range.endLineIndex;
      previousPage = pageIndex;
      return true;
    }) || nextStart !== total) continue;

    const markers = alignExplicitParagraphPageBreaks(node);
    if (!markers?.some(marker => marker.position === "internal") ||
      markers.some(marker => marker.position === "trailing" || marker.position === "only")) continue;
    candidates.push({ nodeIndex, markers, slices });
  }

  const groups = groupParagraphRepairPages(candidates.map(c => c.slices.map(s => s.pageIndex)));
  return { candidates, groups };
}

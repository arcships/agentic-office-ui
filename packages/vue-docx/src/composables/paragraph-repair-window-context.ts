import type { InjectionKey } from "vue"

interface ParagraphRepairDisplayWindow {
  readonly heightPx: number
  readonly offsetPx: number
  readonly phase: "trial" | "published"
}

/** Provide per physical page, not per displayed page number (sections may restart numbering). */
export const paragraphRepairWindowKey: InjectionKey<(
  nodeIndex: number,
  plannedStartLine: number,
) => ParagraphRepairDisplayWindow | undefined> = Symbol("paragraph-repair-window")

/** Private reader supplied by the viewer for its own page tree. */
export const paragraphRepairPageReaderKey: InjectionKey<(
  pageIndex: number,
  nodeIndex: number,
  plannedStartLine: number,
) => ParagraphRepairDisplayWindow | undefined> = Symbol("paragraph-repair-page-reader")

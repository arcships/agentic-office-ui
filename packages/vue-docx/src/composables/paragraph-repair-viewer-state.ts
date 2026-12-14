import { shallowRef } from "vue"
import { createParagraphRepairPublication } from "./paragraph-repair-publication"

type Publication = ReturnType<typeof createParagraphRepairPublication>
type Decisions = Parameters<Publication["publish"]>[2]

/** Viewer-local state; a trial never changes the published cache. */
export function createParagraphRepairViewerState() {
  const publication = createParagraphRepairPublication()
  const revision = shallowRef(0)
  const trial = shallowRef<{ token: object; candidate: Publication }>()
  return {
    captureLayout: publication.captureLayout,
    startTrial(layout: object, pages: readonly number[], decisions: Decisions) {
      if (layout !== publication.captureLayout() || trial.value) return false
      const candidate = createParagraphRepairPublication()
      if (!candidate.publish(candidate.captureLayout(), pages, decisions)) return false
      const token = {}
      trial.value = { token, candidate }
      return token
    },
    clearTrial(token: object) { if (trial.value?.token === token) trial.value = undefined },
    publish(layout: object, pages: readonly number[], decisions: Decisions) {
      if (trial.value || !publication.publish(layout, pages, decisions)) return false
      revision.value++
      return true
    },
    invalidate() {
      trial.value = undefined
      publication.invalidate()
      revision.value++
    },
    read(pageIndex: number, nodeIndex: number, plannedStartLine: number) {
      const preview = trial.value?.candidate.read(pageIndex, nodeIndex, plannedStartLine)
      if (preview) return { ...preview, phase: "trial" as const }
      void revision.value
      const window = publication.read(pageIndex, nodeIndex, plannedStartLine)
      return window && { ...window, phase: "published" as const }
    },
  }
}

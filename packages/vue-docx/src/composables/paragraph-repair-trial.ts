import type { createParagraphRepairViewerState } from "./paragraph-repair-viewer-state"

type State = ReturnType<typeof createParagraphRepairViewerState>
type Decisions = Parameters<State["publish"]>[2]

/** Flush must not span paints if the preview is attached to the visible page. */
export async function runParagraphRepairTrial(
  state: State,
  layout: object,
  pages: readonly number[],
  decisions: Decisions,
  flush: () => Promise<unknown>,
  inspect: () => boolean,
  verifyRestored: () => boolean,
  signal?: AbortSignal,
) {
  if (signal?.aborted) return false
  const pageSnapshot = [...pages]
  const snapshot = decisions.map((decision) => decision.accepted
    ? { ...decision, windows: decision.windows.map((window) => ({ ...window })) }
    : { ...decision })
  const trial = state.startTrial(layout, pageSnapshot, snapshot)
  if (!trial) return false
  const clear = () => state.clearTrial(trial)
  signal?.addEventListener("abort", clear, { once: true })
  const current = () => !signal?.aborted && layout === state.captureLayout()
  let accepted = false
  try {
    await flush()
    if (current()) accepted = inspect()
  } finally {
    signal?.removeEventListener("abort", clear)
    clear()
    await flush()
  }
  if (!current() || !verifyRestored() || !accepted || !current()) return false
  return state.publish(layout, pageSnapshot, snapshot)
}

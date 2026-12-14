interface ParagraphRepairWindow {
  readonly nodeIndex: number
  readonly plannedStartLine: number
  readonly heightPx: number
  readonly offsetPx: number
}

type PageDecision =
  | { readonly pageIndex: number; readonly accepted: false }
  | {
      readonly pageIndex: number
      readonly accepted: true
      readonly windows: readonly ParagraphRepairWindow[]
    }

/** A new identity is required on model, pagination, width, or font invalidation. */
export function createParagraphRepairPublication() {
  let layout: object = {}
  let published = new Map<number, Map<string, ParagraphRepairWindow>>()
  const keyOf = (nodeIndex: number, startLine: number) => nodeIndex + ":" + startLine

  return {
    captureLayout: () => layout,
    invalidate() {
      layout = {}
      published = new Map()
    },
    publish(measuredLayout: object, requiredPages: readonly number[], decisions: readonly PageDecision[]) {
      if (measuredLayout !== layout || requiredPages.length === 0 || requiredPages.length !== decisions.length) return false
      const required = new Set(requiredPages)
      if (required.size !== requiredPages.length) return false
      const next = new Map<number, Map<string, ParagraphRepairWindow>>()
      for (const decision of decisions) {
        const { pageIndex } = decision
        if (!Number.isSafeInteger(pageIndex) || pageIndex < 0 || !required.has(pageIndex) ||
          next.has(pageIndex) || published.has(pageIndex) || !decision.accepted || !decision.windows.length) return false
        const windows = new Map<string, ParagraphRepairWindow>()
        for (const window of decision.windows) {
          const { nodeIndex, plannedStartLine, heightPx, offsetPx } = window
          if (!Number.isSafeInteger(nodeIndex) || nodeIndex < 0 || !Number.isSafeInteger(plannedStartLine) ||
            plannedStartLine < 0 || !Number.isFinite(heightPx) || heightPx <= 0 ||
            !Number.isFinite(offsetPx) || offsetPx > 0) return false
          const key = keyOf(nodeIndex, plannedStartLine)
          if (windows.has(key)) return false
          windows.set(key, Object.freeze({ nodeIndex, plannedStartLine, heightPx, offsetPx }))
        }
        next.set(pageIndex, windows)
      }
      published = new Map([...published, ...next])
      return true
    },
    read(pageIndex: number, nodeIndex: number, plannedStartLine: number) {
      return published.get(pageIndex)?.get(keyOf(nodeIndex, plannedStartLine))
    },
  }
}

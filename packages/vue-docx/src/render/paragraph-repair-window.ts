interface MeasuredParagraphWindow {
  readonly heightPx: number
  readonly offsetPx: number
}

/** The caller supplies rendered paragraph HTML, not raw document text. */
export function renderParagraphRepairWindow(
  renderedHtml: string,
  window: MeasuredParagraphWindow,
  plannedStartLine: number,
  phase: "trial" | "published",
) {
  const { heightPx, offsetPx } = window
  if (!Number.isFinite(heightPx) || heightPx <= 0 || !Number.isFinite(offsetPx) || offsetPx > 0 ||
    !Number.isSafeInteger(plannedStartLine) || plannedStartLine < 0) return undefined
  return {
    html: '<div data-repair-version="' + (phase === "trial" ? 0 : 1) + '" style="margin-top:' + offsetPx + 'px">' + renderedHtml + '</div>',
    height: heightPx + "px",
    marginTop: plannedStartLine > 0 ? "0px" : undefined,
  }
}

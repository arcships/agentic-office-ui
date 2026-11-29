/**
 * PowerPoint lays every line of slide text on a 1.15em line box unless the
 * paragraph spells out `a:lnSpc`. The upstream viewer applies that value to
 * the rendered slide root and lets it inherit, so placeholders, tables and
 * chart labels all measure against the same line height.
 *
 * Text size lives on the runs, not on the paragraph: the upstream renderer
 * leaves each paragraph at the `.rpv-root` base size (14px) and writes
 * `font-size` only on the run spans. That paragraph strut decides where the
 * baseline sits inside the 1.15 line box. `@aiden0z/pptx-renderer` also writes
 * the first run's size onto the paragraph, which shifts Carlito text down by
 * 2-9px even when the placeholder box is pixel-identical. Removing it here
 * restores the upstream baseline without touching run sizes or wrapping.
 */
export const PPTX_SINGLE_LINE_HEIGHT = 1.15
/** Upstream `.rpv-root` text size; paragraphs inherit it as their strut. */
export const PPTX_ROOT_FONT_SIZE = 14

/** Apply the PowerPoint text defaults to a rendered slide root. */
export function applyPptxTextLayoutDefaults(root: HTMLElement): void {
  root.style.fontSize = `${PPTX_ROOT_FONT_SIZE}px`
  root.style.lineHeight = String(PPTX_SINGLE_LINE_HEIGHT)
  if (typeof root.querySelectorAll !== "function") return
  for (const paragraph of root.querySelectorAll<HTMLElement>("[data-pptx-paragraph-index]")) {
    paragraph.style.fontSize = ""
  }
}

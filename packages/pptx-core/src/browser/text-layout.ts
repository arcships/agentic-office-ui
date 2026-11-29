/**
 * PowerPoint lays every line of slide text on a 1.15em line box unless the
 * paragraph spells out `a:lnSpc`. The upstream viewer applies that value to
 * the rendered slide root and lets it inherit, so placeholders, tables and
 * chart labels all measure against the same line height.
 *
 * `@aiden0z/pptx-renderer` leaves the root at the browser default (`normal`,
 * which resolves to the font's own ascent/descent) and only writes an inline
 * `line-height` when the paragraph overrides it. Applying the PowerPoint value
 * on the root keeps the cascade identical to the reference: explicit paragraph
 * spacing still wins because it is an inline style on the paragraph element.
 */
export const PPTX_SINGLE_LINE_HEIGHT = 1.15

/** Apply the PowerPoint single-line box to a rendered slide root. */
export function applyPptxTextLayoutDefaults(root: HTMLElement): void {
  root.style.lineHeight = String(PPTX_SINGLE_LINE_HEIGHT)
}

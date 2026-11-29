// Paragraph-level style-to-CSS mapping for DocxParagraphHost.
//
// The model carries spacing, indents, line-spacing rules, shading and borders
// (ParagraphStyle), but none of it used to reach the DOM. This module mirrors
// the geometry used by the pagination helpers in docx-core so that the space a
// paragraph reserves while paginating matches the space it occupies on screen:
//
//   vertical   = marginTop + borderTop + paddingTop + content + ...
//   horizontal = borderLeft + paddingLeft + content + paddingRight + ...
//
// Indents are emitted as padding (and first-line/hanging as text-indent), so
// borders stay outside the text box and do not change the text measure.

import {
  DEFAULT_PARAGRAPH_LINE_MULTIPLE,
  DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY,
  cssFontFamily,
  estimateParagraphLineHeightPx,
  firstRunStyle,
  fontVerticalMetrics,
  normalizeFontFamilyToken,
  paragraphBaseFontSizePx,
  paragraphBorderPaddingPx,
  paragraphBorderToCss,
  paragraphDominantFontFamily,
  resolveAutoLineSpacingMultiple,
  resolveListParagraphIndent,
  twipsToPixels,
  twipsToSignedPixels,
} from "@arcships/docx-core"
import type {
  NumberingDefinitionSet,
  ParagraphBorderStyle,
  ParagraphNode,
  ParagraphSpacing,
} from "@arcships/docx-core"

export type ParagraphCssStyle = Record<string, string | number | undefined>

/**
 * Word's single line for Calibri/Carlito is 2500/2048 em: the font's ascender
 * plus descender plus line gap. Canvas measurement can report a smaller box for
 * the Carlito alias, so this value is a floor (upstream parity).
 */
const CALIBRI_NATURAL_LINE_HEIGHT_EM = 2500 / 2048

/**
 * Canvas font string for the paragraph's dominant family at `fontSizePx`.
 *
 * The size is pinned instead of taken from the run so the measured line box is
 * expressed in the same em square as `paragraphBaseFontSizePx`.
 */
function measureFontForFamily(
  paragraph: ParagraphNode,
  fontSizePx: number,
  fontFamily?: string
): string {
  const style = firstRunStyle(paragraph)
  const fontStyle = style?.italic ? "italic" : "normal"
  const fontWeight = style?.bold ? "700" : "400"
  const fontVariant = style?.smallCaps && !style.caps ? "small-caps" : "normal"
  const resolvedFamily =
    cssFontFamily(fontFamily ?? style?.fontFamily) ??
    cssFontFamily(DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY) ??
    '"Calibri", sans-serif'
  return `${fontStyle} ${fontVariant} ${fontWeight} ${fontSizePx}px ${resolvedFamily}`
}

/**
 * Natural single-line height of the paragraph's dominant font, in pixels.
 *
 * Word's auto line rule multiplies the font's own line (ascender, descender and
 * line gap), not the em square: `w:line="240" w:lineRule="auto"` renders a
 * 26 pt Calibri run at 42.3 px, where CSS `line-height: 1` gives 34.7 px. The
 * box is measured from the font so a fallback face keeps its own metrics.
 */
function paragraphNaturalLineHeightPx(paragraph: ParagraphNode): number {
  const baseFontPx = paragraphBaseFontSizePx(paragraph)
  const fontFamily = paragraphDominantFontFamily(paragraph)
  const { ascentPx, descentPx } = fontVerticalMetrics(
    measureFontForFamily(paragraph, baseFontPx, fontFamily)
  )
  const measured = ascentPx + descentPx
  const natural =
    normalizeFontFamilyToken(fontFamily) === "calibri"
      ? Math.max(measured, baseFontPx * CALIBRI_NATURAL_LINE_HEIGHT_EM)
      : measured
  return Math.max(1, natural)
}

export interface ParagraphStyleCssOptions {
  numberingDefinitions?: NumberingDefinitionSet
  /**
   * Resolved `w:beforeAutospacing` / `w:afterAutospacing` pixels. The caller
   * resolves them with the document compatibility mode and the neighbouring
   * list items, so the margins match what the paginator measured.
   */
  autoSpacingBeforePx?: number
  autoSpacingAfterPx?: number
  /**
   * Word drops the space between two paragraphs of the same `contextualSpacing`
   * style (list items, block quotes). The caller resolves the neighbour pair,
   * so the margin matches the gap the paginator measured.
   */
  suppressSpacingBefore?: boolean
  suppressSpacingAfter?: boolean
}

const HEADING_FONT_WEIGHT = 700

function pixelValue(value: number | undefined): string | undefined {
  return value === undefined ? undefined : `${value}px`
}

/**
 * Pixel string with sub-pixel precision, used where a spacing value is
 * fractional (Word's 14 pt automatic gap is 18.67 px at 96 dpi).
 */
function precisePixelValue(value: number | undefined): string | undefined {
  if (value === undefined) return undefined
  return `${Math.round(value * 100) / 100}px`
}

function nonZeroPixelValue(value: number | undefined): string | undefined {
  return value !== undefined && value > 0 ? `${value}px` : undefined
}

function borderValue(
  border: ParagraphBorderStyle | undefined
): string | undefined {
  return border ? paragraphBorderToCss(border) : undefined
}

// paragraphDominantFontFamily() returns a normalized (lower-case) token. Walk
// the runs once more to keep the font's original spelling in the CSS stack.
function paragraphFontFamilyCss(
  paragraph: ParagraphNode
): string | undefined {
  const dominant = paragraphDominantFontFamily(paragraph)
  if (!dominant) {
    return undefined
  }

  for (const child of paragraph.children) {
    if (child.type !== "text" && child.type !== "form-field") {
      continue
    }
    const family = child.style?.fontFamily
    if (family && normalizeFontFamilyToken(family) === dominant) {
      return cssFontFamily(family)
    }
  }

  return cssFontFamily(dominant)
}

/**
 * CSS line-height for an OOXML paragraph spacing rule.
 *
 * - `exact` / `atLeast` use the explicit twips value as a pixel length.
 * - `auto` is a multiple of the paragraph's single line (240 twips per line),
 *   emitted as a unitless CSS line-height so it scales with the font size.
 *   Word multiplies the font's natural line (ascender + descender + line gap),
 *   so `w:line="240"` is ~1.22 for Calibri, not the raw twip ratio of 1; the
 *   paragraph's own measurement supplies the calibrated value. Multiples above
 *   one keep the raw ratio for now: calibrating them re-flows the page budget
 *   of documents paginated against the current ratio (`demo.docx` 9 -> 10
 *   pages), which needs its own change (#233 follow-up).
 * - no line rule/value leaves line-height inherited (CSS `normal`).
 */
export function paragraphLineHeightCss(
  spacing: ParagraphSpacing | undefined,
  paragraph?: ParagraphNode
): string | number | undefined {
  const lineTwips = spacing?.lineTwips
  if (!Number.isFinite(lineTwips) || (lineTwips as number) <= 0) {
    return undefined
  }

  const lineRule = spacing?.lineRule ?? "auto"
  if (lineRule === "exact" || lineRule === "atLeast") {
    return pixelValue(twipsToPixels(lineTwips))
  }

  const autoMultiple = resolveAutoLineSpacingMultiple(
    lineTwips,
    DEFAULT_PARAGRAPH_LINE_MULTIPLE
  )
  if (!paragraph || autoMultiple > 1) {
    // Callers without the paragraph node (style-only mapping) keep the raw
    // twip ratio; every rendered host passes its paragraph.
    return autoMultiple
  }

  // One line of Word's single spacing is the font's own line box. CSS needs the
  // measured value: the pagination estimate keeps a tighter heuristic for the
  // raw multiple, so the numbers are combined here instead.
  const baseFontPx = paragraphBaseFontSizePx(paragraph)
  const estimatedPx = estimateParagraphLineHeightPx(paragraph)
  const naturalPx = paragraphNaturalLineHeightPx(paragraph) * autoMultiple
  return Number((Math.max(estimatedPx, naturalPx) / baseFontPx).toFixed(3))
}

/**
 * Build the inline style object for one paragraph.
 *
 * Callers pass the numbering definitions from the document so list paragraphs
 * pick up the same effective indent the paginator measured.
 */
export function paragraphStyleToCss(
  paragraph: ParagraphNode,
  options: ParagraphStyleCssOptions = {}
): ParagraphCssStyle {
  const style = paragraph.style
  const spacing = style?.spacing
  const borders = style?.borders
  const indent = resolveListParagraphIndent(
    paragraph,
    options.numberingDefinitions
  )

  const leftIndentPx = Math.max(0, twipsToSignedPixels(indent?.leftTwips) ?? 0)
  const rightIndentPx = Math.max(
    0,
    twipsToSignedPixels(indent?.rightTwips) ?? 0
  )
  const firstLineIndentPx = twipsToSignedPixels(indent?.firstLineTwips)
  const hangingIndentPx = twipsToSignedPixels(indent?.hangingTwips)
  const textIndentPx =
    firstLineIndentPx !== undefined
      ? firstLineIndentPx
      : hangingIndentPx !== undefined
      ? -hangingIndentPx
      : undefined

  // Border "space" is the gap between the border stroke and the text. The
  // stroke itself comes from the border-* property, so together they equal the
  // border inset the pagination helpers budget for.
  const topBorderSpacePx = paragraphBorderPaddingPx(borders?.top)
  const rightBorderSpacePx = paragraphBorderPaddingPx(borders?.right)
  const bottomBorderSpacePx = paragraphBorderPaddingPx(borders?.bottom)
  const leftBorderSpacePx = paragraphBorderPaddingPx(borders?.left)

  // `bar` renders as a vertical rule beside quoted paragraphs; use it as the
  // left border when the paragraph has no explicit left border.
  const leftBorder = borders?.left ?? borders?.bar

  const fontFamily =
    paragraphFontFamilyCss(paragraph) ??
    cssFontFamily(DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY)

  // Automatic (HTML) spacing adds to the explicit `w:before` / `w:after`
  // exactly like the paginator's `paragraphBeforeSpacingPx`.
  const autoBeforeSpacingPx = Math.max(0, options.autoSpacingBeforePx ?? 0)
  const autoAfterSpacingPx = Math.max(0, options.autoSpacingAfterPx ?? 0)
  const explicitBeforeSpacingPx = twipsToPixels(spacing?.beforeTwips)
  const explicitAfterSpacingPx = twipsToPixels(spacing?.afterTwips)
  // A suppressed margin is emitted as "no margin" rather than `0px`: the
  // rendered gap is the same, and callers that read the style back keep the
  // difference between "no spacing" and "spacing that collapsed".
  const beforeSpacingPx =
    options.suppressSpacingBefore === true
      ? undefined
      : explicitBeforeSpacingPx === undefined && autoBeforeSpacingPx === 0
      ? undefined
      : (explicitBeforeSpacingPx ?? 0) + autoBeforeSpacingPx
  const afterSpacingPx =
    options.suppressSpacingAfter === true
      ? undefined
      : explicitAfterSpacingPx === undefined && autoAfterSpacingPx === 0
      ? undefined
      : (explicitAfterSpacingPx ?? 0) + autoAfterSpacingPx

  return {
    marginTop: precisePixelValue(beforeSpacingPx),
    marginBottom: precisePixelValue(afterSpacingPx),
    textAlign: style?.align,
    fontWeight: style?.headingLevel ? HEADING_FONT_WEIGHT : undefined,
    // Keep the DOM base font in sync with the measurement path so line breaks
    // computed by the paginator match the ones the browser produces.
    fontSize: `${paragraphBaseFontSizePx(paragraph)}px`,
    fontFamily,
    lineHeight: paragraphLineHeightCss(spacing, paragraph),
    paddingLeft: nonZeroPixelValue(leftIndentPx + (leftBorderSpacePx ?? 0)),
    paddingRight: nonZeroPixelValue(
      rightIndentPx + (rightBorderSpacePx ?? 0)
    ),
    paddingTop: nonZeroPixelValue(topBorderSpacePx),
    paddingBottom: nonZeroPixelValue(bottomBorderSpacePx),
    textIndent: pixelValue(textIndentPx),
    backgroundColor: style?.backgroundColor,
    borderTop: borderValue(borders?.top),
    borderRight: borderValue(borders?.right),
    borderBottom: borderValue(borders?.bottom),
    borderLeft: borderValue(leftBorder),
  }
}

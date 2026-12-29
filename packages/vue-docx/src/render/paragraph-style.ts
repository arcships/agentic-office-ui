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
  paragraphBorderVisible,
  paragraphDominantFontFamily,
  paragraphNaturalLineHeightPx,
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
  /**
   * Consecutive paragraphs with identical `w:pBdr` merge their shared top and
   * bottom edges into a single outer box (ECMA-376 Part 1 §17.3.1.24).
   */
  mergeBorderTop?: boolean
  mergeBorderBottom?: boolean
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
 *   so `w:line="240"` is ~1.22 for Calibri, not the raw twip ratio of 1, and
 *   `w:line="276"` (1.15) is ~1.32 for a 14 px body run rather than 1.15. Every
 *   auto multiple is calibrated against the paragraph's measured natural line,
 *   exactly like the pagination estimator (`estimateParagraphLineHeightPx`), so
 *   the rendered line box and the paginated one agree.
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
  if (!paragraph) {
    // Callers without the paragraph node (style-only mapping) keep the raw
    // twip ratio; every rendered host passes its paragraph.
    return autoMultiple
  }

  // Word's auto rule multiplies the font's own line box (ascender + descender
  // + line gap), never the em square. The pagination estimator already folds
  // the natural line in; combining both keeps the rendered pitch equal to the
  // paginated one for every multiple, not just single spacing.
  const baseFontPx = paragraphBaseFontSizePx(paragraph)
  const firstStyle = firstRunStyle(paragraph)
  const exactBaseFontPx =
    Number.isFinite(firstStyle?.fontSizePt) && (firstStyle?.fontSizePt as number) > 0
      ? ((firstStyle?.fontSizePt as number) * 96) / 72
      : baseFontPx
  const estimatedPx = estimateParagraphLineHeightPx(paragraph)
  const naturalPx = paragraphNaturalLineHeightPx(paragraph) * autoMultiple
  return Number((Math.max(estimatedPx, naturalPx) / exactBaseFontPx).toFixed(3))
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
  const effectiveTopBorder = options.mergeBorderTop ? undefined : borders?.top
  const effectiveBottomBorder = options.mergeBorderBottom
    ? paragraphBorderVisible(borders?.between)
      ? borders?.between
      : undefined
    : borders?.bottom
  const topBorderSpacePx = paragraphBorderPaddingPx(effectiveTopBorder)
  const rightBorderSpacePx = paragraphBorderPaddingPx(borders?.right)
  const bottomBorderSpacePx = paragraphBorderPaddingPx(effectiveBottomBorder)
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
    borderTop: borderValue(effectiveTopBorder),
    borderRight: borderValue(borders?.right),
    borderBottom: borderValue(effectiveBottomBorder),
    borderLeft: borderValue(leftBorder),
  }
}

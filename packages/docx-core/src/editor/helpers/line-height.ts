// Paragraph line-height estimation, font analysis, text-width measurement,
// and tab-stop resolution.
// Upstream editor.tsx: lines 8923-9340, 10056-10389.
//
// Ports the canonical `resolveParagraphFirstLineLeftTabStopsPx` (9310-9323)
// and `resolveParagraphFirstLineOriginPx` (9292-9308), the paragraph
// font-analysis cluster (8923-9157), canvas-backed text-width measurement
// (9165-9277), tab-stop helpers (9279-9340), pretext block-height helpers
// (10056-10202), and the auto-line-spacing / doc-grid / line-height estimators
// (10204-10389). The wrap-line-count cluster (9342-10054) and
// estimateParagraphHeightPx depend on pretext-integration / paragraph-tracked /
// style-block-css; those entry points land in the table-height / pretext-build
// modules which import from this one.

import type {
  FormFieldRunNode,
  ParagraphNode,
  TextRunNode
} from "../../engine/types";
import { twipsToPixels, TWIPS_PER_PIXEL } from "../../viewer/section-layout";
import { lineBoxHeightPx } from "../../viewer/pretext-layout";
import type { PretextVariableWidthLayout } from "../../viewer/pretext-layout";
import { textMeasurementGeneration } from "../../viewer/text-measurement-generation";
import {
  paragraphBaseFontSizePxByParagraph,
  paragraphDominantFontFamilyByParagraph,
  setCacheEntry,
  textWidthByFontAndValue
} from "./cache-utils";
import {
  DEFAULT_PARAGRAPH_FONT_SIZE_PT,
  DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY,
  DEFAULT_TAB_STOP_PX,
  MIN_AUTO_LINE_MULTIPLE,
  SCRIPT_FONT_SCALE,
  TEXT_MEASURE_CACHE_MAX_ENTRIES,
  WORD_AUTO_LINE_SCALE_BLEND_END_MULTIPLE,
  WORD_SINGLE_LINE_AUTO_SCALE,
  WORD_SINGLE_LINE_AUTO_SCALE_SANS,
  WORD_SINGLE_LINE_AUTO_SCALE_SERIF,
  WORD_EMPTY_PARAGRAPH_LINE_SCALE,
  WORD_EMPTY_PARAGRAPH_LINE_SCALE_SERIF,
  WORD_EMPTY_PARAGRAPH_LINE_SCALE_SANS,
  DEFAULT_PARAGRAPH_LINE_MULTIPLE
} from "./constants";
import { twipsToSignedPixels } from "./ooxml-helpers";
import { cssFontFamily } from "./style-to-css";
import { gdiAdvanceWidthPx } from "../../viewer/gdi-advances";
import { fontAdvanceWidthPx } from "../../viewer/font-advances";
import { fontVerticalMetrics } from "../../viewer/line-metrics";
import { resolveDocxFontFeatureSettings } from "../../viewer/font-features";
import {
  measuredFontSizePt,
  resolveDocxFontKerning
} from "../../viewer/font-kerning";
import {
  resolveDocxScriptFontFamily,
  segmentTextByDocxScriptFont,
  type DocxScriptFontSegment
} from "../../viewer/script-fonts";
import { firstRunStyle, formFieldDisplayValue } from "./paragraph-inspect";
import { isTableOfContentsParagraph } from "./paragraph-toc";
import {
  paragraphHasCheckboxFormField,
  paragraphHasOnlyWhitespaceText,
  paragraphIsFloatingImageAnchorOnly
} from "./paragraph-geometry";

// --- Paragraph font analysis (upstream 8923-9157) ---

export function paragraphDominantFontSizePt(
  paragraph: ParagraphNode
): number | undefined {
  const weightByFontSizePt = new Map<number, number>();

  const addWeight = (fontSizePt: number | undefined, weight: number): void => {
    if (
      !Number.isFinite(fontSizePt) ||
      (fontSizePt as number) <= 0 ||
      weight <= 0
    ) {
      return;
    }

    const key = Number((fontSizePt as number).toFixed(2));
    weightByFontSizePt.set(key, (weightByFontSizePt.get(key) ?? 0) + weight);
  };

  paragraph.children.forEach((child) => {
    if (child.type !== "text" && child.type !== "form-field") {
      return;
    }

    const text =
      child.type === "text"
        ? child.text.replace(/\u2063/g, "")
        : formFieldDisplayValue(child);
    const textWeight = Math.max(1, text.length);
    addWeight(child.style?.fontSizePt, textWeight);
  });

  if (weightByFontSizePt.size === 0) {
    return undefined;
  }

  let dominantFontSizePt: number | undefined;
  let dominantWeight = -1;

  for (const [fontSizePt, weight] of weightByFontSizePt) {
    if (
      weight > dominantWeight ||
      (weight === dominantWeight &&
        (dominantFontSizePt === undefined || fontSizePt > dominantFontSizePt))
    ) {
      dominantWeight = weight;
      dominantFontSizePt = fontSizePt;
    }
  }

  return dominantFontSizePt;
}

function exactParagraphBaseFontSizePx(paragraph: ParagraphNode): number {
  const dominantRunFontSizePt = paragraphDominantFontSizePt(paragraph);
  const fontSizePt =
    dominantRunFontSizePt && dominantRunFontSizePt > 0
      ? dominantRunFontSizePt
      : Number.isFinite(paragraph.style?.headingLevel)
      ? DEFAULT_PARAGRAPH_FONT_SIZE_PT +
        Math.max(0, 6 - (paragraph.style?.headingLevel ?? 6))
      : DEFAULT_PARAGRAPH_FONT_SIZE_PT;
  return Math.max(10, (fontSizePt * 96) / 72);
}

export function paragraphBaseFontSizePx(paragraph: ParagraphNode): number {
  const cached = paragraphBaseFontSizePxByParagraph.get(paragraph);
  if (cached !== undefined) {
    return cached;
  }

  const baseFontSizePx = Math.max(10, Math.round(exactParagraphBaseFontSizePx(paragraph)));
  paragraphBaseFontSizePxByParagraph.set(paragraph, baseFontSizePx);
  return baseFontSizePx;
}

export function normalizeFontFamilyToken(fontFamily?: string): string | undefined {
  if (!fontFamily) {
    return undefined;
  }

  const [firstToken] = fontFamily.split(",");
  const normalized = firstToken
    ?.trim()
    .replace(/^['"]+|['"]+$/g, "")
    .toLowerCase();
  return normalized || undefined;
}

export function paragraphDominantFontFamily(
  paragraph: ParagraphNode
): string | undefined {
  const cached = paragraphDominantFontFamilyByParagraph.get(paragraph);
  if (cached !== undefined) {
    return cached ?? undefined;
  }

  const weightByFamily = new Map<string, number>();
  const addWeight = (fontFamily: string | undefined, weight: number): void => {
    const normalizedFamily = normalizeFontFamilyToken(fontFamily);
    if (!normalizedFamily) {
      return;
    }

    const safeWeight = Math.max(1, Math.round(weight));
    weightByFamily.set(
      normalizedFamily,
      (weightByFamily.get(normalizedFamily) ?? 0) + safeWeight
    );
  };

  paragraph.children.forEach((child) => {
    if (child.type !== "text" && child.type !== "form-field") {
      return;
    }

    const text =
      child.type === "text"
        ? child.text.replace(/\u2063/g, "")
        : formFieldDisplayValue(child);
    addWeight(child.style?.fontFamily, text.length);
  });

  if (weightByFamily.size === 0) {
    paragraphDominantFontFamilyByParagraph.set(paragraph, null);
    return undefined;
  }

  let dominantFamily: string | undefined;
  let dominantWeight = -1;
  for (const [family, weight] of weightByFamily) {
    if (weight > dominantWeight) {
      dominantFamily = family;
      dominantWeight = weight;
    }
  }

  paragraphDominantFontFamilyByParagraph.set(paragraph, dominantFamily ?? null);
  return dominantFamily;
}

export function singleLineAutoScaleForFontFamily(fontFamily?: string): number {
  const normalized =
    normalizeFontFamilyToken(fontFamily) ?? fontFamily?.toLowerCase();
  if (!normalized) {
    return WORD_SINGLE_LINE_AUTO_SCALE;
  }

  if (
    normalized === "times roman" ||
    normalized === "times new roman" ||
    normalized === "cambria" ||
    normalized === "garamond" ||
    normalized === "georgia" ||
    normalized === "book antiqua" ||
    normalized === "palatino linotype"
  ) {
    return WORD_SINGLE_LINE_AUTO_SCALE_SERIF;
  }

  if (normalized === "arial") {
    return WORD_SINGLE_LINE_AUTO_SCALE_SANS;
  }

  return WORD_SINGLE_LINE_AUTO_SCALE;
}

export function emptyParagraphLineScaleForFontFamily(fontFamily?: string): number {
  const normalized =
    normalizeFontFamilyToken(fontFamily) ?? fontFamily?.toLowerCase();
  if (!normalized) {
    return WORD_EMPTY_PARAGRAPH_LINE_SCALE;
  }

  if (
    normalized === "times roman" ||
    normalized === "times new roman" ||
    normalized === "cambria" ||
    normalized === "garamond" ||
    normalized === "georgia" ||
    normalized === "book antiqua" ||
    normalized === "palatino linotype"
  ) {
    return WORD_EMPTY_PARAGRAPH_LINE_SCALE_SERIF;
  }

  if (normalized === "arial") {
    return WORD_EMPTY_PARAGRAPH_LINE_SCALE_SANS;
  }

  return WORD_EMPTY_PARAGRAPH_LINE_SCALE;
}

// A paragraph whose only content is whitespace and/or floating anchors lays
// out as one empty line at the mark font's natural metrics — floating
// objects never contribute to the line box.
export function paragraphRendersTextFreeLine(paragraph: ParagraphNode): boolean {
  return (
    paragraphHasOnlyWhitespaceText(paragraph) ||
    paragraphIsFloatingImageAnchorOnly(paragraph)
  );
}

export function paragraphContainsExplicitLineBreakText(
  paragraph: ParagraphNode
): boolean {
  return paragraph.children.some(
    (child) => child.type === "text" && /[\r\n]/.test(child.text)
  );
}

export function resolveParagraphSingleLineAutoScale(
  paragraph: ParagraphNode,
  fontFamily?: string
): number {
  if (paragraphRendersTextFreeLine(paragraph)) {
    return emptyParagraphLineScaleForFontFamily(fontFamily);
  }

  const baseScale = singleLineAutoScaleForFontFamily(fontFamily);
  return paragraphHasCheckboxFormField(paragraph)
    ? Math.max(1.08, baseScale)
    : baseScale;
}

// --- Text-width measurement (upstream 9165-9277) ---

export function estimatedGlyphWidthPx(character: string, fontSizePx: number): number {
  if (/\s/.test(character)) {
    return fontSizePx * 0.34;
  }
  if (/[A-Z]/.test(character)) {
    return fontSizePx * 0.66;
  }
  if (/[a-z]/.test(character)) {
    return fontSizePx * 0.55;
  }
  if (/[0-9]/.test(character)) {
    return fontSizePx * 0.57;
  }
  if (/[\u2e80-\u9fff\u3040-\u30ff\uac00-\ud7af]/.test(character)) {
    return fontSizePx;
  }

  return fontSizePx * 0.48;
}

export function fallbackMeasureTextWidthPx(text: string, fontSizePx: number): number {
  let widthPx = 0;
  for (const character of text) {
    widthPx += estimatedGlyphWidthPx(character, fontSizePx);
  }
  return widthPx;
}

export function resolveMeasureFontSizePx(
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): number {
  const runFontSizePx =
    Number.isFinite(style?.fontSizePt) && (style?.fontSizePt as number) > 0
      ? ((style?.fontSizePt as number) * 96) / 72
      : paragraphBaseFontPx;
  const verticalAlignScale =
    style?.verticalAlign === "superscript" ||
    style?.verticalAlign === "subscript"
      ? SCRIPT_FONT_SCALE
      : 1;
  return Math.max(8, Math.round(runFontSizePx * verticalAlignScale));
}

export function resolveMeasureFont(
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): string {
  // "M" is ASCII, so the ascii slot (or the first structured slot) names the
  // paragraph mark/strut font. An empty run still needs a measurable font.
  return resolveMeasureFontForText("M", style, paragraphBaseFontPx);
}

function resolveMeasureFontSizePxForSegment(
  segment: DocxScriptFontSegment,
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): number {
  const runFontSizePt =
    Number.isFinite(segment.fontSizePt) && (segment.fontSizePt as number) > 0
      ? (segment.fontSizePt as number)
      : Number.isFinite(style?.fontSizePt) && (style?.fontSizePt as number) > 0
      ? (style?.fontSizePt as number)
      : undefined;
  const runFontSizePx =
    runFontSizePt !== undefined
      ? (runFontSizePt * 96) / 72
      : paragraphBaseFontPx;
  const verticalAlignScale =
    style?.verticalAlign === "superscript" ||
    style?.verticalAlign === "subscript"
      ? SCRIPT_FONT_SCALE
      : 1;
  return Math.max(8, Math.round(runFontSizePx * verticalAlignScale));
}

/** Canvas font string for one resolved script segment. */
export function resolveMeasureFontForSegment(
  segment: DocxScriptFontSegment,
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): string {
  const fontStyle = style?.italic ? "italic" : "normal";
  const fontWeight = style?.bold ? "700" : "400";
  const fontSizePx = resolveMeasureFontSizePxForSegment(
    segment,
    style,
    paragraphBaseFontPx
  );
  const fontFamily =
    cssFontFamily(segment.fontFamily) ??
    cssFontFamily(style?.fontFamily, {
      eastAsia: style?.fontFamilyEastAsia,
      complexScript: style?.fontFamilyComplexScript
    }) ??
    cssFontFamily(DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY) ??
    '"Calibri", sans-serif';
  return `${fontStyle} normal ${fontWeight} ${fontSizePx}px ${fontFamily}`;
}

/**
 * Canvas font string for the first strong script in `text`. Callers that lay
 * out mixed-script runs should build one item per script segment instead.
 */
export function resolveMeasureFontForText(
  text: string,
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): string {
  if (!text) {
    return resolveMeasureFontForSegment(
      {
        text: "M",
        startOffset: 0,
        endOffset: 1,
        script: "ascii",
        fontFamily: resolveDocxScriptFontFamily(style, "ascii")
      },
      style,
      paragraphBaseFontPx
    );
  }
  const [segment] = segmentTextByDocxScriptFont(text, style);
  return segment
    ? resolveMeasureFontForSegment(segment, style, paragraphBaseFontPx)
    : resolveMeasureFontForSegment(
        {
          text: "M",
          startOffset: 0,
          endOffset: 1,
          script: "ascii",
          fontFamily: resolveDocxScriptFontFamily(style, "ascii")
        },
        style,
        paragraphBaseFontPx
      );
}

export function measureTextWidthPx(
  text: string,
  style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
  paragraphBaseFontPx: number
): number {
  if (!text) {
    return 0;
  }

  // GDI fast path: use font-file advances for known families (round 245).
  const gdiFamily = resolveDocxScriptFontFamily(style, "ascii");
  const gdiSize = style?.fontSizePt;
  if (gdiFamily && gdiSize) {
    const gdiWidth = gdiAdvanceWidthPx(
      gdiFamily,
      gdiSize,
      text,
      style?.bold === true,
      style?.italic === true
    );
    if (gdiWidth !== undefined) return gdiWidth;
  }

  const segments = segmentTextByDocxScriptFont(text, style);
  const featureSettings = resolveDocxFontFeatureSettings(style);
  const fontSignature = segments
    .map(
      (segment) =>
        `${segment.script}:${segment.fontFamily ?? ""}:${
          segment.fontSizePt ?? ""
        }`
    )
    .join("|");
  const fontKey = `${fontSignature}|kern=${
    style?.kerningMinFontSizePt ?? ""
  }|b=${style?.bold ? 1 : 0}|i=${style?.italic ? 1 : 0}|va=${
    style?.verticalAlign ?? ""
  }`;
  const characterSpacingPx = Number.isFinite(style?.characterSpacingTwips)
    ? (style?.characterSpacingTwips as number) / TWIPS_PER_PIXEL
    : 0;
  const characterScale =
    Number.isFinite(style?.characterScalePercent) &&
    (style?.characterScalePercent as number) > 0
      ? (style?.characterScalePercent as number) / 100
      : 1;
  const cacheKey = `${textMeasurementGeneration()}\u0000${fontKey}\u0000${featureSettings}\u0000${characterSpacingPx}\u0000${characterScale}\u0000${text}`;
  const cached = textWidthByFontAndValue.get(cacheKey);
  if (cached !== undefined) {
    return cached;
  }

  let measuredWidthPx = 0;
  for (const segment of segments) {
    if (!segment.text) continue;
    const font = resolveMeasureFontForSegment(
      segment,
      style,
      paragraphBaseFontPx
    );
    const fontKerning = resolveDocxFontKerning(
      style,
      measuredFontSizePt(font) ?? style?.fontSizePt
    );
    measuredWidthPx += fontAdvanceWidthPx(font, segment.text, {
      fontKerning,
      fontFeatureSettings: featureSettings
    });
  }

  if (characterSpacingPx !== 0 && text.length > 1) {
    measuredWidthPx += characterSpacingPx * Math.max(0, text.length - 1);
  }
  if (characterScale !== 1) {
    measuredWidthPx *= characterScale;
  }

  setCacheEntry(textWidthByFontAndValue, cacheKey, measuredWidthPx);
  while (textWidthByFontAndValue.size > TEXT_MEASURE_CACHE_MAX_ENTRIES) {
    const firstKey = textWidthByFontAndValue.keys().next().value as
      | string
      | undefined;
    if (!firstKey) {
      break;
    }
    textWidthByFontAndValue.delete(firstKey);
  }

  return measuredWidthPx;
}

// --- Tab-stop resolution (upstream 9279-9340) ---

export function resolveParagraphTabStopsPx(paragraph: ParagraphNode): number[] {
  const stopsPx = (paragraph.style?.tabStops ?? [])
    .map((tabStop) => twipsToPixels(tabStop.positionTwips))
    .filter(
      (value): value is number =>
        Number.isFinite(value) && (value as number) > 0
    )
    .map((value) => Math.round(value))
    .sort((left, right) => left - right);

  return stopsPx;
}

export function resolveParagraphFirstLineOriginPx(paragraph: ParagraphNode): number {
  const leftIndentPx = twipsToSignedPixels(paragraph.style?.indent?.leftTwips);
  const firstLineIndentPx = twipsToSignedPixels(
    paragraph.style?.indent?.firstLineTwips
  );
  const hangingIndentPx = twipsToSignedPixels(
    paragraph.style?.indent?.hangingTwips
  );
  const textIndentPx =
    firstLineIndentPx ??
    (Number.isFinite(hangingIndentPx) ? -(hangingIndentPx as number) : 0);

  return (
    (Number.isFinite(leftIndentPx) ? (leftIndentPx as number) : 0) +
    (Number.isFinite(textIndentPx) ? (textIndentPx as number) : 0)
  );
}

export function resolveParagraphFirstLineLeftTabStopsPx(
  paragraph: ParagraphNode
): number[] {
  const firstLineOriginPx = resolveParagraphFirstLineOriginPx(paragraph);
  return (paragraph.style?.tabStops ?? [])
    .filter((tabStop) => tabStop.alignment !== "right")
    .map((tabStop) => twipsToPixels(tabStop.positionTwips))
    .filter(
      (value): value is number =>
        Number.isFinite(value) && (value as number) > firstLineOriginPx + 0.5
    )
    .map((value) => Math.round(value - firstLineOriginPx))
    .sort((left, right) => left - right);
}

export function resolveNextTabStopPx(
  currentLineWidthPx: number,
  tabStopsPx: number[],
  defaultTabStopPx: number = DEFAULT_TAB_STOP_PX
): number {
  const nextExplicit = tabStopsPx.find(
    (stopPx) => stopPx > currentLineWidthPx + 0.5
  );
  if (nextExplicit !== undefined) {
    return nextExplicit;
  }

  const tabStepPx = Math.max(
    1,
    Math.round(
      Number.isFinite(defaultTabStopPx) && defaultTabStopPx > 0
        ? defaultTabStopPx
        : DEFAULT_TAB_STOP_PX
    )
  );
  const nextMultiple =
    Math.floor(Math.max(0, currentLineWidthPx) / tabStepPx + 1) * tabStepPx;
  return Math.max(tabStepPx, nextMultiple);
}

// --- Pretext block-height helpers (upstream 10056-10202) ---

export function pretextLayoutContentBottomPx(
  layout: PretextVariableWidthLayout
): number {
  if (layout.lines.length === 0) {
    return 0;
  }

  const lastLine = layout.lines[layout.lines.length - 1];
  return (
    (lastLine?.y ?? 0) +
    lineBoxHeightPx(lastLine, layout.lineHeightPx ?? 1)
  );
}

export function topAndBottomExclusionCanOverflowParagraphBox(
  layout: PretextVariableWidthLayout
): boolean {
  const containerWidthPx = Math.max(
    1,
    Math.round(layout.containerWidthPx ?? 0)
  );
  if (containerWidthPx <= 0 || layout.lines.length === 0) {
    return false;
  }

  return (layout.exclusions ?? []).some((exclusion) => {
    const left = Math.round(exclusion.left);
    const right = Math.round(exclusion.right);
    return left <= 0 && right >= containerWidthPx;
  });
}

export function wrappedPretextParagraphBlockHeightPx(
  layout: PretextVariableWidthLayout
): number {
  const contentBottomPx = pretextLayoutContentBottomPx(layout);
  if (topAndBottomExclusionCanOverflowParagraphBox(layout)) {
    return Math.max(1, contentBottomPx);
  }

  return Math.max(1, Math.round(layout.height));
}

export function resolvePretextLineRangeContentHeightPx(
  layout: PretextVariableWidthLayout,
  startLineIndex: number,
  endLineIndex: number
): number {
  if (layout.lines.length === 0) {
    return 0;
  }

  const lineHeightPx = Math.max(1, Math.round(layout.lineHeightPx ?? 1));
  const safeStart = Math.max(
    0,
    Math.min(Math.round(startLineIndex), layout.lines.length)
  );
  const safeEnd = Math.max(
    safeStart,
    Math.min(Math.round(endLineIndex), layout.lines.length)
  );
  if (safeEnd <= safeStart) {
    return 0;
  }

  const firstLineTopPx = layout.lines[safeStart]?.y ?? safeStart * lineHeightPx;
  const lastLine = layout.lines[safeEnd - 1];
  const lastLineTopPx = lastLine?.y ?? (safeEnd - 1) * lineHeightPx;
  return Math.max(
    1,
    Math.round(
      lastLineTopPx -
        firstLineTopPx +
        lineBoxHeightPx(lastLine, lineHeightPx)
    )
  );
}

export function resolveMaxPretextLineRangeEndIndexThatFits(
  layout: PretextVariableWidthLayout,
  startLineIndex: number,
  maxEndLineIndex: number,
  availableHeightPx: number
): number {
  const safeStart = Math.max(
    0,
    Math.min(Math.round(startLineIndex), layout.lines.length)
  );
  const safeMaxEnd = Math.max(
    safeStart,
    Math.min(Math.round(maxEndLineIndex), layout.lines.length)
  );
  const safeAvailableHeightPx = Math.max(0, Math.round(availableHeightPx));
  if (safeAvailableHeightPx <= 0 || safeMaxEnd <= safeStart) {
    return safeStart;
  }

  let low = safeStart;
  let high = safeMaxEnd;
  let bestEnd = safeStart;
  while (low <= high) {
    const mid = Math.floor((low + high) / 2);
    const candidateHeightPx = resolvePretextLineRangeContentHeightPx(
      layout,
      safeStart,
      mid
    );
    if (candidateHeightPx <= safeAvailableHeightPx) {
      bestEnd = mid;
      low = mid + 1;
      continue;
    }
    high = mid - 1;
  }

  return bestEnd;
}

// --- Auto-line-spacing / doc-grid / line-height estimation (upstream 10204-10389) ---

export function resolveAutoLineSpacingMultiple(
  lineTwips: number | undefined,
  fallbackMultiple: number
): number {
  if (!Number.isFinite(lineTwips)) {
    return Math.max(MIN_AUTO_LINE_MULTIPLE, fallbackMultiple);
  }

  return Math.max(MIN_AUTO_LINE_MULTIPLE, (lineTwips as number) / 240);
}

export function autoLineHeightScaleForMultiple(
  multiple: number,
  singleLineScale: number
): number {
  const safeSingleLineScale = Math.max(
    MIN_AUTO_LINE_MULTIPLE,
    Number.isFinite(singleLineScale)
      ? singleLineScale
      : WORD_SINGLE_LINE_AUTO_SCALE
  );
  if (!Number.isFinite(multiple)) {
    return safeSingleLineScale;
  }

  if (multiple <= 1) {
    return safeSingleLineScale;
  }

  if (multiple >= WORD_AUTO_LINE_SCALE_BLEND_END_MULTIPLE) {
    return 1;
  }

  const blendProgress =
    (multiple - 1) / (WORD_AUTO_LINE_SCALE_BLEND_END_MULTIPLE - 1);
  return Number(
    (safeSingleLineScale + (1 - safeSingleLineScale) * blendProgress).toFixed(4)
  );
}

export function calibrateAutoLineSpacingMultiple(
  multiple: number,
  fontFamily?: string,
  singleLineScaleOverride?: number
): number {
  const normalizedMultiple = Math.max(MIN_AUTO_LINE_MULTIPLE, multiple);
  const singleLineScale =
    singleLineScaleOverride ?? singleLineAutoScaleForFontFamily(fontFamily);
  return Math.max(
    MIN_AUTO_LINE_MULTIPLE,
    Number(
      (
        normalizedMultiple *
        autoLineHeightScaleForMultiple(normalizedMultiple, singleLineScale)
      ).toFixed(3)
    )
  );
}

export function paragraphDocGridSnapState(
  paragraph: ParagraphNode
): "inherit" | "snap" | "disable" {
  const sourceXml = paragraph.sourceXml ?? "";
  if (!sourceXml) {
    return "inherit";
  }

  const paragraphPropertiesXml =
    sourceXml.match(/<w:pPr\b[\s\S]*?<\/w:pPr>/i)?.[0] ??
    sourceXml.match(/<w:pPr\b[^>]*\/>/i)?.[0] ??
    "";
  if (!paragraphPropertiesXml) {
    return "inherit";
  }

  const snapToGridTag =
    paragraphPropertiesXml.match(/<w:snapToGrid\b[^>]*\/?>/i)?.[0] ?? "";
  if (!snapToGridTag) {
    return "inherit";
  }

  const valueMatch = snapToGridTag
    .match(/\bw:val="([^"]+)"/i)?.[1]
    ?.trim()
    .toLowerCase();
  if (!valueMatch) {
    return "snap";
  }

  return valueMatch === "0" || valueMatch === "false" || valueMatch === "off"
    ? "disable"
    : "snap";
}

export function resolveParagraphDocGridLinePitchPx(
  paragraph: ParagraphNode,
  docGridLinePitchPx?: number,
  disableDocGridSnap = false
): number | undefined {
  const docGridSnapState = paragraphDocGridSnapState(paragraph);
  if (
    disableDocGridSnap ||
    docGridSnapState === "disable" ||
    !Number.isFinite(docGridLinePitchPx) ||
    (docGridLinePitchPx as number) <= 0
  ) {
    return undefined;
  }

  return Math.max(1, docGridLinePitchPx as number);
}

/**
 * Word's single line for Calibri/Carlito is 2500/2048 em: ascender + descender
 * + line gap. Canvas measurement can report a smaller box for the Carlito
 * alias, so this value is a floor (upstream parity).
 */
const CALIBRI_NATURAL_LINE_HEIGHT_EM = 2500 / 2048

/** Canvas font string for a paragraph's dominant family at `fontSizePx`. */
function measureFontForFamily(
  paragraph: ParagraphNode,
  fontSizePx: number,
  fontFamily?: string
): string {
  const style = firstRunStyle(paragraph);
  const fontStyle = style?.italic ? "italic" : "normal";
  const fontWeight = style?.bold ? "700" : "400";
  const fontVariant = style?.smallCaps && !style.caps ? "small-caps" : "normal";
  const resolvedFamily =
    cssFontFamily(fontFamily ?? style?.fontFamily) ??
    cssFontFamily(DEFAULT_UNSPECIFIED_DOCX_FONT_FAMILY) ??
    '"Calibri", sans-serif';
  return `${fontStyle} ${fontVariant} ${fontWeight} ${fontSizePx}px ${resolvedFamily}`;
}

/**
 * Natural single-line height of the paragraph's dominant font, in pixels.
 *
 * Word's auto line rule multiplies the font's own line (ascender, descender and
 * line gap), not the em square: `w:line="240" w:lineRule="auto"` renders a
 * 26 pt Calibri run at 42.3 px, where CSS `line-height: 1` would give 34.7 px.
 * The box is measured from the font so a fallback face keeps its own metrics.
 */
export function paragraphNaturalLineHeightPx(
  paragraph: ParagraphNode
): number {
  const exactFontPx = exactParagraphBaseFontSizePx(paragraph);
  const fontFamily = paragraphDominantFontFamily(paragraph);
  const { ascentPx, descentPx } = fontVerticalMetrics(
    measureFontForFamily(paragraph, exactFontPx, fontFamily)
  );
  const measured = ascentPx + descentPx;
  const natural =
    normalizeFontFamilyToken(fontFamily) === "calibri"
      ? Math.max(measured, exactFontPx * CALIBRI_NATURAL_LINE_HEIGHT_EM)
      : measured;
  return Math.max(1, natural);
}

/**
 * Single-line height factors measured from the recording Word environment
 * (16.0.20625, en-US locale on a zh-CN host; see
 * `output/acceptance/ea-line-calibration/`, round 228). Word derives the line
 * height from every font slot a paragraph exposes — including the East Asian
 * slot — and applies the auto multiple linearly. Chromium's canvas metrics
 * report much smaller boxes for the same CJK faces, so the calibrated factors
 * must win.
 */
const WORD_SINGLE_LINE_EM_BY_FAMILY: Record<string, number> = {
  calibri: 1.2273,
  "calibri bold": 1.2273,
  "calibri italic": 1.2273,
  "calibri light": 1.2207,
  cambria: 1.1591,
  "cambria bold": 1.1591,
  // Arial's sTypo/canvas single-line height (~1.0625-1.0884) avoids the
  // oversized usWinAscent+usWinDescent (1.1172) inflation seen on 0117/0229/0309/1541.
  arial: 1.0625,
  "arial bold": 1.0625,
  "arial italic": 1.0625,
  "arial unicode ms": 1.0625,
  arialmt: 1.0625,
  helvetica: 1.0625,
  "helvetica neue": 1.0625,
  "helvetica neue lt std": 1.0625,
  "helvetica neue lt com": 1.0625,
  "segoe ui": 1.3125,
  tahoma: 1.1875,
  verdana: 1.1875,
  georgia: 1.1362,
  "courier new": 1.125,
  courier: 1.125,
  consolas: 1.1709,
  "trebuchet ms": 1.1611,
  trebuchetms: 1.1611,
  corbel: 1.2075,
  simsun: 1.2955,
  nsimsun: 1.2955,
  "宋体": 1.2955,
  "新宋体": 1.2955,
  simhei: 1.2955,
  "黑体": 1.2955,
  fangsong: 1.2955,
  "仿宋": 1.2955,
  "仿宋_gb2312": 1.2955,
  dengxian: 1.3636,
  "等线": 1.3636,
  "等線": 1.3636,
  "microsoft yahei": 1.7143,
  "微软雅黑": 1.7143,
  "microsoft jhenghei": 1.7366,
  "微軟正黑體": 1.7366,
  "dfkai-sb": 1.1875,
  "標楷體": 1.1875,
  "times new roman": 1.1544,
  "times new roman bold": 1.1544,
  "times new roman italic": 1.1544,
  times: 1.1544,
  "times roman": 1.1544,
  pmingliu: 1.2955,
  mingliu: 1.2955,
  "新細明體": 1.2955,
  "細明體": 1.2955,
  // KaiTi_GB2312 is not installed on the recording host; Word substitutes a
  // CJK fallback with Microsoft YaHei metrics (SA8000 line-level probe: 12pt →
  // 20.5pt line, 12 × 1.7143; round 300).
  "kaiti_gb2312": 1.7143,
  "楷体_gb2312": 1.7143,
  kaiti: 1.3,
  "楷体": 1.3,
};

export function wordSingleLineEmForParagraph(
  paragraph: ParagraphNode
): number | undefined {
  const dominant = normalizeFontFamilyToken(
    paragraphDominantFontFamily(paragraph)
  );
  const latinEm = dominant
    ? WORD_SINGLE_LINE_EM_BY_FAMILY[dominant]
    : undefined;
  // The line height follows the face the paragraph's characters actually
  // render in (the dominant family, which for CJK text is the East Asian
  // font). A SimSun slot assigned alongside Latin runs does not inflate
  // pure-Latin lines: CCU_article pins its Word pitch at the Latin factor,
  // and slot-based rules over-paginated it by 3 pages (round 230).
  return latinEm ?? undefined;
}

export function estimateParagraphLineHeightPx(
  paragraph: ParagraphNode,
  docGridLinePitchPx?: number,
  disableDocGridSnap = false
): number {
  const lineTwips = paragraph.style?.spacing?.lineTwips;
  const lineRule = paragraph.style?.spacing?.lineRule ?? "auto";
  const docGridMinimumLineHeightPx = resolveParagraphDocGridLinePitchPx(
    paragraph,
    docGridLinePitchPx,
    disableDocGridSnap
  );
  const baseFontPx = exactParagraphBaseFontSizePx(paragraph);
  const roundedBaseFontPx = paragraphBaseFontSizePx(paragraph);
  const baseFontFamily = paragraphDominantFontFamily(paragraph);
  const singleLineScale = resolveParagraphSingleLineAutoScale(
    paragraph,
    baseFontFamily
  );
  const defaultLineMultiple = isTableOfContentsParagraph(paragraph)
    ? 1.05
    : DEFAULT_PARAGRAPH_LINE_MULTIPLE;
  // Word's single spacing is one font line (ascent + descent), not one em: a
  // 12 pt run needs ~18.4 px, while `baseFontPx * 1` only gives 16 px and makes
  // every single-spaced paragraph paginate short.
  const naturalLineHeightPx = paragraphNaturalLineHeightPx(paragraph);
  const normalLineHeightPx = Math.max(
    1,
    naturalLineHeightPx,
    Math.round(
      roundedBaseFontPx *
        calibrateAutoLineSpacingMultiple(
          DEFAULT_PARAGRAPH_LINE_MULTIPLE,
          baseFontFamily,
          singleLineScale
        )
    )
  );

  const wordSingleLineEm = wordSingleLineEmForParagraph(paragraph);
  const wordSingleLineHeightPx =
    wordSingleLineEm === undefined
      ? 0
      : Math.max(1, baseFontPx * wordSingleLineEm);

  if (lineRule !== "auto" && Number.isFinite(lineTwips)) {
    const explicitLineHeightPx = Math.max(1, twipsToPixels(lineTwips) ?? 1);
    if (lineRule === "exact") {
      return explicitLineHeightPx;
    }

    return Math.max(
      explicitLineHeightPx,
      wordSingleLineHeightPx,
      normalLineHeightPx,
      docGridMinimumLineHeightPx ?? 0
    );
  }

  const resolvedAutoMultiple = resolveAutoLineSpacingMultiple(
    lineTwips,
    defaultLineMultiple
  );
  // A text-free paragraph renders exactly one line at the mark font's natural
  // metrics, and an explicit auto multiple scales that natural line (Word
  // semantics). The wrapped-text blend toward bare font-size lines exists to
  // offset wrapped-line overcounting, which cannot happen here.
  const multiple = paragraphRendersTextFreeLine(paragraph)
    ? Math.max(
        MIN_AUTO_LINE_MULTIPLE,
        Number((resolvedAutoMultiple * singleLineScale).toFixed(3))
      )
    : calibrateAutoLineSpacingMultiple(
        resolvedAutoMultiple,
        baseFontFamily,
        singleLineScale
      );
  // East Asian "lines" document grids take precedence over the auto multiple:
  // Word snaps every line up to whole grid rows (nthu_article pitches
  // quantize to 24 px multiples) instead of multiplying first.
  if (docGridMinimumLineHeightPx) {
    const gridSingleLineHeightPx = Math.max(
      1,
      naturalLineHeightPx,
      wordSingleLineHeightPx,
      Math.round(baseFontPx),
    );
    const gridRows = Math.ceil(gridSingleLineHeightPx / docGridMinimumLineHeightPx);
    const gridLineHeightPx = gridRows * docGridMinimumLineHeightPx;
    const minimumReadableAutoLineHeightPx = paragraph.style?.numbering
      ? Math.ceil(baseFontPx)
      : 0;
    return Math.max(gridLineHeightPx, minimumReadableAutoLineHeightPx);
  }
  const autoLineHeightPx = Math.max(
    1,
    naturalLineHeightPx,
    Math.round(baseFontPx * multiple),
    // Word applies the auto multiple linearly on top of the calibrated single
    // line (round 228), which the canvas metrics of the rendered host under-
    // report for CJK faces. The calibrated factor replaces the blend
    // calibration — it must pair with the RAW multiple, not the blended one.
    // Not rounded: Word keeps sub-pixel line heights (13.333 × 1.1544 × 1.15 =
    // 17.70 for 10pt TNR at 1.15 lines).
    wordSingleLineHeightPx * resolvedAutoMultiple,
    // Families outside the calibration table (e.g. Source Sans Pro in OSCAR
    // WARD) have no em factor; Word still multiplies their natural single line
    // by the auto multiple (10pt × 1.2 line → 19.2px, not 16px).
    wordSingleLineEm === undefined
      ? Math.round(naturalLineHeightPx * resolvedAutoMultiple)
      : 0
  );
  const minimumReadableAutoLineHeightPx = paragraph.style?.numbering
    ? Math.ceil(baseFontPx)
    : 0;
  return Math.max(
    autoLineHeightPx,
    minimumReadableAutoLineHeightPx,
    docGridMinimumLineHeightPx ?? 0
  );
}

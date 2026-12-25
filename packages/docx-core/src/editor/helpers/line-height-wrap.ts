// Paragraph line wrapping estimation and line-count calculation.
// Upstream editor.tsx: lines 9342-10054.
//
// Ports `estimateWrappedLineCountForParagraph` (9658-9934) and
// `paragraphLineCountWithinWidth` (9982-10054). These live in a
// separate file to keep line-height.ts within the ≤1000-line limit.
//
// Note: The upstream tab-leader fast path (estimateTabLeaderWrappedLineCountForParagraph)
// is not yet ported; tab-leader paragraphs fall through to the general
// character-by-character wrapping path.

import type {
  NumberingDefinitionSet,
  ParagraphNode,
  TextRunNode,
  FormFieldRunNode,
} from "../../engine/types";
import {
  buildParagraphPretextLayoutSource,
  layoutParagraphPretextSource,
  resolveUniformPretextSourceTypography,
  pretextWordBreakModeForText,
} from "./pretext-build";
import {
  measurePretextPlainTextLineCount,
} from "../../viewer/pretext-layout";
import { textMeasurementGeneration } from "../../viewer/text-measurement-generation";
import {
  estimateParagraphLineHeightPx,
  measureTextWidthPx,
  paragraphBaseFontSizePx,
  paragraphContainsExplicitLineBreakText,
  resolveNextTabStopPx,
  resolveParagraphTabStopsPx,
} from "./line-height";
import {
  paragraphAnchoredTabLayout,
  paragraphUsesTabLeaders,
} from "./field-helpers";
import { formFieldDisplayValue } from "./paragraph-inspect";
import { isTableOfContentsParagraph } from "./paragraph-toc";
import { paragraphHasExplicitColumnBreak } from "./paragraph-tracked";
import {
  shouldRenderAbsoluteFloatingImage,
  shouldRenderWrappedFloatingImage,
  paragraphAvailableTextWidthPx,
  paragraphFirstLineIndentReductionPx,
} from "./paragraph-geometry";
import { resolveParagraphDualWrappedTextLayout } from "./pretext-measure";
import { resolveListParagraphIndent } from "./xml-parsing-extra";
import { twipsToSignedPixels } from "./ooxml-helpers";
import { resolveNumberingMarkerBoxWidthPx } from "./style-to-css";
import {
  PAGE_OVERFLOW_TOLERANCE_PX,
} from "./constants";
import {
  allowsWrappedLeftTabRefit,
  resolveDefaultTabStopPx,
  type DocumentLayoutDefaults,
} from "../../engine/layout-defaults";

// ── Wrapped line count cache ──

const wrappedLineCountByParagraph = new WeakMap<
  ParagraphNode,
  Map<number | string, number>
>();

function cachedWrappedLineCountForParagraph(
  paragraph: ParagraphNode,
  widthKey: number | string
): number | undefined {
  return wrappedLineCountByParagraph.get(paragraph)?.get(widthKey);
}

function rememberWrappedLineCountForParagraph(
  paragraph: ParagraphNode,
  widthKey: number | string,
  lineCount: number
): number {
  let countsByWidth = wrappedLineCountByParagraph.get(paragraph);
  if (!countsByWidth) {
    countsByWidth = new Map<number | string, number>();
    wrappedLineCountByParagraph.set(paragraph, countsByWidth);
  }
  countsByWidth.set(widthKey, lineCount);
  return lineCount;
}

// ── Line wrapping estimator ──

function estimateWrappedLineCountForParagraph(
  paragraph: ParagraphNode,
  availableWidthPx: number,
  firstLineAvailableWidthPx?: number,
  layoutDefaults?: DocumentLayoutDefaults
): number {
  const paragraphBaseFontPx = paragraphBaseFontSizePx(paragraph);
  const maxLineWidthPx = Math.max(
    paragraphBaseFontPx * 2,
    Math.round(availableWidthPx)
  );
  const firstLineMaxWidthPx =
    Number.isFinite(firstLineAvailableWidthPx) &&
    (firstLineAvailableWidthPx as number) > 0
      ? Math.max(
          paragraphBaseFontPx * 2,
          Math.round(firstLineAvailableWidthPx as number)
        )
      : maxLineWidthPx;
  const defaultTabStopPx = resolveDefaultTabStopPx(
    layoutDefaults?.defaultTabStopTwips
  );
  const widthCacheKey: number | string =
    firstLineMaxWidthPx === maxLineWidthPx
      ? maxLineWidthPx
      : `${maxLineWidthPx}|${firstLineMaxWidthPx}`;
  // Width keys are cached per paragraph; include the font-measurement
  // generation so a line count measured before a web font loaded is retired,
  // and the document tab grid because it changes where tabs land.
  const cacheKey = `${textMeasurementGeneration()}:${defaultTabStopPx}:${widthCacheKey}`;
  const cachedLineCount = cachedWrappedLineCountForParagraph(
    paragraph,
    cacheKey
  );
  if (cachedLineCount !== undefined) {
    return cachedLineCount;
  }

  const rememberLineCount = (lineCount: number): number =>
    rememberWrappedLineCountForParagraph(
      paragraph,
      cacheKey,
      Math.max(1, Math.round(lineCount))
    );
  const rawTabStopsPx = resolveParagraphTabStopsPx(paragraph);
  // OOXML w:tab/@w:pos is measured from the page margin; the wrap loop
  // measures from the line origin (left indent, or the first-line origin for
  // line 1 after firstLine/hanging). Subtract the origin so tab stops land
  // where Word places them (CCU TOC2: right tab 576px with left indent 49px).
  const indentTwips = paragraph.style?.indent;
  const tabLeftPx = Math.max(0, twipsToSignedPixels(indentTwips?.leftTwips) ?? 0);
  const tabHangingPx = twipsToSignedPixels(indentTwips?.hangingTwips);
  const tabFirstLinePx = twipsToSignedPixels(indentTwips?.firstLineTwips);
  const tabFirstDeltaPx =
    tabFirstLinePx ?? (tabHangingPx ? -tabHangingPx : 0);
  const tabFirstOriginPx = Math.max(0, tabLeftPx + (tabFirstDeltaPx || 0));
  const tabStopsBodyPx = rawTabStopsPx
    .map((v) => v - tabLeftPx)
    .filter((v) => v > 0)
    .sort((l, r) => l - r);
  const tabStopsFirstLinePx = rawTabStopsPx
    .map((v) => v - tabFirstOriginPx)
    .filter((v) => v > 0)
    .sort((l, r) => l - r);
  const tabStopsPx = tabStopsBodyPx;
  const wrappedLeftTabRefitPx = allowsWrappedLeftTabRefit(paragraph.style?.tabStops)
    ? Math.min(maxLineWidthPx, defaultTabStopPx)
    : 0;
  const useTabLeaderLayout = paragraphUsesTabLeaders(paragraph);
  const anchoredTabLayout = paragraphAnchoredTabLayout(paragraph);
  const useCenterRightTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "center-right";
  const useCenterTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "center";
  const useRightTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "right";
  const useAnchoredTabLayout =
    useCenterRightTabLayout || useCenterTabLayout || useRightTabLayout;
  const paragraphEligibleForPlainPretextLineCount =
    !paragraph.style?.indent &&
    firstLineMaxWidthPx === maxLineWidthPx &&
    !paragraphContainsExplicitLineBreakText(paragraph);

  // Fast path: pretext-powered line count for plain paragraphs
  if (
    paragraphEligibleForPlainPretextLineCount &&
    !useTabLeaderLayout &&
    !useAnchoredTabLayout
  ) {
    const pretextPlainLineCount = (() => {
      const pretextSource = buildParagraphPretextLayoutSource(paragraph, {
        defaultTabStopPx,
        maxLineWidthPx,
        wrappedLeftTabRefit: allowsWrappedLeftTabRefit(paragraph.style?.tabStops),
      });
      if (!pretextSource) {
        return undefined;
      }

      // Uniform-typography paragraphs use arithmetic wrapping over cached
      // segment widths (no per-line string allocations). Kerning and feature
      // settings must match too: the fast path must measure the same face as
      // the DOM and the per-run rich layout.
      const uniformTypography = resolveUniformPretextSourceTypography(
        paragraph,
        pretextSource
      );
      if (uniformTypography !== undefined) {
        const fastLineCount = measurePretextPlainTextLineCount(
          pretextSource.text,
          uniformTypography.font,
          maxLineWidthPx,
          {
            wordBreak: pretextWordBreakModeForText(pretextSource.text),
            fontKerning: uniformTypography.fontKerning,
            fontFeatureSettings: uniformTypography.fontFeatureSettings,
          }
        );
        if (fastLineCount !== undefined) {
          return fastLineCount;
        }
      }

      const lineHeightPx = estimateParagraphLineHeightPx(paragraph);
      const layout = layoutParagraphPretextSource(
        paragraph,
        pretextSource,
        maxLineWidthPx,
        lineHeightPx,
        []
      );
      return layout?.lineCount;
    })();
    if (pretextPlainLineCount) {
      return rememberLineCount(pretextPlainLineCount);
    }
  }

  // General character-by-character wrapping path
  let lineCount = 1;
  let currentLineWidthPx = 0;
  let hasVisibleContent = false;

  // The first line keeps a hanging indent's extra room (minus any list marker
  // box); subsequent lines wrap within the regular indented width.
  const currentMaxLineWidthPx = (): number =>
    lineCount === 1 ? firstLineMaxWidthPx : maxLineWidthPx;

  const advanceByTextToken = (
    token: string,
    style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined
  ): void => {
    const tokenWidthPx = measureTextWidthPx(token, style, paragraphBaseFontPx);
    if (
      token.trim().length > 0 &&
      currentLineWidthPx > 0 &&
      currentLineWidthPx + tokenWidthPx > currentMaxLineWidthPx()
    ) {
      lineCount += 1;
      currentLineWidthPx = 0;
    }

    if (tokenWidthPx <= currentMaxLineWidthPx()) {
      currentLineWidthPx = Math.min(
        currentMaxLineWidthPx(),
        currentLineWidthPx + tokenWidthPx
      );
      return;
    }

    for (const character of token) {
      const characterWidthPx = measureTextWidthPx(
        character,
        style,
        paragraphBaseFontPx
      );
      if (
        currentLineWidthPx > 0 &&
        currentLineWidthPx + characterWidthPx > currentMaxLineWidthPx()
      ) {
        lineCount += 1;
        currentLineWidthPx = 0;
      }
      currentLineWidthPx = Math.min(
        currentMaxLineWidthPx(),
        currentLineWidthPx + characterWidthPx
      );
    }
  };

  const commitToken = (
    token: string,
    style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined
  ): void => {
    if (token.length === 0 || token === "\r") {
      return;
    }

    hasVisibleContent = true;
    if (token === "\n" || token === "\r\n") {
      lineCount += 1;
      currentLineWidthPx = 0;
      return;
    }

    if (token === "\t") {
      if (useTabLeaderLayout) {
        // Tab-leader layout renders right-side zones independently;
        // fall through to treat as regular tab for now.
        const nextTabStopPx = resolveNextTabStopPx(
          currentLineWidthPx,
          lineCount === 1 ? tabStopsFirstLinePx : tabStopsPx,
          defaultTabStopPx
        );
        if (
          nextTabStopPx > currentMaxLineWidthPx() + PAGE_OVERFLOW_TOLERANCE_PX &&
          currentLineWidthPx > 0
        ) {
          lineCount += 1;
          currentLineWidthPx = 0;
        } else {
          currentLineWidthPx = Math.min(currentMaxLineWidthPx(), nextTabStopPx);
        }
        return;
      }

      if (useAnchoredTabLayout) {
        currentLineWidthPx = Math.min(
          maxLineWidthPx,
          Math.max(currentLineWidthPx, maxLineWidthPx - 1)
        );
        return;
      }

      const nextTabStopPx = resolveNextTabStopPx(
        currentLineWidthPx,
        lineCount === 1 ? tabStopsFirstLinePx : tabStopsPx,
        defaultTabStopPx
      );
      if (
        nextTabStopPx > currentMaxLineWidthPx() + PAGE_OVERFLOW_TOLERANCE_PX &&
        currentLineWidthPx > 0
      ) {
        lineCount += 1;
        // A wrapped left tab re-aligns to the first default stop of the new
        // line instead of collapsing (Word's wrapped-tab behaviour). The
        // renderer lets the spacer wrap inline, so the estimate stays on the
        // conservative side: it never claims less width than the DOM uses.
        currentLineWidthPx = wrappedLeftTabRefitPx;
      } else {
        currentLineWidthPx = Math.min(currentMaxLineWidthPx(), nextTabStopPx);
      }
      return;
    }

    advanceByTextToken(token, style);
  };

  for (const child of paragraph.children) {
    if (child.type === "image") {
      if (
        shouldRenderAbsoluteFloatingImage(child) ||
        shouldRenderWrappedFloatingImage(child)
      ) {
        continue;
      }
      const inlineImageWidthPx = Math.max(
        1,
        Math.round(child.widthPx ?? child.heightPx ?? 24)
      );
      hasVisibleContent = true;
      if (
        currentLineWidthPx > 0 &&
        currentLineWidthPx + inlineImageWidthPx > maxLineWidthPx
      ) {
        lineCount += 1;
        currentLineWidthPx = 0;
      }
      currentLineWidthPx = Math.min(
        maxLineWidthPx,
        currentLineWidthPx + inlineImageWidthPx
      );
      continue;
    }

    // Drawing objects and equations are measured by the DOM; this estimate only
    // accumulates text runs and form fields.
    if (child.type !== "text" && child.type !== "form-field") {
      continue;
    }

    const text =
      child.type === "text" ? child.text : formFieldDisplayValue(child);
    if (!text) {
      continue;
    }

    const tokens = text.match(/(\r\n|\n|\t|[^\S\r\n\t]+|[^\s\r\n\t]+)/g) ?? [];
    for (const token of tokens) {
      // Use the child's style for text runs; form-field style comes from
      // its own style field (same TextStyle shape).
      const style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined =
        child.type === "text" ? child.style : child.style;
      commitToken(token, style);
    }
  }

  return rememberLineCount(hasVisibleContent ? lineCount : 1);
}

// ── Paragraph line count within available width ──

export function paragraphLineCountWithinWidth(
  paragraph: ParagraphNode,
  availableWidthPx?: number,
  numberingDefinitions?: NumberingDefinitionSet,
  layoutDefaults?: DocumentLayoutDefaults
): number {
  const textContent = paragraph.children
    .map((child) => {
      if (child.type === "text") {
        return child.text;
      }
      if (child.type === "form-field") {
        return formFieldDisplayValue(child);
      }
      return "";
    })
    .join("");
  if (!textContent) {
    return 1;
  }
  if (
    paragraphHasExplicitColumnBreak(paragraph) &&
    /^[\n\r]+$/.test(textContent)
  ) {
    // A paragraph that holds only a column break renders as the break line in
    // the current column; Word does not add a second blank line for it
    // (CCU sec26 column-break paragraphs: 2 lines -> 1).
    return 1;
  }

  if (!Number.isFinite(availableWidthPx) || (availableWidthPx as number) <= 0) {
    return Math.max(1, textContent.split(/\r?\n/).length);
  }

  const effectiveWidthPx = paragraphAvailableTextWidthPx(
    paragraph,
    availableWidthPx as number,
    numberingDefinitions
  );
  const dualWrappedLayout = resolveParagraphDualWrappedTextLayout(
    paragraph,
    effectiveWidthPx,
    estimateParagraphLineHeightPx(paragraph)
  );
  if (dualWrappedLayout) {
    return dualWrappedLayout.layout.lineCount;
  }

  // A hanging indent only narrows lines after the first, so the first line
  // keeps the hanging offset as extra room. Numbered list paragraphs render an
  // inline marker box at the start of that first line, which consumes part (or
  // all) of that extra room before the paragraph text begins.
  const resolvedIndent = resolveListParagraphIndent(
    paragraph,
    numberingDefinitions
  );
  const hangingIndentPx = twipsToSignedPixels(resolvedIndent?.hangingTwips);
  const firstLineHangingBonusPx =
    Number.isFinite(hangingIndentPx) && (hangingIndentPx as number) > 0
      ? (hangingIndentPx as number)
      : 0;
  // TOC field entries carry a TOC style numbering reference (numId) that Word
  // does not render; reserving a marker box would narrow the first line
  // (CCU TOC2: 36px reserve pushed "研究背景\t1" to 2 lines vs Word 1).
  const numberingMarkerReservePx =
    (paragraph.style?.numbering?.numId ?? 0) > 0 &&
    !isTableOfContentsParagraph(paragraph)
      ? resolveNumberingMarkerBoxWidthPx(
          paragraph,
          numberingDefinitions
        ) ?? 0
      : 0;
  const firstLineWidthPx = Math.max(
    24,
    Math.round(
      effectiveWidthPx + firstLineHangingBonusPx - numberingMarkerReservePx
    )
  );
  // Word narrows only the first line by a positive firstLine indent; lines
  // after the first run at the full block width (CCU node 62: firstLine=159px
  // of a 208px body made every line 49px wide and over-counted 6 lines vs 2).
  const blockWidthPx = Math.max(
    24,
    Math.round(effectiveWidthPx + paragraphFirstLineIndentReductionPx(
      paragraph,
      numberingDefinitions
    ))
  );

  return estimateWrappedLineCountForParagraph(
    paragraph,
    blockWidthPx,
    firstLineWidthPx,
    layoutDefaults
  );
}
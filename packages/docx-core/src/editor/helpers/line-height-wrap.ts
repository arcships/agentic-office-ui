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
import {
  autoSpaceGapPx,
  canBreakBetweenChars,
  needsAutoSpaceBetween,
  parseParagraphAutoSpaceFlags,
  resolveTabStopAtX,
  totalAutoSpaceGapPx,
  type DocxTabAlignment,
  type DocxTabLeader,
  type ResolvedTabStopSpec,
} from "../../viewer/cjk-line-rules";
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
  let previousChar = "";
  const autoSpaceFlags = parseParagraphAutoSpaceFlags(paragraph.sourceXml);
  // Only add inter-script spacing in the wrap estimator when the renderer also
  // paints the same gap; otherwise estimator & DOM diverge on mixed CJK+Latin.
  const applyAutoSpaceInEstimate = false;
  const toTabStopSpecs = (originPx: number): ResolvedTabStopSpec[] => {
    const specs: ResolvedTabStopSpec[] = [];
    for (const stop of paragraph.style?.tabStops ?? []) {
      const rawPosPx = twipsToSignedPixels(stop.positionTwips);
      if (!Number.isFinite(rawPosPx)) continue;
      const positionPx = (rawPosPx as number) - originPx;
      const rawAlign: string | undefined = stop.alignment;
      if (positionPx <= 0 && rawAlign !== "clear") continue;
      const alignment: DocxTabAlignment =
        rawAlign === "center" ||
        rawAlign === "right" ||
        rawAlign === "decimal" ||
        rawAlign === "bar" ||
        rawAlign === "clear"
          ? rawAlign
          : "left";
      const rawLeader: string | undefined = stop.leader;
      const leader: DocxTabLeader =
        rawLeader === "dot" ||
        rawLeader === "hyphen" ||
        rawLeader === "underscore" ||
        rawLeader === "middleDot" ||
        rawLeader === "heavy"
          ? rawLeader
          : "none";
      specs.push({ positionPx, alignment, leader });
    }
    return specs;
  };
  const tabStopSpecsBody = toTabStopSpecs(tabLeftPx);
  const tabStopSpecsFirstLine = toTabStopSpecs(tabFirstOriginPx);

  // The first line keeps a hanging indent's extra room (minus any list marker
  // box); subsequent lines wrap within the regular indented width.
  const currentMaxLineWidthPx = (): number =>
    lineCount === 1 ? firstLineMaxWidthPx : maxLineWidthPx;

  const advanceByTextToken = (
    token: string,
    style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined
  ): void => {
    const tokenFontPx =
      Number.isFinite(style?.fontSizePt) && (style?.fontSizePt as number) > 0
        ? ((style?.fontSizePt as number) * 96) / 72
        : paragraphBaseFontPx;
    const tokenWidthPx =
      measureTextWidthPx(token, style, paragraphBaseFontPx) +
      (applyAutoSpaceInEstimate
        ? totalAutoSpaceGapPx(token, tokenFontPx, autoSpaceFlags, previousChar)
        : 0);
    if (
      token.trim().length > 0 &&
      currentLineWidthPx > 0 &&
      currentLineWidthPx + tokenWidthPx > currentMaxLineWidthPx()
    ) {
      // Kinsoku: avoid starting the next line with forbidden closing punctuation.
      const firstChar = Array.from(token)[0] ?? "";
      if (canBreakBetweenChars(previousChar, firstChar)) {
        lineCount += 1;
        currentLineWidthPx = 0;
        previousChar = "";
      }
    }

    if (tokenWidthPx <= currentMaxLineWidthPx()) {
      currentLineWidthPx = Math.min(
        currentMaxLineWidthPx(),
        currentLineWidthPx + tokenWidthPx
      );
      const chars = Array.from(token);
      if (chars.length > 0) previousChar = chars[chars.length - 1] ?? previousChar;
      return;
    }

    for (const character of token) {
      const gapPx =
        applyAutoSpaceInEstimate &&
        currentLineWidthPx > 0 &&
        needsAutoSpaceBetween(previousChar, character, autoSpaceFlags)
          ? autoSpaceGapPx(tokenFontPx)
          : 0;
      const characterWidthPx =
        measureTextWidthPx(character, style, paragraphBaseFontPx) + gapPx;
      if (
        currentLineWidthPx > 0 &&
        currentLineWidthPx + characterWidthPx > currentMaxLineWidthPx() &&
        canBreakBetweenChars(previousChar, character)
      ) {
        lineCount += 1;
        currentLineWidthPx = 0;
        previousChar = "";
      }
      currentLineWidthPx = Math.min(
        currentMaxLineWidthPx(),
        currentLineWidthPx + characterWidthPx
      );
      previousChar = character;
    }
  };

  const commitToken = (
    token: string,
    style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
    followingTextWidthPx = 0,
    decimalPrefixWidthPx?: number
  ): void => {
    if (token.length === 0 || token === "\r") {
      return;
    }

    hasVisibleContent = true;
    if (token === "\n" || token === "\r\n") {
      lineCount += 1;
      currentLineWidthPx = 0;
      previousChar = "";
      return;
    }

    if (token === "\t") {
      const activeSpecs =
        lineCount === 1 ? tabStopSpecsFirstLine : tabStopSpecsBody;
      if (useAnchoredTabLayout) {
        currentLineWidthPx = Math.min(
          maxLineWidthPx,
          Math.max(currentLineWidthPx, maxLineWidthPx - 1)
        );
        previousChar = "";
        return;
      }

      const resolvedTab = resolveTabStopAtX({
        currentXPx: currentLineWidthPx,
        stops: activeSpecs,
        defaultTabStopPx,
        followingTextWidthPx,
        decimalPrefixWidthPx,
        maxLineWidthPx: currentMaxLineWidthPx(),
      });
      if (resolvedTab.exceedsLineWidth && currentLineWidthPx > 0) {
        if (useTabLeaderLayout) {
          // Right-aligned leader tabs at the margin clamp onto the same line
          // instead of pushing the trailing page number onto a second line.
          const clampedTarget = Math.max(
            currentLineWidthPx,
            currentMaxLineWidthPx() - followingTextWidthPx
          );
          currentLineWidthPx = Math.min(currentMaxLineWidthPx(), clampedTarget);
        } else {
          lineCount += 1;
          // A wrapped left tab re-aligns to the first default stop of the new
          // line instead of collapsing (Word's wrapped-tab behaviour).
          currentLineWidthPx = wrappedLeftTabRefitPx;
        }
      } else {
        currentLineWidthPx = Math.min(
          currentMaxLineWidthPx(),
          resolvedTab.targetXPx
        );
      }
      previousChar = "";
      return;
    }

    advanceByTextToken(token, style);
  };

  type WrapEntry =
    | { kind: "image"; widthPx: number }
    | {
        kind: "token";
        token: string;
        style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined;
      };
  const wrapEntries: WrapEntry[] = [];
  for (const child of paragraph.children) {
    if (child.type === "image") {
      if (
        shouldRenderAbsoluteFloatingImage(child) ||
        shouldRenderWrappedFloatingImage(child)
      ) {
        continue;
      }
      wrapEntries.push({
        kind: "image",
        widthPx: Math.max(1, Math.round(child.widthPx ?? child.heightPx ?? 24)),
      });
      continue;
    }
    if (child.type !== "text" && child.type !== "form-field") {
      continue;
    }
    const text =
      child.type === "text" ? child.text : formFieldDisplayValue(child);
    if (!text) {
      continue;
    }
    const style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined =
      child.style;
    const tokens = text.match(/(\r\n|\n|\t|[^\S\r\n\t]+|[^\s\r\n\t]+)/g) ?? [];
    for (const token of tokens) {
      wrapEntries.push({ kind: "token", token, style });
    }
  }

  for (let entryIndex = 0; entryIndex < wrapEntries.length; entryIndex += 1) {
    const entry = wrapEntries[entryIndex]!;
    if (entry.kind === "image") {
      const inlineImageWidthPx = entry.widthPx;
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

    if (entry.token === "\t") {
      // Look ahead across subsequent runs/form-fields until the next tab or
      // hard line break so right/center/decimal stops subtract the true width.
      let followingWidthPx = 0;
      let decimalPrefixWidthPx: number | undefined;
      let seenDecimal = false;
      for (let look = entryIndex + 1; look < wrapEntries.length; look += 1) {
        const next = wrapEntries[look]!;
        if (next.kind === "image") {
          followingWidthPx += next.widthPx;
          if (!seenDecimal) {
            decimalPrefixWidthPx = (decimalPrefixWidthPx ?? 0) + next.widthPx;
          }
          continue;
        }
        if (next.token === "\t" || next.token === "\n" || next.token === "\r\n") {
          break;
        }
        if (next.token === "\r") continue;
        const w = measureTextWidthPx(next.token, next.style, paragraphBaseFontPx);
        followingWidthPx += w;
        if (!seenDecimal) {
          const dotIdx = next.token.indexOf(".");
          if (dotIdx >= 0) {
            seenDecimal = true;
            decimalPrefixWidthPx =
              (decimalPrefixWidthPx ?? 0) +
              (dotIdx > 0
                ? measureTextWidthPx(
                    next.token.slice(0, dotIdx),
                    next.style,
                    paragraphBaseFontPx
                  )
                : 0);
          } else {
            decimalPrefixWidthPx = (decimalPrefixWidthPx ?? 0) + w;
          }
        }
      }
      commitToken(
        entry.token,
        entry.style,
        followingWidthPx,
        seenDecimal ? decimalPrefixWidthPx : undefined
      );
    } else {
      commitToken(entry.token, entry.style);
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
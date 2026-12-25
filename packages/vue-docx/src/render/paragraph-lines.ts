// Fixed-height `div.docx-line` DOM renderer for deterministic view mode.
// Keeps `[data-testid="editor-paragraph"]`, `data-docx-text-start`/`end`,
// tracked-change spans, comment highlights, and bookmark links intact.

export interface DeterministicLineBoxOptions {
  /** Exact height of each line box in CSS pixels. */
  lineHeightPx: number;
  /** Optional micro horizontal scaleX clamp when a fallback font overflows. */
  scaleX?: number;
  /** Emit `white-space:nowrap` when each part represents one laid-out line. */
  whiteSpaceNowrap?: boolean;
  /** True when the paragraph contains features that require browser wrapping. */
  skipLineBoxWrap?: boolean;
}

export interface DeterministicLaidOutLine {
  /** HTML content for this single laid-out line. */
  html: string;
  /** Exact height of this line box in CSS pixels. */
  heightPx: number;
  /** Optional baseline / ascent offset in CSS pixels. */
  ascentPx?: number;
  /** Optional justification word-spacing adjustment in CSS pixels. */
  wordSpacingPx?: number;
  /** Optional measured width vs available line budget for fallback scaleX clamp. */
  measuredWidthPx?: number;
  budgetWidthPx?: number;
}

/**
 * True when rendered paragraph HTML contains layout constructs (floating
 * images, drop caps, flex TOC rows, SVG/drawings, math, or tab leaders) that
 * own their own internal positioning and must not be forced into `nowrap` lines.
 */
export function htmlHasAutonomousLayout(html: string): boolean {
  if (!html) return false;
  return (
    html.includes("display:flex") ||
    html.includes("display: flex") ||
    html.includes("position:absolute") ||
    html.includes("position: absolute") ||
    html.includes("float:left") ||
    html.includes("float: left") ||
    html.includes("float:right") ||
    html.includes("float: right") ||
    html.includes("<svg") ||
    html.includes("data-docx-drop-cap") ||
    html.includes("data-docx-tab-leader") ||
    html.includes("data-docx-drawing") ||
    html.includes("data-docx-math") ||
    html.includes("data-docx-equation")
  );
}

/**
 * Split HTML on `<br>` tags that appear at element nesting depth 0 only, so
 * splitting never leaves an unclosed inline `<span>`/`<a>` across line boxes.
 */
function splitTopLevelLineBreaks(html: string): string[] | undefined {
  const parts: string[] = [];
  let depth = 0;
  let lastIndex = 0;
  const tagRe = /<\/?([a-zA-Z][\w:-]*)\b[^>]*\/?>/g;
  let match: RegExpExecArray | null;
  while ((match = tagRe.exec(html)) !== null) {
    const raw = match[0];
    const name = match[1]!.toLowerCase();
    const isClose = raw.startsWith("</");
    const isSelfClosing =
      raw.endsWith("/>") ||
      name === "br" ||
      name === "img" ||
      name === "wbr" ||
      name === "hr";
    if (name === "br" && depth === 0) {
      parts.push(html.slice(lastIndex, match.index));
      lastIndex = match.index + raw.length;
      continue;
    }
    if (isClose) {
      depth = Math.max(0, depth - 1);
    } else if (!isSelfClosing) {
      depth += 1;
    }
  }
  if (parts.length === 0) {
    return undefined;
  }
  parts.push(html.slice(lastIndex));
  return parts;
}

/**
 * Wrap rendered paragraph HTML into deterministic fixed-height
 * `<div class="docx-line">` boxes in non-editing view mode.
 *
 * Only splits at top-level `<br>` boundaries (never slicing inside open inline
 * spans or injecting zero-width characters that would alter measured height).
 */
export function wrapHtmlInDeterministicLineBoxes(
  html: string,
  options: DeterministicLineBoxOptions
): string {
  if (!html || options.skipLineBoxWrap || htmlHasAutonomousLayout(html)) {
    return html;
  }
  const lineHeightPx = Number(
    Math.max(1, Number.isFinite(options.lineHeightPx) ? options.lineHeightPx : 16).toFixed(2)
  );
  const scaleClamp =
    options.scaleX !== undefined &&
    Number.isFinite(options.scaleX) &&
    options.scaleX < 0.999 &&
    options.scaleX >= 0.9
      ? `;transform:scaleX(${options.scaleX.toFixed(4)});transform-origin:left top`
      : "";
  const nowrapCss = options.whiteSpaceNowrap ? ";white-space:nowrap" : "";

  const splitParts = splitTopLevelLineBreaks(html);
  if (!splitParts) {
    return `<div class="docx-line" data-docx-line-index="0" style="min-height:${lineHeightPx}px;line-height:${lineHeightPx}px${nowrapCss}${scaleClamp}">${html}</div>`;
  }

  return splitParts
    .map(
      (part, index) =>
        `<div class="docx-line" data-docx-line-index="${index}" style="min-height:${lineHeightPx}px;line-height:${lineHeightPx}px${nowrapCss}${scaleClamp}">${part}</div>`
    )
    .join("");
}

/**
 * Render an explicit sequence of single-source laid-out lines into fixed-height
 * `<div class="docx-line">` boxes with `white-space:nowrap`, optional
 * justification `word-spacing`, and micro `scaleX` clamping only when a
 * fallback font exceeds its line width budget.
 */
export function renderDeterministicLineBoxesFromLines(
  lines: readonly DeterministicLaidOutLine[],
  options?: { minScale?: number }
): string {
  if (!lines.length) {
    return "";
  }
  const minScale = options?.minScale ?? 0.94;
  return lines
    .map((line, index) => {
      const heightPx = Number(
        Math.max(1, Number.isFinite(line.heightPx) ? line.heightPx : 16).toFixed(2)
      );
      const scale =
        line.measuredWidthPx !== undefined && line.budgetWidthPx !== undefined
          ? computeFallbackScaleXClamp(line.measuredWidthPx, line.budgetWidthPx, minScale)
          : 1;
      const parts = [
        `height:${heightPx}px`,
        `line-height:${heightPx}px`,
        "white-space:nowrap",
      ];
      if (
        line.wordSpacingPx !== undefined &&
        Number.isFinite(line.wordSpacingPx) &&
        Math.abs(line.wordSpacingPx) > 0.01
      ) {
        parts.push(`word-spacing:${line.wordSpacingPx.toFixed(2)}px`);
      }
      if (scale < 0.999) {
        parts.push(`transform:scaleX(${scale.toFixed(4)})`);
        parts.push("transform-origin:left top");
      }
      return `<div class="docx-line" data-docx-line-index="${index}" style="${parts.join(";")}">${line.html}</div>`;
    })
    .join("");
}

/**
 * Compute a gentle horizontal `scaleX` clamp (never below `minScale`, default
 * 0.94) when a fallback system font renders slightly wider than `budgetWidthPx`.
 */
export function computeFallbackScaleXClamp(
  measuredWidthPx: number,
  budgetWidthPx: number,
  minScale = 0.94
): number {
  if (
    !Number.isFinite(measuredWidthPx) ||
    !Number.isFinite(budgetWidthPx) ||
    measuredWidthPx <= budgetWidthPx ||
    budgetWidthPx <= 0
  ) {
    return 1;
  }
  return Math.max(minScale, Math.min(1, budgetWidthPx / measuredWidthPx));
}

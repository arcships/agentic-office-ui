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

export interface HtmlLineSliceRange {
  startOffset: number;
  endOffset: number;
  heightPx: number;
  ascentPx?: number;
  wordSpacingPx?: number;
  measuredWidthPx?: number;
  budgetWidthPx?: number;
}

const VOID_HTML_TAGS = new Set([
  "area", "base", "br", "col", "embed", "hr", "img", "input", "link", "meta", "source", "track", "wbr",
]);

function decodeOneHtmlEntity(raw: string): string {
  if (raw === "&amp;") return "&";
  if (raw === "&lt;") return "<";
  if (raw === "&gt;") return ">";
  if (raw === "&quot;") return '"';
  if (raw === "&#39;" || raw === "&apos;") return "'";
  if (raw === "&nbsp;") return "\u00a0";
  const hex = /^&#x([0-9a-f]+);$/i.exec(raw);
  if (hex) {
    const cp = Number.parseInt(hex[1]!, 16);
    return Number.isFinite(cp) ? String.fromCodePoint(cp) : raw;
  }
  const dec = /^&#([0-9]+);$/.exec(raw);
  if (dec) {
    const cp = Number.parseInt(dec[1]!, 10);
    return Number.isFinite(cp) ? String.fromCodePoint(cp) : raw;
  }
  return raw;
}

/**
 * Slice inline HTML into contiguous text-offset ranges without breaking open
 * inline tags or losing attributes (`data-docx-text-start`/`end`, comments,
 * tracked changes, bookmark links). Returns `undefined` if total decoded text
 * length disagrees with the requested line ranges so callers safely fall back.
 */
export function sliceInlineHtmlByTextRanges(
  html: string,
  ranges: readonly HtmlLineSliceRange[]
): DeterministicLaidOutLine[] | undefined {
  if (!html || ranges.length === 0) {
    return undefined;
  }
  // Tokenize into tags and text atoms with UTF-16 lengths matching JS strings.
  type Atom =
    | { kind: "open"; raw: string; name: string }
    | { kind: "close"; raw: string; name: string }
    | { kind: "void"; raw: string }
    | { kind: "text"; raw: string; len: number };
  const atoms: Atom[] = [];
  let textTotal = 0;
  let cursor = 0;
  const tagOrEntityRe = /<\/?([a-zA-Z][\w:-]*)\b[^>]*\/?>|&(?:#x[0-9a-f]+|#[0-9]+|[a-z]+);/gi;
  let m: RegExpExecArray | null;
  while ((m = tagOrEntityRe.exec(html)) !== null) {
    if (m.index > cursor) {
      const chunk = html.slice(cursor, m.index);
      atoms.push({ kind: "text", raw: chunk, len: chunk.length });
      textTotal += chunk.length;
    }
    const raw = m[0];
    const tagName = m[1]?.toLowerCase();
    if (tagName) {
      if (raw.startsWith("</")) {
        atoms.push({ kind: "close", raw, name: tagName });
      } else if (raw.endsWith("/>") || VOID_HTML_TAGS.has(tagName)) {
        atoms.push({ kind: "void", raw });
      } else {
        atoms.push({ kind: "open", raw, name: tagName });
      }
    } else {
      const decoded = decodeOneHtmlEntity(raw);
      atoms.push({ kind: "text", raw, len: decoded.length });
      textTotal += decoded.length;
    }
    cursor = m.index + raw.length;
  }
  if (cursor < html.length) {
    const tail = html.slice(cursor);
    atoms.push({ kind: "text", raw: tail, len: tail.length });
    textTotal += tail.length;
  }

  const lastEnd = ranges[ranges.length - 1]!.endOffset;
  if (textTotal === 0 || lastEnd <= 0 || Math.abs(textTotal - lastEnd) > 2) {
    return undefined;
  }

  interface OpenTagEntry {
    raw: string;
    name: string;
    tagOpenTextPos: number;
    origTextStart?: number;
    origTextEnd?: number;
  }

  interface LineOpenTagEntry extends OpenTagEntry {
    partIdx: number;
    sliceOpenTextPos: number;
  }

  function parseTagTextOffsets(raw: string): { origTextStart?: number; origTextEnd?: number } {
    const startMatch = /\bdata-docx-text-start=(["'])(\d+)\1/i.exec(raw);
    const endMatch = /\bdata-docx-text-end=(["'])(\d+)\1/i.exec(raw);
    if (!startMatch || !endMatch) return {};
    const origTextStart = Number(startMatch[2]);
    const origTextEnd = Number(endMatch[2]);
    if (!Number.isFinite(origTextStart) || !Number.isFinite(origTextEnd)) return {};
    return { origTextStart, origTextEnd };
  }

  function rewriteTagTextOffsets(
    raw: string,
    nextStart: number,
    nextEnd: number
  ): string {
    return raw
      .replace(/\bdata-docx-text-start=(["'])\d+\1/i, `data-docx-text-start=$1${nextStart}$1`)
      .replace(/\bdata-docx-text-end=(["'])\d+\1/i, `data-docx-text-end=$1${nextEnd}$1`);
  }

  function finalizeLineTag(
    lineParts: string[],
    entry: LineOpenTagEntry,
    sliceCloseTextPos: number
  ): void {
    if (entry.origTextStart === undefined || entry.origTextEnd === undefined) return;
    const deltaStart = Math.max(0, entry.sliceOpenTextPos - entry.tagOpenTextPos);
    const deltaEnd = Math.max(deltaStart, sliceCloseTextPos - entry.tagOpenTextPos);
    const nextStart = Math.min(entry.origTextEnd, entry.origTextStart + deltaStart);
    const nextEnd = Math.min(entry.origTextEnd, Math.max(nextStart, entry.origTextStart + deltaEnd));
    if (nextStart !== entry.origTextStart || nextEnd !== entry.origTextEnd) {
      lineParts[entry.partIdx] = rewriteTagTextOffsets(entry.raw, nextStart, nextEnd);
    }
  }

  const result: DeterministicLaidOutLine[] = [];
  const openStack: OpenTagEntry[] = [];
  let atomIdx = 0;
  let atomTextConsumed = 0;
  let textPos = 0;

  for (let lineIdx = 0; lineIdx < ranges.length; lineIdx += 1) {
    const range = ranges[lineIdx]!;
    const targetEnd =
      lineIdx === ranges.length - 1 ? textTotal : Math.min(textTotal, range.endOffset);
    const lineParts: string[] = [];
    const lineOpenStack: LineOpenTagEntry[] = [];
    for (const tag of openStack) {
      lineParts.push(tag.raw);
      lineOpenStack.push({
        ...tag,
        partIdx: lineParts.length - 1,
        sliceOpenTextPos: textPos,
      });
    }

    while (atomIdx < atoms.length) {
      const atom = atoms[atomIdx]!;
      if (atom.kind === "open") {
        // Defer opening tags that sit strictly after the slice boundary.
        if (textPos >= targetEnd && lineIdx < ranges.length - 1) break;
        const offsets = parseTagTextOffsets(atom.raw);
        const entry: OpenTagEntry = {
          raw: atom.raw,
          name: atom.name,
          tagOpenTextPos: textPos,
          ...offsets,
        };
        openStack.push(entry);
        lineParts.push(atom.raw);
        lineOpenStack.push({
          ...entry,
          partIdx: lineParts.length - 1,
          sliceOpenTextPos: textPos,
        });
        atomIdx += 1;
      } else if (atom.kind === "close") {
        const popIdx = openStack.map((t) => t.name).lastIndexOf(atom.name);
        if (popIdx >= 0) openStack.splice(popIdx, 1);
        const linePopIdx = lineOpenStack.map((t) => t.name).lastIndexOf(atom.name);
        if (linePopIdx >= 0) {
          const closedEntry = lineOpenStack.splice(linePopIdx, 1)[0]!;
          finalizeLineTag(lineParts, closedEntry, textPos);
        }
        lineParts.push(atom.raw);
        atomIdx += 1;
        if (textPos >= targetEnd && lineIdx < ranges.length - 1 && openStack.length === 0) break;
      } else if (atom.kind === "void") {
        if (textPos >= targetEnd && lineIdx < ranges.length - 1) break;
        lineParts.push(atom.raw);
        atomIdx += 1;
      } else {
        const remainingInAtom = atom.len - atomTextConsumed;
        const needed = targetEnd - textPos;
        if (needed <= 0 && lineIdx < ranges.length - 1) break;
        if (remainingInAtom <= needed || atom.raw.startsWith("&")) {
          // Never split an HTML entity mid-sequence.
          const piece =
            atomTextConsumed === 0 ? atom.raw : atom.raw.slice(atomTextConsumed);
          lineParts.push(piece);
          textPos += remainingInAtom;
          atomIdx += 1;
          atomTextConsumed = 0;
        } else {
          const piece = atom.raw.slice(atomTextConsumed, atomTextConsumed + needed);
          lineParts.push(piece);
          atomTextConsumed += needed;
          textPos += needed;
          break;
        }
      }
    }

    for (let s = lineOpenStack.length - 1; s >= 0; s -= 1) {
      const openEntry = lineOpenStack[s]!;
      finalizeLineTag(lineParts, openEntry, textPos);
      lineParts.push(`</${openEntry.name}>`);
    }

    result.push({
      html: lineParts.join(""),
      heightPx: range.heightPx,
      ascentPx: range.ascentPx,
      wordSpacingPx: range.wordSpacingPx,
      measuredWidthPx: range.measuredWidthPx,
      budgetWidthPx: range.budgetWidthPx,
    });
  }

  return result;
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

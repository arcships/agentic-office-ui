// Clean-room deterministic CJK, tab-stop, and hard-break line-layout rules.
// Zero DOM / browser dependencies; safe for Node, Workers, and browsers.

export interface ParagraphAutoSpaceFlags {
  /** OOXML w:autoSpaceDE (East Asian <-> Latin). Default true when omitted. */
  autoSpaceDE: boolean;
  /** OOXML w:autoSpaceDN (East Asian <-> digits). Default true when omitted. */
  autoSpaceDN: boolean;
}

const DEFAULT_AUTO_SPACE_FLAGS: ParagraphAutoSpaceFlags = Object.freeze({
  autoSpaceDE: true,
  autoSpaceDN: true,
});

function parseOnOffTag(pPrXml: string, tagName: string): boolean | undefined {
  const match = pPrXml.match(new RegExp(`<${tagName}\\b[^>]*\\/?>`, "i"));
  if (!match) return undefined;
  const val = match[0].match(/\bw:val="([^"]+)"/i)?.[1]?.trim().toLowerCase();
  if (!val) return true;
  if (val === "0" || val === "false" || val === "off" || val === "no") {
    return false;
  }
  return true;
}

/**
 * Parse `w:autoSpaceDE` / `w:autoSpaceDN` from a paragraph's `sourceXml`.
 * Per OOXML, both default to enabled (`true`) unless explicitly disabled.
 */
export function parseParagraphAutoSpaceFlags(
  sourceXml?: string
): ParagraphAutoSpaceFlags {
  if (!sourceXml || !sourceXml.includes("autoSpace")) {
    return DEFAULT_AUTO_SPACE_FLAGS;
  }
  const pPrXml =
    sourceXml.match(/<w:pPr\b[\s\S]*?<\/w:pPr>/i)?.[0] ??
    sourceXml.match(/<w:pPr\b[^>]*\/>/i)?.[0] ??
    "";
  if (!pPrXml) return DEFAULT_AUTO_SPACE_FLAGS;
  const de = parseOnOffTag(pPrXml, "w:autoSpaceDE");
  const dn = parseOnOffTag(pPrXml, "w:autoSpaceDN");
  if (de === undefined && dn === undefined) {
    return DEFAULT_AUTO_SPACE_FLAGS;
  }
  return {
    autoSpaceDE: de ?? true,
    autoSpaceDN: dn ?? true,
  };
}

/** True for East Asian ideographs, Hiragana, Katakana, Bopomofo, Hangul. */
export function isEastAsianScriptCodePoint(cp: number): boolean {
  return (
    (cp >= 0x2e80 && cp <= 0x2eff) || // CJK Radicals Supplement
    (cp >= 0x3040 && cp <= 0x30ff) || // Hiragana & Katakana
    (cp >= 0x3100 && cp <= 0x312f) || // Bopomofo
    (cp >= 0x3400 && cp <= 0x4dbf) || // CJK Unified Ideographs Ext A
    (cp >= 0x4e00 && cp <= 0x9fff) || // CJK Unified Ideographs
    (cp >= 0xac00 && cp <= 0xd7af) || // Hangul Syllables
    (cp >= 0xf900 && cp <= 0xfaff) || // CJK Compatibility Ideographs
    (cp >= 0x20000 && cp <= 0x2a6df)  // CJK Ext B
  );
}

/** True for Western Latin letters (ASCII + Latin-1/Extended letters). */
export function isLatinLetterCodePoint(cp: number): boolean {
  return (
    (cp >= 0x41 && cp <= 0x5a) || // A-Z
    (cp >= 0x61 && cp <= 0x7a) || // a-z
    (cp >= 0xc0 && cp <= 0xd6) ||
    (cp >= 0xd8 && cp <= 0xf6) ||
    (cp >= 0xf8 && cp <= 0x024f)
  );
}

/** True for ASCII digits 0-9. */
export function isWesternDigitCodePoint(cp: number): boolean {
  return cp >= 0x30 && cp <= 0x39;
}

/**
 * Determine whether Word inserts an automatic inter-script spacing gap
 * between two adjacent characters (`w:autoSpaceDE` / `w:autoSpaceDN`).
 */
export function needsAutoSpaceBetween(
  leftChar: string,
  rightChar: string,
  flags: ParagraphAutoSpaceFlags = DEFAULT_AUTO_SPACE_FLAGS
): boolean {
  if (!leftChar || !rightChar) return false;
  const leftCp = leftChar.codePointAt(0);
  const rightCp = rightChar.codePointAt(0);
  if (leftCp === undefined || rightCp === undefined) return false;

  const leftEa = isEastAsianScriptCodePoint(leftCp);
  const rightEa = isEastAsianScriptCodePoint(rightCp);
  if (leftEa === rightEa) return false;

  const otherCp = leftEa ? rightCp : leftCp;
  if (flags.autoSpaceDE && isLatinLetterCodePoint(otherCp)) {
    return true;
  }
  if (flags.autoSpaceDN && isWesternDigitCodePoint(otherCp)) {
    return true;
  }
  return false;
}

/**
 * Word inserts ~1/4 em between East Asian text and adjacent Latin/digits.
 * Callers can multiply by count of transitions on a line/run.
 */
export function autoSpaceGapPx(fontSizePx: number): number {
  const safe = Number.isFinite(fontSizePx) && fontSizePx > 0 ? fontSizePx : 12;
  return safe * 0.25;
}

/** Sum of automatic inter-script spacing gaps across `text`. */
export function totalAutoSpaceGapPx(
  text: string,
  fontSizePx: number,
  flags: ParagraphAutoSpaceFlags = DEFAULT_AUTO_SPACE_FLAGS,
  previousChar?: string
): number {
  if (!text || (!flags.autoSpaceDE && !flags.autoSpaceDN)) return 0;
  let count = 0;
  let prev = previousChar ?? "";
  for (const ch of text) {
    if (prev && needsAutoSpaceBetween(prev, ch, flags)) {
      count += 1;
    }
    prev = ch;
  }
  return count > 0 ? count * autoSpaceGapPx(fontSizePx) : 0;
}

// ── CJK Kinsoku Shori (line-start / line-end forbidden punctuation) ──

const KINSOKU_LINE_START_FORBIDDEN = new Set(
  "、。，．・：；？！゛゜ヽヾゝゞ々ー’”）〕］｝〉》」』】°′″℃￠％‰" +
    "ぁぃぅぇぉっゃゅょゎァィゥェォッャュョヮヵヶ" +
    ".,:;?!)]}…‥—―〜～"
);

const KINSOKU_LINE_END_FORBIDDEN = new Set(
  "‘“（〔［｛〈《「『【￥＄￡€([{"
);

export function isKinsokuLineStartForbidden(char: string): boolean {
  return char.length > 0 && KINSOKU_LINE_START_FORBIDDEN.has(char);
}

export function isKinsokuLineEndForbidden(char: string): boolean {
  return char.length > 0 && KINSOKU_LINE_END_FORBIDDEN.has(char);
}

/**
 * True when a line break may legitimately occur between `prevChar` and
 * `nextChar` under CJK Kinsoku rules.
 */
export function canBreakBetweenChars(
  prevChar: string,
  nextChar: string
): boolean {
  if (!prevChar || !nextChar) return true;
  if (isKinsokuLineStartForbidden(nextChar)) return false;
  if (isKinsokuLineEndForbidden(prevChar)) return false;
  return true;
}

// ── Exact X-dependent tab-stop resolution ──

export type DocxTabAlignment =
  | "left"
  | "center"
  | "right"
  | "decimal"
  | "bar"
  | "clear";

export type DocxTabLeader =
  | "none"
  | "dot"
  | "hyphen"
  | "underscore"
  | "middleDot"
  | "heavy";

export interface ResolvedTabStopSpec {
  /** Position in CSS pixels measured from the current line origin. */
  positionPx: number;
  alignment: DocxTabAlignment;
  leader: DocxTabLeader;
}

export interface TabAdvanceResult {
  /** Target X position from the line origin (after the tab). */
  targetXPx: number;
  /** Width of the tab spacer itself (`targetXPx - currentXPx`). */
  advancePx: number;
  alignment: DocxTabAlignment;
  leader: DocxTabLeader;
  /** True when the stop is explicit (not a default tab grid multiple). */
  isExplicit: boolean;
  /** True when this stop lies past `maxLineWidthPx` (line wrap / drop). */
  exceedsLineWidth: boolean;
}

/**
 * Resolve one `<w:tab/>` at horizontal cursor `currentXPx` against custom
 * `stops` (positions relative to the line origin) and `defaultTabStopPx`.
 * Supports left, center, right, decimal, bar, and clear stops.
 */
export function resolveTabStopAtX(params: {
  currentXPx: number;
  stops: readonly ResolvedTabStopSpec[];
  defaultTabStopPx: number;
  /** Width of the upcoming text up to the next tab/newline/end (for center/right). */
  followingTextWidthPx?: number;
  /** Width of the upcoming text before the first decimal `.` (for decimal). */
  decimalPrefixWidthPx?: number;
  /** Available line width used to detect overflow. */
  maxLineWidthPx?: number;
}): TabAdvanceResult {
  const currentXPx = Math.max(0, Number.isFinite(params.currentXPx) ? params.currentXPx : 0);
  const stepPx = Math.max(
    1,
    Number.isFinite(params.defaultTabStopPx) && params.defaultTabStopPx > 0
      ? params.defaultTabStopPx
      : 48
  );
  const clearedPositions = new Set<number>();
  for (const stop of params.stops) {
    if (stop.alignment === "clear") {
      clearedPositions.add(Math.round(stop.positionPx));
    }
  }
  const activeStops = params.stops
    .filter(
      (stop) =>
        stop.alignment !== "clear" &&
        stop.alignment !== "bar" &&
        Number.isFinite(stop.positionPx) &&
        stop.positionPx > currentXPx + 0.5 &&
        !clearedPositions.has(Math.round(stop.positionPx))
    )
    .sort((a, b) => a.positionPx - b.positionPx);

  const explicit = activeStops[0];
  let targetXPx: number;
  let alignment: DocxTabAlignment;
  let leader: DocxTabLeader;
  let isExplicit: boolean;

  if (explicit) {
    alignment = explicit.alignment;
    leader = explicit.leader;
    isExplicit = true;
    const followingWidthPx = Math.max(0, params.followingTextWidthPx ?? 0);
    if (alignment === "right") {
      targetXPx = Math.max(currentXPx, explicit.positionPx - followingWidthPx);
    } else if (alignment === "center") {
      targetXPx = Math.max(currentXPx, explicit.positionPx - followingWidthPx / 2);
    } else if (alignment === "decimal") {
      const prefixWidthPx = Math.max(
        0,
        params.decimalPrefixWidthPx ?? followingWidthPx
      );
      targetXPx = Math.max(currentXPx, explicit.positionPx - prefixWidthPx);
    } else {
      targetXPx = explicit.positionPx;
    }
  } else {
    alignment = "left";
    leader = "none";
    isExplicit = false;
    let nextMultiple =
      Math.floor(currentXPx / stepPx + 1) * stepPx;
    while (clearedPositions.has(Math.round(nextMultiple)) && nextMultiple < currentXPx + stepPx * 16) {
      nextMultiple += stepPx;
    }
    targetXPx = Math.max(currentXPx + 1, nextMultiple);
  }

  const advancePx = Math.max(0, targetXPx - currentXPx);
  const maxWidthPx = params.maxLineWidthPx;
  const exceedsLineWidth =
    maxWidthPx !== undefined &&
    Number.isFinite(maxWidthPx) &&
    (isExplicit ? explicit!.positionPx : targetXPx) > maxWidthPx + 2;

  return {
    targetXPx,
    advancePx,
    alignment,
    leader,
    isExplicit,
    exceedsLineWidth,
  };
}

// ── Mid-paragraph hard break splitting ──

export interface ParagraphHardBreakSegment {
  text: string;
  /** Break that immediately preceded this segment, if any. */
  precededBy?: "page" | "column" | "line";
}

/**
 * Split paragraph text into segments at form-feed (`\f` / page break),
 * vertical-tab/column break (`\v`), and explicit line breaks (`\n`).
 */
export function splitParagraphTextAtHardBreaks(
  text: string,
  pageBreakOffsets: readonly number[] = [],
  columnBreakOffsets: readonly number[] = []
): ParagraphHardBreakSegment[] {
  if (!text) return [{ text: "" }];
  const pageSet = new Set(pageBreakOffsets);
  const colSet = new Set(columnBreakOffsets);
  const segments: ParagraphHardBreakSegment[] = [];
  let start = 0;
  let precededBy: "page" | "column" | "line" | undefined;

  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    let breakKind: "page" | "column" | "line" | undefined;
    if (ch === "\f" || pageSet.has(i)) {
      breakKind = "page";
    } else if (ch === "\v" || colSet.has(i)) {
      breakKind = "column";
    } else if (ch === "\n") {
      breakKind = "line";
    }
    if (!breakKind) continue;
    const chunk = text.slice(start, i);
    if (chunk.length > 0 || segments.length === 0 || precededBy) {
      segments.push({ text: chunk, precededBy });
    }
    precededBy = breakKind;
    start = i + 1;
  }

  const tail = text.slice(start);
  if (tail.length > 0 || segments.length === 0) {
    segments.push({ text: tail, precededBy });
  }
  return segments;
}

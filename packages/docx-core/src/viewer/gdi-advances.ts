// GDI advance and vertical metric lookup backed by compact hmtx/hhea/OS2 tables.

import { GDI_FONT_METRICS, type GdiFontMetricRecord } from "./gdi-font-metrics";

const FONT_FAMILY_ALIASES: Readonly<Record<string, string>> = {
  "times roman": "times new roman",
  "times": "times new roman",
  "helvetica": "arial",
  "helvetica neue": "arial",
  "helvetica neue lt std": "arial",
  "helvetica neue lt com": "arial",
  "arial unicode ms": "arial",
  "arialmt": "arial",
  "宋体": "simsun",
  "新宋体": "nsimsun",
  "黑体": "simhei",
  "楷体": "kaiti",
  "kaiti_gb2312": "kaiti",
  "仿宋": "fangsong",
  "fangsong_gb2312": "fangsong",
  "微软雅黑": "microsoft yahei",
  "ms yahei": "microsoft yahei",
  "微软正黑体": "microsoft jhenghei",
  "微軟正黑體": "microsoft jhenghei",
  "等线": "dengxian",
  "等線": "dengxian",
  "courier": "courier new",
  // ExtB system files lack BMP glyphs; use matching East Asian metric peers.
  "mingliu": "nsimsun",
  "pmingliu": "simsun",
  "細明體": "nsimsun",
  "新細明體": "simsun",
  "dfkai-sb": "kaiti",
  "標楷體": "kaiti",
};

function parseStyleSuffixedFamily(
  fontFamily: string,
  bold: boolean,
  italic: boolean
): { family: string; bold: boolean; italic: boolean } {
  const first = fontFamily.split(",")[0] ?? fontFamily;
  let normalized = first.toLowerCase().trim().replace(/^["']+|["']+$/g, "");
  let inferredBold = bold;
  let inferredItalic = italic;

  if (!GDI_FONT_METRICS[FONT_FAMILY_ALIASES[normalized] ?? normalized]) {
    const suffixMatch = normalized.match(
      /^(.+?)(?:\s+|[-_])(bold\s*italic|bolditalic|bi|bold|bd|italic|ital|oblique|regular|roman|mt)$/
    );
    if (suffixMatch) {
      const base = suffixMatch[1]!.trim();
      const suffix = suffixMatch[2]!.replace(/\s+/g, "");
      if (suffix === "bolditalic" || suffix === "bi") {
        inferredBold = true;
        inferredItalic = true;
      } else if (suffix === "bold" || suffix === "bd") {
        inferredBold = true;
      } else if (suffix === "italic" || suffix === "ital" || suffix === "oblique") {
        inferredItalic = true;
      }
      normalized = base;
    }
  }

  return {
    family: FONT_FAMILY_ALIASES[normalized] ?? normalized,
    bold: inferredBold,
    italic: inferredItalic,
  };
}

export function resolveGdiFontMetricRecord(
  fontFamily: string,
  bold = false,
  italic = false
): GdiFontMetricRecord | undefined {
  const parsed = parseStyleSuffixedFamily(fontFamily, bold, italic);
  const { family } = parsed;
  bold = parsed.bold;
  italic = parsed.italic;
  if (!family) return undefined;
  if (bold && italic) {
    return (
      GDI_FONT_METRICS[`${family}|bi`] ??
      GDI_FONT_METRICS[`${family}|b`] ??
      GDI_FONT_METRICS[`${family}|i`] ??
      GDI_FONT_METRICS[family]
    );
  }
  if (bold) {
    return GDI_FONT_METRICS[`${family}|b`] ?? GDI_FONT_METRICS[family];
  }
  if (italic) {
    return GDI_FONT_METRICS[`${family}|i`] ?? GDI_FONT_METRICS[family];
  }
  return GDI_FONT_METRICS[family];
}

function isUniformCjkCodePoint(cp: number): boolean {
  return (
    (cp >= 0x2e80 && cp <= 0x2eff) ||
    (cp >= 0x3000 && cp <= 0x303f) ||
    (cp >= 0x3040 && cp <= 0x30ff) ||
    (cp >= 0x3400 && cp <= 0x4dbf) ||
    (cp >= 0x4e00 && cp <= 0x9fff) ||
    (cp >= 0xac00 && cp <= 0xd7af) ||
    (cp >= 0xf900 && cp <= 0xfaff) ||
    (cp >= 0xff00 && cp <= 0xff60)
  );
}

export function gdiHasFontMetrics(fontFamily: string): boolean {
  return resolveGdiFontMetricRecord(fontFamily) !== undefined;
}

export function gdiCharAdvanceUnits(
  record: GdiFontMetricRecord,
  cp: number
): number | undefined {
  if (cp < 32) return 0;
  if (cp <= 126) {
    const val = record.a[cp - 32];
    return val !== undefined && val >= 0 ? val : undefined;
  }
  const extra = record.x[cp];
  if (extra !== undefined) return extra;
  if (record.cjk !== undefined && isUniformCjkCodePoint(cp)) {
    return record.cjk;
  }
  return undefined;
}

export function gdiAdvanceWidthPx(
  fontFamily: string,
  fontSizePt: number,
  text: string,
  bold = false,
  italic = false
): number | undefined {
  if (!text || !Number.isFinite(fontSizePt) || fontSizePt <= 0) {
    return undefined;
  }
  const record = resolveGdiFontMetricRecord(fontFamily, bold, italic);
  if (!record) return undefined;
  const fontSizePx = (fontSizePt * 96) / 72;
  let totalUnits = 0;
  for (const ch of text) {
    const cp = ch.codePointAt(0);
    if (cp === undefined) continue;
    const units = gdiCharAdvanceUnits(record, cp);
    if (units === undefined) {
      return undefined;
    }
    totalUnits += units;
  }
  return (totalUnits * fontSizePx) / record.u;
}

export interface GdiVerticalMetricsPx {
  ascentPx: number;
  descentPx: number;
  lineGapPx: number;
  lineHeightPx: number;
}

/**
 * OS/2 / hhea vertical metrics scaled to CSS pixels for a font face.
 * Matches Windows GDI `TEXTMETRIC.tmHeight`: when `USE_TYPO_METRICS` is set,
 * use `sTypoAscender - sTypoDescender + sTypoLineGap`; otherwise use
 * `usWinAscent + usWinDescent` (never double-count `hhea.lineGap` on top of win).
 */
export function gdiFontVerticalMetricsPx(
  fontFamily: string,
  fontSizePt: number,
  bold = false,
  italic = false
): GdiVerticalMetricsPx | undefined {
  if (!Number.isFinite(fontSizePt) || fontSizePt <= 0) {
    return undefined;
  }
  const record = resolveGdiFontMetricRecord(fontFamily, bold, italic);
  if (!record) return undefined;
  const scale = ((fontSizePt * 96) / 72) / record.u;
  const useTypo = record.ut === 1;
  const ascentUnits = useTypo ? record.ta : record.wa;
  const descentUnits = useTypo ? Math.abs(record.td) : record.wd;
  const lineGapUnits = useTypo ? Math.max(0, record.tg) : 0;
  const ascentPx = Math.round(ascentUnits * scale * 100) / 100;
  const descentPx = Math.round(descentUnits * scale * 100) / 100;
  const lineGapPx = Math.round(lineGapUnits * scale * 100) / 100;
  return {
    ascentPx,
    descentPx,
    lineGapPx,
    lineHeightPx: Math.round((ascentPx + descentPx + lineGapPx) * 100) / 100,
  };
}

/**
 * `word/fontTable.xml` scanning.
 *
 * A self-closing `<w:font w:name="Arial"/>` declares a family with no embedded
 * faces. A naive `<w:font ...>(...)</w:font>` regex would let that entry borrow
 * the children of the next element; the scanner below advances past the open
 * tag and only collects entries that actually have child markup.
 */

export interface FontTableEntry {
  family: string;
  /** Child markup of the `w:font` element. */
  xml: string;
  /** Optional declared substitute family (`w:altName`). */
  altName?: string;
  /** True when the entry declares embedded font files. */
  hasEmbeddedFace?: boolean;
}

/**
 * Lists `w:font` elements that have child markup. A self-closing element such
 * as `<w:font w:name="Arial"/>` declares no embedded faces, so it must never
 * borrow the children of the following entry.
 */
export function fontTableEntries(fontTableXml: string): FontTableEntry[] {
  const entries: FontTableEntry[] = [];
  const openTag = /<w:font\b([^>]*)>/gi;
  let match: RegExpExecArray | null;
  while ((match = openTag.exec(fontTableXml))) {
    const attributes = match[1] ?? "";
    if (/\/\s*$/.test(attributes)) {
      continue;
    }
    const close = fontTableXml.indexOf("</w:font>", openTag.lastIndex);
    if (close < 0) {
      break;
    }
    const family = attributes.match(/\bw:name="([^"]*)"/i)?.[1]?.trim();
    if (family) {
      const xml = fontTableXml.slice(openTag.lastIndex, close);
      const altName = xml
        .match(/<w:altName\b[^>]*\bw:val="([^"]+)"/i)?.[1]
        ?.trim();
      const hasEmbeddedFace =
        /<w:embed(?:Regular|Bold|Italic|BoldItalic)\b/i.test(xml);
      entries.push({
        family,
        xml,
        ...(altName ? { altName } : {}),
        ...(hasEmbeddedFace ? { hasEmbeddedFace: true } : {}),
      });
    }
    openTag.lastIndex = close + "</w:font>".length;
  }
  return entries;
}

/**
 * Lowercase family name -> declared `w:altName` substitute from `fontTable.xml`.
 */
export function fontTableSubstitutions(
  fontTableXml: string | undefined
): Map<string, string> {
  const map = new Map<string, string>();
  if (!fontTableXml) {
    return map;
  }
  for (const entry of fontTableEntries(fontTableXml)) {
    if (entry.altName) {
      map.set(entry.family.toLowerCase(), entry.altName);
    }
  }
  return map;
}

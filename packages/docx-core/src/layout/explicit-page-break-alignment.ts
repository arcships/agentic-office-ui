import type { ParagraphNode } from "../engine/types";

interface AlignedPageBreak {
  /** UTF-16 offset of the newline representing this marker in model text. */
  modelOffset: number;
  position: "leading" | "internal" | "trailing" | "only";
}

const TOKEN = /<\/?([\w.:-]+)((?:[^<>"']|"[^"]*"|'[^']*')*)>|([^<]+)/g;
const ENTITY = /&(?:#(\d+)|#x([\da-fA-F]+)|(amp|lt|gt|quot|apos));|&/g;
const ENTITIES: Record<string, string> = { amp: "&", lt: "<", gt: ">", quot: '"', apos: "'" };

const ATTRIBUTE = /\s+([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/y;
function parseAttributes(source: string): Map<string, string> | undefined {
  const result = new Map<string, string>();
  let cursor = 0;
  while (cursor < source.length) {
    ATTRIBUTE.lastIndex = cursor;
    const match = ATTRIBUTE.exec(source);
    if (!match) return source.slice(cursor).trim() ? undefined : result;
    const [, name, doubleQuoted, singleQuoted] = match;
    if (result.has(name)) return undefined;
    result.set(name, doubleQuoted ?? singleQuoted);
    cursor = ATTRIBUTE.lastIndex;
  }
  return result;
}

function decodeText(value: string): string | undefined {
  let invalid = false;
  const decoded = value.replace(ENTITY, (_match, decimal, hex, name) => {
    if (name) return ENTITIES[name];
    const cp = hex === undefined ? Number(decimal) : Number.parseInt(hex, 16);
    if (!(cp === 9 || cp === 10 || cp === 13 || (cp >= 32 && cp <= 0x10ffff &&
      !(cp >= 0xd800 && cp <= 0xdfff) && cp !== 0xfffe && cp !== 0xffff))) {
      invalid = true;
      return "";
    }
    return String.fromCodePoint(cp);
  });
  return invalid ? undefined : decoded;
}

/** Align direct Word runs without guessing around fields, links or revisions. */
export function alignExplicitParagraphPageBreaks(
  paragraph: ParagraphNode,
): AlignedPageBreak[] | undefined {
  const xml = paragraph.sourceXml;
  if (!xml?.includes("<w:br") || paragraph.paragraphMarkDeleted || paragraph.commentRanges?.length) {
    return undefined;
  }
  const runs: string[] = [];
  for (const child of paragraph.children) {
    if (child.type !== "text" || child.link || child.noteReference) return undefined;
    runs.push(child.text);
  }
  const chunks: string[] = [];
  const withoutHyphens: string[] = [];
  const stack: string[] = [];
  const markers: { offset: number; legacyOffset: number; contentOffset: number }[] = [];
  let length = 0;
  let legacyLength = 0;
  let contentLength = 0;
  let skipDepth = 0;
  let cursor = 0;
  let seenRoot = false;
  function append(text: string, legacy = text, isContent = true): void {
    chunks.push(text);
    withoutHyphens.push(legacy);
    length += text.length;
    legacyLength += legacy.length;
    if (isContent) contentLength += text.length;
  }

  for (const token of xml.matchAll(TOKEN)) {
    if (token.index !== cursor) return undefined;
    cursor += token[0].length;
    const [, name, attrs, text] = token;
    const parent = stack.at(-1);
    if (text !== undefined) {
      if (skipDepth) continue;
      if (parent === "w:t") {
        const decoded = decodeText(text);
        if (decoded === undefined) return undefined;
        append(decoded);
      } else if (text.trim()) return undefined;
      continue;
    }
    if (token[0].startsWith("</")) {
      if (parent !== name || attrs.trim()) return undefined;
      if (stack.length === skipDepth) skipDepth = 0;
      stack.pop();
      continue;
    }
    const empty = token[0].endsWith("/>");
    if (!skipDepth) {
      const attributes = parseAttributes(empty ? attrs.slice(0, -1) : attrs);
      if (!attributes) return undefined;
      const ns = attributes.get("xmlns:w");
      if (ns !== undefined && ns !== "http://schemas.openxmlformats.org/wordprocessingml/2006/main") return undefined;
      if (!parent) {
        if (seenRoot || name !== "w:p" || empty) return undefined;
        seenRoot = true;
      } else if (parent === "w:p" && name === "w:r") {
        // Only direct runs participate.
      } else if ((parent === "w:p" && name === "w:pPr") || (parent === "w:r" && name === "w:rPr")) {
        if (!empty) skipDepth = stack.length + 1;
      } else if (parent === "w:p" && empty && ["w:proofErr", "w:bookmarkStart", "w:bookmarkEnd"].includes(name)) {
        // Text-free paragraph markers.
      } else if (parent === "w:r") {
        if (name !== "w:t" && !empty) return undefined;
        switch (name) {
          case "w:t":
          case "w:lastRenderedPageBreak":
            break;
          case "w:tab":
            append("\t");
            break;
          case "w:cr":
            append("\n");
            break;
          case "w:noBreakHyphen":
            append("\u2011", "");
            break;
          case "w:br": {
            const value = attributes.get("w:type");
            if (value === "page") {
              markers.push({ offset: length, legacyOffset: legacyLength, contentOffset: contentLength });
              append("\n", "\n", false);
            } else if (value === undefined || value === "textWrapping") {
              append("\n");
            } else return undefined;
            break;
          }
          default:
            return undefined;
        }
      } else return undefined;
    }
    if (!empty) stack.push(name);
  }
  if (cursor !== xml.length || stack.length || !markers.length) return undefined;
  const modelText = runs.join("");
  const hasHyphens = modelText === chunks.join("");
  if (!hasHyphens && modelText !== withoutHyphens.join("")) return undefined;
  return markers.map(({ offset, legacyOffset, contentOffset }) => ({
    modelOffset: hasHyphens ? offset : legacyOffset,
    position: contentLength === 0 ? "only" : contentOffset === 0 ? "leading" :
      contentOffset === contentLength ? "trailing" : "internal",
  }));
}

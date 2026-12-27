import { unzipSync } from "fflate";
import { zipDocxArchive } from "../engine/zip-compress";
import { escapeXmlText } from "../engine/document-xml-patch";
import { cloneDocModelShallow, cloneDocNode, cloneParagraph, cloneTextRun } from "../engine/clone";
import { invalidateParagraphSourceXml } from "../engine/section-break";
import type { DocModel, DocNode, ParagraphChildNode, ParagraphNode, TableNode } from "../engine/types";

const UTF8_ENCODER = new TextEncoder();
const UTF8_DECODER = new TextDecoder("utf-8", { fatal: false });

export interface MergeDocxTemplateOptions {
  /** Substitute placeholders in `word/header*.xml`, `word/footer*.xml`, footnotes, and endnotes. Defaults to `true`. */
  includeHeadersFooters?: boolean;
  /** Remove repeat template rows when the bound array is empty. Defaults to `true`. */
  removeEmptyRows?: boolean;
  /** What to do when a `{{key}}` placeholder is missing from `data`. Defaults to `"preserve"`. */
  missingPolicy?: "preserve" | "empty";
}

export interface MergeDocxTemplateResult {
  bytes: Uint8Array;
  replacedCount: number;
  expandedRows: number;
  touchedParts: string[];
  preservedParts: string[];
}

function toUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
  return input instanceof Uint8Array ? input : new Uint8Array(input);
}

function decodeXmlEntities(text: string): string {
  return text
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex: string) =>
      String.fromCodePoint(Number.parseInt(hex, 16)),
    )
    .replace(/&#(\d+);/g, (_m, dec: string) =>
      String.fromCodePoint(Number.parseInt(dec, 10)),
    )
    .replace(/&amp;/g, "&");
}

function resolveTemplateValue(
  context: Record<string, unknown>,
  key: string,
): { found: boolean; value: unknown } {
  const trimmed = key.trim();
  if (Object.prototype.hasOwnProperty.call(context, trimmed)) {
    return { found: true, value: context[trimmed] };
  }
  const parts = trimmed.split(".");
  let current: unknown = context;
  for (const part of parts) {
    if (
      current !== null &&
      typeof current === "object" &&
      Object.prototype.hasOwnProperty.call(current, part)
    ) {
      current = (current as Record<string, unknown>)[part];
    } else {
      return { found: false, value: undefined };
    }
  }
  return { found: true, value: current };
}

function shouldScanPart(partName: string, includeHeadersFooters: boolean): boolean {
  const lower = partName.toLowerCase();
  if (lower === "word/document.xml") return true;
  if (!includeHeadersFooters) return false;
  return /^word\/(?:header|footer|footnotes|endnotes)\d*\.xml$/.test(lower);
}

interface TextNodeSpan {
  /** Index of the opening `<w:t...>` tag start within the XML snippet. */
  tagStart: number;
  /** Index right after `<w:t...>` opening tag (start of text content). */
  contentStart: number;
  /** Index of `</w:t>` closing tag start (end of text content). */
  contentEnd: number;
  /** Index right after `</w:t>` closing tag. */
  tagEnd: number;
  /** Original opening tag text (e.g. `<w:t xml:space="preserve">`). */
  openTag: string;
  /** Decoded character offset start within concatenated paragraph text. */
  textStart: number;
  /** Decoded character offset end within concatenated paragraph text. */
  textEnd: number;
  /** Decoded plain text of this `<w:t>` node. */
  decoded: string;
  /** Whether the original tag was self-closing `<w:t/>`. */
  selfClosing: boolean;
}

const WT_PATTERN = /<w:t\b([^>]*?)(?:\/>|>([\s\S]*?)<\/w:t>)/gi;

function collectTextNodeSpans(xml: string): { spans: TextNodeSpan[]; fullText: string } {
  const spans: TextNodeSpan[] = [];
  let fullText = "";
  WT_PATTERN.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = WT_PATTERN.exec(xml)) !== null) {
    const raw = match[0];
    const attrs = match[1] ?? "";
    const selfClosing = raw.endsWith("/>");
    const rawContent = selfClosing ? "" : (match[2] ?? "");
    const decoded = decodeXmlEntities(rawContent);
    const tagStart = match.index;
    const tagEnd = tagStart + raw.length;
    const openTagEnd = selfClosing ? tagEnd : tagStart + raw.indexOf(">") + 1;
    const contentStart = openTagEnd;
    const contentEnd = selfClosing ? tagEnd : tagEnd - "</w:t>".length;
    const openTag = selfClosing ? `<w:t${attrs}>` : xml.slice(tagStart, openTagEnd);
    const textStart = fullText.length;
    fullText += decoded;
    spans.push({
      tagStart,
      contentStart,
      contentEnd,
      tagEnd,
      openTag,
      textStart,
      textEnd: fullText.length,
      decoded,
      selfClosing,
    });
  }
  return { spans, fullText };
}

function ensureSpacePreserve(openTag: string, value: string): string {
  if (!value) return openTag;
  const needsPreserve = /^\s|\s$/.test(value);
  if (!needsPreserve || /\bxml:space\s*=/.test(openTag)) return openTag;
  return openTag.replace(/>$/, ' xml:space="preserve">');
}

function pruneEmptyRuns(paragraphXml: string): string {
  // Drop only plain `<w:r>` elements that hold nothing except optional `<w:rPr>` and
  // completely empty `<w:t></w:t>` / `<w:t/>`. Never cross `</w:r>`, never drop
  // whitespace-only `<w:t xml:space="preserve"> </w:t>`, and never touch non-text
  // run contents (`<w:tab/>`, `<w:br/>`, `<w:commentReference/>`, etc.).
  return paragraphXml.replace(
    /<w:r\b[^>]*>([\s\S]*?)<\/w:r>/g,
    (fullMatch, inner: string) => {
      const withoutRPr = inner.replace(
        /<w:rPr\b[^>]*>[\s\S]*?<\/w:rPr>|<w:rPr\b[^>]*\/>/g,
        "",
      );
      const withoutEmptyT = withoutRPr.replace(/<w:t\b[^>]*><\/w:t>|<w:t\b[^>]*\/>/g, "");
      return withoutEmptyT.trim().length === 0 ? "" : fullMatch;
    },
  );
}

/**
 * Apply split-run-safe string replacements to all `<w:t>` spans inside a
 * single `<w:p>` (or any XML fragment without crossing paragraph boundaries).
 * Preserves the first run's `<w:rPr>` formatting verbatim!
 */
function applyTextReplacementsToFragment(
  xml: string,
  replacements: ReadonlyArray<{ start: number; end: number; value: string }>,
): { xml: string; changed: boolean } {
  if (replacements.length === 0) return { xml, changed: false };
  const { spans } = collectTextNodeSpans(xml);
  if (spans.length === 0) return { xml, changed: false };

  const texts = spans.map((s) => s.decoded);
  // Apply from rightmost match to leftmost so offsets inside `texts` stay exact.
  const sorted = [...replacements].sort((a, b) => b.start - a.start);
  let changed = false;

  for (const rep of sorted) {
    let firstOverlap = -1;
    let lastOverlap = -1;
    for (let i = 0; i < spans.length; i += 1) {
      const s = spans[i]!;
      if (s.textEnd > rep.start && s.textStart < rep.end) {
        if (firstOverlap < 0) firstOverlap = i;
        lastOverlap = i;
      }
    }
    if (firstOverlap < 0) continue;
    changed = true;

    const first = spans[firstOverlap]!;
    const last = spans[lastOverlap]!;
    const localStart = Math.max(0, rep.start - first.textStart);
    const localEndInLast = Math.min(last.decoded.length, rep.end - last.textStart);

    if (firstOverlap === lastOverlap) {
      const before = texts[firstOverlap]!.slice(0, localStart);
      const after = texts[firstOverlap]!.slice(localEndInLast);
      texts[firstOverlap] = before + rep.value + after;
    } else {
      const before = texts[firstOverlap]!.slice(0, localStart);
      const after = texts[lastOverlap]!.slice(localEndInLast);
      texts[firstOverlap] = before + rep.value;
      for (let i = firstOverlap + 1; i < lastOverlap; i += 1) {
        texts[i] = "";
      }
      texts[lastOverlap] = after;
    }
  }

  if (!changed) return { xml, changed: false };

  // Reconstruct XML from right to left using original span byte/char coordinates.
  let out = xml;
  for (let i = spans.length - 1; i >= 0; i -= 1) {
    const s = spans[i]!;
    const nextText = texts[i]!;
    if (nextText === s.decoded && !s.selfClosing) continue;
    const encoded = escapeXmlText(nextText);
    const openTag = ensureSpacePreserve(s.openTag, nextText);
    const replacement = nextText.length === 0 ? `<w:t></w:t>` : `${openTag}${encoded}</w:t>`;
    out = out.slice(0, s.tagStart) + replacement + out.slice(s.tagEnd);
  }
  return { xml: pruneEmptyRuns(out), changed: true };
}

const PLACEHOLDER_PATTERN = /\{\{\s*([a-zA-Z0-9_.-]+)\s*\}\}/g;

function substitutePlaceholdersInFragment(
  xml: string,
  context: Record<string, unknown>,
  missingPolicy: "preserve" | "empty",
): { xml: string; replacedCount: number } {
  if (!xml.includes("{")) return { xml, replacedCount: 0 };
  const { fullText } = collectTextNodeSpans(xml);
  if (!fullText.includes("{{")) return { xml, replacedCount: 0 };

  const replacements: Array<{ start: number; end: number; value: string }> = [];
  PLACEHOLDER_PATTERN.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = PLACEHOLDER_PATTERN.exec(fullText)) !== null) {
    const key = match[1]!;
    const resolved = resolveTemplateValue(context, key);
    if (!resolved.found && missingPolicy === "preserve") continue;
    const stringVal =
      resolved.value === null || resolved.value === undefined ? "" : String(resolved.value);
    replacements.push({
      start: match.index,
      end: match.index + match[0].length,
      value: stringVal,
    });
  }

  if (replacements.length === 0) return { xml, replacedCount: 0 };
  const applied = applyTextReplacementsToFragment(xml, replacements);
  return { xml: applied.xml, replacedCount: applied.changed ? replacements.length : 0 };
}

/**
 * Find matching top-level `<w:p>...</w:p>` elements inside an XML fragment
 * (skipping self-closing `<w:p/>` and keeping track of nesting depth so
 * textbox paragraphs inside `<w:txbxContent>` are substituted independently).
 */
function substituteParagraphsInXml(
  xml: string,
  context: Record<string, unknown>,
  missingPolicy: "preserve" | "empty",
): { xml: string; replacedCount: number } {
  if (!xml.includes("{")) return { xml, replacedCount: 0 };
  const tagRe = /<\/?w:p\b[^>]*\/?>/gi;
  const stack: number[] = [];
  const ranges: Array<{ start: number; end: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = tagRe.exec(xml)) !== null) {
    const tag = match[0];
    if (tag.endsWith("/>")) continue;
    if (tag.startsWith("</")) {
      const start = stack.pop();
      if (start !== undefined && stack.length === 0) {
        ranges.push({ start, end: match.index + tag.length });
      }
    } else {
      stack.push(match.index);
    }
  }
  if (ranges.length === 0) {
    return substitutePlaceholdersInFragment(xml, context, missingPolicy);
  }

  let out = xml;
  let totalReplaced = 0;
  for (let i = ranges.length - 1; i >= 0; i -= 1) {
    const r = ranges[i]!;
    const slice = out.slice(r.start, r.end);
    if (!slice.includes("{")) continue;
    // Check if there's a nested <w:p> inside this paragraph (e.g. drawing textbox).
    const innerStart = slice.indexOf(">") + 1;
    const innerEnd = slice.lastIndexOf("</w:p>");
    const inner = slice.slice(innerStart, innerEnd);
    let result: { xml: string; replacedCount: number };
    if (/<w:p\b[^>]*>/i.test(inner)) {
      // Recurse for nested paragraphs first, then substitute only non-nested portions.
      const nested = substituteParagraphsInXml(inner, context, missingPolicy);
      const rebuilt = slice.slice(0, innerStart) + nested.xml + slice.slice(innerEnd);
      totalReplaced += nested.replacedCount;
      result = { xml: rebuilt, replacedCount: 0 };
    } else {
      result = substitutePlaceholdersInFragment(slice, context, missingPolicy);
    }
    if (result.xml !== slice) {
      out = out.slice(0, r.start) + result.xml + out.slice(r.end);
      totalReplaced += result.replacedCount;
    }
  }
  return { xml: out, replacedCount: totalReplaced };
}

function findMatchingTableRows(xml: string): Array<{ start: number; end: number }> {
  const tagRe = /<\/?w:tr\b[^>]*\/?>/gi;
  const stack: number[] = [];
  const rows: Array<{ start: number; end: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = tagRe.exec(xml)) !== null) {
    const tag = match[0];
    if (tag.endsWith("/>")) continue;
    if (tag.startsWith("</")) {
      const start = stack.pop();
      if (start !== undefined && stack.length === 0) {
        rows.push({ start, end: match.index + tag.length });
      }
    } else {
      stack.push(match.index);
    }
  }
  return rows;
}

function stripBlockTagFromRowXml(rowXml: string, markerRegex: RegExp): string {
  // Walk each <w:p> in the row and strip occurrences of markerRegex (even if split across <w:r> runs).
  const tagRe = /<\/?w:p\b[^>]*\/?>/gi;
  const stack: number[] = [];
  const ranges: Array<{ start: number; end: number }> = [];
  let match: RegExpExecArray | null;
  while ((match = tagRe.exec(rowXml)) !== null) {
    const tag = match[0];
    if (tag.endsWith("/>")) continue;
    if (tag.startsWith("</")) {
      const start = stack.pop();
      if (start !== undefined && stack.length === 0) {
        ranges.push({ start, end: match.index + tag.length });
      }
    } else {
      stack.push(match.index);
    }
  }

  let out = rowXml;
  for (let i = ranges.length - 1; i >= 0; i -= 1) {
    const r = ranges[i]!;
    const slice = out.slice(r.start, r.end);
    const { fullText } = collectTextNodeSpans(slice);
    const removals: Array<{ start: number; end: number; value: string }> = [];
    const re = new RegExp(markerRegex.source, "g");
    let m: RegExpExecArray | null;
    while ((m = re.exec(fullText)) !== null) {
      removals.push({ start: m.index, end: m.index + m[0].length, value: "" });
    }
    if (removals.length > 0) {
      const applied = applyTextReplacementsToFragment(slice, removals);
      out = out.slice(0, r.start) + applied.xml + out.slice(r.end);
    }
  }
  return out;
}

function expandTableRepeatBlocks(
  xml: string,
  rootData: Record<string, unknown>,
  options: Required<Pick<MergeDocxTemplateOptions, "removeEmptyRows" | "missingPolicy">>,
): { xml: string; expandedRows: number; replacedCount: number } {
  if (!xml.includes("{")) return { xml, expandedRows: 0, replacedCount: 0 };

  const rowRanges = findMatchingTableRows(xml);
  if (rowRanges.length === 0) return { xml, expandedRows: 0, replacedCount: 0 };

  const openTagRe = /\{\{#\s*([a-zA-Z0-9_.-]+)\s*\}\}/;
  const edits: Array<{ start: number; end: number; replacement: string }> = [];
  let expandedRows = 0;
  let replacedCount = 0;

  let i = 0;
  while (i < rowRanges.length) {
    const row = rowRanges[i]!;
    const rowXml = xml.slice(row.start, row.end);
    const { fullText } = collectTextNodeSpans(rowXml);
    const openMatch = openTagRe.exec(fullText);
    if (!openMatch) {
      i += 1;
      continue;
    }

    const key = openMatch[1]!;
    const closePattern = new RegExp(`\\{\\{\\/\\s*${key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*\\}\\}`);
    const openPattern = new RegExp(`\\{\\{#\\s*${key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*\\}\\}`);

    // Case 1: Single-row repeat block (`{{#key}} ... {{/key}}` inside one `<w:tr>`).
    if (closePattern.test(fullText)) {
      const resolved = resolveTemplateValue(rootData, key);
      if (resolved.found && Array.isArray(resolved.value)) {
        const items = resolved.value;
        const cleanTemplate = stripBlockTagFromRowXml(
          stripBlockTagFromRowXml(rowXml, openPattern),
          closePattern,
        );
        if (items.length === 0) {
          edits.push({
            start: row.start,
            end: row.end,
            replacement: options.removeEmptyRows ? "" : cleanTemplate,
          });
        } else {
          const clones: string[] = [];
          for (const item of items) {
            const itemCtx: Record<string, unknown> =
              item !== null && typeof item === "object" && !Array.isArray(item)
                ? { ...rootData, ...(item as Record<string, unknown>) }
                : { ...rootData, ".": item, this: item };
            const sub = substituteParagraphsInXml(cleanTemplate, itemCtx, options.missingPolicy);
            clones.push(sub.xml);
            replacedCount += sub.replacedCount;
          }
          expandedRows += items.length;
          edits.push({ start: row.start, end: row.end, replacement: clones.join("") });
        }
      }
      i += 1;
      continue;
    }

    // Case 2: Multi-row repeat block (`{{#key}}` in row i, `{{/key}}` in row j > i).
    let closeIdx = -1;
    for (let j = i + 1; j < rowRanges.length; j += 1) {
      const candXml = xml.slice(rowRanges[j]!.start, rowRanges[j]!.end);
      if (closePattern.test(collectTextNodeSpans(candXml).fullText)) {
        closeIdx = j;
        break;
      }
    }
    if (closeIdx > i) {
      const resolved = resolveTemplateValue(rootData, key);
      if (resolved.found && Array.isArray(resolved.value)) {
        const blockStart = rowRanges[i]!.start;
        const blockEnd = rowRanges[closeIdx]!.end;
        const templateRows = rowRanges.slice(i, closeIdx + 1).map((r, idx, arr) => {
          let rXml = xml.slice(r.start, r.end);
          if (idx === 0) rXml = stripBlockTagFromRowXml(rXml, openPattern);
          if (idx === arr.length - 1) rXml = stripBlockTagFromRowXml(rXml, closePattern);
          return rXml;
        });
        const items = resolved.value;
        if (items.length === 0) {
          edits.push({
            start: blockStart,
            end: blockEnd,
            replacement: options.removeEmptyRows ? "" : templateRows.join(""),
          });
        } else {
          const clones: string[] = [];
          for (const item of items) {
            const itemCtx: Record<string, unknown> =
              item !== null && typeof item === "object" && !Array.isArray(item)
                ? { ...rootData, ...(item as Record<string, unknown>) }
                : { ...rootData, ".": item, this: item };
            for (const tmplRow of templateRows) {
              const sub = substituteParagraphsInXml(tmplRow, itemCtx, options.missingPolicy);
              clones.push(sub.xml);
              replacedCount += sub.replacedCount;
            }
          }
          expandedRows += items.length * templateRows.length;
          edits.push({ start: blockStart, end: blockEnd, replacement: clones.join("") });
        }
      }
      i = closeIdx + 1;
      continue;
    }

    i += 1;
  }

  if (edits.length === 0) {
    return { xml, expandedRows: 0, replacedCount: 0 };
  }

  let out = xml;
  for (let idx = edits.length - 1; idx >= 0; idx -= 1) {
    const e = edits[idx]!;
    out = out.slice(0, e.start) + e.replacement + out.slice(e.end);
  }
  return { xml: out, expandedRows, replacedCount };
}

/**
 * Byte-preserving OOXML DOCX template merge.
 *
 * - Replaces `{{key}}` even when split across multiple `<w:r>` runs,
 *   preserving the FIRST run's `<w:rPr>` formatting.
 * - Expands table repeat blocks `{{#items}}...{{/items}}` by cloning the
 *   template `<w:tr>` row(s) per item and stripping marker tags cleanly.
 * - Copies every untouched ZIP part as its exact original `Uint8Array` bytes
 *   so SHA-256 hashes of parts like `docProps/custom.xml`, `word/styles.xml`,
 *   `word/fontTable.xml`, and `word/footer1.xml` remain 100% identical.
 */
export function mergeDocxTemplate(
  sourceBytes: Uint8Array | ArrayBuffer,
  data: Record<string, unknown>,
  options: MergeDocxTemplateOptions = {},
): MergeDocxTemplateResult {
  const includeHeadersFooters = options.includeHeadersFooters !== false;
  const removeEmptyRows = options.removeEmptyRows !== false;
  const missingPolicy = options.missingPolicy ?? "preserve";

  const archive = unzipSync(toUint8Array(sourceBytes));
  const nextArchive: Record<string, Uint8Array> = {};
  const touchedParts: string[] = [];
  const preservedParts: string[] = [];
  let totalReplaced = 0;
  let totalExpandedRows = 0;

  for (const [partName, rawBytes] of Object.entries(archive)) {
    if (!shouldScanPart(partName, includeHeadersFooters)) {
      nextArchive[partName] = rawBytes;
      preservedParts.push(partName);
      continue;
    }

    const xml = UTF8_DECODER.decode(rawBytes);
    if (!xml.includes("{{") && !xml.includes("{")) {
      nextArchive[partName] = rawBytes;
      preservedParts.push(partName);
      continue;
    }

    const rowPass = expandTableRepeatBlocks(xml, data, { removeEmptyRows, missingPolicy });
    const paraPass = substituteParagraphsInXml(rowPass.xml, data, missingPolicy);
    const partReplaced = rowPass.replacedCount + paraPass.replacedCount;
    const partExpanded = rowPass.expandedRows;

    if (paraPass.xml !== xml) {
      nextArchive[partName] = UTF8_ENCODER.encode(paraPass.xml);
      touchedParts.push(partName);
      totalReplaced += partReplaced;
      totalExpandedRows += partExpanded;
    } else {
      nextArchive[partName] = rawBytes;
      preservedParts.push(partName);
    }
  }

  return {
    bytes: zipDocxArchive(nextArchive),
    replacedCount: totalReplaced,
    expandedRows: totalExpandedRows,
    touchedParts,
    preservedParts,
  };
}

// ── In-memory DocModel fallback (used when executeDocxAgentToolCall runs standalone) ──

function replaceMatchesInParagraphRuns(
  paragraph: ParagraphNode,
  replacements: ReadonlyArray<{ start: number; end: number; value: string }>,
): boolean {
  if (replacements.length === 0) return false;
  const textSlots: Array<{ childIndex: number; textStart: number; textEnd: number }> = [];
  let fullText = "";
  paragraph.children.forEach((child, childIndex) => {
    if (child.type === "text") {
      const start = fullText.length;
      fullText += child.text;
      textSlots.push({ childIndex, textStart: start, textEnd: fullText.length });
    }
  });
  if (textSlots.length === 0) return false;

  const nextTexts = textSlots.map((slot) => (paragraph.children[slot.childIndex] as { text: string }).text);
  const sorted = [...replacements].sort((a, b) => b.start - a.start);
  let changed = false;

  for (const rep of sorted) {
    let firstIdx = -1;
    let lastIdx = -1;
    for (let i = 0; i < textSlots.length; i += 1) {
      const s = textSlots[i]!;
      if (s.textEnd > rep.start && s.textStart < rep.end) {
        if (firstIdx < 0) firstIdx = i;
        lastIdx = i;
      }
    }
    if (firstIdx < 0) continue;
    changed = true;
    const first = textSlots[firstIdx]!;
    const last = textSlots[lastIdx]!;
    const localStart = Math.max(0, rep.start - first.textStart);
    const localEndLast = Math.min(last.textEnd - last.textStart, rep.end - last.textStart);
    if (firstIdx === lastIdx) {
      nextTexts[firstIdx] =
        nextTexts[firstIdx]!.slice(0, localStart) +
        rep.value +
        nextTexts[firstIdx]!.slice(localEndLast);
    } else {
      nextTexts[firstIdx] = nextTexts[firstIdx]!.slice(0, localStart) + rep.value;
      for (let i = firstIdx + 1; i < lastIdx; i += 1) nextTexts[i] = "";
      nextTexts[lastIdx] = nextTexts[lastIdx]!.slice(localEndLast);
    }
  }
  if (!changed) return false;

  const slotMap = new Map<number, string>();
  textSlots.forEach((slot, i) => slotMap.set(slot.childIndex, nextTexts[i]!));
  const nextChildren: ParagraphChildNode[] = [];
  paragraph.children.forEach((child, idx) => {
    if (child.type === "text") {
      const txt = slotMap.get(idx) ?? "";
      if (txt.length > 0) {
        nextChildren.push({ ...cloneTextRun(child), text: txt });
      }
    } else {
      nextChildren.push(child);
    }
  });
  paragraph.children =
    nextChildren.length > 0 ? nextChildren : [{ type: "text", text: "" }];
  invalidateParagraphSourceXml(paragraph);
  return true;
}

function paragraphPlainText(p: ParagraphNode): string {
  return p.children
    .filter((c) => c.type === "text")
    .map((c) => (c.type === "text" ? c.text : ""))
    .join("");
}

function substituteParagraphModel(
  paragraph: ParagraphNode,
  context: Record<string, unknown>,
  missingPolicy: "preserve" | "empty",
): { paragraph: ParagraphNode; replacedCount: number } {
  const full = paragraphPlainText(paragraph);
  if (!full.includes("{{")) return { paragraph, replacedCount: 0 };
  const replacements: Array<{ start: number; end: number; value: string }> = [];
  PLACEHOLDER_PATTERN.lastIndex = 0;
  let m: RegExpExecArray | null;
  while ((m = PLACEHOLDER_PATTERN.exec(full)) !== null) {
    const resolved = resolveTemplateValue(context, m[1]!);
    if (!resolved.found && missingPolicy === "preserve") continue;
    replacements.push({
      start: m.index,
      end: m.index + m[0].length,
      value: resolved.value === null || resolved.value === undefined ? "" : String(resolved.value),
    });
  }
  if (replacements.length === 0) return { paragraph, replacedCount: 0 };
  const next = cloneParagraph(paragraph);
  const changed = replaceMatchesInParagraphRuns(next, replacements);
  return { paragraph: changed ? next : paragraph, replacedCount: changed ? replacements.length : 0 };
}

function stripMarkerInParagraphModel(paragraph: ParagraphNode, markerRe: RegExp): ParagraphNode {
  const full = paragraphPlainText(paragraph);
  const removals: Array<{ start: number; end: number; value: string }> = [];
  const re = new RegExp(markerRe.source, "g");
  let m: RegExpExecArray | null;
  while ((m = re.exec(full)) !== null) {
    removals.push({ start: m.index, end: m.index + m[0].length, value: "" });
  }
  if (removals.length === 0) return paragraph;
  const next = cloneParagraph(paragraph);
  replaceMatchesInParagraphRuns(next, removals);
  return next;
}

function mergeTableNodeModel(
  table: TableNode,
  data: Record<string, unknown>,
  options: { removeEmptyRows: boolean; missingPolicy: "preserve" | "empty" },
): { table: TableNode; changed: boolean; replacedCount: number; expandedRows: number } {
  let changed = false;
  let replacedCount = 0;
  let expandedRows = 0;
  const nextRows: TableNode["rows"] = [];

  for (const row of table.rows) {
    const rowText = row.cells
      .map((c) => c.nodes.map((n) => (n.type === "paragraph" ? paragraphPlainText(n) : "")).join("\n"))
      .join("\n");
    const openMatch = /\{\{#\s*([a-zA-Z0-9_.-]+)\s*\}\}/.exec(rowText);
    if (openMatch) {
      const key = openMatch[1]!;
      const escapedKey = key.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      const openRe = new RegExp(`\\{\\{#\\s*${escapedKey}\\s*\\}\\}`);
      const closeRe = new RegExp(`\\{\\{\\/\\s*${escapedKey}\\s*\\}\\}`);
      const resolved = resolveTemplateValue(data, key);
      if (closeRe.test(rowText) && resolved.found && Array.isArray(resolved.value)) {
        changed = true;
        if (resolved.value.length === 0) {
          if (!options.removeEmptyRows) {
            nextRows.push(row);
          }
          continue;
        }
        for (const item of resolved.value) {
          const itemCtx: Record<string, unknown> =
            item !== null && typeof item === "object" && !Array.isArray(item)
              ? { ...data, ...(item as Record<string, unknown>) }
              : { ...data, ".": item, this: item };
          const clonedCells = row.cells.map((cell) => ({
            ...cell,
            nodes: cell.nodes.map((node) => {
              if (node.type !== "paragraph") return cloneDocNode(node);
              let p = stripMarkerInParagraphModel(node, openRe);
              p = stripMarkerInParagraphModel(p, closeRe);
              const sub = substituteParagraphModel(p, itemCtx, options.missingPolicy);
              replacedCount += sub.replacedCount;
              return sub.paragraph;
            }),
          }));
          nextRows.push({ ...row, cells: clonedCells });
          expandedRows += 1;
        }
        continue;
      }
    }

    let rowChanged = false;
    const nextCells = row.cells.map((cell) => {
      let cellChanged = false;
      const nextNodes = cell.nodes.map((node) => {
        if (node.type === "paragraph") {
          const sub = substituteParagraphModel(node, data, options.missingPolicy);
          if (sub.replacedCount > 0) {
            cellChanged = true;
            replacedCount += sub.replacedCount;
          }
          return sub.paragraph;
        }
        const nested = mergeTableNodeModel(node, data, options);
        if (nested.changed) {
          cellChanged = true;
          replacedCount += nested.replacedCount;
          expandedRows += nested.expandedRows;
        }
        return nested.table;
      });
      if (cellChanged) rowChanged = true;
      return cellChanged ? { ...cell, nodes: nextNodes } : cell;
    });
    if (rowChanged) changed = true;
    nextRows.push(rowChanged ? { ...row, cells: nextCells } : row);
  }

  if (!changed) {
    return { table, changed: false, replacedCount: 0, expandedRows: 0 };
  }
  return {
    table: { ...table, rows: nextRows, sourceXml: undefined },
    changed: true,
    replacedCount,
    expandedRows,
  };
}

/**
 * In-memory `DocModel` version of `merge_template` (used when invoked without
 * raw ZIP bytes). Prefer `mergeDocxTemplate` or `session.applyAgentTransaction`
 * for exact byte-level blast-radius preservation.
 */
export function mergeDocxModelTemplate(
  model: DocModel,
  data: Record<string, unknown>,
  options: MergeDocxTemplateOptions = {},
): {
  model: DocModel;
  dirtyNodeIndexes: number[];
  replacedCount: number;
  expandedRows: number;
  headersFootersModified: boolean;
} {
  const includeHeadersFooters = options.includeHeadersFooters !== false;
  const removeEmptyRows = options.removeEmptyRows !== false;
  const missingPolicy = options.missingPolicy ?? "preserve";

  const next = cloneDocModelShallow(model);
  const dirtyNodeIndexes: number[] = [];
  let replacedCount = 0;
  let expandedRows = 0;
  let headersFootersModified = false;

  next.nodes = model.nodes.map((node, idx): DocNode => {
    if (node.type === "paragraph") {
      const sub = substituteParagraphModel(node, data, missingPolicy);
      if (sub.replacedCount > 0) {
        dirtyNodeIndexes.push(idx);
        replacedCount += sub.replacedCount;
      }
      return sub.paragraph;
    }
    const tbl = mergeTableNodeModel(node, data, { removeEmptyRows, missingPolicy });
    if (tbl.changed) {
      dirtyNodeIndexes.push(idx);
      replacedCount += tbl.replacedCount;
      expandedRows += tbl.expandedRows;
    }
    return tbl.table;
  });

  if (includeHeadersFooters) {
    const mergeStoryNodes = (nodes: DocNode[]): { nodes: DocNode[]; changed: boolean } => {
      let changed = false;
      const out = nodes.map((node) => {
        if (node.type === "paragraph") {
          const sub = substituteParagraphModel(node, data, missingPolicy);
          if (sub.replacedCount > 0) {
            changed = true;
            replacedCount += sub.replacedCount;
          }
          return sub.paragraph;
        }
        const tbl = mergeTableNodeModel(node, data, { removeEmptyRows, missingPolicy });
        if (tbl.changed) {
          changed = true;
          replacedCount += tbl.replacedCount;
          expandedRows += tbl.expandedRows;
        }
        return tbl.table;
      });
      return { nodes: changed ? out : nodes, changed };
    };

    next.metadata.headerSections = model.metadata.headerSections.map((h) => {
      const res = mergeStoryNodes(h.nodes);
      if (res.changed) headersFootersModified = true;
      return res.changed ? { ...h, nodes: res.nodes } : h;
    });
    next.metadata.footerSections = model.metadata.footerSections.map((f) => {
      const res = mergeStoryNodes(f.nodes);
      if (res.changed) headersFootersModified = true;
      return res.changed ? { ...f, nodes: res.nodes } : f;
    });
    if (model.metadata.sections) {
      next.metadata.sections = model.metadata.sections.map((sec) => {
        const hs = sec.headerSections.map((h) => {
          const res = mergeStoryNodes(h.nodes);
          if (res.changed) headersFootersModified = true;
          return res.changed ? { ...h, nodes: res.nodes } : h;
        });
        const fs = sec.footerSections.map((f) => {
          const res = mergeStoryNodes(f.nodes);
          if (res.changed) headersFootersModified = true;
          return res.changed ? { ...f, nodes: res.nodes } : f;
        });
        return { ...sec, headerSections: hs, footerSections: fs };
      });
    }
  }

  return {
    model: dirtyNodeIndexes.length > 0 || headersFootersModified ? next : model,
    dirtyNodeIndexes,
    replacedCount,
    expandedRows,
    headersFootersModified,
  };
}

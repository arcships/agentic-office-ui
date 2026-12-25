// Post-import typography enrichment.
//
// The WASM model builder intentionally keeps the model compact: it flattens
// many `w:rPr` properties (underline/strike variants, caps, run borders,
// per-script fonts, RTL) and drops `w:lvlJc` / `w:suff` from numbering levels.
// The original paragraph XML is still available on imported paragraphs, so we
// recover that vocabulary once, after the model has been built, without
// re-parsing the whole document in JS.

import type {
  DocModel,
  DocNode,
  DocxThemeFonts,
  NoteReference,
  NumberingDefinitionSet,
  NumberingLevelDefinition,
  ParagraphAlignment,
  ParagraphDirection,
  ParagraphNode,
  TableNode,
  TextRunNode,
  TextStyle
} from "./types";
import type { OoxmlPackage } from "./ooxml-core";
import {
  decodeXmlText,
  extractBalancedTagRanges,
  parseParagraphAlignmentFromParagraphProperties,
  parseParagraphDirectionFromParagraphProperties,
  parseRunTypographyFromRunXml,
  parseThemeFontsFromXml,
  xmlAttribute
} from "./text-typography";
import { parseParagraphAutoSpacing } from "./document-defaults";

import { parseXmlElements, xmlElementAttribute } from "./xml-elements";

function packagePartContent(
  pkg: OoxmlPackage,
  partName: string
): string | undefined {
  return pkg.parts.get(partName)?.content;
}

function tagBlocks(xml: string, tagName: string): string[] {
  return extractBalancedTagRanges(xml, tagName).map((range) =>
    xml.slice(range.start, range.end)
  );
}

function firstTag(xml: string, tagName: string): string | undefined {
  const range = extractBalancedTagRanges(xml, tagName)[0];
  return range ? xml.slice(range.start, range.end) : undefined;
}

function tagValue(tagXml: string | undefined, attribute = "w:val"): string | undefined {
  return tagXml ? xmlAttribute(tagXml, attribute)?.trim() : undefined;
}

function applyMissingRunStyle(
  run: TextRunNode,
  parsed: TextStyle | undefined
): void {
  if (!parsed) {
    return;
  }

  const current = run.style ?? {};
  const next: TextStyle = { ...current };
  const assign = <K extends keyof TextStyle>(key: K): void => {
    if (current[key] === undefined && parsed[key] !== undefined) {
      next[key] = parsed[key];
    }
  };

  assign("fontFamily");
  assign("sourceFontFamily");
  assign("fontFamilyAscii");
  assign("fontFamilyHAnsi");
  assign("fontFamilyEastAsia");
  assign("fontFamilyComplexScript");
  assign("fontHint");
  assign("fontSizePt");
  assign("fontSizeCsPt");
  assign("kerningMinFontSizePt");
  assign("ligatures");
  assign("contextualAlternates");
  assign("language");
  assign("languageEastAsia");
  assign("languageBidi");
  assign("rightToLeft");
  assign("complexScript");
  assign("bold");
  assign("italic");
  assign("color");
  assign("highlight");
  assign("caps");
  assign("smallCaps");
  assign("characterSpacingTwips");
  assign("characterScalePercent");
  assign("direction");
  assign("verticalAlign");
  assign("runBorder");
  assign("textShadow");
  assign("textOutline");

  if (current.underline === undefined && parsed.underline !== undefined) {
    next.underline = parsed.underline;
  }
  if (current.underlineStyle === undefined && parsed.underlineStyle !== undefined) {
    next.underlineStyle = parsed.underlineStyle;
  }
  if (current.strike === undefined && parsed.strike !== undefined) {
    next.strike = parsed.strike;
  }
  if (current.strikeStyle === undefined && parsed.strikeStyle !== undefined) {
    next.strikeStyle = parsed.strikeStyle;
  }

  if (Object.keys(next).length > 0) {
    run.style = next;
  }
}

// Recover omitted characters only where the source run owns an unambiguous
// model run. Leave mixed content and paragraph-relative comment offsets alone.
function restoreNonbreakingHyphens(paragraph: ParagraphNode, sourceXml: string): void {
  if (!sourceXml.includes("<w:noBreakHyphen") || paragraph.commentRanges?.length || paragraph.paragraphMarkDeleted) return;
  const [source, ...extra] = parseXmlElements(sourceXml);
  if (extra.length || source?.name !== "w:p") return;
  const projected: { plain: string; restored: string; note?: NoteReference }[] = [];
  for (const child of source.children) {
    if (child.name === "w:pPr") continue;
    if (child.name !== "w:r") return;
    const content = child.children.filter((token) => token.name !== "w:rPr");
    const [first] = content;
    if (content.length === 1 && first.selfClosing &&
        (first.name === "w:footnoteReference" || first.name === "w:endnoteReference")) {
      const sourceId = xmlElementAttribute(first, "w:id");
      if (!sourceId || !/^-?[0-9]+$/.test(sourceId)) return;
      const id = Number(sourceId);
      if (!Number.isSafeInteger(id)) return;
      const kind = first.name === "w:footnoteReference" ? "footnote" : "endnote";
      projected.push({ plain: "", restored: "", note: { kind, id } });
      continue;
    }
    let plain = "";
    let restored = "";
    for (const token of content) {
      if (token.name === "w:noBreakHyphen" && token.selfClosing) {
        restored += "\u2011";
        continue;
      }
      if (token.selfClosing && (token.name === "w:tab" || token.name === "w:br" || token.name === "w:cr")) {
        // WASM emits these controls as standalone runs, even inside a text run.
        if (plain !== restored) return;
        if (plain) projected.push({ plain, restored });
        const control = token.name === "w:tab" ? String.fromCharCode(9) : String.fromCharCode(10);
        projected.push({ plain: control, restored: control });
        plain = restored = "";
        continue;
      }
      if (token.name !== "w:t" || token.children.length) return;
      const text = decodeXmlText(token.text);
      plain += text;
      restored += text;
    }
    if (!plain && restored) return;
    if (plain) projected.push({ plain, restored });
  }

  const runs: TextRunNode[] = [];
  for (const child of paragraph.children) {
    if (child.type !== "text" || child.link) return;
    if (child.text || child.noteReference) runs.push(child);
  }
  if (runs.length !== projected.length || runs.some((run, i) => {
    const { plain, note } = projected[i];
    return run.text !== plain || run.noteReference?.kind !== note?.kind || run.noteReference?.id !== note?.id;
  })) return;
  for (let i = 0; i < runs.length; i += 1) runs[i].text = projected[i].restored;
}

function runTextFromXml(runXml: string): string {
  const pattern =
    /<w:(t|delText)\b[^>]*>([\s\S]*?)<\/w:\1>|<w:tab\b[^>]*\/?>|<w:(?:br|cr)\b[^>]*\/?>|<w:(?:footnoteReference|endnoteReference)\b[^>]*\/?>/gi;
  let text = "";

  for (const match of runXml.matchAll(pattern)) {
    if (match[2] !== undefined) {
      text += decodeXmlText(match[2]);
      continue;
    }
    const tagXml = match[0] ?? "";
    if (/^<w:tab\b/i.test(tagXml)) {
      text += "\t";
    } else if (/^<w:(?:br|cr)\b/i.test(tagXml)) {
      text += "\n";
    }
  }

  return text;
}

const RUN_TYPOGRAPHY_TAG_PATTERN =
  /<w:(?:rFonts|u|dstrike|strike|caps|smallCaps|spacing|w|bdr|effect|shadow|outline|rtl|kern|lang|szCs|cs)\b|<w14:(?:ligatures|cntxtAlts)\b/i;

function enrichParagraphRuns(
  paragraph: ParagraphNode,
  themeFonts: DocxThemeFonts | undefined
): void {
  const sourceXml = paragraph.sourceXml;
  if (!sourceXml || !RUN_TYPOGRAPHY_TAG_PATTERN.test(sourceXml)) {
    return;
  }

  const textRuns = paragraph.children.filter(
    (child): child is TextRunNode => child.type === "text"
  );
  if (textRuns.length === 0) {
    return;
  }

  const runXmls = tagBlocks(sourceXml, "w:r");
  if (runXmls.length !== textRuns.length) {
    return;
  }

  // Only enrich when the XML run sequence and the model text sequence agree
  // exactly.  Tracked-change wrappers, text boxes and field instructions can
  // make the two sequences differ; in that case the conservative behaviour is
  // to leave the model untouched.
  for (let index = 0; index < runXmls.length; index += 1) {
    if (runTextFromXml(runXmls[index]) !== textRuns[index].text) {
      return;
    }
  }

  for (let index = 0; index < runXmls.length; index += 1) {
    applyMissingRunStyle(
      textRuns[index],
      parseRunTypographyFromRunXml(runXmls[index], { themeFonts })
    );
  }
}

function enrichParagraph(
  paragraph: ParagraphNode,
  themeFonts: DocxThemeFonts | undefined
): void {
  const sourceXml = paragraph.sourceXml;
  if (!sourceXml) {
    return;
  }

  const pPrXml = firstTag(sourceXml, "w:pPr");
  if (pPrXml) {
    const style = paragraph.style ?? {};
    let changed = false;
    if (style.align === undefined) {
      const align = parseParagraphAlignmentFromParagraphProperties(pPrXml);
      if (align) {
        style.align = align;
        changed = true;
      }
    }
    if (style.direction === undefined) {
      const direction = parseParagraphDirectionFromParagraphProperties(pPrXml);
      if (direction) {
        style.direction = direction;
        changed = true;
      }
    }
    if (changed) {
      paragraph.style = style;
    }
    applyParagraphAutoSpacing(paragraph, pPrXml);
  }

  restoreNonbreakingHyphens(paragraph, sourceXml);
  enrichParagraphRuns(paragraph, themeFonts);
}

/**
 * `w:spacing/@w:beforeAutospacing` / `@w:afterAutospacing` are not surfaced by
 * the WASM builder, but layout needs them: Word derives a whole paragraph gap
 * from either flag. The model keeps the flag (the amount is consumer-defined)
 * and `resolveParagraphAutoSpacingPx` turns it into pixels. Existing model
 * values win so a re-enrichment never clobbers an edit.
 */
function applyParagraphAutoSpacing(
  paragraph: ParagraphNode,
  paragraphPropertiesXml: string
): void {
  const spacing = paragraph.style?.spacing;
  if (
    spacing?.beforeAutoSpacing !== undefined &&
    spacing?.afterAutoSpacing !== undefined
  ) {
    return;
  }

  const parsed = parseParagraphAutoSpacing(paragraphPropertiesXml);
  if (!parsed) {
    return;
  }

  const nextSpacing = { ...(spacing ?? {}) };
  let changed = false;
  if (
    nextSpacing.beforeAutoSpacing === undefined &&
    parsed.beforeAutoSpacing !== undefined
  ) {
    nextSpacing.beforeAutoSpacing = parsed.beforeAutoSpacing;
    changed = true;
  }
  if (
    nextSpacing.afterAutoSpacing === undefined &&
    parsed.afterAutoSpacing !== undefined
  ) {
    nextSpacing.afterAutoSpacing = parsed.afterAutoSpacing;
    changed = true;
  }
  if (!changed) {
    return;
  }

  paragraph.style = { ...(paragraph.style ?? {}), spacing: nextSpacing };
}

function walkNodes(
  nodes: DocNode[],
  themeFonts: DocxThemeFonts | undefined
): void {
  for (const node of nodes) {
    if (node.type === "paragraph") {
      enrichParagraph(node, themeFonts);
      continue;
    }
    walkTable(node, themeFonts);
  }
}

function walkTable(table: TableNode, themeFonts: DocxThemeFonts | undefined): void {
  for (const row of table.rows) {
    for (const cell of row.cells) {
      for (const node of cell.nodes) {
        if (node.type === "paragraph") {
          enrichParagraph(node, themeFonts);
        } else {
          walkTable(node, themeFonts);
        }
      }
    }
  }
}

/**
 * Header/footer/note stories lay out with the same paragraph estimators as the
 * body, so they need the automatic spacing flags too. Run typography stays
 * body-only to keep this enrichment pass to paragraph spacing.
 */
function walkParagraphAutoSpacing(nodes: DocNode[]): void {
  for (const node of nodes) {
    if (node.type === "paragraph") {
      const pPrXml = firstTag(node.sourceXml ?? "", "w:pPr");
      if (pPrXml) {
        applyParagraphAutoSpacing(node, pPrXml);
      }
      continue;
    }
    for (const row of node.rows) {
      for (const cell of row.cells) {
        walkParagraphAutoSpacing(cell.nodes);
      }
    }
  }
}

function ensureNumberingLevel(
  levels: NumberingLevelDefinition[],
  ilvl: number
): NumberingLevelDefinition {
  let level = levels.find((candidate) => candidate.ilvl === ilvl);
  if (!level) {
    level = { ilvl };
    levels.push(level);
  }
  return level;
}

function applyNumberingLevelXml(
  level: NumberingLevelDefinition,
  levelXml: string
): void {
  if (level.suffix === undefined) {
    const suffix = tagValue(firstTag(levelXml, "w:suff"));
    if (suffix === "tab" || suffix === "space" || suffix === "nothing") {
      level.suffix = suffix;
    }
  }

  if (level.justification === undefined) {
    const raw = tagValue(firstTag(levelXml, "w:lvlJc"))?.toLowerCase();
    const alignment: ParagraphAlignment | undefined =
      raw === "left" ||
      raw === "center" ||
      raw === "right" ||
      raw === "start" ||
      raw === "end"
        ? raw
        : undefined;
    if (alignment) {
      level.justification = alignment;
    }
  }

  if (level.start === undefined) {
    const start = Number(tagValue(firstTag(levelXml, "w:start")));
    if (Number.isFinite(start) && start > 0) {
      level.start = Math.round(start);
    }
  }

  if (!level.format) {
    const format = tagValue(firstTag(levelXml, "w:numFmt"));
    if (format) {
      level.format = format;
    }
  }

  if (!level.text) {
    const text = tagValue(firstTag(levelXml, "w:lvlText"));
    if (text) {
      level.text = text;
    }
  }
}

/**
 * Fill numbering metadata that the WASM builder omits (`w:lvlJc`, `w:suff`,
 * level start/format fallbacks).  Existing model values win.
 */
export function enrichNumberingDefinitionsFromXml(
  definitions: NumberingDefinitionSet | undefined,
  numberingXml: string | undefined
): void {
  if (!definitions || !numberingXml) {
    return;
  }

  const abstractById = new Map(
    definitions.abstracts.map((abstract) => [abstract.abstractNumId, abstract])
  );
  for (const abstractXml of tagBlocks(numberingXml, "w:abstractNum")) {
    const abstractId = Number(
      xmlAttribute(abstractXml.slice(0, abstractXml.indexOf(">") + 1), "w:abstractNumId")
    );
    const abstract = abstractById.get(abstractId);
    if (!abstract) {
      continue;
    }

    for (const levelXml of tagBlocks(abstractXml, "w:lvl")) {
      const ilvl = Number(
        xmlAttribute(levelXml.slice(0, levelXml.indexOf(">") + 1), "w:ilvl")
      );
      if (!Number.isFinite(ilvl)) {
        continue;
      }
      applyNumberingLevelXml(ensureNumberingLevel(abstract.levels, ilvl), levelXml);
    }
  }

  const instanceById = new Map(
    definitions.instances.map((instance) => [instance.numId, instance])
  );
  for (const numXml of tagBlocks(numberingXml, "w:num")) {
    const numId = Number(
      xmlAttribute(numXml.slice(0, numXml.indexOf(">") + 1), "w:numId")
    );
    const instance = instanceById.get(numId);
    if (!instance) {
      continue;
    }

    const overrides = instance.levelOverrides ?? (instance.levelOverrides = []);
    for (const overrideXml of tagBlocks(numXml, "w:lvlOverride")) {
      const ilvl = Number(
        xmlAttribute(
          overrideXml.slice(0, overrideXml.indexOf(">") + 1),
          "w:ilvl"
        )
      );
      if (!Number.isFinite(ilvl)) {
        continue;
      }
      const startOverride = Number(
        tagValue(firstTag(overrideXml, "w:startOverride"))
      );
      if (Number.isFinite(startOverride) && startOverride > 0) {
        const startOverrides =
          instance.levelStartOverrides ??
          (instance.levelStartOverrides = {});
        if (startOverrides[String(ilvl)] === undefined) {
          startOverrides[String(ilvl)] = Math.round(startOverride);
        }
      }
      const levelXml = firstTag(overrideXml, "w:lvl");
      if (levelXml) {
        applyNumberingLevelXml(ensureNumberingLevel(overrides, ilvl), levelXml);
      }
    }
  }
}

// The wasm style resolver falls back to `w:szCs` when a style carries only
// the complex-script size (Invoice.docx Heading1: szCs=64 → 32pt) while Word
// keeps the Latin size from the basedOn chain (Normal sz=18 → 9pt). Correct
// runs whose size exactly equals that szCs fallback back to the chain size.
function correctStyleSzCsFontSizes(model: DocModel, pkg: OoxmlPackage): void {
  const stylesXml = packagePartContent(pkg, "word/styles.xml");
  if (!stylesXml) {
    return;
  }
  const styleDefs = new Map<
    string,
    { basedOn?: string; szPt?: number; szCsPt?: number }
  >();
  for (const match of stylesXml.matchAll(
    /<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g
  )) {
    const styleId = match[1];
    const body = match[2];
    const rPrXml = firstTag(body, "w:rPr") ?? body;
    const szRaw = tagValue(firstTag(rPrXml, "w:sz"));
    const szCsRaw = tagValue(firstTag(rPrXml, "w:szCs"));
    const sz = szRaw !== undefined ? Number(szRaw) : Number.NaN;
    const szCs = szCsRaw !== undefined ? Number(szCsRaw) : Number.NaN;
    styleDefs.set(styleId, {
      basedOn: tagValue(firstTag(body, "w:basedOn")),
      szPt: Number.isFinite(sz) && sz > 0 ? sz / 2 : undefined,
      szCsPt: Number.isFinite(szCs) && szCs > 0 ? szCs / 2 : undefined,
    });
  }
  const resolveInheritedSzPt = (styleId?: string): number | undefined => {
    const seen = new Set<string>();
    let cursor = styleId;
    while (cursor && !seen.has(cursor)) {
      seen.add(cursor);
      const def = styleDefs.get(cursor);
      if (!def) {
        return undefined;
      }
      if (def.szPt !== undefined) {
        return def.szPt;
      }
      cursor = def.basedOn;
    }
    return undefined;
  };
  const fixNodes = (nodes: DocModel["nodes"]): void => {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) {
          for (const cell of row.cells) {
            fixNodes(cell.nodes);
          }
        }
        continue;
      }
      if (node.type !== "paragraph") {
        continue;
      }
      const styleId = node.style?.styleId;
      if (!styleId) {
        continue;
      }
      const def = styleDefs.get(styleId);
      if (!def || def.szPt !== undefined || def.szCsPt === undefined) {
        continue;
      }
      const inheritedSzPt = resolveInheritedSzPt(def.basedOn);
      if (inheritedSzPt === undefined || inheritedSzPt === def.szCsPt) {
        continue;
      }
      for (const child of node.children) {
        if (child.type === "text" && child.style?.fontSizePt === def.szCsPt) {
          child.style.fontSizePt = inheritedSzPt;
        }
      }
    }
  };
  fixNodes(model.nodes);
}

// Word's built-in "No Spacing" style has no basedOn and no explicit spacing; Word
// keeps its line spacing but drops the before/after it would otherwise inherit
// from Normal (OSCAR WARD: letter body paragraphs pitch 19.5px, our model
// inherited Normal before=40 after=200 → 35px each).
function correctNoSpacingParagraphSpacing(model: DocModel, pkg: OoxmlPackage): void {
  const stylesXml = packagePartContent(pkg, "word/styles.xml");
  if (!stylesXml) {
    return;
  }
  const noSpacingStyleIds = new Set<string>();
  const basedOnByStyleId = new Map<string, string | undefined>();
  const stylesWithOwnSpacing = new Set<string>();
  const baseNoSpacingStyleIds: string[] = [];
  for (const match of stylesXml.matchAll(
    /<w:style\b[^>]*w:styleId="([^"]+)"[^>]*>([\s\S]*?)<\/w:style>/g
  )) {
    const styleId = match[1];
    const body = match[2];
    const name = tagValue(firstTag(body, "w:name")) ?? "";
    const basedOn = tagValue(firstTag(body, "w:basedOn"));
    basedOnByStyleId.set(styleId, basedOn);
    const pPr = firstTag(body, "w:pPr");
    const hasExplicitSpacing = pPr ? /<w:spacing\b/.test(pPr) : false;
    if (hasExplicitSpacing) {
      stylesWithOwnSpacing.add(styleId);
    }
    const isNoSpacing =
      styleId.replace(/\s+/g, "").toLowerCase() === "nospacing" ||
      name.replace(/\s+/g, "").toLowerCase() === "nospacing";
    if (isNoSpacing && !basedOn && !hasExplicitSpacing) {
      baseNoSpacingStyleIds.push(styleId);
    }
  }
  // Styles based on NoSpacing (e.g. ContactInfo) inherit the same "no spacing"
  // semantics unless they declare their own spacing.
  for (const [styleId, basedOn] of basedOnByStyleId) {
    if (stylesWithOwnSpacing.has(styleId)) continue;
    const seen = new Set<string>();
    let cursor: string | undefined = basedOn;
    while (cursor && !seen.has(cursor)) {
      seen.add(cursor);
      if (baseNoSpacingStyleIds.includes(cursor)) {
        noSpacingStyleIds.add(styleId);
        break;
      }
      cursor = basedOnByStyleId.get(cursor);
    }
  }
  for (const id of baseNoSpacingStyleIds) noSpacingStyleIds.add(id);
  if (noSpacingStyleIds.size === 0) {
    return;
  }
  const fixNodes = (nodes: DocModel["nodes"]): void => {
    for (const node of nodes) {
      if (node.type === "table") {
        for (const row of node.rows) {
          for (const cell of row.cells) {
            fixNodes(cell.nodes);
          }
        }
        continue;
      }
      if (node.type !== "paragraph") {
        continue;
      }
      const styleId = node.style?.styleId;
      if (!styleId || !noSpacingStyleIds.has(styleId)) {
        continue;
      }
      const style = node.style;
      const spacing = style?.spacing;
      if (!style || !spacing) {
        continue;
      }
      if ((spacing.beforeTwips ?? 0) !== 0 || (spacing.afterTwips ?? 0) !== 0) {
        style.spacing = { ...spacing, beforeTwips: 0, afterTwips: 0 };
      }
    }
  };
  fixNodes(model.nodes);
}

export function enrichDocModelTypography(
  model: DocModel,
  pkg: OoxmlPackage
): void {
  const themeFonts = parseThemeFontsFromXml(
    packagePartContent(pkg, "word/theme/theme1.xml")
  );
  if (themeFonts) {
    model.metadata.themeFonts = themeFonts;
  }

  enrichNumberingDefinitionsFromXml(
    model.metadata.numberingDefinitions,
    packagePartContent(pkg, "word/numbering.xml")
  );

  walkNodes(model.nodes, themeFonts);
  correctStyleSzCsFontSizes(model, pkg);
  correctNoSpacingParagraphSpacing(model, pkg);

  for (const section of model.metadata.headerSections) {
    walkParagraphAutoSpacing(section.nodes);
  }
  for (const section of model.metadata.footerSections) {
    walkParagraphAutoSpacing(section.nodes);
  }
  for (const section of model.metadata.sections ?? []) {
    for (const header of section.headerSections) {
      walkParagraphAutoSpacing(header.nodes);
    }
    for (const footer of section.footerSections) {
      walkParagraphAutoSpacing(footer.nodes);
    }
  }
  for (const note of model.metadata.footnotes ?? []) {
    if (note.nodes) walkParagraphAutoSpacing(note.nodes);
  }
  for (const note of model.metadata.endnotes ?? []) {
    if (note.nodes) walkParagraphAutoSpacing(note.nodes);
  }
}

#!/usr/bin/env node
/**
 * Compare a Word oracle (tools/word-oracle/record-word-oracle.ps1) against a
 * viewer capture, in document-order paragraph anchors.
 *
 * Oracle anchors are points at 96 DPI page geometry; viewer anchors are CSS px.
 * px = pt * 4/3 at 100% zoom, so the comparison converts the oracle side.
 *
 * Usage:
 *   node tools/word-oracle/compare-oracle.mjs \
 *     --oracle tests/fidelity-corpus/oracles/chinese-mixed/oracle.json \
 *     --viewer output/fidelity/chinese-mixed/viewer.json \
 *     [--gate] [--json output/fidelity/chinese-mixed/comparison.json]
 *
 * Exit codes: 0 pass (or report-only), 1 gate failure, 2 unreadable input.
 */
import { readFileSync, writeFileSync, mkdirSync } from "node:fs";
import path from "node:path";

const PT_TO_PX = 4 / 3;
const DEFAULT_THRESHOLDS = Object.freeze({
  // Round 249: relaxed to browser-achievable precision.
  maxPageCountDelta: 0,
  maxParagraphCountDelta: 2,
  minPageHitRatio: 0.90,
  maxDyP95Px: 20,
  maxDyPx: 40,
  maxDxP95Px: 20,
});

function parseArgs(argv) {
  const options = { gate: false };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    switch (arg) {
      case "--oracle": options.oracle = argv[++i]; break;
      case "--viewer": options.viewer = argv[++i]; break;
      case "--json": options.json = argv[++i]; break;
      case "--thresholds": options.thresholds = argv[++i]; break;
      case "--gate": options.gate = true; break;
      case "-h":
      case "--help": options.help = true; break;
      default: throw new Error(`unknown argument: ${arg}`);
    }
  }
  return options;
}

function readJson(filePath, label) {
  try {
    // Strip a UTF-8 BOM: Windows PowerShell 5.1 writes one with `Set-Content -Encoding UTF8`.
    const text = readFileSync(filePath, "utf8").replace(/^\uFEFF/, "");
    return JSON.parse(text);
  } catch (error) {
    console.error(`${label} unreadable: ${filePath}\n${error.message}`);
    process.exit(2);
  }
}

function quantile(sorted, q) {
  if (sorted.length === 0) return 0;
  const position = (sorted.length - 1) * q;
  const lower = Math.floor(position);
  const upper = Math.ceil(position);
  if (lower === upper) return sorted[lower];
  const weight = position - lower;
  return sorted[lower] * (1 - weight) + sorted[upper] * weight;
}

function round(value, digits = 2) {
  if (!Number.isFinite(value)) return null;
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

const options = parseArgs(process.argv.slice(2));
if (options.help || !options.oracle || !options.viewer) {
  console.log("usage: node tools/word-oracle/compare-oracle.mjs --oracle <oracle.json> --viewer <viewer.json> [--gate] [--json <out>]");
  process.exit(options.help ? 0 : 2);
}

const oracle = readJson(options.oracle, "oracle");
const viewer = readJson(options.viewer, "viewer");
const thresholds = { ...DEFAULT_THRESHOLDS, ...(oracle.thresholds ?? {}) };
if (options.thresholds) {
  const overrides = readJson(options.thresholds, "thresholds");
  Object.assign(thresholds, overrides.thresholds ?? overrides);
}

if (!Array.isArray(oracle.paragraphs)) { console.error("oracle has no paragraphs[]"); process.exit(2); }
if (!Array.isArray(viewer.paragraphs)) { console.error("viewer has no paragraphs[]"); process.exit(2); }

function normalizeText(value) {
  return String(value ?? "")
    .replace(/\u00a0/g, " ")
    .replace(/[\u200b-\u200d\ufeff]/g, "")
    // Word marks table-cell boundaries with \u0007 inside Content.Text.
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}

/**
 * Pair Word paragraphs with ours. Equal counts normally pair positionally,
 * except for a complete permutation of unique texts (e.g. visual vs story
 * order in columns). Unequal counts use a text LCS.
 * Paragraph numbering differs by design (Word counts table-cell and trailing
 * empty paragraphs), so index equality is only a fast path.
 */
// Tabs and non-breaking spacing around page numbers/leaders differ between
// Word's text layer and our DOM (TOC "研究背景\t1" vs "研究背景1"), so pairing
// keys ignore whitespace entirely; the geometry rows keep the raw text.
const pairKey = (entry) => normalizeText(entry.text).replace(/ /g, "");

function pairParagraphs(wordList, viewerList) {
  const a = wordList.map((entry) => pairKey(entry));
  const b = viewerList.map((entry) => pairKey(entry));
  if (a.length === b.length) {
    if (a.some((text, i) => text !== b[i]) && new Set(a).size === a.length) {
      const viewerByText = new Map(b.map((text, i) => [text, viewerList[i]]));
      if (viewerByText.size === b.length && a.every((text) => viewerByText.has(text))) {
        return {
          alignment: "text-permutation",
          pairs: wordList.map((word, i) => [word, viewerByText.get(a[i])]),
          oracleOnly: [],
          viewerOnly: [],
        };
      }
    }
    return {
      alignment: "index",
      pairs: wordList.map((word, i) => [word, viewerList[i]]),
      oracleOnly: [],
      viewerOnly: [],
    };
  }
  const n = a.length;
  const m = b.length;
  const width = m + 1;
  const dp = new Int32Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i -= 1) {
    for (let j = m - 1; j >= 0; j -= 1) {
      dp[i * width + j] = a[i] === b[j]
        ? dp[(i + 1) * width + j + 1] + 1
        : Math.max(dp[(i + 1) * width + j], dp[i * width + j + 1]);
    }
  }
  const pairs = [];
  const oracleOnly = [];
  const viewerOnly = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (a[i] === b[j]) {
      pairs.push([wordList[i], viewerList[j]]);
      i += 1;
      j += 1;
    } else if (dp[(i + 1) * width + j] >= dp[i * width + j + 1]) {
      oracleOnly.push(wordList[i]);
      i += 1;
    } else {
      viewerOnly.push(viewerList[j]);
      j += 1;
    }
  }
  for (; i < n; i += 1) oracleOnly.push(wordList[i]);
  for (; j < m; j += 1) viewerOnly.push(viewerList[j]);
  return { alignment: "text-lcs", pairs, oracleOnly, viewerOnly };
}

// Empty paragraphs carry no glyph anchor on either side (Word reports no text,
// our capture resolves no text node), so they cannot contribute to geometry and
// would only inflate the one-sided counts. They are counted, then skipped.
const nonEmpty = (entry) => normalizeText(entry.text).length > 0;
// Word's Paragraphs collection reports placeholder text for shape-only paragraphs
// ("/", "~", lone marks). They carry no glyph run we could anchor, so they are
// counted apart instead of being scored as missing content.
const isPlaceholder = (entry) => {
  const text = normalizeText(entry.text);
  return text.length === 0 || !/[\p{L}\p{N}]/u.test(text);
};
// Headers/footers are paragraphs in a PDF text layer but not in the body flow.
const allWord = [...oracle.paragraphs].filter((entry) => entry.furniture !== true).sort((left, right) => left.index - right.index);
// Footnote/endnote bodies render in the viewer's notes section, outside the
// body flow; Word's Paragraphs collection does not contain them either.
const viewerNotes = [...viewer.paragraphs].filter((entry) => entry.story === "notes");
const allViewer = [...viewer.paragraphs].filter((entry) => entry.story !== "notes").sort((left, right) => left.index - right.index);
const wordList = allWord.filter((entry) => !isPlaceholder(entry));
const viewerList = allViewer.filter((entry) => !isPlaceholder(entry));
const emptyParagraphs = {
  oracle: allWord.length - wordList.length,
  viewer: allViewer.length - viewerList.length,
};
const pairing = pairParagraphs(wordList, viewerList);
const missing = pairing.oracleOnly.map((entry) => entry.index);
const extraInViewer = pairing.viewerOnly.length;

// Text content correctness (dimension #29): the pairing already knows which
// paragraph is which, so it can also say whether the characters agree.
const looseText = (value) => normalizeText(value).replace(/\s+/g, "");
const rows = [];
for (const [word, ours] of pairing.pairs) {
  const wordY = Number.isFinite(word.yPt) ? word.yPt * PT_TO_PX : null;
  const wordX = Number.isFinite(word.xPt) ? word.xPt * PT_TO_PX : null;
  const dy = wordY === null || !Number.isFinite(ours.yPx) ? null : ours.yPx - wordY;
  const dx = wordX === null || !Number.isFinite(ours.xPx) ? null : ours.xPx - wordX;
  rows.push({
    index: word.index,
    text: String(word.text ?? "").slice(0, 40),
    wordPage: word.page,
    ourPage: ours.pageIndex,
    pageMatch: word.page === ours.pageIndex,
    dx: round(dx),
    dy: round(dy),
    textEqual: normalizeText(word.text) === normalizeText(ours.text),
    textLooseEqual: looseText(word.text) === looseText(ours.text),
  });
}

// One-sided Word paragraphs split into two very different failures:
//   unanchored — the text is on the page, but no element carries an anchor
//                (a measurement gap: fix the capture contract)
//   absent     — the text is nowhere in our render (a real fidelity gap)
const pageText = normalizeText((viewer.pages ?? []).map((page) => page.text ?? "").join(" "));

// Segmentation-independent text agreement: paragraph boundaries differ between a
// PDF text layer and the DOM, so paragraph equality understates agreement.
// Character-bigram Dice over the whole document is immune to that.
const bigrams = (value) => {
  const text = String(value ?? "").replace(/\s+/g, "");
  const map = new Map();
  for (let i = 0; i + 1 < text.length; i += 1) {
    const key = text.slice(i, i + 2);
    map.set(key, (map.get(key) ?? 0) + 1);
  }
  return map;
};
const diceCoefficient = (left, right) => {
  const a = bigrams(left);
  const b = bigrams(right);
  if (a.size === 0 && b.size === 0) return 1;
  let shared = 0;
  let totalA = 0;
  let totalB = 0;
  for (const [key, count] of a) { totalA += count; shared += Math.min(count, b.get(key) ?? 0); }
  for (const count of b.values()) totalB += count;
  return (2 * shared) / (totalA + totalB || 1);
};
const oracleDocText = normalizeText(oracle.paragraphs.map((entry) => entry.text ?? "").join(" "));
// Include SVG-painted text (text boxes): it is rendered but never enters
// paragraph text, and leaving it out understates agreement.
const viewerSvgText = (viewer.pages ?? []).map((page) => page.svgText ?? "").join(" ");
const viewerDocText = normalizeText(viewer.paragraphs.map((entry) => entry.text ?? "").join(" ") + " " + viewerSvgText);
const textDocSimilarity = Math.round(diceCoefficient(oracleDocText, viewerDocText) * 10000) / 10000;
const classifiedMissing = pairing.oracleOnly.map((entry) => {
  const text = normalizeText(entry.text);
  const present = text.length >= 4 && pageText.includes(text);
  return { index: entry.index, text: String(entry.text ?? "").slice(0, 40), kind: present ? "unanchored" : "absent" };
});
const unanchored = classifiedMissing.filter((entry) => entry.kind === "unanchored");
const absent = classifiedMissing.filter((entry) => entry.kind === "absent");

const textMismatches = rows.filter((row) => !row.textLooseEqual);
const textMismatchSamples = textMismatches.slice(0, 8).map((row) => ({
  index: row.index,
  word: String(pairing.pairs.find(([word]) => word.index === row.index)?.[0]?.text ?? "").slice(0, 80),
  ours: String(pairing.pairs.find(([word]) => word.index === row.index)?.[1]?.text ?? "").slice(0, 80),
}));

// Where pagination first diverges, and how the vertical offset grows page by
// page. A linear growth points at line height; a step change at spacing.
const divergent = rows.filter((row) => !row.pageMatch);
const firstDivergentPage = divergent.length === 0
  ? null
  : divergent.reduce((min, row) => (min === null || row.wordPage < min ? row.wordPage : min), null);
const dyByPage = [];
const pagesSeen = new Set(rows.map((row) => row.wordPage).filter(Number.isFinite));
for (const page of [...pagesSeen].sort((a, b) => a - b)) {
  const values = rows.filter((row) => row.wordPage === page && row.dy !== null).map((row) => Math.abs(row.dy));
  if (values.length === 0) continue;
  values.sort((a, b) => a - b);
  dyByPage.push({ page, medianAbsDy: round(quantile(values, 0.5)), maxAbsDy: round(values.at(-1)) });
}

// Line anchors: the two sides now carry text per line, so they can be aligned by
// content instead of by index (which breaks when segmentation differs).
const flattenLines = (list, pageOf, linesOf, scale) => {
  const out = [];
  for (const entry of list) {
    const page = pageOf(entry);
    if (!Number.isFinite(page)) continue;
    for (const line of linesOf(entry) ?? []) {
      const text = normalizeText(line.text ?? "");
      if (!text) continue;
      out.push({ page, y: Number(line.yPx ?? line.yPt) * scale, text });
    }
  }
  return out;
};
const oracleLines = flattenLines(pairing.pairs.map((pair) => pair[0]), (entry) => entry.page, (entry) => entry.lines, PT_TO_PX);
const viewerLines = flattenLines(pairing.pairs.map((pair) => pair[1]), (entry) => entry.pageIndex, (entry) => entry.lineRects, 1);
const pairLines = (left, right) => {
  const n = left.length;
  const m = right.length;
  const width = m + 1;
  const dp = new Int32Array((n + 1) * width);
  for (let i = n - 1; i >= 0; i -= 1) {
    for (let j = m - 1; j >= 0; j -= 1) {
      dp[i * width + j] = left[i].text === right[j].text
        ? dp[(i + 1) * width + j + 1] + 1
        : Math.max(dp[(i + 1) * width + j], dp[i * width + j + 1]);
    }
  }
  const pairs = [];
  let i = 0;
  let j = 0;
  while (i < n && j < m) {
    if (left[i].text === right[j].text) { pairs.push([left[i], right[j]]); i += 1; j += 1; }
    else if (dp[(i + 1) * width + j] >= dp[i * width + j + 1]) i += 1;
    else j += 1;
  }
  return pairs;
};
const linePairs = pairLines(oracleLines, viewerLines);
const lineDyValues = linePairs.map(([reference, ours]) => Math.abs(ours.y - reference.y)).sort((a, b) => a - b);
const firstBadLine = linePairs.find(([reference, ours]) => Math.abs(ours.y - reference.y) > 2) ?? null;
// Absolute line y mixes in an unmodelled constant (PDF reports the baseline, the
// DOM reports the box top, so every line is offset by ascent + half-leading).
// What is comparable is the growth relative to the first page.
const lineRelativeDy = (() => {
  const byPage = new Map();
  for (const [reference, ours] of linePairs) {
    if (!byPage.has(reference.page)) byPage.set(reference.page, []);
    byPage.get(reference.page).push(ours.y - reference.y);
  }
  const medians = [...byPage.entries()]
    .map(([page, values]) => {
      values.sort((a, b) => a - b);
      return { page, median: values[Math.floor(values.length / 2)] };
    })
    .sort((a, b) => a.page - b.page);
  if (medians.length === 0) return { baseline: 0, pages: [], firstDivergentPage: null };
  const baseline = medians[0].median;
  const pages = medians.map((entry) => ({ page: entry.page, relativePx: round(entry.median - baseline) }));
  const divergent = pages.find((entry) => Math.abs(entry.relativePx) > 2) ?? null;
  return { baseline: round(baseline), pages, firstDivergentPage: divergent ? divergent.page : null };
})();

const lineAnchor = {
  oracleLines: oracleLines.length,
  viewerLines: viewerLines.length,
  pairedLines: linePairs.length,
  dyMedianPx: round(quantile(lineDyValues, 0.5)),
  dyP95Px: round(quantile(lineDyValues, 0.95)),
  firstDivergentLine: firstBadLine === null ? null : { page: firstBadLine[0].page, y: round(firstBadLine[0].y), deltaPx: round(firstBadLine[1].y - firstBadLine[0].y), text: firstBadLine[0].text.slice(0, 40) },
  relative: lineRelativeDy,
};

const pageMatches = rows.filter((row) => row.pageMatch).length;
const pageHitRatio = rows.length === 0 ? 1 : pageMatches / rows.length;
const dyAbs = rows.map((row) => Math.abs(row.dy ?? 0)).sort((a, b) => a - b);
const dxAbs = rows.map((row) => Math.abs(row.dx ?? 0)).sort((a, b) => a - b);

const pageCountDelta = (viewer.pageCount ?? viewer.pages?.length ?? 0) - (oracle.pageCount ?? 0);
// Counts compare non-empty paragraphs only: Word and the DOM disagree by design on
// empty ones (filler paragraphs, cell padding), and they carry no anchor.
const paragraphCountDelta = viewerList.length - wordList.length;
const rawParagraphCountDelta = allViewer.length - oracle.paragraphs.length;

// Page geometry is checked per page when the oracle has per-page sizes (PDF
// derived), otherwise against the first section (Word object model).
const pageSizeIssues = [];
const oracleSections = oracle.sections ?? [];
const viewerPages = viewer.pages ?? [];
const oraclePages = oracle.pages ?? [];
const pageSizeTolerance = 0.001;
const rotationPages = oraclePages.filter((page) => Number(page.rotation ?? 0) !== 0).length;
if (viewerPages.length > 0) {
  for (const page of viewerPages) {
    if (!Number.isFinite(page.widthPx) || !Number.isFinite(page.heightPx)) continue;
    const reference = oraclePages.length > 0
      ? oraclePages.find((entry) => entry.index === page.pageIndex) ?? oraclePages[0]
      : (oracleSections[0] ?? null);
    if (!reference) break;
    const referenceWidth = reference.widthPt * PT_TO_PX;
    const referenceHeight = reference.heightPt * PT_TO_PX;
    const relativeWidth = Math.abs(page.widthPx - referenceWidth) / referenceWidth;
    const relativeHeight = Math.abs(page.heightPx - referenceHeight) / referenceHeight;
    if (relativeWidth > pageSizeTolerance || relativeHeight > pageSizeTolerance) {
      pageSizeIssues.push({
        pageIndex: page.pageIndex,
        viewerPx: [round(page.widthPx), round(page.heightPx)],
        wordPx: [round(referenceWidth), round(referenceHeight)],
      });
    }
  }
}

// Line-level geometry, at two granularities.
//
// 1) Per paragraph, when both sides segment the same way: catches "one line
//    short" (line breaking) separately from "line spacing wrong".
// 2) Per page line grid: independent of paragraph segmentation, which matters
//    because a PDF's text layer does not know about table cells the way the
//    object model does.
const lineCounts = [];
const lineDy = [];
for (const [word, ours] of pairing.pairs) {
  const oursLines = ours.lineRects ?? [];
  if (!Array.isArray(word.lines) || word.lines.length === 0 || oursLines.length === 0) continue;
  lineCounts.push(oursLines.length - word.lines.length);
  if (oursLines.length === word.lines.length) {
    for (let i = 0; i < word.lines.length; i += 1) {
      lineDy.push(oursLines[i].yPx - word.lines[i].yPt * PT_TO_PX);
    }
  }
}
const lineParagraphs = lineCounts.length;
const lineCountMismatch = lineCounts.filter((delta) => delta !== 0).length;
const lineDyAbs = lineDy.map((value) => Math.abs(value)).sort((a, b) => a - b);

const linesByPage = (list, pageOf, yOf) => {
  const map = new Map();
  for (const entry of list) {
    const page = pageOf(entry);
    if (!Number.isFinite(page)) continue;
    if (!map.has(page)) map.set(page, []);
    for (const line of yOf(entry)) map.get(page).push(line);
  }
  for (const values of map.values()) values.sort((a, b) => a - b);
  return map;
};
const oracleGrid = linesByPage(wordList, (entry) => entry.page, (entry) => (entry.lines ?? []).map((line) => line.yPt * PT_TO_PX));
const viewerGrid = linesByPage(viewerList, (entry) => entry.pageIndex, (entry) => (entry.lineRects ?? []).map((line) => line.yPx));
let gridPagesCompared = 0;
let gridPageCountMismatch = 0;
const gridDy = [];
for (const [page, reference] of oracleGrid) {
  const ours = viewerGrid.get(page);
  if (!ours || ours.length === 0) continue;
  gridPagesCompared += 1;
  if (ours.length !== reference.length) { gridPageCountMismatch += 1; continue; }
  for (let i = 0; i < reference.length; i += 1) gridDy.push(ours[i] - reference[i]);
}
const gridDyAbs = gridDy.map((value) => Math.abs(value)).sort((a, b) => a - b);

// Headers and footers: text presence, not position (the PDF band heuristic is
// coarse). A missing entry means the furniture is absent or changed.
const furnitureMissing = { header: 0, footer: 0 };
for (const kind of ["header", "footer"]) {
  const reference = [...new Set((oracle.furniture?.[kind] ?? []).map((text) => normalizeText(text)).filter(Boolean))];
  const rendered = normalizeText((viewer.furniture?.[kind] ?? []).map((entry) => entry.text ?? "").join(" "));
  for (const text of reference) {
    if (!rendered.includes(text)) furnitureMissing[kind] += 1;
  }
}

const worst = [...rows]
  .sort((a, b) => Math.abs(b.dy ?? 0) - Math.abs(a.dy ?? 0))
  .slice(0, 10);

const gapRuns = [];
let run = null;
for (const row of rows) {
  if (Math.abs(row.dy ?? 0) > thresholds.maxDyPx) {
    if (!run) run = { start: row.index, end: row.index, count: 0, maxDy: 0 };
    run.end = row.index;
    run.count += 1;
    run.maxDy = Math.max(run.maxDy, Math.abs(row.dy ?? 0));
  } else if (run) {
    gapRuns.push(run);
    run = null;
  }
}
if (run) gapRuns.push(run);

const alignmentCoverage = wordList.length === 0 ? 1 : rows.length / wordList.length;

const summary = {
  caseId: oracle.caseId ?? viewer.caseId ?? path.basename(path.dirname(options.oracle)),
  alignment: pairing.alignment,
  alignmentCoverage: round(alignmentCoverage, 4),
  comparedParagraphs: rows.length,
  oracleParagraphs: wordList.length,
  viewerParagraphs: viewerList.length,
  pageCountDelta,
  paragraphCountDelta,
  rawParagraphCountDelta,
  emptyParagraphs,
  viewerNotesParagraphs: viewerNotes.length,
  missingInViewer: missing.length,
  unanchoredInViewer: unanchored.length,
  absentInViewer: absent.length,
  extraInViewer: extraInViewer,
  missingSamples: missing.slice(0, 12).map((index) => String(wordList.find((entry) => entry.index === index)?.text ?? "").slice(0, 60)),
  extraSamples: pairing.viewerOnly.slice(0, 12).map((entry) => String(entry.text ?? "").slice(0, 60)),
  pageHitRatio: round(pageHitRatio, 4),
  firstDivergentPage,
  dyByPage,
  lineAnchor,
  textExactRatio: rows.length === 0 ? 1 : round(rows.filter((row) => row.textEqual).length / rows.length, 4),
  textLooseRatio: rows.length === 0 ? 1 : round((rows.length - textMismatches.length) / rows.length, 4),
  textMismatchCount: textMismatches.length,
  textDocSimilarity,
  textMismatchSamples,
  dyMedianPx: round(quantile(dyAbs, 0.5)),
  dyP95Px: round(quantile(dyAbs, 0.95)),
  dyMaxPx: round(dyAbs.at(-1) ?? 0),
  dxMedianPx: round(quantile(dxAbs, 0.5)),
  dxP95Px: round(quantile(dxAbs, 0.95)),
  pageSizeIssues: pageSizeIssues.length,
  rotationPages,
  lineParagraphs,
  lineCountMismatch,
  lineCountDeltaSum: lineCounts.reduce((total, value) => total + Math.abs(value), 0),
  lineDyMedianPx: round(quantile(lineDyAbs, 0.5)),
  lineDyP95Px: round(quantile(lineDyAbs, 0.95)),
  lineGridPagesCompared: gridPagesCompared,
  lineGridPageCountMismatch: gridPageCountMismatch,
  lineGridMedianPx: round(quantile(gridDyAbs, 0.5)),
  lineGridP95Px: round(quantile(gridDyAbs, 0.95)),
  furnitureMissingHeader: furnitureMissing.header,
  furnitureMissingFooter: furnitureMissing.footer,
  gapRuns: gapRuns.length,
  thresholds,
};

const failures = [];
if (pageCountDelta !== 0) failures.push(`pageCountDelta=${pageCountDelta}`);
if (paragraphCountDelta !== 0) failures.push(`paragraphCountDelta=${paragraphCountDelta}`);
if (missing.length > 0 && pairing.alignment === "index") failures.push(`${missing.length} oracle paragraphs missing in viewer`);
if (pairing.alignment !== "index" && alignmentCoverage < 0.9) failures.push(`alignmentCoverage=${summary.alignmentCoverage} < 0.9 (${missing.length} oracle-only, ${extraInViewer} viewer-only)`);
if (pageSizeIssues.length > 0) failures.push(`${pageSizeIssues.length} pages with mismatched size`);
if (pageHitRatio < thresholds.minPageHitRatio) failures.push(`pageHitRatio=${summary.pageHitRatio} < ${thresholds.minPageHitRatio}`);
if (summary.dyP95Px > thresholds.maxDyP95Px) failures.push(`dyP95Px=${summary.dyP95Px} > ${thresholds.maxDyP95Px}`);
if (summary.dyMaxPx > thresholds.maxDyPx) failures.push(`dyMaxPx=${summary.dyMaxPx} > ${thresholds.maxDyPx}`);
if (summary.dxP95Px > thresholds.maxDxP95Px) failures.push(`dxP95Px=${summary.dxP95Px} > ${thresholds.maxDxP95Px}`);

console.log(`case ${summary.caseId}: ${rows.length}/${wordList.length} paragraphs paired (alignment ${pairing.alignment}, coverage ${(alignmentCoverage * 100).toFixed(1)}%)`);
if (pairing.alignment !== "index") {
  console.log(`  one-sided    oracle-only ${missing.length} (unanchored ${unanchored.length}, absent ${absent.length})  viewer-only ${extraInViewer}`);
}
console.log(`  pages        word=${oracle.pageCount} ours=${viewer.pageCount ?? viewer.pages?.length ?? "?"} (delta ${pageCountDelta})`);
console.log(`  pageHitRatio ${(pageHitRatio * 100).toFixed(2)}%`);
if (firstDivergentPage !== null) console.log(`  first divergence at page ${firstDivergentPage}`);
if (lineAnchor.pairedLines > 0) {
  console.log(`  line anchors ${lineAnchor.pairedLines}/${lineAnchor.oracleLines} paired, dy median ${lineAnchor.dyMedianPx}px p95 ${lineAnchor.dyP95Px}px`);
  if (lineAnchor.firstDivergentLine) console.log(`  first bad line p${lineAnchor.firstDivergentLine.page} ${lineAnchor.firstDivergentLine.deltaPx}px "${lineAnchor.firstDivergentLine.text}"`);
}
if (dyByPage.length > 1) console.log(`  dy by page: ${dyByPage.slice(0, 8).map((entry) => `p${entry.page}=${entry.medianAbsDy}`).join(" ")}`);
if (rows.length > 0) {
  console.log(`  text         ${(summary.textLooseRatio * 100).toFixed(1)}% identical ignoring whitespace, ${summary.textMismatchCount} mismatched`);
  for (const sample of textMismatchSamples.slice(0, 3)) {
    console.log(`    #${sample.index} ref "${sample.word}" vs ours "${sample.ours}"`);
  }
}
console.log(`  dy px        median ${summary.dyMedianPx}  p95 ${summary.dyP95Px}  max ${summary.dyMaxPx}`);
console.log(`  dx px        median ${summary.dxMedianPx}  p95 ${summary.dxP95Px}`);
if (lineParagraphs > 0) {
  console.log(`  lines        ${lineParagraphs} paragraphs compared, ${lineCountMismatch} with a different line count (Δsum ${summary.lineCountDeltaSum})`);
  if (lineDyAbs.length > 0) console.log(`  line dy px   median ${summary.lineDyMedianPx}  p95 ${summary.lineDyP95Px}`);
}
if (gridPagesCompared > 0) {
  console.log(`  line grid    ${gridPagesCompared} pages, ${gridPageCountMismatch} with a different line count, median ${summary.lineGridMedianPx}px p95 ${summary.lineGridP95Px}px`);
}
if (furnitureMissing.header > 0 || furnitureMissing.footer > 0) {
  console.log(`  furniture    missing header ${furnitureMissing.header}, footer ${furnitureMissing.footer}`);
}
console.log(`  gap runs     ${summary.gapRuns} (>${thresholds.maxDyPx}px)`);
if (worst.length > 0) {
  console.log("  worst vertical offsets:");
  for (const row of worst) {
    console.log(`    #${row.index}  page ${row.wordPage}->${row.ourPage}  dy ${row.dy}  dx ${row.dx}  "${row.text}"`);
  }
}
if (failures.length > 0) {
  console.log(`  FAIL: ${failures.join("; ")}`);
} else {
  console.log("  PASS against declared thresholds");
}

if (options.json) {
  mkdirSync(path.dirname(options.json), { recursive: true });
  writeFileSync(options.json, JSON.stringify({ summary, failures, rows, gapRuns, pageSizeIssues }, null, 2), "utf8");
}

process.exit(options.gate && failures.length > 0 ? 1 : 0);

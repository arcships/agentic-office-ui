#!/usr/bin/env node
/**
 * Build a geometry oracle from the Office-exported PDF that ships with the
 * dataset, instead of driving Word over COM.
 *
 * Why: Word automation needs minutes per real-world document (Repaginate and the
 * paragraph walk dominate), so 1,000+ documents is not reachable that way. Each
 * document in Office Render Corpus already has a PDF exported by Microsoft 365,
 * which carries the same page count and text positions as ground truth.
 *
 * Output uses the same schema as record-word-oracle.ps1 so compare-oracle.mjs
 * works unchanged.
 *
 * Usage:
 *   node tools/word-oracle/oracle-from-pdf.mjs --pdf <file.pdf> --case <id> --out <oracle.json>
 */
import { createHash } from "node:crypto";
import { readFileSync, writeFileSync, mkdirSync } from "node:fs";
import path from "node:path";
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs";

function parseArgs(argv) {
  const options = {};
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "--pdf") options.pdf = argv[++i];
    else if (arg === "--case") options.case = argv[++i];
    else if (arg === "--out") options.out = argv[++i];
    else throw new Error(`unknown argument: ${arg}`);
  }
  return options;
}

/** Join text items into lines, then lines into paragraph-ish blocks. */
function groupParagraphs(items, pageHeight) {
  const usable = items.filter((item) => typeof item.str === "string" && item.str.trim().length > 0);
  const lines = [];
  for (const item of usable) {
    const x = item.transform[4];
    const yTop = pageHeight - item.transform[5];
    const size = Math.abs(item.transform[3]) || item.height || 10;
    let line = lines.find((candidate) => Math.abs(candidate.yTop - yTop) <= Math.max(2, size * 0.25));
    if (!line) {
      line = { yTop, x, size, parts: [] };
      lines.push(line);
    }
    line.parts.push({ x, text: item.str });
    line.x = Math.min(line.x, x);
    line.size = Math.max(line.size, size);
  }
  lines.sort((left, right) => left.yTop - right.yTop);
  for (const line of lines) {
    line.parts.sort((left, right) => left.x - right.x);
    line.text = line.parts.map((part) => part.text).join("").replace(/\s+/g, " ").trim();
  }

  const paragraphs = [];
  let current = null;
  for (const line of lines) {
    if (!line.text) continue;
    const gap = current ? line.yTop - current.lastY : Infinity;
    const limit = Math.max(6, line.size * 1.6);
    if (!current || gap > limit) {
      current = { yTop: line.yTop, x: line.x, parts: [line.text], lastY: line.yTop, lines: [] };
      paragraphs.push(current);
    } else {
      current.parts.push(line.text);
      current.lastY = line.yTop;
    }
    current.lines.push({
      yPt: Math.round(line.yTop * 100) / 100,
      xPt: Math.round(line.x * 100) / 100,
      sizePt: Math.round(line.size * 100) / 100,
      text: String(line.text ?? "").slice(0, 400),
    });
  }
  return paragraphs.map((paragraph) => ({
    yPt: paragraph.yTop,
    xPt: paragraph.x,
    lines: paragraph.lines,
    text: paragraph.parts.join(" ").replace(/\s+/g, " ").trim(),
  }));
}

const options = parseArgs(process.argv.slice(2));
if (!options.pdf || !options.case) {
  console.log("usage: node tools/word-oracle/oracle-from-pdf.mjs --pdf <file.pdf> --case <id> --out <oracle.json>");
  process.exit(2);
}

const data = new Uint8Array(readFileSync(options.pdf));
const pdfSha256 = createHash("sha256").update(data).digest("hex");
const document = await pdfjs.getDocument({ data, disableFontFace: true, useSystemFonts: false }).promise;
const sections = [];
const pages = [];
const paragraphs = [];
// Running headers/footers sit outside the text column; capture them separately
// so they can be compared as their own dimension.
const furniture = { header: [], footer: [] };
for (let pageNumber = 1; pageNumber <= document.numPages; pageNumber += 1) {
  const page = await document.getPage(pageNumber);
  const viewport = page.getViewport({ scale: 1 });
  if (pageNumber === 1) {
    sections.push({ index: 1, widthPt: Math.round(viewport.width * 100) / 100, heightPt: Math.round(viewport.height * 100) / 100 });
  }
  pages.push({
    index: pageNumber,
    widthPt: Math.round(viewport.width * 100) / 100,
    heightPt: Math.round(viewport.height * 100) / 100,
    rotation: Number(page.rotate ?? 0),
  });
  const content = await page.getTextContent();
  const pageParagraphs = groupParagraphs(content.items, viewport.height);
  for (const paragraph of pageParagraphs) {
    paragraphs.push({
      index: paragraphs.length + 1,
      text: paragraph.text,
      page: pageNumber,
      xPt: Math.round(paragraph.xPt * 100) / 100,
      yPt: Math.round(paragraph.yPt * 100) / 100,
      lines: paragraph.lines ?? [],
      furniture: paragraph.furniture === true,
    });
  }
  const furnitureBand = Math.min(72, viewport.height * 0.12);
  for (const paragraph of pageParagraphs) {
    if (!paragraph.text) continue;
    // Mark rather than move: the text still belongs to the page, but it must not
    // be paired with body paragraphs (a header would otherwise look like the
    // document's first line).
    if (paragraph.yPt < furnitureBand) { furniture.header.push(paragraph.text); paragraph.furniture = true; }
    else if (paragraph.yPt > viewport.height - furnitureBand) { furniture.footer.push(paragraph.text); paragraph.furniture = true; }
  }
  page.cleanup();
}

const oracle = {
  schemaVersion: 1,
  caseId: options.case,
  provider: { id: "microsoft-office-pdf", displayName: "Microsoft 365 Word (PDF export)", version: "unknown" },
  environment: {
    platform: "dataset",
    locale: "en-GB",
    timezone: "UTC",
    capturedAt: new Date().toISOString(),
    fontPolicy: "provider-managed",
  },
  source: { path: path.basename(options.pdf), recordedPath: options.pdf.replace(/\\/g, "/"), sha256: pdfSha256, bytes: data.length },
  oraclePdf: { path: path.basename(options.pdf), sha256: pdfSha256, bytes: data.length, pageCount: document.numPages },
  captureProfile: {
    provider: "microsoft-365-office-render-corpus",
    exportMode: "print",
    markup: "final",
    updateFields: false,
    pdfa: false,
    dpi: 150,
    note: "Profile of the dataset capture; recorded here so the reference is auditable.",
  },
  pageCount: document.numPages,
  paragraphCount: paragraphs.length,
  pages,
  sections,
  paragraphs,
  furniture,
  notes: [
    "Anchors come from the PDF text layer (pdfjs), not the Word object model.",
    "yPt is the top of the first line box, measured from the page top.",
    "Text is joined per detected paragraph; compare aligns by text when counts differ.",
  ],
};

if (options.out) {
  mkdirSync(path.dirname(path.resolve(options.out)), { recursive: true });
  writeFileSync(path.resolve(options.out), `${JSON.stringify(oracle, null, 2)}\n`, "utf8");
}
console.log(`${options.case}: ${oracle.pageCount} pages, ${oracle.paragraphCount} paragraphs -> ${options.out}`);

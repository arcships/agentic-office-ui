#!/usr/bin/env node
// Extract line-level (yPt, xPt, sizePt, text) from a Word-exported PDF.
import { readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs";
const args = process.argv.slice(2);
const pdfPath = args[args.indexOf("--pdf") + 1];
const outPath = args[args.indexOf("--out") + 1];
const data = new Uint8Array(readFileSync(pdfPath));
const doc = await pdfjs.getDocument({ data, useSystemFonts: true }).promise;
const pages = [];
for (let p = 1; p <= doc.numPages; p += 1) {
  const page = await doc.getPage(p);
  const viewport = page.getViewport({ scale: 1 });
  const content = await page.getTextContent();
  const items = content.items.filter(it => typeof it.str === "string" && it.str.trim().length > 0);
  const lines = [];
  for (const it of items) {
    const x = it.transform[4];
    const yTopPt = viewport.height - it.transform[5];
    const size = Math.abs(it.transform[3]) || it.height || 10;
    let line = lines.find(c => Math.abs(c.yTopPt - yTopPt) <= Math.max(2, size * 0.3));
    if (!line) { line = { yTopPt, xPt: x, sizePt: size, parts: [] }; lines.push(line); }
    line.parts.push({ x, text: it.str });
    line.xPt = Math.min(line.xPt, x);
    line.xEndPt = Math.max(line.xEndPt ?? x + (it.width || 0), x + (it.width || 0));
    line.sizePt = Math.max(line.sizePt, size);
  }
  lines.sort((a, b) => a.yTopPt - b.yTopPt);
  for (const line of lines) {
    line.parts.sort((a, b) => a.x - b.x);
    line.text = line.parts.map(p => p.text).join("").replace(/\s+/g, " ").trim();
  }
  pages.push({ page: p, widthPt: Math.round(viewport.width * 100) / 100, heightPt: Math.round(viewport.height * 100) / 100, lines: lines.map(l => ({ yPt: Math.round(l.yTopPt * 100) / 100, xPt: Math.round(l.xPt * 100) / 100, widthPt: Math.round(((l.xEndPt ?? l.xPt) - l.xPt) * 100) / 100, sizePt: Math.round(l.sizePt * 100) / 100, text: l.text.slice(0, 300) })) });
}
writeFileSync(outPath, JSON.stringify({ pdf: path.basename(pdfPath), pageCount: doc.numPages, pages }, null, 1));
console.log("pages", doc.numPages, "lines p1", pages[0].lines.length);
#!/usr/bin/env node
/**
 * Round-trip dimension: view → export → reopen.
 *
 * Upstream measures an edit round-trip (edit actions, export, reopen, semantic
 * digest). This is the same shape without editing: it proves the exported DOCX
 * is a valid package and that reopening it reproduces the same paragraph text
 * sequence and page count. Content changes here mean the serializer drops or
 * reorders content; page changes mean serialized formatting differs.
 *
 * Usage:
 *   node tools/word-oracle/run-roundtrip.mjs [--dir output/corpus/review] [--limit 5]
 */
import { chromium } from "playwright";
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import path from "node:path";

function arg(name, fallback) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : fallback;
}
const dir = arg("--dir", "output/corpus/review");
const limit = Number(arg("--limit", "5"));
const out = arg("--out", "output/roundtrip/results.json");
const baseUrl = arg("--base-url", process.env.FIDELITY_BASE_URL ?? "http://localhost:5173");

const files = readdirSync(dir).filter((name) => name.endsWith(".docx")).sort().slice(0, limit);
const rows = [];

const browser = await chromium.launch({ headless: true });
const context = await browser.newContext({ viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, acceptDownloads: true });
const page = await context.newPage();

async function openDocument(file) {
  await page.goto(`${baseUrl}/#/docx-viewer`, { waitUntil: "load" });
  await page.setInputFiles('[data-testid="docx-file-input"]', path.resolve(file));
  await page.waitForSelector('[data-testid="page-status"][data-state="ready"]', { timeout: 90000 });
  await page.waitForFunction(() => {
    const root = document.querySelector(".docx-viewer-root");
    return Number(root?.dataset.docxPageCount) > 0;
  }, { timeout: 60000 });
}

function capture(caseId, file, outPath) {
  execFileSync(process.execPath, [
    "tools/word-oracle/capture-viewer.mjs",
    "--case", caseId,
    "--docx", path.resolve(file),
    "--base-url", baseUrl,
    "--out", outPath,
  ], { stdio: "ignore" });
  return JSON.parse(readFileSync(outPath, "utf8").replace(/^\uFEFF/, ""));
}

for (const name of files) {
  const caseId = path.basename(name, ".docx");
  const caseDir = path.join("output/roundtrip", caseId);
  mkdirSync(caseDir, { recursive: true });
  const row = { case: caseId };
  try {
    await openDocument(path.join(dir, name));
    const downloadPromise = page.waitForEvent("download", { timeout: 60000 });
    await page.click('[data-testid="docx-toolbar-actions"]');
    await page.waitForSelector('[data-testid="docx-download"]', { timeout: 15000 });
    await page.click('[data-testid="docx-download"]');
    const download = await downloadPromise;
    const exported = path.join(caseDir, "exported.docx");
    await download.saveAs(exported);

    const bytes = readFileSync(exported);
    row.exportedBytes = bytes.length;
    row.zipSignature = bytes.subarray(0, 2).toString("latin1") === "PK";

    const original = capture(caseId, path.join(dir, name), path.join(caseDir, "original.json"));
    const reopened = capture(`${caseId}--reopened`, exported, path.join(caseDir, "reopened.json"));

    const texts = (viewer) => viewer.paragraphs.map((p) => (p.text ?? "").replace(/\s+/g, " ").trim()).filter(Boolean);
    const before = texts(original);
    const after = texts(reopened);
    let same = 0;
    for (let i = 0; i < Math.min(before.length, after.length); i += 1) if (before[i] === after[i]) same += 1;

    row.originalPages = original.pageCount;
    row.reopenedPages = reopened.pageCount;
    row.pageDelta = reopened.pageCount - original.pageCount;
    row.originalParagraphs = original.paragraphCount;
    row.reopenedParagraphs = reopened.paragraphCount;
    row.paragraphDelta = reopened.paragraphCount - original.paragraphCount;
    row.sequenceMatchRatio = before.length === 0 ? 1 : Math.round((same / Math.max(before.length, after.length)) * 1000) / 1000;
    row.semanticsBefore = original.semantics ?? null;
    row.semanticsAfter = reopened.semantics ?? null;
  } catch (error) {
    row.error = String(error).slice(0, 160);
  }
  rows.push(row);
  console.log(`${caseId}: ${row.error ? "ERROR " + row.error : `bytes=${row.exportedBytes} pages ${row.originalPages}->${row.reopenedPages} paras ${row.originalParagraphs}->${row.reopenedParagraphs} text ${row.sequenceMatchRatio}`}`);
}

await browser.close();
mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({ generatedAt: new Date().toISOString(), cases: rows }, null, 2)}\n`, "utf8");
const ok = rows.filter((row) => !row.error);
const identical = ok.filter((row) => row.pageDelta === 0 && row.paragraphDelta === 0 && row.sequenceMatchRatio === 1).length;
console.log(`round-trip: ${identical}/${ok.length} identical (of ${rows.length} cases), ${rows.length - ok.length} errors -> ${out}`);

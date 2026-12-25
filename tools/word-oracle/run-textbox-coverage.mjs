#!/usr/bin/env node
/**
 * Text-box / graphic text coverage: does text that lives inside a drawing surface
 * (w:txbxContent) and inside equations (m:oMath) survive to the rendered page?
 *
 * No PDF oracle needed: the DOCX itself says which strings exist, and the capture
 * says which strings reached the page.
 *
 * Usage:
 *   node tools/word-oracle/run-textbox-coverage.mjs [--dir output/corpus/random]
 *     [--limit 80] [--shard 0] [--shards 1]
 */
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

function arg(name, fallback) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : fallback;
}
const dir = arg("--dir", "output/corpus/random");
const limit = Number(arg("--limit", "80"));
const shard = Number(arg("--shard", "0"));
const shards = Number(arg("--shards", "1"));
const out = arg("--out", `output/textbox/shard${shard}.json`);
const baseUrl = arg("--base-url", process.env.FIDELITY_BASE_URL ?? "http://localhost:5173");

const norm = (value) => String(value ?? "").replace(/\s+/g, " ").trim();
const loose = (value) => norm(value).replace(/\s+/g, "");

/** Strings living in a drawing canvas or an equation. */
function extractEmbeddedText(file) {
  const work = mkdtempSync(path.join(tmpdir(), "tbx-"));
  try {
    execFileSync("tar", ["-xf", path.resolve(file), "-C", work], { stdio: "ignore" });
    const xml = readFileSync(path.join(work, "word/document.xml"), "utf8");
    const textboxes = [];
    const equations = [];
    for (const match of xml.matchAll(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)) {
      const inner = [...match[1].matchAll(/<w:t[^>]*>([^<]*)<\/w:t>/g)].map((m) => m[1]).join(" ");
      if (loose(inner).length >= 4) textboxes.push(norm(inner));
    }
    // Equation text arrives as separate <m:t> pieces, so a whole-expression
    // substring test is too strict; each piece is measured on its own.
    for (const match of xml.matchAll(/<m:oMath[^>]*>([\s\S]*?)<\/m:oMath>/g)) {
      for (const piece of match[1].matchAll(/<m:t[^>]*>([^<]*)<\/m:t>/g)) {
        if (loose(piece[1]).length >= 2) equations.push(norm(piece[1]));
      }
    }
    // Separate buckets: equations may render as MathML/SVG, where the text never
    // reaches innerText, so mixing them with text boxes biases the number.
    return { textboxes: [...new Set(textboxes)], equations: [...new Set(equations)] };
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
}

// Corpus docs known to contain text boxes or equations (from scan-features.mjs).
const scanPath = "output/features/random.json";
const scan = existsSync(scanPath)
  ? JSON.parse(readFileSync(scanPath, "utf8")).rows.filter((row) => row.textBoxes || row.equations)
  : [];
const wanted = new Set(scan.map((row) => `${row.case}.docx`));
let files = readdirSync(dir).filter((name) => name.endsWith(".docx") && wanted.has(name)).sort();
if (limit > 0) files = files.slice(0, limit);
files = files.filter((name, index) => index % shards === shard);

mkdirSync("output/textbox/viewers", { recursive: true });
const rows = [];
const startedAt = Date.now();
for (const [index, name] of files.entries()) {
  const caseId = path.basename(name, ".docx");
  const viewerPath = path.join("output/textbox/viewers", `${caseId}.json`);
  const row = { case: caseId };
  try {
    const extracted = extractEmbeddedText(path.join(dir, name));
    row.embeddedTexts = extracted.textboxes.length + extracted.equations.length;
    if (row.embeddedTexts === 0) { rows.push(row); continue; }
    if (!existsSync(viewerPath)) {
      execFileSync(process.execPath, ["tools/word-oracle/capture-viewer.mjs", "--case", caseId, "--docx", path.resolve(dir, name), "--base-url", baseUrl, "--out", viewerPath], { stdio: "ignore" });
    }
    const viewer = JSON.parse(readFileSync(viewerPath, "utf8").replace(/^\uFEFF/, ""));
    const pageText = loose((viewer.pages ?? []).map((page) => `${page.text ?? ""} ${page.svgText ?? ""}`).join(" "));
    // Character-bigram coverage instead of substring equality: one text box is
    // emitted as several <text> nodes, so whole-string matching understates.
    const bigrams = (value) => {
      const map = new Map();
      for (let i = 0; i + 1 < value.length; i += 1) {
        const key = value.slice(i, i + 2);
        map.set(key, (map.get(key) ?? 0) + 1);
      }
      return map;
    };
    const pageBigrams = bigrams(pageText);
    const coverage = (needle) => {
      const expected = bigrams(loose(needle));
      if (expected.size === 0) return 1;
      let shared = 0;
      for (const [key, count] of expected) shared += Math.min(count, pageBigrams.get(key) ?? 0);
      return shared / expected.size;
    };
    const measure = (list) => {
      const missing = list.filter((text) => loose(text).length >= 4 && coverage(text) < 0.8);
      return { total: list.length, found: list.length - missing.length, missing };
    };
    const boxes = measure(extracted.textboxes);
    const formulas = measure(extracted.equations);
    row.textboxes = { total: boxes.total, found: boxes.found };
    row.equations = { total: formulas.total, found: formulas.found };
    row.missing = boxes.missing.length + formulas.missing.length;
    row.found = boxes.found + formulas.found;
    row.missingSamples = [...boxes.missing, ...formulas.missing].slice(0, 3).map((text) => text.slice(0, 60));
  } catch (error) {
    row.error = String(error).slice(0, 120);
  }
  rows.push(row);
  if ((index + 1) % 10 === 0) {
    const perMinute = (index + 1) / ((Date.now() - startedAt) / 60000);
    console.log(`shard${shard}: ${index + 1}/${files.length} (${perMinute.toFixed(1)}/min)`);
  }
}

mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({ generatedAt: new Date().toISOString(), shard, shards, cases: rows }, null, 2)}\n`, "utf8");
const ok = rows.filter((row) => !row.error && row.embeddedTexts > 0);
const sum = (key, field) => ok.reduce((total, row) => total + (row[key]?.[field] ?? 0), 0);
const boxTotal = sum("textboxes", "total");
const boxFound = sum("textboxes", "found");
const eqTotal = sum("equations", "total");
const eqFound = sum("equations", "found");
console.log(`shard${shard}: docs ${ok.length}`);
console.log(`  textboxes ${boxFound}/${boxTotal} (${((boxFound / (boxTotal || 1)) * 100).toFixed(1)}%)`);
console.log(`  equations ${eqFound}/${eqTotal} (${((eqFound / (eqTotal || 1)) * 100).toFixed(1)}%)`);

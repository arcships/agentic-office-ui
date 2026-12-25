#!/usr/bin/env node
/**
 * Scan every corpus DOCX for the features the semantic dimension needs, so the
 * review set is chosen by data instead of by what happened to be on hand.
 *
 * Usage:
 *   node tools/word-oracle/scan-features.mjs [--dir output/corpus/random] [--out output/features/scan.json]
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
const out = arg("--out", "output/features/scan.json");

const FEATURES = {
  revisions: /<w:(ins|del)\b/,
  comments: /<w:commentReference\b/,
  fields: /<w:fldSimple\b|<w:fldChar\b/,
  contentControls: /<w:sdt>/,
  equations: /<m:oMath\b/,
  textBoxes: /<w:txbxContent>/,
  footnotes: /<w:footnoteReference\b/,
  multiColumn: /<w:cols[^>]*w:num="([2-9]|\d{2,})"/,
};

const files = readdirSync(dir).filter((name) => name.endsWith(".docx")).sort();
const rows = [];
for (const [index, name] of files.entries()) {
  const work = mkdtempSync(path.join(tmpdir(), "scan-"));
  try {
    execFileSync("tar", ["-xf", path.resolve(dir, name), "-C", work], { stdio: "ignore" });
    const xml = readFileSync(path.join(work, "word/document.xml"), "utf8");
    const hits = {};
    for (const [key, re] of Object.entries(FEATURES)) hits[key] = re.test(xml);
    rows.push({ case: path.basename(name, ".docx"), ...hits });
  } catch (error) {
    rows.push({ case: path.basename(name, ".docx"), error: String(error).slice(0, 80) });
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
  if ((index + 1) % 500 === 0) console.log(`scanned ${index + 1}/${files.length}`);
}

mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({ generatedAt: new Date().toISOString(), rows }, null, 2)}\n`, "utf8");

const ok = rows.filter((row) => !row.error);
const counts = {};
for (const key of Object.keys(FEATURES)) counts[key] = ok.filter((row) => row[key]).length;
console.log(`scanned ${ok.length} docs (${rows.length - ok.length} unreadable)`);
console.log(JSON.stringify(counts));
const review = ok.filter((row) => row.revisions || row.comments).map((row) => row.case);
console.log(`docs with revisions or comments: ${review.length}`);
console.log(review.slice(0, 20).join(", "));

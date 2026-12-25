#!/usr/bin/env node
/** Do the insertions in failing docs carry any text at all? */
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
const report = JSON.parse(readFileSync("output/insertion-position.json", "utf8")).rows;
const failing = report.filter((r) => r.total > 0 && r.rendered === 0);
const rows = [];
for (const entry of failing) {
  const work = mkdtempSync(path.join(tmpdir(), "txt-"));
  try {
    execFileSync("tar", ["-xf", path.resolve(`output/corpus/review-expanded/${entry.case}.docx`), "-C", work], { stdio: "ignore" });
    const xml = readFileSync(path.join(work, "word/document.xml"), "utf8");
    let withText = 0;
    let empty = 0;
    for (const match of xml.matchAll(/<w:ins\b[^>]*?(\/>|>([\s\S]*?)<\/w:ins>)/g)) {
      const inner = match[2] ?? "";
      if (/<w:t[ >]/.test(inner)) withText += 1;
      else empty += 1;
    }
    rows.push({ case: entry.case, withText, empty });
  } catch (error) {
    rows.push({ case: entry.case, error: String(error).slice(0, 50) });
  } finally { rmSync(work, { recursive: true, force: true }); }
}
writeFileSync("output/insertion-text.json", JSON.stringify({ rows }, null, 2));
const docsWithText = rows.filter((r) => (r.withText ?? 0) > 0).length;
const docsOnlyEmpty = rows.filter((r) => (r.empty ?? 0) > 0 && (r.withText ?? 0) === 0).length;
const totalWithText = rows.reduce((t, r) => t + (r.withText ?? 0), 0);
const totalEmpty = rows.reduce((t, r) => t + (r.empty ?? 0), 0);
console.log(`failing docs ${rows.length}: insertions with text ${totalWithText}, without text ${totalEmpty}`);
console.log(`docs whose insertions all carry text: ${docsWithText}; docs with only text-free insertions: ${docsOnlyEmpty}`);
for (const r of rows) if ((r.withText ?? 0) > 0) console.log(`  ${r.case}: withText=${r.withText} empty=${r.empty}`);

#!/usr/bin/env node
/**
 * Where do the insertions that fail to render sit in the OOXML tree?
 * Inserts can wrap runs, a paragraph mark (w:pPr/w:rPr/w:ins) or a table row/cell.
 */
import { execFileSync } from "node:child_process";
import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";

const dir = process.argv[2] ?? "output/corpus/review-expanded";
const semanticsDir = "output/semantics";
const read = (file) => JSON.parse(readFileSync(file, "utf8"));

// Rendered insertion counts per case (inline mode).
const rendered = new Map();
for (const n of [0, 1, 2, 3]) {
  const file = `${semanticsDir}/inline${n}.json`;
  if (!existsSync(file)) continue;
  for (const row of read(file).cases) if (!row.error) rendered.set(row.case, row.rendered?.insertions ?? 0);
}

const classify = (xml) => {
  const paragraphMark = (xml.match(/<w:pPr>(?:(?!<\/w:pPr>)[\s\S])*?<w:ins\b/g) ?? []).length;
  const tableLevel = (xml.match(/<w:(trPr|tcPr)>(?:(?!<\/w:(?:trPr|tcPr)>)[\s\S])*?<w:ins\b/g) ?? []).length;
  const total = (xml.match(/<w:ins\b/g) ?? []).length;
  // Container of every insertion: text box, table, or body flow.
  let inTextBox = 0;
  for (const box of xml.matchAll(/<w:txbxContent>([\s\S]*?)<\/w:txbxContent>/g)) {
    inTextBox += (box[1].match(/<w:ins\b/g) ?? []).length;
  }
  let inTable = 0;
  for (const table of xml.matchAll(/<w:tbl>([\s\S]*?)<\/w:tbl>/g)) {
    inTable += (table[1].match(/<w:ins\b/g) ?? []).length;
  }
  return { total, paragraphMark, tableLevel, inTextBox, inTable, runLevel: Math.max(0, total - paragraphMark - tableLevel) };
};

const rows = [];
for (const name of readdirSync(dir).filter((n) => n.endsWith(".docx")).sort()) {
  const caseId = path.basename(name, ".docx");
  if (!rendered.has(caseId)) continue;
  const work = mkdtempSync(path.join(tmpdir(), "pos-"));
  try {
    execFileSync("tar", ["-xf", path.resolve(dir, name), "-C", work], { stdio: "ignore" });
    const xml = readFileSync(path.join(work, "word/document.xml"), "utf8");
    const counts = classify(xml);
    rows.push({ case: caseId, rendered: rendered.get(caseId), ...counts });
  } catch (error) {
    rows.push({ case: caseId, error: String(error).slice(0, 60) });
  } finally { rmSync(work, { recursive: true, force: true }); }
}

const failing = rows.filter((r) => !r.error && r.total > 0 && r.rendered === 0);
const working = rows.filter((r) => !r.error && r.total > 0 && r.rendered > 0);
const sum = (list, key) => list.reduce((t, r) => t + (r[key] ?? 0), 0);
writeFileSync("output/insertion-position.json", JSON.stringify({ rows }, null, 2));
console.log(`docs with insertions: ${rows.filter((r) => r.total > 0).length} (rendered>0: ${working.length}, rendered=0: ${failing.length})`);
for (const [label, list] of [["FAILING", failing], ["WORKING", working]]) {
  console.log(`${label}: run-level ${sum(list, "runLevel")}, paragraph-mark ${sum(list, "paragraphMark")}, table-level ${sum(list, "tableLevel")}, inside-table ${sum(list, "inTable")}, inside-textbox ${sum(list, "inTextBox")}`);
}
const onlyMark = failing.filter((r) => r.runLevel === 0 && (r.paragraphMark + r.tableLevel) > 0).length;
const inTable = failing.filter((r) => r.inTable > 0).length;
const inBox = failing.filter((r) => r.inTextBox > 0).length;
const bodyOnly = failing.filter((r) => r.inTable === 0 && r.inTextBox === 0).length;
console.log(`failing docs: only mark/table ${onlyMark}; have insertions inside a table ${inTable}; inside a text box ${inBox}; body-only ${bodyOnly}`);

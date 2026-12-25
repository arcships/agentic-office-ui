#!/usr/bin/env node
/**
 * Text-correctness dimension at scale: PDF oracle (Office export) vs viewer.
 *
 * Downloads the Office PDF that ships with the dataset, turns it into a
 * geometry+text oracle, captures the viewer, and aggregates the text metrics
 * (textLooseRatio) together with page hits and vertical drift.
 *
 * Usage:
 *   node tools/word-oracle/run-text-fidelity.mjs [--dir output/corpus/random] [--limit 80]
 */
import { execFileSync } from "node:child_process";
import { createWriteStream, existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

function arg(name, fallback) {
  const index = process.argv.indexOf(name);
  return index >= 0 ? process.argv[index + 1] : fallback;
}
const dir = arg("--dir", "output/corpus/random");
const limit = Number(arg("--limit", "80"));
const out = arg("--out", "output/text-fidelity/results.json");
const baseUrl = arg("--base-url", process.env.FIDELITY_BASE_URL ?? "http://localhost:5173");
const pdfDir = path.resolve(arg("--pdf-dir", "output/corpus/pdf"));
const oracleDir = path.resolve("output/text-fidelity/oracles");
const viewerDir = path.resolve("output/text-fidelity/viewers");
const PDF_BASE = "https://huggingface.co/datasets/happendev/office-render-corpus/resolve/main/documents/docx/napierone/";

for (const target of [pdfDir, oracleDir, viewerDir]) mkdirSync(target, { recursive: true });
const files = readdirSync(dir).filter((name) => name.endsWith(".docx")).sort().slice(0, limit);

async function ensurePdf(name) {
  const target = path.join(pdfDir, `${name}.pdf`);
  if (existsSync(target)) return target;
  const response = await fetch(PDF_BASE + name + ".pdf");
  if (!response.ok) throw new Error(`pdf ${response.status}`);
  const buffer = Buffer.from(await response.arrayBuffer());
  writeFileSync(target, buffer);
  return target;
}

const CONCURRENCY = 8;
const rows = [];
for (let i = 0; i < files.length; i += CONCURRENCY) {
  await Promise.all(files.slice(i, i + CONCURRENCY).map(async (name) => {
    const caseId = path.basename(name, ".docx");
    const row = { case: caseId };
    try {
      const pdf = await ensurePdf(caseId);
      const oraclePath = path.join(oracleDir, `${caseId}.json`);
      if (!existsSync(oraclePath)) {
        execFileSync(process.execPath, ["tools/word-oracle/oracle-from-pdf.mjs", "--pdf", pdf, "--case", caseId, "--out", oraclePath], { stdio: "ignore" });
      }
      const viewerPath = path.join(viewerDir, `${caseId}.json`);
      if (!existsSync(viewerPath)) {
        execFileSync(process.execPath, ["tools/word-oracle/capture-viewer.mjs", "--case", caseId, "--docx", path.resolve(dir, name), "--base-url", baseUrl, "--out", viewerPath], { stdio: "ignore" });
      }
      const reportPath = path.join(viewerDir, `${caseId}-comparison.json`);
      execFileSync(process.execPath, ["tools/word-oracle/compare-oracle.mjs", "--oracle", oraclePath, "--viewer", viewerPath, "--json", reportPath], { stdio: "ignore" });
      const summary = JSON.parse(readFileSync(reportPath, "utf8")).summary;
      row.pageCountDelta = summary.pageCountDelta;
      row.pageHitRatio = summary.pageHitRatio;
      row.dyP95Px = summary.dyP95Px;
      row.textLooseRatio = summary.textLooseRatio;
      row.textMismatchCount = summary.textMismatchCount;
      row.comparedParagraphs = summary.comparedParagraphs;
      row.firstDivergentPage = summary.firstDivergentPage ?? null;
      row.dyByPage = summary.dyByPage ?? [];
    } catch (error) {
      row.error = String(error).slice(0, 120);
    }
    rows.push(row);
    if (rows.length % 20 === 0) console.log(`progress ${rows.length}/${files.length}`);
  }));
}

mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({ generatedAt: new Date().toISOString(), cases: rows }, null, 2)}\n`, "utf8");
const ok = rows.filter((row) => !row.error);
const withText = ok.filter((row) => Number.isFinite(row.textLooseRatio));
const mean = (values) => values.reduce((total, value) => total + value, 0) / (values.length || 1);
console.log(`cases ${ok.length}/${rows.length} ok`);
console.log(`textLooseRatio mean ${(mean(withText.map((row) => row.textLooseRatio)) * 100).toFixed(1)}% over ${withText.length} docs`);
console.log(`pageHit mean ${(mean(withText.map((row) => row.pageHitRatio)) * 100).toFixed(1)}%`);
console.log(`dyP95 median ${withText.map((row) => row.dyP95Px).sort((a, b) => a - b)[Math.floor(withText.length / 2)]}px`);
for (const row of withText.sort((a, b) => a.textLooseRatio - b.textLooseRatio).slice(0, 8)) {
  console.log(`  ${row.case}: text ${(row.textLooseRatio * 100).toFixed(1)}% (${row.textMismatchCount} mismatched of ${row.comparedParagraphs}), pages ${row.pageCountDelta}`);
}

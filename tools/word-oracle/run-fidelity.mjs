#!/usr/bin/env node
/**
 * Run the whole DOCX fidelity corpus: capture every case, compare it against its
 * Word oracle, print a deviation ranking and (re)write the baseline report.
 *
 * Hard gates (blocking when --gate): page count, non-empty paragraph count,
 * paragraph page hits, pairing coverage. Geometry quantiles stay report-only
 * until the corpus and thresholds have settled.
 *
 * Usage:
 *   node tools/word-oracle/run-fidelity.mjs [--base-url http://localhost:5173]
 *     [--only id1,id2] [--no-capture] [--gate] [--out tests/fidelity-corpus/BASELINE.md]
 */
import { spawnSync } from "node:child_process";
import { existsSync, mkdirSync, readdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

const HERE = path.dirname(new URL(import.meta.url).pathname.replace(/^\/(\w:)/, "$1"));
const ROOT = path.resolve(HERE, "../..");
const CORPUS = path.join(ROOT, "tests/fidelity-corpus");

function parseArgs(argv) {
  const options = {
    baseUrl: process.env.FIDELITY_BASE_URL ?? "http://localhost:5173",
    corpus: CORPUS,
    outDir: path.join(ROOT, "output/fidelity"),
    report: path.join(CORPUS, "BASELINE.md"),
    gate: false,
    capture: true,
    upstreamDir: path.join(ROOT, "output/upstream"),
    pixels: false,
    officePagesDir: path.join(ROOT, "output/office-pages"),
    shotsDir: path.join(ROOT, "output/fidelity-shots"),
  };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const value = () => argv[++i];
    switch (arg) {
      case "--base-url": options.baseUrl = value(); break;
      case "--corpus": options.corpus = path.resolve(value()); break;
      case "--out-dir": options.outDir = path.resolve(value()); break;
      case "--out": options.report = path.resolve(value()); break;
      case "--only": options.only = value().split(",").map((entry) => entry.trim()).filter(Boolean); break;
      case "--no-capture": options.capture = false; break;
      case "--upstream-dir": options.upstreamDir = path.resolve(value()); break;
      case "--pixels": options.pixels = true; break;
      case "--office-pages": options.officePagesDir = path.resolve(value()); break;
      case "--gate": options.gate = true; break;
      case "-h":
      case "--help": options.help = true; break;
      default: throw new Error(`unknown argument: ${arg}`);
    }
  }
  return options;
}

function readJson(filePath) {
  return JSON.parse(readFileSync(filePath, "utf8").replace(/^\uFEFF/, ""));
}

function run(command, args) {
  const result = spawnSync(command, args, { cwd: ROOT, stdio: "inherit", shell: false });
  if (result.error) throw result.error;
  return result.status ?? 1;
}

const options = parseArgs(process.argv.slice(2));
if (options.help) {
  console.log("usage: node tools/word-oracle/run-fidelity.mjs [--base-url <url>] [--only id1,id2] [--no-capture] [--gate] [--out <file>]");
  process.exit(0);
}

const manifest = readJson(path.join(options.corpus, "word-oracle.json"));
const selected = (manifest.cases ?? []).filter((entry) => !options.only || options.only.includes(entry.id));
if (selected.length === 0) {
  console.error("no cases selected");
  process.exit(2);
}

mkdirSync(options.outDir, { recursive: true });
const rows = [];

for (const entry of selected) {
  const caseDir = path.join(options.outDir, entry.id);
  mkdirSync(caseDir, { recursive: true });
  const viewerPath = path.join(caseDir, "viewer.json");
  const comparisonPath = path.join(caseDir, "comparison.json");
  const oraclePath = path.join(options.corpus, entry.oracle.artifact);

  if (!existsSync(oraclePath)) {
    rows.push({ id: entry.id, status: "missing-oracle", oraclePath });
    continue;
  }

  // Manifest paths are corpus-relative for archived sources and repo-relative
  // for the samples that stay in their app/test-data home.
  const declaredSource = entry.source?.path ?? `sources/${entry.id}.docx`;
  const sourcePath = declaredSource.startsWith("sources/")
    ? path.join(options.corpus, declaredSource)
    : path.join(ROOT, declaredSource);

  const shotDir = path.join(options.shotsDir, entry.id);
  if (options.capture) {
    const captureArgs = [
      path.join(HERE, "capture-viewer.mjs"),
      "--case", entry.id,
      "--docx", sourcePath,
      "--base-url", options.baseUrl,
      "--out", viewerPath,
    ];
    if (options.pixels) captureArgs.push("--screenshots", shotDir);
    const status = run(process.execPath, captureArgs);
    if (status !== 0 || !existsSync(viewerPath)) {
      rows.push({ id: entry.id, status: "capture-failed" });
      continue;
    }
  } else if (!existsSync(viewerPath)) {
    rows.push({ id: entry.id, status: "missing-viewer" });
    continue;
  }

  const thresholdPath = path.join(caseDir, "thresholds.json");
  writeFileSync(thresholdPath, JSON.stringify(entry.thresholds ?? {}, null, 2), "utf8");
  run(process.execPath, [
    path.join(HERE, "compare-oracle.mjs"),
    "--oracle", oraclePath,
    "--viewer", viewerPath,
    "--thresholds", thresholdPath,
    "--json", comparisonPath,
  ]);

  const comparison = readJson(comparisonPath);
  const summary = comparison.summary;

  // Optional attribution column: the same comparison against the upstream
  // reference viewer's capture, when one exists for this case.
  let upstream = null;
  const upstreamPath = path.join(options.upstreamDir, `${entry.id}.json`);
  if (existsSync(upstreamPath)) {
    const upstreamReport = path.join(caseDir, "comparison-upstream.json");
    run(process.execPath, [
      path.join(HERE, "compare-oracle.mjs"),
      "--oracle", oraclePath,
      "--viewer", upstreamPath,
      "--json", upstreamReport,
    ]);
    if (existsSync(upstreamReport)) upstream = readJson(upstreamReport).summary;
  }
  const hardFailures = [];
  if (summary.pageCountDelta !== 0) hardFailures.push(`pages ${summary.pageCountDelta}`);
  if (summary.paragraphCountDelta !== 0) hardFailures.push(`paragraphs ${summary.paragraphCountDelta}`);
  if (summary.pageHitRatio < (entry.thresholds?.minPageHitRatio ?? 0.98)) hardFailures.push(`pageHit ${(summary.pageHitRatio * 100).toFixed(1)}%`);
  if (summary.alignmentCoverage < 0.9) hardFailures.push(`coverage ${(summary.alignmentCoverage * 100).toFixed(1)}%`);
  // Optional pixel layer: Office-rendered page images vs our page screenshots.
  let pixels = null;
  const officeDir = path.join(options.officePagesDir, entry.id);
  if (options.pixels && existsSync(officeDir) && existsSync(shotDir)) {
    const oracleSections = readJson(oraclePath).sections ?? [];
    const pageWidth = Math.round((oracleSections[0]?.widthPt ?? 612) * (4 / 3));
    const pageHeight = Math.round((oracleSections[0]?.heightPt ?? 792) * (4 / 3));
    const pixelReport = path.join(caseDir, "pixel.json");
    run(process.execPath, [
      path.join(HERE, "pixel-compare.mjs"),
      "--reference", officeDir,
      "--subject", shotDir,
      "--comparison-width", String(pageWidth),
      "--comparison-height", String(pageHeight),
      "--out", pixelReport,
    ]);
    if (existsSync(pixelReport)) {
      const report = readJson(pixelReport);
      pixels = { pages: (report.pages ?? []).length, summary: report.summary ?? report };
    }
  }

  rows.push({ id: entry.id, status: "measured", summary, upstream, pixels, hardFailures, warningFailures: comparison.failures.filter((item) => !hardFailures.some((hard) => item.startsWith(hard.split(" ")[0]))) });
  console.log(`measured ${entry.id}: pages ${summary.pageCountDelta}, pageHit ${(summary.pageHitRatio * 100).toFixed(1)}%, dyP95 ${summary.dyP95Px}`);
}

const measured = rows.filter((row) => row.status === "measured");
const ranked = [...measured].sort((left, right) => left.summary.pageHitRatio - right.summary.pageHitRatio || right.summary.dyP95Px - left.summary.dyP95Px);
const failing = measured.filter((row) => row.hardFailures.length > 0);

const cell = (value) => (value === null || value === undefined ? "—" : String(value));
const lines = [];
lines.push("# DOCX 保真基线（自动生成）");
lines.push("");
lines.push(`生成时间：${new Date().toISOString()}　语料：${path.basename(options.corpus)}/word-oracle.json（${manifest.corpus?.revision ?? "?"}）　视口：1440×900，DSF=1，zh-CN`);
lines.push("");
lines.push("判定口径：硬门槛 = 页数差、非空段数差、页命中率、配对覆盖率；`dy/dx` 分位数目前只报告，不阻断（M1）。");
lines.push("");
lines.push("| case | 页数（Word/我们） | 页命中 | 配对覆盖 | 未锚定/缺失 | dy P50 | dy P95 | 上游 dy P95 | 像素 mismatch | 硬门槛 |");
lines.push("|---|---|---:|---:|---:|---:|---:|---:|---:|---|");
const code = String.fromCharCode(96);
for (const row of ranked) {
  const summary = row.summary;
  lines.push(
    "| " + code + row.id + code + " | " +
    (summary.pageCountDelta === 0 ? "同" : String(summary.pageCountDelta)) + " | " +
    (summary.pageHitRatio * 100).toFixed(1) + "% | " +
    (summary.alignmentCoverage * 100).toFixed(1) + "% | " +
    cell(summary.unanchoredInViewer) + "/" + cell(summary.absentInViewer) + " | " +
    cell(summary.dyMedianPx) + " | " +
    cell(summary.dyP95Px) + " | " +
    cell(row.upstream ? row.upstream.dyP95Px : null) + " | " +
    cell(row.pixels ? row.pixels.summary?.metrics?.mismatchRatio?.mean : null) + " | " +
    (row.hardFailures.length === 0 ? "PASS" : row.hardFailures.join("; ")) + " |"
  );
}
lines.push("");
lines.push("## 偏差排行榜（最差在前）");
lines.push("");
for (const row of ranked.slice(0, 10)) {
  const summary = row.summary;
  lines.push(
    (ranked.indexOf(row) + 1) + ". " + code + row.id + code +
    "：页命中 " + (summary.pageHitRatio * 100).toFixed(1) + "%，dyP95 " +
    cell(summary.dyP95Px) + "px，段缺口 " + summary.paragraphCountDelta
  );
}
lines.push("");
if (rows.some((row) => row.status !== "measured")) {
  lines.push("## 未完成");
  lines.push("");
  for (const row of rows.filter((entry) => entry.status !== "measured")) {
    lines.push("- " + code + row.id + code + "：" + row.status);
  }
  lines.push("");
}
lines.push("---");
lines.push("");
lines.push("手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。");
lines.push("");

const previous = existsSync(options.report) ? readFileSync(options.report, "utf8") : "";
const marker = "手工补充的结论与已知误差请写在本节之后，重新生成时会保留本节。";
const tail = previous.includes(marker) ? previous.slice(previous.indexOf(marker) + marker.length) : "";
writeFileSync(options.report, `${lines.join("\n")}${tail}`, "utf8");

console.log("");
console.log(`cases measured ${measured.length}/${rows.length}; hard failures ${failing.length}`);
console.log(`wrote ${path.relative(ROOT, options.report)}`);

if (options.gate && (failing.length > 0 || rows.some((row) => row.status !== "measured"))) {
  console.error(`fidelity gate failed: ${failing.map((row) => row.id).join(", ")}`);
  process.exit(1);
}

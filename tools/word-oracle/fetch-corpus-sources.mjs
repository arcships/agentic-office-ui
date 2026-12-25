#!/usr/bin/env node
/**
 * Fetch DOCX sources for the fidelity corpus from Office Render Corpus
 * (NapierOne subset: real UK government documents).
 *
 * Sources are NOT committed: they are large. The corpus manifest keeps the
 * dataset path plus the SHA-256, so the exact bytes can always be re-fetched.
 *
 * Usage:
 *   node tools/word-oracle/fetch-corpus-sources.mjs [--count 150] [--out output/corpus/napierone]
 */
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

const BASE = "https://huggingface.co/datasets/happendev/office-render-corpus/resolve/main/";
const CACHE = "output/office-pages/.cache/index";

function parseArgs(argv) {
  const options = { count: 150, out: "output/corpus/napierone", mode: "stratified", seed: 0 };
  for (let i = 0; i < argv.length; i += 1) {
    if (argv[i] === "--count") options.count = Number(argv[++i]);
    else if (argv[i] === "--out") options.out = argv[++i];
    else if (argv[i] === "--mode") options.mode = argv[++i];
    else if (argv[i] === "--seed") options.seed = Number(argv[++i]);
    else throw new Error(`unknown argument: ${argv[i]}`);
  }
  return options;
}

/** Minimal CSV row splitter: the indexes quote no fields containing commas. */
function readCsv(file) {
  const text = readFileSync(file, "utf8").replace(/^\uFEFF/, "");
  const [headerLine, ...lines] = text.split(/\r?\n/).filter(Boolean);
  const header = headerLine.split(",");
  return lines.map((line) => {
    const cells = line.split(",");
    const row = {};
    header.forEach((key, index) => { row[key] = cells[index]; });
    return row;
  });
}

function sha256(buffer) {
  return createHash("sha256").update(buffer).digest("hex");
}

const options = parseArgs(process.argv.slice(2));
const documents = readCsv(path.join(CACHE, "documents.csv"));
const renders = readCsv(path.join(CACHE, "renders.csv"));

const renderByDoc = new Map();
for (const row of renders) {
  if (row.method !== "emf") continue;
  const current = renderByDoc.get(row.document);
  const pageCount = Number(row.pages ?? 0);
  if (!current || Number(current.pageCount ?? 0) < pageCount) {
    renderByDoc.set(row.document, { pageCount, status: row.status });
  }
}

const candidates = documents
  .filter((row) => row.format === "docx" && row.source === "napierone")
  .map((row) => {
    const render = renderByDoc.get(row.document) ?? {};
    return { path: row.document, sha256: row.document_sha256, bytes: Number(row.document_bytes ?? 0), pages: Number(render.pageCount ?? 0) };
  })
  .filter((row) => row.pages > 0);

console.log(`napierone docx candidates: ${candidates.length} (with page counts)`);

// Stratified sample: keep a slice of long documents (pagination pressure) and
// fill the rest evenly across page-count buckets so short and medium docs are
// not crowded out.
// random mode: deterministic pseudo-random order (FNV hash of path + seed), so
// the sample is reproducible and unbiased by page count.
if (options.mode === "random") {
  const hash = (value) => {
    let h = 2166136261;
    for (let i = 0; i < value.length; i += 1) { h ^= value.charCodeAt(i); h = Math.imul(h, 16777619); }
    return h >>> 0;
  };
  candidates.sort((a, b) => hash(a.path + options.seed) - hash(b.path + options.seed));
}

const byPages = [...candidates].sort((a, b) => b.pages - a.pages);
const longDocs = byPages.slice(0, Math.min(30, Math.floor(options.count * 0.2)));
const rest = byPages.slice(longDocs.length);
const buckets = 6;
const perBucket = Math.ceil((options.count - longDocs.length) / buckets);
const sampled = [];
for (let bucket = 0; bucket < buckets; bucket += 1) {
  const start = Math.floor((rest.length / buckets) * bucket);
  const end = Math.floor((rest.length / buckets) * (bucket + 1));
  const slice = rest.slice(start, end);
  const step = Math.max(1, Math.floor(slice.length / perBucket));
  for (let i = 0; i < slice.length && sampled.length < (bucket + 1) * perBucket; i += step) {
    sampled.push(slice[i]);
  }
}
const chosen = options.mode === "random"
  ? candidates.slice(0, options.count)
  : [...new Map([...longDocs, ...sampled].map((row) => [row.path, row])).values()].slice(0, options.count);

const outDir = path.resolve(options.out);
mkdirSync(outDir, { recursive: true });
const index = [];
let downloaded = 0;
let skipped = 0;
let failed = 0;

// The dataset answers one request at a time slowly; a small worker pool keeps
// a few hundred fetches practical.
async function fetchOne(row) {
  const name = path.basename(row.path);
  const target = path.join(outDir, name);
  if (existsSync(target)) {
    skipped += 1;
    index.push({ file: name, datasetPath: row.path, sha256: row.sha256, pages: row.pages, bytes: row.bytes });
    return;
  }
  const response = await fetch(BASE + row.path);
  if (!response.ok) {
    failed += 1;
    console.error(`fetch failed ${response.status}: ${row.path}`);
    return;
  }
  const buffer = Buffer.from(await response.arrayBuffer());
  const digest = sha256(buffer);
  if (row.sha256 && digest !== row.sha256) {
    failed += 1;
    console.error(`sha256 mismatch, skipping: ${row.path}`);
    return;
  }
  writeFileSync(target, buffer);
  downloaded += 1;
  index.push({ file: name, datasetPath: row.path, sha256: digest, pages: row.pages, bytes: buffer.length });
  if (downloaded % 25 === 0) console.log(`downloaded ${downloaded}/${chosen.length}`);
}

const CONCURRENCY = 12;
for (let i = 0; i < chosen.length; i += CONCURRENCY) {
  await Promise.all(chosen.slice(i, i + CONCURRENCY).map((row) => fetchOne(row).catch((error) => {
    failed += 1;
    console.error(String(error).slice(0, 120));
  })));
  if (i % (CONCURRENCY * 5) === 0) console.log(`progress ${Math.min(i + CONCURRENCY, chosen.length)}/${chosen.length}`);
}

writeFileSync(path.join(outDir, "index.json"), `${JSON.stringify({ generatedAt: new Date().toISOString(), source: "Office Render Corpus / napierone", licence: "ENU + OGL v3", cases: index }, null, 2)}\n`, "utf8");
const totalPages = index.reduce((sum, row) => sum + row.pages, 0);
console.log(`done: downloaded ${downloaded}, skipped ${skipped}, cases ${index.length}, pages ${totalPages}`);

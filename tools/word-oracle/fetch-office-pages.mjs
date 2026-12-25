#!/usr/bin/env node
/**
 * Fetch Microsoft Office's own page images for the DOCX fidelity corpus and lay
 * them out as the L3 (pixel) reference side of the oracle.
 *
 * Source (Hugging Face dataset happendev/office-render-corpus, subset
 * documents/docx/minipdf, Apache-2.0):
 *   index/renders.csv     every page-image render: method, status, pages, tar
 *   index/documents.csv   every input: SHA-256, size, licence
 *   index/pages.csv       every page image: tar member, SHA-256, bytes, pixels
 *   images/docx/minipdf/<method>-NNNNN.tar
 *
 * Outputs (git-ignored, under output/office-pages):
 *   <case>/page-0001.png   page images, 1-based, in dataset page order
 *   manifest.json          what came from where: pages, hashes, tar, method, dpi
 *
 * A case is a DOCX under tests/fidelity-corpus/sources/external. It is matched
 * to the dataset by file name and confirmed by document SHA-256, so a renamed or
 * edited local copy is reported instead of being paired with the wrong pages.
 * Only the tars that hold pages of a selected case are downloaded, once each.
 *
 * Usage:
 *   node tools/word-oracle/fetch-office-pages.mjs [options]
 *
 *   --cases <a,b>            only these cases (default: every external DOCX)
 *   --cases-dir <dir>        where the DOCX live
 *   --out <dir>              output directory (default output/office-pages)
 *   --method auto|emf|xps    render path to take (default auto, see chooseRender)
 *   --force                  re-extract cases that already exist
 *   --refresh-index          re-download the index CSV files
 *   --refresh-tars           re-download cached tars
 *   --no-index-pages         do not use index/pages.csv (no expected hashes/pixels)
 *   --max-tar-mb <n>         refuse a tar larger than n MB (default 512)
 *   --verify <n>             after fetching, check n random cases (default 0)
 *   --seed <int>             seed for the verification sample
 *   --json                   print the summary as JSON
 *   -h, --help               this text
 */
import { createHash } from "node:crypto";
import { spawnSync } from "node:child_process";
import {
  existsSync,
  mkdirSync,
  readFileSync,
  readdirSync,
  rmSync,
  statSync,
  writeFileSync,
} from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { inflateSync } from "node:zlib";

const REPO_ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..", "..");
const DATASET = "https://huggingface.co/datasets/happendev/office-render-corpus/resolve/main";
const DATASET_ID = "happendev/office-render-corpus";
const DATASET_SUBSET = "documents/docx/minipdf";
const DPI = 150;
// Page boxes at 150 dpi: Letter and A4, portrait and landscape.
const CANONICAL_BOXES = [
  [1275, 1650],
  [1650, 1275],
  [1240, 1754],
  [1754, 1240],
];
// Office's two Word render paths, preferred in this order on a tie.
const METHOD_ORDER = ["emf", "xps"];

const USAGE = `Usage: node tools/word-oracle/fetch-office-pages.mjs [options]

  --cases <a,b>            only these cases (default: every external DOCX)
  --cases-dir <dir>        where the DOCX live (default tests/fidelity-corpus/sources/external)
  --out <dir>              output directory (default output/office-pages)
  --method auto|emf|xps    render path to take (default auto)
  --force                  re-extract cases that already exist
  --refresh-index          re-download the index CSV files
  --refresh-tars           re-download cached tars
  --no-index-pages         do not use index/pages.csv
  --max-tar-mb <n>         refuse a tar larger than n MB (default 512)
  --verify <n>             after fetching, check n random cases (default 0)
  --seed <int>             seed for the verification sample
  --json                   print the summary as JSON
  -h, --help               this text`;

/** Read the CLI arguments; unknown flags fail fast. */
function parseArgs(argv) {
  const options = {
    cases: null,
    casesDir: path.join(REPO_ROOT, "tests", "fidelity-corpus", "sources", "external"),
    out: path.join(REPO_ROOT, "output", "office-pages"),
    method: "auto",
    force: false,
    refreshIndex: false,
    refreshTars: false,
    useIndexPages: true,
    maxTarMb: 512,
    verify: 0,
    seed: null,
    json: false,
  };
  const numeric = (value, flag) => {
    const number = Number(value);
    if (!Number.isFinite(number) || number < 0) throw new Error(`${flag} needs a number, got ${value}`);
    return number;
  };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    if (arg === "-h" || arg === "--help") {
      options.help = true;
    } else if (arg === "--cases") {
      options.cases = argv[++i].split(",").map((id) => id.trim()).filter(Boolean);
    } else if (arg === "--cases-dir") {
      options.casesDir = path.resolve(argv[++i]);
    } else if (arg === "--out") {
      options.out = path.resolve(argv[++i]);
    } else if (arg === "--method") {
      options.method = argv[++i];
      if (!["auto", ...METHOD_ORDER].includes(options.method)) {
        throw new Error(`--method must be auto, emf or xps, got ${options.method}`);
      }
    } else if (arg === "--force") {
      options.force = true;
    } else if (arg === "--refresh-index") {
      options.refreshIndex = true;
    } else if (arg === "--refresh-tars") {
      options.refreshTars = true;
    } else if (arg === "--no-index-pages") {
      options.useIndexPages = false;
    } else if (arg === "--max-tar-mb") {
      options.maxTarMb = numeric(argv[++i], arg);
    } else if (arg === "--verify") {
      options.verify = numeric(argv[++i], arg);
    } else if (arg === "--seed") {
      options.seed = numeric(argv[++i], arg);
    } else if (arg === "--json") {
      options.json = true;
    } else {
      throw new Error(`unknown argument: ${arg}\n\n${USAGE}`);
    }
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
if (options.help) {
  console.log(USAGE);
  process.exit(0);
}

const INDEX_DIR = path.join(options.out, ".cache", "index");
const TAR_DIR = path.join(options.out, ".cache", "tars");
const TMP_DIR = path.join(options.out, ".cache", "tmp");
const MANIFEST_PATH = path.join(options.out, "manifest.json");

const log = (message) => console.log(message);
const warn = (message) => console.error(`warning: ${message}`);

/* ------------------------------------------------------------------ helpers */

/** Minimal RFC 4180 CSV reader: quotes, doubled quotes, CRLF. */
function parseCsv(text) {
  const rows = [];
  let row = [];
  let field = "";
  let quoted = false;
  for (let i = 0; i < text.length; i += 1) {
    const ch = text[i];
    if (quoted) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"';
          i += 1;
        } else {
          quoted = false;
        }
      } else {
        field += ch;
      }
      continue;
    }
    if (ch === '"') quoted = true;
    else if (ch === ",") {
      row.push(field);
      field = "";
    } else if (ch === "\r") continue;
    else if (ch === "\n") {
      row.push(field);
      rows.push(row);
      row = [];
      field = "";
    } else field += ch;
  }
  if (field.length > 0 || row.length > 0) {
    row.push(field);
    rows.push(row);
  }
  return rows;
}

/** Parse a CSV file's text into objects keyed by its header row. */
function readCsvObjects(text) {
  const rows = parseCsv(text.replace(/^\uFEFF/, ""));
  if (rows.length === 0) return [];
  const header = rows[0];
  return rows
    .slice(1)
    .filter((row) => row.some((value) => value !== ""))
    .map((row) => {
      const record = {};
      header.forEach((name, index) => {
        record[name] = row[index] ?? "";
      });
      return record;
    });
}

const sha256Of = (buffer) => createHash("sha256").update(buffer).digest("hex");

/** Download a URL to a file, reusing the cached copy unless a refresh is asked for. */
async function fetchToFile(url, dest, { refresh = false, label = path.basename(dest) } = {}) {
  if (!refresh && existsSync(dest) && statSync(dest).size > 0) {
    const bytes = statSync(dest).size;
    log(`  ${label}: cached (${formatBytes(bytes)})`);
    return { path: dest, bytes, sha256: sha256Of(readFileSync(dest)), cached: true };
  }
  mkdirSync(path.dirname(dest), { recursive: true });
  let lastError;
  for (let attempt = 1; attempt <= 3; attempt += 1) {
    try {
      const response = await fetch(url, { redirect: "follow" });
      if (!response.ok) throw new Error(`HTTP ${response.status} ${response.statusText}`);
      const buffer = Buffer.from(await response.arrayBuffer());
      writeFileSync(dest, buffer);
      log(`  ${label}: downloaded ${formatBytes(buffer.length)}`);
      return { path: dest, bytes: buffer.length, sha256: sha256Of(buffer), cached: false };
    } catch (error) {
      lastError = error;
      if (attempt < 3) await new Promise((resolve) => setTimeout(resolve, 1000 * attempt));
    }
  }
  throw new Error(`could not download ${url}: ${lastError?.message ?? lastError}`);
}

/** Ask the CDN how large a tar is, without downloading the body. */
async function remoteSize(url) {
  const response = await fetch(url, { method: "HEAD", redirect: "follow" });
  if (!response.ok) throw new Error(`HTTP ${response.status} for ${url}`);
  const value = response.headers.get("x-linked-size") ?? response.headers.get("content-length");
  return Number(value ?? 0);
}

function formatBytes(bytes) {
  if (!Number.isFinite(bytes) || bytes <= 0) return "?";
  if (bytes >= 1024 * 1024 * 1024) return `${(bytes / (1024 * 1024 * 1024)).toFixed(2)} GiB`;
  if (bytes >= 1024 * 1024) return `${(bytes / (1024 * 1024)).toFixed(1)} MiB`;
  return `${(bytes / 1024).toFixed(1)} KiB`;
}

/** PNG header fields; enough to check the page size without decoding pixels. */
function pngInfo(buffer) {
  if (buffer.length < 33 || buffer.toString("latin1", 1, 4) !== "PNG") {
    throw new Error("not a PNG");
  }
  return {
    width: buffer.readUInt32BE(16),
    height: buffer.readUInt32BE(20),
    bitDepth: buffer[24],
    colorType: buffer[25],
    interlace: buffer[28],
  };
}

/**
 * Decode an 8-bit PNG into raw rows: built-in zlib plus the five per-row
 * filters. Used by --verify to count non-white pixels without a browser.
 */
function decodePng(buffer) {
  const info = pngInfo(buffer);
  if (info.bitDepth !== 8 || info.interlace !== 0) {
    throw new Error(`unsupported PNG (bit depth ${info.bitDepth}, interlace ${info.interlace})`);
  }
  const channelsByColorType = { 0: 1, 2: 3, 3: 1, 4: 2, 6: 4 };
  const channels = channelsByColorType[info.colorType];
  if (!channels) throw new Error(`unsupported PNG colour type ${info.colorType}`);

  const chunks = [];
  let palette = null;
  let offset = 8;
  while (offset + 8 <= buffer.length) {
    const length = buffer.readUInt32BE(offset);
    const type = buffer.toString("latin1", offset + 4, offset + 8);
    const start = offset + 8;
    if (type === "IDAT") chunks.push(buffer.subarray(start, start + length));
    else if (type === "PLTE") palette = buffer.subarray(start, start + length);
    else if (type === "IEND") break;
    offset = start + length + 4;
  }
  const raw = inflateSync(Buffer.concat(chunks));
  const stride = info.width * channels;
  const pixels = Buffer.alloc(info.height * stride);
  const prior = Buffer.alloc(stride);
  const paeth = (a, b, c) => {
    const p = a + b - c;
    const pa = Math.abs(p - a);
    const pb = Math.abs(p - b);
    const pc = Math.abs(p - c);
    if (pa <= pb && pa <= pc) return a;
    return pb <= pc ? b : c;
  };
  for (let y = 0; y < info.height; y += 1) {
    const base = y * (stride + 1);
    const filter = raw[base];
    const source = raw.subarray(base + 1, base + 1 + stride);
    const target = pixels.subarray(y * stride, y * stride + stride);
    for (let x = 0; x < stride; x += 1) {
      const left = x >= channels ? target[x - channels] : 0;
      const up = prior[x];
      const upLeft = x >= channels ? prior[x - channels] : 0;
      let value = source[x];
      if (filter === 1) value += left;
      else if (filter === 2) value += up;
      else if (filter === 3) value += (left + up) >> 1;
      else if (filter === 4) value += paeth(left, up, upLeft);
      else if (filter !== 0) throw new Error(`unknown PNG filter ${filter}`);
      target[x] = value & 0xff;
    }
    target.copy(prior);
  }
  return { ...info, channels, palette, pixels };
}

/** Non-white and ink ratios plus mean luma for one decoded page image. */
function imageStats(decoded) {
  const { width, height, channels, colorType, palette, pixels } = decoded;
  const pixelAt = (index) => {
    const base = index * channels;
    if (colorType === 3 && palette) {
      const entry = pixels[base] * 3;
      return [palette[entry], palette[entry + 1], palette[entry + 2]];
    }
    if (colorType === 0 || colorType === 4) {
      const value = pixels[base];
      return [value, value, value];
    }
    return [pixels[base], pixels[base + 1], pixels[base + 2]];
  };
  const total = width * height;
  let nonWhite = 0;
  let ink = 0;
  let lumaSum = 0;
  for (let i = 0; i < total; i += 1) {
    const [r, g, b] = pixelAt(i);
    const darkest = Math.min(r, g, b);
    if (darkest < 250) nonWhite += 1;
    if (darkest < 200) ink += 1;
    lumaSum += 0.2126 * r + 0.7152 * g + 0.0722 * b;
  }
  return { nonWhiteRatio: nonWhite / total, inkRatio: ink / total, meanLuma: lumaSum / total };
}

/** Run the system tar (bsdtar on Windows, GNU tar elsewhere) without a shell. */
function runTar(args, { allowFailure = false } = {}) {
  const command = process.env.TAR ?? "tar";
  const result = spawnSync(command, args, {
    encoding: "utf8",
    maxBuffer: 256 * 1024 * 1024,
    windowsHide: true,
  });
  if (result.error) throw new Error(`could not run ${command}: ${result.error.message}`);
  if (result.status !== 0 && !allowFailure) {
    throw new Error(`${command} ${args.join(" ")} failed: ${(result.stderr || "").trim()}`);
  }
  return result;
}

/* ------------------------------------------------------------------- indexes */

/** Download the three index files and shape them for lookups. */
async function loadIndexes() {
  mkdirSync(INDEX_DIR, { recursive: true });
  log("index files:");
  const rendersFile = await fetchToFile(
    `${DATASET}/index/renders.csv`,
    path.join(INDEX_DIR, "renders.csv"),
    { refresh: options.refreshIndex, label: "index/renders.csv" },
  );
  const documentsFile = await fetchToFile(
    `${DATASET}/index/documents.csv`,
    path.join(INDEX_DIR, "documents.csv"),
    { refresh: options.refreshIndex, label: "index/documents.csv" },
  );
  let pagesFile = null;
  if (options.useIndexPages) {
    try {
      pagesFile = await fetchToFile(
        `${DATASET}/index/pages.csv`,
        path.join(INDEX_DIR, "pages.csv"),
        { refresh: options.refreshIndex, label: "index/pages.csv" },
      );
    } catch (error) {
      warn(`index/pages.csv unavailable (${error.message}); expected hashes and pixel sizes will be missing`);
    }
  }

  const renders = readCsvObjects(readFileSync(rendersFile.path, "utf8"));
  const documents = readCsvObjects(readFileSync(documentsFile.path, "utf8"));

  // dataset document path -> input hash, size, licence
  const documentByPath = new Map();
  for (const row of documents) {
    if (row.format !== "docx" || row.source !== "minipdf") continue;
    documentByPath.set(row.document, {
      sha256: row.document_sha256,
      bytes: Number(row.document_bytes),
      licence: row.licence,
      pdf: row.pdf,
      pdfSha256: row.pdf_sha256,
      pdfBytes: Number(row.pdf_bytes),
      pdfNote: row.pdf_note,
    });
  }

  // "<shard>|<member directory>" -> [{ member, sha256, bytes, width, height }]
  const pagesByPrefix = new Map();
  let pageRows = 0;
  if (pagesFile) {
    for (const row of readCsvObjects(readFileSync(pagesFile.path, "utf8"))) {
      const slash = row.member.lastIndexOf("/");
      const key = `${row.shard}|${row.member.slice(0, slash)}`;
      if (!pagesByPrefix.has(key)) pagesByPrefix.set(key, []);
      pagesByPrefix.get(key).push({
        member: row.member,
        sha256: row.sha256,
        bytes: Number(row.bytes),
        width: Number(row.width),
        height: Number(row.height),
      });
      pageRows += 1;
    }
  }

  return {
    renders,
    documentByPath,
    pagesByPrefix,
    pageRows,
    files: { renders: rendersFile, documents: documentsFile, pages: pagesFile },
  };
}

/* --------------------------------------------------------------------- cases */

/** The DOCX files that make up the corpus, keyed by case id (file name). */
function discoverCases() {
  if (!existsSync(options.casesDir)) {
    throw new Error(`no case directory: ${options.casesDir}`);
  }
  const all = readdirSync(options.casesDir, { withFileTypes: true })
    .filter((entry) => entry.isFile() && entry.name.toLowerCase().endsWith(".docx"))
    .map((entry) => entry.name)
    .sort((a, b) => a.localeCompare(b));
  const cases = all.map((name) => ({
    id: name.replace(/\.docx$/i, ""),
    file: name,
    path: path.join(options.casesDir, name),
  }));
  if (!options.cases) return cases;
  const wanted = new Set(options.cases);
  const known = new Set(cases.map((entry) => entry.id));
  for (const id of wanted) {
    if (!known.has(id)) throw new Error(`unknown case: ${id}`);
  }
  return cases.filter((entry) => wanted.has(entry.id));
}

/** Distance of one page box from the nearest Letter/A4 box at 150 dpi. */
function boxDistance(width, height) {
  return Math.min(...CANONICAL_BOXES.map(([w, h]) => Math.abs(width - w) + Math.abs(height - h)));
}

/**
 * Pick the render for a document: a complete render (as many pages as Office
 * reported, every page present in index/pages.csv) whose page boxes sit closest
 * to a real 150 dpi page box; on a tie take EMF before XPS.
 */
function chooseRender(renders, pagesByPrefix) {
  const candidates = renders.map((render) => {
    const key = `${render.shard}|${render.member_prefix.replace(/\/$/, "")}`;
    const pages = pagesByPrefix.get(key) ?? null;
    const declared = Number(render.pages ?? 0);
    const complete = render.status === "rendered" && declared > 0 && (!pages || pages.length === declared);
    const distance =
      pages && pages.length > 0
        ? pages.reduce((sum, page) => sum + boxDistance(page.width, page.height), 0) / pages.length
        : Number.POSITIVE_INFINITY;
    return { render, pages, declared, complete, distance };
  });
  const rank = (candidate) => METHOD_ORDER.indexOf(candidate.render.method);
  const completeOnes = candidates.filter((candidate) => candidate.complete);
  const pool = completeOnes.length > 0 ? completeOnes : candidates.filter((candidate) => candidate.declared > 0);
  pool.sort((a, b) => {
    const byDistance = a.distance - b.distance;
    if (Number.isFinite(byDistance) && Math.abs(byDistance) > 1e-9) return byDistance;
    if (b.declared !== a.declared) return b.declared - a.declared;
    return rank(a) - rank(b);
  });
  return pool[0] ?? null;
}

/** Join one local DOCX to its dataset renders, with hash confirmation. */
function planCase(entry, indexes) {
  const buffer = readFileSync(entry.path);
  const sha256 = sha256Of(buffer);
  const matches = indexes.renders.filter(
    (render) =>
      (render.format === undefined || render.format === "docx") &&
      path.posix.basename(render.document).replace(/\.docx$/i, "") === entry.id,
  );
  if (matches.length === 0) {
    return { entry, sha256, bytes: buffer.length, reason: "no row in index/renders.csv for this file name" };
  }
  const documentPath = matches[0].document;
  const document = indexes.documentByPath.get(documentPath) ?? null;
  if (document && document.sha256 !== sha256) {
    return {
      entry,
      sha256,
      bytes: buffer.length,
      reason:
        `document SHA-256 differs from the dataset copy (local ${sha256.slice(0, 12)}..., ` +
        `dataset ${document.sha256.slice(0, 12)}...)`,
    };
  }

  let pool = matches;
  if (options.method !== "auto") {
    pool = matches.filter((render) => render.method === options.method);
    if (pool.length === 0) {
      return { entry, sha256, bytes: buffer.length, reason: `no ${options.method} render in the dataset` };
    }
  }
  const chosen = chooseRender(pool, indexes.pagesByPrefix);
  if (!chosen) {
    return { entry, sha256, bytes: buffer.length, reason: "no render with pages in index/renders.csv" };
  }
  if (!chosen.complete) {
    warn(`${entry.id}: best render is not complete (status=${chosen.render.status}, pages=${chosen.declared})`);
  }
  return {
    entry,
    sha256,
    bytes: buffer.length,
    documentPath,
    document,
    render: chosen.render,
    expectedPages: chosen.pages,
    complete: chosen.complete,
  };
}

/* ------------------------------------------------------------------ fetching */

/** Copy one case's pages out of an extracted tar directory into its output folder. */
function writeCasePages(plan, sourceDir, tarInfo) {
  const prefix = plan.render.member_prefix;
  const dir = path.join(sourceDir, prefix.replace(/\/$/, ""));
  if (!existsSync(dir)) throw new Error(`extracted directory missing: ${dir}`);
  const order = (name) => Number(name.match(/(\d+)\.png$/i)?.[1] ?? 0);
  const files = readdirSync(dir)
    .filter((name) => /^page-\d+\.png$/i.test(name))
    .sort((a, b) => order(a) - order(b));
  if (files.length === 0) throw new Error(`no page-*.png under ${dir}`);

  const caseDir = path.join(options.out, plan.entry.id);
  rmSync(caseDir, { recursive: true, force: true });
  mkdirSync(caseDir, { recursive: true });

  const expectedByMember = new Map((plan.expectedPages ?? []).map((page) => [page.member, page]));
  const pages = files.map((name, index) => {
    const buffer = readFileSync(path.join(dir, name));
    const info = pngInfo(buffer);
    const sha256 = sha256Of(buffer);
    const file = `page-${String(index + 1).padStart(4, "0")}.png`;
    writeFileSync(path.join(caseDir, file), buffer);
    const member = `${prefix}${name}`;
    const expected = expectedByMember.get(member) ?? null;
    return {
      index: index + 1,
      file,
      member,
      bytes: buffer.length,
      sha256,
      width: info.width,
      height: info.height,
      expected: expected
        ? { bytes: expected.bytes, sha256: expected.sha256, width: expected.width, height: expected.height }
        : null,
      matchesIndex: expected ? expected.sha256 === sha256 : null,
    };
  });

  return {
    docx: {
      path: path.relative(REPO_ROOT, plan.entry.path).split(path.sep).join("/"),
      bytes: plan.bytes,
      sha256: plan.sha256,
      sha256MatchesDataset: plan.document ? plan.document.sha256 === plan.sha256 : null,
    },
    datasetDocument: plan.documentPath,
    licence: plan.document?.licence ?? null,
    officePdf: plan.document?.pdf ?? null,
    render: {
      method: plan.render.method,
      dpi: DPI,
      status: plan.render.status,
      detail: plan.render.detail || "",
      complete: plan.complete,
      declaredPageCount: Number(plan.render.pages),
      pageCount: pages.length,
      shard: plan.render.shard,
      shardBytes: tarInfo.bytes,
      memberPrefix: plan.render.member_prefix,
      hiddenSlides: Number(plan.render.hidden_slides ?? 0),
    },
    pages,
  };
}

/** True when a case folder and its manifest entry are already current. */
function caseIsCurrent(plan, previous) {
  if (options.force) return false;
  const entry = previous.cases?.[plan.entry.id];
  if (!entry) return false;
  if (entry.render?.method !== plan.render.method) return false;
  if (entry.docx?.sha256 !== plan.sha256) return false;
  if (!entry.pages?.length) return false;
  if (entry.pages.length !== Number(plan.render.pages)) return false;
  return entry.pages.every((page) => existsSync(path.join(options.out, plan.entry.id, page.file)));
}

async function main() {
  mkdirSync(options.out, { recursive: true });
  const indexes = await loadIndexes();
  log(
    `index rows: renders=${indexes.renders.length}, documents=${indexes.documentByPath.size}` +
      (indexes.pageRows ? `, pages=${indexes.pageRows}` : ""),
  );

  const cases = discoverCases();
  log(`cases: ${cases.length} DOCX under ${path.relative(REPO_ROOT, options.casesDir).split(path.sep).join("/")}`);

  const previous = existsSync(MANIFEST_PATH)
    ? JSON.parse(readFileSync(MANIFEST_PATH, "utf8").replace(/^\uFEFF/, ""))
    : { cases: {} };

  const manifest = {
    schemaVersion: 1,
    $comment:
      "Office page images for the DOCX fidelity corpus (L3 pixel reference). " +
      "Regenerate with tools/word-oracle/fetch-office-pages.mjs; output/ is git-ignored.",
    generatedAt: new Date().toISOString(),
    generator: "tools/word-oracle/fetch-office-pages.mjs",
    dpi: DPI,
    pageFilePattern: "page-0001.png",
    dataset: {
      id: DATASET_ID,
      subset: DATASET_SUBSET,
      licence: "Apache-2.0 (see index/documents.csv and the subset NOTICE.md)",
      reference: "Microsoft 365 Word on Windows; page images drawn by Office",
      source: DATASET,
      indexes: Object.fromEntries(
        Object.entries(indexes.files)
          .filter(([, file]) => file)
          .map(([name, file]) => [
            name,
            { url: `${DATASET}/index/${name}.csv`, bytes: file.bytes, sha256: file.sha256 },
          ]),
      ),
    },
    cases: {},
    skipped: [],
    summary: {},
  };

  const plans = [];
  for (const entry of cases) {
    const plan = planCase(entry, indexes);
    if (plan.reason) {
      manifest.skipped.push({ case: entry.id, reason: plan.reason });
      log(`skip ${entry.id}: ${plan.reason}`);
      continue;
    }
    plans.push(plan);
  }

  // Group by tar so each tar is fetched and unpacked once, however many cases it holds.
  const byShard = new Map();
  for (const plan of plans) {
    if (!byShard.has(plan.render.shard)) byShard.set(plan.render.shard, []);
    byShard.get(plan.render.shard).push(plan);
  }

  const covered = new Map();
  const tarsFetched = [];
  for (const [shard, group] of [...byShard.entries()].sort()) {
    const pending = group.filter((plan) => !caseIsCurrent(plan, previous));
    const unchanged = group.length - pending.length;
    if (pending.length === 0) {
      log(`tar ${shard}: ${unchanged} case(s) already up to date, nothing to download`);
      for (const plan of group) covered.set(plan.entry.id, previous.cases[plan.entry.id]);
      continue;
    }

    log(`tar ${shard}: ${pending.length} case(s) to extract, ${unchanged} up to date`);
    const url = `${DATASET}/${shard}`;
    const tarPath = path.join(TAR_DIR, path.basename(shard));
    let size = 0;
    try {
      size = existsSync(tarPath) && !options.refreshTars ? statSync(tarPath).size : await remoteSize(url);
    } catch (error) {
      warn(`could not size ${shard}: ${error.message}`);
    }
    if (size > options.maxTarMb * 1024 * 1024) {
      for (const plan of pending) {
        const reason = `tar ${shard} is ${formatBytes(size)}, above --max-tar-mb ${options.maxTarMb}`;
        manifest.skipped.push({ case: plan.entry.id, reason });
        log(`skip ${plan.entry.id}: ${reason}`);
      }
      continue;
    }

    const tar = await fetchToFile(url, tarPath, { refresh: options.refreshTars, label: path.basename(shard) });
    const listing = runTar(["-tf", tar.path]).stdout.split(/\r?\n/).filter(Boolean);
    const memberSet = new Set(listing);

    const workDir = path.join(TMP_DIR, path.basename(shard).replace(/\.tar$/, ""));
    rmSync(workDir, { recursive: true, force: true });
    mkdirSync(workDir, { recursive: true });

    const members = [];
    for (const plan of pending) {
      const prefix = plan.render.member_prefix;
      const wanted = (
        plan.expectedPages?.length
          ? plan.expectedPages.map((page) => page.member)
          : listing.filter((member) => member.startsWith(prefix) && /page-\d+\.png$/i.test(member))
      ).filter((member) => memberSet.has(member));
      if (wanted.length === 0) {
        const reason = `no page members for ${prefix} inside ${shard}`;
        manifest.skipped.push({ case: plan.entry.id, reason });
        log(`skip ${plan.entry.id}: ${reason}`);
        continue;
      }
      plan.members = wanted;
      members.push(...wanted);
    }

    if (members.length > 0) {
      log(`  extracting ${members.length} member(s) from ${path.basename(shard)}`);
      const result = runTar(["-xf", tar.path, "-C", workDir, ...members], { allowFailure: true });
      const missing = pending.filter((plan) =>
        plan.members?.some((member) => !existsSync(path.join(workDir, ...member.split("/")))),
      );
      if (missing.length > 0) {
        warn(
          `tar ${path.basename(shard)}: ${missing.length} case(s) incomplete after member extraction ` +
            `(tar exit ${result.status}); unpacking the whole tar instead`,
        );
        runTar(["-xf", tar.path, "-C", workDir]);
      }
    }

    for (const plan of pending) {
      if (plan.members?.some((member) => !existsSync(path.join(workDir, ...member.split("/"))))) {
        const reason = `tar ${shard} does not provide every page (status=${plan.render.status})`;
        manifest.skipped.push({ case: plan.entry.id, reason });
        log(`skip ${plan.entry.id}: ${reason}`);
        continue;
      }
      const entry = writeCasePages(plan, workDir, tar);
      covered.set(plan.entry.id, entry);
      const mismatched = entry.pages.filter((page) => page.matchesIndex === false).length;
      log(
        `  ${plan.entry.id}: ${entry.pages.length} page(s), ${plan.render.method}` +
          (mismatched ? `, ${mismatched} page hash mismatch(es)` : ""),
      );
    }

    rmSync(workDir, { recursive: true, force: true });
    tarsFetched.push({ shard, bytes: tar.bytes, cases: pending.length });
  }

  // Keep entries for cases this run did not touch (e.g. a --cases subset), but
  // only while the pages and the DOCX they came from are still on disk.
  for (const [id, entry] of Object.entries(previous.cases ?? {})) {
    if (covered.has(id) || !entry.pages?.length || !entry.docx?.sha256) continue;
    const caseDir = path.join(options.out, id);
    if (!entry.pages.every((page) => existsSync(path.join(caseDir, page.file)))) continue;
    const docxPath = path.join(options.casesDir, `${id}.docx`);
    if (!existsSync(docxPath)) continue;
    if (sha256Of(readFileSync(docxPath)) !== entry.docx.sha256) continue;
    covered.set(id, entry);
  }
  manifest.cases = Object.fromEntries([...covered.entries()].sort(([a], [b]) => a.localeCompare(b)));
  manifest.skipped.sort((a, b) => a.case.localeCompare(b.case));

  const allPages = Object.values(manifest.cases).flatMap((entry) => entry.pages);
  const byMethod = {};
  for (const entry of Object.values(manifest.cases)) {
    byMethod[entry.render.method] = (byMethod[entry.render.method] ?? 0) + 1;
  }
  // Which tars back the pages on disk, not just the ones fetched by this run.
  const shards = new Map();
  for (const entry of Object.values(manifest.cases)) {
    const id = entry.render.shard;
    if (!shards.has(id)) shards.set(id, { shard: id, bytes: entry.render.shardBytes, cases: 0 });
    shards.get(id).cases += 1;
  }
  manifest.summary = {
    cases: Object.keys(manifest.cases).length,
    pages: allPages.length,
    byMethod,
    shards: [...shards.values()].sort((a, b) => a.shard.localeCompare(b.shard)),
    fetchedThisRun: tarsFetched,
    skipped: manifest.skipped.length,
    pageHashMismatches: allPages.filter((page) => page.matchesIndex === false).length,
  };

  writeFileSync(MANIFEST_PATH, `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
  log(
    `\nmanifest: ${path.relative(REPO_ROOT, MANIFEST_PATH).split(path.sep).join("/")} ` +
      `(${manifest.summary.cases} case(s), ${allPages.length} page(s), ${JSON.stringify(byMethod)})`,
  );
  if (manifest.skipped.length > 0) {
    log(`skipped ${manifest.skipped.length}: ${manifest.skipped.map((item) => item.case).join(", ")}`);
  }

  if (options.verify > 0) await verifyCases(manifest, options.verify);
  if (options.json) {
    console.log(JSON.stringify({ summary: manifest.summary, skipped: manifest.skipped }, null, 2));
  }
}

/* ----------------------------------------------------------------- verifying */

/** Deterministic sample: a seeded xorshift shuffle, so a seed reproduces a report. */
function sampleIds(ids, count, seed) {
  const pool = [...ids];
  let state = (seed ?? Date.now()) >>> 0 || 1;
  const next = () => {
    state ^= state << 13;
    state >>>= 0;
    state ^= state >>> 17;
    state ^= state << 5;
    state >>>= 0;
    return state;
  };
  for (let i = pool.length - 1; i > 0; i -= 1) {
    const j = next() % (i + 1);
    [pool[i], pool[j]] = [pool[j], pool[i]];
  }
  return pool.slice(0, Math.min(count, pool.length));
}

/**
 * Check that fetched pages really are pages: a 150 dpi page box and enough ink
 * to rule out an all-white render. Writes verify-report.json beside the manifest.
 */
async function verifyCases(manifest, count) {
  const ids = sampleIds(Object.keys(manifest.cases), count, options.seed);
  log(`\nverifying ${ids.length} random case(s) (seed ${options.seed ?? "time"}): ${ids.join(", ")}`);
  const report = {
    generatedAt: new Date().toISOString(),
    dpi: DPI,
    expectedBoxes: CANONICAL_BOXES.map(([width, height]) => ({ width, height })),
    note:
      "nonWhiteRatio counts pixels with any channel below 250, inkRatio below 200. " +
      "An all-white render gives 0 for both; sparsePages counts pages under 0.1% " +
      "non-white, which is usually a page number on an otherwise empty page.",
    cases: [],
  };
  let blankPages = 0;
  let sparsePages = 0;
  for (const id of ids) {
    const entry = manifest.cases[id];
    const pages = [];
    for (const page of entry.pages) {
      const buffer = readFileSync(path.join(options.out, id, page.file));
      const info = pngInfo(buffer);
      let stats = null;
      let error = null;
      try {
        stats = imageStats(decodePng(buffer));
      } catch (problem) {
        error = problem.message;
      }
      const nearest = CANONICAL_BOXES.map(([width, height]) => ({
        width,
        height,
        delta: Math.abs(info.width - width) + Math.abs(info.height - height),
      })).sort((a, b) => a.delta - b.delta)[0];
      const blank = stats ? stats.nonWhiteRatio === 0 : null;
      // A page carrying only a page number is real Office output, but a pixel
      // diff on it is trivially satisfied, so it is worth calling out.
      const sparse = stats ? stats.nonWhiteRatio > 0 && stats.nonWhiteRatio < 0.001 : null;
      if (blank) blankPages += 1;
      if (sparse) sparsePages += 1;
      pages.push({
        file: page.file,
        bytes: buffer.length,
        width: info.width,
        height: info.height,
        orientation: info.width > info.height ? "landscape" : "portrait",
        nearestBox: { width: nearest.width, height: nearest.height, delta: nearest.delta },
        nonWhiteRatio: stats ? Number(stats.nonWhiteRatio.toFixed(6)) : null,
        inkRatio: stats ? Number(stats.inkRatio.toFixed(6)) : null,
        meanLuma: stats ? Number(stats.meanLuma.toFixed(2)) : null,
        blank,
        sparse,
        error,
      });
      log(
        `  ${id} ${page.file}: ${info.width}x${info.height} ${formatBytes(buffer.length)} ` +
          (stats
            ? `non-white ${(stats.nonWhiteRatio * 100).toFixed(2)}% ` +
              `ink ${(stats.inkRatio * 100).toFixed(2)}% luma ${stats.meanLuma.toFixed(1)}`
            : `pixels unreadable: ${error}`) +
          (nearest.delta === 0
            ? ` [exact ${nearest.width}x${nearest.height} @150dpi]`
            : ` [${nearest.delta}px off ${nearest.width}x${nearest.height}]`),
      );
    }
    report.cases.push({ case: id, method: entry.render.method, pageCount: entry.pages.length, pages });
  }
  report.blankPages = blankPages;
  report.sparsePages = sparsePages;
  const reportPath = path.join(options.out, "verify-report.json");
  writeFileSync(reportPath, `${JSON.stringify(report, null, 2)}\n`, "utf8");
  log(
    `verify: ${blankPages === 0 ? "no blank pages" : `${blankPages} blank page(s)`}, ` +
      `${sparsePages} sparse page(s); report at ` +
      path.relative(REPO_ROOT, reportPath).split(path.sep).join("/"),
  );
}

await main();

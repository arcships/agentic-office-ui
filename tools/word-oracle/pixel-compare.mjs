#!/usr/bin/env node
/**
 * Pixel-level page comparison for the L3 ("render fidelity") layer.
 *
 * Reference pages (150 dpi page images rendered from Word) and subject pages
 * (our viewer screenshots) are paired one-to-one by sorted file name. Every
 * page is first normalised into comparison-width x comparison-height: uniform
 * scale to fit, centred, white letterbox. The two normalised surfaces are then
 * compared pixel by pixel. All pixel work happens inside a headless chromium
 * page with canvas + ImageData, so this tool decodes PNG without a Node-side
 * decoder and adds no npm dependency (playwright/chromium are already dev
 * dependencies of this repo).
 *
 * Caveat on rasterisation: ink is a hard luma cut, so a reference rendered at
 * 150 dpi (1240 px wide) and a subject captured at 816 px do not land on the
 * same side of --ink-threshold once both are normalised. Per-block layout
 * structure is stable when both sides are rasterised at a comparable size;
 * for mixed-resolution pairs raise --ink-threshold (128 works well) or relax
 * --max-layout-structure-diff. Measured numbers are in the tool report.
 *
 * Usage:
 *   node tools/word-oracle/pixel-compare.mjs \
 *     --reference <png-dir|page.png> --subject <png-dir|page.png> \
 *     [--out <json>] [--comparison-width 816] [--comparison-height 1056] \
 *     [--tolerance 18] [--ink-threshold 24] [--bands 12] [--grid 6] [--gate]
 *
 * Metric definitions (names match upstream extend-hq/react-docx):
 *
 *   meanAbsoluteDiff     Mean of |reference - subject| over every pixel and
 *                        every RGB channel, divided by 255. 0 = identical.
 *   rootMeanSquareDiff   sqrt(mean of squared per-channel differences) / 255.
 *                        Like meanAbsoluteDiff, but a few large errors dominate
 *                        it more, which is what a visibly wrong page looks like.
 *   mismatchRatio        Share of pixels whose worst channel difference is
 *                        greater than --tolerance (0..255). It answers "how much
 *                        of the page moved" and ignores sub-tolerance noise such
 *                        as antialiasing and edge dithering.
 *   layoutStructureDiff  Share of "ink blocks" whose ink/no-ink state differs
 *                        between reference and subject. Blocks are the --bands
 *                        full-width horizontal strips plus the --grid x --grid
 *                        cells covering the page. A block counts as inked when
 *                        more than 1% of its pixels are darker than
 *                        --ink-threshold (luma 0.299R + 0.587G + 0.114B). This
 *                        catches content in the wrong place, missing content and
 *                        extra content while tolerating small glyph differences.
 *                        bandStructureDiff and gridStructureDiff report the two
 *                        halves; layoutStructureDiff is their union.
 *
 * Exit codes: 0 pass (also report-only when --gate is absent), 1 gate failure
 * (--gate and at least one page over a threshold), 2 input unreadable, no PNG
 * pages found, or page count mismatch.
 */
import { chromium } from "playwright";
import { mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";

const TOOL = "tools/word-oracle/pixel-compare.mjs";

const DEFAULT_COMPARISON_WIDTH = 816;
const DEFAULT_COMPARISON_HEIGHT = 1056;
const DEFAULT_TOLERANCE = 18;
const DEFAULT_INK_THRESHOLD = 24;
const DEFAULT_BANDS = 12;
const DEFAULT_GRID = 6;

/** A block is inked when more than this share of its pixels is darker than ink-threshold. */
const INK_BLOCK_MIN_RATIO = 0.01;

const DEFAULT_THRESHOLDS = Object.freeze({
  maxMeanAbsoluteDiff: 0.04,
  maxRootMeanSquareDiff: 0.09,
  maxMismatchRatio: 0.12,
  maxLayoutStructureDiff: 0.025,
});

const METRICS = [
  "meanAbsoluteDiff",
  "rootMeanSquareDiff",
  "mismatchRatio",
  "layoutStructureDiff",
];

const THRESHOLD_FOR_METRIC = {
  meanAbsoluteDiff: "maxMeanAbsoluteDiff",
  rootMeanSquareDiff: "maxRootMeanSquareDiff",
  mismatchRatio: "maxMismatchRatio",
  layoutStructureDiff: "maxLayoutStructureDiff",
};

function usageText() {
  return [
    "usage: node " + TOOL + " --reference <png-dir|page.png> --subject <png-dir|page.png>",
    "         [--out <json>] [--comparison-width 816] [--comparison-height 1056]",
    "         [--tolerance 18] [--ink-threshold 24] [--bands 12] [--grid 6]",
    "         [--max-mean-absolute-diff 0.04] [--max-root-mean-square-diff 0.09]",
    "         [--max-mismatch-ratio 0.12] [--max-layout-structure-diff 0.025] [--gate]",
  ].join("\n");
}

function usage() {
  console.log(usageText());
}

/** Exit 2: unreadable input, no pages, page count mismatch, bad usage. */
function fail(message) {
  console.error(message);
  process.exit(2);
}

function parseArgs(argv) {
  const options = {
    comparisonWidth: DEFAULT_COMPARISON_WIDTH,
    comparisonHeight: DEFAULT_COMPARISON_HEIGHT,
    tolerance: DEFAULT_TOLERANCE,
    inkThreshold: DEFAULT_INK_THRESHOLD,
    bands: DEFAULT_BANDS,
    grid: DEFAULT_GRID,
    gate: false,
    thresholds: { ...DEFAULT_THRESHOLDS },
  };

  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const value = () => {
      const next = argv[++i];
      if (next === undefined) fail("missing value for " + arg);
      return next;
    };
    const number = () => {
      const raw = value();
      const parsed = Number(raw);
      if (!Number.isFinite(parsed)) fail(arg + " expects a number, got " + JSON.stringify(raw));
      return parsed;
    };

    switch (arg) {
      case "--reference": options.reference = value(); break;
      case "--subject": options.subject = value(); break;
      case "--out": options.out = value(); break;
      case "--comparison-width": options.comparisonWidth = number(); break;
      case "--comparison-height": options.comparisonHeight = number(); break;
      case "--tolerance": options.tolerance = number(); break;
      case "--ink-threshold": options.inkThreshold = number(); break;
      case "--bands": options.bands = number(); break;
      case "--grid": options.grid = number(); break;
      case "--max-mean-absolute-diff": options.thresholds.maxMeanAbsoluteDiff = number(); break;
      case "--max-root-mean-square-diff": options.thresholds.maxRootMeanSquareDiff = number(); break;
      case "--max-mismatch-ratio": options.thresholds.maxMismatchRatio = number(); break;
      case "--max-layout-structure-diff": options.thresholds.maxLayoutStructureDiff = number(); break;
      case "--gate": options.gate = true; break;
      case "-h":
      case "--help": options.help = true; break;
      default: fail("unknown argument: " + arg + "\n" + usageText());
    }
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
if (options.help) {
  usage();
  process.exit(0);
}
if (!options.reference || !options.subject) {
  fail("--reference and --subject are required\n" + usageText());
}

const INTEGER_OPTIONS = [
  ["--comparison-width", "comparisonWidth"],
  ["--comparison-height", "comparisonHeight"],
  ["--bands", "bands"],
  ["--grid", "grid"],
];
for (const [flag, key] of INTEGER_OPTIONS) {
  if (!Number.isInteger(options[key]) || options[key] < 1) {
    fail(flag + " must be a positive integer, got " + options[key]);
  }
}
if (options.tolerance < 0 || options.tolerance > 255) fail("--tolerance must be within 0..255");
if (options.inkThreshold < 0 || options.inkThreshold > 255) fail("--ink-threshold must be within 0..255");
for (const [key, limit] of Object.entries(options.thresholds)) {
  if (!(limit >= 0 && limit <= 1)) fail("threshold " + key + " must be within 0..1, got " + limit);
}

/**
 * Natural, case-insensitive file name order so that page-2.png sorts before
 * page-10.png; ties fall back to a plain code-unit comparison for determinism.
 */
function compareNames(left, right) {
  const chunks = (name) => name.toLowerCase().match(/\d+|\D+/g) ?? [];
  const a = chunks(left);
  const b = chunks(right);
  const shared = Math.min(a.length, b.length);
  for (let i = 0; i < shared; i += 1) {
    const x = a[i];
    const y = b[i];
    if (x === y) continue;
    if (/^\d+$/.test(x) && /^\d+$/.test(y)) {
      const delta = Number(x) - Number(y);
      if (delta !== 0) return delta;
      continue;
    }
    return x < y ? -1 : 1;
  }
  if (a.length !== b.length) return a.length - b.length;
  return left < right ? -1 : left > right ? 1 : 0;
}

function collectPages(inputPath, label) {
  const resolved = path.resolve(inputPath);
  let stats;
  try {
    stats = statSync(resolved);
  } catch (error) {
    fail(label + " unreadable: " + resolved + "\n" + error.message);
  }

  if (stats.isDirectory()) {
    let entries;
    try {
      entries = readdirSync(resolved);
    } catch (error) {
      fail(label + " directory unreadable: " + resolved + "\n" + error.message);
    }
    const pages = entries
      .filter((name) => /\.png$/i.test(name))
      .sort(compareNames)
      .map((name) => path.join(resolved, name));
    if (pages.length === 0) fail(label + " directory holds no PNG page: " + resolved);
    return pages;
  }

  if (!stats.isFile()) fail(label + " is neither a file nor a directory: " + resolved);
  if (!/\.png$/i.test(resolved)) fail(label + " is not a PNG page: " + resolved);
  return [resolved];
}

/**
 * PNG bytes travel to the browser as a data URL: no file:// origin juggling and
 * no CORS flags, and the decoded pixels are identical either way.
 */
function readAsDataUrl(filePath, label) {
  let buffer;
  try {
    buffer = readFileSync(filePath);
  } catch (error) {
    fail(label + " unreadable: " + filePath + "\n" + error.message);
  }
  if (buffer.length === 0) fail(label + " is empty: " + filePath);
  return "data:image/png;base64," + buffer.toString("base64");
}

function round(value, digits = 6) {
  if (!Number.isFinite(value)) return null;
  const factor = 10 ** digits;
  return Math.round(value * factor) / factor;
}

function portable(filePath) {
  return path.relative(process.cwd(), filePath).split(path.sep).join("/");
}

/**
 * Runs inside the chromium page. Self-contained: playwright serialises this
 * function, so it may not close over module scope. Paints both pages onto a
 * comparison-sized white canvas (aspect-preserving scale, centred) and reduces
 * them to the four metrics plus the ink-block bookkeeping behind
 * layoutStructureDiff.
 */
async function comparePair(input) {
  const { reference, subject, width, height, tolerance, inkThreshold, bands, grid } = input;

  const decode = async (source, label) => {
    const image = new Image();
    image.src = source;
    try {
      await image.decode();
    } catch (error) {
      const detail = error && error.message ? error.message : String(error);
      throw new Error(label + " could not be decoded: " + detail);
    }
    if (!image.naturalWidth || !image.naturalHeight) throw new Error(label + " decoded to an empty bitmap");
    return image;
  };

  const canvas = document.createElement("canvas");
  canvas.width = width;
  canvas.height = height;
  const context = canvas.getContext("2d", { willReadFrequently: true });
  if (!context) throw new Error("2d canvas context unavailable");

  const paint = (image) => {
    context.setTransform(1, 0, 0, 1, 0, 0);
    context.fillStyle = "#ffffff";
    context.fillRect(0, 0, width, height);
    const scale = Math.min(width / image.naturalWidth, height / image.naturalHeight);
    const drawnWidth = image.naturalWidth * scale;
    const drawnHeight = image.naturalHeight * scale;
    context.imageSmoothingEnabled = true;
    context.imageSmoothingQuality = "high";
    context.drawImage(image, (width - drawnWidth) / 2, (height - drawnHeight) / 2, drawnWidth, drawnHeight);
    return { pixels: context.getImageData(0, 0, width, height).data, scale };
  };

  const [referenceImage, subjectImage] = await Promise.all([
    decode(reference, "reference page"),
    decode(subject, "subject page"),
  ]);
  const referenceSource = paint(referenceImage);
  const subjectSource = paint(subjectImage);
  const ref = referenceSource.pixels;
  const sub = subjectSource.pixels;

  // Band / grid membership is resolved once per row and per column.
  const bandOfRow = new Int32Array(height);
  const bandTotal = new Float64Array(bands);
  for (let band = 0; band < bands; band += 1) {
    const from = Math.floor((band * height) / bands);
    const to = Math.floor(((band + 1) * height) / bands);
    for (let y = from; y < to; y += 1) bandOfRow[y] = band;
    bandTotal[band] = (to - from) * width;
  }

  const gridRowOf = new Int32Array(height);
  const gridColumnOf = new Int32Array(width);
  const gridRowHeight = new Float64Array(grid);
  const gridColumnWidth = new Float64Array(grid);
  for (let row = 0; row < grid; row += 1) {
    const from = Math.floor((row * height) / grid);
    const to = Math.floor(((row + 1) * height) / grid);
    for (let y = from; y < to; y += 1) gridRowOf[y] = row;
    gridRowHeight[row] = to - from;
  }
  for (let column = 0; column < grid; column += 1) {
    const from = Math.floor((column * width) / grid);
    const to = Math.floor(((column + 1) * width) / grid);
    for (let x = from; x < to; x += 1) gridColumnOf[x] = column;
    gridColumnWidth[column] = to - from;
  }

  const cellCount = grid * grid;
  const cellTotal = new Float64Array(cellCount);
  for (let row = 0; row < grid; row += 1) {
    for (let column = 0; column < grid; column += 1) {
      cellTotal[row * grid + column] = gridRowHeight[row] * gridColumnWidth[column];
    }
  }

  const bandInkReference = new Float64Array(bands);
  const bandInkSubject = new Float64Array(bands);
  const cellInkReference = new Float64Array(cellCount);
  const cellInkSubject = new Float64Array(cellCount);

  let sumAbsolute = 0;
  let sumSquared = 0;
  let mismatchedPixels = 0;
  const pixelCount = width * height;

  for (let y = 0; y < height; y += 1) {
    const band = bandOfRow[y];
    const cellRowOffset = gridRowOf[y] * grid;
    for (let x = 0; x < width; x += 1) {
      const offset = (y * width + x) * 4;
      const dr = ref[offset] - sub[offset];
      const dg = ref[offset + 1] - sub[offset + 1];
      const db = ref[offset + 2] - sub[offset + 2];
      const ar = dr < 0 ? -dr : dr;
      const ag = dg < 0 ? -dg : dg;
      const ab = db < 0 ? -db : db;

      sumAbsolute += ar + ag + ab;
      sumSquared += dr * dr + dg * dg + db * db;
      if (ar > tolerance || ag > tolerance || ab > tolerance) mismatchedPixels += 1;

      const cell = cellRowOffset + gridColumnOf[x];

      const lumaReference = 0.299 * ref[offset] + 0.587 * ref[offset + 1] + 0.114 * ref[offset + 2];
      if (lumaReference < inkThreshold) {
        bandInkReference[band] += 1;
        cellInkReference[cell] += 1;
      }
      const lumaSubject = 0.299 * sub[offset] + 0.587 * sub[offset + 1] + 0.114 * sub[offset + 2];
      if (lumaSubject < inkThreshold) {
        bandInkSubject[band] += 1;
        cellInkSubject[cell] += 1;
      }
    }
  }

  const inked = (ink, total) => total > 0 && ink / total > 0.01;

  let bandMismatches = 0;
  for (let band = 0; band < bands; band += 1) {
    if (inked(bandInkReference[band], bandTotal[band]) !== inked(bandInkSubject[band], bandTotal[band])) {
      bandMismatches += 1;
    }
  }

  let cellMismatches = 0;
  for (let cell = 0; cell < cellCount; cell += 1) {
    if (inked(cellInkReference[cell], cellTotal[cell]) !== inked(cellInkSubject[cell], cellTotal[cell])) {
      cellMismatches += 1;
    }
  }

  const referenceInk = bandInkReference.reduce((total, ink) => total + ink, 0);
  const subjectInk = bandInkSubject.reduce((total, ink) => total + ink, 0);
  const blockCount = bands + cellCount;

  return {
    referenceSize: { width: referenceImage.naturalWidth, height: referenceImage.naturalHeight },
    subjectSize: { width: subjectImage.naturalWidth, height: subjectImage.naturalHeight },
    comparisonSize: { width, height },
    scale: { reference: referenceSource.scale, subject: subjectSource.scale },
    inkRatio: {
      reference: referenceInk / pixelCount,
      subject: subjectInk / pixelCount,
    },
    metrics: {
      meanAbsoluteDiff: sumAbsolute / (pixelCount * 3) / 255,
      rootMeanSquareDiff: Math.sqrt(sumSquared / (pixelCount * 3)) / 255,
      mismatchRatio: mismatchedPixels / pixelCount,
      layoutStructureDiff: (bandMismatches + cellMismatches) / blockCount,
      bandStructureDiff: bandMismatches / bands,
      gridStructureDiff: cellMismatches / cellCount,
    },
    blocks: {
      bands,
      gridCells: cellCount,
      bandMismatches,
      cellMismatches,
      blockMismatches: bandMismatches + cellMismatches,
      blockCount,
    },
  };
}

const referencePages = collectPages(options.reference, "reference");
const subjectPages = collectPages(options.subject, "subject");
if (referencePages.length !== subjectPages.length) {
  fail(
    "page count mismatch: reference has " + referencePages.length
      + ", subject has " + subjectPages.length
      + "; pages are paired one-to-one by sorted file name, so both sides need the same number of pages",
  );
}

const referenceSources = referencePages.map((filePath) => readAsDataUrl(filePath, "reference page"));
const subjectSources = subjectPages.map((filePath) => readAsDataUrl(filePath, "subject page"));

const pages = [];
let fatal = null;

let browser = null;
try {
  browser = await chromium.launch({ headless: true });
} catch (error) {
  fail("chromium unavailable: " + error.message);
}

try {
  const context = await browser.newContext({ deviceScaleFactor: 1 });
  const page = await context.newPage();

  for (let index = 0; index < referencePages.length; index += 1) {
    const referencePage = referencePages[index];
    const subjectPage = subjectPages[index];
    let result;
    try {
      result = await page.evaluate(comparePair, {
        reference: referenceSources[index],
        subject: subjectSources[index],
        width: options.comparisonWidth,
        height: options.comparisonHeight,
        tolerance: options.tolerance,
        inkThreshold: options.inkThreshold,
        bands: options.bands,
        grid: options.grid,
      });
    } catch (error) {
      throw new Error(
        "page " + (index + 1) + " (" + path.basename(referencePage) + " vs " + path.basename(subjectPage)
          + ") failed: " + String(error.message).split("\n")[0],
      );
    }

    const pageFailures = [];
    for (const metric of METRICS) {
      const limit = options.thresholds[THRESHOLD_FOR_METRIC[metric]];
      if (result.metrics[metric] > limit) {
        pageFailures.push(metric + "=" + round(result.metrics[metric]) + " > " + limit);
      }
    }

    pages.push({
      page: index + 1,
      reference: portable(referencePage),
      subject: portable(subjectPage),
      referenceSize: result.referenceSize,
      subjectSize: result.subjectSize,
      comparisonSize: result.comparisonSize,
      scale: { reference: round(result.scale.reference), subject: round(result.scale.subject) },
      inkRatio: { reference: round(result.inkRatio.reference), subject: round(result.inkRatio.subject) },
      metrics: {
        meanAbsoluteDiff: round(result.metrics.meanAbsoluteDiff),
        rootMeanSquareDiff: round(result.metrics.rootMeanSquareDiff),
        mismatchRatio: round(result.metrics.mismatchRatio),
        layoutStructureDiff: round(result.metrics.layoutStructureDiff),
        bandStructureDiff: round(result.metrics.bandStructureDiff),
        gridStructureDiff: round(result.metrics.gridStructureDiff),
      },
      blocks: result.blocks,
      failures: pageFailures,
    });
  }
} catch (error) {
  fatal = error;
} finally {
  await browser.close();
}

if (fatal) fail(fatal.message);

const failures = [];
for (const pageRow of pages) {
  for (const failure of pageRow.failures) {
    failures.push("page " + pageRow.page + ": " + failure);
  }
}

const summary = {
  pageCount: pages.length,
  metrics: {},
  pagesOverThreshold: pages.filter((pageRow) => pageRow.failures.length > 0).length,
};

for (const metric of METRICS) {
  const values = pages.map((pageRow) => pageRow.metrics[metric]);
  const mean = values.reduce((total, value) => total + value, 0) / values.length;
  const maximum = Math.max(...values);
  summary.metrics[metric] = {
    mean: round(mean),
    max: round(maximum),
    min: round(Math.min(...values)),
    worstPage: pages[values.indexOf(maximum)].page,
    threshold: options.thresholds[THRESHOLD_FOR_METRIC[metric]],
  };
}

const exitCode = options.gate && failures.length > 0 ? 1 : 0;

const definitions = {
  meanAbsoluteDiff: "mean |reference - subject| over all pixels and RGB channels, divided by 255",
  rootMeanSquareDiff: "sqrt(mean squared per-channel difference) / 255",
  mismatchRatio: "share of pixels whose worst channel difference exceeds tolerance=" + options.tolerance,
  layoutStructureDiff:
    "share of ink blocks that disagree across " + options.bands + " bands + " + options.grid
    + "x" + options.grid + " grid; a block is inked when more than "
    + INK_BLOCK_MIN_RATIO * 100 + "% of its pixels is darker than ink-threshold=" + options.inkThreshold,
};

function fixed(value, digits) {
  return Number.isFinite(value) ? value.toFixed(digits) : "n/a";
}

console.log(
  pages.length + " page(s) | " + options.comparisonWidth + "x" + options.comparisonHeight
    + " | tolerance " + options.tolerance + " | ink < " + options.inkThreshold
    + " | bands " + options.bands + " | grid " + options.grid + "x" + options.grid,
);

for (const pageRow of pages) {
  const metrics = pageRow.metrics;
  console.log("page " + pageRow.page + "  " + pageRow.reference + "  vs  " + pageRow.subject);
  console.log(
    "  " + pageRow.referenceSize.width + "x" + pageRow.referenceSize.height + " / "
      + pageRow.subjectSize.width + "x" + pageRow.subjectSize.height
      + " -> " + pageRow.comparisonSize.width + "x" + pageRow.comparisonSize.height
      + " (scale " + fixed(pageRow.scale.reference, 3) + " / " + fixed(pageRow.scale.subject, 3) + ")",
  );
  console.log(
    "  meanAbs " + fixed(metrics.meanAbsoluteDiff, 6)
      + "  rms " + fixed(metrics.rootMeanSquareDiff, 6)
      + "  mismatch " + fixed(metrics.mismatchRatio, 6)
      + "  layout " + fixed(metrics.layoutStructureDiff, 6)
      + "  (band " + fixed(metrics.bandStructureDiff, 4) + ", grid " + fixed(metrics.gridStructureDiff, 4) + ")",
  );
  if (pageRow.failures.length > 0) console.log("  FAIL: " + pageRow.failures.join("; "));
}

console.log("summary");
for (const metric of METRICS) {
  const row = summary.metrics[metric];
  console.log(
    "  " + metric.padEnd(20) + " mean " + fixed(row.mean, 6) + "  max " + fixed(row.max, 6)
      + "  (page " + row.worstPage + ")  threshold " + row.threshold,
  );
}

if (failures.length === 0) {
  console.log(options.gate ? "PASS (gate)" : "PASS (report-only)");
} else if (options.gate) {
  console.log("FAIL (gate): " + failures.length + " threshold breach(es)");
} else {
  console.log("REPORT-ONLY: " + failures.length + " threshold breach(es), exiting 0");
}

if (options.out) {
  const outPath = path.resolve(options.out);
  try {
    mkdirSync(path.dirname(outPath), { recursive: true });
    writeFileSync(
      outPath,
      JSON.stringify(
        {
          tool: TOOL,
          generatedAt: new Date().toISOString(),
          options: {
            reference: options.reference,
            subject: options.subject,
            comparisonWidth: options.comparisonWidth,
            comparisonHeight: options.comparisonHeight,
            tolerance: options.tolerance,
            inkThreshold: options.inkThreshold,
            bands: options.bands,
            grid: options.grid,
            gate: options.gate,
          },
          thresholds: options.thresholds,
          definitions,
          pages,
          summary,
          failures,
          exitCode,
        },
        null,
        2,
      ),
      "utf8",
    );
    console.log("wrote " + portable(outPath));
  } catch (error) {
    fail("cannot write report " + outPath + "\n" + error.message);
  }
}

// Set the code and let Node flush stdout: process.exit() can truncate a
// piped report on Windows.
process.exitCode = exitCode;

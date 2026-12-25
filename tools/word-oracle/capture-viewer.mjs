#!/usr/bin/env node
/**
 * Capture our own viewer geometry for a fidelity case, in the shape
 * compare-oracle.mjs consumes (see tools/word-oracle/README.md).
 *
 * The viewer virtualizes pages: only the mounted window exists in the DOM, so
 * the capture scrolls the document root end to end and accumulates every page
 * snapshot. Paragraph anchors are taken relative to their own page surface,
 * which keeps them valid regardless of scroll position.
 *
 * Usage:
 *   node tools/word-oracle/capture-viewer.mjs --case chinese-mixed \
 *     [--docx tests/fidelity-corpus/sources/chinese-mixed.docx] \
 *     [--base-url http://localhost:5173] [--out output/fidelity/chinese-mixed/viewer.json]
 */
import { chromium } from "playwright";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";

function parseArgs(argv) {
  const options = {
    route: "/docx-viewer",
    baseUrl: process.env.FIDELITY_BASE_URL ?? "http://localhost:5173",
    viewport: "1440x900",
    timeout: 180000,
    settle: 150,
  };
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i];
    const value = () => argv[++i];
    switch (arg) {
      case "--case": options.caseId = value(); break;
      case "--docx": options.docx = value(); break;
      case "--base-url": options.baseUrl = value(); break;
      case "--route": options.route = value(); break;
      case "--out": options.out = value(); break;
      case "--viewport": options.viewport = value(); break;
      case "--timeout": options.timeout = Number(value()); break;
      case "--settle": options.settle = Number(value()); break;
      case "--screenshots": options.screenshots = value(); break;
      case "--inject-style": options.injectStyle = value(); break;
      case "--revision-display": options.revisionDisplay = value(); break;
      case "--device-scale-factor": options.deviceScaleFactor = Number(value()); break;
      case "-h":
      case "--help": options.help = true; break;
      default: throw new Error(`unknown argument: ${arg}`);
    }
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
if (options.help || !options.caseId) {
  console.log("usage: node tools/word-oracle/capture-viewer.mjs --case <id> [--docx <path>] [--base-url <url>] [--out <path>]");
  process.exit(options.help ? 0 : 2);
}

const defaultCandidates = [
  `tests/fidelity-corpus/sources/${options.caseId}.docx`,
  `tests/fidelity-corpus/sources/external/${options.caseId}.docx`,
  `apps/demo/public/samples/${options.caseId}.docx`,
  `test-data/corpus/${options.caseId}.docx`,
];
const resolvedDocx = options.docx ?? defaultCandidates.find((candidate) => existsSync(candidate));
const docxPath = path.resolve(resolvedDocx ?? defaultCandidates[0]);
if (!existsSync(docxPath)) {
  console.error(`missing docx: ${docxPath}`);
  process.exit(2);
}
const outPath = path.resolve(options.out ?? `output/fidelity/${options.caseId}/viewer.json`);
const [viewportWidth, viewportHeight] = options.viewport.split("x").map(Number);

/**
 * Runs in the page. Scrolls the whole document, accumulating one snapshot per
 * page index because only the virtualized window is mounted at any moment.
 */
async function scanPages({ settle, timeout }) {
  const sleep = (ms) => new Promise((resolve) => setTimeout(resolve, ms));
  const deadline = Date.now() + timeout;
  const surfaces = new Map();
  let zeroBased = null;

  // Body paragraphs and table-cell paragraphs share the main story; header and
  // footer paragraphs are separate stories in Word and must not be mixed in.
  const MAIN_HOSTS = [
    '[data-testid="editor-paragraph"]',
    '[data-docx-table-cell-paragraph-host="true"]',
  ].join(",");
  const FURNITURE_HOSTS = {
    header: "[data-docx-page-header]",
    footer: "[data-docx-page-footer]",
  };

  const anchorOf = (host, surfaceRect) => {
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const value = node.nodeValue ?? "";
      if (!value.trim()) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      const rects = [...range.getClientRects()].filter((candidate) => candidate.width > 0 && candidate.height > 0);
      if (rects.length === 0) continue;
      // Word oracle xPt is the paragraph box left edge (indents/alignment not
      // included); the text run start differs for indented or right-aligned
      // paragraphs. y stays the first text line top.
      const hostRect = host.getBoundingClientRect();
      let xPx = hostRect.left - surfaceRect.left;
      // Word oracle x for a numbered paragraph is the first text character
      // after the numbering label (SA8000: 66 vs box left 38).
      const labelEl = host.querySelector("[data-docx-numbering-label]");
      if (labelEl) {
        const inner = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
        for (let node2 = inner.nextNode(); node2; node2 = inner.nextNode()) {
          if (labelEl.contains(node2)) continue;
          if (!(node2.nodeValue ?? "").trim()) continue;
          const range2 = document.createRange();
          range2.selectNodeContents(node2);
          const rects2 = [...range2.getClientRects()].filter((c) => c.width > 0 && c.height > 0);
          if (rects2.length > 0) { xPx = rects2[0].left - surfaceRect.left; break; }
        }
      }
      return {
        xPx,
        yPx: rects[0].top - surfaceRect.top,
      };
    }
    return { xPx: null, yPx: null };
  };

  /**
   * One rect per rendered line box. The browser returns a rect per line for a
   * block range, which is exactly the line geometry Word reports per text line —
   * this is the dimension neither we nor upstream had.
   */
  const lineRectsOf = (host, surfaceRect) => {
    const byLine = new Map();
    // Walk text nodes so each visual line carries its own text. A text node's
    // lines have unequal character counts, so split by range geometry (binary
    // search on per-character rect tops) instead of equal chunks — equal
    // chunks mislabel line text ('ked as Annexure' in Confirmatory_Affidavit).
    const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
    for (let node = walker.nextNode(); node; node = walker.nextNode()) {
      const value = node.nodeValue ?? "";
      if (!value.trim()) continue;
      const rectAt = (idx) => {
        const r = document.createRange();
        r.setStart(node, idx);
        r.setEnd(node, Math.min(value.length, idx + 1));
        return r.getBoundingClientRect();
      };
      let pos = 0;
      while (pos < value.length) {
        const first = rectAt(pos);
        const lineTop = first.height > 0 ? first.top : null;
        const sameLine = (idx) => {
          // A collapsed/space char can report a zero-height rect; fall back to
          // the previous char rather than treating it as part of this line
          // (treating it as same-line jumped over line breaks mid-span).
          let r = rectAt(idx);
          if (r.height <= 0) r = rectAt(Math.max(0, idx - 1));
          if (r.height <= 0) return false;
          if (lineTop === null) return r.top <= first.top + 1.5;
          return r.top <= lineTop + 1.5;
        };
        let lo = pos;
        let hi = value.length;
        while (lo + 1 < hi) {
          const mid = (lo + hi) >> 1;
          if (sameLine(mid)) lo = mid; else hi = mid;
        }
        const end = lo + 1;
        const chunkText = value.slice(pos, end);
        const cr = document.createRange();
        cr.setStart(node, pos);
        cr.setEnd(node, end);
        const rect = cr.getBoundingClientRect();
        if (rect.width > 0 && rect.height > 0) {
          const key = Math.round((rect.top - surfaceRect.top) * 2) / 2;
          const current = byLine.get(key);
          if (!current) {
            byLine.set(key, {
              left: rect.left - surfaceRect.left,
              top: rect.top - surfaceRect.top,
              right: rect.right - surfaceRect.left,
              height: rect.height,
              text: chunkText,
            });
          } else {
            current.left = Math.min(current.left, rect.left - surfaceRect.left);
            current.right = Math.max(current.right, rect.right - surfaceRect.left);
            current.height = Math.max(current.height, rect.height);
            current.text = (current.text ?? "") + chunkText;
          }
        }
        pos = end;
      }
    }
    return [...byLine.entries()]
      .sort((left, right) => left[0] - right[0])
      .map(([, rect]) => ({
        xPx: Math.round(rect.left * 100) / 100,
        yPx: Math.round(rect.top * 100) / 100,
        widthPx: Math.round((rect.right - rect.left) * 100) / 100,
        heightPx: Math.round(rect.height * 100) / 100,
        text: String(rect.text ?? "").replace(/\s+/g, " ").trim().slice(0, 400),
      }));
  };
const collect = () => {
    for (const element of document.querySelectorAll("[data-docx-page-surface]")) {
      const holder = element.closest("[data-docx-page-index]") ?? element;
      const rawIndex = Number(holder.getAttribute("data-docx-page-index"));
      const rect = element.getBoundingClientRect();
      const paragraphs = [];
      const headers = [];
      const footers = [];
      // Semantic presence, not geometry: revisions, comment anchors, numbering
      // labels and note markers. Compared against the DOCX itself, since a
      // final-view PDF cannot show revisions at all.
      const semantics = {
        insertions: element.querySelectorAll('[data-docx-tracked-change="insertion"]').length,
        deletions: element.querySelectorAll('[data-docx-tracked-change="deletion"]').length,
        commentAnchors: new Set([...element.querySelectorAll("[data-docx-comment-id]")]
          .map((node) => node.getAttribute("data-docx-comment-id"))).size,
        // Attribute presence, not a specific value: the renderer puts the label
        // text (not "true") in data-docx-numbering-label.
        numberingLabels: element.querySelectorAll("[data-docx-numbering-label]").length,
        noteMarkers: element.querySelectorAll("[data-docx-note-marker]").length,
        // Identity, not just counts: the renderer names revisions <kind>-<ooxml id>
        // and keeps the comment id, so sets can be compared with the DOCX itself.
        revisionIds: [...new Set([...element.querySelectorAll("[data-docx-tracked-change-id]")]
          .map((node) => node.getAttribute("data-docx-tracked-change-id")))],
        commentIds: [...new Set([...element.querySelectorAll("[data-docx-comment-id]")]
          .map((node) => node.getAttribute("data-docx-comment-id")))],
      };
      for (const host of element.querySelectorAll(MAIN_HOSTS)) {
        if (host.closest("[data-docx-page-header]") || host.closest("[data-docx-page-footer]")) continue;
        const anchor = anchorOf(host, rect);
        // Computed style + line count make vertical defects attributable:
        // a gap that differs from Word is either a line-height or a spacing bug.
        const computed = getComputedStyle(host);
        const lineRects = lineRectsOf(host, rect);
        // Word's Paragraphs.Range.Text carries neither auto-numbering labels
        // nor note/comment reference marks (CCU TOC "1.1研究背景", review-comments
        // "report\u0002"): skip those renderer-only spans when pairing text.
        const textParts = [];
        const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
        let textNode;
        while ((textNode = walker.nextNode())) {
          if (textNode.parentElement?.closest("[data-docx-numbering-label],[data-docx-note-marker],[data-docx-drawing-placeholder]")) continue;
          textParts.push(textNode.nodeValue ?? "");
        }
        const notesSection = host.closest(".docx-notes-section");
        paragraphs.push({
          sourceId: host.getAttribute("data-docx-source-id") || null,
          ...(notesSection ? { story: "notes" } : {}),
          text: textParts.join("").replace(/\s+/g, " ").trim(),
          inTableCell: Boolean(host.closest("[data-docx-table-cell]")),
          lines: lineRects.length,
          lineRects,
          style: {
            fontSize: computed.fontSize,
            lineHeight: computed.lineHeight,
            marginTop: computed.marginTop,
            marginBottom: computed.marginBottom,
            paddingTop: computed.paddingTop,
            paddingBottom: computed.paddingBottom,
          },
          ...anchor,
        });
      }
      for (const [kind, selector] of Object.entries(FURNITURE_HOSTS)) {
        const bucket = kind === "header" ? headers : footers;
        for (const container of element.querySelectorAll(selector)) {
          for (const host of container.querySelectorAll(MAIN_HOSTS)) {
            const anchor = anchorOf(host, rect);
            bucket.push({ text: (container.innerText || "").replace(/\s+/g, " ").trim(), ...anchor });
          }
        }
      }
      const key = Number.isFinite(rawIndex) ? rawIndex : surfaces.size;
      if (zeroBased === null && Number.isFinite(rawIndex)) {
        zeroBased = surfaces.size === 0 ? rawIndex === 0 : zeroBased;
      }
      const previous = surfaces.get(key);
      if (!previous || paragraphs.length >= previous.paragraphs.length) {
        surfaces.set(key, {
          pageIndex: key,
          widthPx: rect.width,
          heightPx: rect.height,
          paragraphs,
          headers,
          footers,
          semantics,
          // Whole-page text lets the comparison separate "present but
          // unanchored" (a measurement gap) from "not rendered at all"
          // (a real fidelity gap).
          text: (element.innerText || "").replace(/\s+/g, " ").trim().slice(0, 20000),
          // Text boxes and shapes are painted as inline SVG data URIs, so their
          // characters never appear in innerText. Capture them separately or any
          // "missing text" metric silently counts them as absent.
          svgText: (() => {
            const parts = [];
            for (const node of element.querySelectorAll("img[src^='data:image/svg+xml']")) {
              const src = node.getAttribute("src") ?? "";
              const comma = src.indexOf(",");
              if (comma < 0) continue;
              try {
                // Strip the SVG markup: a single text box is emitted as many
                // <text> nodes, so the run needs to be searched as plain text.
                const decoded = decodeURIComponent(src.slice(comma + 1));
                parts.push(decoded.replace(/<[^>]*>/g, " "));
              } catch {}
            }
            return parts.join(" ").replace(/\s+/g, " ").slice(0, 200000);
          })(),
        });
      }
    }
  };

  const waitForPagination = async () => {
    const root = document.querySelector(".docx-viewer-root");
    while (Date.now() < deadline) {
      const state = root?.dataset.docxPaginationState ?? null;
      if (state === null || ["converged", "ready", "exhausted", "oscillating"].includes(state)) return state;
      await sleep(100);
    }
    throw new Error("Pagination did not reach a terminal state before capture timeout");
  };

  const root = document.querySelector(".docx-viewer-root");
  const planKey = () => JSON.stringify([root?.dataset.docxPageCount, root?.dataset.docxPaginationIterations]);
  const scrollTo = async (top) => {
    root.scrollTop = top;
    root.dispatchEvent(new Event("scroll"));
    await sleep(settle);
  };
  await document.fonts.ready;
  let paginationState;
  let steps = [];
  let captured = false;
  for (let attempt = 0; attempt < 4 && Date.now() < deadline; attempt += 1) {
    await waitForPagination();
    const plan = planKey();
    const revisions = new Map();
    let changed = false;
    const collectPlan = () => {
      if (planKey() !== plan) changed = true;
      for (const wrapper of root?.querySelectorAll("[data-docx-page-wrapper]") ?? []) {
        const { docxPageIndex, docxPageSegmentationKey, docxPageRevision } = wrapper.dataset;
        const revision = JSON.stringify([docxPageSegmentationKey, docxPageRevision]);
        if (revisions.has(docxPageIndex) && revisions.get(docxPageIndex) !== revision) changed = true;
        revisions.set(docxPageIndex, revision);
      }
      if (!changed) collect();
    };
    surfaces.clear();
    zeroBased = null;
    steps = [];
    if (root) {
      const step = Math.max(540, Math.floor(root.clientHeight * 0.75));
      const maxScroll = Math.max(0, root.scrollHeight - root.clientHeight);
      for (let top = 0; top < maxScroll; top += step) steps.push(top);
      steps.push(maxScroll);
      for (const top of steps) {
        if (Date.now() >= deadline) throw new Error("Pagination scan exceeded capture timeout");
        await scrollTo(top);
        collectPlan();
        if (changed) break;
      }
      await scrollTo(0);
    }
    paginationState = await waitForPagination();
    collectPlan();
    if (!changed) { captured = true; break; }
  }
  if (!captured) throw new Error("Pagination changed during every capture attempt");
  const declaredPageCount = root?.dataset.docxPageCount ? Number(root.dataset.docxPageCount) : null;
  if (surfaces.size === 0 || (declaredPageCount !== null && (
    surfaces.size !== declaredPageCount ||
    Array.from({ length: declaredPageCount }, (_, i) => i + (zeroBased ? 0 : 1))
      .some((index) => !surfaces.has(index))
  ))) {
    throw new Error(`Captured ${surfaces.size} pages but viewer declared ${declaredPageCount}; page indexes must be contiguous`);
  }

  const base = zeroBased ? 1 : 0;
  const pages = [...surfaces.values()]
    .sort((left, right) => left.pageIndex - right.pageIndex)
    .map((page) => ({
      pageIndex: page.pageIndex + base,
      widthPx: page.widthPx,
      heightPx: page.heightPx,
      text: page.text ?? "",
      svgText: page.svgText ?? "",
      paragraphs: page.paragraphs,
      headers: page.headers,
      footers: page.footers,
      semantics: page.semantics ?? null,
    }));

  const byPosition = (left, right) =>
    (left.yPx ?? 0) - (right.yPx ?? 0) || (left.xPx ?? 0) - (right.xPx ?? 0);

  const paragraphs = [];
  const furniture = { header: [], footer: [] };
  const semantics = { insertions: 0, deletions: 0, commentAnchors: 0, numberingLabels: 0, noteMarkers: 0, revisionIds: [], commentIds: [] };
  // A paragraph split across pages renders as one host per slice, each
  // repeating the same full text. Compare against Word paragraph-by-paragraph,
  // so keep only the first slice of each node.
  const seenParagraphNodeIndexes = new Set();
  for (const page of pages) {
    page.paragraphs.sort(byPosition);
    for (const row of page.paragraphs) {
      if (!row.inTableCell && row.sourceId) {
        if (seenParagraphNodeIndexes.has(row.sourceId)) continue;
        seenParagraphNodeIndexes.add(row.sourceId);
      }
      paragraphs.push({
        index: paragraphs.length + 1,
        pageIndex: page.pageIndex,
        text: row.text,
        ...(row.story ? { story: row.story } : {}),
        inTableCell: Boolean(row.inTableCell),
        lines: row.lines ?? 0,
        lineRects: row.lineRects ?? [],
        style: row.style ?? null,
        xPx: row.xPx,
        yPx: row.yPx,
      });
    }
    for (const key of ["insertions", "deletions", "numberingLabels", "noteMarkers"]) {
      semantics[key] += page.semantics?.[key] ?? 0;
    }
    semantics.commentAnchors = Math.max(semantics.commentAnchors, page.semantics?.commentAnchors ?? 0);
    for (const key of ["revisionIds", "commentIds"]) {
      for (const value of page.semantics?.[key] ?? []) {
        if (!semantics[key].includes(value)) semantics[key].push(value);
      }
    }
    for (const kind of ["header", "footer"]) {
      const rows = page[kind] ?? [];
      if (rows.length === 0) continue;
      furniture[kind].push({
        pageIndex: page.pageIndex,
        text: rows[0].text ?? "",
        yPx: rows[0].yPx ?? null,
      });
    }
  }
  for (const page of pages) {
    delete page.paragraphs;
    delete page.headers;
    delete page.footers;
  }

  return {
    zeroBased: Boolean(zeroBased),
    paginationState,
    declaredPageCount,
    steps: steps.length,
    pages,
    paragraphs,
    furniture,
    semantics,
  };
}

/** Second pass: screenshot every page once, while it is mounted. */
async function capturePageShots(page, dir, options, zeroBased) {
  const steps = await page.evaluate(() => {
    const root = document.querySelector(".docx-viewer-root");
    if (!root) return [0];
    const step = Math.max(540, Math.floor(root.clientHeight * 0.75));
    const max = Math.max(0, root.scrollHeight - root.clientHeight);
    const positions = [];
    for (let top = 0; top <= max; top += step) positions.push(top);
    positions.push(max);
    return positions;
  });
  const saved = new Set();
  const base = zeroBased ? 1 : 0;
  for (const top of steps) {
    await page.evaluate((value) => {
      const root = document.querySelector(".docx-viewer-root");
      if (!root) return;
      root.scrollTop = value;
      root.dispatchEvent(new Event("scroll"));
    }, top);
    await page.waitForTimeout(options.settle);
    for (const handle of await page.$$("[data-docx-page-surface]")) {
      const index = await handle.evaluate((element) => {
        const holder = element.closest("[data-docx-page-index]") ?? element;
        const value = Number(holder.getAttribute("data-docx-page-index"));
        return Number.isFinite(value) ? value : null;
      });
      if (index === null || saved.has(index)) continue;
      const file = path.join(dir, `page-${String(index + base).padStart(4, "0")}.png`);
      await handle.screenshot({ path: file });
      saved.add(index);
    }
  }
  return saved.size;
}

const browser = await chromium.launch({ headless: true });
try {
  const context = await browser.newContext({
    viewport: { width: viewportWidth, height: viewportHeight },
    // Page images are compared against 150 dpi Office renders, so screenshot
    // runs use 150/96 to keep both sides at the same raster density.
    deviceScaleFactor: options.deviceScaleFactor ?? (options.screenshots ? 1.5625 : 1),
    locale: "zh-CN",
    timezoneId: "Asia/Shanghai",
  });
  const page = await context.newPage();
  // The demo uses a hash router, so the route lives after #/.
  // The demo reads `?revisionDisplay=` from the hash route query (see
  // DocxViewerPage.vue); pinning it makes review measurements mode-specific.
  const query = options.revisionDisplay ? `?revisionDisplay=${encodeURIComponent(options.revisionDisplay)}` : "";
  const url = `${options.baseUrl.replace(/\/$/, "")}/#${options.route}${query}`;
  await page.goto(url, { waitUntil: "load", timeout: options.timeout });
  // The file input is styled behind a label, so it is attached but not visible.
  await page.waitForSelector('[data-testid="docx-file-input"]', { state: "attached", timeout: options.timeout });
  await page.setInputFiles('[data-testid="docx-file-input"]', docxPath);
  try {
    await page.waitForSelector('[data-testid="page-status"][data-state="ready"]', { timeout: options.timeout });
  } catch (error) {
    const detail = await page.evaluate(() => ({
      state: document.querySelector('[data-testid="page-status"]')?.getAttribute("data-state") ?? null,
      error: document.querySelector('[data-testid="docx-page-error"]')?.textContent?.trim() ?? null,
    }));
    throw new Error(`viewer never reached ready: state=${detail.state} error=${detail.error}`);
  }

  if (options.injectStyle) {
    await page.addStyleTag({ content: options.injectStyle });
    await page.waitForTimeout(400);
  }

  const geometry = await page.evaluate(scanPages, { settle: options.settle, timeout: options.timeout });

  // Pin the font set: line breaking and line height depend on the exact faces, so
  // a capture without this digest is not reproducible across machines.
  let fontFingerprint = null;
  if (existsSync("output/font-fingerprint.json")) {
    try { fontFingerprint = JSON.parse(readFileSync("output/font-fingerprint.json", "utf8")).fingerprintSha256; } catch {}
  }

  let screenshots = 0;
  if (options.screenshots) {
    const dir = path.resolve(options.screenshots);
    mkdirSync(dir, { recursive: true });
    screenshots = await capturePageShots(page, dir, options, geometry.zeroBased);
  }
  const renderer = await page.evaluate(() => ({ browser: "chromium", userAgent: navigator.userAgent, dpr: window.devicePixelRatio }));

  const viewer = {
    schemaVersion: 1,
    caseId: options.caseId,
    source: { path: path.basename(docxPath) },
    renderer: {
      ...renderer,
      viewport: { width: viewportWidth, height: viewportHeight },
      deviceScaleFactor: 1,
      locale: "zh-CN",
      timezone: "Asia/Shanghai",
      pageIndexZeroBased: geometry.zeroBased,
      paginationState: geometry.paginationState,
      declaredPageCount: geometry.declaredPageCount,
      scannedSteps: geometry.steps,
      fontSetFingerprintSha256: fontFingerprint,
      capturedAt: new Date().toISOString(),
      route: options.route,
      baseUrl: options.baseUrl,
      revisionDisplay: options.revisionDisplay ?? null,
    },
    pageCount: geometry.pages.length,
    pages: geometry.pages,
    paragraphCount: geometry.paragraphs.length,
    paragraphs: geometry.paragraphs,
    furniture: geometry.furniture,
    semantics: geometry.semantics,
  };

  mkdirSync(path.dirname(outPath), { recursive: true });
  writeFileSync(outPath, `${JSON.stringify(viewer, null, 2)}\n`, "utf8");
  const anchored = geometry.paragraphs.filter((entry) => entry.yPx !== null).length;
  console.log(`captured ${options.caseId}: ${viewer.pageCount} pages (declared ${geometry.declaredPageCount ?? "?"}, ${geometry.steps} scroll steps), ${viewer.paragraphCount} paragraphs (${anchored} anchored)`);
  if (options.screenshots) console.log(`screenshots: ${screenshots} pages → ${path.resolve(options.screenshots)}`);
  console.log(`wrote ${outPath}`);
} finally {
  await browser.close();
}

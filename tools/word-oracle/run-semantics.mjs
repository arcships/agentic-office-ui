#!/usr/bin/env node
/**
 * Semantic dimension: does the viewer render what the DOCX actually contains?
 *
 * Geometry says where text sits; this says whether revisions, comment anchors,
 * numbering markers and note markers survived. Counts are compared against the
 * DOCX itself (a final-view PDF cannot show revisions at all).
 *
 * Usage:
 *   node tools/word-oracle/run-semantics.mjs [--dir output/corpus/random] [--limit 200]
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
const limit = Number(arg("--limit", "200"));
const out = arg("--out", "output/semantics/results.json");
const baseUrl = arg("--base-url", process.env.FIDELITY_BASE_URL ?? "http://localhost:5173");
const recapture = process.argv.includes("--recapture");
const revisionDisplay = arg("--revision-display", "");

/** Count the same features in the DOCX that the viewer marks in the DOM. */
function countDocx(file) {
  const work = mkdtempSync(path.join(tmpdir(), "sem-"));
  try {
    execFileSync("tar", ["-xf", path.resolve(file), "-C", work], { stdio: "ignore" });
    const xml = readFileSync(path.join(work, "word/document.xml"), "utf8");
    const ids = (re) => [...new Set([...xml.matchAll(re)].map((match) => match[1]))];
    const insIds = ids(/<w:ins [^>]*w:id="(\d+)"/g);
    const delIds = ids(/<w:del [^>]*w:id="(\d+)"/g);
    const commentIds = ids(/<w:commentReference w:id="(\d+)"/g);
    return {
      insertions: (xml.match(/<w:ins\b/g) ?? []).length,
      deletions: (xml.match(/<w:del\b/g) ?? []).length,
      commentAnchors: commentIds.length,
      numberingLabels: (xml.match(/<w:numPr>/g) ?? []).length,
      noteMarkers: (xml.match(/<w:(footnoteReference|endnoteReference)\b/g) ?? []).length,
      // Canonical identities the viewer also emits: <kind>-<ooxml id>.
      expectedIds: {
        revision: [...insIds.map((id) => `insertion-${id}`), ...delIds.map((id) => `deletion-${id}`)],
        comment: commentIds,
      },
    };
  } finally {
    rmSync(work, { recursive: true, force: true });
  }
}

let files = readdirSync(dir).filter((name) => name.endsWith(".docx")).sort();
if (limit > 0) files = files.slice(0, limit);
const rows = [];
const startedAt = Date.now();
for (const [index, name] of files.entries()) {
  const caseId = path.basename(name, ".docx");
  const viewerPath = path.join("output/fidelity", caseId, "viewer.json");
  try {
    // Older viewer.json files predate a capture change; --recapture rebuilds them.
    if (recapture || !existsSync(viewerPath)) {
      execFileSync(process.execPath, [
        "tools/word-oracle/capture-viewer.mjs",
        "--case", caseId,
        "--docx", path.resolve(dir, name),
        "--base-url", baseUrl,
        "--out", viewerPath,
        ...(revisionDisplay ? ["--revision-display", revisionDisplay] : []),
      ], { stdio: "ignore" });
    }
    const viewer = JSON.parse(readFileSync(viewerPath, "utf8").replace(/^\uFEFF/, ""));
    const docx = countDocx(path.resolve(dir, name));
    const rendered = viewer.semantics ?? {};
    const deltas = {};
    for (const key of ["insertions", "deletions", "commentAnchors", "numberingLabels", "noteMarkers"]) {
      deltas[key] = (rendered[key] ?? 0) - docx[key];
    }
    // Set comparison: which identities are missing from the render, and which
    // ones it invented. Counts alone cannot tell a dropped revision from a
    // counting artefact.
    const renderedRevisions = new Set(rendered.revisionIds ?? []);
    const renderedComments = new Set((rendered.commentIds ?? []).map(String));
    const missingRevisions = docx.expectedIds.revision.filter((id) => !renderedRevisions.has(id));
    const missingComments = docx.expectedIds.comment.filter((id) => !renderedComments.has(id));
    const extraRevisions = [...renderedRevisions].filter((id) => !docx.expectedIds.revision.includes(id));
    const extraComments = [...renderedComments].filter((id) => !docx.expectedIds.comment.includes(id));
    rows.push({ case: caseId, docx, rendered, deltas, sets: { missingRevisions, missingComments, extraRevisions, extraComments } });
  } catch (error) {
    rows.push({ case: caseId, error: String(error).slice(0, 120) });
  }
  if ((index + 1) % 25 === 0) {
    const perMinute = (index + 1) / ((Date.now() - startedAt) / 60000);
    console.log(`progress ${index + 1}/${files.length} (${perMinute.toFixed(1)}/min)`);
  }
}

mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({ generatedAt: new Date().toISOString(), revisionDisplay: revisionDisplay || "default", cases: rows }, null, 2)}\n`, "utf8");
const ok = rows.filter((row) => !row.error);
for (const key of ["insertions", "deletions", "commentAnchors", "numberingLabels", "noteMarkers"]) {
  const withData = ok.filter((row) => (row.docx[key] ?? 0) > 0);
  const exact = withData.filter((row) => row.deltas[key] === 0).length;
  const totalDocx = ok.reduce((sum, row) => sum + (row.docx[key] ?? 0), 0);
  const totalRendered = ok.reduce((sum, row) => sum + (row.rendered[key] ?? 0), 0);
  console.log(`${key}: docs with data ${withData.length}, exact ${exact}, docx total ${totalDocx}, rendered total ${totalRendered}`);
}
const missingRevisions = ok.reduce((sum, row) => sum + (row.sets?.missingRevisions.length ?? 0), 0);
const missingComments = ok.reduce((sum, row) => sum + (row.sets?.missingComments.length ?? 0), 0);
const extraRevisions = ok.reduce((sum, row) => sum + (row.sets?.extraRevisions.length ?? 0), 0);
console.log(`identity sets: missing revisions ${missingRevisions}, missing comments ${missingComments}, extra revisions ${extraRevisions}`);
for (const row of ok) {
  const sets = row.sets ?? {};
  if ((sets.missingRevisions?.length ?? 0) > 0 || (sets.missingComments?.length ?? 0) > 0) {
    console.log(`  ${row.case}: missing revisions ${JSON.stringify(sets.missingRevisions)} missing comments ${JSON.stringify(sets.missingComments)}`);
  }
}
console.log(`cases: ${ok.length} ok, ${rows.length - ok.length} failed -> ${out}`);

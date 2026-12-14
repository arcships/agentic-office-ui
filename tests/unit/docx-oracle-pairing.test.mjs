import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { test } from "node:test";
import { fileURLToPath } from "node:url";

const compare = fileURLToPath(new URL("../../tools/word-oracle/compare-oracle.mjs", import.meta.url));

function compareParagraphs(reference, rendered) {
  const dir = mkdtempSync(join(tmpdir(), "docx-oracle-pairing-"));
  try {
    const oracle = join(dir, "oracle.json");
    const viewer = join(dir, "viewer.json");
    const result = join(dir, "result.json");
    writeFileSync(oracle, JSON.stringify({ pageCount: 1, paragraphs: reference.map((text, i) =>
      ({ index: i + 1, text, page: 1, xPt: 0, yPt: i * 15 })) }));
    writeFileSync(viewer, JSON.stringify({ pageCount: 1, paragraphs: rendered.map(([text, yPx], i) =>
      ({ index: i + 1, text, pageIndex: 1, xPx: 0, yPx })) }));
    execFileSync(process.execPath, [compare, "--oracle", oracle, "--viewer", viewer, "--json", result]);
    return JSON.parse(readFileSync(result, "utf8")).summary;
  } finally {
    rmSync(dir, { recursive: true, force: true });
  }
}

test("exact unique text permutation pairs anchors without reordering the rendered geometry", () => {
  const summary = compareParagraphs(["A", "B", "C"], [["A", 0], ["C", 42], ["B", 20]]);
  assert.equal(summary.alignment, "text-permutation");
  assert.equal(summary.alignmentCoverage, 1);
  assert.equal(summary.textMismatchCount, 0);
  assert.equal(summary.dyMaxPx, 2);
});

test("changed or repeated text does not qualify for permutation pairing", () => {
  for (const [reference, rendered] of [
    [["A", "B", "C"], [["A", 0], ["C", 40], ["D", 20]]],
    [["A", "B", "B"], [["B", 20], ["A", 0], ["B", 40]]],
  ]) {
    const summary = compareParagraphs(reference, rendered);
    assert.equal(summary.alignment, "index");
    assert.equal(summary.textMismatchCount, 2);
  }
});

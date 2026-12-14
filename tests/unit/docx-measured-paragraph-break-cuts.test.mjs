import assert from "node:assert/strict";
import { test } from "node:test";
import { alignMeasuredParagraphBreakCuts as align } from "../../packages/docx-core/src/layout/measured-paragraph-break-cuts.ts";

test("keeps page slices and non-explicit cuts while removing the leading blank from the content count", () => {
  const plan = Object.freeze([0, 3, 20, 30]);
  assert.deepEqual(align(plan, 29, 1, [19]), [0, 3, 19, 29]);
  assert.deepEqual(align([0, 5, 18, 31], 31, 0, [18]), [0, 5, 18, 31]);
});

test("rejects unmatched, ambiguous, duplicate, and collapsed slices", () => {
  assert.equal(align([0, 3, 20, 30], 29, 1, [17]), undefined);
  assert.equal(align([0, 3, 5, 10], 10, 0, [4]), undefined);
  assert.equal(align([0, 3, 8], 8, 0, [2, 4]), undefined);
  assert.equal(align([0, 2, 4, 5], 4, 1, [2]), undefined);
});

test("rejects partial or inconsistent measurement and non-internal markers", () => {
  assert.equal(align([0, 3, 20, 30], 28, 1, [19]), undefined);
  assert.equal(align([1, 3, 20, 30], 29, 1, [19]), undefined);
  for (const cuts of [[], [0], [29], [NaN], [19.5], [19, 19], [19, 3]]) {
    assert.equal(align([0, 3, 20, 30], 29, 1, cuts), undefined);
  }
});

import assert from "node:assert/strict";
import { test } from "node:test";
import { groupParagraphRepairPages as group } from "../../packages/docx-core/src/layout/paragraph-repair-groups.ts";

test("groups paragraphs transitively by shared pages, not by adjacency", () => {
  const pages = Object.freeze([Object.freeze([7, 8, 9]), Object.freeze([9, 10, 11]), [12, 13]]);
  assert.deepEqual(group(pages), [[7, 8, 9, 10, 11], [12, 13]]);
  assert.deepEqual(group([[8, 9], [1, 3], [3, 8]]), [[1, 3, 8, 9]]);
});

test("deduplicates shared pages and preserves independent groups", () => {
  assert.deepEqual(group([[6, 6, 4], [], [3, 3], [4, 6], [0]]), [[0], [3], [4, 6]]);
  assert.deepEqual(group([]), []);
});

test("rejects invalid page indexes", () => {
  for (const page of [-1, 1.5, Infinity, NaN, Number.MAX_SAFE_INTEGER + 1]) {
    assert.throws(() => group([[0, page]]), RangeError);
  }
});

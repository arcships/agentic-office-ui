import assert from 'node:assert/strict';
import { test } from 'node:test';
import { canMountParagraphRepairGroup as canMount, isParagraphRepairMeasurementCurrent as isCurrent, resolveParagraphRepairScrollDelta as delta } from '../../packages/vue-docx/src/composables/paragraph-repair-guards.ts';

test('caps the full group and the union with visible pages', () => {
  const group = [6, 7, 8, 9, 10];
  assert.equal(canMount(group, [8, 9], 5, 5), true);
  assert.equal(canMount(group, [12], 5, 5), false);
  assert.equal(canMount(group, [12], 5, 6), true);
  assert.equal(canMount(group, [8], 4, 6), false);
  assert.equal(canMount([], [8], 5, 6), false);
});

test('corrects native displacement only for the original page, layout and input version', () => {
  const before = { layout: {}, inputVersion: 2, pageIndex: 8, paperTopPx: 120 };
  const after = { ...before, paperTopPx: -323 };
  assert.equal(delta(before, after), -443);
  assert.equal(delta(before, { ...after, inputVersion: 3 }), undefined);
  assert.equal(delta(before, { ...after, pageIndex: 9 }), undefined);
  assert.equal(delta(before, { ...after, layout: {} }), undefined);
  assert.equal(delta(before, { ...after, paperTopPx: NaN }), undefined);
});

test('rejects stale measurement even when the detached instance retains its model', () => {
  const before = { root: {}, plan: {}, model: {}, generation: {}, width: 1404 };
  assert.equal(isCurrent(before, { ...before }), true);
  for (const change of [{ root: null }, { root: {} }, { plan: {} }, { model: {} }, { generation: {} }, { width: 1324 }]) {
    assert.equal(isCurrent(before, { ...before, ...change }), false);
  }
  for (const width of [0, -1, NaN, Infinity]) {
    const invalid = { ...before, width };
    assert.equal(isCurrent(invalid, invalid), false);
  }
});

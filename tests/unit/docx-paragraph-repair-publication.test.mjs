import assert from 'node:assert/strict';
import { test } from 'node:test';
import { createParagraphRepairPublication } from '../../packages/vue-docx/src/composables/paragraph-repair-publication.ts';

const windowAt = (plannedStartLine = 0) => ({ nodeIndex: 28, plannedStartLine, heightPx: 127.5, offsetPx: 0 });
const accept = (pageIndex, ...windows) => ({ pageIndex, accepted: true, windows });

test('publishes every page or none, independent of decision order', () => {
  const state = createParagraphRepairPublication();
  const layout = state.captureLayout();
  assert.equal(state.publish(layout, [7, 8], [accept(7, windowAt())]), false);
  assert.equal(state.publish(layout, [7, 8], [accept(7, windowAt()), { pageIndex: 8, accepted: false }]), false);
  assert.equal(state.read(7, 28, 0), undefined);
  assert.equal(state.publish(layout, [7, 8], [accept(8, windowAt(5)), accept(7, windowAt())]), true);
  assert.deepEqual(state.read(7, 28, 0), windowAt());
  assert.deepEqual(state.read(8, 28, 5), windowAt(5));
  assert.equal(state.read(8, 28, 0), undefined);
});

test('does not overwrite an overlapping group and detaches results from input', () => {
  const state = createParagraphRepairPublication();
  const layout = state.captureLayout();
  const window = windowAt();
  assert.equal(state.publish(layout, [8], [accept(8, window)]), true);
  window.heightPx = 0;
  assert.equal(state.read(8, 28, 0).heightPx, 127.5);
  assert.equal(state.publish(layout, [7, 8], [accept(7, windowAt()), accept(8, windowAt(5))]), false);
  assert.equal(state.read(7, 28, 0), undefined);
});

test('invalidates all pages and refuses delayed results from the old layout', () => {
  const state = createParagraphRepairPublication();
  const layout = state.captureLayout();
  const pages = [7, 8];
  const decisions = [accept(7, windowAt()), accept(8, windowAt(5))];
  assert.equal(state.publish(layout, pages, decisions), true);
  state.invalidate();
  assert.equal(state.read(7, 28, 0), undefined);
  assert.equal(state.read(8, 28, 5), undefined);
  assert.equal(state.publish(layout, pages, decisions), false);
  assert.equal(state.publish(state.captureLayout(), pages, decisions), true);
});

test('fails closed for inconsistent page or window identities and invalid geometry', () => {
  const state = createParagraphRepairPublication();
  const layout = state.captureLayout();
  for (const [pages, decisions] of [
    [[7, 7], [accept(7, windowAt()), accept(7, windowAt())]],
    [[7, 8], [accept(7, windowAt()), accept(9, windowAt())]],
    [[7, 8], [accept(7, windowAt()), accept(7, windowAt())]],
    [[7], [accept(7, windowAt(), windowAt())]],
    [[7], [accept(7, { ...windowAt(), heightPx: Infinity })]],
    [[7], [accept(7, { ...windowAt(), offsetPx: 1 })]],
  ]) assert.equal(state.publish(layout, pages, decisions), false);
  assert.equal(state.read(7, 28, 0), undefined);
});

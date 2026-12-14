import assert from 'node:assert/strict';
import { test } from 'node:test';
import { checkParagraphRepairCoverage as check } from '../../packages/vue-docx/src/composables/paragraph-repair-coverage.ts';
const row=(pageIndex,mask)=>({pageIndex,mask});

test('counts only exactly-once complete positions in any slice order',()=>{
  assert.deepEqual(check(4,[2,3],[row(3,[0,0,2,2]),row(2,[2,2,0,0])]),{count:4,unique:4});
  assert.deepEqual(check(4,[2,3],[row(2,[0,2,1,2]),row(3,[0,2,2,0])]),{count:4,unique:1});
  assert.deepEqual(check(1,[2],[row(2,[1])]),{count:1,unique:0});
});

test('fails closed on absent, duplicate, or unexpected slices and invalid masks',()=>{
  assert.equal(check(2,[2,3],[row(2,[2,2])]),null);
  assert.equal(check(2,[2,2],[row(2,[2,2]),row(2,[0,0])]),null);
  assert.equal(check(2,[2,3],[row(2,[2,2]),row(2,[0,0])]),null);
  assert.equal(check(2,[2,3],[row(2,[2,2]),row(4,[0,0])]),null);
  assert.equal(check(2,[2],[row(2,[2])]),null);
  assert.equal(check(2,[2],[row(2,[2,2,0])]),null);
  assert.equal(check(2,[2],[row(2,[2,3])]),null);
  assert.equal(check(2,[2],[row(2,[2,,])]),null);
  assert.equal(check(0,[2],[row(2,[])]),null);
});

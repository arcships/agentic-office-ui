import assert from 'node:assert/strict';
import {test} from 'node:test';
import {matchesParagraphRepairSlice as check} from '../../packages/vue-docx/src/composables/paragraph-repair-slice-check.ts';
import {checkParagraphRepairCoverage as coverage} from '../../packages/vue-docx/src/composables/paragraph-repair-coverage.ts';
const before={text:'ABCD',charTops:[0,0,20,20]};
const first={text:'ABCD',charTops:[-20,-20,0,0],mask:[2,2,0,0],paperOverflow:0};
const second={...first,mask:[0,0,2,2]};
test('rejects swapped assignments that still have complete cross-page coverage',()=>{
  assert.equal(check(before,first,0,1),true);
  assert.equal(check(before,second,1,2),true);
  assert.deepEqual(coverage(4,[1,2],[{pageIndex:1,mask:second.mask},{pageIndex:2,mask:first.mask}]),{count:4,unique:4});
  assert.equal(check(before,second,0,1),false);
  assert.equal(check(before,first,1,2),false);
});
test('rejects changed text, reflow, incomplete masks and vertical overflow',()=>{
  for(const change of [{text:'XBCD'},{charTops:[-20,0,0,0]},{mask:[2,2]},{mask:[2,1,0,0]},{paperOverflow:1}]){
    assert.equal(check(before,{...first,...change},0,1),false);
  }
  assert.equal(check(before,first,0,3),false);
});

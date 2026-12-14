import assert from 'node:assert/strict';
import { test } from 'node:test';
import { readParagraphRepairTextBoxes as read } from '../../packages/vue-docx/src/composables/paragraph-repair-text-boxes.ts';
const box=(top,bottom)=>({top,bottom,height:bottom-top});
function fixture(boxes){
  const paper={getBoundingClientRect:()=>box(10,80)};
  const host={isConnected:true,closest:()=>paper,getBoundingClientRect:()=>box(20,60)};
  let offset=0;
  host.ownerDocument={defaultView:{NodeFilter:{SHOW_TEXT:4},getComputedStyle:()=>({overflowY:'hidden'})},
    createRange:()=>({setStart:(_node,i)=>{offset=i;},setEnd(){},getBoundingClientRect:()=>boxes[offset]}),
    createTreeWalker:()=>{let done=false;return {nextNode:()=>done?null:(done=true,{data:'A B C'})};}};
  return {host,paper};
}
test('classifies complete, clipped and outside vertical positions but skips whitespace',()=>{
  const {host,paper}=fixture([box(28,42),null,box(56,70),null,box(64,79)]);
  const result=read(host,paper);
  assert.deepEqual(result.mask,[2,1,0]);
  assert.deepEqual(result.charTops,[8,36,44]);
  assert.equal(result.rangeReads,3);
  assert.equal(result.lineCount,3);
});
test('rejects detached, wrong-paper, and non-finite measurements',()=>{
  const {host,paper}=fixture([box(28,42),null,box(NaN,70),null,box(64,79)]);
  assert.equal(read(host,paper),null);
  assert.equal(read(host,{}),null);
  host.isConnected=false;
  assert.equal(read(host,paper),null);
});

test('limits DOM text units before reading ranges for an oversized text node',()=>{
  const {host,paper}=fixture([box(28,42),null,box(39,53),null,box(48,62)]);
  assert.equal(read(host,paper,false,5).rangeReads,3);
  host.ownerDocument.createRange=()=>({setStart:()=>assert.fail('over-budget range read')});
  assert.equal(read(host,paper,false,4),null);
});

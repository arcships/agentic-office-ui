import assert from 'node:assert/strict';
import { test } from 'node:test';
import { resolveParagraphRepairBodyEnd as end, projectParagraphRepairBottom as project, preservesParagraphRepairNeighbor as preserves } from '../../packages/vue-docx/src/composables/paragraph-repair-page-checks.ts';
const bounds={bodyTop:90,paperBottom:1200,paperPaddingBottom:96,bodyPaddingBottom:24};

test('uses the lower usable limit of the paper and footer',()=>{
  assert.equal(end(bounds),990);
  assert.equal(end({...bounds,footerTop:1000.5}),910.5);
  assert.equal(end({...bounds,footerTop:89}),null);
  assert.equal(end({...bounds,footerTop:NaN}),null);
  assert.equal(end({...bounds,bodyPaddingBottom:-1}),null);
});

test('applies edits only to their child and following children',()=>{
  assert.equal(project([20,40,50],[{childIndex:2,delta:-30},{childIndex:1,delta:10.5}]),50.5);
  assert.equal(project([20,40],[{childIndex:0,delta:20}]),60);
  assert.equal(project([],[]),null);
  assert.equal(project([Infinity],[]),null);
  assert.equal(project([20],[{childIndex:1,delta:1}]),null);
  assert.equal(project([20],[{childIndex:0,delta:1},{childIndex:0,delta:2}]),null);
});

test('rejects lost, clipped or newly overflowing neighbor boxes',()=>{
  const snapshot=(mask,paperOverflow=0)=>({mask,paperOverflow});
  assert.equal(preserves(snapshot([0,1,2]),snapshot([0,2,2])),true);
  assert.equal(preserves(snapshot([0,1,2]),snapshot([0,1,1])),false);
  assert.equal(preserves(snapshot([0,1,2]),snapshot([0,1])),false);
  assert.equal(preserves(snapshot([0,1,2]),snapshot([0,1,2],1)),false);
  assert.equal(preserves(snapshot([0]),snapshot([NaN])),false);
});

import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  return next(specifier.startsWith('./paragraph-repair-')?specifier+'.ts':specifier,context);
}});
const {createParagraphRepairViewerState:create}=await import('../../packages/vue-docx/src/composables/paragraph-repair-viewer-state.ts');
const {runParagraphRepairGroupTrial:run}=await import('../../packages/vue-docx/src/composables/paragraph-repair-group-trial.ts');
hook.deregister();
const host={};
const before={remaining:10,end:50,children:[{element:host,bottom:40}],hosts:[{host,node:3,text:'A',charTops:[0],mask:[2],paperOverflow:0}]};
const pages=[{pageIndex:2,before,targets:[{host,startLine:0,endLine:1}]}];
const decisions=(nodeIndex)=>[{pageIndex:2,accepted:true,windows:[{nodeIndex,plannedStartLine:0,heightPx:20,offsetPx:0}]}];
const attempt=(state,nodeIndex,inspect,restore)=>run(state,state.captureLayout(),pages,decisions(nodeIndex),[{node:3,text:'A',pages:[2]}],async()=>{},inspect,restore);
test('rejects a crop for a node not covered by the page validation before mounting',async()=>{
  const state=create();
  assert.equal(await attempt(state,4,()=>assert.fail('unexpected inspection'),()=>assert.fail('unexpected restoration')),false);
  assert.equal(state.read(2,4,0),undefined);
});
test('requires inspection and restoration before publishing the page',async()=>{
  const state=create();
  assert.equal(await attempt(state,3,()=>null,()=>before),false);
  assert.equal(await attempt(state,3,()=>before,()=>({...before,remaining:9})),false);
  assert.equal(await attempt(state,3,()=>before,()=>before),true);
  assert.equal(state.read(2,3,0).phase,'published');
});

import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  return next(specifier==='./paragraph-repair-publication'?specifier+'.ts':specifier,context);
}});
const { createParagraphRepairViewerState: create }=await import('../../packages/vue-docx/src/composables/paragraph-repair-viewer-state.ts');
const { runParagraphRepairTrial: run }=await import('../../packages/vue-docx/src/composables/paragraph-repair-trial.ts');
hook.deregister();
const pages=[2];
const geometry={nodeIndex:6,plannedStartLine:3,heightPx:25.5,offsetPx:-51};
const decisions=(w=geometry)=>[{pageIndex:2,accepted:true,windows:[w]}];
const window=s=>s.read(2,6,3);
const flush=async()=>{};

test('only publishes the inspected geometry after restoring the baseline',async()=>{
  const state=create(), input={...geometry};
  assert.equal(await run(state,state.captureLayout(),pages,decisions(input),flush,()=>{
    assert.equal(window(state).phase,'trial');
    input.heightPx=99;
    return true;
  },()=>!window(state)),true);
  assert.equal(window(state).phase,'published');
  assert.equal(window(state).heightPx,25.5);
});

test('clears rejected or throwing previews without publishing',async()=>{
  const state=create(), layout=state.captureLayout();
  assert.equal(await run(state,layout,pages,decisions(),flush,()=>false,()=>!window(state)),false);
  assert.equal(await run(state,layout,pages,decisions(),flush,()=>true,()=>false),false);
  await assert.rejects(run(state,layout,pages,decisions(),flush,()=>{throw Error('inspection failed');},()=>true),/inspection failed/);
  assert.equal(window(state),undefined);
});

test('stale cleanup does not clear a newer trial',async()=>{
  const state=create(), layout=state.captureLayout();
  let release;
  const pending=new Promise(r=>{release=r;});
  const old=run(state,layout,pages,decisions(),()=>pending,()=>assert.fail('stale inspection'),()=>assert.fail('stale restore'));
  state.invalidate();
  const newer=state.startTrial(state.captureLayout(),pages,decisions({ ...geometry,heightPx:35 }));
  assert.ok(newer);
  release();
  assert.equal(await old,false);
  assert.equal(window(state).heightPx,35);
  state.clearTrial(newer);
  assert.equal(window(state),undefined);
});


test('aborted trial clears its preview immediately while flush is pending',async()=>{
  const state=create(), layout=state.captureLayout(), controller=new AbortController();
  let release;
  const pending=new Promise(r=>{release=r;});
  const trial=run(state,layout,pages,decisions(),()=>pending,()=>assert.fail('aborted inspection'),()=>assert.fail('aborted restoration'),controller.signal);
  assert.equal(window(state).phase,'trial');
  controller.abort();
  assert.equal(window(state),undefined);
  release();
  assert.equal(await trial,false);
  assert.equal(state.captureLayout(),layout);
});

test('rejects pre-aborted trials and rechecks cancellation immediately before publication',async()=>{
  const state=create(), layout=state.captureLayout(), controller=new AbortController();
  assert.equal(await run(state,layout,pages,decisions(),flush,()=>true,()=>{
    controller.abort();
    return true;
  },controller.signal),false);
  assert.equal(await run(state,layout,pages,decisions(),()=>assert.fail('aborted flush'),()=>true,()=>true,controller.signal),false);
  assert.equal(window(state),undefined);
});

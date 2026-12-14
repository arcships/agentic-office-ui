import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  if(specifier==='./paragraph-repair-publication')return next(specifier+'.ts',context);
  return next(specifier,context);
}});
const { createParagraphRepairViewerState: create }=await import('../../packages/vue-docx/src/composables/paragraph-repair-viewer-state.ts');
hook.deregister();
const pages=[2];
const decisions=[{pageIndex:2,accepted:true,windows:[{nodeIndex:6,plannedStartLine:3,heightPx:25.5,offsetPx:-51}]}];

test('isolates viewer generations, previews and publications',()=>{
  const a=create(), b=create(), token=a.captureLayout();
  assert.equal(b.startTrial(token,pages,decisions),false);
  const trial=a.startTrial(token,pages,decisions);
  assert.ok(trial);
  assert.equal(a.startTrial(token,pages,decisions),false);
  assert.equal(a.publish(token,pages,decisions),false);
  assert.equal(a.read(2,6,3)?.phase,'trial');
  assert.equal(a.read(3,6,3),undefined);
  assert.equal(b.read(2,6,3),undefined);
  a.clearTrial(trial);
  assert.equal(a.read(2,6,3),undefined);
  assert.equal(a.publish(token,pages,decisions),true);
  assert.equal(a.read(2,6,3)?.phase,'published');
  assert.equal(b.read(2,6,3),undefined);
  a.invalidate();
  assert.equal(a.read(2,6,3),undefined);
  assert.equal(a.startTrial(token,pages,decisions),false);
  assert.equal(a.publish(token,pages,decisions),false);
});

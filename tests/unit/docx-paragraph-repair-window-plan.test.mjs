import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  return next(specifier==='./paragraph-repair-page-checks'?specifier+'.ts':specifier,context);
}});
const {prepareParagraphRepairWindows:prepare}=await import('../../packages/vue-docx/src/composables/paragraph-repair-window-plan.ts');
hook.deregister();
const s={nodeIndex:7,plannedStartLine:3,startLine:4,endLine:6,lineCount:10,leading:1,pitch:25.5,measuredLineCount:10,measuredPitch:25.5,childIndex:0,currentHeight:60,removedMarginTop:5};
test('computes fractional windows and projects later flow after removing a margin',()=>{
  assert.deepEqual(prepare([60,100],86,[s]),{failure:null,projected:86,windows:[{nodeIndex:7,plannedStartLine:3,heightPx:51,offsetPx:-127.5}]});
  assert.deepEqual(prepare([60,100],85,[s]),{failure:'budget',projected:86,windows:[]});
});
test('does not emit a partial window plan for stale measurements or invalid projection',()=>{
  for(const bad of [{measuredPitch:25},{measuredLineCount:9},{endLine:11},{currentHeight:NaN}])assert.equal(prepare([60],100,[{...s,...bad}]).failure,'stale');
  assert.deepEqual(prepare([60],100,[s,s]),{failure:'budget',projected:null,windows:[]});
});

test('allows the last measured line with a leading break outside the measured line count',()=>{
  assert.deepEqual(prepare([60],100,[{...s,startLine:8,endLine:10}]).windows,[{nodeIndex:7,plannedStartLine:3,heightPx:51,offsetPx:-229.5}]);
});
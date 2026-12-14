import assert from 'node:assert/strict';
import {registerHooks} from 'node:module';
import {test} from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  return next(specifier.startsWith('./paragraph-repair-') ? specifier+'.ts' : specifier,context);
}});
const {measureParagraphRepairGroup:measure}=await import('../../packages/vue-docx/src/composables/paragraph-repair-measure-group.ts');
hook.deregister();

const first={nodeIndex:1,text:'AXB',offsets:[1],pages:[0,1],plannedCuts:[0,1,2]};
const second={...first,nodeIndex:2,pages:[1,2]};
const root={isConnected:true, get ownerDocument(){throw Error('unexpected DOM read');}};
const budget={maxPages:3,maxCodeUnitsPerPage:4,maxSliceReads:4,maxTotalCodeUnits:16,isCurrent:()=>true,
  yieldBetweenPages(){throw Error('unexpected yield');}};
const align=()=>{throw Error('unexpected alignment');};

test('rejects aggregate cost before measuring the first candidate',async()=>{
  for(const limits of [{maxPages:2},{maxSliceReads:3},{maxTotalCodeUnits:15}]){
    assert.equal(await measure(root,[first,second],{...budget,...limits},align),null);
  }
});

test('rejects duplicate nodes and pre-aborted groups before DOM work',async()=>{
  assert.equal(await measure(root,[first,first],budget,align),null);
  assert.equal(await measure(root,[first,second],{...budget,signal:AbortSignal.abort()},align),null);
});

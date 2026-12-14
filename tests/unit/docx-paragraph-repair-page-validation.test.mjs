import assert from 'node:assert/strict';
import { registerHooks } from 'node:module';
import { test } from 'node:test';
const hook=registerHooks({resolve(specifier,context,next){
  return next(['./paragraph-repair-page-checks','./paragraph-repair-slice-check'].includes(specifier)?specifier+'.ts':specifier,context);
}});
const {checkParagraphRepairPage:checkPage}=await import('../../packages/vue-docx/src/composables/paragraph-repair-page-validation.ts');
hook.deregister();
const target={host:{},text:'AB',charTops:[0,20],mask:[2,2],paperOverflow:0};
const neighbor={host:{},text:'C',charTops:[0],mask:[2],paperOverflow:0};
const before=[target,neighbor], trial={...target,mask:[0,2]};
const targets=[{host:target.host,startLine:1,endLine:2}];

const children=[{element:target.host,bottom:20},{element:{},bottom:40}];
const page=(remaining,hosts)=>({remaining,end:100,hosts,children});
const check=(remaining,before,after,targets)=>checkPage(page(remaining,before),page(remaining,after),targets);

test('rejects added, removed, replaced or reordered non-paragraph body children',()=>{
  const baseline=page(10,before), after=page(0,[trial,neighbor]);
  assert.equal(checkPage(baseline,after,targets),null);
  for(const changed of [[...children,{element:{},bottom:50}],[children[0]],[children[0],{...children[1],element:{}}],[...children].reverse()]){
    assert.equal(checkPage(baseline,{...after,children:changed},targets),'children');
  }
});
test('matches host identity independent of measurement order',()=>{
  assert.equal(check(0,before,[neighbor,trial],targets),null);
  assert.equal(check(-0.01,before,[neighbor,trial],targets),'budget');
  assert.equal(check(NaN,before,[neighbor,trial],targets),'budget');
  for(const after of [[trial],[trial,{...neighbor,host:{}}],[trial,trial]]){
    assert.equal(check(0,before,after,targets),'hosts');
  }
  assert.equal(check(0,before,[trial,neighbor],[...targets,...targets]),'hosts');
  assert.equal(check(0,before,[trial,neighbor],[{...targets[0],host:{}}]),'hosts');
});

test('rejects target drift and unchanged-length neighbor text changes',()=>{
  assert.equal(check(0,before,[{...trial,mask:[2,0]},neighbor],targets),'slice');
  assert.equal(check(0,before,[trial,{...neighbor,text:'D'}],targets),'neighbor');
  assert.equal(check(0,before,[trial,{...neighbor,mask:[1]}],targets),'neighbor');
});

const {matchesParagraphRepairRestoration: restored}=await import('../../packages/vue-docx/src/composables/paragraph-repair-page-validation.ts');
test('requires exact restored page geometry and neighbor snapshots',()=>{
  const snapshot={end:100,remaining:10,children:[{element:{},bottom:90}],hosts:before};
  assert.equal(restored(snapshot,{...snapshot,hosts:[neighbor,target]}),true);
  assert.equal(restored(snapshot,{...snapshot,end:99}),false);
  assert.equal(restored(snapshot,{...snapshot,children:[{...snapshot.children[0],bottom:91}]}),false);
  assert.equal(restored(snapshot,{...snapshot,children:[{element:{},bottom:90}]}),false);
  assert.equal(restored(snapshot,{...snapshot,hosts:[target,{...neighbor,host:{}}]}),false);
  assert.equal(restored(snapshot,{...snapshot,hosts:[target,{...neighbor,charTops:[1]}]}),false);
  assert.equal(restored(snapshot,{...snapshot,hosts:[target,{...neighbor,mask:[1]}]}),false);
});

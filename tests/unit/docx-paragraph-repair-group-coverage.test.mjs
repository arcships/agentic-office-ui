import assert from 'node:assert/strict';
import {test} from 'node:test';
import {checkParagraphRepairGroupCoverage as check} from '../../packages/vue-docx/src/composables/paragraph-repair-coverage.ts';
const targets=[{node:8,text:'A B',pages:[4,5]},{node:9,text:'中',pages:[5]}];
const pages=[{pageIndex:4,masks:[{node:8,mask:[2,0]}]},{pageIndex:5,masks:[{node:9,mask:[2]},{node:8,mask:[0,2]}]}];
test('requires all expected physical pages and retains missing text in the denominator',()=>{
  assert.deepEqual(check(targets,[...pages].reverse()),{complete:true,coverage:[{node:8,count:2,unique:2},{node:9,count:1,unique:1}]});
  assert.deepEqual(check(targets,[pages[0]]),{complete:false,coverage:[{node:8,count:2,unique:0},{node:9,count:1,unique:0}]});
});
test('rejects extra or duplicated physical pages even if their masks are empty',()=>{
  for(const pageIndex of [4,6])assert.equal(check(targets,[...pages,{pageIndex,masks:[]}]).complete,false);
  assert.equal(check([...targets,targets[0]],pages).complete,false);
  assert.equal(check([],[]).complete,false);
});

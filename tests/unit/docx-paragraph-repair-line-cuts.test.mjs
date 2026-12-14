import assert from 'node:assert/strict';
import { test } from 'node:test';
import { resolveParagraphRepairLineCuts as cuts } from '../../packages/vue-docx/src/composables/paragraph-repair-line-cuts.ts';
const nl=String.fromCharCode(10), tab=String.fromCharCode(9), nbsp=String.fromCharCode(160);
const text=nl+'A'+tab+'B'+nl+'C'+nl+'D';
const measured={text:text.replace(tab,nbsp),charTops:[5,5,30.5,56]};

test('preserves UTF-16 model offsets, leading break and tab equivalence',()=>{
  assert.deepEqual(cuts(text,[0,4,6],measured),{lineCount:3,pitch:25.5,leading:1,cuts:[1,2]});
});

test('rejects text drift, malformed offsets and nonuniform or nonadjacent rows',()=>{
  assert.equal(cuts(text,[0,4,6],{...measured,text:measured.text.replace('C','X')}),null);
  assert.equal(cuts(text,[0,6,4],measured),null);
  assert.equal(cuts(text,[0,3],measured),null);
  assert.equal(cuts(text,[4],{...measured,charTops:[5,5,5,30.5]}),null);
  assert.equal(cuts(text,[4],{...measured,charTops:[5,5,30.5,60]}),null);
  assert.equal(cuts(text,[4],{...measured,charTops:[5,5,30.5]}),null);
  assert.equal(cuts('A'+nl+'B'+nl,[3],{text:'A'+nl+'B'+nl,charTops:[0,20]}),null);
});

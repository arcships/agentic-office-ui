import assert from 'node:assert/strict';
import { test } from 'node:test';
import { registerHooks } from 'node:module';

const hook=registerHooks({resolve(specifier, context, next) {
  if (context.parentURL?.endsWith('/explicit-paragraph-repair-candidates.ts') &&
    ['./explicit-page-break-alignment', './paragraph-repair-groups'].includes(specifier)) return next(specifier+'.ts',context);
  return next(specifier,context);
}});
const {collectExplicitParagraphRepairCandidates: collect}=await import('../../packages/docx-core/src/layout/explicit-paragraph-repair-candidates.ts');
hook.deregister();

const br='<w:br w:type="page"/>';
const t=value=>'<w:t>'+value+'</w:t>';
const paragraph=(body,text)=>({type:'paragraph',sourceXml:'<w:p><w:r>'+body+'</w:r></w:p>',children:[{type:'text',text}]});
const candidate=()=>paragraph(t('A')+br+t('B'),'A'+String.fromCharCode(10)+'B');
const range=(nodeIndex,startLineIndex,endLineIndex,totalLineCount=2)=>({nodeIndex,paragraphLineRange:{startLineIndex,endLineIndex,totalLineCount,lineHeightPx:18}});

test('groups complete, shared page slices without altering ownership', () => {
  const {candidates,groups}=collect([candidate(),candidate(),candidate()],[[range(0,0,1)],[range(0,1,2),range(1,0,1)],[range(1,1,2)],[],[range(2,0,1)],[range(2,1,2)]]);
  assert.deepEqual(groups,[[0,1,2],[4,5]]);
  assert.deepEqual(candidates.map(c=>c.slices.map(s=>s.pageIndex)),[[0,1],[1,2],[4,5]]);
  assert.deepEqual(candidates[0].markers,[{position:'internal',modelOffset:1}]);
});

test('rejects same-page columns, holes, unsliced duplicates and incompatible totals', () => {
  for(const pages of [
    [[range(0,0,1),range(0,1,2)]], [[range(0,0,1,3)],[range(0,2,3,3)]],
    [[range(0,0,1)],[range(0,1,2)],[{nodeIndex:0}]], [[range(0,0,1)],[range(0,1,2,3)]],
    [[range(0,0,1,3)],[range(0,1,2,3)]],
  ]) assert.deepEqual(collect([candidate()],pages),{candidates:[],groups:[]});
});

test('ignores rendered markers and rejects trailing breaks pending a layout contract', () => {
  const lf=String.fromCharCode(10);
  for(const node of [paragraph(t('A')+'<w:lastRenderedPageBreak/>'+t('B'),'AB'),paragraph(t('A')+br+t('B')+br,'A'+lf+'B'+lf)])
    assert.deepEqual(collect([node],[[range(0,0,1)],[range(0,1,2)]]),{candidates:[],groups:[]});
});

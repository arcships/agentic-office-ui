import assert from "node:assert/strict";
import { test } from "node:test";
import { alignExplicitParagraphPageBreaks } from "../../packages/docx-core/src/layout/explicit-page-break-alignment.ts";

const page = '<w:br w:type="page"/>';
const run = content => '<w:r>' + content + '</w:r>';
const text = content => '<w:t>' + content + '</w:t>';
function paragraph(xml, ...runs) {
  return {
    type: "paragraph",
    sourceXml: '<w:p>' + xml + '</w:p>',
    children: runs.map(text => ({ type: "text", text })),
  };
}

test("preserves each explicit break in UTF-16 model coordinates", () => {
  const p = paragraph(run(page + page + text('&#x1f600;&amp;') + '<w:tab/>' + page + page +
    text('B') + "<w:br w:type = 'page'/>") + run(page), "\n\n", "😀&\t", "\n\nB\n\n");
  assert.deepEqual(alignExplicitParagraphPageBreaks(p), [
    { modelOffset: 0, position: "leading" },
    { modelOffset: 1, position: "leading" },
    { modelOffset: 6, position: "internal" },
    { modelOffset: 7, position: "internal" },
    { modelOffset: 9, position: "trailing" },
    { modelOffset: 10, position: "trailing" },
  ]);
  assert.deepEqual(alignExplicitParagraphPageBreaks(paragraph(run(page + page), "\n\n")), [
    { modelOffset: 0, position: "only" },
    { modelOffset: 1, position: "only" },
  ]);
});

test("aligns both the imported and the restored no-break-hyphen text", () => {
  const content = run(text('long') + '<w:noBreakHyphen/>' + text('term') + page + text('B'));
  assert.deepEqual(alignExplicitParagraphPageBreaks(paragraph(content, 'longterm\nB')), [
    { modelOffset: 8, position: "internal" },
  ]);
  assert.deepEqual(alignExplicitParagraphPageBreaks(paragraph(content, 'long\u2011term\nB')), [
    { modelOffset: 9, position: "internal" },
  ]);
});

test("ignores cached and property markers without treating line breaks as pages", () => {
  const xml = '<w:pPr><w:pageBreakBefore/></w:pPr>' + run('<w:rPr><w:b/></w:rPr>' +
    text('A') + '<w:lastRenderedPageBreak/><w:br/><w:cr/>' + page + text('B'));
  assert.deepEqual(alignExplicitParagraphPageBreaks(paragraph(xml, 'A\n\n\nB')), [
    { modelOffset: 3, position: "internal" },
  ]);
  assert.equal(alignExplicitParagraphPageBreaks(paragraph(run(text('A') + '<w:lastRenderedPageBreak/>'), 'A')), undefined);
});

test("fails closed for mismatched text, fields, revisions and malformed OOXML", () => {
  for (const [xml, model] of [
    [run(text('AA') + page + text('B')), 'AB\nB'],
    ['<w:ins>' + run(text('A') + page) + '</w:ins>', 'A\n'],
    [run('<w:fldChar w:fldCharType="begin"/>' + page), '\n'],
    [run('<w:footnoteReference w:id="1"/>' + page), '\n'],
    [run(text('&#x110000;') + page), '\n'],
    [run(text('&bad;') + page), '&bad;\n'],
    [run(text('A') + page).replace('</w:r>', '</w:p>'), 'A\n'],
  ]) assert.equal(alignExplicitParagraphPageBreaks(paragraph(xml, model)), undefined, xml);
});

test("does not interpret a page type embedded in another attribute", () => {
  const fake = "<w:br other='x w:type=\"page\"'/>";
  assert.equal(alignExplicitParagraphPageBreaks(paragraph(run(fake), "\n")), undefined);
  assert.equal(alignExplicitParagraphPageBreaks(paragraph(run('<w:br w:type="page" w:type="textWrapping"/>'), "\n")), undefined);
});

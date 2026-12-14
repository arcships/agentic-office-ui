import assert from 'node:assert/strict';
import { test } from 'node:test';
import { renderParagraphRepairWindow as render } from '../../packages/vue-docx/src/render/paragraph-repair-window.ts';

const geometry = { heightPx: 127.5, offsetPx: -76.5 };
const html = '<span>A &amp; B</span>';

test('wraps existing HTML without changing it or rounding geometry', () => {
  assert.deepEqual(render(html, geometry, 3, 'published'), {
    html: '<div data-repair-version="1" style="margin-top:-76.5px">'+html+'</div>',
    height: '127.5px',
    marginTop: '0px',
  });
  assert.equal(render(html, {...geometry, offsetPx: 0}, 0, 'trial').marginTop, undefined);
  assert.match(render(html, geometry, 3, 'trial').html, /data-repair-version="0"/);
});

test('rejects invalid geometry and planned starts', () => {
  for (const change of [{heightPx: 0}, {heightPx: NaN}, {heightPx: Infinity}, {offsetPx: 1}, {offsetPx: -Infinity}]) {
    assert.equal(render(html, {...geometry, ...change}, 3, 'trial'), undefined);
  }
  for (const start of [-1, 1.5, Infinity]) assert.equal(render(html, geometry, start, 'trial'), undefined);
});

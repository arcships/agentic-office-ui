import { chromium } from 'playwright';
import { existsSync } from 'node:fs';

// This probe checks rendered fragments, not coverage against the DOCX source.
// It does not detect general occlusion, and DOM Range boxes are not glyph ink.
const [docx, baseUrl = 'http://localhost:5173', minimumChecked = '0'] = process.argv.slice(2);
const minimum = Number(minimumChecked);
if (!docx || !existsSync(docx) || !Number.isSafeInteger(minimum) || minimum < 0 || process.argv.length > 5) {
  throw new Error('Usage: node check-slice-coverage.mjs <docx> [base-url] [minimum-checked]');
}
const viewerUrl = new URL('/#/docx-viewer', baseUrl);
const browser = await chromium.launch();
try {
  const page = await browser.newPage({ viewport: { width: 1400, height: 1000 } });
  await page.goto(viewerUrl.href);
  await page.locator('[data-testid="docx-file-input"]').setInputFiles(docx);
  await page.locator('[data-testid="page-status"][data-state="ready"]').waitFor({ timeout: 120000 });
  await page.evaluate(async () => { await document.fonts.ready; window.dispatchEvent(new Event('beforeprint')); });
  // Keep screen CSS; use the viewer's print lifecycle only to mount every page.
  await page.waitForFunction(() => {
    const count = Number(document.querySelector('[data-docx-page-count]')?.dataset.docxPageCount);
    const pages = [...document.querySelectorAll('[data-docx-page-wrapper]')];
    return count > 0 && pages.length === count && pages.every((p,i) => +p.dataset.docxPageIndex === i && p.querySelector('[data-docx-page-surface]'));
  });
  const signature = () => page.locator('[data-docx-page-wrapper]').evaluateAll(pages => pages.map(p => [p.dataset.docxPageSegmentationKey, p.dataset.docxPageRevision]));
  let previous = '', stable = false;
  for (let i = 0; i < 16; i++) {
    await page.waitForTimeout(250);
    const current = JSON.stringify(await signature());
    if (current === previous && i >= 4) { stable = true; break; }
    previous = current;
  }
  if (!stable) throw new Error('Pagination did not settle');
  const report = await page.evaluate(() => {
    const root = document.querySelector('[data-docx-page-count]');
    const bodies = [...root.querySelectorAll('[data-docx-page-body]')];
    const pageOf = el => Number(el.closest('[data-docx-page-index]').dataset.docxPageIndex) + 1;
    const dimension = (a,b,lo,hi) => Math.max(0,Math.min(b,hi)-Math.max(a,lo));
    const isClip = s => ['hidden','auto','scroll','clip'].includes(s);
    const groups = new Map();
    for (const body of bodies) for (const host of body.querySelectorAll('[data-docx-table-cell-paragraph-host]')) {
      const key = host.dataset.docxSourceId;
      if (!key) throw new Error('Missing cell paragraph source ID');
      let list = groups.get(key);
      if (!list) groups.set(key, list = []);
      list.push(host);
    }
    const out = [];
    for (const [id, hosts] of groups) {
      if (!hosts.some(host => host.closest('.docx-table-cell-content[style*="overflow: hidden"]'))) continue;
      const chars = new Map(), texts = new Set();
      for (const host of hosts) {
        const wrap = host.closest('[data-docx-page-wrapper]');
        let offset = 0;
        const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
        for (let node; (node = walker.nextNode()); ) {
          let left = -Infinity, top = -Infinity, right = Infinity, bottom = Infinity;
          for (let el = node.parentElement; el && el !== wrap.parentElement; el = el.parentElement) {
            const css = getComputedStyle(el);
            const r = el.getBoundingClientRect();
            const sx = el.offsetWidth ? r.width / el.offsetWidth : 1;
            const sy = el.offsetHeight ? r.height / el.offsetHeight : 1;
            const x = r.left + sx * el.clientLeft, y = r.top + sy * el.clientTop;
            if (isClip(css.overflowX) && css.display !== 'inline') { left = Math.max(left,x); right = Math.min(right,x+sx*el.clientWidth); }
            if (isClip(css.overflowY) && css.display !== 'inline') { top = Math.max(top,y); bottom = Math.min(bottom,y+sy*el.clientHeight); }
          }
          const range = document.createRange();
          let i = 0;
          for (const char of node.data) {
            if (char.trim() && !/[\u200b-\u200f\u2060\uFEFF]/u.test(char)) {
              range.setStart(node, i); range.setEnd(node, i + char.length);
              const r = range.getBoundingClientRect();
              if (r.width > 0.1 && r.height > 0.1) {
                const x = dimension(r.left,r.right,left,right), y = dimension(r.top,r.bottom,top,bottom);
                const hit = x > 0.1 && y > 0.1;
                const full = hit && r.width-x <= 0.8 && r.height-y <= 0.8;
                let group = chars.get(offset+i);
                if (!group) chars.set(offset+i, group = []);
                group.push({ page: pageOf(host), hit, full, missingY: Math.round((r.height-y)*10)/10 });
              }
            }
            i += char.length;
          }
          offset += i;
        }
        texts.add(host.textContent);
      }
      const entries = [...chars.values()];
      const missing = entries.filter(c => !c.some(x => x.hit));
      const partial = entries.filter(c => c.some(x => x.hit) && !c.some(x => x.full));
      const duplicate = entries.filter(c => c.filter(x => x.full).length > 1);
      out.push({ id, pages: hosts.map(pageOf), textVariants: texts.size, chars: entries.length, missing: missing.length, partial: partial.length, duplicate: duplicate.length, partialExample: partial[0] });
    }
    return { bodies: bodies.map(b => [pageOf(b), b.clientHeight,b.scrollHeight,b.clientWidth,b.scrollWidth]), overflowElements: bodies.filter(b => b.scrollHeight > b.clientHeight).map(b => {
      const br = b.getBoundingClientRect(), y = br.top + b.clientHeight * (br.height / b.offsetHeight);
      return { page: pageOf(b), key: b.closest('[data-docx-page-wrapper]').dataset.docxPageSegmentationKey, tables: [...b.querySelectorAll('.docx-table-host')].map(e => ({node:e.dataset.docxTableNodeIndex, top:Math.round(e.getBoundingClientRect().top-br.top), h:e.offsetHeight, rows:[...e.querySelectorAll('tr')].map(r=>[r.dataset.docxTableRowIndex,r.offsetHeight,r.querySelector('.docx-table-cell-content')?.style.height,r.style.height,r.querySelector('.docx-table-cell-flow')?.style.marginTop])})), elements: [...b.querySelectorAll('.docx-table-host, tr, [data-docx-paragraph-host]')].filter(e => e.getBoundingClientRect().bottom > y + 0.5).map(e => [e.tagName,e.dataset.docxSourceId ?? e.dataset.docxTableNodeIndex, Math.round((e.getBoundingClientRect().bottom-y)*10)/10]).slice(0,12) };
    }), checked: out.length, affected: out.filter(x => x.missing || x.partial || x.duplicate || x.textVariants !== 1) };
  });
  const overflow = report.bodies.filter(([, height, scrollHeight, width, scrollWidth]) =>
    scrollHeight > height || scrollWidth > width);
  console.log(JSON.stringify({ ...report, overflow }, null, 2));
  if (report.checked < minimum || report.affected.length || overflow.length) process.exitCode = 1;
} finally { await browser.close(); }

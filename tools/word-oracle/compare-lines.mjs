#!/usr/bin/env node
/** Line-level diff: Word PDF lines vs our viewer.json lineRects (CSS px). */
import { readFileSync, writeFileSync } from 'node:fs';
const args = process.argv.slice(2);
const get = (k) => { const i = args.indexOf(k); return i >= 0 ? args[i + 1] : undefined; };
const linesPath = get('--lines');
const viewerPath = get('--viewer');
const jsonOut = get('--json');
const maxLines = Number(get('--max') ?? 30);
if (!linesPath || !viewerPath) { console.log('usage: compare-lines.mjs --lines <lines.json> --viewer <viewer.json> [--max N] [--json out]'); process.exit(2); }
const norm = (s) => String(s ?? '').replace(/\s+/g, '');
const wj = JSON.parse(readFileSync(linesPath, 'utf8'));
const vj = JSON.parse(readFileSync(viewerPath, 'utf8'));
const PT = 4 / 3;
const wordLines = [];
for (const pg of wj.pages) for (const l of pg.lines) { const t = norm(l.text); if (!t) continue; wordLines.push({ page: pg.page, y: l.yPt * PT, x: l.xPt * PT, size: l.sizePt, text: l.text, t }); }
// Our lineRects: multiple rects per visual line (mixed spans) -> merge by y.
// PDF line y is the text baseline; our rect y is the box top, so convert:
// baseline ≈ top + 0.9 × height (checked: 12pt 93.2+15.3=108.5 vs Word 108.6).
const rawRects = [];
for (const p of vj.paragraphs) for (const r of (p.lineRects || [])) { const t = norm(r.text); if (!t) continue; rawRects.push({ page: p.pageIndex, y: r.yPx, x: r.xPx, h: r.heightPx ?? 0, text: r.text, t }); }
rawRects.sort((a, b) => a.page - b.page || a.y - b.y || a.x - b.x);
const dedup = [];
for (const r of rawRects) {
  const prev = dedup[dedup.length - 1];
  if (prev && prev.page === r.page && Math.abs(prev.top - r.y) <= 2.5) {
    prev.parts.push({ x: r.x, text: r.text ?? '' });
    prev.h = Math.max(prev.h, r.h);
    prev.t = norm(prev.parts.slice().sort((a, b) => a.x - b.x).map((p) => p.text).join(''));
    prev.text = prev.parts.slice().sort((a, b) => a.x - b.x).map((p) => p.text).join('');
    continue;
  }
  dedup.push({ page: r.page, top: r.y, x: r.x, h: r.h, text: r.text, t: r.t, parts: [{ x: r.x, text: r.text ?? '' }] });
}
for (const l of dedup) { l.y = l.top + 0.9 * l.h; }
const keyOf = (t) => t.slice(0, 12);
const used = new Set();
const pairs = [], onlyWord = [], onlyOurs = [];
let oi = 0;
for (const w of wordLines) {
  let found = -1;
  for (let k = oi; k < Math.min(dedup.length, oi + 16); k += 1) {
    if (used.has(k)) continue;
    const c = dedup[k];
    if (c.t === w.t || keyOf(c.t) === keyOf(w.t) || c.t.startsWith(w.t.slice(0, 10)) || w.t.startsWith(c.t.slice(0, 10))) { found = k; break; }
  }
  if (found < 0) { onlyWord.push(w); continue; }
  used.add(found);
  const c = dedup[found];
  pairs.push({ page: w.page, dy: c.y - w.y, dx: c.x - w.x, wordY: w.y, ourY: c.y, text: (w.text || '').slice(0, 30), pageMatch: c.page === w.page, ourPage: c.page });
  oi = found + 1;
}
for (let k = 0; k < dedup.length; k += 1) if (!used.has(k)) onlyOurs.push(dedup[k]);
const absDy = pairs.map((p) => Math.abs(p.dy)).sort((a, b) => a - b);
const p95 = absDy.length ? absDy[Math.min(absDy.length - 1, Math.floor(absDy.length * 0.95))] : 0;
const maxDy = absDy.length ? absDy[absDy.length - 1] : 0;
console.log('word lines ' + wordLines.length + ' our lines ' + dedup.length + ' paired ' + pairs.length + ' onlyWord ' + onlyWord.length + ' onlyOurs ' + onlyOurs.length);
console.log('dy median ' + (absDy[Math.floor(absDy.length / 2)] ?? 0).toFixed(1) + ' p95 ' + p95.toFixed(1) + ' max ' + maxDy.toFixed(1));
const firstBad = pairs.findIndex((p) => Math.abs(p.dy) > 2.5 || !p.pageMatch);
if (firstBad >= 0) {
  console.log('first divergent pair #' + firstBad);
  for (const p of pairs.slice(Math.max(0, firstBad - 2), firstBad + maxLines)) console.log('  p' + p.page + '->' + p.ourPage + ' dy ' + p.dy.toFixed(1) + ' dx ' + p.dx.toFixed(1) + ' | ' + p.text);
}
if (onlyWord.length) { console.log('word-only lines:'); for (const l of onlyWord.slice(0, 10)) console.log('  p' + l.page + ' y ' + l.y.toFixed(0) + ' | ' + l.text.slice(0, 30)); }
if (onlyOurs.length) { console.log('our-only lines:'); for (const l of onlyOurs.slice(0, 10)) console.log('  p' + l.page + ' y ' + l.y.toFixed(0) + ' | ' + l.text.slice(0, 30)); }
if (jsonOut) writeFileSync(jsonOut, JSON.stringify({ pairs, onlyWord, onlyOurs }, null, 1));

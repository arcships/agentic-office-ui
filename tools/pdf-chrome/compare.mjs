#!/usr/bin/env node
/** PDF editor chrome study comparison (issue #285). */
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const captures = path.join(root, "docs/testing/pdf-editor-study/captures");
const log = JSON.parse(readFileSync(path.join(captures, "capture-log.json"), "utf8"));
const entries = new Map(log.entries.map((e) => [`${e.app}|${e.viewport}|${e.theme}|${e.state}`, e]));
const states = [...new Set(log.entries.map((e) => e.state))];
const viewports = [...new Set(log.entries.map((e) => e.viewport))];
const themes = [...new Set(log.entries.map((e) => e.theme))];
const PAIR_STATES = new Set(["default", "focus", "left-open", "right-open", "search-open", "more-open", "page-edit", "properties-dialog", "shortcuts-dialog", "mode-view", "mode-sign", "mode-forms", "mode-redact"]);
function identify(file) { const [width, height] = execFileSync("identify", ["-format", "%w %h", file], { encoding: "utf8" }).trim().split(" ").map(Number); return { width, height }; }
function metric(reference, other, flag) {
  const args = ["compare", "-metric", flag];
  if (flag === "AE") args.push("-fuzz", "1%");
  args.push(reference, other, "null:");
  try { execFileSync("magick", args, { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }); return 0; }
  catch (error) { const m = `${error.stderr ?? ""}`.match(/\(([0-9.e-]+)\)/); return m ? Number(m[1]) : null; }
}
function side(reference, other, destination, width, height) {
  mkdirSync(path.dirname(destination), { recursive: true });
  execFileSync("magick", [reference, "-background", "#e5e7eb", "-gravity", "northwest", "-extent", `${width}x${height}`, other, "-background", "#e5e7eb", "-gravity", "northwest", "-extent", `${width}x${height}`, "+append", destination], { stdio: "ignore" });
}
function collect(app) {
  const rows = [];
  for (const viewport of viewports) for (const theme of themes) for (const state of states) {
    const reference = entries.get(`reference|${viewport}|${theme}|${state}`);
    const other = entries.get(`${app}|${viewport}|${theme}|${state}`);
    if (!reference || !other) continue;
    const rp = path.join(root, reference.screenshot); const op = path.join(root, other.screenshot);
    if (!existsSync(rp) || !existsSync(op)) continue;
    const rd = identify(rp); const od = identify(op);
    const same = rd.width === od.width && rd.height === od.height;
    rows.push({ state, viewport, theme, reference: rd, other: od, sameSize: same, rmseNormalized: same ? Number(metric(rp, op, "RMSE").toFixed(5)) : null, changedPixelRatio: same ? Number(metric(rp, op, "AE").toFixed(5)) : null });
    if (PAIR_STATES.has(state)) side(rp, op, path.join(captures, "compare", `reference-${app}`, viewport, theme, `${state}.png`), Math.max(rd.width, od.width), Math.max(rd.height, od.height));
  }
  return rows;
}
function summary(rows) {
  const map = new Map(); for (const r of rows) { const l = map.get(r.state) ?? []; l.push(r); map.set(r.state, l); }
  return [...map].map(([state, items]) => { const same = items.filter((i) => i.sameSize); const rmse = same.map((i) => i.rmseNormalized).filter((v) => v != null).sort((a, b) => a - b); const changed = same.map((i) => i.changedPixelRatio).filter((v) => v != null).sort((a, b) => a - b); const median = (values) => values.length === 0 ? null : values.length % 2 ? values[(values.length - 1) / 2] : (values[values.length / 2 - 1] + values[values.length / 2]) / 2;
    return { state, cases: items.length, sizeMatches: same.length, medianRmse: median(rmse), medianChanged: median(changed), otherHeights: [...new Set(items.map((i) => i.other.height))].sort((a, b) => a - b), referenceHeights: [...new Set(items.map((i) => i.reference.height))].sort((a, b) => a - b) }; });
}
const subjectRows = collect("subject"); const specRows = collect("spec");
writeFileSync(path.join(captures, "gap-report.json"), `${JSON.stringify({ generatedAt: new Date().toISOString(), subject: { rows: subjectRows, summary: summary(subjectRows) }, spec: { rows: specRows, summary: summary(specRows) } }, null, 2)}\n`);
function table(title, rows) { const lines = [`## ${title}`, "", "| State | Cases | Same size | Median RMSE | Median changed px | Other heights | Reference heights |", "|---|---:|---:|---:|---:|---|---|"]; for (const r of rows) lines.push(`| ${r.state} | ${r.cases} | ${r.sizeMatches}/${r.cases} | ${r.medianRmse == null ? "—" : `${(r.medianRmse * 100).toFixed(2)}%`} | ${r.medianChanged == null ? "—" : `${(r.medianChanged * 100).toFixed(2)}%`} | ${r.otherHeights.join(", ")} | ${r.referenceHeights.join(", ")} |`); lines.push(""); return lines; }
writeFileSync(path.join(captures, "comparison.md"), `${["# PDF editor chrome — automated comparison", "", `Generated ${new Date().toISOString()}. Source: \`capture-log.json\`.`, "", "RMSE/changed pixels are computed only when captures have identical dimensions.", "", ...table("Reference vs subject", summary(subjectRows)), ...table("Reference vs simplified spec", summary(specRows))].join("\n")}\n`);
console.log(`▸ ${path.relative(root, path.join(captures, "comparison.md"))}`);

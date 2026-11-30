#!/usr/bin/env node
/** DOCX annotation-card study comparison (issue #289). */
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const captures = path.join(root, "docs/testing/docx-annotations-study/captures");
const log = JSON.parse(readFileSync(path.join(captures, "capture-log.json"), "utf8"));
const entries = new Map(log.entries.map((e) => [`${e.app}|${e.viewport}|${e.theme}|${e.state}`, e]));
const states = [...new Set(log.entries.map((e) => e.state))].filter((s) => !["comment", "tracked", "resolved-spec"].includes(s));
const viewports = [...new Set(log.entries.map((e) => e.viewport))];
const themes = [...new Set(log.entries.map((e) => e.theme))];
function identify(file) { const [width, height] = execFileSync("identify", ["-format", "%w %h", file], { encoding: "utf8" }).trim().split(" ").map(Number); return { width, height }; }
function metric(a, b) { try { execFileSync("magick", ["compare", "-metric", "AE", "-fuzz", "1%", a, b, "null:"], { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] }); return 0; } catch (error) { const m = `${error.stderr ?? ""}`.match(/\(([0-9.e-]+)\)/); return m ? Number(m[1]) : null; } }
function crop(source, target, rect, width, height) { mkdirSync(path.dirname(target), { recursive: true }); execFileSync("magick", [source, "-crop", `${width}x${height}+${rect.x}+${rect.y}`, "+repage", target], { stdio: "ignore" }); }
const rows = [];
for (const viewport of viewports) for (const theme of themes) for (const state of states) {
  const ref = entries.get(`reference|${viewport}|${theme}|${state}`); const sub = entries.get(`subject|${viewport}|${theme}|${state}`);
  if (!ref || !sub || ref.error || sub.error) continue;
  const rc = ref.metrics?.cards?.[0]?.rect; const sc = sub.metrics?.cards?.[0]?.rect;
  rows.push({ state, viewport, theme, referenceCards: ref.metrics?.cards?.length ?? 0, subjectCards: sub.metrics?.cards?.length ?? 0, referenceCard: rc ? { width: rc.width, height: rc.height } : null, subjectCard: sc ? { width: sc.width, height: sc.height } : null, referenceGutter: ref.metrics?.gutter ?? null, subjectGutter: sub.metrics?.gutter ?? null });
}
const specRows = [];
const specPairs = { comment: "comments-open", tracked: "tracked-delete", resolved: "resolved" };
for (const viewport of viewports) for (const theme of themes) for (const [specState, refState] of Object.entries(specPairs)) {
  const spec = entries.get(`spec|${viewport}|${theme}|${specState}`); const ref = entries.get(`reference|${viewport}|${theme}|${refState}`);
  if (!spec || !ref || spec.error || ref.error) continue;
  const specPath = path.join(root, spec.screenshot); const refPath = path.join(root, ref.screenshot);
  if (!existsSync(specPath) || !existsSync(refPath)) continue;
  const sd = identify(specPath); const card = ref.metrics?.cards?.[0]; if (!card) continue;
  const width = Math.min(sd.width, card.rect.width); const height = Math.min(sd.height, card.rect.height);
  const cropPath = path.join(captures, "compare", "reference-card", viewport, theme, `${specState}.png`);
  crop(refPath, cropPath, { x: card.rect.x - ref.clip.x, y: card.rect.y - ref.clip.y }, width, height);
  const changed = metric(specPath, cropPath);
  specRows.push({ state: specState, viewport, theme, spec: sd, reference: { width, height }, changedPixelRatio: changed == null ? null : Number(changed.toFixed(5)), crop: path.relative(root, cropPath) });
}
writeFileSync(path.join(captures, "gap-report.json"), `${JSON.stringify({ generatedAt: new Date().toISOString(), geometry: rows, spec: specRows }, null, 2)}\n`);
const lines = ["# DOCX annotations — automated comparison", "", `Generated ${new Date().toISOString()}.`, "", "Gutter/card geometry comes from the state log. Card pixels are compared only for the simplified card prototype against the matching reference card.", "", "## Reference vs subject card geometry", "", "| State | Viewport | Theme | Ref cards | Subj cards | Ref card | Subj card | Ref gutter | Subj gutter |", "|---|---|---|---:|---:|---|---|---|---|"];
for (const r of rows) lines.push(`| ${r.state} | ${r.viewport} | ${r.theme} | ${r.referenceCards} | ${r.subjectCards} | ${r.referenceCard ? `${r.referenceCard.width}×${r.referenceCard.height}` : "—"} | ${r.subjectCard ? `${r.subjectCard.width}×${r.subjectCard.height}` : "—"} | ${r.referenceGutter ? `${r.referenceGutter.width}×${r.referenceGutter.height}` : "—"} | ${r.subjectGutter ? `${r.subjectGutter.width}×${r.subjectGutter.height}` : "—"} |`);
lines.push("", "## Simplified card vs reference card", "", "| Card | Viewport | Theme | Size | Changed px |", "|---|---|---|---:|---:|");
for (const r of specRows) lines.push(`| ${r.state} | ${r.viewport} | ${r.theme} | ${r.reference.width}×${r.reference.height} | ${r.changedPixelRatio == null ? "—" : `${(r.changedPixelRatio * 100).toFixed(2)}%`} |`);
lines.push("");
writeFileSync(path.join(captures, "comparison.md"), `${lines.join("\n")}\n`);
console.log(`▸ ${path.relative(root, path.join(captures, "comparison.md"))}`);

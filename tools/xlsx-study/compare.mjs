#!/usr/bin/env node
/** XLSX editor chrome study comparison (issue #269). */
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const captures = path.join(root, "docs/testing/xlsx-editor-study/captures");
const log = JSON.parse(readFileSync(path.join(captures, "capture-log.json"), "utf8"));
const entries = new Map(log.entries.map((entry) => [`${entry.app}|${entry.viewport}|${entry.theme}|${entry.state}`, entry]));
const states = [...new Set(log.entries.map((entry) => entry.state))];
const viewports = [...new Set(log.entries.map((entry) => entry.viewport))];
const themes = [...new Set(log.entries.map((entry) => entry.theme))];
const KEY = new Set([
  "default",
  "no-selection",
  "empty-cell",
  "merge-pressed",
  "pivot-fields-pressed",
  "appbar-menu",
  "font-family-open",
  "font-size-open",
  "number-format-open",
  "number-format-custom-open",
  "sheet-select-open",
  "merge-menu-open",
  "border-menu-open",
  "border-color-open",
  "alignment-menu-open",
  "formula-escape",
  "name-box-focus",
]);

function identify(file) {
  const [width, height] = execFileSync("identify", ["-format", "%w %h", file], { encoding: "utf8" }).trim().split(" ").map(Number);
  return { width, height };
}

function metric(reference, other, flag) {
  const args = ["compare", "-metric", flag];
  if (flag === "AE") args.push("-fuzz", "1%");
  args.push(reference, other, "null:");
  try {
    execFileSync("magick", args, { encoding: "utf8", stdio: ["ignore", "pipe", "pipe"] });
    return 0;
  } catch (error) {
    const match = `${error.stderr ?? ""}`.match(/\(([0-9.e-]+)\)/);
    return match ? Number(match[1]) : null;
  }
}

function sideBySide(reference, other, destination, width, height) {
  mkdirSync(path.dirname(destination), { recursive: true });
  execFileSync("magick", [
    reference, "-background", "#e5e7eb", "-gravity", "northwest", "-extent", `${width}x${height}`,
    other, "-background", "#e5e7eb", "-gravity", "northwest", "-extent", `${width}x${height}`,
    "+append", destination,
  ], { stdio: "ignore" });
}

function collect(otherApp) {
  const rows = [];
  for (const viewport of viewports) {
    for (const theme of themes) {
      for (const state of states) {
        const reference = entries.get(`reference|${viewport}|${theme}|${state}`);
        const other = entries.get(`${otherApp}|${viewport}|${theme}|${state}`);
        if (!reference || !other) continue;
        const refPath = path.join(root, reference.screenshot);
        const otherPath = path.join(root, other.screenshot);
        if (!existsSync(refPath) || !existsSync(otherPath)) continue;
        const refDims = identify(refPath);
        const otherDims = identify(otherPath);
        const sameSize = refDims.width === otherDims.width && refDims.height === otherDims.height;
        const rmse = sameSize ? metric(refPath, otherPath, "RMSE") : null;
        const changed = sameSize ? metric(refPath, otherPath, "AE") : null;
        rows.push({
          state, viewport, theme,
          reference: refDims,
          other: otherDims,
          sameSize,
          rmseNormalized: rmse === null ? null : Number(rmse.toFixed(5)),
          changedPixelRatio: changed === null ? null : Number(changed.toFixed(5)),
        });
        if (KEY.has(state)) {
          sideBySide(refPath, otherPath, path.join(captures, "compare", `reference-${otherApp}`, viewport, theme, `${state}.png`), Math.max(refDims.width, otherDims.width), Math.max(refDims.height, otherDims.height));
        }
      }
    }
  }
  return rows;
}

function summarize(rows) {
  const byState = new Map();
  for (const row of rows) {
    const list = byState.get(row.state) ?? [];
    list.push(row);
    byState.set(row.state, list);
  }
  return [...byState.entries()].map(([state, items]) => {
    const same = items.filter((item) => item.sameSize);
    const rmse = same.map((item) => item.rmseNormalized).filter((value) => value !== null).sort((a, b) => a - b);
    const changed = same.map((item) => item.changedPixelRatio).filter((value) => value !== null).sort((a, b) => a - b);
    return {
      state,
      cases: items.length,
      sizeMatches: same.length,
      medianRmse: rmse.length ? rmse[Math.floor(rmse.length / 2)] : null,
      medianChanged: changed.length ? changed[Math.floor(changed.length / 2)] : null,
      otherHeights: [...new Set(items.map((item) => item.other.height))].sort((a, b) => a - b),
      referenceHeights: [...new Set(items.map((item) => item.reference.height))].sort((a, b) => a - b),
    };
  });
}

const subjectRows = collect("subject");
const specRows = collect("spec");
writeFileSync(path.join(captures, "gap-report.json"), `${JSON.stringify({
  generatedAt: new Date().toISOString(),
  subject: { rows: subjectRows, summary: summarize(subjectRows) },
  spec: { rows: specRows, summary: summarize(specRows) },
}, null, 2)}\n`);

function table(title, rows) {
  const lines = [
    `## ${title}`,
    "",
    "| State | Cases | Same size | Median RMSE | Median changed px | Subject heights | Reference heights |",
    "|---|---:|---:|---:|---:|---|---|",
  ];
  for (const row of rows) {
    lines.push(
      `| ${row.state} | ${row.cases} | ${row.sizeMatches}/${row.cases} | ${
        row.medianRmse === null ? "—" : `${(row.medianRmse * 100).toFixed(2)}%`
      } | ${row.medianChanged === null ? "—" : `${(row.medianChanged * 100).toFixed(2)}%`} | ${
        row.otherHeights.join(", ")
      } | ${row.referenceHeights.join(", ")} |`,
    );
  }
  lines.push("");
  return lines;
}

const lines = [
  "# XLSX editor chrome — automated comparison",
  "",
  `Generated ${new Date().toISOString()}. Source: \`capture-log.json\`.`,
  "",
  "RMSE/changed pixels are only computed when the captures have identical",
  "pixel dimensions; a missing value is a layout divergence.",
  "",
  ...table("Reference vs subject", summarize(subjectRows)),
  ...table("Reference vs simplified spec", summarize(specRows)),
];
writeFileSync(path.join(captures, "comparison.md"), `${lines.join("\n")}\n`);
console.log(`▸ ${path.relative(root, path.join(captures, "comparison.md"))}`);

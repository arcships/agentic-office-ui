#!/usr/bin/env node
/**
 * Select study comparison (issue #265).
 *
 * Reads `captures/capture-log.json`, pairs the reference with the subject and
 * with the simplified spec, and writes:
 *
 *   captures/compare/reference-subject/<viewport>/<theme>/<state>.png
 *   captures/compare/reference-spec/<viewport>/<theme>/<state>.png
 *   gap-report.json
 *
 * RMSE is only computed when both images have identical pixel dimensions;
 * otherwise the dimension delta is the finding and `rmse` stays null.
 */
import { execFileSync } from "node:child_process";
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs";
import path from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";

const here = path.dirname(fileURLToPath(import.meta.url));
const root = path.resolve(here, "../..");
const captures = path.join(root, "docs/testing/select-study/captures");
const log = JSON.parse(readFileSync(path.join(captures, "capture-log.json"), "utf8"));

const STATE_GROUPS = {
  core: ["open", "highlighted", "checked", "disabled-item", "scroll", "scroll-bottom", "keyboard", "grouped", "placeholder-open"],
  trigger: ["trigger-default", "trigger-hover", "trigger-pressed", "trigger-focus", "trigger-disabled", "trigger-invalid", "trigger-placeholder", "trigger-sm", "trigger-lg", "select-button"],
  modes: ["popper", "typeahead"],
};

const KEY_STATES = new Set([
  "trigger-default",
  "trigger-hover",
  "trigger-focus",
  "trigger-invalid",
  "open",
  "highlighted",
  "checked",
  "disabled-item",
  "scroll",
  "keyboard",
  "grouped",
  "placeholder-open",
]);

function keyOf(entry) {
  return [entry.app, entry.viewport, entry.theme, entry.state].join("|");
}

const entries = new Map(log.entries.map((entry) => [keyOf(entry), entry]));
const states = [...new Set(log.entries.map((entry) => entry.state))];
const viewports = [...new Set(log.entries.map((entry) => entry.viewport))];
const themes = [...new Set(log.entries.map((entry) => entry.theme))];

function identify(file) {
  const [width, height] = execFileSync("identify", ["-format", "%w %h", file], {
    encoding: "utf8",
  }).trim().split(" ").map(Number);
  return { width, height };
}

function rmse(reference, subject) {
  try {
    execFileSync("magick", ["compare", "-metric", "RMSE", reference, subject, "null:"], {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "pipe"],
    });
    return 0;
  } catch (error) {
    const match = `${error.stderr ?? ""}`.match(/\(([0-9.]+)\)/);
    return match ? Number(match[1]) : null;
  }
}

function changedPixels(reference, subject) {
  try {
    execFileSync("magick", ["compare", "-metric", "AE", "-fuzz", "1%", reference, subject, "null:"], {
      encoding: "utf8",
      stdio: ["ignore", "pipe", "pipe"],
    });
    return 0;
  } catch (error) {
    const match = `${error.stderr ?? ""}`.match(/\(([0-9.e-]+)\)/);
    return match ? Number(match[1]) : null;
  }
}

function sideBySide(reference, subject, destination, width, height) {
  mkdirSync(path.dirname(destination), { recursive: true });
  execFileSync(
    "magick",
    [
      reference,
      "-background",
      "#e5e7eb",
      "-gravity",
      "northwest",
      "-extent",
      `${width}x${height}`,
      subject,
      "-background",
      "#e5e7eb",
      "-gravity",
      "northwest",
      "-extent",
      `${width}x${height}`,
      "+append",
      destination,
    ],
    { stdio: "ignore" },
  );
}

const report = {
  generatedAt: new Date().toISOString(),
  pairs: {},
};

for (const [pairName, otherApp] of [
  ["reference-subject", "subject"],
  ["reference-spec", "spec"],
]) {
  const rows = [];
  for (const viewport of viewports) {
    for (const theme of themes) {
      for (const state of states) {
        const ref = entries.get(keyOf({ app: "reference", viewport, theme, state }));
        const other = entries.get(keyOf({ app: otherApp, viewport, theme, state }));
        if (!ref || !other) continue;
        const refPath = path.join(root, ref.screenshot);
        const otherPath = path.join(root, other.screenshot);
        if (!existsSync(refPath) || !existsSync(otherPath)) continue;
        const refDims = identify(refPath);
        const otherDims = identify(otherPath);
        const sameSize = refDims.width === otherDims.width && refDims.height === otherDims.height;
        const value = sameSize ? rmse(refPath, otherPath) : null;
        const changed = sameSize ? changedPixels(refPath, otherPath) : null;
        rows.push({
          state,
          viewport,
          theme,
          reference: refDims,
          other: otherDims,
          sameSize,
          rmse: value === null ? null : Number((value * 65535).toFixed(2)),
          rmseNormalized: value === null ? null : Number(value.toFixed(5)),
          changedPixelRatio: changed === null ? null : Number(changed.toFixed(5)),
        });
        if (KEY_STATES.has(state)) {
          sideBySide(
            refPath,
            otherPath,
            path.join(captures, "compare", pairName, viewport, theme, `${state}.png`),
            Math.max(refDims.width, otherDims.width),
            Math.max(refDims.height, otherDims.height),
          );
        }
      }
    }
  }
  report.pairs[pairName] = rows;
}

function summarize(rows) {
  const byState = new Map();
  for (const row of rows) {
    const current = byState.get(row.state) ?? [];
    current.push(row);
    byState.set(row.state, current);
  }
  return [...byState.entries()].map(([state, items]) => {
    const same = items.filter((item) => item.sameSize);
    const values = same.map((item) => item.rmseNormalized).filter((value) => value !== null);
    const changed = same.map((item) => item.changedPixelRatio).filter((value) => value !== null);
    return {
      state,
      cases: items.length,
      sizeMatches: same.length,
      medianRmse: values.length ? values.sort((a, b) => a - b)[Math.floor(values.length / 2)] : null,
      medianChanged: changed.length ? changed.sort((a, b) => a - b)[Math.floor(changed.length / 2)] : null,
      widthRange: [Math.min(...items.map((item) => item.other.width)), Math.max(...items.map((item) => item.other.width))],
      heightRange: [Math.min(...items.map((item) => item.other.height)), Math.max(...items.map((item) => item.other.height))],
    };
  });
}

report.summary = {
  "reference-subject": summarize(report.pairs["reference-subject"]),
  "reference-spec": summarize(report.pairs["reference-spec"]),
  stateGroups: STATE_GROUPS,
};

writeFileSync(path.join(captures, "gap-report.json"), `${JSON.stringify(report, null, 2)}\n`);

const lines = [
  "# Select study — automated comparison",
  "",
  `Generated ${report.generatedAt}. Source: \`capture-log.json\`.`,
  "",
  "RMSE is computed only when both captures have the same pixel dimensions.",
  "A missing RMSE means the popup/trigger changed the capture size: that is a",
  "layout divergence, not an anti-aliasing difference.",
  "",
  "## Reference vs subject",
  "",
  "| State | Cases | Same size | Median RMSE | Median changed px (1% fuzz) |",
  "|---|---:|---:|---:|---:|",
];
for (const row of report.summary["reference-subject"]) {
  lines.push(
    `| ${row.state} | ${row.cases} | ${row.sizeMatches}/${row.cases} | ${
      row.medianRmse === null ? "—" : `${(row.medianRmse * 100).toFixed(2)}%`
    } | ${row.medianChanged === null ? "—" : `${(row.medianChanged * 100).toFixed(2)}%`} |`,
  );
}
lines.push(
  "",
  "## Reference vs simplified spec",
  "",
  "| State | Cases | Same size | Median RMSE | Median changed px (1% fuzz) |",
  "|---|---:|---:|---:|---:|",
);
for (const row of report.summary["reference-spec"]) {
  lines.push(
    `| ${row.state} | ${row.cases} | ${row.sizeMatches}/${row.cases} | ${
      row.medianRmse === null ? "—" : `${(row.medianRmse * 100).toFixed(2)}%`
    } | ${row.medianChanged === null ? "—" : `${(row.medianChanged * 100).toFixed(2)}%`} |`,
  );
}
lines.push("");
writeFileSync(path.join(captures, "comparison.md"), `${lines.join("\n")}\n`);

console.log(`▸ ${path.relative(root, path.join(captures, "gap-report.json"))}`);
console.log(`▸ ${path.relative(root, path.join(captures, "comparison.md"))}`);

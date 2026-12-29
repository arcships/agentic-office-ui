#!/usr/bin/env node
/**
 * Unified zero-dependency CLI for the Agentic Office UI open-source benchmark suite.
 *
 * Commands:
 *   node benchmarks/run.mjs --list [--json]
 *   node benchmarks/run.mjs --check-integrity
 *   node benchmarks/run.mjs --suite <id> [-- <extra-args...>]
 *   node benchmarks/run.mjs --help
 */

import { spawnSync } from "node:child_process";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";

const BENCH_DIR = dirname(fileURLToPath(import.meta.url));
const REPO_ROOT = resolve(BENCH_DIR, "..");
const CATALOG_PATH = resolve(BENCH_DIR, "catalog.json");

const SUITES = Object.freeze({
  "editing-v1": {
    script: "scripts/ci/evaluate-editing-benchmark.mjs",
    args: [],
    description: "Run v1 C×M×P editing benchmark evaluator",
  },
  "editing-v2": {
    script: "scripts/ci/evaluate-editing-benchmark-v2.mjs",
    args: [],
    description: "Run v2 C2×M2×P2 multimodal/AV/script benchmark evaluator",
  },
  "editing-browser-v1": {
    script: "scripts/ci/evaluate-browser-editing-benchmark.mjs",
    args: [],
    description: "Run v1 Chromium browser editing benchmark",
  },
  "editing-browser-v2": {
    script: "scripts/ci/evaluate-browser-editing-benchmark-v2.mjs",
    args: [],
    description: "Run v2 Chromium browser editing benchmark",
  },
  "wps-ofd": {
    script: "scripts/ci/evaluate-wps-ofd-corpus.mjs",
    args: [],
    description: "Run 34-file WPS/OFD G0–G5 headless evaluator",
  },
  "wps-ofd-verify": {
    script: "scripts/fixtures/verify-wps-ofd-corpus.mjs",
    args: [],
    description: "Verify 34-file WPS/OFD corpus structure & SHA-256 digests",
  },
  fidelity: {
    script: "tools/word-oracle/run-fidelity.mjs",
    args: [],
    description: "Run DOCX Word-Oracle fidelity harness",
  },
  fixtures: {
    script: "scripts/ci/verify-fixtures.mjs",
    args: [],
    description: "Verify core 38-fixture test-data manifest and hashes",
  },
  performance: {
    script: "scripts/ci/run-suite.mjs",
    args: ["performance"],
    description: "Run Chromium performance baseline suite",
  },
  a11y: {
    script: "scripts/ci/a11y-check.mjs",
    args: [],
    description: "Run axe-core accessibility check",
  },
  "ui-parity": {
    script: "scripts/ci/pixel-parity.mjs",
    args: [],
    description: "Run pixel-level UI parity check",
  },
  "ui-parity-routes": {
    script: "scripts/ci/route-parity.mjs",
    args: [],
    description: "Run route-level UI parity check",
  },
  "schema-check": {
    script: "benchmarks/scripts/export-agent-tool-schema.mjs",
    args: ["--check"],
    description: "Verify benchmarks/schemas/office-agent-tools.schema.json matches live dists",
  },
});

function printHelp() {
  const suiteLines = Object.entries(SUITES).map(
    ([id, info]) => `  ${id.padEnd(20)} ${info.description}`,
  );
  console.log(
    [
      "Usage: node benchmarks/run.mjs <command> [options]",
      "",
      "Commands:",
      "  --list [--json]                   List all benchmark tracks (or emit raw catalog.json)",
      "  --check-integrity                 Verify catalog paths, JSON manifests, Markdown links, and schema check",
      "  --suite <id> [-- <extra-args>]    Dispatch to a benchmark suite and forward extra arguments",
      "  --help, -h                        Show this help text and exit 0",
      "",
      "Suites:",
      ...suiteLines,
    ].join("\n"),
  );
}

function loadCatalog() {
  return JSON.parse(readFileSync(CATALOG_PATH, "utf8"));
}

function listTracks(asJson) {
  const raw = readFileSync(CATALOG_PATH, "utf8");
  if (asJson) {
    process.stdout.write(raw.endsWith("\n") ? raw : `${raw}\n`);
    return 0;
  }
  const catalog = JSON.parse(raw);
  const rows = catalog.tracks.map((track) => ({
    id: track.id,
    type: track.type,
    formats: track.formats.join(","),
    suites: track.suiteIds.length > 0 ? track.suiteIds.join(",") : "manual",
    name: track.name,
  }));

  const widths = {
    id: Math.max("ID".length, ...rows.map((r) => r.id.length)),
    type: Math.max("TYPE".length, ...rows.map((r) => r.type.length)),
    suites: Math.max("SUITES".length, ...rows.map((r) => r.suites.length)),
    formats: Math.max("FORMATS".length, ...rows.map((r) => r.formats.length)),
  };

  const pad = (s, w) => s.padEnd(w);
  console.log(
    `${pad("ID", widths.id)}  ${pad("TYPE", widths.type)}  ${pad("SUITES", widths.suites)}  ${pad("FORMATS", widths.formats)}  NAME`,
  );
  console.log(
    `${"-".repeat(widths.id)}  ${"-".repeat(widths.type)}  ${"-".repeat(widths.suites)}  ${"-".repeat(widths.formats)}  ${"-".repeat(24)}`,
  );
  for (const r of rows) {
    console.log(
      `${pad(r.id, widths.id)}  ${pad(r.type, widths.type)}  ${pad(r.suites, widths.suites)}  ${pad(r.formats, widths.formats)}  ${r.name}`,
    );
  }
  console.log(
    `\nTracks: ${catalog.tracks.length} | Release line: ${catalog.releaseLine} | License: ${catalog.license}`,
  );
  return 0;
}

function extractMarkdownLinks(content) {
  const links = [];
  const re = /\[[^\]]*\]\(([^)\s]+)(?:\s+"[^"]*")?\)/gu;
  for (const match of content.matchAll(re)) {
    const raw = match[1].trim();
    if (
      raw.startsWith("http://") ||
      raw.startsWith("https://") ||
      raw.startsWith("mailto:") ||
      raw.startsWith("#") ||
      raw.startsWith("office://")
    ) {
      continue;
    }
    const clean = raw.split("#")[0];
    if (clean) links.push(clean);
  }
  return links;
}

function checkIntegrity() {
  const errors = [];
  const catalog = loadCatalog();

  const relPaths = new Set();
  if (catalog.agentToolSchema) relPaths.add(catalog.agentToolSchema);
  if (catalog.methodologyDoc) relPaths.add(catalog.methodologyDoc);
  for (const track of catalog.tracks) {
    for (const p of track.paths || []) relPaths.add(p);
    for (const m of track.manifests || []) relPaths.add(m);
  }

  let verifiedPaths = 0;
  for (const rel of [...relPaths].sort()) {
    const abs = resolve(REPO_ROOT, rel);
    if (!existsSync(abs)) {
      errors.push(`Missing catalog path: ${rel}`);
    } else {
      verifiedPaths += 1;
    }
  }

  const manifests = new Set();
  if (catalog.agentToolSchema) manifests.add(catalog.agentToolSchema);
  for (const track of catalog.tracks) {
    for (const m of track.manifests || []) manifests.add(m);
  }
  let parsedManifests = 0;
  for (const rel of [...manifests].sort()) {
    const abs = resolve(REPO_ROOT, rel);
    if (!existsSync(abs)) continue;
    try {
      JSON.parse(readFileSync(abs, "utf8"));
      parsedManifests += 1;
    } catch (err) {
      errors.push(`Invalid JSON in ${rel}: ${err.message}`);
    }
  }

  const mdFiles = readdirSync(BENCH_DIR)
    .filter((f) => f.endsWith(".md"))
    .sort();
  let checkedLinks = 0;
  for (const mdFile of mdFiles) {
    const absMd = resolve(BENCH_DIR, mdFile);
    const content = readFileSync(absMd, "utf8");
    const links = extractMarkdownLinks(content);
    for (const link of links) {
      checkedLinks += 1;
      const target = resolve(dirname(absMd), link);
      if (!existsSync(target)) {
        errors.push(`Broken Markdown link in benchmarks/${mdFile}: ${link}`);
      }
    }
  }

  const schemaCheck = spawnSync(
    process.execPath,
    [resolve(BENCH_DIR, "scripts/export-agent-tool-schema.mjs"), "--check"],
    { cwd: REPO_ROOT, stdio: "pipe", encoding: "utf8" },
  );
  const schemaOk = schemaCheck.status === 0;
  if (!schemaOk) {
    const detail = (schemaCheck.stderr || schemaCheck.stdout || "").trim();
    errors.push(`Schema drift check failed: ${detail}`);
  }

  console.log(
    `[check-integrity] paths=${verifiedPaths}/${relPaths.size} manifests=${parsedManifests}/${manifests.size} mdLinks=${checkedLinks} schemaCheck=${schemaOk ? "PASS" : "FAIL"}`,
  );
  if (errors.length > 0) {
    for (const err of errors) console.error(`  ERROR: ${err}`);
    return 1;
  }
  console.log("[check-integrity] PASS");
  return 0;
}

function runSuite(suiteId, extraArgs) {
  const entry = SUITES[suiteId];
  if (!entry) {
    console.error(
      `Unknown suite "${suiteId}". Available suites: ${Object.keys(SUITES).join(", ")}`,
    );
    return 2;
  }
  const scriptPath = resolve(REPO_ROOT, entry.script);
  if (!existsSync(scriptPath)) {
    console.error(`Suite script not found: ${entry.script}`);
    return 2;
  }
  const result = spawnSync(process.execPath, [scriptPath, ...entry.args, ...extraArgs], {
    cwd: REPO_ROOT,
    stdio: "inherit",
  });
  if (result.error) {
    console.error(`Failed to run suite "${suiteId}":`, result.error);
    return 2;
  }
  return result.status ?? 1;
}

function main() {
  const rawArgs = process.argv.slice(2);
  if (rawArgs.length === 0 || rawArgs[0] === "--help" || rawArgs[0] === "-h") {
    printHelp();
    process.exit(0);
  }

  if (rawArgs[0] === "--list") {
    const asJson = rawArgs.includes("--json");
    const extra = rawArgs.slice(1).filter((a) => a !== "--json");
    if (extra.length > 0) {
      console.error(`Unexpected argument(s) for --list: ${extra.join(", ")}`);
      process.exit(2);
    }
    process.exit(listTracks(asJson));
  }

  if (rawArgs[0] === "--check-integrity") {
    if (rawArgs.length > 1) {
      console.error(`Unexpected argument(s) for --check-integrity: ${rawArgs.slice(1).join(", ")}`);
      process.exit(2);
    }
    process.exit(checkIntegrity());
  }

  if (rawArgs[0] === "--suite") {
    const suiteId = rawArgs[1];
    if (!suiteId) {
      console.error("Missing suite id after --suite.");
      process.exit(2);
    }
    const rest = rawArgs.slice(2);
    const extraArgs = rest[0] === "--" ? rest.slice(1) : rest;
    process.exit(runSuite(suiteId, extraArgs));
  }

  console.error(`Unknown command: ${rawArgs[0]}. Run with --help for usage.`);
  process.exit(2);
}

main();

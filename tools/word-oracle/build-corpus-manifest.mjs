#!/usr/bin/env node
/**
 * Rebuild tests/fidelity-corpus/word-oracle.json from the recorded oracles.
 *
 * Every oracle under <oracles>/<case>/oracle.json becomes one case entry:
 * source digest, provider, page/paragraph counts and the case thresholds.
 * Existing thresholds are preserved; new cases get the corpus defaults.
 *
 * Usage:
 *   node tools/word-oracle/build-corpus-manifest.mjs [--oracles <dir>] [--out <file>]
 */
import { readdirSync, readFileSync, writeFileSync, existsSync, mkdirSync } from "node:fs";
import path from "node:path";

const DEFAULT_THRESHOLDS = {
  maxPageCountDelta: 0,
  maxParagraphCountDelta: 0,
  minPageHitRatio: 0.98,
  maxDyP95Px: 2,
  maxDyPx: 8,
  maxDxP95Px: 4,
};

function parseArgs(argv) {
  const options = {
    oracles: "tests/fidelity-corpus/oracles",
    out: "tests/fidelity-corpus/word-oracle.json",
  };
  for (let i = 0; i < argv.length; i += 1) {
    if (argv[i] === "--oracles") options.oracles = argv[++i];
    else if (argv[i] === "--out") options.out = argv[++i];
    else throw new Error(`unknown argument: ${argv[i]}`);
  }
  return options;
}

const options = parseArgs(process.argv.slice(2));
if (!existsSync(options.oracles)) {
  console.error(`no oracle directory: ${options.oracles}`);
  process.exit(2);
}

const previous = existsSync(options.out)
  ? JSON.parse(readFileSync(options.out, "utf8").replace(/^\uFEFF/, ""))
  : { cases: [] };
const previousById = new Map((previous.cases ?? []).map((entry) => [entry.id, entry]));

const cases = [];
for (const entry of readdirSync(options.oracles, { withFileTypes: true })) {
  if (!entry.isDirectory()) continue;
  const oraclePath = path.join(options.oracles, entry.name, "oracle.json");
  if (!existsSync(oraclePath)) continue;
  const oracle = JSON.parse(readFileSync(oraclePath, "utf8").replace(/^\uFEFF/, ""));
  const id = oracle.caseId ?? entry.name;
  const known = previousById.get(id);
  cases.push({
    id,
    source: {
      // Prefer the path the recorder was handed; fall back to the bare name.
      path: (() => {
        const recorded = oracle.source?.recordedPath;
        if (recorded) {
          const normalized = recorded.replace(/\\/g, "/");
          // Keep the path repo-relative so the manifest is portable.
          const match = normalized.match(/(tests\/fidelity-corpus\/.*|apps\/.*|test-data\/.*)$/);
          if (match) {
            return match[1].replace(/^tests\/fidelity-corpus\//, "");
          }
          return normalized;
        }
        return `sources/${oracle.source?.path ?? `${id}.docx`}`;
      })(),
      sha256: oracle.source?.sha256 ?? null,
      bytes: oracle.source?.bytes ?? null,
    },
    oracle: {
      provider: oracle.provider ?? null,
      environment: oracle.environment ?? null,
      capturedAt: oracle.environment?.capturedAt ?? null,
      pageCount: oracle.pageCount ?? null,
      paragraphCount: oracle.paragraphCount ?? null,
      sections: oracle.sections ?? [],
      artifact: `oracles/${id}/oracle.json`,
      pdf: oracle.oraclePdf ? `oracles/${id}/${oracle.oraclePdf.path}` : null,
    },
    thresholds: known?.thresholds ?? { ...DEFAULT_THRESHOLDS },
  });
}

cases.sort((a, b) => a.id.localeCompare(b.id));

const manifest = {
  $schema: "./word-oracle.schema.json",
  schemaVersion: 1,
  corpus: { id: "docx-fidelity", revision: new Date().toISOString().slice(0, 10) },
  thresholds: { ...DEFAULT_THRESHOLDS },
  cases,
};

mkdirSync(path.dirname(options.out), { recursive: true });
writeFileSync(options.out, `${JSON.stringify(manifest, null, 2)}\n`, "utf8");
console.log(`wrote ${options.out} (${cases.length} cases: ${cases.map((c) => c.id).join(", ")})`);

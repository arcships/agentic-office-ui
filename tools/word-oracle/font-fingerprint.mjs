#!/usr/bin/env node
/**
 * Fingerprint the host font set.
 *
 * Word line breaking and line height depend on the exact font files, so a
 * comparison is only reproducible when both sides pin the same set. Upstream
 * hashes Fontconfig faces; Windows has no Fontconfig, so this walks the font
 * directories, hashes each file (full for small files, first+last chunk for
 * large ones), sorts the normalized "name<TAB>bytes<TAB>sha256" lines and hashes
 * the result.
 *
 * Usage:
 *   node tools/word-oracle/font-fingerprint.mjs [--out output/font-fingerprint.json]
 */
import { createHash } from "node:crypto";
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";

const FONT_DIRS = [
  "C:/Windows/Fonts",
  path.join(process.env.LOCALAPPDATA ?? "", "Microsoft/Windows/Fonts"),
].filter((dir) => dir && existsSync(dir));
const EXTENSIONS = new Set([".ttf", ".otf", ".ttc", ".ttc2"]);
const SMALL_FILE_LIMIT = 1024 * 1024;
const CHUNK = 256 * 1024;

function hashFile(file) {
  const size = statSync(file).size;
  const hash = createHash("sha256");
  if (size <= SMALL_FILE_LIMIT) {
    hash.update(readFileSync(file));
  } else {
    const fd = readFileSync(file, { flag: "r" });
    hash.update(fd.subarray(0, CHUNK));
    hash.update(fd.subarray(Math.max(0, size - CHUNK)));
    hash.update(String(size));
  }
  return hash.digest("hex");
}

const entries = [];
for (const dir of FONT_DIRS) {
  for (const name of readdirSync(dir)) {
    if (!EXTENSIONS.has(path.extname(name).toLowerCase())) continue;
    const file = path.join(dir, name);
    try {
      entries.push(`${name.toLowerCase()}\t${statSync(file).size}\t${hashFile(file)}`);
    } catch (error) {
      entries.push(`${name.toLowerCase()}\tunreadable\t${String(error).slice(0, 40)}`);
    }
  }
}
entries.sort();
const digest = createHash("sha256").update(entries.join("\n") + "\n").digest("hex");

const out = process.argv.includes("--out")
  ? process.argv[process.argv.indexOf("--out") + 1]
  : "output/font-fingerprint.json";
mkdirSync(path.dirname(path.resolve(out)), { recursive: true });
writeFileSync(path.resolve(out), `${JSON.stringify({
  schemaVersion: 1,
  algorithm: "sha256(normalized name<TAB>bytes<TAB>fileHash lines)",
  directories: FONT_DIRS,
  faceCount: entries.length,
  fingerprintSha256: digest,
}, null, 2)}\n`, "utf8");
console.log(`fonts: ${entries.length} faces in ${FONT_DIRS.length} dirs, fingerprint ${digest.slice(0, 16)}… -> ${out}`);

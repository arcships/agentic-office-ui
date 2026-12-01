#!/usr/bin/env node
/**
 * Vue package framework boundary (#311).
 *
 * Product `packages/vue-*` packages must not depend on React or React DOM:
 * - static/dynamic imports, require(), reference types and CSS imports;
 * - dependencies / peerDependencies / optionalDependencies;
 * - product Vite/tsup/rollup build externals.
 *
 * Reference/study tools and test fixtures are outside `packages/vue-*` scope or
 * excluded by the source walker. Framework-neutral packages (for example the
 * core `@pierre/diffs` entry) stay allowed; the React-specific `/react` bridge
 * does not.
 */
import { mkdirSync, readFileSync, readdirSync, statSync, writeFileSync } from "node:fs";
import path from "node:path";
import process from "node:process";
import { fileURLToPath } from "node:url";

export const FORBIDDEN_BRIDGES = new Set([
  "@glideapps/glide-data-grid",
  "@pierre/diffs/react",
]);
export const MANIFEST_SECTIONS = ["dependencies", "peerDependencies", "optionalDependencies"];
const SOURCE_EXTENSIONS = new Set([".ts", ".tsx", ".mts", ".cts", ".js", ".jsx", ".mjs", ".cjs", ".vue", ".css"]);
const EXCLUDED_DIRS = new Set(["node_modules", "dist", "coverage", "tests", "__tests__", "fixtures", ".git"]);
const BUILD_CONFIG = /^(?:vite|tsup|rollup|webpack|build)\.config\.[cm]?[jt]s$/u;

function isBarePackageSpecifier(specifier) {
  return (
    typeof specifier === "string" &&
    specifier.length > 0 &&
    !specifier.startsWith(".") &&
    !specifier.startsWith("/") &&
    !specifier.startsWith("@/") &&
    !specifier.startsWith("#") &&
    !/^[A-Za-z]:[\\/]/u.test(specifier)
  );
}

export function isForbiddenReactSpecifier(specifier) {
  if (typeof specifier !== "string" || !specifier) return false;
  const normalized = specifier.split("?")[0];
  if (normalized === "react" || normalized === "react-dom") return true;
  if (normalized.startsWith("react/") || normalized.startsWith("react-dom/")) return true;
  // Relative files such as `./react`, aliases such as `@/react`, and absolute
  // paths are not package bridge entries.
  if (isBarePackageSpecifier(normalized) && normalized.endsWith("/react")) return true;
  return FORBIDDEN_BRIDGES.has(normalized);
}

function stripComments(source) {
  return source
    .replace(/\/\*[\s\S]*?\*\//gu, (comment) => comment.replace(/[^\n]/gu, " "))
    .replace(/\/\/[^\n]*/gu, (comment) => " ".repeat(comment.length));
}

function toPosix(file) {
  return file.split(path.sep).join("/");
}

function lineAt(source, index) {
  const before = source.slice(0, index);
  const line = before.split("\n").length;
  const column = index - before.lastIndexOf("\n");
  return { line, column };
}

function addViolation(violations, keys, violation) {
  const key = JSON.stringify(violation);
  if (keys.has(key)) return;
  keys.add(key);
  violations.push(violation);
}

function scanSourceFile({ root, file, violations, keys }) {
  const original = readFileSync(file, "utf8");
  const source = stripComments(original);
  const extension = path.extname(file);
  const relative = toPosix(path.relative(root, file));
  const scan = (pattern, kind, text = source) => {
    for (const match of text.matchAll(pattern)) {
      const specifier = match[1];
      if (!isForbiddenReactSpecifier(specifier)) continue;
      const position = lineAt(source, match.index ?? 0);
      addViolation(violations, keys, {
        kind,
        file: relative,
        line: position.line,
        column: position.column,
        specifier,
        message: `forbidden React import "${specifier}"`,
      });
    }
  };

  if (extension === ".css") {
    scan(/@import\s+(?:url\(\s*)?["']([^"']+)["']/gu, "css-import");
    return;
  }

  scan(/\bfrom\s*["']([^"']+)["']/gu, "import");
  scan(/\bimport\s*\(\s*["']([^"']+)["']\s*\)/gu, "dynamic-import");
  scan(/\brequire\s*\(\s*["']([^"']+)["']\s*\)/gu, "require");
  scan(/\bimport\s*["']([^"']+)["']/gu, "side-effect-import");
  // Triple-slash references are comments to the bundler but still add a React
  // type dependency, so scan the original text for them.
  scan(/<reference\s+types\s*=\s*["']([^"']+)["']/gu, "reference-types", original);
}

function manifestLine(source, key) {
  const escaped = key.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&");
  const lines = source.split("\n");
  const index = lines.findIndex((line) => new RegExp(`^\\s*["']${escaped}["']\\s*:`, "u").test(line));
  return index >= 0 ? index + 1 : 1;
}

function scanManifest({ root, packageDir, violations, keys }) {
  const file = path.join(packageDir, "package.json");
  if (!statSync(file, { throwIfNoEntry: false })?.isFile()) return;
  const source = readFileSync(file, "utf8");
  const manifest = JSON.parse(source);
  const relative = toPosix(path.relative(root, file));
  for (const section of MANIFEST_SECTIONS) {
    const entries = manifest[section];
    if (!entries || typeof entries !== "object") continue;
    for (const dependency of Object.keys(entries)) {
      if (!isForbiddenReactSpecifier(dependency)) continue;
      addViolation(violations, keys, {
        kind: "dependency",
        file: relative,
        line: manifestLine(source, dependency),
        column: 1,
        specifier: dependency,
        section,
        message: `forbidden React dependency "${dependency}" in ${section}`,
      });
    }
  }
}

function scanBuildConfig({ root, file, violations, keys }) {
  const source = stripComments(readFileSync(file, "utf8"));
  const relative = toPosix(path.relative(root, file));
  const report = (specifier, index) => {
    const position = lineAt(source, index);
    addViolation(violations, keys, {
      kind: "build-external",
      file: relative,
      line: position.line,
      column: position.column,
      specifier,
      message: `forbidden React build external "${specifier}"`,
    });
  };
  for (const match of source.matchAll(/["'`]([^"'`]+)["'`]/gu)) {
    const specifier = match[1];
    if (isForbiddenReactSpecifier(specifier)) report(specifier, match.index ?? 0);
  }
  // Build tools also accept regex literals such as `/^react/`; inspect their
  // source text even though it is not a quoted string.
  for (const match of source.matchAll(/(?:^|[=(,\[:\s])\/((?:\\.|[^/\\\n])+)\/[dgimsuvy]*/gu)) {
    const pattern = match[1];
    if (!/react(?:-dom)?|pierre\/diffs\/react|glideapps/iu.test(pattern)) continue;
    report(`/${pattern}/`, (match.index ?? 0) + match[0].indexOf("/"));
  }
}

function walkSource(packageDir, visit) {
  const sourceRoot = path.join(packageDir, "src");
  if (!statSync(sourceRoot, { throwIfNoEntry: false })?.isDirectory()) return;
  const visitDirectory = (directory) => {
    for (const entry of readdirSync(directory, { withFileTypes: true })) {
      if (entry.isDirectory()) {
        if (EXCLUDED_DIRS.has(entry.name)) continue;
        visitDirectory(path.join(directory, entry.name));
        continue;
      }
      if (!entry.isFile()) continue;
      if (/\.(?:test|spec)\.[cm]?[jt]sx?$/u.test(entry.name)) continue;
      if (!SOURCE_EXTENSIONS.has(path.extname(entry.name))) continue;
      visit(path.join(directory, entry.name));
    }
  };
  visitDirectory(sourceRoot);
}

export function verifyVuePackagePurity(root = path.resolve(import.meta.dirname, "../..")) {
  const packagesRoot = path.join(root, "packages");
  const packages = readdirSync(packagesRoot, { withFileTypes: true })
    .filter((entry) => entry.isDirectory() && entry.name.startsWith("vue-"))
    .map((entry) => path.join(packagesRoot, entry.name))
    .sort();
  const violations = [];
  const keys = new Set();
  const scanned = [];

  for (const packageDir of packages) {
    const manifestFile = path.join(packageDir, "package.json");
    const manifest = statSync(manifestFile, { throwIfNoEntry: false })?.isFile()
      ? JSON.parse(readFileSync(manifestFile, "utf8"))
      : { name: path.basename(packageDir) };
    const files = [];
    walkSource(packageDir, (file) => {
      files.push(toPosix(path.relative(root, file)));
      scanSourceFile({ root, file, violations, keys });
    });
    scanManifest({ root, packageDir, violations, keys });
    for (const entry of readdirSync(packageDir, { withFileTypes: true })) {
      if (!entry.isFile() || !BUILD_CONFIG.test(entry.name)) continue;
      files.push(toPosix(path.relative(root, path.join(packageDir, entry.name))));
      scanBuildConfig({ root, file: path.join(packageDir, entry.name), violations, keys });
    }
    scanned.push({
      name: manifest.name ?? path.basename(packageDir),
      directory: toPosix(path.relative(root, packageDir)),
      files: files.sort(),
    });
  }

  violations.sort((a, b) => a.file.localeCompare(b.file) || a.line - b.line || a.kind.localeCompare(b.kind));
  return {
    suite: "VUE-PACKAGE-BOUNDARY",
    result: violations.length ? "FAIL" : "PASS",
    packages: scanned,
    scannedFiles: scanned.reduce((total, entry) => total + entry.files.length, 0),
    violations,
  };
}

export function formatViolation(violation) {
  return `${violation.file}:${violation.line} — ${violation.message}`;
}

function main() {
  const rootFlag = process.argv.indexOf("--root");
  const root = rootFlag >= 0
    ? path.resolve(process.argv[rootFlag + 1])
    : process.env.VUE_PURITY_ROOT
      ? path.resolve(process.env.VUE_PURITY_ROOT)
      : path.resolve(import.meta.dirname, "../..");
  const summary = verifyVuePackagePurity(root);
  const output = path.resolve(
    process.env.VUE_PURITY_EVIDENCE_DIR || path.join(root, "output", "vue-purity"),
  );
  mkdirSync(output, { recursive: true });
  writeFileSync(path.join(output, "summary.json"), `${JSON.stringify(summary, null, 2)}\n`);
  console.log(`${summary.result}: Vue package boundary checked at ${output}`);
  console.log(`  ${summary.packages.length} package(s), ${summary.scannedFiles} file(s)`);
  if (summary.result === "FAIL") {
    for (const violation of summary.violations) console.error(`- ${formatViolation(violation)}`);
    process.exit(1);
  }
}

const invokedPath = process.argv[1] ? path.resolve(process.argv[1]) : "";
if (invokedPath === fileURLToPath(import.meta.url)) main();

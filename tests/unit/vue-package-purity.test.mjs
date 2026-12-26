// Issue #311 — Vue package framework boundary gate.
import assert from "node:assert/strict";
import { mkdtempSync, mkdirSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { spawnSync } from "node:child_process";
import { tmpdir } from "node:os";
import path from "node:path";
import test from "node:test";
import { pathToFileURL } from "node:url";

const ROOT = path.resolve(import.meta.dirname, "../..");
const script = path.join(ROOT, "scripts/ci/verify-vue-package-purity.mjs");
const {
  formatViolation,
  isForbiddenReactSpecifier,
  verifyVuePackagePurity,
} = await import(pathToFileURL(script).href);

function fixture({ manifest = {}, source = "", config = null, files = {}, withSrc = true } = {}) {
  const root = mkdtempSync(path.join(tmpdir(), "vue-purity-"));
  const packageDir = path.join(root, "packages", "vue-clean");
  mkdirSync(packageDir, { recursive: true });
  if (withSrc) mkdirSync(path.join(packageDir, "src"), { recursive: true });
  writeFileSync(
    path.join(packageDir, "package.json"),
    `${JSON.stringify({
      name: "@synthetic/vue-clean",
      version: "0.0.0",
      dependencies: { vue: "^3.5.0" },
      ...manifest,
    }, null, 2)}\n`,
  );
  if (source) writeFileSync(path.join(packageDir, "src", "index.ts"), source);
  if (config) writeFileSync(path.join(packageDir, "vite.config.ts"), config);
  for (const [relative, contents] of Object.entries(files)) {
    const file = path.join(packageDir, relative);
    mkdirSync(path.dirname(file), { recursive: true });
    writeFileSync(file, contents);
  }
  return root;
}

function cleanup(root) {
  rmSync(root, { recursive: true, force: true });
}

test("React-like relative specifiers are not package bridge entries", () => {
  assert.equal(isForbiddenReactSpecifier("./react"), false);
  assert.equal(isForbiddenReactSpecifier("../react"), false);
  assert.equal(isForbiddenReactSpecifier("@/react"), false);
  assert.equal(isForbiddenReactSpecifier("/react"), false);
  assert.equal(isForbiddenReactSpecifier("react"), true);
  assert.equal(isForbiddenReactSpecifier("react-dom/client"), true);
  assert.equal(isForbiddenReactSpecifier("@pierre/diffs"), false);
  assert.equal(isForbiddenReactSpecifier("@pierre/diffs/react"), true);
  assert.equal(isForbiddenReactSpecifier("@base-ui/react"), true);
});

test("a package without src/ is skipped cleanly", () => {
  const root = fixture({ withSrc: false });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "PASS");
    assert.equal(summary.packages.length, 1);
    assert.equal(summary.scannedFiles, 0, "no source/config files are discovered");
  } finally {
    cleanup(root);
  }
});

test("a package without src/ still checks build configs", () => {
  const root = fixture({
    withSrc: false,
    config: "export default { build: { rollupOptions: { external: [\"react\"] } } };\n",
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.deepEqual(summary.violations.map((violation) => violation.kind), ["build-external"]);
  } finally {
    cleanup(root);
  }
});

test("regex-literal build externals are detected", () => {
  const root = fixture({
    config: "export default { build: { rollupOptions: { external: [/^react/, /react-dom/] } } };\n",
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.deepEqual(
      summary.violations.map((violation) => [violation.kind, violation.specifier]),
      [["build-external", "/^react/"], ["build-external", "/react-dom/"]],
    );
  } finally {
    cleanup(root);
  }
});

test("the current product packages pass the boundary gate", () => {
  const summary = verifyVuePackagePurity(ROOT);
  assert.equal(summary.result, "PASS");
  assert.equal(summary.violations.length, 0);
  assert.ok(summary.packages.length >= 5);
  assert.ok(summary.packages.some((entry) => entry.name === "@arcships/vue-ui"));
  assert.ok(summary.scannedFiles > 100);
});

test("framework-neutral core packages and comments do not false-positive", () => {
  const root = fixture({
    manifest: { dependencies: { vue: "^3.5.0", "@pierre/diffs": "1.2.7" } },
    source: [
      "// React is intentionally not used here.",
      "/* import React from \"react\" */",
      "import { reactive } from \"vue\";",
      "import { File } from \"@pierre/diffs\";",
      "const label = \"react\";",
      "export { reactive, File, label };",
    ].join("\n"),
    config: "export default { build: { rollupOptions: { external: [\"vue\", \"@pierre/diffs\"] } } };",
    files: {
      "src/__tests__/react-fixture.ts": "import React from \"react\";\n",
    },
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "PASS", formatViolation(summary.violations[0] ?? {}));
    assert.equal(summary.violations.length, 0);
  } finally {
    cleanup(root);
  }
});

test("React static, dynamic and require imports fail with file:line", () => {
  const root = fixture({
    source: [
      "import React from \"react\";",
      "const client = import(\"react-dom/client\");",
      "const server = require(\"react-dom/server\");",
      "export { React, client, server };",
    ].join("\n"),
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.deepEqual(
      summary.violations.map((violation) => [violation.kind, violation.line, violation.specifier]),
      [
        ["import", 1, "react"],
        ["dynamic-import", 2, "react-dom/client"],
        ["require", 3, "react-dom/server"],
      ],
    );
    assert.match(formatViolation(summary.violations[0]), /packages\/vue-clean\/src\/index\.ts:1 — forbidden React import "react"/u);
  } finally {
    cleanup(root);
  }
});

test("React-only bridge entrypoints fail while the framework-neutral core passes", () => {
  const root = fixture({
    manifest: { dependencies: { "@pierre/diffs": "1.2.7" } },
    source: [
      "import { File } from \"@pierre/diffs\";",
      "import { File as ReactFile } from \"@pierre/diffs/react\";",
      "import { DataEditor } from \"@glideapps/glide-data-grid\";",
      "export { File, ReactFile, DataEditor };",
    ].join("\n"),
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.deepEqual(
      summary.violations.map((violation) => violation.specifier),
      ["@pierre/diffs/react", "@glideapps/glide-data-grid"],
    );
  } finally {
    cleanup(root);
  }
});

test("dependency, peer and optional dependency declarations fail", () => {
  const root = fixture({
    manifest: {
      dependencies: { react: "19.2.7" },
      peerDependencies: { "react-dom": "^19" },
      optionalDependencies: { "@base-ui/react": "1.4.1" },
    },
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.deepEqual(
      summary.violations.map((violation) => [violation.kind, violation.section, violation.specifier, violation.line > 0]),
      [
        ["dependency", "dependencies", "react", true],
        ["dependency", "peerDependencies", "react-dom", true],
        ["dependency", "optionalDependencies", "@base-ui/react", true],
      ],
    );
    assert.match(formatViolation(summary.violations[0]), /package\.json:\d+ — forbidden React dependency "react" in dependencies/u);
  } finally {
    cleanup(root);
  }
});

test("build externals and CSS/type references fail", () => {
  const root = fixture({
    source: "import React from \"react\";\n",
    config: "export default { build: { rollupOptions: { external: [\"vue\", \"react-dom/client\"] } } };\n",
    files: {
      "src/style.css": "@import \"react-dom/style.css\";\n",
      "src/types.ts": "/// <reference types=\"react\" />\n",
    },
  });
  try {
    const summary = verifyVuePackagePurity(root);
    assert.equal(summary.result, "FAIL");
    assert.ok(summary.violations.some((violation) => violation.kind === "build-external" && violation.specifier === "react-dom/client"));
    assert.ok(summary.violations.some((violation) => violation.kind === "css-import"));
    assert.ok(summary.violations.some((violation) => violation.kind === "reference-types"));
    assert.ok(summary.violations.every((violation) => violation.line > 0 && violation.file.endsWith("package.json") === (violation.kind === "dependency")));
  } finally {
    cleanup(root);
  }
});

test("the CLI fails with file:line and writes FAIL evidence", () => {
  const root = fixture({
    manifest: { dependencies: { react: "19.2.7" } },
    source: "import React from \"react\";\nexport { React };\n",
  });
  try {
    const result = spawnSync(process.execPath, [script, "--root", root], {
      encoding: "utf8",
      env: { ...process.env, VUE_PURITY_EVIDENCE_DIR: path.join(root, "evidence") },
    });
    assert.notEqual(result.status, 0);
    assert.match(result.stderr, /src\/index\.ts:1 — forbidden React import "react"/u);
    assert.match(result.stderr, /package\.json:\d+ — forbidden React dependency "react" in dependencies/u);
    const summary = JSON.parse(readFileSync(path.join(root, "evidence", "summary.json"), "utf8"));
    assert.equal(summary.result, "FAIL");
    assert.ok(summary.violations.length >= 2);
  } finally {
    cleanup(root);
  }
});

test("the package script and normal CI wiring invoke the gate", () => {
  const pkg = JSON.parse(readFileSync(path.join(ROOT, "package.json"), "utf8"));
  assert.equal(pkg.scripts["vue:purity"], "node scripts/ci/verify-vue-package-purity.mjs");
  const workflow = readFileSync(path.join(ROOT, ".github/workflows/ci.yml"), "utf8");
  assert.match(workflow, /pnpm vue:purity/u);
  const runner = readFileSync(path.join(ROOT, "scripts/ci/run-suite.mjs"), "utf8");
  assert.match(runner, /verify-vue-package-purity\.mjs/u);
  assert.equal(isForbiddenReactSpecifier("@pierre/diffs"), false);
  assert.equal(isForbiddenReactSpecifier("@pierre/diffs/react"), true);
});

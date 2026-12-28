import assert from "node:assert/strict";
import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

import {
  DEFAULT_ICON_PACKAGE,
  KUBAI_ICON_PACKAGE,
  PARITY_ICON_PACKAGE,
  collectImports,
  iconImportsIn,
  iconPackageName,
  isThirdPartyIconLibrary,
  validateIconAllowlist,
} from "../../scripts/ci/icon-allowlist.mjs";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const verifier = path.join(root, "scripts/ci/verify-icons.mjs");
const ledgerPath = path.join(root, "tests/icons/allowlist.json");

const ADAPTER = "packages/vue-ui/src/icons.ts";
const OTHER_FILE = "packages/vue-pdf/src/components/PdfViewerToolbar.vue";

const KUBAI_SOURCE = `import { Search } from "kubai-icons-vue/line"

export const OFFICE_ICONS = Object.freeze({ search: Search })
`;

const HUGE_SOURCE = `<script setup lang="ts">
import { CirclePlusIcon } from "@hugeicons/core-free-icons"
</script>
<template><span /></template>
`;

const LUCIDE_SOURCE = `import { Search } from "@lucide/vue"

export const ICONS = Object.freeze({ search: Search })
`;

function write(file, content) {
  mkdirSync(path.dirname(file), { recursive: true });
  writeFileSync(file, content);
}

function adapterEntry(overrides = {}) {
  return {
    file: ADAPTER,
    iconPackages: [KUBAI_ICON_PACKAGE],
    track: "default-adapter",
    issue: "#366",
    reason: "single-track Kubai Icons adapter",
    reviewBy: "2027-05-21",
    ...overrides,
  };
}

function policyDoc(entries = [adapterEntry()]) {
  const rows = entries.map((entry) => `| \`${entry.file}\` | fixture row |`).join("\n");
  return [
    "# Fixture icon policy",
    "",
    `\`OfficeIcon\` renders ${KUBAI_ICON_PACKAGE}.`,
    "",
    "| File | Meaning |",
    "|---|---|",
    rows,
    "",
  ].join("\n");
}

function writeLedger(fixture, entries) {
  write(
    path.join(fixture, "tests/icons/allowlist.json"),
    JSON.stringify({ schemaVersion: 1, entries }, null, 2),
  );
  write(path.join(fixture, "docs/design/icon-policy.md"), policyDoc(entries));
}

function createFixture({
  entries = [adapterEntry()],
  doc = policyDoc(entries),
  files = {},
  packages = {},
} = {}) {
  const fixture = mkdtempSync(path.join(tmpdir(), "icon-policy-"));
  write(
    path.join(fixture, "packages/vue-ui/package.json"),
    JSON.stringify({ name: "@fixture/vue-ui", dependencies: { [KUBAI_ICON_PACKAGE]: "0.35.2" } }, null, 2),
  );
  write(path.join(fixture, ADAPTER), KUBAI_SOURCE);
  write(
    path.join(fixture, "packages/vue-pdf/package.json"),
    JSON.stringify({ name: "@fixture/vue-pdf", dependencies: {} }, null, 2),
  );
  write(path.join(fixture, "docs/design/icon-policy.md"), doc);
  write(
    path.join(fixture, "tests/icons/allowlist.json"),
    JSON.stringify({ schemaVersion: 1, entries }, null, 2),
  );
  for (const [file, content] of Object.entries(files)) write(path.join(fixture, file), content);
  for (const [file, content] of Object.entries(packages)) write(path.join(fixture, file), content);
  return fixture;
}

function runVerifier(cwd, env = {}) {
  return spawnSync(process.execPath, [verifier], {
    cwd: root,
    encoding: "utf8",
    env: {
      ...process.env,
      ICON_GUARD_ROOT: cwd,
      ICON_GUARD_EVIDENCE_DIR: path.join(cwd, "output/icons"),
      ...env,
    },
  });
}

function withFixture(options, run) {
  const fixture = createFixture(options);
  try {
    return run(fixture);
  } finally {
    rmSync(fixture, { recursive: true, force: true });
  }
}

function readSummary(fixture) {
  return JSON.parse(readFileSync(path.join(fixture, "output/icons/summary.json"), "utf8"));
}

test("icon helpers reduce specifiers and reject legacy and third-party icon libraries", () => {
  assert.equal(iconPackageName("kubai-icons-vue/line"), "kubai-icons-vue");
  assert.equal(iconPackageName("@hugeicons/core-free-icons/dist/foo"), "@hugeicons/core-free-icons");
  assert.equal(iconPackageName("lucide-vue-next/dist/icon"), "lucide-vue-next");
  assert.equal(iconPackageName("./local"), null);
  assert.equal(iconPackageName("/absolute"), null);

  assert.equal(isThirdPartyIconLibrary(KUBAI_ICON_PACKAGE), false);
  assert.equal(isThirdPartyIconLibrary(DEFAULT_ICON_PACKAGE), true);
  assert.equal(isThirdPartyIconLibrary(PARITY_ICON_PACKAGE), true);
  assert.equal(isThirdPartyIconLibrary("@hugeicons/react"), true);
  assert.equal(isThirdPartyIconLibrary("@tabler/icons-vue"), true);
  assert.equal(isThirdPartyIconLibrary("@fortawesome/free-solid-svg-icons"), true);
  assert.equal(isThirdPartyIconLibrary("bootstrap-icons"), true);
  assert.equal(isThirdPartyIconLibrary("lucide-react"), true);
  assert.equal(isThirdPartyIconLibrary("@scope/icons-vue"), true);
  assert.equal(isThirdPartyIconLibrary("reka-ui"), false);
  assert.equal(isThirdPartyIconLibrary("kubai-icons", ["kubai-icons"]), false);

  const imports = collectImports(`${KUBAI_SOURCE}\n${HUGE_SOURCE}`);
  assert.deepEqual(
    imports.map((entry) => entry.package),
    [KUBAI_ICON_PACKAGE, PARITY_ICON_PACKAGE],
  );
  assert.deepEqual(iconImportsIn(KUBAI_SOURCE).map((entry) => entry.line), [1]);
});

test("icon allowlist validation rejects globs, legacy tracks, non-adapter files and missing owners", () => {
  const fixture = createFixture();
  try {
    const globbed = validateIconAllowlist(
      { schemaVersion: 1, entries: [adapterEntry({ file: "packages/vue-ui/src/*.ts" })] },
      { root: fixture, today: "2026-11-21" },
    );
    assert.deepEqual(globbed.failures.map((failure) => failure.code), ["ICON_ALLOWLIST_FILE"]);

    const legacyTrack = validateIconAllowlist(
      { schemaVersion: 1, entries: [adapterEntry({ track: "office-chrome" })] },
      { root: fixture, today: "2026-11-21" },
    );
    assert.ok(legacyTrack.failures.some((failure) => failure.code === "ICON_ALLOWLIST_TRACK"));

    const legacyPkg = validateIconAllowlist(
      { schemaVersion: 1, entries: [adapterEntry({ iconPackages: [PARITY_ICON_PACKAGE] })] },
      { root: fixture, today: "2026-11-21" },
    );
    assert.ok(legacyPkg.failures.some((failure) => failure.code === "ICON_ALLOWLIST_PACKAGES"));

    write(path.join(fixture, OTHER_FILE), KUBAI_SOURCE);
    const wrongFile = validateIconAllowlist(
      { schemaVersion: 1, entries: [adapterEntry({ file: OTHER_FILE })] },
      { root: fixture, today: "2026-11-21" },
    );
    assert.ok(wrongFile.failures.some((failure) => failure.code === "ICON_ALLOWLIST_TRACK"));

    const missingOwner = validateIconAllowlist(
      { schemaVersion: 1, entries: [adapterEntry({ issue: "366", reason: "" })] },
      { root: fixture, today: "2026-11-21" },
    );
    assert.ok(missingOwner.failures.every((failure) => failure.code === "ICON_ALLOWLIST_OWNER"));
    assert.equal(missingOwner.failures.length, 2);
  } finally {
    rmSync(fixture, { recursive: true, force: true });
  }
});

test("icon guard accepts the Kubai single-track adapter", () => {
  withFixture({}, (fixture) => {
    const result = runVerifier(fixture);
    assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);
    const summary = readSummary(fixture);
    assert.equal(summary.status, "PASS");
    assert.deepEqual(
      summary.allowedFiles.map((entry) => [entry.file, entry.track, entry.iconPackages]),
      [[ADAPTER, "default-adapter", [KUBAI_ICON_PACKAGE]]],
    );
    assert.equal(summary.scannedSourceFiles, 1);
    assert.deepEqual(summary.declaredDependencies, [
      { file: "packages/vue-ui/package.json", package: KUBAI_ICON_PACKAGE },
    ]);
    assert.match(result.stdout, /icon policy PASS: 1 allowed file/);
  });
});

test("icon guard rejects direct kubai-icons-vue imports outside packages/vue-ui/src/icons.ts", () => {
  withFixture(
    {
      files: {
        "packages/vue-pdf/src/components/BadKubai.vue": `<script setup lang="ts">\nimport { Search } from "kubai-icons-vue/line"\n</script>\n`,
      },
    },
    (fixture) => {
      const result = runVerifier(fixture);
      assert.equal(result.status, 1, result.stdout);
      assert.match(result.stderr, /ICON_IMPORT_NOT_ALLOWLISTED packages\/vue-pdf\/src\/components\/BadKubai\.vue:2/);
    },
  );
});

test("icon guard rejects legacy @lucide/vue and @hugeicons/core-free-icons in source and dependencies", () => {
  withFixture(
    {
      files: {
        [OTHER_FILE]: HUGE_SOURCE,
        "apps/demo/src/OldIcon.ts": LUCIDE_SOURCE,
      },
      packages: {
        "packages/vue-pdf/package.json": JSON.stringify(
          { name: "@fixture/vue-pdf", dependencies: { [PARITY_ICON_PACKAGE]: "4.4.0" } },
          null,
          2,
        ),
        "apps/demo/package.json": JSON.stringify(
          { name: "@fixture/demo", dependencies: { [DEFAULT_ICON_PACKAGE]: "1.76.0" } },
          null,
          2,
        ),
      },
    },
    (fixture) => {
      const result = runVerifier(fixture);
      assert.equal(result.status, 1, result.stdout);
      assert.match(result.stderr, /ICON_THIRD_PARTY_LIBRARY packages\/vue-pdf\/src\/components\/PdfViewerToolbar\.vue:2/);
      assert.match(result.stderr, /ICON_THIRD_PARTY_LIBRARY apps\/demo\/src\/OldIcon\.ts:1/);
      assert.match(result.stderr, /ICON_THIRD_PARTY_DEPENDENCY packages\/vue-pdf\/package\.json/);
      assert.match(result.stderr, /ICON_THIRD_PARTY_DEPENDENCY apps\/demo\/package\.json/);
    },
  );
});

test("icon guard rejects any third-party icon library in source and dependencies", () => {
  withFixture(
    {
      files: {
        "packages/vue-pdf/src/components/ThirdParty.vue": `<script setup lang="ts">\nimport { IconArrow } from "@tabler/icons-vue"\n</script>\n`,
      },
      packages: {
        "packages/vue-pdf/package.json": JSON.stringify(
          {
            name: "@fixture/vue-pdf",
            devDependencies: { "@fortawesome/free-solid-svg-icons": "^6.0.0" },
          },
          null,
          2,
        ),
      },
    },
    (fixture) => {
      const result = runVerifier(fixture);
      assert.equal(result.status, 1, result.stdout);
      assert.match(result.stderr, /ICON_THIRD_PARTY_LIBRARY packages\/vue-pdf\/src\/components\/ThirdParty\.vue:2/);
      assert.match(result.stderr, /ICON_THIRD_PARTY_DEPENDENCY packages\/vue-pdf\/package\.json/);
    },
  );
});

test("icon guard fails closed on stale, unused and expired ledger rows", () => {
  withFixture(
    {
      entries: [adapterEntry({ file: "packages/vue-ui/src/gone.ts" })],
    },
    (fixture) => {
      const stale = runVerifier(fixture);
      assert.equal(stale.status, 1, stale.stdout);
      assert.match(stale.stderr, /ICON_ALLOWLIST_STALE packages\/vue-ui\/src\/gone\.ts/);

      write(path.join(fixture, ADAPTER), "export const OFFICE_ICONS = Object.freeze({})\n");
      writeLedger(fixture, [adapterEntry()]);
      const unused = runVerifier(fixture);
      assert.equal(unused.status, 1, unused.stdout);
      assert.match(unused.stderr, /ICON_ALLOWLIST_ENTRY_UNUSED packages\/vue-ui\/src\/icons\.ts/);

      write(path.join(fixture, ADAPTER), KUBAI_SOURCE);
      writeLedger(fixture, [adapterEntry()]);
      const expired = runVerifier(fixture, { ICON_GUARD_TODAY: "2030-01-01" });
      assert.equal(expired.status, 1, expired.stdout);
      assert.match(expired.stderr, /ICON_ALLOWLIST_EXPIRED/);
    },
  );
});

test("icon guard keeps the policy document and the ledger in sync", () => {
  withFixture(
    {
      doc: "# Fixture icon policy\n\nOfficeIcon uses kubai-icons-vue.\n",
    },
    (fixture) => {
      const result = runVerifier(fixture);
      assert.equal(result.status, 1, result.stdout);
      assert.match(result.stderr, /ICON_POLICY_DOC_DRIFT docs\/design\/icon-policy\.md/);
      assert.match(result.stderr, /packages\/vue-ui\/src\/icons\.ts/);
    },
  );
});

test("icon guard rejects an orphan kubai-icons-vue dependency with no allowlisted importer", () => {
  withFixture(
    {
      packages: {
        "packages/vue-pdf/package.json": JSON.stringify(
          { name: "@fixture/vue-pdf", dependencies: { [KUBAI_ICON_PACKAGE]: "0.35.2" } },
          null,
          2,
        ),
        "packages/vue-pdf/src/components/PlainToolbar.vue": "<template><div /></template>\n",
      },
    },
    (fixture) => {
      const result = runVerifier(fixture);
      assert.equal(result.status, 1, result.stdout);
      assert.match(result.stderr, /ICON_ORPHAN_DEPENDENCY packages\/vue-pdf\/package\.json/);
    },
  );
});

test("the repository ledger enforces single-track Kubai Icons", () => {
  const result = runVerifier(root, { ICON_GUARD_EVIDENCE_DIR: "" });
  assert.equal(result.status, 0, `${result.stdout}\n${result.stderr}`);

  const ledger = JSON.parse(readFileSync(ledgerPath, "utf8"));
  assert.deepEqual(
    ledger.entries.map((entry) => ({
      file: entry.file,
      track: entry.track,
      iconPackages: entry.iconPackages,
    })),
    [
      {
        file: "packages/vue-ui/src/icons.ts",
        track: "default-adapter",
        iconPackages: [KUBAI_ICON_PACKAGE],
      },
    ],
  );

  const policyDocText = readFileSync(path.join(root, "docs/design/icon-policy.md"), "utf8");
  assert.ok(policyDocText.includes("packages/vue-ui/src/icons.ts"));
  assert.ok(policyDocText.includes(KUBAI_ICON_PACKAGE));
});

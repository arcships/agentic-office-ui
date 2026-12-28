import assert from "node:assert/strict";
import { existsSync, readFileSync, readdirSync, statSync } from "node:fs";
import path from "node:path";
import test from "node:test";
import { fileURLToPath } from "node:url";

const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "../..");
const mapPath = path.join(root, "docs/design/kubai-icon-migration-map.json");
const customIconsPath = path.join(root, "packages/vue-ui/src/icons/office-custom-icons.ts");
const officeIconsPath = path.join(root, "packages/vue-ui/src/icons.ts");
const kubaiLineDtsCandidates = [
  path.join(root, "packages/vue-ui/node_modules/kubai-icons-vue/dist/line/index.d.ts"),
  path.join(root, "apps/demo/node_modules/kubai-icons-vue/dist/line/index.d.ts"),
];
const kubaiLineDtsPath = kubaiLineDtsCandidates.find((candidate) => existsSync(candidate)) ?? null;

function readKubaiLineExports() {
  const dts = readFileSync(kubaiLineDtsPath, "utf8");
  return new Set([
    ...[...dts.matchAll(/export\s*\{[^}]*as\s+(\w+)\s*\}/g)].map((m) => m[1]),
    ...[...dts.matchAll(/export\s+declare\s+const\s+(\w+)/g)].map((m) => m[1]),
    ...[...dts.matchAll(/export\s*\{\s*(\w+)\s*\}/g)].map((m) => m[1]),
  ]);
}

function readCustomOfficeIcons() {
  const src = readFileSync(customIconsPath, "utf8");
  return new Set([...src.matchAll(/^\s*"([a-z0-9-]+)"\s*:\s*\{/gm)].map((m) => m[1]));
}

function readOfficeIconRegistryKeys() {
  const src = readFileSync(officeIconsPath, "utf8");
  const match = src.match(/export const OFFICE_ICONS[^=]*=\s*Object\.freeze\(\{([\s\S]*?)\n\}\)/);
  assert.ok(match, "OFFICE_ICONS registry definition must exist in packages/vue-ui/src/icons.ts");
  const keys = new Set();
  for (const entry of match[1].matchAll(/^\s*(?:"([a-z0-9-]+)"|([a-zA-Z0-9_]+))\s*:/gm)) {
    keys.add(entry[1] || entry[2]);
  }
  return keys;
}

function collectLegacyImports(dir, out = []) {
  for (const name of readdirSync(dir)) {
    if (name === "node_modules" || name === "dist") continue;
    const full = path.join(dir, name);
    if (statSync(full).isDirectory()) {
      collectLegacyImports(full, out);
      continue;
    }
    if (!/\.(cjs|cts|js|jsx|mjs|mts|ts|tsx|vue)$/u.test(name)) continue;
    const text = readFileSync(full, "utf8");
    for (const match of text.matchAll(/\bfrom\s+["'](@lucide\/vue|@hugeicons\/core-free-icons)(?:\/[^"']*)?["']/g)) {
      out.push(`${path.relative(root, full).split(path.sep).join("/")}: ${match[1]}`);
    }
  }
  return out;
}

test("packages/ has zero remaining @lucide/vue or @hugeicons/core-free-icons imports", () => {
  const map = JSON.parse(readFileSync(mapPath, "utf8"));
  assert.equal(map.schemaVersion, 1);
  assert.equal(map.kubaiPackage, "kubai-icons-vue");

  const remaining = collectLegacyImports(path.join(root, "packages"));
  assert.deepEqual(
    remaining,
    [],
    `legacy icon imports must be completely removed from packages/: ${remaining.join(", ")}`,
  );

  // Keys stay sorted alphabetically for clean diffs
  assert.deepEqual(Object.keys(map.lucide), [...Object.keys(map.lucide)].sort());
  assert.deepEqual(Object.keys(map.hugeicons), [...Object.keys(map.hugeicons)].sort());
});

test("kubai-icon-migration-map entries exist in OFFICE_ICONS, custom office icons, and kubai-icons-vue/line", () => {
  const map = JSON.parse(readFileSync(mapPath, "utf8"));
  const customSet = readCustomOfficeIcons();
  const officeKeys = readOfficeIconRegistryKeys();

  assert.equal(map.customOfficeIcons.length, customSet.size);
  for (const name of map.customOfficeIcons) {
    assert.ok(customSet.has(name), `customOfficeIcons entry "${name}" is missing from packages/vue-ui/src/icons/office-custom-icons.ts`);
    assert.ok(officeKeys.has(name), `customOfficeIcons entry "${name}" is missing from OFFICE_ICONS`);
  }

  const kubaiExports = kubaiLineDtsPath ? readKubaiLineExports() : null;

  for (const [sectionName, section] of [
    ["lucide", map.lucide],
    ["hugeicons", map.hugeicons],
  ]) {
    for (const [symbol, target] of Object.entries(section)) {
      assert.ok(target.officeName && typeof target.officeName === "string", `${sectionName}.${symbol} needs officeName`);
      assert.ok(
        officeKeys.has(target.officeName),
        `${sectionName}.${symbol} maps to officeName "${target.officeName}" which is missing from OFFICE_ICONS`,
      );
      if (target.source === "office-custom") {
        assert.ok(
          customSet.has(target.customName),
          `${sectionName}.${symbol} references unknown custom icon "${target.customName}"`,
        );
      } else if (target.source === "kubai-line") {
        assert.ok(target.kubaiExport && typeof target.kubaiExport === "string", `${sectionName}.${symbol} needs kubaiExport`);
        if (kubaiExports) {
          assert.ok(
            kubaiExports.has(target.kubaiExport),
            `${sectionName}.${symbol} references missing kubai-icons-vue/line export "${target.kubaiExport}"`,
          );
        }
      } else {
        assert.fail(`${sectionName}.${symbol} has unsupported source "${target.source}"`);
      }
    }
  }
});

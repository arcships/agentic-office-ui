# Vue package framework boundary (#311)

Status: enforced by `pnpm vue:purity`.

## Rule

Every product package under `packages/vue-*` must stay React-free:

- no static/dynamic import, side-effect import, `require()`, reference types or
  CSS `@import` of `react`, `react-dom`, their subpaths, or React-only bridges;
- no `react` / `react-dom` / React-only bridge in `dependencies`,
  `peerDependencies` or `optionalDependencies`;
- no React package in a product build config's `external` list, whether written
  as a string literal (`"react"`) or regex literal (`/^react/`).

React-only bridge entrypoints are rejected because they force React at runtime:
`@pierre/diffs/react`, `@glideapps/glide-data-grid`, plus bare package specifiers
ending in `/react` (for example `@base-ui/react`). Relative/aliased files such
as `./react`, `../react`, `/react` and `@/react` are **not** bridge entries.
Framework-neutral packages remain allowed — for example `@pierre/diffs` core,
`reka-ui`, `papaparse` and `@lucide/vue`.

Reference/study tools (`tools/extend-reference`) and test-only fixtures/specs
are outside this product scan. Files under product `tests/`, `__tests__/`,
`fixtures/`, `dist/`, `node_modules/` and `*.test.*` / `*.spec.*` are excluded.
A package without `src/` is reported with zero source files and is still checked
for manifest dependencies and build configs.

## Run

```bash
pnpm vue:purity
# or
node scripts/ci/verify-vue-package-purity.mjs
```

The script writes `output/vue-purity/summary.json` with:
`{ result, packages, scannedFiles, violations }`. Every failure carries
`file`, `line`, `kind`, `specifier` and the offending dependency section.

Example failure:

```text
- packages/vue-ui/src/island.ts:2 — forbidden React import "react-dom/client"
- packages/vue-ui/package.json:74 — forbidden React dependency "react-dom" in dependencies
- packages/vue-ui/vite.config.ts:54 — forbidden React build external "react"
```

## CI

- `.github/workflows/ci.yml` `check` job runs `pnpm vue:purity` after the style
  gate and before the workspace build.
- `scripts/ci/run-suite.mjs` `check` runs the same step locally.
- `tests/unit/vue-package-purity.test.mjs` covers clean products, neutral
  `@pierre/diffs` core, relative-vs-bare `/react`, static/dynamic/require
  imports, dependency/peer/optional declarations, CSS/type references,
  string/regex build externals, packages without `src/`, CLI evidence and CI
  wiring.

## Known limitation

Build-external scanning understands string literals and regex literals. An
arbitrary computed function such as `external: (id) => computeExternal(id)` is
not evaluated; if the computed set is not represented by a literal elsewhere,
the gate cannot see it. Keep React package names literal in product build
configs so the boundary stays visible to review and CI.

## Why

#298/#299 introduced React islands into `@arcships/vue-ui`; #309/#310 removed
them. This gate prevents the same regression in any current or future Vue
product package without banning framework-neutral renderer cores. Adding a new
`packages/vue-*` package automatically includes it.

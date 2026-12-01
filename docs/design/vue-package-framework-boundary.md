# Vue package framework boundary (#311)

Status: enforced by `pnpm vue:purity`.

## Rule

Every product package under `packages/vue-*` must stay React-free:

- no static/dynamic import, side-effect import, `require()`, reference types or
  CSS `@import` of `react`, `react-dom`, their subpaths, or React-only bridges;
- no `react` / `react-dom` / React-only bridge in `dependencies`,
  `peerDependencies` or `optionalDependencies`;
- no React package in a product build config's `external` list.

React-only bridge entrypoints are rejected because they force React at runtime:
`@pierre/diffs/react`, `@glideapps/glide-data-grid`. Framework-neutral packages
remain allowed — for example `@pierre/diffs` core, `reka-ui`, `papaparse` and
`@lucide/vue`.

Reference/study tools (`tools/extend-reference`) and test-only fixtures/specs
are outside this product scan. Files under product `tests/`, `__tests__/`,
`fixtures/`, `dist/`, `node_modules/` and `*.test.*` / `*.spec.*` are excluded.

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
  `@pierre/diffs` core, static/dynamic/require imports, dependency/peer/optional
  declarations, `/react` bridges, CSS/type references, build externals and CI
  wiring.

## Why

#298/#299 introduced React islands into `@arcships/vue-ui`; #309/#310 removed
them. This gate prevents the same regression in any current or future Vue
product package without banning framework-neutral renderer cores. Adding a new
`packages/vue-*` package automatically includes it.

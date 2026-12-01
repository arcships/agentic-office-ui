# Schema JSON Vue-native view — #310

Branch `fix/310-schema-json-native`, worktree `/tmp/b310`, base `b4c91fc4`.

## Removed

- `packages/vue-ui/src/schema-json-view.ts` (React/ReactDOM/pierre `/react`)
- React, React DOM, `@pierre/diffs`, `@types/react`, `@types/react-dom`
- React/pierre Vite externals
- `.sb-json-react` host styling

## Implemented

- `SchemaJsonView.vue` is Vue-only: per-line tokenizer for keys, strings,
  numbers, literals and punctuation.
- Sticky line-number gutter, pierre-soft light/dark token colors, 12.8px /
  1.625 mono type.
- Schema updates patch the same scroll container, preserving `scrollTop`;
  theme follows document light/dark (tab activation still remounts).
- JSON state remains `data-slot="schema-builder-json"`.

## Purity

- `@arcships/vue-ui` runtime dependencies: `@arcships/office-interaction`,
  `@hugeicons/core-free-icons`, `@lucide/vue`, `papaparse`, `reka-ui`,
  `signature_pad`.
- No React/ReactDOM/@pierre/diffs/@glideapps import in `packages/vue-ui/src`.
- No React/pierre/Glide Vite externals.

## Evidence

Dedicated schema matrix JSON state, 6 captures: **0.98% desktop light / 1.06%
dark**, **2.71% mobile light / 3.06% dark**. All same-size. Previous pierre
wrapper was 0.06% desktop; the residual is native tokenizer vs Shiki raster and
line placement.

## Residuals

- No Shiki worker/highlighting or virtual file header; all lines render.
- Token colors approximate pierre-soft.
- Scroll is preserved within a mounted JSON tab; switching tabs remounts as
  before.
- L1 schema surface remains fixtures-only pending #301.

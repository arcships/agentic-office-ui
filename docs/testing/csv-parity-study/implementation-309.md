# CSV native Vue grid — #309

Branch `fix/309-vue-csv-native`, worktree `/tmp/b309`, base `e6a4f9bb`.

## Removed

- `packages/vue-ui/src/csv-glide.ts`
- React/React DOM/Glide imports in CSV files
- `@glideapps/glide-data-grid/dist/index.css` import
- Glide Vite external and runtime dependency
- Glide canvas mount/update/destroy lifecycle

## Implemented

- Single native Vue virtualized `<table role="grid">` for browsers, SSR and tests.
- 48px toolbar, 34px row, 37px header, 33px row marker, 180px first / 160px
  other columns × zoom.
- Sticky header and row marker; row window virtualization + spacers.
- Filler rows and a full-width filler column reproduce Glide's full-width rules.
- Glide light/dark palette, system font stack, row-marker 11px, cell/header 13px,
  selection accent and hover cell.
- Search selection/reveal, `<mark>` highlighting, upload/download, zoom and
  empty/loading/error behavior preserved.
- Papa Parse remains for upstream parsing semantics.

## Evidence

204 captures (reference/subject/spec), zero errors and zero size mismatches.
Default 0.91% desktop / 1.99% mobile light; empty/error/loading ≤0.2%;
search/menu 0.85–2.3%; selection/hover/scroll 0.9–2.5%.

## Verification

- `node --test tests/component/csv-viewer.test.mjs` (19 cases incl. purity guard)
- `pnpm build`, component/unit/style/docs gates.

## Residuals

- DOM vs Glide canvas text AA/baseline; no pixel-identical claim.
- Native scrollbars vs painted Glide scrollbars.
- Cell text intentionally uses `text-overflow: clip` to match Glide's mid-glyph
  clipping; DOM glyph clipping can still differ by fractional pixel.
- No Glide multi-range drag selection/column resize/canvas accessibility.
- Product `<mark>` search highlight and RFC 4180 download stay.

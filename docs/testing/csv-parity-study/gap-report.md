# CSV viewer parity gap report (#309)

Generated matrix: [captures/comparison.md](captures/comparison.md).
The L1 manifest surface remains pending (#301); its old canvas-derived pixel gate
cannot pass with the native DOM renderer (measured 0.44–0.84% at the L1
viewports). The dedicated 204-capture matrix is the authoritative evidence.

## Implementation

The CSV grid is a native Vue virtualized `<table role="grid">`. The Glide
React island, `csv-glide.ts`, Glide CSS import, Vite external and dependency are
removed. Papa Parse remains.

## Measured

- All 204 reference/subject/spec captures are same-size; zero errors.
- Default: **0.91% desktop / 1.99% mobile light**, 0.86% / 1.92% dark.
- Empty/error/loading: **0.00–0.2%**.
- Search/menu states: **0.85–1.0% desktop**, **1.6–2.3% mobile**.
- Selection/hover/scroll: **0.9–1.1% desktop**, **2.0–2.5% mobile**.
- Wide/long: **0.8–1.3% desktop**, **2.0–2.3% mobile**.

Residuals are DOM vs canvas text AA/baseline, native scrollbars, and portal
collision offsets. Geometry (toolbar 48, row 34, header 37, marker 33,
180/160 columns, full-width rules) matches within 1px.

## Non-comparable / unknowns

- **Fetch error** is a product extension; upstream only accepts `data`.
- Glide multi-range drag selection, column resize and canvas accessibility are
  not reproduced; selection is a single cell with search highlighting.
- Download bytes use the product RFC 4180 serializer, not `Papa.unparse`.
- Native scrollbar chrome differs from Glide's painted scrollbars.
- Cell overflow is hard-clipped (`text-overflow: clip`) like Glide; fractional
  glyph clipping can still differ by a pixel.
- `react`/`react-dom` remain package dependencies only for SchemaBuilder's JSON
  island until #310; no CSV file imports them.

# CSV viewer parity gap report (#298)

Generated matrix: [captures/comparison.md](captures/comparison.md).
The L1 manifest surface is pending (#301); this dedicated matrix is the evidence.

## Measured

- All reference states are same-size at 1440/390/touch × light/dark.
- Glide canvas states (default, wide, long, selection, hover, scroll, parse
  recovery, fatal error) are **0.002–0.006%**.
- Loading is **0.005–0.017%**.
- File menu **0.02–0.6%**; zoom menu **0.005–0.03%**.
- Search popovers **0.07–0.12%** desktop and **0.56–0.75%** mobile. Residual is
  portalled popover collision offset/2px content height, not a visible layout
  divergence.
- Empty state **0.005–0.2%**; residual is mobile text wrap/AA in the reference
  DOM card.

## Non-comparable / unknowns

- **Fetch error:** upstream `CsvViewer` only accepts `data`; it has no fetch
  state. The product `src` path is captured subject-only and documented as an
  extension beyond the pinned block.
- **Upload/download:** the reference exposes them through the file menu; the
  harness captures the menu. Browser download bytes and upload picker are
  covered by component tests, not screenshots.
- Canvas AA can vary by platform; the matrix pins Chromium at DPR 2.
- Glide alpha24 is pinned; a version bump invalidates the matrix.

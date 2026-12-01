# FileSystem parity gap report (#300)

Generated matrix: [captures/comparison.md](captures/comparison.md).

- All paired states are same-size at 1440/390/touch × light/dark.
- Default icons is ~0.28% desktop / ~0.71% mobile.
- List/columns/gallery are ~0.3–0.7% desktop and ~0.8–1.6% mobile.
- Search/filter/sort popovers are ~0.25–0.55% desktop and ~1.1–1.5% mobile.
- The worst paired state is the 390 touch-dark sort popover at ~2.9%, followed by
  gallery dark ~2.4–2.5% and list-expanded dark ~2.2%; these are card/menu chrome
  AA and collision, not layout.

## G3 follow-up

- `sort-open` now opens the reference `Sort by` select, showing Name/Kind/Date
  created/Date modified/Size with the active check.
- List Date Modified values are left-aligned under the header.
- The gallery stage uses the pinned 74×95 folded-corner document glyph rather
  than the small generic card.
- Empty shares the upstream border/footer frame; no content differences.
- Residuals are file-type sprite glyphs (native SVG documents instead of the
  Pierre sprite), text AA, and portalled menu width/collision.

## Unknowns

- `@pierre/trees` shadow-DOM expansion/search is replaced by an equivalent
  native tree; deep expansion focus behavior is not byte-identical.
- Four viewer previews are host-owned; the demo verifies PDF/DOCX/PPTX/XLSX
  integration but the parity matrix does not open binary viewers.
- No L1 baseline: surface is fixtures-only pending #301.
- Upstream has no rename/new/delete/drag/hover-preview-card (page pager exists); those issue asks are
  intentionally not present in the default UI.

# SchemaBuilder parity gap report (#299)

Generated matrix: [captures/comparison.md](captures/comparison.md).

- All reference states are same-size at 1440/390/touch × light/dark.
- Default Form, hover/focus, enum collapse and array editor stay ~0.5–0.8%
  desktop; drag is ~1.3%.
- JSON is **~0.06% desktop / ~0.25% mobile**; the pierre renderer/theme matches.
- Mobile Form is ~1.1%; residual is text AA and popover collision after exact
  table/tab/nested geometry.
- Type menu is ~0.78% desktop; array item menu is ~1.1% desktop and ~2.3%
  mobile because the portalled submenu is wider/right-clamped differently.
- Empty is ~0.06%.
- Validation/read-only/loading/error are subject-only extensions.

## Residual unknowns

- Native drag does not reproduce every dnd-kit collision heuristic for
  cross-container drags.
- The array type submenu is rendered as a single popover rather than dnd-kit’s
  nested menu portal; labels and order match.
- `@pierre/diffs` worker/Shiki assets are consumer-bundled; the package keeps
  the dependency external.
- Upstream has no read-only/loading/error UI; those remain host contracts.

# SchemaBuilder parity gap report (#299)

Generated matrix: [captures/comparison.md](captures/comparison.md).

- All reference states are same-size at 1440/390/touch × light/dark.
- Default Form, hover/focus, enum collapse and array editor stay ~0.5–0.8%
  desktop; drag is ~1.3%.
- JSON is **~0.98–1.06% desktop / ~2.71–3.06% mobile light/dark**. The native
  tokenizer matches line numbers/theme/scroll but not pierre's Shiki raster.
- Mobile Form is ~1.1%; residual is text AA and popover collision after exact
  table/tab/nested geometry.
- Type menu is ~0.78% desktop. The Array row now carries the upstream `›`
  submenu affordance, and array property badges now read `Array<object>` /
  `Array<enum>` instead of the root `Array` label.
- Array item menu remains ~0.9–1.0% desktop and ~2.3–2.8% mobile. That residual is not
  only AA: the array submenu is a flat popover rather than the upstream nested
  portal, so its width/right collision differs at 390; labels, order and badge
  glyphs match.
- Drag remains ~1.3% desktop / ~2.1% mobile because native collision/drop
  previews are not dnd-kit’s exact transforms.
- Empty is ~0.06%.
- Validation/read-only/loading/error are subject-only extensions.

## Residual unknowns

- Native drag does not reproduce every dnd-kit collision heuristic for
  cross-container drags.
- The array type submenu is rendered as a single popover rather than dnd-kit’s
  nested menu portal; labels and order match.
- JSON uses a lightweight Vue tokenizer rather than Shiki/pierre; long files
  render all lines and token colors differ by a few channel values.
- Upstream has no read-only/loading/error UI; those remain host contracts.

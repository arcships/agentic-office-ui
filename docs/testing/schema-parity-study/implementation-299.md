# SchemaBuilder parity implementation — #299

Branch `feat/299-schema-parity`, worktree `/tmp/b299`, base `e6d23ff0`.

## Implemented

- Form/JSON tabbed 560px surface with the upstream 48px bar and 12px form.
- Property table: 27%/23% columns (`sm+`), 24%/36% mobile, 37/41px rows,
  hover drag handles and 32px nested headers.
- Types: string, number, integer, boolean, null, enum, object, array; array
  items include enum/object plus scalars.
- Enum editor, object/array nested tables, add property/value footers.
- Native pointer drag with overlay/drop target and cross-container insertion.
- Keyboard drag: Space/Enter grab, arrows stage, Space/Enter commit, Escape
  restore.
- JSON tab through the pinned `@pierre/diffs@1.2.7` React island; `<pre>`
  fallback where workers/DOM are unavailable. **Superseded by #310:** the React
  wrapper is replaced by a Vue-native line-numbered token view.
- Public model/serializer/import/validation extended for enum, integer, null and
  enum arrays. `required` remains a model/API field for compatibility but is not
  shown in the upstream default table.
- Read-only, loading, error and validation states retained as host extensions.

## Evidence

`tools/schema-parity/capture.mjs` drives reference/subject states:
default, hover, focus, enum-collapsed, type-menu, array-open, array-menu, json,
empty, drag (reference) plus validation/read-only/loading/error (subject-only).
All reference states are same-size at 1440/390/touch at both themes. Default
Form ~0.58% desktop / ~1.09% mobile; JSON ~0.06% desktop / ~0.25% mobile;
empty ~0.06% desktop / ~0.23% mobile. No visible blockers or accepted default
divergence beyond text AA/popover collision.

## Verification

```bash
node --test tests/component/schema-builder.test.mjs
pnpm --filter @arcships/vue-ui build
pnpm lint:style
pnpm build
```

13 component cases cover model serialization (enum/integer/null/array enum),
validation, table/nested render, edits, type switching, add/nested add, keyboard
and pointer drag, read-only, empty/loading/error and the JSON tab.

Residuals: native drag collision heuristics, array submenu portal width,
pierre worker/bundle ownership; see [gap-report.md](gap-report.md).

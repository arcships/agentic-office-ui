# ADR: SchemaBuilder drag sorting and JSON renderer (#299/#310)

- Status: Accepted
- Date: 2026-12-01
- Reference: `extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`,
  `apps/v4/components/extend/schema-builder.tsx`
- Related: #179, #299, #301

## Context

Upstream SchemaBuilder uses `@dnd-kit/core` + `@dnd-kit/sortable` for
pointer/keyboard sorting and `@pierre/diffs` for the JSON tab. dnd-kit is a React
hook library; there is no official Vue binding. The upstream JSON view is a
virtualized Shiki/pierre worker pipeline, not a plain `<pre>`.

The default Form surface must stay 1:1, while the public Vue API, tests and
read-only/loading/error host states remain available.

## Decision

### Drag sorting: native Vue pointer + keyboard layer

- Use one shared context (`SchemaBuilderRowContext`) with `beginPointerDrag`
  and `onDragKeydown`.
- Pointer: floating row overlay, drop-target line and cross-container insertion
  into object/array containers.
- Keyboard: Space/Enter grabs, ArrowUp/Down stages sibling moves, Space/Enter
  commits, Escape restores the snapshot. This matches dnd-kit’s keyboard
  commit model.
- Do not add `@dnd-kit/*` (React-only) or a new SortableJS wrapper. The nested
  table is the only sortable surface; a 100-line native layer is smaller than a
  second drag runtime and keeps focus/ARIA under our control.

### JSON tab: Vue-native line-numbered renderer (#310, supersedes #299)

- Render serialized JSON in `SchemaJsonView.vue` with Vue only.
- Tokenize each line into keys, strings, numbers, literals and punctuation;
  use the pinned pierre-soft foreground/key/string/number/literal colors, 12.8px
  monospace and 1.625 line height, with a sticky line-number gutter.
- Schema updates patch the same scroll container in place, preserving
  `scrollTop`; tab activation still mounts a fresh view.
- Remove `schema-json-view.ts`, React/React DOM/`@pierre/diffs` dependencies and
  Vite externals. `@pierre/diffs` remains a reference-only package because its
  package-level peer dependencies include React.

### Residual

- No Shiki worker or virtual file header; long JSON documents render all lines.
- Token colors are close but not byte-identical to pierre's Shiki output.
- Desktop 0.98–1.06%, mobile 2.71–3.06% in the dedicated JSON state.

## Consequences

- The package has no React/pierre runtime dependency or JSON worker chunk.
- Native drag needs its own tests; pointer and keyboard paths are covered in
  `tests/component/schema-builder.test.mjs`.
- The JSON view needs its own tokenizer tests; line numbers, theme and
  scroll-preserving updates are covered there.
- A future Vue dnd binding can replace the native layer without changing the
  public `SchemaBuilder` API.

# ADR: SchemaBuilder drag sorting and JSON diff renderer (#299)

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

### JSON tab: pinned `@pierre/diffs` React island

- Add `@pierre/diffs@1.2.7` (Apache-2.0) and mount `File` through the existing
  React island bridge (`schema-json-view.ts`).
- This is the same renderer/theme/version as the reference, so JSON syntax
  colors, line numbers and virtualization match instead of being approximated.
- React/React DOM and `@pierre/diffs` stay external in the library build; the
  package dynamically imports them only when the JSON tab opens.
- Non-browser/Fallback environments render the serialized JSON in `<pre>`.

## Consequences

- Package adds one Apache-2.0 dependency and a dynamic JSON chunk. No worker is
  created by our package; consumers that bundle `@pierre/diffs` may receive its
  worker/Shiki assets. The default Form tab does not load them.
- Native drag needs its own tests; pointer and keyboard paths are covered in
  `tests/component/schema-builder.test.mjs`.
- A future Vue dnd binding can replace the native layer without changing the
  public `SchemaBuilder` API.

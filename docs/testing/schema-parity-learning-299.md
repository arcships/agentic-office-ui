# SchemaBuilder full-corpus learning (#299)

Status: **implemented in #299**; see
[implementation-299](schema-parity-study/implementation-299.md).

## Corpus read

- `apps/v4/components/extend/schema-builder.tsx` (2,703 lines): Form/JSON tabs,
  property table, type badges/menu, enum and array editors, nested
  collapsibles, drag overlay/drop preview, JSON view and sample schema.
- `@dnd-kit/core` + `sortable` + `utilities`: PointerSensor/KeyboardSensor,
  `sortableKeyboardCoordinates`, `verticalListSortingStrategy`,
  `DragOverlay`, `useDroppable`, `useSortable`, cross-container collision.
- `@pierre/diffs@1.2.7`: `File`, `Virtualizer`, worker pool, pierre light/dark
  soft themes, metrics (12.8px / 1.625 line height).
- Existing Vue `SchemaBuilder.vue`/`SchemaBuilderFieldRow.vue`/schema model,
  tests, ADR #178 architecture map and attribution docs.

## Findings

1. The old Vue card editor is a different product surface: it has a required
   checkbox, stacked inputs, button reorder and no Form/JSON tabs. Upstream is
   a fixed 560px tabbed table with a 48px tab bar.
2. Upstream types are string/number/integer/boolean/null/enum/object/array;
   enum values and array items have their own nested editors.
3. Upstream has no delete-property button and no required checkbox; fields are
   added and reordered, and enum/array values are added through table footers.
4. Sorting is pointer + keyboard; `Escape` must restore the pre-drag schema,
   so keyboard reordering has to be staged until Space/Enter.
5. JSON is a pierre virtualized code view, not a `<pre>`; colors/line numbers
   depend on the pinned package and theme.
6. There is no upstream read-only/loading/error/fetch state. Those remain host
   extensions and are captured subject-only.
7. Import/export are model APIs upstream does not expose as UI; our public
   helpers stay, and the JSON tab reflects the serialized schema live.

## Decision

Hybrid implementation:

- Vue table/tabs/nested/enum editors and a native pointer+keyboard sortable
  layer (no React-only dnd-kit, no new SortableJS wrapper).
- Pinned `@pierre/diffs` React island for the JSON tab, reusing the CSV-era React
  infrastructure.
- Public model extended with enum/integer/null/enum-array; `required` remains a
  backwards-compatible model field but is not shown in the upstream default UI.

Alias: [drag/diff ADR](../../design/schema-builder-drag-diff-adr.md).

## Risks

- The native drag layer supports sibling + cross-container drops but does not
  reproduce every dnd-kit collision heuristic.
- pierre worker assets are consumer-bundled; default Form does not load them.
- Mobile popover collision and canvas-free text AA remain matrix residuals.

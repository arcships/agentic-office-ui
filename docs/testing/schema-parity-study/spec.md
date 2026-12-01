# SchemaBuilder parity spec (#299)

Pinned reference: `extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`,
`apps/v4/components/extend/schema-builder.tsx`; dnd-kit 6.3.1/sortable 10.0.0;
Reference JSON uses `@pierre/diffs` 1.2.7; product JSON is Vue-native (#310).

## Surface

| Token | Reference |
|---|---|
| Root | 560px flex column, background |
| Tab bar | 48px, px12, bottom border |
| Tabs | 28px desktop / 32px mobile list; 24/28px triggers |
| Form padding | 12px |
| Table | 1px border, radius 8px |
| Header | 32.5px desktop / 48.5px mobile wrapping |
| Property row | 37px desktop / 41px mobile |
| Key column | 27% (`sm+`), 24% mobile |
| Type column | 23% (`sm+`), 36% mobile |
| Badge | 20px high, 12px/16px text, icon 14px |
| Drag handle | 20px circle, appears on row hover/focus |
| Nested header | 32px, 12px/16px label, chevron 14px |
| Enum table | 34%/66% columns, 37px rows, 36px add footer |
| JSON | 12.8px/1.625 mono, sticky line numbers, pierre-soft token colors |

## Types

`string`, `number`, `integer`, `boolean`, `null`, `enum`, `object`, `array`.
Array items: string/number/integer/boolean/enum/object.

## State graph

```text
schema
 ├─ empty properties ───────────────► table header + Add property
 ├─ invalid names/types ────────────► inline + summary issues
 ├─ enum/object/array ──────────────► collapsible nested editor
 ├─ readOnly ───────────────────────► controls hidden/readonly
 ├─ loading / error ────────────────► host state replacing content
 ├─ Form tab ───────────────────────► table; hover/focus drag; type menu
 └─ JSON tab ───────────────────────► Vue line-numbered token highlight
```

## Interactions

- Pointer drag: floating row overlay; drop into sibling/object/array list.
- Keyboard drag: Space/Enter grabs, Up/Down stages, Space/Enter commits,
  Escape restores.
- Type menu: scalar types + enum/object + array item submenu.
- Enum/array item editors add values and support drag handles.

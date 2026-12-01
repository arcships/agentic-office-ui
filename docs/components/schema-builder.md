# SchemaBuilder：抽取 schema 编辑器（#299）

> 上游参考：`extend-hq/ui@70fe70c6f1e1eee53954c6923f3d9f583557a57e`
> `apps/v4/components/extend/schema-builder.tsx`（2,703 行，MIT）。
> 组件入口：`@arcships/vue-ui` 的 `SchemaBuilder`；模型入口见 §3。
> 视觉证据：[schema-parity-study](../testing/schema-parity-study/README.md)；
> 依赖决策：[drag/diff ADR](../design/schema-builder-drag-diff-adr.md)。

## 1. 默认界面

- 560px 高，48px Form/JSON 标签栏，12px 表单内边距。
- Form 是 Property key / Type / Description 三列表格；桌面列宽 27%/23%，
  移动端 24%/36%，移动端表头与行更高。
- 类型：`string`、`number`、`integer`、`boolean`、`null`、`enum`、
  `object`、`array`；数组元素支持标量、enum 和 object。
- enum、object、object-array 使用可折叠嵌套表；enum 有独立 Value/Description
  表和 “Add enum value” footer。
- 行 hover/focus 显示拖拽手柄；指针拖拽有浮层和落点提示，键盘用
  Space/Enter 抓起、方向键移动、Space/Enter 提交、Escape 还原。
- JSON 标签是 Vue 原生行号视图 + 轻量 JSON token 高亮（pierre-soft 颜色、
  等宽 12.8px），无 React/pierre runtime；schema 变化原地更新并保留滚动位置。

## 2. 数据模型

```ts
type SchemaBuilderScalarType = "string" | "number" | "integer" | "boolean" | "null"
type SchemaBuilderFieldType = SchemaBuilderScalarType | "object" | "array" | "enum"
type SchemaBuilderArrayItemType = Exclude<SchemaBuilderScalarType, "null"> | "object" | "enum"

interface SchemaBuilderEnumValue { id: string; value: string; description: string }

interface SchemaBuilderField {
  id: string
  name: string              // JSON property key
  type: SchemaBuilderFieldType
  description?: string
  required?: boolean        // 持久化兼容；上游默认表不显示必填勾选
  properties?: SchemaBuilderField[]
  itemType?: SchemaBuilderArrayItemType
  enumValues?: SchemaBuilderEnumValue[]
  itemEnumValues?: SchemaBuilderEnumValue[]
}

interface SchemaBuilderSchema { properties: SchemaBuilderField[] }
```

## 3. API

Props：`schema`、`title`、`description`、`readOnly`、`loading`、`error`、
`emptyMessage`、`className`。`title`/`description` 是宿主页头扩展，默认不渲染
（默认界面与上游标签栏一致）。

事件：`update:schema`、`schema-change`、`validation-change`、`export`。
实例方法：`toJSONSchema()`、`issues()`、`exportJson()`。

纯函数与类型：`serializeSchemaBuilderSchema`、`parseJsonSchema`、
`parseSchemaBuilderJsonText`、`validateSchemaBuilderSchema`、
`findSchemaBuilderField`、`createSchemaBuilderField`、
`nextSchemaBuilderFieldName`、`createEmptySchemaBuilderSchema`、
`SCHEMA_BUILDER_FIELD_TYPES`、`SCHEMA_BUILDER_ARRAY_ITEM_TYPES`、
`SchemaBuilderParseError`、`SchemaBuilderSchema`、`SchemaBuilderField`、
`SchemaBuilderFieldType`、`SchemaBuilderArrayItemType`、
`SchemaBuilderEnumValue`、`SchemaBuilderIssue`、`SchemaBuilderImportWarning`、
`SchemaBuilderParseResult`、`SerializedSchema`、`SerializedSchemaField`。

导入仍是模型 API：宿主用 `parseJsonSchema()`/`parseSchemaBuilderJsonText()`
读取 JSON Schema 后替换 `schema`；导入器支持 enum、integer、null、object、
enum-array，并对数组的数组等不支持形状返回 warning。

## 4. 序列化

- enum 输出 `{ type: "string", enum: [...], enumDescriptions? }`。
- array enum 输出 `{ type: "array", items: { type: "string", enum: [...] } }`。
- integer/null 原样保留。
- object/array-object 保持嵌套 properties；`required` 仍写入 serialized JSON
  以兼容 #179 宿主，但默认 UI 不再显示必填勾选。

## 5. 状态与可访问性

- Form/JSON 标签均为 `role="tab"`；表格是语义 `<table>`。
- 类型菜单、拖拽手柄、添加行均有可访问名称；行有
  `data-schema-builder-property-id` / `-row-id` 与 `data-field-id`。
- 空 schema 显示表头 + Add property；validation 在行内和汇总 `role="alert"`
  显示；read-only 隐藏 drag/add 并将输入设为只读、类型触发器禁用。
- loading/error 是宿主扩展；上游没有对应状态。
- 390 下保留三列并按上游增高表头/行，不隐藏 Description。

## 6. 依赖与残余差异

- `@arcships/vue-ui` 不再依赖 React、React DOM、`@pierre/diffs` 或 Glide；
  JSON 标签完全由 Vue 渲染。
- 不引入 `@dnd-kit/*` 或 SortableJS：native Vue pointer+keyboard 层覆盖嵌套
  列表、浮层和 Escape 回滚。
- 残余：native drag 不复制 dnd-kit 的全部 collision heuristic；数组类型菜单
  使用单个 popover 而非嵌套 portal；JSON 使用轻量 tokenizer 而非 Shiki
  worker（无自动换行/虚拟文件头），桌面约 1.0%、移动约 2.7–3.1%。

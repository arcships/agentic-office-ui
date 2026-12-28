# 图标策略：Kubai Icons 单轨统一（#180 / #366）

> 决策：**Kubai Icons 单轨**。全仓库 `packages/*/src` 与 `apps/*/src` 统一通过
> `<OfficeIcon name="...">` 使用图标，底层唯一数据源为 **`kubai-icons-vue@0.35.2`**
> （Line / Duotone / Layered + 15 枚自绘办公缺口图标）。
>
> **唯一**允许直接导入 `kubai-icons-vue` 的源文件是 `packages/vue-ui/src/icons.ts`，
> 登记在 [`tests/icons/allowlist.json`](../../tests/icons/allowlist.json)。
> `@lucide/vue`、`@hugeicons/core-free-icons` 及任何第三方图标库（禁止引入第三个图标库）在源码与 `package.json` 中均禁止出现。
>
> 门禁：`pnpm icons:check`（`scripts/ci/verify-icons.mjs`），接入 `pnpm test:docs` 与 CI `ui-contracts`。

## 1. 演进历史

- **0.8.x（#180）**：早期为对齐上游 Extend 像素基线，采用了 `@lucide/vue` + `@hugeicons/core-free-icons` 受控双轨（24 个 allowlist 文件）。
- **Design System v2（Stage 3A / 3B / 3C）**：
  - Stage 3A 将 `kubai-icons-vue@0.35.2` 接入 `packages/vue-ui/src/icons.ts`（`OFFICE_ICONS` 含 15 枚自绘办公缺口图标），迁移全部 `vue-ui` 内部组件；
  - Stage 3B 迁移 `vue-docx`、`vue-xlsx`、`vue-pptx`、`vue-pdf`、`vue-ofd` 全部组件至 `<OfficeIcon>`；
  - Stage 3C（本阶段）将 `apps/demo/src/refine-compare/KubaiIcon.vue` 委托给 `<OfficeIcon>`，从所有 `packages/*` 与 `apps/demo` 移除 `@lucide/vue`、`@hugeicons/core-free-icons` 及 demo 直连 `kubai-icons-vue`，并将 `verify-icons.mjs` 收敛为单轨硬门禁。
  - `HugeIcon` / `HugeIconData` 仅保留零依赖的 `@deprecated` SVG 元组渲染器导出以维持公开 API 向后兼容，不引入任何 `@hugeicons/*` 包。
  - `tools/extend-reference` 为固定上游参考 build（不在扫描范围内），保留历史许可归属说明。

## 2. 允许清单（单轨）

机器可读版本是 [`tests/icons/allowlist.json`](../../tests/icons/allowlist.json)；
`verify-icons.mjs` 会拒绝任何与下表不一致的漂移：

| 文件 | 轨道 | 图标包 | 说明 |
|---|---|---|---|
| `packages/vue-ui/src/icons.ts` | `default-adapter` | `kubai-icons-vue` | 唯一适配层：按需命名导入 `kubai-icons-vue`（line / duotone / layered）并登记进 `OFFICE_ICONS`（含 15 枚自绘办公图标）；其他文件统一使用 `<OfficeIcon name="...">` |

## 3. 新增图标：只有一条路

1. 在 `packages/vue-ui/src/icons.ts` 中从 `kubai-icons-vue/line`（按需可加 `duotone` / 默认 layered）命名导入并登记进 `OFFICE_ICONS`（键名 kebab-case）。
2. 业务组件一律写 `<OfficeIcon name="..." />`；需要可访问名称时传 `label`，需要宿主自定义图标时传 `:icon="MyIcon"` 或 `provideOfficeIcons()`。
3. 如确为办公专属缺口图标，在 `packages/vue-ui/src/icons/office-custom-icons.ts` 中按 24×24、round cap/join、`stroke-width: var(--office-icon-stroke, 1.65)` 规范新增。
4. 严禁在 `packages/*/src` 或 `apps/*/src` 直连 `kubai-icons-vue`、`@lucide/vue`、`@hugeicons/core-free-icons` 或任何其他第三方图标库；严禁在对应 `package.json` 中声明上述禁用依赖。

## 4. 门禁行为

```bash
pnpm icons:check                          # = node scripts/ci/verify-icons.mjs
node scripts/ci/verify-icons.mjs --json   # 机器可读 summary
```

扫描范围：`packages/*/src/**` 与 `apps/*/src/**` 的 `.ts/.tsx/.mts/.cts/.js/.jsx/.mjs/.cjs/.vue`，以及对应工作区 `package.json` 的全部依赖字段。

| 代码 | 触发条件 |
|---|---|
| `ICON_IMPORT_NOT_ALLOWLISTED` | `packages/vue-ui/src/icons.ts` 之外的源码直连 `kubai-icons-vue` |
| `ICON_THIRD_PARTY_LIBRARY` / `ICON_THIRD_PARTY_DEPENDENCY` | 源码或 `package.json` 出现 `@lucide/vue`、`@hugeicons/core-free-icons` 或任何第三方图标库 |
| `ICON_ALLOWLIST_STALE` / `_UNUSED` / `_UNUSED_PACKAGE` / `_DUPLICATE` / `_ORDER` | 条目指向不存在的文件、未实际导入、重复或未排序 |
| `ICON_ALLOWLIST_SCHEMA` / `_FILE` / `_PACKAGES` / `_TRACK` / `_OWNER` / `_EXPIRED` | 条目字段非法、轨道或文件不合规、`reviewBy` 过期 |
| `ICON_ORPHAN_DEPENDENCY` / `ICON_UNDECLARED_DEPENDENCY` | 声明了 `kubai-icons-vue` 但无登记直连文件，或登记文件未声明该依赖 |
| `ICON_POLICY_DOC_MISSING` / `ICON_POLICY_DOC_DRIFT` | 本文档缺失，或 ledger 条目在本文件里没有对应行 |

## 5. 依赖与包边界

| 包 | 声明 | 说明 |
|---|---|---|
| `@arcships/vue-ui` | `kubai-icons-vue: "0.35.2"` | 唯一允许声明并按需外部化导入 `kubai-icons-vue` 的包（构建保持 external） |
| `@arcships/vue-{docx,xlsx,pptx,pdf,ofd}` | 无图标包依赖 | 统一经由 `@arcships/vue-ui` 的 `<OfficeIcon>` 使用 |
| `apps/demo` | 无图标包依赖 | 统一经由 `@arcships/vue-ui` 的 `<OfficeIcon>` 使用（`KubaiIcon.vue` 已改为 `<OfficeIcon>` 轻量委托） |

参见 [`THIRD_PARTY_NOTICES.md`](../../THIRD_PARTY_NOTICES.md) 与 [`docs/upstream/attribution.json`](../upstream/attribution.json)。

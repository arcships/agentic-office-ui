# @arcships/vue-ofd

## 当前状态

本包提供基于 Vue 3 的 GB/T 33190-2016 OFD 浏览器查看器与编辑器，支持 GB/T 38540-2020 电子签章元数据展示、批注/审阅/签章面板、增量与重写保存、导出 PDF 以及统一 `OfficeEditableSession<"ofd">` Agent 会话接口。

```bash
pnpm add @arcships/ofd-core @arcships/vue-ofd
```

```ts
import { OfdViewer, OfdEditor } from "@arcships/vue-ofd"
import "@arcships/vue-ofd/style.css"
```

## 本地化

`OfdViewer` 与 `OfdEditor` 支持 `locale`（内置 `"en"` 与 `"zh-CN"`）和 `messages` 覆盖，也可以通过 `provideOfdMessages` / `useOfdLocale` / `useOfdMessages` 在自定义界面中复用 `@arcships/office-interaction` 的共享消息目录：

```vue
<OfdViewer :source="ofdBytes" locale="zh-CN" />
```

## 组件边界

Vue 包负责：

- `OfdViewer`：只读浏览、缩放、翻页、搜索、大纲/标引/附件/签章检查器与 PDF 导出；
- `OfdEditor`：原位文本编辑、批注、签章/审阅提案面板、撤销/重做与本地保存；
- `OfdPageCanvas`：单页渲染画布组件；
- `createOfdAgentSession` / `useOfdAgentSession`：实现统一 `OfficeEditableSession<"ofd">`，供 Agent 工具调用、提案审阅与字节导出。

Vue 包不负责：

- 独立实现 OFD ZIP 解包、ASN.1 签章解析或 PDF 生成（全部委托给 `@arcships/ofd-core`）；
- 内置国家 CA 根证书或跳过签章保护策略。

## 最小使用方式

```vue
<script setup lang="ts">
import { shallowRef } from "vue"
import { OfdEditor, type OfdEditableSession } from "@arcships/vue-ofd"
import "@arcships/vue-ofd/style.css"

const source = shallowRef<Uint8Array | null>(null)
const session = shallowRef<OfdEditableSession | null>(null)
</script>

<template>
  <OfdEditor
    :source="source"
    file-name="sample.ofd"
    locale="zh-CN"
    @session-change="session = $event"
  />
</template>
```

## 常用重导出

根入口同时重导出 `@arcships/ofd-core` 的常用函数与类型：`parseOfdBytes`、`exportOfdBytes`、`exportOfdAsPdf`、`createOfdDocumentModel`、`OfdDocument`、`OfdEditableModel`、`OfdAnnotation`、`OfdSealInfo` 与 `OfdSaveMode`。

## 文档

- [公开接口合同](https://github.com/arcships/agentic-office-ui/blob/master/docs/api/public-api-contract.md)
- [组件手册](https://github.com/arcships/agentic-office-ui/blob/master/docs/components/README.md)
- [API 导航](https://github.com/arcships/agentic-office-ui/blob/master/docs/api/README.md)

## 验证

在仓库根目录执行：

```bash
pnpm --filter @arcships/vue-ofd typecheck
pnpm --filter @arcships/vue-ofd build
node scripts/ci/verify-vue-package-purity.mjs
```

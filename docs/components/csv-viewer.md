# CSV Viewer

`CsvViewer` 是 `@arcships/vue-ui` 的只读分隔文本查看器：CSV/TSV 解析、虚拟化 DOM
表格、单元格选择/搜索、缩放、上传和下载。**#309 起不再包含 React/Glide island**；
网格是原生 Vue `<table role="grid">`，浏览器、SSR 与测试走同一实现。

决策与视觉证据见 [CSV Viewer ADR](../design/csv-viewer-adr.md) 和
[CSV parity study](../testing/csv-parity-study/README.md)。

## 运行时依赖

- `papaparse@5.5.3`（MIT）：仅解析，沿用上游 `header: true`、
  `skipEmptyLines: "greedy"` 语义。
- 无 React、React DOM、`@glideapps/glide-data-grid` 或 canvas runtime。
- `react`/`react-dom` 仍可能作为 `@arcships/vue-ui` 的 temporary 依赖，仅供
  SchemaBuilder JSON island 使用；任何 CSV 文件都不导入它们（#310 移除）。

## 最小用法

```vue
<script setup lang="ts">
import { CsvViewer } from "@arcships/vue-ui"
import "@arcships/vue-ui/style.css"
import "@arcships/vue-ui/theme.css"

const csv = `Name,Team,Amount
Alice,Alpha,"1,200"
Bob,Beta,900`
</script>

<template>
  <CsvViewer :data="csv" file-name="pipeline.csv" search />
</template>
```

默认高度 560px。`height` 或 CSS `--csv-viewer-height` 可覆盖。

## Props / events / methods

Props：`data`、`file`、`src`、`fileName`、`delimiter`、`search`、
`searchDebounce`、`height`、`maxFileSize`、`loading`、`locale`/`messages`、`class`。

事件：`load`、`error`、`download`、`update:data`。

实例方法：`reload()`、`retry()`、`download()`、`openFilePicker()`、
`runSearch()`、`clearSearch()`、`nextResult()`、`previousResult()`、
`setZoom()`、`zoomIn()`、`zoomOut()`、`selectCell()`、`getState()`。

纯函数：`parseCsvText`、`decodeCsvBuffer`、`serializeCsv`、
`detectCsvDelimiter`、`normalizeCsvDelimiter`、`findCsvMatches`、
`resolveCsvVisibleRange`、`csvCellLetters`、`csvCellAddress`。

## 原生网格几何

| Token | 值 |
|---|---|
| 工具栏 | 48px，右对齐 |
| 行高 | 34px × zoom |
| 表头 | 37px × zoom |
| 行号列 | 33px × zoom（参考 32–33px） |
| 首列 / 其余列 | 180px / 160px × zoom |
| 字体 | system UI stack，13px；表头 600；行号 11px |
| 主题 | cell `#fff/#0a0a0a`、header `#fafafa/#171717`、border `#e5e5e5/#262626` |
| 选择 | pale-blue accent 背景 + 1px accent ring |
| 空白区域 | 填充行 + 全宽 filler 列，横向/纵向网格线延伸到 viewport 边缘 |

行虚拟化通过 `resolveCsvVisibleRange` + top/bottom spacer 完成；滚动时只渲染
可见行。行号与表头分别 sticky 在左侧/顶部。

## 状态

| 状态 | 触发 | 渲染 |
|---|---|---|
| `empty` | 无数据或只有空行 | 上游 `max-w-md` 上传卡 |
| `loading` | `loading` prop、上传/URL 读取 | 居中 16px spinner |
| `error` | 解析/读取/HTTP/超限 | 居中 destructive 文案 |
| `ready` | 至少一行 | 工具栏 + 原生 grid |

## 搜索与缩放

- 搜索是大小写不敏感子串匹配，扫描所有数据行，500 行分批让出事件循环。
- 活动命中单元格被选中并滚动到可视区域；可见文本用 `<mark>` 高亮。
- 搜索浮层显示 `当前/总数`、`列名!A1`、上一项/下一项和 Clear。
- 缩放预设 75/100/125/150/200；行高、表头、列宽、字体和行号宽度一起缩放。

## 可访问性

- 原生 `<table role="grid">`：列头/行号/gridcell、`aria-selected`、
  `aria-rowcount`/`aria-colcount`。
- 单元格可点击选择；工具栏、缩放、搜索和菜单均为语义控件。
- 上传 input 有可访问名称；loading spinner 有 `role="status"`。

## 与参考的差异（#309）

- 参考是 Glide canvas；这里是 DOM/CSS。**默认桌面 0.91%、移动 1.99%**
  （light），差异来自文字 AA、canvas 基线与 DOM line-height；空/错/loading
  ≤0.2%，弹出层约 1–2%。
- 参考 Glide 的多行/范围拖拽选择、列宽拖拽和 canvas 无障碍未移植；这里是
  单单元格选择 + roving 搜索选择。
- `Download` 使用 `serializeCsv` RFC 4180，不是 `Papa.unparse`。
- `fetch-error` 是产品扩展，上游只有 `data`。
- L1 `csv-viewer` 仍是 pending #301；旧的 canvas 像素门槛不能由原生 DOM 满足，
  本 issue 以 dedicated 204-capture matrix 为准。
- 完整矩阵：[comparison](../testing/csv-parity-study/captures/comparison.md)。

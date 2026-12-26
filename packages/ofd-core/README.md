# @arcships/ofd-core

## 当前状态

本包提供 GB/T 33190-2016 OFD 与 GB/T 38540-2020 电子签章（SESeal）的纯浏览器净室实现，包含安全解包解析、渲染模型、模板页与几何变换、无签章原位编辑模型、增量/重写导出以及标准 PDF 导出。

```bash
pnpm add @arcships/ofd-core
```

纯数据与无框架能力也可以直接从 `@arcships/ofd-core/core` 导入。根入口目前完整重导出 `./core` 的公开符号，不依赖 Vue、DOM 或服务端工具链。

## 入口边界

- `.`（`src/index.ts`）：公开入口，重导出 `./core` 的全部解析、编辑、导出与类型能力；
- `./core`（`src/core.ts`）：平台无关的 OFD/SESeal 解析器（`parseOfdBytes`、`decodeSeSeal`、`parseAsn1Der`）、几何与 CTM 工具、安全 ZIP 读写（`unzipOfdSafe`、`zipOfdEntries`）、编辑模型（`createOfdDocumentModel`）、增量/重写保存（`exportOfdBytes`）与 PDF 导出（`exportOfdAsPdf`）；
- `./package.json`：包元数据入口。

本包不访问 `window`、`document` 或 Vue 运行时，也不内嵌外部专有 SDK。已签章文档在默认模式下受保护，未经显式重写不会破坏原有受保护部件的 SHA-256 哈希。

## 快速示例

```ts
import {
  createOfdDocumentModel,
  exportOfdAsPdf,
  exportOfdBytes,
  parseOfdBytes,
} from "@arcships/ofd-core"

const doc = parseOfdBytes(ofdBytes)
const model = createOfdDocumentModel(doc)
model.addAnnotation({
  type: "Comment",
  pageIndex: 0,
  boundaryMm: { x: 10, y: 10, width: 40, height: 10 },
  remark: "核对金额",
})

const updatedOfd = exportOfdBytes(model.document, { mode: "incremental" })
const pdfBytes = exportOfdAsPdf(doc)
```

## 电子签章与验证边界

- 解析并展示 GB/T 38540-2020 `SESeal` 元数据与签章图像（`PNG`/子 OFD 等）；
- 密码学 CA 验签能力通过可选宿主验证钩子接入，默认只进行结构解析（`structural-only`），不宣称内置国家根证书或离线 CA 信任链；
- PDF 导出支持标准文本、图像、路径与中文字体映射（可选 TTF 字体嵌入）。

## 文档

- [公开接口合同](https://github.com/arcships/agentic-office-ui/blob/master/docs/api/public-api-contract.md)
- [API 导航](https://github.com/arcships/agentic-office-ui/blob/master/docs/api/README.md)

## 验证

在仓库根目录执行：

```bash
pnpm --filter @arcships/ofd-core typecheck
pnpm --filter @arcships/ofd-core build
node scripts/ci/evaluate-wps-ofd-corpus.mjs
```

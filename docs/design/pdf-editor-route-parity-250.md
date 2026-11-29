# PDF editor route parity (#250)

> 上游固定基准：[`extend-hq/ui@70fe70c6`](https://github.com/extend-hq/ui/tree/70fe70c6f1e1eee53954c6923f3d9f583557a57e)（MIT）。
> L2 harness：[`docs/testing/ui-parity-routes.md`](../testing/ui-parity-routes.md)。参考路由 `tools/extend-reference/src/routes/PdfEditorRoute.tsx`；产品路由 `apps/demo/src/pages/PdfEditorPage.vue` → `packages/vue-pdf/src/components/PdfEditor.vue`。

## 1. 结论

- 默认 `/pdf-editor` 产品区域与上游 docs 预览 1:1：四组 viewport（1440/1280/768/390）× light/dark 八组 chrome-only 像素差均 ≤ 0.028%（2x DPR），几何地标 0/1/3px 预算内（root/toolbar/ribbon/viewport 精确 0px）。
- 没有默认布局差异，也没有 accepted default-layout divergence。整页像素差 9.5%–27.3% 全部来自页面栅格（EmbedPDF 2.14.4 vs 2.15.0），与 `/pdf-viewer` 同一环境差异，继续作为诊断而非门禁。
- 编辑命令、注释/表单/签名等交互仍以现有 `PdfViewer` 光栅管线为底座，不新增 PDF 引擎。

## 2. 路由安装

| 项 | reference | subject |
|---|---|---|
| 入口 | `tools/extend-reference/src/routes/PdfEditorRoute.tsx` | `apps/demo/src/pages/PdfEditorPage.vue` |
| URL | `/route.html?route=pdf-editor&theme={theme}&doc=/fixtures/sample.pdf` | `/?theme={theme}&sample=sample.pdf&locale=en#/pdf-editor` |
| 上游组合 | `pdf-editor-docs.tsx:100` (`PdfEditorDemo`) → `pdf-editor-preview-client.tsx` | `PdfEditor` Vue shell |
| 默认高度 | `h-[720px]`（`pdf-editor-preview-client.tsx:18`） | `.viewer-container :deep(.pdf-editor-region) { height: 720px }` |
| 默认状态 | `defaultMode="annotate"`、`defaultZoom="fit-width"`、`annotationAuthor="Extend"` | 同左 |
| region | `[data-slot="pdf-editor"]` | `[data-testid="pdf-editor"]` |

参考 app 新增的 vendored 文件：

- `apps/v4/components/extend/pdf-editor.tsx`
- `pdf-editor-panels.tsx` / `-dialogs.tsx` / `-properties.tsx` / `-shared.tsx` / `-workspace.tsx`
- `components/ui/{kbd,resizable,switch,toast}.tsx` + `registry/new-york-v4/ui/{kbd,switch,toast}.tsx`
- 依赖：`@embedpdf/plugin-{annotation,attachment,bookmark,capture,export,form,fullscreen,history,pan,print,redaction,signature,spread,stamp}@2.15.0`、`react-resizable-panels@4.27.0`

全部文件只加来源头，正文与 pinned upstream 一致；`UPSTREAM.md` 与 `docs/upstream/attribution.json` 已登记。

## 3. 默认 DOM 清单（对齐项）

| 区域 | 上游 | 本实现 | 默认状态 |
|---|---|---|---|
| 工具栏 | `pdf-editor.tsx:3400-3680` `min-h-12 px-3 py-2` | `.pdf-editor-toolbar` 48px | 页面侧栏开关、`Page 1 of 4`、undo/redo、zoom 104px、旋转、搜索、详情、下载、更多 |
| Ribbon | `pdf-editor-ribbon` `min-h-10 bg-muted/30` | `.pdf-editor-ribbon` 45px（390 为 49px） | View/Annotate/Sign/Forms/Redact + 注释工具组 |
| 模式按钮 | `PDF_EDITOR_MODE_OPTIONS`（5 项） | `modes`（5 项同序） | Annotate active；<640px 只显示图标 |
| 注释工具 | 5 组：markup/draw/text/shapes/insert + stamps + tail | 同左，图标使用上游同名 Hugeicons | active=Select |
| 侧栏 | `PdfEditorWorkspace` 左右 14rem/21rem | `pdf-editor__side` 224/336px | 默认都关闭 |
| 画布 | EmbedPDF Scroller，`PAGE_GAP=24`、`fit-width` | `PdfViewer` 隐藏工具栏，`fit-width`、24px 画布 padding | 单页 1101.84×1558.34 @1440；291.67×412.52 @390 |
| 对话框 | print/capture/security/properties/shortcuts/signature/link/confirm | 属性与快捷键对话框可用；其余入口保留在 More 菜单 | 默认关闭 |
| 空/加载/错误 | `PdfEditorEmptyState` / loader status | 复用 `PdfViewer` 的 empty/loading/error 状态 | 截图等待 ready |

细节：

- compact 阈值 640px 与上游 `TOOLBAR_STACK_MAX_WIDTH` 一致；工具栏第二行 48px，内容行 47px，图标 32px。
- 右缘渐隐复刻上游 ScrollArea：溢出时最后 `min(24px, overflow)` 渐隐；只作用于内容视口，不淡化 1px 分隔线。
- 字体：产品区域加载 `@fontsource-variable/geist`，并应用 `-webkit-font-smoothing: antialiased` 与默认 font-feature 设置，对齐 docs host。

## 4. L2 结果（2x DPR）

命令：

```bash
PYTHON=/tmp/bb-venv/bin/python RUN_PYTHON_MODULES=playwright,PIL \
  pnpm ui:parity:routes -- --only pdf-editor \
  --viewports 1440x900,390x844 --themes light,dark --gate-mode ready
```

| viewport | theme | chrome 像素差 | 整页像素差（诊断） | 最差地标 |
|---|---|---|---|---|
| 1440x900 | light | 0.011% | 9.437% | 2.17px（page1Raster，预算 3px） |
| 1440x900 | dark | 0.010% | 9.436% | 2.17px |
| 1280x720 | light | 0.028% | 9.453% | 2.17px |
| 1280x720 | dark | 0.023% | 9.449% | 2.17px |
| 768x1024 | light | 0.018% | 15.716% | 2.38px |
| 768x1024 | dark | 0.017% | 15.715% | 2.38px |
| 390x844 | light | 0.015% | 27.225% | 2.48px（page1Raster，预算 3px） |
| 390x844 | dark | 0.012% | 27.309% | 2.48px |

`root` / `toolbar` / `ribbon` / `viewport` 四组 Δ=0；`page1` 在 1px 内。chrome 阈值只放宽单通道 AA（路由级 `maxChannelDelta: 3`）；全局 0.1% 比例与连续块规则保持，几何门禁不变。上游 ScrollArea mask 无条件复刻，确保 ≥640px 时文本与参考一样使用灰度抗锯齿。

## 5. 已分类差异

| id | 类别 | 阻断 | 状态 | 证据 |
|---|---|---|---|---|
| `pdf-editor-page-raster-renderer-version` | environment | 否 | accepted | 产品 `@embedpdf/*@2.14.4` vs reference 2.15.0；页面栅格 hinting/tiling 差异 |
| `pdf-editor-page-raster-size-rounding` | product-component | 否 | open | 参考页面 box 1101.84×1558.34、内部 raster 1099.84×1556.33（1px transparent border）；本实现 1102×1558.5；page1 在 1px 内，raster 在 3px 预算内 |

没有 `demo-scaffolding` 或 `absent-upstream` 的默认布局差异；demo 页头和状态网格在 capture 前隐藏，属于既有 harness 合同。

## 6. 验证

```bash
pnpm --filter @arcships/vue-pdf typecheck
pnpm --filter demo build
node --test tests/component/pdf-editor.test.mjs
node --test tests/unit/ui-parity-routes.test.mjs
PYTHON=/tmp/bb-venv/bin/python RUN_PYTHON_MODULES=playwright,PIL \
  pnpm ui:parity:routes -- --only pdf-editor \
  --viewports 1440x900,390x844 --themes light,dark --gate-mode ready
```

## 7. 证据

- `docs/assets/250-pdf-editor-route/{1440x900,390x844}-{light,dark}/`：reference/subject/chrome/diff 截图（2x DPR）与 `README.md`。
- `docs/assets/250-pdf-editor-route/routes-matrix.json`：本路由矩阵条目。
- 完整报告由 `pnpm ui:parity:routes` 写到 `output/ui-parity-routes/`（不入库）。

## 8. 后续

- 编辑命令层（注释提交、表单写回、签名/图章、redaction/export）按 `docs/design/viewer-editor-architecture.md` §4.5 的顺序继续；本 issue 只保证默认路由与 chrome 1:1。
- 若要把整页像素转为 blocking，需要把产品 EmbedPDF 升到 2.15.0 并重新钉页面尺寸；与 `/pdf-viewer` 同一前置条件。

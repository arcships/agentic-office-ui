# L2 产品路由 parity：demo 路由 vs 上游参考路由（#182 / #199）

> 批次：0.8.1 / issue [#182](https://github.com/arcships/agentic-office-ui/issues/182)（pilot）、[#199](https://github.com/arcships/agentic-office-ui/issues/199)（六项产品差异修复，PDF 路由转 blocking）。
> 上游固定基准：[`extend-hq/ui@70fe70c6`](https://github.com/extend-hq/ui/tree/70fe70c6f1e1eee53954c6923f3d9f583557a57e)（MIT）。
> 架构背景见 [design/viewer-editor-architecture.md](../design/viewer-editor-architecture.md) §11.2 与附录 C。

## 1. 这一层解决什么

L1（`pnpm ui:parity`）比较的是**我们自己拼装的组件格子**：一个 toolbar、一个 sidebar、一个 block。它能证明“组件本身的尺寸/颜色对齐”，但不能证明 `pnpm dev` 打开一个页面时看到的**整块产品区域**和上游一致。L1 为 0 像素仍然可能整页不一致，原因有三类：

1. demo 页面有上游 docs 页面没有的外壳（页面 header、样例选择器、props 面板、状态网格、诊断列表）；
2. 区域尺寸是 demo 自己定的（PDF 页原本 `80vh`，上游 docs 是固定 `560px`）；
3. 多个组件组合后的布局（toolbar 换行、侧栏占位、画布背景、页码位置）不在任何单个格子里。

L2 因此不再由 harness 拼装组件，而是**在同一状态下渲染两个完整路由**，只截取产品区域：

- reference：`tools/extend-reference/route.html`，原样 import 固定 commit 的上游 wrapper（R2）；
- subject：`apps/demo` 的真实 hash 路由（`#/pdf-viewer`）；
- 两侧用同一 fixture 字节、同一主题、同一 viewport、同一缩放与侧栏状态，区域高度固定为上游预览高度。

## 2. 路由矩阵（当前）

| route | reference route / 文件 | subject | 状态 | 归属 |
|---|---|---|---|---|
| `/pdf-viewer` | `/docs/components/pdf-viewer`，`apps/v4/components/pdf-viewer-docs.tsx:207` → `pdf-viewer-preview-client.tsx` | `apps/demo/src/pages/PdfViewerPage.vue` | **blocking**（#199；8 个 case，chrome + landmarks + console 阻断，整页位图仅诊断） | #182 / #199 |
| `/docx-viewer` | `/docs/components/docx-viewer`，`docx-viewer-docs.tsx:42` | `DocxViewerPage.vue` | 待建：R2 需要 `@extend-ai/react-docx@0.15.0`（MIT、公开） | #159 |
| `/xlsx-viewer` | `/docs/components/xlsx-viewer`，`xlsx-viewer-docs.tsx:40` | `apps/demo/src/pages/XlsxViewerPage.vue` | **report-only**（#242；4 个 case × 2 viewport × 2 theme，几何 0px） | #160 / #242 |
| `/xlsx-editor` | `/docs/components/xlsx-editor`，`xlsx-editor-docs.tsx` | `apps/demo/src/pages/XlsxViewerPage.vue`（`editor`） | **report-only**（#242；lean EditorToolbar；1440 几何 0px，390 的 reference 编辑器 surface 溢出卡片，grid/tabs 地标不参与阻断） | #160 / #242 |
| `/pptx-viewer` | `/docs/components/pptx-viewer`，`pptx-viewer-demo.tsx:33` | `PptxViewerPage.vue` | 待建：R2 需要 `@extend-ai/react-pptx@0.5.0`（MIT、公开） | #161 |
| `/pdf-editor` | `/docs/components/pdf-editor`，`pdf-editor-docs.tsx:100` | `apps/demo/src/pages/PdfEditorPage.vue` | **blocking**（#250；8 个 case，chrome 0.010%–0.028%，landmarks 0/1/3px） | #250 |
| `/csv` | `/docs/components/csv-tsv-viewer` | 无页面 | 无对应页面（#178 决策后再建） | #178 |
| `/file-system` | `/docs/components/file-system` | 无页面 | 无对应页面（#179） | #179 |
| `/schema-builder` | `/docs/components/schema-builder` | 无页面 | 无对应页面（#179） | #179 |

为什么先做 `/pdf-viewer`：PDF 是唯一 **0 个 `@extend-ai/*` import** 的 viewer，依赖全部是公开 Apache-2.0 的 EmbedPDF 插件和 MIT 的 shadcn/base-ui 原语，因此可以真正做到“原样 import 上游 wrapper”，而不是先复制一份近似实现。DOCX/XLSX/PPTX 的 R2 需要安装公开的 MIT runtime 包，工作量与内存更大，留给各自 owner issue。

`/pdf-editor`（#250）沿用同一 R2 策略：参考侧原样 import `pdf-editor.tsx` 及 `pdf-editor-{panels,dialogs,properties,shared,workspace}.tsx`，并补装 14 个 editor 专用 `@embedpdf/plugin-*@2.15.0` 与 `react-resizable-panels@4.27.0`。产品侧由 `packages/vue-pdf/src/components/PdfEditor.vue` 组合现有 `PdfViewer` 光栅管线，默认状态与 docs preview 一致：annotate 模式、fit-width、左右面板关闭、720px 高度。

## 3. Product region 定义（可复现）

| 项 | reference | subject |
|---|---|---|
| app | `tools/extend-reference/dist`（`route.html`） | `apps/demo/dist`（`#/pdf-viewer`） |
| URL | `/route.html?route=pdf-viewer&theme={theme}&zoom=1&doc=/fixtures/sample.pdf` | `/?theme={theme}&sample=sample.pdf&zoom=1&locale=en#/pdf-viewer` |
| region selector | `[data-slot="pdf-viewer"]` | `[data-testid="pdf-viewer"]` |
| region 高度 | `560px`（`className="h-[560px]"`，`pdf-viewer-preview-client.tsx:18`） | `560px`（`.viewer-container :deep(.pdf-viewer-region)`；原为 `80vh`） |
| demo 区域标记 | — | `.viewer-container[data-route-region="viewer"][data-testid="pdf-viewer-region"]` |
| 宽度来源 | 复刻 demo 页面盒：`padding 24px` + `max-width 1200px` + 1px 外框 | `.page` 的 `padding 24px` + `max-width 1200px` + `.viewer-container` 1px 外框 |
| ready 信号 | `[data-pdf-viewer-page="1"] img[src^="blob:"]` 且 `naturalWidth > 0` | `[data-testid="pdf-status"][data-state="ready"]` 且存在 `[data-testid="pdf-page-render"]` |
| host 字体 | `--font-sans` = `"Geist Variable"`（`@fontsource-variable/geist`） | 仅 product region 加载同一份 `@fontsource-variable/geist`；页面其余部分仍是 demo 字体 |
| 相位 | region 起点 25px（整数） | 捕获前隐藏 nav/页面脚手架，region 回到 25px；若仍有分数余数，补 page padding 到整数 CSS 像素 |
| fixture | `/fixtures/sample.pdf`（harness 从 `apps/demo/public/samples/sample.pdf` 提供） | `/samples/sample.pdf`（demo 自身静态文件） |

**fixture 同一性**：两侧响应在运行前都会被抓取并计算 sha256，必须同时等于 `routes.json` 里钉住的 `76e533d3…`。任一侧字节不同，整个矩阵记为不可信并以非零退出。

**几何测量**：harness 以 2x DPR 截取**整页**，再按 region 的文档坐标裁成整数设备像素。demo 页文本在不同宽度下可能把 region 留在半 CSS 像素上；捕获前的 prepare 会隐藏脚手架并对齐整数 CSS 像素（§5），整页裁剪则保证两侧设备像素相位一致。region 的文档坐标、地标 box 与样式都会写进报告。

**对比的地标**（`routes.json` → `reference.landmarks` / `subject.landmarks`）：

| landmark | reference | subject | 容差 |
|---|---|---|---|
| `root` | `[data-slot="pdf-viewer"]` | `[data-testid="pdf-viewer"]` | 0px |
| `toolbar` | `[data-slot="pdf-viewer"] > div:first-child` | `[data-testid="pdf-toolbar"]` | 0px |
| `viewport` | `[data-slot="scroll-area-viewport"]` | `.pdf-frame-wrap` | 0px |
| `page1` | `[data-pdf-viewer-page="1"]` | `[data-testid="pdf-page-render"]` | 1px（页面尺寸亚像素取整） |
| `page1Raster` | 页面里的 `<img>` | `[data-testid="pdf-page-image"]` | 2px（栅格取整 + 1px 内边距） |

**chrome-only 对比**：额外隐藏两侧的页面框（`[data-pdf-viewer-page]` / `[data-testid="pdf-page"]`）再截一次，只比较 toolbar、画布背景、滚动条和留白。整页像素差里混着 PDF 栅格差异，chrome 差才是“产品外壳”差异；报告把两者分开。

**明确排除的 demo 脚手架**（`routes.json` → `exclusions`，报告里逐条列出）：

| 侧 | selector | 类别 | 说明 |
|---|---|---|---|
| reference | `[data-slot="code"]` | demo-scaffolding | docs 页的用法代码块 |
| reference | `[data-slot="component-preview"]` | demo-scaffolding | docs 预览卡片；只复刻其盒模型以保证两侧宽度一致 |
| subject | `.nav` | demo-scaffolding | 全局 demo 导航；捕获前隐藏，使 product region 位于与 reference 相同的 `24px + 1px` host 壳内 |
| subject | `[data-testid="pdf-viewer-page"] > h2/.desc/.controls/.policy-panel/.status-grid/.diagnostics` | demo-scaffolding | 页面标题、样例选择、运行时策略面板、状态网格、诊断列表 |
| subject | `[data-route-region="viewer"]` | demo-scaffolding | demo 的 1px 外框；只复刻盒模型 |

## 4. Reference 构建策略（R1/R2/R3）

| 方案 | 内容 | 本 issue 的取舍 |
|---|---|---|
| R1 | 手工裁剪 vendored 组件（现状 `src/vendor/`） | 只能覆盖 L1 组件格子；裁剪版无法证明整页一致，因此不作为 L2 reference |
| **R2（采用）** | 原样 import 上游 wrapper：`src/upstream/` 保存固定 commit 的文件正文（仅前置来源头），`@/` alias 指到该目录，安装固定版本公开依赖（`@embedpdf/*@2.15.0`、`@base-ui/react@1.4.1`、`pdf-lib@1.17.1`、`@hugeicons/*`），`route.html` 作为第二个 Vite entry | 已在纸面上和构建上验证：`vite build` 产出 6348 modules / `route-*.js` 546 kB + `worker-engine-*.js` 709 kB，浏览器里真实加载 PDF、渲染 4 页、toolbar 完整 |
| R3 | 跑固定 commit 的 Next 应用（`pnpm --filter v4 dev`）再截图 | 最真实但 CI 成本最高；R2 已经能给出同样的组件树，暂不引入 |

R2 的两个刻意偏离（都记录在 `tools/extend-reference/src/vendor/NOTICE.md`）：

1. `public/pdfium.wasm` 由 `scripts/copy-pdfium.mjs` 从 `@embedpdf/pdfium@2.15.0` 复制，`lib/pdf-thumbnail-utils.ts` 改指本地 URL；上游从 jsDelivr 拉取同一个文件。这样截图不依赖网络。
2. docs 页面壳（`padding 24px`、`max-width 1200px`、1px 外框）由 `route.css` 复刻，目的是让两侧 region 拿到同一可用宽度；docs 的侧栏/导航/代码块一律不渲染。

已知的环境差异（不是产品差异，报告里单列）：

- 上游 reference 跑 EmbedPDF **2.15.0**，产品当前 pin **2.14.4**（`packages/vue-pdf/package.json`）。页面栅格的抗锯齿/缩放可能因此不同，所以整页像素差不能直接归因于我们的 chrome；#199 因此让 blocking gate 只覆盖 chrome + landmarks + console，整页像素保留为诊断。
- reference 是 React 19 + Tailwind v4，subject 是 Vue 3 + 手写 CSS。两份 reference/subject 的 product region 都加载 `@fontsource-variable/geist`；demo 只在 PDF 页面的 viewer 容器上应用该字体，不重设整个 demo。

## 5. 状态合同

`pnpm dev` 的默认状态（不改查询参数）自 #199 起与上游 viewer 的默认 chrome 一致：侧栏关闭、状态栏不渲染、页面不反色。查询参数只在 harness 传入时生效。

| 参数（demo） | 值 | 作用 |
|---|---|---|
| `theme` | `light` / `dark` | 已有：`readDemoTheme()` 写 `documentElement.dataset.theme` |
| `sample` | `/samples/` 下的文件名 | 初始 fixture（非法值回退到页面默认） |
| `zoom` | `0.5`–`2` | 初始缩放，越界夹取；路由固定 `zoom=1`（上游 docs demo 默认 `0.5`） |
| `locale` | `en` / `zh-CN` | 路由传 `en`，与 reference 的英文 copy 一致；页面默认 `zh-CN` |
| `statusbar` | `on` | 可选状态栏改为 host opt-in；默认不渲染，与上游 viewer 一致 |

**捕获前处理**（`routes.json` → `subject.prepare`，都是 demo scaffolding，不改变产品）：

1. 隐藏 `.nav` 和 `[data-testid="pdf-viewer-page"]` 中除 `.viewer-container` 外的所有直接子元素。demo 页面很长，产品 region 原本落在 844px 视口之外；Chromium 全页截图对视口外内容的 SVG 抗锯齿相位不同，会把 chrome 差伪造成 0.017%。隐藏脚手架后 region 回到 `24px page padding + 1px frame`（viewer top = 25px），与 reference 的 host 完全一致。
2. 若 region 在某个 viewport 仍落在半 CSS 像素上，给 page 的 top padding 补上 `1 - fraction`，使产品区域从整数 CSS 像素开始。

侧栏没有公开 prop；`PdfViewer` 内部的 `showThumbnails` 默认 `false`，因此不需要再点击 toggle。

### `/pdf-editor`

| 项 | reference | subject |
|---|---|---|
| URL | `/route.html?route=pdf-editor&theme={theme}&doc=/fixtures/sample.pdf` | `/?theme={theme}&sample=sample.pdf&locale=en#/pdf-editor` |
| region | `[data-slot="pdf-editor"]` | `[data-testid="pdf-editor"]` |
| region 高度 | `720px`（`pdf-editor-preview-client.tsx:18`） | `720px`（`.viewer-container :deep(.pdf-editor-region)`） |
| 默认状态 | annotate、fit-width、左右面板关闭、无状态栏、英文 | 同左 |
| ready | `[data-slot="pdf-editor"][data-state="ready"]` 且存在 `[data-pdf-editor-page="1"]` | `[data-testid="pdf-editor-state"][data-state="ready"]` 且存在 `[data-testid="pdf-page-render"]` |
| 滚动归一 | prepare 把 `[data-slot="pdf-editor-scroll-area"] [data-slot="scroll-area-viewport"]` 滚到 0 | prepare 把 `.pdf-frame-wrap` 滚到 0 |

地标：

| landmark | reference | subject | 容差 |
|---|---|---|---|
| `root` | `[data-slot="pdf-editor"]` | `[data-testid="pdf-editor"]` | 0px |
| `toolbar` | `[data-slot="pdf-editor-toolbar"]` | `[data-slot="pdf-editor-toolbar"]` | 0px |
| `ribbon` | `[data-slot="pdf-editor-ribbon"]` | `[data-slot="pdf-editor-ribbon"]` | 0px |
| `viewport` | `[data-slot="pdf-editor-scroll-area"]` | `.pdf-frame-wrap` | 0px |
| `page1` | `[data-pdf-editor-page="1"]` | `[data-testid="pdf-page-render"]` | 1px |
| `page1Raster` | `[data-pdf-editor-page="1"] > img` | `[data-testid="pdf-page-image"]` | 3px（参考页面 1px transparent border 使内部 raster 内缩 1px/2px） |

chrome 遮罩：reference `[data-pdf-editor-page]`；subject `[data-testid="pdf-page"], [data-testid="pdf-page-placeholder"]`。

路由级 AA 预算（`routes.json` → `pixelTolerance`）：仅 `maxChannelDelta: 3`。全局 0.1% 像素比例与 2x2 连续块规则不变；只吸收 2x DPR 下同一图标/字体路径的单通道抗锯齿，几何与文本位置仍由 0px/1px/3px 地标门禁。上游 ScrollArea 的 mask 始终存在（即使行不溢出），本实现同样无条件应用，使宽度 ≥640 时也走灰度文本抗锯齿。

## 6. 差异分类与当前结论

分类规则（只有 `product-component` 阻断；`demo-scaffolding` 必须显式排除；`absent-upstream` 不得伪造对照；`environment` 是已接受的渲染器/宿主差异，不阻断）：

| id | 类别 | 阻断 | 状态 | 证据 |
|---|---|---|---|---|
| `sidebar-default-open` | product-component | 是 | fixed | `PdfViewer.vue:121` `showThumbnails = ref(false)` 对齐上游 `pdf-viewer.tsx:2281` |
| `optional-status-bar` | product-component | 是 | fixed | `PdfViewer.vue:93` 默认 `false`；demo `route-capture.ts:44` 改为 `?statusbar=on` opt-in |
| `canvas-background` | product-component | 是 | fixed | `PdfViewer.vue:2013` `color-mix(in oklab, var(--office-muted) 30%, transparent)` 覆盖上游 `bg-muted/30`；实测 `#fcfcfc` / `#0d0d0d` |
| `dark-page-inversion` | product-component | 是 | fixed | `PdfViewer.vue:2037` 暗色默认只保留 softening；inversion 只能由 `--pdf-dark-page-filter` opt-in |
| `page-raster-softening` | product-component | 是 | fixed | `PdfViewer.vue:2021,2089` `blur(0.35px)`（上游 `pdf-viewer.tsx:2645`） |
| `mobile-canvas-padding` | product-component | 是 | fixed | `PdfViewer.vue:2129` 不再覆盖 `.pdf-frame-wrap` 的 24px padding |
| `page-raster-size-rounding` | product-component | 否 | open | page1 尺寸 595.266×841.875 vs 595×841.281；在 1px 地标容差内 |
| `page-raster-renderer-version` | environment | 否 | accepted | `@embedpdf/*` 2.14.4 vs reference 2.15.0；整页栅格（hinting/tiling/取整）不可直接归因于产品 |

**阻断合同**（`routes.json` → `gate`）：`fullPagePixels: false`、`chromePixels/geometry/consoleErrors: true`。即 PDF 路由阻断 chrome-only 像素、landmarks 和 console 错误；整页像素仍写入 `report.json` / 热图作为诊断，但不阻断，因为在不同 EmbedPDF 版本下它不是稳定合同。

#199 后的定量结果（`output/ui-parity-routes/routes-matrix.json`，2x DPR）：

| viewport | theme | status | 整页像素差（诊断） | chrome 像素差 | 最差地标几何差 |
|---|---|---|---|---|---|
| 1440x900 | light | pass-with-diagnostic | 13.584% | **0.000%** | 1.73px |
| 1440x900 | dark | pass-with-diagnostic | 15.205% | **0.000%** | 1.73px |
| 390x844 | light | pass-with-diagnostic | 23.478% | **0.000%** | 1.73px |
| 390x844 | dark | pass-with-diagnostic | 26.017% | **0.000%** | 1.73px |

`root` / `toolbar` / `viewport` 在四个 case 里 Δ=0（0px）；`page1` / `page1Raster` 在 1px / 2px 容差内，最差 1.73px。chrome-only 截图的每个像素与 reference 完全一致（0 diff），因此 chrome gate 可以阻断；整页差全部来自 page raster（embedPDF 版本 + 页面尺寸亚像素取整），已在 `differences` 中分类为 `environment` / 非阻断 `product-component`。

**为什么整页像素不阻断**：在 1440 下整页差 13.6% 主要来自 page raster 的 text hinting 与 0.27×0.59px 的页面尺寸取整；这不是 canvas、toolbar、padding 或反色差异（这些已 0 像素）。要阻断整页，需要把产品 EmbedPDF 升到 2.15.0 并重新钉页面尺寸，属于单独的依赖 issue。

## 7. 运行与产物

```bash
pnpm install                                   # @embedpdf/*@2.15.0、@fontsource-variable/geist 等公开依赖
pnpm ui:parity:routes                          # 构建 reference + demo，跑完整矩阵（PDF 路由 blocking）
pnpm ui:parity:routes -- --only pdf-viewer --viewports 1440x900 --themes light
pnpm ui:parity:routes -- --self-check --only pdf-viewer --viewports 1440x900 --themes light
pnpm ui:parity:routes -- --gate-mode ready      # 只让 gateStatus=blocking 的路由阻断
pnpm ui:parity:routes -- --no-build --out output/ui-parity-routes
```

需要 Python Playwright + Pillow（与 `tests/visual` 相同的环境）：

```bash
PYTHON=/tmp/bb-venv/bin/python RUN_PYTHON_MODULES=playwright,PIL \
  pnpm ui:parity:routes -- --no-build
```

产物（默认 `output/ui-parity-routes/`，不进版本库）：

```
report.html            人读报告：每 case 的 reference/subject/diff/heatmap
report.json            机读报告（与 routes-matrix.json 同内容）
SUMMARY.md             矩阵、地标 delta、分类差异、排除项
routes-matrix.json     route × viewport × theme 矩阵（CI artifact 入口）
cases/<route>/<viewport>/<theme>/
  reference.png subject.png diff.png heatmap.png compare.png
  reference-chrome.png subject-chrome.png diff-chrome.png heatmap-chrome.png
```

退出码：默认 `--gate-mode off`（report-only）恒为 0，但报告会写 `status: fail`；`ready` 只让 `gateStatus: blocking` 的路由失败（当前为 `/pdf-viewer` 与 `/pdf-editor`）；`all` 任何路由失败都失败。fixture 字节不一致直接非零退出，因为此时矩阵不可信。`pass-with-diagnostic` 表示被 gate 的检查全部通过，但有一项未 gate 的诊断检查（PDF 的整页像素）失败。

本 issue 的 pilot 证据（1x 缩略图 + 生成矩阵）在
[`docs/assets/182-route-parity/`](../assets/182-route-parity/)；#199 修复后的证据在
[`docs/assets/199-route-parity/`](../assets/199-route-parity/)：1440x900 与 390x844 的
light/dark reference/subject/diff/heatmap 和 chrome-only 三张，配 `SUMMARY.md` 与
`routes-matrix.json`。需要 2x 原图时重跑上面的命令。

`tools/parity-fixtures/routes.json` 是唯一配置源：

- `apps.{reference,subject}`：两个构建目录与 fixture 前缀；
- `fixtures`：path + sha256 + bytes；
- `routes[]`：URL 模板、ready 选择器、prepare 动作、region/landmark 选择器、chrome mask、排除项、分类差异、`gate` 阻断合同、地标容差；
- `viewports` / `themes` / `thresholds`：与 L1 同义（几何 0px、像素 0.1%、channel delta 2、热区 Top-N）。

## 8. 后续路由与阻断项

1. **PDF 路由已 blocking**（#199）：六个 `product-component` 差异全部 fixed；chrome-only 在 1440/390 × light/dark 均为 0 像素，landmarks 在 0/1/2px 容差内。整页像素保留为诊断，原因见 §6。
2. **DOCX/XLSX/PPTX 复用同一 harness**：只需在 `tools/extend-reference/src/upstream/` 增加对应公开文件、在 `src/routes/` 加一个 route 组件、在 `routes.json` 加一条 route 记录。R2 的主要成本是安装公开 MIT runtime（分别约 67k/…/… 行）与构建内存，不是 harness 改造。三条路由的 region 高度、选择器与状态可以从 §3 的模板直接推导。
3. **PDF editor 已接入 L2**（#250）：`/pdf-editor` 以 blocking 运行 chrome/geometry/console，整页像素保留为诊断，原因与 `/pdf-viewer` 相同。CSV / FileSystem / SchemaBuilder / PPTX presenter 仍不做整页像素对照：CSV 已实现独立 `CsvViewer` 与 `/csv-viewer` 产品演示但 Glide canvas 与 DOM table 不可像素比较（#178 ADR）；FileSystem / SchemaBuilder 已由 #179 实现为可用组件，但上游视觉依赖 `@pierre/trees` / `@pierre/diffs` 的渲染管线，本仓库不引入；差异登记在 [components/file-system.md](../components/file-system.md) 与 [components/schema-builder.md](../components/schema-builder.md)。
4. **CI**：`.github/workflows/ui-parity.yml` 的 `ui-parity-routes` job（PR / nightly / dispatch）现在以 `--gate-mode ready` 运行：`/pdf-viewer` 的 chrome/geometry/console 回归会阻断，其余路由仍 report-only；artifact `output/ui-parity-routes/` 保留 30 天。

## 附录：证据清单

| 证据 | 位置 |
|---|---|
| 上游固定 commit | `tools/parity-fixtures/routes.json` → `referenceCommit`；`/tmp/extend-ui` 本地 checkout |
| reference app 构建 | `pnpm --filter @aou/extend-reference build`；`dist/route.html` + `route-*.js` + `worker-engine-*.js` |
| 上游 wrapper 原样性 | `tools/extend-reference/src/upstream/**` 与 `apps/v4/**` 逐文件 diff（仅来源头） |
| fixture 字节 | `routes.json` → `fixtures.sample-pdf.sha256`，运行时双侧抓取校验 |
| 截图/差异 | `output/ui-parity-routes/cases/**`；已提交的 1x 证据在 `docs/assets/182-route-parity/`（pilot）与 `docs/assets/199-route-parity/`（修复后） |
| 矩阵与分类 | `output/ui-parity-routes/routes-matrix.json` |
| 自检确定性 | `pnpm ui:parity:routes -- --self-check` → 0.000% |
| attribution | `node scripts/ci/verify-attribution.mjs`（87 个 adapted/copied 文件） |

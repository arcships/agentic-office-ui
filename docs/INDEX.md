# 文档索引

## 产品设计

| 文档 | 用途 |
|---|---|
| [product/object-semantics-and-selection.md](product/object-semantics-and-selection.md) | Office 对象语义、识别可信度、四级选择交互与不可见行为选择 |
| [product/object-reference-and-selection-technical-design.md](product/object-reference-and-selection-technical-design.md) | 统一对象引用、格式定位器、命中与解析、Surface API 和技术实施顺序 |

## 设计系统

| 文档 | 用途 |
|---|---|
| [design/office-theme.md](design/office-theme.md) | Office 设计 token、light/dark/system 主题、Geist 字体与 Lucide 图标适配（0.8） |
| [design/ui-refine-genoffice-kubai-plan.md](design/ui-refine-genoffice-kubai-plan.md) | Design System v2 定稿规范：纯控件库边界、0.5px 发丝线、4 类选区、PPTX 放映 HUD、三端缩放契约、Token 映射与 Stage 3 落地手册 |
| [design/vue-package-framework-boundary.md](design/vue-package-framework-boundary.md) | `packages/vue-*` 的 React/ReactDOM 边界：导入、依赖、build external 与 `pnpm vue:purity` 门禁（#311） |
| [design/icon-policy.md](design/icon-policy.md) | 图标策略：`OfficeIcon` 默认 Lucide、Hugeicons viewer-chrome 例外清单、新增图标规则与 `pnpm icons:check` 门禁（#180） |
| [design/extend-parity-harness.md](design/extend-parity-harness.md) | Extend UI 对照 harness：矩阵、阈值、DOM 协议、产物与各 issue 的 delta（#155） |
| [design/extend-tokens.md](design/extend-tokens.md) | `docs/design/extend-tokens.json` 的生成方式、解析规则与 `--office-*` 映射差异（#155） |
| [components/ui-primitives.md](components/ui-primitives.md) | reka-ui primitive 层：Button/Input/Select/Menu/Dialog/Sheet/Tooltip/Tabs/Toast 的 props、键盘/ARIA 与 token 规则（0.8） |
| [components/ui-component-map.md](components/ui-component-map.md) | Extend 上游组件 → 本仓库导出 → parity surface/基线的完整对照表（#165） |
| [components/office-chrome.md](components/office-chrome.md) | 共享 Office chrome：toolbar、page/zoom/search、status、empty/error/loading 状态与 160px document sidebar（#158） |
| [components/docx-ui-stories.md](components/docx-ui-stories.md) | DOCX viewer/editor chrome 的确定性截图 story、390/768/1440 与 inline/overlay 证据（#159） |
| [components/file-components.md](components/file-components.md) | FileUpload / FileThumbnail 的 Extend 对齐合同、像素对照、story 与 DocumentViewerSidebar 集成 seam（#163） |
| [components/document-blocks.md](components/document-blocks.md) | BoundingBoxCitations / LayoutBlocks / SignaturePad / ESignatureFields / DocumentSplits 的 Extend 对齐、232 个像素 case 与 API（#164） |
| [components/csv-viewer.md](components/csv-viewer.md) | `CsvViewer` 的 props/事件/实例方法、解析/搜索/虚拟化合同与可访问性（#178） |
| [components/file-system.md](components/file-system.md) | FileSystem：icons/list/columns/gallery、排序/筛选/搜索、native 树、gallery 与四 viewer host slot（#300） |
| [components/schema-builder.md](components/schema-builder.md) | SchemaBuilder：字段/嵌套编辑、JSON Schema 导入导出契约、校验与只读，上游差异登记（#179） |
| [components/pptx-chrome.md](components/pptx-chrome.md) | PPTX viewer/presenter/sorter 的共享 chrome、sorter/presenter 结构、右键菜单、状态与 390/768/1440 截图证据（#161） |
| [design/pptx-presenter-reference.md](design/pptx-presenter-reference.md) | PPTX 演讲者视图参考规格：五个产品的区域/尺寸/交互对照、备注与计时规则、`office-reference` 验收与实现计划（#183） |
| [design/xlsx-office-chrome-migration.md](design/xlsx-office-chrome-migration.md) | XLSX viewer/authoring 的 toolbar、ribbon、菜单、对话框、状态栏迁移到共享 chrome 的接法与已知差异（#160） |
| [design/xlsx-page-setup-reference.md](design/xlsx-page-setup-reference.md) | XLSX 页面设置参考：Excel 对话框四选项卡、0.8 采用子集、未做项的产品理由与交互验收（#171） |
| [testing/csv-parity-study/README.md](testing/csv-parity-study/README.md) | CSV viewer 原生 Vue grid、204 状态矩阵、spec 与 residual unknowns（#298/#309） |
| [testing/file-system-parity-study/README.md](testing/file-system-parity-study/README.md) | FileSystem 四视图、列表树、columns/gallery、工具栏与状态矩阵（#300） |
| [testing/schema-parity-study/README.md](testing/schema-parity-study/README.md) | SchemaBuilder Form/JSON 表、enum/array、native drag、Vue 原生 JSON 与状态矩阵（#299/#310） |
| [design/csv-viewer-adr.md](design/csv-viewer-adr.md) | CSV 独立 block 的 A/B/C 决策、原生 DOM grid（#309）与参考差异边界 |
| [design/viewer-editor-architecture.md](design/viewer-editor-architecture.md) | PDF/DOCX/XLSX/PPTX/CSV/FileSystem/SchemaBuilder 的上游组件树、包边界、层映射、参考可行性分类与 L1/L2 验收计划（#185） |
| [design/pdf-editor-route-parity-250.md](design/pdf-editor-route-parity-250.md) | `/pdf-editor` 参考/产品路由安装、默认 chrome 清单、四组 L2 指标与已分类环境差异（#250） |
| [design/chart-internals-reference.md](design/chart-internals-reference.md) | OOXML/Excel 图表内部几何、LibreOffice/ONLYOFFICE/ECharts 对照、chart geometry provider 合同与 exact/approximate/provider 边界（#184） |
| [testing/ui-parity-ci.md](testing/ui-parity-ci.md) | `ui-parity` / 样式 guard / axe 门禁：job、阈值、基线审批与最终开关（#165） |
| [testing/ui-parity-routes.md](testing/ui-parity-routes.md) | L2 产品路由 parity：`/pdf-viewer` 与 `/pdf-editor` blocking（#199/#250）、region/landmark 定义、R2 reference 构建、差异分类与 gate 合同 |
| [testing/visual-audit.md](testing/visual-audit.md) | L3 视觉差异审计：vision 盲评、tile/coverage、DOM/组件确认、证据上传与修复后视觉验收（#212） |
| [testing/visual-audit-calibration.md](testing/visual-audit-calibration.md) | L3 校准：PDF 旧 pair 的 text-only vs vision 结果、幻觉/漏报、locale 混淆与生产审计前置条件（#212） |
| [testing/route-references-215.md](testing/route-references-215.md) | DOCX/PPTX/XLSX viewer 的 #215 reference route、fixture、URL、region 与已知组合差异 |
| [testing/office-agent-v2-multimodal-alignment-and-scripts-plan.md](testing/office-agent-v2-multimodal-alignment-and-scripts-plan.md) | Agentic Office UI v2 技术 RFC：CanonicalHandle 同构寻址、双坐标、原生多模态块、音视频生命周期、四类脚本治理与 `C2 × M2 × P2` 基准 |



## 使用者文档

| 文档 | 用途 |
|---|---|
| [guide/getting-started.md](guide/getting-started.md) | 选包、安装、样式、输入和生命周期 |
| [guide/docx.md](guide/docx.md) | DOCX 查看、编辑和 Runtime |
| [guide/xlsx.md](guide/xlsx.md) | XLSX 查看器、控制器和可选功能 |
| [guide/pdf.md](guide/pdf.md) | PDF 来源、属性、事件和 Runtime |
| [guide/pptx.md](guide/pptx.md) | PPTX 纵向浏览、Surface 事件、播放和自定义播放器 |
| [guide/viewer-keyboard.md](guide/viewer-keyboard.md) | DOCX/PDF/PPTX 共享键盘映射、各组件快捷键和焦点环 |
| [guide/reference-selection.md](guide/reference-selection.md) | 四种 Surface 的统一选择模式、确认事件、expose 与宿主状态边界 |
| [guide/surface-migration-guide.md](guide/surface-migration-guide.md) | 接入 0.5.3 最小 Surface 与手势缩放指南 |
| [guide/ui-style-migration.md](guide/ui-style-migration.md) | 从裸 hex/px/阴影/transition 迁移到 `--office-*` token 的步骤、guard 与存量债务（#165） |
| [components/README.md](components/README.md) | 推荐高层组件与基础 UI 组件 |
| [api/README.md](api/README.md) | 组合函数、Runtime 和核心 API 导航 |
| [composables/README.md](composables/README.md) | DOCX、XLSX 和 PPTX 组合函数手册 |
| [custom-components/README.md](custom-components/README.md) | 自定义工具栏、状态区、PPTX Surface 和播放器指南 |
| [api/public-api-contract.md](api/public-api-contract.md) | 精确导出、错误码、弃用和兼容合同 |

## 当前执行入口

> [!IMPORTANT]
> npm 稳定版仍为 `0.5.4`；九个公开包的当前源码候选版本为 `0.6.0`。跨格式引用合同、通用选择状态、基础选择控件、四格式阶段一适配器和统一 Surface 选择事件已经落地；确认后的引用集合、意图界面和 Agent 工作流由宿主负责。

| 文档 | 用途 |
|---|---|
| [architecture-review-and-target-design.md](architecture-review-and-target-design.md) | 目标架构、包边界、状态所有权和兼容约束 |
| [docx-viewer-controlled-surface-and-pagination-fix.md](docx-viewer-controlled-surface-and-pagination-fix.md) | DOCX 受控文档面、分页切片、缩放测量、纸面主题和批注布局修复合同 |
| [docx-floating-images.md](docx-floating-images.md) | DOCX 浮动图片定位基准、层级、旋转占位、绕排与 tight/through 限制 |
| [xlsx-authoring-surface.md](xlsx-authoring-surface.md) | XLSX 图表/批注/超链接/表格/条件格式/验证/冻结窗格的作者入口、导出与撤销合同 |
| [surface-search-and-pdf-selection-design.md](surface-search-and-pdf-selection-design.md) | 四种 Surface 的统一搜索会话、Find Bar、精确定位，以及 PDF glyph 选择与交互优化设计 |
| [pdf-text-layer-issue.md](pdf-text-layer-issue.md) | PDF 透明 text layer 历史复盘，以及 0.6.0 无障碍文本层的恢复边界 |
| [unified-surface-api-design.md](unified-surface-api-design.md) | 统一 Surface API 设计——四个 surface 组件的边界、样式、事件、expose 合同 |
| [file-format-support-plan.md](file-format-support-plan.md) | XLSX、DOCX、PPTX、PDF View 的文件格式支持范围、接入边界和实施顺序 |
| [plan/stabilization-roadmap.md](plan/stabilization-roadmap.md) | 唯一任务顺序、依赖、状态和执行证据来源 |
| [end-to-end-blackbox-test-plan.md](end-to-end-blackbox-test-plan.md) | 用户侧黑盒用例、通过标准和发布暂停条件 |
| [fixture-corpus.md](fixture-corpus.md) | 真实夹具库的 fixture → feature → issue → test 覆盖矩阵（0.8，生成） |
| [upstream-parity-gap-audit.md](upstream-parity-gap-audit.md) | DOCX/XLSX 与官方 Extend UI React 的固定基准、差异和收口状态 |
| [upstream/extend-ui.md](upstream/extend-ui.md) | Extend UI 固定 commit 上游索引、许可证副本与文件级归属状态（0.8，CI 校验） |
| [testing/agent-execution-runbook.md](testing/agent-execution-runbook.md) | 正式构建、浏览器、真实压缩包和证据的执行步骤 |
| [api/public-api-contract.md](api/public-api-contract.md) | 九个公开包的入口、类型、事件、错误、弃用和删除期限 |

## 格式扩展设计

| 文档 | 用途 |
|---|---|
| [pptx-development-guide.md](pptx-development-guide.md) | PPTX 正式开发的目录边界、命令、补丁流程、素材规则和后续扩展入口 |
| [pptx-playback-implementation-design.md](pptx-playback-implementation-design.md) | 当前正式实现入口：总体结构、包边界、对象身份、时间调度、属性轨道、切换和媒体设计 |
| [pptx-playback-api-design.md](pptx-playback-api-design.md) | 第一版公开类型、文档会话、播放控制器和 Vue 组件接口 |
| [pptx-headless-api-design.md](pptx-headless-api-design.md) | 两个最小 composable、`PptxStage`、状态所有权和兼容重构要求 |
| [pptx-playback-compatibility-and-acceptance.md](pptx-playback-compatibility-and-acceptance.md) | 严格、近似、静态和无法解析的范围，以及素材、误差、浏览器和发布门槛 |
| [pptx-playback-acceptance-results.md](pptx-playback-acceptance-results.md) | 三浏览器、性能、内存、资源释放和工作区外压缩包消费的正式结果 |
| [pptx-playback-roadmap.md](pptx-playback-roadmap.md) | 已执行的正式开发顺序、每阶段任务和通过条件 |
| [pptx-playback-exploration-design.md](pptx-playback-exploration-design.md) | 已完成的三段播放探索及代码验证记录，作为正式设计的证据 |
| [pptx-preview-playback-design.md](pptx-preview-playback-design.md) | 静态预览底座、早期选型和历史播放判断；冲突内容以正式实现设计为准 |

## 发布资料

| 文档 | 用途 |
|---|---|
| [../RELEASE_NOTES.md](../RELEASE_NOTES.md) | `0.5.4` 至 `0.2.0` 发布记录 |
| [migration-0.3.md](migration-0.3.md) | 从 `0.2.0` 升级到 `0.3.0` 并接入 PPTX |
| [migration-0.2.md](migration-0.2.md) | 从 `0.1.x` 升级到 `0.2.0` 的代码与资源迁移 |
| [plan/release-checklist.md](plan/release-checklist.md) | 0.8 起唯一发布 checklist：UI 变更必须附 ui-parity / a11y / style guard 结果（#165） |
| [testing/compatibility-matrix.md](testing/compatibility-matrix.md) | Node、Vue、Vite、TypeScript 和三种浏览器的声明与待验证矩阵 |

## 当前包状态

以下状态更新于 2026-07-14。九个公开包当前源码候选版本统一为 `0.6.0`，尚未替代 npm 稳定版 `0.5.4`。

| 包 | 当前能力 | 源码状态 |
|---|---|---|
| `@arcships/office-interaction` | 提供跨格式引用、确认/取消事件、运行时校验、稳定序列化、候选导航、键盘解释器、几何与临时选择 reducer | `0.6.0` 候选 |
| `@arcships/docx-core` | 提供模型、布局、编辑命令、实例 Runtime、DOCX 基础引用适配，以及公开 Worker/WASM 入口 | `0.6.0` 候选 |
| `@arcships/vue-docx` | 提供 `DocxViewer`、`DocxEditor`、组合函数和公开样式入口 | `0.6.0` 候选 |
| `@arcships/xlsx-core` | 提供工作簿、公式、图表/图片数据、基础引用适配、实例 Runtime，以及公开 Worker/WASM 入口 | `0.6.0` 候选 |
| `@arcships/vue-xlsx` | 提供 `XlsxViewer`、控制器、公开样式，以及按需图表/地图/WebGL 入口 | `0.6.0` 候选 |
| `@arcships/vue-pdf` | 提供 PDF 查看、翻页、缩放、旋转、缩略图、搜索、glyph 文字选择和基础引用适配 | `0.6.0` 候选 |
| `@arcships/vue-ui` | 提供对象轮廓与区域框选择原语，以及上传、签名、缩略图、Find Bar 和版面等通用组件 | `0.6.0` 候选 |
| `@arcships/pptx-core` | 提供 PPTX 列表/单页预览、对象身份与基础引用适配、播放模型、文档会话和浏览器控制器 | `0.6.0` 候选 |
| `@arcships/vue-pptx` | 提供纵向 `PptxViewer`、`PptxStage` Surface 事件、最小组合接口和公开样式 | `0.6.0` 候选 |

`@arcships/office-runtime` 仍是私有工作区包，不属于公开安装清单。

当前发布流程从同一提交生成九个真实压缩包。所有公开包都会在工作区外安装并验证公开入口；PPTX 压缩包还会用浏览器实际打开文件和执行第一次单击动画。

## 测试与发布资料

| 文档 | 用途 |
|---|---|
| [testing/performance-baseline.md](testing/performance-baseline.md) | 已批准的性能环境、数值和比较规则 |
| [testing/docx-edit-history-performance.md](testing/docx-edit-history-performance.md) | DOCX 编辑写时复制、图片字节共享和历史字节估算的基准与验证记录（issue #37） |
| [testing/product-visual-matrix.md](testing/product-visual-matrix.md) | 产品路由 × 视口 × 主题 × 缩放视觉矩阵、基线与 #13–#70 观测结论（#74） |
| [visual-acceptance-handoff.md](visual-acceptance-handoff.md) | 历史视觉口径和专项补充，不替代当前黑盒方案 |
| [shadcn-components-browser-acceptance.md](shadcn-components-browser-acceptance.md) | 通用组件的专项浏览器检查 |
| [component-browser-verification-plan.md](component-browser-verification-plan.md) | 组件浏览器验证补充计划 |

## 历史迁移资料

> [!WARNING]
> 本节文件保存 2026-07-06 至 2026-07-07 的迁移分析。文件中的“当前状态”、`done`、`pending`、旧目录、旧截图和旧行数都只代表当时情况，不能覆盖本页“当前执行入口”中的文档。

| 文档 | 历史用途 |
|---|---|
| [upstream-xlsx-feature-alignment.md](upstream-xlsx-feature-alignment.md) | XLSX 上游功能清单与最初迁移方案 |
| [xlsx-migration-architecture.md](xlsx-migration-architecture.md) | XLSX 模块化迁移设计 |
| [upstream-docx-feature-alignment.md](upstream-docx-feature-alignment.md) | DOCX 上游功能清单与最初迁移方案 |
| [docx-migration-architecture.md](docx-migration-architecture.md) | DOCX 模块化迁移设计 |
| [docx-editor-helpers-split-plan.md](docx-editor-helpers-split-plan.md) | 旧编辑器辅助代码拆分计划 |
| [plan/README.md](plan/README.md) | 2026-07-07 的历史迁移任务表 |
| [plan/analysis/migration-split.md](plan/analysis/migration-split.md) | 历史任务拆分分析 |
| [plan/tasks/](plan/tasks/) | 历史任务文件 |
| [plan/reviews/](plan/reviews/) | 历史局部审查记录 |
| [plan/backlog.md](plan/backlog.md) | 非阻断历史记录 |

## 代码范围

```text
packages/office-interaction/ 跨格式对象引用、选择事件与纯函数
packages/docx-core/      DOCX 核心与 Runtime
packages/vue-docx/       DOCX Vue 组件
packages/xlsx-core/      XLSX 核心与 Runtime
packages/vue-xlsx/       XLSX Vue 组件与按需渲染
packages/vue-pdf/        PDF Vue 组件
packages/vue-ui/         通用 Vue 组件
packages/pptx-core/      PPTX 模型、静态预览和正式播放核心
packages/vue-pptx/       PPTX Vue 浏览与演示组件
apps/demo/               正式黑盒消费页
tests/                   单元、组件、黑盒和外部消费测试
scripts/ci/              固定检查入口和证据编排
```

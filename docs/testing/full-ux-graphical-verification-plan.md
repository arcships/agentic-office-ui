# 全量图形化体验与用户操作验证方案（含覆盖完整性评估）

> **文档状态**：可执行验证蓝图（2026-12-26）  
> **适用范围**：全部 9 个公开包、`apps/demo` 全部 26 个路由（含 Bare 与 `?demo=1` 双模式）、`apps/pptx-playback-lab`、68 份真实物料及独立外部消费沙盒  
> **关联文档**：[端到端与黑盒验收测试方案](../end-to-end-blackbox-test-plan.md)、[公开 API 合同](../api/public-api-contract.md)、[组件浏览器验证计划](../component-browser-verification-plan.md)、[文档索引](../INDEX.md)

> [!IMPORTANT]
> **执行纪律：先体验评价，修复不要现在做；当前仅冻结方案，暂不开始执行。**  
> 本轮严格只做真实图形化体验、全程录屏截屏、遥测采集与深度评价，过程中禁止修改任何库源码或 `apps/demo` 代码。所有发现的缺陷均按原貌记录证据，待整轮报告交付后再由用户决定是否进入独立的修复与二次回归阶段。

---

## 1. 目标、原则与“禁止短操作”约束

### 1.1 验证目标

本方案用于对当前代码库中全部公开包的**实际图形化渲染体验**、**真实用户交互手感**与**不同接入层级的使用方式**进行 100% 完整度的长链路实操验证与主观/客观综合评价：

- **终端用户视角**：阅读、滚动、搜索、批注、编辑、撤销重做、拖拽缩放、导入导出、加密解锁、错误恢复、暗黑主题、多端适配与中文输入。
- **Agent 人机协作视角**：四格式 `content` / `object` / `region` 引用选择、区域截图与标注、L1 Agent 提案审阅（Review / Immediate）、差异预览、拒绝回滚与字节级无损往返重载。
- **宿主开发者接入视角**：高层开箱查看器（`*Viewer`）、完整编辑器（`*Editor`）、无外壳最小画布（`*Surface` / `PptxStage`）、无头组合接口（`usePptxDocument` + `usePptxPlayback`）、统一工作台（`AgentWorkspace`）、独立业务块/原语/共享 Chrome，以及外部项目通过真实 `npm pack` `.tgz` 包消费公开 `exports`。

### 1.2 运行基线

| 服务 | 启动命令 | 端口 | 说明 |
|---|---|---|---|
| `apps/demo` 正式构建预览 | `pnpm --filter demo preview --host 127.0.0.1 --port 4173` | `4173` | **禁止**仅用 `vite dev` 替代正式构建验证，必须真实检验打包后的 Worker、WASM、CSS Token、异步分包与资源路径 |
| `apps/pptx-playback-lab` | `pnpm dev:pptx-lab`（或构建后 preview） | `5010` | Ch10 专用：底层 PPTX 时序树、变速播放、触发器与 XML 对照探索台 |
| 外部消费者临时沙盒 | 置于 `output/` 或系统临时目录（真实安装 9 个 `.tgz`） | 动态本地端口 | Ch11 专用：不修改仓库业务源码，补齐现有 `apps/demo` 未暴露的 7 项公开能力并验证真实包边界 |

本机已核实就绪环境：Playwright Chromium（`chromium-1255`）、`ffmpeg 9.1`、Node.js、pnpm、Python 3.14；全部 11 个 `packages/*` 与 `apps/demo/dist` 已有构建产物。

### 1.3 反短操作铁律（严禁走过场）

1. **禁止“打开 → 截一张图 → 切走”的浅层脚本**：每个章节必须是连贯、完整的业务操作旅程，单章录屏时长 **1–3 分钟以上**，覆盖加载、观察、深度交互、异常恢复、导出/重载等全生命周期。
2. **拟人化真实图形输入**：
   - 鼠标移动采用多步平滑插值（`page.mouse.move(x, y, { steps: 12..30 })`），严禁瞬移。
   - 文字选择、区域框选、表格列宽调整、图片/幻灯片元素拖拽与缩放手柄，全部使用真实 `mouse.down → move(steps) → up` 指针序列。
   - 文本录入采用逐字/短语输入（含中英文混排与标点），观察真实光标与换行。
   - 长文档/大表滚动采用渐进滚轮（`mouse.wheel` 分段连续触发），确保录屏中能真实评估滚动帧率、懒加载与虚拟化闪烁情况。
   - 关键状态切换、弹窗打开、动画/过渡触发、撤销/重做前后均保留 **`600ms–1500ms`** 视觉停留，让回看视频的人眼清晰辨认变化过程。
3. **非侵入式可视化交互指示层（仅录制上下文注入）**：
   - 在 Playwright 录制上下文中注入纯 `pointer-events: none` 浮层，实时绘制**虚拟鼠标光标、左键/右键点击涟漪、按住拖拽轨迹以及底部按键/动作提示条**，不修改任何业务 DOM 命中、样式计算与布局测量。
4. **“看画面”做真实评价，而非只看脚本退出码**：
   - 录制完成后，必须通过多模态能力逐章审看转码后的 `.mp4` 视频片段、FFmpeg 关键帧拼图（Contact Sheet）与节点高清截图，结合 `console.json` / `page-errors.json` / `network.json` / `timeline.json` 遥测数据，输出可溯源的体验评价与缺陷清单。

### 1.4 阶段纪律：纯体验评价，暂不做任何修复

1. **严禁中途修代码**：整个验证轮次严格只做真实图形化体验、全程录屏截屏、遥测采集与深度评价，**禁止**在过程中修改仓库任何库源码或 `apps/demo` 代码进行中途修复，以保留当前版本 100% 真实的渲染与交互现状。
2. **问题先如实记录、后独立排期**：发现的任何 P0/P1/P2/P3 缺陷一律如实留存视频时间戳、截图与 Console/Network 证据并写入 `report.md`；待整轮体验评估交付后，再由用户决策是否进入独立的修复与二次回归阶段。
3. **零仓库污染隔离**：如执行 Ch11 外部消费沙盒，沙盒仅置于 `.gitignore` 忽略的 `output/` 或系统临时目录，不触碰仓库既有源码。
4. **当前状态为待命**：本文档更新完成后暂不开始执行，保持待命，等待明确启动指令再开始实测。

---

## 2. 仓库资产、物料与录制基线清单

### 2.1 包清单

| 类型 | 包名 | 公开导出子路径（`package.json#exports`） |
|---|---|---|
| 公开包（9） | `@arcships/office-interaction` | `.`、`./package.json` |
| 公开包 | `@arcships/docx-core` | `.`、`./core`、`./agent`、`./runtime`、`./wasm-url`、`./assets/docx_wasm_bg.wasm`、`./worker`、`./export-worker`、`./package.json` |
| 公开包 | `@arcships/xlsx-core` | `.`、`./core`、`./agent`、`./runtime`、`./wasm-url`、`./assets/duke_sheets_wasm_bg.wasm`、`./worker`、`./package.json` |
| 公开包 | `@arcships/pptx-core` | `.`、`./browser`、`./editor`、`./package.json` |
| 公开包 | `@arcships/vue-docx` | `.`、`./style.css` |
| 公开包 | `@arcships/vue-xlsx` | `.`、`./chart`、`./map`、`./webgl`、`./style.css` |
| 公开包 | `@arcships/vue-pptx` | `.`、`./style.css` |
| 公开包 | `@arcships/vue-pdf` | `.`、`./assets/pdfium.wasm`、`./style.css` |
| 公开包 | `@arcships/vue-ui` | `.`、`./style.css`、`./tokens.css`、`./theme.css` |
| 私有内部包（2） | `@arcships/duke-sheets-wasm` | 内部构建资产（patched duke-sheets 0.1.24，已私有打入 `@arcships/xlsx-core`） |
| 私有内部包 | `@arcships/office-runtime` | 工作区内部共享运行时（**不得**出现在公开 `.d.ts` 或外部消费中） |

### 2.2 交互路由清单（26 个 Demo 路由 + 1 个 Lab 应用）

来源：`apps/demo/src/main.ts` 与 `apps/demo/src/lib/host-layout.ts`。

- **导览与统一工作台（2）**：`/`、`/agent-workspace`
- **DOCX（4）**：`/docx-surface`、`/docx-viewer`、`/docx-editor`、`/docx-parity`
- **XLSX & CSV（4）**：`/xlsx-surface`、`/xlsx-viewer`、`/xlsx-editor`、`/csv-viewer`（Bare 默认 / `?demo=1` 完整宿主模式）
- **PPTX（4）**：`/pptx-surface`、`/pptx-viewer`、`/pptx-editor`、`/pptx-headless`
- **PDF（3）**：`/pdf-surface`、`/pdf-viewer`、`/pdf-editor`
- **通用业务块与设计系统（6）**：`/components`、`/file-components`、`/file-system`（Bare 默认 / `?demo=1` 完整模式 + `FileSystemPreviewHost`）、`/schema-builder`（Bare 默认 / `?demo=1` 完整模式）、`/primitives`、`/chrome`
- **运行时与可靠性（3）**：`/runtime-limits`、`/runtime-worker`、`/runtime-isolation`
- **独立探索应用（1）**：`apps/pptx-playback-lab`（端口 `5010`）

> **模式提示**：依据 `apps/demo/src/lib/host-layout.ts`，`/csv-viewer`、`/file-system`、`/schema-builder` 默认隐藏演示页外壳（Bare 模式）；只有显式附加 `?demo=1` 才会展示完整宿主控件（如主题/语言/高度切换、`CsvViewer` 三态卡片、`FileSystemPreviewHost` 四格式预览说明、导入/导出状态栏等）。本方案强制对这三个路由**同时实测 Bare 与 `?demo=1` 双模式**。

### 2.3 真实物料清单（共 68 份，不含 `manifest.json`）

| 来源目录 | 数量 | 文件清单 |
|---|---:|---|
| `apps/demo/public/samples/` — DOCX | 13 | `demo.docx`、`legal-contract.docx`、`invoice-table.docx`、`report-with-image.docx`、`chinese-mixed.docx`、`review-comments.docx`、`review-threads.docx`、`table-structures.docx`、`sections-columns.docx`、`page-sizes.docx`、`docx-fields-controls.docx`、`docx-embedded-objects.docx`、`corrupted.docx` |
| `apps/demo/public/samples/` — XLSX/XLSM | 11 | `financial-model.xlsx`、`sales-table.xlsx`、`sales-table-validated.xlsx`、`charts-images.xlsx`、`xlsx-chart-families.xlsx`、`xlsx-negative-databar-icons.xlsx`、`xlsx-protected-1904.xlsx`、`xlsx-macros.xlsm`、`large-grid.xlsx`、`xlsx-large-scale.xlsx`、`corrupted.xlsx` |
| `apps/demo/public/samples/` — PPTX | 1 | `deck-structure.pptx` |
| `apps/demo/public/samples/` — PDF | 9 | `sample.pdf`、`cjk-report.pdf`、`rotated-pages.pdf`、`scanned-invoice.pdf`、`large-contract.pdf`、`pdf-1000-pages.pdf`、`pdf-acroform-annotations.pdf`、`encrypted.pdf`（密码 `arcships`）、`corrupted.pdf` |
| `apps/demo/public/samples/` — 图像与 OCR JSON | 4 | `invoice.png`、`contract-page.png`、`ocr-layout.json`、`field-citations.json` |
| `test-data/corpus/` & `test-data/csv/` | 9 | `docx-comments.docx`、`docx-merged-table.docx`、`docx-svg-pictures.docx`、`docx-two-columns.docx`、`xlsx-conditional-formats.xlsx`、`xlsx-indexed-colors.xlsx`、`xlsx-indexed-custom-palette.xlsx`、`xlsx-pivot-slicers.xlsx`、`sales-pipeline.csv` |
| `tests/fixtures/docx/opendocument/` | 3 | `sample-html-features.odt`、`sample-html-features.fodt`、`frames-and-fields.fodt` |
| `tests/fixtures/pptx/` & `playback/` | 18 | `playback-controlled.pptx`、`chart-series.pptx`、`entrance-exit-fade.pptx`、`hidden-and-internal-link.pptx`、`media-audio-video.pptx`、`media-bookmark.pptx`、`morph-explicit-name.pptx`、`motion-straight.pptx`、`overlap-same-property.pptx`、`table-cells.pptx`、`text-by-paragraph.pptx`、`text-by-word.pptx`、`timing-click-with-after.pptx`、`timing-delay-repeat-reverse.pptx`、`transition-cut-fade-push-wipe.pptx`、`transition-sound.pptx`、`trigger-shape-click.pptx`、`wipe-scale-rotate.pptx` |

### 2.4 录制与产物目录规范

全部运行产物写入已加入 `.gitignore` 的 `output/ux-verification/<run-id>/`，不污染仓库工作区：

```text
output/ux-verification/<run-id>/
├── videos/
│   ├── ch01_home_responsive_dark.mp4
│   ├── ch02_docx_full_journey.mp4
│   ├── ch03_xlsx_csv_full_journey.mp4
│   ├── ch04_pptx_full_journey.mp4
│   ├── ch05_pdf_full_journey.mp4
│   ├── ch06_agent_workspace_e2e.mp4
│   ├── ch07_blocks_fs_schema.mp4
│   ├── ch08_primitives_chrome_cross_ux.mp4
│   ├── ch09_runtime_race_security.mp4
│   ├── ch10_pptx_playback_lab.mp4
│   └── ch11_external_consumer_and_gaps.mp4
├── screenshots/
│   ├── ch01/ ... ch11/                    # 001_step_name.png（预计 220–320+ 张）
│   └── contact-sheets/                    # 每章关键帧总览拼图（FFmpeg tile）
├── telemetry/
│   └── ch01/ ... ch11/                    # console.json / page-errors.json / network.json / timeline.json
└── report.md                              # 综合体验评估与 P0–P3 缺陷报告
```

---

## 3. 十一大长链路图形化操作章节详细方案（Ch01–Ch11）

### Ch01｜全局导览、主题切换与四档响应式基线

- **覆盖路由与包**：`/`（`HomePage.vue`）、全局导航栏 `App.vue`、全局主题变量与 `Geist` 字体加载
- **必测物料**：无外部文件（路由与状态基线）
- **长链路操作步骤**：
  1. 以 Desktop `1440×900` 打开 `/#/`，平滑扫过每张功能卡片验证 hover 阴影反馈与文案清晰度。
  2. 点击展开“开发状态与接口对照”折叠表，滚动浏览表格内容与状态标签（留意状态表述是否与实现一致），再收起。
  3. 通过顶部导航依次真实点击跳转 4–5 个代表路由，验证 `router-link-active` 高亮与页面切换速度；连续执行浏览器后退/前进，确认 hash 路由与滚动状态正常。
  4. 附加 `?theme=dark` 重载首屏，检查是否存在白屏闪烁（FOUC）、暗色对比度与导航栏毛玻璃背景。
  5. 依次切换至 Laptop `1280×720`、Tablet `768×1024`、Mobile `390×844` 三档视口，测量 `document.documentElement.scrollWidth <= window.innerWidth`，核查导航换行、卡片列数重排与触控点击面积。
- **关键截图锚点**：`001_home_light_1440`、`002_api_map_expanded`、`003_home_dark_1440`、`004_home_1280`、`005_home_768`、`006_home_390`。
- **视觉检查要点**：无页面级横向溢出、无字体缺失、无 `READY/implemented` 夸大表述、暗黑模式无刺眼白块或低对比度文字。

---

### Ch02｜DOCX 阅读、编辑、分页一致性、ODF 只读与引用标注全链路

- **覆盖路由与包**：`/docx-viewer`、`/docx-editor`、`/docx-surface`、`/docx-parity`（`@arcships/vue-docx`、`@arcships/docx-core`、`@arcships/office-interaction`、`@arcships/vue-ui`）
- **必测物料**：`apps/demo/public/samples/` 全部 13 份 DOCX + `test-data/corpus/docx-*.docx` 4 份（评论/合并表/SVG 图片/双栏）+ `tests/fixtures/docx/opendocument/` 3 份（`.odt` / `.fodt`）+ `invoice.png`（供编辑器插图）
- **长链路操作步骤**：
  - **`/docx-viewer`**：
    1. 依次加载并长距离渐进滚动全部有效 DOCX 样本：`demo.docx`、`legal-contract.docx`、`invoice-table.docx`、`report-with-image.docx`、`chinese-mixed.docx`、`review-comments.docx`、`review-threads.docx`、`table-structures.docx`、`sections-columns.docx`、`page-sizes.docx`（逐页核验 A4 纵向、A4 横向、Letter 混排及页眉页脚）、`docx-fields-controls.docx`、`docx-embedded-objects.docx`。
    2. 额外通过文件选择上传 `test-data/corpus/` 下 `docx-comments.docx`、`docx-merged-table.docx`、`docx-svg-pictures.docx`、`docx-two-columns.docx`。
    3. 上传 OpenDocument 文件 `sample-html-features.odt`、`sample-html-features.fodt`、`frames-and-fields.fodt`，核查 `docx-view-only-reason` 只读提示与下载按钮禁用态。
    4. 切换 `viewMode`：`continuous`（连续）→ `single`（单页）→ `spread`（双页对开）；验证缩略图面板跳页、缩放、动态 Props 面板开关（`showToolbar`/`showUpload`/`showDownload`/`defaultThumbnailsOpen`/`isDark`/`defaultZoom`）。
    5. 切换修订显示（`inline` / `balloons` / `none`）与批注显隐，展开运行配置面板核查 `docx-source-graph`（`preserved_only` vs `approximate_rendering` 部件字节范围）。
    6. 加载 `corrupted.docx` 验证明确报错与无旧内容残留，随后切回 `demo.docx` 验证免刷新恢复。
  - **`/docx-editor`**：
    1. 真实点击正文段落并插入中英文混排文本（观察光标跟随与不跳段）。
    2. 鼠标按住拖选短语，依次应用粗体、斜体、下划线、文字颜色、标题级别（H1/H2/H3）、对齐方式、项目符号/编号列表、行距与段落边框。
    3. 执行查找与替换（单处替换 + 全部替换），确认撤销一次回滚整批。
    4. 点击工具栏插入表格，逐格输入内容，拖拽选中多格矩形选区并应用格式/清空，拖拽列边界调整列宽，拖拽表格移动手柄（`data-docx-table-move-handle`）观察幽灵框与浮动落点。
    5. 通过工具栏上传 `invoice.png` 插入图片，拖拽位移、拖动缩放手柄调整尺寸、切换文字环绕，右键图片依次执行图层顺序（置顶/上移/下移/置底）。
    6. 切换分节分栏（1/2/3 栏）并打开 `DocxPageSetupDialog` 修改纸张/方向/页边距；体验 `DocxStylePreviewPopover` 样式预览、表单域弹窗（`DocxFormFieldDialog`）、链接悬浮卡片（`DocxLinkHoverCard`）与书签跳转。
    7. 加载 `review-threads.docx` 操作批注线程（新建/回复/解决/删除），切换修订显示（`inline`/`balloons`/`none`）并逐条或全部接受/拒绝修订。
    8. 尝试节点拖拽重排与富文本复制粘贴；勾选只读开关确认工具栏与键盘输入被拦截；执行多步 Undo/Redo。
    9. 导出 DOCX 字节校验，新建空白文档并重新导入导出文件确认内容与格式保留。
  - **`/docx-surface`**：
    1. 加载样本，切换 `selectionMode="content"` 真实拖选文字确认引用，检查 `referenceConfirm` JSON。
    2. 切换 `selectionMode="object"` 悬停候选轮廓并确认对象/页面引用。
    3. 切换 `selectionMode="region"` 在页面上拖拽框选区域 → 选择 `2x` 倍率点击 `captureRegion` 截图 → 在 `OfficeRegionAnnotator` 中真实绘制箭头、矩形、高亮与文字标注，查看标注 JSON 往返 → 点击“重新定位”与“模拟文件更新并解析”验证 `referenceResolve`。
  - **`/docx-parity`**：依次对比 5 份典型 DOCX（`legal-contract`、`invoice-table`、`report-with-image`、`chinese-mixed`、`page-sizes`）左右 Viewer 与只读 Editor 的分页、页眉页脚、图片表格与结构差异 JSON。
- **关键截图锚点**：每份特殊版面 DOCX（A4/横向/Letter 混排、SVG、双栏、嵌套合并表、批注线程、嵌入式对象/公式）、ODF 只读横幅、`spread` 双页视图、源文档图、表格矩形选区与移动幽灵框、图片图层调整、区域 2x 截图与标注完成态、Parity 对比图。
- **视觉检查要点**：中文/西文回退字体与行高自然度、跨页段落/表格断页、页眉页脚完整性、浮动图片与表格不重叠遮挡、编辑前后光标不跳动、批注卡片不重叠溢出。

---

### Ch03｜XLSX 电子表格、Ribbon 编写全家桶、图表条件格式、Surface 与 CSV 全链路

- **覆盖路由与包**：`/xlsx-viewer`、`/xlsx-editor`、`/xlsx-surface`、`/csv-viewer`（`@arcships/vue-xlsx`、`@arcships/xlsx-core`、`@arcships/vue-ui`）
- **必测物料**：`apps/demo/public/samples/` 全部 11 份 XLSX/XLSM + `test-data/corpus/` 4 份 XLSX（条件格式/索引色/自定义调色板/透视表与切片器）+ `test-data/csv/sales-pipeline.csv`
- **长链路操作步骤**：
  - **`/xlsx-viewer` 与 `/xlsx-editor`（Ribbon 完整形态）**：
    1. 加载 `financial-model.xlsx`：逐个切换 Sheet 标签、重命名/隐藏显示/拖拽排序；单击、拖拽选区、`Shift` 扩展、整行整列选中；双击单元格输入数字与公式 `=SUM(A1:A3)+B2`，重点录制公式栏**彩色引用高亮**与网格同色框同步追踪；分别演练 `Enter` 提交、`Escape` 取消、`Tab` 提交右移；操作多格选区 `Enter` 批量填充；使用名称框（Defined Names）下拉与跨表跳转。
    2. 加载 `sales-table.xlsx` 与 `sales-table-validated.xlsx`：冻结窗格纵横长距离滚动、AutoFilter 下拉筛选/排序/清除、数据验证输入合法与非法值拦截、查找与替换（`replaceInSheet`）。
    3. 加载 `charts-images.xlsx`、`xlsx-chart-families.xlsx`（柱/折/饼/散点/雷达/面积/单双轴组合/3D 回退）、`xlsx-negative-databar-icons.xlsx`（负值数据条/图标集）、`xlsx-protected-1904.xlsx`（保护表与 1904 日期）、`xlsx-macros.xlsm`（宏文件安全打开）。
    4. 上传 `test-data/corpus/` 下 `xlsx-pivot-slicers.xlsx`（透视表与切片器）、`xlsx-indexed-colors.xlsx`、`xlsx-indexed-custom-palette.xlsx`、`xlsx-conditional-formats.xlsx`。
    5. 在 `/xlsx-editor` 依次打开 `XlsxAuthoringDialog` 全部编写入口：插入图表并更改图表类型、添加批注、插入超链接、创建表格、添加/编辑/删除条件格式规则、设置数据验证、切换冻结窗格。
    6. 点击图表/系列验证 `XlsxRangeHighlightLayer` 源数据高亮联动；对图表/图片/形状执行 `Ctrl+C` / `Ctrl+X` / `Ctrl+V` / `Ctrl+D` 绘图剪贴板跨 Sheet 粘贴与移动。
    7. 执行单元格剪切（`cutSelection` 观察虚线 marquee 与 `Escape` 取消）与**选择性粘贴完整模式**（依次实测仅值 `pasteValues`、仅格式 `pasteFormats`、转置粘贴 `pasteTranspose`）、`F2` 进入编辑、`Del` 清空内容；核查 `XlsxStatusBar` 选择汇总（Count/Numeric/Sum/Avg/Min/Max/`Filtered`）。
    8. **高阶单元格专项（已下发 `ux-xlsx` 同步实操）**：
       - **填充柄拖拽自动填充（`grid-fill-handle.ts`）**：选中数字/序列/公式单元格，真实按住选区右下角 `7×7px` 填充柄向下与向右拖拽自动填充，核验填充结果与撤销。
       - **三种合并 + 取消合并**：依次实测 `mergeAndCenter`（合并并居中）、`mergeAcross`（跨越合并）、`mergeCells`（合并单元格）与 `unmerge`（取消合并）。
       - **自定义数字格式对话框（`XlsxNumberFormatSection.vue`）与名称管理器（`XlsxNameManagerSection.vue`）**：通过右键/Ribbon 打开数字格式（切换货币/百分比/日期/自定义格式串、小数位、千分位并查看实时预览）及名称管理器（新建/管理定义名称并在公式中引用）。
       - **完整 Ribbon 单元格样式链（`XlsxEditorRibbon.vue`）**：字体族、字号、B/I/U/S、文字色、背景填充与无填充（`xlsx-ribbon-no-fill`）、自动换行（`xlsx-ribbon-wrap-text`）、水平/垂直对齐及更多对齐菜单（`xlsx-ribbon-more-alignment`）、边框预设与边框颜色。
       - **行列结构增删与尺寸拖拽（`XlsxContextMenu.vue` / `XlsxHeaderMenu.vue`）**：右键执行上/下插行、删行、左/右插列、删列、清除内容；真实鼠标拖拽行高/列宽边界调整尺寸（含双击自适应）并验证撤销。
       - **跨表公式引用 & 透视表入口 & Sheet 增删**：输入跨工作表公式（如 `=Sheet2!B2` 或引用已定义名称）验证公式引用着色与依赖重算；点击 `xlsx-ribbon-insert-pivot` / `xlsx-ribbon-pivot-fields` 与 `xlsx-ribbon-add-sheet` / `xlsx-ribbon-remove-sheet` 验证真实体验与反馈。
    9. 打开 `XlsxPageSetupDialog` 修改方向/纸张/边距/打印区域，进入 `XlsxPrintPreview` 查看分页与缩放效果。
    10. 演练 Excel 键盘导航：`PageUp`/`PageDown`、`Home`/`End`、`Ctrl+Arrow` 跳边、`Ctrl+A` 两段式全选。
    11. 性能压力：加载 `large-grid.xlsx` 与 `xlsx-large-scale.xlsx`（100k 行 / 10k 列），持续 8–10 秒连续纵横滚动，滚动停止后立即点击/编辑单元格验证命中坐标无漂移；测试 `deferLoadingAboveBytes` 延迟解析阈值与“继续解析”按钮。
    12. 切换暗黑主题、导出 XLSX 与 CSV（含 `=`/`+`/`-`/`@` 前缀安全转义检查）；加载 `corrupted.xlsx` 验证报错与切回恢复。
  - **`/xlsx-surface`**：验证无工具栏网格选区、搜索、只读、缩放与诊断事件流。
  - **`/csv-viewer`（Bare 与 `?demo=1` 双模式）**：先在默认 Bare 模式下验证解析、虚拟滚动、搜索高亮与上下匹配、缩放、上传 `sales-pipeline.csv`、下载；再切换 `?demo=1` 验证 `Theme`、`Locale`（`en`/`zh-CN`）、`Height` 切换及空/错/加载三态卡片。
- **关键截图锚点**：公式引用彩色高亮、双轴组合图与 3D 回退、负值数据条与图标集、透视表与切片器、Authoring 对话框与打印预览、绘图跨表粘贴、剪切虚线框与状态栏汇总、大表滚动前后命中框、`corrupted.xlsx` 错误恢复、CSV Bare 与 `?demo=1` 对比。
- **视觉检查要点**：网格线与 Canvas 清晰度、冻结窗格滚动无撕裂错位、合并单元格居中与边框预设精确、图表图例/标签不截断重叠、条件格式色阶/数据条对齐、暗色模式下网格对比度。

---

### Ch04｜PPTX 浏览、动效播放、原生编辑、Surface 与双舞台无头组合

- **覆盖路由与包**：`/pptx-viewer`、`/pptx-editor`、`/pptx-surface`、`/pptx-headless`（`@arcships/vue-pptx`、`@arcships/pptx-core`）
- **必测物料**：`deck-structure.pptx` + `tests/fixtures/pptx/` 全部 18 份播放/动效/切换/触发器/媒体/超链接/SmartArt/图表/表格夹具
- **长链路操作步骤**：
  - **`/pptx-viewer`**：
    1. 加载默认 `deck-structure.pptx`，先在 `browse` 模式完整纵向滚动全部页面（母版/版式/占位符/SmartArt/视频占位/CJK 文字），再切至 `present` 模式逐步播放与翻页。
    2. 通过文件选择器依次上传 `tests/fixtures/pptx/playback/` 重点夹具并在视频中完整录下动效过程：
       - `transition-cut-fade-push-wipe.pptx`（切换特效）、`transition-sound.pptx`（切换声音与受阻提示）
       - `wipe-scale-rotate.pptx`、`entrance-exit-fade.pptx`、`motion-straight.pptx`（入场/退出/路径动画）
       - `timing-click-with-after.pptx`、`timing-delay-repeat-reverse.pptx`、`overlap-same-property.pptx`（时序编排与延迟重复反向）
       - `trigger-shape-click.pptx`（形状点击触发交互动画）
       - `morph-explicit-name.pptx`（Morph 平滑变形近似渲染）
       - `media-audio-video.pptx`、`media-bookmark.pptx`（音视频与媒体书签）
       - `hidden-and-internal-link.pptx`（隐藏页与内部超链接跳转）
       - `text-by-paragraph.pptx`、`text-by-word.pptx`、`table-cells.pptx`、`chart-series.pptx`（分段/分字/单元格/图表系列动画）
       - `playback-controlled.pptx`（受控播放状态）
  - **`/pptx-editor`**：
    1. 加载 `deck-structure.pptx`，选中画布元素真实拖拽位移与拖动角点手柄缩放。
    2. 双击文本框编辑中英文文字，修改字号/加粗等样式。
    3. 新增幻灯片、文本框、形状与表格；触发“布局审计”查看结果；运行安全布局脚本（验证零 `eval` 沙箱执行）。
    4. 执行 Undo/Redo 验证操作日志回滚与重做；一键切换 `Edit ↔ Present` 验证编辑结果所见即所得；点击导出保存并新建空白 Deck。
  - **`/pptx-surface`**：纵向连续舞台滚动全部幻灯片、点击对象与触发右键菜单、缩放、使用 `OfficeFindBar` 搜索并跳转命中。
  - **`/pptx-headless`**：加载动效夹具，依次点击下一步/上一步/播放/暂停/继续/重播/跳到第 8 页/跳到第 6 页/直接点击舞台对象触发动画；重点点击**“卸载舞台 → 重新挂载”**验证状态与资源释放；点击**“打开第二舞台”**验证双实例独立并发播放互不干扰。
- **关键截图锚点**：SmartArt 与母版占位符、切换过渡中间帧、Morph 与路径运动帧、触发器点击前后对比、编辑器拖拽/缩放/Present 模式对比、双舞台并发画面。
- **视觉检查要点**：幻灯片比例与排版还原度、CJK 文本换行、切换动画/入场动画是否掉帧卡顿、编辑器选择框与手柄精准贴合、卸载重挂无残影或控制台报错。

---

### Ch05｜PDF 全景渲染、中文搜索、加密解锁、千页压力、表单批注与 PDF Editor/Surface

- **覆盖路由与包**：`/pdf-viewer`、`/pdf-editor`、`/pdf-surface`（`@arcships/vue-pdf`）
- **必测物料**：`apps/demo/public/samples/` 全部 9 份 PDF（`sample.pdf`、`cjk-report.pdf`、`rotated-pages.pdf`、`scanned-invoice.pdf`、`large-contract.pdf`、`pdf-1000-pages.pdf`、`pdf-acroform-annotations.pdf`、`encrypted.pdf`、`corrupted.pdf`）
- **长链路操作步骤**：
  - **`/pdf-viewer`**：
    1. 加载 `sample.pdf`：缩放（缩小/放大/预设/自适应）、旋转（90°/180°/270°/0°）、展开缩略图侧栏验证高亮联动、全文搜索 `PdfViewer` 并前后跳转命中、在 `⋯` 菜单中切换布局模式（`single`/`continuous`/`spread`）与下载原字节。
    2. 加载 `cjk-report.pdf` 搜索中文关键词 `合同`，核查中文渲染清晰度与跨页命中计数。
    3. 加载 `rotated-pages.pdf` 核查第 2 页 `/Rotate 90` 渲染方向与文本层矩阵对齐。
    4. 加载 `scanned-invoice.pdf` 验证纯图像扫描件放大清晰度与无文本层表现。
    5. 加载 `large-contract.pdf`（240 页）与 `pdf-1000-pages.pdf`（1000 页），快速跳页、拖拽滚动条长距离浏览并观察缩略图缓冲与渲染耗时。
    6. 加载 `encrypted.pdf`（密码留空）验证页面出现 `ENCRYPTED` 错误且不残存旧页 → 填入密码 `arcships` 重新加载确认 2 页正常渲染。
    7. 调整公开 `maxFileSize`（如设为小于 `sample.pdf` 的字节数）验证 `PDF_TOO_LARGE` 错误码与恢复默认 `50 MiB` 后的重新打开。
    8. 加载 `corrupted.pdf` 验证报错与切回恢复，核查底部公开诊断事件流（`load-*`、`render-*`、`search-*`、`download`）。
  - **`/pdf-editor`**：加载 `sample.pdf` 与 `pdf-acroform-annotations.pdf`，操作编辑外壳的批注工具栏（审阅注记、自由文本框、高亮、脱敏 Redaction 标记），测试表单域交互与对象调整。
  - **`/pdf-surface`**：
    1. 加载 `sample.pdf` 与 `cjk-report.pdf`，真实按住跨行/跨页拖选文字验证 glyph 精确选区；使用宿主 `OfficeFindBar` 搜索并跳转。
    2. 加载 `pdf-acroform-annotations.pdf`，验证大纲书签树（`PdfOutlinePanel` 方向键/Enter 导航，若含书签）、AcroForm 原生控件写入（文本/复选/下拉等），并触发 `showAnnotationDialog` 批注外观编辑弹窗（修改内容/颜色/透明度/描边）。
    3. 加载 `encrypted.pdf`（确认错误 UI 直接可见而不只是 console）与 `scanned-invoice.pdf`（确认错误清除且无文本层）。
- **关键截图锚点**：`sample.pdf` 缩略图+搜索+`spread`、`cjk-report` 中文高亮、`rotated-pages` 第 2 页横向位图、1000 页滚动帧、`ENCRYPTED` 错误态与解锁后对比、`PDF_TOO_LARGE` 态、`/pdf-editor` 标注完成态、`/pdf-surface` 跨页文字选区与批注外观弹窗。
- **视觉检查要点**：PDFium 位图清晰度与抗锯齿、透明文本层与底图文字精准重合（选中框不偏）、240/1000 页滚动无长期白页卡死、旋转页宽高比例与滚动容器居中正确。

---

### Ch06｜Agent Workspace 四格式统一旗舰工作台全闭环（`/agent-workspace`）

- **覆盖路由与包**：`/agent-workspace`（`AgentWorkspacePage.vue`，串联 `@arcships/office-interaction` + 四格式 Editor + 四格式 AgentSession）
- **必测物料**：默认样本 `invoice-table.docx`、`sales-table.xlsx`、`deck-structure.pptx`、`pdf-acroform-annotations.pdf`
- **长链路操作步骤**：严格按 **DOCX → XLSX → PPTX → PDF** 顺序，每种格式均走完以下完整 5 步闭环：
  1. **固定引用目标（Reference Pin）**：点击预设引用按钮（如 DOCX `Paragraph #0`/`Table #0`、XLSX `Range A1:D5`/`Cell F2`、PPTX `Slide 1`/`Deck Audit`、PDF `Page 1 Text`/`Form Fields`）。
  2. **`Review` 提案审阅模式连续执行**：依次触发 3–5 个快捷 L1 Agent 工具（如 DOCX 大纲/修订段落/加粗/批注/插入段落；XLSX 摘要/读取/写公式/加粗/冻结首行/批注；PPTX 大纲/审计/新增幻灯片/加文本框/生成 2 页/布局脚本；PDF 大纲/表单域/批注/审阅注记/自由文本框/脱敏标记），再在工具控制台修改 JSON 参数执行 1 次自定义调用。
  3. **差异预览与逐项审阅**：查看 Pending Proposals 计数与 before→after 差异预览；单独“接受”1 条（确认画布保留）、单独“拒绝”1 条（确认画布回滚且计数减 1）、最后测试“全部接受”或“全部拒绝”。
  4. **`Immediate` 模式 + 交叉手动编辑 + 撤销重做**：切换应用模式至 `Immediate`，再执行 1 次工具，随即在画布上手动做一次编辑，连续触发“撤销”与“重做”验证混合历史栈一致。
  5. **字节级无损往返验证**：点击 **`Save to Local`** 记录导出字节数与 hash → 点击 **`Reload Saved Bytes`** 将导出字节重新加载回编辑器，肉眼核对之前接受的修改与手动编辑全部保留、拒绝的修改未残留。
- **关键截图锚点**：每种格式至少 4 张（初始加载、多条 Pending Proposals 差异审阅、接受/拒绝后画布对比、Reload Saved Bytes 往返校验后）。
- **视觉检查要点**：四格式切换无残影/崩溃、Pending 计数与画布真实状态 100% 同步、差异预览清晰易读、侧栏滚动与画布滚动互不干扰、Reload 后布局无畸变。

---

### Ch07｜文档业务块、文件组件、FileSystem（四视图+内置四格式预览）与 SchemaBuilder

- **覆盖路由与包**：`/components`、`/file-components`、`/file-system`、`/schema-builder`（`@arcships/vue-ui`）
- **必测物料**：`invoice.png`、`contract-page.png`、`ocr-layout.json`、`field-citations.json` 及演示页内置多格式预览夹具
- **长链路操作步骤**：
  - **`/components`**：
    1. `SignaturePad`：在 400×200 画布上真实绘制多笔画连贯签名 → Check empty → Clear → 切换到 `typed` 模式输入姓名并点击 Confirm。
    2. `ESignatureFields`：点击签署第一个字段 → 编辑 → 触发导出 → 清除并核查徽章与按钮禁用态。
    3. `FileUpload`：上传合法 PDF/DOCX、上传非法 TXT 触发拒绝提示、测试超限（>2MB）拒绝、验证 Disabled 区域不可点击。
    4. `FileThumbnail`：核查 PDF/DOCX/XLSX/图片（含 `showMeta`）/超长未知文件名五类卡片截断与兜底效果。
    5. `BoundingBoxCitations`：Legacy 模式点击发票叠框与列表双向高亮 + 空态；Review 表单模式用 `ArrowUp`/`ArrowDown` 切换字段、`Escape` 清除活动态，并修改 Expected 草稿值。
    6. `LayoutBlocks`：OCR 叠框与列表双向点击 + 空态；Markdown 面板模式上下键导航与转义渲染核查。
    7. `DocumentSplits`：鼠标拖拽页面缩略图在组内与跨组重排，再演练键盘 `ArrowLeft`/`ArrowRight` 组内重排与 `Ctrl+ArrowLeft`/`Right` 跨组移动、增加与移除拆分卡片。
    8. `Spinner` 与 `Tooltip`：核查三处 Spinner 对齐；依次 hover 与键盘 Tab focus 触发 top/bottom/长文本 right 三个 Tooltip，确认不裁剪溢出。
  - **`/file-components`**：逐一核查 `default`、`file-list`、`rejected`、`drag` 抬升动效、`FileThumbnail` 的 empty/image/loading/error/16:9/long-name 全状态，并切换 Light/Dark。
  - **`/file-system`（Bare 与 `?demo=1` 双模式）**：
    1. 在 `icons`、`list`、`columns`、`gallery` 四个视图间完整切换。
    2. 双击进入子目录、通过面包屑与前进/后退按钮导航；测试工具栏排序、筛选与搜索。
    3. 点击真实办公文档（DOCX/XLSX/PPTX/PDF），验证 `FileSystemPreviewHost` 正确挂载对应内嵌查看器并渲染画面。
    4. 使用键盘（方向键/Home/End/Enter/Space/ArrowRight/ArrowLeft/Backspace）浏览；在可编辑态测试删除条目，切至 `readOnly` 确认删除被禁用；切换 Light/Dark 与 `390/768/1440` 视口。
  - **`/schema-builder`（Bare 与 `?demo=1` 双模式）**：
    1. 在 `Form` 与 `JSON` 双视图间切换，核查原生行号/语法高亮 JSON 视图。
    2. 新增并编辑全部字段类型（`string`/`number`/`integer`/`boolean`/`enum`/`null`/`object`/`array`），展开嵌套 object/array 编辑子属性与枚举值。
    3. 使用按钮与指针拖拽重排字段顺序；故意制造空字段名、重名触发实时校验错误与状态提示。
    4. 加载导入示例 JSON Schema、执行导出 JSON、切换只读与暗黑模式。
- **关键截图锚点**：签名完成态、文档块 Review/Markdown/Splits 重排前后、`/file-components` 暗黑状态、`FileSystem` 四视图及内嵌 Office 预览、`SchemaBuilder` Form 校验报错态与 JSON 高亮态。
- **视觉检查要点**：长文件名截断优雅、叠框与底图严丝合缝、`FileSystem` 内嵌预览比例合适、`SchemaBuilder` 嵌套缩进清晰且 JSON 配色在明暗主题下均易读。

---

### Ch08｜设计系统 Primitives、共享 Office Chrome 与跨格式统一交互专项

- **覆盖路由与包**：`/primitives`、`/chrome`（`@arcships/vue-ui`、`@arcships/vue-xlsx`）+ 跨四格式 Viewer/Surface 交互验证
- **必测物料**：`demo.docx`、`financial-model.xlsx`、`deck-structure.pptx`、`sample.pdf`、`cjk-report.pdf`、非法 `.txt` 测试文件
- **长链路操作步骤**：
  - **`/primitives`**：逐一真实操作 `OfficeButton`/`OfficeIconButton`（六变体/loading/disabled）、`OfficeInput`/`OfficeTextarea`、`OfficeSelect`（分组下拉+键盘选择）、`OfficeDropdownMenu`（复选框切换+多级子菜单）、`OfficeContextMenu`（右键菜单）、`OfficeDialog`（焦点陷阱/Esc 关闭/焦点归还）、`OfficeSheet`（四向抽屉）、`OfficePopover`/`OfficeTooltip`、`OfficeTabs`（方向键 roving tabindex）、`OfficeToggle`、`OfficeScrollArea`、`OfficeToastProvider`（依次触发 success/error/warning/info/loading Toast）；切换 `Light/Dark × Comfortable/Compact` 四组合对比间距与圆角。
  - **`/chrome`**：操作 `OfficeToolbar`、`OfficePageControl`（数字输入/Enter/Esc/Home/End）、`OfficeZoomControl`（预设百分比/Fit width/Fit page/Actual size）、`OfficeSearchPopover`（大小写/全字/正则开关与上下命中）、`OfficeStatusBar`（normal/warning/error）、Empty/Error/Loading 三态、`DocumentViewerSidebar`（inline 开合动画与 `<768px` 自动 overlay）、`XlsxRibbon`/`XlsxToolbar`/`XlsxStatusBar`；切至 `768×1024` 与 `390×844` 验证工具栏换行与 44px 触控区。
  - **跨四格式统一体验专项**：
    1. **`useFileDrop` 拖放导入**：向 DOCX/XLSX/PPTX/PDF 查看器通过合成 `DataTransfer` 依次触发 `dragenter`（核查 `3px dashed` 蓝色轮廓框）、合法文件 `drop`（成功加载）与非法 `.txt` `drop`（核查 `role="alert"` 拒绝条且不破坏当前文档）。
    2. **`useViewerKeys` & `useOfficeMenuKeyboard`**：纯键盘完成翻页（`PageDown`/`PageUp`/`Home`/`End`）、缩放（`Ctrl+`/`Ctrl-`/`Ctrl+0`）、搜索（`Ctrl+F`）以及右键菜单上下键循环 + `Escape` 关闭后焦点归还。
    3. **手势缩放与触屏仿真**：在四格式 Surface 上执行 `Ctrl+滚轮` 缩放与双击缩放；在移动端触控仿真上下文中验证两指捏合（pinch）与长按触发上下文菜单（抑制原生重复 `contextmenu`）。
    4. **国际化 `locale`（`en` vs `zh-CN`）**：对比 `/csv-viewer?demo=1`、`/pdf-viewer` 与支持 locale 切换组件在中英文下的工具栏文案、换行长度与错误提示可读性。
- **关键截图锚点**：Primitives 暗黑紧凑态与 Dialog/Menu/Toast 同屏图、Chrome 768px/390px overlay 侧栏图、拖放蓝色虚线轮廓与拒绝提示条、触屏长按菜单与 `en`/`zh-CN` 对比。
- **视觉检查要点**：焦点环清晰可见、portal 浮层不溢出视口且不被 `overflow: hidden` 裁切、390px 下工具栏可完整操作无重叠、Toast 层级不被对话框遮挡。

---

### Ch09｜运行时极限、Worker 生命周期、实例隔离、竞态与安全策略可视化

- **覆盖路由与包**：`/runtime-limits`、`/runtime-worker`、`/runtime-isolation` + `/xlsx-viewer`、`/pdf-viewer`、`/docx-viewer` 安全与竞态测试
- **必测物料**：`sales-table.xlsx`、`demo.docx`、`legal-contract.docx`、`invoice-table.docx`、`corrupted.docx`、`sample.pdf`、`corrupted.pdf`
- **长链路操作步骤**：
  1. **`/runtime-limits`**：分别切换 DOCX 与 XLSX 格式，收紧 JSON 配置中的 `maxInputBytes` / 解压 / XML / 像素上限并上传文件，验证页面结构化错误展示（`code` / `phase` / `limit` / `actual` / `allowed`）与诊断日志；随后恢复合理上限重新上传，确认可免刷新恢复正常渲染。
  2. **`/runtime-worker`**：点击“运行超时与恢复”，期间连续点击“主线程交互”心跳按钮验证 UI 零冻结，核查超时错误码、已终止 Worker 计数与恢复后工作表数量；随后点击“运行取消”验证主动取消流程与诊断记录。
  3. **`/runtime-isolation`**：打开同页双 Runtime 对比页，确认 Runtime A 正常渲染文档而 Runtime B 被独立输入上限拦截且互不污染，核查两套诊断日志中的 `runtimeId` 与带参数 `wasmUrl`。
  4. **URL 安全策略拦截**：在 `/xlsx-viewer`（展开“地址规则与运行诊断”）和 `/pdf-viewer` 的 URL 输入栏中依次提交 `javascript:`、`data:`、`file:` 及跨源地址，确认在请求前拦截并显示结构化错误码（如 `SOURCE_NOT_ALLOWED`），且不影响后续加载合法本地样本。
  5. **竞态快切压力**：在 DOCX / XLSX / PDF 三个 Viewer 中以短间隔连续切换 5 次样本（有效与损坏交替），确认最终显示始终匹配最后一次选择的样本、无旧文档反覆盖、无永久 `loading` 挂起。
- **关键截图锚点**：DOCX/XLSX 超限错误细节与恢复态、Worker 超时心跳与恢复计数、Runtime A/B 隔离同屏图、危险 URL 拦截错误提示、竞态快切最终态。
- **视觉检查要点**：结构化错误提示直观且包含可排查信息、主线程在 Worker 挂起时保持响应、连续错误/恢复后页面布局与工具栏不紊乱。

---

### Ch10｜`apps/pptx-playback-lab`（端口 5010）底层 PPTX 时序与动效探索专项

- **覆盖应用与包**：`apps/pptx-playback-lab`（`@aiden0z/pptx-renderer` 补丁版底层播放探索台）
- **必测物料**：`timing-delay-repeat-reverse.pptx`、`trigger-shape-click.pptx`、`media-bookmark.pptx`、`transition-sound.pptx`、`morph-explicit-name.pptx`
- **长链路操作步骤**：
  1. 启动 `pnpm dev:pptx-lab`（或构建产物 preview），打开 `http://localhost:5010`。
  2. 依次加载上述 5 份高复杂度夹具，实测“上一页/下一页/跳页”、“下一动画/播放本页/暂停/继续/重置”。
  3. 切换播放速度 `0.25×` → `0.5×` → `1×` → `2×` 并对比动画肉眼平滑度。
  4. 勾选“显示目标”观察命中边界框，勾选“自动换页”观察跨页串联；核查右侧“解析摘要”、“事件记录”、“时间树 XML”、“页面切换 XML”的同步更新与可读性。
- **关键截图锚点**：0.25× 慢放目标框高亮帧、时间树 XML 与事件追踪同屏图、触发器与媒体书签日志截图。
- **视觉检查要点**：右侧调试栏与左侧舞台分栏比例合理、长 XML 独立滚动不撑爆页面、暂停/继续/重置无状态错乱。

---

### Ch11｜Demo 未暴露公开能力 & 外部安装包消费者真实使用方式专项（100% 闭环补全）

> **为什么需要 Ch11**：实查 `apps/demo/src/` 后发现，有 **7 项代码库已正式导出的公开能力**在现有 demo 中被显式关闭或从未挂载（详见第 5.3 节证据）。本章节通过在 `output/` 或系统临时目录搭建一个**零污染的最小外部 Vite + Vue 3 消费工程**，真实安装由 `npm pack` 生成的 **9 个 `.tgz` 包**（不使用工作区别名、不复制 demo 的 WASM/Worker），以真实库使用者视角完整演练并全程录屏截屏，同时完成公开 `exports` 消费验证。

- **覆盖包**：全部 9 个公开包真实 `.tgz` 产物（含 `style.css` / `theme.css` / `tokens.css` / Worker / WASM / `./chart` / `./map` / `./webgl` 可选子入口）
- **必测物料**：`deck-structure.pptx`、`hidden-and-internal-link.pptx`、`demo.docx`、`chinese-mixed.docx`、`charts-images.xlsx`、`financial-model.xlsx`、`sample.pdf`、`pdf-acroform-annotations.pdf`
- **7 项专项长链路实操**：
  1. **`PptxViewer` 全工具栏开启态**：显式设置 `show-notes-toggle="true"`、`show-view-mode="true"`、`show-search="true"`、`show-fullscreen-control="true"`、`show-present-toggle="true"`（对比 demo 里的全关闭态）；完整体验 **Slide Sorter 缩略图网格视图**、**Presenter View 演讲者视图（备注 + 下一页缩略图 + 计时器）**、内置搜索高亮跳转、**Fullscreen Audience 隔离**（确认备注/控制条不进入全屏）与 **`PptxLinkMenu` 链接右键菜单**。
  2. **`DocxDocumentSurface` / `DocxEditor` 的 `inputSurface="cursor-agent"` 模式**：真实图形化验证 `DocxCursorAgent`、`DocxCaretLayer` 与 `DocxSelectionLayer`（点击定位光标闪烁、方向键移动、拖选高亮层、逐字中英文与模拟 IME 组合输入、滚轮滚动后光标与选区矩形同步）。
  3. **`DocxBlockHighlights` 与 `DocxWordHighlights`**：在已渲染 DOCX 页面上叠加指定 `blockIds` 与 `wordRanges` 高亮，验证缩放与滚动后的坐标对齐。
  4. **其余三格式 Surface 的统一引用与区域标注闭环**：在 `XlsxSheetSurface`、`PptxStage`、`PdfSurface` 上补全 `selectionMode="content" | "object" | "region"` + `emitReferenceCandidates` + `captureRegion`（含 Canvas/DOM 栅格化检查）+ `OfficeRegionAnnotator` + `resolveReference` 完整演示（原 demo 仅 `/docx-surface` 接出）。
  5. **`XlsxViewer` / `XlsxGrid` 的 `renderMode="dom"` 与按需子入口**：切换 `renderMode="dom"` 验证真实 `role="gridcell"` 文本节点（浏览器 `Ctrl+F` 可命中、Alt 拖选文字、冻结窗格与条件格式对齐）；检查 `@arcships/vue-xlsx/chart`（含 `computeXlsxChartGeometry`）、`./map`、`./webgl` 按需分包加载（未使用时不下载）。
  6. **`PdfSurface` 的 `showToolbar="true"` 模式**：验证开启内置共享工具栏后的翻页/缩放/旋转/侧栏/`Ctrl+F` 启用、layout 菜单正确禁用态（`data-layout-disabled="true"`），以及窄屏换行与 `<768px` overlay 侧栏。
  7. **`OfficeObjectOutlineLayer` 与 `OfficeRegionSelector` 独立选择原语组合**：直接挂载两个原语组件，使用 `Tab` / `Shift+Tab` / 上下方向键切换候选、左右方向键触发层级导航、`Shift+Click` 加选、`Alt+Click` 穿透层级、`Enter` 确认与 `Escape` 取消，并拖动与键盘（方向键 / `Shift+方向键`）调整区域选框。
- **额外网络与包边界核验**：确认全部 Worker/WASM 请求均来自安装的 `.tgz` 包内路径且返回 `200` 与正确 `application/wasm` MIME（无 404、无 demo `public/` 依赖）。
- **关键截图锚点**：PPTX Presenter View 与 Slide Sorter、DOCX `cursor-agent` 光标/选区层、Block/Word 高亮叠加、XLSX `dom` 渲染模式与按需分包瀑布、PDF Surface 内置工具栏、独立 Outline/Region 原语键盘穿透操作。

---

## 4. 全程录制、截屏、遥测与六维评价标准

### 4.1 录制与拼图规格

- **主录制视口**：`1440×900`（Desktop），Ch01/Ch08 另追加 `1280×720`、`768×1024`、`390×844` 视口切换或移动端专项录屏。
- **视频格式与转码**：Playwright `recordVideo` 采集原始 `.webm`，每章完成后用 FFmpeg 转码为通用高清 MP4：
  ```powershell
  ffmpeg -y -i input.webm -c:v libx264 -preset fast -crf 23 -pix_fmt yuv420p -movflags +faststart ch0X_name.mp4
  ```
- **关键帧拼图（Contact Sheet）**：便于快速横向扫查整章连贯过程，每章自动生成 1 张拼图（按时长动态调整抽帧间隔，如每 3–5 秒 1 帧，4×N 网格）：
  ```powershell
  ffmpeg -y -i ch0X_name.mp4 -vf "fps=1/4,scale=640:-1,tile=4x4" -frames:v 1 ch0X_contact.png
  ```
- **动作-视频时间戳映射**：`telemetry/ch0X/timeline.json` 为每个操作记录 `{ step, action, startSec, endSec, screenshot, status }`，保证任何缺陷都能精确回溯到视频秒数与对应高清截图。

### 4.2 六维评价体系

最终 `report.md` 必须基于**多模态逐章审看视频 + 拼图 + 截图**及遥测数据，按以下六个维度逐章打分与详评：

| 评价维度 | 核心观测指标 |
|---|---|
| **1. 视觉与排版渲染质量** | 字体回退与清晰度、DOCX 分页/页眉页脚/跨页表、XLSX 合并/边框/图表/条件格式、PPTX 版式/SmartArt、PDF 位图与文本层重合度、暗色主题一致性 |
| **2. 交互手感与流畅度** | 鼠标拖选跟手度、拖拽/缩放手柄精准度、光标稳定性、`large-grid` 与 1000 页 PDF 滚动帧率、动画/切换过渡顺滑度、按键响应延迟 |
| **3. 功能完整度与闭环性** | 读写/编辑/Undo/Redo 链路、导出与重载往返一致性、Agent 提案差异预览与回滚、加密/损坏/超限/Worker 超时恢复、无“假按钮/只改本地数字” |
| **4. 多端响应式与无障碍** | `1440 / 1280 / 768 / 390` 无意外横向溢出、窄屏工具栏换行与 overlay 侧栏、焦点环与键盘可达性、ARIA live 状态播报 |
| **5. 开发者集成体验** | `Viewer` / `Editor` / `Surface` / `Headless` / `AgentWorkspace` / `Primitives` 各层职责是否清晰、props/events/expose 是否直观一致、真实 `.tgz` 接入顺畅度 |
| **6. 运行时稳定性与安全** | Console Error / Vue Warning / Uncaught PageError、Network 404/5xx、WASM/Worker 加载规范、URL 危险协议拦截、竞态快切防覆盖 |

### 4.3 缺陷记录模板（P0–P3）

```md
### [P0/P1/P2/P3] 缺陷标题
- **章节 / 路由 / 包**：
- **物料与视口**：
- **视频证据**：`videos/chXX_*.mp4`（`MM:SS – MM:SS`）
- **截图证据**：`screenshots/chXX/NNN_*.png`
- **复现步骤**：1. ... 2. ... 3. ...
- **期望体验**：
- **实际体验**：
- **Console / Network / 遥测**：
- **影响范围与建议方向**：
```

---

## 5. 覆盖完整性深度评估（Coverage Completeness Audit）

本节对“初版 9 章方案”与“本文 11 章方案”做基于代码库全量实查的客观审计。

### 5.1 总体评估结论

| 方案版本 | 仅依赖 `apps/demo` 的功能与渲染覆盖度 | 含 Ch11 外部消费沙盒的综合覆盖度 | 核心判断 |
|---|---:|---:|---|
| 初版 9 章规划 | ~70%–75% | ~70%–75% | 路由全覆盖，但遗漏大量物料、Bare/`?demo=1` 双模式、进阶编辑器功能、跨格式手势/拖放/键盘、PPTX 探索台与全部 demo 未暴露公开能力 |
| **本版 11 章方案（本文）** | **~88%** | **100%（除物理外设与跨引擎差异外）** | 已补齐全部 **Layer A** 规划遗漏，并显式通过 Ch11 外部消费沙盒攻克全部 **7 项 Layer B** 代码库结构性盲区 |

> **关键说明**：如果不搭建 Ch11 外部消费沙盒、仅在现有 `apps/demo` 内运行，受限于 demo 未接入 7 项公开能力，实际覆盖率上限约为 **~88%**，**无法宣称 100%**。纳入 Ch11 后，当前仓库全部公开包、子路径、组件、视图模式与真实物料均可达到图形化实操闭环覆盖。

### 5.2 七维覆盖度矩阵

| 审计维度 | 代码库全量基数 | Ch01–Ch10 覆盖 | Ch11 补全 | 结论 |
|---|---|---|---|---|
| **1. 公开包与 `exports` 入口** | 9 公开包（含 `./core`、`./agent`、`./runtime`、`./browser`、`./editor`、`./chart`、`./map`、`./webgl`、CSS/WASM/Worker） | 通过 demo 源码别名间接使用（未测真实 `.tgz` 边界） | 真实安装 9 个 `.tgz`，显式验证 `./chart`/`./map`/`./webgl`、`tokens.css`/`theme.css`/`style.css`、WASM/Worker | **100%** |
| **2. 应用路由与模式变体** | 26 个 demo 路由（含 3 个 Bare/`?demo=1` 双模式）+ `pptx-playback-lab` | 全部 26 路由 × 双模式 + `pptx-playback-lab` | — | **100%** |
| **3. 公开组件与核心模式** | 4 格式 Viewer/Editor/Surface + 业务块 + 20+ Primitives + Chrome + 7 项 demo 隐藏能力 | 覆盖 demo 已暴露的全部组件与功能 | 补齐全部 7 项 demo 未暴露能力（详见 5.3） | **100%** |
| **4. 真实物料与边界语料** | 68 份（`public/samples` 38 + `test-data` 9 + `opendocument` 3 + `pptx/playback` 18） | 全量纳入 Ch02/Ch03/Ch04/Ch05/Ch07/Ch10 | 复用典型物料检验隐藏模式 | **100%** |
| **5. 图形化交互动作族** | 鼠标点击/平滑拖选/手柄缩放/拖拽重排/滚轮/右键/键盘/IME 中文/拖放/触屏手势/全屏 | 全量覆盖（Ch02–Ch09） | 补齐 `cursor-agent` 光标/选区、独立原语 `Shift`/`Alt` 穿透、全屏 Audience 隔离 | **100%** |
| **6. 非功能与异常矩阵** | Light/Dark、4 档视口、紧凑/舒适密度、`en`/`zh-CN`、损坏/加密/超限/Worker 超时/竞态/安全 URL | 全量覆盖（Ch01/Ch05/Ch07/Ch08/Ch09） | 补齐 `renderMode="dom"` 无障碍文本选择与 `PdfSurface` 工具栏窄屏换行 | **100%** |
| **7. 开发者集成方式** | Viewer / Editor / Surface / Headless / Workspace / Primitives / 外部 `.tgz` 消费者 | 覆盖前 6 种 | 补齐外部 `.tgz` 消费视角 | **100%** |

### 5.3 Layer A 缺口复盘（初版 9 章遗漏 → 已在本文 Ch01–Ch10 全部补齐）

1. **双模式路由遗漏**：`/csv-viewer`、`/file-system`、`/schema-builder` 默认处于 Bare 模式（`apps/demo/src/lib/host-layout.ts`），初版未明确同时验证 `?demo=1` 完整宿主模式及 `FileSystemPreviewHost` 四格式内置查看器。
2. **物料遗漏**：
   - 补齐 `test-data/corpus/` 全 8 份（尤其 `docx-svg-pictures.docx`、`docx-two-columns.docx`、`docx-merged-table.docx`、`xlsx-pivot-slicers.xlsx`、`xlsx-indexed-colors.xlsx`、`xlsx-indexed-custom-palette.xlsx`、`xlsx-conditional-formats.xlsx`）；
   - 补齐 `test-data/csv/sales-pipeline.csv`；
   - 补齐 `apps/demo/public/samples/xlsx-macros.xlsm`、`xlsx-large-scale.xlsx`（100k 行/10k 列）；
   - 补齐 `tests/fixtures/docx/opendocument/` 全部 3 份 `.odt` / `.fodt` 只读语料；
   - 补齐 `tests/fixtures/pptx/` 全部 18 份动效夹具（原初版仅抽样 7 份，遗漏 `transition-sound`、`motion-straight`、`entrance-exit-fade`、`timing-delay-repeat-reverse`、`overlap-same-property`、`media-bookmark`、`text-by-paragraph`、`text-by-word`、`table-cells`、`chart-series`、`playback-controlled`）。
3. **DOCX 进阶交互补齐**：`spread` 双页视图、动态 Props 面板、`docx-source-graph`（保留 vs 近似）、查找替换、表格矩形选区与浮动表格移动手柄、图片图层顺序、分节分栏与 `DocxPageSetupDialog`、表单域弹窗、链接悬浮卡片与书签跳转、批注线程新建/回复/解决/删除、节点拖拽重排、富文本剪贴板粘贴、OpenDocument 只读限制。
4. **XLSX 进阶交互补齐**：公式栏彩色引用高亮、名称框 Defined Names 跨表跳转、`XlsxAuthoringDialog` 全入口、`XlsxPageSetupDialog` 与 `XlsxPrintPreview`、`XlsxRangeHighlightLayer` 图表数据源联动、绘图剪贴板跨表粘贴、`cutSelection` 剪切虚线框、多格 `Enter` 批量填充、`XlsxStatusBar` 选择汇总、Excel 键盘导航、`deferLoadingAboveBytes` 延迟解析、CSV 公式注入安全转义。
5. **PPTX & PDF 进阶补齐**：`/pptx-headless` 的“卸载→重挂”与“双舞台并发”、`apps/pptx-playback-lab`（Ch10 独立成章）；PDF 布局模式（`single`/`continuous`/`spread`）、`/pdf-surface` 的大纲书签树、AcroForm 写入、批注外观编辑弹窗与跨页文字选区。
6. **跨格式与可靠性补齐**：`useFileDrop` 拖放导入（含蓝色虚线框与拒绝条）、`useViewerKeys` 与 `useOfficeMenuKeyboard`、触屏双指捏合与长按抑制、`en` vs `zh-CN` 国际化对比、URL 危险协议拦截、竞态快切防覆盖测试。

### 5.4 Layer B 结构性盲区揭露（7 项公开能力在现有 `apps/demo` 未暴露，附源码证据）

通过实查 `apps/demo/src/`（全目录检索与源码核对），确认以下 7 项能力已实现并公开导出，但现有 `apps/demo` 页面**未暴露或显式关闭**，因此必须依赖 **Ch11 外部消费沙盒** 才能完成图形化验证：

| # | 公开能力与所在包 | `apps/demo` 现状证据 | 在本文中的补全位置 |
|---|---|---|---|
| 1 | `PptxViewer` 工具栏完整能力：演讲者视图（Presenter View）、Slide Sorter 缩略图网格、内置搜索、全屏 Audience 隔离与 `PptxLinkMenu`（`@arcships/vue-pptx`） | `apps/demo/src/pages/PptxViewerPage.vue` 第 28–32 行显式硬编码关闭了 5 个开关：`:show-fullscreen-control="false"`、`:show-notes-toggle="false"`、`:show-present-toggle="false"`、`:show-search="false"`、`:show-view-mode="false"` | **Ch11.1** |
| 2 | `inputSurface="cursor-agent"`（`DocxCursorAgent` / `DocxCaretLayer` / `DocxSelectionLayer`，`@arcships/vue-docx`） | 全量检索 `apps/demo/src/` 对 `cursor-agent` 引用为 **0**（最新合入能力尚未接入 demo） | **Ch11.2** |
| 3 | `DocxBlockHighlights` 与 `DocxWordHighlights` 高亮叠加层（`@arcships/vue-docx`） | 全量检索 `apps/demo/src/` 对 `BlockHighlights` / `WordHighlights` 引用为 **0** | **Ch11.3** |
| 4 | `XlsxSheetSurface`、`PptxStage`、`PdfSurface` 统一引用选择闭环（`selectionMode` + `emitReferenceCandidates` + `captureRegion` + `OfficeRegionAnnotator`） | 全量检索 `apps/demo/src/` 仅 `DocxSurfacePage.vue`（第 26、99–100、205、409 行）接入了 `selectionMode` 与 `captureRegion`，其余 3 个 Surface 页面均未接入 | **Ch11.4** |
| 5 | `XlsxViewer` / `XlsxGrid` 的 `renderMode="dom"` 无障碍 DOM 虚拟表格及 `./chart`/`./map`/`./webgl` 按需子入口（`@arcships/vue-xlsx`） | 全量检索 `apps/demo/src/` 对 `renderMode` 的唯一引用在 `PptxSurfacePage.vue` 第 93 行，XLSX 侧为 **0**；按需子入口无独立消费页面 | **Ch11.5** |
| 6 | `PdfSurface` 的 `showToolbar="true"` 内置共享工具栏模式（`@arcships/vue-pdf`） | `PdfSurfacePage.vue` 仅展示了无 toolbar 宿主外接模式，未切换 `showToolbar` | **Ch11.6** |
| 7 | `OfficeObjectOutlineLayer` 与 `OfficeRegionSelector` 独立受控选择原语（`@arcships/vue-ui`） | 全量检索 `apps/demo/src/` 对两个原语名称引用为 **0** | **Ch11.7** |

### 5.5 客观环境与工具边界（显式声明，不虚报）

1. **跨浏览器渲染引擎边界**：本方案默认在 Playwright Chromium 下执行全量 11 章录屏与截图。Firefox 与 WebKit 的字体度量、滚动条样式、CSS 特性及 WebKit 原生 `gesture` 事件差异，需视需要单独追加跨浏览器对比轮次。
2. **操作系统原生外设与对话框边界**：OS 文件管理器真实拖入、操作系统原生打印预览弹窗、物理触控板/电容屏捏合手感、以及真实扬声器音质听感（如 `transition-sound.pptx`、`media-audio-video.pptx`），在自动化 Chromium 中均采用等价的 Web 合成事件与媒体状态/音轨断言（`DataTransfer`、Touch 事件、`beforeprint`、Media 状态）覆盖，**无法替代真机声卡与物理手势的主观体验**。
3. **非目标项（能力边界之外）**：本仓库定位为前端组件库，不包含真实 LLM 调用、后端 Agent 编排或生产云存储持久化，因此 Ch06 仅验证库提供的确定性 L1 Agent 工具调用、提案审阅与本地字节往返。

---

## 6. v2 增补验证计划：本机即刻验证项与受限待评测项

> **更新说明（2026-12-26）**：基于 v1（Ch01–Ch11，33.81 分钟，51 条真实缺陷）实测复盘，以及对当前 Windows 11 主机的实时环境探测结果，将增补评测拆分为**“本机零新增依赖即刻开跑项目（Ch12 / Ch13 / Ch13B / Ch14）”**与**“本机受限待评测项（DEF-S1..S5 / DEF-H1..H6）”**两部分，继续严守“纯体验评价、零业务源码修改”纪律。

### 6.1 v2 新增硬性评测标准

在原有 6 维评分框架之上，v2 直接叠加 5 条定量/硬性判据：

1. **文本-位图墨迹像素一致性**：CJK / 符号 / 旋转页不得仅依据搜索命中计数或文本层提取判定通过，必须对页面 Canvas 对应 glyph bbox 区域采样非白墨迹像素比，并量化旋转页实际宽高与视口溢出。
2. **主题作用域与 Portal 浮层脱壳隔离**：所有挂到 `document.body` 的 Popover / Dropdown / ContextMenu / Dialog / Tooltip，必须同时实测“无 `<OfficeThemeProvider>` 裸组件 + 宿主全局 CSS 污染”与“有主题包裹”两种条件；暗黑模式下对主画布、缩略图、Sheet 页签、右键菜单、浮动提案卡、侧栏事件面板、状态徽章 7 类子区运行 `axe-core` WCAG AA 对比度扫描。
3. **窄容器嵌入标准**：除 `390×844` 移动视口外，将 **`1440×900` 桌面内的 `720px` / `480px` 文档区**及 **`600×500` Modal 弹窗**列为必测嵌入形态，检验侧栏 overlay 切换与工具栏换行是否误判视口宽度。
4. **语义真值与第三方软件真互操作**：除自家 `Reload Saved Bytes` 外，导出文件必须经独立解析器打开核验——本机使用 **Microsoft Word / Excel / PowerPoint COM**（只读打开，禁止 Word COM 导出 PDF）与 Node **`pdfjs-dist`** 校验结构、页数、文本、公式、批注与表单域；并补齐矩阵转置、多层公式依赖链与 Undo/Redo 真值检查。
5. **长会话性能、内存泄漏与受限环境容错**：实测禁用 `window.showSaveFilePicker` 后的下载回退耗时、严格 CSP（`worker-src 'self' blob:`、`wasm-unsafe-eval`）零违规、Slow 3G / HTTP 500 / 断网恢复、100% 起步真触屏捏合，以及 16 轮连续切换后的 CDP `JSHeapUsedSize` / `Nodes` / `JSEventListeners` / 未撤销 `ObjectURL` 差值与滚动 RAF p50/p95/max 帧耗时。

### 6.2 本机即刻开始验证的项目（v2 立即执行，零新增依赖）

| 章节 | 负责人 / 端口 | 核心实验路径与覆盖内容 | 关键产物 |
|---|---|---|---|
| **Ch12｜宿主窄容器嵌入、裸组件 CSS 隔离与 `axe-core` 明暗无障碍对比度专项** | `ux-consumer`（`:4181` 嵌入式沙盒 / `:4185` demo） | ① 桌面 `1440×900` 内左 360px 聊天栏 + 右 `720px`/`480px` 文档区及 `600×500` Modal 内嵌四格式 Viewer/Surface；② 无 `<OfficeThemeProvider>` 裸组件 + 宿主全局 `button`/`table td`/`input` CSS 污染下实测全部 Portal 浮层（`OfficePopover`/`OfficeDropdownMenu`/`OfficeContextMenu`/`OfficeDialog`/`PptxLinkMenu`/`PdfSurface` 选区浮层）；③ `axe-core 4.14.1` 扫描嵌入页与 5 个暗黑 demo 路由（`/docx-viewer`、`/xlsx-editor`、`/pdf-viewer`、`/schema-builder?demo=1`、`/agent-workspace`）。 | `videos/ch12_embedded_css_a11y.mp4`、`telemetry/ch12/axe-results.json`、`notes/ch12_eval.md` |
| **Ch13｜字形墨迹像素量化、合成 RTL DOCX、CDP 中文 IME、Word COM / `pdfjs-dist` 真互操作与 Ch02/05/06 盲点补测** | `ux-docx`（`:4182`） | ① `cjk-report.pdf`、`sample.pdf`、`rotated-pages.pdf` Canvas glyph bbox 墨迹像素量化与旋转页尺寸检测；② 合成合法阿英混排 `rtl-arabic-mixed.docx`（`w:bidi`/`w:rtl`）在 Viewer/Editor 实测渲染与编辑；③ CDP `Input.imeSetComposition` 中文 IME 组合提交及中途 `Escape` 取消校验；④ `/agent-workspace` 导出 DOCX/PDF → **Word COM 只读打开** + **`pdfjs-dist`** 独立解析校验；⑤ 补测 `docx-source-graph`、`review-threads.docx` 批注回复/解决/删除、`/?sample=pdf-acroform-annotations.pdf#/pdf-editor` 脱敏框绘制与 DOCX 手动编辑。 | `videos/ch13_typography_rtl_ime_interop.mp4`、`telemetry/ch13/ink-metrics.json`、`notes/ch13_eval.md` |
| **Ch13B｜合成 RTL XLSX、Excel/PowerPoint COM 真互操作、公式依赖链与 Ch03/Ch07 盲点补测** | `ux-xlsx`（`:4183`） | ① 合成合法 `rtl-arabic-sheet.xlsx`（`<sheetView rightToLeft="1">`）在 Viewer/Editor 实测列标镜像、冻结列镜像、点选与 `Ctrl+Arrow`；② 导出编辑后 `.xlsx`/`.pptx` → **Excel COM / PowerPoint COM 只读核验** Sheet、公式、单元格值、合并区、幻灯片数与新增形状文本；③ 补测 `Transpose` 转置粘贴、精准右键合并/取消合并、多层公式依赖链联动与 Undo/Redo 全还原、CSV 导出公式注入前缀转义；④ 补测 `/file-system?demo=1` 关闭预览弹窗后的搜索、删除、只读拦截及 `768px`/`390px` 响应式切换。 | `videos/ch13b_xlsx_pptx_interop_and_retest.mp4`、`notes/ch13b_eval.md` |
| **Ch14｜无 `showSaveFilePicker` 回退、严格 CSP、弱网断网恢复、100% 起步触屏捏合与长会话内存/帧率专项** | `ux-ui-runtime`（`:4184`） | ① `addInitScript` 删除 `window.showSaveFilePicker`，测 `/pptx-editor` 与 `/agent-workspace` 四格式保存是否平滑触发 `<a download>` 回退；② 注入严格 CSP 头并监听 `securitypolicyviolation` + Slow 3G / HTTP 500 / 断网恢复；③ `390×844` + `hasTouch: true` 从 **100% 缩放起步**实测四格式 Surface 双指放大/缩小捏合、双击缩放与 `600ms` 长按菜单抑制；④ 16 轮 DOCX/XLSX/PDF 循环切换 + `large-grid.xlsx` 滚动 + `demo.docx` 30 步编辑 Undo/Redo，采集 CDP 内存/节点/监听/ObjectURL 差值与 RAF p50/p95/max 帧耗时。 | `videos/ch14_resilience_touch_longevity.mp4`、`telemetry/ch14/longevity_metrics.json`、`notes/ch14_eval.md` |

### 6.3 本机受限待评测项清单（Deferred / Pending Environment）

#### A. 软受限（当前未安装，联网补充工具或语料后可在本机补测）

| 编号 | 待评测项 | 当前本机实测状态 | 补齐方式 / 当前替代 |
|---|---|---|---|
| `DEF-S1` | Playwright **Firefox** 跨内核渲染、滚动与无 `FilePicker` 下载回退对比 | `firefox-1572` 未下载（`exists=false`），系统未装 Firefox | `npx playwright install firefox`（本轮无 `FilePicker` 行为先在 Ch14 Chromium 移除 API 近似覆盖） |
| `DEF-S2` | Playwright **WebKit** 引擎对比 | `webkit-2388` 未下载（`exists=false`） | `npx playwright install webkit`（注意 Windows WinCairo 构建仍不等同真 Safari） |
| `DEF-S3` | **Python 第三方解析库**（`python-docx` / `openpyxl` / `python-pptx` / `pypdf` / `Pillow`）自动化断言 | Python 3.14 中上述包全部未安装 | `pip install -r requirements-ci.txt python-pptx`（本轮改用已就绪的 **Office COM + `pdfjs-dist`** 完成核心互操作校验） |
| `DEF-S4` | **LibreOffice（`soffice`）** 无头跨排版器导出 PDF 交叉对照 | `soffice` 不在 `PATH` 中 | 安装 LibreOffice 后可作为无 Word 环境的 L3 像素参照 |
| `DEF-S5` | **大规模真实外部“脏文档”语料** & **`yarn`** 包管理器消费校验 | 仓库仅含内置合成语料；`yarn` 未安装 | 补充脱敏真实业务文件或拉取公开语料（如 `office-render-corpus`）；包管理器本轮覆盖 `npm`/`pnpm` |

#### B. 物理 / OS 硬受限（当前 Windows 11 自动化环境客观无法覆盖，需真机 / macOS / 人工目检）

| 编号 | 待评测项 | 受限原因 | 推荐验证时机与方式 |
|---|---|---|---|
| `DEF-H1` | **真实 macOS Safari / iOS Safari**（Apple CoreText 字体度量、橡皮筋滚动、安全区、真触控板 `gesturestart`） | 本机为 Windows 11，无 macOS/iOS 硬件与原生 Safari 内核 | 发布前在 macOS / iPhone 真机手工回归 |
| `DEF-H2` | **真机电容触屏与系统软键盘弹出联动**（`visualViewport` 压缩下光标与工具栏遮挡） | Playwright `hasTouch: true` 无法唤起真实系统软键盘 | iOS/Android 真机编辑页专项体验 |
| `DEF-H3` | **操作系统原生中文输入法（IME）候选窗跟随定位**（微软拼音/搜狗/macOS IME） | CDP `Input.imeSetComposition` 可验证不吞字/不重复字，无法检验系统悬浮候选窗物理位置 | 真人在有头浏览器打开 `/docx-editor` 与 `cursor-agent` 实际打字目检 |
| `DEF-H4` | **OS 原生文件管理器真实拖入 & 系统打印预览对话框** | 自动化仅能使用合成 `DataTransfer` 与 `emulateMedia({ media: 'print' })` | 桌面人工冒烟测试 |
| `DEF-H5` | **真实扬声器物理音频听感与音画同步主观评估**（`transition-sound.pptx`、`media-audio-video.pptx`） | 无头浏览器无物理声卡听感反馈 | 人工有声播放确认 |
| `DEF-H6` | **本机 Word 16.0 COM 自动导出 PDF** | 已在 `eval.md` 实测确认 COM 调用 `ExportAsFixedFormat` / `SaveAs2` 阻塞超时（>5min） | 改用人工 GUI 导出或 Linux/CI 上安装 LibreOffice（`DEF-S4`） |

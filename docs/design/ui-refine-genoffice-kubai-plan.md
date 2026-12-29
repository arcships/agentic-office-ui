# UI/UX Refine & Polish 全量盘点与 GenOffice × Kubai Icons 设计方案（v2 定稿）

> **阶段定位**：**Stage 1（盘点定稿）、Stage 2（7 场景 Before/After 垂直滑杆原型与 3 端交互验收）与 Stage 3A / 3B / 3C（全仓库生产包落地与 Kubai 单轨收敛）已完成**。
> `@arcships/vue-{ui,docx,xlsx,pptx,pdf,ofd}` 已全部迁移至 Design System v2 与 `<OfficeIcon>`（唯一数据源 `kubai-icons-vue@0.35.2` + 15 枚自绘办公图标，仅 `packages/vue-ui/src/icons.ts` 允许直连），`@lucide/vue` 与 `@hugeicons/core-free-icons` 已从全部 `packages/*` 与 `apps/demo` 移除。
> 对比台入口：`apps/demo` `/#/ui-refine-compare`（`KubaiIcon.vue` 已收敛为 `<OfficeIcon>` 轻量委托）。

---

## 1. 背景、目标与最终定稿的五项核心原则

底层能力（DOCX / XLSX / PPTX / PDF / OFD + WPS 全格式引擎、确定性排版、编辑能力、浏览器内存 Agent 协议 v1/v2）已全部就绪并合入 `master`。在 Stage 2 的交互对比与多轮审查后，最终定稿如下五项核心设计原则：

1. **纯控件库边界（不含 AI 对话框 / AI 弹层）**
   - 控件库（`packages/vue-*`）只负责高保真文档渲染、标准编辑 Chrome、属性检查器与 4 类选区控件；**不内置 `AiPanel`、`AiAskPopover`、`EditQueueCard` 或 `--office-ai-accent`**。
   - AI / Agent 编排完全交由宿主层通过 `OfficeEditableSession` 与 WebMCP / MCP 协议接入，避免侵入文档编辑器的纯净控件体系。
2. **图标体系统一收敛为 Kubai Icons（`kubai-icons-vue@0.35.2` + 15 枚自绘办公缺口图标）**
   - **高密度操作区（14–18px 工具栏 / Ribbon / 菜单 / 属性面板）**：使用 `kubai-icons-vue/line`（24 栅格、描边 `var(--office-icon-stroke, 1.65)`），保持专业桌面 Office 清晰克制。
   - **激活态 / 侧栏 Tab / 状态徽章（16px）**：点缀 `kubai-icons-vue/duotone` 或 `line` 的 `variant="line-duo"`，强化状态辨识。
   - **低密度视觉区（32–48px 空态 / 错误态 / 拖拽上传 / 文件类型卡片）**：使用 `kubai-icons-vue`（Layered 双层立体风）。
   - **动效策略**：默认 `trigger="auto"`，严格遵循 `prefers-reduced-motion: reduce` 与 `[data-office-reduce-motion="true"]` 静止开关（用于视觉回归基线）。
   - 全部 65 枚 `@lucide/vue` 与 150 枚 `@hugeicons/core-free-icons` 符号已落盘为机器校验映射表：[kubai-icon-migration-map.json](kubai-icon-migration-map.json)（单测 `tests/unit/kubai-icon-migration-map.test.mjs` 守卫）。
3. **直接升级为自有新一代设计体系（单轨演进，不长期维护双主题）**
   - 保留既有工程门禁骨架（Stylelint Token Guard、axe + 键盘 a11y、4 视口审批基线、公开 API 契约）。
   - 在 Stage 3 完成后将 `scripts/ci/verify-icons.mjs` 收敛为 `kubai-icons-vue` 单轨，移除 `@lucide/vue` 与 `@hugeicons/core-free-icons` 依赖，并重采审批后的 4 视口新基线。
4. **0.5px 发丝线（Hairline）与三层中性画布层级**
   - 所有结构性面板、卡片、分割线、按钮边框与浮层轮廓环统一使用 `--office-hairline: 0.5px` 与 `0 0 0 0.5px` 阴影环（注：Windows Chromium 上 `border-width: 0.5px` 计算值仍可能回报 `1px`，`box-shadow: 0 0 0 0.5px` 在 2× DPR 下呈现真正亚像素发丝线）。
   - 严格区分工具带、画布底色、纸张/网格三层中性面，并通过 `[data-office-app]` 注入单一格式强调色。
5. **三端容器响应式 + 原生真实缩放（禁止外层 CSS `transform: scale()`）**
   - 基于 CSS Container Queries（`container-type: inline-size`）支持 Desktop（`>960px`）、Tablet（`641–960px`）、Mobile（`≤640px`）三断点无缝嵌合。
   - **移动端统一原生 `适宽` ↔ `100%` ↔ `200%` 真缩放**，严禁对内部做 DOM 测量的 Viewer（如 `DocxDocumentSurface`、`PdfViewer`、`PptxStage`）套用外层 CSS `transform: scale(...)`。

---

## 2. 定稿视觉与交互规范（Stage 2 实测沉淀）

### 2.1 对标 `genspark-ai/genoffice` 吸收的精华
- **中性画布三层结构 + 格式强调色**：
  - Docs (`.docx`)：`#3276cd`（暗 `#5b9cf0`）
  - Sheets (`.xlsx`)：`#4fa16b`（暗 `#68bf86`）
  - Slides (`.pptx`)：`#d33922`（暗 `#ee6a54`）
  - PDF (`.pdf`)：`#ef4444`（暗 `#f87171`）
  - OFD (`.ofd`)：**印章红 `#b91c1c`**（暗 `#f87171`）
  - System / 通用：`#2563eb`（暗 `#60a5fa`）
- **Mac-Office 混合顶栏与圆角抬起 Ribbon 卡片**：Quick Access 与 Ribbon Tab 同行，双击折叠/展开；无黑底遮罩非模态浮层，靠轮廓阴影浮于纸张上方。
- **三栏空间工作台**：左多标签导航（大纲 / 页面 / 查找 / 验签）+ 中画布（纸张 + 可选标尺 + 选区组件）+ 右上下文检查器（`OfficeInspectorPane`）。
- **统一底部状态栏**：左侧文档状态/页码/选区统计；右侧视图模式分段按钮 + 缩放步进与滑杆（`- [===o===] + 100%`）。
- **Chrome 缩放与文档缩放隔离**：`--office-ui-scale` 仅作用于 Chrome，不污染文档画布。

### 2.2 4 类标准选区与选框组件（`OfficeSelectionOverlay`）
在 Stage 2 原型 `RefinedSelectionOverlay.vue` 中已打磨定稿：

| 类型 (`kind`) | 适用场景 | 核心视觉结构与交互约束 |
|---|---|---|
| `text` | DOCX / 富文本 | 文本高亮底纹 + 2px 光标 + 悬浮格式操作条（加粗/斜体/下划线/高亮/批注/链接）+ 字数/段落胶囊 |
| `range` | XLSX / 电子表格 | 绿色选区边框 + 首单元格虚线锚点 + 右下角填充柄 + 选区坐标与聚合胶囊；随列头和缩放比例精确对齐，滚动/切表/放大时避免漂移 |
| `object` | PPTX / 图片 / 图表 | **透明内容区**（不遮挡真实对象）+ 8 向缩放手柄 + 顶部旋转柄 + 悬浮操作条（置顶/对齐/锁定/删除）+ 尺寸角度胶囊 |
| `region` | PDF / OFD 版式 | 虚线语义选框 + 8 向缩放手柄 + 左上角类型标签 + 底部纯操作条（高亮/批注/脱敏/复制引用/取消，OFD 支持验签）；锚定在页面/纸张内部随缩放同步移动 |

> **关键防裁切规则**：所有悬浮操作条必须声明 `flex: 0 0 auto;`，避免紧凑高度下被 Flexbox 纵向压缩裁切。

### 2.3 PPTX 放映播放模式影院 HUD（`mode="present"`）
在 Stage 2 原型 `RefinedPptxPlaybackView.vue` 中已打磨定稿：
- **影院舞台**：暗色径向聚光背景 + 透明 `PptxViewer` 背景 + `8px` 圆角浮空幻灯片与 `0.5px` 微光描边。
- **顶部演播条（40px / 移动 44px）**：格式徽章、文件名、实时计时胶囊（可暂停/继续）、演讲者视图开关、黑屏/白屏快捷开关、退出放映。
- **底部悬浮毛玻璃 HUD Pill**：
  - 2.5px 分段式进度条（可点击任意页跳转）；
  - 上一页 / 播放暂停主按钮 / 下一页 / 重播 / 页码与状态胶囊 / 激光笔（`L`）/ 画笔标注（`P`）/ 幻灯片目录（`G`）/ 全屏；
  - 移动端升级为 **2 层圆角悬浮毛玻璃 Dock**（主控行 + 横向可滑功能胶囊行）。
- **演播交互工具**：
  - 发光激光笔光标；
  - 实时 SVG 墨迹标注层（多色切换 + 清除，按页保留）；
  - 黑屏（`B`）/ 白屏（`W`）暂停幕布；
  - 16:9 浅色纸张微缩预览（同时服务于目录弹层与演讲者视图「下一张预览」）；
  - 演讲者检查器（下一张预览、已用时/当前时间、字号可调备注、快捷键速查），平板抽屉 / 移动 Bottom Sheet。

### 2.4 严格对齐、节奏与无障碍契约
- **Ribbon 严格 `48px` 节奏**：双行命令组使用单一 CSS Grid（同列水平偏差 `0px`）；组间竖分割线为真实 flex 兄弟元素；`hasCaret` 下拉箭头与文字同行内联；**零无标题按钮**（每个按钮必有可见文字或 `aria-label` + tooltip）。
- **可滚动子项防压缩**：`.nav-body > *`、`.insp__body > *` 等纵向 flex 列表子项必须设置 `flex-shrink: 0;`，防止大纲项被压裁。
- **DOCX 动态标尺**：标尺置于中心列内，通过 `ResizeObserver` / `MutationObserver` 动态跟踪 `.docx-page-surface` 左右边缘（`ΔLeft = 0px`、`ΔRight = 0px`）。

### 2.5 三端容器响应式与真实缩放契约

| 断点 | 顶部 Ribbon | 左导航栏 | 右检查器 | 移动端/窄屏底栏与缩放 |
|---|---|---|---|---|
| Desktop（`>960px`） | 标签 + 圆角卡片组 | `docked`（220px） | `docked`（276px） | 完整状态项 + 视图切换 + `- [滑杆] + 100%` |
| Tablet（`641–960px`） | 可滚动标签 + 卡片组 | `overlay` 抽屉 + scrim | `overlay-right` 抽屉 | 精简徽章/滑杆，保留步进与百分比 |
| Mobile（`≤640px`） | `44px` AppBar + `40px` 可滑 pill 条 | `overlay` 抽屉 | `bottom-sheet` | `40px` 底栏：精简左项 + `导航` + `属性` + `− / 适宽 / +`；`+` 按钮始终稳在 `stageRight - 4` 内 |

- **安全居中与双向平移**：所有可缩放画布严禁在溢出滚动容器上使用 `display: flex; justify-content: center;`（否则左侧溢出区域无法滚动到达）；统一使用 `margin: auto` + `width: max-content` 或 `display: block` 包裹层。
- **全格式 `适宽` 规范**：DOCX（原生 `fit-mode="width"`）、XLSX（`controller.setZoomScale(75)`）、PPTX（`usePptxDocument` + `PptxStage` 动态 `fitScale` + `refresh()`）、PDF（`PdfViewer` `default-zoom="fit-width"` + `min-zoom="0.3"` + `setZoom`/`setFitMode`）、OFD（按 `widthMm` 动态计算 `fitZoomPct`，无硬锁，移除 `max-width: 100%; overflow: hidden;` 裁切）。

---

## 3. Kubai Icons 全量盘点与机器校验映射表

- **完整机器校验映射**：[kubai-icon-migration-map.json](kubai-icon-migration-map.json)
  - `@lucide/vue`：**65 / 65**（`100%` 直映 `kubai-icons-vue/line`，仅 `Trash2` → `Trash`）
  - `@hugeicons/core-free-icons`：**150 / 150**（`135` 枚直映 `kubai-icons-vue/line` + `15` 枚映射至自绘 `office-custom`）
  - **单测守卫**：`tests/unit/kubai-icon-migration-map.test.mjs` 自动校验 24 个 allowlist 文件中全部导入符号无遗漏、无过期，且每一个 `kubaiExport` 真实存在于 `kubai-icons-vue/dist/line/index.d.ts`、每一个 `customName` 真实存在于 `office-custom-icons.ts`。
- **15 枚自绘办公缺口图标（`packages/vue-ui/src/icons/office-custom/`）**：
  - 边框子族（6）：`border-all`, `border-top`, `border-bottom`, `border-left`, `border-right`, `border-none`
  - 单元格与行列子族（9）：`cells`, `column-insert`, `column-delete`, `row-insert-above`, `row-insert-below`, `row-delete`, `merge-cells`, `split-cells`, `grid-off`
  - 严格遵循 `viewBox="0 0 24 24"`、`fill="none"`、`stroke="currentColor"`、`stroke-width: var(--office-icon-stroke, 1.65)`、`round` 端帽与折角、支持 `trigger="auto"` 并遵守减弱动效开关。
- **13 个内联 `<svg>` 文件处置**：
  - **迁入 Kubai / 统一注册表（5）**：`FileSystemFileIcon.vue`、`FileSystemFolderIcon.vue`、`DocxTextColorPicker.vue`、`XlsxBorderColorPanel.vue`、`XlsxSheetTabs.vue`。
  - **保留原生 SVG（画布渲染/标注/几何层，8）**：`OfficeRegionAnnotator.vue`、`dom-raster.ts`、`paragraph-lines.ts`、`XlsxDrawingLayer.vue`、`XlsxGridDomLayer.vue`、`PptxEditorStage.vue`、`PdfEditor.vue`、`OfdPageCanvas.vue`。
- **开源许可与归属**：已补充 `docs/upstream/licenses/kubai-icons-MIT.txt`、`docs/upstream/attribution.json` 与 `THIRD_PARTY_NOTICES.md`，并经 `node scripts/ci/verify-attribution.mjs` 校验。

---

## 4. 生产 Token 映射表（原型 `--rf-*` → 正式 `--office-*`）

> Stage 3A 落地时，所有新 Token 均声明在 `packages/vue-ui/src/styles/tokens.css` 与 `theme.css` 的 `[data-office-theme]` / `[data-office-app]` 作用域内（严禁污染 `:root`、`html`、`body`），并**同步更新 `docs/design/office-theme.md`** 以通过 `pnpm ui:docs`；业务组件 CSS 全部消费 Token 以确保 `pnpm lint:style` 0 新增违规。

| 原型 Token (`refine-tokens.css`) | 生产 Token (`tokens.css` / `theme.css`) | Light 基线 | Dark 基线 | 说明 |
|---|---|---|---|---|
| `--rf-hairline` | `--office-hairline` | `0.5px` | `0.5px` | 发丝线边框基准 |
| `--rf-chrome-bg` | `--office-chrome-bg` | `#f5f5f5` | `#18191b` | 顶栏 / Ribbon 框架底色 |
| `--rf-chrome-card` | `--office-chrome-card` | `#ffffff` | `#232528` | Ribbon 抬起卡片 / 激活态 |
| `--rf-chrome-card-hover` | `--office-chrome-card-hover` | `#f0f2f5` | `#2d3035` | 工具按钮悬停底 |
| `--rf-chrome-pressed` | `--office-chrome-pressed` | `#e5e8ec` | `#363a40` | 按压态底 |
| `--rf-chrome-rule` | `--office-chrome-rule` | `#d0d4da` | `#30343a` | Ribbon 下沿规则线 |
| `--rf-chrome-divider` | `--office-chrome-divider` | `rgb(0 0 0 / 11%)` | `rgb(255 255 255 / 11%)` | 组间竖分割线 |
| `--rf-canvas-bg` | `--office-canvas` | `#e9ebee` | `#26282c` | 文档画布外框底色 |
| `--rf-panel-bg` | `--office-panel-bg` | `#f8f9fa` | `#1c1e21` | 导航栏 / 检查器底色 |
| `--rf-panel-surface` | `--office-panel-surface` | `#ffffff` | `#232528` | 侧栏卡片与 Tab 栏面 |
| `--rf-paper-bg` | `--office-paper` | `#ffffff` | `#ffffff` | 纸张物理面 |
| `--rf-status-bg` | `--office-status-bg` | `#f3f4f6` | `#18191b` | 底部状态栏底色 |
| `--rf-status-rule` | `--office-status-rule` | `#c8cdd4` | `#32363c` | 状态栏上沿规则线 |
| `--rf-border-subtle` | `--office-border-subtle` | `#ebedf0` | `#2b2e33` | 弱分割线 |
| `--rf-border-strong` | `--office-border-strong` | `#c5cbd3` | `#454b54` | 强描边 / 标尺边 |
| `--rf-field-bg` | `--office-field-bg` | `#f4f5f7` | `#2b2e33` | 表单输入/分段控件底 |
| `--rf-field-bg-hover` | `--office-field-bg-hover` | `#eceef1` | `#33373e` | 表单控件悬停底 |
| `--rf-shadow-card` | `--office-shadow-card` | `0 1px 4px rgb(0 0 0 / 5%), 0 0 0 0.5px rgb(0 0 0 / 9%)` | `0 1px 4px rgb(0 0 0 / 35%), 0 0 0 0.5px rgb(255 255 255 / 11%)` | 抬起卡片阴影环 |
| `--rf-shadow-paper` | `--office-shadow-paper` | `0 4px 20px rgb(0 0 0 / 10%), 0 0 0 0.5px rgb(0 0 0 / 9%)` | `0 8px 28px rgb(0 0 0 / 50%), 0 0 0 0.5px rgb(255 255 255 / 12%)` | 纸张阴影环 |
| `--rf-shadow-pop` | `--office-shadow-pop` | `0 12px 36px rgb(0 0 0 / 18%), 0 0 0 0.5px rgb(0 0 0 / 10%)` | `0 16px 44px rgb(0 0 0 / 60%), 0 0 0 0.5px rgb(255 255 255 / 13%)` | 非模态弹层/抽屉阴影 |
| `--rf-shadow-float` | `--office-shadow-float` | `0 8px 24px rgb(0 0 0 / 14%), 0 0 0 0.5px rgb(0 0 0 / 10%)` | `0 10px 28px rgb(0 0 0 / 50%), 0 0 0 0.5px rgb(255 255 255 / 12%)` | 悬浮工具条阴影 |
| `--rf-icon-stroke` | `--office-icon-stroke` | `1.65` | `1.65` | Kubai Line 统一描边 |
| `--rf-icon-ink` | `--office-icon-ink` | `#4b525a` | `#c1c7cf` | 默认图标前景色 |
| `--rf-transition` | `--office-transition-fast` | `150ms cubic-bezier(0.4, 0, 0.2, 1)` | 同左 | 减弱动效时归零 |
| `--rf-accent` | `--office-app-accent` | 按 `[data-office-app]` | 按 `[data-office-app]`（AA 提亮） | 格式主强调色 |
| `--rf-accent-soft` | `--office-app-accent-soft` | 按 `[data-office-app]` | 按 `[data-office-app]`（22%–26%） | 格式强调软底 |
| `--rf-accent-ring` | `--office-app-accent-ring` | `rgb(... / 24%)` | 同左 | 焦点/激活环 |
| `--rf-zoom-track` | `--office-zoom-track` | `#adb3bc` | `#585f6a` | 缩放滑杆轨道 |
| `--rf-zoom-knob` | `--office-zoom-knob` | `#ffffff` | `#e6e8eb` | 缩放滑杆圆钮 |
| `--rf-zoom-knob-shadow` | `--office-zoom-knob-shadow` | `0 0 0 0.5px rgb(0 0 0 / 16%), 0 1px 3px rgb(0 0 0 / 24%)` | `0 1px 3px rgb(0 0 0 / 50%)` | 缩放圆钮阴影 |

---

## 5. 全量 6 个对外 Vue 包落地矩阵

| 包 | 现状 `.vue` 数 | Stage 3 落地要点 | 阶段 |
|---|---:|---|---|
| `@arcships/vue-ui` | 59 | 升级 `<OfficeIcon>` v2（`kubai-icons-vue` + 15 枚自绘图标）；落地 Design System v2 Tokens（含 `--office-hairline`）；新增 `OfficeRibbon`、`OfficeStatusBar`（含 `适宽` + 滑杆）、`OfficeInspectorPane`（docked / overlay-right / bottom-sheet）、`OfficeSelectionOverlay`（4 类选区）、`OfficeScreentip`；迁移 `FileSystem` / `CsvViewer` / `SchemaBuilder` / `ESignatureFields` / `BoundingBoxCitations` / `LayoutBlocks` / `DocumentSplits` / `SignaturePad` / `FileUpload` / `FileThumbnail` 图标至 Kubai | **3A** |
| `@arcships/vue-docx` | 30 | 接入 `OfficeRibbon` / `OfficeInspectorPane` / `OfficeStatusBar` / `OfficeSelectionOverlay(text\|object)`；动态标尺跟踪 `.docx-page-surface`；移动端原生 `fit-mode="width"`（`适宽` ↔ `200%`）与双向平移；迁入 `DocxTextColorPicker` 图标 | **3B** |
| `@arcships/vue-xlsx` | 29 | 接入 Green Ribbon / 多行公式栏 / `OfficeInspectorPane` / 实时聚合状态栏（移动端 `B2:D5` 不截断）；`controller.setZoomScale` 真实缩放与 `适宽`；迁入 `XlsxBorderColorPanel`（6 枚自绘边框）与 `XlsxSheetTabs` 图标 | **3B** |
| `@arcships/vue-pptx` | 9 | 编辑器接入 Vermilion Ribbon + 胶片缩略图 + 备注抽屉 + 右检查器 + 智能参考线 + `OfficeSelectionOverlay(object)` + 无头 `fitScale` 真缩放；`mode="present"` 升级为影院放映 HUD（激光笔/墨迹标注/黑白屏/16:9 微缩目录/演讲者视图/移动双层 Dock） | **3B** |
| `@arcships/vue-pdf` | 7 | 移除直接 `HugeIcon` 引用；接入绯红 Ribbon + `OfficeInspectorPane` + `OfficeStatusBar`（`min-zoom="0.3"`、`适宽`、`setZoom`/`setFitMode`/`rotateBy`）+ `#page-overlay` `OfficeSelectionOverlay(region)` | **3B** |
| `@arcships/vue-ofd` | 3 | 升级为一等公民外壳：接入 `OfficeThemeProvider` + 印章红 Ribbon + 多标签导航（含验签面板与多页切换）+ 右检查器 + 状态栏 + 动态 `fitZoomPct` 无锁真缩放与安全居中双向平移 | **3B** |

---

## 6. Stage 3A / 3B / 3C 执行与门禁演进手册

### 6.1 阶段切分与范围
- **Stage 3A（底座，`packages/vue-ui`）**：
  - 安装 `kubai-icons-vue@0.35.2` 至 `packages/vue-ui`；
  - 将 `office-custom-icons.ts` 与 Kubai 适配层迁入 `packages/vue-ui/src/icons/`，升级 `<OfficeIcon>` v2（保留向后兼容 Props/名称归一化）；
  - 将 `tokens.css` / `theme.css` 升级至 §4 Token 表，同步更新 `docs/design/office-theme.md`；
  - 沉淀共享 Chrome 原语（`OfficeRibbon`、`OfficeInspectorPane`、`OfficeStatusBar`、`OfficeSelectionOverlay`），同步更新 `docs/components/ui-component-map.md`；
  - 迁移 `vue-ui` 内部全部 Extend 组件图标至 `<OfficeIcon>`；
  - 验证 `pnpm --filter @arcships/vue-ui build`、`pnpm icons:check`、`pnpm lint:style`、`pnpm ui:docs`、`pnpm vue:purity`。
- **Stage 3B（5 格式包并行落地）**：
  - 按 `vue-docx`、`vue-xlsx`、`vue-pptx`、`vue-pdf`、`vue-ofd` 独立推进（可在 3A 完成后并行分派）；
  - 保持所有现有对外 **Props / Emits / `defineExpose` / CSS 入口（`style.css` / `theme.css`）100% 向后兼容**；
  - 各包删除对 `@hugeicons/core-free-icons` 的直接依赖与 `tests/icons/allowlist.json` 对应行。
- **Stage 3C（门禁收敛、基线重采与清理）**：
  - 移除 `apps/demo/src/refine-compare/` 与 `demo-prototype` 临时条目（或保留回归路由但改为消费 `@arcships/vue-ui` 的 `<OfficeIcon>`）；
  - 从 `packages/vue-ui` 及根目录移除 `@lucide/vue` 与 `@hugeicons/core-free-icons` 依赖；
  - 将 `scripts/ci/icon-allowlist.mjs` / `verify-icons.mjs` 收敛为 **`kubai-icons-vue` 单轨**，同步更新 `docs/design/icon-policy.md`；
  - 更新 `tests/style/component-style-baseline.json` 与 `parity-literal-allowlist.json`（只缩不增，0 new）；
  - 运行并审批 4 视口视觉基线：`pnpm ui:baseline capture --approve --reviewer <handle> --issue <#nnn> --reason "..."`；
  - 全量通过：`pnpm typecheck`、`pnpm build`、`pnpm lint:style`、`pnpm icons:check`、`pnpm ui:docs`、`pnpm vue:purity`、`node scripts/ci/verify-attribution.mjs`、`pnpm test:unit`、`pnpm test:component`、`pnpm test:a11y`、`pnpm test:consumer`。

# Portal & Demo Studio 精工视觉与交互规范（Craft Spec）

> **作用域声明**：本规范仅约束 `apps/demo/src/site/**`（官网 Portal 与 Studio 演示外壳）及其所承载的 9 个交互式演示页布局。它**不**修改也不污染 `packages/vue-ui` 的 `--office-*` 控件库 Token 命名空间，与 [Design System v2 定稿规范](ui-refine-genoffice-kubai-plan.md) 互补并行。

---

## 1. 材质与色彩体系（Material & Surface Palette）

官网与演示工作台采用克制的双极建筑材质：**Obsidian Silk（深色曜石丝绸）** 与 **Warm Alabaster（浅色暖雪花石膏）**，仅通过五种 **Mineral Editorial（矿物编辑色）** 标识 Office 文档格式，杜绝霓虹高饱和色噪。

### 1.1 Portal 核心表面与层级

| 语义角色 | CSS Token | Dark: Obsidian Silk | Dark OKLCH | Light: Warm Alabaster | Light OKLCH |
|---|---|---|---|---|---|
| 主画布底色 | `--site-bg` | `#09090b` | `oklch(0.141 0.004 285.8)` | `#fafaf8` | `oklch(0.985 0.003 106.4)` |
| 抬升容器 | `--site-bg-elevated` | `#101012` | `oklch(0.174 0.004 286.0)` | `#f3f3f0` | `oklch(0.963 0.004 106.5)` |
| 卡片表面 | `--site-surface` | `#161619` | `oklch(0.202 0.006 285.9)` | `#ffffff` | `oklch(1.000 0.000 89.9)` |
| 卡片悬停面 | `--site-surface-hover` | `#1d1d21` | `oklch(0.232 0.008 285.8)` | `#f1f1ee` | `oklch(0.957 0.004 106.5)` |
| 次级底面 | `--site-surface-subtle` | `#121215` | `oklch(0.184 0.006 285.8)` | `#f5f5f2` | `oklch(0.969 0.004 106.5)` |
| 代码块背景 | `--site-code-bg` | `#0c0c0e` | `oklch(0.155 0.004 285.9)` | `#f4f4f1` | `oklch(0.966 0.004 106.5)` |
| 代码块顶栏 | `--site-code-header` | `#111114` | `oklch(0.179 0.006 285.8)` | `#ecece8` | `oklch(0.942 0.005 106.5)` |
| 导航毛玻璃底 | `--site-nav-bg` | `rgba(9, 9, 11, 0.82)` | — | `rgba(250, 250, 248, 0.84)` | — |
| 模态遮罩 | `--site-overlay-bg` | `rgba(6, 6, 8, 0.72)` | — | `rgba(17, 17, 19, 0.36)` | — |
| 架构网格细线 | `--site-grid-line` | `rgba(255, 255, 255, 0.07)` | — | `rgba(20, 20, 22, 0.075)` | — |
| 强调网格线 | `--site-grid-line-strong` | `rgba(255, 255, 255, 0.135)` | — | `rgba(20, 20, 22, 0.145)` | — |
| 顶部高光镜线 | `--site-specular` | `rgba(255, 255, 255, 0.065)` | — | `rgba(255, 255, 255, 0.85)` | — |

### 1.2 文字层级与 WCAG 对比度基线

| 语义角色 | CSS Token | Dark Hex (vs `#09090b` / `#161619`) | Light Hex (vs `#fafaf8` / `#ffffff`) | 使用约束 |
|---|---|---|---|---|
| 标题与主交互文字 | `--site-text` | `#f4f4f6` (`18.11:1` / `16.44:1`) | `#111113` (`18.05:1` / `18.86:1`) | AAA |
| 正文阅读文字 | `--site-text-prose` | `#c6c6ce` (`11.72:1` / `10.64:1`) | `#2b2b30` (`13.48:1` / `14.08:1`) | AAA |
| 次级说明与辅助元数据 | `--site-text-secondary` | `#8c8c96` (`5.97:1` / `5.42:1`) | `#5c5c64` (`6.34:1` / `6.62:1`) | AA（正文安全） |
| 弱化装饰与快捷键提示 | `--site-text-muted` | `#5f5f6a` (`3.16:1` / `2.86:1`) | `#82828c` (`3.64:1` / `3.80:1`) | 仅用于非关键标签/图标/分隔符 |
| 反白前景 | `--site-text-invert` | `#09090b` | `#fafaf8` | 搭配 `--site-primary-bg` 使用 |
| 实体主按钮底色 | `--site-primary-bg` | `#f4f4f6`（悬停 `#e2e2e7`） | `#111113`（悬停 `#27272b`） | 雕塑感实体按键 |

### 1.3 五格式 Mineral Editorial 强调色

所有格式色统一经由 `formatAccentColor()` 返回 CSS 变量引用（`var(--fmt-*)`），确保主题切换时 SVG、边框、文字与柔光即时联动。

| 格式 | Token | Dark Hex | Dark OKLCH | Dark 对比度 (bg / surface) | Light Hex | Light OKLCH | Light 对比度 (bg / surface) |
|---|---|---|---|---|---|---|---|
| DOCX | `--fmt-docx` | `#6495f5` | `oklch(0.679 0.152 262.6)` | `6.78:1` / `6.16:1` | `#2858bd` | `oklch(0.488 0.168 262.7)` | `6.24:1` / `6.52:1` |
| XLSX | `--fmt-xlsx` | `#39b588` | `oklch(0.694 0.128 164.7)` | `7.71:1` / `7.00:1` | `#177858` | `oklch(0.511 0.100 165.2)` | `5.20:1` / `5.43:1` |
| PPTX | `--fmt-pptx` | `#e4874b` | `oklch(0.712 0.136 51.7)` | `7.45:1` / `6.76:1` | `#c2571d` | `oklch(0.583 0.153 44.8)` | `4.30:1` / `4.49:1` |
| PDF | `--fmt-pdf` | `#df6c70` | `oklch(0.668 0.144 19.6)` | `6.17:1` / `5.60:1` | `#be343b` | `oklch(0.537 0.174 22.7)` | `5.37:1` / `5.61:1` |
| OFD | `--fmt-ofd` | `#d45c7d` | `oklch(0.634 0.154 5.4)` | `5.33:1` / `4.84:1` | `#a5244a` | `oklch(0.482 0.165 9.1)` | `6.81:1` / `7.12:1` |

- 柔底色（`--fmt-*-soft`）：Dark `12%` alpha；Light `9%` alpha。
- 细边框（`--fmt-*-border`）：Dark `36%` alpha；Light `30%` alpha。
- 微光晕（`--fmt-*-glow`）：Dark `22%` alpha；Light `15%` alpha。
- PPTX 浅色强调色 `#c2571d` 用于图标/标签/边框时对比充足（`4.30:1–4.49:1`），若作为极小正文需配合中性底色或加深墨度。

### 1.4 Demo Studio 制图台画布（Drafting-Table Framing）

演示路由外层 `.ds-page` 使用温润低反差的制图台画布托举 `0.5px` 发丝线编辑器舞台 `.ds-stage`，形成清晰的空间景深：

| 属性 | Light (`:root`) | Dark (`:root[data-theme="dark"]`) |
|---|---|---|
| 画布外框底色 `--ds-frame-bg` | `oklch(0.966 0.002 90)` | `oklch(0.132 0.002 260)` |
| 舞台外边距 `.ds-page` | `8px 10px 10px`（窄屏 `6px 6px 8px`） | 同左 |
| 全视口舞台高度 `.ds-page--full .ds-stage` | `calc(100dvh - 64px)`（`min-height: 600px`） | 同左 |
| 舞台抬升阴影 `--ds-stage-shadow` | `0 1px 2px rgb(0 0 0 / 0.03)` | `0 1px 3px rgb(0 0 0 / 0.28)` |
| 格式色 `--ds-fmt-*` | 与上表 Light OKLCH 完全同步 | 与上表 Dark OKLCH 完全同步 |

---

## 2. 严格内容控制与文案预算（Content Control & Copy Budgets）

所有官网与演示导航文案必须遵循「零孤字换行、零重复 Chrome 标签、单行可扫描」原则。

| 界面槽位 | 中文预算（CJK） | 英文预算（EN） | 排版与禁止项 |
|---|---|---|---|
| Portal 顶栏导航项 | `≤ 4` 字 | `≤ 12` 字符 | 单行 `white-space: nowrap` |
| Studio 顶栏切换器标题 | `≤ 10` 字 | `≤ 22` 字符 | 配 Kubai `layered` 图标；禁止重复显示 6 点格式轨 |
| Studio 顶栏动作按钮 | `≤ 4` 字 / 仅图标 | `≤ 12` 字符 / 仅图标 | 图标按钮固定 `28×28px` 并提供 `title` 与 `aria-label` |
| Hero 主标题 | `≤ 18` 字 | `≤ 44` 字符 | 均衡断行，禁止末尾单字孤行 |
| Hero 副标题 | `≤ 42` 字 | `≤ 110` 字符 | 最多 2 行 |
| Bento 卡片标题 | `≤ 10` 字 | `≤ 24` 字符 | 单行展示 |
| Bento 卡片描述 | `≤ 26` 字 | `≤ 62` 字符 | 控制在 1–2 行，避免高度不齐 |
| Demos 目录页副标题 | `≤ 20` 字 | `≤ 52` 字符 | 单行收口 |
| Demos 目录卡片简介 | `≤ 19` 字 | `≤ 46` 字符 | 严格 1 行；底部使用等宽包名替代重复的「打开演示」 |
| Docs 右侧目录栏（TOC） | 栏宽 `248px` | 栏宽 `248px` | 杜绝中文单字折行孤字 |
| Docs 表格 `@arcships/*` 包名 | 原样等宽展示 | 原样等宽展示 | `white-space: nowrap; word-break: normal;` 禁止断词 |
| Footer 底部状态标签 | 单行版本与定位 | 单行版本与定位 | 移除高对比度彩虹圆点，使用安静等宽文本 |

---

## 3. 组件规格与最佳呈现形式（Component Specification）

| 组件 | 尺寸 / 布局 | 视觉特征与最佳呈现形式 |
|---|---|---|
| **Portal Navbar** | 高度 `68px`（`--site-nav-height`），`1408px` 中心线框 | `var(--site-nav-bg)` 毛玻璃 + `1px` 底细线；品牌六边形引用 `var(--fmt-docx)`；下拉箭头随展开状态弹簧旋转 `180°` |
| **Studio Unified Bar** | 高度 `46px`，`z-index: 200` | 移除旧版 6 点格式栏与独立 `.ds-bar`；通过 `studioActionsTarget` 与 Vue `<Teleport>` 将演示页 `#actions` 注入统一顶栏，垂直工作区净增 `38px`；独立挂载无 `SiteNavbar` 时自动回退为紧凑 `.ds-bar` |
| **Switcher Popover** | `z-index: 210`，左上原点缩放 | 使用 `<Transition name="site-pop">`，当前激活项高亮并配对勾；项前渲染 `<OfficeIcon icon-style="layered" />` |
| **Search Modal** | 居中浮层，遮罩模糊 | 使用 `<Transition name="site-modal">` 与 `<Teleport to="body">`；搜索结果使用 `<OfficeIcon>`（演示项 `layered`，文档/包项 `line`）替代纯圆点 |
| **Sculptural Solid Buttons** | Portal 主按钮 / Studio `.ds-btn`（高 `28px`，图标款 `.ds-btn--icon` 宽 `28px`） | 实体高对比色块（`--site-primary-bg` / `--primary`）配细微顶部镜线与 `:active { transform: scale(0.975) }` 按压阻尼 |
| **Install Tabs** | 单行紧凑命令条 | 移除冗余 `bash` 标签行；复制按钮图标切换使用 `<Transition name="site-icon-pop" mode="out-in">` |
| **Bento Cards** | `1px` 网格分割线，顶部高光微光 | 内嵌矢量与微交互插图统一绑定 `var(--fmt-*)` 矿物色；体积光束去饱和（`saturate(0.65)`）保持克制编辑感 |
| **Directory Cards** | 等高响应式网格，类目切换带过渡 | 底部左置等宽 `@arcships/*` 包名，右置悬停滑移箭头；类目切换使用 `<Transition name="site-fade-slide" mode="out-in">` |
| **Segmented Controls (`.ds-seg`)** | 高 `28px`，内边距 `2px`，圆角 `7px` | 柔和底槽 + 抬起激活白/黑胶囊；点击带 `scale(0.975)` 触感回弹 |
| **Toggles (`.ds-toggle`)** | 轨道 `28×16px`，圆点 `11px` | 无原生 OS 复选框；圆点切换使用 `--ease-spring` 与 `--dur-fast` |
| **Docs Prose / Outline / Callouts** | 右侧大纲栏 `248px` | Callout 表面同步 Obsidian Silk / Warm Alabaster 矿物色调；包名列禁止中段折行；PDF 实时演示卡统一使用 `file-pdf` 图标 |

### 图标铁律
`apps/demo/src/site/**` 与全部演示外壳必须仅通过 `@arcships/vue-ui` 的 `<OfficeIcon />` 渲染图标，严禁直接导入 `kubai-icons-vue` 或 `lucide-vue-next`。

---

## 4. 编排动效规范（Choreographed Motion Specification）

动效 Token 与无作用域 Vue `<Transition>` 原语统一定义于 [`apps/demo/src/site/site-motion.css`](../../apps/demo/src/site/site-motion.css)，并同时被 `site-tokens.css` 与 `demo-shell.css` 引入。

### 4.1 缓动曲线与时长标尺

| Token | 值 | 适用场景 |
|---|---|---|
| `--ease-out-expo` | `cubic-bezier(0.16, 1, 0.3, 1)` | 面板入场、页面错落显现 |
| `--ease-spring` | `cubic-bezier(0.22, 1, 0.36, 1)` | 弹出缩放、开关滑块、图标切换、按钮按压回弹 |
| `--ease-swift` | `cubic-bezier(0.2, 0, 0, 1)` | 快速离场与微状态收束 |
| `--dur-micro` | `130ms` | 按钮/分段切换/颜色反馈 |
| `--dur-fast` | `180ms` | 开关滑块、抽屉与 Tab 切换 |
| `--dur-base` | `260ms` | 中等浮层与模态容器 |
| `--dur-slow` | `440ms` | 首屏与区块 `.site-reveal-up` 错落入场 |

### 4.2 Vue `<Transition>` 原语清单

| 过渡名 | 进场 / 离场时长 | 位移与形变参数 | 适用组件 |
|---|---|---|---|
| `site-pop` | `170ms` / `120ms` | `opacity: 0` + `translateY(-4px) scale(0.975)`，`transform-origin: top left` | 下拉菜单、版本菜单、Studio 切换器 |
| `site-modal` | `220ms` / `150ms` | 遮罩淡入淡出 + `.ssm-panel` `translateY(-8px) scale(0.97)` | 全局搜索弹窗 |
| `site-drawer` | `180ms` / `120ms` | `opacity: 0` + `translateY(-6px)` | 移动端导航抽屉 |
| `site-fade-slide` | `180ms` / `120ms` | `opacity: 0` + `translateY(5px)` | QuickStart 面板、生态说明、目录筛选网格 |
| `site-icon-pop` | `150ms` / `150ms` | `opacity: 0` + `scale(0.72)`（`var(--ease-spring)`） | 复制按钮 `copy → check` 图标切换 |

### 4.3 错落显现与 Kubai 悬停微动
- `.site-reveal-up` 驱动 `site-reveal-up` 关键帧（`translateY(10px) → 0`，`both` 填充模式），通过行内 `--stagger-delay` 控制节奏。
- 交互入口上的 `<OfficeIcon />` 可按语义启用 `trigger="hover"`（例如顶栏切换、演示卡片与按钮）。

### 4.4 减弱动效（`prefers-reduced-motion: reduce`）
在系统开启减弱动效时，全局将上述所有过渡原语、`.site-reveal-up`、`.site-portal *` 与 `.ds-page *` 的 `animation-duration` / `transition-duration` 折叠为 `0.01ms`，并将延迟归零；同时强制 `.site-reveal-up` 维持 `opacity: 1; transform: none;`，绝不因跳过动画而隐藏内容。

---

## 5. 治理与验收清单

- [ ] 所有官网/外壳组件均未硬编码旧版霓虹色值（`#3B82F6`、`#10B981`、`#F97316`、`#EF4444`、`#E11D48`）。
- [ ] 所有图标均经 `<OfficeIcon />` 渲染，`pnpm icons:check` 通过。
- [ ] `DemoStageShell.vue` 在 `studioActionsTarget` 存在时不渲染 `.ds-bar`，且 `fileName`（含 `fileNameTestId`）与 `#meta` 保留于 `.ds-sr-only` 中供无障碍与测试定位。
- [ ] 独立渲染无 `SiteNavbar` 时，`.ds-bar` 回退栏完整可用。
- [ ] Light / Dark 双主题与窄屏（`≤640px`）下无横向溢出、无孤字折行、对比度达标。

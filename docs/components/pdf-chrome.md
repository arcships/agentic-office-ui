# PDF viewer / surface chrome（#162）

> 状态：已实现（issue #162）。`PdfViewer` 的默认 toolbar 行是 Extend
> `PDFViewerToolbar` 的逐像素复刻；PDF 额外的 layout、首/末页、上/下一页、文件名、
> 下载和打印命令收进右侧 `⋯` actions 菜单。缩略图/大纲侧栏、空/加载/错误/加密状态、
> 文本选择浮层、链接 hover card、批注对话框和状态栏继续使用共享 chrome。
>
> 视觉基准：`tools/extend-reference/src/vendor/extend/pdf-toolbar.tsx`（Extend UI
> `apps/v4/components/extend/pdf-viewer.tsx`，固定 commit
> `70fe70c6f1e1eee53954c6923f3d9f583557a57e`）。默认行没有 Tailwind：
> `PdfViewerToolbar.vue` 用专用 CSS 回到上游 computed 尺寸。

## 1. 默认 toolbar 行（与上游一致）

左侧：

- sidebar toggle（`SidebarLeftIcon`，28px 按钮 / 16px 图标）；
- `Page` 文本、页码按钮（原生 input 透明覆盖，可输入/↑/↓/Home/End）、`of N`。

右侧：

- rotate counterclockwise + rotate clockwise（`showRotateControls` 时，
  `RotateClockwiseIcon`，第二个水平镜像）；
- 1×16 separator；
- zoom out、104px zoom select、zoom in（`CircleMinusIcon` / `CirclePlusIcon`）；
- 1×16 separator；
- search 按钮（`Search01Icon`，点击打开搜索浮层）；
- 1×16 separator；
- `⋯` actions 按钮（`MoreHorizontalIcon`）。

图标全部来自 `@hugeicons/core-free-icons`，由 `@arcships/vue-ui` 的 `HugeIcon`
渲染；尺寸 16px，chevron 在 <640px 为 18px，和上游 `sm:` 变体一致。

### 尺寸合同

| 项目 | 值 | 来源 |
|---|---|---|
| toolbar | `min-height: 48px`、`padding: 8px 12px`、`gap: 8px`、1px 底边 | Extend `min-h-12 px-3 py-2 gap-2 border-b` |
| 根字号/行高 | 16px / 24px | Extend toolbar 根节点 |
| 左侧组 | `gap: 8px` | `gap-2` |
| 右侧组 | `gap: 4px`、`justify-end` | `gap-1` |
| icon button | 28×28（<640px 为 32×32），radius 10px，ghost hover 4% accent | `size-icon-sm` / `sm:size-7` |
| 页码按钮 | 文本宽 + 18px padding + 2px border；<640px 字号 16/24、按钮 32px | `size-sm` / `sm:h-7` |
| zoom select | 104×28（<640px 高 32px），padding 0 9px，chevron 16px（<640px 18px） | `w-[104px] min-w-[104px] size-sm` |
| separator | 1×16，左右 margin 4px | `mx-1 h-4` |
| disabled | 每个控件 opacity 0.64，shadow/edge 关闭 | `disabled:opacity-64` |

页码输入使用透明原生 input 覆盖在可见文本上：默认状态与上游按钮逐像素一致，
同时保留 `pdf-page-input` 的 fill/Enter 和 `value` 合同。zoom 使用可见 trigger +
透明原生 `<select>` 覆盖，保留 `select_option("2")` 的分数值合同。

## 2. `⋯` actions 菜单

默认不渲染（因此不影响像素对照），点击 `pdf-actions` 后显示：

| 菜单项 | test id | 说明 |
|---|---|---|
| 文件名 | — | 只读 label |
| layout: continuous / single / spread | `pdf-page-layout`（group）、`pdf-page-layout-continuous` 等 | 保留 `update:pageLayout` |
| previous / next page | `pdf-previous-page`、`pdf-next-page` | 保留翻页命令 |
| first / last page | `pdf-first-page`、`pdf-last-page` | 保留首/末页命令 |
| print | `pdf-print` | 打印全部页面快照 |
| download | `pdf-download` | 使用已验证字节 |

菜单关闭时不渲染，`pdf-download`/`pdf-print` 等仍保留原 test id；测试需要先点击
`pdf-actions` 再操作。文档加载错误或控件禁用时 actions 按钮 disabled。

## 3. 侧栏、状态和浮层

| PDF 区域 | 共享组件 |
|---|---|
| 缩略图/大纲侧栏 | `DocumentViewerSidebar`（160px，inline/overlay auto，PDF 使用 `flush` 让缩略图列表拥有整条 rail） |
| 侧栏骨架 | `DocumentViewerSidebarSkeleton`（`variant="thumbnail"`：上游 80×112 页面占位 + 40×12 标签） |
| 空 / 加载 / 错误 / 加密 | `OfficeEmptyState` / `OfficeLoadingState` / `OfficeErrorState` |
| 可见状态栏 | `OfficeStatusBar`（`show-status-bar`，默认关闭） |
| 文本选择浮层 | `OfficePopover` + `OfficeButton`（浏览器，fixed 锚点） |
| 链接 hover card | `OfficePopover`（link 批注，显示 URL 或目标页） |
| 批注详情 | `OfficeDialog`（`show-annotation-dialog`，默认关闭） |
| 表单字段提示 | `OfficeTooltip`（`PdfFieldTooltip`，浏览器 only） |

`PdfSurface` 默认仍是最小嵌入 Surface：宿主拥有搜索/缩放/翻页控件。自 #172 起它增加可选
`showToolbar`（默认 `false`）；开启后在页面区上方复用同一个 `PdfViewerToolbar`，命令接到
Surface 自己的状态。状态、侧栏和可选 `OfficeStatusBar` 与查看器使用同一套组件。

### 3.1 `PdfSurface` 可选 toolbar（#172）

- `showToolbar="true"` 时渲染 `PdfViewerToolbar`（`data-testid="pdf-toolbar"`、`role="toolbar"`），
  行结构、尺寸、test id 与 viewer 完全一致；默认 `false` 时 DOM 与像素足迹不变。
- 页码、上一/下一/首/末页 → `scrollToPage()`；zoom → Surface `zoom`（受控时仍只发
  `update:zoom`）；rotate → `rotation`；侧栏 toggle → `navOpen` / `showThumbnails`；
  search → Surface `searchState` / `searchStateChange`；download → 已验证字节；
  print → 浏览器打印（`beforeprint` 仍会栅格化全部页面）。
- layout 是唯一没有 Surface 等价物的命令。`PdfSurface.pageLayout` 仍是宿主控制的 prop，
  本 issue 不新增 `update:pageLayout`，所以三个 layout 菜单项渲染为 disabled，并带
  `data-layout-disabled="true"`；宿主改布局仍通过 `pageLayout` prop。
- 窄容器不新增溢出规则：toolbar 继续使用 `flex-wrap: wrap` 的两组布局，390px 时换行到
  多行；`DocumentViewerSidebar` 在 <768px 自动 overlay。搜索/actions 未打开时，toolbar 的
  `Escape` 转发给 Surface 关闭 overlay 侧栏。
- `showToolbar` 同时启用 Surface 的 `Ctrl/Cmd + F`（打开并聚焦 toolbar 搜索框）；默认关闭时
  Surface 键盘映射不变。

### #199 路由对齐后的默认值

`PdfViewer` 的默认状态现在与上游 `PDFViewer` 一致：缩略图侧栏从关闭开始（工具栏
toggle 仍可打开），可选状态栏默认不渲染（`showStatusBar` 仍是 host opt-in），页面画布使用
`bg-muted/30` 等价 surface，页面位图带 0.35px softening，暗色不反相，窄容器下滚动内容
仍保持 24px padding。`PdfSurface` 是独立的最小 Surface，本 issue 未改变它的默认值；它的
`showThumbnails` 仍默认 `true`，`showStatusBar` 仍默认 `false`。公共 props、事件、test id
和 `expose` 方法没有变化。

## 4. 保留的公共合同

连续/单页/双页、对页渲染、缩略图跟随可见页、outline 键盘树、页标签、搜索命中导航、
旋转、缩放锚点、拖选/双击选词/复制、文本层、打印全页快照、拖放导入、URL policy、
诊断事件和 `expose` 方法均未改变。新增 props 均为可选：

| 组件 | 新增可选 prop | 默认 | 说明 |
|---|---|---|---|
| `PdfViewer` | `showPrint` | `true` | actions 菜单打印项 |
| `PdfViewer` | `showStatusBar` | `false` | 可见 `OfficeStatusBar` |
| `PdfSurface` | `showStatusBar` | `false` | 可见 `OfficeStatusBar` |
| `PdfSurface` | `showAnnotationDialog` | `false` | 点击批注打开 `OfficeDialog` |
| `PdfSurface` | `showToolbar` | `false` | 复用 `PdfViewerToolbar`；layout 组 disabled（#172） |

新增消息键（en / zh-CN）：`pdf.viewer.print`、`pdf.viewer.moreActions`、
`pdf.viewer.rotateCounterclockwise`、`pdf.viewer.passwordRequired`、
`pdf.viewer.selectionActions`、`pdf.viewer.copySelection`、
`pdf.viewer.copiedSelection`、`pdf.viewer.linkActions`、`pdf.viewer.openLink`、
`pdf.viewer.annotationDetails`。

## 5. Extend 像素对照

```bash
pnpm ui:parity -- --only pdf-toolbar
pnpm ui:parity -- --only pdf-sidebar
```

PDF toolbar：**PASS — 40/40**（1440×900、1280×720、768×1024、390×844 × light/dark ×
default/hover/focus/active/disabled），`diffRatio 0.0`、`maxChannelDelta 0`。

PDF sidebar：**PASS — 24/24**（1440/1280/768/390 × light/dark × open/closed/skeleton），
`diffRatio 0.0`、`maxChannelDelta 0`；几何全部通过。两侧都是 160px rail、四页
600×800 PDF、同一缩略图 PNG、数字页标签、active page 1；1440/1280/768 走 inline，
390 走 overlay；closed 状态比较隐藏后的空 rail，skeleton 比较上游骨架。

为达到该结果，参考与 subject 使用同一组 fixture 值；subject 直接渲染生产组件
`PdfViewerToolbar` 和 PdfViewer 使用的 `DocumentViewerSidebar` + `PdfThumbnailStrip`，
而不是加载真实 PDF。

未修改阈值。

## 6. 截图 story

`scripts/ci/capture-pdf-chrome.py`（`pnpm test:pdf:chrome`）在进程内启动
`apps/demo/dist`，覆盖 390x844 / 768x1024 / 1440x900 × light/dark，驱动真实
`#/pdf-viewer` 与 `#/pdf-surface`：

- 断言 toolbar ≥48px、无横向溢出、不覆盖页面；
- 断言侧栏 160px、inline/overlay、关闭后内容不平移、缩略图仍在；
- 断言 toolbar 可见控件（页码/缩放/旋转/search/actions）有可访问名称；
- 连续/单页/双页各截一张 viewer 和 toolbar；
- 断言可见状态栏位于页面下方且不覆盖页面；
- coarse pointer 下 10 个可见控件 ≥44px。

最近一次结果：6/6 通过，0 console error；产物在 `output/pdf-chrome/`。
触摸 profile：1440 48px、768 61px（44px 命中区）、390 161px（4 行）；非触摸
parity/桌面测量为 1440/768 48px、390 125px。侧栏在窄容器为 overlay，1440 为
inline；状态栏 32px；coarse pointer 下 10 个可见控件均 ≥44px。

`PdfSurface.showToolbar` 复用同一个 `PdfViewerToolbar`，截图 story 的 `#/pdf-surface`
分支仍覆盖默认 host-toolbar 版本；Surface toolbar 的 390px 换行合同由 §5 的 L1
`pdf-toolbar` parity 与 `tests/component/pdf-surface-toolbar.test.mjs` 覆盖。

`PdfEditor`（#250）不复用 viewer toolbar：它按上游 `pdf-editor.tsx` 渲染 48px 工具栏 +
45px ribbon（390 为 97px 工具栏 + 49px ribbon），默认 annotate/fit-width、左右面板关闭。
L2 `/pdf-editor` 与参考路由的 chrome/geometry/console 门禁见
[`docs/design/pdf-editor-route-parity-250.md`](../design/pdf-editor-route-parity-250.md)。

### `PdfEditor` chrome（#287）

- Search 与 More 通过 body portal + fixed 定位渲染，不再被 toolbar 的横向
  scroller 裁剪；搜索 288×102/110，More 240×494/598，包含完整文件菜单、
  Page layout 单选项和 Keyboard shortcuts。
- Zoom 改为页面内 listbox：Fit page / Fit width / Automatic + 9 个 preset，
  当前非 preset 值追加在末尾；弹出层 123×374 / 134×426。
- 左栏使用 icon tabs 和 `PdfViewer` 暴露的真实页面缩略图（124×170 卡、
  108×146 图片井、182px 行距）；右栏使用 icon tabs，Properties 显示
  “Nothing selected” 空态，Sign/Forms/Redact 使用对应动作/空态。
- Properties/shortcuts 为 body portal 对话框：512×699 / 448×670，390 下
  满宽贴底并纵向排列 footer 按钮。
- 页码按钮切换到内联输入，aria-label 含当前页；输入获得参考 focus ring。
- 14 状态矩阵全部 6/6 same-size；默认状态 0% changed pixels。证据：
  [implementation-287.md](../testing/pdf-editor-study/implementation-287.md)。

## 7. 验证

```bash
pnpm --filter @arcships/vue-pdf build
node --test --test-concurrency=1 tests/component/pdf-chrome.test.mjs
node --test --test-concurrency=1 tests/component/pdf-surface-toolbar.test.mjs
node --test --test-concurrency=1 tests/component/pdf-navigation-aids.test.mjs
node --test --test-concurrency=1 tests/component/pdf-view-modes.test.mjs
node --test --test-concurrency=1 tests/component/pdf-page-lifecycle.test.mjs
node --test --test-concurrency=1 tests/component/pdf-surface-lazy-render.test.mjs
node --test --test-concurrency=1 tests/component/pdf-object-selection.test.mjs
node --test --test-concurrency=1 tests/component/viewer-keyboard.test.mjs
node --test --test-concurrency=1 tests/component/viewer-print-theme.test.mjs
node scripts/ci/verify-test-registration.mjs
node scripts/ci/verify-public-api.mjs
node scripts/ci/verify-docs.mjs
node scripts/ci/verify-attribution.mjs
```

已知既有失败（不在本 issue 范围内，base 分支同样失败）：
`tests/component/vue-components.test.mjs` 的
`PdfSurface exposes the unified controlled object/region reference contract`、
`tests/component/office-a11y.test.mjs` 的 XLSX context-menu `role="menu"` 断言、
`tests/component/i18n-source.test.mjs` 的 `labels.ts` / DOCX toolbar 两个基线、
`file-drop-import` 的 PPTX `Element is not defined`、`touch-interactions` 的 XLSX
`@media (pointer: coarse)` 断言。

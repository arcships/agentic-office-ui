# XLSX 使用指南

`XlsxViewer` 接收一个 `XlsxViewerController`。控制器负责文件、工作表、选区、编辑命令和历史记录；组件负责界面。

支持 `.xlsx`、`.xls`、`.xlsb`、`.xlsm`、`.xltx`、`.xltm` 和 `.csv`。XLSB 会按需转换为内存 XLSX 后进入现有解析链路；宏工作簿和宏模板只读取表格内容，不执行 VBA；模板按普通工作簿打开。

```vue
<script setup lang="ts">
import { useXlsxViewerController, XlsxViewer } from "@arcships/vue-xlsx"
import "@arcships/vue-xlsx/style.css"

const props = defineProps<{ bytes: ArrayBuffer }>()
const controller = useXlsxViewerController({
  file: props.bytes,
  fileName: "workbook.xlsx",
})
</script>

<template>
  <XlsxViewer
    :controller="controller"
    height="720px"
    :read-only="false"
    @cell-double-click="onCellDoubleClick"
  />
</template>
```

常用属性：

| 属性 | 类型 | 默认值 | 说明 |
|---|---|---|---|
| `controller` | `XlsxViewerController` | 必填 | 查看器控制器 |
| `height` | `string` | `100%` | 查看器高度 |
| `minHeight` | `string \| number` | 无 | 可选最小高度（数字按 px）；不传时组件不设置最小高度 |
| `readOnly` | `boolean` | `false` | 禁止编辑 |
| `chromeVariant` | `string` | `"viewer"` | chrome 组合：`"viewer"`（`/xlsx-viewer` 的 app 行、ribbon、公式栏）或 `"editor"`（上游 `EditorToolbar` 组合，见下文） |
| `showDefaultToolbar` | `boolean` | `true` | 默认工具栏 |
| `showRibbon` | `boolean` | `true` | 功能区 |
| `showFormulaBar` | `boolean` | `true` | 公式栏 |
| `showImages` | `boolean` | `true` | 图片和绘图对象 |
| `showSheetTabs` | `boolean` | `true` | 底部工作表标签条 |
| `showSheetActions` | `boolean` | `false` | 标签条上的上一张/下一张、新增/删除按钮；宿主扩展 |
| `enableSheetManagement` | `boolean` | `false` | 拖拽排序、标签右键菜单、双击重命名和隐藏工作表入口；宿主扩展 |
| `showScrollbar` | `boolean` | `true` | 标签条滚动时显示与上游一致的临时横向滚动条 |
| `showSingleSheetTabs` | `boolean` | `false` | 单工作表工作簿仍显示一个标签；默认与上游一致不显示标签条 |
| `showStatusBar` | `boolean` | `true` | 底部选择状态栏 |
| `activeTabIndex` | `number` | 无 | 受控的活动标签下标；不传时由控制器持有 |
| `showUpload` | `boolean` | `false` | 上传入口 |
| `getCellStyle` | `function` | 无 | 按单元格补充样式 |
| `renderMode` | `string` | `"canvas"` | 网格渲染模式：`"canvas"`（默认）或 `"dom"`；`dom` 把可视窗口渲染为真实单元格元素 |
| `locale` | `string` | `"en"` | 界面文案与数字/日期默认区域；内置 `"en"`、`"zh-CN"` |
| `documentLocale` | `string` | 跟随 `locale` | 单独覆盖数字/日期区域 |

事件包括 `cellDoubleClick`、`upload`、`fileDrop`、`update:readOnly`、`toggleTheme`、`pivot`、`tabChange`、`update:activeTabIndex`、`load-deferred`、`deferred-resumed` 和 `deferred-cancel`。打印时 `@page` 尺寸取自活动工作表的 `pageSetup` 纸张与方向；图表工作表使用 16:9 的自适应高度。

### 拖放导入

将本地工作簿拖到查看器上会直接加载：先按 `.xlsx`、`.xls`、`.xlsm`、`.xlsb`、`.xltx`、`.xltm` 和 `.csv` 判断类型（`isSupportedXlsxFileName()` 与 `XLSX_FILE_ACCEPT` 可用于自建上传入口），命中的文件交给 `controller.loadFile(file)`。该入口与 `file` 选项共用大小上限、URL 规则、延迟解析阈值和 Worker 路径，因此拖放不会绕过任何加载限制。

`XlsxViewer` 在加载开始时同时抛出 `fileDrop(file)` 事件，宿主可据此更新自己的文件名和状态区。拖入时查看器根元素出现虚线轮廓；拖离、放下或拖拽在窗口其他位置结束后都会清除，不依赖会一直累加的 `dragover` 计数。不支持的扩展名不会加载，查看器上方显示本地化的拒绝提示（`xlsx.viewer.unsupportedDrop`）。

## 路线 chrome 组合（issue #226 / #242）

`/xlsx-viewer` 与 `/xlsx-editor` 的产品区默认组合分别对齐上游 `XlsxWorkbookSurface` 与 `XlsxEditorSurface`：

| 区域 | `/xlsx-viewer`（`chromeVariant="viewer"`） | `/xlsx-editor`（`chromeVariant="editor"`） |
|---|---|---|
| app 行 | 48 px：缩放、查找、⋯ | 44 px：工作簿主题切换、⋯ |
| 工具栏 | 无 ribbon | 上游 `EditorToolbar` 格式行 + 工作表/缩放行；不含本仓库的剪贴板、行列结构、作者功能簇 |
| 公式栏 | 不渲染 | 一个带边框的 32 px 组：92 px 名称框 + 分隔线 + `fx` + 分隔线 + 输入框；整行 41 px + 1 px 分隔线 |
| 工作表标签 | 灰底轨道 + 白色活动胶囊 + 灰色非活动文字 | 同左 |
| 状态栏 | 不渲染 | 不渲染 |

`chromeVariant="editor"` 时 `XlsxViewer` 渲染 `XlsxEditorRibbon`（上游格式行）；`XlsxRibbon` 的完整 Excel 功能区仍可由宿主直接挂载，但不是这两条路由的默认产品区。

额外命令（剪贴板、插入删除行列、图表/批注/超链接/表格/条件格式/数据验证/冻结窗格、页面设置、名称管理器、数字格式对话框、打印预览/分页预览）保留在上游本来就有的 app 行 `⋯` 溢出菜单中，位于 Download / Upload 之后；只读开关仍由宿主页面控制。因此默认闭合状态的产品区与参照页一致，额外能力不改变默认布局。

上游格式行末尾的“插入透视表/透视表字段”按钮会照常渲染并触发 `pivot` 事件（`insert` / `fields`）；透视表编辑本身仍是已登记的产品缺口（`docs/design/viewer-editor-architecture.md` 中 `pivot` 为 `not planned`），由宿主监听事件决定是否提供编辑能力。格式行、工作表与缩放簇按上游 `flex-wrap` 自然换行。

完整动作清单、状态矩阵与几何证据见 [design/xlsx-route-parity-242.md](../design/xlsx-route-parity-242.md)。

## 网格渲染模式

网格默认使用 `renderMode="canvas"`：四个 canvas 绘制可见窗口。`renderMode="dom"` 改为真实 DOM：可见窗口（含冻结窗格、行列表头和选区边框）渲染为 `role="grid"` 下的 `role="row"` / `role="gridcell"` 元素，单元格文字是可被浏览器查找、原生文本选择和屏幕阅读器读取的文本节点。该模式不创建任何 canvas，因此也可作为 canvas 不可用时的回退，并可用于检查当前可视窗口。

两种模式共用同一套渲染数据：`resolveCanvasCellStyle` 解析出的字体、填充、对齐、边框与换行，条件格式的数据条/色阶/图标集，合并区、超链接、批注、迷你图、格式化后的显示值，以及冻结窗格几何和 `getCellStyle` 覆盖。DOM 模式只物化可见窗口（与 canvas 相同的 ±240px overscan），并按单元格裁剪文本，不再向相邻空单元格溢出；拖动仍移动单元格选区，按住 Alt 拖动则交给浏览器原生选择文字，有文字选区时 `Ctrl/Cmd+C` 复制选中的文字而不是单元格。切换 `renderMode` 不重建滚动容器，滚动位置和控制器选区保持不变。`XlsxGridRenderMode` 从 `@arcships/vue-xlsx` 根入口导出，`XlsxSheetSurface` 同样接受该属性。

## 旧版索引色

旧 `.xls`/`.xlsx` 常用的 OOXML 索引色（`<fgColor indexed="10"/>`）现在会解析成实际颜色：内置 ECMA-376 18.8.27 的 64 色索引调色板（索引 0–63，另含系统前景/背景 64/65），并读取工作簿 `xl/styles.xml` 里的 `<colors><indexedColors>` 覆盖。`XlsxThemePalette.indexedColors` 保存合并后的调色板（未覆盖的索引用标准值），`resolveWorkbookColor({ indexed: 10 }, sheet.themePalette)` 返回 `#ff0000`；越界或非整数索引返回 `null`，不会当作黑色。

解析层对索引色上的 `tint` 与主题色使用同一套 HSL 规则调亮/调暗；字体、填充、边框、条件格式、迷你图、缩略图和打印预览都经过 `resolveWorkbookColor()` / `resolveWorkbookFillStyle()`，因此自定义 `indexedColors` 的单元格在 canvas、DOM、缩略图和打印结果里颜色一致。

## 选择状态栏

`XlsxViewer` 在网格下方渲染选择状态栏：单元格/区域地址、非空计数、数值计数（仅在两者不同时）、求和、平均值、最小值和最大值，以及 `Selected`/`Filtered` 标记。数值合计使用选区中第一个数值单元格的数字格式，因此货币和百分比选区会按原单位显示；日期、时间等格式回退到 General。

自动筛选隐藏的行不计入合计，并在状态栏标记为 `Filtered`。状态栏只读取当前选区，最多 10,000 个单元格；更大的选区会显示 `…` 标记，悬停提示扫描上限。Worker 只读视图通过 `controller.getSelectionStatsAsync()` 在 Worker 内聚合，不把单元格传回主线程。用 `showStatusBar="false"` 可隐藏状态栏；自建界面可以直接挂载导出的 `XlsxStatusBar`，或用 `useXlsxSelectionStats(controller)` 复用同一套汇总逻辑。

## 网格键盘导航

网格聚焦时导航键按 Excel 的习惯工作（方向键、`Tab`、`Enter`、`Delete`、`Backspace`、`F2` 和 `Ctrl/Cmd+C`/`X`/`V` 保持原有行为）：

- `PageUp`/`PageDown`：按正文视口高度上下翻一屏并保留一行重叠；列不变，`Shift` 同时扩展选区，翻过末行时停在最后一行。
- `Home`/`End`：跳到当前行的第一列，或该行最后一个非空单元格（整行为空时落到最后显示的列）；`Ctrl/Cmd+Home`/`Ctrl/Cmd+End` 跳到 A1 和已用区域右下角，空表的 `Ctrl/Cmd+End` 也停在 A1。`Shift` 同样扩展选区。
- `Ctrl/Cmd+A`：第一次选中已用区域，再按一次等同于点击左上角全选按钮（整个显示网格）；空表第一次按下即全选。
- `Ctrl/Cmd+Arrow`：跳到当前数据区的边缘——连续非空区域停在最后一格，遇到空格跳到下一个非空单元格，之后没有数据时停在坐标轴末端；RTL 工作表里 `←`/`→` 与普通方向键一样按视觉方向镜像。
- `Escape`：没有待取消的剪切时，把多格选区收拢到活动单元格；单格选区不拦截，`Escape` 仍交回浏览器。
- `Shift+Enter`：向上移动一格；在内联编辑器里则先提交草稿再上移。多格选区上按 `Enter` 会打开编辑器，在编辑器里再按 `Enter` 提交时用 `controller.commitSelectionInput(text)` 把同一内容填入整个选区——公式原样复制、引用不位移，合并延续单元格和验证失败的单元格跳过，整次填充只写一条撤销记录，选区保持不变；`Tab`、失焦和上下方向键仍然只写活动单元格。

翻页步长、跳转落点和已用区域收敛由 `packages/vue-xlsx/src/components/grid-keyboard.ts` 的纯函数实现，组件只负责把按键接到这些函数上。

## 单元格编辑

双击单元格、按 `Enter` 或 `F2` 打开内联编辑器。编辑器是 `textarea`，可以输入多行：

- `Enter` 提交；`Alt+Enter`（macOS 为 `Option+Enter`）在光标处插入硬换行，编辑器保持打开。
- `Escape` 放弃草稿，单元格保持原值；`Tab` 提交并移到右侧单元格继续编辑。
- 草稿没有硬换行时，`↑`/`↓` 提交并上下移动选区；有硬换行时方向键在草稿的行间移动光标。
- 粘贴多行文本会保留换行（`CRLF` 统一为 `LF`）；单行粘贴仍走浏览器原生路径。
- 输入法组字期间的 `Enter`/`Escape` 由输入法处理，组字结束后只提交一次。

编辑器用一个隐藏的镜像层按当前宽度测量草稿的换行高度：硬换行或自动换行后编辑器向下增高（裁剪在网格可视区内），不会把后续行藏在单行滚动里。提交后的换行会写进单元格值；要让换行在单元格里显示为多行，请启用“自动换行”并给行足够的高度——未启用时与 Excel 一致，只显示第一行。

## 填充柄与自动列宽

选区右下角会显示 Excel 的填充柄（`data-testid="xlsx-fill-handle"`）：

- 按住填充柄拖动时，网格用灰色虚线预览将要覆盖的区域（根节点的 `data-fill-target` 同步给出该区域的 A1 地址），松开后调用控制器的 `fillSelection(targetRange)`：源区域按 `offset % sourceSize` 平铺到目标区域，公式按“目标 − 来源”的距离改写相对引用（`$` 绝对部分不变），样式一并复制。整次填充只写一条撤销记录，一次撤销即可恢复，选区随后扩展到填充后的范围。
- 拖动过程只预览、不修改单元格；指针在源区域内松开，或收到 `pointercancel`（系统手势打断等），都不会写入任何内容。只读或受保护的工作表不显示填充柄，拖动也不会生效。
- 填充柄跟随选区、滚动、冻结窗格和缩放定位：目标单元格右下角滚出可视区时直接隐藏，而不是贴在视口边缘。拖动语义由 `packages/vue-xlsx/src/components/grid-fill-handle.ts` 的 `resolveFillTargetRange()` / `normalizeFillRange()` / `fillRangesEqual()` 实现，都是无副作用的纯函数，自建渲染器可沿用同一套规则。

双击列头或行头的边界会把该列/该行调整到内容大小（拖动边界仍是手工调整）：

- 列宽用绘制时同一套字体测量该列每个单元格的格式化显示值（数字和日期按当前区域格式化），取最宽的一行文本加上 5px 单元格内边距和 2px 余量；富文本按每段自己的字体累加，旋转文字按旋转后的包围盒计算，所以 90° 竖排的列头大约只需要一行行高那么宽。空列保持原宽度，合并区域内的单元格不参与测量。
- 行高用该行每个单元格在当前列宽下的换行行数计算（与绘制时相同的贪心换行），取最高的一行文本加上 4px 垂直留白，因此自动换行的长文本不会被截断。
- 结果通过 `controller.resizeColumn()` / `controller.resizeRow()` 写入，与拖动边界完全同一条路径：只写一条撤销记录、遵守只读与工作表保护规则，并限制在列 32–1800px、行 18–546px 之内。测量本身有每轴 20 000 格扫描上限，格式化到很远的单元格不会让双击卡住。无 DOM 的宿主（SSR、测试渲染器）没有 Canvas 可测量时改用 `estimateAutofitTextWidth()` 的字宽估算；列头双击命中判定仍复用既有的 `hitTestAxis()`，所以边界 5px 内才是自动调整，点在列头中间不会误触发。

## 自动筛选与列头菜单

工作表自己的 `<autoFilter ref="…">` 和每个表部件（`xl/tables/tableN.xml`）的 `<autoFilter>` 会被解析成 `controller.autoFilterRanges`；同一区域的表筛选会被优先保留（带 `tableName`），所以表和工作表不会画出两个菜单。范围里的每个表头单元格都会显示一个常驻的 `▾`，不依赖鼠标悬停；滚动、冻结和缩放时会跟随单元格位置，滚出可视区就隐藏。

- 菜单提供“按此列升序/降序”“按值筛选”和“清除筛选”。值列表读取该列的格式化显示值（数字、日期按当前区域显示），空白单元格单独显示为“(空白)”，`全选` 控制全部值；`应用` 写入筛选项，`清除筛选` 恢复该范围隐藏的所有行。来自文件的筛选条件会在打开工作簿时直接生效，和 Excel 一致。
- 排序是一次普通的范围编辑：整行一起移动，只写一条撤销记录，`撤销` 恢复原顺序；只读或受保护的工作表不会排序。排序前会检查合并区域，数据区内有合并时拒绝排序（返回 `false`），避免把行移走而合并框留在原地。
- 筛选是视图状态：不修改单元格、不删除合并区域、不改冻结窗格，也不影响打印分页和导出内容。`controller.hiddenAutoFilterRows` 给出被隐藏的绝对行号，`controller.autoFilterStates` 给出每个范围的列条件；`applyAutoFilterValues(reference, columnIndex, values, { includeBlank })`、`clearAutoFilter(reference?)` 和 `sortAutoFilter(reference, columnIndex, direction)` 是同一套操作的程序入口。
- 导出时会把当前“应用/清除”的条件写回工作表或表部件的 `autoFilter`，重新打开后筛选状态保持一致；没有筛选操作时导出字节不变。只读 Worker 视图由 Worker 返回范围显示值，菜单和筛选同样可用（排序仍是只读禁止）。
- 宿主可以替换内置 `▾` 触发器：`XlsxViewer`/`XlsxSheetSurface`/`XlsxGrid` 的 `#table-header-menu` 插槽接收 `XlsxTableHeaderMenuRenderProps`（`cell`、`column`、`table`、`autoFilter`、`direction`、`sortAscending`、`sortDescending`、`getValueOptions`、`applyFilter`、`clearFilter`、`hasFilter`、`triggerIcon` 和必须绑定的 `triggerProps`）。菜单本体仍由查看器提供，排序、筛选、清除和撤销走同一条路径。

## 表格样式

带 `<tableStyleInfo name="TableStyleMedium2" showRowStripes="1"/>` 的表不再渲染成普通单元格。`xlsx-core` 内置 Excel 的 60 个表格样式（`TableStyleLight1–21`、`TableStyleMedium1–28`、`TableStyleDark1–11`，来自 ECMA-376 / Apache POI 的预设定义），`xl/styles.xml` 中的自定义 `<tableStyles>` 优先于同名内置样式。`withTableCellStyle()` 按 Excel 的层叠顺序把表样式套到每个单元格：整表 → 行列条纹 → 首末列 → 表头行 → 总计行 → 表头/总计首末单元格；表头、条纹和总计行的字体、填充与边框使用与普通单元格相同的 `resolveWorkbookFillStyle()` / `resolveWorkbookColor()`，所以主题色和 tint 在 canvas、DOM、打印预览里一致。`headerRowCount="0"` 的表按无表头处理，第一行是数据行并得到首行条纹，而不是表头强调。

单元格自己的显式格式仍然优先：`cellStyleIds` 找到单元格的 `xf`，只把其中声明的 `font`/`fill`/`border` 覆盖到表样式上，未声明的属性（例如默认字体）不会抹掉表头的加粗白字。只给表格部分加样式、单元格不写 `s` 属性时，表样式完全生效；`sales-table.xlsx` 的 `TableStyleMedium2` 行条纹即可用 `renderMode="dom"` 在 DOM 中直接验证。导出时 `mergeWorkbookSheetAuthoringAssets()` 把源工作簿的 `<dxfs>` 与自定义 `<tableStyles>`（含 `dxfId` 索引）写回引擎保存的 `xl/styles.xml`，所以自定义表格样式和条件格式的 dxf 不会在导出/重载后丢失并退回内置样式。`resolveBuiltinTableStyle()`、`resolveTableCellStyle()`、`withTableCellStyle()`、`findTableAtCell()` 和 `BUILTIN_TABLE_STYLES` 从 `@arcships/xlsx-core` 根入口导出，宿主可复用同一套解析。

## 透视表、切片器与定义名称

查看器把透视表当成“静态缓存输出 + 可检查的定义”：单元格仍按文件里缓存的值绘制，`controller.hasPivotTable`、`controller.pivotTables`（以及 `XlsxSheetData.pivotTables`）给出每个透视表的 `name`、`cacheId`、输出区域 `range`、源区域/表 `source`、行/列/页字段、值字段（11 种聚合与 14 种 showAs）、字段成员、`layout`（compact/outline/tabular）、`styleInfo` 和 `refreshOnLoad`。网格在透视表输出区域左上角显示 `xlsx-pivot-badge`（`data-pivot-name`，文案来自 `xlsx.pivot.staticPreview`），明确提示这是缓存值，刷新需要在 Excel 中完成；`data-pivot-count`/`data-pivot-names` 同时挂在网格根节点上，供宿主显示自己的提示。

切片器不再消失：工作表的 `xl/slicers/*.xml`、`xl/slicerCaches/*.xml` 和绘图锚点会被解析成 `controller.slicers`（`XlsxSlicer`：`name`、`caption`、`cacheName`、`sourceName`、`pivotTables`、`style`、`columnCount`、`items`（含选中状态）和 `anchor`）。有锚点的切片器以 `xlsx-slicer` 卡片挂到绘图层，显示标题、成员列表和当前选中项，滚动/缩放/冻结时跟随单元格；没有锚点的切片器仍出现在 `controller.slicers` 中，但不会被绘制。卡片是只读预览，悬停提示说明需要在 Excel 中更改选择。

`controller.definedNames`（以及 `XlsxSheetData.definedNames`）列出工作簿级和工作表级的定义名称，形状为 `{ name, scope: "workbook" | "sheet", sheetName?, range, comment?, hidden? }`；`_xlnm.*` 内置名称（打印区域、筛选区域等）由打印/筛选代码自己消费，不会混进名称列表。Worker 只读加载不保留主线程 workbook，此时 `controller.definedNames` 直接回退到 Worker 快照的 `activeSheet.definedNames`，名称框同样可用。公式栏左侧的名称框现在可以输入名称或 A1 区域：聚焦时列出 `controller.definedNames`（`xlsx-name-box-list` / `[data-name-box-option]`，工作表级名称带所属表名），选择或回车后跳到对应区域；跨工作表名称会先切换标签并在 `nextTick()`（`activeTabIndex` 观察器清空选区之后）再选区，所以不会被观察器清掉；列表还依赖 `controller.revision`，已打开时新定义的名称会立即出现。也接受直接输入的 `B2:D3`，`Escape` 恢复当前单元格地址。名称框聚焦时显示的当前地址（例如 `B2`）不会被当成过滤词：草稿是 A1 地址/区域时列出全部名称，只有输入非地址文本时才缩小列表。导出时透视表、切片器、缓存定义、绘图和定义名称都会随工作簿保留，重新打开后元数据一致。

## 公式引用高亮

编辑公式时，内联编辑器和公式栏都会解析光标处的公式文本，并用 Excel 的引用颜色标出目标：

- 支持单元格（`B2`、`$B$2`）、区域（`A1:A3`）、整列（`A:A`）、整行（`3:3`）、跨表引用（`Sheet2!A1`、`'My Sheet'!$A$1:$B$2`）以及名称管理器中已定义的名称（`=SUM(Total)`）。字符串字面量、函数名、外部工作簿引用和无法解析的名称保持普通文本。
- 每个不同引用按固定调色板着色，重复引用沿用第一次的颜色；光标所在的引用在公式栏加下划线，网格里同时用同色边框描出该区域，活动引用的边框更粗。
- 跨表引用只在公式栏着色；网格只描当前工作表上的目标。
- 移动光标会立即切换活动引用；`Enter` 提交、`Escape` 取消、失焦或关闭编辑器后颜色和边框一起清除。整个高亮过程只读，不会修改工作簿、撤销记录或导出内容。
- `XlsxSheetSurface` 的内联编辑器同样生效；使用 `XlsxViewer` 时网格与公式栏共享同一个编辑会话。

自建公式栏可以复用导出的规则：`collectFormulaReferences(formula, caret, { activeSheetName, resolveName })` 返回引用、目标区域和调色板颜色，`formulaReferenceSegments()` 把公式切成普通/引用文本段，`FORMULA_REFERENCE_COLORS` 是 Excel 调色板；`useFormulaReferenceEditing(controller)` 让自定义输入框驱动内置网格的边框。

## 图表数据源与范围高亮

选中图表、系列、数据点或图例项时，查看器会解析图表 XML 中的分类轴、数值轴和气泡大小引用，并在网格上框出对应的源单元格：

- 分类（category）、数值（value）和气泡大小（bubbleSize）各用一种固定颜色，图例项与它的数值区域颜色一致；同一分类区域被多个系列共用时只画一次。
- 选中单个系列时只高亮该系列的分类和数值区域；选中数据点时收窄到该点自己的分类、数值单元格；选中整个图表时高亮所有系列。
- 支持 `Sheet1!$B$2:$B$5`、带引号的工作表名、`$` 绝对引用、单格、区域、整行/整列以及名称管理器中定义的名称。外部工作簿引用、联合区域和无法解析的名称不会画到错误的位置。
- 高亮跟随滚动和缩放；冻结窗格按行/列拆成多个片段并裁剪在各自窗格内；隐藏行/列会跳过，整行/整列引用只绘制屏幕可见部分。
- 取消选择图表后自动清除；切换工作表时只显示当前工作表上的区域。

宿主也可以用控制器主动高亮任意区域：

```ts
controller.highlightRanges(
  [{ start: { row: 4, col: 0 }, end: { row: 5, col: 1 } }],
  { color: "#f59e0b", label: "搜索结果" },
)
controller.highlightedRanges // 响应式：图表数据源 + 宿主区域
controller.clearHighlightedRanges()
```

`highlightRanges()` 会替换上一次宿主传入的区域，默认落在活动工作表、使用琥珀色；它只读，不修改工作簿、不写撤销记录、不影响导出。`clearHighlightedRanges()` 清除当前所有高亮；图表仍保持选中，下一次选择变化后会重新显示其数据源。`XlsxRangeHighlightLayer` 由 `XlsxViewer` 和 `XlsxSheetSurface` 自动挂载在画布之上、图表/图片之下；自建界面可以用 `createRangeHighlightLayout()` 复用同一套冻结窗格几何，或用 `collectChartRangeHighlights()` 和 `CHART_SOURCE_HIGHLIGHT_COLOR_BY_ROLE` 自行绘制。

## 图表内嵌图片与叠加形状

图表部件可以自带图片填充和 `chartUserShapes` 叠加层，查看器会把两者都画出来：

- 图表的 `a:blipFill` 图片填充（整张图表区、绘图区、系列、单个数据点）按图片原样拉伸铺满对应图形，柱形、扇区、面积和数据点标记都适用；图例色块显示同一张图片。
- `chartUserShapes` 里的文本框、标注和图片按 Excel 的 z 序叠加在绘图区之上：预设几何（`roundRect`、`ellipse`、`triangle`、`chevron`、箭头、星形等，未实现的预设回退为矩形）、`avLst` 调整值、纯色/图片填充、描边宽度与虚线、段落对齐、`anchor` 垂直对齐、`lIns`/`tIns` 边距以及逐段字体（字号、粗体、斜体、下划线、颜色、字体族）都会保留，长文本按文本框宽度换行并裁剪在形状内。
- 锚点坐标是相对图表区域的，所以缩放、调整图表大小、冻结窗格滚动时叠加层都跟随图表一起缩放；形状不参与命中测试，选择与右键菜单仍由图表本身处理。
- 嵌入的图片是从包内字节按签名（PNG/JPEG/GIF/WebP/BMP/TIFF）生成 data URL 的，外部链接、SVG、伪装成图片的 HTML 一律不画；单张 72 MB、单图表 100 MB、`chartUserShapes` 8 MB 的上限可防止异常包把内存拉满。宿主也可以读取 `chart.images`（关系 id → data URL）、`chart.drawings`（含 `shapes`）以及 `chart.chartAreaFillImage` / `chart.plotAreaFillImage` / `series.fillImage` / `dataPointStyles[].fillImage` 自行绘制。
- 导出/重新打开时图表部件、`xl/charts/chartUserShapes*.xml` 及其媒体通过绘图关系图一起保留，重新打开后图片填充和叠加层仍在。

## 内置图表样式

经典图表 XML 的 `<c:style>`（`chartStyle` 1–48，或 Excel 2010+ 的 101–148）现在会解析为 Excel 自带的系列调色板，而不是一律回退到主题的 accent1–6：

- `style 1/9` 使用主题深色的 6 级灰度，`3–8` 使用 accent1–6 的单色明暗阶梯，`41` 使用 6 级深灰，`2/42/102/142` 等彩色变体按系列循环 accent1–6。系列较多时按每 6 个一组追加亮度/阴影，计算在 DrawingML 的线性 RGB 空间完成。
- 显式 `chartColorStyle` 部件或系列 `spPr` 填充仍然优先；只有没有自定义颜色样式且图表带经典 `style` 时才使用内置调色板。带 `fillImage` 的系列/数据点仍保留图片填充，不会被内置颜色覆盖。
- 三维曲面图继续使用专用曲面调色板，同时从同一套内置样式取得墙面/底面填充和主网格线颜色；`chartStyleId` 为 140–148 的深色变体保留深色图表区与浅色文字。
- `XlsxChartAxis.majorGridlineColor` 会记录网格线颜色（作者 XML 中显式设置时优先），自定义渲染层可以直接使用。
- `XlsxChart.axes` 保留图表部件声明的全部 `catAx` / `dateAx` / `valAx` / `serAx`，包括 `id`、`title`、`position`、`crossId` / `crosses`、`min` / `max` 与 `numberFormat`。组合图按 `typeGroups[].axisIds` 把每个系列组绑定到自己的数值轴：双轴组合图在右侧绘制第二个 `valAx` 的刻度、轴线和标题，单轴组合图仍只画一个数值轴。

## 形状预设几何与连接线

工作表绘图里的 `a:prstGeom` 不再只区分矩形和椭圆：

- `xlsx-core` 内置了 ECMA-376 的预设几何表（箭头、V 形、星形、标注、流程图、括号/花括号、月牙、齿轮、云、弧形等 150+ 个 `prst`）。`buildPresetShapePath(geometry, adjustments, { width, height })` 返回 `{ path, viewBox }`，路径坐标与形状的像素尺寸一致；`a:avLst` 的 `gd` 调整值按 DrawingML 的 1/100000 单位参与计算。`rect`/`ellipse` 等原生图元仍由 SVG 基本元素绘制。
- 解析后的 `XlsxShape` 会带上 `svgPath` 与 `svgViewBox`；`XlsxDrawingLayer` 在渲染时按当前矩形重新计算预设路径，所以调整形状大小时箭头、星形和流程图形状会像 Excel 一样重新展开，而不是把路径拉伸成矩形。未识别的 `prst` 才回退到矩形。
- 连接线（`cxnSp`，`bentConnector3`、`curvedConnector4`、`straightConnector1`、`line` 等）是开放路径，始终不填充；`a:ln` 的 `w`、`a:prstDash`（`dash`、`dot`、`lgDash`、`sysDash` 等）和 `a:headEnd` / `a:tailEnd`（`triangle`、`stealth`、`arrow`、`diamond`、`oval`）会渲染成 SVG 虚线、线宽和端点箭头。
- 标注（`wedgeRectCallout`、`callout1`/`callout2`/`callout3` 及其 `accent*` 变体）保留矩形主体和引线；引线可以落在形状矩形之外，绘制层不会把它裁掉。

```ts
import { buildPresetShapePath, isStrokeOnlyShapeGeometry } from "@arcships/xlsx-core"

const arrow = buildPresetShapePath("rightArrow", { adj1: 60000 }, { width: 160, height: 80 })
// arrow.path / arrow.viewBox 可直接用于 <path d={...} viewBox={...} />
isStrokeOnlyShapeGeometry("bentConnector3") // true：连接线不填充
```

预设几何表同样适用于自建渲染器：`XlsxShape.geometry` 是原始 `prst` 名称，`geometryAdjustments`、`svgPath` 和 `svgViewBox` 保留在形状模型里。

## 数字、日期与语言区域

查看器的 `locale` 同时决定界面文案和数字/日期的默认区域。数字格式里用 `[$-407]` 这类段显式指定的区域始终优先；没有指定区域的格式跟随查看器区域。需要单独控制数字/日期时，用 `documentLocale` 覆盖 `locale`；使用 `XlsxSheetSurface` 时同样可用这两个属性，或直接在 `useXlsxViewerController({ locale })` 中配置。

```vue
<XlsxViewer :controller="controller" locale="de-DE" />
```

- `locale="de-DE"`：键入 `1.234,5` 得到 1234.5（General 单元格会建议 `#,##0.00`），显示为 `1.234,50`；`31.12.2024` 解析为日期并按 `dd.mm.yyyy` 显示。`en-US` 下 `1,234.5` 保持 `1,234.50`。
- 显式 `@` 文本格式不参与数字转换：`1.234,5` 仍保存为文本。带引号/转义的格式字面量（例如 `"kg"#,##0.00`）保持原样，日期和时间格式的点、冒号不会被替换成数字分隔符。
- 控制器通过 `controller.locale` 报告当前区域，`controller.setDocumentLocale(tag)` 可在运行时切换并重绘；非法标签回退为 `en-US`。

## 富文本单元格

单元格内部可以有多段各自带格式的文字（例如加粗前缀、红色后半句、上标脚注）。查看器保留这些段落，而不是把它们压成一段纯文本：

- 网格画布按段绘制，每段使用自己的字体、字号、颜色、下划线/删除线和上标/下标偏移；自动换行和截断按各段实际宽度累加，段里的小号上标不会让文字提前折行或被错误截断。
- 打印预览（DOM 路径）为每段输出一个 `<span>`，行内样式与画布使用同一套规则，所以 DOM 与缩略图的断行位置一致。
- 工作表标签的缩略图同样按段绘制（粗体、颜色、上下标在缩略图里仍然可见）。
- 单元格的纯文本值始终是各段拼接，公式栏、搜索（`findCells`）、复制和导出继续使用它。

读取段落：

```ts
const runs = controller.getCellRuns({ row: 0, col: 0 })
// [{ text: "Quarter", font: { bold: true } }, { text: "ly", font: { color: { rgb: "#ff0000" } } }, ...]
```

`controller.activeSheet.richTextCells` 以 A1 地址保存整张工作表的段落；`getCellRuns` 会在单元格的值被改写（编辑、粘贴、重新计算）后自动不再返回旧段落，因此宿主不需要自己比对。需要自己渲染时，用 `@arcships/xlsx-core` 的 `resolveRichTextRuns(runs, value)`、`richTextRunsToPlainText(runs)` 做同样的“文本仍匹配”校验。导出的 `.xlsx` 会保留段落格式，重新打开后仍按段渲染。

## 文字旋转与缩小适应

单元格的 `textRotation` 和 `shrinkToFit` 会参与实际绘制，而不只是保留在样式里：

- Excel 的 0–90° 表示逆时针旋转，91–180° 表示顺时针旋转；查看器会把 45° 画成 −45°、90° 画成 −90°、180° 画成 +90°（自上而下）。旋转后的文字按旋转后的包围盒定位，90° 时占用的宽高互换；文字被裁剪在单元格矩形内，不会覆盖相邻单元格，也不会改变点击命中的单元格。
- 启用“缩小以适应”时，画布会从当前字号向下二分查找，直到文字宽度放进可用宽度；最小字号是基础字号的 0.4 倍。富文本单元格会按同一比例缩放每段字体，普通单元格保完整文本，不会先用省略号截断。
- 网格、工作表标签缩略图和打印预览共用同一套旋转/缩放规则；缩放比例（例如 100% 与 200%）只影响基础字号，0.4 倍下限和旋转角度保持 Excel 语义。
- `controller.activeSheet.cellTextLayouts` 以 A1 地址列出显式样式里需要旋转或缩小适应的单元格；行/列样式仍按原有继承规则生效。自建渲染器可复用 `packages/vue-xlsx/src/components/grid-paint.ts` 里的同一套纯函数（`resolveSpreadsheetTextRotation()`、`resolveCellTextLayout()`、`resolveRotatedTextBounds()`、`resolveRotatedTextCenter()`、`resolveRotatedTextFitWidth()`、`resolveShrinkToFitFontSize()`）；它们只接收尺寸和测量回调，不依赖 Canvas。

## 从右到左 (RTL) 工作表

工作表的 `<sheetView rightToLeft="1">` 解析为 `XlsxSheetData.rightToLeft`，网格按 Excel 的右到左视图绘制，但单元格地址和数据模型不变：

- 列 A 固定在最右侧，列顺序整体镜像；列头画在对应单元格上方。行号仍停在左侧，行方向不镜像。
- 冻结列固定在右侧而不是左侧，冻结行仍在顶部；滚动窗格从冻结列左侧开始，滚动条走到最右时显示列 A 一侧，走到最左时显示最后一列一侧。
- 点击、拖选、双击编辑、列头点击/拖拽调整宽度都按镜像后的坐标命中；`hitTestSheetPoint()` 返回的 `xOffset` 仍是从视觉左边缘量起的 0–1 比例。键盘 `←`/`→` 跟随视觉方向，`Tab` 按阅读顺序向右（在 RTL 中即下一个更高列号）。
- 文本的常规左对齐在 RTL 中变为右对齐（显式 `center` 不变），溢出文字向左溢出；内联编辑器、批注浮层、数据验证提示和筛选按钮都经过同一套面板几何，不会跑到冻结列另一侧。
- 纯几何规则集中在 `packages/vue-xlsx/src/components/grid-pane-geometry.ts` 的 `axisLayoutOffset()`、`axisLayoutBoundary()`、`axisLayoutScroll()`、`mirrorBodyOffset()` 和 RTL 感知的 `resolvePaneOverlayRect()`，自建网格可复用同一套计算。

## 工作表标签

`showSheetTabs` 设为 `false` 只移除底部标签条：网格、功能区、公式栏和控制器状态都不变，`Ctrl/Cmd+PageUp/PageDown` 仍然可以切换工作表。此时切换只能通过宿主自己的界面调用 `controller.setActiveTabIndex(index)`。需要完全自定义的导航界面时，直接用 `XlsxSheetSurface` + `useXlsxViewerController`（见[自定义 XLSX 界面](../custom-components/xlsx.md)）。

默认行为与上游 `WorkbookSheetTabs` 一致：只有一个工作表时不渲染标签条；宿主需要单标签行时传 `showSingleSheetTabs`。标签条滚动时显示临时横向滚动条，`showScrollbar=false` 可让宿主自行隐藏。`showSheetActions` 只打开新增/删除和翻页按钮；`enableSheetManagement` 单独打开拖拽、右键菜单、重命名和隐藏/取消隐藏入口。两个扩展都默认关闭。

需要宿主记录或恢复活动工作表时，用 `v-model:active-tab-index` 加 `tabChange`：

```vue
<script setup lang="ts">
import { ref } from "vue"
import { XlsxViewer, type XlsxWorkbookTab } from "@arcships/vue-xlsx"

const activeTab = ref(0)

function onTabChange(tab: XlsxWorkbookTab) {
  // kind 区分工作表与图表工作表；index 是 tabs 下标
  console.log(tab.kind, tab.name, tab.index, tab.sheetIndex, tab.chartsheetIndex)
}
</script>

<template>
  <XlsxViewer
    v-model:active-tab-index="activeTab"
    :controller="controller"
    @tab-change="onTabChange"
  />
</template>
```

- `activeTabIndex` 是 `controller.tabs` 的下标。工作表和图表工作表共用同一条标签条，所以它**不是** `controller.sheets` 的下标；越界值会被忽略，与 `setActiveTabIndex()` 一致。
- 不传（或传 `undefined`）时活动标签由控制器持有，行为与旧版本完全一致。传数字时，值变化会同步到控制器；控制器内部切换后发出 `update:activeTabIndex` 供 `v-model` 更新。受控值可以在工作簿解析完成前传入，首个标签出现时会应用一次。
- `tabChange(tab)` 在每次真正提交的切换后触发一次，参数是完整的 `XlsxWorkbookTab`（含 `kind`、`id`、`index`、`sheetIndex`/`chartsheetIndex`）。打开工作簿时的首个标签、重命名/排序/隐藏导致的标签重建、普通重渲染都不会触发。
- 宿主自己写入 `activeTabIndex` 引起的切换不会回发 `tabChange`，避免路由或日志出现回环。
- 拖拽排序活动标签时它的 `index` 会变化但没有切换工作表：只发 `update:activeTabIndex`，不发 `tabChange`。

## 查找与替换

工具栏的放大镜按钮打开查找面板。搜索覆盖工作簿所有工作表（值和公式），命中后切到对应工作表并选中单元格；大小写/全字/正则开关与结果列表都在同一个面板里。

面板同时提供替换：输入替换文字后可点“替换”（仅改写当前选中结果）或“全部替换”（改写当前工作表范围内的所有命中）。下方两个复选项控制替换范围：

- “匹配整个单元格”：只有单元格文本与查询完全相等才替换。
- “包含公式”：默认开启，公式单元格按公式文本替换（例如 `=B2*22%` → `=B2*25%`）；公式单元格的缓存值不会被当成普通文字替换。关闭后只替换普通值。

替换命令在控制器上，宿主可以绕开内置面板直接调用：

```ts
const result = controller.replaceInSheet("PDF Viewer", "PDF Reader", {
  matchCase: false,   // 默认 false，与 Excel 一致
  wholeCell: false,   // 默认 false：替换单元格内的子串
  formula: true,      // 默认 true：同时替换公式文本
  sheetIndex: 0,      // 默认活动工作表；非活动表会先被激活
  range: { start: { row: 1, col: 0 }, end: { row: 40, col: 7 } }, // 默认整张已用区域
})
// result: { sheetIndex, workbookSheetIndex, replacedCells, replacedOccurrences, changed }
```

每次调用只写一条撤销记录：一次“全部替换”无论改了多少单元格，撤销一次即可全部还原，重做重新应用。替换后的值按键入规则转换（数字写回数字），并随 `exportXlsx()` 写入导出文件；`readOnly`、受保护工作表和 Worker 只读大文件模式不改动工作簿，直接返回 `changed: false`。`occurrence` 选项可精确到搜索结果报告的那一处：

```ts
controller.replaceInSheet("PDF Viewer", "PDF Reader", {
  occurrence: { cell: { row: 4, col: 2 }, start: 0, end: 10 },
})
```

## 打印与分页

工作表的 `pageSetup`、`printOptions`、`pageMargins`、`rowBreaks`/`colBreaks` 以及 `_xlnm.Print_Area`/`_xlnm.Print_Titles` 会解析进 `XlsxSheetData`。分页在 `@arcships/xlsx-core` 内完成，Vue 层只消费页面结果，不从 DOM 高度推导分页：

```ts
import { buildWorksheetPrintLayout } from "@arcships/xlsx-core"

const layout = buildWorksheetPrintLayout(controller.activeSheet)
// layout.pages: { range, paperSize, widthPx, heightPx, scale, rowPage, colPage, ... }[]
```

控制器提供同一份结果和打印动作：

| 命令 | 说明 |
|---|---|
| `printLayout` / `printPages` | 活动工作表的扁平页面列表；每页带单元格范围和纸张尺寸 |
| `getPrintLayout()` | 同 `printLayout`，适合在命令式代码里取一次快照 |
| `setPageSetup(input)` | 写入方向、纸张、缩放、边距、打印开关与打印区域，一次一条撤销记录 |
| `setPageBreakPreview(enabled)` | 在网格中显示 Excel 风格的蓝色虚线分页线和页码 |
| `openPrintPreview()` / `closePrintPreview()` | 打开/关闭分页打印预览；`XlsxPrintPreview` 也可由宿主单独挂载 |
| `print()` | 打开打印预览并调用 `window.print()`；无工作表或无 `window.print` 时返回 `false` |

`XlsxViewer` 的 `@media print` 只输出预览页面，每页一个区块；纸张方向、页边距、手动分页线、重复标题行/列和合并单元格跨页都由核心分页结果决定。导出 XLSX 时会保留 `pageMargins`、`printOptions`、`pageSetUpPr`、分页线和打印区域定义，重新打开后分页结果一致。

### 页面设置（#171）

`XlsxRibbon` 的 authoring 组新增“页面设置”入口，打开 `XlsxPageSetupDialog`——Excel 页面设置对话框的可写子集（参考规格见 [design/xlsx-page-setup-reference.md](../design/xlsx-page-setup-reference.md)）：

| 字段 | 写回 |
|---|---|
| 方向（纵向/横向） | `pageSetup/@orientation` |
| 纸张（Letter/Legal/Executive/Tabloid/A3/A4/A5/B4/B5，当前值原样保留） | `pageSetup/@paperSize` |
| 缩放：`缩放比例 10–400%` 或 `调整为 N 页宽 × M 页高`（高填 0 = 自动） | `pageSetup/@scale`、`@fitToWidth`、`@fitToHeight`、`sheetPr/pageSetUpPr/@fitToPage` |
| 页边距（上/下/左/右/页眉/页脚，英寸） | `pageMargins/@*` |
| 水平/垂直居中、网格线、行号列标 | `printOptions/@*` |
| 打印顺序（先向下再向右 / 先向右再向下） | `pageSetup/@pageOrder` |
| 打印区域（`A1:D20`，逗号分隔多个区域，可“使用当前选区”或清除） | `xl/workbook.xml` 的 `_xlnm.Print_Area`（`localSheetId` 作用域） |

字段在打开时取工作表当前值，`确定` 只写一次工作簿：撤销一次回到打开前，导出的 XLSX 在 Excel 中打开即为同一份页面设置。对话框内的摘要行直接调用核心分页，显示应用后会打印的页数、纸张、方向与实际缩放；只读、受保护工作表或 Worker 只读大文件下表单禁用。不提供页眉页脚、打印质量、黑白/草稿、批注与错误显示等项，原因见参考规格。

宿主也可以直接挂载对话框，或在自定义界面里调用同一个命令：

```ts
controller.setPageSetup({
  pageSetup: { orientation: "landscape", paperSize: 9, fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  pageMargins: { top: 0.75, left: 0.5 },
  printOptions: { gridLines: true, headings: true },
  printAreas: [{ start: { row: 0, col: 0 }, end: { row: 19, col: 3 } }],
})
```

`setPageSetup` 返回 `false` 表示没有改动（与当前值一致）或工作表不可编辑；`printAreas: []` 清除打印区域定义，省略该字段则保持原样。

图表、地图和 WebGL 是按需入口：

```ts
import "@arcships/vue-xlsx/chart"
import "@arcships/vue-xlsx/map"
import "@arcships/vue-xlsx/webgl"
```

不使用这些功能时，不需要加载相应的大型实现。旧的网格、工具栏和浮层组件只为兼容保留，新代码从 `XlsxViewer` 和控制器开始。

## 作者入口

功能区新增“图表 / 批注 / 超链接 / 表格 / 条件格式 / 数据验证 / 冻结窗格 / 页面设置”一组按钮，右键菜单提供同名入口。对话框由 `XlsxViewer`（以及最小化的 `XlsxSheetSurface` 右键菜单）自动渲染，宿主也可以直接挂载 `XlsxAuthoringDialog`：

```vue
<script setup lang="ts">
import { XlsxAuthoringDialog, XlsxViewer } from "@arcships/vue-xlsx"
</script>

<template>
  <XlsxViewer :controller="controller" />
  <!-- 或自行控制 dialog：kind = "chart" | "comment" | "hyperlink" | "table" | "conditional" | "validation" | "pageSetup" -->
  <XlsxAuthoringDialog :controller="controller" kind="comment" @close="close" />
</template>
```

控制器 API 与对话框一一对应，宿主可以完全不用内置 UI：

| 命令 | 说明 |
|---|---|
| `insertChart({ family, range, title })` | 从区域插入柱形/折线/饼图，返回新图表 |
| `getCellComment(cell?)` / `setCellComment(cell, input \| null)` | 读取、写入或删除单元格批注 |
| `getCellHyperlink(cell?)` / `setCellHyperlink(cell, input \| null)` | 读取、写入或移除超链接 |
| `getConditionalFormatRules()` / `addConditionalFormatRule(draft)` / `updateConditionalFormatRule(index, draft)` / `deleteConditionalFormatRule(index)` | 条件格式（色阶、数据条、图标集，含 cfvo 阈值） |
| `createTable({ range, name, hasHeaders })` / `removeTable(name)` / `getTableAtCell(cell?)` | 从区域创建/删除 ListObject |
| `setSelectionDataValidation(input \| null)` | 为选区写入或清除数据验证 |
| `freezePanes` / `setFreezePanes(freeze)` / `toggleFreezePanesAtActiveCell()` | 冻结窗格状态与切换 |

每个命令都会改动工作簿模型、刷新视图、写一条撤销记录，并随导出的 XLSX 保存；导出后再打开仍然保留。命令只在可写的主线程工作簿上生效：`readOnly`、受保护工作表或 Worker 只读大文件模式下返回 `false` / `null`，不做任何修改。详细实现见 [XLSX 作者接口设计](../xlsx-authoring-surface.md)。

## 剪切与移动单元格

选区按 `Ctrl/Cmd+X`、右键菜单“剪切”或功能区“剪切”进入剪切状态：源单元格暂时保留内容，网格在源区域上画虚线“marching ants”，辅助技术会播报“已剪切 K1:K2，按 Esc 取消”。真正的移动发生在下一次粘贴：

| 操作 | 行为 |
|---|---|
| `Ctrl/Cmd+V` / `pasteFromClipboard()` | 值、公式和样式写到目标位置，公式按位移换算；源区域在**同一个撤销条目**里清空 |
| 一次 `Ctrl/Cmd+Z` | 同时恢复源区域并撤掉目标内容；一次重做又把整段移动放回去 |
| `Ctrl/Cmd+C` 或再次剪切 | 结束旧的剪切状态，按普通复制或新的剪切处理 |
| 仅格式粘贴（`pasteSpecialFromClipboard({ mode: "formats" })`） | 只写样式，源内容保留，剪切状态结束 |
| `Escape` / `cancelCut()` | 取消剪切状态，工作簿不变；之后粘贴按系统剪贴板内容当普通复制处理 |

控制器接口：`cutSelection()` 返回是否进入剪切状态，`cutState` 给出 `{ range, sheetIndex }`（源区域和它所在的工作簿工作表），`cancelCut()` 返回是否真的取消了剪切。跨工作表剪切是允许的：虚线只画在源工作表上，粘贴到其他工作表后仍然清空源区域。重新加载或重建工作簿（撤销快照、重命名、换文件）会自动清除剪切状态，不会把旧文件的数据粘到新文件里。

## 复制、剪切与创建绘图副本

选中图表、图片或形状后，图层接收 `Ctrl/Cmd+C`、`Ctrl/Cmd+X`、`Ctrl/Cmd+V` 和 `Ctrl/Cmd+D`，右键菜单也提供“复制”“剪切”“粘贴”“创建副本”“删除”。绘图与单元格共用 `copySelectionToClipboard()`、`cutSelection()`、`pasteFromClipboard()`；另有 `copyDrawing()`、`cutDrawing()`、`pasteDrawing()`、`duplicateDrawing()` 和 `deleteSelectedDrawing()` 供宿主直接调用。

内部载荷的 `drawings` 数组为每个对象记录 `kind`、`model`、`anchor`、`relativeAnchor`、`size`、`sourceSheetId` 和 `sourceId`。粘贴会在当前活动工作表的活动单元格处克隆 DrawingML 锚点：图片/形状获得新的模型 id 和关系 id，图表获得新的 `xl/charts/chartClipboardN.xml` 图表部件和系列 id；目标工作表没有绘图部件时会自动创建。跨工作表粘贴、剪切移动（源对象在同一个撤销条目里删除）以及导出后重新加载都会保留对象；`Escape`/`cancelCut()` 同样会取消待定的绘图剪切。

## 单元格格式

功能区的合并与边框组对应 Excel 的同一组操作：

| 控件 | 命令 | 说明 |
|---|---|---|
| 边框预设下拉 | `setSelectionBorders({ preset, style, color })` | `preset` 为 `all` / `outside` / `left` / `right` / `top` / `bottom` / `none`；`outside` 只画选区外围，内部格子保持原样 |
| 边框颜色 | 同上 | 颜色写入预设涉及的每一面；默认细线灰色 `A1A1AA` |
| 所有边框 | `setSelectionBorders({ preset: "all" })` | 保留的快捷按钮，同样是上面那条命令 |
| 合并并居中 | `mergeAndCenterSelection()` | 合并选区并写入 `horizontal: center` + `vertical: center`，一条撤销记录 |
| 取消合并 | `unmergeSelection()` | 只拆合并区 |

只想合并、不改对齐的宿主用 `mergeSelection()`。边框命令都走现有的样式命令，因此跨越导出/重新打开后保留：预设会写成 `styles.xml` 里对应边的 `<border>`，颜色是 8 位 ARGB。`XlsxCellBorderStyleInput` 仍然允许逐边不同的样式与颜色，需要时直接调 `setRangeStyle(range, { border })`。

## 延迟解析

控制器配置了 `deferLoadingAboveBytes` 且文件超过阈值时，不会立即解析工作簿。`XlsxViewer` 会直接渲染一个内置提示卡片，显示文件名和大小，并提供“继续解析”和“取消”两个动作；宿主不需要再额外实现加载入口。

行为：

- “继续解析”调用 `controller.continueDeferredLoad()`，事件 `deferred-resumed` 在调用前触发；
- “取消”调用 `controller.cancelDeferredLoad()`，释放缓存的源文件字节并回到空查看器，事件 `deferred-cancel` 在调用前触发；
- 进入延迟状态时组件触发 `load-deferred`，事件参数为 `{ fileName, bytes }`；
- 根元素暴露 `data-state="deferred"`，便于宿主和端到端测试识别。

如需替换默认卡片，使用 `deferredLoad` 插槽：

```vue
<XlsxViewer :controller="controller">
  <template #deferredLoad="{ fileName, bytes, sizeLabel, resume, cancel }">
    <div>
      <p>{{ fileName }}（{{ sizeLabel }}）较大，是否继续解析？</p>
      <button type="button" @click="resume">继续解析</button>
      <button type="button" @click="cancel">取消</button>
    </div>
  </template>
</XlsxViewer>
```

插槽属性：`fileName`、`bytes`、`sizeLabel`，以及 `resume`、`cancel` 两个动作函数。

## CSV 输入

控制器可以直接打开 CSV。接入方仍然传入 `file`/`src`；本地 `ArrayBuffer` 需要同时传入以 `.csv` 结尾的 `fileName`：

```ts
const controller = useXlsxViewerController({
  file: await csvFile.arrayBuffer(),
  fileName: csvFile.name,
})
```

远程 CSV 根据最终 URL 的 `.csv` 扩展名或响应的 `Content-Type: text/csv` 识别。CSV 会作为单工作表打开，支持 UTF-8（含 BOM）以及带 BOM 的 UTF-16；格式、图表和多工作表等 XLSX 专属信息不属于 CSV 文件内容。

### CSV 路径的限制

`XlsxViewer` 的 CSV 路径是“把 CSV 当单工作表打开”的兼容入口，不是 CSV 专用 viewer：

- **只读语义**：CSV 没有单元格格式、公式、合并、图表、条件格式、数据验证或多工作表；打开后看到的是普通工作表。导出 `.xlsx` 会把这些 XLSX 专属信息写成默认值，不保留“CSV 原本没有”的状态。
- **格式丢失**：CSV→XLSX 转换只保留文本和列位置；原文件的引号、分隔符、行尾风格不会在导出时恢复。下载回 CSV 使用 `exportCsv` 重新序列化，默认逗号 + 平台换行，不能保证与源文件逐字节一致。
- **编码**：只支持 UTF-8（含 BOM）和带 BOM 的 UTF-16LE/BE。没有 BOM 的 GBK/GB18030、Shift-JIS、Latin-1 等编码会被当成 UTF-8 解码，可能出现替换字符；需要这些编码时，宿主应先用 `TextDecoder` 转成字符串，再交给 `CsvViewer` 的 `data` prop。
- **大文件**：CSV 走 Workbook 转换路径，会把整份文本构造成工作表模型；超大 CSV 的内存/时间成本高于独立 `CsvViewer` 的行窗口渲染。

需要独立的 560px CSV 查看器（搜索高亮、上传、下载、UTF-16 自动解码、虚拟化行窗口）时使用 [`CsvViewer`](../components/csv-viewer.md)；它的决策与视觉差异见 [CSV Viewer ADR](../design/csv-viewer-adr.md)。

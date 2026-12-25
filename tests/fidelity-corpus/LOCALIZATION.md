# 已知问题的定位结果汇总（2026-12-10）

### 第 8 轮：4607 插入丢失 → 根因是"制表符漂移"（已修）

**探针链（全局 `__TRACK_DEBUG__` 开关，逐层打印）**

| 层 | 结果 |
|---|---|
| `paragraph.sourceXml` | 2837 字符，**有值** |
| `extractBalancedTagRanges(xml,'w:ins')` | **1 个区间**，没扫漏 |
| `resolveParagraphTrackedMarkup` | `changes=1`，但 `mapped=0` ← 断在这里 |
| 单元/子节点对齐 | `units=11 children=10 unmapped=11`（**全部未对齐**） |

**根因**：段落开头有一个 `<w:tab/>`（编号/缩进段落常见），模型里**没有对应的子节点**。`mapVisibleUnitsToParagraphChildren` 用 `child.text === unit.text` 严格比对，制表符匹配失败后 `childIndex` 继续前进，**把所有子节点耗尽**，于是后面每个单元都失去索引——插入区间自然挂不上去。

**修复**（[tracked-changes-inline.ts:163](packages/docx-core/src/editor/helpers/tracked-changes-inline.ts#L163)）：模型里不存在的 `tab` 单元直接跳过，不占用子节点名额：

```ts
if (!pendingMergedChild && unit.kind === "tab" && childIndex < children.length) {
  if (!unitMatchesChild(unit, children[childIndex])) continue;
}
```

**验证**

| 指标 | 修复前 | 修复后 |
|---|---:|---:|
| `unmapped` 单元 | 11 / 11 | **1 / 11**（只剩那个 tab 本身） |
| `inlineChangeByVisibleChildIndex` 命中 | 0 | **2** |
| `semantics.insertions`（4607） | 0 | **2** |
| DOM 里该段落的修订标记 | 0 | **2** |

0092 未回归（`revisionIds` 集合不变，仍含 deletion-0/insertion-1/…）；`@arcships/docx-core` typecheck 通过。

**工具教训**：统计 DOM 必须滚 `.docx-viewer-root`（`root.scrollTop = v; root.dispatchEvent(new Event("scroll"))`）；用 `mouse.wheel` 滚不动这个容器，之前的"0 个标记"就是这么来的假结果。


### 第 7 轮：问题在模型层，不在渲染层

用采集产物里的 `semantics` 直接对比（无需 DOM）：

| 文档 | `semantics.insertions` | XML 里的真实 `w:ins` |
|---|---:|---:|
| 0092 | 22 | 有 |
| **4607** | **0** | **1（含真实文字）** |

而 4607 的插入文字 `02922 330900` **确实在文本层里**（`pages[].text` 有，且位置正确）——即"文字渲染了，只是没被算作插入"。

链路：`collectTrackedChangesFromModel` → `resolveParagraphTrackedMarkup(paragraph)`（[tracked-changes.ts:241](packages/docx-core/src/editor/helpers/tracked-changes.ts#L241)），而它**唯一的数据源是 `paragraph.sourceXml`**：

```ts
const sourceXml = paragraph.sourceXml ?? "";
if (!sourceXml) return undefined;   // ← 没有 sourceXml 就整体放弃
```

再往下才是 `extractBalancedTagRanges(sourceXml, "w:ins")` 按可见子节点索引建表。

4607 已排除：不是表格内、不是 `w:sdt`、不是超链接/域（tbldepth=0、sdtdepth=0、段落内无 `w:hyperlink`）。
→ **下一个探针**：在那个段落上打印 `sourceXml` 是否为空、以及 `extractBalancedTagRanges` 命中的区间数。前者为空就是"解析时没保留 sourceXml"，有值而区间为 0 就是"平衡标签扫描漏了这种写法"。


### 第 6 轮：6 份"真实缺陷"里 5 份是误报

用 `w:ins` 解包逐个核验插入内容（`output/fidelity-selfcheck/ins-check.ps1`）：

| 文档 | `w:ins` 数 | 含非空白文字的插入 | 结论 |
|---|---:|---:|---|
| 0438 | 1 | **0** | 插入内容是**一个空格** → 无文字可渲染，**不是缺陷** |
| 0470 | 1 | 0 | 同上 |
| 0520 | 1 | 0 | 同上 |
| 1927 | 1 | 0 | 同上 |
| 3557 | 1 | 0 | 同上 |
| **4607** | 1 | **1** | 真实插入 `"02922 330900 "`（Arial 12pt、带下划线、作者 Natasha James），**正文内、无域、无超链接** → 真实缺陷 |

所以"正文内插入 6 份"应更正为 **1 份（4607）**。之前的 6 份是把"只插入了空白的修订"也算成了有文字的插入。

### 探测工具的两个坑（都已修）

1. **路由形式错**：demo 是 hash 路由，正确是 `http://localhost:5173/#/docx-viewer?revisionDisplay=inline`（`tools/word-oracle/capture-viewer.mjs:413-417`），不是 `/docx-viewer?...`；
2. **文档不是靠 URL 加载**，而是 `setInputFiles('[data-testid="docx-file-input"]')`，然后等 `[data-testid="page-status"][data-state="ready"]`；
3. 页面是**虚拟滚动**，统计 DOM 前必须滚动扫过全部页，否则只数到已挂载的页。

可用脚本：`output/fidelity-selfcheck/probe-rev.mjs`（模式生效校验）。已验证 `revisionDisplay` 生效：0092 inline → 2 插入 + 2 删除；all-markup → 2 插入（删除隐藏）。


### 第 5 轮：viewer.json 不记录修订语义

走 capture harness 采集 `0438`（inline 模式）成功，但 `viewer.json` 的字段只有
`schemaVersion, caseId, source, renderer, pageCount, pages, paragraphCount, paragraphs, furniture, semantics`——
**没有 tracked-change 信息**（`trackedChange` 出现 0 次）。所以"索引是否错位"不能靠 viewer.json 判定，必须在 DOM 层数
`[data-docx-tracked-change="insertion"]`，并且要在 harness 打开的页面里数（见上一轮记录的坑）。


### 第 4 轮：探测脚本的一个坑（记下来避免重复踩）

直接开 `/docx-viewer?doc=/fixtures/0438-docx.docx` 探测得到 `insertions: 0`，但 `links` 的样本全是导航项（Home / DOCX Surface / DOCX Viewer），说明**文档根本没加载**——裸 URL 的文件路径没走 capture harness 的资源服务。

结论：内部探测必须走 `capture-viewer.mjs` 的同一入口（它负责把 docx 变成可访问的 URL），或者复用它导出的页面工厂；否则"0 个插入"这类结果不可信。


### 第 3 轮：定位到"索引错位"这一层

渲染层取修订信息只有一个入口：

```ts
// paragraph-runs.ts:379-382
const currentTrackedInlineChange = () =>
  trackedMarkup?.inlineChangeByVisibleChildIndex[trackedVisibleChildCursor]
```

即 **按"可见子节点序号"查表**。而有超链接的段落里，核心侧的枚举口径（`resolveParagraphTrackedMarkup`，docx-core `editor/helpers/tracked-changes.ts`）如果对 `w:hyperlink` 的子 run 采用了与渲染层**不同**的展开方式（核心把链接内的 run 当独立子节点、渲染层把它们当链接的一个子节点，或反之），`trackedVisibleChildCursor` 就会错位：

- 错位 1 格 → 插入被标到相邻 run 上（看到的是"标记跑到别处"）；
- 错位到越界 → `undefined` → **完全看不到插入**（正是 `0438` 的现象）。

**判定方法（下一轮第一步）**：对含超链接的段落打印两个数目——
`trackedMarkup.inlineChangeByVisibleChildIndex` 的最大 key + 1，与渲染层遍历到的 `trackedVisibleChildCursor` 总数；
两者不等即坐实错位，修法是在其中一侧统一"链接内 run 不单独计数"的口径。


## 第 2 轮：插入修订 6 份的定位推进

`renderHyperlinkRun`（[paragraph-runs-text.ts:213](packages/vue-docx/src/render/paragraph-runs-text.ts#L213)）**已经**把 `trackedInlineChange` 传给 `trackedInlineStyle`（第 235/243 行），所以"TOC 超链接里的插入看不到"不是渲染层漏样式，而是更上游：

1. `trackedInlineChange` 在 [paragraph-runs.ts:366](packages/vue-docx/src/render/paragraph-runs.ts#L366) 附近按 run 派生 —— **先查这里对 `w:hyperlink` 子 run 是否拿得到修订信息**；
2. 若超链接子 run 在 run 装配阶段被展平成无修订标记的普通 run，则 inline 模式下插入文字不会被保留/标记。

→ 下一轮第一站：`paragraph-runs.ts` 的 run 装配对 `link` 子节点是否保留 `trackedChange`。表格内插入（`4607`）同理走 `DocxTableHost.vue:89/117`。


## 下一轮的起点（loop 交接）

修复"页面内容高度偏大"的第一站（已缩到 3 个文件）：

1. `packages/vue-docx/src/components/DocxViewerRoot.vue:1733-1750` —— 页面高度反馈回路：`measuredPageContentHeights` 只作为诊断，**不作为页面预算**（注释明确说会让稀疏页越缩越短、形成螺旋）。所以预算在别处。
2. `packages/docx-core/src/layout/pagination.ts` / `pagination-layout.ts` —— 组装每节的 `PaginationSectionMetrics`（页高、上下边距、页眉页脚 reserve），预算应该在这里。
3. `packages/docx-core/src/editor/helpers/header-footer.ts` —— `resolveHeaderPaginationReservePx` / `resolveFooterPaginationReservePx`：如果 reserve 算小了，页面就能装更多。

**验证靶子**：`0027` / `0048` / `0062`，判据是 `lineAnchor.relative.firstDivergentPage` 从 2 变为 null，且首页末行 y 与 Word 的差距从 +167/+182/+268px 收敛到 ±5px。


四个已知问题，逐项的定位状态、证据和下一步动作。

## 1. 插入修订：已定位到 6 份真实缺陷（其余是口径）

inline 模式下 70 份含插入的文档里 27 份"看不到插入"。按插入所处容器拆开：

| 类别 | 文档数 | 结论 |
|---|---:|---|
| 文本框内插入 | 10 | **不是缺陷**：文本框渲染成 SVG，不产生 inline 标记 |
| 无文本的插入（编号属性、段落标记） | 6 | **不是缺陷**：没有文字可渲染 |
| 表格内插入 | 5 | 待确认（表格走独立渲染路径） |
| **正文内且有文本** | **6** | **真实缺陷**：`0438`、`0470`、`0520`、`1927`、`3557`、`4607` |

真实缺陷的容器特征（取样）：`0438` 的插入在 **TOC 域的 `w:hyperlink` 内**；`4607` 在**表格**内容里。两者都走与正文不同的渲染路径。

→ 下一步：检查 `renderHyperlinkRun` / 表格单元格渲染是否应用 tracked-change 样式。

## 2. 文本框：77.2% 覆盖，23% 未定位

已确认渲染成 SVG（`synthetic-textbox.ts`），采集已能读取 SVG 内文字。剩余 23% 的字符串找不到，尚未分型：
- 可能被裁切（SVG viewBox 小于内容）；
- 可能是非文本框形状（`wps:wsp` 而非 `w:txbxContent`）；
- 可能是多列/浮动定位导致整块未渲染。

→ 下一步：对 20 份"全缺"文档统计 SVG 数量与文本量，区分"没画"和"画了但文字溢出"。

## 3. 分页/垂直：形状与方向已定位，属性未定位

19 份失败样本（6–10 页档）：

| 特征 | 结果 |
|---|---|
| 形态 | **16/19 逐页线性增长**，3 份阶梯跳变 |
| 方向 | 偏多 1,262 / 偏少 615（我们多排页） |
| 行高 A/B | **降低行高能改善**：`0059` 1,281→1,140、`0096` 1,140→744、`0173` 936→628（dyP95） |
| 加大行高 | 一律变差（`0096` 1,140→1,340） |

结论：**行高被高估**是原因之一，但即使把行高压到 18px，残差仍有 600–1,200px。

### 定位在这里卡住的原因（方法性问题）

两侧没有共同的切分单位：
- 我们的行来自 DOM 的 `getClientRects`（每段 19 行）；
- PDF 侧的"行"来自文本层分组（同页 14 条）。

逐行对比时索引不对应，配对会拿页脚数字（"1"、"2"）互相匹配——这类配对是噪声。

→ 下一步：建立**共同切分单位**（行级文本 + y 坐标），而不是继续扫参数。

## 4. 语义（修订/批注）：已定位清楚

- 删除修订：inline 模式 **36/36 文档全部渲染**，默认 balloons 模式按设计移出正文；
- 批注锚点：14/14 文档可见；
- 只有插入存在上面的 6 份真实缺陷。

## 总体判断

| 问题 | 定位状态 | 阻塞点 |
|---|---|---|
| 插入修订 | ✅ 定位到 6 份 + 容器类型 | 无 |
| 文本框 | 🟡 定位到机制（SVG），23% 未分型 | 无 |
| 删除修订 | ✅ 不是缺陷 | 无 |
| 分页/垂直 | 🟡 形状+方向+杠杆已定，属性未定 | **需要共同切分单位** |

**下一步最该做的不是继续调参数，而是补一个"行级文本锚点"**——两侧都输出 `(page, yPx, text)`，才能把"哪一行开始偏、偏多少"变成可测量的事实。这也是上游明确未完成的那一项。

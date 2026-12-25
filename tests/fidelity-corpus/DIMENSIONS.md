# 评估维度矩阵（2026-12-10）

对照上游 `extend-hq/react-docx` 的 word-oracle harness（`docs/word-fidelity-harness.md`、`scripts/word-oracle/comparison-contract.mjs`、gate 顺序）。

图例：✅ 已实现并可跑数　🟡 部分实现　⬜ 未实现　➖ 不适用

## 一、参照与可复现性（测量的前提）

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 1 | 源文档哈希 | ✅ | ✅ | `oracle.source.sha256`、`word-oracle.json` |
| 2 | 参照产物哈希 | ✅ PDF sha256 | ✅ | `oracle-from-pdf.mjs` → `oraclePdf.sha256` |
| 3 | 导出 profile（print/screen、markup、updateFields、PDF-A） | ✅ | ✅ | `oracle.captureProfile` |
| 4 | 渲染环境（浏览器/视口/DPR/locale/时区） | ✅ | ✅ | `viewer.renderer` |
| 5 | **字体集指纹** | ✅ Fontconfig 面哈希 | ✅ | `font-fingerprint.mjs` → `renderer.fontSetFingerprintSha256` |
| 6 | 语料可复现 | ✅ manifest + artifact | ✅ | 固定 seed + dataset path |

## 二、页级

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 7 | 页数（硬门槛） | ✅ | ✅ 4,000 份规模 | `run-page-count.mjs` |
| 8 | 逐页尺寸 + 旋转 | ✅ | ✅ | `oracle.pages[]`、`compare.pageSizeIssues / rotationPages` |
| 9 | 页尺寸相对差 / 宽高比 | ✅ 两个阈值 | 🟡 相对差 0.1%，无宽高比 | `pageSizeTolerance` |
| 10 | 不可读文档分类 | ➖ | ✅ 4 类 | `run-page-count.mjs` failure.kind |

## 三、段落级

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 11 | 段落页命中率 | ⬜ | ✅ | `pageHitRatio` |
| 12 | 段落垂直偏移分位 | ⬜ | ✅ | `dyMedianPx/dyP95Px/dyMaxPx` |
| 13 | 段落水平偏移分位 | ⬜ | ✅ | `dxMedianPx/dxP95Px` |
| 14 | 连续偏移串 | ⬜ | ✅ | `gapRuns` |
| 15 | 段数差（非空/非占位） | ⬜ | ✅ | `paragraphCountDelta` |
| 16 | 缺口分类 unanchored / absent | ⬜ | ✅ | `unanchoredInViewer`、`absentInViewer` |

## 四、行级（上游明确未完成）

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 17 | 每段行数差（断行位置） | ⏳ "eventually" | ✅ | `lineCountMismatch`、`lineCountDeltaSum` |
| 18 | 段落内每行 y 偏移 | ⏳ | ✅ | `lineDyP95Px` |
| 19 | 按页行网格（不依赖段落切分） | ⏳ | ✅ | `lineGridPagesCompared`、`lineGridPageCountMismatch`、`lineGridP95Px` |

## 五、像素级

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 20 | meanAbsoluteDiff / RMS / mismatchRatio | ✅ | ✅ | `pixel-compare.mjs` |
| 21 | 墨迹结构（条带 + 网格） | ✅ | ✅ | `layoutStructureDiff` |
| 22 | 比较参数（宽高/tolerance/ink/bands/grid） | ✅ | ✅ 同名 | `pixel-compare` 参数 |
| 23 | 参照页面图覆盖面 | ✅ 私有语料 | 🟡 28 份（minipdf 有页面图） | `fetch-office-pages.mjs` |

## 六、语义级（内容对不对）

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 24 | 修订（插入/删除）**按 id 集合 + 文档级覆盖** | ⬜ 靠视觉 | ✅ 分模式可测 | `run-semantics.mjs --revision-display` |
| 25 | 批注锚点**按 id 集合** | ⬜ 靠视觉 | ✅ | `run-semantics.mjs` |
| 26 | 编号/列表标记数量 | ⬜ | ✅ | 同上 |
| 27 | 脚注/尾注标记数量 | ⬜ | ✅ | 同上 |
| 28 | 页眉页脚文本存在性 | ✅ 靠整页像素 | ✅ | `furnitureMissingHeader/Footer` |
| 29 | 文本内容正确性（非存在性） | ⬜ | ✅ | `textLooseRatio`（段落级）+ `textDocSimilarity`（字符级，抗分段差异） |

## 七、往返（编辑）

| # | 维度 | 上游 | 我们 | 落点 |
|---|---|---|---|---|
| 30 | 导出→重开（内容/分页保持） | ✅ edit-action contract | ✅ | `run-roundtrip.mjs` |
| 31 | 编辑动作后的定位/效果断言 | ✅ | ⬜ | 待建（需要编辑动作 hook） |

## 缺口汇总

剩余缺口（2026-12-10 更新）：

1. **编辑动作断言**（#31）——只有"导出→重开一致"（#30 已完成，11/11），没有"编辑动作 A 之后模型应变成 B"的契约。这需要编辑动作 hook。
2. **像素覆盖**（#23）——只有 28 份有 Office 页面图。
3. **宽高比独立阈值**（#9）——上游有 `maxPageAspectRatioRelativeDiff`，我们只有宽高相对差。
4. **语义/文本维度需要扩量**：语义只在 5 份 review 文档上验证，文本内容只在 9 段上验证。

## 本轮验证（2026-12-10）

每个新维度都跑过真实数据，并记录验证规模：

| 维度 | 验证方式 | 结果 |
|---|---|---|
| 字体指纹 | 本机全量扫描 | 214 个 face，摘要写入 `viewer.renderer.fontSetFingerprintSha256` |
| 逐页尺寸 + 旋转 | PDF 抽取 9 页样本 | 每页 `widthPt/heightPt/rotation`（Letter 595.32×841.92，rot 0） |
| 参照哈希 + 导出 profile | 同上 | `oraclePdf.sha256`、`captureProfile{print,final,updateFields:false}` |
| 行级（每段行数 / 行 y） | `0006-docx` 对照 | 可比较段 9，行数差 0；行 dy 与段落 dy 同量级 |
| 行网格（按页） | 同上 | 比较 9 页，**9 页行数都不同**（PDF 与 DOM 的行切分不一致，本身是信号） |
| 页眉页脚 | 同上 | 缺失 header 7、footer 9 |
| 语义轴 | 12 份随机文档 | 编号标记 docx 497 / 渲染 366（4/10 完全一致）；脚注 2/2；修订与批注在本批语料中为 0 |
| 错误细分 | 代码就位 | 4 类：import-timeout / pagination-not-converged / error-state / nothing-rendered |
| 语义轴：两种模式 | 83 份 × 2 模式 | balloons：插入 27/70 文档、删除 1/36；**inline：插入 43/70、删除 36/36**；缺失 id 1,409 → 453。删除修订正常，插入待查；详见 [SEMANTICS.md](SEMANTICS.md) |
| 语义轴：**按 id 集合** | 同上 | **缺失修订 4 个**（`deletion-1`、`deletion-20`）、**缺失批注 4 个**（id 1、9）、多出修订 2 个 |
| 图形/文本框内文字 | 127 份（修正口径后） | 文本框 **556/720（77.2%）**，20/127 份全缺；公式 11/11 正常。口径修正过程见 [TEXTBOX.md](TEXTBOX.md) |
| 文本内容正确性 | **52 份随机文档**（PDF 参照） | 段落级 `textLooseRatio` 均值 **97.0%**（中位 100%）；文档级字符相似度 `textDocSimilarity` 均值 **93.2%**（中位 96.4%） |
| 文本异常归因 | 上述 52 份的最差 6 份 | `0056`/`0015` 是**分段口径差异**（文档级 0.907/0.996）；`0020` 是**真丢内容**（PDF 1,279 字符 vs 我们 89 字符，图形内文字未渲染） |
| 往返（导出→重开） | 3 份 review + 8 份随机 | **11/11 完全一致**（页数、段数、文本序列），导出字节均以 PK 开头 |

### 修掉的两个"测量 bug"（不是产品缺陷）

1. `data-docx-numbering-label` 的值是编号文本、不是 `"true"`，选择器写成 `="true"` 导致统计恒为 0。
2. 采集的页对象在汇总时丢了 `semantics` 字段，导致统计恒为 0。

教训：**新维度必须先在小样本上验证出非零值，再拿去下结论。**

#
### 修订维度：为什么数字作废（2026-12-10 定位）

- `DocxPageSurface.vue:418` 默认 `revisionDisplay: "balloons"`；
- `paragraph-runs.ts:282`：`showDeletionSegments` 要求 `revisionDisplay === "inline"`；
- `editor-types.ts:24`：balloons 模式**有意**把删文移出正文；`tracked-changes.ts:416` 的合成删除路径是完整实现的。

结论：删文丢失不成立，是采集口径问题。修复前必须让采集能确定性设置显示模式（demo 加 `?revisionDisplay=` 钩子），再分 inline / balloons 两套重测。

## 尚未被语料触发的维度

修订（insertions/deletions）与批注锚点在 NapierOne 随机样本里全为 0——这两维目前只是"代码就位"，需要专门挑含修订/批注的文档才算测过。



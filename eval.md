# DOCX 预览保真：评价与衡量手段

> 状态：草案（2026-12-09）
> 适用范围：`packages/docx-core`、`packages/vue-docx`、`tools/word-oracle`、`tests/fidelity-corpus`
> 关联：[VERIFICATION.md](VERIFICATION.md)、[docs/docx-viewer-controlled-surface-and-pagination-fix.md](docs/docx-viewer-controlled-surface-and-pagination-fix.md)、[docs/upstream-docx-feature-alignment.md](docs/upstream-docx-feature-alignment.md)

## 1. 这份文档要解决什么

一句话：**把"预览对不对"从主观判断，变成可执行、可复现、可回归的测量。**

当前仓库里所有"验证"都落在另外两个轴上，唯独缺了"正确性"这一轴：

| 现有机制 | 实际证明的东西 |
|---|---|
| `tests/unit`、`tests/component` | 函数输出了期望的 CSS 字符串 / DOM 结构（例如 `assert.match(html, /border-right-style:none/)`） |
| `tests/visual`（240 张矩阵基线）、`tests/baseline/visual` | 今天的截图和上周的截图一致 |
| `tests/blackbox/docx_parity.py` | 自家 Viewer 与 Editor 的差异 ≤ 2% |
| `tests/blackbox/ux_parity.py` | 界面外壳与上游 Extend UI 一致（且 `/docx-viewer` 路由对照仍是"待建"） |

四条都在回答"**我们有没有变**"，没有一条回答"**我们和 Word 差多少**"。所以长期迭代后预览依然错，是必然的：错误不会被任何门禁看见。

本文定义第二件事的判据、参照、语料、指标、阈值与门禁。

## 2. 术语

| 术语 | 含义 |
|---|---|
| **case** | 一个 DOCX 文件，及其全部参照数据 |
| **oracle（参照）** | 某个权威排版器对同一 DOCX 渲染结果的结构化记录 |
| **corpus（语料）** | 一组 case 的集合，带版本号（revision） |
| **capture（采集）** | 从某一侧（Word / LibreOffice / 上游 viewer / 我们）产出可比对数据的过程 |
| **metric（指标）** | 一个可计算的偏差数值 |
| **threshold（阈值）** | 每 case 显式声明的指标上限 |
| **gate（门禁）** | 指标越界即阻断合并的规则 |
| **attribution（归因）** | 用多参照对比判断"这是共有天花板还是我们独有的 bug" |

## 3. 分层测量模型

| 层 | 测量对象 | 参照 | 能发现的问题 | 现状 |
|---|---|---|---|---|
| **L0 语义** | `DocModel` 与 OOXML 的对应关系（文本、样式、表格结构、域、修订） | OOXML 规范 + 结构契约测试 | 解析/模型错误 | 已有（unit / component，可继续加强） |
| **L1 几何** | 页数、每页尺寸、每个段落的页号与首个字符坐标 | Microsoft Word（主） | **整页错位、跨页切分、行高偏差、缩进/边距错误** | 本文新建 |
| **L2 版面细节** | 每段行数、行断点、块边界、表格行高 | 同 L1 | 换行规则、字体度量、编号/制表位偏差 | 随 L1 一起做（同一份数据） |
| **L3 像素** | 逐页位图差异 | Word 导出 PDF / LibreOffice PDF / 上游 viewer | 边框、背景、图片、下划线等视觉细节 | 规划中（M2） |
| **L4 交互** | 选区矩形、批注锚点、搜索高亮 | 由 L1 的坐标派生 | 锚点漂移 | 已有测试，但缺坐标真值 |

**为什么 L1 排在最前**：页数不一致 = 文档整体错位，是最严重、最容易观测、最便宜测量的错误；而 L3 像素比对需要光栅化工具链（本机暂缺），成本高、信息量低（1% 的像素差可能只是抗锯齿）。先做 L1，用 L3 兜底。

## 4. 参照物矩阵（含本机实测可用性）

| 参照 | 是什么 | 获取方式 | 本机实测（2026-12-09, Windows 11 + Word 16.0） | 在体系中的定位 |
|---|---|---|---|---|
| **Word COM 几何** | Word 自己报告的每段 `(page, x, y)`（`Range.Information`），点单位 | `tools/word-oracle/record-word-oracle.ps1` | ✅ **可用**：`docx-viewer.docx` 135 段 / 14 页，耗时 6.7s | **主参照（L1/L2）** |
| **Word 导出 PDF** | Word 的权威版面，供像素层与离线存档 | Word GUI 导出，或 COM `ExportAsFixedFormat` / `SaveAs2` | ❌ **本机 COM 阻塞**：两种调用均超时（>5min），疑似需要交互桌面/打印栈 | 主参照（L3），需在 CI 或 GUI 上补 |
| **LibreOffice headless** | 开源排版器导出的 PDF，作为无 Word 环境的交叉校验 | `soffice --headless --convert-to pdf` | ❌ 本机未安装 | 次参照（CI 用） |
| **上游 `@extend-ai/react-docx`** | 第三方 DOM 实现，已在 `tools/extend-reference` 依赖（0.15.0） | 现成可跑 | ✅ 已 vendored | **归因参照，不是正确性标准** |
| **自截图基线** | 仓库既有 240 张矩阵基线 | `pnpm baseline:visual` | ✅ | 只做回归，不参与保真判定 |

**关键认知**：上游自己也只做到"1000 份样本中 990 份可渲染，页数匹配 799（80.71%）"。所以**"和 Word 完全一致"不是可达目标**，"偏差被度量、只许变好"才是。上游的价值在于方法论与归因，不在于它是对的。

## 5. 语料规范

### 5.1 目录

```text
tests/fidelity-corpus/
  word-oracle.json            # corpus 清单：case 列表 + 阈值
  sources/                    # 输入 DOCX（与上游同字节，不可改）
    <case-id>.docx
  oracles/                    # 参照制品（Word 几何，可选 PDF）
    <case-id>/
      oracle.json
      reference.pdf           # 可选（L3 用）
```

### 5.2 case 清单字段（schema v1）

字段刻意对齐上游 `word-oracle` 契约的子集，便于将来双向复用：

```json
{
  "schemaVersion": 1,
  "corpus": { "id": "docx-fidelity", "revision": "2026-12-09" },
  "cases": [
    {
      "id": "chinese-mixed",
      "source": { "path": "sources/chinese-mixed.docx", "sha256": "…64 hex…" },
      "oracle": {
        "provider": { "id": "microsoft-word-desktop", "version": "16.0", "build": "…" },
        "capturedAt": "2026-12-09T14:00:00Z",
        "environment": {
          "platform": "Windows 11 24H2 x64",
          "locale": "zh-CN",
          "fontSet": { "policy": "pinned", "fingerprintSha256": "…" }
        },
        "pageCount": 14,
        "sections": [{ "widthPt": 612, "heightPt": 792, "marginsPt": { "top": 50.4, "bottom": 50.4, "left": 57.6, "right": 57.6 } }],
        "paragraphCount": 135,
        "artifact": "oracles/chinese-mixed/oracle.json"
      },
      "thresholds": {
        "maxParagraphCountDelta": 0,
        "minPageHitRatio": 0.98,
        "maxDyP95Px": 2,
        "maxDyPx": 8,
        "maxDxP95Px": 4
      }
    }
  ]
}
```

### 5.3 为什么必须冻结

参照只有在**可复现**时才有比较意义。因此每个 case 至少冻结：

- 输入 DOCX 的 SHA-256；
- 排版器标识（Word 版本 + build）；
- 导出/采集环境（locale、平台）；
- **字体集指纹**（Word 的行高与断行直接由字体度量决定，换字体等于换参照）；
- 采集时间。

任何一项变化（换 Word build、换字体、换机器 locale），必须产生新的 `referenceId`，不允许"顺手覆盖"。

## 6. 指标与阈值

### 6.1 硬门槛（无条件阻断）

| 指标 | 定义 | 起步阈值 |
|---|---|---|
| `pageCountDelta` | 我方页数 − Word 页数 | `0` |
| `pageSizeRelativeDiff` | 每页宽高（pt→px）相对误差 | `≤ 0.001` |
| `paragraphCountDelta` | 段数差（少/多段即解析或分页错误） | `0` |

### 6.2 几何指标（本体系的主指标）

以**段落首个字符的锚点**为单位比较，Word 侧取 `Range.Information(3,5,6)`，我方取该段首个文本 span 的 `getBoundingClientRect`，统一换算为 CSS px（`px = pt × 4/3`）。

| 指标 | 定义 | 用途 |
|---|---|---|
| `pageHitRatio` | 页号一致的段落占比 | 跨页/分页正确性（最重要） |
| `dyMedianPx` / `dyP95Px` / `dyMaxPx` | 垂直偏移的分位数 | 行高、段距、上下标、行距规则 |
| `dxMedianPx` / `dxP95Px` | 水平偏移的分位数 | 缩进、编号、制表位（诊断为主） |
| `gapRuns` | 连续偏移超阈值的最长段落串 | 定位"某一类段落整体偏移"这类系统性错误 |

**为什么不直接比 x,y 单点**：单点差异不可归因。分位数 + 连续串能区分"全局差 1px（字体度量）"和"某个段落差 40px（结构性 bug）"，后者才是要修的东西。

### 6.3 像素指标（L3，与上游同名，便于跨项目对照）

`meanAbsoluteDiff`、`rootMeanSquareDiff`、`mismatchRatio`、`layoutStructureDiff`，以及 `maxPageDimensionRelativeDiff`、`maxPageAspectRatioRelativeDiff`。

算法要点：两页先按 `comparisonWidth/Height` 归一到同尺寸；`tolerance` 为"距离 ≤ 多少视为相同"；`inkThreshold` 为"算作有墨迹的 alpha/亮度阈值"；再按 `verticalBands/horizontalBands/gridColumns/gridRows` 切块统计，`layoutStructureDiff` 即块级"有墨/无墨"不一致比例——它比逐像素更接近"版面结构是否错位"。

### 6.4 阈值演进

| 阶段 | 状态 | 规则 |
|---|---|---|
| **M0** | report-only | 只产出偏差表，不阻断；先建立"今天的基线是多少" |
| **M1** | 硬门槛 | 页数 / 页尺寸 / 段数 / `pageHitRatio`；几何分位数仍 report-only |
| **M2** | 全量 | 几何分位数 + 像素指标进 CI；新 case 必须带阈值 |
| **M3** | 收紧 | 按季度把分位数阈值下调，且只许降不许升（需要 ADR 才能放宽） |

阈值不可全局统一：跨页长段落多的 case 天然更松。**阈值写在 case 上，不写在工具里。**

上游也把指标名与阈值取值分开版本化（指标名在 `comparison-contract.mjs`，取值在独立的 `thresholds.json`，按 case 声明，metric 脚本以 sha256 钉死），可直接照抄这个分层。

### 6.5 实测（2026-12-10，维度补齐）

新增维度均已跑出数（详见 [tests/fidelity-corpus/DIMENSIONS.md](tests/fidelity-corpus/DIMENSIONS.md)）：

| 维度 | 结果 |
|---|---|
| 字体指纹 | 214 个 face，摘要写入 `viewer.renderer.fontSetFingerprintSha256` |
| 逐页尺寸/旋转 | PDF 逐页 `widthPt/heightPt/rotation`（Letter 595.32×841.92） |
| 参照哈希 + 导出 profile | `oraclePdf.sha256` + `captureProfile{print,final,updateFields:false}` |
| 行级 + 行网格 | 段落行数差与行 y 偏移；按页行网格（9/9 页行数不同） |
| 页眉页脚 | 文本存在性比对（缺失 header 7 / footer 9） |
| 语义轴 | 计数：插入 2/2、删除 2/4、批注 19/21、脚注 14/14；按 id 集合：缺失修订 4（`deletion-1`/`deletion-20`）、缺失批注 4（id 1/9）、多出修订 2 |
| 文本内容正确性 | 配对段落忽略空白后一致率（`textLooseRatio`），不一致样本可回放 |
| 往返 | 导出→重开 11/11 完全一致（页数/段数/文本序列） |
| 错误细分 | import-timeout / pagination-not-converged / error-state / nothing-rendered |

### 6.6 首次骨架实测（2026-12-09）

| 检查项 | 结果 |
|---|---|
| Word 几何录制 | ✅ **40 个 case**（仓库样本 12 + 外部 MiniPdf 28），最后一个耗时约 6.7s/135 段 |
| 我方采集 | ✅ `capture-viewer.mjs`：滚动扫描虚拟化页面；覆盖正文段落、**表格单元格段落**、页眉页脚单独记录 |
| 上游归因 | ✅ `capture-upstream.mjs`：驱动 `@extend-ai/react-docx` 构建产物，产出第三列（已验证 4 个 case） |
| 批跑与基线 | ✅ `run-fidelity.mjs`：40/40 采集+比对，自动重写 [BASELINE.md](tests/fidelity-corpus/BASELINE.md) |
| CI | ✅ `.github/workflows/docx-fidelity.yml`（report-only，Linux 无需 Word） |
| 硬门槛结果 | **24/40 FAIL**：页数不一致 14 个、页命中 <98% 18 个、配对覆盖 <90% **7** 个（口径修正后）；`dy P95` 中位数 **192.3px** |
| 缺失分类 | Word 有而我们没有的段落：**unanchored 121 / absent 33** —— 79% 是测量缺口（文本在页面上但无锚点），不是渲染缺陷 |
| 像素层结果 | 28 个 external case 配到 **119 张 Office 页面图**；17 个可 1:1 配对，`mismatchRatio` 中位数 **7.6%**，最好 1.4%、最差 89.9%（`Fabrikam`）；`layoutStructureDiff` 中位数 41.7%，只宜作趋势指标 |
| 归因结论（4 case 可比） | **3/4 我们优于或等于上游**；`page-sizes`：Word 7 页 / 我们 6 / 上游 5，`dyP95` 710 vs 728；`chinese-mixed`：67 vs 76。垂直漂移是 **DOM 排版的共有天花板**，不是我们独有的回归 |
| Word 导出 PDF | ❌ COM 下阻塞（`ExportAsFixedFormat`/`SaveAs2` 均 >5min）；L3 改用 Office Render Corpus 自带的 Office 页面图 |
| 像素层 | ✅ `pixel-compare.mjs`（chromium canvas，零新依赖）：同图 0、平移 4px 触发 FAIL、页数不等 exit 2；批跑用 `--pixels` 接入，截图以 DSF 1.5625（150/96）对齐 Office 页面图密度 |
| 段落分类 | ✅ 一对不上的段落拆成 `unanchored`（文本在页面上但无锚点）/ `absent`（真的没渲染），Word 对图形报的 `"/"` 占位不计入分母 |

> 完整排名与逐 case 明细见 [tests/fidelity-corpus/BASELINE.md](tests/fidelity-corpus/BASELINE.md)（自动生成）与 [NOTES.md](tests/fidelity-corpus/NOTES.md)（人工结论）。

## 7. 归因矩阵

同一批 case，三列并排：

```text
Word（参照）      上游 react-docx        我们
   y=54.0            y=54.5              y=80.2   ← 我们独有 → 修我们
   y=54.0            y=78.9              y=78.5   ← 共有天花板 → 记录，不追
```

判定规则：

| 现象 | 结论 | 处置 |
|---|---|---|
| 三方不一致，我们偏差最大 | 我们的 bug | 进 issue 必修 |
| 上游与我们同样偏 | 共有近似（DOM 排版天花板） | 记入 `known-gaps.md`，不排期 |
| 我们接近 Word，上游偏 | 正常 | 不处理 |
| 我们与 Word 一致但上游不一致 | 检验语料或采集是否出错 | 复核 |

没有第三列时，任何偏差都只能靠猜——这正是过去两年反复打补丁的根因。

## 8. 归因之外：现有机制要怎么摆

新体系不替换旧机制，而是补上缺失的一轴：

```text
L0 语义   ← tests/unit + tests/component（已有）
L1/L2 几何 ← tools/word-oracle + tests/fidelity-corpus（本文件新建）
L3 像素   ← 同一 corpus 的 PDF + 比对工具（M2）
L4 交互   ← tests/blackbox（已有，锚点坐标由 L1 校准）
UI 外壳   ← tests/visual + ux_parity（已有，保持不动）
```

## 9. 语料清单

### 9.1 仓库内种子（可直接开工，无需外部依赖）

已归档到 `tests/fidelity-corpus/sources/`，「参照」列为已录制的 Word oracle（页/段）。

| case | 覆盖特征 | 优先级 | 参照状态 |
|---|---|---|---|
| `chinese-mixed.docx` | 中英混排、东亚字体回退 | P0 | ✅ 1 页 / 8 段 |
| `invoice-table.docx` | 表格、合并单元格、金额对齐 | P0 | ✅ 1 页 / 45 段 |
| `page-sizes.docx` | 多 section、混合页面尺寸（A4/Letter、横竖） | P0 | ✅ 7 页 / 65 段 |
| `table-structures.docx` | 复杂表格结构（452 段，分页压力大） | P1 | ✅ 3 页 / 452 段 |
| `sections-columns.docx` | 分栏 | P1 | ✅ 4 页 / 41 段 |
| `report-with-image.docx` | 浮动图片、环绕 | P1 | ✅ 2 页 / 9 段 |
| `docx-viewer.docx`（= `demo.docx`/`legal-contract.docx` 同字节，14 页 135 段） | 标题层级、正文流；录制耗时 6.7s | P0 | ⬜ 待录 |
| `docx-fields-controls.docx` | 域、表单控件 | P1 | ⬜ 待录 |
| `docx-embedded-objects.docx` | 嵌入对象 | P2 | ⬜ 待录 |
| `review-tracked-{insert,delete}.docx`、`review-comments.docx`、`review-threads*.docx` | 修订、批注、gutter | P1 | ⬜ 待录 |
| `test-data/corpus/docx-{two-columns,merged-table,comments,svg-pictures}.docx` | 小型定点样本 | P1 | ⬜ 待录 |

> 补充：历史 bug 全部集中在"网页粘贴进 Word"的产物（字符边框 `w:bdr` + 段落边框 `w:pBdr` + 悬挂缩进），此类样本必须单列一个 case（PR #359 的回归）。

### 9.2 外部语料

完整清单见 [tools/word-oracle/SOURCES.md](tools/word-oracle/SOURCES.md)（含许可证与核实状态）。三条最要紧的：

- **`happendev/office-render-corpus`**（HuggingFace）：**5,178 份 DOCX + 5,118 份 Office 导出 PDF + 74,201 张 Office 原生页面图**（150 dpi，EMF/XPS 双路径渲染）。许可为 ENU + OGL v3 / Apache-2.0，可商用、需署名。**这是扩量的首选**，且有现成 PDF，无需在本机重导。
- **上游 react-docx 的语料未开源**（`tests/fidelity-corpus` 404）——只能复用它的契约设计，不能复用样本。
- **LibreOffice 的 docx 测试数据是解析回归语料**（断言 UNO 属性 / XML XPath / `layout.xml`），没有像素基线；它适合做交叉校验，不适合当门禁。

结构回归可用的干净语料：Docling `tests/data/docx`（MIT，含 Markdown 真值）、Mammoth `test-data`（BSD，HTML 真值）、docx-rs `fixtures`（MIT，模型快照）。

## 10. 运行手册

```powershell
# 1) 录一份 Word 几何参照（已实测可用）
powershell -NoProfile -ExecutionPolicy Bypass -File tools/word-oracle/record-word-oracle.ps1 -Docx tests/fidelity-corpus/sources/chinese-mixed.docx -OutDir tests/fidelity-corpus/oracles -CaseId chinese-mixed
# → tests/fidelity-corpus/oracles/chinese-mixed/oracle.json

# 2) 重建语料清单（保留已有 case 的阈值）
node tools/word-oracle/build-corpus-manifest.mjs

# 3) 采我方几何（先起 demo：pnpm --filter=demo dev）
node tools/word-oracle/capture-viewer.mjs --case chinese-mixed --base-url http://localhost:5173

# 3) 比对并出偏差表
node tools/word-oracle/compare-oracle.mjs `
  --oracle output/word-oracle/chinese-mixed/oracle.json `
  --viewer output/fidelity/chinese-mixed/viewer.json
```

退出码约定：`0` 通过；`1` 硬门槛失败；`2` 参照/采集文件损坏或版本不匹配。`--gate` 未指定时恒为 0（report-only）。

DOM 采集锚点（已存在于 `packages/vue-docx`）：

| 选择器 | 含义 |
|---|---|
| `[data-docx-page-surface]` | 一页纸面 |
| `[data-docx-page-index]` | 页序号 |
| `[data-testid="editor-paragraph"]` | 段落 host |

## 11. 已知局限

1. **本机 Word 的 PDF 导出在 COM 下阻塞**（`ExportAsFixedFormat` 与 `SaveAs2` 都超时）。L1 不受影响；L3 需在 CI、GUI 手工导出，或安装 LibreOffice 作为替代。已记录为环境问题，不是设计缺陷。
2. **Word 版本/字体集差异会改变参照**。同一份 docx 在 Word 16.0 + 微软雅黑 与 Word 16.0 + 缺失雅黑（回退字体）下页数可能不同。参照必须绑定环境，不能跨机器复用。
3. **上游 80.71% 说明"完全一致"不可达**。目标应写成"偏差收敛"，而非"通过/不通过"的二元论。
4. **已知设计债会压低 `pageHitRatio`**：`pagination-layout.ts` 以 `allowParagraphLineSplitting: false` 调用分页引擎，跨页段落整段推移。这会让几何比对长期偏红——这是真实缺陷，正是本体系要暴露的东西，不应通过放宽阈值掩盖。
5. **几何锚点只覆盖段落级**。表格行高、单元格内换行、文本框内排版需扩展采集契约（M2）。

## 12. 路线图

| 阶段 | 内容 | 完成判据 |
|---|---|---|
| **M0**（本周） | 录制 Word 几何参照；`compare-oracle.mjs` 出偏差表 | ✅ 参照侧完成（6 case）；⬜ 差我方采集这一半 |
| **M1** | 我方采集脚本（Playwright + DOM 锚点）；页数/页尺寸/段数/`pageHitRatio` 进门禁 | PR 因页数不一致而红 |
| **M2** | 像素层 + 归因矩阵（Word / 上游 / 我们三列）+ LibreOffice 交叉校验 | 能自动判定"我们独有"还是"共有天花板" |
| **M3** | 语料扩到 30+；阈值按季度收紧；偏差趋势进周报 | 偏差曲线持续下降 |

## 13. 反模式（明确不做）

- ❌ 断言 CSS 字符串当作排版正确（`assert.match(html, /border-left-style:none/)` 只能证明补丁被执行）。
- ❌ 把自截图基线更新成"新样子"当作修复完成。
- ❌ 用"和上游一致"替代"和 Word 一致"。
- ❌ 为了让门禁变绿而放宽阈值——放宽必须走 ADR 并记录原因。
- ❌ 在 case 之外调容差（阈值只属于 case）。

# tests/fidelity-corpus

DOCX 渲染保真的语料与参照目录。方法论见 [eval.md](../../eval.md)；录制与比对工具见 [tools/word-oracle](../../tools/word-oracle/README.md)。

项目的总目标、验收优先级和完成条件见 [DOCX 预览保真验收规则](ACCEPTANCE.md)。

## 结构

```text
tests/fidelity-corpus/
  word-oracle.json          # corpus 清单：case 列表 + 默认阈值（由脚本生成，勿手改结构）
  sources/                  # 输入 DOCX（字节冻结，纳入版本库）
    <case-id>.docx
  oracles/                  # 参照制品（由 Word 录制）
    <case-id>/
      oracle.json           # 段落级 (page, x, y) 锚点 + 页几何 + 字体统计
      reference.pdf         # 可选：仅当录制时显式要求导出
```

## 添加一个 case

```powershell
# 1) 放入源文件（保证字节不再变动）
Copy-Item <某处>.docx tests/fidelity-corpus/sources/<case-id>.docx

# 2) 用本机 Word 录制参照
powershell -NoProfile -ExecutionPolicy Bypass -File tools/word-oracle/record-word-oracle.ps1 `
  -Docx tests/fidelity-corpus/sources/<case-id>.docx `
  -OutDir tests/fidelity-corpus/oracles `
  -CaseId <case-id>

# 3) 重建清单（保留已有 case 的阈值）
node tools/word-oracle/build-corpus-manifest.mjs
```

## 判定

`compare-oracle.mjs` 按 `word-oracle.json` 里每个 case 的 `thresholds` 判定：

| 阈值 | 含义 | 默认 |
|---|---|---|
| `maxPageCountDelta` | 页数差 | `0`（硬门槛） |
| `maxParagraphCountDelta` | 段数差 | `0`（硬门槛） |
| `minPageHitRatio` | 页号一致的段落占比 | `0.98` |
| `maxDyP95Px` | 垂直偏移 p95（CSS px） | `2` |
| `maxDyPx` | 垂直偏移最大值 | `8` |
| `maxDxP95Px` | 水平偏移 p95（诊断） | `4` |

阈值写在 **case 上**，不写在工具里：跨页长段落多的文档天然更松，放宽必须在该 case 的条目里留痕。

## 现状

当前 **40 个 case**：仓库自有 12 个（含表格、分栏、浮图、域、修订、中文混排）+ 外部 `sources/external/` 28 个（MiniPdf 子集，许可见 [sources/NOTICE.md](sources/NOTICE.md)）。
每次批跑后由 `run-fidelity.mjs` 重写 [BASELINE.md](BASELINE.md)；人工结论写在 [NOTES.md](NOTES.md)。

下表为最早的 6 个种子 case（首次测量），全量排名见 BASELINE.md。

| case | 页数 | 段数 | 覆盖特征 | 参照 | 首测页命中率 |
|---|---:|---:|---|---|---:|
| `chinese-mixed` | 1 | 8 | 中英混排、东亚字体回退 | ✅ 已录 | 100% |
| `invoice-table` | 1 | 45 | 表格、金额对齐 | ✅ 已录 | 100%（配对覆盖 8.9%，见下） |
| `page-sizes` | 7 | 65 | 多 section、混合页面尺寸（A4/Letter/横竖） | ✅ 已录 | **49.2%（少排 1 页）** |
| `table-structures` | 3 | 452 | 复杂表格结构 | ✅ 已录 | 75.0%（少排 1 页） |
| `sections-columns` | 4 | 41 | 分栏 | ✅ 已录 | 94.1% |
| `report-with-image` | 2 | 9 | 浮动图片、环绕 | ✅ 已录 | 100%（配对覆盖 55.6%） |

首测明细与结论见 [BASELINE.md](BASELINE.md)。要点：**水平 dx 中位数为 0，垂直随文档长度累积漂移**；多行段落每段少 12–16px、列表段落每段少 6–7px；`page-sizes` 与 `table-structures` 各少排一页。

已知采集缺口：`[data-testid="editor-paragraph"]` 只挂在正文段落，**表格单元格段落未采集**，所以表格类 case 的配对覆盖低——先补锚点，再解读这两个数字。

> 待补：`w:bdr` + `w:pBdr` + 悬挂缩进的"网页粘贴"样本（PR #359 的回归类）、跨页长段落样本（暴露 `allowParagraphLineSplitting=false` 的设计债）。

## 扩量

外部语料（Office Render Corpus 等）的接入方式与许可证注意事项见
[SOURCES.md](../../tools/word-oracle/SOURCES.md)。要点：带 Office 真值的语料不要在本机重导 PDF，直接用其 `.pdf` 抽锚点即可。

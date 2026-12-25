# 外部语料与对照工具清单（SOURCES.md）

> 调研日期 2026-12-09。核实标记：✅ = 调研期间实际抓取目录/README 确认；⚠️ = 存在但规模/细节为估算；❌ = 无法核实或公开不存在。
> 其中 **Office Render Corpus** 与 **上游 word-oracle 契约** 两项已二次复核（本文档作者直接抓取 README / 脚本确认）。
> 用途：为 [eval.md](../../eval.md) 的 L1（几何）与 L3（像素）提供语料与工具，避免"自己攒经验"这一最慢的路径。

## 0. 三条结论

1. **不必自己攒语料**：`happendev/office-render-corpus`（HuggingFace）公开提供 **5,178 份 DOCX + 5,118 份 Office 导出 PDF + 74,201 张 Office 原生页面图**，正是上游 react-docx 用私有语料在做的事，但已授权、可商用。
2. **上游的语料没开源**：`extend-hq/react-docx` 的 `tests/fidelity-corpus` 返回 404（✅），仓库里只有 manifest 契约、脚本和阈值设计。**能复用的是它的方法论，不是它的 1,000 份样本。**
3. **LibreOffice 的 docx 语料是"解析回归"语料，不是"渲染真值"**：断言的是 UNO 模型属性 / 导出 XML 的 XPath / `layout.xml` 的几何 dump，没有 PNG 基线与像素 diff。它适合做**交叉校验**，不适合当门禁。

## 1. 带 Office 真值的语料（最高价值）

| 语料 | URL | 许可 | 规模 | 对我们的用法 | 状态 |
|---|---|---|---|---|---|
| **Office Render Corpus** | <https://huggingface.co/datasets/happendev/office-render-corpus> | 混合：NapierOne 源 = ENU + OGL v3；MiniPdf 源 = Apache-2.0（见 `LICENSES.md`） | docx：napierone 5,000 / minipdf 178 = **5,178**；Office PDF **5,118**；页面图 **74,201**（napierone 14.92 GiB + minipdf 0.08 GiB） | **L1 + L3 的主语料**：每份 docx 旁有同名 `.pdf`（Office 导出），`images/docx/<source>/<method>-NNNNN.tar` 内是按 EMF 与 XPS 两条路径渲染的 150 dpi 页面图 | ✅ 已复核 |

目录契约（✅ 读 README 确认）：

```text
documents/docx/<source>/...       输入 + 同名 .pdf + NOTICE.md
images/docx/<source>/*.tar        页面图（约 1 GiB/tar，150 dpi：Letter = 1275×1650）
index/documents.csv               每份输入：path, sha256, size, pdf, pdf note, licence
index/renders.csv                 每次页面图渲染：method, status, page count, tar
index/pages.csv                   每张页面图：tar, member, sha256, size
```

> 注意：150 dpi 与我们 96 dpi 的 CSS px 不同。要么把参照图降到 96 dpi（Letter 816×1056），要么以 DSF=1.5625 渲染，两者等价。

## 2. 结构/解析回归语料（有期望输出，但无版面真值）

| 语料 | URL | 许可 | 规模 | 期望输出形式 | 状态 |
|---|---|---|---|---|---|
| LibreOffice `ooxmlexport` 数据 | <https://github.com/LibreOffice/core/tree/master/sw/qa/extras/ooxmlexport/data> | GitHub 元数据标 GPL-3.0；LO 上游实为 MPL-2.0 / LGPLv3 混合，**商用前须核 COPYING** | ≈600 个文件 | `.cxx` 里的 UNO 属性断言 / `word/document.xml` 的 XPath | ⚠️ |
| LibreOffice `ooxmlimport` 数据 | 同上 `/ooxmlimport/data` | 同上 | ≈100 个 | 同上 | ⚠️ |
| LibreOffice `sw/qa/extras/layout` | <https://github.com/LibreOffice/core/tree/master/sw/qa/extras/layout> | 同上 | `layout.cxx` ×6 + data | **版面几何真值**：`SW_DEBUG=1` + F12 导出 `layout.xml`（每段/每行位置尺寸），XPath 断言 | ✅ |
| Apache POI `test-data/document` | <https://github.com/apache/poi/tree/trunk/test-data/document> | Apache-2.0 | ≈170 个（.doc/.docx 混合） | 无（Java 断言模型） | ⚠️ |
| Pandoc `test/docx` | <https://github.com/jgm/pandoc/tree/main/test/docx> | **GPL-2.0** | ≈60 组 `X.docx` + `X.native` | **语义真值**（AST），可做结构回归；GPL 传染，只做本地参考 | ⚠️ |
| Mammoth `test/test-data` | <https://github.com/mwilliamson/mammoth.js/tree/master/test/test-data> | BSD-2-Clause | ≈20 个 | HTML 期望输出 | ✅ |
| python-docx `tests/test_files` | <https://github.com/python-openxml/python-docx/tree/master/tests/test_files> | MIT | ≈20 个 | pytest 断言 | ✅ |
| docx-rs `fixtures` | <https://github.com/bokuweb/docx-rs/tree/main/fixtures> | MIT | ≈25+ case | **JSON 文档模型快照**（含中文 case） | ✅ |
| Docling `tests/data/docx` | <https://github.com/docling-project/docling/tree/main/tests/data/docx> | MIT | ≈24 份 + `groundtruth/*.md` | Markdown 真值（富表格、SDT、东亚编号） | ✅ |

## 3. 大规模真实文档（只有输入，无真值）

| 语料 | URL | 许可 | 规模 | 状态 |
|---|---|---|---|---|
| SuperDoc docx-corpus | <https://github.com/superdoc/docx-corpus> · <https://huggingface.co/datasets/superdoc-dev/docx-corpus> | 仓库 MIT；**文档本体来自 Common Crawl，版权未明** | ≈1,101,544 份、76 语种，中文 40,478 份；`https://docxcorp.us/documents/<sha256>.docx` 可单份取 | ✅ |

> 用途：压力测试与"真实世界怪异文档"采样。**不要**把它的文档当真值语料（无参照渲染），只作为输入多样性来源。

## 4. 不能当语料用的（已排查）

| 仓库 | 实际情况 | 状态 |
|---|---|---|
| dotnet/Open-XML-SDK | `test/.../Assets/` 是 C# 资产清单代码，没有二进制 docx 语料 | ✅ |
| ONLYOFFICE/DocumentServer | AGPL-3.0；公开目录未发现测试 docx 语料 | ✅ |
| VolodymyrBaydalka/docxjs（docx-preview） | Apache-2.0；`tests/` 无公开语料 | ✅ |
| extend-hq/react-docx 的 `tests/fidelity-corpus` | 404，未开源 | ✅ |

## 5. 参照渲染机制

| 方案 | 许可 | 真值可信度 | 我们的用法 | 状态 |
|---|---|---|---|---|
| **Word 桌面 + COM** | 需 Word 授权 | ★★★★★ | 主参照；本机已跑通几何（见 `tools/word-oracle`） | ✅ 已实测 |
| Microsoft Graph `?format=pdf` | 随 M365 订阅 | ★★★★ | 第二参照；字体为 provider-managed，无法固定字体指纹 | ✅ |
| **LibreOffice headless** | GPL-3.0（实为 MPL-2.0/LGPLv3） | ★★★ | CI 交叉校验：`soffice --headless --convert-to pdf --outdir <dir> <file>`；批量时每进程独立 `-env:UserInstallation=file:///tmp/lo-N`；`unoserver`（MIT）适合池化 | ✅（参数语法） |
| betteroffice（Rust OOXML） | Apache-2.0 | ★★ | 第三意见 | ⚠️ |
| Aspose.Words / Apryse | 商业 | ★★★★ | 仲裁用，暂不必要 | ❌ |

## 6. 字体度量对齐（最容易被忽略的隐性风险）

| Word 字体 | 同度量开源替代 | 许可 | 状态 |
|---|---|---|---|
| Calibri | **Carlito** | OFL | ✅ |
| Cambria | **Caladea** | OFL | ✅ |
| Arial | **Arimo** | OFL | ✅ |
| Times New Roman | **Tinos** | OFL | ✅ |
| Courier New | **Cousine** | OFL | ✅ |
| Segoe UI | **Selawik** | OFL-1.1 | ✅ |
| **Aptos / Aptos Narrow**（Word 2023+ 默认） | **无同度量替代** | — | ✅ |
| 宋体 / 微软雅黑 / 黑体 | **无公认同度量替代** | — | ❌ |

补充：`extend-ai/office-fonts` 不是独立仓库，而是 `extend-hq/duke-office` 里 `packages/office-fonts` 的产物（tag `office-fonts-v*` → GitHub Release 上的 tgz），只含 Carlito/Arimo/Cousine/Tinos 四族 + `fonts.conf` 别名配置，全部 SIL OFL。**它分发的是替代字体，不是 Office 原字体。**

结论：**中文字体是我们最大的度量不确定性**。中文 case 的 y 偏差要先排除字体差异，再归因到排版逻辑。

## 7. 比对工具

| 工具 | 许可 | 能力 | 用法 | 状态 |
|---|---|---|---|---|
| **odiff** | MIT | SIMD 像素 diff，抗锯齿检测、阈值、diff 图 | L3 首选 | ✅ |
| **pixelmatch** | ISC | 纯 JS 最小 diff | 无原生依赖时用 | ✅ |
| **pdfplumber** | MIT | 逐字符 bbox | 从 Word PDF 抽"首字形锚点"，作为 PDF 侧的 L1 | ✅ |
| **pdf.js** | Apache-2.0 | `getTextContent()` 带 transform | 浏览器内同栈抽取 | ✅ |
| **poppler `pdftotext -tsv` / `-bbox-layout`** | GPL-2.0 | 词/行/块框 | 最省事；`pdftoppm` 固定 dpi 栅格化 | ✅ |
| PyMuPDF | **AGPL-3.0** | 强，但传染 | **避免** | ✅ |
| diff-pdf / pdfcompare | GPL-2.0 / Apache-2.0 | CLI / Java 逐页比对 | 仅内部脚手架 | ✅ |

## 8. 上游 word-oracle 的可借用参数结构（✅ 已读源码）

- 参照冻结项：docx sha256、Word PDF sha256、case/reference/provider/captureProfile id、导出选项（print/screen、final/markup、updateFields、PDF-A）、渲染器名/版本/build/渠道、locale/timezone/platform、**字体策略 + 字体指纹 sha256**（Fontconfig 逐 face 的 `PostScript名` + 版本 + 字体文件哈希，排序后整体取哈希）、逐页 pageCount/宽高(pt)/rotation、栅格化设置。
- 指标与阈值**分离版本化**：指标名 `meanAbsoluteDiff` / `rootMeanSquareDiff` / `mismatchRatio` / `layoutStructureDiff`，加上 `maxPageDimensionRelativeDiff` / `maxPageAspectRatioRelativeDiff`；具体取值写在独立的 `thresholds.json` 里，按 case 声明，metric 脚本以 sha256 钉死。
- 判定顺序：**页数集合完全相等 → 页面尺寸/长宽比 → 像素 → 结构（条带墨量 + 网格）**；页数不等直接失败。
- 能力基线（其 `docs/word-parity-report.md`）：新样本 1,000 份中 998 份可读、991 份合格参照，**页数匹配 799/990 = 80.71%**。这不是"他们的 bug"，而是 DOM/CSS 排版的现实天花板——**所以我们的阈值必须按 case 分布定，不能一刀切，也不能以"100% 一致"为目标**。

## 9. 最小可行组合（建议）

| 层 | 选用 | 理由 |
|---|---|---|
| 语料（L1 起步） | 仓库内 14 份真实样本（已录 4 份参照） | 零下载、覆盖历史 bug |
| 语料（扩量） | Office Render Corpus 的 docx 子集（抽样 100 份起步） | 有 Office PDF + 页面图，L1/L3 都能用；许可可商用 |
| 语料（结构回归） | Docling `tests/data/docx` + Mammoth `test-data`（MIT/BSD） | 体量小、许可干净 |
| 主参照 | Word COM 几何（本地录制，已跑通） | 免 PDF 解析、免光栅化 |
| 次参照 | LibreOffice headless（CI） | 无 Word 环境的交叉校验 |
| 归因参照 | 上游 `@extend-ai/react-docx`（已 vendored 在 `tools/extend-reference`） | 判断"共有天花板 vs 我们独有" |
| 几何比对 | `tools/word-oracle/compare-oracle.mjs`（已可用） | 零依赖 |
| 像素比对 | odiff（MIT）+ poppler 栅格化 | 许可干净、快 |

## 10. 许可证风险

1. **GPL 传染**：Pandoc（GPL-2.0）、diff-pdf（GPL-2.0）、poppler 工具（GPL-2.0）、PyMuPDF（AGPL-3.0）只能在本机/内部脚手架使用，**不得进产品依赖链**。
2. **LO 语料许可不明**：`LibreOffice/core` 的测试数据上游实际是 MPL-2.0/LGPLv3 混合，GitHub 元数据标 GPL-3.0。**只本地参考，不要入库**。
3. **SuperDoc 语料**：文档本体版权未明（Common Crawl 抓取），仅作输入多样性，不入库、不分发。
4. **Office Render Corpus**：可入库但**必须保留 NOTICE + 出处**（OGL v3 要求署名）。
5. **字体**：只分发 OFL 同度量替代（Carlito/Caladea/Arimo/Tinos/Cousine/Selawik）；**不得分发 Calibri/宋体等 Office 原字体**。

## 11. 下一步（可直接执行）

1. 用 Office Render Corpus 抽 100 份 docx（英文、含表格与页眉页脚），批量跑 `record-word-oracle.ps1`？——**不必**：该数据集已带 Office PDF，直接走 pdfplumber 抽锚点即可，省去本机 Word 批量导出的时间。
2. 用 Docling + Mammoth 的 MIT/BSD 语料补"结构回归"case（小、免费、许可干净）。
3. 中文 case 单独建一组：先固定字体（Carlito/Caladea 只能覆盖西文，中文用系统字体并在 manifest 里记 `fontPolicy=host`），把字体造成的偏差从排版 bug 里分离出来。
4. L3 像素层先用 `odiff` 在 10 份样本上与 Office 页面图对齐，确认 150→96 dpi 的换算与 `comparisonWidth` 归一化无误，再扩量。

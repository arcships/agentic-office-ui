# 全景 Office、WPS 与国标 `.ofd` 量化评价标准与验收规范（v2.0）

> 版本：`v2.0`（2026-12-26）
> 配套架构方案：[wps-and-ofd-support-plan.md](../plan/wps-and-ofd-support-plan.md)
> 配套评审汇报包：[office-full-format-review-pack.md](../plan/office-full-format-review-pack.md)
> 配套评测语料：[tests/wps-ofd-corpus/README.md](../../tests/wps-ofd-corpus/README.md)（**34 份**真实二进制样本 + **34 份** Ground-Truth Oracle：30 份正面/伪装 + 4 份负面安全边界）
> 判定纪律：继承 [tests/fidelity-corpus/ACCEPTANCE.md](../../tests/fidelity-corpus/ACCEPTANCE.md)——**禁止合成单一平均分，禁止用低优先级收益抵消高优先级退化，禁止删样本或移动分母**。

---

## 一、判定优先级顺序

所有样本按严格优先级逐关判定（前一关失败则该样本总评不通过）：

**`G0` 容器嗅探与安全边界 → `G1` 内容完整性与资产提取 → `G2` 排版几何与公式计算 → `G3` 人类编辑与 L1 Agent 会话 → `G4` 按标准输出与保签章往返 → `G5` 工程纯净性与 CI 零回归**

单样本单关状态枚举：`PASS` / `FAIL` / `UNVERIFIED` / `N/A`（缺工具或缺参照仅能记为 `UNVERIFIED`，不得计为 `PASS`）。

---

## 二、六道硬性验收关卡（`G0`–`G5`）

| 关卡 | 评价维度 | 硬性通过阈值 | 对应样本 / 验证方式 |
| :--- | :--- | :--- | :--- |
| **`G0`** | **容器嗅探与安全边界** | • 全部 **34 份**样本 `detectSourceFormat` 判定 `{ family, format }` 准确率 **100% (34/34)**；<br>• 全部 **8 份伪装后缀样本**（OOXML 伪 `.wps/.et`、OLE2 伪 `.xlsx`、RTF 伪 `.doc`、HTML 表格伪 `.xls`、MHTML 伪 `.doc`、Word/Excel 2003 XML 伪 `.doc/.xls`）均按真实底层容器路由；<br>• 全部 **4 份负面样本**返回精确类型化错误码：`WPS_CLOUD_POINTER`、`PASSWORD_REQUIRED`、`CORRUPT_CFB`、`IWORK_PREVIEW_PDF_MISSING`；<br>• 耗时上限：单文件嗅探 **≤200 ms**，恶意 FAT 环路 **≤50 ms** 退出且零死循环/零崩溃。 | 全量 34 份样本 |
| **`G1`** | **内容完整性与资产提取** | • 全部 **30 份**正面/伪装样本文字召回率与阅读序匹配率 **100%**（零丢字、零 CP936/GBK/UTF-16 乱码、公文六角括号 `〔2026〕` 与 OFD `CGTransform` 映射文字零误差）；<br>• `=DISPIMG("ID_...", mode)` 图片绑定率 **100%**（0 单元格显示字面量 `=DISPIMG` 或 `#NAME?`）；<br>• `.ofd` `ImageObject` 与 `Seal.esl`（PNG 与嵌套子 OFD 矢量印章）渲染率 **100%**；<br>• `.wps/.doc/.rtf/.mht/.dps/.ppt/.odp` 内嵌 PNG/JPEG 提取与渲染率 **100%**；<br>• HTML/MHTML/2003 XML 解析过程 **0 脚本执行、0 外部网络请求**。 | 30 份正面/伪装样本 |
| **`G2`** | **排版几何与公式计算** | 分层阈值见下表 **2.1**（零 `oscillating` 分页振荡）。 | 30 份正面/伪装样本对比 Oracle |
| **`G3`** | **人类编辑与 L1 Agent** | • 全部 30 份正面/伪装样本均暴露有效 `OfficeEditableSession`（含正确的 `sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy` 元数据）；<br>• 交互点选可发射合规 `OfficeObjectReference`；<br>• `applyAgentTransaction(..., { mode: "review" })` 触发 **0 次整文件重载**并实时呈现视觉提案 Diff；<br>• `rejectProposal` / `rejectAllProposals` 100% 回滚；`undo()` / `redo()` 覆盖人类与 Agent 混合操作。 | 30 份正面/伪装样本 |
| **`G4`** | **按标准输出与保签章往返** | • 所有转换输出（`.wps/.doc/.rtf/.mht/Word2003XML/.odt → .docx`、`.et/.xls/HTML-XLS/Excel2003XML/.ods/.tsv → .xlsx`、`.dps/.ppt/.odp → .pptx`）：输出 bytes 以 `PK\x03\x04` 开头，XML 严格解析零报错，在**全新隔离 Runtime 实例**二次重开后原文 + 编辑内容 **100% 持久化**；<br>• WPS 现代无损输出（`wps-xlsx-dispimg-catalog.xlsx` / `disguised-ooxml-as-et.et`）：`xl/cellimages.xml`、关系与媒体 **100% 保留**；<br>• `.ofd` 双标准输出：<br>  1) 默认增量批注保存后，`OFD.xml`、`Doc_0/Document.xml`、`Doc_0/Pages/**`、`Doc_0/Signs/**` 全部字节 **SHA-256 100% 不变**，且新增批注可被新实例读取；<br>  2) `exportOfdAsPdf()` 输出合法 `%PDF-` 字节，可被 PDFium WASM 打开且页数一致、可见文字与印章；<br>• Apple iWork（`iwork-pages-with-preview.pages`）：批注保存输出合法 `%PDF-` 字节，可在 PDFium 重开并保留批注。 | 30 份正面/伪装样本 |
| **`G5`** | **工程纯净性与 CI 零回归** | • `core-purity`、`verify-core-boundaries`、`pnpm vue:purity`、`pnpm lint:style`、`verify-public-api`、`verify-attribution` 全部 exit 0；<br>• `pnpm-lock.yaml` 零新增依赖；首屏 bundle **0 KB** 增量；零 Worker 泄漏、零 `console.error` / `pageerror`。 | 全仓库 CI 门禁 |

### 2.1 `G2` 分层量化阈值明细

| 文件类别 | 核心指标 | 硬性通过阈值 | 参考真值来源 |
| :--- | :--- | :--- | :--- |
| **`.ofd`（国标版式）** | 页数差 / 尺寸差 / `TextObject` & `StampAnnot` 框偏差 | 页数差 `= 0`；尺寸差 `= 0.0 mm`；96 DPI 下框偏差 **P95 ≤ 1.0 CSS px（对齐度 ≥98%）** | GB/T 33190 解析值 |
| **WPS 现代 `.docx`** | 页数 / 分页收敛 / 图形文本 | 页数对齐率 **≥95%**（公文样本差 `= 0`）；`oscillating = 0`；`wps:txbx`/`wpg:wgp` 零重复零丢字 | Word 16.0 COM |
| **WPS 现代 `.xlsx`** | 公式结果 / `DISPIMG` 矩形 | 公式求值 **100% 精确**；`DISPIMG` 落在目标单元格/合并区边界内（溢出 `≤ 1 px`） | Excel 16.0 COM |
| **WPS 现代 `.pptx`** | 页数 / 元素框 / 动画保留 | 页数差 `= 0`；包围盒 P95 ≤ 2 px；未改页 `<p:timing>` 字节级保留 | PowerPoint 16.0 COM |
| **`.et/.ett/.xls`** | Sheet 数 / 单元格值 / 公式 / 合并格 | Sheet 数、值与公式重算 **100% 精确**；合并格与数字格式 ≥95% | Excel 16.0 COM |
| **`.wps/.wpt/.doc`** | 标题/段落/表格拓扑 / 基础样式 | 拓扑 **100% 精确**；字号、加粗、颜色、对齐 ≥90% | Word 16.0 COM |
| **`.dps/.dpt/.ppt`** | 幻灯片数 / 尺寸 / 形状几何 | 页数 **100% 精确**；尺寸差 ≤1 px；形状包围盒 **IoU ≥ 0.85** | PowerPoint 16.0 COM |
| **`.rtf`（含伪 `.doc`）** | 文本 / 表格 / 样式 / 内嵌图 | CJK/Latin 文本与表格召回 **100%**；基础样式 ≥90%；`\pict` 图像提取 **100%** | Word 16.0 COM |
| **ERP 伪 `.xls`（HTML 表格）** | 单元格 / 合并格 / `x:fmla` 公式 | 文本/数值/公式重算 **100% 精确**；`colspan`/`rowspan` **100% 匹配** | Excel 16.0 COM |
| **MHTML 伪 `.doc`** | 文本 / 表格 / MIME 内嵌图 | 文本与表格 **100% 精确**；`Content-Location` 内嵌 PNG 提取 **100%** | Word 16.0 COM |
| **2003 Flat XML（伪 `.doc/.xls`）** | 文本 / 表格 / R1C1 `ss:Formula` | 文本与单元格值 **100% 精确**；R1C1→A1 公式重算 **100% 精确** | Word / Excel 16.0 COM |
| **`.odt/.ods/.odp/.tsv`** | 段落/表/幻灯片/`of:=` 公式 | 拓扑与 `of:=` 公式重算 **100% 精确**；`.odp` 形状 **IoU ≥ 0.85**；`.ods` 重复空行不触发 OOM | Word / Excel / PowerPoint 16.0 COM |
| **Apple iWork（`.pages`）** | `Preview.pdf` 页数与文本层 | 页数与文本层在 PDFium 中 **100% 匹配**，支持批注与导出 `.pdf` | 内嵌 `Preview.pdf` |

---

## 三、`manifest.json` 与 Oracle JSON Schema

- `tests/wps-ofd-corpus/manifest.json` 字段：`version: 1`、`root`、`oracleRoot`、`containsSensitiveData: false`、`generator`、`seed: 20261226`、`entries[]`（每项含 `id`、`file`、`category`、`kind: "positive"|"disguised"|"negative"`、`bytes`、`sha256`、`declaredExtension`、`actualContainer`、`expectedDetection`、`expectedErrorCode`、`targetStandardExport`、`alternateStandardExport?`、`oracleFile`、`oracleSource`、`gates[]`、`features[]`）。
- 逐例 Oracle（`tests/wps-ofd-corpus/oracles/<id>.json`）按家族记录结构化真值：OFD（页尺寸、`texts`、`customTags`、`seals`、`immutablePartSha256`、`ctmChecks`）、表格类（`sheetNames`、`mergedRanges`、`cells`、`expectedFormulas`、`cellImages`）、文字类（`pageCount`、`paragraphs`、`tables`、`imageCount`）、演示类（`slideCount`、`slideSizePt`、`slides[].shapes[]`）、iWork（`previewPdfPages`、`previewPdfTexts`）、负面安全（`expectedErrorCode`、`maxDetectionMs`、`attackVector`）。

---

## 四、执行与复验命令

```powershell
# 1. 结构完整性与全 34 例协议校验（立即可跑）
node scripts/fixtures/verify-wps-ofd-corpus.mjs

# 2. 重新生成全部 34 份样本与 Office 16.0 COM 真值 Oracle
& "C:\Users\eric8810\AppData\Local\Programs\Python\Python314\python.exe" scripts/fixtures/generate-wps-ofd-corpus.py
```

*注：Office 16.0 COM 在窄列宽下可能把正常数值渲染为 `displayText: "#######"`（如 `legacy-wps-finance.json` 的 `季度汇总!B2`），自动打分 `G2` 须比对精确 `value` 与 `formula`。*

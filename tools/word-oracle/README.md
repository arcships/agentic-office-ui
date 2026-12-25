# tools/word-oracle

把 Microsoft Word 当"参照排版器"，录出可冻结、可复现、可比对的几何真值。

配套文档：[eval.md](../../eval.md)（评价与衡量手段总纲）、[SOURCES.md](SOURCES.md)（外部语料与工具清单）。

## 跨页表格字框回归

启动 demo 后，针对已知含切片表格的文档运行：

```powershell
node tools/word-oracle/check-slice-coverage.mjs output/corpus/random/0006-docx.docx http://localhost:5173 1
node tools/word-oracle/check-slice-coverage.mjs output/corpus/pages6-10/0058-docx.docx http://localhost:5173 1
```

第三个参数是最少受检切片段落数；低于该数、有受检字框异常或正文滚动溢出时退出码为 1，并输出 JSON。探针检查已渲染的表格片段和正文双轴滚动尺寸，不验证整个 DOCX 的源内容覆盖、一般遮挡或字形墨迹，不能单独视为通过[完整验收](../../tests/fidelity-corpus/ACCEPTANCE.md)。

## 现状（2026-12-09 实测，Windows 11 + Word 16.0）

| 能力 | 状态 | 说明 |
|---|---|---|
| 每段 `(page, x, y)` 锚点 | ✅ 可用 | 走 Word 对象模型 `Range.Information`，无需解析 PDF |
| 页数 / 每节页面尺寸与页边距 | ✅ 可用 | 点（pt）单位 |
| 实际使用字体与字号统计 | ✅ 可用 | 供字体策略核对 |
| Word 导出 PDF（COM 自动化） | ❌ 本机阻塞 | `ExportAsFixedFormat` 与 `SaveAs2` 均超时（>5 分钟），疑与交互桌面/打印栈有关；故 `-WithPdf` 默认关闭 |
| 我方几何采集（viewer.json） | ✅ 可用 | `capture-viewer.mjs`：Playwright 驱动 demo，**滚动扫描虚拟化页面**后汇总；覆盖正文段落与表格单元格段落，页眉页脚单独记录 |

滚动采集遇到分页轮次、页数或已见页面的分段／内容版本改变时会丢弃本轮并重扫；缺页、索引不连续或分页持续变化时采集失败。`renderer.paginationState` 记录扫描结束时的状态；`exhausted` 或 `oscillating` 的制品可用于诊断，但不代表分页已收敛。
| 上游归因采集（upstream.json） | ✅ 脚本就绪 | `capture-upstream.mjs`：驱动 `tools/extend-reference`（`@extend-ai/react-docx`），产出第三列 |
| 全量批跑与基线 | ✅ 可用 | `run-fidelity.mjs`：逐 case 采集+比对，出偏差排行榜并重写 `tests/fidelity-corpus/BASELINE.md` |
| CI 接线 | ✅ 已加（report-only） | `.github/workflows/docx-fidelity.yml`：Linux 上无需 Word，参照是已提交的 JSON |

实测样本：`apps/demo/public/samples/chinese-mixed.docx` → 1 页 / 8 段；`docx-viewer.docx` → 14 页 / 135 段 / 6.7s。

## 用法

```powershell
# 录一份参照（输出 <OutDir>/<caseId>/oracle.json）
powershell -NoProfile -ExecutionPolicy Bypass -File tools/word-oracle/record-word-oracle.ps1 -Docx apps/demo/public/samples/chinese-mixed.docx -OutDir tests/fidelity-corpus/oracles

# 顺带导出 PDF（本机可能挂起，见上文）
powershell -NoProfile -ExecutionPolicy Bypass -File tools/word-oracle/record-word-oracle.ps1 -Docx <docx> -OutDir <dir> -WithPdf

# 比对（report-only）
node tools/word-oracle/compare-oracle.mjs --oracle <oracle.json> --viewer <viewer.json>

# 比对并作为门禁（越界 exit 1）
node tools/word-oracle/compare-oracle.mjs --oracle <oracle.json> --viewer <viewer.json> --gate --json <out.json>
```

采集（需要先起 demo：`pnpm --filter=demo dev`）：

```powershell
node tools/word-oracle/capture-viewer.mjs --case chinese-mixed --base-url http://localhost:5173
# → output/fidelity/chinese-mixed/viewer.json
```

批跑（先起 demo；报告写到 `tests/fidelity-corpus/BASELINE.md`）：

```powershell
node tools/word-oracle/run-fidelity.mjs --base-url http://localhost:5173
node tools/word-oracle/run-fidelity.mjs --base-url http://localhost:5173 --gate   # 硬门槛生效
```

上游归因（参照应用必须**构建后**跑：dev 模式下 DOCX import worker 会失败）：

```powershell
pnpm --filter @aou/extend-reference build
pnpm --filter @aou/extend-reference preview      # 占 4179
```

然后把待测 docx 复制到 `tools/extend-reference/dist/fidelity/`（该目录已被 gitignore），再采集：

```powershell
node tools/word-oracle/capture-upstream.mjs --case chinese-mixed
# 之后 run-fidelity 会自动给每个 case 加一列「上游 dy P95」
```

退出码：`0` 通过 / report-only；`1` 门禁失败；`2` 输入文件不可读或结构不符。

> demo 用 hash 路由（`/#/docx-viewer`），且页面**虚拟化**——同一时刻只挂载可见页，所以采集脚本会滚动整篇并逐页累积快照。`viewer.json` 的 `renderer.scannedSteps` 记录扫描步数。
> 已知采集缺口：`[data-testid="editor-paragraph"]` 只挂在正文段落上，**表格单元格段落尚未采集**（`invoice-table` / `table-structures` 的配对覆盖因此很低）。

## 数据契约

### oracle.json（本目录产出）

```json
{
  "schemaVersion": 1,
  "caseId": "page-sizes",
  "provider": { "id": "microsoft-word-desktop", "version": "16.0", "build": "19127" },
  "environment": { "platform": "win32", "locale": "zh-CN", "timezone": "China Standard Time",
                   "capturedAt": "2026-12-09T15:00:00Z", "fontPolicy": "host" },
  "source": { "path": "page-sizes.docx", "sha256": "…", "bytes": 38003 },
  "oraclePdf": null,
  "pageCount": 7,
  "paragraphCount": 65,
  "sections": [{ "index": 1, "widthPt": 595.3, "heightPt": 841.9,
                 "topMarginPt": 72, "bottomMarginPt": 72, "leftMarginPt": 90, "rightMarginPt": 90 }],
  "fontUsage": [{ "family": "Calibri", "sizePt": 11, "paragraphs": 61 }],
  "paragraphs": [{ "index": 1, "text": "A4 Portrait Section", "page": 1,
                   "xPt": 92.25, "yPt": 78.75, "fontName": "Calibri", "fontSizePt": 16 }],
  "notes": ["…"]
}
```

坐标是**点**，相对页面区域内左上角；换算 CSS px：`px = pt × 4/3`（96 DPI、100% 缩放）。

### viewer.json（我方采集，M1 待建）

```json
{
  "caseId": "page-sizes",
  "renderer": { "browser": "chromium", "browserVersion": "…", "viewport": { "width": 1440, "height": 900 },
                "deviceScaleFactor": 1, "locale": "zh-CN", "timezone": "Asia/Shanghai",
                "fontSetFingerprintSha256": null },
  "pageCount": 7,
  "pages": [{ "pageIndex": 1, "widthPx": 793.73, "heightPx": 1122.53 }],
  "paragraphs": [{ "index": 1, "pageIndex": 1, "xPx": 123, "yPx": 105 }]
}
```

采集规则：`paragraphs[].index` 与 oracle 的 `paragraphs[].index` **一一对应**（都是文档正文顺序的段落序号，含表格内段落）。`(xPx, yPx)` 取该段**首个文本 span** 的 `getBoundingClientRect()` 左上角，相对页面纸面左上角。

DOM 锚点（已存在于 `packages/vue-docx`）：`[data-docx-page-surface]`、`[data-docx-page-index]`、`[data-testid="editor-paragraph"]`。

## 页面截图（L3 像素层的我方侧）

```powershell
node tools/word-oracle/capture-viewer.mjs --case chinese-mixed \
  --base-url http://localhost:5173 --screenshots output/fidelity-shots/chinese-mixed
```

- 截图默认用 **deviceScaleFactor 1.5625**（150/96），与 Office 页面图同密度；否则单纯重采样就能把 `layoutStructureDiff` 冲到 0.46（实测）。
- 每页一张 `page-0001.png`，尺寸与 Word 页尺寸一致（Letter@150dpi = 1275×1650，实测 1275×1652，差 2px 来自 CSS 取整）。
- 批跑里加 `--pixels` 会自动截图并与 `output/office-pages/<case>/` 比对；参照图用 `node tools/word-oracle/fetch-office-pages.mjs` 从 Office Render Corpus 拉取（28/28 external case，共 119 页，带 sha256 校验）。

## 段落分类（coverage 的口径）

比对把 Word 有而我们对不上的段落分三类，避免把"测量缺口"当成"渲染缺陷"：

| 类别 | 含义 | 处置 |
|---|---|---|
| `unanchored` | 文本在页面上，但没有元素携带锚点 | 补采集契约 |
| `absent` | 文本在渲染结果里根本不存在 | 真实保真缺陷 |
| 占位段落 | Word 对图形/域报的 `"/"`、`"~"`、空串 | 不计入覆盖率分母 |

实测：`docx-svg-pictures` 的 5 个"缺失"全是 `"/"` 占位；`20260317_sample_CN` 的 9 个同理。剔除后两者覆盖率都是 100%。

## 已踩过的坑（务必保留）

1. **Mark-of-the-Web 会挂死自动化**：文件带 MOTW 时 Word 进 Protected View，自动化调用卡在隐藏对话框后面。脚本已内置"复制到临时目录 + `Unblock-File`"。
2. **Word Resiliency 残留会让 `Documents.Open` 挂起**：进程被强杀后，下次启动会弹"文档恢复"任务窗格并阻塞 COM。清理方式：
   `Remove-Item 'HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency' -Recurse -Force`
3. **PDF 导出在本机阻塞**：两种 API 均超时。不要把它当作录制必经步骤；几何锚点不依赖它。
4. **BOM 会破坏 JSON 解析**：Windows PowerShell 5.1 的 `Set-Content -Encoding UTF8` 会写 BOM。脚本改用 `UTF8Encoding($false)`；`compare-oracle.mjs` 也做了 BOM 容错。
5. **字体策略是 `host`**：换机器/换字体集后参照不再有效。要做跨机比较，先把字体集固定并记录指纹（见 [SOURCES.md](SOURCES.md) 的同度量字体一节）。

## 自检

没有真实 viewer 采集时，可以用 oracle 自身构造"理想视图"验证比对链路：

```sh
# 生成与 Word 完全一致的 viewer.json（应 PASS，exit 0）
node output/fidelity-selfcheck/make-viewer.mjs <oracle.json> <viewer.json> 0
# 全体下移 5px（应 FAIL，exit 1）
node output/fidelity-selfcheck/make-viewer.mjs <oracle.json> <viewer.json> 5
```

`make-viewer.mjs` 是临时脚手架（在 `output/` 下，不入库）；正式采集走 `pnpm run fidelity:capture`（M1 待建）。

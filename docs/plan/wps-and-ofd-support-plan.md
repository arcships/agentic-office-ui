# 全景 Office、WPS 与国标 `.ofd` 支持方案（技术设计文档 v2.0）

> 状态：**v2.0 评审定稿（待实施）** — 在 v1.0（WPS + `.ofd`）基础上，全面补齐微软 97–2003（`.doc/.dot/.ppt/.pps/.pot/.xlt`）、富文本 `.rtf`、国内 ERP/OA 高频“伪 `.doc/.xls`”（HTML 表格 / MHTML / Office 2003 Flat XML）、OpenDocument 全家桶（`.ods/.ots/.odp/.otp` 及 `.odt` 解除只读）、`.tsv/.tab` 与 Apple iWork（`.pages/.numbers/.key` 内置 `Preview.pdf` 桥接）。零侵入当前主干代码。
> 配套评审汇报包：[office-full-format-review-pack.md](office-full-format-review-pack.md)
> 配套量化评价标准：[wps-ofd-evaluation-spec.md](../testing/wps-ofd-evaluation-spec.md)
> 配套冻结评测语料：[tests/wps-ofd-corpus/README.md](../../tests/wps-ofd-corpus/README.md)（34 份真实二进制样本 + Oracle）

---

## 一、目标、范围与架构不变量

### 1.1 核心目标
在不引入服务端转换、不新增第三方 npm 依赖的前提下，将 `agentic-office-ui` 从 **24 种扩展名 / 4 类视图** 升级为覆盖 **50+ 种扩展名 / 16 种底层容器 / 5 类统一可编辑会话（`docx` / `xlsx` / `pptx` / `pdf` / `ofd`）** 的纯前端文档平台，所有格式均接入统一 `OfficeEditableSession`（人类编辑 + L1 内存 Agent 毫秒级局部修改 + 提案审阅回滚 + 本地二进制保存）。

### 1.2 六条硬性不变量（Hard Invariants）
1. **纯浏览器零后端**：所有魔数嗅探、解包、转换、排版、电子印章提取、Agent 修改与导出均在浏览器主线程 / Web Worker 内完成。
2. **Apache-2.0 洁净室实现**：严格基于公开规范（ECMA-376、`[MS-CFB]`、`[MS-DOC]`、`[MS-PPT]`、RTF 1.9.1、ODF 1.2/1.3、GB/T 33190-2016、GB/T 38540-2020）独立实现，零 AGPL/LGPL/MPL 代码混入核心包。
3. **零新增 npm 依赖（冻结 `pnpm-lock.yaml`）**：直接复用仓库已有的 `fflate`、`@xmldom/xmldom`、`fontkit`、`harfbuzzjs`、`fast-png`、`utif`、`@arcships/duke-sheets-wasm`、`@embedpdf/pdfium`。
4. **首屏 0 KB 增量**：所有老格式、ODF、ERP 伪装格式、OFD 及 iWork 解析器全部采用动态 `import()` 按需加载。
5. **魔数与内部流优先嗅探**：禁止仅凭扩展名放行，全面覆盖“后缀伪装 / 跨容器重命名”（如 ERP HTML 表格伪 `.xls`、RTF 伪 `.doc`、OOXML 伪 `.wps/.et`、OLE2 伪 `.xlsx`）。
6. **按标准输出（One-Way Standard Output Guarantee）**：
   - 现代标准格式（`.docx` / `.xlsx` / `.pptx` / `.pdf` / `.ofd`）原地无损写回（保留未改 XML 块、`<p:timing>`、`xl/cellimages.xml`、PDF 前缀签名或 OFD `Signs/**` 电子签章）；
   - 老旧二进制、文本标记或开放交换格式（`.wps/.doc/.rtf/.mht/Word2003XML/.odt`、`.et/.xls/HTML-XLS/Excel2003XML/.ods/.tsv`、`.dps/.ppt/.odp`）导入内存编辑后，**统一按标准 `.docx` / `.xlsx` / `.pptx` 输出**；
   - `.ofd` 额外提供 `exportOfdAsPdf()` 输出标准 `.pdf`；Apple iWork 提取内置 `QuickLook/Preview.pdf` 后按标准 `.pdf` 批注输出。

---

## 二、总体架构与 16 容器 → 5 会话 → 5 标准输出数据流

```mermaid
flowchart TB
  subgraph IN["1. 容器魔数嗅探与安全边界 (@arcships/office-runtime)"]
    SNIFF["detectSourceFormat: 内容类型 / 魔数 / 文本头 / 扩展名"]
    CFB["纯 TS MS-CFB 读取器 (环路检测 / 字节配额)"]
    GUARD["负面拦截: WPS_CLOUD_POINTER / PASSWORD_REQUIRED / CORRUPT_CFB / IWORK_PREVIEW_PDF_MISSING"]
    SNIFF --> CFB
    SNIFF --> GUARD
  end

  subgraph ADAPT["2. 按需懒加载格式归一转换层 (Worker, 动态 import)"]
    D_IN["DOCX 转换族: .wps/.wpt/.doc/.dot + .rtf + MHTML/HTML + Word2003XML + .odt + wps:*公文"]
    X_IN["XLSX 转换族: .et/.ett/.xls/.xlt + DISPIMG + Excel-HTML + Excel2003XML + .ods/.ots + .tsv/.tab"]
    P_IN["PPTX 转换族: .dps/.dpt/.ppt/.pps/.pot + .odp/.otp"]
    O_IN["OFD 引擎: GB/T 33190 + CTM + CGTransform + Seal.esl"]
    I_IN["PDF & iWork: %PDF- + .pages/.numbers/.key Preview.pdf"]
  end

  subgraph SESS["3. 五格式统一编辑与 L1 Agent 会话 (OfficeEditableSession)"]
    SD["vue-docx (DocxCursorAgent + 11 工具)"]
    SX["vue-xlsx (实时公式 + DISPIMG + 11 工具)"]
    SP["vue-pptx (PptxEditor + 放映切换 + HarfBuzz 自检)"]
    SF["vue-pdf (PDFium 批注/表单/涂黑 + 11 工具)"]
    SO["vue-ofd (毫米画布/红章/批注/无签章改字 + 7 工具)"]
  end

  subgraph OUT["4. 按标准输出 (toBytes / saveToLocal)"]
    OD["标准 .docx"]
    OX["标准 .xlsx"]
    OP["标准 .pptx"]
    OF["标准 .pdf"]
    OO["标准 .ofd (保签章) / 可选 .pdf"]
  end

  IN --> D_IN & X_IN & P_IN & O_IN & I_IN
  D_IN --> SD --> OD
  X_IN --> SX --> OX
  P_IN --> SP --> OP
  I_IN --> SF --> OF
  O_IN --> SO --> OO
```

---

## 三、全景格式与容器路由矩阵（50+ 扩展名 / 16 底层容器）

| 目标会话 | 扩展名集合 | 真实底层容器 / 特征 | 路由与解析模块 | 本地标准输出 |
| :--- | :--- | :--- | :--- | :--- |
| **`docx`** | `.docx` `.docm` `.dotx` `.dotm` | ZIP OOXML（含 WPS `wps:txbx`/`wpg:wgp`/公文红头） | 现有 `docx-core` + GB/T 9704 公文字体与形状增强 | 原格式 `.docx`（脏块保字节） |
| **`docx`** | `.wps` `.wpt` `.doc` `.dot` | OLE2 `D0 CF 11 E0` + `WordDocument`（`[MS-DOC]`） | `docx-core/src/viewer/legacy-doc.ts` → `DocModel` + 基底包 | 标准 **`.docx`** |
| **`docx`** | `.rtf`（及伪 `.doc`） | `{\rtf1` 文本控制字流（含 `\ansicpg936` GBK 与 `\pict`） | `docx-core/src/viewer/rtf-document.ts`（扩展 `clipboard-rtf.ts`） | 标准 **`.docx`** |
| **`docx`** | `.mht` `.mhtml`（及伪 `.doc`） | `MIME-Version: 1.0` `multipart/related` / `<html xmlns:w=...>` | `docx-core/src/viewer/mhtml-document.ts` | 标准 **`.docx`** |
| **`docx`** | `.xml`（及伪 `.doc`） | `<?mso-application progid="Word.Document"?>` / `<w:wordDocument>` | `docx-core/src/viewer/word-xml2003.ts` | 标准 **`.docx`** |
| **`docx`** | `.odt` `.ott` `.odm` `.otm` `.oth` `.fodt` | ZIP ODF / 扁平 XML | 现有 `open-document.ts` + `createStarterOoxmlPackage`（解除只读） | 标准 **`.docx`** |
| **`xlsx`** | `.xlsx` `.xlsm` `.xlsb` `.xltx` `.xltm` | ZIP OOXML（含 WPS `xl/cellimages.xml` `=DISPIMG`） | 现有 `xlsx-core` + `parseWpsCellImagesArchive` / 回写 | 原格式 `.xlsx`（保 `cellimages.xml`） |
| **`xlsx`** | `.et` `.ett` `.xls` `.xlt` | OLE2 `D0 CF 11 E0` + `Workbook`/`Book`（BIFF8） | 流名归一化 → 现有 `duke-sheets-wasm` `Workbook.fromBytes()` | 标准 **`.xlsx`** |
| **`xlsx`** | `.xls` / `.html`（ERP 伪表格） | `<html xmlns:x="...excel">` / `<table>`（含 `x:fmla`） | `xlsx-core/src/legacy/html-table-reader.ts`（禁脚本/外联） | 标准 **`.xlsx`** |
| **`xlsx`** | `.xml`（及伪 `.xls`） | `<?mso-application progid="Excel.Sheet"?>` / `<ss:Workbook>` | `xlsx-core/src/legacy/excel-xml2003.ts`（R1C1 → A1） | 标准 **`.xlsx`** |
| **`xlsx`** | `.ods` `.ots` | ZIP ODF（`mimetype` = `...spreadsheet`） | `xlsx-core/src/odf/ods-reader.ts`（`of:=` 公式与稀疏行保护） | 标准 **`.xlsx`** |
| **`xlsx`** | `.csv` `.tsv` `.tab` | UTF-8/GBK 逗号或制表符分隔文本 | 复用现有 CSV 管线扩展 `\t` 分隔符 | 标准 **`.xlsx`** / `.csv` |
| **`pptx`** | `.pptx` `.pptm` `.ppsx` `.ppsm` `.potx` `.potm` | ZIP OOXML（含 WPS `KSOProductBuildVer`） | 现有 `pptx-core` + `PptxEditor` | 原格式 `.pptx`（脏页保 `<p:timing>`） |
| **`pptx`** | `.dps` `.dpt` `.ppt` `.pps` `.pot` | OLE2 `D0 CF 11 E0` + `PowerPoint Document`（`[MS-PPT]`） | `pptx-core/src/legacy/ppt-reader.ts` → `PptxEditablePresentation` | 标准 **`.pptx`** |
| **`pptx`** | `.odp` `.otp` | ZIP ODF（`mimetype` = `...presentation`） | `pptx-core/src/odf/odp-reader.ts` → `PptxEditablePresentation` | 标准 **`.pptx`** |
| **`ofd`** | `.ofd` | ZIP GB/T 33190-2016 + `Signs/Sign_N/Seal.esl` | 新增 `@arcships/ofd-core` + `@arcships/vue-ofd` | 增量保签章 **`.ofd`** / 可选 **`.pdf`** |
| **`pdf`** | `.pdf` | `%PDF-` | 现有 `@arcships/vue-pdf`（PDFium WASM） | 标准 **`.pdf`**（`incremental` / `rewrite`） |
| **`pdf`** | `.pages` `.numbers` `.key` | Apple iWork ZIP（`Index/*.iwa` + `QuickLook/Preview.pdf`） | 提取内置 `QuickLook/Preview.pdf` 路由至 `vue-pdf` | 标准 **`.pdf`**（批注/导出） |
| **拒收** | `.kdoc` `.ksheet` `.kslide` / 加密 / 损坏 | 云指针 JSON / OLE2 `EncryptionInfo` / FAT 环路 / 无预览图 iWork | 抛出类型化 `OfficeLoadError` | — |

---

## 四、核心新增模块设计明细

### 4.1 契约与魔数嗅探层（`@arcships/office-interaction` + `@arcships/office-runtime`）
- `OfficeFormat` 扩展为 `"docx" | "xlsx" | "pptx" | "pdf" | "ofd"`，新增 `OfdObjectLocator`。
- `OfficeEditableSession` 增加可选只读元数据 `sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy`，UI 状态条透明提示“兼容导入自 `.wps` / `.doc` / `.rtf` / `.xls`(HTML) / `.pages` 等，保存将按标准格式输出”。
- `packages/office-runtime/src/cfb.ts`：纯 TS `[MS-CFB]` 读取器（512B/4096B 扇区、DIFAT/FAT/MiniFAT、UTF-16LE 目录树、`visited` 环路检测 `≤50ms` 抛出 `CORRUPT_CFB`）。
- 升级 `source-format.ts`，新增错误码：`WPS_CLOUD_POINTER`、`PASSWORD_REQUIRED`、`UNSUPPORTED_DRM`、`CORRUPT_CFB`、`IWORK_PREVIEW_PDF_MISSING`，新增 `format` 取值：`"wps" | "wpt" | "doc" | "dot" | "et" | "ett" | "xlt" | "dps" | "dpt" | "ppt" | "pps" | "pot" | "rtf" | "html-xls" | "mhtml" | "word-xml-2003" | "excel-xml-2003" | "ods" | "ots" | "odp" | "otp" | "tsv" | "tab" | "ofd" | "pages" | "numbers" | "key"`。

### 4.2 DOCX 家族扩展（`@arcships/docx-core` + `@arcships/vue-docx`）
1. **公文排版增强**：补齐 `仿宋_GB2312`、`楷体_GB2312`、`方正小标宋简体`、`华文中宋`、`方正仿宋_GBK` 度量与别名；支持中文字号（`初号` 42pt～`八号` 5pt）、`22×28` `w:docGrid`、VML 红头横线 `<v:line>` 与 `<wpg:wgp>/<wps:wsp>` 组合形状。
2. **`legacy-doc.ts`（`.wps/.wpt/.doc/.dot`）**：解析 FIB + `Clx` PieceTable（CP936/GBK 与 UTF-16LE）+ `PlcfBtePapx/Chpx` + `Tap` 表格 + `Data` 内嵌 PNG/JPEG（并兼容早期 WPS97 文本流保底提取）。
3. **`rtf-document.ts`（`.rtf` 及伪 `.doc`）**：基于现有 `clipboard-rtf.ts` 扩展文档级解析——`\ansicpg936` `\'xx` 与 `\ucN\uNNNN` Unicode 解码、`\fonttbl`、`\colortbl`、段落与字符样式、`\trowd/\cellx/\intbl/\cell/\row` 表格、`\pict` (`\pngblip`/`\jpegblip`) 十六进制图片。
4. **`mhtml-document.ts`（`.mht/.mhtml` 及 Word HTML 伪 `.doc`）**：解析 `MIME-Version: 1.0` `multipart/related` 边界、`Quoted-Printable` / `Base64` `Content-Location` 内嵌图与 HTML 正文表格，严格剥离 `<script>`/`<iframe>`/`on*` 事件并阻止外链请求。
5. **`word-xml2003.ts`（Word 2003 Flat XML / Flat OPC）**：解析 `<?mso-application progid="Word.Document"?>` / `<w:wordDocument>`（含 `<w:binData>` Base64 图片）与 `<pkg:package>` Flat OPC。
6. **`createStarterOoxmlPackage(model, mediaAssets)`**：为 `.wps/.doc/.rtf/.mht/Word2003XML` 以及现有的 **`.odt` 家族** 统一生成合法最小 `OoxmlPackage`，全部解除只读并支持 L1 Agent 修订与标准 `.docx` 输出。

### 4.3 XLSX 家族扩展（`@arcships/xlsx-core` + `@arcships/vue-xlsx`）
1. **WPS `=DISPIMG("ID_xxx", mode)` 完整闭环**：解析 `xl/cellimages.xml` + `xl/_rels/cellimages.xml.rels`，在 `XlsxSheetSurface.vue` 按单元格/合并单元格绘制真实图片（支持等比 `1` 与拉伸 `0`），新增 Agent 工具 `set_cell_image`，并在 `image-export.ts` 原样回写。
2. **`.et/.ett/.xls/.xlt`（OLE2 BIFF8）**：流名归一化后复用现有 `duke-sheets-wasm` `Workbook.fromBytes()`，保存走 `saveXlsxBytes` 输出标准 `.xlsx`。
3. **`html-table-reader.ts`（ERP HTML 表格伪 `.xls`）**：解析 `<table>`、`colspan`/`rowspan`、内联样式、`x:num` 与 `x:fmla="=SUM(...)"`，严格剥离 `<script>` 与外链请求。
4. **`excel-xml2003.ts`（SpreadsheetML 2003）**：解析 `<Workbook xmlns="urn:schemas-microsoft-com:office:spreadsheet">`，支持 `ss:Index`、`ss:MergeAcross/Down`、`ss:Type` 与 R1C1 `ss:Formula` → A1 翻译。
5. **`ods-reader.ts`（`.ods/.ots`）**：解析 `content.xml`/`styles.xml`，支持 OpenFormula `of:=SUM([.B2:.B5])` → Excel A1、合并单元格、内嵌图片，并对 `table:number-rows-repeated` 施加**稀疏上限保护**防百万空行 OOM。
6. **`.tsv/.tab`**：复用现有 CSV 解析与 `CsvViewer` 管线增加 `\t` 分隔符，支持导出 `.xlsx` / `.csv`。

### 4.4 PPTX 家族扩展（`@arcships/pptx-core` + `@arcships/vue-pptx`）
1. **`legacy/ppt-reader.ts`（`.dps/.dpt/.ppt/.pps/.pot`）**：解析 `PowerPoint Document` Record 树（`DocumentAtom`、`SlideContainer`、`OfficeArtSpContainer`、`TextCharsAtom`/`TextBytesAtom`、`StyleTextPropAtom` 与 `Pictures` BLIP），生成 `PptxEditablePresentation` + 基底 `.pptx` 归档。
2. **`odf/odp-reader.ts`（`.odp/.otp`）**：解析 `draw:page`、`draw:frame`（`svg:x/y/width/height` cm/mm → EMU）、`draw:text-box`、`draw:custom-shape`、`draw:image`、`table:table`，输出 `PptxEditablePresentation` + 基底 `.pptx` 归档。

### 4.5 国标 `.ofd` 全栈（新增 `@arcships/ofd-core` + `@arcships/vue-ofd`）
- 严格遵循 GB/T 33190-2016：`1 mm = 96 / 25.4 px`、`CTM` 6 参数矩阵累乘、`Clips`、`TemplatePage`、`TextObject`（`DeltaX` + `fontkit` `CGTransform` 字形路径）、`PathObject`（`AbbreviatedData` → `Path2D`/SVG）、`ImageObject`、`CustomTags`（电子发票字段）、`Outlines`、`Attachments`。
- 电子印章（GB/T 38540-2020）：纯 TS ASN.1 DER 解码 `Seal.esl` `SESeal`，同时支持光栅（PNG/GIF/BMP）与**嵌套子 OFD 矢量红章**（限制嵌套深度 `≤2`）。明确区分结构完整性摘要校验与 CA 根证书国密 SM2/SM3 密码学验签。
- `OfdEditor.vue` + `useOfdAgentSession`（7 个工具 + 无签章 `replace_ofd_text_object`）。
- 双标准输出：默认增量保签章 `.ofd`（`OFD.xml`/`Document.xml`/`Pages/**`/`Signs/**` 字节 SHA-256 100% 不变）+ `exportOfdAsPdf()` 标准 `.pdf`。

### 4.6 Apple iWork 预览桥接（`.pages/.numbers/.key`）
- 解压 iWork ZIP（校验 `maxSingleEntryBytes`），检测 `Index/*.iwa` / `index.xml` 并提取 `QuickLook/Preview.pdf`（校验 `%PDF-` 魔数），直接交由 `@arcships/vue-pdf` 提供 100% 原版视觉预览、批注、签章、L1 Agent 与标准 `.pdf` 输出；若文件被剥离预览图则抛出类型化错误 `IWORK_PREVIEW_PDF_MISSING`。

---

## 五、6 轨并行 `/swarm` 实施路线图

| 轨道 | 负责包 | 核心产出 | 文件边界（物理隔离） |
| :--- | :--- | :--- | :--- |
| **Track 1** | `office-interaction`、`office-runtime` | `"ofd"`、`OfdObjectLocator`、会话元数据、纯 TS `cfb.ts`、全 50+ 后缀/伪装/负面魔数嗅探 | `packages/office-interaction/**`、`packages/office-runtime/**` |
| **Track 2** | `xlsx-core`、`vue-xlsx` | `=DISPIMG` 闭环、`.et/.ett/.xlt`、`html-table-reader.ts`、`excel-xml2003.ts`、`ods-reader.ts`、`.tsv/.tab` | `packages/xlsx-core/**`、`packages/vue-xlsx/**` |
| **Track 3** | 新增 `ofd-core`、`vue-ofd` | GB/T 33190 渲染、`SESeal` 红章、`OfdEditor.vue`、`useOfdAgentSession`、保签章 `.ofd` & 导出 `.pdf` | `packages/ofd-core/**`、`packages/vue-ofd/**` |
| **Track 4** | `docx-core`、`vue-docx` | 公文字体/形状、`legacy-doc.ts`、`rtf-document.ts`、`mhtml-document.ts`、`word-xml2003.ts`、`.odt` 可编辑基底 | `packages/docx-core/**`、`packages/vue-docx/**` |
| **Track 5** | `pptx-core`、`vue-pptx` | `legacy/ppt-reader.ts`（`.dps/.dpt/.ppt/.pps/.pot`）、`odf/odp-reader.ts`（`.odp/.otp`） | `packages/pptx-core/**`、`packages/vue-pptx/**` |
| **Track 6** | `vue-pdf`、`apps/demo`、`scripts/ci` | iWork `Preview.pdf` 桥接、`/agent-workspace` 升级五格式工作台、刷新 `public-api-contract.json`、34 例自动化评测脚本 | `packages/vue-pdf/**`、`apps/demo/**`、`scripts/ci/**` |

> 量化验收门槛见 [wps-ofd-evaluation-spec.md](../testing/wps-ofd-evaluation-spec.md)（`G0`–`G5`，34/34 冻结分母）。

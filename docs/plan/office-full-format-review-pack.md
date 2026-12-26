# 全格式 Office / WPS / OFD 兼容升级：架构与立项评审材料

> 评审日期：2026-12-26　版本：`v1.0`（对应方案 `v2.0` + 34 份冻结评测语料）
> 关联文档：[技术设计方案](wps-and-ofd-support-plan.md) ｜ [量化评价标准](../../docs/testing/wps-ofd-evaluation-spec.md) ｜ [评测语料库](../../tests/wps-ofd-corpus/README.md)

---

## 一、一页纸评审摘要（Executive Summary）

### 1.1 解决的核心业务痛点
当前主干已具备四格式（DOCX / XLSX / PPTX / PDF）高保真预览、编辑、L1 内存 Agent 与本地保存能力，但在**国内政企、财务 ERP 与跨平台协作**场景下仍存在 4 类高频拦截故障：
1. **WPS 生态缺失**：WPS 表格 `=DISPIMG()` 单元格嵌入图丢失显示为公式；`.et/.wps/.dps` 老后缀直接拒收。
2. **国标版式公文/发票空白**：政企与财税高频 `.ofd`（GB/T 33190）与 `SESeal` 电子红章完全不支持。
3. **“伪后缀”文件线上高发故障**：国内银行/司法/ERP/OA 导出的 `.doc` / `.xls` 大量实为 RTF、HTML 表格、MHTML 或 Office 2003 Flat XML；重命名后的 `.wps/.et` 实为 OOXML 或 OLE2。
4. **跨平台开放/苹果格式断层**：微软 97–2003 `.doc/.ppt`、信创 Linux `.ods/.odp`（且 `.odt` 目前只读）、Mac `.pages/.numbers/.key` 无法打开或协同批注。

### 1.2 升级前后能力对比

| 维度 | 当前主干（评审前） | 本方案落地后（目标态） |
| :--- | :---: | :---: |
| **支持扩展名** | 24 种 | **50+ 种** |
| **底层容器识别能力** | 6 种（ZIP OOXML / ODT / BIFF8 .xls / XLSB / CSV / PDF） | **16 种**（+ OLE2 `MS-DOC`/`MS-PPT`、OFD、SESeal、RTF、HTML Table、MHTML、2003 XML、ODS/ODP、TSV、iWork `Preview.pdf`） |
| **统一可编辑会话（`OfficeEditableSession`）** | 4 类（`docx/xlsx/pptx/pdf`） | **5 类**（新增 `ofd`，且 `.odt` 解除只读） |
| **按标准输出持久化** | 原 4 格式 | **`.docx` / `.xlsx` / `.pptx` / `.pdf` / `.ofd`（保签章）** |
| **新增外部 npm 依赖** | — | **0 个**（冻结 `pnpm-lock.yaml`） |
| **首屏包体积增量** | — | **0 KB**（全部按需动态 `import()`） |
| **评测数据集与 Oracle** | 无 WPS/OFD/伪装集 | **34 份冻结真实二进制 + 34 份 Oracle（Office 16.0 COM 实测）** |

---

## 二、全景格式覆盖与优先级总表

| 优先级 | 格式家族 | 覆盖后缀 | 底层解析策略 | 输出标准 |
| :---: | :--- | :--- | :--- | :--- |
| **已上线** | 现代 OOXML + PDF + `.xls/.xlsb/.csv` | `.docx/.docm/.dotx/.dotm`、`.xlsx/.xlsm/.xlsb/.xltx/.xltm/.xls/.csv`、`.pptx/.pptm/.ppsx/.ppsm/.potx/.potm`、`.pdf` | 现有 `*-core` + WASM 引擎 | 原标准格式 |
| **P0 必做** | **WPS 现代扩展** | 含 `=DISPIMG` 的 `.xlsx`、含公文红头/`wps:txbx`/`wpg:wgp` 的 `.docx` | `xl/cellimages.xml` 闭环 + GB/T 9704 字体与形状 | 无损原格式 |
| **P0 必做** | **国标 `.ofd` 版式** | `.ofd`（电子发票 / 红头公文 / 矢量红章） | 新增 `@arcships/ofd-core` + `@arcships/vue-ofd` | 保签章 `.ofd` / 可选 `.pdf` |
| **P0 必做** | **老格式与“伪 `.doc/.xls`”** | `.et/.ett`、`.wps/.wpt/.doc/.dot`、`.dps/.dpt/.ppt/.pps/.pot`、`.rtf`、HTML 表格伪 `.xls`、MHTML 伪 `.doc` | 纯 TS `cfb.ts` + `[MS-DOC]`/`[MS-PPT]` + RTF/HTML/MHTML 解析 | 标准 `.xlsx`/`.docx`/`.pptx` |
| **P1 扩展** | **2003 XML + ODF 全家桶 + TSV** | Word/Excel 2003 Flat XML、`.odt`（解除只读）、`.ods/.ots`、`.odp/.otp`、`.tsv/.tab` | `@xmldom/xmldom` + `fflate` + OpenFormula/R1C1 转换 | 标准 `.docx`/`.xlsx`/`.pptx` |
| **P2 巧解** | **Apple iWork 预览批注桥** | `.pages` `.numbers` `.key` | 提取内置 `QuickLook/Preview.pdf` → `vue-pdf` | 标准 `.pdf` |
| **明确拒收** | 云指针 / 加密 DRM / 垂直库 | `.kdoc/.ksheet/.kslide`、加密 CFB、损坏环路、`.accdb/.mpp/.one/.pub` | 精准识别并抛出类型化错误码 | — |

---

## 三、六大关键架构决策记录（ADR-01 ~ ADR-06）

### ADR-01：纯浏览器 Apache-2.0 洁净室实现 vs 服务端转换 vs LibreOfficeKit WASM
| 选项 | 零后端部署 | 首屏与内存成本 | 许可证合规 | 维护可控性 | 结论 |
| :--- | :---: | :---: | :---: | :---: | :---: |
| 服务端 LibreOffice 转换 | ❌ 需运维集群 | 浏览器 0 MB | 服务端隔离 | 中 | 违背纯前端定位，**不选** |
| 静态打包 LibreOfficeKit WASM | ✅ | ❌ 30–80 MB WASM + 内存高 | ⚠️ MPL-2.0 / LGPL | 难裁剪调试 | 仅作未来极端老旧样本可选插件，**不进主干** |
| **洁净室纯 TS（复用现有依赖）** | **✅** | **✅ 首屏 0 KB，按需数十 KB** | **✅ Apache-2.0** | **✅ 完全可控** | **采纳** |

### ADR-02：魔数与内部容器流优先嗅探（彻底杜绝“靠后缀猜格式”）
- **背景**：国内 ERP/财务/银行/OA 大量输出 `.xls`（实为 HTML 表格或 Excel 2003 XML）、`.doc`（实为 RTF 或 MHTML）、`.wps/.et`（实为 OOXML 或 OLE2）。
- **决策**：在 `@arcships/office-runtime` 建立五级嗅探链：`OOXML [Content_Types].xml / ZIP OFD.xml / iWork .iwa` → `%PDF-` → `MS-CFB` 顶层流名 → 文本/XML/MIME 头（`{\rtf1`、`MIME-Version:`、`<?mso-application`、`<html`）→ 扩展名/MIME 兜底。

### ADR-03：“按标准格式输出”单向升维持久化策略
- **背景**：反向生成老旧私有二进制（`.wps/.doc/.et/.dps/.ppt`）工程收益极低且容易在现代客户端引发兼容性警告。
- **决策**：现代标准容器原地无损保存；老格式、开放交换格式与文本伪装格式导入内存编辑后，统一导出为标准 `.docx` / `.xlsx` / `.pptx`（iWork 统一输出 `.pdf`），并在 `OfficeEditableSession` 暴露 `sourceFormat`、`defaultExportFormat`、`isConvertedFromLegacy` 告知用户。

### ADR-04：国标 `.ofd` 电子印章渲染、保签章增量保存与密码学合规边界
- **决策**：纯 TS 解码 GB/T 38540 `SESeal` 同时支持 PNG 与嵌套子 OFD 矢量红章；默认批注保存采用增量写回 `Annotations.xml`，**保证 `OFD.xml` / `Document.xml` / `Pages/**` / `Signs/**` 原始字节 SHA-256 100% 不变**。
- **合规边界**：前端仅展示签章元数据与结构字节完整性状态，**绝不伪造**国密 SM2/SM3 + CA 根证书链受信背书（若业务需要法律效力验签，由宿主接入合规验签服务）。

### ADR-05：Apple iWork 采用 `QuickLook/Preview.pdf` 零逆向高保真桥接
- **决策**：不花费数月逆向闭源 Snappy + Protobuf `.iwa`，直接校验并提取包内 `QuickLook/Preview.pdf` 交由已有 PDFium WASM 渲染、批注、签章与导出标准 `.pdf`；无预览图时明确抛出 `IWORK_PREVIEW_PDF_MISSING`。

### ADR-06：零新增 npm 依赖与动态分包隔离
- **决策**：全程复用仓库已审计的 `fflate`、`@xmldom/xmldom`、`fontkit`、`fast-png`、`utif`、`harfbuzzjs`、`duke-sheets-wasm`、`@embedpdf/pdfium`；`pnpm-lock.yaml` 保持冻结。

---

## 四、端到端处理时序图

```mermaid
sequenceDiagram
  autonumber
  actor U as 用户 / 宿主应用
  participant RT as office-runtime (魔数嗅探 + CFB)
  participant W as 格式转换 Worker (按需加载)
  participant S as OfficeEditableSession (内存态)
  participant A as L1 Agent 工具层
  participant D as 本地磁盘 (saveToLocal)

  U->>RT: 传入 File / Uint8Array (如 报表.xls / 发票.ofd / 通知.wps)
  RT->>RT: 校验字节预算与魔数/流名 (拦截云指针/加密/环路 <=50ms)
  RT->>W: 路由至对应解析器 (动态 import)
  W-->>S: 产出可编辑模型 + sourceFormat / defaultExportFormat
  U->>S: 点选对象发射 OfficeObjectReference
  A->>S: applyAgentTransaction(mode="review")
  S-->>U: 毫秒级局部刷新 Diff 提案 (0 次整文件重载)
  U->>S: 接受或拒绝回滚 + 人类微调
  U->>S: toBytes() / saveToLocal()
  S->>D: 输出标准 .docx/.xlsx/.pptx/.pdf 或增量保签章 .ofd
```

---

## 五、安全威胁模型与资源防线

| 威胁向量 | 潜在后果 | 强制防御措施 | 对应评测样本 |
| :--- | :--- | :--- | :--- |
| **恶意 CFB FAT 环路** | Worker 无限死循环挂起 | 扇区链表维护 `visited` 集合，检测到环路/越界 `≤50ms` 抛出 `CORRUPT_CFB` | `negative-cfb-fat-loop.et` |
| **ZIP 炸弹 / 超深子 OFD** | 浏览器 OOM 崩溃 | 沿用 `maxArchiveEntries` / `maxUncompressedBytes` / `maxCompressionRatio`；子 OFD 递归深度上限 `≤2` | `ofd-gov-redheader-sealed.ofd` |
| **ODS 百万重复空行** | 内存爆炸（如 `number-rows-repeated="1048576"`） | 按有效单元格稀疏展开，单表上限保护 | `odf-spreadsheet-budget.ods` |
| **HTML/MHTML 脚本与 SSRF** | XSS / 泄露内网请求 | 纯 DOM/XML 离线解析，剥离 `<script>`/`<iframe>`/`on*`，禁止加载 `http(s)://` 外部资源 | `disguised-html-table-as-xls.xls`、`disguised-mhtml-as-doc.doc` |
| **XML XXE / 超大实体** | 解析器挂死 | 沿用 `@xmldom/xmldom` 无外部实体解析 + `maxXmlBytes` 限额 | 所有 XML/ODF/OFD 样本 |
| **加密或云端指针误当损坏** | 用户体验差/误报 | 返回明确语义错误码 `PASSWORD_REQUIRED` / `WPS_CLOUD_POINTER` | `negative-ole2-encrypted.wps`、`negative-wps-cloud-pointer.kdoc` |

---

## 六、包体积增量预算与 6 轨并行排期

| 轨道 | 按需 Chunk Gzip 预算（首屏 0 KB） | 预计工作量（人日） | 并行依赖 |
| :--- | :---: | :---: | :--- |
| **Track 1**：`office-interaction` + `office-runtime`（契约 + `cfb.ts` + 嗅探） | ~8 KB | 2–3 天 | 最先合入（无前置） |
| **Track 2**：`xlsx-core` + `vue-xlsx`（`DISPIMG` + `.et` + `.ods` + HTML/2003XML + `.tsv`） | ~28 KB | 4–5 天 | 依赖 Track 1 嗅探接口 |
| **Track 3**：新增 `ofd-core` + `vue-ofd`（GB/T 33190 + `SESeal` + 编辑器 + 7 工具 + PDF 导出） | ~45 KB | 6–8 天 | 依赖 Track 1 `OfdObjectLocator` |
| **Track 4**：`docx-core` + `vue-docx`（公文 + `.wps/.doc` + `.rtf` + MHTML/2003XML + `.odt`） | ~35 KB | 6–8 天 | 依赖 Track 1 `cfb.ts` |
| **Track 5**：`pptx-core` + `vue-pptx`（`.dps/.ppt` + `.odp`） | ~25 KB | 4–5 天 | 依赖 Track 1 `cfb.ts` |
| **Track 6**：`vue-pdf` iWork 桥 + `/agent-workspace` 五格式 + API 契约 + 34 例评测跑通 | ~12 KB | 3–4 天 | 汇合 Track 2–5 |

*注：使用 `/swarm` 并行执行时，Track 2/3/4/5 物理目录互不重叠，整体端到端日历周期可压缩至约 **1.5–2 周**。*

---

## 七、风险登记册与缓解措施

| 风险 | 概率 | 影响 | 缓解措施 |
| :--- | :---: | :---: | :--- |
| 极早期非 `[MS-DOC]` 的 WPS97 私有二进制流无法完整恢复样式 | 中 | 低 | 提供纯文本段落保底提取，并明确标注转换来源 |
| 真实复杂 `.doc/.ppt` 中嵌有老式 OLE 艺术字/公式对象 | 高 | 中 | 提取内置预览图像/文本占位，避免丢失或崩溃；在 G2 按公开目标分层度量 |
| 个别扫描件 `.ofd` 使用罕见 `JBIG2` (`.jb2`) 图像压缩 | 低 | 中 | 首期提供清晰占位诊断并保留原字节；不引入重型 GPL 解码库 |
| 政企 `.ofd` 无 CA 根证书无法做国密法律级验签 | 确定 | 低 | UI 明确文案：“仅完成结构完整性与字节摘要校验，不含 CA 证书链验签” |
| 宿主文件 `displayText` 与窄列宽 `#######` 差异 | 低 | 低 | 评测脚本 `G2` 严格比对 `value` 与 `formula`，不误判展示占位 |

---

## 八、评审会现场拍板清单（6 项 Sign-Off Checklist）

请评审人在启动开发前确认以下 6 项决策：
- [ ] **1. 范围确认**：确认覆盖 P0（WPS `DISPIMG`/公文、`.ofd`、`.et/.wps/.dps/.doc/.ppt`、`.rtf`、伪 `.xls/.doc`）+ P1（2003 XML、`.odt/.ods/.odp`、`.tsv`）+ P2（iWork `Preview.pdf`）。
- [ ] **2. 标准输出确认**：确认老格式/伪装格式/ODF/iWork 均接受**“导入内存可编辑，保存按标准 `.docx/.xlsx/.pptx/.pdf` 输出”**。
- [ ] **3. 许可与依赖边界确认**：确认主干坚持 Apache-2.0 洁净室且冻结 `pnpm-lock.yaml`（零引入 GPL/LGPL/MPL）。
- [ ] **4. `.ofd` 签章合规边界确认**：确认前端只做 `SESeal` 渲染、增量保签章字节与结构摘要核验，CA 受信验签留给宿主服务端扩展点。
- [ ] **5. 评测语料与门禁冻结**：认可 [wps-ofd-evaluation-spec.md](../../docs/testing/wps-ofd-evaluation-spec.md) 的 `G0`–`G5` 门禁及 [tests/wps-ofd-corpus/](../../tests/wps-ofd-corpus/README.md) 的 **34 份**冻结语料。
- [ ] **6. 排期触发时机**：确认在当前主干收尾合入后，按 6 轨分工启动 `/swarm` 实现。

### 评审现场核验命令速查
```powershell
# 查看 34 份评测语料结构、SHA-256、OFD/SESeal/子OFD、DISPIMG、RTF/HTML/MHTML/ODF/iWork/FAT环路校验
node scripts/fixtures/verify-wps-ofd-corpus.mjs
```

# Office 文档渲染、视觉与协作操作规范（v1.0.0-rc.1）

> **版本**：`v1.0.0-rc.1`（2026-12-29）
> **适用范围**：全部 12 个公开包（`@arcships/office-interaction`、`@arcships/docx-core`、`@arcships/vue-docx`、`@arcships/xlsx-core`、`@arcships/vue-xlsx`、`@arcships/pptx-core`、`@arcships/vue-pptx`、`@arcships/vue-pdf`、`@arcships/ofd-core`、`@arcships/vue-ofd`、`@arcships/vue-ui`、`@arcships/office-agent`）
> **关联基线**：[Design System v2 定稿方案](../design/ui-refine-genoffice-kubai-plan.md)、[图标策略](../design/icon-policy.md)、[DOCX 保真验收规则](../../tests/fidelity-corpus/ACCEPTANCE.md)、[WPS/OFD 量化评价规范](../testing/wps-ofd-evaluation-spec.md)、[系统化编辑基准方案](../testing/systematic-office-editing-benchmark-plan.md)、[Office Agent 工具 Schema](../api/office-agent-tool-schema.md)

本规范为 Agentic Office UI 在浏览器端执行 **五格式渲染、Design System v2 视觉呈现、人机双模编辑、保真往返导出与自动化质量门禁** 的统一技术标准。全部指标按维度独立度量与判定，遵循内容完整性、数值精度与文档安全优先的层级裁决规则；低优先级视觉收益不抵消丢字、裁切、公式失真、签章破坏或安全绕过。

---

## 第一部分：五格式渲染标准与多容器路由

### 1.1 五格式渲染引擎与核心契约

| 格式 | 引擎与核心标准 | 渲染与排版规范 | 边界与安全约束 |
| --- | --- | --- | --- |
| **DOCX** (`@arcships/docx-core` / `@arcships/vue-docx`) | 确定性 OOXML 分页内核 + Worker / WASM 导出 | **L0–L4 分层验收**：① 零丢字/零裁字/零意外重复/零双轴溢出；② 与 Word 页数差 `= 0`；③ 同页垂直对齐 P95 `≤ 2 CSS px`、Max `≤ 8 CSS px`（`0062` 的 `firstDivergentPage === null`）；④ 支持跨页段落/表格、合并格、嵌套表、重复表头、硬分页、分栏分节、页眉页脚、脚注/尾注、浮动图片与文本框、域代码、修订与线程批注；⑤ 字体与替代策略可复现记录 | **ODF 文本文档家族**（`.odt` / `.ott` / `.odm` / `.otm` / `.oth` / `.fodt`）通过独立只读解析链路呈现并隔离脚本执行；宏文件（`.docm`/`.dotm`）保留宏部件且隔离 VBA 执行 |
| **XLSX** (`@arcships/xlsx-core` / `@arcships/vue-xlsx`) | 内置私有 patched `duke-sheets 0.1.24` WASM 公式引擎 | 全内存实时公式重算（与 Excel 16.0 COM `CalculateFullRebuild()` 误差 `±1e-9`）；原生支持 WPS **`=DISPIMG("ID_...", mode)`** 单元格图片（绑定率 100%，零 `#NAME?` 字面量）；按需加载图表（含现代 chartEx）、数据透视表/切片器、条件格式（`colorScale`/`dataBar`/`iconSet`）、数据验证、冻结窗格、超链接、批注、表格与自动筛选 | `duke-sheets 0.1.24` WASM 作为私有资产随 `@arcships/xlsx-core` 一并分发；宏工作簿（`.xlsm`/`.xltm`）保留宏部件且隔离 VBA 执行；保障零跨表 `#REF!` / `#NAME?` / `#DIV/0!` 回归 |
| **PPTX** (`@arcships/pptx-core` / `@arcships/vue-pptx`) | 静态预览 + 正式时间轴播放引擎（`PptxStage` / `usePptxDocument` / `usePptxPlayback`） | 完整对象身份与组合层级；精确属性轨道调度（入场/退出/强调/路径/延迟/重复/反向）、`morph` 显式命名平滑过渡、形状点击触发器（trigger）、切换效果（cut/fade/push/wipe + 音效）、音视频媒体与书签；`mode="present"` 采用**影院 HUD**（聚光舞台、分段进度条、激光笔 `L`、SVG 墨迹标注 `P`、黑/白屏 `B`/`W`、16:9 缩略图目录 `G`、演讲者视图、移动双层毛玻璃 Dock） | 能力报告明确分级为 `strict` / `approximate` / `static` / `unsupported`；未改页 `<p:timing>` 保持字节级不变；`audit_layout` 检出溢出与元素重叠 |
| **PDF** (`@arcships/vue-pdf`) | PDFium WASM 渲染引擎 | 原生支持翻页、缩放（`min-zoom="0.3"`、`default-zoom="fit-width"`）、旋转、缩略图、搜索、无障碍文本层与 glyph 精确字符选择；内置 **CJK 缺字恢复**（`findUnrenderedCjkGlyphs` / `compositeUnrenderedCjkGlyphs`）；支持 **AcroForm** 表单读取与填充、书签/PageLabels/链接解析、**增量更新保存**、数字签名 `/ByteRange` 检测，以及可逆标红（`mark_redaction`）与永久内容流抹除（`apply_redactions`） | 对外公开文件体积上限为 **`50 MiB`**，超限返回结构化错误码 **`PDF_TOO_LARGE`**；文件大小契约保持单一、透明、可预期 |
| **OFD** (`@arcships/ofd-core` / `@arcships/vue-ofd`) | 国标 **GB/T 33190-2016** 版式解析 + **GB/T 38540-2020** 电子签章 | 精确毫米级物理坐标与 CTM 变换（96 DPI 下框偏差 P95 `≤ 1.0 CSS px`）；完整支持 **`CGTransform`** 字形映射（公文六角括号与复杂中文零乱码）、大纲、自定义 XML 标引（电子发票字段）、附件、PNG 与嵌套子 OFD 矢量印章（`Seal.esl`）；内置签章结构校验（`verify_ofd_seals`）；默认**增量批注保存**（保护原签章页面字节 SHA-256 100% 不变），同时支持 **`exportOfdAsPdf()`** 导出合法 `%PDF-` 字节 | 带签章文档（`signs.length > 0`）启用签章完整性保护策略，正文变更限定在增量批注层；`replace_ofd_text_object`、`redact_ofd_region`、`merge_ofd_template` 与签名部件 `rawSet` 返回 `POLICY_DENIED` |

> **DOCX 冲突裁决优先级（继承 [ACCEPTANCE.md](../../tests/fidelity-corpus/ACCEPTANCE.md)）**：`① 内容完整与零溢出/零裁切 → ② 页数与 Word 一致（差值 = 0） → ③ 垂直对齐（P95 ≤ 2px / Max ≤ 8px） → ④ 性能与实现复杂度`。

### 1.2 Magic-First 51 格式容器路由标准

统一来源识别入口（`@arcships/office-runtime/src/source-format.ts`）共定义 **51 个** `OfficeSourceFormat` 枚举值（15 个 OOXML、6 个 ODF 文本、30 个扩展/传统/WPS/国标/iWork/伪装格式），遵循 **Magic-First（内容优先于扩展名）** 证据链：

1. **字节魔数与容器结构**：优先嗅探 `%PDF-`、`PK\x03\x04`（ZIP/OOXML/OFD/ODF/iWork）、`D0 CF 11 E0 A1 B1 1A E1`（OLE2/CFBF 复合文档）、RTF / HTML / MHTML / 2003 Flat XML 头部特征。
2. **包内清单与核心部件路径**：读取 `[Content_Types].xml`、OFD `OFD.xml`、ODF `mimetype` / `content.xml`、OLE2 流目录或 iWork `QuickLook/Preview.pdf` 确认真实家族（`docx` / `xlsx` / `pptx` / `pdf` / `ofd`）。
3. **文件扩展名**：在容器特征需要进一步细分时作为次级线索（例如区分 `.wps`/`.doc` 或 `.et`/`.xls`）；伪装后缀（如 OOXML 伪 `.wps`/`.et`、OLE2 伪 `.xlsx`、RTF/MHTML/Word2003XML 伪 `.doc`、HTML/Excel2003XML 伪 `.xls`）**100% 按真实底层容器路由**。
4. **MIME Type**：作为辅助元信息与嗅探结果交叉印证。

| 格式家族 | 已识别的 `OfficeSourceFormat` 覆盖 | 安全与转换规则 |
| --- | --- | --- |
| **OOXML 现代族（15）** | `.xlsx`, `.xlsb`, `.xlsm`, `.xltx`, `.xltm`, `.docx`, `.docm`, `.dotx`, `.dotm`, `.pptx`, `.pptm`, `.ppsx`, `.ppsm`, `.potx`, `.potm` | 原生解析；`.xlsb` 按需内存转换并保留原始字节供下载；宏部件原样保留且隔离执行 |
| **WPS 现代/传统与 OLE2 旧族** | `.wps`, `.wpt`, `.doc`, `.dot`, `.et`, `.ett`, `.xls`, `.xlt`, `.dps`, `.dpt`, `.ppt`, `.pps`, `.pot` | CP936/GBK/UTF-16 解码与内嵌图提取；转换导出标准 OOXML（`PK\x03\x04`）；单文件嗅探 `≤ 200 ms`，异常 FAT 环路 `≤ 50 ms` 退出 |
| **文本/伪装表格与文档族** | `.csv`, `.tsv`, `.tab`, `.rtf`, `.html-xls`, `.mhtml`, `.word-xml-2003`, `.excel-xml-2003` | HTML/MHTML/XML 解析全程沙箱化（0 脚本执行、0 外部网络请求）；R1C1→A1 公式重算 |
| **ODF 开放文档族（10）** | `.odt`, `.ott`, `.odm`, `.otm`, `.oth`, `.fodt`（只读）, `.ods`, `.ots`, `.odp`, `.otp` | `.odt` 家族采用只读渲染路径；`.ods` 针对重复空行做内存保护；`of:=` 公式正确映射 |
| **版式与 Apple iWork 族（4）** | `.ofd`, `.pages`, `.numbers`, `.key` | `.ofd` 原生 GB/T 33190 渲染；iWork 提取内嵌 `Preview.pdf` 供 PDFium 浏览与批注导出 `.pdf`，缺失时返回 `IWORK_PREVIEW_PDF_MISSING` |

特定容器状态返回精确类型化错误码：`WPS_CLOUD_POINTER`（云文档指针）、`PASSWORD_REQUIRED`（加密文档）、`CORRUPT_CFB`（损坏/异常 OLE2）、`IWORK_PREVIEW_PDF_MISSING`（缺失预览 PDF）。

---

## 第二部分：Design System v2 与视觉 Chrome 规范

### 2.1 模块化架构解耦与单轨图标体系

1. **模块化分层与宿主扩展点**：`packages/vue-*` 专注于高保真文档渲染、标准编辑 Chrome、上下文检查器与 4 类选区控件；AI 会话界面与工作流编排通过清晰边界解耦至宿主应用或可选包 `@arcships/office-agent`：
   - **核心视图层（`@arcships/vue-*`）**：提供纯渲染 Surface、编辑栏、选区事件与 `resolve`/`describe` 契约，可无缝嵌入任何设计体系。
   - **可选 Agent 层（`@arcships/office-agent`）**：通过 `runtime.attach()` 与 6 种浏览器传输层按需挂载多模态会话、截图采集、提案 Diff 审阅与 LLM 适配器。
   - **宿主扩展点**：对话 UI、提示词编排、存储同步、OCR 提供方与 CA 证书验真均在宿主层自由组合。
2. **Kubai Icons 单轨统一（`kubai-icons-vue@0.35.2`）**：
   - 全仓库 `packages/*/src` 与 `apps/*/src` 统一通过 `<OfficeIcon name="..." />` 使用图标。
   - 图标库直连统一收口于 `packages/vue-ui/src/icons.ts`，由门禁 **`pnpm icons:check`** 保障全仓单轨一致。
   - 密度分层：高密度工具栏/Ribbon（14–18px）用 `line`（`stroke-width: var(--office-icon-stroke, 1.65)`）；激活态/侧栏 Tab（16px）点缀 `duotone` 或 `line-duo`；低密度空态/上传/卡片（32–48px）用 Layered 双层风；遵守 `prefers-reduced-motion: reduce` 与 `[data-office-reduce-motion="true"]`。
   - **15 枚自绘办公缺口图标**（`packages/vue-ui/src/icons/office-custom/`）：边框子族 6 枚（`border-all`, `border-top`, `border-bottom`, `border-left`, `border-right`, `border-none`）+ 单元格与行列子族 9 枚（`cells`, `column-insert`, `column-delete`, `row-insert-above`, `row-insert-below`, `row-delete`, `merge-cells`, `split-cells`, `grid-off`），统一 `viewBox="0 0 24 24"`、`round` 端帽/折角、`currentColor`。

### 2.2 发丝线（Hairline）、三层中性画布与格式强调色

所有 Token 严格限定在 `[data-office-theme]` 与 `[data-office-app]` 作用域内，保持宿主全局样式零污染：

- **`0.5px` 发丝线**：结构性卡片、面板边框、分隔线与轮廓环统一使用 `--office-hairline: 0.5px` 与 `box-shadow: 0 0 0 0.5px` 阴影环，在 2× DPR 屏幕呈现亚像素精细度。
- **三层中性画布层级**：
  - 工具带/顶栏 `--office-chrome-bg`（Light `#f5f5f5` / Dark `#18191b`）+ 抬起卡片 `--office-chrome-card`（`#ffffff` / `#232528`）
  - 画布底色 `--office-canvas`（`#e9ebee` / `#26282c`）+ 侧栏底色 `--office-panel-bg`（`#f8f9fa` / `#1c1e21`）
  - 纸张物理面 `--office-paper`（`#ffffff` / `#ffffff`）+ 底部状态栏 `--office-status-bg`（`#f3f4f6` / `#18191b`）
- **5 大格式强调色（`--office-app-accent`）与系统通用色**：

| 格式 / 场景 | `[data-office-app]` | Light 强调色 | Dark 提亮强调色 |
| --- | --- | --- | --- |
| **DOCX / Docs** | `docx` | `#3276cd` | `#5b9cf0` |
| **XLSX / Sheets** | `xlsx` | `#4fa16b` | `#68bf86` |
| **PPTX / Slides** | `pptx` | `#d33922` | `#ee6a54` |
| **PDF** | `pdf` | `#ef4444` | `#f87171` |
| **OFD（印章红）** | `ofd` | `#b91c1c` | `#f87171` |
| **System / 通用** | default | `#2563eb` | `#60a5fa` |

### 2.3 四类标准选区与 `OfficeObjectReference` Schema v1

`OfficeSelectionOverlay` 提供统一的 4 类视觉选区，所有悬浮操作条统一声明 `flex: 0 0 auto` 确保窄高视口完整可见：

| 选区类型 (`kind`) | 适用格式 | 交互与视觉结构 |
| --- | --- | --- |
| `text` | DOCX / 富文本 | 文本高亮底纹 + 2px 光标 + 悬浮格式条（加粗/斜体/下划线/高亮/批注/链接）+ 字数/段落胶囊 |
| `range` | XLSX / 电子表格 | 绿色边框 + 首单元格虚线锚点 + 右下角填充柄 + 选区坐标与聚合胶囊（随列头与缩放精确对齐） |
| `object` | PPTX / 图片 / 图表 | 透明内容区（保持对象清晰可见）+ 8 向缩放柄 + 顶部旋转柄 + 悬浮操作条（置顶/对齐/锁定/删除）+ 尺寸角度胶囊 |
| `region` | PDF / OFD 版式 | 虚线语义选框 + 8 向缩放柄 + 左上角类型标签 + 底部纯操作条（高亮/批注/脱敏/复制引用/取消，OFD 支持验签） |

每次用户确认选择后，Surface 发射符合 `@arcships/office-interaction` Schema v1 的 **`OfficeObjectReference`**（包含 `documentId`、`revision`、格式语义定位器 `locator`、内容证据、规范化几何与可靠度元数据）。宿主重开修改后的文件后可调用 `resolve` / `describe` 复定位；宿主挂载 `capturePreview` 钩子时支持实时截图采集，未挂载采集能力时 `captureReferencePreview()` 返回结构化 `CAPTURE_UNSUPPORTED`。

### 2.4 三端容器响应式、真实缩放与无障碍契约

三端布局统一由 CSS Container Queries（`container-type: inline-size`）驱动；需要 DOM 测量的 Viewer 统一采用原生布局缩放，溢出滚动容器采用 `margin: auto` + `width: max-content` 或块级包裹层，确保双向滚动平移完整可达：

| 断点 | 顶部 Ribbon | 左导航栏 | 右检查器 | 底栏与原生真缩放 |
| --- | --- | --- | --- | --- |
| **Desktop（`>960px`）** | Tab + `48px` 圆角卡片组（Grid 0px 对齐） | `docked`（220px） | `docked`（276px） | 完整状态项 + 视图切换 + `- [滑杆] + 100%` |
| **Tablet（`641–960px`）** | 可滚动 Tab + 卡片组 | `overlay` 抽屉 + scrim | `overlay-right` 抽屉 | 精简徽章/滑杆，保留步进与百分比 |
| **Mobile（`≤640px`）** | `44px` AppBar + `40px` 可滑 pill 条 | `overlay` 抽屉 | `bottom-sheet` | `40px` 底栏：`导航` + `属性` + `− / 适宽 / +`（`+` 始终在 `stageRight - 4` 内） |

- **全格式原生 `适宽`**：DOCX `fit-mode="width"`、XLSX `controller.setZoomScale(75)`、PPTX 无头 `fitScale` + `refresh()`、PDF `default-zoom="fit-width"` + `min-zoom="0.3"`、OFD 按 `widthMm` 动态计算 `fitZoomPct`。
- **键盘与 `axe-core` 无障碍契约**：Light / Dark 双主题均需达到 **`axe-core` 零严重/高危违规**；每个图标按钮具备可见文字或 `aria-label` + tooltip；DOCX/PDF/PPTX 共享一致的键盘导航与焦点环语义（见 [viewer-keyboard.md](../guide/viewer-keyboard.md)）；`--office-ui-scale` 独立作用于 Chrome，文档画布缩放由各格式控制器独立管理。

---

## 第三部分：编辑与保真往返操作规范

### 3.1 人机双模编辑矩阵（`review` vs `immediate`）

五格式 `OfficeEditableSession` 均支持**人类交互与 Agent 事务统一写入**，并提供 `review`（提案审阅模式）与 `immediate`（立即提交模式）：

| 格式 | `review` 提案模式语义 | `immediate` 模式语义 | 撤销/重做与乐观锁 |
| --- | --- | --- | --- |
| **DOCX** | 内存实时生成原生 OOXML `<w:ins>` / `<w:del>` / `<w:rPrChange>` / `<w:pPrChange>` 修订标记，支持逐条/全部 Accept/Reject | 直接变更 `DocModel` 正文/样式/表格/页眉页脚，保留其余未改部件 | 写时复制（CoW）历史栈 + 图片字节共享；`expectedRevision` 失配返回 `REVISION_CONFLICT` |
| **XLSX** | 进入提案队列并展示预览 Diff，**0 次整文件重载**；Accept 提交至 WASM 工作簿，Reject 100% 回滚 | 写入值/公式/格式/对象并即时触发 WASM 重算，更新关联引用 | 原子快照 `undo()` / `redo()` 覆盖人类与 Agent 混合操作；`expectedRevision` 校验 |
| **PPTX** | 幻灯片增删/重排/元素编辑/模板合并进入审阅队列，支持 `audit_layout` 预检 | 直接更新目标幻灯片模型、EMU 几何、图表数据与演讲者备注 | 按会话 FIFO 队列 + `undo()` / `redo()`；`expectedRevision` 校验 |
| **OFD** | 非破坏性批注（Highlight/Comment/FreeText/Stamp）进入提案队列，支持 Accept/Reject | 无签章文档支持正文/标红/模板替换；有签章文档保持增量批注模式 | 增量批注层独立管理，支持 `undo()` / `redo()`；受保护签章违规返回 `POLICY_DENIED` |
| **PDF** | 高亮/批注/FreeText/形状/表单填充/待标红标记进入提案队列；`apply_redactions` 须显式确认 | 写入 PDF 内存状态并支持增量更新；`apply_redactions` 永久移除内容流文本 | 原子历史恢复；`expectedRevision` 失配保持文档零变更 |

### 3.2 字节级无损往返、宏透传与安全保障机制

1. **未触及 ZIP 部件 100% SHA-256 保持不变**：针对定向编辑（如修改单个段落、单个工作表、单页幻灯片、OFD 增量批注、模板 `merge_template`、`stripScripts`），导出重打包器按原本地头与压缩载荷**原样拷贝**所有未修改部件（如 `docProps/custom.xml`、`word/styles.xml`、`word/footer1.xml`、未改 `xl/worksheets/sheet*.xml`、未改 `ppt/slides/slide*.xml`、OFD `OFD.xml`/`PublicRes.xml`/`Doc_0/Signs/**`），确保 **100% SHA-256 一致**。
2. **`vbaProject.bin` 透传与四类脚本治理**：默认编辑与往返导出**原样透传** `vbaProject.bin`、ActiveX 与 OLE 嵌入部件（零破坏、零执行）；调用 `office/stripScripts` 移除可执行脚本（`vba` / `pdf_js` / `all_executable`）时，同步将宏启用 Content-Type 降级为标准无宏 Content-Type，并保持其余部件字节级不变。
3. **默认安全守卫（结构化错误阻断）**：
   - **OFD 签章完整性保护**：带签章文档拦截 `replace_ofd_text_object`、`redact_ofd_region`、`merge_ofd_template` 及签名部件 `rawSet`（返回 `POLICY_DENIED`）。
   - **XML 良构与 ZIP 路径规范化**：`rawSet` 执行严格 XML 良构校验（畸形 XML 返回 `VALIDATION_FAILED`），并拦截 `../`、绝对路径或控制字符路径（返回 `POLICY_DENIED`）。
   - **零 `eval` 批量脚本引擎**：`office/runBatchScript` 执行 v2.0 声明式白名单与禁用键守卫（出现 `eval`/`js`/`code`/`function`/`__proto__`/`constructor`/`prototype` 返回 `ZERO_EVAL_VIOLATION`）。
   - **只读与跨源鉴权**：`policy.readOnly` 拦截写入请求（`POLICY_DENIED`）；未授权 `postMessage` origin 返回 `UNAUTHORIZED`；超限预算触发原子回滚并返回 `BATCH_BUDGET_EXCEEDED`。
   - **内容流真标红（True Redaction）**：PDF `apply_redactions` 物理抹除目标区域底层内容流字符，确保不可提取恢复。

---

## 第四部分：验证与质量门禁

所有开源评测赛道、方法论与机器可读清单统一归档于 [`benchmarks/`](../../benchmarks/README.zh-CN.md)。以下为现行量化门禁矩阵：

| 门禁维度 | 核心命令 / 入口 | 通过标准 | 关联标准文档 |
| --- | --- | --- | --- |
| **开源基准总入口** | `node benchmarks/run.mjs` | 7 大开源评测赛道与 UX 评分标准可复现运行 | [benchmarks/README.zh-CN.md](../../benchmarks/README.zh-CN.md) · [METHODOLOGY.md](../../benchmarks/METHODOLOGY.md) · [catalog.json](../../benchmarks/catalog.json) |
| **DOCX 保真验收** | `pnpm fidelity:run` | 正式语料 L0–L4：零丢字/裁切/溢出，页数差 `= 0`，锚点 P95 `≤ 2px` / Max `≤ 8px` | [ACCEPTANCE.md](../../tests/fidelity-corpus/ACCEPTANCE.md) |
| **系统化编辑基准（`C×M×P`）** | `scripts/ci/evaluate-editing-benchmark.mjs` | `C-Score ≥ 92%`、`M-Score ≥ 95%`、`P-Score ≥ 98%`、未改部件 SHA-256 100% 匹配 | [systematic-office-editing-benchmark-plan.md](../testing/systematic-office-editing-benchmark-plan.md) |
| **WPS 与 OFD 评价（`G0–G5`）** | `node scripts/fixtures/verify-wps-ofd-corpus.mjs` | 34/34 嗅探 100%、伪装路由 100%、4 类错误码精确命中、签章页 SHA-256 100% 不变 | [wps-ofd-evaluation-spec.md](../testing/wps-ofd-evaluation-spec.md) |
| **图标单轨门禁** | `pnpm icons:check` | 仅 `packages/vue-ui/src/icons.ts` 允许直连 `kubai-icons-vue`，全仓单轨一致 | [icon-policy.md](../design/icon-policy.md) |
| **样式 / 纯净度 / 归属** | `pnpm lint:style` · `pnpm vue:purity` · `node scripts/ci/verify-attribution.mjs` | Token Guard 0 新增违规、Vue 包 0 React 泄漏、开源许可署名 100% 合法 | [vue-package-framework-boundary.md](../design/vue-package-framework-boundary.md) |
| **无障碍与视觉回归** | `pnpm test:a11y` · `pnpm ui:baseline` | Light/Dark 双主题 `axe-core` 0 违规；4 视口审批基线无未授权偏差 | [ui-parity-ci.md](../testing/ui-parity-ci.md) |
| **文档与发布门禁** | `pnpm test:docs` · `pnpm test:consumer` · `pnpm test:release` | 全部相对链接有效、契约字符串完整、12 个真实 `.tgz` 工作区外安装通过 | [VERIFICATION.md](../../VERIFICATION.md) |

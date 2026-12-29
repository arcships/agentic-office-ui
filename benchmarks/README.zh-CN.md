# Agentic Office UI — 开源基准评测中心

[English](README.md) | [简体中文](README.zh-CN.md)

本目录汇总了可复现、无敏感数据、基于 Apache-2.0 协议开源的综合评测体系，覆盖 DOCX、XLSX/XLSM、PPTX、OFD、PDF 以及传统 Office/WPS/ODF/iWork 格式的**排版保真度**、**Agent 编辑与多模态工具调用**、**容器嗅探与安全边界**、**UI 一致性与无障碍**以及**浏览器性能预算**。

所有评测轨道均**原地引用**既有冻结语料（零复制二进制文件），并将机器可读清单与确定性校验 CLI 配对，方便第三方排版引擎、编辑器与 AI Agent 运行时直接复用同一套基准并进行同口径横向对比。

- **评测总清单：** [catalog.json](catalog.json)（`schemaVersion: "1.0.0"`，`releaseLine: "1.0.0-rc.1"`）
- **工具与 RPC Schema：** [schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json)（`schemaVersion: "2.0.0"`，MCP `2025-03-26`）
- **评测方法论：** [METHODOLOGY.md](METHODOLOGY.md)
- **统一运行器：** [run.mjs](run.mjs)
- **Schema 导出脚本：** [scripts/export-agent-tool-schema.mjs](scripts/export-agent-tool-schema.mjs)
- **开源许可：** [Apache-2.0](../LICENSE)（`containsSensitiveData: false`）

---

## 评测矩阵（7 大轨道 + UX 人工图形化量规）

| 轨道 ID | 范围与真值参照 | 冻结资产规模 | 核心阈值 / 关卡 | CLI Suite |
| :--- | :--- | :--- | :--- | :--- |
| `docx-fidelity` | DOCX 预览保真度 vs. Microsoft Word 16.0 COM（[word-oracle.json](../tests/fidelity-corpus/word-oracle.json)、[eval.md](../eval.md)、[ACCEPTANCE.md](../tests/fidelity-corpus/ACCEPTANCE.md)、[BASELINE.md](../tests/fidelity-corpus/BASELINE.md)） | 40 例（rev `2026-12-09`） | 页数差 = `0`，段数差 = `0`，页命中率 ≥ `98%`，`dy` P95 ≤ `2 px`、max ≤ `8 px`，`dx` P95 ≤ `4 px` | `fidelity` |
| `editing-v1` | Agent 编辑基准 v1 `C×M×P`（[manifest](../tests/editing-benchmark-corpus/manifest.json)、[capabilities](../tests/editing-benchmark-corpus/capabilities.json)、[tasks](../tests/editing-benchmark-corpus/tasks.json)） | 4 合成 + 10 故障注入（F01–F10）+ 22 引用，29 能力，36 任务 | `C ≥ 92%`、`M ≥ 95%`、`P ≥ 98%`、未改部件 SHA-256 `100%`、故障召回 ≥ `95%`、`0` 个 COM 修复弹窗 | `editing-v1`、`editing-browser-v1` |
| `editing-v2` | 多模态、统一句柄、音视频与脚本治理 v2 `C2×M2×P2`（[manifest](../tests/editing-benchmark-corpus-v2/manifest.json)、[capabilities](../tests/editing-benchmark-corpus-v2/capabilities.json)、[tasks](../tests/editing-benchmark-corpus-v2/tasks.json)） | 4 合成 + 3 引用，16 能力，24 任务（固定 ZIP 时间戳 `2026-01-01T00:00:00.000Z`） | `C2 ≥ 95%`、`M2 ≥ 95%`、`P2 ≥ 98%`、VBA 透传 `100%`、原生多模态 `100%`、`zeroEvalVerified: true` | `editing-v2`、`editing-browser-v2` |
| `wps-ofd` | WPS、传统 Office、RTF/ERP/MHTML、ODF、iWork 与国标 `.ofd`（[manifest](../tests/wps-ofd-corpus/manifest.json)、[spec](../docs/testing/wps-ofd-evaluation-spec.md)） | 34 样本 + 34 份 Oracle（22 正面、8 伪装后缀、4 负面安全边界，seed `20261226`） | 非混合硬关卡 `G0–G5`：嗅探 `34/34`、文字召回 `100%`、嗅探 ≤ `200 ms`、FAT 环路 ≤ `50 ms`、OFD 框偏差 P95 ≤ `1.0 px` | `wps-ofd`、`wps-ofd-verify` |
| `core-fixtures` | 核心多格式样本完整性（[manifest](../test-data/manifest.json)、[coverage](../test-data/corpus-coverage.json)、[docs](../docs/fixture-corpus.md)） | 38 份基础样本，30 条特性矩阵 | SHA-256 校验与特性覆盖追踪全通过 | `fixtures` |
| `ui-parity-a11y` | 像素/路由一致性、图标、样式规范与无障碍（[pixel-parity](../scripts/ci/pixel-parity.mjs)、[route-parity](../scripts/ci/route-parity.mjs)、[a11y-check](../scripts/ci/a11y-check.mjs)） | `tests/visual/`（899 文件）、`tests/baseline/`（542 文件） | 无意外像素/路由回归，零 axe-core 违规 | `a11y`、`ui-parity`、`ui-parity-routes` |
| `performance-playback` | Chromium 149 性能预算与 PPTX 播放验收（[Windows 基线](../tests/blackbox/performance-baseline.json)、[Linux 基线](../tests/blackbox/performance-baseline-linux-x64.json)、[性能说明](../docs/testing/performance-baseline.md)、[播放验收](../docs/pptx-playback-compatibility-and-acceptance.md)） | 11 样本，3 轮 × 10 秒滚动 | 回归上限 ≤ `10%`（最小容差 `10 ms`），CSS 下限 `500,000` 字节，离开页面后零 Worker/URL 泄漏 | `performance` |
| `ux-graphical-verification` | 全量长链路图形化体验量规（[plan](../docs/testing/full-ux-graphical-verification-plan.md)） | 11 章（Ch01–Ch11），68 样本，26 Demo 路由 + 1 Lab 应用 | 全程录屏、关键帧拼图与遥测数据，覆盖 Bare 与 `?demo=1` 双模式 | 人工量规 |

---

## 快速开始

在仓库根目录执行以下命令（CLI 与 Schema 导出脚本均零外部依赖）：

```powershell
# 查看全部评测轨道（对齐表格或原始 catalog JSON）
node benchmarks/run.mjs --list
node benchmarks/run.mjs --list --json

# 校验 catalog 路径、JSON 清单、Markdown 相对链接及 Schema 一致性
node benchmarks/run.mjs --check-integrity

# 重新导出或校验实时 @arcships/office-agent 工具与 RPC Schema
node benchmarks/scripts/export-agent-tool-schema.mjs
node benchmarks/scripts/export-agent-tool-schema.mjs --check

# 分发运行指定评测套件（可在 -- 后透传参数）
node benchmarks/run.mjs --suite wps-ofd-verify
node benchmarks/run.mjs --suite fixtures
node benchmarks/run.mjs --suite editing-v1 -- --mode baseline
node benchmarks/run.mjs --suite editing-v2 -- --mode gate --office-com
node benchmarks/run.mjs --suite fidelity
node benchmarks/run.mjs --suite performance
node benchmarks/run.mjs --suite a11y
node benchmarks/run.mjs --suite ui-parity
```

Windows PowerShell 5.1 提示：请使用 `;` 分隔命令，不要使用 `&&`。

---

## 机器可读产物

- **[benchmarks/catalog.json](catalog.json)** — 统一登记 7 条评测轨道与 `ux-graphical-verification` 量规的精确计数、阈值、清单路径与运行套件 ID。
- **[benchmarks/schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json)** — 直接从编译后的 `dist/` 产物确定性导出的契约快照，包含：
  - **42** 个 JSON-RPC 方法（`OFFICE_AGENT_RPC_METHODS`），含分类、说明与对应内置 MCP 工具映射。
  - **27** 个内置 MCP 工具（`office_*`），直接采自 `createMcpHandler(bridge, { includeBuiltInTools: true }).listTools()`。
  - **91** 个格式级 Agent 工具（`docx`: 23、`xlsx`: 21、`pptx`: 22、`ofd`: 10、`pdf`: 15），保留完整 JSON Schema `parameters`。
  - **21** 条错误码定义（跨 `JSON_RPC_ERROR_CODES` 与 `OFFICE_AGENT_RPC_ERROR_CODES` 共 **20** 个唯一数值码）。
  - 统一句柄正则文法、Draft 2020-12 `DualCoordinates` schema 与多模态带外契约（`maxInlineTextBase64Chars: 4096`）。

---

## 第三方引擎如何接入与对比

1. **锁定固定分母与哈希。** 读取各冻结清单（`word-oracle.json`、`editing-benchmark-corpus/manifest.json`、`editing-benchmark-corpus-v2/manifest.json`、`wps-ofd-corpus/manifest.json`）并校验 SHA-256；禁止删除失败样本或移动分母。
2. **坚持非混合硬关卡纪律。** 逐项独立报告 `L0–L4`、`G0–G5`、`C/M/P` 与 `C2/M2/P2`，禁止以低优先级收益抵消高优先级退化。完整公式见 [METHODOLOGY.md](METHODOLOGY.md)。
3. **复用统一工具与句柄契约。** 将外部 MCP 或 Agent 运行时对齐到 [schemas/office-agent-tools.schema.json](schemas/office-agent-tools.schema.json)，确保统一句柄（`docx:n3`、`xlsx:Summary!B2:B5`、`pptx:s0:el3`、`ofd:p0:obj3`、`pdf:p0:annot2`）、双坐标系与原生多模态块可直接对比。
4. **区分自检与权威真值。** 每次发布报告同时记录 Word/Excel/PowerPoint 16.0 COM 版本号、Chromium 版本、视口（`1440×900`, DSF `1`）、语言（`zh-CN`）与字体集环境。

---

## 许可与数据合规

- 本目录所有脚本、Schema、清单及所引用的合成/基准样本均遵循 [Apache License 2.0](../LICENSE)。
- `containsSensitiveData: false` — 不包含任何客户文档、凭据或个人敏感信息。

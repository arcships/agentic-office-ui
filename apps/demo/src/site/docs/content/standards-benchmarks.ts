import type { DocPageDef } from "../types"

export const STANDARDS_AND_BENCHMARKS_DOCS: DocPageDef[] = [
  // =========================================================================
  // 1. benchmarks
  // =========================================================================
  {
    slug: "benchmarks",
    group: "标准与发布",
    title: "开源评测集与基准测试",
    enTitle: "Open-Source Benchmarks & Evaluation Suites",
    description:
      "7 组固定样本的自动评测和 1 组界面体验验收，覆盖还原度、编辑、WPS/OFD、性能和无障碍。",
    accent: "neutral",
    badge: "OPEN SOURCE",
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "non-blended-discipline",
        title: "为什么单独分项计分",
        blocks: [
          {
            type: "p",
            text: "所有评测集都放在仓库的 `benchmarks/`（总索引是 `benchmarks/catalog.json`）以及对应的样本目录下。样本由脚本固定生成并锁定了 SHA-256，按 Apache-2.0 开源，不含任何真实业务敏感数据（`containsSensitiveData: false`）。",
          },
          {
            type: "ul",
            items: [
              "**分开算分，不取平均**：还原度、结构完整性、公式结果、性能和无障碍各自单独计分，防止丢字、印章损坏、公式算错这类严重问题被其他高分项掩盖。",
              "**固定样本和哈希**：每份样本都记了 `sha256`、`bytes` 和 `case ID`，换版本或换引擎重跑都能对上账。",
              "**以权威结果为基准**：主要对照 MS Office 16.0 COM 和 GB/T 33190 的解析结果；自截图对比用来防止界面样式悄悄退化。",
              "**结果只有四种状态**：每条样本的每一项检查明确标记为 `PASS` / `FAIL` / `UNVERIFIED` / `N/A`，方便复查。",
            ],
          },
          {
            type: "callout",
            variant: "info",
            title: "其他引擎也能直接拿来跑",
            text: "任何文档引擎、渲染器或 Agent 框架都可以直接读取 `benchmarks/catalog.json` 和这套固定样本，用同一个通过标准做横向对比：先执行 `node benchmarks/run.mjs --list --json` 拿清单，再加载样本对比预期 Oracle 输出。",
          },
        ],
      },
      {
        id: "tracks-matrix",
        title: "7 组自动评测与体验验收清单",
        blocks: [
          {
            type: "table",
            headers: ["评测 ID", "清单 / 入口路径", "样本与任务数量", "主要指标与通过线"],
            rows: [
              [
                "`docx-fidelity`",
                "`tests/fidelity-corpus/word-oracle.json`",
                "40 份 Word Oracle 样本",
                "页数差 `= 0`；页命中 `≥ 98%`；同页 `dy` P95 `≤ 2 px` / max `≤ 8 px`",
              ],
              [
                "`editing-v1`",
                "`tests/editing-benchmark-corpus/manifest.json`",
                "4 份合成 + 10 类故障(F01–F10) + 22 引用 / 29 能力 / 36 任务",
                "`C ≥ 92%`、`M ≥ 95%`、`P ≥ 98%`；没改的部分 SHA-256 `100%` 一致；故障检出 `≥ 95%`",
              ],
              [
                "`editing-v2`",
                "`tests/editing-benchmark-corpus-v2/manifest.json`",
                "4 份合成 + 3 引用 / 16 能力 / 24 任务",
                "`C2 ≥ 95%`、`M2 ≥ 95%`、`P2 ≥ 98%`；`vbaProject.bin` 原样保留 `100%`；零 `eval`；原生多模态 `100%`",
              ],
              [
                "`wps-ofd`",
                "`tests/wps-ofd-corpus/manifest.json`",
                "34 份样本 + 34 份 Oracle",
                "`G0` 识别 `34/34`；`G1` 召回 `100%`；`G4` 签章文件 SHA-256 `100%` 不变",
              ],
              [
                "`core-fixtures`",
                "`test-data/manifest.json`",
                "38 份核心格式样本",
                "路径齐全，覆盖记录 `corpus-coverage.json` 和 SHA-256 校验通过",
              ],
              [
                "`ui-parity-a11y`",
                "`tests/visual/`、`tests/baseline/`",
                "多分辨率截图 + 明/暗主题",
                "像素和路由对比通过；`axe-core` 明暗双主题零违例",
              ],
              [
                "`performance-playback`",
                "`tests/blackbox/performance-baseline.json`",
                "首帧 / 翻页 / 内存 / 3 轮中位数",
                "退步 `≤ 10%` 且 `≤ 10 ms`；CSS 体积和回放兼容性稳定",
              ],
              [
                "`ux-graphical-verification`",
                "`docs/testing/full-ux-graphical-verification-plan.md`",
                "Ch01–Ch11 / 68 份物料 / 26+ 路由",
                "长流程模拟人工操作的录屏和遥测验收标准（单独做体验评估）",
              ],
            ],
          },
        ],
      },
      {
        id: "cli-quickstart",
        title: "命令行怎么跑",
        blocks: [
          {
            type: "p",
            text: "`benchmarks/run.mjs` 不依赖任何第三方包，用来列出评测项、检查清单完整性和调用对应的评测脚本：",
          },
          {
            type: "code",
            lang: "bash",
            title: "一键复现与完整性检查",
            code: `# 1. 列出全部评测项和元数据（支持 --json）
node benchmarks/run.mjs --list

# 2. 检查 catalog.json、全部 JSON 清单、Markdown 相对链接和 Tool Schema
node benchmarks/run.mjs --check-integrity

# 3. 跑编辑评测 v2 和 WPS / OFD 评测
node benchmarks/run.mjs --suite editing-v2
node benchmarks/run.mjs --suite wps-ofd

# 4. 跑 DOCX 还原度、性能和无障碍测试
pnpm fidelity:run
pnpm test:performance
pnpm test:a11y

# 5. 检查 Agent Tool Schema 和代码实现是否一致
node benchmarks/scripts/export-agent-tool-schema.mjs --check`,
          },
        ],
      },
      {
        id: "scoring-models",
        title: "各项测试怎么评分",
        blocks: [
          {
            type: "p",
            text: "四组核心测试各自独立计分，并按优先级逐项检查：",
          },
          {
            type: "table",
            headers: ["评测组", "分项构成", "硬性通过条件"],
            rows: [
              [
                "`editing-v1` (`C×M×P`)",
                "`C` 覆盖率（C1 创建与导出 20% / C2 三层编辑 50% / C3 自检与查询 18% / C4 6 种通信方式 12%）；`M` 完备率（M1–M6）；`P` 准确度（P1–P5）",
                "`C ≥ 92%`、`M ≥ 95%`、`P ≥ 98%`；MS Office 16.0 COM 打开零修复弹窗；`F01–F10` 故障检出 `≥ 95%`",
              ],
              [
                "`editing-v2` (`C2×M2×P2`)",
                "四大等权项（各 25%）：`V2.A` 读出来和写回去用同一个编号及双坐标、`V2.V` 单独返回原生多模态块、`V2.AV` 音视频与时间轴、`V2.S` 四类脚本管理",
                "`C2 ≥ 95%`、`M2 ≥ 95%`、`P2 ≥ 98%`；`blastRadiusUntouched` 和 `vbaPassthrough` 都是 `100%`；`zeroEvalVerified = true`",
              ],
              [
                "WPS / OFD (`G0–G5`)",
                "`G0` 识别与安全 → `G1` 内容与资源 → `G2` 几何与公式 → `G3` 人工+Agent 编辑 → `G4` 标准导出与保签章 → `G5` 纯净性与零退步",
                "按顺序逐项检查：前一关过了再看下一关；异常样本要返回约定的错误码",
              ],
              [
                "DOCX 还原度 (`L0–L4`)",
                "`L0` 语义结构 → `L1` 页数和段首位置（Word COM）→ `L2` 换行位置与表格行高 → `L3` 导出 PDF 像素对比 → `L4` 选区和锚点位置",
                "先保不丢字、不裁字、不溢出 → 再保页数差 `= 0` → 再看垂直对齐（覆盖 `≥ 90%`、命中 `≥ 98%`、P95 `≤ 2 px`）→ 最后看工程和性能",
              ],
            ],
          },
          {
            type: "callout",
            variant: "tip",
            title: "相关文档",
            text: "排版和编辑规则见 [排版、界面与编辑规范](/#/docs/rendering-operations)；42 个 RPC 和 91 个会话工具见 [Agent Tool Schema 参考](/#/docs/agent-tool-schema)。",
          },
          {
            type: "demo-card",
            title: "去 Agent 工作台实际体验",
            desc: "打开多格式工作台，看看修改建议审阅、统一对象编号和通信调试是怎么工作的。",
            to: "/agent-workspace",
            accent: "neutral",
            cta: "进入 Agent 工作台",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 2. rendering-operations
  // =========================================================================
  {
    slug: "rendering-operations",
    group: "标准与发布",
    title: "排版、界面与编辑规范",
    enTitle: "Rendering Standards & Operations Spec",
    description:
      "五种格式怎么按文件内容识别和渲染、Design System v2 界面规范、四类选区和保存导出规则。",
    accent: "docx",
    demoRoute: "/docx-editor",
    sections: [
      {
        id: "five-format-rendering",
        title: "五种格式怎么显示与识别",
        blocks: [
          {
            type: "p",
            text: "不管文件后缀写了什么，打开前都会先读文件头内容，做 5 步自动识别（覆盖 51 种常见扩展名和改过后缀的文件）。WPS/ET/DPS、旧版 OLE2、ODF、RTF/MHTML/2003 XML 和 Apple iWork 都能分到正确的显示和导出流程。",
          },
          {
            type: "table",
            headers: ["格式", "显示与排版方式", "兼容处理与安全提示"],
            rows: [
              [
                "DOCX",
                "先测量再分页（`L0–L4`），尽量对齐原字体和行距，叠加显示修订和批注",
                "支持 WPS `.wps/.wpt`、`.doc`、`.rtf`、MHTML、Word 2003 XML 转换；ODF `.odt` 只读导入",
              ],
              [
                "XLSX / XLSM",
                "内置 `duke-sheets` WASM 公式引擎，支持冻结窗格、条件格式、图表/透视表和 `DISPIMG`",
                "支持 `.et/.ett`、`.xls`、伪装成 `.xls` 的 ERP HTML 表格、2003 XML、`.ods`/`.tsv`；`.xlsm` 宏默认原样保留",
              ],
              [
                "PPTX",
                "16:9 / 自定义 EMU 画布、动画与触发器时间轴、Morph 过渡、内嵌音视频和 WebVTT 字幕",
                "支持 WPS `.dps/.dpt`、`.ppt`、`.odp` 转标准 PPTX；带放映界面和演讲者视图",
              ],
              [
                "PDF",
                "PDFium WASM 渲染，`50 MiB` 大小限制（`PDF_TOO_LARGE`），补齐缺字 CJK 字形，支持 AcroForm",
                "加密 PDF 返回 `PASSWORD_REQUIRED`；支持增量保存批注和真删除底层文字脱敏（`apply_redactions`）",
              ],
              [
                "OFD",
                "纯前端独立实现的 GB/T 33190-2016、`CGTransform` 字符映射、CTM 矩阵和 GB/T 38540 电子印章",
                "支持 PNG / 嵌套子 OFD 矢量印章验签；默认增量保存批注，可用 `exportOfdAsPdf()` 转标准 PDF",
              ],
            ],
          },
          {
            type: "p",
            text: "遇到打不开的文件时会给出明确错误码，方便你在界面上提示用户：WPS 云文档指针返回 `WPS_CLOUD_POINTER`，加密文件返回 `PASSWORD_REQUIRED`，损坏的 CFB/FAT 死循环返回 `CORRUPT_CFB`（`≤ 50 ms` 退出），缺少 `Preview.pdf` 的 iWork 文档返回 `IWORK_PREVIEW_PDF_MISSING`。",
          },
        ],
      },
      {
        id: "design-system-v2",
        title: "Design System v2 视觉与组件规范",
        blocks: [
          {
            type: "ul",
            items: [
              "**怎么对接你自己的业务**：`packages/vue-*` 专注于把文档显示好、提供标准工具栏、属性面板和四类选区控件，并通过 `@reference-confirm`、`use*AgentSession` 和 `@arcships/office-agent` 把事件和会话开放出来，方便你按需接入聊天、批注和存储。",
              "**统一图标 `<OfficeIcon />`**：基于 `kubai-icons-vue@0.35.2` 和 15 个内置办公图标，支持 `line` / `duotone` / `layered` 三种风格，也可以用 `provideOfficeIcons()` 添自己的图标。",
              "**细边框（`0.5px`）和三层底色**：结构边框和浮层轮廓统一使用 `--office-hairline: 0.5px`，把工具栏、灰色画布背景和白底纸张区分得很清楚。",
              "**五种格式强调色**：DOCX `#2463b8`、XLSX `#2d7a47`、PPTX `#b82e1a`、PDF `#c82323`、OFD 印章红 `#b91c1c`（暗色模式自动提亮，保证 WCAG AA 对比度）。",
              "**三档宽度适配与真实缩放**：用 Container Queries 适配 Desktop（`> 960px`）、Tablet（`641–960px`）、Mobile（`≤ 640px`），按真实字号和画布缩放，确保文字选区不跑偏。",
              "**无障碍支持**：工具栏和弹层都处理好了键盘焦点和 `aria-label`，`axe-core` 明暗双主题零违例。",
            ],
          },
        ],
      },
      {
        id: "selection-and-cinema-hud",
        title: "四类选区与 PPTX 放映控制条",
        blocks: [
          {
            type: "table",
            headers: ["选区类型", "适用格式", "交互与外观"],
            rows: [
              [
                "`text`",
                "DOCX / 富文本",
                "选区底色 + `2px` 光标 + 悬浮格式条（粗/斜/下划线/高亮/批注/链接）+ 字数提示",
              ],
              [
                "`range`",
                "XLSX / 表格",
                "绿色选框 + 首格虚线框 + 填充柄 + 坐标与求和/均值提示，滚动和缩放时紧贴格子",
              ],
              [
                "`object`",
                "PPTX / 图片 / 图表",
                "中间透明不挡内容 + 8 个缩放手柄 + 顶部旋转手柄 + 尺寸角度提示",
              ],
              [
                "`region`",
                "PDF / OFD 版式",
                "虚线选框 + 8 个手柄 + 类型标签 + 底部操作条（高亮/批注/脱敏/复制引用）",
              ],
            ],
          },
          {
            type: "p",
            text: "确认选区后统一发出 `schemaVersion: 1` 的 `OfficeObjectReference`（带文档版本号、各格式 `locator`、重定位指纹和定位准确度）。PPTX 放映模式（`mode=\"present\"`）采用暗色全屏控制界面：顶部有计时和退出按钮，底部有分段进度条，支持激光笔（`L`）、画笔标注（`P`）、黑/白屏（`B`/`W`）、幻灯片总览（`G`）和演讲者视图；手机端自动切为双层圆角毛玻璃底部条。",
          },
        ],
      },
      {
        id: "editing-roundtrip-matrix",
        title: "编辑与保存导出规则",
        blocks: [
          {
            type: "table",
            headers: ["能力", "规则说明", "怎么检查"],
            rows: [
              [
                "双模式编辑",
                "`review`（生成修改建议，可逐条或全部接受/拒绝）和 `immediate`（直接改文档）",
                "不用重新加载整个文件；`rejectAllProposals` 会 100% 回到修改前的样子",
              ],
              [
                "撤销 / 重做",
                "用写时复制（Copy-on-Write）记录历史，人工和 Agent 的操作进同一个栈",
                "`office/undo` / `office/redo`，写入前可通过 `expectedRevision` 检查版本号（冲突返回 `-32001`）",
              ],
              [
                "只改编辑过的部分",
                "局部编辑或套模板导出时，没动过的 ZIP 子文件原样保留",
                "对比 SHA-256 要 `100%` 一致（`styles.xml`、`theme1.xml`、没改的页/表）",
              ],
              [
                "`.xlsm` 宏原样保留",
                "默认原样保留 `xl/vbaProject.bin`、`customXml/**` 和宏 Content-Type",
                "返回 `MACRO_PRESERVED_READONLY` 提示；需要去掉时手动调用 `stripScripts`",
              ],
              [
                "OFD 印章保护",
                "带 GB/T 38540 电子印章的文档不允许改原文（直接返回 `POLICY_DENIED`），默认增量保存批注",
                "`OFD.xml`、`Document.xml`、`Pages/**`、`Signs/**` 的 SHA-256 `100%` 不变",
              ],
            ],
          },
          {
            type: "demo-card",
            title: "体验 DOCX 编辑器与新版界面",
            desc: "看看细边框（0.5px）Ribbon、水平标尺、四类选区和修订批注的实际效果。",
            to: "/docx-editor",
            accent: "docx",
            cta: "打开 DOCX 编辑器",
          },
        ],
      },
    ],
  },

  // =========================================================================
  // 3. agent-tool-schema
  // =========================================================================
  {
    slug: "agent-tool-schema",
    group: "API 参考",
    title: "Agent Tool Schema 参考",
    enTitle: "Agent Tool Schema Reference",
    description:
      "全部 42 个 JSON-RPC 方法、27 个内置 MCP 工具、91 个格式会话工具、DSL 和 20 个错误码。",
    accent: "neutral",
    badge: "42 RPC · 91 TOOLS",
    packages: ["@arcships/office-agent", "@arcships/office-interaction"],
    demoRoute: "/agent-workspace",
    sections: [
      {
        id: "schema-export",
        title: "导出的 JSON Schema 与 MCP 说明",
        blocks: [
          {
            type: "p",
            text: "`@arcships/office-agent` 有 3 个导入路径（`.`、`./protocol`、`./transports`），共提供 42 个 JSON-RPC 2.0 方法、27 个内置 MCP `office_*` 工具，以及五种格式一共 91 个会话工具（DOCX 23、XLSX 21、PPTX 22、OFD 10、PDF 15）。导出的 JSON Schema 文件在 `benchmarks/schemas/office-agent-tools.schema.json`。",
          },
          {
            type: "code",
            lang: "bash",
            title: "重新生成并检查 Schema 是否同步",
            code: `# 从构建后的 dist 包生成 JSON Schema 文件
node benchmarks/scripts/export-agent-tool-schema.mjs

# 检查是否和代码完全一致（不一致时返回 exit 1）
node benchmarks/scripts/export-agent-tool-schema.mjs --check`,
          },
          {
            type: "callout",
            variant: "info",
            title: "MCP 协议版本与资源 URI",
            text: "MCP 处理器实现的是 `2025-03-26` 版本，暴露了 3 类会话资源 URI：`office://sessions/{id}/summary`、`office://sessions/{id}/state` 和 `office://sessions/{id}/tools`。调用 `createMcpHandler(bridge, { serverName, serverVersion, includeBuiltInTools })` 可以自定义服务名、版本和要不要暴露内置工具。",
          },
        ],
      },
      {
        id: "rpc-methods",
        title: "全部 42 个 JSON-RPC 2.0 方法（含 27 个内置 MCP 工具）",
        blocks: [
          {
            type: "p",
            text: "传了 `createMcpHandler(bridge, { includeBuiltInTools: true })` 后，下面标出 `office_*` 的 27 个方法（斜杠换成下划线）会自动出现在 MCP `tools/list` 里。",
          },
          {
            type: "table",
            headers: ["分类", "方法名", "MCP 内置工具", "作用"],
            rows: [
              ["会话与状态", "`office/listSessions`", "—", "列出所有已打开和挂接的会话"],
              ["会话与状态", "`office/openSession`", "—", "按文件内容自动识别并打开内存会话"],
              ["会话与状态", "`office/closeSession`", "—", "关闭并释放指定会话"],
              ["会话与状态", "`office/getState`", "—", "查看当前版本号、待审阅修改建议和能力摘要"],
              ["会话与状态", "`office/listTools`", "—", "列出指定会话或全部会话的工具"],
              ["事务与审阅", "`office/callTool`", "—", "调用单个格式会话工具"],
              ["事务与审阅", "`office/applyTransaction`", "—", "带 `expectedRevision` 版本检查的事务执行（防并发覆盖）"],
              ["事务与审阅", "`office/acceptProposal`", "—", "接受单条修改建议"],
              ["事务与审阅", "`office/rejectProposal`", "—", "拒绝并撤回单条修改建议"],
              ["事务与审阅", "`office/acceptAllProposals`", "—", "批量接受某个批次或全部修改建议"],
              ["事务与审阅", "`office/rejectAllProposals`", "—", "批量拒绝并撤回全部修改建议"],
              ["历史与导出", "`office/undo`", "—", "撤销上一步人工或 Agent 操作"],
              ["历史与导出", "`office/redo`", "—", "重做已撤销的操作"],
              ["历史与导出", "`office/exportBytes`", "—", "导出文档字节（没改的部分原样保留）"],
              ["历史与导出", "`office/exportOfdAsPdf`", "—", "把 OFD 转成标准 PDF 字节并导出"],
              ["Pillar 1 创建与导出", "`office/createDocument`", "`office_createDocument`", "从 Markdown/JSON/大纲创建新文档"],
              ["Pillar 1 创建与导出", "`office/mergeTemplate`", "`office_mergeTemplate`", "跨格式替换 `{{key}}` 并展开重复行"],
              ["Pillar 1 创建与导出", "`office/extractContent`", "`office_extractContent`", "结构化提取文本、表格和媒体占位信息"],
              ["Pillar 2 L1 查询", "`office/query`", "`office_query`", "按选择器或对象编号查列表"],
              ["Pillar 2 L1 查询", "`office/get`", "`office_get`", "读取单个对象的结构和属性"],
              ["Pillar 3 L2 动词", "`office/mutate`", "`office_mutate`", "通用 `add/set/remove/move/swap/findReplace`"],
              ["Pillar 3 L2 动词", "`office/batch`", "`office_batch`", "批处理操作，`atomic: true` 时失败自动回滚"],
              ["Pillar 4 底层 XML", "`office/rawListParts`", "`office_rawListParts`", "列出压缩包内所有 ZIP/XML 文件路径"],
              ["Pillar 4 底层 XML", "`office/rawGet`", "`office_rawGet`", "读取指定底层文件内容（拦截路径穿越）"],
              ["Pillar 4 底层 XML", "`office/rawSet`", "`office_rawSet`", "检查 XML 合法后直接写回底层文件"],
              ["Pillar 5 自检查询", "`office/validate`", "`office_validate`", "检查 F01–F10 结构、公式、版面和资源问题"],
              ["Pillar 5 自检查询", "`office/capturePreview`", "`office_capturePreview`", "输出 PNG、双坐标、`[#k]` 标注和局部裁剪图"],
              ["Pillar 5 自检查询", "`office/describe`", "`office_describe`", "返回精简 JSON Schema 和操作说明"],
              ["Pillar 5 自检查询", "`office/getCapabilities`", "`office_getCapabilities`", "返回编号规则、媒体/脚本清单和保留提示"],
              ["音视频与多模态", "`office/listMedia`", "`office_listMedia`", "列出文档里的音视频、图片和字幕"],
              ["音视频与多模态", "`office/inspectMedia`", "`office_inspectMedia`", "查看单个媒体的元数据和播放设置"],
              ["音视频与多模态", "`office/extractMedia`", "`office_extractMedia`", "原样导出媒体字节或 base64"],
              ["音视频与多模态", "`office/replaceMedia`", "`office_replaceMedia`", "原地替换媒体文件并保留时间轴"],
              ["音视频与多模态", "`office/updateMediaPlayback`", "`office_updateMediaPlayback`", "修改裁剪、淡入淡出、循环和字幕设置"],
              ["音视频与多模态", "`office/sampleMedia`", "`office_sampleMedia`", "读取 WebVTT 字幕、关键帧或 ASR 结果"],
              ["音视频与多模态", "`office/readMedia`", "`office_readMedia`", "单独返回原生 `image`/`audio` 块"],
              ["时间轴", "`office/inspectTimeline`", "`office_inspectTimeline`", "读取幻灯片 `<p:timing>` 动画时间轴"],
              ["时间轴", "`office/updateTimeline`", "`office_updateTimeline`", "修改动画时长、延迟和触发器"],
              ["脚本管理", "`office/listScripts`", "`office_listScripts`", "列出四类（A/B/C/D）嵌入式脚本和宏"],
              ["脚本管理", "`office/readScript`", "`office_readScript`", "纯 TS 只读提取脚本或 `vbaProject.bin` 源码"],
              ["脚本管理", "`office/stripScripts`", "`office_stripScripts`", "按需移除 `vba` / `pdf_js` / `all_executable`"],
              ["脚本管理", "`office/runBatchScript`", "`office_runBatchScript`", "运行 Class D 白名单批量 DSL（无 `eval`）"],
            ],
          },
        ],
      },
      {
        id: "handles-dual-coords-multimodal",
        title: "对象定位编号、坐标与图片/音频返回方式",
        blocks: [
          {
            type: "table",
            headers: ["格式", "`CanonicalHandle` 示例", "含义与原生单位（`nativeBox.unit`）"],
            rows: [
              ["DOCX 顶层节点", "`docx:n3`", "`<w:body>` 直接子节点，从 0 开始（`twips`）"],
              ["DOCX 单元格段落", "`docx:t0:r1:c2:p0`", "表 0 / 行 1 / 列 2 / 段 0（`twips`）"],
              ["XLSX / XLSM", "`xlsx:Summary!B2:B5`", "工作表名 + A1 区域（`emu` / 单元格）"],
              ["PPTX 元素/媒体", "`pptx:s0:el3` / `pptx:s0:media:m1`", "第 0 页元素或媒体资源（`emu`）"],
              ["OFD 页面对象", "`ofd:p0:obj3`", "第 0 页对象 ID 3（`mm`）"],
              ["PDF 批注/控件", "`pdf:p0:annot2`", "第 0 页 `/Annots` 第 2 项（`pt`）"],
            ],
          },
          {
            type: "ul",
            items: [
              "**多套坐标（`DualCoordinates`）**：同时返回 `pxBox`（画布像素）、`normBox`（`[0, 1]`）和 `nativeBox`（`emu | mm | pt | twips`），换缩放比例或 DPI 也不容易对错位。",
              "**单独返回图片和音频**：文本 JSON 里超过 `4096` 字符的 base64 会自动去掉（`maxInlineTextBase64Chars: 4096`），大图片和大音频单独用原生块返回。",
              "**三家模型的结果格式**：`toOpenAIToolResult`（`image_url` / `input_audio`）、`toAnthropicToolResult`（base64 `image`）、`toGeminiToolResult`（`inlineData`）。",
            ],
          },
        ],
      },
      {
        id: "docx-tools",
        title: "DOCX 会话工具（23 个）",
        blocks: [
          {
            type: "table",
            headers: ["工具名", "读写", "参数（*必填）", "说明"],
            rows: [
              ["`read_document_outline`", "R", "`includeTables`, `includeComments`, `includeFormFields`, `includeTrackedChanges`", "返回标题、段落摘要、表格、批注、表单域和修订大纲"],
              ["`read_paragraphs`", "R", "`nodeIndexes`, `startIndex`, `count`, `sourceId`, `locator`, `includeRuns`, `includeStyles`, `includeTrackedChanges`, `includeComments`", "读取指定段落或范围的文本、样式、run、修订和批注"],
              ["`read_table`", "R", "`tableIndex`, `nodeIndex`, `sourceId`, `locator`, `startRow`, `maxRows`, `includeCellStyles`", "按索引、`sourceId` 或 locator 读取表格行列和样式"],
              ["`replace_paragraph_text`", "W", "`nodeIndex`, `paragraphIndex`, `sourceId`, `locator`, `text`, `replacement`, `searchText`, `find`, `matchAll`, `mode`", "替换段落全文或子串；`review` 模式输出 `w:del/w:ins`"],
              ["`insert_paragraph`", "W", "`text*`, `index`, `afterNodeIndex`, `beforeNodeIndex`, `afterParagraphIndex`, `beforeParagraphIndex`, `headingLevel`, `styleId`, `align`, `bold`, `italic`, `mode`", "在正文指定位置插入段落；`review` 模式标为 `w:ins`"],
              ["`delete_paragraph`", "W", "`nodeIndex`, `paragraphIndex`, `sourceId`, `locator`, `mode`", "删除顶层段落；`review` 模式标记 `w:del`"],
              ["`format_text_range`", "W", "`nodeIndex`, `paragraphIndex`, `sourceId`, `locator`, `start`, `end`, `startOffset`, `endOffset`, `bold`, `italic`, `underline`, `strike`, `color`, `highlight`, `fontFamily`, `fontSizePt`, `link`, `align`, `headingLevel`, `mode`", "设置字符范围的字体、颜色、高亮、链接和对齐"],
              ["`edit_table_cells`", "W", "`tableIndex`, `nodeIndex`, `sourceId`, `locator`, `cells*`, `mode`", "批量修改单元格文字；`review` 模式输出修订"],
              ["`insert_table_row`", "W", "`tableIndex`, `nodeIndex`, `sourceId`, `locator`, `rowIndex`, `position`, `values`, `mode`", "往正文表格插入新行，可选同时填初始文字"],
              ["`add_comment`", "W", "`nodeIndex`, `paragraphIndex`, `tableIndex`, `rowIndex`, `cellIndex`, `sourceId`, `locator`, `start`, `end`, `text*`, `author`, `initials`, `date`, `parentId`", "在段落或单元格范围加批注，传 `parentId` 就是回复"],
              ["`set_form_field`", "W", "`nodeIndex`, `paragraphIndex`, `tableIndex`, `rowIndex`, `cellIndex`, `childIndex`, `fieldTag`, `fieldName`, `fieldTitle`, `fieldId`, `sourceId`, `locator`, `value`, `checked`, `mode`", "更新文本/日期/下拉/复选框表单域的值或勾选状态"],
              ["`merge_template`", "W", "`data*`, `includeHeadersFooters`, `removeEmptyRows`, `missingPolicy`, `mode`", "替换跨 run 的 `{{key}}` 并展开 `{{#items}}` 重复行，没改的部分原样保留"],
              ["`set_page_setup`", "W", "`sectionIndex`, `marginTopTwips`, `marginBottomTwips`, `marginLeftTwips`, `marginRightTwips`, `headerTwips`, `footerTwips`, `gutterTwips`, `pageWidthTwips`, `pageHeightTwips`, `orientation`, `mode`", "修改指定节的页边距、纸张尺寸（twips）和方向"],
              ["`set_header_footer`", "W", "`slot*`, `variant`, `text*`, `sectionIndex`, `mode`", "新建或修改节的页眉/页脚（default/first/even）"],
              ["`insert_section_break`", "W", "`afterNodeIndex*`, `breakType`, `mode`", "在指定顶层段落后面插入分节符"],
              ["`reply_comment`", "W", "`parentId*`, `text*`, `author`, `initials`, `date`", "回复指定 `parentId` 的批注"],
              ["`resolve_comment`", "W", "`commentId*`, `resolved`", "把批注标为已解决或重新打开"],
              ["`delete_comment`", "W", "`commentId*`", "删除批注（及根批注下的回复）和锚点"],
              ["`search_replace`", "W", "`find*`, `replacement*`, `matchCase`, `wholeWord`, `maxReplacements`, `mode`", "在正文和表格里查找替换，尽量保留原来的 run 格式"],
              ["`set_paragraph_style`", "W", "`nodeIndex`, `paragraphIndex`, `sourceId`, `locator`, `headingLevel`, `styleId`, `align`, `spaceBeforePt`, `spaceAfterPt`, `lineSpacing`, `mode`", "修改标题级别、`styleId`、对齐、段前段后和行距"],
              ["`insert_table`", "W", "`rows*`, `index`, `afterNodeIndex`, `beforeNodeIndex`, `headerRow`, `columnWidthsTwips`, `mode`", "在正文指定位置插入新表格"],
              ["`delete_table_row`", "W", "`tableIndex`, `nodeIndex`, `sourceId`, `locator`, `rowIndex*`, `mode`", "删除正文表格里的指定行"],
              ["`move_node`", "W", "`fromIndex*`, `toIndex*`, `mode`", "调整顶层正文节点（段落或表格）顺序"],
            ],
          },
        ],
      },
      {
        id: "xlsx-tools",
        title: "XLSX 会话工具（21 个）",
        blocks: [
          {
            type: "table",
            headers: ["工具名", "读写", "参数（*必填）", "说明"],
            rows: [
              ["`read_workbook_summary`", "R", "`includeCharts`, `includeTables`, `includeNamedRanges`", "返回工作表清单、使用范围、图表、表格、命名区域和透视表摘要"],
              ["`read_range`", "R", "`sheet`, `sheetIndex`, `range*`, `includeFormulas`, `includeNumberFormats`, `maxCells`", "读取区域的值、公式、显示文本和数字格式"],
              ["`write_cells`", "W", "`sheet`, `sheetIndex`, `cells`, `range`, `values`", "写入单个/批量单元格或二维数组，并立刻重算相关公式"],
              ["`format_range`", "W", "`sheet`, `sheetIndex`, `range*`, `bold`, `italic`, `underline`, `strikethrough`, `fontName`, `fontSize`, `fontColor`, `fillColor`, `borderColor`, `borderStyle`, `borderPreset`, `horizontalAlign`, `verticalAlign`, `wrapText`, `numberFormat`", "设置字体、底色、边框、对齐、换行和数字格式"],
              ["`apply_conditional_heatmap`", "W", "`sheet`, `sheetIndex`, `range*`, `kind`, `colors`, `iconSet`, `showValue`, `reverse`, `thresholds`", "添加色阶热力图、数据条或图标集条件格式"],
              ["`insert_or_update_chart`", "W", "`sheet`, `sheetIndex`, `chartId`, `range`, `family`, `chartType`, `title`, `hasHeaderRow`, `hasHeaderColumn`, `bounds`", "插入新图表，或修改已有图表的类型（含 chartEx）、标题和位置大小"],
              ["`create_table`", "W", "`sheet`, `sheetIndex`, `range*`, `name`, `hasHeaders`, `styleName`", "在区域上创建结构化 Excel 表格（ListObject）"],
              ["`set_data_validation`", "W", "`sheet`, `sheetIndex`, `range*`, `validationType*`, `listSource`, `operator`, `value1`, `value2`, `allowBlank`, `showDropdown`, `inputMessage`, `errorMessage`", "添加或清除数据验证规则（下拉列表、数值范围等）"],
              ["`set_freeze_panes`", "W", "`sheet`, `sheetIndex`, `row`, `col`", "设置或取消冻结行列"],
              ["`add_comment`", "W", "`sheet`, `sheetIndex`, `cell*`, `text*`, `author`", "添加、修改或删除单元格批注"],
              ["`set_cell_image`", "W", "`sheet`, `sheetIndex`, `cell*`, `imageId`, `dataUrl*`, `mimeType`, `mode`, `description`", "插入或替换 WPS `DISPIMG` 单元格嵌入图片"],
              ["`manage_sheets`", "W", "`op*`, `name`, `newName`, `sheetIndex`, `toIndex`, `visibility`", "新建、删除、重命名、移动或隐藏工作表"],
              ["`insert_delete_rows_cols`", "W", "`sheet`, `sheetIndex`, `axis*`, `op*`, `index*`, `count`", "插删行列，并自动调整对象位置和跨表公式引用"],
              ["`merge_cells`", "W", "`sheet`, `sheetIndex`, `range*`, `unmerge`", "合并或取消合并矩形区域"],
              ["`set_named_range`", "W", "`name*`, `ref`, `remove`, `localSheetId`", "创建、修改或删除工作簿/工作表级命名区域"],
              ["`manage_pivot_table`", "W", "`op*`, `sheet`, `sheetIndex`, `sourceRange`, `destCell`, `name`", "列出、全部刷新、创建或删除数据透视表"],
              ["`set_hyperlink`", "W", "`sheet`, `sheetIndex`, `cell*`, `target*`, `tooltip`", "给单元格设置外部链接或表内 `#Sheet!A1` 跳转"],
              ["`set_auto_filter`", "W", "`sheet`, `sheetIndex`, `range`, `clear`", "开启或清除工作表筛选（AutoFilter）"],
              ["`set_column_row_size`", "W", "`sheet`, `sheetIndex`, `axis*`, `index*`, `size`, `hidden`", "设置行高（pt）、列宽（字符）或是否隐藏"],
              ["`set_sheet_protection`", "W", "`sheet`, `sheetIndex`, `protected*`, `password`, `allowSelectLockedCells`, `allowSelectUnlockedCells`", "开启或关闭工作表保护（可选密码和选择规则）"],
              ["`set_page_setup`", "W", "`sheet`, `sheetIndex`, `orientation`, `paperSize`, `fitToPage`, `fitToWidth`, `fitToHeight`, `scale`, `pageMargins`, `printAreas`", "设置打印方向、纸张、缩放到页宽、页边距和打印区域"],
            ],
          },
        ],
      },
      {
        id: "pptx-tools",
        title: "PPTX 会话工具（22 个）",
        blocks: [
          {
            type: "table",
            headers: ["工具名", "读写", "参数（*必填）", "说明"],
            rows: [
              ["`read_deck_outline`", "R", "—", "读取所有幻灯片的尺寸和元素摘要"],
              ["`read_slide`", "R", "`slideId`, `slideIndex`", "读取单页幻灯片的全部元素详情"],
              ["`audit_layout`", "R", "`slideId`", "检查溢出、重叠、越界、字号过小和空标题"],
              ["`add_slide`", "W", "`index`, `backgroundColor`, `speakerNotes`", "在指定位置插入空白页（默认加到最后）"],
              ["`delete_slide`", "W", "`slideId*`", "按 `slideId` 删除幻灯片"],
              ["`reorder_slides`", "W", "`fromIndex*`, `toIndex*`", "把幻灯片从 `fromIndex` 移到 `toIndex`"],
              ["`add_textbox`", "W", "`slideId`, `slideIndex`, `text*`, `box`, `x`, `y`, `cx`, `cy`, `width`, `height`, `fontSize`, `color`, `bold`, `align`, `role`", "添加文本框（支持 `box` 或直接传坐标）"],
              ["`add_shape`", "W", "`slideId`, `slideIndex`, `preset`, `text`, `box`, `x`, `y`, `cx`, `cy`, `width`, `height`, `style`, `role`", "添加预设形状或连接线"],
              ["`add_table`", "W", "`slideId`, `slideIndex`, `box`, `x`, `y`, `cx`, `cy`, `width`, `height`, `rows*`, `headerRow`", "往幻灯片里加表格"],
              ["`update_element_text`", "W", "`elementId`, `shapeId`, `slideId`, `slideIndex`, `text*`", "修改文本框或形状里的文字"],
              ["`update_element_geometry`", "W", "`elementId`, `shapeId`, `slideId`, `slideIndex`, `box`, `x`, `y`, `cx`, `cy`, `width`, `height`, `rotation`", "修改元素位置、大小或旋转角度"],
              ["`update_element_style`", "W", "`elementId`, `shapeId`, `slideId`, `slideIndex`, `style*`", "修改填充、描边、字体或对齐样式"],
              ["`update_table_cell`", "W", "`elementId`, `shapeId`, `slideId`, `slideIndex`, `row*`, `col*`, `text`, `cell`", "修改表格里单个单元格的文字或样式"],
              ["`update_chart_data`", "W", "`elementId*`, `data*`", "修改图表的分类、系列、标题或图表类型"],
              ["`delete_element`", "W", "`elementId*`", "删除指定元素"],
              ["`run_layout_script`", "W", "`slideId*`, `script*`", "在单页执行无 `eval` 的安全布局脚本"],
              ["`land_generated_pages`", "W", "`pages*`, `insertIndex`", "按结构化页面数据批量生成一页或多页幻灯片"],
              ["`update_speaker_notes`", "W", "`slideId`, `slideIndex`, `text`, `notes`", "修改或添加演讲者备注，不动幻灯片本身 XML"],
              ["`add_image`", "W", "`slideId`, `slideIndex`, `dataUrl`, `base64`, `mimeType`, `box`, `x`, `y`, `cx`, `cy`, `width`, `height`, `altText`", "按 EMU 坐标插入图片（dataUrl 或 base64）"],
              ["`duplicate_slide`", "W", "`slideId`, `slideIndex`, `insertAtIndex`, `insertIndex`", "复制幻灯片并插到指定位置"],
              ["`merge_template`", "W", "`data*`", "跨 run 替换形状、表格和备注里的 `{{key}}`，没改的页原样保留"],
              ["`search_replace_deck`", "W", "`find*`, `replacement*`, `matchCase`, `slideIndex`, `slideId`", "全稿或单页跨 run 查找替换文字"],
            ],
          },
        ],
      },
      {
        id: "ofd-tools",
        title: "OFD 会话工具（10 个）",
        blocks: [
          {
            type: "table",
            headers: ["工具名", "读写", "参数（*必填）", "说明"],
            rows: [
              ["`read_ofd_outline_and_tags`", "R", "—", "读取大纲、自定义 XML 标签（如发票字段）、附件和印章信息"],
              ["`read_ofd_page_text`", "R", "`pageIndex*`", "读取指定页的文本行，以及 TextObject 的 ID 和边界"],
              ["`verify_ofd_seals`", "R", "—", "检查并验证所有电子印章的数量、状态和签章页引用"],
              ["`highlight_ofd_region`", "W", "`pageIndex*`, `x`, `y`, `width`, `height`, `rectMm`, `color`, `remark`", "在指定毫米区域加高亮批注（不破坏已签章页）"],
              ["`add_ofd_comment`", "W", "`pageIndex*`, `x`, `y`, `width`, `height`, `rectMm`, `remark`, `content`, `creator`", "添加批注说明（不破坏已签章页）"],
              ["`insert_ofd_freetext`", "W", "`pageIndex*`, `x`, `y`, `width`, `height`, `rectMm`, `text*`, `color`", "插入自由文本框批注"],
              ["`place_ofd_stamp`", "W", "`pageIndex*`, `x`, `y`, `width`, `height`, `rectMm`, `dataUrl*`, `remark`", "添加图片形式的印章批注（data URL）"],
              ["`redact_ofd_region`", "W", "`pageIndex*`, `x`, `y`, `width`, `height`, `rectMm`, `remark`", "标出黑色脱敏区；已签章文档会返回 `POLICY_DENIED`"],
              ["`replace_ofd_text_object`", "W", "`pageIndex*`, `objectId`, `textObjectId`, `newText`, `find`, `replacement`", "按 ID 或查找替换修改 TextObject；已签章文档会拦截并返回 `POLICY_DENIED`"],
              ["`merge_ofd_template`", "W", "`data*`", "替换未签章 TextObject 里的 `{{key}}`，保持 `OFD.xml`/`PublicRes.xml` 的 SHA-256 不变"],
            ],
          },
        ],
      },
      {
        id: "pdf-tools",
        title: "PDF 会话工具（15 个）",
        blocks: [
          {
            type: "table",
            headers: ["工具名", "读写", "参数（*必填）", "说明"],
            rows: [
              ["`read_pdf_outline`", "R", "—", "读取书签和大纲树"],
              ["`read_page_text`", "R", "`pageIndex*`", "提取单页（从 0 开始）带坐标的文字"],
              ["`list_annotations`", "R", "`pageIndex`", "列出单页或全稿的非表单批注"],
              ["`list_form_fields`", "R", "`pageIndex`", "列出单页或全稿的 AcroForm 表单域"],
              ["`highlight_text_range`", "W", "`pageIndex*`, `charIndex`, `charCount`, `rects`, `color`, `contents`, `opacity`", "高亮指定字符范围或矩形区域"],
              ["`add_review_comment`", "W", "`pageIndex*`, `x`, `y`, `rect`, `contents`, `content`, `color`", "在坐标点或矩形放审阅便签"],
              ["`insert_free_text`", "W", "`pageIndex*`, `rect*`, `contents*`, `fontSize`, `fontColor`, `backgroundColor`", "插入可见的 FreeText 文本框批注"],
              ["`add_shape_annotation`", "W", "`pageIndex*`, `shape*`, `rect`, `start`, `end`, `strokeColor`, `fillColor`, `strokeWidth`, `contents`", "画矩形、圆、直线或箭头批注"],
              ["`fill_form_fields`", "W", "`fields*`", "按字段名或批注 ID 填 AcroForm 表单"],
              ["`mark_redaction`", "W", "`pageIndex*`, `rect`, `rects`, `charIndex`, `charCount`, `overlayText`, `content`, `contents`, `color`", "标记待脱敏的文字或区域（应用前可撤回）"],
              ["`apply_redactions`", "W", "`pageIndex`", "正式应用脱敏，彻底删掉底层文字内容"],
              ["`read_page_labels`", "R", "—", "读取 `/PageLabels` 显示页码标签"],
              ["`check_pdf_signatures`", "R", "—", "检查数字签名（`/ByteRange`）和签名域"],
              ["`list_links`", "R", "`pageIndex`", "读取外部 URI、内部跳转链接和书签链接"],
              ["`extract_pages`", "R", "`pageIndexes*`", "按页码（从 0 开始）提取子集并导出为独立 PDF 字节和 base64"],
            ],
          },
        ],
      },
      {
        id: "batch-dsl-script-governance",
        title: "Batch DSL v2.0 与四类脚本管理",
        blocks: [
          {
            type: "code",
            lang: "json",
            title: "office/runBatchScript v2.0 DSL 示例",
            code: `{
  "version": "2.0",
  "budget": { "maxSteps": 10, "maxMs": 3000 },
  "mode": "review",
  "steps": [
    { "id": "s1", "op": "listScripts" },
    { "id": "s2", "op": "listMedia" },
    { "id": "s3", "op": "inspectTimeline", "slideIndex": 0 },
    { "id": "s4", "op": "getCapabilities" }
  ]
}`,
          },
          {
            type: "p",
            text: "允许的操作（`BATCH_DSL_ALLOWED_OPS`）一共 15 个：`listScripts`、`readScript`、`listMedia`、`inspectMedia`、`extractMedia`、`replaceMedia`、`updateMediaPlayback`、`sampleMedia`、`inspectTimeline`、`updateTimeline`、`query`、`get`、`mutate`、`stripScripts`、`getCapabilities`。禁止出现 `eval`、`js`、`code`、`javascript`、`function`、`__proto__`、`constructor`、`prototype` 这些键（发现会报 `-32014 ZERO_EVAL_VIOLATION`）；步数或时间超了会报 `-32015 BATCH_BUDGET_EXCEEDED` 并自动回滚。",
          },
          {
            type: "table",
            headers: ["脚本类别", "包含内容", "默认处理方式"],
            rows: [
              ["Class A", "Excel 公式、Power Query M、PPTX `<p:timing>`、DOCX 域代码", "列出检查并按白名单读写，不用 `eval`"],
              ["Class B", "PDF AcroForm JavaScript（`/JS`、`/AA`）", "只读检查，需要时调用 `stripScripts({ kind: \"pdf_js\" })` 移除"],
              ["Class C", "`.xlsm`/`.docm`/`.pptm` `vbaProject.bin`、ActiveX、OLE", "默认原样保留；用纯 TS 只读提取源码（支持 `ms-ovba` 和 `plaintext-stub`）"],
              ["Class D", "`office/runBatchScript` v2.0 批量 DSL", "白名单限制 + `maxSteps` / `maxMs` 超限拦截 + `review` 模式 + 失败自动回滚"],
            ],
          },
        ],
      },
      {
        id: "error-codes",
        title: "全部 20 个唯一错误码",
        blocks: [
          {
            type: "p",
            text: "合并 `JSON_RPC_ERROR_CODES`（5 个）和 `OFFICE_AGENT_RPC_ERROR_CODES`（16 个），其中 `INVALID_PARAMS` 共用 `-32602`，合计 **20 个唯一错误码**：",
          },
          {
            type: "table",
            headers: ["错误码", "常量名", "来源", "说明"],
            rows: [
              ["`-32700`", "`PARSE_ERROR`", "JSON-RPC", "JSON 解析失败"],
              ["`-32600`", "`INVALID_REQUEST`", "JSON-RPC", "不是合法的 JSON-RPC 2.0 请求"],
              ["`-32601`", "`METHOD_NOT_FOUND`", "JSON-RPC", "没有这个 RPC 方法"],
              ["`-32602`", "`INVALID_PARAMS`", "共用", "缺少参数、类型不对或版本不匹配"],
              ["`-32603`", "`INTERNAL_ERROR`", "JSON-RPC", "未捕获的内部错误"],
              ["`-32001`", "`REVISION_CONFLICT`", "Office Agent", "防并发覆盖冲突（`expectedRevision` 和当前版本不一致）"],
              ["`-32002`", "`SESSION_NOT_FOUND`", "Office Agent", "找不到这个 `sessionId`"],
              ["`-32003`", "`SESSION_DISPOSED`", "Office Agent", "会话已经关闭释放了"],
              ["`-32004`", "`POLICY_DENIED`", "Office Agent", "被权限规则拦截（只读、OFD 已签章、路径穿越等）"],
              ["`-32005`", "`FORMAT_UNSUPPORTED`", "Office Agent", "当前格式不支持这个操作"],
              ["`-32006`", "`TOOL_FAILED`", "Office Agent", "会话工具执行失败"],
              ["`-32007`", "`ABORTED`", "Office Agent", "调用被 `AbortSignal` 取消"],
              ["`-32008`", "`UNAUTHORIZED`", "Office Agent", "缺少鉴权 token 或来源不在白名单里"],
              ["`-32009`", "`SESSION_LIMIT_EXCEEDED`", "Office Agent", "超出 Runtime 的 `maxSessions` 数量上限"],
              ["`-32010`", "`VALIDATION_FAILED`", "Office Agent", "XML 不合法或结构校验失败"],
              ["`-32011`", "`MEDIA_NOT_FOUND`", "Office Agent", "找不到对应的媒体文件或编号"],
              ["`-32012`", "`MEDIA_TOO_LARGE`", "Office Agent", "媒体大小超过 `maxBytes` 上限"],
              ["`-32013`", "`SCRIPT_NOT_FOUND`", "Office Agent", "找不到对应的脚本或 `vbaProject.bin`"],
              ["`-32014`", "`ZERO_EVAL_VIOLATION`", "Office Agent", "检测到禁用字段或不在白名单里的 DSL 操作"],
              ["`-32015`", "`BATCH_BUDGET_EXCEEDED`", "Office Agent", "批量 DSL 超出 `maxSteps` 或 `maxMs` 限制"],
            ],
          },
          {
            type: "demo-card",
            title: "Agent 工作台演示",
            desc: "现场调用五种格式的会话工具、审阅修改建议 diff，并查看事件和通信记录。",
            to: "/agent-workspace",
            accent: "neutral",
            cta: "打开 Agent 工作台",
            badge: "42 RPC",
          },
        ],
      },
    ],
  },
]

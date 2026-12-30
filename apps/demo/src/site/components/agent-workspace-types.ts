import type { OfficeEditProposal, OfficeFormat } from "@arcships/office-interaction"

export type BridgeSchemaFormat = "native" | "openai" | "anthropic" | "gemini" | "mcp"

export type BridgeRpcPresetId =
  | "sessions"
  | "mcp"
  | "createDocument"
  | "query"
  | "mutate"
  | "mergeTemplate"
  | "extractContent"
  | "validate"
  | "capturePreview"
  | "describe"
  | "rawListParts"
  | "rawGet"

export interface BridgeSessionView {
  id: string
  format: string
  label: string
  attached: boolean
}

export interface LiveDocumentReference {
  format: OfficeFormat
  anchorLabel: string
  snippet?: string
  isExplicitSelection: boolean
  docx?:
    | { kind: "paragraph"; nodeIndex: number; text: string }
    | { kind: "table-cell"; tableIndex: number; rowIndex: number; cellIndex: number; text: string }
  xlsx?: {
    sheetName: string
    sheetIndex: number
    rangeA1: string
    startCellA1: string
    startRow: number
    startCol: number
    endRow: number
    endCol: number
    cellValue: string
  }
  pptx?: {
    slideIndex: number
    slideId: string
    elementId?: string
    elementLabel?: string
  }
  pdf?: {
    pageIndex: number
    pageNumber: number
    selectedText?: string
  }
  ofd?: {
    pageIndex: number
    pageNumber: number
    selectedText?: string
  }
}

export interface WorkspaceSceneAction {
  id: string
  label: string
  icon: string
  tool: string
  description: string
  readOnly?: boolean
  args: Record<string, unknown>
}

export interface WorkspaceToast {
  id: number
  tone: "neutral" | "success" | "error"
  title: string
  detail?: string
}

export function colIndexToLetters(col: number): string {
  let n = Math.max(0, Math.floor(col))
  let letters = ""
  while (n >= 0) {
    letters = String.fromCharCode((n % 26) + 65) + letters
    n = Math.floor(n / 26) - 1
  }
  return letters
}

export function cellToA1(row: number, col: number): string {
  const safeRow = Math.max(0, Math.floor(row)) + 1
  return `${colIndexToLetters(col)}${safeRow}`
}

export function parseA1Cell(ref: string): { row: number; col: number } | null {
  const trimmed = ref.trim().replace(/^.*!/, "").replace(/\$/g, "")
  const match = /^([A-Za-z]+)(\d+)$/.exec(trimmed)
  if (!match) return null
  const colStr = match[1].toUpperCase()
  let col = 0
  for (let i = 0; i < colStr.length; i += 1) {
    col = col * 26 + (colStr.charCodeAt(i) - 64)
  }
  const row = Number.parseInt(match[2], 10) - 1
  if (!Number.isFinite(row) || row < 0 || col - 1 < 0) return null
  return { row, col: col - 1 }
}

export function truncateSnippet(text: string | undefined, maxLen = 36): string | undefined {
  if (!text) return undefined
  const normalized = text.replace(/\s+/g, " ").trim()
  if (!normalized) return undefined
  if (normalized.length <= maxLen) return normalized
  return `${normalized.slice(0, maxLen - 1)}…`
}

const TOOL_SUMMARY_LABELS: Record<string, { zh: string; en: string }> = {
  replace_paragraph_text: { zh: "润色段落文本", en: "Refine paragraph text" },
  format_text_range: { zh: "调整文本样式", en: "Update text formatting" },
  add_comment: { zh: "添加审阅批注", en: "Add review note" },
  insert_paragraph: { zh: "插入跟进段落", en: "Insert follow-up paragraph" },
  delete_paragraph: { zh: "删除段落", en: "Delete paragraph" },
  write_cells: { zh: "更新单元格与公式", en: "Update cells & formula" },
  format_range: { zh: "强调单元格选区", en: "Emphasize cell range" },
  set_freeze_panes: { zh: "冻结表头窗格", en: "Freeze header panes" },
  add_slide: { zh: "新增总结幻灯片", en: "Add summary slide" },
  add_textbox: { zh: "添加要点文本框", en: "Add key takeaway box" },
  add_shape: { zh: "添加图形元素", en: "Add shape element" },
  add_table: { zh: "插入表格", en: "Insert table" },
  land_generated_pages: { zh: "生成演示页面", en: "Generate slide pages" },
  run_layout_script: { zh: "调整幻灯片布局", en: "Refine slide layout" },
  add_review_comment: { zh: "添加审阅注记", en: "Add review note" },
  insert_free_text: { zh: "插入审批注记", en: "Insert approval note" },
  mark_redaction: { zh: "标记脱敏区域", en: "Mark redaction area" },
  highlight_ofd_region: { zh: "高亮标注区域", en: "Highlight region" },
  add_ofd_comment: { zh: "添加审阅批注", en: "Add review note" },
}

export function humanizeProposalSummary(
  proposal: OfficeEditProposal,
  isZh: boolean,
): string {
  const raw = (proposal.summary ?? "").trim()
  if (!raw) {
    return isZh ? "待审阅的文档修改" : "Pending document change"
  }
  const stripped = raw.replace(/^Workspace:\s*/i, "").trim()
  const mapped = TOOL_SUMMARY_LABELS[stripped]
  if (mapped) {
    return isZh ? mapped.zh : mapped.en
  }
  // If raw summary still starts with a known tool name followed by separator/details, humanize it.
  for (const [tool, label] of Object.entries(TOOL_SUMMARY_LABELS)) {
    if (stripped === tool) return isZh ? label.zh : label.en
    if (stripped.startsWith(`${tool}:`) || stripped.startsWith(`${tool} `)) {
      const rest = stripped.slice(tool.length).replace(/^[:\s-]+/, "").trim()
      const base = isZh ? label.zh : label.en
      return rest ? `${base} · ${rest}` : base
    }
  }
  // Replace bare snake_case tool names inside simple summaries without hurting readable text.
  if (/^[a-z][a-z0-9_]*$/.test(stripped)) {
    const words = stripped.replace(/_/g, " ")
    return words.charAt(0).toUpperCase() + words.slice(1)
  }
  return stripped
}

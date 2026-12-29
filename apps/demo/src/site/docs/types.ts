export type FormatAccent = "neutral" | "docx" | "xlsx" | "pptx" | "pdf" | "ofd"

export type DocBlock =
  | { type: "p"; text: string }
  | { type: "ul"; items: string[] }
  | { type: "ol"; items: string[] }
  | { type: "code"; lang: "ts" | "vue" | "bash" | "json" | "css" | "html"; title?: string; code: string }
  | { type: "install"; packages: string[]; dev?: boolean; title?: string }
  | { type: "callout"; variant: "tip" | "info" | "warning"; accent?: FormatAccent; title: string; text: string }
  | { type: "table"; headers: string[]; rows: string[][] }
  | { type: "demo-card"; title: string; desc: string; to: string; accent: FormatAccent; cta?: string; badge?: string }

export interface DocSection {
  id: string
  title: string
  blocks: DocBlock[]
}

export type DocGroupKey =
  | "开始"
  | "格式指南"
  | "Agent 与交互"
  | "通用 UI 与定制"
  | "API 参考"
  | "标准与发布"

export interface DocPageDef {
  slug: string
  group: DocGroupKey
  title: string
  enTitle?: string
  description: string
  accent: FormatAccent
  badge?: string
  packages?: string[]
  demoRoute?: string
  sections: DocSection[]
}

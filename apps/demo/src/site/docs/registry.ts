import { INTRO_AND_FORMAT_DOCS } from "./content/intro-formats"
import { AGENT_UI_API_DOCS } from "./content/agent-ui-api"
import { API_REFERENCE_DOCS } from "./content/api-reference"
import { STANDARDS_AND_BENCHMARKS_DOCS } from "./content/standards-benchmarks"
import type { DocBlock, DocPageDef, FormatAccent } from "./types"

export const DOC_GROUP_ORDER = [
  "开始",
  "格式指南",
  "Agent 与交互",
  "通用 UI 与定制",
  "API 参考",
  "标准与发布",
] as const

export const ALL_DOCS: DocPageDef[] = [
  ...INTRO_AND_FORMAT_DOCS,
  ...AGENT_UI_API_DOCS,
  ...API_REFERENCE_DOCS,
  ...STANDARDS_AND_BENCHMARKS_DOCS,
]

export const DOC_GROUPS: Array<{ title: string; items: DocPageDef[] }> =
  DOC_GROUP_ORDER.map((groupTitle) => ({
    title: groupTitle,
    items: ALL_DOCS.filter((doc) => doc.group === groupTitle),
  })).filter((group) => group.items.length > 0)

export function findDocBySlug(slug: string): DocPageDef | undefined {
  return ALL_DOCS.find((doc) => doc.slug === slug)
}

export function adjacentDocs(slug: string): { prev?: DocPageDef; next?: DocPageDef } {
  const ordered = DOC_GROUPS.flatMap((group) => group.items)
  const index = ordered.findIndex((doc) => doc.slug === slug)
  if (index === -1) return {}
  return {
    prev: index > 0 ? ordered[index - 1] : undefined,
    next: index < ordered.length - 1 ? ordered[index + 1] : undefined,
  }
}

function extractBlockText(block: DocBlock): string {
  switch (block.type) {
    case "p":
      return block.text
    case "ul":
    case "ol":
      return block.items.join(" ")
    case "callout":
      return `${block.title} ${block.text}`
    case "table":
      return `${block.headers.join(" ")} ${block.rows.map((r) => r.join(" ")).join(" ")}`
    case "code":
      return `${block.title ?? ""} ${block.code}`
    case "install":
      return `${block.title ?? ""} ${block.packages.join(" ")}`
    case "demo-card":
      return `${block.title} ${block.desc}`
  }
}

function buildSnippet(text: string, needle: string): string {
  const clean = text.replace(/[`*#\[\]]/g, "").replace(/\s+/g, " ").trim()
  const idx = clean.toLowerCase().indexOf(needle)
  if (idx === -1) return clean.slice(0, 96)
  const start = Math.max(0, idx - 28)
  const end = Math.min(clean.length, idx + needle.length + 56)
  const prefix = start > 0 ? "…" : ""
  const suffix = end < clean.length ? "…" : ""
  return `${prefix}${clean.slice(start, end)}${suffix}`
}

export function searchDocs(
  query: string,
): Array<{
  slug: string
  title: string
  description: string
  group: string
  accent: FormatAccent
  snippet?: string
}> {
  const needle = query.trim().toLowerCase()
  if (!needle) {
    return ALL_DOCS.map((doc) => ({
      slug: doc.slug,
      title: doc.title,
      description: doc.description,
      group: doc.group,
      accent: doc.accent,
    }))
  }

  const scored: Array<{
    score: number
    item: {
      slug: string
      title: string
      description: string
      group: string
      accent: FormatAccent
      snippet?: string
    }
  }> = []

  for (const doc of ALL_DOCS) {
    const titleMatch = doc.title.toLowerCase().includes(needle)
    const enMatch = doc.enTitle?.toLowerCase().includes(needle) ?? false
    const slugMatch = doc.slug.toLowerCase().includes(needle)
    const descMatch = doc.description.toLowerCase().includes(needle)
    const pkgMatch = doc.packages?.some((p) => p.toLowerCase().includes(needle)) ?? false

    let snippet: string | undefined
    let bodyMatched = false
    for (const section of doc.sections) {
      if (section.title.toLowerCase().includes(needle)) {
        bodyMatched = true
        snippet = `章节：${section.title}`
        break
      }
      for (const block of section.blocks) {
        const raw = extractBlockText(block)
        if (raw.toLowerCase().includes(needle)) {
          bodyMatched = true
          snippet = buildSnippet(raw, needle)
          break
        }
      }
      if (bodyMatched) break
    }

    const score =
      (titleMatch ? 12 : 0) +
      (enMatch ? 10 : 0) +
      (slugMatch ? 8 : 0) +
      (pkgMatch ? 6 : 0) +
      (descMatch ? 5 : 0) +
      (bodyMatched ? 3 : 0)

    if (score > 0) {
      scored.push({
        score,
        item: {
          slug: doc.slug,
          title: doc.title,
          description: doc.description,
          group: doc.group,
          accent: doc.accent,
          snippet: snippet ?? (descMatch ? buildSnippet(doc.description, needle) : undefined),
        },
      })
    }
  }

  return scored
    .sort((a, b) => b.score - a.score)
    .map((entry) => entry.item)
}

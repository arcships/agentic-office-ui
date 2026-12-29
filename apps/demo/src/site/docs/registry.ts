import { INTRO_AND_FORMAT_DOCS } from "./content/intro-formats"
import { AGENT_UI_API_DOCS } from "./content/agent-ui-api"
import { API_REFERENCE_DOCS } from "./content/api-reference"
import { STANDARDS_AND_BENCHMARKS_DOCS } from "./content/standards-benchmarks"
import { INTRO_AND_FORMAT_DOCS_EN } from "./content/en/intro-formats"
import { AGENT_UI_API_DOCS_EN } from "./content/en/agent-ui-api"
import { API_REFERENCE_DOCS_EN } from "./content/en/api-reference"
import { STANDARDS_AND_BENCHMARKS_DOCS_EN } from "./content/en/standards-benchmarks"
import type { SiteLocale } from "../site-theme"
import type { DocBlock, DocGroupKey, DocPageDef, FormatAccent } from "./types"

export const DOC_GROUP_ORDER: readonly DocGroupKey[] = [
  "开始",
  "格式指南",
  "Agent 与交互",
  "通用 UI 与定制",
  "API 参考",
  "标准与发布",
] as const

export const DOC_GROUP_LABELS: Record<DocGroupKey, { zh: string; en: string }> = {
  开始: { zh: "开始", en: "Getting Started" },
  格式指南: { zh: "格式指南", en: "Format Guides" },
  "Agent 与交互": { zh: "Agent 与交互", en: "Agent & Interaction" },
  "通用 UI 与定制": { zh: "通用 UI 与定制", en: "UI & Customization" },
  "API 参考": { zh: "API 参考", en: "API Reference" },
  标准与发布: { zh: "标准与发布", en: "Standards & Releases" },
}

export const ALL_DOCS: DocPageDef[] = [
  ...INTRO_AND_FORMAT_DOCS,
  ...AGENT_UI_API_DOCS,
  ...API_REFERENCE_DOCS,
  ...STANDARDS_AND_BENCHMARKS_DOCS,
]

export const ALL_DOCS_EN: DocPageDef[] = [
  ...INTRO_AND_FORMAT_DOCS_EN,
  ...AGENT_UI_API_DOCS_EN,
  ...API_REFERENCE_DOCS_EN,
  ...STANDARDS_AND_BENCHMARKS_DOCS_EN,
]

export function getAllDocs(locale: SiteLocale = "zh"): DocPageDef[] {
  return locale === "en" ? ALL_DOCS_EN : ALL_DOCS
}

export function getDocGroupLabel(group: DocGroupKey, locale: SiteLocale = "zh"): string {
  const entry = DOC_GROUP_LABELS[group]
  return locale === "en" ? entry.en : entry.zh
}

export function getDocGroups(
  locale: SiteLocale = "zh",
): Array<{ key: DocGroupKey; title: string; items: DocPageDef[] }> {
  const docs = getAllDocs(locale)
  return DOC_GROUP_ORDER.map((groupKey) => ({
    key: groupKey,
    title: getDocGroupLabel(groupKey, locale),
    items: docs.filter((doc) => doc.group === groupKey),
  })).filter((group) => group.items.length > 0)
}

export const DOC_GROUPS: Array<{ key: DocGroupKey; title: string; items: DocPageDef[] }> =
  getDocGroups("zh")

export function findDocBySlug(slug: string, locale: SiteLocale = "zh"): DocPageDef | undefined {
  return getAllDocs(locale).find((doc) => doc.slug === slug)
}

export function adjacentDocs(
  slug: string,
  locale: SiteLocale = "zh",
): { prev?: DocPageDef; next?: DocPageDef } {
  const ordered = getDocGroups(locale).flatMap((group) => group.items)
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
  locale: SiteLocale = "zh",
): Array<{
  slug: string
  title: string
  description: string
  group: string
  accent: FormatAccent
  snippet?: string
}> {
  const docs = getAllDocs(locale)
  const peerDocs = getAllDocs(locale === "en" ? "zh" : "en")
  const peerBySlug = new Map(peerDocs.map((doc) => [doc.slug, doc]))

  const needle = query.trim().toLowerCase()
  if (!needle) {
    return docs.map((doc) => ({
      slug: doc.slug,
      title: doc.title,
      description: doc.description,
      group: getDocGroupLabel(doc.group, locale),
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

  for (const doc of docs) {
    const peer = peerBySlug.get(doc.slug)
    const titleMatch = doc.title.toLowerCase().includes(needle)
    const enMatch = doc.enTitle?.toLowerCase().includes(needle) ?? false
    const peerTitleMatch =
      (peer?.title.toLowerCase().includes(needle) ?? false) ||
      (peer?.enTitle?.toLowerCase().includes(needle) ?? false)
    const slugMatch = doc.slug.toLowerCase().includes(needle)
    const descMatch = doc.description.toLowerCase().includes(needle)
    const pkgMatch = doc.packages?.some((p) => p.toLowerCase().includes(needle)) ?? false

    let snippet: string | undefined
    let bodyMatched = false
    for (const section of doc.sections) {
      if (section.title.toLowerCase().includes(needle)) {
        bodyMatched = true
        snippet = locale === "en" ? `Section: ${section.title}` : `章节：${section.title}`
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
      (peerTitleMatch ? 9 : 0) +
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
          group: getDocGroupLabel(doc.group, locale),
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

<script setup lang="ts">
import { defineComponent, h, type VNodeChild } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import { useSiteLocale } from "../site-theme"
import DocCodeBlock from "../components/DocCodeBlock.vue"
import DocInstallTabs from "../components/DocInstallTabs.vue"
import DocCallout from "./DocCallout.vue"
import DocLiveDemoCard from "./DocLiveDemoCard.vue"
import type { DocSection, FormatAccent } from "./types"

withDefaults(
  defineProps<{
    sections: DocSection[]
    accent?: FormatAccent
  }>(),
  {
    accent: "neutral",
  },
)

const { t } = useSiteLocale()

type InlineToken =
  | { type: "text"; value: string }
  | { type: "code"; value: string }
  | { type: "bold"; value: string }
  | { type: "link"; label: string; href: string; external: boolean }

const ALLOWED_HREF_RE = /^(\/#|#|https?:\/\/)/i
const INLINE_PATTERN = /(`[^`\n]+`|\*\*[^*\n]+\*\*|\[[^\]\n]+\]\([^)\n]+\))/g

function isSafeHref(href: string): boolean {
  return ALLOWED_HREF_RE.test(href.trim())
}

function parseInline(source: string): InlineToken[] {
  const tokens: InlineToken[] = []
  let lastIndex = 0
  const pattern = new RegExp(INLINE_PATTERN.source, "g")

  let match: RegExpExecArray | null
  while ((match = pattern.exec(source)) !== null) {
    if (match.index > lastIndex) {
      tokens.push({ type: "text", value: source.slice(lastIndex, match.index) })
    }

    const raw = match[0]
    if (raw.startsWith("`") && raw.endsWith("`")) {
      tokens.push({ type: "code", value: raw.slice(1, -1) })
    } else if (raw.startsWith("**") && raw.endsWith("**")) {
      tokens.push({ type: "bold", value: raw.slice(2, -2) })
    } else if (raw.startsWith("[")) {
      const sep = raw.indexOf("](")
      if (sep !== -1) {
        const label = raw.slice(1, sep)
        const href = raw.slice(sep + 2, -1).trim()
        if (isSafeHref(href)) {
          tokens.push({
            type: "link",
            label,
            href,
            external: /^https?:\/\//i.test(href),
          })
        } else {
          tokens.push({ type: "text", value: label })
        }
      } else {
        tokens.push({ type: "text", value: raw })
      }
    }

    lastIndex = match.index + raw.length
  }

  if (lastIndex < source.length) {
    tokens.push({ type: "text", value: source.slice(lastIndex) })
  }
  return tokens
}

function renderInlineNodes(text: string): VNodeChild[] {
  return parseInline(text).map((tok, idx) => {
    if (tok.type === "code") {
      return h("code", { key: idx, class: "doc-inline-code" }, tok.value)
    }
    if (tok.type === "bold") {
      return h("strong", { key: idx }, renderInlineNodes(tok.value))
    }
    if (tok.type === "link") {
      return h(
        "a",
        {
          key: idx,
          href: tok.href,
          class: "doc-inline-link",
          ...(tok.external
            ? { target: "_blank", rel: "noopener noreferrer" }
            : {}),
        },
        tok.label,
      )
    }
    return tok.value
  })
}

const InlineText = defineComponent({
  name: "DocInlineText",
  props: {
    text: {
      type: String,
      required: true,
    },
  },
  setup(p) {
    return () => renderInlineNodes(p.text)
  },
})

function sectionAnchorHref(id: string): string {
  if (typeof window === "undefined") return `#${id}`
  const baseHash = window.location.hash.split("?")[0] || ""
  return baseHash ? `${baseHash}` : `#${id}`
}

function scrollToAnchor(id: string, event: MouseEvent): void {
  event.preventDefault()
  const el = document.getElementById(id)
  if (el) {
    el.scrollIntoView({ behavior: "smooth", block: "start" })
  }
}
</script>

<template>
  <div class="doc-prose" :class="`doc-prose--${accent}`">
    <section
      v-for="section in sections"
      :id="section.id"
      :key="section.id"
      class="doc-section"
    >
      <h2 class="doc-section__title">
        <span>{{ section.title }}</span>
        <a
          class="doc-section__anchor"
          :href="sectionAnchorHref(section.id)"
          :aria-label="t(`定位到 ${section.title}`, `Jump to ${section.title}`)"
          @click="scrollToAnchor(section.id, $event)"
        >
          <OfficeIcon name="hash" :size="15" />
        </a>
      </h2>

      <template v-for="(block, bIdx) in section.blocks" :key="`${section.id}-${bIdx}`">
        <p v-if="block.type === 'p'" class="doc-p">
          <InlineText :text="block.text" />
        </p>

        <ul v-else-if="block.type === 'ul'" class="doc-list doc-list--ul">
          <li v-for="(item, iIdx) in block.items" :key="iIdx">
            <InlineText :text="item" />
          </li>
        </ul>

        <ol v-else-if="block.type === 'ol'" class="doc-list doc-list--ol">
          <li v-for="(item, iIdx) in block.items" :key="iIdx">
            <InlineText :text="item" />
          </li>
        </ol>

        <div v-else-if="block.type === 'code'" class="doc-block-gap">
          <DocCodeBlock
            :lang="block.lang"
            :title="block.title"
            :code="block.code"
            :accent="accent"
          />
        </div>

        <div v-else-if="block.type === 'install'" class="doc-block-gap">
          <DocInstallTabs
            :packages="block.packages"
            :dev="block.dev"
            :title="block.title"
          />
        </div>

        <DocCallout
          v-else-if="block.type === 'callout'"
          :variant="block.variant"
          :accent="block.accent"
          :title="block.title"
          :text="block.text"
        >
          <InlineText :text="block.text" />
        </DocCallout>

        <div v-else-if="block.type === 'table'" class="doc-table-wrap">
          <table class="doc-table">
            <thead>
              <tr>
                <th v-for="(head, hIdx) in block.headers" :key="hIdx">
                  <InlineText :text="head" />
                </th>
              </tr>
            </thead>
            <tbody>
              <tr v-for="(row, rIdx) in block.rows" :key="rIdx">
                <td v-for="(cell, cIdx) in row" :key="cIdx">
                  <InlineText :text="cell" />
                </td>
              </tr>
            </tbody>
          </table>
        </div>

        <DocLiveDemoCard
          v-else-if="block.type === 'demo-card'"
          :title="block.title"
          :desc="block.desc"
          :to="block.to"
          :accent="block.accent"
          :cta="block.cta"
          :badge="block.badge"
        />
      </template>
    </section>
  </div>
</template>

<style scoped>
.doc-prose {
  --_accent: var(--site-text);
  --_inline-code-bg: var(--site-chip-bg);
  --_inline-code-color: var(--site-text);
  color: var(--site-text-prose, var(--site-text-secondary));
  font-size: 15.5px;
  line-height: 1.78;
}

[data-site-theme="light"] .doc-prose {
  --_inline-code-bg: var(--site-chip-bg);
  --_inline-code-color: var(--site-text);
}

.doc-prose--docx { --_accent: var(--fmt-docx); }
.doc-prose--xlsx { --_accent: var(--fmt-xlsx); }
.doc-prose--pptx { --_accent: var(--fmt-pptx); }
.doc-prose--pdf { --_accent: var(--fmt-pdf); }
.doc-prose--ofd { --_accent: var(--fmt-ofd); }

.doc-section {
  scroll-margin-top: 96px;
}

.doc-section__title {
  position: relative;
  display: flex;
  align-items: center;
  gap: 8px;
  margin: 44px 0 16px;
  padding-top: 24px;
  border-top: 1px solid var(--site-grid-line);
  border-bottom: 0;
  font-size: 22px;
  font-weight: 500;
  line-height: 1.35;
  letter-spacing: -0.015em;
  color: var(--site-text);
}

.doc-section:first-child .doc-section__title {
  margin-top: 0;
  padding-top: 0;
  border-top: 0;
}

.doc-section__anchor {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 24px;
  height: 24px;
  border-radius: 6px;
  color: var(--site-text-muted);
  opacity: 0;
  transition: opacity 0.15s ease, color 0.15s ease, background 0.15s ease;
  text-decoration: none;
}

.doc-section__title:hover .doc-section__anchor,
.doc-section__anchor:focus-visible {
  opacity: 1;
}

.doc-section__anchor:hover {
  color: var(--_accent);
  background: var(--site-chip-bg);
}

.doc-p {
  margin: 0 0 16px;
  font-size: 15.5px;
  line-height: 1.78;
  color: var(--site-text-prose, var(--site-text-secondary));
}

.doc-list {
  margin: 0 0 18px;
  padding-left: 22px;
  color: var(--site-text-prose, var(--site-text-secondary));
  font-size: 15.5px;
  line-height: 1.78;
}

@media (min-width: 1024px) {
  .doc-prose,
  .doc-p,
  .doc-list {
    font-size: 16px;
  }
}

.doc-list--ul {
  list-style: disc;
}

.doc-list--ol {
  list-style: decimal;
}

.doc-list li {
  margin: 7px 0;
  padding-left: 2px;
}

.doc-list li::marker {
  color: var(--site-text-muted);
}

.doc-block-gap {
  margin: 20px 0;
}

:deep(.doc-inline-code) {
  padding: 2px 6px;
  border: 0;
  border-radius: 4px;
  background: var(--_inline-code-bg);
  font-family: var(--site-font-mono);
  font-size: 0.86em;
  font-weight: 400;
  color: var(--_inline-code-color);
  word-break: break-word;
}

:deep(.doc-inline-link) {
  color: var(--_accent);
  font-weight: 450;
  text-decoration: underline;
  text-decoration-color: color-mix(in srgb, var(--_accent) 40%, transparent);
  text-underline-offset: 3px;
  transition: text-decoration-color 0.15s ease;
}

:deep(.doc-inline-link:hover) {
  text-decoration-color: var(--_accent);
}

.doc-table-wrap {
  margin: 22px 0;
  overflow-x: auto;
  -webkit-overflow-scrolling: touch;
  padding-bottom: 4px;
  border: 0;
  border-radius: 0;
  background: transparent;
}

.doc-table {
  width: 100%;
  border-collapse: collapse;
  font-size: 13.5px;
  line-height: 1.6;
  text-align: left;
}

.doc-table thead tr {
  background: transparent;
  border-bottom: 1px solid var(--site-grid-line);
}

.doc-table th {
  padding: 12px 14px;
  font-weight: 500;
  font-size: 13px;
  letter-spacing: 0.01em;
  color: var(--site-text-secondary);
  white-space: nowrap;
}

.doc-table tbody tr {
  border-bottom: 1px solid var(--site-grid-line);
}

.doc-table td {
  padding: 12px 14px;
  min-width: 112px;
  color: var(--site-text-prose, var(--site-text-secondary));
  vertical-align: top;
}

.doc-table td:first-child {
  min-width: 156px;
  line-height: 1.55;
}

.doc-table td:first-child :deep(.doc-inline-code) {
  white-space: nowrap;
  word-break: normal;
}

.doc-table td:not(:first-child) :deep(.doc-inline-code) {
  white-space: normal;
  word-break: normal;
  overflow-wrap: break-word;
}

.doc-table :deep(.doc-inline-code) {
  background: var(--site-chip-bg);
  font-size: 12px;
  padding: 1.5px 5px;
}
</style>

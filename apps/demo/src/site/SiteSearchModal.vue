<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import { useRouter } from "vue-router"
import { OfficeIcon } from "@arcships/vue-ui"
import { ensureDocsLoaded, searchDocs } from "./docs/registry"
import type { FormatAccent } from "./docs/types"
import { PUBLIC_PACKAGES, SHOWCASE_DEMOS } from "./site-data"
import { formatAccentColor, useSiteLocale } from "./site-theme"

interface SearchHit {
  id: string
  kind: "doc" | "package" | "demo"
  title: string
  description: string
  badge: string
  accent: FormatAccent
  icon: string
  to: string
}

const props = defineProps<{
  open: boolean
}>()

const emit = defineEmits<{
  (e: "close"): void
}>()

const router = useRouter()
const { locale, t } = useSiteLocale()
const inputRef = ref<HTMLInputElement | null>(null)
const query = ref("")
const selectedIndex = ref(0)

const hits = computed<SearchHit[]>(() => {
  const q = query.value.trim().toLowerCase()
  const out: SearchHit[] = []

  // 1. Docs
  const docResults = searchDocs(query.value, locale.value).slice(0, q ? 8 : 5)
  for (const doc of docResults) {
    out.push({
      id: `doc:${doc.slug}`,
      kind: "doc",
      title: doc.title,
      description: doc.snippet || doc.description,
      badge: doc.group,
      accent: doc.accent,
      icon: "book-open",
      to: `/docs/${doc.slug}`,
    })
  }

  // 2. Packages
  const pkgMatches = PUBLIC_PACKAGES.filter((p) => {
    if (!q) return false
    return (
      p.name.toLowerCase().includes(q) ||
      p.descZh.toLowerCase().includes(q) ||
      p.descEn.toLowerCase().includes(q) ||
      p.layer.toLowerCase().includes(q)
    )
  }).slice(0, 6)

  for (const pkg of pkgMatches) {
    out.push({
      id: `pkg:${pkg.name}`,
      kind: "package",
      title: `${pkg.name}@${pkg.version}`,
      description: t(pkg.descZh, pkg.descEn),
      badge: pkg.layer.toUpperCase(),
      accent: pkg.accent,
      icon: "package",
      to: `/docs/${pkg.docSlug}`,
    })
  }

  // 3. Curated showcase demos
  const demoMatches = (q
    ? SHOWCASE_DEMOS.filter(
        (d) =>
          d.title.toLowerCase().includes(q) ||
          d.path.toLowerCase().includes(q) ||
          d.category.toLowerCase().includes(q) ||
          d.descZh.toLowerCase().includes(q) ||
          d.descEn.toLowerCase().includes(q),
      )
    : SHOWCASE_DEMOS.slice(0, 6)
  ).slice(0, 9)

  for (const demo of demoMatches) {
    out.push({
      id: `demo:${demo.path}`,
      kind: "demo",
      title: demo.title,
      description: t(demo.descZh, demo.descEn),
      badge: demo.category,
      accent: demo.accent,
      icon: demo.icon || "file-text",
      to: demo.path,
    })
  }

  return out
})

const groupedHits = computed(() => {
  const sections: Array<{ key: SearchHit["kind"]; label: string; items: Array<{ hit: SearchHit; flatIndex: number }> }> = [
    { key: "doc", label: t("文档", "Documentation"), items: [] },
    { key: "package", label: t("公开包 v1.0.0-rc.1", "Public Packages v1.0.0-rc.1"), items: [] },
    { key: "demo", label: t("在线演示", "Interactive Demos"), items: [] },
  ]
  hits.value.forEach((hit, flatIndex) => {
    const bucket = sections.find((s) => s.key === hit.kind)
    if (bucket) bucket.items.push({ hit, flatIndex })
  })
  return sections.filter((s) => s.items.length > 0)
})

watch(
  () => query.value,
  () => {
    selectedIndex.value = 0
  },
)

watch(
  [() => props.open, locale],
  ([isOpen, loc]) => {
    if (isOpen) {
      void ensureDocsLoaded(loc)
    }
  },
  { immediate: true },
)

watch(
  () => props.open,
  async (val) => {
    if (val) {
      query.value = ""
      selectedIndex.value = 0
      document.body.style.overflow = "hidden"
      await nextTick()
      inputRef.value?.focus()
    } else {
      document.body.style.overflow = ""
    }
  },
)

function go(hit: SearchHit) {
  emit("close")
  router.push(hit.to)
}

function onKeydown(event: KeyboardEvent) {
  if (!props.open) return
  if (event.key === "Escape") {
    event.preventDefault()
    emit("close")
  } else if (event.key === "ArrowDown") {
    event.preventDefault()
    if (hits.value.length > 0) {
      selectedIndex.value = (selectedIndex.value + 1) % hits.value.length
    }
  } else if (event.key === "ArrowUp") {
    event.preventDefault()
    if (hits.value.length > 0) {
      selectedIndex.value = (selectedIndex.value - 1 + hits.value.length) % hits.value.length
    }
  } else if (event.key === "Enter") {
    const current = hits.value[selectedIndex.value]
    if (current) {
      event.preventDefault()
      go(current)
    }
  }
}

onBeforeUnmount(() => {
  document.body.style.overflow = ""
})
</script>

<template>
  <Teleport to="body">
    <Transition name="site-modal">
      <div
        v-if="open"
        class="ssm-backdrop site-portal"
        role="dialog"
        aria-modal="true"
        :aria-label="t('搜索文档、包与演示', 'Search docs, packages, and demos')"
        @mousedown.self="emit('close')"
        @keydown="onKeydown"
      >
        <div class="ssm-panel">
        <div class="ssm-input-row">
          <OfficeIcon name="search" :size="17" class="ssm-search-icon" />
          <input
            ref="inputRef"
            v-model="query"
            type="text"
            class="ssm-input"
            :placeholder="t('搜索文档、API、包名或 9 个精选演示…', 'Search docs, APIs, packages, or 9 demos…')"
            autocomplete="off"
            spellcheck="false"
          />
          <button
            v-if="query"
            type="button"
            class="ssm-clear"
            :aria-label="t('清空搜索', 'Clear search')"
            @click="query = ''; inputRef?.focus()"
          >
            <OfficeIcon name="x" :size="14" />
          </button>
          <kbd class="ssm-esc" @click="emit('close')">ESC</kbd>
        </div>

        <div class="ssm-results" role="listbox">
          <div v-if="groupedHits.length === 0" class="ssm-empty">
            <p>{{ t("未找到匹配结果：", "No results for ") }}<strong>"{{ query }}"</strong></p>
            <span>{{ t("试试搜索 docx、xlsx、mcp、ofd 或 agent", "Try docx, xlsx, mcp, ofd, or agent") }}</span>
          </div>

          <div v-for="section in groupedHits" :key="section.key" class="ssm-group">
            <div class="ssm-group-label">{{ section.label }}</div>
            <button
              v-for="entry in section.items"
              :key="entry.hit.id"
              type="button"
              role="option"
              :aria-selected="selectedIndex === entry.flatIndex"
              :class="['ssm-item', { 'is-selected': selectedIndex === entry.flatIndex }]"
              @mouseenter="selectedIndex = entry.flatIndex"
              @click="go(entry.hit)"
            >
              <span
                class="ssm-icon-wrap"
                :style="{
                  color: entry.hit.accent === 'neutral' ? 'var(--site-text-secondary)' : formatAccentColor(entry.hit.accent),
                }"
              >
                <OfficeIcon
                  :name="entry.hit.icon"
                  :size="15"
                  :icon-style="entry.hit.kind === 'demo' ? 'layered' : 'line'"
                />
              </span>
              <div class="ssm-item-copy">
                <div class="ssm-item-top">
                  <span class="ssm-item-title">{{ entry.hit.title }}</span>
                  <span class="ssm-item-badge">{{ entry.hit.badge }}</span>
                </div>
                <p class="ssm-item-desc">{{ entry.hit.description }}</p>
              </div>
              <OfficeIcon name="arrow-right" :size="14" class="ssm-item-arrow" />
            </button>
          </div>
        </div>

        <div class="ssm-footer">
          <div class="ssm-hints">
            <span><kbd>↑</kbd><kbd>↓</kbd> {{ t("选择", "Navigate") }}</span>
            <span><kbd>Enter</kbd> {{ t("打开", "Open") }}</span>
            <span><kbd>Esc</kbd> {{ t("关闭", "Close") }}</span>
          </div>
          <span class="ssm-count">{{ hits.length }} {{ t("条结果", "results") }}</span>
        </div>
      </div>
      </div>
    </Transition>
  </Teleport>
</template>

<style scoped>
.ssm-backdrop {
  position: fixed;
  inset: 0;
  z-index: 200;
  display: flex;
  align-items: flex-start;
  justify-content: center;
  padding: min(12vh, 96px) 16px 24px;
  background: var(--site-overlay-bg, rgba(6, 6, 8, 0.72));
  backdrop-filter: blur(10px);
  -webkit-backdrop-filter: blur(10px);
  color: var(--site-text, #f4f4f6);
}

.ssm-panel {
  width: 100%;
  max-width: 640px;
  border-radius: 12px;
  border: 1px solid var(--site-grid-line-strong);
  background: var(--site-surface, #161619);
  box-shadow: var(--site-shadow-pop, 0 24px 60px rgba(0, 0, 0, 0.6), 0 0 0 1px rgba(255, 255, 255, 0.08));
  overflow: hidden;
  display: flex;
  flex-direction: column;
  max-height: min(76vh, 620px);
}

.ssm-input-row {
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 14px 16px;
  border-bottom: 1px solid var(--site-grid-line);
}

.ssm-search-icon {
  color: var(--site-text-muted);
  flex-shrink: 0;
}

.ssm-input {
  flex: 1;
  min-width: 0;
  border: 0;
  outline: none;
  background: transparent;
  font-size: 14.5px;
  color: var(--site-text);
}

.ssm-input::placeholder {
  color: var(--site-text-muted);
}

.ssm-clear {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 24px;
  height: 24px;
  border-radius: 6px;
  color: var(--site-text-muted);
}

.ssm-clear:hover {
  color: var(--site-text);
  background: var(--site-chip-bg);
}

.ssm-esc {
  font-family: var(--site-font-mono, ui-monospace, monospace);
  font-size: 10px;
  padding: 3px 6px;
  border-radius: 5px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-code-bg);
  color: var(--site-text-muted);
  cursor: pointer;
}

.ssm-results {
  overflow-y: auto;
  padding: 8px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}

.ssm-empty {
  padding: 40px 20px;
  text-align: center;
  color: var(--site-text-secondary);
}

.ssm-empty p {
  font-size: 14px;
  margin-bottom: 6px;
}

.ssm-empty span {
  font-size: 12.5px;
  color: var(--site-text-muted);
}

.ssm-group {
  display: flex;
  flex-direction: column;
  gap: 2px;
}

.ssm-group-label {
  padding: 6px 10px 4px;
  font-size: 11px;
  font-weight: 600;
  text-transform: uppercase;
  letter-spacing: 0.05em;
  color: var(--site-text-muted);
}

.ssm-item {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 12px;
  padding: 10px 12px;
  border-radius: 8px;
  text-align: left;
  border: 1px solid transparent;
  background: transparent;
  transition: background-color 120ms ease, border-color 120ms ease;
}

.ssm-item.is-selected {
  background: var(--site-chip-hover);
  border-color: var(--site-grid-line);
}

.ssm-icon-wrap {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 26px;
  border-radius: 6px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-surface-subtle);
  flex-shrink: 0;
}

.ssm-item-copy {
  flex: 1;
  min-width: 0;
}

.ssm-item-top {
  display: flex;
  align-items: center;
  gap: 8px;
  margin-bottom: 2px;
}

.ssm-item-title {
  font-size: 13.5px;
  font-weight: 500;
  color: var(--site-text);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
}

.ssm-item-badge {
  font-family: var(--site-font-mono, ui-monospace, monospace);
  font-size: 10px;
  color: var(--site-text-muted);
  background: var(--site-code-bg);
  padding: 1px 6px;
  border-radius: 999px;
  border: 1px solid var(--site-grid-line);
  flex-shrink: 0;
}

.ssm-item-desc {
  font-size: 12px;
  color: var(--site-text-secondary);
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  margin: 0;
}

.ssm-item-arrow {
  color: var(--site-text-muted);
  opacity: 0;
  transition: opacity 120ms ease, transform 120ms ease;
  flex-shrink: 0;
}

.ssm-item.is-selected .ssm-item-arrow {
  opacity: 1;
  transform: translateX(2px);
}

.ssm-footer {
  display: flex;
  align-items: center;
  justify-content: space-between;
  padding: 10px 16px;
  border-top: 1px solid var(--site-grid-line);
  background: var(--site-bg-elevated, #101012);
  font-size: 11.5px;
  color: var(--site-text-muted);
}

.ssm-hints {
  display: flex;
  align-items: center;
  gap: 14px;
}

.ssm-hints kbd {
  font-family: var(--site-font-mono, ui-monospace, monospace);
  font-size: 10px;
  padding: 1px 5px;
  margin-right: 3px;
  border-radius: 4px;
  border: 1px solid var(--site-grid-line);
  background: var(--site-code-bg);
}

.ssm-count {
  font-family: var(--site-font-mono, ui-monospace, monospace);
  font-size: 11px;
}

[data-site-theme="light"] .ssm-panel {
  border-color: var(--site-grid-line-strong);
  box-shadow: var(--site-shadow-pop);
}

[data-site-theme="light"] .ssm-item.is-selected {
  background: var(--site-chip-hover);
  border-color: var(--site-grid-line);
}
</style>

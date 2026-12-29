<script setup lang="ts">
import { computed } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import { useSiteLocale } from "../site-theme"
import type { FormatAccent } from "./types"

const props = withDefaults(
  defineProps<{
    title: string
    desc: string
    to: string
    accent: FormatAccent
    cta?: string
    badge?: string
  }>(),
  {
    cta: undefined,
    badge: undefined,
  },
)

const { t } = useSiteLocale()
const ctaLabel = computed(() => props.cta ?? t("打开在线演示", "Open Live Demo"))

const iconName = computed(() => {
  switch (props.accent) {
    case "docx":
      return "file-text"
    case "xlsx":
      return "file-spreadsheet"
    case "pptx":
      return "presentation"
    case "pdf":
      return "file-pdf"
    case "ofd":
      return "stamp"
    default:
      return "play"
  }
})
</script>

<template>
  <div
    class="demo-banner"
    :class="`demo-banner--${accent}`"
  >
    <div class="demo-banner__content">
      <div class="demo-banner__icon-wrap">
        <OfficeIcon :name="iconName" :size="18" icon-style="layered" trigger="hover" />
      </div>
      <div class="demo-banner__meta">
        <div class="demo-banner__title-row">
          <h4 class="demo-banner__title">{{ title }}</h4>
          <span v-if="badge" class="demo-banner__badge">{{ badge }}</span>
        </div>
        <p class="demo-banner__desc">{{ desc }}</p>
      </div>
    </div>
    <router-link :to="to" class="demo-banner__cta">
      <span>{{ ctaLabel }}</span>
      <OfficeIcon name="arrow-up-right" :size="14" />
    </router-link>
  </div>
</template>

<style scoped>
.demo-banner {
  --_accent: var(--site-text);
  --_soft: var(--site-fmt-neutral-soft);

  position: relative;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 16px;
  margin: 24px 0;
  padding: 14px 18px;
  border: 1px solid var(--site-grid-line);
  border-radius: 8px;
  background: var(--site-bg-elevated);
  transition: border-color 0.16s ease, background 0.16s ease;
}

.demo-banner:hover {
  border-color: color-mix(in srgb, var(--_accent) 42%, var(--site-grid-line));
  background: var(--site-surface-hover);
}

.demo-banner--docx {
  --_accent: var(--fmt-docx);
  --_soft: var(--fmt-docx-soft);
}

.demo-banner--xlsx {
  --_accent: var(--fmt-xlsx);
  --_soft: var(--fmt-xlsx-soft);
}

.demo-banner--pptx {
  --_accent: var(--fmt-pptx);
  --_soft: var(--fmt-pptx-soft);
}

.demo-banner--pdf {
  --_accent: var(--fmt-pdf);
  --_soft: var(--fmt-pdf-soft);
}

.demo-banner--ofd {
  --_accent: var(--fmt-ofd);
  --_soft: var(--fmt-ofd-soft);
}

.demo-banner__content {
  display: flex;
  align-items: flex-start;
  gap: 14px;
  min-width: 0;
  flex: 1 1 280px;
}

.demo-banner__icon-wrap {
  flex-shrink: 0;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 36px;
  height: 36px;
  border-radius: 8px;
  background: var(--_soft);
  color: var(--_accent);
}

.demo-banner__meta {
  min-width: 0;
}

.demo-banner__title-row {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  gap: 8px;
  margin-bottom: 3px;
}

.demo-banner__title {
  margin: 0;
  font-size: 14.5px;
  font-weight: 500;
  letter-spacing: -0.01em;
  color: var(--site-text);
}

.demo-banner__badge {
  display: inline-flex;
  align-items: center;
  padding: 1px 7px;
  border-radius: 999px;
  background: var(--_soft);
  border: 1px solid color-mix(in srgb, var(--_accent) 26%, transparent);
  font-size: 10.5px;
  font-weight: 500;
  letter-spacing: 0.02em;
  color: var(--_accent);
}

.demo-banner__desc {
  margin: 0;
  font-size: 13.5px;
  line-height: 1.55;
  color: var(--site-text-secondary);
}

.demo-banner__cta {
  flex-shrink: 0;
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 6px 12px;
  border-radius: 6px;
  background: var(--site-primary-bg);
  color: var(--site-primary-text);
  font-size: 12.5px;
  font-weight: 500;
  text-decoration: none;
  white-space: nowrap;
  transition: background 0.16s ease;
}

.demo-banner__cta:hover {
  background: var(--site-primary-hover);
}
</style>

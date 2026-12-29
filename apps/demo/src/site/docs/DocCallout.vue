<script setup lang="ts">
import { computed } from "vue"
import { OfficeIcon } from "@arcships/vue-ui"
import type { FormatAccent } from "./types"

const props = defineProps<{
  variant: "tip" | "info" | "warning"
  accent?: FormatAccent
  title: string
  text: string
}>()

const iconName = computed(() => {
  if (props.variant === "warning") return "triangle-alert"
  if (props.variant === "tip") return "circle-check"
  return "info"
})

const accentClass = computed(() => {
  if (props.accent && props.accent !== "neutral") {
    return `doc-callout--fmt-${props.accent}`
  }
  return `doc-callout--${props.variant}`
})
</script>

<template>
  <aside
    class="doc-callout"
    :class="[accentClass, `doc-callout--variant-${variant}`]"
    role="note"
  >
    <div class="doc-callout__head">
      <OfficeIcon
        :name="iconName"
        :size="15"
        class="doc-callout__icon"
      />
      <span class="doc-callout__title">{{ title }}</span>
    </div>
    <p class="doc-callout__body">
      <slot>{{ text }}</slot>
    </p>
  </aside>
</template>

<style scoped>
.doc-callout {
  --_bar: var(--site-grid-line-strong);
  --_tint: color-mix(in srgb, var(--_bar) 7%, var(--site-bg-elevated));
  --_icon: var(--site-text-secondary);
  --_inline-code-bg: var(--site-chip-bg);
  --_inline-code-color: var(--site-text);

  position: relative;
  margin: 22px 0;
  padding: 16px 20px;
  border: 1px solid color-mix(in srgb, var(--_bar) 28%, var(--site-grid-line));
  border-radius: 8px;
  background: var(--_tint);
}

[data-site-theme="light"] .doc-callout {
  --_tint: color-mix(in srgb, var(--_bar) 5%, var(--site-surface));
  --_inline-code-bg: var(--site-chip-bg);
  --_inline-code-color: var(--site-text);
}

.doc-callout--tip {
  --_bar: var(--fmt-xlsx);
  --_icon: var(--fmt-xlsx);
}

.doc-callout--info {
  --_bar: var(--fmt-docx);
  --_icon: var(--fmt-docx);
}

.doc-callout--warning {
  --_bar: var(--fmt-pptx);
  --_icon: var(--fmt-pptx);
}

.doc-callout--fmt-docx {
  --_bar: var(--fmt-docx);
  --_icon: var(--fmt-docx);
}

.doc-callout--fmt-xlsx {
  --_bar: var(--fmt-xlsx);
  --_icon: var(--fmt-xlsx);
}

.doc-callout--fmt-pptx {
  --_bar: var(--fmt-pptx);
  --_icon: var(--fmt-pptx);
}

.doc-callout--fmt-pdf {
  --_bar: var(--fmt-pdf);
  --_icon: var(--fmt-pdf);
}

.doc-callout--fmt-ofd {
  --_bar: var(--fmt-ofd);
  --_icon: var(--fmt-ofd);
}

.doc-callout__head {
  display: flex;
  align-items: center;
  gap: 8px;
  margin-bottom: 6px;
}

.doc-callout__icon {
  flex-shrink: 0;
  color: var(--_icon);
}

.doc-callout__title {
  font-size: 14px;
  font-weight: 500;
  line-height: 1.4;
  letter-spacing: -0.01em;
  color: var(--site-text);
}

.doc-callout__body {
  margin: 0;
  font-size: 14.5px;
  line-height: 1.72;
  color: var(--site-text-prose, var(--site-text-secondary));
}

.doc-callout__body :deep(code) {
  padding: 2px 6px;
  border: 0;
  border-radius: 4px;
  background: var(--_inline-code-bg);
  font-family: var(--site-font-mono);
  font-size: 0.86em;
  font-weight: 400;
  color: var(--_inline-code-color);
}

.doc-callout__body :deep(strong) {
  font-weight: 500;
  color: var(--site-text);
}

.doc-callout__body :deep(a) {
  color: var(--_icon);
  text-decoration: underline;
  text-underline-offset: 3px;
}
</style>

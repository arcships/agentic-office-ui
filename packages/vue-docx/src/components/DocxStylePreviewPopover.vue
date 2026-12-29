<template>
  <div
    v-if="open"
    class="docx-style-preview"
    :class="{ 'docx-style-preview--dark': documentTheme === 'dark', 'docx-style-preview--card': cardOnly }"
    :role="cardOnly ? undefined : 'listbox'"
    :aria-label="cardOnly ? undefined : m.docx.stylePreview.label"
    data-testid="docx-style-preview"
    :data-docx-style-preview="true"
    :style="popoverStyle"
    @pointerenter="emit('pointerenter')"
    @pointerleave="emit('pointerleave')"
    @keydown.esc.stop.prevent="emit('close')"
  >
    <template v-if="cardOnly">
      <span class="docx-style-preview__heading">{{ m.docx.stylePreview.cardLabel }}</span>
      <div
        class="docx-style-preview__card"
        :style="cardSurfaceStyle"
        data-testid="docx-style-preview-sample"
      >
        <p class="docx-style-preview__card-name" :style="sampleStyle">
          {{ activeStyle?.name ?? m.docx.stylePreview.normal }}
        </p>
        <p class="docx-style-preview__card-text" :style="cardTextStyle">
          {{ m.docx.stylePreview.cardSample }}
        </p>
      </div>
    </template>
    <template v-else>
    <div class="docx-style-preview__head">
      <span class="docx-style-preview__heading">{{ m.docx.stylePreview.label }}</span>
      <span v-if="activeStyle" class="docx-style-preview__name" data-testid="docx-style-preview-name">
        {{ activeStyle.name }}
      </span>
      <span v-else class="docx-style-preview__name" data-testid="docx-style-preview-name">
        {{ m.docx.stylePreview.normal }}
      </span>
    </div>

    <div
      class="docx-style-preview__sample"
      data-testid="docx-style-preview-sample"
      :style="sampleStyle"
      aria-hidden="true"
    >
      {{ m.docx.stylePreview.sample }}
    </div>

    <div class="docx-style-preview__list">
      <button
        type="button"
        role="option"
        class="docx-style-preview__item"
        :class="{ 'docx-style-preview__item--active': !activeStyle }"
        :aria-selected="!activeStyle"
        data-testid="docx-style-preview-item-normal"
        @pointerenter="emit('hover', undefined)"
        @focus="emit('hover', undefined)"
        @click="emit('select', undefined)"
      >
        {{ m.docx.stylePreview.normal }}
      </button>
      <button
        v-for="style of styles"
        :key="style.id"
        type="button"
        role="option"
        class="docx-style-preview__item"
        :class="{ 'docx-style-preview__item--active': activeStyle?.id === style.id }"
        :aria-selected="activeStyle?.id === style.id"
        :data-docx-style-preview-id="style.id"
        :data-testid="`docx-style-preview-item-${style.id}`"
        :style="itemStyle(style)"
        @pointerenter="emit('hover', style.id)"
        @focus="emit('hover', style.id)"
        @click="emit('select', style.id)"
      >
        {{ style.name }}
      </button>
    </div>
    </template>
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue"
import type { DocxDocumentTheme, ParagraphStyleDefinition } from "@arcships/docx-core"
import { useDocxMessages } from "../i18n"
import { docxStylePreviewCss } from "../composables/docx-style-preview"

const props = withDefaults(
  defineProps<{
    open?: boolean
    /** Render only the 262 px style-preview card, without the picker list. */
    cardOnly?: boolean
    styles: ParagraphStyleDefinition[]
    /** Hovered style; undefined previews the document default ("Normal"). */
    previewStyleId?: string
    documentTheme?: DocxDocumentTheme
    x?: number
    y?: number
  }>(),
  { open: true, cardOnly: false, documentTheme: "light", x: 0, y: 0 }
)

const emit = defineEmits<{
  (event: "hover", styleId: string | undefined): void
  (event: "select", styleId: string | undefined): void
  (event: "close"): void
  (event: "pointerenter"): void
  (event: "pointerleave"): void
}>()

const m = useDocxMessages()

const activeStyle = computed(() =>
  props.styles.find((style) => style.id === props.previewStyleId)
)

const preview = computed(() => docxStylePreviewCss(activeStyle.value, props.documentTheme))
const sampleStyle = computed(() => preview.value.text)
const popoverStyle = computed(() => ({
  position: "fixed" as const,
  left: `${Math.max(0, Math.round(props.x))}px`,
  top: `${Math.max(0, Math.round(props.y))}px`,
  zIndex: 65,
}))
const cardSurfaceStyle = computed(() => props.documentTheme === "dark"
  ? { backgroundColor: "#111827", borderColor: "#374151", color: "#f3f4f6" }
  : { backgroundColor: "#ffffff", borderColor: "#d4d4d8", color: "#111827" })
const cardTextStyle = computed(() => {
  const align = activeStyle.value?.align
  return {
    color: props.documentTheme === "dark" ? "#9ca3af" : "#6b7280",
    textAlign: (align === "center" || align === "right" ? align : align === "both" ? "justify" : "left") as
      | "left"
      | "center"
      | "right"
      | "justify",
  }
})

function itemStyle(style: ParagraphStyleDefinition): Record<string, string | number | undefined> {
  return docxStylePreviewCss(style, props.documentTheme).text
}
</script>

<style scoped>
.docx-style-preview.docx-style-preview--card {
  inline-size: 262px;
  max-block-size: 143px;
  overflow: hidden;
  gap: 0;
  padding: 12px;
  overflow: visible;
}
.docx-style-preview__card {
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  margin-block-start: 8px;
  padding: 8px;
}
.docx-style-preview__card-name {
  font-size: var(--office-text-sm);
  line-height: 1.25;
  margin: 0;
}
.docx-style-preview__card-text {
  font-size: var(--office-text-2xs);
  line-height: 1.4;
  margin: 4px 0 0;
}
.docx-style-preview {
  background: var(--office-panel-surface);
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-lg);
  box-shadow: var(--office-shadow-pop);
  color: var(--office-foreground);
  display: flex;
  flex-direction: column;
  gap: 8px;
  max-height: 22rem;
  overflow: auto;
  padding: 10px;
  width: 16rem;
}
.docx-style-preview__head {
  align-items: baseline;
  display: flex;
  gap: 6px;
}
.docx-style-preview__heading {
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
  text-transform: uppercase;
}
.docx-style-preview__name {
  font-size: var(--office-text-xs);
  font-weight: 600;
}
.docx-style-preview__sample {
  border: var(--office-hairline) dashed var(--office-border);
  border-radius: var(--office-radius-sm);
  font-size: var(--office-text-sm);
  line-height: 1.4;
  padding: 8px;
  white-space: pre-wrap;
  word-break: break-word;
}
.docx-style-preview__list {
  display: flex;
  flex-direction: column;
  gap: 2px;
}
.docx-style-preview__item {
  background: transparent;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-sm);
  color: inherit;
  cursor: pointer;
  overflow: hidden;
  padding: 4px 6px;
  text-align: left;
  text-overflow: ellipsis;
  white-space: nowrap;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}
.docx-style-preview__item:hover,
.docx-style-preview__item--active {
  background: var(--office-app-accent-soft);
  border-color: var(--office-app-accent-ring);
}
.docx-style-preview--dark {
  background: var(--office-panel-surface);
  border-color: var(--office-border);
  color: var(--office-foreground);
}
.docx-style-preview--dark .docx-style-preview__heading {
  color: var(--office-muted-foreground);
}
.docx-style-preview--dark .docx-style-preview__sample {
  border-color: var(--office-border);
}
.docx-style-preview--dark .docx-style-preview__item:hover,
.docx-style-preview--dark .docx-style-preview__item--active {
  background: var(--office-app-accent-soft);
  border-color: var(--office-app-accent-ring);
}
</style>

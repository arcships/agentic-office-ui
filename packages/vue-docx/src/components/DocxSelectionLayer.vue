<template>
  <div
    class="docx-selection-layer"
    data-testid="docx-selection-layer"
    data-docx-pagination-ignore="true"
    aria-hidden="true"
  >
    <div
      v-for="(rect, index) in resolvedRects"
      :key="rect.key ?? `sel-${index}`"
      class="docx-selection-layer__rect"
      :class="{ 'docx-selection-layer__rect--inactive': !active }"
      data-testid="docx-selection-rect"
      :data-docx-selection-index="index"
      :style="rectStyle(rect)"
    />
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue"
import type {
  DocModel,
  DocxRevisionDisplay,
  DocxTextRange,
} from "@arcships/docx-core"
import {
  resolveDocxSelectionRectsFromDom,
  type DocxSelectionRect,
} from "../composables/useDocxCursorAgent"

const props = withDefaults(
  defineProps<{
    /** Pre-computed selection highlight rectangles relative to the surface. */
    rects?: readonly DocxSelectionRect[]
    /** Optional text range to map via `[data-docx-text-start]`/`[data-docx-text-end]`. */
    range?: DocxTextRange
    /** Surface element containing the rendered paragraph/cell hosts. */
    root?: HTMLElement | null
    /** Optional source model used when converting source offsets to display offsets. */
    model?: DocModel
    /** Revision display mode used when mapping `range`. */
    revisionDisplay?: DocxRevisionDisplay
    /** Whether the editor currently holds focus (dims highlight when false). */
    active?: boolean
    /** Whether to add `root.scrollLeft`/`scrollTop` to client rects. */
    useScrollOffset?: boolean
  }>(),
  {
    rects: undefined,
    range: undefined,
    root: null,
    model: undefined,
    revisionDisplay: "inline",
    active: true,
    useScrollOffset: true,
  },
)

const resolvedRects = computed<readonly DocxSelectionRect[]>(() => {
  if (props.rects) return props.rects
  if (props.root && props.range) {
    return resolveDocxSelectionRectsFromDom(
      props.root,
      props.range,
      props.model,
      props.revisionDisplay,
      { useScrollOffset: props.useScrollOffset },
    )
  }
  return []
})

function rectStyle(rect: DocxSelectionRect): Record<string, string> {
  return {
    left: `${rect.x}px`,
    top: `${rect.y}px`,
    width: `${Math.max(1, rect.width)}px`,
    height: `${Math.max(1, rect.height)}px`,
  }
}
</script>

<style scoped>
.docx-selection-layer {
  inset: 0;
  overflow: hidden;
  pointer-events: none;
  position: absolute;
  z-index: 10;
}

.docx-selection-layer__rect {
  background-color: color-mix(in srgb, var(--office-info) 24%, transparent);
  pointer-events: none;
  position: absolute;
}

.docx-selection-layer__rect--inactive {
  background-color: color-mix(
    in srgb,
    var(--office-muted-foreground) 20%,
    transparent
  );
}
</style>

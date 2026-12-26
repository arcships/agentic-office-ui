<template>
  <div
    class="docx-caret-layer"
    data-testid="docx-caret-layer"
    data-docx-pagination-ignore="true"
    aria-hidden="true"
  >
    <div
      v-if="caretVisible"
      class="docx-caret-layer__caret"
      :class="{ 'docx-caret-layer__caret--blink': blink }"
      data-testid="docx-caret"
      :data-docx-caret-x="Math.round(rect!.x)"
      :data-docx-caret-y="Math.round(rect!.y)"
      :data-docx-caret-height="Math.round(rect!.height)"
      :style="caretStyle"
    />
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue"
import type { DocxCaretRect } from "../composables/useDocxCursorAgent"

const props = withDefaults(
  defineProps<{
    /** Active caret rectangle relative to the editor surface. */
    rect?: DocxCaretRect
    /** Whether the caret layer is allowed to display (e.g. false in read-only). */
    visible?: boolean
    /** Whether the editor input currently holds focus. */
    focused?: boolean
    /** Whether the caret should blink when idle. */
    blink?: boolean
    /** Optional CSS colour override; defaults to `--office-primary`. */
    color?: string
  }>(),
  {
    rect: undefined,
    visible: true,
    focused: true,
    blink: true,
    color: undefined,
  },
)

const caretVisible = computed(
  () =>
    props.visible &&
    props.focused &&
    Boolean(props.rect) &&
    Number.isFinite(props.rect!.x) &&
    Number.isFinite(props.rect!.y) &&
    Number.isFinite(props.rect!.height) &&
    props.rect!.height > 0,
)

const caretStyle = computed<Record<string, string>>(() => {
  const rect = props.rect
  if (!rect) return {}
  const style: Record<string, string> = {
    left: `${rect.x}px`,
    top: `${rect.y}px`,
    height: `${Math.max(1, rect.height)}px`,
    width: `${Math.max(1, rect.width ?? 1.5)}px`,
  }
  if (props.color) {
    style.backgroundColor = props.color
  }
  return style
})
</script>

<style scoped>
.docx-caret-layer {
  inset: 0;
  overflow: hidden;
  pointer-events: none;
  position: absolute;
  z-index: 12;
}

.docx-caret-layer__caret {
  background-color: var(--office-primary);
  border-radius: var(--office-radius-xs, 0);
  pointer-events: none;
  position: absolute;
  will-change: opacity;
}

.docx-caret-layer__caret--blink {
  animation: docx-caret-blink 1.06s step-end infinite;
}

@keyframes docx-caret-blink {
  0%,
  49% {
    opacity: 1;
  }

  50%,
  100% {
    opacity: 0;
  }
}
</style>

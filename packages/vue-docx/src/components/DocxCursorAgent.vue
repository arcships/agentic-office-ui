<template>
  <div
    class="docx-cursor-agent"
    data-testid="docx-cursor-agent"
    data-docx-pagination-ignore="true"
  >
    <DocxSelectionLayer
      v-if="showSelection"
      :rects="agent.selectionRects.value"
      :active="agent.isFocused.value"
    />
    <DocxCaretLayer
      v-if="showCaret"
      :rect="agent.caretRect.value"
      :visible="agent.isEditable.value"
      :focused="agent.isFocused.value"
      :blink="blink && !agent.isComposing.value"
    />
    <textarea
      :ref="setTextareaRef"
      class="docx-cursor-agent__input"
      data-testid="docx-cursor-agent-input"
      data-docx-pagination-ignore="true"
      :aria-label="resolvedAriaLabel"
      autocomplete="off"
      autocapitalize="off"
      autocorrect="off"
      spellcheck="false"
      :readonly="!agent.isEditable.value"
      :style="agent.textareaStyle.value"
      @input="agent.handleInput"
      @keydown="agent.handleKeydown"
      @compositionstart="agent.handleCompositionStart"
      @compositionupdate="agent.handleCompositionUpdate"
      @compositionend="agent.handleCompositionEnd"
      @paste="agent.handlePaste"
      @copy="agent.handleCopy"
      @cut="agent.handleCut"
      @focus="agent.handleFocus"
      @blur="agent.handleBlur"
    />
  </div>
</template>

<script setup lang="ts">
import { computed, watch } from "vue"
import type {
  DocxEditorController,
  DocxRevisionDisplay,
} from "@arcships/docx-core"
import { useDocxMessages } from "../i18n"
import DocxCaretLayer from "./DocxCaretLayer.vue"
import DocxSelectionLayer from "./DocxSelectionLayer.vue"
import {
  useDocxCursorAgent,
  type DocxCaretRect,
  type DocxCursorCompositionState,
  type DocxSelectionRect,
} from "../composables/useDocxCursorAgent"

const props = withDefaults(
  defineProps<{
    controller?: DocxEditorController
    surfaceEl?: HTMLElement | null
    editable?: boolean
    readOnly?: boolean
    caretRect?: DocxCaretRect
    selectionRects?: readonly DocxSelectionRect[]
    revisionDisplay?: DocxRevisionDisplay
    useScrollOffset?: boolean
    showCaret?: boolean
    showSelection?: boolean
    blink?: boolean
    ariaLabel?: string
  }>(),
  {
    controller: undefined,
    surfaceEl: null,
    editable: true,
    readOnly: false,
    caretRect: undefined,
    selectionRects: undefined,
    revisionDisplay: "inline",
    useScrollOffset: true,
    showCaret: true,
    showSelection: true,
    blink: true,
    ariaLabel: undefined,
  },
)

const m = useDocxMessages()
const resolvedAriaLabel = computed(() => props.ariaLabel ?? m.value.docx.editor.paragraphText)

const emit = defineEmits<{
  caretChange: [rect: DocxCaretRect | undefined]
  selectionRectsChange: [rects: DocxSelectionRect[]]
  compositionChange: [state: DocxCursorCompositionState]
  focusChange: [focused: boolean]
}>()

const agent = useDocxCursorAgent({
  controller: () => props.controller,
  surfaceEl: () => props.surfaceEl ?? undefined,
  editable: () => props.editable,
  readOnly: () => props.readOnly,
  caretRect: () => props.caretRect,
  selectionRects: () => props.selectionRects,
  revisionDisplay: () => props.revisionDisplay,
  useScrollOffset: props.useScrollOffset,
  onCaretChange: (rect) => emit("caretChange", rect),
  onSelectionRectsChange: (rects) => emit("selectionRectsChange", rects),
  onCompositionChange: (state) => emit("compositionChange", state),
  onFocusChange: (focused) => emit("focusChange", focused),
})

function setTextareaRef(el: unknown): void {
  agent.textareaRef.value =
    el && typeof el === "object" ? (el as HTMLTextAreaElement) : undefined
}

watch(
  () => [
    props.caretRect,
    props.selectionRects,
    props.controller?.activeTextRange,
    props.controller?.model,
    props.surfaceEl,
  ],
  () => {
    agent.syncFromController()
  },
)

defineExpose({
  focus: agent.focus,
  blur: agent.blur,
  syncFromController: agent.syncFromController,
  setCaretRect: agent.setCaretRect,
  setSelectionRects: agent.setSelectionRects,
  textareaRef: agent.textareaRef,
  caretRect: agent.caretRect,
  selectionRects: agent.selectionRects,
  isComposing: agent.isComposing,
  compositionText: agent.compositionText,
  isFocused: agent.isFocused,
  isEditable: agent.isEditable,
})
</script>

<style scoped>
.docx-cursor-agent {
  inset: 0;
  overflow: hidden;
  pointer-events: none;
  position: absolute;
  z-index: 11;
}

.docx-cursor-agent__input {
  border: 0;
  margin: 0;
  opacity: 0;
  outline: none;
  overflow: hidden;
  padding: 0;
  pointer-events: none;
  position: absolute;
  resize: none;
}
</style>

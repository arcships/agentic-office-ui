<template>
  <div
    ref="rootRef"
    :class="['office-region-selector', props.className, { 'is-disabled': props.disabled, 'is-drawing': drawing, 'is-resizing': resizingHandle !== null }]"
    :tabindex="props.disabled ? -1 : 0"
    role="group"
    :aria-label="props.ariaLabel ?? m.vueUi.regionSelector.defaultAriaLabel"
    data-testid="office-region-selector"
    @pointerdown="onPointerDown"
    @pointermove="onPointerMove"
    @pointerup="onPointerUp"
    @pointercancel="cancelDrawing"
    @keydown="onKeydown"
  >
    <div
      v-if="currentRect"
      class="office-region-selector__frame"
      :style="rectStyle(currentRect)"
      data-testid="office-region-frame"
      :aria-label="regionDescription"
      @pointerdown.stop
    >
      <span class="office-region-selector__label">{{ m.vueUi.regionSelector.label }}</span>
      <span
        v-for="handle in handles"
        :key="handle"
        :class="['office-region-selector__handle', `is-${handle}`]"
        :data-handle="handle"
        :data-testid="`office-region-handle-${handle}`"
        role="presentation"
        @pointerdown.stop="onHandlePointerDown(handle, $event)"
      />
    </div>
    <span class="office-region-selector__instructions">
      {{ m.vueUi.regionSelector.instructions }}
    </span>
  </div>
</template>

<script setup lang="ts">
import { computed, ref } from "vue"
import { formatOfficeMessage, normalizedRectFromPoints, resolveOfficeMessages } from "@arcships/office-interaction"
import type { NormalizedPoint, NormalizedRect } from "@arcships/office-interaction"
import type { OfficeRegionSelectorProps } from "../types"
import { useOfficeUiMessages } from "../i18n"

const props = withDefaults(defineProps<OfficeRegionSelectorProps>(), {
  modelValue: null,
  disabled: false,
  minSize: 0.005,
  keyboardStep: 0.01,
  ariaLabel: undefined,
  className: "",
  locale: undefined,
  messages: undefined,
})

const inheritedMessages = useOfficeUiMessages()
const m = computed(() => (props.locale || props.messages)
  ? resolveOfficeMessages(props.locale, props.messages)
  : inheritedMessages.value)

const emit = defineEmits<{
  "update:modelValue": [rect: NormalizedRect | null]
  "selection-start": [point: NormalizedPoint]
  "selection-change": [rect: NormalizedRect]
  "selection-commit": [rect: NormalizedRect]
  "selection-cancel": [rect: NormalizedRect | null]
}>()

const handles = ["nw", "n", "ne", "e", "se", "s", "sw", "w"] as const
type ResizeHandle = (typeof handles)[number]
const rootRef = ref<HTMLElement | null>(null)
const start = ref<NormalizedPoint | null>(null)
const draft = ref<NormalizedRect | null>(null)
const original = ref<NormalizedRect | null>(null)
const resizingHandle = ref<ResizeHandle | null>(null)
const activePointerId = ref<number | null>(null)
const currentRect = computed(() => draft.value ?? props.modelValue ?? null)
const drawing = computed(() => activePointerId.value !== null)
const regionDescription = computed(() => currentRect.value
  ? formatOfficeMessage(m.value.vueUi.regionSelector.description, {
    left: Math.round(currentRect.value.x * 100),
    top: Math.round(currentRect.value.y * 100),
    width: Math.round(currentRect.value.width * 100),
    height: Math.round(currentRect.value.height * 100),
  })
  : m.value.vueUi.regionSelector.noSelection,
)

function clamp(value: number, min = 0, max = 1): number {
  if (!Number.isFinite(value)) return min
  return Math.min(max, Math.max(min, value))
}

function minimumSize(): number {
  return clamp(props.minSize, Number.EPSILON, 1)
}

function pointFromEvent(event: PointerEvent): NormalizedPoint {
  const target = (rootRef.value ?? event.currentTarget) as HTMLElement
  const bounds = target.getBoundingClientRect()
  if (bounds.width <= 0 || bounds.height <= 0) throw new RangeError("region container must have positive dimensions")
  return {
    x: clamp((event.clientX - bounds.left) / bounds.width),
    y: clamp((event.clientY - bounds.top) / bounds.height),
  }
}

function resizedRect(handle: ResizeHandle, base: NormalizedRect, point: NormalizedPoint): NormalizedRect {
  const min = minimumSize()
  let left = base.x
  let top = base.y
  let right = base.x + base.width
  let bottom = base.y + base.height
  if (handle.includes("w")) left = clamp(point.x, 0, Math.max(0, right - min))
  if (handle.includes("e")) right = clamp(point.x, Math.min(1, left + min), 1)
  if (handle.includes("n")) top = clamp(point.y, 0, Math.max(0, bottom - min))
  if (handle.includes("s")) bottom = clamp(point.y, Math.min(1, top + min), 1)
  return {
    x: left,
    y: top,
    width: Math.max(min, right - left),
    height: Math.max(min, bottom - top),
  }
}

function onHandlePointerDown(handle: ResizeHandle, event: PointerEvent): void {
  if (props.disabled || event.button !== 0 || event.isPrimary === false) return
  const base = currentRect.value
  if (!base) return
  resizingHandle.value = handle
  original.value = { ...base }
  draft.value = { ...base }
  start.value = null
  activePointerId.value = event.pointerId
  const captureTarget = (rootRef.value ?? event.currentTarget) as HTMLElement
  captureTarget?.setPointerCapture?.(event.pointerId)
  event.preventDefault()
}

function rectStyle(rect: NormalizedRect): Record<string, string> {
  return {
    left: `${rect.x * 100}%`,
    top: `${rect.y * 100}%`,
    width: `${rect.width * 100}%`,
    height: `${rect.height * 100}%`,
  }
}

function validDraft(point: NormalizedPoint): NormalizedRect | null {
  if (!start.value) return null
  try {
    const rect = normalizedRectFromPoints(start.value, point)
    const minimum = minimumSize()
    return rect.width >= minimum && rect.height >= minimum ? rect : null
  } catch {
    return null
  }
}

function onPointerDown(event: PointerEvent): void {
  if (props.disabled || event.button !== 0 || event.isPrimary === false) return
  const point = pointFromEvent(event)
  start.value = point
  draft.value = null
  original.value = props.modelValue ? { ...props.modelValue } : null
  activePointerId.value = event.pointerId
  ;(event.currentTarget as HTMLElement).setPointerCapture?.(event.pointerId)
  emit("selection-start", point)
  event.preventDefault()
}

function onPointerMove(event: PointerEvent): void {
  if (props.disabled || event.pointerId !== activePointerId.value) return
  if (resizingHandle.value && original.value) {
    const rect = resizedRect(resizingHandle.value, original.value, pointFromEvent(event))
    draft.value = rect
    emit("update:modelValue", rect)
    emit("selection-change", rect)
    return
  }
  if (!start.value) return
  const rect = validDraft(pointFromEvent(event))
  if (!rect) return
  draft.value = rect
  emit("update:modelValue", rect)
  emit("selection-change", rect)
}

function releasePointer(event: PointerEvent): void {
  const target = (rootRef.value ?? event.currentTarget) as HTMLElement
  if (target?.hasPointerCapture?.(event.pointerId)) target.releasePointerCapture?.(event.pointerId)
}

function finishDrawing(): void {
  start.value = null
  draft.value = null
  original.value = null
  resizingHandle.value = null
  activePointerId.value = null
}

function onPointerUp(event: PointerEvent): void {
  if (event.pointerId !== activePointerId.value) return
  releasePointer(event)
  const rect = resizingHandle.value && original.value
    ? resizedRect(resizingHandle.value, original.value, pointFromEvent(event))
    : (validDraft(pointFromEvent(event)) ?? draft.value)
  if (rect) {
    emit("update:modelValue", rect)
    emit("selection-commit", rect)
  } else {
    emit("selection-cancel", original.value)
  }
  finishDrawing()
}

function cancelDrawing(event?: PointerEvent): void {
  if (event && event.pointerId !== activePointerId.value) return
  if (event) releasePointer(event)
  if (activePointerId.value !== null) {
    emit("update:modelValue", original.value)
    emit("selection-cancel", original.value)
  }
  finishDrawing()
}

function updateFromKeyboard(rect: NormalizedRect): void {
  emit("update:modelValue", rect)
  emit("selection-change", rect)
}

function keyboardRect(event: KeyboardEvent, rect: NormalizedRect): NormalizedRect {
  const step = clamp(props.keyboardStep, Number.EPSILON, 1)
  if (event.shiftKey) {
    const widthDelta = event.key === "ArrowRight" ? step : event.key === "ArrowLeft" ? -step : 0
    const heightDelta = event.key === "ArrowDown" ? step : event.key === "ArrowUp" ? -step : 0
    return {
      ...rect,
      width: clamp(rect.width + widthDelta, minimumSize(), 1 - rect.x),
      height: clamp(rect.height + heightDelta, minimumSize(), 1 - rect.y),
    }
  }
  const xDelta = event.key === "ArrowRight" ? step : event.key === "ArrowLeft" ? -step : 0
  const yDelta = event.key === "ArrowDown" ? step : event.key === "ArrowUp" ? -step : 0
  return {
    ...rect,
    x: clamp(rect.x + xDelta, 0, 1 - rect.width),
    y: clamp(rect.y + yDelta, 0, 1 - rect.height),
  }
}

function onKeydown(event: KeyboardEvent): void {
  if (props.disabled) return
  if (event.key === "Escape") {
    event.preventDefault()
    if (drawing.value) cancelDrawing()
    else emit("selection-cancel", currentRect.value)
  } else if (event.key === "Enter" && currentRect.value) {
    event.preventDefault()
    emit("selection-commit", currentRect.value)
  } else if (event.key.startsWith("Arrow") && currentRect.value) {
    event.preventDefault()
    updateFromKeyboard(keyboardRect(event, currentRect.value))
  }
}
</script>

<style scoped>
.office-region-selector {
  cursor: crosshair;
  inset: 0;
  outline: none;
  position: absolute;
  touch-action: none;
  z-index: 25;
}

.office-region-selector.is-disabled {
  cursor: default;
  pointer-events: none;
}

.office-region-selector:focus-visible {
  box-shadow: inset 0 0 0 3px rgb(37 99 235 / 0.75);
}

.office-region-selector__frame {
  background: rgb(37 99 235 / 0.08);
  border: 2px solid #2563eb;
  box-sizing: border-box;
  min-height: 2px;
  min-width: 2px;
  pointer-events: auto;
  position: absolute;
}

.office-region-selector__label {
  background: #1d4ed8;
  border-radius: 3px 3px 0 0;
  bottom: 100%;
  color: #fff;
  font: 600 11px/20px ui-sans-serif, system-ui, sans-serif;
  left: -2px;
  padding: 0 7px;
  position: absolute;
  white-space: nowrap;
}

.office-region-selector__handle {
  background: #fff;
  border: 2px solid #2563eb;
  border-radius: 50%;
  box-sizing: border-box;
  height: 10px;
  pointer-events: auto;
  position: absolute;
  touch-action: none;
  transform: translate(-50%, -50%);
  width: 10px;
}

.office-region-selector__handle::after {
  content: "";
  inset: -6px;
  position: absolute;
}

.office-region-selector__handle.is-nw { cursor: nwse-resize; left: 0; top: 0; }
.office-region-selector__handle.is-n { cursor: ns-resize; left: 50%; top: 0; }
.office-region-selector__handle.is-ne { cursor: nesw-resize; left: 100%; top: 0; }
.office-region-selector__handle.is-e { cursor: ew-resize; left: 100%; top: 50%; }
.office-region-selector__handle.is-se { cursor: nwse-resize; left: 100%; top: 100%; }
.office-region-selector__handle.is-s { cursor: ns-resize; left: 50%; top: 100%; }
.office-region-selector__handle.is-sw { cursor: nesw-resize; left: 0; top: 100%; }
.office-region-selector__handle.is-w { cursor: ew-resize; left: 0; top: 50%; }

.office-region-selector__instructions {
  height: 1px;
  margin: -1px;
  overflow: hidden;
  padding: 0;
  position: absolute;
  width: 1px;
  clip: rect(0 0 0 0);
  clip-path: inset(50%);
  white-space: nowrap;
}
</style>

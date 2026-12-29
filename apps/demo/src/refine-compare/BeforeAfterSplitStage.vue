<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref } from "vue"

export type CompareMode = "split" | "after" | "before"
export type RefineBreakpoint = "desktop" | "tablet" | "mobile"

const props = withDefaults(defineProps<{
  mode: CompareMode
  splitPct: number
  viewportWidth: number | null
  viewportHeight: number | null
  isDark: boolean
  beforeLabel?: string
  afterLabel?: string
}>(), {
  beforeLabel: "BEFORE · 当前线上",
  afterLabel: "AFTER · GenOffice × Kubai v2",
})

const emit = defineEmits<{
  (e: "update:splitPct", value: number): void
}>()

const outerRef = ref<HTMLElement | null>(null)
const stageRef = ref<HTMLElement | null>(null)
const availableWidth = ref(1440)
const isDragging = ref(false)

let ro: ResizeObserver | undefined
onMounted(() => {
  const el = outerRef.value
  if (!el) return
  availableWidth.value = el.clientWidth || 1440
  ro = new ResizeObserver(() => {
    availableWidth.value = el.clientWidth || 1440
  })
  ro.observe(el)
})
onBeforeUnmount(() => ro?.disconnect())

const stageWidth = computed(() => props.viewportWidth ?? Math.max(320, availableWidth.value))
const stageHeight = computed(() => props.viewportHeight ?? 680)
const isPhoneFrame = computed(() => props.viewportWidth !== null && props.viewportWidth <= 440)
const isTabletFrame = computed(() => props.viewportWidth !== null && props.viewportWidth > 440 && props.viewportWidth <= 960)

const breakpoint = computed<RefineBreakpoint>(() => {
  if (stageWidth.value <= 640) return "mobile"
  if (stageWidth.value <= 960) return "tablet"
  return "desktop"
})

const scale = computed(() => {
  if (!props.viewportWidth) return 1
  const pad = isPhoneFrame.value ? 32 : 24
  const maxW = Math.max(300, availableWidth.value - pad)
  return Math.min(1, maxW / props.viewportWidth)
})

const outerHeightStyle = computed(() => ({
  minHeight: `${Math.round(stageHeight.value * scale.value) + (isPhoneFrame.value ? 52 : isTabletFrame.value ? 30 : 0)}px`,
}))

const stageTransformStyle = computed(() => ({
  width: `${stageWidth.value}px`,
  height: `${stageHeight.value}px`,
  transform: scale.value < 1 ? `scale(${scale.value})` : undefined,
  transformOrigin: "top center",
}))

const clampedPct = computed(() => Math.max(0, Math.min(100, props.splitPct)))
const afterClipStyle = computed(() =>
  props.mode === "split"
    ? { clipPath: `inset(0 0 0 ${clampedPct.value}%)` }
    : undefined,
)

function updateFromClientX(clientX: number): void {
  const el = stageRef.value
  if (!el) return
  const rect = el.getBoundingClientRect()
  if (rect.width <= 0) return
  const pct = ((clientX - rect.left) / rect.width) * 100
  emit("update:splitPct", Math.round(Math.max(0, Math.min(100, pct)) * 10) / 10)
}

function onPointerDown(event: PointerEvent): void {
  if (props.mode !== "split") return
  isDragging.value = true
  ;(event.currentTarget as HTMLElement)?.setPointerCapture?.(event.pointerId)
  updateFromClientX(event.clientX)
}

function onPointerMove(event: PointerEvent): void {
  if (!isDragging.value) return
  updateFromClientX(event.clientX)
}

function onPointerUp(): void {
  isDragging.value = false
}

function onKeydown(event: KeyboardEvent): void {
  if (props.mode !== "split") return
  const step = event.shiftKey ? 5 : 1
  if (event.key === "ArrowLeft") {
    event.preventDefault()
    emit("update:splitPct", Math.max(0, Math.round(clampedPct.value - step)))
  } else if (event.key === "ArrowRight") {
    event.preventDefault()
    emit("update:splitPct", Math.min(100, Math.round(clampedPct.value + step)))
  } else if (event.key === "Home") {
    event.preventDefault()
    emit("update:splitPct", 0)
  } else if (event.key === "End") {
    event.preventDefault()
    emit("update:splitPct", 100)
  }
}
</script>

<template>
  <div
    ref="outerRef"
    class="split-outer"
    :class="{
      'split-outer--dark': isDark,
      'split-outer--framed': isPhoneFrame || isTabletFrame,
    }"
    :style="outerHeightStyle"
  >
    <div v-if="isPhoneFrame || isTabletFrame" class="split-frame-caption">
      <span class="split-frame-dot" />
      <span>{{ isPhoneFrame ? `${stageWidth} × 844 · 移动端容器` : `${stageWidth} × 1024 · 平板端容器` }}</span>
      <span class="split-frame-bp">{{ breakpoint === 'mobile' ? 'Mobile ≤640px' : 'Tablet 641–960px' }}</span>
    </div>

    <div
      class="split-bezel"
      :class="{
        'split-bezel--phone': isPhoneFrame,
        'split-bezel--tablet': isTabletFrame,
      }"
    >
      <div
        ref="stageRef"
        class="split-stage"
        :class="{
          'split-stage--dragging': isDragging,
          'split-stage--phone': isPhoneFrame,
        }"
        :style="stageTransformStyle"
        :data-refine-bp="breakpoint"
        data-testid="refine-split-stage"
      >
        <!-- Layer 1: BEFORE (real production component) -->
        <div
          v-show="mode !== 'after'"
          class="split-layer split-layer--before"
          data-testid="refine-before-layer"
        >
          <slot name="before" :bp="breakpoint" :stage-width="stageWidth" />
        </div>

        <!-- Layer 2: AFTER (Refined v2 interactive mock) -->
        <div
          v-show="mode !== 'before'"
          class="split-layer split-layer--after"
          :style="afterClipStyle"
          data-testid="refine-after-layer"
        >
          <slot name="after" :bp="breakpoint" :stage-width="stageWidth" />
        </div>

        <!-- Vertical Split Slider Handle -->
        <div
          v-if="mode === 'split'"
          class="split-divider"
          :style="{ left: `${clampedPct}%` }"
          role="slider"
          tabindex="0"
          aria-label="像素对比垂直滑杆"
          :aria-valuemin="0"
          :aria-valuemax="100"
          :aria-valuenow="Math.round(clampedPct)"
          data-testid="refine-split-handle"
          @pointerdown="onPointerDown"
          @pointermove="onPointerMove"
          @pointerup="onPointerUp"
          @pointercancel="onPointerUp"
          @dblclick="emit('update:splitPct', 50)"
          @keydown="onKeydown"
        >
          <div class="split-divider__line" />
          <div
            class="split-divider__knob"
            :class="{ 'split-divider__knob--compact': isPhoneFrame }"
            title="拖拽对比（双击复位 50%，←/→ 微调 1%）"
          >
            <span class="split-divider__arrows">{{ isPhoneFrame ? `${Math.round(clampedPct)}%` : `‹ ${Math.round(clampedPct)}% ›` }}</span>
          </div>
        </div>
      </div>
      <div v-if="isPhoneFrame" class="split-phone-home" aria-hidden="true" />
    </div>
  </div>
</template>

<style scoped>
.split-outer {
  width: 100%;
  display: flex;
  flex-direction: column;
  justify-content: flex-start;
  align-items: center;
  overflow: hidden;
  background: #e2e5ea;
  border-radius: 12px;
  box-shadow: 0 2px 12px rgb(0 0 0 / 8%), 0 0 0 0.5px rgb(0 0 0 / 10%);
}
.split-outer--framed {
  padding: 12px 10px 18px;
  gap: 8px;
  background: radial-gradient(circle at top, #edf0f5, #dce0e7);
}
.split-outer--dark {
  background: #111214;
  box-shadow: 0 4px 20px rgb(0 0 0 / 45%), 0 0 0 0.5px rgb(255 255 255 / 12%);
}
.split-outer--dark.split-outer--framed {
  background: radial-gradient(circle at top, #1b1e24, #0f1115);
}
.split-frame-caption {
  display: inline-flex;
  align-items: center;
  gap: 7px;
  padding: 3px 10px;
  border-radius: 999px;
  background: rgb(255 255 255 / 78%);
  color: #374151;
  font-size: 11px;
  font-weight: 600;
  border: 0.5px solid rgb(0 0 0 / 11%);
}
.split-outer--dark .split-frame-caption {
  background: rgb(35 37 40 / 88%);
  color: #e6e8eb;
  border-color: rgb(255 255 255 / 12%);
}
.split-frame-dot {
  width: 7px;
  height: 7px;
  border-radius: 50%;
  background: #2563eb;
}
.split-frame-bp {
  padding: 1px 6px;
  border-radius: 999px;
  background: #eff6ff;
  color: #2563eb;
  font-size: 10px;
  font-family: ui-monospace, monospace;
}
.split-outer--dark .split-frame-bp {
  background: rgb(37 99 235 / 24%);
  color: #93c5fd;
}
.split-bezel {
  display: flex;
  flex-direction: column;
  align-items: center;
  width: 100%;
}
.split-bezel--phone {
  width: auto;
  padding: 10px 8px 8px;
  border-radius: 30px;
  background: #1b1d21;
  box-shadow: 0 20px 50px rgb(0 0 0 / 28%), 0 0 0 2px #363a42;
}
.split-bezel--tablet {
  width: auto;
  padding: 8px;
  border-radius: 20px;
  background: #23262d;
  box-shadow: 0 18px 44px rgb(0 0 0 / 24%), 0 0 0 2px #3b4049;
}
.split-phone-home {
  width: 112px;
  height: 4px;
  margin-top: 7px;
  border-radius: 999px;
  background: rgb(255 255 255 / 45%);
}
.split-stage {
  position: relative;
  flex: 0 0 auto;
  overflow: hidden;
  background: #ffffff;
  border-radius: 10px;
}
.split-stage--phone {
  border-radius: 22px;
}
.split-outer--dark .split-stage {
  background: #18191b;
}
.split-stage--dragging {
  user-select: none;
  cursor: ew-resize;
}
.split-layer {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  overflow: hidden;
}
.split-layer--before {
  z-index: 1;
}
.split-layer--after {
  z-index: 2;
}
.split-divider {
  position: absolute;
  top: 0;
  bottom: 0;
  width: 28px;
  margin-left: -14px;
  z-index: 50;
  cursor: ew-resize;
  outline: none;
  display: flex;
  align-items: center;
  justify-content: center;
  touch-action: none;
}
.split-divider__line {
  position: absolute;
  top: 0;
  bottom: 0;
  left: 50%;
  width: 2px;
  margin-left: -1px;
  background: #2563eb;
  box-shadow: 0 0 0 1px rgb(255 255 255 / 85%), 0 0 12px rgb(37 99 235 / 45%);
}
.split-divider__knob {
  position: relative;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  height: 28px;
  min-width: 64px;
  padding: 0 9px;
  border-radius: 999px;
  background: #2563eb;
  color: #ffffff;
  font-size: 11px;
  font-weight: 700;
  white-space: nowrap;
  border: 2px solid #ffffff;
  box-shadow: 0 6px 20px rgb(0 0 0 / 28%);
  transition: transform 120ms ease;
}
.split-divider__knob--compact {
  min-width: 44px;
  height: 24px;
  padding: 0 7px;
  font-size: 10px;
}
.split-divider:hover .split-divider__knob,
.split-divider:focus-visible .split-divider__knob {
  transform: scale(1.06);
}
.split-divider:focus-visible .split-divider__knob {
  box-shadow: 0 0 0 4px rgb(37 99 235 / 35%), 0 6px 20px rgb(0 0 0 / 28%);
}
.split-divider__arrows {
  font-size: 11px;
  line-height: 1;
  letter-spacing: 0.02em;
  font-variant-numeric: tabular-nums;
}
</style>

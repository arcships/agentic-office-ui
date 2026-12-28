<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"

const props = withDefaults(
  defineProps<{
    /** Container element containing one or more `.docx-page-surface` nodes. */
    surfaceEl?: HTMLElement | null
    /** Unit count labels displayed across the page width (default 15 cm ticks). */
    tickCount?: number
  }>(),
  {
    surfaceEl: null,
    tickCount: 15,
  },
)

const rulerRef = ref<HTMLElement | null>(null)
const trackLeft = ref<number | null>(null)
const trackWidth = ref<number | null>(null)
const marginLeftPct = ref(11.7)
const marginRightPct = ref(11.7)
const hasMeasuredPage = ref(false)

let resizeObserver: ResizeObserver | undefined
let mutationObserver: MutationObserver | undefined
let observedSurface: HTMLElement | null = null
let observedPage: HTMLElement | null = null
let rafId = 0

function syncRulerToPaper(): void {
  const rulerEl = rulerRef.value
  const surfaceEl = props.surfaceEl
  if (!rulerEl || !surfaceEl || typeof surfaceEl.querySelectorAll !== "function") {
    return
  }
  const rulerRect = rulerEl.getBoundingClientRect?.()
  if (!rulerRect || rulerRect.width <= 0) return

  const pages = surfaceEl.querySelectorAll<HTMLElement>(".docx-page-surface")
  let matchedPage: HTMLElement | null = null
  let pageRect: DOMRect | null = null
  for (const page of pages) {
    const rect = page.getBoundingClientRect?.()
    if (rect && rect.width > 100) {
      matchedPage = page
      pageRect = rect
      break
    }
  }
  if (!matchedPage || !pageRect) {
    if (observedPage && typeof resizeObserver?.unobserve === "function") {
      resizeObserver.unobserve(observedPage)
    }
    observedPage = null
    hasMeasuredPage.value = false
    return
  }

  if (matchedPage !== observedPage) {
    if (observedPage && typeof resizeObserver?.unobserve === "function") {
      resizeObserver.unobserve(observedPage)
    }
    observedPage = matchedPage
    if (resizeObserver && typeof resizeObserver.observe === "function") {
      resizeObserver.observe(matchedPage)
    }
  }

  // Divide by any CSS transform scale applied by an ancestor wrapper (e.g. split preview).
  const scaleX = rulerEl.offsetWidth > 0 ? rulerRect.width / rulerEl.offsetWidth : 1
  const safeScale = scaleX > 0 && Number.isFinite(scaleX) ? scaleX : 1
  trackLeft.value = Number(((pageRect.left - rulerRect.left) / safeScale).toFixed(2))
  trackWidth.value = Number((pageRect.width / safeScale).toFixed(2))

  if (typeof getComputedStyle === "function" && matchedPage.offsetWidth > 0) {
    const computed = getComputedStyle(matchedPage)
    const padL = Number.parseFloat(computed.paddingLeft || "0")
    const padR = Number.parseFloat(computed.paddingRight || "0")
    if (Number.isFinite(padL) && padL >= 0) {
      marginLeftPct.value = Math.max(0, Math.min(40, Number(((padL / matchedPage.offsetWidth) * 100).toFixed(2))))
    }
    if (Number.isFinite(padR) && padR >= 0) {
      marginRightPct.value = Math.max(0, Math.min(40, Number(((padR / matchedPage.offsetWidth) * 100).toFixed(2))))
    }
  }

  hasMeasuredPage.value = true
}

function scheduleSync(): void {
  if (typeof requestAnimationFrame !== "function") {
    syncRulerToPaper()
    return
  }
  if (rafId && typeof cancelAnimationFrame === "function") {
    cancelAnimationFrame(rafId)
  }
  rafId = requestAnimationFrame(() => {
    rafId = 0
    syncRulerToPaper()
  })
}

function detachSurfaceObservers(): void {
  mutationObserver?.disconnect()
  mutationObserver = undefined
  if (observedPage && typeof resizeObserver?.unobserve === "function") {
    resizeObserver.unobserve(observedPage)
  }
  observedPage = null
  if (observedSurface && typeof observedSurface.removeEventListener === "function") {
    observedSurface.removeEventListener("scroll", scheduleSync, true)
    if (typeof resizeObserver?.unobserve === "function") {
      resizeObserver.unobserve(observedSurface)
    }
  }
  observedSurface = null
}

function attachSurfaceObservers(surfaceEl: HTMLElement | null | undefined): void {
  detachSurfaceObservers()
  if (!surfaceEl) return
  observedSurface = surfaceEl
  if (typeof surfaceEl.addEventListener === "function") {
    surfaceEl.addEventListener("scroll", scheduleSync, { capture: true, passive: true })
  }
  if (resizeObserver && typeof resizeObserver.observe === "function") {
    resizeObserver.observe(surfaceEl)
  }
  if (typeof MutationObserver !== "undefined") {
    mutationObserver = new MutationObserver(scheduleSync)
    mutationObserver.observe(surfaceEl, {
      childList: true,
      subtree: true,
      attributes: true,
      attributeFilter: ["style", "class"],
    })
  }
  void nextTick(scheduleSync)
}

const trackStyle = computed<Record<string, string | undefined>>(() => {
  const rightStop = Math.max(marginLeftPct.value, 100 - marginRightPct.value)
  const marginBg = "var(--office-ruler-margin-bg, color-mix(in oklab, var(--office-border) 55%, var(--office-chrome-bg)))"
  const bg = `linear-gradient(to right, ${marginBg} 0%, ${marginBg} ${marginLeftPct.value}%, var(--office-panel-surface, var(--office-background)) ${marginLeftPct.value}%, var(--office-panel-surface, var(--office-background)) ${rightStop}%, ${marginBg} ${rightStop}%, ${marginBg} 100%)`
  if (trackLeft.value === null || trackWidth.value === null) {
    return {
      left: "50%",
      width: "min(680px, calc(100% - 32px))",
      transform: "translateX(-50%)",
      paddingLeft: `${marginLeftPct.value}%`,
      paddingRight: `${marginRightPct.value}%`,
      background: bg,
    }
  }
  return {
    left: `${trackLeft.value}px`,
    width: `${trackWidth.value}px`,
    paddingLeft: `${marginLeftPct.value}%`,
    paddingRight: `${marginRightPct.value}%`,
    background: bg,
  }
})

const ticks = computed(() =>
  Array.from({ length: Math.max(1, props.tickCount) + 1 }, (_, index) => index),
)

watch(
  () => props.surfaceEl,
  (el) => attachSurfaceObservers(el),
  { immediate: true },
)

onMounted(() => {
  if (typeof ResizeObserver !== "undefined") {
    resizeObserver = new ResizeObserver(scheduleSync)
    if (rulerRef.value) resizeObserver.observe(rulerRef.value)
    if (props.surfaceEl) resizeObserver.observe(props.surfaceEl)
  }
  if (props.surfaceEl) {
    attachSurfaceObservers(props.surfaceEl)
  }
  void nextTick(scheduleSync)
})

onBeforeUnmount(() => {
  if (rafId && typeof cancelAnimationFrame === "function") {
    cancelAnimationFrame(rafId)
    rafId = 0
  }
  detachSurfaceObservers()
  resizeObserver?.disconnect?.()
  resizeObserver = undefined
})

defineExpose({
  sync: syncRulerToPaper,
})
</script>

<template>
  <div
    ref="rulerRef"
    class="docx-horizontal-ruler"
    data-testid="docx-horizontal-ruler"
    :data-ruler-synced="hasMeasuredPage ? 'true' : 'false'"
    aria-hidden="true"
  >
    <div
      class="docx-horizontal-ruler__track"
      data-testid="docx-horizontal-ruler-track"
      :style="trackStyle"
    >
      <span
        v-for="tick in ticks"
        :key="tick"
        class="docx-horizontal-ruler__tick"
      >
        <i class="docx-horizontal-ruler__label">{{ tick }}</i>
      </span>
    </div>
  </div>
</template>

<style scoped>
.docx-horizontal-ruler {
  position: relative;
  flex: 0 0 24px;
  block-size: 24px;
  overflow: hidden;
  border-block-end: var(--office-hairline) solid var(--office-chrome-rule, var(--office-border));
  background: var(--office-chrome-bg, var(--office-background));
  user-select: none;
}

.docx-horizontal-ruler__track {
  position: absolute;
  inset-block: 0;
  box-sizing: border-box;
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  border-inline: var(--office-hairline) solid var(--office-border-strong, var(--office-border));
}

.docx-horizontal-ruler__tick {
  position: relative;
  inline-size: var(--office-hairline);
  block-size: 6px;
  background: var(--office-border-strong, var(--office-border));
}

.docx-horizontal-ruler__label {
  position: absolute;
  inset-block-start: -12px;
  inset-inline-start: 50%;
  translate: -50% 0;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
  font-style: normal;
  line-height: 1;
  white-space: nowrap;
}

@container docx-shell (max-width: 640px) {
  .docx-horizontal-ruler {
    display: none;
  }
}

@media print {
  .docx-horizontal-ruler {
    display: none !important;
  }
}
</style>

import { computed, onBeforeUnmount, onMounted, ref, watch, type Ref } from "vue"
import { MM_TO_PX_96, type OfdPage } from "@arcships/ofd-core"
import type { OfficeInspectorPresentation } from "@arcships/vue-ui"

export type OfdBreakpoint = "desktop" | "tablet" | "mobile"

export interface UseOfdViewportOptions {
  shellRef: Ref<HTMLElement | null>
  canvasScrollRef: Ref<HTMLElement | null>
  activePage: Ref<OfdPage | null>
  initialZoom: () => number
  fitWidthByDefault: () => boolean
  onBreakpointChange?: (bp: OfdBreakpoint, prev: OfdBreakpoint) => void
}

const MIN_ZOOM_PCT = 30
const MAX_ZOOM_PCT = 300
const DEFAULT_PAGE_WIDTH_MM = 210

function clampZoomPct(pct: number): number {
  return Math.max(MIN_ZOOM_PCT, Math.min(MAX_ZOOM_PCT, Math.round(pct)))
}

export function useOfdViewport(options: UseOfdViewportOptions) {
  const shellWidth = ref(0)
  const canvasWidth = ref(0)
  const zoomMode = ref<"fit-width" | "manual">(
    options.fitWidthByDefault() ? "fit-width" : "manual",
  )
  const manualZoomPct = ref(clampZoomPct(options.initialZoom() * 100))

  let lastMeasuredBp: OfdBreakpoint | null = null
  let shellObserver: ResizeObserver | null = null
  let canvasObserver: ResizeObserver | null = null

  const breakpoint = computed<OfdBreakpoint>(() => {
    const w = shellWidth.value
    if (w <= 0) return "desktop"
    if (w <= 640) return "mobile"
    if (w <= 960) return "tablet"
    return "desktop"
  })

  const isMobile = computed(() => breakpoint.value === "mobile")
  const isDesktop = computed(() => breakpoint.value === "desktop")

  const inspectorPresentation = computed<OfficeInspectorPresentation>(() => {
    if (breakpoint.value === "mobile") return "bottom-sheet"
    if (breakpoint.value === "tablet") return "overlay-right"
    return "docked"
  })

  const fitZoomPct = computed(() => {
    const page = options.activePage.value
    const naturalWidth = (page?.widthMm || DEFAULT_PAGE_WIDTH_MM) * MM_TO_PX_96
    if (naturalWidth <= 0) return 100
    if (canvasWidth.value <= 0) return clampZoomPct(options.initialZoom() * 100)
    const pad = isMobile.value ? 20 : 36
    const available = Math.max(120, canvasWidth.value - pad)
    // Unlocked dynamic fit-width calculation (no frozen mobile cap).
    return Math.max(MIN_ZOOM_PCT, Math.min(200, Math.floor((available / naturalWidth) * 100)))
  })

  const effectiveZoomPct = computed(() =>
    zoomMode.value === "fit-width" ? fitZoomPct.value : manualZoomPct.value,
  )

  const zoom = computed(() => Math.round(effectiveZoomPct.value) / 100)

  function measureShell(): void {
    const el = options.shellRef.value
    if (!el || el.clientWidth <= 0) return
    shellWidth.value = el.clientWidth
    const nextBp = breakpoint.value
    if (lastMeasuredBp !== nextBp) {
      const prev = lastMeasuredBp ?? "desktop"
      lastMeasuredBp = nextBp
      options.onBreakpointChange?.(nextBp, prev)
    }
  }

  function measureCanvas(): void {
    const el = options.canvasScrollRef.value
    if (!el || el.clientWidth <= 0) return
    canvasWidth.value = el.clientWidth
  }

  function bindShellObserver(el: HTMLElement | null): void {
    shellObserver?.disconnect()
    shellObserver = null
    if (!el || typeof ResizeObserver === "undefined") return
    shellObserver = new ResizeObserver(measureShell)
    shellObserver.observe(el)
    measureShell()
  }

  function bindCanvasObserver(el: HTMLElement | null): void {
    canvasObserver?.disconnect()
    canvasObserver = null
    if (!el || typeof ResizeObserver === "undefined") return
    canvasObserver = new ResizeObserver(measureCanvas)
    canvasObserver.observe(el)
    measureCanvas()
  }

  onMounted(() => {
    bindShellObserver(options.shellRef.value)
    bindCanvasObserver(options.canvasScrollRef.value)
  })

  onBeforeUnmount(() => {
    shellObserver?.disconnect()
    canvasObserver?.disconnect()
    shellObserver = null
    canvasObserver = null
  })

  watch(options.shellRef, (el) => bindShellObserver(el))
  watch(options.canvasScrollRef, (el) => bindCanvasObserver(el))

  function setZoomPct(pct: number): void {
    zoomMode.value = "manual"
    manualZoomPct.value = clampZoomPct(pct)
  }

  function zoomIn(): void {
    const base = effectiveZoomPct.value
    setZoomPct(base + 15)
  }

  function zoomOut(): void {
    const base = effectiveZoomPct.value
    setZoomPct(base - 15)
  }

  function resetZoom(): void {
    setZoomPct(100)
  }

  function fitWidth(): void {
    zoomMode.value = "fit-width"
    measureCanvas()
  }

  function cycleZoomPreset(): void {
    if (zoomMode.value === "fit-width") {
      setZoomPct(100)
    } else if (manualZoomPct.value < 180) {
      setZoomPct(200)
    } else {
      fitWidth()
    }
  }

  return {
    breakpoint,
    isMobile,
    isDesktop,
    inspectorPresentation,
    canvasWidth,
    fitZoomPct,
    zoomMode,
    effectiveZoomPct,
    zoom,
    setZoomPct,
    zoomIn,
    zoomOut,
    resetZoom,
    fitWidth,
    cycleZoomPreset,
    measureCanvas,
  }
}

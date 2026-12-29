import { onScopeDispose, ref, watch, type Ref } from "vue"

/** How often the presenter clock refreshes the elapsed-time readout. */
const PRESENTER_TICK_MS = 500

/** `mm:ss`, or `h:mm:ss` once a talk runs past the hour. */
export function formatPptxPresenterElapsed(elapsedMs: number): string {
  const safe = Number.isFinite(elapsedMs) ? Math.max(0, elapsedMs) : 0
  const totalSeconds = Math.floor(safe / 1_000)
  const seconds = totalSeconds % 60
  const minutes = Math.floor(totalSeconds / 60) % 60
  const hours = Math.floor(totalSeconds / 3_600)
  const pad = (value: number) => String(value).padStart(2, "0")
  return hours > 0 ? `${hours}:${pad(minutes)}:${pad(seconds)}` : `${pad(minutes)}:${pad(seconds)}`
}

/**
 * Elapsed presentation time for the presenter view.
 *
 * The clock starts when `active` turns true, resets to `00:00` when it turns
 * false, and is released with the owning effect scope, so leaving presentation
 * mode never leaves an interval running.
 */
export function usePptxPresenterClock(active: () => boolean): Ref<number> {
  const elapsed = ref(0)
  let startedAt: number | null = null
  let handle: ReturnType<typeof setInterval> | null = null

  const clearTimer = () => {
    if (handle === null) return
    clearInterval(handle)
    handle = null
  }
  const stop = () => {
    clearTimer()
    startedAt = null
    elapsed.value = 0
  }
  const start = () => {
    clearTimer()
    startedAt = Date.now()
    elapsed.value = 0
    if (typeof setInterval !== "function") return
    handle = setInterval(() => {
      if (startedAt !== null) elapsed.value = Date.now() - startedAt
    }, PRESENTER_TICK_MS)
  }

  watch(active, (value) => {
    if (value) start()
    else stop()
  }, { flush: "sync", immediate: true })
  onScopeDispose(stop)

  return elapsed
}

export interface PptxPresenterTimer {
  readonly elapsedMs: Ref<number>
  readonly running: Ref<boolean>
  readonly startedAtMs: Ref<number>
  pause(): void
  resume(): void
  toggle(): void
  reset(): void
}

/**
 * Shared presenter timer with pause/resume/reset built on a single interval.
 * Used by `PptxViewer` so the top studio bar pill and the presenter rail stay
 * synchronized without creating duplicate timers.
 */
export function usePptxPresenterTimer(
  active: () => boolean,
  counting: () => boolean = active,
): PptxPresenterTimer {
  const elapsedMs = ref(0)
  const running = ref(true)
  const startedAtMs = ref(Date.now())
  let accumMs = 0
  let segmentStart: number | null = null
  let handle: ReturnType<typeof setInterval> | null = null

  const syncElapsed = () => {
    if (segmentStart !== null) {
      elapsedMs.value = accumMs + Math.max(0, Date.now() - segmentStart)
    } else {
      elapsedMs.value = accumMs
    }
  }

  const clearTimer = () => {
    if (handle === null) return
    clearInterval(handle)
    handle = null
  }

  const stop = () => {
    clearTimer()
    accumMs = 0
    segmentStart = null
    elapsedMs.value = 0
    running.value = true
  }

  const start = () => {
    clearTimer()
    const now = Date.now()
    startedAtMs.value = now
    accumMs = 0
    elapsedMs.value = 0
    running.value = true
    segmentStart = counting() ? now : null
    if (typeof setInterval !== "function") return
    handle = setInterval(() => {
      if (!active()) return
      if (running.value && counting()) {
        if (segmentStart === null) segmentStart = Date.now()
        syncElapsed()
      } else if (segmentStart !== null) {
        accumMs += Math.max(0, Date.now() - segmentStart)
        segmentStart = null
        elapsedMs.value = accumMs
      }
    }, PRESENTER_TICK_MS)
  }

  const pause = () => {
    if (!running.value) return
    if (segmentStart !== null) {
      accumMs += Math.max(0, Date.now() - segmentStart)
      segmentStart = null
    }
    running.value = false
    elapsedMs.value = accumMs
  }

  const resume = () => {
    if (running.value) return
    running.value = true
    if (active() && counting()) segmentStart = Date.now()
    syncElapsed()
  }

  const toggle = () => {
    if (running.value) pause()
    else resume()
  }

  const reset = () => {
    accumMs = 0
    elapsedMs.value = 0
    const now = Date.now()
    startedAtMs.value = now
    segmentStart = active() && running.value && counting() ? now : null
  }

  watch(active, (value) => {
    if (value) start()
    else stop()
  }, { flush: "sync", immediate: true })

  watch(counting, (isCounting) => {
    if (!active() || !running.value) return
    if (isCounting) {
      if (segmentStart === null) segmentStart = Date.now()
    } else if (segmentStart !== null) {
      accumMs += Math.max(0, Date.now() - segmentStart)
      segmentStart = null
      elapsedMs.value = accumMs
    }
  }, { flush: "sync" })

  onScopeDispose(stop)

  return { elapsedMs, running, startedAtMs, pause, resume, toggle, reset }
}

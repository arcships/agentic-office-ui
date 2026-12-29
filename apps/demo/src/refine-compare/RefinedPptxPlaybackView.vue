<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { PptxViewer } from "@arcships/vue-pptx"
import type { PptxPreviewDocument } from "@arcships/pptx-core"
import type { PptxPlaybackSnapshot } from "@arcships/pptx-core/browser"
import type { RefineBreakpoint } from "./BeforeAfterSplitStage.vue"
import KubaiIcon from "./KubaiIcon.vue"
import RefinedInspectorPane, { type InspectorPresentation } from "./RefinedInspectorPane.vue"

const props = withDefaults(defineProps<{
  source: File | null
  fileName?: string
  bp: RefineBreakpoint
  reduceMotion?: boolean
  initialSlide?: number
  showExit?: boolean
}>(), {
  fileName: "deck-structure.pptx",
  reduceMotion: false,
  initialSlide: 0,
  showExit: true,
})

const emit = defineEmits<{
  (e: "exit"): void
  (e: "slideChange", index: number): void
}>()

interface PptxViewerExposed {
  next: () => Promise<void> | void
  previous: () => Promise<void> | void
  play: () => Promise<void> | void
  pause: () => Promise<void> | void
  resume: () => Promise<void> | void
  reset: () => Promise<void> | void
  goToSlide: (index: number) => Promise<void> | void
  enterFullscreen: () => Promise<void> | void
}

interface InkStroke {
  color: string
  points: string
}

const rootRef = ref<HTMLElement | null>(null)
const viewerRef = ref<PptxViewerExposed | null>(null)
const inkSvgRef = ref<SVGSVGElement | null>(null)

const activeIndex = ref(props.initialSlide)
const slideCount = ref(3)
const slideNotes = ref<string[]>([])
const playbackStatus = ref<string>("ready")
const isPlaying = ref(false)
const laserOn = ref(false)
const laserPos = ref({ x: 50, y: 50, visible: false })
const penOn = ref(false)
const penColor = ref("#ff453a")
const isDrawing = ref(false)
const strokesBySlide = ref<Record<number, InkStroke[]>>({})
const curtain = ref<"none" | "black" | "white">("none")
const gridOpen = ref(false)
const presenterOpen = ref(props.bp === "desktop")
const presenterTab = ref<"presenter" | "shortcuts">("presenter")
const notesFontSize = ref(13.5)

// Elapsed presentation timer & wall clock
const elapsedSeconds = ref(0)
const timerRunning = ref(true)
const wallClock = ref("")
let timerHandle: ReturnType<typeof setInterval> | undefined

function updateWallClock(): void {
  const now = new Date()
  const hh = String(now.getHours()).padStart(2, "0")
  const mm = String(now.getMinutes()).padStart(2, "0")
  wallClock.value = `${hh}:${mm}`
}

const elapsedText = computed(() => {
  const mins = Math.floor(elapsedSeconds.value / 60)
  const secs = elapsedSeconds.value % 60
  return `${String(mins).padStart(2, "0")}:${String(secs).padStart(2, "0")}`
})

const fallbackSlideTitles = [
  "Structure Fixture Deck",
  "版式 · SmartArt 与 CJK",
  "媒体占位与播放控制",
]

const fallbackNotes = [
  "开场先概述本季度关键交付节奏与版式渲染校验目标，停留约 1 分钟。",
  "重点演示母版占位符、SmartArt 矢量结构及中文排版行距一致性。",
  "演示视频占位、音视频自动播放降级策略与无损导出能力，随后进入 Q&A。",
]

const currentSlideStrokes = computed(() => strokesBySlide.value[activeIndex.value] ?? [])

const currentNoteText = computed(() => {
  const real = (slideNotes.value[activeIndex.value] ?? "").trim()
  if (real) return real
  return fallbackNotes[activeIndex.value] ?? "当前幻灯片暂无演讲者备注。"
})

const nextSlideIndex = computed(() =>
  activeIndex.value + 1 < slideCount.value ? activeIndex.value + 1 : null,
)

const statusLabel = computed(() => {
  if (curtain.value === "black") return "黑屏暂停"
  if (curtain.value === "white") return "白屏暂停"
  if (penOn.value) return "标注中"
  if (laserOn.value) return "激光笔"
  if (isPlaying.value || playbackStatus.value === "running" || playbackStatus.value === "transitioning") return "播放中"
  if (playbackStatus.value === "paused") return "已暂停"
  if (playbackStatus.value === "ended") return "已结束"
  return "放映就绪"
})

const presenterPresentation = computed<InspectorPresentation>(() => {
  if (props.bp === "mobile") return "bottom-sheet"
  if (props.bp === "tablet") return "overlay-right"
  return "docked"
})

watch(() => props.bp, (bp) => {
  presenterOpen.value = bp === "desktop"
  laserOn.value = false
  laserPos.value.visible = false
  penOn.value = false
  isDrawing.value = false
})

watch(() => props.initialSlide, (val) => {
  if (val !== activeIndex.value) activeIndex.value = val
})

function onLoadSuccess(doc: PptxPreviewDocument): void {
  slideCount.value = Math.max(1, doc.slides.length)
  slideNotes.value = doc.slides.map((s) => s.notes ?? "")
}

function onSlideChange(index: number): void {
  activeIndex.value = index
  emit("slideChange", index)
}

function onPlaybackState(snap: PptxPlaybackSnapshot): void {
  playbackStatus.value = snap.status
  isPlaying.value = snap.status === "running" || snap.status === "transitioning"
  if (typeof snap.slideIndex === "number") {
    activeIndex.value = snap.slideIndex
  }
}

async function safeCall(fn?: () => Promise<void> | void): Promise<void> {
  if (!fn) return
  try {
    await fn()
  } catch { /* fallback cleanly to local UI state */ }
}

async function goPrev(): Promise<void> {
  const nextIdx = Math.max(0, activeIndex.value - 1)
  if (viewerRef.value?.previous) await safeCall(() => viewerRef.value?.previous())
  if (activeIndex.value > nextIdx) {
    activeIndex.value = nextIdx
    emit("slideChange", nextIdx)
  }
}

async function goNext(): Promise<void> {
  const nextIdx = Math.min(slideCount.value - 1, activeIndex.value + 1)
  if (viewerRef.value?.next) await safeCall(() => viewerRef.value?.next())
  if (activeIndex.value < nextIdx) {
    activeIndex.value = nextIdx
    emit("slideChange", nextIdx)
  }
}

async function jumpTo(idx: number): Promise<void> {
  gridOpen.value = false
  activeIndex.value = idx
  emit("slideChange", idx)
  await safeCall(() => viewerRef.value?.goToSlide(idx))
}

async function togglePlay(): Promise<void> {
  if (isPlaying.value) {
    isPlaying.value = false
    playbackStatus.value = "paused"
    await safeCall(() => viewerRef.value?.pause())
  } else {
    const wasPaused = playbackStatus.value === "paused"
    isPlaying.value = true
    playbackStatus.value = "running"
    if (wasPaused) await safeCall(() => viewerRef.value?.resume())
    else await safeCall(() => viewerRef.value?.play())
  }
}

async function replayShow(): Promise<void> {
  curtain.value = "none"
  activeIndex.value = 0
  elapsedSeconds.value = 0
  timerRunning.value = true
  emit("slideChange", 0)
  await safeCall(() => viewerRef.value?.reset())
}

function toggleLaser(): void {
  const next = !laserOn.value
  laserOn.value = next
  if (next) penOn.value = false
  else laserPos.value.visible = false
}

function togglePen(): void {
  const next = !penOn.value
  penOn.value = next
  if (next) {
    laserOn.value = false
    laserPos.value.visible = false
  }
}

function toggleCurtain(kind: "black" | "white"): void {
  curtain.value = curtain.value === kind ? "none" : kind
}

function clearInk(): void {
  strokesBySlide.value = { ...strokesBySlide.value, [activeIndex.value]: [] }
}

function toSvgCoords(e: PointerEvent): string | null {
  const svg = inkSvgRef.value
  if (!svg) return null
  const r = svg.getBoundingClientRect()
  if (r.width <= 0 || r.height <= 0) return null
  const x = ((e.clientX - r.left) / r.width) * 1000
  const y = ((e.clientY - r.top) / r.height) * 562.5
  return `${x.toFixed(1)},${y.toFixed(1)}`
}

function onInkDown(e: PointerEvent): void {
  if (!penOn.value || curtain.value !== "none") return
  const pt = toSvgCoords(e)
  if (!pt) return
  isDrawing.value = true
  ;(e.currentTarget as Element)?.setPointerCapture?.(e.pointerId)
  const list = [...(strokesBySlide.value[activeIndex.value] ?? [])]
  list.push({ color: penColor.value, points: pt })
  strokesBySlide.value = { ...strokesBySlide.value, [activeIndex.value]: list }
}

function onInkMove(e: PointerEvent): void {
  if (!isDrawing.value || !penOn.value) return
  const pt = toSvgCoords(e)
  if (!pt) return
  const list = [...(strokesBySlide.value[activeIndex.value] ?? [])]
  if (list.length === 0) return
  list[list.length - 1] = {
    ...list[list.length - 1],
    points: `${list[list.length - 1].points} ${pt}`,
  }
  strokesBySlide.value = { ...strokesBySlide.value, [activeIndex.value]: list }
}

function onInkUp(): void {
  isDrawing.value = false
}

function onStagePointerMove(e: PointerEvent): void {
  if (!laserOn.value || penOn.value) return
  const el = e.currentTarget as HTMLElement
  const rect = el.getBoundingClientRect()
  if (rect.width <= 0 || rect.height <= 0) return
  laserPos.value = {
    x: ((e.clientX - rect.left) / rect.width) * 100,
    y: ((e.clientY - rect.top) / rect.height) * 100,
    visible: true,
  }
}

function onStagePointerLeave(): void {
  laserPos.value.visible = false
}

function onKeydown(e: KeyboardEvent): void {
  const target = e.target as HTMLElement | null
  if (target && ["INPUT", "TEXTAREA", "SELECT"].includes(target.tagName)) return
  if (e.key === "ArrowLeft") { e.preventDefault(); void goPrev() }
  else if (e.key === "ArrowRight") { e.preventDefault(); void goNext() }
  else if (e.key === " ") { e.preventDefault(); void togglePlay() }
  else if (e.key === "b" || e.key === "B") { e.preventDefault(); toggleCurtain("black") }
  else if (e.key === "w" || e.key === "W") { e.preventDefault(); toggleCurtain("white") }
  else if (e.key === "g" || e.key === "G") { e.preventDefault(); gridOpen.value = !gridOpen.value }
  else if (e.key === "l" || e.key === "L") { e.preventDefault(); toggleLaser() }
  else if (e.key === "p" || e.key === "P") { e.preventDefault(); togglePen() }
  else if (e.key === "Escape") {
    if (gridOpen.value) gridOpen.value = false
    else if (curtain.value !== "none") curtain.value = "none"
    else if (penOn.value) penOn.value = false
    else if (props.showExit) emit("exit")
  }
}

onMounted(() => {
  updateWallClock()
  timerHandle = setInterval(() => {
    if (timerRunning.value && curtain.value === "none") elapsedSeconds.value += 1
    updateWallClock()
  }, 1000)
})

onBeforeUnmount(() => {
  if (timerHandle) clearInterval(timerHandle)
})

const shortcuts = [
  { key: "← / →", desc: "上一页 / 下一页" },
  { key: "Space", desc: "播放 / 暂停演示" },
  { key: "L", desc: "开启 / 关闭激光笔" },
  { key: "P", desc: "开启 / 关闭画笔标注" },
  { key: "B / W", desc: "黑屏 / 白屏暂停" },
  { key: "G", desc: "打开幻灯片目录" },
  { key: "Esc", desc: "关闭弹层 / 退出放映" },
]
</script>

<template>
  <div
    ref="rootRef"
    class="rf-shell pb-shell"
    data-refine-v2
    data-refine-app="pptx"
    data-refine-theme="dark"
    :data-refine-bp="bp"
    :data-refine-reduce-motion="reduceMotion ? 'true' : 'false'"
    data-testid="pptx-playback-refined"
    tabindex="0"
    @keydown="onKeydown"
  >
    <!-- Top Theater Bar (40px, 0.5px hairline) -->
    <header class="pb-topbar" :class="{ 'pb-topbar--mobile': bp === 'mobile' }">
      <div class="pb-topbar__left">
        <span class="pb-badge">PPTX</span>
        <span class="pb-file" :title="fileName">{{ fileName }}</span>
        <button
          type="button"
          class="pb-timer-pill"
          :title="timerRunning ? '点击暂停计时' : '点击继续计时'"
          @click="timerRunning = !timerRunning"
        >
          <span class="pb-live-dot" :class="{ 'pb-live-dot--paused': !timerRunning || curtain !== 'none' }" />
          <KubaiIcon :name="timerRunning ? 'clock' : 'pause'" :size="11.5" color="#ee6a54" />
          <span>{{ elapsedText }}</span>
        </button>
      </div>

      <div class="pb-topbar__right">
        <button
          type="button"
          class="pb-top-btn"
          :class="{ 'pb-top-btn--active': presenterOpen }"
          data-testid="pb-toggle-presenter"
          @click="presenterOpen = !presenterOpen"
        >
          <KubaiIcon name="sticky-note" :size="13" />
          <span v-if="bp !== 'mobile'">演讲者视图</span>
          <span v-else>备注</span>
        </button>
        <button
          v-if="bp !== 'mobile'"
          type="button"
          class="pb-top-btn"
          :class="{ 'pb-top-btn--active': curtain === 'black' }"
          data-testid="pb-toggle-blackout"
          @click="toggleCurtain('black')"
        >
          <KubaiIcon name="eye-off" :size="13" />
          <span>黑屏</span>
        </button>
        <button
          v-if="bp !== 'mobile'"
          type="button"
          class="pb-top-btn"
          :class="{ 'pb-top-btn--active': curtain === 'white' }"
          data-testid="pb-toggle-whiteout"
          @click="toggleCurtain('white')"
        >
          <KubaiIcon name="sun" :size="13" />
          <span>白屏</span>
        </button>
        <button
          v-if="showExit"
          type="button"
          class="pb-top-btn pb-top-btn--exit"
          data-testid="pb-exit-present"
          @click="emit('exit')"
        >
          <KubaiIcon name="x" :size="13" />
          <span>退出放映</span>
        </button>
      </div>
    </header>

    <!-- Main Theater Stage + Presenter Rail -->
    <div class="rf-workspace pb-workspace">
      <div class="pb-stage-col">
        <div
          class="pb-stage"
          :class="{
            'pb-stage--laser': laserOn && !penOn && bp !== 'mobile',
            'pb-stage--pen': penOn,
          }"
          @pointermove="onStagePointerMove"
          @pointerleave="onStagePointerLeave"
        >
          <div class="pb-viewer-frame" :class="`pb-viewer-frame--${bp}`">
            <PptxViewer
              v-if="source"
              :key="bp"
              ref="viewerRef"
              :source="source"
              mode="present"
              :initial-slide="activeIndex"
              :file-name="fileName"
              :is-dark="true"
              :show-toolbar="false"
              :show-sidebar="false"
              :show-playback-controls="false"
              :show-notes="false"
              :show-warnings="false"
              height="100%"
              @load-success="onLoadSuccess"
              @slide-change="onSlideChange"
              @playback-state-change="onPlaybackState"
            />
            <div v-else class="pb-loading">正在准备放映幻灯片…</div>
          </div>

          <!-- Interactive Ink Annotation SVG Layer -->
          <svg
            ref="inkSvgRef"
            class="pb-ink-layer"
            :class="{ 'pb-ink-layer--active': penOn && curtain === 'none' }"
            viewBox="0 0 1000 562.5"
            preserveAspectRatio="none"
            data-testid="pb-ink-layer"
            @pointerdown="onInkDown"
            @pointermove="onInkMove"
            @pointerup="onInkUp"
            @pointercancel="onInkUp"
          >
            <polyline
              v-for="(s, i) in currentSlideStrokes"
              :key="i"
              :points="s.points"
              fill="none"
              :stroke="s.color"
              stroke-width="3.6"
              stroke-linecap="round"
              stroke-linejoin="round"
            />
          </svg>

          <!-- Floating Ink Color Palette when Pen is active -->
          <div v-if="penOn && curtain === 'none'" class="pb-ink-palette" data-testid="pb-ink-palette">
            <button
              v-for="c in ['#ff453a', '#facc15', '#38bdf8']"
              :key="c"
              type="button"
              class="pb-ink-swatch"
              :class="{ active: penColor === c }"
              :style="{ background: c }"
              :aria-label="`画笔颜色 ${c}`"
              @click="penColor = c"
            />
            <span class="pb-hud-sep" />
            <button
              type="button"
              class="pb-ink-clear"
              :disabled="currentSlideStrokes.length === 0"
              data-testid="pb-ink-clear"
              @click="clearInk"
            >
              <KubaiIcon name="eraser" :size="12" />
              <span>清除</span>
            </button>
          </div>

          <!-- Laser Pointer Layer -->
          <div
            v-if="laserOn && !penOn && laserPos.visible && curtain === 'none'"
            class="pb-laser"
            :style="{ left: `${laserPos.x}%`, top: `${laserPos.y}%` }"
            aria-hidden="true"
            data-testid="pb-laser-dot"
          />

          <!-- Blackout / Whiteout Curtain -->
          <button
            v-if="curtain !== 'none'"
            type="button"
            class="pb-curtain"
            :class="`pb-curtain--${curtain}`"
            data-testid="pb-curtain"
            @click="curtain = 'none'"
          >
            <KubaiIcon :name="curtain === 'black' ? 'eye-off' : 'sun'" :size="28" :color="curtain === 'black' ? '#a1a1aa' : '#52525b'" />
            <strong>{{ curtain === "black" ? "黑屏暂停中" : "白屏暂停中" }}</strong>
            <span>点击画面或按 {{ curtain === "black" ? "B" : "W" }} 恢复放映</span>
          </button>

          <!-- Quick Slide Grid Switcher -->
          <div
            v-if="gridOpen"
            class="pb-grid-scrim"
            data-testid="pb-slide-grid"
            @click.self="gridOpen = false"
          >
            <div class="pb-grid-card">
              <div class="pb-grid-card__head">
                <strong>幻灯片目录 · 共 {{ slideCount }} 页</strong>
                <button type="button" class="pb-grid-close" aria-label="关闭目录" @click="gridOpen = false">
                  <KubaiIcon name="x" :size="15" />
                </button>
              </div>
              <div class="pb-grid-items">
                <button
                  v-for="idx in slideCount"
                  :key="idx"
                  type="button"
                  class="pb-grid-item"
                  :class="{ 'pb-grid-item--active': (idx - 1) === activeIndex }"
                  @click="void jumpTo(idx - 1)"
                >
                  <div class="pb-mini-paper">
                    <template v-if="idx === 1">
                      <div class="pb-mp-cover-t" />
                      <div class="pb-mp-cover-s" />
                    </template>
                    <template v-else-if="idx === 2">
                      <div class="pb-mp-h" />
                      <div class="pb-mp-nodes">
                        <span /><span /><span />
                      </div>
                    </template>
                    <template v-else>
                      <div class="pb-mp-h pb-mp-h--sm" />
                      <div class="pb-mp-media">
                        <KubaiIcon name="play" :size="14" color="#64748b" />
                      </div>
                    </template>
                  </div>
                  <span class="pb-grid-meta">
                    <b>{{ idx }}</b>
                    <em>{{ fallbackSlideTitles[idx - 1] ?? `幻灯片 ${idx}` }}</em>
                  </span>
                </button>
              </div>
            </div>
          </div>
        </div>

        <!-- Bottom Floating Frosted-Glass Dock -->
        <footer class="pb-dock-wrap" :class="{ 'pb-dock-wrap--mobile': bp === 'mobile' }">
          <!-- Ultra-slim Segmented Slide Progress Scrubber -->
          <div class="pb-scrubber" role="tablist" aria-label="幻灯片进度条">
            <button
              v-for="idx in slideCount"
              :key="idx"
              type="button"
              class="pb-scrubber__seg"
              :class="{
                'pb-scrubber__seg--done': (idx - 1) < activeIndex,
                'pb-scrubber__seg--active': (idx - 1) === activeIndex,
              }"
              :title="`跳转至第 ${idx} 页`"
              @click="void jumpTo(idx - 1)"
            />
          </div>

          <!-- Mobile 2-Tier Floating Rounded Dock -->
          <div v-if="bp === 'mobile'" class="pb-mob-dock">
            <div class="pb-mob-row1">
              <button type="button" class="pb-ghost-btn" :disabled="activeIndex === 0" @click="void goPrev()">
                <KubaiIcon name="chevron-left" :size="15" />
                <span>上一页</span>
              </button>
              <button type="button" class="pb-primary-btn" @click="void togglePlay()">
                <KubaiIcon :name="isPlaying ? 'pause' : 'play'" :size="13" color="#ffffff" />
                <span>{{ isPlaying ? "暂停" : "播放" }}</span>
              </button>
              <span class="pb-counter" data-testid="pb-slide-counter">{{ activeIndex + 1 }} / {{ slideCount }}</span>
              <button type="button" class="pb-ghost-btn" :disabled="activeIndex >= slideCount - 1" @click="void goNext()">
                <span>下一页</span>
                <KubaiIcon name="chevron-right" :size="15" />
              </button>
            </div>
            <div class="pb-mob-row2 rf-scroll-thin">
              <button type="button" class="pb-mob-pill" :class="{ active: gridOpen }" @click="gridOpen = !gridOpen">
                <KubaiIcon name="layout-grid" :size="12.5" /> 目录
              </button>
              <button type="button" class="pb-mob-pill" :class="{ active: presenterOpen }" @click="presenterOpen = !presenterOpen">
                <KubaiIcon name="sticky-note" :size="12.5" /> 备注
              </button>
              <button type="button" class="pb-mob-pill" :class="{ active: penOn }" @click="togglePen">
                <KubaiIcon name="pen" :size="12.5" /> 标注
              </button>
              <button type="button" class="pb-mob-pill" :class="{ active: curtain === 'black' }" @click="toggleCurtain('black')">
                <KubaiIcon name="eye-off" :size="12.5" /> 黑屏
              </button>
              <button type="button" class="pb-mob-pill" @click="void replayShow()">
                <KubaiIcon name="rotate-ccw" :size="12.5" /> 重播
              </button>
              <button v-if="showExit" type="button" class="pb-mob-pill" @click="emit('exit')">
                <KubaiIcon name="x" :size="12.5" /> 退出
              </button>
            </div>
          </div>

          <!-- Desktop / Tablet Floating Frosted Glass HUD Pill -->
          <div v-else class="pb-hud-bar">
            <div class="pb-hud-pill" data-testid="pb-hud-pill">
              <div class="pb-hud-cluster">
                <button
                  type="button"
                  class="pb-ghost-btn"
                  :disabled="activeIndex === 0"
                  data-testid="pb-prev"
                  @click="void goPrev()"
                >
                  <KubaiIcon name="chevron-left" :size="14" />
                  <span>上一页</span>
                </button>
                <button
                  type="button"
                  class="pb-primary-btn"
                  data-testid="pb-play-toggle"
                  @click="void togglePlay()"
                >
                  <KubaiIcon :name="isPlaying ? 'pause' : 'play'" :size="13" color="#ffffff" />
                  <span>{{ isPlaying ? "暂停" : "播放" }}</span>
                </button>
                <button
                  type="button"
                  class="pb-ghost-btn"
                  :disabled="activeIndex >= slideCount - 1"
                  data-testid="pb-next"
                  @click="void goNext()"
                >
                  <span>下一页</span>
                  <KubaiIcon name="chevron-right" :size="14" />
                </button>
                <button type="button" class="pb-ghost-btn" data-testid="pb-replay" @click="void replayShow()">
                  <KubaiIcon name="rotate-ccw" :size="13" />
                  <span>重播</span>
                </button>
              </div>

              <span class="pb-hud-sep" />

              <div class="pb-hud-status">
                <span class="pb-counter" data-testid="pb-slide-counter">第 {{ activeIndex + 1 }} / {{ slideCount }} 页</span>
                <span class="pb-status-chip" :class="{ 'pb-status-chip--live': isPlaying || penOn || laserOn }">
                  <i class="pb-status-dot" />
                  {{ statusLabel }}
                </span>
              </div>

              <span class="pb-hud-sep" />

              <div class="pb-hud-cluster">
                <button
                  type="button"
                  class="pb-ghost-btn"
                  :class="{ 'pb-ghost-btn--active': laserOn }"
                  data-testid="pb-laser-toggle"
                  @click="toggleLaser"
                >
                  <KubaiIcon name="circle-dot" :size="13" />
                  <span>激光笔</span>
                </button>
                <button
                  type="button"
                  class="pb-ghost-btn"
                  :class="{ 'pb-ghost-btn--active': penOn }"
                  data-testid="pb-pen-toggle"
                  @click="togglePen"
                >
                  <KubaiIcon name="pen" :size="13" />
                  <span>画笔标注</span>
                </button>
                <button
                  type="button"
                  class="pb-ghost-btn"
                  :class="{ 'pb-ghost-btn--active': gridOpen }"
                  data-testid="pb-grid-toggle"
                  @click="gridOpen = !gridOpen"
                >
                  <KubaiIcon name="layout-grid" :size="13" />
                  <span>目录</span>
                </button>
                <button
                  type="button"
                  class="pb-ghost-btn"
                  @click="void safeCall(() => viewerRef?.enterFullscreen())"
                >
                  <KubaiIcon name="maximize" :size="13" />
                  <span>全屏</span>
                </button>
              </div>
            </div>
          </div>
        </footer>
      </div>

      <!-- Right Presenter Rail / Tablet Drawer / Mobile Bottom Sheet -->
      <RefinedInspectorPane
        v-if="presenterOpen"
        :presentation="presenterPresentation"
        :active-tab="presenterTab"
        :scope-label="`第 ${activeIndex + 1} / ${slideCount} 页 · ${statusLabel}`"
        :tabs="[
          { id: 'presenter', label: '演讲者视图', icon: 'presentation' },
          { id: 'shortcuts', label: '快捷键', icon: 'keyboard' },
        ]"
        @update:active-tab="presenterTab = $event as 'presenter' | 'shortcuts'"
        @close="presenterOpen = false"
      >
        <template v-if="presenterTab === 'presenter'">
          <!-- Next Slide Miniature Light-Paper Preview -->
          <div class="rf-prop-sec">
            <div class="pb-sec-head">
              <span class="rf-prop-title">下一张预览</span>
              <span class="pb-sec-tag">{{ nextSlideIndex !== null ? `第 ${nextSlideIndex + 1} 页` : "末页" }}</span>
            </div>
            <button
              v-if="nextSlideIndex !== null"
              type="button"
              class="pb-next-wrap"
              @click="void jumpTo(nextSlideIndex)"
            >
              <div class="pb-mini-paper pb-mini-paper--lg">
                <template v-if="nextSlideIndex === 0">
                  <div class="pb-mp-cover-t" />
                  <div class="pb-mp-cover-s" />
                </template>
                <template v-else-if="nextSlideIndex === 1">
                  <div class="pb-mp-h" />
                  <div class="pb-mp-nodes">
                    <span /><span /><span />
                  </div>
                </template>
                <template v-else>
                  <div class="pb-mp-h pb-mp-h--sm" />
                  <div class="pb-mp-media">
                    <KubaiIcon name="play" :size="18" color="#64748b" />
                  </div>
                </template>
              </div>
              <span class="pb-next-title">{{ fallbackSlideTitles[nextSlideIndex] ?? `幻灯片 ${nextSlideIndex + 1}` }}</span>
            </button>
            <div v-else class="pb-next-empty">已是最后一页，点击「重播」回到封面。</div>
          </div>

          <!-- Elapsed Timer & Wall Clock -->
          <div class="rf-prop-sec">
            <div class="rf-prop-title">演播计时</div>
            <div class="pb-clock-grid">
              <div class="pb-clock-box">
                <small>已用时</small>
                <strong>{{ elapsedText }}</strong>
              </div>
              <span class="pb-clock-div" />
              <div class="pb-clock-box">
                <small>当前时间</small>
                <strong>{{ wallClock }}</strong>
              </div>
            </div>
            <div class="rf-rev-actions">
              <button type="button" class="rf-rev-btn" @click="timerRunning = !timerRunning">
                <KubaiIcon :name="timerRunning ? 'pause' : 'play'" :size="12" />
                {{ timerRunning ? "暂停计时" : "继续计时" }}
              </button>
              <button type="button" class="rf-rev-btn" @click="elapsedSeconds = 0">
                <KubaiIcon name="rotate-ccw" :size="12" />
                归零
              </button>
            </div>
          </div>

          <!-- Speaker Notes with Font-Size Stepper -->
          <div class="rf-prop-sec">
            <div class="pb-sec-head">
              <span class="rf-prop-title">演讲者备注</span>
              <div class="pb-font-step">
                <button type="button" aria-label="缩小字号" @click="notesFontSize = Math.max(11.5, notesFontSize - 1)">
                  <KubaiIcon name="minus" :size="11" />
                </button>
                <span>{{ Math.round(notesFontSize) }}</span>
                <button type="button" aria-label="放大字号" @click="notesFontSize = Math.min(20, notesFontSize + 1)">
                  <KubaiIcon name="plus" :size="11" />
                </button>
              </div>
            </div>
            <p class="pb-notes-text" :style="{ fontSize: `${notesFontSize}px` }">
              {{ currentNoteText }}
            </p>
          </div>
        </template>

        <template v-else>
          <div class="rf-prop-sec">
            <div class="rf-prop-title">播放状态</div>
            <div class="pb-kv"><span>当前状态</span><strong>{{ statusLabel }}</strong></div>
            <div class="pb-kv"><span>当前页码</span><strong>{{ activeIndex + 1 }} / {{ slideCount }}</strong></div>
            <div class="pb-kv"><span>本页墨迹</span><strong>{{ currentSlideStrokes.length }} 笔</strong></div>
          </div>
          <div class="rf-prop-sec">
            <div class="rf-prop-title">键盘快捷键</div>
            <div v-for="s in shortcuts" :key="s.key" class="pb-sc-row">
              <kbd>{{ s.key }}</kbd>
              <span>{{ s.desc }}</span>
            </div>
          </div>
        </template>
      </RefinedInspectorPane>
    </div>
  </div>
</template>

<style scoped>
.pb-shell {
  background: #0c0e13;
  color: #f3f4f6;
  outline: none;
}

/* Top Theater Bar (40px, 0.5px bottom hairline) */
.pb-topbar {
  flex: 0 0 40px;
  height: 40px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 0 12px;
  background: rgb(18 20 26 / 92%);
  backdrop-filter: blur(16px);
  border-bottom: var(--rf-hairline) solid rgb(255 255 255 / 12%);
  z-index: 20;
}
.pb-topbar--mobile {
  flex: 0 0 44px;
  height: 44px;
  padding: 0 8px;
}
.pb-topbar__left,
.pb-topbar__right {
  display: flex;
  align-items: center;
  gap: 6px;
  min-width: 0;
}
.pb-badge {
  flex: 0 0 auto;
  padding: 2px 6px;
  border-radius: 5px;
  background: rgb(211 57 34 / 22%);
  color: #ee6a54;
  font-size: 10px;
  font-weight: 700;
  letter-spacing: 0.04em;
}
.pb-file {
  max-width: 180px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 12px;
  font-weight: 600;
  color: #e5e7eb;
}
.pb-timer-pill {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 23px;
  padding: 0 9px;
  border-radius: 999px;
  border: var(--rf-hairline) solid rgb(255 255 255 / 14%);
  background: rgb(255 255 255 / 5%);
  color: #f3f4f6;
  font-family: var(--rf-font-mono);
  font-size: 11px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  cursor: pointer;
}
.pb-live-dot {
  width: 6px;
  height: 6px;
  border-radius: 50%;
  background: #ee6a54;
  box-shadow: 0 0 0 3px rgb(238 106 84 / 22%);
}
.pb-live-dot--paused {
  background: #71717a;
  box-shadow: none;
}
.pb-top-btn {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 26px;
  padding: 0 9px;
  border-radius: 7px;
  border: var(--rf-hairline) solid rgb(255 255 255 / 14%);
  background: rgb(255 255 255 / 5%);
  color: #e5e7eb;
  font-size: 11.5px;
  font-weight: 500;
  line-height: 1;
  white-space: nowrap;
  cursor: pointer;
  transition: all 140ms ease;
}
.pb-top-btn:hover { background: rgb(255 255 255 / 12%); }
.pb-top-btn--active {
  background: rgb(211 57 34 / 24%);
  border-color: rgb(238 106 84 / 62%);
  color: #ff9c8c;
}
.pb-top-btn--exit {
  border-color: rgb(238 106 84 / 45%);
  color: #ffb1a3;
}
.pb-top-btn--exit:hover {
  background: #d33922;
  border-color: #d33922;
  color: #ffffff;
}

/* Main Theater Workspace with Ambient Spotlight */
.pb-workspace {
  background: radial-gradient(ellipse at 48% 42%, #1f2430 0%, #0e1016 62%, #08090c 100%);
}
.pb-stage-col {
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  display: flex;
  flex-direction: column;
  position: relative;
}
.pb-stage {
  flex: 1 1 auto;
  min-width: 0;
  min-height: 0;
  position: relative;
  overflow: hidden;
}
.pb-stage--laser { cursor: none; }
.pb-stage--pen { cursor: crosshair; }

/* Elevated Floating Cinema Slide Bezel */
.pb-viewer-frame {
  width: 100%;
  height: 100%;
  display: block;
  overflow: hidden;
}
.pb-viewer-frame :deep(.pptx-viewer) {
  width: 100%;
  height: 100%;
  --pptx-bg: transparent;
  background: transparent !important;
}
.pb-viewer-frame :deep(.pptx-viewer--present .pptx-viewer__stage-wrap) {
  padding: 16px 24px 8px !important;
}
.pb-viewer-frame--tablet :deep(.pptx-viewer--present .pptx-viewer__stage-wrap) {
  padding: 12px 16px 6px !important;
}
.pb-viewer-frame--mobile :deep(.pptx-viewer--present .pptx-viewer__stage-wrap) {
  padding: 10px 8px 4px !important;
}
.pb-viewer-frame :deep(.pptx-viewer--present .pptx-viewer__stage) {
  border-radius: 8px;
  overflow: hidden;
  box-shadow: 0 22px 60px rgb(0 0 0 / 62%), 0 0 0 0.5px rgb(255 255 255 / 16%);
}
.pb-loading {
  width: 100%;
  height: 100%;
  display: flex;
  align-items: center;
  justify-content: center;
  font-size: 13px;
  color: #9ca3af;
}

/* Ink Annotation SVG Layer */
.pb-ink-layer {
  position: absolute;
  inset: 0;
  width: 100%;
  height: 100%;
  pointer-events: none;
  z-index: 28;
}
.pb-ink-layer--active {
  pointer-events: auto;
  touch-action: none;
}
.pb-ink-palette {
  position: absolute;
  top: 14px;
  left: 50%;
  transform: translateX(-50%);
  z-index: 33;
  display: inline-flex;
  align-items: center;
  gap: 7px;
  padding: 5px 10px;
  border-radius: 999px;
  background: rgb(22 25 32 / 88%);
  backdrop-filter: blur(16px);
  border: var(--rf-hairline) solid rgb(255 255 255 / 16%);
  box-shadow: 0 8px 24px rgb(0 0 0 / 42%);
}
.pb-ink-swatch {
  width: 18px;
  height: 18px;
  border-radius: 50%;
  border: 2px solid transparent;
  padding: 0;
  cursor: pointer;
}
.pb-ink-swatch.active {
  border-color: #ffffff;
  box-shadow: 0 0 0 2px rgb(255 255 255 / 22%);
}
.pb-ink-clear {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 22px;
  padding: 0 7px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #e5e7eb;
  font-size: 11px;
  cursor: pointer;
}
.pb-ink-clear:hover:not(:disabled) { background: rgb(255 255 255 / 12%); }
.pb-ink-clear:disabled { opacity: 0.4; cursor: default; }

/* Laser Pointer Dot */
.pb-laser {
  position: absolute;
  width: 10px;
  height: 10px;
  margin-left: -5px;
  margin-top: -5px;
  border-radius: 50%;
  background: #ff3b30;
  box-shadow: 0 0 0 5px rgb(255 59 48 / 30%), 0 0 18px 6px rgb(255 59 48 / 55%);
  pointer-events: none;
  z-index: 32;
}

/* Blackout / Whiteout Curtain */
.pb-curtain {
  position: absolute;
  inset: 0;
  z-index: 34;
  border: 0;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 8px;
  cursor: pointer;
}
.pb-curtain--black { background: #050608; color: #d4d4d8; }
.pb-curtain--white { background: #f8fafc; color: #18181b; }
.pb-curtain strong { font-size: 15px; }
.pb-curtain span { font-size: 12px; opacity: 0.62; }

/* Slide Grid Switcher Modal */
.pb-grid-scrim {
  position: absolute;
  inset: 0;
  z-index: 36;
  background: rgb(0 0 0 / 60%);
  backdrop-filter: blur(8px);
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 18px;
}
.pb-grid-card {
  width: min(620px, 100%);
  max-height: 90%;
  overflow: auto;
  border-radius: 14px;
  background: rgb(25 28 36 / 94%);
  border: var(--rf-hairline) solid rgb(255 255 255 / 16%);
  box-shadow: 0 24px 56px rgb(0 0 0 / 60%);
  padding: 14px;
  display: flex;
  flex-direction: column;
  gap: 12px;
}
.pb-grid-card__head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  font-size: 13px;
}
.pb-grid-close {
  width: 28px;
  height: 28px;
  border: 0;
  border-radius: 7px;
  background: transparent;
  color: #a1a1aa;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
}
.pb-grid-close:hover { background: rgb(255 255 255 / 10%); color: #ffffff; }
.pb-grid-items {
  display: grid;
  grid-template-columns: repeat(auto-fill, minmax(156px, 1fr));
  gap: 10px;
}
.pb-grid-item {
  border: var(--rf-hairline) solid rgb(255 255 255 / 14%);
  border-radius: 10px;
  background: rgb(255 255 255 / 4%);
  color: #e5e7eb;
  padding: 8px;
  display: flex;
  flex-direction: column;
  gap: 7px;
  text-align: left;
  cursor: pointer;
  transition: border-color 120ms ease, transform 120ms ease, background 120ms ease;
}
.pb-grid-item:hover {
  border-color: rgb(238 106 84 / 72%);
  background: rgb(255 255 255 / 7%);
  transform: translateY(-1px);
}
.pb-grid-item--active {
  border-color: #ee6a54;
  background: rgb(211 57 34 / 16%);
  box-shadow: 0 0 0 1px rgb(238 106 84 / 45%);
}

/* Distinct 16:9 Light-Paper Miniature Previews (shared by Next Slide & Grid!) */
.pb-mini-paper {
  width: 100%;
  aspect-ratio: 16 / 9;
  border-radius: 6px;
  background: #ffffff;
  padding: 10px 12px;
  display: flex;
  flex-direction: column;
  justify-content: center;
  gap: 6px;
  border: 0.5px solid rgb(0 0 0 / 10%);
  box-shadow: 0 2px 8px rgb(0 0 0 / 26%);
}
.pb-mini-paper--lg {
  padding: 14px 16px;
  gap: 8px;
}
.pb-mp-cover-t { height: 7px; width: 68%; border-radius: 2px; background: #1e293b; }
.pb-mp-cover-s { height: 4px; width: 52%; border-radius: 2px; background: #94a3b8; margin-left: 10%; }
.pb-mp-h { height: 5px; width: 62%; border-radius: 2px; background: #1e293b; }
.pb-mp-h--sm { width: 48%; }
.pb-mp-nodes {
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 4px;
  margin-top: 4px;
}
.pb-mp-nodes span {
  height: 22px;
  border-radius: 4px;
  background: #e8eef7;
  border: 0.5px solid #93b4e0;
}
.pb-mp-media {
  flex: 1 1 auto;
  min-height: 28px;
  border-radius: 5px;
  background: #f1f5f9;
  border: 0.5px solid #cbd5e1;
  display: flex;
  align-items: center;
  justify-content: center;
}

.pb-grid-meta {
  display: flex;
  align-items: center;
  gap: 6px;
  min-width: 0;
  font-size: 11px;
}
.pb-grid-meta b {
  flex: 0 0 18px;
  height: 18px;
  line-height: 18px;
  text-align: center;
  border-radius: 4px;
  background: rgb(255 255 255 / 10%);
  font-size: 10px;
}
.pb-grid-item--active .pb-grid-meta b { background: #d33922; color: #ffffff; }
.pb-grid-meta em {
  font-style: normal;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

/* Presenter Rail internals */
.pb-sec-head { display: flex; align-items: center; justify-content: space-between; gap: 6px; }
.pb-sec-tag {
  font-size: 10px;
  font-weight: 700;
  padding: 1px 6px;
  border-radius: 999px;
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
}
.pb-next-wrap {
  width: 100%;
  border: 0;
  background: transparent;
  padding: 0;
  display: flex;
  flex-direction: column;
  align-items: flex-start;
  gap: 6px;
  cursor: pointer;
  color: var(--rf-text);
  text-align: left;
}
.pb-next-wrap:hover .pb-mini-paper {
  box-shadow: 0 0 0 1px #ee6a54, 0 4px 14px rgb(211 57 34 / 24%);
}
.pb-next-title { font-size: 11.5px; font-weight: 600; color: var(--rf-text-secondary); }
.pb-next-empty { font-size: 11.5px; color: var(--rf-text-muted); padding: 8px 0; }
.pb-clock-grid {
  display: flex;
  align-items: stretch;
  gap: 8px;
  padding: 8px 10px;
  border-radius: 8px;
  background: var(--rf-field-bg);
  border: var(--rf-hairline) solid var(--rf-border-subtle);
}
.pb-clock-box { flex: 1; display: flex; flex-direction: column; gap: 2px; }
.pb-clock-box small { font-size: 10px; color: var(--rf-text-muted); }
.pb-clock-box strong { font-size: 17px; font-family: var(--rf-font-mono); font-variant-numeric: tabular-nums; line-height: 1.2; }
.pb-clock-div { flex: 0 0 var(--rf-hairline); width: var(--rf-hairline); background: var(--rf-border); }
.pb-font-step { display: inline-flex; align-items: center; gap: 4px; font-size: 11px; }
.pb-font-step button {
  width: 22px;
  height: 22px;
  border: var(--rf-hairline) solid var(--rf-border);
  border-radius: 5px;
  background: var(--rf-field-bg);
  color: var(--rf-text);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
}
.pb-notes-text { margin: 0; color: var(--rf-text); line-height: 1.62; }
.pb-kv { display: flex; justify-content: space-between; font-size: 12px; }
.pb-sc-row { display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 11.5px; color: var(--rf-text-secondary); }
.pb-sc-row kbd {
  padding: 2px 6px;
  border-radius: 4px;
  background: var(--rf-field-bg);
  border: var(--rf-hairline) solid var(--rf-border);
  font-family: var(--rf-font-mono);
  font-size: 10px;
  color: var(--rf-text);
}

/* Bottom Floating Frosted-Glass Dock */
.pb-dock-wrap {
  flex: 0 0 auto;
  display: flex;
  flex-direction: column;
  gap: 8px;
  padding: 0 0 10px;
  background: transparent;
  z-index: 25;
}
.pb-dock-wrap--mobile {
  gap: 6px;
  padding: 0 8px 8px;
}
.pb-scrubber {
  display: flex;
  gap: 3px;
  padding: 0 24px;
  height: 3px;
}
.pb-dock-wrap--mobile .pb-scrubber {
  padding: 0 2px;
}
.pb-scrubber__seg {
  flex: 1 1 0;
  height: 2.5px;
  border: 0;
  border-radius: 999px;
  padding: 0;
  background: rgb(255 255 255 / 14%);
  cursor: pointer;
  transition: background 140ms ease, height 120ms ease;
}
.pb-scrubber__seg:hover { height: 4px; }
.pb-scrubber__seg--done { background: rgb(238 106 84 / 48%); }
.pb-scrubber__seg--active {
  background: #ee6a54;
  box-shadow: 0 0 8px rgb(238 106 84 / 55%);
}

.pb-hud-bar {
  display: flex;
  justify-content: center;
  padding: 0 12px;
}
.pb-hud-pill {
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 5px 8px;
  max-width: 100%;
  border-radius: 13px;
  background: rgb(22 25 32 / 84%);
  backdrop-filter: blur(18px);
  border: var(--rf-hairline) solid rgb(255 255 255 / 16%);
  box-shadow: 0 12px 34px rgb(0 0 0 / 50%);
  overflow-x: auto;
  scrollbar-width: none;
}
.pb-hud-pill::-webkit-scrollbar { display: none; }
.pb-hud-cluster {
  display: flex;
  align-items: center;
  gap: 2px;
  flex: 0 0 auto;
}
.pb-hud-sep {
  flex: 0 0 var(--rf-hairline);
  width: var(--rf-hairline);
  height: 18px;
  background: rgb(255 255 255 / 14%);
}
.pb-hud-status {
  display: flex;
  align-items: center;
  gap: 7px;
  padding: 0 4px;
  flex: 0 0 auto;
}
.pb-counter {
  font-size: 11.5px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  color: #f3f4f6;
}
.pb-status-chip {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 7px;
  border-radius: 999px;
  background: rgb(255 255 255 / 7%);
  color: #a1a1aa;
  font-size: 10px;
  font-weight: 600;
  white-space: nowrap;
}
.pb-status-dot {
  width: 5px;
  height: 5px;
  border-radius: 50%;
  background: currentColor;
}
.pb-status-chip--live {
  background: rgb(211 57 34 / 24%);
  color: #ff9c8c;
}

.pb-ghost-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 28px;
  padding: 0 8px;
  border-radius: 7px;
  border: var(--rf-hairline) solid transparent;
  background: transparent;
  color: #e5e7eb;
  font-size: 11.5px;
  font-weight: 500;
  line-height: 1;
  white-space: nowrap;
  cursor: pointer;
  transition: all 130ms ease;
}
.pb-ghost-btn:hover:not(:disabled) {
  background: rgb(255 255 255 / 10%);
}
.pb-ghost-btn:disabled {
  opacity: 0.36;
  cursor: default;
}
.pb-ghost-btn--active {
  background: rgb(211 57 34 / 26%);
  border-color: rgb(238 106 84 / 52%);
  color: #ff9c8c;
}
.pb-primary-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 28px;
  padding: 0 11px;
  border-radius: 999px;
  border: 0;
  background: linear-gradient(180deg, #e24c34 0%, #c9321c 100%);
  color: #ffffff;
  font-size: 11.5px;
  font-weight: 600;
  line-height: 1;
  white-space: nowrap;
  cursor: pointer;
  box-shadow: 0 4px 12px rgb(211 57 34 / 36%);
  transition: filter 120ms ease;
}
.pb-primary-btn:hover { filter: brightness(1.08); }

/* Mobile Floating Rounded 2-Tier Glass Dock */
.pb-mob-dock {
  border-radius: 14px;
  background: rgb(22 25 32 / 88%);
  backdrop-filter: blur(18px);
  border: var(--rf-hairline) solid rgb(255 255 255 / 16%);
  box-shadow: 0 10px 28px rgb(0 0 0 / 50%);
  padding: 4px 6px 6px;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.pb-mob-row1 {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 4px;
  height: 36px;
}
.pb-mob-row2 {
  display: flex;
  align-items: center;
  gap: 5px;
  height: 30px;
  overflow-x: auto;
  scrollbar-width: none;
}
.pb-mob-row2::-webkit-scrollbar { display: none; }
.pb-mob-pill {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 26px;
  padding: 0 9px;
  border-radius: 999px;
  border: var(--rf-hairline) solid rgb(255 255 255 / 14%);
  background: rgb(255 255 255 / 5%);
  color: #e5e7eb;
  font-size: 11px;
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
}
.pb-mob-pill.active {
  background: rgb(211 57 34 / 24%);
  border-color: rgb(238 106 84 / 58%);
  color: #ff9c8c;
}

@container rf-app (max-width: 960px) {
  .pb-file { max-width: 118px; }
  .pb-status-chip { display: none; }
}
@container rf-app (max-width: 780px) {
  .pb-ghost-btn { padding: 0 6px; font-size: 11px; }
}
</style>

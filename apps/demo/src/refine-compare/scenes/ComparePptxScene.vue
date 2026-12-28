<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { PptxEditor, PptxStage, usePptxDocument, type PptxStageExpose } from "@arcships/vue-pptx"
import BeforeAfterSplitStage, { type CompareMode, type RefineBreakpoint } from "../BeforeAfterSplitStage.vue"
import KubaiIcon from "../KubaiIcon.vue"
import RefinedRibbonBar, { type RibbonTabDef } from "../RefinedRibbonBar.vue"
import RefinedStatusBar from "../RefinedStatusBar.vue"
import RefinedInspectorPane, { type InspectorPresentation } from "../RefinedInspectorPane.vue"
import RefinedSelectionOverlay from "../RefinedSelectionOverlay.vue"
import RefinedPptxPlaybackView from "../RefinedPptxPlaybackView.vue"

const props = withDefaults(defineProps<{
  mode: CompareMode
  splitPct: number
  viewportWidth: number | null
  viewportHeight: number | null
  isDark: boolean
  reduceMotion: boolean
  showSelection?: boolean
}>(), {
  showSelection: true,
})

const emit = defineEmits<{ (e: "update:splitPct", value: number): void }>()

const ppCanvasRef = ref<HTMLElement | null>(null)
const ppFrameRef = ref<HTMLElement | null>(null)
const stageRef = ref<PptxStageExpose | null>(null)
const stageElement = computed(() => stageRef.value?.element ?? null)
const stageViewport = ref({ width: 0, height: 0 })
const titleBoxStyle = ref<Record<string, string>>({})

const source = ref<File | null>(null)

const currentBp = computed<RefineBreakpoint>(() => {
  if (props.viewportWidth === null) return "desktop"
  if (props.viewportWidth <= 640) return "mobile"
  if (props.viewportWidth <= 960) return "tablet"
  return "desktop"
})

const activeRibbonTab = ref("home")
const ribbonCollapsed = ref(false)
const navOpen = ref(currentBp.value === "desktop")
const inspectorOpen = ref(currentBp.value === "desktop")
const inspectorTab = ref<"layout" | "objects">("layout")
const activeSlide = ref(1)
const notesOpen = ref(currentBp.value === "desktop")
const viewMode = ref("normal")
const isPresenting = ref(false)
const fitMode = ref(true)
const zoom = ref(100)
const showGuides = ref(true)
const slideBg = ref("#ffffff")
const statusNote = ref("就绪")

const pptxDoc = usePptxDocument(stageElement, {
  source: () => source.value,
  initialSlide: () => Math.max(0, activeSlide.value - 1),
  session: () => ({
    fitMode: "contain" as const,
    zoomPercent: 100,
    renderMode: "slide" as const,
    lazyMedia: true,
    lazySlides: false,
  }),
})

const slideCount = computed(() => Math.max(1, pptxDoc.document.value?.slides.length ?? 3))
const slideWidth = computed(() => pptxDoc.document.value?.width || 960)
const slideHeight = computed(() => pptxDoc.document.value?.height || 540)

const fitScale = computed(() => {
  if (currentBp.value === "mobile") {
    const availW = Math.max(220, (stageViewport.value.width || 390) - 20)
    return Math.max(0.25, Math.min(1, availW / slideWidth.value))
  }
  const availW = Math.max(320, (stageViewport.value.width || 800) - 36)
  const availH = Math.max(200, (stageViewport.value.height || 440) - 28)
  return Math.max(0.35, Math.min(1, availW / slideWidth.value, availH / slideHeight.value))
})

const effectiveScale = computed(() => (fitMode.value ? fitScale.value : zoom.value / 100))
const displayZoomPct = computed(() => Math.round(effectiveScale.value * 100))
const stageFrameStyle = computed(() => ({
  width: `${Math.max(200, Math.round(slideWidth.value * effectiveScale.value))}px`,
  height: `${Math.max(112, Math.round(slideHeight.value * effectiveScale.value))}px`,
}))

function measureCanvasViewport(): void {
  const el = ppCanvasRef.value
  if (!el) return
  if (el.clientWidth > 0) {
    stageViewport.value = { width: el.clientWidth, height: Math.max(0, el.clientHeight) }
  }
}

function syncTitleOverlay(): void {
  const frameEl = ppFrameRef.value
  if (!frameEl) return
  const fr = frameEl.getBoundingClientRect()
  if (fr.width <= 0 || fr.height <= 0) return
  const scaleX = frameEl.offsetWidth > 0 ? fr.width / frameEl.offsetWidth : 1
  const scaleY = frameEl.offsetHeight > 0 ? fr.height / frameEl.offsetHeight : 1
  const all = frameEl.querySelectorAll<HTMLElement>("*")
  let targetRect: DOMRect | null = null
  for (const el of all) {
    if (el.childElementCount === 0 && (el.textContent || "").includes("Structure Fixture")) {
      const r = el.getBoundingClientRect()
      if (r.width > 24 && r.height > 8) {
        targetRect = r
        break
      }
    }
  }
  if (!targetRect) {
    titleBoxStyle.value = {}
    return
  }
  const compact = frameEl.offsetWidth < 480
  const padX = compact ? 8 : 14
  const padY = compact ? 6 : 10
  const toolbarOffset = 54
  const minW = compact ? 140 : 220
  const minH = compact ? 36 : 68
  const frameTop = (targetRect.top - fr.top) / scaleY - padY
  const frameH = Math.max(minH, targetRect.height / scaleY + padY * 2)
  const left = (targetRect.left - fr.left) / scaleX - padX
  const width = Math.max(minW, targetRect.width / scaleX + padX * 2)
  titleBoxStyle.value = {
    left: `${Math.round(left)}px`,
    top: `${Math.round(frameTop - toolbarOffset)}px`,
    width: `${Math.round(width)}px`,
    height: `${Math.round(frameH + toolbarOffset)}px`,
    transform: "none",
  }
}

let ppRo: ResizeObserver | undefined
let ppMo: MutationObserver | undefined
let ppRaf = 0
let refreshRaf = 0

function scheduleTitleSync(): void {
  if (ppRaf) cancelAnimationFrame(ppRaf)
  ppRaf = requestAnimationFrame(() => {
    ppRaf = 0
    syncTitleOverlay()
  })
}

function scheduleStageRefresh(): void {
  if (refreshRaf) cancelAnimationFrame(refreshRaf)
  refreshRaf = requestAnimationFrame(() => {
    refreshRaf = 0
    if (pptxDoc.state.value !== "ready") return
    void pptxDoc.refresh().then(() => {
      scheduleTitleSync()
    }).catch(() => undefined)
  })
}

function attachCanvasObservers(): void {
  ppRo?.disconnect()
  ppMo?.disconnect()
  if (typeof ResizeObserver !== "undefined" && ppCanvasRef.value) {
    ppRo = new ResizeObserver(() => {
      measureCanvasViewport()
      scheduleTitleSync()
    })
    ppRo.observe(ppCanvasRef.value)
  }
  if (typeof MutationObserver !== "undefined" && ppFrameRef.value) {
    ppMo = new MutationObserver(scheduleTitleSync)
    ppMo.observe(ppFrameRef.value, { childList: true, subtree: true, attributes: true })
  }
}

onMounted(async () => {
  try {
    const res = await fetch("/samples/deck-structure.pptx")
    if (res.ok) {
      const blob = await res.blob()
      source.value = new File([blob], "deck-structure.pptx", {
        type: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      })
    }
  } catch { /* ignore */ }
  await nextTick()
  measureCanvasViewport()
  attachCanvasObservers()
  scheduleTitleSync()
})

onBeforeUnmount(() => {
  if (ppRaf) cancelAnimationFrame(ppRaf)
  if (refreshRaf) cancelAnimationFrame(refreshRaf)
  ppRo?.disconnect()
  ppMo?.disconnect()
})

watch(ppCanvasRef, (el) => {
  if (el) {
    measureCanvasViewport()
    attachCanvasObservers()
  }
})

watch(isPresenting, (presenting) => {
  if (!presenting) {
    void nextTick(() => {
      measureCanvasViewport()
      attachCanvasObservers()
      scheduleStageRefresh()
    })
  }
})

watch(currentBp, (bp) => {
  const isDesk = bp === "desktop"
  navOpen.value = isDesk
  inspectorOpen.value = isDesk
  notesOpen.value = isDesk
  fitMode.value = true
  void nextTick(() => {
    measureCanvasViewport()
    scheduleTitleSync()
  })
})

watch(() => stageFrameStyle.value.width, () => {
  if (pptxDoc.state.value === "ready") {
    void nextTick(scheduleStageRefresh)
  }
})

watch(() => pptxDoc.state.value, (next) => {
  if (next === "ready") {
    void nextTick(() => {
      scheduleStageRefresh()
      scheduleTitleSync()
    })
  }
})

watch(() => pptxDoc.activeIndex.value, (idx) => {
  if (pptxDoc.state.value === "ready" && activeSlide.value !== idx + 1) {
    activeSlide.value = idx + 1
  }
})

watch([activeSlide, zoom, fitMode, navOpen, inspectorOpen, notesOpen, () => props.mode], () => {
  void nextTick(scheduleTitleSync)
})

function selectSlide(s: number): void {
  activeSlide.value = s
  if (currentBp.value !== "desktop") navOpen.value = false
  if (pptxDoc.state.value === "ready") {
    void pptxDoc.goTo(s - 1).then(scheduleTitleSync).catch(() => undefined)
  }
}

function onStepZoom(delta: number): void {
  if (fitMode.value) {
    const base = Math.round(fitScale.value * 100)
    fitMode.value = false
    if (delta > 0) {
      zoom.value = Math.min(200, Math.max(50, Math.ceil((base + 5) / 10) * 10))
    } else {
      zoom.value = Math.max(40, Math.floor((base - 5) / 10) * 10)
    }
    return
  }
  if (currentBp.value === "mobile" && delta < 0 && zoom.value <= 50) {
    fitMode.value = true
    return
  }
  zoom.value = Math.max(50, Math.min(200, zoom.value + delta))
}

function onSliderZoom(val: number): void {
  fitMode.value = false
  zoom.value = Math.max(50, Math.min(200, val))
}

function onResetZoom(): void {
  if (fitMode.value) {
    fitMode.value = false
    zoom.value = 100
  } else {
    fitMode.value = true
  }
}

const inspectorPresentation = computed<InspectorPresentation>(() => {
  if (currentBp.value === "mobile") return "bottom-sheet"
  if (currentBp.value === "tablet") return "overlay-right"
  return "docked"
})

const ribbonTabs = computed<RibbonTabDef[]>(() => [
  {
    id: "home",
    label: "开始",
    groups: [
      {
        id: "slides",
        label: "幻灯片",
        items: [
          { id: "new-slide", label: "新建页", icon: "plus-square", size: "lg", hasCaret: true },
          { id: "layout", label: "版式", icon: "layout-grid", size: "lg", hasCaret: true },
        ],
      },
      {
        id: "draw",
        label: "绘图与对齐",
        items: [
          { id: "shape", label: "形状", icon: "square", size: "lg", hasCaret: true },
          { id: "text", label: "文本框", icon: "type", size: "lg" },
          { id: "guides", label: "参考线", icon: "ruler", size: "lg", active: showGuides.value },
        ],
      },
      {
        id: "media-q",
        label: "插入与设计",
        items: [
          { id: "img-q", label: "图片", icon: "image-plus", size: "lg" },
          { id: "chart-q", label: "图表", icon: "chart-bar", size: "lg" },
          { id: "table-q", label: "表格", icon: "table", size: "lg" },
          { id: "bg-q", label: "背景", icon: "paint-bucket", size: "lg" },
        ],
      },
      {
        id: "play-q",
        label: "演示",
        items: [
          { id: "present", label: "放映", icon: "play", size: "lg", shortcut: "F5" },
          { id: "notes", label: "备注", icon: "sticky-note", size: "lg", active: notesOpen.value },
          { id: "inspector", label: "属性", icon: "sliders", size: "lg", active: inspectorOpen.value },
        ],
      },
    ],
  },
  {
    id: "insert",
    label: "插入",
    groups: [
      {
        id: "ins",
        label: "媒体",
        items: [
          { id: "img", label: "图片", icon: "image-plus", size: "lg" },
          { id: "chart", label: "图表", icon: "chart-bar", size: "lg" },
          { id: "table", label: "表格", icon: "table", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "design",
    label: "设计",
    groups: [
      {
        id: "theme",
        label: "主题配色",
        items: [
          { id: "palette", label: "变体", icon: "paintbrush", size: "lg", hasCaret: true },
          { id: "bg", label: "背景", icon: "paint-bucket", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "show",
    label: "放映",
    groups: [
      {
        id: "play",
        label: "演示",
        items: [
          { id: "present", label: "从头放映", icon: "play", size: "lg", shortcut: "F5" },
          { id: "notes", label: "备注", icon: "sticky-note", size: "lg", active: notesOpen.value },
        ],
      },
    ],
  },
])

function onCommand(id: string): void {
  if (id === "present") { isPresenting.value = true; viewMode.value = "present" }
  else if (id === "guides") showGuides.value = !showGuides.value
  else if (id === "notes") notesOpen.value = !notesOpen.value
  else if (id === "inspector") inspectorOpen.value = !inspectorOpen.value
  else statusNote.value = `执行：${id}`
}

function onViewModeChange(next: string): void {
  if (next === "present") {
    isPresenting.value = true
    viewMode.value = "present"
  } else {
    isPresenting.value = false
    viewMode.value = next
  }
}
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 线上 PptxEditor（裸单排工具条）"
    after-label="AFTER · PPTX GenOffice × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box">
        <PptxEditor
          :source="source"
          file-name="deck-structure.pptx"
          :is-dark="props.isDark"
          height="100%"
          :initial-zoom="0.68"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <RefinedPptxPlaybackView
        v-if="isPresenting"
        :source="source"
        file-name="deck-structure.pptx"
        :bp="bp"
        :initial-slide="Math.max(0, activeSlide - 1)"
        :reduce-motion="props.reduceMotion"
        :show-exit="true"
        @exit="isPresenting = false; viewMode = 'normal'"
        @slide-change="activeSlide = $event + 1"
      />
      <div
        v-else
        class="rf-shell"
        data-refine-v2
        data-refine-app="pptx"
        :data-refine-bp="bp"
        :data-refine-theme="props.isDark ? 'dark' : 'light'"
        :data-refine-reduce-motion="props.reduceMotion ? 'true' : 'false'"
      >
        <RefinedRibbonBar
          :tabs="ribbonTabs"
          :active-tab="activeRibbonTab"
          :collapsed="ribbonCollapsed"
          :nav-open="navOpen"
          :inspector-open="inspectorOpen"
          :is-mobile="bp === 'mobile'"
          file-name="deck-structure.pptx"
          app-badge="PPTX"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="navOpen = !navOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
          @command="onCommand"
        />

        <div class="rf-workspace">
          <!-- Left Filmstrip (docked on desktop, overlay drawer on tablet/mobile) -->
          <div v-if="navOpen && bp !== 'desktop'" class="rf-nav-scrim" @click="navOpen = false" />
          <aside
            v-if="navOpen"
            class="rf-nav-pane pp-strip"
            :class="{ 'rf-nav-pane--overlay': bp !== 'desktop' }"
          >
            <div v-if="bp !== 'desktop'" class="rf-nav-drawer-head">
              <span>幻灯片缩略图</span>
              <button type="button" class="rf-nav-drawer-close" aria-label="关闭缩略图" @click="navOpen = false">
                <KubaiIcon name="x" :size="15" />
              </button>
            </div>
            <div class="rf-nav-body rf-scroll-thin">
              <button
                v-for="s in slideCount"
                :key="s"
                type="button"
                class="pp-thumb"
                :class="{ 'pp-thumb--active': s === activeSlide }"
                @click="selectSlide(s)"
              >
                <span class="pp-thumb__num">{{ s }}</span>
                <div class="pp-thumb__card" :style="{ background: s === activeSlide ? slideBg : undefined }">
                  <div class="pp-thumb__bar" />
                  <div class="pp-thumb__t" />
                  <div class="pp-thumb__s" />
                </div>
              </button>
            </div>
          </aside>

          <!-- Center Stage + Expandable Speaker Notes Drawer -->
          <div class="pp-center">
            <div ref="ppCanvasRef" class="rf-canvas pp-canvas rf-scroll-thin">
              <div class="pp-canvas-inner">
                <div v-if="showGuides" class="pp-guide pp-guide--v" aria-hidden="true" />
                <div v-if="showGuides" class="pp-guide pp-guide--h" aria-hidden="true" />
                <div ref="ppFrameRef" class="pp-stage-frame" :style="stageFrameStyle">
                  <div class="pp-stage-clip">
                    <PptxStage
                      ref="stageRef"
                      class="pp-stage"
                      :zoom="1"
                      :enable-gesture-zoom="false"
                    />
                  </div>
                  <!-- Pure Office Transparent Object Transform Selection Box -->
                  <div
                    v-if="props.showSelection && activeSlide === 1 && Object.keys(titleBoxStyle).length > 0"
                    class="pp-sel-overlay"
                    :style="titleBoxStyle"
                  >
                    <RefinedSelectionOverlay
                      kind="object"
                      accent="var(--rf-accent)"
                      meta="420 × 128 px · 0°"
                      label="封面主标题文本框"
                      :compact="bp === 'mobile'"
                      :inline="false"
                      @action="(a) => statusNote = `对象操作：${a}`"
                    />
                  </div>
                </div>
              </div>
            </div>

            <div class="pp-notes">
              <button type="button" class="pp-notes__head" @click="notesOpen = !notesOpen">
                <KubaiIcon name="sticky-note" :size="13" />
                演讲者备注 · 第 {{ activeSlide }} 页
                <KubaiIcon :name="notesOpen ? 'chevron-down' : 'chevron-up'" :size="12" style="margin-left:auto" />
              </button>
              <textarea
                v-if="notesOpen"
                class="pp-notes__area"
                placeholder="在此记录本页讲解要点，放映时仅演讲者可见…"
                value="开场先交代本季度核心指标与跨团队交付节奏。"
              />
            </div>
          </div>

          <!-- Pure Office Inspector Pane -->
          <RefinedInspectorPane
            v-if="inspectorOpen"
            :presentation="inspectorPresentation"
            :active-tab="inspectorTab"
            scope-label="Slide 1 · 主标题文本框"
            :tabs="[
              { id: 'layout', label: '版式与对齐', icon: 'sliders' },
              { id: 'objects', label: '图层与对象', icon: 'layers', badge: 3 },
            ]"
            @update:active-tab="inspectorTab = $event as 'layout' | 'objects'"
            @close="inspectorOpen = false"
          >
            <template v-if="inspectorTab === 'layout'">
              <div class="rf-prop-sec">
                <div class="rf-prop-title">幻灯片背景</div>
                <div class="pp-swatches">
                  <button v-for="c in ['#ffffff', '#f8fafc', '#fef2f2', '#1e293b']" :key="c" type="button" :style="{ background: c }" :class="{ active: slideBg === c }" @click="slideBg = c" />
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">对齐与分布</div>
                <div class="pp-align-row">
                  <button type="button" title="左对齐"><KubaiIcon name="align-left" :size="15" /></button>
                  <button type="button" title="水平居中"><KubaiIcon name="align-center" :size="15" /></button>
                  <button type="button" title="右对齐"><KubaiIcon name="align-right" :size="15" /></button>
                  <button type="button" title="顶对齐"><KubaiIcon name="align-start-vertical" :size="15" /></button>
                  <button type="button" title="垂直居中"><KubaiIcon name="align-center-vertical" :size="15" /></button>
                  <button type="button" title="底对齐"><KubaiIcon name="align-end-vertical" :size="15" /></button>
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">几何与旋转</div>
                <div class="rf-prop-row"><span>宽度 × 高度</span><code style="font-size:11px;">420 × 128 px</code></div>
                <div class="rf-prop-row"><span>旋转角度</span><code style="font-size:11px;">0°</code></div>
              </div>
            </template>

            <template v-else>
              <div v-for="(obj, i) in ['主标题文本框', '副标题说明框', '右下角品牌标识']" :key="obj" class="rf-rev-card">
                <div class="rf-rev-card__head">
                  <span>{{ obj }}</span>
                  <span class="rf-rev-card__tag">层 {{ 3 - i }}</span>
                </div>
                <div style="font-size: 11px; color: var(--rf-text-muted);">{{ i === 0 ? '当前已选中 · 可拖动缩放与旋转' : '可见 · 未锁定' }}</div>
              </div>
            </template>
          </RefinedInspectorPane>
        </div>

        <RefinedStatusBar
          :left-items="[`幻灯片 ${activeSlide} / ${slideCount}`, '16:9 宽屏', showGuides ? '吸附参考线开' : '参考线关', statusNote]"
          status-badge="Slides Vermilion"
          :is-mobile="bp === 'mobile'"
          :view-modes="[
            { id: 'normal', label: '普通视图', icon: 'presentation' },
            { id: 'sorter', label: '幻灯片浏览', icon: 'layout-grid' },
            { id: 'present', label: '全屏放映', icon: 'play' },
          ]"
          :active-view-mode="viewMode"
          :zoom="displayZoomPct"
          :zoom-label="bp === 'mobile' && fitMode ? '适宽' : undefined"
          @update:active-view-mode="onViewModeChange"
          @step-zoom="onStepZoom"
          @slider-zoom="onSliderZoom"
          @reset-zoom="onResetZoom"
          @toggle-nav="navOpen = !navOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
        />
      </div>
    </template>
  </BeforeAfterSplitStage>
</template>

<style scoped>
.fill-box { width: 100%; height: 100%; }
.pp-strip { width: 184px; flex-basis: 184px; }
.pp-thumb {
  flex: 0 0 auto;
  display: flex;
  align-items: flex-start;
  gap: 7px;
  padding: 6px;
  border: 0;
  border-radius: 9px;
  background: transparent;
  cursor: pointer;
}
.pp-thumb:hover { background: var(--rf-chrome-card-hover); }
.pp-thumb--active { background: var(--rf-accent-soft); }
.pp-thumb__num {
  width: 16px;
  font-size: 11px;
  font-weight: 600;
  color: var(--rf-text-muted);
  text-align: right;
  padding-top: 2px;
}
.pp-thumb--active .pp-thumb__num { color: var(--rf-accent); }
.pp-thumb__card {
  flex: 1;
  aspect-ratio: 16 / 9;
  border-radius: 5px;
  background: #ffffff;
  padding: 7px;
  box-shadow: 0 1px 4px rgb(0 0 0 / 12%);
  border: 2px solid transparent;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.pp-thumb--active .pp-thumb__card { border-color: var(--rf-accent); }
.pp-thumb__bar { height: 4px; width: 32%; background: #d33922; border-radius: 2px; }
.pp-thumb__t { height: 5px; width: 82%; background: #262626; border-radius: 2px; margin-top: 4px; }
.pp-thumb__s { height: 3px; width: 60%; background: #9ca3af; border-radius: 2px; }
.pp-center { flex: 1 1 auto; display: flex; flex-direction: column; min-width: 0; min-height: 0; }
.pp-canvas {
  position: relative;
  overflow: auto;
  display: flex;
}
.pp-canvas-inner {
  flex: 1 0 auto;
  min-width: 100%;
  min-height: 100%;
  display: flex;
  padding: 14px 10px;
  box-sizing: border-box;
  position: relative;
}
.pp-stage-frame {
  position: relative;
  flex: 0 0 auto;
  margin: auto;
  background: #ffffff;
  border-radius: 6px;
  box-shadow: var(--rf-shadow-paper);
  overflow: visible;
  z-index: 14;
}
.pp-stage-clip {
  width: 100%;
  height: 100%;
  border-radius: 6px;
  overflow: hidden;
}
.pp-stage {
  width: 100%;
  height: 100%;
}
.pp-stage :deep(.pptx-stage__content) {
  width: 100%;
  height: 100%;
}
.pp-sel-overlay {
  position: absolute;
  z-index: 20;
  pointer-events: none;
}
.pp-guide { position: absolute; pointer-events: none; z-index: 12; }
.pp-guide--v { top: 0; bottom: 0; left: 50%; border-left: 1px dashed color-mix(in srgb, var(--rf-accent) 55%, transparent); }
.pp-guide--h { left: 0; right: 0; top: 50%; border-top: 1px dashed color-mix(in srgb, var(--rf-accent) 55%, transparent); }
.pp-notes {
  flex: 0 0 auto;
  background: var(--rf-panel-surface);
  border-top: var(--rf-hairline) solid var(--rf-border);
}
.pp-notes__head {
  width: 100%;
  display: flex;
  align-items: center;
  gap: 6px;
  height: 28px;
  padding: 0 12px;
  border: 0;
  background: transparent;
  color: var(--rf-text-secondary);
  font-size: 11.5px;
  font-weight: 500;
  cursor: pointer;
}
.pp-notes__area {
  width: 100%;
  height: 52px;
  border: 0;
  border-top: var(--rf-hairline) solid var(--rf-border-subtle);
  padding: 6px 12px;
  background: transparent;
  color: var(--rf-text);
  font-size: 12px;
  resize: none;
  outline: none;
}
.pp-swatches { display: flex; gap: 8px; }
.pp-swatches button { width: 28px; height: 28px; border-radius: 7px; border: 2px solid var(--rf-border); cursor: pointer; }
.pp-swatches button.active { border-color: var(--rf-accent); box-shadow: 0 0 0 2px var(--rf-accent-soft); }
.pp-align-row { display: flex; gap: 4px; }
.pp-align-row button { flex: 1; height: 28px; border: var(--rf-hairline) solid var(--rf-border); border-radius: 6px; background: var(--rf-field-bg); color: var(--rf-icon-ink); cursor: pointer; display: inline-flex; align-items: center; justify-content: center; gap: 4px; font-size: 11px; }
.pp-align-row button:hover { background: var(--rf-accent-soft); color: var(--rf-accent); border-color: var(--rf-accent); }
</style>

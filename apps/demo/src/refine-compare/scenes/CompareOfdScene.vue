<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, shallowRef, watch } from "vue"
import { OfdEditor, OfdPageCanvas, parseOfdBytes, type OfdDocument } from "@arcships/vue-ofd"
import { createDemoOfdSampleBytes } from "../../lib/demo-ofd-sample"
import BeforeAfterSplitStage, { type CompareMode, type RefineBreakpoint } from "../BeforeAfterSplitStage.vue"
import KubaiIcon from "../KubaiIcon.vue"
import RefinedRibbonBar, { type RibbonTabDef } from "../RefinedRibbonBar.vue"
import RefinedStatusBar from "../RefinedStatusBar.vue"
import RefinedInspectorPane, { type InspectorPresentation } from "../RefinedInspectorPane.vue"
import RefinedSelectionOverlay from "../RefinedSelectionOverlay.vue"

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

const ofdBytes = shallowRef<Uint8Array>(createDemoOfdSampleBytes())
const parsedDoc = shallowRef<OfdDocument | null>(null)
const ofCanvasRef = ref<HTMLElement | null>(null)
const canvasWidth = ref(390)
const activePage = ref(1)
let canvasRo: ResizeObserver | undefined

function measureCanvas(): void {
  if (ofCanvasRef.value && ofCanvasRef.value.clientWidth > 0) {
    canvasWidth.value = ofCanvasRef.value.clientWidth
  }
}

onMounted(async () => {
  try {
    parsedDoc.value = await parseOfdBytes(ofdBytes.value)
  } catch { /* fallback handled gracefully */ }
  measureCanvas()
  if (typeof ResizeObserver !== "undefined" && ofCanvasRef.value) {
    canvasRo = new ResizeObserver(measureCanvas)
    canvasRo.observe(ofCanvasRef.value)
  }
})

onBeforeUnmount(() => {
  canvasRo?.disconnect()
})

watch(ofCanvasRef, (el) => {
  if (el) {
    measureCanvas()
    canvasRo?.disconnect()
    if (typeof ResizeObserver !== "undefined") {
      canvasRo = new ResizeObserver(measureCanvas)
      canvasRo.observe(el)
    }
  }
})

const currentBp = computed<RefineBreakpoint>(() => {
  if (props.viewportWidth === null) return "desktop"
  if (props.viewportWidth <= 640) return "mobile"
  if (props.viewportWidth <= 960) return "tablet"
  return "desktop"
})

const pageCount = computed(() => Math.max(1, parsedDoc.value?.pages.length ?? 1))
const currentPage = computed(() => parsedDoc.value?.pages[Math.min(activePage.value - 1, pageCount.value - 1)] ?? null)

const MM_TO_PX = 96 / 25.4
const fitZoomPct = computed(() => {
  const page = currentPage.value
  const baseW = (page?.widthMm || 210) * MM_TO_PX
  const pad = currentBp.value === "mobile" ? 20 : 36
  const avail = Math.max(200, canvasWidth.value - pad)
  return Math.max(30, Math.min(100, Math.floor((avail / baseW) * 100)))
})

const activeRibbonTab = ref("seals")
const ribbonCollapsed = ref(false)
const navTab = ref<"seals" | "thumbs" | "outline">("seals")
const navOpen = ref(currentBp.value === "desktop")
const inspectorOpen = ref(currentBp.value === "desktop")
const inspectorTab = ref<"props" | "verify">("props")
const viewMode = ref("single")
const zoom = ref(90)
const mobileFitWidth = ref(currentBp.value === "mobile")
const effectiveZoom = computed(() =>
  currentBp.value === "mobile" && mobileFitWidth.value ? fitZoomPct.value : zoom.value,
)
const statusNote = ref("签章已核验")

watch(currentBp, (bp) => {
  const isDesk = bp === "desktop"
  navOpen.value = isDesk
  inspectorOpen.value = isDesk
  mobileFitWidth.value = bp === "mobile"
})

function onStepZoom(delta: number): void {
  if (currentBp.value === "mobile" && mobileFitWidth.value) {
    if (delta > 0) {
      mobileFitWidth.value = false
      zoom.value = 60
    }
    return
  }
  if (currentBp.value === "mobile" && delta < 0 && zoom.value <= 50) {
    mobileFitWidth.value = true
    return
  }
  mobileFitWidth.value = false
  zoom.value = Math.max(50, Math.min(200, zoom.value + delta))
}

function onSliderZoom(val: number): void {
  mobileFitWidth.value = false
  zoom.value = Math.max(50, Math.min(200, val))
}

function onResetZoom(): void {
  if (currentBp.value === "mobile") {
    if (mobileFitWidth.value) {
      mobileFitWidth.value = false
      zoom.value = 100
    } else {
      mobileFitWidth.value = true
    }
  } else {
    zoom.value = 100
  }
}

const inspectorPresentation = computed<InspectorPresentation>(() => {
  if (currentBp.value === "mobile") return "bottom-sheet"
  if (currentBp.value === "tablet") return "overlay-right"
  return "docked"
})

const ribbonTabs = computed<RibbonTabDef[]>(() => [
  {
    id: "view-tab",
    label: "查看",
    groups: [
      {
        id: "v",
        label: "浏览",
        items: [
          { id: "select", label: "选择", icon: "cursor-arrow", size: "lg" },
          { id: "search", label: "搜索", icon: "search", size: "lg" },
          { id: "zoom-in", label: "放大", icon: "zoom-in", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "seals",
    label: "电子签章",
    groups: [
      {
        id: "s",
        label: "签章与验签",
        items: [
          { id: "verify", label: "全部验签", icon: "shield-check", size: "lg", active: true },
          { id: "stamp", label: "加盖公章", icon: "rubber-stamp", size: "lg" },
          { id: "sign", label: "手写签名", icon: "signature", size: "lg" },
        ],
      },
      {
        id: "edit",
        label: "版式编辑",
        items: [
          { id: "annot", label: "批注", icon: "message-square-plus", size: "lg" },
          { id: "redact", label: "脱敏", icon: "shield", size: "lg" },
          { id: "export-pdf", label: "转 PDF", icon: "file-output", size: "lg" },
        ],
      },
      {
        id: "export-q",
        label: "输出与视图",
        items: [
          { id: "save-q", label: "增量保存", icon: "save", size: "lg" },
          { id: "print-q", label: "打印", icon: "printer", size: "lg" },
          { id: "panel-q", label: "签章面板", icon: "sliders", size: "lg", active: inspectorOpen.value },
        ],
      },
    ],
  },
  {
    id: "export",
    label: "导出",
    groups: [
      {
        id: "e",
        label: "输出",
        items: [
          { id: "save", label: "增量保存", icon: "save", size: "lg" },
          { id: "pdf", label: "导出 PDF", icon: "file-output", size: "lg" },
          { id: "print", label: "打印", icon: "printer", size: "lg" },
        ],
      },
    ],
  },
])
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 线上 OfdEditor（裸 HTML 控件）"
    after-label="AFTER · OFD 印章红 × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box of-before">
        <OfdEditor
          :source="ofdBytes"
          file-name="demo-sample.ofd"
          locale="zh-CN"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <div
        class="rf-shell"
        data-refine-v2
        data-refine-app="ofd"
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
          file-name="demo-sample.ofd"
          app-badge="OFD"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="navOpen = !navOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
          @command="(id) => { if (id === 'panel-q') inspectorOpen = !inspectorOpen; else if (id === 'verify') { inspectorOpen = true; inspectorTab = 'verify' } else if (id === 'zoom-in') onStepZoom(10); else statusNote = `执行：${id}` }"
        />

        <div class="rf-workspace">
          <div v-if="navOpen && bp !== 'desktop'" class="rf-nav-scrim" @click="navOpen = false" />
          <aside
            v-if="navOpen"
            class="rf-nav-pane"
            :class="{ 'rf-nav-pane--overlay': bp !== 'desktop' }"
          >
            <div v-if="bp !== 'desktop'" class="rf-nav-drawer-head">
              <span>签章与导航</span>
              <button type="button" class="rf-nav-drawer-close" aria-label="关闭导航" @click="navOpen = false">
                <KubaiIcon name="x" :size="15" />
              </button>
            </div>
            <div class="rf-nav-tabs">
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'seals' }" @click="navTab = 'seals'">
                <KubaiIcon name="shield-check" :size="12" /> 验签
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'thumbs' }" @click="navTab = 'thumbs'">
                <KubaiIcon name="gallery-thumbnails" :size="12" /> 页面
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'outline' }" @click="navTab = 'outline'">
                <KubaiIcon name="list-tree" :size="12" /> 大纲
              </button>
            </div>
            <div class="rf-nav-body rf-scroll-thin">
              <template v-if="navTab === 'thumbs'">
                <button
                  v-for="p in pageCount"
                  :key="p"
                  type="button"
                  class="of-thumb"
                  :class="{ 'of-thumb--active': p === activePage }"
                  @click="activePage = p; if (bp !== 'desktop') navOpen = false"
                >
                  <div class="of-thumb__sheet">
                    <div class="of-thumb__bar" />
                    <div class="of-thumb__line" />
                    <div class="of-thumb__line of-thumb__line--sm" />
                  </div>
                  <span class="of-thumb__num">第 {{ p }} 页</span>
                </button>
              </template>
              <template v-else>
                <div class="of-seal-card">
                  <div class="of-seal-card__head">
                    <KubaiIcon name="shield-check" :size="16" icon-style="duotone" color="var(--rf-ok)" />
                    <strong>签章有效</strong>
                  </div>
                  <div class="of-seal-meta">签发方：国家标准演示 CA</div>
                  <div class="of-seal-meta">标准：GB/T 33190-2016</div>
                  <div class="of-seal-meta">摘要：SM3 / SM2 验签通过</div>
                </div>
                <div class="of-hint-card">
                  <strong>统一外壳升级</strong>
                  <span>OFD 从裸 HTML 按钮升级为与 DOCX/XLSX/PDF 完全同级的一等公民外壳。</span>
                </div>
              </template>
            </div>
          </aside>

          <!-- Center Elevated Paper rendering REAL OfdPageCanvas! -->
          <div ref="ofCanvasRef" class="rf-canvas of-canvas rf-scroll-thin" :class="{ 'of-canvas--mobile': bp === 'mobile' }">
            <div class="of-canvas-inner">
              <div v-if="parsedDoc && currentPage" class="of-paper">
                <OfdPageCanvas
                  :doc="parsedDoc"
                  :page="currentPage"
                  :zoom="effectiveZoom / 100"
                  :show-seals="true"
                />
                <!-- Pure Office Region Selection Overlay anchored inside paper -->
                <div
                  v-if="props.showSelection && activePage === 1"
                  class="of-sel-overlay"
                  :class="{ 'of-sel-overlay--mobile': bp === 'mobile' }"
                >
                  <RefinedSelectionOverlay
                    kind="region"
                    accent="#b91c1c"
                    label="签章区域 · 36×36 mm"
                    :compact="bp === 'mobile'"
                    :inline="true"
                    :actions="[
                      { id: 'verify', label: '验签', icon: 'shield-check' },
                      { id: 'comment', label: '批注', icon: 'message-square-plus' },
                      { id: 'redact', label: '脱敏', icon: 'eye-off' },
                      { id: 'copy', label: '复制引用', icon: 'copy' },
                    ]"
                    @action="(a) => statusNote = `签章区域：${a}`"
                  />
                </div>
              </div>
              <div v-else class="of-loading">正在解析 OFD 版式…</div>
            </div>
          </div>

          <RefinedInspectorPane
            v-if="inspectorOpen"
            :presentation="inspectorPresentation"
            :active-tab="inspectorTab"
            scope-label="demo-sample.ofd · 电子公文"
            :tabs="[
              { id: 'props', label: '签章与版式', icon: 'sliders' },
              { id: 'verify', label: '验签详情', icon: 'shield-check', badge: 1 },
            ]"
            @update:active-tab="inspectorTab = $event as 'props' | 'verify'"
            @close="inspectorOpen = false"
          >
            <template v-if="inspectorTab === 'props'">
              <div class="rf-prop-sec">
                <div class="rf-prop-title">文档合规信息</div>
                <div class="of-kv"><span>格式标准</span><strong>GB/T 33190-2016</strong></div>
                <div class="of-kv"><span>总页数</span><strong>{{ parsedDoc?.pages.length ?? 1 }} 页</strong></div>
                <div class="of-kv"><span>印章状态</span><strong style="color: var(--rf-ok)">有效</strong></div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">无损编辑提示</div>
                <p class="of-note">若文档含数字签章，原位改字会自动提示可能破坏签名，推荐改用增量批注或骑缝章。</p>
              </div>
            </template>

            <template v-else>
              <div class="rf-rev-card">
                <div class="rf-rev-card__head">
                  <span>国家标准演示 CA</span>
                  <span class="rf-rev-card__tag" style="background: var(--rf-ok-soft); color: var(--rf-ok)">有效</span>
                </div>
                <div class="of-kv"><span>算法</span><code>SM3 / SM2</code></div>
                <div class="of-kv"><span>范围</span><code>第 1 页 · 全文摘要</code></div>
                <div class="of-kv"><span>签章位置</span><code>36 × 36 mm</code></div>
              </div>
            </template>
          </RefinedInspectorPane>
        </div>

        <RefinedStatusBar
          :left-items="[`第 ${activePage} / ${pageCount} 页`, 'GB/T 33190-2016', statusNote]"
          status-badge="电子签章有效"
          :is-mobile="bp === 'mobile'"
          :view-modes="[
            { id: 'single', label: '单页', icon: 'file-text' },
            { id: 'spread', label: '双页', icon: 'columns-2' },
          ]"
          :active-view-mode="viewMode"
          :zoom="effectiveZoom"
          :zoom-label="bp === 'mobile' && mobileFitWidth ? '适宽' : undefined"
          @update:active-view-mode="viewMode = $event"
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
.fill-box { width: 100%; height: 100%; overflow: auto; }
.of-before { background: #ffffff; }
.of-canvas {
  display: block;
  overflow: auto;
  padding: 24px 16px;
  position: relative;
}
.of-canvas--mobile {
  padding: 12px 10px;
}
.of-canvas-inner {
  display: flex;
  min-width: 100%;
  min-height: 100%;
  align-items: flex-start;
}
.of-paper {
  position: relative;
  flex: 0 0 auto;
  width: max-content;
  margin: 0 auto;
  background: #ffffff;
  border-radius: 4px;
  box-shadow: var(--rf-shadow-paper);
}
.of-sel-overlay {
  position: absolute;
  right: 6%;
  top: 38%;
  width: min(280px, 84%);
  z-index: 20;
  pointer-events: none;
}
.of-sel-overlay :deep(button) {
  pointer-events: auto;
}
.of-sel-overlay--mobile {
  left: 6%;
  right: 6%;
  top: auto;
  bottom: 18%;
  width: auto;
}
.of-thumb {
  flex: 0 0 auto;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 5px;
  padding: 8px;
  border: var(--rf-hairline) solid transparent;
  border-radius: 9px;
  background: transparent;
  cursor: pointer;
  color: var(--rf-text-secondary);
}
.of-thumb:hover { background: var(--rf-chrome-card-hover); }
.of-thumb--active {
  background: var(--rf-accent-soft);
  border-color: color-mix(in srgb, var(--rf-accent) 45%, transparent);
  color: var(--rf-accent);
}
.of-thumb__sheet {
  width: 84px;
  aspect-ratio: 210 / 297;
  border-radius: 4px;
  background: #ffffff;
  box-shadow: 0 1px 4px rgb(0 0 0 / 12%);
  padding: 10px 8px;
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.of-thumb__bar { height: 2px; width: 100%; background: #b91c1c; border-radius: 2px; margin-top: 8px; }
.of-thumb__line { height: 3px; width: 88%; background: #cbd5e1; border-radius: 2px; }
.of-thumb__line--sm { width: 62%; }
.of-thumb__num { font-size: 11px; font-weight: 600; }
.of-loading { font-size: 13px; color: var(--rf-text-muted); padding: 48px; }
.of-seal-card {
  flex: 0 0 auto;
  padding: 10px;
  border-radius: 9px;
  background: var(--rf-ok-soft);
  border: var(--rf-hairline) solid var(--rf-ok-border);
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.of-seal-card__head { display: flex; align-items: center; gap: 6px; font-size: 12.5px; color: var(--rf-ok); }
.of-seal-meta { font-size: 11px; color: var(--rf-text-secondary); }
.of-hint-card {
  flex: 0 0 auto;
  padding: 10px;
  border-radius: 9px;
  background: var(--rf-accent-soft);
  color: var(--rf-text);
  font-size: 11.5px;
  line-height: 1.45;
  display: flex;
  flex-direction: column;
  gap: 4px;
}
.of-kv { display: flex; justify-content: space-between; font-size: 12px; gap: 8px; }
.of-kv code { font-size: 11px; font-family: var(--rf-font-mono); color: var(--rf-text-secondary); }
.of-note { margin: 0; font-size: 11.5px; color: var(--rf-text-muted); line-height: 1.45; }
</style>

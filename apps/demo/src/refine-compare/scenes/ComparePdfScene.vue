<script setup lang="ts">
import { computed, nextTick, ref, watch } from "vue"
import { PdfEditor, PdfViewer } from "@arcships/vue-pdf"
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

const pdfSrc = `${globalThis.location.origin}/samples/sample.pdf`
const urlPolicy = {
  baseUrl: globalThis.location.origin,
  allowRelativeUrl: true,
  allowedProtocols: ["http:", "https:"],
  allowedOrigins: [globalThis.location.origin],
  allowHttpOnLocalhost: true,
}

const currentBp = computed<RefineBreakpoint>(() => {
  if (props.viewportWidth === null) return "desktop"
  if (props.viewportWidth <= 640) return "mobile"
  if (props.viewportWidth <= 960) return "tablet"
  return "desktop"
})

interface PdfViewerExposed {
  setZoom: (z: number) => void
  setFitMode: (m: "fit-width" | "fit-page" | null) => void
  getZoom: () => number
  rotateBy: (dir: 1 | -1) => void
  setActivePage: (page: number) => void
}

const pdfViewerRef = ref<PdfViewerExposed | null>(null)
const activeRibbonTab = ref("annotate")
const ribbonCollapsed = ref(false)
const navTab = ref<"thumbs" | "outline" | "annots">("thumbs")
const navOpen = ref(currentBp.value === "desktop")
const inspectorOpen = ref(currentBp.value === "desktop")
const inspectorTab = ref<"props" | "list">("props")
const viewMode = ref<"single" | "continuous" | "spread">("single")
const activePage = ref(1)
const pageCount = ref(1)
const zoom = ref(100)
const mobileFitWidth = ref(currentBp.value === "mobile")
const regionVisible = ref(true)
const statusNote = ref("就绪")
const annotColor = ref("#ef4444")

watch(currentBp, (bp) => {
  const isDesk = bp === "desktop"
  navOpen.value = isDesk
  inspectorOpen.value = isDesk
  mobileFitWidth.value = bp === "mobile"
  if (bp === "mobile") {
    void nextTick(() => pdfViewerRef.value?.setFitMode("fit-width"))
  }
})

function onPdfZoomChange(z: number): void {
  zoom.value = Math.round(z * 100)
}

function onStepZoom(delta: number): void {
  if (currentBp.value === "mobile" && mobileFitWidth.value) {
    mobileFitWidth.value = false
    const next = delta > 0
      ? Math.min(200, Math.max(70, Math.ceil((zoom.value + 5) / 10) * 10))
      : Math.max(40, Math.floor((zoom.value - 5) / 10) * 10)
    pdfViewerRef.value?.setZoom(next / 100)
    return
  }
  if (currentBp.value === "mobile" && delta < 0 && zoom.value <= 60) {
    mobileFitWidth.value = true
    pdfViewerRef.value?.setFitMode("fit-width")
    return
  }
  mobileFitWidth.value = false
  const next = Math.max(50, Math.min(200, zoom.value + delta))
  pdfViewerRef.value?.setZoom(next / 100)
}

function onSliderZoom(val: number): void {
  mobileFitWidth.value = false
  pdfViewerRef.value?.setZoom(Math.max(50, Math.min(200, val)) / 100)
}

function onResetZoom(): void {
  if (currentBp.value === "mobile") {
    if (mobileFitWidth.value) {
      mobileFitWidth.value = false
      pdfViewerRef.value?.setZoom(1)
    } else {
      mobileFitWidth.value = true
      pdfViewerRef.value?.setFitMode("fit-width")
    }
  } else {
    pdfViewerRef.value?.setZoom(1)
  }
}

const inspectorPresentation = computed<InspectorPresentation>(() => {
  if (currentBp.value === "mobile") return "bottom-sheet"
  if (currentBp.value === "tablet") return "overlay-right"
  return "docked"
})

const annotations = ref([
  { id: "a1", page: "第 1 页", kind: "高亮", text: "统一 Kubai 图标与右侧检查器，补齐底部状态栏与缩放滑杆。" },
  { id: "a2", page: "第 1 页", kind: "区域选区", text: "框选区域支持 8 方向缩放控制柄与快捷高亮/批注/脱敏操作。" },
])

const ribbonTabs = computed<RibbonTabDef[]>(() => [
  {
    id: "home",
    label: "开始",
    groups: [
      {
        id: "nav",
        label: "浏览",
        items: [
          { id: "select", label: "选择", icon: "cursor-arrow", size: "lg" },
          { id: "hand", label: "抓手", icon: "hand", size: "lg" },
          { id: "search", label: "搜索", icon: "search", size: "lg", shortcut: "Ctrl+F" },
          { id: "rotate", label: "旋转", icon: "rotate-cw", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "annotate",
    label: "批注",
    groups: [
      {
        id: "mark",
        label: "标记工具",
        items: [
          { id: "hl", label: "高亮", icon: "highlighter", size: "lg", active: true },
          { id: "pen", label: "画笔", icon: "pen", size: "lg" },
          { id: "note", label: "便签", icon: "sticky-note", size: "lg" },
          { id: "stamp", label: "图章", icon: "rubber-stamp", size: "lg" },
          { id: "sign", label: "签名", icon: "signature", size: "lg" },
        ],
      },
      {
        id: "forms-q",
        label: "安全与表单",
        items: [
          { id: "redact-q", label: "脱敏", icon: "shield", size: "lg" },
          { id: "text-q", label: "文本框", icon: "text-cursor-input", size: "lg" },
          { id: "region-toggle", label: "区域选区", icon: "square", size: "lg", active: regionVisible.value, desc: "显示 / 隐藏页面区域选框" },
        ],
      },
      {
        id: "export-q",
        label: "页面与输出",
        items: [
          { id: "rot-q", label: "旋转", icon: "rotate-cw", size: "lg" },
          { id: "print-q", label: "打印", icon: "printer", size: "lg" },
          { id: "dl-q", label: "导出", icon: "download", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "edit",
    label: "编辑",
    groups: [
      {
        id: "ed",
        label: "内容",
        items: [
          { id: "txt", label: "添加文字", icon: "type", size: "lg" },
          { id: "redact", label: "脱敏涂黑", icon: "shield", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "page",
    label: "页面",
    groups: [
      {
        id: "pg",
        label: "组织",
        items: [
          { id: "rot", label: "旋转", icon: "rotate-cw", size: "lg" },
          { id: "print", label: "打印", icon: "printer", size: "lg" },
          { id: "dl", label: "导出", icon: "download", size: "lg" },
        ],
      },
    ],
  },
])

function onCommand(id: string): void {
  if (id === "region-toggle") regionVisible.value = !regionVisible.value
  else if (id === "rotate" || id === "rot-q" || id === "rot") {
    pdfViewerRef.value?.rotateBy(1)
    statusNote.value = "页面已顺时针旋转 90°"
  } else statusNote.value = `执行：${id}`
}
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 线上 PdfEditor（混用 HugeIcon，无状态栏）"
    after-label="AFTER · PDF GenOffice × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box">
        <PdfEditor
          :src="pdfSrc"
          file-name="sample.pdf"
          :url-policy="urlPolicy"
          default-zoom="fit-width"
          default-mode="annotate"
          :is-dark="props.isDark"
          style="width: 100%; height: 100%;"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <div
        class="rf-shell"
        data-refine-v2
        data-refine-app="pdf"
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
          file-name="sample.pdf"
          app-badge="PDF"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="navOpen = !navOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
          @command="onCommand"
        />

        <div class="rf-workspace">
          <div v-if="navOpen && bp !== 'desktop'" class="rf-nav-scrim" @click="navOpen = false" />
          <aside
            v-if="navOpen"
            class="rf-nav-pane"
            :class="{ 'rf-nav-pane--overlay': bp !== 'desktop' }"
          >
            <div v-if="bp !== 'desktop'" class="rf-nav-drawer-head">
              <span>页面与批注</span>
              <button type="button" class="rf-nav-drawer-close" aria-label="关闭导航" @click="navOpen = false">
                <KubaiIcon name="x" :size="15" />
              </button>
            </div>
            <div class="rf-nav-tabs">
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'thumbs' }" @click="navTab = 'thumbs'">
                <KubaiIcon name="gallery-thumbnails" :size="12" /> 页面
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'outline' }" @click="navTab = 'outline'">
                <KubaiIcon name="list-tree" :size="12" /> 目录
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'annots' }" @click="navTab = 'annots'">
                <KubaiIcon name="message-square" :size="12" /> 批注
              </button>
            </div>
            <div class="rf-nav-body rf-scroll-thin">
              <div v-for="a in annotations" :key="a.id" class="pd-note-card">
                <div class="pd-note-card__t">{{ a.kind }} · {{ a.page }}</div>
                <div class="pd-note-card__b">{{ a.text }}</div>
              </div>
            </div>
          </aside>

          <div class="rf-canvas pd-canvas" :class="{ 'pd-canvas--mobile': bp === 'mobile' }">
            <PdfViewer
              ref="pdfViewerRef"
              :src="pdfSrc"
              file-name="sample.pdf"
              :url-policy="urlPolicy"
              :show-toolbar="false"
              :is-dark="props.isDark"
              :min-zoom="0.3"
              :max-zoom="2"
              :page-layout="viewMode"
              default-zoom="fit-width"
              style="width: 100%; height: 100%;"
              @zoom-change="onPdfZoomChange"
              @active-page-change="(p) => activePage = p"
              @page-count-change="(n) => pageCount = Math.max(1, n)"
            >
              <template #page-overlay="{ pageNumber }">
                <div
                  v-if="props.showSelection && regionVisible && pageNumber === 1"
                  class="pd-sel-overlay"
                >
                  <RefinedSelectionOverlay
                    kind="region"
                    :accent="annotColor"
                    label="区域选区 #1 · 340×118 pt"
                    :compact="bp === 'mobile'"
                    :inline="true"
                    @action="(act) => { if (act === 'cancel') regionVisible = false; else statusNote = `选区：${act}` }"
                  />
                </div>
              </template>
            </PdfViewer>
          </div>

          <!-- Pure Office Inspector Pane -->
          <RefinedInspectorPane
            v-if="inspectorOpen"
            :presentation="inspectorPresentation"
            :active-tab="inspectorTab"
            scope-label="sample.pdf · 区域选区 #1"
            :tabs="[
              { id: 'props', label: '批注属性', icon: 'sliders' },
              { id: 'list', label: '批注列表', icon: 'message-square', badge: annotations.length },
            ]"
            @update:active-tab="inspectorTab = $event as 'props' | 'list'"
            @close="inspectorOpen = false"
          >
            <template v-if="inspectorTab === 'props'">
              <div class="rf-prop-sec">
                <div class="rf-prop-title">标记与选区颜色</div>
                <div class="pd-colors">
                  <button
                    v-for="c in ['#ef4444', '#facc15', '#2563eb', '#16a34a']"
                    :key="c"
                    type="button"
                    :style="{ background: c }"
                    :class="{ active: annotColor === c }"
                    :aria-label="`颜色 ${c}`"
                    @click="annotColor = c"
                  />
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">选区尺寸（pt）</div>
                <div class="rf-prop-row"><span>宽高</span><code style="font-size:11px;">340 × 118 pt</code></div>
                <div class="rf-prop-row"><span>页码</span><code style="font-size:11px;">第 1 页</code></div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">安全与导出</div>
                <p class="pd-hint">所有批注与脱敏均通过增量更新保留原始字节前缀。</p>
              </div>
            </template>

            <template v-else>
              <div v-for="a in annotations" :key="a.id" class="rf-rev-card">
                <div class="rf-rev-card__head">
                  <span>{{ a.kind }}</span>
                  <span class="rf-rev-card__tag">{{ a.page }}</span>
                </div>
                <div class="pd-hint">{{ a.text }}</div>
              </div>
            </template>
          </RefinedInspectorPane>
        </div>

        <RefinedStatusBar
          :left-items="[`第 ${activePage} / ${pageCount} 页`, 'PDFium 原生渲染', statusNote]"
          status-badge="已补齐底部状态栏"
          :is-mobile="bp === 'mobile'"
          :view-modes="[
            { id: 'single', label: '单页', icon: 'file-text' },
            { id: 'continuous', label: '连续', icon: 'layers' },
            { id: 'spread', label: '双页', icon: 'columns-2' },
          ]"
          :active-view-mode="viewMode"
          :zoom="zoom"
          :zoom-label="bp === 'mobile' && mobileFitWidth ? '适宽' : undefined"
          @update:active-view-mode="(m) => viewMode = m as 'single' | 'continuous' | 'spread'"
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
.pd-canvas { position: relative; overflow: hidden; }
.pd-canvas--mobile :deep(.pdf-frame-wrap) { padding: 10px 8px; }
.pd-sel-overlay {
  position: absolute;
  left: 7%;
  right: 7%;
  top: 34%;
  z-index: 6;
  pointer-events: none;
}
.pd-sel-overlay :deep(button) {
  pointer-events: auto;
}
.pd-note-card {
  flex: 0 0 auto;
  padding: 8px 10px;
  border-radius: 8px;
  background: var(--rf-panel-surface);
  border: var(--rf-hairline) solid var(--rf-border);
  border-left: 2.5px solid var(--rf-accent);
  display: flex;
  flex-direction: column;
  gap: 3px;
}
.pd-note-card__t { font-size: 11.5px; font-weight: 600; }
.pd-note-card__b { font-size: 11px; color: var(--rf-text-secondary); line-height: 1.4; }
.pd-colors { display: flex; gap: 8px; }
.pd-colors button { width: 24px; height: 24px; border-radius: 50%; border: 2px solid transparent; cursor: pointer; }
.pd-colors button.active { border-color: var(--rf-text); box-shadow: 0 0 0 2px var(--rf-accent-soft); }
.pd-hint { margin: 0; font-size: 11.5px; color: var(--rf-text-muted); line-height: 1.45; }
</style>

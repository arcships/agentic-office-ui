<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { useXlsxViewerController, XlsxViewer } from "@arcships/vue-xlsx"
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

const urlPolicy = {
  baseUrl: globalThis.location.href,
  allowRelativeUrl: true,
  allowedProtocols: ["https:"],
  allowedOrigins: [globalThis.location.origin],
  allowHttpOnLocalhost: true,
}

const beforeController = useXlsxViewerController({
  src: "/samples/financial-model.xlsx",
  fileName: "financial-model.xlsx",
  readOnly: false,
  useWorker: true,
  urlPolicy,
})

const controller = useXlsxViewerController({
  src: "/samples/financial-model.xlsx",
  fileName: "financial-model.xlsx",
  readOnly: false,
  useWorker: true,
  urlPolicy,
})

const currentBp = computed<RefineBreakpoint>(() => {
  if (props.viewportWidth === null) return "desktop"
  if (props.viewportWidth <= 640) return "mobile"
  if (props.viewportWidth <= 960) return "tablet"
  return "desktop"
})

const MOBILE_FIT_ZOOM = 75

const activeRibbonTab = ref("home")
const ribbonCollapsed = ref(false)
const inspectorOpen = ref(currentBp.value === "desktop")
const inspectorTab = ref<"fmt" | "comments">("fmt")
const viewMode = ref("normal")
const zoom = ref(100)
const mobileFitWidth = ref(currentBp.value === "mobile")
const effectiveZoom = computed(() =>
  currentBp.value === "mobile" && mobileFitWidth.value ? MOBILE_FIT_ZOOM : zoom.value,
)
const formulaExpanded = ref(false)
const showBorderPop = ref(false)
const showFxPop = ref(false)
const formulaText = ref("=SUM(B4:E4)*1.08")
const statusNote = ref("就绪")
const numFmt = ref("currency")

const gridWrapRef = ref<HTMLElement | null>(null)
const cornerMetrics = ref({ w: 40, h: 24, wrapW: 800 })
const isGridScrolled = ref(false)
let gridRo: ResizeObserver | undefined
let syncRaf = 0

function measureGridOverlay(): void {
  const wrap = gridWrapRef.value
  if (!wrap) return
  const corner = wrap.querySelector<HTMLElement>(".xlsx-grid__corner")
  const viewport = wrap.querySelector<HTMLElement>(".xlsx-grid__viewport")
  const wr = wrap.getBoundingClientRect()
  const cr = corner?.getBoundingClientRect()
  const scaleX = wrap.offsetWidth > 0 && wr.width > 0 ? wr.width / wrap.offsetWidth : 1
  const scaleY = wrap.offsetHeight > 0 && wr.height > 0 ? wr.height / wrap.offsetHeight : 1
  cornerMetrics.value = {
    w: cr && cr.width > 0 ? Math.round(cr.width / scaleX) : 40,
    h: cr && cr.height > 0 ? Math.round(cr.height / scaleY) : 24,
    wrapW: wrap.clientWidth || 800,
  }
  isGridScrolled.value = Boolean(viewport && (viewport.scrollLeft > 2 || viewport.scrollTop > 2))
}

function scheduleGridMeasure(): void {
  if (syncRaf) cancelAnimationFrame(syncRaf)
  syncRaf = requestAnimationFrame(() => {
    syncRaf = 0
    measureGridOverlay()
  })
}

function onGridScroll(): void {
  scheduleGridMeasure()
}

onMounted(async () => {
  await nextTick()
  scheduleGridMeasure()
  if (typeof ResizeObserver !== "undefined" && gridWrapRef.value) {
    gridRo = new ResizeObserver(scheduleGridMeasure)
    gridRo.observe(gridWrapRef.value)
  }
})

onBeforeUnmount(() => {
  if (syncRaf) cancelAnimationFrame(syncRaf)
  gridRo?.disconnect()
})

const showRangeOverlay = computed(() =>
  props.showSelection
  && controller.activeTabIndex === 0
  && !isGridScrolled.value
  && (currentBp.value === "mobile" ? mobileFitWidth.value : effectiveZoom.value === 100),
)

const xlSelStyle = computed<Record<string, string>>(() => {
  const scale = effectiveZoom.value / 100
  const { w: cornerW, h: cornerH, wrapW } = cornerMetrics.value
  const left = Math.round(cornerW + 143 * scale)
  const top = Math.round(cornerH + 22 * scale)
  const width = Math.max(120, Math.round(Math.min(wrapW - left - 6, 408 * scale)))
  return {
    left: `${left}px`,
    top: `${top}px`,
    width: `${width}px`,
    maxWidth: "none",
    "--xl-range-h": `${Math.round(88 * scale)}px`,
  }
})

function applyControllerZoom(pct: number): void {
  const clamped = Math.max(50, Math.min(200, Math.round(pct)))
  if (controller.isLoading) return
  if (Math.abs((controller.zoomScale ?? 100) - clamped) < 0.5) return
  controller.setZoomScale(clamped)
}

watch(
  [effectiveZoom, () => controller.activeTabIndex, () => controller.isLoading],
  () => {
    applyControllerZoom(effectiveZoom.value)
    void nextTick(scheduleGridMeasure)
  },
  { immediate: true },
)

watch(
  () => controller.zoomScale,
  (next) => {
    if (controller.isLoading || typeof next !== "number" || !Number.isFinite(next)) return
    if (Math.abs(next - effectiveZoom.value) >= 1) {
      mobileFitWidth.value = false
      zoom.value = Math.max(50, Math.min(200, Math.round(next)))
    }
  },
)

watch(currentBp, (bp) => {
  inspectorOpen.value = bp === "desktop"
  mobileFitWidth.value = bp === "mobile"
  void nextTick(scheduleGridMeasure)
})

function onStepZoom(delta: number): void {
  if (currentBp.value === "mobile" && mobileFitWidth.value) {
    mobileFitWidth.value = false
    zoom.value = delta > 0 ? 90 : 60
    return
  }
  const next = Math.max(50, Math.min(200, zoom.value + delta))
  zoom.value = next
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

const borderIcons = [
  { name: "border-all", label: "所有框线" },
  { name: "border-top", label: "上框线" },
  { name: "border-bottom", label: "下框线" },
  { name: "border-left", label: "左框线" },
  { name: "border-right", label: "右框线" },
  { name: "border-none", label: "无框线" },
]

const tabColors = ["#4fa16b", "#3276cd", "#d97706", "#ef4444", "#8b5cf6"]
const fallbackTabs = [
  { id: "assumptions", index: 0, name: "Assumptions" },
  { id: "pnl", index: 1, name: "P&L" },
  { id: "notes", index: 2, name: "Notes" },
]
const visibleTabs = computed(() =>
  controller.tabs.length > 0 ? controller.tabs : fallbackTabs,
)

const comments = ref([
  { id: "c1", cell: "F4:F12", author: "张明轩", body: "建议补充 YoY 增长率公式：=IFERROR((E4-D4)/D4, 0)" },
  { id: "c2", cell: "G4:G12", author: "王语嫣", body: "毛利率低于 18% 时自动高亮为浅红预警底纹。" },
])

const ribbonTabs = computed<RibbonTabDef[]>(() => [
  {
    id: "home",
    label: "开始",
    groups: [
      {
        id: "clip",
        label: "剪贴板",
        items: [
          { id: "paste", label: "粘贴", icon: "clipboard-paste", size: "lg", shortcut: "Ctrl+V" },
        ],
        rows: [
          [{ id: "copy", label: "复制", icon: "copy", shortcut: "Ctrl+C" }],
          [{ id: "brush", label: "格式刷", icon: "paintbrush", desc: "复制单元格样式" }],
        ],
      },
      {
        id: "cells",
        label: "单元格与框线",
        rows: [
          [
            { id: "border-pop", label: "边框", icon: "border-all", hasCaret: true, desc: "展开 6 种标准边框" },
            { id: "merge", label: "合并", icon: "merge-cells", desc: "合并居中单元格" },
            { id: "split", label: "拆分", icon: "split-cells", desc: "拆分单元格" },
          ],
          [
            { id: "row-add", label: "插行", icon: "row-insert-below", desc: "下方插入行" },
            { id: "col-add", label: "插列", icon: "column-insert", desc: "插入列" },
            { id: "row-del", label: "删行", icon: "row-delete", desc: "删除选中行" },
          ],
        ],
      },
      {
        id: "num",
        label: "数字与排版",
        rows: [
          [
            { id: "cur", label: "货币", icon: "currency-dollar", active: numFmt.value === "currency" },
            { id: "pct", label: "百分比", icon: "percent", active: numFmt.value === "percent" },
          ],
          [
            { id: "wrap", label: "换行", icon: "wrap-text" },
            { id: "filter", label: "筛选", icon: "filter" },
          ],
        ],
      },
      {
        id: "data-q",
        label: "图表与计算",
        items: [
          { id: "chart-col", label: "柱状图", icon: "chart-column-increasing", size: "lg" },
          { id: "chart-pie", label: "饼图", icon: "chart-pie", size: "lg" },
          { id: "fx", label: "函数", icon: "function", size: "lg" },
          { id: "sum-q", label: "求和", icon: "sigma", size: "lg" },
        ],
      },
      {
        id: "view-q",
        label: "视图与面板",
        items: [
          { id: "freeze", label: "冻结", icon: "snowflake", size: "lg" },
          { id: "grid-off-q", label: "网格线", icon: "grid-off", size: "lg" },
          { id: "fmt-pane", label: "属性", icon: "sliders", size: "lg", active: inspectorOpen.value },
        ],
      },
    ],
  },
  {
    id: "insert",
    label: "插入",
    groups: [
      {
        id: "viz",
        label: "图表与对象",
        items: [
          { id: "chart-col", label: "柱状图", icon: "chart-column-increasing", size: "lg" },
          { id: "chart-line", label: "折线图", icon: "chart-line", size: "lg" },
          { id: "chart-pie", label: "饼图", icon: "chart-pie", size: "lg" },
          { id: "table", label: "超级表", icon: "table", size: "lg" },
          { id: "comment", label: "批注", icon: "message-square-plus", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "formulas",
    label: "公式",
    groups: [
      {
        id: "fn",
        label: "函数库",
        items: [
          { id: "fx", label: "插入函数", icon: "function", size: "lg" },
          { id: "sum", label: "自动求和", icon: "sigma", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "data",
    label: "数据",
    groups: [
      {
        id: "clean",
        label: "排序和筛选",
        items: [
          { id: "sort", label: "排序", icon: "arrow-up-down", size: "lg" },
          { id: "filter", label: "筛选", icon: "filter", size: "lg" },
          { id: "grid-off", label: "网格线", icon: "grid-off", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "view",
    label: "视图",
    groups: [
      {
        id: "win",
        label: "窗口",
        items: [
          { id: "freeze", label: "冻结窗格", icon: "snowflake", size: "lg" },
          { id: "zoom-in", label: "放大", icon: "zoom-in", size: "lg" },
        ],
      },
    ],
  },
])

function onCommand(id: string): void {
  if (id === "border-pop") showBorderPop.value = !showBorderPop.value
  else if (id === "fx") showFxPop.value = !showFxPop.value
  else if (id === "cur") numFmt.value = "currency"
  else if (id === "pct") numFmt.value = "percent"
  else if (id === "fmt-pane") inspectorOpen.value = !inspectorOpen.value
  else if (id === "comment") { inspectorOpen.value = true; inspectorTab.value = "comments" }
  else if (id === "zoom-in") onStepZoom(10)
  else statusNote.value = `执行：${id}`
}
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 线上 XlsxViewer (editor)"
    after-label="AFTER · XLSX GenOffice × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box">
        <XlsxViewer
          :controller="beforeController"
          :is-dark="props.isDark"
          :rounded="false"
          chrome-variant="editor"
          :show-default-toolbar="true"
          :show-ribbon="true"
          :show-formula-bar="true"
          :show-status-bar="false"
          :show-upload="true"
          height="100%"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <div
        class="rf-shell"
        data-refine-v2
        data-refine-app="xlsx"
        :data-refine-bp="bp"
        :data-refine-theme="props.isDark ? 'dark' : 'light'"
        :data-refine-reduce-motion="props.reduceMotion ? 'true' : 'false'"
      >
        <RefinedRibbonBar
          :tabs="ribbonTabs"
          :active-tab="activeRibbonTab"
          :collapsed="ribbonCollapsed"
          :nav-open="false"
          :inspector-open="inspectorOpen"
          :is-mobile="bp === 'mobile'"
          file-name="financial-model.xlsx"
          app-badge="XLSX"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="inspectorOpen = !inspectorOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
          @command="onCommand"
        />

        <!-- Interactive border dropdown preview (6 custom Kubai-line icons!) -->
        <div v-if="showBorderPop" class="xl-border-pop">
          <button
            v-for="b in borderIcons"
            :key="b.name"
            type="button"
            class="xl-border-btn"
            @click="showBorderPop = false; statusNote = `应用${b.label}`"
          >
            <KubaiIcon :name="b.name" :size="18" />
            <span>{{ b.label }}</span>
          </button>
        </div>

        <!-- Expandable multi-line Formula Bar -->
        <div class="xl-formula-bar" :class="{ 'xl-formula-bar--expanded': formulaExpanded }">
          <span class="xl-name-box">B2:D5</span>
          <span class="xl-f-sep" />
          <button type="button" class="xl-fx-btn" title="函数向导" @click="showFxPop = !showFxPop">
            <KubaiIcon name="function" :size="14" color="var(--rf-accent)" />
          </button>
          <textarea
            v-if="formulaExpanded"
            v-model="formulaText"
            class="xl-formula-input"
            rows="2"
          />
          <input v-else v-model="formulaText" type="text" class="xl-formula-input" />
          <button type="button" class="xl-fx-btn" :title="formulaExpanded ? '收起公式栏' : '展开多行'" @click="formulaExpanded = !formulaExpanded">
            <KubaiIcon :name="formulaExpanded ? 'chevron-up' : 'chevron-down'" :size="13" />
          </button>
        </div>

        <div v-if="showFxPop" class="xl-fx-pop">
          <button v-for="fn in ['SUM', 'AVERAGE', 'XLOOKUP', 'SUMIFS', 'IFERROR']" :key="fn" type="button" @click="formulaText = `=${fn}()`; showFxPop = false">
            <code>{{ fn }}</code>
          </button>
        </div>

        <div class="rf-workspace">
          <!-- Center REAL frameless XlsxViewer grid! -->
          <div ref="gridWrapRef" class="rf-canvas xl-grid-wrap" @scroll.capture="onGridScroll">
            <XlsxViewer
              :controller="controller"
              :is-dark="props.isDark"
              :rounded="false"
              chrome-variant="viewer"
              :show-default-toolbar="false"
              :show-ribbon="false"
              :show-formula-bar="false"
              :show-sheet-tabs="false"
              :show-status-bar="false"
              height="100%"
            />

            <!-- Pure Office Range Selection Component (Excel green border + anchor + fill handle) -->
            <div v-if="showRangeOverlay" class="xl-sel-overlay" :style="xlSelStyle">
              <RefinedSelectionOverlay
                kind="range"
                accent="#4fa16b"
                label="B2:D5"
                meta="B2:D5 · 4行×3列 · 求和 1,428.9"
                :compact="bp === 'mobile'"
                :inline="true"
              />
            </div>
          </div>

          <!-- Pure Office Inspector Pane -->
          <RefinedInspectorPane
            v-if="inspectorOpen"
            :presentation="inspectorPresentation"
            :active-tab="inspectorTab"
            scope-label="financial-model.xlsx · 选区 B2:D5"
            :tabs="[
              { id: 'fmt', label: '数字与条件', icon: 'sliders' },
              { id: 'comments', label: '批注', icon: 'message-square', badge: comments.length },
            ]"
            @update:active-tab="inspectorTab = $event as 'fmt' | 'comments'"
            @close="inspectorOpen = false"
          >
            <template v-if="inspectorTab === 'fmt'">
              <div class="rf-prop-sec">
                <div class="rf-prop-title">数字格式</div>
                <div class="xl-seg-grid">
                  <button type="button" :class="{ active: numFmt === 'currency' }" @click="numFmt = 'currency'">货币 ¥</button>
                  <button type="button" :class="{ active: numFmt === 'percent' }" @click="numFmt = 'percent'">百分比 %</button>
                  <button type="button" :class="{ active: numFmt === 'number' }" @click="numFmt = 'number'">千分位</button>
                  <button type="button" :class="{ active: numFmt === 'date' }" @click="numFmt = 'date'">日期</button>
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">条件格式规则</div>
                <div class="xl-cf-item"><i style="background:#107c41" /> 数据条（绿色渐变）</div>
                <div class="xl-cf-item"><i style="background:#ef4444" /> 低于阈值高亮警告</div>
                <div class="xl-cf-item"><i style="background:#2563eb" /> Top 10% 突出显示</div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">单元格结构操作</div>
                <div class="xl-icon-row">
                  <button type="button" title="上方插行"><KubaiIcon name="row-insert-above" :size="16" /></button>
                  <button type="button" title="下方插行"><KubaiIcon name="row-insert-below" :size="16" /></button>
                  <button type="button" title="插入列"><KubaiIcon name="column-insert" :size="16" /></button>
                  <button type="button" title="合并单元格"><KubaiIcon name="merge-cells" :size="16" /></button>
                  <button type="button" title="拆分单元格"><KubaiIcon name="split-cells" :size="16" /></button>
                </div>
              </div>
            </template>

            <template v-else>
              <div v-for="cmt in comments" :key="cmt.id" class="rf-rev-card">
                <div class="rf-rev-card__head">
                  <span>{{ cmt.author }}</span>
                  <span class="rf-rev-card__tag">{{ cmt.cell }}</span>
                </div>
                <div style="font-size: 11.5px; color: var(--rf-text-secondary); line-height: 1.45;">{{ cmt.body }}</div>
              </div>
            </template>
          </RefinedInspectorPane>
        </div>

        <!-- Upgraded Sheet Tabs strip synced with real controller.tabs (horizontally scrollable on mobile) -->
        <div class="xl-tabs rf-scroll-thin">
          <button type="button" class="xl-tabs__icon" title="工作表目录"><KubaiIcon name="list" :size="13" /></button>
          <button type="button" class="xl-tabs__icon" title="新建工作表"><KubaiIcon name="plus" :size="13" /></button>
          <button
            v-for="(tab, ti) in visibleTabs"
            :key="tab.id"
            type="button"
            class="xl-tab"
            :class="{ 'xl-tab--active': tab.index === controller.activeTabIndex }"
            @click="controller.setActiveTabIndex(tab.index)"
          >
            <i :style="{ background: tabColors[ti % tabColors.length] }" />
            {{ tab.name }}
          </button>
        </div>

        <RefinedStatusBar
          :left-items="bp === 'mobile' ? ['B2:D5', statusNote] : ['求和: 1,428,900', '均值: 158,766', '计数: 9', statusNote]"
          status-badge="公式引擎已同步"
          :is-mobile="bp === 'mobile'"
          :view-modes="[
            { id: 'normal', label: '普通视图', icon: 'layout-grid' },
            { id: 'page', label: '页面布局', icon: 'file-text' },
            { id: 'break', label: '分页预览', icon: 'columns-2' },
          ]"
          :active-view-mode="viewMode"
          :zoom="effectiveZoom"
          :zoom-label="bp === 'mobile' && mobileFitWidth ? '适宽' : undefined"
          @update:active-view-mode="viewMode = $event"
          @step-zoom="onStepZoom"
          @slider-zoom="onSliderZoom"
          @reset-zoom="onResetZoom"
          @toggle-nav="inspectorOpen = !inspectorOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
        />
      </div>
    </template>
  </BeforeAfterSplitStage>
</template>

<style scoped>
.fill-box { width: 100%; height: 100%; }
.xl-formula-bar {
  display: flex;
  align-items: center;
  gap: 6px;
  min-height: 30px;
  padding: 3px 10px;
  background: var(--rf-chrome-card);
  border-bottom: var(--rf-hairline) solid var(--rf-border);
}
.xl-name-box {
  min-width: 58px;
  height: 22px;
  line-height: 22px;
  padding: 0 6px;
  text-align: center;
  border-radius: 5px;
  background: var(--rf-field-bg);
  font-family: var(--rf-font-mono);
  font-size: 11px;
  font-weight: 600;
}
.xl-f-sep { width: var(--rf-hairline); height: 16px; background: var(--rf-border); }
.xl-fx-btn {
  width: 24px;
  height: 22px;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: var(--rf-icon-ink);
  cursor: pointer;
  display: inline-flex;
  align-items: center;
  justify-content: center;
}
.xl-fx-btn:hover { background: var(--rf-chrome-card-hover); }
.xl-formula-input {
  flex: 1 1 auto;
  min-width: 0;
  border: 0;
  background: transparent;
  color: var(--rf-text);
  font-family: var(--rf-font-mono);
  font-size: 12px;
  outline: none;
  resize: none;
}
.xl-grid-wrap { position: relative; overflow: hidden; }
.xl-sel-overlay {
  position: absolute;
  left: 183px;
  top: 46px;
  width: 408px;
  z-index: 18;
  pointer-events: none;
}
.xl-sel-overlay :deep(.rf-sel-range-frame) {
  height: var(--xl-range-h, 88px);
  min-width: 0;
}
.xl-border-pop {
  position: absolute;
  top: 102px;
  left: 150px;
  z-index: 35;
  display: grid;
  grid-template-columns: repeat(3, 1fr);
  gap: 4px;
  padding: 8px;
  border-radius: 10px;
  background: var(--rf-panel-surface);
  box-shadow: var(--rf-shadow-pop);
}
.xl-border-btn {
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 3px;
  padding: 6px 8px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--rf-text);
  font-size: 10px;
  cursor: pointer;
}
.xl-border-btn:hover { background: var(--rf-chrome-card-hover); }
.xl-fx-pop {
  position: absolute;
  top: 132px;
  left: 84px;
  z-index: 35;
  display: flex;
  gap: 4px;
  padding: 6px;
  border-radius: 8px;
  background: var(--rf-panel-surface);
  box-shadow: var(--rf-shadow-pop);
}
.xl-fx-pop button { border: 0; border-radius: 5px; padding: 4px 8px; background: var(--rf-field-bg); color: var(--rf-accent); cursor: pointer; font-size: 11px; font-weight: 600; }
.xl-tabs {
  flex: 0 0 32px;
  height: 32px;
  display: flex;
  align-items: center;
  gap: 4px;
  padding: 0 8px;
  background: var(--rf-chrome-bg);
  border-top: var(--rf-hairline) solid var(--rf-border);
  overflow-x: auto;
  white-space: nowrap;
}
.xl-tabs__icon {
  flex: 0 0 auto;
  width: 24px;
  height: 24px;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: var(--rf-icon-ink);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
}
.xl-tabs__icon:hover { background: var(--rf-chrome-card-hover); }
.xl-tab {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 6px;
  height: 24px;
  padding: 0 11px;
  border: 0;
  background: transparent;
  border-radius: 6px;
  font-size: 11.5px;
  color: var(--rf-text-secondary);
  cursor: pointer;
}
.xl-tab i { width: 7px; height: 7px; border-radius: 50%; display: inline-block; }
.xl-tab--active {
  background: var(--rf-chrome-card);
  color: var(--rf-text);
  font-weight: 600;
  box-shadow: 0 1px 3px rgb(0 0 0 / 10%);
}
.xl-seg-grid { display: grid; grid-template-columns: repeat(2, 1fr); gap: 5px; }
.xl-seg-grid button { height: 26px; border: var(--rf-hairline) solid var(--rf-border); border-radius: 6px; background: var(--rf-field-bg); color: var(--rf-text); font-size: 11px; cursor: pointer; }
.xl-seg-grid button.active { background: var(--rf-accent-soft); border-color: var(--rf-accent); color: var(--rf-accent); font-weight: 600; }
.xl-cf-item { display: flex; align-items: center; gap: 8px; font-size: 11.5px; padding: 4px 6px; border-radius: 6px; background: var(--rf-field-bg); }
.xl-cf-item i { width: 10px; height: 10px; border-radius: 3px; }
.xl-icon-row { display: flex; gap: 4px; }
.xl-icon-row button { flex: 1; height: 30px; border: var(--rf-hairline) solid var(--rf-border); border-radius: 6px; background: var(--rf-field-bg); color: var(--rf-icon-ink); cursor: pointer; display: inline-flex; align-items: center; justify-content: center; }
.xl-icon-row button:hover { background: var(--rf-accent-soft); color: var(--rf-accent); border-color: var(--rf-accent); }
</style>

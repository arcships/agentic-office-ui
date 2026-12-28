<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, onMounted, ref, watch } from "vue"
import { DocxDocumentSurface, DocxEditorViewer, useDocxEditor } from "@arcships/vue-docx"
import { createBlankDocumentModel, type DocModel } from "@arcships/docx-core"
import BeforeAfterSplitStage, { type CompareMode, type RefineBreakpoint } from "../BeforeAfterSplitStage.vue"
import KubaiIcon from "../KubaiIcon.vue"
import RefinedRibbonBar, { type RibbonTabDef } from "../RefinedRibbonBar.vue"
import RefinedStatusBar from "../RefinedStatusBar.vue"
import RefinedInspectorPane, { type InspectorPresentation } from "../RefinedInspectorPane.vue"
import RefinedSelectionOverlay, { type SelectionKind } from "../RefinedSelectionOverlay.vue"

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

const starterModel: DocModel = {
  ...createBlankDocumentModel(),
  nodes: [
    { type: "paragraph", style: { headingLevel: 1 }, children: [{ type: "text", text: "正在加载 demo.docx…" }] },
    { type: "paragraph", children: [{ type: "text", text: "将同一份真实文档同时渲染于左侧旧版 DocxEditorViewer 与右侧新版 Mock。" }] },
  ],
}

const editor = useDocxEditor({
  starterModel,
  initialFileName: "demo.docx",
  initialDocumentTheme: "light",
})

const dxRulerRef = ref<HTMLElement | null>(null)
const dxCanvasRef = ref<HTMLElement | null>(null)
const dxSurfaceRef = ref<HTMLElement | null>(null)
const rulerTrackLeft = ref<number | null>(null)
const rulerTrackWidth = ref<number | null>(null)
const marginLeftPct = ref(9.4)
const marginRightPct = ref(9.4)
let observedRulerPage: HTMLElement | null = null

function syncRulerToPaper(): void {
  const rulerEl = dxRulerRef.value
  const surfaceEl = dxSurfaceRef.value
  if (!rulerEl || !surfaceEl) return
  const rulerRect = rulerEl.getBoundingClientRect()
  if (rulerRect.width <= 0) return
  const pages = surfaceEl.querySelectorAll<HTMLElement>(".docx-page-surface")
  let matchedPage: HTMLElement | null = null
  let pageRect: DOMRect | null = null
  for (const p of pages) {
    const r = p.getBoundingClientRect()
    if (r.width > 100) {
      matchedPage = p
      pageRect = r
      break
    }
  }
  if (!matchedPage || !pageRect) return
  if (matchedPage !== observedRulerPage) {
    if (observedRulerPage && rulerRo) rulerRo.unobserve(observedRulerPage)
    observedRulerPage = matchedPage
    if (rulerRo) rulerRo.observe(matchedPage)
  }
  // Divide by any CSS transform scale applied on the split stage outer wrapper
  const scaleX = rulerEl.offsetWidth > 0 ? rulerRect.width / rulerEl.offsetWidth : 1
  const safeScale = scaleX > 0 && Number.isFinite(scaleX) ? scaleX : 1
  rulerTrackLeft.value = Math.round((pageRect.left - rulerRect.left) / safeScale)
  rulerTrackWidth.value = Math.round(pageRect.width / safeScale)

  if (typeof getComputedStyle === "function" && matchedPage.offsetWidth > 0) {
    const cs = getComputedStyle(matchedPage)
    const padL = Number.parseFloat(cs.paddingLeft || "0")
    const padR = Number.parseFloat(cs.paddingRight || "0")
    if (Number.isFinite(padL) && padL >= 0) {
      marginLeftPct.value = Math.max(0, Math.min(40, Number(((padL / matchedPage.offsetWidth) * 100).toFixed(2))))
    }
    if (Number.isFinite(padR) && padR >= 0) {
      marginRightPct.value = Math.max(0, Math.min(40, Number(((padR / matchedPage.offsetWidth) * 100).toFixed(2))))
    }
  }
}

const rulerTrackStyle = computed(() => {
  const leftPct = marginLeftPct.value
  const rightPct = marginRightPct.value
  const rightStop = Math.max(leftPct, 100 - rightPct)
  const marginBg = "var(--dx-ruler-margin)"
  const background = `linear-gradient(to right, ${marginBg} 0%, ${marginBg} ${leftPct}%, var(--rf-panel-surface) ${leftPct}%, var(--rf-panel-surface) ${rightStop}%, ${marginBg} ${rightStop}%, ${marginBg} 100%)`
  if (rulerTrackLeft.value === null || rulerTrackWidth.value === null) {
    return {
      left: "50%",
      width: "680px",
      transform: "translateX(-50%)",
      paddingLeft: `${leftPct}%`,
      paddingRight: `${rightPct}%`,
      background,
    }
  }
  return {
    left: `${rulerTrackLeft.value}px`,
    width: `${rulerTrackWidth.value}px`,
    paddingLeft: `${leftPct}%`,
    paddingRight: `${rightPct}%`,
    background,
  }
})

let rulerRo: ResizeObserver | undefined
let rulerMo: MutationObserver | undefined
let syncRaf = 0

function scheduleRulerSync(): void {
  if (syncRaf) cancelAnimationFrame(syncRaf)
  syncRaf = requestAnimationFrame(() => {
    syncRaf = 0
    syncRulerToPaper()
  })
}

onMounted(async () => {
  try {
    const res = await fetch("/samples/demo.docx")
    if (res.ok) {
      const buf = await res.arrayBuffer()
      await editor.importDocxFile(new File([buf], "demo.docx", {
        type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      }))
    }
  } catch { /* keep starter model */ }
  await nextTick()
  scheduleRulerSync()
  if (typeof ResizeObserver !== "undefined") {
    rulerRo = new ResizeObserver(scheduleRulerSync)
    if (dxRulerRef.value) rulerRo.observe(dxRulerRef.value)
    if (dxSurfaceRef.value) rulerRo.observe(dxSurfaceRef.value)
  }
  if (typeof MutationObserver !== "undefined" && dxSurfaceRef.value) {
    rulerMo = new MutationObserver(scheduleRulerSync)
    rulerMo.observe(dxSurfaceRef.value, { childList: true, subtree: true, attributes: true, attributeFilter: ["style", "class"] })
  }
})

onBeforeUnmount(() => {
  if (syncRaf) cancelAnimationFrame(syncRaf)
  observedRulerPage = null
  rulerRo?.disconnect()
  rulerMo?.disconnect()
})

const currentBp = computed<RefineBreakpoint>(() => {
  if (props.viewportWidth === null) return "desktop"
  if (props.viewportWidth <= 640) return "mobile"
  if (props.viewportWidth <= 960) return "tablet"
  return "desktop"
})

const activeRibbonTab = ref("home")
const ribbonCollapsed = ref(false)
const navTab = ref<"outline" | "thumbs" | "search">("outline")
const navOpen = ref(currentBp.value === "desktop")
const inspectorOpen = ref(currentBp.value === "desktop")
const inspectorTab = ref<"props" | "reviews">("props")
const selectionKind = ref<SelectionKind>("text")
const viewMode = ref<"continuous" | "single" | "spread">("continuous")
const zoom = ref(88)
const mobileFitWidth = ref(currentBp.value === "mobile")
const boldOn = ref(true)
const italicOn = ref(false)
const underlineOn = ref(false)
const alignMode = ref("left")
const searchQuery = ref("")
const statusNote = ref("就绪")
const fontSize = ref(11)
const lineSpacing = ref("1.15")

watch(currentBp, (bp) => {
  const isDesk = bp === "desktop"
  navOpen.value = isDesk
  inspectorOpen.value = isDesk
  mobileFitWidth.value = bp === "mobile"
  zoom.value = Math.max(50, Math.min(200, zoom.value))
  void nextTick(scheduleRulerSync)
})

watch([zoom, navOpen, inspectorOpen, viewMode, () => props.mode], () => {
  void nextTick(scheduleRulerSync)
})

const inspectorPresentation = computed<InspectorPresentation>(() => {
  if (currentBp.value === "mobile") return "bottom-sheet"
  if (currentBp.value === "tablet") return "overlay-right"
  return "docked"
})

const headings = computed(() => {
  const list: Array<{ index: number; level: number; text: string }> = []
  editor.model.nodes.forEach((node, index) => {
    if (node.type !== "paragraph") return
    const lvl = node.style?.headingLevel
    if (!lvl) return
    const text = node.children.map((c) => (c.type === "text" ? c.text : "")).join("").trim()
    if (text) list.push({ index, level: lvl, text })
  })
  return list.length ? list : [
    { index: 0, level: 1, text: "Quarterly Planning Brief" },
    { index: 3, level: 2, text: "Executive Summary" },
    { index: 7, level: 2, text: "Key Priorities" },
    { index: 12, level: 2, text: "Risks & Ownership" },
  ]
})

const wordCount = computed(() => {
  let count = 0
  for (const node of editor.model.nodes) {
    if (node.type === "paragraph") {
      const txt = node.children.map((c) => (c.type === "text" ? c.text : "")).join("").trim()
      if (txt) count += txt.replace(/\s+/g, "").length
    }
  }
  return count
})

const revisions = ref([
  {
    id: "rev-1",
    author: "陈思远",
    target: "第 3 段",
    delText: "The team is preparing the next quarter around customer retention.",
    addText: "Q2 focuses on two levers: retention and faster release cycles.",
    status: "pending" as "pending" | "accepted" | "rejected",
  },
  {
    id: "rev-2",
    author: "林知夏",
    target: "标题 2",
    delText: "Priorities",
    addText: "1. Key Priorities",
    status: "pending" as "pending" | "accepted" | "rejected",
  },
])

function setRevisionStatus(id: string, status: "accepted" | "rejected"): void {
  const item = revisions.value.find((r) => r.id === id)
  if (item) item.status = status
  statusNote.value = status === "accepted" ? "已接受修订" : "已拒绝修订"
}

const ribbonTabs = computed<RibbonTabDef[]>(() => [
  {
    id: "home",
    label: "开始",
    groups: [
      {
        id: "clip",
        label: "剪贴板",
        items: [
          { id: "paste", label: "粘贴", icon: "clipboard-paste", size: "lg", shortcut: "Ctrl+V", desc: "保留源格式或粘贴纯文本" },
        ],
        rows: [
          [{ id: "copy", label: "复制", icon: "copy", shortcut: "Ctrl+C", desc: "复制选中内容" }],
          [{ id: "cut", label: "剪切", icon: "scissors", shortcut: "Ctrl+X", desc: "剪切选中内容" }],
        ],
      },
      {
        id: "font",
        label: "字体",
        rows: [
          [
            { id: "bold", label: "加粗", icon: "bold", active: boldOn.value, shortcut: "Ctrl+B", desc: "加粗选中文字" },
            { id: "italic", label: "斜体", icon: "italic", active: italicOn.value, shortcut: "Ctrl+I", desc: "设为斜体" },
            { id: "underline", label: "下划线", icon: "underline", active: underlineOn.value, shortcut: "Ctrl+U", desc: "添加下划线" },
          ],
          [
            { id: "highlight", label: "高亮", icon: "highlighter", hasCaret: true, desc: "荧光笔高亮" },
            { id: "color", label: "文字色", icon: "baseline", hasCaret: true, desc: "调整前景色" },
            { id: "clear", label: "清除", icon: "eraser", desc: "清除字符格式" },
          ],
        ],
      },
      {
        id: "para",
        label: "段落",
        rows: [
          [
            { id: "bullet", label: "项目", icon: "list", desc: "项目符号列表" },
            { id: "ordered", label: "编号", icon: "list-ordered", desc: "有序编号列表" },
            { id: "align-left", label: "左对齐", icon: "align-left", active: alignMode.value === "left" },
          ],
          [
            { id: "align-center", label: "居中", icon: "align-center", active: alignMode.value === "center" },
            { id: "align-right", label: "右对齐", icon: "align-right", active: alignMode.value === "right" },
            { id: "align-justify", label: "两端", icon: "align-justify", active: alignMode.value === "justify" },
          ],
        ],
      },
      {
        id: "styles",
        label: "样式",
        items: [
          { id: "st-body", label: "正文", icon: "type", size: "lg", active: true },
          { id: "st-h1", label: "标题 1", icon: "heading-1", size: "lg" },
          { id: "st-h2", label: "标题 2", icon: "heading-2", size: "lg" },
        ],
      },
      {
        id: "review-q",
        label: "审阅与选区",
        items: [
          { id: "comment", label: "批注", icon: "message-square-plus", size: "lg", desc: "在当前选区新建批注" },
          { id: "diff", label: "修订", icon: "message-square-diff", size: "lg", active: inspectorOpen.value && inspectorTab.value === "reviews" },
          { id: "sel-toggle", label: selectionKind.value === "text" ? "文本选区" : "对象选框", icon: selectionKind.value === "text" ? "text-cursor" : "move-diagonal-2", size: "lg", desc: "切换文本选区 / 对象选框演示" },
        ],
      },
    ],
  },
  {
    id: "insert",
    label: "插入",
    groups: [
      {
        id: "objs",
        label: "对象",
        items: [
          { id: "table", label: "表格", icon: "table", size: "lg", hasCaret: true },
          { id: "image", label: "图片", icon: "image-plus", size: "lg" },
          { id: "link", label: "链接", icon: "link-2", size: "lg", shortcut: "Ctrl+K" },
          { id: "bookmark", label: "书签", icon: "bookmark", size: "lg" },
          { id: "comment", label: "批注", icon: "message-square-plus", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "layout",
    label: "布局",
    groups: [
      {
        id: "page",
        label: "页面",
        items: [
          { id: "margins", label: "页边距", icon: "ruler", size: "lg", hasCaret: true },
          { id: "cols", label: "分栏", icon: "columns", size: "lg", hasCaret: true },
          { id: "border", label: "页面边框", icon: "border-all", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "review",
    label: "审阅",
    groups: [
      {
        id: "track",
        label: "修订",
        items: [
          { id: "diff", label: "修订列表", icon: "message-square-diff", size: "lg", active: true },
          { id: "spell", label: "拼写检查", icon: "spell-check", size: "lg" },
          { id: "accept-all", label: "全部接受", icon: "circle-check", size: "lg" },
        ],
      },
    ],
  },
  {
    id: "view",
    label: "视图",
    groups: [
      {
        id: "panels",
        label: "显示",
        items: [
          { id: "nav-btn", label: "导航窗格", icon: "sidebar", size: "lg", active: navOpen.value },
          { id: "props-btn", label: "属性面板", icon: "sliders", size: "lg", active: inspectorOpen.value },
          { id: "zoom-in", label: "放大", icon: "zoom-in", size: "lg" },
        ],
      },
    ],
  },
])

function onCommand(id: string): void {
  if (id === "bold") boldOn.value = !boldOn.value
  else if (id === "italic") italicOn.value = !italicOn.value
  else if (id === "underline") underlineOn.value = !underlineOn.value
  else if (id.startsWith("align-")) alignMode.value = id.replace("align-", "")
  else if (id === "diff" || id === "comment") { inspectorOpen.value = true; inspectorTab.value = "reviews" }
  else if (id === "nav-btn") navOpen.value = !navOpen.value
  else if (id === "props-btn") inspectorOpen.value = !inspectorOpen.value
  else if (id === "sel-toggle") selectionKind.value = selectionKind.value === "text" ? "object" : "text"
  else if (id === "zoom-in") { mobileFitWidth.value = false; zoom.value = Math.min(200, zoom.value + 10) }
  else if (id === "accept-all") { revisions.value.forEach((r) => { r.status = "accepted" }); statusNote.value = "已全部接受" }
  else statusNote.value = `执行：${id}`
}

function onStepZoom(delta: number): void {
  if (currentBp.value === "mobile") {
    if (mobileFitWidth.value) {
      if (delta > 0) {
        mobileFitWidth.value = false
        zoom.value = 60
      }
      return
    }
    if (delta < 0 && zoom.value <= 50) {
      mobileFitWidth.value = true
      return
    }
  }
  zoom.value = Math.max(50, Math.min(200, zoom.value + delta))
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

function onSurfaceZoom(factor: number): void {
  mobileFitWidth.value = false
  zoom.value = Math.round(Math.max(0.5, Math.min(2, factor)) * 100)
}
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 线上 DocxEditorViewer"
    after-label="AFTER · DOCX GenOffice × Kubai v2"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <div class="fill-box">
        <DocxEditorViewer
          :editor="editor"
          :editable="true"
          :can-toggle-read-only="true"
          :show-toolbar="true"
          :show-find="true"
          :show-page-setup="true"
          :show-style-preview="true"
          :show-comment-tools="true"
          :show-list-depth="true"
          :show-column-controls="true"
          :is-dark="props.isDark"
          style="width: 100%; height: 100%;"
        />
      </div>
    </template>

    <template #after="{ bp }">
      <div
        class="rf-shell"
        data-refine-v2
        data-refine-app="docx"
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
          file-name="demo.docx"
          app-badge="DOCX"
          @update:active-tab="activeRibbonTab = $event"
          @update:collapsed="ribbonCollapsed = $event"
          @toggle-nav="navOpen = !navOpen"
          @toggle-inspector="inspectorOpen = !inspectorOpen"
          @command="onCommand"
        />

        <div class="rf-workspace">
          <!-- Left Navigation Pane (docked on desktop, overlay drawer on tablet/mobile) -->
          <div v-if="navOpen && bp !== 'desktop'" class="rf-nav-scrim" @click="navOpen = false" />
          <aside
            v-if="navOpen"
            class="rf-nav-pane"
            :class="{ 'rf-nav-pane--overlay': bp !== 'desktop' }"
          >
            <div v-if="bp !== 'desktop'" class="rf-nav-drawer-head">
              <span>文档导航</span>
              <button type="button" class="rf-nav-drawer-close" aria-label="关闭导航" @click="navOpen = false">
                <KubaiIcon name="x" :size="15" />
              </button>
            </div>
            <div class="rf-nav-tabs">
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'outline' }" @click="navTab = 'outline'">
                <KubaiIcon name="list-tree" :size="12" /> 大纲
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'thumbs' }" @click="navTab = 'thumbs'">
                <KubaiIcon name="gallery-thumbnails" :size="12" /> 页面
              </button>
              <button type="button" class="rf-nav-tab" :class="{ 'rf-nav-tab--active': navTab === 'search' }" @click="navTab = 'search'">
                <KubaiIcon name="search" :size="12" /> 查找
              </button>
            </div>
            <div class="rf-nav-body rf-scroll-thin">
              <template v-if="navTab === 'outline'">
                <button
                  v-for="h in headings"
                  :key="h.index"
                  type="button"
                  class="dx-outline-item"
                  :style="{ paddingLeft: `${8 + (h.level - 1) * 14}px` }"
                  :title="h.text"
                >
                  <span class="dx-outline-item__txt">{{ h.text }}</span>
                </button>
              </template>
              <template v-else-if="navTab === 'thumbs'">
                <div v-for="p in 3" :key="p" class="dx-thumb" :class="{ 'dx-thumb--active': p === 1 }">
                  <div class="dx-thumb__sheet">
                    <div class="dx-thumb__line dx-thumb__line--lg" />
                    <div class="dx-thumb__line" />
                    <div class="dx-thumb__line dx-thumb__line--md" />
                    <div class="dx-thumb__line" />
                  </div>
                  <span class="dx-thumb__num">{{ p }}</span>
                </div>
              </template>
              <template v-else>
                <div class="dx-search-box">
                  <KubaiIcon name="search" :size="13" />
                  <input v-model="searchQuery" type="text" placeholder="在文档中查找…" />
                </div>
                <p class="dx-nav-hint">支持正则、大小写与全词匹配，命中实时高亮。</p>
              </template>
            </div>
          </aside>

          <!-- Center column: Ruler aligned directly above paper canvas -->
          <div class="dx-center">
            <div v-if="bp !== 'mobile'" ref="dxRulerRef" class="dx-ruler" aria-hidden="true">
              <div class="dx-ruler__track" :style="rulerTrackStyle">
                <span v-for="cm in 16" :key="cm" class="dx-ruler__tick"><i>{{ cm - 1 }}</i></span>
              </div>
            </div>

            <!-- Center Elevated Paper Surface (REAL DocxDocumentSurface!) -->
            <div ref="dxCanvasRef" class="rf-canvas dx-canvas" @scroll.capture="scheduleRulerSync">
              <div
                ref="dxSurfaceRef"
                class="dx-surface-wrap"
                :class="{ 'dx-surface-wrap--pannable': bp === 'mobile' && !mobileFitWidth }"
              >
                <DocxDocumentSurface
                  :model="editor.model"
                  :fit-mode="bp === 'mobile' && mobileFitWidth ? 'width' : null"
                  :zoom-scale="zoom"
                  :theme="props.isDark ? 'dark' : 'light'"
                  :view-mode="viewMode"
                  :show-comments="true"
                  :show-tracked-changes="true"
                  revision-display="balloons"
                  @update:zoom="onSurfaceZoom"
                />
              </div>

              <!-- Pure Office Selection Region Component Overlay -->
              <div
                v-if="props.showSelection"
                class="dx-sel-anchor"
                :class="{ 'dx-sel-anchor--mobile': bp === 'mobile' }"
              >
                <RefinedSelectionOverlay
                  :kind="selectionKind"
                  :compact="bp === 'mobile'"
                  accent="var(--rf-accent)"
                  sample-text="本季度围绕留存与交付效率制定两项关键举措。"
                  :meta="selectionKind === 'text' ? '已选 21 字 · 段落 P3' : '420 × 128 px · 0°'"
                  label="季度指标插图"
                  @action="(act) => statusNote = `选区操作：${act}`"
                />
              </div>
            </div>
          </div>

          <!-- Pure Office Segmented Inspector Pane -->
          <RefinedInspectorPane
            v-if="inspectorOpen"
            :presentation="inspectorPresentation"
            :active-tab="inspectorTab"
            scope-label="demo.docx · 当前段落 P3"
            :tabs="[
              { id: 'props', label: '属性设置', icon: 'sliders' },
              { id: 'reviews', label: '修订与批注', icon: 'message-square-diff', badge: revisions.filter((r) => r.status === 'pending').length },
            ]"
            @update:active-tab="inspectorTab = $event as 'props' | 'reviews'"
            @close="inspectorOpen = false"
          >
            <template v-if="inspectorTab === 'props'">
              <div class="rf-prop-sec">
                <div class="rf-prop-title">字体与段落</div>
                <div class="rf-prop-row">
                  <label>字号</label>
                  <select v-model="fontSize" class="rf-prop-sel">
                    <option :value="10.5">五号 (10.5pt)</option>
                    <option :value="11">11 pt</option>
                    <option :value="12">小四 (12pt)</option>
                    <option :value="14">四号 (14pt)</option>
                  </select>
                </div>
                <div class="rf-prop-row">
                  <label>行距</label>
                  <select v-model="lineSpacing" class="rf-prop-sel">
                    <option value="1.0">单倍</option>
                    <option value="1.15">1.15 倍</option>
                    <option value="1.5">1.5 倍</option>
                    <option value="2.0">2.0 倍</option>
                  </select>
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">快速样式</div>
                <div class="dx-style-chips">
                  <span class="dx-style-chip dx-style-chip--active">正文</span>
                  <span class="dx-style-chip">标题 1</span>
                  <span class="dx-style-chip">标题 2</span>
                  <span class="dx-style-chip">引用</span>
                </div>
              </div>
              <div class="rf-prop-sec">
                <div class="rf-prop-title">选区组件预览</div>
                <div class="dx-sel-switch">
                  <button type="button" :class="{ active: selectionKind === 'text' }" @click="selectionKind = 'text'">文本选区</button>
                  <button type="button" :class="{ active: selectionKind === 'object' }" @click="selectionKind = 'object'">对象选框</button>
                </div>
              </div>
            </template>

            <template v-else>
              <div v-for="rev in revisions" :key="rev.id" class="rf-rev-card">
                <div class="rf-rev-card__head">
                  <span>{{ rev.author }}</span>
                  <span class="rf-rev-card__tag">{{ rev.target }}</span>
                </div>
                <div class="rf-rev-diff">
                  <div class="rf-rev-del">{{ rev.delText }}</div>
                  <div class="rf-rev-add">{{ rev.addText }}</div>
                </div>
                <div class="rf-rev-actions">
                  <button type="button" class="rf-rev-btn rf-rev-btn--ok" :class="{ active: rev.status === 'accepted' }" @click="setRevisionStatus(rev.id, 'accepted')">
                    <KubaiIcon name="check" :size="12" /> 接受
                  </button>
                  <button type="button" class="rf-rev-btn rf-rev-btn--no" :class="{ active: rev.status === 'rejected' }" @click="setRevisionStatus(rev.id, 'rejected')">
                    <KubaiIcon name="x" :size="12" /> 拒绝
                  </button>
                </div>
              </div>
            </template>
          </RefinedInspectorPane>
        </div>

        <RefinedStatusBar
          :left-items="[`${wordCount} 字`, `${editor.model.nodes.length} 块`, statusNote]"
          status-badge="确定性行盒排版"
          :is-mobile="bp === 'mobile'"
          :view-modes="[
            { id: 'continuous', label: '连续滚动', icon: 'file-text' },
            { id: 'single', label: '单页', icon: 'square' },
            { id: 'spread', label: '双页对照', icon: 'columns-2' },
          ]"
          :active-view-mode="viewMode"
          :zoom="zoom"
          :zoom-label="bp === 'mobile' && mobileFitWidth ? '适宽' : undefined"
          @update:active-view-mode="viewMode = $event as 'continuous' | 'single' | 'spread'"
          @step-zoom="onStepZoom"
          @slider-zoom="(val) => { mobileFitWidth = false; zoom = Math.max(50, Math.min(200, val)) }"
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
.dx-center {
  flex: 1 1 auto;
  display: flex;
  flex-direction: column;
  min-width: 0;
  min-height: 0;
  overflow: hidden;
  position: relative;
}
.dx-ruler {
  --dx-ruler-margin: color-mix(in oklab, var(--rf-border-strong) 45%, var(--rf-chrome-bg));
  height: 24px;
  flex: 0 0 24px;
  background: var(--rf-chrome-bg);
  border-bottom: var(--rf-hairline) solid var(--rf-border);
  position: relative;
  overflow: hidden;
}
.dx-ruler__track {
  position: absolute;
  top: 0;
  bottom: 0;
  display: flex;
  align-items: flex-end;
  justify-content: space-between;
  border-inline: var(--rf-hairline) solid var(--rf-border-strong);
  box-sizing: border-box;
}
.dx-ruler__tick {
  width: var(--rf-hairline);
  height: 6px;
  background: var(--rf-border-strong);
  position: relative;
}
.dx-ruler__tick i {
  position: absolute;
  top: -12px;
  left: 50%;
  transform: translateX(-50%);
  font-style: normal;
  font-size: 9px;
  line-height: 1;
  color: var(--rf-text-muted);
  white-space: nowrap;
}
.dx-canvas {
  display: flex;
  flex-direction: column;
  align-items: stretch;
  position: relative;
  overflow: hidden;
}
.dx-surface-wrap {
  flex: 1 1 auto;
  min-height: 0;
  width: 100%;
  height: 100%;
  display: flex;
  flex-direction: column;
  overflow: hidden;
}
.dx-surface-wrap :deep(.docx-viewer-root) {
  flex: 1 1 auto;
  min-height: 0;
  height: 100%;
}
.dx-surface-wrap--pannable :deep(.docx-viewer-root) {
  overflow-x: auto !important;
}
.dx-sel-anchor {
  position: absolute;
  left: 50%;
  bottom: 24px;
  transform: translateX(-50%);
  z-index: 26;
  max-width: calc(100% - 28px);
}
.dx-sel-anchor--mobile {
  left: 10px;
  right: 10px;
  bottom: 12px;
  transform: none;
  max-width: none;
}
.dx-outline-item {
  flex: 0 0 auto;
  flex-shrink: 0;
  height: auto;
  width: 100%;
  min-block-size: 30px;
  display: flex;
  align-items: center;
  text-align: left;
  border: 0;
  background: transparent;
  color: var(--rf-text);
  font-size: 12px;
  line-height: 1.45;
  padding: 5px 8px;
  overflow: visible;
  border-radius: 6px;
  cursor: pointer;
}
.dx-outline-item__txt {
  display: block;
  width: 100%;
  line-height: 1.45;
  padding-block: 1px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.dx-outline-item:hover { background: var(--rf-chrome-card-hover); }
.dx-thumb {
  flex: 0 0 auto;
  display: flex;
  flex-direction: column;
  align-items: center;
  gap: 4px;
  padding: 8px;
  border-radius: 8px;
}
.dx-thumb--active { background: var(--rf-accent-soft); }
.dx-thumb__sheet {
  width: 84px;
  height: 112px;
  background: #ffffff;
  border-radius: 4px;
  padding: 10px 8px;
  box-shadow: 0 1px 4px rgb(0 0 0 / 12%);
  border: 2px solid transparent;
  display: flex;
  flex-direction: column;
  gap: 6px;
}
.dx-thumb--active .dx-thumb__sheet { border-color: var(--rf-accent); }
.dx-thumb__line { height: 4px; border-radius: 2px; background: #d6dae0; width: 100%; }
.dx-thumb__line--lg { height: 7px; background: #8e96a3; width: 70%; }
.dx-thumb__line--md { width: 82%; }
.dx-thumb__num { font-size: 11px; color: var(--rf-text-secondary); }
.dx-search-box {
  display: flex;
  align-items: center;
  gap: 6px;
  height: 30px;
  padding: 0 8px;
  border-radius: 7px;
  background: var(--rf-field-bg);
  border: var(--rf-hairline) solid var(--rf-border);
}
.dx-search-box input { flex: 1; min-width: 0; border: 0; background: transparent; color: var(--rf-text); font-size: 12px; outline: none; }
.dx-nav-hint { font-size: 11.5px; color: var(--rf-text-muted); line-height: 1.45; margin: 4px 2px; }
.dx-style-chips { display: flex; flex-wrap: wrap; gap: 6px; }
.dx-style-chip { padding: 4px 9px; border-radius: 6px; font-size: 11.5px; border: var(--rf-hairline) solid var(--rf-border); background: var(--rf-field-bg); cursor: pointer; }
.dx-style-chip--active { background: var(--rf-accent-soft); color: var(--rf-accent); border-color: var(--rf-accent); font-weight: 600; }
.dx-sel-switch { display: grid; grid-template-columns: 1fr 1fr; gap: 5px; }
.dx-sel-switch button { height: 28px; border: var(--rf-hairline) solid var(--rf-border); border-radius: 6px; background: var(--rf-field-bg); color: var(--rf-text); font-size: 11.5px; font-weight: 500; cursor: pointer; }
.dx-sel-switch button.active { background: var(--rf-accent-soft); color: var(--rf-accent); border-color: var(--rf-accent); font-weight: 600; }
</style>

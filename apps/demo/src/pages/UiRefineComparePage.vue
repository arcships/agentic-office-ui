<script setup lang="ts">
import { computed, defineAsyncComponent, provide, ref } from "vue"
import { readDemoTheme } from "../lib/demo-visual-settings"
import type { CompareMode } from "../refine-compare/BeforeAfterSplitStage.vue"
import KubaiIcon from "../refine-compare/KubaiIcon.vue"
import "../refine-compare/refine-tokens.css"

type SceneId = "docx" | "xlsx" | "pptx" | "pptx-play" | "pdf" | "ofd" | "system"
type ViewportId = "auto" | "1440x900" | "1280x720" | "768x1024" | "390x844"

const sceneComponents = {
  docx: defineAsyncComponent(() => import("../refine-compare/scenes/CompareDocxScene.vue")),
  xlsx: defineAsyncComponent(() => import("../refine-compare/scenes/CompareXlsxScene.vue")),
  pptx: defineAsyncComponent(() => import("../refine-compare/scenes/ComparePptxScene.vue")),
  "pptx-play": defineAsyncComponent(() => import("../refine-compare/scenes/ComparePptxPlaybackScene.vue")),
  pdf: defineAsyncComponent(() => import("../refine-compare/scenes/ComparePdfScene.vue")),
  ofd: defineAsyncComponent(() => import("../refine-compare/scenes/CompareOfdScene.vue")),
  system: defineAsyncComponent(() => import("../refine-compare/scenes/CompareDesignSystemScene.vue")),
}

const scenes: Array<{ id: SceneId; label: string; badge: string; icon: string; color: string }> = [
  { id: "docx", label: "DOCX 编辑器", badge: "Docs 蓝", icon: "file-text", color: "#3276cd" },
  { id: "xlsx", label: "XLSX 表格", badge: "Sheets 绿", icon: "file-spreadsheet", color: "#4fa16b" },
  { id: "pptx", label: "PPTX 演示", badge: "Slides 橙红", icon: "presentation", color: "#d33922" },
  { id: "pptx-play", label: "PPTX 放映播放", badge: "演播 HUD", icon: "play", color: "#d33922" },
  { id: "pdf", label: "PDF 阅读/批注", badge: "PDF 绯红", icon: "file-image", color: "#ef4444" },
  { id: "ofd", label: "OFD 电子公文", badge: "印章红", icon: "shield-check", color: "#b91c1c" },
  { id: "system", label: "设计规范 · 选区 & 图标", badge: "4 类选区", icon: "layers", color: "#2563eb" },
]

const viewports: Array<{ id: ViewportId; label: string; w: number | null; h: number | null }> = [
  { id: "auto", label: "自适应宽", w: null, h: 640 },
  { id: "1440x900", label: "1440×900", w: 1440, h: 760 },
  { id: "1280x720", label: "1280×720", w: 1280, h: 660 },
  { id: "768x1024", label: "768×1024 (平板)", w: 768, h: 620 },
  { id: "390x844", label: "390×844 (手机)", w: 390, h: 610 },
]

const activeScene = ref<SceneId>("docx")
const mode = ref<CompareMode>("split")
const splitPct = ref(50)
const viewportId = ref<ViewportId>("auto")
const isDark = ref(readDemoTheme() === "dark")
const reduceMotion = ref(false)
const showSelection = ref(true)

provide("refineReduceMotion", reduceMotion)

const currentViewport = computed(() => viewports.find((v) => v.id === viewportId.value) ?? viewports[0])
const currentSceneComponent = computed(() => sceneComponents[activeScene.value])
</script>

<template>
  <div class="rc-page" :class="{ 'rc-page--dark': isDark }" data-testid="ui-refine-compare-page">
    <!-- Compact Studio Control Header -->
    <header class="rc-head">
      <div class="rc-head__brand">
        <span class="rc-brand-dot"><KubaiIcon name="layers" :size="15" color="#ffffff" /></span>
        <div>
          <h1>UI Refine 像素级对比台</h1>
          <p>左：当前线上真实组件 · 右：纯控件库 Refine v2 × Kubai Icons（无 AI 对话框 · 4 类标准选区 · 移动端自适应）</p>
        </div>
      </div>

      <div class="rc-head__tools">
        <!-- Mode Segmented Switch -->
        <div class="rc-seg" role="group" aria-label="对比模式">
          <button type="button" :class="{ active: mode === 'split' }" data-testid="mode-split" @click="mode = 'split'">滑杆对比</button>
          <button type="button" :class="{ active: mode === 'after' }" data-testid="mode-after" @click="mode = 'after'">沉浸新版</button>
          <button type="button" :class="{ active: mode === 'before' }" data-testid="mode-before" @click="mode = 'before'">仅看旧版</button>
        </div>

        <!-- Quick Split Snaps -->
        <div v-if="mode === 'split'" class="rc-snaps">
          <button v-for="p in [0, 50, 100]" :key="p" type="button" :class="{ active: Math.round(splitPct) === p }" @click="splitPct = p">{{ p }}%</button>
        </div>

        <!-- Selection overlay toggle -->
        <button
          type="button"
          class="rc-tool-btn"
          :class="{ active: showSelection }"
          data-testid="refine-selection-toggle"
          @click="showSelection = !showSelection"
        >
          <KubaiIcon name="move-diagonal-2" :size="14" />
          显示选区组件
        </button>

        <!-- Viewport preset -->
        <select v-model="viewportId" class="rc-select" aria-label="视口预设" data-testid="refine-viewport-select">
          <option v-for="vp in viewports" :key="vp.id" :value="vp.id">{{ vp.label }}</option>
        </select>

        <!-- Theme toggle -->
        <button type="button" class="rc-tool-btn" data-testid="refine-theme-toggle" @click="isDark = !isDark">
          <KubaiIcon :name="isDark ? 'sun' : 'moon'" :size="14" />
          {{ isDark ? "亮色" : "暗色" }}
        </button>

        <!-- Motion toggle -->
        <button type="button" class="rc-tool-btn" :class="{ active: !reduceMotion }" @click="reduceMotion = !reduceMotion">
          <KubaiIcon name="rotate-cw" :size="14" />
          {{ reduceMotion ? "静止态" : "Kubai 动效" }}
        </button>
      </div>
    </header>

    <!-- 6 Scene Tabs -->
    <nav class="rc-tabs" aria-label="对比场景切换">
      <button
        v-for="sc in scenes"
        :key="sc.id"
        type="button"
        class="rc-tab"
        :class="{ 'rc-tab--active': activeScene === sc.id }"
        :style="activeScene === sc.id ? { '--tab-accent': sc.color } : undefined"
        :data-testid="`scene-tab-${sc.id}`"
        @click="activeScene = sc.id"
      >
        <KubaiIcon :name="sc.icon" :size="15" :color="activeScene === sc.id ? sc.color : undefined" />
        <span>{{ sc.label }}</span>
        <i class="rc-tab__badge" :style="{ background: `${sc.color}18`, color: sc.color }">{{ sc.badge }}</i>
      </button>
    </nav>

    <!-- Dedicated non-overlapping comparison legend row -->
    <div v-if="mode === 'split'" class="rc-legend">
      <span class="rc-legend__before">← BEFORE · 线上真实生产组件</span>
      <span class="rc-legend__tip">拖拽蓝色滑杆左右对比 · 双击复位 50% · 键盘 ←/→ 逐 1% 微调</span>
      <span class="rc-legend__after">AFTER · 纯控件库 v2 × Kubai Icons →</span>
    </div>

    <!-- Split Stage -->
    <main class="rc-stage-wrap">
      <component
        :is="currentSceneComponent"
        :key="`${activeScene}-${isDark ? 'd' : 'l'}`"
        :mode="mode"
        :split-pct="splitPct"
        :viewport-width="currentViewport.w"
        :viewport-height="currentViewport.h"
        :is-dark="isDark"
        :reduce-motion="reduceMotion"
        :show-selection="showSelection"
        @update:split-pct="splitPct = $event"
      />
    </main>
  </div>
</template>

<style scoped>
.rc-page {
  min-height: calc(100vh - 54px);
  display: flex;
  flex-direction: column;
  gap: 10px;
  padding: 12px 16px 20px;
  background: #f2f4f7;
  color: #1f2328;
}
.rc-page--dark {
  background: #0d0f12;
  color: #e6e8eb;
}
.rc-head {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  min-width: 0;
  max-width: 100%;
  box-sizing: border-box;
  padding: 10px 14px;
  border-radius: 12px;
  background: #ffffff;
  box-shadow: 0 1px 4px rgb(0 0 0 / 5%), 0 0 0 0.5px rgb(0 0 0 / 10%);
}
.rc-page--dark .rc-head {
  background: #181a1f;
  box-shadow: 0 2px 10px rgb(0 0 0 / 40%), 0 0 0 0.5px rgb(255 255 255 / 12%);
}
.rc-head__brand { display: flex; align-items: center; gap: 10px; min-width: 0; max-width: 100%; }
.rc-head__brand > div { min-width: 0; max-width: 100%; }
.rc-brand-dot {
  width: 32px;
  height: 32px;
  border-radius: 9px;
  background: linear-gradient(135deg, #2563eb, #3276cd);
  display: flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 32px;
}
.rc-head__brand h1 { margin: 0; font-size: 15px; font-weight: 700; line-height: 1.25; }
.rc-head__brand p { margin: 1px 0 0; font-size: 11.5px; color: #57606a; }
.rc-page--dark .rc-head__brand p { color: #9aa3af; }
.rc-head__tools { display: flex; flex-wrap: wrap; align-items: center; gap: 7px; min-width: 0; max-width: 100%; }
.rc-seg, .rc-snaps {
  display: inline-flex;
  gap: 2px;
  padding: 2px;
  border-radius: 8px;
  background: #eef0f4;
}
.rc-page--dark .rc-seg,
.rc-page--dark .rc-snaps { background: #262a31; }
.rc-seg button, .rc-snaps button {
  height: 26px;
  padding: 0 10px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: #57606a;
  font-size: 12px;
  font-weight: 500;
  cursor: pointer;
  white-space: nowrap;
}
.rc-page--dark .rc-seg button,
.rc-page--dark .rc-snaps button { color: #a8b0ba; }
.rc-seg button.active, .rc-snaps button.active {
  background: #ffffff;
  color: #2563eb;
  font-weight: 600;
  box-shadow: 0 1px 2px rgb(0 0 0 / 10%);
}
.rc-page--dark .rc-seg button.active,
.rc-page--dark .rc-snaps button.active {
  background: #181a1f;
  color: #60a5fa;
}
.rc-select {
  height: 30px;
  max-width: 100%;
  padding: 0 8px;
  border-radius: 8px;
  border: 0.5px solid #c5cbd3;
  background: #ffffff;
  color: #1f2328;
  font-size: 12px;
}
.rc-page--dark .rc-select { background: #262a31; border-color: #3a404a; color: #e6e8eb; }
.rc-tool-btn {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  height: 30px;
  padding: 0 10px;
  border-radius: 8px;
  border: 0.5px solid #c5cbd3;
  background: #ffffff;
  color: #1f2328;
  font-size: 12px;
  font-weight: 500;
  cursor: pointer;
  white-space: nowrap;
}
.rc-page--dark .rc-tool-btn { background: #262a31; border-color: #3a404a; color: #e6e8eb; }
.rc-tool-btn.active { border-color: #2563eb; color: #2563eb; background: #eff6ff; }
.rc-page--dark .rc-tool-btn.active { background: rgb(37 99 235 / 20%); color: #60a5fa; border-color: #60a5fa; }
.rc-tabs {
  display: flex;
  flex-wrap: wrap;
  gap: 6px;
}
.rc-tab {
  display: inline-flex;
  align-items: center;
  gap: 6px;
  height: 36px;
  padding: 0 12px;
  border-radius: 10px;
  border: 0.5px solid #cfd5dd;
  background: #ffffff;
  color: #4b525a;
  font-size: 12.5px;
  font-weight: 500;
  cursor: pointer;
  transition: all 140ms ease;
}
.rc-page--dark .rc-tab { background: #181a1f; border-color: #2e333b; color: #b1b9c4; }
.rc-tab:hover { border-color: #b7bec8; color: #1f2328; }
.rc-page--dark .rc-tab:hover { color: #e6e8eb; }
.rc-tab--active {
  border-color: var(--tab-accent, #2563eb);
  color: var(--tab-accent, #2563eb);
  font-weight: 600;
  box-shadow: 0 2px 8px color-mix(in srgb, var(--tab-accent, #2563eb) 18%, transparent);
}
.rc-tab__badge {
  font-style: normal;
  font-size: 10px;
  font-weight: 700;
  padding: 1px 6px;
  border-radius: 999px;
}
.rc-stage-wrap {
  flex: 1 1 auto;
  min-height: 0;
}
.rc-legend {
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  padding: 2px 6px;
  font-size: 11px;
  font-weight: 600;
}
.rc-legend__before { color: #57606a; }
.rc-page--dark .rc-legend__before { color: #9aa3af; }
.rc-legend__tip { color: #8b949e; font-weight: 400; font-size: 10.5px; }
.rc-legend__after { color: #2563eb; }
.rc-page--dark .rc-legend__after { color: #60a5fa; }
@media (max-width: 720px) {
  .rc-page { padding: 8px 8px 16px; }
  .rc-legend__tip { display: none; }
}
</style>

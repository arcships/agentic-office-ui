<script setup lang="ts">
import { provide, ref } from "vue"
import {
  OfficeBadge,
  OfficeButton,
  OfficeEmptyState,
  OfficeErrorState,
  OfficeIcon,
  OfficeInput,
  OfficeLoadingState,
  OfficeThemeProvider,
} from "@arcships/vue-ui"
import BeforeAfterSplitStage, { type CompareMode } from "../BeforeAfterSplitStage.vue"
import KubaiIcon from "../KubaiIcon.vue"
import RefinedSelectionOverlay from "../RefinedSelectionOverlay.vue"
import { CUSTOM_OFFICE_ICON_NAMES, CUSTOM_OFFICE_ICONS } from "../office-custom-icons"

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

const strokeWidth = ref(1.65)
const lineVariant = ref<"outline" | "line-duo" | "fill" | "solid-tint">("outline")
const lastAction = ref("点击任意选区操作条体验状态反馈")
provide("refineIconStroke", strokeWidth)
provide("refineIconVariant", lineVariant)

const formatTokens = [
  { id: "docx", label: "DOCX 文档蓝", hex: "#3276cd", darkHex: "#5b9cf0", icon: "file-text" },
  { id: "xlsx", label: "XLSX 表格绿", hex: "#4fa16b", darkHex: "#68bf86", icon: "file-spreadsheet" },
  { id: "pptx", label: "PPTX 演示橙红", hex: "#d33922", darkHex: "#ee6a54", icon: "presentation" },
  { id: "pdf", label: "PDF 绯红", hex: "#ef4444", darkHex: "#f87171", icon: "file-image" },
  { id: "ofd", label: "OFD 印章红", hex: "#b91c1c", darkHex: "#f87171", icon: "shield-check" },
  { id: "system", label: "系统主色", hex: "#2563eb", darkHex: "#60a5fa", icon: "sliders" },
]

const lineShowcase = [
  "bold", "italic", "underline", "strikethrough", "align-left", "align-center", "align-right", "list",
  "list-ordered", "list-tree", "highlighter", "paint-bucket", "eraser", "table", "chart-column-increasing",
  "filter", "snowflake", "function", "sigma", "wrap-text", "rubber-stamp", "signature", "shield-check",
  "message-square-diff", "message-square-plus", "bookmark", "sidebar", "columns", "ruler", "zoom-in",
  "rotate-cw", "undo-2", "redo-2", "save", "printer", "download", "search", "settings", "sun", "moon",
]

const layeredShowcase = [
  { name: "file-text", label: "Word / DOCX" },
  { name: "file-spreadsheet", label: "Excel / XLSX" },
  { name: "presentation", label: "PPT / PPTX" },
  { name: "file-image", label: "图片 / PDF" },
  { name: "folder", label: "文件夹" },
  { name: "folder-open", label: "已打开" },
  { name: "shield-check", label: "已验签" },
  { name: "printer", label: "打印输出" },
  { name: "upload", label: "拖拽上传" },
  { name: "triangle-alert", label: "异常提醒" },
]

const oldIcons = [
  "bold", "italic", "underline", "strikethrough", "align-left", "align-center", "align-right", "list",
  "list-ordered", "table", "download", "upload", "printer", "save", "search", "settings",
  "undo-2", "redo-2", "copy", "trash-2", "eye", "lock", "file-text", "folder",
]
</script>

<template>
  <BeforeAfterSplitStage
    :mode="props.mode"
    :split-pct="props.splitPct"
    :viewport-width="props.viewportWidth"
    :viewport-height="props.viewportHeight"
    :is-dark="props.isDark"
    before-label="BEFORE · 当前 @arcships/vue-ui（Lucide 单色基线）"
    after-label="AFTER · Design System v2 · 选区体系 & Kubai Icons"
    @update:split-pct="emit('update:splitPct', $event)"
  >
    <template #before>
      <OfficeThemeProvider :theme="props.isDark ? 'dark' : 'light'" class="ds-before">
        <div class="ds-pane rf-scroll-thin">
          <div class="ds-title">当前生产原语与 Lucide 图标（单色中性风）</div>
          <div class="ds-row">
            <OfficeButton variant="default">主操作</OfficeButton>
            <OfficeButton variant="secondary">次要</OfficeButton>
            <OfficeButton variant="outline">描边</OfficeButton>
            <OfficeButton variant="destructive">删除</OfficeButton>
            <OfficeBadge>默认标签</OfficeBadge>
            <OfficeInput placeholder="搜索文档…" style="max-width: 180px" />
          </div>
          <div class="ds-sub">现有 Lucide 图标子集（无 hover 语义动效 / 与 Hugeicons 混用）</div>
          <div class="ds-icon-grid">
            <div v-for="n in oldIcons" :key="n" class="ds-icon-cell">
              <OfficeIcon :name="n" :size="18" />
              <span>{{ n }}</span>
            </div>
          </div>
          <div class="ds-states">
            <OfficeEmptyState title="暂无文档" description="拖入 DOCX / XLSX / PPTX / PDF 文件" icon="file-text" />
            <OfficeErrorState title="加载失败" description="无法解析当前文件" :show-retry="false" />
            <OfficeLoadingState title="正在打开文档…" />
          </div>
        </div>
      </OfficeThemeProvider>
    </template>

    <template #after="{ bp }">
      <div
        class="rf-shell ds-after"
        data-refine-v2
        data-refine-app="system"
        :data-refine-bp="bp"
        :data-refine-theme="props.isDark ? 'dark' : 'light'"
        :data-refine-reduce-motion="props.reduceMotion ? 'true' : 'false'"
      >
        <div class="ds-after__head">
          <div>
            <h2>Design System v2 × 选区控件体系 &amp; Kubai Icons</h2>
            <p>纯控件库设计标准（不含 AI 对话框）· 支持亮暗主题、容器响应式与描边实时调参。</p>
          </div>
          <div class="ds-controls">
            <div class="ds-ctrl-group">
              <span>描边</span>
              <button v-for="w in [1.25, 1.5, 1.65, 1.75, 2.0]" :key="w" type="button" :class="{ active: strokeWidth === w }" @click="strokeWidth = w">{{ w }}</button>
            </div>
            <div class="ds-ctrl-group">
              <span>变体</span>
              <button v-for="v in (['outline', 'line-duo', 'fill', 'solid-tint'] as const)" :key="v" type="button" :class="{ active: lineVariant === v }" @click="lineVariant = v">{{ v }}</button>
            </div>
          </div>
        </div>

        <div class="ds-after__scroll rf-scroll-thin">
          <!-- 1. Selection & Region Component System (4 Standard Kinds) -->
          <section class="ds-sec">
            <div class="ds-sec-head">
              <h3>1. 选中区域与对象选框组件体系（4 类标准选区）</h3>
              <span class="ds-sec-note">{{ lastAction }}</span>
            </div>
            <div class="ds-sel-grid">
              <div class="ds-sel-card">
                <div class="ds-sel-card__head">
                  <strong>① 文本选区（Text Selection）</strong>
                  <code>DOCX / 富文本</code>
                </div>
                <div class="ds-sel-card__stage">
                  <RefinedSelectionOverlay
                    kind="text"
                    accent="#3276cd"
                    :inline="true"
                    :compact="bp === 'mobile'"
                    sample-text="本季度围绕客户留存与交付效率制定两项关键目标。"
                    meta="已选 23 字 · 段落 P3"
                    @action="(a) => lastAction = `文本选区操作：${a}`"
                  />
                </div>
              </div>

              <div class="ds-sel-card">
                <div class="ds-sel-card__head">
                  <strong>② 单元格范围选区（Range Selection）</strong>
                  <code>XLSX / 表格</code>
                </div>
                <div class="ds-sel-card__stage">
                  <RefinedSelectionOverlay
                    kind="range"
                    accent="#4fa16b"
                    label="B2:D5"
                    meta="B2:D5 · 4行×3列 · 求和 1,428.9"
                    :inline="true"
                    :compact="bp === 'mobile'"
                  />
                </div>
              </div>

              <div class="ds-sel-card">
                <div class="ds-sel-card__head">
                  <strong>③ 对象变换选框（Object Transform）</strong>
                  <code>PPTX / 图片 / 图表</code>
                </div>
                <div class="ds-sel-card__stage ds-sel-card__stage--tall">
                  <RefinedSelectionOverlay
                    kind="object"
                    accent="#d33922"
                    label="季度营收对比图表"
                    meta="420 × 128 px · 0°"
                    :inline="true"
                    :compact="bp === 'mobile'"
                    @action="(a) => lastAction = `对象选框操作：${a}`"
                  />
                </div>
              </div>

              <div class="ds-sel-card">
                <div class="ds-sel-card__head">
                  <strong>④ 区域标注选框（Region Selection）</strong>
                  <code>PDF / OFD 版式</code>
                </div>
                <div class="ds-sel-card__stage">
                  <RefinedSelectionOverlay
                    kind="region"
                    accent="#ef4444"
                    label="区域选区 #1 · 340×118 pt"
                    :inline="true"
                    :compact="bp === 'mobile'"
                    @action="(a) => lastAction = `区域选框操作：${a}`"
                  />
                </div>
              </div>
            </div>
          </section>

          <!-- 2. Format Accent Tokens -->
          <section class="ds-sec">
            <h3>2. 格式语义强调色 + 系统主色</h3>
            <div class="ds-token-grid">
              <div v-for="tok in formatTokens" :key="tok.id" class="ds-token-card">
                <div class="ds-token-swatch" :style="{ background: props.isDark ? tok.darkHex : tok.hex }">
                  <KubaiIcon :name="tok.icon" :size="20" color="#ffffff" />
                </div>
                <div>
                  <strong>{{ tok.label }}</strong>
                  <code>{{ props.isDark ? tok.darkHex : tok.hex }}</code>
                </div>
              </div>
            </div>
          </section>

          <!-- 3. Layered 3D-style Hero / File / Empty Icons -->
          <section class="ds-sec">
            <h3>3. Kubai Layered（32–40px · 文件类型 / 空态 / 拖拽上传）</h3>
            <div class="ds-layered-grid">
              <div v-for="item in layeredShowcase" :key="item.name" class="ds-layered-cell">
                <KubaiIcon :name="item.name" icon-style="layered" :size="36" />
                <span>{{ item.label }}</span>
              </div>
            </div>
          </section>

          <!-- 4. Custom 15 Office Grid/Border Icons -->
          <section class="ds-sec">
            <h3>4. 15 枚自绘办公缺口图标（严格遵循 Kubai Line 规范，同步描边与动效）</h3>
            <div class="ds-icon-grid ds-icon-grid--custom">
              <button v-for="name in CUSTOM_OFFICE_ICON_NAMES" :key="name" type="button" class="ds-icon-cell ds-icon-cell--v2">
                <KubaiIcon :name="name" :size="20" />
                <span>{{ CUSTOM_OFFICE_ICONS[name].label }}</span>
                <code>{{ name }}</code>
              </button>
            </div>
          </section>

          <!-- 5. High-density Line Icons -->
          <section class="ds-sec">
            <h3>5. Kubai Line 高密度工具栏图标（16–18px · 悬停体验动效）</h3>
            <div class="ds-icon-grid">
              <button v-for="name in lineShowcase" :key="name" type="button" class="ds-icon-cell ds-icon-cell--v2">
                <KubaiIcon :name="name" :size="18" />
                <span>{{ name }}</span>
              </button>
            </div>
          </section>
        </div>
      </div>
    </template>
  </BeforeAfterSplitStage>
</template>

<style scoped>
.ds-before { display: block; width: 100%; height: 100%; }
.ds-pane { width: 100%; height: 100%; overflow: auto; padding: 20px 24px; display: flex; flex-direction: column; gap: 16px; background: var(--office-background); color: var(--office-foreground); }
.ds-title { font-size: 16px; font-weight: 650; }
.ds-sub { font-size: 12.5px; color: var(--office-muted-foreground); }
.ds-row { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.ds-states { display: grid; grid-template-columns: repeat(auto-fit, minmax(220px, 1fr)); gap: 12px; }

.ds-after { background: var(--rf-chrome-bg); }
.ds-after__head {
  flex: 0 0 auto;
  display: flex;
  flex-wrap: wrap;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 12px 18px;
  background: var(--rf-chrome-card);
  border-bottom: var(--rf-hairline) solid var(--rf-border);
}
.ds-after__head h2 { margin: 0; font-size: 15px; font-weight: 700; }
.ds-after__head p { margin: 2px 0 0; font-size: 11.5px; color: var(--rf-text-secondary); }
.ds-controls { display: flex; flex-wrap: wrap; gap: 8px; }
.ds-ctrl-group { display: flex; align-items: center; gap: 3px; padding: 3px; border-radius: 8px; background: var(--rf-field-bg); font-size: 11px; overflow-x: auto; max-width: 100%; }
.ds-ctrl-group span { padding: 0 6px; color: var(--rf-text-muted); font-weight: 600; white-space: nowrap; }
.ds-ctrl-group button { height: 24px; padding: 0 8px; border: 0; border-radius: 6px; background: transparent; color: var(--rf-text-secondary); font-size: 11px; font-weight: 500; cursor: pointer; white-space: nowrap; }
.ds-ctrl-group button.active { background: var(--rf-chrome-card); color: var(--rf-accent); font-weight: 700; box-shadow: 0 1px 2px rgb(0 0 0 / 12%); }
.ds-after__scroll { flex: 1 1 auto; overflow: auto; padding: 14px 16px 36px; display: flex; flex-direction: column; gap: 18px; }
.ds-sec { display: flex; flex-direction: column; gap: 10px; }
.ds-sec-head { display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 8px; }
.ds-sec h3 { margin: 0; font-size: 13px; font-weight: 700; color: var(--rf-text); }
.ds-sec-note { font-size: 11px; color: var(--rf-accent); background: var(--rf-accent-soft); padding: 2px 8px; border-radius: 999px; font-weight: 500; }

/* 4-kind Selection Component Showcase Grid */
.ds-sel-grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 12px;
}
.ds-sel-card {
  display: flex;
  flex-direction: column;
  gap: 10px;
  padding: 12px 14px;
  border-radius: 12px;
  background: var(--rf-chrome-card);
  box-shadow: var(--rf-shadow-card);
  min-width: 0;
}
.ds-sel-card__head {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  font-size: 12px;
}
.ds-sel-card__head code {
  font-size: 10px;
  font-family: var(--rf-font-mono);
  padding: 1px 6px;
  border-radius: 999px;
  background: var(--rf-field-bg);
  color: var(--rf-text-secondary);
  white-space: nowrap;
}
.ds-sel-card__stage {
  padding: 18px 14px 16px;
  border-radius: 9px;
  background: var(--rf-canvas-bg);
  border: var(--rf-hairline) dashed var(--rf-border-strong);
  display: flex;
  align-items: center;
  justify-content: center;
  min-height: 124px;
  overflow: visible;
}
.ds-sel-card__stage--tall {
  padding-top: 22px;
  padding-bottom: 28px;
}

.ds-token-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(175px, 1fr)); gap: 10px; }
.ds-token-card { display: flex; align-items: center; gap: 10px; padding: 10px; border-radius: 11px; background: var(--rf-chrome-card); box-shadow: var(--rf-shadow-card); }
.ds-token-swatch { width: 40px; height: 40px; border-radius: 10px; display: flex; align-items: center; justify-content: center; flex: 0 0 40px; }
.ds-token-card strong { display: block; font-size: 12px; }
.ds-token-card code { font-size: 11px; color: var(--rf-text-muted); font-family: var(--rf-font-mono); }
.ds-layered-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(96px, 1fr)); gap: 8px; }
.ds-layered-cell { display: flex; flex-direction: column; align-items: center; gap: 6px; padding: 12px 6px; border-radius: 11px; background: var(--rf-chrome-card); box-shadow: var(--rf-shadow-card); font-size: 11px; font-weight: 500; text-align: center; }
.ds-icon-grid { display: grid; grid-template-columns: repeat(auto-fill, minmax(88px, 1fr)); gap: 6px; }
.ds-icon-grid--custom { grid-template-columns: repeat(auto-fill, minmax(106px, 1fr)); }
.ds-icon-cell {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 5px;
  padding: 10px 6px;
  border-radius: 8px;
  border: var(--rf-hairline) solid var(--office-border, var(--rf-border));
  background: transparent;
  color: inherit;
  font-size: 10.5px;
  text-align: center;
}
.ds-icon-cell--v2 {
  background: var(--rf-chrome-card);
  border-color: var(--rf-border-subtle);
  cursor: pointer;
  transition: transform 120ms ease, border-color 120ms ease, background 120ms ease;
}
.ds-icon-cell--v2:hover {
  border-color: var(--rf-accent);
  background: var(--rf-accent-soft);
  transform: translateY(-1px);
}
.ds-icon-cell--v2 code { font-size: 9px; color: var(--rf-text-muted); font-family: var(--rf-font-mono); }

@container rf-app (max-width: 760px) {
  .ds-sel-grid {
    grid-template-columns: 1fr;
  }
  .ds-after__head {
    padding: 10px 12px;
  }
  .ds-after__scroll {
    padding: 12px 10px 28px;
  }
}
</style>

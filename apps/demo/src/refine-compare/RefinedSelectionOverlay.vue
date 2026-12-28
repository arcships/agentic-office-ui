<script setup lang="ts">
import { ref } from "vue"
import KubaiIcon from "./KubaiIcon.vue"

export type SelectionKind = "text" | "range" | "object" | "region"

export interface SelectionActionItem {
  id: string
  label: string
  icon: string
  danger?: boolean
}

const props = withDefaults(defineProps<{
  kind: SelectionKind
  label?: string
  meta?: string
  accent?: string
  sampleText?: string
  compact?: boolean
  inline?: boolean
  actions?: SelectionActionItem[]
}>(), {
  compact: false,
  inline: false,
})

const emit = defineEmits<{
  (e: "action", id: string): void
}>()

const activeTools = ref<Record<string, boolean>>({ bold: true, hl: false })

function trigger(id: string): void {
  if (["bold", "italic", "underline", "hl"].includes(id)) {
    activeTools.value[id] = !activeTools.value[id]
  }
  emit("action", id)
}

const defaultTextActions: SelectionActionItem[] = [
  { id: "bold", label: "加粗", icon: "bold" },
  { id: "italic", label: "斜体", icon: "italic" },
  { id: "underline", label: "下划线", icon: "underline" },
  { id: "hl", label: "高亮", icon: "highlighter" },
  { id: "comment", label: "批注", icon: "message-square-plus" },
  { id: "link", label: "链接", icon: "link-2" },
]

const defaultObjectActions: SelectionActionItem[] = [
  { id: "front", label: "置顶", icon: "layers" },
  { id: "align", label: "对齐", icon: "align-center" },
  { id: "lock", label: "锁定", icon: "lock" },
  { id: "delete", label: "删除", icon: "trash", danger: true },
]

const defaultRegionActions: SelectionActionItem[] = [
  { id: "hl", label: "高亮", icon: "highlighter" },
  { id: "comment", label: "批注", icon: "message-square-plus" },
  { id: "redact", label: "脱敏", icon: "eye-off" },
  { id: "copy-ref", label: "复制引用", icon: "copy" },
  { id: "cancel", label: "取消", icon: "x" },
]
</script>

<template>
  <div
    class="rf-sel"
    :class="[
      `rf-sel--${kind}`,
      { 'rf-sel--compact': compact, 'rf-sel--inline': inline },
    ]"
    :style="accent ? { '--sel-accent': accent } : undefined"
    data-testid="refine-selection-overlay"
    :data-selection-kind="kind"
  >
    <!-- 1. TEXT SELECTION + FLOATING FORMAT TOOLBAR -->
    <template v-if="kind === 'text'">
      <div class="rf-sel-toolbar" role="toolbar" aria-label="文本选区格式工具条">
        <button
          v-for="act in (actions ?? defaultTextActions)"
          :key="act.id"
          type="button"
          class="rf-sel-tb-btn"
          :class="{ 'rf-sel-tb-btn--active': activeTools[act.id] }"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <KubaiIcon :name="act.icon" :size="13" />
          <span v-if="!compact">{{ act.label }}</span>
        </button>
      </div>
      <div class="rf-sel-text-band">
        <span class="rf-sel-text-wash">
          {{ sampleText || "已选中当前段落核心表述（28 字）" }}
          <i class="rf-sel-caret" aria-hidden="true" />
        </span>
      </div>
      <div v-if="meta" class="rf-sel-chip rf-sel-chip--bottom">{{ meta }}</div>
    </template>

    <!-- 2. RANGE SELECTION (Excel Cell Grid Frame + Anchor + Fill Handle) -->
    <template v-else-if="kind === 'range'">
      <div class="rf-sel-range-frame">
        <span class="rf-sel-range-anchor" aria-hidden="true" />
        <span class="rf-sel-range-label">{{ label || "B2:D5" }}</span>
        <span class="rf-sel-fill-handle" title="拖动填充柄自动序列填充" aria-hidden="true" />
      </div>
      <div class="rf-sel-chip rf-sel-chip--range">
        <KubaiIcon name="cells" :size="11" />
        <span>{{ meta || "B2:D5 · 4行×3列 · 求和 1,428.9" }}</span>
      </div>
    </template>

    <!-- 3. OBJECT TRANSFORM SELECTION (8 Resize Handles + Rotate Stem + Action Bar) -->
    <template v-else-if="kind === 'object'">
      <div class="rf-sel-obj-bar" role="toolbar" aria-label="对象选框操作条">
        <button
          v-for="act in (actions ?? defaultObjectActions)"
          :key="act.id"
          type="button"
          class="rf-sel-tb-btn"
          :class="{ 'rf-sel-tb-btn--danger': act.danger }"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <KubaiIcon :name="act.icon" :size="12.5" />
          <span v-if="!compact">{{ act.label }}</span>
        </button>
      </div>

      <div class="rf-sel-obj-frame">
        <span class="rf-sel-rot-stem" aria-hidden="true">
          <i class="rf-sel-rot-knob" title="旋转对象" />
        </span>
        <span v-for="pos in ['tl', 'tc', 'tr', 'ml', 'mr', 'bl', 'bc', 'br']" :key="pos" :class="`rf-sel-handle rf-sel-handle--${pos}`" />
        <div v-if="inline" class="rf-sel-obj-mock">
          <KubaiIcon name="chart-column-increasing" :size="20" color="var(--sel-accent, var(--rf-accent))" />
          <span>{{ label || "季度营收对比图表" }}</span>
        </div>
        <div class="rf-sel-chip rf-sel-chip--dim">{{ meta || "420 × 128 px · 0°" }}</div>
      </div>
    </template>

    <!-- 4. REGION SELECTION (PDF/OFD Semantic Box + 8 Handles + Pure Action Bar) -->
    <template v-else>
      <div class="rf-sel-reg-frame">
        <span class="rf-sel-reg-tag">
          <KubaiIcon name="bookmark" :size="11" color="#ffffff" />
          {{ label || "区域选区 #1 · 340×118 pt" }}
        </span>
        <span v-for="pos in ['tl', 'tc', 'tr', 'ml', 'mr', 'bl', 'bc', 'br']" :key="pos" :class="`rf-sel-handle rf-sel-handle--${pos}`" />
      </div>
      <div class="rf-sel-reg-bar" role="toolbar" aria-label="区域选区操作条">
        <button
          v-for="act in (actions ?? defaultRegionActions)"
          :key="act.id"
          type="button"
          class="rf-sel-tb-btn"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <KubaiIcon :name="act.icon" :size="12.5" />
          <span v-if="!compact || act.id === 'hl' || act.id === 'comment'">{{ act.label }}</span>
        </button>
      </div>
    </template>
  </div>
</template>

<style scoped>
.rf-sel {
  --sel-accent: var(--rf-accent, #3276cd);
  position: relative;
  display: inline-flex;
  flex-direction: column;
  align-items: flex-start;
  pointer-events: auto;
  max-width: 100%;
}
.rf-sel--inline {
  width: 100%;
  align-items: stretch;
}

/* Floating pure-Office toolbars */
.rf-sel-toolbar,
.rf-sel-obj-bar,
.rf-sel-reg-bar {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  flex-wrap: nowrap;
  gap: 2px;
  padding: 3px 4px;
  border-radius: 9px;
  background: var(--rf-panel-surface, #ffffff);
  border: var(--rf-hairline, 0.5px) solid var(--rf-border, #dde1e6);
  box-shadow: var(--rf-shadow-float, 0 8px 24px rgb(0 0 0 / 14%));
  max-width: 100%;
  overflow-x: auto;
  scrollbar-width: none;
  z-index: 6;
}
.rf-sel-toolbar::-webkit-scrollbar,
.rf-sel-obj-bar::-webkit-scrollbar,
.rf-sel-reg-bar::-webkit-scrollbar { display: none; }

.rf-sel-toolbar { margin-bottom: 6px; }
.rf-sel-obj-bar { margin-bottom: 20px; align-self: center; }
.rf-sel-reg-bar { margin-top: 8px; align-self: flex-end; }

.rf-sel-tb-btn {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 26px;
  padding: 0 7px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--rf-text, #1f2328);
  font-size: 11px;
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
  transition: background 120ms ease, color 120ms ease;
}
.rf-sel-tb-btn:hover {
  background: var(--rf-chrome-card-hover, #f0f2f5);
}
.rf-sel-tb-btn--active {
  background: color-mix(in srgb, var(--sel-accent) 16%, transparent);
  color: var(--sel-accent);
  font-weight: 600;
}
.rf-sel-tb-btn--danger {
  color: var(--rf-danger, #d13438);
}
.rf-sel-tb-btn--danger:hover {
  background: var(--rf-danger-soft, #fdf2f2);
}

/* 1. Text selection wash + caret */
.rf-sel-text-band {
  display: inline-flex;
  align-items: center;
  max-width: 100%;
  padding: 4px;
  border-radius: 7px;
  background: color-mix(in srgb, var(--rf-panel-surface, #ffffff) 92%, transparent);
  backdrop-filter: blur(8px);
  box-shadow: 0 4px 14px rgb(0 0 0 / 12%);
}
.rf-sel-text-wash {
  position: relative;
  display: inline-flex;
  align-items: center;
  padding: 4px 8px 4px 7px;
  border-radius: 4px;
  background: color-mix(in srgb, var(--sel-accent) 22%, transparent);
  border-bottom: 2px solid var(--sel-accent);
  color: var(--rf-text, #1f2328);
  font-size: 12.5px;
  line-height: 1.4;
  font-weight: 500;
}
.rf-sel-caret {
  display: inline-block;
  width: 2px;
  height: 1.15em;
  margin-left: 3px;
  border-radius: 1px;
  background: var(--sel-accent);
  box-shadow: 0 0 0 1px rgb(255 255 255 / 60%);
}

/* Readout pills */
.rf-sel-chip {
  display: inline-flex;
  align-items: center;
  gap: 5px;
  padding: 2px 8px;
  border-radius: 999px;
  font-size: 10.5px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  white-space: nowrap;
  box-shadow: 0 2px 8px rgb(0 0 0 / 12%);
}
.rf-sel-chip--bottom {
  margin-top: 5px;
  background: var(--rf-panel-surface, #ffffff);
  color: var(--sel-accent);
  border: var(--rf-hairline, 0.5px) solid color-mix(in srgb, var(--sel-accent) 36%, transparent);
}
.rf-sel-chip--range {
  margin-top: 6px;
  align-self: flex-end;
  background: #4fa16b;
  color: #ffffff;
}
.rf-sel-chip--dim {
  position: absolute;
  left: 50%;
  bottom: -22px;
  transform: translateX(-50%);
  background: #1f2328;
  color: #f8fafc;
}

/* 2. Range selection frame (Excel green) */
.rf-sel-range-frame {
  position: relative;
  width: 100%;
  min-width: 180px;
  height: 88px;
  border: 2px solid var(--sel-accent, #4fa16b);
  border-radius: 2px;
  background: color-mix(in srgb, var(--sel-accent, #4fa16b) 11%, transparent);
  box-shadow: 0 0 0 1px rgb(255 255 255 / 75%) inset;
}
.rf-sel-range-anchor {
  position: absolute;
  top: 0;
  left: 0;
  width: 33.33%;
  height: 25%;
  background: var(--rf-paper-bg, #ffffff);
  opacity: 0.35;
  border-right: 1px dashed color-mix(in srgb, var(--sel-accent, #4fa16b) 65%, transparent);
  border-bottom: 1px dashed color-mix(in srgb, var(--sel-accent, #4fa16b) 65%, transparent);
}
.rf-sel-range-label {
  position: absolute;
  top: -19px;
  left: -2px;
  padding: 1px 6px;
  border-radius: 4px 4px 0 0;
  background: var(--sel-accent, #4fa16b);
  color: #ffffff;
  font-size: 10px;
  font-weight: 700;
  font-family: var(--rf-font-mono);
}
.rf-sel-fill-handle {
  position: absolute;
  right: -5px;
  bottom: -5px;
  width: 9px;
  height: 9px;
  background: var(--sel-accent, #4fa16b);
  border: 1.5px solid #ffffff;
  border-radius: 1px;
  cursor: crosshair;
  box-shadow: 0 1px 3px rgb(0 0 0 / 28%);
}

/* 3. Object transform box & 4. Region box */
.rf-sel-obj-frame,
.rf-sel-reg-frame {
  position: relative;
  width: 100%;
  min-width: 180px;
  min-height: 68px;
  border: 1.5px solid var(--sel-accent);
  border-radius: 3px;
  background: color-mix(in srgb, var(--sel-accent) 7%, transparent);
}
.rf-sel--object:not(.rf-sel--inline) {
  display: flex;
  width: 100%;
  height: 100%;
  align-items: stretch;
}
.rf-sel--object:not(.rf-sel--inline) .rf-sel-obj-frame {
  flex: 1 1 auto;
  min-height: 0;
}
.rf-sel--compact .rf-sel-obj-frame {
  min-height: 36px;
}
.rf-sel-reg-frame {
  border-width: 2px;
  border-style: dashed;
  background: color-mix(in srgb, var(--sel-accent) 10%, transparent);
  border-radius: 5px;
}
.rf-sel-obj-mock {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 8px;
  height: 72px;
  font-size: 12px;
  font-weight: 600;
  color: var(--rf-text, #1f2328);
}

/* Rotation stem + handle */
.rf-sel-rot-stem {
  position: absolute;
  left: 50%;
  top: -16px;
  width: 1.5px;
  height: 16px;
  margin-left: -0.75px;
  background: var(--sel-accent);
}
.rf-sel-rot-knob {
  position: absolute;
  top: -5px;
  left: -4.5px;
  width: 10px;
  height: 10px;
  border-radius: 50%;
  background: #ffffff;
  border: 2px solid var(--sel-accent);
  box-shadow: 0 1px 4px rgb(0 0 0 / 22%);
  cursor: grab;
}

/* 8 Resize handles */
.rf-sel-handle {
  position: absolute;
  width: 8px;
  height: 8px;
  background: #ffffff;
  border: 1.75px solid var(--sel-accent);
  border-radius: 2px;
  box-shadow: 0 1px 3px rgb(0 0 0 / 20%);
}
.rf-sel-handle--tl { top: -4.5px; left: -4.5px; cursor: nwse-resize; }
.rf-sel-handle--tc { top: -4.5px; left: calc(50% - 4px); cursor: ns-resize; }
.rf-sel-handle--tr { top: -4.5px; right: -4.5px; cursor: nesw-resize; }
.rf-sel-handle--ml { top: calc(50% - 4px); left: -4.5px; cursor: ew-resize; }
.rf-sel-handle--mr { top: calc(50% - 4px); right: -4.5px; cursor: ew-resize; }
.rf-sel-handle--bl { bottom: -4.5px; left: -4.5px; cursor: nesw-resize; }
.rf-sel-handle--bc { bottom: -4.5px; left: calc(50% - 4px); cursor: ns-resize; }
.rf-sel-handle--br { bottom: -4.5px; right: -4.5px; cursor: nwse-resize; }

/* Region label tag */
.rf-sel-reg-tag {
  position: absolute;
  top: -22px;
  left: -2px;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 8px;
  border-radius: 6px 6px 6px 2px;
  background: var(--sel-accent);
  color: #ffffff;
  font-size: 10.5px;
  font-weight: 600;
  white-space: nowrap;
  box-shadow: 0 3px 10px color-mix(in srgb, var(--sel-accent) 32%, transparent);
}
</style>

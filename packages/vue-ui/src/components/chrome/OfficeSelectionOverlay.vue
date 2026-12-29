<script setup lang="ts">
import { computed, ref } from "vue"
import { useOfficeUiMessages } from "../../i18n"
import OfficeIcon from "../OfficeIcon.vue"
import { officeClass } from "../ui/types"

export type OfficeSelectionKind = "text" | "range" | "object" | "region"

export interface OfficeSelectionActionItem {
  id: string
  label: string
  icon: string
  danger?: boolean
}

export interface OfficeSelectionOverlayProps {
  kind: OfficeSelectionKind
  label?: string
  meta?: string
  accent?: string
  sampleText?: string
  compact?: boolean
  inline?: boolean
  actions?: OfficeSelectionActionItem[]
  /** Controlled active action ids reflected in toolbar button pressed states. */
  activeIds?: string[]
  /** Disable all toolbar actions. */
  disabled?: boolean
  /** Extra classes merged on the root element. */
  class?: string
}

const props = withDefaults(defineProps<OfficeSelectionOverlayProps>(), {
  label: "",
  meta: "",
  accent: "",
  sampleText: "",
  compact: false,
  inline: false,
  actions: undefined,
  activeIds: undefined,
  disabled: false,
  class: "",
})

const emit = defineEmits<{
  action: [id: string]
}>()

const activeTools = ref<Record<string, boolean>>({})

const TOGGLE_TOOL_IDS = new Set(["bold", "italic", "underline", "hl"])

function isActive(id: string): boolean {
  if (props.activeIds !== undefined) return props.activeIds.includes(id)
  return Boolean(activeTools.value[id])
}

function isPressedAttr(id: string): boolean | undefined {
  if (props.activeIds !== undefined) return props.activeIds.includes(id)
  if (TOGGLE_TOOL_IDS.has(id)) return Boolean(activeTools.value[id])
  return undefined
}

function trigger(id: string): void {
  if (props.disabled) return
  if (props.activeIds === undefined && TOGGLE_TOOL_IDS.has(id)) {
    activeTools.value[id] = !activeTools.value[id]
  }
  emit("action", id)
}

const m = useOfficeUiMessages()

const defaultTextActions = computed<OfficeSelectionActionItem[]>(() => [
  { id: "bold", label: m.value.common.chrome.selBold, icon: "bold" },
  { id: "italic", label: m.value.common.chrome.selItalic, icon: "italic" },
  { id: "underline", label: m.value.common.chrome.selUnderline, icon: "underline" },
  { id: "hl", label: m.value.common.chrome.selHighlight, icon: "highlighter" },
  { id: "comment", label: m.value.common.chrome.selComment, icon: "message-square-plus" },
  { id: "link", label: m.value.common.chrome.selLink, icon: "link-2" },
])

const defaultObjectActions = computed<OfficeSelectionActionItem[]>(() => [
  { id: "front", label: m.value.common.chrome.selBringToFront, icon: "layers" },
  { id: "align", label: m.value.common.chrome.selAlign, icon: "align-center" },
  { id: "lock", label: m.value.common.chrome.selLock, icon: "lock" },
  { id: "delete", label: m.value.common.chrome.selDelete, icon: "trash", danger: true },
])

const defaultRegionActions = computed<OfficeSelectionActionItem[]>(() => [
  { id: "hl", label: m.value.common.chrome.selHighlight, icon: "highlighter" },
  { id: "comment", label: m.value.common.chrome.selComment, icon: "message-square-plus" },
  { id: "redact", label: m.value.common.chrome.selRedact, icon: "eye-off" },
  { id: "copy-ref", label: m.value.common.chrome.selCopyRef, icon: "copy" },
  { id: "cancel", label: m.value.common.chrome.selCancel, icon: "x" },
])

const handles = ["tl", "tc", "tr", "ml", "mr", "bl", "bc", "br"] as const

const classes = computed(() =>
  officeClass(
    "office-ui",
    "office-selection-overlay",
    `office-selection-overlay--${props.kind}`,
    props.compact && "office-selection-overlay--compact",
    props.inline && "office-selection-overlay--inline",
    props.class,
  ),
)

const resolvedStyle = computed(() =>
  props.accent ? { "--office-sel-accent": props.accent } : undefined,
)
</script>

<template>
  <div
    :class="classes"
    :style="resolvedStyle"
    :data-selection-kind="props.kind"
    data-slot="selection-overlay"
    data-testid="office-selection-overlay"
  >
    <template v-if="props.kind === 'text'">
      <div
        class="office-sel__bar"
        role="toolbar"
        :aria-label="m.common.chrome.selectionTextActions"
        data-slot="selection-toolbar"
      >
        <button
          v-for="act in (props.actions ?? defaultTextActions)"
          :key="act.id"
          type="button"
          class="office-sel__btn"
          :class="{ 'office-sel__btn--active': isActive(act.id), 'office-sel__btn--danger': act.danger }"
          :disabled="props.disabled"
          :aria-pressed="isPressedAttr(act.id)"
          :aria-label="act.label"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <OfficeIcon :name="act.icon" :size="13" />
          <span v-if="!props.compact">{{ act.label }}</span>
        </button>
      </div>
      <div v-if="props.sampleText || $slots.default" class="office-sel__text-band">
        <slot>
          <span class="office-sel__text-wash">
            {{ props.sampleText }}
            <i class="office-sel__caret" aria-hidden="true" />
          </span>
        </slot>
      </div>
      <div v-if="props.meta" class="office-sel__chip office-sel__chip--bottom">{{ props.meta }}</div>
    </template>

    <template v-else-if="props.kind === 'range'">
      <div class="office-sel__range-frame" data-slot="selection-frame">
        <span class="office-sel__range-anchor" aria-hidden="true" />
        <span v-if="props.label" class="office-sel__range-label">{{ props.label }}</span>
        <span class="office-sel__fill-handle" aria-hidden="true" />
      </div>
      <div v-if="props.meta" class="office-sel__chip office-sel__chip--range">
        <OfficeIcon name="cells" :size="11" />
        <span>{{ props.meta }}</span>
      </div>
    </template>

    <template v-else-if="props.kind === 'object'">
      <div
        class="office-sel__bar office-sel__bar--object"
        role="toolbar"
        :aria-label="m.common.chrome.selectionObjectActions"
        data-slot="selection-toolbar"
      >
        <button
          v-for="act in (props.actions ?? defaultObjectActions)"
          :key="act.id"
          type="button"
          class="office-sel__btn"
          :class="{ 'office-sel__btn--active': isActive(act.id), 'office-sel__btn--danger': act.danger }"
          :disabled="props.disabled"
          :aria-pressed="isPressedAttr(act.id)"
          :aria-label="act.label"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <OfficeIcon :name="act.icon" :size="13" />
          <span v-if="!props.compact">{{ act.label }}</span>
        </button>
      </div>

      <div class="office-sel__obj-frame" data-slot="selection-frame">
        <span class="office-sel__rot-stem" aria-hidden="true">
          <i class="office-sel__rot-knob" />
        </span>
        <span
          v-for="pos in handles"
          :key="pos"
          :class="`office-sel__handle office-sel__handle--${pos}`"
          aria-hidden="true"
        />
        <slot />
        <div v-if="props.meta" class="office-sel__chip office-sel__chip--dim">{{ props.meta }}</div>
      </div>
    </template>

    <template v-else>
      <div class="office-sel__reg-frame" data-slot="selection-frame">
        <span v-if="props.label" class="office-sel__reg-tag">
          <OfficeIcon name="bookmark" :size="11" />
          <span>{{ props.label }}</span>
        </span>
        <span
          v-for="pos in handles"
          :key="pos"
          :class="`office-sel__handle office-sel__handle--${pos}`"
          aria-hidden="true"
        />
        <slot />
      </div>
      <div
        class="office-sel__bar office-sel__bar--region"
        role="toolbar"
        :aria-label="m.common.chrome.selectionRegionActions"
        data-slot="selection-toolbar"
      >
        <button
          v-for="act in (props.actions ?? defaultRegionActions)"
          :key="act.id"
          type="button"
          class="office-sel__btn"
          :class="{ 'office-sel__btn--active': isActive(act.id), 'office-sel__btn--danger': act.danger }"
          :disabled="props.disabled"
          :aria-pressed="isPressedAttr(act.id)"
          :aria-label="act.label"
          :title="act.label"
          @click.stop="trigger(act.id)"
        >
          <OfficeIcon :name="act.icon" :size="13" />
          <span v-if="!props.compact || act.id === 'hl' || act.id === 'comment'">{{ act.label }}</span>
        </button>
      </div>
    </template>
  </div>
</template>

<style>
.office-selection-overlay,
.office-selection-overlay * {
  box-sizing: border-box;
}

.office-selection-overlay {
  --office-sel-accent: var(--office-app-accent);

  position: relative;
  display: inline-flex;
  flex-direction: column;
  align-items: flex-start;
  max-inline-size: 100%;
  pointer-events: auto;
}

.office-selection-overlay--inline {
  align-items: stretch;
  inline-size: 100%;
}

.office-selection-overlay--object:not(.office-selection-overlay--inline) {
  display: flex;
  align-items: stretch;
  inline-size: 100%;
  block-size: 100%;
  pointer-events: none;
}

.office-sel__bar {
  z-index: 6;
  display: inline-flex;
  flex: 0 0 auto;
  flex-wrap: nowrap;
  align-items: center;
  gap: 2px;
  max-inline-size: 100%;
  padding: 3px 4px;
  overflow-x: auto;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-float);
  pointer-events: auto;
  scrollbar-width: none;
}

.office-sel__bar::-webkit-scrollbar {
  display: none;
}

.office-selection-overlay--text .office-sel__bar {
  margin-block-end: 6px;
}

.office-sel__bar--object {
  align-self: center;
  margin-block-end: 20px;
}

.office-sel__bar--region {
  align-self: flex-end;
  margin-block-start: 8px;
}

.office-sel__btn {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 4px;
  block-size: 26px;
  padding-inline: 7px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
  transition:
    background-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.office-sel__btn:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
}

.office-sel__btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-sel__btn--active {
  background: color-mix(in oklab, var(--office-sel-accent) 16%, transparent);
  color: var(--office-sel-accent);
  font-weight: 600;
}

.office-sel__btn--danger {
  color: var(--office-destructive-foreground);
}

.office-sel__btn--danger:hover:not(:disabled) {
  background: color-mix(in oklab, var(--office-destructive) 12%, transparent);
}

.office-sel__text-band {
  display: inline-flex;
  align-items: center;
  max-inline-size: 100%;
  padding: 4px;
  border-radius: var(--office-radius-sm);
  background: color-mix(in oklab, var(--office-panel-surface) 92%, transparent);
  box-shadow: var(--office-shadow-card);
}

.office-sel__text-wash {
  position: relative;
  display: inline-flex;
  align-items: center;
  padding: 4px 8px 4px 7px;
  border-block-end: 2px solid var(--office-sel-accent);
  border-radius: var(--office-radius-xs);
  background: color-mix(in oklab, var(--office-sel-accent) 22%, transparent);
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 500;
  line-height: var(--office-leading-sm);
}

.office-sel__caret {
  display: inline-block;
  inline-size: 2px;
  block-size: 1.15em;
  margin-inline-start: 3px;
  border-radius: var(--office-radius-xs);
  background: var(--office-sel-accent);
}

.office-sel__chip {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 5px;
  padding: 2px 8px;
  border-radius: var(--office-radius-full);
  box-shadow: var(--office-shadow-card);
  font-size: var(--office-text-micro);
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  white-space: nowrap;
}

.office-sel__chip--bottom {
  margin-block-start: 5px;
  border: var(--office-hairline) solid color-mix(in oklab, var(--office-sel-accent) 36%, transparent);
  background: var(--office-panel-surface);
  color: var(--office-sel-accent);
}

.office-sel__chip--range {
  align-self: flex-end;
  margin-block-start: 6px;
  background: var(--office-sel-accent);
  color: var(--office-paper);
}

.office-sel__chip--dim {
  position: absolute;
  inset-inline-start: 50%;
  inset-block-end: -22px;
  background: var(--office-foreground);
  color: var(--office-background);
  transform: translateX(-50%);
}

.office-sel__range-frame {
  position: relative;
  inline-size: 100%;
  min-inline-size: 180px;
  block-size: 88px;
  border: 2px solid var(--office-sel-accent);
  border-radius: var(--office-radius-xs);
  background: color-mix(in oklab, var(--office-sel-accent) 11%, transparent);
}

.office-sel__range-anchor {
  position: absolute;
  inset-block-start: 0;
  inset-inline-start: 0;
  inline-size: 33.33%;
  block-size: 25%;
  border-inline-end: 1px dashed color-mix(in oklab, var(--office-sel-accent) 65%, transparent);
  border-block-end: 1px dashed color-mix(in oklab, var(--office-sel-accent) 65%, transparent);
  background: var(--office-paper);
  opacity: 0.35;
}

.office-sel__range-label {
  position: absolute;
  inset-block-start: -19px;
  inset-inline-start: -2px;
  padding: 1px 6px;
  border-start-start-radius: var(--office-radius-xs);
  border-start-end-radius: var(--office-radius-xs);
  background: var(--office-sel-accent);
  color: var(--office-paper);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-micro);
  font-weight: 700;
}

.office-sel__fill-handle {
  position: absolute;
  inset-inline-end: -5px;
  inset-block-end: -5px;
  inline-size: 9px;
  block-size: 9px;
  border: 1.5px solid var(--office-paper);
  border-radius: var(--office-radius-xs);
  background: var(--office-sel-accent);
  box-shadow: var(--office-shadow-card);
  cursor: crosshair;
}

/* Transparent content area so underlying slide/image/chart remains unobstructed */
.office-sel__obj-frame {
  position: relative;
  flex: 1 1 auto;
  inline-size: 100%;
  min-inline-size: 0;
  min-block-size: 0;
  border: 1.5px solid var(--office-sel-accent);
  border-radius: var(--office-radius-xs);
  background: transparent;
  pointer-events: none;
}

.office-selection-overlay--inline .office-sel__obj-frame {
  min-inline-size: 180px;
  min-block-size: 68px;
}

.office-selection-overlay--compact .office-sel__obj-frame {
  min-block-size: 36px;
}

.office-sel__reg-frame {
  position: relative;
  inline-size: 100%;
  min-inline-size: 180px;
  min-block-size: 68px;
  border: 2px dashed var(--office-sel-accent);
  border-radius: var(--office-radius-sm);
  background: color-mix(in oklab, var(--office-sel-accent) 10%, transparent);
}

.office-sel__rot-stem {
  position: absolute;
  inset-inline-start: 50%;
  inset-block-start: -16px;
  inline-size: 1.5px;
  block-size: 16px;
  margin-inline-start: -0.75px;
  background: var(--office-sel-accent);
}

.office-sel__rot-knob {
  position: absolute;
  inset-block-start: -5px;
  inset-inline-start: -4.5px;
  inline-size: 10px;
  block-size: 10px;
  border: 2px solid var(--office-sel-accent);
  border-radius: var(--office-radius-full);
  background: var(--office-paper);
  box-shadow: var(--office-shadow-card);
  cursor: grab;
  pointer-events: auto;
}

.office-sel__handle {
  position: absolute;
  inline-size: 8px;
  block-size: 8px;
  border: 1.75px solid var(--office-sel-accent);
  border-radius: var(--office-radius-xs);
  background: var(--office-paper);
  box-shadow: var(--office-shadow-card);
  pointer-events: auto;
}

.office-sel__handle--tl {
  inset-block-start: -4.5px;
  inset-inline-start: -4.5px;
  cursor: nwse-resize;
}

.office-sel__handle--tc {
  inset-block-start: -4.5px;
  inset-inline-start: calc(50% - 4px);
  cursor: ns-resize;
}

.office-sel__handle--tr {
  inset-block-start: -4.5px;
  inset-inline-end: -4.5px;
  cursor: nesw-resize;
}

.office-sel__handle--ml {
  inset-block-start: calc(50% - 4px);
  inset-inline-start: -4.5px;
  cursor: ew-resize;
}

.office-sel__handle--mr {
  inset-block-start: calc(50% - 4px);
  inset-inline-end: -4.5px;
  cursor: ew-resize;
}

.office-sel__handle--bl {
  inset-block-end: -4.5px;
  inset-inline-start: -4.5px;
  cursor: nesw-resize;
}

.office-sel__handle--bc {
  inset-block-end: -4.5px;
  inset-inline-start: calc(50% - 4px);
  cursor: ns-resize;
}

.office-sel__handle--br {
  inset-block-end: -4.5px;
  inset-inline-end: -4.5px;
  cursor: nwse-resize;
}

.office-sel__reg-tag {
  position: absolute;
  inset-block-start: -22px;
  inset-inline-start: -2px;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 2px 8px;
  border-radius: var(--office-radius-sm);
  background: var(--office-sel-accent);
  color: var(--office-paper);
  box-shadow: var(--office-shadow-card);
  font-size: var(--office-text-micro);
  font-weight: 600;
  white-space: nowrap;
}

.office-sel__btn:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
</style>

<script setup lang="ts">
import { computed } from "vue"
import { useOfficeUiMessages } from "../../i18n"
import OfficeIcon from "../OfficeIcon.vue"
import { officeClass } from "../ui/types"

export type OfficeNavPresentation = "docked" | "overlay"

export interface OfficeNavTab {
  id: string
  label: string
  icon: string
  badge?: number | string
}

export interface OfficeNavPaneProps {
  open?: boolean
  tabs?: OfficeNavTab[]
  activeTab?: string
  presentation?: OfficeNavPresentation
  title?: string
  closeLabel?: string
  width?: number | string
  /** Extra classes merged on the root aside element. */
  class?: string
}

const props = withDefaults(defineProps<OfficeNavPaneProps>(), {
  open: true,
  tabs: undefined,
  activeTab: "",
  presentation: "docked",
  title: undefined,
  closeLabel: undefined,
  width: 220,
  class: "",
})

const m = useOfficeUiMessages()
const resolvedTitle = computed(() => props.title ?? m.value.common.chrome.navigation)
const resolvedCloseLabel = computed(() => props.closeLabel ?? m.value.common.chrome.closeNavigation)

const emit = defineEmits<{
  "update:activeTab": [tabId: string]
  close: []
}>()

const hasTabs = computed(() => Boolean(props.tabs && props.tabs.length > 0))
const currentTab = computed(() => props.activeTab || props.tabs?.[0]?.id || "")

const resolvedStyle = computed(() => {
  const width = typeof props.width === "number" ? `${props.width}px` : props.width
  return width ? { "--office-nav-pane-width": width } : undefined
})

const classes = computed(() =>
  officeClass(
    "office-ui",
    "office-nav-pane",
    `office-nav-pane--${props.presentation}`,
    props.class,
  ),
)

const tabsClasses = computed(() => ({
  "office-nav-pane__tabs": true,
  "office-nav-pane__tabs--grid": (props.tabs?.length ?? 0) >= 4,
}))
</script>

<template>
  <template v-if="props.open">
    <div
      v-if="props.presentation === 'overlay'"
      class="office-nav-pane__scrim"
      aria-hidden="true"
      data-slot="nav-scrim"
      @click="emit('close')"
    />

    <aside
      :class="classes"
      :style="resolvedStyle"
      role="navigation"
      :aria-label="resolvedTitle"
      :data-presentation="props.presentation"
      data-slot="nav-pane"
      data-testid="office-nav-pane"
    >
      <div class="office-nav-pane__head" data-slot="nav-head">
        <div
          v-if="hasTabs"
          :class="tabsClasses"
          :data-tab-count="props.tabs?.length"
          role="tablist"
        >
          <button
            v-for="tab in props.tabs"
            :key="tab.id"
            type="button"
            role="tab"
            :aria-selected="tab.id === currentTab"
            class="office-nav-pane__tab"
            :class="{ 'office-nav-pane__tab--active': tab.id === currentTab }"
            :data-nav-tab="tab.id"
            @click="emit('update:activeTab', tab.id)"
          >
            <OfficeIcon :name="tab.icon" :size="13" />
            <span class="office-nav-pane__tab-label">{{ tab.label }}</span>
            <em v-if="tab.badge !== undefined" class="office-nav-pane__badge">{{ tab.badge }}</em>
          </button>
        </div>
        <span v-else class="office-nav-pane__title">{{ resolvedTitle }}</span>

        <button
          type="button"
          class="office-nav-pane__close"
          :title="resolvedCloseLabel"
          :aria-label="resolvedCloseLabel"
          data-testid="office-nav-close"
          @click="emit('close')"
        >
          <OfficeIcon name="x" :size="14" />
        </button>
      </div>

      <div v-if="$slots.header" class="office-nav-pane__subheader" data-slot="nav-header">
        <slot name="header" />
      </div>

      <div class="office-nav-pane__body" data-slot="nav-body">
        <slot />
      </div>

      <div v-if="$slots.footer" class="office-nav-pane__footer" data-slot="nav-footer">
        <slot name="footer" />
      </div>
    </aside>
  </template>
</template>

<style>
.office-nav-pane,
.office-nav-pane * {
  box-sizing: border-box;
}

.office-nav-pane__scrim {
  position: absolute;
  inset: 0;
  z-index: 38;
  background: color-mix(in oklab, var(--office-foreground) 24%, transparent);
  backdrop-filter: blur(1px);
}

.office-nav-pane {
  --office-nav-pane-width: 220px;

  z-index: 40;
  display: flex;
  flex-direction: column;
  min-block-size: 0;
  overflow: hidden;
  background: var(--office-panel-bg);
  color: var(--office-foreground);
}

.office-nav-pane--docked {
  flex: 0 0 var(--office-nav-pane-width);
  inline-size: var(--office-nav-pane-width);
  border-inline-end: var(--office-hairline) solid var(--office-border);
}

.office-nav-pane--overlay {
  position: absolute;
  inset-block: 0;
  inset-inline-start: 0;
  inline-size: min(var(--office-nav-pane-width), 86%);
  border-inline-end: var(--office-hairline) solid var(--office-border);
  box-shadow: var(--office-shadow-pop);
}

.office-nav-pane__head {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 6px;
  padding: 8px 8px 8px 10px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-panel-surface);
}

.office-nav-pane__title {
  flex: 1 1 auto;
  min-inline-size: 0;
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-nav-pane__tabs {
  display: flex;
  flex: 1 1 auto;
  gap: 2px;
  min-inline-size: 0;
  padding: 2px;
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
}

.office-nav-pane__tabs--grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
}

.office-nav-pane__tab {
  display: inline-flex;
  flex: 1 1 0;
  align-items: center;
  justify-content: center;
  gap: 3px;
  min-inline-size: 0;
  block-size: 28px;
  padding-inline: 4px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
  transition:
    color var(--office-transition-fast),
    background-color var(--office-transition-fast);
}

.office-nav-pane__tabs--grid .office-nav-pane__tab:last-child:nth-child(odd) {
  grid-column: 1 / -1;
}

.office-nav-pane__tab svg,
.office-nav-pane__badge {
  flex: 0 0 auto;
}

.office-nav-pane__tab-label {
  min-inline-size: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-nav-pane__tab:hover {
  color: var(--office-foreground);
}

.office-nav-pane__tab--active {
  background: var(--office-panel-surface);
  color: var(--office-app-accent);
  font-weight: 600;
  box-shadow: var(--office-shadow-card);
}

.office-nav-pane__badge {
  padding: 2px 5px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-style: normal;
  font-weight: 700;
  line-height: 1;
}

.office-nav-pane__close {
  display: inline-flex;
  flex: 0 0 28px;
  align-items: center;
  justify-content: center;
  inline-size: 28px;
  block-size: 28px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.office-nav-pane__close:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.office-nav-pane__subheader {
  flex: 0 0 auto;
  padding: 8px 10px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-panel-surface);
}

.office-nav-pane__body {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  gap: 6px;
  min-block-size: 0;
  padding: 8px;
  overflow-x: hidden;
  overflow-y: auto;
}

.office-nav-pane__body > * {
  flex-shrink: 0;
}

.office-nav-pane__footer {
  flex: 0 0 auto;
  padding: 6px 10px;
  border-block-start: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-panel-surface);
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
}

.office-nav-pane__tab:focus-visible,
.office-nav-pane__close:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
</style>

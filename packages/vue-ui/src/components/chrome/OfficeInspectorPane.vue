<script setup lang="ts">
import { computed } from "vue"
import { useOfficeUiMessages } from "../../i18n"
import OfficeIcon from "../OfficeIcon.vue"
import { officeClass } from "../ui/types"

export type OfficeInspectorPresentation = "docked" | "overlay-right" | "bottom-sheet"

export interface OfficeInspectorTab {
  id: string
  label: string
  icon: string
  badge?: number | string
}

export interface OfficeInspectorPaneProps {
  tabs: OfficeInspectorTab[]
  activeTab: string
  presentation?: OfficeInspectorPresentation
  title?: string
  scopeLabel?: string
  closeLabel?: string
  /** Extra classes merged on the root aside element. */
  class?: string
}

const props = withDefaults(defineProps<OfficeInspectorPaneProps>(), {
  presentation: "docked",
  title: undefined,
  scopeLabel: "",
  closeLabel: undefined,
  class: "",
})

const m = useOfficeUiMessages()
const resolvedTitle = computed(() => props.title ?? m.value.common.chrome.inspector)
const resolvedCloseLabel = computed(() => props.closeLabel ?? m.value.common.chrome.closeInspector)

const emit = defineEmits<{
  "update:activeTab": [tabId: string]
  close: []
}>()

const classes = computed(() =>
  officeClass(
    "office-ui",
    "office-inspector-pane",
    `office-inspector-pane--${props.presentation}`,
    props.class,
  ),
)

const tabsClasses = computed(() => ({
  "office-inspector-pane__tabs": true,
  "office-inspector-pane__tabs--grid": props.tabs.length >= 3,
}))
</script>

<template>
  <div
    v-if="props.presentation !== 'docked'"
    class="office-inspector-pane__scrim"
    aria-hidden="true"
    data-slot="inspector-scrim"
    @click="emit('close')"
  />

  <aside
    :class="classes"
    role="complementary"
    :aria-label="resolvedTitle"
    :data-presentation="props.presentation"
    data-slot="inspector-pane"
    data-testid="office-inspector-pane"
  >
    <div
      v-if="props.presentation === 'bottom-sheet'"
      class="office-inspector-pane__grab-wrap"
      aria-hidden="true"
    >
      <span class="office-inspector-pane__grab" />
    </div>

    <div class="office-inspector-pane__head" data-slot="inspector-head">
      <div
        :class="tabsClasses"
        :data-tab-count="props.tabs.length"
        role="tablist"
      >
        <button
          v-for="tab in props.tabs"
          :key="tab.id"
          type="button"
          role="tab"
          :aria-selected="tab.id === props.activeTab"
          class="office-inspector-pane__tab"
          :class="{ 'office-inspector-pane__tab--active': tab.id === props.activeTab }"
          :data-inspector-tab="tab.id"
          @click="emit('update:activeTab', tab.id)"
        >
          <OfficeIcon :name="tab.icon" :size="13" />
          <span class="office-inspector-pane__tab-label">{{ tab.label }}</span>
          <em v-if="tab.badge !== undefined" class="office-inspector-pane__badge">{{ tab.badge }}</em>
        </button>
      </div>
      <button
        type="button"
        class="office-inspector-pane__close"
        :title="resolvedCloseLabel"
        :aria-label="resolvedCloseLabel"
        data-testid="office-inspector-close"
        @click="emit('close')"
      >
        <OfficeIcon name="x" :size="14" />
      </button>
    </div>

    <div v-if="props.scopeLabel" class="office-inspector-pane__scope" data-slot="inspector-scope">
      <OfficeIcon name="layers" :size="12" color="var(--office-app-accent)" />
      <span>{{ props.scopeLabel }}</span>
    </div>

    <div class="office-inspector-pane__body" data-slot="inspector-body">
      <slot />
    </div>
  </aside>
</template>

<style>
.office-inspector-pane,
.office-inspector-pane * {
  box-sizing: border-box;
}

.office-inspector-pane__scrim {
  position: absolute;
  inset: 0;
  z-index: 38;
  background: color-mix(in oklab, var(--office-foreground) 24%, transparent);
  backdrop-filter: blur(1px);
}

.office-inspector-pane {
  z-index: 40;
  display: flex;
  flex-direction: column;
  min-block-size: 0;
  overflow: hidden;
  background: var(--office-panel-bg);
  color: var(--office-foreground);
}

.office-inspector-pane--docked {
  flex: 0 0 276px;
  inline-size: 276px;
  border-inline-start: var(--office-hairline) solid var(--office-border);
}

.office-inspector-pane--overlay-right {
  position: absolute;
  inset-block: 0;
  inset-inline-end: 0;
  inline-size: min(300px, 86%);
  border-inline-start: var(--office-hairline) solid var(--office-border);
  box-shadow: var(--office-shadow-pop);
}

.office-inspector-pane--bottom-sheet {
  position: absolute;
  inset-inline: 0;
  inset-block-end: 0;
  max-block-size: 62%;
  border-block-start: var(--office-hairline) solid var(--office-border);
  border-start-start-radius: var(--office-radius-2xl);
  border-start-end-radius: var(--office-radius-2xl);
  box-shadow: var(--office-shadow-pop);
}

.office-inspector-pane__grab-wrap {
  display: flex;
  flex: 0 0 auto;
  justify-content: center;
  padding: 7px 0 2px;
}

.office-inspector-pane__grab {
  inline-size: 36px;
  block-size: 4px;
  border-radius: var(--office-radius-full);
  background: var(--office-border-strong);
}

.office-inspector-pane__head {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 6px;
  padding: 8px 8px 8px 10px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-panel-surface);
}

.office-inspector-pane__tabs {
  display: flex;
  flex: 1 1 auto;
  gap: 3px;
  min-inline-size: 0;
  padding: 2px;
  border-radius: var(--office-radius-md);
  background: var(--office-field-bg);
}

.office-inspector-pane__tabs--grid {
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
}

.office-inspector-pane__tab {
  display: inline-flex;
  flex: 1 1 0;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-inline-size: 0;
  block-size: 28px;
  padding-inline: 6px;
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

.office-inspector-pane__tabs--grid .office-inspector-pane__tab:last-child:nth-child(odd) {
  grid-column: 1 / -1;
}

.office-inspector-pane__tab svg,
.office-inspector-pane__badge {
  flex: 0 0 auto;
}

.office-inspector-pane__tab-label {
  min-inline-size: 0;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-inspector-pane__tab:hover {
  color: var(--office-foreground);
}

.office-inspector-pane__tab--active {
  background: var(--office-panel-surface);
  color: var(--office-app-accent);
  font-weight: 600;
  box-shadow: var(--office-shadow-card);
}

.office-inspector-pane__badge {
  padding: 2px 5px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-style: normal;
  font-weight: 700;
  line-height: 1;
}

.office-inspector-pane__close {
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

.office-inspector-pane__close:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.office-inspector-pane__scope {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 6px;
  padding: 6px 12px;
  overflow: hidden;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-app-accent-soft);
  color: var(--office-foreground);
  font-size: var(--office-text-2xs);
  font-weight: 500;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-inspector-pane__body {
  display: flex;
  flex: 1 1 auto;
  flex-direction: column;
  gap: 10px;
  min-block-size: 0;
  padding: 10px;
  overflow-x: hidden;
  overflow-y: auto;
}

.office-inspector-pane__body > * {
  flex-shrink: 0;
}

.office-inspector-pane__tab:focus-visible,
.office-inspector-pane__close:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
</style>

<script setup lang="ts">
import KubaiIcon from "./KubaiIcon.vue"

export type InspectorPresentation = "docked" | "overlay-right" | "bottom-sheet"

export interface InspectorTabDef {
  id: string
  label: string
  icon: string
  badge?: number | string
}

const props = withDefaults(defineProps<{
  tabs: InspectorTabDef[]
  activeTab: string
  presentation?: InspectorPresentation
  title?: string
  scopeLabel?: string
}>(), {
  presentation: "docked",
})

const emit = defineEmits<{
  (e: "update:activeTab", tabId: string): void
  (e: "close"): void
}>()
</script>

<template>
  <template v-if="presentation !== 'docked'">
    <div
      class="rf-insp-scrim"
      aria-hidden="true"
      @click="emit('close')"
    />
  </template>

  <aside
    class="rf-insp"
    :class="`rf-insp--${presentation}`"
    role="complementary"
    :aria-label="title || '属性检查器'"
    data-testid="refine-inspector-pane"
  >
    <!-- Grab handle for mobile bottom sheet -->
    <div v-if="presentation === 'bottom-sheet'" class="rf-insp__grab-wrap" aria-hidden="true">
      <span class="rf-insp__grab" />
    </div>

    <!-- Segmented Tabs Header -->
    <div class="rf-insp__head">
      <div class="rf-insp__tabs" role="tablist">
        <button
          v-for="tab in tabs"
          :key="tab.id"
          type="button"
          role="tab"
          :aria-selected="tab.id === activeTab"
          class="rf-insp__tab"
          :class="{ 'rf-insp__tab--active': tab.id === activeTab }"
          @click="emit('update:activeTab', tab.id)"
        >
          <KubaiIcon :name="tab.icon" :size="13" />
          <span>{{ tab.label }}</span>
          <em v-if="tab.badge !== undefined" class="rf-insp__badge">{{ tab.badge }}</em>
        </button>
      </div>
      <button
        type="button"
        class="rf-insp__close"
        title="收起面板"
        aria-label="收起属性面板"
        @click="emit('close')"
      >
        <KubaiIcon name="x" :size="14" />
      </button>
    </div>

    <!-- Scope Context Strip -->
    <div v-if="scopeLabel" class="rf-insp__scope">
      <KubaiIcon name="layers" :size="12" color="var(--rf-accent)" />
      <span>{{ scopeLabel }}</span>
    </div>

    <!-- Pure Office Content Slot -->
    <div class="rf-insp__body rf-scroll-thin">
      <slot />
    </div>
  </aside>
</template>

<style scoped>
.rf-insp-scrim {
  position: absolute;
  inset: 0;
  z-index: 38;
  background: rgb(0 0 0 / 28%);
  backdrop-filter: blur(1px);
}

.rf-insp {
  display: flex;
  flex-direction: column;
  min-height: 0;
  background: var(--rf-panel-bg);
  color: var(--rf-text);
  overflow: hidden;
  z-index: 40;
}

.rf-insp--docked {
  width: 268px;
  flex: 0 0 268px;
  border-left: var(--rf-hairline) solid var(--rf-border);
}

.rf-insp--overlay-right {
  position: absolute;
  top: 0;
  right: 0;
  bottom: 0;
  width: min(300px, 86%);
  border-left: var(--rf-hairline) solid var(--rf-border);
  box-shadow: var(--rf-shadow-pop);
}

.rf-insp--bottom-sheet {
  position: absolute;
  left: 0;
  right: 0;
  bottom: 0;
  max-height: 62%;
  border-top: var(--rf-hairline) solid var(--rf-border);
  border-radius: 16px 16px 0 0;
  box-shadow: 0 -10px 30px rgb(0 0 0 / 20%);
}

.rf-insp__grab-wrap {
  display: flex;
  justify-content: center;
  padding: 7px 0 2px;
  flex: 0 0 auto;
}
.rf-insp__grab {
  width: 36px;
  height: 4px;
  border-radius: 999px;
  background: var(--rf-border-strong);
}

.rf-insp__head {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 8px 8px 8px 10px;
  border-bottom: var(--rf-hairline) solid var(--rf-border-subtle);
  background: var(--rf-panel-surface);
}
.rf-insp__tabs {
  flex: 1 1 auto;
  min-width: 0;
  display: flex;
  gap: 3px;
  padding: 2px;
  border-radius: var(--rf-radius-md);
  background: var(--rf-field-bg);
}
.rf-insp__tab {
  flex: 1 1 0;
  min-width: 0;
  height: 28px;
  padding: 0 7px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--rf-text-secondary);
  font-size: 11.5px;
  font-weight: 500;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  white-space: nowrap;
  cursor: pointer;
  transition: all var(--rf-transition);
}
.rf-insp__tab:hover {
  color: var(--rf-text);
}
.rf-insp__tab--active {
  background: var(--rf-panel-surface);
  color: var(--rf-accent);
  font-weight: 600;
  box-shadow: 0 1px 3px rgb(0 0 0 / 10%);
}
.rf-insp__badge {
  font-style: normal;
  font-size: 9.5px;
  font-weight: 700;
  line-height: 1;
  padding: 2px 5px;
  border-radius: 999px;
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
}
.rf-insp__close {
  flex: 0 0 28px;
  width: 28px;
  height: 28px;
  border: 0;
  border-radius: 6px;
  background: transparent;
  color: var(--rf-icon-ink);
  display: inline-flex;
  align-items: center;
  justify-content: center;
  cursor: pointer;
}
.rf-insp__close:hover {
  background: var(--rf-chrome-card-hover);
  color: var(--rf-text);
}
.rf-insp__scope {
  flex: 0 0 auto;
  display: flex;
  align-items: center;
  gap: 6px;
  padding: 6px 12px;
  border-bottom: var(--rf-hairline) solid var(--rf-border-subtle);
  background: var(--rf-accent-soft);
  color: var(--rf-text);
  font-size: 11px;
  font-weight: 500;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.rf-insp__body {
  flex: 1 1 auto;
  min-height: 0;
  overflow-y: auto;
  overflow-x: hidden;
  padding: 10px;
  display: flex;
  flex-direction: column;
  gap: 10px;
}
.rf-insp__body > * {
  flex-shrink: 0;
}

@container rf-app (max-width: 640px) {
  .rf-insp__tab {
    height: 32px;
    font-size: 12px;
  }
  .rf-insp__close {
    width: 34px;
    height: 34px;
    flex-basis: 34px;
  }
}
</style>

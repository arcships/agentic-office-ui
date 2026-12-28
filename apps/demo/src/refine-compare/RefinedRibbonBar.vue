<script setup lang="ts">
import { computed, ref } from "vue"
import KubaiIcon from "./KubaiIcon.vue"

export interface RibbonItem {
  id: string
  label: string
  icon: string
  shortcut?: string
  desc?: string
  active?: boolean
  size?: "sm" | "lg"
  hasCaret?: boolean
}

export interface RibbonGroupDef {
  id: string
  label?: string
  items?: RibbonItem[]
  rows?: [RibbonItem[], RibbonItem[]]
}

export interface RibbonTabDef {
  id: string
  label: string
  groups: RibbonGroupDef[]
}

const props = withDefaults(defineProps<{
  tabs: RibbonTabDef[]
  activeTab: string
  fileName: string
  appBadge: string
  navOpen?: boolean
  inspectorOpen?: boolean
  collapsed?: boolean
  isMobile?: boolean
  quickActions?: RibbonItem[]
}>(), {
  navOpen: false,
  inspectorOpen: false,
  collapsed: false,
  isMobile: false,
})

const emit = defineEmits<{
  (e: "update:activeTab", id: string): void
  (e: "update:collapsed", value: boolean): void
  (e: "toggle-nav"): void
  (e: "toggle-inspector"): void
  (e: "command", id: string): void
}>()

const hoveredItem = ref<RibbonItem | null>(null)

const currentTabDef = computed(() =>
  props.tabs.find((t) => t.id === props.activeTab) ?? props.tabs[0],
)

// Flatten active tab's items for the mobile horizontally scrollable quick strip
const mobileStripItems = computed<RibbonItem[]>(() => {
  if (props.quickActions && props.quickActions.length > 0) return props.quickActions
  const out: RibbonItem[] = []
  const tab = currentTabDef.value
  if (!tab) return out
  for (const g of tab.groups) {
    if (g.items) {
      for (const it of g.items) out.push(it)
    }
    if (g.rows) {
      for (const row of g.rows) {
        for (const it of row) out.push(it)
      }
    }
  }
  return out
})
</script>

<template>
  <header
    class="rf-ribbon"
    :class="{
      'rf-ribbon--collapsed': collapsed,
      'rf-ribbon--mobile': isMobile,
    }"
  >
    <!-- ===== MOBILE ADAPTIVE HEADER (44px app bar + 40px quick format strip) ===== -->
    <template v-if="isMobile">
      <div class="rf-mob-bar">
        <button
          type="button"
          class="rf-mob-btn"
          :class="{ 'rf-mob-btn--active': navOpen }"
          aria-label="打开导航抽屉"
          title="导航"
          @click="emit('toggle-nav')"
        >
          <KubaiIcon name="panel-left-open" :size="17" />
        </button>

        <div class="rf-mob-title">
          <span class="rf-app-badge">{{ appBadge }}</span>
          <span class="rf-mob-file" :title="fileName">{{ fileName }}</span>
        </div>

        <div class="rf-mob-actions">
          <button type="button" class="rf-mob-btn" aria-label="撤销" title="撤销" @click="emit('command', 'undo')">
            <KubaiIcon name="undo-2" :size="16" />
          </button>
          <button type="button" class="rf-mob-btn" aria-label="重做" title="重做" @click="emit('command', 'redo')">
            <KubaiIcon name="redo-2" :size="16" />
          </button>
          <button
            type="button"
            class="rf-mob-btn rf-mob-btn--label"
            :class="{ 'rf-mob-btn--active': inspectorOpen }"
            aria-label="属性面板"
            title="属性"
            @click="emit('toggle-inspector')"
          >
            <KubaiIcon name="sliders" :size="15" />
            <span>属性</span>
          </button>
        </div>
      </div>

      <!-- Mobile swipeable tab + quick format strip -->
      <div class="rf-mob-strip rf-scroll-thin" role="toolbar" aria-label="快捷工具栏">
        <button
          v-for="item in mobileStripItems"
          :key="item.id"
          type="button"
          class="rf-mob-pill"
          :class="{ 'rf-mob-pill--active': item.active }"
          @click="emit('command', item.id)"
        >
          <KubaiIcon :name="item.icon" :size="14" :color="item.active ? 'var(--rf-accent)' : undefined" />
          <span>{{ item.label }}</span>
        </button>
      </div>
    </template>

    <!-- ===== DESKTOP / TABLET RIBBON ===== -->
    <template v-else>
      <!-- Row 1: Pure Office Quick Access + Tabs + File Pill -->
      <div class="rf-ribbon__top" @dblclick="emit('update:collapsed', !collapsed)">
        <div class="rf-ribbon__qa">
          <button
            type="button"
            class="rf-qa-labeled"
            :class="{ 'rf-qa-labeled--active': navOpen }"
            title="显示 / 隐藏左侧导航"
            @click="emit('toggle-nav')"
          >
            <KubaiIcon :name="navOpen ? 'panel-left-close' : 'panel-left-open'" :size="14" />
            <span>导航</span>
          </button>
          <span class="rf-qa-sep" />
          <button type="button" class="rf-qa-btn" title="保存 (Ctrl+S)" aria-label="保存" @click="emit('command', 'save')">
            <KubaiIcon name="save" :size="14" />
          </button>
          <button type="button" class="rf-qa-btn" title="撤销 (Ctrl+Z)" aria-label="撤销" @click="emit('command', 'undo')">
            <KubaiIcon name="undo-2" :size="14" />
          </button>
          <button type="button" class="rf-qa-btn" title="重做 (Ctrl+Y)" aria-label="重做" @click="emit('command', 'redo')">
            <KubaiIcon name="redo-2" :size="14" />
          </button>
        </div>

        <nav class="rf-ribbon__tabs" aria-label="功能区标签">
          <button
            v-for="tab in tabs"
            :key="tab.id"
            type="button"
            class="rf-ribbon__tab"
            :class="{ 'rf-ribbon__tab--active': tab.id === activeTab && !collapsed }"
            @click="emit('update:activeTab', tab.id); if (collapsed) emit('update:collapsed', false)"
          >
            {{ tab.label }}
          </button>
        </nav>

        <div class="rf-ribbon__meta">
          <span class="rf-app-badge">{{ appBadge }}</span>
          <span class="rf-file-name" :title="fileName">{{ fileName }}</span>
          <button
            type="button"
            class="rf-qa-labeled"
            :class="{ 'rf-qa-labeled--active': inspectorOpen }"
            title="显示 / 隐藏右侧属性检查器"
            @click="emit('toggle-inspector')"
          >
            <KubaiIcon name="sliders" :size="13.5" />
            <span>属性</span>
          </button>
          <button
            type="button"
            class="rf-qa-btn"
            :title="collapsed ? '展开功能区' : '折叠功能区（或双击标签）'"
            :aria-label="collapsed ? '展开功能区' : '折叠功能区'"
            @click="emit('update:collapsed', !collapsed)"
          >
            <KubaiIcon :name="collapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
          </button>
        </div>
      </div>

      <!-- Row 2: Raised rounded command card with strict 48px vertical rhythm -->
      <div v-if="!collapsed" class="rf-ribbon__body">
        <div class="rf-ribbon__card rf-scroll-thin">
          <template v-if="currentTabDef">
            <template
              v-for="(group, gi) in currentTabDef.groups"
              :key="group.id"
            >
              <span v-if="gi > 0" class="rf-ribbon__divider" aria-hidden="true" />
              <div class="rf-ribbon__group">
                <!-- Strict 48px slot: either large vertical buttons OR single CSS Grid 2×22px rows -->
                <div class="rf-ribbon__items">
                  <!-- Optional large leading buttons -->
                  <template v-if="group.items && group.items.length > 0">
                    <button
                      v-for="item in group.items"
                      :key="item.id"
                      type="button"
                      class="rf-rb-btn"
                      :class="[
                        item.size === 'sm' ? 'rf-rb-btn--sm' : 'rf-rb-btn--lg',
                        { 'rf-rb-btn--active': item.active },
                      ]"
                      :title="item.label"
                      @mouseenter="hoveredItem = item"
                      @mouseleave="hoveredItem = null"
                      @focus="hoveredItem = item"
                      @blur="hoveredItem = null"
                      @click="emit('command', item.id)"
                    >
                      <KubaiIcon
                        :name="item.icon"
                        :size="item.size === 'sm' ? 14 : 18"
                        :color="item.active ? 'var(--rf-accent)' : undefined"
                      />
                      <span class="rf-rb-btn__label-row">
                        <span class="rf-rb-btn__label">{{ item.label }}</span>
                        <KubaiIcon v-if="item.hasCaret" name="chevron-down" :size="10" class="rf-rb-btn__caret" />
                      </span>
                    </button>
                  </template>

                  <!-- Single CSS Grid 2×22px rows (4px row/col gap = EXACT 48px height, deltaX === 0px!) -->
                  <div
                    v-if="group.rows"
                    class="rf-ribbon__rows"
                    :style="{ gridTemplateColumns: `repeat(${Math.max(group.rows[0].length, group.rows[1].length)}, auto)` }"
                  >
                    <template v-for="(row, ri) in group.rows" :key="ri">
                      <button
                        v-for="(item, ci) in row"
                        :key="item.id"
                        type="button"
                        class="rf-rb-btn rf-rb-btn--row"
                        :class="{ 'rf-rb-btn--active': item.active }"
                        :style="{ gridRow: ri + 1, gridColumn: ci + 1 }"
                        :data-row-index="ri"
                        :data-col-index="ci"
                        :title="item.label"
                        @mouseenter="hoveredItem = item"
                        @mouseleave="hoveredItem = null"
                        @focus="hoveredItem = item"
                        @blur="hoveredItem = null"
                        @click="emit('command', item.id)"
                      >
                        <KubaiIcon
                          :name="item.icon"
                          :size="13.5"
                          :color="item.active ? 'var(--rf-accent)' : undefined"
                        />
                        <span class="rf-rb-btn__label">{{ item.label }}</span>
                        <KubaiIcon v-if="item.hasCaret" name="chevron-down" :size="10" class="rf-rb-btn__caret" />
                      </button>
                    </template>
                  </div>
                </div>

                <span v-if="group.label" class="rf-ribbon__group-label">{{ group.label }}</span>
              </div>
            </template>
          </template>
        </div>

        <!-- Rich Screentip hover tooltip -->
        <div v-if="hoveredItem && (hoveredItem.desc || hoveredItem.shortcut)" class="rf-screentip" role="tooltip">
          <span class="rf-screentip__title">{{ hoveredItem.label }}</span>
          <kbd v-if="hoveredItem.shortcut" class="rf-screentip__kbd">{{ hoveredItem.shortcut }}</kbd>
          <span v-if="hoveredItem.desc" class="rf-screentip__desc">{{ hoveredItem.desc }}</span>
        </div>
      </div>
    </template>
  </header>
</template>

<style scoped>
.rf-ribbon {
  flex: 0 0 auto;
  background: var(--rf-chrome-bg);
  border-bottom: var(--rf-hairline) solid var(--rf-chrome-rule);
  display: flex;
  flex-direction: column;
  position: relative;
  z-index: 20;
  user-select: none;
}

/* ===== MOBILE BAR ===== */
.rf-mob-bar {
  display: flex;
  align-items: center;
  gap: 6px;
  height: 44px;
  padding: 0 8px;
  background: var(--rf-chrome-card);
  border-bottom: var(--rf-hairline) solid var(--rf-border-subtle);
}
.rf-mob-title {
  flex: 1 1 auto;
  min-width: 0;
  display: flex;
  align-items: center;
  gap: 6px;
}
.rf-mob-file {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 12.5px;
  font-weight: 600;
  color: var(--rf-text);
}
.rf-mob-actions {
  display: flex;
  align-items: center;
  gap: 2px;
  flex: 0 0 auto;
}
.rf-mob-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-width: 34px;
  height: 34px;
  padding: 0 7px;
  border: 0;
  border-radius: 8px;
  background: transparent;
  color: var(--rf-icon-ink);
  font-size: 11.5px;
  font-weight: 600;
  cursor: pointer;
}
.rf-mob-btn:hover {
  background: var(--rf-chrome-card-hover);
  color: var(--rf-text);
}
.rf-mob-btn--active {
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
}
.rf-mob-btn--label {
  padding: 0 9px;
}
.rf-mob-strip {
  display: flex;
  align-items: center;
  gap: 5px;
  height: 40px;
  padding: 0 8px;
  background: var(--rf-chrome-bg);
  overflow-x: auto;
  overflow-y: hidden;
  scrollbar-width: none;
  -webkit-overflow-scrolling: touch;
}
.rf-mob-strip::-webkit-scrollbar { display: none; }
.rf-mob-pill {
  flex: 0 0 auto;
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 28px;
  padding: 0 10px;
  border: var(--rf-hairline) solid var(--rf-border);
  border-radius: 999px;
  background: var(--rf-chrome-card);
  color: var(--rf-text);
  font-size: 11.5px;
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
}
.rf-mob-pill--active {
  border-color: var(--rf-accent);
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
  font-weight: 600;
}

/* ===== DESKTOP / TABLET RIBBON ===== */
.rf-ribbon__top {
  display: flex;
  align-items: center;
  gap: 10px;
  height: 36px;
  padding: 0 10px;
}
.rf-ribbon__qa {
  display: flex;
  align-items: center;
  gap: 3px;
  flex: 0 0 auto;
}
.rf-qa-labeled {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 24px;
  padding: 0 8px;
  border: var(--rf-hairline) solid var(--rf-border);
  border-radius: var(--rf-radius-sm);
  background: var(--rf-chrome-card);
  color: var(--rf-text-secondary);
  font-size: 11.5px;
  font-weight: 500;
  white-space: nowrap;
  cursor: pointer;
  transition: all var(--rf-transition);
}
.rf-qa-labeled:hover {
  color: var(--rf-text);
  border-color: var(--rf-border-strong);
}
.rf-qa-labeled--active {
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
  border-color: color-mix(in srgb, var(--rf-accent) 36%, transparent);
  font-weight: 600;
}
.rf-qa-sep {
  width: var(--rf-hairline);
  height: 14px;
  background: var(--rf-chrome-divider);
  margin: 0 3px;
}
.rf-qa-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 26px;
  height: 24px;
  border: 0;
  border-radius: var(--rf-radius-sm);
  background: transparent;
  color: var(--rf-icon-ink);
  cursor: pointer;
  transition: background var(--rf-transition), color var(--rf-transition);
}
.rf-qa-btn:hover {
  background: var(--rf-chrome-card-hover);
  color: var(--rf-text);
}
.rf-ribbon__tabs {
  display: flex;
  align-items: center;
  gap: 2px;
  overflow-x: auto;
  scrollbar-width: none;
  flex: 1 1 auto;
  min-width: 0;
}
.rf-ribbon__tabs::-webkit-scrollbar { display: none; }
.rf-ribbon__tab {
  position: relative;
  height: 28px;
  padding: 0 11px;
  border: 0;
  border-radius: var(--rf-radius-sm);
  background: transparent;
  color: var(--rf-text-secondary);
  font-size: 12.5px;
  font-weight: 500;
  cursor: pointer;
  white-space: nowrap;
  transition: color var(--rf-transition), background var(--rf-transition);
}
.rf-ribbon__tab:hover {
  color: var(--rf-text);
  background: var(--rf-chrome-card-hover);
}
.rf-ribbon__tab--active {
  color: var(--rf-accent);
  font-weight: 600;
}
.rf-ribbon__tab--active::after {
  content: "";
  position: absolute;
  left: 10px;
  right: 10px;
  bottom: 1px;
  height: 2px;
  border-radius: 2px;
  background: var(--rf-accent);
}
.rf-ribbon__meta {
  display: flex;
  align-items: center;
  gap: 6px;
  flex: 0 0 auto;
  min-width: 0;
}
.rf-app-badge {
  padding: 2px 6px;
  border-radius: 5px;
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
  font-size: 10px;
  font-weight: 700;
  letter-spacing: 0.04em;
  flex: 0 0 auto;
}
.rf-file-name {
  max-width: 148px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  font-size: 12px;
  color: var(--rf-text-secondary);
}
.rf-ribbon__body {
  padding: 2px 10px 8px;
  position: relative;
}
.rf-ribbon__card {
  display: flex;
  align-items: stretch;
  justify-content: flex-start;
  gap: 0;
  min-height: 79px;
  padding: 7px 8px 6px;
  background: var(--rf-chrome-card);
  border-radius: var(--rf-radius-lg);
  box-shadow: var(--rf-shadow-card);
  overflow-x: auto;
  overflow-y: hidden;
}
.rf-ribbon__group {
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: space-between;
  padding: 0 12px;
  flex: 1 0 auto;
}
.rf-ribbon__divider {
  flex: 0 0 var(--rf-hairline);
  width: var(--rf-hairline);
  align-self: stretch;
  margin: 4px 0;
  background: var(--rf-chrome-divider);
}
/* Strict 48px vertical rhythm */
.rf-ribbon__items {
  display: flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  height: 48px;
  flex: 0 0 48px;
}
.rf-ribbon__rows {
  display: grid;
  grid-template-rows: 22px 22px;
  column-gap: 4px;
  row-gap: 4px;
  height: 48px;
  align-items: center;
  justify-items: stretch;
}
.rf-ribbon__group-label {
  height: 14px;
  line-height: 14px;
  font-size: 9.5px;
  color: var(--rf-text-muted);
  text-align: center;
  margin-top: 4px;
  padding-top: 0;
  white-space: nowrap;
}
.rf-rb-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: var(--rf-hairline) solid transparent;
  border-radius: var(--rf-radius-sm);
  background: transparent;
  color: var(--rf-text);
  cursor: pointer;
  white-space: nowrap;
  transition: background var(--rf-transition), border-color var(--rf-transition), color var(--rf-transition);
}
.rf-rb-btn--lg {
  flex-direction: column;
  justify-content: center;
  height: 48px;
  min-width: 50px;
  padding: 4px 8px;
  gap: 4px;
  font-size: 11px;
  font-weight: 500;
}
.rf-rb-btn--sm {
  height: 28px;
  padding: 0 7px;
  gap: 4px;
  font-size: 11px;
  font-weight: 500;
}
.rf-rb-btn--row {
  width: 100%;
  justify-content: flex-start;
  height: 22px;
  padding: 0 7px;
  gap: 4px;
  font-size: 11px;
  font-weight: 500;
}
.rf-rb-btn:hover {
  background: var(--rf-chrome-card-hover);
}
.rf-rb-btn--active {
  background: var(--rf-accent-soft);
  color: var(--rf-accent);
  border-color: color-mix(in srgb, var(--rf-accent) 28%, transparent);
}
.rf-rb-btn__label-row {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  line-height: 1;
}
.rf-rb-btn__label {
  line-height: 1;
}
.rf-rb-btn__caret {
  color: var(--rf-caret-ink);
  opacity: 0.72;
}
.rf-screentip {
  position: absolute;
  left: 16px;
  top: calc(100% + 4px);
  z-index: 35;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 5px 10px;
  background: var(--rf-panel-surface);
  border-radius: var(--rf-radius-md);
  box-shadow: var(--rf-shadow-pop);
  font-size: 11.5px;
  pointer-events: none;
}
.rf-screentip__title { font-weight: 600; color: var(--rf-text); }
.rf-screentip__kbd {
  padding: 1px 5px;
  border-radius: 4px;
  background: var(--rf-field-bg);
  border: var(--rf-hairline) solid var(--rf-border);
  font-family: var(--rf-font-mono);
  font-size: 10px;
  color: var(--rf-text-secondary);
}
.rf-screentip__desc { color: var(--rf-text-secondary); }

@container rf-app (max-width: 960px) {
  .rf-file-name { display: none; }
}
@container rf-app (max-width: 720px) {
  .rf-qa-sep,
  .rf-ribbon__tab { padding: 0 8px; font-size: 12px; }
}
</style>

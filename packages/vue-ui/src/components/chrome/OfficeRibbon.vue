<script setup lang="ts">
import { computed, ref } from "vue"
import { useOfficeUiMessages } from "../../i18n"
import OfficeIcon from "../OfficeIcon.vue"
import { officeClass } from "../ui/types"

export type OfficeRibbonVariant = "ribbon" | "viewer"

export interface OfficeRibbonItem {
  id: string
  label: string
  icon: string
  shortcut?: string
  desc?: string
  active?: boolean
  disabled?: boolean
  size?: "sm" | "lg"
  hasCaret?: boolean
  testId?: string
  pressed?: boolean
  ariaLabel?: string
  badge?: string | number
  variant?: "default" | "accent" | "danger"
}

export interface OfficeRibbonGroup {
  id: string
  label?: string
  slotName?: string
  items?: OfficeRibbonItem[]
  rows?: [OfficeRibbonItem[], OfficeRibbonItem[]]
}

export interface OfficeRibbonTab {
  id: string
  label: string
  groups: OfficeRibbonGroup[]
}

export interface OfficeRibbonProps {
  tabs?: OfficeRibbonTab[]
  activeTab?: string
  variant?: OfficeRibbonVariant
  fileName?: string
  appBadge?: string
  navOpen?: boolean
  inspectorOpen?: boolean
  collapsed?: boolean
  isMobile?: boolean
  quickActions?: OfficeRibbonItem[]
  showNavToggle?: boolean
  showInspectorToggle?: boolean
  showQuickAccess?: boolean
  canUndo?: boolean
  canRedo?: boolean
  canSave?: boolean
  readOnly?: boolean
  undoTestId?: string
  redoTestId?: string
  saveTestId?: string
  navTestId?: string
  inspectorTestId?: string
  navLabel?: string
  inspectorLabel?: string
  saveLabel?: string
  undoLabel?: string
  redoLabel?: string
  collapseLabel?: string
  expandLabel?: string
  /** Accessible name of the ribbon landmark. */
  label?: string
  /** Extra classes merged on the root. */
  class?: string
}

const props = withDefaults(defineProps<OfficeRibbonProps>(), {
  tabs: () => [],
  activeTab: "",
  variant: "ribbon",
  fileName: "",
  appBadge: "",
  navOpen: false,
  inspectorOpen: false,
  collapsed: false,
  isMobile: false,
  quickActions: undefined,
  showNavToggle: true,
  showInspectorToggle: true,
  showQuickAccess: true,
  canUndo: true,
  canRedo: true,
  canSave: true,
  readOnly: false,
  undoTestId: undefined,
  redoTestId: undefined,
  saveTestId: undefined,
  navTestId: "office-ribbon-nav-toggle",
  inspectorTestId: "office-ribbon-inspector-toggle",
  navLabel: undefined,
  inspectorLabel: undefined,
  saveLabel: undefined,
  undoLabel: undefined,
  redoLabel: undefined,
  collapseLabel: undefined,
  expandLabel: undefined,
  label: undefined,
  class: "",
})

const m = useOfficeUiMessages()
const resolvedNavLabel = computed(() => props.navLabel ?? m.value.common.chrome.navigation)
const resolvedInspectorLabel = computed(() => props.inspectorLabel ?? m.value.common.chrome.inspector)
const resolvedSaveLabel = computed(() => props.saveLabel ?? m.value.common.chrome.save)
const resolvedUndoLabel = computed(() => props.undoLabel ?? m.value.common.chrome.undo)
const resolvedRedoLabel = computed(() => props.redoLabel ?? m.value.common.chrome.redo)
const resolvedCollapseLabel = computed(() => props.collapseLabel ?? m.value.common.chrome.collapseRibbon)
const resolvedExpandLabel = computed(() => props.expandLabel ?? m.value.common.chrome.expandRibbon)
const resolvedLabel = computed(() =>
  props.label
  ?? (props.variant === "viewer"
    ? m.value.common.chrome.readingHeader
    : m.value.common.chrome.ribbonToolbar),
)

const resolvedNavTestId = computed(() => props.navTestId || "office-ribbon-nav-toggle")
const resolvedInspectorTestId = computed(
  () => props.inspectorTestId || "office-ribbon-inspector-toggle",
)

function itemIconColor(item: OfficeRibbonItem): string | undefined {
  if (item.variant === "danger") return "var(--office-destructive-foreground)"
  if (item.variant === "accent" || item.active) return "var(--office-app-accent)"
  return undefined
}

function itemVariantClass(item: OfficeRibbonItem): string | false {
  if (item.variant === "accent") return "office-ribbon__btn--accent"
  if (item.variant === "danger") return "office-ribbon__btn--danger"
  return false
}

const emit = defineEmits<{
  "update:activeTab": [id: string]
  "update:collapsed": [value: boolean]
  "toggle-nav": []
  "toggle-inspector": []
  command: [id: string]
}>()

const hoveredItem = ref<OfficeRibbonItem | null>(null)

const currentTab = computed(() =>
  props.tabs.find((tab) => tab.id === props.activeTab) ?? props.tabs[0],
)

const mobileStripItems = computed<OfficeRibbonItem[]>(() => {
  if (props.quickActions && props.quickActions.length > 0) return props.quickActions
  const out: OfficeRibbonItem[] = []
  const tab = currentTab.value
  if (!tab) return out
  for (const group of tab.groups) {
    if (group.items) {
      for (const item of group.items) out.push(item)
    }
    if (group.rows) {
      for (const row of group.rows) {
        for (const item of row) out.push(item)
      }
    }
  }
  return out
})

const classes = computed(() =>
  officeClass(
    "office-ui",
    "office-ribbon",
    props.variant === "viewer" && "office-ribbon--viewer",
    props.collapsed && props.variant === "ribbon" && "office-ribbon--collapsed",
    props.isMobile && "office-ribbon--mobile",
    props.class,
  ),
)

function selectTab(id: string): void {
  emit("update:activeTab", id)
  if (props.collapsed) emit("update:collapsed", false)
}

function toggleCollapse(): void {
  emit("update:collapsed", !props.collapsed)
}
</script>

<template>
  <header
    :class="classes"
    :aria-label="resolvedLabel"
    :data-variant="props.variant"
    data-slot="ribbon"
    data-testid="office-ribbon"
  >
    <template v-if="props.variant === 'viewer'">
      <div class="office-ribbon__viewer-bar" data-slot="ribbon-viewer-bar">
        <div class="office-ribbon__viewer-left">
          <slot name="quick-access">
            <button
              v-if="props.showNavToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': props.navOpen }"
              :aria-label="resolvedNavLabel"
              :aria-pressed="props.navOpen"
              :title="resolvedNavLabel"
              :data-testid="resolvedNavTestId"
              @click="emit('toggle-nav')"
            >
              <OfficeIcon :name="props.navOpen ? 'panel-left-close' : 'panel-left-open'" :size="14" />
              <span class="office-ribbon__viewer-toggle-label">{{ resolvedNavLabel }}</span>
            </button>
            <span v-if="props.appBadge" class="office-ribbon__app-badge">{{ props.appBadge }}</span>
            <span
              v-if="props.fileName"
              class="office-ribbon__file-name office-ribbon__viewer-file"
              :title="props.fileName"
            >{{ props.fileName }}</span>
          </slot>
        </div>

        <div class="office-ribbon__viewer-center" data-slot="ribbon-viewer-center">
          <slot name="viewer-center" />
        </div>

        <div class="office-ribbon__meta office-ribbon__viewer-meta">
          <slot name="meta">
            <button
              v-if="props.showInspectorToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': props.inspectorOpen }"
              :aria-label="resolvedInspectorLabel"
              :aria-pressed="props.inspectorOpen"
              :title="resolvedInspectorLabel"
              :data-testid="resolvedInspectorTestId"
              @click="emit('toggle-inspector')"
            >
              <OfficeIcon name="sliders" :size="14" />
              <span class="office-ribbon__viewer-toggle-label">{{ resolvedInspectorLabel }}</span>
            </button>
          </slot>
        </div>
      </div>
    </template>

    <template v-else-if="props.isMobile">
      <div class="office-ribbon__mob-bar" data-slot="ribbon-mobile-bar">
        <button
          v-if="props.showNavToggle"
          type="button"
          class="office-ribbon__mob-btn"
          :class="{ 'office-ribbon__mob-btn--active': props.navOpen }"
          :aria-label="resolvedNavLabel"
          :aria-pressed="props.navOpen"
          :title="resolvedNavLabel"
          :data-testid="resolvedNavTestId"
          @click="emit('toggle-nav')"
        >
          <OfficeIcon :name="props.navOpen ? 'panel-left-close' : 'panel-left-open'" :size="17" />
        </button>

        <div class="office-ribbon__mob-title">
          <span v-if="props.appBadge" class="office-ribbon__app-badge">{{ props.appBadge }}</span>
          <span
            v-if="props.fileName"
            class="office-ribbon__mob-file"
            :title="props.fileName"
          >{{ props.fileName }}</span>
        </div>

        <div class="office-ribbon__mob-actions">
          <button
            v-if="props.showQuickAccess"
            type="button"
            class="office-ribbon__mob-btn"
            :disabled="!props.canUndo || props.readOnly"
            :aria-label="resolvedUndoLabel"
            :title="resolvedUndoLabel"
            :data-testid="props.undoTestId"
            @click="emit('command', 'undo')"
          >
            <OfficeIcon name="undo-2" :size="16" />
          </button>
          <button
            v-if="props.showQuickAccess"
            type="button"
            class="office-ribbon__mob-btn"
            :disabled="!props.canRedo || props.readOnly"
            :aria-label="resolvedRedoLabel"
            :title="resolvedRedoLabel"
            :data-testid="props.redoTestId"
            @click="emit('command', 'redo')"
          >
            <OfficeIcon name="redo-2" :size="16" />
          </button>
          <button
            v-if="props.showInspectorToggle"
            type="button"
            class="office-ribbon__mob-btn office-ribbon__mob-btn--label"
            :class="{ 'office-ribbon__mob-btn--active': props.inspectorOpen }"
            :aria-label="resolvedInspectorLabel"
            :aria-pressed="props.inspectorOpen"
            :title="resolvedInspectorLabel"
            :data-testid="resolvedInspectorTestId"
            @click="emit('toggle-inspector')"
          >
            <OfficeIcon name="sliders" :size="15" />
            <span>{{ resolvedInspectorLabel }}</span>
          </button>
        </div>
      </div>

      <div
        class="office-ribbon__mob-strip"
        role="toolbar"
        :aria-label="resolvedLabel"
        data-slot="ribbon-mobile-strip"
      >
        <button
          v-for="item in mobileStripItems"
          :key="item.id"
          type="button"
          class="office-ribbon__mob-pill"
          :class="[
            {
              'office-ribbon__mob-pill--active': item.active,
              'office-ribbon__mob-pill--accent': item.variant === 'accent',
              'office-ribbon__mob-pill--danger': item.variant === 'danger',
            },
          ]"
          :disabled="item.disabled || props.readOnly"
          :aria-pressed="item.pressed"
          :aria-label="item.ariaLabel ?? item.label"
          :data-testid="item.testId"
          :title="item.ariaLabel ?? item.label"
          @click="emit('command', item.id)"
        >
          <OfficeIcon
            :name="item.icon"
            :size="14"
            :color="itemIconColor(item)"
          />
          <span>{{ item.label }}</span>
          <span v-if="item.badge !== undefined" class="office-ribbon__btn-badge">{{ item.badge }}</span>
        </button>
      </div>
    </template>

    <template v-else>
      <div
        class="office-ribbon__top"
        data-slot="ribbon-top"
        @dblclick="toggleCollapse"
      >
        <div class="office-ribbon__qa">
          <slot name="quick-access">
            <button
              v-if="props.showNavToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': props.navOpen }"
              :aria-label="resolvedNavLabel"
              :aria-pressed="props.navOpen"
              :title="resolvedNavLabel"
              :data-testid="resolvedNavTestId"
              @click="emit('toggle-nav')"
            >
              <OfficeIcon :name="props.navOpen ? 'panel-left-close' : 'panel-left-open'" :size="14" />
              <span>{{ resolvedNavLabel }}</span>
            </button>
            <span
              v-if="props.showNavToggle && props.showQuickAccess"
              class="office-ribbon__qa-sep"
              aria-hidden="true"
            />
            <template v-if="props.showQuickAccess">
              <button
                type="button"
                class="office-ribbon__qa-btn"
                :disabled="!props.canSave || props.readOnly"
                :aria-label="resolvedSaveLabel"
                :title="resolvedSaveLabel"
                :data-testid="props.saveTestId"
                @click="emit('command', 'save')"
              >
                <OfficeIcon name="save" :size="14" />
              </button>
              <button
                type="button"
                class="office-ribbon__qa-btn"
                :disabled="!props.canUndo || props.readOnly"
                :aria-label="resolvedUndoLabel"
                :title="resolvedUndoLabel"
                :data-testid="props.undoTestId"
                @click="emit('command', 'undo')"
              >
                <OfficeIcon name="undo-2" :size="14" />
              </button>
              <button
                type="button"
                class="office-ribbon__qa-btn"
                :disabled="!props.canRedo || props.readOnly"
                :aria-label="resolvedRedoLabel"
                :title="resolvedRedoLabel"
                :data-testid="props.redoTestId"
                @click="emit('command', 'redo')"
              >
                <OfficeIcon name="redo-2" :size="14" />
              </button>
            </template>
          </slot>
        </div>

        <nav class="office-ribbon__tabs" :aria-label="resolvedLabel" data-slot="ribbon-tabs">
          <button
            v-for="tab in props.tabs"
            :key="tab.id"
            type="button"
            class="office-ribbon__tab"
            :class="{ 'office-ribbon__tab--active': tab.id === props.activeTab && !props.collapsed }"
            :aria-current="tab.id === props.activeTab && !props.collapsed ? 'page' : undefined"
            :data-ribbon-tab="tab.id"
            @click="selectTab(tab.id)"
          >
            {{ tab.label }}
          </button>
        </nav>

        <div class="office-ribbon__meta">
          <slot name="meta">
            <span v-if="props.appBadge" class="office-ribbon__app-badge">{{ props.appBadge }}</span>
            <span
              v-if="props.fileName"
              class="office-ribbon__file-name"
              :title="props.fileName"
            >{{ props.fileName }}</span>
            <button
              v-if="props.showInspectorToggle"
              type="button"
              class="office-ribbon__qa-labeled"
              :class="{ 'office-ribbon__qa-labeled--active': props.inspectorOpen }"
              :aria-label="resolvedInspectorLabel"
              :aria-pressed="props.inspectorOpen"
              :title="resolvedInspectorLabel"
              :data-testid="resolvedInspectorTestId"
              @click="emit('toggle-inspector')"
            >
              <OfficeIcon name="sliders" :size="14" />
              <span>{{ resolvedInspectorLabel }}</span>
            </button>
            <button
              type="button"
              class="office-ribbon__qa-btn"
              :aria-label="props.collapsed ? resolvedExpandLabel : resolvedCollapseLabel"
              :aria-expanded="!props.collapsed"
              :title="props.collapsed ? resolvedExpandLabel : resolvedCollapseLabel"
              data-testid="office-ribbon-collapse-toggle"
              @click="toggleCollapse"
            >
              <OfficeIcon :name="props.collapsed ? 'chevron-down' : 'chevron-up'" :size="14" />
            </button>
          </slot>
        </div>
      </div>

      <div v-if="!props.collapsed" class="office-ribbon__body" data-slot="ribbon-body">
        <div class="office-ribbon__card" role="toolbar" :aria-label="currentTab?.label ?? resolvedLabel">
          <fieldset
            class="office-ribbon__fieldset"
            :disabled="props.readOnly || undefined"
            data-slot="ribbon-fieldset"
          >
            <slot name="card" :tab="currentTab">
              <template v-if="currentTab">
                <template v-for="(group, gi) in currentTab.groups" :key="group.id">
                  <span v-if="gi > 0" class="office-ribbon__divider" aria-hidden="true" />
                  <div class="office-ribbon__group" :data-ribbon-group="group.id">
                    <div class="office-ribbon__items">
                      <slot :name="group.slotName || `group-${group.id}`" :group="group">
                        <template v-if="group.items && group.items.length > 0">
                          <button
                            v-for="item in group.items"
                            :key="item.id"
                            type="button"
                            class="office-ribbon__btn"
                            :class="[
                              item.size === 'sm' ? 'office-ribbon__btn--sm' : 'office-ribbon__btn--lg',
                              itemVariantClass(item),
                              { 'office-ribbon__btn--active': item.active },
                            ]"
                            :disabled="item.disabled"
                            :aria-pressed="item.pressed"
                            :aria-label="item.ariaLabel ?? item.label"
                            :data-testid="item.testId"
                            :title="item.ariaLabel ?? item.label"
                            @mouseenter="hoveredItem = item"
                            @mouseleave="hoveredItem = null"
                            @focus="hoveredItem = item"
                            @blur="hoveredItem = null"
                            @click="emit('command', item.id)"
                          >
                            <OfficeIcon
                              :name="item.icon"
                              :size="item.size === 'sm' ? 14 : 18"
                              :color="itemIconColor(item)"
                            />
                            <span class="office-ribbon__btn-label-row">
                              <span class="office-ribbon__btn-label">{{ item.label }}</span>
                              <span v-if="item.badge !== undefined" class="office-ribbon__btn-badge">{{ item.badge }}</span>
                              <OfficeIcon
                                v-if="item.hasCaret"
                                name="chevron-down"
                                :size="10"
                                class="office-ribbon__btn-caret"
                              />
                            </span>
                          </button>
                        </template>

                        <div
                          v-if="group.rows"
                          class="office-ribbon__rows"
                          :style="{
                            gridTemplateColumns: `repeat(${Math.max(group.rows[0].length, group.rows[1].length)}, auto)`,
                          }"
                        >
                          <template v-for="(row, ri) in group.rows" :key="ri">
                            <button
                              v-for="(item, ci) in row"
                              :key="item.id"
                              type="button"
                              class="office-ribbon__btn office-ribbon__btn--row"
                              :class="[
                                itemVariantClass(item),
                                { 'office-ribbon__btn--active': item.active },
                              ]"
                              :style="{ gridRow: ri + 1, gridColumn: ci + 1 }"
                              :disabled="item.disabled"
                              :aria-pressed="item.pressed"
                              :aria-label="item.ariaLabel ?? item.label"
                              :data-testid="item.testId"
                              :data-row-index="ri"
                              :data-col-index="ci"
                              :title="item.ariaLabel ?? item.label"
                              @mouseenter="hoveredItem = item"
                              @mouseleave="hoveredItem = null"
                              @focus="hoveredItem = item"
                              @blur="hoveredItem = null"
                              @click="emit('command', item.id)"
                            >
                              <OfficeIcon
                                :name="item.icon"
                                :size="14"
                                :color="itemIconColor(item)"
                              />
                              <span class="office-ribbon__btn-label">{{ item.label }}</span>
                              <span v-if="item.badge !== undefined" class="office-ribbon__btn-badge">{{ item.badge }}</span>
                              <OfficeIcon
                                v-if="item.hasCaret"
                                name="chevron-down"
                                :size="10"
                                class="office-ribbon__btn-caret"
                              />
                            </button>
                          </template>
                        </div>
                      </slot>
                    </div>
                    <span v-if="group.label" class="office-ribbon__group-label">{{ group.label }}</span>
                  </div>
                </template>
              </template>
            </slot>
          </fieldset>
        </div>

        <div
          v-if="hoveredItem && (hoveredItem.desc || hoveredItem.shortcut)"
          class="office-ribbon__screentip"
          role="tooltip"
          data-slot="ribbon-screentip"
        >
          <span class="office-ribbon__screentip-title">{{ hoveredItem.label }}</span>
          <kbd v-if="hoveredItem.shortcut" class="office-ribbon__screentip-kbd">{{ hoveredItem.shortcut }}</kbd>
          <span v-if="hoveredItem.desc" class="office-ribbon__screentip-desc">{{ hoveredItem.desc }}</span>
        </div>
      </div>
    </template>

    <div v-if="$slots.subbar" class="office-ribbon__subbar" data-slot="ribbon-subbar">
      <slot name="subbar" />
    </div>
  </header>
</template>

<style>
.office-ribbon,
.office-ribbon * {
  box-sizing: border-box;
}

.office-ribbon {
  position: relative;
  z-index: 20;
  display: flex;
  flex: 0 0 auto;
  flex-direction: column;
  border-block-end: var(--office-hairline) solid var(--office-chrome-rule);
  background: var(--office-chrome-bg);
  color: var(--office-foreground);
  user-select: none;
}

.office-ribbon__viewer-bar {
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  min-block-size: 46px;
  padding-inline: 10px;
  padding-block: 4px;
  background: var(--office-chrome-bg);
}

.office-ribbon__viewer-left {
  display: flex;
  flex: 1 1 0;
  align-items: center;
  gap: 6px;
  min-inline-size: 0;
}

.office-ribbon__viewer-center {
  display: flex;
  flex: 0 1 auto;
  align-items: center;
  justify-content: center;
  gap: 6px;
  min-inline-size: 0;
}

.office-ribbon__viewer-meta {
  flex: 1 1 0;
  justify-content: flex-end;
}

.office-ribbon__viewer-file {
  max-inline-size: 200px;
  color: var(--office-foreground);
  font-weight: 600;
}

.office-ribbon__subbar {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  min-inline-size: 0;
  padding: 4px 10px;
  border-block-start: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-panel-surface);
}

.office-ribbon__fieldset {
  display: flex;
  flex: 1 1 auto;
  align-items: stretch;
  justify-content: flex-start;
  min-inline-size: 0;
  margin: 0;
  padding: 0;
  border: 0;
}

.office-ribbon__mob-bar {
  display: flex;
  align-items: center;
  gap: 6px;
  block-size: 44px;
  padding-inline: 8px;
  border-block-end: var(--office-hairline) solid var(--office-border-subtle);
  background: var(--office-chrome-card);
}

.office-ribbon__mob-title {
  display: flex;
  flex: 1 1 auto;
  align-items: center;
  gap: 6px;
  min-inline-size: 0;
}

.office-ribbon__mob-file {
  overflow: hidden;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  font-weight: 600;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-ribbon__mob-actions {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 2px;
}

.office-ribbon__mob-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-inline-size: 34px;
  block-size: 34px;
  padding-inline: 7px;
  border: 0;
  border-radius: var(--office-radius-md);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 600;
}

.office-ribbon__mob-btn:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.office-ribbon__mob-btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-ribbon__mob-btn--active {
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.office-ribbon__mob-btn--label {
  padding-inline: 9px;
}

.office-ribbon__mob-strip {
  display: flex;
  align-items: center;
  gap: 5px;
  block-size: 40px;
  padding-inline: 8px;
  overflow-x: auto;
  overflow-y: hidden;
  background: var(--office-chrome-bg);
  scrollbar-width: none;
}

.office-ribbon__mob-strip::-webkit-scrollbar {
  display: none;
}

.office-ribbon__mob-pill {
  display: inline-flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 4px;
  block-size: 28px;
  padding-inline: 10px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-full);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
}

.office-ribbon__mob-pill--active {
  border-color: var(--office-app-accent);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.office-ribbon__mob-pill--accent {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.office-ribbon__mob-pill--danger {
  border-color: color-mix(in oklab, var(--office-destructive) 36%, transparent);
  color: var(--office-destructive-foreground);
}

.office-ribbon__mob-pill:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-ribbon__top {
  display: flex;
  align-items: center;
  gap: 10px;
  block-size: 36px;
  padding-inline: 10px;
}

.office-ribbon__qa {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 3px;
}

.office-ribbon__qa-labeled {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  block-size: 24px;
  padding-inline: 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-chrome-card);
  color: var(--office-muted-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  font-weight: 500;
  white-space: nowrap;
  transition:
    color var(--office-transition-fast),
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.office-ribbon__qa-labeled:hover {
  border-color: var(--office-border-strong);
  color: var(--office-foreground);
}

.office-ribbon__qa-labeled--active {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.office-ribbon__qa-sep {
  inline-size: var(--office-hairline);
  block-size: 14px;
  margin-inline: 3px;
  background: var(--office-chrome-divider);
}

.office-ribbon__qa-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  inline-size: 26px;
  block-size: 24px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-icon-ink);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.office-ribbon__qa-btn:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.office-ribbon__qa-btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-ribbon__tabs {
  display: flex;
  flex: 1 1 auto;
  align-items: center;
  gap: 2px;
  min-inline-size: 0;
  overflow-x: auto;
  scrollbar-width: none;
}

.office-ribbon__tabs::-webkit-scrollbar {
  display: none;
}

.office-ribbon__tab {
  position: relative;
  block-size: 28px;
  padding-inline: 11px;
  border: 0;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-muted-foreground);
  cursor: pointer;
  font-size: var(--office-text-xs);
  font-weight: 500;
  white-space: nowrap;
  transition:
    color var(--office-transition-fast),
    background-color var(--office-transition-fast);
}

.office-ribbon__tab:hover {
  background: var(--office-chrome-card-hover);
  color: var(--office-foreground);
}

.office-ribbon__tab--active {
  color: var(--office-app-accent);
  font-weight: 600;
}

.office-ribbon__tab--active::after {
  content: "";
  position: absolute;
  inset-inline: 10px;
  inset-block-end: 1px;
  block-size: 2px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent);
}

.office-ribbon__meta {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  gap: 6px;
  min-inline-size: 0;
}

.office-ribbon__app-badge {
  flex: 0 0 auto;
  padding: 2px 6px;
  border-radius: var(--office-radius-xs);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-weight: 700;
  letter-spacing: 0.04em;
}

.office-ribbon__file-name {
  max-inline-size: 148px;
  overflow: hidden;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-xs);
  text-overflow: ellipsis;
  white-space: nowrap;
}

.office-ribbon__body {
  position: relative;
  padding: 2px 10px 8px;
}

.office-ribbon__card {
  display: flex;
  align-items: stretch;
  justify-content: flex-start;
  min-block-size: 79px;
  padding: 7px 8px 6px;
  overflow-x: auto;
  overflow-y: hidden;
  border-radius: var(--office-radius-lg);
  background: var(--office-chrome-card);
  box-shadow: var(--office-shadow-card);
}

.office-ribbon__group {
  display: flex;
  flex: 1 0 auto;
  flex-direction: column;
  align-items: center;
  justify-content: space-between;
  padding-inline: 12px;
}

.office-ribbon__divider {
  flex: 0 0 var(--office-hairline);
  align-self: stretch;
  inline-size: var(--office-hairline);
  margin-block: 4px;
  background: var(--office-chrome-divider);
}

.office-ribbon__items {
  display: flex;
  flex: 0 0 auto;
  align-items: center;
  justify-content: center;
  gap: 4px;
  min-block-size: 48px;
}

.office-ribbon__rows {
  display: grid;
  grid-template-rows: 22px 22px;
  align-items: center;
  justify-items: stretch;
  gap: 4px;
  block-size: 48px;
}

.office-ribbon__group-label {
  block-size: 14px;
  margin-block-start: 4px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-micro);
  line-height: 14px;
  text-align: center;
  white-space: nowrap;
}

.office-ribbon__btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: var(--office-hairline) solid transparent;
  border-radius: var(--office-radius-sm);
  background: transparent;
  color: var(--office-foreground);
  cursor: pointer;
  white-space: nowrap;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.office-ribbon__btn:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-ribbon__btn--lg {
  flex-direction: column;
  justify-content: center;
  gap: 4px;
  min-inline-size: 50px;
  block-size: 48px;
  padding: 4px 8px;
  font-size: var(--office-text-2xs);
  font-weight: 500;
}

.office-ribbon__btn--sm {
  gap: 4px;
  block-size: 28px;
  padding-inline: 7px;
  font-size: var(--office-text-2xs);
  font-weight: 500;
}

.office-ribbon__btn--row {
  justify-content: flex-start;
  gap: 4px;
  inline-size: 100%;
  block-size: 22px;
  padding-inline: 7px;
  font-size: var(--office-text-2xs);
  font-weight: 500;
}

.office-ribbon__btn:hover:not(:disabled) {
  background: var(--office-chrome-card-hover);
}

.office-ribbon__btn--active {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.office-ribbon__btn--accent {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
}

.office-ribbon__btn--danger {
  color: var(--office-destructive-foreground);
}

.office-ribbon__btn--danger:hover:not(:disabled) {
  background: color-mix(in oklab, var(--office-destructive) 12%, transparent);
}

.office-ribbon__btn-badge {
  padding: 1px 4px;
  border-radius: var(--office-radius-full);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-size: var(--office-text-micro);
  font-weight: 700;
  line-height: 1;
}

.office-ribbon__select {
  block-size: 24px;
  padding: 0 22px 0 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-2xs);
  cursor: pointer;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.office-ribbon__select:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.office-ribbon__input {
  block-size: 24px;
  min-inline-size: 52px;
  padding: 0 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-2xs);
  font-variant-numeric: tabular-nums;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.office-ribbon__input:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.office-ribbon__color-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 4px;
  block-size: 24px;
  padding-inline: 6px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-2xs);
  white-space: nowrap;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}

.office-ribbon__color-btn:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-field-bg-hover);
}

.office-ribbon__color-swatch {
  inline-size: 12px;
  block-size: 12px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
}

.office-ribbon__style-tile {
  display: inline-flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  gap: 2px;
  min-inline-size: 58px;
  block-size: 48px;
  padding: 4px 8px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-panel-surface);
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-micro);
  font-weight: 500;
  white-space: nowrap;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast),
    color var(--office-transition-fast);
}

.office-ribbon__style-tile:hover:not(:disabled) {
  border-color: var(--office-border-strong);
  background: var(--office-chrome-card-hover);
}

.office-ribbon__style-tile--active,
.office-ribbon__style-tile[aria-pressed="true"] {
  border-color: var(--office-app-accent-ring);
  background: var(--office-app-accent-soft);
  color: var(--office-app-accent);
  font-weight: 600;
}

.office-ribbon__select:focus-visible,
.office-ribbon__input:focus-visible,
.office-ribbon__color-btn:focus-visible,
.office-ribbon__style-tile:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

.office-ribbon__select:disabled,
.office-ribbon__input:disabled,
.office-ribbon__color-btn:disabled,
.office-ribbon__style-tile:disabled {
  cursor: not-allowed;
  opacity: 0.45;
}

.office-ribbon__btn-label-row {
  display: inline-flex;
  align-items: center;
  gap: 2px;
  line-height: 1;
}

.office-ribbon__btn-label {
  line-height: 1;
}

.office-ribbon__btn-caret {
  opacity: 0.72;
}

.office-ribbon__screentip {
  position: absolute;
  inset-inline-start: 16px;
  inset-block-start: calc(100% + 4px);
  z-index: 35;
  display: inline-flex;
  align-items: center;
  gap: 8px;
  padding: 5px 10px;
  border-radius: var(--office-radius-md);
  background: var(--office-panel-surface);
  box-shadow: var(--office-shadow-pop);
  font-size: var(--office-text-2xs);
  pointer-events: none;
}

.office-ribbon__screentip-title {
  color: var(--office-foreground);
  font-weight: 600;
}

.office-ribbon__screentip-kbd {
  padding: 1px 5px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-field-bg);
  color: var(--office-muted-foreground);
  font-family: var(--office-font-mono);
  font-size: var(--office-text-micro);
}

.office-ribbon__screentip-desc {
  color: var(--office-muted-foreground);
}

.office-ribbon__btn:focus-visible,
.office-ribbon__tab:focus-visible,
.office-ribbon__qa-btn:focus-visible,
.office-ribbon__qa-labeled:focus-visible,
.office-ribbon__mob-btn:focus-visible,
.office-ribbon__mob-pill:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}

@media (max-width: 640px) {
  .office-ribbon__viewer-bar {
    flex-wrap: wrap;
    gap: 6px;
    padding-inline: 8px;
    padding-block: 6px;
  }

  .office-ribbon__viewer-left {
    flex: 1 1 auto;
  }

  .office-ribbon__viewer-meta {
    flex: 0 0 auto;
  }

  .office-ribbon__viewer-center {
    order: 3;
    flex: 1 1 100%;
    justify-content: flex-start;
    overflow-x: auto;
    scrollbar-width: none;
  }

  .office-ribbon__viewer-center::-webkit-scrollbar {
    display: none;
  }

  .office-ribbon__viewer-toggle-label {
    display: none;
  }

  .office-ribbon__viewer-file {
    max-inline-size: 140px;
  }
}
</style>

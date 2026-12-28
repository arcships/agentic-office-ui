<script setup lang="ts">
import { getCurrentInstance } from "vue"
import KubaiIcon from "./KubaiIcon.vue"

export interface ViewModeOption {
  id: string
  label: string
  icon: string
}

const props = withDefaults(defineProps<{
  leftItems: string[]
  statusBadge?: string
  statusOk?: boolean
  viewModes: ViewModeOption[]
  activeViewMode: string
  zoom: number
  zoomLabel?: string
  minZoom?: number
  maxZoom?: number
  isMobile?: boolean
}>(), {
  statusOk: true,
  minZoom: 50,
  maxZoom: 200,
  isMobile: false,
})

const emit = defineEmits<{
  (e: "update:activeViewMode", mode: string): void
  (e: "update:zoom", value: number): void
  (e: "step-zoom", delta: number): void
  (e: "slider-zoom", value: number): void
  (e: "reset-zoom"): void
  (e: "toggle-nav"): void
  (e: "toggle-inspector"): void
}>()

const instance = getCurrentInstance()

function hasListener(camelKey: string, kebabKey: string): boolean {
  const vnodeProps = instance?.vnode.props
  if (!vnodeProps) return false
  return Boolean(vnodeProps[camelKey] || vnodeProps[kebabKey])
}

function step(delta: number): void {
  const next = Math.max(props.minZoom, Math.min(props.maxZoom, props.zoom + delta))
  if (hasListener("onStepZoom", "onStep-zoom")) {
    emit("step-zoom", delta)
  } else {
    emit("update:zoom", next)
  }
}

function reset(): void {
  if (hasListener("onResetZoom", "onReset-zoom")) {
    emit("reset-zoom")
  } else {
    emit("update:zoom", 100)
  }
}

function onSliderInput(event: Event): void {
  const val = Number((event.target as HTMLInputElement).value)
  if (hasListener("onSliderZoom", "onSlider-zoom")) {
    emit("slider-zoom", val)
  } else {
    emit("update:zoom", val)
  }
}
</script>

<template>
  <footer class="rf-status" :class="{ 'rf-status--mobile': isMobile }">
    <template v-if="isMobile">
      <div class="rf-status__left">
        <span class="rf-status__item rf-status__item--strong">{{ leftItems[0] }}</span>
        <button type="button" class="rf-mob-foot-btn" @click="emit('toggle-nav')">
          <KubaiIcon name="list-tree" :size="13" />
          <span>导航</span>
        </button>
        <button type="button" class="rf-mob-foot-btn" @click="emit('toggle-inspector')">
          <KubaiIcon name="sliders" :size="13" />
          <span>属性</span>
        </button>
      </div>
      <div class="rf-status__right">
        <div class="rf-zoom">
          <button type="button" class="rf-zoom__btn" title="缩小" aria-label="缩小" data-testid="rf-zoom-out" @click="step(-10)">
            <KubaiIcon name="minus" :size="13" />
          </button>
          <button type="button" class="rf-zoom__pct" title="点击切换适宽 / 100%" data-testid="rf-zoom-pct" @click="reset">
            {{ zoomLabel ?? `${zoom}%` }}
          </button>
          <button type="button" class="rf-zoom__btn" title="放大" aria-label="放大" data-testid="rf-zoom-in" @click="step(10)">
            <KubaiIcon name="plus" :size="13" />
          </button>
        </div>
      </div>
    </template>

    <template v-else>
      <div class="rf-status__left">
        <span v-for="(item, i) in leftItems" :key="i" class="rf-status__item">{{ item }}</span>
        <span
          v-if="statusBadge"
          class="rf-status__badge"
          :class="statusOk ? 'rf-status__badge--ok' : 'rf-status__badge--warn'"
        >
          <KubaiIcon :name="statusOk ? 'circle-check' : 'triangle-alert'" :size="12" />
          {{ statusBadge }}
        </span>
      </div>

      <div class="rf-status__right">
        <div class="rf-view-switch" role="group" aria-label="视图模式">
          <button
            v-for="mode in viewModes"
            :key="mode.id"
            type="button"
            class="rf-view-btn"
            :class="{ 'rf-view-btn--active': mode.id === activeViewMode }"
            :title="mode.label"
            :aria-label="mode.label"
            @click="emit('update:activeViewMode', mode.id)"
          >
            <KubaiIcon :name="mode.icon" :size="13" />
          </button>
        </div>

        <div class="rf-zoom">
          <button type="button" class="rf-zoom__btn" title="缩小" aria-label="缩小" data-testid="rf-zoom-out" @click="step(-10)">
            <KubaiIcon name="minus" :size="12" />
          </button>
          <input
            type="range"
            class="rf-zoom__slider"
            :min="minZoom"
            :max="maxZoom"
            :step="5"
            :value="zoom"
            aria-label="缩放滑杆"
            data-testid="rf-zoom-slider"
            @input="onSliderInput"
          />
          <button type="button" class="rf-zoom__btn" title="放大" aria-label="放大" data-testid="rf-zoom-in" @click="step(10)">
            <KubaiIcon name="plus" :size="12" />
          </button>
          <button type="button" class="rf-zoom__pct" title="点击复位 100%" data-testid="rf-zoom-pct" @click="reset">
            {{ zoomLabel ?? `${zoom}%` }}
          </button>
        </div>
      </div>
    </template>
  </footer>
</template>

<style scoped>
.rf-status {
  flex: 0 0 30px;
  height: 30px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  padding: 0 12px;
  background: var(--rf-status-bg);
  border-top: var(--rf-hairline) solid var(--rf-status-rule);
  font-size: 11.5px;
  color: var(--rf-text-secondary);
  user-select: none;
  z-index: 15;
}
.rf-status--mobile {
  flex: 0 0 40px;
  height: 40px;
  padding: 0 14px;
  gap: 3px;
}
.rf-status--mobile .rf-status__left {
  flex: 1 1 auto;
  min-width: 0;
  gap: 3px;
  overflow: hidden;
}
.rf-status--mobile .rf-status__right {
  flex: 0 0 auto;
  gap: 2px;
}
.rf-status--mobile .rf-status__item--strong {
  font-size: 11px;
  max-width: 58px;
  overflow: hidden;
  text-overflow: ellipsis;
}
.rf-status--mobile .rf-mob-foot-btn {
  flex: 0 0 auto;
  padding: 0 5px;
  font-size: 11px;
  gap: 3px;
}
.rf-status--mobile .rf-zoom {
  gap: 2px;
  flex: 0 0 auto;
}
.rf-status--mobile .rf-zoom__btn {
  width: 24px;
  height: 24px;
  flex: 0 0 24px;
}
.rf-status--mobile .rf-zoom__pct {
  min-width: 34px;
  padding: 2px 2px;
  font-size: 11px;
}
.rf-status__left,
.rf-status__right {
  display: flex;
  align-items: center;
  gap: 8px;
  min-width: 0;
}
.rf-status__item {
  white-space: nowrap;
  font-variant-numeric: tabular-nums;
}
.rf-status__item--strong {
  font-weight: 600;
  color: var(--rf-text);
}
.rf-mob-foot-btn {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  height: 26px;
  padding: 0 8px;
  border: var(--rf-hairline) solid var(--rf-border);
  border-radius: 6px;
  background: var(--rf-chrome-card);
  color: var(--rf-text);
  font-size: 11px;
  font-weight: 500;
  cursor: pointer;
}
.rf-status__badge {
  display: inline-flex;
  align-items: center;
  gap: 4px;
  padding: 1px 7px;
  border-radius: 999px;
  font-size: 10.5px;
  font-weight: 600;
  white-space: nowrap;
}
.rf-status__badge--ok { background: var(--rf-ok-soft); color: var(--rf-ok); }
.rf-status__badge--warn { background: var(--rf-warn-soft); color: var(--rf-warn); }
.rf-view-switch {
  display: flex;
  align-items: center;
  gap: 2px;
  padding: 2px;
  border-radius: var(--rf-radius-sm);
  background: color-mix(in srgb, var(--rf-text) 5%, transparent);
}
.rf-view-btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 24px;
  height: 20px;
  border: 0;
  border-radius: 4px;
  background: transparent;
  color: var(--rf-text-secondary);
  cursor: pointer;
}
.rf-view-btn:hover { color: var(--rf-text); }
.rf-view-btn--active {
  background: var(--rf-chrome-card);
  color: var(--rf-accent);
  box-shadow: 0 1px 2px rgb(0 0 0 / 10%);
}
.rf-zoom {
  display: flex;
  align-items: center;
  gap: 4px;
}
.rf-zoom__btn {
  display: inline-flex;
  align-items: center;
  justify-content: center;
  width: 22px;
  height: 22px;
  border: 0;
  border-radius: 5px;
  background: transparent;
  color: var(--rf-icon-ink);
  cursor: pointer;
}
.rf-zoom__btn:hover { background: var(--rf-chrome-card-hover); }
.rf-zoom__slider {
  -webkit-appearance: none;
  appearance: none;
  width: 92px;
  height: 3px;
  border-radius: 999px;
  background: var(--rf-zoom-track);
  outline: none;
  cursor: pointer;
}
.rf-zoom__slider::-webkit-slider-thumb {
  -webkit-appearance: none;
  appearance: none;
  width: 12px;
  height: 12px;
  border-radius: 50%;
  background: var(--rf-zoom-knob);
  box-shadow: var(--rf-zoom-knob-shadow);
  border: 0;
}
.rf-zoom__pct {
  min-width: 40px;
  border: 0;
  background: transparent;
  color: var(--rf-text);
  font-size: 11px;
  font-weight: 600;
  font-variant-numeric: tabular-nums;
  cursor: pointer;
  padding: 2px 4px;
  border-radius: 4px;
}
.rf-zoom__pct:hover { background: var(--rf-chrome-card-hover); }

@container rf-app (max-width: 720px) {
  .rf-status__badge,
  .rf-zoom__slider { display: none; }
}
@container rf-app (max-width: 640px) {
  .rf-view-switch { display: none; }
}
</style>

<script setup lang="ts">
import type { OfficeEditApplyMode, OfficeFormat } from "@arcships/office-interaction"
import { OfficeIcon } from "@arcships/vue-ui"
import type {
  LiveDocumentReference,
  WorkspaceSceneAction,
  WorkspaceToast,
} from "./agent-workspace-types"

const props = defineProps<{
  format: OfficeFormat
  reference: LiveDocumentReference | null
  actions: readonly WorkspaceSceneAction[]
  applyMode: OfficeEditApplyMode
  isRunning: boolean
  runningActionId: string | null
  toast: WorkspaceToast | null
  hasPendingProposals: boolean
  drawerOpen?: boolean
  isDark: boolean
  isZh: boolean
}>()

const emit = defineEmits<{
  (e: "run-action", action: WorkspaceSceneAction): void
  (e: "locate-reference"): void
  (e: "clear-reference"): void
  (e: "update:applyMode", mode: OfficeEditApplyMode): void
  (e: "dismiss-toast"): void
}>()

function setMode(mode: OfficeEditApplyMode): void {
  if (props.applyMode !== mode) {
    emit("update:applyMode", mode)
  }
}
</script>

<template>
  <div
    class="aw-dock-wrap"
    :class="[`aw-dock-wrap--${format}`, { 'is-dark': isDark, 'is-shifted': drawerOpen }]"
    :data-office-theme="isDark ? 'dark' : 'light'"
  >
    <Transition name="site-fade-slide">
      <div
        v-if="toast && !hasPendingProposals"
        class="aw-toast"
        :class="`aw-toast--${toast.tone}`"
        role="status"
        aria-live="polite"
      >
        <span class="aw-toast__dot" aria-hidden="true" />
        <span class="aw-toast__title">{{ toast.title }}</span>
        <span v-if="toast.detail" class="aw-toast__detail">{{ toast.detail }}</span>
        <button
          type="button"
          class="aw-toast__close"
          :aria-label="isZh ? '关闭提示' : 'Dismiss notification'"
          @click="emit('dismiss-toast')"
        >
          <OfficeIcon name="x" :size="11" />
        </button>
      </div>
    </Transition>

    <div
      class="aw-dock"
      role="toolbar"
      :aria-label="isZh ? '文档协作命令栏' : 'Document collaboration command dock'"
      data-testid="workspace-command-dock"
    >
      <!-- Live document selection / reference pill -->
      <div
        class="aw-dock__ref"
        :class="{ 'is-empty': !reference }"
        data-testid="workspace-active-ref"
      >
        <span class="aw-dock__ref-dot" aria-hidden="true" />
        <template v-if="reference">
          <button
            type="button"
            class="aw-dock__ref-btn"
            :title="isZh ? `定位到 ${reference.anchorLabel}` : `Jump to ${reference.anchorLabel}`"
            @click="emit('locate-reference')"
          >
            <span class="aw-dock__ref-anchor">{{ reference.anchorLabel }}</span>
            <span v-if="reference.snippet" class="aw-dock__ref-snippet">
              "{{ reference.snippet }}"
            </span>
          </button>
          <button
            type="button"
            class="aw-dock__ref-clear"
            :aria-label="isZh ? '清除选中引用' : 'Clear target reference'"
            :title="isZh ? '清除引用' : 'Clear reference'"
            data-testid="workspace-clear-ref"
            @click="emit('clear-reference')"
          >
            <OfficeIcon name="x" :size="11" />
          </button>
        </template>
        <span v-else class="aw-dock__ref-placeholder">
          {{ isZh ? "选择文档内容以定位…" : "Select content to target…" }}
        </span>
      </div>

      <span class="aw-dock__sep" aria-hidden="true" />

      <!-- Context-aware natural-language actions -->
      <div
        class="aw-dock__actions"
        role="group"
        :aria-label="isZh ? '上下文快捷操作' : 'Contextual actions'"
      >
        <button
          v-for="action in actions"
          :key="action.id"
          type="button"
          class="aw-dock__action"
          :class="{ 'is-busy': isRunning && runningActionId === action.id }"
          :disabled="isRunning"
          :title="action.description"
          :data-testid="`workspace-quick-${action.id}`"
          @click="emit('run-action', action)"
        >
          <OfficeIcon
            :name="action.icon"
            :size="13"
            class="aw-dock__action-ico"
          />
          <span>{{ action.label }}</span>
        </button>
      </div>

      <span class="aw-dock__sep" aria-hidden="true" />

      <!-- Review / Direct mode toggle -->
      <div
        class="aw-dock__mode"
        role="group"
        :aria-label="isZh ? '应用模式' : 'Apply mode'"
        data-testid="workspace-apply-mode"
        :data-mode="applyMode"
      >
        <button
          type="button"
          class="aw-dock__mode-btn"
          :class="{ 'is-active': applyMode === 'review' }"
          :aria-pressed="applyMode === 'review'"
          data-testid="workspace-mode-review"
          @click="setMode('review')"
        >
          {{ isZh ? "审阅" : "Review" }}
        </button>
        <button
          type="button"
          class="aw-dock__mode-btn"
          :class="{ 'is-active': applyMode === 'immediate' }"
          :aria-pressed="applyMode === 'immediate'"
          data-testid="workspace-mode-immediate"
          @click="setMode('immediate')"
        >
          {{ isZh ? "直接" : "Direct" }}
        </button>
      </div>
    </div>
  </div>
</template>

<style scoped>
.aw-dock-wrap {
  align-items: center;
  bottom: 44px;
  display: flex;
  flex-direction: column;
  gap: 8px;
  left: 50%;
  max-width: min(920px, calc(100% - 28px));
  pointer-events: none;
  position: absolute;
  transform: translateX(-50%);
  transition:
    left var(--dur-base) var(--ease-out-expo),
    max-width var(--dur-base) var(--ease-out-expo);
  width: max-content;
  z-index: 30;
}

@media (min-width: 961px) {
  .aw-dock-wrap.is-shifted {
    left: auto;
    max-width: min(760px, calc(100% - 432px));
    right: 416px;
    transform: none;
  }

  .aw-dock-wrap.is-shifted .aw-dock {
    gap: 6px;
    padding: 5px 6px 5px 8px;
  }

  .aw-dock-wrap.is-shifted .aw-dock__ref-snippet {
    display: none;
  }

  .aw-dock-wrap.is-shifted .aw-dock__action {
    font-size: 11.5px;
    padding: 0 8px;
  }
}

.aw-dock-wrap--xlsx {
  bottom: 64px;
}

.aw-toast {
  align-items: center;
  backdrop-filter: blur(14px) saturate(1.3);
  background: color-mix(in srgb, #ffffff 92%, transparent);
  border: 0.5px solid color-mix(in srgb, #18181b 14%, transparent);
  border-radius: 9999px;
  box-shadow:
    0 6px 20px rgb(0 0 0 / 0.08),
    0 1px 3px rgb(0 0 0 / 0.04);
  color: #18181b;
  display: inline-flex;
  font-size: 12px;
  gap: 7px;
  max-width: min(560px, calc(100vw - 32px));
  padding: 5px 8px 5px 10px;
  pointer-events: auto;
}

.aw-dock-wrap.is-dark .aw-toast {
  background: color-mix(in srgb, #18181d 92%, transparent);
  border-color: rgb(255 255 255 / 0.14);
  box-shadow:
    0 8px 28px rgb(0 0 0 / 0.42),
    0 1px 3px rgb(0 0 0 / 0.25);
  color: #f4f4f5;
}

.aw-toast__dot {
  background: var(--ds-accent, #2563eb);
  border-radius: 9999px;
  flex-shrink: 0;
  height: 6px;
  width: 6px;
}

.aw-toast--success .aw-toast__dot {
  background: #16a34a;
}

.aw-toast--error .aw-toast__dot {
  background: #dc2626;
}

.aw-toast__title {
  font-weight: 550;
  white-space: nowrap;
}

.aw-toast__detail {
  color: #52525b;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-dock-wrap.is-dark .aw-toast__detail {
  color: #a8a8b3;
}

.aw-toast__close {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 9999px;
  color: #52525b;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  height: 18px;
  justify-content: center;
  padding: 0;
  width: 18px;
}

.aw-dock-wrap.is-dark .aw-toast__close {
  color: #a8a8b3;
}

.aw-toast__close:hover {
  background: rgb(0 0 0 / 0.06);
  color: #18181b;
}

.aw-dock-wrap.is-dark .aw-toast__close:hover {
  background: rgb(255 255 255 / 0.1);
  color: #f4f4f5;
}

.aw-dock {
  align-items: center;
  backdrop-filter: blur(18px) saturate(1.4);
  background: color-mix(in srgb, #fbfbfa 88%, transparent);
  border: 0.5px solid color-mix(in srgb, #18181b 13%, transparent);
  border-radius: 14px;
  box-shadow:
    0 12px 34px rgb(0 0 0 / 0.10),
    0 2px 8px rgb(0 0 0 / 0.05),
    inset 0 0.5px 0 rgb(255 255 255 / 0.65);
  color: #18181b;
  display: flex;
  gap: 8px;
  max-width: 100%;
  min-height: 44px;
  padding: 5px 6px 5px 10px;
  pointer-events: auto;
}

.aw-dock-wrap.is-dark .aw-dock {
  background: color-mix(in srgb, #15151a 88%, transparent);
  border-color: rgb(255 255 255 / 0.13);
  box-shadow:
    0 16px 40px rgb(0 0 0 / 0.48),
    0 2px 10px rgb(0 0 0 / 0.28),
    inset 0 0.5px 0 rgb(255 255 255 / 0.09);
  color: #f4f4f5;
}

.aw-dock__ref {
  align-items: center;
  display: flex;
  flex: 0 1 auto;
  gap: 6px;
  min-width: 0;
  padding: 2px 2px 2px 0;
}

.aw-dock__ref-dot {
  background: var(--ds-accent, #2563eb);
  border-radius: 9999px;
  flex-shrink: 0;
  height: 7px;
  width: 7px;
}

.aw-dock__ref.is-empty .aw-dock__ref-dot {
  background: #a1a1aa;
}

.aw-dock__ref-btn {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 7px;
  color: inherit;
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 12px;
  gap: 6px;
  max-width: 240px;
  min-width: 0;
  padding: 4px 6px;
  transition: background-color var(--dur-micro) var(--ease-swift);
}

.aw-dock__ref-btn:hover {
  background: rgb(0 0 0 / 0.05);
}

.aw-dock-wrap.is-dark .aw-dock__ref-btn:hover {
  background: rgb(255 255 255 / 0.08);
}

.aw-dock__ref-btn:focus-visible,
.aw-dock__ref-clear:focus-visible,
.aw-dock__action:focus-visible,
.aw-dock__mode-btn:focus-visible,
.aw-toast__close:focus-visible {
  outline: 2px solid var(--ds-accent, #2563eb);
  outline-offset: 1px;
}

.aw-dock__ref-anchor {
  color: inherit;
  flex-shrink: 0;
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  white-space: nowrap;
}

.aw-dock__ref-snippet {
  color: #52525b;
  font-size: 11.5px;
  max-width: 140px;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-dock-wrap.is-dark .aw-dock__ref-snippet {
  color: #a8a8b3;
}

.aw-dock__ref-clear {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 9999px;
  color: #71717a;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  height: 18px;
  justify-content: center;
  padding: 0;
  transition:
    background-color var(--dur-micro) var(--ease-swift),
    color var(--dur-micro) var(--ease-swift);
  width: 18px;
}

.aw-dock-wrap.is-dark .aw-dock__ref-clear {
  color: #a1a1aa;
}

.aw-dock__ref-clear:hover {
  background: rgb(0 0 0 / 0.07);
  color: #18181b;
}

.aw-dock-wrap.is-dark .aw-dock__ref-clear:hover {
  background: rgb(255 255 255 / 0.12);
  color: #f4f4f5;
}

.aw-dock__ref-placeholder {
  color: #71717a;
  font-size: 11.5px;
  padding: 0 4px;
  white-space: nowrap;
}

.aw-dock-wrap.is-dark .aw-dock__ref-placeholder {
  color: #a1a1aa;
}

.aw-dock__sep {
  background: color-mix(in srgb, #18181b 12%, transparent);
  flex-shrink: 0;
  height: 20px;
  width: 0.5px;
}

.aw-dock-wrap.is-dark .aw-dock__sep {
  background: rgb(255 255 255 / 0.14);
}

.aw-dock__actions {
  align-items: center;
  display: flex;
  flex: 1 1 auto;
  gap: 4px;
  min-width: 0;
  overflow-x: auto;
  scrollbar-width: none;
}

.aw-dock__actions::-webkit-scrollbar {
  display: none;
}

.aw-dock__action {
  align-items: center;
  background: color-mix(in srgb, #18181b 4%, transparent);
  border: 0.5px solid color-mix(in srgb, #18181b 9%, transparent);
  border-radius: 9px;
  color: #18181b;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  font: inherit;
  font-size: 12px;
  font-weight: 500;
  gap: 5px;
  height: 30px;
  line-height: 1;
  padding: 0 10px;
  transition:
    background-color var(--dur-micro) var(--ease-spring),
    border-color var(--dur-micro) var(--ease-spring),
    transform var(--dur-micro) var(--ease-spring),
    opacity var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
}

.aw-dock-wrap.is-dark .aw-dock__action {
  background: rgb(255 255 255 / 0.06);
  border-color: rgb(255 255 255 / 0.11);
  color: #f4f4f5;
}

.aw-dock__action:hover:not(:disabled) {
  background: color-mix(in srgb, var(--ds-accent, #2563eb) 10%, #ffffff);
  border-color: color-mix(in srgb, var(--ds-accent, #2563eb) 32%, transparent);
}

.aw-dock-wrap.is-dark .aw-dock__action:hover:not(:disabled) {
  background: color-mix(in srgb, var(--ds-accent, #60a5fa) 18%, #1e1e26);
  border-color: color-mix(in srgb, var(--ds-accent, #60a5fa) 42%, transparent);
}

.aw-dock__action:active:not(:disabled) {
  transform: scale(0.97);
}

.aw-dock__action:disabled {
  cursor: wait;
  opacity: 0.55;
}

.aw-dock__action.is-busy {
  border-color: var(--ds-accent, #2563eb);
  opacity: 0.85;
}

.aw-dock__action-ico {
  color: var(--ds-accent, #2563eb);
  flex-shrink: 0;
}

.aw-dock__mode {
  align-items: center;
  background: color-mix(in srgb, #18181b 5%, transparent);
  border: 0.5px solid color-mix(in srgb, #18181b 9%, transparent);
  border-radius: 9px;
  display: inline-flex;
  flex-shrink: 0;
  gap: 2px;
  padding: 2px;
}

.aw-dock-wrap.is-dark .aw-dock__mode {
  background: rgb(255 255 255 / 0.06);
  border-color: rgb(255 255 255 / 0.10);
}

.aw-dock__mode-btn {
  background: transparent;
  border: 0;
  border-radius: 7px;
  color: #52525b;
  cursor: pointer;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  height: 24px;
  line-height: 1;
  padding: 0 8px;
  transition:
    background-color var(--dur-micro) var(--ease-spring),
    color var(--dur-micro) var(--ease-spring),
    box-shadow var(--dur-micro) var(--ease-spring);
  white-space: nowrap;
}

.aw-dock-wrap.is-dark .aw-dock__mode-btn {
  color: #a8a8b3;
}

.aw-dock__mode-btn.is-active {
  background: #18181b;
  box-shadow: 0 1px 2px rgb(0 0 0 / 0.12);
  color: #ffffff;
  font-weight: 600;
}

.aw-dock-wrap.is-dark .aw-dock__mode-btn.is-active {
  background: #f4f4f5;
  color: #09090b;
}

@media (max-width: 768px) {
  .aw-dock-wrap {
    bottom: 42px;
    left: 10px;
    max-width: none;
    right: 10px;
    transform: none;
    width: auto;
  }

  .aw-dock-wrap--xlsx {
    bottom: 62px;
  }

  .aw-dock {
    border-radius: 12px;
    flex-wrap: wrap;
    gap: 6px;
    padding: 7px 8px;
    width: 100%;
  }

  .aw-dock__ref {
    flex: 1 1 55%;
    min-width: 0;
  }

  .aw-dock__ref-snippet {
    max-width: 110px;
  }

  .aw-dock__sep {
    display: none;
  }

  .aw-dock__mode {
    margin-left: auto;
  }

  .aw-dock__actions {
    flex: 1 1 100%;
    order: 3;
    overflow-x: auto;
    padding-bottom: 1px;
    scrollbar-width: none;
  }

  .aw-dock__actions::-webkit-scrollbar {
    display: none;
  }
}
</style>

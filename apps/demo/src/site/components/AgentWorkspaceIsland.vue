<script setup lang="ts">
import { computed, nextTick, ref, watch } from "vue"
import type {
  OfficeEditApplyMode,
  OfficeEditProposal,
  OfficeFormat,
} from "@arcships/office-interaction"
import { OfficeIcon } from "@arcships/vue-ui"
import {
  humanizeProposalSummary,
  type LiveDocumentReference,
  type WorkspaceSceneAction,
  type WorkspaceToast,
} from "./agent-workspace-types"

const props = defineProps<{
  format: OfficeFormat
  reference: LiveDocumentReference | null
  actions: readonly WorkspaceSceneAction[]
  applyMode: OfficeEditApplyMode
  proposals: readonly OfficeEditProposal[]
  activeProposalIndex: number
  isRunning: boolean
  runningLabel: string | null
  toast: WorkspaceToast | null
  drawerOpen?: boolean
  isDark: boolean
  isZh: boolean
}>()

const emit = defineEmits<{
  (e: "run-action", action: WorkspaceSceneAction): void
  (e: "locate-reference"): void
  (e: "update:applyMode", mode: OfficeEditApplyMode): void
  (e: "update:activeProposalIndex", index: number): void
  (e: "locate-proposal", proposal: OfficeEditProposal): void
  (e: "accept", proposalId: string): void
  (e: "reject", proposalId: string): void
  (e: "accept-all"): void
  (e: "reject-all"): void
  (e: "dismiss-toast"): void
}>()

// Compact single-token anchor (¶1, B5, S1, P1) for calm, zero-truncation chrome.
const compactAnchor = computed(() => {
  const ref = props.reference
  if (!ref) return "—"
  if (ref.docx) {
    if (ref.docx.kind === "table-cell") {
      return `T${ref.docx.tableIndex + 1}·R${ref.docx.rowIndex + 1}C${ref.docx.cellIndex + 1}`
    }
    return `¶${ref.docx.nodeIndex + 1}`
  }
  if (ref.xlsx) return ref.xlsx.rangeA1
  if (ref.pptx) return `S${ref.pptx.slideIndex + 1}`
  if (ref.pdf) return `P${ref.pdf.pageNumber}`
  if (ref.ofd) return `P${ref.ofd.pageNumber}`
  return ref.anchorLabel
})

const anchorTitle = computed(() => {
  const ref = props.reference
  if (!ref) return ""
  return ref.snippet ? `${ref.anchorLabel} — "${ref.snippet}"` : ref.anchorLabel
})

const safeProposalIndex = computed(() => {
  if (props.proposals.length === 0) return 0
  return Math.max(0, Math.min(props.activeProposalIndex, props.proposals.length - 1))
})

const activeProposal = computed<OfficeEditProposal | null>(
  () => props.proposals[safeProposalIndex.value] ?? null,
)

const displaySummary = computed(() =>
  activeProposal.value ? humanizeProposalSummary(activeProposal.value, props.isZh) : "",
)

const hasDiff = computed(() =>
  Boolean(activeProposal.value?.beforePreview || activeProposal.value?.afterPreview),
)

// Single unified state machine for the morphing capsule.
type IslandState = "idle" | "running" | "review" | "feedback"
const islandState = computed<IslandState>(() => {
  if (props.isRunning) return "running"
  if (activeProposal.value) return "review"
  if (props.toast) return "feedback"
  return "idle"
})

// Sliding hover pill across the 3 contextual action buttons.
const actionsWrapRef = ref<HTMLElement | null>(null)
const actionBtnRefs = ref<(HTMLButtonElement | null)[]>([])
const hoveredIndex = ref<number | null>(null)
const hoverPillStyle = ref<{ transform: string; width: string; opacity: string }>({
  transform: "translateX(0px)",
  width: "0px",
  opacity: "0",
})

function setActionBtnRef(el: unknown, index: number): void {
  actionBtnRefs.value[index] = el instanceof HTMLButtonElement ? el : null
}

function updateHoverPill(index: number | null): void {
  hoveredIndex.value = index
  if (index === null) {
    hoverPillStyle.value = { ...hoverPillStyle.value, opacity: "0" }
    return
  }
  const btn = actionBtnRefs.value[index]
  if (!btn) {
    hoverPillStyle.value = { ...hoverPillStyle.value, opacity: "0" }
    return
  }
  hoverPillStyle.value = {
    transform: `translateX(${btn.offsetLeft}px)`,
    width: `${btn.offsetWidth}px`,
    opacity: "1",
  }
}

watch(
  () => islandState.value,
  () => {
    hoveredIndex.value = null
    hoverPillStyle.value = { ...hoverPillStyle.value, opacity: "0" }
    void nextTick()
  },
)

function toggleApplyMode(): void {
  emit("update:applyMode", props.applyMode === "review" ? "immediate" : "review")
}

function stepPrev(): void {
  if (props.proposals.length <= 1) return
  const next = safeProposalIndex.value > 0 ? safeProposalIndex.value - 1 : props.proposals.length - 1
  emit("update:activeProposalIndex", next)
}

function stepNext(): void {
  if (props.proposals.length <= 1) return
  const next = safeProposalIndex.value < props.proposals.length - 1 ? safeProposalIndex.value + 1 : 0
  emit("update:activeProposalIndex", next)
}
</script>

<template>
  <div
    class="aw-island-anchor"
    :class="[
      `aw-island-anchor--${format}`,
      { 'is-dark': isDark, 'is-shifted': drawerOpen },
    ]"
    :data-office-theme="isDark ? 'dark' : 'light'"
  >
    <div
      class="aw-island"
      :class="[`is-${islandState}`, { 'is-running': islandState === 'running' }]"
      :data-state="islandState"
      role="region"
      :aria-label="isZh ? 'Agent 协作栏' : 'Agent collaboration bar'"
      data-testid="workspace-command-dock"
    >
      <Transition name="aw-island-swap" mode="out-in">
        <!-- State 1: Running / Thinking kinetic wave -->
        <div
          v-if="islandState === 'running'"
          key="running"
          class="aw-island__running"
          role="status"
          aria-live="polite"
        >
          <span class="aw-wave" aria-hidden="true">
            <span class="aw-wave__dot" />
            <span class="aw-wave__dot" />
            <span class="aw-wave__dot" />
          </span>
          <span class="aw-island__running-text">
            {{ runningLabel || (isZh ? `正在处理 ${compactAnchor}…` : `Working on ${compactAnchor}…`) }}
          </span>
        </div>

        <!-- State 2: Review morph card (same single capsule, zero double-stack) -->
        <article
          v-else-if="islandState === 'review' && activeProposal"
          key="review"
          class="aw-review"
          role="region"
          :aria-label="isZh ? '待审阅提案' : 'Pending edit proposal'"
          data-testid="workspace-proposal-overlay"
          :data-proposal-id="activeProposal.id"
        >
          <div
            class="aw-review__top"
            :data-testid="`workspace-proposal-${activeProposal.id}`"
          >
            <div class="aw-review__lead">
              <div v-if="proposals.length > 1" class="aw-review__pager">
                <button
                  type="button"
                  class="aw-review__icon-btn"
                  :aria-label="isZh ? '上一条' : 'Previous proposal'"
                  data-testid="workspace-proposal-prev"
                  @click="stepPrev"
                >
                  <OfficeIcon name="chevron-left" :size="12" />
                </button>
                <span class="aw-review__count" data-testid="workspace-pending-count">
                  {{ safeProposalIndex + 1 }}/{{ proposals.length }}
                </span>
                <button
                  type="button"
                  class="aw-review__icon-btn"
                  :aria-label="isZh ? '下一条' : 'Next proposal'"
                  data-testid="workspace-proposal-next"
                  @click="stepNext"
                >
                  <OfficeIcon name="chevron-right" :size="12" />
                </button>
              </div>
              <span v-else class="ds-sr-only" data-testid="workspace-pending-count">1</span>

              <span class="aw-review__title" :title="displaySummary">
                {{ displaySummary }}
              </span>

              <button
                type="button"
                class="aw-review__locate"
                :aria-label="isZh ? '在文档中定位' : 'Locate in document'"
                :title="isZh ? '定位目标' : 'Locate target'"
                data-testid="workspace-proposal-locate"
                @click="emit('locate-proposal', activeProposal)"
              >
                <OfficeIcon name="arrow-up-right" :size="12" />
              </button>
            </div>

            <div class="aw-review__actions">
              <button
                type="button"
                class="aw-review__btn aw-review__btn--ghost"
                data-testid="workspace-proposal-reject"
                @click="emit('reject', activeProposal.id)"
              >
                {{ isZh ? "拒绝" : "Reject" }}
              </button>
              <button
                type="button"
                class="aw-review__btn aw-review__btn--primary"
                data-testid="workspace-proposal-accept"
                @click="emit('accept', activeProposal.id)"
              >
                <OfficeIcon name="check" :size="11" />
                <span>{{ isZh ? "接受" : "Accept" }}</span>
              </button>
            </div>
          </div>

          <div v-if="hasDiff || proposals.length > 1" class="aw-review__sub">
            <div v-if="hasDiff" class="aw-diff">
              <span class="aw-diff__before" :title="activeProposal.beforePreview || ''">
                {{ activeProposal.beforePreview || (isZh ? "空白" : "empty") }}
              </span>
              <span class="aw-diff__arrow" aria-hidden="true">→</span>
              <span class="aw-diff__after" :title="activeProposal.afterPreview || ''">
                {{ activeProposal.afterPreview || (isZh ? "删除" : "removed") }}
              </span>
            </div>

            <div v-if="proposals.length > 1" class="aw-review__bulk">
              <button
                type="button"
                class="aw-review__bulk-btn"
                data-testid="workspace-reject-all"
                @click="emit('reject-all')"
              >
                {{ isZh ? "全拒" : "Reject all" }}
              </button>
              <span class="aw-review__bulk-dot" aria-hidden="true">·</span>
              <button
                type="button"
                class="aw-review__bulk-btn is-accent"
                data-testid="workspace-accept-all"
                @click="emit('accept-all')"
              >
                {{ isZh ? "全收" : "Accept all" }}
              </button>
            </div>
          </div>
        </article>

        <!-- State 3: Inline Feedback Flash with auto-dismiss hairline -->
        <button
          v-else-if="islandState === 'feedback' && toast"
          key="feedback"
          type="button"
          class="aw-feedback"
          :class="`aw-feedback--${toast.tone}`"
          role="status"
          aria-live="polite"
          :title="isZh ? '点击返回命令栏' : 'Click to dismiss'"
          @click="emit('dismiss-toast')"
        >
          <OfficeIcon
            :name="toast.tone === 'error' ? 'x' : 'check'"
            :size="13"
            class="aw-feedback__ico"
          />
          <span class="aw-feedback__title">{{ toast.title }}</span>
          <span v-if="toast.detail" class="aw-feedback__detail">{{ toast.detail }}</span>
          <span class="aw-feedback__progress" aria-hidden="true" />
        </button>

        <!-- State 4: Calm Compact Idle Capsule -->
        <div
          v-else
          key="idle"
          class="aw-idle"
        >
          <button
            type="button"
            class="aw-idle__anchor"
            :title="anchorTitle"
            data-testid="workspace-active-ref"
            @click="emit('locate-reference')"
          >
            <Transition name="aw-tick" mode="out-in">
              <span :key="compactAnchor" class="aw-idle__anchor-text">
                {{ compactAnchor }}
              </span>
            </Transition>
          </button>

          <span class="aw-idle__sep" aria-hidden="true" />

          <div
            ref="actionsWrapRef"
            class="aw-idle__actions"
            role="group"
            :aria-label="isZh ? '快捷操作' : 'Quick actions'"
            @mouseleave="updateHoverPill(null)"
          >
            <span class="aw-idle__hover-pill" :style="hoverPillStyle" aria-hidden="true" />
            <button
              v-for="(action, idx) in actions"
              :key="action.id"
              :ref="(el) => setActionBtnRef(el, idx)"
              type="button"
              class="aw-idle__action"
              :class="{ 'is-hovered': hoveredIndex === idx }"
              :title="action.description"
              :data-testid="`workspace-quick-${action.id}`"
              @mouseenter="updateHoverPill(idx)"
              @focus="updateHoverPill(idx)"
              @blur="updateHoverPill(null)"
              @click="emit('run-action', action)"
            >
              <OfficeIcon :name="action.icon" :size="13" class="aw-idle__action-ico" />
              <span>{{ action.label }}</span>
            </button>
          </div>

          <span class="aw-idle__sep" aria-hidden="true" />

          <button
            type="button"
            class="aw-idle__mode"
            :class="{ 'is-direct': applyMode === 'immediate' }"
            :aria-label="isZh ? '切换审阅或直接应用模式' : 'Toggle Review or Direct mode'"
            :title="applyMode === 'review'
              ? (isZh ? '当前：审阅模式（点击切为直接应用）' : 'Review mode — click for Direct')
              : (isZh ? '当前：直接应用（点击切为审阅模式）' : 'Direct mode — click for Review')"
            data-testid="workspace-apply-mode"
            :data-mode="applyMode"
            @click="toggleApplyMode"
          >
            <Transition name="aw-tick" mode="out-in">
              <span :key="applyMode" class="aw-idle__mode-label">
                {{ applyMode === 'review' ? (isZh ? '审阅' : 'Review') : (isZh ? '直接' : 'Direct') }}
              </span>
            </Transition>
          </button>
        </div>
      </Transition>
    </div>
  </div>
</template>

<style scoped>
.aw-island-anchor {
  bottom: 42px;
  display: flex;
  justify-content: center;
  left: 50%;
  max-width: calc(100% - 24px);
  pointer-events: none;
  position: absolute;
  transform: translateX(-50%);
  transition:
    left var(--dur-base) var(--ease-out-expo),
    right var(--dur-base) var(--ease-out-expo),
    transform var(--dur-base) var(--ease-out-expo);
  z-index: 32;
}

.aw-island-anchor--xlsx {
  bottom: 62px;
}

@media (min-width: 961px) {
  .aw-island-anchor.is-shifted {
    left: auto;
    max-width: calc(100% - 432px);
    right: 416px;
    transform: none;
  }
}

.aw-island {
  backdrop-filter: blur(22px) saturate(1.45);
  -webkit-backdrop-filter: blur(22px) saturate(1.45);
  background: color-mix(in srgb, #fbfbfa 88%, transparent);
  border: 0.5px solid color-mix(in srgb, #18181b 13%, transparent);
  border-radius: 9999px;
  box-shadow:
    0 12px 32px rgb(0 0 0 / 0.10),
    0 2px 8px rgb(0 0 0 / 0.05),
    inset 0 0.5px 0 rgb(255 255 255 / 0.72);
  color: #18181b;
  max-width: 100%;
  overflow: hidden;
  pointer-events: auto;
  position: relative;
  transition:
    border-radius var(--dur-base) var(--ease-spring),
    border-color var(--dur-fast) var(--ease-swift),
    box-shadow var(--dur-base) var(--ease-spring),
    background-color var(--dur-fast) var(--ease-swift);
}

.aw-island-anchor.is-dark .aw-island {
  background: color-mix(in srgb, #16161c 90%, transparent);
  border-color: rgb(255 255 255 / 0.14);
  box-shadow:
    0 16px 40px rgb(0 0 0 / 0.50),
    0 2px 10px rgb(0 0 0 / 0.28),
    inset 0 0.5px 0 rgb(255 255 255 / 0.10);
  color: #f4f4f5;
}

.aw-island.is-review {
  border-color: color-mix(in srgb, var(--ds-accent, #2563eb) 28%, rgb(24 24 27 / 0.14));
  border-radius: 14px;
  width: min(520px, calc(100vw - 28px));
}

.aw-island-anchor.is-dark .aw-island.is-review {
  border-color: color-mix(in srgb, var(--ds-accent, #60a5fa) 34%, rgb(255 255 255 / 0.14));
}

.aw-island.is-running::after {
  animation: aw-sheen 1.4s var(--ease-swift) infinite;
  background: linear-gradient(
    90deg,
    transparent 0%,
    color-mix(in srgb, var(--ds-accent, #2563eb) 55%, transparent) 50%,
    transparent 100%
  );
  bottom: 0;
  content: "";
  height: 1.5px;
  left: 0;
  pointer-events: none;
  position: absolute;
  width: 60%;
}

/* Idle Capsule */
.aw-idle {
  align-items: center;
  display: flex;
  gap: 5px;
  height: 40px;
  padding: 0 6px 0 10px;
  white-space: nowrap;
}

.aw-idle__anchor {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 9999px;
  color: var(--ds-accent, #2563eb);
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11px;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  height: 26px;
  justify-content: center;
  min-width: 28px;
  overflow: hidden;
  padding: 0 6px;
  transition: background-color var(--dur-micro) var(--ease-swift);
}

.aw-idle__anchor:hover {
  background: color-mix(in srgb, var(--ds-accent, #2563eb) 10%, transparent);
}

.aw-idle__anchor-text {
  display: inline-block;
}

.aw-idle__sep {
  background: color-mix(in srgb, #18181b 12%, transparent);
  flex-shrink: 0;
  height: 16px;
  width: 0.5px;
}

.aw-island-anchor.is-dark .aw-idle__sep {
  background: rgb(255 255 255 / 0.14);
}

.aw-idle__actions {
  align-items: center;
  display: flex;
  gap: 2px;
  position: relative;
}

.aw-idle__hover-pill {
  background: color-mix(in srgb, #18181b 6%, transparent);
  border-radius: 9999px;
  bottom: 0;
  height: 28px;
  left: 0;
  margin: auto 0;
  pointer-events: none;
  position: absolute;
  top: 0;
  transform: translateX(0px);
  transform-origin: left center;
  transition:
    transform var(--dur-fast) var(--ease-spring),
    width var(--dur-fast) var(--ease-spring),
    opacity var(--dur-micro) var(--ease-swift);
}

.aw-island-anchor.is-dark .aw-idle__hover-pill {
  background: rgb(255 255 255 / 0.09);
}

.aw-idle__action {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 9999px;
  color: inherit;
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 12px;
  font-weight: 500;
  gap: 5px;
  height: 28px;
  line-height: 1;
  padding: 0 10px;
  position: relative;
  transition:
    color var(--dur-micro) var(--ease-swift),
    transform var(--dur-micro) var(--ease-spring);
  white-space: nowrap;
  z-index: 1;
}

.aw-idle__action:active {
  transform: scale(0.95);
}

.aw-idle__action-ico {
  color: #52525b;
  flex-shrink: 0;
  transition: color var(--dur-micro) var(--ease-swift);
}

.aw-island-anchor.is-dark .aw-idle__action-ico {
  color: #a8a8b3;
}

.aw-idle__action.is-hovered .aw-idle__action-ico,
.aw-idle__action:hover .aw-idle__action-ico {
  color: var(--ds-accent, #2563eb);
}

.aw-idle__mode {
  align-items: center;
  background: color-mix(in srgb, #18181b 6%, transparent);
  border: 0;
  border-radius: 9999px;
  color: #3f3f46;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  font: inherit;
  font-size: 11px;
  font-weight: 550;
  height: 26px;
  justify-content: center;
  min-width: 52px;
  overflow: hidden;
  padding: 0 9px;
  transition:
    background-color var(--dur-fast) var(--ease-spring),
    color var(--dur-fast) var(--ease-spring),
    transform var(--dur-micro) var(--ease-spring);
  white-space: nowrap;
}

.aw-island-anchor.is-dark .aw-idle__mode {
  background: rgb(255 255 255 / 0.09);
  color: #d4d4d8;
}

.aw-idle__mode.is-direct {
  background: #18181b;
  color: #ffffff;
}

.aw-island-anchor.is-dark .aw-idle__mode.is-direct {
  background: #f4f4f5;
  color: #09090b;
}

.aw-idle__mode:hover {
  opacity: 0.9;
}

.aw-idle__mode:active {
  transform: scale(0.95);
}

.aw-idle__mode-label {
  display: inline-block;
}

/* Running State */
.aw-island__running {
  align-items: center;
  display: flex;
  gap: 9px;
  height: 40px;
  padding: 0 16px;
  white-space: nowrap;
}

.aw-wave {
  align-items: center;
  display: inline-flex;
  gap: 3px;
}

.aw-wave__dot {
  animation: aw-wave 1.1s var(--ease-spring) infinite;
  background: var(--ds-accent, #2563eb);
  border-radius: 9999px;
  height: 5px;
  width: 5px;
}

.aw-wave__dot:nth-child(2) {
  animation-delay: 140ms;
}

.aw-wave__dot:nth-child(3) {
  animation-delay: 280ms;
}

.aw-island__running-text {
  font-size: 12px;
  font-weight: 500;
  letter-spacing: -0.01em;
}

/* Review State (compact inline diff card) */
.aw-review {
  display: flex;
  flex-direction: column;
  gap: 7px;
  padding: 9px 11px;
}

.aw-review__top {
  align-items: center;
  display: flex;
  gap: 8px;
  justify-content: space-between;
  min-width: 0;
}

.aw-review__lead {
  align-items: center;
  display: flex;
  flex: 1 1 auto;
  gap: 5px;
  min-width: 0;
}

.aw-review__pager {
  align-items: center;
  background: color-mix(in srgb, #18181b 5%, transparent);
  border-radius: 7px;
  display: inline-flex;
  flex-shrink: 0;
  gap: 1px;
  padding: 1px 2px;
}

.aw-island-anchor.is-dark .aw-review__pager {
  background: rgb(255 255 255 / 0.08);
}

.aw-review__count {
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 10.5px;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  padding: 0 3px;
}

.aw-review__icon-btn,
.aw-review__locate {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 6px;
  color: #52525b;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  height: 22px;
  justify-content: center;
  padding: 0;
  transition:
    background-color var(--dur-micro) var(--ease-swift),
    color var(--dur-micro) var(--ease-swift);
  width: 22px;
}

.aw-island-anchor.is-dark .aw-review__icon-btn,
.aw-island-anchor.is-dark .aw-review__locate {
  color: #a8a8b3;
}

.aw-review__icon-btn:hover,
.aw-review__locate:hover {
  background: color-mix(in srgb, #18181b 7%, transparent);
  color: #18181b;
}

.aw-island-anchor.is-dark .aw-review__icon-btn:hover,
.aw-island-anchor.is-dark .aw-review__locate:hover {
  background: rgb(255 255 255 / 0.1);
  color: #f4f4f5;
}

.aw-review__title {
  font-size: 12.5px;
  font-weight: 600;
  letter-spacing: -0.015em;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-review__actions {
  align-items: center;
  display: inline-flex;
  flex-shrink: 0;
  gap: 5px;
}

.aw-review__btn {
  align-items: center;
  border-radius: 8px;
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 11.5px;
  font-weight: 550;
  gap: 4px;
  height: 26px;
  line-height: 1;
  padding: 0 10px;
  transition:
    background-color var(--dur-micro) var(--ease-spring),
    border-color var(--dur-micro) var(--ease-spring),
    transform var(--dur-micro) var(--ease-spring),
    opacity var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
}

.aw-review__btn:active {
  transform: scale(0.96);
}

.aw-review__btn--ghost {
  background: transparent;
  border: 0.5px solid color-mix(in srgb, #18181b 16%, transparent);
  color: #3f3f46;
}

.aw-island-anchor.is-dark .aw-review__btn--ghost {
  border-color: rgb(255 255 255 / 0.16);
  color: #e4e4e7;
}

.aw-review__btn--ghost:hover {
  background: color-mix(in srgb, #18181b 6%, transparent);
  color: #18181b;
}

.aw-island-anchor.is-dark .aw-review__btn--ghost:hover {
  background: rgb(255 255 255 / 0.08);
  color: #f4f4f5;
}

.aw-review__btn--primary {
  background: #18181b;
  border: 0.5px solid #18181b;
  color: #ffffff;
}

.aw-island-anchor.is-dark .aw-review__btn--primary {
  background: #f4f4f5;
  border-color: #f4f4f5;
  color: #09090b;
}

.aw-review__btn--primary:hover {
  opacity: 0.9;
}

.aw-review__sub {
  align-items: center;
  border-left: 2px solid color-mix(in srgb, var(--ds-accent, #2563eb) 42%, transparent);
  display: flex;
  gap: 10px;
  justify-content: space-between;
  min-width: 0;
  padding-left: 8px;
}

.aw-diff {
  align-items: center;
  display: flex;
  flex: 1 1 auto;
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11px;
  gap: 6px;
  min-width: 0;
}

.aw-diff__before {
  color: #71717a;
  flex: 0 1 46%;
  overflow: hidden;
  text-decoration: line-through;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-island-anchor.is-dark .aw-diff__before {
  color: #a1a1aa;
}

.aw-diff__arrow {
  color: #a1a1aa;
  flex-shrink: 0;
}

.aw-diff__after {
  color: #18181b;
  flex: 0 1 46%;
  font-weight: 500;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-island-anchor.is-dark .aw-diff__after {
  color: #f4f4f5;
}

.aw-review__bulk {
  align-items: center;
  display: inline-flex;
  flex-shrink: 0;
  gap: 4px;
}

.aw-review__bulk-btn {
  background: transparent;
  border: 0;
  color: #71717a;
  cursor: pointer;
  font: inherit;
  font-size: 10.5px;
  font-weight: 500;
  padding: 1px 4px;
  white-space: nowrap;
}

.aw-review__bulk-btn:hover {
  color: #18181b;
}

.aw-island-anchor.is-dark .aw-review__bulk-btn:hover {
  color: #f4f4f5;
}

.aw-review__bulk-btn.is-accent {
  color: var(--ds-accent, #2563eb);
  font-weight: 600;
}

.aw-review__bulk-dot {
  color: #a1a1aa;
  font-size: 10.5px;
}

/* Inline Feedback Flash */
.aw-feedback {
  align-items: center;
  background: transparent;
  border: 0;
  color: inherit;
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 12px;
  gap: 6px;
  height: 36px;
  max-width: min(460px, calc(100vw - 32px));
  overflow: hidden;
  padding: 0 14px;
  position: relative;
  white-space: nowrap;
}

.aw-feedback__ico {
  color: #16a34a;
  flex-shrink: 0;
}

.aw-feedback--error .aw-feedback__ico {
  color: #dc2626;
}

.aw-feedback--neutral .aw-feedback__ico {
  color: var(--ds-accent, #2563eb);
}

.aw-feedback__title {
  font-weight: 550;
}

.aw-feedback__detail {
  color: #71717a;
  overflow: hidden;
  text-overflow: ellipsis;
}

.aw-island-anchor.is-dark .aw-feedback__detail {
  color: #a1a1aa;
}

.aw-feedback__progress {
  animation: aw-progress 2.2s linear forwards;
  background: color-mix(in srgb, var(--ds-accent, #2563eb) 45%, transparent);
  bottom: 0;
  height: 1.5px;
  left: 0;
  position: absolute;
  transform-origin: left center;
  width: 100%;
}

/* Focus rings */
.aw-idle__anchor:focus-visible,
.aw-idle__action:focus-visible,
.aw-idle__mode:focus-visible,
.aw-review__btn:focus-visible,
.aw-review__icon-btn:focus-visible,
.aw-review__locate:focus-visible,
.aw-review__bulk-btn:focus-visible,
.aw-feedback:focus-visible {
  outline: 2px solid var(--ds-accent, #2563eb);
  outline-offset: 1px;
}

/* Transitions & Keyframes */
.aw-island-swap-enter-active {
  transition:
    opacity 190ms var(--ease-out-expo),
    transform 190ms var(--ease-spring);
}

.aw-island-swap-leave-active {
  transition:
    opacity 110ms var(--ease-swift),
    transform 110ms var(--ease-swift);
}

.aw-island-swap-enter-from {
  opacity: 0;
  transform: translateY(5px) scale(0.975);
}

.aw-island-swap-leave-to {
  opacity: 0;
  transform: translateY(-4px) scale(0.98);
}

.aw-tick-enter-active,
.aw-tick-leave-active {
  transition:
    opacity 140ms var(--ease-spring),
    transform 140ms var(--ease-spring);
}

.aw-tick-enter-from {
  opacity: 0;
  transform: translateY(6px);
}

.aw-tick-leave-to {
  opacity: 0;
  transform: translateY(-6px);
}

@keyframes aw-wave {
  0%, 80%, 100% {
    opacity: 0.35;
    transform: translateY(0) scale(0.85);
  }

  40% {
    opacity: 1;
    transform: translateY(-2.5px) scale(1);
  }
}

@keyframes aw-sheen {
  0% {
    transform: translateX(-100%);
  }

  100% {
    transform: translateX(260%);
  }
}

@keyframes aw-progress {
  from {
    transform: scaleX(1);
  }

  to {
    transform: scaleX(0);
  }
}

@media (max-width: 768px) {
  .aw-island-anchor {
    bottom: 40px;
    left: 10px;
    max-width: none;
    right: 10px;
    transform: none;
  }

  .aw-island-anchor--xlsx {
    bottom: 60px;
  }

  .aw-island {
    max-width: 100%;
    width: auto;
  }

  .aw-island.is-review {
    width: 100%;
  }

  .aw-idle {
    gap: 3px;
    overflow-x: auto;
    padding: 0 5px 0 8px;
    scrollbar-width: none;
  }

  .aw-idle::-webkit-scrollbar {
    display: none;
  }

  .aw-idle__action {
    font-size: 11.5px;
    padding: 0 8px;
  }

  .aw-review__top {
    flex-wrap: wrap;
    gap: 6px;
  }

  .aw-review__actions {
    margin-left: auto;
  }
}

@media (prefers-reduced-motion: reduce) {
  .aw-island-anchor,
  .aw-island,
  .aw-idle__hover-pill,
  .aw-island-swap-enter-active,
  .aw-island-swap-leave-active,
  .aw-tick-enter-active,
  .aw-tick-leave-active {
    transition: none;
  }

  .aw-wave__dot,
  .aw-island.is-running::after,
  .aw-feedback__progress {
    animation: none;
  }
}
</style>

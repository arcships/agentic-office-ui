<script setup lang="ts">
import { computed } from "vue"
import type { OfficeEditProposal, OfficeFormat } from "@arcships/office-interaction"
import { OfficeIcon } from "@arcships/vue-ui"
import { humanizeProposalSummary } from "./agent-workspace-types"

const props = defineProps<{
  proposals: readonly OfficeEditProposal[]
  activeIndex: number
  format: OfficeFormat
  drawerOpen?: boolean
  isDark: boolean
  isZh: boolean
}>()

const emit = defineEmits<{
  (e: "update:activeIndex", index: number): void
  (e: "locate", proposal: OfficeEditProposal): void
  (e: "accept", proposalId: string): void
  (e: "reject", proposalId: string): void
  (e: "accept-all"): void
  (e: "reject-all"): void
}>()

const safeIndex = computed(() => {
  if (props.proposals.length === 0) return 0
  return Math.max(0, Math.min(props.activeIndex, props.proposals.length - 1))
})

const activeProposal = computed<OfficeEditProposal | null>(
  () => props.proposals[safeIndex.value] ?? null,
)

const displaySummary = computed(() =>
  activeProposal.value ? humanizeProposalSummary(activeProposal.value, props.isZh) : "",
)

const hasDiff = computed(() =>
  Boolean(activeProposal.value?.beforePreview || activeProposal.value?.afterPreview),
)

const countLabel = computed(() => {
  const total = props.proposals.length
  if (total <= 1) {
    return props.isZh ? "1 项待审阅" : "1 pending"
  }
  return `${safeIndex.value + 1} / ${total}`
})

function stepPrev(): void {
  if (props.proposals.length <= 1) return
  const next = safeIndex.value > 0 ? safeIndex.value - 1 : props.proposals.length - 1
  emit("update:activeIndex", next)
}

function stepNext(): void {
  if (props.proposals.length <= 1) return
  const next = safeIndex.value < props.proposals.length - 1 ? safeIndex.value + 1 : 0
  emit("update:activeIndex", next)
}
</script>

<template>
  <Transition name="site-fade-slide">
    <div
      v-if="activeProposal"
      class="aw-prop-wrap"
      :class="[`aw-prop-wrap--${format}`, { 'is-dark': isDark, 'is-shifted': drawerOpen }]"
      :data-office-theme="isDark ? 'dark' : 'light'"
    >
      <article
        class="aw-prop-card"
        role="region"
        :aria-label="isZh ? '待审阅提案' : 'Pending edit proposal'"
        data-testid="workspace-proposal-overlay"
        :data-proposal-id="activeProposal.id"
      >
        <div
          class="aw-prop-card__row"
          :data-testid="`workspace-proposal-${activeProposal.id}`"
        >
          <div class="aw-prop-card__lead">
            <span class="aw-prop-card__dot" aria-hidden="true" />
            <span class="aw-prop-card__count" data-testid="workspace-pending-count">
              {{ countLabel }}
            </span>

            <div v-if="proposals.length > 1" class="aw-prop-stepper">
              <button
                type="button"
                class="aw-prop-icon-btn"
                :aria-label="isZh ? '上一条提案' : 'Previous proposal'"
                data-testid="workspace-proposal-prev"
                @click="stepPrev"
              >
                <OfficeIcon name="chevron-left" :size="12" />
              </button>
              <button
                type="button"
                class="aw-prop-icon-btn"
                :aria-label="isZh ? '下一条提案' : 'Next proposal'"
                data-testid="workspace-proposal-next"
                @click="stepNext"
              >
                <OfficeIcon name="chevron-right" :size="12" />
              </button>
            </div>

            <span class="aw-prop-card__title" :title="displaySummary">
              {{ displaySummary }}
            </span>

            <button
              type="button"
              class="aw-prop-locate"
              :aria-label="isZh ? '在文档中定位' : 'Locate in document'"
              :title="isZh ? '定位目标' : 'Locate target'"
              data-testid="workspace-proposal-locate"
              @click="emit('locate', activeProposal)"
            >
              <OfficeIcon name="arrow-up-right" :size="12" />
              <span>{{ isZh ? "定位" : "Locate" }}</span>
            </button>
          </div>

          <div class="aw-prop-card__actions">
            <button
              type="button"
              class="aw-prop-btn aw-prop-btn--ghost"
              data-testid="workspace-proposal-reject"
              @click="emit('reject', activeProposal.id)"
            >
              <OfficeIcon name="x" :size="12" />
              <span>{{ isZh ? "拒绝" : "Reject" }}</span>
            </button>
            <button
              type="button"
              class="aw-prop-btn aw-prop-btn--primary"
              data-testid="workspace-proposal-accept"
              @click="emit('accept', activeProposal.id)"
            >
              <OfficeIcon name="check" :size="12" />
              <span>{{ isZh ? "接受" : "Accept" }}</span>
            </button>
          </div>
        </div>

        <div v-if="hasDiff || proposals.length > 1" class="aw-prop-card__sub">
          <div v-if="hasDiff" class="aw-prop-diff">
            <span
              class="aw-prop-diff__before"
              :title="activeProposal.beforePreview || ''"
            >
              {{ activeProposal.beforePreview || (isZh ? "空白" : "empty") }}
            </span>
            <span class="aw-prop-diff__arrow" aria-hidden="true">→</span>
            <span
              class="aw-prop-diff__after"
              :title="activeProposal.afterPreview || ''"
            >
              {{ activeProposal.afterPreview || (isZh ? "删除" : "removed") }}
            </span>
          </div>

          <div v-if="proposals.length > 1" class="aw-prop-bulk">
            <button
              type="button"
              class="aw-prop-bulk__btn"
              data-testid="workspace-reject-all"
              @click="emit('reject-all')"
            >
              {{ isZh ? "全部拒绝" : "Reject all" }}
            </button>
            <span class="aw-prop-bulk__dot" aria-hidden="true">·</span>
            <button
              type="button"
              class="aw-prop-bulk__btn aw-prop-bulk__btn--primary"
              data-testid="workspace-accept-all"
              @click="emit('accept-all')"
            >
              {{ isZh ? "全部接受" : "Accept all" }}
            </button>
          </div>
        </div>
      </article>
    </div>
  </Transition>
</template>

<style scoped>
.aw-prop-wrap {
  bottom: 100px;
  left: 50%;
  max-width: min(760px, calc(100% - 28px));
  pointer-events: none;
  position: absolute;
  transform: translateX(-50%);
  transition:
    left var(--dur-base) var(--ease-out-expo),
    max-width var(--dur-base) var(--ease-out-expo),
    width var(--dur-base) var(--ease-out-expo);
  width: min(720px, calc(100% - 28px));
  z-index: 31;
}

@media (min-width: 961px) {
  .aw-prop-wrap.is-shifted {
    left: auto;
    max-width: min(620px, calc(100% - 432px));
    right: 416px;
    transform: none;
    width: min(620px, calc(100% - 432px));
  }
}

.aw-prop-wrap--xlsx {
  bottom: 120px;
}

.aw-prop-card {
  backdrop-filter: blur(18px) saturate(1.4);
  background: color-mix(in srgb, #ffffff 94%, transparent);
  border: 0.5px solid color-mix(in srgb, var(--ds-accent, #2563eb) 28%, rgb(24 24 27 / 0.14));
  border-radius: 12px;
  box-shadow:
    0 14px 36px rgb(0 0 0 / 0.11),
    0 2px 8px rgb(0 0 0 / 0.05),
    inset 0 0.5px 0 rgb(255 255 255 / 0.7);
  color: #18181b;
  display: flex;
  flex-direction: column;
  gap: 6px;
  padding: 8px 10px;
  pointer-events: auto;
}

.aw-prop-wrap.is-dark .aw-prop-card {
  background: color-mix(in srgb, #16161c 93%, transparent);
  border-color: color-mix(in srgb, var(--ds-accent, #60a5fa) 34%, rgb(255 255 255 / 0.14));
  box-shadow:
    0 18px 42px rgb(0 0 0 / 0.5),
    0 2px 10px rgb(0 0 0 / 0.3),
    inset 0 0.5px 0 rgb(255 255 255 / 0.09);
  color: #f4f4f5;
}

.aw-prop-card__row {
  align-items: center;
  display: flex;
  gap: 10px;
  justify-content: space-between;
  min-width: 0;
}

.aw-prop-card__lead {
  align-items: center;
  display: flex;
  flex: 1 1 auto;
  gap: 7px;
  min-width: 0;
}

.aw-prop-card__dot {
  background: var(--ds-accent, #2563eb);
  border-radius: 9999px;
  flex-shrink: 0;
  height: 7px;
  width: 7px;
}

.aw-prop-card__count {
  background: color-mix(in srgb, var(--ds-accent, #2563eb) 10%, transparent);
  border: 0.5px solid color-mix(in srgb, var(--ds-accent, #2563eb) 24%, transparent);
  border-radius: 9999px;
  color: var(--ds-accent, #2563eb);
  flex-shrink: 0;
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 10.5px;
  font-variant-numeric: tabular-nums;
  font-weight: 600;
  line-height: 1;
  padding: 4px 7px;
  white-space: nowrap;
}

.aw-prop-stepper {
  align-items: center;
  display: inline-flex;
  flex-shrink: 0;
  gap: 1px;
}

.aw-prop-icon-btn {
  align-items: center;
  background: transparent;
  border: 0.5px solid transparent;
  border-radius: 6px;
  color: #52525b;
  cursor: pointer;
  display: inline-flex;
  height: 22px;
  justify-content: center;
  padding: 0;
  width: 22px;
}

.aw-prop-wrap.is-dark .aw-prop-icon-btn {
  color: #a8a8b3;
}

.aw-prop-icon-btn:hover {
  background: rgb(0 0 0 / 0.06);
  color: #18181b;
}

.aw-prop-wrap.is-dark .aw-prop-icon-btn:hover {
  background: rgb(255 255 255 / 0.1);
  color: #f4f4f5;
}

.aw-prop-card__title {
  color: inherit;
  font-size: 12.5px;
  font-weight: 600;
  letter-spacing: -0.01em;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-prop-locate {
  align-items: center;
  background: transparent;
  border: 0;
  border-radius: 6px;
  color: #52525b;
  cursor: pointer;
  display: inline-flex;
  flex-shrink: 0;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  gap: 2px;
  height: 22px;
  padding: 0 5px;
  transition:
    background-color var(--dur-micro) var(--ease-swift),
    color var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
}

.aw-prop-wrap.is-dark .aw-prop-locate {
  color: #a8a8b3;
}

.aw-prop-locate:hover {
  background: rgb(0 0 0 / 0.06);
  color: #18181b;
}

.aw-prop-wrap.is-dark .aw-prop-locate:hover {
  background: rgb(255 255 255 / 0.09);
  color: #f4f4f5;
}

.aw-prop-card__actions {
  align-items: center;
  display: inline-flex;
  flex-shrink: 0;
  gap: 5px;
}

.aw-prop-btn {
  align-items: center;
  border-radius: 7px;
  cursor: pointer;
  display: inline-flex;
  font: inherit;
  font-size: 11.5px;
  font-weight: 550;
  gap: 4px;
  height: 26px;
  line-height: 1;
  padding: 0 9px;
  transition:
    background-color var(--dur-micro) var(--ease-spring),
    border-color var(--dur-micro) var(--ease-spring),
    transform var(--dur-micro) var(--ease-spring),
    opacity var(--dur-micro) var(--ease-swift);
  white-space: nowrap;
}

.aw-prop-btn:active {
  transform: scale(0.97);
}

.aw-prop-btn:focus-visible,
.aw-prop-icon-btn:focus-visible,
.aw-prop-locate:focus-visible,
.aw-prop-bulk__btn:focus-visible {
  outline: 2px solid var(--ds-accent, #2563eb);
  outline-offset: 1px;
}

.aw-prop-btn--ghost {
  background: transparent;
  border: 0.5px solid color-mix(in srgb, #18181b 16%, transparent);
  color: #3f3f46;
}

.aw-prop-wrap.is-dark .aw-prop-btn--ghost {
  border-color: rgb(255 255 255 / 0.16);
  color: #e4e4e7;
}

.aw-prop-btn--ghost:hover {
  background: rgb(220 38 38 / 0.08);
  border-color: rgb(220 38 38 / 0.3);
  color: #b91c1c;
}

.aw-prop-wrap.is-dark .aw-prop-btn--ghost:hover {
  background: rgb(248 113 113 / 0.16);
  border-color: rgb(248 113 113 / 0.38);
  color: #fca5a5;
}

.aw-prop-btn--primary {
  background: #18181b;
  border: 0.5px solid #18181b;
  color: #ffffff;
}

.aw-prop-wrap.is-dark .aw-prop-btn--primary {
  background: #f4f4f5;
  border-color: #f4f4f5;
  color: #09090b;
}

.aw-prop-btn--primary:hover {
  opacity: 0.9;
}

.aw-prop-card__sub {
  align-items: center;
  border-top: 0.5px solid color-mix(in srgb, #18181b 8%, transparent);
  display: flex;
  gap: 10px;
  justify-content: space-between;
  min-width: 0;
  padding-top: 6px;
}

.aw-prop-wrap.is-dark .aw-prop-card__sub {
  border-top-color: rgb(255 255 255 / 0.09);
}

.aw-prop-diff {
  align-items: center;
  display: flex;
  flex: 1 1 auto;
  font-family: var(--ds-font-mono, ui-monospace, SFMono-Regular, Menlo, monospace);
  font-size: 11px;
  gap: 6px;
  line-height: 1.3;
  min-width: 0;
}

.aw-prop-diff__before {
  background: rgb(220 38 38 / 0.08);
  border-radius: 4px;
  color: #991b1b;
  flex: 0 1 46%;
  overflow: hidden;
  padding: 2px 6px;
  text-decoration: line-through;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-prop-wrap.is-dark .aw-prop-diff__before {
  background: rgb(248 113 113 / 0.14);
  color: #fca5a5;
}

.aw-prop-diff__arrow {
  color: #71717a;
  flex-shrink: 0;
}

.aw-prop-diff__after {
  background: rgb(22 163 74 / 0.10);
  border-radius: 4px;
  color: #166534;
  flex: 0 1 46%;
  font-weight: 500;
  overflow: hidden;
  padding: 2px 6px;
  text-overflow: ellipsis;
  white-space: nowrap;
}

.aw-prop-wrap.is-dark .aw-prop-diff__after {
  background: rgb(74 222 128 / 0.14);
  color: #86efac;
}

.aw-prop-bulk {
  align-items: center;
  display: inline-flex;
  flex-shrink: 0;
  gap: 5px;
  margin-left: auto;
}

.aw-prop-bulk__btn {
  background: transparent;
  border: 0;
  border-radius: 5px;
  color: #52525b;
  cursor: pointer;
  font: inherit;
  font-size: 11px;
  font-weight: 500;
  padding: 2px 5px;
  white-space: nowrap;
}

.aw-prop-wrap.is-dark .aw-prop-bulk__btn {
  color: #a8a8b3;
}

.aw-prop-bulk__btn:hover {
  color: #18181b;
}

.aw-prop-wrap.is-dark .aw-prop-bulk__btn:hover {
  color: #f4f4f5;
}

.aw-prop-bulk__btn--primary {
  color: var(--ds-accent, #2563eb);
  font-weight: 600;
}

.aw-prop-bulk__dot {
  color: #a1a1aa;
  font-size: 11px;
}

@media (max-width: 768px) {
  .aw-prop-wrap {
    bottom: 138px;
    left: 10px;
    max-width: none;
    right: 10px;
    transform: none;
    width: auto;
  }

  .aw-prop-wrap--xlsx {
    bottom: 158px;
  }

  .aw-prop-card__row {
    align-items: flex-start;
    flex-wrap: wrap;
    gap: 8px;
  }

  .aw-prop-card__lead {
    flex: 1 1 100%;
  }

  .aw-prop-card__actions {
    margin-left: auto;
  }

  .aw-prop-card__sub {
    flex-wrap: wrap;
  }

  .aw-prop-diff {
    flex: 1 1 100%;
  }
}
</style>

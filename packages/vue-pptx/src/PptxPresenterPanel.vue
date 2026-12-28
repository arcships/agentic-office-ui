<template>
  <aside
    class="pptx-presenter"
    data-testid="pptx-presenter"
    data-pptx-presenter="true"
    :data-presenter-mode="present ? 'present' : 'browse'"
    :aria-label="present ? m.pptx.viewer.notes.presenter : m.pptx.viewer.notes.panel"
  >
    <div v-if="present" class="pptx-presenter__grab-wrap" aria-hidden="true">
      <span class="pptx-presenter__grab" />
    </div>
    <OfficeCard class="pptx-presenter__card">
      <div v-if="present" class="pptx-presenter__head">
        <div class="pptx-presenter__tabs" role="tablist">
          <button
            type="button"
            role="tab"
            :aria-selected="activeTab === 'presenter'"
            class="pptx-presenter__tab"
            :class="{ 'pptx-presenter__tab--active': activeTab === 'presenter' }"
            data-testid="pptx-presenter-tab-main"
            @click="activeTab = 'presenter'"
          >
            <OfficeIcon name="presentation" :size="13" />
            <span>{{ m.pptx.presentHud.presenterTab }}</span>
          </button>
          <button
            type="button"
            role="tab"
            :aria-selected="activeTab === 'shortcuts'"
            class="pptx-presenter__tab"
            :class="{ 'pptx-presenter__tab--active': activeTab === 'shortcuts' }"
            data-testid="pptx-presenter-tab-shortcuts"
            @click="activeTab = 'shortcuts'"
          >
            <OfficeIcon name="keyboard" :size="13" />
            <span>{{ m.pptx.presentHud.shortcutsTab }}</span>
          </button>
        </div>
        <button
          v-if="closable"
          type="button"
          class="pptx-presenter__close"
          :aria-label="m.pptx.presentHud.closePresenter"
          data-testid="pptx-presenter-close"
          @click="emit('close')"
        >
          <OfficeIcon name="x" :size="14" />
        </button>
      </div>

      <template v-if="!present || activeTab === 'presenter'">
        <div v-if="present" class="pptx-presenter__meta">
          <div class="pptx-presenter__sec-head">
            <p class="pptx-presenter__label">{{ m.pptx.viewer.notes.next }}</p>
            <span class="pptx-presenter__tag">
              {{ nextSlide ? formatOfficeMessage(m.pptx.presentHud.nextSlideNumber, { number: nextSlide.number }) : m.pptx.presentHud.endSlide }}
            </span>
          </div>
          <div v-if="nextSlide && session" class="pptx-presenter__next-frame">
            <PptxThumbnail
              class="pptx-presenter__next"
              :session="session"
              :slide="nextSlide"
              :width="thumbnailWidth"
              tabindex="-1"
            />
          </div>
          <span v-else class="pptx-presenter__empty" data-testid="pptx-presenter-last">
            {{ m.pptx.viewer.notes.noNext }}
          </span>

          <div class="pptx-presenter__clock-grid">
            <div class="pptx-presenter__clock-box">
              <small>{{ m.pptx.presentHud.elapsed }}</small>
              <div class="pptx-presenter__timer-row">
                <OfficeIcon name="clock" class="pptx-presenter__timer-icon" />
                <span
                  class="pptx-presenter__timer"
                  data-testid="pptx-presenter-timer"
                  role="timer"
                  :aria-label="m.pptx.viewer.notes.timer"
                >{{ elapsedText }}</span>
              </div>
            </div>
            <span class="pptx-presenter__clock-divider" aria-hidden="true" />
            <div class="pptx-presenter__clock-box">
              <small>{{ m.pptx.presentHud.clock }}</small>
              <strong class="pptx-presenter__wall-clock" data-testid="pptx-presenter-clock">{{ wallClockText }}</strong>
            </div>
          </div>

          <div v-if="hasExternalTimer" class="pptx-presenter__timer-actions">
            <button
              type="button"
              class="pptx-presenter__action-btn"
              data-testid="pptx-presenter-timer-toggle"
              @click="emit('toggleTimer')"
            >
              <OfficeIcon :name="timerRunning ? 'pause' : 'play'" :size="12" />
              <span>{{ timerRunning ? m.pptx.presentHud.pauseTimer : m.pptx.presentHud.resumeTimer }}</span>
            </button>
            <button
              type="button"
              class="pptx-presenter__action-btn"
              data-testid="pptx-presenter-timer-reset"
              @click="emit('resetTimer')"
            >
              <OfficeIcon name="rotate-ccw" :size="12" />
              <span>{{ m.pptx.presentHud.resetTimer }}</span>
            </button>
          </div>
        </div>
        <OfficeSeparator v-if="present" class="pptx-presenter__separator" />
        <div class="pptx-presenter__body" data-testid="pptx-presenter-notes" data-pptx-notes="true">
          <div class="pptx-presenter__sec-head">
            <p class="pptx-presenter__label">{{ m.pptx.viewer.notes.title }}</p>
            <div class="pptx-presenter__font-step">
              <button
                type="button"
                class="pptx-presenter__step-btn"
                :aria-label="m.pptx.presentHud.decNotesFont"
                data-testid="pptx-notes-font-dec"
                @click="decreaseNotesFont"
              >
                <OfficeIcon name="minus" :size="11" />
              </button>
              <span class="pptx-presenter__step-val">{{ Math.round(notesFontSize) }}</span>
              <button
                type="button"
                class="pptx-presenter__step-btn"
                :aria-label="m.pptx.presentHud.incNotesFont"
                data-testid="pptx-notes-font-inc"
                @click="increaseNotesFont"
              >
                <OfficeIcon name="plus" :size="11" />
              </button>
            </div>
          </div>
          <OfficeScrollArea class="pptx-presenter__scroll">
            <slot name="notes" :notes="notesText" :slide="slide?.index ?? 0">
              <p
                v-for="(paragraph, index) in paragraphs"
                :key="index"
                class="pptx-presenter__paragraph"
                :style="notesStyle"
                data-testid="pptx-presenter-paragraph"
              >{{ paragraph }}</p>
              <p v-if="paragraphs.length === 0" class="pptx-presenter__empty" data-testid="pptx-presenter-empty">
                {{ m.pptx.viewer.notes.empty }}
              </p>
            </slot>
          </OfficeScrollArea>
        </div>
      </template>

      <div v-else class="pptx-presenter__shortcuts" data-testid="pptx-presenter-shortcuts">
        <div class="pptx-presenter__meta">
          <p class="pptx-presenter__label">{{ m.pptx.presentHud.playback }}</p>
          <div class="pptx-presenter__kv">
            <span>{{ m.pptx.presentHud.status }}</span>
            <strong>{{ statusLabel || m.pptx.presentHud.ready }}</strong>
          </div>
          <div v-if="strokeCount !== undefined" class="pptx-presenter__kv">
            <span>{{ m.pptx.presentHud.inkStrokes }}</span>
            <strong>{{ strokeCount }}</strong>
          </div>
        </div>
        <OfficeSeparator class="pptx-presenter__separator" />
        <div class="pptx-presenter__shortcut-list">
          <p class="pptx-presenter__label">{{ m.pptx.presentHud.keyboardShortcuts }}</p>
          <div v-for="item in shortcuts" :key="item.key" class="pptx-presenter__shortcut-row">
            <kbd class="pptx-presenter__kbd">{{ item.key }}</kbd>
            <span>{{ item.desc }}</span>
          </div>
        </div>
      </div>
    </OfficeCard>
  </aside>
</template>

<script setup lang="ts">
import { computed, ref } from "vue"
import { formatOfficeMessage } from "@arcships/office-interaction"
import type { PptxSlideInfo } from "@arcships/pptx-core"
import type { PptxPreviewSession } from "@arcships/pptx-core/browser"
import {
  OfficeCard,
  OfficeIcon,
  OfficeScrollArea,
  OfficeSeparator,
} from "@arcships/vue-ui"
import { usePptxMessages } from "./i18n"
import PptxThumbnail from "./PptxThumbnail.vue"
import { formatPptxPresenterElapsed, usePptxPresenterClock } from "./composables/presenter-clock"

const props = withDefaults(defineProps<{
  session: PptxPreviewSession | null
  slide?: PptxSlideInfo | null
  nextSlide?: PptxSlideInfo | null
  /** Presenter rail: adds the next-slide preview and the elapsed-time readout. */
  present?: boolean
  /** Runs the elapsed-time clock; false keeps it at `00:00`. */
  running?: boolean
  thumbnailWidth?: number
  /** Controlled elapsed milliseconds from `PptxViewer` (avoids duplicate intervals). */
  elapsedMs?: number
  /** Baseline epoch ms used to derive the wall clock without an extra timer. */
  startedAtMs?: number
  /** Whether the shared timer is running (unpaused). */
  timerRunning?: boolean
  /** Human-readable playback status shown in the shortcuts tab. */
  statusLabel?: string
  /** Ink annotation count for the active slide. */
  strokeCount?: number
  /** Shows a close button in present mode. */
  closable?: boolean
}>(), {
  slide: null,
  nextSlide: null,
  present: false,
  running: false,
  thumbnailWidth: 220,
  elapsedMs: undefined,
  startedAtMs: undefined,
  timerRunning: true,
  statusLabel: undefined,
  strokeCount: undefined,
  closable: false,
})

const emit = defineEmits<{
  toggleTimer: []
  resetTimer: []
  close: []
}>()

const m = usePptxMessages()

const activeTab = ref<"presenter" | "shortcuts">("presenter")
const notesFontSize = ref(14)

const hasExternalTimer = computed(() => props.elapsedMs !== undefined)
const localElapsed = usePptxPresenterClock(
  () => props.present && props.running && props.elapsedMs === undefined,
)
const resolvedElapsedMs = computed(() => props.elapsedMs ?? localElapsed.value)
const elapsedText = computed(() => formatPptxPresenterElapsed(resolvedElapsedMs.value))

const initialClockBaseMs = Date.now()
const wallClockText = computed(() => {
  const base = props.startedAtMs ?? initialClockBaseMs
  const now = new Date(base + Math.max(0, resolvedElapsedMs.value))
  const hh = String(now.getHours()).padStart(2, "0")
  const mm = String(now.getMinutes()).padStart(2, "0")
  return `${hh}:${mm}`
})

const notesText = computed(() => props.slide?.notes ?? "")
/** One paragraph per line, matching how notes are stored on the slide info. */
const paragraphs = computed(() => notesText.value.split("\n").filter((line) => line.trim().length > 0))
const notesStyle = computed(() => ({ fontSize: `${notesFontSize.value}px` }))

function decreaseNotesFont(): void {
  notesFontSize.value = Math.max(12, notesFontSize.value - 1)
}

function increaseNotesFont(): void {
  notesFontSize.value = Math.min(22, notesFontSize.value + 1)
}

const shortcuts = computed(() => [
  { key: "← / →", desc: m.value.pptx.presentHud.shortcutNav },
  { key: "Space", desc: m.value.pptx.presentHud.shortcutAdvance },
  { key: "L", desc: m.value.pptx.presentHud.shortcutLaser },
  { key: "P", desc: m.value.pptx.presentHud.shortcutPen },
  { key: "B / W", desc: m.value.pptx.presentHud.shortcutCurtain },
  { key: "G", desc: m.value.pptx.presentHud.shortcutGrid },
  { key: "Esc", desc: m.value.pptx.presentHud.shortcutEsc },
])
</script>

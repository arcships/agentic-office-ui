<template>
  <div
    v-if="positioned.length > 0 || composer"
    class="docx-tracked-change-gutter"
    :data-office-theme="documentTheme"
    data-office-density="comfortable"
    :class="{
      'docx-tracked-change-gutter--drawer': drawerMode,
      'docx-tracked-change-gutter--drawer-closed': drawerMode && !drawerOpen,
    }"
    data-docx-thumbnail-exclude="true"
    data-docx-annotation-gutter="true"
    :data-docx-annotation-gutter-mode="drawerMode ? 'drawer' : 'column'"
    :data-docx-annotation-drawer-open="drawerMode ? String(drawerOpen) : undefined"
    :data-docx-gutter-card-count="positioned.length"
    :data-docx-gutter-zoom="zoomFactor"
    :style="paneStyle"
    @scroll.passive="onGutterScroll"
  >
    <!--
      Narrow viewports have no room for a column beside the paper, so the pane
      becomes an overlay drawer with a tab: the paper keeps the full viewport
      width and the cards slide over its right edge when opened.
    -->
    <button
      v-if="drawerMode"
      type="button"
      class="docx-gutter-drawer-tab"
      data-docx-gutter-drawer-tab="true"
      :aria-expanded="drawerOpen ? 'true' : 'false'"
      :title="drawerOpen ? m.docx.gutter.hideComments : m.docx.gutter.showComments"
      @click.stop="toggleDrawer"
      @keydown.stop
    >
      <span class="docx-gutter-drawer-tab-count">{{ positioned.length }}</span>
      <span class="docx-gutter-drawer-tab-label">{{ drawerOpen ? m.docx.gutter.comments : "" }}</span>
    </button>
    <OfficeCard
      v-for="entry of visibleCards"
      :key="entry.annotation.id"
      :ref="(element) => registerCardElement(entry.annotation.id, cardElement(element))"
      class="docx-gutter-card"
      :class="cardWrapperClasses(entry)"
      :style="cardStyle(entry)"
      :data-docx-gutter-card-id="entry.annotation.id"
      :data-docx-gutter-card-index="entry.annotation.ordinal"
      :data-docx-gutter-anchor-y="entry.anchorY"
      :data-docx-gutter-card-top="entry.top"
      :data-docx-tracked-change-kind="entry.annotation.trackedChange?.kind"
      :data-docx-gutter-balloon="gutterBalloonFlag(entry)"
      role="button"
      tabindex="0"
      @click="emit('activate', entry.annotation.id)"
      @keydown.enter.prevent="emit('activate', entry.annotation.id)"
      @keydown.space.prevent="emit('activate', entry.annotation.id)"
    >
      <!--
        A host that provides `render-comment-card` / `render-tracked-change-card`
        replaces the card body; the positioned wrapper, activation, measurement
        and drawer visibility stay owned by this pane so cards keep anchoring.
      -->
      <HostCard
        v-if="customCards[entry.annotation.id]"
        v-bind="customCards[entry.annotation.id]"
      />
      <template v-else>
        <div class="docx-gutter-card-header">
          <div class="docx-gutter-card-meta-wrap">
            <span
              v-if="entry.annotation.comment && entry.annotation.ordinal !== undefined"
              class="docx-gutter-card-index"
              :style="{ backgroundColor: accentColor(entry) }"
              aria-hidden="true"
            >{{ entry.annotation.ordinal }}</span>
            <div class="docx-gutter-card-meta">
              <span class="docx-gutter-card-author">{{ authorOf(entry) || m.docx.gutter.unknownAuthor }}</span>
              <span v-if="dateOf(entry)" class="docx-gutter-card-date">{{ formatDate(dateOf(entry)) }}</span>
            </div>
          </div>
          <span class="docx-gutter-card-badge" :class="badgeTone(entry)">{{ cardBadgeLabel(entry) }}</span>
        </div>
        <div
          v-if="entry.annotation.comment?.anchorText"
          class="docx-gutter-card-anchor"
          :title="entry.annotation.comment.anchorText"
        >{{ entry.annotation.comment.anchorText }}</div>
        <div class="docx-gutter-card-text">
          {{ cardText(entry) }}
        </div>
        <div
          v-if="canDecide(entry)"
          class="docx-gutter-card-actions"
          @click.stop
          @keydown.enter.stop
          @keydown.space.stop
        >
          <button
            type="button"
            class="docx-gutter-card-action docx-gutter-card-action--accept"
            data-testid="docx-gutter-accept"
            :title="m.docx.gutter.acceptTitle"
            @click.stop="emit('decide', entry.annotation.id, 'accept')"
          >
            ✓ {{ m.docx.gutter.accept }}
          </button>
          <button
            type="button"
            class="docx-gutter-card-action docx-gutter-card-action--reject"
            data-testid="docx-gutter-reject"
            :title="m.docx.gutter.rejectTitle"
            @click.stop="emit('decide', entry.annotation.id, 'reject')"
          >
            ✕ {{ m.docx.gutter.reject }}
          </button>
        </div>
        <div
          v-if="commentActions && entry.annotation.comment"
          class="docx-gutter-card-actions"
          @click.stop
          @keydown.enter.stop
          @keydown.space.stop
        >
          <button
            type="button"
            class="docx-gutter-card-action docx-gutter-card-action--comment"
            data-testid="docx-gutter-comment-reply"
            :title="m.docx.gutter.replyTitle"
            @click.stop="emit('reply', entry.annotation.comment.commentId)"
          >
            {{ m.docx.gutter.reply }}
          </button>
          <button
            v-if="isThreadRoot(entry)"
            type="button"
            class="docx-gutter-card-action docx-gutter-card-action--comment"
            data-testid="docx-gutter-comment-resolve"
            :title="entry.annotation.comment.resolved ? m.docx.gutter.reopenTitle : m.docx.gutter.resolveTitle"
            @click.stop="emit('resolve', entry.annotation.comment.commentId, !entry.annotation.comment.resolved)"
          >
            {{ entry.annotation.comment.resolved ? m.docx.gutter.reopen : m.docx.gutter.resolve }}
          </button>
          <button
            type="button"
            class="docx-gutter-card-action docx-gutter-card-action--comment"
            data-testid="docx-gutter-comment-delete"
            :title="m.docx.gutter.deleteTitle"
            @click.stop="emit('delete', entry.annotation.comment.commentId)"
          >
            {{ m.docx.gutter.delete }}
          </button>
        </div>
        <!--
          The reply editor lives inside the card it replies to, so the new text
          appears in the thread instead of a detached dialog.
        -->
        <div
          v-if="replyComposerFor(entry)"
          class="docx-gutter-card-composer"
          data-testid="docx-gutter-comment-composer"
          :data-docx-comment-composer-mode="composerMode"
          @click.stop
          @keydown.enter.stop
          @keydown.space.stop
        >
          <div class="docx-gutter-card-composer-title">
            {{ m.docx.gutter.composerReplyTitle }}
          </div>
          <textarea
            class="docx-gutter-card-composer-input"
            data-testid="docx-gutter-comment-composer-input"
            :aria-label="m.docx.gutter.composerReplyPlaceholder"
            :placeholder="m.docx.gutter.composerReplyPlaceholder"
            :value="draft"
            rows="2"
            @input="onComposerInput"
          />
          <div class="docx-gutter-card-actions">
            <button
              type="button"
              class="docx-gutter-card-action docx-gutter-card-action--comment"
              data-testid="docx-gutter-comment-composer-submit"
              @click.stop="submitComposer"
            >
              {{ m.docx.gutter.composerSubmit }}
            </button>
            <button
              type="button"
              class="docx-gutter-card-action"
              data-testid="docx-gutter-comment-composer-cancel"
              @click.stop="cancelComposer"
            >
              {{ m.docx.gutter.composerCancel }}
            </button>
          </div>
        </div>
      </template>
    </OfficeCard>

    <!--
      A new comment has no gutter card yet, so its editor sits at the top of
      the pane until the comment is submitted.
    -->
    <div
      v-if="composer && composer.mode === 'new' && (!drawerMode || drawerOpen)"
      class="docx-gutter-card docx-gutter-card--comment docx-gutter-card--composer"
      data-testid="docx-gutter-comment-composer"
      :data-docx-comment-composer-mode="composerMode"
      @click.stop
      @keydown.enter.stop
      @keydown.space.stop
    >
      <div class="docx-gutter-card-header">
        <span class="docx-gutter-card-type">{{ m.docx.gutter.composerTitle }}</span>
      </div>
      <textarea
        class="docx-gutter-card-composer-input"
        data-testid="docx-gutter-comment-composer-input"
        :aria-label="m.docx.gutter.composerPlaceholder"
        :placeholder="m.docx.gutter.composerPlaceholder"
        :value="draft"
        rows="3"
        @input="onComposerInput"
      />
      <div class="docx-gutter-card-actions">
        <button
          type="button"
          class="docx-gutter-card-action docx-gutter-card-action--comment"
          data-testid="docx-gutter-comment-composer-submit"
          @click.stop="submitComposer"
        >
          {{ m.docx.gutter.composerSubmit }}
        </button>
        <button
          type="button"
          class="docx-gutter-card-action"
          data-testid="docx-gutter-comment-composer-cancel"
          @click.stop="cancelComposer"
        >
          {{ m.docx.gutter.composerCancel }}
        </button>
      </div>
    </div>
    <div
      v-if="gutterScrollHeightPx > 0"
      class="docx-gutter-scroll-spacer"
      :style="{ height: `${gutterScrollHeightPx}px` }"
      aria-hidden="true"
    />
  </div>
</template>

<script setup lang="ts">
import { computed, defineComponent, nextTick, onMounted, onUnmounted, ref, watch } from "vue"
import type { PropType, VNodeChild } from "vue"
import {
  commentAccentColor,
  trackedChangeAccentColor,
  trackedChangeUsesGutterBalloon,
  type DocxCommentCardRenderProps,
  type DocxDocumentTheme,
  type DocxTrackedChange,
  type DocxTrackedChangeCardRenderProps,
  type PositionedGutterAnnotation,
} from "@arcships/docx-core"
import {
  annotationGutterCardTopPx,
  annotationGutterDrawerPaneStyle,
  annotationGutterPaneStyle,
} from "./gutter-metrics"
import { formatOfficeDate } from "@arcships/office-interaction"
import { OfficeCard } from "@arcships/vue-ui"
import { useDocxLocale, useDocxMessages } from "../i18n"

// ── Props ──────────────────────────────────────────────────────────
const props = withDefaults(
  defineProps<{
    /** Cards placed against their anchors, in document order. */
    positioned: readonly PositionedGutterAnnotation[]
    /** Viewer zoom factor of the page subtree this pane lives in. */
    zoomFactor: number
    /** Page height in page space, used to size the pane. */
    pageHeightPx: number
    /** Page width in page space, used to place the narrow drawer. */
    pageWidthPx?: number
    /** Viewer viewport width, used to keep the drawer inside the viewport. */
    viewportWidthPx?: number
    documentTheme?: DocxDocumentTheme
    activeAnnotationId?: string
    /** True when the host can accept/reject revisions on the cards. */
    decidable?: boolean
    /** Render as an overlay drawer instead of a column beside the paper. */
    drawerMode?: boolean
    /** True when the host can reply to, resolve and delete comments. */
    commentActions?: boolean
    /** Open inline comment editor rendered by this pane. */
    composer?: { mode: "new" | "reply"; commentId?: number }
    /** Zero-based page index these cards belong to. */
    pageIndex?: number
    /**
     * Host renderer that replaces every comment card body. The pane keeps the
     * positioned wrapper, activation and measurement.
     */
    renderCommentCard?: (props: DocxCommentCardRenderProps) => unknown
    /** Host renderer that replaces every tracked-change card body. */
    renderTrackedChangeCard?: (
      props: DocxTrackedChangeCardRenderProps
    ) => unknown
  }>(),
  {
    zoomFactor: 1,
    pageHeightPx: 0,
    pageWidthPx: 0,
    viewportWidthPx: 0,
    documentTheme: "light" as DocxDocumentTheme,
    decidable: false,
    drawerMode: false,
    commentActions: false,
    composer: undefined,
    pageIndex: 0,
    renderCommentCard: undefined,
    renderTrackedChangeCard: undefined,
  }
)

const emit = defineEmits<{
  activate: [annotationId: string]
  cardHeight: [annotationId: string, heightPx: number]
  scroll: [scrollTopPx: number]
  decide: [annotationId: string, decision: "accept" | "reject"]
  reply: [commentId: number]
  resolve: [commentId: number, resolved: boolean]
  delete: [commentId: number]
  composerSubmit: [text: string]
  composerCancel: []
}>()
const m = useDocxMessages()
const locale = useDocxLocale()

// ── Host-rendered cards ────────────────────────────────────────────
// A host may replace the body of comment and tracked-change cards. The card
// wrapper below still owns positioning, activation, measurement and drawer
// visibility, so custom cards line up with the same anchors as the defaults.
type HostCardRenderer =
  | ((props: DocxCommentCardRenderProps) => unknown)
  | ((props: DocxTrackedChangeCardRenderProps) => unknown)

interface HostCardEntry {
  render: HostCardRenderer
  renderProps: DocxCommentCardRenderProps | DocxTrackedChangeCardRenderProps
}

const HostCard = defineComponent({
  name: "DocxGutterHostCard",
  props: {
    render: {
      type: Function as PropType<HostCardRenderer>,
      required: true,
    },
    renderProps: {
      type: Object as PropType<
        DocxCommentCardRenderProps | DocxTrackedChangeCardRenderProps
      >,
      required: true,
    },
  },
  setup(card) {
    return () =>
      (card.render as unknown as (props: unknown) => VNodeChild)(
        card.renderProps
      )
  },
})

/** Positioning style handed to host cards; the pane already applies it. */
function cardRenderStyle(
  entry: PositionedGutterAnnotation
): Record<string, string | number | undefined> {
  return {
    position: "absolute",
    left: 0,
    right: 0,
    top: `${annotationGutterCardTopPx(entry.top, props.zoomFactor)}px`,
  }
}

function hostCardFor(entry: PositionedGutterAnnotation): HostCardEntry | undefined {
  const comment = entry.annotation.comment
  if (comment && props.renderCommentCard) {
    return {
      render: props.renderCommentCard,
      renderProps: {
        comment,
        snippet: cardText(entry),
        formattedDate: formatDate(comment.date) || undefined,
        accentColor: accentColor(entry),
        documentTheme: props.documentTheme,
        pageIndex: props.pageIndex,
        style: cardRenderStyle(entry),
        canModify: props.commentActions,
        activate: () => emit("activate", entry.annotation.id),
        setResolved: (resolved: boolean) => {
          if (!props.commentActions) return
          emit("resolve", comment.commentId, resolved)
        },
      } satisfies DocxCommentCardRenderProps,
    }
  }

  const change = entry.annotation.trackedChange
  if (change && props.renderTrackedChangeCard) {
    return {
      render: props.renderTrackedChangeCard,
      renderProps: {
        change,
        kindLabel: changeLabel(change),
        snippet: cardText(entry),
        formattedDate: formatDate(change.date) || undefined,
        accentColor: accentColor(entry),
        documentTheme: props.documentTheme,
        pageIndex: props.pageIndex,
        style: cardRenderStyle(entry),
        canDecide: canDecide(entry),
        activate: () => emit("activate", entry.annotation.id),
        accept: () => {
          if (!canDecide(entry)) return
          emit("decide", entry.annotation.id, "accept")
        },
        reject: () => {
          if (!canDecide(entry)) return
          emit("decide", entry.annotation.id, "reject")
        },
      } satisfies DocxTrackedChangeCardRenderProps,
    }
  }

  return undefined
}

const customCards = computed(() => {
  const cards: Record<string, HostCardEntry> = {}
  for (const entry of visibleCards.value) {
    const card = hostCardFor(entry)
    if (card) cards[entry.annotation.id] = card
  }
  return cards
})

// ── Revision decisions ─────────────────────────────────────────────
// Only tracked-change cards expose decisions; comment cards stay activate-only.
function canDecide(entry: PositionedGutterAnnotation): boolean {
  return props.decidable && Boolean(entry.annotation.trackedChange)
}

// ── Comment actions & inline editor ────────────────────────────────
// Resolving is a thread-level action, so only the root card offers it; every
// comment in the thread can be replied to (and deleted individually).
function isThreadRoot(entry: PositionedGutterAnnotation): boolean {
  const comment = entry.annotation.comment
  return Boolean(comment) && comment?.parentId === undefined
}

function replyComposerFor(entry: PositionedGutterAnnotation): boolean {
  return (
    props.composer?.mode === "reply" &&
    props.composer.commentId !== undefined &&
    props.composer.commentId === entry.annotation.comment?.commentId
  )
}

const composerMode = computed(() => props.composer?.mode ?? "")

/** Draft text belongs to the open editor, so it resets when the editor moves. */
const draft = ref("")
watch(
  () => [props.composer?.mode, props.composer?.commentId] as const,
  () => {
    draft.value = ""
  }
)

function onComposerInput(event: Event): void {
  draft.value = (event.target as HTMLTextAreaElement | null)?.value ?? ""
}

function submitComposer(): void {
  if (draft.value.trim().length === 0) {
    return
  }
  emit("composerSubmit", draft.value)
}

function cancelComposer(): void {
  draft.value = ""
  emit("composerCancel")
}

// ── Pane geometry ──────────────────────────────────────────────────
// Counter-scaled so the pane keeps Word's fixed annotation-pane metrics at
// every zoom level instead of shrinking/growing with the paper.
const drawerOpen = ref(true)

const paneStyle = computed(() =>
  props.drawerMode
    ? annotationGutterDrawerPaneStyle(
        props.zoomFactor,
        props.pageHeightPx,
        drawerOpen.value,
        props.pageWidthPx,
        props.viewportWidthPx
      )
    : annotationGutterPaneStyle(props.zoomFactor, props.pageHeightPx)
)

// A closed drawer keeps the tab clickable and hides the cards entirely, so the
// paper underneath stays usable.
const visibleCards = computed(() =>
  props.drawerMode && !drawerOpen.value ? [] : props.positioned
)

function toggleDrawer(): void {
  drawerOpen.value = !drawerOpen.value
}

watch(
  () => props.drawerMode,
  () => {
    drawerOpen.value = true
  }
)

function onGutterScroll(event: Event): void {
  const target = event.target as HTMLElement | null
  emit("scroll", target?.scrollTop ?? 0)
}

const gutterScrollHeightPx = computed(() => {
  if (visibleCards.value.length === 0) return 0
  let maxBottomPx = 0
  for (const entry of visibleCards.value) {
    const topPx = annotationGutterCardTopPx(entry.top, props.zoomFactor)
    const heightPx = Math.round(entry.heightPx * props.zoomFactor)
    const bottomPx = topPx + heightPx
    if (bottomPx > maxBottomPx) {
      maxBottomPx = bottomPx
    }
  }
  return maxBottomPx > 0 ? maxBottomPx + 12 : 0
})

function cardStyle(entry: PositionedGutterAnnotation): Record<string, string> {
  const style: Record<string, string> = {
    top: `${annotationGutterCardTopPx(entry.top, props.zoomFactor)}px`,
  }
  if (entry.annotation.comment && !entry.annotation.comment.resolved) {
    style.borderLeftColor = accentColor(entry)
  }
  return style
}

// ── Card content ───────────────────────────────────────────────────
function changeLabel(change: DocxTrackedChange): string {
  switch (change.kind) {
    case "insertion":
      return m.value.docx.trackedChange.inserted
    case "deletion":
      return m.value.docx.trackedChange.deleted
    case "move-from":
      return m.value.docx.trackedChange.movedFrom
    case "move-to":
      return m.value.docx.trackedChange.movedTo
    case "format-change":
      return m.value.docx.trackedChange.format
    case "paragraph-format-change":
      return m.value.docx.trackedChange.paragraphFormatting
    case "table-format-change":
      return m.value.docx.trackedChange.tableFormatting
    case "row-format-change":
      return m.value.docx.trackedChange.rowFormatting
    case "cell-format-change":
      return m.value.docx.trackedChange.cellFormatting
    default:
      return change.kind
  }
}

function accentColor(entry: PositionedGutterAnnotation): string {
  if (entry.annotation.comment) {
    return commentAccentColor(
      props.documentTheme,
      entry.annotation.comment.commentId
    )
  }

  return entry.annotation.trackedChange
    ? trackedChangeAccentColor(entry.annotation.trackedChange.kind, props.documentTheme)
    : "#9ca3af"
}

function cardWrapperClasses(entry: PositionedGutterAnnotation): string {
  const classes = [...cardClasses(entry)]
  if (customCards.value[entry.annotation.id]) {
    classes.push("docx-gutter-card--host")
  }
  if (replyComposerFor(entry)) {
    classes.push("docx-gutter-card--with-composer")
  }
  return classes.join(" ")
}

function cardClasses(entry: PositionedGutterAnnotation): string[] {
  const classes = ["docx-gutter-card--annotation"]
  if (entry.annotation.comment) {
    classes.push("docx-gutter-card--comment")
    if (entry.annotation.comment.resolved) {
      classes.push("docx-gutter-card--resolved")
    }
  }

  const change = entry.annotation.trackedChange
  if (change) {
    switch (change.kind) {
      case "insertion":
        classes.push("docx-gutter-card--insertion")
        break
      case "deletion":
        classes.push("docx-gutter-card--deletion")
        break
      case "move-from":
      case "move-to":
        classes.push("docx-gutter-card--move")
        break
      case "format-change":
      case "paragraph-format-change":
      case "table-format-change":
      case "row-format-change":
      case "cell-format-change":
        classes.push("docx-gutter-card--format")
        break
      default:
        break
    }
  }

  if (props.activeAnnotationId === entry.annotation.id) {
    classes.push("docx-gutter-card--active")
  }

  return classes
}

function cardTypeLabel(entry: PositionedGutterAnnotation): string {
  if (entry.annotation.comment) {
    return m.value.docx.trackedChange.comment
  }

  const change = entry.annotation.trackedChange
  return change ? changeLabel(change) : m.value.docx.trackedChange.annotation
}

function cardBadgeLabel(entry: PositionedGutterAnnotation): string {
  const comment = entry.annotation.comment
  if (comment) {
    if (comment.resolved) return m.value.docx.trackedChange.resolved
    if (comment.parentId !== undefined) return m.value.docx.gutter.reply
    return m.value.docx.trackedChange.comment
  }

  const change = entry.annotation.trackedChange
  switch (change?.kind) {
    case "insertion":
      return m.value.docx.trackedChange.inserted
    case "deletion":
      return m.value.docx.trackedChange.removed
    case "move-from":
      return m.value.docx.trackedChange.movedFrom
    case "move-to":
      return m.value.docx.trackedChange.movedTo
    case "format-change":
    case "paragraph-format-change":
    case "table-format-change":
    case "row-format-change":
    case "cell-format-change":
      return m.value.docx.trackedChange.format
    default:
      return cardTypeLabel(entry)
  }
}

function badgeTone(entry: PositionedGutterAnnotation): string {
  const comment = entry.annotation.comment
  if (comment) {
    return comment.resolved
      ? "docx-gutter-card-badge--secondary"
      : "docx-gutter-card-badge--info"
  }

  switch (entry.annotation.trackedChange?.kind) {
    case "insertion":
    case "move-to":
      return "docx-gutter-card-badge--success"
    case "deletion":
    case "move-from":
      return "docx-gutter-card-badge--error"
    default:
      return "docx-gutter-card-badge--warning"
  }
}

function gutterBalloonFlag(entry: PositionedGutterAnnotation): string | undefined {
  const change = entry.annotation.trackedChange
  return change
    ? trackedChangeUsesGutterBalloon(change)
      ? "true"
      : "false"
    : undefined
}

function authorOf(entry: PositionedGutterAnnotation): string {
  return (
    entry.annotation.comment?.author ??
    entry.annotation.trackedChange?.author ??
    ""
  )
}

function cardText(entry: PositionedGutterAnnotation): string {
  return (
    entry.annotation.comment?.text ??
    entry.annotation.trackedChange?.text ??
    ""
  )
}

function dateOf(entry: PositionedGutterAnnotation): string | undefined {
  return (
    entry.annotation.comment?.date ?? entry.annotation.trackedChange?.date
  )
}

function formatDate(dateStr?: string): string {
  if (!dateStr) return ""
  return formatOfficeDate(dateStr, locale.value) || dateStr
}

// ── Card measurement ───────────────────────────────────────────────
// Cards are counter-scaled, so `offsetHeight` (layout px) equals their screen
// height; the layout pipeline converts it back to page space.
const cardElements = new Map<string, HTMLElement>()
let cardResizeObserver: ResizeObserver | undefined

function isMeasurableElement(element: unknown): element is HTMLElement {
  return (
    typeof element === "object" &&
    element !== null &&
    typeof (element as HTMLElement).offsetHeight === "number"
  )
}

function ensureCardResizeObserver(): ResizeObserver | undefined {
  if (cardResizeObserver || typeof ResizeObserver !== "function") {
    return cardResizeObserver
  }
  cardResizeObserver = new ResizeObserver((entries) => {
    for (const entry of entries) {
      const target = entry.target as HTMLElement
      const id = target.dataset?.docxGutterCardId
      if (id && target.offsetHeight > 0) {
        emit("cardHeight", id, target.offsetHeight)
      }
    }
  })
  return cardResizeObserver
}

function registerCardElement(annotationId: string, element: unknown): void {
  const previous = cardElements.get(annotationId)
  if (previous && previous !== element) {
    cardResizeObserver?.unobserve(previous)
  }
  if (isMeasurableElement(element)) {
    cardElements.set(annotationId, element)
    ensureCardResizeObserver()?.observe(element)
    return
  }

  cardElements.delete(annotationId)
}

/** A component ref points at the component instance; measure its root. */
function cardElement(element: unknown): unknown {
  if (!element || typeof element !== "object") return element
  if (isMeasurableElement(element)) return element
  return (element as { $el?: unknown }).$el
}

function measureCards(): void {
  for (const [annotationId, element] of cardElements) {
    emit("cardHeight", annotationId, element.offsetHeight)
  }

}

async function measureCardsAfterRender(): Promise<void> {
  await nextTick()
  measureCards()
}

onMounted(measureCardsAfterRender)
onUnmounted(() => {
  cardResizeObserver?.disconnect()
  cardResizeObserver = undefined
})
watch(() => props.positioned, measureCardsAfterRender, { flush: "post" })
// Host cards can change size without the annotation list changing (a renamed
// action, a longer label), so measurement follows the resolved card entries.
watch(customCards, measureCardsAfterRender, { flush: "post" })
// Expanding/collapsing the inline reply composer or growing its textarea must
// immediately re-measure cards so subsequent absolutely positioned cards push
// down and never intercept clicks on the submit button.
watch(
  () => [props.composer?.mode, props.composer?.commentId, drawerOpen.value, draft.value] as const,
  measureCardsAfterRender,
  { flush: "post" }
)

// Activating an annotation from the page (marker or highlighted text) brings
// its card into view inside the pane.
watch(
  () => props.activeAnnotationId,
  async (annotationId) => {
    if (!annotationId) return
    await nextTick()
    cardElements.get(annotationId)?.scrollIntoView?.({ block: "nearest" })
  }
)
</script>

<style scoped>
.docx-tracked-change-gutter {
  box-sizing: border-box;
  /* Default beside-the-paper placement at 100% zoom. The pane counter-scales, so
     `annotationGutterPaneStyle` overrides `left`/`width`/`height`/`transform`
     per zoom level to keep the visible gap and the card text constant. */
  left: calc(100% + 16px);
  overflow-x: hidden;
  overflow-y: auto;
  scrollbar-width: thin;
  padding: 0;
  /* Cards are absolutely positioned in screen px by
     `annotationGutterCardTopPx`; the pane only provides the scrolling frame. */
  position: absolute;
  top: 0;
  width: 300px;
  padding-inline: 12px;
  z-index: 8;
}
.docx-gutter-card {
  background: var(--office-panel-surface);
  border: var(--office-hairline) solid var(--office-border);
  border-left: 3px solid var(--office-muted-foreground);
  border-radius: var(--office-radius-md);
  box-sizing: border-box;
  color: var(--office-foreground);
  cursor: pointer;
  font-size: var(--office-text-xs);
  left: 12px;
  line-height: 1.25;
  margin-bottom: 0;
  overflow: visible;
  padding: 6px 8px;
  position: absolute;
  width: 276px;
  box-shadow: var(--office-shadow-card);
}
.docx-gutter-card--comment,
.docx-gutter-card--annotation {
  height: auto;
  min-height: 54px;
}
.docx-gutter-card--insertion,
.docx-gutter-card--deletion,
.docx-gutter-card--format,
.docx-gutter-card--move {
  height: auto;
  min-height: 46px;
  padding-block: 5px;
}
.docx-gutter-card--host,
.docx-gutter-card--with-composer {
  height: auto;
  min-height: 54px;
}
.docx-gutter-card :deep(.office-card__content) {
  display: flex;
  height: auto;
  flex-direction: column;
  gap: 3px;
  min-height: 0;
  padding: 0;
}
.docx-gutter-card:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
.docx-gutter-card--active {
  border-color: var(--office-app-accent);
  box-shadow: var(--office-shadow-card);
  z-index: 3;
}
.docx-gutter-scroll-spacer {
  pointer-events: none;
  width: 1px;
}
.docx-gutter-card-meta-wrap {
  align-items: center;
  display: flex;
  gap: 6px;
  min-width: 0;
}
.docx-gutter-card-index {
  align-items: center;
  border-radius: var(--office-radius-full);
  color: white;
  display: inline-flex;
  flex: none;
  font-size: var(--office-text-micro);
  font-weight: 600;
  height: 16px;
  justify-content: center;
  line-height: 1;
  min-width: 16px;
  padding: 0 4px;
}
.docx-gutter-card--insertion {
  border-left-color: var(--office-success);
}
.docx-gutter-card--deletion {
  border-left-color: var(--office-destructive);
}
.docx-gutter-card--format {
  border-left-color: var(--office-info);
}
.docx-gutter-card--move {
  border-left-color: var(--office-success);
}
.docx-gutter-card--comment {
  border-left-color: var(--office-warning);
}
.docx-gutter-card--resolved {
  border-left-color: var(--office-muted-foreground);
}
.docx-gutter-card-header {
  align-items: flex-start;
  display: flex;
  flex: none;
  gap: 8px;
  justify-content: space-between;
  min-width: 0;
}
.docx-gutter-card-meta {
  display: flex;
  min-width: 0;
  flex-direction: column;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-weight: 500;
  line-height: 1.15;
}
.docx-gutter-card-author,
.docx-gutter-card-date {
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-gutter-card-date {
  margin-top: 1px;
  font-size: var(--office-text-micro);
  font-weight: 400;
}

.docx-gutter-card--insertion .docx-gutter-card-meta,
.docx-gutter-card--deletion .docx-gutter-card-meta,
.docx-gutter-card--format .docx-gutter-card-meta,
.docx-gutter-card--move .docx-gutter-card-meta {
  flex-direction: row;
  align-items: baseline;
  gap: 4px;
  font-size: var(--office-text-micro);
}

.docx-gutter-card--insertion .docx-gutter-card-date,
.docx-gutter-card--deletion .docx-gutter-card-date,
.docx-gutter-card--format .docx-gutter-card-date,
.docx-gutter-card--move .docx-gutter-card-date {
  margin-top: 0;
  font-size: var(--office-text-micro);
}

.docx-gutter-card--insertion .docx-gutter-card-text,
.docx-gutter-card--deletion .docx-gutter-card-text,
.docx-gutter-card--format .docx-gutter-card-text,
.docx-gutter-card--move .docx-gutter-card-text {
  line-height: 1.2;
}
.docx-gutter-card-badge {
  max-width: 92px;
  flex: none;
  overflow: hidden;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-full);
  padding: 0 6px;
  font-size: var(--office-text-micro);
  font-weight: 500;
  line-height: 1.4;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-gutter-card-badge--secondary {
  background: var(--office-muted);
  color: var(--office-muted-foreground);
}
.docx-gutter-card-badge--info {
  background: color-mix(in oklab, var(--office-info) 10%, transparent);
  color: var(--office-info);
  border-color: color-mix(in oklab, var(--office-info) 22%, transparent);
}
.docx-gutter-card-badge--success {
  background: color-mix(in oklab, var(--office-success) 10%, transparent);
  color: var(--office-success);
  border-color: color-mix(in oklab, var(--office-success) 22%, transparent);
}
.docx-gutter-card-badge--error {
  background: color-mix(in oklab, var(--office-destructive) 10%, transparent);
  color: var(--office-destructive);
  border-color: color-mix(in oklab, var(--office-destructive) 22%, transparent);
}
.docx-gutter-card-badge--warning {
  background: color-mix(in oklab, var(--office-warning) 12%, transparent);
  color: var(--office-warning);
  border-color: color-mix(in oklab, var(--office-warning) 24%, transparent);
}
.docx-gutter-card-anchor {
  flex: none;
  overflow: hidden;
  border-radius: var(--office-radius-sm);
  background: color-mix(in oklab, var(--office-muted) 75%, transparent);
  padding: 1px 8px;
  color: var(--office-muted-foreground);
  font-size: var(--office-text-2xs);
  font-style: italic;
  line-height: 1.3;
  text-overflow: ellipsis;
  white-space: nowrap;
}
.docx-gutter-card-text {
  min-height: 0;
  flex: 1 1 auto;
  color: var(--office-foreground);
  font-size: var(--office-text-xs);
  line-height: 1.35;
  overflow-wrap: anywhere;
  white-space: pre-wrap;
  word-break: break-word;
}
.docx-gutter-card-actions {
  display: flex;
  flex: none;
  flex-wrap: wrap;
  gap: 3px;
  margin-top: auto;
}
.docx-gutter-card-action {
  height: 18px;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-xs);
  background: var(--office-chrome-card);
  color: var(--office-foreground);
  cursor: pointer;
  font-family: inherit;
  font-size: var(--office-text-micro);
  line-height: 16px;
  padding: 0 5px;
  transition:
    background-color var(--office-transition-fast),
    border-color var(--office-transition-fast);
}
.docx-gutter-card-action--accept:hover {
  background: color-mix(in oklab, var(--office-success) 12%, transparent);
  border-color: var(--office-success);
}
.docx-gutter-card-action--reject:hover,
.docx-gutter-card-action--comment:hover {
  background: var(--office-chrome-card-hover);
  border-color: var(--office-border-strong);
}
.docx-gutter-card-action:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
.docx-gutter-card-resolved {
  display: none;
}
.docx-gutter-card--composer {
  cursor: default;
  top: 0;
  z-index: 1;
}
.docx-gutter-card--with-composer {
  z-index: 2;
}
.docx-gutter-card-composer {
  border-top: var(--office-hairline) dashed var(--office-border);
  margin-top: 6px;
  padding-top: 6px;
}
.docx-gutter-card-composer-title {
  color: var(--office-foreground);
  font-weight: 600;
  margin-bottom: 4px;
}
.docx-gutter-card-composer-input {
  box-sizing: border-box;
  border: var(--office-hairline) solid var(--office-border);
  border-radius: var(--office-radius-sm);
  background: var(--office-field-bg);
  color: var(--office-foreground);
  font-family: inherit;
  font-size: var(--office-text-xs);
  min-height: 40px;
  padding: 4px 6px;
  resize: vertical;
  width: 100%;
}
.docx-gutter-card-composer-input:focus-visible {
  border-color: var(--office-app-accent);
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}


/* Drawer mode: an overlay that slides over the paper's right edge. The pane is
   counter-scaled by `annotationGutterDrawerPaneStyle`, so these sizes are
   screen px at every zoom level. */
.docx-tracked-change-gutter--drawer {
  background: color-mix(in oklab, var(--office-panel-bg) 97%, transparent);
  border-left: var(--office-hairline) solid var(--office-border);
  box-shadow: var(--office-shadow-pop);
  overflow-x: hidden;
  overflow-y: auto;
  padding: 28px 12px 8px;
  pointer-events: auto;
}
.docx-tracked-change-gutter--drawer-closed {
  background: transparent;
  border-left: none;
  box-shadow: none;
  overflow: visible;
  padding: 0;
}
.docx-gutter-drawer-tab {
  align-items: center;
  background: var(--office-foreground);
  border: none;
  border-radius: var(--office-radius-sm) 0 0 var(--office-radius-sm);
  color: var(--office-background);
  cursor: pointer;
  margin-inline-end: -12px;
  display: flex;
  font-family: inherit;
  font-size: var(--office-text-xs);
  gap: 4px;
  justify-content: center;
  padding: 4px 6px;
  position: absolute;
  right: 0;
  top: 8px;
  z-index: 2;
}
.docx-gutter-drawer-tab:hover {
  opacity: 0.88;
}
.docx-gutter-drawer-tab:focus-visible {
  outline: var(--office-ring-width) solid var(--office-app-accent-ring);
  outline-offset: var(--office-ring-offset-width);
}
.docx-gutter-drawer-tab-count {
  background: color-mix(in oklab, var(--office-background) 22%, transparent);
  border-radius: var(--office-radius-full);
  font-weight: 600;
  min-width: 14px;
  padding: 0 4px;
  text-align: center;
}
.docx-gutter-drawer-tab-label {
  font-weight: 600;
}
/*
 * Keep the gutter beside the paper at every viewport width. The page frame is
 * exactly one paper tall and clips the page surface, so flowing the gutter
 * below the paper would overlap the next page; DocxViewerRoot reserves the
 * horizontal space for this gutter instead.
 */
</style>

<template>
  <div
    v-if="positioned.length > 0"
    class="docx-gutter-anchor-layer"
    data-docx-gutter-anchor-layer="true"
  >
    <svg
      class="docx-gutter-anchor-svg"
      :style="svgStyle"
      :viewBox="svgViewBox"
      aria-hidden="true"
    >
      <g
        v-for="item of placedEntries"
        :key="`leader-group-${item.entry.annotation.id}`"
      >
        <path
          class="docx-gutter-anchor-leader"
          :class="{
            'docx-gutter-anchor-leader--active':
              item.entry.annotation.id === activeAnnotationId,
          }"
          :d="item.connectorPath"
          :stroke="item.color"
          :stroke-width="item.strokeWidth"
          :stroke-opacity="item.strokeOpacity"
          :stroke-dasharray="item.strokeDasharray"
          fill="none"
          stroke-linecap="round"
          stroke-linejoin="round"
          :data-docx-gutter-leader-id="item.entry.annotation.id"
        />
        <circle
          v-if="item.anchorDot && item.strokeOpacity > 0"
          :cx="item.anchorDot.cx"
          :cy="item.anchorDot.cy"
          :r="item.anchorDot.r"
          :fill="item.color"
          :fill-opacity="item.anchorDot.opacity"
        />
      </g>
    </svg>
    <template v-for="item of placedEntries" :key="item.entry.annotation.id">
      <button
        v-if="item.entry.annotation.comment"
        type="button"
        class="docx-gutter-anchor-marker"
        :class="{
          'docx-gutter-anchor-marker--active':
            item.entry.annotation.id === activeAnnotationId,
          'docx-gutter-anchor-marker--resolved': item.entry.annotation.comment.resolved,
        }"
        :style="item.markerStyle"
        :data-docx-comment-marker="item.entry.annotation.ordinal"
        :data-docx-gutter-marker-id="item.entry.annotation.id"
        :title="markerTitle(item.entry)"
        :aria-label="markerTitle(item.entry)"
        @click.stop="emit('activate', item.entry.annotation.id)"
      >
        {{ item.entry.annotation.ordinal }}
      </button>
      <div
        v-else
        class="docx-gutter-anchor-tick"
        :class="{
          'docx-gutter-anchor-tick--active': item.entry.annotation.id === activeAnnotationId,
          'docx-gutter-anchor-tick--inline': item.isInlineTick,
        }"
        :style="item.tickStyle"
        :data-docx-gutter-marker-id="item.entry.annotation.id"
        aria-hidden="true"
      />
    </template>
  </div>
</template>

<script setup lang="ts">
import { computed } from "vue"
import {
  TRACKED_CHANGE_GUTTER_CONNECTOR_LANE_COUNT,
  commentAccentColor,
  trackedChangeAccentColor,
  type DocxDocumentTheme,
  type PositionedGutterAnnotation,
  type TrackedChangeAnchorRect,
} from "@arcships/docx-core"
import {
  DOCX_ANNOTATION_GUTTER_GAP_PX,
  annotationGutterMarkerStyle,
  normalizeAnnotationGutterZoom,
} from "./gutter-metrics"
import { formatOfficeMessage } from "@arcships/office-interaction"
import { useDocxMessages } from "../i18n"

// ── Props ──────────────────────────────────────────────────────────
// The marker layer lives inside the scaled page, so its geometry is page space
// (unscaled CSS px); each chip counter-scales itself to keep a constant screen
// size. Every connector uses one consistent dashed/elbow style starting directly
// from the inline comment highlight or revision caret in the document body and
// routing through its assigned gutter lane to its card's actual Y position.
const props = withDefaults(
  defineProps<{
    positioned: readonly PositionedGutterAnnotation[]
    /** Measured page-space rects for each annotation's inline/block DOM anchor. */
    anchorRects?: ReadonlyMap<string, TrackedChangeAnchorRect>
    zoomFactor: number
    pageWidthPx: number
    /** Page height in page space; used to clip/size the SVG connector canvas. */
    pageHeightPx?: number
    /** Right edge of the text column; comment chips line up in the right margin. */
    contentRightPx: number
    /** Current vertical scroll offset of the gutter pane, in screen px. */
    gutterScrollTopPx?: number
    /** True when the gutter renders as an overlay drawer over the paper edge. */
    drawerMode?: boolean
    documentTheme?: DocxDocumentTheme
    activeAnnotationId?: string
  }>(),
  {
    anchorRects: undefined,
    zoomFactor: 1,
    pageWidthPx: 0,
    pageHeightPx: 0,
    contentRightPx: 0,
    gutterScrollTopPx: 0,
    drawerMode: false,
    documentTheme: "light" as DocxDocumentTheme,
  }
)

const emit = defineEmits<{
  activate: [annotationId: string]
}>()

const CARD_LEFT_PADDING_SCREEN_PX = 12
const MARKER_SLOT_STRIDE_SCREEN_PX = 16
const RAIL_STAGGER_SCREEN_PX = 2.5

function round(value: number): number {
  return Math.round(value * 100) / 100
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

const normalizedZoom = computed(() =>
  normalizeAnnotationGutterZoom(props.zoomFactor)
)

const connectorEndXPx = computed(() => {
  const zoom = normalizedZoom.value
  const pageWidth = Number.isFinite(props.pageWidthPx) ? Math.max(0, props.pageWidthPx) : 0
  if (props.drawerMode) {
    return pageWidth
  }
  return pageWidth + (DOCX_ANNOTATION_GUTTER_GAP_PX + CARD_LEFT_PADDING_SCREEN_PX) / zoom
})

interface PlacedMarkerEntry {
  entry: PositionedGutterAnnotation
  color: string
  markerStyle: Record<string, string>
  tickStyle: Record<string, string>
  isInlineTick: boolean
  connectorPath: string
  strokeWidth: number
  strokeOpacity: number
  strokeDasharray: string | undefined
  anchorDot?: { cx: number; cy: number; r: number; opacity: number }
  maxY: number
}

const placedEntries = computed<PlacedMarkerEntry[]>(() => {
  const zoom = normalizedZoom.value
  const pageWidth = Number.isFinite(props.pageWidthPx) ? Math.max(0, props.pageWidthPx) : 0
  const pageHeight = Number.isFinite(props.pageHeightPx) ? Math.max(0, props.pageHeightPx) : 0
  const contentRight = Number.isFinite(props.contentRightPx) ? Math.max(0, props.contentRightPx) : 0
  const scrollOffsetPagePx = (Number.isFinite(props.gutterScrollTopPx) ? props.gutterScrollTopPx : 0) / zoom
  const endX = connectorEndXPx.value
  const laneCount = Math.max(1, TRACKED_CHANGE_GUTTER_CONNECTOR_LANE_COUNT)
  const laneStartX = pageWidth + 2 / zoom
  const laneEndX = Math.max(laneStartX, endX - 4 / zoom)
  const laneSpan = Math.max(0, laneEndX - laneStartX)

  // Track vertical collisions separately for right-margin comment chips and
  // horizontal baseline connector rails so same-line annotations stay distinct.
  const placedCommentChipYs: Array<{ y: number; count: number }> = []
  const placedRailYs: Array<{ y: number; count: number }> = []
  const chipCollisionThresholdPagePx = 14 / zoom
  const railCollisionThresholdPagePx = 8 / zoom

  return props.positioned.map((entry) => {
    const anchorRect = props.anchorRects?.get(entry.annotation.id)
    const isComment = Boolean(entry.annotation.comment)
    const isActive = entry.annotation.id === props.activeAnnotationId
    const color = accentColor(entry)

    // Determine exact body anchor point:
    // - Inline comment highlight → right-bottom edge of first highlighted line (continues its underline)
    // - Inline tracked change (e.g. deletion caret in balloons mode) → exact caret X, line bottom Y
    // - Block fallback (table row / edited paragraph) → right edge of anchor block
    // - Unmeasured (SSR/unit tests) → margin marker X, entry.anchorY
    const hasInlineRect = Boolean(anchorRect?.isInline)
    const lineBottomY = anchorRect
      ? hasInlineRect
        ? anchorRect.bottom
        : anchorRect.y + Math.min(anchorRect.height, 16)
      : entry.anchorY

    // Stagger parallel horizontal rails cleanly when multiple connectors start
    // on the same text line so they never merge into one indistinguishable stroke.
    let railSlot = 0
    const collidingRail = placedRailYs.find(
      (row) => Math.abs(row.y - lineBottomY) < railCollisionThresholdPagePx
    )
    if (collidingRail) {
      railSlot = collidingRail.count
      collidingRail.count += 1
    } else {
      placedRailYs.push({ y: lineBottomY, count: 1 })
    }
    const startY = lineBottomY + (anchorRect ? railSlot * (RAIL_STAGGER_SCREEN_PX / zoom) : 0)

    // Comment chips line up cleanly in the right margin; same-line chips spread
    // horizontally while keeping identical vertical top.
    let chipSlot = 0
    if (isComment) {
      const collidingChip = placedCommentChipYs.find(
        (row) => Math.abs(row.y - lineBottomY) < chipCollisionThresholdPagePx
      )
      if (collidingChip) {
        chipSlot = collidingChip.count
        collidingChip.count += 1
      } else {
        placedCommentChipYs.push({ y: lineBottomY, count: 1 })
      }
    }

    const baseMarginX = Math.max(contentRight, Math.min(pageWidth, entry.anchorX))
    const maxMarkerX = Math.max(baseMarginX, pageWidth - 16 / zoom)
    const marginMarkerX = Math.min(
      baseMarginX + chipSlot * (MARKER_SLOT_STRIDE_SCREEN_PX / zoom),
      maxMarkerX
    )

    // Start the connector directly at the inline change/highlight position when
    // available; fall back to the margin marker when no DOM rect was measured.
    const startX = anchorRect
      ? hasInlineRect
        ? Math.max(0, Math.min(pageWidth, anchorRect.right))
        : Math.max(0, Math.min(pageWidth, Math.min(contentRight, anchorRect.right)))
      : marginMarkerX + (isComment ? 14 : 3) / zoom

    // Align the card attachment Y consistently with the line baseline so
    // undisplaced cards receive a razor-straight horizontal connector.
    const cardAttachOffset = anchorRect
      ? Math.max(8, Math.min(28, lineBottomY - entry.anchorY + 8))
      : 8
    const targetY = entry.top + cardAttachOffset - scrollOffsetPagePx
    const outOfView =
      !props.drawerMode &&
      pageHeight > 0 &&
      (targetY < -4 || targetY > pageHeight + 4)

    let connectorPath: string
    if (props.drawerMode || Math.abs(targetY - startY) <= 1) {
      connectorPath = `M ${round(startX)} ${round(startY)} L ${round(endX)} ${round(startY)}`
    } else {
      const lane = Math.max(0, Math.min(laneCount - 1, entry.connectorLane ?? 0))
      const bendX = Math.max(
        startX,
        laneStartX + ((lane + 0.5) / laneCount) * laneSpan
      )
      connectorPath =
        `M ${round(startX)} ${round(startY)} ` +
        `L ${round(bendX)} ${round(startY)} ` +
        `L ${round(bendX)} ${round(targetY)} ` +
        `L ${round(endX)} ${round(targetY)}`
    }

    // Inline tracked changes (balloons deletions) place their vertical caret
    // tick directly at the change position inside the text; unmeasured or
    // block-level revisions keep a clean vertical tick at their anchor edge.
    const isInlineTick = !isComment && hasInlineRect
    const tickHeightPx = isInlineTick && anchorRect && anchorRect.height > 4
      ? Math.max(10, Math.min(24, anchorRect.height))
      : 12
    const tickStyle: Record<string, string> = isInlineTick && anchorRect
      ? {
          left: `${round(Math.max(0, Math.min(pageWidth, anchorRect.x)) - 1 / zoom)}px`,
          top: `${round(anchorRect.y)}px`,
          height: `${round(tickHeightPx)}px`,
          width: `${round(2 / zoom)}px`,
          backgroundColor: color,
        }
      : {
          ...annotationGutterMarkerStyle(
            anchorRect ? startX : marginMarkerX,
            lineBottomY,
            zoom,
            10
          ),
          backgroundColor: color,
        }

    const dashLength = round(3 / zoom)
    const dashGap = round(2 / zoom)

    return {
      entry,
      color,
      markerStyle: {
        ...annotationGutterMarkerStyle(marginMarkerX, lineBottomY, zoom),
        backgroundColor: color,
      },
      tickStyle,
      isInlineTick,
      connectorPath,
      strokeWidth: round((isActive ? 1.85 : 1.2) / zoom),
      strokeOpacity: outOfView ? 0 : isActive ? 0.95 : 0.65,
      strokeDasharray: isActive ? undefined : `${dashLength} ${dashGap}`,
      anchorDot: hasInlineRect && isComment
        ? {
            cx: round(startX),
            cy: round(startY),
            r: round((isActive ? 3 : 2.2) / zoom),
            opacity: isActive ? 1 : 0.85,
          }
        : undefined,
      maxY: Math.max(startY, outOfView ? startY : targetY),
    }
  })
})

const svgDimensions = computed(() => {
  const width = Math.max(1, Math.ceil(connectorEndXPx.value + 4))
  let height = Math.max(1, Math.ceil(props.pageHeightPx || 0))
  for (const item of placedEntries.value) {
    if (item.maxY + 12 > height) {
      height = Math.ceil(item.maxY + 12)
    }
  }
  return { width, height }
})

const svgViewBox = computed(
  () => `0 0 ${svgDimensions.value.width} ${svgDimensions.value.height}`
)

const svgStyle = computed(() => ({
  width: `${svgDimensions.value.width}px`,
  height: `${svgDimensions.value.height}px`,
}))

const m = useDocxMessages()

function markerTitle(entry: PositionedGutterAnnotation): string {
  const ordinal = entry.annotation.ordinal ?? 0
  const author = entry.annotation.comment?.author?.trim()
  return author
    ? formatOfficeMessage(m.value.docx.gutter.commentMarkerWithAuthor, { ordinal, author })
    : formatOfficeMessage(m.value.docx.gutter.commentMarker, { ordinal })
}
</script>

<style scoped>
.docx-gutter-anchor-layer {
  inset: 0;
  pointer-events: none;
  position: absolute;
  z-index: 7;
}
.docx-gutter-anchor-svg {
  left: 0;
  overflow: visible;
  pointer-events: none;
  position: absolute;
  top: 0;
}
.docx-gutter-anchor-leader {
  pointer-events: none;
  transition: stroke-opacity 120ms ease;
}
.docx-gutter-anchor-marker,
.docx-gutter-anchor-tick {
  position: absolute;
}
.docx-gutter-anchor-marker {
  border: none;
  border-radius: var(--office-radius-full);
  box-sizing: border-box;
  color: white;
  cursor: pointer;
  font-family: inherit;
  font-size: 9px;
  font-weight: 600;
  height: 14px;
  line-height: 1;
  min-width: 14px;
  outline: 1.5px solid var(--office-background);
  padding: 0 3px;
  pointer-events: auto;
}
.docx-gutter-anchor-marker:focus-visible {
  outline: var(--office-ring-width) solid var(--office-ring);
  outline-offset: var(--office-ring-offset-width);
}
.docx-gutter-anchor-marker--resolved {
  opacity: 0.55;
}
.docx-gutter-anchor-marker--active {
  outline: var(--office-ring-width) solid var(--office-info);
  outline-offset: var(--office-ring-offset-width);
  z-index: 2;
}
.docx-gutter-anchor-tick {
  border-radius: var(--office-radius-full);
  height: 10px;
  opacity: 0.85;
  width: 3px;
}
.docx-gutter-anchor-tick--inline {
  opacity: 0.9;
}
.docx-gutter-anchor-tick--active {
  outline: var(--office-ring-width) solid var(--office-info);
  outline-offset: var(--office-ring-offset-width);
  z-index: 2;
}
</style>

<template>
  <div
    ref="stageRootRef"
    class="pptx-editor-stage"
    tabindex="0"
    data-testid="pptx-editor-stage"
    @keydown="onKeydown"
    @pointerdown.self="onCanvasBackgroundPointerDown"
  >
    <div
      v-if="slide"
      ref="canvasRef"
      class="pptx-editor-canvas"
      :style="canvasStyle"
      :data-slide-id="slide.id"
      :data-revision="activeRevision"
      data-testid="pptx-editor-canvas"
      @pointerdown.self="onCanvasBackgroundPointerDown"
    >
      <!-- Optional subtle grid overlay when snap-to-grid is enabled -->
      <div
        v-if="showGrid && editor.snapToGrid.value"
        class="pptx-editor-canvas__grid"
        :style="gridOverlayStyle"
        aria-hidden="true"
      />

      <!-- Subtle persistent center guides when snap-to-guides is enabled -->
      <template v-if="editor.snapToGuides.value">
        <div class="pptx-editor-canvas__guide pptx-editor-canvas__guide--v" aria-hidden="true" />
        <div class="pptx-editor-canvas__guide pptx-editor-canvas__guide--h" aria-hidden="true" />
      </template>

      <!-- Elements rendered bottom -> top z-order -->
      <div
        v-for="el in slideElements"
        v-show="!el.hidden"
        :key="el.id"
        class="pptx-editor-element"
        :class="{
          'pptx-editor-element--selected': isSelected(el.id),
          'pptx-editor-element--editing': editingElementId === el.id,
          'pptx-editor-element--proposal': hasPendingProposal(el.id),
          'pptx-editor-element--audit-error': elementAuditSeverity(el.id) === 'error',
          'pptx-editor-element--audit-warning': elementAuditSeverity(el.id) === 'warning',
        }"
        :style="elementWrapperStyle(el)"
        :data-element-id="el.id"
        :data-element-type="el.type"
        :data-selected="isSelected(el.id) ? 'true' : undefined"
        :data-proposal-pending="hasPendingProposal(el.id) ? 'true' : undefined"
        :data-testid="`pptx-editor-el-${el.id}`"
        @pointerdown.stop="onElementPointerDown(el, $event)"
        @dblclick.stop="onElementDoubleClick(el)"
      >
        <!-- Textbox -->
        <div
          v-if="el.type === 'textbox'"
          class="pptx-editor-el-textbox"
          :style="textboxContainerStyle(el)"
        >
          <textarea
            v-if="editingElementId === el.id"
            ref="inlineEditorRef"
            v-model="inlineDraftText"
            class="pptx-editor-inline-textarea"
            :style="inlineTextareaStyle(el)"
            data-testid="pptx-editor-inline-input"
            @pointerdown.stop
            @keydown="onInlineKeydown($event, el)"
            @blur="commitInlineEdit(el)"
          />
          <template v-else>
            <p
              v-for="(para, pIdx) in el.paragraphs"
              :key="pIdx"
              class="pptx-editor-paragraph"
              :style="paragraphStyle(para, el)"
            >
              <span v-if="para.bullet" class="pptx-editor-bullet">{{ bulletGlyph(para.bullet) }} </span>
              <span
                v-for="(run, rIdx) in para.runs"
                :key="rIdx"
                :style="runStyle(run.style, el.style.text)"
              >{{ run.text }}</span>
              <span v-if="!para.runs.length || para.runs.every((r) => !r.text)">&#8203;</span>
            </p>
          </template>
        </div>

        <!-- Shape -->
        <div
          v-else-if="el.type === 'shape'"
          class="pptx-editor-el-shape"
          :style="shapeWrapperStyle(el)"
        >
          <svg
            class="pptx-editor-shape-svg"
            viewBox="0 0 100 100"
            preserveAspectRatio="none"
            aria-hidden="true"
          >
            <line
              v-if="shapeSpec(el).kind === 'line'"
              x1="0"
              y1="50"
              x2="100"
              y2="50"
              :stroke="strokeColor(el.style.stroke)"
              :stroke-width="strokeSvgWidth(el.style.stroke)"
              :stroke-dasharray="strokeDash(el.style.stroke)"
              vector-effect="non-scaling-stroke"
            />
            <ellipse
              v-else-if="shapeSpec(el).kind === 'ellipse'"
              cx="50"
              cy="50"
              rx="48"
              ry="48"
              :fill="shapeFill(el)"
              :stroke="strokeColor(el.style.stroke)"
              :stroke-width="strokeSvgWidth(el.style.stroke)"
              :stroke-dasharray="strokeDash(el.style.stroke)"
              vector-effect="non-scaling-stroke"
            />
            <rect
              v-else-if="shapeSpec(el).kind === 'rect'"
              x="1"
              y="1"
              width="98"
              height="98"
              :rx="shapeSpec(el).rx ?? 0"
              :ry="shapeSpec(el).rx ?? 0"
              :fill="shapeFill(el)"
              :stroke="strokeColor(el.style.stroke)"
              :stroke-width="strokeSvgWidth(el.style.stroke)"
              :stroke-dasharray="strokeDash(el.style.stroke)"
              vector-effect="non-scaling-stroke"
            />
            <path
              v-else
              :d="shapeSpec(el).d"
              :fill="shapeFill(el)"
              :stroke="strokeColor(el.style.stroke)"
              :stroke-width="strokeSvgWidth(el.style.stroke)"
              :stroke-dasharray="strokeDash(el.style.stroke)"
              vector-effect="non-scaling-stroke"
            />
          </svg>
          <textarea
            v-if="editingElementId === el.id"
            ref="inlineEditorRef"
            v-model="inlineDraftText"
            class="pptx-editor-inline-textarea pptx-editor-inline-textarea--shape"
            :style="inlineTextareaStyle(el)"
            data-testid="pptx-editor-inline-input"
            @pointerdown.stop
            @keydown="onInlineKeydown($event, el)"
            @blur="commitInlineEdit(el)"
          />
          <div
            v-else-if="el.paragraphs && el.paragraphs.length > 0"
            class="pptx-editor-shape-text"
            :style="shapeTextContainerStyle(el)"
          >
            <p
              v-for="(para, pIdx) in el.paragraphs"
              :key="pIdx"
              class="pptx-editor-paragraph"
              :style="paragraphStyle(para, el)"
            >
              <span
                v-for="(run, rIdx) in para.runs"
                :key="rIdx"
                :style="runStyle(run.style, el.style.text)"
              >{{ run.text }}</span>
            </p>
          </div>
        </div>

        <!-- Image -->
        <div v-else-if="el.type === 'image'" class="pptx-editor-el-image">
          <img
            v-if="resolveImageSrc(el)"
            :src="resolveImageSrc(el)"
            :alt="el.altText ?? el.name"
            draggable="false"
            class="pptx-editor-image-img"
          />
          <div v-else class="pptx-editor-image-placeholder">
            <OfficeIcon name="image" />
            <span>{{ el.altText ?? el.name }}</span>
          </div>
        </div>

        <!-- Table -->
        <div v-else-if="el.type === 'table'" class="pptx-editor-el-table">
          <table class="pptx-editor-table">
            <colgroup>
              <col
                v-for="(cw, cIdx) in el.colWidthsEmu"
                :key="cIdx"
                :style="{ width: `${tableColPercent(el, cw)}%` }"
              />
            </colgroup>
            <tbody>
              <tr
                v-for="(row, rIdx) in el.rows"
                :key="rIdx"
                :class="{
                  'pptx-editor-table__header-row': el.headerRow && rIdx === 0,
                  'pptx-editor-table__banded-row': el.bandedRows && rIdx > 0 && rIdx % 2 === 1,
                }"
              >
                <template v-for="(cell, cIdx) in row" :key="cIdx">
                  <td
                    v-if="!cell.merged"
                    :rowspan="cell.rowSpan && cell.rowSpan > 1 ? cell.rowSpan : undefined"
                    :colspan="cell.colSpan && cell.colSpan > 1 ? cell.colSpan : undefined"
                    class="pptx-editor-table__cell"
                    :style="tableCellStyle(cell, el)"
                  >
                    {{ cell.text }}
                  </td>
                </template>
              </tr>
            </tbody>
          </table>
        </div>

        <!-- Chart -->
        <div v-else-if="el.type === 'chart'" class="pptx-editor-el-chart">
          <div v-if="el.data.title" class="pptx-editor-chart-title" :style="{ fontSize: `${Math.max(9, 13 * zoom)}px` }">
            {{ el.data.title }}
          </div>
          <svg
            class="pptx-editor-chart-svg"
            viewBox="0 0 320 180"
            preserveAspectRatio="xMidYMid meet"
            role="img"
            :aria-label="el.data.title ?? `${el.data.kind} chart`"
          >
            <!-- Pie / Doughnut -->
            <template v-if="el.data.kind === 'pie' || el.data.kind === 'doughnut'">
              <path
                v-for="(slice, sIdx) in chartPieSlices(el.data)"
                :key="sIdx"
                :d="slice.d"
                :fill="slice.color"
                stroke="var(--office-background)"
                stroke-width="1.5"
              />
              <circle
                v-if="el.data.kind === 'doughnut'"
                cx="160"
                cy="92"
                r="34"
                fill="var(--office-background)"
              />
            </template>
            <!-- Line / Area -->
            <template v-else-if="el.data.kind === 'line' || el.data.kind === 'area'">
              <line x1="28" y1="152" x2="304" y2="152" stroke="var(--office-border)" stroke-width="1" />
              <line x1="28" y1="18" x2="28" y2="152" stroke="var(--office-border)" stroke-width="1" />
              <template v-if="el.data.kind === 'area'">
                <polygon
                  v-for="(series, sIdx) in chartLineSeries(el.data)"
                  :key="`a-${sIdx}`"
                  :points="series.areaPoints"
                  :fill="series.color"
                  fill-opacity="0.18"
                />
              </template>
              <polyline
                v-for="(series, sIdx) in chartLineSeries(el.data)"
                :key="`l-${sIdx}`"
                :points="series.linePoints"
                fill="none"
                :stroke="series.color"
                stroke-width="2.5"
              />
            </template>
            <!-- Scatter -->
            <template v-else-if="el.data.kind === 'scatter'">
              <line x1="28" y1="152" x2="304" y2="152" stroke="var(--office-border)" stroke-width="1" />
              <line x1="28" y1="18" x2="28" y2="152" stroke="var(--office-border)" stroke-width="1" />
              <circle
                v-for="(pt, pIdx) in chartScatterPoints(el.data)"
                :key="pIdx"
                :cx="pt.cx"
                :cy="pt.cy"
                r="4"
                :fill="pt.color"
              />
            </template>
            <!-- Bar / Column -->
            <template v-else>
              <line x1="28" y1="152" x2="304" y2="152" stroke="var(--office-border)" stroke-width="1" />
              <rect
                v-for="(bar, bIdx) in chartBars(el.data)"
                :key="bIdx"
                :x="bar.x"
                :y="bar.y"
                :width="bar.width"
                :height="bar.height"
                :fill="bar.color"
                rx="2"
              />
              <text
                v-for="(cat, cIdx) in el.data.categories"
                :key="`cat-${cIdx}`"
                :x="chartCategoryLabelX(el.data, cIdx)"
                y="168"
                text-anchor="middle"
                font-size="9"
                fill="var(--office-muted-foreground)"
              >{{ cat }}</text>
            </template>
          </svg>
          <div v-if="el.data.showLegend !== false && el.data.series.length > 0" class="pptx-editor-chart-legend">
            <span
              v-for="(series, sIdx) in el.data.series"
              :key="sIdx"
              class="pptx-editor-chart-legend__item"
            >
              <i :style="{ background: chartSeriesColor(el.data, sIdx) }" />
              {{ series.name }}
            </span>
          </div>
        </div>

        <!-- Group -->
        <div v-else-if="el.type === 'group'" class="pptx-editor-el-group">
          <div
            v-for="child in el.children"
            :key="child.id"
            class="pptx-editor-group-child"
            :style="groupChildStyle(el, child)"
          >
            <div v-if="child.type === 'textbox'" class="pptx-editor-el-textbox" :style="textboxContainerStyle(child)">
              <p v-for="(para, pIdx) in child.paragraphs" :key="pIdx" class="pptx-editor-paragraph" :style="paragraphStyle(para, child)">
                <span v-for="(run, rIdx) in para.runs" :key="rIdx" :style="runStyle(run.style, child.style.text)">{{ run.text }}</span>
              </p>
            </div>
            <div v-else-if="child.type === 'shape'" class="pptx-editor-el-shape" :style="shapeWrapperStyle(child)">
              <svg class="pptx-editor-shape-svg" viewBox="0 0 100 100" preserveAspectRatio="none" aria-hidden="true">
                <ellipse
                  v-if="shapeSpec(child).kind === 'ellipse'"
                  cx="50"
                  cy="50"
                  rx="48"
                  ry="48"
                  :fill="shapeFill(child)"
                  :stroke="strokeColor(child.style.stroke)"
                  :stroke-width="strokeSvgWidth(child.style.stroke)"
                  vector-effect="non-scaling-stroke"
                />
                <rect
                  v-else-if="shapeSpec(child).kind === 'rect'"
                  x="1"
                  y="1"
                  width="98"
                  height="98"
                  :rx="shapeSpec(child).rx ?? 0"
                  :fill="shapeFill(child)"
                  :stroke="strokeColor(child.style.stroke)"
                  :stroke-width="strokeSvgWidth(child.style.stroke)"
                  vector-effect="non-scaling-stroke"
                />
                <path
                  v-else-if="shapeSpec(child).kind === 'path'"
                  :d="shapeSpec(child).d"
                  :fill="shapeFill(child)"
                  :stroke="strokeColor(child.style.stroke)"
                  :stroke-width="strokeSvgWidth(child.style.stroke)"
                  vector-effect="non-scaling-stroke"
                />
                <line
                  v-else
                  x1="0"
                  y1="50"
                  x2="100"
                  y2="50"
                  :stroke="strokeColor(child.style.stroke)"
                  :stroke-width="strokeSvgWidth(child.style.stroke)"
                  vector-effect="non-scaling-stroke"
                />
              </svg>
            </div>
            <img
              v-else-if="child.type === 'image' && resolveImageSrc(child)"
              :src="resolveImageSrc(child)"
              :alt="child.altText ?? child.name"
              draggable="false"
              class="pptx-editor-image-img"
            />
          </div>
        </div>

        <!-- Pending Agent Proposal inline review badge -->
        <div
          v-if="elementProposals(el.id).length > 0"
          class="pptx-editor-proposal-badge"
          :data-testid="`pptx-editor-proposal-badge-${el.id}`"
          @pointerdown.stop
        >
          <span class="pptx-editor-proposal-badge__label" :title="proposalTooltip(elementProposals(el.id)[0]!)">
            {{ elementProposals(el.id)[0]!.summary }}
          </span>
          <div class="pptx-editor-proposal-badge__diff">
            <span v-if="elementProposals(el.id)[0]!.beforePreview" class="pptx-editor-proposal-badge__before">
              {{ elementProposals(el.id)[0]!.beforePreview }}
            </span>
            <span v-if="elementProposals(el.id)[0]!.beforePreview && elementProposals(el.id)[0]!.afterPreview">→</span>
            <span v-if="elementProposals(el.id)[0]!.afterPreview" class="pptx-editor-proposal-badge__after">
              {{ elementProposals(el.id)[0]!.afterPreview }}
            </span>
          </div>
          <div class="pptx-editor-proposal-badge__actions">
            <button
              type="button"
              class="pptx-editor-proposal-btn pptx-editor-proposal-btn--accept"
              :title="m.pptx.editor.acceptProposal"
              :data-testid="`pptx-editor-proposal-accept-${elementProposals(el.id)[0]!.id}`"
              @click.stop="emit('acceptProposal', elementProposals(el.id)[0]!.id)"
            >
              <OfficeIcon name="check" />
            </button>
            <button
              type="button"
              class="pptx-editor-proposal-btn pptx-editor-proposal-btn--reject"
              :title="m.pptx.editor.rejectProposal"
              :data-testid="`pptx-editor-proposal-reject-${elementProposals(el.id)[0]!.id}`"
              @click.stop="emit('rejectProposal', elementProposals(el.id)[0]!.id)"
            >
              <OfficeIcon name="x" />
            </button>
          </div>
        </div>

        <!-- Layout Audit Warning Badge -->
        <button
          v-if="elementIssues(el.id).length > 0"
          type="button"
          class="pptx-editor-audit-badge"
          :class="`pptx-editor-audit-badge--${elementIssues(el.id)[0]!.severity}`"
          :title="elementIssues(el.id).map((i) => i.message).join('\n')"
          :data-testid="`pptx-editor-audit-badge-${el.id}`"
          @pointerdown.stop
          @click.stop="onAuditBadgeClick(elementIssues(el.id)[0]!)"
        >
          <OfficeIcon name="triangle-alert" />
          <span>{{ elementIssues(el.id)[0]!.code }}</span>
        </button>

        <!-- 8-handle resize & rotation handle (single selection only, not editing) -->
        <template v-if="isSingleSelected(el.id) && editingElementId !== el.id">
          <div
            class="pptx-editor-rotate-stem"
            aria-hidden="true"
          />
          <button
            type="button"
            class="pptx-editor-handle pptx-editor-handle--rotate"
            :aria-label="m.pptx.editor.rotateElement"
            data-handle="rotate"
            @pointerdown.stop="onRotatePointerDown(el, $event)"
          />
          <button
            v-for="handle in RESIZE_HANDLES"
            :key="handle"
            type="button"
            class="pptx-editor-handle"
            :class="`pptx-editor-handle--${handle}`"
            :aria-label="`Resize ${handle}`"
            :data-handle="handle"
            @pointerdown.stop="onResizePointerDown(el, handle, $event)"
          />
        </template>
      </div>

      <!-- Smart alignment snap guide lines -->
      <template v-for="(guide, gIdx) in activeGuides" :key="gIdx">
        <div
          class="pptx-editor-snap-guide"
          :class="`pptx-editor-snap-guide--${guide.axis}`"
          :style="snapGuideStyle(guide)"
          aria-hidden="true"
        />
      </template>

      <!-- Slide-level proposal indicator banner (e.g. newly added slide) -->
      <div
        v-if="slideLevelProposals.length > 0"
        class="pptx-editor-slide-proposal-banner"
        data-testid="pptx-editor-slide-proposal-banner"
        @pointerdown.stop
      >
        <span>Pending: {{ slideLevelProposals[0]!.summary }}</span>
        <button
          type="button"
          class="pptx-editor-proposal-btn pptx-editor-proposal-btn--accept"
          @click.stop="emit('acceptProposal', slideLevelProposals[0]!.id)"
        >Accept</button>
        <button
          type="button"
          class="pptx-editor-proposal-btn pptx-editor-proposal-btn--reject"
          @click.stop="emit('rejectProposal', slideLevelProposals[0]!.id)"
        >Reject</button>
      </div>
    </div>
  </div>
</template>

<script setup lang="ts">
import { computed, nextTick, onBeforeUnmount, ref, watch } from "vue"
import type { OfficeEditProposal } from "@arcships/office-interaction"
import {
  emuToPx,
  getElementPlainText,
  pxToEmu,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxGroupElement,
  type PptxImageElement,
  type PptxLayoutIssue,
  type PptxShapeElement,
  type PptxStrokeStyle,
  type PptxTableCell,
  type PptxTableElement,
  type PptxTextParagraph,
  type PptxTextRunStyle,
} from "@arcships/pptx-core/editor"
import { OfficeIcon } from "@arcships/vue-ui"
import { usePptxMessages } from "./i18n"
import type { UsePptxEditorReturn } from "./composables/usePptxEditor"
import {
  buildPieSlicePath,
  computeSnapGuides,
  elementBoxToRectPx,
  getChartSeriesColors,
  getShapeSvgSpec,
  pptxFillToCss,
  pptxHexToCss,
  pptxStrokeToSvgDash,
  pptxTextRunToStyle,
  type SnapGuide,
} from "./editor-geometry"

type ResizeHandle = "nw" | "n" | "ne" | "e" | "se" | "s" | "sw" | "w"
const RESIZE_HANDLES: readonly ResizeHandle[] = ["nw", "n", "ne", "e", "se", "s", "sw", "w"]
const m = usePptxMessages()

const props = withDefaults(defineProps<{
  editor: UsePptxEditorReturn
  pendingByElementId?: Map<string, OfficeEditProposal[]>
  pendingBySlideId?: Map<string, OfficeEditProposal[]>
  showGrid?: boolean
}>(), {
  pendingByElementId: undefined,
  pendingBySlideId: undefined,
  showGrid: false,
})

const emit = defineEmits<{
  acceptProposal: [proposalId: string]
  rejectProposal: [proposalId: string]
  auditIssueClick: [issue: PptxLayoutIssue]
}>()

const stageRootRef = ref<HTMLElement | null>(null)
const canvasRef = ref<HTMLElement | null>(null)
const inlineEditorRef = ref<HTMLTextAreaElement[] | HTMLTextAreaElement | null>(null)

const editingElementId = ref<string | null>(null)
const inlineDraftText = ref("")
const activeGuides = ref<SnapGuide[]>([])

// Transient drag preview boxes (EMU) committed once on pointerup.
const dragPreviewBoxes = ref<Record<string, PptxBoxEmu>>({})

interface ActivePointerOp {
  kind: "move" | "resize" | "rotate"
  pointerId: number
  startClientX: number
  startClientY: number
  originBoxes: Record<string, PptxBoxEmu>
  targetId: string
  handle?: ResizeHandle
  centerScreenX?: number
  centerScreenY?: number
  startAngleDeg?: number
  startRotationDeg?: number
  moved: boolean
}

let activePointerOp: ActivePointerOp | null = null
const objectUrlCache = new Map<string, string>()

const activeRevision = computed(() => props.editor.revision.value)
const slide = computed<EditablePptxSlide | undefined>(() => props.editor.activeSlide.value)
const slideElements = computed<readonly EditablePptxElement[]>(() => {
  void props.editor.revision.value
  return [...(slide.value?.elements ?? [])]
})
const deck = computed(() => props.editor.deck.value)
const zoom = computed(() => props.editor.zoom.value)

const slideWidthPx = computed(() => emuToPx(deck.value.widthEmu))
const slideHeightPx = computed(() => emuToPx(deck.value.heightEmu))

const canvasStyle = computed(() => {
  const bg = slide.value?.background
  return {
    width: `${slideWidthPx.value * zoom.value}px`,
    height: `${slideHeightPx.value * zoom.value}px`,
    background: bg ? pptxFillToCss(bg.fill) : "var(--office-card)",
  }
})

const gridOverlayStyle = computed(() => {
  const step = Math.max(4, props.editor.gridSizePx.value * zoom.value)
  return {
    backgroundSize: `${step}px ${step}px`,
  }
})

const slideIssues = computed<PptxLayoutIssue[]>(() => props.editor.activeSlideAuditIssues.value)

const slideLevelProposals = computed<OfficeEditProposal[]>(() => {
  const s = slide.value
  if (!s || !props.pendingBySlideId) return []
  const list = props.pendingBySlideId.get(s.id) ?? []
  return list.filter((p) => {
    const elIds = p.metadata?.elementIds
    if (!Array.isArray(elIds) || elIds.length === 0) return true
    return !elIds.some((id) => typeof id === "string" && s.elements.some((el) => el.id === id))
  })
})

function isSelected(elementId: string): boolean {
  return props.editor.selectedElementIds.value.includes(elementId)
}

function isSingleSelected(elementId: string): boolean {
  const ids = props.editor.selectedElementIds.value
  return ids.length === 1 && ids[0] === elementId
}

function elementProposals(elementId: string): OfficeEditProposal[] {
  return props.pendingByElementId?.get(elementId) ?? []
}

function hasPendingProposal(elementId: string): boolean {
  return elementProposals(elementId).length > 0
}

function proposalTooltip(prop: OfficeEditProposal): string {
  const parts = [prop.summary]
  if (prop.beforePreview) parts.push(`Before: ${prop.beforePreview}`)
  if (prop.afterPreview) parts.push(`After: ${prop.afterPreview}`)
  return parts.join(" | ")
}

function elementIssues(elementId: string): PptxLayoutIssue[] {
  return slideIssues.value.filter((i) => i.elementId === elementId)
}

function elementAuditSeverity(elementId: string): "error" | "warning" | null {
  const list = elementIssues(elementId)
  if (list.length === 0) return null
  if (list.some((i) => i.severity === "error")) return "error"
  if (list.some((i) => i.severity === "warning")) return "warning"
  return null
}

function effectiveBox(el: EditablePptxElement): PptxBoxEmu {
  return dragPreviewBoxes.value[el.id] ?? el.box
}

function elementWrapperStyle(el: EditablePptxElement): Record<string, string> {
  const box = effectiveBox(el)
  const scale = zoom.value
  const transforms: string[] = []
  if (box.rotation) transforms.push(`rotate(${box.rotation}deg)`)
  if (box.flipH) transforms.push("scaleX(-1)")
  if (box.flipV) transforms.push("scaleY(-1)")
  return {
    left: `${emuToPx(box.x) * scale}px`,
    top: `${emuToPx(box.y) * scale}px`,
    width: `${Math.max(4, emuToPx(box.width) * scale)}px`,
    height: `${Math.max(4, emuToPx(box.height) * scale)}px`,
    ...(transforms.length > 0 ? { transform: transforms.join(" ") } : {}),
    ...(el.style.opacity !== undefined ? { opacity: String(el.style.opacity) } : {}),
  }
}

function textboxContainerStyle(el: EditablePptxElement): Record<string, string> {
  const scale = zoom.value
  const insets = el.style.insets ?? { left: 76_200, top: 38_100, right: 76_200, bottom: 38_100 }
  const vAlign = el.style.verticalAlign === "middle"
    ? "center"
    : el.style.verticalAlign === "bottom"
      ? "flex-end"
      : "flex-start"
  const stroke = el.style.stroke
  const borderWidth = stroke ? Math.max(1, emuToPx(stroke.widthEmu ?? 12_700) * scale) : 0
  return {
    background: pptxFillToCss(el.style.fill),
    padding: `${emuToPx(insets.top) * scale}px ${emuToPx(insets.right) * scale}px ${emuToPx(insets.bottom) * scale}px ${emuToPx(insets.left) * scale}px`,
    justifyContent: vAlign,
    ...(stroke ? { border: `${borderWidth}px solid ${pptxHexToCss(stroke.color)}` } : {}),
    ...(el.style.shadow ? { boxShadow: "var(--office-shadow-md)" } : {}),
  }
}

function shapeWrapperStyle(el: EditablePptxElement): Record<string, string> {
  return {
    ...(el.style.shadow ? { filter: "drop-shadow(0 2px 6px var(--office-border))" } : {}),
  }
}

function shapeTextContainerStyle(el: EditablePptxElement): Record<string, string> {
  const scale = zoom.value
  const insets = el.style.insets ?? { left: 76_200, top: 38_100, right: 76_200, bottom: 38_100 }
  const vAlign = el.style.verticalAlign === "top"
    ? "flex-start"
    : el.style.verticalAlign === "bottom"
      ? "flex-end"
      : "center"
  return {
    padding: `${emuToPx(insets.top) * scale}px ${emuToPx(insets.right) * scale}px ${emuToPx(insets.bottom) * scale}px ${emuToPx(insets.left) * scale}px`,
    justifyContent: vAlign,
  }
}

function bulletGlyph(bullet: string | boolean | undefined): string {
  return typeof bullet === "string" ? bullet : "•"
}

function paragraphStyle(para: PptxTextParagraph, el: EditablePptxElement): Record<string, string> {
  const scale = zoom.value
  const align = para.align ?? el.style.textAlign ?? "left"
  return {
    textAlign: align,
    lineHeight: String(para.lineSpacing ?? 1.25),
    marginTop: para.spaceBefore ? `${para.spaceBefore * (96 / 72) * scale}px` : "0",
    marginBottom: para.spaceAfter ? `${para.spaceAfter * (96 / 72) * scale}px` : "0",
    paddingLeft: para.level ? `${para.level * 18 * scale}px` : "0",
  }
}

function runStyle(rStyle: PptxTextRunStyle | undefined, fallback: PptxTextRunStyle | undefined): Record<string, string> {
  return pptxTextRunToStyle(rStyle, fallback, zoom.value)
}

function inlineTextareaStyle(el: EditablePptxElement): Record<string, string> {
  const firstRun = (el.type === "textbox" || el.type === "shape") ? el.paragraphs?.[0]?.runs?.[0]?.style : undefined
  return {
    ...pptxTextRunToStyle(firstRun, el.style.text, zoom.value),
    textAlign: el.style.textAlign ?? (el.type === "shape" ? "center" : "left"),
  }
}

function shapeSpec(el: PptxShapeElement) {
  return getShapeSvgSpec(el.preset, el.style.cornerRadius)
}

function shapeFill(el: PptxShapeElement): string {
  return pptxFillToCss(el.style.fill)
}

function strokeColor(stroke: PptxStrokeStyle | undefined): string {
  return stroke ? pptxHexToCss(stroke.color, "transparent") : "none"
}

function strokeSvgWidth(stroke: PptxStrokeStyle | undefined): number {
  if (!stroke) return 0
  return Math.max(1, emuToPx(stroke.widthEmu ?? 12_700) * zoom.value)
}

function strokeDash(stroke: PptxStrokeStyle | undefined): string | undefined {
  return stroke ? pptxStrokeToSvgDash(stroke.dash) : undefined
}

function resolveImageSrc(el: PptxImageElement): string | undefined {
  if (el.dataUrl) return el.dataUrl
  const cached = objectUrlCache.get(el.id)
  if (cached) return cached
  const bytes = el.bytes ?? (el.mediaPath ? deck.value.media.get(el.mediaPath) : undefined)
  if (!bytes || typeof URL === "undefined" || typeof URL.createObjectURL !== "function") return undefined
  const mime = el.mimeType ?? (el.mediaPath?.endsWith(".jpg") || el.mediaPath?.endsWith(".jpeg") ? "image/jpeg" : "image/png")
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const url = URL.createObjectURL(new Blob([copy], { type: mime }))
  objectUrlCache.set(el.id, url)
  return url
}

function tableColPercent(el: PptxTableElement, colW: number): number {
  const total = el.colWidthsEmu.reduce((sum, w) => sum + w, 0)
  return total > 0 ? (colW / total) * 100 : 100 / Math.max(1, el.colWidthsEmu.length)
}

function tableCellStyle(cell: PptxTableCell, el: PptxTableElement): Record<string, string> {
  return {
    ...(cell.fill ? { background: pptxFillToCss(cell.fill) } : {}),
    textAlign: cell.align ?? "left",
    verticalAlign: cell.verticalAlign ?? "middle",
    fontSize: `${Math.max(8, (cell.textStyle?.fontSize ?? el.style.text?.fontSize ?? 12) * (96 / 72) * zoom.value)}px`,
    ...(cell.textStyle?.bold ? { fontWeight: "700" } : {}),
    ...(cell.textStyle?.color ? { color: pptxHexToCss(cell.textStyle.color) } : {}),
  }
}

function chartSeriesColor(data: PptxChartData, sIdx: number): string {
  const colors = getChartSeriesColors(data, deck.value.theme)
  return colors[sIdx] ?? "var(--office-chart-2)"
}

function chartBars(data: PptxChartData) {
  const categories = Math.max(1, data.categories.length)
  const seriesCount = Math.max(1, data.series.length)
  const colors = getChartSeriesColors(data, deck.value.theme)
  const maxVal = Math.max(
    1,
    ...data.series.flatMap((s) => s.values.map((v) => (Number.isFinite(v) ? v : 0))),
  )
  const plotLeft = 34
  const plotWidth = 264
  const plotBottom = 150
  const plotHeight = 128
  const groupW = plotWidth / categories
  const barW = Math.max(4, (groupW * 0.76) / seriesCount)
  const out: Array<{ x: number; y: number; width: number; height: number; color: string }> = []
  data.series.forEach((s, sIdx) => {
    for (let cIdx = 0; cIdx < categories; cIdx += 1) {
      const val = Math.max(0, Number(s.values[cIdx] ?? 0))
      const h = (val / maxVal) * plotHeight
      out.push({
        x: plotLeft + cIdx * groupW + groupW * 0.12 + sIdx * barW,
        y: plotBottom - h,
        width: barW - 1,
        height: h,
        color: colors[sIdx] ?? "var(--office-chart-2)",
      })
    }
  })
  return out
}

function chartCategoryLabelX(data: PptxChartData, cIdx: number): number {
  const categories = Math.max(1, data.categories.length)
  const groupW = 264 / categories
  return 34 + cIdx * groupW + groupW / 2
}

function chartLineSeries(data: PptxChartData) {
  const colors = getChartSeriesColors(data, deck.value.theme)
  const maxVal = Math.max(1, ...data.series.flatMap((s) => s.values.map((v) => Number.isFinite(v) ? v : 0)))
  const minVal = Math.min(0, ...data.series.flatMap((s) => s.values.map((v) => Number.isFinite(v) ? v : 0)))
  const span = Math.max(1, maxVal - minVal)
  return data.series.map((s, sIdx) => {
    const count = Math.max(1, s.values.length)
    const pts = s.values.map((v, i) => {
      const x = count === 1 ? 166 : 34 + (i / (count - 1)) * 264
      const y = 150 - ((v - minVal) / span) * 124
      return `${x.toFixed(1)},${y.toFixed(1)}`
    })
    const firstX = count === 1 ? 166 : 34
    const lastX = count === 1 ? 166 : 298
    return {
      color: colors[sIdx] ?? "var(--office-chart-2)",
      linePoints: pts.join(" "),
      areaPoints: `${firstX},150 ${pts.join(" ")} ${lastX},150`,
    }
  })
}

function chartPieSlices(data: PptxChartData) {
  const values = data.series[0]?.values ?? []
  const total = Math.max(1, values.reduce((sum, v) => sum + Math.max(0, v), 0))
  const palette = [
    deck.value.theme.colors.accent1,
    deck.value.theme.colors.accent2,
    deck.value.theme.colors.accent3,
    deck.value.theme.colors.accent4,
    deck.value.theme.colors.accent5,
    deck.value.theme.colors.accent6,
  ]
  let angle = -Math.PI / 2
  return values.map((v, idx) => {
    const sweep = (Math.max(0, v) / total) * Math.PI * 2
    const d = buildPieSlicePath(160, 92, 66, angle, angle + sweep)
    angle += sweep
    return { d, color: pptxHexToCss(palette[idx % palette.length], "var(--office-chart-2)") }
  })
}

function chartScatterPoints(data: PptxChartData) {
  const colors = getChartSeriesColors(data, deck.value.theme)
  const maxVal = Math.max(1, ...data.series.flatMap((s) => s.values.map((v) => Number.isFinite(v) ? v : 0)))
  const out: Array<{ cx: number; cy: number; color: string }> = []
  data.series.forEach((s, sIdx) => {
    const count = Math.max(1, s.values.length)
    s.values.forEach((v, i) => {
      out.push({
        cx: 38 + (i / Math.max(1, count - 1)) * 256,
        cy: 148 - (Math.max(0, v) / maxVal) * 120,
        color: colors[sIdx] ?? "var(--office-chart-2)",
      })
    })
  })
  return out
}

function groupChildStyle(group: PptxGroupElement, child: EditablePptxElement): Record<string, string> {
  const ch = group.childBox ?? { x: 0, y: 0, width: Math.max(1, group.box.width), height: Math.max(1, group.box.height) }
  const leftPct = ((child.box.x - ch.x) / Math.max(1, ch.width)) * 100
  const topPct = ((child.box.y - ch.y) / Math.max(1, ch.height)) * 100
  const wPct = (child.box.width / Math.max(1, ch.width)) * 100
  const hPct = (child.box.height / Math.max(1, ch.height)) * 100
  return {
    position: "absolute",
    left: `${leftPct}%`,
    top: `${topPct}%`,
    width: `${wPct}%`,
    height: `${hPct}%`,
  }
}

function snapGuideStyle(guide: SnapGuide): Record<string, string> {
  const pos = guide.positionPx * zoom.value
  return guide.axis === "x"
    ? { left: `${pos}px`, top: "0", bottom: "0", width: "1px" }
    : { top: `${pos}px`, left: "0", right: "0", height: "1px" }
}

// ── Interactions ────────────────────────────────────────────────────────────
function onCanvasBackgroundPointerDown(): void {
  if (editingElementId.value) {
    const el = slide.value?.elements.find((e) => e.id === editingElementId.value)
    if (el) commitInlineEdit(el)
  }
  props.editor.clearSelection()
}

function attachWindowPointerListeners(): void {
  if (typeof window === "undefined") return
  window.addEventListener("pointermove", onWindowPointerMove)
  window.addEventListener("pointerup", onWindowPointerUp)
  window.addEventListener("pointercancel", onWindowPointerUp)
}

function detachWindowPointerListeners(): void {
  if (typeof window === "undefined") return
  window.removeEventListener("pointermove", onWindowPointerMove)
  window.removeEventListener("pointerup", onWindowPointerUp)
  window.removeEventListener("pointercancel", onWindowPointerUp)
}

function onElementPointerDown(el: EditablePptxElement, event: PointerEvent): void {
  if (editingElementId.value === el.id) return
  if (event.button !== 0) return

  stageRootRef.value?.focus()

  if (event.shiftKey) {
    props.editor.toggleElementSelection(el.id)
    return
  }

  if (!isSelected(el.id)) {
    props.editor.selectElements([el.id])
  }

  if (el.locked) return

  const originBoxes: Record<string, PptxBoxEmu> = {}
  for (const id of props.editor.selectedElementIds.value) {
    const found = slide.value?.elements.find((item) => item.id === id)
    if (found && !found.locked) originBoxes[id] = { ...found.box }
  }
  if (!originBoxes[el.id]) originBoxes[el.id] = { ...el.box }

  activePointerOp = {
    kind: "move",
    pointerId: event.pointerId,
    startClientX: event.clientX,
    startClientY: event.clientY,
    originBoxes,
    targetId: el.id,
    moved: false,
  }
  attachWindowPointerListeners()
}

function onResizePointerDown(el: EditablePptxElement, handle: ResizeHandle, event: PointerEvent): void {
  if (event.button !== 0 || el.locked) return
  activePointerOp = {
    kind: "resize",
    pointerId: event.pointerId,
    startClientX: event.clientX,
    startClientY: event.clientY,
    originBoxes: { [el.id]: { ...el.box } },
    targetId: el.id,
    handle,
    moved: false,
  }
  attachWindowPointerListeners()
}

function onRotatePointerDown(el: EditablePptxElement, event: PointerEvent): void {
  if (event.button !== 0 || el.locked) return
  const canvasRect = canvasRef.value?.getBoundingClientRect()
  const scale = zoom.value
  const cx = (canvasRect?.left ?? 0) + (emuToPx(el.box.x) + emuToPx(el.box.width) / 2) * scale
  const cy = (canvasRect?.top ?? 0) + (emuToPx(el.box.y) + emuToPx(el.box.height) / 2) * scale
  const startAngleDeg = (Math.atan2(event.clientY - cy, event.clientX - cx) * 180) / Math.PI
  activePointerOp = {
    kind: "rotate",
    pointerId: event.pointerId,
    startClientX: event.clientX,
    startClientY: event.clientY,
    originBoxes: { [el.id]: { ...el.box } },
    targetId: el.id,
    centerScreenX: cx,
    centerScreenY: cy,
    startAngleDeg,
    startRotationDeg: el.box.rotation ?? 0,
    moved: false,
  }
  attachWindowPointerListeners()
}

function onWindowPointerMove(event: PointerEvent): void {
  const op = activePointerOp
  if (!op || event.pointerId !== op.pointerId) return
  const scale = zoom.value
  const dxPx = (event.clientX - op.startClientX) / scale
  const dyPx = (event.clientY - op.startClientY) / scale

  if (op.kind === "move") {
    if (Math.abs(dxPx) < 1 && Math.abs(dyPx) < 1 && !op.moved) return
    op.moved = true
    const primaryOrigin = op.originBoxes[op.targetId]
    if (!primaryOrigin) return
    const candidateRect = {
      x: emuToPx(primaryOrigin.x) + dxPx,
      y: emuToPx(primaryOrigin.y) + dyPx,
      width: emuToPx(primaryOrigin.width),
      height: emuToPx(primaryOrigin.height),
    }
    const others = (slide.value?.elements ?? [])
      .filter((item) => !op.originBoxes[item.id] && !item.hidden)
      .map((item) => elementBoxToRectPx(item))
    const snapped = computeSnapGuides(
      candidateRect,
      others,
      { width: slideWidthPx.value, height: slideHeightPx.value },
      {
        snapToGuides: props.editor.snapToGuides.value && !event.altKey,
        snapToGrid: props.editor.snapToGrid.value && !event.altKey,
        gridSizePx: props.editor.gridSizePx.value,
      },
    )
    const snapDxEmu = pxToEmu(snapped.xPx) - primaryOrigin.x
    const snapDyEmu = pxToEmu(snapped.yPx) - primaryOrigin.y
    activeGuides.value = snapped.guides

    const previews: Record<string, PptxBoxEmu> = {}
    for (const [id, orig] of Object.entries(op.originBoxes)) {
      previews[id] = {
        ...orig,
        x: orig.x + snapDxEmu,
        y: orig.y + snapDyEmu,
      }
    }
    dragPreviewBoxes.value = previews
  } else if (op.kind === "resize" && op.handle) {
    op.moved = true
    const orig = op.originBoxes[op.targetId]
    if (!orig) return
    const minSizeEmu = pxToEmu(20)
    let x = emuToPx(orig.x)
    let y = emuToPx(orig.y)
    let w = emuToPx(orig.width)
    let h = emuToPx(orig.height)
    if (op.handle.includes("e")) w = Math.max(emuToPx(minSizeEmu), w + dxPx)
    if (op.handle.includes("s")) h = Math.max(emuToPx(minSizeEmu), h + dyPx)
    if (op.handle.includes("w")) {
      const nextW = Math.max(emuToPx(minSizeEmu), w - dxPx)
      x += w - nextW
      w = nextW
    }
    if (op.handle.includes("n")) {
      const nextH = Math.max(emuToPx(minSizeEmu), h - dyPx)
      y += h - nextH
      h = nextH
    }
    if (props.editor.snapToGrid.value && !event.altKey) {
      const g = Math.max(1, props.editor.gridSizePx.value)
      x = Math.round(x / g) * g
      y = Math.round(y / g) * g
      w = Math.max(20, Math.round(w / g) * g)
      h = Math.max(20, Math.round(h / g) * g)
    }
    dragPreviewBoxes.value = {
      [op.targetId]: {
        ...orig,
        x: pxToEmu(x),
        y: pxToEmu(y),
        width: pxToEmu(w),
        height: pxToEmu(h),
      },
    }
  } else if (op.kind === "rotate") {
    op.moved = true
    const orig = op.originBoxes[op.targetId]
    if (!orig) return
    const curAngle = (Math.atan2(event.clientY - (op.centerScreenY ?? 0), event.clientX - (op.centerScreenX ?? 0)) * 180) / Math.PI
    let rotation = (op.startRotationDeg ?? 0) + (curAngle - (op.startAngleDeg ?? 0))
    if (event.shiftKey) rotation = Math.round(rotation / 15) * 15
    rotation = Math.round(((rotation % 360) + 360) % 360)
    dragPreviewBoxes.value = {
      [op.targetId]: {
        ...orig,
        rotation,
      },
    }
  }
}

function onWindowPointerUp(): void {
  const op = activePointerOp
  activePointerOp = null
  detachWindowPointerListeners()
  activeGuides.value = []

  if (!op || !op.moved) {
    dragPreviewBoxes.value = {}
    return
  }

  const previews = dragPreviewBoxes.value
  dragPreviewBoxes.value = {}
  const ops = Object.entries(previews).map(([elementId, box]) => ({
    type: "update_element_geometry" as const,
    elementId,
    box,
  }))
  if (ops.length > 0) {
    props.editor.applyTransaction(ops, {
      author: "user",
      description: op.kind === "rotate" ? "Rotate element" : op.kind === "resize" ? "Resize element" : "Move element",
    })
  }
}

function onElementDoubleClick(el: EditablePptxElement): void {
  if (el.locked) return
  if (el.type !== "textbox" && el.type !== "shape") return
  editingElementId.value = el.id
  inlineDraftText.value = getElementPlainText(el)
  void nextTick(() => {
    const raw = inlineEditorRef.value
    const input = Array.isArray(raw) ? raw[0] : raw
    input?.focus()
    input?.select?.()
  })
}

function commitInlineEdit(el: EditablePptxElement): void {
  if (editingElementId.value !== el.id) return
  const nextText = inlineDraftText.value
  const prevText = getElementPlainText(el)
  editingElementId.value = null
  if (nextText !== prevText) {
    props.editor.updateElementText(el.id, nextText)
  }
}

function onInlineKeydown(event: KeyboardEvent, el: EditablePptxElement): void {
  if (event.key === "Escape") {
    event.preventDefault()
    event.stopPropagation()
    editingElementId.value = null
    stageRootRef.value?.focus()
  } else if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault()
    commitInlineEdit(el)
    stageRootRef.value?.focus()
  }
}

function onAuditBadgeClick(issue: PptxLayoutIssue): void {
  emit("auditIssueClick", issue)
}

function onKeydown(event: KeyboardEvent): void {
  if (editingElementId.value) return
  const target = event.target as HTMLElement | null
  if (target && (target.tagName === "INPUT" || target.tagName === "TEXTAREA" || target.isContentEditable)) {
    return
  }

  const mod = event.ctrlKey || event.metaKey
  if (mod && event.key.toLowerCase() === "z" && !event.shiftKey) {
    event.preventDefault()
    props.editor.undo()
    return
  }
  if ((mod && event.key.toLowerCase() === "y") || (mod && event.shiftKey && event.key.toLowerCase() === "z")) {
    event.preventDefault()
    props.editor.redo()
    return
  }
  if (mod && event.key.toLowerCase() === "d") {
    event.preventDefault()
    props.editor.duplicateElements()
    return
  }
  if (event.key === "Escape") {
    event.preventDefault()
    props.editor.clearSelection()
    return
  }
  if ((event.key === "Delete" || event.key === "Backspace") && props.editor.selectedElementIds.value.length > 0) {
    event.preventDefault()
    props.editor.deleteElements()
    return
  }

  const nudgeStepPx = event.shiftKey ? 10 : 1
  const nudgeMap: Record<string, { dx: number; dy: number }> = {
    ArrowLeft: { dx: -nudgeStepPx, dy: 0 },
    ArrowRight: { dx: nudgeStepPx, dy: 0 },
    ArrowUp: { dx: 0, dy: -nudgeStepPx },
    ArrowDown: { dx: 0, dy: nudgeStepPx },
  }
  const delta = nudgeMap[event.key]
  if (delta && props.editor.selectedElements.value.length > 0) {
    event.preventDefault()
    const ops = props.editor.selectedElements.value
      .filter((el) => !el.locked)
      .map((el) => ({
        type: "update_element_geometry" as const,
        elementId: el.id,
        box: {
          x: el.box.x + pxToEmu(delta.dx),
          y: el.box.y + pxToEmu(delta.dy),
        },
      }))
    if (ops.length > 0) {
      props.editor.applyTransaction(ops, { author: "user", description: "Nudge element" })
    }
  }
}

function revokeObjectUrls(keepIds?: ReadonlySet<string>): void {
  if (typeof URL !== "undefined" && typeof URL.revokeObjectURL === "function") {
    for (const [id, url] of objectUrlCache.entries()) {
      if (keepIds?.has(id)) continue
      URL.revokeObjectURL(url)
      objectUrlCache.delete(id)
    }
    return
  }
  if (!keepIds) {
    objectUrlCache.clear()
  } else {
    for (const id of [...objectUrlCache.keys()]) {
      if (!keepIds.has(id)) objectUrlCache.delete(id)
    }
  }
}

function activeImageIds(targetSlide: EditablePptxSlide | undefined): Set<string> {
  const ids = new Set<string>()
  const visit = (elements: readonly EditablePptxElement[]) => {
    for (const el of elements) {
      if (el.type === "image") ids.add(el.id)
      else if (el.type === "group") visit(el.children)
    }
  }
  if (targetSlide) visit(targetSlide.elements)
  return ids
}

watch(
  () => props.editor.activeSlideIndex.value,
  () => {
    editingElementId.value = null
    activeGuides.value = []
    dragPreviewBoxes.value = {}
    revokeObjectUrls(activeImageIds(slide.value))
  },
)

watch(
  () => props.editor.deck.value,
  (nextDeck, prevDeck) => {
    if (nextDeck !== prevDeck) revokeObjectUrls()
  },
)

onBeforeUnmount(() => {
  detachWindowPointerListeners()
  revokeObjectUrls()
})

defineExpose({
  focus: () => stageRootRef.value?.focus(),
  startInlineEdit: (elementId: string) => {
    const el = slide.value?.elements.find((e) => e.id === elementId)
    if (el) onElementDoubleClick(el)
  },
  commitInlineEdit: () => {
    if (!editingElementId.value) return
    const el = slide.value?.elements.find((e) => e.id === editingElementId.value)
    if (el) commitInlineEdit(el)
  },
  cancelInlineEdit: () => {
    editingElementId.value = null
  },
})
</script>

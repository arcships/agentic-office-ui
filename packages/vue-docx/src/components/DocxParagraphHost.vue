<template>
  <!-- Default: one contenteditable root whose innerHTML is the rendered
       paragraph. Mirror mode keeps a single root too, so attribute fallthrough
       never warns; the visible text moves into a child and the overlay
       textarea is teleported to `<body>`. -->
  <div
    v-if="!staticInput"
    ref="paragraphEl"
    class="docx-paragraph-host docx-viewer-paragraph"
    :class="paragraphClasses"
    :contenteditable="editable ? 'true' : undefined"
    :data-docx-paragraph-host="true"
    :data-docx-paragraph-node-index="paragraphIndex"
    :data-docx-source-id="sourceId"
    :data-testid="hasRenderedTocEntries ? 'editor-toc-container' : 'editor-paragraph'"
    :data-node-index="paragraphIndex"
    :suppresscontenteditablewarning="editable ? 'true' : undefined"
    :dir="paragraph.style?.direction"
    :style="paragraphStyle"
    :spellcheck="editable ? 'true' : undefined"
    @input="onInput"
    @mousedown="onMouseDown($event)"
    @pointerdown="onPointerDown"
    @mouseup="onMouseUp($event)"
    @keydown="onKeydown"
    @keyup="onKeyup"
    @click="onClick"
    @focus="onFocus"
    @blur="onBlur"
    @compositionstart="onCompositionStart"
    @compositionend="onCompositionEnd"
    @paste="onPaste"
    v-html="visibleHtml"
  />
  <div
    v-else
    ref="paragraphEl"
    class="docx-paragraph-host docx-viewer-paragraph"
    :class="[paragraphClasses, mirrorInput ? 'docx-paragraph-host--mirror' : 'docx-paragraph-host--cursor-agent']"
    :data-docx-paragraph-host="true"
    :data-docx-paragraph-node-index="paragraphIndex"
    :data-docx-source-id="sourceId"
    :data-testid="hasRenderedTocEntries ? 'editor-toc-container' : 'editor-paragraph'"
    :data-node-index="paragraphIndex"
    :dir="paragraph.style?.direction"
    :style="[paragraphStyle, mirrorHostStyle]"
    @mousedown="onMouseDown($event)"
    @pointerdown="onPointerDown"
    @mouseup="onMouseUp($event)"
    @keydown="onKeydown"
    @keyup="onKeyup"
    @click="onClick"
    @focus="onFocus"
    @blur="onBlur"
  >
    <div class="docx-paragraph-host__static" v-html="visibleHtml" />
    <textarea
      v-if="mirrorActive"
      ref="mirrorEl"
      class="docx-paragraph-mirror"
      :aria-label="m.docx.editor.paragraphText"
      data-docx-pagination-ignore="true"
      :style="mirrorStyle"
      @input="onMirrorInput"
      @select="onMirrorSelection"
      @blur="onMirrorBlur($event)"
      @compositionstart="onCompositionStart"
      @compositionend="onCompositionEnd"
    />
  </div>
</template>

<script setup lang="ts">
import { ref, computed, inject, watch, nextTick, onBeforeUnmount, onMounted, onUnmounted } from "vue"
import type {
  DocxFloatingPageOriginPx,
  DocxEditorController,
  DocxRevisionDisplay,
  DocxTextRange,
  NumberingDefinitionSet,
  ParagraphNode,
  ParagraphNumberingLabel,
  DocxDocumentTheme,
} from "@arcships/docx-core"
import {
  DOCX_CLIPBOARD_MIME,
  buildParagraphPretextLayoutSource,
  compareTextRangeBoundaries,
  layoutParagraphPretextSource,
  normalizeTextRange,
  paragraphAvailableTextWidthPx,
  paragraphText,
  paragraphIsList,
  paragraphTypographyStyle,
  estimateParagraphLineHeightPx,
  findDocumentSectionNodes,
  reviewDisplayParagraph,
} from "@arcships/docx-core"
import { renderParagraphRuns, type ParagraphRunRenderOptions } from "../render/paragraph-runs"
import {
  htmlHasAutonomousLayout,
  renderDeterministicLineBoxesFromLines,
  sliceInlineHtmlByTextRanges,
  wrapHtmlInDeterministicLineBoxes,
  type HtmlLineSliceRange,
} from "../render/paragraph-lines"
import { useDocxMessages } from "../i18n"
import { paragraphStyleToCss } from "../render/paragraph-style"
import { renderStaticHtml } from "../render/static-html"
import { renderParagraphRepairWindow } from "../render/paragraph-repair-window"
import { paragraphRepairWindowKey } from "../composables/paragraph-repair-window-context"
import {
  docxTextRangeFromDomSelection,
  restoreDomSelectionFromTextRange,
  syncDomSelectionToEditor,
  readDocxTextHostText,
  displayTextRangeToSourceTextRange,
  paragraphDisplayOffsetToSourceOffset,
  paragraphSourceOffsetToDisplayOffset,
  textOffsetAtDomPoint,
} from "../composables/editor-selection"
import { docxBookmarkNameFromClick } from "../composables/docx-bookmarks"
import {
  beginDocxPointerSelection,
  domPointAtTextOffset,
} from "../composables/docx-pointer-selection"
import {
  DOCX_INPUT_SURFACE_KEY,
  type DocxInputSurface,
} from "../composables/docx-input-surface"

// ── Props ──────────────────────────────────────────────────────────
const props = withDefaults(
  defineProps<{
    paragraph: ParagraphNode
    paragraphIndex: number
    /** Source id consumed by block/word geometry (`data-docx-source-id`). */
    sourceId?: string
    editable?: boolean
    /**
     * `"mirror"` renders the paragraph statically and edits it through a single
     * overlay textarea (reference architecture); the default keeps the host
     * contenteditable.
     */
    inputSurface?: DocxInputSurface
    /** Page zoom factor; the teleported overlay re-measures when it changes. */
    zoomFactor?: number
    /**
     * Whether this paragraph owns the mirror overlay. The page body owns the
     * state so a re-paginated segment re-render cannot drop it.
     */
    mirrorOpen?: boolean
    /** Caret the page body wants restored when the overlay re-attaches. */
    mirrorCaret?: number
    documentTheme?: DocxDocumentTheme
    controller?: DocxEditorController
    numberingLabel?: string | ParagraphNumberingLabel
    numberingDefinitions?: NumberingDefinitionSet
    /** Zero the space after this paragraph (same-list neighbours collapse it). */
    suppressSpacingAfter?: boolean
    /** Zero the space before this paragraph (same-list neighbours collapse it). */
    suppressSpacingBefore?: boolean
    /** Merge this paragraph's top border with the preceding matching paragraph. */
    mergeBorderTop?: boolean
    /** Merge this paragraph's bottom border with the following matching paragraph. */
    mergeBorderBottom?: boolean
    /** Amount to subtract from margin-top: Word gaps merge as max(prev after, before). */
    spacingBeforeCollapsePx?: number
    /** Resolved `w:beforeAutospacing` gap in CSS pixels (0 when unused). */
    autoSpacingBeforePx?: number
    /** Resolved `w:afterAutospacing` gap in CSS pixels (0 when unused). */
    autoSpacingAfterPx?: number
    /** Document `w:defaultTabStop` in CSS pixels; 48px (Word) when omitted. */
    defaultTabStopPx?: number
    docGridLinePitchPx?: number
    showTrackedChanges?: boolean
    /** `inline`, `balloons` or `none`; omitted keeps historical inline markup. */
    revisionDisplay?: DocxRevisionDisplay
    showCommentHighlights?: boolean
    pageNumber?: number
    totalPages?: number
    pageNumberFormat?: string
    sectionPages?: number
    resolveStyleRefFieldValue?: (
      target: string,
      beforeNodeIndex?: number,
    ) => string | undefined
    resolveBookmarkFieldValue?: (target: string) => string | undefined
    resolveBookmarkPageNumber?: (target: string) => number | undefined
    fieldResolutionNodeIndex?: number
    withinHeaderFooter?: boolean
    headerFooterRegion?: "header" | "footer"
    /** Part name of the header/footer story this paragraph belongs to. */
    headerFooterPartName?: string
    /** Story-local node index (`ni`) of a header/footer paragraph. */
    sectionStoryNodeIndex?: number
    noteMarkerLabels?: { footnote?: Map<number, string>; endnote?: Map<number, string> }
    skipImageChildIndexes?: readonly number[]
    /** Page-relative origin used to place margin/page/column anchored images. */
    floatingPageOriginPx?: DocxFloatingPageOriginPx
    /** Space to insert above the paragraph so it clears an overflowing float. */
    wrapClearanceTopPx?: number
    /**
     * Render only this wrap-line slice of the paragraph (pagination/columns).
     * The host clips overflow and offsets the content so the slice starts at
     * its own top edge. Ignored while editing.
     */
    wrappedImageBodyWidthPx?: number
    lineRange?: {
      startLineIndex: number
      endLineIndex: number
      totalLineCount: number
      lineHeightPx: number
    }
    /** Internal `#bookmark` link clicked in this paragraph. */
    onInternalLinkClick?: (bookmarkName: string) => void
    /** Transient highlight after the viewer revealed this bookmark target. */
    bookmarkTarget?: boolean
    /** Computed TOC entries for a result-less TOC field in this paragraph. */
    tocEntries?: { text: string; level: number; page: number }[]
    /** Render fixed-height `div.docx-line` boxes in non-editing view mode. */
    deterministicLineBoxes?: boolean
  }>(),
  {
    editable: false,
    inputSurface: "contenteditable",
    documentTheme: "light" as DocxDocumentTheme,
    revisionDisplay: "inline" as DocxRevisionDisplay,
    deterministicLineBoxes: true,
  }
)

const tocEntriesForFieldRaw = inject("docx-toc-entries", undefined) as unknown as { value?: { text: string; level: number; page: number }[] } | undefined
const tocEntriesForField = computed(() => tocEntriesForFieldRaw?.value ?? [])

const hasRenderedTocEntries = computed(() =>
  !props.editable &&
  isResultlessTocFieldParagraph(props.paragraph) &&
  (tocEntriesForField.value.length > 0 || (props.tocEntries?.length ?? 0) > 0)
)

function renderTocEntriesHtml(entries: { text: string; level: number; page: number }[]): string {
  const escapeToc = (value: string) => value.replace(/&/g, "&amp;").replace(/</g, "&lt;")
  return entries.map((entry) => {
    const indent = (entry.level - 1) * 24
    const style = `display:flex;align-items:baseline;margin:0;padding-left:${indent}px`
    const leader = `<span data-docx-tab-leader="true" style="flex:1 1 auto;min-width:24px;border-bottom:1px dotted currentColor;transform:translateY(-4px)"></span>`
    return `<div data-testid="editor-paragraph" data-docx-toc-entry="true" style="${style}"><span>${escapeToc(entry.text)}</span><span style="display:inline-block;width:0;overflow:hidden">\t</span>${leader}<span>${entry.page}</span></div>`
  }).join("")
}

function isResultlessTocFieldParagraph(paragraph: ParagraphNode): boolean {
  const xml = paragraph.sourceXml ?? "";
  if (!xml.includes("<w:instrText") || !/TOC /.test(xml)) return false;
  return paragraph.children.every((child) => child.type !== "text" || (child.text ?? "").trim() === "");
}

const emit = defineEmits<{
  textInput: [nodeIndex: number, text: string]
  focus: [nodeIndex: number]
  blur: [nodeIndex: number]
  click: [nodeIndex: number, event: MouseEvent]
  measure: [nodeIndex: number, heightPx: number]
  mirrorActivate: [nodeIndex: number, caret: number]
  mirrorDeactivate: [nodeIndex: number]
}>()

// ── State ──────────────────────────────────────────────────────────
const paragraphEl = ref<HTMLElement | undefined>()
const paragraphClasses = computed(() => ({
  "docx-paragraph-host--editable": props.editable,
  "docx-paragraph-host--active": isActiveParagraph.value,
  "docx-paragraph-host--bookmark-target": props.bookmarkTarget,
}))
const injectedInputSurface = inject(DOCX_INPUT_SURFACE_KEY, undefined)
const effectiveInputSurface = computed<DocxInputSurface>(() => {
  if (props.inputSurface === "cursor-agent") return "cursor-agent"
  if (injectedInputSurface === "cursor-agent" && !props.withinHeaderFooter) return "cursor-agent"
  return props.inputSurface
})
const mirrorEl = ref<HTMLTextAreaElement | undefined>()
const mirrorActive = computed(
  () => mirrorInput.value && props.mirrorOpen === true
)
const mirrorInput = computed(() => props.editable && effectiveInputSurface.value === "mirror")
const cursorAgentInput = computed(() => props.editable && effectiveInputSurface.value === "cursor-agent")
const staticInput = computed(() => mirrorInput.value || cursorAgentInput.value)
const mirrorValue = computed(() => paragraphText(displayParagraph.value))
const mirrorDraftValue = computed(() => draftText.value ?? mirrorValue.value)
function liveMirrorText(): string {
  const controller = props.controller
  if (!controller || isSectionStory.value) return mirrorValue.value
  const current = controller.model.nodes[props.paragraphIndex]
  if (!current || current.type !== "paragraph") return mirrorValue.value
  return paragraphText(reviewDisplayParagraph(current, effectiveRevisionDisplay.value))
}
// Absolute inside the paragraph (the reference textarea sits inside the
// wrapped-paragraph surface): it scrolls with the page, inherits the zoom
// transform, and its rect never has to be tracked. Nothing here is reactive.
// Containing block for the absolute overlay: without it `inset: 0` resolves
// against the page and the textarea covers every paragraph below this one.
const mirrorHostStyle: Record<string, string> = { position: "relative" }

const mirrorStyle: Record<string, string> = {
  position: "absolute",
  inset: "0",
  width: "100%",
  height: "100%",
  margin: "0",
  padding: "inherit",
  border: "0",
  outline: "none",
  resize: "none",
  overflow: "hidden",
  background: "transparent",
  color: "transparent",
  caretColor: "currentColor",
  font: "inherit",
  lineHeight: "inherit",
  letterSpacing: "inherit",
  whiteSpace: "pre-wrap",
  zIndex: "30",
}

watch(
  mirrorActive,
  (active) => {
    if (active) reattachMirror()
  },
  { immediate: true }
)

/**
 * The page re-paginates after a commit and may re-create this host. Re-seed the
 * overlay from the model and restore the caret the page body kept, so typing
 * survives the segment re-render.
 */
let pendingMirrorRange: { start: number; end: number } | undefined
let pendingMirrorPress: { caret?: number } | undefined

function reattachMirror(): void {
  nextTick(() => {
    const el = mirrorEl.value
    if (!el || !mirrorActive.value) return
    const value = liveMirrorText()
    const focused = paragraphEl.value?.ownerDocument?.activeElement === el
    if (!focused) {
      // Focus happens once per activation; a re-render must not steal it back
      // from another control.
      el.value = value
      if (pendingMirrorRange) {
        const range = pendingMirrorRange
        pendingMirrorRange = undefined
        const start = Math.max(0, Math.min(range.start, value.length))
        const end = Math.max(start, Math.min(range.end, value.length))
        el.focus?.({ preventScroll: true })
        el.setSelectionRange?.(start, end)
        syncMirrorSelection()
        return
      }
      const caret = Math.max(
        0,
        Math.min(props.mirrorCaret ?? value.length, value.length)
      )
      el.focus?.({ preventScroll: true })
      el.setSelectionRange?.(caret, caret)
      return
    }
    if (el.value === value) return
    // The model is authoritative after undo/redo/commands: re-seed in place.
    const start = Math.max(
      0,
      Math.min(el.selectionStart ?? value.length, value.length)
    )
    const end = Math.max(
      start,
      Math.min(el.selectionEnd ?? start, value.length)
    )
    el.value = value
    el.setSelectionRange?.(start, end)
  })
}



const draftText = ref<string | null>(null)
const draftDirty = ref(false)
const isComposing = ref(false)
let draftBaseText: string | undefined
let draftDocumentNonce: number | undefined
let unregisterDraftFlusher: (() => void) | undefined

// ── Computed ───────────────────────────────────────────────────────
/**
 * Paragraph as drawn for the current review mode. The source paragraph stays
 * untouched: balloon/none only hide deleted runs from the display text, while
 * the editing model and export keep every revision.
 */
const effectiveRevisionDisplay = computed<DocxRevisionDisplay>(() =>
  props.showTrackedChanges ? props.revisionDisplay : "none"
)
const displayParagraph = computed(() =>
  reviewDisplayParagraph(props.paragraph, effectiveRevisionDisplay.value)
)

const isActiveParagraph = computed(() => {
  if (!props.editable || !props.controller) return false
  const sel = props.controller.selection
  if (sel.kind === "paragraph") {
    return sel.nodeIndex === props.paragraphIndex
  }
  return false
})


const m = useDocxMessages()
const readRepairWindow = inject(paragraphRepairWindowKey, undefined)
const repairWindow = computed(() => {
  if (!readRepairWindow || props.editable || props.withinHeaderFooter || !props.lineRange) return undefined
  const start = props.lineRange.startLineIndex
  const window = readRepairWindow(props.paragraphIndex, start)
  if (!window) return undefined
  const style = renderParagraphRepairWindow("", window, start, window.phase)
  return style && { window, start, style }
})

const paragraphStyle = computed<Record<string, any>>(() => {
  const resolved: Record<string, any> = {
    "--docx-editor-placeholder": m.value.docx.editor.placeholder,
    ...paragraphStyleToCss(props.paragraph, {
      numberingDefinitions: props.numberingDefinitions,
      autoSpacingBeforePx: props.autoSpacingBeforePx,
      autoSpacingAfterPx: props.autoSpacingAfterPx,
      suppressSpacingBefore: props.suppressSpacingBefore,
      suppressSpacingAfter: props.suppressSpacingAfter,
      mergeBorderTop: props.mergeBorderTop,
      mergeBorderBottom: props.mergeBorderBottom,
    }),
    // Keep the shared paragraph typography (alignment/direction) too.
    ...paragraphTypographyStyle(props.paragraph.style),
  }
  const collapseBeforePx = props.spacingBeforeCollapsePx ?? 0
  if (collapseBeforePx > 0) {
    const resolvedMarginTopPx = Number.parseFloat(String(resolved.marginTop ?? ""))
    if (Number.isFinite(resolvedMarginTopPx)) {
      resolved.marginTop = `${Math.max(0, resolvedMarginTopPx - collapseBeforePx)}px`
    }
  }
  // Word sizes every line from its calibrated font metrics and applies the
  // auto multiple linearly (round 228 calibration). The browser's `normal`
  // under-reports CJK faces, so an explicit value is required in all rules.
  const paragraphLineHeightPx = estimateParagraphLineHeightPx(
    props.paragraph,
    props.docGridLinePitchPx
  )
  resolved.lineHeight = `${Number(Math.max(1, paragraphLineHeightPx).toFixed(2))}px`
  // An empty paragraph has no inline content, so the browser gives its block
  // no line box (height collapses to ~font-size). Word still gives every
  // paragraph a first line of full line height (issue202605 empty rows).
  resolved.minHeight = resolved.lineHeight
  // Word grows a top-and-bottom wrapped text box's anchor paragraph to the box
  // height (Confirmatory_Affidavit: +57px). We draw synthetic text boxes as an
  // absolute overlay, so the DOM box would stay one line tall and the measured
  // feedback would undo the estimate — pin the anchor paragraph min-height.
  let floatingAnchorHeightPx = 0
  for (const child of props.paragraph.children ?? []) {
    if (child.type !== "image") continue
    const image = child as {
      syntheticTextBox?: boolean
      heightPx?: number
      floating?: { wrapType?: string }
    }
    if (
      image.syntheticTextBox &&
      image.floating?.wrapType === "topAndBottom" &&
      Number.isFinite(image.heightPx) &&
      (image.heightPx as number) > floatingAnchorHeightPx
    ) {
      floatingAnchorHeightPx = image.heightPx as number
    }
  }
  if (floatingAnchorHeightPx > 0) {
    // Word keeps the paragraph's own line under the box: anchor = line + box.
    const anchorHeightPx = floatingAnchorHeightPx + paragraphLineHeightPx
    const currentMinHeightPx = Number.parseFloat(String(resolved.minHeight ?? "0"))
    if (!(currentMinHeightPx >= anchorHeightPx)) {
      resolved.minHeight = `${anchorHeightPx.toFixed(2)}px`
    }
  }
  // A floating image that outlives this paragraph is cleared by pushing the next
  // paragraph below it; the paragraph's own spacing-before still applies.
  const wrapClearanceTopPx = Math.max(0, Math.round(props.wrapClearanceTopPx ?? 0))
  if (wrapClearanceTopPx > 0) {
    const modelMarginTopPx = Number.parseFloat(String(resolved.marginTop ?? ""))
    const baseMarginTopPx = Number.isFinite(modelMarginTopPx) ? modelMarginTopPx : 0
    resolved.marginTop = `${baseMarginTopPx + wrapClearanceTopPx}px`
  }

  const lineRange = props.lineRange
  if (lineRange) {
    const lineHeightPx = Math.max(1, Math.round(lineRange.lineHeightPx))
    const startLineIndex = Math.max(0, Math.round(lineRange.startLineIndex))
    const endLineIndex = Math.max(
      startLineIndex + 1,
      Math.round(lineRange.endLineIndex)
    )
    const sliceLineCount = endLineIndex - startLineIndex
    const marginTopPx = Number.parseFloat(String(resolved.marginTop ?? ""))
    const marginBottomPx = Number.parseFloat(String(resolved.marginBottom ?? ""))
    const keepsTopSpacing = startLineIndex === 0
    const keepsBottomSpacing = endLineIndex >= lineRange.totalLineCount
    const coversWholeParagraph = keepsTopSpacing && keepsBottomSpacing
    const topSpacingPx = keepsTopSpacing && Number.isFinite(marginTopPx)
      ? marginTopPx
      : 0
    const bottomSpacingPx = keepsBottomSpacing && Number.isFinite(marginBottomPx)
      ? marginBottomPx
      : 0
    // Pull the paragraph up so the first line of the slice lands at the top of
    // the slot, then clip everything after the slice. Editable slices use
    // `clip` rather than `hidden`: a scroll container would let focus scroll
    // the full paragraph inside the fragment and reveal the wrong lines.
    if (!coversWholeParagraph) {
      // Slice only. A full-range lineRange is just the split path's way of
      // emitting an ordinary paragraph: applying the slice height formula there
      // double-counts the bottom spacing (13.1_IEEE: height 68+13 while
      // margin-bottom 13 also stayed).
      // For continuation slices (startLineIndex > 0), offset the inner content
      // wrapper instead of applying a negative margin-top on the host, which
      // shifts the host upward into the page header and clips from the top.
      resolved.marginTop = startLineIndex > 0 ? "0px" : `${topSpacingPx}px`
      resolved.marginBottom = `${bottomSpacingPx}px`
      resolved.height = `${Math.max(
        lineHeightPx,
        sliceLineCount * lineHeightPx + topSpacingPx + bottomSpacingPx
      )}px`
      resolved.overflow = props.editable ? "clip" : "hidden"
      if (startLineIndex > 0 && props.editable) {
        // `overflow: clip` alone does not create a BFC; prevent the inner
        // line-slice negative margin-top from collapsing out of the host.
        resolved.display = "flow-root"
      }
    }
    const repair = repairWindow.value
    if (repair) {
      resolved.height = repair.style.height
      if (repair.style.marginTop !== undefined) resolved.marginTop = repair.style.marginTop
    }
  }

  return resolved
})

/**
 * Header/footer paragraphs render inside a story, not the body: their index is
 * a per-page rendering key and the text lives in `metadata`. Editing keeps the
 * draft handling but skips every body-selection/structural path.
 */
const isSectionStory = computed(
  () => props.withinHeaderFooter === true && typeof props.headerFooterPartName === "string"
)

/** Source paragraph for revision offsets; the rendered prop may be a display clone. */
const sourceParagraph = computed<ParagraphNode>(() => {
  const controller = props.controller
  if (isSectionStory.value) {
    const partName = props.headerFooterPartName
    const region = props.headerFooterRegion
    const nodeIndex = props.sectionStoryNodeIndex
    if (controller && partName && region && nodeIndex !== undefined) {
      const node = findDocumentSectionNodes(controller.model, region, partName)?.[nodeIndex]
      if (node?.type === "paragraph") return node
    }
  } else {
    const node = controller?.model.nodes[props.paragraphIndex]
    if (node?.type === "paragraph") return node
  }
  return props.paragraph
})

function sectionStoryParagraphText(): string | undefined {
  const controller = props.controller
  const partName = props.headerFooterPartName
  const region = props.headerFooterRegion
  const nodeIndex = props.sectionStoryNodeIndex
  if (!controller || !partName || !region || nodeIndex === undefined) return undefined
  const nodes = findDocumentSectionNodes(controller.model, region, partName)
  const node = nodes?.[nodeIndex]
  return node?.type === "paragraph"
    ? paragraphText(reviewDisplayParagraph(node, effectiveRevisionDisplay.value))
    : undefined
}

const visibleHtml = computed(() => {
  const html = displayHtml.value
  const repair = repairWindow.value
  if (repair) {
    return renderParagraphRepairWindow(html, repair.window, repair.start, repair.window.phase)?.html ?? html
  }
  const lineRange = props.lineRange
  if (
    lineRange &&
    lineRange.startLineIndex > 0 &&
    !(lineRange.startLineIndex === 0 && lineRange.endLineIndex >= lineRange.totalLineCount)
  ) {
    const offsetPx = Math.round(lineRange.startLineIndex) * Math.max(1, Math.round(lineRange.lineHeightPx))
    return `<div data-docx-line-slice="true" style="margin-top:-${offsetPx}px">${html}</div>`
  }
  return html
})

const displayHtml = computed(() => {
  if (tocEntriesForField.value.length && isResultlessTocFieldParagraph(props.paragraph)) {
    return renderTocEntriesHtml(tocEntriesForField.value);
  }
  // A result-less TOC field renders the computed entries (heading text +
  // dotted leader + page number) instead of the empty field runs.
  if (props.tocEntries?.length && isResultlessTocFieldParagraph(props.paragraph)) {
    return renderTocEntriesHtml(props.tocEntries);
  }
  const theme = props.documentTheme
  const paddingLeft = String(paragraphStyle.value.paddingLeft ?? "0")
  const paddingLeftPx = (Number.parseFloat(paddingLeft) || 0) * (paddingLeft.endsWith("pt") ? 4 / 3 : 1)
  const runOptions: ParagraphRunRenderOptions = {
    showTrackedChanges: props.showTrackedChanges,
    revisionDisplay: effectiveRevisionDisplay.value,
    showCommentHighlights: props.showCommentHighlights,
    numberingDefinitions: props.numberingDefinitions,
    defaultTabStopPx: props.defaultTabStopPx,
    withinHeaderFooter: props.withinHeaderFooter,
    headerFooterRegion: props.headerFooterRegion,
    pageNumberFormat: props.pageNumberFormat,
    sectionPages: props.sectionPages,
    resolveStyleRefFieldValue: props.resolveStyleRefFieldValue
      ? (target: string) =>
          props.resolveStyleRefFieldValue?.(
            target,
            props.fieldResolutionNodeIndex,
          )
      : undefined,
    resolveBookmarkFieldValue: props.resolveBookmarkFieldValue,
    resolveBookmarkPageNumber: props.resolveBookmarkPageNumber,
    skipFloatingImages: props.editable,
    renderWrappedFloatingImages: props.editable,
    wrappedImageParagraphPaddingLeftPx: paddingLeftPx,
    wrappedImageBodyWidthPx: props.lineRange ? undefined : props.wrappedImageBodyWidthPx,
    noteMarkerLabels: props.noteMarkerLabels,
    skipImageChildIndexes: props.skipImageChildIndexes,
    imageAltText: m.value.docx.image.alt,
    imageMissingText: m.value.docx.image.missing,
    drawingLabels: m.value.docx.drawing,
    // Editable body paragraphs expose the link range so the link hover card can
    // select the linked text before editing or removing the link.
    emitLinkRangeAttributes: props.editable && Boolean(props.controller) && !props.withinHeaderFooter,
    emitTextRangeAttributes: true,
    paragraphSourceId: props.sourceId,
  }

  const numberingLabel =
    typeof props.numberingLabel === "string"
      ? { text: props.numberingLabel }
      : props.numberingLabel

  const vnodes = renderParagraphRuns(
    displayParagraph.value,
    `p-${props.paragraphIndex}`,
    theme,
    numberingLabel,
    props.onInternalLinkClick,
    props.floatingPageOriginPx,
    undefined,
    props.pageNumber,
    props.totalPages,
    runOptions
  )

  const result = Array.isArray(vnodes) ? vnodes : [vnodes]
  const rawHtml = result.map((v) => renderStaticHtml(v)).join("")
  if (
    (props.editable && !cursorAgentInput.value) ||
    !props.deterministicLineBoxes ||
    props.withinHeaderFooter ||
    props.paragraphIndex < 0
  ) {
    return rawHtml
  }
  // Keep view-mode line-box height aligned with `paragraphStyle`'s CSS
  // line-height (never apply docGrid snapping unless the host already does,
  // and skip negative-index header/footer/footnote paragraphs).
  const lineHeightPx = estimateParagraphLineHeightPx(displayParagraph.value)
  // Wire single-source Pretext line boxes (`white-space:nowrap`, exact line
  // height, optional fallback micro scaleX clamp) for standard body paragraphs
  // whose inline HTML maps 1:1 to character offsets.
  const canUsePretextLines =
    !props.lineRange &&
    Number.isFinite(props.wrappedImageBodyWidthPx) &&
    (props.wrappedImageBodyWidthPx as number) > 0 &&
    !htmlHasAutonomousLayout(rawHtml) &&
    !rawHtml.includes("<img") &&
    !rawHtml.includes("<br") &&
    !rawHtml.includes("data-docx-numbering-label") &&
    !rawHtml.includes("data-docx-note-marker") &&
    !rawHtml.includes("data-docx-tracked-change")
  if (canUsePretextLines) {
    const budgetWidthPx = paragraphAvailableTextWidthPx(
      displayParagraph.value,
      props.wrappedImageBodyWidthPx as number,
      props.numberingDefinitions
    )
    const source = buildParagraphPretextLayoutSource(displayParagraph.value, {
      defaultTabStopPx: props.defaultTabStopPx ?? 48,
      maxLineWidthPx: budgetWidthPx,
    })
    const pretextLayout =
      source && !source.text.includes("\t") && !source.text.includes("\n")
        ? layoutParagraphPretextSource(
            displayParagraph.value,
            source,
            budgetWidthPx,
            lineHeightPx,
            []
          )
        : undefined
    if (pretextLayout && pretextLayout.lines.length > 0) {
      const ranges: HtmlLineSliceRange[] = [];
      let valid = true;
      for (let i = 0; i < pretextLayout.lines.length; i += 1) {
        const line = pretextLayout.lines[i]!;
        if (line.fragments.length === 0) {
          valid = false;
          break;
        }
        const firstFrag = line.fragments[0]!;
        const lastFrag = line.fragments[line.fragments.length - 1]!;
        const measuredWidthPx = lastFrag.x + lastFrag.width;
        const heightPx = Math.max(1, line.metrics?.heightPx ?? lineHeightPx);
        ranges.push({
          startOffset: firstFrag.startOffset,
          endOffset: lastFrag.endOffset,
          heightPx,
          ascentPx: line.metrics?.ascentPx,
          measuredWidthPx,
          budgetWidthPx,
        });
      }
      if (valid) {
        const sliced = sliceInlineHtmlByTextRanges(rawHtml, ranges);
        if (sliced && sliced.length > 0) {
          return renderDeterministicLineBoxesFromLines(sliced);
        }
      }
    }
  }
  return wrapHtmlInDeterministicLineBoxes(rawHtml, {
    lineHeightPx,
  })
})

function readCurrentDomText(): string {
  const root = paragraphEl.value
  if (!root) return ""
  // Test renderers (and some host shims) expose only textContent.
  if (!root.childNodes) return root.textContent ?? ""
  // The shared reader skips numbering labels, note markers and tracked-change
  // deletion/move-from runs, which are rendered but are not paragraph text.
  return readDocxTextHostText(root)
}

function syncDraftFromDom(): void {
  if (!props.editable || !paragraphEl.value) return
  const domText = readCurrentDomText()
  if (draftText.value === null) {
    draftBaseText = paragraphText(displayParagraph.value)
    draftDocumentNonce = props.controller?.documentLoadNonce
  }
  draftText.value = domText
  draftDirty.value = domText !== paragraphText(displayParagraph.value)
}

function clearDraft(): void {
  draftText.value = null
  draftDirty.value = false
  draftBaseText = undefined
  draftDocumentNonce = undefined
}

function commitDraft(requireUnchangedBase = false): void {
  if (draftText.value === null || !draftDirty.value) {
    clearDraft()
    return
  }
  if (requireUnchangedBase) {
    const controller = props.controller
    if (isSectionStory.value) {
      // A header/footer draft is validated against its own story: the paragraph
      // lives in `metadata`, not in the body node list.
      const currentStoryText = sectionStoryParagraphText()
      if (
        !controller ||
        draftDocumentNonce !== controller.documentLoadNonce ||
        currentStoryText === undefined ||
        currentStoryText !== (draftBaseText ?? paragraphText(displayParagraph.value))
      ) {
        clearDraft()
        return
      }
    } else {
      const currentParagraph = controller?.model.nodes[props.paragraphIndex]
      if (
        !controller ||
        draftDocumentNonce !== controller.documentLoadNonce ||
        !currentParagraph ||
        currentParagraph.type !== "paragraph" ||
        paragraphText(reviewDisplayParagraph(currentParagraph, effectiveRevisionDisplay.value)) !==
          (draftBaseText ?? paragraphText(displayParagraph.value))
      ) {
        // The document changed under the draft (import/new document/external
        // edit). Dropping the stale draft is safer than writing it elsewhere.
        clearDraft()
        return
      }
    }
  }
  const text = draftText.value
  clearDraft()
  emit("textInput", props.paragraphIndex, text)
}

function flushDraft(): void {
  if (!props.controller) return
  if (props.editable) syncDraftFromDom()
  commitDraft(true)
}

// ── Event handlers ─────────────────────────────────────────────────
function selectionRoot(): HTMLElement | undefined {
  const element = paragraphEl.value
  return (element?.closest?.(".docx-editor-viewer") as HTMLElement | undefined) ?? element
}

function syncCurrentSelection(options?: { preservePendingRunStyle?: boolean }): void {
  // Header/footer stories have no body location to mirror a DOM range onto:
  // their paragraphs carry negative indices on purpose.
  if (isSectionStory.value) return
  const root = selectionRoot()
  if (!root || !props.controller) return
  syncDomSelectionToEditor(props.controller, root, undefined, {
    ...options,
    revisionDisplay: effectiveRevisionDisplay.value,
  })
}

/** The paragraph's live text: the overlay owns it while the mirror is open. */
function currentParagraphText(): string {
  if (mirrorInput.value && mirrorActive.value && mirrorEl.value) {
    return mirrorEl.value.value
  }
  return readCurrentDomText()
}

function currentSelectionOffsets(textLength: number): { start: number; end: number } {
  if (mirrorInput.value && mirrorActive.value && mirrorEl.value) {
    const el = mirrorEl.value
    const start = Math.max(0, Math.min(el.selectionStart ?? 0, textLength))
    const end = Math.max(start, Math.min(el.selectionEnd ?? start, textLength))
    return { start, end }
  }
  syncCurrentSelection()
  const range = props.controller?.activeTextRange
  const startsHere = range?.start.location.kind === "paragraph" &&
    range.start.location.nodeIndex === props.paragraphIndex
  const endsHere = range?.end.location.kind === "paragraph" &&
    range.end.location.nodeIndex === props.paragraphIndex
  if (range && startsHere && endsHere) {
    return {
      start: Math.max(
        0,
        Math.min(
          paragraphSourceOffsetToDisplayOffset(
            sourceParagraph.value,
            effectiveRevisionDisplay.value,
            range.start.offset
          ),
          textLength
        )
      ),
      end: Math.max(
        0,
        Math.min(
          paragraphSourceOffsetToDisplayOffset(
            sourceParagraph.value,
            effectiveRevisionDisplay.value,
            range.end.offset
          ),
          textLength
        )
      ),
    }
  }
  return { start: textLength, end: textLength }
}

function restoreControllerSelection(focus = true): void {
  const controller = props.controller
  const root = selectionRoot()
  const range = controller?.activeTextRange
  if (!controller || !root || !range) return
  void nextTick(() => {
    restoreDomSelectionFromTextRange(root, range, {
      focus,
      sourceModel: controller.model,
      revisionDisplay: effectiveRevisionDisplay.value,
    })
  })
}

function localTextRange(start: number, end: number): DocxTextRange {
  const location = { kind: "paragraph" as const, nodeIndex: props.paragraphIndex }
  return {
    start: { location, offset: start },
    end: { location, offset: end },
  }
}

function deleteExpandedRange(): boolean {
  if (!props.controller) return false
  const currentText = readCurrentDomText()
  const offsets = currentSelectionOffsets(currentText.length)
  let range: DocxTextRange | undefined
  if (offsets.start < offsets.end) {
    range = displayTextRangeToSourceTextRange(
      props.controller.model,
      effectiveRevisionDisplay.value,
      localTextRange(offsets.start, offsets.end)
    )
  } else {
    syncCurrentSelection()
    const activeRange = props.controller.activeTextRange
    if (activeRange && compareTextRangeBoundaries(activeRange.start, activeRange.end) < 0) {
      range = activeRange
    }
  }
  if (!range) return false

  syncDraftFromDom()
  commitDraft()
  const nextRange = props.controller.deleteExpandedSelection(range)
  if (nextRange) restoreControllerSelection()
  return Boolean(nextRange)
}

function deleteAdjacentParagraph(direction: "backward" | "forward"): boolean {
  const controller = props.controller
  if (!controller) return false
  const currentText = readCurrentDomText()
  const offsets = currentSelectionOffsets(currentText.length)
  const atBoundary = direction === "backward"
    ? offsets.start === 0 && offsets.end === 0
    : offsets.start === currentText.length && offsets.end === currentText.length
  if (!atBoundary) return false

  const adjacentIndex = props.paragraphIndex + (direction === "backward" ? -1 : 1)
  const adjacentNode = controller.model.nodes[adjacentIndex]
  if (!adjacentNode || adjacentNode.type !== "paragraph") return false

  syncDraftFromDom()
  commitDraft()
  const range = direction === "backward"
    ? {
        start: {
          location: { kind: "paragraph" as const, nodeIndex: adjacentIndex },
          offset: paragraphText(adjacentNode).length,
        },
        end: {
          location: { kind: "paragraph" as const, nodeIndex: props.paragraphIndex },
          offset: 0,
        },
      }
    : {
        start: {
          location: { kind: "paragraph" as const, nodeIndex: props.paragraphIndex },
          offset: paragraphText(sourceParagraph.value).length,
        },
        end: {
          location: { kind: "paragraph" as const, nodeIndex: adjacentIndex },
          offset: 0,
        },
      }
  const nextRange = controller.deleteExpandedSelection(range)
  if (nextRange) restoreControllerSelection()
  return Boolean(nextRange)
}

function onMirrorInput(event: Event): void {
  if (!props.editable || !props.controller) return
  props.controller.beginSelectionSession("keyboard", { settleAfterMs: 120 })
  const el = event.target as HTMLTextAreaElement
  const base = liveMirrorText()
  if (draftText.value === null) {
    draftBaseText = base
    draftDocumentNonce = props.controller.documentLoadNonce
  }
  draftText.value = el.value
  draftDirty.value = el.value !== base
  // Commit every keystroke, like the reference textarea path: the model owns
  // the text, and nothing re-renders the overlay value underneath the caret.
  if (!isComposing.value) commitDraft(true)
  syncMirrorSelection()
}

function onMirrorSelection(): void {
  if (!mirrorActive.value) return
  syncMirrorSelection()
}

let mirrorSettlingUntil = 0

function onMirrorBlur(event?: FocusEvent): void {
  if (!props.editable || !props.controller) return
  commitDraft(true)
  const nextFocus = event?.relatedTarget as HTMLElement | null | undefined
  if (
    nextFocus?.closest?.(
      ".docx-context-menu, .docx-context-menu-host, .docx-context-menu-backdrop, .docx-toolbar, .docx-toolbar-shell, .docx-selection-anchor, .office-selection-overlay"
    )
  ) {
    return
  }
  // The pointerup/click that follows a pointerdown lands on the host and blurs
  // the overlay immediately. Keep the overlay mounted while this paragraph is
  // the active one and give the caret back, otherwise the click would create
  // and destroy the textarea in the same gesture.
  // During the activation gesture the click that follows pointerdown blurs the
  // freshly mounted overlay; give the caret back so the same gesture cannot
  // mount and immediately discard the input surface.
  if (mirrorActive.value && Date.now() < mirrorSettlingUntil) {
    nextTick(() => {
      const el = mirrorEl.value
      if (!el || !mirrorActive.value) return
      if (paragraphEl.value?.ownerDocument?.activeElement === el) return
      el.focus({ preventScroll: true })
    })
  }
}

/** Activate the overlay textarea for this paragraph with an explicit range. */
function activateMirrorRange(start: number, end: number): void {
  if (!mirrorInput.value || isSectionStory.value) return
  const value = liveMirrorText()
  const safeStart = Math.max(0, Math.min(start, value.length))
  const safeEnd = Math.max(safeStart, Math.min(end, value.length))
  mirrorSettlingUntil = Date.now() + 400
  pendingMirrorRange = { start: safeStart, end: safeEnd }
  emit("mirrorActivate", props.paragraphIndex, safeEnd)
  nextTick(() => {
    const el = mirrorEl.value
    if (!el) return
    const liveValue = liveMirrorText()
    if (el.value !== liveValue) el.value = liveValue
    const clampedStart = Math.max(0, Math.min(safeStart, liveValue.length))
    const clampedEnd = Math.max(clampedStart, Math.min(safeEnd, liveValue.length))
    el.focus?.({ preventScroll: true })
    el.setSelectionRange?.(clampedStart, clampedEnd)
    pendingMirrorRange = undefined
    syncMirrorSelection()
  })
}

/** Project the textarea caret into the controller's text range. */
function syncMirrorSelection(): void {
  const controller = props.controller
  const el = mirrorEl.value
  if (!controller || !el || isSectionStory.value) return
  const value = liveMirrorText()
  const start = Math.max(0, Math.min(el.selectionStart ?? 0, value.length))
  const end = Math.max(start, Math.min(el.selectionEnd ?? start, value.length))
  const location = { kind: "paragraph" as const, nodeIndex: props.paragraphIndex }
  const liveNode = controller.model.nodes[props.paragraphIndex]
  const activeParagraph =
    liveNode && liveNode.type === "paragraph" ? liveNode : sourceParagraph.value
  const toSource = (offset: number): number =>
    paragraphDisplayOffsetToSourceOffset(
      activeParagraph,
      effectiveRevisionDisplay.value,
      offset
    )
  controller.setActiveTextRange(
    {
      start: { location, offset: toSource(start) },
      end: { location, offset: toSource(end) },
    },
    { preservePendingRunStyle: true }
  )
}

function onInput(_event: Event): void {
  if (!props.editable || isComposing.value || cursorAgentInput.value) return
  syncDraftFromDom()
  // Typing expands the range before the draft is committed; keep the caret's
  // pending run style until blur/export applies it to the inserted text.
  syncCurrentSelection({ preservePendingRunStyle: true })
}

let endPointerSelection: (() => void) | undefined

function onMouseDown(event: MouseEvent): void {
  if (event.button !== 2) return
  if (!props.editable || !props.controller || isSectionStory.value) return
  const activeRange = props.controller.activeTextRange
  if (!activeRange) return
  const norm = normalizeTextRange(activeRange)
  if (compareTextRangeBoundaries(norm.start, norm.end) >= 0) return
  if (
    norm.start.location.kind === "paragraph" &&
    norm.end.location.kind === "paragraph" &&
    props.paragraphIndex >= norm.start.location.nodeIndex &&
    props.paragraphIndex <= norm.end.location.nodeIndex
  ) {
    event.preventDefault()
  }
}

function onPointerDown(event?: Event): void {
  if (docxBookmarkNameFromClick(event?.target)) {
    // An internal link is navigation, not a caret move: keep the click from
    // collapsing the selection onto the table-of-contents entry.
    event?.preventDefault()
    return
  }
  if (!props.editable || !props.controller || isSectionStory.value) return
  const pointer = event as PointerEvent | undefined
  if (pointer && typeof pointer.button === "number" && pointer.button !== 0) return
  props.controller.beginSelectionSession("pointer", { settleAfterMs: 250 })
  if (mirrorInput.value && !mirrorActive.value) {
    const control = paragraphEl.value
    const caret = pointer && control
      ? textOffsetAtDomPoint(control, pointer.clientX ?? 0, pointer.clientY ?? 0)
      : undefined
    pendingMirrorPress = { caret }
  }
  startPointerSelection(event)
}

/**
 * A drag that leaves this host must keep selecting into the next paragraph.
 * The hosts are separate `contenteditable` roots, so the browser collapses the
 * range back onto this one; `beginDocxPointerSelection` rebuilds it across
 * hosts and hands the result to the controller (issue #320, Option B).
 */
function startPointerSelection(event?: Event): void {
  const control = paragraphEl.value
  const root = control?.closest?.(
    ".docx-editor-viewer, .docx-viewer-root"
  ) as HTMLElement | null
  if (!control || !root) return
  const pointerEvent = event as PointerEvent | undefined
  endPointerSelection?.()
  // A press on the overlay textarea hit-tests to the textarea, which is not part
  // of the rendered paragraph text. Resolve the anchor from the host's own text
  // offset so the drag can extend across paragraphs.
  const pressTarget = pointerEvent?.target as HTMLElement | undefined
  const onOverlay = Boolean(
    pressTarget?.closest?.("textarea.docx-paragraph-mirror")
  )
  const overlayOffset = onOverlay
    ? textOffsetAtDomPoint(
        control,
        pointerEvent?.clientX ?? 0,
        pointerEvent?.clientY ?? 0
      )
    : undefined
  const anchorPoint =
    overlayOffset === undefined
      ? undefined
      : domPointAtTextOffset(control, overlayOffset)
  endPointerSelection = beginDocxPointerSelection({
    host: control,
    anchorPoint,
    root,
    event: {
      pointerId: pointerEvent?.pointerId,
      clientX: pointerEvent?.clientX ?? 0,
      clientY: pointerEvent?.clientY ?? 0,
    },
    onExtend: () => {
      if (mirrorInput.value) {
        // A drag that crossed hosts owns the selection now; dropping the overlay
        // keeps one selection path live instead of letting the textarea caret
        // overwrite the multi-paragraph range.
        emit("mirrorDeactivate", props.paragraphIndex)
      }
      syncCurrentSelection()
    },
    onEnd: (extended) => {
      endPointerSelection = undefined
      if (extended) syncCurrentSelection()
    },
  })
}

function onMouseUp(event?: MouseEvent): void {
  if (!props.editable || !props.controller || isSectionStory.value) return
  if (event && typeof event.button === "number" && event.button !== 0) return
  if (mirrorInput.value) {
    if (mirrorActive.value && mirrorEl.value) {
      syncMirrorSelection()
    } else if (pendingMirrorPress) {
      const press = pendingMirrorPress
      pendingMirrorPress = undefined
      const root = selectionRoot()
      const sel = root?.ownerDocument?.getSelection?.() ??
        (typeof window !== "undefined" ? window.getSelection() : null)
      const displayRange = sel && root ? docxTextRangeFromDomSelection(sel, root) : undefined
      const normalized = displayRange ? normalizeTextRange(displayRange) : undefined
      const spansMultipleParagraphs = Boolean(
        normalized &&
        (
          normalized.start.location.kind !== "paragraph" ||
          normalized.end.location.kind !== "paragraph" ||
          normalized.start.location.nodeIndex !== normalized.end.location.nodeIndex
        )
      )
      if (spansMultipleParagraphs) {
        syncCurrentSelection()
      } else if (
        normalized &&
        normalized.start.location.kind === "paragraph" &&
        normalized.end.location.kind === "paragraph" &&
        normalized.start.location.nodeIndex === props.paragraphIndex &&
        normalized.end.location.nodeIndex === props.paragraphIndex
      ) {
        activateMirrorRange(normalized.start.offset, normalized.end.offset)
      } else {
        const control = paragraphEl.value
        const caret =
          press.caret ??
          (control && event
            ? textOffsetAtDomPoint(control, event.clientX ?? 0, event.clientY ?? 0)
            : undefined) ??
          liveMirrorText().length
        activateMirrorRange(caret, caret)
      }
    } else {
      syncCurrentSelection()
    }
  } else {
    syncCurrentSelection()
  }
  props.controller.clearSelectionSession("pointer")
  endPointerSelection = undefined
}

function onKeydown(event: KeyboardEvent): void {
  if (!props.editable || !props.controller) return
  if (isComposing.value || event.isComposing) return
  // A header/footer paragraph only holds text: Enter/Backspace/Tab structural
  // commands address body nodes, which this story does not have.
  if (isSectionStory.value) return
  props.controller.beginSelectionSession("keyboard", { settleAfterMs: 120 })

  if (event.key === "Tab" && !event.ctrlKey && !event.metaKey && !event.altKey) {
    const currentText = currentParagraphText()
    if (!paragraphIsList(props.paragraph, currentText)) return
    event.preventDefault()
    syncDraftFromDom()
    commitDraft()
    const changed = props.controller.adjustSelectedListDepth(
      event.shiftKey ? -1 : 1
    )
    if (changed) restoreControllerSelection()
    return
  }

  if (event.key === "Enter" && !event.shiftKey) {
    event.preventDefault()
    const currentText = currentParagraphText()
    const offsets = currentSelectionOffsets(currentText.length)
    const target = { kind: "paragraph" as const, nodeIndex: props.paragraphIndex }
    const result = paragraphIsList(props.paragraph, currentText)
      ? props.controller.insertListItemAfterSelection(
          currentText,
          offsets.start,
          offsets.end,
          target
        )
      : props.controller.splitParagraphAtSelection(
          currentText,
          offsets.start,
          offsets.end,
          target
        )
    if (result) {
      clearDraft()
      restoreControllerSelection()
    }
    return
  }

  if (event.key === "Backspace" || event.key === "Delete") {
    if (deleteExpandedRange()) {
      event.preventDefault()
      return
    }
    const direction = event.key === "Backspace" ? "backward" : "forward"
    if (deleteAdjacentParagraph(direction)) {
      event.preventDefault()
    }
  }
}

function onKeyup(_event: KeyboardEvent): void {
  if (!props.editable || cursorAgentInput.value) return
  if (mirrorInput.value && mirrorActive.value) {
    // Only a diverged model (undo/redo/command) needs a re-seed; re-focusing
    // on every key release keeps the measurement loop repaginating.
    const el = mirrorEl.value
    const current = liveMirrorText()
    if (el && el.value !== current && !isComposing.value) {
      const start = el.selectionStart ?? el.value.length
      const end = el.selectionEnd ?? start
      el.value = current
      const nextStart = Math.max(0, Math.min(start, current.length))
      const nextEnd = Math.max(nextStart, Math.min(end, current.length))
      el.setSelectionRange(nextStart, nextEnd)
    }
    const key = _event?.key ?? ""
    const isSelectionKey =
      Boolean(_event?.shiftKey || _event?.ctrlKey || _event?.metaKey) ||
      key === "Shift" ||
      key === "ArrowLeft" ||
      key === "ArrowRight" ||
      key === "ArrowUp" ||
      key === "ArrowDown" ||
      key === "Home" ||
      key === "End" ||
      key === "PageUp" ||
      key === "PageDown"
    if (
      isSelectionKey ||
      (el && (el.selectionStart ?? 0) !== (el.selectionEnd ?? 0))
    ) {
      syncMirrorSelection()
    }
    return
  }
  syncDraftFromDom()
  syncCurrentSelection()
}

function onClick(event: MouseEvent): void {
  const bookmarkName = docxBookmarkNameFromClick(event.target)
  if (bookmarkName && props.onInternalLinkClick) {
    event.preventDefault()
    event.stopPropagation()
    props.onInternalLinkClick(bookmarkName)
    return
  }
  if (mirrorInput.value && mirrorActive.value && mirrorEl.value) {
    syncMirrorSelection()
  } else {
    syncCurrentSelection()
  }
  emit("click", props.paragraphIndex, event)
}

function onFocus(): void {
  if (!props.editable || cursorAgentInput.value) return
  clearDraft()
  syncCurrentSelection()
  emit("focus", props.paragraphIndex)
}

function onBlur(): void {
  if (!props.editable || cursorAgentInput.value) return
  syncDraftFromDom()
  commitDraft(true)
  // Blur closes the typing burst: the next edit is a new undo step.
  props.controller?.endTextCommitBurst?.()
  emit("blur", props.paragraphIndex)
}

function onCompositionStart(): void {
  isComposing.value = true
  if (isSectionStory.value) return
  props.controller?.beginSelectionSession("composition")
}

function onCompositionEnd(_event: Event): void {
  isComposing.value = false
  if (mirrorInput.value && mirrorActive.value) {
    const el = mirrorEl.value
    if (el) {
      const base = liveMirrorText()
      if (draftText.value === null) {
        draftBaseText = base
        draftDocumentNonce = props.controller?.documentLoadNonce
      }
      draftText.value = el.value
      draftDirty.value = el.value !== base
      commitDraft(true)
      syncMirrorSelection()
    }
    return
  }
  syncDraftFromDom()
  syncCurrentSelection({ preservePendingRunStyle: true })
  if (isSectionStory.value) return
  props.controller?.clearSelectionSession("composition")
}

function clipboardSourcesFromEvent(event: ClipboardEvent): {
  internal: string
  html: string
  rtf: string
  text: string
} {
  const clipboard = event.clipboardData
  return {
    internal: clipboard?.getData(DOCX_CLIPBOARD_MIME) ?? "",
    html: clipboard?.getData("text/html") ?? "",
    rtf: clipboard?.getData("text/rtf") ?? "",
    text: clipboard?.getData("text/plain") ?? "",
  }
}

function onPaste(event: ClipboardEvent): void {
  if (!props.editable || !props.controller) return
  // A header/footer story has no body paste target: let the browser insert the
  // text into the content-editable and commit the flattened result on blur.
  if (isSectionStory.value) return
  const sources = clipboardSourcesFromEvent(event)
  if (!sources.internal && !sources.html && !sources.rtf && !sources.text) {
    // Leave file/image clipboards to the browser instead of swallowing them.
    return
  }

  event.preventDefault()
  const controller = props.controller

  // Flush the live draft first so the model matches the DOM the caret was
  // measured against, then let the controller paste every flavour it received.
  syncDraftFromDom()
  commitDraft(true)
  const currentText = readCurrentDomText()
  currentSelectionOffsets(currentText.length)

  void controller
    .pasteClipboardData({
      internal: sources.internal || undefined,
      html: sources.html || undefined,
      rtf: sources.rtf || undefined,
      text: sources.text || undefined,
    })
    .then((changed) => {
      if (changed) restoreControllerSelection()
    })
}

// ── Watch for model changes (clears draft when paragraph changes externally) ─
watch(
  () => paragraphText(displayParagraph.value),
  () => {
    if (!draftDirty.value) clearDraft()
  }
)

let paragraphResizeObserver: ResizeObserver | undefined

function emitMeasuredHeight(): void {
  // A clipped line-range fragment reports only its slice height; feeding that
  // back as the paragraph height would shrink the paragraph on every pass.
  if (props.lineRange) return
  const element = paragraphEl.value
  if (!element) return
  const marginTopPx = Number.parseFloat(String(paragraphStyle.value.marginTop ?? ""))
  const marginBottomPx = Number.parseFloat(
    String(paragraphStyle.value.marginBottom ?? "")
  )
  const heightPx =
    element.offsetHeight +
    (Number.isFinite(marginTopPx) ? marginTopPx : 0) +
    (Number.isFinite(marginBottomPx) ? marginBottomPx : 0)
  if (Number.isFinite(heightPx) && heightPx > 0) {
    emit("measure", props.paragraphIndex, heightPx)
  }
}

watch(
  [displayHtml, () => paragraphStyle.value.marginTop, () => paragraphStyle.value.marginBottom],
  () => { void nextTick(emitMeasuredHeight) },
  { flush: "post" }
)

onMounted(() => {
  unregisterDraftFlusher = props.controller?.registerTextDraftFlusher(flushDraft)
  void nextTick(emitMeasuredHeight)
  if (typeof ResizeObserver !== "undefined" && paragraphEl.value) {
    paragraphResizeObserver = new ResizeObserver(() => emitMeasuredHeight())
    paragraphResizeObserver.observe(paragraphEl.value)
  }
})

onBeforeUnmount(() => {
  flushDraft()
  paragraphResizeObserver?.disconnect()
  paragraphResizeObserver = undefined
})

onUnmounted(() => {
  if (isComposing.value) props.controller?.clearSelectionSession("composition")
  unregisterDraftFlusher?.()
  unregisterDraftFlusher = undefined
})

// ── Expose ─────────────────────────────────────────────────────────
defineExpose({
  get element() { return paragraphEl.value },
  focus() { paragraphEl.value?.focus() },
  restoreDraft(text: string) {
    draftText.value = text
    draftDirty.value = text !== paragraphText(displayParagraph.value)
    draftBaseText = paragraphText(displayParagraph.value)
    draftDocumentNonce = props.controller?.documentLoadNonce
  },
})
</script>

<style scoped>
/* The static wrapper must not add a layout box: the rendered runs have to lay
   out exactly as they did on the contenteditable root, or every paragraph
   measures a different height and pagination never converges. */
.docx-paragraph-host__static {
  display: contents;
}
.docx-paragraph-mirror::selection {
  background: var(--office-app-accent-ring);
  color: transparent;
}

.docx-paragraph-host :deep(.docx-line) {
  display: block;
  margin: 0;
  padding: 0;
  box-sizing: border-box;
}

.docx-paragraph-host {
  margin: 0;
  min-height: 1em;
  outline: none;
  white-space: pre-wrap;
  word-wrap: break-word;
  /* Lay text out with the font\u0027s fractional advances (like Word and the
     GDI estimator) instead of Chrome\u0027s hinted integer advances, which made
     the DOM ~0.9% wider and wrap earlier than Word (Template for MSc Thesis). */
  text-rendering: geometricPrecision;
}
.docx-paragraph-host--editable {
  cursor: text;
}
.docx-paragraph-host--editable:empty::before {
  content: var(--docx-editor-placeholder);
  color: #9ca3af;
}
.docx-paragraph-host--active {
  background: rgba(59, 130, 246, 0.04);
}
.docx-paragraph-host--bookmark-target {
  background: rgba(250, 204, 21, 0.22);
  box-shadow: 0 0 0 2px rgba(250, 204, 21, 0.55);
  border-radius: 2px;
  transition: background-color 120ms ease-out;
}
</style>

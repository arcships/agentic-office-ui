// renderParagraphRuns main module.
// Upstream editor.tsx: 18109-19581.
//
// Rewrites JSX to Vue h() calls. Orchestrates text/image/form-field
// run rendering via type-specific sub-modules.

import { h, type VNode } from "vue"
import { sanitizeOfficeLink } from "@arcships/office-runtime/link-policy"
import { officeMessagesEn } from "@arcships/office-interaction"
import type {
  ParagraphNode,
  TextRunNode,
  FormFieldRunNode,
  NumberingDefinitionSet,
  ParagraphNumberingLabel,
} from "@arcships/docx-core"
import type { DocxDocumentTheme } from "@arcships/docx-core"
import type { DocxRevisionDisplay } from "@arcships/docx-core"
import type { ParagraphTrackedInlineChange } from "@arcships/docx-core"
import type { ParagraphCommentTextRange } from "@arcships/docx-core"
import type { DocxScriptFontSegment } from "@arcships/docx-core"
import {
  paragraphUsesTabLeaders,
  paragraphAnchoredTabLayout,
  paragraphPageFieldSequence,
  paragraphPageFieldValueSequence,
  paragraphStyleRefFieldValueSequence,
  paragraphLeadingTabStop,
  paragraphFirstTabStopPx,
  DEFAULT_TAB_STOP_PX,
  resolveParagraphFirstLineLeftTabStopsPx,
  paragraphLooksLikeCheckboxChoiceRow,
  checkboxChoiceRowTabWidthPx,
  updateEstimatedLineWidthPxForText,
  resolveTabSpacerWidthPx,
  resolveParagraphTrackedMarkup,
  reviewDisplayParagraph,
  resolveParagraphCommentMarkup,
  trackedDeletedStyle,
  runBorderStyleSignature,
  runStyleToCss,
  linkStyleToCss,
  trackedInlineStyle,
  commentHighlightStyle,
  tableOfContentsLevel,
  isTableOfContentsParagraph,
  themedRunColor,
  numberingMarkerStyle,
  tabLeaderStyle,
  formFieldDisplayValue,
  attachTextToPreviousCheckbox,
  shouldRenderWrappedFloatingImage,
  isJustifiedAlignment,
  paragraphDropCap,
  resolveDropCapFontSizePx,
  resolveDropCapVisualHeightPx,
  estimateParagraphLineHeightPx,
  docxScriptSegmentStyle,
  segmentTextByDocxScriptFont,
} from "@arcships/docx-core"
import type { ImageRunRenderExtra } from "./paragraph-runs-image"
import { renderImageRun } from "./paragraph-runs-image"
import {
  type DocxDrawingLabels,
  dropCapFirstTextChild,
  renderDrawingRun,
  renderMathRun,
} from "./paragraph-runs-drawing"
import {
  type FieldResolutionContext,
  type FieldResolutionState,
  resolveFieldText,
} from "./paragraph-runs-field-resolve"
import { renderParagraphMarkChange } from "./paragraph-runs-annotation"

// ---- Public types ----

export interface ParagraphRunRenderOptions {
  showTrackedChanges?: boolean
  showCommentHighlights?: boolean
  /**
   * How revisions are drawn. Omitted keeps the historical inline rendering so
   * direct renderer callers do not change appearance.
   */
  revisionDisplay?: DocxRevisionDisplay
  numberingDefinitions?: NumberingDefinitionSet
  tocLinkColorByLevel?: Partial<Record<number, string | undefined>>
  trackedMarkupMode?: "inline" | "gutter"
  withinHeaderFooter?: boolean
  headerFooterRegion?: "header" | "footer"
  pageNumberFormat?: string
  sectionPages?: number
  resolveStyleRefFieldValue?: (target: string) => string | undefined
  resolveBookmarkFieldValue?: (target: string) => string | undefined
  resolveBookmarkPageNumber?: (target: string) => number | undefined
  floatingAnchorOriginCorrectionXPx?: number
  wrappedImageParagraphPaddingLeftPx?: number
  wrappedImageBodyWidthPx?: number
  sectionImageInteraction?: ImageRunRenderExtra["sectionImageInteraction"]
  paragraphOriginLeftPx?: number
  paragraphOriginTopPx?: number
  imageFilterSuffix?: string
  onImageDecodeError?: ImageRunRenderExtra["onImageDecodeError"]
  /** Reports an SVG picture that fell back to a placeholder. */
  onImageUnsupported?: ImageRunRenderExtra["onImageUnsupported"]
  /** Localized `{feature}` template for an unsupported SVG picture. */
  imageUnsupportedText?: string
  /** Bounds of the table cell that hosts this paragraph. */
  tableCellLayout?: {
    widthPx?: number
    heightPx?: number
  }
  /** Floating body images are rendered by the editor interaction layer. */
  skipFloatingImages?: boolean
  /** Keep wrapped images in document flow while the interaction layer supplies controls. */
  renderWrappedFloatingImages?: boolean
  /**
   * Pre-formatted footnote/endnote marker labels keyed by the raw w:id, as
   * resolved by `buildDocumentPageNotes`. Without them the marker falls back to
   * the raw id, which is not the displayed note number.
   */
  noteMarkerLabels?: NoteMarkerLabels
  /** Child indexes rendered by another surface layer (for example a page cover). */
  skipImageChildIndexes?: readonly number[]
  /** Localized alt text and missing-source fallback for images. */
  imageAltText?: string
  imageMissingText?: string
  /**
   * Document `w:defaultTabStop` in CSS pixels; Word's 48px grid when omitted.
   * Tabs that run past the last explicit stop keep advancing on this grid.
   */
  defaultTabStopPx?: number
  /**
   * Emit `data-docx-link-start`/`data-docx-link-end` (paragraph text offsets) on
   * hyperlink anchors. Editable text hosts use them so the link hover card can
   * select exactly the linked characters before editing or removing the link.
   */
  emitLinkRangeAttributes?: boolean
  /**
   * Emit `data-docx-text-start`/`data-docx-text-end` (paragraph text offsets) on
   * text spans so block/word geometry can map DOM text ranges back to the
   * document model.
   */
  emitTextRangeAttributes?: boolean
  /** Source id of the owning paragraph; figures inherit it for geometry. */
  paragraphSourceId?: string
  /** Localized labels for drawing-object placeholders and equations. */
  drawingLabels?: DocxDrawingLabels
  /** Set to false to render a drop-cap paragraph as plain text. */
  renderDropCaps?: boolean
}

export interface NoteMarkerLabels {
  footnote?: Map<number, string>
  endnote?: Map<number, string>
}

// ---- Main function ----

export function renderParagraphRuns(
  paragraph: ParagraphNode,
  keyPrefix: string,
  documentTheme: DocxDocumentTheme = "light",
  numberingLabel?: ParagraphNumberingLabel,
  onInternalLinkClick?: (bookmarkName: string) => void,
  floatingPageOriginPx?: {
    left: number
    top: number
    marginLeft?: number
    marginTop?: number
    columnLeft?: number
    columnTop?: number
    pageWidth?: number
  },
  noteMarkerIndexes?: {
    footnote: Map<number, number>
    endnote: Map<number, number>
  },
  pageNumber?: number,
  totalPages?: number,
  options?: ParagraphRunRenderOptions
): VNode | VNode[] {
  const requestedRevisionDisplay: DocxRevisionDisplay =
    options?.revisionDisplay ??
    (options?.trackedMarkupMode === "gutter" ? "balloons" : "inline")
  const showTrackedChanges = options?.showTrackedChanges === true
  // Hidden revisions render the final text, regardless of the preferred markup
  // mode; callers that show revisions get the requested display.
  const revisionDisplay: DocxRevisionDisplay = showTrackedChanges
    ? requestedRevisionDisplay
    : "none"
  const sourceParagraph = paragraph
  // The display model drops deleted model runs in balloons/none mode before
  // any tab, field or revision layout reads the paragraph's children.
  paragraph = reviewDisplayParagraph(paragraph, revisionDisplay)

  // Drop caps (`w:framePr/@w:dropCap`) are a layout instruction on the
  // paragraph: the first letter floats over the following lines, scaled to
  // `w:lines`. The model already resolves the frame; paint the letter as a
  // floated span so a drop-cap paragraph is not plain text.
  const dropCap = options?.renderDropCaps === false ? undefined : paragraphDropCap(paragraph)
  const dropCapSplit = dropCap ? dropCapFirstTextChild(paragraph) : undefined
  const dropCapMetrics = (() => {
    if (!dropCap || !dropCapSplit) return undefined
    const firstStyle = paragraph.children[dropCapSplit.childIndex]
    const style = firstStyle?.type === "text" ? firstStyle.style : undefined
    const lineHeightPx = estimateParagraphLineHeightPx(paragraph)
    const lines = Math.max(1, Math.round(dropCap.lines ?? 2))
    const heightPx = resolveDropCapVisualHeightPx(style, lineHeightPx, lines)
    return {
      // `resolveDropCapFontSizePx` keeps an explicitly sized run, which a drop
      // cap usually is not; the letter still has to fill the frame it spans.
      fontSizePx: Math.max(
        resolveDropCapFontSizePx(style, lineHeightPx, lines),
        Math.round(heightPx * 0.85)
      ),
      heightPx,
      lines,
      style,
    }
  })()

  const runs: VNode[] = []
  const runsLeft: VNode[] = []
  const runsRight: VNode[] = []

  const safeNoteMarkerIndexes = {
    footnote: noteMarkerIndexes?.footnote ?? new Map<number, number>(),
    endnote: noteMarkerIndexes?.endnote ?? new Map<number, number>(),
  }

  // Tab layout detection
  const useTabLeaderLayout = paragraphUsesTabLeaders(paragraph)
  const anchoredTabLayout = paragraphAnchoredTabLayout(paragraph, {
    withinHeaderFooter: options?.withinHeaderFooter,
  })
  const useCenterRightTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "center-right"
  const useCenterTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "center"
  const useRightTabLayout =
    !useTabLeaderLayout && anchoredTabLayout === "right"
  const useAnchoredTabLayout =
    useCenterRightTabLayout || useCenterTabLayout || useRightTabLayout

  // Field resolution context (extracted to paragraph-runs-field-resolve.ts)
  const fieldCtx: FieldResolutionContext = {
    hasPageField: false,
    hasStyleRefField: false,
    pageFieldSequence: [],
    pageFieldValueSequence: [],
    styleRefFieldValueSequence: [],
    pageNumber,
    totalPages,
    sectionPages: options?.sectionPages,
    pageNumberFormat: options?.pageNumberFormat,
    resolveStyleRefFieldValue: options?.resolveStyleRefFieldValue,
    resolveBookmarkFieldValue: options?.resolveBookmarkFieldValue,
    resolveBookmarkPageNumber: options?.resolveBookmarkPageNumber,
  }
  fieldCtx.pageFieldSequence = paragraphPageFieldSequence(paragraph)
  fieldCtx.pageFieldValueSequence = paragraphPageFieldValueSequence(paragraph)
  fieldCtx.styleRefFieldValueSequence = paragraphStyleRefFieldValueSequence(paragraph)
  fieldCtx.hasPageField =
    fieldCtx.pageFieldSequence.length > 0 || fieldCtx.pageFieldValueSequence.length > 0
  fieldCtx.hasStyleRefField = fieldCtx.styleRefFieldValueSequence.length > 0

  const fieldState: FieldResolutionState = {
    consumedPageFieldValues: 0,
    consumedStyleRefFieldValues: 0,
  }

  // Tab stops
  const tabStop = paragraphLeadingTabStop(paragraph)
  const tabStopPositionsPx: number[] = (paragraph.style?.tabStops ?? [])
    .map((entry) => entry.positionTwips !== undefined ? entry.positionTwips / 20 * (96 / 72) : undefined)
    .filter((v): v is number => v !== undefined && Number.isFinite(v) && v > 0)
    .sort((a, b) => a - b)

  let hasTabSplit = false
  let tabLeaderColor: string | undefined

  // Tracked changes & comments
  const showTrackedInlineMarkup =
    showTrackedChanges && revisionDisplay !== "none"
  const showDeletionSegments =
    showTrackedInlineMarkup && revisionDisplay === "inline"
  const showBalloonDeletionAnchors =
    showTrackedInlineMarkup && revisionDisplay === "balloons"
  const trackedMarkup = showTrackedInlineMarkup
    ? resolveParagraphTrackedMarkup(paragraph)
    : undefined
  // In balloons mode, deleted runs leave the body text so gutter cards can
  // represent them. Collect their change ids at each display cursor so we can
  // emit zero-width line anchors (`data-docx-tracked-change-anchor`) without
  // putting deleted text back into the flow.
  const balloonDeletionAnchorsByCursor = (() => {
    if (!showBalloonDeletionAnchors) return undefined
    const map = new Map<number, string[]>()
    const addAnchor = (cursor: number, changeId: string): void => {
      const list = map.get(cursor) ?? []
      if (!list.includes(changeId)) {
        list.push(changeId)
        map.set(cursor, list)
      }
    }
    if (trackedMarkup) {
      trackedMarkup.deletedSegmentsByVisibleChildIndex.forEach((segments, cursor) => {
        for (const segment of segments) {
          addAnchor(cursor, segment.change.id)
        }
      })
    }
    if (sourceParagraph !== paragraph) {
      const sourceTracked = resolveParagraphTrackedMarkup(sourceParagraph)
      if (sourceTracked) {
        let sourceVisibleCursor = 0
        let displayVisibleCursor = 0
        for (const child of sourceParagraph.children) {
          if (child.type === "form-field") continue
          const change = sourceTracked.inlineChangeByVisibleChildIndex[sourceVisibleCursor]
          sourceVisibleCursor += 1
          if (change && (change.kind === "deletion" || change.kind === "move-from")) {
            addAnchor(displayVisibleCursor, change.id)
          } else {
            displayVisibleCursor += 1
          }
        }
      }
    }
    return map.size > 0 ? map : undefined
  })()
  const commentMarkup =
    options?.showCommentHighlights === true
      ? resolveParagraphCommentMarkup(paragraph)
      : undefined

  // TOC
  const tocParagraphLevel = tableOfContentsLevel(paragraph)
  const tocLinkColor = tocParagraphLevel
    ? options?.tocLinkColorByLevel?.[tocParagraphLevel]
    : undefined

  const floatingAnchorOriginCorrectionXPx = Number.isFinite(
    options?.floatingAnchorOriginCorrectionXPx
  )
    ? Math.round(options?.floatingAnchorOriginCorrectionXPx as number)
    : 0

  const checkboxChoiceRow = paragraphLooksLikeCheckboxChoiceRow(paragraph)

  // Character offset of every child in `paragraphText()`. Hyperlink anchors use
  // it to report the exact range the link covers; text spans use it to expose
  // the offsets block/word geometry resolves against.
  const childTextOffsets: number[] = []
  if (options?.emitLinkRangeAttributes || options?.emitTextRangeAttributes) {
    let textOffset = 0
    paragraph.children.forEach((child) => {
      childTextOffsets.push(textOffset)
      if (child.type === "text") textOffset += child.text.length
    })
  }

  const textRangeAttributes = (
    start: number | undefined,
    length: number | undefined
  ): Record<string, string> =>
    options?.emitTextRangeAttributes &&
    start !== undefined &&
    length !== undefined
      ? {
          "data-docx-text-start": String(start),
          "data-docx-text-end": String(start + length),
        }
      : {}
  const documentTabStopPx =
    Number.isFinite(options?.defaultTabStopPx) &&
    (options?.defaultTabStopPx as number) > 0
      ? Math.max(1, Math.round(options?.defaultTabStopPx as number))
      : DEFAULT_TAB_STOP_PX
  const fallbackTabWidthPx = checkboxChoiceRow
    ? checkboxChoiceRowTabWidthPx(paragraph)
    : documentTabStopPx

  const tabLeaderLeftTabStopPositionsPx = useTabLeaderLayout
    ? resolveParagraphFirstLineLeftTabStopsPx(paragraph)
    : []

  const shouldTrackTabLineWidth = !useTabLeaderLayout && !useAnchoredTabLayout
  let approximateLineWidthPx = 0
  let trackedVisibleChildCursor = 0

  // ---- Inner closures ----

  const appendTrackedDeletionSegments = (
    target: VNode[],
    keySeed: string,
    fallbackStyle?: TextRunNode["style"] | FormFieldRunNode["style"]
  ): void => {
    if (showBalloonDeletionAnchors && balloonDeletionAnchorsByCursor) {
      const anchorIds = balloonDeletionAnchorsByCursor.get(trackedVisibleChildCursor)
      if (anchorIds && anchorIds.length > 0) {
        anchorIds.forEach((changeId, anchorIndex) => {
          target.push(
            h("span", {
              key: `${keySeed}-tracked-del-anchor-${trackedVisibleChildCursor}-${anchorIndex}`,
              "data-docx-tracked-change-anchor": changeId,
              "aria-hidden": "true",
              style: {
                display: "inline-block",
                width: 0,
                height: "1em",
                overflow: "hidden",
                pointerEvents: "none",
                userSelect: "none",
                verticalAlign: "baseline",
              },
            })
          )
        })
      }
      return
    }
    if (!trackedMarkup || !showDeletionSegments) return
    const segments = trackedMarkup.deletedSegmentsByVisibleChildIndex.get(
      trackedVisibleChildCursor
    )
    if (!segments || segments.length === 0) return

    segments.forEach((segment, segmentIndex) => {
      target.push(
        h(
          "span",
          {
            key: `${keySeed}-tracked-del-${trackedVisibleChildCursor}-${segmentIndex}`,
            "data-docx-tracked-change": "deletion",
            "data-docx-tracked-change-id": segment.change.id,
            title: segment.change.author
              ? `${segment.change.author} deleted`
              : "Deleted",
            style: trackedDeletedStyle(documentTheme, segment.style ?? fallbackStyle),
          },
          segment.text
        )
      )
    })
  }

  const currentTrackedInlineChange = ():
    | ParagraphTrackedInlineChange
    | undefined =>
    trackedMarkup?.inlineChangeByVisibleChildIndex[trackedVisibleChildCursor]

  const currentCommentHighlightStyle = ():
    | Record<string, string | number | undefined>
    | undefined => {
    const commentIds =
      commentMarkup?.commentIdsByVisibleChildIndex[trackedVisibleChildCursor]
    if (!commentIds || commentIds.length === 0) return undefined
    return commentHighlightStyle(documentTheme, commentIds[0])
  }

  // Exact character windows for the child being rendered. When the paragraph
  // carries model comment offsets the renderer splits the run's text at these
  // boundaries instead of highlighting the whole run.
  const currentCommentTextRanges = ():
    | ParagraphCommentTextRange[]
    | undefined => {
    const ranges =
      commentMarkup?.rangesByVisibleChildIndex?.[trackedVisibleChildCursor]
    return ranges && ranges.length > 0 ? ranges : undefined
  }

  const commentStyleForIds = (
    commentIds: readonly number[]
  ): Record<string, string | number | undefined> | undefined =>
    commentIds.length > 0
      ? commentHighlightStyle(documentTheme, commentIds[0])
      : undefined

  const commentAttributesForIds = (
    commentIds: readonly number[]
  ): Record<string, string> => {
    if (commentIds.length === 0) return {}
    const attributes: Record<string, string> = {
      "data-docx-comment-ids": commentIds.join(" "),
    }
    if (commentIds.length === 1) {
      attributes["data-docx-comment-id"] = String(commentIds[0])
    }
    return attributes
  }

  /**
   * Splits `text` into the segments defined by `ranges`, so each character is
   * highlighted by exactly the comments that cover it.
   */
  const commentTextSegments = (
    text: string,
    ranges: readonly ParagraphCommentTextRange[]
  ): Array<{ start: number; end: number; commentIds: number[] }> => {
    const boundaries = new Set<number>([0, text.length])
    for (const range of ranges) {
      if (range.start > 0 && range.start < text.length) boundaries.add(range.start)
      if (range.end > 0 && range.end < text.length) boundaries.add(range.end)
    }
    const positions = [...boundaries].sort((left, right) => left - right)
    const segments: Array<{ start: number; end: number; commentIds: number[] }> = []
    for (let index = 0; index < positions.length - 1; index += 1) {
      const start = positions[index]
      const end = positions[index + 1]
      if (end <= start) continue
      const commentIds: number[] = []
      for (const range of ranges) {
        if (range.start <= start && range.end >= end && !commentIds.includes(range.commentId)) {
          commentIds.push(range.commentId)
        }
      }
      segments.push({ start, end, commentIds: commentIds.sort((a, b) => a - b) })
    }
    return segments
  }

  /**
   * Replaces only the font properties of a span style with the ones the
   * segment's OOXML slot resolves to. Decoration, comment highlight, tracking
   * colour and transforms from the run style stay intact.
   */
  const stripInlineBorderStyle = (
    baseStyle: Record<string, string | number | undefined>
  ): Record<string, string | number | undefined> => {
    if (!baseStyle.borderStyle) return baseStyle
    const {
      borderStyle: _borderStyle,
      borderWidth: _borderWidth,
      borderColor: _borderColor,
      borderLeftStyle: _borderLeftStyle,
      borderRightStyle: _borderRightStyle,
      paddingTop: _paddingTop,
      paddingRight: _paddingRight,
      paddingBottom: _paddingBottom,
      paddingLeft: _paddingLeft,
      boxDecorationBreak: _boxDecorationBreak,
      ...rest
    } = baseStyle
    return rest
  }

  const applyMergedInlineBorder = (
    baseStyle: Record<string, string | number | undefined>,
    mergeLeft: boolean,
    mergeRight: boolean
  ): Record<string, string | number | undefined> => {
    if (!baseStyle.borderStyle || (!mergeLeft && !mergeRight)) {
      return baseStyle
    }
    return {
      ...baseStyle,
      ...(mergeLeft ? { borderLeftStyle: "none", paddingLeft: 0 } : {}),
      ...(mergeRight ? { borderRightStyle: "none", paddingRight: 0 } : {}),
    }
  }

  const adjacentInlineRunBorderMerge = (
    childIndex: number,
    child: Extract<ParagraphNode["children"][number], { type: "text" }>,
    effectiveText: string
  ): { mergeLeft: boolean; mergeRight: boolean } => {
    const signature = runBorderStyleSignature(child.style?.runBorder)
    if (!signature) {
      return { mergeLeft: false, mergeRight: false }
    }
    const isMergeablePlainTextRun = (
      candidate: ParagraphNode["children"][number] | undefined
    ): candidate is Extract<ParagraphNode["children"][number], { type: "text" }> =>
      candidate?.type === "text" &&
      !candidate.link &&
      !candidate.noteReference &&
      candidate.text !== "\t" &&
      runBorderStyleSignature(candidate.style?.runBorder) === signature

    let prevChild: ParagraphNode["children"][number] | undefined
    for (let i = childIndex - 1; i >= 0; i -= 1) {
      const candidate = paragraph.children[i]
      if (candidate?.type === "text" && candidate.text.length === 0) continue
      prevChild = candidate
      break
    }

    let nextChild: ParagraphNode["children"][number] | undefined
    for (let i = childIndex + 1; i < paragraph.children.length; i += 1) {
      const candidate = paragraph.children[i]
      if (candidate?.type === "text" && candidate.text.length === 0) continue
      nextChild = candidate
      break
    }

    return {
      mergeLeft:
        !effectiveText.startsWith("\n") &&
        isMergeablePlainTextRun(prevChild) &&
        !prevChild.text.endsWith("\n"),
      mergeRight:
        !effectiveText.endsWith("\n") &&
        isMergeablePlainTextRun(nextChild) &&
        !nextChild.text.startsWith("\n"),
    }
  }

  const scriptSegmentTextStyle = (
    baseStyle: Record<string, string | number | undefined>,
    runStyle: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
    segment: DocxScriptFontSegment
  ): Record<string, string | number | undefined> => {
    const scriptStyle = runStyleToCss(
      docxScriptSegmentStyle(runStyle, segment),
      documentTheme
    )
    // Round 249: per-font GDI advance compensation via letter-spacing.
    // The browser canvas advance differs from Word\u0027s GDI advance per font
    // family (fontkit hmtx vs canvas measureText, round 240-N). A small
    // negative spacing narrows TNR text to match Word\u0027s wrap points.
    const GDI_LETTER_SPACING_EM: Record<string, number> = {
      // Paragraph hosts render with text-rendering: geometricPrecision, so the
      // browser already uses the font\u0027s hmtx advances (the same numbers as
      // the GDI estimator); no per-family compensation is needed any more.
    }
    const segmentFamily = (segment.fontFamily ?? "").toLowerCase().trim().replace(/[\u0022\u0027]/g, "")
    const gdiLs = GDI_LETTER_SPACING_EM[segmentFamily]
    return {
      ...baseStyle,
      ...(scriptStyle.fontFamily ? { fontFamily: scriptStyle.fontFamily } : {}),
      ...(scriptStyle.fontSize ? { fontSize: scriptStyle.fontSize } : {}),
      ...(gdiLs !== undefined ? { letterSpacing: gdiLs + "em" } : {}),
      fontKerning: scriptStyle.fontKerning,
      fontFeatureSettings: scriptStyle.fontFeatureSettings,
    }
  }

  const currentAnnotationAttributes = (
    trackedInlineChange: ParagraphTrackedInlineChange | undefined
  ): Record<string, string> => {
    const attrs: Record<string, string> = {}
    if (trackedInlineChange) {
      attrs["data-docx-tracked-change"] = trackedInlineChange.kind
      attrs["data-docx-tracked-change-id"] = trackedInlineChange.id
    }
    const commentIds =
      commentMarkup?.commentIdsByVisibleChildIndex[trackedVisibleChildCursor]
    if (commentIds && commentIds.length > 0) {
      attrs["data-docx-comment-ids"] = commentIds.join(" ")
      if (commentIds.length === 1) {
        attrs["data-docx-comment-id"] = String(commentIds[0])
      }
    }
    return attrs
  }

  const appendParagraphMarkChange = (target: VNode[]): void => {
    // Balloons/none keep the paragraph-mark revision in the review pane only;
    // drawing the pilcrow would duplicate it in the final text flow.
    if (revisionDisplay !== "inline") return
    const marker = renderParagraphMarkChange({
      keyPrefix,
      change: trackedMarkup?.paragraphMarkChange,
      documentTheme,
    })
    if (marker) target.push(marker)
  }

  const consumeTrackedVisibleChild = (
    child: ParagraphNode["children"][number]
  ): void => {
    if (!trackedMarkup && !commentMarkup && !balloonDeletionAnchorsByCursor) return
    if (child.type === "form-field") return
    trackedVisibleChildCursor += 1
  }

  // An `mc:AlternateContent` wrapper in `w:p` causes some importers to emit
  // both `mc:Choice` and `mc:Fallback` copies of the same `<w:sdt>` field;
  // deduplicate by `w:id` so visible text is not rendered twice (20260318_issue).
  const hasAlternateContent = /<mc:AlternateContent\b/i.test(paragraph.sourceXml ?? "")
  const seenAlternateContentSdtIds = hasAlternateContent ? new Set<string>() : undefined
  const isDuplicateAlternateContentFormField = (
    child: ParagraphNode["children"][number]
  ): boolean => {
    if (!seenAlternateContentSdtIds || child.type !== "form-field") return false
    const sdtId = child.sourceXml?.match(/<w:id\b[^>]*\bw:val="([^"]+)"/i)?.[1]
    if (!sdtId) return false
    if (seenAlternateContentSdtIds.has(sdtId)) return true
    seenAlternateContentSdtIds.add(sdtId)
    return false
  }

  const trackTextAdvance = (
    text: string,
    style?: TextRunNode["style"] | FormFieldRunNode["style"]
  ): void => {
    if (!shouldTrackTabLineWidth) return
    approximateLineWidthPx = updateEstimatedLineWidthPxForText(
      approximateLineWidthPx,
      text,
      style
    )
  }

  const trackInlineAdvance = (widthPx: number): void => {
    if (!shouldTrackTabLineWidth) return
    approximateLineWidthPx += Math.max(0, Math.round(widthPx))
  }

  const resolveNextTabWidthPx = (): number =>
    resolveTabSpacerWidthPx(
      tabStopPositionsPx,
      approximateLineWidthPx,
      fallbackTabWidthPx,
      checkboxChoiceRow
    )

  const tabTextStyle = (
    style: TextRunNode["style"] | FormFieldRunNode["style"],
    textStyle: Record<string, string | number | undefined>
  ): Record<string, string | number | undefined> => {
    const tabWidthPx = resolveNextTabWidthPx()
    trackInlineAdvance(tabWidthPx)
    const hasUnderline = Boolean(style?.underline)
    return {
      ...textStyle,
      display: "inline-block",
      width: tabWidthPx,
      minWidth: tabWidthPx,
      whiteSpace: "pre",
      textDecoration: hasUnderline ? "none" : textStyle.textDecoration,
      borderBottom: hasUnderline ? "1px solid currentColor" : undefined,
      lineHeight: "1em",
      textIndent: 0,
    }
  }

  const renderTabLeaderLeftSpacer = (
    target: VNode[],
    key: string,
    style: TextRunNode["style"] | undefined,
    trackedInlineChange: ParagraphTrackedInlineChange | undefined,
    widthPx: number
  ): void => {
    const textStyle = trackedInlineStyle(
      runStyleToCss(style, documentTheme),
      trackedInlineChange,
      documentTheme
    )
    const hasUnderline = Boolean(style?.underline)
    target.push(
      h(
        "span",
        {
          key,
          style: {
            ...textStyle,
            display: "inline-block",
            width: widthPx,
            minWidth: widthPx,
            whiteSpace: "pre",
            textDecoration: hasUnderline ? "none" : textStyle.textDecoration,
            borderBottom: hasUnderline ? "1px solid currentColor" : undefined,
            lineHeight: "1em",
            textIndent: 0,
          },
        },
        "\u00a0"
      )
    )
  }

  // Tracked link style
  const trackedLinkStyle = (
    style: TextRunNode["style"] | FormFieldRunNode["style"] | undefined,
    trackedInlineChange: ParagraphTrackedInlineChange | undefined
  ): Record<string, string | number | undefined> => {
    if (!isTableOfContentsParagraph(paragraph)) {
      return {
        ...trackedInlineStyle(
          linkStyleToCss(style, documentTheme),
          trackedInlineChange,
          documentTheme
        ),
        ...currentCommentHighlightStyle(),
      }
    }
    const base = runStyleToCss(style, documentTheme)
    return {
      ...trackedInlineStyle(
        {
          ...base,
          color: tocLinkColor
            ? themedRunColor(tocLinkColor, documentTheme)
            : "inherit",
          textDecoration: "none",
        },
        trackedInlineChange,
        documentTheme
      ),
      ...currentCommentHighlightStyle(),
    }
  }

  // ---- renderRun dispatcher ----
  const renderRun = (
    target: VNode[],
    child: ParagraphNode["children"][number],
    key: string,
    textOverride?: string,
    trackedInlineChange?: ParagraphTrackedInlineChange,
    childIndex = -1
  ): void => {
    const annotationAttributes = currentAnnotationAttributes(trackedInlineChange)

    // form-field
    if (child.type === "form-field") {
      if (isDuplicateAlternateContentFormField(child)) {
        return
      }
      renderFormFieldInline(
        target, child, key, textOverride, annotationAttributes,
        trackedInlineChange, childIndex
      )
      return
    }

    // image
    if (child.type === "image") {
      renderImageInline(target, child, key, childIndex)
      return
    }

    // drawing object (shape, chart, SmartArt, OLE object, 3D model)
    if (child.type === "drawing") {
      target.push(
        renderDrawingRun({
          drawing: child,
          key,
          childIndex,
          labels: options?.drawingLabels,
          paragraphSourceId: options?.paragraphSourceId,
          documentTheme,
        })
      )
      return
    }

    // equation
    if (child.type === "math") {
      target.push(
        renderMathRun({
          math: child,
          key,
          childIndex,
          paragraphSourceId: options?.paragraphSourceId,
        })
      )
      return
    }

    // text
    renderTextInline(
      target, child, key, textOverride, annotationAttributes,
      trackedInlineChange, childIndex
    )
  }

  // Inline render helpers (delegates to renderRun internals)
  const renderFormFieldInline = (
    target: VNode[],
    child: Extract<ParagraphNode["children"][number], { type: "form-field" }>,
    key: string,
    textOverride: string | undefined,
    annotationAttributes: Record<string, string>,
    trackedInlineChange: ParagraphTrackedInlineChange | undefined,
    _childIndex: number
  ): void => {
    const textValue = textOverride ??
      (formFieldDisplayValue(child) || "\u00a0").replace(/\t/g, " ")
    const formFieldAttributes = {
      ...annotationAttributes,
      "data-docx-form-field": "true",
    }

    const linkedHref = child.link ? sanitizeOfficeLink(child.link) : undefined
    if (linkedHref) {
      const isInternalLink = linkedHref.startsWith("#")
      target.push(
        h(
          "a",
          {
            key,
            ...formFieldAttributes,
            href: linkedHref,
            target: isInternalLink ? undefined : "_blank",
            rel: isInternalLink ? undefined : "noreferrer noopener",
            onMouseDown(event: MouseEvent) {
              if (!isInternalLink || !onInternalLinkClick) return
              event.preventDefault(); event.stopPropagation()
            },
            onClick(event: MouseEvent) {
              if (!isInternalLink || !onInternalLinkClick) return
              event.preventDefault(); event.stopPropagation()
              onInternalLinkClick(linkedHref.slice(1))
            },
            style: trackedLinkStyle(child.style, trackedInlineChange),
          },
          textValue
        )
      )
      trackTextAdvance(textValue, child.style)
      return
    }

    const trackedStyle = {
      ...trackedInlineStyle(
        runStyleToCss(child.style, documentTheme, textValue),
        trackedInlineChange,
        documentTheme
      ),
      ...currentCommentHighlightStyle(),
    }
    if (textValue === "\t" && !useTabLeaderLayout && !useAnchoredTabLayout) {
      target.push(h("span", {
        key, ...formFieldAttributes,
        style: tabTextStyle(child.style, trackedStyle),
      }, "\u00a0"))
      return
    }
    target.push(h("span", {
      key, ...formFieldAttributes, style: trackedStyle,
    }, textValue))
    trackTextAdvance(textValue, child.style)
  }

  const renderImageInline = (
    target: VNode[],
    child: Extract<ParagraphNode["children"][number], { type: "image" }>,
    key: string,
    childIndex: number
  ): void => {
    if (options?.skipImageChildIndexes?.includes(childIndex)) return
    if (
      options?.skipFloatingImages &&
      child.floating &&
      !(
        options.renderWrappedFloatingImages &&
        shouldRenderWrappedFloatingImage(child)
      )
    ) return
    const result = renderImageRun({
      paragraph,
      child,
      key,
      childIndex,
      paragraphSourceId: options?.paragraphSourceId,
      pageNumber,
      totalPages,
      pageNumberFormat: options?.pageNumberFormat,
      resolveStyleRefFieldValue: options?.resolveStyleRefFieldValue,
      floatingPageOriginPx,
      floatingAnchorOriginCorrectionXPx,
      wrappedImageParagraphPaddingLeftPx: options?.wrappedImageParagraphPaddingLeftPx,
      wrappedImageBodyWidthPx: options?.wrappedImageBodyWidthPx,
      withinHeaderFooter: options?.withinHeaderFooter,
      headerFooterRegion: options?.headerFooterRegion,
      tableCellLayout: options?.tableCellLayout,
      extra: {
        imageFilterSuffix: options?.imageFilterSuffix,
        imageAltText: options?.imageAltText,
        imageMissingText: options?.imageMissingText,
        imageUnsupportedText: options?.imageUnsupportedText,
        onImageDecodeError: options?.onImageDecodeError,
        onImageUnsupported: options?.onImageUnsupported,
        sectionImageInteraction: options?.sectionImageInteraction as ImageRunRenderExtra["sectionImageInteraction"],
      },
    })
    target.push(result.vnode)
    if (
      !result.isWrappedFloating &&
      !result.isAbsoluteFloating &&
      result.inlineAdvancePx !== undefined
    ) {
      trackInlineAdvance(result.inlineAdvancePx)
    }
  }

  const renderTextInline = (
    target: VNode[],
    child: Extract<ParagraphNode["children"][number], { type: "text" }>,
    key: string,
    textOverride: string | undefined,
    annotationAttributes: Record<string, string>,
    trackedInlineChange: ParagraphTrackedInlineChange | undefined,
    childIndex: number
  ): void => {
    const baseTextStyle = trackedInlineStyle(
      runStyleToCss(child.style, documentTheme),
      trackedInlineChange,
      documentTheme
    )
    const effectiveText = textOverride ?? child.text
    // Character-level ranges only line up when the rendered text is the child's
    // own text (a checkbox leading space becomes an nbsp of the same length).
    // Tab-leader parts are substrings, so they keep the run-level highlight.
    const commentTextRanges =
      effectiveText.length === child.text.length ? currentCommentTextRanges() : undefined
    const textStyle = commentTextRanges
      ? baseTextStyle
      : { ...baseTextStyle, ...currentCommentHighlightStyle() }
    // Single-unit runs (note markers, tabs) keep the run-level highlight: a
    // character window inside them would not change what is painted.
    const singleUnitTextStyle = {
      ...textStyle,
      ...currentCommentHighlightStyle(),
    }

    // Note marker
    const noteLabel = resolveNoteLabel(child)
    if (noteLabel) {
      target.push(h("span", {
        key, ...annotationAttributes,
        "data-docx-note-marker": "true",
        style: { ...singleUnitTextStyle, verticalAlign: "super", fontSize: "0.75em" },
      }, noteLabel))
      trackTextAdvance(noteLabel, child.style)
      return
    }

    const startOffset = childTextOffsets[childIndex]

    // Tab
    if (effectiveText === "\t" && !useTabLeaderLayout && !useAnchoredTabLayout) {
      target.push(h("span", {
        key, ...annotationAttributes,
        ...textRangeAttributes(startOffset, child.text.length),
        style: tabTextStyle(child.style, singleUnitTextStyle),
      }, "\u00a0"))
      return
    }

    // Hyperlink
    const linkHref = child.link ? sanitizeOfficeLink(child.link) : undefined
    if (linkHref) {
      const isInternalLink = linkHref.startsWith("#")
      const linkRange =
        options?.emitLinkRangeAttributes &&
        startOffset !== undefined &&
        effectiveText === child.text
          ? {
              "data-docx-link-start": String(startOffset),
              "data-docx-link-end": String(startOffset + child.text.length),
            }
          : undefined
      const linkTextRange = effectiveText === child.text
        ? textRangeAttributes(startOffset, child.text.length)
        : {}
      const linkStyle = trackedLinkStyle(child.style, trackedInlineChange)
      const scriptSegments = segmentTextByDocxScriptFont(
        effectiveText,
        child.style
      )
      let linkChildren: VNode[] | string = effectiveText
      if (
        (commentTextRanges && commentTextRanges.length > 0) ||
        scriptSegments.length > 1
      ) {
        const children: VNode[] = []
        const windows =
          commentTextRanges && commentTextRanges.length > 0
            ? commentTextSegments(effectiveText, commentTextRanges)
            : [{ start: 0, end: effectiveText.length, commentIds: [] as number[] }]
        for (const window of windows) {
          const windowText = effectiveText.slice(window.start, window.end)
          const innerLinkStyle = stripInlineBorderStyle(linkStyle)
          const windowStyle =
            window.commentIds.length > 0
              ? { ...innerLinkStyle, ...commentStyleForIds(window.commentIds) }
              : innerLinkStyle
          const windowSegments = segmentTextByDocxScriptFont(
            windowText,
            child.style
          )
          for (const scriptSegment of windowSegments) {
            children.push(
              h(
                "span",
                {
                  key: `${key}-comment-${window.start}-script-${scriptSegment.startOffset}`,
                  ...(window.commentIds.length > 0
                    ? commentAttributesForIds(window.commentIds)
                    : {}),
                  ...(effectiveText === child.text
                    ? textRangeAttributes(
                        startOffset === undefined
                          ? undefined
                          : startOffset +
                              window.start +
                              scriptSegment.startOffset,
                        scriptSegment.text.length
                      )
                    : {}),
                  style: scriptSegmentTextStyle(
                    windowStyle,
                    child.style,
                    scriptSegment
                  ),
                },
                scriptSegment.text
              )
            )
          }
        }
        linkChildren = children
      }
      target.push(
        h("a", {
          key, ...annotationAttributes,
          ...linkRange,
          ...linkTextRange,
          href: linkHref,
          target: isInternalLink ? undefined : "_blank",
          rel: isInternalLink ? undefined : "noreferrer noopener",
          onMouseDown(event: MouseEvent) {
            if (!isInternalLink || !onInternalLinkClick) return
            event.preventDefault(); event.stopPropagation()
          },
          onClick(event: MouseEvent) {
            if (!isInternalLink || !onInternalLinkClick) return
            event.preventDefault(); event.stopPropagation()
            onInternalLinkClick(linkHref.slice(1))
          },
          style: linkStyle,
        },
        linkChildren
        )
      )
      trackTextAdvance(effectiveText, child.style)
      return
    }

    // Plain text with soft-break control
    const borderMerge = adjacentInlineRunBorderMerge(
      childIndex,
      child,
      effectiveText
    )
    appendPlainTextWithSoftBreakControl(
      target, key, effectiveText, textStyle,
      child.style, annotationAttributes, commentTextRanges,
      effectiveText === child.text ? startOffset : undefined,
      borderMerge
    )
  }

  // ---- appendPlainTextWithSoftBreakControl ----
  const appendPlainTextWithSoftBreakControl = (
    target: VNode[],
    keySeed: string,
    text: string,
    style: Record<string, string | number | undefined>,
    measureStyle?: TextRunNode["style"] | FormFieldRunNode["style"],
    spanAttributes?: Record<string, string>,
    commentTextRanges?: readonly ParagraphCommentTextRange[],
    textOffset?: number,
    borderMerge: { mergeLeft: boolean; mergeRight: boolean } = {
      mergeLeft: false,
      mergeRight: false,
    }
  ): void => {
    // One span per resolved script segment. A single-script run keeps its old
    // key and offset attributes; mixed Latin/CJK/RTL text splits so each span
    // carries the same family the layout measured.
    const appendSegmentedText = (
      segmentText: string,
      keyPrefix: string,
      segmentTextOffset: number | undefined,
      baseStyle: Record<string, string | number | undefined>,
      extraAttributes?: Record<string, string>,
      extraStyle?: Record<string, string | number | undefined>,
      segmentBorderMerge: { mergeLeft: boolean; mergeRight: boolean } = borderMerge
    ): void => {
      const scriptSegments = segmentTextByDocxScriptFont(
        segmentText,
        measureStyle
      )
      const base = extraStyle ? { ...baseStyle, ...extraStyle } : baseStyle
      if (scriptSegments.length <= 1) {
        target.push(h("span", {
          key: keyPrefix,
          ...extraAttributes,
          ...textRangeAttributes(segmentTextOffset, segmentText.length),
          style: applyMergedInlineBorder(
            base,
            segmentBorderMerge.mergeLeft,
            segmentBorderMerge.mergeRight
          ),
        }, segmentText))
        return
      }
      scriptSegments.forEach((scriptSegment, segmentIndex) => {
        const segMergeLeft = segmentIndex > 0 || segmentBorderMerge.mergeLeft
        const segMergeRight =
          segmentIndex < scriptSegments.length - 1 || segmentBorderMerge.mergeRight
        target.push(h("span", {
          key: `${keyPrefix}-s${scriptSegment.startOffset}`,
          ...extraAttributes,
          ...textRangeAttributes(
            segmentTextOffset === undefined
              ? undefined
              : segmentTextOffset + scriptSegment.startOffset,
            scriptSegment.text.length
          ),
          style: applyMergedInlineBorder(
            scriptSegmentTextStyle(base, measureStyle, scriptSegment),
            segMergeLeft,
            segMergeRight
          ),
        }, scriptSegment.text))
      })
    }

    // Exact comment windows: emit one span per run of identically-commented
    // characters, so a range covering half a run highlights only that half.
    if (commentTextRanges && commentTextRanges.length > 0) {
      const windows = commentTextSegments(text, commentTextRanges)
      windows.forEach((segment, windowIndex) => {
        const segmentStyle = commentStyleForIds(segment.commentIds)
        appendSegmentedText(
          text.slice(segment.start, segment.end),
          `${keySeed}-comment-${segment.start}`,
          textOffset === undefined ? undefined : textOffset + segment.start,
          style,
          {
            ...spanAttributes,
            ...commentAttributesForIds(segment.commentIds),
          },
          segmentStyle,
          {
            mergeLeft: windowIndex > 0 || borderMerge.mergeLeft,
            mergeRight: windowIndex < windows.length - 1 || borderMerge.mergeRight,
          }
        )
      })
      trackTextAdvance(text, measureStyle)
      return
    }

    const shouldControlSoftBreakStretch =
      isJustifiedAlignment(paragraph.style?.align) && text.includes("\n")
    if (!shouldControlSoftBreakStretch) {
      appendSegmentedText(text, keySeed, textOffset, style, spanAttributes)
      trackTextAdvance(text, measureStyle)
      return
    }

    const segments = text.split("\n")
    let segmentOffset = textOffset
    segments.forEach((segment, segmentIndex) => {
      const isLastSegment = segmentIndex === segments.length - 1
      if (segmentIndex > 0) {
        target.push(h("br", { key: `${keySeed}-soft-break-${segmentIndex}` }))
        segmentOffset = segmentOffset === undefined ? undefined : segmentOffset + 1
      }
      if (segment.length > 0) {
        appendSegmentedText(
          segment,
          `${keySeed}-segment-${segmentIndex}`,
          segmentOffset,
          style,
          spanAttributes,
          isLastSegment
            ? {
                display: "inline-block",
                maxWidth: "100%",
                whiteSpace: "pre-wrap",
                verticalAlign: "baseline",
                textIndent: 0,
              }
            : undefined,
          {
            mergeLeft: segmentIndex === 0 && borderMerge.mergeLeft,
            mergeRight: isLastSegment && borderMerge.mergeRight,
          }
        )
      }
      segmentOffset = segmentOffset === undefined ? undefined : segmentOffset + segment.length
      trackTextAdvance(segment, measureStyle)
      if (!isLastSegment) approximateLineWidthPx = 0
    })
  }

  // ---- resolveNoteLabel ----
  const resolveNoteLabel = (child: TextRunNode): string | undefined => {
    if (!child.noteReference) return undefined
    const noteRef = child.noteReference
    const supplied =
      noteRef.kind === "footnote"
        ? options?.noteMarkerLabels?.footnote
        : options?.noteMarkerLabels?.endnote
    const label = supplied?.get(noteRef.id)
    if (label) return label
    const index =
      noteRef.kind === "footnote"
        ? safeNoteMarkerIndexes.footnote.get(noteRef.id)
        : safeNoteMarkerIndexes.endnote.get(noteRef.id)
    if (!Number.isFinite(index)) return undefined
    return String(index as number)
  }

  // ---- renderNumberingIntoTarget ----
  const renderNumberingIntoTarget = (
    target: VNode[],
    numberingKey: string
  ): void => {
    if (!numberingLabel) return
    const numberingTextStyle = numberingLabel.style
      ? runStyleToCss(numberingLabel.style, documentTheme)
      : undefined
    target.push(
      h(
        "span",
        {
          key: numberingKey,
          "data-docx-numbering-label": "true",
          style: numberingMarkerStyle(
            paragraph,
            options?.numberingDefinitions,
            numberingLabel,
            numberingTextStyle,
            documentTheme
          ),
        },
        numberingLabel.imageSrc
          ? [
              h("img", {
                src: numberingLabel.imageSrc,
                alt: "",
                "aria-hidden": true,
                loading: "lazy",
                decoding: "async",
                "data-image-state": "loading",
                onLoad: (event: Event) => {
                  const image = event.currentTarget as HTMLImageElement | null
                  if (image) image.dataset.imageState = "ready"
                },
                onError: (event: Event) => {
                  const image = event.currentTarget as HTMLImageElement | null
                  if (image) image.dataset.imageState = "error"
                  options?.onImageDecodeError?.({
                    code: "IMAGE_DECODE_FAILED",
                    phase: "image-decode",
                    imageKey: numberingKey,
                    message: officeMessagesEn.docx.diagnostics.numberingImageDecodeFailed,
                  })
                },
                style: {
                  display: "inline-block",
                  verticalAlign: "text-bottom",
                  width: numberingLabel.imageWidthPx ?? 12,
                  height: numberingLabel.imageHeightPx ?? 12,
                  marginRight: 2,
                },
              }),
              numberingLabel.trailingText ?? "",
            ]
          : numberingLabel.text ?? ""
      )
    )
  }

  // ---- buildAnchoredTabZones ----
  const buildAnchoredTabZones = (zoneCount: 2 | 3): VNode[][] => {
    const zones = Array.from({ length: zoneCount }, () => [] as VNode[])
    let activeZone = 0

    renderNumberingIntoTarget(zones[0], `${keyPrefix}-numbering-anchored`)

    paragraph.children.forEach((child, childIndex) => {
      const zoneIndex = Math.max(0, Math.min(zoneCount - 1, activeZone))
      const zoneTarget = zones[zoneIndex]
      const key = `${keyPrefix}-anchored-run-${childIndex}`
      appendTrackedDeletionSegments(
        zoneTarget,
        `${key}-before`,
        child.type === "text" || child.type === "form-field" ? child.style : undefined
      )
      const trackedInlineChange = currentTrackedInlineChange()

      const rawText =
        child.type === "text"
          ? child.text
          : child.type === "form-field"
          ? formFieldDisplayValue(child)
          : undefined
      if (typeof rawText !== "string" || !rawText.includes("\t")) {
        if (child.type === "text") {
          const resolvedText = resolveFieldText(rawText ?? "", fieldCtx, fieldState, zoneIndex)
          renderRun(
            zoneTarget, child, key,
            attachTextToPreviousCheckbox(paragraph, childIndex, resolvedText),
            trackedInlineChange, childIndex
          )
        } else {
          renderRun(zoneTarget, child, key, undefined, trackedInlineChange, childIndex)
        }
        consumeTrackedVisibleChild(child)
        return
      }

      const parts = rawText.split("\t")
      parts.forEach((part, partIndex) => {
        const currentZone = Math.max(0, Math.min(zoneCount - 1, activeZone))
        if (part.length > 0) {
          renderRun(
            zones[currentZone], child,
            `${key}-part-${partIndex}`,
            resolveFieldText(part, fieldCtx, fieldState, currentZone),
            trackedInlineChange, childIndex
          )
        }
        if (partIndex < parts.length - 1 && activeZone < zoneCount - 1) {
          activeZone += 1
        }
      })
      consumeTrackedVisibleChild(child)
    })

    appendTrackedDeletionSegments(
      zones[Math.max(0, Math.min(zoneCount - 1, activeZone))],
      `${keyPrefix}-tail`
    )
    appendParagraphMarkChange(
      zones[Math.max(0, Math.min(zoneCount - 1, activeZone))]
    )
    return zones
  }

  // ---- anchoredTabZoneStyle ----
  const anchoredTabZoneStyle: Record<string, string> = {
    display: "inline-flex", minWidth: "0", whiteSpace: "pre-wrap",
    alignItems: "baseline", wordBreak: "normal", overflowWrap: "normal",
    flexWrap: "nowrap",
  }

  // ---- Main rendering logic ----

  if (numberingLabel && !useAnchoredTabLayout) {
    renderNumberingIntoTarget(
      useTabLeaderLayout ? runsLeft : runs,
      `${keyPrefix}-numbering`
    )
    if (numberingLabel.imageSrc) {
      trackInlineAdvance(numberingLabel.imageWidthPx ?? 12)
      trackTextAdvance(numberingLabel.trailingText ?? "", numberingLabel.style)
    } else {
      trackTextAdvance(numberingLabel.text ?? "", numberingLabel.style)
    }
  }

  if (!useAnchoredTabLayout) {
    let dropCapRendered = false
    const renderDropCap = (target: VNode[]): void => {
      if (dropCapRendered || !dropCapMetrics || !dropCapSplit) return
      dropCapRendered = true
      target.push(
        h(
          "span",
          {
            key: `${keyPrefix}-drop-cap`,
            "data-docx-drop-cap": "true",
            "data-docx-drop-cap-type": dropCap?.type,
            "data-docx-drop-cap-lines": String(dropCapMetrics.lines),
            "aria-hidden": true,
            style: {
              float: "left",
              fontSize: `${dropCapMetrics.fontSizePx}px`,
              lineHeight: `${dropCapMetrics.heightPx}px`,
              height: `${dropCapMetrics.heightPx}px`,
              marginRight: 4,
              marginTop: 2,
              fontFamily: dropCapMetrics.style?.fontFamily,
              fontWeight: dropCapMetrics.style?.bold ? 700 : undefined,
              color: themedRunColor(dropCapMetrics.style?.color, documentTheme),
            },
          },
          dropCapSplit.firstChar
        )
      )
    }

    paragraph.children.forEach((child, childIndex) => {
      const key = `${keyPrefix}-run-${childIndex}`
      const target = useTabLeaderLayout
        ? hasTabSplit ? runsRight : runsLeft
        : runs
      appendTrackedDeletionSegments(
        target, `${key}-before`,
        child.type === "text" || child.type === "form-field" ? child.style : undefined
      )
      const trackedInlineChange = currentTrackedInlineChange()

      if (
        useTabLeaderLayout &&
        child.type === "text" &&
        child.text.includes("\t") &&
        !hasTabSplit
      ) {
        handleTabLeaderSplit(
          child, childIndex, trackedInlineChange
        )
        return
      }

      if (child.type === "text") {
        const isDropCapChild =
          dropCapSplit !== undefined && dropCapSplit.childIndex === childIndex
        if (isDropCapChild) {
          renderDropCap(target)
          // The floated letter is painted separately; the remaining text starts
          // one character later, and the text-range attributes say so.
          if (dropCapSplit && childTextOffsets[childIndex] !== undefined) {
            childTextOffsets[childIndex] += dropCapSplit.firstChar.length
          }
        }
        const resolvedText = resolveFieldText(
          isDropCapChild && dropCapSplit ? dropCapSplit.remainder : child.text,
          fieldCtx,
          fieldState
        )
        if (isDropCapChild && resolvedText.length === 0) {
          consumeTrackedVisibleChild(child)
          return
        }
        renderRun(
          target, child, key,
          attachTextToPreviousCheckbox(paragraph, childIndex, resolvedText),
          trackedInlineChange, childIndex
        )
      } else {
        renderRun(target, child, key, undefined, trackedInlineChange, childIndex)
      }
      consumeTrackedVisibleChild(child)
    })

    const trailingTarget = useTabLeaderLayout
      ? hasTabSplit ? runsRight : runsLeft
      : runs
    appendTrackedDeletionSegments(trailingTarget, `${keyPrefix}-tail`)
  }

  // Tab leader split handler
  function handleTabLeaderSplit(
    child: Extract<ParagraphNode["children"][number], { type: "text" }>,
    childIndex: number,
    trackedInlineChange: ParagraphTrackedInlineChange | undefined
  ): void {
    const text = child.text
    const tabIndex = text.lastIndexOf("\t")
    const leftText = text.slice(0, tabIndex)
    const rightText = text.slice(tabIndex + 1)
    if (!tabLeaderColor && child.style?.color) {
      tabLeaderColor = child.style.color
    }

    const hasLaterTab = paragraph.children.slice(childIndex + 1).some(
      (nextChild) =>
        (nextChild.type === "text" && nextChild.text.includes("\t")) ||
        (nextChild.type === "form-field" &&
          formFieldDisplayValue(nextChild).includes("\t"))
    )

    if (leftText.length === 0 && rightText.length === 0 && hasLaterTab) {
      renderRun(
        runsLeft, child,
        `${keyPrefix}-run-${childIndex}-spacer`,
        " ", trackedInlineChange, childIndex
      )
      consumeTrackedVisibleChild(child)
      return
    }

    if (leftText.length > 0) {
      let tabLeaderLeftLineWidthPx = 0
      const leftTextParts = leftText.split("\t")
      leftTextParts.forEach((part, partIndex) => {
        if (part.length > 0) {
          const resolvedPart = resolveFieldText(part, fieldCtx, fieldState, 0)
          renderRun(
            runsLeft, child,
            `${keyPrefix}-run-${childIndex}-left-${partIndex}`,
            resolvedPart, trackedInlineChange, childIndex
          )
          tabLeaderLeftLineWidthPx = updateEstimatedLineWidthPxForText(
            tabLeaderLeftLineWidthPx, resolvedPart, child.style
          )
        }
        if (partIndex >= leftTextParts.length - 1) return
        const tabWidthPx = resolveTabSpacerWidthPx(
          tabLeaderLeftTabStopPositionsPx,
          tabLeaderLeftLineWidthPx, fallbackTabWidthPx
        )
        renderTabLeaderLeftSpacer(
          runsLeft,
          `${keyPrefix}-run-${childIndex}-left-tab-${partIndex}`,
          child.style, trackedInlineChange, tabWidthPx
        )
        tabLeaderLeftLineWidthPx += tabWidthPx
      })
    }
    renderRun(
      runsRight, child,
      `${keyPrefix}-run-${childIndex}-right`,
      resolveFieldText(rightText, fieldCtx, fieldState, 1),
      trackedInlineChange, childIndex
    )
    hasTabSplit = true
    consumeTrackedVisibleChild(child)
  }

  // ---- Return based on tab layout ----

  if (useCenterRightTabLayout) {
    const zones = buildAnchoredTabZones(3)
    const centerStopPx = Math.max(0, Math.round(paragraphFirstTabStopPx(paragraph, "center") ?? 0))
    const rightStopPx = Math.max(centerStopPx, Math.round(paragraphFirstTabStopPx(paragraph, "right") ?? centerStopPx))
    return h("div", {
      key: `${keyPrefix}-center-right-tabs`,
      "data-docx-tab-layout": "center-right",
      style: {
        display: "grid",
        gridTemplateColumns: `${centerStopPx}px 0px ${Math.max(0, rightStopPx - centerStopPx)}px 0px minmax(0, 1fr)`,
        alignItems: "start", width: "100%",
      },
    }, [
      h("span", { "data-docx-tab-zone": "0", style: { ...anchoredTabZoneStyle, gridColumn: "1 / 2", gridRow: "1 / 2" } }, zones[0]),
      h("span", { "data-docx-tab-zone": "1", style: { ...anchoredTabZoneStyle, gridColumn: "1 / -1", gridRow: "1 / 2", justifySelf: "start", marginLeft: centerStopPx, textAlign: "center", transform: "translateX(-50%)", width: "max-content", maxWidth: "100%" } }, zones[1]),
      h("span", { "data-docx-tab-zone": "2", style: { ...anchoredTabZoneStyle, gridColumn: "3 / 4", gridRow: "1 / 2", justifySelf: "end", justifyContent: "flex-end", textAlign: "right" } }, zones[2]),
    ])
  }

  if (useCenterTabLayout) {
    const zones = buildAnchoredTabZones(2)
    const centerStopPx = Math.max(0, Math.round(paragraphFirstTabStopPx(paragraph, "center") ?? 0))
    return h("div", {
      key: `${keyPrefix}-center-tabs`,
      "data-docx-tab-layout": "center",
      style: {
        display: "grid",
        gridTemplateColumns: `${centerStopPx}px 0px minmax(0, 1fr)`,
        alignItems: "start", width: "100%",
      },
    }, [
      zones[0].length > 0
        ? h("span", { "data-docx-tab-zone": "left", style: { ...anchoredTabZoneStyle, gridColumn: "1 / 2", gridRow: "1 / 2" } }, zones[0])
        : null,
      h("span", { "data-docx-tab-zone": "center", style: { ...anchoredTabZoneStyle, gridColumn: "1 / -1", gridRow: "1 / 2", justifySelf: "start", marginLeft: centerStopPx, textAlign: "center", transform: "translateX(-50%)", width: "max-content", maxWidth: "100%" } }, zones[1]),
    ])
  }

  if (useRightTabLayout) {
    const zones = buildAnchoredTabZones(2)
    const rightStopPx = Math.max(0, Math.round(paragraphFirstTabStopPx(paragraph, "right") ?? 0))
    return h("div", {
      key: `${keyPrefix}-right-tabs`,
      "data-docx-tab-layout": "right",
      style: {
        display: "grid",
        gridTemplateColumns: `${rightStopPx}px 0px minmax(0, 1fr)`,
        alignItems: "start", width: "100%",
      },
    }, [
      h("span", { "data-docx-tab-zone": "left", style: { ...anchoredTabZoneStyle, gridColumn: "1 / 2", gridRow: "1 / 2" } }, zones[0]),
      h("span", { "data-docx-tab-zone": "right", style: { ...anchoredTabZoneStyle, gridColumn: "1 / 2", gridRow: "1 / 2", justifySelf: "end", justifyContent: "flex-end", textAlign: "right" } }, zones[1]),
    ])
  }

  if (useTabLeaderLayout && hasTabSplit) {
    appendParagraphMarkChange(runsRight)
    return h("div", {
      key: `${keyPrefix}-toc`,
      "data-docx-tab-layout": "leader",
      style: { display: "flex", alignItems: "baseline", width: "100%" },
    }, [
      h("span", { "data-docx-tab-zone": "left", style: { display: "block", flex: "0 1 auto", minWidth: 0, whiteSpace: "pre-wrap" } }, runsLeft),
      h("span", { "aria-hidden": true, style: { ...tabLeaderStyle(tabStop?.leader, themedRunColor(tabLeaderColor, documentTheme)), flex: "1 1 auto", minWidth: 8, marginLeft: 6, marginRight: 6, height: "1em", alignSelf: "center" } }),
      h("span", { "data-docx-tab-zone": "right", style: { display: "block", flex: "0 0 max-content", minWidth: "max-content", width: "max-content", textAlign: "right", whiteSpace: "nowrap", textIndent: 0 } }, runsRight),
    ])
  }

  const finalRuns = runsLeft.length > 0 ? runsLeft : runs
  appendParagraphMarkChange(finalRuns)
  return finalRuns
}

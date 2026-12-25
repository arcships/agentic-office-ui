/**
 * Typography & Geometry Layout Auditor for Editable PPTX Decks.
 *
 * Detects actionable layout issues with element IDs and `suggestedBox` fix
 * geometry so AI agents can inspect and self-heal slides in memory:
 * - `text-overflow` (CJK/Latin proportional line-wrap height estimation)
 * - `out-of-bounds` (element extends outside slide canvas)
 * - `element-overlap` (substantive overlap between non-background content elements)
 * - `tiny-font` (font size below readable presentation threshold)
 * - `empty-title` (title/subtitle placeholder with no text)
 */

import {
  PPTX_EMU_PER_PT,
  getElementPlainText,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxTextParagraph,
} from "./model"

export type PptxLayoutIssueCode =
  | "text-overflow"
  | "out-of-bounds"
  | "element-overlap"
  | "tiny-font"
  | "empty-title"

export type PptxLayoutIssueSeverity = "error" | "warning" | "info"

export interface PptxLayoutIssue {
  id: string
  slideId: string
  slideIndex: number
  code: PptxLayoutIssueCode
  severity: PptxLayoutIssueSeverity
  message: string
  elementId?: string
  relatedElementId?: string
  metrics?: Record<string, number>
  suggestedBox?: PptxBoxEmu
}

export interface PptxLayoutAuditOptions {
  /** Minimum readable font size in pt. Defaults to `10`. */
  minFontSizePt?: number
  /** Overlap area ratio threshold relative to the smaller element. Defaults to `0.15`. */
  overlapThreshold?: number
  /** Line height multiplier fallback when paragraph omits `lineSpacing`. Defaults to `1.22`. */
  defaultLineHeight?: number
  /** Minimum margin preserved when computing suggested fixes. Defaults to `152_400` EMU (~16px). */
  safeMarginEmu?: number
}

function charWidthEm(ch: string): number {
  const code = ch.codePointAt(0) ?? 0
  // CJK Unified Ideographs, Hiragana, Katakana, Hangul, fullwidth punctuation
  if (
    (code >= 0x2e80 && code <= 0x9fff)
    || (code >= 0xac00 && code <= 0xd7af)
    || (code >= 0xf900 && code <= 0xfaff)
    || (code >= 0xff00 && code <= 0xffef)
    || (code >= 0x3000 && code <= 0x303f)
  ) {
    return 1.0
  }
  if (ch === " " || ch === "\t") return 0.28
  if ("ilI.,:;'!|".includes(ch)) return 0.28
  if ("mwMW@%".includes(ch)) return 0.85
  if (code >= 0x41 && code <= 0x5a) return 0.68 // uppercase Latin
  if (code >= 0x30 && code <= 0x39) return 0.56 // digits
  return 0.54 // lowercase Latin & symbols
}

function estimateTextHeightEmu(
  paragraphs: readonly PptxTextParagraph[],
  availableWidthEmu: number,
  defaultFontSizePt: number,
  defaultLineHeight: number,
): { heightEmu: number; lineCount: number; minFontPt: number } {
  const usableWidth = Math.max(PPTX_EMU_PER_PT, availableWidthEmu)
  let totalHeightEmu = 0
  let lineCount = 0
  let minFontPt = Number.POSITIVE_INFINITY

  for (const para of paragraphs) {
    const lineHeightMult = para.lineSpacing ?? defaultLineHeight
    const spaceBeforeEmu = (para.spaceBefore ?? 0) * PPTX_EMU_PER_PT
    const spaceAfterEmu = (para.spaceAfter ?? 0) * PPTX_EMU_PER_PT
    totalHeightEmu += spaceBeforeEmu

    let maxFontPt = defaultFontSizePt
    let curLineWidth = 0
    let paraLines = 1

    const fullRuns = para.runs.length > 0 ? para.runs : [{ text: "" }]
    for (const run of fullRuns) {
      const fSizePt = run.style?.fontSize ?? defaultFontSizePt
      if (run.text.trim().length > 0) {
        minFontPt = Math.min(minFontPt, fSizePt)
      }
      if (fSizePt > maxFontPt) maxFontPt = fSizePt
      const fSizeEmu = fSizePt * PPTX_EMU_PER_PT
      const boldFactor = run.style?.bold ? 1.07 : 1.0

      for (const ch of run.text) {
        if (ch === "\n") {
          paraLines += 1
          curLineWidth = 0
          continue
        }
        const cw = charWidthEm(ch) * fSizeEmu * boldFactor
        if (curLineWidth > 0 && curLineWidth + cw > usableWidth) {
          paraLines += 1
          curLineWidth = cw
        } else {
          curLineWidth += cw
        }
      }
    }

    lineCount += paraLines
    totalHeightEmu += paraLines * maxFontPt * PPTX_EMU_PER_PT * lineHeightMult + spaceAfterEmu
  }

  return {
    heightEmu: Math.round(totalHeightEmu),
    lineCount,
    minFontPt: Number.isFinite(minFontPt) ? minFontPt : defaultFontSizePt,
  }
}

function isBackgroundLike(el: EditablePptxElement, slideW: number, slideH: number): boolean {
  if (el.role === "background" || el.locked) return true
  const slideArea = slideW * slideH
  if (slideArea <= 0) return false
  const elArea = el.box.width * el.box.height
  return el.type === "shape" && elArea / slideArea >= 0.8 && !getElementPlainText(el).trim()
}

function rectIntersectionArea(a: PptxBoxEmu, b: PptxBoxEmu): number {
  const x1 = Math.max(a.x, b.x)
  const y1 = Math.max(a.y, b.y)
  const x2 = Math.min(a.x + a.width, b.x + b.width)
  const y2 = Math.min(a.y + a.height, b.y + b.height)
  if (x2 <= x1 || y2 <= y1) return 0
  return (x2 - x1) * (y2 - y1)
}

/**
 * Audit a single slide for typography and geometry issues.
 */
export function auditPptxSlideLayout(
  slide: EditablePptxSlide,
  deck: Pick<EditablePptxDeck, "widthEmu" | "heightEmu">,
  slideIndex = 0,
  options: PptxLayoutAuditOptions = {},
): PptxLayoutIssue[] {
  const minFontSizePt = options.minFontSizePt ?? 10
  const overlapThreshold = options.overlapThreshold ?? 0.15
  const defaultLineHeight = options.defaultLineHeight ?? 1.22
  const safeMargin = options.safeMarginEmu ?? 152_400

  const issues: PptxLayoutIssue[] = []
  const slideW = deck.widthEmu
  const slideH = deck.heightEmu
  let seq = 0
  const nextId = (code: PptxLayoutIssueCode): string => {
    seq += 1
    return `${slide.id}:${code}:${seq}`
  }

  const contentElements: EditablePptxElement[] = []

  for (const el of slide.elements) {
    if (el.hidden) continue
    const b = el.box

    // 1. Out of bounds
    if (b.x < 0 || b.y < 0 || b.x + b.width > slideW || b.y + b.height > slideH) {
      const clampedW = Math.min(b.width, Math.max(1, slideW))
      const clampedH = Math.min(b.height, Math.max(1, slideH))
      const clampedX = Math.max(0, Math.min(b.x, slideW - clampedW))
      const clampedY = Math.max(0, Math.min(b.y, slideH - clampedH))
      issues.push({
        id: nextId("out-of-bounds"),
        slideId: slide.id,
        slideIndex,
        code: "out-of-bounds",
        severity: "error",
        elementId: el.id,
        message: `Element "${el.name}" extends outside the slide canvas bounds.`,
        metrics: {
          x: b.x,
          y: b.y,
          right: b.x + b.width,
          bottom: b.y + b.height,
          slideWidth: slideW,
          slideHeight: slideH,
        },
        suggestedBox: {
          ...b,
          x: Math.round(clampedX),
          y: Math.round(clampedY),
          width: Math.round(clampedW),
          height: Math.round(clampedH),
        },
      })
    }

    // 2. Empty title placeholder
    const isTitle = el.role === "title" || el.placeholderType === "title" || el.placeholderType === "ctrTitle"
    if (isTitle && !getElementPlainText(el).trim()) {
      issues.push({
        id: nextId("empty-title"),
        slideId: slide.id,
        slideIndex,
        code: "empty-title",
        severity: "warning",
        elementId: el.id,
        message: `Title element "${el.name}" is empty.`,
      })
    }

    // 3. Text overflow & tiny font
    if ((el.type === "textbox" || el.type === "shape") && el.paragraphs && el.paragraphs.length > 0) {
      const plain = getElementPlainText(el).trim()
      if (plain.length > 0) {
        const insets = el.style.insets ?? { left: 91_440, top: 45_720, right: 91_440, bottom: 45_720 }
        const availW = Math.max(PPTX_EMU_PER_PT, b.width - insets.left - insets.right)
        const availH = Math.max(0, b.height - insets.top - insets.bottom)
        const baseFontPt = el.style.text?.fontSize ?? el.paragraphs[0]?.runs?.[0]?.style?.fontSize ?? 18
        const est = estimateTextHeightEmu(el.paragraphs, availW, baseFontPt, defaultLineHeight)

        if (est.minFontPt < minFontSizePt) {
          issues.push({
            id: nextId("tiny-font"),
            slideId: slide.id,
            slideIndex,
            code: "tiny-font",
            severity: "warning",
            elementId: el.id,
            message: `Element "${el.name}" uses small font size (${est.minFontPt.toFixed(1)}pt < ${minFontSizePt}pt).`,
            metrics: { fontSizePt: est.minFontPt, thresholdPt: minFontSizePt },
          })
        }

        if (est.heightEmu > availH * 1.08) {
          const neededH = est.heightEmu + insets.top + insets.bottom
          const maxH = Math.max(b.height, slideH - Math.max(0, b.y) - safeMargin)
          const suggestedH = Math.min(Math.round(neededH), Math.round(maxH))
          issues.push({
            id: nextId("text-overflow"),
            slideId: slide.id,
            slideIndex,
            code: "text-overflow",
            severity: "warning",
            elementId: el.id,
            message: `Text in "${el.name}" likely overflows (${est.lineCount} estimated lines, need ~${Math.round(neededH / PPTX_EMU_PER_PT)}pt height).`,
            metrics: {
              estimatedHeightEmu: est.heightEmu,
              availableHeightEmu: availH,
              estimatedLines: est.lineCount,
              overflowRatio: availH > 0 ? Number((est.heightEmu / availH).toFixed(2)) : 99,
            },
            suggestedBox: {
              ...b,
              height: Math.max(b.height, suggestedH),
            },
          })
        }
      }
    }

    if (!isBackgroundLike(el, slideW, slideH)) {
      contentElements.push(el)
    }
  }

  // 4. Pairwise substantive overlap among non-background content elements
  for (let i = 0; i < contentElements.length; i += 1) {
    const a = contentElements[i]!
    const areaA = a.box.width * a.box.height
    if (areaA <= 0) continue
    for (let j = i + 1; j < contentElements.length; j += 1) {
      const b = contentElements[j]!
      const areaB = b.box.width * b.box.height
      if (areaB <= 0) continue
      const inter = rectIntersectionArea(a.box, b.box)
      if (inter <= 0) continue
      const ratio = inter / Math.min(areaA, areaB)
      if (ratio >= overlapThreshold) {
        const moveDownY = a.box.y + a.box.height + safeMargin
        const suggestedBox: PptxBoxEmu = moveDownY + b.box.height <= slideH
          ? { ...b.box, y: Math.round(moveDownY) }
          : { ...b.box, x: Math.round(Math.min(slideW - b.box.width, a.box.x + a.box.width + safeMargin)) }
        issues.push({
          id: nextId("element-overlap"),
          slideId: slide.id,
          slideIndex,
          code: "element-overlap",
          severity: "warning",
          elementId: b.id,
          relatedElementId: a.id,
          message: `Elements "${a.name}" and "${b.name}" overlap (${Math.round(ratio * 100)}%).`,
          metrics: {
            overlapAreaEmu2: inter,
            overlapRatio: Number(ratio.toFixed(2)),
          },
          suggestedBox,
        })
      }
    }
  }

  return issues
}

export interface PptxDeckLayoutAuditReport {
  slideCount: number
  issueCount: number
  errorCount: number
  warningCount: number
  issues: PptxLayoutIssue[]
}

/**
 * Audit every slide in an `EditablePptxDeck`.
 */
export function auditPptxDeckLayout(
  deck: EditablePptxDeck,
  options: PptxLayoutAuditOptions = {},
): PptxDeckLayoutAuditReport {
  const issues: PptxLayoutIssue[] = []
  for (let i = 0; i < deck.slides.length; i += 1) {
    issues.push(...auditPptxSlideLayout(deck.slides[i]!, deck, i, options))
  }
  return {
    slideCount: deck.slides.length,
    issueCount: issues.length,
    errorCount: issues.filter((i) => i.severity === "error").length,
    warningCount: issues.filter((i) => i.severity === "warning").length,
    issues,
  }
}

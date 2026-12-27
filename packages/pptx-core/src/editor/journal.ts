/**
 * Reversible Operation Journal & Transaction Runner for `EditablePptxDeck`.
 *
 * Supports atomic transactions with exact inverse patches for undo/redo,
 * dirty-slide/element/part tracking for byte-preserving export, and
 * `mode: "review"` proposals (`acceptProposal` / `rejectProposal` /
 * `acceptAllProposals` / `rejectAllProposals`).
 */

import {
  cloneEditableElement,
  cloneEditableSlide,
  cloneEditableValue,
  findElementInDeck,
  findElementInSlide,
  nextSlideShapeId,
  textToParagraphs,
  getElementPlainText,
  type EditablePptxDeck,
  type EditablePptxElement,
  type EditablePptxSlide,
  type PptxBoxEmu,
  type PptxChartData,
  type PptxElementStyle,
  type PptxSlideBackground,
  type PptxTableCell,
  type PptxTextParagraph,
} from "./model"
import { createBlankPptxSlide, createEditorId } from "./factory"
import { relationshipsPathFor } from "./parser"

export type PptxTransactionMode = "immediate" | "review"
export type PptxProposalStatus = "pending" | "accepted" | "rejected"

export type PptxTransactionOp =
  | { type: "add_slide"; index?: number; slide?: EditablePptxSlide; backgroundColor?: string; speakerNotes?: string }
  | { type: "duplicate_slide"; slideId: string; insertIndex?: number }
  | { type: "delete_slide"; slideId: string }
  | { type: "reorder_slides"; fromIndex: number; toIndex: number }
  | { type: "set_slide_background"; slideId: string; background: PptxSlideBackground }
  | { type: "set_speaker_notes"; slideId: string; notes: string }
  | { type: "add_element"; slideId: string; element: EditablePptxElement; index?: number }
  | { type: "delete_element"; elementId: string }
  | { type: "duplicate_element"; elementId: string; offsetEmu?: { dx: number; dy: number } }
  | { type: "update_element_geometry"; elementId: string; box: Partial<PptxBoxEmu> }
  | { type: "update_element_text"; elementId: string; text?: string; paragraphs?: PptxTextParagraph[] }
  | { type: "update_element_style"; elementId: string; style: Partial<PptxElementStyle> }
  | { type: "reorder_element_z"; elementId: string; toIndex?: number; action?: "front" | "back" | "forward" | "backward" }
  | { type: "update_table_cell"; elementId: string; row: number; col: number; text?: string; cell?: Partial<PptxTableCell> }
  | { type: "update_chart_data"; elementId: string; data: Partial<PptxChartData> }
  | { type: "batch"; ops: PptxTransactionOp[]; description?: string }
  | { type: "reset" }

export interface PptxDirtySnapshot {
  dirtySlideIds: string[]
  dirtyElementIds: string[]
  structureDirty: boolean
}

export interface PptxInverseEntry {
  kind: "deck_snapshot" | "slide_restore" | "slide_remove" | "slides_order" | "element_restore" | "element_remove" | "element_z" | "background" | "notes"
  slideId?: string
  slideIndex?: number
  slide?: EditablePptxSlide
  elementId?: string
  parentGroupId?: string
  index?: number
  element?: EditablePptxElement
  orderIds?: string[]
  background?: PptxSlideBackground | undefined
  dirtyBackground?: boolean
  notes?: string | undefined
  dirtyNotes?: boolean
  slideDirty?: boolean
  deckSnapshot?: {
    slides: EditablePptxSlide[]
    structureDirty: boolean
    dirtySlideIds: string[]
    dirtyElementIds: string[]
  }
}

export interface PptxProposalRecord {
  id: string
  batchId: string
  format: "pptx"
  status: PptxProposalStatus
  summary: string
  author: string
  createdAt: string
  beforePreview?: string
  afterPreview?: string
  dirtySlideIds: string[]
  dirtyElementIds: string[]
  affectedPartPaths: string[]
  metadata?: Record<string, unknown>
}

export interface PptxJournalEntry {
  batchId: string
  author: string
  description: string
  mode: PptxTransactionMode
  timestamp: string
  ops: PptxTransactionOp[]
  inverse: PptxInverseEntry[]
  dirtySlideIds: string[]
  dirtyElementIds: string[]
  affectedPartPaths: string[]
  beforePreview?: string
  afterPreview?: string
  createdIds: string[]
  beforeDirty: PptxDirtySnapshot
  afterDirty: PptxDirtySnapshot
  proposal?: PptxProposalRecord
  reverted?: boolean
}

export interface PptxTransactionResult {
  ok: boolean
  batchId: string
  mode: PptxTransactionMode
  applied: boolean
  revision: number
  dirtySlideIds: string[]
  dirtyElementIds: string[]
  affectedPartPaths: string[]
  createdIds: string[]
  beforePreview?: string
  afterPreview?: string
  proposal?: PptxProposalRecord
  errors: string[]
}

export interface RunPptxTransactionOptions {
  author?: string
  batchId?: string
  description?: string
  mode?: PptxTransactionMode
  opLog?: PptxOpLog
}

function captureDirty(deck: EditablePptxDeck): PptxDirtySnapshot {
  return {
    dirtySlideIds: [...deck.dirtySlideIds],
    dirtyElementIds: [...deck.dirtyElementIds],
    structureDirty: Boolean(deck.structureDirty),
  }
}

function restoreDirty(deck: EditablePptxDeck, snap: PptxDirtySnapshot): void {
  deck.dirtySlideIds = new Set(snap.dirtySlideIds)
  deck.dirtyElementIds = new Set(snap.dirtyElementIds)
  deck.structureDirty = snap.structureDirty
}

function markSlideDirty(deck: EditablePptxDeck, slide: EditablePptxSlide, dirtyIds: Set<string>, affectedParts: Set<string>): void {
  slide.dirty = true
  deck.dirtySlideIds.add(slide.id)
  dirtyIds.add(slide.id)
  affectedParts.add(slide.partPath)
}

function markElementDirty(deck: EditablePptxDeck, slide: EditablePptxSlide, el: EditablePptxElement, dirtySlideIds: Set<string>, dirtyElIds: Set<string>, affectedParts: Set<string>): void {
  el.dirty = true
  deck.dirtyElementIds.add(el.id)
  dirtyElIds.add(el.id)
  markSlideDirty(deck, slide, dirtySlideIds, affectedParts)
}

function previewElement(el: EditablePptxElement): string {
  const txt = getElementPlainText(el).trim()
  const box = `(${Math.round(el.box.x)},${Math.round(el.box.y)} ${Math.round(el.box.width)}x${Math.round(el.box.height)})`
  return txt ? `${el.type} "${txt.slice(0, 60)}" ${box}` : `${el.type} ${el.name} ${box}`
}

function previewSlide(slide: EditablePptxSlide): string {
  return `Slide ${slide.partPath} (${slide.elements.length} elements)`
}

function reassignElementIdsForClone(el: EditablePptxElement, slide: EditablePptxSlide, parentGroupPath: string[]): EditablePptxElement {
  const cloned = cloneEditableElement(el)
  cloned.id = createEditorId("el")
  cloned.shapeId = nextSlideShapeId(slide)
  cloned.groupPath = [...parentGroupPath]
  cloned.rawXml = undefined
  cloned.dirty = true
  if (cloned.type === "group") {
    const nextPath = [...parentGroupPath, cloned.shapeId]
    cloned.children = cloned.children.map((child) => reassignElementIdsForClone(child, slide, nextPath))
  }
  return cloned
}

function findSlideById(deck: EditablePptxDeck, slideId: string): { slide: EditablePptxSlide; index: number } | undefined {
  const index = deck.slides.findIndex((s) => s.id === slideId)
  if (index < 0) return undefined
  return { slide: deck.slides[index]!, index }
}

function applyInverseEntry(deck: EditablePptxDeck, inv: PptxInverseEntry): void {
  switch (inv.kind) {
    case "deck_snapshot": {
      if (!inv.deckSnapshot) return
      deck.slides = inv.deckSnapshot.slides.map((s) => cloneEditableSlide(s))
      deck.structureDirty = inv.deckSnapshot.structureDirty
      deck.dirtySlideIds = new Set(inv.deckSnapshot.dirtySlideIds)
      deck.dirtyElementIds = new Set(inv.deckSnapshot.dirtyElementIds)
      break
    }
    case "slide_remove": {
      if (!inv.slideId) return
      const idx = deck.slides.findIndex((s) => s.id === inv.slideId)
      if (idx >= 0) deck.slides.splice(idx, 1)
      deck.structureDirty = true
      break
    }
    case "slide_restore": {
      if (!inv.slide) return
      const insertAt = Math.max(0, Math.min(deck.slides.length, inv.slideIndex ?? deck.slides.length))
      deck.slides.splice(insertAt, 0, cloneEditableSlide(inv.slide))
      deck.structureDirty = true
      break
    }
    case "slides_order": {
      if (!inv.orderIds) return
      const byId = new Map(deck.slides.map((s) => [s.id, s]))
      const reordered: EditablePptxSlide[] = []
      for (const id of inv.orderIds) {
        const s = byId.get(id)
        if (s) reordered.push(s)
      }
      for (const s of deck.slides) {
        if (!inv.orderIds.includes(s.id)) reordered.push(s)
      }
      deck.slides = reordered
      deck.structureDirty = true
      break
    }
    case "background": {
      if (!inv.slideId) return
      const found = findSlideById(deck, inv.slideId)
      if (!found) return
      found.slide.background = inv.background ? cloneEditableValue(inv.background) : undefined
      found.slide.dirtyBackground = Boolean(inv.dirtyBackground)
      found.slide.dirty = Boolean(inv.slideDirty)
      break
    }
    case "notes": {
      if (!inv.slideId) return
      const found = findSlideById(deck, inv.slideId)
      if (!found) return
      found.slide.speakerNotes = inv.notes
      found.slide.dirtyNotes = Boolean(inv.dirtyNotes)
      found.slide.dirty = Boolean(inv.slideDirty)
      break
    }
    case "element_remove": {
      if (!inv.elementId) return
      const found = findElementInDeck(deck, inv.elementId)
      if (found) found.siblings.splice(found.indexInSiblings, 1)
      break
    }
    case "element_restore": {
      if (!inv.slideId || !inv.element) return
      const foundSlide = findSlideById(deck, inv.slideId)
      if (!foundSlide) return
      let targetList = foundSlide.slide.elements
      if (inv.parentGroupId) {
        const grpLookup = findElementInSlide(foundSlide.slide, foundSlide.index, inv.parentGroupId)
        if (grpLookup?.element.type === "group") {
          targetList = grpLookup.element.children
        }
      }
      const existingIdx = targetList.findIndex((e) => e.id === inv.element!.id)
      const restored = cloneEditableElement(inv.element)
      if (existingIdx >= 0) {
        targetList[existingIdx] = restored
      } else {
        const at = Math.max(0, Math.min(targetList.length, inv.index ?? targetList.length))
        targetList.splice(at, 0, restored)
      }
      foundSlide.slide.dirty = Boolean(inv.slideDirty)
      break
    }
    case "element_z": {
      if (!inv.slideId || !inv.orderIds) return
      const foundSlide = findSlideById(deck, inv.slideId)
      if (!foundSlide) return
      let targetList = foundSlide.slide.elements
      if (inv.parentGroupId) {
        const grpLookup = findElementInSlide(foundSlide.slide, foundSlide.index, inv.parentGroupId)
        if (grpLookup?.element.type === "group") targetList = grpLookup.element.children
      }
      const byId = new Map(targetList.map((e) => [e.id, e]))
      const next: EditablePptxElement[] = []
      for (const id of inv.orderIds) {
        const el = byId.get(id)
        if (el) next.push(el)
      }
      for (const el of targetList) {
        if (!inv.orderIds.includes(el.id)) next.push(el)
      }
      targetList.splice(0, targetList.length, ...next)
      foundSlide.slide.dirty = Boolean(inv.slideDirty)
      break
    }
  }
}

function applySingleOp(
  deck: EditablePptxDeck,
  op: PptxTransactionOp,
  inverse: PptxInverseEntry[],
  dirtySlideIds: Set<string>,
  dirtyElementIds: Set<string>,
  affectedPartPaths: Set<string>,
  createdIds: string[],
  beforePreviews: string[],
  afterPreviews: string[],
  errors: string[],
): void {
  switch (op.type) {
    case "batch": {
      for (const child of op.ops) {
        applySingleOp(deck, child, inverse, dirtySlideIds, dirtyElementIds, affectedPartPaths, createdIds, beforePreviews, afterPreviews, errors)
      }
      break
    }
    case "reset": {
      inverse.push({
        kind: "deck_snapshot",
        deckSnapshot: {
          slides: deck.slides.map((s) => cloneEditableSlide(s)),
          structureDirty: Boolean(deck.structureDirty),
          dirtySlideIds: [...deck.dirtySlideIds],
          dirtyElementIds: [...deck.dirtyElementIds],
        },
      })
      beforePreviews.push(`${deck.slides.length} slides`)
      const freshSlide = createBlankPptxSlide(deck)
      deck.slides = [freshSlide]
      deck.dirtySlideIds = new Set([freshSlide.id])
      deck.dirtyElementIds = new Set()
      deck.structureDirty = true
      dirtySlideIds.add(freshSlide.id)
      affectedPartPaths.add("ppt/presentation.xml")
      affectedPartPaths.add(freshSlide.partPath)
      createdIds.push(freshSlide.id)
      afterPreviews.push(`Reset to 1 blank slide`)
      break
    }
    case "add_slide": {
      const slide = op.slide
        ? cloneEditableSlide(op.slide)
        : createBlankPptxSlide(deck, { backgroundColor: op.backgroundColor, speakerNotes: op.speakerNotes })
      const at = op.index !== undefined ? Math.max(0, Math.min(deck.slides.length, op.index)) : deck.slides.length
      deck.slides.splice(at, 0, slide)
      deck.structureDirty = true
      markSlideDirty(deck, slide, dirtySlideIds, affectedPartPaths)
      affectedPartPaths.add("ppt/presentation.xml")
      affectedPartPaths.add("ppt/_rels/presentation.xml.rels")
      affectedPartPaths.add("[Content_Types].xml")
      inverse.push({ kind: "slide_remove", slideId: slide.id })
      createdIds.push(slide.id)
      beforePreviews.push(`${deck.slides.length - 1} slides`)
      afterPreviews.push(`Added ${previewSlide(slide)} at #${at + 1}`)
      break
    }
    case "duplicate_slide": {
      const found = findSlideById(deck, op.slideId)
      if (!found) {
        errors.push(`Slide not found: ${op.slideId}`)
        return
      }
      const cloned = createBlankPptxSlide(deck, {
        backgroundColor: found.slide.background?.fill.type === "solid" ? found.slide.background.fill.color : undefined,
        speakerNotes: found.slide.speakerNotes,
        layoutPath: found.slide.layoutPath,
      })
      if (found.slide.background) cloned.background = cloneEditableValue(found.slide.background)
      cloned.elements = found.slide.elements.map((el) => reassignElementIdsForClone(el, cloned, []))
      const at = op.insertIndex !== undefined ? Math.max(0, Math.min(deck.slides.length, op.insertIndex)) : found.index + 1
      deck.slides.splice(at, 0, cloned)
      deck.structureDirty = true
      markSlideDirty(deck, cloned, dirtySlideIds, affectedPartPaths)
      affectedPartPaths.add("ppt/presentation.xml")
      affectedPartPaths.add("ppt/_rels/presentation.xml.rels")
      inverse.push({ kind: "slide_remove", slideId: cloned.id })
      createdIds.push(cloned.id)
      beforePreviews.push(previewSlide(found.slide))
      afterPreviews.push(`Duplicated to ${previewSlide(cloned)}`)
      break
    }
    case "delete_slide": {
      const found = findSlideById(deck, op.slideId)
      if (!found) {
        errors.push(`Slide not found: ${op.slideId}`)
        return
      }
      if (deck.slides.length <= 1) {
        errors.push("Cannot delete the last remaining slide.")
        return
      }
      beforePreviews.push(previewSlide(found.slide))
      inverse.push({ kind: "slide_restore", slideIndex: found.index, slide: cloneEditableSlide(found.slide) })
      deck.slides.splice(found.index, 1)
      deck.structureDirty = true
      dirtySlideIds.add(found.slide.id)
      affectedPartPaths.add("ppt/presentation.xml")
      affectedPartPaths.add("ppt/_rels/presentation.xml.rels")
      affectedPartPaths.add(found.slide.partPath)
      afterPreviews.push(`Deleted slide #${found.index + 1}`)
      break
    }
    case "reorder_slides": {
      const { fromIndex, toIndex } = op
      if (fromIndex < 0 || fromIndex >= deck.slides.length || toIndex < 0 || toIndex >= deck.slides.length) {
        errors.push(`Invalid slide reorder indices: ${fromIndex} -> ${toIndex}`)
        return
      }
      if (fromIndex === toIndex) return
      inverse.push({ kind: "slides_order", orderIds: deck.slides.map((s) => s.id) })
      const [moved] = deck.slides.splice(fromIndex, 1)
      deck.slides.splice(toIndex, 0, moved!)
      deck.structureDirty = true
      affectedPartPaths.add("ppt/presentation.xml")
      beforePreviews.push(`Slide #${fromIndex + 1}`)
      afterPreviews.push(`Moved to #${toIndex + 1}`)
      break
    }
    case "set_slide_background": {
      const found = findSlideById(deck, op.slideId)
      if (!found) {
        errors.push(`Slide not found: ${op.slideId}`)
        return
      }
      inverse.push({
        kind: "background",
        slideId: found.slide.id,
        background: found.slide.background ? cloneEditableValue(found.slide.background) : undefined,
        dirtyBackground: Boolean(found.slide.dirtyBackground),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(JSON.stringify(found.slide.background?.fill ?? null))
      found.slide.background = cloneEditableValue(op.background)
      found.slide.dirtyBackground = true
      markSlideDirty(deck, found.slide, dirtySlideIds, affectedPartPaths)
      afterPreviews.push(JSON.stringify(op.background.fill))
      break
    }
    case "set_speaker_notes": {
      const found = findSlideById(deck, op.slideId)
      if (!found) {
        errors.push(`Slide not found: ${op.slideId}`)
        return
      }
      inverse.push({
        kind: "notes",
        slideId: found.slide.id,
        notes: found.slide.speakerNotes,
        dirtyNotes: Boolean(found.slide.dirtyNotes),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(found.slide.speakerNotes ?? "")
      found.slide.speakerNotes = op.notes
      found.slide.dirtyNotes = true
      deck.dirtySlideIds.add(found.slide.id)
      dirtySlideIds.add(found.slide.id)
      if (found.slide.notesPath) affectedPartPaths.add(found.slide.notesPath)
      affectedPartPaths.add(relationshipsPathFor(found.slide.partPath))
      afterPreviews.push(op.notes)
      break
    }
    case "add_element": {
      const found = findSlideById(deck, op.slideId)
      if (!found) {
        errors.push(`Slide not found: ${op.slideId}`)
        return
      }
      const el = cloneEditableElement(op.element)
      if (!el.shapeId) el.shapeId = nextSlideShapeId(found.slide)
      const at = op.index !== undefined ? Math.max(0, Math.min(found.slide.elements.length, op.index)) : found.slide.elements.length
      found.slide.elements.splice(at, 0, el)
      markElementDirty(deck, found.slide, el, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      inverse.push({ kind: "element_remove", elementId: el.id })
      createdIds.push(el.id)
      afterPreviews.push(`Added ${previewElement(el)}`)
      break
    }
    case "delete_element": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      beforePreviews.push(previewElement(found.element))
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      found.siblings.splice(found.indexInSiblings, 1)
      if (parentGroupId) {
        const parent = found.ancestors[found.ancestors.length - 1]!
        parent.dirty = true
        dirtyElementIds.add(parent.id)
      }
      dirtyElementIds.add(found.element.id)
      deck.dirtyElementIds.add(found.element.id)
      markSlideDirty(deck, found.slide, dirtySlideIds, affectedPartPaths)
      afterPreviews.push(`Deleted ${found.element.name}`)
      break
    }
    case "duplicate_element": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      const parentGroup = found.ancestors[found.ancestors.length - 1]
      const cloned = reassignElementIdsForClone(found.element, found.slide, found.element.groupPath)
      const dx = op.offsetEmu?.dx ?? 190_500
      const dy = op.offsetEmu?.dy ?? 190_500
      cloned.box.x += dx
      cloned.box.y += dy
      found.siblings.splice(found.indexInSiblings + 1, 0, cloned)
      if (parentGroup) parentGroup.dirty = true
      markElementDirty(deck, found.slide, cloned, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      inverse.push({ kind: "element_remove", elementId: cloned.id })
      createdIds.push(cloned.id)
      beforePreviews.push(previewElement(found.element))
      afterPreviews.push(`Duplicated to ${previewElement(cloned)}`)
      break
    }
    case "update_element_geometry": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(previewElement(found.element))
      found.element.box = {
        ...found.element.box,
        ...(op.box.x !== undefined ? { x: Math.round(op.box.x) } : {}),
        ...(op.box.y !== undefined ? { y: Math.round(op.box.y) } : {}),
        ...(op.box.width !== undefined ? { width: Math.max(0, Math.round(op.box.width)) } : {}),
        ...(op.box.height !== undefined ? { height: Math.max(0, Math.round(op.box.height)) } : {}),
        ...(op.box.rotation !== undefined ? { rotation: op.box.rotation } : {}),
        ...(op.box.flipH !== undefined ? { flipH: op.box.flipH } : {}),
        ...(op.box.flipV !== undefined ? { flipV: op.box.flipV } : {}),
      }
      if (found.ancestors.length > 0) found.ancestors[found.ancestors.length - 1]!.dirty = true
      markElementDirty(deck, found.slide, found.element, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      afterPreviews.push(previewElement(found.element))
      break
    }
    case "update_element_text": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      if (found.element.type !== "textbox" && found.element.type !== "shape") {
        errors.push(`Element ${op.elementId} (${found.element.type}) does not support text updates.`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(getElementPlainText(found.element))
      if (op.paragraphs) {
        found.element.paragraphs = cloneEditableValue(op.paragraphs)
      } else if (op.text !== undefined) {
        const existingFirstRunStyle = found.element.paragraphs?.[0]?.runs?.[0]?.style
        const existingFirstAlign = found.element.paragraphs?.[0]?.align ?? found.element.style.textAlign
        found.element.paragraphs = textToParagraphs(op.text, {
          align: existingFirstAlign,
          runStyle: existingFirstRunStyle ?? found.element.style.text,
        })
      }
      if (found.ancestors.length > 0) found.ancestors[found.ancestors.length - 1]!.dirty = true
      markElementDirty(deck, found.slide, found.element, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      afterPreviews.push(getElementPlainText(found.element))
      break
    }
    case "update_element_style": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(JSON.stringify(found.element.style))
      found.element.style = {
        ...found.element.style,
        ...cloneEditableValue(op.style),
        ...(op.style.text ? { text: { ...found.element.style.text, ...op.style.text } } : {}),
        ...(op.style.insets ? { insets: { ...found.element.style.insets, ...op.style.insets } } : {}),
      }
      // Also propagate run-level text style changes into existing runs when caller passes style.text
      if (op.style.text && (found.element.type === "textbox" || found.element.type === "shape") && found.element.paragraphs) {
        for (const para of found.element.paragraphs) {
          for (const run of para.runs) {
            run.style = { ...run.style, ...op.style.text }
          }
        }
      }
      if (op.style.textAlign && (found.element.type === "textbox" || found.element.type === "shape") && found.element.paragraphs) {
        for (const para of found.element.paragraphs) para.align = op.style.textAlign
      }
      if (found.ancestors.length > 0) found.ancestors[found.ancestors.length - 1]!.dirty = true
      markElementDirty(deck, found.slide, found.element, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      afterPreviews.push(JSON.stringify(found.element.style))
      break
    }
    case "reorder_element_z": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found) {
        errors.push(`Element not found: ${op.elementId}`)
        return
      }
      const len = found.siblings.length
      if (len <= 1) return
      let targetIdx = found.indexInSiblings
      if (op.toIndex !== undefined) targetIdx = Math.max(0, Math.min(len - 1, op.toIndex))
      else if (op.action === "front") targetIdx = len - 1
      else if (op.action === "back") targetIdx = 0
      else if (op.action === "forward") targetIdx = Math.min(len - 1, found.indexInSiblings + 1)
      else if (op.action === "backward") targetIdx = Math.max(0, found.indexInSiblings - 1)
      if (targetIdx === found.indexInSiblings) return

      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_z",
        slideId: found.slide.id,
        parentGroupId,
        orderIds: found.siblings.map((e) => e.id),
        slideDirty: Boolean(found.slide.dirty),
      })
      const [moved] = found.siblings.splice(found.indexInSiblings, 1)
      found.siblings.splice(targetIdx, 0, moved!)
      markSlideDirty(deck, found.slide, dirtySlideIds, affectedPartPaths)
      dirtyElementIds.add(found.element.id)
      beforePreviews.push(`z=${found.indexInSiblings}`)
      afterPreviews.push(`z=${targetIdx}`)
      break
    }
    case "update_table_cell": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found || found.element.type !== "table") {
        errors.push(`Table element not found: ${op.elementId}`)
        return
      }
      const row = found.element.rows[op.row]
      if (!row || !row[op.col]) {
        errors.push(`Table cell out of range: (${op.row}, ${op.col})`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      const cell = row[op.col]!
      beforePreviews.push(cell.text)
      if (op.cell) {
        Object.assign(cell, cloneEditableValue(op.cell))
      }
      if (op.text !== undefined) {
        cell.text = op.text
        cell.paragraphs = textToParagraphs(op.text)
      }
      markElementDirty(deck, found.slide, found.element, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      afterPreviews.push(cell.text)
      break
    }
    case "update_chart_data": {
      const found = findElementInDeck(deck, op.elementId)
      if (!found || found.element.type !== "chart") {
        errors.push(`Chart element not found: ${op.elementId}`)
        return
      }
      const parentGroupId = found.ancestors[found.ancestors.length - 1]?.id
      inverse.push({
        kind: "element_restore",
        slideId: found.slide.id,
        parentGroupId,
        index: found.indexInSiblings,
        element: cloneEditableElement(found.element),
        slideDirty: Boolean(found.slide.dirty),
      })
      beforePreviews.push(JSON.stringify(found.element.data))
      found.element.data = {
        ...found.element.data,
        ...cloneEditableValue(op.data),
      }
      if (found.element.chartPath) affectedPartPaths.add(found.element.chartPath)
      markElementDirty(deck, found.slide, found.element, dirtySlideIds, dirtyElementIds, affectedPartPaths)
      afterPreviews.push(JSON.stringify(found.element.data))
      break
    }
  }
}

/**
 * Reversible operation journal managing undo/redo history and `review`-mode proposals.
 */
export class PptxOpLog {
  private readonly undoStack: PptxJournalEntry[] = []
  private readonly redoStack: PptxJournalEntry[] = []
  private readonly proposals = new Map<string, { entry: PptxJournalEntry; record: PptxProposalRecord }>()

  get canUndo(): boolean {
    return this.undoStack.length > 0
  }

  get canRedo(): boolean {
    return this.redoStack.length > 0
  }

  get history(): readonly PptxJournalEntry[] {
    return this.undoStack
  }

  get pendingProposals(): PptxProposalRecord[] {
    const out: PptxProposalRecord[] = []
    for (const item of this.proposals.values()) {
      if (item.record.status === "pending") out.push(item.record)
    }
    return out
  }

  getAllProposals(): PptxProposalRecord[] {
    return Array.from(this.proposals.values(), (item) => item.record)
  }

  record(entry: PptxJournalEntry): void {
    this.undoStack.push(entry)
    this.redoStack.length = 0
    if (entry.proposal) {
      this.proposals.set(entry.proposal.id, { entry, record: entry.proposal })
    }
  }

  undo(deck: EditablePptxDeck): boolean {
    const entry = this.undoStack.pop()
    if (!entry) return false
    for (let i = entry.inverse.length - 1; i >= 0; i -= 1) {
      applyInverseEntry(deck, entry.inverse[i]!)
    }
    restoreDirty(deck, entry.beforeDirty)
    deck.revision += 1
    entry.reverted = true
    if (entry.proposal && entry.proposal.status === "pending") {
      entry.proposal.status = "rejected"
    }
    this.redoStack.push(entry)
    return true
  }

  redo(deck: EditablePptxDeck): boolean {
    const entry = this.redoStack.pop()
    if (!entry) return false
    const dummyInv: PptxInverseEntry[] = []
    const dummyDirtySlides = new Set<string>()
    const dummyDirtyEls = new Set<string>()
    const dummyParts = new Set<string>()
    const dummyCreated: string[] = []
    const dummyBefore: string[] = []
    const dummyAfter: string[] = []
    const dummyErrors: string[] = []
    for (const op of entry.ops) {
      applySingleOp(deck, op, dummyInv, dummyDirtySlides, dummyDirtyEls, dummyParts, dummyCreated, dummyBefore, dummyAfter, dummyErrors)
    }
    entry.inverse = dummyInv
    restoreDirty(deck, entry.afterDirty)
    deck.revision += 1
    entry.reverted = false
    if (entry.proposal && entry.proposal.status === "rejected") {
      entry.proposal.status = "pending"
    }
    this.undoStack.push(entry)
    return true
  }

  acceptProposal(proposalId: string): boolean {
    const item = this.proposals.get(proposalId)
    if (!item || item.record.status !== "pending") return false
    item.record.status = "accepted"
    return true
  }

  rejectProposal(deck: EditablePptxDeck, proposalId: string): boolean {
    const item = this.proposals.get(proposalId)
    if (!item || item.record.status !== "pending") return false
    const { entry, record } = item
    if (!entry.reverted) {
      for (let i = entry.inverse.length - 1; i >= 0; i -= 1) {
        applyInverseEntry(deck, entry.inverse[i]!)
      }
      entry.reverted = true
      deck.revision += 1
      // Remove from undoStack if still there so undo doesn't double-revert.
      const idx = this.undoStack.indexOf(entry)
      if (idx >= 0) this.undoStack.splice(idx, 1)
    }
    record.status = "rejected"
    return true
  }

  acceptAllProposals(batchId?: string): number {
    let count = 0
    for (const item of this.proposals.values()) {
      if (item.record.status !== "pending") continue
      if (batchId && item.record.batchId !== batchId) continue
      item.record.status = "accepted"
      count += 1
    }
    return count
  }

  rejectAllProposals(deck: EditablePptxDeck, batchId?: string): number {
    const toReject: string[] = []
    for (const item of this.proposals.values()) {
      if (item.record.status !== "pending") continue
      if (batchId && item.record.batchId !== batchId) continue
      toReject.push(item.record.id)
    }
    // Revert newest first to preserve inverse ordering.
    let count = 0
    for (let i = toReject.length - 1; i >= 0; i -= 1) {
      if (this.rejectProposal(deck, toReject[i]!)) count += 1
    }
    return count
  }
}

/**
 * Execute one or more `PptxTransactionOp` operations atomically against `deck`.
 * Records inverse patches and optional `review`-mode proposal metadata in `opLog`.
 */
export function runPptxTransaction(
  deck: EditablePptxDeck,
  ops: readonly PptxTransactionOp[],
  options: RunPptxTransactionOptions = {},
): PptxTransactionResult {
  const mode: PptxTransactionMode = options.mode ?? "immediate"
  const batchId = options.batchId ?? createEditorId("txn")
  const author = options.author ?? "user"
  const description = options.description ?? (ops.length === 1 ? ops[0]!.type : `batch(${ops.length})`)

  const beforeDirty = captureDirty(deck)
  const inverse: PptxInverseEntry[] = []
  const dirtySlideIds = new Set<string>()
  const dirtyElementIds = new Set<string>()
  const affectedPartPaths = new Set<string>()
  const createdIds: string[] = []
  const beforePreviews: string[] = []
  const afterPreviews: string[] = []
  const errors: string[] = []

  const opList = [...ops]
  for (const op of opList) {
    applySingleOp(
      deck,
      op,
      inverse,
      dirtySlideIds,
      dirtyElementIds,
      affectedPartPaths,
      createdIds,
      beforePreviews,
      afterPreviews,
      errors,
    )
  }

  const beforePreview = beforePreviews.length > 0 ? beforePreviews.join(" | ") : undefined
  const afterPreview = afterPreviews.length > 0 ? afterPreviews.join(" | ") : undefined

  if (inverse.length > 0) {
    deck.revision += 1
  }
  const afterDirty = captureDirty(deck)

  const proposal: PptxProposalRecord | undefined = mode === "review" && inverse.length > 0
    ? {
      id: createEditorId("prop"),
      batchId,
      format: "pptx",
      status: "pending",
      summary: description,
      author,
      createdAt: new Date().toISOString(),
      ...(beforePreview !== undefined ? { beforePreview } : {}),
      ...(afterPreview !== undefined ? { afterPreview } : {}),
      dirtySlideIds: [...dirtySlideIds],
      dirtyElementIds: [...dirtyElementIds],
      affectedPartPaths: [...affectedPartPaths],
    }
    : undefined

  if (options.opLog && inverse.length > 0) {
    options.opLog.record({
      batchId,
      author,
      description,
      mode,
      timestamp: new Date().toISOString(),
      ops: cloneEditableValue(opList),
      inverse,
      dirtySlideIds: [...dirtySlideIds],
      dirtyElementIds: [...dirtyElementIds],
      affectedPartPaths: [...affectedPartPaths],
      ...(beforePreview !== undefined ? { beforePreview } : {}),
      ...(afterPreview !== undefined ? { afterPreview } : {}),
      createdIds,
      beforeDirty,
      afterDirty,
      ...(proposal ? { proposal } : {}),
    })
  }

  return {
    ok: errors.length === 0,
    batchId,
    mode,
    applied: inverse.length > 0,
    revision: deck.revision,
    dirtySlideIds: [...dirtySlideIds],
    dirtyElementIds: [...dirtyElementIds],
    affectedPartPaths: [...affectedPartPaths],
    createdIds,
    ...(beforePreview !== undefined ? { beforePreview } : {}),
    ...(afterPreview !== undefined ? { afterPreview } : {}),
    ...(proposal ? { proposal } : {}),
    errors,
  }
}

import { exportOfdBytes } from "./export-ofd"
import { exportOfdAsPdf } from "./export-pdf"
import { parseOfdBytes } from "./parser"
import type {
  OfdAnnotation,
  OfdDocument,
  OfdExportOptions,
  OfdRectMm,
  OfdSaveMode,
  OfdSearchHit,
} from "./types"

interface HistorySnapshot {
  annotations: OfdAnnotation[]
  textEdits: Record<number, Record<string, string>>
  redactions: Array<{ pageIndex: number; boundaryMm: OfdRectMm; color?: string }>
  contentMutated: boolean
}

function cloneAnnotations(list: readonly OfdAnnotation[]): OfdAnnotation[] {
  return list.map((a) => ({
    ...a,
    boundaryMm: { ...a.boundaryMm },
    pointsMm: a.pointsMm?.map((p) => ({ ...p })),
    parameters: a.parameters ? { ...a.parameters } : undefined,
  }))
}

function cloneTextEdits(map: Record<number, Record<string, string>>): Record<number, Record<string, string>> {
  const out: Record<number, Record<string, string>> = {}
  for (const [k, v] of Object.entries(map)) {
    out[Number(k)] = { ...v }
  }
  return out
}

function cloneRedactions(list: Array<{ pageIndex: number; boundaryMm: OfdRectMm; color?: string }>) {
  return list.map((r) => ({ ...r, boundaryMm: { ...r.boundaryMm } }))
}

export interface OfdEditableModel {
  readonly document: OfdDocument
  readonly isSigned: boolean
  readonly canUndo: boolean
  readonly canRedo: boolean
  readonly isDirty: boolean
  addAnnotation(annot: Omit<OfdAnnotation, "id"> & { id?: string }): OfdAnnotation
  removeAnnotation(id: string): boolean
  updateAnnotation(id: string, patch: Partial<OfdAnnotation>): boolean
  redactRegion(pageIndex: number, boundaryMm: OfdRectMm, options?: { remark?: string; color?: string }): OfdAnnotation
  replaceTextObject(pageIndex: number, objectId: string, newText: string): boolean
  search(query: string): OfdSearchHit[]
  undo(): boolean
  redo(): boolean
  subscribe(listener: () => void): () => void
  exportBytes(options?: OfdExportOptions): Uint8Array
  exportPdf(): Uint8Array
  getRecommendedSaveMode(): OfdSaveMode
}

export function createOfdDocumentModel(input: Uint8Array | OfdDocument): OfdEditableModel {
  const doc = input instanceof Uint8Array ? parseOfdBytes(input) : input
  let textEdits: Record<number, Record<string, string>> = cloneTextEdits(doc.textEdits ?? {})
  let redactions: Array<{ pageIndex: number; boundaryMm: OfdRectMm; color?: string }> = cloneRedactions(doc.redactions ?? [])
  let contentMutated = Boolean(doc.contentMutated)
  let dirty = false
  let annotSeq = doc.annotations.length + 1

  const originalTexts = new Map<string, string>()
  for (const page of doc.pages) {
    for (const layer of page.layers) {
      for (const obj of layer.objects) {
        if (obj.kind === "text") {
          originalTexts.set(`${page.pageIndex}:${obj.id}`, obj.text)
        }
      }
    }
  }

  const undoStack: HistorySnapshot[] = []
  const redoStack: HistorySnapshot[] = []
  const listeners = new Set<() => void>()

  function emit(): void {
    doc.textEdits = cloneTextEdits(textEdits)
    doc.redactions = cloneRedactions(redactions)
    doc.contentMutated = contentMutated
    for (const fn of [...listeners]) fn()
  }

  function snapshot(): HistorySnapshot {
    return {
      annotations: cloneAnnotations(doc.annotations),
      textEdits: cloneTextEdits(textEdits),
      redactions: cloneRedactions(redactions),
      contentMutated,
    }
  }

  function pushUndo(): void {
    undoStack.push(snapshot())
    redoStack.length = 0
  }

  function restoreSnapshot(snap: HistorySnapshot): void {
    doc.annotations = cloneAnnotations(snap.annotations)
    textEdits = cloneTextEdits(snap.textEdits)
    redactions = cloneRedactions(snap.redactions)
    contentMutated = snap.contentMutated

    // Synchronize visible text objects with textEdits map.
    for (const page of doc.pages) {
      const pageEdits = textEdits[page.pageIndex]
      const rebuiltTexts: string[] = []
      for (const ref of page.templateRefs) {
        const tpl = doc.templates[ref.templateId]
        if (!tpl) continue
        for (const layer of tpl.layers) {
          for (const obj of layer.objects) {
            if (obj.kind === "text") {
              for (const tc of obj.textCodes) {
                const t = tc.text.trim()
                if (t) rebuiltTexts.push(t)
              }
            }
          }
        }
      }
      for (const layer of page.layers) {
        for (const obj of layer.objects) {
          if (obj.kind === "text") {
            const key = `${page.pageIndex}:${obj.id}`
            const desired = pageEdits?.[obj.id] ?? originalTexts.get(key) ?? obj.text
            obj.text = desired
            const lines = desired.split("\n")
            obj.textCodes.forEach((tc, idx) => {
              tc.text = idx < lines.length
                ? (idx === lines.length - 1 && lines.length > 1 ? lines.slice(idx).join(" ") : lines[idx])
                : ""
              const t = tc.text.trim()
              if (t) rebuiltTexts.push(t)
            })
          }
        }
      }
      page.texts = rebuiltTexts
    }

    dirty = undoStack.length > 0
    emit()
  }

  const model: OfdEditableModel = {
    get document() {
      return doc
    },
    get isSigned() {
      return doc.seals.length > 0
    },
    get canUndo() {
      return undoStack.length > 0
    },
    get canRedo() {
      return redoStack.length > 0
    },
    get isDirty() {
      return dirty
    },
    addAnnotation(annot) {
      pushUndo()
      const id = annot.id?.trim() || `AN_${annotSeq++}`
      const full: OfdAnnotation = {
        ...annot,
        id,
        boundaryMm: { ...annot.boundaryMm },
        pointsMm: annot.pointsMm?.map((p) => ({ ...p })),
        parameters: annot.parameters ? { ...annot.parameters } : undefined,
        lastModDate: annot.lastModDate ?? new Date().toISOString().slice(0, 10),
        isNew: true,
      }
      doc.annotations = [...doc.annotations, full]
      dirty = true
      emit()
      return full
    },
    removeAnnotation(id) {
      const idx = doc.annotations.findIndex((a) => a.id === id)
      if (idx < 0) return false
      pushUndo()
      doc.annotations = doc.annotations.filter((a) => a.id !== id)
      dirty = true
      emit()
      return true
    },
    updateAnnotation(id, patch) {
      const idx = doc.annotations.findIndex((a) => a.id === id)
      if (idx < 0) return false
      pushUndo()
      const current = doc.annotations[idx]
      const updated: OfdAnnotation = {
        ...current,
        ...patch,
        id: current.id,
        boundaryMm: patch.boundaryMm ? { ...patch.boundaryMm } : { ...current.boundaryMm },
      }
      doc.annotations = doc.annotations.map((a, i) => (i === idx ? updated : a))
      dirty = true
      emit()
      return true
    },
    redactRegion(pageIndex, boundaryMm, options = {}) {
      pushUndo()
      const id = `AN_REDACT_${annotSeq++}`
      const annot: OfdAnnotation = {
        id,
        type: "Redact",
        pageIndex,
        boundaryMm: { ...boundaryMm },
        remark: options.remark ?? "Redacted",
        color: options.color ?? "#000000",
        lastModDate: new Date().toISOString().slice(0, 10),
        isNew: true,
      }
      doc.annotations = [...doc.annotations, annot]
      redactions = [...redactions, { pageIndex, boundaryMm: { ...boundaryMm }, color: options.color }]
      contentMutated = true
      dirty = true
      emit()
      return annot
    },
    replaceTextObject(pageIndex, objectId, newText) {
      if (doc.seals.length > 0) {
        return false
      }
      const page = doc.pages[pageIndex]
      if (!page) return false
      let found = false
      for (const layer of page.layers) {
        for (const obj of layer.objects) {
          if (obj.kind === "text" && obj.id === objectId) {
            found = true
          }
        }
      }
      if (!found) return false
      pushUndo()
      if (!textEdits[pageIndex]) textEdits[pageIndex] = {}
      textEdits[pageIndex][objectId] = newText
      contentMutated = true
      restoreSnapshot({
        annotations: cloneAnnotations(doc.annotations),
        textEdits: cloneTextEdits(textEdits),
        redactions: cloneRedactions(redactions),
        contentMutated: true,
      })
      return true
    },
    search(query) {
      const q = query.trim().toLowerCase()
      if (!q) return []
      const hits: OfdSearchHit[] = []
      for (const page of doc.pages) {
        for (const layer of page.layers) {
          for (const obj of layer.objects) {
            if (obj.kind !== "text") continue
            const hay = obj.text
            const lower = hay.toLowerCase()
            let idx = lower.indexOf(q)
            while (idx >= 0) {
              hits.push({
                pageIndex: page.pageIndex,
                objectId: obj.id,
                matchText: hay.slice(idx, idx + query.length),
                context: hay.slice(Math.max(0, idx - 12), Math.min(hay.length, idx + query.length + 12)),
                boundaryMm: { ...obj.boundaryMm },
                startOffset: idx,
                endOffset: idx + query.length,
              })
              idx = lower.indexOf(q, idx + Math.max(1, q.length))
            }
          }
        }
      }
      return hits
    },
    undo() {
      const prev = undoStack.pop()
      if (!prev) return false
      redoStack.push(snapshot())
      restoreSnapshot(prev)
      return true
    },
    redo() {
      const next = redoStack.pop()
      if (!next) return false
      undoStack.push(snapshot())
      restoreSnapshot(next)
      return true
    },
    subscribe(listener) {
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    getRecommendedSaveMode() {
      if (doc.seals.length > 0 && !contentMutated) return "incremental"
      if (contentMutated) return "rewrite"
      return "incremental"
    },
    exportBytes(options = {}) {
      doc.textEdits = cloneTextEdits(textEdits)
      doc.redactions = cloneRedactions(redactions)
      doc.contentMutated = contentMutated
      const mode = options.mode ?? model.getRecommendedSaveMode()
      return exportOfdBytes(doc, { mode })
    },
    exportPdf() {
      doc.textEdits = cloneTextEdits(textEdits)
      doc.redactions = cloneRedactions(redactions)
      doc.contentMutated = contentMutated
      return exportOfdAsPdf(doc)
    },
  }

  return model
}

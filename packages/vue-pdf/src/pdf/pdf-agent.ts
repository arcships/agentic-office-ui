/**
 * PDF Agent tools & `OfficeEditableSession<"pdf">` implementation.
 *
 * The contract interfaces below are structurally identical to
 * `@arcships/office-interaction`'s `OfficeEditableSession` types so this
 * package compiles standalone and integrates seamlessly once the shared
 * contract lands.
 */

import {
  createOfficeTransactionId,
  validateOfficeAgentToolCall,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentToolParameterSchema,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditApplyMode,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeProposalStatus,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
  type OfficeSaveMode,
} from "@arcships/office-interaction"
import type { PdfAnnotationObject, PdfWidgetAnnoField } from "@embedpdf/models"
import {
  resolveTextRangeRects,
  type PdfAnnotationCreateInput,
  type PdfSaveOptions,
  type PdfSaveResult,
} from "./pdf-mutation-runtime"
import type {
  PdfFormFieldValue,
  PdfRenderAnnotation,
  PdfRenderDocument,
  PdfRenderRect,
  PdfRenderRuntime,
} from "./pdf-render-runtime"
import {
  savePdfBytesToLocal,
  type PdfSaveLocalOptions,
} from "./pdf-save"

export type {
  OfficeAgentErrorCode,
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentToolParameterSchema,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeDocumentRevision,
  OfficeEditApplyMode,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeProposalStatus,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
  OfficeSaveMode,
}

export const PDF_AGENT_TOOLS: readonly OfficeAgentToolDefinition[] = [
  {
    name: "read_pdf_outline",
    format: "pdf",
    description: "Read the document bookmark/outline tree.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "read_page_text",
    format: "pdf",
    description: "Extract positioned text content for a single 0-based page index.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "list_annotations",
    format: "pdf",
    description: "List annotations (excluding form widgets) on one page or across the entire document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "list_form_fields",
    format: "pdf",
    description: "List AcroForm fields (widgets) on one page or across the entire document.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index." },
      },
      additionalProperties: false,
    },
  },
  {
    name: "highlight_text_range",
    format: "pdf",
    description: "Highlight a text character range or explicit canonical rectangles on a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        charIndex: { type: "number", description: "0-based starting character index." },
        charCount: { type: "number", description: "Number of characters to highlight." },
        rects: { type: "array", description: "Optional explicit canonical rectangles {x,y,width,height}." },
        color: { type: "string", description: "Hex color such as #FFE066." },
        contents: { type: "string", description: "Optional review note attached to the highlight." },
        opacity: { type: "number", description: "Opacity between 0 and 1." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "add_review_comment",
    format: "pdf",
    description: "Place a sticky note / review comment annotation at a canonical point or rectangle on a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        x: { type: "number", description: "Canonical X coordinate." },
        y: { type: "number", description: "Canonical Y coordinate." },
        contents: { type: "string", description: "Comment text." },
        color: { type: "string", description: "Hex color such as #FCC419." },
      },
      required: ["pageIndex", "x", "y", "contents"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_free_text",
    format: "pdf",
    description: "Insert a visible FreeText annotation box onto a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        rect: { type: "object", description: "Canonical bounding box {x,y,width,height}." },
        contents: { type: "string", description: "Text to insert." },
        fontSize: { type: "number", description: "Font size in points." },
        fontColor: { type: "string", description: "Text hex color." },
        backgroundColor: { type: "string", description: "Optional background hex color." },
      },
      required: ["pageIndex", "rect", "contents"],
      additionalProperties: false,
    },
  },
  {
    name: "add_shape_annotation",
    format: "pdf",
    description: "Add a square, circle, line, or arrow shape annotation onto a page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        shape: { type: "string", description: "square | circle | line | lineArrow" },
        rect: { type: "object", description: "Canonical bounding box {x,y,width,height}." },
        start: { type: "object", description: "Line start point {x,y} for line/lineArrow." },
        end: { type: "object", description: "Line end point {x,y} for line/lineArrow." },
        strokeColor: { type: "string", description: "Stroke hex color." },
        fillColor: { type: "string", description: "Optional interior hex color." },
        strokeWidth: { type: "number", description: "Stroke width in points." },
        contents: { type: "string", description: "Optional shape note." },
      },
      required: ["pageIndex", "shape"],
      additionalProperties: false,
    },
  },
  {
    name: "fill_form_fields",
    format: "pdf",
    description: "Fill one or more AcroForm fields by field name or annotation ID.",
    parameters: {
      type: "object",
      properties: {
        fields: {
          type: "array",
          description: "Array of { fieldName?, annotationId?, pageIndex?, value } entries.",
        },
      },
      required: ["fields"],
      additionalProperties: false,
    },
  },
  {
    name: "mark_redaction",
    format: "pdf",
    description: "Mark a text range or rectangle for redaction (reversible until apply_redactions runs).",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "0-based page index." },
        rect: { type: "object", description: "Optional canonical rectangle {x,y,width,height}." },
        rects: { type: "array", description: "Optional array of canonical rectangles." },
        charIndex: { type: "number", description: "Optional starting character index." },
        charCount: { type: "number", description: "Optional character count." },
        overlayText: { type: "string", description: "Optional overlay text displayed after redaction." },
        color: { type: "string", description: "Fill color after redaction (defaults to #000000)." },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "apply_redactions",
    format: "pdf",
    description: "Permanently apply pending redaction annotations on one page or across the document.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "number", description: "Optional 0-based page index. Omit to apply on all pages." },
      },
      additionalProperties: false,
    },
  },
]

const DEFAULT_PDF_AGENT_AUTHOR = "Agent"

const ASYNC_DISPOSE_SYMBOL: symbol = (() => {
  if (typeof Symbol !== "undefined") {
    const candidate: unknown = Reflect.get(Symbol, "asyncDispose")
    if (typeof candidate === "symbol") return candidate
  }
  return Symbol.for("Symbol.asyncDispose")
})()

function createDisposedSessionError(): Error & { code: OfficeAgentErrorCode } {
  const err = new Error("PDF agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode
  }
  err.code = "SESSION_DISPOSED"
  return err
}

function createId(prefix: string): string {
  return createOfficeTransactionId(prefix)
}

export function validatePdfAgentToolCall(
  definition: OfficeAgentToolDefinition,
  call: OfficeAgentToolCall,
): { ok: true } | { ok: false; error: string } {
  const result = validateOfficeAgentToolCall(definition, call)
  if (result.ok) return { ok: true }
  return { ok: false, error: result.errors.join("; ") }
}

function isRectLike(value: unknown): value is PdfRenderRect {
  if (!value || typeof value !== "object") return false
  const r = value as Partial<PdfRenderRect>
  return (
    typeof r.x === "number" && Number.isFinite(r.x) &&
    typeof r.y === "number" && Number.isFinite(r.y) &&
    typeof r.width === "number" && Number.isFinite(r.width) &&
    typeof r.height === "number" && Number.isFinite(r.height)
  )
}

function isPointLike(value: unknown): value is { x: number; y: number } {
  if (!value || typeof value !== "object") return false
  const p = value as { x?: unknown; y?: unknown }
  return (
    typeof p.x === "number" && Number.isFinite(p.x) &&
    typeof p.y === "number" && Number.isFinite(p.y)
  )
}

export interface PdfHistoryEntry {
  label: string
  undo: () => Promise<void> | void
  redo: () => Promise<void> | void
}

export interface PdfAgentSessionHost {
  getRuntime(): PdfRenderRuntime | undefined
  getDocument(): PdfRenderDocument | undefined
  onPageMutated?(pageIndex: number): void | Promise<void>
  fileName?: () => string | undefined
  author?: () => string | undefined
  sourceFormat?: () => string | undefined
  isConvertedFromLegacy?: () => boolean
}

export interface PdfAgentSessionOptions {
  defaultAuthor?: string
  defaultMode?: OfficeEditApplyMode
  fileName?: string
  sourceFormat?: string
  isConvertedFromLegacy?: boolean
  maxHistory?: number
}

export interface PdfEditableSession extends OfficeEditableSession<"pdf"> {
  recordMutation(entry: PdfHistoryEntry): void
  waitForIdle(): Promise<void>
  getProposals(): readonly OfficeEditProposal[]
  getLastSaveResult(): PdfSaveResult | undefined
  saveDocument(options?: PdfSaveOptions): Promise<PdfSaveResult>
  getDocumentRevision(): OfficeDocumentRevision
  dispose(): void
}

/**
 * Create an `OfficeEditableSession<"pdf">` backed by a `PdfRenderRuntime` and
 * an open `PdfRenderDocument`. Supports live `review` proposals (visible
 * PDFium annotations/values reverted cleanly on `rejectProposal` and committed
 * on `acceptProposal`), shared Undo/Redo across human and Agent edits, and
 * binary `toBytes()` / `saveToLocal()` export.
 */
export function createPdfAgentSession(
  host: PdfAgentSessionHost,
  options: PdfAgentSessionOptions = {},
): PdfEditableSession {
  const listeners = new Set<(state: OfficeEditableSessionState) => void>()
  const proposals = new Map<string, OfficeEditProposal>()
  const proposalCommitters = new Map<string, () => Promise<void>>()
  const proposalReverters = new Map<string, () => Promise<void>>()
  const proposalHistoryEntries = new Map<string, PdfHistoryEntry>()
  const undoStack: PdfHistoryEntry[] = []
  const redoStack: PdfHistoryEntry[] = []
  const maxHistory = Math.max(10, options.maxHistory ?? 100)
  const pendingAsync = new Set<Promise<unknown>>()
  let activeMutation: Promise<void> | null = null
  let transactionQueue: Promise<unknown> = Promise.resolve()
  let revisionCounter = 1
  let dirty = false
  let lastSaveResult: PdfSaveResult | undefined
  let disposed = false

  const getDocumentRevision = (): OfficeDocumentRevision => ({
    format: "pdf",
    documentId: host.getDocument()?.id ?? host.fileName?.() ?? options.fileName ?? "pdf-document",
    revision: String(revisionCounter),
  })

  const bumpRevision = (): void => {
    revisionCounter += 1
  }

  const emit = (): void => {
    if (disposed) return
    const snapshot = getState()
    for (const listener of listeners) {
      try {
        listener(snapshot)
      } catch {
        // One listener throwing must not break session state updates.
      }
    }
  }

  const enqueueMutation = (work: () => Promise<void> | void): Promise<void> => {
    const startSyncOrAsync = (): Promise<void> | null => {
      try {
        const result = work()
        if (result && typeof (result as Promise<void>).then === "function") {
          return (result as Promise<void>).catch(() => undefined)
        }
        return null
      } catch {
        return null
      }
    }
    if (!activeMutation) {
      const pending = startSyncOrAsync()
      if (!pending) return Promise.resolve()
      const tracked = pending.finally(() => {
        pendingAsync.delete(tracked)
        if (activeMutation === tracked) activeMutation = null
      })
      activeMutation = tracked
      pendingAsync.add(tracked)
      return tracked
    }
    const chained = activeMutation.then(() => startSyncOrAsync() ?? undefined)
    const tracked = chained.finally(() => {
      pendingAsync.delete(tracked)
      if (activeMutation === tracked) activeMutation = null
    })
    activeMutation = tracked
    pendingAsync.add(tracked)
    return tracked
  }

  const notifyPage = async (pageIndex: number): Promise<void> => {
    if (host.onPageMutated) await host.onPageMutated(pageIndex)
  }

  const requireContext = (): { runtime: PdfRenderRuntime; document: PdfRenderDocument } => {
    const runtime = host.getRuntime()
    const document = host.getDocument()
    if (!runtime || !document) {
      throw new Error("No PDF document is currently loaded.")
    }
    return { runtime, document }
  }

  const pushHistory = (entry: PdfHistoryEntry): void => {
    if (disposed) return
    undoStack.push(entry)
    if (undoStack.length > maxHistory) undoStack.shift()
    redoStack.length = 0
    dirty = true
    bumpRevision()
    emit()
  }

  const resolveSourceFormat = (): string =>
    host.sourceFormat?.() ?? options.sourceFormat ?? "pdf"
  const resolveConvertedFromLegacy = (): boolean =>
    host.isConvertedFromLegacy?.() ?? options.isConvertedFromLegacy ?? false

  const getState = (): OfficeEditableSessionState => {
    const pendingProposals = [...proposals.values()].filter((p) => p.status === "pending")
    return {
      format: "pdf",
      isDirty: dirty,
      canUndo: undoStack.length > 0,
      canRedo: redoStack.length > 0,
      pendingProposals,
      sourceFormat: resolveSourceFormat(),
      defaultExportFormat: "pdf",
      isConvertedFromLegacy: resolveConvertedFromLegacy(),
    }
  }

  const subscribe = (listener: (state: OfficeEditableSessionState) => void): (() => void) => {
    listeners.add(listener)
    return () => { listeners.delete(listener) }
  }

  const recordProposal = (
    batchId: string,
    author: string,
    summary: string,
    metadata: Record<string, unknown>,
    hooks: {
      commit?: () => Promise<void>
      revert?: () => Promise<void>
      historyEntry?: PdfHistoryEntry
    },
    preview?: { beforePreview?: string; afterPreview?: string },
  ): OfficeEditProposal => {
    const id = createId("pdf-prop")
    const proposal: OfficeEditProposal = {
      id,
      batchId,
      format: "pdf",
      status: "pending",
      summary,
      author,
      createdAt: new Date().toISOString(),
      ...(preview?.beforePreview !== undefined ? { beforePreview: preview.beforePreview } : {}),
      ...(preview?.afterPreview !== undefined ? { afterPreview: preview.afterPreview } : {}),
      metadata,
    }
    proposals.set(id, proposal)
    if (hooks.commit) proposalCommitters.set(id, hooks.commit)
    if (hooks.revert) proposalReverters.set(id, hooks.revert)
    if (hooks.historyEntry) proposalHistoryEntries.set(id, hooks.historyEntry)
    return proposal
  }

  const resolveMarkupRects = async (
    runtime: PdfRenderRuntime,
    document: PdfRenderDocument,
    pageIndex: number,
    args: Readonly<Record<string, unknown>>,
  ): Promise<PdfRenderRect[]> => {
    if (Array.isArray(args.rects)) {
      const explicit = args.rects.filter(isRectLike)
      if (explicit.length) return explicit
    }
    if (isRectLike(args.rect)) return [args.rect]
    if (typeof args.charIndex === "number" && typeof args.charCount === "number" && args.charCount > 0) {
      const geometry = await runtime.getPageTextGeometry(document, pageIndex)
      const resolved = resolveTextRangeRects(geometry, args.charIndex, args.charCount)
      if (resolved.length) return resolved
    }
    throw new Error("Provide either explicit rects/rect or a valid charIndex + charCount range.")
  }

  const applyCreatedAnnotation = async (
    runtime: PdfRenderRuntime,
    document: PdfRenderDocument,
    pageIndex: number,
    input: PdfAnnotationCreateInput,
    author: string,
    mode: OfficeEditApplyMode,
    batchId: string,
    summary: string,
  ): Promise<{ annotation: PdfRenderAnnotation; proposal?: OfficeEditProposal }> => {
    if (typeof runtime.createAnnotation !== "function") {
      throw new Error("Current PDF runtime does not support creating annotations.")
    }
    const created = await runtime.createAnnotation(document, pageIndex, input, { author })
    let currentId = created.id
    let savedRaw: PdfAnnotationObject | undefined =
      typeof runtime.getRawAnnotation === "function"
        ? await runtime.getRawAnnotation(document, pageIndex, currentId)
        : undefined
    await notifyPage(pageIndex)

    const removeCurrent = async (): Promise<void> => {
      if (typeof runtime.removeAnnotation !== "function") return
      if (!savedRaw && typeof runtime.getRawAnnotation === "function") {
        savedRaw = await runtime.getRawAnnotation(document, pageIndex, currentId)
      }
      await runtime.removeAnnotation(document, pageIndex, currentId)
      await notifyPage(pageIndex)
    }

    const restoreCurrent = async (): Promise<void> => {
      if (savedRaw && typeof runtime.restoreRawAnnotation === "function") {
        const restored = await runtime.restoreRawAnnotation(document, pageIndex, savedRaw)
        currentId = restored.id
      } else if (typeof runtime.createAnnotation === "function") {
        const recreated = await runtime.createAnnotation(document, pageIndex, { ...input, id: currentId }, { author })
        currentId = recreated.id
      }
      await notifyPage(pageIndex)
    }

    const historyEntry: PdfHistoryEntry = {
      label: summary,
      undo: removeCurrent,
      redo: restoreCurrent,
    }

    if (mode === "review") {
      dirty = true
      const proposal = recordProposal(
        batchId,
        author,
        summary,
        { pageIndex, annotationId: currentId, kind: input.kind },
        {
          revert: removeCurrent,
          historyEntry,
        },
        {
          afterPreview: input.contents ?? `${input.kind} on page ${pageIndex + 1}`,
        },
      )
      return { annotation: created, proposal }
    }
    pushHistory(historyEntry)
    return { annotation: created }
  }

  const executeCall = async (
    call: OfficeAgentToolCall,
    batchId: string,
    mode: OfficeEditApplyMode,
    author: string,
  ): Promise<{ result: OfficeAgentToolCallResult; proposal?: OfficeEditProposal }> => {
    const def = PDF_AGENT_TOOLS.find((tool) => tool.name === call.tool)
    if (!def) {
      return { result: { tool: call.tool, ok: false, error: `Unknown PDF agent tool "${call.tool}".` } }
    }
    const validation = validatePdfAgentToolCall(def, call)
    if (!validation.ok) {
      return { result: { tool: call.tool, ok: false, error: validation.error } }
    }

    const { runtime, document } = requireContext()
    const args = call.args

    switch (call.tool) {
      case "read_pdf_outline": {
        const outline = typeof runtime.getOutline === "function"
          ? await runtime.getOutline(document)
          : []
        return { result: { tool: call.tool, ok: true, data: outline } }
      }
      case "read_page_text": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        if (pageIndex < 0 || pageIndex >= document.pageCount) {
          return { result: { tool: call.tool, ok: false, error: `Page index ${pageIndex} is out of bounds.` } }
        }
        const layer = typeof runtime.getPageTextLayer === "function"
          ? await runtime.getPageTextLayer(document, pageIndex)
          : undefined
        const text = layer ? layer.glyphs.map((g) => g.text).join("") : ""
        return { result: { tool: call.tool, ok: true, data: { pageIndex, text, glyphCount: layer?.glyphs.length ?? 0 } } }
      }
      case "list_annotations": {
        if (typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: true, data: [] } }
        }
        const pages = typeof args.pageIndex === "number"
          ? [Math.trunc(args.pageIndex)]
          : Array.from({ length: document.pageCount }, (_, i) => i)
        const items: PdfRenderAnnotation[] = []
        for (const p of pages) {
          if (p < 0 || p >= document.pageCount) continue
          const annots = await runtime.getPageAnnotations(document, p)
          items.push(...annots.filter((a) => a.kind !== "widget"))
        }
        return { result: { tool: call.tool, ok: true, data: items } }
      }
      case "list_form_fields": {
        if (typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: true, data: [] } }
        }
        const pages = typeof args.pageIndex === "number"
          ? [Math.trunc(args.pageIndex)]
          : Array.from({ length: document.pageCount }, (_, i) => i)
        const fields: PdfRenderAnnotation[] = []
        for (const p of pages) {
          if (p < 0 || p >= document.pageCount) continue
          const annots = await runtime.getPageAnnotations(document, p)
          fields.push(...annots.filter((a) => a.kind === "widget"))
        }
        return { result: { tool: call.tool, ok: true, data: fields } }
      }
      case "highlight_text_range": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const rects = await resolveMarkupRects(runtime, document, pageIndex, args)
        const bounds = rects[0]
        const input: PdfAnnotationCreateInput = {
          kind: "highlight",
          rect: bounds,
          segmentRects: rects,
          color: typeof args.color === "string" ? args.color : "#FFE066",
          opacity: typeof args.opacity === "number" ? args.opacity : 0.35,
          ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Highlight on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "add_review_comment": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const x = args.x as number
        const y = args.y as number
        const contents = args.contents as string
        const input: PdfAnnotationCreateInput = {
          kind: "text",
          rect: { x, y, width: 24, height: 24 },
          contents,
          color: typeof args.color === "string" ? args.color : "#FCC419",
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Comment on page ${pageIndex + 1}: ${contents.slice(0, 48)}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "insert_free_text": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        if (!isRectLike(args.rect)) {
          return { result: { tool: call.tool, ok: false, error: "Invalid rect for insert_free_text." } }
        }
        const contents = args.contents as string
        const input: PdfAnnotationCreateInput = {
          kind: "freeText",
          rect: args.rect,
          contents,
          ...(typeof args.fontSize === "number" ? { fontSize: args.fontSize } : {}),
          ...(typeof args.fontColor === "string" ? { fontColor: args.fontColor } : {}),
          ...(typeof args.backgroundColor === "string" ? { backgroundColor: args.backgroundColor } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Insert text on page ${pageIndex + 1}: ${contents.slice(0, 40)}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "add_shape_annotation": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const shape = args.shape as string
        let input: PdfAnnotationCreateInput
        if (shape === "line" || shape === "lineArrow") {
          if (!isPointLike(args.start) || !isPointLike(args.end)) {
            return { result: { tool: call.tool, ok: false, error: `Shape "${shape}" requires start and end points.` } }
          }
          input = {
            kind: shape,
            rect: {
              x: Math.min(args.start.x, args.end.x),
              y: Math.min(args.start.y, args.end.y),
              width: Math.max(2, Math.abs(args.end.x - args.start.x)),
              height: Math.max(2, Math.abs(args.end.y - args.start.y)),
            },
            start: args.start,
            end: args.end,
            ...(typeof args.strokeColor === "string" ? { strokeColor: args.strokeColor } : {}),
            ...(typeof args.strokeWidth === "number" ? { strokeWidth: args.strokeWidth } : {}),
            ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          }
        } else if (shape === "square" || shape === "circle") {
          if (!isRectLike(args.rect)) {
            return { result: { tool: call.tool, ok: false, error: `Shape "${shape}" requires a valid rect.` } }
          }
          input = {
            kind: shape,
            rect: args.rect,
            ...(typeof args.strokeColor === "string" ? { strokeColor: args.strokeColor } : {}),
            ...(typeof args.fillColor === "string" ? { fillColor: args.fillColor } : {}),
            ...(typeof args.strokeWidth === "number" ? { strokeWidth: args.strokeWidth } : {}),
            ...(typeof args.contents === "string" ? { contents: args.contents } : {}),
          }
        } else {
          return { result: { tool: call.tool, ok: false, error: `Unsupported shape "${shape}".` } }
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Add ${shape} on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "fill_form_fields": {
        if (typeof runtime.setFormFieldValue !== "function" || typeof runtime.getPageAnnotations !== "function") {
          return { result: { tool: call.tool, ok: false, error: "Current PDF runtime does not support form writes." } }
        }
        const entries = args.fields as Array<{
          fieldName?: string
          annotationId?: string
          pageIndex?: number
          value: PdfFormFieldValue
        }>
        const updated: PdfRenderAnnotation[] = []
        const rollbacks: Array<() => Promise<void>> = []
        const reapplies: Array<() => Promise<void>> = []
        const previews: string[] = []
        const beforePreviews: string[] = []
        for (const entry of entries) {
          if (!entry || typeof entry !== "object") continue
          const searchPages = typeof entry.pageIndex === "number"
            ? [Math.trunc(entry.pageIndex)]
            : Array.from({ length: document.pageCount }, (_, i) => i)
          let target: PdfRenderAnnotation | undefined
          for (const p of searchPages) {
            const annots = await runtime.getPageAnnotations(document, p)
            target = annots.find((a) =>
              a.kind === "widget" &&
              (entry.annotationId ? a.id === entry.annotationId : a.fieldName === entry.fieldName),
            )
            if (target) break
          }
          if (!target) {
            return {
              result: {
                tool: call.tool,
                ok: false,
                error: `Form field "${entry.fieldName ?? entry.annotationId ?? ""}" was not found.`,
              },
            }
          }
          const pageIndex = target.pageIndex
          const annotId = target.id
          const prevValue: PdfFormFieldValue = target.fieldType === "checkbox"
            ? target.fieldValue === "Yes" || target.fieldValue === "true" || target.fieldValue === "On"
            : (target.fieldValue ?? "")
          const prevRaw = typeof runtime.getRawAnnotation === "function"
            ? await runtime.getRawAnnotation(document, pageIndex, annotId)
            : undefined
          const prevField = prevRaw && "field" in prevRaw ? (prevRaw.field as PdfWidgetAnnoField) : undefined
          const next = await runtime.setFormFieldValue(document, pageIndex, annotId, entry.value)
          await notifyPage(pageIndex)
          updated.push(next)
          beforePreviews.push(`${target.fieldName ?? annotId}=${String(prevValue)}`)
          previews.push(`${target.fieldName ?? annotId}=${String(entry.value)}`)

          rollbacks.push(async () => {
            if (prevField && typeof runtime.setFormFieldState === "function") {
              await runtime.setFormFieldState(document, pageIndex, annotId, prevField)
            } else if (typeof runtime.setFormFieldValue === "function") {
              await runtime.setFormFieldValue(document, pageIndex, annotId, prevValue)
            }
            await notifyPage(pageIndex)
          })
          reapplies.push(async () => {
            if (typeof runtime.setFormFieldValue === "function") {
              await runtime.setFormFieldValue(document, pageIndex, annotId, entry.value)
            }
            await notifyPage(pageIndex)
          })
        }

        const revertAll = async (): Promise<void> => {
          for (const fn of [...rollbacks].reverse()) await fn()
        }
        const reapplyAll = async (): Promise<void> => {
          for (const fn of reapplies) await fn()
        }
        const historyEntry: PdfHistoryEntry = {
          label: `Fill ${updated.length} form field(s)`,
          undo: revertAll,
          redo: reapplyAll,
        }
        if (mode === "review") {
          dirty = true
          const proposal = recordProposal(
            batchId,
            author,
            `Fill ${updated.length} form field(s): ${previews.join(", ")}`,
            { count: updated.length },
            { revert: revertAll, historyEntry },
            { beforePreview: beforePreviews.join(", "), afterPreview: previews.join(", ") },
          )
          return {
            result: { tool: call.tool, ok: true, data: updated, proposalId: proposal.id },
            proposal,
          }
        }
        pushHistory(historyEntry)
        return { result: { tool: call.tool, ok: true, data: updated } }
      }
      case "mark_redaction": {
        const pageIndex = Math.trunc(args.pageIndex as number)
        const rects = await resolveMarkupRects(runtime, document, pageIndex, args)
        const input: PdfAnnotationCreateInput = {
          kind: "redact",
          rect: rects[0],
          segmentRects: rects,
          color: typeof args.color === "string" ? args.color : "#000000",
          ...(typeof args.overlayText === "string" ? { overlayText: args.overlayText } : {}),
          ...(mode === "review" ? { subject: `[proposal:${batchId}]` } : {}),
        }
        const { annotation, proposal } = await applyCreatedAnnotation(
          runtime,
          document,
          pageIndex,
          input,
          author,
          mode,
          batchId,
          `Mark redaction on page ${pageIndex + 1}`,
        )
        return {
          result: { tool: call.tool, ok: true, data: annotation, ...(proposal ? { proposalId: proposal.id } : {}) },
          ...(proposal ? { proposal } : {}),
        }
      }
      case "apply_redactions": {
        if (typeof runtime.applyRedactions !== "function") {
          return { result: { tool: call.tool, ok: false, error: "Current PDF runtime does not support applying redactions." } }
        }
        const pageIndex = typeof args.pageIndex === "number" ? Math.trunc(args.pageIndex) : undefined
        if (mode === "review") {
          // Never permanently destroy content before explicit acceptance!
          const proposal = recordProposal(
            batchId,
            author,
            pageIndex !== undefined
              ? `Apply redactions on page ${pageIndex + 1}`
              : "Apply all pending redactions",
            { pageIndex, destructive: true },
            {
              commit: async () => {
                const res = await runtime.applyRedactions!(document, pageIndex)
                for (const p of res.appliedPages) await notifyPage(p)
                dirty = true
                emit()
              },
            },
            { afterPreview: "Permanently remove redacted content" },
          )
          return {
            result: { tool: call.tool, ok: true, data: { deferred: true, pageIndex }, proposalId: proposal.id },
            proposal,
          }
        }
        const applied = await runtime.applyRedactions(document, pageIndex)
        for (const p of applied.appliedPages) await notifyPage(p)
        if (applied.appliedPages.length > 0) dirty = true
        emit()
        return { result: { tool: call.tool, ok: true, data: applied } }
      }
      default:
        return { result: { tool: call.tool, ok: false, error: `Unhandled tool "${call.tool}".` } }
    }
  }

  const runAgentTransaction = async (
    txn: OfficeAgentTransactionInput,
    txOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> => {
    const batchId = txn.id?.trim() || createId("pdf-batch")
    const mode = txOptions.mode ?? options.defaultMode ?? "review"
    const author = txOptions.author ?? host.author?.() ?? options.defaultAuthor ?? DEFAULT_PDF_AGENT_AUTHOR

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: getDocumentRevision(),
        errorCode: "SESSION_DISPOSED",
      }
    }

    const currentRevision = getDocumentRevision()
    if (txn.expectedRevision !== undefined && txn.expectedRevision !== currentRevision.revision) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        documentRevision: currentRevision,
        errorCode: "REVISION_CONFLICT",
      }
    }

    const results: OfficeAgentToolCallResult[] = []
    const createdProposals: OfficeEditProposal[] = []
    let applied = false

    for (const call of txn.calls) {
      try {
        const { result, proposal } = await executeCall(call, batchId, mode, author)
        results.push(result)
        if (proposal) createdProposals.push(proposal)
        const def = PDF_AGENT_TOOLS.find((t) => t.name === call.tool)
        if (result.ok && def && !def.readOnly) applied = true
      } catch (error) {
        results.push({
          tool: call.tool,
          ok: false,
          error: error instanceof Error ? error.message : String(error),
          errorCode: "TOOL_FAILED",
        })
      }
    }

    if (applied || createdProposals.length > 0) {
      bumpRevision()
    }
    emit()
    return {
      batchId,
      applied,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
    }
  }

  const applyAgentTransaction = (
    txn: OfficeAgentTransactionInput,
    txOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> => {
    const task = transactionQueue.then(
      () => runAgentTransaction(txn, txOptions),
      () => runAgentTransaction(txn, txOptions),
    )
    transactionQueue = task.then(
      () => undefined,
      () => undefined,
    )
    return task
  }

  const acceptProposal = (proposalId: string): boolean => {
    if (disposed) return false
    const proposal = proposals.get(proposalId)
    if (!proposal || proposal.status !== "pending") return false
    proposals.set(proposalId, { ...proposal, status: "accepted" })
    const committer = proposalCommitters.get(proposalId)
    const historyEntry = proposalHistoryEntries.get(proposalId)
    proposalCommitters.delete(proposalId)
    proposalReverters.delete(proposalId)
    proposalHistoryEntries.delete(proposalId)
    if (committer) {
      void enqueueMutation(committer)
    }
    if (historyEntry) {
      pushHistory(historyEntry)
    } else {
      dirty = true
      bumpRevision()
      emit()
    }
    return true
  }

  const rejectProposal = (proposalId: string): boolean => {
    if (disposed) return false
    const proposal = proposals.get(proposalId)
    if (!proposal || proposal.status !== "pending") return false
    proposals.set(proposalId, { ...proposal, status: "rejected" })
    const reverter = proposalReverters.get(proposalId)
    proposalCommitters.delete(proposalId)
    proposalReverters.delete(proposalId)
    proposalHistoryEntries.delete(proposalId)
    if (reverter) {
      void enqueueMutation(reverter)
    }
    bumpRevision()
    emit()
    return true
  }

  const acceptAllProposals = (batchId?: string): number => {
    if (disposed) return 0
    let count = 0
    for (const [id, proposal] of proposals.entries()) {
      if (proposal.status !== "pending") continue
      if (batchId && proposal.batchId !== batchId) continue
      if (acceptProposal(id)) count++
    }
    return count
  }

  const rejectAllProposals = (batchId?: string): number => {
    if (disposed) return 0
    const matchingIds: string[] = []
    for (const [id, proposal] of proposals.entries()) {
      if (proposal.status !== "pending") continue
      if (batchId && proposal.batchId !== batchId) continue
      matchingIds.push(id)
    }
    let count = 0
    for (let i = matchingIds.length - 1; i >= 0; i -= 1) {
      if (rejectProposal(matchingIds[i]!)) count++
    }
    return count
  }

  const undo = (): boolean => {
    if (disposed) return false
    const entry = undoStack.pop()
    if (!entry) return false
    redoStack.push(entry)
    void enqueueMutation(() => entry.undo())
    dirty = undoStack.length > 0 || dirty
    bumpRevision()
    emit()
    return true
  }

  const redo = (): boolean => {
    if (disposed) return false
    const entry = redoStack.pop()
    if (!entry) return false
    undoStack.push(entry)
    void enqueueMutation(() => entry.redo())
    dirty = true
    bumpRevision()
    emit()
    return true
  }

  const saveDocument = async (saveOptions: PdfSaveOptions = {}): Promise<PdfSaveResult> => {
    if (disposed) throw createDisposedSessionError()
    await waitForIdle()
    if (disposed) throw createDisposedSessionError()
    const { runtime, document } = requireContext()
    if (typeof runtime.saveDocument === "function") {
      const result = await runtime.saveDocument(document, saveOptions)
      lastSaveResult = result
      return result
    }
    if (typeof runtime.saveAsCopy === "function") {
      const bytes = await runtime.saveAsCopy(document, saveOptions)
      const result: PdfSaveResult = {
        bytes,
        strategy: saveOptions.mode === "rewrite" ? "pdfium-rewrite" : "pdfium-save-as-copy",
        byteLength: bytes.byteLength,
        signed: false,
      }
      lastSaveResult = result
      return result
    }
    throw new Error("Current PDF runtime does not support exporting document bytes.")
  }

  const toBytes = async (exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> => {
    const result = await saveDocument({
      mode: exportOptions.mode,
      signal: exportOptions.signal,
    })
    return result.bytes
  }

  const saveToLocal = async (localOptions: PdfSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> => {
    const bytes = await toBytes({ mode: localOptions.mode, signal: localOptions.signal })
    return savePdfBytesToLocal(bytes, {
      ...localOptions,
      fileName: localOptions.fileName ?? host.fileName?.() ?? options.fileName ?? "document.pdf",
    })
  }

  const waitForIdle = async (): Promise<void> => {
    while (pendingAsync.size > 0) {
      await Promise.allSettled([...pendingAsync])
    }
  }

  const dispose = (): void => {
    if (disposed) return
    disposed = true
    listeners.clear()
    proposalCommitters.clear()
    proposalReverters.clear()
    proposalHistoryEntries.clear()
  }

  const session: PdfEditableSession = {
    format: "pdf",
    getState,
    subscribe,
    getAgentTools: () => PDF_AGENT_TOOLS,
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo,
    redo,
    toBytes,
    saveToLocal,
    recordMutation: pushHistory,
    waitForIdle,
    getProposals: () => [...proposals.values()],
    getLastSaveResult: () => lastSaveResult,
    saveDocument,
    getDocumentRevision,
    dispose,
  }

  Object.defineProperty(session, ASYNC_DISPOSE_SYMBOL, {
    value: () => Promise.resolve(dispose()),
    configurable: true,
    enumerable: false,
    writable: true,
  })

  return session
}

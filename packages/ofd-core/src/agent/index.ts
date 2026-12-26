import {
  createOfficeProposalStore,
  createOfficeTransactionId,
  saveBytesToLocal,
  validateOfficeAgentToolCall,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCall,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeExportBytesOptions,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { createOfdDocumentModel, type OfdEditableModel } from "../model"
import type {
  OfdAnnotation,
  OfdDocument,
  OfdRectMm,
  OfdSaveMode,
} from "../types"

export type {
  OfficeAgentErrorCode,
  OfficeAgentToolCall,
  OfficeAgentToolCallResult,
  OfficeAgentToolDefinition,
  OfficeAgentTransactionInput,
  OfficeAgentTransactionResult,
  OfficeDocumentRevision,
  OfficeEditableSession,
  OfficeEditableSessionState,
  OfficeEditApplyMode,
  OfficeEditProposal,
  OfficeExportBytesOptions,
  OfficeSaveLocalOptions,
  OfficeSaveLocalResult,
}

export type OfdAgentSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | { bytes: Uint8Array | ArrayBuffer; fileName?: string }
  | OfdDocument
  | OfdEditableModel

export interface OfdAgentSessionOptions {
  documentId?: string
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  onModelChange?: () => void
}

export interface OfdEditableSession extends OfficeEditableSession<"ofd"> {
  readonly model: OfdEditableModel
  readonly isSigned: boolean
  exportOfdAsPdf(): Uint8Array
  getDocumentRevision(): OfficeDocumentRevision
  dispose(): void
}

const ASYNC_DISPOSE_SYMBOL: symbol = (() => {
  if (typeof Symbol !== "undefined") {
    const candidate: unknown = Reflect.get(Symbol, "asyncDispose")
    if (typeof candidate === "symbol") return candidate
  }
  return Symbol.for("Symbol.asyncDispose")
})()

const READ_ONLY_TOOLS: readonly string[] = [
  "read_ofd_outline_and_tags",
  "read_ofd_page_text",
]

const BASE_TOOLS: readonly OfficeAgentToolDefinition[] = [
  {
    name: "read_ofd_outline_and_tags",
    format: "ofd",
    description: "Read document outlines, custom XML tags (e.g. e-invoice fields), attachments, and electronic seals metadata.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {},
      additionalProperties: false,
    },
  },
  {
    name: "read_ofd_page_text",
    format: "ofd",
    description: "Read extracted text lines and TextObject IDs/boundaries from an OFD page.",
    readOnly: true,
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
      },
      required: ["pageIndex"],
      additionalProperties: false,
    },
  },
  {
    name: "highlight_ofd_region",
    format: "ofd",
    description: "Add a non-destructive Highlight annotation over a millimeter region without modifying signed pages.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 0.1 },
        height: { type: "number", minimum: 0.1 },
        color: { type: "string" },
        remark: { type: "string" },
      },
      required: ["pageIndex", "x", "y", "width", "height"],
      additionalProperties: false,
    },
  },
  {
    name: "add_ofd_comment",
    format: "ofd",
    description: "Add a Comment annotation note on an OFD page without modifying signed pages.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number" },
        height: { type: "number" },
        remark: { type: "string", minLength: 1 },
        creator: { type: "string" },
      },
      required: ["pageIndex", "x", "y", "remark"],
      additionalProperties: false,
    },
  },
  {
    name: "insert_ofd_freetext",
    format: "ofd",
    description: "Insert a FreeText annotation box on an OFD page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 1 },
        height: { type: "number", minimum: 1 },
        text: { type: "string", minLength: 1 },
        color: { type: "string" },
      },
      required: ["pageIndex", "x", "y", "text"],
      additionalProperties: false,
    },
  },
  {
    name: "place_ofd_stamp",
    format: "ofd",
    description: "Place a raster stamp annotation image (data URL) on an OFD page.",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 1 },
        height: { type: "number", minimum: 1 },
        dataUrl: { type: "string", minLength: 1 },
        remark: { type: "string" },
      },
      required: ["pageIndex", "x", "y", "width", "height", "dataUrl"],
      additionalProperties: false,
    },
  },
  {
    name: "redact_ofd_region",
    format: "ofd",
    description: "Mark a region for opaque black redaction (stripped physically during rewrite export).",
    parameters: {
      type: "object",
      properties: {
        pageIndex: { type: "integer", minimum: 0 },
        x: { type: "number" },
        y: { type: "number" },
        width: { type: "number", minimum: 0.5 },
        height: { type: "number", minimum: 0.5 },
        remark: { type: "string" },
      },
      required: ["pageIndex", "x", "y", "width", "height"],
      additionalProperties: false,
    },
  },
]

const REPLACE_TEXT_TOOL: OfficeAgentToolDefinition = {
  name: "replace_ofd_text_object",
  format: "ofd",
  description: "Replace text inside a TextObject by ID. Only available when the document has NO electronic seals (signs.length === 0).",
  parameters: {
    type: "object",
    properties: {
      pageIndex: { type: "integer", minimum: 0 },
      objectId: { type: "string", minLength: 1 },
      newText: { type: "string" },
    },
    required: ["pageIndex", "objectId", "newText"],
    additionalProperties: false,
  },
}

interface PendingMutationAction {
  apply: () => OfdAnnotation | boolean
  summary: string
  beforePreview?: string
  afterPreview?: string
  createdAnnotId?: string
}

function asRectMm(args: Readonly<Record<string, unknown>>, defaultW = 40, defaultH = 14): OfdRectMm {
  return {
    x: Number(args.x ?? 0),
    y: Number(args.y ?? 0),
    width: Number(args.width ?? defaultW),
    height: Number(args.height ?? defaultH),
  }
}

function isOfdEditableModel(value: unknown): value is OfdEditableModel {
  return Boolean(value && typeof value === "object" && "exportBytes" in value && "addAnnotation" in value)
}

function isBytesSourceObject(
  value: unknown,
): value is { bytes: Uint8Array | ArrayBuffer; fileName?: string } {
  return Boolean(
    value &&
    typeof value === "object" &&
    "bytes" in value &&
    ((value as { bytes?: unknown }).bytes instanceof Uint8Array ||
      (value as { bytes?: unknown }).bytes instanceof ArrayBuffer),
  )
}

function isBlobLike(value: unknown): value is Blob {
  return typeof Blob !== "undefined" && value instanceof Blob
}

function toUint8Array(data: Uint8Array | ArrayBuffer): Uint8Array {
  return data instanceof Uint8Array ? data : new Uint8Array(data)
}

function createDisposedError(): Error & { code: OfficeAgentErrorCode } {
  const err = new Error("OFD agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode
  }
  err.code = "SESSION_DISPOSED"
  return err
}

function stripOfdExtension(fileName: string | undefined): string | undefined {
  const trimmed = fileName?.trim()
  if (!trimmed) return undefined
  return trimmed.replace(/\.ofd$/i, "") || trimmed
}

/**
 * Create a synchronous headless OFD agent session from bytes, a parsed
 * `OfdDocument`, or an existing `OfdEditableModel`.
 */
export function createOfdAgentSession(
  input: Uint8Array | ArrayBuffer | { bytes: Uint8Array | ArrayBuffer; fileName?: string } | OfdDocument | OfdEditableModel,
  options: OfdAgentSessionOptions = {},
): OfdEditableSession {
  let derivedDocId: string | undefined
  let model: OfdEditableModel

  if (isOfdEditableModel(input)) {
    model = input
  } else if (input instanceof Uint8Array || input instanceof ArrayBuffer) {
    model = createOfdDocumentModel(toUint8Array(input))
  } else if (isBytesSourceObject(input)) {
    derivedDocId = stripOfdExtension(input.fileName)
    model = createOfdDocumentModel(toUint8Array(input.bytes))
  } else {
    model = createOfdDocumentModel(input)
  }

  const documentId =
    options.documentId ?? derivedDocId ?? model.document.docInfo.docId ?? "ofd-document"
  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review"
  const defaultAuthor = options.defaultAuthor ?? "Agent"
  const proposalStore = createOfficeProposalStore()
  const pendingActions = new Map<string, PendingMutationAction>()
  const listeners = new Set<(state: OfficeEditableSessionState) => void>()
  let revisionCounter = 1
  let disposed = false
  let transactionQueue: Promise<unknown> = Promise.resolve()

  function buildState(): OfficeEditableSessionState {
    return {
      format: "ofd",
      sourceFormat: "ofd",
      defaultExportFormat: "ofd",
      isConvertedFromLegacy: false,
      isDirty: model.isDirty,
      canUndo: model.canUndo,
      canRedo: model.canRedo,
      pendingProposals: proposalStore.getPending(),
    }
  }

  function emit(): void {
    if (disposed) return
    revisionCounter += 1
    options.onModelChange?.()
    const snapshot = buildState()
    for (const listener of [...listeners]) {
      listener(snapshot)
    }
  }

  const unsubModel = model.subscribe(() => {
    emit()
  })

  function getAgentTools(): readonly OfficeAgentToolDefinition[] {
    if (model.document.signs.length === 0) {
      return [...BASE_TOOLS, REPLACE_TEXT_TOOL]
    }
    return [...BASE_TOOLS]
  }

  function getToolByName(name: string): OfficeAgentToolDefinition | undefined {
    return getAgentTools().find((t) => t.name === name)
  }

  function executeReadOnlyTool(call: OfficeAgentToolCall): OfficeAgentToolCallResult {
    const doc = model.document
    if (call.tool === "read_ofd_outline_and_tags") {
      return {
        tool: call.tool,
        ok: true,
        data: {
          pageCount: doc.pages.length,
          outlines: doc.outlines,
          customTags: doc.customTags,
          attachments: doc.attachments.map((a) => ({
            id: a.id,
            name: a.name,
            format: a.format,
            size: a.size,
          })),
          seals: doc.seals.map((s) => ({
            signId: s.signId,
            sealName: s.sealName,
            pictureType: s.pictureType,
            pageIndex: s.pageIndex,
            boundaryMm: s.boundaryMm,
            verificationLevel: s.verificationLevel,
          })),
        },
      }
    }
    if (call.tool === "read_ofd_page_text") {
      const pageIndex = Number(call.args.pageIndex)
      const page = doc.pages[pageIndex]
      if (!page) {
        return { tool: call.tool, ok: false, error: `Page index ${pageIndex} out of range` }
      }
      const textObjects = page.layers.flatMap((l) =>
        l.objects
          .filter((o) => o.kind === "text")
          .map((o) => ({
            id: o.id,
            text: o.text,
            boundaryMm: o.boundaryMm,
            cgTransformCount: o.cgTransforms.length,
          })),
      )
      return {
        tool: call.tool,
        ok: true,
        data: {
          pageIndex,
          widthMm: page.widthMm,
          heightMm: page.heightMm,
          texts: page.texts,
          textObjects,
        },
      }
    }
    return { tool: call.tool, ok: false, error: `Unknown read-only tool: ${call.tool}` }
  }

  function buildMutationAction(call: OfficeAgentToolCall, author: string): PendingMutationAction | { error: string } {
    const args = call.args
    const pageIndex = Number(args.pageIndex)
    if (!Number.isInteger(pageIndex) || pageIndex < 0 || pageIndex >= model.document.pages.length) {
      return { error: `Page index ${String(args.pageIndex)} out of range` }
    }

    switch (call.tool) {
      case "highlight_ofd_region": {
        const rect = asRectMm(args)
        return {
          summary: `Highlight region on page ${pageIndex + 1}`,
          afterPreview: String(args.remark ?? `${rect.x},${rect.y} ${rect.width}x${rect.height}mm`),
          apply: () =>
            model.addAnnotation({
              type: "Highlight",
              pageIndex,
              boundaryMm: rect,
              color: typeof args.color === "string" ? args.color : undefined,
              remark: typeof args.remark === "string" ? args.remark : undefined,
              creator: author,
            }),
        }
      }
      case "add_ofd_comment": {
        const rect = asRectMm(args, 42, 14)
        const remark = String(args.remark)
        return {
          summary: `Add comment on page ${pageIndex + 1}`,
          afterPreview: remark,
          apply: () =>
            model.addAnnotation({
              type: "Comment",
              pageIndex,
              boundaryMm: rect,
              remark,
              creator: typeof args.creator === "string" ? args.creator : author,
            }),
        }
      }
      case "insert_ofd_freetext": {
        const rect = asRectMm(args, 52, 12)
        const text = String(args.text)
        return {
          summary: `Insert free text on page ${pageIndex + 1}`,
          afterPreview: text,
          apply: () =>
            model.addAnnotation({
              type: "FreeText",
              pageIndex,
              boundaryMm: rect,
              remark: text,
              color: typeof args.color === "string" ? args.color : undefined,
              creator: author,
            }),
        }
      }
      case "place_ofd_stamp": {
        const rect = asRectMm(args, 36, 36)
        const dataUrl = String(args.dataUrl)
        return {
          summary: `Place stamp on page ${pageIndex + 1}`,
          afterPreview: typeof args.remark === "string" ? args.remark : "Stamp image",
          apply: () =>
            model.addAnnotation({
              type: "Stamp",
              pageIndex,
              boundaryMm: rect,
              dataUrl,
              remark: typeof args.remark === "string" ? args.remark : undefined,
              creator: author,
            }),
        }
      }
      case "redact_ofd_region": {
        const rect = asRectMm(args, 30, 8)
        return {
          summary: `Redact region on page ${pageIndex + 1}`,
          afterPreview: typeof args.remark === "string" ? args.remark : "Redacted area",
          apply: () =>
            model.redactRegion(pageIndex, rect, {
              remark: typeof args.remark === "string" ? args.remark : undefined,
            }),
        }
      }
      case "replace_ofd_text_object": {
        if (model.document.signs.length > 0) {
          return { error: "replace_ofd_text_object is disabled when electronic seals are present" }
        }
        const objectId = String(args.objectId)
        const newText = String(args.newText)
        const page = model.document.pages[pageIndex]
        const targetObj = page.layers
          .flatMap((l) => l.objects)
          .find((o) => o.kind === "text" && o.id === objectId)
        if (!targetObj || targetObj.kind !== "text") {
          return { error: `TextObject "${objectId}" not found on page ${pageIndex}` }
        }
        const beforeText = targetObj.text
        return {
          summary: `Replace TextObject ${objectId} on page ${pageIndex + 1}`,
          beforePreview: beforeText,
          afterPreview: newText,
          apply: () => model.replaceTextObject(pageIndex, objectId, newText),
        }
      }
      default:
        return { error: `Unsupported OFD tool: ${call.tool}` }
    }
  }

  function getDocumentRevision(): OfficeDocumentRevision {
    return {
      format: "ofd",
      documentId,
      revision: String(revisionCounter),
    }
  }

  async function runAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const mode = txnOptions.mode ?? defaultMode
    const author = txnOptions.author ?? defaultAuthor
    const batchId = txn.id?.trim() || createOfficeTransactionId("ofd_txn")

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
    const proposals: OfficeEditProposal[] = []
    let appliedAny = false

    for (const call of txn.calls) {
      const def = getToolByName(call.tool)
      if (!def) {
        const errMsg = call.tool === "replace_ofd_text_object" && model.document.signs.length > 0
          ? "replace_ofd_text_object is disabled because electronic seals are present"
          : `Unknown tool: ${call.tool}`
        const errorCode: OfficeAgentErrorCode =
          call.tool === "replace_ofd_text_object" && model.document.signs.length > 0
            ? "POLICY_DENIED"
            : "INVALID_PARAMS"
        results.push({ tool: call.tool, ok: false, error: errMsg, errorCode })
        continue
      }

      const validation = validateOfficeAgentToolCall(def, call)
      if (!validation.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: validation.errors.join("; "),
          errorCode: "INVALID_PARAMS",
        })
        continue
      }

      if (READ_ONLY_TOOLS.includes(call.tool)) {
        results.push(executeReadOnlyTool(call))
        continue
      }

      const action = buildMutationAction(call, author)
      if ("error" in action) {
        results.push({
          tool: call.tool,
          ok: false,
          error: action.error,
          errorCode: "TOOL_FAILED",
        })
        continue
      }

      if (mode === "immediate") {
        const outcome = action.apply()
        const ok = Boolean(outcome)
        appliedAny = appliedAny || ok
        results.push({
          tool: call.tool,
          ok,
          data: typeof outcome === "object" ? outcome : { applied: ok },
        })
      } else {
        const proposalId = createOfficeTransactionId("ofd_prop")
        const proposal: OfficeEditProposal = {
          id: proposalId,
          batchId,
          format: "ofd",
          status: "pending",
          summary: action.summary,
          author,
          createdAt: new Date().toISOString(),
          target: call.target,
          beforePreview: action.beforePreview,
          afterPreview: action.afterPreview,
          metadata: { tool: call.tool, pageIndex: Number(call.args.pageIndex) },
        }
        proposalStore.add(proposal)
        pendingActions.set(proposalId, action)
        proposals.push(proposal)
        results.push({ tool: call.tool, ok: true, proposalId })
      }
    }

    if (proposals.length > 0) {
      emit()
    }

    return {
      batchId,
      applied: appliedAny,
      mode,
      results,
      proposals,
      documentRevision: getDocumentRevision(),
    }
  }

  function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions: { mode?: OfficeEditApplyMode; author?: string } = {},
  ): Promise<OfficeAgentTransactionResult> {
    const task = transactionQueue.then(
      () => runAgentTransaction(txn, txnOptions),
      () => runAgentTransaction(txn, txnOptions),
    )
    transactionQueue = task.then(
      () => undefined,
      () => undefined,
    )
    return task
  }

  function acceptProposal(proposalId: string): boolean {
    if (disposed) return false
    const action = pendingActions.get(proposalId)
    if (!action) return false
    const accepted = proposalStore.accept(proposalId)
    if (!accepted) return false
    pendingActions.delete(proposalId)
    action.apply()
    emit()
    return true
  }

  function rejectProposal(proposalId: string): boolean {
    if (disposed) return false
    const rejected = proposalStore.reject(proposalId)
    if (!rejected) return false
    pendingActions.delete(proposalId)
    emit()
    return true
  }

  function acceptAllProposals(batchId?: string): number {
    if (disposed) return 0
    const matching = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    let count = 0
    for (const p of matching) {
      if (acceptProposal(p.id)) count += 1
    }
    return count
  }

  function rejectAllProposals(batchId?: string): number {
    if (disposed) return 0
    const matching = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    let count = 0
    for (const p of matching) {
      if (rejectProposal(p.id)) count += 1
    }
    return count
  }

  async function toBytes(exportOptions: OfficeExportBytesOptions = {}): Promise<Uint8Array> {
    if (disposed) throw createDisposedError()
    const requested = exportOptions.mode
    const mode: OfdSaveMode = requested === "rewrite"
      ? "rewrite"
      : requested === "incremental"
        ? "incremental"
        : model.getRecommendedSaveMode()
    return model.exportBytes({ mode })
  }

  async function saveToLocal(saveOptions: OfficeSaveLocalOptions = {}): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes({ mode: saveOptions.mode, signal: saveOptions.signal })
    return saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: saveOptions.fileName ?? `${documentId}.ofd`,
      mimeType: saveOptions.mimeType ?? "application/ofd",
    })
  }

  function dispose(): void {
    if (disposed) return
    disposed = true
    unsubModel()
    listeners.clear()
    pendingActions.clear()
  }

  const session: OfdEditableSession = {
    format: "ofd",
    sourceFormat: "ofd",
    defaultExportFormat: "ofd",
    isConvertedFromLegacy: false,
    get model() {
      return model
    },
    get isSigned() {
      return model.isSigned
    },
    getState: buildState,
    subscribe(listener) {
      if (disposed) return () => undefined
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    getAgentTools,
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo: () => (disposed ? false : model.undo()),
    redo: () => (disposed ? false : model.redo()),
    toBytes,
    saveToLocal,
    exportOfdAsPdf: () => {
      if (disposed) throw createDisposedError()
      return model.exportPdf()
    },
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

/**
 * Open a headless OFD agent session from any supported binary/model source,
 * including asynchronous `Blob` inputs.
 */
export async function openOfdAgentSession(
  source: OfdAgentSessionSource,
  options: OfdAgentSessionOptions = {},
): Promise<OfdEditableSession> {
  if (isBlobLike(source)) {
    const bytes = new Uint8Array(await source.arrayBuffer())
    return createOfdAgentSession(bytes, options)
  }
  return createOfdAgentSession(source, options)
}

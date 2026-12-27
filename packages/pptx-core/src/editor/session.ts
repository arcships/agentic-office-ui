import {
  createOfficeProposalStore,
  createOfficeTransactionId,
  saveBytesToLocal,
  validateOfficeAgentToolCall,
  type OfficeAgentErrorCode,
  type OfficeAgentToolCallResult,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeExportBytesOptions,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { loadPptxPresentation } from "../load-presentation"
import { PPTX_AGENT_TOOLS, executePptxAgentToolCall } from "./agent-tools"
import { exportPptxDeckBytes } from "./exporter"
import { PptxOpLog, type PptxProposalRecord } from "./journal"
import type { EditablePptxDeck } from "./model"

const PPTX_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.presentationml.presentation"
const DEFAULT_PPTX_FILE_NAME = "presentation.pptx"

const ASYNC_DISPOSE_SYMBOL: unique symbol = (
  typeof (Symbol as unknown as { readonly asyncDispose?: symbol }).asyncDispose === "symbol"
    ? (Symbol as unknown as { readonly asyncDispose: symbol }).asyncDispose
    : Symbol.for("Symbol.asyncDispose")
) as never

export type PptxHeadlessSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | EditablePptxDeck
  | { bytes: Uint8Array | ArrayBuffer; fileName?: string }

export interface PptxHeadlessSessionOptions {
  /** Presentation identifier embedded in `OfficeDocumentRevision`. */
  documentId?: string
  /** Default filename used for format hints and `saveToLocal`. */
  fileName?: string
  /** Optional content type hint for presentation loading. */
  contentType?: string
  /** Optional title fallback for converted legacy/ODF presentations. */
  title?: string
  /** Optional CFB uncompressed stream budget for legacy `.ppt`/`.dps`/`.dpt`. */
  maxUncompressedBytes?: number
  /** Override detected source format (e.g. `"pptx"`, `"dps"`, `"ppt"`, `"odp"`). */
  sourceFormat?: string
  /** Export target format; always `"pptx"` for the PPTX family. */
  defaultExportFormat?: "pptx"
  /** Override whether the presentation was converted from a legacy/ODF container. */
  isConvertedFromLegacy?: boolean
  /** Default apply mode for `applyAgentTransaction`. Defaults to `"review"`. */
  defaultMode?: OfficeEditApplyMode
  /** Default author stamped on proposals and journal entries. Defaults to `"agent"`. */
  defaultAuthor?: string
  /** Optional clock callback for deterministic timestamps in tests/exports. */
  clock?: () => Date
  /** Optional observer fired after mutations, undo/redo, or proposal decisions. */
  onDeckChange?: (deck: EditablePptxDeck) => void
}

export interface HeadlessPptxAgentSession extends OfficeEditableSession<"pptx"> {
  getDeck(): EditablePptxDeck
  getDocumentRevision(): OfficeDocumentRevision & { format: "pptx" }
  getProposals(): readonly OfficeEditProposal[]
  getPendingProposals(): readonly OfficeEditProposal[]
  isDisposed(): boolean
  dispose(): Promise<void>
  readonly [ASYNC_DISPOSE_SYMBOL]: () => Promise<void>
}

function createDisposedError(): Error & { code: OfficeAgentErrorCode; errorCode: OfficeAgentErrorCode } {
  const err = new Error("PPTX agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode
    errorCode: OfficeAgentErrorCode
  }
  err.code = "SESSION_DISPOSED"
  err.errorCode = "SESSION_DISPOSED"
  return err
}

function ensurePptxFileName(fileName: string | undefined): string {
  const trimmed = fileName?.trim()
  if (!trimmed) return DEFAULT_PPTX_FILE_NAME
  const match = /\.([^./\\]+)$/.exec(trimmed)
  if (!match) return `${trimmed}.pptx`
  const ext = match[1]!.toLowerCase()
  if (ext === "pptx" || ext === "pptm" || ext === "ppsx" || ext === "potx") {
    return trimmed
  }
  return `${trimmed.slice(0, -(ext.length + 1))}.pptx`
}

function copyToOwnedUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
  if (input instanceof Uint8Array) {
    const out = new Uint8Array(input.byteLength)
    out.set(input)
    return out
  }
  const view = new Uint8Array(input)
  const out = new Uint8Array(view.byteLength)
  out.set(view)
  return out
}

function isEditablePptxDeck(value: unknown): value is EditablePptxDeck {
  return (
    value !== null &&
    typeof value === "object" &&
    "slides" in value &&
    Array.isArray((value as { slides?: unknown }).slides) &&
    "widthEmu" in value &&
    "heightEmu" in value &&
    "revision" in value
  )
}

function isByteWrapper(
  value: unknown,
): value is { bytes: Uint8Array | ArrayBuffer; fileName?: string } {
  if (value === null || typeof value !== "object" || !("bytes" in value)) {
    return false
  }
  const bytes = (value as { bytes?: unknown }).bytes
  return bytes instanceof Uint8Array || bytes instanceof ArrayBuffer
}

function isBlobLike(value: unknown): value is Blob & { name?: string } {
  return (
    value !== null &&
    typeof value === "object" &&
    typeof (value as { arrayBuffer?: unknown }).arrayBuffer === "function"
  )
}

function toOfficeProposal(
  record: PptxProposalRecord,
  batchId: string,
  summaryOverride?: string,
  createdAtOverride?: string,
): OfficeEditProposal {
  return {
    id: record.id,
    batchId,
    format: "pptx",
    status: record.status,
    summary: summaryOverride ?? record.summary,
    author: record.author,
    createdAt: createdAtOverride ?? record.createdAt,
    ...(record.beforePreview !== undefined ? { beforePreview: record.beforePreview } : {}),
    ...(record.afterPreview !== undefined ? { afterPreview: record.afterPreview } : {}),
    metadata: {
      dirtySlideIds: [...record.dirtySlideIds],
      dirtyElementIds: [...record.dirtyElementIds],
      affectedPartPaths: [...record.affectedPartPaths],
    },
  }
}

/**
 * Create a framework-neutral, headless PPTX Agent session supporting `.pptx`,
 * `.dps`, `.ppt`, `.odp` binary/Blob inputs as well as pre-parsed
 * `EditablePptxDeck` instances.
 */
export async function createPptxAgentSession(
  source: PptxHeadlessSessionSource,
  options: PptxHeadlessSessionOptions = {},
): Promise<HeadlessPptxAgentSession> {
  let deck: EditablePptxDeck
  let resolvedFileName: string | undefined = options.fileName?.trim() || undefined
  let detectedSourceFormat: string | undefined = options.sourceFormat
  let detectedIsConvertedFromLegacy: boolean | undefined = options.isConvertedFromLegacy
  const resolvedDefaultExportFormat: "pptx" = options.defaultExportFormat ?? "pptx"

  if (isEditablePptxDeck(source)) {
    deck = source
    detectedSourceFormat = detectedSourceFormat ?? deck.sourceFormat
    detectedIsConvertedFromLegacy = detectedIsConvertedFromLegacy ?? deck.isConvertedFromLegacy
  } else {
    let inputBytes: Uint8Array
    if (isByteWrapper(source)) {
      inputBytes = copyToOwnedUint8Array(source.bytes)
      if (!resolvedFileName && typeof source.fileName === "string" && source.fileName.trim()) {
        resolvedFileName = source.fileName.trim()
      }
    } else if (isBlobLike(source)) {
      inputBytes = copyToOwnedUint8Array(await source.arrayBuffer())
      if (!resolvedFileName && typeof source.name === "string" && source.name.trim()) {
        resolvedFileName = source.name.trim()
      }
    } else if (source instanceof Uint8Array || source instanceof ArrayBuffer) {
      inputBytes = copyToOwnedUint8Array(source)
    } else {
      throw new TypeError(
        "Unsupported PPTX session source. Expected Uint8Array, ArrayBuffer, Blob, EditablePptxDeck, or { bytes, fileName? }.",
      )
    }

    const loaded = await loadPptxPresentation(inputBytes, {
      ...(resolvedFileName ? { fileName: resolvedFileName } : {}),
      ...(options.contentType ? { contentType: options.contentType } : {}),
      ...(options.title ? { title: options.title } : {}),
      ...(options.maxUncompressedBytes !== undefined
        ? { maxUncompressedBytes: options.maxUncompressedBytes }
        : {}),
    })
    deck = loaded.deck
    detectedSourceFormat = detectedSourceFormat ?? loaded.sourceFormat
    detectedIsConvertedFromLegacy = detectedIsConvertedFromLegacy ?? loaded.isConvertedFromLegacy
  }

  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review"
  const defaultAuthor = options.defaultAuthor?.trim() || "agent"
  const nowIso = (): string => (options.clock ? options.clock() : new Date()).toISOString()

  const opLog = new PptxOpLog()
  const proposalStore = createOfficeProposalStore()
  const stateListeners = new Set<(state: OfficeEditableSessionState) => void>()
  const initialRevision = deck.revision
  let disposed = false
  let transactionQueue: Promise<void> = Promise.resolve()

  const toolDefinitions: readonly OfficeAgentToolDefinition[] =
    PPTX_AGENT_TOOLS as readonly OfficeAgentToolDefinition[]
  const toolByName = new Map<string, OfficeAgentToolDefinition>(
    toolDefinitions.map((def) => [def.name, def]),
  )

  function getPresentationId(): string {
    return options.documentId?.trim() || resolvedFileName || deck.id || DEFAULT_PPTX_FILE_NAME
  }

  function getDocumentRevision(): OfficeDocumentRevision & { format: "pptx" } {
    return {
      format: "pptx",
      documentId: getPresentationId(),
      revision: String(deck.revision),
    }
  }

  function buildState(): OfficeEditableSessionState {
    return {
      format: "pptx",
      ...(detectedSourceFormat !== undefined ? { sourceFormat: detectedSourceFormat } : {}),
      defaultExportFormat: resolvedDefaultExportFormat,
      ...(detectedIsConvertedFromLegacy !== undefined
        ? { isConvertedFromLegacy: detectedIsConvertedFromLegacy }
        : {}),
      isDirty:
        deck.revision !== initialRevision ||
        Boolean(deck.structureDirty) ||
        deck.dirtySlideIds.size > 0 ||
        deck.dirtyElementIds.size > 0,
      canUndo: !disposed && opLog.canUndo,
      canRedo: !disposed && opLog.canRedo,
      pendingProposals: proposalStore.getPending(),
    }
  }

  function emitState(): void {
    if (disposed || stateListeners.size === 0) return
    const snapshot = buildState()
    for (const listener of [...stateListeners]) {
      try {
        listener(snapshot)
      } catch {
        // Isolate subscriber errors from session transitions.
      }
    }
  }

  function syncProposalStoreFromOpLog(): void {
    const existingById = new Map(proposalStore.getAll().map((p) => [p.id, p]))
    const nextProposals: OfficeEditProposal[] = []
    for (const rec of opLog.getAllProposals()) {
      const existing = existingById.get(rec.id)
      if (existing) {
        nextProposals.push({ ...existing, status: rec.status })
      } else {
        nextProposals.push(toOfficeProposal(rec, rec.batchId))
      }
    }
    proposalStore.clear()
    if (nextProposals.length > 0) {
      proposalStore.addMany(nextProposals)
    }
  }

  async function runTransactionNow(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    const batchId = txn.id?.trim() || createOfficeTransactionId("txn")
    const mode: OfficeEditApplyMode = txnOptions?.mode ?? defaultMode

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "SESSION_DISPOSED",
        documentRevision: getDocumentRevision(),
      }
    }

    if (
      txn.expectedRevision !== undefined &&
      txn.expectedRevision !== String(deck.revision)
    ) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "REVISION_CONFLICT",
        documentRevision: getDocumentRevision(),
      }
    }

    const author = txnOptions?.author?.trim() || defaultAuthor
    const createdAt = nowIso()
    const beforeRevision = deck.revision

    const results: OfficeAgentToolCallResult[] = []
    const createdProposals: OfficeEditProposal[] = []

    for (const call of txn.calls) {
      const def = toolByName.get(call.tool)
      if (!def) {
        results.push({
          tool: call.tool,
          ok: false,
          error: `Unknown PPTX agent tool: "${call.tool}"`,
          errorCode: "INVALID_PARAMS",
        })
        continue
      }

      const baseValidation = validateOfficeAgentToolCall(def, call)
      if (!baseValidation.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: baseValidation.errors.join("; "),
          errorCode: "INVALID_PARAMS",
        })
        continue
      }

      const exec = executePptxAgentToolCall(deck, call, {
        opLog,
        mode,
        author,
      })

      if (!exec.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: exec.error ?? "PPTX agent tool execution failed",
          errorCode: "TOOL_FAILED",
          ...(exec.data !== undefined ? { data: exec.data } : {}),
        })
        continue
      }

      let proposalId: string | undefined
      if (mode === "review" && exec.proposalId) {
        const record = opLog.getAllProposals().find((p) => p.id === exec.proposalId)
        if (record) {
          proposalId = record.id
          const summaryOverride =
            txn.description && txn.calls.length === 1 ? txn.description : undefined
          createdProposals.push(
            toOfficeProposal(record, batchId, summaryOverride, createdAt),
          )
        }
      }

      results.push({
        tool: call.tool,
        ok: true,
        ...(exec.data !== undefined ? { data: exec.data } : {}),
        ...(proposalId !== undefined ? { proposalId } : {}),
      })
    }

    if (createdProposals.length > 0) {
      proposalStore.addMany(createdProposals)
    }

    const applied = deck.revision !== beforeRevision
    if (applied) {
      options.onDeckChange?.(deck)
    }
    emitState()

    const firstErrorCode =
      !applied && createdProposals.length === 0
        ? results.find((r) => !r.ok && r.errorCode)?.errorCode
        : undefined

    return {
      batchId,
      applied,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
      ...(firstErrorCode ? { errorCode: firstErrorCode } : {}),
    }
  }

  function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    const resultPromise = transactionQueue.then(() => runTransactionNow(txn, txnOptions))
    transactionQueue = resultPromise.then(
      () => undefined,
      () => undefined,
    )
    return resultPromise
  }

  function acceptProposal(proposalId: string): boolean {
    if (disposed) return false
    const accepted = opLog.acceptProposal(proposalId)
    if (!accepted) return false
    proposalStore.accept(proposalId)
    emitState()
    return true
  }

  function rejectProposal(proposalId: string): boolean {
    if (disposed) return false
    const rejected = opLog.rejectProposal(deck, proposalId)
    if (!rejected) return false
    proposalStore.reject(proposalId)
    options.onDeckChange?.(deck)
    emitState()
    return true
  }

  function acceptAllProposals(batchId?: string): number {
    if (disposed) return 0
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    if (targets.length === 0) return 0
    let count = 0
    for (const target of targets) {
      if (opLog.acceptProposal(target.id)) {
        proposalStore.accept(target.id)
        count += 1
      }
    }
    if (count > 0) emitState()
    return count
  }

  function rejectAllProposals(batchId?: string): number {
    if (disposed) return 0
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    if (targets.length === 0) return 0
    let count = 0
    for (let i = targets.length - 1; i >= 0; i -= 1) {
      const target = targets[i]!
      if (opLog.rejectProposal(deck, target.id)) {
        proposalStore.reject(target.id)
        count += 1
      }
    }
    if (count > 0) {
      options.onDeckChange?.(deck)
      emitState()
    }
    return count
  }

  function undo(): boolean {
    if (disposed) return false
    const changed = opLog.undo(deck)
    if (!changed) return false
    syncProposalStoreFromOpLog()
    options.onDeckChange?.(deck)
    emitState()
    return true
  }

  function redo(): boolean {
    if (disposed) return false
    const changed = opLog.redo(deck)
    if (!changed) return false
    syncProposalStoreFromOpLog()
    options.onDeckChange?.(deck)
    emitState()
    return true
  }

  async function toBytes(exportOptions?: OfficeExportBytesOptions): Promise<Uint8Array> {
    if (disposed) {
      throw createDisposedError()
    }
    if (exportOptions?.signal?.aborted) {
      const err = new Error("PPTX export was aborted") as Error & { errorCode: OfficeAgentErrorCode }
      err.name = "AbortError"
      err.errorCode = "ABORTED"
      throw err
    }
    const mode = exportOptions?.mode === "rewrite" ? "rewrite" : undefined
    return exportPptxDeckBytes(deck, mode ? { mode } : undefined)
  }

  async function saveToLocal(saveOptions?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes(saveOptions)
    return saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: ensurePptxFileName(saveOptions?.fileName ?? resolvedFileName),
      mimeType: saveOptions?.mimeType?.trim() || PPTX_MIME_TYPE,
    })
  }

  async function dispose(): Promise<void> {
    if (disposed) return
    disposed = true
    stateListeners.clear()
    await transactionQueue
    proposalStore.clear()
  }

  const session: HeadlessPptxAgentSession = {
    format: "pptx",
    get sourceFormat() {
      return detectedSourceFormat
    },
    get defaultExportFormat() {
      return resolvedDefaultExportFormat
    },
    get isConvertedFromLegacy() {
      return detectedIsConvertedFromLegacy
    },
    getDeck: () => deck,
    getState: buildState,
    subscribe(listener) {
      if (disposed) return () => undefined
      stateListeners.add(listener)
      return () => {
        stateListeners.delete(listener)
      }
    },
    getAgentTools: () => toolDefinitions,
    applyAgentTransaction,
    acceptProposal,
    rejectProposal,
    acceptAllProposals,
    rejectAllProposals,
    undo,
    redo,
    toBytes,
    saveToLocal,
    getDocumentRevision,
    getProposals: () => proposalStore.getAll(),
    getPendingProposals: () => proposalStore.getPending(),
    isDisposed: () => disposed,
    dispose,
    [ASYNC_DISPOSE_SYMBOL]: dispose,
  } as HeadlessPptxAgentSession

  return session
}

import {
  createOfficeTransactionId,
  formatOfficeEditableSessionError,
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
  type OfficeFormat,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import { detectSourceFormat } from "@arcships/office-runtime/source-format"
import { extractIWorkPreviewPdf, isIworkFormat } from "./iwork-preview"
import {
  OfficeAgentError,
  type OfficeAgentEvent,
  type OfficeAgentMutationContext,
  type OfficeAgentPolicy,
  type OfficeSessionSummary,
} from "./protocol"

export type OfficeSessionSourceObject = {
  bytes: Uint8Array | ArrayBuffer
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
}

export type OfficeSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | OfficeSessionSourceObject

export interface OfficeFormatLoaderContext {
  bytes: Uint8Array<ArrayBuffer>
  format: OfficeFormat
  sourceFormat: string
  defaultExportFormat: OfficeFormat
  isConvertedFromLegacy: boolean
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  documentId?: string
}

export type OfficeFormatLoader = (
  context: OfficeFormatLoaderContext,
) => Promise<OfficeEditableSession> | OfficeEditableSession

export type OfficeFormatLoaders = Record<OfficeFormat, OfficeFormatLoader>

export interface OfficeAgentRuntimeConfig {
  maxSessions?: number
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  policy?: OfficeAgentPolicy
  loaders?: Partial<OfficeFormatLoaders>
  wasmSources?: {
    xlsx?: unknown
    pdf?: string
  }
  onEvent?: (event: OfficeAgentEvent) => void
}

export interface OpenOfficeSessionOptions {
  sessionId?: string
  documentId?: string
  fileName?: string
  contentType?: string
  format?: OfficeFormat
  password?: string
  wasmSource?: unknown
  defaultMode?: OfficeEditApplyMode
  defaultAuthor?: string
  metadata?: Readonly<Record<string, unknown>>
}

export interface AttachOfficeSessionOptions {
  sessionId?: string
  fileName?: string
  sourceFormat?: string
  defaultExportFormat?: OfficeFormat
  isConvertedFromLegacy?: boolean
  metadata?: Readonly<Record<string, unknown>>
}

export interface ManagedOfficeSession extends OfficeEditableSession {
  readonly sessionId: string
  readonly attached: boolean
  readonly fileName?: string
  readonly createdAt: string
  readonly metadata?: Readonly<Record<string, unknown>>
  readonly disposed: boolean
  getSummary(): OfficeSessionSummary
  getInnerSession(): OfficeEditableSession
  callTool(
    tool: string,
    args?: Readonly<Record<string, unknown>>,
    options?: {
      id?: string
      mode?: OfficeEditApplyMode
      author?: string
      expectedRevision?: string
      target?: OfficeAgentToolCall["target"]
    },
  ): Promise<OfficeAgentTransactionResult>
  exportOfdAsPdf(): Promise<Uint8Array>
  [Symbol.asyncDispose](): Promise<void>
}

export interface OfficeAgentRuntime {
  open(source: OfficeSessionSource, options?: OpenOfficeSessionOptions): Promise<ManagedOfficeSession>
  attach(session: OfficeEditableSession, options?: AttachOfficeSessionOptions): ManagedOfficeSession
  detach(sessionId: string): boolean
  close(sessionId: string): Promise<boolean>
  getSession(sessionId: string): ManagedOfficeSession | undefined
  requireSession(sessionId: string): ManagedOfficeSession
  listSessions(): OfficeSessionSummary[]
  subscribe(listener: (event: OfficeAgentEvent) => void): () => void
  getPolicy(): OfficeAgentPolicy
  setPolicy(policy: OfficeAgentPolicy): void
  dispose(): Promise<void>
  [Symbol.asyncDispose](): Promise<void>
}

const DEFAULT_MAX_SESSIONS = 32
const SUPPORTED_FORMATS = new Set<OfficeFormat>(["docx", "xlsx", "pptx", "pdf", "ofd"])

function nowIso(): string {
  return new Date().toISOString()
}

function toStandaloneBytes(input: Uint8Array | ArrayBuffer): Uint8Array<ArrayBuffer> {
  if (input instanceof ArrayBuffer) {
    return new Uint8Array(input)
  }
  if (input.byteOffset === 0 && input.byteLength === input.buffer.byteLength && input.buffer instanceof ArrayBuffer) {
    return input as Uint8Array<ArrayBuffer>
  }
  const buffer = new ArrayBuffer(input.byteLength)
  const copy = new Uint8Array(buffer)
  copy.set(input)
  return copy
}

function isBlobLike(value: unknown): value is Blob {
  return (
    value !== null &&
    typeof value === "object" &&
    "arrayBuffer" in value &&
    typeof (value as { arrayBuffer?: unknown }).arrayBuffer === "function"
  )
}

async function normalizeSource(
  source: OfficeSessionSource,
  options: OpenOfficeSessionOptions,
): Promise<{
  bytes: Uint8Array<ArrayBuffer>
  fileName?: string
  contentType?: string
  password?: string
  wasmSource?: unknown
}> {
  if (source instanceof Uint8Array || source instanceof ArrayBuffer) {
    return {
      bytes: toStandaloneBytes(source),
      fileName: options.fileName,
      contentType: options.contentType,
      password: options.password,
      wasmSource: options.wasmSource,
    }
  }
  if (isBlobLike(source)) {
    const ab = await source.arrayBuffer()
    const maybeName = "name" in source && typeof (source as { name?: unknown }).name === "string"
      ? (source as { name: string }).name
      : undefined
    const maybeType = "type" in source && typeof (source as { type?: unknown }).type === "string" && (source as { type: string }).type
      ? (source as { type: string }).type
      : undefined
    return {
      bytes: toStandaloneBytes(ab),
      fileName: options.fileName ?? maybeName,
      contentType: options.contentType ?? maybeType,
      password: options.password,
      wasmSource: options.wasmSource,
    }
  }
  if (source && typeof source === "object" && "bytes" in source) {
    const raw = (source as OfficeSessionSourceObject).bytes
    if (!(raw instanceof Uint8Array) && !(raw instanceof ArrayBuffer)) {
      throw new OfficeAgentError("INVALID_PARAMS", "source.bytes must be a Uint8Array or ArrayBuffer.")
    }
    return {
      bytes: toStandaloneBytes(raw),
      fileName: options.fileName ?? source.fileName,
      contentType: options.contentType ?? source.contentType,
      password: options.password ?? source.password,
      wasmSource: options.wasmSource ?? source.wasmSource,
    }
  }
  throw new OfficeAgentError("INVALID_PARAMS", "Unsupported Office session source.")
}

async function importOptionalPeer(specifier: string): Promise<Record<string, unknown>> {
  try {
    return (await import(/* @vite-ignore */ specifier)) as Record<string, unknown>
  } catch (error) {
    throw new OfficeAgentError(
      "FORMAT_UNSUPPORTED",
      `Optional peer package "${specifier}" could not be loaded. Install it or provide a custom loader in createOfficeAgentRuntime({ loaders }).`,
      { cause: error },
    )
  }
}

function createDefaultLoaders(): OfficeFormatLoaders {
  return {
    async docx(ctx) {
      const mod = await importOptionalPeer("@arcships/docx-core/agent")
      const factory = mod.createDocxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/docx-core/agent does not export createDocxAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async xlsx(ctx) {
      const mod = await importOptionalPeer("@arcships/xlsx-core/agent")
      const factory = mod.createXlsxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/xlsx-core/agent does not export createXlsxAgentSession.")
      }
      const source = {
        bytes: ctx.bytes,
        ...(ctx.fileName ? { fileName: ctx.fileName } : {}),
        ...(ctx.wasmSource !== undefined ? { wasmSource: ctx.wasmSource } : {}),
      }
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
        wasmSource: ctx.wasmSource,
      })) as OfficeEditableSession
    },
    async pptx(ctx) {
      const mod = await importOptionalPeer("@arcships/pptx-core/editor")
      const factory = mod.createPptxAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/pptx-core/editor does not export createPptxAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async ofd(ctx) {
      const mod = await importOptionalPeer("@arcships/ofd-core/agent")
      const openFactory = mod.openOfdAgentSession
      const createFactory = mod.createOfdAgentSession
      const factory = typeof openFactory === "function" ? openFactory : createFactory
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/ofd-core/agent does not export openOfdAgentSession or createOfdAgentSession.")
      }
      const source = ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
      })) as OfficeEditableSession
    },
    async pdf(ctx) {
      const mod = await importOptionalPeer("@arcships/vue-pdf/headless")
      const factory = mod.createHeadlessPdfAgentSession
      if (typeof factory !== "function") {
        throw new OfficeAgentError("FORMAT_UNSUPPORTED", "@arcships/vue-pdf/headless does not export createHeadlessPdfAgentSession.")
      }
      const source = {
        bytes: ctx.bytes,
        ...(ctx.fileName ? { fileName: ctx.fileName } : {}),
        ...(ctx.password !== undefined ? { password: ctx.password } : {}),
      }
      return (await factory(source, {
        documentId: ctx.documentId,
        defaultMode: ctx.defaultMode,
        defaultAuthor: ctx.defaultAuthor,
        wasmUrl: typeof ctx.wasmSource === "string" ? ctx.wasmSource : undefined,
        password: ctx.password,
      })) as OfficeEditableSession
    },
  }
}

function getInnerRevision(session: OfficeEditableSession): OfficeDocumentRevision | undefined {
  if (typeof session.getDocumentRevision === "function") {
    return session.getDocumentRevision()
  }
  return undefined
}

function makeDeniedTransactionResult(
  batchId: string,
  mode: OfficeEditApplyMode,
  calls: readonly OfficeAgentToolCall[],
  errorCode: OfficeAgentErrorCode,
  message: string,
  documentRevision?: OfficeDocumentRevision,
): OfficeAgentTransactionResult {
  const results: OfficeAgentToolCallResult[] = calls.map((call) => ({
    tool: call.tool,
    ok: false,
    error: message,
    errorCode,
  }))
  return {
    batchId,
    applied: false,
    mode,
    results,
    proposals: [],
    ...(documentRevision ? { documentRevision } : {}),
    errorCode,
  }
}

function hasPendingProposals(state: OfficeEditableSessionState): readonly OfficeEditProposal[] {
  return Array.isArray(state.pendingProposals) ? state.pendingProposals : []
}

export function createOfficeAgentRuntime(config: OfficeAgentRuntimeConfig = {}): OfficeAgentRuntime {
  const maxSessions =
    typeof config.maxSessions === "number" && Number.isFinite(config.maxSessions) && config.maxSessions > 0
      ? Math.floor(config.maxSessions)
      : DEFAULT_MAX_SESSIONS
  const defaultLoaders = createDefaultLoaders()
  const loaders: OfficeFormatLoaders = {
    docx: config.loaders?.docx ?? defaultLoaders.docx,
    xlsx: config.loaders?.xlsx ?? defaultLoaders.xlsx,
    pptx: config.loaders?.pptx ?? defaultLoaders.pptx,
    ofd: config.loaders?.ofd ?? defaultLoaders.ofd,
    pdf: config.loaders?.pdf ?? defaultLoaders.pdf,
  }

  let policy: OfficeAgentPolicy = { ...(config.policy ?? {}) }
  let runtimeDisposed = false
  const sessions = new Map<string, InternalSessionEntry>()
  const listeners = new Set<(event: OfficeAgentEvent) => void>()

  if (typeof config.onEvent === "function") {
    listeners.add(config.onEvent)
  }

  function emit(event: OfficeAgentEvent): void {
    if (listeners.size === 0) return
    for (const listener of [...listeners]) {
      try {
        listener(event)
      } catch {
        // Keep runtime resilient if an observer throws.
      }
    }
  }

  function assertRuntimeAlive(): void {
    if (runtimeDisposed) {
      throw new OfficeAgentError("SESSION_DISPOSED", "OfficeAgentRuntime has been disposed.")
    }
  }

  function assertSessionLimit(): void {
    if (sessions.size >= maxSessions) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        `Maximum session limit reached (${maxSessions}). Close or detach a session before opening another.`,
      )
    }
  }

  function checkToolAllowed(toolName: string, toolDef: OfficeAgentToolDefinition | undefined): string | undefined {
    const isReadOnlyTool = Boolean(toolDef?.readOnly)
    if (policy.readOnly && !isReadOnlyTool) {
      return `Tool "${toolName}" is blocked because runtime policy is readOnly.`
    }
    if (policy.deniedTools && policy.deniedTools.includes(toolName)) {
      return `Tool "${toolName}" is denied by runtime policy.`
    }
    if (policy.allowedTools && !policy.allowedTools.includes(toolName)) {
      return `Tool "${toolName}" is not listed in runtime policy allowedTools.`
    }
    return undefined
  }

  async function runBeforeMutateHook(context: OfficeAgentMutationContext): Promise<string | undefined> {
    if (typeof policy.onBeforeMutate !== "function") return undefined
    try {
      const verdict = await policy.onBeforeMutate(context)
      if (verdict === false) {
        return `Operation "${context.operation}" was rejected by onBeforeMutate policy hook.`
      }
      return undefined
    } catch (error) {
      return formatOfficeEditableSessionError(error, `Operation "${context.operation}" was rejected by policy hook.`)
    }
  }

  interface InternalSessionEntry {
    session: ManagedOfficeSession
    inner: OfficeEditableSession
    attached: boolean
    disposed: boolean
    detachOnly(): void
    disposeInternal(): Promise<void>
  }

  function wrapSession(
    inner: OfficeEditableSession,
    meta: {
      sessionId: string
      attached: boolean
      fileName?: string
      sourceFormat?: string
      defaultExportFormat?: OfficeFormat
      isConvertedFromLegacy?: boolean
      metadata?: Readonly<Record<string, unknown>>
    },
  ): InternalSessionEntry {
    const createdAt = nowIso()
    const sourceFormat = meta.sourceFormat ?? inner.sourceFormat
    const defaultExportFormat = meta.defaultExportFormat ?? inner.defaultExportFormat ?? inner.format
    const isConvertedFromLegacy = meta.isConvertedFromLegacy ?? inner.isConvertedFromLegacy
    const frozenMetadata = meta.metadata ? Object.freeze({ ...meta.metadata }) : undefined
    let queue: Promise<unknown> = Promise.resolve()
    let entryDisposed = false

    function enqueue<T>(task: () => Promise<T> | T): Promise<T> {
      const next = queue.then(task, task)
      queue = next.then(
        () => undefined,
        () => undefined,
      )
      return next
    }

    function ensureAlive(): void {
      if (entryDisposed || runtimeDisposed) {
        throw new OfficeAgentError(
          "SESSION_DISPOSED",
          `Session "${meta.sessionId}" has been disposed.`,
        )
      }
    }

    function buildState(): OfficeEditableSessionState {
      const base = inner.getState()
      return {
        ...base,
        ...(sourceFormat !== undefined ? { sourceFormat } : {}),
        ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
        ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
      }
    }

    function buildSummary(): OfficeSessionSummary {
      const state = buildState()
      const rev = getInnerRevision(inner)
      return {
        sessionId: meta.sessionId,
        format: inner.format,
        ...(sourceFormat !== undefined ? { sourceFormat } : {}),
        ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
        ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
        ...(meta.fileName !== undefined ? { fileName: meta.fileName } : {}),
        attached: meta.attached,
        isDirty: state.isDirty,
        canUndo: state.canUndo,
        canRedo: state.canRedo,
        pendingProposalCount: hasPendingProposals(state).length,
        ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
        ...(rev?.documentId !== undefined ? { documentId: rev.documentId } : {}),
        createdAt,
        ...(frozenMetadata !== undefined ? { metadata: frozenMetadata } : {}),
      }
    }

    function guardSimpleMutationSync(
      operation: OfficeAgentMutationContext["operation"],
      extra: Partial<OfficeAgentMutationContext> = {},
    ): void {
      ensureAlive()
      if (policy.readOnly) {
        throw new OfficeAgentError(
          "POLICY_DENIED",
          `Operation "${operation}" is blocked because runtime policy is readOnly.`,
        )
      }
      if (typeof policy.onBeforeMutate === "function") {
        const result = policy.onBeforeMutate({
          sessionId: meta.sessionId,
          format: inner.format,
          operation,
          ...extra,
        })
        if (result === false) {
          throw new OfficeAgentError(
            "POLICY_DENIED",
            `Operation "${operation}" was rejected by onBeforeMutate policy hook.`,
          )
        }
        if (result && typeof (result as Promise<unknown>).then === "function") {
          void (result as Promise<unknown>).catch(() => {})
        }
      }
    }

    async function guardSimpleMutationAsync(
      operation: OfficeAgentMutationContext["operation"],
      extra: Partial<OfficeAgentMutationContext> = {},
    ): Promise<void> {
      ensureAlive()
      if (policy.readOnly) {
        throw new OfficeAgentError(
          "POLICY_DENIED",
          `Operation "${operation}" is blocked because runtime policy is readOnly.`,
        )
      }
      const denied = await runBeforeMutateHook({
        sessionId: meta.sessionId,
        format: inner.format,
        operation,
        ...extra,
      })
      if (denied) {
        throw new OfficeAgentError("POLICY_DENIED", denied)
      }
    }

    function removeFromRegistry(emitEvent: "detached" | "closed"): void {
      const existed = sessions.delete(meta.sessionId)
      if (!existed) return
      if (emitEvent === "detached") {
        emit({
          type: "session:detached",
          sessionId: meta.sessionId,
          timestamp: nowIso(),
        })
      } else {
        emit({
          type: "session:closed",
          sessionId: meta.sessionId,
          wasAttached: meta.attached,
          timestamp: nowIso(),
        })
      }
    }

    async function disposeInternal(): Promise<void> {
      if (entryDisposed) return
      entryDisposed = true
      entry.disposed = true
      if (meta.attached) {
        removeFromRegistry("detached")
        return
      }
      removeFromRegistry("closed")
      if (typeof inner.dispose === "function") {
        await inner.dispose()
      }
    }

    const managed: ManagedOfficeSession = {
      get sessionId() {
        return meta.sessionId
      },
      get attached() {
        return meta.attached
      },
      get fileName() {
        return meta.fileName
      },
      get createdAt() {
        return createdAt
      },
      get metadata() {
        return frozenMetadata
      },
      get disposed() {
        return entryDisposed
      },
      get format() {
        return inner.format
      },
      get sourceFormat() {
        return sourceFormat
      },
      get defaultExportFormat() {
        return defaultExportFormat
      },
      get isConvertedFromLegacy() {
        return isConvertedFromLegacy
      },
      getSummary: buildSummary,
      getInnerSession() {
        return inner
      },
      getState() {
        return buildState()
      },
      subscribe(listener) {
        return inner.subscribe((state) => {
          listener({
            ...state,
            ...(sourceFormat !== undefined ? { sourceFormat } : {}),
            ...(defaultExportFormat !== undefined ? { defaultExportFormat } : {}),
            ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
          })
        })
      },
      getAgentTools() {
        return inner.getAgentTools()
      },
      getDocumentRevision() {
        return getInnerRevision(inner)
      },
      applyAgentTransaction(txn: OfficeAgentTransactionInput, options?: { mode?: OfficeEditApplyMode; author?: string }) {
        return enqueue(async () => {
          const batchId = txn.id ?? createOfficeTransactionId("txn")
          const effectiveMode: OfficeEditApplyMode =
            policy.forceMode ?? options?.mode ?? config.defaultMode ?? "review"
          const author = options?.author ?? config.defaultAuthor ?? "agent"

          if (entryDisposed || runtimeDisposed) {
            return makeDeniedTransactionResult(
              batchId,
              effectiveMode,
              txn.calls,
              "SESSION_DISPOSED",
              `Session "${meta.sessionId}" has been disposed.`,
            )
          }

          const currentRevision = getInnerRevision(inner)
          if (
            txn.expectedRevision !== undefined &&
            currentRevision?.revision !== txn.expectedRevision
          ) {
            const conflictResult = makeDeniedTransactionResult(
              batchId,
              effectiveMode,
              txn.calls,
              "REVISION_CONFLICT",
              `Expected revision "${txn.expectedRevision}", but current revision is "${currentRevision?.revision ?? "unknown"}".`,
              currentRevision,
            )
            emit({
              type: "transaction:applied",
              sessionId: meta.sessionId,
              batchId,
              applied: false,
              mode: effectiveMode,
              ...(currentRevision?.revision !== undefined ? { revision: currentRevision.revision } : {}),
              errorCode: "REVISION_CONFLICT",
              timestamp: nowIso(),
            })
            return conflictResult
          }

          const toolDefs = new Map(inner.getAgentTools().map((tool) => [tool.name, tool]))
          for (const call of txn.calls) {
            const toolDef = toolDefs.get(call.tool)
            const deniedMessage = checkToolAllowed(call.tool, toolDef)
            if (deniedMessage) {
              return makeDeniedTransactionResult(
                batchId,
                effectiveMode,
                txn.calls,
                "POLICY_DENIED",
                deniedMessage,
                currentRevision,
              )
            }
            if (!toolDef?.readOnly) {
              const hookMessage = await runBeforeMutateHook({
                sessionId: meta.sessionId,
                format: inner.format,
                operation: "applyTransaction",
                call,
                mode: effectiveMode,
                author,
                expectedRevision: txn.expectedRevision,
              })
              if (hookMessage) {
                return makeDeniedTransactionResult(
                  batchId,
                  effectiveMode,
                  txn.calls,
                  "POLICY_DENIED",
                  hookMessage,
                  currentRevision,
                )
              }
            }
          }

          const normalizedTxn: OfficeAgentTransactionInput = {
            ...txn,
            id: batchId,
          }
          const result = await inner.applyAgentTransaction(normalizedTxn, {
            mode: effectiveMode,
            author,
          })
          const nextRevision = result.documentRevision ?? getInnerRevision(inner)
          emit({
            type: "transaction:applied",
            sessionId: meta.sessionId,
            batchId: result.batchId,
            applied: result.applied,
            mode: result.mode,
            ...(nextRevision?.revision !== undefined ? { revision: nextRevision.revision } : {}),
            ...(result.errorCode !== undefined ? { errorCode: result.errorCode } : {}),
            timestamp: nowIso(),
          })
          return result
        })
      },
      callTool(tool, args = {}, options = {}) {
        return managed.applyAgentTransaction(
          {
            id: options.id,
            calls: [
              {
                tool,
                args,
                ...(options.target !== undefined ? { target: options.target } : {}),
              },
            ],
            ...(options.expectedRevision !== undefined ? { expectedRevision: options.expectedRevision } : {}),
          },
          {
            mode: options.mode,
            author: options.author,
          },
        )
      },
      acceptProposal(proposalId) {
        guardSimpleMutationSync("acceptProposal", { proposalId })
        const ok = inner.acceptProposal(proposalId)
        if (ok) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "accept",
            proposalId,
            changedCount: 1,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      rejectProposal(proposalId) {
        guardSimpleMutationSync("rejectProposal", { proposalId })
        const ok = inner.rejectProposal(proposalId)
        if (ok) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "reject",
            proposalId,
            changedCount: 1,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      acceptAllProposals(batchId) {
        guardSimpleMutationSync("acceptAllProposals", { batchId })
        const count = inner.acceptAllProposals(batchId)
        if (count > 0) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "acceptAll",
            ...(batchId !== undefined ? { batchId } : {}),
            changedCount: count,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return count
      },
      rejectAllProposals(batchId) {
        guardSimpleMutationSync("rejectAllProposals", { batchId })
        const count = inner.rejectAllProposals(batchId)
        if (count > 0) {
          emit({
            type: "proposal:changed",
            sessionId: meta.sessionId,
            action: "rejectAll",
            ...(batchId !== undefined ? { batchId } : {}),
            changedCount: count,
            proposals: hasPendingProposals(buildState()),
            timestamp: nowIso(),
          })
        }
        return count
      },
      undo() {
        guardSimpleMutationSync("undo")
        const ok = inner.undo()
        const state = buildState()
        const rev = getInnerRevision(inner)
        if (ok) {
          emit({
            type: "history:changed",
            sessionId: meta.sessionId,
            action: "undo",
            applied: true,
            canUndo: state.canUndo,
            canRedo: state.canRedo,
            ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      redo() {
        guardSimpleMutationSync("redo")
        const ok = inner.redo()
        const state = buildState()
        const rev = getInnerRevision(inner)
        if (ok) {
          emit({
            type: "history:changed",
            sessionId: meta.sessionId,
            action: "redo",
            applied: true,
            canUndo: state.canUndo,
            canRedo: state.canRedo,
            ...(rev?.revision !== undefined ? { revision: rev.revision } : {}),
            timestamp: nowIso(),
          })
        }
        return ok
      },
      toBytes(options?: OfficeExportBytesOptions) {
        return enqueue(async () => {
          ensureAlive()
          return inner.toBytes(options)
        })
      },
      saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> {
        return enqueue(async () => {
          ensureAlive()
          return inner.saveToLocal(options)
        })
      },
      exportOfdAsPdf() {
        return enqueue(async () => {
          ensureAlive()
          const maybeExporter = (inner as { exportOfdAsPdf?: () => Uint8Array | Promise<Uint8Array> }).exportOfdAsPdf
          if (typeof maybeExporter !== "function") {
            throw new OfficeAgentError(
              "FORMAT_UNSUPPORTED",
              `Session "${meta.sessionId}" (${inner.format}) does not support exportOfdAsPdf().`,
            )
          }
          const result = await maybeExporter.call(inner)
          return toStandaloneBytes(result)
        })
      },
      dispose() {
        return enqueue(disposeInternal)
      },
      async [Symbol.asyncDispose]() {
        await enqueue(disposeInternal)
      },
    }

    // Keep unused helper reference suppressed for future async mutation entry points.
    void guardSimpleMutationAsync

    const entry: InternalSessionEntry = {
      session: managed,
      inner,
      attached: meta.attached,
      disposed: false,
      detachOnly() {
        if (entryDisposed) return
        entryDisposed = true
        entry.disposed = true
        removeFromRegistry("detached")
      },
      disposeInternal,
    }

    return entry
  }

  const runtime: OfficeAgentRuntime = {
    async open(source, options = {}) {
      assertRuntimeAlive()
      assertSessionLimit()

      const sessionId = options.sessionId?.trim() || createOfficeTransactionId("sess")
      if (sessions.has(sessionId)) {
        throw new OfficeAgentError("INVALID_PARAMS", `Session id "${sessionId}" already exists.`)
      }

      const normalized = await normalizeSource(source, options)
      let targetFormat: OfficeFormat
      let sourceFormat: string
      let defaultExportFormat: OfficeFormat
      let isConvertedFromLegacy = false
      let loaderBytes = normalized.bytes

      if (options.format) {
        if (!SUPPORTED_FORMATS.has(options.format)) {
          throw new OfficeAgentError("FORMAT_UNSUPPORTED", `Unsupported Office format "${String(options.format)}".`)
        }
        targetFormat = options.format
        sourceFormat = options.format
        defaultExportFormat = options.format
      } else {
        const detected = detectSourceFormat({
          bytes: normalized.bytes,
          fileName: normalized.fileName,
          contentType: normalized.contentType,
        })
        if (!detected) {
          throw new OfficeAgentError(
            "FORMAT_UNSUPPORTED",
            `Could not detect a supported Office format${normalized.fileName ? ` for "${normalized.fileName}"` : ""}.`,
          )
        }
        if (isIworkFormat(detected.format)) {
          const preview = await extractIWorkPreviewPdf(normalized.bytes, {
            fileName: normalized.fileName,
            detectedFormat: detected.format,
          })
          loaderBytes = preview.pdfBytes
          targetFormat = "pdf"
          sourceFormat = preview.sourceFormat
          defaultExportFormat = "pdf"
          isConvertedFromLegacy = true
        } else {
          targetFormat = detected.family
          sourceFormat = detected.format
          defaultExportFormat = detected.family
          isConvertedFromLegacy = detected.format !== detected.family
        }
      }

      const loader = loaders[targetFormat]
      const inner = await loader({
        bytes: loaderBytes,
        format: targetFormat,
        sourceFormat,
        defaultExportFormat,
        isConvertedFromLegacy,
        fileName: normalized.fileName,
        contentType: normalized.contentType,
        password: normalized.password,
        wasmSource:
          normalized.wasmSource ??
          (targetFormat === "xlsx"
            ? config.wasmSources?.xlsx
            : targetFormat === "pdf"
              ? config.wasmSources?.pdf
              : undefined),
        defaultMode: policy.forceMode ?? options.defaultMode ?? config.defaultMode,
        defaultAuthor: options.defaultAuthor ?? config.defaultAuthor,
        documentId: options.documentId ?? sessionId,
      })

      const entry = wrapSession(inner, {
        sessionId,
        attached: false,
        fileName: normalized.fileName,
        sourceFormat: isConvertedFromLegacy ? sourceFormat : (inner.sourceFormat ?? sourceFormat),
        defaultExportFormat: isConvertedFromLegacy ? defaultExportFormat : (inner.defaultExportFormat ?? defaultExportFormat),
        isConvertedFromLegacy: isConvertedFromLegacy || inner.isConvertedFromLegacy === true,
        metadata: options.metadata,
      })
      sessions.set(sessionId, entry)

      emit({
        type: "session:opened",
        session: entry.session.getSummary(),
        timestamp: nowIso(),
      })

      return entry.session
    },
    attach(session, options = {}) {
      assertRuntimeAlive()
      assertSessionLimit()

      const sessionId = options.sessionId?.trim() || createOfficeTransactionId("ui")
      if (sessions.has(sessionId)) {
        throw new OfficeAgentError("INVALID_PARAMS", `Session id "${sessionId}" already exists.`)
      }

      const entry = wrapSession(session, {
        sessionId,
        attached: true,
        fileName: options.fileName,
        sourceFormat: options.sourceFormat,
        defaultExportFormat: options.defaultExportFormat,
        isConvertedFromLegacy: options.isConvertedFromLegacy,
        metadata: options.metadata,
      })
      sessions.set(sessionId, entry)

      emit({
        type: "session:attached",
        session: entry.session.getSummary(),
        timestamp: nowIso(),
      })

      return entry.session
    },
    detach(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) return false
      if (!entry.attached) {
        return false
      }
      entry.detachOnly()
      return true
    },
    async close(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) return false
      await entry.disposeInternal()
      return true
    },
    getSession(sessionId) {
      return sessions.get(sessionId)?.session
    },
    requireSession(sessionId) {
      const entry = sessions.get(sessionId)
      if (!entry) {
        throw new OfficeAgentError("SESSION_NOT_FOUND", `Session "${sessionId}" was not found.`)
      }
      if (entry.disposed) {
        throw new OfficeAgentError("SESSION_DISPOSED", `Session "${sessionId}" has been disposed.`)
      }
      return entry.session
    },
    listSessions() {
      return Array.from(sessions.values()).map((entry) => entry.session.getSummary())
    },
    subscribe(listener) {
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
    getPolicy() {
      return { ...policy }
    },
    setPolicy(nextPolicy) {
      policy = { ...nextPolicy }
    },
    async dispose() {
      if (runtimeDisposed) return
      const current = Array.from(sessions.values())
      for (const entry of current) {
        if (entry.attached) {
          entry.detachOnly()
        } else {
          await entry.disposeInternal()
        }
      }
      runtimeDisposed = true
      listeners.clear()
    },
    async [Symbol.asyncDispose]() {
      await runtime.dispose()
    },
  }

  return runtime
}

export interface OpenSingleOfficeSessionOptions extends OpenOfficeSessionOptions {
  loaders?: Partial<OfficeFormatLoaders>
  policy?: OfficeAgentPolicy
  wasmSources?: OfficeAgentRuntimeConfig["wasmSources"]
  onEvent?: (event: OfficeAgentEvent) => void
}

/**
 * Convenience helper to open a single headless Office session backed by an
 * ephemeral runtime. Disposing the returned session also disposes the runtime.
 */
export async function openOfficeSession(
  source: OfficeSessionSource,
  options: OpenSingleOfficeSessionOptions = {},
): Promise<ManagedOfficeSession> {
  const runtime = createOfficeAgentRuntime({
    maxSessions: 1,
    defaultMode: options.defaultMode,
    defaultAuthor: options.defaultAuthor,
    policy: options.policy,
    loaders: options.loaders,
    wasmSources: options.wasmSources,
    onEvent: options.onEvent,
  })
  try {
    const session = await runtime.open(source, options)
    const originalDispose = typeof session.dispose === "function" ? session.dispose.bind(session) : undefined
    let closed = false
    const wrappedDispose = async () => {
      if (closed) return
      closed = true
      if (originalDispose) {
        await originalDispose()
      }
      await runtime.dispose()
    }
    return new Proxy(session, {
      get(target, prop, receiver) {
        if (prop === "dispose" || prop === Symbol.asyncDispose) {
          return wrappedDispose
        }
        return Reflect.get(target, prop, receiver)
      },
    })
  } catch (error) {
    await runtime.dispose()
    throw error
  }
}

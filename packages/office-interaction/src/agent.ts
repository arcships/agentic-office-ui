import type {
  OfficeDocumentRevision,
  OfficeFormat,
  OfficeObjectReference,
} from "./types"

export type OfficeEditApplyMode = "review" | "immediate"
export type OfficeProposalStatus = "pending" | "accepted" | "rejected"
export type OfficeSaveMode = "preserve" | "incremental" | "rewrite"
export type OfficeAgentErrorCode =
  | "REVISION_CONFLICT"
  | "SESSION_NOT_FOUND"
  | "SESSION_DISPOSED"
  | "POLICY_DENIED"
  | "FORMAT_UNSUPPORTED"
  | "INVALID_PARAMS"
  | "TOOL_FAILED"
  | "ABORTED"
  | "VALIDATION_FAILED"
  | "UNAUTHORIZED"

export interface OfficeEditProposal {
  id: string
  batchId: string
  format: OfficeFormat
  status: OfficeProposalStatus
  summary: string
  author: string
  createdAt: string
  target?: OfficeObjectReference
  beforePreview?: string
  afterPreview?: string
  metadata?: Readonly<Record<string, unknown>>
}

export interface OfficeAgentToolParameterSchema {
  type: "object"
  properties: Readonly<Record<string, Readonly<Record<string, unknown>>>>
  required?: readonly string[]
  additionalProperties?: boolean
}

export interface OfficeAgentToolDefinition {
  name: string
  format: OfficeFormat
  description: string
  readOnly?: boolean
  parameters: OfficeAgentToolParameterSchema
}

export interface OfficeAgentToolCall {
  id?: string
  tool: string
  args: Readonly<Record<string, unknown>>
  target?: OfficeObjectReference
}

export interface OfficeAgentTransactionInput {
  id?: string
  calls: readonly OfficeAgentToolCall[]
  description?: string
  expectedRevision?: string
}

export interface OfficeAgentToolCallResult {
  tool: string
  ok: boolean
  data?: unknown
  error?: string
  errorCode?: OfficeAgentErrorCode
  proposalId?: string
}

export interface OfficeAgentTransactionResult {
  batchId: string
  applied: boolean
  mode: OfficeEditApplyMode
  results: readonly OfficeAgentToolCallResult[]
  proposals: readonly OfficeEditProposal[]
  documentRevision?: OfficeDocumentRevision
  errorCode?: OfficeAgentErrorCode
}

export interface OfficeExportBytesOptions {
  mode?: OfficeSaveMode
  signal?: AbortSignal
}

export interface OfficeSaveLocalOptions extends OfficeExportBytesOptions {
  fileName?: string
  mimeType?: string
  preferFileSystemAccess?: boolean
  fileHandle?: unknown
  /**
   * When `true`, fall back to `<a download>` (or `headless-noop`) if
   * `showSaveFilePicker` throws a non-signal `AbortError`.
   *
   * When `false`, always invoke `showSaveFilePicker` when available and
   * propagate `AbortError` even in automated browsers.
   *
   * When omitted, native `showSaveFilePicker` is bypassed only in automated
   * browsers (`navigator.webdriver === true`) to avoid headless dialog stalls,
   * while interactive user cancellations still propagate `AbortError`.
   */
  fallbackOnAbort?: boolean
  /**
   * Optional timeout in milliseconds for `showSaveFilePicker`. When exceeded
   * without `signal` aborting, falls back to `<a download>` (or `headless-noop`).
   */
  pickerTimeoutMs?: number
}

export interface OfficeSaveLocalResult {
  method: "file-system-access" | "download-link" | "headless-noop"
  byteLength: number
  fileName: string
}

export interface OfficeSessionFormatMetadata {
  readonly sourceFormat?: string
  readonly defaultExportFormat?: OfficeFormat
  readonly isConvertedFromLegacy?: boolean
}

export interface OfficeEditableSessionState extends OfficeSessionFormatMetadata {
  format: OfficeFormat
  isDirty: boolean
  canUndo: boolean
  canRedo: boolean
  pendingProposals: readonly OfficeEditProposal[]
}

export interface OfficeEditableSession<TFormat extends OfficeFormat = OfficeFormat>
  extends OfficeSessionFormatMetadata {
  readonly format: TFormat
  getState(): OfficeEditableSessionState
  subscribe(listener: (state: OfficeEditableSessionState) => void): () => void
  getAgentTools(): readonly OfficeAgentToolDefinition[]
  applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    options?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult>
  acceptProposal(proposalId: string): boolean
  rejectProposal(proposalId: string): boolean
  acceptAllProposals(batchId?: string): number
  rejectAllProposals(batchId?: string): number
  undo(): boolean
  redo(): boolean
  toBytes(options?: OfficeExportBytesOptions): Promise<Uint8Array>
  saveToLocal(options?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult>
  getDocumentRevision?(): OfficeDocumentRevision | undefined
  dispose?(): Promise<void> | void
}

export interface OfficeAgentToolCallValidationResult {
  ok: boolean
  errors: readonly string[]
}

export interface OfficeProposalStore {
  getAll(): readonly OfficeEditProposal[]
  getPending(): readonly OfficeEditProposal[]
  getById(proposalId: string): OfficeEditProposal | undefined
  getByBatch(batchId: string): readonly OfficeEditProposal[]
  add(proposal: OfficeEditProposal): OfficeEditProposal
  addMany(proposals: readonly OfficeEditProposal[]): readonly OfficeEditProposal[]
  accept(proposalId: string): boolean
  reject(proposalId: string): boolean
  acceptAll(batchId?: string): number
  rejectAll(batchId?: string): number
  remove(proposalId: string): boolean
  clear(batchId?: string): number
  subscribe(listener: (proposals: readonly OfficeEditProposal[]) => void): () => void
}

let fallbackIdCounter = 0

function isPlainRecord(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === "object" && !Array.isArray(value)
}

function isProposalStatus(value: unknown): value is OfficeProposalStatus {
  return value === "pending" || value === "accepted" || value === "rejected"
}

function cloneProposal(proposal: OfficeEditProposal): OfficeEditProposal {
  const cloned: OfficeEditProposal = {
    id: proposal.id,
    batchId: proposal.batchId,
    format: proposal.format,
    status: proposal.status,
    summary: proposal.summary,
    author: proposal.author,
    createdAt: proposal.createdAt,
    ...(proposal.target === undefined ? {} : { target: proposal.target }),
    ...(proposal.beforePreview === undefined ? {} : { beforePreview: proposal.beforePreview }),
    ...(proposal.afterPreview === undefined ? {} : { afterPreview: proposal.afterPreview }),
    ...(proposal.metadata === undefined ? {} : { metadata: Object.freeze({ ...proposal.metadata }) }),
  }
  return Object.freeze(cloned)
}

function assertValidProposal(proposal: OfficeEditProposal): void {
  if (!proposal || typeof proposal !== "object") {
    throw new TypeError("proposal must be an object")
  }
  if (typeof proposal.id !== "string" || !proposal.id.trim()) {
    throw new TypeError("proposal.id must be a non-empty string")
  }
  if (typeof proposal.batchId !== "string" || !proposal.batchId.trim()) {
    throw new TypeError("proposal.batchId must be a non-empty string")
  }
  if (
    proposal.format !== "docx" &&
    proposal.format !== "xlsx" &&
    proposal.format !== "pptx" &&
    proposal.format !== "pdf" &&
    proposal.format !== "ofd"
  ) {
    throw new RangeError(`unsupported proposal format: ${String(proposal.format)}`)
  }
  if (!isProposalStatus(proposal.status)) {
    throw new RangeError(`unsupported proposal status: ${String(proposal.status)}`)
  }
  if (typeof proposal.summary !== "string" || !proposal.summary.trim()) {
    throw new TypeError("proposal.summary must be a non-empty string")
  }
  if (typeof proposal.author !== "string" || !proposal.author.trim()) {
    throw new TypeError("proposal.author must be a non-empty string")
  }
  if (typeof proposal.createdAt !== "string" || !proposal.createdAt.trim()) {
    throw new TypeError("proposal.createdAt must be a non-empty string")
  }
}

export function createOfficeTransactionId(prefix = "txn"): string {
  const normalizedPrefix = prefix.trim()
  if (!normalizedPrefix) {
    throw new TypeError("transaction id prefix must not be empty")
  }
  if (typeof globalThis.crypto?.randomUUID === "function") {
    return `${normalizedPrefix}_${globalThis.crypto.randomUUID()}`
  }
  fallbackIdCounter += 1
  const timePart = Date.now().toString(36)
  const counterPart = fallbackIdCounter.toString(36)
  const randomPart = Math.floor(Math.random() * 0xffffffff).toString(16).padStart(8, "0")
  return `${normalizedPrefix}_${timePart}_${counterPart}_${randomPart}`
}

export function formatOfficeEditableSessionError(
  error: unknown,
  fallback = "Office editable session operation failed",
): string {
  if (error instanceof Error) {
    const message = error.message.trim()
    return message || fallback
  }
  if (typeof error === "string") {
    const message = error.trim()
    return message || fallback
  }
  if (error && typeof error === "object" && "message" in error && typeof error.message === "string") {
    const message = error.message.trim()
    return message || fallback
  }
  return fallback
}

export function createOfficeProposalStore(
  initialProposals: readonly OfficeEditProposal[] = [],
): OfficeProposalStore {
  const entries = new Map<string, OfficeEditProposal>()
  const listeners = new Set<(proposals: readonly OfficeEditProposal[]) => void>()

  for (const proposal of initialProposals) {
    assertValidProposal(proposal)
    if (entries.has(proposal.id)) {
      throw new TypeError(`duplicate proposal id: ${proposal.id}`)
    }
    entries.set(proposal.id, cloneProposal(proposal))
  }

  function snapshotAll(): readonly OfficeEditProposal[] {
    return Array.from(entries.values())
  }

  function emit(): void {
    if (listeners.size === 0) return
    const snapshot = snapshotAll()
    for (const listener of [...listeners]) {
      listener(snapshot)
    }
  }

  function transitionOne(proposalId: string, targetStatus: "accepted" | "rejected"): boolean {
    const current = entries.get(proposalId)
    if (!current || current.status !== "pending") return false
    entries.set(proposalId, cloneProposal({ ...current, status: targetStatus }))
    emit()
    return true
  }

  function transitionAll(targetStatus: "accepted" | "rejected", batchId?: string): number {
    let changed = 0
    for (const [id, current] of entries) {
      if (current.status !== "pending") continue
      if (batchId !== undefined && current.batchId !== batchId) continue
      entries.set(id, cloneProposal({ ...current, status: targetStatus }))
      changed += 1
    }
    if (changed > 0) emit()
    return changed
  }

  return {
    getAll: snapshotAll,
    getPending() {
      const pending: OfficeEditProposal[] = []
      for (const proposal of entries.values()) {
        if (proposal.status === "pending") pending.push(proposal)
      }
      return pending
    },
    getById(proposalId: string) {
      return entries.get(proposalId)
    },
    getByBatch(batchId: string) {
      const matched: OfficeEditProposal[] = []
      for (const proposal of entries.values()) {
        if (proposal.batchId === batchId) matched.push(proposal)
      }
      return matched
    },
    add(proposal: OfficeEditProposal) {
      assertValidProposal(proposal)
      if (entries.has(proposal.id)) {
        throw new TypeError(`duplicate proposal id: ${proposal.id}`)
      }
      const stored = cloneProposal(proposal)
      entries.set(stored.id, stored)
      emit()
      return stored
    },
    addMany(proposals: readonly OfficeEditProposal[]) {
      const stagedIds = new Set<string>()
      const staged: OfficeEditProposal[] = []
      for (const proposal of proposals) {
        assertValidProposal(proposal)
        if (entries.has(proposal.id) || stagedIds.has(proposal.id)) {
          throw new TypeError(`duplicate proposal id: ${proposal.id}`)
        }
        stagedIds.add(proposal.id)
        staged.push(cloneProposal(proposal))
      }
      if (staged.length === 0) return []
      for (const proposal of staged) {
        entries.set(proposal.id, proposal)
      }
      emit()
      return staged
    },
    accept(proposalId: string) {
      return transitionOne(proposalId, "accepted")
    },
    reject(proposalId: string) {
      return transitionOne(proposalId, "rejected")
    },
    acceptAll(batchId?: string) {
      return transitionAll("accepted", batchId)
    },
    rejectAll(batchId?: string) {
      return transitionAll("rejected", batchId)
    },
    remove(proposalId: string) {
      const deleted = entries.delete(proposalId)
      if (deleted) emit()
      return deleted
    },
    clear(batchId?: string) {
      if (batchId === undefined) {
        const count = entries.size
        if (count === 0) return 0
        entries.clear()
        emit()
        return count
      }
      let removed = 0
      for (const [id, current] of entries) {
        if (current.batchId !== batchId) continue
        entries.delete(id)
        removed += 1
      }
      if (removed > 0) emit()
      return removed
    },
    subscribe(listener: (proposals: readonly OfficeEditProposal[]) => void) {
      listeners.add(listener)
      return () => {
        listeners.delete(listener)
      }
    },
  }
}

function describeRuntimeType(value: unknown): string {
  if (value === null) return "null"
  if (Array.isArray(value)) return "array"
  if (typeof value === "number" && !Number.isFinite(value)) return "non-finite number"
  return typeof value
}

function matchesSchemaType(value: unknown, expected: string): boolean {
  switch (expected) {
    case "string":
      return typeof value === "string"
    case "number":
      return typeof value === "number" && Number.isFinite(value)
    case "integer":
      return typeof value === "number" && Number.isInteger(value)
    case "boolean":
      return typeof value === "boolean"
    case "array":
      return Array.isArray(value)
    case "object":
      return isPlainRecord(value)
    case "null":
      return value === null
    default:
      return true
  }
}

export function validateOfficeAgentToolCall(
  definition: OfficeAgentToolDefinition,
  call: OfficeAgentToolCall,
): OfficeAgentToolCallValidationResult {
  const errors: string[] = []
  if (!call || typeof call !== "object") {
    return { ok: false, errors: ["tool call must be an object"] }
  }
  if (call.tool !== definition.name) {
    errors.push(`tool name mismatch: expected "${definition.name}", received "${String(call.tool)}"`)
  }
  if (!isPlainRecord(call.args)) {
    errors.push("tool call args must be a plain object")
    return { ok: false, errors }
  }

  const schema = definition.parameters
  if (schema.required) {
    for (const key of schema.required) {
      if (!Object.prototype.hasOwnProperty.call(call.args, key) || call.args[key] === undefined) {
        errors.push(`missing required parameter "${key}"`)
      }
    }
  }

  if (schema.additionalProperties === false) {
    for (const key of Object.keys(call.args)) {
      if (!Object.prototype.hasOwnProperty.call(schema.properties, key)) {
        errors.push(`unexpected parameter "${key}"`)
      }
    }
  }

  for (const [key, value] of Object.entries(call.args)) {
    if (value === undefined) continue
    if (!Object.prototype.hasOwnProperty.call(schema.properties, key)) continue
    const propSchema = schema.properties[key]
    if (!isPlainRecord(propSchema)) continue

    if (Array.isArray(propSchema.enum)) {
      const allowed = propSchema.enum.some((entry) => Object.is(entry, value))
      if (!allowed) {
        errors.push(`parameter "${key}" must be one of ${JSON.stringify(propSchema.enum)}`)
        continue
      }
    }

    const declaredType = propSchema.type
    if (typeof declaredType === "string") {
      if (!matchesSchemaType(value, declaredType)) {
        errors.push(`parameter "${key}" expected ${declaredType} but received ${describeRuntimeType(value)}`)
        continue
      }
    } else if (Array.isArray(declaredType)) {
      const stringTypes = declaredType.filter((item): item is string => typeof item === "string")
      if (stringTypes.length > 0 && !stringTypes.some((item) => matchesSchemaType(value, item))) {
        errors.push(`parameter "${key}" expected ${stringTypes.join(" | ")} but received ${describeRuntimeType(value)}`)
        continue
      }
    }

    if (typeof value === "string") {
      if (typeof propSchema.minLength === "number" && value.length < propSchema.minLength) {
        errors.push(`parameter "${key}" length must be >= ${propSchema.minLength}`)
      }
      if (typeof propSchema.maxLength === "number" && value.length > propSchema.maxLength) {
        errors.push(`parameter "${key}" length must be <= ${propSchema.maxLength}`)
      }
    }

    if (typeof value === "number" && Number.isFinite(value)) {
      if (typeof propSchema.minimum === "number" && value < propSchema.minimum) {
        errors.push(`parameter "${key}" must be >= ${propSchema.minimum}`)
      }
      if (typeof propSchema.maximum === "number" && value > propSchema.maximum) {
        errors.push(`parameter "${key}" must be <= ${propSchema.maximum}`)
      }
    }

    if (Array.isArray(value)) {
      if (typeof propSchema.minItems === "number" && value.length < propSchema.minItems) {
        errors.push(`parameter "${key}" item count must be >= ${propSchema.minItems}`)
      }
      if (typeof propSchema.maxItems === "number" && value.length > propSchema.maxItems) {
        errors.push(`parameter "${key}" item count must be <= ${propSchema.maxItems}`)
      }
    }
  }

  return { ok: errors.length === 0, errors }
}

interface WritableStreamLike {
  write(data: Uint8Array): Promise<void>
  close(): Promise<void>
  abort?(): Promise<void>
}

interface FileSystemWritableHandleLike {
  name?: string
  createWritable(): Promise<WritableStreamLike>
}

interface AnchorElementLike {
  href: string
  download: string
  rel?: string
  style?: { display?: string }
  click?(): void
  remove?(): void
}

interface DocumentLike {
  createElement(tag: string): AnchorElementLike
  body?: {
    appendChild?(node: unknown): unknown
    removeChild?(node: unknown): unknown
  } | null
}

function createAbortError(): Error {
  if (typeof globalThis.DOMException === "function") {
    return new globalThis.DOMException("The save operation was aborted.", "AbortError")
  }
  const error = new Error("The save operation was aborted.")
  error.name = "AbortError"
  return error
}

function isAbortError(error: unknown): boolean {
  return error !== null && typeof error === "object" && "name" in error && error.name === "AbortError"
}

/**
 * Returns `true` when an error represents an aborted/cancelled save operation
 * (for example, `AbortError` from `AbortSignal` or `showSaveFilePicker`).
 */
export function isOfficeSaveCancelledError(error: unknown): boolean {
  return isAbortError(error)
}

function isNativeFunction(value: unknown): boolean {
  if (typeof value !== "function") return false
  try {
    return /\{\s*\[native code\]\s*\}/u.test(Function.prototype.toString.call(value))
  } catch {
    return false
  }
}

function isAutomatedBrowser(): boolean {
  const nav = (globalThis as { navigator?: { webdriver?: boolean } }).navigator
  return Boolean(nav && nav.webdriver === true)
}

async function invokeSaveFilePicker(
  picker: (pickerOptions?: { suggestedName?: string }) => Promise<unknown>,
  fileName: string,
  options: { signal?: AbortSignal; timeoutMs?: number },
): Promise<unknown> {
  const timeoutMs =
    typeof options.timeoutMs === "number" && Number.isFinite(options.timeoutMs) && options.timeoutMs > 0
      ? options.timeoutMs
      : undefined
  const signal = options.signal

  if (timeoutMs === undefined && !signal) {
    return picker({ suggestedName: fileName })
  }

  return new Promise<unknown>((resolve, reject) => {
    let settled = false
    let timer: ReturnType<typeof setTimeout> | undefined

    const cleanup = () => {
      if (timer !== undefined) {
        clearTimeout(timer)
        timer = undefined
      }
      if (signal) {
        signal.removeEventListener("abort", onAbort)
      }
    }

    const onAbort = () => {
      if (settled) return
      settled = true
      cleanup()
      reject(createAbortError())
    }

    if (signal) {
      if (signal.aborted) {
        onAbort()
        return
      }
      signal.addEventListener("abort", onAbort, { once: true })
    }

    if (timeoutMs !== undefined) {
      timer = setTimeout(() => {
        if (settled) return
        settled = true
        cleanup()
        reject(new Error("Save file picker timed out."))
      }, timeoutMs)
    }

    Promise.resolve()
      .then(() => picker({ suggestedName: fileName }))
      .then(
        (value) => {
          if (settled) return
          settled = true
          cleanup()
          resolve(value)
        },
        (error) => {
          if (settled) return
          settled = true
          cleanup()
          reject(error)
        },
      )
  })
}

function isWritableFileHandle(value: unknown): value is FileSystemWritableHandleLike {
  return (
    value !== null &&
    typeof value === "object" &&
    "createWritable" in value &&
    typeof (value as { createWritable?: unknown }).createWritable === "function"
  )
}

function copyToStandaloneBytes(bytes: Uint8Array): Uint8Array<ArrayBuffer> {
  const buffer = new ArrayBuffer(bytes.byteLength)
  const view = new Uint8Array(buffer)
  view.set(bytes)
  return view
}

async function writeToFileHandle(
  handle: FileSystemWritableHandleLike,
  payload: Uint8Array<ArrayBuffer>,
  signal?: AbortSignal,
): Promise<void> {
  if (signal?.aborted) throw createAbortError()
  const writable = await handle.createWritable()
  if (signal?.aborted) {
    if (typeof writable.abort === "function") {
      try {
        await writable.abort()
      } catch {
        // Ignore cleanup failures after abort.
      }
    }
    throw createAbortError()
  }
  await writable.write(payload)
  await writable.close()
}

export async function saveBytesToLocal(
  bytes: Uint8Array,
  options: OfficeSaveLocalOptions = {},
): Promise<OfficeSaveLocalResult> {
  if (options.signal?.aborted) {
    throw createAbortError()
  }
  const fileName = options.fileName?.trim() || "document"
  const mimeType = options.mimeType?.trim() || "application/octet-stream"
  const preferFileSystemAccess = options.preferFileSystemAccess !== false
  const byteLength = bytes.byteLength
  const payload = copyToStandaloneBytes(bytes)

  if (isWritableFileHandle(options.fileHandle)) {
    await writeToFileHandle(options.fileHandle, payload, options.signal)
    const handleName = typeof options.fileHandle.name === "string" && options.fileHandle.name.trim()
      ? options.fileHandle.name.trim()
      : fileName
    return { method: "file-system-access", byteLength, fileName: handleName }
  }

  if (preferFileSystemAccess) {
    const picker = (globalThis as {
      showSaveFilePicker?: (pickerOptions?: { suggestedName?: string }) => Promise<unknown>
    }).showSaveFilePicker
    const skipAutomatedNativePicker =
      options.fallbackOnAbort !== false &&
      isAutomatedBrowser() &&
      isNativeFunction(picker)
    if (typeof picker === "function" && !skipAutomatedNativePicker) {
      try {
        const picked = await invokeSaveFilePicker(picker, fileName, {
          signal: options.signal,
          timeoutMs: options.pickerTimeoutMs,
        })
        if (options.signal?.aborted) {
          throw createAbortError()
        }
        if (isWritableFileHandle(picked)) {
          await writeToFileHandle(picked, payload, options.signal)
          const handleName = typeof picked.name === "string" && picked.name.trim()
            ? picked.name.trim()
            : fileName
          return { method: "file-system-access", byteLength, fileName: handleName }
        }
      } catch (error) {
        if (options.signal?.aborted) throw createAbortError()
        if (isAbortError(error) && options.fallbackOnAbort !== true) throw error
        // Fall through to download-link / headless-noop if picker is unavailable, timed out, denied, or aborted with fallback enabled.
      }
    }
  }

  const scope = globalThis as {
    document?: DocumentLike
    URL?: {
      createObjectURL?: (blob: unknown) => string
      revokeObjectURL?: (url: string) => void
    }
    Blob?: new (parts: unknown[], options?: { type?: string }) => unknown
  }

  if (
    scope.document &&
    typeof scope.document.createElement === "function" &&
    scope.URL &&
    typeof scope.URL.createObjectURL === "function" &&
    typeof scope.URL.revokeObjectURL === "function" &&
    typeof scope.Blob === "function"
  ) {
    if (options.signal?.aborted) {
      throw createAbortError()
    }
    const blob = new scope.Blob([payload], { type: mimeType })
    const objectUrl = scope.URL.createObjectURL(blob)
    const anchor = scope.document.createElement("a")
    let appended = false
    try {
      anchor.href = objectUrl
      anchor.download = fileName
      anchor.rel = "noopener"
      if (anchor.style) {
        anchor.style.display = "none"
      }
      if (scope.document.body && typeof scope.document.body.appendChild === "function") {
        scope.document.body.appendChild(anchor)
        appended = true
      }
      if (typeof anchor.click === "function") {
        anchor.click()
      }
    } finally {
      if (typeof anchor.remove === "function") {
        anchor.remove()
      } else if (appended && scope.document.body && typeof scope.document.body.removeChild === "function") {
        scope.document.body.removeChild(anchor)
      }
      scope.URL.revokeObjectURL(objectUrl)
    }
    return { method: "download-link", byteLength, fileName }
  }

  return { method: "headless-noop", byteLength, fileName }
}

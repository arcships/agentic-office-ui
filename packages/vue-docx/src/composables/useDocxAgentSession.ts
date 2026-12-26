import { computed, getCurrentScope, ref, shallowRef, watch, type ComputedRef, type Ref, type ShallowRef } from "vue"
import {
  createOfficeProposalStore,
  createOfficeTransactionId,
  officeMessagesEn,
  saveBytesToLocal,
  validateOfficeAgentToolCall,
  type OfficeAgentToolCall,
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
  type OfficeObjectReference,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction"
import {
  DOCX_AGENT_TOOLS,
  applyTrackedChangeDecision,
  cloneDocModel,
  cloneDocModelShallow,
  collectTrackedChangesFromModel,
  deleteDocumentComment,
  executeDocxAgentToolCall,
  exportDocxBytePreserving,
  shiftDocumentSectionStartNodeIndexes,
  type DocModel,
  type DocNode,
  type DocxAgentToolMutationMeta,
  type DocxEditorController,
  type DocxTrackedChange,
  type OoxmlPackage,
} from "@arcships/docx-core"
import { getDocxControllerAgentHooks } from "./docx-agent-internal"

const DOCX_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
const DEFAULT_DOCX_FILE_NAME = "document.docx"

export type DocxSourceBytesInput =
  | Uint8Array
  | ArrayBuffer
  | (() => Uint8Array | ArrayBuffer | undefined)

export interface UseDocxAgentSessionOptions {
  /** Original `.docx` bytes used for dirty-block byte-preserving export. */
  sourceBytes?: DocxSourceBytesInput
  /** Optional base package used when falling back to full serialization. */
  basePackage?: OoxmlPackage | (() => OoxmlPackage | undefined)
  /** Document identifier embedded in generated `OfficeObjectReference` targets. */
  documentId?: string
  /** Default filename used by `saveToLocal`. */
  fileName?: string
  /** Sniffed source format (e.g. `"wps"`, `"doc"`, `"rtf"`, `"mhtml"`, `"odt"`). */
  sourceFormat?: string
  /** Target export format; always `"docx"` for the DOCX family. */
  defaultExportFormat?: "docx"
  /** True when the document was converted into an editable starter `.docx` package. */
  isConvertedFromLegacy?: boolean
  /** Default apply mode for `applyAgentTransaction`. Defaults to `"review"`. */
  defaultMode?: OfficeEditApplyMode
  /** Default author stamped on tracked changes and comments. Defaults to `"agent"`. */
  defaultAuthor?: string
  /** Default initials stamped on comments. */
  defaultInitials?: string
  /** Optional clock callback for deterministic timestamps in tests/exports. */
  clock?: () => Date
  /** Maximum session undo stack depth. Defaults to `50`. */
  maxUndoEntries?: number
  /** Optional callback to push updated `DocModel` back into a host editor ref. */
  setModel?: (nextModel: DocModel) => void
  /** Optional observer fired after every model change performed by the session. */
  onModelChange?: (
    nextModel: DocModel,
    meta: { dirtyNodeIndexes: readonly number[]; structuralChange: boolean },
  ) => void
}

export interface DocxAgentSession extends OfficeEditableSession<"docx"> {
  readonly model: ShallowRef<DocModel>
  readonly trackedChanges: ComputedRef<readonly DocxTrackedChange[]>
  readonly proposals: ShallowRef<readonly OfficeEditProposal[]>
  readonly pendingProposals: ComputedRef<readonly OfficeEditProposal[]>
  readonly lastBatchId: Readonly<Ref<string | null>>
  readonly state: ComputedRef<OfficeEditableSessionState>
  readonly dirtyNodeIndexes: Readonly<Ref<readonly number[]>>
  getDirtyNodeIndexes(): readonly number[]
  getDocumentRevision(): OfficeDocumentRevision & { format: "docx" }
  markClean(): void
  syncFromController(): void
  clearProposals(batchId?: string): number
}

interface ProposalRollbackRecord {
  proposalId: string
  tool: string
  rollbackKind: DocxAgentToolMutationMeta["rollbackKind"]
  revisionIds: string[]
  targetNodeIndex?: number
  insertedRowIndex?: number
  commentId?: number
  structuralChange: boolean
  requiresPackageFallback: boolean
  beforeNodeSnapshot?: DocNode
  beforeDirtyNodes: number[]
  beforeModelSnapshot?: DocModel
}

interface SessionUndoEntry {
  kind: "session" | "controller"
  beforeModel: DocModel
  afterModel: DocModel
  beforeDirty: number[]
  afterDirty: number[]
  beforeStructural: boolean
  afterStructural: boolean
  beforePackageFallback: boolean
  afterPackageFallback: boolean
  beforeProposals: readonly OfficeEditProposal[]
  afterProposals: readonly OfficeEditProposal[]
  beforeRollbackTargets: ReadonlyArray<readonly [string, number | undefined]>
  afterRollbackTargets: ReadonlyArray<readonly [string, number | undefined]>
}

function ensureDocxFileName(fileName: string | undefined): string {
  const trimmed = fileName?.trim()
  if (!trimmed) return DEFAULT_DOCX_FILE_NAME
  const match = /\.([^./\\]+)$/.exec(trimmed)
  if (!match) return `${trimmed}.docx`
  const ext = match[1]!.toLowerCase()
  if (ext === "docx" || ext === "docm" || ext === "dotx" || ext === "dotm") {
    return trimmed
  }
  return `${trimmed.slice(0, -(ext.length + 1))}.docx`
}

function isZipBytes(bytes: Uint8Array | undefined): boolean {
  return Boolean(
    bytes &&
    bytes.byteLength >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04,
  )
}

function resolveSourceBytes(input: DocxSourceBytesInput | undefined): Uint8Array | undefined {
  if (!input) return undefined
  const raw = typeof input === "function" ? input() : input
  if (!raw) return undefined
  return raw instanceof Uint8Array ? raw : new Uint8Array(raw)
}

function resolveBasePackage(
  input: OoxmlPackage | (() => OoxmlPackage | undefined) | undefined,
): OoxmlPackage | undefined {
  if (!input) return undefined
  return typeof input === "function" ? input() : input
}

function buildDocxObjectReference(options: {
  documentId: string
  revision: string
  proposalId: string
  nodeIndex: number
  nodeType: "paragraph" | "table"
}): OfficeObjectReference {
  const exactReliability = {
    semantic: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    boundary: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    hierarchy: { level: "exact" as const, score: 1, reasonCodes: [] as const },
    relocation: { level: "likely" as const, reasonCodes: ["docx.structural-path"] as const },
  }
  return {
    schemaVersion: 1,
    referenceId: `ref_${options.proposalId}`,
    document: {
      format: "docx",
      documentId: options.documentId,
      revision: options.revision,
    },
    kind: options.nodeType,
    source: "native",
    locator: {
      type: "format",
      format: "docx",
      value: {
        kind: "structure",
        part: { kind: "body" },
        path: [{ kind: options.nodeType, index: options.nodeIndex }],
      },
    },
    reliability: exactReliability,
  }
}

export function useDocxAgentSession(
  controller: DocxEditorController,
  options: UseDocxAgentSessionOptions = {},
): DocxAgentSession {
  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review"
  const defaultAuthor = options.defaultAuthor?.trim() || "agent"
  const maxUndoEntries = Math.max(1, options.maxUndoEntries ?? 50)
  const nowIso = (): string => (options.clock ? options.clock() : new Date()).toISOString()

  const proposalStore = createOfficeProposalStore()
  const rollbackById = new Map<string, ProposalRollbackRecord>()
  const controllerHooks = getDocxControllerAgentHooks(controller)
  const modelRef = shallowRef<DocModel>(controller.model)
  let lastObservedControllerModel: DocModel = controller.model
  const proposals = shallowRef<readonly OfficeEditProposal[]>(proposalStore.getAll())
  const lastBatchId = ref<string | null>(null)
  const dirtyNodes = ref<readonly number[]>([])
  const stateListeners = new Set<(state: OfficeEditableSessionState) => void>()

  const dirtySet = new Set<number>()
  const undoStack: SessionUndoEntry[] = []
  const redoStack: SessionUndoEntry[] = []
  let hasStructuralChange = false
  let requiresPackageFallback = false
  let isDirtyFlag = controller.isDirty === true
  let revisionCounter = 0

  function snapshotRollbackTargets(): Array<readonly [string, number | undefined]> {
    return [...rollbackById.entries()].map(([id, rec]) => [id, rec.targetNodeIndex] as const)
  }

  function restoreRollbackTargets(
    snapshot: ReadonlyArray<readonly [string, number | undefined]>,
  ): void {
    for (const [id, targetIdx] of snapshot) {
      const rec = rollbackById.get(id)
      if (rec) rec.targetNodeIndex = targetIdx
    }
  }

  function shiftTrackedIndexesOnInsert(insertedIndex: number, excludeProposalId?: string): void {
    const shiftedDirty: number[] = []
    for (const idx of dirtySet) {
      shiftedDirty.push(idx >= insertedIndex ? idx + 1 : idx)
    }
    dirtySet.clear()
    for (const idx of shiftedDirty) dirtySet.add(idx)

    for (const [id, rec] of rollbackById) {
      if (id === excludeProposalId) continue
      if (rec.targetNodeIndex !== undefined && rec.targetNodeIndex >= insertedIndex) {
        rec.targetNodeIndex += 1
      }
    }
  }

  function shiftTrackedIndexesOnRemove(removedIndex: number, excludeProposalId?: string): void {
    const shiftedDirty: number[] = []
    for (const idx of dirtySet) {
      if (idx === removedIndex) continue
      shiftedDirty.push(idx > removedIndex ? idx - 1 : idx)
    }
    dirtySet.clear()
    for (const idx of shiftedDirty) dirtySet.add(idx)

    for (const [id, rec] of rollbackById) {
      if (id === excludeProposalId) continue
      if (rec.targetNodeIndex !== undefined && rec.targetNodeIndex > removedIndex) {
        rec.targetNodeIndex -= 1
      }
    }
  }

  function pushModelToHost(nextModel: DocModel): void {
    controllerHooks?.replaceModel(nextModel)
    options.setModel?.(nextModel)
    lastObservedControllerModel = controller.model
  }

  let isApplyingControllerHistory = false

  function recordExternalDirtyNodes(previousModel: DocModel, nextModel: DocModel): void {
    isDirtyFlag = true
    if (previousModel.nodes.length !== nextModel.nodes.length) {
      hasStructuralChange = true
      requiresPackageFallback = true
      return
    }
    for (let i = 0; i < nextModel.nodes.length; i += 1) {
      if (nextModel.nodes[i] !== previousModel.nodes[i]) {
        dirtySet.add(i)
      }
    }
    syncDirtyRef()
  }

  function recordControllerEdit(previousModel: DocModel, nextModel: DocModel): void {
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    recordExternalDirtyNodes(previousModel, nextModel)
    const afterDirty = [...dirtySet]
    const top = undoStack[undoStack.length - 1]
    // Keep one controller marker for consecutive manual edits (such as a
    // typing burst coalesced by DocxEditor's history stack). When `undo()` runs,
    // we step `controller.undo()` and keep the marker until `controller.model`
    // reaches `top.beforeModel`.
    if (top && top.kind === "controller") {
      top.afterModel = nextModel
      top.afterDirty = afterDirty
      top.afterStructural = hasStructuralChange
      top.afterPackageFallback = requiresPackageFallback
      top.afterProposals = proposalStore.getAll()
      top.afterRollbackTargets = snapshotRollbackTargets()
      redoStack.length = 0
    } else {
      const snapshotProposals = proposalStore.getAll()
      const snapshotTargets = snapshotRollbackTargets()
      pushUndoEntry({
        kind: "controller",
        beforeModel: previousModel,
        afterModel: nextModel,
        beforeDirty,
        afterDirty,
        beforeStructural,
        afterStructural: hasStructuralChange,
        beforePackageFallback,
        afterPackageFallback: requiresPackageFallback,
        beforeProposals: snapshotProposals,
        afterProposals: snapshotProposals,
        beforeRollbackTargets: snapshotTargets,
        afterRollbackTargets: snapshotTargets,
      })
    }
    modelRef.value = nextModel
    revisionCounter += 1
  }

  function syncExternalModelIfChanged(): boolean {
    if (isApplyingControllerHistory) return false
    const currentControllerModel = controller.model
    if (currentControllerModel !== lastObservedControllerModel) {
      const previousModel = lastObservedControllerModel
      lastObservedControllerModel = currentControllerModel
      if (currentControllerModel !== modelRef.value) {
        recordControllerEdit(previousModel, currentControllerModel)
        return true
      }
    }
    return false
  }

  if (getCurrentScope()) {
    watch(
      () => controller.model,
      (nextControllerModel) => {
        if (isApplyingControllerHistory) return
        if (nextControllerModel === lastObservedControllerModel) return
        const previousModel = lastObservedControllerModel
        lastObservedControllerModel = nextControllerModel
        if (nextControllerModel !== modelRef.value) {
          recordControllerEdit(previousModel, nextControllerModel)
          emitState()
        }
      },
    )
  }

  const toolDefinitions: readonly OfficeAgentToolDefinition[] = DOCX_AGENT_TOOLS
  const toolByName = new Map<string, OfficeAgentToolDefinition>(
    toolDefinitions.map((def) => [def.name, def]),
  )

  function getDocumentId(): string {
    return options.documentId?.trim() || controller.fileName || DEFAULT_DOCX_FILE_NAME
  }

  function getDocumentRevision(): OfficeDocumentRevision & { format: "docx" } {
    return {
      format: "docx",
      documentId: getDocumentId(),
      revision: String(revisionCounter),
    }
  }

  function syncDirtyRef(): void {
    dirtyNodes.value = [...dirtySet].sort((a, b) => a - b)
  }

  function resolveSourceFormat(): string | undefined {
    return options.sourceFormat ?? modelRef.value.metadata?.sourceFormat
  }

  function resolveIsConvertedFromLegacy(): boolean | undefined {
    return options.isConvertedFromLegacy ?? modelRef.value.metadata?.isConvertedFromLegacy
  }

  function resolveDefaultExportFormat(): "docx" {
    return options.defaultExportFormat ?? modelRef.value.metadata?.defaultExportFormat ?? "docx"
  }

  function buildState(): OfficeEditableSessionState {
    const sourceFormat = resolveSourceFormat()
    const isConvertedFromLegacy = resolveIsConvertedFromLegacy()
    return {
      format: "docx",
      ...(sourceFormat !== undefined ? { sourceFormat } : {}),
      defaultExportFormat: resolveDefaultExportFormat(),
      ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
      isDirty: isDirtyFlag || controller.isDirty === true || dirtySet.size > 0,
      canUndo: undoStack.length > 0 || controller.canUndo === true,
      canRedo: redoStack.length > 0 || controller.canRedo === true,
      pendingProposals: proposalStore.getPending(),
    }
  }

  function emitState(): void {
    const snapshot = buildState()
    for (const listener of [...stateListeners]) {
      try {
        listener(snapshot)
      } catch {
        // Isolate subscriber errors from session transitions.
      }
    }
  }

  function replaceProposalStoreSnapshot(nextProposals: readonly OfficeEditProposal[]): void {
    proposalStore.clear()
    if (nextProposals.length > 0) {
      proposalStore.addMany(nextProposals)
    }
    proposals.value = proposalStore.getAll()
  }

  function pushUndoEntry(entry: SessionUndoEntry): void {
    undoStack.push(entry)
    while (undoStack.length > maxUndoEntries) {
      undoStack.shift()
    }
    redoStack.length = 0
  }

  function applyModelState(
    nextModel: DocModel,
    meta: { dirtyNodeIndexes?: readonly number[]; structuralChange?: boolean; packageFallback?: boolean },
  ): void {
    modelRef.value = nextModel
    revisionCounter += 1
    isDirtyFlag = true
    if (meta.dirtyNodeIndexes) {
      for (const idx of meta.dirtyNodeIndexes) {
        if (Number.isInteger(idx) && idx >= 0) dirtySet.add(idx)
      }
    }
    if (meta.structuralChange) hasStructuralChange = true
    if (meta.packageFallback) requiresPackageFallback = true
    syncDirtyRef()
    pushModelToHost(nextModel)
    options.onModelChange?.(nextModel, {
      dirtyNodeIndexes: dirtyNodes.value,
      structuralChange: hasStructuralChange,
    })
  }

  function otherPendingProposalTouchesNode(excludeId: string, nodeIndex: number): boolean {
    for (const prop of proposalStore.getPending()) {
      if (prop.id === excludeId) continue
      const rec = rollbackById.get(prop.id)
      if (!rec) continue
      if (rec.targetNodeIndex === nodeIndex) return true
    }
    return false
  }

  function otherAcceptedProposalTouchesNode(excludeId: string, nodeIndex: number): boolean {
    for (const prop of proposalStore.getAll()) {
      if (prop.id === excludeId || prop.status !== "accepted") continue
      const rec = rollbackById.get(prop.id)
      if (!rec) continue
      if (rec.targetNodeIndex === nodeIndex) return true
    }
    return false
  }

  function restoreNodeCleanIfIsolated(
    currentModel: DocModel,
    record: ProposalRollbackRecord,
  ): DocModel | undefined {
    const nodeIdx = record.targetNodeIndex
    if (nodeIdx === undefined || !record.beforeNodeSnapshot) return undefined
    if (hasStructuralChange) return undefined
    if (otherPendingProposalTouchesNode(record.proposalId, nodeIdx)) return undefined
    if (otherAcceptedProposalTouchesNode(record.proposalId, nodeIdx)) return undefined
    const next = cloneDocModelShallow(currentModel)
    next.nodes = [...currentModel.nodes]
    next.nodes[nodeIdx] = cloneDocModel({
      nodes: [record.beforeNodeSnapshot],
      metadata: currentModel.metadata,
    }).nodes[0]!
    if (!record.beforeDirtyNodes.includes(nodeIdx)) {
      dirtySet.delete(nodeIdx)
    }
    return next
  }

  function applySingleReject(currentModel: DocModel, proposalId: string): {
    model: DocModel
    changed: boolean
  } {
    const record = rollbackById.get(proposalId)
    if (!record) return { model: currentModel, changed: false }

    if (record.rollbackKind === "add-comment" && record.commentId !== undefined) {
      const next = deleteDocumentComment(currentModel, record.commentId)
      return { model: next ?? currentModel, changed: next !== undefined }
    }

    if (record.rollbackKind === "insert-paragraph" && record.targetNodeIndex !== undefined) {
      const idx = record.targetNodeIndex
      if (idx >= 0 && idx < currentModel.nodes.length && currentModel.nodes.length > 1) {
        const next = cloneDocModelShallow(currentModel)
        next.nodes = currentModel.nodes.filter((_, i) => i !== idx)
        shiftDocumentSectionStartNodeIndexes(next, idx + 1, -1)
        shiftTrackedIndexesOnRemove(idx, proposalId)
        return { model: next, changed: true }
      }
      if (record.beforeModelSnapshot) {
        return { model: cloneDocModel(record.beforeModelSnapshot), changed: true }
      }
      return { model: currentModel, changed: false }
    }

    // Try exact node snapshot restore first when this proposal is the sole edit on that node,
    // so byte-preserving export treats the paragraph/table as untouched again.
    if (
      record.rollbackKind === "inline-revision" ||
      record.rollbackKind === "delete-paragraph" ||
      record.rollbackKind === "format-range" ||
      record.rollbackKind === "insert-table-row" ||
      record.rollbackKind === "form-field" ||
      record.rollbackKind === "snapshot"
    ) {
      const restored = restoreNodeCleanIfIsolated(currentModel, record)
      if (restored) {
        return { model: restored, changed: true }
      }
    }

    if (
      record.rollbackKind === "insert-table-row" &&
      record.targetNodeIndex !== undefined &&
      record.insertedRowIndex !== undefined
    ) {
      const tbl = currentModel.nodes[record.targetNodeIndex]
      if (tbl?.type === "table" && tbl.rows[record.insertedRowIndex]) {
        const next = cloneDocModelShallow(currentModel)
        next.nodes = [...currentModel.nodes]
        const nextRows = tbl.rows.filter((_, i) => i !== record.insertedRowIndex)
        next.nodes[record.targetNodeIndex] = { ...tbl, rows: nextRows, sourceXml: undefined }
        return { model: next, changed: true }
      }
    }

    if (record.revisionIds.length > 0) {
      const decision = applyTrackedChangeDecision(currentModel, "reject", {
        changeIds: record.revisionIds,
      })
      if (decision.resolvedChangeIds.length > 0 && decision.unresolvedChangeIds.length === 0) {
        if (record.rollbackKind === "delete-paragraph" && record.targetNodeIndex !== undefined) {
          const node = decision.model.nodes[record.targetNodeIndex]
          if (node?.type === "paragraph" && node.paragraphMarkDeleted) {
            const next = cloneDocModelShallow(decision.model)
            next.nodes = [...decision.model.nodes]
            next.nodes[record.targetNodeIndex] = { ...node, paragraphMarkDeleted: undefined }
            return { model: next, changed: true }
          }
        }
        return { model: decision.model, changed: true }
      }
      if (record.beforeModelSnapshot) {
        return { model: cloneDocModel(record.beforeModelSnapshot), changed: true }
      }
      if (decision.resolvedChangeIds.length > 0) {
        return { model: decision.model, changed: true }
      }
    }

    if (record.beforeModelSnapshot) {
      return { model: cloneDocModel(record.beforeModelSnapshot), changed: true }
    }
    return { model: currentModel, changed: false }
  }

  function applySingleAccept(currentModel: DocModel, proposalId: string): {
    model: DocModel
    changed: boolean
  } {
    const record = rollbackById.get(proposalId)
    if (!record) return { model: currentModel, changed: false }

    let nextModel = currentModel
    let changed = false

    if (record.revisionIds.length > 0) {
      const decision = applyTrackedChangeDecision(nextModel, "accept", {
        changeIds: record.revisionIds,
      })
      if (decision.resolvedChangeIds.length > 0) {
        nextModel = decision.model
        changed = true
      }
    }

    if (record.rollbackKind === "delete-paragraph" && record.targetNodeIndex !== undefined) {
      const idx = record.targetNodeIndex
      const node = nextModel.nodes[idx]
      if (node?.type === "paragraph" && node.paragraphMarkDeleted) {
        if (nextModel.nodes.length > 1) {
          const updated = cloneDocModelShallow(nextModel)
          updated.nodes = nextModel.nodes.filter((_, i) => i !== idx)
          shiftDocumentSectionStartNodeIndexes(updated, idx + 1, -1)
          shiftTrackedIndexesOnRemove(idx, proposalId)
          hasStructuralChange = true
          requiresPackageFallback = true
          nextModel = updated
          changed = true
        } else {
          const updated = cloneDocModelShallow(nextModel)
          updated.nodes = [{ type: "paragraph", children: [{ type: "text", text: "" }] }]
          nextModel = updated
          changed = true
        }
      }
    }

    return { model: nextModel, changed }
  }

  proposalStore.subscribe((all) => {
    proposals.value = all
  })

  const pendingProposals = computed<readonly OfficeEditProposal[]>(() =>
    proposals.value.filter((p) => p.status === "pending"),
  )

  const trackedChanges = computed<readonly DocxTrackedChange[]>(() =>
    collectTrackedChangesFromModel(modelRef.value),
  )

  const state = computed<OfficeEditableSessionState>(() => {
    const sourceFormat = resolveSourceFormat()
    const isConvertedFromLegacy = resolveIsConvertedFromLegacy()
    return {
      format: "docx",
      ...(sourceFormat !== undefined ? { sourceFormat } : {}),
      defaultExportFormat: resolveDefaultExportFormat(),
      ...(isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy } : {}),
      isDirty: isDirtyFlag || controller.isDirty === true || dirtyNodes.value.length > 0,
      canUndo: undoStack.length > 0 || controller.canUndo === true,
      canRedo: redoStack.length > 0 || controller.canRedo === true,
      pendingProposals: pendingProposals.value,
    }
  })

  async function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    syncExternalModelIfChanged()
    const batchId = txn.id?.trim() || createOfficeTransactionId("txn")
    const mode: OfficeEditApplyMode = txnOptions?.mode ?? defaultMode
    const author = txnOptions?.author?.trim() || defaultAuthor
    const createdAt = nowIso()

    const beforeModel = modelRef.value
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    const beforeProposals = proposalStore.getAll()
    const beforeRollbackTargets = snapshotRollbackTargets()

    let workingModel = beforeModel
    const results: OfficeAgentToolCallResult[] = []
    const createdProposals: OfficeEditProposal[] = []
    const newDirtyIndexes: number[] = []
    let txnStructural = false
    let txnPackageFallback = false
    let appliedAny = false

    let localRevCounter = 0
    const nextRevisionId = (): number => {
      if (localRevCounter === 0) {
        let maxId = 1000
        for (const ch of collectTrackedChangesFromModel(workingModel)) {
          const match = /(\d+)$/.exec(ch.inlineAnchorId ?? "")
          if (match) {
            const val = Number.parseInt(match[1]!, 10)
            if (Number.isFinite(val) && val > maxId) maxId = val
          }
        }
        localRevCounter = maxId
      }
      localRevCounter += 1
      return localRevCounter
    }

    for (const call of txn.calls) {
      const def = toolByName.get(call.tool)
      if (!def) {
        results.push({
          tool: call.tool,
          ok: false,
          error: `Unknown DOCX agent tool: "${call.tool}"`,
        })
        continue
      }
      const baseValidation = validateOfficeAgentToolCall(def, call)
      if (!baseValidation.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: baseValidation.errors.join("; "),
        })
        continue
      }

      const preCallModel = workingModel
      const exec = executeDocxAgentToolCall(workingModel, call, {
        mode,
        author,
        initials: options.defaultInitials,
        date: createdAt,
        nextRevisionId,
      })

      if (!exec.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: exec.error ?? officeMessagesEn.common.chrome.error,
        })
        continue
      }

      let proposalId: string | undefined
      if (exec.mutation) {
        appliedAny = true
        workingModel = exec.model
        if (
          exec.mutation.rollbackKind === "insert-paragraph" &&
          exec.mutation.targetNodeIndex !== undefined
        ) {
          shiftTrackedIndexesOnInsert(exec.mutation.targetNodeIndex)
        } else if (
          exec.mutation.rollbackKind === "delete-paragraph" &&
          mode === "immediate" &&
          exec.mutation.targetNodeIndex !== undefined
        ) {
          shiftTrackedIndexesOnRemove(exec.mutation.targetNodeIndex)
        }
        for (const idx of exec.mutation.dirtyNodeIndexes) {
          newDirtyIndexes.push(idx)
        }
        if (exec.mutation.structuralChange) txnStructural = true
        if (exec.mutation.requiresPackageFallback) txnPackageFallback = true

        if (mode === "review") {
          proposalId = call.id?.trim() || createOfficeTransactionId("prop")
          const targetIdx = exec.mutation.targetNodeIndex
          const targetNode = targetIdx !== undefined ? workingModel.nodes[targetIdx] : undefined
          const targetRef =
            call.target ??
            (targetIdx !== undefined && targetNode
              ? buildDocxObjectReference({
                  documentId: getDocumentId(),
                  revision: String(revisionCounter + 1),
                  proposalId,
                  nodeIndex: targetIdx,
                  nodeType: targetNode.type,
                })
              : undefined)

          const proposal: OfficeEditProposal = {
            id: proposalId,
            batchId,
            format: "docx",
            status: "pending",
            summary:
              txn.description && txn.calls.length === 1
                ? txn.description
                : exec.mutation.summary,
            author,
            createdAt,
            ...(targetRef ? { target: targetRef } : {}),
            ...(exec.mutation.beforePreview !== undefined
              ? { beforePreview: exec.mutation.beforePreview }
              : {}),
            ...(exec.mutation.afterPreview !== undefined
              ? { afterPreview: exec.mutation.afterPreview }
              : {}),
            metadata: {
              tool: call.tool,
              revisionIds: [...exec.mutation.revisionIds],
              dirtyNodeIndexes: [...exec.mutation.dirtyNodeIndexes],
              structuralChange: exec.mutation.structuralChange,
              ...(exec.mutation.commentId !== undefined
                ? { commentId: exec.mutation.commentId }
                : {}),
              ...(targetIdx !== undefined ? { targetNodeIndex: targetIdx } : {}),
            },
          }
          createdProposals.push(proposal)
          rollbackById.set(proposalId, {
            proposalId,
            tool: call.tool,
            rollbackKind: exec.mutation.rollbackKind,
            revisionIds: [...exec.mutation.revisionIds],
            targetNodeIndex: exec.mutation.targetNodeIndex,
            insertedRowIndex: exec.mutation.insertedRowIndex,
            commentId: exec.mutation.commentId,
            structuralChange: exec.mutation.structuralChange,
            requiresPackageFallback: exec.mutation.requiresPackageFallback,
            beforeNodeSnapshot: exec.mutation.beforeNodeSnapshot,
            beforeDirtyNodes: [...beforeDirty],
            beforeModelSnapshot:
              exec.mutation.structuralChange || exec.mutation.rollbackKind === "snapshot"
                ? cloneDocModel(preCallModel)
                : undefined,
          })
        }
      }

      results.push({
        tool: call.tool,
        ok: true,
        ...(exec.data !== undefined ? { data: exec.data } : {}),
        ...(proposalId !== undefined ? { proposalId } : {}),
      })
    }

    lastBatchId.value = batchId

    if (createdProposals.length > 0) {
      proposalStore.addMany(createdProposals)
    }

    if (appliedAny) {
      applyModelState(workingModel, {
        dirtyNodeIndexes: newDirtyIndexes,
        structuralChange: txnStructural,
        packageFallback: txnPackageFallback,
      })
      pushUndoEntry({
        kind: "session",
        beforeModel,
        afterModel: workingModel,
        beforeDirty,
        afterDirty: [...dirtySet],
        beforeStructural,
        afterStructural: hasStructuralChange,
        beforePackageFallback,
        afterPackageFallback: requiresPackageFallback,
        beforeProposals,
        afterProposals: proposalStore.getAll(),
        beforeRollbackTargets,
        afterRollbackTargets: snapshotRollbackTargets(),
      })
    }

    emitState()

    return {
      batchId,
      applied: appliedAny,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
    }
  }

  function acceptProposal(proposalId: string): boolean {
    syncExternalModelIfChanged()
    const existing = proposalStore.getById(proposalId)
    if (!existing || existing.status !== "pending") return false

    const beforeModel = modelRef.value
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    const beforeProposals = proposalStore.getAll()
    const beforeRollbackTargets = snapshotRollbackTargets()

    const outcome = applySingleAccept(beforeModel, proposalId)
    proposalStore.accept(proposalId)
    if (outcome.changed) {
      applyModelState(outcome.model, {})
    }
    pushUndoEntry({
      kind: "session",
      beforeModel,
      afterModel: modelRef.value,
      beforeDirty,
      afterDirty: [...dirtySet],
      beforeStructural,
      afterStructural: hasStructuralChange,
      beforePackageFallback,
      afterPackageFallback: requiresPackageFallback,
      beforeProposals,
      afterProposals: proposalStore.getAll(),
      beforeRollbackTargets,
      afterRollbackTargets: snapshotRollbackTargets(),
    })
    emitState()
    return true
  }

  function rejectProposal(proposalId: string): boolean {
    syncExternalModelIfChanged()
    const existing = proposalStore.getById(proposalId)
    if (!existing || existing.status !== "pending") return false

    const beforeModel = modelRef.value
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    const beforeProposals = proposalStore.getAll()
    const beforeRollbackTargets = snapshotRollbackTargets()

    const outcome = applySingleReject(beforeModel, proposalId)
    proposalStore.reject(proposalId)
    if (outcome.changed) {
      applyModelState(outcome.model, {})
    }
    pushUndoEntry({
      kind: "session",
      beforeModel,
      afterModel: modelRef.value,
      beforeDirty,
      afterDirty: [...dirtySet],
      beforeStructural,
      afterStructural: hasStructuralChange,
      beforePackageFallback,
      afterPackageFallback: requiresPackageFallback,
      beforeProposals,
      afterProposals: proposalStore.getAll(),
      beforeRollbackTargets,
      afterRollbackTargets: snapshotRollbackTargets(),
    })
    emitState()
    return true
  }

  function acceptAllProposals(batchId?: string): number {
    syncExternalModelIfChanged()
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    if (targets.length === 0) return 0

    const beforeModel = modelRef.value
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    const beforeProposals = proposalStore.getAll()
    const beforeRollbackTargets = snapshotRollbackTargets()

    let workingModel = beforeModel
    let anyChanged = false
    for (const target of targets) {
      const outcome = applySingleAccept(workingModel, target.id)
      if (outcome.changed) {
        workingModel = outcome.model
        anyChanged = true
      }
      proposalStore.accept(target.id)
    }

    if (anyChanged) {
      applyModelState(workingModel, {})
    }
    pushUndoEntry({
      kind: "session",
      beforeModel,
      afterModel: modelRef.value,
      beforeDirty,
      afterDirty: [...dirtySet],
      beforeStructural,
      afterStructural: hasStructuralChange,
      beforePackageFallback,
      afterPackageFallback: requiresPackageFallback,
      beforeProposals,
      afterProposals: proposalStore.getAll(),
      beforeRollbackTargets,
      afterRollbackTargets: snapshotRollbackTargets(),
    })
    emitState()
    return targets.length
  }

  function rejectAllProposals(batchId?: string): number {
    syncExternalModelIfChanged()
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
    if (targets.length === 0) return 0

    const beforeModel = modelRef.value
    const beforeDirty = [...dirtySet]
    const beforeStructural = hasStructuralChange
    const beforePackageFallback = requiresPackageFallback
    const beforeProposals = proposalStore.getAll()
    const beforeRollbackTargets = snapshotRollbackTargets()

    let workingModel = beforeModel
    let anyChanged = false
    // Unwind newest-first so structural & overlapping revisions revert cleanly.
    for (let i = targets.length - 1; i >= 0; i -= 1) {
      const target = targets[i]!
      const outcome = applySingleReject(workingModel, target.id)
      if (outcome.changed) {
        workingModel = outcome.model
        anyChanged = true
      }
      proposalStore.reject(target.id)
    }

    if (anyChanged) {
      applyModelState(workingModel, {})
    }
    pushUndoEntry({
      kind: "session",
      beforeModel,
      afterModel: modelRef.value,
      beforeDirty,
      afterDirty: [...dirtySet],
      beforeStructural,
      afterStructural: hasStructuralChange,
      beforePackageFallback,
      afterPackageFallback: requiresPackageFallback,
      beforeProposals,
      afterProposals: proposalStore.getAll(),
      beforeRollbackTargets,
      afterRollbackTargets: snapshotRollbackTargets(),
    })
    emitState()
    return targets.length
  }

  function undo(): boolean {
    syncExternalModelIfChanged()
    const top = undoStack[undoStack.length - 1]
    if (top?.kind === "controller") {
      const preUndoModel = modelRef.value
      const preUndoDirty = [...dirtySet]
      const preUndoStructural = hasStructuralChange
      const preUndoPackageFallback = requiresPackageFallback
      const preUndoProposals = proposalStore.getAll()
      const preUndoTargets = snapshotRollbackTargets()

      if (controller.canUndo) {
        isApplyingControllerHistory = true
        try {
          controller.undo()
        } finally {
          isApplyingControllerHistory = false
        }
        const nextModel = controller.model
        lastObservedControllerModel = nextModel
        modelRef.value = nextModel
        revisionCounter += 1

        // Only pop the grouped controller marker once we have walked back to
        // (or past) its pre-edit model.
        if (nextModel === top.beforeModel || !controller.canUndo) {
          undoStack.pop()
          dirtySet.clear()
          for (const idx of top.beforeDirty) dirtySet.add(idx)
          hasStructuralChange = top.beforeStructural
          requiresPackageFallback = top.beforePackageFallback
          syncDirtyRef()
        }
        redoStack.push({
          kind: "controller",
          beforeModel: nextModel,
          afterModel: preUndoModel,
          beforeDirty: [...dirtySet],
          afterDirty: preUndoDirty,
          beforeStructural: hasStructuralChange,
          afterStructural: preUndoStructural,
          beforePackageFallback: requiresPackageFallback,
          afterPackageFallback: preUndoPackageFallback,
          beforeProposals: proposalStore.getAll(),
          afterProposals: preUndoProposals,
          beforeRollbackTargets: snapshotRollbackTargets(),
          afterRollbackTargets: preUndoTargets,
        })
        options.onModelChange?.(nextModel, {
          dirtyNodeIndexes: dirtyNodes.value,
          structuralChange: hasStructuralChange,
        })
        emitState()
        return true
      }

      // Fallback if controller history was externally cleared.
      undoStack.pop()
      redoStack.push(top)
      dirtySet.clear()
      for (const idx of top.beforeDirty) dirtySet.add(idx)
      hasStructuralChange = top.beforeStructural
      requiresPackageFallback = top.beforePackageFallback
      syncDirtyRef()
      modelRef.value = top.beforeModel
      revisionCounter += 1
      pushModelToHost(top.beforeModel)
      options.onModelChange?.(top.beforeModel, {
        dirtyNodeIndexes: dirtyNodes.value,
        structuralChange: hasStructuralChange,
      })
      emitState()
      return true
    }

    const entry = undoStack.pop()
    if (entry) {
      redoStack.push(entry)
      dirtySet.clear()
      for (const idx of entry.beforeDirty) dirtySet.add(idx)
      hasStructuralChange = entry.beforeStructural
      requiresPackageFallback = entry.beforePackageFallback
      syncDirtyRef()
      modelRef.value = entry.beforeModel
      revisionCounter += 1
      replaceProposalStoreSnapshot(entry.beforeProposals)
      restoreRollbackTargets(entry.beforeRollbackTargets)
      pushModelToHost(entry.beforeModel)
      options.onModelChange?.(entry.beforeModel, {
        dirtyNodeIndexes: dirtyNodes.value,
        structuralChange: hasStructuralChange,
      })
      emitState()
      return true
    }
    if (controller.canUndo) {
      isApplyingControllerHistory = true
      try {
        controller.undo()
      } finally {
        isApplyingControllerHistory = false
      }
      modelRef.value = controller.model
      lastObservedControllerModel = controller.model
      emitState()
      return true
    }
    return false
  }

  function redo(): boolean {
    const entry = redoStack.pop()
    if (entry?.kind === "controller") {
      if (controller.canRedo) {
        isApplyingControllerHistory = true
        try {
          controller.redo()
        } finally {
          isApplyingControllerHistory = false
        }
        const nextModel = controller.model
        lastObservedControllerModel = nextModel
        modelRef.value = nextModel
        revisionCounter += 1
        dirtySet.clear()
        for (const idx of entry.afterDirty) dirtySet.add(idx)
        hasStructuralChange = entry.afterStructural
        requiresPackageFallback = entry.afterPackageFallback
        syncDirtyRef()
        const top = undoStack[undoStack.length - 1]
        if (top?.kind === "controller") {
          top.afterModel = nextModel
          top.afterDirty = [...dirtySet]
          top.afterStructural = hasStructuralChange
          top.afterPackageFallback = requiresPackageFallback
        } else {
          undoStack.push({ ...entry, afterModel: nextModel })
        }
        options.onModelChange?.(nextModel, {
          dirtyNodeIndexes: dirtyNodes.value,
          structuralChange: hasStructuralChange,
        })
        emitState()
        return true
      }

      // Fallback when controller redo stack no longer holds this entry.
      const top = undoStack[undoStack.length - 1]
      if (top?.kind === "controller") {
        top.afterModel = entry.afterModel
        top.afterDirty = [...entry.afterDirty]
        top.afterStructural = entry.afterStructural
        top.afterPackageFallback = entry.afterPackageFallback
      } else {
        undoStack.push(entry)
      }
      dirtySet.clear()
      for (const idx of entry.afterDirty) dirtySet.add(idx)
      hasStructuralChange = entry.afterStructural
      requiresPackageFallback = entry.afterPackageFallback
      syncDirtyRef()
      modelRef.value = entry.afterModel
      revisionCounter += 1
      pushModelToHost(entry.afterModel)
      options.onModelChange?.(entry.afterModel, {
        dirtyNodeIndexes: dirtyNodes.value,
        structuralChange: hasStructuralChange,
      })
      emitState()
      return true
    }

    if (entry) {
      undoStack.push(entry)
      dirtySet.clear()
      for (const idx of entry.afterDirty) dirtySet.add(idx)
      hasStructuralChange = entry.afterStructural
      requiresPackageFallback = entry.afterPackageFallback
      syncDirtyRef()
      modelRef.value = entry.afterModel
      revisionCounter += 1
      replaceProposalStoreSnapshot(entry.afterProposals)
      restoreRollbackTargets(entry.afterRollbackTargets)
      pushModelToHost(entry.afterModel)
      options.onModelChange?.(entry.afterModel, {
        dirtyNodeIndexes: dirtyNodes.value,
        structuralChange: hasStructuralChange,
      })
      emitState()
      return true
    }
    if (controller.canRedo) {
      isApplyingControllerHistory = true
      try {
        controller.redo()
      } finally {
        isApplyingControllerHistory = false
      }
      modelRef.value = controller.model
      lastObservedControllerModel = controller.model
      emitState()
      return true
    }
    return false
  }

  async function toBytes(exportOptions?: OfficeExportBytesOptions): Promise<Uint8Array> {
    if (exportOptions?.signal?.aborted) {
      const err = new Error("DOCX export was aborted")
      err.name = "AbortError"
      throw err
    }
    syncExternalModelIfChanged()
    const baseBytes = resolveSourceBytes(options.sourceBytes)
    const basePackage = resolveBasePackage(options.basePackage) ?? controllerHooks?.getBasePackage()
    const convertedFromLegacy = resolveIsConvertedFromLegacy() === true
    if (baseBytes && !convertedFromLegacy && isZipBytes(baseBytes) && exportOptions?.mode !== "rewrite") {
      return exportDocxBytePreserving(modelRef.value, {
        baseBytes,
        basePackage,
        dirtyNodeIndexes: dirtySet,
        forceFullSerialize: hasStructuralChange || requiresPackageFallback,
      })
    }
    const buffer = await controller.getDocxBytes()
    return new Uint8Array(buffer)
  }

  async function saveToLocal(saveOptions?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes(saveOptions)
    return saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: ensureDocxFileName(saveOptions?.fileName ?? options.fileName ?? controller.fileName),
      mimeType: saveOptions?.mimeType?.trim() || DOCX_MIME_TYPE,
    })
  }

  function markClean(): void {
    dirtySet.clear()
    hasStructuralChange = false
    requiresPackageFallback = false
    isDirtyFlag = false
    syncDirtyRef()
    emitState()
  }

  function syncFromController(): void {
    modelRef.value = controller.model
    lastObservedControllerModel = controller.model
    emitState()
  }

  function clearProposals(batchId?: string): number {
    const removed = proposalStore.clear(batchId)
    if (removed > 0) {
      for (const [id, rec] of [...rollbackById.entries()]) {
        if (!proposalStore.getById(id)) {
          rollbackById.delete(id)
        } else if (batchId !== undefined && rec.proposalId === id && !proposalStore.getById(id)) {
          rollbackById.delete(id)
        }
      }
      emitState()
    }
    return removed
  }

  return {
    format: "docx",
    get sourceFormat() {
      return resolveSourceFormat()
    },
    get defaultExportFormat() {
      return resolveDefaultExportFormat()
    },
    get isConvertedFromLegacy() {
      return resolveIsConvertedFromLegacy()
    },
    model: modelRef,
    trackedChanges,
    proposals,
    pendingProposals,
    lastBatchId,
    state,
    dirtyNodeIndexes: dirtyNodes,
    getState: buildState,
    subscribe(listener) {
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
    getDirtyNodeIndexes: () => dirtyNodes.value,
    getDocumentRevision,
    markClean,
    syncFromController,
    clearProposals,
  }
}

import { computed, ref, shallowRef, type ComputedRef, type Ref, type ShallowRef } from "vue"
import {
  createOfficeProposalStore,
  createOfficeTransactionId,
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
  PPTX_AGENT_TOOLS,
  editorElementToObjectKey,
  executePptxAgentToolCall,
  findElementInDeck,
  type EditablePptxDeck,
  type PptxProposalRecord,
} from "@arcships/pptx-core/editor"
import type { UsePptxEditorReturn } from "./usePptxEditor"

export interface UsePptxAgentSessionOptions {
  /** Default application mode for `applyAgentTransaction`. Defaults to `"review"`. */
  defaultMode?: OfficeEditApplyMode
  /** Default author label stored on proposals. Defaults to `"agent"`. */
  defaultAuthor?: string
}

export interface PptxAgentSession extends OfficeEditableSession<"pptx"> {
  readonly proposals: ShallowRef<readonly OfficeEditProposal[]>
  readonly pendingProposals: ComputedRef<readonly OfficeEditProposal[]>
  readonly pendingByElementId: ComputedRef<Map<string, OfficeEditProposal[]>>
  readonly pendingBySlideId: ComputedRef<Map<string, OfficeEditProposal[]>>
  readonly lastBatchId: Readonly<Ref<string | null>>
  readonly state: ComputedRef<OfficeEditableSessionState>
  clearProposals(batchId?: string): number
}

function buildPptxTargetReference(
  deck: EditablePptxDeck,
  record: PptxProposalRecord,
): OfficeObjectReference | undefined {
  const revision: OfficeDocumentRevision & { format: "pptx" } = {
    format: "pptx",
    documentId: deck.id,
    revision: String(deck.revision),
  }
  const exactReliability = {
    semantic: { level: "exact" as const, reasonCodes: [] },
    boundary: { level: "exact" as const, reasonCodes: [] },
    hierarchy: { level: "exact" as const, reasonCodes: [] },
    relocation: { level: "exact" as const, reasonCodes: [] },
  }

  for (const elId of record.dirtyElementIds) {
    const found = findElementInDeck(deck, elId)
    if (!found) continue
    try {
      const objectKey = editorElementToObjectKey(found.slide, found.element)
      const kind = found.element.type === "table"
        ? "table"
        : found.element.type === "image"
          ? "image"
          : found.element.type === "chart"
            ? "chart"
            : found.element.type === "textbox"
              ? "text-box"
              : found.element.type === "group"
                ? "group"
                : "shape"
      return {
        schemaVersion: 1,
        referenceId: `ref_${record.id}`,
        document: revision,
        kind,
        source: "native",
        locator: {
          type: "format",
          format: "pptx",
          value: {
            kind: "object",
            slide: { index: found.slideIndex, slideId: found.slide.id },
            object: {
              objectKey,
              source: found.element.source,
              shapeId: found.element.shapeId,
              groupPath: [...found.element.groupPath],
            },
          },
        },
        reliability: exactReliability,
      }
    } catch {
      // Fallback to slide reference below.
    }
  }

  const firstSlideId = record.dirtySlideIds[0]
  if (firstSlideId) {
    const idx = deck.slides.findIndex((s) => s.id === firstSlideId)
    if (idx >= 0) {
      return {
        schemaVersion: 1,
        referenceId: `ref_${record.id}`,
        document: revision,
        kind: "slide",
        source: "native",
        locator: {
          type: "format",
          format: "pptx",
          value: {
            kind: "slide",
            slide: { index: idx, slideId: firstSlideId },
          },
        },
        reliability: exactReliability,
      }
    }
  }
  return undefined
}

function getStringArrayMeta(proposal: OfficeEditProposal, key: string): string[] {
  const raw = proposal.metadata?.[key]
  if (!Array.isArray(raw)) return []
  return raw.filter((item): item is string => typeof item === "string")
}

export function usePptxAgentSession(
  editor: UsePptxEditorReturn,
  options: UsePptxAgentSessionOptions = {},
): PptxAgentSession {
  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review"
  const defaultAuthor = options.defaultAuthor?.trim() || "agent"

  const proposalStore = createOfficeProposalStore()
  const proposals = shallowRef<readonly OfficeEditProposal[]>(proposalStore.getAll())
  const lastBatchId = ref<string | null>(null)
  const stateListeners = new Set<(state: OfficeEditableSessionState) => void>()

  const toolDefinitions: readonly OfficeAgentToolDefinition[] = PPTX_AGENT_TOOLS
  const toolByName = new Map<string, OfficeAgentToolDefinition>()
  for (const def of toolDefinitions) {
    toolByName.set(def.name, def)
  }

  function buildState(): OfficeEditableSessionState {
    return {
      format: "pptx",
      sourceFormat: editor.sourceFormat.value,
      defaultExportFormat: "pptx",
      isConvertedFromLegacy: editor.isConvertedFromLegacy.value,
      isDirty: editor.isDirty.value,
      canUndo: editor.canUndo.value,
      canRedo: editor.canRedo.value,
      pendingProposals: proposalStore.getPending(),
    }
  }

  function emitState(): void {
    const snapshot = buildState()
    for (const listener of [...stateListeners]) {
      listener(snapshot)
    }
  }

  proposalStore.subscribe((all) => {
    proposals.value = all
  })

  // Keep proposal statuses synchronized when human edits trigger undo/redo or deck reload.
  function syncProposalStatusesFromOpLog(): void {
    const opLogRecords = new Map(editor.opLog.getAllProposals().map((r) => [r.id, r]))
    let storeChanged = false
    for (const prop of proposalStore.getAll()) {
      const record = opLogRecords.get(prop.id)
      if (!record) {
        if (prop.status === "pending") {
          proposalStore.remove(prop.id)
          storeChanged = true
        }
        continue
      }
      if (record.status === "rejected" && prop.status === "pending") {
        proposalStore.reject(prop.id)
        storeChanged = true
      } else if (record.status === "accepted" && prop.status === "pending") {
        proposalStore.accept(prop.id)
        storeChanged = true
      } else if (record.status === "pending" && prop.status === "rejected") {
        // Entry was redone after undo: re-add as pending with identical metadata.
        proposalStore.remove(prop.id)
        proposalStore.add({ ...prop, status: "pending" })
        storeChanged = true
      }
    }
    if (storeChanged) {
      proposals.value = proposalStore.getAll()
    }
  }

  editor.onMutation(() => {
    syncProposalStatusesFromOpLog()
    emitState()
  })

  const pendingProposals = computed<readonly OfficeEditProposal[]>(() =>
    proposals.value.filter((p) => p.status === "pending"),
  )

  const pendingByElementId = computed<Map<string, OfficeEditProposal[]>>(() => {
    const map = new Map<string, OfficeEditProposal[]>()
    for (const prop of pendingProposals.value) {
      const ids = getStringArrayMeta(prop, "elementIds")
      for (const elId of ids) {
        const list = map.get(elId)
        if (list) list.push(prop)
        else map.set(elId, [prop])
      }
    }
    return map
  })

  const pendingBySlideId = computed<Map<string, OfficeEditProposal[]>>(() => {
    const map = new Map<string, OfficeEditProposal[]>()
    for (const prop of pendingProposals.value) {
      const ids = getStringArrayMeta(prop, "slideIds")
      for (const slideId of ids) {
        const list = map.get(slideId)
        if (list) list.push(prop)
        else map.set(slideId, [prop])
      }
    }
    return map
  })

  const state = computed<OfficeEditableSessionState>(() => ({
    format: "pptx",
    sourceFormat: editor.sourceFormat.value,
    defaultExportFormat: "pptx",
    isConvertedFromLegacy: editor.isConvertedFromLegacy.value,
    isDirty: editor.isDirty.value,
    canUndo: editor.canUndo.value,
    canRedo: editor.canRedo.value,
    pendingProposals: pendingProposals.value,
  }))

  async function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    const batchId = txn.id?.trim() || createOfficeTransactionId("txn")
    const mode: OfficeEditApplyMode = txnOptions?.mode ?? defaultMode
    const author = txnOptions?.author?.trim() || defaultAuthor
    const results: OfficeAgentToolCallResult[] = []
    const createdProposals: OfficeEditProposal[] = []
    let appliedAny = false

    const deck = editor.deck.value
    const beforeSlideIds = new Set(deck.slides.map((s) => s.id))

    for (const call of txn.calls) {
      const def = toolByName.get(call.tool)
      if (!def) {
        results.push({ tool: call.tool, ok: false, error: `Unknown PPTX agent tool: ${call.tool}` })
        continue
      }
      const validation = validateOfficeAgentToolCall(def, call)
      if (!validation.ok) {
        results.push({ tool: call.tool, ok: false, error: validation.errors.join("; ") })
        continue
      }

      const execRes = executePptxAgentToolCall(deck, {
        id: call.id,
        tool: call.tool,
        args: call.args,
      }, {
        opLog: editor.opLog,
        mode,
        author,
      })

      if (execRes.ok && !def.readOnly) {
        appliedAny = true
      }

      const toolResult: OfficeAgentToolCallResult = {
        tool: execRes.tool,
        ok: execRes.ok,
        ...(execRes.data !== undefined ? { data: execRes.data } : {}),
        ...(execRes.error !== undefined ? { error: execRes.error } : {}),
        ...(execRes.proposalId !== undefined ? { proposalId: execRes.proposalId } : {}),
      }
      results.push(toolResult)

      if (mode === "review" && execRes.ok && execRes.proposalId) {
        const record = editor.opLog.getAllProposals().find((p) => p.id === execRes.proposalId)
        if (record) {
          const target = call.target ?? buildPptxTargetReference(deck, record)
          const proposal: OfficeEditProposal = {
            id: record.id,
            batchId,
            format: "pptx",
            status: "pending",
            summary: txn.description && txn.calls.length === 1 ? txn.description : record.summary,
            author,
            createdAt: record.createdAt,
            ...(target ? { target } : {}),
            ...(record.beforePreview !== undefined ? { beforePreview: record.beforePreview } : {}),
            ...(record.afterPreview !== undefined ? { afterPreview: record.afterPreview } : {}),
            metadata: {
              tool: call.tool,
              slideIds: [...record.dirtySlideIds],
              elementIds: [...record.dirtyElementIds],
              affectedPartPaths: [...record.affectedPartPaths],
            },
          }
          createdProposals.push(proposal)
        }
      }
    }

    if (createdProposals.length > 0) {
      proposalStore.addMany(createdProposals)
    }

    lastBatchId.value = batchId

    if (appliedAny) {
      // Navigate smoothly to newly streamed slide when landing generated pages.
      const addedSlide = deck.slides.find((s) => !beforeSlideIds.has(s.id))
      if (addedSlide && txn.calls.some((c: OfficeAgentToolCall) => c.tool === "land_generated_pages")) {
        const idx = deck.slides.findIndex((s) => s.id === addedSlide.id)
        if (idx >= 0) editor.activeSlideIndex.value = idx
      }
      editor.syncAfterMutation()
    } else {
      emitState()
    }

    const documentRevision: OfficeDocumentRevision = {
      format: "pptx",
      documentId: deck.id,
      revision: String(deck.revision),
    }

    return {
      batchId,
      applied: appliedAny,
      mode,
      results,
      proposals: createdProposals,
      documentRevision,
    }
  }

  function acceptProposal(proposalId: string): boolean {
    const okOp = editor.opLog.acceptProposal(proposalId)
    const okStore = proposalStore.accept(proposalId)
    if (okOp || okStore) {
      emitState()
      return true
    }
    return false
  }

  function rejectProposal(proposalId: string): boolean {
    const target = proposalStore.getById(proposalId)
    if (!target || target.status !== "pending") return false
    const okOp = editor.opLog.rejectProposal(editor.deck.value, proposalId)
    const okStore = proposalStore.reject(proposalId)
    if (okOp || okStore) {
      editor.syncAfterMutation()
      return true
    }
    return false
  }

  function acceptAllProposals(batchId?: string): number {
    const opCount = editor.opLog.acceptAllProposals(batchId)
    const storeCount = proposalStore.acceptAll(batchId)
    const changed = Math.max(opCount, storeCount)
    if (changed > 0) {
      emitState()
    }
    return changed
  }

  function rejectAllProposals(batchId?: string): number {
    const toReject = proposalStore.getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId)
      .map((p) => p.id)
    if (toReject.length === 0) return 0
    // Reject newest first so inverse patches unwind cleanly in LIFO order.
    let count = 0
    for (let i = toReject.length - 1; i >= 0; i -= 1) {
      const id = toReject[i]!
      const okOp = editor.opLog.rejectProposal(editor.deck.value, id)
      const okStore = proposalStore.reject(id)
      if (okOp || okStore) count += 1
    }
    if (count > 0) {
      editor.syncAfterMutation()
    }
    return count
  }

  function clearProposals(batchId?: string): number {
    const removed = proposalStore.clear(batchId)
    if (removed > 0) emitState()
    return removed
  }

  return {
    format: "pptx",
    get sourceFormat(): string {
      return editor.sourceFormat.value
    },
    defaultExportFormat: "pptx",
    get isConvertedFromLegacy(): boolean {
      return editor.isConvertedFromLegacy.value
    },
    proposals,
    pendingProposals,
    pendingByElementId,
    pendingBySlideId,
    lastBatchId,
    state,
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
    clearProposals,
    undo: () => editor.undo(),
    redo: () => editor.redo(),
    toBytes: (opts?: OfficeExportBytesOptions) => editor.toBytes(opts),
    saveToLocal: (opts?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> => editor.saveToLocal(opts),
  }
}

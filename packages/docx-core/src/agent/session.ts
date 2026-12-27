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
  type OfficeEditApplyMode,
  type OfficeEditProposal,
  type OfficeEditableSession,
  type OfficeEditableSessionState,
  type OfficeExportBytesOptions,
  type OfficeObjectReference,
  type OfficeSaveLocalOptions,
  type OfficeSaveLocalResult,
} from "@arcships/office-interaction";
import { deleteDocumentComment } from "../editor/comment-ops";
import type { DocxTrackedChange } from "../editor/helpers/editor-types";
import { collectTrackedChangesFromModel } from "../editor/helpers/tracked-changes";
import { applyTrackedChangeDecision } from "../editor/helpers/tracked-change-decisions";
import { cloneDocModel, cloneDocModelShallow } from "../engine/clone";
import type { OoxmlPackage } from "../engine/ooxml-core";
import { shiftDocumentSectionStartNodeIndexes } from "../engine/section-break";
import { serializeDocx } from "../engine/serializer";
import type { DocModel, DocNode } from "../engine/types";
import { initWasm } from "../engine/wasm";
import type { DocxRuntimeLimits } from "../resource-limits";
import { importDocxBuffer } from "../viewer/docx-import";
import type { WorkerWasmSource } from "../viewer/wasm-source";
import { exportDocxBytePreserving } from "./byte-preserving-export";
import { mergeDocxTemplate } from "./template-merge";
import { DOCX_AGENT_TOOLS, executeDocxAgentToolCall } from "./tools";
import type { DocxAgentToolMutationMeta } from "./types";

const DOCX_MIME_TYPE =
  "application/vnd.openxmlformats-officedocument.wordprocessingml.document";
const DEFAULT_DOCX_FILE_NAME = "document.docx";

const ASYNC_DISPOSE_SYMBOL: unique symbol = (
  typeof (Symbol as unknown as { readonly asyncDispose?: symbol }).asyncDispose === "symbol"
    ? (Symbol as unknown as { readonly asyncDispose: symbol }).asyncDispose
    : Symbol.for("Symbol.asyncDispose")
) as never;

export type DocxHeadlessSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | DocModel
  | { bytes: Uint8Array | ArrayBuffer; fileName?: string };

export interface DocxHeadlessSessionOptions {
  /** Original `.docx` package bytes (used for dirty-block byte-preserving export when opening from a `DocModel`). */
  sourceBytes?: Uint8Array | ArrayBuffer;
  /** Pre-parsed OOXML base package used when falling back to full serialization. */
  basePackage?: OoxmlPackage;
  /** Document identifier embedded in `OfficeDocumentRevision` and generated targets. */
  documentId?: string;
  /** Default filename used for format detection hints and `saveToLocal`. */
  fileName?: string;
  /** Override detected source format (e.g. `"docx"`, `"wps"`, `"doc"`, `"rtf"`, `"mhtml"`, `"odt"`, `"xml"`). */
  sourceFormat?: string;
  /** Export target format; always `"docx"` for the DOCX family. */
  defaultExportFormat?: "docx";
  /** Override whether the source was converted from a non-OOXML legacy/ODF container. */
  isConvertedFromLegacy?: boolean;
  /** Default apply mode for `applyAgentTransaction`. Defaults to `"review"`. */
  defaultMode?: OfficeEditApplyMode;
  /** Default author stamped on tracked changes and comments. Defaults to `"agent"`. */
  defaultAuthor?: string;
  /** Default initials stamped on comments. */
  defaultInitials?: string;
  /** Optional clock callback for deterministic timestamps in tests/exports. */
  clock?: () => Date;
  /** Maximum session undo stack depth. Defaults to `50`. */
  maxUndoEntries?: number;
  /** Optional WASM source override passed to `importDocxBuffer`. */
  wasmSource?: WorkerWasmSource;
  /** Optional Worker URL passed to `importDocxBuffer` when running in browser environments. */
  workerUrl?: string;
  /** Optional Worker factory passed to `importDocxBuffer`. */
  workerFactory?: () => Worker;
  /** Explicitly force or disable Worker import. Defaults to auto (Worker in browser, fallback in headless). */
  useWorker?: boolean;
  /** Optional maximum byte budget for headless main-thread fallback import. */
  mainThreadFallbackMaxBytes?: number;
  /** Optional DOCX runtime limits applied during import. */
  limits?: DocxRuntimeLimits;
  /** Optional abort signal applied during initial import. */
  signal?: AbortSignal;
  /** Optional observer fired after every model change performed by the session. */
  onModelChange?: (
    nextModel: DocModel,
    meta: { dirtyNodeIndexes: readonly number[]; structuralChange: boolean },
  ) => void;
}

export interface HeadlessDocxAgentSession extends OfficeEditableSession<"docx"> {
  getModel(): DocModel;
  getDocumentRevision(): OfficeDocumentRevision & { format: "docx" };
  getDirtyNodeIndexes(): readonly number[];
  getTrackedChanges(): readonly DocxTrackedChange[];
  getProposals(): readonly OfficeEditProposal[];
  getPendingProposals(): readonly OfficeEditProposal[];
  markClean(): void;
  clearProposals(batchId?: string): number;
  isDisposed(): boolean;
  dispose(): Promise<void>;
  readonly [ASYNC_DISPOSE_SYMBOL]: () => Promise<void>;
}

interface ProposalRollbackRecord {
  proposalId: string;
  tool: string;
  rollbackKind: DocxAgentToolMutationMeta["rollbackKind"];
  revisionIds: string[];
  targetNodeIndex?: number;
  insertedRowIndex?: number;
  commentId?: number;
  structuralChange: boolean;
  requiresPackageFallback: boolean;
  beforeNodeSnapshot?: DocNode;
  beforeDirtyNodes: number[];
  beforeModelSnapshot?: DocModel;
}

interface SessionUndoEntry {
  beforeModel: DocModel;
  afterModel: DocModel;
  beforeDirty: number[];
  afterDirty: number[];
  beforeStructural: boolean;
  afterStructural: boolean;
  beforePackageFallback: boolean;
  afterPackageFallback: boolean;
  beforeProposals: readonly OfficeEditProposal[];
  afterProposals: readonly OfficeEditProposal[];
  beforeRollbackTargets: ReadonlyArray<readonly [string, number | undefined]>;
  afterRollbackTargets: ReadonlyArray<readonly [string, number | undefined]>;
  beforeSourceBytes?: Uint8Array;
  afterSourceBytes?: Uint8Array;
  beforeBasePackage?: OoxmlPackage;
  afterBasePackage?: OoxmlPackage;
}

function createDisposedError(): Error & { code: OfficeAgentErrorCode; errorCode: OfficeAgentErrorCode } {
  const err = new Error("DOCX agent session has been disposed.") as Error & {
    code: OfficeAgentErrorCode;
    errorCode: OfficeAgentErrorCode;
  };
  err.code = "SESSION_DISPOSED";
  err.errorCode = "SESSION_DISPOSED";
  return err;
}

function ensureDocxFileName(fileName: string | undefined): string {
  const trimmed = fileName?.trim();
  if (!trimmed) return DEFAULT_DOCX_FILE_NAME;
  const match = /\.([^./\\]+)$/.exec(trimmed);
  if (!match) return `${trimmed}.docx`;
  const ext = match[1]!.toLowerCase();
  if (ext === "docx" || ext === "docm" || ext === "dotx" || ext === "dotm") {
    return trimmed;
  }
  return `${trimmed.slice(0, -(ext.length + 1))}.docx`;
}

function isZipBytes(bytes: Uint8Array | undefined): boolean {
  return Boolean(
    bytes &&
      bytes.byteLength >= 4 &&
      bytes[0] === 0x50 &&
      bytes[1] === 0x4b &&
      bytes[2] === 0x03 &&
      bytes[3] === 0x04,
  );
}

function copyToOwnedUint8Array(input: Uint8Array | ArrayBuffer): Uint8Array {
  if (input instanceof Uint8Array) {
    const out = new Uint8Array(input.byteLength);
    out.set(input);
    return out;
  }
  const view = new Uint8Array(input);
  const out = new Uint8Array(view.byteLength);
  out.set(view);
  return out;
}

function copyToOwnedArrayBuffer(bytes: Uint8Array): ArrayBuffer {
  const buffer = new ArrayBuffer(bytes.byteLength);
  new Uint8Array(buffer).set(bytes);
  return buffer;
}

function isDocModel(value: unknown): value is DocModel {
  return (
    value !== null &&
    typeof value === "object" &&
    "nodes" in value &&
    Array.isArray((value as { nodes?: unknown }).nodes) &&
    "metadata" in value &&
    typeof (value as { metadata?: unknown }).metadata === "object" &&
    (value as { metadata?: unknown }).metadata !== null
  );
}

function isByteWrapper(
  value: unknown,
): value is { bytes: Uint8Array | ArrayBuffer; fileName?: string } {
  if (value === null || typeof value !== "object" || !("bytes" in value)) {
    return false;
  }
  const bytes = (value as { bytes?: unknown }).bytes;
  return bytes instanceof Uint8Array || bytes instanceof ArrayBuffer;
}

function isBlobLike(value: unknown): value is Blob & { name?: string } {
  return (
    value !== null &&
    typeof value === "object" &&
    typeof (value as { arrayBuffer?: unknown }).arrayBuffer === "function"
  );
}

function buildDocxObjectReference(options: {
  documentId: string;
  revision: string;
  proposalId: string;
  nodeIndex: number;
  nodeType: "paragraph" | "table";
}): OfficeObjectReference {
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
    reliability: {
      semantic: { level: "exact", score: 1, reasonCodes: [] },
      boundary: { level: "exact", score: 1, reasonCodes: [] },
      hierarchy: { level: "exact", score: 1, reasonCodes: [] },
      relocation: { level: "likely", reasonCodes: ["docx.structural-path"] },
    },
  };
}

/**
 * Create a framework-neutral, headless DOCX Agent session supporting `.docx`,
 * `.wps`, `.doc`, `.rtf`, `.mhtml`, `.odt`, `.xml` binary/Blob inputs as well
 * as pre-parsed `DocModel` instances.
 */
export async function createDocxAgentSession(
  source: DocxHeadlessSessionSource,
  options: DocxHeadlessSessionOptions = {},
): Promise<HeadlessDocxAgentSession> {
  let currentModel: DocModel;
  let sourceBytes: Uint8Array | undefined;
  let basePackage: OoxmlPackage | undefined = options.basePackage;
  let resolvedFileName: string | undefined = options.fileName?.trim() || undefined;
  let detectedSourceFormat: string | undefined = options.sourceFormat;
  let detectedIsConvertedFromLegacy: boolean | undefined = options.isConvertedFromLegacy;
  const resolvedDefaultExportFormat: "docx" = options.defaultExportFormat ?? "docx";

  if (isDocModel(source)) {
    currentModel = source;
    if (options.sourceBytes) {
      sourceBytes = copyToOwnedUint8Array(options.sourceBytes);
    }
    detectedSourceFormat = detectedSourceFormat ?? source.metadata?.sourceFormat;
    detectedIsConvertedFromLegacy =
      detectedIsConvertedFromLegacy ?? source.metadata?.isConvertedFromLegacy;
  } else {
    let inputBytes: Uint8Array;
    if (isByteWrapper(source)) {
      inputBytes = copyToOwnedUint8Array(source.bytes);
      if (!resolvedFileName && typeof source.fileName === "string" && source.fileName.trim()) {
        resolvedFileName = source.fileName.trim();
      }
    } else if (isBlobLike(source)) {
      const ab = await source.arrayBuffer();
      inputBytes = copyToOwnedUint8Array(ab);
      if (!resolvedFileName && typeof source.name === "string" && source.name.trim()) {
        resolvedFileName = source.name.trim();
      }
    } else if (source instanceof Uint8Array || source instanceof ArrayBuffer) {
      inputBytes = copyToOwnedUint8Array(source);
    } else {
      throw new TypeError(
        "Unsupported DOCX session source. Expected Uint8Array, ArrayBuffer, Blob, DocModel, or { bytes, fileName? }.",
      );
    }

    sourceBytes = inputBytes;
    const importBuffer = copyToOwnedArrayBuffer(inputBytes);
    const shouldPreInitWasm =
      options.wasmSource === undefined &&
      (options.useWorker === false || typeof Worker === "undefined");
    if (shouldPreInitWasm) {
      await initWasm();
    }
    const imported = await importDocxBuffer(importBuffer, {
      fileName: resolvedFileName,
      allowMainThreadFallback: true,
      mainThreadFallbackMaxBytes:
        options.mainThreadFallbackMaxBytes ?? Math.max(importBuffer.byteLength, 1),
      ...(options.wasmSource !== undefined ? { wasmSource: options.wasmSource } : {}),
      ...(options.workerUrl !== undefined ? { workerUrl: options.workerUrl } : {}),
      ...(options.workerFactory !== undefined ? { workerFactory: options.workerFactory } : {}),
      ...(options.useWorker !== undefined ? { useWorker: options.useWorker } : {}),
      ...(options.limits !== undefined ? { limits: options.limits } : {}),
      ...(options.signal !== undefined ? { signal: options.signal } : {}),
    });

    currentModel = imported.model;
    basePackage = basePackage ?? imported.package;
    detectedSourceFormat =
      detectedSourceFormat ??
      imported.sourceFormat ??
      imported.model.metadata?.sourceFormat ??
      (isZipBytes(inputBytes) ? "docx" : undefined);
    detectedIsConvertedFromLegacy =
      detectedIsConvertedFromLegacy ??
      imported.isConvertedFromLegacy ??
      imported.model.metadata?.isConvertedFromLegacy ??
      false;
  }

  const defaultMode: OfficeEditApplyMode = options.defaultMode ?? "review";
  const defaultAuthor = options.defaultAuthor?.trim() || "agent";
  const maxUndoEntries = Math.max(1, options.maxUndoEntries ?? 50);
  const nowIso = (): string => (options.clock ? options.clock() : new Date()).toISOString();

  const proposalStore = createOfficeProposalStore();
  const rollbackById = new Map<string, ProposalRollbackRecord>();
  const stateListeners = new Set<(state: OfficeEditableSessionState) => void>();
  const dirtySet = new Set<number>();
  const undoStack: SessionUndoEntry[] = [];
  const redoStack: SessionUndoEntry[] = [];
  let hasStructuralChange = false;
  let requiresPackageFallback = false;
  let isDirtyFlag = false;
  let revisionCounter = 0;
  let disposed = false;
  let transactionQueue: Promise<void> = Promise.resolve();

  const toolDefinitions: readonly OfficeAgentToolDefinition[] = DOCX_AGENT_TOOLS;
  const toolByName = new Map<string, OfficeAgentToolDefinition>(
    toolDefinitions.map((def) => [def.name, def]),
  );

  function getDocumentId(): string {
    return options.documentId?.trim() || resolvedFileName || DEFAULT_DOCX_FILE_NAME;
  }

  function getDocumentRevision(): OfficeDocumentRevision & { format: "docx" } {
    return {
      format: "docx",
      documentId: getDocumentId(),
      revision: String(revisionCounter),
    };
  }

  function getDirtyNodeIndexes(): readonly number[] {
    return [...dirtySet].sort((a, b) => a - b);
  }

  function buildState(): OfficeEditableSessionState {
    return {
      format: "docx",
      ...(detectedSourceFormat !== undefined ? { sourceFormat: detectedSourceFormat } : {}),
      defaultExportFormat: resolvedDefaultExportFormat,
      ...(detectedIsConvertedFromLegacy !== undefined
        ? { isConvertedFromLegacy: detectedIsConvertedFromLegacy }
        : {}),
      isDirty: isDirtyFlag || dirtySet.size > 0,
      canUndo: !disposed && undoStack.length > 0,
      canRedo: !disposed && redoStack.length > 0,
      pendingProposals: proposalStore.getPending(),
    };
  }

  function emitState(): void {
    if (disposed || stateListeners.size === 0) return;
    const snapshot = buildState();
    for (const listener of [...stateListeners]) {
      try {
        listener(snapshot);
      } catch {
        // Isolate subscriber errors from session transitions.
      }
    }
  }

  function snapshotRollbackTargets(): Array<readonly [string, number | undefined]> {
    return [...rollbackById.entries()].map(([id, rec]) => [id, rec.targetNodeIndex] as const);
  }

  function restoreRollbackTargets(
    snapshot: ReadonlyArray<readonly [string, number | undefined]>,
  ): void {
    for (const [id, targetIdx] of snapshot) {
      const rec = rollbackById.get(id);
      if (rec) rec.targetNodeIndex = targetIdx;
    }
  }

  function shiftTrackedIndexesOnInsert(insertedIndex: number, excludeProposalId?: string): void {
    const shiftedDirty: number[] = [];
    for (const idx of dirtySet) {
      shiftedDirty.push(idx >= insertedIndex ? idx + 1 : idx);
    }
    dirtySet.clear();
    for (const idx of shiftedDirty) dirtySet.add(idx);

    for (const [id, rec] of rollbackById) {
      if (id === excludeProposalId) continue;
      if (rec.targetNodeIndex !== undefined && rec.targetNodeIndex >= insertedIndex) {
        rec.targetNodeIndex += 1;
      }
    }
  }

  function shiftTrackedIndexesOnRemove(removedIndex: number, excludeProposalId?: string): void {
    const shiftedDirty: number[] = [];
    for (const idx of dirtySet) {
      if (idx === removedIndex) continue;
      shiftedDirty.push(idx > removedIndex ? idx - 1 : idx);
    }
    dirtySet.clear();
    for (const idx of shiftedDirty) dirtySet.add(idx);

    for (const [id, rec] of rollbackById) {
      if (id === excludeProposalId) continue;
      if (rec.targetNodeIndex !== undefined && rec.targetNodeIndex > removedIndex) {
        rec.targetNodeIndex -= 1;
      }
    }
  }

  function replaceProposalStoreSnapshot(nextProposals: readonly OfficeEditProposal[]): void {
    proposalStore.clear();
    if (nextProposals.length > 0) {
      proposalStore.addMany(nextProposals);
    }
  }

  function pushUndoEntry(entry: SessionUndoEntry): void {
    undoStack.push(entry);
    while (undoStack.length > maxUndoEntries) {
      undoStack.shift();
    }
    redoStack.length = 0;
  }

  function applyModelState(
    nextModel: DocModel,
    meta: { dirtyNodeIndexes?: readonly number[]; structuralChange?: boolean; packageFallback?: boolean },
  ): void {
    currentModel = nextModel;
    revisionCounter += 1;
    isDirtyFlag = true;
    if (meta.dirtyNodeIndexes) {
      for (const idx of meta.dirtyNodeIndexes) {
        if (Number.isInteger(idx) && idx >= 0) dirtySet.add(idx);
      }
    }
    if (meta.structuralChange) hasStructuralChange = true;
    if (meta.packageFallback) requiresPackageFallback = true;
    options.onModelChange?.(nextModel, {
      dirtyNodeIndexes: getDirtyNodeIndexes(),
      structuralChange: hasStructuralChange,
    });
  }

  function otherProposalTouchesNode(excludeId: string, nodeIndex: number): boolean {
    for (const prop of proposalStore.getAll()) {
      if (prop.id === excludeId) continue;
      if (prop.status !== "pending" && prop.status !== "accepted") continue;
      const rec = rollbackById.get(prop.id);
      if (rec && rec.targetNodeIndex === nodeIndex) return true;
    }
    return false;
  }

  function restoreNodeCleanIfIsolated(
    model: DocModel,
    record: ProposalRollbackRecord,
  ): DocModel | undefined {
    const nodeIdx = record.targetNodeIndex;
    if (nodeIdx === undefined || !record.beforeNodeSnapshot) return undefined;
    if (hasStructuralChange) return undefined;
    if (otherProposalTouchesNode(record.proposalId, nodeIdx)) return undefined;
    const next = cloneDocModelShallow(model);
    next.nodes = [...model.nodes];
    next.nodes[nodeIdx] = cloneDocModel({
      nodes: [record.beforeNodeSnapshot],
      metadata: model.metadata,
    }).nodes[0]!;
    if (!record.beforeDirtyNodes.includes(nodeIdx)) {
      dirtySet.delete(nodeIdx);
    }
    return next;
  }

  function applySingleReject(model: DocModel, proposalId: string): {
    model: DocModel;
    changed: boolean;
  } {
    const record = rollbackById.get(proposalId);
    if (!record) return { model, changed: false };

    if (record.rollbackKind === "add-comment" && record.commentId !== undefined) {
      const next = deleteDocumentComment(model, record.commentId);
      return { model: next ?? model, changed: next !== undefined };
    }

    if (record.rollbackKind === "insert-paragraph" && record.targetNodeIndex !== undefined) {
      const idx = record.targetNodeIndex;
      if (idx >= 0 && idx < model.nodes.length && model.nodes.length > 1) {
        const next = cloneDocModelShallow(model);
        next.nodes = model.nodes.filter((_, i) => i !== idx);
        shiftDocumentSectionStartNodeIndexes(next, idx + 1, -1);
        shiftTrackedIndexesOnRemove(idx, proposalId);
        return { model: next, changed: true };
      }
      if (record.beforeModelSnapshot) {
        return { model: cloneDocModel(record.beforeModelSnapshot), changed: true };
      }
      return { model, changed: false };
    }

    if (
      record.rollbackKind === "inline-revision" ||
      record.rollbackKind === "delete-paragraph" ||
      record.rollbackKind === "format-range" ||
      record.rollbackKind === "insert-table-row" ||
      record.rollbackKind === "form-field" ||
      record.rollbackKind === "snapshot"
    ) {
      const restored = restoreNodeCleanIfIsolated(model, record);
      if (restored) {
        return { model: restored, changed: true };
      }
    }

    if (
      record.rollbackKind === "insert-table-row" &&
      record.targetNodeIndex !== undefined &&
      record.insertedRowIndex !== undefined
    ) {
      const tbl = model.nodes[record.targetNodeIndex];
      if (tbl?.type === "table" && tbl.rows[record.insertedRowIndex]) {
        const next = cloneDocModelShallow(model);
        next.nodes = [...model.nodes];
        const nextRows = tbl.rows.filter((_, i) => i !== record.insertedRowIndex);
        next.nodes[record.targetNodeIndex] = { ...tbl, rows: nextRows, sourceXml: undefined };
        return { model: next, changed: true };
      }
    }

    if (record.revisionIds.length > 0) {
      const decision = applyTrackedChangeDecision(model, "reject", {
        changeIds: record.revisionIds,
      });
      if (decision.resolvedChangeIds.length > 0 && decision.unresolvedChangeIds.length === 0) {
        if (record.rollbackKind === "delete-paragraph" && record.targetNodeIndex !== undefined) {
          const node = decision.model.nodes[record.targetNodeIndex];
          if (node?.type === "paragraph" && node.paragraphMarkDeleted) {
            const next = cloneDocModelShallow(decision.model);
            next.nodes = [...decision.model.nodes];
            next.nodes[record.targetNodeIndex] = { ...node, paragraphMarkDeleted: undefined };
            return { model: next, changed: true };
          }
        }
        return { model: decision.model, changed: true };
      }
      if (record.beforeModelSnapshot) {
        return { model: cloneDocModel(record.beforeModelSnapshot), changed: true };
      }
      if (decision.resolvedChangeIds.length > 0) {
        return { model: decision.model, changed: true };
      }
    }

    if (record.beforeModelSnapshot) {
      return { model: cloneDocModel(record.beforeModelSnapshot), changed: true };
    }
    return { model, changed: false };
  }

  function applySingleAccept(model: DocModel, proposalId: string): {
    model: DocModel;
    changed: boolean;
  } {
    const record = rollbackById.get(proposalId);
    if (!record) return { model, changed: false };

    let nextModel = model;
    let changed = false;

    if (record.revisionIds.length > 0) {
      const decision = applyTrackedChangeDecision(nextModel, "accept", {
        changeIds: record.revisionIds,
      });
      if (decision.resolvedChangeIds.length > 0) {
        nextModel = decision.model;
        changed = true;
      }
    }

    if (record.rollbackKind === "delete-paragraph" && record.targetNodeIndex !== undefined) {
      const idx = record.targetNodeIndex;
      const node = nextModel.nodes[idx];
      if (node?.type === "paragraph" && node.paragraphMarkDeleted) {
        if (nextModel.nodes.length > 1) {
          const updated = cloneDocModelShallow(nextModel);
          updated.nodes = nextModel.nodes.filter((_, i) => i !== idx);
          shiftDocumentSectionStartNodeIndexes(updated, idx + 1, -1);
          shiftTrackedIndexesOnRemove(idx, proposalId);
          hasStructuralChange = true;
          requiresPackageFallback = true;
          nextModel = updated;
          changed = true;
        } else {
          const updated = cloneDocModelShallow(nextModel);
          updated.nodes = [{ type: "paragraph", children: [{ type: "text", text: "" }] }];
          nextModel = updated;
          changed = true;
        }
      }
    }

    return { model: nextModel, changed };
  }

  async function runTransactionNow(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    const batchId = txn.id?.trim() || createOfficeTransactionId("txn");
    const mode: OfficeEditApplyMode = txnOptions?.mode ?? defaultMode;

    if (disposed) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "SESSION_DISPOSED",
        documentRevision: getDocumentRevision(),
      };
    }

    if (
      txn.expectedRevision !== undefined &&
      txn.expectedRevision !== String(revisionCounter)
    ) {
      return {
        batchId,
        applied: false,
        mode,
        results: [],
        proposals: [],
        errorCode: "REVISION_CONFLICT",
        documentRevision: getDocumentRevision(),
      };
    }

    const author = txnOptions?.author?.trim() || defaultAuthor;
    const createdAt = nowIso();

    const beforeModel = currentModel;
    const beforeSourceBytes = sourceBytes;
    const beforeBasePackage = basePackage;
    const beforeDirty = [...dirtySet];
    const beforeStructural = hasStructuralChange;
    const beforePackageFallback = requiresPackageFallback;
    const beforeProposals = proposalStore.getAll();
    const beforeRollbackTargets = snapshotRollbackTargets();

    let workingModel = beforeModel;
    let workingSourceBytes = beforeSourceBytes;
    let workingBasePackage = beforeBasePackage;
    let resetDirtyOnMerge = false;
    const results: OfficeAgentToolCallResult[] = [];
    const createdProposals: OfficeEditProposal[] = [];
    const newDirtyIndexes: number[] = [];
    let txnStructural = false;
    let txnPackageFallback = false;
    let appliedAny = false;

    let localRevCounter = 0;
    const nextRevisionId = (): number => {
      if (localRevCounter === 0) {
        let maxId = 1000;
        for (const ch of collectTrackedChangesFromModel(workingModel)) {
          const match = /(\d+)$/.exec(ch.inlineAnchorId ?? "");
          if (match) {
            const val = Number.parseInt(match[1]!, 10);
            if (Number.isFinite(val) && val > maxId) maxId = val;
          }
        }
        localRevCounter = maxId;
      }
      localRevCounter += 1;
      return localRevCounter;
    };

    for (const call of txn.calls) {
      const def = toolByName.get(call.tool);
      if (!def) {
        results.push({
          tool: call.tool,
          ok: false,
          error: `Unknown DOCX agent tool: "${call.tool}"`,
          errorCode: "INVALID_PARAMS",
        });
        continue;
      }
      const baseValidation = validateOfficeAgentToolCall(def, call);
      if (!baseValidation.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: baseValidation.errors.join("; "),
          errorCode: "INVALID_PARAMS",
        });
        continue;
      }

      const preCallModel = workingModel;

      // Byte-preserving template merge on real ZIP bytes keeps untouched parts
      // (docProps/custom.xml, word/styles.xml, word/fontTable.xml, word/footer1.xml)
      // 100% SHA-256 identical.
      if (
        call.tool === "merge_template" &&
        workingSourceBytes &&
        isZipBytes(workingSourceBytes) &&
        detectedIsConvertedFromLegacy !== true
      ) {
        const inputBytes =
          dirtySet.size > 0 || txnStructural || hasStructuralChange || txnPackageFallback || requiresPackageFallback
            ? await exportDocxBytePreserving(workingModel, {
                baseBytes: workingSourceBytes,
                basePackage: workingBasePackage,
                dirtyNodeIndexes: dirtySet,
                forceFullSerialize:
                  txnStructural || hasStructuralChange || txnPackageFallback || requiresPackageFallback,
              })
            : workingSourceBytes;
        const mergeResult = mergeDocxTemplate(
          inputBytes,
          call.args.data as Record<string, unknown>,
          {
            includeHeadersFooters: call.args.includeHeadersFooters !== false,
            removeEmptyRows: call.args.removeEmptyRows !== false,
            missingPolicy: call.args.missingPolicy === "empty" ? "empty" : "preserve",
          },
        );
        const reimportBuffer = copyToOwnedArrayBuffer(mergeResult.bytes);
        const shouldPreInitWasm =
          options.wasmSource === undefined &&
          (options.useWorker === false || typeof Worker === "undefined");
        if (shouldPreInitWasm) {
          await initWasm();
        }
        const reimported = await importDocxBuffer(reimportBuffer, {
          fileName: resolvedFileName,
          allowMainThreadFallback: true,
          mainThreadFallbackMaxBytes:
            options.mainThreadFallbackMaxBytes ?? Math.max(reimportBuffer.byteLength, 1),
          ...(options.wasmSource !== undefined ? { wasmSource: options.wasmSource } : {}),
          ...(options.workerUrl !== undefined ? { workerUrl: options.workerUrl } : {}),
          ...(options.workerFactory !== undefined ? { workerFactory: options.workerFactory } : {}),
          ...(options.useWorker !== undefined ? { useWorker: options.useWorker } : {}),
          ...(options.limits !== undefined ? { limits: options.limits } : {}),
        });
        workingModel = reimported.model;
        workingSourceBytes = mergeResult.bytes;
        workingBasePackage = reimported.package;
        resetDirtyOnMerge = true;
        appliedAny = true;
        newDirtyIndexes.length = 0;
        txnStructural = false;
        txnPackageFallback = false;

        results.push({
          tool: call.tool,
          ok: true,
          data: {
            replacedCount: mergeResult.replacedCount,
            expandedRows: mergeResult.expandedRows,
            touchedParts: mergeResult.touchedParts,
            preservedParts: mergeResult.preservedParts,
          },
        });
        continue;
      }

      const exec = executeDocxAgentToolCall(workingModel, call, {
        mode,
        author,
        initials: options.defaultInitials,
        date: createdAt,
        nextRevisionId,
      });

      if (!exec.ok) {
        results.push({
          tool: call.tool,
          ok: false,
          error: exec.error ?? "DOCX agent tool execution failed",
          errorCode: "TOOL_FAILED",
        });
        continue;
      }

      let proposalId: string | undefined;
      if (exec.mutation) {
        appliedAny = true;
        workingModel = exec.model;
        if (
          exec.mutation.rollbackKind === "insert-paragraph" &&
          exec.mutation.targetNodeIndex !== undefined
        ) {
          shiftTrackedIndexesOnInsert(exec.mutation.targetNodeIndex);
        } else if (
          exec.mutation.rollbackKind === "delete-paragraph" &&
          mode === "immediate" &&
          exec.mutation.targetNodeIndex !== undefined
        ) {
          shiftTrackedIndexesOnRemove(exec.mutation.targetNodeIndex);
        }
        for (const idx of exec.mutation.dirtyNodeIndexes) {
          newDirtyIndexes.push(idx);
        }
        if (exec.mutation.structuralChange) txnStructural = true;
        if (exec.mutation.requiresPackageFallback) txnPackageFallback = true;

        if (mode === "review") {
          proposalId = call.id?.trim() || createOfficeTransactionId("prop");
          const targetIdx = exec.mutation.targetNodeIndex;
          const targetNode = targetIdx !== undefined ? workingModel.nodes[targetIdx] : undefined;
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
              : undefined);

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
          };
          createdProposals.push(proposal);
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
          });
        }
      }

      results.push({
        tool: call.tool,
        ok: true,
        ...(exec.data !== undefined ? { data: exec.data } : {}),
        ...(proposalId !== undefined ? { proposalId } : {}),
      });
    }

    if (createdProposals.length > 0) {
      proposalStore.addMany(createdProposals);
    }

    if (appliedAny) {
      if (resetDirtyOnMerge) {
        dirtySet.clear();
        hasStructuralChange = false;
        requiresPackageFallback = false;
        sourceBytes = workingSourceBytes;
        basePackage = workingBasePackage;
      }
      applyModelState(workingModel, {
        dirtyNodeIndexes: newDirtyIndexes,
        structuralChange: txnStructural,
        packageFallback: txnPackageFallback,
      });
      pushUndoEntry({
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
        beforeSourceBytes,
        afterSourceBytes: sourceBytes,
        beforeBasePackage,
        afterBasePackage: basePackage,
      });
    }

    emitState();

    return {
      batchId,
      applied: appliedAny,
      mode,
      results,
      proposals: createdProposals,
      documentRevision: getDocumentRevision(),
    };
  }

  function applyAgentTransaction(
    txn: OfficeAgentTransactionInput,
    txnOptions?: { mode?: OfficeEditApplyMode; author?: string },
  ): Promise<OfficeAgentTransactionResult> {
    const resultPromise = transactionQueue.then(() => runTransactionNow(txn, txnOptions));
    transactionQueue = resultPromise.then(
      () => undefined,
      () => undefined,
    );
    return resultPromise;
  }

  function acceptProposal(proposalId: string): boolean {
    if (disposed) return false;
    const existing = proposalStore.getById(proposalId);
    if (!existing || existing.status !== "pending") return false;

    const beforeModel = currentModel;
    const beforeDirty = [...dirtySet];
    const beforeStructural = hasStructuralChange;
    const beforePackageFallback = requiresPackageFallback;
    const beforeProposals = proposalStore.getAll();
    const beforeRollbackTargets = snapshotRollbackTargets();

    const outcome = applySingleAccept(beforeModel, proposalId);
    proposalStore.accept(proposalId);
    if (outcome.changed) {
      applyModelState(outcome.model, {});
    }
    pushUndoEntry({
      beforeModel,
      afterModel: currentModel,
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
    });
    emitState();
    return true;
  }

  function rejectProposal(proposalId: string): boolean {
    if (disposed) return false;
    const existing = proposalStore.getById(proposalId);
    if (!existing || existing.status !== "pending") return false;

    const beforeModel = currentModel;
    const beforeDirty = [...dirtySet];
    const beforeStructural = hasStructuralChange;
    const beforePackageFallback = requiresPackageFallback;
    const beforeProposals = proposalStore.getAll();
    const beforeRollbackTargets = snapshotRollbackTargets();

    const outcome = applySingleReject(beforeModel, proposalId);
    proposalStore.reject(proposalId);
    if (outcome.changed) {
      applyModelState(outcome.model, {});
    }
    pushUndoEntry({
      beforeModel,
      afterModel: currentModel,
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
    });
    emitState();
    return true;
  }

  function acceptAllProposals(batchId?: string): number {
    if (disposed) return 0;
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId);
    if (targets.length === 0) return 0;

    const beforeModel = currentModel;
    const beforeSourceBytes = sourceBytes;
    const beforeBasePackage = basePackage;
    const beforeDirty = [...dirtySet];
    const beforeStructural = hasStructuralChange;
    const beforePackageFallback = requiresPackageFallback;
    const beforeProposals = proposalStore.getAll();
    const beforeRollbackTargets = snapshotRollbackTargets();

    let workingModel = beforeModel;
    let workingSourceBytes = beforeSourceBytes;
    let workingBasePackage = beforeBasePackage;
    let resetDirtyOnMerge = false;
    let anyChanged = false;
    for (const target of targets) {
      const outcome = applySingleAccept(workingModel, target.id);
      if (outcome.changed) {
        workingModel = outcome.model;
        anyChanged = true;
      }
      proposalStore.accept(target.id);
    }

    if (anyChanged) {
      applyModelState(workingModel, {});
    }
    pushUndoEntry({
      beforeModel,
      afterModel: currentModel,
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
    });
    emitState();
    return targets.length;
  }

  function rejectAllProposals(batchId?: string): number {
    if (disposed) return 0;
    const targets = proposalStore
      .getPending()
      .filter((p) => batchId === undefined || p.batchId === batchId);
    if (targets.length === 0) return 0;

    const beforeModel = currentModel;
    const beforeSourceBytes = sourceBytes;
    const beforeBasePackage = basePackage;
    const beforeDirty = [...dirtySet];
    const beforeStructural = hasStructuralChange;
    const beforePackageFallback = requiresPackageFallback;
    const beforeProposals = proposalStore.getAll();
    const beforeRollbackTargets = snapshotRollbackTargets();

    let workingModel = beforeModel;
    let workingSourceBytes = beforeSourceBytes;
    let workingBasePackage = beforeBasePackage;
    let resetDirtyOnMerge = false;
    let anyChanged = false;
    for (let i = targets.length - 1; i >= 0; i -= 1) {
      const target = targets[i]!;
      const outcome = applySingleReject(workingModel, target.id);
      if (outcome.changed) {
        workingModel = outcome.model;
        anyChanged = true;
      }
      proposalStore.reject(target.id);
    }

    if (anyChanged) {
      applyModelState(workingModel, {});
    }
    pushUndoEntry({
      beforeModel,
      afterModel: currentModel,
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
    });
    emitState();
    return targets.length;
  }

  function undo(): boolean {
    if (disposed) return false;
    const entry = undoStack.pop();
    if (!entry) return false;
    redoStack.push(entry);
    dirtySet.clear();
    for (const idx of entry.beforeDirty) dirtySet.add(idx);
    hasStructuralChange = entry.beforeStructural;
    requiresPackageFallback = entry.beforePackageFallback;
    if (entry.beforeSourceBytes !== undefined) sourceBytes = entry.beforeSourceBytes;
    if (entry.beforeBasePackage !== undefined) basePackage = entry.beforeBasePackage;
    currentModel = entry.beforeModel;
    revisionCounter += 1;
    replaceProposalStoreSnapshot(entry.beforeProposals);
    restoreRollbackTargets(entry.beforeRollbackTargets);
    options.onModelChange?.(entry.beforeModel, {
      dirtyNodeIndexes: getDirtyNodeIndexes(),
      structuralChange: hasStructuralChange,
    });
    emitState();
    return true;
  }

  function redo(): boolean {
    if (disposed) return false;
    const entry = redoStack.pop();
    if (!entry) return false;
    undoStack.push(entry);
    dirtySet.clear();
    for (const idx of entry.afterDirty) dirtySet.add(idx);
    hasStructuralChange = entry.afterStructural;
    requiresPackageFallback = entry.afterPackageFallback;
    if (entry.afterSourceBytes !== undefined) sourceBytes = entry.afterSourceBytes;
    if (entry.afterBasePackage !== undefined) basePackage = entry.afterBasePackage;
    currentModel = entry.afterModel;
    revisionCounter += 1;
    replaceProposalStoreSnapshot(entry.afterProposals);
    restoreRollbackTargets(entry.afterRollbackTargets);
    options.onModelChange?.(entry.afterModel, {
      dirtyNodeIndexes: getDirtyNodeIndexes(),
      structuralChange: hasStructuralChange,
    });
    emitState();
    return true;
  }

  async function toBytes(exportOptions?: OfficeExportBytesOptions): Promise<Uint8Array> {
    if (disposed) {
      throw createDisposedError();
    }
    if (exportOptions?.signal?.aborted) {
      const err = new Error("DOCX export was aborted") as Error & { errorCode: OfficeAgentErrorCode };
      err.name = "AbortError";
      err.errorCode = "ABORTED";
      throw err;
    }
    const convertedFromLegacy = detectedIsConvertedFromLegacy === true;
    if (
      sourceBytes &&
      !convertedFromLegacy &&
      isZipBytes(sourceBytes) &&
      exportOptions?.mode !== "rewrite"
    ) {
      return exportDocxBytePreserving(currentModel, {
        baseBytes: sourceBytes,
        basePackage,
        dirtyNodeIndexes: dirtySet,
        forceFullSerialize: hasStructuralChange || requiresPackageFallback,
      });
    }
    const buffer = await serializeDocx(currentModel, basePackage);
    return new Uint8Array(buffer);
  }

  async function saveToLocal(saveOptions?: OfficeSaveLocalOptions): Promise<OfficeSaveLocalResult> {
    const bytes = await toBytes(saveOptions);
    return saveBytesToLocal(bytes, {
      ...saveOptions,
      fileName: ensureDocxFileName(saveOptions?.fileName ?? resolvedFileName),
      mimeType: saveOptions?.mimeType?.trim() || DOCX_MIME_TYPE,
    });
  }

  function markClean(): void {
    if (disposed) return;
    dirtySet.clear();
    hasStructuralChange = false;
    requiresPackageFallback = false;
    isDirtyFlag = false;
    emitState();
  }

  function clearProposals(batchId?: string): number {
    if (disposed) return 0;
    const removed = proposalStore.clear(batchId);
    if (removed > 0) {
      for (const id of [...rollbackById.keys()]) {
        if (!proposalStore.getById(id)) {
          rollbackById.delete(id);
        }
      }
      emitState();
    }
    return removed;
  }

  async function dispose(): Promise<void> {
    if (disposed) return;
    disposed = true;
    stateListeners.clear();
    await transactionQueue;
    undoStack.length = 0;
    redoStack.length = 0;
    rollbackById.clear();
    proposalStore.clear();
    sourceBytes = undefined;
    basePackage = undefined;
  }

  const session: HeadlessDocxAgentSession = {
    format: "docx",
    get sourceFormat() {
      return detectedSourceFormat;
    },
    get defaultExportFormat() {
      return resolvedDefaultExportFormat;
    },
    get isConvertedFromLegacy() {
      return detectedIsConvertedFromLegacy;
    },
    getModel: () => currentModel,
    getState: buildState,
    subscribe(listener) {
      if (disposed) return () => undefined;
      stateListeners.add(listener);
      return () => {
        stateListeners.delete(listener);
      };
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
    getDirtyNodeIndexes,
    getDocumentRevision,
    getTrackedChanges: () => collectTrackedChangesFromModel(currentModel),
    getProposals: () => proposalStore.getAll(),
    getPendingProposals: () => proposalStore.getPending(),
    markClean,
    clearProposals,
    isDisposed: () => disposed,
    dispose,
    [ASYNC_DISPOSE_SYMBOL]: dispose,
  } as HeadlessDocxAgentSession;

  return session;
}

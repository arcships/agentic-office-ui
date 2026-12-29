/**
 * @arcships/vue-pdf/headless
 *
 * Zero-Vue headless PDF agent session and PDFium worker runtime entry.
 * Contains no Vue component imports and no internal runtime dependencies.
 */

import {
  PDF_AGENT_TOOLS,
  createPdfAgentSession,
  extractPdfSubsetPages,
  validatePdfAgentToolCall,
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
  type PdfAgentSessionHost,
  type PdfAgentSessionOptions,
  type PdfEditableSession,
  type PdfHistoryEntry,
} from "./pdf/pdf-agent"
import {
  bundledPdfiumWasmUrl,
  createPdfRenderRuntime,
  disposeSharedPdfiumEngines,
  type PdfFormFieldDescriptor,
  type PdfFormFieldOption,
  type PdfFormFieldType,
  type PdfFormFieldValue,
  type PdfOpenDocumentOptions,
  type PdfPasswordHandler,
  type PdfPasswordRequest,
  type PdfRenderAnnotation,
  type PdfRenderDocument,
  type PdfRenderErrorCode,
  type PdfRenderPageInfo,
  type PdfRenderRect,
  type PdfRenderRuntime,
  type PdfRenderRuntimeConfig,
  type PdfRotation,
} from "./pdf/pdf-render-runtime"
import type { PdfSaveOptions, PdfSaveResult } from "./pdf/pdf-mutation-runtime"

export {
  PDF_AGENT_TOOLS,
  bundledPdfiumWasmUrl,
  createPdfAgentSession,
  createPdfRenderRuntime,
  disposeSharedPdfiumEngines,
  extractPdfSubsetPages,
  validatePdfAgentToolCall,
}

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
  PdfAgentSessionHost,
  PdfAgentSessionOptions,
  PdfEditableSession,
  PdfFormFieldDescriptor,
  PdfFormFieldOption,
  PdfFormFieldType,
  PdfFormFieldValue,
  PdfHistoryEntry,
  PdfOpenDocumentOptions,
  PdfPasswordHandler,
  PdfPasswordRequest,
  PdfRenderAnnotation,
  PdfRenderDocument,
  PdfRenderErrorCode,
  PdfRenderPageInfo,
  PdfRenderRect,
  PdfRenderRuntime,
  PdfRenderRuntimeConfig,
  PdfRotation,
  PdfSaveOptions,
  PdfSaveResult,
}

export type HeadlessPdfSessionSource =
  | Uint8Array
  | ArrayBuffer
  | Blob
  | { bytes: Uint8Array | ArrayBuffer; fileName?: string; password?: string }

export interface HeadlessPdfSessionOptions extends PdfAgentSessionOptions {
  /** Override URL for the bundled PDFium WASM binary. */
  wasmUrl?: string
  /** Reuse a ref-counted shared PDFium Worker engine (defaults to `true`). */
  reuseEngine?: boolean
  /** Password for encrypted documents. */
  password?: string
  /** Optional interactive password handler for encrypted documents. */
  onPassword?: PdfPasswordHandler
  /** Per-operation timeout in milliseconds. */
  operationTimeoutMs?: number
  /** Maximum pixel budget per rendered page. */
  maxRenderPixels?: number
  /** Maximum password attempts per open call. */
  maxPasswordAttempts?: number
  /** Optional self-hosted font fallback configuration. */
  fontFallback?: PdfRenderRuntimeConfig["fontFallback"]
  /** Optional abort signal for the initial openDocument call. */
  signal?: AbortSignal
}

export interface HeadlessPdfAgentSession extends Omit<PdfEditableSession, "dispose"> {
  readonly runtime: PdfRenderRuntime
  readonly document: PdfRenderDocument
  dispose(): Promise<void>
}

const ASYNC_DISPOSE_SYMBOL: symbol = (() => {
  if (typeof Symbol !== "undefined") {
    const candidate: unknown = Reflect.get(Symbol, "asyncDispose")
    if (typeof candidate === "symbol") return candidate
  }
  return Symbol.for("Symbol.asyncDispose")
})()

function isBlobLike(value: unknown): value is Blob {
  return typeof Blob !== "undefined" && value instanceof Blob
}

function isBytesSourceObject(
  value: unknown,
): value is { bytes: Uint8Array | ArrayBuffer; fileName?: string; password?: string } {
  return Boolean(
    value &&
    typeof value === "object" &&
    "bytes" in value &&
    ((value as { bytes?: unknown }).bytes instanceof Uint8Array ||
      (value as { bytes?: unknown }).bytes instanceof ArrayBuffer),
  )
}

function toStandaloneArrayBuffer(data: Uint8Array | ArrayBuffer): ArrayBuffer {
  if (data instanceof Uint8Array) {
    const copy = new Uint8Array(data.byteLength)
    copy.set(data)
    return copy.buffer
  }
  return data.slice(0)
}

async function resolvePdfSource(
  source: HeadlessPdfSessionSource,
  options: HeadlessPdfSessionOptions,
): Promise<{ buffer: ArrayBuffer; fileName?: string; password?: string }> {
  if (isBlobLike(source)) {
    const raw = await source.arrayBuffer()
    return {
      buffer: toStandaloneArrayBuffer(raw),
      fileName: options.fileName,
      password: options.password,
    }
  }
  if (isBytesSourceObject(source)) {
    return {
      buffer: toStandaloneArrayBuffer(source.bytes),
      fileName: options.fileName ?? source.fileName,
      password: options.password ?? source.password,
    }
  }
  return {
    buffer: toStandaloneArrayBuffer(source),
    fileName: options.fileName,
    password: options.password,
  }
}

/**
 * Create a standalone, zero-Vue headless PDF agent session backed by the
 * PDFium Worker runtime (no `<canvas>` DOM required).
 *
 * Calling `dispose()` (or `await using`) closes the open document and releases
 * the runtime's ref-counted shared PDFium Worker engine.
 */
export async function createHeadlessPdfAgentSession(
  source: HeadlessPdfSessionSource,
  options: HeadlessPdfSessionOptions = {},
): Promise<HeadlessPdfAgentSession> {
  const { buffer, fileName, password } = await resolvePdfSource(source, options)

  const runtime = createPdfRenderRuntime({
    wasmUrl: options.wasmUrl,
    reuseEngine: options.reuseEngine ?? true,
    password,
    onPassword: options.onPassword,
    operationTimeoutMs: options.operationTimeoutMs,
    maxRenderPixels: options.maxRenderPixels,
    maxPasswordAttempts: options.maxPasswordAttempts,
    fontFallback: options.fontFallback,
  })

  let openDoc: PdfRenderDocument
  try {
    openDoc = await runtime.openDocument(buffer, {
      password,
      onPassword: options.onPassword,
      signal: options.signal,
    })
  } catch (error) {
    await runtime.dispose()
    throw error
  }

  const baseSession = createPdfAgentSession(
    {
      getRuntime: () => runtime,
      getDocument: () => openDoc,
      fileName: () => fileName,
      author: () => options.defaultAuthor,
      sourceFormat: () => options.sourceFormat ?? "pdf",
      isConvertedFromLegacy: () => options.isConvertedFromLegacy ?? false,
    },
    {
      defaultAuthor: options.defaultAuthor,
      defaultMode: options.defaultMode,
      fileName,
      sourceFormat: options.sourceFormat,
      isConvertedFromLegacy: options.isConvertedFromLegacy,
      maxHistory: options.maxHistory,
    },
  )

  let disposePromise: Promise<void> | undefined
  const dispose = (): Promise<void> => {
    if (!disposePromise) {
      disposePromise = (async () => {
        baseSession.dispose()
        try {
          await runtime.closeDocument(openDoc)
        } catch {
          // Best-effort close before releasing the runtime / shared engine.
        } finally {
          await runtime.dispose()
        }
      })()
    }
    return disposePromise
  }

  const session: HeadlessPdfAgentSession = {
    format: "pdf",
    runtime,
    document: openDoc,
    getState: baseSession.getState,
    subscribe: baseSession.subscribe,
    getAgentTools: baseSession.getAgentTools,
    applyAgentTransaction: baseSession.applyAgentTransaction,
    acceptProposal: baseSession.acceptProposal,
    rejectProposal: baseSession.rejectProposal,
    acceptAllProposals: baseSession.acceptAllProposals,
    rejectAllProposals: baseSession.rejectAllProposals,
    undo: baseSession.undo,
    redo: baseSession.redo,
    toBytes: baseSession.toBytes,
    saveToLocal: baseSession.saveToLocal,
    recordMutation: baseSession.recordMutation,
    waitForIdle: baseSession.waitForIdle,
    getProposals: baseSession.getProposals,
    getLastSaveResult: baseSession.getLastSaveResult,
    saveDocument: baseSession.saveDocument,
    getDocumentRevision: baseSession.getDocumentRevision,
    dispose,
  }

  Object.defineProperty(session, ASYNC_DISPOSE_SYMBOL, {
    value: () => dispose(),
    configurable: true,
    enumerable: false,
    writable: true,
  })

  return session
}

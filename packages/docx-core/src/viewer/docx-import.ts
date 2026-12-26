import type { DocModel } from "../engine/types";
import type { OoxmlPackage } from "../engine/ooxml-core";
import {
  initWasm,
  isUsAsciiEncodingError,
  normalizeUsAsciiXmlDeclarations,
} from "../engine/wasm";
import {
  buildDocumentSourceGraph,
  type DocumentSourceGraph,
} from "../blocks/source-graph";
import {
  OfficeLoadError,
  validateOfficeArchive,
} from "@arcships/office-runtime";
import {
  assertDocxModelBudget,
  assertDocxParseTime,
  resolveDocxRuntimeLimits,
  type DocxRuntimeLimits,
} from "../resource-limits";
import { validateDocxImageAssets } from "../image-budget";
import {
  canUseConfiguredWasmSourceInWorker,
  getConfiguredWorkerWasmSource,
  type WorkerWasmSource,
} from "./wasm-source";
import { isUiEnvironment } from "./runtime-environment";
import { bundledDocxWasmUrl } from "./bundled-assets";
import { tryImportNonOoxmlDocument } from "./format-dispatch";

export type DocxImportSource = "worker" | "main-thread";

export type DocxImportErrorCode =
  | "ABORTED"
  | "STALE_RESULT"
  | "SOURCE_NOT_ALLOWED"
  | "FETCH_FAILED"
  | "LIMIT_EXCEEDED"
  | "IMAGE_LIMIT_EXCEEDED"
  | "INVALID_IMAGE"
  | "IMAGE_DECODE_FAILED"
  | "WORKER_UNAVAILABLE"
  | "WASM_LOAD_FAILED"
  | "PARSE_FAILED"
  | "TIMEOUT"
  | "RUNTIME_DISPOSED";

/** A stable, user-visible error shape for DOCX loading failures. */
export class DocxImportError extends Error {
  readonly code: DocxImportErrorCode;
  readonly phase?: string;
  readonly limit?: string;
  readonly actual?: number;
  readonly allowed?: number;

  constructor(
    code: DocxImportErrorCode,
    message: string,
    details: {
      phase?: string;
      limit?: string;
      actual?: number;
      allowed?: number;
    } = {},
  ) {
    super(message);
    this.name = "DocxImportError";
    this.code = code;
    this.phase = details.phase;
    this.limit = details.limit;
    this.actual = details.actual;
    this.allowed = details.allowed;
  }
}

export interface DocxImportResult {
  package: OoxmlPackage;
  model: DocModel;
  source: DocxImportSource;
  timings?: DocxImportWorkerTimings;
  sourceFormat?: string;
  defaultExportFormat?: "docx";
  isConvertedFromLegacy?: boolean;
}

export type DocxImportDiagnosticType =
  | "load-start"
  | "worker-created"
  | "worker-success"
  | "worker-error"
  | "main-thread-start"
  | "main-thread-success"
  | "main-thread-fallback"
  | "aborted";

/**
 * This event deliberately contains execution metadata only. It never includes
 * document text, package contents, or an unredacted input URL.
 */
export interface DocxImportDiagnostic {
  type: DocxImportDiagnosticType;
  runtimeId?: string;
  requestId: string;
  source?: DocxImportSource;
  wasmUrl?: string;
  workerUrl?: string;
  code?: DocxImportErrorCode;
  message?: string;
  timings?: DocxImportWorkerTimings;
}

export interface DocxImportOptions {
  signal?: AbortSignal;
  transferBuffer?: boolean;
  /** Set to false only when the caller explicitly wants main-thread parsing. */
  useWorker?: boolean;
  /** Per-call worker factory; the runtime uses this for instance isolation. */
  workerFactory?: () => Worker;
  /** Diagnostic-only URL for a custom worker factory. */
  workerUrl?: string;
  /** A worker-transferable WASM source shared by the caller and Worker. */
  wasmSource?: WorkerWasmSource;
  /**
   * Opt-in, bounded fallback for headless hosts without a Worker. UI
   * environments (document/window) never use it because the synchronous WASM
   * parse would block the page.
   */
  allowMainThreadFallback?: boolean;
  mainThreadFallbackMaxBytes?: number;
  /** Snapshot into this import call; runtime callers normally configure it once. */
  limits?: DocxRuntimeLimits;
  onDiagnostic?: (event: DocxImportDiagnostic) => void;
  /**
   * Receives the source graph after a successful DOCX import. The graph is
   * large (one node per XML construct), so it is built only when a callback is
   * configured. Diagnostics never change the import result.
   */
  onSourceGraph?: (graph: DocumentSourceGraph) => void;
  /** Supplied by an instance runtime; direct calls receive a unique id. */
  requestId?: string;
  /** Optional file name used to distinguish `.wps`/`.wpt`/`.doc`/`.dot` metadata on OLE2 containers. */
  fileName?: string;
}

export interface DocxImportWorkerTimings {
  totalMs: number;
  parseMs: number;
  buildModelMs: number;
}

export interface DocxImportWorkerRequest {
  id: string;
  type: "import-docx";
  buffer: ArrayBuffer;
  wasmSource: WorkerWasmSource;
  limits: Readonly<DocxRuntimeLimits>;
  /** Build the optional source graph in the Worker rather than the host. */
  sourceGraph?: boolean;
  fileName?: string;
}

export interface DocxImportWorkerSuccessResponse {
  id: string;
  type: "success";
  package: OoxmlPackage;
  model: DocModel;
  timings: DocxImportWorkerTimings;
  sourceGraph?: DocumentSourceGraph;
  sourceFormat?: string;
  defaultExportFormat?: "docx";
  isConvertedFromLegacy?: boolean;
}

export interface DocxImportWorkerErrorResponse {
  id: string;
  type: "error";
  error: {
    code?: DocxImportErrorCode;
    name?: string;
    message: string;
    stack?: string;
    phase?: string;
    limit?: string;
    actual?: number;
    allowed?: number;
  };
}

export type DocxImportWorkerResponse =
  | DocxImportWorkerSuccessResponse
  | DocxImportWorkerErrorResponse;

function createRequestId(): string {
  if (typeof crypto !== "undefined" && typeof crypto.randomUUID === "function") {
    return crypto.randomUUID();
  }
  return `docx-${Date.now()}-${Math.random().toString(36).slice(2)}`;
}

function createAbortError(): DocxImportError {
  const error = new DocxImportError("ABORTED", "DOCX import was aborted");
  error.name = "AbortError";
  return error;
}

function createParseTimeoutError(
  limits: Readonly<DocxRuntimeLimits>,
  elapsedMs: number,
): DocxImportError {
  const allowed = limits.maxParseMs ?? 0;
  return new DocxImportError(
    "TIMEOUT",
    `DOCX 解析耗时超过 ${allowed} 毫秒。`,
    {
      phase: "parse",
      limit: "maxParseMs",
      actual: Math.max(elapsedMs, allowed + 1),
      allowed,
    },
  );
}

interface MainThreadParseDeadline {
  signal: AbortSignal | undefined;
  timedOut(): boolean;
  dispose(): void;
}

/**
 * A main-thread parse cannot be preempted while synchronous WASM work runs,
 * but a deadline still aborts interruptible stages (WASM initialization and
 * archive validation) and lets every stage boundary reject a late result.
 */
function createMainThreadParseDeadline(
  signal: AbortSignal | undefined,
  limits: Readonly<DocxRuntimeLimits>,
): MainThreadParseDeadline {
  const allowed = limits.maxParseMs;
  if (allowed === undefined) {
    return { signal, timedOut: () => false, dispose: () => undefined };
  }

  const controller = new AbortController();
  let timedOut = false;
  const forwardAbort = (): void => controller.abort();
  if (signal) {
    if (signal.aborted) controller.abort();
    else signal.addEventListener("abort", forwardAbort, { once: true });
  }
  const timer = setTimeout(() => {
    timedOut = true;
    controller.abort();
  }, allowed);

  return {
    signal: controller.signal,
    timedOut: () => timedOut,
    dispose(): void {
      clearTimeout(timer);
      signal?.removeEventListener("abort", forwardAbort);
    },
  };
}

export function classifyDocxImportErrorCode(error: unknown): DocxImportErrorCode {
  if (error instanceof DocxImportError) {
    return error.code;
  }

  if (error instanceof WebAssembly.CompileError) {
    return "WASM_LOAD_FAILED";
  }

  const message = error instanceof Error ? error.message : String(error);
  return /webassembly|wasm|instantiate|magic word/i.test(message)
    ? "WASM_LOAD_FAILED"
    : "PARSE_FAILED";
}

function toDocxImportError(
  error: unknown,
  fallbackCode: DocxImportErrorCode = "PARSE_FAILED",
): DocxImportError {
  if (error instanceof DocxImportError) {
    return error;
  }

  if (error instanceof OfficeLoadError) {
    const mappedCode: DocxImportErrorCode = error.code === "ABORTED"
      ? "ABORTED"
      : error.code === "TIMEOUT"
        ? "TIMEOUT"
      : error.code === "LIMIT_EXCEEDED"
        ? "LIMIT_EXCEEDED"
      : error.code === "IMAGE_LIMIT_EXCEEDED"
        ? "IMAGE_LIMIT_EXCEEDED"
      : error.code === "INVALID_IMAGE"
        ? "INVALID_IMAGE"
      : error.code === "IMAGE_DECODE_FAILED"
        ? "IMAGE_DECODE_FAILED"
        : "PARSE_FAILED";
    const wrapped = new DocxImportError(mappedCode, error.message, {
      phase: error.phase,
      limit: error.limit,
      actual: error.actual,
      allowed: error.allowed,
    });
    (wrapped as Error & { cause?: unknown }).cause = error;
    return wrapped;
  }

  const message = error instanceof Error ? error.message : String(error);
  const wrapped = new DocxImportError(
    error instanceof Error ? classifyDocxImportErrorCode(error) : fallbackCode,
    message,
  );
  if (error instanceof Error && error.stack) {
    wrapped.stack = error.stack;
  }
  return wrapped;
}

function errorFromWorkerResponse(
  response: DocxImportWorkerErrorResponse,
): DocxImportError {
  const error = new DocxImportError(
    response.error.code ?? "PARSE_FAILED",
    response.error.message,
    {
      phase: response.error.phase,
      limit: response.error.limit,
      actual: response.error.actual,
      allowed: response.error.allowed,
    },
  );
  if (response.error.stack) {
    error.stack = response.error.stack;
  }
  return error;
}

function reportDiagnostic(options: DocxImportOptions, event: DocxImportDiagnostic): void {
  try {
    options.onDiagnostic?.(event);
  } catch {
    // Diagnostics must not change a document loading result.
  }
}

function reportSourceGraph(
  options: DocxImportOptions,
  graph: DocumentSourceGraph | undefined,
): void {
  if (!graph || !options.onSourceGraph) return;
  try {
    options.onSourceGraph(graph);
  } catch {
    // Diagnostics must not change a document loading result.
  }
}

function reportPackageSourceGraph(options: DocxImportOptions, pkg: OoxmlPackage): void {
  if (!options.onSourceGraph) return;
  try {
    reportSourceGraph(options, buildDocumentSourceGraph(pkg));
  } catch {
    // A source graph is optional diagnostics; never fail the import for it.
  }
}

function isFallbackAllowed(buffer: ArrayBuffer, options: DocxImportOptions): boolean {
  const maxBytes = options.mainThreadFallbackMaxBytes ?? 0;
  return (
    options.allowMainThreadFallback === true &&
    Number.isFinite(maxBytes) &&
    maxBytes > 0 &&
    buffer.byteLength <= maxBytes
  );
}

function resolveWorkerWasmSource(options: DocxImportOptions): WorkerWasmSource {
  if (options.wasmSource !== undefined) {
    return options.wasmSource;
  }

  if (!canUseConfiguredWasmSourceInWorker()) {
    throw new DocxImportError(
      "WASM_LOAD_FAILED",
      "The configured DOCX WASM source cannot be transferred to the Worker.",
    );
  }

  return getConfiguredWorkerWasmSource() ?? bundledDocxWasmUrl;
}

/**
 * Create the Worker bundled with this package. The static URL is intentional:
 * Vite can discover it for applications, and tsup emits the matching file for
 * direct package consumers.
 */
export function createBundledDocxWorker(): Worker {
  return new Worker(new URL("./docx-import-worker.js", import.meta.url), {
    type: "module",
    name: "@arcships/docx-core-import",
  });
}

/**
 * Idle timeout for the single warm default bundled DOCX import Worker.
 * Keeps `docx-import-worker.js` and `docx_wasm_bg.wasm` warm across rapid
 * document switches/tab toggles without leaking idle Workers forever.
 */
const DOCX_IMPORT_WORKER_IDLE_MS = 30_000;

interface IdleDocxImportWorkerEntry {
  key: string;
  worker: Worker;
  timer: ReturnType<typeof setTimeout>;
}

let idleDocxImportWorker: IdleDocxImportWorkerEntry | undefined;

function evictIdleDocxImportWorker(): void {
  const entry = idleDocxImportWorker;
  if (!entry) return;
  idleDocxImportWorker = undefined;
  clearTimeout(entry.timer);
  try {
    entry.worker.terminate();
  } catch {
    // Best-effort termination.
  }
}

function checkoutIdleDocxImportWorker(key: string): Worker | undefined {
  const entry = idleDocxImportWorker;
  if (!entry) return undefined;
  if (entry.key !== key) {
    evictIdleDocxImportWorker();
    return undefined;
  }
  idleDocxImportWorker = undefined;
  clearTimeout(entry.timer);
  return entry.worker;
}

function parkIdleDocxImportWorker(key: string, worker: Worker): void {
  evictIdleDocxImportWorker();
  const timer = setTimeout(() => {
    if (idleDocxImportWorker?.worker === worker) {
      evictIdleDocxImportWorker();
    }
  }, DOCX_IMPORT_WORKER_IDLE_MS);
  const timerObj = timer as unknown as { unref?: () => void };
  if (typeof timerObj.unref === "function") {
    timerObj.unref();
  }
  idleDocxImportWorker = { key, worker, timer };
}

/** Terminate any parked default bundled DOCX import Worker immediately. */
export function disposeDocxImportWorkerPool(): void {
  evictIdleDocxImportWorker();
}

function createWorkerFromUrl(url: string): Worker {
  return new Worker(url, {
    type: "module",
    name: "@arcships/docx-core-import",
  });
}

async function importDocxOnMainThread(
  buffer: ArrayBuffer,
  signal: AbortSignal | undefined,
  wasmSource: WorkerWasmSource | undefined,
  options: DocxImportOptions,
  requestId: string,
  limits: Readonly<DocxRuntimeLimits>,
): Promise<DocxImportResult> {
  if (isUiEnvironment()) {
    throw new DocxImportError(
      "WORKER_UNAVAILABLE",
      "Synchronous main-thread DOCX parsing is disabled in UI environments.",
    );
  }
  if (signal?.aborted) {
    throw createAbortError();
  }

  reportDiagnostic(options, {
    type: "main-thread-start",
    requestId,
    source: "main-thread",
    wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
  });

  const startedAt = performanceNow();
  const deadline = createMainThreadParseDeadline(signal, limits);
  const assertWithinBudget = (): void => {
    if (signal?.aborted) {
      throw createAbortError();
    }
    assertDocxParseTime(performanceNow() - startedAt, limits);
  };
  try {
    assertWithinBudget();
    const converted = await tryImportNonOoxmlDocument(buffer, limits, {
      signal: deadline.signal,
      fileName: options.fileName,
    });
    if (converted) {
      assertWithinBudget();
      const finishedAt = performanceNow();
      assertDocxModelBudget(converted.model, limits);
      assertDocxParseTime(finishedAt - startedAt, limits);
      const convertedResult: DocxImportResult = {
        package: converted.package,
        model: converted.model,
        source: "main-thread",
        sourceFormat: converted.sourceFormat,
        defaultExportFormat: converted.defaultExportFormat,
        isConvertedFromLegacy: converted.isConvertedFromLegacy,
        timings: {
          totalMs: finishedAt - startedAt,
          parseMs: finishedAt - startedAt,
          buildModelMs: 0,
        },
      };
      reportDiagnostic(options, {
        type: "main-thread-success",
        requestId,
        source: "main-thread",
        wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
        timings: convertedResult.timings,
      });
      return convertedResult;
    }
    let archiveBuffer = buffer;
    try {
      validateOfficeArchive(archiveBuffer, limits, { format: "docx", signal: deadline.signal });
    } catch (error) {
      if (!isUsAsciiEncodingError(error)) throw error;
      const normalized = normalizeUsAsciiXmlDeclarations(new Uint8Array(archiveBuffer));
      if (!normalized) throw error;
      archiveBuffer = normalized.buffer.slice(
        normalized.byteOffset,
        normalized.byteOffset + normalized.byteLength,
      ) as ArrayBuffer;
      validateOfficeArchive(archiveBuffer, limits, { format: "docx", signal: deadline.signal });
    }
    assertWithinBudget();
    const [{ parseDocx }, { buildDocModel }] = await Promise.all([
      import("../engine/ooxml-core"),
      import("../engine/doc-model"),
    ]);
    assertWithinBudget();
    if (wasmSource !== undefined) {
      await initWasm(wasmSource);
    }
    assertWithinBudget();
    const pkg = await parseDocx(archiveBuffer);
    assertWithinBudget();
    validateDocxImageAssets(pkg, limits);
    assertWithinBudget();
    const parsedAt = performanceNow();

    const model = await buildDocModel(pkg);
    assertWithinBudget();
    const finishedAt = performanceNow();
    assertDocxModelBudget(model, limits);
    assertDocxParseTime(finishedAt - startedAt, limits);

    const result: DocxImportResult = {
      package: pkg,
      model,
      source: "main-thread",
      timings: {
        totalMs: finishedAt - startedAt,
        parseMs: parsedAt - startedAt,
        buildModelMs: finishedAt - parsedAt,
      },
    };
    reportDiagnostic(options, {
      type: "main-thread-success",
      requestId,
      source: "main-thread",
      wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
      timings: result.timings,
    });
    reportPackageSourceGraph(options, pkg);
    return result;
  } catch (error) {
    let normalized = toDocxImportError(error);
    if (deadline.timedOut() && normalized.code === "ABORTED") {
      normalized = createParseTimeoutError(limits, performanceNow() - startedAt);
    }
    if (normalized.code === "ABORTED") {
      reportDiagnostic(options, {
        type: "aborted",
        requestId,
        source: "main-thread",
        code: normalized.code,
      });
    }
    throw normalized;
  } finally {
    deadline.dispose();
  }
}

function performanceNow(): number {
  return typeof performance !== "undefined" &&
    typeof performance.now === "function"
    ? performance.now()
    : Date.now();
}

function workerUnavailableError(error?: unknown): DocxImportError {
  const message = error instanceof Error && error.message
    ? `DOCX import Worker could not start: ${error.message}`
    : "DOCX import Worker is unavailable in this environment.";
  return new DocxImportError("WORKER_UNAVAILABLE", message);
}

async function handleWorkerUnavailable(
  buffer: ArrayBuffer,
  options: DocxImportOptions,
  requestId: string,
  wasmSource: WorkerWasmSource | undefined,
  error?: unknown,
): Promise<DocxImportResult> {
  const unavailable = workerUnavailableError(error);
  reportDiagnostic(options, {
    type: "worker-error",
    requestId,
    source: "worker",
    wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
    workerUrl: options.workerUrl,
    code: unavailable.code,
    message: unavailable.message,
  });

  if (!isFallbackAllowed(buffer, options)) {
    throw unavailable;
  }

  // A browser has a UI thread that the synchronous WASM parse would block.
  // Refuse the fallback there even when the caller opted in.
  if (isUiEnvironment()) {
    throw unavailable;
  }

  reportDiagnostic(options, {
    type: "main-thread-fallback",
    requestId,
    source: "main-thread",
    wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
    code: unavailable.code,
    message: unavailable.message,
  });
  return importDocxOnMainThread(
    buffer,
    options.signal,
    wasmSource,
    options,
    requestId,
    resolveDocxRuntimeLimits(options.limits),
  );
}

export async function importDocxBuffer(
  buffer: ArrayBuffer,
  options: DocxImportOptions = {},
): Promise<DocxImportResult> {
  const requestId = options.requestId ?? createRequestId();
  const limits = resolveDocxRuntimeLimits(options.limits);
  if (options.signal?.aborted) {
    const error = createAbortError();
    reportDiagnostic(options, { type: "aborted", requestId, code: error.code });
    throw error;
  }

  if (options.useWorker === false) {
    if (isUiEnvironment()) {
      const error = new DocxImportError(
        "WORKER_UNAVAILABLE",
        "Synchronous main-thread DOCX parsing is disabled in UI environments; use the default Worker path.",
      );
      reportDiagnostic(options, {
        type: "worker-error",
        requestId,
        source: "main-thread",
        code: error.code,
        message: error.message,
      });
      throw error;
    }
    reportDiagnostic(options, {
      type: "load-start",
      requestId,
      source: "main-thread",
    });
    const wasmSource = options.wasmSource ?? getConfiguredWorkerWasmSource();
    return importDocxOnMainThread(buffer, options.signal, wasmSource, options, requestId, limits);
  }

  let wasmSource: WorkerWasmSource;
  try {
    wasmSource = resolveWorkerWasmSource(options);
  } catch (error) {
    const normalized = toDocxImportError(error, "WASM_LOAD_FAILED");
    reportDiagnostic(options, {
      type: "worker-error",
      requestId,
      source: "worker",
      code: normalized.code,
      message: normalized.message,
    });
    throw normalized;
  }

  reportDiagnostic(options, {
    type: "load-start",
    requestId,
    source: "worker",
    wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
    workerUrl: options.workerUrl,
  });

  if (typeof Worker === "undefined") {
    return handleWorkerUnavailable(buffer, options, requestId, wasmSource);
  }

  const canPoolWorker =
    (!options.workerFactory || options.workerFactory === createBundledDocxWorker) &&
    !options.workerUrl &&
    typeof wasmSource === "string";

  let worker: Worker;
  let reusedWorker = false;
  try {
    if (options.workerFactory && !canPoolWorker) {
      worker = options.workerFactory();
    } else if (options.workerUrl) {
      worker = createWorkerFromUrl(options.workerUrl);
    } else {
      const parked = canPoolWorker
        ? checkoutIdleDocxImportWorker(wasmSource as string)
        : undefined;
      if (parked) {
        worker = parked;
        reusedWorker = true;
      } else {
        worker = options.workerFactory ? options.workerFactory() : createBundledDocxWorker();
      }
    }
  } catch (error) {
    return handleWorkerUnavailable(buffer, options, requestId, wasmSource, error);
  }

  if (!reusedWorker) {
    reportDiagnostic(options, {
      type: "worker-created",
      requestId,
      source: "worker",
      wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
      workerUrl: options.workerUrl,
    });
  }

  return new Promise<DocxImportResult>((resolve, reject) => {
    let settled = false;
    let timeout: ReturnType<typeof setTimeout> | undefined;

    const cleanup = (reuse: boolean): void => {
      if (timeout !== undefined) clearTimeout(timeout);
      worker.removeEventListener("message", handleMessage);
      worker.removeEventListener("error", handleError);
      worker.removeEventListener("messageerror", handleMessageError);
      options.signal?.removeEventListener("abort", handleAbort);
      if (reuse && canPoolWorker) {
        parkIdleDocxImportWorker(wasmSource as string, worker);
        return;
      }
      worker.terminate();
    };

    const settle = (resolver: () => void, reuse = false): void => {
      if (settled) {
        return;
      }
      settled = true;
      cleanup(reuse);
      resolver();
    };

    const handleAbort = (): void => {
      const error = createAbortError();
      reportDiagnostic(options, {
        type: "aborted",
        requestId,
        source: "worker",
        code: error.code,
      });
      settle(() => reject(error));
    };

    const rejectWorkerError = (error: DocxImportError): void => {
      reportDiagnostic(options, {
        type: "worker-error",
        requestId,
        source: "worker",
        wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
        workerUrl: options.workerUrl,
        code: error.code,
        message: error.message,
      });
      settle(() => reject(error));
    };

    const timeoutMs = limits.maxParseMs;
    if (timeoutMs !== undefined) {
      timeout = setTimeout(() => {
        rejectWorkerError(new DocxImportError(
          "TIMEOUT",
          `DOCX 解析耗时超过 ${timeoutMs} 毫秒。`,
          {
            phase: "parse",
            limit: "maxParseMs",
            actual: timeoutMs + 1,
            allowed: timeoutMs,
          },
        ));
      }, timeoutMs);
    }

    const handleError = (event: ErrorEvent): void => {
      rejectWorkerError(
        new DocxImportError(
          "WORKER_UNAVAILABLE",
          event.message || "DOCX import Worker failed",
        ),
      );
    };

    const handleMessageError = (): void => {
      rejectWorkerError(
        new DocxImportError(
          "PARSE_FAILED",
          "DOCX import Worker returned an unreadable response",
        ),
      );
    };

    const handleMessage = (event: MessageEvent<DocxImportWorkerResponse>): void => {
      const response = event.data;
      if (!response || response.id !== requestId) {
        return;
      }

      if (response.type === "error") {
        rejectWorkerError(errorFromWorkerResponse(response));
        return;
      }

      reportDiagnostic(options, {
        type: "worker-success",
        requestId,
        source: "worker",
        wasmUrl: typeof wasmSource === "string" ? wasmSource : undefined,
        workerUrl: options.workerUrl,
        timings: response.timings,
      });
      reportSourceGraph(options, response.sourceGraph);
      settle(
        () =>
          resolve({
            package: response.package,
            model: response.model,
            source: "worker",
            timings: response.timings,
            ...(response.sourceFormat !== undefined ? { sourceFormat: response.sourceFormat } : {}),
            ...(response.defaultExportFormat !== undefined ? { defaultExportFormat: response.defaultExportFormat } : {}),
            ...(response.isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy: response.isConvertedFromLegacy } : {}),
          }),
        true,
      );
    };

    worker.addEventListener("message", handleMessage);
    worker.addEventListener("error", handleError);
    worker.addEventListener("messageerror", handleMessageError);
    options.signal?.addEventListener("abort", handleAbort, { once: true });

    try {
      const request: DocxImportWorkerRequest = {
        id: requestId,
        type: "import-docx",
        buffer,
        wasmSource,
        limits,
        ...(options.onSourceGraph ? { sourceGraph: true } : {}),
        ...(options.fileName !== undefined ? { fileName: options.fileName } : {}),
      };
      const transfer = options.transferBuffer ? [buffer] : [];
      worker.postMessage(request, transfer);
    } catch (error) {
      rejectWorkerError(
        toDocxImportError(error, "WORKER_UNAVAILABLE"),
      );
    }
  });
}

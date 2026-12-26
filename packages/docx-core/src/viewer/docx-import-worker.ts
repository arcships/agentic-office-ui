import { buildDocModel } from "../engine/doc-model";
import { parseDocx } from "../engine/ooxml-core";
import {
  isUsAsciiEncodingError,
  normalizeUsAsciiXmlDeclarations,
  setWasmSource,
} from "../engine/wasm";
import { buildDocumentSourceGraph } from "../blocks/source-graph";
import type { DocumentSourceGraph } from "../blocks/source-graph";
import { tryImportNonOoxmlDocument } from "./format-dispatch";
import {
  OfficeLoadError,
  validateOfficeArchive,
} from "@arcships/office-runtime";
import {
  assertDocxModelBudget,
  assertDocxParseTime,
} from "../resource-limits";
import { validateDocxImageAssets } from "../image-budget";

import type {
  DocxImportErrorCode,
  DocxImportWorkerRequest,
  DocxImportWorkerResponse,
  DocxImportWorkerTimings,
} from "./docx-import";

function performanceNow(): number {
  return typeof performance !== "undefined" &&
    typeof performance.now === "function"
    ? performance.now()
    : Date.now();
}

function serializeError(error: unknown): {
  code: DocxImportErrorCode;
  name?: string;
  message: string;
  stack?: string;
  phase?: string;
  limit?: string;
  actual?: number;
  allowed?: number;
} {
  const message = error instanceof Error ? error.message : String(error);
  const code: DocxImportErrorCode =
    error instanceof OfficeLoadError && error.code === "TIMEOUT"
      ? "TIMEOUT"
      : error instanceof OfficeLoadError && error.code === "LIMIT_EXCEEDED"
      ? "LIMIT_EXCEEDED"
      : error instanceof OfficeLoadError && error.code === "IMAGE_LIMIT_EXCEEDED"
      ? "IMAGE_LIMIT_EXCEEDED"
      : error instanceof OfficeLoadError && error.code === "INVALID_IMAGE"
      ? "INVALID_IMAGE"
      : error instanceof OfficeLoadError && error.code === "IMAGE_DECODE_FAILED"
      ? "IMAGE_DECODE_FAILED"
      : error instanceof OfficeLoadError && error.code === "ABORTED"
        ? "ABORTED"
        : error instanceof WebAssembly.CompileError ||
    /webassembly|wasm|instantiate|magic word/i.test(message)
      ? "WASM_LOAD_FAILED"
      : "PARSE_FAILED";

  if (error instanceof Error) {
    return {
      code,
      name: error.name,
      message,
      stack: error.stack,
      ...(error instanceof OfficeLoadError && error.phase ? { phase: error.phase } : {}),
      ...(error instanceof OfficeLoadError && error.limit ? { limit: error.limit } : {}),
      ...(error instanceof OfficeLoadError && error.actual !== undefined ? { actual: error.actual } : {}),
      ...(error instanceof OfficeLoadError && error.allowed !== undefined ? { allowed: error.allowed } : {}),
    };
  }

  return {
    code,
    message,
  };
}

let workerWasmSourceConfigured = false;

self.addEventListener(
  "message",
  async (event: MessageEvent<DocxImportWorkerRequest>) => {
    const request = event.data;
    if (!request || request.type !== "import-docx") {
      return;
    }

    try {
      if (request.wasmSource !== undefined && !workerWasmSourceConfigured) {
        setWasmSource(request.wasmSource);
        workerWasmSourceConfigured = true;
      }
      const startedAt = performanceNow();
      const converted = await tryImportNonOoxmlDocument(request.buffer, request.limits, {
        fileName: request.fileName,
      });
      if (converted) {
        const finishedAt = performanceNow();
        assertDocxModelBudget(converted.model, request.limits);
        assertDocxParseTime(finishedAt - startedAt, request.limits);
        const response: DocxImportWorkerResponse = {
          id: request.id,
          type: "success",
          package: converted.package,
          model: converted.model,
          sourceFormat: converted.sourceFormat,
          defaultExportFormat: converted.defaultExportFormat,
          isConvertedFromLegacy: converted.isConvertedFromLegacy,
          timings: {
            totalMs: finishedAt - startedAt,
            parseMs: finishedAt - startedAt,
            buildModelMs: 0,
          },
        };
        self.postMessage(response);
        return;
      }
      let archiveBuffer = request.buffer;
      try {
        validateOfficeArchive(archiveBuffer, request.limits, { format: "docx" });
      } catch (error) {
        if (!isUsAsciiEncodingError(error)) throw error;
        const normalized = normalizeUsAsciiXmlDeclarations(new Uint8Array(archiveBuffer));
        if (!normalized) throw error;
        archiveBuffer = normalized.buffer.slice(
          normalized.byteOffset,
          normalized.byteOffset + normalized.byteLength,
        ) as ArrayBuffer;
        validateOfficeArchive(archiveBuffer, request.limits, { format: "docx" });
      }
      const pkg = await parseDocx(archiveBuffer);
      validateDocxImageAssets(pkg, request.limits);
      const parsedAt = performanceNow();
      const model = await buildDocModel(pkg);
      const finishedAt = performanceNow();
      assertDocxModelBudget(model, request.limits);
      assertDocxParseTime(finishedAt - startedAt, request.limits);
      const timings: DocxImportWorkerTimings = {
        totalMs: finishedAt - startedAt,
        parseMs: parsedAt - startedAt,
        buildModelMs: finishedAt - parsedAt,
      };
      let sourceGraph: DocumentSourceGraph | undefined;
      if (request.sourceGraph) {
        try {
          sourceGraph = buildDocumentSourceGraph(pkg);
        } catch {
          // An optional diagnostic must not turn a successful import into a failure.
        }
      }
      const response: DocxImportWorkerResponse = {
        id: request.id,
        type: "success",
        package: pkg,
        model,
        timings,
        ...(sourceGraph ? { sourceGraph } : {}),
      };
      self.postMessage(response);
    } catch (error) {
      const response: DocxImportWorkerResponse = {
        id: request.id,
        type: "error",
        error: serializeError(error),
      };
      self.postMessage(response);
    }
  }
);

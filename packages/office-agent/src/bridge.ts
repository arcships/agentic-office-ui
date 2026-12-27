import {
  formatOfficeEditableSessionError,
  type OfficeAgentToolCall,
  type OfficeAgentToolDefinition,
  type OfficeAgentTransactionInput,
  type OfficeAgentTransactionResult,
  type OfficeDocumentRevision,
  type OfficeEditableSessionState,
  type OfficeEditApplyMode,
  type OfficeFormat,
  type OfficeSaveMode,
} from "@arcships/office-interaction"
import {
  runBatchScript,
  type BatchDslScript,
} from "./batch-dsl"
import { inspectDocumentCapabilities } from "./capabilities"
import { describeOfficeAgent } from "./describe"
import { extractSessionContent, type ExtractContentFormat } from "./extract-content"
import {
  extractMedia,
  inspectMedia,
  listMedia,
  readMedia,
  replaceMedia,
  sampleMedia,
  updateMediaPlayback,
  type V2DocumentFormat,
} from "./media-ops"
import { captureSessionPreview } from "./preview-capture"
import {
  base64ToBytes,
  bytesToBase64,
  createJsonRpcError,
  createJsonRpcSuccess,
  isJsonRpcRequest,
  JSON_RPC_ERROR_CODES,
  OfficeAgentError,
  type JsonRpcRequest,
  type JsonRpcResponse,
  type OfficeAgentEvent,
  type OfficeAgentRpcMethod,
  type OfficeSessionSummary,
  type PreviewRegion,
} from "./protocol"
import { getSessionItem, querySession } from "./query-engine"
import { rawGet, rawListParts, rawSet } from "./raw-xml"
import {
  getRuntimeInternals,
  type CreateDocumentSpec,
  type ManagedOfficeSession,
  type OfficeAgentRuntime,
  type OfficeSessionSource,
} from "./runtime"
import {
  listScripts,
  readScript,
  stripScripts,
  type StripScriptsKind,
} from "./script-ops"
import { batchMutateSession, mutateSession, type MutateOp } from "./structural-verbs"
import { inspectTimeline, updateTimeline } from "./timeline-ops"
import { validateDocumentBytes } from "./validator"

export interface OfficeAgentBridgeOptions {
  defaultBinaryEncoding?: "bytes" | "base64"
}

export interface OfficeBinaryPayload {
  sessionId: string
  format: OfficeFormat
  encoding: "bytes" | "base64"
  byteLength: number
  bytes?: Uint8Array<ArrayBuffer>
  base64?: string
}

export interface OfficeAgentToolWithSession extends OfficeAgentToolDefinition {
  sessionId: string
}

export interface OfficeAgentBridge {
  readonly runtime: OfficeAgentRuntime
  invoke<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<TResult>
  handleRpc(request: unknown): Promise<JsonRpcResponse>
  subscribeEvents(listener: (event: OfficeAgentEvent) => void): () => void
}

function asRecord(value: unknown, message = "params must be a plain object."): Record<string, unknown> {
  if (value === undefined || value === null) return {}
  if (typeof value !== "object" || Array.isArray(value)) {
    throw new OfficeAgentError("INVALID_PARAMS", message)
  }
  return value as Record<string, unknown>
}

function requireString(record: Record<string, unknown>, key: string): string {
  const value = record[key]
  if (typeof value !== "string" || !value.trim()) {
    throw new OfficeAgentError("INVALID_PARAMS", `Parameter "${key}" must be a non-empty string.`)
  }
  return value
}

function optionalString(record: Record<string, unknown>, key: string): string | undefined {
  const value = record[key]
  if (value === undefined) return undefined
  if (typeof value !== "string") {
    throw new OfficeAgentError("INVALID_PARAMS", `Parameter "${key}" must be a string.`)
  }
  return value
}

function optionalMode(record: Record<string, unknown>, key: string): OfficeEditApplyMode | undefined {
  const value = record[key]
  if (value === undefined) return undefined
  if (value !== "review" && value !== "immediate") {
    throw new OfficeAgentError("INVALID_PARAMS", `Parameter "${key}" must be "review" or "immediate".`)
  }
  return value
}

function optionalSaveMode(record: Record<string, unknown>, key: string): OfficeSaveMode | undefined {
  const value = record[key]
  if (value === undefined) return undefined
  if (value !== "preserve" && value !== "incremental" && value !== "rewrite") {
    throw new OfficeAgentError("INVALID_PARAMS", `Parameter "${key}" must be "preserve", "incremental", or "rewrite".`)
  }
  return value
}

function optionalEncoding(
  record: Record<string, unknown>,
  fallback: "bytes" | "base64",
): "bytes" | "base64" {
  const value = record.encoding
  if (value === undefined) return fallback
  if (value !== "bytes" && value !== "base64") {
    throw new OfficeAgentError("INVALID_PARAMS", 'Parameter "encoding" must be "bytes" or "base64".')
  }
  return value
}

function normalizeBinaryResult(
  sessionId: string,
  format: OfficeFormat,
  bytes: Uint8Array,
  encoding: "bytes" | "base64",
): OfficeBinaryPayload {
  const standalone =
    bytes.byteOffset === 0 &&
    bytes.byteLength === bytes.buffer.byteLength &&
    bytes.buffer instanceof ArrayBuffer
      ? (bytes as Uint8Array<ArrayBuffer>)
      : (() => {
          const buffer = new ArrayBuffer(bytes.byteLength)
          const copy = new Uint8Array(buffer)
          copy.set(bytes)
          return copy
        })()

  if (encoding === "bytes") {
    return {
      sessionId,
      format,
      encoding: "bytes",
      byteLength: standalone.byteLength,
      bytes: standalone,
    }
  }
  return {
    sessionId,
    format,
    encoding: "base64",
    byteLength: standalone.byteLength,
    base64: bytesToBase64(standalone),
  }
}

function toV2Format(session: ManagedOfficeSession, explicit?: string): V2DocumentFormat {
  const candidates = [explicit, session.sourceFormat, session.format]
  for (const raw of candidates) {
    const f = typeof raw === "string" ? raw.toLowerCase().replace(/^\./u, "") : ""
    if (
      f === "docx" ||
      f === "docm" ||
      f === "xlsx" ||
      f === "xlsm" ||
      f === "pptx" ||
      f === "pptm" ||
      f === "ofd" ||
      f === "pdf"
    ) {
      return f
    }
  }
  return session.format
}

function optionalRawBytes(value: unknown): Uint8Array | undefined {
  if (value instanceof Uint8Array) return value
  if (value instanceof ArrayBuffer) return new Uint8Array(value)
  if (typeof value === "string" && value.trim()) {
    return base64ToBytes(value)
  }
  return undefined
}

function parsePreviewRegion(value: unknown): PreviewRegion | undefined {
  if (!value || typeof value !== "object" || Array.isArray(value)) return undefined
  const r = value as Record<string, unknown>
  if (
    typeof r.x === "number" &&
    typeof r.y === "number" &&
    typeof r.width === "number" &&
    typeof r.height === "number"
  ) {
    return { x: r.x, y: r.y, width: r.width, height: r.height }
  }
  return undefined
}

export function createOfficeAgentBridge(
  runtime: OfficeAgentRuntime,
  options: OfficeAgentBridgeOptions = {},
): OfficeAgentBridge {
  const defaultBinaryEncoding = options.defaultBinaryEncoding ?? "base64"

  async function resolveBytesAndFormat(
    params: Record<string, unknown>,
  ): Promise<{
    sessionId?: string
    session?: ManagedOfficeSession
    bytes: Uint8Array
    format: V2DocumentFormat
  }> {
    const sessionId = optionalString(params, "sessionId")
    if (sessionId) {
      const session = runtime.requireSession(sessionId)
      const bytes = await session.toBytes()
      const format = toV2Format(session, optionalString(params, "format"))
      return { sessionId, session, bytes, format }
    }
    const inlineBytes =
      optionalRawBytes(params.bytes) ??
      (typeof params.base64 === "string" ? base64ToBytes(params.base64) : undefined)
    if (!inlineBytes) {
      throw new OfficeAgentError(
        "INVALID_PARAMS",
        'Expected "sessionId", "bytes" (Uint8Array/ArrayBuffer), or "base64" (string).',
      )
    }
    const fmtRaw = (optionalString(params, "format") ?? "pdf").toLowerCase().replace(/^\./u, "")
    const format: V2DocumentFormat =
      fmtRaw === "docx" ||
      fmtRaw === "docm" ||
      fmtRaw === "xlsx" ||
      fmtRaw === "xlsm" ||
      fmtRaw === "pptx" ||
      fmtRaw === "pptm" ||
      fmtRaw === "ofd" ||
      fmtRaw === "pdf"
        ? fmtRaw
        : "pdf"
    return { bytes: inlineBytes, format }
  }

  async function tryAttachCapabilities(session: ManagedOfficeSession) {
    try {
      const bytes = await session.toBytes()
      return await inspectDocumentCapabilities(bytes, toV2Format(session))
    } catch {
      return undefined
    }
  }

  async function invokeInternal(method: string, rawParams?: unknown): Promise<unknown> {
    const params = asRecord(rawParams)

    switch (method) {
      case "office/listSessions": {
        const sessions: OfficeSessionSummary[] = runtime.listSessions()
        return { sessions }
      }

      case "office/openSession": {
        let bytes: Uint8Array | ArrayBuffer | undefined
        if (params.bytes instanceof Uint8Array || params.bytes instanceof ArrayBuffer) {
          bytes = params.bytes
        } else if (typeof params.base64 === "string") {
          bytes = base64ToBytes(params.base64)
        } else {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/openSession requires either "bytes" (Uint8Array/ArrayBuffer) or "base64" (string).',
          )
        }

        const source: OfficeSessionSource = {
          bytes,
          ...(optionalString(params, "fileName") ? { fileName: optionalString(params, "fileName") } : {}),
          ...(optionalString(params, "contentType") ? { contentType: optionalString(params, "contentType") } : {}),
          ...(optionalString(params, "password") ? { password: optionalString(params, "password") } : {}),
          ...(params.wasmSource !== undefined ? { wasmSource: params.wasmSource } : {}),
        }

        const format = optionalString(params, "format") as OfficeFormat | undefined
        const session = await runtime.open(source, {
          sessionId: optionalString(params, "sessionId"),
          documentId: optionalString(params, "documentId"),
          fileName: optionalString(params, "fileName"),
          contentType: optionalString(params, "contentType"),
          format,
          password: optionalString(params, "password"),
          wasmSource: params.wasmSource,
          defaultMode: optionalMode(params, "defaultMode"),
          defaultAuthor: optionalString(params, "defaultAuthor"),
          metadata:
            params.metadata && typeof params.metadata === "object" && !Array.isArray(params.metadata)
              ? (params.metadata as Readonly<Record<string, unknown>>)
              : undefined,
        })
        const capabilities = await tryAttachCapabilities(session)
        return {
          session: session.getSummary(),
          ...(capabilities ? { capabilities } : {}),
        }
      }

      case "office/closeSession": {
        const sessionId = requireString(params, "sessionId")
        const closed = await runtime.close(sessionId)
        return { sessionId, closed }
      }

      case "office/getState": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const state: OfficeEditableSessionState = session.getState()
        const documentRevision: OfficeDocumentRevision | undefined = session.getDocumentRevision?.()
        const capabilities = await tryAttachCapabilities(session)
        return {
          sessionId,
          state,
          ...(documentRevision ? { documentRevision } : {}),
          ...(capabilities ? { capabilities } : {}),
        }
      }

      case "office/listTools": {
        const sessionId = optionalString(params, "sessionId")
        if (sessionId) {
          const session = runtime.requireSession(sessionId)
          const tools: OfficeAgentToolWithSession[] = session.getAgentTools().map((tool) => ({
            ...tool,
            sessionId,
          }))
          return { tools }
        }
        const tools: OfficeAgentToolWithSession[] = []
        for (const summary of runtime.listSessions()) {
          const session = runtime.getSession(summary.sessionId)
          if (!session) continue
          for (const tool of session.getAgentTools()) {
            tools.push({ ...tool, sessionId: summary.sessionId })
          }
        }
        return { tools }
      }

      case "office/callTool": {
        const sessionId = requireString(params, "sessionId")
        const tool = requireString(params, "tool")
        const args = asRecord(params.args, 'Parameter "args" must be a plain object.')
        const session = runtime.requireSession(sessionId)
        const result: OfficeAgentTransactionResult = await session.callTool(tool, args, {
          id: optionalString(params, "id"),
          mode: optionalMode(params, "mode"),
          author: optionalString(params, "author"),
          expectedRevision: optionalString(params, "expectedRevision"),
          target: params.target as OfficeAgentToolCall["target"],
        })
        return result
      }

      case "office/applyTransaction": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        let txn: OfficeAgentTransactionInput
        if (params.transaction && typeof params.transaction === "object" && !Array.isArray(params.transaction)) {
          txn = params.transaction as OfficeAgentTransactionInput
        } else if (Array.isArray(params.calls)) {
          txn = {
            id: optionalString(params, "id"),
            calls: params.calls as OfficeAgentToolCall[],
            description: optionalString(params, "description"),
            expectedRevision: optionalString(params, "expectedRevision"),
          }
        } else {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/applyTransaction requires "transaction" or "calls" array.',
          )
        }
        return session.applyAgentTransaction(txn, {
          mode: optionalMode(params, "mode"),
          author: optionalString(params, "author"),
        })
      }

      case "office/acceptProposal": {
        const sessionId = requireString(params, "sessionId")
        const proposalId = requireString(params, "proposalId")
        const session = runtime.requireSession(sessionId)
        return { ok: session.acceptProposal(proposalId) }
      }

      case "office/rejectProposal": {
        const sessionId = requireString(params, "sessionId")
        const proposalId = requireString(params, "proposalId")
        const session = runtime.requireSession(sessionId)
        return { ok: session.rejectProposal(proposalId) }
      }

      case "office/acceptAllProposals": {
        const sessionId = requireString(params, "sessionId")
        const batchId = optionalString(params, "batchId")
        const session = runtime.requireSession(sessionId)
        return { count: session.acceptAllProposals(batchId) }
      }

      case "office/rejectAllProposals": {
        const sessionId = requireString(params, "sessionId")
        const batchId = optionalString(params, "batchId")
        const session = runtime.requireSession(sessionId)
        return { count: session.rejectAllProposals(batchId) }
      }

      case "office/undo": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        return { ok: session.undo() }
      }

      case "office/redo": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        return { ok: session.redo() }
      }

      case "office/exportBytes": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const mode = optionalSaveMode(params, "mode")
        const encoding = optionalEncoding(params, defaultBinaryEncoding)
        const bytes = await session.toBytes(mode ? { mode } : undefined)
        return normalizeBinaryResult(sessionId, session.format, bytes, encoding)
      }

      case "office/exportOfdAsPdf": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const encoding = optionalEncoding(params, defaultBinaryEncoding)
        const bytes = await session.exportOfdAsPdf()
        return normalizeBinaryResult(sessionId, "pdf", bytes, encoding)
      }

      case "office/createDocument": {
        const format = requireString(params, "format") as CreateDocumentSpec["format"]
        if (format !== "docx" && format !== "xlsx" && format !== "pptx" && format !== "ofd") {
          throw new OfficeAgentError(
            "FORMAT_UNSUPPORTED",
            `office/createDocument does not support format "${format}".`,
          )
        }
        const spec = {
          format,
          ...(typeof params.markdown === "string" ? { markdown: params.markdown } : {}),
          ...(params.spec && typeof params.spec === "object" ? { spec: params.spec as Record<string, unknown> } : {}),
          ...(Array.isArray(params.sheets) ? { sheets: params.sheets } : {}),
          ...(Array.isArray(params.outline) ? { outline: params.outline } : {}),
          ...(Array.isArray(params.pages) ? { pages: params.pages } : {}),
          ...(optionalString(params, "fileName") ? { fileName: optionalString(params, "fileName") } : {}),
        } as CreateDocumentSpec
        const session = await runtime.create(spec, {
          sessionId: optionalString(params, "sessionId"),
          documentId: optionalString(params, "documentId"),
          fileName: optionalString(params, "fileName"),
          defaultMode: optionalMode(params, "defaultMode"),
          defaultAuthor: optionalString(params, "defaultAuthor"),
          metadata:
            params.metadata && typeof params.metadata === "object" && !Array.isArray(params.metadata)
              ? (params.metadata as Readonly<Record<string, unknown>>)
              : undefined,
        })
        const capabilities = await tryAttachCapabilities(session)
        return {
          session: session.getSummary(),
          ...(capabilities ? { capabilities } : {}),
        }
      }

      case "office/mergeTemplate": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const data = asRecord(params.data, 'Parameter "data" must be a plain object.')
        const toolName = session.format === "ofd" ? "merge_ofd_template" : "merge_template"
        const toolNames = new Set(session.getAgentTools().map((t) => t.name))
        if (!toolNames.has(toolName)) {
          throw new OfficeAgentError(
            "FORMAT_UNSUPPORTED",
            `Session "${sessionId}" (${session.format}) does not expose "${toolName}".`,
          )
        }
        return session.callTool(toolName, { data }, {
          id: optionalString(params, "id"),
          mode: optionalMode(params, "mode") ?? "immediate",
          author: optionalString(params, "author"),
          expectedRevision: optionalString(params, "expectedRevision"),
        })
      }

      case "office/extractContent": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const fmtRaw = optionalString(params, "format") ?? "markdown"
        if (fmtRaw !== "markdown" && fmtRaw !== "json" && fmtRaw !== "text") {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/extractContent "format" must be "markdown", "json", or "text".',
          )
        }
        const internals = getRuntimeInternals(runtime)
        const overrideBytes = internals?.getSessionOverrideBytes(sessionId)
        return extractSessionContent(session, fmtRaw as ExtractContentFormat, overrideBytes)
      }

      case "office/query": {
        const sessionId = requireString(params, "sessionId")
        const selector = requireString(params, "selector")
        const session = runtime.requireSession(sessionId)
        const internals = getRuntimeInternals(runtime)
        return querySession(session, selector, internals?.getSessionOverrideBytes(sessionId))
      }

      case "office/get": {
        const sessionId = requireString(params, "sessionId")
        const selector = requireString(params, "selector")
        const session = runtime.requireSession(sessionId)
        const internals = getRuntimeInternals(runtime)
        return getSessionItem(session, selector, internals?.getSessionOverrideBytes(sessionId))
      }

      case "office/mutate": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const internals = getRuntimeInternals(runtime)
        const op: MutateOp = {
          verb: params.verb as MutateOp["verb"],
          ...(optionalString(params, "target") !== undefined ? { target: optionalString(params, "target") } : {}),
          ...(optionalString(params, "after") !== undefined ? { after: optionalString(params, "after") } : {}),
          ...(optionalString(params, "before") !== undefined ? { before: optionalString(params, "before") } : {}),
          ...(optionalString(params, "to") !== undefined ? { to: optionalString(params, "to") } : {}),
          ...(optionalString(params, "with") !== undefined ? { with: optionalString(params, "with") } : {}),
          ...(params.value !== undefined ? { value: params.value } : {}),
          ...(params.node && typeof params.node === "object" && !Array.isArray(params.node)
            ? { node: params.node as MutateOp["node"] }
            : {}),
          ...(optionalString(params, "find") !== undefined ? { find: optionalString(params, "find") } : {}),
          ...(optionalString(params, "replace") !== undefined ? { replace: optionalString(params, "replace") } : {}),
        }
        return mutateSession(session, op, {
          mode: optionalMode(params, "mode"),
          author: optionalString(params, "author"),
          readOnly: Boolean(runtime.getPolicy().readOnly),
          getBytes: () => session.toBytes(),
          reloadBytes: (nextBytes) =>
            internals ? internals.reloadSessionFromBytes(sessionId, nextBytes) : Promise.resolve(undefined),
        })
      }

      case "office/batch": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        if (!Array.isArray(params.ops)) {
          throw new OfficeAgentError("INVALID_PARAMS", 'office/batch requires an "ops" array.')
        }
        const internals = getRuntimeInternals(runtime)
        return batchMutateSession(session, params.ops as readonly MutateOp[], {
          atomic: params.atomic !== false,
          mode: optionalMode(params, "mode"),
          author: optionalString(params, "author"),
          readOnly: Boolean(runtime.getPolicy().readOnly),
          getBytes: () => session.toBytes(),
          reloadBytes: (nextBytes) =>
            internals ? internals.reloadSessionFromBytes(sessionId, nextBytes) : Promise.resolve(undefined),
        })
      }

      case "office/rawListParts": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const bytes = await session.toBytes()
        const parts = await rawListParts(bytes)
        return { sessionId, format: session.format, count: parts.length, parts }
      }

      case "office/rawGet": {
        const sessionId = requireString(params, "sessionId")
        const part = requireString(params, "part")
        const session = runtime.requireSession(sessionId)
        const bytes = await session.toBytes()
        const res = await rawGet(bytes, part)
        return { sessionId, format: session.format, ...res }
      }

      case "office/rawSet": {
        const sessionId = requireString(params, "sessionId")
        const part = requireString(params, "part")
        const session = runtime.requireSession(sessionId)
        const bytes = await session.toBytes()
        const patched = await rawSet(bytes, {
          part,
          ...(typeof params.xml === "string" ? { xml: params.xml } : {}),
          ...(typeof params.find === "string" ? { find: params.find } : {}),
          ...(typeof params.replace === "string" ? { replace: params.replace } : {}),
          allowCreate: params.allowCreate === true,
          format: session.format,
          readOnly: Boolean(runtime.getPolicy().readOnly),
        })
        const internals = getRuntimeInternals(runtime)
        const revision = internals
          ? await internals.reloadSessionFromBytes(sessionId, patched.bytes)
          : undefined
        return {
          ok: true,
          sessionId,
          format: session.format,
          part: patched.part,
          byteLength: patched.byteLength,
          replacedCount: patched.replacedCount,
          ...(revision ? { revision } : {}),
        }
      }

      case "office/validate": {
        let bytes: Uint8Array
        let hintFormat = optionalString(params, "format") as OfficeFormat | undefined
        if (typeof params.sessionId === "string" && params.sessionId.trim()) {
          const session = runtime.requireSession(params.sessionId)
          bytes = await session.toBytes()
          hintFormat = hintFormat ?? session.format
        } else if (params.bytes instanceof Uint8Array || params.bytes instanceof ArrayBuffer) {
          bytes = params.bytes instanceof ArrayBuffer ? new Uint8Array(params.bytes) : params.bytes
        } else if (typeof params.base64 === "string") {
          bytes = base64ToBytes(params.base64)
        } else {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/validate requires "sessionId", "bytes", or "base64".',
          )
        }
        return validateDocumentBytes(bytes, hintFormat)
      }

      case "office/capturePreview": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        const internals = getRuntimeInternals(runtime)
        const encoding = optionalEncoding(params, defaultBinaryEncoding)
        const pageIndex = typeof params.pageIndex === "number" ? params.pageIndex : 0
        const width = typeof params.width === "number" ? params.width : undefined
        const height = typeof params.height === "number" ? params.height : undefined
        const includeDualCoordinates =
          params.includeDualCoordinates === true
            ? true
            : params.includeDualCoordinates === false
              ? false
              : undefined
        const annotateMarks = params.annotateMarks === true ? true : undefined
        const region = parsePreviewRegion(params.region)
        const maxDimension =
          typeof params.maxDimension === "number" && Number.isFinite(params.maxDimension)
            ? params.maxDimension
            : undefined
        return captureSessionPreview(session, {
          pageIndex,
          width,
          height,
          encoding,
          ...(includeDualCoordinates !== undefined ? { includeDualCoordinates } : {}),
          ...(annotateMarks !== undefined ? { annotateMarks } : {}),
          ...(region ? { region } : {}),
          ...(maxDimension !== undefined ? { maxDimension } : {}),
          hook: internals?.getCapturePreviewHook(sessionId),
          overrideBytes: internals?.getSessionOverrideBytes(sessionId),
        })
      }

      case "office/getCapabilities": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        return inspectDocumentCapabilities(bytes, format)
      }

      case "office/listMedia": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const media = await listMedia(bytes, format)
        return { media }
      }

      case "office/inspectMedia": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        return inspectMedia(bytes, format, {
          part: optionalString(params, "part"),
          handle: optionalString(params, "handle"),
        })
      }

      case "office/extractMedia": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const encoding = optionalEncoding(params, defaultBinaryEncoding)
        return extractMedia(bytes, format, {
          part: optionalString(params, "part"),
          handle: optionalString(params, "handle"),
          encoding,
        })
      }

      case "office/readMedia": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const maxBytes =
          typeof params.maxBytes === "number" && Number.isFinite(params.maxBytes)
            ? params.maxBytes
            : undefined
        return readMedia(bytes, format, {
          part: optionalString(params, "part"),
          handle: optionalString(params, "handle"),
          ...(maxBytes !== undefined ? { maxBytes } : {}),
        })
      }

      case "office/replaceMedia": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        if (runtime.getPolicy().readOnly) {
          throw new OfficeAgentError("POLICY_DENIED", 'office/replaceMedia is blocked because runtime policy is readOnly.')
        }
        const replacement = params.replacement
        if (!(replacement instanceof Uint8Array) && !(replacement instanceof ArrayBuffer) && typeof replacement !== "string") {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/replaceMedia requires "replacement" (Uint8Array, ArrayBuffer, or base64 string).',
          )
        }
        const bytes = await session.toBytes()
        const replaced = await replaceMedia(bytes, toV2Format(session), {
          part: optionalString(params, "part"),
          handle: optionalString(params, "handle"),
          replacement: replacement instanceof ArrayBuffer ? new Uint8Array(replacement) : replacement,
          mimeType: optionalString(params, "mimeType"),
        })
        const internals = getRuntimeInternals(runtime)
        const revision = internals
          ? await internals.reloadSessionFromBytes(sessionId, replaced.bytes)
          : undefined
        return {
          ok: true,
          part: replaced.part,
          oldSha256: replaced.oldSha256,
          newSha256: replaced.newSha256,
          mimeType: replaced.mimeType,
          ...(revision ? { revision } : {}),
        }
      }

      case "office/updateMediaPlayback": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        if (runtime.getPolicy().readOnly) {
          throw new OfficeAgentError("POLICY_DENIED", 'office/updateMediaPlayback is blocked because runtime policy is readOnly.')
        }
        const bytes = await session.toBytes()
        const updated = await updateMediaPlayback(bytes, toV2Format(session), {
          handle: optionalString(params, "handle"),
          part: optionalString(params, "part"),
          ...(typeof params.trimStartMs === "number" ? { trimStartMs: params.trimStartMs } : {}),
          ...(typeof params.trimEndMs === "number" ? { trimEndMs: params.trimEndMs } : {}),
          ...(typeof params.fadeInMs === "number" ? { fadeInMs: params.fadeInMs } : {}),
          ...(typeof params.fadeOutMs === "number" ? { fadeOutMs: params.fadeOutMs } : {}),
          ...(typeof params.autoplay === "boolean" ? { autoplay: params.autoplay } : {}),
          ...(typeof params.loop === "boolean" ? { loop: params.loop } : {}),
          ...(typeof params.muted === "boolean" ? { muted: params.muted } : {}),
          ...(typeof params.volume === "number" ? { volume: params.volume } : {}),
          ...(typeof params.poster === "string" ? { poster: params.poster } : {}),
          ...(typeof params.captions === "string" ? { captions: params.captions } : {}),
        })
        const internals = getRuntimeInternals(runtime)
        const revision = internals
          ? await internals.reloadSessionFromBytes(sessionId, updated.bytes)
          : undefined
        return {
          ok: true,
          handle: updated.handle,
          ...(updated.part ? { part: updated.part } : {}),
          playback: updated.playback,
          ...(revision ? { revision } : {}),
        }
      }

      case "office/sampleMedia": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const timestampsMs = Array.isArray(params.timestampsMs)
          ? params.timestampsMs.filter((n): n is number => typeof n === "number" && Number.isFinite(n))
          : undefined
        return sampleMedia(bytes, format, {
          part: optionalString(params, "part"),
          handle: optionalString(params, "handle"),
          ...(timestampsMs ? { timestampsMs } : {}),
          ...(typeof params.includeCaptions === "boolean" ? { includeCaptions: params.includeCaptions } : {}),
          ...(typeof params.useAsrHook === "boolean" ? { useAsrHook: params.useAsrHook } : {}),
        })
      }

      case "office/inspectTimeline": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const slideIndex = typeof params.slideIndex === "number" ? params.slideIndex : 0
        return inspectTimeline(bytes, format, slideIndex)
      }

      case "office/updateTimeline": {
        const sessionId = requireString(params, "sessionId")
        const session = runtime.requireSession(sessionId)
        if (runtime.getPolicy().readOnly) {
          throw new OfficeAgentError("POLICY_DENIED", 'office/updateTimeline is blocked because runtime policy is readOnly.')
        }
        const slideIndex = typeof params.slideIndex === "number" ? params.slideIndex : -1
        if (slideIndex < 0) {
          throw new OfficeAgentError("INVALID_PARAMS", 'office/updateTimeline requires a non-negative "slideIndex".')
        }
        const targetShapeId = requireString(params, "targetShapeId")
        const bytes = await session.toBytes()
        const updated = await updateTimeline(bytes, toV2Format(session), {
          slideIndex,
          targetShapeId,
          ...(typeof params.durationMs === "number" ? { durationMs: params.durationMs } : {}),
          ...(typeof params.delayMs === "number" ? { delayMs: params.delayMs } : {}),
          ...(typeof params.trigger === "string" ? { trigger: params.trigger } : {}),
        })
        const internals = getRuntimeInternals(runtime)
        const revision = internals
          ? await internals.reloadSessionFromBytes(sessionId, updated.bytes)
          : undefined
        return {
          ok: true,
          slideIndex: updated.slideIndex,
          effect: updated.effect,
          ...(revision ? { revision } : {}),
        }
      }

      case "office/listScripts": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        const items = await listScripts(bytes, format)
        return { items, scripts: items }
      }

      case "office/readScript": {
        const { bytes, format } = await resolveBytesAndFormat(params)
        return readScript(bytes, format, {
          part: optionalString(params, "part"),
          id: optionalString(params, "id"),
        })
      }

      case "office/stripScripts": {
        const kind = requireString(params, "kind") as StripScriptsKind
        if (kind !== "vba" && kind !== "pdf_js" && kind !== "all_executable") {
          throw new OfficeAgentError(
            "INVALID_PARAMS",
            'office/stripScripts "kind" must be "vba", "pdf_js", or "all_executable".',
          )
        }
        if (runtime.getPolicy().readOnly) {
          throw new OfficeAgentError("POLICY_DENIED", 'office/stripScripts is blocked because runtime policy is readOnly.')
        }
        const { sessionId, bytes, format } = await resolveBytesAndFormat(params)
        const encoding = optionalEncoding(params, defaultBinaryEncoding)
        const stripped = await stripScripts(bytes, format, kind)
        let revision: string | undefined
        if (sessionId) {
          const internals = getRuntimeInternals(runtime)
          revision = internals
            ? await internals.reloadSessionFromBytes(sessionId, stripped.bytes)
            : undefined
        }
        return {
          ok: true,
          removedParts: stripped.removedParts,
          ...(stripped.nextFormat ? { nextFormat: stripped.nextFormat } : {}),
          ...(stripped.nextContentType ? { nextContentType: stripped.nextContentType } : {}),
          byteLength: stripped.bytes.byteLength,
          encoding,
          ...(encoding === "bytes" ? { bytes: stripped.bytes } : { base64: bytesToBase64(stripped.bytes) }),
          ...(revision ? { revision } : {}),
        }
      }

      case "office/runBatchScript": {
        const sessionId = optionalString(params, "sessionId")
        const rawScript = params.script
        if (!rawScript || typeof rawScript !== "object" || Array.isArray(rawScript)) {
          throw new OfficeAgentError("INVALID_PARAMS", 'office/runBatchScript requires a "script" object.')
        }
        const script = rawScript as BatchDslScript
        const inlineBytes =
          !sessionId
            ? (optionalRawBytes(params.bytes) ??
                (typeof params.base64 === "string" ? base64ToBytes(params.base64) : undefined))
            : undefined
        const inlineFormat = optionalString(params, "format")
        const internals = getRuntimeInternals(runtime)
        let workingBytes: Uint8Array | undefined = inlineBytes ? new Uint8Array(inlineBytes) : undefined
        const result = await runBatchScript<Uint8Array | undefined>(script, {
          async snapshot() {
            if (sessionId) {
              const s = runtime.requireSession(sessionId)
              const b = await s.toBytes()
              const copy = new Uint8Array(b.byteLength)
              copy.set(b)
              return copy
            }
            if (workingBytes) {
              const copy = new Uint8Array(workingBytes.byteLength)
              copy.set(workingBytes)
              return copy
            }
            return undefined
          },
          async restore(snapshot) {
            if (sessionId && snapshot && internals) {
              await internals.reloadSessionFromBytes(sessionId, snapshot)
            } else if (snapshot) {
              workingBytes = snapshot
            }
          },
          async executeStep(step) {
            const { id: _id, op, ...rest } = step
            const targetMethod = `office/${op}`
            const stepParams: Record<string, unknown> = {
              ...rest,
              ...(sessionId && rest.sessionId === undefined ? { sessionId } : {}),
              ...(!sessionId && workingBytes && rest.bytes === undefined
                ? { bytes: workingBytes, ...(inlineFormat ? { format: inlineFormat } : {}) }
                : {}),
            }
            const stepRes = await invokeInternal(targetMethod, stepParams)
            if (op === "mutate" && stepRes && typeof stepRes === "object" && (stepRes as { ok?: boolean }).ok === false) {
              throw new OfficeAgentError(
                "TOOL_FAILED",
                `Batch step "${step.id}" (${op}) returned ok=false.`,
              )
            }
            return stepRes
          },
        })
        const revision =
          sessionId && result.ok && script.mode === "immediate"
            ? runtime.getSession(sessionId)?.getDocumentRevision?.()?.revision
            : undefined
        return {
          ...result,
          ...(revision ? { revision } : {}),
        }
      }

      case "office/describe": {
        return describeOfficeAgent(runtime, {
          sessionId: optionalString(params, "sessionId"),
          compact: params.compact === true,
        })
      }

      default:
        throw new OfficeAgentError(
          "INVALID_PARAMS",
          `Method not found: "${method}".`,
          { rpcCode: JSON_RPC_ERROR_CODES.METHOD_NOT_FOUND },
        )
    }
  }

  return {
    runtime,
    invoke<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<TResult> {
      return invokeInternal(method, params) as Promise<TResult>
    },
    async handleRpc(request: unknown): Promise<JsonRpcResponse> {
      if (!isJsonRpcRequest(request)) {
        const id =
          request && typeof request === "object" && "id" in request
            ? ((request as { id?: unknown }).id as string | number | null | undefined) ?? null
            : null
        return createJsonRpcError(id, JSON_RPC_ERROR_CODES.INVALID_REQUEST, "Invalid JSON-RPC 2.0 request.")
      }
      const rpcReq = request as JsonRpcRequest
      try {
        const result = await invokeInternal(rpcReq.method, rpcReq.params)
        return createJsonRpcSuccess(rpcReq.id, result)
      } catch (error) {
        if (error instanceof OfficeAgentError) {
          return createJsonRpcError(rpcReq.id, error.rpcCode, error.message, {
            errorCode: error.code,
            ...(error.data !== undefined ? { detail: error.data } : {}),
          })
        }
        return createJsonRpcError(
          rpcReq.id,
          JSON_RPC_ERROR_CODES.INTERNAL_ERROR,
          formatOfficeEditableSessionError(error, "Internal bridge error."),
        )
      }
    },
    subscribeEvents(listener) {
      return runtime.subscribe(listener)
    },
  }
}

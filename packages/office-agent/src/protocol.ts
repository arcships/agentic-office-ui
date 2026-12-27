import type {
  OfficeAgentErrorCode,
  OfficeAgentToolCall,
  OfficeEditApplyMode,
  OfficeEditProposal,
  OfficeFormat,
} from "@arcships/office-interaction"

export type JsonRpcId = string | number | null

export interface JsonRpcRequest<TParams = unknown> {
  jsonrpc: "2.0"
  id: JsonRpcId
  method: string
  params?: TParams
}

export interface JsonRpcNotification<TParams = unknown> {
  jsonrpc: "2.0"
  method: string
  params?: TParams
}

export interface JsonRpcErrorObject<TData = unknown> {
  code: number
  message: string
  data?: TData
}

export interface JsonRpcSuccessResponse<TResult = unknown> {
  jsonrpc: "2.0"
  id: JsonRpcId
  result: TResult
}

export interface JsonRpcErrorResponse<TData = unknown> {
  jsonrpc: "2.0"
  id: JsonRpcId
  error: JsonRpcErrorObject<TData>
}

export type JsonRpcResponse<TResult = unknown, TData = unknown> =
  | JsonRpcSuccessResponse<TResult>
  | JsonRpcErrorResponse<TData>

export const JSON_RPC_ERROR_CODES = Object.freeze({
  PARSE_ERROR: -32700,
  INVALID_REQUEST: -32600,
  METHOD_NOT_FOUND: -32601,
  INVALID_PARAMS: -32602,
  INTERNAL_ERROR: -32603,
} as const)

export const OFFICE_AGENT_RPC_ERROR_CODES = Object.freeze({
  REVISION_CONFLICT: -32001,
  SESSION_NOT_FOUND: -32002,
  SESSION_DISPOSED: -32003,
  POLICY_DENIED: -32004,
  FORMAT_UNSUPPORTED: -32005,
  INVALID_PARAMS: -32602,
  TOOL_FAILED: -32006,
  ABORTED: -32007,
  UNAUTHORIZED: -32008,
  SESSION_LIMIT_EXCEEDED: -32009,
  VALIDATION_FAILED: -32010,
} as const satisfies Readonly<Record<OfficeAgentErrorCode | "UNAUTHORIZED" | "SESSION_LIMIT_EXCEEDED" | "VALIDATION_FAILED", number>>)

export function officeErrorCodeToRpcCode(code: OfficeAgentErrorCode): number {
  return OFFICE_AGENT_RPC_ERROR_CODES[code] ?? JSON_RPC_ERROR_CODES.INTERNAL_ERROR
}

export function rpcCodeToOfficeErrorCode(code: number): OfficeAgentErrorCode | undefined {
  switch (code) {
    case OFFICE_AGENT_RPC_ERROR_CODES.REVISION_CONFLICT:
      return "REVISION_CONFLICT"
    case OFFICE_AGENT_RPC_ERROR_CODES.SESSION_NOT_FOUND:
      return "SESSION_NOT_FOUND"
    case OFFICE_AGENT_RPC_ERROR_CODES.SESSION_DISPOSED:
      return "SESSION_DISPOSED"
    case OFFICE_AGENT_RPC_ERROR_CODES.POLICY_DENIED:
    case OFFICE_AGENT_RPC_ERROR_CODES.SESSION_LIMIT_EXCEEDED:
      return "POLICY_DENIED"
    case OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED:
      return "UNAUTHORIZED"
    case OFFICE_AGENT_RPC_ERROR_CODES.VALIDATION_FAILED:
      return "VALIDATION_FAILED"
    case OFFICE_AGENT_RPC_ERROR_CODES.FORMAT_UNSUPPORTED:
      return "FORMAT_UNSUPPORTED"
    case OFFICE_AGENT_RPC_ERROR_CODES.INVALID_PARAMS:
      return "INVALID_PARAMS"
    case OFFICE_AGENT_RPC_ERROR_CODES.TOOL_FAILED:
      return "TOOL_FAILED"
    case OFFICE_AGENT_RPC_ERROR_CODES.ABORTED:
      return "ABORTED"
    default:
      return undefined
  }
}

export class OfficeAgentError extends Error {
  readonly code: OfficeAgentErrorCode
  readonly rpcCode: number
  readonly data?: unknown

  constructor(
    code: OfficeAgentErrorCode,
    message: string,
    options?: { rpcCode?: number; data?: unknown; cause?: unknown },
  ) {
    super(message, options?.cause !== undefined ? { cause: options.cause } : undefined)
    this.name = "OfficeAgentError"
    this.code = code
    this.rpcCode = options?.rpcCode ?? officeErrorCodeToRpcCode(code)
    this.data = options?.data
  }
}

export type OfficeAgentRpcMethod =
  | "office/listSessions"
  | "office/openSession"
  | "office/closeSession"
  | "office/getState"
  | "office/listTools"
  | "office/callTool"
  | "office/applyTransaction"
  | "office/acceptProposal"
  | "office/rejectProposal"
  | "office/acceptAllProposals"
  | "office/rejectAllProposals"
  | "office/undo"
  | "office/redo"
  | "office/exportBytes"
  | "office/exportOfdAsPdf"
  | "office/createDocument"
  | "office/mergeTemplate"
  | "office/extractContent"
  | "office/query"
  | "office/get"
  | "office/mutate"
  | "office/batch"
  | "office/rawGet"
  | "office/rawSet"
  | "office/rawListParts"
  | "office/validate"
  | "office/capturePreview"
  | "office/describe"

export const OFFICE_AGENT_RPC_METHODS: readonly OfficeAgentRpcMethod[] = Object.freeze([
  "office/listSessions",
  "office/openSession",
  "office/closeSession",
  "office/getState",
  "office/listTools",
  "office/callTool",
  "office/applyTransaction",
  "office/acceptProposal",
  "office/rejectProposal",
  "office/acceptAllProposals",
  "office/rejectAllProposals",
  "office/undo",
  "office/redo",
  "office/exportBytes",
  "office/exportOfdAsPdf",
  "office/createDocument",
  "office/mergeTemplate",
  "office/extractContent",
  "office/query",
  "office/get",
  "office/mutate",
  "office/batch",
  "office/rawGet",
  "office/rawSet",
  "office/rawListParts",
  "office/validate",
  "office/capturePreview",
  "office/describe",
])

export interface OfficeAgentMutationContext {
  sessionId: string
  format: OfficeFormat
  operation:
    | "applyTransaction"
    | "callTool"
    | "acceptProposal"
    | "rejectProposal"
    | "acceptAllProposals"
    | "rejectAllProposals"
    | "undo"
    | "redo"
    | "rawSet"
    | "mutate"
    | "batch"
    | "createDocument"
    | "mergeTemplate"
  call?: OfficeAgentToolCall
  mode?: OfficeEditApplyMode
  author?: string
  proposalId?: string
  batchId?: string
  expectedRevision?: string
}

export interface OfficeAgentPolicy {
  readOnly?: boolean
  allowedTools?: readonly string[]
  deniedTools?: readonly string[]
  forceMode?: OfficeEditApplyMode
  onBeforeMutate?: (context: OfficeAgentMutationContext) => boolean | void | Promise<boolean | void>
}

export interface OfficeSessionSummary {
  sessionId: string
  format: OfficeFormat
  sourceFormat?: string
  defaultExportFormat?: OfficeFormat
  isConvertedFromLegacy?: boolean
  fileName?: string
  attached: boolean
  isDirty: boolean
  canUndo: boolean
  canRedo: boolean
  pendingProposalCount: number
  revision?: string
  documentId?: string
  createdAt: string
  metadata?: Readonly<Record<string, unknown>>
}

export type OfficeAgentEvent =
  | { type: "session:opened"; session: OfficeSessionSummary; timestamp: string }
  | { type: "session:attached"; session: OfficeSessionSummary; timestamp: string }
  | { type: "session:detached"; sessionId: string; timestamp: string }
  | { type: "session:closed"; sessionId: string; wasAttached: boolean; timestamp: string }
  | {
      type: "transaction:applied"
      sessionId: string
      batchId: string
      applied: boolean
      mode: OfficeEditApplyMode
      revision?: string
      errorCode?: OfficeAgentErrorCode
      timestamp: string
    }
  | {
      type: "proposal:changed"
      sessionId: string
      action: "accept" | "reject" | "acceptAll" | "rejectAll"
      proposalId?: string
      batchId?: string
      changedCount: number
      proposals: readonly OfficeEditProposal[]
      timestamp: string
    }
  | {
      type: "history:changed"
      sessionId: string
      action: "undo" | "redo"
      applied: boolean
      canUndo: boolean
      canRedo: boolean
      revision?: string
      timestamp: string
    }

export interface McpJsonRpcRequest<TParams = unknown> {
  jsonrpc: "2.0"
  id?: JsonRpcId
  method: string
  params?: TParams
}

export type McpJsonRpcResponse<TResult = unknown, TData = unknown> = JsonRpcResponse<TResult, TData>

export interface McpToolDefinition {
  name: string
  description?: string
  inputSchema: {
    type: "object"
    properties: Readonly<Record<string, Readonly<Record<string, unknown>>>>
    required?: readonly string[]
    additionalProperties?: boolean
  }
  annotations?: Readonly<Record<string, unknown>>
}

export interface McpToolCallResult {
  content: readonly { type: "text"; text: string }[]
  isError?: boolean
  structuredContent?: unknown
}

export interface McpResource {
  uri: string
  name: string
  description?: string
  mimeType?: string
}

export interface McpResourceContent {
  uri: string
  mimeType?: string
  text?: string
  blob?: string
}

export function isJsonRpcRequest(value: unknown): value is JsonRpcRequest {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false
  const record = value as Record<string, unknown>
  if (record.jsonrpc !== "2.0") return false
  if (typeof record.method !== "string" || !record.method) return false
  if (
    record.id !== undefined &&
    record.id !== null &&
    typeof record.id !== "string" &&
    typeof record.id !== "number"
  ) {
    return false
  }
  return true
}

export function isJsonRpcResponse(value: unknown): value is JsonRpcResponse {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false
  const record = value as Record<string, unknown>
  if (record.jsonrpc !== "2.0") return false
  if (!("id" in record)) return false
  return "result" in record || "error" in record
}

export function createJsonRpcSuccess<TResult>(
  id: JsonRpcId,
  result: TResult,
): JsonRpcSuccessResponse<TResult> {
  return {
    jsonrpc: "2.0",
    id,
    result,
  }
}

export function createJsonRpcError<TData = unknown>(
  id: JsonRpcId,
  code: number,
  message: string,
  data?: TData,
): JsonRpcErrorResponse<TData> {
  const error: JsonRpcErrorObject<TData> = data === undefined ? { code, message } : { code, message, data }
  return {
    jsonrpc: "2.0",
    id,
    error,
  }
}

const BASE64_ALPHABET = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/"
const BASE64_LOOKUP = new Int16Array(128).fill(-1)
for (let i = 0; i < BASE64_ALPHABET.length; i += 1) {
  BASE64_LOOKUP[BASE64_ALPHABET.charCodeAt(i)] = i
}

/**
 * Pure TypeScript `Uint8Array` -> standard base64 encoder.
 * Works identically in browsers, Web Workers, and Node.js without stack limits.
 */
export function bytesToBase64(bytes: Uint8Array): string {
  if (bytes.byteLength === 0) return ""
  const parts: string[] = []
  const chunkSize = 3 * 10_922 // 32766 bytes (multiple of 3 so intermediate chunks never emit padding)
  for (let offset = 0; offset < bytes.byteLength; offset += chunkSize) {
    const end = Math.min(offset + chunkSize, bytes.byteLength)
    let out = ""
    let i = offset
    for (; i + 2 < end; i += 3) {
      const n = (bytes[i]! << 16) | (bytes[i + 1]! << 8) | bytes[i + 2]!
      out +=
        BASE64_ALPHABET[(n >> 18) & 63]! +
        BASE64_ALPHABET[(n >> 12) & 63]! +
        BASE64_ALPHABET[(n >> 6) & 63]! +
        BASE64_ALPHABET[n & 63]!
    }
    const remaining = end - i
    if (remaining === 1) {
      const n = bytes[i]! << 16
      out += BASE64_ALPHABET[(n >> 18) & 63]! + BASE64_ALPHABET[(n >> 12) & 63]! + "=="
    } else if (remaining === 2) {
      const n = (bytes[i]! << 16) | (bytes[i + 1]! << 8)
      out +=
        BASE64_ALPHABET[(n >> 18) & 63]! +
        BASE64_ALPHABET[(n >> 12) & 63]! +
        BASE64_ALPHABET[(n >> 6) & 63]! +
        "="
    }
    parts.push(out)
  }
  return parts.join("")
}

function decodeBase64Char(code: number): number {
  if (code < 0 || code >= BASE64_LOOKUP.length) return -1
  return BASE64_LOOKUP[code]!
}

/**
 * Pure TypeScript standard base64 -> `Uint8Array<ArrayBuffer>` decoder.
 * Ignores ASCII whitespace and works identically in browsers, Workers, and Node.js.
 */
export function base64ToBytes(base64: string): Uint8Array<ArrayBuffer> {
  const cleaned = base64.replace(/[\r\n\t ]+/gu, "")
  if (cleaned.length === 0) {
    return new Uint8Array(new ArrayBuffer(0))
  }
  if (cleaned.length % 4 !== 0) {
    throw new OfficeAgentError("INVALID_PARAMS", "Invalid base64 string length.")
  }
  let padding = 0
  if (cleaned.endsWith("==")) padding = 2
  else if (cleaned.endsWith("=")) padding = 1

  const outputLength = (cleaned.length / 4) * 3 - padding
  const buffer = new ArrayBuffer(outputLength)
  const out = new Uint8Array(buffer)

  let outIndex = 0
  for (let i = 0; i < cleaned.length; i += 4) {
    const c0 = cleaned.charCodeAt(i)
    const c1 = cleaned.charCodeAt(i + 1)
    const c2 = cleaned.charCodeAt(i + 2)
    const c3 = cleaned.charCodeAt(i + 3)

    const v0 = decodeBase64Char(c0)
    const v1 = decodeBase64Char(c1)
    const v2 = c2 === 61 ? 0 : decodeBase64Char(c2)
    const v3 = c3 === 61 ? 0 : decodeBase64Char(c3)

    if (v0 < 0 || v1 < 0 || v2 < 0 || v3 < 0) {
      throw new OfficeAgentError("INVALID_PARAMS", "Invalid character in base64 string.")
    }
    if ((c2 === 61 && c3 !== 61) || (c2 === 61 && i + 4 !== cleaned.length) || (c3 === 61 && i + 4 !== cleaned.length)) {
      throw new OfficeAgentError("INVALID_PARAMS", "Invalid padding in base64 string.")
    }

    const triple = (v0 << 18) | (v1 << 12) | (v2 << 6) | v3
    out[outIndex++] = (triple >> 16) & 0xff
    if (outIndex < outputLength) out[outIndex++] = (triple >> 8) & 0xff
    if (outIndex < outputLength) out[outIndex++] = triple & 0xff
  }

  return out
}

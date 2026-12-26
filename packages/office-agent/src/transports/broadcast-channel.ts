import type { OfficeAgentBridge } from "../bridge"
import {
  createJsonRpcError,
  isJsonRpcRequest,
  isJsonRpcResponse,
  JSON_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_ERROR_CODES,
  OfficeAgentError,
  rpcCodeToOfficeErrorCode,
  type JsonRpcResponse,
  type OfficeAgentRpcMethod,
} from "../protocol"
import type { OfficeRpcClient, TransportHandle } from "./post-message"

const DEFAULT_CHANNEL_NAME = "agentic-office"
const DEFAULT_TIMEOUT_MS = 30_000

export interface BroadcastChannelLike {
  postMessage(message: unknown): void
  close(): void
  addEventListener(type: "message", listener: (event: { data: unknown }) => void): void
  removeEventListener(type: "message", listener: (event: { data: unknown }) => void): void
}

interface BroadcastEnvelope {
  __agenticOffice: true
  senderId: string
  kind: "request" | "response"
  authToken?: string
  payload: unknown
}

export interface BroadcastChannelBridgeOptions {
  channelName?: string
  authToken?: string
  channelFactory?: (name: string) => BroadcastChannelLike
}

export interface BroadcastChannelClientOptions {
  channelName?: string
  authToken?: string
  timeoutMs?: number
  channelFactory?: (name: string) => BroadcastChannelLike
}

function defaultChannelFactory(name: string): BroadcastChannelLike {
  const Ctor = (globalThis as { BroadcastChannel?: new (name: string) => BroadcastChannelLike }).BroadcastChannel
  if (typeof Ctor !== "function") {
    throw new Error("BroadcastChannel is not available in this runtime.")
  }
  return new Ctor(name)
}

function createSenderId(prefix: string): string {
  if (typeof globalThis.crypto?.randomUUID === "function") {
    return `${prefix}_${globalThis.crypto.randomUUID()}`
  }
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`
}

function isBroadcastEnvelope(value: unknown): value is BroadcastEnvelope {
  if (!value || typeof value !== "object" || Array.isArray(value)) return false
  const record = value as Record<string, unknown>
  return (
    record.__agenticOffice === true &&
    typeof record.senderId === "string" &&
    (record.kind === "request" || record.kind === "response") &&
    "payload" in record
  )
}

/**
 * Attaches a same-origin cross-tab `BroadcastChannel` RPC bridge.
 */
export function attachBroadcastChannelBridge(
  bridge: OfficeAgentBridge,
  options: BroadcastChannelBridgeOptions = {},
): TransportHandle {
  const channelName = options.channelName ?? DEFAULT_CHANNEL_NAME
  const factory = options.channelFactory ?? defaultChannelFactory
  const channel = factory(channelName)
  const senderId = createSenderId("bc_srv")

  const onMessage = async (event: { data: unknown }) => {
    if (!isBroadcastEnvelope(event.data)) return
    if (event.data.senderId === senderId) return
    if (event.data.kind !== "request") return
    const req = event.data.payload

    if (options.authToken && event.data.authToken !== options.authToken) {
      const id = isJsonRpcRequest(req) ? req.id : null
      channel.postMessage({
        __agenticOffice: true,
        senderId,
        kind: "response",
        payload: createJsonRpcError(
          id,
          OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED,
          "Unauthorized BroadcastChannel request: invalid or missing authToken.",
          { errorCode: "POLICY_DENIED" },
        ),
      } satisfies BroadcastEnvelope)
      return
    }

    const response = await bridge.handleRpc(req)
    channel.postMessage({
      __agenticOffice: true,
      senderId,
      kind: "response",
      payload: response,
    } satisfies BroadcastEnvelope)
  }

  channel.addEventListener("message", onMessage)
  return {
    dispose() {
      channel.removeEventListener("message", onMessage)
      channel.close()
    },
  }
}

/**
 * Creates a same-origin cross-tab `BroadcastChannel` RPC client.
 */
export function createBroadcastChannelClient(
  options: BroadcastChannelClientOptions = {},
): OfficeRpcClient {
  const channelName = options.channelName ?? DEFAULT_CHANNEL_NAME
  const timeoutMs = options.timeoutMs ?? DEFAULT_TIMEOUT_MS
  const factory = options.channelFactory ?? defaultChannelFactory
  const channel = factory(channelName)
  const senderId = createSenderId("bc_cli")
  let seq = 0
  let disposed = false

  const pending = new Map<
    string,
    {
      resolve: (response: JsonRpcResponse) => void
      timer?: ReturnType<typeof setTimeout>
    }
  >()

  const onMessage = (event: { data: unknown }) => {
    if (!isBroadcastEnvelope(event.data)) return
    if (event.data.senderId === senderId) return
    if (event.data.kind !== "response") return
    if (!isJsonRpcResponse(event.data.payload)) return
    const key = String(event.data.payload.id)
    const entry = pending.get(key)
    if (!entry) return
    pending.delete(key)
    if (entry.timer !== undefined) clearTimeout(entry.timer)
    entry.resolve(event.data.payload)
  }

  channel.addEventListener("message", onMessage)

  function request<TResult = unknown>(
    method: OfficeAgentRpcMethod | string,
    params?: unknown,
  ): Promise<JsonRpcResponse<TResult>> {
    if (disposed) {
      return Promise.resolve(
        createJsonRpcError(null, JSON_RPC_ERROR_CODES.INTERNAL_ERROR, "BroadcastChannel client is disposed."),
      )
    }
    seq += 1
    const id = `${senderId}_${seq}`
    const rpcReq = {
      jsonrpc: "2.0" as const,
      id,
      method,
      ...(params !== undefined ? { params } : {}),
    }

    return new Promise<JsonRpcResponse<TResult>>((resolve) => {
      const timer =
        timeoutMs > 0
          ? setTimeout(() => {
              pending.delete(id)
              resolve(
                createJsonRpcError(
                  id,
                  OFFICE_AGENT_RPC_ERROR_CODES.ABORTED,
                  `BroadcastChannel RPC request "${method}" timed out after ${timeoutMs}ms.`,
                ),
              )
            }, timeoutMs)
          : undefined
      pending.set(id, {
        resolve: resolve as (response: JsonRpcResponse) => void,
        timer,
      })

      channel.postMessage({
        __agenticOffice: true,
        senderId,
        kind: "request",
        ...(options.authToken ? { authToken: options.authToken } : {}),
        payload: rpcReq,
      } satisfies BroadcastEnvelope)
    })
  }

  return {
    request,
    async invoke<TResult = unknown>(method: OfficeAgentRpcMethod | string, params?: unknown): Promise<TResult> {
      const response = await request<TResult>(method, params)
      if ("error" in response) {
        const mapped = rpcCodeToOfficeErrorCode(response.error.code) ?? "TOOL_FAILED"
        throw new OfficeAgentError(mapped, response.error.message, {
          rpcCode: response.error.code,
          data: response.error.data,
        })
      }
      return response.result
    },
    dispose() {
      if (disposed) return
      disposed = true
      channel.removeEventListener("message", onMessage)
      for (const [id, entry] of pending) {
        if (entry.timer !== undefined) clearTimeout(entry.timer)
        entry.resolve(
          createJsonRpcError(id, OFFICE_AGENT_RPC_ERROR_CODES.ABORTED, "BroadcastChannel client was disposed."),
        )
      }
      pending.clear()
      channel.close()
    },
  }
}

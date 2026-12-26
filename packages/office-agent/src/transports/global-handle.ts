import type { OfficeAgentBridge } from "../bridge"
import {
  createJsonRpcError,
  isJsonRpcRequest,
  OFFICE_AGENT_RPC_ERROR_CODES,
  OfficeAgentError,
  type JsonRpcResponse,
  type McpJsonRpcResponse,
  type OfficeAgentRpcMethod,
} from "../protocol"
import { createMcpHandler, type McpHandlerOptions } from "./mcp"

export interface GlobalBridgeOptions {
  globalObject?: Record<string, unknown>
  propertyName?: string
  authToken?: string
  exposeMcp?: boolean
  mcpOptions?: McpHandlerOptions
}

export interface GlobalBridgeApi {
  readonly version: "0.10.0"
  readonly requiresAuth: boolean
  invoke<TResult = unknown>(
    method: OfficeAgentRpcMethod | string,
    params?: unknown,
    authToken?: string,
  ): Promise<TResult>
  handleRpc(request: unknown, authToken?: string): Promise<JsonRpcResponse>
  listSessions(authToken?: string): Promise<unknown>
  mcp?: {
    handleRequest(request: unknown, authToken?: string): Promise<McpJsonRpcResponse>
    listTools(authToken?: string): Promise<unknown>
    listResources(authToken?: string): Promise<unknown>
  }
}

export interface MountedGlobalBridgeHandle {
  readonly propertyName: string
  readonly api: GlobalBridgeApi
  dispose(): void
}

const DEFAULT_PROPERTY_NAME = "__AGENTIC_OFFICE__"

/**
 * Strictly opt-in global handle transport (default `globalThis.__AGENTIC_OFFICE__`)
 * for browser automation, Playwright E2E tests, and DevTools extensions.
 * Enforces `authToken` verification when provided and restores/deletes the
 * global property cleanly on `dispose()`.
 */
export function mountGlobalBridge(
  bridge: OfficeAgentBridge,
  options: GlobalBridgeOptions = {},
): MountedGlobalBridgeHandle {
  const target = options.globalObject ?? (globalThis as unknown as Record<string, unknown>)
  const propertyName = options.propertyName ?? DEFAULT_PROPERTY_NAME
  const requiredToken = options.authToken
  const exposeMcp = options.exposeMcp !== false
  const mcpHandler = exposeMcp ? createMcpHandler(bridge, options.mcpOptions) : undefined

  const hadPrevious = Object.prototype.hasOwnProperty.call(target, propertyName)
  const previousDescriptor = hadPrevious ? Object.getOwnPropertyDescriptor(target, propertyName) : undefined

  function assertAuthorized(provided?: string): void {
    if (requiredToken && provided !== requiredToken) {
      throw new OfficeAgentError(
        "POLICY_DENIED",
        "Unauthorized global bridge call: invalid or missing authToken.",
        { rpcCode: OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED },
      )
    }
  }

  function extractRpcToken(request: unknown, explicitToken?: string): string | undefined {
    if (explicitToken !== undefined) return explicitToken
    if (request && typeof request === "object" && "authToken" in request) {
      const value = (request as { authToken?: unknown }).authToken
      return typeof value === "string" ? value : undefined
    }
    return undefined
  }

  const api: GlobalBridgeApi = {
    version: "0.10.0",
    requiresAuth: Boolean(requiredToken),
    async invoke<TResult = unknown>(
      method: OfficeAgentRpcMethod | string,
      params?: unknown,
      authToken?: string,
    ): Promise<TResult> {
      assertAuthorized(authToken)
      return bridge.invoke<TResult>(method, params)
    },
    async handleRpc(request: unknown, authToken?: string): Promise<JsonRpcResponse> {
      const token = extractRpcToken(request, authToken)
      if (requiredToken && token !== requiredToken) {
        const id = isJsonRpcRequest(request) ? request.id : null
        return createJsonRpcError(
          id,
          OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED,
          "Unauthorized global bridge RPC request: invalid or missing authToken.",
          { errorCode: "POLICY_DENIED" },
        )
      }
      return bridge.handleRpc(request)
    },
    async listSessions(authToken?: string) {
      assertAuthorized(authToken)
      return bridge.invoke("office/listSessions")
    },
    ...(mcpHandler
      ? {
          mcp: {
            async handleRequest(request: unknown, authToken?: string): Promise<McpJsonRpcResponse> {
              const token = extractRpcToken(request, authToken)
              if (requiredToken && token !== requiredToken) {
                const id = isJsonRpcRequest(request) ? request.id : null
                return createJsonRpcError(
                  id,
                  OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED,
                  "Unauthorized global bridge MCP request: invalid or missing authToken.",
                  { errorCode: "POLICY_DENIED" },
                )
              }
              return mcpHandler.handleRequest(request)
            },
            async listTools(authToken?: string) {
              assertAuthorized(authToken)
              return mcpHandler.listTools()
            },
            async listResources(authToken?: string) {
              assertAuthorized(authToken)
              return mcpHandler.listResources()
            },
          },
        }
      : {}),
  }

  Object.defineProperty(target, propertyName, {
    value: api,
    configurable: true,
    enumerable: false,
    writable: true,
  })

  let disposed = false
  return {
    propertyName,
    api,
    dispose() {
      if (disposed) return
      disposed = true
      if (target[propertyName] !== api) return
      if (hadPrevious && previousDescriptor) {
        Object.defineProperty(target, propertyName, previousDescriptor)
      } else {
        delete target[propertyName]
      }
    },
  }
}

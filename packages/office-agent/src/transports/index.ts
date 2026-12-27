export {
  createMcpHandler,
  registerWebMcpTools,
  type McpHandler,
  type McpHandlerOptions,
  type RegisterWebMcpToolsOptions,
  type WebMcpModelContextLike,
  type WebMcpRegistrationHandle,
  type WebMcpToolRegistration,
} from "./mcp"

export {
  connectWebSocketBridge,
  type WebSocketBridgeConnection,
  type WebSocketBridgeOptions,
  type WebSocketBridgeState,
  type WebSocketBridgeWireMode,
  type WebSocketLike,
} from "./websocket"

export {
  attachMessagePortBridge,
  attachWindowMessageBridge,
  collectTransferables,
  createMessagePortClient,
  type MessageEventLike,
  type MessagePortBridgeOptions,
  type MessagePortClientOptions,
  type MessagePortLike,
  type OfficeRpcClient,
  type TransportHandle,
  type WindowLike,
  type WindowMessageBridgeOptions,
} from "./post-message"

export {
  attachBroadcastChannelBridge,
  createBroadcastChannelClient,
  type BroadcastChannelBridgeOptions,
  type BroadcastChannelClientOptions,
  type BroadcastChannelLike,
} from "./broadcast-channel"

export {
  mountGlobalBridge,
  type GlobalBridgeApi,
  type GlobalBridgeOptions,
  type MountedGlobalBridgeHandle,
} from "./global-handle"

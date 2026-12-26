import assert from "node:assert/strict"
import { createRequire, register } from "node:module"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath, pathToFileURL } from "node:url"

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..")
const runtimeReq = createRequire(resolve(rootDir, "packages/office-runtime/package.json"))
const { strToU8 } = runtimeReq("fflate")

const interactionEntryUrl = pathToFileURL(resolve(rootDir, "packages/office-interaction/dist/index.js")).href
const officeAgentDistUrl = pathToFileURL(resolve(rootDir, "packages/office-agent/dist/index.js")).href
const protocolDistUrl = pathToFileURL(resolve(rootDir, "packages/office-agent/dist/protocol.js")).href
const transportsDistUrl = pathToFileURL(resolve(rootDir, "packages/office-agent/dist/transports.js")).href

const hookSource = `
  export async function resolve(specifier, context, nextResolve) {
    if (specifier === "@arcships/office-interaction") {
      return { url: ${JSON.stringify(interactionEntryUrl)}, shortCircuit: true };
    }
    return nextResolve(specifier, context);
  }
`
register(`data:text/javascript,${encodeURIComponent(hookSource)}`)

const {
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  dispatchLlmToolCall,
  toAnthropicTools,
  toGeminiTools,
  toOpenAITools,
} = await import(officeAgentDistUrl)

const {
  base64ToBytes,
  bytesToBase64,
  officeErrorCodeToRpcCode,
  rpcCodeToOfficeErrorCode,
} = await import(protocolDistUrl)

const {
  attachBroadcastChannelBridge,
  attachMessagePortBridge,
  attachWindowMessageBridge,
  connectWebSocketBridge,
  createBroadcastChannelClient,
  createMcpHandler,
  createMessagePortClient,
  mountGlobalBridge,
  registerWebMcpTools,
} = await import(transportsDistUrl)

function makeSession(format = "docx", docId = `doc_${format}`) {
  let rev = 1
  const proposals = []
  const history = []
  const redoStack = []

  const tools = [
    {
      name: `read_${format}`,
      format,
      description: `Read ${format}`,
      readOnly: true,
      parameters: { type: "object", properties: {}, additionalProperties: false },
    },
    {
      name: `write_${format}`,
      format,
      description: `Write ${format}`,
      parameters: {
        type: "object",
        properties: { text: { type: "string" } },
        required: ["text"],
        additionalProperties: false,
      },
    },
  ]

  return {
    format,
    getState() {
      return {
        format,
        isDirty: history.length > 0,
        canUndo: history.length > 0,
        canRedo: redoStack.length > 0,
        pendingProposals: proposals.filter((p) => p.status === "pending"),
      }
    },
    subscribe() {
      return () => {}
    },
    getAgentTools() {
      return tools
    },
    getDocumentRevision() {
      return { format, documentId: docId, revision: `r${rev}` }
    },
    async applyAgentTransaction(txn, opts = {}) {
      rev += 1
      history.push(txn.id ?? `b${rev}`)
      redoStack.length = 0
      const mode = opts.mode ?? "review"
      const created = []
      const results = txn.calls.map((call, idx) => {
        if (mode === "review" && call.tool.startsWith("write_")) {
          const prop = {
            id: `p_${rev}_${idx}`,
            batchId: txn.id ?? `b${rev}`,
            format,
            status: "pending",
            summary: String(call.args.text ?? ""),
            author: opts.author ?? "agent",
            createdAt: new Date().toISOString(),
          }
          proposals.push(prop)
          created.push(prop)
          return { tool: call.tool, ok: true, data: call.args, proposalId: prop.id }
        }
        return { tool: call.tool, ok: true, data: call.args }
      })
      return {
        batchId: txn.id ?? `b${rev}`,
        applied: true,
        mode,
        results,
        proposals: created,
        documentRevision: { format, documentId: docId, revision: `r${rev}` },
      }
    },
    acceptProposal(id) {
      const p = proposals.find((item) => item.id === id && item.status === "pending")
      if (!p) return false
      p.status = "accepted"
      return true
    },
    rejectProposal(id) {
      const p = proposals.find((item) => item.id === id && item.status === "pending")
      if (!p) return false
      p.status = "rejected"
      return true
    },
    acceptAllProposals(batchId) {
      let c = 0
      for (const p of proposals) {
        if (p.status === "pending" && (batchId === undefined || p.batchId === batchId)) {
          p.status = "accepted"
          c += 1
        }
      }
      return c
    },
    rejectAllProposals(batchId) {
      let c = 0
      for (const p of proposals) {
        if (p.status === "pending" && (batchId === undefined || p.batchId === batchId)) {
          p.status = "rejected"
          c += 1
        }
      }
      return c
    },
    undo() {
      const item = history.pop()
      if (!item) return false
      redoStack.push(item)
      rev += 1
      return true
    },
    redo() {
      const item = redoStack.pop()
      if (!item) return false
      history.push(item)
      rev += 1
      return true
    },
    async toBytes() {
      return new Uint8Array(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, rev & 0xff]))
    },
    async saveToLocal() {
      return { method: "headless-noop", byteLength: 6, fileName: `out.${format}` }
    },
    ...(format === "ofd"
      ? {
          exportOfdAsPdf() {
            return strToU8("%PDF-1.7\n%ofd\n%%EOF\n")
          },
        }
      : {}),
  }
}

function makeFixture() {
  const runtime = createOfficeAgentRuntime({
    loaders: {
      docx: () => makeSession("docx"),
      xlsx: () => makeSession("xlsx"),
      pptx: () => makeSession("pptx"),
      ofd: () => makeSession("ofd"),
      pdf: () => makeSession("pdf"),
    },
  })
  const session = runtime.attach(makeSession("docx"), { sessionId: "s1", fileName: "memo.docx" })
  const bridge = createOfficeAgentBridge(runtime)
  return { runtime, session, bridge }
}

test("protocol base64 helpers and error code mapping round-trip cleanly", () => {
  assert.equal(bytesToBase64(new Uint8Array()), "")
  assert.equal(base64ToBytes("").byteLength, 0)

  for (const len of [1, 2, 3, 4, 17, 64, 100_003]) {
    const src = new Uint8Array(len)
    for (let i = 0; i < len; i += 1) src[i] = (i * 37 + 13) & 0xff
    const b64 = bytesToBase64(src)
    const dst = base64ToBytes(b64)
    assert.deepEqual(dst, src)
  }
  assert.deepEqual(base64ToBytes(" SGVs\r\nbG8= "), strToU8("Hello"))
  assert.throws(() => base64ToBytes("abc"))
  assert.throws(() => base64ToBytes("ab$$"))

  for (const code of [
    "REVISION_CONFLICT",
    "SESSION_NOT_FOUND",
    "SESSION_DISPOSED",
    "POLICY_DENIED",
    "FORMAT_UNSUPPORTED",
    "INVALID_PARAMS",
    "TOOL_FAILED",
    "ABORTED",
  ]) {
    assert.equal(rpcCodeToOfficeErrorCode(officeErrorCodeToRpcCode(code)), code)
  }
})

test("bridge handles all 15 office/* RPC methods and LLM tool adapters dispatch cleanly", async () => {
  const { runtime, bridge } = makeFixture()

  // Open an OFD session using base64 payload.
  const openRes = await bridge.handleRpc({
    jsonrpc: "2.0",
    id: 1,
    method: "office/openSession",
    params: {
      sessionId: "ofd1",
      format: "ofd",
      fileName: "inv.ofd",
      base64: bytesToBase64(new Uint8Array([0x50, 0x4b, 0x03, 0x04])),
    },
  })
  assert.equal(openRes.result.session.format, "ofd")

  const listRes = await bridge.handleRpc({ jsonrpc: "2.0", id: 2, method: "office/listSessions" })
  assert.equal(listRes.result.sessions.length, 2)

  const stateRes = await bridge.handleRpc({ jsonrpc: "2.0", id: 3, method: "office/getState", params: { sessionId: "s1" } })
  assert.equal(stateRes.result.documentRevision.revision, "r1")

  const toolsRes = await bridge.handleRpc({ jsonrpc: "2.0", id: 4, method: "office/listTools", params: { sessionId: "s1" } })
  assert.equal(toolsRes.result.tools.length, 2)

  // LLM schemas (OpenAI / Anthropic / Gemini).
  const openAiTools = toOpenAITools(toolsRes.result.tools, { namespace: "s1", strict: true })
  assert.equal(openAiTools[0].type, "function")
  assert.equal(openAiTools[0].function.name, "s1__read_docx")
  assert.equal(openAiTools[0].function.strict, true)

  const anthropicTools = toAnthropicTools(toolsRes.result.tools, { namespace: "s1" })
  assert.equal(anthropicTools[1].name, "s1__write_docx")
  assert.equal(anthropicTools[1].input_schema.type, "object")

  const geminiTools = toGeminiTools(toolsRes.result.tools, { namespace: "s1" })
  assert.equal(geminiTools.functionDeclarations[1].name, "s1__write_docx")

  // dispatchLlmToolCall with namespaced name + JSON string arguments.
  const dispatchRes = await dispatchLlmToolCall(runtime, {
    name: "s1__write_docx",
    arguments: JSON.stringify({ text: "hello llm" }),
    mode: "review",
  })
  assert.equal(dispatchRes.applied, true)
  const propId = dispatchRes.proposals[0].id

  assert.equal((await bridge.invoke("office/acceptProposal", { sessionId: "s1", proposalId: propId })).ok, true)

  const txnRes = await bridge.invoke("office/applyTransaction", {
    sessionId: "s1",
    calls: [{ tool: "write_docx", args: { text: "p2" } }],
    mode: "review",
  })
  assert.equal((await bridge.invoke("office/rejectProposal", { sessionId: "s1", proposalId: txnRes.proposals[0].id })).ok, true)

  const b1 = await bridge.invoke("office/callTool", { sessionId: "s1", tool: "write_docx", args: { text: "batch1" }, mode: "review" })
  assert.equal((await bridge.invoke("office/acceptAllProposals", { sessionId: "s1", batchId: b1.batchId })).count, 1)

  await bridge.invoke("office/callTool", { sessionId: "s1", tool: "write_docx", args: { text: "batch2" }, mode: "review" })
  assert.equal((await bridge.invoke("office/rejectAllProposals", { sessionId: "s1" })).count, 1)

  assert.equal((await bridge.invoke("office/undo", { sessionId: "s1" })).ok, true)
  assert.equal((await bridge.invoke("office/redo", { sessionId: "s1" })).ok, true)

  const exportedB64 = await bridge.invoke("office/exportBytes", { sessionId: "s1", encoding: "base64" })
  assert.equal(exportedB64.encoding, "base64")
  assert.equal(base64ToBytes(exportedB64.base64).byteLength, 6)

  const exportedOfdPdf = await bridge.invoke("office/exportOfdAsPdf", { sessionId: "ofd1", encoding: "bytes" })
  assert.equal(exportedOfdPdf.format, "pdf")
  assert.equal(new TextDecoder().decode(exportedOfdPdf.bytes.subarray(0, 5)), "%PDF-")

  const closed = await bridge.invoke("office/closeSession", { sessionId: "ofd1" })
  assert.equal(closed.closed, true)

  const missing = await bridge.handleRpc({ jsonrpc: "2.0", id: 9, method: "office/getState", params: { sessionId: "nope" } })
  assert.equal(missing.error.code, -32002)
  const unknown = await bridge.handleRpc({ jsonrpc: "2.0", id: 10, method: "office/doesNotExist" })
  assert.equal(unknown.error.code, -32601)

  await runtime.dispose()
})

test("Transport 1 & 2: MCP handler + WebMCP auto-sync and fallback", async () => {
  const { runtime, bridge } = makeFixture()
  const mcp = createMcpHandler(bridge)

  const init = await mcp.handleRequest({ jsonrpc: "2.0", id: 1, method: "initialize" })
  assert.equal(init.result.serverInfo.name, "@arcships/office-agent")

  const ping = await mcp.handleRequest({ jsonrpc: "2.0", id: 2, method: "ping" })
  assert.deepEqual(ping.result, {})

  const tools = await mcp.handleRequest({ jsonrpc: "2.0", id: 3, method: "tools/list" })
  assert.equal(tools.result.tools.length, 2)
  assert.equal(tools.result.tools[0].name, "s1__read_docx")

  const call = await mcp.handleRequest({
    jsonrpc: "2.0",
    id: 4,
    method: "tools/call",
    params: { name: "s1__write_docx", arguments: { text: "via mcp" } },
  })
  assert.equal(call.result.isError, false)
  assert.equal(call.result.structuredContent.applied, true)

  const resources = await mcp.handleRequest({ jsonrpc: "2.0", id: 5, method: "resources/list" })
  assert.equal(resources.result.resources.length, 3)

  const stateRes = await mcp.handleRequest({
    jsonrpc: "2.0",
    id: 6,
    method: "resources/read",
    params: { uri: resources.result.resources[1].uri },
  })
  assert.ok(JSON.parse(stateRes.result.contents[0].text).state.isDirty)

  // WebMCP unsupported runtime degrades cleanly.
  const unsupported = registerWebMcpTools(bridge, { modelContext: undefined })
  assert.equal(unsupported.supported, false)
  assert.equal(await unsupported.sync(), 0)
  unsupported.dispose()

  // WebMCP mock with registerTool + auto-sync on session open/close.
  const registered = new Map()
  const webMcpHandle = registerWebMcpTools(bridge, {
    modelContext: {
      registerTool(tool) {
        registered.set(tool.name, tool)
        return () => registered.delete(tool.name)
      },
    },
  })
  assert.equal(webMcpHandle.supported, true)
  await webMcpHandle.sync()
  assert.equal(registered.size, 2)

  // Execute a registered WebMCP tool.
  const execRes = await registered.get("s1__write_docx").execute({ text: "via webmcp" })
  assert.equal(execRes.structuredContent.applied, true)

  // Open another session -> triggers auto-sync.
  runtime.attach(makeSession("xlsx"), { sessionId: "x1" })
  await new Promise((r) => setTimeout(r, 20))
  assert.equal(registered.size, 4)

  webMcpHandle.dispose()
  assert.equal(registered.size, 0)

  await runtime.dispose()
})

test("Transport 3: WebSocket reverse tunnel supports jsonrpc, mcp, authToken, and reconnect", async () => {
  const { runtime, bridge } = makeFixture()
  const sockets = []

  class FakeWebSocket {
    constructor(url) {
      this.url = url
      this.readyState = 0
      this.sent = []
      this.listeners = new Map()
      sockets.push(this)
    }
    addEventListener(type, fn) {
      const list = this.listeners.get(type) ?? []
      list.push(fn)
      this.listeners.set(type, list)
    }
    emit(type, event) {
      for (const fn of this.listeners.get(type) ?? []) fn(event)
    }
    send(data) {
      this.sent.push(JSON.parse(data))
    }
    close() {
      this.readyState = 3
      this.emit("close", { code: 1000 })
    }
  }

  const conn = connectWebSocketBridge(bridge, {
    url: "wss://example.test/bridge",
    mode: "mcp",
    authToken: "secret-ws",
    reconnect: true,
    reconnectInitialDelayMs: 15,
    webSocketFactory: (url) => new FakeWebSocket(url),
  })

  const ws1 = sockets[0]
  ws1.readyState = 1
  ws1.emit("open", {})
  assert.equal(conn.state, "open")
  assert.deepEqual(ws1.sent[0], { type: "auth", token: "secret-ws" })

  ws1.emit("message", { data: JSON.stringify({ jsonrpc: "2.0", id: 1, method: "tools/list" }) })
  await new Promise((r) => setTimeout(r, 15))
  assert.equal(ws1.sent[1].result.tools.length, 2)

  ws1.emit("message", { data: "{not valid json" })
  await new Promise((r) => setTimeout(r, 15))
  assert.equal(ws1.sent[2].error.code, -32700)

  // Unexpected close triggers reconnect.
  ws1.readyState = 3
  ws1.emit("close", { code: 1006 })
  assert.equal(conn.state, "reconnecting")
  await new Promise((r) => setTimeout(r, 40))
  assert.equal(sockets.length, 2)

  conn.close()
  assert.equal(conn.state, "closed")
  await runtime.dispose()
})

test("Transport 4 & 5: Window postMessage origin security + real MessageChannel zero-copy Transferable", async () => {
  const { runtime, bridge } = makeFixture()

  // Strict allowedOrigins check.
  assert.throws(() => attachWindowMessageBridge(bridge, { allowedOrigins: [] }), TypeError)
  assert.throws(() => attachWindowMessageBridge(bridge, { allowedOrigins: ["*"] }), TypeError)

  const listeners = new Set()
  const fakeWindow = {
    addEventListener(type, fn) {
      if (type === "message") listeners.add(fn)
    },
    removeEventListener(type, fn) {
      if (type === "message") listeners.delete(fn)
    },
  }
  const rejected = []
  const winHandle = attachWindowMessageBridge(bridge, {
    windowObject: fakeWindow,
    allowedOrigins: ["https://trusted.example"],
    authToken: "tok-win",
    onRejectedOrigin: (origin) => rejected.push(origin),
  })

  const replies = []
  const source = {
    postMessage(msg, targetOrigin, transfer) {
      replies.push({ msg, targetOrigin, transfer })
    },
  }

  for (const fn of listeners) {
    await fn({
      origin: "https://evil.example",
      source,
      data: {
        __agenticOffice: true,
        channel: "agentic-office",
        kind: "request",
        authToken: "tok-win",
        payload: { jsonrpc: "2.0", id: 1, method: "office/listSessions" },
      },
    })
  }
  assert.deepEqual(rejected, ["https://evil.example"])
  assert.equal(replies.length, 0)

  for (const fn of listeners) {
    await fn({
      origin: "https://trusted.example",
      source,
      data: {
        __agenticOffice: true,
        channel: "agentic-office",
        kind: "request",
        authToken: "wrong",
        payload: { jsonrpc: "2.0", id: 2, method: "office/listSessions" },
      },
    })
  }
  assert.equal(replies[0].msg.payload.error.code, -32008)

  for (const fn of listeners) {
    await fn({
      origin: "https://trusted.example",
      source,
      data: {
        __agenticOffice: true,
        channel: "agentic-office",
        kind: "request",
        authToken: "tok-win",
        payload: { jsonrpc: "2.0", id: 3, method: "office/exportBytes", params: { sessionId: "s1", encoding: "bytes" } },
      },
    })
  }
  assert.equal(replies[1].targetOrigin, "https://trusted.example")
  assert.equal(replies[1].transfer.length, 1)
  assert.ok(replies[1].transfer[0] instanceof ArrayBuffer)
  winHandle.dispose()

  // Real Node MessageChannel with zero-copy Transferable ArrayBuffer!
  const { port1, port2 } = new MessageChannel()
  const mpServer = attachMessagePortBridge(bridge, port1, { authToken: "tok-mp" })
  const mpClient = createMessagePortClient(port2, { authToken: "tok-mp", timeoutMs: 2000 })

  const outgoing = new Uint8Array(new ArrayBuffer(4))
  outgoing.set([0x25, 0x50, 0x44, 0x46])
  const opened = await mpClient.invoke("office/openSession", {
    sessionId: "mp-pdf",
    format: "pdf",
    bytes: outgoing,
  })
  assert.equal(opened.session.format, "pdf")
  // Zero-copy transfer detaches the sender's underlying ArrayBuffer!
  assert.equal(outgoing.buffer.byteLength, 0)

  const exported = await mpClient.invoke("office/exportBytes", {
    sessionId: "mp-pdf",
    encoding: "bytes",
  })
  assert.ok(exported.bytes instanceof Uint8Array)
  assert.equal(exported.byteLength, 6)

  mpClient.dispose()
  mpServer.dispose()
  port1.close()
  port2.close()
  await runtime.dispose()
})

test("Transport 6: real BroadcastChannel cross-tab RPC + authToken", async () => {
  const { runtime, bridge } = makeFixture()
  const channelName = `agentic-office-test-${Date.now()}-${Math.random().toString(36).slice(2)}`

  const server = attachBroadcastChannelBridge(bridge, { channelName, authToken: "bc-tok" })
  const client = createBroadcastChannelClient({ channelName, authToken: "bc-tok", timeoutMs: 2000 })
  const badClient = createBroadcastChannelClient({ channelName, authToken: "wrong", timeoutMs: 2000 })

  const list = await client.invoke("office/listSessions")
  assert.equal(list.sessions.length, 1)
  assert.equal(list.sessions[0].sessionId, "s1")

  const call = await client.invoke("office/callTool", {
    sessionId: "s1",
    tool: "write_docx",
    args: { text: "cross-tab" },
  })
  assert.equal(call.applied, true)

  const denied = await badClient.request("office/listSessions")
  assert.equal(denied.error.code, -32008)

  badClient.dispose()
  client.dispose()
  server.dispose()
  await runtime.dispose()
})

test("Global handle mountGlobalBridge enforces authToken and restores target on dispose", async () => {
  const { runtime, bridge } = makeFixture()
  const target = { __AGENTIC_OFFICE__: "pre-existing" }

  const mounted = mountGlobalBridge(bridge, {
    globalObject: target,
    authToken: "global-secret",
    exposeMcp: true,
  })
  assert.equal(mounted.propertyName, "__AGENTIC_OFFICE__")
  assert.equal(target.__AGENTIC_OFFICE__.requiresAuth, true)

  await assert.rejects(() => target.__AGENTIC_OFFICE__.listSessions())
  await assert.rejects(() => target.__AGENTIC_OFFICE__.listSessions("wrong"))
  const sessions = await target.__AGENTIC_OFFICE__.listSessions("global-secret")
  assert.equal(sessions.sessions.length, 1)

  const unauthRpc = await target.__AGENTIC_OFFICE__.handleRpc({ jsonrpc: "2.0", id: 1, method: "office/listSessions" })
  assert.equal(unauthRpc.error.code, -32008)

  const authMcp = await target.__AGENTIC_OFFICE__.mcp.handleRequest(
    { jsonrpc: "2.0", id: 2, method: "tools/list" },
    "global-secret",
  )
  assert.equal(authMcp.result.tools.length, 2)

  mounted.dispose()
  assert.equal(target.__AGENTIC_OFFICE__, "pre-existing")

  // Without pre-existing property, dispose deletes it cleanly.
  const emptyTarget = {}
  const m2 = mountGlobalBridge(bridge, { globalObject: emptyTarget })
  assert.ok("__AGENTIC_OFFICE__" in emptyTarget)
  m2.dispose()
  assert.equal("__AGENTIC_OFFICE__" in emptyTarget, false)

  await runtime.dispose()
})

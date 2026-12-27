import assert from "node:assert/strict"
import { createHash } from "node:crypto"
import { existsSync, readdirSync, readFileSync } from "node:fs"
import { createRequire, register } from "node:module"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath, pathToFileURL } from "node:url"
import { inflateSync } from "node:zlib"

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..")
const fflateReq = createRequire(
  existsSync(resolve(rootDir, "packages/office-runtime/package.json")) &&
    existsSync(resolve(rootDir, "packages/office-runtime/node_modules/fflate"))
    ? resolve(rootDir, "packages/office-runtime/package.json")
    : "D:/code/agentic-office-ui/packages/office-runtime/package.json",
)
const { unzipSync } = fflateReq("fflate")

const interactionDist = existsSync(resolve(rootDir, "packages/office-interaction/dist/index.js"))
  ? resolve(rootDir, "packages/office-interaction/dist/index.js")
  : "D:/code/agentic-office-ui/packages/office-interaction/dist/index.js"

const hookSource = `
  export async function resolve(specifier, context, nextResolve) {
    if (specifier === "@arcships/office-interaction") {
      return { url: ${JSON.stringify(pathToFileURL(interactionDist).href)}, shortCircuit: true };
    }
    return nextResolve(specifier, context);
  }
`
register(`data:text/javascript,${encodeURIComponent(hookSource)}`)

const {
  OFFICE_AGENT_RPC_ERROR_CODES,
  OFFICE_AGENT_RPC_METHODS,
  OfficeAgentError,
  base64ToBytes,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  officeErrorCodeToRpcCode,
  rpcCodeToOfficeErrorCode,
  toAnthropicTools,
  toGeminiTools,
  toOpenAITools,
  validateXmlWellFormed,
} = await import(pathToFileURL(resolve(rootDir, "packages/office-agent/dist/index.js")).href)

const {
  attachMessagePortBridge,
  attachWindowMessageBridge,
  createMcpHandler,
} = await import(pathToFileURL(resolve(rootDir, "packages/office-agent/dist/transports.js")).href)

const manifest = JSON.parse(
  readFileSync(resolve(rootDir, "tests/editing-benchmark-corpus/manifest.json"), "utf8"),
)

function sha256(bytes) {
  return createHash("sha256").update(bytes).digest("hex")
}

function readFixtureBytes(id) {
  const all = [...manifest.syntheticFixtures, ...manifest.faultInjected, ...manifest.referencedFixtures]
  const found = all.find((item) => item.id === id)
  assert.ok(found, `Fixture ${id} not found in manifest`)
  return new Uint8Array(readFileSync(resolve(rootDir, found.path)))
}

function makeBytesBackedSession(format, initialBytes, opts = {}) {
  let bytes = new Uint8Array(initialBytes)
  let revision = 1
  const tools = opts.tools ?? [
    {
      name: `read_${format}`,
      format,
      description: `Read content from the active ${format} document in full detail for inspection.`,
      readOnly: true,
      parameters: {
        type: "object",
        properties: { pageIndex: { type: "number", description: "0-based page index" } },
        additionalProperties: false,
      },
    },
    {
      name: `edit_${format}`,
      format,
      description: `Edit content inside the active ${format} document.`,
      parameters: {
        type: "object",
        properties: { text: { type: "string", description: "Replacement text" } },
        required: ["text"],
        additionalProperties: false,
      },
    },
  ]

  return {
    format,
    getState() {
      return { format, isDirty: revision > 1, canUndo: false, canRedo: false, pendingProposals: [] }
    },
    subscribe() {
      return () => {}
    },
    getAgentTools() {
      return tools
    },
    getDocumentRevision() {
      return { format, documentId: opts.documentId ?? `doc_${format}`, revision: `r${revision}` }
    },
    async applyAgentTransaction(txn, txOpts = {}) {
      revision += 1
      return {
        batchId: txn.id ?? `b${revision}`,
        applied: true,
        mode: txOpts.mode ?? "immediate",
        results: txn.calls.map((c) => ({
          tool: c.tool,
          ok: true,
          data: c.tool === "read_page_text" ? { text: "Mock PDF page text" } : { echoed: c.args },
        })),
        proposals: [],
        documentRevision: { format, documentId: opts.documentId ?? `doc_${format}`, revision: `r${revision}` },
      }
    },
    acceptProposal: () => false,
    rejectProposal: () => false,
    acceptAllProposals: () => 0,
    rejectAllProposals: () => 0,
    undo: () => false,
    redo: () => false,
    async toBytes() {
      return bytes
    },
    async saveToLocal() {
      return { method: "headless-noop", byteLength: bytes.byteLength, fileName: `out.${format}` }
    },
    dispose() {},
  }
}

function makeRuntime(config = {}) {
  const loader = (fmt) => (ctx) => makeBytesBackedSession(fmt, ctx.bytes, { documentId: ctx.documentId })
  const runtime = createOfficeAgentRuntime({
    ...config,
    loaders: {
      docx: loader("docx"),
      xlsx: loader("xlsx"),
      pptx: loader("pptx"),
      ofd: loader("ofd"),
      pdf: loader("pdf"),
      ...(config.loaders ?? {}),
    },
  })
  const bridge = createOfficeAgentBridge(runtime)
  return { runtime, bridge }
}

test("protocol exposes VALIDATION_FAILED, UNAUTHORIZED, and all 13 new RPC methods", () => {
  assert.equal(OFFICE_AGENT_RPC_ERROR_CODES.VALIDATION_FAILED, -32010)
  assert.equal(rpcCodeToOfficeErrorCode(OFFICE_AGENT_RPC_ERROR_CODES.UNAUTHORIZED), "UNAUTHORIZED")
  assert.equal(rpcCodeToOfficeErrorCode(OFFICE_AGENT_RPC_ERROR_CODES.VALIDATION_FAILED), "VALIDATION_FAILED")
  assert.equal(officeErrorCodeToRpcCode("VALIDATION_FAILED"), -32010)
  assert.equal(officeErrorCodeToRpcCode("UNAUTHORIZED"), -32008)

  for (const method of [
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
  ]) {
    assert.ok(OFFICE_AGENT_RPC_METHODS.includes(method), `Missing RPC method ${method}`)
  }
})

test("office/createDocument creates valid DOCX, XLSX, PPTX, OFD packages", async () => {
  const { runtime, bridge } = makeRuntime()

  const docx = await bridge.invoke("office/createDocument", {
    format: "docx",
    markdown: "# Quarterly Report\n\nSummary **Q4** results.\n\n| Item | Value |\n| --- | --- |\n| Revenue | 120 |",
  })
  assert.equal(docx.session.format, "docx")
  const docxVal = await bridge.invoke("office/validate", { sessionId: docx.session.sessionId })
  assert.equal(docxVal.ok, true, JSON.stringify(docxVal.issues))
  const docxExtract = await bridge.invoke("office/extractContent", {
    sessionId: docx.session.sessionId,
    format: "markdown",
  })
  assert.match(docxExtract.content, /Quarterly Report/)
  assert.match(docxExtract.content, /Revenue/)

  const xlsx = await bridge.invoke("office/createDocument", {
    format: "xlsx",
    sheets: [{ name: "Data", rows: [["Item", "Qty", "Price", "Total"], ["Widget", 3, 25, "=B2*C2"]] }],
  })
  assert.equal(xlsx.session.format, "xlsx")
  const xlsxVal = await bridge.invoke("office/validate", { sessionId: xlsx.session.sessionId })
  assert.equal(xlsxVal.ok, true, JSON.stringify(xlsxVal.issues))

  const pptx = await bridge.invoke("office/createDocument", {
    format: "pptx",
    outline: [{ title: "Intro" }, { title: "Metrics", bullets: ["ARR +40%"] }, { title: "Next Steps" }],
  })
  assert.equal(pptx.session.format, "pptx")
  const pptxVal = await bridge.invoke("office/validate", { sessionId: pptx.session.sessionId })
  assert.equal(pptxVal.ok, true, JSON.stringify(pptxVal.issues))

  const ofd = await bridge.invoke("office/createDocument", {
    format: "ofd",
    pages: [{ title: "Notice", text: "Hello OFD" }],
  })
  assert.equal(ofd.session.format, "ofd")
  const ofdVal = await bridge.invoke("office/validate", { sessionId: ofd.session.sessionId })
  assert.equal(ofdVal.ok, true, JSON.stringify(ofdVal.issues))

  await runtime.dispose()
})

test("T31 extractContent across DOCX, XLSX, PPTX, OFD, and PDF", async () => {
  const { runtime, bridge } = makeRuntime()

  for (const [fixtureId, format, expected] of [
    ["syn-docx-split-runs", "docx", "Master Service Agreement"],
    ["syn-xlsx-financial-v1", "xlsx", "Summary"],
    ["syn-pptx-qbr-deck", "pptx", "Quarterly Business Review"],
    ["syn-ofd-notice-unsigned", "ofd", "{{doc_no}}"],
  ]) {
    const opened = await bridge.invoke("office/openSession", {
      bytes: readFixtureBytes(fixtureId),
      format,
    })
    const sid = opened.session.sessionId
    const md = await bridge.invoke("office/extractContent", { sessionId: sid, format: "markdown" })
    assert.equal(md.contentType, "text/markdown")
    assert.ok(String(md.content).includes(expected), `${format} markdown missing ${expected}`)
    const json = await bridge.invoke("office/extractContent", { sessionId: sid, format: "json" })
    assert.equal(json.contentType, "application/json")
    assert.equal(json.content.format, format)
    const txt = await bridge.invoke("office/extractContent", { sessionId: sid, format: "text" })
    assert.equal(txt.contentType, "text/plain")
    assert.ok(String(txt.content).length > 0)
  }

  const pdfSession = runtime.attach(
    makeBytesBackedSession("pdf", new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d]), {
      tools: [
        {
          name: "read_page_text",
          format: "pdf",
          description: "Read page text",
          readOnly: true,
          parameters: { type: "object", properties: { pageIndex: { type: "number" } } },
        },
      ],
    }),
    { sessionId: "pdf1" },
  )
  const pdfMd = await bridge.invoke("office/extractContent", { sessionId: pdfSession.sessionId, format: "markdown" })
  assert.match(pdfMd.content, /Mock PDF page text/)

  await runtime.dispose()
})

test("T06 DOCX L1 query + L2 add/set/remove/move/swap/findReplace verbs", async () => {
  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-docx-split-runs"),
    format: "docx",
  })
  const sid = opened.session.sessionId

  const q = await bridge.invoke("office/query", { sessionId: sid, selector: "p:contains(Appendix)" })
  assert.ok(q.count >= 1)
  assert.match(q.matches[0].text, /APPENDIX_UNTOUCHED_MARKER_2026/)

  const g = await bridge.invoke("office/get", { sessionId: sid, selector: "/body/p[1]" })
  assert.equal(g.found, true)
  assert.equal(g.item.text, "Master Service Agreement")

  const headings = await bridge.invoke("office/query", { sessionId: sid, selector: "heading" })
  assert.equal(headings.count, 1)

  const tables = await bridge.invoke("office/query", { sessionId: sid, selector: "/body/tbl[1]" })
  assert.equal(tables.count, 1)

  const comments = await bridge.invoke("office/query", { sessionId: sid, selector: "comment" })
  assert.ok(comments.count >= 1)

  const mut = await bridge.invoke("office/mutate", {
    sessionId: sid,
    verb: "add",
    after: "find:Schedule of Line Items",
    node: { type: "paragraph", text: "Inserted via L2 verb" },
  })
  assert.equal(mut.ok, true)

  const extracted = await bridge.invoke("office/extractContent", { sessionId: sid, format: "text" })
  assert.ok(extracted.content.includes("Inserted via L2 verb"))

  const found = await bridge.invoke("office/query", {
    sessionId: sid,
    selector: "p:contains(Inserted via L2 verb)",
  })
  assert.equal(found.count, 1)

  const setRes = await bridge.invoke("office/mutate", {
    sessionId: sid,
    verb: "set",
    target: found.matches[0].path,
    value: "Updated via L2 set",
  })
  assert.equal(setRes.ok, true)
  const afterSet = await bridge.invoke("office/get", { sessionId: sid, selector: found.matches[0].path })
  assert.equal(afterSet.item.text, "Updated via L2 set")

  const frRes = await bridge.invoke("office/mutate", {
    sessionId: sid,
    verb: "findReplace",
    find: "Updated via L2 set",
    replace: "Replaced via L2 findReplace",
  })
  assert.equal(frRes.ok, true)
  assert.equal(frRes.detail.replacedCount, 1)

  const rmRes = await bridge.invoke("office/mutate", {
    sessionId: sid,
    verb: "remove",
    target: "p:contains(Replaced via L2 findReplace)",
  })
  assert.equal(rmRes.ok, true)
  const gone = await bridge.invoke("office/query", {
    sessionId: sid,
    selector: "p:contains(Replaced via L2 findReplace)",
  })
  assert.equal(gone.count, 0)

  await runtime.dispose()
})

test("T15 XLSX L1 query + atomic L2 batch rollback on INVALID!999", async () => {
  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-xlsx-financial-v1"),
    format: "xlsx",
  })
  const sid = opened.session.sessionId

  const qRange = await bridge.invoke("office/query", { sessionId: sid, selector: "Summary!B2:B5" })
  assert.equal(qRange.count, 4)
  assert.equal(qRange.matches[0].data.value, 370)

  const qSheet = await bridge.invoke("office/query", { sessionId: sid, selector: "sheet:Summary" })
  assert.equal(qSheet.count, 1)
  const qSheetIdx = await bridge.invoke("office/query", { sessionId: sid, selector: "/sheet[1]" })
  assert.equal(qSheetIdx.count, 1)

  const before = await bridge.invoke("office/get", { sessionId: sid, selector: "Assumptions!B2" })
  assert.equal(before.item.data.value, 0.15)

  const batchRes = await bridge.invoke("office/batch", {
    sessionId: sid,
    ops: [
      { verb: "set", target: "Assumptions!B2", value: 0.2 },
      { verb: "set", target: "INVALID!999", value: 1 },
    ],
  })
  assert.equal(batchRes.ok, false)
  assert.equal(batchRes.rolledBack, true)
  assert.equal(batchRes.failedIndex, 1)
  assert.equal(batchRes.errorCode, "INVALID_PARAMS")

  const after = await bridge.invoke("office/get", { sessionId: sid, selector: "Assumptions!B2" })
  assert.equal(after.item.data.value, 0.15, "Assumptions!B2 must roll back to 0.15")

  await runtime.dispose()
})

test("T21 PPTX L1 slide[2] shape + L3 rawGet preserves <p:timing>", async () => {
  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-pptx-qbr-deck"),
    format: "pptx",
  })
  const sid = opened.session.sessionId

  const shapes = await bridge.invoke("office/query", { sessionId: sid, selector: "slide[2] shape" })
  assert.equal(shapes.count, 1)
  assert.match(shapes.matches[0].text, /Animation Timing Preservation Slide/)

  const notes = await bridge.invoke("office/query", { sessionId: sid, selector: "slide[1] notes" })
  assert.equal(notes.count, 1)

  const tables = await bridge.invoke("office/query", { sessionId: sid, selector: "slide[1] table" })
  assert.equal(tables.count, 1)

  const rawSlide2 = await bridge.invoke("office/rawGet", { sessionId: sid, part: "ppt/slides/slide2.xml" })
  assert.ok(rawSlide2.xml.includes("<p:timing>"))
  assert.ok(rawSlide2.xml.includes("<p:animEffect"))

  await runtime.dispose()
})

test("T07 L3 rawSet surgical patch preserves untouched ZIP entries SHA-256 byte-identically", async () => {
  const { runtime, bridge } = makeRuntime()
  const inputBytes = readFixtureBytes("syn-docx-split-runs")
  const inputEntries = unzipSync(inputBytes)

  const opened = await bridge.invoke("office/openSession", {
    bytes: inputBytes,
    format: "docx",
  })
  const sid = opened.session.sessionId
  const revBefore = opened.session.revision

  const parts = await bridge.invoke("office/rawListParts", { sessionId: sid })
  assert.ok(parts.parts.some((p) => p.part === "word/header1.xml"))

  const headerBefore = await bridge.invoke("office/rawGet", { sessionId: sid, part: "word/header1.xml" })
  assert.ok(headerBefore.xml.includes("{{contract_id}}"))

  const patched = await bridge.invoke("office/rawSet", {
    sessionId: sid,
    part: "word/header1.xml",
    find: "{{contract_id}}",
    replace: "RAW-2026-01",
  })
  assert.equal(patched.ok, true)
  assert.equal(patched.sessionId, sid)
  assert.equal(patched.replacedCount, 1)
  assert.notEqual(patched.revision, revBefore)

  const headerAfter = await bridge.invoke("office/rawGet", { sessionId: sid, part: "word/header1.xml" })
  assert.ok(headerAfter.xml.includes("RAW-2026-01"))
  assert.ok(!headerAfter.xml.includes("{{contract_id}}"))

  const exported = await bridge.invoke("office/exportBytes", { sessionId: sid, encoding: "bytes" })
  const outputEntries = unzipSync(exported.bytes)

  for (const [name, inData] of Object.entries(inputEntries)) {
    if (name === "word/header1.xml") continue
    assert.ok(outputEntries[name], `Missing untouched part ${name}`)
    assert.equal(sha256(outputEntries[name]), sha256(inData), `Part ${name} SHA-256 changed!`)
  }

  await runtime.dispose()
})

test("T36 security guards: malformed XML, path traversal, readOnly, signed OFD, unauthorized postMessage", async () => {
  assert.equal(validateXmlWellFormed("<w:body><unclosed>").ok, false)
  assert.equal(validateXmlWellFormed("<a/>").ok, true)
  assert.equal(validateXmlWellFormed("<a></b>").ok, false)
  assert.equal(validateXmlWellFormed("<a x='1' x='2'/>").ok, false)

  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-docx-split-runs"),
    format: "docx",
  })
  const sid = opened.session.sessionId

  // Malformed XML -> VALIDATION_FAILED
  const malRpc = await bridge.handleRpc({
    jsonrpc: "2.0",
    id: 1,
    method: "office/rawSet",
    params: { sessionId: sid, part: "word/document.xml", xml: "<w:body><unclosed>" },
  })
  assert.equal(malRpc.error.data.errorCode, "VALIDATION_FAILED")
  assert.equal(malRpc.error.code, -32010)

  // Path traversal -> POLICY_DENIED
  for (const badPath of ["../../etc/passwd", "/etc/passwd", "word\\document.xml", "word/bad\x00.xml"]) {
    const travRpc = await bridge.handleRpc({
      jsonrpc: "2.0",
      id: 2,
      method: "office/rawSet",
      params: { sessionId: sid, part: badPath, xml: "<ok/>" },
    })
    assert.equal(travRpc.error.data.errorCode, "POLICY_DENIED", `Path "${badPath}" must be blocked`)
  }

  // Signed OFD parts -> POLICY_DENIED
  const sealed = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("ref-ofd-sealed"),
    format: "ofd",
  })
  const sealedSid = sealed.session.sessionId
  const sealedParts = await bridge.invoke("office/rawListParts", { sessionId: sealedSid })
  const sigPart = sealedParts.parts.find((p) => p.protected)
  assert.ok(sigPart, "Sealed OFD must mark signed/seal parts as protected")
  const sealTamper = await bridge.handleRpc({
    jsonrpc: "2.0",
    id: 3,
    method: "office/rawSet",
    params: { sessionId: sealedSid, part: sigPart.part, xml: "<tampered/>" },
  })
  assert.equal(sealTamper.error.data.errorCode, "POLICY_DENIED")

  // readOnly policy -> POLICY_DENIED on rawSet, mutate, batch
  runtime.setPolicy({ readOnly: true })
  for (const [method, params] of [
    ["office/rawSet", { sessionId: sid, part: "word/header1.xml", find: "{{contract_id}}", replace: "NO" }],
    ["office/mutate", { sessionId: sid, verb: "findReplace", find: "Master", replace: "Blocked" }],
    ["office/batch", { sessionId: sid, ops: [{ verb: "findReplace", find: "Master", replace: "Blocked" }] }],
  ]) {
    const roRpc = await bridge.handleRpc({ jsonrpc: "2.0", id: 4, method, params })
    assert.equal(roRpc.error.data.errorCode, "POLICY_DENIED", `${method} must be blocked in readOnly`)
  }

  // postMessage UNAUTHORIZED token + silent drop disallowed origin
  const listeners = new Set()
  const rejected = []
  const winHandle = attachWindowMessageBridge(bridge, {
    windowObject: {
      addEventListener(type, fn) { if (type === "message") listeners.add(fn) },
      removeEventListener(type, fn) { if (type === "message") listeners.delete(fn) },
    },
    allowedOrigins: ["https://trusted.example"],
    authToken: "good-tok",
    onRejectedOrigin: (o) => rejected.push(o),
  })
  const replies = []
  const src = { postMessage(msg) { replies.push(msg) } }
  for (const fn of listeners) {
    await fn({
      origin: "https://evil.example",
      source: src,
      data: { __agenticOffice: true, channel: "agentic-office", kind: "request", payload: { jsonrpc: "2.0", id: 1, method: "office/listSessions" } },
    })
    await fn({
      origin: "https://trusted.example",
      source: src,
      data: { __agenticOffice: true, channel: "agentic-office", kind: "request", authToken: "bad-tok", payload: { jsonrpc: "2.0", id: 2, method: "office/listSessions" } },
    })
  }
  assert.deepEqual(rejected, ["https://evil.example"])
  assert.equal(replies.length, 1)
  assert.equal(replies[0].payload.error.data.errorCode, "UNAUTHORIZED")
  winHandle.dispose()

  // MessagePort UNAUTHORIZED
  const { port1, port2 } = new MessageChannel()
  const mpReplies = []
  port2.addEventListener("message", (ev) => mpReplies.push(ev.data))
  port2.start()
  const mpHandle = attachMessagePortBridge(bridge, port1, { authToken: "good-tok" })
  port2.postMessage({
    __agenticOffice: true,
    channel: "agentic-office",
    kind: "request",
    authToken: "wrong",
    payload: { jsonrpc: "2.0", id: 9, method: "office/listSessions" },
  })
  await new Promise((r) => setTimeout(r, 20))
  assert.equal(mpReplies[0].payload.error.data.errorCode, "UNAUTHORIZED")
  mpHandle.dispose()
  port1.close()
  port2.close()

  await runtime.dispose()
})

test("C3.01 / T32 validate() achieves 100% recall on F01-F10 and 0 false positives on clean fixtures", async () => {
  const { runtime, bridge } = makeRuntime()

  // Clean synthetic fixtures: 0 errors, 0 warnings!
  for (const fx of manifest.syntheticFixtures) {
    const bytes = readFixtureBytes(fx.id)
    const report = await bridge.invoke("office/validate", { bytes, format: fx.format })
    assert.equal(report.ok, true, `Clean fixture ${fx.id} failed validate: ${JSON.stringify(report.issues)}`)
    assert.equal(report.errorCount, 0, `Clean fixture ${fx.id} had errors: ${JSON.stringify(report.issues)}`)
    assert.equal(report.warningCount, 0, `Clean fixture ${fx.id} had warnings: ${JSON.stringify(report.issues)}`)
  }

  // All 10 fault-injected fixtures: 100% recall with expected codes!
  const expectedCodes = {
    F01: ["BROKEN_RELATIONSHIP"],
    F02: ["MALFORMED_XML"],
    F03: ["MISSING_CONTENT_TYPE"],
    F04: ["BROKEN_TABLE", "EMPTY_HEADING"],
    F05: ["FORMULA_DIV0"],
    F06: ["FORMULA_REF"],
    F07: ["FORMULA_NAME"],
    F08: ["LAYOUT_OVERFLOW", "LAYOUT_OVERLAP"],
    F09: ["MISSING_SLIDE_REL"],
    F10: ["MISSING_OFD_RESOURCE"],
  }
  for (const fault of manifest.faultInjected) {
    const bytes = readFixtureBytes(fault.id)
    const report = await bridge.invoke("office/validate", { bytes, format: fault.format })
    const codes = new Set(report.issues.map((i) => i.code))
    assert.equal(report.ok, false, `Fault ${fault.id} (${fault.faultClass}) must fail validate`)
    for (const wanted of expectedCodes[fault.id]) {
      assert.ok(codes.has(wanted), `Fault ${fault.id} expected ${wanted}, got ${[...codes].join(", ")}`)
    }
  }

  // Base64 input for corrupted non-ZIP file
  const badB64 = Buffer.from("not a zip or pdf").toString("base64")
  const badReport = await bridge.invoke("office/validate", { base64: badB64, format: "docx" })
  assert.equal(badReport.ok, false)
  assert.equal(badReport.issues[0].code, "CORRUPT_ARCHIVE")

  await runtime.dispose()
})

test("C3.02 / T33 capturePreview returns valid PNG (IHDR + zlib IDAT + IEND) and boxes", async () => {
  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-pptx-qbr-deck"),
    format: "pptx",
  })
  const sid = opened.session.sessionId

  const preview = await bridge.invoke("office/capturePreview", { sessionId: sid, pageIndex: 0, encoding: "bytes" })
  assert.equal(preview.mimeType, "image/png")
  assert.equal(preview.source, "headless-wireframe")
  assert.ok(preview.boxes.length >= 3)

  const png = preview.bytes
  assert.deepEqual([...png.subarray(0, 8)], [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
  const view = new DataView(png.buffer, png.byteOffset, png.byteLength)
  // Verify IHDR
  assert.equal(new TextDecoder().decode(png.subarray(12, 16)), "IHDR")
  const w = view.getUint32(16, false)
  const h = view.getUint32(20, false)
  assert.equal(w, preview.width)
  assert.equal(h, preview.height)
  // Verify IDAT inflates to exact scanline length (h * (1 + w*4))
  let offset = 8
  const idatParts = []
  let sawIend = false
  while (offset < png.byteLength) {
    const len = view.getUint32(offset, false)
    const type = new TextDecoder().decode(png.subarray(offset + 4, offset + 8))
    const data = png.subarray(offset + 8, offset + 8 + len)
    if (type === "IDAT") idatParts.push(data)
    if (type === "IEND") sawIend = true
    offset += 12 + len
  }
  assert.ok(sawIend, "PNG missing IEND chunk")
  const rawIdat = Buffer.concat(idatParts)
  const inflated = inflateSync(rawIdat)
  assert.equal(inflated.byteLength, h * (1 + w * 4))

  // Hook override test
  const hookedSession = runtime.attach(makeBytesBackedSession("docx", readFixtureBytes("syn-docx-split-runs")), {
    sessionId: "hooked-1",
    capturePreview: () => ({
      bytes: png,
      width: w,
      height: h,
      boxes: [{ id: "custom", type: "shape", x: 1, y: 2, width: 3, height: 4 }],
    }),
  })
  const hookedPreview = await bridge.invoke("office/capturePreview", {
    sessionId: hookedSession.sessionId,
    encoding: "base64",
  })
  assert.equal(hookedPreview.source, "hook")
  assert.deepEqual(base64ToBytes(hookedPreview.base64), png)
  assert.equal(hookedPreview.boxes[0].id, "custom")

  await runtime.dispose()
})

test("C3.03 / T34 describe(), compact LLM adapters, and MCP built-in RPCs", async () => {
  const { runtime, bridge } = makeRuntime()
  const opened = await bridge.invoke("office/openSession", {
    bytes: readFixtureBytes("syn-docx-split-runs"),
    format: "docx",
  })
  const sid = opened.session.sessionId

  const full = await bridge.invoke("office/describe", { sessionId: sid, compact: false })
  const compact = await bridge.invoke("office/describe", { sessionId: sid, compact: true })
  assert.equal(compact.compact, true)
  assert.ok(compact.rpcMethods.includes("office/validate"))
  assert.ok(JSON.stringify(compact).length < JSON.stringify(full).length)

  const tools = runtime.requireSession(sid).getAgentTools()
  assert.ok(JSON.stringify(toOpenAITools(tools, { compact: true })).length < JSON.stringify(toOpenAITools(tools)).length)
  assert.ok(JSON.stringify(toAnthropicTools(tools, { compact: true })).length < JSON.stringify(toAnthropicTools(tools)).length)
  assert.ok(JSON.stringify(toGeminiTools(tools, { compact: true })).length < JSON.stringify(toGeminiTools(tools)).length)

  const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })
  const mcpTools = await mcp.listTools()
  assert.ok(mcpTools.some((t) => t.name === "office_validate"))
  assert.ok(mcpTools.some((t) => t.name === "office_query"))
  const mcpCall = await mcp.handleRequest({
    jsonrpc: "2.0",
    id: 1,
    method: "tools/call",
    params: { name: "office_query", arguments: { sessionId: sid, selector: "heading" } },
  })
  assert.equal(mcpCall.result.isError, false)
  assert.equal(mcpCall.result.structuredContent.count, 1)

  await runtime.dispose()
})

test("dist/** contains zero vue, @arcships/office-runtime, or Node builtin imports", () => {
  const distDir = resolve(rootDir, "packages/office-agent/dist")
  const files = readdirSync(distDir).filter((f) => f.endsWith(".js"))
  assert.ok(files.length > 0)
  const forbidden = /(?:from\s+["'](?:vue|@arcships\/office-runtime|node:[^"']+|fs|path|crypto|zlib|buffer|stream)["']|require\(["'](?:vue|@arcships\/office-runtime|node:[^"']+|fs|path|crypto|zlib|buffer|stream)["']\))/gu
  for (const file of files) {
    const content = readFileSync(resolve(distDir, file), "utf8")
    const matches = content.match(forbidden)
    assert.equal(matches, null, `Forbidden import in ${file}: ${JSON.stringify(matches)}`)
  }
})

import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import { resolve } from "node:path"
import test from "node:test"
import {
  createMcpHandler,
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
  extractVbaSourcesFromProjectBin,
  formatCanonicalHandle,
  inspectDocumentCapabilities,
  inspectTimeline,
  listMedia,
  listScripts,
  parseCanonicalHandle,
  readMedia,
  readScript,
  replaceMedia,
  runBatchScript,
  sampleMedia,
  sha256Hex,
  stripScripts,
  toAnthropicToolResult,
  toGeminiToolResult,
  toOpenAIToolResult,
  updateMediaPlayback,
  updateTimeline,
  extractMedia,
  inspectMedia,
} from "../../packages/office-agent/dist/index.js"
import { createDocxAgentSession } from "../../packages/docx-core/dist/agent/index.js"
import { createXlsxAgentSession } from "../../packages/xlsx-core/dist/agent.js"
import { createPptxAgentSession } from "../../packages/pptx-core/dist/editor.js"

const { unzipSync } = createRequire(resolve(import.meta.dirname, "../../packages/office-runtime/package.json"))("fflate")

const CORPUS_V2 = resolve(import.meta.dirname, "../editing-benchmark-corpus-v2/files")
const DOCX_ALIGN = new Uint8Array(readFileSync(resolve(CORPUS_V2, "align-docx-mixed-table.docx")))
const PPTX_AV = new Uint8Array(readFileSync(resolve(CORPUS_V2, "media-pptx-av-deck.pptx")))
const XLSM_MACRO = new Uint8Array(readFileSync(resolve(CORPUS_V2, "macro-xlsx-vba-and-pq.xlsm")))
const PDF_JS = new Uint8Array(readFileSync(resolve(CORPUS_V2, "script-pdf-acroform-js.pdf")))
const XLSX_WASM = new Uint8Array(
  readFileSync(resolve(import.meta.dirname, "../../packages/duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm")),
)
const ONE_PX_PNG = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
)

function makeTestBridge() {
  const runtime = createOfficeAgentRuntime({
    defaultMode: "immediate",
    loaders: {
      docx: (ctx) => createDocxAgentSession({ bytes: ctx.bytes, fileName: ctx.fileName }, { defaultMode: ctx.defaultMode }),
      xlsx: (ctx) =>
        createXlsxAgentSession(
          { bytes: ctx.bytes, fileName: ctx.fileName, wasmSource: XLSX_WASM },
          { defaultMode: ctx.defaultMode, wasmSource: XLSX_WASM },
        ),
      pptx: (ctx) => createPptxAgentSession({ bytes: ctx.bytes, fileName: ctx.fileName }, { defaultMode: ctx.defaultMode }),
    },
  })
  const bridge = createOfficeAgentBridge(runtime, { defaultBinaryEncoding: "bytes" })
  const mcp = createMcpHandler(bridge, { includeBuiltInTools: true })
  return { runtime, bridge, mcp }
}

test("CanonicalHandle round-trips all 7 grammars cleanly", () => {
  const handles = [
    "docx:n3",
    "docx:t0:r1:c2:p0",
    "xlsx:Model!B2:B5",
    "pptx:s0:el5",
    "pptx:s0:media:m1",
    "ofd:p0:obj3",
    "pdf:p0:annot2",
  ]
  for (const h of handles) {
    const parsed = parseCanonicalHandle(h)
    assert.ok(parsed, `failed to parse ${h}`)
    assert.equal(formatCanonicalHandle(parsed), h)
  }
})

test("DOCX query-mutate isomorphism (docx:n3 and docx:t0:r1:c2:p0) preserves untouched parts", async () => {
  const { runtime, bridge } = makeTestBridge()
  try {
    const { session } = await bridge.invoke("office/openSession", { bytes: DOCX_ALIGN, fileName: "align.docx" })
    const q1 = await bridge.invoke("office/query", { sessionId: session.sessionId, selector: "docx:n3" })
    assert.equal(q1.matches[0]?.handle, "docx:n3")
    assert.match(String(q1.matches[0]?.text), /POST_TABLE_ANCHOR_ALPHA/)

    await bridge.invoke("office/mutate", {
      sessionId: session.sessionId,
      verb: "set",
      target: "docx:n3",
      value: "POST_TABLE_ANCHOR_UPDATED_V2",
    })
    const q2 = await bridge.invoke("office/query", { sessionId: session.sessionId, selector: "docx:t0:r1:c2:p0" })
    assert.equal(q2.matches[0]?.handle, "docx:t0:r1:c2:p0")
    assert.match(String(q2.matches[0]?.text), /TARGET_CELL_V2_GUARD/)

    await bridge.invoke("office/mutate", {
      sessionId: session.sessionId,
      verb: "set",
      target: "docx:t0:r1:c2:p0",
      value: "TARGET_CELL_MUTATED_OK",
    })
    const out = await bridge.invoke("office/exportBytes", { sessionId: session.sessionId, encoding: "bytes" })
    const inZip = unzipSync(DOCX_ALIGN)
    const outZip = unzipSync(out.bytes)
    assert.equal(sha256Hex(outZip["docProps/custom.xml"]), sha256Hex(inZip["docProps/custom.xml"]))
    assert.equal(sha256Hex(outZip["word/styles.xml"]), sha256Hex(inZip["word/styles.xml"]))
    const docXml = Buffer.from(outZip["word/document.xml"]).toString("utf8")
    assert.ok(docXml.includes("POST_TABLE_ANCHOR_UPDATED_V2"))
    assert.ok(docXml.includes("TARGET_CELL_MUTATED_OK"))
    assert.ok(docXml.includes("Secondary note in cell r1c2"))
  } finally {
    await runtime.dispose()
  }
})

test("Multimodal dualCoordinates, SoM marks, region crop, MCP native blocks, and LLM adapters", async () => {
  const { runtime, bridge, mcp } = makeTestBridge()
  try {
    const { session } = await bridge.invoke("office/openSession", { bytes: PPTX_AV, fileName: "av.pptx" })
    const prev = await bridge.invoke("office/capturePreview", {
      sessionId: session.sessionId,
      pageIndex: 0,
      annotateMarks: true,
      includeDualCoordinates: true,
      region: { x: 0.05, y: 0.1, width: 0.55, height: 0.6 },
      maxDimension: 640,
    })
    assert.equal(prev.regionApplied, true)
    assert.ok(prev.marks.length > 0)
    assert.equal(prev.boxes[0]?.dualCoordinates?.nativeBox?.unit, "emu")

    const mcpImg = await mcp.handleRequest({
      jsonrpc: "2.0",
      id: 1,
      method: "tools/call",
      params: { name: "office_capturePreview", arguments: { sessionId: session.sessionId, pageIndex: 0 } },
    })
    assert.ok(mcpImg.result.content.some((b) => b.type === "image" && b.mimeType.startsWith("image/")))
    assert.ok(mcpImg.result.content.filter((b) => b.type === "text").every((b) => b.text.length <= 4096))

    const mcpAudio = await mcp.handleRequest({
      jsonrpc: "2.0",
      id: 2,
      method: "tools/call",
      params: { name: "office_readMedia", arguments: { sessionId: session.sessionId, part: "ppt/media/media2.wav" } },
    })
    assert.ok(mcpAudio.result.content.some((b) => b.type === "audio" && b.mimeType.startsWith("audio/")))

    const imgRes = await readMedia(PPTX_AV, "pptx", { part: "ppt/media/image1.png" })
    const oai = toOpenAIToolResult(imgRes)
    const ant = toAnthropicToolResult(imgRes)
    const gem = toGeminiToolResult(imgRes)
    assert.ok(oai.content.some((b) => b.type === "image_url"))
    assert.ok(ant.content.some((b) => b.type === "image" && b.source.type === "base64"))
    assert.ok(gem.parts.some((p) => "inlineData" in p))
  } finally {
    await runtime.dispose()
  }
})

test("Media lifecycle (list/inspect/extract/playback/replace/sample) and timeline update preserve untouched parts", async () => {
  const media = await listMedia(PPTX_AV, "pptx")
  assert.ok(media.some((m) => m.part === "ppt/media/media1.webm" && m.mimeType === "video/webm"))
  assert.ok(media.some((m) => m.part === "ppt/media/media2.wav" && m.mimeType === "audio/x-wav"))

  const ext = await extractMedia(PPTX_AV, "pptx", { part: "ppt/media/media1.webm", encoding: "bytes" })
  const inZip = unzipSync(PPTX_AV)
  assert.equal(sha256Hex(ext.bytes), sha256Hex(inZip["ppt/media/media1.webm"]))

  const played = await updateMediaPlayback(PPTX_AV, "pptx", {
    handle: "pptx:s0:el5",
    trimStartMs: 250,
    trimEndMs: 900,
    volume: 0.5,
    autoplay: true,
    loop: false,
  })
  const insp = await inspectMedia(played.bytes, "pptx", { handle: "pptx:s0:el5" })
  assert.equal(insp.playback?.trimStartMs, 250)
  assert.equal(insp.playback?.trimEndMs, 900)
  assert.equal(insp.playback?.volume, 0.5)
  const playedZip = unzipSync(played.bytes)
  assert.equal(sha256Hex(playedZip["ppt/media/media1.webm"]), sha256Hex(inZip["ppt/media/media1.webm"]))
  assert.equal(sha256Hex(playedZip["ppt/slides/slide3.xml"]), sha256Hex(inZip["ppt/slides/slide3.xml"]))

  const replaced = await replaceMedia(PPTX_AV, "pptx", { part: "ppt/media/image1.png", replacement: ONE_PX_PNG, mimeType: "image/png" })
  const replacedZip = unzipSync(replaced.bytes)
  assert.notEqual(sha256Hex(replacedZip["ppt/media/image1.png"]), sha256Hex(inZip["ppt/media/image1.png"]))
  assert.equal(sha256Hex(replacedZip["ppt/media/media1.webm"]), sha256Hex(inZip["ppt/media/media1.webm"]))

  const sampled = await sampleMedia(PPTX_AV, "pptx", { part: "ppt/media/media1.webm", includeCaptions: true })
  assert.ok(sampled.captions.some((c) => c.text.includes("Sample V2 caption line")))

  const tlBefore = await inspectTimeline(PPTX_AV, "pptx", 1)
  assert.ok(tlBefore.effects.length > 0)
  const tlAfter = await updateTimeline(PPTX_AV, "pptx", { slideIndex: 1, targetShapeId: "3", durationMs: 750 })
  assert.equal(tlAfter.effect.durationMs, 750)
  const tlZip = unzipSync(tlAfter.bytes)
  assert.equal(sha256Hex(tlZip["ppt/slides/slide1.xml"]), sha256Hex(inZip["ppt/slides/slide1.xml"]))
  assert.equal(sha256Hex(tlZip["ppt/slides/slide3.xml"]), sha256Hex(inZip["ppt/slides/slide3.xml"]))
})

test("4-class scripts: capabilities, VBA reader, safe strip (VBA & PDF JS), and zero-eval batch rollback", async () => {
  const caps = await inspectDocumentCapabilities(XLSM_MACRO, "xlsm")
  assert.ok(caps.preservationWarnings.includes("MACRO_PRESERVED_READONLY"))
  assert.ok(caps.scriptClasses.includes("A") && caps.scriptClasses.includes("C"))
  assert.ok(caps.mediaInventory.length >= 1)

  const inZip = unzipSync(XLSM_MACRO)
  const vbaSources = extractVbaSourcesFromProjectBin(inZip["xl/vbaProject.bin"])
  assert.ok(vbaSources.some((s) => s.source.includes('Attribute VB_Name = "Module1"')))
  assert.ok(vbaSources.every((s) => s.readOnly === true))

  const xlsmScripts = await listScripts(XLSM_MACRO, "xlsm")
  assert.ok(xlsmScripts.some((s) => s.scriptClass === "A"))
  assert.ok(xlsmScripts.some((s) => s.scriptClass === "C"))

  const readRes = await readScript(XLSM_MACRO, "xlsm", { part: "xl/vbaProject.bin" })
  assert.equal(readRes.readOnly, true)
  assert.ok(Array.isArray(readRes.sources) && readRes.sources.length >= 2)

  const strippedXlsm = await stripScripts(XLSM_MACRO, "xlsm", "vba")
  const outXlsmZip = unzipSync(strippedXlsm.bytes)
  assert.equal(outXlsmZip["xl/vbaProject.bin"], undefined)
  assert.ok(Buffer.from(outXlsmZip["[Content_Types].xml"]).toString("utf8").includes("spreadsheetml.sheet.main+xml"))
  assert.equal(sha256Hex(outXlsmZip["xl/worksheets/sheet2.xml"]), sha256Hex(inZip["xl/worksheets/sheet2.xml"]))

  const pdfScripts = await listScripts(PDF_JS, "pdf")
  assert.ok(pdfScripts.some((s) => s.summary.includes("audit-target-doc-js") || s.summary.includes("AFNumber_Keystroke")))
  const strippedPdf = await stripScripts(PDF_JS, "pdf", "pdf_js")
  const pdfText = Buffer.from(strippedPdf.bytes).toString("latin1")
  assert.ok(!pdfText.includes("audit-target-doc-js"))
  assert.ok(!pdfText.includes("AFNumber_Keystroke"))
  assert.ok(!pdfText.includes("/JavaScript"))

  let restored = false
  const rollback = await runBatchScript(
    {
      version: "2.0",
      budget: { maxSteps: 4, maxMs: 5000 },
      mode: "immediate",
      steps: [
        { id: "s1", op: "listScripts" },
        { id: "s2", op: "mutate", target: "nonexistent:handle:999", verb: "set", value: "fail" },
      ],
    },
    {
      snapshot: () => "snap-1",
      restore: (s) => {
        assert.equal(s, "snap-1")
        restored = true
      },
      executeStep: async (step) => {
        if (step.id === "s2") throw new Error("boom")
        return { ok: true }
      },
    },
  )
  assert.equal(rollback.ok, false)
  assert.equal(rollback.rolledBack, true)
  assert.equal(restored, true)

  await assert.rejects(
    () =>
      runBatchScript(
        {
          version: "2.0",
          budget: { maxSteps: 2, maxMs: 1000 },
          mode: "immediate",
          steps: [{ id: "bad", op: "eval", code: "1+1" }],
        },
        { snapshot: () => null, restore: () => {}, executeStep: async () => null },
      ),
    /ZERO_EVAL_VIOLATION/u,
  )
})

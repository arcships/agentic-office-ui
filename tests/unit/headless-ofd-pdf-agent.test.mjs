import assert from "node:assert/strict"
import { existsSync, readFileSync } from "node:fs"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath, pathToFileURL } from "node:url"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const corpusFilesDir = resolve(repoRoot, "tests/wps-ofd-corpus/files")
const ofdDistDir = resolve(repoRoot, "packages/ofd-core/dist")
const pdfDistDir = resolve(repoRoot, "packages/vue-pdf/dist")

const ofdCore = await import(pathToFileURL(resolve(ofdDistDir, "index.js")).href)
const ofdAgent = await import(pathToFileURL(resolve(ofdDistDir, "agent.js")).href)
const pdfHeadless = await import(pathToFileURL(resolve(pdfDistDir, "headless.js")).href)

function loadOfdFixture(name) {
  return new Uint8Array(readFileSync(resolve(corpusFilesDir, `${name}.ofd`)))
}

function collectModuleSpecifiers(code) {
  const specs = []
  const stripped = code
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .replace(/\/\/.*$/gm, "")
  for (const m of stripped.matchAll(/(?:\bfrom\s*|\bimport\s*\(\s*|\bimport\s+)["']([^"']+)["']/g)) {
    specs.push(m[1])
  }
  return specs
}

function inspectBuiltGraphRecursively(entryPath) {
  const visited = new Set()
  const externalImports = new Set()
  const wasmUrlFiles = []

  function visit(filePath) {
    const abs = resolve(filePath)
    if (visited.has(abs)) return
    visited.add(abs)
    const content = readFileSync(abs, "utf8")
    if (content.includes("./pdfium.wasm")) {
      wasmUrlFiles.push(abs)
    }
    for (const spec of collectModuleSpecifiers(content)) {
      if (spec.startsWith("./") || spec.startsWith("../")) {
        const nextPath = resolve(dirname(abs), spec)
        if (existsSync(nextPath)) {
          visit(nextPath)
        }
      } else {
        externalImports.add(spec)
      }
    }
  }

  visit(entryPath)
  return { visited: [...visited], externalImports: [...externalImports], wasmUrlFiles }
}

function isVueSpecifier(spec) {
  return (
    spec === "vue" ||
    spec.startsWith("vue/") ||
    spec.endsWith(".vue") ||
    spec.endsWith("/vue")
  )
}

test("OFD headless agent dist has zero vue or office-runtime leaks", () => {
  const jsGraph = inspectBuiltGraphRecursively(resolve(ofdDistDir, "agent.js"))
  assert.ok(jsGraph.visited.length >= 1)
  for (const spec of jsGraph.externalImports) {
    assert.equal(isVueSpecifier(spec), false, `unexpected vue import in ofd-core/dist/agent.js: ${spec}`)
    assert.equal(spec.includes("@arcships/office-runtime"), false, `unexpected office-runtime import: ${spec}`)
  }

  const dtsPath = resolve(ofdDistDir, "agent.d.ts")
  assert.equal(existsSync(dtsPath), true, "packages/ofd-core/dist/agent.d.ts must exist")
  const dtsGraph = inspectBuiltGraphRecursively(dtsPath)
  for (const spec of dtsGraph.externalImports) {
    assert.equal(isVueSpecifier(spec), false, `unexpected vue import in ofd-core/dist/agent.d.ts: ${spec}`)
    assert.equal(spec.includes("@arcships/office-runtime"), false, `unexpected office-runtime dts import: ${spec}`)
  }
})

test("OFD headless session supports create/open sources, review, concurrency conflict, undo/redo, toBytes, exportPdf, dispose", async () => {
  const bytes = loadOfdFixture("ofd-multipage-editable")
  const blob = new Blob([bytes], { type: "application/ofd" })

  // Async Blob source
  const session = await ofdAgent.openOfdAgentSession(blob, {
    documentId: "editable-test",
    defaultMode: "review",
    defaultAuthor: "AgentTest",
  })

  assert.equal(session.format, "ofd")
  assert.equal(session.isSigned, false)
  assert.equal(typeof session[Symbol.asyncDispose], "function")

  const tools = session.getAgentTools().map((t) => t.name)
  assert.ok(tools.includes("replace_ofd_text_object"), "unsigned OFD exposes replace_ofd_text_object")

  const initialRev = session.getDocumentRevision().revision
  const readRes = await session.applyAgentTransaction({
    calls: [{ tool: "read_ofd_page_text", args: { pageIndex: 0 } }],
  })
  assert.equal(readRes.results[0].ok, true)
  assert.equal(session.getDocumentRevision().revision, initialRev, "read-only tool must not bump revision")

  const textObjects = readRes.results[0].data.textObjects
  assert.ok(Array.isArray(textObjects) && textObjects.length > 0)
  const targetObj = textObjects[0]

  // Review mode proposals
  const reviewTx = await session.applyAgentTransaction({
    expectedRevision: initialRev,
    calls: [
      {
        tool: "add_ofd_comment",
        args: { pageIndex: 0, x: 10, y: 12, remark: "Keep this comment" },
      },
      {
        tool: "highlight_ofd_region",
        args: { pageIndex: 0, x: 20, y: 24, width: 35, height: 10, remark: "Reject me" },
      },
      {
        tool: "replace_ofd_text_object",
        args: { pageIndex: 0, objectId: targetObj.id, newText: "HEADLESS UPDATED TEXT" },
      },
    ],
  })
  assert.equal(reviewTx.mode, "review")
  assert.equal(reviewTx.applied, false)
  assert.equal(reviewTx.proposals.length, 3)

  const afterProposeRev = session.getDocumentRevision().revision
  assert.notEqual(afterProposeRev, initialRev)

  // Stale expectedRevision MUST return REVISION_CONFLICT without mutating
  const conflictTx = await session.applyAgentTransaction({
    expectedRevision: initialRev,
    calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 5, y: 5, remark: "Should not apply" } }],
  }, { mode: "immediate" })
  assert.equal(conflictTx.applied, false)
  assert.equal(conflictTx.errorCode, "REVISION_CONFLICT")
  assert.equal(conflictTx.results.length, 0)
  assert.equal(conflictTx.proposals.length, 0)

  // Reject highlight proposal, accept comment + text replacement proposals
  assert.equal(session.rejectProposal(reviewTx.proposals[1].id), true)
  assert.equal(session.acceptProposal(reviewTx.proposals[0].id), true)
  assert.equal(session.acceptProposal(reviewTx.proposals[2].id), true)
  assert.equal(session.getState().pendingProposals.length, 0)

  // Serialized queue: two concurrent transactions sharing expectedRevision -> only first applies
  const sharedRev = session.getDocumentRevision().revision
  const [txA, txB] = await Promise.all([
    session.applyAgentTransaction({
      expectedRevision: sharedRev,
      calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 30, y: 30, remark: "First concurrent" } }],
    }, { mode: "immediate" }),
    session.applyAgentTransaction({
      expectedRevision: sharedRev,
      calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 40, y: 40, remark: "Second concurrent" } }],
    }, { mode: "immediate" }),
  ])
  assert.equal(txA.applied, true)
  assert.equal(txB.applied, false)
  assert.equal(txB.errorCode, "REVISION_CONFLICT")

  // Undo & redo the first concurrent comment
  const countBeforeUndo = session.model.document.annotations.length
  assert.equal(session.undo(), true)
  assert.equal(session.model.document.annotations.length, countBeforeUndo - 1)
  assert.equal(session.redo(), true)
  assert.equal(session.model.document.annotations.length, countBeforeUndo)

  // Export to OFD bytes and re-parse
  const exportedOfd = await session.toBytes()
  assert.ok(exportedOfd instanceof Uint8Array && exportedOfd.byteLength > 0)
  const reparsed = ofdCore.parseOfdBytes(exportedOfd)
  assert.ok(reparsed.annotations.some((a) => a.remark === "Keep this comment"))
  assert.ok(!reparsed.annotations.some((a) => a.remark === "Reject me"))
  assert.ok(reparsed.pages[0].texts.some((t) => t.includes("HEADLESS UPDATED TEXT")))

  // Export to PDF bytes
  const exportedPdf = session.exportOfdAsPdf()
  assert.ok(exportedPdf instanceof Uint8Array && exportedPdf.byteLength > 0)
  assert.equal(Buffer.from(exportedPdf.subarray(0, 5)).toString("ascii"), "%PDF-")

  // Dispose via Symbol.asyncDispose and verify disposed guards
  await session[Symbol.asyncDispose]()
  const disposedTx = await session.applyAgentTransaction({
    calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 1, y: 1, remark: "After dispose" } }],
  }, { mode: "immediate" })
  assert.equal(disposedTx.applied, false)
  assert.equal(disposedTx.errorCode, "SESSION_DISPOSED")
  assert.equal(session.undo(), false)
  assert.equal(session.redo(), false)
  assert.equal(session.acceptProposal("missing"), false)
  assert.equal(session.rejectProposal("missing"), false)
  assert.equal(session.acceptAllProposals(), 0)
  assert.equal(session.rejectAllProposals(), 0)
  await assert.rejects(() => session.toBytes(), (err) => err?.code === "SESSION_DISPOSED")
  assert.throws(() => session.exportOfdAsPdf(), (err) => err?.code === "SESSION_DISPOSED")

  // Synchronous createOfdAgentSession backwards compatibility with ArrayBuffer & { bytes, fileName }
  const abSession = ofdAgent.createOfdAgentSession(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength))
  assert.equal(abSession.format, "ofd")
  abSession.dispose()

  const objSession = ofdAgent.createOfdAgentSession({ bytes, fileName: "invoice-copy.ofd" })
  assert.equal(objSession.getDocumentRevision().documentId, "invoice-copy")
  objSession.dispose()
})

test("OFD sealed document preserves GB/T 38540 immutable parts via default incremental save", async () => {
  const sealedBytes = loadOfdFixture("ofd-gov-redheader-sealed")
  const originalDoc = ofdCore.parseOfdBytes(sealedBytes)
  const expectedHashes = { ...originalDoc.immutablePartSha256 }
  assert.ok(Object.keys(expectedHashes).length > 0, "sealed fixture must expose immutable SHA-256 digests")

  const session = ofdAgent.createOfdAgentSession(sealedBytes, { defaultMode: "review" })
  assert.equal(session.isSigned, true)
  const tools = session.getAgentTools().map((t) => t.name)
  assert.equal(tools.includes("replace_ofd_text_object"), false, "sealed OFD must hide replace_ofd_text_object")

  const denied = await session.applyAgentTransaction({
    calls: [{ tool: "replace_ofd_text_object", args: { pageIndex: 0, objectId: "1", newText: "tamper" } }],
  })
  assert.equal(denied.results[0].ok, false)
  assert.equal(denied.results[0].errorCode, "POLICY_DENIED")

  const commentTx = await session.applyAgentTransaction({
    calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 15, y: 15, remark: "Sealed review note" } }],
  })
  assert.equal(session.acceptProposal(commentTx.proposals[0].id), true)

  const savedBytes = await session.toBytes()
  const reopened = ofdCore.parseOfdBytes(savedBytes)
  assert.ok(reopened.annotations.some((a) => a.remark === "Sealed review note"))
  for (const [part, hash] of Object.entries(expectedHashes)) {
    assert.equal(
      reopened.immutablePartSha256[part],
      hash,
      `immutable signed part ${part} must stay byte-identical after incremental save`,
    )
  }
  session.dispose()
})

test("PDF headless dist graph has zero vue or office-runtime leaks and ships root pdfium.wasm", () => {
  const headlessJs = resolve(pdfDistDir, "headless.js")
  const headlessDts = resolve(pdfDistDir, "headless.d.ts")
  const wasmPath = resolve(pdfDistDir, "pdfium.wasm")

  assert.equal(existsSync(headlessJs), true, "dist/headless.js must exist")
  assert.equal(existsSync(headlessDts), true, "dist/headless.d.ts must exist")
  assert.equal(existsSync(wasmPath), true, "dist/pdfium.wasm must exist")
  assert.ok(readFileSync(wasmPath).byteLength > 1000, "dist/pdfium.wasm must be non-empty")

  const jsGraph = inspectBuiltGraphRecursively(headlessJs)
  for (const spec of jsGraph.externalImports) {
    assert.equal(isVueSpecifier(spec), false, `unexpected vue import in pdf headless graph: ${spec}`)
    assert.equal(spec.includes("@arcships/office-runtime"), false, `unexpected office-runtime import in pdf headless graph: ${spec}`)
  }
  assert.ok(jsGraph.wasmUrlFiles.length > 0, "pdf headless graph must reference ./pdfium.wasm")
  for (const wasmReferrer of jsGraph.wasmUrlFiles) {
    assert.equal(
      dirname(wasmReferrer),
      pdfDistDir,
      `./pdfium.wasm referrer must reside in dist/ root (found ${wasmReferrer})`,
    )
  }

  const dtsGraph = inspectBuiltGraphRecursively(headlessDts)
  for (const spec of dtsGraph.externalImports) {
    assert.equal(isVueSpecifier(spec), false, `unexpected vue import in pdf headless.d.ts graph: ${spec}`)
    assert.equal(spec.includes("@arcships/office-runtime"), false, `unexpected office-runtime dts import in pdf headless.d.ts graph: ${spec}`)
  }

  // Verify expected public exports on the dynamically imported module
  assert.equal(typeof pdfHeadless.createHeadlessPdfAgentSession, "function")
  assert.equal(typeof pdfHeadless.createPdfAgentSession, "function")
  assert.equal(typeof pdfHeadless.createPdfRenderRuntime, "function")
  assert.equal(typeof pdfHeadless.validatePdfAgentToolCall, "function")
  assert.equal(typeof pdfHeadless.disposeSharedPdfiumEngines, "function")
  assert.ok(Array.isArray(pdfHeadless.PDF_AGENT_TOOLS))
  assert.equal(pdfHeadless.bundledPdfiumWasmUrl, pathToFileURL(wasmPath).href)
})

test("PDF createPdfAgentSession mock-runtime covers review accept/reject, revision conflict, queue, undo/redo, toBytes, dispose", async () => {
  const annotations = new Map()
  let nextAnnotId = 1
  const fakeBytes = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x34])
  const doc = {
    id: "mock-headless-pdf",
    pageCount: 1,
    pages: [{ index: 0, width: 612, height: 792, rotation: 0 }],
  }
  const runtime = {
    runtimeId: "mock-runtime",
    async openDocument() { return doc },
    async renderPage() { throw new Error("not used") },
    async renderThumbnail() { throw new Error("not used") },
    async search() { return [] },
    async getPageTextGeometry() { return { glyphs: [] } },
    async getTextSlices() { return [] },
    async closeDocument() {},
    async dispose() {},
    async getPageTextLayer(_d, pageIndex) {
      return {
        pageIndex,
        width: 612,
        height: 792,
        glyphs: [{ charIndex: 0, text: "Hello", rect: { x: 10, y: 10, width: 20, height: 10 }, unmapped: false }],
      }
    },
    async getPageAnnotations() {
      return [...annotations.values()]
    },
    async createAnnotation(_d, pageIndex, input, opts) {
      const id = input.id ?? `annot-${nextAnnotId++}`
      const annot = {
        id,
        pageIndex,
        kind: "annotation",
        subtype: input.kind,
        rect: input.rect,
        contents: input.contents,
        author: opts?.author,
      }
      annotations.set(id, annot)
      return annot
    },
    async removeAnnotation(_d, _pageIndex, annotationId) {
      return annotations.delete(annotationId)
    },
    async getRawAnnotation(_d, _pageIndex, annotationId) {
      const a = annotations.get(annotationId)
      return a ? { id: a.id, pageIndex: a.pageIndex, contents: a.contents, subtype: a.subtype, rect: a.rect } : undefined
    },
    async restoreRawAnnotation(_d, pageIndex, raw) {
      const annot = {
        id: raw.id,
        pageIndex,
        kind: "annotation",
        subtype: raw.subtype,
        rect: raw.rect,
        contents: raw.contents,
      }
      annotations.set(raw.id, annot)
      return annot
    },
    async saveDocument() {
      return { bytes: fakeBytes, strategy: "incremental-append", byteLength: fakeBytes.byteLength, signed: false }
    },
  }

  const session = pdfHeadless.createPdfAgentSession(
    {
      getRuntime: () => runtime,
      getDocument: () => doc,
      fileName: () => "mock.pdf",
    },
    { defaultMode: "review", defaultAuthor: "PdfBot" },
  )

  assert.equal(typeof session[Symbol.asyncDispose], "function")
  const initialRev = session.getDocumentRevision().revision

  // Read-only tool does not bump revision
  const readTx = await session.applyAgentTransaction({
    calls: [{ tool: "read_page_text", args: { pageIndex: 0 } }],
  })
  assert.equal(readTx.results[0].ok, true)
  assert.equal(session.getDocumentRevision().revision, initialRev)

  // Review transaction: add comment + highlight
  const reviewTx = await session.applyAgentTransaction({
    expectedRevision: initialRev,
    calls: [
      { tool: "add_review_comment", args: { pageIndex: 0, x: 50, y: 60, contents: "Keep me" } },
      { tool: "highlight_text_range", args: { pageIndex: 0, rects: [{ x: 10, y: 10, width: 100, height: 12 }] } },
    ],
  })
  assert.equal(reviewTx.applied, true)
  assert.equal(reviewTx.proposals.length, 2)
  assert.equal(annotations.size, 2)

  const afterReviewRev = session.getDocumentRevision().revision
  assert.notEqual(afterReviewRev, initialRev)

  // Stale expectedRevision MUST return REVISION_CONFLICT without mutating
  const conflictTx = await session.applyAgentTransaction({
    expectedRevision: initialRev,
    calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 1, y: 1, contents: "Must not create" } }],
  })
  assert.equal(conflictTx.applied, false)
  assert.equal(conflictTx.errorCode, "REVISION_CONFLICT")
  assert.equal(annotations.size, 2)

  // Reject highlight, accept comment
  assert.equal(session.rejectProposal(reviewTx.proposals[1].id), true)
  await session.waitForIdle()
  assert.equal(annotations.size, 1)
  assert.equal(session.acceptProposal(reviewTx.proposals[0].id), true)
  await session.waitForIdle()
  assert.equal(session.getState().pendingProposals.length, 0)
  assert.equal(annotations.size, 1)

  // Serialized queue: two concurrent transactions sharing expectedRevision -> only first applies
  const sharedRev = session.getDocumentRevision().revision
  const [tx1, tx2] = await Promise.all([
    session.applyAgentTransaction({
      expectedRevision: sharedRev,
      calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 20, y: 20, contents: "First" } }],
    }, { mode: "immediate" }),
    session.applyAgentTransaction({
      expectedRevision: sharedRev,
      calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 30, y: 30, contents: "Second" } }],
    }, { mode: "immediate" }),
  ])
  assert.equal(tx1.applied, true)
  assert.equal(tx2.applied, false)
  assert.equal(tx2.errorCode, "REVISION_CONFLICT")
  assert.equal(annotations.size, 2)

  // Undo & redo
  assert.equal(session.undo(), true)
  await session.waitForIdle()
  assert.equal(annotations.size, 1)
  assert.equal(session.redo(), true)
  await session.waitForIdle()
  assert.equal(annotations.size, 2)

  // toBytes
  const exported = await session.toBytes()
  assert.deepEqual(exported, fakeBytes)

  // Dispose via Symbol.asyncDispose and verify guards
  await session[Symbol.asyncDispose]()
  const disposedTx = await session.applyAgentTransaction({
    calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 1, y: 1, contents: "After dispose" } }],
  })
  assert.equal(disposedTx.applied, false)
  assert.equal(disposedTx.errorCode, "SESSION_DISPOSED")
  assert.equal(session.undo(), false)
  assert.equal(session.redo(), false)
  assert.equal(session.acceptProposal("missing"), false)
  assert.equal(session.rejectProposal("missing"), false)
  assert.equal(session.acceptAllProposals(), 0)
  assert.equal(session.rejectAllProposals(), 0)
  await assert.rejects(() => session.toBytes(), (err) => err?.code === "SESSION_DISPOSED")
})

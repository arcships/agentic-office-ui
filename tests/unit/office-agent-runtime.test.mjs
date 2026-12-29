import assert from "node:assert/strict"
import { existsSync, readdirSync, readFileSync } from "node:fs"
import { createRequire, register } from "node:module"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath, pathToFileURL } from "node:url"

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..")
const runtimeReq = createRequire(resolve(rootDir, "packages/office-runtime/package.json"))
const { strToU8, zipSync } = runtimeReq("fflate")

const interactionEntryUrl = pathToFileURL(resolve(rootDir, "packages/office-interaction/dist/index.js")).href
const officeAgentDistUrl = pathToFileURL(resolve(rootDir, "packages/office-agent/dist/index.js")).href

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
  OfficeAgentError,
  createOfficeAgentRuntime,
  extractIWorkPreviewPdf,
  openOfficeSession,
} = await import(officeAgentDistUrl)

function makeMockSession(format, opts = {}) {
  let revision = opts.initialRevision ?? 1
  let isDirty = false
  let disposed = false
  let disposeCount = 0
  const proposals = []
  const history = []
  const redoStack = []
  const trace = []
  const listeners = new Set()

  const tools = opts.tools ?? [
    {
      name: `read_${format}`,
      format,
      description: `Read ${format} content`,
      readOnly: true,
      parameters: { type: "object", properties: {}, additionalProperties: false },
    },
    {
      name: `edit_${format}`,
      format,
      description: `Edit ${format} content`,
      parameters: {
        type: "object",
        properties: { text: { type: "string" }, delayMs: { type: "number" } },
        additionalProperties: false,
      },
    },
  ]

  function emit() {
    const snap = getState()
    for (const listener of [...listeners]) listener(snap)
  }

  function getState() {
    return {
      format,
      ...(opts.sourceFormat ? { sourceFormat: opts.sourceFormat } : {}),
      ...(opts.defaultExportFormat ? { defaultExportFormat: opts.defaultExportFormat } : {}),
      ...(opts.isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy: opts.isConvertedFromLegacy } : {}),
      isDirty,
      canUndo: history.length > 0,
      canRedo: redoStack.length > 0,
      pendingProposals: proposals.filter((p) => p.status === "pending"),
    }
  }

  const session = {
    format,
    ...(opts.sourceFormat ? { sourceFormat: opts.sourceFormat } : {}),
    ...(opts.defaultExportFormat ? { defaultExportFormat: opts.defaultExportFormat } : {}),
    ...(opts.isConvertedFromLegacy !== undefined ? { isConvertedFromLegacy: opts.isConvertedFromLegacy } : {}),
    getState,
    subscribe(listener) {
      listeners.add(listener)
      return () => listeners.delete(listener)
    },
    getAgentTools() {
      return tools
    },
    getDocumentRevision() {
      return {
        format,
        documentId: opts.documentId ?? `doc_${format}`,
        revision: `rev-${revision}`,
      }
    },
    async applyAgentTransaction(txn, txOptions = {}) {
      const mode = txOptions.mode ?? "review"
      const batchId = txn.id ?? `batch-${revision}`
      trace.push(`start:${batchId}`)
      const delayMs = Number(txn.calls[0]?.args?.delayMs ?? 0)
      if (delayMs > 0) {
        await new Promise((r) => setTimeout(r, delayMs))
      }
      revision += 1
      isDirty = true
      history.push(batchId)
      redoStack.length = 0
      const createdProposals = []
      const results = txn.calls.map((call, idx) => {
        if (mode === "review" && !tools.find((t) => t.name === call.tool)?.readOnly) {
          const prop = {
            id: `prop-${batchId}-${idx}`,
            batchId,
            format,
            status: "pending",
            summary: `${call.tool}`,
            author: txOptions.author ?? "agent",
            createdAt: new Date().toISOString(),
          }
          proposals.push(prop)
          createdProposals.push(prop)
          return { tool: call.tool, ok: true, data: { mode, args: call.args }, proposalId: prop.id }
        }
        return { tool: call.tool, ok: true, data: { mode, args: call.args } }
      })
      trace.push(`end:${batchId}`)
      emit()
      return {
        batchId,
        applied: true,
        mode,
        results,
        proposals: createdProposals,
        documentRevision: session.getDocumentRevision(),
      }
    },
    acceptProposal(id) {
      const prop = proposals.find((p) => p.id === id && p.status === "pending")
      if (!prop) return false
      prop.status = "accepted"
      revision += 1
      emit()
      return true
    },
    rejectProposal(id) {
      const prop = proposals.find((p) => p.id === id && p.status === "pending")
      if (!prop) return false
      prop.status = "rejected"
      revision += 1
      emit()
      return true
    },
    acceptAllProposals(batchId) {
      let count = 0
      for (const prop of proposals) {
        if (prop.status !== "pending") continue
        if (batchId !== undefined && prop.batchId !== batchId) continue
        prop.status = "accepted"
        count += 1
      }
      if (count > 0) {
        revision += 1
        emit()
      }
      return count
    },
    rejectAllProposals(batchId) {
      let count = 0
      for (const prop of proposals) {
        if (prop.status !== "pending") continue
        if (batchId !== undefined && prop.batchId !== batchId) continue
        prop.status = "rejected"
        count += 1
      }
      if (count > 0) {
        revision += 1
        emit()
      }
      return count
    },
    undo() {
      const last = history.pop()
      if (!last) return false
      redoStack.push(last)
      revision += 1
      emit()
      return true
    },
    redo() {
      const next = redoStack.pop()
      if (!next) return false
      history.push(next)
      revision += 1
      emit()
      return true
    },
    async toBytes() {
      return new Uint8Array([0x50, 0x4b, 0x03, 0x04, revision & 0xff])
    },
    async saveToLocal(saveOptions = {}) {
      const bytes = await session.toBytes()
      return {
        method: "headless-noop",
        byteLength: bytes.byteLength,
        fileName: saveOptions.fileName ?? `doc.${format}`,
      }
    },
    ...(format === "ofd"
      ? {
          exportOfdAsPdf() {
            return strToU8("%PDF-1.7\n%OFD-EXPORT\n%%EOF\n")
          },
        }
      : {}),
    dispose() {
      disposed = true
      disposeCount += 1
    },
    _meta: {
      trace,
      get disposed() {
        return disposed
      },
      get disposeCount() {
        return disposeCount
      },
    },
  }
  return session
}

function makeMockLoaders(recorder = []) {
  const loader = (format) => (ctx) => {
    recorder.push({
      format,
      sourceFormat: ctx.sourceFormat,
      isConvertedFromLegacy: ctx.isConvertedFromLegacy,
      byteLength: ctx.bytes.byteLength,
      bytes: ctx.bytes,
    })
    return makeMockSession(format, {
      documentId: ctx.documentId,
      sourceFormat: ctx.sourceFormat,
      defaultExportFormat: ctx.defaultExportFormat,
      isConvertedFromLegacy: ctx.isConvertedFromLegacy,
    })
  }
  return {
    docx: loader("docx"),
    xlsx: loader("xlsx"),
    pptx: loader("pptx"),
    ofd: loader("ofd"),
    pdf: loader("pdf"),
  }
}

function makeOoxmlZip(contentType) {
  return zipSync({
    "[Content_Types].xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/main.xml" ContentType="${contentType}"/></Types>`,
    ),
  })
}

function makeOfdZip() {
  return zipSync({
    "OFD.xml": strToU8('<ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" DocType="OFD"/>'),
  })
}

function makeIworkZip(pdfText = "%PDF-1.4\n%iwork-preview\n%%EOF\n", level = 6) {
  return zipSync(
    {
      "Index/Document.iwa": new Uint8Array([1, 2, 3, 4]),
      "QuickLook/Preview.pdf": [strToU8(pdfText), { level }],
    },
    { level },
  )
}

test("package boundary: zero @arcships/office-runtime and zero vue in manifest and dist", () => {
  const pkgPath = resolve(rootDir, "packages/office-agent/package.json")
  const pkgText = readFileSync(pkgPath, "utf8")
  const pkg = JSON.parse(pkgText)

  assert.equal(pkg.name, "@arcships/office-agent")
  assert.equal(pkg.version, "1.0.0-rc.1")
  assert.equal(pkg.publishConfig?.access, "public")
  assert.deepEqual(Object.keys(pkg.dependencies), ["@arcships/office-interaction"])
  assert.equal(pkgText.includes("@arcships/office-runtime"), false)
  assert.equal(pkgText.includes('"vue"'), false)
  for (const peer of [
    "@arcships/docx-core",
    "@arcships/xlsx-core",
    "@arcships/pptx-core",
    "@arcships/ofd-core",
    "@arcships/vue-pdf",
  ]) {
    assert.equal(pkg.peerDependencies[peer], "^1.0.0-rc.1")
    assert.equal(pkg.peerDependenciesMeta[peer]?.optional, true)
  }

  const distDir = resolve(rootDir, "packages/office-agent/dist")
  assert.equal(existsSync(distDir), true)
  const files = readdirSync(distDir).filter((name) => /\.(js|d\.ts)$/.test(name))
  assert.ok(files.length >= 3)
  for (const file of files) {
    const content = readFileSync(resolve(distDir, file), "utf8")
    assert.equal(content.includes("@arcships/office-runtime"), false, `${file} leaked @arcships/office-runtime`)
    assert.equal(/from\s+["']vue["']/.test(content), false, `${file} imported vue`)
    assert.equal(/from\s+["']fflate["']/.test(content), false, `${file} left external fflate import`)
  }
})

test("open routes DOCX, XLSX, PPTX, OFD, PDF, and Apple iWork via magic-byte sniffing", async () => {
  const calls = []
  const runtime = createOfficeAgentRuntime({ loaders: makeMockLoaders(calls) })

  const docxBytes = makeOoxmlZip("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")
  const xlsxBytes = makeOoxmlZip("application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
  const pptxBytes = makeOoxmlZip("application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml")
  const ofdBytes = makeOfdZip()
  const pdfBytes = strToU8("%PDF-1.7\n%hello\n%%EOF\n")
  const pagesBytes = makeIworkZip("%PDF-1.5\n%pages-preview\n%%EOF\n", 6)
  const numbersBytes = makeIworkZip("%PDF-1.5\n%numbers-preview\n%%EOF\n", 0)
  const keyBytes = makeIworkZip("%PDF-1.5\n%key-preview\n%%EOF\n", 6)

  const sDocx = await runtime.open(docxBytes, { fileName: "fake.bin" })
  const sXlsx = await runtime.open(xlsxBytes, { fileName: "fake.bin" })
  const sPptx = await runtime.open(pptxBytes, { fileName: "fake.bin" })
  const sOfd = await runtime.open(ofdBytes, { fileName: "invoice.bin" })
  const sPdf = await runtime.open(pdfBytes, { fileName: "spec.bin" })
  const sPages = await runtime.open(pagesBytes, { fileName: "memo.pages" })
  const sNumbers = await runtime.open(numbersBytes, { fileName: "sheet.numbers" })
  const sKey = await runtime.open(keyBytes, { fileName: "deck.key" })

  assert.equal(sDocx.format, "docx")
  assert.equal(sXlsx.format, "xlsx")
  assert.equal(sPptx.format, "pptx")
  assert.equal(sOfd.format, "ofd")
  assert.equal(sPdf.format, "pdf")

  assert.equal(sPages.format, "pdf")
  assert.equal(sPages.sourceFormat, "pages")
  assert.equal(sPages.defaultExportFormat, "pdf")
  assert.equal(sPages.isConvertedFromLegacy, true)

  assert.equal(sNumbers.format, "pdf")
  assert.equal(sNumbers.sourceFormat, "numbers")
  assert.equal(sNumbers.isConvertedFromLegacy, true)

  assert.equal(sKey.format, "pdf")
  assert.equal(sKey.sourceFormat, "key")
  assert.equal(sKey.isConvertedFromLegacy, true)

  // Verify extracted PDF header was handed to the PDF loader.
  const pagesCall = calls[5]
  assert.equal(pagesCall.format, "pdf")
  assert.equal(new TextDecoder().decode(pagesCall.bytes.subarray(0, 8)), "%PDF-1.5")

  // Verify direct extractIWorkPreviewPdf helper works on stored + deflated ZIPs.
  const direct = await extractIWorkPreviewPdf(numbersBytes, { fileName: "sheet.numbers" })
  assert.equal(direct.sourceFormat, "numbers")
  assert.ok(direct.byteLength > 10)

  // Verify OFD exportOfdAsPdf works while non-OFD throws FORMAT_UNSUPPORTED.
  const exportedPdf = await sOfd.exportOfdAsPdf()
  assert.equal(new TextDecoder().decode(exportedPdf.subarray(0, 5)), "%PDF-")
  await assert.rejects(
    () => sDocx.exportOfdAsPdf(),
    (error) => error instanceof OfficeAgentError && error.code === "FORMAT_UNSUPPORTED",
  )

  // Unrecognized bytes throw FORMAT_UNSUPPORTED.
  await assert.rejects(
    () => runtime.open(new Uint8Array([0xde, 0xad, 0xbe, 0xef])),
    (error) => error instanceof OfficeAgentError && error.code === "FORMAT_UNSUPPORTED",
  )

  await runtime.dispose()
})

test("open supports Blob and openOfficeSession convenience wrapper disposes cleanly", async () => {
  const innerSessions = []
  const loaders = makeMockLoaders()
  const baseDocx = loaders.docx
  loaders.docx = async (ctx) => {
    const sess = await baseDocx(ctx)
    innerSessions.push(sess)
    return sess
  }

  const docxBlob = new Blob(
    [makeOoxmlZip("application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml")],
    { type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" },
  )
  const session = await openOfficeSession(docxBlob, { fileName: "blob.docx", loaders })
  assert.equal(session.format, "docx")
  assert.equal(session.fileName, "blob.docx")
  await session.dispose()
  assert.equal(innerSessions[0]._meta.disposed, true)
  assert.equal(session.disposed, true)
})

test("attach/detach never disposes inner UI session while close/dispose disposes owned sessions", async () => {
  const events = []
  const runtime = createOfficeAgentRuntime({
    maxSessions: 2,
    loaders: makeMockLoaders(),
    onEvent: (event) => events.push(event.type),
  })

  const uiSession = makeMockSession("docx", { documentId: "ui-doc" })
  const attached = runtime.attach(uiSession, { sessionId: "ui-1", fileName: "active.docx" })
  assert.equal(attached.attached, true)

  const owned = await runtime.open(strToU8("%PDF-1.7\n%%EOF\n"), {
    sessionId: "bg-1",
    fileName: "bg.pdf",
  })
  assert.equal(owned.attached, false)

  // maxSessions limit enforced.
  await assert.rejects(
    () => runtime.open(strToU8("%PDF-1.7\n%%EOF\n"), { sessionId: "bg-2" }),
    (error) => error instanceof OfficeAgentError && error.code === "POLICY_DENIED",
  )

  // detach on owned session returns false.
  assert.equal(runtime.detach("bg-1"), false)
  // detach on attached session removes it without disposing inner UI session.
  assert.equal(runtime.detach("ui-1"), true)
  assert.equal(uiSession._meta.disposed, false)
  assert.equal(runtime.getSession("ui-1"), undefined)

  // Re-attach and verify runtime.dispose() leaves UI session alive while disposing owned session.
  const ownedInner = owned.getInnerSession()
  runtime.attach(uiSession, { sessionId: "ui-2" })
  await runtime.dispose()
  assert.equal(uiSession._meta.disposed, false)
  assert.equal(ownedInner._meta.disposed, true)

  assert.ok(events.includes("session:attached"))
  assert.ok(events.includes("session:opened"))
  assert.ok(events.includes("session:detached"))
  assert.ok(events.includes("session:closed"))
})

test("per-session serialized queue runs concurrent transactions strictly FIFO", async () => {
  const runtime = createOfficeAgentRuntime()
  const inner = makeMockSession("docx")
  const session = runtime.attach(inner, { sessionId: "queue-1" })

  const p1 = session.applyAgentTransaction({ id: "t1", calls: [{ tool: "edit_docx", args: { delayMs: 40 } }] })
  const p2 = session.applyAgentTransaction({ id: "t2", calls: [{ tool: "edit_docx", args: { delayMs: 5 } }] })
  const p3 = session.applyAgentTransaction({ id: "t3", calls: [{ tool: "edit_docx", args: { delayMs: 1 } }] })

  const [r1, r2, r3] = await Promise.all([p1, p2, p3])
  assert.deepEqual([r1.batchId, r2.batchId, r3.batchId], ["t1", "t2", "t3"])
  assert.deepEqual(inner._meta.trace, [
    "start:t1",
    "end:t1",
    "start:t2",
    "end:t2",
    "start:t3",
    "end:t3",
  ])

  await runtime.dispose()
})

test("expectedRevision mismatch returns REVISION_CONFLICT without mutating", async () => {
  const runtime = createOfficeAgentRuntime()
  const inner = makeMockSession("xlsx", { initialRevision: 3 })
  const session = runtime.attach(inner, { sessionId: "rev-1" })

  const conflict = await session.applyAgentTransaction({
    calls: [{ tool: "edit_xlsx", args: { text: "bad" } }],
    expectedRevision: "rev-2",
  })
  assert.equal(conflict.applied, false)
  assert.equal(conflict.errorCode, "REVISION_CONFLICT")
  assert.equal(conflict.documentRevision?.revision, "rev-3")
  assert.equal(inner._meta.trace.length, 0)

  const ok = await session.applyAgentTransaction({
    calls: [{ tool: "edit_xlsx", args: { text: "good" } }],
    expectedRevision: "rev-3",
  })
  assert.equal(ok.applied, true)
  assert.equal(ok.documentRevision?.revision, "rev-4")

  await runtime.dispose()
})

test("policy enforces readOnly, allowedTools, deniedTools, forceMode, and onBeforeMutate", async () => {
  const events = []
  const runtime = createOfficeAgentRuntime({
    policy: {
      readOnly: true,
    },
    onEvent: (event) => events.push(event),
  })
  const inner = makeMockSession("docx")
  const session = runtime.attach(inner, { sessionId: "pol-1" })

  // Read-only tool allowed in readOnly mode.
  const readRes = await session.callTool("read_docx", {})
  assert.equal(readRes.applied, true)

  // Mutating tool denied in readOnly mode.
  const editRes = await session.callTool("edit_docx", { text: "nope" })
  assert.equal(editRes.applied, false)
  assert.equal(editRes.errorCode, "POLICY_DENIED")
  assert.throws(() => session.undo(), (err) => err instanceof OfficeAgentError && err.code === "POLICY_DENIED")

  // allowedTools & deniedTools.
  runtime.setPolicy({ allowedTools: ["edit_docx"], deniedTools: [] })
  const deniedByAllow = await session.callTool("read_docx", {})
  assert.equal(deniedByAllow.applied, false)
  assert.equal(deniedByAllow.errorCode, "POLICY_DENIED")

  runtime.setPolicy({ deniedTools: ["edit_docx"] })
  const deniedByDeny = await session.callTool("edit_docx", {})
  assert.equal(deniedByDeny.applied, false)
  assert.equal(deniedByDeny.errorCode, "POLICY_DENIED")

  // forceMode overrides caller's immediate mode -> review!
  runtime.setPolicy({ forceMode: "review" })
  const forced = await session.callTool("edit_docx", { text: "hi" }, { mode: "immediate" })
  assert.equal(forced.applied, true)
  assert.equal(forced.mode, "review")
  assert.equal(forced.proposals.length, 1)

  // Proposal + history events.
  assert.equal(session.acceptProposal(forced.proposals[0].id), true)
  assert.equal(session.undo(), true)
  assert.equal(session.redo(), true)

  // onBeforeMutate hook returning false blocks mutation.
  runtime.setPolicy({
    onBeforeMutate: async (ctx) => ctx.call?.args?.text !== "forbidden",
  })
  const blockedByHook = await session.callTool("edit_docx", { text: "forbidden" })
  assert.equal(blockedByHook.applied, false)
  assert.equal(blockedByHook.errorCode, "POLICY_DENIED")
  const allowedByHook = await session.callTool("edit_docx", { text: "ok" })
  assert.equal(allowedByHook.applied, true)

  const eventTypes = new Set(events.map((e) => e.type))
  assert.ok(eventTypes.has("transaction:applied"))
  assert.ok(eventTypes.has("proposal:changed"))
  assert.ok(eventTypes.has("history:changed"))

  // Dispose guard returns SESSION_DISPOSED.
  await session.dispose()
  const afterDispose = await session.callTool("edit_docx", { text: "late" })
  assert.equal(afterDispose.applied, false)
  assert.equal(afterDispose.errorCode, "SESSION_DISPOSED")
})

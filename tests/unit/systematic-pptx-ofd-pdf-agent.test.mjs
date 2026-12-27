import assert from "node:assert/strict"
import { createHash } from "node:crypto"
import { existsSync, readFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath, pathToFileURL } from "node:url"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")

const pptxDistDir = resolve(repoRoot, "packages/pptx-core/dist")
const ofdDistDir = resolve(repoRoot, "packages/ofd-core/dist")
const pdfDistDir = resolve(repoRoot, "packages/vue-pdf/dist")

const pptxEditor = await import(pathToFileURL(resolve(pptxDistDir, "editor.js")).href)
const ofdCore = await import(pathToFileURL(resolve(ofdDistDir, "index.js")).href)
const ofdAgent = await import(pathToFileURL(resolve(ofdDistDir, "agent.js")).href)
const pdfHeadless = await import(pathToFileURL(resolve(pdfDistDir, "headless.js")).href)

const requireFromPptx = createRequire(resolve(repoRoot, "packages/pptx-core/package.json"))
const { strFromU8, strToU8, unzipSync, zipSync } = await import(
  pathToFileURL(requireFromPptx.resolve("fflate")).href
)

function sha256(bytes) {
  return createHash("sha256").update(bytes).digest("hex")
}

function loadBenchmarkFixture(rel) {
  return new Uint8Array(readFileSync(resolve(repoRoot, "tests/editing-benchmark-corpus/files", rel)))
}

function loadCorpusFixture(name) {
  return new Uint8Array(readFileSync(resolve(repoRoot, "tests/wps-ofd-corpus/files", name)))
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

function inspectBuiltGraph(entryPath) {
  const visited = new Set()
  const externalImports = new Set()
  function visit(filePath) {
    const abs = resolve(filePath)
    if (visited.has(abs)) return
    visited.add(abs)
    const code = readFileSync(abs, "utf8")
    for (const spec of collectModuleSpecifiers(code)) {
      if (spec.startsWith("./") || spec.startsWith("../")) {
        const next = resolve(dirname(abs), spec)
        if (existsSync(next)) visit(next)
      } else {
        externalImports.add(spec)
      }
    }
  }
  visit(entryPath)
  return { visited: [...visited], externalImports: [...externalImports] }
}

const NODE_BUILTINS = new Set([
  "fs", "path", "crypto", "buffer", "stream", "util", "os", "url", "zlib",
  "http", "https", "net", "tls", "child_process", "worker_threads", "events",
])

function assertCleanBundle(entryPath, label) {
  const { externalImports } = inspectBuiltGraph(entryPath)
  for (const spec of externalImports) {
    assert.equal(
      spec === "vue" || spec.startsWith("vue/") || spec.endsWith(".vue"),
      false,
      `${label} must not import vue (${spec})`,
    )
    assert.equal(
      spec.startsWith("node:") || NODE_BUILTINS.has(spec),
      false,
      `${label} must not import Node builtin (${spec})`,
    )
  }
}

function buildMinimalClassicPdf(pageTexts) {
  // Build a valid classic PDF-1.4 with N pages (for extract_pages, read_page_labels, check_pdf_signatures tests)
  const parts = []
  const offsets = [0]
  let total = 0
  const enc = (s) => Buffer.from(s, "latin1")
  const push = (b) => { parts.push(b); total += b.length }

  push(enc("%PDF-1.4\n"))
  const pageCount = pageTexts.length
  const pageObjNums = []
  // 1: Catalog, 2: Pages, 3: Font
  // For each page i: contentObj = 4 + i*2, pageObj = 5 + i*2
  for (let i = 0; i < pageCount; i += 1) pageObjNums.push(5 + i * 2)

  offsets[1] = total
  push(enc("1 0 obj\n<< /Type /Catalog /Pages 2 0 R /PageLabels << /Nums [ 0 << /S /r >> 1 << /S /D /P (P-) /St 10 >> ] >> >>\nendobj\n"))

  offsets[2] = total
  push(enc(`2 0 obj\n<< /Type /Pages /Count ${pageCount} /Kids [ ${pageObjNums.map((n) => `${n} 0 R`).join(" ")} ] >>\nendobj\n`))

  offsets[3] = total
  push(enc("3 0 obj\n<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>\nendobj\n"))

  for (let i = 0; i < pageCount; i += 1) {
    const contentNum = 4 + i * 2
    const pageNum = 5 + i * 2
    const streamStr = `BT /F1 18 Tf 72 720 Td (${pageTexts[i]}) Tj ET`
    const streamBytes = enc(streamStr)
    offsets[contentNum] = total
    push(enc(`${contentNum} 0 obj\n<< /Length ${streamBytes.length} >>\nstream\n`))
    push(streamBytes)
    push(enc("\nendstream\nendobj\n"))

    offsets[pageNum] = total
    push(enc(`${pageNum} 0 obj\n<< /Type /Page /Parent 2 0 R /MediaBox [ 0 0 612 792 ] /Resources << /Font << /F1 3 0 R >> >> /Contents ${contentNum} 0 R >>\nendobj\n`))
  }

  const size = 4 + pageCount * 2
  const xrefOff = total
  push(enc(`xref\n0 ${size}\n0000000000 65535 f \n`))
  for (let i = 1; i < size; i += 1) {
    push(enc(`${String(offsets[i]).padStart(10, "0")} 00000 n \n`))
  }
  push(enc(`trailer\n<< /Size ${size} /Root 1 0 R >>\nstartxref\n${xrefOff}\n%%EOF\n`))
  return new Uint8Array(Buffer.concat(parts))
}

test("built bundles have zero vue and zero Node builtin imports", () => {
  assertCleanBundle(resolve(pptxDistDir, "editor.js"), "pptx-core/dist/editor.js")
  assertCleanBundle(resolve(ofdDistDir, "agent.js"), "ofd-core/dist/agent.js")
  assertCleanBundle(resolve(pdfDistDir, "headless.js"), "vue-pdf/dist/headless.js")
})

test("PPTX C1.04 & C2.PPTX.02 exports, createPptxFromOutline, and extractPptxContent", async () => {
  assert.equal(typeof pptxEditor.createPptxFromOutline, "function")
  assert.equal(typeof pptxEditor.createBlankPptxDeck, "function")
  assert.equal(typeof pptxEditor.extractPptxContent, "function")

  const toolNames = pptxEditor.PPTX_AGENT_TOOLS.map((t) => t.name)
  for (const name of [
    "update_speaker_notes",
    "add_image",
    "duplicate_slide",
    "merge_template",
    "search_replace_deck",
  ]) {
    assert.ok(toolNames.includes(name), `PPTX_AGENT_TOOLS must include ${name}`)
  }

  // T17: createPptxFromOutline
  const deck = pptxEditor.createPptxFromOutline([
    { title: "Intro", subtitle: "Executive Overview", notes: "Welcome slide" },
    { title: "Metrics", bullets: ["Revenue up 24%", "Margin 68%"], notes: "Key KPIs" },
    { title: "Next Steps", table: [["Owner", "Action"], ["Alice", "Launch"]], notes: "Action items" },
  ], { title: "Q4 Board Deck" })
  assert.equal(deck.slides.length, 3)

  const bytes = pptxEditor.exportPptxDeckBytes(deck)
  const zip = unzipSync(bytes)
  assert.ok(zip["ppt/slides/slide1.xml"])
  assert.ok(zip["ppt/slides/slide2.xml"])
  assert.ok(zip["ppt/slides/slide3.xml"])
  assert.ok(zip["ppt/notesSlides/notesSlide1.xml"])
  assert.ok(zip["[Content_Types].xml"])

  const md = pptxEditor.extractPptxContent(bytes, "markdown")
  assert.ok(md.includes("Intro"))
  assert.ok(md.includes("Revenue up 24%"))
  assert.ok(md.includes("Alice"))
  assert.ok(md.includes("Welcome slide"))

  const text = pptxEditor.extractPptxContent(deck, "text")
  assert.ok(text.includes("Metrics"))
  assert.ok(text.includes("Launch"))

  const json = pptxEditor.extractPptxContent(deck, "json")
  assert.equal(json.slideCount, 3)
  assert.equal(json.slides[2].tables[0][1][0], "Alice")
})

test("PPTX T18 merge_template (incl. split-run) preserves slide2 (<p:timing>), slide3, theme1, slideMaster1 SHA-256", async () => {
  const fixtureBytes = loadBenchmarkFixture("tpl-qbr-deck.pptx")
  const origZip = unzipSync(fixtureBytes)

  // Also test split-run placeholder on a patched copy of slide1.xml
  const origSlide1 = strFromU8(origZip["ppt/slides/slide1.xml"])
  const splitSlide1 = origSlide1.replace(
    "{{quarter}} Quarterly Business Review",
    `{{</a:t></a:r><a:r><a:rPr lang="en-US" sz="3600" b="1"/><a:t>quarter</a:t></a:r><a:r><a:rPr lang="en-US" sz="3600" b="1"/><a:t>}} Quarterly Business Review`,
  )
  const patchedZipEntries = { ...origZip, "ppt/slides/slide1.xml": strToU8(splitSlide1) }
  const splitFixtureBytes = zipSync(patchedZipEntries)

  const session = await pptxEditor.createPptxAgentSession(splitFixtureBytes, { defaultMode: "immediate" })
  const res = await session.applyAgentTransaction({
    calls: [
      { tool: "merge_template", args: { data: { quarter: "Q4 2026", revenue: "$14.2M" } } },
    ],
  })
  assert.equal(res.applied, true)
  assert.equal(res.results[0].ok, true)
  assert.ok(res.results[0].data.matchCount >= 5)

  const outBytes = await session.toBytes()
  const outZip = unzipSync(outBytes)
  const slide1Out = strFromU8(outZip["ppt/slides/slide1.xml"])
  const notes1Out = strFromU8(outZip["ppt/notesSlides/notesSlide1.xml"])
  assert.ok(slide1Out.includes("Q4 2026"))
  assert.ok(slide1Out.includes("$14.2M"))
  assert.equal(slide1Out.includes("{{quarter}}"), false)
  assert.equal(slide1Out.includes("{{revenue}}"), false)
  assert.ok(notes1Out.includes("Q4 2026"))
  assert.ok(notes1Out.includes("$14.2M"))

  for (const part of [
    "ppt/slides/slide2.xml",
    "ppt/slides/slide3.xml",
    "ppt/theme/theme1.xml",
    "ppt/slideMasters/slideMaster1.xml",
  ]) {
    assert.equal(sha256(outZip[part]), sha256(origZip[part]), `${part} SHA-256 must be unchanged`)
  }
  const slide2Out = strFromU8(outZip["ppt/slides/slide2.xml"])
  assert.ok(slide2Out.includes("<p:timing>"))
  assert.ok(slide2Out.includes("<p:animEffect"))
  await session.dispose()
})

test("PPTX T19-T22 aliases (shapeId, flat x/y/cx/cy, auto-table), notes-only preservation, add_image, duplicate_slide, search_replace_deck", async () => {
  const fixtureBytes = loadBenchmarkFixture("tpl-qbr-deck.pptx")
  const origZip = unzipSync(fixtureBytes)

  // T19: notes-only edit preserves slide1/2/3 bytes 100%
  const notesSession = await pptxEditor.createPptxAgentSession(fixtureBytes, { defaultMode: "immediate" })
  const notesTx = await notesSession.applyAgentTransaction({
    calls: [{ tool: "update_speaker_notes", args: { slideIndex: 0, text: "Updated presenter talking points." } }],
  })
  assert.equal(notesTx.results[0].ok, true)
  const notesBytes = await notesSession.toBytes()
  const notesZip = unzipSync(notesBytes)
  assert.ok(strFromU8(notesZip["ppt/notesSlides/notesSlide1.xml"]).includes("Updated presenter talking points."))
  for (const s of ["ppt/slides/slide1.xml", "ppt/slides/slide2.xml", "ppt/slides/slide3.xml"]) {
    assert.equal(sha256(notesZip[s]), sha256(origZip[s]), `${s} SHA-256 must stay unchanged on notes-only edit`)
  }

  // Create notes on slide 2 (previously had no notesSlide!)
  const newNotesTx = await notesSession.applyAgentTransaction({
    calls: [{ tool: "update_speaker_notes", args: { slideIndex: 1, text: "Slide 2 new notes" } }],
  })
  assert.equal(newNotesTx.results[0].ok, true)
  const newNotesZip = unzipSync(await notesSession.toBytes())
  assert.ok(newNotesZip["ppt/notesSlides/notesSlide2.xml"])
  assert.ok(strFromU8(newNotesZip["ppt/slides/_rels/slide2.xml.rels"]).includes("notesSlide2.xml"))
  assert.ok(strFromU8(newNotesZip["[Content_Types].xml"]).includes("notesSlide2.xml"))
  await notesSession.dispose()

  // T19/T20/T22 aliases + add_image + duplicate_slide + search_replace_deck
  const session = await pptxEditor.createPptxAgentSession(fixtureBytes, { defaultMode: "immediate" })
  const tx = await session.applyAgentTransaction({
    calls: [
      { tool: "update_element_geometry", args: { slideIndex: 0, shapeId: "3", x: 914400, y: 1700000, cx: 4800000, cy: 1400000 } },
      { tool: "add_textbox", args: { slideIndex: 0, text: "Layout Audit Clean", x: 685800, y: 5486400, cx: 9144000, cy: 685800 } },
      { tool: "update_table_cell", args: { slideIndex: 0, row: 1, col: 1, text: "$15.0M" } },
      {
        tool: "add_image",
        args: {
          slideIndex: 0,
          dataUrl: "data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/p9sAAAAASUVORK5CYII=",
          x: 9000000,
          y: 600000,
          cx: 914400,
          cy: 914400,
          altText: "1px logo",
        },
      },
      { tool: "duplicate_slide", args: { slideIndex: 0, insertAtIndex: 1 } },
      { tool: "search_replace_deck", args: { find: "Layout Audit Clean", replacement: "Audit Verified" } },
    ],
  })
  for (const r of tx.results) {
    assert.equal(r.ok, true, `${r.tool} failed: ${r.error}`)
  }
  assert.equal(session.getDeck().slides.length, 4)
  const finalZip = unzipSync(await session.toBytes())
  assert.ok(strFromU8(finalZip["ppt/slides/slide1.xml"]).includes("$15.0M"))
  assert.ok(strFromU8(finalZip["ppt/slides/slide1.xml"]).includes("Audit Verified"))
  assert.ok(Object.keys(finalZip).some((k) => k.startsWith("ppt/media/image")))
  await session.dispose()
})

test("OFD exports, createOfdDocument, T23 find/replacement, T24 rectMm/content, T25 POLICY_DENIED propagation, T26 verify_ofd_seals, merge_ofd_template", async () => {
  assert.ok(Array.isArray(ofdAgent.OFD_AGENT_TOOLS))
  assert.equal(typeof ofdAgent.createOfdDocument, "function")
  assert.equal(typeof ofdCore.createOfdDocument, "function")
  const ofdToolNames = ofdAgent.OFD_AGENT_TOOLS.map((t) => t.name)
  assert.ok(ofdToolNames.includes("verify_ofd_seals"))
  assert.ok(ofdToolNames.includes("merge_ofd_template"))

  // createOfdDocument blank & populated
  const createdBytes = ofdAgent.createOfdDocument({
    title: "Generated OFD",
    pages: [{ texts: ["Hello {{who}}", { text: "Footer line", yMm: 60 }] }],
  })
  const createdSession = ofdAgent.createOfdAgentSession(createdBytes, { defaultMode: "immediate" })
  const mergeCreated = await createdSession.applyAgentTransaction({
    calls: [{ tool: "merge_ofd_template", args: { data: { who: "Arcships" } } }],
  })
  assert.equal(mergeCreated.applied, true)
  assert.ok(ofdCore.parseOfdBytes(await createdSession.toBytes()).pages[0].texts.some((t) => t.includes("Hello Arcships")))
  createdSession.dispose()

  // T23: unsigned notice template replace preserving OFD.xml & Doc_0/PublicRes.xml SHA-256
  const noticeBytes = loadBenchmarkFixture("tpl-notice-unsigned.ofd")
  const noticeZip = unzipSync(noticeBytes)
  const t23Session = ofdAgent.createOfdAgentSession(noticeBytes, { defaultMode: "immediate" })
  const t23Res = await t23Session.applyAgentTransaction({
    calls: [{ tool: "replace_ofd_text_object", args: { pageIndex: 0, find: "{{doc_no}}", replacement: "发[2026]008号" } }],
  })
  assert.equal(t23Res.applied, true)
  assert.equal(t23Res.results[0].ok, true)
  const t23Out = await t23Session.toBytes()
  const t23OutZip = unzipSync(t23Out)
  assert.equal(sha256(t23OutZip["OFD.xml"]), sha256(noticeZip["OFD.xml"]))
  assert.equal(sha256(t23OutZip["Doc_0/PublicRes.xml"]), sha256(noticeZip["Doc_0/PublicRes.xml"]))
  assert.ok(ofdCore.parseOfdBytes(t23Out).pages[0].texts.some((t) => t.includes("发[2026]008号")))
  t23Session.dispose()

  // T24, T25, T26 on sealed OFD
  const sealedBytes = loadCorpusFixture("ofd-gov-redheader-sealed.ofd")
  const sealedOrigDoc = ofdCore.parseOfdBytes(sealedBytes)
  const sealedHashes = { ...sealedOrigDoc.immutablePartSha256 }
  assert.ok(sealedOrigDoc.signs.length > 0)

  const sealedSession = ofdAgent.createOfdAgentSession(sealedBytes, { defaultMode: "immediate" })

  // T25: MUST block replace_ofd_text_object, redact_ofd_region, and merge_ofd_template with POLICY_DENIED on both result AND top-level
  for (const call of [
    { tool: "replace_ofd_text_object", args: { pageIndex: 0, textObjectId: "1", newText: "TAMPERED" } },
    { tool: "redact_ofd_region", args: { pageIndex: 0, rectMm: { x: 10, y: 10, width: 50, height: 20 } } },
    { tool: "merge_ofd_template", args: { data: { a: "b" } } },
  ]) {
    const denied = await sealedSession.applyAgentTransaction({ calls: [call] })
    assert.equal(denied.applied, false)
    assert.equal(denied.errorCode, "POLICY_DENIED", `${call.tool} top-level errorCode must be POLICY_DENIED`)
    assert.equal(denied.results[0].ok, false)
    assert.equal(denied.results[0].errorCode, "POLICY_DENIED", `${call.tool} result errorCode must be POLICY_DENIED`)
  }

  // T24: add_ofd_comment with rectMm + content preserves signed original page bytes SHA-256
  const commentTx = await sealedSession.applyAgentTransaction({
    calls: [{
      tool: "add_ofd_comment",
      args: { pageIndex: 0, rectMm: { x: 20, y: 40, width: 40, height: 12 }, content: "Incremental review comment" },
    }],
  })
  assert.equal(commentTx.applied, true)
  const savedSealed = await sealedSession.toBytes()
  const reopenedSealed = ofdCore.parseOfdBytes(savedSealed)
  assert.ok(reopenedSealed.annotations.some((a) => a.remark === "Incremental review comment"))
  for (const [part, hash] of Object.entries(sealedHashes)) {
    assert.equal(reopenedSealed.immutablePartSha256[part], hash, `sealed part ${part} must stay byte-identical`)
  }

  // T26: verify_ofd_seals
  const verifyTx = await sealedSession.applyAgentTransaction({
    calls: [{ tool: "verify_ofd_seals", args: {} }],
  })
  assert.equal(verifyTx.results[0].ok, true)
  assert.ok(verifyTx.results[0].data.sealCount >= 1)
  assert.equal(verifyTx.results[0].data.isSigned, true)
  assert.ok(Array.isArray(verifyTx.results[0].data.seals[0].signedPageRefs))
  sealedSession.dispose()
})

test("PDF C2.PDF.02 tools (read_page_labels, check_pdf_signatures, list_links, extract_pages) and T27/T28 rect+content aliases", async () => {
  const toolNames = pdfHeadless.PDF_AGENT_TOOLS.map((t) => t.name)
  for (const name of ["read_page_labels", "check_pdf_signatures", "list_links", "extract_pages"]) {
    assert.ok(toolNames.includes(name), `PDF_AGENT_TOOLS must include ${name}`)
  }

  const pdfBytes = buildMinimalClassicPdf(["Page One", "Page Two", "Page Three"])
  const annotations = new Map()
  let nextId = 1
  const doc = {
    id: "sys-test-pdf",
    pageCount: 3,
    pages: [
      { index: 0, width: 612, height: 792, rotation: 0 },
      { index: 1, width: 612, height: 792, rotation: 0 },
      { index: 2, width: 612, height: 792, rotation: 0 },
    ],
  }
  const runtime = {
    runtimeId: "sys-mock-pdf",
    async openDocument() { return doc },
    async renderPage() { throw new Error("unused") },
    async renderThumbnail() { throw new Error("unused") },
    async search() { return [] },
    async getPageTextGeometry() { return { glyphs: [] } },
    async getTextSlices() { return [] },
    async closeDocument() {},
    async dispose() {},
    async getOutline() {
      return [{ title: "Docs", url: "https://example.com/docs", children: [] }]
    },
    async getPageAnnotations(_d, p) {
      const list = [...annotations.values()].filter((a) => a.pageIndex === p)
      if (p === 0) {
        list.push({
          id: "link-1",
          pageIndex: 0,
          kind: "link",
          rect: { x: 10, y: 10, width: 80, height: 14 },
          url: "https://example.com",
        })
        list.push({
          id: "sig-1",
          pageIndex: 0,
          kind: "widget",
          fieldType: "signature",
          fieldName: "SigField1",
          rect: { x: 20, y: 20, width: 100, height: 30 },
        })
      }
      return list
    },
    async createAnnotation(_d, pageIndex, input, opts) {
      const id = `a-${nextId++}`
      const a = { id, pageIndex, kind: "annotation", subtype: input.kind, rect: input.rect, contents: input.contents, author: opts?.author }
      annotations.set(id, a)
      return a
    },
    async removeAnnotation(_d, _p, id) { return annotations.delete(id) },
    async saveDocument() {
      return { bytes: pdfBytes, strategy: "original-bytes", byteLength: pdfBytes.byteLength, signed: false }
    },
  }

  const session = pdfHeadless.createPdfAgentSession({ getRuntime: () => runtime, getDocument: () => doc }, { defaultMode: "immediate" })

  // T27/T28 aliases
  const editTx = await session.applyAgentTransaction({
    calls: [
      { tool: "add_review_comment", args: { pageIndex: 0, rect: { x: 40, y: 40, width: 120, height: 24 }, content: "Approved" } },
      { tool: "mark_redaction", args: { pageIndex: 0, rect: { x: 50, y: 50, width: 150, height: 24 } } },
    ],
  })
  assert.equal(editTx.applied, true)
  assert.equal(editTx.results[0].ok, true)
  assert.equal(editTx.results[1].ok, true)

  // C2.PDF.02 tools
  const c2Tx = await session.applyAgentTransaction({
    calls: [
      { tool: "read_page_labels", args: {} },
      { tool: "check_pdf_signatures", args: {} },
      { tool: "list_links", args: {} },
      { tool: "extract_pages", args: { pageIndexes: [0, 2] } },
    ],
  })
  for (const r of c2Tx.results) assert.equal(r.ok, true, `${r.tool} failed: ${r.error}`)
  assert.deepEqual(c2Tx.results[0].data.labels, ["i", "P-10", "P-11"])
  assert.equal(c2Tx.results[1].data.signatureFieldCount, 1)
  assert.equal(c2Tx.results[1].data.hasByteRangeSignature, false)
  assert.equal(c2Tx.results[2].data.linkCount, 1)
  assert.equal(c2Tx.results[2].data.outlineLinks[0].url, "https://example.com/docs")

  const extracted = c2Tx.results[3].data
  assert.equal(extracted.pageCount, 2)
  assert.equal(Buffer.from(extracted.bytes.subarray(0, 5)).toString("ascii"), "%PDF-")
  const extractedStr = Buffer.from(extracted.bytes).toString("latin1")
  assert.ok(extractedStr.includes("Page One"))
  assert.equal(extractedStr.includes("Page Two"), false)
  assert.ok(extractedStr.includes("Page Three"))
  assert.ok(extractedStr.includes("/Count 2"))
  assert.ok(typeof extracted.base64 === "string" && extracted.base64.length > 0)
  session.dispose()
})

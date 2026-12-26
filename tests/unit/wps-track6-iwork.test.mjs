import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, resolve } from "node:path"
import test from "node:test"
import { fileURLToPath } from "node:url"
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const corpusDir = resolve(repoRoot, "tests/wps-ofd-corpus")

const requireFromRuntime = createRequire(resolve(repoRoot, "packages/office-runtime/package.json"))
const { zipSync, strToU8 } = requireFromRuntime("fflate")

const officeRuntime = await import("../../packages/office-runtime/dist/index.js")
const vuePdf = await import("../../packages/vue-pdf/dist/index.js")

const { OfficeLoadError, validateAndDetectSourceFormat } = officeRuntime
const {
  appendPdfIncrementalUpdate,
  createPdfAgentSession,
  extractIworkPreviewPdf,
  isIworkFileName,
  isIworkFormat,
  loadVerifiedPdfSource,
  localizePdfErrorMessage,
  resolveIworkSourceFormat,
} = vuePdf

function hasPdfMagic(bytes) {
  return (
    bytes.byteLength >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  )
}

async function readPdfPagesText(bytes) {
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const task = pdfjs.getDocument({ data: copy, useSystemFonts: true, verbosity: 0 })
  const doc = await task.promise
  try {
    const pages = []
    for (let i = 1; i <= doc.numPages; i += 1) {
      const page = await doc.getPage(i)
      const content = await page.getTextContent()
      const text = content.items
        .map((item) => ("str" in item ? item.str : ""))
        .join(" ")
        .replace(/\s+/gu, " ")
        .trim()
      pages.push(text)
    }
    return { pageCount: doc.numPages, pages }
  } finally {
    await task.destroy()
  }
}

test("iWork helpers classify extensions and format identifiers", () => {
  assert.equal(isIworkFileName("deck.key"), true)
  assert.equal(isIworkFileName("budget.Numbers"), true)
  assert.equal(isIworkFileName("memo.pages"), true)
  assert.equal(isIworkFileName("memo.pdf"), false)
  assert.equal(isIworkFormat("pages"), true)
  assert.equal(isIworkFormat("numbers"), true)
  assert.equal(isIworkFormat("key"), true)
  assert.equal(isIworkFormat("pdf"), false)
  assert.equal(resolveIworkSourceFormat("report.numbers"), "numbers")
  assert.equal(resolveIworkSourceFormat("report.pdf", "key"), "key")
  assert.equal(resolveIworkSourceFormat("report.pdf"), undefined)
})

test("G0-G4: iwork-pages-with-preview.pages extracts, renders in pdfjs-dist, annotates, and reloads cleanly", async () => {
  const raw = new Uint8Array(readFileSync(resolve(corpusDir, "files/iwork-pages-with-preview.pages")))
  const oracle = JSON.parse(readFileSync(resolve(corpusDir, "oracles/iwork-pages-with-preview.json"), "utf8"))

  // G0: magic-first detection
  const t0 = performance.now()
  const detected = validateAndDetectSourceFormat({ bytes: raw, fileName: "iwork-pages-with-preview.pages" })
  const detectMs = performance.now() - t0
  assert.ok(detectMs <= 200, `detection took ${detectMs.toFixed(1)}ms (> 200ms)`)
  assert.equal(detected?.family, "pdf")
  assert.equal(detected?.format, "pages")

  // G1: extract QuickLook/Preview.pdf safely
  const extracted = extractIworkPreviewPdf(raw, {
    fileName: "iwork-pages-with-preview.pages",
    detectedFormat: detected?.format,
    sourceKind: "file",
  })
  assert.equal(extracted.sourceFormat, "pages")
  assert.equal(extracted.defaultExportFormat, "pdf")
  assert.equal(extracted.isConvertedFromLegacy, true)
  assert.equal(hasPdfMagic(extracted.pdfBytes), true)

  // G2: verify page count and text match oracle in pdfjs-dist
  const initialPdf = await readPdfPagesText(extracted.pdfBytes)
  assert.equal(initialPdf.pageCount, oracle.previewPdfPages)
  for (let i = 0; i < oracle.previewPdfTexts.length; i += 1) {
    assert.ok(
      initialPdf.pages[i].includes(oracle.previewPdfTexts[i]),
      `page ${i + 1} missing "${oracle.previewPdfTexts[i]}", got "${initialPdf.pages[i]}"`,
    )
  }

  // G3: verify PdfAgentSession metadata + review/reject/accept/undo/redo
  const createdAnnots = new Map()
  const fakeDoc = { id: "iwork-doc", pageCount: initialPdf.pageCount, pages: [] }
  const fakeRuntime = {
    async getPageTextLayer() {
      return { pageIndex: 0, width: 612, height: 792, glyphs: [] }
    },
    async createAnnotation(_doc, pageIndex, input, meta) {
      const id = `annot-${createdAnnots.size + 1}`
      const record = { id, pageIndex, kind: input.kind, rect: input.rect, contents: input.contents, author: meta?.author }
      createdAnnots.set(id, record)
      return record
    },
    async getRawAnnotation(_doc, _pageIndex, id) {
      return createdAnnots.get(id)
    },
    async removeAnnotation(_doc, _pageIndex, id) {
      createdAnnots.delete(id)
    },
    async restoreRawAnnotation(_doc, _pageIndex, rawAnnot) {
      createdAnnots.set(rawAnnot.id, rawAnnot)
      return rawAnnot
    },
    async saveDocument() {
      const specs = [...createdAnnots.values()].map((a) => ({
        id: a.id,
        pageIndex: a.pageIndex,
        subtype: "Text",
        rect: [a.rect.x, a.rect.y, a.rect.x + a.rect.width, a.rect.y + a.rect.height],
        contents: a.contents ?? "Reviewed",
        author: a.author ?? "Reviewer",
      }))
      const updated = appendPdfIncrementalUpdate(extracted.pdfBytes, specs) ?? extracted.pdfBytes
      return {
        bytes: updated,
        strategy: "incremental",
        byteLength: updated.byteLength,
        signed: false,
      }
    },
  }
  const session = createPdfAgentSession(
    {
      getRuntime: () => fakeRuntime,
      getDocument: () => fakeDoc,
      sourceFormat: () => extracted.sourceFormat,
      isConvertedFromLegacy: () => extracted.isConvertedFromLegacy,
    },
    { fileName: "iwork-pages-with-preview.pdf" },
  )
  const metaState = session.getState()
  assert.equal(metaState.sourceFormat, "pages")
  assert.equal(metaState.defaultExportFormat, "pdf")
  assert.equal(metaState.isConvertedFromLegacy, true)

  const rejTx = await session.applyAgentTransaction(
    { calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 72, y: 72, contents: "Discard me" } }] },
    { mode: "review", author: "Agent" },
  )
  assert.equal(rejTx.proposals.length, 1)
  assert.equal(createdAnnots.size, 1)
  assert.equal(session.rejectProposal(rejTx.proposals[0].id), true)
  await session.waitForIdle()
  assert.equal(createdAnnots.size, 0)

  const accTx = await session.applyAgentTransaction(
    { calls: [{ tool: "add_review_comment", args: { pageIndex: 0, x: 72, y: 72, contents: "Keep annotation" } }] },
    { mode: "review", author: "Agent" },
  )
  assert.equal(accTx.proposals.length, 1)
  assert.equal(session.acceptProposal(accTx.proposals[0].id), true)
  await session.waitForIdle()
  assert.equal(createdAnnots.size, 1)
  assert.equal(session.undo(), true)
  await session.waitForIdle()
  assert.equal(createdAnnots.size, 0)
  assert.equal(session.redo(), true)
  await session.waitForIdle()
  assert.equal(createdAnnots.size, 1)

  // G4: export valid %PDF- with saved annotation and reload cleanly in pdfjs-dist
  const savedBytes = await session.toBytes({ mode: "incremental" })
  assert.equal(hasPdfMagic(savedBytes), true)
  assert.ok(savedBytes.byteLength >= extracted.pdfBytes.byteLength)
  const reloadedPdf = await readPdfPagesText(savedBytes)
  assert.equal(reloadedPdf.pageCount, oracle.previewPdfPages)
  assert.ok(reloadedPdf.pages[0].includes(oracle.previewPdfTexts[0]))
  assert.ok(new TextDecoder("latin1").decode(savedBytes).includes("Keep annotation"))
  session.dispose()
})

test("G0 & loadVerifiedPdfSource: negative-iwork-no-preview.numbers throws IWORK_PREVIEW_PDF_MISSING", async () => {
  const raw = new Uint8Array(readFileSync(resolve(corpusDir, "files/negative-iwork-no-preview.numbers")))
  const oracle = JSON.parse(readFileSync(resolve(corpusDir, "oracles/negative-iwork-no-preview.json"), "utf8"))

  const t0 = performance.now()
  assert.throws(
    () => validateAndDetectSourceFormat({ bytes: raw, fileName: "negative-iwork-no-preview.numbers" }),
    (error) => error instanceof OfficeLoadError && error.code === oracle.expectedErrorCode,
  )
  const detectMs = performance.now() - t0
  assert.ok(detectMs <= oracle.maxDetectionMs, `detection took ${detectMs.toFixed(1)}ms`)

  assert.throws(
    () => extractIworkPreviewPdf(raw, { fileName: "negative-iwork-no-preview.numbers", sourceKind: "file" }),
    (error) => error?.name === "OfficeLoadError" && error?.code === "IWORK_PREVIEW_PDF_MISSING",
  )

  const blob = new Blob([raw], { type: "application/vnd.apple.numbers" })
  await assert.rejects(
    () => loadVerifiedPdfSource({ kind: "blob", blob, fileName: "negative-iwork-no-preview.numbers" }, undefined),
    (error) => error?.code === "IWORK_PREVIEW_PDF_MISSING",
  )

  const localized = localizePdfErrorMessage(
    { code: "IWORK_PREVIEW_PDF_MISSING" },
    {
      sourceNotAllowed: "na",
      fetchFailed: "ff",
      tooLarge: "tl",
      aborted: "ab",
      encrypted: "en",
      invalidPdf: "ip",
      unknown: "u",
    },
    { IWORK_PREVIEW_PDF_MISSING: "Missing preview snapshot" },
  )
  assert.equal(localized, "Missing preview snapshot")
})

test("loadVerifiedPdfSource extracts valid .pages blob and sets legacy conversion metadata", async () => {
  const raw = new Uint8Array(readFileSync(resolve(corpusDir, "files/iwork-pages-with-preview.pages")))
  const blob = new Blob([raw], { type: "application/vnd.apple.pages" })
  const verified = await loadVerifiedPdfSource(
    { kind: "blob", blob, fileName: "iwork-pages-with-preview.pages" },
    undefined,
  )
  assert.equal(verified.sourceFormat, "pages")
  assert.equal(verified.defaultExportFormat, "pdf")
  assert.equal(verified.isConvertedFromLegacy, true)
  assert.equal(verified.fileName, "iwork-pages-with-preview.pdf")
  assert.equal(hasPdfMagic(verified.bytes), true)
})

test("extractIworkPreviewPdf rejects non-PDF preview header and enforces maxSingleEntryBytes", () => {
  const badHeaderZip = zipSync({
    "Index/Document.iwa": strToU8("stub"),
    "QuickLook/Preview.pdf": strToU8("NOT_A_PDF_DOCUMENT"),
  })
  assert.throws(
    () => extractIworkPreviewPdf(badHeaderZip, { fileName: "fake.key" }),
    (error) => error?.name === "OfficeLoadError" && error?.code === "IWORK_PREVIEW_PDF_MISSING",
  )

  const validBytes = new Uint8Array(readFileSync(resolve(corpusDir, "files/iwork-pages-with-preview.pages")))
  assert.throws(
    () => extractIworkPreviewPdf(validBytes, { fileName: "tiny.pages", maxSingleEntryBytes: 16 }),
    (error) => error?.name === "OfficeLoadError" && error?.code === "LIMIT_EXCEEDED",
  )
})

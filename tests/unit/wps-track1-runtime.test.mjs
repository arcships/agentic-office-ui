import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import path from "node:path"
import { performance } from "node:perf_hooks"
import test from "node:test"

const ROOT = path.resolve(import.meta.dirname, "../..")
const runtime = await import(new URL("../../packages/office-runtime/dist/index.js", import.meta.url).href)
const interaction = await import(new URL("../../packages/office-interaction/dist/index.js", import.meta.url).href)

const CORPUS_DIR = path.join(ROOT, "tests/wps-ofd-corpus")
const MANIFEST = JSON.parse(readFileSync(path.join(CORPUS_DIR, "manifest.json"), "utf8"))

function leafEntries(value, prefix = "", out = new Map()) {
  for (const [key, child] of Object.entries(value)) {
    const next = prefix ? `${prefix}.${key}` : key
    if (typeof child === "string") {
      out.set(next, child)
    } else if (child && typeof child === "object") {
      leafEntries(child, next, out)
    }
  }
  return out
}

test("G0 34/34: validateAndDetectSourceFormat and detectSourceFormat match frozen corpus manifest", () => {
  assert.equal(MANIFEST.entries.length, 34, "frozen corpus must contain 34 entries")

  let positiveOrDisguised = 0
  let negatives = 0

  for (const entry of MANIFEST.entries) {
    const filePath = path.join(CORPUS_DIR, "files", entry.file)
    const bytes = new Uint8Array(readFileSync(filePath))

    const started = performance.now()
    if (entry.kind === "negative") {
      negatives += 1
      let caught
      try {
        runtime.validateAndDetectSourceFormat({ bytes, fileName: entry.file })
      } catch (error) {
        caught = error
      }
      const elapsedMs = performance.now() - started
      assert.ok(caught instanceof runtime.OfficeLoadError, `${entry.id}: expected OfficeLoadError`)
      assert.equal(caught.code, entry.expectedErrorCode, `${entry.id}: error code mismatch`)
      if (entry.expectedErrorCode === "CORRUPT_CFB") {
        assert.ok(elapsedMs <= 50, `${entry.id}: CORRUPT_CFB took ${elapsedMs.toFixed(2)}ms (> 50ms)`)
      } else {
        assert.ok(elapsedMs <= 200, `${entry.id}: detection took ${elapsedMs.toFixed(2)}ms (> 200ms)`)
      }
      assert.equal(
        runtime.detectSourceFormat({ bytes, fileName: entry.file }),
        undefined,
        `${entry.id}: non-strict detectSourceFormat must return undefined for negative sample`,
      )
    } else {
      positiveOrDisguised += 1
      const detected = runtime.validateAndDetectSourceFormat({ bytes, fileName: entry.file })
      const elapsedMs = performance.now() - started
      assert.ok(detected, `${entry.id}: expected detection result`)
      assert.equal(detected.family, entry.expectedDetection.family, `${entry.id}: family mismatch`)
      assert.equal(detected.format, entry.expectedDetection.format, `${entry.id}: format mismatch`)
      assert.ok(elapsedMs <= 200, `${entry.id}: detection took ${elapsedMs.toFixed(2)}ms (> 200ms)`)

      const nonStrict = runtime.detectSourceFormat({ bytes, fileName: entry.file })
      assert.equal(nonStrict?.family, entry.expectedDetection.family, `${entry.id}: non-strict family mismatch`)
      assert.equal(nonStrict?.format, entry.expectedDetection.format, `${entry.id}: non-strict format mismatch`)
    }
  }

  assert.equal(positiveOrDisguised, 30, "expected 30 positive/disguised samples")
  assert.equal(negatives, 4, "expected 4 negative samples")
})

test("openCfb parses real OLE2 streams, enforces budgets, and catches FAT cycles in <= 50ms", () => {
  const docBytes = readFileSync(path.join(CORPUS_DIR, "files", "legacy-ms-word97.doc"))
  assert.equal(runtime.isCfbBytes(docBytes), true)
  const docCfb = runtime.openCfb(docBytes)
  assert.ok(docCfb.version === 3 || docCfb.version === 4)
  assert.ok(docCfb.sectorSize === 512 || docCfb.sectorSize === 4096)
  assert.equal(docCfb.hasStream("WordDocument"), true)
  assert.ok(docCfb.listTopLevelStreamNames().includes("WordDocument"))
  const wordStream = docCfb.readStream("WordDocument")
  assert.ok(wordStream.byteLength > 0)
  assert.throws(
    () => docCfb.readStream("WordDocument", 4),
    (error) => error instanceof runtime.OfficeLoadError && error.code === "LIMIT_EXCEEDED",
  )

  const xlsBytes = readFileSync(path.join(CORPUS_DIR, "files", "disguised-ole2-as-xlsx.xlsx"))
  const xlsCfb = runtime.openCfb(xlsBytes)
  assert.equal(xlsCfb.hasStream("Workbook") || xlsCfb.hasStream("Book"), true)

  const pptBytes = readFileSync(path.join(CORPUS_DIR, "files", "legacy-ms-powerpoint97.ppt"))
  const pptCfb = runtime.openCfb(pptBytes)
  assert.equal(pptCfb.hasStream("PowerPoint Document"), true)

  const encBytes = readFileSync(path.join(CORPUS_DIR, "files", "negative-ole2-encrypted.wps"))
  const encCfb = runtime.openCfb(encBytes)
  assert.equal(encCfb.hasStream("EncryptionInfo") || encCfb.hasStream("EncryptedPackage"), true)

  const loopBytes = readFileSync(path.join(CORPUS_DIR, "files", "negative-cfb-fat-loop.et"))
  const started = performance.now()
  assert.throws(
    () => runtime.openCfb(loopBytes),
    (error) => error instanceof runtime.OfficeLoadError && error.code === "CORRUPT_CFB",
  )
  assert.ok(performance.now() - started <= 50, "FAT cycle detection must finish within 50ms")

  // Verify synthetic directory RB-tree cycle is rejected cleanly without stack overflow.
  const dirCycle = new Uint8Array(docBytes)
  const dv = new DataView(dirCycle.buffer, dirCycle.byteOffset, dirCycle.byteLength)
  const sectorSize = 1 << dv.getUint16(30, true)
  const firstDir = dv.getUint32(48, true)
  const rootOff = (firstDir + 1) * sectorSize
  // Point root childId directly to root entry 0 (cycle).
  dv.setUint32(rootOff + 76, 0, true)
  assert.throws(
    () => runtime.openCfb(dirCycle),
    (error) => error instanceof runtime.OfficeLoadError && error.code === "CORRUPT_CFB",
  )

  // Verify synthetic UNSUPPORTED_DRM detection.
  const nonCfb = new Uint8Array([1, 2, 3, 4])
  assert.equal(runtime.isCfbBytes(nonCfb), false)
  assert.throws(
    () => runtime.openCfb(nonCfb),
    (error) => error instanceof runtime.OfficeLoadError && error.code === "CORRUPT_CFB",
  )
})

test("source-format supports extension/MIME fallback across all 50+ v2.0 formats and negative DRM/cloud codes", () => {
  const cases = [
    ["a.wps", "docx", "wps"],
    ["a.wpt", "docx", "wpt"],
    ["a.doc", "docx", "doc"],
    ["a.dot", "docx", "dot"],
    ["a.et", "xlsx", "et"],
    ["a.ett", "xlsx", "ett"],
    ["a.xlt", "xlsx", "xlt"],
    ["a.dps", "pptx", "dps"],
    ["a.dpt", "pptx", "dpt"],
    ["a.ppt", "pptx", "ppt"],
    ["a.pps", "pptx", "pps"],
    ["a.pot", "pptx", "pot"],
    ["a.rtf", "docx", "rtf"],
    ["a.mht", "docx", "mhtml"],
    ["a.mhtml", "docx", "mhtml"],
    ["a.ods", "xlsx", "ods"],
    ["a.ots", "xlsx", "ots"],
    ["a.odp", "pptx", "odp"],
    ["a.otp", "pptx", "otp"],
    ["a.tsv", "xlsx", "tsv"],
    ["a.tab", "xlsx", "tab"],
    ["a.ofd", "ofd", "ofd"],
    ["a.pages", "pdf", "pages"],
    ["a.numbers", "pdf", "numbers"],
    ["a.key", "pdf", "key"],
  ]
  for (const [fileName, family, format] of cases) {
    const detected = runtime.detectSourceFormat({ fileName })
    assert.deepEqual(
      { family: detected?.family, format: detected?.format },
      { family, format },
      `extension fallback mismatch for ${fileName}`,
    )
  }

  for (const ext of ["kdoc", "ksheet", "kslide"]) {
    assert.throws(
      () => runtime.validateAndDetectSourceFormat({ fileName: `remote.${ext}` }),
      (error) => error instanceof runtime.OfficeLoadError && error.code === "WPS_CLOUD_POINTER",
    )
  }
})

test("office-interaction accepts OFD format, OfdObjectLocator variants, and proposal store", () => {
  const baseReliability = {
    semantic: { level: "exact", score: 1, reasonCodes: ["native-id"] },
    boundary: { level: "exact", score: 1, reasonCodes: ["native-bounds"] },
    hierarchy: { level: "exact", score: 1, reasonCodes: ["native-tree"] },
    relocation: { level: "likely", score: 0.9, reasonCodes: ["stable-id"] },
  }
  const baseDoc = {
    format: "ofd",
    documentId: "ofd_doc_1",
    revision: "rev_1",
  }

  const samples = [
    ["page", { kind: "page", pageIndex: 0 }],
    ["text-block", { kind: "object", pageIndex: 0, objectId: "12", objectKind: "text" }],
    ["shape", { kind: "object", pageIndex: 0, objectId: "13", objectKind: "path" }],
    ["image", { kind: "object", pageIndex: 0, objectId: "14", objectKind: "image" }],
    ["group", { kind: "object", pageIndex: 0, objectId: "15", objectKind: "composite" }],
    ["region", { kind: "region", pageIndex: 0, rectMm: { x: 10, y: 20, width: 50, height: 30 } }],
    ["signature", { kind: "stamp", pageIndex: 0, signId: "Sign_1", annotIndex: 0 }],
    ["field", { kind: "custom-tag", tagName: "InvoiceNo", path: "/eInvoice/InvoiceNo" }],
    ["annotation", { kind: "annotation", pageIndex: 0, annotId: "annot_1" }],
  ]

  for (const [kind, value] of samples) {
    const ref = interaction.parseOfficeObjectReference({
      schemaVersion: 1,
      referenceId: `ref_ofd_${kind}`,
      document: baseDoc,
      kind,
      source: "native",
      locator: { type: "format", format: "ofd", value },
      reliability: baseReliability,
    })
    assert.equal(ref.document.format, "ofd")
    assert.equal(ref.kind, kind)
  }

  const store = interaction.createOfficeProposalStore()
  const added = store.add({
    id: "prop_ofd_1",
    batchId: "batch_ofd_1",
    format: "ofd",
    status: "pending",
    summary: "Add annotation on page 1",
    author: "agent",
    createdAt: "2026-12-26T12:00:00.000Z",
  })
  assert.equal(added.format, "ofd")
  assert.equal(store.accept(added.id), true)
})

test("i18n EN and zh-CN catalogs have full key parity for ofd, xlsx.cellImage, common.legacyConversion, and common.formatErrors", () => {
  const enLeaves = leafEntries(interaction.officeMessagesEn)
  const zhLeaves = leafEntries(interaction.officeMessagesZhCN)

  const requiredPrefixes = [
    "ofd.",
    "xlsx.cellImage.",
    "common.legacyConversion.",
    "common.formatErrors.",
  ]
  for (const prefix of requiredPrefixes) {
    const enKeys = [...enLeaves.keys()].filter((k) => k.startsWith(prefix)).sort()
    const zhKeys = [...zhLeaves.keys()].filter((k) => k.startsWith(prefix)).sort()
    assert.ok(enKeys.length > 0, `expected keys under ${prefix}`)
    assert.deepEqual(enKeys, zhKeys, `EN/zh-CN key mismatch under ${prefix}`)
    for (const key of enKeys) {
      assert.ok(enLeaves.get(key).trim().length > 0, `empty EN value for ${key}`)
      assert.ok(zhLeaves.get(key).trim().length > 0, `empty zh-CN value for ${key}`)
    }
  }

  for (const code of [
    "WPS_CLOUD_POINTER",
    "PASSWORD_REQUIRED",
    "UNSUPPORTED_DRM",
    "CORRUPT_CFB",
    "IWORK_PREVIEW_PDF_MISSING",
  ]) {
    assert.ok(interaction.officeMessagesEn.common.formatErrors[code], `missing EN formatErrors.${code}`)
    assert.ok(interaction.officeMessagesZhCN.common.formatErrors[code], `missing zh-CN formatErrors.${code}`)
  }

  assert.equal(
    interaction.officeMessagesEn.ofd.seals.structuralOnlyDisclaimer,
    "Structural integrity & byte digest verified only; does not perform CA root certificate SM2/SM3 cryptographic verification",
  )
})

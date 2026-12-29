import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { resolve, dirname } from "node:path"
import { fileURLToPath, pathToFileURL } from "node:url"
import test from "node:test"
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs"
import {
  createOfdDocumentModel,
  decomposeCtm,
  exportOfdAsPdf,
  mmToPt,
  parseOfdBytes,
  rectMmToPx96,
  sha256Hex,
} from "../../packages/ofd-core/dist/index.js"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const corpusDir = resolve(repoRoot, "tests/wps-ofd-corpus")

const OFD_SAMPLES = [
  "ofd-einvoice-vat",
  "ofd-gov-redheader-sealed",
  "ofd-multipage-editable",
  "ofd-ctm-transform-stress",
]

function loadSample(id) {
  const bytes = new Uint8Array(readFileSync(resolve(corpusDir, "files", `${id}.ofd`)))
  const oracle = JSON.parse(readFileSync(resolve(corpusDir, "oracles", `${id}.json`), "utf8"))
  return { bytes, oracle }
}

test("G1 & G2: parse all 4 OFD corpus samples against analytical oracles", () => {
  for (const id of OFD_SAMPLES) {
    const { bytes, oracle } = loadSample(id)
    const doc = parseOfdBytes(bytes)

    assert.equal(doc.verificationLevel, "structural-only", `${id} verificationLevel`)
    assert.equal(doc.pages.length, oracle.pageCount, `${id} pageCount`)

    for (const op of oracle.pages) {
      const page = doc.pages[op.pageIndex]
      assert.ok(page, `${id} missing page ${op.pageIndex}`)
      assert.equal(page.widthMm, op.widthMm, `${id} p${op.pageIndex} widthMm`)
      assert.equal(page.heightMm, op.heightMm, `${id} p${op.pageIndex} heightMm`)
      for (const expectedText of op.texts) {
        assert.ok(
          page.texts.includes(expectedText),
          `${id} p${op.pageIndex} missing text "${expectedText}" in ${JSON.stringify(page.texts)}`,
        )
      }
      assert.equal(page.pathCount, op.pathCount, `${id} p${op.pageIndex} pathCount`)
      assert.equal(page.imageCount, op.imageCount, `${id} p${op.pageIndex} imageCount`)
      if (op.cgTransformCount !== undefined) {
        assert.equal(page.cgTransformCount, op.cgTransformCount, `${id} cgTransformCount`)
      }
      if (op.usesTemplateId !== undefined) {
        assert.equal(page.usesTemplateId, op.usesTemplateId, `${id} usesTemplateId`)
      }
    }

    if (oracle.customTags) {
      for (const [key, value] of Object.entries(oracle.customTags)) {
        assert.equal(doc.customTags[key], value, `${id} customTag ${key}`)
      }
    }

    if (oracle.outlines) {
      assert.deepEqual(
        doc.outlines.map((o) => o.title),
        oracle.outlines,
        `${id} outlines`,
      )
    }

    if (oracle.seals) {
      assert.equal(doc.seals.length, oracle.seals.length, `${id} seals.length`)
      oracle.seals.forEach((expectedSeal, idx) => {
        const seal = doc.seals[idx]
        assert.equal(seal.signId, expectedSeal.signId, `${id} signId`)
        assert.equal(seal.pictureType, expectedSeal.pictureType, `${id} pictureType`)
        assert.equal(seal.pageIndex, expectedSeal.pageIndex, `${id} seal pageIndex`)
        assert.deepEqual(seal.boundaryMm, expectedSeal.boundaryMm, `${id} seal boundaryMm`)
        assert.equal(seal.sealName, expectedSeal.sealName, `${id} sealName`)
        assert.equal(seal.verificationLevel, "structural-only", `${id} seal verificationLevel`)
        if (expectedSeal.pictureType === "png") {
          assert.ok(
            seal.pictureDataUrl?.startsWith("data:image/png;base64,"),
            `${id} expected PNG seal dataUrl`,
          )
        } else if (expectedSeal.pictureType === "ofd") {
          assert.ok(seal.nestedOfd, `${id} expected nested sub-OFD document`)
          assert.ok(seal.nestedOfd.pages.length >= 1, `${id} nested sub-OFD has pages`)
          assert.equal(seal.nestedOfd.recursionDepth, 1, `${id} nested depth tracked`)
        }
      })
    }

    if (oracle.expectedAnnotations) {
      assert.equal(doc.annotations.length, oracle.expectedAnnotations.length, `${id} annotations count`)
      oracle.expectedAnnotations.forEach((ea, idx) => {
        const annot = doc.annotations[idx]
        assert.equal(annot.id, ea.id)
        assert.equal(annot.type, ea.type)
        assert.equal(annot.pageIndex, ea.pageIndex)
        assert.equal(annot.remark, ea.remark)
      })
    }

    if (oracle.immutablePartSha256) {
      for (const [part, expectedHash] of Object.entries(oracle.immutablePartSha256)) {
        assert.equal(doc.immutablePartSha256[part], expectedHash, `${id} sha256 ${part}`)
        assert.equal(sha256Hex(doc.rawEntries[part]), expectedHash, `${id} rawEntries sha256 ${part}`)
      }
    }

    if (oracle.ctmChecks) {
      const allObjects = doc.pages[0].layers.flatMap((layer) => layer.objects)
      for (const check of oracle.ctmChecks) {
        const target = allObjects.find((obj) => obj.id === check.objectId)
        assert.ok(target, `${id} missing object ${check.objectId}`)
        assert.deepEqual([...target.ctm], check.ctm, `${id} object ${check.objectId} ctm`)
        if (check.expectedCanvasRectPx96) {
          const actualPx = rectMmToPx96(target.boundaryMm)
          for (const key of ["x", "y", "width", "height"]) {
            const delta = Math.abs(actualPx[key] - check.expectedCanvasRectPx96[key])
            assert.ok(delta <= 1.0, `${id} ${key} px96 error ${delta} > 1.0px`)
          }
        }
        if (check.rotationDeg !== undefined) {
          const dec = decomposeCtm(target.ctm)
          const deltaDeg = Math.abs(dec.rotationDeg - check.rotationDeg)
          assert.ok(deltaDeg <= 0.05, `${id} rotationDeg error ${deltaDeg}`)
        }
      }
    }
  }
})

test("G3: OfficeEditableSession<'ofd'> enforces conditional replace_ofd_text_object and review/reject/undo/redo", async () => {
  const { createOfdAgentSession } = await import(
    pathToFileURL(resolve(repoRoot, "packages/vue-ofd/dist/index.js")).href
  )

  // Signed e-invoice: MUST expose 8 tools (adds verify_ofd_seals; NO replace_ofd_text_object or merge_ofd_template)
  const signedSample = loadSample("ofd-einvoice-vat")
  const signedSession = createOfdAgentSession(signedSample.bytes, {
    documentId: "ofd-einvoice-vat",
    defaultMode: "review",
  })
  assert.equal(signedSession.format, "ofd")
  assert.equal(signedSession.isSigned, true)
  const signedTools = signedSession.getAgentTools().map((t) => t.name)
  assert.equal(signedTools.length, 8, "signed OFD must expose 8 tools")
  assert.equal(signedTools.includes("verify_ofd_seals"), true)
  assert.equal(signedTools.includes("replace_ofd_text_object"), false)
  assert.equal(signedTools.includes("merge_ofd_template"), false)

  const blockedEdit = await signedSession.applyAgentTransaction({
    calls: [
      {
        tool: "replace_ofd_text_object",
        args: { pageIndex: 0, objectId: "20", newText: "TAMPERED" },
      },
    ],
  }, { mode: "immediate" })
  assert.equal(blockedEdit.results[0].ok, false)

  const tagsRes = await signedSession.applyAgentTransaction({
    calls: [{ tool: "read_ofd_outline_and_tags", args: {} }],
  })
  assert.equal(tagsRes.results[0].ok, true)
  assert.equal(tagsRes.results[0].data.customTags.InvoiceNo, "26112000000000123456")

  // Unsigned multipage doc: MUST expose 10 tools (includes replace_ofd_text_object and merge_ofd_template)
  const unsignedSample = loadSample("ofd-multipage-editable")
  const unsignedSession = createOfdAgentSession(unsignedSample.bytes, {
    documentId: "ofd-multipage-editable",
    defaultMode: "review",
  })
  assert.equal(unsignedSession.isSigned, false)
  const unsignedTools = unsignedSession.getAgentTools().map((t) => t.name)
  assert.equal(unsignedTools.length, 10, "unsigned OFD must expose 10 tools")
  assert.equal(unsignedTools.includes("verify_ofd_seals"), true)
  assert.equal(unsignedTools.includes("replace_ofd_text_object"), true)
  assert.equal(unsignedTools.includes("merge_ofd_template"), true)

  // Review mode: reject proposal keeps document unchanged
  const rejectTxn = await unsignedSession.applyAgentTransaction({
    calls: [
      {
        tool: "add_ofd_comment",
        args: { pageIndex: 0, x: 10, y: 10, remark: "Should be rejected" },
      },
    ],
  }, { mode: "review" })
  assert.equal(rejectTxn.proposals.length, 1)
  assert.equal(unsignedSession.rejectProposal(rejectTxn.proposals[0].id), true)
  assert.equal(
    unsignedSession.model.document.annotations.some((a) => a.remark === "Should be rejected"),
    false,
  )

  // Review mode: accept -> undo -> redo
  const acceptTxn = await unsignedSession.applyAgentTransaction({
    calls: [
      {
        tool: "replace_ofd_text_object",
        args: { pageIndex: 0, objectId: "12", newText: "修改后条款：本项目交付周期为 15 个工作日。" },
      },
      {
        tool: "highlight_ofd_region",
        args: { pageIndex: 2, x: 20, y: 25, width: 60, height: 10, remark: "已确认结论" },
      },
    ],
  }, { mode: "review" })
  assert.equal(acceptTxn.proposals.length, 2)
  assert.equal(unsignedSession.acceptAllProposals(acceptTxn.batchId), 2)
  assert.ok(unsignedSession.model.document.pages[0].texts.some((t) => t.includes("15 个工作日")))

  assert.equal(unsignedSession.undo(), true) // undo highlight
  assert.equal(unsignedSession.undo(), true) // undo text edit
  assert.ok(unsignedSession.model.document.pages[0].texts.some((t) => t.includes("30 个工作日")))
  assert.equal(unsignedSession.redo(), true) // redo text edit
  assert.ok(unsignedSession.model.document.pages[0].texts.some((t) => t.includes("15 个工作日")))

  // Verify remaining tools execute cleanly in immediate mode + toBytes/saveToLocal/exportOfdAsPdf
  const pageTextRes = await unsignedSession.applyAgentTransaction({
    calls: [{ tool: "read_ofd_page_text", args: { pageIndex: 0 } }],
  }, { mode: "immediate" })
  assert.equal(pageTextRes.results[0].ok, true)
  assert.ok(pageTextRes.results[0].data.textObjects.length >= 2)

  const extraRes = await unsignedSession.applyAgentTransaction({
    calls: [
      { tool: "insert_ofd_freetext", args: { pageIndex: 0, x: 20, y: 120, width: 60, height: 10, text: "FreeText note" } },
      { tool: "place_ofd_stamp", args: { pageIndex: 0, x: 120, y: 120, width: 20, height: 20, dataUrl: "data:image/png;base64,iVBORw0KGgo=" } },
      { tool: "redact_ofd_region", args: { pageIndex: 2, x: 20, y: 25, width: 50, height: 10, remark: "Mask" } },
    ],
  }, { mode: "immediate" })
  assert.equal(extraRes.results.every((r) => r.ok), true)

  const saved = await unsignedSession.saveToLocal({ fileName: "edited.ofd", mode: "rewrite" })
  assert.equal(saved.method, "headless-noop")
  assert.ok(saved.byteLength > 0)
  const sessionPdf = unsignedSession.exportOfdAsPdf()
  assert.equal(String.fromCharCode(...sessionPdf.subarray(0, 5)), "%PDF-")

  signedSession.dispose()
  unsignedSession.dispose()
})

test("G4: incremental SHA-256 preservation, rewrite text/redaction export, and PDF export verified in pdfjs-dist", async () => {
  for (const id of OFD_SAMPLES) {
    const { bytes, oracle } = loadSample(id)
    const model = createOfdDocumentModel(bytes)
    model.addAnnotation({
      type: "Comment",
      pageIndex: 0,
      boundaryMm: { x: 12, y: 12, width: 45, height: 12 },
      remark: `Incremental note for ${id}`,
      creator: "Track3Verifier",
    })

    // Incremental export must preserve exact SHA-256 digests of every immutable part
    const incrementalBytes = model.exportBytes({ mode: "incremental" })
    const reloaded = parseOfdBytes(incrementalBytes)
    if (oracle.immutablePartSha256) {
      for (const [part, expectedHash] of Object.entries(oracle.immutablePartSha256)) {
        assert.equal(
          reloaded.immutablePartSha256[part],
          expectedHash,
          `${id} incremental save mutated immutable part ${part}`,
        )
      }
    }
    assert.ok(
      reloaded.annotations.some((a) => a.remark === `Incremental note for ${id}`),
      `${id} reloaded incremental annotation missing`,
    )

    // PDF export must open cleanly in pdfjs-dist with matching pageCount and mm->pt sizes
    const pdfBytes = exportOfdAsPdf(reloaded)
    assert.ok(pdfBytes.byteLength > 200, `${id} PDF output unexpectedly small`)
    assert.equal(String.fromCharCode(...pdfBytes.subarray(0, 5)), "%PDF-", `${id} PDF magic header`)

    // DEF-W1b: never pair unembedded /STSong-Light with /Identity-H (causes ASCII->wrong CIDs like QUPP...)
    const pdfLatin1 = Buffer.from(pdfBytes).toString("latin1")
    if (pdfLatin1.includes("/BaseFont /STSong-Light")) {
      assert.equal(
        pdfLatin1.includes("/Encoding /Identity-H"),
        false,
        `${id} must NOT pair unembedded /STSong-Light with /Identity-H`,
      )
      assert.equal(
        pdfLatin1.includes("/Encoding /UniGB-UTF16-H"),
        true,
        `${id} must use predefined /Encoding /UniGB-UTF16-H for CJK`,
      )
    }
    if (id === "ofd-einvoice-vat") {
      assert.equal(
        pdfLatin1.includes("(26112000000000123456) Tj"),
        true,
        "e-invoice number must be emitted on Helvetica /F1 stream",
      )
      assert.equal(
        pdfLatin1.includes("(\\24510600.00) Tj"),
        true,
        "e-invoice ¥10600.00 must be emitted on Helvetica /F1 WinAnsiEncoding stream",
      )
    }

    const cMapUrl = `${resolve(repoRoot, "node_modules/pdfjs-dist/cmaps").replaceAll("\\", "/")}/`
    const loadingTask = pdfjs.getDocument({ data: pdfBytes.slice(), verbosity: 0, cMapUrl, cMapPacked: true })
    const pdfDoc = await loadingTask.promise
    try {
      assert.equal(pdfDoc.numPages, oracle.pageCount, `${id} PDF pageCount`)
      for (const op of oracle.pages) {
        const pdfPage = await pdfDoc.getPage(op.pageIndex + 1)
        const vp = pdfPage.getViewport({ scale: 1 })
        assert.ok(
          Math.abs(vp.width - mmToPt(op.widthMm)) <= 0.5,
          `${id} p${op.pageIndex} PDF widthPt mismatch`,
        )
        assert.ok(
          Math.abs(vp.height - mmToPt(op.heightMm)) <= 0.5,
          `${id} p${op.pageIndex} PDF heightPt mismatch`,
        )

        // DEF-W1: verify extracted PDF text preserves exact CJK/Unicode characters (0 `?` corruption)
        const textContent = await pdfPage.getTextContent()
        const joinedText = textContent.items
          .map((item) => ("str" in item ? item.str : ""))
          .join("")
        assert.equal(
          joinedText.includes("?"),
          false,
          `${id} p${op.pageIndex} PDF text contains '?' replacement corruption: ${joinedText}`,
        )
        for (const expectedText of op.texts) {
          const compactExpected = expectedText.replace(/\s+/gu, "")
          const compactActual = joinedText.replace(/\s+/gu, "")
          if (compactExpected.length > 0) {
            assert.ok(
              compactActual.includes(compactExpected),
              `${id} p${op.pageIndex} PDF missing expected Unicode text "${expectedText}" in "${joinedText}"`,
            )
          }
        }
      }
    } finally {
      await loadingTask.destroy()
    }
  }

  // Rewrite mode on unsigned document persists text edit & physical redaction
  const editable = loadSample("ofd-multipage-editable")
  const rwModel = createOfdDocumentModel(editable.bytes)
  assert.equal(rwModel.replaceTextObject(0, "12", "修订条款：交付周期为 10 个工作日。"), true)
  rwModel.redactRegion(1, { x: 20, y: 25, width: 170, height: 12 }, { remark: "Sensitive" })
  const rwBytes = rwModel.exportBytes({ mode: "rewrite" })
  const rwDoc = parseOfdBytes(rwBytes)
  assert.ok(rwDoc.pages[0].texts.some((t) => t.includes("10 个工作日")))
  assert.equal(
    rwDoc.pages[1].texts.some((t) => t.includes("贝塞尔矢量图形演示")),
    false,
    "redacted TextObject must be physically removed on rewrite export",
  )
})

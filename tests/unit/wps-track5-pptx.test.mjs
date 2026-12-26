import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import test, { after } from "node:test"

import { GlobalRegistrator } from "@happy-dom/global-registrator"

GlobalRegistrator.register({ url: "http://localhost/" })

after(() => {
  GlobalRegistrator.unregister()
})

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
)
const { strFromU8, strToU8, unzipSync, zipSync } = await import(
  new URL(`file://${requireFromPptxCore.resolve("fflate")}`).href
)

const {
  emuToPt,
  exportPptxDeckBytes,
  loadPptxPresentation,
  parseEditablePptxDeck,
} = await import("../../packages/pptx-core/dist/editor.js")

const {
  usePptxAgentSession,
  usePptxEditor,
} = await import("../../packages/vue-pptx/dist/index.js")

const CORPUS_DIR = new URL("../wps-ofd-corpus/files/", import.meta.url)
const ORACLE_DIR = new URL("../wps-ofd-corpus/oracles/", import.meta.url)

function readCorpusBytes(fileName) {
  return new Uint8Array(readFileSync(new URL(fileName, CORPUS_DIR)))
}

function readOracle(id) {
  return JSON.parse(readFileSync(new URL(`${id}.json`, ORACLE_DIR), "utf8"))
}

function isZipPkMagic(bytes) {
  return (
    bytes.byteLength >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  )
}

function normalizeText(text) {
  return String(text ?? "")
    .replace(/\r\n/gu, "\n")
    .replace(/\r/gu, "\n")
    .replace(/\s+/gu, " ")
    .trim()
}

function elementText(el) {
  if (!el) return ""
  if (el.type === "textbox" || el.type === "shape") {
    return (el.paragraphs ?? [])
      .map((p) => (p.runs ?? []).map((r) => r.text).join(""))
      .join("\n")
  }
  if (el.type === "table") {
    return (el.rows ?? [])
      .flatMap((row) => row.map((cell) => cell.text ?? ""))
      .join(" ")
  }
  return ""
}

function boxToPt(box) {
  return {
    leftPt: emuToPt(box.x),
    topPt: emuToPt(box.y),
    widthPt: emuToPt(box.width),
    heightPt: emuToPt(box.height),
  }
}

function computeIoU(a, b) {
  const x1 = Math.max(a.leftPt, b.leftPt)
  const y1 = Math.max(a.topPt, b.topPt)
  const x2 = Math.min(a.leftPt + a.widthPt, b.leftPt + b.widthPt)
  const y2 = Math.min(a.topPt + a.heightPt, b.topPt + b.heightPt)
  const interW = Math.max(0, x2 - x1)
  const interH = Math.max(0, y2 - y1)
  const inter = interW * interH
  const areaA = Math.max(0, a.widthPt) * Math.max(0, a.heightPt)
  const areaB = Math.max(0, b.widthPt) * Math.max(0, b.heightPt)
  const union = areaA + areaB - inter
  if (union <= 0) return inter === 0 ? 1 : 0
  return inter / union
}

function extractTimingBlock(xml) {
  const start = xml.indexOf("<p:timing")
  if (start < 0) return undefined
  const end = xml.indexOf("</p:timing>", start)
  if (end < 0) return undefined
  return xml.slice(start, end + "</p:timing>".length)
}

function countSlideImages(slide) {
  return slide.elements.filter((el) => el.type === "image").length
}

function findBestShapeIoU(actualElements, expectedShape) {
  let best = 0
  for (const el of actualElements) {
    const iou = computeIoU(boxToPt(el.box), expectedShape)
    if (iou > best) best = iou
  }
  return best
}

function verifyOracleSlideGeometryAndText(deck, oracle, label) {
  assert.equal(deck.slides.length, oracle.slideCount, `${label}: slideCount mismatch`)
  const actualW = emuToPt(deck.widthEmu)
  const actualH = emuToPt(deck.heightEmu)
  assert.ok(
    Math.abs(actualW - oracle.slideSizePt.width) <= 0.5,
    `${label}: widthPt ${actualW} vs oracle ${oracle.slideSizePt.width}`,
  )
  assert.ok(
    Math.abs(actualH - oracle.slideSizePt.height) <= 0.5,
    `${label}: heightPt ${actualH} vs oracle ${oracle.slideSizePt.height}`,
  )

  if (!Array.isArray(oracle.slides)) return

  for (const expectedSlide of oracle.slides) {
    const slide = deck.slides[expectedSlide.index]
    assert.ok(slide, `${label}: missing slide ${expectedSlide.index}`)
    assert.equal(
      countSlideImages(slide),
      expectedSlide.imageCount,
      `${label}: slide ${expectedSlide.index} imageCount mismatch`,
    )

    const slideAllText = normalizeText(slide.elements.map(elementText).join(" "))
    for (const expectedShape of expectedSlide.shapes ?? []) {
      const iou = findBestShapeIoU(slide.elements, expectedShape)
      assert.ok(
        iou >= 0.85,
        `${label}: slide ${expectedSlide.index} shape "${expectedShape.name}" IoU=${iou.toFixed(4)} < 0.85`,
      )
      const expectedText = normalizeText(expectedShape.text)
      if (expectedText) {
        assert.ok(
          slideAllText.includes(expectedText),
          `${label}: slide ${expectedSlide.index} missing text "${expectedText}" (got "${slideAllText}")`,
        )
      }
    }
  }
}

async function verifyG3SessionAndG4Reload({
  bytes,
  fileName,
  expectedSourceFormat,
  expectedConverted,
  editSlideIndex,
  editMarker,
  checkTimingPreservedSlide1 = false,
}) {
  const editor = usePptxEditor({ fileName })
  const session = usePptxAgentSession(editor, { defaultMode: "review", defaultAuthor: "track5-agent" })

  await editor.loadFromSource(bytes, { fileName })

  // G3: unified session metadata
  assert.equal(session.sourceFormat, expectedSourceFormat, `${fileName}: session.sourceFormat`)
  assert.equal(session.defaultExportFormat, "pptx", `${fileName}: session.defaultExportFormat`)
  assert.equal(session.isConvertedFromLegacy, expectedConverted, `${fileName}: session.isConvertedFromLegacy`)

  const state = session.getState()
  assert.equal(state.format, "pptx")
  assert.equal(state.sourceFormat, expectedSourceFormat)
  assert.equal(state.defaultExportFormat, "pptx")
  assert.equal(state.isConvertedFromLegacy, expectedConverted)

  const targetSlide = editor.deck.value.slides[editSlideIndex]
  assert.ok(targetSlide, `${fileName}: edit slide ${editSlideIndex} exists`)
  const targetEl = targetSlide.elements.find((el) => el.type === "textbox" || el.type === "shape")
  assert.ok(targetEl, `${fileName}: target editable text element exists`)
  const originalText = elementText(targetEl)
  const updatedText = `${originalText} [${editMarker}]`.trim()

  // G3: review proposal -> reject -> restore
  const reviewTxn = await session.applyAgentTransaction({
    description: `Append marker on slide ${editSlideIndex + 1}`,
    calls: [{
      tool: "update_element_text",
      args: { elementId: targetEl.id, text: updatedText },
    }],
  }, { mode: "review" })
  assert.equal(reviewTxn.applied, true)
  assert.equal(reviewTxn.proposals.length, 1)
  assert.equal(session.pendingProposals.value.length, 1)
  assert.equal(elementText(editor.deck.value.slides[editSlideIndex].elements.find((e) => e.id === targetEl.id)), updatedText)

  assert.equal(session.rejectProposal(reviewTxn.proposals[0].id), true)
  assert.equal(session.pendingProposals.value.length, 0)
  assert.equal(
    normalizeText(elementText(editor.deck.value.slides[editSlideIndex].elements.find((e) => e.id === targetEl.id))),
    normalizeText(originalText),
    `${fileName}: rejectProposal must restore original text`,
  )

  // G3: redo restores rejected edit, undo reverts it, redo reapplies it (or immediate edit)
  const editTxn = await session.applyAgentTransaction({
    description: `Apply final marker on slide ${editSlideIndex + 1}`,
    calls: [{
      tool: "update_element_text",
      args: { elementId: targetEl.id, text: updatedText },
    }],
  }, { mode: "immediate" })
  assert.equal(editTxn.applied, true)
  assert.equal(editor.canUndo.value, true)
  assert.equal(editor.undo(), true)
  assert.equal(
    normalizeText(elementText(editor.deck.value.slides[editSlideIndex].elements.find((e) => e.id === targetEl.id))),
    normalizeText(originalText),
  )
  assert.equal(editor.redo(), true)
  assert.equal(
    normalizeText(elementText(editor.deck.value.slides[editSlideIndex].elements.find((e) => e.id === targetEl.id))),
    normalizeText(updatedText),
  )

  // G4: export standard .pptx ZIP (`PK\x03\x04`) and reload in isolated parser
  const exported = await session.toBytes({ mode: "preserve" })
  assert.ok(isZipPkMagic(exported), `${fileName}: exported bytes must start with PK\\x03\\x04`)

  const reloaded = parseEditablePptxDeck(exported)
  assert.equal(reloaded.slides.length, editor.deck.value.slides.length, `${fileName}: reloaded slideCount`)
  const reloadedText = normalizeText(reloaded.slides[editSlideIndex].elements.map(elementText).join(" "))
  assert.ok(reloadedText.includes(editMarker), `${fileName}: exported .pptx reload must persist edit marker`)

  if (checkTimingPreservedSlide1) {
    const srcZip = unzipSync(bytes)
    const outZip = unzipSync(exported)
    const srcSlide1 = strFromU8(srcZip["ppt/slides/slide1.xml"])
    const outSlide1 = strFromU8(outZip["ppt/slides/slide1.xml"])
    const srcTiming = extractTimingBlock(srcSlide1)
    const outTiming = extractTimingBlock(outSlide1)
    assert.ok(srcTiming, "source slide1.xml must contain <p:timing>")
    assert.equal(outTiming, srcTiming, "untouched slide1 <p:timing> must be preserved byte-for-byte")
    assert.equal(outSlide1, srcSlide1, "untouched slide1.xml must be preserved byte-for-byte")
  }

  return { exported, reloaded }
}

test("Track 5 [1/5] wps-pptx-kso-smartlayout.pptx: G1-G4 oracle & byte-level <p:timing> preservation", async () => {
  const fileName = "wps-pptx-kso-smartlayout.pptx"
  const bytes = readCorpusBytes(fileName)
  const oracle = readOracle("wps-pptx-kso-smartlayout")

  const loaded = await loadPptxPresentation(bytes, { fileName })
  assert.equal(loaded.sourceFormat, "pptx")
  assert.equal(loaded.defaultExportFormat, "pptx")
  assert.equal(loaded.isConvertedFromLegacy, false)

  // G1 & G2
  verifyOracleSlideGeometryAndText(loaded.deck, oracle, fileName)
  assert.ok(loaded.deck.slides[0].rawTimingXml?.includes("<p:timing"), "slide 1 rawTimingXml captured")

  // G3 & G4: edit slide 2 (untouched slide 1 keeps exact byte-level <p:timing>)
  const { exported, reloaded } = await verifyG3SessionAndG4Reload({
    bytes,
    fileName,
    expectedSourceFormat: "pptx",
    expectedConverted: false,
    editSlideIndex: 1,
    editMarker: "TRACK5-WPS-PPTX-OK",
    checkTimingPreservedSlide1: true,
  })
  const outZip = unzipSync(exported)
  assert.ok(outZip["ppt/media/diagram.png"], "embedded PNG preserved in exported pptx")
  assert.equal(countSlideImages(reloaded.slides[2]), 1, "slide 3 image preserved on reload")
})

test("Track 5 [2/5] legacy-wps-roadmap.dps: G1-G4 [MS-PPT] CFB parse, IoU>=0.85, BLIP PNG & export", async () => {
  const fileName = "legacy-wps-roadmap.dps"
  const bytes = readCorpusBytes(fileName)
  const oracle = readOracle("legacy-wps-roadmap")

  const loaded = await loadPptxPresentation(bytes, { fileName })
  assert.equal(loaded.sourceFormat, "dps")
  assert.equal(loaded.defaultExportFormat, "pptx")
  assert.equal(loaded.isConvertedFromLegacy, true)
  assert.ok(loaded.pptxBytes && isZipPkMagic(loaded.pptxBytes), "starter .pptx bytes generated")

  // G1 & G2
  verifyOracleSlideGeometryAndText(loaded.deck, oracle, fileName)
  const imgEl = loaded.deck.slides[2].elements.find((e) => e.type === "image")
  assert.ok(imgEl && imgEl.bytes && imgEl.bytes[0] === 0x89 && imgEl.bytes[1] === 0x50, "extracted BLIP is PNG")

  // Verify starter .pptx round-trips cleanly
  const starterReload = parseEditablePptxDeck(loaded.pptxBytes)
  assert.equal(starterReload.slides.length, 3)
  assert.equal(countSlideImages(starterReload.slides[2]), 1)

  // G3 & G4
  const { reloaded } = await verifyG3SessionAndG4Reload({
    bytes,
    fileName,
    expectedSourceFormat: "dps",
    expectedConverted: true,
    editSlideIndex: 0,
    editMarker: "TRACK5-DPS-OK",
  })
  assert.equal(countSlideImages(reloaded.slides[2]), 1, "slide 3 PNG preserved after edit & reload")
})

test("Track 5 [3/5] legacy-wps-pitch.dpt: G1-G4 [MS-PPT] template parse, IoU>=0.85, roundRect & export", async () => {
  const fileName = "legacy-wps-pitch.dpt"
  const bytes = readCorpusBytes(fileName)
  const oracle = readOracle("legacy-wps-pitch")

  const loaded = await loadPptxPresentation(bytes, { fileName })
  assert.equal(loaded.sourceFormat, "dpt")
  assert.equal(loaded.defaultExportFormat, "pptx")
  assert.equal(loaded.isConvertedFromLegacy, true)
  assert.ok(loaded.pptxBytes && isZipPkMagic(loaded.pptxBytes))

  // G1 & G2
  verifyOracleSlideGeometryAndText(loaded.deck, oracle, fileName)
  const firstShape = loaded.deck.slides[0].elements[0]
  assert.equal(firstShape.type, "shape")
  assert.equal(firstShape.preset, "roundRect")
  assert.equal(firstShape.style.textAlign, "center")

  // G3 & G4
  await verifyG3SessionAndG4Reload({
    bytes,
    fileName,
    expectedSourceFormat: "dpt",
    expectedConverted: true,
    editSlideIndex: 1,
    editMarker: "TRACK5-DPT-OK",
  })
})

test("Track 5 [4/5] legacy-ms-powerpoint97.ppt: G1-G4 PowerPoint 97-2003 parse, image & export", async () => {
  const fileName = "legacy-ms-powerpoint97.ppt"
  const bytes = readCorpusBytes(fileName)
  const oracle = readOracle("legacy-ms-powerpoint97")

  const loaded = await loadPptxPresentation(bytes, { fileName })
  assert.equal(loaded.sourceFormat, "ppt")
  assert.equal(loaded.defaultExportFormat, "pptx")
  assert.equal(loaded.isConvertedFromLegacy, true)
  assert.ok(loaded.pptxBytes && isZipPkMagic(loaded.pptxBytes))

  // G1 & G2
  verifyOracleSlideGeometryAndText(loaded.deck, oracle, fileName)
  const slide1Text = normalizeText(loaded.deck.slides[0].elements.map(elementText).join(" "))
  assert.ok(slide1Text.includes("Microsoft PowerPoint 97-2003"), `slide 1 text: ${slide1Text}`)
  assert.equal(countSlideImages(loaded.deck.slides[1]), 1, "slide 2 embedded image extracted")

  // G3 & G4
  const { reloaded } = await verifyG3SessionAndG4Reload({
    bytes,
    fileName,
    expectedSourceFormat: "ppt",
    expectedConverted: true,
    editSlideIndex: 0,
    editMarker: "TRACK5-PPT97-OK",
  })
  assert.equal(countSlideImages(reloaded.slides[1]), 1, "slide 2 image preserved after export & reload")
})

test("Track 5 [5/5] odf-presentation-deck.odp: G1-G4 ODF parse, text/image, units & export", async () => {
  const fileName = "odf-presentation-deck.odp"
  const bytes = readCorpusBytes(fileName)
  const oracle = readOracle("odf-presentation-deck")

  const loaded = await loadPptxPresentation(bytes, { fileName })
  assert.equal(loaded.sourceFormat, "odp")
  assert.equal(loaded.defaultExportFormat, "pptx")
  assert.equal(loaded.isConvertedFromLegacy, true)
  assert.ok(loaded.pptxBytes && isZipPkMagic(loaded.pptxBytes))

  // G1 & G2
  verifyOracleSlideGeometryAndText(loaded.deck, oracle, fileName)
  const s1Text = normalizeText(loaded.deck.slides[0].elements.map(elementText).join(" "))
  const s2Text = normalizeText(loaded.deck.slides[1].elements.map(elementText).join(" "))
  assert.ok(s1Text.includes("信创开放演示文稿样本"), `slide 1 text: ${s1Text}`)
  assert.ok(s2Text.includes("图文混排"), `slide 2 text: ${s2Text}`)
  assert.equal(countSlideImages(loaded.deck.slides[1]), 1, "slide 2 image extracted from ODF ZIP")

  // G3 & G4
  const { reloaded } = await verifyG3SessionAndG4Reload({
    bytes,
    fileName,
    expectedSourceFormat: "odp",
    expectedConverted: true,
    editSlideIndex: 0,
    editMarker: "TRACK5-ODP-OK",
  })
  assert.equal(countSlideImages(reloaded.slides[1]), 1, "slide 2 image preserved after export & reload")
})

test("Track 5 edge cases: ODF table/units/path-traversal, truncated MS-PPT, and non-PPTX rejection", async () => {
  // 1. ODF with table, mixed units (cm/mm/pt/in), custom-shape, repeat DoS cap, and ../ traversal attempt
  const contentXml = `<?xml version="1.0" encoding="UTF-8"?>
<office:document-content
  xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0"
  xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0"
  xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0"
  xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0"
  xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"
  xmlns:xlink="http://www.w3.org/1999/xlink">
  <office:body><office:presentation>
    <draw:page draw:name="P1">
      <draw:frame draw:name="Tbl" svg:x="2cm" svg:y="20mm" svg:width="200pt" svg:height="2in">
        <table:table>
          <table:table-column table:number-columns-repeated="2"/>
          <table:table-row>
            <table:table-cell><text:p>H1</text:p></table:table-cell>
            <table:table-cell><text:p>H2</text:p></table:table-cell>
          </table:table-row>
          <table:table-row table:number-rows-repeated="1000000">
            <table:table-cell><text:p>R</text:p></table:table-cell>
            <table:table-cell><text:p>V</text:p></table:table-cell>
          </table:table-row>
        </table:table>
      </draw:frame>
      <draw:custom-shape draw:name="Card" svg:x="1in" svg:y="3in" svg:width="2in" svg:height="1in">
        <draw:enhanced-geometry draw:type="round-rectangle"/>
        <text:p>Hello ODF</text:p>
      </draw:custom-shape>
      <draw:frame draw:name="EvilImg" svg:x="0in" svg:y="0in" svg:width="1in" svg:height="1in">
        <draw:image xlink:href="../secret.png"/>
      </draw:frame>
    </draw:page>
  </office:presentation></office:body>
</office:document-content>`
  const odpBytes = zipSync({
    mimetype: strToU8("application/vnd.oasis.opendocument.presentation"),
    "content.xml": strToU8(contentXml),
  })
  const loadedOdp = await loadPptxPresentation(odpBytes, { fileName: "synthetic.odp" })
  assert.equal(loadedOdp.deck.slides.length, 1)
  const tbl = loadedOdp.deck.slides[0].elements.find((e) => e.type === "table")
  assert.ok(tbl, "table parsed")
  assert.ok(tbl.rows.length <= 200, `row repeat cap enforced (${tbl.rows.length})`)
  assert.equal(tbl.rows[0][0].text, "H1")
  assert.ok(loadedOdp.warnings.some((w) => w.includes("unsafe ODF media path")), "traversal rejected")
  const shape = loadedOdp.deck.slides[0].elements.find((e) => e.type === "shape")
  assert.ok(shape && shape.preset === "roundRect")
  const reloadedOdp = parseEditablePptxDeck(exportPptxDeckBytes(loadedOdp.deck, { mode: "rewrite" }))
  assert.ok(reloadedOdp.slides[0].elements.some((e) => e.type === "table"))

  // 2. Truncated OLE2 CFB header fails cleanly with CORRUPT_CFB (no crash/hang)
  const truncatedOle = readCorpusBytes("legacy-ms-powerpoint97.ppt").slice(0, 600)
  await assert.rejects(
    () => loadPptxPresentation(truncatedOle, { fileName: "truncated.ppt" }),
    (err) => err && (err.code === "CORRUPT_CFB" || err.code === "INVALID_SOURCE"),
    "truncated MS-PPT must fail cleanly with CORRUPT_CFB or INVALID_SOURCE",
  )

  // 3. Non-PPTX input rejected cleanly
  await assert.rejects(
    () => loadPptxPresentation(new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]), { fileName: "fake.pptx" }),
    /Expected a presentation file|UNSUPPORTED|INVALID_SOURCE/i,
  )
})

import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import test from "node:test"

import { importFromDemo } from "../component/vue-test-renderer.mjs"

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
)
const { strFromU8, unzipSync } = await import(
  new URL(`file://${requireFromPptxCore.resolve("fflate")}`).href
)

const {
  PPTX_AGENT_TOOLS,
  PptxOpLog,
  auditPptxDeckLayout,
  auditPptxSlideLayout,
  createBlankPptxDeck,
  createChartElement,
  createShapeElement,
  createTableElement,
  createTextboxElement,
  editorElementToObjectKey,
  executePptxAgentToolCall,
  exportPptxDeckBytes,
  getElementPlainText,
  parseEditablePptxDeck,
  pxToEmu,
  resolveEditorElementByLocator,
  runPptxTransaction,
  runSafeLayoutScript,
} = await importFromDemo("@arcships/pptx-core/editor")

const rootExports = await importFromDemo("@arcships/pptx-core")

test("pptx-core/editor subpath and root re-exports are pure and free of eval/DOM", () => {
  assert.equal(typeof rootExports.createBlankPptxDeck, "function")
  assert.equal(typeof rootExports.parseEditablePptxDeck, "function")
  assert.equal(typeof rootExports.exportPptxDeckBytes, "function")
  assert.equal(typeof rootExports.runSafeLayoutScript, "function")
  assert.equal(typeof rootExports.auditPptxDeckLayout, "function")

  const editorBundle = readFileSync(
    new URL("../../packages/pptx-core/dist/editor.js", import.meta.url),
    "utf8",
  )
  assert.doesNotMatch(editorBundle, /\beval\s*\(/)
  assert.doesNotMatch(editorBundle, /\bnew\s+Function\s*\(/)
  assert.doesNotMatch(editorBundle, /\b(?:window|document|DOMParser|Worker)\b/)
  assert.doesNotMatch(editorBundle, /@aiden0z\/pptx-renderer/)

  const rootBundle = readFileSync(
    new URL("../../packages/pptx-core/dist/index.js", import.meta.url),
    "utf8",
  )
  assert.doesNotMatch(rootBundle, /\beval\s*\(/)
  assert.doesNotMatch(rootBundle, /\bnew\s+Function\s*\(/)
  assert.doesNotMatch(rootBundle, /\b(?:window|document|DOMParser|Worker)\b/)
  assert.doesNotMatch(rootBundle, /@aiden0z\/pptx-renderer/)
})

test("1. create blank multi-slide deck (textbox, shape, table, chart) -> export -> re-parse round-trip", () => {
  const deck = createBlankPptxDeck({
    title: "Q4 Review",
    slideCount: 2,
  })
  assert.equal(deck.slides.length, 2)
  assert.equal(deck.hasSourceArchive, false)

  const slide1 = deck.slides[0]
  const slide2 = deck.slides[1]
  const opLog = new PptxOpLog()

  const titleEl = createTextboxElement(slide1, {
    role: "title",
    text: "Quarterly Performance",
    fontSize: 36,
    bold: true,
    color: "111827",
    box: { x: pxToEmu(64), y: pxToEmu(48), width: pxToEmu(800), height: pxToEmu(80) },
  })
  const badgeEl = createShapeElement(slide1, {
    preset: "roundRect",
    text: "FY2026",
    box: { x: pxToEmu(64), y: pxToEmu(150), width: pxToEmu(160), height: pxToEmu(48) },
    style: {
      fill: { type: "solid", color: "2563EB" },
      cornerRadius: 0.2,
    },
  })
  const tableEl = createTableElement(slide2, {
    box: { x: pxToEmu(64), y: pxToEmu(64), width: pxToEmu(520), height: pxToEmu(220) },
    rows: [
      ["Region", "Q3", "Q4"],
      ["North", "120", "145"],
      ["APAC", "98", "131"],
    ],
  })
  const chartEl = createChartElement(slide2, {
    box: { x: pxToEmu(620), y: pxToEmu(64), width: pxToEmu(560), height: pxToEmu(360) },
    data: {
      kind: "column",
      title: "Revenue by Quarter",
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Actual", values: [80, 95, 110, 140], color: "2563EB" },
        { name: "Target", values: [75, 90, 105, 130], color: "10B981" },
      ],
    },
  })

  runPptxTransaction(deck, [
    { type: "add_element", slideId: slide1.id, element: titleEl },
    { type: "add_element", slideId: slide1.id, element: badgeEl },
    { type: "set_speaker_notes", slideId: slide1.id, notes: "Open with revenue momentum." },
    { type: "add_element", slideId: slide2.id, element: tableEl },
    { type: "add_element", slideId: slide2.id, element: chartEl },
  ], { opLog, author: "test" })

  // Verify durable object key & locator resolution
  const key = editorElementToObjectKey(slide1, titleEl)
  assert.equal(key, "ppt/slides/slide1.xml|slide|shape:" + titleEl.shapeId)
  const resolved = resolveEditorElementByLocator(deck, {
    kind: "object",
    slide: { slideId: slide1.id, index: 0 },
    object: {
      objectKey: key,
      shapeId: titleEl.shapeId,
      source: "slide",
      groupPath: [],
    },
  })
  assert.equal(resolved?.element?.id, titleEl.id)

  const bytes = exportPptxDeckBytes(deck, { mode: "rewrite" })
  assert.ok(bytes instanceof Uint8Array && bytes.byteLength > 1000)

  // Validate OOXML ZIP structure
  const parts = unzipSync(bytes)
  const names = Object.keys(parts)
  for (const required of [
    "[Content_Types].xml",
    "_rels/.rels",
    "ppt/presentation.xml",
    "ppt/_rels/presentation.xml.rels",
    "ppt/theme/theme1.xml",
    "ppt/slideMasters/slideMaster1.xml",
    "ppt/slideLayouts/slideLayout1.xml",
    "ppt/slides/slide1.xml",
    "ppt/slides/slide2.xml",
    "ppt/charts/chart1.xml",
    "ppt/notesSlides/notesSlide1.xml",
  ]) {
    assert.ok(names.includes(required), `Missing ZIP entry: ${required}`)
  }

  // Verify XML well-formed basics
  const ctXml = strFromU8(parts["[Content_Types].xml"])
  assert.match(ctXml, /slide1\.xml/u)
  assert.match(ctXml, /chart1\.xml/u)
  assert.match(ctXml, /notesSlide1\.xml/u)

  // Re-parse exported bytes
  const reparsed = parseEditablePptxDeck(bytes)
  assert.equal(reparsed.hasSourceArchive, true)
  assert.equal(reparsed.title, "Q4 Review")
  assert.equal(reparsed.slides.length, 2)
  assert.equal(reparsed.slides[0].speakerNotes, "Open with revenue momentum.")

  const s1Title = reparsed.slides[0].elements.find((e) => e.type === "textbox")
  const s1Shape = reparsed.slides[0].elements.find((e) => e.type === "shape")
  assert.ok(s1Title && s1Shape)
  assert.equal(getElementPlainText(s1Title), "Quarterly Performance")
  assert.equal(getElementPlainText(s1Shape), "FY2026")
  assert.equal(s1Shape.preset, "roundRect")

  const s2Table = reparsed.slides[1].elements.find((e) => e.type === "table")
  const s2Chart = reparsed.slides[1].elements.find((e) => e.type === "chart")
  assert.ok(s2Table && s2Chart)
  assert.equal(s2Table.rows.length, 3)
  assert.equal(s2Table.rows[1][0].text, "North")
  assert.equal(s2Table.rows[2][2].text, "131")
  assert.equal(s2Chart.data.kind, "column")
  assert.equal(s2Chart.data.title, "Revenue by Quarter")
  assert.deepEqual(s2Chart.data.categories, ["Q1", "Q2", "Q3", "Q4"])
  assert.deepEqual(s2Chart.data.series[0].values, [80, 95, 110, 140])
})

test("2. preserve-mode export keeps untouched slides byte-for-byte & preserves <p:timing> verbatim", () => {
  const fixtureBytes = new Uint8Array(readFileSync(
    new URL("../fixtures/pptx/playback/entrance-exit-fade.pptx", import.meta.url),
  ))
  const origParts = unzipSync(fixtureBytes)
  const deck = parseEditablePptxDeck(fixtureBytes)
  assert.equal(deck.hasSourceArchive, true)
  assert.ok(deck.slides.length >= 2)

  // Find first slide that has <p:timing> and at least one editable textbox/shape
  const targetSlide = deck.slides.find((s) => s.rawTimingXml && s.elements.some((e) => e.type === "textbox" || e.type === "shape"))
  assert.ok(targetSlide, "Fixture must contain a slide with <p:timing> and an editable shape")

  const targetEl = targetSlide.elements.find((e) => e.type === "textbox" || e.type === "shape")
  assert.ok(targetEl)
  const origTiming = targetSlide.rawTimingXml
  const origX = targetEl.box.x

  // Modify one element's text and geometry on the animated slide
  const res = runPptxTransaction(deck, [
    { type: "update_element_text", elementId: targetEl.id, text: "Updated Animated Title" },
    { type: "update_element_geometry", elementId: targetEl.id, box: { x: origX + pxToEmu(24) } },
  ])
  assert.equal(res.ok, true)
  assert.deepEqual(res.dirtySlideIds, [targetSlide.id])

  const exportedBytes = exportPptxDeckBytes(deck, { mode: "preserve" })
  const nextParts = unzipSync(exportedBytes)

  // Every untouched slide must be byte-for-byte identical!
  let untouchedCount = 0
  for (const slide of deck.slides) {
    if (slide.id === targetSlide.id) continue
    assert.deepEqual(
      nextParts[slide.partPath],
      origParts[slide.partPath],
      `Untouched slide ${slide.partPath} must be byte-for-byte identical`,
    )
    untouchedCount += 1
  }
  assert.ok(untouchedCount >= 10, `Expected at least 10 untouched slides, got ${untouchedCount}`)

  // Untouched theme/master/layout parts must also be byte-for-byte identical
  for (const path of [...deck.archive.slideMasterPaths, ...deck.archive.slideLayoutPaths, ...deck.archive.themePaths]) {
    assert.deepEqual(nextParts[path], origParts[path], `Untouched part ${path} must be byte-for-byte identical`)
  }

  // Modified slide must preserve <p:timing> verbatim AND contain the updated text/geometry
  const patchedXml = strFromU8(nextParts[targetSlide.partPath])
  assert.ok(patchedXml.includes(origTiming), "Modified slide must preserve <p:timing> block verbatim")
  assert.match(patchedXml, /Updated Animated Title/u)
  assert.match(patchedXml, new RegExp(`x="${Math.round(origX + pxToEmu(24))}"`))

  // Re-parse exported archive to verify structural validity
  const reparsed = parseEditablePptxDeck(exportedBytes)
  const reSlide = reparsed.slides.find((s) => s.partPath === targetSlide.partPath)
  assert.equal(reSlide.rawTimingXml, origTiming)
  const reEl = reSlide.elements.find((e) => e.shapeId === targetEl.shapeId)
  assert.equal(getElementPlainText(reEl), "Updated Animated Title")
  assert.equal(reEl.box.x, Math.round(origX + pxToEmu(24)))
})

test("3. safe layout script sandbox runs valid scripts and blocks malicious/infinite JS", () => {
  const deck = createBlankPptxDeck({ slideCount: 1 })
  const slide = deck.slides[0]
  const a = createShapeElement(slide, { name: "Card A", box: { x: 100, y: 100, width: 1_500_000, height: 600_000 } })
  const b = createShapeElement(slide, { name: "Card B", box: { x: 500, y: 900, width: 1_500_000, height: 600_000 } })
  const c = createShapeElement(slide, { name: "Card C", box: { x: 200, y: 1500, width: 1_500_000, height: 600_000 } })
  runPptxTransaction(deck, [
    { type: "add_element", slideId: slide.id, element: a },
    { type: "add_element", slideId: slide.id, element: b },
    { type: "add_element", slideId: slide.id, element: c },
  ])

  // Valid layout script: filter shapes, stack vertically, align left, move slightly, add header
  const script = `
    const cards = findElements(el => el.type === "shape");
    const ids = cards.map(el => el.id);
    stackVertical(ids, 400000, 1200000, 200000);
    alignElements(ids, "left");
    moveBy(ids[0], 0, -50000);
    addTextbox({ text: "Auto Header", x: 400000, y: 300000, width: 3000000, height: 600000, fontSize: 28, bold: true });
    console.log("arranged", ids.length);
  `
  const result = runSafeLayoutScript(script, slide, deck)
  assert.equal(result.ok, true, result.errors.join("; "))
  assert.ok(result.ops.length >= 4)
  assert.deepEqual(result.logs, [["arranged", 3]])

  runPptxTransaction(deck, result.ops)
  assert.equal(slide.elements.length, 4)
  const liveA = slide.elements.find((e) => e.id === a.id)
  const liveB = slide.elements.find((e) => e.id === b.id)
  const liveC = slide.elements.find((e) => e.id === c.id)
  assert.equal(liveA.box.x, 400_000)
  assert.equal(liveA.box.y, 1_150_000)
  assert.equal(liveB.box.x, 400_000)
  assert.equal(liveB.box.y, 2_000_000)
  assert.equal(liveC.box.x, 400_000)
  assert.equal(liveC.box.y, 2_800_000)

  // Security rejections: process.exit, globalThis, eval, Function, prototype pollution
  const maliciousScripts = [
    `process.exit(1);`,
    `const g = globalThis;`,
    `eval("1+1");`,
    `Function("return 1")();`,
    `const x = ({}).constructor.constructor("return 1")();`,
    `const y = ({}).__proto__;`,
    `new Object();`,
  ]
  for (const bad of maliciousScripts) {
    const res = runSafeLayoutScript(bad, slide, deck)
    assert.equal(res.ok, false, `Malicious script must fail: ${bad}`)
    assert.ok(res.errors.length > 0)
  }

  // Infinite loop cap
  const infRes = runSafeLayoutScript(`while (true) { const x = 1; }`, slide, deck, { maxSteps: 500 })
  assert.equal(infRes.ok, false)
  assert.match(infRes.errors[0], /step limit/i)
})

test("4. layout audit detects overflow, overlap, out-of-bounds, tiny-font, empty-title with suggestedBox", () => {
  const deck = createBlankPptxDeck({ slideCount: 1 })
  const slide = deck.slides[0]

  const emptyTitle = createTextboxElement(slide, {
    role: "title",
    text: "",
    box: { x: pxToEmu(40), y: pxToEmu(20), width: pxToEmu(500), height: pxToEmu(60) },
  })
  const overflowBox = createTextboxElement(slide, {
    name: "Overflow Copy",
    text: "这是一段非常长的中文和English混合测试文本用于触发文本框高度溢出检测。".repeat(4),
    fontSize: 22,
    box: { x: pxToEmu(40), y: pxToEmu(100), width: pxToEmu(320), height: pxToEmu(45) },
  })
  const outOfBounds = createShapeElement(slide, {
    name: "Offscreen Card",
    box: { x: deck.widthEmu - pxToEmu(50), y: pxToEmu(100), width: pxToEmu(300), height: pxToEmu(120) },
  })
  const overlapA = createShapeElement(slide, {
    name: "Box A",
    box: { x: pxToEmu(450), y: pxToEmu(250), width: pxToEmu(240), height: pxToEmu(140) },
  })
  const overlapB = createShapeElement(slide, {
    name: "Box B",
    box: { x: pxToEmu(500), y: pxToEmu(280), width: pxToEmu(240), height: pxToEmu(140) },
  })
  const tinyFont = createTextboxElement(slide, {
    name: "Tiny Footnote",
    text: "Legal disclaimer text",
    fontSize: 7,
    box: { x: pxToEmu(40), y: pxToEmu(640), width: pxToEmu(300), height: pxToEmu(40) },
  })

  runPptxTransaction(deck, [emptyTitle, overflowBox, outOfBounds, overlapA, overlapB, tinyFont].map((element) => ({
    type: "add_element",
    slideId: slide.id,
    element,
  })))

  const slideIssues = auditPptxSlideLayout(slide, deck, 0)
  const codes = new Set(slideIssues.map((i) => i.code))
  assert.ok(codes.has("empty-title"))
  assert.ok(codes.has("text-overflow"))
  assert.ok(codes.has("out-of-bounds"))
  assert.ok(codes.has("element-overlap"))
  assert.ok(codes.has("tiny-font"))

  const oobIssue = slideIssues.find((i) => i.code === "out-of-bounds")
  assert.ok(oobIssue.suggestedBox)
  assert.ok(oobIssue.suggestedBox.x + oobIssue.suggestedBox.width <= deck.widthEmu)

  const ovIssue = slideIssues.find((i) => i.code === "text-overflow")
  assert.ok(ovIssue.suggestedBox)
  assert.ok(ovIssue.suggestedBox.height > overflowBox.box.height)

  const overlapIssue = slideIssues.find((i) => i.code === "element-overlap")
  assert.ok(overlapIssue.suggestedBox)

  // Deck-level report matches
  const report = auditPptxDeckLayout(deck)
  assert.equal(report.slideCount, 1)
  assert.equal(report.issueCount, slideIssues.length)
  assert.ok(report.errorCount >= 1)
})

test("5. review mode acceptProposal / rejectProposal / undo / redo and agent tools", () => {
  const deck = createBlankPptxDeck({ slideCount: 1 })
  const slide = deck.slides[0]
  const opLog = new PptxOpLog()

  const el = createTextboxElement(slide, {
    text: "Original Text",
    box: { x: 100_000, y: 100_000, width: 3_000_000, height: 600_000 },
  })
  runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: el }], { opLog })
  const liveEl = () => slide.elements.find((item) => item.id === el.id)

  // Review mode proposal #1 -> accept
  const p1 = runPptxTransaction(deck, [
    { type: "update_element_text", elementId: el.id, text: "Accepted Change" },
  ], { mode: "review", author: "agent", description: "Refine headline", opLog })
  assert.equal(p1.mode, "review")
  assert.equal(p1.proposal?.status, "pending")
  assert.equal(p1.beforePreview, "Original Text")
  assert.equal(p1.afterPreview, "Accepted Change")
  assert.equal(getElementPlainText(liveEl()), "Accepted Change")
  assert.equal(opLog.pendingProposals.length, 1)
  assert.equal(opLog.acceptProposal(p1.proposal.id), true)
  assert.equal(opLog.pendingProposals.length, 0)
  assert.equal(getElementPlainText(liveEl()), "Accepted Change")

  // Review mode proposal #2 -> reject (reverts!)
  const p2 = runPptxTransaction(deck, [
    { type: "update_element_text", elementId: el.id, text: "Rejected Change" },
  ], { mode: "review", author: "agent", description: "Bad headline", opLog })
  assert.equal(getElementPlainText(liveEl()), "Rejected Change")
  assert.equal(opLog.rejectProposal(deck, p2.proposal.id), true)
  assert.equal(getElementPlainText(liveEl()), "Accepted Change")

  // Undo & redo accepted change
  assert.equal(opLog.undo(deck), true)
  assert.equal(getElementPlainText(liveEl()), "Original Text")
  assert.equal(opLog.redo(deck), true)
  assert.equal(getElementPlainText(liveEl()), "Accepted Change")

  // Batch review mode acceptAllProposals / rejectAllProposals
  runPptxTransaction(deck, [
    { type: "update_element_text", elementId: el.id, text: "Batch Draft 1" },
  ], { mode: "review", batchId: "b-1", author: "agent", opLog })
  runPptxTransaction(deck, [
    { type: "update_element_text", elementId: el.id, text: "Batch Draft 2" },
  ], { mode: "review", batchId: "b-1", author: "agent", opLog })
  assert.equal(opLog.pendingProposals.length, 2)
  assert.equal(opLog.rejectAllProposals(deck, "b-1"), 2)
  assert.equal(getElementPlainText(liveEl()), "Accepted Change")

  // Grid layout & distribute in sandbox
  const g1 = createShapeElement(slide, { box: { x: 0, y: 0, width: 100_000, height: 100_000 } })
  const g2 = createShapeElement(slide, { box: { x: 0, y: 0, width: 100_000, height: 100_000 } })
  runPptxTransaction(deck, [
    { type: "add_element", slideId: slide.id, element: g1 },
    { type: "add_element", slideId: slide.id, element: g2 },
  ], { opLog })
  const gridRes = runSafeLayoutScript(
    `gridLayout(["${g1.id}", "${g2.id}"], { x: 200000, y: 200000, width: 2200000, height: 800000 }, 2, 1, 200000, 0);`,
    slide,
    deck,
  )
  assert.equal(gridRes.ok, true, gridRes.errors.join("; "))
  runPptxTransaction(deck, gridRes.ops, { opLog })
  assert.equal(slide.elements.find((i) => i.id === g1.id).box.width, 1_000_000)
  assert.equal(slide.elements.find((i) => i.id === g2.id).box.x, 1_400_000)

  // Agent tools: outline, land_generated_pages, run_layout_script, audit_layout
  assert.ok(PPTX_AGENT_TOOLS.length >= 16)
  const landRes = executePptxAgentToolCall(deck, {
    tool: "land_generated_pages",
    args: {
      pages: [
        {
          backgroundColor: "F8FAFC",
          speakerNotes: "Slide A notes",
          elements: [
            { type: "textbox", role: "title", text: "Generated A", box: { x: 400_000, y: 300_000, width: 8_000_000, height: 800_000 }, fontSize: 32, bold: true },
          ],
        },
        {
          backgroundColor: "FFFFFF",
          elements: [
            { type: "table", box: { x: 400_000, y: 1_200_000, width: 6_000_000, height: 2_000_000 }, rows: [["K", "V"], ["A", "1"]] },
          ],
        },
      ],
    },
  }, { opLog })
  assert.equal(landRes.ok, true)
  assert.equal(deck.slides.length, 3)

  const outline = executePptxAgentToolCall(deck, { tool: "read_deck_outline", args: {} })
  assert.equal(outline.ok, true)
  assert.equal(outline.data.slideCount, 3)
  assert.equal(outline.data.slides[1].hasNotes, true)
})

test("6. safe layout script sandbox enforces string/array memory limits and supports template literals", () => {
  const deck = createBlankPptxDeck({ slideCount: 1 })
  const slide = deck.slides[0]
  const tb = createTextboxElement(slide, {
    text: "Card",
    box: { x: 100_000, y: 100_000, width: 2_000_000, height: 500_000 },
  })
  runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: tb }])

  // Exponential string doubling must fail fast well before V8 OOM
  const strBomb = runSafeLayoutScript(
    `let s = "a"; for (let i = 0; i < 30; i++) { s += s; }`,
    slide,
    deck,
  )
  assert.equal(strBomb.ok, false)
  assert.match(strBomb.errors[0], /maximum string length/i)

  // Sparse array bomb must be rejected
  const arrBomb = runSafeLayoutScript(
    `const a = []; a[50000000] = "x";`,
    slide,
    deck,
  )
  assert.equal(arrBomb.ok, false)
  assert.match(arrBomb.errors[0], /maximum array length/i)

  // Template literals with embedded expressions and nested objects work safely
  const tplRes = runSafeLayoutScript(
    'const els = findElements({}); const i = 1; setText(els[0].id, `Slide ${i}: ${els[0].text} (${{ ok: "yes" }.ok})`);',
    slide,
    deck,
  )
  assert.equal(tplRes.ok, true, tplRes.errors.join("; "))
  assert.equal(tplRes.ops.length, 1)
  assert.equal(tplRes.ops[0].type, "update_element_text")
  assert.equal(tplRes.ops[0].text, "Slide 1: Card (yes)")
})

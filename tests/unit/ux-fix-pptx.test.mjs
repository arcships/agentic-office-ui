import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import { createRequire } from "node:module"
import test, { after } from "node:test"

import { GlobalRegistrator } from "@happy-dom/global-registrator"

GlobalRegistrator.register({ url: "http://localhost/" })

const { importFromDemo, vue, waitFor } = await import("../component/vue-test-renderer.mjs")

after(() => {
  GlobalRegistrator.unregister()
})

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
)
const { strFromU8, strToU8, unzipSync, zipSync } = await import(
  new URL(`file://${requireFromPptxCore.resolve("fflate")}`).href
)

function readText(relPath) {
  return readFileSync(new URL(`../../${relPath}`, import.meta.url), "utf8")
}

function readFixtureZip(relPath) {
  const bytes = readFileSync(new URL(`../../${relPath}`, import.meta.url))
  return unzipSync(new Uint8Array(bytes))
}

function createStubViewerSession(slideCount = 2) {
  let currentSlideIndex = 0
  let zoomPercent = 100
  const doc = {
    fileName: "deck.pptx",
    width: 960,
    height: 540,
    slides: Array.from({ length: slideCount }, (_, index) => ({
      hidden: false,
      index,
      number: index + 1,
    })),
    warnings: [],
  }
  const session = {
    document: null,
    get currentSlideIndex() { return currentSlideIndex },
    get zoomPercent() { return zoomPercent },
    async open(_source, options) {
      session.document = doc
      currentSlideIndex = options?.initialSlide ?? 0
      return doc
    },
    async renderSlide(index) {
      currentSlideIndex = index
    },
    renderThumbnail() { return null },
    searchText() { return [] },
    async highlightSearchResult() { return null },
    clearSearchHighlights() {},
    async setZoom(value) { zoomPercent = value },
    cancel() {},
    dispose() {},
    createPlaybackController() {
      return {
        snapshot: {
          status: "waiting",
          slideIndex: 0,
          clickBoundary: 0,
          positionMs: 0,
          activeNodeIds: [],
          blockedMediaIds: [],
          generation: 1,
        },
        subscribe() { return () => {} },
        async play() {},
        pause() {},
        async resume() {},
        async next() {},
        async previous() {},
        async goToSlide(idx) { currentSlideIndex = idx },
        async reset() {},
        async activateObject() { return false },
        async resumeBlockedMedia() {},
        dispose() {},
      }
    },
  }
  return session
}

test("[P1-4] PptxEditorStage renders newly added textbox and table on a newly added blank slide", async () => {
  const host = document.createElement("div")
  document.body.append(host)
  try {
    const { PptxEditorStage, usePptxEditor } = await importFromDemo("@arcships/vue-pptx")
    const editor = usePptxEditor({ deckOptions: { title: "Blank Deck", slideCount: 1 } })
    const app = vue.createApp({
      render: () => vue.h(PptxEditorStage, { editor }),
    })
    app.mount(host)
    try {
      await vue.nextTick()

      // Add a fresh blank slide (elements: []) and switch to it
      const slideRes = editor.addSlide()
      assert.ok(slideRes.ok)
      await vue.nextTick()
      const canvas = host.querySelector('[data-testid="pptx-editor-canvas"]')
      assert.ok(canvas, "new blank slide canvas should mount")
      assert.equal(canvas.querySelectorAll("[data-element-id]").length, 0)

      // Add textbox on the blank slide -> must render immediately on stage
      const tbRes = editor.addTextbox({ text: "Fresh Slide Text" })
      assert.ok(tbRes?.ok)
      await vue.nextTick()
      const elementsAfterText = canvas.querySelectorAll("[data-element-id]")
      assert.equal(elementsAfterText.length, 1, "added textbox must render immediately on new slide")
      assert.match(canvas.textContent ?? "", /Fresh Slide Text/)

      // Add table on the same slide -> must render immediately too
      const tableRes = editor.addTable({ rows: [["Col A", "Col B"], ["1", "2"]] })
      assert.ok(tableRes?.ok)
      await vue.nextTick()
      const elementsAfterTable = canvas.querySelectorAll("[data-element-id]")
      assert.equal(elementsAfterTable.length, 2, "added table must render immediately on new slide")
      assert.match(canvas.textContent ?? "", /Col A/)
    } finally {
      app.unmount()
    }
  } finally {
    host.remove()
  }
})

test("[P1-5] PptxEditor Present mode puts rootStyle height on a laid-out box and separates Exit Present bar from viewer", async () => {
  const editorVue = readText("packages/vue-pptx/src/PptxEditor.vue")
  const styleCss = readText("packages/vue-pptx/src/style.css")

  // rootStyle must NOT live on OfficeThemeProvider (display: contents ignores height!)
  assert.doesNotMatch(
    editorVue,
    /<OfficeThemeProvider[^>]*:style="rootStyle"/,
    "OfficeThemeProvider uses display: contents, so height must be on .pptx-editor",
  )
  assert.match(editorVue, /class="pptx-editor"[\s\S]*?:style="rootStyle"/)
  assert.match(editorVue, /class="pptx-editor__present-stage"/)

  // Present bar must be a non-overlapping flex header (not position: absolute)
  const barRule = styleCss.match(/\.pptx-editor__present-bar\s*\{([^}]*)\}/)
  assert.ok(barRule, ".pptx-editor__present-bar CSS rule must exist")
  assert.doesNotMatch(barRule[1], /position:\s*absolute/)
  assert.match(styleCss, /\.pptx-editor__present-stage\s*>\s*\.pptx-viewer\s*\{[^}]*position:\s*absolute/)
})

test("[P1-6] PptxViewerToolbar commitSlide handles numeric v-model values without raw.trim TypeError", async () => {
  const host = document.createElement("div")
  document.body.append(host)
  try {
    const { PptxViewer } = await importFromDemo("@arcships/vue-pptx")
    const session = createStubViewerSession(5)
    const app = vue.createApp({
      render: () => vue.h(PptxViewer, {
        source: new Uint8Array([1, 2, 3]),
        sessionFactory: () => session,
        showToolbar: true,
        showSidebar: false,
      }),
    })
    app.mount(host)
    try {
      await waitFor(
        () => host.querySelector('[data-testid="pptx-viewer"]')?.getAttribute("data-state") === "ready",
        "viewer ready",
      )
      const trigger = host.querySelector('[data-testid="office-page-input"]')
      assert.ok(trigger, "slide number button should render")
      trigger.click()
      await vue.nextTick()

      const input = host.querySelector('input[data-testid="office-page-input"]')
      assert.ok(input, "slide number input should render")
      input.value = "3"
      input.dispatchEvent(new window.Event("input", { bubbles: true }))
      await vue.nextTick()

      // Simulate Enter followed by change/blur (what crashed with TypeError: S.trim is not a function)
      input.dispatchEvent(new window.KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }))
      input.dispatchEvent(new window.Event("change", { bubbles: true }))
      await waitFor(
        () => host.querySelector('[data-testid="pptx-viewer"]')?.getAttribute("data-slide-index") === "2",
        "slide jump to index 2",
      )
      assert.equal(session.currentSlideIndex, 2)
    } finally {
      app.unmount()
    }
  } finally {
    host.remove()
  }
})

test("[P2] PptxEditor keeps header fileName prop and status bar consistent after loadBlank", async () => {
  const host = document.createElement("div")
  document.body.append(host)
  try {
    const { PptxEditor, usePptxEditor } = await importFromDemo("@arcships/vue-pptx")
    const editor = usePptxEditor({ fileName: "initial.pptx", deckOptions: { slideCount: 1 } })
    const fileNameRef = vue.ref("untitled.pptx")
    const app = vue.createApp({
      render: () => vue.h(PptxEditor, {
        editor,
        fileName: fileNameRef.value,
        viewerSessionFactory: () => createStubViewerSession(1),
        viewerDocumentSessionFactory: () => createStubViewerSession(1),
      }),
    })
    app.mount(host)
    try {
      await vue.nextTick()
      editor.loadBlank({ title: "Untitled Deck", slideCount: 1 })
      await vue.nextTick()
      assert.match(host.textContent ?? "", /untitled\.pptx/)
      assert.doesNotMatch(host.textContent ?? "", /Untitled Deck\.pptx/)

      // loadBlank also supports explicit fileName option directly
      editor.loadBlank({ title: "Untitled Deck", slideCount: 1 }, { fileName: "custom.pptx" })
      assert.equal(editor.fileName.value, "custom.pptx")
    } finally {
      app.unmount()
    }
  } finally {
    host.remove()
  }
})

test("[P2] PptxEditorStage revokes image ObjectURLs on slide switch and unmount", async () => {
  const host = document.createElement("div")
  document.body.append(host)

  const originalCreate = URL.createObjectURL
  const originalRevoke = URL.revokeObjectURL
  let counter = 0
  const created = []
  const revoked = []
  URL.createObjectURL = () => {
    const url = `blob:mock-${++counter}`
    created.push(url)
    return url
  }
  URL.revokeObjectURL = (url) => {
    revoked.push(url)
  }

  try {
    const { PptxEditorStage, usePptxEditor } = await importFromDemo("@arcships/vue-pptx")
    const editor = usePptxEditor({ deckOptions: { slideCount: 2 } })
    editor.addImage({
      name: "img1.png",
      mimeType: "image/png",
      bytes: new Uint8Array([137, 80, 78, 71]),
    })
    const app = vue.createApp({
      render: () => vue.h(PptxEditorStage, { editor }),
    })
    app.mount(host)
    try {
      await vue.nextTick()
      assert.equal(created.length, 1, "image ObjectURL should be created on slide 1")
      assert.equal(revoked.length, 0)

      editor.setActiveSlide(1)
      await vue.nextTick()
      assert.deepEqual(revoked, [created[0]], "ObjectURL from slide 1 must be revoked when switching slides")

      editor.setActiveSlide(0)
      await vue.nextTick()
      assert.equal(created.length, 2, "returning to slide 1 creates a fresh ObjectURL")
    } finally {
      app.unmount()
    }
    assert.deepEqual(revoked, [created[0], created[1]], "remaining ObjectURLs must be revoked on unmount")
  } finally {
    URL.createObjectURL = originalCreate
    URL.revokeObjectURL = originalRevoke
    host.remove()
  }
})

test("[P2] PptxViewer slide sorter computes thumbnail width from measured card width and observes resize", () => {
  const viewerVue = readText("packages/vue-pptx/src/PptxViewer.vue")
  assert.match(viewerVue, /sorterResizeObserver/)
  assert.match(viewerVue, /const gridWidth = Math\.max\(0, width - 24 - SORTER_GRID_GAP_PX/)
  assert.match(viewerVue, /return Math\.max\(96, Math\.round\(cardWidth - SORTER_CARD_PADDING_PX \* 2\)\)/)
})

test("[P2] playback-lab timing parses <p:sndAc> transition audio and main resolves p14:media fallback", () => {
  const timingTs = readText("apps/pptx-playback-lab/src/timing.ts")
  const mainTs = readText("apps/pptx-playback-lab/src/main.ts")

  assert.match(timingTs, /function parseTransitionSound\(/)
  assert.match(timingTs, /parsedTransition\?\.sound/)
  assert.match(mainTs, /function candidateMediaRelations\(/)
  assert.match(mainTs, /function isUsableMediaRelationship\(/)
  assert.match(mainTs, /targetMode\.toLowerCase\(\) === "external"/)
  assert.match(mainTs, /pagehide/)

  // Verify the real fixtures match the patterns we parse
  const transitionZip = readFixtureZip("tests/fixtures/pptx/playback/transition-sound.pptx")
  const slide1Xml = strFromU8(transitionZip["ppt/slides/slide1.xml"])
  assert.match(slide1Xml, /<p:sndAc><p:stSnd><p:snd r:embed="rIdSound1"/)

  const bookmarkZip = readFixtureZip("tests/fixtures/pptx/playback/media-bookmark.pptx")
  const slide6Xml = strFromU8(bookmarkZip["ppt/slides/slide6.xml"])
  const slide6Rels = strFromU8(bookmarkZip["ppt/slides/_rels/slide6.xml.rels"])
  assert.match(slide6Xml, /p14:media[^>]*r:embed="rId2"/)
  assert.match(slide6Rels, /Id="rId1"[^>]*Target="NULL"[^>]*TargetMode="External"/)
  assert.match(slide6Rels, /Id="rId2"[^>]*Target="\.\.\/media\/media1\.webm"/)
})

test("[P2] transition-sound clears pending release timers and browser releases poster URLs on slide switch", () => {
  const soundTs = readText("packages/pptx-core/src/browser/transition-sound.ts")
  const browserTs = readText("packages/pptx-core/src/browser.ts")

  assert.match(soundTs, /releaseTimers/)
  assert.match(soundTs, /clearTimeout\(timer\)/)
  assert.match(browserTs, /releasePosterUrls\(\)/)
  assert.match(browserTs, /renderMode === "slide" && index !== previousIndex/)
})

test("PowerPoint empty <p:spPr/> placeholders inherit layout/master geometry, bodyPr, styles, and round-trip cleanly", async () => {
  const {
    exportPptxDeckBytes,
    getElementPlainText,
    parseEditablePptxDeck,
    runPptxTransaction,
  } = await importFromDemo("@arcships/pptx-core/editor")

  const ctXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`
    + `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>`
    + `<Default Extension="xml" ContentType="application/xml"/>`
    + `<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>`
    + `<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>`
    + `<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>`
    + `<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`
    + `<Override PartName="/ppt/slideLayouts/slideLayout2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>`
    + `<Override PartName="/ppt/slides/slide1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    + `<Override PartName="/ppt/slides/slide2.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`
    + `</Types>`

  const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme">`
    + `<a:themeElements>`
    + `<a:clrScheme name="Office">`
    + `<a:dk1><a:srgbClr val="112233"/></a:dk1>`
    + `<a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>`
    + `<a:dk2><a:srgbClr val="334455"/></a:dk2>`
    + `<a:lt2><a:srgbClr val="EEEEEE"/></a:lt2>`
    + `<a:accent1><a:srgbClr val="2563EB"/></a:accent1>`
    + `<a:accent2><a:srgbClr val="10B981"/></a:accent2>`
    + `<a:accent3><a:srgbClr val="F59E0B"/></a:accent3>`
    + `<a:accent4><a:srgbClr val="EF4444"/></a:accent4>`
    + `<a:accent5><a:srgbClr val="8B5CF6"/></a:accent5>`
    + `<a:accent6><a:srgbClr val="06B6D4"/></a:accent6>`
    + `<a:hlink><a:srgbClr val="0000FF"/></a:hlink>`
    + `<a:folHlink><a:srgbClr val="800080"/></a:folHlink>`
    + `</a:clrScheme>`
    + `<a:fontScheme name="Office">`
    + `<a:majorFont><a:latin typeface="Segoe UI Semibold"/></a:majorFont>`
    + `<a:minorFont><a:latin typeface="Segoe UI"/></a:minorFont>`
    + `</a:fontScheme>`
    + `<a:fmtScheme name="Office"><a:fillStyleLst/><a:lnStyleLst/><a:effectStyleLst/><a:bgFillStyleLst/></a:fmtScheme>`
    + `</a:themeElements></a:theme>`

  const masterXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:cSld><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Master Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="838200" y="365125"/><a:ext cx="10515600" cy="1325563"/></a:xfrm></p:spPr>`
    + `<p:txBody><a:bodyPr anchor="ctr" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/><a:p><a:r><a:t>Title</a:t></a:r></a:p></p:txBody></p:sp>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Master Body"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="4351338"/></a:xfrm><a:solidFill><a:srgbClr val="F8FAFC"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="CBD5E1"/></a:solidFill></a:ln></p:spPr>`
    + `<p:txBody><a:bodyPr anchor="t" lIns="114300" tIns="57150" rIns="114300" bIns="57150"/><a:lstStyle/><a:p><a:r><a:t>Body</a:t></a:r></a:p></p:txBody></p:sp>`
    + `</p:spTree></p:cSld>`
    + `<p:txStyles>`
    + `<p:titleStyle><a:lvl1pPr algn="l"><a:defRPr sz="4400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>`
    + `<p:bodyStyle>`
    + `<a:lvl1pPr algn="l"><a:defRPr sz="2800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr>`
    + `<a:lvl2pPr algn="l"><a:defRPr sz="2200"><a:solidFill><a:schemeClr val="tx2"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl2pPr>`
    + `</p:bodyStyle>`
    + `<p:otherStyle><a:lvl1pPr algn="l"><a:defRPr sz="1400"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:defRPr></a:lvl1pPr></p:otherStyle>`
    + `</p:txStyles></p:sldMaster>`

  const layout1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="title">`
    + `<p:cSld name="Title Slide"><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Center Title"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="1524000" y="1122363"/><a:ext cx="9144000" cy="2387600"/></a:xfrm></p:spPr>`
    + `<p:txBody><a:bodyPr anchor="b"/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="6000"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>T</a:t></a:r></a:p></p:txBody></p:sp>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle"/><p:cNvSpPr/><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="1524000" y="3602038"/><a:ext cx="9144000" cy="1655762"/></a:xfrm></p:spPr>`
    + `<p:txBody><a:bodyPr/><a:lstStyle><a:lvl1pPr algn="ctr"><a:defRPr sz="2400"/></a:lvl1pPr></a:lstStyle><a:p><a:r><a:t>S</a:t></a:r></a:p></p:txBody></p:sp>`
    + `</p:spTree></p:cSld></p:sldLayout>`

  // layout2 intentionally leaves spPr and lstStyle empty so placeholders inherit through to slideMaster1!
  const layout2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="tx">`
    + `<p:cSld name="Title and Content"><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Content"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p/></p:txBody></p:sp>`
    + `</p:spTree></p:cSld></p:sldLayout>`

  const slide1Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:cSld><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="ctrTitle"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Enterprise Review</a:t></a:r></a:p></p:txBody></p:sp>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Subtitle 2"/><p:cNvSpPr/><p:nvPr><p:ph type="subTitle" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>Q4 Summary</a:t></a:r></a:p></p:txBody></p:sp>`
    + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`

  const slide2Xml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
    + `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">`
    + `<p:cSld><p:spTree>`
    + `<p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>`
    + `<p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Title 1"/><p:cNvSpPr/><p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>KPI Highlights</a:t></a:r></a:p></p:txBody></p:sp>`
    + `<p:sp><p:nvSpPr><p:cNvPr id="3" name="Body 2"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>`
    + `<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="en-US"/><a:t>Revenue +24.8%</a:t></a:r></a:p>`
    + `<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US" sz="1900"/><a:t>Override 19pt</a:t></a:r></a:p>`
    + `<a:p><a:pPr lvl="1"/><a:r><a:rPr lang="en-US"/><a:t>Inherited 22pt</a:t></a:r></a:p>`
    + `</p:txBody></p:sp>`
    + `</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>`

  const relsMaster = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/></Relationships>`
  const relsLayout = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`
  const relsSlide1 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/></Relationships>`
  const relsSlide2 = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/></Relationships>`
  const presXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst><p:sldIdLst><p:sldId id="256" r:id="rId2"/><p:sldId id="257" r:id="rId3"/></p:sldIdLst><p:sldSz cx="12192000" cy="6858000" type="screen16x9"/></p:presentation>`
  const presRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide2.xml"/></Relationships>`
  const rootRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/></Relationships>`

  const pptxBytes = zipSync({
    "[Content_Types].xml": strToU8(ctXml),
    "_rels/.rels": strToU8(rootRels),
    "ppt/presentation.xml": strToU8(presXml),
    "ppt/_rels/presentation.xml.rels": strToU8(presRels),
    "ppt/theme/theme1.xml": strToU8(themeXml),
    "ppt/slideMasters/slideMaster1.xml": strToU8(masterXml),
    "ppt/slideMasters/_rels/slideMaster1.xml.rels": strToU8(relsMaster),
    "ppt/slideLayouts/slideLayout1.xml": strToU8(layout1Xml),
    "ppt/slideLayouts/_rels/slideLayout1.xml.rels": strToU8(relsLayout),
    "ppt/slideLayouts/slideLayout2.xml": strToU8(layout2Xml),
    "ppt/slideLayouts/_rels/slideLayout2.xml.rels": strToU8(relsLayout),
    "ppt/slides/slide1.xml": strToU8(slide1Xml),
    "ppt/slides/_rels/slide1.xml.rels": strToU8(relsSlide1),
    "ppt/slides/slide2.xml": strToU8(slide2Xml),
    "ppt/slides/_rels/slide2.xml.rels": strToU8(relsSlide2),
  })

  const deck = parseEditablePptxDeck(pptxBytes)
  assert.equal(deck.slides.length, 2)

  // Slide 1: inherits directly from slideLayout1 + falls back to slideMaster1 txStyles
  const [ctrTitle, subTitle] = deck.slides[0].elements
  assert.deepEqual(ctrTitle.box, { x: 1524000, y: 1122363, width: 9144000, height: 2387600 })
  assert.equal(ctrTitle.style.verticalAlign, "bottom")
  assert.equal(ctrTitle.style.textAlign, "center")
  assert.equal(ctrTitle.paragraphs[0].align, "center")
  assert.equal(ctrTitle.paragraphs[0].runs[0].style.fontSize, 60)
  assert.equal(ctrTitle.paragraphs[0].runs[0].style.color, "112233")
  assert.equal(ctrTitle.paragraphs[0].runs[0].style.fontFamily, "Segoe UI Semibold")
  assert.equal(ctrTitle.dirty, false)

  assert.deepEqual(subTitle.box, { x: 1524000, y: 3602038, width: 9144000, height: 1655762 })
  assert.equal(subTitle.placeholderIdx, "1")
  assert.equal(subTitle.style.textAlign, "center")
  assert.equal(subTitle.paragraphs[0].runs[0].style.fontSize, 24)
  assert.equal(subTitle.paragraphs[0].runs[0].style.color, "112233")
  assert.equal(subTitle.paragraphs[0].runs[0].style.fontFamily, "Segoe UI")
  assert.equal(subTitle.dirty, false)

  // Slide 2: inherits through empty slideLayout2 from slideMaster1 shapes + txStyles
  const [s2Title, s2Body] = deck.slides[1].elements
  assert.deepEqual(s2Title.box, { x: 838200, y: 365125, width: 10515600, height: 1325563 })
  assert.equal(s2Title.style.verticalAlign, "middle")
  assert.deepEqual(s2Title.style.insets, { left: 91440, top: 45720, right: 91440, bottom: 45720 })
  assert.equal(s2Title.paragraphs[0].runs[0].style.fontSize, 44)
  assert.equal(s2Title.paragraphs[0].runs[0].style.fontFamily, "Segoe UI Semibold")

  assert.deepEqual(s2Body.box, { x: 838200, y: 1825625, width: 10515600, height: 4351338 })
  assert.equal(s2Body.placeholderIdx, "1")
  assert.deepEqual(s2Body.style.fill, { type: "solid", color: "F8FAFC" })
  assert.deepEqual(s2Body.style.stroke, { color: "CBD5E1", widthEmu: 12700 })
  assert.equal(s2Body.style.verticalAlign, "top")
  assert.deepEqual(s2Body.style.insets, { left: 114300, top: 57150, right: 114300, bottom: 57150 })
  assert.equal(s2Body.paragraphs[0].runs[0].style.fontSize, 28)
  assert.equal(s2Body.paragraphs[0].runs[0].style.color, "112233")
  assert.equal(s2Body.paragraphs[0].runs[0].style.fontFamily, "Segoe UI")
  // Explicit run sz="1900" overrides lvl2pPr sz="2200"; missing sz inherits 22pt & tx2 color
  assert.equal(s2Body.paragraphs[1].runs[0].style.fontSize, 19)
  assert.equal(s2Body.paragraphs[1].runs[0].style.color, "334455")
  assert.equal(s2Body.paragraphs[2].runs[0].style.fontSize, 22)
  assert.equal(s2Body.paragraphs[2].runs[0].style.color, "334455")

  // Untouched Slide 1 stays byte-for-byte identical on preserve export;
  // Edited Slide 2 body placeholder writes explicit resolved <a:xfrm> and preserves idx="1".
  const txRes = runPptxTransaction(deck, [
    { type: "update_element_text", elementId: s2Body.id, text: "Updated Revenue +28.1%" },
  ])
  assert.equal(txRes.ok, true)

  const exported = exportPptxDeckBytes(deck, { mode: "preserve" })
  const outZip = unzipSync(exported)
  assert.equal(strFromU8(outZip["ppt/slides/slide1.xml"]), slide1Xml)

  const outSlide2Xml = strFromU8(outZip["ppt/slides/slide2.xml"])
  assert.match(outSlide2Xml, /<p:ph type="body" idx="1"\/>/)
  assert.match(outSlide2Xml, /<a:off x="838200" y="1825625"\/>/)
  assert.match(outSlide2Xml, /<a:ext cx="10515600" cy="4351338"\/>/)
  assert.match(outSlide2Xml, /Updated Revenue \+28\.1%/)

  const reparsed = parseEditablePptxDeck(exported)
  const reBody = reparsed.slides[1].elements[1]
  assert.equal(getElementPlainText(reBody), "Updated Revenue +28.1%")
  assert.deepEqual(reBody.box, { x: 838200, y: 1825625, width: 10515600, height: 4351338 })
})

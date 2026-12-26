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
const { strFromU8, unzipSync } = await import(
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

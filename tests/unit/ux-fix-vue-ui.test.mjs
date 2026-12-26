// Wave 0 UX verification regression tests for @arcships/vue-ui.
// Covers: portal theme fallback & CSS isolation, CsvViewer unclosed-quote error
// propagation to OfficeErrorState, CSV formula-injection neutralization,
// OfficeRegionSelector 8-handle pointer drag resize, OfficeRegionAnnotator color
// swatch min-width, SchemaBuilder badge contrast / label-content-name-mismatch /
// sticky header, FileSystem Escape + Delete + context menu, and narrow
// DocumentViewerSidebar auto-close behavior.

import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import path from "node:path"
import test, { after } from "node:test"
import { GlobalRegistrator } from "@happy-dom/global-registrator"

GlobalRegistrator.register({ url: "http://localhost/" })

const { createRequire } = await import("node:module")
const { pathToFileURL } = await import("node:url")

const ROOT = path.resolve(import.meta.dirname, "../..")
const requireFromDemo = createRequire(new URL("../../apps/demo/package.json", import.meta.url))
const vue = await import(pathToFileURL(requireFromDemo.resolve("vue")).href)
const ui = await import(pathToFileURL(requireFromDemo.resolve("@arcships/vue-ui")).href)

const { createApp, h, nextTick, ref } = vue
const {
  CsvViewer,
  DocumentViewerSidebar,
  FileSystem,
  OfficeContextMenu,
  OfficeDialog,
  OfficeDropdownMenu,
  OfficePopover,
  OfficeRegionSelector,
  OfficeSheet,
  OfficeThemeProvider,
  OfficeTooltip,
  SchemaBuilder,
  serializeCsv,
} = ui

after(() => {
  GlobalRegistrator.unregister()
})

function read(relative) {
  return readFileSync(path.join(ROOT, relative), "utf8")
}

async function flush(ms = 40) {
  await nextTick()
  await new Promise((resolve) => setTimeout(resolve, ms))
  await nextTick()
}

function mountDom(render) {
  document.body.innerHTML = ""
  const host = document.createElement("div")
  document.body.append(host)
  const app = createApp({ render })
  app.mount(host)
  return {
    app,
    host,
    cleanup: async () => {
      app.unmount()
      await nextTick()
      host.remove()
      document.body.innerHTML = ""
    },
  }
}

function oklchToSrgb(L, C, Hdeg) {
  const H = (Hdeg * Math.PI) / 180
  const a = C * Math.cos(H)
  const b = C * Math.sin(H)
  const l_ = L + 0.3963377774 * a + 0.2158037573 * b
  const m_ = L - 0.1055613458 * a - 0.0638541728 * b
  const s_ = L - 0.0894841775 * a - 1.2914855480 * b
  const l = l_ ** 3
  const m = m_ ** 3
  const s = s_ ** 3
  const r = +4.0767416621 * l - 3.3077115913 * m + 0.2309699292 * s
  const g = -1.2684380046 * l + 2.6097574011 * m - 0.3413193965 * s
  const bl = -0.0041960863 * l - 0.7034186147 * m + 1.7076147010 * s
  const cl = (v) => Math.max(0, Math.min(1, v))
  return [cl(r), cl(g), cl(bl)]
}

function contrastRatio(fg, bg) {
  const lum = ([r, g, b]) => 0.2126 * r + 0.7152 * g + 0.0722 * b
  const l1 = lum(fg)
  const l2 = lum(bg)
  return (Math.max(l1, l2) + 0.05) / (Math.min(l1, l2) + 0.05)
}

function parseOklch(value) {
  const match = value.match(/oklch\(([\d.]+)\s+([\d.]+)\s+([\d.]+)\)/u)
  assert.ok(match, `expected oklch() value, got: ${value}`)
  return [Number(match[1]), Number(match[2]), Number(match[3])]
}

function measuredContainer(width, height = 600) {
  const element = document.createElement("div")
  Object.defineProperty(element, "getBoundingClientRect", {
    configurable: true,
    value: () => ({
      width,
      height,
      top: 0,
      left: 0,
      right: width,
      bottom: height,
      x: 0,
      y: 0,
      toJSON() {},
    }),
  })
  document.body.append(element)
  return element
}

function installResizeObserver() {
  const original = globalThis.ResizeObserver
  const observers = []
  globalThis.ResizeObserver = class {
    constructor(callback) {
      this.callback = callback
      this.targets = []
      observers.push(this)
    }
    observe(target) {
      this.targets.push(target)
    }
    unobserve() {}
    disconnect() {}
  }
  return {
    restore: () => {
      globalThis.ResizeObserver = original
    },
    emit(width) {
      for (const observer of observers) {
        observer.callback(
          observer.targets.map((target) => ({
            target,
            contentRect: { width, height: 600 },
          })),
        )
      }
    },
  }
}

// 1. Portal theme fallback & mirroring + host global CSS isolation
test("bare body-portalled overlays stamp data-office-theme='light' and mirror nearest dark scope", async () => {
  const mounted = mountDom(() =>
    h("div", [
      h(OfficeDialog, { open: true, title: "Bare Dialog" }, () => "Body"),
      h(OfficeSheet, { open: true, title: "Bare Sheet" }, () => "Body"),
      h(OfficePopover, { open: true, contentTestId: "bare-popover" }, () => "Pop"),
      h(
        OfficeDropdownMenu,
        { open: true, contentTestId: "bare-menu", items: [{ id: "a", label: "Copy" }] },
      ),
      h(
        OfficeContextMenu,
        { open: true, contentTestId: "bare-ctx", items: [{ id: "b", label: "Paste" }] },
        () => h("div", "Target"),
      ),
      h(OfficeTooltip, { content: "Tip" }, () => h("button", "Hover")),
    ]),
  )
  try {
    await flush(60)
    const dialog = document.querySelector('[data-slot="dialog-content"]')
    const dialogOverlay = document.querySelector('[data-slot="dialog-overlay"]')
    const sheet = document.querySelector('[data-slot="sheet-content"]')
    const popover = document.querySelector('[data-testid="bare-popover"]')
    const menu = document.querySelector('[data-testid="bare-menu"]')
    const ctx = document.querySelector('[data-testid="bare-ctx"]')
    assert.equal(dialog?.getAttribute("data-office-theme"), "light")
    assert.equal(dialogOverlay?.getAttribute("data-office-theme"), "light")
    assert.equal(sheet?.getAttribute("data-office-theme"), "light")
    assert.equal(popover?.getAttribute("data-office-theme"), "light")
    assert.equal(menu?.getAttribute("data-office-theme"), "light")
    assert.equal(ctx?.getAttribute("data-office-theme"), "light")
  } finally {
    await mounted.cleanup()
  }

  const darkMounted = mountDom(() =>
    h("div", { "data-office-theme": "dark", "data-office-density": "compact" }, [
      h(OfficeDialog, { open: true, title: "Dark Dialog" }, () => "Dark body"),
    ]),
  )
  try {
    await flush(60)
    const dialog = document.querySelector('[data-slot="dialog-content"]')
    assert.equal(dialog?.getAttribute("data-office-theme"), "dark")
    assert.equal(dialog?.getAttribute("data-office-density"), "compact")
  } finally {
    await darkMounted.cleanup()
  }

  const providerMounted = mountDom(() =>
    h(OfficeThemeProvider, { theme: "dark" }, () =>
      h(OfficeDialog, { open: true, title: "Provider Dialog" }, () => "Inside provider"),
    ),
  )
  try {
    await flush(60)
    const dialog = document.querySelector('[data-slot="dialog-content"]')
    assert.ok(dialog?.parentElement?.classList.contains("office-theme__portal"))
    assert.equal(dialog?.hasAttribute("data-office-theme"), false)
  } finally {
    await providerMounted.cleanup()
  }

  const uiCss = read("packages/vue-ui/src/styles/ui.css")
  assert.match(uiCss, /\.office-dialog__content :where\(input:not\(\.office-input\)/u)
  assert.match(uiCss, /\.office-dialog__content :where\(th, td\)/u)
  assert.match(uiCss, /\.office-button\s*\{[\s\S]*?padding-block:\s*0/u)
  assert.match(uiCss, /\.office-input\s*\{[\s\S]*?padding-block:\s*0/u)
})

// 2. CsvViewer parse error propagation to OfficeErrorState
test("CsvViewer propagates unclosed-quote parse errors to OfficeErrorState instead of rendering bogus rows", async () => {
  const errors = []
  const componentRef = ref(null)
  const mounted = mountDom(() =>
    h(CsvViewer, {
      ref: componentRef,
      data: 'Name,Team\n"unclosed,Alpha',
      onError: (err) => errors.push(err),
    }),
  )
  try {
    await flush(40)
    const root = document.querySelector('[data-testid="csv-viewer"]')
    assert.equal(root?.getAttribute("data-status"), "error")
    assert.equal(componentRef.value.getState().status, "error")
    assert.equal(componentRef.value.getState().error?.code, "PARSE_ERROR")
    assert.equal(errors.at(-1)?.code, "PARSE_ERROR")
    const errorWrap = document.querySelector('[data-testid="csv-error"]')
    assert.ok(errorWrap)
    assert.ok(errorWrap.querySelector('[data-testid="office-error-state"]'))
    assert.match(errorWrap.textContent, /Quoted field unterminated/u)
    assert.equal(document.querySelector('[data-testid="csv-grid"]'), null)
  } finally {
    await mounted.cleanup()
  }
})

// 3. CSV formula injection neutralization
test("serializeCsv neutralizes formula-injection prefixes by default and supports explicit opt-out", () => {
  const rows = [
    ["=1+1", "+cmd|' /C calc'!A0", "-2+3", "@SUM(1+1)"],
    ["\t=1", "\r=2", "  =3", "  -4"],
    ["Alice", "1,200", "plain", "  safe text"],
  ]
  const safe = serializeCsv(["=Header", "B", "C", "D"], rows)
  const lines = safe.split("\r\n")
  assert.equal(lines[0], "'=Header,B,C,D")
  assert.equal(lines[1], "'=1+1,'+cmd|' /C calc'!A0,'-2+3,'@SUM(1+1)")
  assert.equal(lines[2], "'\t=1,\"'\r=2\",'  =3,'  -4")
  assert.equal(lines[3], 'Alice,"1,200",plain,  safe text')

  const raw = serializeCsv(["=Header"], [["=1+1"]], { neutralizeFormulas: false })
  assert.equal(raw, "=Header\r\n=1+1")
})

// 4. OfficeRegionSelector 8-handle pointer drag resize
test("OfficeRegionSelector resizes via all 8 pointer handles with clamping and Escape cancel", async () => {
  const changes = []
  const commits = []
  const cancels = []
  const model = ref({ x: 0.2, y: 0.2, width: 0.4, height: 0.4 })
  const mounted = mountDom(() =>
    h(OfficeRegionSelector, {
      modelValue: model.value,
      minSize: 0.05,
      "onUpdate:modelValue": (rect) => {
        model.value = rect
        changes.push(rect)
      },
      onSelectionCommit: (rect) => commits.push(rect),
      onSelectionCancel: (rect) => cancels.push(rect),
    }),
  )
  try {
    await flush(20)
    const root = document.querySelector('[data-testid="office-region-selector"]')
    Object.defineProperty(root, "getBoundingClientRect", {
      configurable: true,
      value: () => ({ left: 0, top: 0, width: 100, height: 100, right: 100, bottom: 100 }),
    })
    root.setPointerCapture = () => {}
    root.hasPointerCapture = () => false
    root.releasePointerCapture = () => {}

    for (const handleName of ["nw", "n", "ne", "e", "se", "s", "sw", "w"]) {
      assert.ok(
        document.querySelector(`[data-testid="office-region-handle-${handleName}"]`),
        `missing handle ${handleName}`,
      )
    }

    // Drag SE handle to (80, 90) => width 0.6, height 0.7
    const se = document.querySelector('[data-testid="office-region-handle-se"]')
    se.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, isPrimary: true, pointerId: 1, clientX: 60, clientY: 60 }))
    root.dispatchEvent(new PointerEvent("pointermove", { bubbles: true, isPrimary: true, pointerId: 1, clientX: 80, clientY: 90 }))
    root.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, isPrimary: true, pointerId: 1, clientX: 80, clientY: 90 }))
    await flush(20)
    assert.ok(Math.abs(model.value.x - 0.2) < 1e-9)
    assert.ok(Math.abs(model.value.y - 0.2) < 1e-9)
    assert.ok(Math.abs(model.value.width - 0.6) < 1e-9)
    assert.ok(Math.abs(model.value.height - 0.7) < 1e-9)
    assert.equal(commits.length, 1)

    // Drag NW past origin (-10, -10) => clamped to (0, 0)
    const nw = document.querySelector('[data-testid="office-region-handle-nw"]')
    nw.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, isPrimary: true, pointerId: 2, clientX: 20, clientY: 20 }))
    root.dispatchEvent(new PointerEvent("pointermove", { bubbles: true, isPrimary: true, pointerId: 2, clientX: -10, clientY: -10 }))
    root.dispatchEvent(new PointerEvent("pointerup", { bubbles: true, isPrimary: true, pointerId: 2, clientX: -10, clientY: -10 }))
    await flush(20)
    assert.ok(Math.abs(model.value.x - 0) < 1e-9)
    assert.ok(Math.abs(model.value.y - 0) < 1e-9)
    assert.ok(Math.abs(model.value.width - 0.8) < 1e-9)
    assert.ok(Math.abs(model.value.height - 0.9) < 1e-9)

    // Drag E handle then cancel with Escape => restores rect
    const beforeCancel = { ...model.value }
    const eHandle = document.querySelector('[data-testid="office-region-handle-e"]')
    eHandle.dispatchEvent(new PointerEvent("pointerdown", { bubbles: true, button: 0, isPrimary: true, pointerId: 3, clientX: 80, clientY: 40 }))
    root.dispatchEvent(new PointerEvent("pointermove", { bubbles: true, isPrimary: true, pointerId: 3, clientX: 50, clientY: 40 }))
    root.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }))
    await flush(20)
    assert.deepEqual(model.value, beforeCancel)
    assert.equal(cancels.length, 1)
    assert.ok(changes.length >= 3)
  } finally {
    await mounted.cleanup()
  }
})

// 5. OfficeRegionAnnotator color swatch min-width
test("OfficeRegionAnnotator color input reserves a visible >=24px swatch width", () => {
  const annotator = read("packages/vue-ui/src/components/OfficeRegionAnnotator.vue")
  assert.match(annotator, /\.office-region-annotator__color input\[type="color"\][\s\S]*?flex:\s*0 0 30px/u)
  assert.match(annotator, /\.office-region-annotator__color input\[type="color"\][\s\S]*?min-width:\s*28px/u)
})

// 6. SchemaBuilder contrast, label-content-name-mismatch and sticky header
test("SchemaBuilder passes WCAG AA badge contrast, label-content-name matching, and sticky header styling", async () => {
  const css = read("packages/vue-ui/src/styles/schema-builder.css")
  assert.match(css, /\.sb-table__head th\s*\{[\s\S]*?position:\s*sticky;[\s\S]*?inset-block-start:\s*0;/u)
  assert.match(css, /\.sb-drag-handle\s*\{[\s\S]*?z-index:\s*1;/u)

  for (const type of ["number", "integer", "boolean", "enum", "object"]) {
    const blockMatch = css.match(
      new RegExp(`\\.sb-type-badge\\[data-type="${type}"\\][^{]*\\{([\\s\\S]*?)\\}`, "u"),
    )
    assert.ok(blockMatch, `missing badge CSS for ${type}`)
    const bgMatch = blockMatch[1].match(/background:\s*light-dark\((oklch\([^)]+\))/u)
    const fgMatch = blockMatch[1].match(/color:\s*light-dark\((oklch\([^)]+\)),\s*(oklch\([^)]+\))\)/u)
    assert.ok(bgMatch && fgMatch, `missing light-dark oklch colors for ${type}`)
    const lightRatio = contrastRatio(
      oklchToSrgb(...parseOklch(fgMatch[1])),
      oklchToSrgb(...parseOklch(bgMatch[1])),
    )
    const darkRatio = contrastRatio(
      oklchToSrgb(...parseOklch(fgMatch[2])),
      oklchToSrgb(0.22, 0.02, 0),
    )
    assert.ok(lightRatio >= 4.5, `${type} light contrast ${lightRatio.toFixed(2)}:1 < 4.5:1`)
    assert.ok(darkRatio >= 4.5, `${type} dark contrast ${darkRatio.toFixed(2)}:1 < 4.5:1`)
  }

  const mounted = mountDom(() =>
    h(SchemaBuilder, {
      schema: {
        properties: [
          { id: "f1", name: "amount", type: "number" },
          { id: "f2", name: "active", type: "boolean" },
        ],
      },
    }),
  )
  try {
    await flush(30)
    const triggers = [...document.querySelectorAll('[data-testid="schema-type-trigger"]')]
    assert.equal(triggers.length, 2)
    for (const trigger of triggers) {
      const visible = trigger.textContent.trim().toLowerCase()
      const aria = (trigger.getAttribute("aria-label") ?? "").toLowerCase()
      assert.ok(
        aria.includes(visible),
        `trigger aria-label "${aria}" must include visible text "${visible}"`,
      )
    }
  } finally {
    await mounted.cleanup()
  }
})

// 7. FileSystem Escape closes preview + Delete key & context menu
test("FileSystem closes preview on Escape and supports Delete key and context menu actions when writable", async () => {
  const items = [
    { id: "doc1", name: "contract.pdf", kind: "file", size: 1024, mime: "application/pdf" },
  ]
  const deleted = []
  const readOnly = ref(false)
  const mounted = mountDom(() =>
    h(FileSystem, {
      items,
      readOnly: readOnly.value,
      onDeleteItem: (item) => deleted.push(item.id),
    }),
  )
  try {
    await flush(30)
    const tile = document.querySelector('[data-item-id="doc1"]')
    assert.ok(tile)

    // Open preview and close with Escape on document
    tile.dispatchEvent(new MouseEvent("dblclick", { bubbles: true, cancelable: true }))
    await flush(30)
    assert.ok(document.querySelector('[role="dialog"]'))
    const backdrop = document.querySelector(".fs-preview-backdrop")
    assert.equal(backdrop?.getAttribute("data-office-theme"), "light")
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true, cancelable: true }))
    await flush(30)
    assert.equal(document.querySelector('[role="dialog"]'), null)

    // Select and press Delete when writable
    tile.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }))
    await flush(20)
    tile.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true, cancelable: true }))
    await flush(20)
    assert.deepEqual(deleted, ["doc1"])

    // Context menu shows Delete when writable
    tile.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 40, clientY: 40 }))
    await flush(20)
    assert.ok(document.querySelector('[data-testid="file-system-context-menu"]'))
    document.querySelector('[data-testid="file-system-context-delete"]').click()
    await flush(20)
    assert.deepEqual(deleted, ["doc1", "doc1"])

    // Read-only disables Delete key and hides context menu delete
    readOnly.value = true
    await flush(20)
    tile.dispatchEvent(new KeyboardEvent("keydown", { key: "Delete", bubbles: true, cancelable: true }))
    await flush(20)
    assert.deepEqual(deleted, ["doc1", "doc1"])
    tile.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true, clientX: 40, clientY: 40 }))
    await flush(20)
    assert.ok(document.querySelector('[data-testid="file-system-context-menu"]'))
    assert.equal(document.querySelector('[data-testid="file-system-context-delete"]'), null)
  } finally {
    await mounted.cleanup()
  }
})

// 8. DocumentViewerSidebar default-closed in narrow (<768px) uncontrolled containers
test("DocumentViewerSidebar defaults closed in narrow uncontrolled containers and stays open when controlled or wide", async (t) => {
  const resize = installResizeObserver()
  t.after(resize.restore)

  const narrow = measuredContainer(520)
  const wide = measuredContainer(960)
  t.after(() => {
    narrow.remove()
    wide.remove()
  })

  const mounted = mountDom(() =>
    h("div", [
      h(DocumentViewerSidebar, { container: narrow }, () => "narrow auto"),
      h(DocumentViewerSidebar, { container: narrow, open: true }, () => "narrow controlled"),
      h(DocumentViewerSidebar, { container: wide }, () => "wide auto"),
    ]),
  )
  try {
    await flush(60)
    const [narrowAuto, narrowControlled, wideAuto] = [
      ...document.querySelectorAll('[data-testid="document-viewer-sidebar"]'),
    ]
    assert.equal(narrowAuto.dataset.sidebarMode, "overlay")
    assert.equal(narrowAuto.dataset.sidebarOpen, "false")
    assert.equal(narrowControlled.dataset.sidebarMode, "overlay")
    assert.equal(narrowControlled.dataset.sidebarOpen, "true")
    assert.equal(wideAuto.dataset.sidebarMode, "inline")
    assert.equal(wideAuto.dataset.sidebarOpen, "true")
  } finally {
    await mounted.cleanup()
  }
})

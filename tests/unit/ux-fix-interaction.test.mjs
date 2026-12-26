import assert from "node:assert/strict"
import test from "node:test"

const interaction = await import(
  new URL("../../packages/office-interaction/dist/index.js", import.meta.url).href
)

function withGlobalOverrides(overrides, run) {
  const previous = new Map()
  for (const [key, value] of Object.entries(overrides)) {
    const desc = Object.getOwnPropertyDescriptor(globalThis, key)
    previous.set(key, desc)
    if (value === undefined) {
      delete globalThis[key]
    } else {
      Object.defineProperty(globalThis, key, {
        value,
        configurable: true,
        writable: true,
      })
    }
  }
  const restore = () => {
    for (const [key, desc] of previous) {
      if (desc === undefined) {
        delete globalThis[key]
      } else {
        Object.defineProperty(globalThis, key, desc)
      }
    }
  }
  return Promise.resolve()
    .then(run)
    .finally(restore)
}

function createDownloadMocks() {
  const calls = []
  let createdBlob = null
  const mockUrl = {
    createObjectURL(blob) {
      createdBlob = blob
      calls.push("createObjectURL")
      return "blob:ux-fix-mock"
    },
    revokeObjectURL(url) {
      calls.push(`revokeObjectURL:${url}`)
    },
  }
  const anchor = {
    href: "",
    download: "",
    rel: "",
    style: {},
    click() {
      calls.push(`click:${this.download}:${this.href}`)
    },
    remove() {
      calls.push("remove")
    },
  }
  const mockDocument = {
    createElement(tag) {
      calls.push(`createElement:${tag}`)
      return anchor
    },
    body: {
      appendChild(node) {
        calls.push(node === anchor ? "appendChild:anchor" : "appendChild:other")
      },
      removeChild() {
        calls.push("removeChild")
      },
    },
  }
  class MockBlob {
    constructor(parts, opts) {
      this.parts = parts
      this.type = opts?.type
    }
  }
  return {
    calls,
    getCreatedBlob: () => createdBlob,
    globals: {
      document: mockDocument,
      URL: mockUrl,
      Blob: MockBlob,
    },
  }
}

function leafPaths(value, prefix = "", result = new Map()) {
  for (const [key, child] of Object.entries(value)) {
    const path = prefix ? `${prefix}.${key}` : key
    if (typeof child === "string") {
      result.set(path, child)
    } else if (child && typeof child === "object") {
      leafPaths(child, path, result)
    }
  }
  return result
}

test("isOfficeSaveCancelledError recognizes AbortError instances only", () => {
  const err = new Error("The user aborted a request.")
  err.name = "AbortError"
  assert.equal(interaction.isOfficeSaveCancelledError(err), true)
  assert.equal(interaction.isOfficeSaveCancelledError({ name: "AbortError" }), true)
  assert.equal(interaction.isOfficeSaveCancelledError(new Error("disk full")), false)
  assert.equal(interaction.isOfficeSaveCancelledError(null), false)
  assert.equal(interaction.isOfficeSaveCancelledError("AbortError"), false)
})

test("saveBytesToLocal falls back to download-link on picker AbortError when fallbackOnAbort is true", async () => {
  const mocks = createDownloadMocks()
  await withGlobalOverrides(
    {
      ...mocks.globals,
      showSaveFilePicker: async () => {
        const err = new Error("Failed to execute 'showSaveFilePicker' on 'Window': The user aborted a request.")
        err.name = "AbortError"
        throw err
      },
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([1, 2, 3]), {
        fileName: "report.docx",
        mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        fallbackOnAbort: true,
      })
      assert.deepEqual(result, {
        method: "download-link",
        byteLength: 3,
        fileName: "report.docx",
      })
      assert.deepEqual(mocks.calls, [
        "createObjectURL",
        "createElement:a",
        "appendChild:anchor",
        "click:report.docx:blob:ux-fix-mock",
        "remove",
        "revokeObjectURL:blob:ux-fix-mock",
      ])
    },
  )
})

test("saveBytesToLocal skips native showSaveFilePicker in automated browsers (webdriver=true) unless fallbackOnAbort is false", async () => {
  let pickerCalls = 0
  const rawPicker = async () => {
    pickerCalls += 1
    const err = new Error("stalled headless abort")
    err.name = "AbortError"
    throw err
  }
  // Bound functions report `function () { [native code] }` via Function.prototype.toString.call.
  const nativeLikePicker = rawPicker.bind(null)

  const mocks = createDownloadMocks()
  await withGlobalOverrides(
    {
      ...mocks.globals,
      navigator: { webdriver: true },
      showSaveFilePicker: nativeLikePicker,
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([7, 8, 9]), {
        fileName: "deck.pptx",
      })
      assert.deepEqual(result, {
        method: "download-link",
        byteLength: 3,
        fileName: "deck.pptx",
      })
      assert.equal(pickerCalls, 0, "native picker must be skipped in automated browser")
      assert.ok(mocks.calls.includes("click:deck.pptx:blob:ux-fix-mock"))

      await assert.rejects(
        () => interaction.saveBytesToLocal(new Uint8Array([7]), {
          fileName: "deck.pptx",
          fallbackOnAbort: false,
        }),
        (err) => err && err.name === "AbortError",
      )
      assert.equal(pickerCalls, 1, "explicit fallbackOnAbort: false must invoke picker and propagate AbortError")
    },
  )
})

test("saveBytesToLocal still invokes non-native picker mocks under webdriver=true", async () => {
  let pickerCalls = 0
  const mocks = createDownloadMocks()
  await withGlobalOverrides(
    {
      ...mocks.globals,
      navigator: { webdriver: true },
      showSaveFilePicker: async () => {
        pickerCalls += 1
        return {
          name: "saved.xlsx",
          async createWritable() {
            return {
              async write() {},
              async close() {},
            }
          },
        }
      },
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([1, 2]), {
        fileName: "model.xlsx",
      })
      assert.deepEqual(result, {
        method: "file-system-access",
        byteLength: 2,
        fileName: "saved.xlsx",
      })
      assert.equal(pickerCalls, 1)
    },
  )
})

test("saveBytesToLocal falls back cleanly on pickerTimeoutMs and still honors AbortSignal", async () => {
  const mocks = createDownloadMocks()
  await withGlobalOverrides(
    {
      ...mocks.globals,
      showSaveFilePicker: () => new Promise(() => {}),
    },
    async () => {
      const started = Date.now()
      const result = await interaction.saveBytesToLocal(new Uint8Array([4, 5]), {
        fileName: "notes.pdf",
        pickerTimeoutMs: 30,
      })
      const elapsed = Date.now() - started
      assert.deepEqual(result, {
        method: "download-link",
        byteLength: 2,
        fileName: "notes.pdf",
      })
      assert.ok(elapsed < 1000, `expected quick timeout fallback, got ${elapsed}ms`)

      const controller = new AbortController()
      const pending = interaction.saveBytesToLocal(new Uint8Array([4, 5]), {
        fileName: "notes.pdf",
        fallbackOnAbort: true,
        pickerTimeoutMs: 5000,
        signal: controller.signal,
      })
      setTimeout(() => controller.abort(), 15)
      await assert.rejects(
        () => pending,
        (err) => interaction.isOfficeSaveCancelledError(err),
      )
    },
  )
})

test("officeMessagesZhCN provides complete, polished Chinese localization for drop alerts, dialogs, and CSV states", () => {
  const en = leafPaths(interaction.officeMessagesEn)
  const zh = leafPaths(interaction.officeMessagesZhCN)
  assert.equal(en.size, zh.size)

  const placeholderRe = /\{[a-zA-Z0-9_]+\}/gu
  for (const [key, enValue] of en) {
    assert.ok(zh.has(key), `missing zh-CN key: ${key}`)
    const zhValue = zh.get(key)
    assert.ok(zhValue.trim().length > 0, `empty zh-CN value for ${key}`)
    const enPlaceholders = (enValue.match(placeholderRe) ?? []).sort()
    const zhPlaceholders = (zhValue.match(placeholderRe) ?? []).sort()
    assert.deepEqual(zhPlaceholders, enPlaceholders, `placeholder mismatch for ${key}`)
    assert.equal(/\.\.\./u.test(zhValue), false, `zh-CN should use typographic ellipsis for ${key}: ${zhValue}`)
  }

  for (const locale of ["zh", "zh-CN", "zh-Hans", "zh_CN"]) {
    const m = interaction.resolveOfficeMessages(locale)
    assert.match(m.xlsx.viewer.unsupportedDrop, /仅支持.*\.xlsx.*\.csv/u)
    assert.match(m.pptx.viewer.unsupportedDrop, /仅支持.*\.pptx/u)
    assert.equal(m.pdf.viewer.unsupportedDrop, "仅支持 PDF 文件")
    assert.match(m.docx.viewer.unsupportedFile, /仅支持 Word.*\.docx/u)
    assert.equal(m.xlsx.clipboard.noDocument, "下载失败：当前环境没有可用的文档对象。")
    assert.equal(m.vueUi.boundingBox.setNull, "设为空值")
    assert.equal(m.vueUi.signaturePad.exporting, "正在导出…")
    assert.match(m.vueUi.csvViewer.parseError, /[\u4e00-\u9fff]/u)
    assert.match(m.vueUi.csvViewer.unterminatedQuote, /[\u4e00-\u9fff]/u)
    assert.match(m.vueUi.csvViewer.emptyTitle, /[\u4e00-\u9fff]/u)
    assert.match(m.vueUi.csvViewer.errorTitle, /[\u4e00-\u9fff]/u)
    assert.match(m.pdf.editor.dialogs.documentProperties, /[\u4e00-\u9fff]/u)
  }
})

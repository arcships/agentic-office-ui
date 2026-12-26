import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import test from "node:test"

const packageRoot = new URL("../../packages/office-interaction/", import.meta.url)
const interaction = await import(new URL("dist/index.js", packageRoot).href)

function makeProposal(overrides = {}) {
  return {
    id: overrides.id ?? "prop-1",
    batchId: overrides.batchId ?? "batch-1",
    format: overrides.format ?? "docx",
    status: overrides.status ?? "pending",
    summary: overrides.summary ?? "Replace greeting",
    author: overrides.author ?? "agent",
    createdAt: overrides.createdAt ?? "2026-01-01T00:00:00.000Z",
    ...(overrides.beforePreview !== undefined ? { beforePreview: overrides.beforePreview } : {}),
    ...(overrides.afterPreview !== undefined ? { afterPreview: overrides.afterPreview } : {}),
    ...(overrides.metadata !== undefined ? { metadata: overrides.metadata } : {}),
    ...(overrides.target !== undefined ? { target: overrides.target } : {}),
  }
}

test("dist declarations export editable session and agent contract without forbidden imports", () => {
  const declaration = readFileSync(new URL("dist/index.d.ts", packageRoot), "utf8")
  for (const symbol of [
    "OfficeEditApplyMode",
    "OfficeProposalStatus",
    "OfficeSaveMode",
    "OfficeEditProposal",
    "OfficeAgentToolParameterSchema",
    "OfficeAgentToolDefinition",
    "OfficeAgentToolCall",
    "OfficeAgentTransactionInput",
    "OfficeAgentToolCallResult",
    "OfficeAgentTransactionResult",
    "OfficeExportBytesOptions",
    "OfficeSaveLocalOptions",
    "OfficeSaveLocalResult",
    "OfficeEditableSessionState",
    "OfficeEditableSession",
    "createOfficeProposalStore",
    "validateOfficeAgentToolCall",
    "saveBytesToLocal",
    "formatOfficeEditableSessionError",
    "createOfficeTransactionId",
  ]) {
    assert.match(declaration, new RegExp(`\\b${symbol}\\b`, "u"), `missing export: ${symbol}`)
  }
  assert.doesNotMatch(declaration, /(?:@arcships\/office-runtime|\bvue\b|\.vue)/u)
})

test("createOfficeTransactionId and formatOfficeEditableSessionError behave safely", () => {
  const defaultId = interaction.createOfficeTransactionId()
  const customId = interaction.createOfficeTransactionId("prop")
  assert.match(defaultId, /^txn_.+/u)
  assert.match(customId, /^prop_.+/u)
  assert.notEqual(defaultId, interaction.createOfficeTransactionId())
  assert.throws(() => interaction.createOfficeTransactionId("   "), /prefix/u)

  assert.equal(interaction.formatOfficeEditableSessionError(new Error("boom")), "boom")
  assert.equal(interaction.formatOfficeEditableSessionError("  plain message  "), "plain message")
  assert.equal(interaction.formatOfficeEditableSessionError({ message: "from object" }), "from object")
  assert.equal(interaction.formatOfficeEditableSessionError(new Error("   "), "fallback"), "fallback")
  assert.equal(interaction.formatOfficeEditableSessionError(null, "fallback"), "fallback")
})

test("createOfficeProposalStore manages lifecycle, batching, immutability, and subscribers", () => {
  const store = interaction.createOfficeProposalStore()
  const events = []
  const unsubscribe = store.subscribe((proposals) => {
    events.push(proposals.map((p) => `${p.id}:${p.status}`))
  })

  const metadata = { cell: "A1" }
  const added = store.add(makeProposal({ id: "p1", batchId: "b1", metadata }))
  metadata.cell = "Z9"
  assert.equal(added.metadata.cell, "A1")
  assert.equal(store.getById("p1").metadata.cell, "A1")
  assert.throws(() => {
    added.metadata.cell = "B2"
  }, /read only|not extensible/u)

  // Duplicate ID throws and does not emit
  assert.throws(() => store.add(makeProposal({ id: "p1", batchId: "b1" })), /duplicate/u)
  assert.equal(events.length, 1)

  // Invalid addMany is atomic
  assert.throws(() => store.addMany([
    makeProposal({ id: "p2", batchId: "b1" }),
    makeProposal({ id: "p1", batchId: "b1" }),
  ]), /duplicate/u)
  assert.equal(store.getById("p2"), undefined)
  assert.equal(events.length, 1)

  store.addMany([
    makeProposal({ id: "p2", batchId: "b1" }),
    makeProposal({ id: "p3", batchId: "b2" }),
    makeProposal({ id: "p4", batchId: "b2" }),
  ])
  assert.equal(store.getAll().length, 4)
  assert.equal(store.getPending().length, 4)
  assert.deepEqual(store.getByBatch("b1").map((p) => p.id), ["p1", "p2"])

  // Single accept/reject transitions only from pending
  assert.equal(store.accept("p1"), true)
  assert.equal(store.accept("p1"), false)
  assert.equal(store.reject("p1"), false)
  assert.equal(store.getById("p1").status, "accepted")

  assert.equal(store.reject("missing"), false)
  assert.equal(store.accept("missing"), false)

  // Batch accept/reject
  assert.equal(store.acceptAll("b1"), 1)
  assert.equal(store.acceptAll("b1"), 0)
  assert.equal(store.getById("p2").status, "accepted")
  assert.equal(store.getPending().length, 2)

  assert.equal(store.rejectAll("b2"), 2)
  assert.equal(store.rejectAll(), 0)
  assert.equal(store.getById("p3").status, "rejected")
  assert.equal(store.getById("p4").status, "rejected")
  assert.equal(store.getPending().length, 0)

  // Remove and clear
  assert.equal(store.remove("p1"), true)
  assert.equal(store.remove("p1"), false)
  assert.equal(store.clear("b2"), 2)
  assert.equal(store.clear("b2"), 0)
  assert.equal(store.getAll().length, 1)

  const eventCountBeforeUnsub = events.length
  unsubscribe()
  assert.equal(store.clear(), 1)
  assert.equal(events.length, eventCountBeforeUnsub)
})

test("createOfficeProposalStore validates initial proposals and enforces batch-less acceptAll/rejectAll", () => {
  assert.throws(
    () => interaction.createOfficeProposalStore([makeProposal({ id: "dup" }), makeProposal({ id: "dup" })]),
    /duplicate/u,
  )
  assert.throws(
    () => interaction.createOfficeProposalStore([makeProposal({ format: "csv" })]),
    /format/u,
  )
  assert.throws(
    () => interaction.createOfficeProposalStore([makeProposal({ status: "merged" })]),
    /status/u,
  )

  const store = interaction.createOfficeProposalStore([
    makeProposal({ id: "a", batchId: "b1" }),
    makeProposal({ id: "b", batchId: "b2" }),
    makeProposal({ id: "c", batchId: "b2", status: "rejected" }),
  ])
  assert.equal(store.acceptAll(), 2)
  assert.equal(store.getById("a").status, "accepted")
  assert.equal(store.getById("b").status, "accepted")
  assert.equal(store.getById("c").status, "rejected")
})

test("validateOfficeAgentToolCall enforces name, required, additionalProperties, types, enums, and bounds", () => {
  const definition = {
    name: "xlsx.setCell",
    format: "xlsx",
    description: "Set a cell value",
    parameters: {
      type: "object",
      additionalProperties: false,
      required: ["sheet", "cell", "value"],
      properties: {
        sheet: { type: "string", minLength: 1, maxLength: 31 },
        cell: { type: "string" },
        value: { type: ["string", "number", "boolean", "null"] },
        row: { type: "integer", minimum: 1, maximum: 100 },
        align: { type: "string", enum: ["left", "center", "right"] },
        tags: { type: "array", minItems: 1, maxItems: 3 },
        meta: { type: "object" },
      },
    },
  }

  assert.deepEqual(
    interaction.validateOfficeAgentToolCall(definition, {
      tool: "xlsx.setCell",
      args: { sheet: "Sheet1", cell: "A1", value: 42, row: 2, align: "center", tags: ["kpi"], meta: { ok: true } },
    }),
    { ok: true, errors: [] },
  )

  assert.equal(
    interaction.validateOfficeAgentToolCall(definition, {
      tool: "xlsx.setCell",
      args: { sheet: "Sheet1", cell: "A1", value: null },
    }).ok,
    true,
  )

  const wrongTool = interaction.validateOfficeAgentToolCall(definition, {
    tool: "docx.replace",
    args: { sheet: "Sheet1", cell: "A1", value: "x" },
  })
  assert.equal(wrongTool.ok, false)
  assert.match(wrongTool.errors[0], /mismatch/u)

  const missingReq = interaction.validateOfficeAgentToolCall(definition, {
    tool: "xlsx.setCell",
    args: { sheet: "Sheet1" },
  })
  assert.equal(missingReq.ok, false)
  assert.equal(missingReq.errors.length, 2)

  const extraProp = interaction.validateOfficeAgentToolCall(definition, {
    tool: "xlsx.setCell",
    args: { sheet: "Sheet1", cell: "A1", value: "x", unexpected: true },
  })
  assert.equal(extraProp.ok, false)
  assert.match(extraProp.errors[0], /unexpected/u)

  const badTypesAndBounds = interaction.validateOfficeAgentToolCall(definition, {
    tool: "xlsx.setCell",
    args: {
      sheet: "",
      cell: "A1",
      value: Number.NaN,
      row: 1.5,
      align: "justify",
      tags: [],
      meta: [],
    },
  })
  assert.equal(badTypesAndBounds.ok, false)
  assert.equal(badTypesAndBounds.errors.length, 6)
})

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

test("saveBytesToLocal uses explicit fileHandle via File System Access API", async () => {
  const writes = []
  let closed = false
  const fileHandle = {
    name: "report.docx",
    async createWritable() {
      return {
        async write(data) {
          writes.push(new Uint8Array(data))
        },
        async close() {
          closed = true
        },
      }
    },
  }

  // Pass a subarray with non-zero byteOffset to verify only the slice is written
  const backing = new Uint8Array([9, 1, 2, 3, 9])
  const slice = backing.subarray(1, 4)

  const result = await interaction.saveBytesToLocal(slice, {
    fileName: "ignored.docx",
    fileHandle,
  })
  assert.deepEqual(result, {
    method: "file-system-access",
    byteLength: 3,
    fileName: "report.docx",
  })
  assert.equal(closed, true)
  assert.deepEqual(Array.from(writes[0]), [1, 2, 3])
})

test("saveBytesToLocal uses showSaveFilePicker when available and respects preferFileSystemAccess", async () => {
  const writes = []
  let pickerCalls = 0
  await withGlobalOverrides(
    {
      showSaveFilePicker: async (opts) => {
        pickerCalls += 1
        assert.equal(opts.suggestedName, "budget.xlsx")
        return {
          name: "budget-final.xlsx",
          async createWritable() {
            return {
              async write(data) {
                writes.push(new Uint8Array(data))
              },
              async close() {},
            }
          },
        }
      },
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([10, 20]), {
        fileName: "budget.xlsx",
      })
      assert.deepEqual(result, {
        method: "file-system-access",
        byteLength: 2,
        fileName: "budget-final.xlsx",
      })
      assert.equal(pickerCalls, 1)
      assert.deepEqual(Array.from(writes[0]), [10, 20])

      const skipped = await interaction.saveBytesToLocal(new Uint8Array([10, 20]), {
        fileName: "budget.xlsx",
        preferFileSystemAccess: false,
      })
      assert.equal(skipped.method, "headless-noop")
      assert.equal(pickerCalls, 1)
    },
  )
})

test("saveBytesToLocal propagates AbortError from signal or showSaveFilePicker", async () => {
  const controller = new AbortController()
  controller.abort()
  await assert.rejects(
    () => interaction.saveBytesToLocal(new Uint8Array([1]), { signal: controller.signal }),
    (err) => err && err.name === "AbortError",
  )

  await withGlobalOverrides(
    {
      showSaveFilePicker: async () => {
        const err = new Error("user cancelled")
        err.name = "AbortError"
        throw err
      },
    },
    async () => {
      await assert.rejects(
        () => interaction.saveBytesToLocal(new Uint8Array([1]), { fileName: "cancel.pdf" }),
        (err) => err && err.name === "AbortError",
      )
    },
  )
})

test("saveBytesToLocal falls back to download-link with Blob URL cleanup and handles headless-noop", async () => {
  const calls = []
  let createdBlob = null
  const mockUrl = {
    createObjectURL(blob) {
      createdBlob = blob
      calls.push("createObjectURL")
      return "blob:mock-123"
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

  await withGlobalOverrides(
    {
      showSaveFilePicker: async () => {
        throw new Error("picker denied")
      },
      document: mockDocument,
      URL: mockUrl,
      Blob: MockBlob,
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([4, 5, 6]), {
        fileName: "deck.pptx",
        mimeType: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
      })
      assert.deepEqual(result, {
        method: "download-link",
        byteLength: 3,
        fileName: "deck.pptx",
      })
      assert.equal(createdBlob.type, "application/vnd.openxmlformats-officedocument.presentationml.presentation")
      assert.deepEqual(Array.from(createdBlob.parts[0]), [4, 5, 6])
      assert.deepEqual(calls, [
        "createObjectURL",
        "createElement:a",
        "appendChild:anchor",
        "click:deck.pptx:blob:mock-123",
        "remove",
        "revokeObjectURL:blob:mock-123",
      ])
    },
  )

  await withGlobalOverrides(
    {
      showSaveFilePicker: undefined,
      document: undefined,
    },
    async () => {
      const result = await interaction.saveBytesToLocal(new Uint8Array([7, 8]), {
        fileName: "headless.pdf",
      })
      assert.deepEqual(result, {
        method: "headless-noop",
        byteLength: 2,
        fileName: "headless.pdf",
      })
    },
  )
})

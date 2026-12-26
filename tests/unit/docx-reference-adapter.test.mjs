import assert from "node:assert/strict"
import { readFileSync } from "node:fs"
import test from "node:test"

const fixtures = JSON.parse(readFileSync(
  new URL("../fixtures/office-references/docx-text-revisions.json", import.meta.url),
  "utf8",
))
const docx = await import(new URL("../../packages/docx-core/dist/index.js", import.meta.url).href)
const interaction = await import(new URL("../../packages/office-interaction/dist/index.js", import.meta.url).href)

function modelFromParagraphs(paragraphs) {
  return {
    nodes: paragraphs.map((text) => ({ type: "paragraph", children: [{ type: "text", text }] })),
    metadata: {
      sourceParts: 1,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
    },
  }
}

function context(revision, paragraphs, pageCount = 2) {
  return {
    revision: { format: "docx", documentId: "report.docx", revision },
    model: modelFromParagraphs(paragraphs),
    pageCount,
  }
}

function reference(draft, referenceId = "ref-docx-basic") {
  return interaction.parseOfficeObjectReference({ ...draft, referenceId })
}

const originalContext = context("docx-v1", fixtures.original)
const originalRange = {
  start: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 4 },
  end: { location: { kind: "paragraph", nodeIndex: 1 }, offset: 21 },
}

test("DOCX adapter converts editor ranges, pages, and normalized regions into valid references", () => {
  const draft = docx.createDocxTextReferenceDraft(originalContext, originalRange, {
    fallbackRegion: { space: "page", pageIndex: 0, rect: { x: 0.1, y: 0.2, width: 0.4, height: 0.08 } },
  })
  assert.equal(draft.fingerprint.exactText, "quarterly revenue")
  assert.equal(draft.locator.value.start.path[0].kind, "paragraph")
  assert.equal(docx.docxTextRangeText(originalContext.model, originalRange), "quarterly revenue")
  assert.equal(reference(draft).kind, "text-range")
  draft.reliability.semantic.reasonCodes.push("caller-mutation")
  assert.deepEqual(
    docx.createDocxTextReferenceDraft(originalContext, originalRange).reliability.semantic.reasonCodes,
    ["docx.native-text"],
  )

  const page = reference(docx.createDocxPageReferenceDraft(originalContext, 1), "ref-page")
  assert.equal(page.locator.value.pageIndex, 1)

  const regionValue = { space: "page", pageIndex: 0, rect: { x: 0.2, y: 0.3, width: 0.5, height: 0.2 } }
  const region = reference(docx.createDocxRegionReferenceDraft(originalContext, regionValue), "ref-region")
  assert.deepEqual(region.locator.value, regionValue)
  assert.throws(
    () => docx.createDocxRegionReferenceDraft(originalContext, {
      space: "page",
      pageIndex: 0,
      rect: { x: 0.8, y: 0.3, width: 0.5, height: 0.2 },
    }),
    /normalized page space/u,
  )
})

test("DOCX text references resolve exactly and relocate after paragraph insertion", () => {
  const selected = reference(docx.createDocxTextReferenceDraft(originalContext, originalRange))
  const exact = docx.resolveDocxReference(originalContext, selected)
  assert.equal(exact.status, "exact")
  assert.equal(exact.descriptor.content.text, "quarterly revenue")

  const movedContext = context("docx-v2", fixtures.relocated)
  const moved = docx.resolveDocxReference(movedContext, selected)
  assert.equal(moved.status, "relocated")
  assert.equal(moved.reference.referenceId, selected.referenceId)
  assert.equal(moved.reference.document.revision, "docx-v2")
  assert.equal(moved.reference.locator.value.start.path[0].index, 2)
  assert.deepEqual(moved.reasonCodes, ["docx.revision-changed", "docx.text-quote-match"])
})

test("DOCX same-revision native locators remain usable when a caller omits optional fingerprints", () => {
  const selected = structuredClone(reference(docx.createDocxTextReferenceDraft(originalContext, originalRange)))
  delete selected.fingerprint
  const exact = docx.resolveDocxReference(originalContext, interaction.parseOfficeObjectReference(selected))
  assert.equal(exact.status, "exact")
  assert.equal(exact.descriptor.content.text, "quarterly revenue")
})

test("DOCX resolver reports deletion and equally credible duplicate text without guessing", () => {
  const selected = reference(docx.createDocxTextReferenceDraft(originalContext, originalRange))
  const deleted = docx.resolveDocxReference(context("docx-v2", fixtures.deleted), selected)
  assert.deepEqual(deleted, { status: "not-found", reasonCode: "docx.text-not-found" })

  const ambiguous = docx.resolveDocxReference(context("docx-v2", fixtures.ambiguous), selected)
  assert.equal(ambiguous.status, "ambiguous")
  assert.equal(ambiguous.candidates.length, 2)
  assert.deepEqual(ambiguous.reasonCodes, ["docx.multiple-text-matches"])
})

test("DOCX table-cell paths round-trip through the current model", () => {
  const tableModel = {
    nodes: [{
      type: "table",
      rows: [{ cells: [{
        type: "table-cell",
        nodes: [{ type: "paragraph", children: [{ type: "text", text: "Cell value" }] }],
      }] }],
    }],
    metadata: originalContext.model.metadata,
  }
  const tableContext = { ...originalContext, model: tableModel }
  const range = {
    start: {
      location: { kind: "table-cell", tableIndex: 0, rowIndex: 0, cellIndex: 0, paragraphIndex: 0 },
      offset: 0,
    },
    end: {
      location: { kind: "table-cell", tableIndex: 0, rowIndex: 0, cellIndex: 0, paragraphIndex: 0 },
      offset: 4,
    },
  }
  const selected = reference(docx.createDocxTextReferenceDraft(tableContext, range), "ref-cell-text")
  assert.deepEqual(selected.locator.value.start.path.map((segment) => segment.kind), [
    "table", "row", "cell", "paragraph",
  ])
  assert.equal(docx.resolveDocxReference(tableContext, selected).status, "exact")
})

test("DOCX page and manual region stay exact only within the same pagination revision", () => {
  const page = reference(docx.createDocxPageReferenceDraft(originalContext, 0), "ref-page")
  const region = reference(docx.createDocxRegionReferenceDraft(originalContext, {
    space: "page",
    pageIndex: 0,
    rect: { x: 0.1, y: 0.1, width: 0.3, height: 0.2 },
  }), "ref-region")
  assert.equal(docx.resolveDocxReference(originalContext, page).status, "exact")
  assert.equal(docx.resolveDocxReference(originalContext, region).status, "exact")
  assert.deepEqual(docx.resolveDocxReference(context("docx-v2", fixtures.original), page), {
    status: "unsupported",
    reasonCode: "docx.reflow-requires-reselection",
  })
  assert.equal(docx.resolveDocxReference(context("docx-v2", fixtures.original), region).status, "unsupported")
})

test("DOCX page and region references with anchorText re-resolve across reflow", () => {
  const regionRect = { space: "page", pageIndex: 1, rect: { x: 0.1, y: 0.2, width: 0.4, height: 0.1 } }
  const anchorText = { exactText: "quarterly revenue", prefix: "Our ", suffix: " grew" }
  const anchoredRegion = reference(
    docx.createDocxRegionReferenceDraft(originalContext, regionRect, { anchorText }),
    "ref-anchored-region",
  )
  const anchoredPage = reference(
    docx.createDocxPageReferenceDraft(originalContext, 1, { anchorText }),
    "ref-anchored-page",
  )

  // Same revision stays exact without using the text anchor.
  assert.equal(docx.resolveDocxReference(originalContext, anchoredRegion).status, "exact")
  assert.equal(docx.resolveDocxReference(originalContext, anchoredPage).status, "exact")

  // After paragraph insertion and page reflow (even shrinking pageCount), anchor relocates.
  const movedContext = context("docx-v2", fixtures.relocated, 1)
  for (const candidate of [anchoredRegion, anchoredPage]) {
    const moved = docx.resolveDocxReference(movedContext, candidate)
    assert.equal(moved.status, "relocated")
    assert.equal(moved.reference.referenceId, candidate.referenceId)
    assert.equal(moved.reference.document.revision, "docx-v2")
    assert.equal(moved.reference.kind, "text-range")
    assert.equal(moved.reference.source, "native")
    assert.equal(moved.reference.locator.value.start.path[0].index, 2)
    assert.equal(moved.descriptor.content.text, "quarterly revenue")
    assert.deepEqual(moved.reasonCodes, ["docx.revision-changed", "docx.reflow-anchor-relocated"])
    assert.equal(interaction.parseOfficeObjectReference(moved.reference).kind, "text-range")
  }

  // Ambiguous duplicate anchors report ambiguous without guessing.
  const ambiguous = docx.resolveDocxReference(context("docx-v2", fixtures.ambiguous), anchoredRegion)
  assert.equal(ambiguous.status, "ambiguous")
  assert.equal(ambiguous.candidates.length, 2)
  assert.deepEqual(ambiguous.reasonCodes, ["docx.multiple-text-matches"])

  // Deleted anchor reports not-found.
  const deleted = docx.resolveDocxReference(context("docx-v2", fixtures.deleted), anchoredPage)
  assert.deepEqual(deleted, { status: "not-found", reasonCode: "docx.text-not-found" })
})

test("DOCX image, table and comment locators round-trip and relocate across structural revisions", () => {
  const model = {
    nodes: [
      {
        type: "paragraph",
        children: [
          { type: "text", text: "Before " },
          { type: "image", alt: "Revenue chart", widthPx: 320, heightPx: 180 },
        ],
      },
      {
        type: "table",
        rows: [{
          cells: [{
            type: "table-cell",
            nodes: [{ type: "paragraph", children: [{ type: "text", text: "Cell value" }] }],
          }],
        }],
      },
    ],
    metadata: {
      ...originalContext.model.metadata,
      comments: [{ id: 7, author: "Ada", text: "Please revise this sentence." }],
    },
  }
  const richContext = { revision: originalContext.revision, model, pageCount: 2 }

  const image = reference(docx.createDocxImageReferenceDraft(richContext, {
    paragraph: { kind: "paragraph", nodeIndex: 0 },
    childIndex: 1,
  }), "ref-image")
  assert.equal(image.kind, "image")
  assert.deepEqual(image.locator.value.paragraphPath, [{ kind: "paragraph", index: 0 }])
  assert.equal(image.locator.value.childIndex, 1)
  const imageResult = docx.resolveDocxReference(richContext, image)
  assert.equal(imageResult.status, "exact")
  assert.equal(imageResult.descriptor.label, "Image: Revenue chart")

  const table = reference(docx.createDocxTableReferenceDraft(richContext, 1), "ref-table")
  assert.equal(table.kind, "table")
  assert.deepEqual(table.locator.value.path, [{ kind: "table", index: 1 }])
  assert.equal(docx.resolveDocxReference(richContext, table).status, "exact")

  const comment = reference(docx.createDocxCommentReferenceDraft(richContext, {
    commentId: "7",
    anchor: { kind: "paragraph", nodeIndex: 0 },
  }), "ref-comment")
  assert.equal(comment.kind, "comment")
  assert.deepEqual(comment.locator.value.anchorPath, [{ kind: "paragraph", index: 0 }])
  assert.equal(docx.resolveDocxReference(richContext, comment).descriptor.content.text, "Please revise this sentence.")

  const movedContext = { ...richContext, revision: { ...originalContext.revision, revision: "docx-v2" } }
  for (const candidate of [image, table, comment]) {
    const moved = docx.resolveDocxReference(movedContext, candidate)
    assert.equal(moved.status, "relocated")
    assert.equal(moved.reference.referenceId, candidate.referenceId)
    assert.equal(moved.reference.document.revision, "docx-v2")
    assert.deepEqual(moved.reasonCodes, ["docx.revision-changed", "docx.locator-stable"])
  }

  assert.throws(
    () => docx.createDocxImageReferenceDraft(richContext, {
      paragraph: { kind: "paragraph", nodeIndex: 0 },
      childIndex: 0,
    }),
    /image child/u,
  )
  assert.throws(() => docx.createDocxTableReferenceDraft(richContext, 0), /table 0/u)
  assert.throws(
    () => docx.createDocxCommentReferenceDraft(richContext, { commentId: "99" }),
    /comment 99/u,
  )

  const missingTable = structuredClone(table)
  missingTable.locator.value.path[0].index = 0
  assert.deepEqual(docx.resolveDocxReference(richContext, interaction.parseOfficeObjectReference(missingTable)), {
    status: "not-found",
    reasonCode: "docx.table-not-found",
  })
})

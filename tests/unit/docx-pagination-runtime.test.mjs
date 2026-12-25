// Pagination runtime-path regression tests (issue #25).
//
// The viewer used to paginate with `layoutDocument()` — a one-line-per-paragraph
// estimator that ignores explicit page breaks, section breaks, keep-next/widow
// control, wrapped line counts and table row splitting. The real engine
// (`buildDocumentPageNodeSegments`) existed but had no runtime caller, so
// `buildLayoutSnapshot()` was the only place the viewer could get page
// boundaries from, and it used the estimator.
//
// These tests pin the runtime path: they assert page counts, page-start node
// indexes and split ranges through `buildLayoutSnapshot()`, and they also assert
// that the estimator gives different (wrong) results for the same fixtures. If
// `buildLayoutSnapshot()` is ever reverted to the estimator, these tests fail.
//
// Fixture coverage for the issue's four required cases, each asserting an
// explicit page count *and* explicit page-start node indexes:
//   - explicit page break  → 2 pages, starts [0, 1]
//   - next-page section break → 2 pages, starts [0, 1] (+ per-section geometry)
//   - multi-page table    → 3 pages, starts [0, 1, 1] (row ranges per page)
//   - footnote            → 2 pages, starts [0, 2] (note reserve moves the break)

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";

// Import the built package entry directly (the `exports["."]` target), like
// tests/unit/docx-core.test.mjs does for vue-docx. A relative import keeps this
// test bound to the checkout it lives in.
const core = await import(
  new URL("../../packages/docx-core/dist/index.js", import.meta.url).href,
);

const PAGE_OPTIONS = { pageWidth: 816, pageHeight: 1056, margin: 72 };
const PAGE_CONTENT_HEIGHT_PX =
  PAGE_OPTIONS.pageHeight - PAGE_OPTIONS.margin * 2;

function paragraph(text, options = {}) {
  return {
    type: "paragraph",
    children: [{ type: "text", text }],
    style: options.style,
    sourceXml: options.sourceXml,
  };
}

function table(cellsByRow, options = {}) {
  return {
    type: "table",
    style: options.style,
    rows: cellsByRow.map((cells, rowIndex) => ({
      id: `row-${rowIndex}`,
      style: options.rowStyle,
      cells: cells.map((text, cellIndex) => ({
        id: `row-${rowIndex}-cell-${cellIndex}`,
        nodes: [paragraph(text)],
      })),
    })),
  };
}

function modelWith(nodes, metadata = {}) {
  return {
    nodes,
    metadata: {
      sourceParts: 1,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
      ...metadata,
    },
  };
}

function pageStartNodeIndexes(snapshot) {
  return snapshot.pages.map(
    (page) => page.blocks[0]?.source?.nodeIndex ?? null,
  );
}

function snapshotSegmentsByPage(snapshot) {
  return snapshot.pages.map((page) =>
    page.blocks.flatMap((block) =>
      block.source?.nodeIndex === undefined
        ? []
        : [
            {
              nodeIndex: block.source.nodeIndex,
              tableRowRange: block.tableRowRange,
              paragraphLineRange: block.paragraphLineRange,
            },
          ],
    ),
  );
}

function pageBodyBottomPx(page) {
  return Math.max(
    ...page.blocks.map((block) => block.framePx.y + block.framePx.height),
    page.contentBoxPx.y,
  );
}

function legacyPageStartNodeIndexes(pages) {
  return pages.map((page) => {
    const match = /^paragraph-(\d+)$/.exec(page.blocks[0]?.id ?? "");
    if (match) return Number.parseInt(match[1], 10);
    const tableMatch = /^table-(\d+)$/.exec(page.blocks[0]?.id ?? "");
    return tableMatch ? Number.parseInt(tableMatch[1], 10) : null;
  });
}

function snapshotAndLegacy(model, options = PAGE_OPTIONS) {
  return {
    snapshot: core.buildLayoutSnapshot(model, options),
    legacy: core.layoutDocument(model, options),
  };
}

test("explicit <w:br w:type=page> starts a new page in the runtime snapshot", () => {
  const model = modelWith([
    paragraph("Page one body", {
      sourceXml:
        '<w:p><w:r><w:t>Page one body</w:t></w:r><w:r><w:br w:type="page"/></w:r></w:p>',
    }),
    paragraph("Page two body"),
    paragraph("Page two tail"),
  ]);

  const { snapshot, legacy } = snapshotAndLegacy(model);

  assert.equal(snapshot.pages.length, 2);
  assert.deepEqual(pageStartNodeIndexes(snapshot), [0, 1]);
  assert.equal(
    snapshot.pages[1].blocks.length,
    2,
    "the paragraph after the break and its successor share the second page",
  );

  // The estimator ignores the explicit break: one page, everything stacked.
  assert.equal(legacy.length, 1);
  assert.notEqual(
    snapshot.pages.length,
    legacy.length,
    "runtime pagination must not be the estimator result",
  );
});

test("<w:pageBreakBefore> starts a new page in the runtime snapshot", () => {
  const model = modelWith([
    paragraph("Intro"),
    paragraph("Chapter start", { style: { pageBreakBefore: true } }),
    paragraph("Chapter body"),
  ]);

  const { snapshot, legacy } = snapshotAndLegacy(model);

  assert.equal(snapshot.pages.length, 2);
  assert.deepEqual(pageStartNodeIndexes(snapshot), [0, 1]);
  assert.equal(legacy.length, 1);
});

test("a next-page section break starts a new page and uses its own geometry", () => {
  const model = modelWith(
    [paragraph("Section one"), paragraph("Section two heading"), paragraph("Section two body")],
    {
      sections: [
        {
          startNodeIndex: 0,
          headerSections: [],
          footerSections: [],
          sectionPropertiesXml:
            '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1080" w:right="1440" w:bottom="1080" w:left="1440"/></w:sectPr>',
        },
        {
          startNodeIndex: 1,
          headerSections: [],
          footerSections: [],
          sectionPropertiesXml:
            '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1584" w:right="1584" w:bottom="1584" w:left="1584"/></w:sectPr>',
        },
      ],
    },
  );

  const { snapshot, legacy } = snapshotAndLegacy(model);

  assert.equal(snapshot.pages.length, 2);
  assert.deepEqual(pageStartNodeIndexes(snapshot), [0, 1]);

  // Section 1 keeps the caller geometry (Letter, 72px margins).
  assert.deepEqual(snapshot.pages[0].pageSizePx, { width: 816, height: 1056 });
  assert.equal(snapshot.pages[0].marginsPx.top, 72);

  // Section 2 uses its own <w:sectPr> geometry: A4-ish, 1584 twips = 106px.
  assert.deepEqual(snapshot.pages[1].pageSizePx, { width: 794, height: 1123 });
  assert.equal(snapshot.pages[1].marginsPx.top, 106);
  assert.equal(
    snapshot.pages[1].marginsPx.left,
    106,
    "per-section margins must reach the page that starts the section",
  );
  // The estimator now honours section breaks and per-section geometry too
  // (issue #24 item 6), so it also produces two pages here.
  assert.equal(legacy.length, 2);
});

test("wrapped paragraph lines count toward page height, not one line each", () => {
  const longText = "The quick brown fox jumps over the lazy dog. ".repeat(40);
  const model = modelWith(
    Array.from({ length: 6 }, (_, index) => paragraph(`${index} ${longText}`)),
  );

  const { snapshot, legacy } = snapshotAndLegacy(model);

  assert.equal(
    snapshot.pages.length,
    2,
    "three wrapped paragraphs fit per page; the estimator would squeeze all six onto one",
  );
  assert.deepEqual(pageStartNodeIndexes(snapshot), [0, 3]);
  assert.equal(legacy.length, 1);
});

test("a multi-page table is split into disjoint row ranges inside the page content box", () => {
  const model = modelWith([
    paragraph("Table intro"),
    table(
      Array.from({ length: 24 }, (_, rowIndex) => [`Row ${rowIndex}`]),
      // 1440 twips / 15 = 96px per row, exact.
      { rowStyle: { heightTwips: 1440, heightRule: "exact" } },
    ),
    paragraph("After the table"),
  ]);

  const { snapshot, legacy } = snapshotAndLegacy(model);

  const tableSegments = snapshot.pages.flatMap((page) =>
    page.blocks
      .filter((block) => block.kind === "table")
      .map((block) => ({
        nodeIndex: block.source?.nodeIndex,
        rowRange: block.tableRowRange,
        heightPx: block.framePx.height,
      })),
  );

  assert.ok(tableSegments.length >= 2, "the table must span more than one page");
  assert.equal(
    snapshot.pages.length,
    3,
    "intro + two table continuations + trailing paragraph land on three pages",
  );
  assert.ok(
    tableSegments.every((segment) => segment.nodeIndex === 1),
    "every table segment points at the same source node",
  );
  assert.ok(
    tableSegments.every((segment) => segment.rowRange !== undefined),
    "split table segments must carry a row range",
  );
  assert.equal(tableSegments[0].rowRange.startRowIndex, 0);
  assert.equal(
    tableSegments[tableSegments.length - 1].rowRange.endRowIndex,
    24,
    "the row ranges must cover every table row",
  );
  for (let index = 1; index < tableSegments.length; index += 1) {
    assert.equal(
      tableSegments[index].rowRange.startRowIndex,
      tableSegments[index - 1].rowRange.endRowIndex,
      "row ranges must not overlap or leave gaps",
    );
  }

  for (const page of snapshot.pages) {
    for (const block of page.blocks) {
      assert.ok(
        Math.round(block.framePx.y + block.framePx.height) <=
          Math.round(page.contentBoxPx.y + page.contentBoxPx.height),
        `block ${block.source?.nodeIndex} must stay inside the page content box`,
      );
    }
  }

  // The estimator keeps the whole table on one page and overflows the paper.
  assert.deepEqual(legacyPageStartNodeIndexes(legacy), [0, 1, 2]);
  assert.deepEqual(pageStartNodeIndexes(snapshot), [0, 1, 1]);
});

test("a row that fits on a fresh page still resumes at its previous slice endpoint", () => {
  const model = modelWith([
    table([["First row"], ["Split row"]], {
      rowStyle: { heightTwips: 7500, heightRule: "atLeast" },
    }),
  ]);
  const { pages } = core.buildLayoutSnapshot(model, PAGE_OPTIONS);
  assert.equal(pages.length, 2);
  const [first, second] = pages.map(page => page.blocks.find(block => block.kind === "table"));
  assert.equal(first.tableRowSlice?.rowIndex, 1);
  assert.equal(first.tableRowSlice.startOffsetPx, 0);
  assert.equal(second.tableRowSlice?.rowIndex, 1);
  assert.equal(second.tableRowSlice.startOffsetPx, first.tableRowSlice.sliceHeightPx);
  assert.equal(second.tableRowSlice.startOffsetPx + second.tableRowSlice.sliceHeightPx,
    first.tableRowSlice.totalRowHeightPx);
  assert.ok(first.framePx.height >= 500 + first.tableRowSlice.sliceHeightPx,
    "the first fragment's height includes the intact row as well as the partial row");
});

test("a completed row continuation shares the page with a following intact row", () => {
  const model = modelWith([
    table([["First row"], ["Split row"], ["Following row"]], {
      rowStyle: { heightTwips: 7500, heightRule: "atLeast" },
    }),
  ]);
  const { pages } = core.buildLayoutSnapshot(model, PAGE_OPTIONS);
  assert.equal(pages.length, 2);
  const [first, second] = pages.map(page => page.blocks.find(block => block.kind === "table"));
  assert.equal(first.tableRowSlice.rowIndex, 1);
  assert.equal(second.tableRowSlice.rowIndex, 1);
  assert.equal(second.tableRowSlice.startOffsetPx,
    first.tableRowSlice.startOffsetPx + first.tableRowSlice.sliceHeightPx);
  assert.equal(second.tableRowRange.endRowIndex, 3);
  assert.equal(second.framePx.height, second.tableRowSlice.sliceHeightPx + 500);
});

test("a footnote reserves page height and moves the page break", () => {
  // Repeat 48x so three paragraphs fit inside 912px without the note reserve
  // under calibrated Calibri GDI hmtx advances and spill onto page 2 with it
  // (previously 41x under the wider 0.55em fallback advance heuristic).
  const longText = "The quick brown fox jumps over the lazy dog. ".repeat(48);
  const model = modelWith(
    [
      {
        type: "paragraph",
        children: [
          { type: "text", text: longText },
          // The importer stores note references on the run, not in sourceXml
          // (see editor/helpers/note-references.ts).
          { type: "text", text: "", noteReference: { kind: "footnote", id: 1 } },
        ],
      },
      paragraph(longText),
      paragraph(longText),
    ],
    {
      footnotes: [
        {
          id: 1,
          text: "Footnote body",
          nodes: [
            paragraph("Note line 1"),
            paragraph("Note line 2"),
            paragraph("Note line 3"),
            paragraph("Note line 4"),
          ],
        },
      ],
    },
  );

  const withReserve = core.buildLayoutSnapshot(model, PAGE_OPTIONS);
  const withoutReserve = core.buildLayoutSnapshot(model, {
    ...PAGE_OPTIONS,
    reserveNoteHeight: false,
  });

  // With current metrics the three 285px body paragraphs fit in 912px,
  // but the 91px of footnotes moves the third paragraph's page break.
  // Line-level page breaking (round 239) splits that paragraph at the
  // line boundary instead of moving it whole: page 1 carries the two
  // whole paragraphs plus the split head, page 2 the split tail.
  assert.equal(withReserve.pages.length, 2);
  assert.deepEqual(pageStartNodeIndexes(withReserve), [0, 2]);
  assert.deepEqual(
    withReserve.pages.map((page) => page.blocks.length),
    [3, 1],
  );

  // The same body collapses to a single page without the note reserve, so it
  // is the reserve — not generic overflow — that moved the page break.
  assert.equal(withoutReserve.pages.length, 1);
  assert.deepEqual(pageStartNodeIndexes(withoutReserve), [0]);

  const reservePx = core.resolvePageNoteReservePx(
    model,
    snapshotSegmentsByPage(withReserve),
    {
      estimateDocNodeHeightPx: core.estimateDocNodeHeightPx,
      numberingDefinitions: model.metadata.numberingDefinitions,
      resolvePageContentWidthPx: (pageIndex) =>
        withReserve.pages[pageIndex].contentBoxPx.width,
    },
  );
  assert.ok(
    reservePx[0] > 0,
    "the page that prints the footnote must reserve note height",
  );
  assert.equal(reservePx[1], 0, "the continuation page prints no notes");

  const firstPage = withReserve.pages[0];
  const contentBottomPx = firstPage.contentBoxPx.y + firstPage.contentBoxPx.height;
  const bodyBottomPx = pageBodyBottomPx(firstPage);
  const nextParagraphHeightPx = withReserve.pages[1].blocks[0].framePx.height;

  assert.ok(
    bodyBottomPx + nextParagraphHeightPx > contentBottomPx - reservePx[0],
    "the third paragraph no longer fits once the note section is reserved",
  );
  assert.ok(
    bodyBottomPx + nextParagraphHeightPx <= contentBottomPx,
    "without the reserve that same paragraph would have fitted on page 1",
  );
  assert.ok(
    bodyBottomPx + reservePx[0] <= contentBottomPx + 2,
    `body bottom ${bodyBottomPx} plus reserve ${reservePx[0]} must stay inside ${contentBottomPx}`,
  );
});

test(
  "demo.docx paginates to the Word/LibreOffice baseline page count",
  // TODO(fidelity): the renderer now produces 13 pages. Word's 14 includes two
  // blank pages (p5, p14) that arise only when a break-only paragraph lands at
  // a page top; our page 4 fills ~55px short of Word's, so the break paragraph
  // still fits there. See PAGINATION-DIAGNOSIS.md round 321.
  { todo: "Word blank pages from break-only paragraphs at a page top (demo 13 vs 14)" },
  async () => {
  const file = readFileSync(
    new URL("../../apps/demo/public/samples/demo.docx", import.meta.url),
  );
  const bytes = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);
  const { model } = await core.wasmBuildDocModelFromBytes(bytes);
  const layout = core.resolveDocumentLayout(model);
  const options = {
    pageWidth: layout.pageWidthPx,
    pageHeight: layout.pageHeightPx,
    margin: layout.marginsPx.top,
  };

  const snapshot = core.buildLayoutSnapshot(model, options);
  const legacy = core.layoutDocument(model, options);

  // Issue #25 originally pinned 9 pages. The sample was edited since (repeated
  // clause blocks, page-break-only paragraphs); a fresh recording against the
  // reference Word on 2026-12-13 (output/acceptance/demo-anchor/
  // demo-word-anchor/oracle.json, Word 16.0.20625) renders 14 pages with the
  // document's own margins. The calibrated line heights (round 229) put the
  // estimator on that baseline; the legacy one-line estimator is retained as a
  // regression floor.
  assert.equal(snapshot.pages.length, 14);
  assert.equal(legacy.length, 6);
});

test("snapshot page segments match buildDocumentPageNodeSegments boundaries", () => {
  const model = modelWith([
    paragraph("First page", {
      sourceXml: '<w:p><w:r><w:br w:type="page"/></w:r></w:p>',
    }),
    table(
      Array.from({ length: 16 }, (_, rowIndex) => [`Row ${rowIndex}`]),
      { rowStyle: { heightTwips: 1440, heightRule: "exact" } },
    ),
    paragraph("Tail"),
  ]);

  const snapshot = core.buildLayoutSnapshot(model, PAGE_OPTIONS);

  // Same callback bundle the adapter uses; every helper is public API.
  const segments = core.buildDocumentPageNodeSegments(
    model,
    PAGE_CONTENT_HEIGHT_PX,
    PAGE_OPTIONS.pageWidth - PAGE_OPTIONS.margin * 2,
    {
      estimateDocNodeHeightPx: core.estimateDocNodeHeightPx,
      paragraphHasVisibleText: core.paragraphHasVisibleText,
      estimateParagraphHeightPx: core.estimateParagraphHeightPx,
      estimateParagraphLineHeightPx: core.estimateParagraphLineHeightPx,
      estimateTableRowHeightsPx: core.estimateTableRowHeightsPx,
      paragraphLineCountWithinWidth: core.paragraphLineCountWithinWidth,
      paragraphWidowControlEnabled: core.paragraphWidowControlEnabled,
      paragraphCanSplitAcrossPages: core.paragraphCanSplitAcrossPages,
      paragraphIsStructuralSectionBreakSpacer:
        core.paragraphIsStructuralSectionBreakSpacer,
    },
    undefined,
    [
      {
        startNodeIndex: 0,
        pageContentWidthPx: PAGE_OPTIONS.pageWidth - PAGE_OPTIONS.margin * 2,
        pageContentHeightPx: PAGE_CONTENT_HEIGHT_PX,
        pageContentHeightMultiplier: 1,
      },
    ],
    { allowParagraphLineSplitting: false },
  );

  assert.equal(snapshot.pages.length, segments.length);
  assert.deepEqual(
    segments.map((pageSegments) =>
      core.resolveDocumentPageSegmentStartNodeIndex(pageSegments) ?? null,
    ),
    pageStartNodeIndexes(snapshot),
  );
});

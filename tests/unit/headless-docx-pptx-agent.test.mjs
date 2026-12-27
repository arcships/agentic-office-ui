import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { createRequire, register } from "node:module";
import { dirname, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..");
const docxRequire = createRequire(resolve(rootDir, "packages/docx-core/package.json"));
const { strToU8, zipSync } = docxRequire("fflate");

const docxCoreIndexUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/index.js"),
).href;
const docxCoreAgentUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/agent/index.js"),
).href;
const pptxCoreEditorUrl = pathToFileURL(
  resolve(rootDir, "packages/pptx-core/dist/editor.js"),
).href;
const officeInteractionUrl = pathToFileURL(
  resolve(rootDir, "packages/office-interaction/src/index.ts"),
).href;

const resolveHookUrl = `data:text/javascript,${encodeURIComponent(`
  export async function resolve(specifier, context, nextResolve) {
    if (specifier === "@arcships/office-interaction") {
      return { url: ${JSON.stringify(officeInteractionUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core") {
      return { url: ${JSON.stringify(docxCoreIndexUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core/agent") {
      return { url: ${JSON.stringify(docxCoreAgentUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/pptx-core/editor") {
      return { url: ${JSON.stringify(pptxCoreEditorUrl)}, shortCircuit: true };
    }
    if (
      specifier.startsWith(".") &&
      context.parentURL?.includes("/office-interaction/src/") &&
      !specifier.endsWith(".ts")
    ) {
      return nextResolve(specifier + ".ts", context);
    }
    return nextResolve(specifier, context);
  }
`)}`;
register(resolveHookUrl, import.meta.url);

const docxCore = await import(docxCoreIndexUrl);
const docxAgent = await import(docxCoreAgentUrl);
const pptxEditor = await import(pptxCoreEditorUrl);

const FIXED_DATE = "2026-12-27T01:00:00.000Z";
const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

function buildFixtureDocxBytes() {
  const p0Xml = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Quarterly Report</w:t></w:r></w:p>`;
  const p1Xml = `<w:p><w:r><w:t xml:space="preserve">Hello old world from DOCX.</w:t></w:r></w:p>`;
  const tblXml =
    `<w:tbl>` +
    `<w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    `<w:tr><w:tc><w:p><w:r><w:t>Metric</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>Value</w:t></w:r></w:p></w:tc></w:tr>` +
    `<w:tr><w:tc><w:p><w:r><w:t>Revenue</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>100</w:t></w:r></w:p></w:tc></w:tr>` +
    `</w:tbl>`;
  const sectPrXml = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`;
  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:document xmlns:w="${WORD_NS}"><w:body>${p0Xml}${p1Xml}${tblXml}${sectPrXml}</w:body></w:document>`;
  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<w:styles xmlns:w="${WORD_NS}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`;
  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `</Types>`;
  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;
  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;

  return zipSync({
    "[Content_Types].xml": strToU8(contentTypesXml),
    "_rels/.rels": strToU8(rootRelsXml),
    "word/_rels/document.xml.rels": strToU8(docRelsXml),
    "word/document.xml": strToU8(documentXml),
    "word/styles.xml": strToU8(stylesXml),
  });
}

function paragraphText(node) {
  return (node?.children ?? [])
    .filter((c) => c.type === "text")
    .map((c) => c.text)
    .join("");
}

function findFirstParagraphIndex(model, predicate = () => true) {
  for (let i = 0; i < model.nodes.length; i += 1) {
    const node = model.nodes[i];
    if (node?.type === "paragraph" && predicate(node, i)) return i;
  }
  return -1;
}

function buildFixturePptxBytes() {
  const deck = pptxEditor.createBlankPptxDeck({ title: "Headless Deck", slideCount: 1 });
  const slide = deck.slides[0];
  const title = pptxEditor.createTextboxElement(slide, {
    role: "title",
    text: "Initial Slide Title",
    fontSize: 32,
    bold: true,
    box: { x: pptxEditor.pxToEmu(64), y: pptxEditor.pxToEmu(48), width: pptxEditor.pxToEmu(800), height: pptxEditor.pxToEmu(80) },
  });
  pptxEditor.runPptxTransaction(deck, [{ type: "add_element", slideId: slide.id, element: title }]);
  return pptxEditor.exportPptxDeckBytes(deck, { mode: "rewrite" });
}

test("DOCX root and agent subpath re-export createDocxAgentSession", () => {
  assert.equal(typeof docxCore.createDocxAgentSession, "function");
  assert.equal(typeof docxAgent.createDocxAgentSession, "function");
  assert.equal(docxCore.createDocxAgentSession, docxAgent.createDocxAgentSession);
});

test("Headless DOCX session full round-trip: review/reject/accept/immediate/conflict/undo/redo/toBytes/dispose", async () => {
  const sourceBytes = buildFixtureDocxBytes();
  const session = await docxAgent.createDocxAgentSession(sourceBytes, {
    fileName: "report.docx",
    documentId: "docx-rt-1",
    defaultAuthor: "copilot",
    clock: () => new Date(FIXED_DATE),
  });

  assert.equal(session.format, "docx");
  assert.equal(session.defaultExportFormat, "docx");
  assert.equal(session.isConvertedFromLegacy, false);
  assert.equal(session.getAgentTools().length, 11);

  const rev0 = session.getDocumentRevision();
  assert.equal(rev0.format, "docx");
  assert.equal(rev0.documentId, "docx-rt-1");
  assert.equal(rev0.revision, "0");

  // 1. Review mode apply (replace paragraph text + edit table cell)
  const reviewTxn = await session.applyAgentTransaction({
    id: "batch-rev-1",
    calls: [
      { tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "new" } },
      { tool: "edit_table_cells", args: { tableIndex: 0, cells: [{ rowIndex: 1, cellIndex: 1, text: "250" }] } },
    ],
  });
  assert.equal(reviewTxn.applied, true);
  assert.equal(reviewTxn.mode, "review");
  assert.equal(reviewTxn.proposals.length, 2);
  assert.equal(session.getPendingProposals().length, 2);
  assert.ok(session.getTrackedChanges().length >= 2);
  assert.notEqual(session.getDocumentRevision().revision, rev0.revision);

  // 2. Reject paragraph proposal -> restores original text
  assert.equal(session.rejectProposal(reviewTxn.proposals[0].id), true);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello old world from DOCX.");
  assert.equal(session.getPendingProposals().length, 1);

  // 3. Accept table cell proposal -> keeps "250"
  assert.equal(session.acceptProposal(reviewTxn.proposals[1].id), true);
  const tableNode = session.getModel().nodes[2];
  assert.equal(paragraphText(tableNode.rows[1].cells[1].nodes[0]), "250");
  assert.equal(session.getPendingProposals().length, 0);

  // 4. Undo/redo accept decision
  assert.equal(session.undo(), true);
  assert.equal(session.getPendingProposals().length, 1);
  assert.equal(session.redo(), true);
  assert.equal(session.getPendingProposals().length, 0);

  // 5. Immediate mode apply -> mutates directly without creating proposals
  const immTxn = await session.applyAgentTransaction(
    {
      id: "batch-imm-1",
      calls: [
        { tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "modern" } },
      ],
    },
    { mode: "immediate" },
  );
  assert.equal(immTxn.applied, true);
  assert.equal(immTxn.mode, "immediate");
  assert.equal(immTxn.proposals.length, 0);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello modern world from DOCX.");

  // 6. expectedRevision conflict check (single + concurrent serialized queue)
  const beforeConflictRev = session.getDocumentRevision().revision;
  const conflictTxn = await session.applyAgentTransaction({
    expectedRevision: "stale-rev",
    calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "modern", text: "broken" } }],
  });
  assert.equal(conflictTxn.applied, false);
  assert.equal(conflictTxn.errorCode, "REVISION_CONFLICT");
  assert.deepEqual(conflictTxn.results, []);
  assert.deepEqual(conflictTxn.proposals, []);
  assert.equal(conflictTxn.documentRevision?.revision, beforeConflictRev);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello modern world from DOCX.");

  const [c1, c2] = await Promise.all([
    session.applyAgentTransaction(
      {
        expectedRevision: beforeConflictRev,
        calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "modern", text: "winner" } }],
      },
      { mode: "immediate" },
    ),
    session.applyAgentTransaction(
      {
        expectedRevision: beforeConflictRev,
        calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "modern", text: "loser" } }],
      },
      { mode: "immediate" },
    ),
  ]);
  const outcomes = [c1, c2];
  assert.equal(outcomes.filter((r) => r.applied).length, 1);
  assert.equal(outcomes.filter((r) => r.errorCode === "REVISION_CONFLICT").length, 1);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello winner world from DOCX.");

  // 7. Undo/redo immediate mutation
  assert.equal(session.undo(), true);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello modern world from DOCX.");
  assert.equal(session.redo(), true);
  assert.equal(paragraphText(session.getModel().nodes[1]), "Hello winner world from DOCX.");

  // 8. Export toBytes() and re-parse through a fresh session
  const exported = await session.toBytes();
  assert.ok(exported instanceof Uint8Array && exported.byteLength > 0);
  const reopened = await docxAgent.createDocxAgentSession(exported, { fileName: "exported.docx" });
  assert.equal(paragraphText(reopened.getModel().nodes[1]), "Hello winner world from DOCX.");
  assert.equal(paragraphText(reopened.getModel().nodes[2].rows[1].cells[1].nodes[0]), "250");
  await reopened.dispose();

  // 9. saveToLocal in Node headless
  const saved = await session.saveToLocal({ fileName: "report-updated" });
  assert.equal(saved.method, "headless-noop");
  assert.equal(saved.fileName, "report-updated.docx");
  assert.ok(saved.byteLength > 0);

  // 10. dispose() guard
  await session.dispose();
  assert.equal(session.isDisposed(), true);
  const afterDispose = await session.applyAgentTransaction({
    calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 1, text: "nope" } }],
  });
  assert.equal(afterDispose.applied, false);
  assert.equal(afterDispose.errorCode, "SESSION_DISPOSED");
  assert.equal(session.undo(), false);
  assert.equal(session.redo(), false);
  assert.equal(session.acceptProposal("any"), false);
  assert.equal(session.rejectProposal("any"), false);
  assert.equal(session.acceptAllProposals(), 0);
  assert.equal(session.rejectAllProposals(), 0);
  await assert.rejects(() => session.toBytes(), { errorCode: "SESSION_DISPOSED" });

  // 11. Blob source & Symbol.asyncDispose support
  const blobSession = await docxAgent.createDocxAgentSession(new Blob([sourceBytes]), {
    fileName: "from-blob.docx",
  });
  assert.equal(blobSession.format, "docx");
  await blobSession[Symbol.asyncDispose]();
  assert.equal(blobSession.isDisposed(), true);
});

test("Headless DOCX session opens legacy .rtf and .wps fixtures and exports valid .docx", async () => {
  const cases = [
    { file: "office-rtf-contract.rtf", expectedFormat: "rtf" },
    { file: "legacy-wps-notice.wps", expectedFormat: "wps" },
  ];
  for (const item of cases) {
    const filePath = resolve(rootDir, "tests/wps-ofd-corpus/files", item.file);
    if (!existsSync(filePath)) continue;
    const raw = readFileSync(filePath);
    const session = await docxAgent.createDocxAgentSession({ bytes: raw, fileName: item.file });
    assert.equal(session.format, "docx");
    assert.equal(session.sourceFormat, item.expectedFormat);
    assert.equal(session.defaultExportFormat, "docx");
    assert.equal(session.isConvertedFromLegacy, true);

    const pIdx = findFirstParagraphIndex(session.getModel(), (n) => paragraphText(n).trim().length > 0);
    assert.ok(pIdx >= 0, `expected non-empty paragraph in ${item.file}`);
    const marker = `Edited-${item.expectedFormat}`;
    const txn = await session.applyAgentTransaction(
      { calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: pIdx, text: marker } }] },
      { mode: "immediate" },
    );
    assert.equal(txn.applied, true);

    const exported = await session.toBytes();
    const reopened = await docxAgent.createDocxAgentSession(exported, { fileName: `${item.expectedFormat}.docx` });
    assert.equal(reopened.sourceFormat, "docx");
    assert.ok(
      reopened.getModel().nodes.some((n) => n.type === "paragraph" && paragraphText(n).includes(marker)),
      `expected exported ${item.file} to retain edit`,
    );
    await reopened.dispose();
    await session.dispose();
  }
});

test("Headless PPTX session full round-trip: review/reject/accept/immediate/conflict/undo/redo/toBytes/dispose", async () => {
  const sourceBytes = buildFixturePptxBytes();
  const session = await pptxEditor.createPptxAgentSession(sourceBytes, {
    fileName: "deck.pptx",
    documentId: "pptx-rt-1",
    defaultAuthor: "copilot",
    clock: () => new Date(FIXED_DATE),
  });

  assert.equal(session.format, "pptx");
  assert.equal(session.sourceFormat, "pptx");
  assert.equal(session.defaultExportFormat, "pptx");
  assert.equal(session.isConvertedFromLegacy, false);
  assert.equal(session.getAgentTools().length, 17);

  const deck0 = session.getDeck();
  const slide0Id = deck0.slides[0].id;
  const titleElId = deck0.slides[0].elements[0].id;
  const rev0 = session.getDocumentRevision();
  assert.equal(rev0.format, "pptx");
  assert.equal(rev0.documentId, "pptx-rt-1");

  // 1. Review mode apply (update title text + add textbox)
  const reviewTxn = await session.applyAgentTransaction({
    id: "pptx-batch-rev",
    calls: [
      { tool: "update_element_text", args: { elementId: titleElId, text: "Proposed Title" } },
      {
        tool: "add_textbox",
        args: {
          slideId: slide0Id,
          text: "Review Note",
          box: { x: 100000, y: 1200000, width: 3000000, height: 600000 },
        },
      },
    ],
  });
  assert.equal(reviewTxn.applied, true);
  assert.equal(reviewTxn.mode, "review");
  assert.equal(reviewTxn.proposals.length, 2);
  assert.equal(session.getPendingProposals().length, 2);

  // 2. Reject added textbox -> element removed
  assert.equal(session.rejectProposal(reviewTxn.proposals[1].id), true);
  assert.equal(session.getDeck().slides[0].elements.length, 1);
  assert.equal(session.getPendingProposals().length, 1);

  // 3. Accept title update -> text preserved
  assert.equal(session.acceptProposal(reviewTxn.proposals[0].id), true);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Proposed Title");
  assert.equal(session.getPendingProposals().length, 0);

  // 4. Immediate mode apply
  const immTxn = await session.applyAgentTransaction(
    {
      calls: [{ tool: "update_element_text", args: { elementId: titleElId, text: "Final Title" } }],
    },
    { mode: "immediate" },
  );
  assert.equal(immTxn.applied, true);
  assert.equal(immTxn.mode, "immediate");
  assert.equal(immTxn.proposals.length, 0);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Final Title");

  // 5. expectedRevision conflict check (single + concurrent serialized queue)
  const currentRev = session.getDocumentRevision().revision;
  const conflict = await session.applyAgentTransaction({
    expectedRevision: "bad-rev",
    calls: [{ tool: "update_element_text", args: { elementId: titleElId, text: "Should Not Apply" } }],
  });
  assert.equal(conflict.applied, false);
  assert.equal(conflict.errorCode, "REVISION_CONFLICT");
  assert.equal(conflict.documentRevision?.revision, currentRev);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Final Title");

  const [p1, p2] = await Promise.all([
    session.applyAgentTransaction(
      {
        expectedRevision: currentRev,
        calls: [{ tool: "update_element_text", args: { elementId: titleElId, text: "Winner Title" } }],
      },
      { mode: "immediate" },
    ),
    session.applyAgentTransaction(
      {
        expectedRevision: currentRev,
        calls: [{ tool: "update_element_text", args: { elementId: titleElId, text: "Loser Title" } }],
      },
      { mode: "immediate" },
    ),
  ]);
  assert.equal([p1, p2].filter((r) => r.applied).length, 1);
  assert.equal([p1, p2].filter((r) => r.errorCode === "REVISION_CONFLICT").length, 1);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Winner Title");

  // 6. Undo / Redo
  assert.equal(session.undo(), true);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Final Title");
  assert.equal(session.redo(), true);
  assert.equal(pptxEditor.getElementPlainText(session.getDeck().slides[0].elements[0]), "Winner Title");

  // 7. Export toBytes() & re-parse
  const exported = await session.toBytes();
  assert.ok(exported instanceof Uint8Array && exported.byteLength > 0);
  const reopened = await pptxEditor.createPptxAgentSession(exported, { fileName: "out.pptx" });
  assert.equal(pptxEditor.getElementPlainText(reopened.getDeck().slides[0].elements[0]), "Winner Title");
  await reopened.dispose();

  // 8. saveToLocal in Node headless
  const saved = await session.saveToLocal({ fileName: "deck-out" });
  assert.equal(saved.method, "headless-noop");
  assert.equal(saved.fileName, "deck-out.pptx");
  assert.ok(saved.byteLength > 0);

  // 9. dispose() guard
  await session.dispose();
  assert.equal(session.isDisposed(), true);
  const afterDispose = await session.applyAgentTransaction({
    calls: [{ tool: "update_element_text", args: { elementId: titleElId, text: "nope" } }],
  });
  assert.equal(afterDispose.applied, false);
  assert.equal(afterDispose.errorCode, "SESSION_DISPOSED");
  assert.equal(session.undo(), false);
  assert.equal(session.redo(), false);
  assert.equal(session.acceptProposal("any"), false);
  assert.equal(session.rejectProposal("any"), false);
  assert.equal(session.acceptAllProposals(), 0);
  assert.equal(session.rejectAllProposals(), 0);
  await assert.rejects(() => session.toBytes(), { errorCode: "SESSION_DISPOSED" });

  // 10. Blob source & Symbol.asyncDispose
  const blobSession = await pptxEditor.createPptxAgentSession(new Blob([sourceBytes]), {
    fileName: "from-blob.pptx",
  });
  assert.equal(blobSession.format, "pptx");
  await blobSession[Symbol.asyncDispose]();
  assert.equal(blobSession.isDisposed(), true);
});

test("Headless PPTX session opens legacy .odp and .dps fixtures and exports valid .pptx", async () => {
  const cases = [
    { file: "odf-presentation-deck.odp", expectedFormat: "odp" },
    { file: "legacy-wps-roadmap.dps", expectedFormat: "dps" },
  ];
  for (const item of cases) {
    const filePath = resolve(rootDir, "tests/wps-ofd-corpus/files", item.file);
    if (!existsSync(filePath)) continue;
    const raw = readFileSync(filePath);
    const session = await pptxEditor.createPptxAgentSession({ bytes: raw, fileName: item.file });
    assert.equal(session.format, "pptx");
    assert.equal(session.sourceFormat, item.expectedFormat);
    assert.equal(session.defaultExportFormat, "pptx");
    assert.equal(session.isConvertedFromLegacy, true);
    assert.ok(session.getDeck().slides.length >= 1);

    const slideId = session.getDeck().slides[0].id;
    const marker = `Added-${item.expectedFormat}`;
    const txn = await session.applyAgentTransaction(
      {
        calls: [{
          tool: "add_textbox",
          args: {
            slideId,
            text: marker,
            box: { x: 100000, y: 100000, width: 3000000, height: 600000 },
          },
        }],
      },
      { mode: "immediate" },
    );
    assert.equal(txn.applied, true);

    const exported = await session.toBytes();
    const reopened = await pptxEditor.createPptxAgentSession(exported, { fileName: `${item.expectedFormat}.pptx` });
    assert.equal(reopened.sourceFormat, "pptx");
    assert.ok(
      reopened.getDeck().slides[0].elements.some((el) => pptxEditor.getElementPlainText(el).includes(marker)),
      `expected exported ${item.file} to retain textbox edit`,
    );
    await reopened.dispose();
    await session.dispose();
  }
});

test("Built DOCX agent and PPTX editor bundles have zero vue imports and zero office-runtime leaks", () => {
  const docxAgentJs = readFileSync(resolve(rootDir, "packages/docx-core/dist/agent/index.js"), "utf8");
  const docxAgentDts = readFileSync(resolve(rootDir, "packages/docx-core/dist/agent/index.d.ts"), "utf8");
  const pptxEditorJs = readFileSync(resolve(rootDir, "packages/pptx-core/dist/editor.js"), "utf8");
  const pptxEditorDts = readFileSync(resolve(rootDir, "packages/pptx-core/dist/editor.d.ts"), "utf8");

  assert.doesNotMatch(docxAgentJs, /from\s+["']vue["']|import\s+["']vue["']/);
  assert.doesNotMatch(docxAgentDts, /from\s+["']vue["']|@arcships\/office-runtime/);
  assert.doesNotMatch(pptxEditorJs, /from\s+["']vue["']|import\s+["']vue["']/);
  assert.doesNotMatch(pptxEditorDts, /from\s+["']vue["']|@arcships\/office-runtime/);
  assert.doesNotMatch(pptxEditorJs, /\beval\s*\(|\bnew\s+Function\s*\(|\b(?:window|document|DOMParser|Worker)\b/);
});

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createRequire, register } from "node:module";
import { dirname, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..");
const docxRequire = createRequire(resolve(rootDir, "packages/docx-core/package.json"));
const { strFromU8, strToU8, unzipSync, zipSync } = docxRequire("fflate");
const vueRequire = createRequire(resolve(rootDir, "packages/vue-docx/package.json"));
const vueUrl = pathToFileURL(vueRequire.resolve("vue")).href;
const docxCoreIndexUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/index.js"),
).href;
const docxCoreAgentUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/agent/index.js"),
).href;
const officeInteractionUrl = pathToFileURL(
  resolve(rootDir, "packages/office-interaction/src/index.ts"),
).href;
const useDocxAgentSessionUrl = pathToFileURL(
  resolve(rootDir, "packages/vue-docx/src/composables/useDocxAgentSession.ts"),
).href;

// Ensure @arcships/docx-core, @arcships/office-interaction, and vue always
// resolve to this checkout (including isolated git worktrees).
const resolveHookUrl = `data:text/javascript,${encodeURIComponent(`
  export async function resolve(specifier, context, nextResolve) {
    if (specifier === "vue") {
      return { url: ${JSON.stringify(vueUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core") {
      return { url: ${JSON.stringify(docxCoreIndexUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/docx-core/agent") {
      return { url: ${JSON.stringify(docxCoreAgentUrl)}, shortCircuit: true };
    }
    if (specifier === "@arcships/office-interaction") {
      return { url: ${JSON.stringify(officeInteractionUrl)}, shortCircuit: true };
    }
    if (
      specifier.startsWith(".") &&
      (context.parentURL?.includes("/office-interaction/src/") || context.parentURL?.includes("/vue-docx/src/")) &&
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
const { useDocxAgentSession } = await import(useDocxAgentSessionUrl);

const FIXED_DATE = "2026-12-25T12:00:00.000Z";
const WORD_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006";

function buildFixtureDocx() {
  const p0Xml = `<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>Project Proposal</w:t></w:r></w:p>`;
  const p1Xml = `<w:p><w:r><w:t xml:space="preserve">Hello old world from DOCX.</w:t></w:r></w:p>`;
  const p2Xml = `<w:p><w:r><w:t xml:space="preserve">Untouched paragraph with </w:t></w:r><w:r><w:rPr><w:b/></w:rPr><w:t>bold</w:t></w:r><w:r><w:t xml:space="preserve"> formatting.</w:t></w:r></w:p>`;
  const tblXml =
    `<w:tbl>` +
    `<w:tblPr><w:tblW w:w="9000" w:type="dxa"/></w:tblPr>` +
    `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>` +
    `<w:tr><w:trPr><w:tblHeader/></w:trPr>` +
    `<w:tc><w:p><w:r><w:t>Item</w:t></w:r></w:p></w:tc>` +
    `<w:tc><w:p><w:r><w:t>Amount</w:t></w:r></w:p></w:tc>` +
    `</w:tr>` +
    `<w:tr>` +
    `<w:tc><w:p><w:r><w:t>Widget</w:t></w:r></w:p></w:tc>` +
    `<w:tc><w:p><w:r><w:t>100</w:t></w:r></w:p></w:tc>` +
    `</w:tr>` +
    `</w:tbl>`;
  const sdtXml = `<w:sdt><w:sdtPr><w:alias w:val="Meta"/><w:tag w:val="meta"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Preserved SDT</w:t></w:r></w:p></w:sdtContent></w:sdt>`;
  const altContentXml = `<mc:AlternateContent><mc:Choice Requires="wps"><w:p><w:r><w:t>Choice</w:t></w:r></w:p></mc:Choice><mc:Fallback><w:p><w:r><w:t>Fallback</w:t></w:r></w:p></mc:Fallback></mc:AlternateContent>`;
  const sectPrXml = `<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440"/></w:sectPr>`;

  const documentXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:document xmlns:w="${WORD_NS}" xmlns:mc="${MC_NS}">\n` +
    `  <w:body>\n` +
    `    ${p0Xml}\n` +
    `    ${p1Xml}\n` +
    `    ${p2Xml}\n` +
    `    ${tblXml}\n` +
    `    ${sdtXml}\n` +
    `    ${altContentXml}\n` +
    `    ${sectPrXml}\n` +
    `  </w:body>\n` +
    `</w:document>`;

  const stylesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<w:styles xmlns:w="${WORD_NS}"><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`;
  const customXml = `<customData xmlns="urn:example:custom"><keep id="42">exact-bytes</keep></customData>`;
  const mediaBytes = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 1, 2, 3, 4]);
  const contentTypesXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
    `<Default Extension="xml" ContentType="application/xml"/>` +
    `<Default Extension="png" ContentType="image/png"/>` +
    `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>` +
    `</Types>`;
  const rootRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
    `</Relationships>`;
  const docRelsXml =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
    `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>` +
    `</Relationships>`;

  const archive = {
    "[Content_Types].xml": strToU8(contentTypesXml),
    "_rels/.rels": strToU8(rootRelsXml),
    "word/_rels/document.xml.rels": strToU8(docRelsXml),
    "word/document.xml": strToU8(documentXml),
    "word/styles.xml": strToU8(stylesXml),
    "word/media/sample.png": mediaBytes,
    "customXml/item1.xml": strToU8(customXml),
  };
  const bytes = zipSync(archive);

  const model = {
    nodes: [
      {
        type: "paragraph",
        style: { styleId: "Heading1", headingLevel: 1 },
        children: [{ type: "text", text: "Project Proposal" }],
        sourceXml: p0Xml,
      },
      {
        type: "paragraph",
        children: [{ type: "text", text: "Hello old world from DOCX." }],
        sourceXml: p1Xml,
      },
      {
        type: "paragraph",
        children: [
          { type: "text", text: "Untouched paragraph with " },
          { type: "text", text: "bold", style: { bold: true } },
          { type: "text", text: " formatting." },
        ],
        sourceXml: p2Xml,
      },
      {
        type: "table",
        style: { widthTwips: 9000, columnWidthsTwips: [4500, 4500] },
        rows: [
          {
            type: "table-row",
            style: { isHeader: true },
            cells: [
              { type: "table-cell", nodes: [{ type: "paragraph", children: [{ type: "text", text: "Item" }] }] },
              { type: "table-cell", nodes: [{ type: "paragraph", children: [{ type: "text", text: "Amount" }] }] },
            ],
          },
          {
            type: "table-row",
            cells: [
              { type: "table-cell", nodes: [{ type: "paragraph", children: [{ type: "text", text: "Widget" }] }] },
              { type: "table-cell", nodes: [{ type: "paragraph", children: [{ type: "text", text: "100" }] }] },
            ],
          },
        ],
        sourceXml: tblXml,
      },
    ],
    metadata: {
      sourceParts: 7,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [{ id: "Heading1", name: "heading 1", headingLevel: 1 }],
      sectionPropertiesXml: sectPrXml,
    },
  };

  return { bytes, archive, model, blocks: { p0Xml, p1Xml, p2Xml, tblXml, sdtXml, altContentXml, sectPrXml } };
}

function createFixtureWithFormFields() {
  const { model } = buildFixtureDocx();
  model.nodes.push({
    type: "paragraph",
    children: [
      { type: "text", text: "Approve: " },
      {
        type: "form-field",
        fieldType: "checkbox",
        id: 1,
        tag: "approve_flag",
        title: "Approval Checkbox",
        checked: false,
        widget: { name: "approveCheck" },
      },
      { type: "text", text: " Name: " },
      {
        type: "form-field",
        fieldType: "text",
        id: 2,
        tag: "signer_name",
        value: "",
        widget: { name: "signerName", text: { maxLength: 10 } },
      },
      { type: "text", text: " Status: " },
      {
        type: "form-field",
        fieldType: "dropdown",
        id: 3,
        tag: "doc_status",
        value: "Draft",
        options: [
          { displayText: "Draft", value: "Draft" },
          { displayText: "Final", value: "Final" },
        ],
      },
    ],
  });
  return model;
}

function createMockController(initialModel, fileName = "proposal.docx") {
  let currentModel = initialModel;
  const controller = {
    get model() { return currentModel; },
    isDirty: false,
    fileName,
    canUndo: false,
    canRedo: false,
    undo() {},
    redo() {},
    async getDocxBytes() {
      return docxCore.serializeDocx(currentModel);
    },
  };
  return {
    controller,
    setModel(next) { currentModel = next; },
  };
}

function paragraphText(node) {
  return node.children
    .filter((c) => c.type === "text")
    .map((c) => c.text)
    .join("");
}

test("DOCX agent exposes all 23 typed tools (11 core + 12 systematic) and rejects invalid args", () => {
  const names = docxAgent.DOCX_AGENT_TOOLS.map((t) => t.name);
  assert.equal(names.length, 23);
  assert.deepEqual(names.slice(0, 11), [
    "read_document_outline",
    "read_paragraphs",
    "read_table",
    "replace_paragraph_text",
    "insert_paragraph",
    "delete_paragraph",
    "format_text_range",
    "edit_table_cells",
    "insert_table_row",
    "add_comment",
    "set_form_field",
  ]);
  for (const extra of [
    "merge_template",
    "set_page_setup",
    "set_header_footer",
    "insert_section_break",
    "reply_comment",
    "resolve_comment",
    "delete_comment",
    "search_replace",
    "set_paragraph_style",
  ]) {
    assert.ok(names.includes(extra), `missing DOCX tool: ${extra}`);
  }
  for (const tool of docxAgent.DOCX_AGENT_TOOLS) {
    assert.equal(tool.format, "docx");
    assert.equal(tool.parameters.type, "object");
  }

  const { model } = buildFixtureDocx();
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "nonexistent", args: {} }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "replace_paragraph_text", args: { nodeIndex: 1 } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "replace_paragraph_text", args: { nodeIndex: 1, text: "x", extra: 1 } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "insert_paragraph", args: { text: "x", headingLevel: 9 } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "edit_table_cells", args: { tableIndex: 0, cells: [] } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "edit_table_cells", args: { tableIndex: 0, cells: [{ rowIndex: -1, cellIndex: 0, text: "a" }] } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "set_form_field", args: { fieldTag: "x" } }).ok, false);
  assert.equal(docxAgent.validateDocxAgentToolCall({ tool: "format_text_range", args: { nodeIndex: 1, start: 5, end: 2 } }).ok, false);

  const badExec = docxAgent.executeDocxAgentToolCall(model, {
    tool: "replace_paragraph_text",
    args: { nodeIndex: 1, text: 123 },
  });
  assert.equal(badExec.ok, false);
  assert.equal(badExec.model, model);
});

test("read_document_outline, read_paragraphs, and read_table inspect DocModel via index, sourceId, and locator", () => {
  const model = createFixtureWithFormFields();

  const outline = docxAgent.executeDocxAgentToolCall(model, {
    tool: "read_document_outline",
    args: {},
  });
  assert.equal(outline.ok, true);
  assert.equal(outline.data.paragraphCount, 4);
  assert.equal(outline.data.tableCount, 1);
  assert.equal(outline.data.headings.length, 1);
  assert.equal(outline.data.headings[0].text, "Project Proposal");
  assert.equal(outline.data.formFields.length, 3);

  const byLocator = docxAgent.executeDocxAgentToolCall(model, {
    tool: "read_paragraphs",
    args: {
      locator: {
        kind: "structure",
        part: { kind: "body" },
        path: [{ kind: "paragraph", index: 1 }],
      },
      includeRuns: true,
    },
  });
  assert.equal(byLocator.ok, true);
  assert.equal(byLocator.data.paragraphs.length, 1);
  assert.equal(byLocator.data.paragraphs[0].text, "Hello old world from DOCX.");
  assert.equal(byLocator.data.paragraphs[0].runs.length, 1);

  const objIndex = docxCore.createDocxObjectIndex({
    model,
    revision: { format: "docx", documentId: "doc", revision: "0" },
  });
  const firstSourceId = [...objIndex.blockBySourceId.entries()].find(
    ([, block]) => block.details.modelPath?.[0]?.kind === "paragraph" && block.details.modelPath?.[0]?.index === 2,
  )?.[0];
  assert.ok(firstSourceId, "expected object index sourceId for paragraph 2");

  const bySourceId = docxAgent.executeDocxAgentToolCall(model, {
    tool: "read_paragraphs",
    args: { sourceId: firstSourceId },
  });
  assert.equal(bySourceId.ok, true);
  assert.equal(bySourceId.data.paragraphs[0].nodeIndex, 2);

  const table = docxAgent.executeDocxAgentToolCall(model, {
    tool: "read_table",
    args: { tableIndex: 0 },
  });
  assert.equal(table.ok, true);
  assert.equal(table.data.rowCount, 2);
  assert.equal(table.data.colCount, 2);
  assert.equal(table.data.rows[1].cells[0].text, "Widget");
  assert.equal(table.data.rows[1].cells[1].text, "100");
});

test("review mode emits live OOXML w:ins/w:del tracked changes and immediate mode mutates directly", () => {
  const { model } = buildFixtureDocx();

  const reviewRes = docxAgent.executeDocxAgentToolCall(
    model,
    {
      tool: "replace_paragraph_text",
      args: { paragraphIndex: 1, searchText: "old", text: "new" },
    },
    { mode: "review", author: "reviewer-bot", date: FIXED_DATE },
  );
  assert.equal(reviewRes.ok, true);
  assert.equal(reviewRes.mutation.revisionIds.length, 2);

  const p1 = reviewRes.model.nodes[1];
  assert.equal(paragraphText(p1), "Hello new world from DOCX.");
  assert.match(p1.sourceXml, /<w:del\b[^>]*w:author="reviewer-bot"[^>]*w:date="2026-12-25T12:00:00\.000Z"/);
  assert.match(p1.sourceXml, /<w:delText\b[^>]*>old<\/w:delText>/);
  assert.match(p1.sourceXml, /<w:ins\b[^>]*w:author="reviewer-bot"[^>]*w:date="2026-12-25T12:00:00\.000Z"/);
  assert.match(p1.sourceXml, /<w:t\b[^>]*>new<\/w:t>/);

  const collected = docxCore.collectTrackedChangesFromModel(reviewRes.model);
  assert.equal(collected.length, 2);
  assert.deepEqual(
    collected.map((c) => c.kind).sort(),
    ["deletion", "insertion"],
  );
  // Untouched paragraph sourceXml stays reference-identical.
  assert.equal(reviewRes.model.nodes[2].sourceXml, model.nodes[2].sourceXml);

  // Format range in review mode emits w:rPrChange and w:pPrChange.
  const fmtRes = docxAgent.executeDocxAgentToolCall(
    model,
    {
      tool: "format_text_range",
      args: { nodeIndex: 1, start: 6, end: 9, bold: true, color: "#FF0000", align: "center" },
    },
    { mode: "review", author: "formatter", date: FIXED_DATE },
  );
  assert.equal(fmtRes.ok, true);
  assert.match(fmtRes.model.nodes[1].sourceXml, /<w:rPrChange\b/);
  assert.match(fmtRes.model.nodes[1].sourceXml, /<w:pPrChange\b/);
  assert.equal(fmtRes.model.nodes[1].style.align, "center");
  const boldRun = fmtRes.model.nodes[1].children.find((c) => c.type === "text" && c.text === "old");
  assert.equal(boldRun?.style?.bold, true);
  assert.equal(boldRun?.style?.color, "#FF0000");

  // Immediate mode mutates runs and clears sourceXml ONLY on mutated block.
  const immRes = docxAgent.executeDocxAgentToolCall(
    model,
    {
      tool: "replace_paragraph_text",
      args: { nodeIndex: 1, searchText: "old", text: "modern" },
    },
    { mode: "immediate" },
  );
  assert.equal(immRes.ok, true);
  assert.equal(paragraphText(immRes.model.nodes[1]), "Hello modern world from DOCX.");
  assert.equal(immRes.model.nodes[1].sourceXml, undefined);
  assert.equal(immRes.model.nodes[0].sourceXml, model.nodes[0].sourceXml);
  assert.equal(immRes.model.nodes[2].sourceXml, model.nodes[2].sourceXml);
  assert.equal(immRes.model.nodes[3].sourceXml, model.nodes[3].sourceXml);
});

test("set_form_field enforces constraints and supports checkbox/text/dropdown", () => {
  const model = createFixtureWithFormFields();

  const toggle = docxAgent.executeDocxAgentToolCall(
    model,
    { tool: "set_form_field", args: { fieldTag: "approve_flag", checked: true } },
    { mode: "immediate" },
  );
  assert.equal(toggle.ok, true);
  assert.equal(toggle.data.checked, true);

  const tooLong = docxAgent.executeDocxAgentToolCall(model, {
    tool: "set_form_field",
    args: { fieldName: "signerName", value: "WayTooLongNameValue" },
  });
  assert.equal(tooLong.ok, false);
  assert.match(tooLong.error, /maxLength/);

  const badOption = docxAgent.executeDocxAgentToolCall(model, {
    tool: "set_form_field",
    args: { fieldTag: "doc_status", value: "Archived" },
  });
  assert.equal(badOption.ok, false);
  assert.match(badOption.error, /dropdown/);

  const validText = docxAgent.executeDocxAgentToolCall(
    toggle.model,
    { tool: "set_form_field", args: { fieldTag: "signer_name", value: "Alice" } },
    { mode: "immediate" },
  );
  assert.equal(validText.ok, true);
  assert.equal(validText.data.value, "Alice");

  const validDropdown = docxAgent.executeDocxAgentToolCall(
    validText.model,
    { tool: "set_form_field", args: { fieldTag: "doc_status", value: "Final" } },
    { mode: "immediate" },
  );
  assert.equal(validDropdown.ok, true);
  assert.equal(validDropdown.data.value, "Final");
});

test("useDocxAgentSession implements OfficeEditableSession<'docx'> with accept/reject/undo/redo", async () => {
  const fixture = buildFixtureDocx();
  const { controller, setModel } = createMockController(fixture.model);
  const session = useDocxAgentSession(controller, {
    sourceBytes: fixture.bytes,
    documentId: "doc-1",
    fileName: "proposal.docx",
    defaultMode: "review",
    defaultAuthor: "copilot",
    clock: () => new Date(FIXED_DATE),
    setModel,
  });

  assert.equal(session.format, "docx");
  assert.equal(session.getAgentTools().length, 23);

  const states = [];
  const unsubscribe = session.subscribe((s) => states.push(s));

  // Batch 1: replace text in p1 + edit table cell
  const txn1 = await session.applyAgentTransaction({
    id: "batch-1",
    calls: [
      { tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "new" } },
      { tool: "edit_table_cells", args: { tableIndex: 0, cells: [{ rowIndex: 1, cellIndex: 1, text: "250" }] } },
    ],
  });
  assert.equal(txn1.applied, true);
  assert.equal(txn1.proposals.length, 2);
  assert.equal(session.pendingProposals.value.length, 2);
  assert.equal(session.trackedChanges.value.length, 4);

  // Reject paragraph edit -> restores exact original text AND original sourceXml!
  assert.equal(session.rejectProposal(txn1.proposals[0].id), true);
  assert.equal(paragraphText(session.model.value.nodes[1]), "Hello old world from DOCX.");
  assert.equal(session.model.value.nodes[1].sourceXml, fixture.blocks.p1Xml);
  assert.equal(session.pendingProposals.value.length, 1);

  // Accept table edit -> unwraps w:ins/w:del and keeps "250"
  assert.equal(session.acceptProposal(txn1.proposals[1].id), true);
  const tableNode = session.model.value.nodes[3];
  assert.equal(paragraphText(tableNode.rows[1].cells[1].nodes[0]), "250");
  assert.equal(session.pendingProposals.value.length, 0);

  // Undo accept, then redo accept
  assert.equal(session.undo(), true);
  assert.equal(session.pendingProposals.value.length, 1);
  assert.equal(session.redo(), true);
  assert.equal(session.pendingProposals.value.length, 0);

  // Batch 2: insert paragraph, delete paragraph, insert table row, add comment -> rejectAllProposals unwinds LIFO cleanly
  const txn2 = await session.applyAgentTransaction({
    id: "batch-2",
    calls: [
      { tool: "insert_paragraph", args: { afterNodeIndex: 0, text: "Inserted intro" } },
      { tool: "delete_paragraph", args: { nodeIndex: 3 } },
      { tool: "insert_table_row", args: { tableIndex: 0, values: ["Gadget", "50"] } },
      { tool: "add_comment", args: { nodeIndex: 0, start: 0, end: 7, text: "Check title" } },
    ],
  });
  assert.equal(txn2.applied, true);
  assert.equal(txn2.proposals.length, 4);
  assert.equal(session.model.value.nodes.length, 5);
  assert.equal(session.model.value.metadata.comments.length, 1);
  assert.equal(session.model.value.nodes[4].rows.length, 3);

  const rejectedCount = session.rejectAllProposals("batch-2");
  assert.equal(rejectedCount, 4);
  assert.equal(session.model.value.nodes.length, 4);
  assert.equal(session.model.value.metadata.comments.length, 0);
  assert.equal(session.model.value.nodes[3].rows.length, 2);
  assert.equal(paragraphText(session.model.value.nodes[2]), "Untouched paragraph with bold formatting.");

  // Accept deletion actually removes paragraph node
  const delTxn = await session.applyAgentTransaction({
    id: "batch-del",
    calls: [{ tool: "delete_paragraph", args: { nodeIndex: 2 } }],
  });
  assert.equal(session.model.value.nodes[2].paragraphMarkDeleted, true);
  assert.equal(session.acceptProposal(delTxn.proposals[0].id), true);
  assert.equal(session.model.value.nodes.length, 3);

  // saveToLocal in headless Node returns headless-noop with valid byteLength
  const saveRes = await session.saveToLocal({ fileName: "updated" });
  assert.equal(saveRes.method, "headless-noop");
  assert.equal(saveRes.fileName, "updated.docx");
  assert.ok(saveRes.byteLength > 0);

  unsubscribe();
  assert.ok(states.length >= 5);
});

test("exportDocxBytePreserving keeps untouched XML blocks and ZIP entries byte-for-byte identical and round-trips", async () => {
  const fixture = buildFixtureDocx();

  // Case A: Single immediate edit to paragraph 1 -> byte-preserving splice
  const imm = docxAgent.executeDocxAgentToolCall(
    fixture.model,
    { tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "bright" } },
    { mode: "immediate" },
  );
  const exported = await docxAgent.exportDocxBytePreservingDetailed(imm.model, {
    baseBytes: fixture.bytes,
    dirtyNodeIndexes: imm.mutation.dirtyNodeIndexes,
  });
  assert.equal(exported.strategy, "byte-preserving");
  assert.equal(exported.splicedBlockCount, 1);

  const outArchive = unzipSync(exported.bytes);
  for (const partName of Object.keys(fixture.archive)) {
    if (partName === "word/document.xml") continue;
    assert.ok(outArchive[partName], `missing archive part ${partName}`);
    assert.equal(
      Buffer.compare(Buffer.from(outArchive[partName]), Buffer.from(fixture.archive[partName])),
      0,
      `untouched ZIP entry ${partName} bytes changed`,
    );
  }

  const outDocXml = strFromU8(outArchive["word/document.xml"]);
  assert.match(outDocXml, /Hello bright world from DOCX\./);
  assert.ok(!outDocXml.includes("Hello old world from DOCX."));
  // Every untouched top-level block stays byte-for-byte identical!
  assert.ok(outDocXml.includes(fixture.blocks.p0Xml), "p0Xml must stay verbatim");
  assert.ok(outDocXml.includes(fixture.blocks.p2Xml), "p2Xml must stay verbatim");
  assert.ok(outDocXml.includes(fixture.blocks.tblXml), "tblXml must stay verbatim");
  assert.ok(outDocXml.includes(fixture.blocks.sdtXml), "sdtXml must stay verbatim");
  assert.ok(outDocXml.includes(fixture.blocks.altContentXml), "altContentXml must stay verbatim");
  assert.ok(outDocXml.includes(fixture.blocks.sectPrXml), "sectPrXml must stay verbatim");

  // Fresh WASM parse round-trip verifies mutated content persists!
  const pkg = await docxCore.parseDocx(
    exported.bytes.buffer.slice(exported.bytes.byteOffset, exported.bytes.byteOffset + exported.bytes.byteLength),
  );
  const reparsed = await docxCore.wasmBuildDocModelFromPackage(docxCore.mapsToWasmPackage(pkg));
  assert.equal(paragraphText(reparsed.nodes[1]), "Hello bright world from DOCX.");
  assert.equal(paragraphText(reparsed.nodes[2]), "Untouched paragraph with bold formatting.");

  // Case B: Review-mode edit splices real w:del/w:ins into word/document.xml byte-preservingly
  const rev = docxAgent.executeDocxAgentToolCall(
    fixture.model,
    { tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "reviewed" } },
    { mode: "review", author: "qa", date: FIXED_DATE },
  );
  const revExport = await docxAgent.exportDocxBytePreservingDetailed(rev.model, {
    baseBytes: fixture.bytes,
    dirtyNodeIndexes: rev.mutation.dirtyNodeIndexes,
  });
  assert.equal(revExport.strategy, "byte-preserving");
  assert.equal(revExport.splicedBlockCount, 1);
  const revDocXml = strFromU8(unzipSync(revExport.bytes)["word/document.xml"]);
  assert.match(revDocXml, /<w:del\b[^>]*>.*<w:delText\b[^>]*>old<\/w:delText>.*<\/w:del>/);
  assert.match(revDocXml, /<w:ins\b[^>]*>.*<w:t\b[^>]*>reviewed<\/w:t>.*<\/w:ins>/);
  assert.ok(revDocXml.includes(fixture.blocks.p2Xml));
  assert.ok(revDocXml.includes(fixture.blocks.tblXml));

  // Case C: Structural / package fallback (add_comment & insert_paragraph) produce valid .docx bytes
  const commented = docxAgent.executeDocxAgentToolCall(fixture.model, {
    tool: "add_comment",
    args: { nodeIndex: 1, start: 0, end: 5, text: "Review wording" },
  });
  const commentExport = await docxAgent.exportDocxBytePreservingDetailed(commented.model, {
    baseBytes: fixture.bytes,
    dirtyNodeIndexes: commented.mutation.dirtyNodeIndexes,
  });
  assert.equal(commentExport.strategy, "full-serialize");
  const commentArchive = unzipSync(commentExport.bytes);
  assert.ok(commentArchive["word/comments.xml"], "expected word/comments.xml after add_comment fallback");
  assert.match(strFromU8(commentArchive["word/comments.xml"]), /Review wording/);

  const inserted = docxAgent.executeDocxAgentToolCall(
    fixture.model,
    { tool: "insert_paragraph", args: { afterNodeIndex: 1, text: "Brand new paragraph" } },
    { mode: "immediate" },
  );
  const insertExport = await docxAgent.exportDocxBytePreservingDetailed(inserted.model, {
    baseBytes: fixture.bytes,
    dirtyNodeIndexes: inserted.mutation.dirtyNodeIndexes,
  });
  assert.equal(insertExport.strategy, "full-serialize");
  assert.equal(insertExport.fallbackReason, "top-level-block-count-changed");
  const insertedXml = strFromU8(unzipSync(insertExport.bytes)["word/document.xml"]);
  assert.match(insertedXml, /Brand new paragraph/);
});

test("rejecting the sole edit restores clean byte-preserving export with zero spliced blocks", async () => {
  const fixture = buildFixtureDocx();
  const { controller, setModel } = createMockController(fixture.model);
  const session = useDocxAgentSession(controller, {
    sourceBytes: fixture.bytes,
    defaultMode: "review",
    setModel,
  });

  const txn = await session.applyAgentTransaction({
    calls: [{ tool: "replace_paragraph_text", args: { nodeIndex: 1, searchText: "old", text: "temp" } }],
  });
  assert.equal(session.getDirtyNodeIndexes().length, 1);
  session.rejectProposal(txn.proposals[0].id);
  assert.equal(session.getDirtyNodeIndexes().length, 0);

  const detailed = await docxAgent.exportDocxBytePreservingDetailed(session.model.value, {
    baseBytes: fixture.bytes,
    dirtyNodeIndexes: session.getDirtyNodeIndexes(),
  });
  assert.equal(detailed.strategy, "byte-preserving");
  assert.equal(detailed.splicedBlockCount, 0);
  assert.equal(Buffer.compare(Buffer.from(detailed.bytes), Buffer.from(fixture.bytes)), 0);
});

test("rejecting multiple sequential insert_paragraph proposals out of order shifts remaining targetNodeIndex accurately", async () => {
  const fixture = buildFixtureDocx();
  const { controller, setModel } = createMockController(fixture.model);
  const session = useDocxAgentSession(controller, {
    sourceBytes: fixture.bytes,
    defaultMode: "review",
    setModel,
  });

  const txn = await session.applyAgentTransaction({
    calls: [
      { tool: "insert_paragraph", args: { afterNodeIndex: 0, text: "First Inserted" } },
      { tool: "insert_paragraph", args: { afterNodeIndex: 1, text: "Second Inserted" } },
    ],
  });
  assert.equal(txn.proposals.length, 2);
  assert.equal(session.model.value.nodes.length, 6);
  assert.equal(paragraphText(session.model.value.nodes[1]), "First Inserted");
  assert.equal(paragraphText(session.model.value.nodes[2]), "Second Inserted");

  // Reject the FIRST inserted proposal first (nodeIndex 1) -> remaining proposal must shift from 2 to 1!
  assert.equal(session.rejectProposal(txn.proposals[0].id), true);
  assert.equal(session.model.value.nodes.length, 5);
  assert.equal(paragraphText(session.model.value.nodes[1]), "Second Inserted");
  assert.equal(paragraphText(session.model.value.nodes[2]), "Hello old world from DOCX.");

  // Now reject the SECOND inserted proposal -> must remove "Second Inserted", NOT "Hello old world..."!
  assert.equal(session.rejectProposal(txn.proposals[1].id), true);
  assert.equal(session.model.value.nodes.length, 4);
  assert.equal(paragraphText(session.model.value.nodes[0]), "Project Proposal");
  assert.equal(paragraphText(session.model.value.nodes[1]), "Hello old world from DOCX.");

  // Undo restores "Second Inserted" cleanly
  assert.equal(session.undo(), true);
  assert.equal(session.model.value.nodes.length, 5);
  assert.equal(paragraphText(session.model.value.nodes[1]), "Second Inserted");
});

test("dist/agent/index.d.ts does not leak @arcships/office-runtime or absolute paths", () => {
  const dts = readFileSync(resolve(rootDir, "packages/docx-core/dist/agent/index.d.ts"), "utf8");
  assert.doesNotMatch(dts, /@arcships\/office-runtime/);
  assert.doesNotMatch(dts, /(?:[A-Za-z]:\\|\/Users\/|\/home\/)/);
});

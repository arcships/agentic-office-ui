import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { existsSync, readdirSync, readFileSync } from "node:fs";
import { createRequire, register } from "node:module";
import { dirname, join, resolve } from "node:path";
import test from "node:test";
import { fileURLToPath, pathToFileURL } from "node:url";

const rootDir = resolve(dirname(fileURLToPath(import.meta.url)), "../..");
const docxRequire = createRequire(resolve(rootDir, "packages/docx-core/package.json"));
const { strFromU8, unzipSync } = docxRequire("fflate");

const docxCoreIndexUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/index.js"),
).href;
const docxCoreAgentUrl = pathToFileURL(
  resolve(rootDir, "packages/docx-core/dist/agent/index.js"),
).href;
const officeInteractionUrl = pathToFileURL(
  resolve(rootDir, "packages/office-interaction/src/index.ts"),
).href;

const resolveHookUrl = `data:text/javascript,${encodeURIComponent(`
  export async function resolve(specifier, context, nextResolve) {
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
      context.parentURL?.includes("/office-interaction/src/") &&
      !specifier.endsWith(".ts")
    ) {
      return nextResolve(specifier + ".ts", context);
    }
    return nextResolve(specifier, context);
  }
`)}`;
register(resolveHookUrl, import.meta.url);

const docxAgent = await import(docxCoreAgentUrl);

const CORPUS_DIR = resolve(rootDir, "tests/editing-benchmark-corpus/files");
const TPL_PATH = resolve(CORPUS_DIR, "tpl-contract-split-runs.docx");
const FAULT_DIR = resolve(CORPUS_DIR, "fault-injected");

function sha256(bytes) {
  return createHash("sha256").update(bytes).digest("hex");
}

function readPartHashes(docxBytes) {
  const archive = unzipSync(docxBytes);
  const hashes = {};
  for (const [name, data] of Object.entries(archive)) {
    hashes[name] = sha256(data);
  }
  return hashes;
}

function extractAllTextFromDocx(docxBytes) {
  const archive = unzipSync(docxBytes);
  const parts = [];
  for (const [name, data] of Object.entries(archive)) {
    if (
      name === "word/document.xml" ||
      /^word\/(?:header|footer)\d*\.xml$/i.test(name)
    ) {
      const xml = strFromU8(data);
      const texts = [...xml.matchAll(/<w:t\b[^>]*>([\s\S]*?)<\/w:t>/g)].map((m) =>
        m[1]
          .replace(/&lt;/g, "<")
          .replace(/&gt;/g, ">")
          .replace(/&quot;/g, '"')
          .replace(/&apos;/g, "'")
          .replace(/&amp;/g, "&"),
      );
      parts.push(texts.join(""));
    }
  }
  return parts.join("\n");
}

test("DOCX agent registers all C2.DOCX.01, C2.DOCX.02, merge_template, and L2 structural tools", () => {
  const names = docxAgent.DOCX_AGENT_TOOLS.map((t) => t.name);
  const required = [
    // C2.DOCX.01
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
    // C1.05
    "merge_template",
    // C2.DOCX.02
    "set_page_setup",
    "set_header_footer",
    "insert_section_break",
    "reply_comment",
    "resolve_comment",
    "delete_comment",
    "search_replace",
    "set_paragraph_style",
    // L2 structural completeness
    "insert_table",
    "delete_table_row",
    "move_node",
  ];
  for (const toolName of required) {
    assert.ok(names.includes(toolName), `missing tool ${toolName}`);
    assert.ok(
      docxAgent.DOCX_AGENT_TOOL_NAMES.includes(toolName),
      `missing ${toolName} in DOCX_AGENT_TOOL_NAMES`,
    );
  }
});

test("createDocxDocument produces valid minimal OOXML with all 8 required parts", () => {
  const blank = docxAgent.createDocxDocument();
  assert.ok(blank instanceof Uint8Array);
  const archive = unzipSync(blank);
  const expectedParts = [
    "[Content_Types].xml",
    "_rels/.rels",
    "word/document.xml",
    "word/_rels/document.xml.rels",
    "word/styles.xml",
    "word/fontTable.xml",
    "docProps/core.xml",
    "docProps/app.xml",
  ];
  for (const part of expectedParts) {
    assert.ok(archive[part], `missing required part ${part}`);
  }
  const validation = docxAgent.validateDocxBytes(blank);
  assert.equal(validation.valid, true, JSON.stringify(validation.issues));
  assert.equal(validation.summary.errorCount, 0);

  const structured = docxAgent.createDocxDocument({
    title: "Board Deck Memo",
    author: "Alice",
    headerText: "Confidential",
    footerText: "Page Footer",
    paragraphs: [
      { text: "Executive Summary", headingLevel: 1 },
      { text: "Key metrics for the quarter.", bold: true },
    ],
    tables: [
      {
        headerRow: true,
        rows: [
          ["Metric", "Value"],
          ["ARR", "$12.5M"],
        ],
      },
    ],
    sections: undefined,
  });
  const sVal = docxAgent.validateDocxBytes(structured);
  assert.equal(sVal.valid, true, JSON.stringify(sVal.issues));
  const text = extractAllTextFromDocx(structured);
  assert.match(text, /Executive Summary/);
  assert.match(text, /ARR/);
  assert.match(text, /\$12\.5M/);
  assert.match(text, /Confidential/);
  assert.match(text, /Page Footer/);

  // Multi-section creation
  const multi = docxAgent.createDocxDocument({
    sections: [
      { paragraphs: [{ text: "Portrait Section", headingLevel: 1 }], orientation: "portrait" },
      { paragraphs: [{ text: "Landscape Appendix", headingLevel: 2 }], orientation: "landscape" },
    ],
  });
  assert.equal(docxAgent.validateDocxBytes(multi).valid, true);
  const multiXml = strFromU8(unzipSync(multi)["word/document.xml"]);
  assert.match(multiXml, /w:orient="landscape"/);
});

test("T01: createDocxFromMarkdown handles headings, bold, italic, code, lists, and GFM tables", () => {
  const md = "# Quarterly Report\n\nSummary **Q4** results.\n\n| Item | Value |\n| --- | --- |\n| Revenue | 120 |";
  const bytes = docxAgent.createDocxFromMarkdown(md);
  const validation = docxAgent.validateDocxBytes(bytes);
  assert.equal(validation.valid, true, JSON.stringify(validation.issues));

  const docXml = strFromU8(unzipSync(bytes)["word/document.xml"]);
  assert.match(docXml, /<w:pStyle w:val="Heading1"\/>/);
  assert.match(docXml, /<w:b\/>[\s\S]*?Q4/);
  assert.match(docXml, /<w:tbl>/);
  assert.match(docXml, /Revenue/);
  assert.match(docXml, /120/);

  const extracted = docxAgent.extractDocxContent(bytes, "markdown");
  assert.match(extracted, /# Quarterly Report/);
  assert.match(extracted, /Summary Q4 results\./);
  assert.match(extracted, /\| Revenue \| 120 \|/);

  // Rich markdown features
  const richMd = [
    "# H1",
    "## H2",
    "###### H6",
    "Paragraph with **bold**, *italic*, and `inlineCode`.",
    "- bullet one",
    "  - nested bullet",
    "1. first step",
    "2. second step",
    "> quoted note",
    "```js",
    "const x = 1;",
    "```",
  ].join("\n\n");
  const richBytes = docxAgent.createDocxFromMarkdown(richMd);
  assert.equal(docxAgent.validateDocxBytes(richBytes).valid, true);
  const richArchive = unzipSync(richBytes);
  assert.ok(richArchive["word/numbering.xml"], "lists must emit word/numbering.xml");
  const richXml = strFromU8(richArchive["word/document.xml"]);
  assert.match(richXml, /Heading6/);
  assert.match(richXml, /<w:i\/>/);
  assert.match(richXml, /Consolas/);
  assert.match(richXml, /const x = 1;/);
});

test("T02: mergeDocxTemplate & session merge_template handle split-runs, table repeat rows, and SHA-256 blast radius", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const beforeHashes = readPartHashes(srcBytes);

  const mergeData = {
    company_name: "Acme Robotics Ltd.",
    total_amount: "$128,450.00",
    contract_id: "MSA-2026-09",
    line_items: [
      { item: "Platform License", qty: "2", price: "$50,000" },
      { item: "Support", qty: "1", price: "$28,450" },
    ],
  };

  // Direct helper test
  const merged = docxAgent.mergeDocxTemplate(srcBytes, mergeData);
  assert.ok(merged.expandedRows === 2, `expected 2 expanded rows, got ${merged.expandedRows}`);
  assert.equal(docxAgent.validateDocxBytes(merged.bytes).valid, true);

  const outArchive = unzipSync(merged.bytes);
  const outDocXml = strFromU8(outArchive["word/document.xml"]);
  const outHeaderXml = strFromU8(outArchive["word/header1.xml"]);

  // Verify substitutions & absent template markers
  assert.ok(outDocXml.includes("Acme Robotics Ltd."));
  assert.ok(outDocXml.includes("$128,450.00"));
  assert.ok(outDocXml.includes("Platform License"));
  assert.ok(outDocXml.includes("Support"));
  assert.ok(outHeaderXml.includes("MSA-2026-09"));
  assert.ok(!outDocXml.includes("{{company_name}}"));
  assert.ok(!outDocXml.includes("{{total_amount}}"));
  assert.ok(!outDocXml.includes("{{#line_items}}"));
  assert.ok(!outDocXml.includes("{{/line_items}}"));
  assert.ok(!outHeaderXml.includes("{{contract_id}}"));

  // Split-run bold formatting preserved on first run of {{company_name}}
  assert.match(outDocXml, /<w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>Acme Robotics Ltd\.<\/w:t><\/w:r>/);
  assert.match(outDocXml, /<w:r><w:rPr><w:b\/><\/w:rPr><w:t[^>]*>\$128,450\.00<\/w:t><\/w:r>/);

  // Comment markers preserved around {{company_name}}
  assert.match(outDocXml, /<w:commentRangeStart w:id="0"\/>/);
  assert.match(outDocXml, /<w:commentRangeEnd w:id="0"\/>/);
  assert.match(outDocXml, /<w:commentReference w:id="0"\/>/);

  // Blast-radius: untouched ZIP parts 100% SHA-256 byte-identical
  const afterHashes = readPartHashes(merged.bytes);
  for (const part of [
    "docProps/custom.xml",
    "word/styles.xml",
    "word/fontTable.xml",
    "word/footer1.xml",
    "word/comments.xml",
  ]) {
    assert.equal(afterHashes[part], beforeHashes[part], `SHA-256 mismatch on ${part}`);
  }

  // Session merge_template tool test (with undo/redo)
  const session = await docxAgent.createDocxAgentSession(srcBytes, {
    fileName: "tpl-contract-split-runs.docx",
    useWorker: false,
  });
  const txn = await session.applyAgentTransaction({
    calls: [{ tool: "merge_template", args: { data: mergeData } }],
  });
  assert.equal(txn.applied, true);
  assert.equal(txn.results[0].ok, true);
  const exportedBytes = await session.toBytes();
  const exportedHashes = readPartHashes(exportedBytes);
  for (const part of [
    "docProps/custom.xml",
    "word/styles.xml",
    "word/fontTable.xml",
    "word/footer1.xml",
  ]) {
    assert.equal(exportedHashes[part], beforeHashes[part], `session SHA-256 mismatch on ${part}`);
  }
  const exportedText = extractAllTextFromDocx(exportedBytes);
  assert.ok(exportedText.includes("Acme Robotics Ltd."));
  assert.ok(exportedText.includes("MSA-2026-09"));
  assert.ok(!exportedText.includes("{{#line_items}}"));

  // Undo restores original template
  assert.equal(session.undo(), true);
  const undoneBytes = await session.toBytes();
  assert.ok(extractAllTextFromDocx(undoneBytes).includes("{{contract_id}}"));
  assert.equal(session.redo(), true);
  assert.ok(extractAllTextFromDocx(await session.toBytes()).includes("MSA-2026-09"));
  await session.dispose();
});

test("T03: UTF-16 CJK + emoji offset replace and run formatting aliases preserve surrogate pairs & blast radius", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const beforeHashes = readPartHashes(srcBytes);

  const session = await docxAgent.createDocxAgentSession(srcBytes, {
    fileName: "tpl-contract-split-runs.docx",
    defaultMode: "immediate",
    useWorker: false,
  });

  const txn = await session.applyAgentTransaction({
    calls: [
      { tool: "read_paragraphs", args: { startIndex: 0, count: 10 } },
      {
        tool: "replace_paragraph_text",
        args: { paragraphIndex: 3, find: "条款确认", replacement: "条款最终确认" },
      },
      {
        tool: "format_text_range",
        args: { paragraphIndex: 3, startOffset: 24, endOffset: 30, bold: true },
      },
    ],
  });
  assert.equal(txn.applied, true);
  assert.equal(txn.results.every((r) => r.ok), true, JSON.stringify(txn.results));

  const outBytes = await session.toBytes();
  assert.equal(docxAgent.validateDocxBytes(outBytes).valid, true);
  const outText = extractAllTextFromDocx(outBytes);
  assert.ok(outText.includes("条款最终确认"));
  assert.ok(outText.includes("🚀"));

  const afterHashes = readPartHashes(outBytes);
  assert.equal(afterHashes["docProps/custom.xml"], beforeHashes["docProps/custom.xml"]);
  assert.equal(afterHashes["word/footer1.xml"], beforeHashes["word/footer1.xml"]);

  // Surrogate pair boundary check: emoji 🚀 sits at index inside text
  const pNode = session.getModel().nodes[4];
  const pText = pNode.children.filter((c) => c.type === "text").map((c) => c.text).join("");
  const emojiIdx = pText.indexOf("🚀");
  assert.ok(emojiIdx >= 0);
  // Format with startOffset pointing at the LOW surrogate (emojiIdx + 1) — must NOT split surrogate pair!
  const splitSafe = docxAgent.executeDocxAgentToolCall(
    session.getModel(),
    {
      tool: "format_text_range",
      args: { paragraphIndex: 3, startOffset: emojiIdx + 1, endOffset: emojiIdx + 2, italic: true },
    },
    { mode: "immediate" },
  );
  assert.equal(splitSafe.ok, true);
  for (const child of splitSafe.model.nodes[4].children) {
    if (child.type !== "text") continue;
    // Check no lone high/low surrogate exists
    for (let i = 0; i < child.text.length; i += 1) {
      const code = child.text.charCodeAt(i);
      if (code >= 0xd800 && code <= 0xdbff) {
        const next = child.text.charCodeAt(i + 1);
        assert.ok(next >= 0xdc00 && next <= 0xdfff, "lone high surrogate detected");
        i += 1;
      } else if (code >= 0xdc00 && code <= 0xdfff) {
        assert.fail("lone low surrogate detected");
      }
    }
  }
  await session.dispose();
});

test("T04 & comment lifecycle: add_comment, reply_comment, resolve_comment, delete_comment, acceptAll", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const session = await docxAgent.createDocxAgentSession(srcBytes, {
    fileName: "tpl-contract-split-runs.docx",
    defaultMode: "review",
    defaultAuthor: "legal-bot",
    useWorker: false,
  });

  const addTxn = await session.applyAgentTransaction({
    calls: [{ tool: "add_comment", args: { paragraphIndex: 0, text: "Agent review note" } }],
  });
  assert.equal(addTxn.applied, true);
  const newCommentId = addTxn.results[0].data.commentId;
  assert.equal(typeof newCommentId, "number");

  const replyTxn = await session.applyAgentTransaction({
    calls: [{ tool: "reply_comment", args: { parentId: newCommentId, text: "Agreed, updated." } }],
  });
  assert.equal(replyTxn.applied, true);
  const replyId = replyTxn.results[0].data.commentId;
  assert.ok(replyId !== newCommentId);

  const resolveTxn = await session.applyAgentTransaction({
    calls: [{ tool: "resolve_comment", args: { commentId: newCommentId, resolved: true } }],
  });
  assert.equal(resolveTxn.applied, true);
  assert.equal(
    session.getModel().metadata.comments.find((c) => c.id === newCommentId)?.resolved,
    true,
  );

  const accepted = session.acceptAllProposals();
  assert.ok(accepted >= 3);

  const outBytes = await session.toBytes();
  assert.equal(docxAgent.validateDocxBytes(outBytes).valid, true);
  const outArchive = unzipSync(outBytes);
  const commentsXml = strFromU8(outArchive["word/comments.xml"]);
  assert.match(commentsXml, /Agent review note/);
  assert.match(commentsXml, /Agreed, updated\./);
  assert.ok(outArchive["word/commentsExtended.xml"], "reply/resolve must emit commentsExtended.xml");
  assert.match(strFromU8(outArchive["word/commentsExtended.xml"]), /w15:done="1"/);

  // delete_comment removes root + replies cleanly
  const delTxn = await session.applyAgentTransaction({
    calls: [{ tool: "delete_comment", args: { commentId: newCommentId } }],
  });
  assert.equal(delTxn.applied, true);
  assert.equal(
    session.getModel().metadata.comments.find((c) => c.id === newCommentId),
    undefined,
  );
  assert.equal(
    session.getModel().metadata.comments.find((c) => c.id === replyId),
    undefined,
  );
  await session.dispose();
});

test("T05: set_page_setup, set_header_footer, and insert_section_break preserve custom.xml SHA-256 and valid OOXML", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const beforeHashes = readPartHashes(srcBytes);

  const session = await docxAgent.createDocxAgentSession(srcBytes, {
    fileName: "tpl-contract-split-runs.docx",
    defaultMode: "immediate",
    useWorker: false,
  });

  const txn = await session.applyAgentTransaction({
    calls: [
      { tool: "set_page_setup", args: { marginTopTwips: 1080, orientation: "landscape" } },
      { tool: "set_header_footer", args: { slot: "header", variant: "default", text: "Updated Header Text" } },
      { tool: "insert_section_break", args: { afterNodeIndex: 2, breakType: "nextPage" } },
    ],
  });
  assert.equal(txn.applied, true);
  assert.equal(txn.results.every((r) => r.ok), true, JSON.stringify(txn.results));

  const outBytes = await session.toBytes();
  const val = docxAgent.validateDocxBytes(outBytes);
  assert.equal(val.valid, true, JSON.stringify(val.issues));

  const outArchive = unzipSync(outBytes);
  const outDocXml = strFromU8(outArchive["word/document.xml"]);
  assert.match(outDocXml, /w:top="1080"/);
  assert.match(outDocXml, /w:orient="landscape"/);
  // Mid-document <w:sectPr> inside <w:pPr>
  assert.match(outDocXml, /<w:pPr>[\s\S]*?<w:sectPr\b/);
  assert.match(extractAllTextFromDocx(outBytes), /Updated Header Text/);

  const afterHashes = readPartHashes(outBytes);
  assert.equal(afterHashes["docProps/custom.xml"], beforeHashes["docProps/custom.xml"]);
  await session.dispose();
});

test("T08 & deep ops: insert_paragraph(afterParagraphIndex), search_replace, set_paragraph_style, insert_table, delete_table_row, move_node", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const session = await docxAgent.createDocxAgentSession(srcBytes, {
    fileName: "tpl-contract-split-runs.docx",
    defaultMode: "review",
    useWorker: false,
  });

  const t08 = await session.applyAgentTransaction({
    calls: [
      { tool: "read_document_outline", args: {} },
      { tool: "read_paragraphs", args: { startIndex: 0, count: 5 } },
      { tool: "insert_paragraph", args: { afterParagraphIndex: 0, text: "REDLINE_CLAUSE_A" } },
      { tool: "add_comment", args: { paragraphIndex: 0, text: "Check indemnity cap" } },
    ],
  });
  assert.equal(t08.applied, true);
  assert.equal(t08.results.every((r) => r.ok), true);
  assert.equal(session.acceptAllProposals(), 2);
  assert.equal(session.undo(), true);
  assert.equal(session.redo(), true);
  const exported = await session.toBytes();
  assert.equal(docxAgent.validateDocxBytes(exported).valid, true);
  assert.ok(extractAllTextFromDocx(exported).includes("REDLINE_CLAUSE_A"));

  // search_replace, set_paragraph_style, insert_table, delete_table_row, move_node
  const deepTxn = await session.applyAgentTransaction(
    {
      calls: [
        { tool: "search_replace", args: { find: "Arcships Labs", replacement: "Arcships Corp" } },
        {
          tool: "set_paragraph_style",
          args: { paragraphIndex: 0, headingLevel: 2, align: "center", spaceAfterPt: 12, lineSpacing: 1.5 },
        },
        {
          tool: "insert_table",
          args: {
            afterNodeIndex: 0,
            headerRow: true,
            rows: [
              ["Col A", "Col B"],
              ["R1A", "R1B"],
              ["R2A", "R2B"],
            ],
          },
        },
        { tool: "delete_table_row", args: { tableIndex: 0, rowIndex: 2 } },
        { tool: "move_node", args: { fromIndex: 1, toIndex: 2 } },
      ],
    },
    { mode: "immediate" },
  );
  assert.equal(deepTxn.applied, true);
  assert.equal(deepTxn.results.every((r) => r.ok), true, JSON.stringify(deepTxn.results));
  const deepBytes = await session.toBytes();
  assert.equal(docxAgent.validateDocxBytes(deepBytes).valid, true);
  const deepText = extractAllTextFromDocx(deepBytes);
  assert.ok(deepText.includes("Arcships Corp"));
  assert.ok(deepText.includes("R1A"));
  assert.ok(!deepText.includes("R2A"));
  await session.dispose();
});

test("T31: extractDocxContent supports markdown, text, and json from both bytes and DocModel", async () => {
  const srcBytes = new Uint8Array(readFileSync(TPL_PATH));
  const md = docxAgent.extractDocxContent(srcBytes, "markdown");
  const txt = docxAgent.extractDocxContent(srcBytes, "text");
  const json = docxAgent.extractDocxContent(srcBytes, "json");

  assert.match(md, /# Master Service Agreement/);
  assert.match(txt, /Master Service Agreement/);
  assert.equal(json.format, "docx");
  assert.ok(json.paragraphs.length >= 4);
  assert.ok(json.tables.length === 1);
  assert.ok(json.headers.length === 1);
  assert.ok(json.comments.length === 1);

  const session = await docxAgent.createDocxAgentSession(srcBytes, { useWorker: false });
  const modelMd = docxAgent.extractDocxContent(session.getModel(), "markdown");
  assert.match(modelMd, /Master Service Agreement/);
  await session.dispose();
});

test("T32: validateDocxBytes detects F01..F04 fault-injected DOCX files with 100% recall", () => {
  const cleanBytes = new Uint8Array(readFileSync(TPL_PATH));
  const cleanRes = docxAgent.validateDocxBytes(cleanBytes);
  assert.equal(cleanRes.valid, true, JSON.stringify(cleanRes.issues));

  const cases = [
    { file: "fault-01-docx-broken-rels.docx", expected: ["BROKEN_RELATIONSHIP"] },
    { file: "fault-02-docx-malformed-xml.docx", expected: ["MALFORMED_XML"] },
    { file: "fault-03-docx-missing-content-type.docx", expected: ["MISSING_CONTENT_TYPE"] },
    { file: "fault-04-docx-broken-table.docx", expected: ["BROKEN_TABLE", "EMPTY_HEADING"] },
  ];
  for (const tc of cases) {
    const bytes = new Uint8Array(readFileSync(resolve(FAULT_DIR, tc.file)));
    const res = docxAgent.validateDocxBytes(bytes);
    const codes = new Set(res.issues.map((i) => i.code));
    for (const exp of tc.expected) {
      assert.ok(
        codes.has(exp),
        `${tc.file}: expected ${exp}, got ${[...codes].join(", ")}`,
      );
    }
  }
});

test("dist/agent/ has zero vue or Node builtin imports", () => {
  const agentDir = resolve(rootDir, "packages/docx-core/dist/agent");
  assert.ok(existsSync(agentDir));
  const files = readdirSync(agentDir).filter((f) => f.endsWith(".js") || f.endsWith(".mjs"));
  assert.ok(files.length > 0);
  const forbidden = /(?:from\s+["'](?:vue|node:[^"']+|fs|path|crypto|os|child_process|stream|buffer)["']|import\s*\(\s*["'](?:vue|node:[^"']+|fs|path|crypto|os|child_process|stream|buffer)["']|require\s*\(\s*["'](?:vue|node:[^"']+|fs|path|crypto|os|child_process|stream|buffer)["'])/;
  for (const file of files) {
    const src = readFileSync(join(agentDir, file), "utf8");
    const match = forbidden.exec(src);
    assert.equal(match, null, `forbidden import in ${file}: ${match?.[0]}`);
  }
});

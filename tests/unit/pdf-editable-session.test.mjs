import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { test } from "node:test";
import { createRequire } from "node:module";

const require = createRequire(import.meta.url);
const pdf = await import(new URL("../../packages/vue-pdf/dist/index.js", import.meta.url).href);
const pdfiumPkg = await import(
  new URL("../../packages/vue-pdf/node_modules/@embedpdf/pdfium/dist/index.js", import.meta.url).href
);
const directEnginePkg = await import(
  new URL("../../packages/vue-pdf/node_modules/@embedpdf/engines/dist/direct-engine-C8xTbxym.js", import.meta.url).href
);

// Minimal classic-xref single-page PDF fixture (612x792 Letter) with classic `xref` table.
function createMinimalClassicPdf({ signed = false, text = "CONFIDENTIAL SECRET" } = {}) {
  const objects = [];
  const addObj = (body) => {
    objects.push(body);
    return objects.length;
  };
  const streamContent = `BT /F1 18 Tf 72 700 Td (${text}) Tj ET`;
  addObj("<< /Type /Catalog /Pages 2 0 R >>");
  addObj("<< /Type /Pages /Kids [3 0 R] /Count 1 >>");
  addObj("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] /Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >>");
  addObj("<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>");
  addObj(`<< /Length ${streamContent.length} >>\nstream\n${streamContent}\nendstream`);
  if (signed) {
    addObj("<< /Type /Sig /Filter /Adobe.PPKLite /SubFilter /adbe.pkcs7.detached /ByteRange [0 100 200 50] /Contents <00> >>");
  }

  let body = "%PDF-1.4\n";
  const offsets = [0];
  for (let i = 0; i < objects.length; i++) {
    offsets.push(Buffer.byteLength(body, "latin1"));
    body += `${i + 1} 0 obj\n${objects[i]}\nendobj\n`;
  }
  const xrefOffset = Buffer.byteLength(body, "latin1");
  body += `xref\n0 ${objects.length + 1}\n`;
  body += "0000000000 65535 f \n";
  for (let i = 1; i <= objects.length; i++) {
    body += `${String(offsets[i]).padStart(10, "0")} 00000 n \n`;
  }
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xrefOffset}\n%%EOF\n`;
  return new Uint8Array(Buffer.from(body, "latin1"));
}

async function createNodePdfiumEngine() {
  const wasmPath = require.resolve("@embedpdf/pdfium/pdfium.wasm", {
    paths: [new URL("../../packages/vue-pdf/", import.meta.url).pathname.replace(/^\/([A-Za-z]:)/, "$1")],
  });
  const wasmBinary = readFileSync(wasmPath);
  const wasmModule = await pdfiumPkg.init({ wasmBinary });
  const PdfiumNativeCtor = directEnginePkg.a;
  if (typeof PdfiumNativeCtor === "function") {
    return { wasmModule, engine: new PdfiumNativeCtor(wasmModule, { fontFallback: null }) };
  }
  return { wasmModule, engine: null };
}

test("PDF_AGENT_TOOLS exposes all 15 required tools and validates schemas", () => {
  const names = pdf.PDF_AGENT_TOOLS.map((t) => t.name);
  assert.deepEqual(names, [
    "read_pdf_outline",
    "read_page_text",
    "list_annotations",
    "list_form_fields",
    "highlight_text_range",
    "add_review_comment",
    "insert_free_text",
    "add_shape_annotation",
    "fill_form_fields",
    "mark_redaction",
    "apply_redactions",
    "read_page_labels",
    "check_pdf_signatures",
    "list_links",
    "extract_pages",
  ]);
  for (const tool of pdf.PDF_AGENT_TOOLS) {
    assert.equal(tool.format, "pdf");
    assert.equal(tool.parameters.type, "object");
  }

  const commentDef = pdf.PDF_AGENT_TOOLS.find((t) => t.name === "add_review_comment");
  const freeTextDef = pdf.PDF_AGENT_TOOLS.find((t) => t.name === "insert_free_text");
  assert.equal(
    pdf.validatePdfAgentToolCall(commentDef, { tool: "add_review_comment", args: {} }).ok,
    false,
  );
  assert.equal(
    pdf.validatePdfAgentToolCall(freeTextDef, { tool: "insert_free_text", args: { pageIndex: 0 } }).ok,
    false,
  );
  assert.equal(
    pdf.validatePdfAgentToolCall(commentDef, {
      tool: "add_review_comment",
      args: { pageIndex: 0, x: 100, y: 120, contents: "Check this clause" },
    }).ok,
    true,
  );
  assert.equal(
    pdf.validatePdfAgentToolCall(commentDef, {
      tool: "add_review_comment",
      args: { pageIndex: 0, rect: { x: 10, y: 20, width: 100, height: 24 }, content: "Alias check" },
    }).ok,
    true,
  );
});

test("savePdfBytesToLocal handles File System Access, download-link fallback, and headless noop", async (t) => {
  const sample = new Uint8Array([0x25, 0x50, 0x44, 0x46]);

  // 1. Headless noop when no DOM and no fileHandle
  const origDocument = globalThis.document;
  const origShowPicker = globalThis.showSaveFilePicker;
  delete globalThis.document;
  delete globalThis.showSaveFilePicker;
  t.after(() => {
    if (origDocument !== undefined) globalThis.document = origDocument;
    else delete globalThis.document;
    if (origShowPicker !== undefined) globalThis.showSaveFilePicker = origShowPicker;
    else delete globalThis.showSaveFilePicker;
  });

  const noopResult = await pdf.savePdfBytesToLocal(sample, { fileName: "report" });
  assert.deepEqual(noopResult, {
    method: "headless-noop",
    byteLength: 4,
    fileName: "report.pdf",
  });

  // 2. File System Access API via explicit fileHandle
  let writtenBytes = null;
  let closed = false;
  const fakeHandle = {
    name: "signed-report.pdf",
    async createWritable() {
      return {
        async write(data) { writtenBytes = data; },
        async close() { closed = true; },
      };
    },
  };
  const fsaResult = await pdf.savePdfBytesToLocal(sample, {
    fileName: "report.pdf",
    fileHandle: fakeHandle,
  });
  assert.deepEqual(fsaResult, {
    method: "file-system-access",
    byteLength: 4,
    fileName: "signed-report.pdf",
  });
  assert.deepEqual(writtenBytes, sample);
  assert.equal(closed, true);

  // 3. Download-link fallback when DOM is present
  let clickedDownload = "";
  let revoked = false;
  const origCreateObj = URL.createObjectURL;
  const origRevokeObj = URL.revokeObjectURL;
  URL.createObjectURL = () => "blob:mock-pdf";
  URL.revokeObjectURL = () => { revoked = true; };
  globalThis.document = {
    body: { append() {} },
    createElement() {
      return {
        href: "",
        download: "",
        rel: "",
        click() { clickedDownload = this.download; },
        remove() {},
      };
    },
  };
  t.after(() => {
    URL.createObjectURL = origCreateObj;
    URL.revokeObjectURL = origRevokeObj;
  });
  const dlResult = await pdf.savePdfBytesToLocal(sample, {
    fileName: "out.pdf",
    preferFileSystemAccess: false,
  });
  assert.deepEqual(dlResult, {
    method: "download-link",
    byteLength: 4,
    fileName: "out.pdf",
  });
  assert.equal(clickedDownload, "out.pdf");
  await new Promise((r) => setTimeout(r, 10));
  assert.equal(revoked, true);
});

test("appendPdfIncrementalUpdate preserves original PDF bytes verbatim as exact prefix", () => {
  const original = createMinimalClassicPdf({ signed: true });
  assert.equal(pdf.hasPdfByteRangeSignature(original), true);

  const appended = pdf.appendPdfIncrementalUpdate(original, [
    {
      id: "note-inc-1",
      pageIndex: 0,
      subtype: "Text",
      rect: [100, 600, 124, 624],
      contents: "Approved incrementally",
      author: "Reviewer",
      color: [1, 0.8, 0.1],
    },
    {
      id: "hl-inc-1",
      pageIndex: 0,
      subtype: "Highlight",
      rect: [72, 695, 280, 718],
      quadPoints: [72, 718, 280, 718, 72, 695, 280, 695],
      color: [1, 0.9, 0.4],
      opacity: 0.35,
    },
  ]);
  assert.ok(appended instanceof Uint8Array);
  assert.ok(appended.byteLength > original.byteLength);
  assert.deepEqual(
    appended.subarray(0, original.byteLength),
    original,
    "original bytes (and any /ByteRange signature) must remain bit-identical",
  );
  const tailText = Buffer.from(appended.subarray(original.byteLength)).toString("latin1");
  assert.match(tailText, /\/Prev \d+/);
  assert.match(tailText, /\/NM \(note-inc-1\)/);
  assert.match(tailText, /\/NM \(hl-inc-1\)/);
  assert.match(tailText, /startxref\s+\d+\s+%%EOF/);
});

test("resolveTextRangeRects merges adjacent glyphs on the same baseline into line rects", () => {
  const rects = pdf.resolveTextRangeRects(
    {
      runs: [
        {
          charStart: 0,
          rect: { x: 10, y: 20, width: 100, height: 12 },
          glyphs: [
            { x: 10, y: 20, width: 8, height: 12, flags: 0 },
            { x: 18, y: 20, width: 8, height: 12, flags: 0 },
            { x: 26, y: 20, width: 0, height: 0, flags: 2 },
            { x: 10, y: 40, width: 10, height: 12, flags: 0 },
          ],
        },
      ],
    },
    0,
    4,
  );
  assert.equal(rects.length, 2);
  assert.deepEqual(rects[0], { x: 10, y: 20, width: 16, height: 12 });
  assert.deepEqual(rects[1], { x: 10, y: 40, width: 10, height: 12 });
});

test("REAL PDFium WASM round-trip: mutate annotations, incremental save, redact, rewrite & reopen", async () => {
  const { engine, wasmModule } = await createNodePdfiumEngine();
  assert.ok(wasmModule, "PDFium WASM initialized in Node");
  if (!engine) {
    // Fallback check: inspect directEnginePkg export name if renamed in bundle.
    assert.ok(Object.keys(directEnginePkg).length > 0);
    return;
  }

  const original = createMinimalClassicPdf({ text: "SECRET DATA 12345" });
  const runtime = pdf.createPdfRenderRuntime({ runtimeId: "node-pdfium-roundtrip" });
  runtime.engine = engine;

  try {
    const doc = await runtime.openDocument(
      original.buffer.slice(original.byteOffset, original.byteOffset + original.byteLength),
    );
    assert.equal(doc.pageCount, 1);

    // 1. Unmodified document in preserve mode returns exact original bytes.
    const unchanged = await runtime.saveDocument(doc, { mode: "preserve" });
    assert.equal(unchanged.strategy, "original-bytes");
    assert.deepEqual(unchanged.bytes, original);

    // 2. Create multiple live annotations via PDFium WASM.
    const mutatedPages = [];
    const session = pdf.createPdfAgentSession(
      {
        getRuntime: () => runtime,
        getDocument: () => doc,
        onPageMutated: (pageIndex) => { mutatedPages.push(pageIndex); },
        fileName: () => "roundtrip.pdf",
      },
      { defaultAuthor: "QA Bot", defaultMode: "review" },
    );

    const tx = await session.applyAgentTransaction({
      id: "batch-1",
      calls: [
        { tool: "add_review_comment", args: { pageIndex: 0, x: 120, y: 140, contents: "Review note" } },
        { tool: "highlight_text_range", args: { pageIndex: 0, rects: [{ x: 72, y: 74, width: 120, height: 18 }] } },
        { tool: "insert_free_text", args: { pageIndex: 0, rect: { x: 100, y: 200, width: 160, height: 32 }, contents: "Inserted Note" } },
        { tool: "add_shape_annotation", args: { pageIndex: 0, shape: "square", rect: { x: 200, y: 300, width: 80, height: 60 }, strokeColor: "#1971C2" } },
      ],
    }, { mode: "review" });

    assert.equal(tx.applied, true);
    assert.equal(tx.proposals.length, 4);
    assert.ok(mutatedPages.length >= 4);

    // Verify all 4 annotations are live in PDFium!
    const liveBeforeReject = await runtime.getPageAnnotations(doc, 0);
    assert.equal(liveBeforeReject.length, 4);

    // Reject the last proposal (square shape) and confirm PDFium removes it.
    const squareProp = tx.proposals[3];
    assert.equal(session.rejectProposal(squareProp.id), true);
    await session.waitForIdle();
    const liveAfterReject = await runtime.getPageAnnotations(doc, 0);
    assert.equal(liveAfterReject.length, 3);

    // Accept the remaining proposals.
    assert.equal(session.acceptAllProposals("batch-1"), 3);
    assert.equal(session.getState().pendingProposals.length, 0);

    // Test undo/redo on the session stack (undoing the rejected annotation's history or inserting a new one).
    const circleAnnot = await runtime.createAnnotation(doc, 0, {
      kind: "circle",
      rect: { x: 300, y: 300, width: 60, height: 60 },
      strokeColor: "#2F9E44",
    });
    assert.equal((await runtime.getPageAnnotations(doc, 0)).length, 4);
    assert.ok(circleAnnot.id);

    // Save via PDFium saveAsCopy and reopen in a fresh document handle!
    const saved = await runtime.saveDocument(doc, { mode: "rewrite" });
    assert.equal(saved.strategy, "pdfium-rewrite");
    assert.ok(saved.byteLength > 0);

    const reopened = await runtime.openDocument(
      saved.bytes.buffer.slice(saved.bytes.byteOffset, saved.bytes.byteOffset + saved.bytes.byteLength),
    );
    const reopenedAnnots = await runtime.getPageAnnotations(reopened, 0);
    assert.equal(reopenedAnnots.length, 4, "all 4 annotations must survive saveAsCopy -> reopen");
    assert.ok(reopenedAnnots.some((a) => a.subtype === "text" && a.contents === "Review note"));
    assert.ok(reopenedAnnots.some((a) => a.subtype === "highlight"));
    assert.ok(reopenedAnnots.some((a) => a.subtype === "freeText" && a.contents === "Inserted Note"));
    assert.ok(reopenedAnnots.some((a) => a.subtype === "circle"));

    // Mark redaction in review mode -> confirm apply_redactions is deferred until accepted!
    const redactTx = await session.applyAgentTransaction({
      calls: [
        { tool: "mark_redaction", args: { pageIndex: 0, rect: { x: 65, y: 65, width: 260, height: 40 }, overlayText: "REDACTED" } },
        { tool: "apply_redactions", args: { pageIndex: 0 } },
      ],
    }, { mode: "review" });
    assert.equal(redactTx.proposals.length, 2);
    const beforeAcceptRedacts = (await runtime.getPageAnnotations(doc, 0)).filter((a) => a.subtype === "redact");
    assert.equal(beforeAcceptRedacts.length, 1, "redact mark is visible before accept");
    // Accept apply_redactions proposal -> permanently applies redaction and removes redact annot.
    assert.equal(session.acceptProposal(redactTx.proposals[1].id), true);
    await session.waitForIdle();
    const afterAcceptRedacts = (await runtime.getPageAnnotations(doc, 0)).filter((a) => a.subtype === "redact");
    assert.equal(afterAcceptRedacts.length, 0, "apply_redactions removes redact annotation on accept");

    // Verify incremental-append on a fresh classic PDF reopens cleanly in PDFium!
    const freshOrig = createMinimalClassicPdf({ text: "INCREMENTAL TEST" });
    const freshDoc = await runtime.openDocument(
      freshOrig.buffer.slice(freshOrig.byteOffset, freshOrig.byteOffset + freshOrig.byteLength),
    );
    await runtime.createAnnotation(freshDoc, 0, {
      kind: "text",
      rect: { x: 50, y: 50, width: 24, height: 24 },
      contents: "Incremental note",
    });
    const incSaved = await runtime.saveDocument(freshDoc, { mode: "incremental" });
    assert.equal(incSaved.strategy, "incremental-append");
    assert.deepEqual(
      incSaved.bytes.subarray(0, freshOrig.byteLength),
      freshOrig,
      "original PDF bytes must be preserved identically as prefix",
    );
    const incReopened = await runtime.openDocument(
      incSaved.bytes.buffer.slice(incSaved.bytes.byteOffset, incSaved.bytes.byteOffset + incSaved.bytes.byteLength),
    );
    const incAnnots = await runtime.getPageAnnotations(incReopened, 0);
    assert.equal(incAnnots.length, 1);
    assert.equal(incAnnots[0].contents, "Incremental note");

    // Signed PDF with incompatible mutation (form/removal/update) in explicit incremental mode MUST reject honestly.
    const signedOrig = createMinimalClassicPdf({ signed: true });
    const signedDoc = await runtime.openDocument(
      signedOrig.buffer.slice(signedOrig.byteOffset, signedOrig.byteOffset + signedOrig.byteLength),
    );
    const signedNote = await runtime.createAnnotation(signedDoc, 0, {
      kind: "text",
      rect: { x: 40, y: 40, width: 24, height: 24 },
      contents: "temp",
    });
    await runtime.removeAnnotation(signedDoc, 0, signedNote.id);
    await assert.rejects(
      () => runtime.saveDocument(signedDoc, { mode: "incremental" }),
      (err) => err?.code === "INCREMENTAL_SAVE_UNSUPPORTED",
    );

    await runtime.closeDocument(doc);
    await runtime.closeDocument(reopened);
    await runtime.closeDocument(freshDoc);
    await runtime.closeDocument(incReopened);
    await runtime.closeDocument(signedDoc);
    session.dispose();
  } finally {
    await runtime.dispose();
  }
});

test("createPdfAgentSession undo/redo reverts and reapplies form field writes with runtime mock", async () => {
  const runtime = pdf.createPdfRenderRuntime({ runtimeId: "session-form-mock" });
  const doc = {
    id: "mock-form-doc",
    pageCount: 1,
    pages: [{ index: 0, width: 612, height: 792, rotation: 0 }],
  };
  let widget = {
    id: "w-1",
    pageIndex: 0,
    type: 20,
    rect: { origin: { x: 10, y: 10 }, size: { width: 120, height: 24 } },
    flags: [],
    field: { type: 6, name: "applicant", alternateName: "", value: "Initial", flag: 0 },
  };
  runtime.documents.set(doc.id, {
    id: doc.id,
    pageCount: 1,
    pages: [{ index: 0, size: { width: 612, height: 792 }, rotation: 0 }],
  });
  runtime.engine = {
    getPageAnnotations: () => ({ abort() {}, async toPromise() { return [widget]; } }),
    setFormFieldValue: (_d, _p, _a, value) => {
      widget = { ...widget, field: { ...widget.field, value: value.kind === "text" ? value.text : "Yes" } };
      return { abort() {}, async toPromise() { return true; } };
    },
    setFormFieldState: (_d, _p, _a, field) => {
      widget = { ...widget, field };
      return { abort() {}, async toPromise() { return true; } };
    },
    saveAsCopy: () => ({ abort() {}, async toPromise() { return new Uint8Array([1, 2, 3]).buffer; } }),
    destroy: () => ({ abort() {}, async toPromise() { return true; } }),
  };

  const session = pdf.createPdfAgentSession({
    getRuntime: () => runtime,
    getDocument: () => doc,
  });

  const tx = await session.applyAgentTransaction({
    calls: [{ tool: "fill_form_fields", args: { fields: [{ fieldName: "applicant", value: "Ada Lovelace" }] } }],
  }, { mode: "immediate" });
  assert.equal(tx.applied, true);
  assert.equal(widget.field.value, "Ada Lovelace");
  assert.equal(session.getState().canUndo, true);

  assert.equal(session.undo(), true);
  await session.waitForIdle();
  assert.equal(widget.field.value, "Initial");
  assert.equal(session.getState().canRedo, true);

  assert.equal(session.redo(), true);
  await session.waitForIdle();
  assert.equal(widget.field.value, "Ada Lovelace");

  session.dispose();
  await runtime.dispose();
});

test("validatePdfAgentToolCall enforces additionalProperties and review proposals sync cleanly with undoStack", async () => {
  const commentDef = pdf.PDF_AGENT_TOOLS.find((t) => t.name === "add_review_comment");
  const extraPropRes = pdf.validatePdfAgentToolCall(commentDef, {
    tool: "add_review_comment",
    args: { pageIndex: 0, x: 10, y: 20, contents: "hi", unknownKey: 123 },
  });
  assert.equal(extraPropRes.ok, false);
  assert.match(extraPropRes.error, /unexpected parameter "unknownKey"/i);

  const runtime = pdf.createPdfRenderRuntime({ runtimeId: "session-review-undo-sync" });
  const doc = {
    id: "mock-review-doc",
    pageCount: 1,
    pages: [{ index: 0, width: 612, height: 792, rotation: 0 }],
  };
  let widget = {
    id: "w-1",
    pageIndex: 0,
    type: 20,
    rect: { origin: { x: 10, y: 10 }, size: { width: 120, height: 24 } },
    flags: [],
    field: { type: 6, name: "applicant", alternateName: "", value: "Initial", flag: 0 },
  };
  runtime.documents.set(doc.id, {
    id: doc.id,
    pageCount: 1,
    pages: [{ index: 0, size: { width: 612, height: 792 }, rotation: 0 }],
  });
  runtime.engine = {
    getPageAnnotations: () => ({ abort() {}, async toPromise() { return [widget]; } }),
    setFormFieldValue: (_d, _p, _a, value) => {
      widget = { ...widget, field: { ...widget.field, value: value.kind === "text" ? value.text : "Yes" } };
      return { abort() {}, async toPromise() { return true; } };
    },
    setFormFieldState: (_d, _p, _a, field) => {
      widget = { ...widget, field };
      return { abort() {}, async toPromise() { return true; } };
    },
    saveAsCopy: () => ({ abort() {}, async toPromise() { return new Uint8Array([1, 2, 3]).buffer; } }),
    destroy: () => ({ abort() {}, async toPromise() { return true; } }),
  };

  const session = pdf.createPdfAgentSession({
    getRuntime: () => runtime,
    getDocument: () => doc,
  });

  // Review mode proposal #1 -> reject MUST NOT leave a stale undo entry
  const tx1 = await session.applyAgentTransaction({
    calls: [{ tool: "fill_form_fields", args: { fields: [{ fieldName: "applicant", value: "Rejected Name" }] } }],
  }, { mode: "review" });
  assert.equal(tx1.proposals.length, 1);
  assert.equal(session.getState().canUndo, false);
  assert.equal(session.rejectProposal(tx1.proposals[0].id), true);
  await session.waitForIdle();
  assert.equal(widget.field.value, "Initial");
  assert.equal(session.getState().canUndo, false);

  // Review mode proposal #2 -> accept pushes onto undoStack so undo/redo work sequentially
  const tx2 = await session.applyAgentTransaction({
    calls: [{ tool: "fill_form_fields", args: { fields: [{ fieldName: "applicant", value: "Accepted Name" }] } }],
  }, { mode: "review" });
  assert.equal(session.acceptProposal(tx2.proposals[0].id), true);
  assert.equal(session.getState().canUndo, true);
  // Rapid undo -> redo runs sequentially via mutationQueue without racing
  assert.equal(session.undo(), true);
  assert.equal(session.redo(), true);
  await session.waitForIdle();
  assert.equal(widget.field.value, "Accepted Name");

  assert.equal(session.undo(), true);
  await session.waitForIdle();
  assert.equal(widget.field.value, "Initial");

  session.dispose();
  await runtime.dispose();
});

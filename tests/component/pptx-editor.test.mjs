import assert from "node:assert/strict";
import test, { after } from "node:test";
import { GlobalRegistrator } from "@happy-dom/global-registrator";

GlobalRegistrator.register({ url: "http://localhost/" });

const {
  importFromDemo,
  vue,
  waitFor,
} = await import("./vue-test-renderer.mjs");

after(() => {
  GlobalRegistrator.unregister();
});

function mountDom(component, props = {}) {
  const host = document.createElement("div");
  document.body.append(host);
  let exposed = null;
  const app = vue.createApp({
    setup() {
      const compRef = vue.ref(null);
      return () => vue.h(component, {
        ...props,
        ref: (el) => {
          compRef.value = el;
          exposed = el;
        },
      });
    },
  });
  app.mount(host);
  return {
    app,
    host,
    get exposed() {
      return exposed;
    },
    cleanup() {
      app.unmount();
      host.remove();
    },
  };
}

function byTestId(testId, root = document) {
  return root.querySelector(`[data-testid="${testId}"]`);
}

const {
  PptxEditor,
  PptxEditorStage,
  computeSnapGuides,
  usePptxAgentSession,
  usePptxEditor,
} = await importFromDemo("@arcships/vue-pptx");

const {
  PPTX_AGENT_TOOLS,
  createChartElement,
  emuToPx,
  getElementPlainText,
  parseEditablePptxDeck,
  pxToEmu,
  runPptxTransaction,
} = await importFromDemo("@arcships/pptx-core/editor");

function documentWithSlides(count, fileName = "present.pptx") {
  return {
    fileName,
    height: 540,
    width: 960,
    slides: Array.from({ length: count }, (_, index) => ({
      hidden: false,
      index,
      number: index + 1,
    })),
    warnings: [],
  };
}

function createStubViewerSession(slideCount = 2) {
  let currentSlideIndex = 0;
  let zoomPercent = 100;
  const openCalls = [];
  const doc = documentWithSlides(slideCount);
  const session = {
    document: null,
    get currentSlideIndex() { return currentSlideIndex; },
    get zoomPercent() { return zoomPercent; },
    async open(source, options) {
      openCalls.push({ source, options });
      session.document = doc;
      currentSlideIndex = options?.initialSlide ?? 0;
      return doc;
    },
    async renderSlide(index) {
      currentSlideIndex = index;
    },
    renderThumbnail() { return null; },
    searchText() { return []; },
    async highlightSearchResult() { return null; },
    clearSearchHighlights() {},
    async setZoom(value) { zoomPercent = value; },
    cancel() {},
    dispose() {},
    createPlaybackController() {
      return {
        snapshot: {
          status: "idle",
          slideIndex: 0,
          stepIndex: 0,
          clickBoundary: false,
          completed: false,
          blockedMediaIds: [],
          warnings: [],
        },
        subscribe() { return () => {}; },
        async play() {},
        pause() {},
        resume() {},
        async next() {},
        async previous() {},
        async goToSlide(idx) { currentSlideIndex = idx; },
        async reset() {},
        async activateObject() {},
        async resumeBlockedMedia() {},
        dispose() {},
      };
    },
  };
  return { openCalls, session };
}

test("usePptxEditor blank deck element editing, undo/redo, and dirty state", () => {
  const editor = usePptxEditor({
    deckOptions: { title: "Quarterly Review", slideCount: 1 },
    autoAudit: true,
  });

  assert.equal(editor.slideCount.value, 1);
  assert.equal(editor.canUndo.value, false);
  assert.equal(editor.canRedo.value, false);

  const tbRes = editor.addTextbox({ text: "Hello World", fontSize: 28 });
  assert.ok(tbRes?.ok);
  const tbId = tbRes.createdIds[0];
  assert.ok(tbId);
  assert.equal(editor.canUndo.value, true);
  assert.equal(editor.isDirty.value, true);

  editor.updateElementGeometry(tbId, { x: pxToEmu(150), y: pxToEmu(80), width: pxToEmu(400), height: pxToEmu(90) });
  let el = editor.activeSlide.value.elements.find((e) => e.id === tbId);
  assert.equal(Math.round(emuToPx(el.box.x)), 150);
  assert.equal(Math.round(emuToPx(el.box.width)), 400);

  editor.updateElementText(tbId, "Updated Title");
  el = editor.activeSlide.value.elements.find((e) => e.id === tbId);
  assert.equal(getElementPlainText(el), "Updated Title");

  editor.updateElementStyle(tbId, { text: { bold: true, color: "2563EB" }, textAlign: "center" });
  el = editor.activeSlide.value.elements.find((e) => e.id === tbId);
  assert.equal(el.style.text.bold, true);
  assert.equal(el.style.text.color, "2563EB");
  assert.equal(el.style.textAlign, "center");

  // Add shape, table, image, chart
  const shapeRes = editor.addShape("roundRect", { text: "Pill" });
  const shapeId = shapeRes.createdIds[0];
  const tableRes = editor.addTable({ rows: [["K", "V"], ["Q1", "10"]] });
  const tableId = tableRes.createdIds[0];
  editor.updateTableCell(tableId, 1, 1, "42");
  const tableEl = editor.activeSlide.value.elements.find((e) => e.id === tableId);
  assert.equal(tableEl.rows[1][1].text, "42");

  const imgRes = editor.addImage({
    name: "pixel.png",
    dataUrl: "data:image/png;base64,iVBORw0KGgo=",
    mimeType: "image/png",
  });
  assert.ok(imgRes?.ok);

  const chartEl = createChartElement(editor.activeSlide.value, {
    box: { x: pxToEmu(40), y: pxToEmu(300), width: pxToEmu(320), height: pxToEmu(180) },
    data: { kind: "column", title: "Sales", categories: ["A", "B"], series: [{ name: "2026", values: [10, 20] }] },
  });
  editor.applyTransaction([{ type: "add_element", slideId: editor.activeSlide.value.id, element: chartEl }]);
  editor.updateChartData(chartEl.id, { title: "Revenue" });
  const updatedChart = editor.activeSlide.value.elements.find((e) => e.id === chartEl.id);
  assert.equal(updatedChart.data.title, "Revenue");

  // Z-order and duplicate/delete
  editor.reorderElementZ(tbId, "front");
  assert.equal(editor.activeSlide.value.elements.at(-1).id, tbId);

  const dupRes = editor.duplicateElements([shapeId]);
  assert.equal(dupRes.createdIds.length, 1);
  editor.deleteElements(dupRes.createdIds);
  assert.equal(editor.activeSlide.value.elements.some((e) => e.id === dupRes.createdIds[0]), false);

  // Undo & Redo round-trip
  assert.equal(editor.undo(), true);
  assert.equal(editor.activeSlide.value.elements.some((e) => e.id === dupRes.createdIds[0]), true);
  assert.equal(editor.redo(), true);
  assert.equal(editor.activeSlide.value.elements.some((e) => e.id === dupRes.createdIds[0]), false);
});

test("usePptxEditor slide add, duplicate, reorder, background, notes, and delete", () => {
  const editor = usePptxEditor({ deckOptions: { slideCount: 1 } });
  const firstSlideId = editor.slides.value[0].id;
  editor.setSpeakerNotes("Opening remarks");
  assert.equal(editor.slides.value[0].speakerNotes, "Opening remarks");

  editor.setSlideBackground({ fill: { type: "solid", color: "F8FAFC" } });
  assert.equal(editor.slides.value[0].background.fill.color, "F8FAFC");

  const added = editor.addSlide({ speakerNotes: "Slide 2 notes" });
  const secondSlideId = added.createdIds[0];
  assert.equal(editor.slideCount.value, 2);
  assert.equal(editor.activeSlideIndex.value, 1);

  const dup = editor.duplicateSlide(secondSlideId);
  const thirdSlideId = dup.createdIds[0];
  assert.equal(editor.slideCount.value, 3);

  // Reorder slide 2 -> 0
  editor.reorderSlides(2, 0);
  assert.deepEqual(
    editor.slides.value.map((s) => s.id),
    [thirdSlideId, firstSlideId, secondSlideId],
  );

  // Undo reorder
  editor.undo();
  assert.deepEqual(
    editor.slides.value.map((s) => s.id),
    [firstSlideId, secondSlideId, thirdSlideId],
  );

  // Delete middle slide
  editor.deleteSlide(secondSlideId);
  assert.equal(editor.slideCount.value, 2);
  assert.equal(editor.slides.value.some((s) => s.id === secondSlideId), false);
});

test("usePptxEditor layout audit warnings, fix, safe layout script, and snap guides", () => {
  const editor = usePptxEditor({ deckOptions: { slideCount: 1 } });
  // Out-of-bounds box
  const oob = editor.addTextbox({
    text: "Edge text",
    box: { x: pxToEmu(1180), y: pxToEmu(10), width: pxToEmu(260), height: pxToEmu(60) },
  });
  const oobId = oob.createdIds[0];
  // Overlapping box
  editor.addTextbox({
    text: "Overlap A",
    box: { x: pxToEmu(100), y: pxToEmu(100), width: pxToEmu(220), height: pxToEmu(120) },
  });
  editor.addTextbox({
    text: "Overlap B",
    box: { x: pxToEmu(120), y: pxToEmu(110), width: pxToEmu(220), height: pxToEmu(120) },
  });
  // Overflowing text in tiny box
  editor.addTextbox({
    text: "This is a deliberately very long paragraph that definitely cannot fit inside a tiny 40px tall box without overflowing past its bottom edge.",
    box: { x: pxToEmu(100), y: pxToEmu(380), width: pxToEmu(180), height: pxToEmu(36) },
    fontSize: 20,
  });

  const report = editor.runAudit();
  const codes = new Set(report.issues.map((i) => i.code));
  assert.ok(codes.has("out-of-bounds"), `expected out-of-bounds, got ${[...codes]}`);
  assert.ok(codes.has("element-overlap"), `expected element-overlap, got ${[...codes]}`);
  assert.ok(codes.has("text-overflow"), `expected text-overflow, got ${[...codes]}`);

  const oobIssue = report.issues.find((i) => i.code === "out-of-bounds" && i.elementId === oobId);
  assert.ok(oobIssue?.suggestedBox);
  editor.applyAuditFix(oobIssue);
  const afterFix = editor.runAudit();
  assert.equal(afterFix.issues.some((i) => i.code === "out-of-bounds" && i.elementId === oobId), false);

  // Safe layout script (zero-eval)
  const scriptOutcome = editor.runLayoutScript(`
    const els = findElements({ type: "textbox" });
    if (els.length > 0) {
      setText(els[0].id, "Script Updated");
      moveBy(els[0].id, 0, 127000);
    }
  `);
  assert.equal(scriptOutcome.ok, true, scriptOutcome.errors.join("; "));
  assert.equal(scriptOutcome.applied, true);
  assert.ok(editor.activeSlide.value.elements.some((el) => getElementPlainText(el) === "Script Updated"));

  // Smart alignment snap guides
  const snapped = computeSnapGuides(
    { x: 543, y: 102, width: 200, height: 100 },
    [{ x: 100, y: 100, width: 120, height: 80 }],
    { width: 1280, height: 720 },
    { snapToGuides: true, snapToGrid: false, thresholdPx: 6 },
  );
  // 543 + 100 = 643 snaps to slide center 640 -> x = 540
  assert.equal(snapped.xPx, 540);
  // y = 102 snaps to other rect top y = 100
  assert.equal(snapped.yPx, 100);
  assert.ok(snapped.guides.some((g) => g.axis === "x" && g.positionPx === 640));
  assert.ok(snapped.guides.some((g) => g.axis === "y" && g.positionPx === 100));
});

test("usePptxAgentSession review mode, reject rollback, accept commit, land_generated_pages, and shared undo/redo", async () => {
  const editor = usePptxEditor({ deckOptions: { title: "Agent Deck", slideCount: 1 } });
  const agent = usePptxAgentSession(editor, { defaultMode: "review", defaultAuthor: "copilot" });

  assert.equal(agent.format, "pptx");
  assert.equal(agent.getAgentTools().length, PPTX_AGENT_TOOLS.length);

  const tb = editor.addTextbox({ text: "Original Headline" });
  const tbId = tb.createdIds[0];
  const slideId = editor.activeSlide.value.id;

  // Reject invalid schema args cleanly
  const badTxn = await agent.applyAgentTransaction({
    calls: [{ tool: "update_element_text", args: { elementId: 123 } }],
  });
  assert.equal(badTxn.results[0].ok, false);

  // Review transaction mutates live in memory AND records pending proposal
  const txn1 = await agent.applyAgentTransaction({
    description: "Rewrite headline",
    calls: [
      {
        tool: "update_element_text",
        args: { elementId: tbId, text: "Agent Suggested Headline" },
      },
    ],
  }, { mode: "review" });
  assert.equal(txn1.applied, true);
  assert.equal(txn1.proposals.length, 1);
  const prop1 = txn1.proposals[0];
  assert.equal(prop1.status, "pending");
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Agent Suggested Headline");
  assert.equal(agent.pendingByElementId.value.get(tbId)?.length, 1);
  assert.equal(agent.pendingBySlideId.value.get(slideId)?.length, 1);

  // Reject rolls back cleanly in memory
  assert.equal(agent.rejectProposal(prop1.id), true);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Original Headline");
  assert.equal(agent.pendingProposals.value.length, 0);

  // Another review proposal -> Accept commits cleanly
  const txn2 = await agent.applyAgentTransaction({
    calls: [
      {
        tool: "update_element_text",
        args: { elementId: tbId, text: "Accepted Headline" },
      },
    ],
  }, { mode: "review" });
  const prop2 = txn2.proposals[0];
  assert.equal(agent.acceptProposal(prop2.id), true);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Accepted Headline");
  assert.equal(agent.pendingProposals.value.length, 0);

  // Shared Undo/Redo across human + agent edits
  assert.equal(agent.undo(), true);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Original Headline");
  assert.equal(agent.redo(), true);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Accepted Headline");

  // Pending proposal undone & redone stays synchronized in proposalStore
  const txn3 = await agent.applyAgentTransaction({
    calls: [{ tool: "update_element_text", args: { elementId: tbId, text: "Pending 3" } }],
  }, { mode: "review" });
  assert.equal(agent.pendingProposals.value.length, 1);
  assert.equal(editor.undo(), true);
  assert.equal(agent.pendingProposals.value.length, 0);
  assert.equal(editor.redo(), true);
  assert.equal(agent.pendingProposals.value.length, 1);
  assert.equal(agent.rejectAllProposals(txn3.batchId), 1);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Accepted Headline");

  // land_generated_pages streams new slide live in memory
  const genTxn = await agent.applyAgentTransaction({
    calls: [{
      tool: "land_generated_pages",
      args: {
        pages: [{
          backgroundColor: "EFF6FF",
          speakerNotes: "Generated notes",
          elements: [
            {
              type: "textbox",
              text: "Generated Slide Title",
              box: { x: pxToEmu(80), y: pxToEmu(60), width: pxToEmu(600), height: pxToEmu(70) },
              fontSize: 32,
              bold: true,
            },
            {
              type: "shape",
              preset: "roundRect",
              text: "CTA",
              box: { x: pxToEmu(80), y: pxToEmu(200), width: pxToEmu(180), height: pxToEmu(56) },
            },
          ],
        }],
      },
    }],
  }, { mode: "review" });
  assert.equal(genTxn.applied, true);
  assert.equal(editor.slideCount.value, 2);
  assert.equal(editor.activeSlideIndex.value, 1);
  assert.equal(getElementPlainText(editor.activeSlide.value.elements[0]), "Generated Slide Title");

  // Accept generated page and verify binary round-trip
  agent.acceptAllProposals();
  const bytes = await editor.toBytes({ mode: "rewrite" });
  assert.ok(bytes instanceof Uint8Array && bytes.byteLength > 0);
  const parsed = parseEditablePptxDeck(bytes);
  assert.equal(parsed.slides.length, 2);
  assert.ok(parsed.slides[0].elements.some((el) => getElementPlainText(el).includes("Accepted Headline")));
  assert.ok(parsed.slides[1].elements.some((el) => getElementPlainText(el).includes("Generated Slide Title")));
  assert.equal(parsed.slides[1].speakerNotes, "Generated notes");

  // run_layout_script tool call executes through Agent session
  const scriptTxn = await agent.applyAgentTransaction({
    calls: [{
      tool: "run_layout_script",
      args: {
        slideId: editor.slides.value[0].id,
        script: 'const boxes = findElements({ type: "textbox" }); if (boxes.length > 0) { moveBy(boxes[0].id, 95250, 0); }',
      },
    }],
  }, { mode: "immediate" });
  assert.equal(scriptTxn.results[0].ok, true, scriptTxn.results[0].error);

  // saveToLocal executes real browser download-link path in happy-dom
  const saveRes = await editor.saveToLocal({ fileName: "agent-roundtrip.pptx" });
  assert.equal(saveRes.method, "download-link");
  assert.equal(saveRes.fileName, "agent-roundtrip.pptx");
  assert.ok(saveRes.byteLength > 0);
});

test("PptxEditor component renders elements, proposal overlay, audit indicator, inline edit, and Edit <-> Present handoff", async () => {
  const editor = usePptxEditor({ deckOptions: { title: "UI Deck", slideCount: 1 } });
  const agent = usePptxAgentSession(editor, { defaultMode: "review" });
  const stub = createStubViewerSession(1);

  const tbRes = editor.addTextbox({
    text: "Editable Banner",
    box: { x: pxToEmu(60), y: pxToEmu(60), width: pxToEmu(320), height: pxToEmu(60) },
  });
  const tbId = tbRes.createdIds[0];
  editor.addShape("ellipse", {
    box: { x: pxToEmu(460), y: pxToEmu(60), width: pxToEmu(120), height: pxToEmu(120) },
  });
  editor.addTable({
    rows: [["Name", "Score"], ["Alice", "95"]],
    box: { x: pxToEmu(60), y: pxToEmu(200), width: pxToEmu(360), height: pxToEmu(120) },
  });
  // Trigger out-of-bounds audit issue
  editor.addTextbox({
    text: "Off canvas",
    box: { x: pxToEmu(1200), y: pxToEmu(40), width: pxToEmu(200), height: pxToEmu(50) },
  });

  // Trigger a pending Agent proposal on the first textbox
  await agent.applyAgentTransaction({
    description: "Polish banner copy",
    calls: [{ tool: "update_element_text", args: { elementId: tbId, text: "Polished Banner" } }],
  }, { mode: "review" });

  const mounted = mountDom(PptxEditor, {
    editor,
    agentSession: agent,
    viewerSessionFactory: () => stub.session,
    viewerDocumentSessionFactory: () => stub.session,
  });

  try {
    await vue.nextTick();
    assert.ok(byTestId("pptx-editor", mounted.host));
    assert.ok(byTestId("pptx-editor-stage", mounted.host));
    assert.ok(byTestId("pptx-editor-canvas", mounted.host));
    assert.ok(byTestId("pptx-editor-rail", mounted.host));
    assert.ok(byTestId("pptx-editor-inspector", mounted.host));
    assert.ok(byTestId("pptx-editor-thumb-proposal-dot-0", mounted.host));
    assert.ok(byTestId("pptx-editor-thumb-audit-dot-0", mounted.host));
    assert.ok(byTestId(`pptx-editor-proposal-badge-${tbId}`, mounted.host));

    // Inline reject button rolls back proposal right from canvas overlay
    const propId = agent.pendingProposals.value[0].id;
    const rejectBtn = byTestId(`pptx-editor-proposal-reject-${propId}`, mounted.host);
    assert.ok(rejectBtn);
    rejectBtn.click();
    await vue.nextTick();
    assert.equal(agent.pendingProposals.value.length, 0);
    assert.equal(getElementPlainText(editor.activeSlide.value.elements.find((e) => e.id === tbId)), "Editable Banner");

    // Inline edit via real dblclick -> input -> blur commits text
    const elNode = byTestId(`pptx-editor-el-${tbId}`, mounted.host);
    assert.ok(elNode);
    elNode.dispatchEvent(new window.MouseEvent("dblclick", { bubbles: true, cancelable: true }));
    await vue.nextTick();
    const inlineInput = byTestId("pptx-editor-inline-input", mounted.host);
    assert.ok(inlineInput);
    inlineInput.value = "Inline Edited Banner";
    inlineInput.dispatchEvent(new window.Event("input", { bubbles: true }));
    inlineInput.dispatchEvent(new window.Event("blur", { bubbles: true }));
    await vue.nextTick();
    assert.equal(getElementPlainText(editor.activeSlide.value.elements.find((e) => e.id === tbId)), "Inline Edited Banner");

    // Toggle Edit -> Present hands off exported .pptx bytes into PptxViewer
    await mounted.exposed.setMode("present");
    await waitFor(() => Boolean(byTestId("pptx-editor-present", mounted.host)), "present container");
    await waitFor(() => stub.openCalls.length === 1, "viewer session open");
    assert.ok(stub.openCalls[0].source instanceof Uint8Array);
    assert.ok(stub.openCalls[0].source.byteLength > 0);
    assert.ok(byTestId("pptx-viewer", mounted.host));

    // Toggle Present -> Edit restores editor cleanly
    await mounted.exposed.setMode("edit");
    await vue.nextTick();
    assert.equal(byTestId("pptx-editor-present", mounted.host), null);
    assert.ok(byTestId("pptx-editor-canvas", mounted.host));
    assert.ok(byTestId("pptx-editor-canvas", mounted.host).textContent.includes("Inline Edited Banner"));
  } finally {
    mounted.cleanup();
  }
});

test("PptxEditorStage renders preserve-mode exported deck after fresh parseEditablePptxDeck", async () => {
  const editor = usePptxEditor({ deckOptions: { title: "Roundtrip Deck", slideCount: 1 } });
  runPptxTransaction(editor.deck.value, [], { opLog: editor.opLog });
  editor.addTextbox({ text: "Survives Export" });
  const bytes = await editor.toBytes({ mode: "preserve" });
  const reparsed = parseEditablePptxDeck(bytes);
  const editor2 = usePptxEditor({ initialDeck: reparsed });
  const mounted = mountDom(PptxEditorStage, { editor: editor2 });
  try {
    await vue.nextTick();
    const canvas = byTestId("pptx-editor-canvas", mounted.host);
    assert.ok(canvas);
    assert.ok(canvas.textContent.includes("Survives Export"));
  } finally {
    mounted.cleanup();
  }
});

test("PptxEditor uses unified present top bar, selDuplicate for element actions, and compact inspector tab labels", async () => {
  const editor = usePptxEditor({ deckOptions: { title: "Chrome Deck", slideCount: 1 } });
  const stub = createStubViewerSession(1);
  const tbRes = editor.addTextbox({
    text: "Selected box",
    box: { x: pxToEmu(60), y: pxToEmu(60), width: pxToEmu(260), height: pxToEmu(60) },
  });
  editor.selectElements([tbRes.createdIds[0]]);

  const mounted = mountDom(PptxEditor, {
    editor,
    viewerSessionFactory: () => stub.session,
    viewerDocumentSessionFactory: () => stub.session,
  });

  try {
    await vue.nextTick();

    // Compact inspector tabs prevent truncation on a 264px pane.
    const tabLabels = [...mounted.host.querySelectorAll(".office-inspector-pane__tab-label")]
      .map((el) => el.textContent?.trim());
    assert.deepEqual(tabLabels, ["Layout", "Objects"]);

    // Selection overlay duplicate button says "Duplicate", not "Duplicate slide".
    const selHud = mounted.host.querySelector(".pptx-editor__selection-hud");
    assert.ok(selHud);
    assert.match(selHud.textContent ?? "", /Duplicate/);
    assert.doesNotMatch(selHud.textContent ?? "", /Duplicate slide/);

    // Present mode renders only PptxViewer's unified top bar with exit button (no double bar).
    await mounted.exposed.setMode("present");
    await waitFor(() => Boolean(byTestId("pptx-exit-present", mounted.host)), "unified exit present button");
    assert.equal(mounted.host.querySelector(".pptx-editor__present-bar"), null);
    assert.ok(byTestId("pptx-present-topbar", mounted.host));

    byTestId("pptx-exit-present", mounted.host).click();
    await waitFor(() => byTestId("pptx-editor-present", mounted.host) === null, "exit present returns to edit");
  } finally {
    mounted.cleanup();
  }
});

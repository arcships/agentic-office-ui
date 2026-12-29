// Regression suite for Word comment visibility, alignment, indexing, and
// tracked-change display (inline default + balloons mode).

import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

import { importFromDemo, mount, textContent, vue, walk } from "./vue-test-renderer.mjs";

const requireFromDocxCore = createRequire(
  new URL("../../packages/docx-core/package.json", import.meta.url)
);
const { zipSync, strToU8 } = requireFromDocxCore("fflate");

const {
  DocxPageSurface,
  DocxParagraphHost,
  DocxViewerRoot,
  renderParagraphRuns,
  renderStaticHtml,
} = await importFromDemo("@arcships/vue-docx");

const core = await importFromDemo("@arcships/docx-core");

function buildDocxBuffer({ documentXml, commentsXml = "" }) {
  const files = {
    "[Content_Types].xml": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Default Extension="xml" ContentType="application/xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>` +
        (commentsXml
          ? `<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>`
          : "") +
        `</Types>`
    ),
    "_rels/.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>` +
        `</Relationships>`
    ),
    "word/_rels/document.xml.rels": strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
        `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
        (commentsXml
          ? `<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments" Target="comments.xml"/>`
          : "") +
        `</Relationships>`
    ),
    "word/document.xml": strToU8(documentXml),
  };
  if (commentsXml) {
    files["word/comments.xml"] = strToU8(commentsXml);
  }
  const zipped = zipSync(files);
  return zipped.buffer.slice(zipped.byteOffset, zipped.byteOffset + zipped.byteLength);
}

function dataNodes(root, attribute) {
  return walk(root).filter((node) => node.props?.[attribute] !== undefined);
}

function nodesWithClass(root, className) {
  return walk(root).filter((node) =>
    String(node.props?.class || "")
      .split(/\s+/)
      .includes(className)
  );
}

async function settle() {
  await vue.nextTick();
  await vue.nextTick();
  await vue.nextTick();
}

function withContainerWidth(t, widthPx) {
  const originalWidth = Object.getOwnPropertyDescriptor(Object.prototype, "clientWidth");
  const originalHeight = Object.getOwnPropertyDescriptor(Object.prototype, "clientHeight");
  Object.defineProperty(Object.prototype, "clientWidth", {
    configurable: true,
    get: () => widthPx,
  });
  Object.defineProperty(Object.prototype, "clientHeight", {
    configurable: true,
    get: () => 100_000,
  });
  t.after(() => {
    if (originalWidth) Object.defineProperty(Object.prototype, "clientWidth", originalWidth);
    else delete Object.prototype.clientWidth;
    if (originalHeight) Object.defineProperty(Object.prototype, "clientHeight", originalHeight);
    else delete Object.prototype.clientHeight;
  });
}

// 1. WASM false-positive paragraphMarkDeleted sanitization
test("body w:del after w:pPr/w:rPr never fabricates a Paragraph mark deletion", async () => {
  const buffer = buildDocxBuffer({
    documentXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:p>` +
      `<w:pPr><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="24"/></w:rPr></w:pPr>` +
      `<w:r><w:t>落户服务</w:t></w:r>` +
      `<w:del w:id="1" w:author="Reviewer" w:date="2026-12-21T03:00:00Z"><w:r><w:delText>期与</w:delText></w:r></w:del>` +
      `<w:r><w:t>损失赔偿协议</w:t></w:r>` +
      `</w:p>` +
      `<w:p><w:r><w:t></w:t></w:r></w:p>` +
      `</w:body></w:document>`,
  });

  const { model } = await core.importDocxBuffer(buffer, { useWorker: false });
  assert.equal(model.nodes[0].paragraphMarkDeleted, undefined);
  assert.equal(core.paragraphHasDeletedParagraphMark(model.nodes[0]), false);
  assert.equal(
    core.paragraphCollapsesIntoPreviousParagraph(model.nodes[1], model.nodes[0]),
    false
  );

  const changes = core.collectTrackedChangesFromModel(model);
  assert.deepEqual(
    changes.map((c) => ({ kind: c.kind, text: c.text, author: c.author })),
    [{ kind: "deletion", text: "期与", author: "Reviewer" }]
  );
});

// 2. Real paragraph-mark deletions never render as gutter cards
test("genuine paragraph-mark revisions stay out of the gutter even in balloons mode", async (t) => {
  withContainerWidth(t, 1440);
  const buffer = buildDocxBuffer({
    documentXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:p>` +
      `<w:pPr><w:rPr><w:del w:id="10" w:author="Ada" w:date="2026-12-21T03:00:00Z"/></w:rPr></w:pPr>` +
      `<w:r><w:t>First paragraph</w:t></w:r>` +
      `</w:p>` +
      `</w:body></w:document>`,
  });
  const { model } = await core.importDocxBuffer(buffer, { useWorker: false });
  assert.equal(core.paragraphHasDeletedParagraphMark(model.nodes[0]), true);

  const changes = core.collectTrackedChangesFromModel(model);
  assert.equal(changes.length, 1);
  assert.equal(changes[0].isParagraphMark, true);
  assert.equal(core.trackedChangeUsesGutterBalloon(changes[0]), false);
  assert.equal(core.trackedChangeDuplicatesInlineMarkup(changes[0]), true);

  const mounted = await mount(DocxViewerRoot, {
    model,
    zoomScale: 100,
    showTrackedChanges: true,
    revisionDisplay: "balloons",
  });
  t.after(() => mounted.app.unmount());
  await settle();
  assert.deepEqual(nodesWithClass(mounted.root, "docx-gutter-card"), []);
});

// 3. Dense page layout never shifts cards above their own anchors
test("layoutTrackedChangesForPage never pulls cards above their anchors when overflowing", () => {
  const annotations = Array.from({ length: 12 }, (_, index) => ({
    id: `comment:c-${index}`,
    location: { kind: "paragraph", nodeIndex: index },
    ordinal: index + 1,
    comment: {
      id: `c-${index}`,
      commentId: index + 1,
      author: "Reviewer",
      text: `Comment ${index + 1}`,
      nodeIndex: index,
      location: { kind: "paragraph", nodeIndex: index },
    },
  }));
  const anchors = new Map(
    annotations.map((entry, index) => [entry.id, { x: 72, y: 160 + index * 70 }])
  );
  const heights = new Map(annotations.map((entry) => [entry.id, 110]));

  const positioned = core.layoutTrackedChangesForPage(
    annotations,
    anchors,
    heights,
    816,
    1056
  );

  assert.equal(positioned[0].top, 152, "first card stays aligned at anchorY - 8");
  for (let index = 0; index < positioned.length; index += 1) {
    const entry = positioned[index];
    assert.ok(
      entry.top >= Math.max(8, entry.anchorY - 8),
      `card ${index} top ${entry.top} must never sit above its anchor ${entry.anchorY}`
    );
    if (index > 0) {
      const previous = positioned[index - 1];
      assert.ok(
        entry.top >= previous.top + previous.heightPx,
        `card ${index} must not overlap card ${index - 1}`
      );
    }
  }
});

// 4. Stepped SVG connectors route to card top & same-line markers spread horizontally
test("DocxPageSurface spreads same-line markers horizontally and routes elbow paths to card top", async (t) => {
  const rect = (left, top, width, height) => ({
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  });
  const baseModel = core.createBlankDocumentModel();
  const model = {
    ...baseModel,
    nodes: [{ type: "paragraph", children: [{ type: "text", text: "Same-line target paragraph" }] }],
  };
  const mounted = await mount(DocxPageSurface, {
    pageIndex: 0,
    pageLayout: {
      pageWidthPx: 816,
      pageHeightPx: 1056,
      marginsPx: { top: 72, bottom: 72, left: 72, right: 72 },
    },
    pageNodeSegments: [{ nodeIndex: 0 }],
    model,
    pageWidthPx: 816,
    pageContentWidthPx: 672,
    pageNumber: 1,
    totalPages: 1,
    zoomFactor: 1,
    commentsEnabled: true,
    trackedChangesEnabled: true,
    revisionDisplay: "inline",
    comments: [
      { id: "c1", commentId: 1, text: "First", nodeIndex: 0, location: { kind: "paragraph", nodeIndex: 0 } },
      { id: "c2", commentId: 2, text: "Second", nodeIndex: 0, location: { kind: "paragraph", nodeIndex: 0 } },
      { id: "c3", commentId: 3, text: "Third", nodeIndex: 0, location: { kind: "paragraph", nodeIndex: 0 } },
    ],
  });
  t.after(() => mounted.app.unmount());

  // Patch the mounted page surface host node before the queued anchor measurement runs
  const pageSurfaceNode = nodesWithClass(mounted.root, "docx-page-surface")[0];
  assert.ok(pageSurfaceNode);
  const paraHost = {
    getBoundingClientRect: () => rect(72, 200, 628, 16),
    hasAttribute: () => false,
    getAttribute: () => null,
    querySelectorAll: () => [],
  };
  pageSurfaceNode.offsetWidth = 816;
  pageSurfaceNode.offsetHeight = 1056;
  pageSurfaceNode.hasAttribute = () => false;
  pageSurfaceNode.getAttribute = () => null;
  pageSurfaceNode.getBoundingClientRect = () => rect(0, 0, 816, 1056);
  pageSurfaceNode.querySelector = (selector) =>
    selector.includes('data-docx-paragraph-node-index="0"') ? paraHost : null;
  pageSurfaceNode.querySelectorAll = () => [];

  await new Promise((resolve) => setTimeout(resolve, 25));
  await settle();

  const markers = dataNodes(mounted.root, "data-docx-comment-marker");
  assert.equal(markers.length, 3);
  // Same vertical top, horizontally separated
  assert.deepEqual(
    markers.map((m) => m.props.style.top),
    ["209px", "209px", "209px"]
  );
  const lefts = markers.map((m) => Number.parseFloat(m.props.style.left));
  assert.ok(lefts[0] < lefts[1] && lefts[1] < lefts[2], `expected increasing lefts, got ${lefts}`);

  const cards = nodesWithClass(mounted.root, "docx-gutter-card");
  const cardTops = cards.map((card) => Number.parseFloat(card.props.style.top));
  const leaders = dataNodes(mounted.root, "data-docx-gutter-leader-id");
  assert.equal(leaders.length, 3);
  // First leader is straight horizontal (targetY === startY === 216)
  assert.equal((leaders[0].props.d.match(/L /g) ?? []).length, 1);
  // Second and third leaders bend down via elbow lanes to their staggered card attachment Ys
  assert.equal((leaders[1].props.d.match(/L /g) ?? []).length, 3);
  assert.equal((leaders[2].props.d.match(/L /g) ?? []).length, 3);
  assert.ok(leaders[1].props.d.endsWith(` ${cardTops[1] + 24}`), `leader 1 path: ${leaders[1].props.d}`);
  assert.ok(leaders[2].props.d.endsWith(` ${cardTops[2] + 24}`), `leader 2 path: ${leaders[2].props.d}`);
});

// 4b. Comment replies resolve to their thread root's inline span (never paragraph top above root)
test("resolveGutterAnnotationAnchorsInPage aligns replies to their thread root's inline span", () => {
  const annotations = core.buildPageGutterAnnotations({
    pageSegments: [{ nodeIndex: 0 }],
    comments: [
      {
        id: "p:0:comment:1",
        commentId: 1,
        author: "A",
        text: "Root",
        nodeIndex: 0,
        location: { kind: "paragraph", nodeIndex: 0 },
      },
      {
        id: "p:0:comment:2",
        commentId: 2,
        parentId: 1,
        author: "B",
        text: "Reply 1",
        nodeIndex: 0,
        location: { kind: "paragraph", nodeIndex: 0 },
      },
      {
        id: "p:0:comment:3",
        commentId: 3,
        parentId: 2,
        author: "C",
        text: "Nested Reply",
        nodeIndex: 0,
        location: { kind: "paragraph", nodeIndex: 0 },
      },
    ],
  });

  const rect = (left, top, width, height) => ({
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  });
  const rootSpan = {
    getBoundingClientRect: () => rect(120, 162, 80, 14),
    hasAttribute: (name) => name === "data-docx-comment-ids",
    getAttribute: (name) => (name === "data-docx-comment-ids" ? "1" : null),
    querySelectorAll: () => [],
  };
  const paragraphHost = {
    getBoundingClientRect: () => rect(72, 158, 600, 40),
    hasAttribute: () => false,
    getAttribute: () => null,
    querySelectorAll: () => [rootSpan],
  };
  const page = {
    offsetWidth: 816,
    offsetHeight: 1056,
    getBoundingClientRect: () => rect(0, 0, 816, 1056),
    hasAttribute: () => false,
    getAttribute: () => null,
    querySelector: (selector) =>
      selector.includes('data-docx-paragraph-node-index="0"') ? paragraphHost : null,
    querySelectorAll: () => [rootSpan],
  };

  const anchors = core.resolveGutterAnnotationAnchorsInPage(page, annotations);
  assert.deepEqual(anchors.get("comment:p:0:comment:1"), { x: 120, y: 162 });
  assert.deepEqual(anchors.get("comment:p:0:comment:2"), { x: 120, y: 162 });
  assert.deepEqual(anchors.get("comment:p:0:comment:3"), { x: 120, y: 162 });

  const positioned = core.layoutTrackedChangesForPage(
    annotations,
    anchors,
    undefined,
    816,
    1056
  );
  assert.deepEqual(
    positioned.map((e) => e.annotation.comment.commentId),
    [1, 2, 3],
    "root stays before replies in laid-out card order"
  );
});

// 4c. Connectors start directly at exact inline change / highlight position with consistent style
test("DocxPageSurface draws consistent connectors directly from inline change and comment positions", async (t) => {
  const rect = (left, top, width, height) => ({
    left,
    top,
    width,
    height,
    right: left + width,
    bottom: top + height,
  });
  const baseModel = core.createBlankDocumentModel();
  const model = {
    ...baseModel,
    nodes: [
      { type: "paragraph", children: [{ type: "text", text: "Commented text" }] },
      { type: "paragraph", children: [{ type: "text", text: "Deleted change line" }] },
    ],
  };

  const mounted = await mount(DocxPageSurface, {
    pageIndex: 0,
    pageLayout: {
      pageWidthPx: 816,
      pageHeightPx: 1056,
      marginsPx: { top: 72, bottom: 72, left: 72, right: 72 },
    },
    pageNodeSegments: [{ nodeIndex: 0 }, { nodeIndex: 1 }],
    model,
    pageWidthPx: 816,
    pageContentWidthPx: 672,
    pageNumber: 1,
    totalPages: 1,
    zoomFactor: 1,
    commentsEnabled: true,
    trackedChangesEnabled: true,
    revisionDisplay: "balloons",
    comments: [
      { id: "c1", commentId: 1, text: "Note", nodeIndex: 0, location: { kind: "paragraph", nodeIndex: 0 } },
    ],
    trackedChanges: [
      {
        id: "del-1",
        inlineAnchorId: "deletion-1",
        kind: "deletion",
        text: "removed",
        nodeIndex: 1,
        location: { kind: "paragraph", nodeIndex: 1 },
      },
    ],
  });
  t.after(() => mounted.app.unmount());

  const pageSurfaceNode = nodesWithClass(mounted.root, "docx-page-surface")[0];
  assert.ok(pageSurfaceNode);
  const commentSpan = {
    getBoundingClientRect: () => rect(120, 160, 160, 16),
    hasAttribute: (name) => name === "data-docx-comment-ids",
    getAttribute: (name) => (name === "data-docx-comment-ids" ? "1" : null),
    querySelectorAll: () => [],
  };
  const deletionAnchor = {
    getBoundingClientRect: () => rect(340, 260, 0, 16),
    hasAttribute: (name) => name === "data-docx-tracked-change-anchor",
    getAttribute: (name) => (name === "data-docx-tracked-change-anchor" ? "deletion-1" : null),
    querySelectorAll: () => [],
  };
  const para0 = {
    getBoundingClientRect: () => rect(72, 158, 600, 20),
    hasAttribute: () => false,
    getAttribute: () => null,
    querySelectorAll: (sel) => (sel.includes("data-docx-comment-ids") ? [commentSpan] : []),
  };
  const para1 = {
    getBoundingClientRect: () => rect(72, 258, 600, 20),
    hasAttribute: () => false,
    getAttribute: () => null,
    querySelectorAll: (sel) => (sel.includes("data-docx-tracked-change-anchor") ? [deletionAnchor] : []),
  };
  pageSurfaceNode.offsetWidth = 816;
  pageSurfaceNode.offsetHeight = 1056;
  pageSurfaceNode.hasAttribute = () => false;
  pageSurfaceNode.getAttribute = () => null;
  pageSurfaceNode.getBoundingClientRect = () => rect(0, 0, 816, 1056);
  pageSurfaceNode.querySelector = (selector) => {
    if (selector.includes('data-docx-paragraph-node-index="0"')) return para0;
    if (selector.includes('data-docx-paragraph-node-index="1"')) return para1;
    if (selector.includes('data-docx-tracked-change-anchor="deletion-1"')) return deletionAnchor;
    return null;
  };
  pageSurfaceNode.querySelectorAll = (selector) => {
    if (selector.includes("data-docx-comment-ids")) return [commentSpan];
    if (selector.includes("data-docx-tracked-change-anchor")) return [deletionAnchor];
    return [];
  };

  await new Promise((resolve) => setTimeout(resolve, 25));
  await settle();

  const leaders = dataNodes(mounted.root, "data-docx-gutter-leader-id");
  assert.equal(leaders.length, 2);
  // Comment connector starts directly at highlight right-bottom (280, 176)
  assert.match(leaders[0].props.d, /^M 280 176 L 844 176$/);
  // Deletion connector starts directly at inline deletion caret (340, 276)
  assert.match(leaders[1].props.d, /^M 340 276 L 844 276$/);
  // Both connectors share the same consistent dashed rendering style
  assert.equal(leaders[0].props["stroke-dasharray"], "3 2");
  assert.equal(leaders[1].props["stroke-dasharray"], "3 2");

  // Inline deletion tick sits right at x=340 inside the text (not stranded in right margin)
  const delTick = dataNodes(mounted.root, "data-docx-gutter-marker-id").find(
    (node) => node.props["data-docx-gutter-marker-id"] === "change:del-1"
  );
  assert.ok(delTick);
  assert.equal(delTick.props.style.left, "339px");
  assert.equal(delTick.props.style.top, "260px");
});

// 5. Block-level comment ranges, single-quoted w:id, and multi-paragraph comment highlights
test("block-level comment ranges, single-quoted w:id, and multi-paragraph comments anchor and highlight cleanly", async () => {
  const buffer = buildDocxBuffer({
    documentXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:p><w:r><w:t>Intro paragraph</w:t></w:r></w:p>` +
      `<w:commentRangeStart w:id="10"/>` +
      `<w:p><w:r><w:t>Body-level commented paragraph</w:t></w:r></w:p>` +
      `<w:commentRangeEnd w:id="10"/>` +
      `<w:p><w:commentRangeStart w:id='11'/><w:r><w:t>Single quoted id</w:t></w:r><w:commentRangeEnd w:id='11'/><w:r><w:commentReference w:id='11'/></w:r></w:p>` +
      `<w:p><w:r><w:t>Start </w:t></w:r><w:commentRangeStart w:id="12"/><w:r><w:t>span one</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>Middle paragraph inside comment 12</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>span three</w:t></w:r><w:commentRangeEnd w:id="12"/><w:r><w:commentReference w:id="12"/></w:r></w:p>` +
      `</w:body></w:document>`,
    commentsXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:comment w:id="10" w:author="A"><w:p><w:r><w:t>Block level note</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id='11' w:author='B'><w:p><w:r><w:t>Single quote note</w:t></w:r></w:p></w:comment>` +
      `<w:comment w:id="12" w:author="C"><w:p><w:r><w:t>Multi para note</w:t></w:r></w:p></w:comment>` +
      `</w:comments>`,
  });

  const { model } = await core.importDocxBuffer(buffer, { useWorker: false });
  const collected = core.collectCommentsFromModel(model);
  const byId = new Map(collected.map((c) => [c.commentId, c]));

  assert.equal(byId.get(10)?.nodeIndex, 1, "block-level comment anchors to paragraph 1, not fallback 0");
  assert.equal(byId.get(10)?.anchorText, "Body-level commented paragraph");
  assert.equal(byId.get(11)?.nodeIndex, 2);
  assert.equal(byId.get(11)?.anchorText, "Single quoted id");
  assert.equal(byId.get(12)?.nodeIndex, 3, "multi-para comment anchors once at start paragraph");

  // Middle paragraph (node 4) also receives the highlight range
  assert.deepEqual(model.nodes[4].commentRanges, [
    {
      commentId: 12,
      start: 0,
      end: "Middle paragraph inside comment 12".length,
      anchorText: "Middle paragraph inside comment 12",
    },
  ]);
});

// 6. Multi-run deletions preserve spaces + unmatched XML units never desync mapping
test("multi-run deletions preserve whitespace and unmatched XML units do not break subsequent tracked runs", () => {
  const multiRunDel = {
    type: "paragraph",
    children: [
      { type: "text", text: "Start " },
      { type: "text", text: " end" },
    ],
    sourceXml:
      `<w:p>` +
      `<w:r><w:t xml:space="preserve">Start </w:t></w:r>` +
      `<w:del w:id="2" w:author="Ada">` +
      `<w:r><w:delText xml:space="preserve">first </w:delText></w:r>` +
      `<w:r><w:delText xml:space="preserve">second </w:delText></w:r>` +
      `<w:r><w:delText>third</w:delText></w:r>` +
      `</w:del>` +
      `<w:r><w:t xml:space="preserve"> end</w:t></w:r>` +
      `</w:p>`,
  };
  const html = renderStaticHtml(
    renderParagraphRuns(
      multiRunDel,
      "del-spaces",
      "light",
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      { showTrackedChanges: true, revisionDisplay: "inline" }
    )
  );
  assert.match(html, /first <\/span><span[^>]*>second <\/span><span[^>]*>third/u);

  // Unmatched unit in XML (e.g. a dropped run / mc:Fallback) must not orphan a later <w:ins>
  const withFallback = {
    type: "paragraph",
    children: [
      { type: "text", text: "Before " },
      { type: "text", text: "inserted" },
    ],
    sourceXml:
      `<w:p>` +
      `<w:r><w:t xml:space="preserve">Before </w:t></w:r>` +
      `<mc:AlternateContent><mc:Fallback><w:r><w:t>FallbackOnlyText</w:t></w:r></mc:Fallback></mc:AlternateContent>` +
      `<w:ins w:id="9" w:author="Ada"><w:r><w:t>inserted</w:t></w:r></w:ins>` +
      `</w:p>`,
  };
  const markup = core.resolveParagraphTrackedMarkup(withFallback);
  assert.equal(markup?.inlineChangeByVisibleChildIndex[1]?.kind, "insertion");
});

// 7. Balloons mode emits zero-width line anchors & preserves comment highlights after w:del
test("balloons mode emits deletion line anchors and preserves comment highlights after deleted w:t runs", () => {
  const paragraph = {
    type: "paragraph",
    children: [
      { type: "text", text: "Before " },
      { type: "text", text: "removed" },
      { type: "text", text: "commented text" },
    ],
    commentRanges: [
      { commentId: 5, start: 14, end: 28, anchorText: "commented text" },
    ],
    sourceXml:
      `<w:p>` +
      `<w:r><w:t xml:space="preserve">Before </w:t></w:r>` +
      `<w:del w:id="8" w:author="Ada"><w:r><w:t>removed</w:t></w:r></w:del>` +
      `<w:commentRangeStart w:id="5"/>` +
      `<w:r><w:t>commented text</w:t></w:r>` +
      `<w:commentRangeEnd w:id="5"/>` +
      `</w:p>`,
  };
  const html = renderStaticHtml(
    renderParagraphRuns(
      paragraph,
      "balloons-anchor",
      "light",
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      undefined,
      { showTrackedChanges: true, revisionDisplay: "balloons", showCommentHighlights: true }
    )
  );
  assert.doesNotMatch(html, /removed/u);
  assert.match(html, /data-docx-tracked-change-anchor="deletion-8"/u);
  assert.match(html, /data-docx-comment-ids="5"/u);
  assert.match(html, /background-color:/u);
});

// 8. DocxParagraphHost skips Pretext line slicing for inline deletions
test("DocxParagraphHost preserves inline short deletions without Pretext offset slicing corruption", async (t) => {
  const paragraph = {
    type: "paragraph",
    children: [
      { type: "text", text: "依据" },
      { type: "text", text: "相" },
      { type: "text", text: "关" },
      { type: "text", text: "法律" },
      { type: "text", text: "规定" },
    ],
    sourceXml:
      `<w:p>` +
      `<w:r><w:t>依据</w:t></w:r>` +
      `<w:ins w:id="1" w:author="A"><w:r><w:t>相</w:t></w:r></w:ins>` +
      `<w:del w:id="2" w:author="A"><w:r><w:delText>有</w:delText></w:r></w:del>` +
      `<w:r><w:t>关</w:t></w:r>` +
      `<w:ins w:id="3" w:author="A"><w:r><w:t>法律</w:t></w:r></w:ins>` +
      `<w:r><w:t>规定</w:t></w:r>` +
      `</w:p>`,
  };
  const mounted = await mount(DocxParagraphHost, {
    paragraph,
    paragraphIndex: 0,
    editable: false,
    showTrackedChanges: true,
    revisionDisplay: "inline",
    deterministicLineBoxes: true,
    wrappedImageBodyWidthPx: 600,
  });
  t.after(() => mounted.app.unmount());

  const host = dataNodes(mounted.root, "data-docx-paragraph-host")[0];
  const html = host?.props?.innerHTML ?? "";
  assert.match(html, /data-docx-tracked-change="deletion"[^>]*>有</u);
  assert.match(html, /data-docx-tracked-change="insertion"[^>]*>相</u);
  assert.match(html, /data-docx-tracked-change="insertion"[^>]*>法律</u);
  assert.doesNotMatch(html, /white-space:nowrap/u);
});

// 9. End-to-end replica of Chinese contract ("落户服务损失赔偿协议")
test("contract with mixed insertions, deletions, and comments defaults to inline revisions and comment-only aligned gutter", async (t) => {
  withContainerWidth(t, 1440);
  const buffer = buildDocxBuffer({
    documentXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>` +
      `<w:p><w:pPr><w:jc w:val="center"/><w:rPr><w:b/><w:sz w:val="36"/></w:rPr></w:pPr>` +
      `<w:r><w:t>落户服务</w:t></w:r>` +
      `<w:del w:id="1" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>期与</w:delText></w:r></w:del>` +
      `<w:r><w:t>损失赔偿协议</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>` +
      `<w:ins w:id="2" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:t>联系地址：【】</w:t></w:r></w:ins></w:p>` +
      `<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>` +
      `<w:r><w:t>双方经平等协商，依据</w:t></w:r>` +
      `<w:del w:id="3" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>《中华人民共和国劳动合同法》《最高人民法院关于审理劳动争议案件适用法律问题的解释（二）》等</w:delText></w:r></w:del>` +
      `<w:ins w:id="4" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:t>相</w:t></w:r></w:ins>` +
      `<w:del w:id="5" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>有</w:delText></w:r></w:del>` +
      `<w:r><w:t>关</w:t></w:r>` +
      `<w:ins w:id="6" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:t>法律</w:t></w:r></w:ins>` +
      `<w:r><w:t>规定，就乙方享受落户特殊待遇后的服务期与损失赔偿事宜，达成如下协议：</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>` +
      `<w:r><w:t>2. 损失赔偿以本协议第一条确认的核定价值为基数，</w:t></w:r>` +
      `<w:commentRangeStart w:id="0"/>` +
      `<w:r><w:t>按未履行服务期年限占服务期总年限的比例折算</w:t></w:r>` +
      `<w:commentRangeEnd w:id="0"/>` +
      `<w:r><w:commentReference w:id="0"/></w:r>` +
      `<w:r><w:t>，已履行年限越多，赔偿金额相应递减；</w:t></w:r></w:p>` +
      `<w:p><w:pPr><w:rPr><w:sz w:val="24"/></w:rPr></w:pPr>` +
      `<w:r><w:t>1. 乙方在服务期内因个人原因主动解除劳动合同（辞职），或</w:t></w:r>` +
      `<w:del w:id="7" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>因</w:delText></w:r></w:del>` +
      `<w:del w:id="8" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>严重</w:delText></w:r></w:del>` +
      `<w:del w:id="9" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:20:00Z"><w:r><w:delText>违纪等个人过错</w:delText></w:r></w:del>` +
      `<w:r><w:t>被甲方依法解除劳动合同的，应向甲方承担损失赔偿责任；</w:t></w:r></w:p>` +
      `</w:body></w:document>`,
    commentsXml:
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>` +
      `<w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">` +
      `<w:comment w:id="0" w:author="xxaaas xxdqd22" w:date="2026-12-21T11:21:00Z">` +
      `<w:p><w:r><w:t>按年还是按月折，建议按月，最好后面加上计算公式</w:t></w:r></w:p>` +
      `</w:comment></w:comments>`,
  });

  const { model } = await core.importDocxBuffer(buffer, { useWorker: false });
  // Zero false-positive Paragraph mark changes
  assert.equal(
    core.collectTrackedChangesFromModel(model).some((c) => c.isParagraphMark || c.text === "Paragraph mark"),
    false
  );

  // Default viewer mode (inline): body renders insertions & deletions inline,
  // right gutter displays ONLY the 1 real Word comment card with visible index "1".
  const mounted = await mount(DocxViewerRoot, {
    model,
    zoomScale: 100,
    showTrackedChanges: true,
    showComments: true,
  });
  t.after(() => mounted.app.unmount());
  await settle();

  const bodyHtml = dataNodes(mounted.root, "data-docx-paragraph-host")
    .map((node) => node.props.innerHTML ?? "")
    .join("\n");
  assert.match(bodyHtml, /data-docx-tracked-change="deletion"[^>]*>期与</u);
  assert.match(bodyHtml, /data-docx-tracked-change="deletion"[^>]*>《中华人民共和国劳动合同法》/u);
  assert.match(bodyHtml, /data-docx-tracked-change="deletion"[^>]*>有</u);
  assert.match(bodyHtml, /data-docx-tracked-change="deletion"[^>]*>违纪等个人过错</u);
  assert.match(bodyHtml, /data-docx-tracked-change="insertion"[^>]*>联系地址：【】</u);
  assert.match(bodyHtml, /data-docx-comment-ids="0"/u);

  const cards = nodesWithClass(mounted.root, "docx-gutter-card");
  assert.equal(cards.length, 1, "only real Word comment appears in the right gutter by default");
  assert.match(textContent(cards[0]), /按年还是按月折，建议按月，最好后面加上计算公式/u);
  const indexBadge = nodesWithClass(cards[0], "docx-gutter-card-index")[0];
  assert.ok(indexBadge, "comment card displays its visible index badge");
  assert.equal(textContent(indexBadge).trim(), "1");
  assert.doesNotMatch(textContent(mounted.root), /Paragraph mark/u);
});

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

import {
  importFromDemo,
  mount,
  vue,
  walk,
} from "./vue-test-renderer.mjs";

const {
  DocxEditor,
  DocxPageFooter,
  DocxPageHeader,
  DocxPageSurface,
  DocxParagraphHost,
  DocxViewer,
} = await importFromDemo("@arcships/vue-docx");
const { wasmBuildDocModelFromBytes } = await importFromDemo("@arcships/docx-core");

function classes(node) {
  return String(node?.props?.class || "").split(/\s+/).filter(Boolean);
}

function hasClass(node, name) {
  return classes(node).includes(name);
}

function descendants(node) {
  return walk(node, []).slice(1);
}

function decodeHtml(value) {
  return value
    .replace(/&#(\d+);/g, (_match, code) => String.fromCodePoint(Number(code)))
    .replace(/&#x([\da-f]+);/gi, (_match, code) => String.fromCodePoint(Number.parseInt(code, 16)))
    .replace(/&nbsp;/gi, " ")
    .replace(/&lt;/gi, "<")
    .replace(/&gt;/gi, ">")
    .replace(/&quot;/gi, '"')
    .replace(/&#39;/gi, "'")
    .replace(/&amp;/gi, "&");
}

function normalizeText(value) {
  return String(value || "").replace(/\u00a0/g, " ").replace(/\s+/g, " ").trim();
}

function htmlText(value) {
  return normalizeText(decodeHtml(String(value || "").replace(/<[^>]*>/g, " ")));
}

function nodeText(node) {
  if (!node) return "";
  if (node.type === "#text" || node.type === "#static") return normalizeText(node.text);
  const ownHtml = node.props?.innerHTML ? htmlText(node.props.innerHTML) : "";
  const childText = (node.children || []).map((child) => nodeText(child)).join(" ");
  return normalizeText(`${ownHtml} ${childText}`);
}

function sourceKind(source) {
  if (!source) return "missing";
  if (source.startsWith("blob:")) return "blob";
  if (source.startsWith("data:")) return "data";
  if (source.startsWith("http://") || source.startsWith("https://")) return "http";
  return "relative";
}

function nodeImages(node) {
  const images = [];
  for (const item of [node, ...descendants(node)]) {
    if (item.type === "img") images.push({ sourceKind: sourceKind(String(item.props?.src || "")) });
    const html = String(item.props?.innerHTML || "");
    for (const match of html.matchAll(/<img\b[^>]*>/gi)) {
      const source = match[0].match(/\bsrc=["']([^"']*)["']/i)?.[1] || "";
      images.push({ sourceKind: sourceKind(source) });
    }
  }
  return images;
}

function directChildren(node, predicate) {
  return (node?.children || []).filter(predicate);
}

function normalizeTable(node) {
  const rows = [node, ...descendants(node)]
    .filter((item) => item.type === "tr")
    .map((row) => directChildren(row, (cell) => cell.type === "td" || cell.type === "th")
      .map((cell) => ({ text: nodeText(cell), images: nodeImages(cell) })));
  return {
    type: "table",
    text: normalizeText(rows.flat().map((cell) => cell.text).join(" ")),
    rows,
    images: nodeImages(node),
  };
}

function normalizeParagraph(node) {
  return { type: "paragraph", text: nodeText(node), images: nodeImages(node) };
}

function sectionShape(node) {
  return { text: nodeText(node), images: node ? nodeImages(node) : [] };
}

function pageShape(index, nodes, header, footer, root) {
  return {
    index,
    nodes,
    text: normalizeText(nodes.map((node) => node.text).join(" ")),
    tables: nodes.filter((node) => node.type === "table").length,
    cells: nodes.reduce((total, node) => total + (node.type === "table" ? node.rows.flat().length : 0), 0),
    images: nodeImages(root).length,
    header,
    footer,
  };
}

function viewerPages(root) {
  // The live page shell always wraps paper surfaces. Prefer the surface tree:
  // header/footer furniture is a sibling of the clipped body, so the legacy
  // direct-child scan below would miss it.
  const hasSurfaces = walk(root).some((node) =>
    node.props?.["data-docx-page-surface"] === true ||
    node.props?.["data-docx-page-surface"] === "true");
  if (hasSurfaces) return surfacePages(root);

  const legacyPages = walk(root)
    .filter((node) => node.props?.["data-testid"] === "docx-page")
    .map((page, index) => {
      const nodes = directChildren(page, (child) =>
        hasClass(child, "docx-viewer-paragraph") || hasClass(child, "docx-viewer-table"))
        .map((node) => hasClass(node, "docx-viewer-table") ? normalizeTable(node) : normalizeParagraph(node));
      const header = directChildren(page, (node) => hasClass(node, "docx-page-section--header"))[0];
      const footer = directChildren(page, (node) => hasClass(node, "docx-page-section--footer"))[0];
      return pageShape(index, nodes, sectionShape(header), sectionShape(footer), page);
    });
  return legacyPages.length > 0 ? legacyPages : surfacePages(root);
}

function surfacePages(root) {
  return walk(root)
    .filter((node) => node.props?.["data-docx-page-wrapper"] === true || node.props?.["data-docx-page-wrapper"] === "true")
    .map((wrapper) => {
      const surface = descendants(wrapper).find((node) =>
        node.props?.["data-docx-page-surface"] === true || node.props?.["data-docx-page-surface"] === "true");
      const body = descendants(surface).find((node) =>
        node.props?.["data-docx-page-body"] === true || node.props?.["data-docx-page-body"] === "true");
      const nodes = directChildren(body, (node) =>
        hasClass(node, "docx-paragraph-host") || hasClass(node, "docx-table-host"))
        .map((node) => hasClass(node, "docx-table-host") ? normalizeTable(node) : normalizeParagraph(node));
      const header = descendants(surface).find((node) =>
        node.props?.["data-docx-page-header"] === true ||
        node.props?.["data-docx-page-header"] === "true" ||
        hasClass(node, "docx-page-header"));
      const footer = descendants(surface).find((node) =>
        node.props?.["data-docx-page-footer"] === true ||
        node.props?.["data-docx-page-footer"] === "true" ||
        hasClass(node, "docx-page-footer"));
      return pageShape(Number(wrapper.props?.["data-docx-page-index"] || 0), nodes, sectionShape(header), sectionShape(footer), surface);
    })
    .sort((left, right) => left.index - right.index);
}

function interaction(root) {
  const nodes = walk(root);
  return {
    contentEditableTrue: nodes.filter((node) => node.props?.contenteditable === "true").length,
    inputs: nodes.filter((node) =>
      node.type === "input" &&
      !hasClass(node, "docx-viewer__file-input") &&
      !hasClass(node, "office-status-bar__zoom-slider")).length,
    selects: nodes.filter((node) => node.type === "select").length,
    resizeHandles: nodes.filter((node) => classes(node).some((name) =>
      /resize-handle|column-handle|move-handle|add-row/.test(name))).length,
  };
}

function structure(pages, interactionState) {
  const nodes = pages.flatMap((page) => page.nodes);
  return {
    pageCount: pages.length,
    pages,
    totals: {
      nodes: nodes.length,
      paragraphs: nodes.filter((node) => node.type === "paragraph").length,
      tables: nodes.filter((node) => node.type === "table").length,
      cells: nodes.reduce((total, node) => total + (node.type === "table" ? node.rows.flat().length : 0), 0),
      images: pages.reduce((total, page) => total + page.images, 0),
    },
    interaction: interactionState,
  };
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function installDomEnvironment(t) {
  const originalWindow = globalThis.window;
  const originalDocument = globalThis.document;
  const originalResizeObserver = globalThis.ResizeObserver;
  const originalRect = Object.getOwnPropertyDescriptor(Object.prototype, "getBoundingClientRect");
  const originalClientHeight = Object.getOwnPropertyDescriptor(Object.prototype, "clientHeight");

  class FakeText {
    constructor(text) { this.textContent = String(text); }
    get outerHTML() { return escapeHtml(this.textContent); }
  }

  class FakeElement {
    constructor(tagName) {
      this.tagName = String(tagName).toLowerCase();
      this.attributes = new Map();
      this.children = [];
      this.style = {
        cssText: "",
        setProperty(name, value, priority = "") {
          this[name] = `${value}${priority ? ` !${priority}` : ""}`;
        },
      };
    }
    appendChild(child) { this.children.push(child); return child; }
    setAttribute(name, value) { this.attributes.set(String(name), String(value)); }
    get innerHTML() { return this.children.map((child) => child.outerHTML || "").join(""); }
    get outerHTML() {
      const attributes = [...this.attributes].map(([name, value]) =>
        value === "" ? ` ${name}` : ` ${name}="${escapeHtml(value)}"`).join("");
      const styleEntries = Object.entries(this.style)
        .filter(([name, value]) => name !== "setProperty" && name !== "cssText" && value)
        .map(([name, value]) => `${name}:${value}`);
      const styleText = this.style.cssText || styleEntries.join(";");
      const style = styleText ? ` style="${escapeHtml(styleText)}"` : "";
      return `<${this.tagName}${attributes}${style}>${this.innerHTML}</${this.tagName}>`;
    }
    getContext() { return { measureText: (text) => ({ width: String(text).length * 8 }) }; }
  }

  globalThis.window = {
    addEventListener() {},
    removeEventListener() {},
    getSelection() { return null; },
  };
  globalThis.document = {
    body: { append() {} },
    createElement(tagName) { return new FakeElement(tagName); },
    createTextNode(text) { return new FakeText(text); },
    getSelection() { return null; },
  };
  globalThis.ResizeObserver = class ResizeObserver {
    observe() {}
    disconnect() {}
  };
  Object.defineProperty(Object.prototype, "getBoundingClientRect", {
    configurable: true,
    value: () => ({ height: 1056, width: 816, top: 0, left: 0, right: 816, bottom: 1056 }),
  });
  Object.defineProperty(Object.prototype, "clientHeight", {
    configurable: true,
    get: () => 800,
  });

  t.after(() => {
    if (originalWindow === undefined) delete globalThis.window;
    else globalThis.window = originalWindow;
    if (originalDocument === undefined) delete globalThis.document;
    else globalThis.document = originalDocument;
    if (originalResizeObserver === undefined) delete globalThis.ResizeObserver;
    else globalThis.ResizeObserver = originalResizeObserver;
    if (originalRect) Object.defineProperty(Object.prototype, "getBoundingClientRect", originalRect);
    else delete Object.prototype.getBoundingClientRect;
    if (originalClientHeight) Object.defineProperty(Object.prototype, "clientHeight", originalClientHeight);
    else delete Object.prototype.clientHeight;
  });
}

test("DocxViewer and read-only DocxEditor render one public DocModel with identical structure", async (t) => {
  const file = readFileSync(new URL("../../apps/demo/public/samples/invoice-table.docx", import.meta.url));
  const bytes = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);
  const { model } = await wasmBuildDocModelFromBytes(bytes);
  installDomEnvironment(t);

  const Harness = vue.defineComponent({
    setup() {
      return () => vue.h("div", { "data-testid": "docx-parity-harness" }, [
        vue.h("section", { "data-testid": "parity-viewer" }, [
          vue.h(DocxViewer, { model, showToolbar: false }),
        ]),
        vue.h("section", { "data-testid": "parity-editor" }, [vue.h(DocxEditor, {
          model,
          editable: false,
          showToolbar: false,
          showThumbnails: false,
        })]),
      ]);
    },
  });
  const mounted = await mount(Harness);
  await vue.nextTick();

  const viewerRoot = walk(mounted.root).find((node) => node.props?.["data-testid"] === "parity-viewer");
  const editorRoot = walk(mounted.root).find((node) => node.props?.["data-testid"] === "parity-editor");
  const viewer = structure(viewerPages(viewerRoot), interaction(viewerRoot));
  const editor = structure(surfacePages(editorRoot), interaction(editorRoot));

  assert.equal(viewer.totals.cells, 34, "the real invoice fixture must expose all 34 cells");
  assert.equal(editor.totals.cells, 34, "the read-only editor must expose all 34 cells");
  assert.deepEqual(editor.interaction, {
    contentEditableTrue: 0,
    inputs: 0,
    selects: 0,
    resizeHandles: 0,
  });
  assert.deepEqual(editor, viewer, "Viewer and read-only Editor must normalize to the same rendered structure");
  assert.deepEqual(mounted.warnings, []);
  mounted.app.unmount();
});

function paperSizes(root) {
  return walk(root)
    .filter((node) =>
      node.props?.["data-docx-page-wrapper"] === true ||
      node.props?.["data-docx-page-wrapper"] === "true")
    .map((wrapper) => {
      const surface = descendants(wrapper).find((node) =>
        node.props?.["data-docx-page-surface"] === true ||
        node.props?.["data-docx-page-surface"] === "true");
      return `${surface?.props?.["data-docx-page-paper-width"]}x${surface?.props?.["data-docx-page-paper-height"]}`;
    });
}

function parityHarness(model) {
  return vue.defineComponent({
    setup() {
      return () => vue.h("div", { "data-testid": "docx-parity-harness" }, [
        vue.h("section", { "data-testid": "parity-viewer" }, [
          vue.h(DocxViewer, { model, showToolbar: false }),
        ]),
        vue.h("section", { "data-testid": "parity-editor" }, [vue.h(DocxEditor, {
          model,
          editable: false,
          showToolbar: false,
          showThumbnails: false,
        })]),
      ]);
    },
  });
}

test("DOCX parity asserts header/footer furniture and real page sizes", async (t) => {
  installDomEnvironment(t);
  const cases = [
    {
      file: "legal-contract.docx",
      headers: ["Master Services Agreement"],
      footers: ["Confidential"],
      sizes: ["816x1056"],
      first: "816x1056",
    },
    {
      file: "page-sizes.docx",
      headers: ["A4 Portrait Header", "A4 Landscape Header", "Letter Portrait Header"],
      footers: ["A4 Portrait Footer", "A4 Landscape Footer", "Letter Portrait Footer"],
      sizes: ["1123x794", "794x1123", "816x1056"],
      first: "794x1123",
    },
  ];

  for (const entry of cases) {
    const file = readFileSync(new URL(`../../apps/demo/public/samples/${entry.file}`, import.meta.url));
    const bytes = file.buffer.slice(file.byteOffset, file.byteOffset + file.byteLength);
    const { model } = await wasmBuildDocModelFromBytes(bytes);
    const mounted = await mount(parityHarness(model));
    await vue.nextTick();
    try {
      const viewerRoot = walk(mounted.root).find((node) => node.props?.["data-testid"] === "parity-viewer");
      const editorRoot = walk(mounted.root).find((node) => node.props?.["data-testid"] === "parity-editor");
      const viewer = structure(viewerPages(viewerRoot), interaction(viewerRoot));
      const editor = structure(surfacePages(editorRoot), interaction(editorRoot));

      assert.ok(viewer.pageCount > 0, `${entry.file} must render pages`);
      assert.equal(editor.pageCount, viewer.pageCount, entry.file);
      assert.deepEqual(editor, viewer, `${entry.file}: viewer and editor must match`);

      for (const [label, pages] of [["viewer", viewer.pages], ["editor", editor.pages]]) {
        for (const page of pages) {
          assert.ok(page.header.text, `${entry.file} ${label} page ${page.index} has no header`);
          assert.ok(page.footer.text, `${entry.file} ${label} page ${page.index} has no footer`);
          assert.ok(
            entry.headers.some((text) => page.header.text.includes(text)),
            `${entry.file} ${label} page ${page.index} unexpected header: ${page.header.text}`,
          );
          assert.ok(
            entry.footers.some((text) => page.footer.text.includes(text)),
            `${entry.file} ${label} page ${page.index} unexpected footer: ${page.footer.text}`,
          );
        }
      }

      const viewerSizes = paperSizes(viewerRoot);
      const editorSizes = paperSizes(editorRoot);
      assert.ok(viewerSizes.length > 0, `${entry.file}: no paper surface was rendered`);
      assert.equal(
        viewerSizes[0],
        entry.first,
        `${entry.file}: the first page must use the document's section size`,
      );
      assert.deepEqual(editorSizes, viewerSizes, `${entry.file}: editor paper sizes`);
      for (const size of new Set(viewerSizes)) {
        assert.ok(
          entry.sizes.includes(size),
          `${entry.file}: unexpected paper size ${size}`,
        );
      }
    } finally {
      mounted.app.unmount();
    }
  }
});

const PAGE_FIELD_XML = [
  "<w:p>",
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>',
  '<w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r>',
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>',
  "<w:r><w:t>1</w:t></w:r>",
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>',
  "</w:p>",
].join("");

function furnitureParagraph(text) {
  return { type: "paragraph", children: [{ type: "text", text }] };
}

function simpleFieldParagraph(instruction, cachedText) {
  return {
    type: "paragraph",
    children: [{ type: "text", text: cachedText }],
    sourceXml: `<w:p><w:fldSimple w:instr="${instruction}"><w:r><w:t>${cachedText}</w:t></w:r></w:fldSimple></w:p>`,
  };
}

function furnitureModel() {
  return {
    nodes: [],
    metadata: {
      sourceParts: 0,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
    },
  };
}

test("DOCX PAGE fields render OOXML roman and letter numbering formats", async () => {
  const expectations = [
    ["lowerRoman", "i"],
    ["upperRoman", "I"],
    ["lowerLetter", "a"],
    ["upperLetter", "A"],
  ];

  for (const [pageNumberFormat, expected] of expectations) {
    const mounted = await mount(DocxParagraphHost, {
      paragraph: {
        type: "paragraph",
        children: [{ type: "text", text: "1" }],
        sourceXml: PAGE_FIELD_XML,
      },
      paragraphIndex: 0,
      documentTheme: "light",
      pageNumber: 1,
      totalPages: 2,
      pageNumberFormat,
    });
    try {
      assert.equal(nodeText(mounted.root), expected, pageNumberFormat);
    } finally {
      mounted.app.unmount();
    }
  }
});

test("DOCX dynamic fields re-evaluate at render time", async () => {
  const now = new Date();
  const expectedYear = String(now.getFullYear());
  const expectedHour = String(now.getHours()).padStart(2, "0");
  const cases = [
    {
      label: "SECTIONPAGES",
      instruction: "SECTIONPAGES",
      cached: "99",
      expected: "2",
      props: { sectionPages: 2, totalPages: 5 },
    },
    {
      label: "DATE",
      instruction: 'DATE \\@ &quot;yyyy&quot;',
      cached: "1999",
      expected: expectedYear,
      props: {},
    },
    {
      label: "TIME",
      instruction: 'TIME \\@ &quot;HH&quot;',
      cached: "03",
      expected: expectedHour,
      props: {},
    },
    {
      label: "REF",
      instruction: "REF chapterOne",
      cached: "stale reference",
      expected: "Chapter One",
      props: {
        resolveBookmarkFieldValue: (target) =>
          target === "chapterOne" ? "Chapter One" : undefined,
      },
    },
    {
      label: "PAGEREF",
      instruction: "PAGEREF chapterOne",
      cached: "99",
      expected: "3",
      props: {
        resolveBookmarkPageNumber: (target) =>
          target === "chapterOne" ? 3 : undefined,
      },
    },
    {
      label: "IF",
      instruction: 'IF 1 = 1 &quot;Yes&quot; &quot;No&quot;',
      cached: "No",
      expected: "Yes",
      props: {},
    },
    {
      label: "unsupported",
      instruction: "AUTHOR",
      cached: "Old Author",
      expected: "[AUTHOR]",
      props: {},
    },
  ];

  for (const entry of cases) {
    const mounted = await mount(DocxParagraphHost, {
      paragraph: simpleFieldParagraph(entry.instruction, entry.cached),
      paragraphIndex: 0,
      documentTheme: "light",
      pageNumber: 1,
      totalPages: 5,
      ...entry.props,
    });
    try {
      assert.equal(nodeText(mounted.root), entry.expected, entry.label);
    } finally {
      mounted.app.unmount();
    }
  }
});

test("DOCX STYLEREF resolves heading text from the model", async () => {
  const heading = {
    type: "paragraph",
    style: { styleId: "Heading1", styleName: "Heading 1" },
    children: [{ type: "text", text: "Chapter One" }],
  };
  const headerParagraph = simpleFieldParagraph(
    'STYLEREF &quot;Heading 1&quot;',
    "Old heading",
  );
  const model = {
    nodes: [heading],
    metadata: {
      sourceParts: 0,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
    },
  };
  const mounted = await mount(DocxPageSurface, {
    pageIndex: 0,
    pageLayout: {
      pageWidthPx: 816,
      pageHeightPx: 1056,
      marginsPx: { top: 96, bottom: 96, left: 96, right: 96 },
      headerDistancePx: 48,
      footerDistancePx: 48,
    },
    pageNodeSegments: [{ nodeIndex: 0 }],
    model,
    editable: false,
    pageWidthPx: 816,
    pageContentWidthPx: 624,
    pageNumber: 1,
    totalPages: 1,
    headerSection: {
      partName: "header1.xml",
      referenceType: "default",
      nodes: [headerParagraph],
    },
  });

  try {
    const header = walk(mounted.root).find(
      (node) =>
        node.props?.["data-docx-page-header"] === true ||
        node.props?.["data-docx-page-header"] === "true",
    );
    assert.ok(header, "header must render");
    assert.equal(nodeText(header), "Chapter One");
  } finally {
    mounted.app.unmount();
  }
});

test("DOCX REF/PAGEREF resolve bookmarks from the model", async () => {
  const bookmark = {
    type: "paragraph",
    children: [{ type: "text", text: "Chapter One" }],
    sourceXml:
      '<w:p><w:bookmarkStart w:id="1" w:name="chapterOne"/><w:r><w:t>Chapter One</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>',
  };
  const model = {
    nodes: [bookmark],
    metadata: {
      sourceParts: 0,
      warnings: [],
      headerSections: [],
      footerSections: [],
      paragraphStyles: [],
    },
  };
  const mounted = await mount(DocxPageSurface, {
    pageIndex: 0,
    pageLayout: {
      pageWidthPx: 816,
      pageHeightPx: 1056,
      marginsPx: { top: 96, bottom: 96, left: 96, right: 96 },
      headerDistancePx: 48,
      footerDistancePx: 48,
    },
    pageNodeSegments: [{ nodeIndex: 0 }],
    model,
    editable: false,
    pageWidthPx: 816,
    pageContentWidthPx: 624,
    pageNumber: 1,
    totalPages: 2,
    headerSection: {
      partName: "header1.xml",
      referenceType: "default",
      nodes: [
        simpleFieldParagraph("REF chapterOne", "old reference"),
        simpleFieldParagraph("PAGEREF chapterOne", "99"),
      ],
    },
  });

  try {
    const header = walk(mounted.root).find(
      (node) =>
        node.props?.["data-docx-page-header"] === true ||
        node.props?.["data-docx-page-header"] === "true",
    );
    assert.ok(header, "header must render");
    const paragraphs = walk(header).filter(
      (node) =>
        node.props?.["data-docx-paragraph-host"] === true ||
        node.props?.["data-docx-paragraph-host"] === "true",
    );
    assert.deepEqual(paragraphs.map((node) => nodeText(node)), [
      "Chapter One",
      "1",
    ]);
  } finally {
    mounted.app.unmount();
  }
});

test("DOCX header/footer boxes sit at w:header/w:footer distance from the paper edge", async () => {
  const pageLayout = {
    pageWidthPx: 816,
    pageHeightPx: 1056,
    marginsPx: { top: 96, bottom: 96, left: 96, right: 96 },
    headerDistancePx: 48,
    footerDistancePx: 36,
  };
  const model = furnitureModel();
  const section = {
    partName: "header1.xml",
    referenceType: "default",
    nodes: [furnitureParagraph("Header")],
  };
  const footerSection = {
    partName: "footer1.xml",
    referenceType: "default",
    nodes: [furnitureParagraph("Footer")],
  };

  const headerMounted = await mount(DocxPageHeader, {
    pageIndex: 0,
    section,
    model,
    pageLayout,
    pageContentWidthPx: 624,
    theme: "light",
    pageNumber: 1,
    totalPages: 1,
  });
  const footerMounted = await mount(DocxPageFooter, {
    pageIndex: 0,
    section: footerSection,
    model,
    pageLayout,
    pageContentWidthPx: 624,
    theme: "light",
    pageNumber: 1,
    totalPages: 1,
  });

  try {
    const header = walk(headerMounted.root).find(
      (node) =>
        node.props?.["data-docx-page-header"] === true ||
        node.props?.["data-docx-page-header"] === "true",
    );
    const footer = walk(footerMounted.root).find(
      (node) =>
        node.props?.["data-docx-page-footer"] === true ||
        node.props?.["data-docx-page-footer"] === "true",
    );
    assert.ok(header, "header component must render its public box");
    assert.ok(footer, "footer component must render its public box");
    assert.equal(header.props.style.position, "absolute");
    assert.equal(header.props.style.top, "48px");
    assert.equal(header.props.style.left, "96px");
    assert.equal(header.props.style.right, "96px");
    assert.equal(header.props.style.borderBottom, undefined);
    assert.equal(header.props.style.color, undefined);
    assert.equal(footer.props.style.position, "absolute");
    assert.equal(footer.props.style.bottom, "36px");
    assert.equal(footer.props.style.borderTop, undefined);
    assert.equal(footer.props.style.color, undefined);
  } finally {
    headerMounted.app.unmount();
    footerMounted.app.unmount();
  }
});

test("DOCX tall header reserve shrinks the body area instead of growing the page", async () => {
  const pageLayout = {
    pageWidthPx: 816,
    pageHeightPx: 1056,
    marginsPx: { top: 96, bottom: 96, left: 96, right: 96 },
    headerDistancePx: 48,
    footerDistancePx: 48,
  };
  const headerSection = {
    partName: "header1.xml",
    referenceType: "default",
    nodes: Array.from({ length: 4 }, (_, index) =>
      furnitureParagraph(`Header line ${index}`),
    ),
  };
  const mounted = await mount(DocxPageSurface, {
    pageIndex: 0,
    pageLayout,
    pageNodeSegments: [],
    model: furnitureModel(),
    editable: false,
    pageWidthPx: 816,
    pageContentWidthPx: 624,
    pageNumber: 1,
    totalPages: 1,
    headerSection,
  });

  try {
    const surface = walk(mounted.root).find(
      (node) =>
        node.props?.["data-docx-page-surface"] === true ||
        node.props?.["data-docx-page-surface"] === "true",
    );
    const body = walk(mounted.root).find(
      (node) =>
        node.props?.["data-docx-page-body"] === true ||
        node.props?.["data-docx-page-body"] === "true",
    );
    assert.ok(surface, "page surface must render");
    assert.ok(body, "page body must render");
    assert.equal(surface.props.style.height, "1056px");
    assert.ok(
      Number.parseInt(body.props.style.paddingTop, 10) > 0,
      "the body must reserve the header overflow instead of growing the paper",
    );
  } finally {
    mounted.app.unmount();
  }
});

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

import { importFromDemo, mount, walk } from "./vue-test-renderer.mjs";

const { DocxParagraphHost } = await importFromDemo("@arcships/vue-docx");
const { paragraphBaseFontSizePx, resolveMeasureFont, estimateParagraphLineHeightPx } =
  await importFromDemo("@arcships/docx-core");

function textRun(text, style) {
  return { type: "text", text, style };
}

function paragraph(style, children = [textRun("Body text")]) {
  return { type: "paragraph", style, children };
}

async function withParagraph(documentParagraph, assertions) {
  const mounted = await mount(DocxParagraphHost, {
    paragraph: documentParagraph,
    paragraphIndex: 0,
  });
  const host = walk(mounted.root).find(
    (node) => node.props?.["data-testid"] === "editor-paragraph",
  );
  assert.ok(host, "paragraph host should render");
  try {
    return await assertions(host.props.style, host, mounted);
  } finally {
    mounted.app.unmount();
  }
}

test("paragraph host renders spacing and first-line indentation", () =>
  withParagraph(
    paragraph({
      spacing: { beforeTwips: 240, afterTwips: 120 },
      indent: { firstLineTwips: 480 },
    }),
    (style) => {
      // 12pt before, 6pt after, 24pt first-line indent (15 twips per pixel).
      assert.equal(style.marginTop, "16px");
      assert.equal(style.marginBottom, "8px");
      assert.equal(style.textIndent, "32px");
      assert.equal(style.paddingLeft, undefined);
      assert.equal(style.paddingRight, undefined);
    },
  ));

test("paragraph host maps left and hanging indents to padding", () =>
  withParagraph(
    paragraph({
      indent: { leftTwips: 720, rightTwips: 360, hangingTwips: 360 },
    }),
    (style) => {
      assert.equal(style.paddingLeft, "48px");
      assert.equal(style.paddingRight, "24px");
      assert.equal(style.textIndent, "-24px");
    },
  ));

test("explicit first-line indent wins over a stale hanging indent", () =>
  withParagraph(
    paragraph({ indent: { firstLineTwips: 240, hangingTwips: 360 } }),
    (style) => {
      assert.equal(style.textIndent, "16px");
    },
  ));

test("paragraph host applies exact and atLeast line spacing", async () => {
  await withParagraph(
    paragraph({ spacing: { lineTwips: 360, lineRule: "exact" } }),
    (style) => assert.equal(style.lineHeight, "24px"),
  );
  await withParagraph(
    paragraph({ spacing: { lineTwips: 360, lineRule: "atLeast" } }),
    (style) => assert.equal(style.lineHeight, "24px"),
  );
});

test("paragraph host applies auto line spacing as a true multiple", async () => {
  // Word's auto rule multiplies the font's own line box, so single spacing
  // (`w:line="240"`) is not CSS `line-height: 1` (the em square, which renders
  // ~0.22 em tighter than one Word line). The host emits the Word-calibrated
  // estimate (font em × advance table) in px; multiples scale that line — never
  // the raw twip ratio.
  const auto = (lineTwips) =>
    lineTwips === undefined
      ? paragraph(undefined)
      : paragraph({ spacing: { lineTwips, lineRule: "auto" } });
  const expectedPx = (p) =>
    `${Number(Math.max(1, estimateParagraphLineHeightPx(p)).toFixed(2))}px`;
  await withParagraph(auto(240), (style) =>
    assert.equal(style.lineHeight, expectedPx(auto(240))),
  );
  await withParagraph(auto(360), (style) =>
    assert.equal(style.lineHeight, expectedPx(auto(360))),
  );
  await withParagraph(auto(480), (style) =>
    assert.equal(style.lineHeight, expectedPx(auto(480))),
  );
  await withParagraph(auto(undefined), (style) =>
    assert.equal(style.lineHeight, expectedPx(auto(undefined))),
  );
  const single = parseFloat(expectedPx(auto(240)));
  const oneHalf = parseFloat(expectedPx(auto(360)));
  const double = parseFloat(expectedPx(auto(480)));
  assert.ok(single > 12, `240 twips maps to the font line, got ${single}px`);
  assert.ok(oneHalf > single && double > oneHalf, "multiples scale the font line");
});

test("paragraph host renders borders, border space and shading", () =>
  withParagraph(
    paragraph({
      backgroundColor: "#fff2cc",
      indent: { leftTwips: 720 },
      borders: {
        top: { type: "single", sizeEighthPt: 8, color: "#ff0000", spacePt: 1 },
        bottom: { type: "double", sizeEighthPt: 12, color: "#00ff00" },
        left: { type: "single", sizeEighthPt: 6, color: "#0000ff", spacePt: 2 },
      },
    }),
    (style) => {
      assert.equal(style.borderTop, "1.33px solid #ff0000");
      assert.equal(style.borderBottom, "2px double #00ff00");
      assert.equal(style.borderLeft, "1px solid #0000ff");
      assert.equal(style.backgroundColor, "#fff2cc");
      // Border stroke + space stay outside the text box.
      assert.equal(style.paddingLeft, "50.67px");
      assert.equal(style.paddingTop, "1.33px");
      assert.equal(style.paddingBottom, undefined);
    },
  ));

test("a paragraph bar renders as the left rule for quotes", () =>
  withParagraph(
    paragraph({
      borders: { bar: { type: "single", sizeEighthPt: 12, color: "#4472c4" } },
    }),
    (style) => {
      assert.equal(style.borderLeft, "2px solid #4472c4");
      assert.equal(style.borderTop, undefined);
      assert.equal(style.paddingLeft, undefined);
    },
  ));

test("explicit run fonts drive the paragraph base font", () =>
  withParagraph(
    paragraph(undefined, [
      textRun("Times", { fontFamily: "Times New Roman", fontSizePt: 12 }),
    ]),
    (style) => {
      assert.equal(style.fontFamily, '"Times New Roman", serif');
      assert.equal(style.fontSize, "16px");
    },
  ));

test("heading fallback size comes from the shared measurement base", () => {
  const model = paragraph({ headingLevel: 1 }, [textRun("Heading")]);
  return withParagraph(model, (style) => {
    assert.equal(style.fontSize, `${paragraphBaseFontSizePx(model)}px`);
    // The fallback is the default body size plus five heading steps (15 pt).
    assert.equal(style.fontSize, "20px");
    assert.equal(style.fontWeight, 700);
  });
});

test("paragraph alignment is preserved", () =>
  withParagraph(paragraph({ align: "center" }), (style) => {
    assert.equal(style.textAlign, "center");
  }));

test("paragraph host default font matches the measurement font", () => {
  const model = paragraph(undefined, [textRun("No explicit font")]);
  return withParagraph(model, (style) => {
    const baseFontPx = paragraphBaseFontSizePx(model);
    assert.equal(style.fontSize, `${baseFontPx}px`);
    assert.ok(
      resolveMeasureFont(undefined, baseFontPx).endsWith(style.fontFamily),
      "measured font should use the same family as the paragraph host",
    );
  });
});

test("the paragraph host CSS keeps layout defaults but no typography", () => {
  const sfc = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  const styleBlock = sfc.match(/<style scoped>([\s\S]*?)<\/style>/)?.[1];
  assert.ok(styleBlock, "paragraph host should have a scoped style block");
  const hostRule = styleBlock.match(/\.docx-paragraph-host\s*\{([^}]*)\}/)?.[1];
  assert.ok(hostRule, "paragraph host base rule should exist");
  assert.match(hostRule, /min-height:\s*1em/);
  assert.match(hostRule, /white-space:\s*pre-wrap/);
  assert.doesNotMatch(hostRule, /(^|\s)line-height\s*:/);
  assert.doesNotMatch(hostRule, /(^|\s)font-family\s*:/);
  assert.doesNotMatch(hostRule, /(^|\s)font-size\s*:/);
});

// ── Automatic (HTML) spacing and the document tab grid (issue #129) ──

test("paragraph host adds Word's automatic spacing to explicit margins", async () => {
  // 14 pt at 96 dpi: 280 twips / 15 twips-per-pixel.
  const autoSpacingPx = 280 / 15;
  const mounted = await mount(DocxParagraphHost, {
    paragraph: paragraph({ spacing: { beforeTwips: 240, afterTwips: 120 } }),
    paragraphIndex: 0,
    autoSpacingBeforePx: autoSpacingPx,
    autoSpacingAfterPx: autoSpacingPx,
  });
  const host = walk(mounted.root).find(
    (node) => node.props?.["data-testid"] === "editor-paragraph",
  );
  try {
    assert.ok(host, "paragraph host should render");
    // 16 px + 18.67 px before, 8 px + 18.67 px after.
    assert.equal(host.props.style.marginTop, "34.67px");
    assert.equal(host.props.style.marginBottom, "26.67px");
  } finally {
    mounted.app.unmount();
  }
});

test("rendered tabs advance on the document default tab stop", async () => {
  const withTab = paragraph({}, [
    textRun("AA"),
    textRun("\t"),
    textRun("ZZ"),
  ]);

  const tabWidthPxFor = async (defaultTabStopPx) => {
    const mounted = await mount(DocxParagraphHost, {
      paragraph: withTab,
      paragraphIndex: 0,
      defaultTabStopPx,
    });
    try {
      const host = walk(mounted.root).find(
        (node) => node.props?.["data-testid"] === "editor-paragraph",
      );
      assert.ok(host, "paragraph host should render");
      // The run renderer emits its vnodes as static HTML.
      const spacerWidths = [
        ...String(host.props.innerHTML).matchAll(
          /display:inline-block;[^"]*?width:(\d+(?:\.\d+)?)px/g,
        ),
      ].map((match) => Number(match[1]));
      assert.equal(spacerWidths.length, 1, "one tab spacer");
      return spacerWidths[0];
    } finally {
      mounted.app.unmount();
    }
  };

  const narrow = await tabWidthPxFor(28);
  const wide = await tabWidthPxFor(48);
  // 420 twips vs 720 twips: the gap to the same first stop differs by 20 px.
  assert.equal(wide - narrow, 48 - 28);
  assert.ok(narrow > 0 && wide > 0);
});

// Issue #233: golden text-layout case for `demo.docx`.
//
// The L3 audit compared the demo document against the pinned upstream viewer
// and found three text-layout differences: the H1 (the document's `Title`
// paragraph) rendered `line-height: 1` instead of one Word line, the generated
// list marker was missing, and the gap between two list items was not collapsed
// by `w:contextualSpacing`. The assertions below pin the paragraph host values
// for the fixture those findings were measured on.
test("demo.docx paragraph hosts match the reference text layout", async () => {
  const core = await importFromDemo("@arcships/docx-core");
  const bytes = readFileSync(
    new URL("../../apps/demo/public/samples/demo.docx", import.meta.url),
  );
  const buffer = bytes.buffer.slice(
    bytes.byteOffset,
    bytes.byteOffset + bytes.byteLength,
  );
  const { model } = await core.importDocxBuffer(buffer, { useWorker: false });
  const labels = core.buildParagraphNumberingLabels(model);

  async function styleOf(nodeIndex, extraProps = {}) {
    const node = model.nodes[nodeIndex];
    assert.equal(node.type, "paragraph");
    const mounted = await mount(DocxParagraphHost, {
      paragraph: node,
      paragraphIndex: nodeIndex,
      numberingDefinitions: model.metadata.numberingDefinitions,
      numberingLabel: labels.get(`p:${nodeIndex}`),
      ...extraProps,
    });
    const host = walk(mounted.root).find(
      (candidate) => candidate.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host, "paragraph host should render");
    try {
      return { style: host.props.style, html: String(host.props.innerHTML ?? "") };
    } finally {
      mounted.app.unmount();
    }
  }

  // Title: 26 pt Calibri. Word's `w:line="240" lineRule="auto"` is one natural
  // Calibri line (2500/2048 em = 1.221), never the raw ratio of 1.
  // Word's `w:line=... auto` multiples scale the font's own line; the host
  // emits the Word-calibrated estimate in px (GDI em table), never a ratio.
  const pxLine = (nodeIndex) =>
    `${Number(Math.max(1, estimateParagraphLineHeightPx(model.nodes[nodeIndex])).toFixed(2))}px`;
  const title = await styleOf(0);
  assert.equal(title.style.lineHeight, pxLine(0));
  assert.ok(parseFloat(title.style.lineHeight) > 41, "26pt Calibri natural line");
  assert.equal(title.style.marginBottom, "20px");
  assert.match(String(title.style.borderBottom), /solid/);

  // Normal body text keeps the document's 1.15 auto multiple.
  const body = await styleOf(1);
  // 10.5 pt Microsoft YaHei at `w:line="276" auto`: the natural line (1.15 em
  // in the headless metric fallback) x 1.15, matching the reference composer.
  assert.equal(body.style.lineHeight, pxLine(1));
  assert.ok(Math.abs(parseFloat(body.style.lineHeight) - 27.6) < 0.5, "YaHei 1.15 line");
  assert.equal(body.style.marginBottom, "13px");

  // Heading 1: 32 px (480 twips) before, no space after (explicit zero).
  const heading = await styleOf(2);
  // 14 pt Calibri: the 2500/2048 natural line x 1.15 = 1.404 (reference 26.2164 px).
  assert.equal(heading.style.lineHeight, pxLine(2));
  assert.ok(Math.abs(parseFloat(heading.style.lineHeight) - 26.24) < 0.8, "Calibri 1.15 line");
  assert.equal(heading.style.marginTop, "32px");
  assert.equal(heading.style.marginBottom, "0px");

  // List Number: the generated marker is rendered before the paragraph text,
  // and the hanging indent keeps the text at the 24 px list indent.
  const listItem = await styleOf(4);
  assert.equal(listItem.style.paddingLeft, "24px");
  assert.equal(listItem.style.textIndent, "-24px");
  assert.match(listItem.html, /data-docx-numbering-label="true"/);
  assert.match(listItem.html, />1\.</);

  // `w:contextualSpacing`: the gap between two neighbours of the same list is
  // dropped (the paginator already budgets the collapsed gap).
  const collapsed = await styleOf(4, { suppressSpacingAfter: true });
  assert.equal(collapsed.style.marginBottom, undefined);
  const betweenGroups = await styleOf(6);
  assert.equal(betweenGroups.style.marginBottom, "13px");
});

test("bordered runs stay inline, merge across adjacent runs/scripts, and merge consecutive paragraph borders", async () => {
  const runBorder = { type: "single", sizeEighthPt: 2, color: "#e2e8f0", spacePt: 0 };
  const pBorder = { type: "single", sizeEighthPt: 2, color: "#e2e8f0", spacePt: 0 };
  const paragraph = {
    type: "paragraph",
    style: {
      indent: { leftTwips: 720, hangingTwips: 360 },
      borders: {
        top: pBorder,
        right: pBorder,
        bottom: pBorder,
        left: pBorder,
        between: { type: "dashed", sizeEighthPt: 4, color: "#cbd5e1", spacePt: 1 },
      },
    },
    children: [
      {
        type: "text",
        text: "姓名",
        style: { bold: true, fontFamily: "Arial", fontFamilyEastAsia: "SimSun", runBorder },
      },
      {
        type: "text",
        text: "：Agentic AI 后训练",
        style: { fontFamily: "Arial", fontFamilyEastAsia: "SimSun", runBorder },
      },
      {
        type: "text",
        text: "\t",
        style: { fontFamily: "Arial" },
      },
      {
        type: "text",
        text: "中文 Link",
        link: "https://example.com",
        style: { fontFamily: "Arial", fontFamilyEastAsia: "SimSun", runBorder },
      },
    ],
  };

  const mounted = await mount(DocxParagraphHost, {
    paragraph,
    paragraphIndex: 0,
    numberingLabel: { text: "•", alignment: "left", style: { bold: true } },
    mergeBorderTop: true,
    mergeBorderBottom: true,
  });
  try {
    const host = walk(mounted.root).find(
      (candidate) => candidate.props?.["data-testid"] === "editor-paragraph",
    );
    assert.ok(host, "paragraph host should render");
    // Top border is suppressed when merged with the preceding paragraph; bottom
    // falls back to `between` when merged with the following paragraph.
    assert.equal(host.props.style.borderTop, undefined);
    assert.match(String(host.props.style.borderBottom), /dashed/);

    const html = String(host.props.innerHTML ?? "");
    // Bordered text spans stay inline (never `display:inline-block`), while the
    // tab spacer resets `text-indent:0` so it never inherits `-24px`.
    assert.doesNotMatch(html, /display:inline-block;[^"]*border-style:solid/);
    assert.match(html, /border-right-style:none/);
    assert.match(html, /border-left-style:none/);
    assert.match(html, /display:inline-block;[^"]*text-indent:0/);
    // Hyperlink script spans inside `<a ...>` do not duplicate the link border.
    const linkInnerMatch = html.match(/<a\b[^>]*>([\s\S]*?)<\/a>/);
    assert.ok(linkInnerMatch, "hyperlink should render");
    assert.doesNotMatch(linkInnerMatch[1], /border-style:/);
  } finally {
    mounted.app.unmount();
  }
});

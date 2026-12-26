import assert from "node:assert/strict";
import test from "node:test";

import {
  gdiAdvanceWidthPx,
  gdiFontVerticalMetricsPx,
  gdiHasFontMetrics,
  fontTableEntries,
  fontTableSubstitutions,
  parseParagraphAutoSpaceFlags,
  needsAutoSpaceBetween,
  totalAutoSpaceGapPx,
  isKinsokuLineStartForbidden,
  isKinsokuLineEndForbidden,
  canBreakBetweenChars,
  resolveTabStopAtX,
  splitParagraphTextAtHardBreaks,
  fontVerticalMetrics,
  paragraphStartsWithExplicitPageBreak,
  collectDocxHardPageBreakStartNodeIndexes,
  collectTableExplicitPageBreakInfo,
  buildDocumentPageNodeSegments,
  syntheticTextBoxParagraphsFromRunXml,
  resolveTableRenderMetricsPx,
  estimateTableRowHeightsPx,
  paragraphLineCountWithinWidth,
} from "../../packages/docx-core/dist/index.js";
import {
  wrapHtmlInDeterministicLineBoxes,
  renderDeterministicLineBoxesFromLines,
  sliceInlineHtmlByTextRanges,
  htmlHasAutonomousLayout,
  computeFallbackScaleXClamp,
} from "../../packages/vue-docx/src/render/paragraph-lines.ts";

test("expanded GDI font metrics cover Office Latin & East Asian families and weights", () => {
  const families = [
    "Calibri",
    "Cambria",
    "Times New Roman",
    "Arial",
    "Segoe UI",
    "Tahoma",
    "Verdana",
    "Georgia",
    "Courier New",
    "Consolas",
    "Microsoft YaHei",
    "SimSun",
    "NSimSun",
    "SimHei",
    "KaiTi",
    "FangSong",
    "DengXian",
    "Microsoft JhengHei",
    "PMingLiU",
    "MingLiU",
    "DFKai-SB",
  ];

  for (const family of families) {
    assert.equal(gdiHasFontMetrics(family), true, `missing GDI metrics for ${family}`);
    const wReg = gdiAdvanceWidthPx(family, 12, "Hello World", false, false);
    const wBold = gdiAdvanceWidthPx(family, 12, "Hello World", true, false);
    const wItalic = gdiAdvanceWidthPx(family, 12, "Hello World", false, true);
    assert.ok(wReg > 0, `regular width missing for ${family}`);
    assert.ok(wBold > 0, `bold width missing for ${family}`);
    assert.ok(wItalic > 0, `italic width missing for ${family}`);

    const vm = gdiFontVerticalMetricsPx(family, 12);
    assert.ok(vm && vm.lineHeightPx > 10, `vertical metrics missing for ${family}`);
    assert.ok(vm.ascentPx > 0 && vm.descentPx >= 0);
  }

  // Uniform CJK ideograph advances work without storing 20k per-codepoint entries.
  const cjkYaHei = gdiAdvanceWidthPx("Microsoft YaHei", 12, "中文排版测试");
  const cjkSimSun = gdiAdvanceWidthPx("SimSun", 12, "中文排版测试");
  assert.ok(Math.abs(cjkYaHei - 96) < 0.01, `expected 6em=96px for YaHei 12pt, got ${cjkYaHei}`);
  assert.ok(Math.abs(cjkSimSun - 96) < 0.01, `expected 6em=96px for SimSun 12pt, got ${cjkSimSun}`);

  // Headless vertical metrics use OS/2 table values instead of flat fallback.
  const tnrMetrics = fontVerticalMetrics('normal 400 16px "Times New Roman"');
  assert.ok(tnrMetrics.ascentPx > 12 && tnrMetrics.descentPx > 2);
});

test("fontTable parser reads w:altName substitutions and skips self-closing entries", () => {
  const xml = `
    <w:fonts>
      <w:font w:name="Arial"/>
      <w:font w:name="MissingCorpSans">
        <w:altName w:val="Calibri"/>
        <w:embedRegular r:id="rId1"/>
      </w:font>
    </w:fonts>
  `;
  const entries = fontTableEntries(xml);
  assert.equal(entries.length, 1);
  assert.equal(entries[0].family, "MissingCorpSans");
  assert.equal(entries[0].altName, "Calibri");
  assert.equal(entries[0].hasEmbeddedFace, true);

  const subs = fontTableSubstitutions(xml);
  assert.equal(subs.get("missingcorpsans"), "Calibri");
});

test("autoSpaceDE / autoSpaceDN flags and spacing follow OOXML defaults", () => {
  const defaultFlags = parseParagraphAutoSpaceFlags(undefined);
  assert.deepEqual(defaultFlags, { autoSpaceDE: true, autoSpaceDN: true });

  const disabledXml = `<w:p><w:pPr><w:autoSpaceDE w:val="0"/><w:autoSpaceDN w:val="false"/></w:pPr></w:p>`;
  assert.deepEqual(parseParagraphAutoSpaceFlags(disabledXml), {
    autoSpaceDE: false,
    autoSpaceDN: false,
  });

  assert.equal(needsAutoSpaceBetween("中", "A", defaultFlags), true);
  assert.equal(needsAutoSpaceBetween("A", "中", defaultFlags), true);
  assert.equal(needsAutoSpaceBetween("中", "5", defaultFlags), true);
  assert.equal(needsAutoSpaceBetween("中", "文", defaultFlags), false);
  assert.equal(needsAutoSpaceBetween("中", "A", { autoSpaceDE: false, autoSpaceDN: true }), false);
  assert.equal(needsAutoSpaceBetween("中", "5", { autoSpaceDE: false, autoSpaceDN: true }), true);

  // "测试ABC年2026" has 3 CJK<->Latin/digit transitions (试-A, C-年, 年-2).
  const gap = totalAutoSpaceGapPx("测试ABC年2026", 16, defaultFlags);
  assert.equal(gap, 12); // 3 * (16 * 0.25)
});

test("CJK Kinsoku punctuation rules prevent orphaned closing or trailing opening marks", () => {
  assert.equal(isKinsokuLineStartForbidden("。"), true);
  assert.equal(isKinsokuLineStartForbidden("」"), true);
  assert.equal(isKinsokuLineEndForbidden("（"), true);
  assert.equal(isKinsokuLineEndForbidden("「"), true);
  assert.equal(canBreakBetweenChars("文", "。"), false);
  assert.equal(canBreakBetweenChars("（", "文"), false);
  assert.equal(canBreakBetweenChars("中", "文"), true);
});

test("exact X-dependent tab-stop resolution supports left/center/right/decimal/bar/clear", () => {
  const stops = [
    { positionPx: 100, alignment: "left", leader: "none" },
    { positionPx: 200, alignment: "center", leader: "none" },
    { positionPx: 300, alignment: "decimal", leader: "none" },
    { positionPx: 400, alignment: "bar", leader: "none" },
    { positionPx: 500, alignment: "right", leader: "dot" },
    { positionPx: 48, alignment: "clear", leader: "none" },
  ];

  // Clear stop at 48 skips straight to next active stop (100).
  const leftRes = resolveTabStopAtX({ currentXPx: 10, stops, defaultTabStopPx: 48 });
  assert.equal(leftRes.targetXPx, 100);
  assert.equal(leftRes.alignment, "left");

  // Center stop at 200 with 40px following text aligns start to 180.
  const centerRes = resolveTabStopAtX({
    currentXPx: 100,
    stops,
    defaultTabStopPx: 48,
    followingTextWidthPx: 40,
  });
  assert.equal(centerRes.targetXPx, 180);
  assert.equal(centerRes.alignment, "center");

  // Decimal stop at 300 with 25px integer prefix aligns start to 275.
  const decRes = resolveTabStopAtX({
    currentXPx: 200,
    stops,
    defaultTabStopPx: 48,
    followingTextWidthPx: 50,
    decimalPrefixWidthPx: 25,
  });
  assert.equal(decRes.targetXPx, 275);
  assert.equal(decRes.alignment, "decimal");

  // Bar stop at 400 is ignored; right stop at 500 with dot leader aligns end to 500.
  const rightRes = resolveTabStopAtX({
    currentXPx: 310,
    stops,
    defaultTabStopPx: 48,
    followingTextWidthPx: 60,
  });
  assert.equal(rightRes.targetXPx, 440);
  assert.equal(rightRes.alignment, "right");
  assert.equal(rightRes.leader, "dot");

  // Default grid stepping after explicit stops.
  const defaultRes = resolveTabStopAtX({
    currentXPx: 510,
    stops: [],
    defaultTabStopPx: 48,
  });
  assert.equal(defaultRes.targetXPx, 528);
  assert.equal(defaultRes.isExplicit, false);
});

test("leading and mid-paragraph explicit page breaks split deterministically", () => {
  const leadingBreakPara = {
    type: "paragraph",
    sourceXml: `<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>Article 1</w:t></w:r></w:p>`,
    children: [{ type: "text", text: "\nArticle 1" }],
  };
  assert.equal(paragraphStartsWithExplicitPageBreak(leadingBreakPara), true);

  const model = {
    nodes: [
      {
        type: "paragraph",
        sourceXml: `<w:p><w:r><w:t>Intro</w:t></w:r></w:p>`,
        children: [{ type: "text", text: "Intro" }],
      },
      leadingBreakPara,
    ],
    metadata: { headerSections: [], footerSections: [] },
  };
  const breaks = collectDocxHardPageBreakStartNodeIndexes(model);
  assert.equal(breaks.has(1), true);

  const parts = splitParagraphTextAtHardBreaks("A\nB\fC\vD");
  assert.deepEqual(parts, [
    { text: "A", precededBy: undefined },
    { text: "B", precededBy: "line" },
    { text: "C", precededBy: "page" },
    { text: "D", precededBy: "column" },
  ]);
});

test("oversized repeated table header cannot starve body rows into page explosions", () => {
  const rows = [
    {
      style: { isHeader: true, cantSplit: true },
      cells: [{ nodes: [{ type: "paragraph", children: [{ type: "text", text: "Header" }] }] }],
    },
    ...Array.from({ length: 10 }, (_, idx) => ({
      style: {},
      cells: [{ nodes: [{ type: "paragraph", children: [{ type: "text", text: `Row ${idx}` }] }] }],
    })),
  ];
  const model = {
    nodes: [{ type: "table", rows, style: {} }],
    metadata: { headerSections: [], footerSections: [] },
  };
  const callbacks = {
    estimateDocNodeHeightPx: () => 2000,
    paragraphHasVisibleText: () => true,
    estimateParagraphHeightPx: () => 20,
    estimateParagraphLineHeightPx: () => 20,
    // Header row claims 950px on a 500px page; cap keeps body moving forward.
    estimateTableRowHeightsPx: () => [950, ...Array(10).fill(100)],
    paragraphLineCountWithinWidth: () => 1,
    paragraphWidowControlEnabled: () => false,
    paragraphCanSplitAcrossPages: () => true,
    paragraphIsStructuralSectionBreakSpacer: () => false,
  };
  const pages = buildDocumentPageNodeSegments(model, 500, 400, callbacks);
  // Without header reserve capping this would explode far past 12 pages.
  assert.ok(pages.length <= 10, `expected bounded pagination, got ${pages.length} pages`);
  assert.ok(pages.length >= 2);
});

test("VML v:textbox and wps:txbx fallback extract visible text", () => {
  const vmlXml = `<w:r><w:pict><v:shape><v:textbox><w:p><w:r><w:t>VML fallback note</w:t></w:r></w:p></v:textbox></v:shape></w:pict></w:r>`;
  const vmlParas = syntheticTextBoxParagraphsFromRunXml(vmlXml);
  assert.equal(vmlParas.length, 1);
  assert.equal(vmlParas[0].segments.map((s) => s.text).join(""), "VML fallback note");

  const wpsXml = `<w:r><wps:txbx><w:p><w:r><w:t>WPS box text</w:t></w:r></w:p></wps:txbx></w:r>`;
  const wpsParas = syntheticTextBoxParagraphsFromRunXml(wpsXml);
  assert.equal(wpsParas.length, 1);
  assert.equal(wpsParas[0].segments.map((s) => s.text).join(""), "WPS box text");
});

test("deterministic docx-line wrapper preserves spans, avoids ZWSP inflation, and clamps fallback overflow", () => {
  const simple = wrapHtmlInDeterministicLineBoxes(
    `<span data-docx-text-start="0" data-docx-text-end="5">Hello</span>`,
    { lineHeightPx: 20 }
  );
  assert.match(simple, /class="docx-line"/);
  assert.match(simple, /data-docx-text-start="0"/);
  assert.match(simple, /min-height:20px/);

  // Top-level <br> splits cleanly without injecting zero-width spaces.
  const split = wrapHtmlInDeterministicLineBoxes(`<span>A</span><br/><span>B</span><br/>`, {
    lineHeightPx: 18,
  });
  assert.equal((split.match(/class="docx-line"/g) ?? []).length, 3);
  assert.equal(split.includes("&#8203;"), false);

  // <br> inside an open <span> is NOT sliced across divs.
  const nested = wrapHtmlInDeterministicLineBoxes(`<span>A<br/>B</span>`, {
    lineHeightPx: 18,
  });
  assert.equal((nested.match(/class="docx-line"/g) ?? []).length, 1);

  // Autonomous layout HTML (flex TOC, SVG, float) stays untouched.
  const toc = `<div style="display:flex"><span>Ch 1</span></div>`;
  assert.equal(htmlHasAutonomousLayout(toc), true);
  assert.equal(wrapHtmlInDeterministicLineBoxes(toc, { lineHeightPx: 18 }), toc);

  // Micro scaleX clamp stays bounded.
  assert.equal(computeFallbackScaleXClamp(100, 120), 1);
  assert.ok(Math.abs(computeFallbackScaleXClamp(105, 100) - 100 / 105) < 1e-4);
  assert.equal(computeFallbackScaleXClamp(200, 100, 0.94), 0.94);
});

test("partial row tcW preserves tblGrid width instead of crushing unsized columns to 1 twip", () => {
  // Regression for 0681-docx nested tables: 15-twip spacer cell beside unsized
  // body cell with tblGrid=[8895] previously collapsed to tableWidthPx=1.
  const nested = {
    type: "table",
    style: { columnWidthsTwips: [8895] },
    rows: [
      {
        style: {},
        cells: [
          { style: { widthTwips: 15 }, nodes: [{ type: "paragraph", children: [] }] },
          {
            style: {},
            nodes: [
              {
                type: "paragraph",
                children: [{ type: "text", text: "Arts Council England acknowledges that ".repeat(20) }],
              },
            ],
          },
        ],
      },
    ],
  };
  const metrics = resolveTableRenderMetricsPx(nested, 620);
  assert.ok(metrics.tableWidthPx > 500, `expected tableWidthPx > 500, got ${metrics.tableWidthPx}`);
  assert.ok(metrics.columnWidthsPx[1] > 450, `expected body column > 450px, got ${metrics.columnWidthsPx[1]}`);
  const rowHeights = estimateTableRowHeightsPx(nested, 620);
  assert.ok(rowHeights[0] < 400, `expected compact row height < 400px, got ${rowHeights[0]}`);
});

test("cross-run right tab leaders stay on one line instead of wrapping trailing page numbers", () => {
  // Regression for 0309-docx TOC rows where the page number lives in its own run.
  const tocRow = {
    type: "paragraph",
    style: {
      indent: { leftTwips: 440 },
      tabStops: [
        { alignment: "left", leader: "none", positionTwips: 1100 },
        { alignment: "right", leader: "dot", positionTwips: 10457 },
      ],
    },
    children: [
      { type: "text", text: "1.2", style: { fontFamily: "Arial", fontSizePt: 11 } },
      { type: "text", text: "\t", style: { fontFamily: "Arial", fontSizePt: 11 } },
      { type: "text", text: "Eligibility", style: { fontFamily: "Arial", fontSizePt: 11 } },
      { type: "text", text: "\t", style: { fontFamily: "Arial", fontSizePt: 11 } },
      { type: "text", text: "9", style: { fontFamily: "Arial", fontSizePt: 11 } },
    ],
  };
  assert.equal(paragraphLineCountWithinWidth(tocRow, 698), 1);
});

test("renderDeterministicLineBoxesFromLines emits nowrap, word-spacing, and scaleX clamp", () => {
  const html = renderDeterministicLineBoxesFromLines([
    {
      html: `<span data-docx-text-start="0" data-docx-text-end="5">Hello</span>`,
      heightPx: 18,
      wordSpacingPx: 1.5,
      measuredWidthPx: 105,
      budgetWidthPx: 100,
    },
  ]);
  assert.match(html, /class="docx-line"/);
  assert.match(html, /height:18px/);
  assert.match(html, /white-space:nowrap/);
  assert.match(html, /word-spacing:1\.50px/);
  assert.match(html, /transform:scaleX\(0\.9524\)/);
  assert.match(html, /data-docx-text-start="0"/);
});

test("sliceInlineHtmlByTextRanges splits nested inline HTML and entities across lines safely", () => {
  const html = `<span data-docx-text-start="0" data-docx-text-end="13">Hello &amp; <strong>World</strong></span>`;
  // Decoded length of "Hello & World" is 13.
  const sliced = sliceInlineHtmlByTextRanges(html, [
    { startOffset: 0, endOffset: 8, heightPx: 18 },
    { startOffset: 8, endOffset: 13, heightPx: 19, ascentPx: 14 },
  ]);
  assert.ok(sliced, "expected sliced lines");
  assert.equal(sliced.length, 2);
  assert.equal(sliced[0].heightPx, 18);
  assert.equal(sliced[1].heightPx, 19);
  assert.match(sliced[0].html, /&amp;/);
  assert.match(sliced[0].html, /data-docx-text-start="0"/);
  assert.match(sliced[0].html, /data-docx-text-end="8"/);
  assert.match(sliced[0].html, /<\/span>$/);
  assert.match(sliced[1].html, /data-docx-text-start="8"/);
  assert.match(sliced[1].html, /data-docx-text-end="13"/);
  assert.match(sliced[1].html, /<strong>World<\/strong>/);
  assert.match(sliced[1].html, /^<span[^>]*>/);

  // 3-line split of a single span rewrites per-line offset bounds accurately.
  const threeLines = sliceInlineHtmlByTextRanges(
    `<span data-docx-text-start="0" data-docx-text-end="18">Hello world! 12345</span>`,
    [
      { startOffset: 0, endOffset: 6, heightPx: 18 },
      { startOffset: 6, endOffset: 12, heightPx: 18 },
      { startOffset: 12, endOffset: 18, heightPx: 18 },
    ],
  );
  assert.ok(threeLines && threeLines.length === 3);
  assert.match(threeLines[0].html, /data-docx-text-start="0"[^>]*data-docx-text-end="6"/);
  assert.match(threeLines[1].html, /data-docx-text-start="6"[^>]*data-docx-text-end="12"/);
  assert.match(threeLines[2].html, /data-docx-text-start="12"[^>]*data-docx-text-end="18"/);

  // Length mismatch (>2 chars) safely returns undefined to fall back.
  const mismatch = sliceInlineHtmlByTextRanges(`<span>Hi</span>`, [
    { startOffset: 0, endOffset: 12, heightPx: 18 },
  ]);
  assert.equal(mismatch, undefined);
});

test("leading page break inside row 0 of a substantive table does not split header row", () => {
  // Regression for 1238-docx (81->54): `<w:br w:type="page"/>` followed by text
  // in row 0 cell 0 previously set breakTarget=rowIndex+1, isolating header row 0.
  const table = {
    type: "table",
    style: {},
    rows: [
      {
        style: {},
        cells: [
          {
            nodes: [
              {
                type: "paragraph",
                sourceXml: `<w:p><w:r><w:br w:type="page"/></w:r><w:r><w:t>Service Area</w:t></w:r></w:p>`,
                children: [{ type: "text", text: "\nService Area" }],
              },
            ],
          },
        ],
      },
      {
        style: {},
        cells: [
          {
            nodes: [
              {
                type: "paragraph",
                sourceXml: `<w:p><w:r><w:t>Row 1</w:t></w:r></w:p>`,
                children: [{ type: "text", text: "Row 1" }],
              },
            ],
          },
        ],
      },
    ],
  };
  const info = collectTableExplicitPageBreakInfo(table);
  assert.deepEqual(info.startRowIndexes, []);
  assert.equal(info.breakAfterTable, false);
});

test("stale mid-paragraph lastRenderedPageBreak on a nearly empty page is ignored", () => {
  // Regression for nthu_article p5 / 1439-docx: an internal cached break hint
  // must not leave a single line orphaned on an otherwise empty page.
  const model = {
    nodes: [
      {
        type: "paragraph",
        sourceXml: `<w:p><w:r><w:t>Line0 Line1 </w:t></w:r><w:r><w:lastRenderedPageBreak/><w:t>Line2 Line3 Line4 Line5</w:t></w:r></w:p>`,
        children: [{ type: "text", text: "Line0 Line1 Line2 Line3 Line4 Line5" }],
      },
    ],
    metadata: { headerSections: [], footerSections: [] },
  };
  const callbacks = {
    estimateDocNodeHeightPx: () => 120,
    paragraphHasVisibleText: () => true,
    estimateParagraphHeightPx: () => 120,
    estimateParagraphLineHeightPx: () => 20,
    estimateTableRowHeightsPx: () => [],
    paragraphLineCountWithinWidth: () => 6,
    paragraphWidowControlEnabled: () => false,
    paragraphCanSplitAcrossPages: () => true,
    paragraphIsStructuralSectionBreakSpacer: () => false,
  };
  const pages = buildDocumentPageNodeSegments(model, 950, 400, callbacks, undefined, [], {
    allowParagraphLineSplitting: true,
    preferLastRenderedParagraphStartBreaks: true,
  });
  assert.equal(pages.length, 1);
});

test("style-suffixed font family names resolve to matching GDI bold/italic metrics", () => {
  assert.equal(gdiHasFontMetrics("Arial Bold"), true);
  assert.equal(gdiHasFontMetrics("Arial Unicode MS"), true);
  assert.equal(gdiHasFontMetrics("Times New Roman Bold"), true);
  assert.equal(gdiHasFontMetrics("Times New Roman Italic"), true);
  const wExplicitBold = gdiAdvanceWidthPx("Arial", 11, "Hello World", true, false);
  const wSuffixedBold = gdiAdvanceWidthPx("Arial Bold", 11, "Hello World", false, false);
  assert.ok(wExplicitBold && wSuffixedBold);
  assert.ok(Math.abs(wExplicitBold - wSuffixedBold) < 1e-6);
});

test("negative w:tblInd declared-width tables expand into left margin instead of shrinking columns", () => {
  const table = {
    type: "table",
    style: {
      widthTwips: 9527,
      indentTwips: -601,
      columnWidthsTwips: [563, 483, 1677, 2298, 1582, 939, 1985],
    },
    rows: [
      {
        style: {},
        cells: Array.from({ length: 7 }, () => ({
          nodes: [{ type: "paragraph", children: [] }],
        })),
      },
    ],
  };
  const metrics = resolveTableRenderMetricsPx(table, 554);
  assert.ok(metrics.tableWidthPx >= 590, `expected left-margin bleed width >= 590px, got ${metrics.tableWidthPx}`);
});

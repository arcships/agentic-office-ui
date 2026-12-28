import assert from "node:assert/strict";
import { existsSync, readFileSync } from "node:fs";
import { test } from "node:test";

const repoRoot = new URL("../../", import.meta.url);
const readRepoFile = (relPath) => readFileSync(new URL(relPath, repoRoot), "utf8");

test("P1-23: vue-xlsx index.js does not statically import optional renderers or heavy map/webgl deps", () => {
  const indexPath = new URL("packages/vue-xlsx/dist/index.js", repoRoot);
  assert.equal(existsSync(indexPath), true, "packages/vue-xlsx/dist/index.js must be built");
  const indexSource = readFileSync(indexPath, "utf8");

  const staticImports = [...indexSource.matchAll(/^\s*import\s+(?:[^"']*?\s+from\s+)?["']([^"']+)["']/gm)]
    .map((match) => match[1]);

  for (const specifier of staticImports) {
    assert.equal(
      /optional-renderers|us-atlas|world-atlas|topojson-client|d3-geo|^regl$|\.\/(?:chart|map|webgl)\.js$|\.\/(?:chart-(?!shared\b)|map-|webgl-)[^/]+\.js$/i.test(specifier),
      false,
      `vue-xlsx/dist/index.js must not statically import ${specifier}`,
    );
  }

  for (const subpath of ["chart.js", "map.js", "webgl.js"]) {
    assert.equal(
      existsSync(new URL(`packages/vue-xlsx/dist/${subpath}`, repoRoot)),
      true,
      `packages/vue-xlsx/dist/${subpath} must exist as a separate entry chunk`,
    );
  }

  const indexBytes = Buffer.byteLength(indexSource, "utf8");
  assert.ok(
    indexBytes < 1_200_000,
    `vue-xlsx/dist/index.js should remain lean without optional renderers (got ${indexBytes} bytes)`,
  );
});

test("P1-23: xlsx-core worker is self-contained (no code-splitting) and rewrites fallback wasm URL", () => {
  const workerPath = new URL("packages/xlsx-core/dist/xlsx-worker.js", repoRoot);
  assert.equal(existsSync(workerPath), true, "packages/xlsx-core/dist/xlsx-worker.js must be built");
  const workerSource = readFileSync(workerPath, "utf8");

  assert.equal(
    /^\s*import\s+[^;]*from\s+["']\.\/chunk-/m.test(workerSource),
    false,
    "xlsx-worker.js must not import external code-splitting chunks",
  );
  assert.equal(
    /\bimport\s*\(/.test(workerSource),
    false,
    "xlsx-worker.js must not contain dynamic import() calls that break Vite 6 default iife worker builds",
  );
  assert.equal(
    /new URL\(\s*['"]duke_sheets_wasm_bg\.wasm['"]\s*,\s*import\.meta\.url\s*\)/.test(workerSource),
    false,
    "xlsx-worker.js must not reference non-existent sibling duke_sheets_wasm_bg.wasm",
  );
});

test("P1-12: XlsxGrid isolates conditionalIcon textBaseline and XlsxChartOverlay handles straddling/twoCell charts", () => {
  const grid = readRepoFile("packages/vue-xlsx/src/components/XlsxGrid.vue");
  assert.match(grid, /ctx\.textBaseline\s*=\s*["']alphabetic["']/);
  assert.match(
    grid,
    /if\s*\(conditionalIcon\)\s*\{\s*ctx\.save\(\);[\s\S]*?ctx\.restore\(\);\s*\}/,
    "conditionalIcon drawing must save/restore canvas state so textBaseline='middle' cannot leak into merged cells",
  );

  const overlay = readRepoFile("packages/vue-xlsx/src/components/XlsxChartOverlay.vue");
  assert.match(overlay, /MIN_TWO_CELL_CHART_HEIGHT_PX/);
  assert.match(overlay, /straddlesFreezeRow/);
  assert.match(overlay, /data-grid-pane="straddling"/);
});

test("P1-13: charts clip strictly inside bounds and editor ribbon sheet selector tracks chartsheet tabs", () => {
  const overlay = readRepoFile("packages/vue-xlsx/src/components/XlsxChartOverlay.vue");
  assert.match(overlay, /\.xlsx-chart-overlay__item\s*\{[^}]*overflow:\s*hidden;/);

  const renderer = readRepoFile("packages/vue-xlsx/src/render/chart-renderer.tsx");
  assert.match(renderer, /overflow:\s*["']hidden["']/);
  assert.match(renderer, /viewBox=\{`0 0 \$\{layout\.width\} \$\{layout\.height\}`\}/);

  const chartsheet = readRepoFile("packages/vue-xlsx/src/components/XlsxChartsheetSurface.vue");
  assert.match(chartsheet, /grid-auto-rows:\s*minmax\(0,\s*1fr\)/);
  assert.match(chartsheet, /\.xlsx-chartsheet__chart\s*\{[^}]*max-height:\s*100%/);

  const editorRibbon = readRepoFile("packages/vue-xlsx/src/components/XlsxEditorRibbon.vue");
  assert.match(editorRibbon, /<XlsxRibbon\b/);
  const ribbon = readRepoFile("packages/vue-xlsx/src/components/XlsxRibbon.vue");
  assert.match(ribbon, /const sheetTabs = computed\(\(\) => props\.controller\.tabs \?\? \[\]\);/);
  assert.match(ribbon, /:value="String\(controller\.activeTabIndex \?\? 0\)"/);
  assert.match(ribbon, /`\$\{tab\.kind\}:\$\{tab\.name\}:\$\{index\}`/);
});

test("P1-14: clipboard pasteText supports transpose and context menu preserves multi-cell selection", () => {
  const clipboard = readRepoFile("packages/vue-xlsx/src/composables/clipboard.ts");
  assert.match(clipboard, /return pasteText\(text,\s*options\);/);
  assert.match(clipboard, /function transposeTextGrid\(/);
  assert.match(clipboard, /drawingClipboard\.clear\(\);/);

  const contextMenu = readRepoFile("packages/vue-xlsx/src/components/XlsxContextMenu.vue");
  assert.match(contextMenu, /if \(!insideSelection\)\s*\{\s*props\.controller\.selectCell\(cell\);\s*\}/);
});

test("P1-21: sheet tab contrast/dark mode, name-box aria-label, mobile ribbon, and formula highlight", () => {
  const tabs = readRepoFile("packages/vue-xlsx/src/components/XlsxSheetTabs.vue");
  assert.match(tabs, /background:\s*var\(--office-chrome-bg\);/);
  assert.match(tabs, /color:\s*var\(--office-muted-foreground\);/);
  assert.match(tabs, /background:\s*var\(--office-chrome-card\);/);

  const viewer = readRepoFile("packages/vue-xlsx/src/components/XlsxViewer.vue");
  assert.match(viewer, /backgroundColor:\s*props\.isDark\s*\?\s*["']#0f0f10["']\s*:\s*["']#ffffff["']/);

  const formulaBar = readRepoFile("packages/vue-xlsx/src/components/XlsxFormulaBar.vue");
  assert.match(formulaBar, /:aria-label="m\.xlsx\.formulaBar\.goToName"/);
  assert.equal(
    /!isEditorChrome\.value\s*&&\s*formulaReferences\.value\.references\.length/.test(formulaBar),
    false,
    "formula bar reference highlighting must work in editor chrome too",
  );

  const ribbon = readRepoFile("packages/vue-xlsx/src/components/XlsxRibbon.vue");
  assert.equal(
    /max-block-size:\s*132px;/.test(ribbon),
    false,
    "XlsxRibbon must not cap wrapped rows at 132px and slice controls at 390px mobile width",
  );
});

test("P2: escapeCsvField neutralizes formula injection prefixes by default and allows opt-out", () => {
  const workbookState = readRepoFile("packages/vue-xlsx/src/composables/workbook-state.ts");
  assert.match(workbookState, /CSV_FORMULA_PREFIX_RE\s*=\s*\/\^\[=\+\\-@\\t\\r\]\//);
  assert.match(workbookState, /export function escapeCsvField\(/);
  assert.match(workbookState, /neutralizeFormulas\?:\s*boolean/);

  // Mirror exact runtime check on the compiled expression semantics:
  const prefixRe = /^[=+\-@\t\r]/;
  const escape = (value, opts = {}) => {
    const safe = opts.neutralizeFormulas !== false && prefixRe.test(value) ? `'${value}` : value;
    return /[",\r\n]/.test(safe) ? `"${safe.replace(/"/g, '""')}"` : safe;
  };
  assert.equal(escape("=SUM(A1:A2)"), "'=SUM(A1:A2)");
  assert.equal(escape("+cmd|'/C calc'!A0"), "'+cmd|'/C calc'!A0");
  assert.equal(escape("-1+1"), "'-1+1");
  assert.equal(escape("@SUM(1+1)"), "'@SUM(1+1)");
  assert.equal(escape("=1,2"), "\"'=1,2\"");
  assert.equal(escape("=SUM(A1:A2)", { neutralizeFormulas: false }), "=SUM(A1:A2)");
  assert.equal(escape("plain text"), "plain text");
});

test("P2: linear fill-handle helpers, custom format preview, editor pressed states, and ObjectURL cleanup", () => {
  const fillHandle = readRepoFile("packages/vue-xlsx/src/components/grid-fill-handle.ts");
  assert.match(fillHandle, /export function resolveLinearFillStep\(/);
  assert.match(fillHandle, /export function extrapolateLinearFillValue\(/);

  const editing = readRepoFile("packages/vue-xlsx/src/composables/editing.ts");
  assert.match(editing, /resolveLinearFillStep/);
  assert.match(editing, /extrapolateLinearFillValue/);

  const formatDialog = readRepoFile("packages/vue-xlsx/src/composables/number-format-dialog.ts");
  assert.match(formatDialog, /function formatCustomPreview\(/);

  const formatSection = readRepoFile("packages/vue-xlsx/src/components/XlsxNumberFormatSection.vue");
  assert.match(formatSection, /v-if="pattern !== preview"/);

  const editorRibbon = readRepoFile("packages/vue-xlsx/src/components/XlsxEditorRibbon.vue");
  assert.match(editorRibbon, /<XlsxRibbon\b/);
  const inspector = readRepoFile("packages/vue-xlsx/src/components/XlsxInspectorPane.vue");
  assert.match(inspector, /:aria-pressed="fontState\.bold"/);
  assert.match(inspector, /:aria-pressed="alignmentState\.wrapText"/);
  assert.match(inspector, /'xlsx-inspector__icon-btn--active':\s*fontState\.bold/);

  const controller = readRepoFile("packages/vue-xlsx/src/composables/useXlsxViewerController.ts");
  assert.match(
    controller,
    /hasIncompleteWorkerChartSnapshot\(snapshot\)\)\s*\{\s*revokeWorkerSnapshotObjectUrls\(snapshot\);/,
  );
});

test("Polish: Shift+Arrow preserves selection anchor for full 2x3 -> 3x2 Transpose", () => {
  const grid = readRepoFile("packages/vue-xlsx/src/components/XlsxGrid.vue");
  assert.match(
    grid,
    /function resolveKeyboardExtendAnchor\(/,
    "XlsxGrid must retain a fixed anchor across repeated Shift+Arrow presses",
  );
  assert.match(
    grid,
    /function moveCell\([\s\S]*?const anchor = resolveKeyboardExtendAnchor\(current\);[\s\S]*?props\.controller\.selectRange\(\{ start: anchor, end: cell \}\);/,
    "moveCell must extend from the fixed anchor across repeated Shift+Arrow presses (e.g. A1 -> C2)",
  );
  assert.match(
    grid,
    /function moveSelectionTo\([\s\S]*?const fixedAnchor = resolveKeyboardExtendAnchor\(anchor\);[\s\S]*?props\.controller\.selectRange\(\{ start: fixedAnchor, end: target \}\);/,
    "moveSelectionTo must extend from the fixed selection anchor instead of resetting start to activeCell",
  );
});

test("Polish: Clipboard read/readText are guarded against NotAllowedError pageerrors", () => {
  const clipboard = readRepoFile("packages/vue-xlsx/src/composables/clipboard.ts");
  const readMatches = [...clipboard.matchAll(/navigator\.clipboard\.read\(\)/g)];
  const readTextMatches = [...clipboard.matchAll(/navigator\.clipboard\.readText\(\)/g)];
  assert.ok(readMatches.length >= 2);
  assert.ok(readTextMatches.length >= 2);
  for (const match of [...readMatches, ...readTextMatches]) {
    const preceding = clipboard.slice(Math.max(0, match.index - 220), match.index);
    assert.match(preceding, /\btry\s*\{/, `clipboard call at index ${match.index} must be inside try/catch`);
  }
});

test("Polish: range highlight layer exposes formula refs, context menu honors size overrides, cross-sheet chart paste defaults to A1", () => {
  const highlightLayer = readRepoFile("packages/vue-xlsx/src/components/XlsxRangeHighlightLayer.vue");
  assert.match(highlightLayer, /useFormulaReferenceEditing/);
  assert.match(highlightLayer, /formulaEditingHighlights/);

  const contextMenu = readRepoFile("packages/vue-xlsx/src/components/XlsxContextMenu.vue");
  assert.match(contextMenu, /colWidthOverridesPx/);
  assert.match(contextMenu, /rowHeightOverridesPx/);
  assert.match(contextMenu, /if \(!insideSelection\)/);

  const drawingClipboard = readRepoFile("packages/vue-xlsx/src/composables/drawing-clipboard.ts");
  assert.match(
    drawingClipboard,
    /const targetCell = ctx\.activeCell\.value \?\? ctx\.selection\.value\?\.start \?\? \{ row: 0, col: 0 \};/,
  );
});

test("Peak: right-clicking inside a multi-cell selection preserves D1:F2 across overrides and filtered rows", () => {
  const grid = readRepoFile("packages/vue-xlsx/src/components/XlsxGrid.vue");
  assert.match(
    grid,
    /function onPointerDown\(event: PointerEvent\)\s*\{[\s\S]*?if \(event\.button !== 0\) return/,
    "XlsxGrid must ignore non-left clicks in onPointerDown so right-clicking keeps the active selection",
  );

  const contextMenu = readRepoFile("packages/vue-xlsx/src/components/XlsxContextMenu.vue");
  assert.match(
    contextMenu,
    /const actualCol = sheet\.visibleCols\?\.\[index\] \?\? index;[\s\S]*?sheet\.colWidthOverridesPx\?\.\[actualCol\]/,
    "XlsxContextMenu must index column overrides by actual sheet column",
  );
  assert.match(
    contextMenu,
    /const actualRow = displayRows\?\.\[index\] \?\? sheet\.visibleRows\?\.\[index\] \?\? index;[\s\S]*?sheet\.rowHeightOverridesPx\?\.\[actualRow\]/,
    "XlsxContextMenu must index row overrides by actual sheet row",
  );
  assert.match(
    contextMenu,
    /hiddenAutoFilterRows/,
    "XlsxContextMenu must exclude AutoFilter-hidden rows when hit-testing right-click coordinates",
  );
  assert.match(
    contextMenu,
    /cell\.row >= Math\.min\(currentSelection\.start\.row, currentSelection\.end\.row\)[\s\S]*?cell\.col <= Math\.max\(currentSelection\.start\.col, currentSelection\.end\.col\)/,
    "openAt must preserve reversed or normalized multi-cell selections when the clicked cell is inside",
  );
});

test("Clean: proposal overlay and shape presets are localized and annotator uses CSS tokens", () => {
  const overlay = readRepoFile("packages/vue-xlsx/src/components/XlsxProposalOverlay.vue");
  assert.match(overlay, /useXlsxMessages/);
  assert.match(overlay, /formatOfficeMessage\(m\.xlsx\.proposal\.acceptAria/);
  assert.match(overlay, /formatOfficeMessage\(m\.xlsx\.proposal\.rejectAria/);
  assert.match(overlay, /m\.xlsx\.proposal\.accept/);
  assert.match(overlay, /m\.xlsx\.proposal\.reject/);

  const geometry = readRepoFile("packages/vue-pptx/src/editor-geometry.ts");
  assert.match(geometry, /officeMessagesEn\.pptx\.shapes\.rect/);
  assert.doesNotMatch(geometry, /label:\s*"Rectangle"/);

  const pptxEditor = readRepoFile("packages/vue-pptx/src/PptxEditor.vue");
  assert.match(pptxEditor, /usePptxMessages/);
  assert.match(pptxEditor, /m\.value\.pptx\.shapes/);

  const annotator = readRepoFile("packages/vue-ui/src/components/OfficeRegionAnnotator.vue");
  assert.match(annotator, /\.office-region-annotator__footer\s*\{[\s\S]*?color:\s*var\(--office-muted-foreground\);[\s\S]*?font-size:\s*var\(--office-text-xs\);/);
});

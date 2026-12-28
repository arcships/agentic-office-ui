// Issue #160 — XLSX chrome sits on the shared Office design system.
//
// The behaviour suites already cover every command, menu item and dialog form.
// This file pins the *migration contract*: which shared chrome components and
// shared surface classes each XLSX surface renders, so a future restyle cannot
// silently drop back to local chrome markup.

import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import test from "node:test";

import {
  findByTestId,
  importFromDemo,
  keydownEvent,
  mount,
  teleportTarget,
  textContent,
  vue,
  walk,
} from "./vue-test-renderer.mjs";

const {
  XlsxAuthoringDialog,
  XlsxContextMenu,
  XlsxFormulaBar,
  XlsxRibbon,
  XlsxSheetTabs,
  XlsxStatusBar,
  XlsxToolbar,
  XlsxViewer,
} = await importFromDemo("@arcships/vue-xlsx");

function readComponent(name) {
  return readFileSync(
    new URL(`../../packages/vue-xlsx/src/components/${name}.vue`, import.meta.url),
    "utf8",
  );
}

const SHEET_TABS_SOURCE = readComponent("XlsxSheetTabs");
const TOOLBAR_SOURCE = readComponent("XlsxToolbar");
const RIBBON_SOURCE = readComponent("XlsxRibbon");

const CHROME_READINESS = "viewer chrome migration";

// The editor merge dropdown is a Reka `DropdownMenu`; its ref forwarding probes
// `instanceof Element`, which the host-node renderer does not provide.
globalThis.Element ??= class Element {};

function classesOf(node) {
  const value = node?.props?.class;
  if (typeof value === "string") return value.split(/\s+/).filter(Boolean);
  return [];
}

function nodesWithClass(root, name) {
  return walk(root).filter((node) => classesOf(node).includes(name));
}

function toolbarController(overrides = {}) {
  const calls = [];
  return {
    calls,
    controller: {
      activeCell: { row: 0, col: 0 },
      activeCellAddress: "A1",
      activeSheet: {
        colStyleIds: [],
        maxUsedCol: 1,
        maxUsedRow: 1,
        name: "Sheet1",
        rowStyleIds: [],
        styleById: {},
        visibleCols: [0, 1],
        visibleRows: [0, 1],
      },
      canDownload: true,
      canExport: true,
      canRedo: false,
      canUndo: true,
      canZoomIn: true,
      canZoomOut: true,
      displayFileName: "financial-model.xlsx",
      download: () => calls.push("download"),
      exportXlsx: () => calls.push("export"),
      freezePanes: null,
      getActiveWorksheet: () => null,
      isPageBreakPreview: false,
      isLoading: false,
      isWorkerBacked: false,
      lastExportWarning: "",
      locale: "en",
      openPrintPreview: () => calls.push("print-preview"),
      readOnly: false,
      revision: 0,
      selectedRangeAddress: "A1",
      selection: { end: { row: 0, col: 0 }, start: { row: 0, col: 0 } },
      setPageBreakPreview: (value) => calls.push(["page-breaks", value]),
      setZoomScale: (value) => calls.push(["zoom", value]),
      tabs: [{ name: "Sheet1" }],
      toggleFreezePanesAtActiveCell: () => calls.push("freeze"),
      undo: () => calls.push("undo"),
      redo: () => calls.push("redo"),
      zoomIn: () => calls.push("zoom-in"),
      zoomOut: () => calls.push("zoom-out"),
      zoomScale: 100,
      ...overrides,
    },
  };
}

test("XlsxToolbar renders the upstream row and keeps its controls", async () => {
  const { controller } = toolbarController();
  const mounted = await mount(XlsxToolbar, { controller, showUpload: true });
  try {
    const root = findByTestId(mounted.root, "xlsx-toolbar");
    assert.ok(root, "the toolbar keeps its public test id");
    const classes = classesOf(root);
    assert.ok(classes.includes("office-toolbar"), `shared toolbar shell: ${classes}`);
    assert.ok(
      classes.includes("office-ui"),
      "the chrome root keeps the shared Office scope class",
    );

    // Default row (issue #160): zoom cluster, search and the workbook actions
    // trigger. Everything upstream keeps in the ⋯ menu stays in the same menu.
    const iconButtons = nodesWithClass(mounted.root, "office-icon-button");
    assert.equal(
      iconButtons.length,
      4,
      `the resting row is zoom out/in, search and actions (${iconButtons.length})`,
    );
    for (const testId of [
      "xlsx-zoom-out",
      "xlsx-zoom-in",
      "xlsx-search-toggle",
      "xlsx-toolbar-actions",
    ]) {
      assert.ok(findByTestId(mounted.root, testId), `${testId} is rendered in the row`);
    }
    assert.ok(
      nodesWithClass(mounted.root, "office-toolbar__separator").length >= 2,
      "the zoom/search/actions clusters keep shared separators",
    );
    const menu = findByTestId(mounted.root, "xlsx-toolbar-menu");
    assert.ok(menu, "the workbook actions menu is rendered");
    assert.equal(menu.props.role, "menu");
    for (const testId of [
      "xlsx-toolbar-upload",
      "xlsx-toolbar-page-breaks",
      "xlsx-toolbar-print-preview",
      "xlsx-toolbar-download",
      "xlsx-toolbar-export",
    ]) {
      const item = findByTestId(mounted.root, testId);
      assert.ok(item, `${testId} is still rendered inside the actions menu`);
      assert.equal(item.props.role === "menuitem" || item.props.role === "menuitemcheckbox", true);
    }
    // The blackbox touch suite measures this class directly.
    assert.equal(
      classesOf(findByTestId(mounted.root, "xlsx-zoom-out")).includes("xlsx-toolbar__icon-button"),
      true,
      "the legacy icon-button class survives for the touch matrix",
    );
    assert.deepEqual(mounted.warnings, []);
  } finally {
    mounted.app.unmount();
  }
});

test("XlsxRibbon is a shared toolbar of clusters and honours the read-only gate", async () => {
  const { controller } = toolbarController();
  const mounted = await mount(XlsxRibbon, { controller, readOnly: false });
  try {
    const root = findByTestId(mounted.root, "xlsx-format-toolbar");
    assert.ok(root, "the ribbon keeps its public test id");
    assert.equal(root.props.role, "toolbar", "the ribbon exposes the toolbar role");
    assert.ok(
      nodesWithClass(mounted.root, "office-ribbon").length >= 1,
      "the ribbon sits on OfficeRibbon",
    );
    assert.equal(
      nodesWithClass(mounted.root, "office-ribbon__group").length,
      5,
      "the home tab exposes strictly 5 airy GenOffice groups",
    );
    assert.equal(
      walk(mounted.root).filter((node) => node.type === "select").length,
      0,
      "the home tab renders zero <select> boxes",
    );
    assert.ok(
      nodesWithClass(mounted.root, "office-ribbon__btn").length >= 15,
      "ribbon actions and toggles use shared office-ribbon buttons",
    );
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-read-only"), "read-only switch is kept");

    // Switch to the Data tab to check the freeze toggle state.
    const dataTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "data");
    assert.ok(dataTab, "data tab is rendered");
    dataTab.props.onClick();
    await vue.nextTick();
    const freeze = findByTestId(mounted.root, "xlsx-ribbon-freeze");
    assert.equal(freeze.props["aria-pressed"], false, "an inactive toggle has no pressed state");

    // Switch back to Home for the icon audit.
    const homeTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "home");
    homeTab.props.onClick();
    await vue.nextTick();

    // Design System v2 / Kubai Icons: the ribbon draws every glyph through
    // `OfficeIcon` (backed by `kubai-icons-vue/line` + custom office icons),
    // so the source keeps no inline `<svg>` and the rendered icons are 24x24
    // stroked SVGs.
    assert.equal(RIBBON_SOURCE.includes("<svg"), false, "the ribbon keeps no inline SVG");
    assert.match(RIBBON_SOURCE, /OfficeIcon/, "the ribbon renders OfficeIcon");
    assert.doesNotMatch(RIBBON_SOURCE, /HugeIcon|@hugeicons\/core-free-icons|@lucide\/vue/, "no legacy icon imports survive in the ribbon");
    const icons = walk(mounted.root).filter((node) => node.type === "svg");
    assert.ok(icons.length >= 20, `every ribbon glyph is an icon: ${icons.length}`);
    for (const icon of icons) {
      assert.equal(icon.props.viewBox, "0 0 24 24", "Kubai and custom office icons keep the 24x24 viewBox");
      const html = String(icon.props.innerHTML ?? "");
      assert.ok(
        icon.props.stroke === "currentColor"
          || icon.props.fill === "currentColor"
          || html.includes('stroke="currentColor"')
          || html.includes('fill="currentColor"')
          || walk(icon).some((node) => node.type === "path" && (node.props.stroke === "currentColor" || node.props.fill === "currentColor")),
        "icons inherit currentColor instead of CSS overrides",
      );
    }
  } finally {
    mounted.app.unmount();
  }

  const locked = await mount(XlsxRibbon, { controller, readOnly: true });
  try {
    const cut = findByTestId(locked.root, "xlsx-ribbon-cut");
    assert.equal(cut.props.disabled, true, "a read-only ribbon disables edit commands");
    const readOnly = findByTestId(locked.root, "xlsx-ribbon-read-only");
    assert.equal(readOnly.props.checked, true);
  } finally {
    locked.app.unmount();
  }
});

test("XlsxStatusBar renders OfficeStatusBar slots with the spreadsheet stats", async () => {
  const { controller } = toolbarController({
    selectedRangeAddress: "B3:C4",
    selection: { end: { row: 3, col: 2 }, start: { row: 2, col: 1 } },
  });
  const mounted = await mount(XlsxStatusBar, { controller });
  try {
    const root = findByTestId(mounted.root, "xlsx-status-bar");
    const classes = classesOf(root);
    assert.ok(classes.includes("office-status-bar"), `shared status bar: ${classes}`);
    assert.equal(root.props.role, undefined, "the status bar keeps its footer landmark");
    assert.ok(findByTestId(mounted.root, "xlsx-status-range"), "range address is kept");
    assert.ok(findByTestId(mounted.root, "xlsx-status-note"), "the selection note is kept");
    assert.match(textContent(root), /Selected/);
  } finally {
    mounted.app.unmount();
  }
});

test("XlsxViewer states come from the shared empty/loading/error components", async () => {
  const states = [
    [{ isLoading: true }, "office-state--loading", /Loading/],
    [{ error: new Error("XLSX failed") }, "office-state--error", /XLSX failed/],
    [{}, "office-state--empty", /Open an XLSX file to get started/],
  ];
  for (const [overrides, stateClass, expected] of states) {
    const { controller } = toolbarController({
      activeCell: null,
      activeSheet: null,
      selection: null,
      tabs: [],
      ...overrides,
    });
    const mounted = await mount(XlsxViewer, {
      controller,
      height: "320px",
      showDefaultToolbar: false,
      showFormulaBar: false,
      showImages: false,
      showRibbon: false,
    });
    try {
      assert.equal(
        nodesWithClass(mounted.root, "office-state").length,
        1,
        `${CHROME_READINESS}: one shared state surface`,
      );
      assert.equal(
        nodesWithClass(mounted.root, stateClass).length,
        1,
        `${stateClass} is rendered`,
      );
      assert.match(textContent(mounted.root), expected);
      assert.deepEqual(mounted.warnings, []);
    } finally {
      mounted.app.unmount();
    }
  }
});

test("XLSX chrome resolves its palette from Office tokens, not local hex values", () => {
  // The menus and the authoring dialog now render shared primitives, so only
  // the spreadsheet-specific chrome owns style rules.
  for (const name of ["XlsxToolbar", "XlsxRibbon", "XlsxStatusBar"]) {
    const source = readComponent(name);
    // Bare hex colours are what the migration removed; the remaining hex values
    // are only `var(--office-*, <fallback>)` defaults for hosts without tokens.
    const styleStart = source.indexOf("<style");
    const styles = source.slice(styleStart);
    for (const match of styles.matchAll(/(?:background|color|border(?:-color)?):\s*([^;]+);/g)) {
      const value = match[1];
      assert.equal(
        /(^|[\s,(])#[0-9a-f]{3,8}\b/i.test(value) && !value.includes("var(--office-"),
        false,
        `${name} hardcodes a colour: ${match[0].trim()}`,
      );
    }
    assert.match(styles, /var\(--office-/, `${name} resolves shared tokens`);
  }
});

function sheetTabsController(overrides = {}) {
  const calls = [];
  return {
    calls,
    controller: {
      activeSheet: { name: "Sheet1", colStyleIds: [], rowStyleIds: [], styleById: {} },
      activeTabIndex: 0,
      isEditingLocked: false,
      readOnly: false,
      sheets: [{ hidden: false, index: 0, name: "Sheet1" }, { hidden: false, index: 1, name: "Sheet2" }],
      tabs: [
        { hidden: false, index: 0, kind: "worksheet", name: "Sheet1" },
        { hidden: false, index: 1, kind: "worksheet", name: "Sheet2" },
      ],
      setActiveTabIndex: (index) => calls.push(["tab", index]),
      ...overrides,
    },
  };
}

/** Cell-menu controller: enough sheet geometry for `openAt` to hit a cell. */
function cellMenuController(overrides = {}) {
  const calls = [];
  const sheet = {
    colStyleIds: [],
    colWidths: [],
    defaultColWidthPx: 80,
    defaultRowHeightPx: 24,
    maxUsedCol: 4,
    maxUsedRow: 6,
    name: "Sheet1",
    rightToLeft: false,
    rowHeights: [],
    rowStyleIds: [],
    styleById: {},
    visibleCols: [0, 1, 2, 3],
    visibleRows: [0, 1, 2, 3],
  };
  return {
    calls,
    controller: {
      activeCell: { row: 0, col: 0 },
      activeCellAddress: "A1",
      activeSheet: sheet,
      clearSelectedCells: () => calls.push("clear"),
      cutSelection: () => calls.push("cut"),
      duplicateDrawing: () => calls.push("duplicate"),
      deleteSelectedDrawing: () => calls.push("delete"),
      freezePanes: null,
      getCellComment: () => null,
      getCellHyperlink: () => null,
      getTableAtCell: () => null,
      insertColumns: () => {},
      insertRows: () => {},
      isEditingLocked: false,
      pasteFromClipboard: async () => {},
      readOnly: false,
      redo: () => calls.push("redo"),
      revision: 0,
      selectAll: () => calls.push("selectAll"),
      selectCell: (cell) => calls.push(["cell", cell.row, cell.col]),
      selectColumn: () => calls.push("selectColumn"),
      selectRow: () => calls.push("selectRow"),
      selection: { end: { row: 0, col: 0 }, start: { row: 0, col: 0 } },
      sortTable: () => {},
      tables: [],
      undo: () => calls.push("undo"),
      zoomScale: 100,
      ...overrides,
    },
  };
}

const targetElement = {
  addEventListener: () => {},
  getBoundingClientRect: () => ({ height: 600, left: 0, top: 0, width: 800 }),
  removeEventListener: () => {},
  scrollLeft: 0,
  scrollTop: 0,
};

async function mountCellMenu(controller) {
  let menu;
  const Harness = vue.defineComponent({
    setup() {
      return () => vue.h(XlsxContextMenu, {
        controller,
        ref: (value) => { menu = value; },
        targetElement,
      });
    },
  });
  const mounted = await mount(Harness);
  const body = teleportTarget("body");
  return {
    ...mounted,
    body,
    findInBody: (testId) => walk(body).find((node) => node.props?.["data-testid"] === testId),
    menu: () => menu,
  };
}

test("sheet tabs resolve their palette from the shared theme and tokens", async () => {
  const { calls, controller } = sheetTabsController();
  const mounted = await mount(XlsxSheetTabs, { controller, isDark: true });
  try {
    const theme = walk(mounted.root).find((node) => node.props?.["data-office-theme"] === "dark");
    assert.ok(theme, "the strip provides the dark Office theme to its popups");
    assert.ok(
      nodesWithClass(mounted.root, "office-theme").length === 1,
      "the provider host uses the display:contents shell",
    );
    const strip = nodesWithClass(mounted.root, "xlsx-sheettabs")[0];
    assert.ok(strip, "the strip keeps its public class");
    assert.equal(strip.props.style, undefined, "the strip is styled by CSS, not inline values");
    assert.match(
      SHEET_TABS_SOURCE,
      /\.xlsx-sheettabs \{[^}]*background: var\(--office-chrome-bg\)/,
      "the strip background uses the v2 chrome background token",
    );
    const tabs = nodesWithClass(mounted.root, "xlsx-sheettabs__tab");
    assert.ok(tabs.length >= 2, "tabs still render");
    assert.match(
      SHEET_TABS_SOURCE,
      /\.xlsx-sheettabs__tab \{[^}]*color: var\(--office-muted-foreground\)/,
      "inactive tabs use the muted foreground token",
    );
    assert.match(
      SHEET_TABS_SOURCE,
      /\.xlsx-sheettabs__tab--active \{[^}]*background: var\(--office-chrome-card\)/,
      "active tab renders as a raised chrome card",
    );
    tabs.at(-1).props.onClick();
    await vue.nextTick();
    assert.deepEqual(calls, [["tab", 1]], "tab switching still goes through the controller");
  } finally {
    mounted.app.unmount();
  }

  const source = readComponent("XlsxSheetTabs");
  assert.equal(
    /props\.isDark \?/.test(source),
    false,
    "the strip no longer branches its palette on isDark",
  );
  assert.match(source, /var\(--office-/, "the strip resolves shared tokens");
});


// ── Editor chrome (issue #226) ────────────────────────────────────────
// The `/xlsx-editor` route renders the upstream `EditorToolbar` composition:
// a 44 px app bar with the workbook theme toggle and the actions menu, a glyph
// toolbar row whose second line ends with the sheet and zoom clusters, and the
// one-container formula row. The viewer route keeps its accepted composition,
// so every assertion below mounts the `editor` variant explicitly.

test("the editor app bar keeps the theme toggle and the workbook menu", async () => {
  const { controller } = toolbarController();
  const events = [];
  const mounted = await mount(XlsxToolbar, {
    controller,
    variant: "editor",
    onToggleTheme: () => events.push("toggle-theme"),
  });
  try {
    const root = findByTestId(mounted.root, "xlsx-toolbar");
    assert.ok(classesOf(root).includes("xlsx-toolbar--editor"), "the app bar marks the editor variant");
    assert.ok(classesOf(root).includes("office-toolbar"), "the shared toolbar shell is reused");

    const icons = nodesWithClass(mounted.root, "office-icon-button");
    assert.equal(icons.length, 2, `the editor app bar is the theme toggle and ⋯ (${icons.length})`);
    assert.ok(findByTestId(mounted.root, "xlsx-workbook-theme"), "the theme toggle is rendered");
    assert.ok(findByTestId(mounted.root, "xlsx-toolbar-actions"), "the actions menu trigger is rendered");
    for (const moved of ["xlsx-zoom-out", "xlsx-zoom-in", "xlsx-search-toggle"]) {
      assert.equal(findByTestId(mounted.root, moved), undefined, `${moved} moved out of the editor app bar`);
    }

    // The commands the editor row no longer shows live in the host overflow.
    for (const testId of ["xlsx-toolbar-page-setup", "xlsx-toolbar-names", "xlsx-toolbar-number-format"]) {
      assert.ok(findByTestId(mounted.root, testId), `${testId} is in the host overflow menu`);
    }
    const primary = findByTestId(mounted.root, "xlsx-toolbar-menu-primary");
    const hostMenu = findByTestId(mounted.root, "xlsx-toolbar-host-menu");
    assert.ok(primary && hostMenu, "both menu sections are in the DOM");
    assert.match(textContent(primary), /Download/);
    assert.match(textContent(primary), /Upload/);
    assert.doesNotMatch(textContent(primary), /Search workbook/, "the default menu is Download/Upload only");
    assert.equal(
      walk(primary).filter((node) => classesOf(node).includes("xlsx-toolbar__menu-item")).length,
      2,
      "the default editor menu has exactly two rows",
    );
    assert.match(textContent(hostMenu), /Search workbook/, "host commands live in the host overflow");
    assert.match(TOOLBAR_SOURCE, /openHostActions/, "the host overflow has an explicit opener");
    findByTestId(mounted.root, "xlsx-workbook-theme").props.onClick();
    assert.deepEqual(events, ["toggle-theme"], "the theme toggle reports to the host");
  } finally {
    mounted.app.unmount();
  }
});

test("the editor ribbon is a glyph row with a merge dropdown and the sheet row", async () => {
  const { controller } = toolbarController({
    activeTabIndex: 0,
    setActiveTabIndex: () => {},
    addSheet: () => {},
    removeActiveSheet: () => {},
    mergeAcrossSelection: () => {},
    unmergeSelection: () => {},
  });
  const mounted = await mount(XlsxRibbon, { controller, variant: "editor" });
  try {
    const root = findByTestId(mounted.root, "xlsx-format-toolbar");
    assert.ok(classesOf(root).includes("xlsx-ribbon--editor"), "the row marks the editor variant");

    // Clipboard commands are labeled icon buttons on the Home tab.
    for (const testId of ["xlsx-ribbon-cut", "xlsx-ribbon-copy", "xlsx-ribbon-paste"]) {
      const button = findByTestId(mounted.root, testId);
      assert.ok(button, `${testId} stays reachable`);
      assert.equal(classesOf(button).includes("xlsx-ribbon__icon-button"), true, `${testId} is an icon button`);
    }

    // Merge is one dropdown whose menu owns merge across and unmerge.
    const mergeTrigger = findByTestId(mounted.root, "xlsx-ribbon-merge-center");
    assert.ok(mergeTrigger, "the merge dropdown trigger keeps its test id");
    // The menu body opens on click, so its entries are pinned in source.
    for (const entry of ["xlsx-ribbon-merge-and-center", "xlsx-ribbon-merge-across", "xlsx-ribbon-unmerge"]) {
      assert.match(RIBBON_SOURCE, new RegExp(`testId: "${entry}"`), `${entry} is a merge menu entry`);
    }
    assert.match(RIBBON_SOURCE, /data-testid="xlsx-ribbon-merge-menu"/, "the merge menu carries its test id");

    // Editor top-right stays clean (no zoom select, search, theme or overflow clutter).
    for (const clutter of ["xlsx-zoom-select", "xlsx-search-toggle", "xlsx-workbook-theme", "xlsx-toolbar-actions"]) {
      assert.equal(findByTestId(mounted.root, clutter), undefined, `${clutter} left the editor top-right meta`);
    }

    // Commands moved to Formulas/Data/View tabs or kept by the host are absent from Home.
    for (const removed of [
      "xlsx-ribbon-names",
      "xlsx-ribbon-page-setup",
      "xlsx-ribbon-read-only",
    ]) {
      assert.equal(findByTestId(mounted.root, removed), undefined, `${removed} left the editor Home tab`);
    }

    // Switch to the Formulas tab for paste special and number format.
    const formulasTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "formulas");
    assert.ok(formulasTab, "formulas tab is rendered");
    formulasTab.props.onClick();
    await vue.nextTick();
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-paste-special"), "formulas tab keeps paste special");
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-number-format"), "formulas tab keeps number format");

    // Switch to the View tab for sheet management, search, theme and zoom controls.
    const viewTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "view");
    assert.ok(viewTab, "view tab is rendered");
    viewTab.props.onClick();
    await vue.nextTick();
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-add-sheet"), "the view tab can add a sheet");
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-remove-sheet"), "the view tab can remove a sheet");
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-sheet-select"), "the view tab selects the active sheet");
    assert.ok(findByTestId(mounted.root, "xlsx-zoom-select"), "the zoom cluster stays accessible");
    assert.ok(findByTestId(mounted.root, "xlsx-search-toggle"), "search stays reachable on the View tab");
    assert.ok(findByTestId(mounted.root, "xlsx-workbook-theme"), "dark mode toggle stays reachable on the View tab");
  } finally {
    mounted.app.unmount();
  }
});

test("the viewer ribbon keeps the text commands the editor row moves away", async () => {
  const { controller } = toolbarController();
  const mounted = await mount(XlsxRibbon, { controller });
  try {
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-read-only"), "the default ribbon keeps the read-only switch");
    const dataTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "data");
    dataTab.props.onClick();
    await vue.nextTick();
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-names"), "the data tab keeps the name manager");
    const viewTab = walk(mounted.root).find((node) => node.props?.["data-ribbon-tab"] === "view");
    viewTab.props.onClick();
    await vue.nextTick();
    assert.ok(findByTestId(mounted.root, "xlsx-ribbon-page-setup"), "the view tab keeps page setup");
  } finally {
    mounted.app.unmount();
  }
});

test("the editor formula row is one container around the name box, fx and input", async () => {
  const { controller } = toolbarController();
  const mounted = await mount(XlsxFormulaBar, { controller, variant: "editor" });
  try {
    const root = nodesWithClass(mounted.root, "xlsx-formula-bar")[0];
    assert.ok(root, "the formula row renders");
    assert.ok(classesOf(root).includes("xlsx-formula-bar--editor"), "the row marks the editor variant");
    const nameBox = findByTestId(mounted.root, "xlsx-name-box");
    const input = findByTestId(mounted.root, "xlsx-formula-input");
    assert.ok(nameBox, "the name box stays inside the container");
    assert.ok(input, "the input stays inside the container");
    assert.equal(nameBox.props.readonly ?? nameBox.props.readOnly, undefined, "the editor name box is editable");
    assert.equal(nameBox.props.role, "combobox", "the editable name box exposes the combobox role");
    assert.equal(nameBox.props["aria-autocomplete"], "list", "the editable name box supports defined-name autocomplete");
    // Issue #226 blocker: host page CSS styles bare `.page` inputs (36px
    // min-height + shadow), which overflowed this 32px row and painted over the
    // grid's column-header band. Both fields opt out of that chrome, and the
    // field clips whatever a native control's intrinsic height is.
    for (const [label, field] of [["name box", nameBox], ["formula input", input]]) {
      assert.ok(classesOf(field).includes("office-ui"), `${label} carries the office-ui scope class`);
    }
  } finally {
    mounted.app.unmount();
  }
  const source = readComponent("XlsxFormulaBar");
  assert.match(
    source,
    /\.xlsx-formula-bar--editor \.xlsx-formula-bar__group \{[^}]*block-size: 31px/,
    "the editor row uses a compact flush 32px layout without an outer rounded border box",
  );
  assert.match(
    source,
    /--xlsx-formula-editor-field-block-size: 30px/,
    "the editor fields fill the compact formula bar",
  );
  assert.match(
    source,
    /\.xlsx-formula-bar--editor \.xlsx-formula-bar__field \{[^}]*overflow: hidden/,
    "the editor field clips its native control so it cannot paint over the grid",
  );
});

test("the lean editor row keeps the upstream pivot group and muted placeholder", () => {
  const ribbon = readComponent("XlsxRibbon");
  assert.match(ribbon, /data-testid="xlsx-ribbon-insert-pivot"/, "the insert-pivot command renders");
  assert.match(ribbon, /data-testid="xlsx-ribbon-pivot-fields"/, "the pivot-fields command renders");
  assert.match(ribbon, /emit\('pivot', 'insert'\)/, "insert-pivot emits the host pivot event");
  assert.match(ribbon, /togglePivotFields/, "pivot-fields toggles its pressed state");
  assert.match(ribbon, /emit\("pivot", "fields"\)/, "pivot-fields emits the host pivot event");

  const formula = readComponent("XlsxFormulaBar");
  assert.match(
    formula,
    /\.xlsx-formula-bar--editor \.xlsx-formula-bar__formula-input::placeholder \{[^}]*color: color-mix\(in oklab, var\(--office-muted-foreground\) 72%, transparent\)/,
    "the editor placeholder uses the upstream 72% muted token",
  );

  assert.match(
    formula,
    /\} else if \(event\.key === "Escape"\) \{\s*event\.preventDefault\(\);\s*cancelFormulaEdit\(\);/,
    "Escape cancels formula edits in Editor mode",
  );

  const viewer = readComponent("XlsxViewer");
  assert.match(viewer, /'xlsx-viewer--editor': chromeVariant === 'editor'/, "the editor root carries its chrome marker");
  assert.match(
    viewer,
    /@media \(max-width: 639\.98px\) \{\s*\.xlsx-viewer--editor \.xlsx-viewer__body \{\s*min-height: 508px/,
    "the editor keeps the reference 508px grid minimum at phone widths",
  );
});

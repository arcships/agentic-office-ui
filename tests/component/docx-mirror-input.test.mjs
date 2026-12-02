// Mirror input surface for body paragraphs (#320, Option A, slice 1).
//
// The reference composer renders body text statically and edits it through one
// overlay textarea (analysis/docx/textarea-architecture.md §1). The host now
// supports that surface behind `inputSurface: "mirror"`; the default keeps the
// contenteditable path so existing editing behaviour is unchanged.

import assert from "node:assert/strict";
import test from "node:test";

import { readFileSync } from "node:fs";
import { importFromDemo, mount, walk } from "./vue-test-renderer.mjs";

const { DocxParagraphHost } = await importFromDemo("@arcships/vue-docx");

function paragraph(text) {
  return {
    type: "paragraph",
    children: [{ type: "text", text, style: { fontSizePt: 11 } }],
  };
}

async function mountHost(props) {
  const mounted = await mount(DocxParagraphHost, {
    paragraph: paragraph("Alpha beta"),
    paragraphIndex: 0,
    ...props,
  });
  const host = walk(mounted.root).find(
    (node) => node.props?.["data-testid"] === "editor-paragraph",
  );
  assert.ok(host, "paragraph host renders");
  return { mounted, host };
}

test("mirror mode renders the body paragraph statically", async () => {
  const { mounted, host } = await mountHost({
    editable: true,
    inputSurface: "mirror",
  });
  try {
    assert.equal(
      host.props.contenteditable,
      undefined,
      "a mirror host is not contenteditable",
    );
    const staticChild = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-host__static",
    );
    assert.ok(staticChild, "the rendered text moves into the static child");
  } finally {
    mounted.app.unmount();
  }
});

test("the default surface keeps the contenteditable host", async () => {
  const { mounted, host } = await mountHost({ editable: true });
  try {
    assert.equal(host.props.contenteditable, "true");
    const staticChild = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-host__static",
    );
    assert.equal(staticChild, undefined, "no static child in the default mode");
  } finally {
    mounted.app.unmount();
  }
});

test("a read-only mirror host stays non-editable", async () => {
  const { mounted, host } = await mountHost({
    editable: false,
    inputSurface: "mirror",
  });
  try {
    assert.equal(host.props.contenteditable, undefined);
  } finally {
    mounted.app.unmount();
  }
});

test("the overlay is an in-flow absolute child excluded from measurement", async () => {
  const { mounted, host } = await mountHost({
    editable: true,
    inputSurface: "mirror",
    mirrorOpen: true,
  });
  try {
    const textarea = walk(host).find(
      (node) => node.props?.class === "docx-paragraph-mirror",
    );
    assert.ok(textarea, "the overlay renders inside the paragraph host");
    assert.equal(
      textarea.props["data-docx-pagination-ignore"],
      "true",
      "the overlay is excluded from page-content measurement",
    );
    assert.equal(
      textarea.props.style.position,
      "absolute",
      "the overlay is positioned by the page, not the viewport",
    );
    assert.equal(
      textarea.props.style.inset,
      "0",
      "anchored to the paragraph box",
    );
    assert.equal("transform" in textarea.props.style, false);
  } finally {
    mounted.app.unmount();
  }
});

test("the overlay geometry carries no reactive viewport tracking", () => {
  const source = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  assert.doesNotMatch(source, /position: "fixed"/, "no viewport-fixed overlay");
  assert.doesNotMatch(source, /getBoundingClientRect\(\)/, "no rect tracking");
  assert.doesNotMatch(
    source,
    /addEventListener\("scroll"/,
    "scrolling must not write overlay state",
  );
});

test("the overlay does not double-bind keydown (one Enter = one split)", () => {
  // The overlay is a child of the mirror root, which already binds keydown and
  // keyup. Binding them on the textarea as well ran the handler twice per key,
  // so a single Enter split the paragraph into two new ones (issue #341).
  const source = readFileSync(
    new URL(
      "../../packages/vue-docx/src/components/DocxParagraphHost.vue",
      import.meta.url,
    ),
    "utf8",
  );
  const textarea = source.slice(
    source.indexOf("class=\"docx-paragraph-mirror\""),
    source.indexOf("/>", source.indexOf("class=\"docx-paragraph-mirror\"")),
  );
  assert.doesNotMatch(textarea, /@keydown=/, "no keydown on the overlay");
  assert.doesNotMatch(textarea, /@keyup=/, "no keyup on the overlay");
  // Both roots keep exactly one structural-key handler each.
  assert.equal(
    (source.match(/@keydown="onKeydown"/g) ?? []).length,
    2,
    "one keydown binding per root, not one per nested surface",
  );
});

test("the editor route defaults to the mirror surface (#337)", () => {
  // C1-C10 pass with the mirror (model-level matrix: 125 paragraphs, 9 pages,
  // converged; Enter +1; undo reverts; drag 3 -> 6 with 22 rects). The DOM-draft
  // suite keeps `inputSurface: "contenteditable"` because it asserts the
  // contenteditable contract that table cells still use.
  const editor = readFileSync(
    new URL("../../packages/vue-docx/src/components/DocxEditor.vue", import.meta.url),
    "utf8",
  );
  assert.match(
    editor,
    /provide\(DOCX_INPUT_SURFACE_KEY, props\.inputSurface \?\? "mirror"\)/,
    "the editor provides the mirror surface by default",
  );
});

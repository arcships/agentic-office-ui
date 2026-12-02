// Mirror input surface for body paragraphs (#320, Option A, slice 1).
//
// The reference composer renders body text statically and edits it through one
// overlay textarea (analysis/docx/textarea-architecture.md §1). The host now
// supports that surface behind `inputSurface: "mirror"`; the default keeps the
// contenteditable path so existing editing behaviour is unchanged.

import assert from "node:assert/strict";
import test from "node:test";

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

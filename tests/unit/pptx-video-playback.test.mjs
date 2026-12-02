import assert from "node:assert/strict";
import { createRequire } from "node:module";
import test from "node:test";

import { createTsModuleLoader } from "./ts-source-loader.mjs";

const requireFromPptxCore = createRequire(
  new URL("../../packages/pptx-core/package.json", import.meta.url),
);
const requireFromRoot = createRequire(new URL("../../package.json", import.meta.url));
const { Window } = requireFromRoot("happy-dom");
const typescript = requireFromPptxCore("typescript");
const loadSource = createTsModuleLoader(
  new URL("../../packages/pptx-core/src/", import.meta.url),
  typescript,
);
const mediaPlaceholders = await import(loadSource("browser/media-placeholders.ts"));

function fixture() {
  const window = new Window();
  const document = window.document;
  const root = document.createElement("div");
  const host = document.createElement("div");
  host.dataset.pptxNodeId = "4";
  root.appendChild(host);
  document.body.appendChild(root);
  const slide = {
    rels: new Map([
      ["rIdPoster", { type: "image", target: "../media/poster.png", targetMode: undefined }],
      ["rIdVideo", { type: "video", target: "../media/video1.mp4", targetMode: undefined }],
      ["rIdExternal", { type: "video", target: "https://example.test/video.mp4", targetMode: "External" }],
    ]),
  };
  const node = {
    id: "4",
    name: "Video Placeholder",
    nodeType: "picture",
    isVideo: true,
    blipEmbed: "rIdPoster",
    mediaRId: "rIdVideo",
  };
  const files = {
    media: new Map([
      ["ppt/media/poster.png", new Uint8Array([137, 80, 78, 71])],
      ["ppt/media/video1.mp4", new Uint8Array([0, 0, 0, 24])],
    ]),
  };
  slide.nodes = [node];
  return { window, document, root, host, slide, node, files };
}

test("PPTX video poster resolves both the poster and embedded media", () => {
  const { slide, node } = fixture();
  assert.equal(mediaPlaceholders.videoPosterPath(node, slide), "ppt/media/poster.png");
  assert.equal(mediaPlaceholders.videoMediaPath(node, slide), "ppt/media/video1.mp4");
  assert.equal(
    mediaPlaceholders.videoMediaPath({ ...node, mediaRId: "rIdExternal" }, slide),
    undefined,
  );
  assert.equal(
    mediaPlaceholders.videoMediaPath({ ...node, nodeType: "shape" }, slide),
    undefined,
  );
});

test("PPTX video Play hides the poster, removes Play and reveals a video", async () => {
  const { root, host, slide, node, files } = fixture();
  const urls = new Map();
  await mediaPlaceholders.applyPptxVideoPosters(root, slide, files, urls, () => true);

  const image = host.querySelector("img");
  const video = host.querySelector("video");
  const play = host.querySelector("button");
  assert.ok(image);
  assert.ok(video);
  assert.ok(play);
  assert.equal(image.alt, "Video Placeholder");
  assert.equal(video.hidden, true);
  assert.equal(video.controls, true);
  assert.equal(video.preload, "none");
  assert.match(video.src, /^blob:/u);
  assert.match(video.poster, /^blob:/u);
  assert.equal(play.getAttribute("aria-label"), "Play Video Placeholder");

  let plays = 0;
  video.play = async () => {
    plays += 1;
  };
  play.click();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.equal(plays, 1);
  assert.equal(image.hidden, true);
  assert.equal(image.style.display, "none");
  assert.equal(video.hidden, false);
  assert.equal(video.style.display, "block");
  assert.equal(host.querySelector("button"), null);
});

test("PPTX video poster replaces a renderer-created video with a hidden poster-backed one", async () => {
  const { root, host, slide, node, files } = fixture();
  const existing = host.ownerDocument.createElement("video");
  existing.src = "blob:existing-video";
  existing.style.backgroundColor = "rgb(0, 0, 0)";
  host.appendChild(existing);
  await mediaPlaceholders.applyPptxVideoPosters(root, slide, files, new Map(), () => true);

  const video = host.querySelector("video");
  assert.notEqual(video, existing);
  assert.equal(existing.isConnected, false);
  assert.equal(video.hidden, true);
  assert.equal(host.querySelector("img").alt, "Video Placeholder");
  assert.equal(host.querySelector("button").getAttribute("aria-label"), "Play Video Placeholder");
});

test("PPTX video Play surfaces a rejected play as the reference unavailable label", async () => {
  const { root, host, slide, node, files } = fixture();
  await mediaPlaceholders.applyPptxVideoPosters(root, slide, files, new Map(), () => true);
  const video = host.querySelector("video");
  const play = host.querySelector("button");
  assert.ok(video);
  assert.ok(play);
  video.play = () => Promise.reject(new Error("not supported"));
  play.click();
  await new Promise((resolve) => setTimeout(resolve, 0));

  assert.equal(video.hidden, false);
  assert.equal(video.getAttribute("aria-label"), "Media playback unavailable");
});

import type { PptxFiles, SlideData, SlideNode } from "@aiden0z/pptx-renderer"

const IMAGE_MIME: Readonly<Record<string, string>> = Object.freeze({
  png: "image/png",
  jpg: "image/jpeg",
  jpeg: "image/jpeg",
  gif: "image/gif",
  webp: "image/webp",
  bmp: "image/bmp",
  svg: "image/svg+xml",
})

/**
 * Resolve a package-relative relationship target (`../media/poster.png`) to the
 * `ppt/...` path used by `PptxFiles.media`.
 */
export function resolvePptxMediaPath(target: string): string {
  const parts = target.replace(/\\/gu, "/").split("/")
  const stack: string[] = []
  for (const part of parts) {
    if (!part || part === ".") continue
    if (part === "..") {
      stack.pop()
      continue
    }
    stack.push(part)
  }
  const path = stack.join("/")
  return path.startsWith("ppt/") ? path : `ppt/${path}`
}

/** Poster target for a rendered video picture, or `undefined` for other nodes. */
export function videoPosterPath(node: SlideNode, slide: SlideData): string | undefined {
  if (node.nodeType !== "picture" || !node.isVideo || !node.blipEmbed) return undefined
  const relation = slide.rels.get(node.blipEmbed)
  if (!relation || relation.targetMode || !relation.target) return undefined
  return resolvePptxMediaPath(relation.target)
}

function mimeForPath(path: string): string {
  const extension = path.split(".").pop()?.toLowerCase() ?? ""
  return IMAGE_MIME[extension] ?? "application/octet-stream"
}

async function readMedia(files: PptxFiles, path: string): Promise<Uint8Array | undefined> {
  const eager = files.media.get(path)
  if (eager) return eager
  const resolved = await files.mediaResolver?.resolve(path)
    ?? await files.mediaResolver?.resolve(`../media/${path.split("/").pop() ?? ""}`)
  return resolved?.data
}

/**
 * Render video placeholders the way the upstream viewer does: the slide poster
 * fills the picture frame with a centred Play control. The renderer's own video
 * path needs eager media and a `<video controls>` element; resolving the poster
 * through the lazy archive keeps browse mode inert and lets the playback
 * controller swap in a real media element when presentation starts.
 */
export async function applyPptxVideoPosters(
  root: HTMLElement,
  slide: SlideData,
  files: PptxFiles,
  posterUrls: Map<string, string>,
  isCurrent: () => boolean,
): Promise<void> {
  for (const node of slide.nodes) {
    const path = videoPosterPath(node, slide)
    if (!path) continue
    const host = root.querySelector<HTMLElement>(`[data-pptx-node-id="${node.id}"]`)
    // Leave real media elements to the playback controller, and keep our own
    // overlay; replace the renderer's grey or dark-overlay poster fallback.
    if (!host || host.querySelector("video")) continue
    if (host.querySelector("button")?.textContent === "Play") continue
    const data = await readMedia(files, path)
    if (!data || !isCurrent()) continue
    let url = posterUrls.get(path)
    if (!url) {
      url = URL.createObjectURL(new Blob([data as unknown as BlobPart], { type: mimeForPath(path) }))
      posterUrls.set(path, url)
    }
    if (host.querySelector("video")) continue
    const image = document.createElement("img")
    image.src = url
    image.alt = ""
    image.draggable = false
    image.style.width = "100%"
    image.style.height = "100%"
    image.style.display = "block"
    image.style.objectFit = "fill"
    const play = document.createElement("button")
    play.type = "button"
    play.textContent = "Play"
    play.setAttribute("aria-label", "Play")
    play.style.position = "absolute"
    play.style.left = "50%"
    play.style.top = "50%"
    play.style.transform = "translate(-50%, -50%)"
    play.style.border = "0"
    play.style.background = "transparent"
    play.style.color = "#000"
    play.style.fontFamily = 'Arial, Arimo, "Liberation Sans", Helvetica, sans-serif'
    play.style.fontSize = "14px"
    play.style.lineHeight = "16.1px"
    play.style.padding = "0"
    play.style.cursor = "pointer"
    host.replaceChildren(image, play)
  }
}

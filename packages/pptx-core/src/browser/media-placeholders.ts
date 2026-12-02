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

const VIDEO_MIME: Readonly<Record<string, string>> = Object.freeze({
  mp4: "video/mp4",
  m4v: "video/mp4",
  webm: "video/webm",
  ogv: "video/ogg",
  mov: "video/quicktime",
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

/** Embedded video target for a rendered video picture, or `undefined` for other nodes. */
export function videoMediaPath(node: SlideNode, slide: SlideData): string | undefined {
  if (node.nodeType !== "picture" || !node.isVideo || !node.mediaRId) return undefined
  const relation = slide.rels.get(node.mediaRId)
  if (!relation || relation.targetMode || !relation.target) return undefined
  return resolvePptxMediaPath(relation.target)
}

function mimeForPath(path: string): string {
  const extension = path.split(".").pop()?.toLowerCase() ?? ""
  return VIDEO_MIME[extension] ?? IMAGE_MIME[extension] ?? "application/octet-stream"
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
 * fills the picture frame with a centred Play control, backed by a hidden
 * `<video controls>` element. Play hides the poster, removes the control and
 * reveals the video so the browser owns native playback and its error state.
 * Resolving poster/video through the lazy archive keeps browse mode inexpensive.
 */
export async function applyPptxVideoPosters(
  root: HTMLElement,
  slide: SlideData,
  files: PptxFiles,
  posterUrls: Map<string, string>,
  isCurrent: () => boolean,
): Promise<void> {
  const document = root.ownerDocument
  for (const node of slide.nodes) {
    const posterPath = videoPosterPath(node, slide)
    if (!posterPath) continue
    const host = root.querySelector<HTMLElement>(`[data-pptx-node-id="${node.id}"]`)
    if (!host || host.querySelector("button")?.textContent === "Play") continue
    const posterData = await readMedia(files, posterPath)
    if (!posterData || !isCurrent()) continue
    const existingVideo = host.querySelector<HTMLVideoElement>("video")
    const mediaPath = videoMediaPath(node, slide)
    const mediaData = !existingVideo?.getAttribute("src") && mediaPath
      ? await readMedia(files, mediaPath)
      : undefined
    if (!isCurrent()) continue
    const urlFor = (path: string, data: Uint8Array): string => {
      let url = posterUrls.get(path)
      if (!url) {
        url = URL.createObjectURL(new Blob([data as unknown as BlobPart], { type: mimeForPath(path) }))
        posterUrls.set(path, url)
      }
      return url
    }
    const image = document.createElement("img")
    image.src = urlFor(posterPath, posterData)
    image.alt = node.name || ""
    image.draggable = false
    image.style.width = "100%"
    image.style.height = "100%"
    image.style.display = "block"
    image.style.objectFit = "fill"
    const video = document.createElement("video")
    video.controls = true
    video.preload = "none"
    video.hidden = true
    video.style.width = "100%"
    video.style.height = "100%"
    video.style.display = "none"
    video.style.objectFit = "contain"
    video.poster = image.src
    const label = node.name || "video"
    const videoSrc = mediaPath && mediaData
      ? urlFor(mediaPath, mediaData)
      : existingVideo?.getAttribute("src") ?? ""
    const play = document.createElement("button")
    play.type = "button"
    play.textContent = "Play"
    play.setAttribute("aria-label", `Play ${label}`)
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
    play.addEventListener("click", (event) => {
      event.stopPropagation()
      image.hidden = true
      image.style.display = "none"
      play.remove()
      video.hidden = false
      video.style.display = "block"
      let playback: Promise<void>
      try {
        playback = typeof video.play === "function"
          ? video.play()
          : Promise.reject(new Error("Video playback is unavailable."))
      } catch (error) {
        playback = Promise.reject(error)
      }
      void playback.catch(() => {
        video.setAttribute("aria-label", "Media playback unavailable")
      })
    })
    host.replaceChildren(image, video, play)
    // Assign on the mounted hidden element; Play reveals it and lets the
    // browser surface the native media error state.
    if (videoSrc) video.src = videoSrc
  }
}

#!/usr/bin/env node
/**
 * Real Chromium Playwright E2E verifier for v2 Multimodal & Video Capabilities:
 *   1. Extracts real `ppt/media/media1.webm` from `tests/editing-benchmark-corpus-v2/files/media-pptx-av-deck.pptx`
 *      via `@arcships/office-agent` (`office/extractMedia`) and verifies lossless SHA-256.
 *   2. Decodes real video frames in headless Chromium using HTML `<video>` + `<canvas>` capture.
 *   3. Navigates to live `/#/agent-workspace`, invokes `capturePreview({ annotateMarks: true, includeDualCoordinates: true })`
 *      when available, and saves evidence screenshot + `browser-results.json`.
 */

import { spawn, spawnSync } from "node:child_process"
import { createHash } from "node:crypto"
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, isAbsolute, resolve } from "node:path"
import process from "node:process"
import { fileURLToPath } from "node:url"
import { chromium } from "playwright"
import {
  createOfficeAgentBridge,
  createOfficeAgentRuntime,
} from "../../packages/office-agent/dist/index.js"
import { createPptxAgentSession } from "../../packages/pptx-core/dist/editor.js"

const SCRIPT_DIR = dirname(fileURLToPath(import.meta.url))
const REPO_ROOT = resolve(SCRIPT_DIR, "../..")
const { unzipSync } = createRequire(resolve(REPO_ROOT, "packages/office-runtime/package.json"))("fflate")

function parseArgs(argv) {
  const opts = { out: "output/editing-benchmark-v2/browser", port: 5198, appUrl: null }
  for (let i = 0; i < argv.length; i += 1) {
    const a = argv[i]
    if (a === "--out" && i + 1 < argv.length) opts.out = argv[++i]
    else if (a.startsWith("--out=")) opts.out = a.slice(6)
    else if (a === "--port" && i + 1 < argv.length) opts.port = Number(argv[++i])
    else if (a.startsWith("--port=")) opts.port = Number(a.slice(7))
    else if (a === "--app-url" && i + 1 < argv.length) opts.appUrl = argv[++i]
    else if (a.startsWith("--app-url=")) opts.appUrl = a.slice(10)
  }
  return opts
}

function resolveFromRepo(p) {
  return isAbsolute(p) ? p : resolve(REPO_ROOT, p)
}

function sha256Hex(bytes) {
  return createHash("sha256").update(bytes).digest("hex")
}

function killProcessTree(child) {
  if (!child || !child.pid || child.exitCode !== null) return
  if (process.platform === "win32") {
    spawnSync("taskkill", ["/T", "/F", "/PID", String(child.pid)], { stdio: "ignore" })
  } else {
    try { process.kill(-child.pid, "SIGTERM") } catch {
      try { child.kill("SIGTERM") } catch { /* already dead */ }
    }
  }
}

async function waitForServer(url, timeoutMs = 60_000) {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    try {
      const res = await fetch(url)
      if (res.ok) return
    } catch { /* booting */ }
    await new Promise((r) => setTimeout(r, 250))
  }
  throw new Error(`Demo dev server did not become ready at ${url} within ${timeoutMs}ms`)
}

async function main() {
  const opts = parseArgs(process.argv.slice(2))
  const outDir = resolveFromRepo(opts.out)
  const shotsDir = resolve(outDir, "screenshots")
  mkdirSync(shotsDir, { recursive: true })

  const pptxPath = resolve(REPO_ROOT, "tests/editing-benchmark-corpus-v2/files/media-pptx-av-deck.pptx")
  const pptxBytes = new Uint8Array(readFileSync(pptxPath))
  const origWebm = unzipSync(pptxBytes)["ppt/media/media1.webm"]
  const expectedWebmSha = sha256Hex(origWebm)

  const runtime = createOfficeAgentRuntime({
    defaultMode: "immediate",
    loaders: {
      pptx: (ctx) => createPptxAgentSession({ bytes: ctx.bytes, fileName: ctx.fileName }, { defaultMode: ctx.defaultMode }),
    },
  })
  const bridge = createOfficeAgentBridge(runtime, { defaultBinaryEncoding: "bytes" })

  let serverProc = null
  let browser = null
  const errors = []
  const screenshots = []
  const out = {
    schemaVersion: "2.0.0",
    timestamp: new Date().toISOString(),
    ok: false,
    videoDecode: null,
    liveSomPreview: null,
    tasks: {},
    screenshots,
    errors,
  }

  try {
    // 1. Lossless extraction via office/extractMedia
    const opened = await bridge.invoke("office/openSession", { bytes: pptxBytes, fileName: "media-pptx-av-deck.pptx" })
    const extracted = await bridge.invoke("office/extractMedia", {
      sessionId: opened.session.sessionId,
      part: "ppt/media/media1.webm",
      encoding: "bytes",
    })
    const actualSha = sha256Hex(extracted.bytes)
    if (actualSha !== expectedWebmSha) {
      throw new Error(`Extracted media1.webm SHA-256 mismatch: ${actualSha} !== ${expectedWebmSha}`)
    }
    const webmBase64 = Buffer.from(extracted.bytes).toString("base64")

    // 2. Real Chromium <video> frame decoding on extracted media1.webm
    browser = await chromium.launch({ headless: true })
    const context = await browser.newContext({ viewport: { width: 1280, height: 800 } })
    const videoPage = await context.newPage()
    videoPage.on("pageerror", (e) => errors.push(`videoPage: ${e.message}`))

    const decodeResult = await videoPage.evaluate(async (b64) => {
      const bin = atob(b64)
      const u8 = new Uint8Array(bin.length)
      for (let i = 0; i < bin.length; i += 1) u8[i] = bin.charCodeAt(i)
      const blob = new Blob([u8], { type: "video/webm" })
      const url = URL.createObjectURL(blob)
      const video = document.createElement("video")
      video.muted = true
      video.playsInline = true
      video.preload = "auto"
      video.src = url
      document.body.style.background = "#111827"
      document.body.style.margin = "0"
      document.body.style.display = "flex"
      document.body.style.alignItems = "center"
      document.body.style.justifyContent = "center"
      document.body.style.height = "100vh"
      video.style.width = "320px"
      video.style.border = "2px solid #22c55e"
      document.body.appendChild(video)

      await new Promise((resolveMeta, rejectMeta) => {
        const timer = setTimeout(() => rejectMeta(new Error("video metadata timeout")), 15000)
        video.onloadeddata = () => { clearTimeout(timer); resolveMeta() }
        video.onerror = () => { clearTimeout(timer); rejectMeta(new Error(`video error code=${video.error?.code}`)) }
      })

      const canvas = document.createElement("canvas")
      canvas.width = video.videoWidth || 160
      canvas.height = video.videoHeight || 120
      const ctx = canvas.getContext("2d")
      ctx.drawImage(video, 0, 0, canvas.width, canvas.height)
      const frameData = ctx.getImageData(0, 0, canvas.width, canvas.height).data
      let nonZeroPixels = 0
      for (let i = 0; i < frameData.length; i += 4) {
        if (frameData[i] > 0 || frameData[i + 1] > 0 || frameData[i + 2] > 0) nonZeroPixels += 1
      }
      URL.revokeObjectURL(url)
      return {
        readyState: video.readyState,
        videoWidth: video.videoWidth,
        videoHeight: video.videoHeight,
        duration: Number.isFinite(video.duration) ? Math.round(video.duration * 1000) : null,
        nonZeroPixels,
        totalPixels: canvas.width * canvas.height,
        framePngBase64: canvas.toDataURL("image/png").slice(0, 64),
      }
    }, webmBase64)

    const videoShot = resolve(shotsDir, "v2-video-frame-decode.png")
    await videoPage.screenshot({ path: videoShot })
    screenshots.push(videoShot)
    out.videoDecode = {
      ok: decodeResult.readyState >= 2 && decodeResult.videoWidth > 0 && decodeResult.videoHeight > 0,
      sha256Match: true,
      byteLength: extracted.bytes.byteLength,
      ...decodeResult,
    }

    // 3. Live /#/agent-workspace SoM capturePreview check
    const appUrl = opts.appUrl || `http://127.0.0.1:${opts.port}`
    if (!opts.appUrl) {
      serverProc = spawn(
        process.platform === "win32" ? "cmd.exe" : "pnpm",
        process.platform === "win32"
          ? ["/c", "pnpm", "--filter", "demo", "dev", "--host", "127.0.0.1", "--port", String(opts.port), "--strictPort"]
          : ["--filter", "demo", "dev", "--host", "127.0.0.1", "--port", String(opts.port), "--strictPort"],
        { cwd: REPO_ROOT, stdio: ["ignore", "pipe", "pipe"], detached: process.platform !== "win32" },
      )
      await waitForServer(appUrl, 60_000)
    }

    const wsPage = await context.newPage()
    wsPage.on("pageerror", (e) => errors.push(`wsPage: ${e.message}`))
    await wsPage.goto(`${appUrl}/#/agent-workspace`, { waitUntil: "domcontentloaded", timeout: 60_000 })
    await wsPage.waitForSelector('[data-testid="agent-workspace-page"]', { timeout: 30_000 })
    await wsPage.waitForTimeout(1500)

    // Ensure bridge panel is expanded and global bridge opt-in is enabled (matches v1 runner)
    if ((await wsPage.locator("#workspace-bridge-body").count()) === 0) {
      await wsPage.click('[data-testid="bridge-panel-toggle"]')
      await wsPage.waitForSelector("#workspace-bridge-body", { timeout: 10_000 })
    }
    const globalToggle = wsPage.locator('[data-testid="bridge-global-toggle"]')
    if (!(await globalToggle.isChecked())) {
      await globalToggle.click()
    }
    await wsPage.waitForFunction(() => Boolean(window.__AGENTIC_OFFICE__), { timeout: 10_000 })

    const somCheck = await wsPage.evaluate(async () => {
      const api = window.__AGENTIC_OFFICE__
      if (!api || !api.invoke) return { ok: false, reason: "no window.__AGENTIC_OFFICE__" }
      const list = await api.invoke("office/listSessions", {})
      const sid = list?.sessions?.[0]?.sessionId
      if (!sid) return { ok: false, reason: "no active session" }
      const prev = await api.invoke("office/capturePreview", {
        sessionId: sid,
        pageIndex: 0,
        annotateMarks: true,
        includeDualCoordinates: true,
        encoding: "base64",
      })
      const boxes = Array.isArray(prev?.boxes) ? prev.boxes : []
      const marks = Array.isArray(prev?.marks) ? prev.marks : []
      return {
        ok: prev?.width > 0 && prev?.height > 0 && typeof prev?.base64 === "string" && prev.base64.length > 0 && marks.length > 0,
        sessionId: sid,
        width: prev?.width,
        height: prev?.height,
        source: prev?.source,
        boxCount: boxes.length,
        markCount: marks.length,
        sampleHandle: marks[0]?.handle ?? boxes[0]?.handle ?? null,
        sampleNativeUnit: boxes[0]?.dualCoordinates?.nativeBox?.unit ?? null,
      }
    })
    const somShot = resolve(shotsDir, "v2-workspace-som.png")
    await wsPage.screenshot({ path: somShot })
    screenshots.push(somShot)
    out.liveSomPreview = somCheck

    out.ok = Boolean(out.videoDecode?.ok && out.liveSomPreview?.ok && errors.length === 0)
  } catch (err) {
    errors.push(err instanceof Error ? err.message : String(err))
    out.ok = false
  } finally {
    if (browser) await browser.close()
    if (serverProc) killProcessTree(serverProc)
    await runtime.dispose()
  }

  const outJson = resolve(outDir, "browser-results.json")
  writeFileSync(outJson, JSON.stringify(out, null, 2), "utf8")
  console.log(
    `[browser-benchmark-v2] ok=${out.ok} videoDecode=${out.videoDecode?.ok ?? false} (${out.videoDecode?.videoWidth ?? 0}x${out.videoDecode?.videoHeight ?? 0}) liveSoM=${out.liveSomPreview?.ok ?? false} (marks=${out.liveSomPreview?.markCount ?? 0}, unit=${out.liveSomPreview?.sampleNativeUnit ?? "?"}) errors=${errors.length} out=${outJson}`,
  )
  process.exit(out.ok ? 0 : 1)
}

main()

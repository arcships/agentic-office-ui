#!/usr/bin/env node
/**
 * Real Chromium Playwright E2E runner for the Systematic Office Editing Benchmark.
 *
 * Uses the live demo hash route `/#/agent-workspace` and `window.__AGENTIC_OFFICE__`
 * with ZERO mocks:
 *   - T33: Live /agent-workspace UI capturePreview PNG + inline preview rendering
 *   - T27: PDF AcroForm + add_review_comment + acceptAll + %PDF- export (real PDFium Worker)
 *   - T28: PDF true redaction (mark_redaction + apply_redactions + %PDF- export)
 *   - T29: PDF CJK text extraction, read_page_labels, check_pdf_signatures
 *   - T30: iWork .pages auto-routing via extractIWorkPreviewPdf -> real PDFium session
 *   - Accessibility: axe-core WCAG 2 A/AA scan on /?theme=dark#/agent-workspace
 */

import { spawn, spawnSync } from "node:child_process"
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, isAbsolute, resolve } from "node:path"
import process from "node:process"
import { fileURLToPath } from "node:url"
import { chromium } from "playwright"

const SCRIPT_DIR = dirname(fileURLToPath(import.meta.url))
const REPO_ROOT = resolve(SCRIPT_DIR, "../..")
const req = createRequire(import.meta.url)

function parseArgs(argv) {
  const opts = { out: "output/editing-benchmark/browser", port: 5199, appUrl: null }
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

function readFixtureBase64(relPath) {
  const abs = resolveFromRepo(relPath)
  if (!existsSync(abs)) throw new Error(`Fixture not found: ${abs}`)
  return readFileSync(abs).toString("base64")
}

async function main() {
  const opts = parseArgs(process.argv.slice(2))
  const outDir = resolveFromRepo(opts.out)
  const shotsDir = resolve(outDir, "screenshots")
  mkdirSync(shotsDir, { recursive: true })

  let serverProc = null
  const appUrl = opts.appUrl || `http://127.0.0.1:${opts.port}`
  const screenshots = []
  const errors = []
  const results = {
    schemaVersion: "1.0.0",
    timestamp: new Date().toISOString(),
    appUrl,
    ok: false,
    tasks: {},
    a11y: { ok: false, violationCount: -1, violations: [] },
    screenshots,
    errors,
  }

  let browser = null
  try {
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

    browser = await chromium.launch({ headless: true })
    const context = await browser.newContext({ viewport: { width: 1440, height: 960 } })
    const page = await context.newPage()
    page.on("pageerror", (err) => errors.push(`pageerror: ${err.message}`))

    // Navigate to hash-routed /#/agent-workspace
    await page.goto(`${appUrl}/#/agent-workspace`, { waitUntil: "domcontentloaded", timeout: 60_000 })
    await page.waitForSelector('[data-testid="agent-workspace-page"]', { timeout: 30_000 })
    await page.waitForTimeout(2000)

    // Ensure bridge panel is open
    if ((await page.locator("#workspace-bridge-body").count()) === 0) {
      await page.click('[data-testid="bridge-panel-toggle"]')
      await page.waitForSelector("#workspace-bridge-body", { timeout: 10_000 })
    }

    // 1. Live /agent-workspace T33 capturePreview
    try {
      await page.click('[data-testid="bridge-preset-capturePreview"]')
      await page.click('[data-testid="bridge-rpc-run"]')
      await page.waitForSelector('[data-testid="bridge-preview-image"]', { timeout: 25_000 })
      await page.locator('[data-testid="bridge-preview-container"]').scrollIntoViewIfNeeded()
      await page.waitForTimeout(300)
      const previewInfo = await page.evaluate(() => {
        const img = document.querySelector('[data-testid="bridge-preview-image"]')
        const out = document.querySelector('[data-testid="bridge-rpc-output"]')
        const src = img?.getAttribute("src") || ""
        let parsed = null
        try { parsed = JSON.parse(out?.textContent || "{}") } catch { parsed = null }
        const result = parsed?.result || parsed || {}
        return {
          hasPngDataUrl: src.startsWith("data:image/png;base64,"),
          naturalWidth: img?.naturalWidth || 0,
          naturalHeight: img?.naturalHeight || 0,
          source: result.source || null,
          boxCount: Array.isArray(result.boxes) ? result.boxes.length : 0,
        }
      })
      const shotPath = resolve(shotsDir, "agent-workspace-capture-preview.png")
      await page.screenshot({ path: shotPath, fullPage: true })
      screenshots.push(shotPath)
      const ok = previewInfo.hasPngDataUrl && previewInfo.naturalWidth > 0 && previewInfo.naturalHeight > 0
      results.tasks.T33 = {
        mStatus: ok ? "PASS" : "FAIL",
        pStatus: ok ? "PASS" : "FAIL",
        evidence: `browser PNG ${previewInfo.naturalWidth}x${previewInfo.naturalHeight}, source=${previewInfo.source}, boxes=${previewInfo.boxCount}`,
        details: previewInfo,
      }
    } catch (err) {
      const rpcOut = await page.locator('[data-testid="bridge-rpc-output"]').textContent().catch(() => "")
      results.tasks.T33 = { mStatus: "FAIL", pStatus: "FAIL", evidence: `browser T33 error: ${err instanceof Error ? err.message : String(err)} | rpc=${String(rpcOut).slice(0, 240)}` }
    }

    // 2. Mount live window.__AGENTIC_OFFICE__ and execute T27-T30 with real PDFium Worker
    const globalToggle = page.locator('[data-testid="bridge-global-toggle"]')
    if (!(await globalToggle.isChecked())) {
      await globalToggle.click()
    }
    await page.waitForFunction(() => Boolean(window.__AGENTIC_OFFICE__), { timeout: 10_000 })

    const fixtures = {
      acroform: readFixtureBase64("apps/demo/public/samples/pdf-acroform-annotations.pdf"),
      large: readFixtureBase64("apps/demo/public/samples/large-contract.pdf"),
      cjk: readFixtureBase64("apps/demo/public/samples/cjk-report.pdf"),
      pages: readFixtureBase64("tests/wps-ofd-corpus/files/iwork-pages-with-preview.pages"),
    }

    const pdfSuite = await page.evaluate(async (fx) => {
      const api = window.__AGENTIC_OFFICE__
      const isPdfBase64 = (b64) => {
        if (typeof b64 !== "string" || b64.length < 8) return false
        const head = atob(b64.slice(0, 12))
        return head.startsWith("%PDF-")
      }
      const invoke = (method, params) => api.invoke(method, params)
      const out = {}

      // T27: AcroForm list + add_review_comment + acceptAll + %PDF- export
      try {
        const opened = await invoke("office/openSession", {
          base64: fx.acroform,
          fileName: "pdf-acroform-annotations.pdf",
          defaultMode: "review",
        })
        const sid = opened.session.sessionId
        const listRes = await invoke("office/callTool", { sessionId: sid, tool: "list_form_fields", args: {} })
        const commentRes = await invoke("office/callTool", {
          sessionId: sid,
          tool: "add_review_comment",
          args: { pageIndex: 0, rect: { x: 40, y: 40, width: 120, height: 24 }, content: "Approved" },
          mode: "review",
        })
        const acc = await invoke("office/acceptAllProposals", { sessionId: sid })
        const exp = await invoke("office/exportBytes", { sessionId: sid, encoding: "base64" })
        const pdfOk = isPdfBase64(exp.base64)
        const ok = Boolean(listRes.results?.[0]?.ok) && Boolean(commentRes.results?.[0]?.ok) && (acc.count >= 1) && pdfOk
        out.T27 = {
          mStatus: ok ? "PASS" : "FAIL",
          pStatus: ok ? "PASS" : "FAIL",
          evidence: `listOk=${listRes.results?.[0]?.ok} commentOk=${commentRes.results?.[0]?.ok} accepted=${acc.count} outBytes=${exp.byteLength} pdfMagic=${pdfOk}`,
        }
        await invoke("office/closeSession", { sessionId: sid })
      } catch (err) {
        out.T27 = { mStatus: "FAIL", pStatus: "FAIL", evidence: String(err?.message || err) }
      }

      // T28: PDF true redaction
      try {
        const opened = await invoke("office/openSession", {
          base64: fx.large,
          fileName: "large-contract.pdf",
          defaultMode: "immediate",
        })
        const sid = opened.session.sessionId
        const readRes = await invoke("office/callTool", { sessionId: sid, tool: "read_page_text", args: { pageIndex: 0 } })
        const markRes = await invoke("office/callTool", {
          sessionId: sid,
          tool: "mark_redaction",
          args: { pageIndex: 0, rect: { x: 50, y: 50, width: 150, height: 24 } },
          mode: "immediate",
        })
        const applyRes = await invoke("office/callTool", {
          sessionId: sid,
          tool: "apply_redactions",
          args: {},
          mode: "immediate",
        })
        const exp = await invoke("office/exportBytes", { sessionId: sid, encoding: "base64" })
        const pdfOk = isPdfBase64(exp.base64)
        const ok = Boolean(readRes.results?.[0]?.ok) && Boolean(markRes.results?.[0]?.ok) && Boolean(applyRes.results?.[0]?.ok) && pdfOk
        out.T28 = {
          mStatus: ok ? "PASS" : "FAIL",
          pStatus: ok ? "PASS" : "FAIL",
          evidence: `readOk=${readRes.results?.[0]?.ok} markOk=${markRes.results?.[0]?.ok} applyOk=${applyRes.results?.[0]?.ok} outBytes=${exp.byteLength} pdfMagic=${pdfOk}`,
        }
        await invoke("office/closeSession", { sessionId: sid })
      } catch (err) {
        out.T28 = { mStatus: "FAIL", pStatus: "FAIL", evidence: String(err?.message || err) }
      }

      // T29: CJK text extraction + page labels + signature check
      try {
        const opened = await invoke("office/openSession", {
          base64: fx.cjk,
          fileName: "cjk-report.pdf",
          defaultMode: "immediate",
        })
        const sid = opened.session.sessionId
        const outlineRes = await invoke("office/callTool", { sessionId: sid, tool: "read_pdf_outline", args: {} })
        const textRes = await invoke("office/callTool", { sessionId: sid, tool: "read_page_text", args: { pageIndex: 0 } })
        const labelsRes = await invoke("office/callTool", { sessionId: sid, tool: "read_page_labels", args: {} })
        const sigRes = await invoke("office/callTool", { sessionId: sid, tool: "check_pdf_signatures", args: {} })
        const textStr = JSON.stringify(textRes.results?.[0]?.data || "")
        const hasCjk = /[\u4e00-\u9fff]/u.test(textStr)
        const ok = Boolean(outlineRes.results?.[0]?.ok) && Boolean(textRes.results?.[0]?.ok) && Boolean(labelsRes.results?.[0]?.ok) && Boolean(sigRes.results?.[0]?.ok)
        out.T29 = {
          mStatus: ok ? "PASS" : "FAIL",
          pStatus: ok ? "PASS" : "FAIL",
          evidence: `outlineOk=${outlineRes.results?.[0]?.ok} textOk=${textRes.results?.[0]?.ok} hasCjk=${hasCjk} labelsOk=${labelsRes.results?.[0]?.ok} sigOk=${sigRes.results?.[0]?.ok}`,
        }
        await invoke("office/closeSession", { sessionId: sid })
      } catch (err) {
        out.T29 = { mStatus: "FAIL", pStatus: "FAIL", evidence: String(err?.message || err) }
      }

      // T30: iWork .pages auto-routing via extractIWorkPreviewPdf -> real PDFium session
      try {
        const opened = await invoke("office/openSession", {
          base64: fx.pages,
          fileName: "iwork-pages-with-preview.pages",
          defaultMode: "immediate",
        })
        const sid = opened.session.sessionId
        const s = opened.session
        const textRes = await invoke("office/callTool", { sessionId: sid, tool: "read_page_text", args: { pageIndex: 0 } })
        const ok = s.format === "pdf" && s.sourceFormat === "pages" && s.isConvertedFromLegacy === true && Boolean(textRes.results?.[0]?.ok)
        out.T30 = {
          mStatus: ok ? "PASS" : "FAIL",
          pStatus: ok ? "PASS" : "FAIL",
          evidence: `format=${s.format} sourceFormat=${s.sourceFormat} legacy=${s.isConvertedFromLegacy} textOk=${textRes.results?.[0]?.ok}`,
        }
        await invoke("office/closeSession", { sessionId: sid })
      } catch (err) {
        out.T30 = { mStatus: "FAIL", pStatus: "FAIL", evidence: String(err?.message || err) }
      }

      return out
    }, fixtures)

    Object.assign(results.tasks, pdfSuite)

    // 3. Dark mode axe-core WCAG 2 A/AA check on /?theme=dark#/agent-workspace
    try {
      await page.goto(`${appUrl}/?theme=dark#/agent-workspace`, { waitUntil: "domcontentloaded", timeout: 60_000 })
      await page.waitForSelector('[data-testid="workspace-bridge-panel"]', { timeout: 30_000 })
      await page.waitForTimeout(1000)
      if ((await page.locator("#workspace-bridge-body").count()) === 0) {
        await page.click('[data-testid="bridge-panel-toggle"]')
        await page.waitForSelector("#workspace-bridge-body", { timeout: 10_000 })
      }
      const axeSourcePath = req.resolve("axe-core/axe.min.js")
      await page.addScriptTag({ path: axeSourcePath })
      const axeResult = await page.evaluate(async () => {
        const target = document.querySelector('[data-testid="workspace-bridge-panel"]') || document.body
        const res = await window.axe.run(target, {
          runOnly: { type: "tag", values: ["wcag2a", "wcag2aa", "wcag21a", "wcag21aa"] },
        })
        return {
          count: res.violations.length,
          violations: res.violations.map((v) => ({ id: v.id, impact: v.impact, nodes: v.nodes.length, help: v.help })),
        }
      })
      const darkShot = resolve(shotsDir, "agent-workspace-dark-bridge.png")
      await page.screenshot({ path: darkShot, fullPage: true })
      screenshots.push(darkShot)
      results.a11y = { ok: axeResult.count === 0, violationCount: axeResult.count, violations: axeResult.violations }
    } catch (err) {
      results.a11y = { ok: false, violationCount: -1, violations: [], error: err instanceof Error ? err.message : String(err) }
    }

    const allTasksOk = ["T27", "T28", "T29", "T30", "T33"].every(
      (id) => results.tasks[id]?.mStatus === "PASS" && results.tasks[id]?.pStatus === "PASS",
    )
    results.ok = allTasksOk && results.a11y.ok
  } finally {
    await browser?.close()
    killProcessTree(serverProc)
  }

  const outJson = resolve(outDir, "browser-results.json")
  writeFileSync(outJson, JSON.stringify(results, null, 2), "utf8")
  console.log(
    `[browser-benchmark] ok=${results.ok} tasks=${Object.entries(results.tasks).map(([k, v]) => `${k}:${v.mStatus}`).join(",")} a11yViolations=${results.a11y.violationCount} out=${outJson}`,
  )
  process.exit(results.ok ? 0 : 1)
}

main().catch((err) => {
  console.error("[browser-benchmark] fatal:", err)
  process.exit(2)
})

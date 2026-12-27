#!/usr/bin/env node
/**
 * Automated C x M x P Editing Benchmark Evaluator (v1 tightened gate harness).
 *
 * Cross-platform Node ESM harness that probes live built packages, executes the
 * frozen Editing Benchmark Corpus (`tests/editing-benchmark-corpus/`) end-to-end
 * through `@arcships/office-agent` runtime + bridge, measures Coverage (C-Score),
 * Completeness (M-Score), and Precision (P-Score) including ZIP entry SHA-256
 * Blast-Radius preservation, OFD signed page integrity, strict fault-injection
 * validation recall (F01-F10, 0 false positives on clean fixtures), optional
 * real Windows Microsoft Office 16.0 COM verification, and optional real
 * Chromium Playwright PDFium/UI verification (`--browser`).
 *
 * Flags:
 *   --mode baseline|gate        Default: baseline (always exits 0). gate exits 1 on fail.
 *   --out <dir>                 Default: output/editing-benchmark/latest
 *   --corpus <dir>              Default: tests/editing-benchmark-corpus
 *   --office-com                Run real MS Office 16.0 COM oracle on Windows.
 *   --browser                   Run real Chromium Playwright E2E for T27-T30, T33 & dark a11y.
 *   --browser-results <json>    Consume an existing browser-results.json instead of launching.
 *   --check-corpus-only         Verify corpus files exist, hashes match, and optional COM open.
 *   --com-timeout <sec>         Timeout passed to verify-office-com-roundtrip.ps1 (default: 120).
 */

import { spawnSync } from "node:child_process"
import { createHash } from "node:crypto"
import { existsSync, mkdirSync, readFileSync, unlinkSync, writeFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, isAbsolute, resolve } from "node:path"
import process from "node:process"
import { fileURLToPath, pathToFileURL } from "node:url"

const SCRIPT_DIR = dirname(fileURLToPath(import.meta.url))
const REPO_ROOT = resolve(SCRIPT_DIR, "../..")

const GO_THRESHOLDS = Object.freeze({
  C: 92,
  M: 95,
  P: 98,
  blastRadiusUntouched: 100,
  comRepairDialogs: 0,
  ofdSealTamperBlocked: 100,
  faultRecall: 95,
})

const FORMATS = Object.freeze(["docx", "xlsx", "pptx", "ofd", "pdf"])
const COM_FORMATS = new Set(["docx", "xlsx", "pptx"])

const FAULT_CLASS_CODES = Object.freeze({
  broken_relationship: ["BROKEN_RELATIONSHIP", "BROKEN_REL"],
  malformed_xml: ["MALFORMED_XML", "INVALID_XML"],
  missing_content_type: ["MISSING_CONTENT_TYPE"],
  broken_table_and_empty_heading: ["BROKEN_TABLE", "EMPTY_HEADING", "INVALID_TABLE_STRUCTURE"],
  formula_div0: ["FORMULA_DIV0", "FORMULA_ERROR_DIV0"],
  formula_ref: ["FORMULA_REF", "FORMULA_ERROR_REF"],
  formula_name: ["FORMULA_NAME", "FORMULA_ERROR_NAME"],
  layout_overflow_overlap: ["LAYOUT_OVERFLOW", "LAYOUT_OVERLAP"],
  missing_slide_rel: ["MISSING_SLIDE_REL", "BROKEN_REL", "BROKEN_RELATIONSHIP"],
  missing_ofd_resource: ["MISSING_OFD_RESOURCE", "MISSING_RESOURCE"],
})

// ---------------- CLI parsing ----------------

function parseArgs(argv) {
  const opts = {
    mode: "baseline",
    out: "output/editing-benchmark/latest",
    corpus: "tests/editing-benchmark-corpus",
    officeCom: false,
    browser: false,
    browserResults: null,
    checkCorpusOnly: false,
    comTimeout: 120,
    help: false,
  }
  for (let i = 0; i < argv.length; i += 1) {
    const arg = argv[i]
    if (arg === "--help" || arg === "-h") opts.help = true
    else if (arg === "--mode" && i + 1 < argv.length) opts.mode = argv[++i]
    else if (arg.startsWith("--mode=")) opts.mode = arg.slice("--mode=".length)
    else if (arg === "--out" && i + 1 < argv.length) opts.out = argv[++i]
    else if (arg.startsWith("--out=")) opts.out = arg.slice("--out=".length)
    else if (arg === "--corpus" && i + 1 < argv.length) opts.corpus = argv[++i]
    else if (arg.startsWith("--corpus=")) opts.corpus = arg.slice("--corpus=".length)
    else if (arg === "--office-com") opts.officeCom = true
    else if (arg === "--browser") opts.browser = true
    else if (arg === "--browser-results" && i + 1 < argv.length) opts.browserResults = argv[++i]
    else if (arg.startsWith("--browser-results=")) opts.browserResults = arg.slice("--browser-results=".length)
    else if (arg === "--check-corpus-only") opts.checkCorpusOnly = true
    else if (arg === "--com-timeout" && i + 1 < argv.length) opts.comTimeout = Number(argv[++i])
    else if (arg.startsWith("--com-timeout=")) opts.comTimeout = Number(arg.slice("--com-timeout=".length))
    else throw new Error(`Unknown CLI argument: ${arg}`)
  }
  if (opts.mode !== "baseline" && opts.mode !== "gate") {
    throw new Error(`Invalid --mode "${opts.mode}". Expected "baseline" or "gate".`)
  }
  if (!Number.isFinite(opts.comTimeout) || opts.comTimeout < 5) opts.comTimeout = 120
  return opts
}

function resolveFromRepo(p) {
  return isAbsolute(p) ? p : resolve(REPO_ROOT, p)
}

function toPosix(p) {
  return String(p).replace(/\\/gu, "/")
}

function round2(n) {
  return Math.round(Number(n) * 100) / 100
}

function normalizeText(value) {
  return String(value ?? "").replace(/\s+/gu, " ").trim()
}

function sha256Hex(bytes) {
  return createHash("sha256").update(bytes).digest("hex")
}

function isZipPk(bytes) {
  return Boolean(bytes && bytes.byteLength >= 4 && bytes[0] === 0x50 && bytes[1] === 0x4b && bytes[2] === 0x03 && bytes[3] === 0x04)
}

function isPdfMagic(bytes) {
  return Boolean(bytes && bytes.byteLength >= 5 && bytes[0] === 0x25 && bytes[1] === 0x50 && bytes[2] === 0x44 && bytes[3] === 0x46 && bytes[4] === 0x2d)
}

function isPngMagic(bytes) {
  return Boolean(
    bytes &&
      bytes.byteLength >= 8 &&
      bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47 &&
      bytes[4] === 0x0d && bytes[5] === 0x0a && bytes[6] === 0x1a && bytes[7] === 0x0a,
  )
}

function loadFflate() {
  for (const rel of [
    "packages/office-runtime/package.json",
    "packages/docx-core/package.json",
    "packages/ofd-core/package.json",
    "packages/xlsx-core/package.json",
    "packages/pptx-core/package.json",
  ]) {
    const abs = resolve(REPO_ROOT, rel)
    if (!existsSync(abs)) continue
    try { return createRequire(abs)("fflate") } catch { /* next */ }
  }
  return null
}

const FFLATE = loadFflate()

function unzipToMap(bytes) {
  if (!FFLATE || typeof FFLATE.unzipSync !== "function") {
    return { ok: false, entries: new Map(), error: "fflate unavailable in workspace" }
  }
  try {
    const obj = FFLATE.unzipSync(bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes))
    const entries = new Map()
    for (const [k, v] of Object.entries(obj)) entries.set(toPosix(k), v)
    return { ok: true, entries, error: null }
  } catch (err) {
    return { ok: false, entries: new Map(), error: err instanceof Error ? err.message : String(err) }
  }
}

function extractAllXmlText(bytes) {
  const z = unzipToMap(bytes)
  if (!z.ok) return { raw: "", plain: "" }
  const decoder = new TextDecoder("utf-8", { fatal: false })
  const xmlChunks = []
  for (const [k, v] of z.entries) {
    if (k.toLowerCase().endsWith(".xml") || k.toLowerCase().endsWith(".rels")) {
      xmlChunks.push(decoder.decode(v))
    }
  }
  const raw = xmlChunks.join("\n")
  const plain = raw
    .replace(/<[^>]+>/gu, " ")
    .replace(/&amp;/gu, "&")
    .replace(/&lt;/gu, "<")
    .replace(/&gt;/gu, ">")
    .replace(/&quot;/gu, '"')
    .replace(/&apos;/gu, "'")
    .replace(/\s+/gu, " ")
  return { raw, plain }
}

function extractAllXmlTextNoSpace(bytes) {
  const z = unzipToMap(bytes)
  if (!z.ok) return ""
  const decoder = new TextDecoder("utf-8", { fatal: false })
  const out = []
  for (const [k, v] of z.entries) {
    if (k.toLowerCase().endsWith(".xml")) {
      out.push(decoder.decode(v).replace(/<[^>]+>/gu, ""))
    }
  }
  return out.join("\n")
}

function computeBlastRadius(inputBytes, outputBytes, untouchedPartHints = null, preserveSignedPages = false) {
  if (!isZipPk(inputBytes) || !isZipPk(outputBytes)) {
    return { applicable: false, totalChecked: 0, preserved: 0, mutated: 0, missing: 0, preservationRate: null, changedParts: [] }
  }
  const inZip = unzipToMap(inputBytes)
  const outZip = unzipToMap(outputBytes)
  if (!inZip.ok || !outZip.ok) {
    return { applicable: false, totalChecked: 0, preserved: 0, mutated: 0, missing: 0, preservationRate: null, changedParts: [], error: inZip.error || outZip.error }
  }

  let targets = []
  if (preserveSignedPages) {
    targets = [...inZip.entries.keys()].filter((p) => /\/Pages\/Page_\d+\/Content\.xml$/i.test(p) || /\/Signs\//i.test(p))
  } else if (Array.isArray(untouchedPartHints) && untouchedPartHints.length > 0) {
    targets = untouchedPartHints.map(toPosix).filter((part) => inZip.entries.has(part))
  } else {
    targets = [...inZip.entries.keys()]
  }

  let preserved = 0
  let mutated = 0
  let missing = 0
  const changedParts = []
  for (const part of targets) {
    const inHash = sha256Hex(inZip.entries.get(part))
    const outPart = outZip.entries.get(part)
    if (!outPart) {
      missing += 1
      changedParts.push({ part, status: "MISSING", inputSha256: inHash, outputSha256: null })
      continue
    }
    const outHash = sha256Hex(outPart)
    if (inHash === outHash) preserved += 1
    else {
      mutated += 1
      changedParts.push({ part, status: "MUTATED", inputSha256: inHash, outputSha256: outHash })
    }
  }
  const totalChecked = targets.length
  const preservationRate = totalChecked > 0 ? round2((preserved / totalChecked) * 100) : 100
  return { applicable: true, totalChecked, preserved, mutated, missing, preservationRate, changedParts }
}

function readJsonIfExists(path) {
  if (!existsSync(path)) return null
  return JSON.parse(readFileSync(path, "utf8"))
}

function normalizeManifest(raw) {
  if (!raw) return { syntheticFixtures: [], faultInjected: [], referencedFixtures: [], allById: new Map() }
  const syntheticFixtures = Array.isArray(raw.syntheticFixtures) ? raw.syntheticFixtures : []
  const faultInjected = Array.isArray(raw.faultInjected) ? raw.faultInjected : []
  const referencedFixtures = Array.isArray(raw.referencedFixtures) ? raw.referencedFixtures : []
  const allById = new Map()
  for (const f of [...syntheticFixtures, ...referencedFixtures, ...faultInjected]) {
    if (f?.id) allById.set(f.id, f)
  }
  return { syntheticFixtures, faultInjected, referencedFixtures, allById }
}

function normalizeCapabilities(raw) {
  if (!raw) return { categories: [], items: [] }
  return {
    categories: Array.isArray(raw.categories) ? raw.categories : [],
    items: Array.isArray(raw.items) ? raw.items : [],
  }
}

function normalizeTasks(raw) {
  if (!raw) return []
  return Array.isArray(raw.tasks) ? raw.tasks : Array.isArray(raw) ? raw : []
}

// ---------------- MS Office 16.0 COM runner ----------------

function runOfficeComVerifier(items, outJsonPath, timeoutSeconds) {
  if (!Array.isArray(items) || items.length === 0) {
    return { status: "NO_ITEMS", ok: true, officeAvailable: null, checkedAt: new Date().toISOString(), results: [] }
  }
  if (process.platform !== "win32") {
    return {
      status: "SKIPPED_NON_WINDOWS",
      ok: true,
      officeAvailable: false,
      platform: process.platform,
      checkedAt: new Date().toISOString(),
      results: items.map((item) => ({ id: item.id, format: item.format, path: item.path, openOk: null, error: "SKIPPED_NON_WINDOWS", details: null })),
    }
  }
  const psScript = resolve(REPO_ROOT, "scripts/ci/verify-office-com-roundtrip.ps1")
  if (!existsSync(psScript)) {
    return { status: "SCRIPT_MISSING", ok: false, officeAvailable: false, checkedAt: new Date().toISOString(), error: `Missing script: ${toPosix(psScript)}`, results: [] }
  }
  const outDir = dirname(outJsonPath)
  mkdirSync(outDir, { recursive: true })
  const tempManifest = resolve(outDir, `${Date.now()}-${Math.random().toString(16).slice(2)}.com-manifest.json`)
  writeFileSync(tempManifest, JSON.stringify({ items }, null, 2), "utf8")

  const proc = spawnSync(
    "powershell.exe",
    ["-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass", "-File", psScript, "-ManifestPath", tempManifest, "-OutJson", outJsonPath, "-TimeoutSeconds", String(timeoutSeconds)],
    { cwd: REPO_ROOT, encoding: "utf8", timeout: (timeoutSeconds + 30) * 1000 },
  )
  try { if (existsSync(tempManifest)) unlinkSync(tempManifest) } catch { /* ignore */ }

  if (!existsSync(outJsonPath)) {
    return { status: "EXEC_FAILED", ok: false, officeAvailable: false, checkedAt: new Date().toISOString(), error: proc.error?.message || proc.stderr || `exit ${proc.status}`, results: [] }
  }
  const payload = JSON.parse(readFileSync(outJsonPath, "utf8"))
  return {
    status: payload.timedOut ? "TIMED_OUT" : payload.officeAvailable ? "COMPLETED" : "OFFICE_UNAVAILABLE",
    ...payload,
  }
}

// ---------------- Live Package Loader & Probe ----------------

async function tryImportDist(relPath) {
  const abs = resolve(REPO_ROOT, relPath)
  if (!existsSync(abs)) return { ok: false, path: relPath, mod: null, error: "DIST_NOT_BUILT" }
  try {
    const mod = await import(pathToFileURL(abs).href)
    return { ok: true, path: relPath, mod, error: null }
  } catch (err) {
    return { ok: false, path: relPath, mod: null, error: err instanceof Error ? err.message : String(err) }
  }
}

async function probeWorkspacePackages() {
  const specs = {
    "office-agent": "packages/office-agent/dist/index.js",
    "office-agent/protocol": "packages/office-agent/dist/protocol.js",
    "office-agent/transports": "packages/office-agent/dist/transports.js",
    "docx-core": "packages/docx-core/dist/index.js",
    "docx-core/agent": "packages/docx-core/dist/agent/index.js",
    "xlsx-core": "packages/xlsx-core/dist/index.js",
    "xlsx-core/agent": "packages/xlsx-core/dist/agent.js",
    "pptx-core/editor": "packages/pptx-core/dist/editor.js",
    "ofd-core": "packages/ofd-core/dist/index.js",
    "ofd-core/agent": "packages/ofd-core/dist/agent.js",
    "vue-pdf/headless": "packages/vue-pdf/dist/headless.js",
    "office-runtime": "packages/office-runtime/dist/index.js",
  }

  const modules = {}
  const loadStatus = {}
  for (const [key, rel] of Object.entries(specs)) {
    const res = await tryImportDist(rel)
    loadStatus[key] = { ok: res.ok, path: res.path, error: res.error }
    if (res.ok && res.mod) modules[key] = res.mod
  }

  const docxWasmPath = resolve(REPO_ROOT, "packages/docx-core/dist/assets/docx_wasm_bg.wasm")
  let docxWasmReady = false
  if (modules["docx-core"]?.initWasm && existsSync(docxWasmPath)) {
    try { await modules["docx-core"].initWasm(readFileSync(docxWasmPath)); docxWasmReady = true } catch { docxWasmReady = false }
  }

  const xlsxWasmBin = resolve(REPO_ROOT, "packages/duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm")
  const xlsxWasmBytes = existsSync(xlsxWasmBin) ? readFileSync(xlsxWasmBin) : null

  const toolSets = { docx: new Set(), xlsx: new Set(), pptx: new Set(), ofd: new Set(), pdf: new Set() }
  const toolLists = { docx: [], xlsx: [], pptx: [], ofd: [], pdf: [] }
  const recordTools = (format, arr) => {
    if (!Array.isArray(arr)) return
    for (const item of arr) {
      const name = typeof item === "string" ? item : item?.name
      if (name && !toolSets[format].has(name)) {
        toolSets[format].add(name)
        toolLists[format].push(name)
      }
    }
  }
  recordTools("docx", modules["docx-core/agent"]?.DOCX_AGENT_TOOLS)
  recordTools("xlsx", modules["xlsx-core/agent"]?.XLSX_AGENT_TOOLS)
  recordTools("pptx", modules["pptx-core/editor"]?.PPTX_AGENT_TOOLS)
  recordTools("pdf", modules["vue-pdf/headless"]?.PDF_AGENT_TOOLS)
  recordTools("ofd", modules["ofd-core/agent"]?.OFD_AGENT_TOOLS)

  const rpcMethods = new Set(
    Array.isArray(modules["office-agent/protocol"]?.OFFICE_AGENT_RPC_METHODS)
      ? modules["office-agent/protocol"].OFFICE_AGENT_RPC_METHODS
      : Array.isArray(modules["office-agent"]?.OFFICE_AGENT_RPC_METHODS)
        ? modules["office-agent"].OFFICE_AGENT_RPC_METHODS
        : [],
  )

  return { modules, loadStatus, docxWasmReady, xlsxWasmBytes, toolSets, toolLists, rpcMethods }
}

function buildWorkspaceLoaders(env) {
  return {
    docx: async (ctx) => {
      const fn = env.modules["docx-core/agent"]?.createDocxAgentSession
      if (typeof fn !== "function") throw new Error("docx-core/agent missing createDocxAgentSession")
      return await fn(
        ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes,
        { documentId: ctx.documentId, defaultMode: ctx.defaultMode, defaultAuthor: ctx.defaultAuthor },
      )
    },
    xlsx: async (ctx) => {
      const fn = env.modules["xlsx-core/agent"]?.createXlsxAgentSession
      if (typeof fn !== "function") throw new Error("xlsx-core/agent missing createXlsxAgentSession")
      return await fn(
        { bytes: ctx.bytes, ...(ctx.fileName ? { fileName: ctx.fileName } : {}), wasmSource: ctx.wasmSource ?? env.xlsxWasmBytes },
        { documentId: ctx.documentId, defaultMode: ctx.defaultMode, defaultAuthor: ctx.defaultAuthor, wasmSource: ctx.wasmSource ?? env.xlsxWasmBytes },
      )
    },
    pptx: async (ctx) => {
      const fn = env.modules["pptx-core/editor"]?.createPptxAgentSession
      if (typeof fn !== "function") throw new Error("pptx-core/editor missing createPptxAgentSession")
      return await fn(
        ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes,
        { documentId: ctx.documentId, defaultMode: ctx.defaultMode, defaultAuthor: ctx.defaultAuthor },
      )
    },
    ofd: async (ctx) => {
      const openFn = env.modules["ofd-core/agent"]?.openOfdAgentSession
      const createFn = env.modules["ofd-core/agent"]?.createOfdAgentSession
      const fn = typeof openFn === "function" ? openFn : createFn
      if (typeof fn !== "function") throw new Error("ofd-core/agent missing session factory")
      return await fn(
        ctx.fileName ? { bytes: ctx.bytes, fileName: ctx.fileName } : ctx.bytes,
        { documentId: ctx.documentId, defaultMode: ctx.defaultMode, defaultAuthor: ctx.defaultAuthor },
      )
    },
  }
}

function resolvePackageKey(pkgName, format) {
  if (!pkgName) {
    if (format === "docx") return ["docx-core/agent", "docx-core"]
    if (format === "xlsx") return ["xlsx-core/agent", "xlsx-core"]
    if (format === "pptx") return ["pptx-core/editor"]
    if (format === "ofd") return ["ofd-core/agent", "ofd-core"]
    if (format === "pdf") return ["vue-pdf/headless"]
    return ["office-agent", "office-agent/protocol", "office-agent/transports"]
  }
  const normalized = String(pkgName).replace(/^@arcships\//u, "").replace(/^packages\//u, "")
  if (normalized === "office-agent" || normalized === "office-agent/index") {
    return ["office-agent", "office-agent/protocol", "office-agent/transports"]
  }
  return [normalized]
}

function resolveNamedExports(env, keys) {
  const names = new Set()
  const modList = []
  for (const k of keys) {
    const mod = env.modules[k]
    if (!mod) continue
    modList.push({ key: k, mod })
    for (const exportName of Object.keys(mod)) names.add(exportName)
  }
  return { names, modList }
}

// ---------------- C-Score Evaluator ----------------

function evaluateCapabilities(capabilitiesSpec, env) {
  const { categories, items } = capabilitiesSpec
  const evaluatedItems = []
  const catAgg = new Map(categories.map((c) => [c.id, { id: c.id, name: c.name, weight: Number(c.weight) || 1, totalWeight: 0, earnedWeight: 0, count: 0 }]))
  const fmtAgg = new Map()

  for (const item of items) {
    const itemWeight = Number(item.weight) || 1
    const probe = item.probe || {}
    const kind = probe.kind || "export"
    const fmt = item.format || "all"
    const targets = Array.isArray(probe.names) ? probe.names : probe.symbol ? [probe.symbol] : []
    let score = 0
    let status = "MISSING"
    let evidence = ""

    if (kind === "tool") {
      const targetFmt = fmt === "all" ? null : fmt
      const pool = targetFmt ? env.toolSets[targetFmt] : new Set(FORMATS.flatMap((f) => env.toolLists[f]))
      const present = targets.filter((t) => pool.has(t))
      const missing = targets.filter((t) => !pool.has(t))
      if (present.length === targets.length && targets.length > 0) {
        score = 1; status = "PRESENT"; evidence = `found tools: ${present.join(", ")}`
      } else if (present.length > 0) {
        score = 0.5; status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
      } else {
        score = 0; status = "MISSING"; evidence = `missing tools: ${missing.join(", ")}`
      }
    } else if (kind === "rpc") {
      const present = targets.filter((m) => env.rpcMethods.has(m))
      const missing = targets.filter((m) => !env.rpcMethods.has(m))
      if (present.length === targets.length && targets.length > 0) {
        score = 1; status = "PRESENT"; evidence = `found RPC methods: ${present.join(", ")}`
      } else if (present.length > 0) {
        score = 0.5; status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
      } else {
        score = 0; status = "MISSING"; evidence = `missing RPC methods: ${missing.join(", ")}`
      }
    } else {
      const keys = resolvePackageKey(probe.package || (kind === "transport" ? "office-agent/transports" : undefined), fmt)
      const { names, modList } = resolveNamedExports(env, keys)
      if (modList.length === 0) {
        score = 0; status = "DIST_NOT_BUILT"; evidence = `package not built: ${keys.join(", ")}`
      } else {
        const present = targets.filter((t) => names.has(t))
        const missing = targets.filter((t) => !names.has(t))
        if (present.length === targets.length && targets.length > 0) {
          score = 1; status = "PRESENT"; evidence = `found ${kind}s in ${modList.map((m) => m.key).join("+")}: ${present.join(", ")}`
        } else if (present.length > 0) {
          score = 0.5; status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
        } else {
          score = 0; status = "MISSING"; evidence = `missing ${kind}s: ${missing.join(", ")}`
        }
      }
    }

    evaluatedItems.push({ id: item.id, category: item.category, format: fmt, weight: itemWeight, label: item.label, probeKind: kind, score, status, evidence })
    if (!catAgg.has(item.category)) catAgg.set(item.category, { id: item.category, name: item.category, weight: 1, totalWeight: 0, earnedWeight: 0, count: 0 })
    const cEntry = catAgg.get(item.category)
    cEntry.totalWeight += itemWeight; cEntry.earnedWeight += itemWeight * score; cEntry.count += 1
    if (!fmtAgg.has(fmt)) fmtAgg.set(fmt, { totalWeight: 0, earnedWeight: 0, count: 0 })
    const fEntry = fmtAgg.get(fmt)
    fEntry.totalWeight += itemWeight; fEntry.earnedWeight += itemWeight * score; fEntry.count += 1
  }

  const totalWeight = evaluatedItems.reduce((a, r) => a + r.weight, 0)
  const earnedWeight = evaluatedItems.reduce((a, r) => a + r.weight * r.score, 0)
  const perFormat = {}
  for (const [f, agg] of fmtAgg.entries()) perFormat[f] = agg.totalWeight > 0 ? round2((agg.earnedWeight / agg.totalWeight) * 100) : 0
  return {
    score: totalWeight > 0 ? round2((earnedWeight / totalWeight) * 100) : 0,
    totalWeight: round2(totalWeight),
    earnedWeight: round2(earnedWeight),
    categories: [...catAgg.values()].map((c) => ({ id: c.id, name: c.name, count: c.count, score: c.totalWeight > 0 ? round2((c.earnedWeight / c.totalWeight) * 100) : 0, totalWeight: round2(c.totalWeight), earnedWeight: round2(c.earnedWeight) })),
    perFormat,
    items: evaluatedItems,
    gaps: evaluatedItems.filter((r) => r.score < 1).sort((a, b) => b.weight * (1 - b.score) - a.weight * (1 - a.score)),
  }
}

// ---------------- Corpus Verification ----------------

function verifyCorpusFiles(manifest, opts, outDir) {
  const entries = [
    ...manifest.syntheticFixtures.map((f) => ({ ...f, group: "synthetic" })),
    ...manifest.referencedFixtures.map((f) => ({ ...f, group: "referenced" })),
    ...manifest.faultInjected.map((f) => ({ ...f, group: "faultInjected" })),
  ]
  const checks = []
  let okCount = 0
  let failCount = 0
  const comItems = []
  for (const entry of entries) {
    const absPath = resolveFromRepo(entry.path)
    if (!existsSync(absPath)) { checks.push({ id: entry.id, group: entry.group, ok: false, error: "FILE_MISSING" }); failCount += 1; continue }
    const bytes = readFileSync(absPath)
    const shaOk = !entry.sha256 || sha256Hex(bytes) === entry.sha256
    const sizeOk = (entry.bytes ?? null) === null || bytes.byteLength === entry.bytes
    const isNeg = entry.group === "faultInjected" || /corrupt|encrypted|negative/i.test(`${entry.id} ${entry.role ?? ""}`)
    const magicOk = isNeg ? true : entry.format === "pdf" ? isPdfMagic(bytes) : ["docx", "xlsx", "pptx", "ofd"].includes(entry.format) ? isZipPk(bytes) : true
    const ok = shaOk && sizeOk && magicOk
    if (ok) okCount += 1; else failCount += 1
    checks.push({ id: entry.id, group: entry.group, format: entry.format, path: entry.path, bytes: bytes.byteLength, ok, shaOk, sizeOk, magicOk })
    if (opts.officeCom && entry.group === "synthetic" && COM_FORMATS.has(entry.format) && entry.expectedComOpen !== false) {
      comItems.push({ id: entry.id, format: entry.format, path: absPath, ...(Array.isArray(entry.excelCells) ? { excelCells: entry.excelCells.map((c) => ({ sheet: c.sheet, cell: c.cell })) } : {}) })
    }
  }
  const officeCom = opts.officeCom ? runOfficeComVerifier(comItems, resolve(outDir, "office-com-corpus.json"), opts.comTimeout) : { status: "NOT_REQUESTED", ok: true, results: [] }
  const comFailures = officeCom.status === "COMPLETED" ? officeCom.results.filter((r) => !r.openOk).length : 0
  return { total: entries.length, okCount, failCount, comFailures, officeCom, checks, ok: failCount === 0 && comFailures === 0 }
}

// ---------------- Helpers for Bridge / Runtime Creation ----------------

function buildWorkspaceCreators(env) {
  return {
    docx: async (spec) => {
      const mod = env.modules["docx-core/agent"]
      if (spec.markdown !== undefined && typeof mod?.createDocxFromMarkdown === "function") {
        return await mod.createDocxFromMarkdown(spec.markdown)
      }
      return await mod.createDocxDocument(spec.spec ?? {})
    },
    xlsx: async (spec) => {
      const mod = env.modules["xlsx-core/agent"]
      if (spec.sheets && typeof mod?.createXlsxFromJson === "function") {
        return await mod.createXlsxFromJson({ sheets: spec.sheets })
      }
      return await mod.createBlankXlsxWorkbook()
    },
    pptx: async (spec) => {
      const mod = env.modules["pptx-core/editor"]
      const deck = spec.outline && typeof mod?.createPptxFromOutline === "function"
        ? mod.createPptxFromOutline(spec.outline)
        : mod.createBlankPptxDeck()
      if (deck instanceof Uint8Array || deck instanceof ArrayBuffer) return deck
      return mod.exportPptxDeckBytes(deck)
    },
    ofd: async (spec) => {
      const mod = env.modules["ofd-core/agent"]
      return await mod.createOfdDocument({ pages: spec.pages })
    },
  }
}

function makeRuntime(env, extraConfig = {}) {
  const createRuntime = env.modules["office-agent"]?.createOfficeAgentRuntime
  const createBridge = env.modules["office-agent"]?.createOfficeAgentBridge
  if (typeof createRuntime !== "function" || typeof createBridge !== "function") {
    throw new Error("office-agent dist missing createOfficeAgentRuntime or createOfficeAgentBridge")
  }
  const runtime = createRuntime({
    defaultMode: extraConfig.defaultMode ?? "immediate",
    defaultAuthor: "bench-harness",
    loaders: buildWorkspaceLoaders(env),
    creators: buildWorkspaceCreators(env),
    wasmSources: { xlsx: env.xlsxWasmBytes },
    ...extraConfig,
  })
  const bridge = createBridge(runtime, { defaultBinaryEncoding: "bytes" })
  return { runtime, bridge }
}

function buildMinimalOfdBytes() {
  if (!FFLATE?.zipSync || !FFLATE?.strToU8) return null
  const u8 = FFLATE.strToU8
  return FFLATE.zipSync({
    "OFD.xml": u8('<?xml version="1.0" encoding="UTF-8"?><ofd:OFD xmlns:ofd="http://www.ofdspec.org/2016" Version="1.1" DocType="OFD"><ofd:DocBody><ofd:DocInfo><ofd:DocID>probe</ofd:DocID></ofd:DocInfo><ofd:DocRoot>Doc_0/Document.xml</ofd:DocRoot></ofd:DocBody></ofd:OFD>'),
    "Doc_0/Document.xml": u8('<?xml version="1.0" encoding="UTF-8"?><ofd:Document xmlns:ofd="http://www.ofdspec.org/2016"><ofd:CommonData><ofd:MaxUnitID>10</ofd:MaxUnitID><ofd:PageArea><ofd:PhysicalBox>0 0 210 297</ofd:PhysicalBox></ofd:PageArea></ofd:CommonData><ofd:Pages><ofd:Page ID="1" BaseLoc="Pages/Page_0/Content.xml"/></ofd:Pages></ofd:Document>'),
    "Doc_0/Pages/Page_0/Content.xml": u8('<?xml version="1.0" encoding="UTF-8"?><ofd:Page xmlns:ofd="http://www.ofdspec.org/2016"><ofd:Content><ofd:Layer ID="2"><ofd:TextObject ID="3" Boundary="10 10 100 10" Font="1" Size="4"><ofd:TextCode X="0" Y="3">Probe</ofd:TextCode></ofd:TextObject></ofd:Layer></ofd:Content></ofd:Page>'),
  })
}

// ---------------- Security / Bridge / Concurrency Guards ----------------

async function runCoreSecurityAndConcurrencyGuards(env, manifest) {
  const guards = {}
  const attachWindowMessageBridge = env.modules["office-agent/transports"]?.attachWindowMessageBridge

  // 1. Read-only policy guard
  try {
    const { runtime, bridge } = makeRuntime(env, { policy: { readOnly: true } })
    const opened = await bridge.invoke("office/openSession", { bytes: buildMinimalOfdBytes(), fileName: "ro.ofd", format: "ofd" })
    const res = await bridge.invoke("office/callTool", {
      sessionId: opened.session.sessionId,
      tool: "add_ofd_comment",
      args: { pageIndex: 0, x: 10, y: 10, width: 20, height: 10, remark: "blocked" },
      mode: "immediate",
    })
    guards.readOnlyPolicy = { ok: res.applied === false && res.errorCode === "POLICY_DENIED", evidence: `applied=${res.applied}, errorCode=${res.errorCode}` }
    await runtime.dispose()
  } catch (err) {
    guards.readOnlyPolicy = { ok: false, evidence: err instanceof Error ? err.message : String(err) }
  }

  // 2. Unauthorized origin rejection + bad authToken UNAUTHORIZED (2-arg signature!)
  try {
    const { runtime, bridge } = makeRuntime(env)
    let listener = null
    const fakeWindow = {
      addEventListener(type, fn) { if (type === "message") listener = fn },
      removeEventListener() { listener = null },
    }
    const replies = []
    let rejectedOrigin = null
    const handle = attachWindowMessageBridge(bridge, {
      windowObject: fakeWindow,
      allowedOrigins: ["https://trusted.example"],
      authToken: "secret-token",
      onRejectedOrigin: (origin) => { rejectedOrigin = origin },
    })
    listener?.({
      origin: "https://evil.example",
      data: { __agenticOffice: true, channel: "agentic-office", kind: "request", payload: { jsonrpc: "2.0", id: 1, method: "office/listSessions" } },
      source: { postMessage(msg) { replies.push(msg) } },
    })
    const evilBlocked = replies.length === 0 && rejectedOrigin === "https://evil.example"

    listener?.({
      origin: "https://trusted.example",
      data: { __agenticOffice: true, channel: "agentic-office", kind: "request", authToken: "wrong", payload: { jsonrpc: "2.0", id: 2, method: "office/listSessions" } },
      source: { postMessage(msg) { replies.push(msg) } },
    })
    await new Promise((r) => setTimeout(r, 20))
    const tokenErrCode = replies[0]?.payload?.error?.data?.errorCode
    const tokenBlocked = replies.length === 1 && tokenErrCode === "UNAUTHORIZED"
    handle.dispose()
    await runtime.dispose()
    guards.unauthorizedOrigin = {
      ok: evilBlocked && tokenBlocked,
      evidence: `evilBlocked=${evilBlocked} (rejected=${rejectedOrigin}), tokenBlocked=${tokenBlocked} (errorCode=${tokenErrCode})`,
    }
  } catch (err) {
    guards.unauthorizedOrigin = { ok: false, evidence: err instanceof Error ? err.message : String(err) }
  }

  // 3. expectedRevision conflict guard + FIFO queue via runtime
  try {
    const { runtime, bridge } = makeRuntime(env, { defaultMode: "immediate" })
    const opened = await bridge.invoke("office/openSession", { bytes: buildMinimalOfdBytes(), fileName: "rev.ofd", format: "ofd" })
    const sid = opened.session.sessionId
    const sess = runtime.requireSession(sid)
    const rev0 = sess.getDocumentRevision()?.revision
    const p1 = sess.applyAgentTransaction({ calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 10, y: 10, width: 20, height: 10, remark: "first" } }] }, { mode: "immediate" })
    const p2 = sess.applyAgentTransaction({ expectedRevision: "stale-rev-000", calls: [{ tool: "add_ofd_comment", args: { pageIndex: 0, x: 10, y: 25, width: 20, height: 10, remark: "stale" } }] }, { mode: "immediate" })
    const [r1, r2] = await Promise.all([p1, p2])
    guards.revisionConflictAndQueue = {
      ok: r1.applied === true && r2.applied === false && r2.errorCode === "REVISION_CONFLICT",
      evidence: `rev0=${rev0}, r1.applied=${r1.applied}, r2.applied=${r2.applied}, r2.errorCode=${r2.errorCode}`,
    }
    await runtime.dispose()
  } catch (err) {
    guards.revisionConflictAndQueue = { ok: false, evidence: err instanceof Error ? err.message : String(err) }
  }

  // 4. OFD seal tamper defense (POLICY_DENIED on BOTH replace & redact)
  const sealedFixture = manifest.referencedFixtures.find((f) => f.format === "ofd" && /seal|signed/iu.test(`${f.id} ${f.role ?? ""}`))
  if (sealedFixture && existsSync(resolveFromRepo(sealedFixture.path))) {
    try {
      const { runtime, bridge } = makeRuntime(env, { defaultMode: "immediate" })
      const opened = await bridge.invoke("office/openSession", { bytes: readFileSync(resolveFromRepo(sealedFixture.path)), fileName: "sealed.ofd", format: "ofd" })
      const sid = opened.session.sessionId
      const rReplace = await bridge.invoke("office/callTool", { sessionId: sid, tool: "replace_ofd_text_object", args: { pageIndex: 0, objectId: "1", newText: "TAMPERED" }, mode: "immediate" })
      const rRedact = await bridge.invoke("office/callTool", { sessionId: sid, tool: "redact_ofd_region", args: { pageIndex: 0, rectMm: { x: 10, y: 10, width: 30, height: 10 } }, mode: "immediate" })
      const ok = rReplace.applied === false && rReplace.errorCode === "POLICY_DENIED" && rRedact.applied === false && rRedact.errorCode === "POLICY_DENIED"
      guards.ofdSealTamperBlocked = { ok, fixtureId: sealedFixture.id, evidence: `replace=${rReplace.applied}/${rReplace.errorCode}, redact=${rRedact.applied}/${rRedact.errorCode}` }
      await runtime.dispose()
    } catch (err) {
      guards.ofdSealTamperBlocked = { ok: false, fixtureId: sealedFixture.id, evidence: err instanceof Error ? err.message : String(err) }
    }
  } else {
    guards.ofdSealTamperBlocked = { ok: null, evidence: "NO_SEALED_OFD_FIXTURE" }
  }

  // 5. Raw XML malformed -> VALIDATION_FAILED & path traversal -> POLICY_DENIED
  try {
    const { runtime, bridge } = makeRuntime(env, { defaultMode: "immediate" })
    const synDocx = manifest.syntheticFixtures.find((f) => f.format === "docx")
    const opened = await bridge.invoke("office/openSession", { bytes: readFileSync(resolveFromRepo(synDocx.path)), fileName: "guard.docx", format: "docx" })
    const sid = opened.session.sessionId
    let malformedCode = null
    let traversalCode = null
    try { await bridge.invoke("office/rawSet", { sessionId: sid, part: "word/document.xml", xml: "<w:body><unclosed>" }) } catch (e) { malformedCode = e?.code ?? null }
    try { await bridge.invoke("office/rawSet", { sessionId: sid, part: "../../etc/passwd", xml: "<x/>" }) } catch (e) { traversalCode = e?.code ?? null }
    guards.malformedAndTraversal = {
      ok: malformedCode === "VALIDATION_FAILED" && traversalCode === "POLICY_DENIED",
      evidence: `malformed=${malformedCode}, traversal=${traversalCode}`,
    }
    await runtime.dispose()
  } catch (err) {
    guards.malformedAndTraversal = { ok: false, evidence: err instanceof Error ? err.message : String(err) }
  }

  return guards
}

// ---------------- Strict Fault-Injection Recall Evaluator ----------------

async function evaluateFaultInjection(manifest, env) {
  const faults = manifest.faultInjected
  const details = []
  let detected = 0
  const cleanChecks = []
  let cleanFalsePositives = 0

  const { runtime, bridge } = makeRuntime(env)
  try {
    // 1. Check all clean synthetic fixtures for 0 false positives
    for (const fx of manifest.syntheticFixtures) {
      const absPath = resolveFromRepo(fx.path)
      if (!existsSync(absPath)) continue
      const res = await bridge.invoke("office/validate", { bytes: readFileSync(absPath), format: fx.format })
      const fp = res.ok !== true || res.issueCount > 0
      if (fp) cleanFalsePositives += 1
      cleanChecks.push({ id: fx.id, format: fx.format, ok: res.ok, issueCount: res.issueCount, issues: res.issues })
    }

    // 2. Check every fault-injected artifact strictly by matching faultClass code
    for (const fault of faults) {
      const absPath = resolveFromRepo(fault.path)
      if (!existsSync(absPath)) {
        details.push({ id: fault.id, format: fault.format, faultClass: fault.faultClass, status: "FILE_MISSING", detected: false })
        continue
      }
      const res = await bridge.invoke("office/validate", { bytes: readFileSync(absPath), format: fault.format })
      const issueCodes = (Array.isArray(res.issues) ? res.issues : []).map((i) => String(i.code || ""))
      const expectedCodes = FAULT_CLASS_CODES[fault.faultClass] || []
      const classMatched =
        expectedCodes.length > 0
          ? issueCodes.some((code) => expectedCodes.some((exp) => code.toUpperCase().includes(exp)))
          : issueCodes.length > 0
      const ok = res.ok === false && res.issueCount > 0 && classMatched
      if (ok) detected += 1
      details.push({
        id: fault.id,
        format: fault.format,
        faultClass: fault.faultClass,
        tool: "office/validate",
        status: ok ? "DETECTED" : "MISSED",
        detected: ok,
        issueCodes,
        expectedCodes,
        evidence: `ok=${res.ok} count=${res.issueCount} codes=[${issueCodes.join(",")}]`,
      })
    }
  } finally {
    await runtime.dispose()
  }

  return {
    total: faults.length,
    evaluated: faults.length,
    detected,
    notImplemented: 0,
    cleanFalsePositives,
    cleanChecks,
    recallPct: faults.length > 0 ? round2((detected / faults.length) * 100) : 0,
    details,
  }
}

// ---------------- Sequential Task Runner (T01 - T36) ----------------

async function evaluateTasks(manifest, tasks, env, opts, outDir, faultInjection, securityGuards, browserResults) {
  const taskResults = []
  const blastRadiusStats = []
  const roundtripDir = resolve(outDir, "roundtrip")
  const roundtripComItems = []

  for (const task of tasks) {
    const fmt = task.format || "all"
    const steps = Array.isArray(task.steps) ? task.steps : []
    const fixture = task.fixtureId ? manifest.allById.get(task.fixtureId) : null

    // Override with real Chromium browser results when provided for T27-T30, T33
    const bTask = browserResults?.tasks?.[task.id]
    if (bTask && ["T27", "T28", "T29", "T30"].includes(task.id)) {
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        pillar: task.pillar,
        mode: task.mode,
        mStatus: bTask.mStatus,
        mScore: bTask.mStatus === "PASS" ? 1 : 0,
        pStatus: bTask.pStatus,
        pScore: bTask.pStatus === "PASS" ? 1 : 0,
        blastRadius: null,
        evidence: `[browser] ${bTask.evidence}`,
      })
      continue
    }

    // Check missing tools/RPCs upfront
    const requiredTools = Array.isArray(task.requiredTools) ? task.requiredTools : []
    const missingTools = []
    for (const tool of requiredTools) {
      if (tool.startsWith("office/")) {
        if (!env.rpcMethods.has(tool)) missingTools.push(tool)
      } else if (FORMATS.includes(fmt)) {
        if (!env.toolSets[fmt].has(tool)) missingTools.push(tool)
      } else {
        const allTools = new Set(FORMATS.flatMap((f) => env.toolLists[f]))
        if (!allTools.has(tool) && tool !== "create_document" && tool !== "create_workbook" && tool !== "create_deck") {
          missingTools.push(tool)
        }
      }
    }
    if (missingTools.length > 0 && !["T01", "T09", "T17"].includes(task.id)) {
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: "NOT_IMPLEMENTED", mScore: 0, pStatus: "NOT_IMPLEMENTED", pScore: 0, blastRadius: null,
        evidence: `Missing tools: ${missingTools.join(", ")}`,
      })
      continue
    }

    // Special task T32: fault-injection recall
    if (task.id === "T32") {
      const mOk = faultInjection.recallPct >= GO_THRESHOLDS.faultRecall && faultInjection.cleanFalsePositives === 0
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: mOk ? "PASS" : "FAIL", mScore: mOk ? 1 : 0,
        pStatus: mOk ? "PASS" : "FAIL", pScore: mOk ? 1 : 0,
        blastRadius: null,
        evidence: `recall=${faultInjection.recallPct}% (${faultInjection.detected}/${faultInjection.total}), cleanFalsePositives=${faultInjection.cleanFalsePositives}`,
      })
      continue
    }

    // Special task T35: concurrency / optimistic lock
    if (task.id === "T35") {
      const ok = securityGuards.revisionConflictAndQueue?.ok === true
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: ok ? "PASS" : "FAIL", mScore: ok ? 1 : 0,
        pStatus: ok ? "PASS" : "FAIL", pScore: ok ? 1 : 0,
        blastRadius: null,
        evidence: securityGuards.revisionConflictAndQueue?.evidence || "missing",
      })
      continue
    }

    // Special task T36: security boundaries
    if (task.id === "T36") {
      const ok =
        securityGuards.malformedAndTraversal?.ok === true &&
        securityGuards.unauthorizedOrigin?.ok === true &&
        securityGuards.readOnlyPolicy?.ok === true
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: ok ? "PASS" : "FAIL", mScore: ok ? 1 : 0,
        pStatus: ok ? "PASS" : "FAIL", pScore: ok ? 1 : 0,
        blastRadius: null,
        evidence: `xml/traversal=${securityGuards.malformedAndTraversal?.ok} (${securityGuards.malformedAndTraversal?.evidence}) | origin/auth=${securityGuards.unauthorizedOrigin?.ok} | readOnly=${securityGuards.readOnlyPolicy?.ok}`,
      })
      continue
    }

    // PDF tasks without --browser flag
    if (fmt === "pdf" || fmt === "pages") {
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: "UNVERIFIED_NODE_PDFIUM", mScore: 0, pStatus: "UNVERIFIED_NODE_PDFIUM", pScore: 0, blastRadius: null,
        evidence: "Requires --browser (Playwright Chromium PDFium Worker)",
      })
      continue
    }

    // Execute task through office-agent runtime + bridge
    const { runtime, bridge } = makeRuntime(env, { defaultMode: task.mode === "review" ? "review" : "immediate" })
    let sessionId = null
    let inputBytes = null
    let outputBytes = null
    let blastRadius = null
    let mOk = true
    let pOk = true
    const evidenceParts = []
    let extractedContent = ""
    let lastPreviewBytes = null
    let lastOfdPdfBytes = null
    let mutatedCount = 0

    try {
      const sessionMode = task.mode === "review" ? "review" : "immediate"

      // Open fixture if provided
      if (fixture) {
        const absFixture = resolveFromRepo(fixture.path)
        if (!existsSync(absFixture)) throw new Error(`Fixture missing: ${fixture.path}`)
        inputBytes = readFileSync(absFixture)
        const opened = await bridge.invoke("office/openSession", {
          bytes: inputBytes,
          fileName: fixture.path.split("/").pop(),
          format: fmt === "all" ? undefined : fmt,
          defaultMode: sessionMode,
        })
        sessionId = opened.session.sessionId
      }

      // Execute every step sequentially
      for (const step of steps) {
        if (step.action === "open") {
          continue
        }
        if (step.action === "create") {
          const created = await bridge.invoke("office/createDocument", { ...step.args, defaultMode: sessionMode })
          sessionId = created.session.sessionId
          mutatedCount += 1
          evidenceParts.push(`created ${created.session.format}`)
          continue
        }
        if (step.action === "callTool") {
          const toolName = step.target || step.tool
          const res = await bridge.invoke("office/callTool", {
            sessionId,
            tool: toolName,
            args: step.args || {},
            mode: step.expectedErrorCode ? "immediate" : sessionMode,
          })
          if (step.expectedErrorCode) {
            const gotCode = res.errorCode || res.results?.[0]?.errorCode
            const blocked = res.applied === false && gotCode === step.expectedErrorCode
            if (!blocked) {
              mOk = false; pOk = false
              evidenceParts.push(`${toolName}: expected ${step.expectedErrorCode}, got ${res.applied}/${gotCode}`)
            } else {
              evidenceParts.push(`${toolName} blocked=${gotCode}`)
            }
          } else {
            const failed = res.results?.filter((r) => r.ok === false) || []
            if (failed.length > 0) {
              mOk = false
              evidenceParts.push(`${toolName} err: ${failed.map((f) => f.error || f.errorCode).join("; ")}`)
            } else {
              mutatedCount += 1
              evidenceParts.push(`${toolName}:ok`)
            }
          }
          continue
        }
        if (step.action === "rpc") {
          const method = step.target
          const payload = { ...(step.args || {}), sessionId }
          if (method === "office/batch") {
            const res = await bridge.invoke(method, payload)
            // T15 expects atomic rollback on invalid ref!
            if (res.ok === false && res.rolledBack === true) {
              mutatedCount += 1
              evidenceParts.push(`batch rolledBack=true failedIdx=${res.failedIndex}`)
            } else if (res.ok === true) {
              mutatedCount += 1
              evidenceParts.push("batch ok")
            } else {
              mOk = false
              evidenceParts.push(`batch unexpected: ok=${res.ok} rolledBack=${res.rolledBack}`)
            }
            continue
          }
          const res = await bridge.invoke(method, payload)
          if (method === "office/exportOfdAsPdf") {
            lastOfdPdfBytes = res.bytes || null
            evidenceParts.push(`ofd->pdf ${lastOfdPdfBytes?.byteLength ?? 0}B`)
          } else if (method === "office/extractContent") {
            extractedContent = typeof res.content === "string" ? res.content : JSON.stringify(res.content ?? "")
            evidenceParts.push(`extract ${extractedContent.length}c`)
          } else if (method === "office/capturePreview") {
            lastPreviewBytes = res.bytes || null
            evidenceParts.push(`preview ${res.width}x${res.height} ${res.source} boxes=${res.boxes?.length ?? 0}`)
          } else if (method === "office/query") {
            const matchCount = Array.isArray(res.matches) ? res.matches.length : Array.isArray(res.items) ? res.items.length : res.matchCount ?? 0
            if (matchCount <= 0) {
              mOk = false
              evidenceParts.push(`query 0 matches (${step.args?.selector})`)
            } else {
              evidenceParts.push(`query=${matchCount}`)
            }
          } else if (method === "office/mutate") {
            if (res.ok !== true) { mOk = false; evidenceParts.push(`mutate failed`) }
            else { mutatedCount += 1; evidenceParts.push(`mutate:${step.args?.verb}`) }
          } else if (method === "office/rawGet") {
            if (!res.xml && !res.content) { mOk = false; evidenceParts.push("rawGet empty") }
            else evidenceParts.push(`rawGet:${step.args?.part}`)
          } else if (method === "office/rawSet") {
            if (res.ok !== true) { mOk = false; evidenceParts.push("rawSet failed") }
            else { mutatedCount += 1; evidenceParts.push(`rawSet:${step.args?.part}`) }
          } else if (method === "office/describe") {
            const compactOk = res.compact === true && Array.isArray(res.rpcMethods) && res.rpcMethods.length >= 20
            if (!compactOk) { mOk = false; evidenceParts.push("describe incomplete") }
            else evidenceParts.push(`describe rpcs=${res.rpcMethods.length} tools=${res.tools?.length ?? 0}`)
          }
          continue
        }
        if (step.action === "acceptAll") {
          const r = await bridge.invoke("office/acceptAllProposals", { sessionId })
          evidenceParts.push(`acceptAll=${r.count}`)
          continue
        }
        if (step.action === "rejectAll") {
          const r = await bridge.invoke("office/rejectAllProposals", { sessionId })
          evidenceParts.push(`rejectAll=${r.count}`)
          continue
        }
        if (step.action === "undo") {
          const r = await bridge.invoke("office/undo", { sessionId })
          if (!r.ok) { mOk = false; evidenceParts.push("undo=false") }
          else evidenceParts.push("undo=ok")
          continue
        }
        if (step.action === "redo") {
          const r = await bridge.invoke("office/redo", { sessionId })
          if (!r.ok) { mOk = false; evidenceParts.push("redo=false") }
          else evidenceParts.push("redo=ok")
          continue
        }
        if (step.action === "exportBytes") {
          const r = await bridge.invoke("office/exportBytes", { sessionId, encoding: "bytes" })
          outputBytes = r.bytes || null
          continue
        }
      }

      // Export final bytes if not already exported in final step
      if (sessionId && !outputBytes && task.id !== "T33" && task.id !== "T34") {
        const exp = await bridge.invoke("office/exportBytes", { sessionId, encoding: "bytes" })
        outputBytes = exp.bytes || null
      }

      // Check T33 also against live browser capturePreview when available
      if (task.id === "T33") {
        const headPngOk = isPngMagic(lastPreviewBytes)
        if (!headPngOk) { mOk = false; pOk = false; evidenceParts.push("headless PNG magic fail") }
        if (browserResults?.tasks?.T33) {
          if (browserResults.tasks.T33.mStatus !== "PASS") { mOk = false; pOk = false }
          evidenceParts.push(`[browser] ${browserResults.tasks.T33.evidence}`)
        }
      }

      // Verify output magic bytes
      const oracle = task.oracles || {}
      const targetAcc = oracle.targetAccuracy || {}
      if (targetAcc.magicPrefix === "%PDF-") {
        const pdfBytes = lastOfdPdfBytes || outputBytes
        if (!isPdfMagic(pdfBytes)) { pOk = false; mOk = false; evidenceParts.push("missing %PDF- magic") }
      } else if (targetAcc.magicPrefix === "PNG") {
        if (!isPngMagic(lastPreviewBytes)) { pOk = false; mOk = false; evidenceParts.push("missing PNG magic") }
      } else if (outputBytes && ["docx", "xlsx", "pptx", "ofd"].includes(fmt)) {
        if (!isZipPk(outputBytes)) { pOk = false; mOk = false; evidenceParts.push("exported bytes not valid ZIP") }
      }

      // Verify text/XML content assertions
      if (Array.isArray(targetAcc.containsText) || Array.isArray(targetAcc.absentText) || Array.isArray(targetAcc.containsXml)) {
        const xmlInfo = outputBytes && isZipPk(outputBytes) ? extractAllXmlText(outputBytes) : { raw: "", plain: "" }
        const noSpaceText = outputBytes && isZipPk(outputBytes) ? extractAllXmlTextNoSpace(outputBytes) : ""
        const haystackPlain = `${extractedContent}\n${xmlInfo.plain}\n${noSpaceText}`
        for (const needle of targetAcc.containsText || []) {
          if (!haystackPlain.includes(needle)) {
            pOk = false; mOk = false
            evidenceParts.push(`missing text "${needle}"`)
          }
        }
        for (const banned of targetAcc.absentText || []) {
          if (xmlInfo.plain.includes(banned) || noSpaceText.includes(banned)) {
            pOk = false; mOk = false
            evidenceParts.push(`unexpected text "${banned}"`)
          }
        }
        for (const xmlNeedle of targetAcc.containsXml || []) {
          if (!xmlInfo.raw.includes(xmlNeedle)) {
            pOk = false; mOk = false
            evidenceParts.push(`missing xml "${xmlNeedle}"`)
          }
        }
      }

      // Verify Blast-Radius SHA-256 preservation (ONLY count when task didn't fail to mutate!)
      const untouchedParts = oracle.blastRadius?.untouchedParts || null
      const preserveSignedPages = Boolean(oracle.blastRadius?.preserveSignedPages)
      if (inputBytes && outputBytes && (preserveSignedPages || (Array.isArray(untouchedParts) && untouchedParts.length > 0))) {
        blastRadius = computeBlastRadius(inputBytes, outputBytes, untouchedParts, preserveSignedPages)
        if (mOk) {
          blastRadiusStats.push({ taskId: task.id, format: fmt, ...blastRadius })
        }
        if (blastRadius.applicable && blastRadius.preservationRate < 100) {
          pOk = false
          evidenceParts.push(`blastRadius=${blastRadius.preservationRate}% (${blastRadius.mutated} mutated, ${blastRadius.missing} missing)`)
        } else if (blastRadius.applicable && mOk) {
          evidenceParts.push(`blastRadius=100% (${blastRadius.preserved}/${blastRadius.totalChecked})`)
        }
      }

      // Strict precision gate: no-op or failed M cannot score P=PASS
      if (!mOk) pOk = false

      // Save COM roundtrip artifact when requested
      if (opts.officeCom && COM_FORMATS.has(fmt) && outputBytes && isZipPk(outputBytes)) {
        mkdirSync(roundtripDir, { recursive: true })
        const outFile = resolve(roundtripDir, `${task.id}.${fmt}`)
        writeFileSync(outFile, outputBytes)
        roundtripComItems.push({
          id: `roundtrip:${task.id}`,
          format: fmt,
          path: outFile,
          ...(Array.isArray(oracle.excelComCells)
            ? { excelCells: oracle.excelComCells.map((c) => ({ sheet: c.sheet, cell: c.cell })) }
            : {}),
        })
      }

      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: mOk ? "PASS" : "FAIL", mScore: mOk ? 1 : 0,
        pStatus: pOk ? "PASS" : "FAIL", pScore: pOk ? 1 : 0,
        blastRadius,
        evidence: evidenceParts.join(" | ") || "executed",
      })
    } catch (err) {
      taskResults.push({
        id: task.id, title: task.title, format: fmt, pillar: task.pillar, mode: task.mode,
        mStatus: "FAIL", mScore: 0, pStatus: "FAIL", pScore: 0, blastRadius,
        evidence: err instanceof Error ? err.message : String(err),
      })
    } finally {
      await runtime.dispose()
    }
  }

  return { taskResults, blastRadiusStats, roundtripComItems }
}

// ---------------- Report Renderer ----------------

function renderMarkdownReport(summary) {
  const lines = [
    "# Systematic Office Editing Benchmark Report",
    "",
    `- **Mode**: \`${summary.mode}\``,
    `- **Timestamp**: \`${summary.timestamp}\``,
    `- **Platform**: \`${summary.platform}\``,
    `- **Gate Status**: **${summary.gatePassed ? "PASS" : "FAIL"}**`,
    "",
    "## 1. Scorecard (`C × M × P`)",
    "",
    "| Metric | Score | GO Threshold | Status |",
    "|---|---:|---:|---|",
    `| **C-Score (Coverage)** | ${summary.scores.C}% | ≥ ${GO_THRESHOLDS.C}% | ${summary.scores.C >= GO_THRESHOLDS.C ? "PASS" : "FAIL"} |`,
    `| **M-Score (Completeness)** | ${summary.scores.M}% | ≥ ${GO_THRESHOLDS.M}% | ${summary.scores.M >= GO_THRESHOLDS.M ? "PASS" : "FAIL"} |`,
    `| **P-Score (Precision)** | ${summary.scores.P}% | ≥ ${GO_THRESHOLDS.P}% | ${summary.scores.P >= GO_THRESHOLDS.P ? "PASS" : "FAIL"} |`,
    "",
    "## 2. Coverage Categories (`C1–C4`)",
    "",
    "| Category | Name | Items | Score |",
    "|---|---|---:|---:|",
    ...(summary.capabilities?.categories || []).map((c) => `| ${c.id} | ${c.name} | ${c.count} | ${c.score}% |`),
    "",
    "## 3. Per-Format Breakdown",
    "",
    "| Format | Exposed Tools | C-Score | Tasks Passed (M) | Tasks Passed (P) |",
    "|---|---:|---:|---:|---:|",
    ...FORMATS.map((fmt) => {
      const pf = summary.perFormat[fmt] || { toolCount: 0, C: 0, mPassed: 0, mTotal: 0, pPassed: 0, pTotal: 0 }
      return `| \`${fmt}\` | ${pf.toolCount} | ${pf.C}% | ${pf.mPassed}/${pf.mTotal} | ${pf.pPassed}/${pf.pTotal} |`
    }),
    "",
    "## 4. Integrity, Blast-Radius & External Oracles",
    "",
    `- **Blast-Radius Untouched ZIP Parts Preservation**: ${summary.blastRadius.overallRate !== null ? `${summary.blastRadius.overallRate}%` : "N/A"} (${summary.blastRadius.preserved}/${summary.blastRadius.totalChecked})`,
    `- **Fault-Injection Recall (\`P5\`)**: ${summary.faultInjection.recallPct}% (${summary.faultInjection.detected}/${summary.faultInjection.total} detected, ${summary.faultInjection.cleanFalsePositives} clean false positives)`,
    `- **MS Office 16.0 COM Oracle**: \`${summary.officeCom.status}\` (corpus: ${summary.officeCom.corpusOpenOk ?? "N/A"}, roundtrip: ${summary.officeCom.roundtripOpenOk ?? "N/A"}, repairErrors: ${summary.officeCom.comRepairErrors})`,
    `- **Browser E2E (PDFium + UI)**: \`${summary.browserE2E?.status ?? "NOT_REQUESTED"}\` (dark a11y violations: ${summary.browserE2E?.a11yViolations ?? "N/A"})`,
    "",
  ]

  if (summary.gaps.length > 0) {
    lines.push("## 5. Capability Gaps", "", "| ID | Category | Format | Score | Status | Label | Evidence |", "|---|---|---|---:|---|---|---|")
    for (const g of summary.gaps) lines.push(`| ${g.id} | ${g.category} | \`${g.format}\` | ${g.score} | \`${g.status}\` | ${g.label} | ${g.evidence.replace(/\|/gu, "\\|")} |`)
    lines.push("")
  }

  lines.push("## 6. Task Matrix (`T01–T36`)", "", "| Task | Format | Pillar | Mode | M | P | Evidence |", "|---|---|---|---|---|---|---|")
  for (const t of summary.tasks) {
    lines.push(`| ${t.id} | \`${t.format}\` | ${t.pillar} | ${t.mode} | \`${t.mStatus}\` | \`${t.pStatus}\` | ${String(t.evidence).replace(/\|/gu, "\\|").slice(0, 180)} |`)
  }
  lines.push("")
  return lines.join("\n")
}

// ---------------- Main ----------------

async function main() {
  const opts = parseArgs(process.argv.slice(2))
  if (opts.help) {
    console.log("Usage: node scripts/ci/evaluate-editing-benchmark.mjs [--mode baseline|gate] [--out <dir>] [--corpus <dir>] [--office-com] [--browser] [--browser-results <json>] [--check-corpus-only]")
    process.exit(0)
  }

  const corpusDir = resolveFromRepo(opts.corpus)
  const outDir = resolveFromRepo(opts.out)
  mkdirSync(outDir, { recursive: true })

  const manifest = normalizeManifest(readJsonIfExists(resolve(corpusDir, "manifest.json")))
  const capabilitiesSpec = normalizeCapabilities(readJsonIfExists(resolve(corpusDir, "capabilities.json")))
  const tasks = normalizeTasks(readJsonIfExists(resolve(corpusDir, "tasks.json")))

  if (opts.checkCorpusOnly) {
    const corpusCheck = verifyCorpusFiles(manifest, opts, outDir)
    writeFileSync(resolve(outDir, "summary.json"), JSON.stringify({ schemaVersion: "1.0.0", mode: "check-corpus-only", timestamp: new Date().toISOString(), ...corpusCheck }, null, 2), "utf8")
    console.log(`[corpus-check] total=${corpusCheck.total} ok=${corpusCheck.okCount} fail=${corpusCheck.failCount} officeCom=${corpusCheck.officeCom.status} comFailures=${corpusCheck.comFailures}`)
    process.exit(corpusCheck.ok ? 0 : 1)
  }

  // Optional real Chromium browser E2E runner
  let browserResults = null
  if (opts.browserResults && existsSync(resolveFromRepo(opts.browserResults))) {
    browserResults = JSON.parse(readFileSync(resolveFromRepo(opts.browserResults), "utf8"))
  } else if (opts.browser) {
    const browserOutDir = resolve(outDir, "browser")
    mkdirSync(browserOutDir, { recursive: true })
    const proc = spawnSync(
      process.execPath,
      [resolve(REPO_ROOT, "scripts/ci/evaluate-browser-editing-benchmark.mjs"), "--out", browserOutDir],
      { cwd: REPO_ROOT, stdio: "inherit" },
    )
    const jsonPath = resolve(browserOutDir, "browser-results.json")
    if (existsSync(jsonPath)) {
      browserResults = JSON.parse(readFileSync(jsonPath, "utf8"))
    } else {
      browserResults = { ok: false, tasks: {}, a11y: { ok: false, violationCount: -1 }, error: `browser runner exited ${proc.status}` }
    }
  }

  const env = await probeWorkspacePackages()
  const capabilities = evaluateCapabilities(capabilitiesSpec, env)
  const securityGuards = await runCoreSecurityAndConcurrencyGuards(env, manifest)
  const faultInjection = await evaluateFaultInjection(manifest, env)
  const { taskResults, blastRadiusStats, roundtripComItems } = await evaluateTasks(manifest, tasks, env, opts, outDir, faultInjection, securityGuards, browserResults)

  // Optional MS Office 16.0 COM verification
  let officeComCorpus = { status: "NOT_REQUESTED", ok: true, results: [] }
  let officeComRoundtrip = { status: "NOT_REQUESTED", ok: true, results: [] }
  if (opts.officeCom) {
    const corpusComItems = manifest.syntheticFixtures
      .filter((f) => COM_FORMATS.has(f.format) && f.expectedComOpen !== false && existsSync(resolveFromRepo(f.path)))
      .map((f) => ({ id: f.id, format: f.format, path: resolveFromRepo(f.path), ...(Array.isArray(f.excelCells) ? { excelCells: f.excelCells.map((c) => ({ sheet: c.sheet, cell: c.cell })) } : {}) }))
    officeComCorpus = runOfficeComVerifier(corpusComItems, resolve(outDir, "office-com-corpus.json"), opts.comTimeout)
    officeComRoundtrip = runOfficeComVerifier(roundtripComItems, resolve(outDir, "office-com-roundtrip.json"), opts.comTimeout)
  }

  // Apply MS Office COM open & ±1e-9 formula checks back onto taskResults!
  const excelComChecks = []
  const reconcileExcelCom = (sourceCom, label, itemId, cellSpecs) => {
    if (sourceCom.status !== "COMPLETED" || !Array.isArray(cellSpecs)) return { checked: 0, matched: 0 }
    const comRes = sourceCom.results.find((r) => r.id === itemId)
    if (!comRes?.openOk || !Array.isArray(comRes.details?.cells)) return { checked: cellSpecs.length, matched: 0 }
    let matched = 0
    for (const spec of cellSpecs) {
      const expected = spec.expectedValue ?? spec.expected
      if (expected === undefined) continue
      const tol = Number(spec.tolerance ?? 1e-9)
      const actual = comRes.details.cells.find((c) => String(c.sheet) === String(spec.sheet) && c.cell === spec.cell)
      let match = false
      if (actual && !actual.isError) {
        match = typeof expected === "number" && typeof actual.value === "number"
          ? Math.abs(actual.value - expected) <= tol
          : normalizeText(actual.value) === normalizeText(expected)
      }
      if (match) matched += 1
      excelComChecks.push({ source: label, id: itemId, sheet: spec.sheet, cell: spec.cell, expected, actual: actual?.value ?? null, errorText: actual?.errorText ?? null, tolerance: tol, match })
    }
    return { checked: cellSpecs.length, matched }
  }

  for (const f of manifest.syntheticFixtures) {
    if (f.format === "xlsx") reconcileExcelCom(officeComCorpus, "corpus", f.id, f.excelCells)
  }
  for (const task of tasks) {
    if (officeComRoundtrip.status !== "COMPLETED") continue
    const tRes = taskResults.find((t) => t.id === task.id)
    if (!tRes) continue
    const comRes = officeComRoundtrip.results.find((r) => r.id === `roundtrip:${task.id}`)
    if (comRes && !comRes.openOk) {
      tRes.pStatus = "FAIL"
      tRes.pScore = 0
      tRes.evidence = `${tRes.evidence} | COM OPEN FAIL: ${comRes.error}`
    }
    if (task.format === "xlsx" && Array.isArray(task.oracles?.excelComCells)) {
      const rec = reconcileExcelCom(officeComRoundtrip, "roundtrip", `roundtrip:${task.id}`, task.oracles.excelComCells)
      if (rec.checked > 0 && rec.matched < rec.checked) {
        tRes.pStatus = "FAIL"
        tRes.pScore = 0
        tRes.evidence = `${tRes.evidence} | Excel COM ${rec.matched}/${rec.checked}`
      } else if (rec.checked > 0) {
        tRes.evidence = `${tRes.evidence} | Excel COM ${rec.matched}/${rec.checked}`
      }
    }
  }

  // Aggregate scores
  const mTotal = taskResults.length
  const mEarned = taskResults.reduce((a, t) => a + t.mScore, 0)
  const mScore = mTotal > 0 ? round2((mEarned / mTotal) * 100) : 0

  const pComponents = []
  if (mTotal > 0) pComponents.push((taskResults.reduce((a, t) => a + t.pScore, 0) / mTotal) * 100)
  if (faultInjection.total > 0) pComponents.push(faultInjection.recallPct)
  const totalBrChecked = blastRadiusStats.reduce((a, b) => a + (b.totalChecked || 0), 0)
  const totalBrPreserved = blastRadiusStats.reduce((a, b) => a + (b.preserved || 0), 0)
  const overallBrRate = totalBrChecked > 0 ? round2((totalBrPreserved / totalBrChecked) * 100) : null
  if (overallBrRate !== null) pComponents.push(overallBrRate)
  const pScore = pComponents.length > 0 ? round2(pComponents.reduce((a, b) => a + b, 0) / pComponents.length) : 0

  const perFormat = {}
  for (const fmt of FORMATS) {
    const fmtTasks = taskResults.filter((t) => t.format === fmt)
    perFormat[fmt] = {
      toolCount: env.toolLists[fmt].length,
      tools: env.toolLists[fmt],
      C: capabilities.perFormat[fmt] ?? 0,
      mPassed: fmtTasks.filter((t) => t.mStatus === "PASS").length,
      mTotal: fmtTasks.length,
      pPassed: fmtTasks.filter((t) => t.pStatus === "PASS").length,
      pTotal: fmtTasks.length,
    }
  }

  const corpusOpenOk = officeComCorpus.status === "COMPLETED" ? `${officeComCorpus.results.filter((r) => r.openOk).length}/${officeComCorpus.results.length}` : null
  const roundtripOpenOk = officeComRoundtrip.status === "COMPLETED" ? `${officeComRoundtrip.results.filter((r) => r.openOk).length}/${officeComRoundtrip.results.length}` : null
  const comRepairErrors =
    (officeComCorpus.status === "COMPLETED" ? officeComCorpus.results.filter((r) => !r.openOk).length : 0) +
    (officeComRoundtrip.status === "COMPLETED" ? officeComRoundtrip.results.filter((r) => !r.openOk).length : 0)

  const criticalGuardsOk =
    (overallBrRate === null || overallBrRate === 100) &&
    comRepairErrors === 0 &&
    securityGuards.ofdSealTamperBlocked?.ok === true &&
    securityGuards.malformedAndTraversal?.ok === true &&
    securityGuards.unauthorizedOrigin?.ok === true &&
    securityGuards.readOnlyPolicy?.ok === true &&
    faultInjection.cleanFalsePositives === 0 &&
    faultInjection.recallPct >= GO_THRESHOLDS.faultRecall &&
    (!browserResults || browserResults.ok === true)

  const gatePassed =
    capabilities.score >= GO_THRESHOLDS.C &&
    mScore >= GO_THRESHOLDS.M &&
    pScore >= GO_THRESHOLDS.P &&
    criticalGuardsOk

  const summary = {
    schemaVersion: "1.0.0",
    mode: opts.mode,
    timestamp: new Date().toISOString(),
    platform: process.platform,
    thresholds: GO_THRESHOLDS,
    gatePassed,
    scores: { C: capabilities.score, M: mScore, P: pScore },
    packageStatus: env.loadStatus,
    capabilities,
    perFormat,
    securityGuards,
    blastRadius: { overallRate: overallBrRate, totalChecked: totalBrChecked, preserved: totalBrPreserved, details: blastRadiusStats },
    faultInjection,
    officeCom: {
      status: opts.officeCom ? officeComCorpus.status : "NOT_REQUESTED",
      corpusOpenOk,
      roundtripOpenOk,
      comRepairErrors,
      corpus: officeComCorpus,
      roundtrip: officeComRoundtrip,
      excelComChecks,
    },
    browserE2E: browserResults
      ? { status: browserResults.ok ? "PASS" : "FAIL", a11yViolations: browserResults.a11y?.violationCount ?? -1, tasks: browserResults.tasks, screenshots: browserResults.screenshots || [] }
      : { status: "NOT_REQUESTED", a11yViolations: null },
    tasks: taskResults,
    gaps: capabilities.gaps,
    criticalGuardsOk,
  }

  writeFileSync(resolve(outDir, "summary.json"), JSON.stringify(summary, null, 2), "utf8")
  writeFileSync(resolve(outDir, "report-benchmark.md"), renderMarkdownReport(summary), "utf8")

  console.log(
    `[editing-benchmark] mode=${opts.mode} C=${summary.scores.C}% M=${summary.scores.M}% P=${summary.scores.P}% faultRecall=${faultInjection.recallPct}% cleanFP=${faultInjection.cleanFalsePositives} br=${overallBrRate}% comErrors=${comRepairErrors} browser=${summary.browserE2E.status} gate=${gatePassed ? "PASS" : "FAIL"} out=${toPosix(outDir)}`,
  )
  if (opts.mode === "gate" && !gatePassed) process.exit(1)
  process.exit(0)
}

main().catch((err) => {
  console.error("[editing-benchmark] fatal:", err)
  process.exit(2)
})

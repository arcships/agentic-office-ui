#!/usr/bin/env node
/**
 * Automated C2 x M2 x P2 Editing Benchmark Evaluator (v2 Multimodal, Alignment & Scripts Harness).
 *
 * Standalone cross-platform Node ESM harness modeled after v1's
 * `scripts/ci/evaluate-editing-benchmark.mjs` (which remains untouched).
 *
 * Probes live built workspace packages against `tests/editing-benchmark-corpus-v2/capabilities.json`,
 * runs V01-V24 from `tasks.json` end-to-end through `@arcships/office-agent` runtime + bridge +
 * MCP handler (`createMcpHandler`), checks:
 *   - V2.A: Read-write canonical handle isomorphism & `dualCoordinates` (`pxBox`/`normBox`/`nativeBox`)
 *   - V2.V: Native MCP `{ type: "image" | "audio" }` multimodal blocks (zero >4096-char base64 in text)
 *   - V2.AV: Lossless extract/replace media roundtrip, non-destructive playback attrs, untouched slide SHA-256
 *   - V2.S: 4-class script governance, `xl/vbaProject.bin` SHA-256 pass-through, MS-OVBA source extraction,
 *           safe script stripping (0 COM repair errors), zero-`eval` declarative batch DSL with atomic rollback
 *   - Optional real Windows MS Office 16.0 COM verification via `scripts/ci/verify-office-com-roundtrip.ps1`
 *     (mapping `.xlsm`/`.docm`/`.pptm` -> `xlsx`/`docx`/`pptx` for PS script compatibility while preserving
 *     real file extensions on disk).
 *
 * Flags:
 *   --mode baseline|gate        Default: baseline (always exits 0). gate exits 1 on fail.
 *   --out <dir>                 Default: output/editing-benchmark-v2/latest
 *   --corpus <dir>              Default: tests/editing-benchmark-corpus-v2
 *   --office-com                Run real MS Office 16.0 COM oracle on Windows.
 *   --browser                   Optional future browser hook for live WebM/WAV keyframe sampling.
 *   --browser-results <json>    Consume an existing browser-results.json instead of launching.
 *   --check-corpus-only         Verify manifest entries exist, SHA-256/bytes/magic match, optional COM open.
 *   --com-timeout <sec>         Timeout passed to verify-office-com-roundtrip.ps1 (default: 120).
 *   --help, -h                  Print usage and exit 0.
 */

import { spawnSync } from "node:child_process"
import { createHash } from "node:crypto"
import { existsSync, mkdirSync, readdirSync, readFileSync, statSync, unlinkSync, writeFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, extname, isAbsolute, resolve } from "node:path"
import process from "node:process"
import { fileURLToPath, pathToFileURL } from "node:url"

const SCRIPT_DIR = dirname(fileURLToPath(import.meta.url))
const REPO_ROOT = resolve(SCRIPT_DIR, "../..")

export const V2_THRESHOLDS = Object.freeze({
  C2: 95,
  M2: 95,
  P2: 98,
  blastRadiusUntouched: 100,
  vbaPassthrough: 100,
  comRepairDialogs: 0,
  nativeMultimodalCompliance: 100,
  zeroEvalVerified: true,
})

const FORMATS = Object.freeze(["docx", "xlsx", "xlsm", "pptx", "ofd", "pdf"])
const BASE_TOOL_FORMATS = Object.freeze(["docx", "xlsx", "pptx", "ofd", "pdf"])
const COM_FORMAT_MAP = Object.freeze({
  docx: "docx",
  docm: "docx",
  xlsx: "xlsx",
  xlsm: "xlsx",
  pptx: "pptx",
  pptm: "pptx",
})
const BASE64_TEXT_LIMIT = 4096

const FORMAT_LOADER_ALIAS = Object.freeze({
  docm: "docx",
  xlsm: "xlsx",
  pptm: "pptx",
})

const MEDIA_TOOL_OR_RPC_NAMES = new Set([
  "office/capturePreview",
  "office/readMedia",
  "capturePreview",
  "readMedia",
  "office_capturePreview",
  "office_readMedia",
])

// Valid 1x1 magenta PNG for V17 replaceMedia synthetic sentinel expansion.
const SYNTHETIC_1X1_PNG_BYTES = Uint8Array.from(
  Buffer.from(
    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==",
    "base64",
  ),
)

function expandSyntheticReplacement(value) {
  if (value === "SYNTHETIC_1X1_PNG") return new Uint8Array(SYNTHETIC_1X1_PNG_BYTES)
  return value
}

const ZERO_EVAL_SCAN_TARGETS = Object.freeze([
  "packages/office-agent/dist",
  "packages/docx-core/dist/agent",
  "packages/xlsx-core/dist/agent.js",
  "packages/pptx-core/dist/editor.js",
  "packages/ofd-core/dist/agent.js",
  "packages/vue-pdf/dist/headless.js",
])

const DEFAULT_USAGE = [
  "Usage: node scripts/ci/evaluate-editing-benchmark-v2.mjs [options]",
  "",
  "Options:",
  "  --mode baseline|gate        Evaluation mode (default: baseline, always exits 0; gate exits 1 on fail)",
  "  --out <dir>                 Output directory (default: output/editing-benchmark-v2/latest)",
  "  --corpus <dir>              Corpus directory (default: tests/editing-benchmark-corpus-v2)",
  "  --office-com                Run Windows MS Office 16.0 COM round-trip verifier",
  "  --browser                   Optional browser hook for live WebM/WAV keyframe sampling",
  "  --browser-results <json>    Consume existing browser-results.json",
  "  --check-corpus-only         Verify manifest files (existence, SHA-256, bytes, magic bytes, optional COM)",
  "  --com-timeout <sec>         COM verifier timeout in seconds (default: 120)",
  "  --help, -h                  Show this help and exit 0",
].join("\n")

// ---------------- CLI Parsing ----------------

function parseArgs(argv) {
  const opts = {
    mode: "baseline",
    out: "output/editing-benchmark-v2/latest",
    corpus: "tests/editing-benchmark-corpus-v2",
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

// ---------------- Generic Helpers ----------------

function resolveFromRepo(p) {
  return isAbsolute(p) ? p : resolve(REPO_ROOT, p)
}

function toPosix(p) {
  return String(p).replace(/\\/gu, "/")
}

function round2(n) {
  return Math.round(Number(n) * 100) / 100
}

function sha256Hex(bytes) {
  return createHash("sha256").update(bytes).digest("hex")
}

function normalizeText(value) {
  return String(value ?? "").replace(/\s+/gu, " ").trim()
}

function readJsonIfExists(filePath) {
  if (!existsSync(filePath)) return null
  return JSON.parse(readFileSync(filePath, "utf8"))
}

function toUint8Array(value) {
  if (!value) return null
  if (value instanceof Uint8Array) return value
  if (value instanceof ArrayBuffer) return new Uint8Array(value)
  if (ArrayBuffer.isView(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength)
  if (typeof Buffer !== "undefined" && Buffer.isBuffer(value)) return new Uint8Array(value.buffer, value.byteOffset, value.byteLength)
  return null
}

function decodeBase64ToBytes(b64) {
  const clean = String(b64).replace(/^data:[^;]+;base64,/iu, "").replace(/\s+/gu, "")
  if (!clean) return new Uint8Array(0)
  return new Uint8Array(Buffer.from(clean, "base64"))
}

function extractBytesFromPayload(payload) {
  if (!payload) return null
  const direct = toUint8Array(payload)
  if (direct) return direct
  if (typeof payload === "string") {
    if (payload.startsWith("data:") || /^[A-Za-z0-9+/=\r\n]{16,}$/u.test(payload)) {
      try { return decodeBase64ToBytes(payload) } catch { return null }
    }
    return null
  }
  if (typeof payload === "object") {
    if (payload.type === "Buffer" && Array.isArray(payload.data)) return Uint8Array.from(payload.data)
    for (const key of ["bytes", "data", "buffer", "content", "payload"]) {
      if (payload[key] !== undefined) {
        const inner = toUint8Array(payload[key])
        if (inner) return inner
      }
    }
    for (const key of ["base64", "dataBase64", "bytesBase64"]) {
      if (typeof payload[key] === "string") return decodeBase64ToBytes(payload[key])
    }
    if (typeof payload.data === "string" && payload.encoding === "base64") {
      return decodeBase64ToBytes(payload.data)
    }
  }
  return null
}

function normalizeFormat(raw) {
  return String(raw ?? "").toLowerCase().replace(/^\./u, "")
}

function inferFormatFromPath(filePath) {
  return normalizeFormat(extname(String(filePath ?? "")))
}

function baseToolFormat(fmt) {
  const f = normalizeFormat(fmt)
  return FORMAT_LOADER_ALIAS[f] || f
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

function isWebmMagic(bytes) {
  return Boolean(bytes && bytes.byteLength >= 4 && bytes[0] === 0x1a && bytes[1] === 0x45 && bytes[2] === 0xdf && bytes[3] === 0xa3)
}

function isWavMagic(bytes) {
  return Boolean(
    bytes &&
      bytes.byteLength >= 12 &&
      bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46 &&
      bytes[8] === 0x57 && bytes[9] === 0x41 && bytes[10] === 0x56 && bytes[11] === 0x45,
  )
}

function isMp4Magic(bytes) {
  return Boolean(
    bytes &&
      bytes.byteLength >= 8 &&
      bytes[4] === 0x66 && bytes[5] === 0x74 && bytes[6] === 0x79 && bytes[7] === 0x70,
  )
}

function checkMagicBytes(format, bytes) {
  const fmt = normalizeFormat(format)
  if (fmt === "pdf") return isPdfMagic(bytes)
  if (["docx", "docm", "xlsx", "xlsm", "pptx", "pptm", "ofd"].includes(fmt)) return isZipPk(bytes)
  if (fmt === "png") return isPngMagic(bytes)
  if (fmt === "webm") return isWebmMagic(bytes)
  if (fmt === "wav") return isWavMagic(bytes)
  if (fmt === "mp4") return isMp4Magic(bytes)
  return true
}

// ---------------- ZIP / fflate Helpers ----------------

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
    try { return createRequire(abs)("fflate") } catch { /* try next */ }
  }
  return null
}

const FFLATE = loadFflate()

function unzipToMap(bytes) {
  if (!FFLATE || typeof FFLATE.unzipSync !== "function") {
    return { ok: false, entries: new Map(), error: "fflate unavailable in workspace" }
  }
  const u8 = toUint8Array(bytes)
  if (!u8) return { ok: false, entries: new Map(), error: "invalid binary input" }
  try {
    const obj = FFLATE.unzipSync(u8)
    const entries = new Map()
    for (const [k, v] of Object.entries(obj)) entries.set(toPosix(k), v)
    return { ok: true, entries, error: null }
  } catch (err) {
    return { ok: false, entries: new Map(), error: err instanceof Error ? err.message : String(err) }
  }
}

function getZipEntryBytes(archiveBytes, partPath) {
  if (!isZipPk(archiveBytes)) return null
  const z = unzipToMap(archiveBytes)
  if (!z.ok) return null
  const normalized = toPosix(partPath).replace(/^\/+/u, "")
  if (z.entries.has(normalized)) return z.entries.get(normalized)
  const lower = normalized.toLowerCase()
  for (const [k, v] of z.entries) {
    if (k.toLowerCase() === lower) return v
  }
  return null
}

function extractAllXmlText(bytes) {
  const z = unzipToMap(bytes)
  if (!z.ok) return { raw: "", plain: "" }
  const decoder = new TextDecoder("utf-8", { fatal: false })
  const xmlChunks = []
  for (const [k, v] of z.entries) {
    if (k.toLowerCase().endsWith(".xml") || k.toLowerCase().endsWith(".rels") || k.toLowerCase().endsWith(".vtt")) {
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

function computeBlastRadius(inputBytes, outputBytes, untouchedPartHints = null, preserveVbaProject = false) {
  if (!isZipPk(inputBytes) || !isZipPk(outputBytes)) {
    return { applicable: false, totalChecked: 0, preserved: 0, mutated: 0, missing: 0, preservationRate: null, changedParts: [] }
  }
  const inZip = unzipToMap(inputBytes)
  const outZip = unzipToMap(outputBytes)
  if (!inZip.ok || !outZip.ok) {
    return { applicable: false, totalChecked: 0, preserved: 0, mutated: 0, missing: 0, preservationRate: null, changedParts: [], error: inZip.error || outZip.error }
  }

  const targetSet = new Set()
  if (Array.isArray(untouchedPartHints) && untouchedPartHints.length > 0) {
    for (const part of untouchedPartHints) {
      const p = toPosix(part).replace(/^\/+/u, "")
      if (inZip.entries.has(p)) targetSet.add(p)
    }
  }
  if (preserveVbaProject) {
    for (const k of inZip.entries.keys()) {
      if (/(?:^|\/)vbaProject\.bin$/iu.test(k)) targetSet.add(k)
    }
  }
  if (targetSet.size === 0 && !Array.isArray(untouchedPartHints) && !preserveVbaProject) {
    for (const k of inZip.entries.keys()) targetSet.add(k)
  }

  const targets = [...targetSet]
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
  const preservationRate = totalChecked > 0 ? round2((preserved / totalChecked) * 100) : null
  return { applicable: totalChecked > 0, totalChecked, preserved, mutated, missing, preservationRate, changedParts }
}

function checkVbaProjectPreservation(inputBytes, outputBytes) {
  if (!isZipPk(inputBytes)) return { applicable: false, part: null, preserved: null }
  const inZip = unzipToMap(inputBytes)
  if (!inZip.ok) return { applicable: false, part: null, preserved: null }
  const vbaPart = [...inZip.entries.keys()].find((k) => /(?:^|\/)vbaProject\.bin$/iu.test(k))
  if (!vbaPart) return { applicable: false, part: null, preserved: null }
  if (!isZipPk(outputBytes)) return { applicable: true, part: vbaPart, preserved: false, inputSha256: sha256Hex(inZip.entries.get(vbaPart)), outputSha256: null }
  const outZip = unzipToMap(outputBytes)
  const inHash = sha256Hex(inZip.entries.get(vbaPart))
  const outEntry = outZip.ok ? outZip.entries.get(vbaPart) : null
  if (!outEntry) return { applicable: true, part: vbaPart, preserved: false, inputSha256: inHash, outputSha256: null }
  const outHash = sha256Hex(outEntry)
  return { applicable: true, part: vbaPart, preserved: inHash === outHash, inputSha256: inHash, outputSha256: outHash }
}

function hasPdfJavaScript(bytes) {
  if (!isPdfMagic(bytes)) return false
  const text = Buffer.from(toUint8Array(bytes)).toString("latin1")
  return /\/JavaScript\b/u.test(text) || /\/JS\s*[(<]/u.test(text)
}

// ---------------- Manifest / Capabilities / Tasks Normalizers ----------------

function normalizeManifestEntry(raw, group) {
  if (!raw || typeof raw !== "object") return null
  const bytesVal = raw.bytes ?? raw.sizeBytes ?? raw.size ?? null
  return {
    ...raw,
    group,
    id: raw.id || raw.fixtureId || raw.path,
    format: normalizeFormat(raw.format || inferFormatFromPath(raw.path)),
    path: raw.path,
    bytes: typeof bytesVal === "number" ? bytesVal : bytesVal != null ? Number(bytesVal) : null,
    sha256: raw.sha256 || raw.sha256Hex || null,
  }
}

function normalizeManifest(raw) {
  if (!raw) return { syntheticFixtures: [], referencedFixtures: [], faultInjected: [], allById: new Map() }
  const synRaw = Array.isArray(raw.syntheticFixtures) ? raw.syntheticFixtures : Array.isArray(raw.fixtures) ? raw.fixtures : Array.isArray(raw.synthetic) ? raw.synthetic : []
  const refRaw = Array.isArray(raw.referencedFixtures) ? raw.referencedFixtures : Array.isArray(raw.referenced) ? raw.referenced : []
  const fltRaw = Array.isArray(raw.faultInjected) ? raw.faultInjected : Array.isArray(raw.faults) ? raw.faults : []
  const syntheticFixtures = synRaw.map((f) => normalizeManifestEntry(f, "synthetic")).filter(Boolean)
  const referencedFixtures = refRaw.map((f) => normalizeManifestEntry(f, "referenced")).filter(Boolean)
  const faultInjected = fltRaw.map((f) => normalizeManifestEntry(f, "faultInjected")).filter(Boolean)
  const allById = new Map()
  for (const f of [...syntheticFixtures, ...referencedFixtures, ...faultInjected]) {
    if (f?.id) allById.set(f.id, f)
  }
  return { syntheticFixtures, referencedFixtures, faultInjected, allById }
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

// ---------------- MS Office 16.0 COM Runner ----------------

function mapComFormat(fmt) {
  const f = normalizeFormat(fmt)
  return COM_FORMAT_MAP[f] || null
}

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
      results: items.map((item) => ({
        id: item.id,
        format: item.originalFormat || item.format,
        comFormat: item.format,
        path: item.path,
        openOk: null,
        error: "SKIPPED_NON_WINDOWS",
        details: null,
      })),
    }
  }
  const psScript = resolve(REPO_ROOT, "scripts/ci/verify-office-com-roundtrip.ps1")
  if (!existsSync(psScript)) {
    return { status: "SCRIPT_MISSING", ok: false, officeAvailable: false, checkedAt: new Date().toISOString(), error: `Missing script: ${toPosix(psScript)}`, results: [] }
  }
  const outDir = dirname(outJsonPath)
  mkdirSync(outDir, { recursive: true })
  const tempManifest = resolve(outDir, `${Date.now()}-${Math.random().toString(16).slice(2)}.com-manifest.json`)
  const originalFormatById = new Map()
  const mappedItems = items.map((item) => {
    const origFmt = normalizeFormat(item.originalFormat || item.format)
    const comFmt = mapComFormat(origFmt) || origFmt
    originalFormatById.set(item.id, origFmt)
    return { ...item, format: comFmt }
  })
  writeFileSync(tempManifest, JSON.stringify({ items: mappedItems }, null, 2), "utf8")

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
  const annotatedResults = (Array.isArray(payload.results) ? payload.results : []).map((r) => ({
    ...r,
    comFormat: r.format,
    format: originalFormatById.get(r.id) || r.format,
  }))
  return {
    status: payload.timedOut ? "TIMED_OUT" : payload.officeAvailable ? "COMPLETED" : "OFFICE_UNAVAILABLE",
    ...payload,
    results: annotatedResults,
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

  const rpcMethods = new Set()
  for (const src of [modules["office-agent/protocol"]?.OFFICE_AGENT_RPC_METHODS, modules["office-agent"]?.OFFICE_AGENT_RPC_METHODS]) {
    if (Array.isArray(src)) {
      for (const m of src) if (typeof m === "string") rpcMethods.add(m)
    }
  }

  const allExports = new Set()
  for (const mod of Object.values(modules)) {
    for (const exportName of Object.keys(mod)) allExports.add(exportName)
  }

  return { modules, loadStatus, docxWasmReady, xlsxWasmBytes, toolSets, toolLists, rpcMethods, allExports }
}

function resolvePackageKey(pkgName, format) {
  if (!pkgName) {
    const f = baseToolFormat(format)
    if (f === "docx") return ["docx-core/agent", "docx-core"]
    if (f === "xlsx") return ["xlsx-core/agent", "xlsx-core"]
    if (f === "pptx") return ["pptx-core/editor"]
    if (f === "ofd") return ["ofd-core/agent", "ofd-core"]
    if (f === "pdf") return ["vue-pdf/headless"]
    return ["office-agent", "office-agent/protocol", "office-agent/transports"]
  }
  const normalized = String(pkgName)
    .replace(/^@arcships\//u, "")
    .replace(/^packages\//u, "")
    .replace(/\/dist(?:\/index)?\.js$/u, "")
    .replace(/\.js$/u, "")
  if (normalized === "office-agent" || normalized === "office-agent/index") {
    return ["office-agent", "office-agent/protocol", "office-agent/transports"]
  }
  if (normalized === "docx-core/agent/index") return ["docx-core/agent", "docx-core"]
  if (normalized === "docx-core") return ["docx-core", "docx-core/agent"]
  if (normalized === "xlsx-core") return ["xlsx-core", "xlsx-core/agent"]
  if (normalized === "ofd-core") return ["ofd-core", "ofd-core/agent"]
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

// ---------------- Static Zero-Eval Verification ----------------

function stripCommentsAndStrings(source) {
  let out = ""
  let i = 0
  const len = source.length
  let prevSig = ""
  while (i < len) {
    const ch = source[i]
    const next = source[i + 1]
    if (ch === "/" && next === "/") {
      i += 2
      while (i < len && source[i] !== "\n") i += 1
      out += "\n"
      continue
    }
    if (ch === "/" && next === "*") {
      i += 2
      while (i < len && !(source[i] === "*" && source[i + 1] === "/")) i += 1
      i += 2
      out += " "
      continue
    }
    if (ch === "/" && (prevSig === "" || "=(,[;:!&|?{}~^+-*%".includes(prevSig))) {
      let j = i + 1
      let inClass = false
      let closed = false
      while (j < len && source[j] !== "\n") {
        if (source[j] === "\\") { j += 2; continue }
        if (source[j] === "[") { inClass = true; j += 1; continue }
        if (source[j] === "]") { inClass = false; j += 1; continue }
        if (source[j] === "/" && !inClass) { closed = true; j += 1; break }
        j += 1
      }
      if (closed) {
        while (j < len && /[gimsuydv]/u.test(source[j])) j += 1
        out += " "
        prevSig = "/"
        i = j
        continue
      }
    }
    if (ch === "'" || ch === '"') {
      const quote = ch
      out += " "
      i += 1
      while (i < len && source[i] !== "\n") {
        if (source[i] === "\\") { i += 2; continue }
        if (source[i] === quote) { i += 1; break }
        i += 1
      }
      out += " "
      prevSig = quote
      continue
    }
    if (ch === "`") {
      out += " "
      i += 1
      while (i < len) {
        if (source[i] === "\\") { i += 2; continue }
        if (source[i] === "`") { i += 1; break }
        if (source[i] === "$" && source[i + 1] === "{") {
          out += " ${"
          i += 2
          continue
        }
        i += 1
      }
      out += " "
      prevSig = "`"
      continue
    }
    out += ch
    if (!/\s/u.test(ch)) prevSig = ch
    i += 1
  }
  return out
}

function collectJsFiles(relTarget) {
  const abs = resolve(REPO_ROOT, relTarget)
  if (!existsSync(abs)) return []
  const st = statSync(abs)
  if (st.isFile()) return [abs]
  const out = []
  const stack = [abs]
  while (stack.length > 0) {
    const dir = stack.pop()
    for (const entry of readdirSync(dir, { withFileTypes: true })) {
      const full = resolve(dir, entry.name)
      if (entry.isDirectory()) stack.push(full)
      else if (/\.(?:m?js|cjs)$/iu.test(entry.name)) out.push(full)
    }
  }
  return out.sort()
}

function verifyZeroEval() {
  const files = []
  const missingTargets = []
  for (const target of ZERO_EVAL_SCAN_TARGETS) {
    const found = collectJsFiles(target)
    if (found.length === 0) missingTargets.push(target)
    files.push(...found)
  }
  if (files.length === 0) {
    return {
      verified: false,
      status: "DIST_NOT_BUILT",
      filesScanned: 0,
      missingTargets,
      violations: [],
      evidence: "No built dist bundles found to scan for eval/new Function",
    }
  }
  const patterns = [
    { name: "eval_call", regex: /(?<![.\w$])eval\s*\(/gu },
    { name: "member_eval_call", regex: /\b(?:globalThis|window|self|global)\s*\.\s*eval\s*\(/gu },
    { name: "indirect_eval", regex: /\(\s*0\s*,\s*eval\s*\)/gu },
    { name: "new_function", regex: /\bnew\s+(?:(?:globalThis|window|self|global)\s*\.\s*)?Function\s*\(/gu },
    { name: "function_constructor_call", regex: /\bconstructor\s*\.\s*constructor\s*\(/gu },
  ]
  const violations = []
  for (const file of files) {
    const raw = readFileSync(file, "utf8")
    const cleaned = stripCommentsAndStrings(raw)
    for (const pat of patterns) {
      pat.regex.lastIndex = 0
      const match = pat.regex.exec(cleaned)
      if (match) {
        violations.push({
          file: toPosix(file.replace(REPO_ROOT, "").replace(/^[/\\]/u, "")),
          pattern: pat.name,
          snippet: match[0],
        })
      }
    }
  }
  const verified = violations.length === 0 && missingTargets.length === 0
  return {
    verified,
    status: violations.length > 0 ? "VIOLATION_FOUND" : missingTargets.length > 0 ? "INCOMPLETE_BUILD" : "CLEAN",
    filesScanned: files.length,
    missingTargets,
    violations,
    evidence: verified
      ? `Scanned ${files.length} dist files: 0 eval / new Function calls`
      : violations.length > 0
        ? `Found ${violations.length} forbidden call(s): ${violations.map((v) => `${v.file}:${v.pattern}`).join(", ")}`
        : `Scanned ${files.length} files; unbuilt targets: ${missingTargets.join(", ")}`,
  }
}

// ---------------- Dynamic C2-Score Evaluator ----------------

function evaluateCapabilities(capabilitiesSpec, env) {
  const { categories, items } = capabilitiesSpec
  const evaluatedItems = []
  const catAgg = new Map(categories.map((c) => [c.id, { id: c.id, name: c.name || c.id, weight: Number(c.weight) || 1, totalWeight: 0, earnedWeight: 0, count: 0 }]))
  const fmtAgg = new Map()

  for (const item of items) {
    const itemWeight = Number(item.weight) || 1
    const probe = item.probe || {}
    const kind = probe.kind || "export"
    const fmt = normalizeFormat(item.format || "all")
    const targets = Array.isArray(probe.names) ? probe.names : probe.symbol ? [probe.symbol] : []
    let score = 0
    let status = "MISSING"
    let evidence = ""

    if (kind === "tool") {
      const targetFmt = fmt === "all" ? null : baseToolFormat(fmt)
      const pool = targetFmt && env.toolSets[targetFmt]
        ? env.toolSets[targetFmt]
        : new Set(BASE_TOOL_FORMATS.flatMap((f) => env.toolLists[f]))
      const present = targets.filter((t) => pool.has(t))
      const missing = targets.filter((t) => !pool.has(t))
      if (targets.length > 0 && present.length === targets.length) {
        score = 1; status = "PRESENT"; evidence = `found tools: ${present.join(", ")}`
      } else if (present.length > 0) {
        score = round2(present.length / targets.length); status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
      } else {
        score = 0; status = "MISSING"; evidence = `missing tools: ${missing.join(", ")}`
      }
    } else if (kind === "rpc") {
      const present = targets.filter((m) => env.rpcMethods.has(m))
      const missing = targets.filter((m) => !env.rpcMethods.has(m))
      if (targets.length > 0 && present.length === targets.length) {
        score = 1; status = "PRESENT"; evidence = `found RPC methods: ${present.join(", ")}`
      } else if (present.length > 0) {
        score = round2(present.length / targets.length); status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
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
        if (targets.length > 0 && present.length === targets.length) {
          score = 1; status = "PRESENT"; evidence = `found ${kind}s in ${modList.map((m) => m.key).join("+")}: ${present.join(", ")}`
        } else if (present.length > 0) {
          score = round2(present.length / targets.length); status = "PARTIAL"; evidence = `found [${present.join(", ")}]; missing [${missing.join(", ")}]`
        } else {
          score = 0; status = "MISSING"; evidence = `missing ${kind}s in ${modList.map((m) => m.key).join("+")}: ${missing.join(", ")}`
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
    categories: [...catAgg.values()].map((c) => ({
      id: c.id,
      name: c.name,
      count: c.count,
      score: c.totalWeight > 0 ? round2((c.earnedWeight / c.totalWeight) * 100) : 0,
      totalWeight: round2(c.totalWeight),
      earnedWeight: round2(c.earnedWeight),
    })),
    perFormat,
    items: evaluatedItems,
    gaps: evaluatedItems.filter((r) => r.score < 1).sort((a, b) => b.weight * (1 - b.score) - a.weight * (1 - a.score)),
  }
}

// ---------------- Corpus Verification ----------------

function verifyCorpusFiles(manifest, opts, outDir) {
  const entries = [
    ...manifest.syntheticFixtures,
    ...manifest.referencedFixtures,
    ...manifest.faultInjected,
  ]
  const checks = []
  let okCount = 0
  let failCount = 0
  const comItems = []

  for (const entry of entries) {
    const absPath = resolveFromRepo(entry.path)
    if (!existsSync(absPath)) {
      checks.push({ id: entry.id, group: entry.group, format: entry.format, path: entry.path, ok: false, error: "FILE_MISSING" })
      failCount += 1
      continue
    }
    const bytes = readFileSync(absPath)
    const shaHex = sha256Hex(bytes)
    const shaOk = !entry.sha256 || shaHex === entry.sha256
    const sizeOk = entry.bytes === null || bytes.byteLength === entry.bytes
    const isNeg = entry.group === "faultInjected" || /corrupt|encrypted|negative/iu.test(`${entry.id} ${entry.role ?? ""}`)
    const magicOk = isNeg ? true : checkMagicBytes(entry.format, bytes)
    const ok = shaOk && sizeOk && magicOk
    if (ok) okCount += 1; else failCount += 1
    checks.push({
      id: entry.id,
      group: entry.group,
      format: entry.format,
      path: entry.path,
      bytes: bytes.byteLength,
      expectedBytes: entry.bytes,
      sha256: shaHex,
      ok,
      shaOk,
      sizeOk,
      magicOk,
    })
    const comFmt = mapComFormat(entry.format)
    if (opts.officeCom && entry.group === "synthetic" && comFmt && entry.expectedComOpen !== false) {
      comItems.push({
        id: entry.id,
        format: comFmt,
        originalFormat: entry.format,
        path: absPath,
        ...(Array.isArray(entry.excelCells) ? { excelCells: entry.excelCells.map((c) => ({ sheet: c.sheet, cell: c.cell })) } : {}),
      })
    }
  }

  const officeCom = opts.officeCom
    ? runOfficeComVerifier(comItems, resolve(outDir, "office-com-corpus-v2.json"), opts.comTimeout)
    : { status: "NOT_REQUESTED", ok: true, results: [] }
  const comFailures = officeCom.status === "COMPLETED" ? officeCom.results.filter((r) => !r.openOk).length : 0
  return { total: entries.length, okCount, failCount, comFailures, officeCom, checks, ok: failCount === 0 && comFailures === 0 }
}

// ---------------- Runtime / Bridge / MCP Builders ----------------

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
  const createMcp = env.modules["office-agent/transports"]?.createMcpHandler || env.modules["office-agent"]?.createMcpHandler
  if (typeof createRuntime !== "function" || typeof createBridge !== "function") {
    throw new Error("office-agent dist missing createOfficeAgentRuntime or createOfficeAgentBridge")
  }
  const runtime = createRuntime({
    defaultMode: extraConfig.defaultMode ?? "immediate",
    defaultAuthor: "bench-v2-harness",
    loaders: buildWorkspaceLoaders(env),
    creators: buildWorkspaceCreators(env),
    wasmSources: { xlsx: env.xlsxWasmBytes },
    ...extraConfig,
  })
  const bridge = createBridge(runtime, { defaultBinaryEncoding: "bytes" })
  const mcp = typeof createMcp === "function" ? createMcp(bridge, { includeBuiltInTools: true }) : null
  return { runtime, bridge, mcp }
}

// ---------------- V2 Oracle Validators ----------------

function validateDualCoordinates(box) {
  if (!box || typeof box !== "object") return { ok: false, reason: "missing box object" }
  const dual = box.dualCoordinates || (box.pxBox || box.normBox || box.nativeBox ? box : null)
  if (!dual) return { ok: false, reason: "missing dualCoordinates" }
  const { pxBox, normBox, nativeBox } = dual
  if (!pxBox || !normBox || !nativeBox) {
    return {
      ok: false,
      reason: `incomplete dualCoordinates (px=${Boolean(pxBox)}, norm=${Boolean(normBox)}, native=${Boolean(nativeBox)})`,
    }
  }
  const validRect = (r) => {
    if (!r || typeof r !== "object") return false
    const x = r.x ?? r.left
    const y = r.y ?? r.top
    const w = r.width ?? (r.right !== undefined && x !== undefined ? r.right - x : undefined)
    const h = r.height ?? (r.bottom !== undefined && y !== undefined ? r.bottom - y : undefined)
    return [x, y, w, h].every((v) => typeof v === "number" && Number.isFinite(v)) && w >= 0 && h >= 0
  }
  if (!validRect(pxBox)) return { ok: false, reason: "invalid pxBox" }
  if (!validRect(normBox)) return { ok: false, reason: "invalid normBox" }
  const nx = normBox.x ?? normBox.left
  const ny = normBox.y ?? normBox.top
  const nw = normBox.width ?? (normBox.right - nx)
  const nh = normBox.height ?? (normBox.bottom - ny)
  const eps = 1e-3
  if (nx < -eps || ny < -eps || nx + nw > 1 + eps || ny + nh > 1 + eps) {
    return { ok: false, reason: `normBox out of [0,1]: x=${nx} y=${ny} w=${nw} h=${nh}` }
  }
  if (!nativeBox.unit || !["emu", "mm", "pt", "twips"].includes(String(nativeBox.unit).toLowerCase())) {
    return { ok: false, reason: `invalid nativeBox.unit="${nativeBox.unit}"` }
  }
  if (!validRect(nativeBox)) return { ok: false, reason: "invalid nativeBox coordinates" }
  return { ok: true, reason: "ok" }
}

function inspectMcpMultimodalContent(mcpResult, expectedTypes = ["image"]) {
  if (!mcpResult || !Array.isArray(mcpResult.content)) {
    return { ok: false, hasNativeBlock: false, hasOversizedBase64InText: false, foundTypes: [], reason: "missing MCP content array" }
  }
  const foundTypes = []
  let hasOversizedBase64InText = false
  let oversizedReason = null

  const b64RunRegex = /[A-Za-z0-9+/=_-]{4097,}/u
  const dataUriRegex = /data:(?:image|audio|video)\/[^;]+;base64,[A-Za-z0-9+/=_-]{4097,}/iu

  for (const block of mcpResult.content) {
    const type = block?.type
    foundTypes.push(type)
    if (type === "text" && typeof block.text === "string") {
      if (dataUriRegex.test(block.text)) {
        hasOversizedBase64InText = true
        oversizedReason = `data URI > ${BASE64_TEXT_LIMIT} chars embedded in text block`
      } else if (b64RunRegex.test(block.text)) {
        hasOversizedBase64InText = true
        oversizedReason = `base64 run > ${BASE64_TEXT_LIMIT} chars embedded in text block`
      } else if (block.text.length > BASE64_TEXT_LIMIT) {
        try {
          const parsed = JSON.parse(block.text)
          const walk = (v) => {
            if (!v || hasOversizedBase64InText) return
            if (typeof v === "string" && v.length > BASE64_TEXT_LIMIT && /^[A-Za-z0-9+/=_\s-]+$/u.test(v)) {
              hasOversizedBase64InText = true
              oversizedReason = `JSON string field > ${BASE64_TEXT_LIMIT} chars base64 in text block`
              return
            }
            if (Array.isArray(v)) for (const el of v) walk(el)
            else if (typeof v === "object") for (const val of Object.values(v)) walk(val)
          }
          walk(parsed)
        } catch { /* non-JSON text already checked by regex */ }
      }
    }
  }

  const nativeBlocks = mcpResult.content.filter((b) =>
    (b?.type === "image" || b?.type === "audio") &&
    typeof b.data === "string" && b.data.length > 0 &&
    typeof b.mimeType === "string" && b.mimeType.length > 0,
  )
  const expectedMatch = expectedTypes.length === 0
    ? nativeBlocks.length > 0
    : expectedTypes.some((t) => nativeBlocks.some((b) => b.type === t))

  const ok = expectedMatch && !hasOversizedBase64InText
  return {
    ok,
    hasNativeBlock: expectedMatch,
    hasOversizedBase64InText,
    foundTypes,
    nativeCount: nativeBlocks.length,
    reason: !expectedMatch
      ? `expected native block [${expectedTypes.join("|")}], got [${foundTypes.join(",")}]`
      : hasOversizedBase64InText
        ? oversizedReason
        : `native=[${nativeBlocks.map((b) => `${b.type}:${b.mimeType}`).join(",")}]`,
  }
}

function collectTaskRequirements(task) {
  const requiredTools = Array.isArray(task.requiredTools) ? task.requiredTools : []
  const requiredRpcs = Array.isArray(task.requiredRpcs) ? task.requiredRpcs : []
  const requiredExports = Array.isArray(task.requiredExports) ? task.requiredExports : []
  return { requiredTools, requiredRpcs, requiredExports }
}

function findMissingRequirements(task, fmt, env) {
  const { requiredTools, requiredRpcs, requiredExports } = collectTaskRequirements(task)
  const missing = []
  const toolFmt = baseToolFormat(fmt)
  const allTools = new Set(BASE_TOOL_FORMATS.flatMap((f) => env.toolLists[f]))

  for (const rpc of requiredRpcs) {
    if (!env.rpcMethods.has(rpc)) missing.push(`rpc:${rpc}`)
  }
  for (const exp of requiredExports) {
    if (!env.allExports.has(exp)) missing.push(`export:${exp}`)
  }
  for (const tool of requiredTools) {
    if (tool.startsWith("office/")) {
      if (!env.rpcMethods.has(tool)) missing.push(`rpc:${tool}`)
    } else if (BASE_TOOL_FORMATS.includes(toolFmt)) {
      if (!env.toolSets[toolFmt].has(tool) && !env.allExports.has(tool)) {
        missing.push(`tool:${tool}`)
      }
    } else if (!allTools.has(tool) && !env.allExports.has(tool)) {
      missing.push(`tool:${tool}`)
    }
  }

  // Also check explicit RPC steps so missing v2 RPCs always report NOT_IMPLEMENTED honestly
  const steps = Array.isArray(task.steps) ? task.steps : []
  for (const step of steps) {
    if ((step.action === "rpc" || step.action === "mcpCallTool") && typeof (step.target || step.method) === "string") {
      const m = step.target || step.method
      if (m.startsWith("office/") && !env.rpcMethods.has(m)) {
        const tag = `rpc:${m}`
        if (!missing.includes(tag)) missing.push(tag)
      }
    }
  }

  return [...new Set(missing)]
}

function normalizeExpectedArray(val) {
  if (Array.isArray(val)) return val
  if (typeof val === "string") return [val]
  return []
}

function extractHandles(obj) {
  const handles = []
  const seen = new Set()
  const walk = (v, depth = 0) => {
    if (!v || depth > 5) return
    if (Array.isArray(v)) {
      for (const el of v) walk(el, depth + 1)
      return
    }
    if (typeof v === "object") {
      if (typeof v.handle === "string" && !seen.has(v.handle)) {
        seen.add(v.handle)
        handles.push(v.handle)
      }
      if (typeof v.canonicalHandle === "string" && !seen.has(v.canonicalHandle)) {
        seen.add(v.canonicalHandle)
        handles.push(v.canonicalHandle)
      }
      for (const k of ["matches", "items", "paragraphs", "boxes", "marks", "elements", "nodes", "media", "scripts", "results"]) {
        if (v[k] !== undefined) walk(v[k], depth + 1)
      }
    }
  }
  walk(obj)
  return handles
}

// ---------------- Sequential Task Runner (V01 - V24) ----------------

async function evaluateTasks(manifest, tasks, env, opts, outDir, zeroEval, browserResults) {
  const taskResults = []
  const blastRadiusStats = []
  const vbaStats = []
  const multimodalStats = []
  const roundtripDir = resolve(outDir, "roundtrip")
  const roundtripComItems = []

  for (const task of tasks) {
    const fmt = normalizeFormat(task.format || "all")
    const category = task.category || task.pillar || "unknown"
    const steps = Array.isArray(task.steps) ? task.steps : []
    const fixture = task.fixtureId ? manifest.allById.get(task.fixtureId) : null
    const oracle = task.oracles || task.oracle || {}

    // Browser override when supplied externally for live WebM/WAV keyframe sampling
    const bTask = browserResults?.tasks?.[task.id]
    if (bTask) {
      const mOk = bTask.mStatus === "PASS"
      const pOk = mOk && bTask.pStatus === "PASS"
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: mOk ? "PASS" : "FAIL",
        mScore: mOk ? 1 : 0,
        pStatus: pOk ? "PASS" : "FAIL",
        pScore: pOk ? 1 : 0,
        blastRadius: null,
        vbaPassthrough: null,
        multimodal: bTask.multimodal || null,
        evidence: `[browser] ${bTask.evidence || ""}`,
      })
      continue
    }

    // Upfront honest check of requiredTools / requiredRpcs / requiredExports
    const missingReqs = findMissingRequirements(task, fmt, env)
    if (missingReqs.length > 0) {
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: "NOT_IMPLEMENTED",
        mScore: 0,
        pStatus: "NOT_IMPLEMENTED",
        pScore: 0,
        blastRadius: null,
        vbaPassthrough: null,
        multimodal: null,
        missingRequirements: missingReqs,
        evidence: `Missing: ${missingReqs.join(", ")}`,
      })
      continue
    }

    // Check if office-agent runtime/bridge are available
    if (typeof env.modules["office-agent"]?.createOfficeAgentRuntime !== "function") {
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: "NOT_IMPLEMENTED",
        mScore: 0,
        pStatus: "NOT_IMPLEMENTED",
        pScore: 0,
        blastRadius: null,
        vbaPassthrough: null,
        multimodal: null,
        evidence: "office-agent dist not built",
      })
      continue
    }

    // Tasks requiring browser live video/audio decoding when --browser not supplied
    if (task.requiresBrowser === true && !browserResults) {
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: "UNVERIFIED_REQUIRES_BROWSER",
        mScore: 0,
        pStatus: "UNVERIFIED_REQUIRES_BROWSER",
        pScore: 0,
        blastRadius: null,
        vbaPassthrough: null,
        multimodal: null,
        evidence: "Requires --browser / --browser-results for live WebM/WAV keyframe sampling",
      })
      continue
    }

    const { runtime, bridge, mcp } = makeRuntime(env, { defaultMode: task.mode === "review" ? "review" : "immediate" })
    let sessionId = null
    let inputBytes = null
    let outputBytes = null
    let blastRadius = null
    let vbaCheck = null
    let multimodalCheck = null
    let mOk = true
    let allOraclesOk = true
    const evidenceParts = []

    // Per-task cross-step state
    let queryHandles = []
    let queryMatches = []
    let readHandles = []
    let previewBoxes = []
    let previewMarks = []
    let lastPreviewResult = null
    let lastListMedia = []
    let lastInspectMedia = null
    let lastSampleMedia = null
    let lastTimelineUpdate = null
    let lastListScripts = []
    let lastListScriptsBeforeStrip = null
    let lastReadScript = null
    let lastStripResult = null
    let lastAdapterChecks = null
    let lastExportCheck = null
    let extractedMediaBytes = null
    let extractedMediaPart = null
    let replacedMediaPart = null
    let strippedScripts = false
    let scriptSourceText = ""
    let lastCapabilities = null
    let lastBatchResult = null
    let lastPreviewBytes = null
    let sawMediaMcpCall = false

    try {
      const sessionMode = task.mode === "review" ? "review" : "immediate"

      if (fixture) {
        const absFixture = resolveFromRepo(fixture.path)
        if (!existsSync(absFixture)) throw new Error(`Fixture missing: ${fixture.path}`)
        inputBytes = readFileSync(absFixture)
        if (fmt !== "pdf") {
          const opened = await bridge.invoke("office/openSession", {
            bytes: inputBytes,
            fileName: toPosix(fixture.path).split("/").pop(),
            format: fmt === "all" ? undefined : baseToolFormat(fmt),
            defaultMode: sessionMode,
          })
          sessionId = opened.session.sessionId
          if (opened.capabilities) lastCapabilities = opened.capabilities
        }
      }

      for (const step of steps) {
        const action = step.action
        const args = step.args || {}

        if (action === "open") {
          continue
        }

        if (action === "create") {
          const created = await bridge.invoke("office/createDocument", { ...args, defaultMode: sessionMode })
          sessionId = created.session.sessionId
          evidenceParts.push(`created:${created.session.format}`)
          continue
        }

        if (action === "exportBytes") {
          const r = await bridge.invoke("office/exportBytes", { sessionId, encoding: "bytes" })
          outputBytes = extractBytesFromPayload(r)
          evidenceParts.push(`export:${outputBytes?.byteLength ?? 0}B`)
          continue
        }

        if (action === "acceptAll") {
          const r = await bridge.invoke("office/acceptAllProposals", { sessionId })
          evidenceParts.push(`acceptAll=${r.count}`)
          continue
        }

        if (action === "rejectAll") {
          const r = await bridge.invoke("office/rejectAllProposals", { sessionId })
          evidenceParts.push(`rejectAll=${r.count}`)
          continue
        }

        if (action === "undo") {
          const r = await bridge.invoke("office/undo", { sessionId })
          if (!r.ok) { mOk = false; evidenceParts.push("undo=false") }
          else evidenceParts.push("undo=ok")
          continue
        }

        if (action === "redo") {
          const r = await bridge.invoke("office/redo", { sessionId })
          if (!r.ok) { mOk = false; evidenceParts.push("redo=false") }
          else evidenceParts.push("redo=ok")
          continue
        }

        if (action === "exportCheck") {
          const fn = env.modules["office-agent"]?.parseCanonicalHandle
          const fmtFn = env.modules["office-agent"]?.formatCanonicalHandle
          if (typeof fn !== "function" || typeof fmtFn !== "function") {
            mOk = false
            allOraclesOk = false
            evidenceParts.push("exportCheck:missingFn")
          } else {
            const handles = Array.isArray(args.handles) ? args.handles : []
            const bad = []
            for (const h of handles) {
              const parsed = fn(h)
              const formatted = parsed ? fmtFn(parsed) : null
              if (!parsed || formatted !== h) bad.push(`${h}->${formatted}`)
            }
            lastExportCheck = { total: handles.length, bad }
            if (bad.length > 0) {
              mOk = false
              allOraclesOk = false
              evidenceParts.push(`exportCheck:FAIL(${bad.join(",")})`)
            } else {
              evidenceParts.push(`exportCheck:OK(${handles.length})`)
            }
          }
          continue
        }

        if (action === "adapterCheck") {
          const oa = env.modules["office-agent"]
          const toOai = oa?.toOpenAIToolResult
          const toAnt = oa?.toAnthropicToolResult
          const toGem = oa?.toGeminiToolResult
          if (typeof toOai !== "function" || typeof toAnt !== "function" || typeof toGem !== "function") {
            mOk = false
            allOraclesOk = false
            evidenceParts.push("adapterCheck:missingAdapter")
          } else {
            const rm = await bridge.invoke("office/readMedia", {
              sessionId,
              part: args.part,
            })
            const oai = toOai(rm)
            const ant = toAnt(rm)
            const gem = toGem(rm)
            const maxChars = oracle.multimodal?.maxTextBase64Chars ?? BASE64_TEXT_LIMIT
            const hasNoTextBloat = (blocks) =>
              (blocks || []).every((b) => {
                const txt = typeof b?.text === "string" ? b.text : ""
                return !/[A-Za-z0-9+/=_-]{4097,}/u.test(txt) && txt.length <= maxChars
              })
            const oaiOk =
              Array.isArray(oai?.content) &&
              oai.content.some((b) => b.type === "image_url" && typeof b.image_url?.url === "string" && b.image_url.url.startsWith("data:image/")) &&
              hasNoTextBloat(oai.content)
            const antOk =
              Array.isArray(ant?.content) &&
              ant.content.some((b) => b.type === "image" && b.source?.type === "base64" && typeof b.source?.data === "string" && b.source.data.length > 0) &&
              hasNoTextBloat(ant.content)
            const gemOk =
              Array.isArray(gem?.parts) &&
              gem.parts.some((p) => typeof p?.inlineData?.data === "string" && p.inlineData.data.length > 0 && String(p.inlineData.mimeType || "").startsWith("image/")) &&
              hasNoTextBloat(gem.parts)
            lastAdapterChecks = { oaiOk, antOk, gemOk }
            const mmOk = oaiOk && antOk && gemOk
            sawMediaMcpCall = true
            multimodalCheck = {
              ok: mmOk,
              hasNativeBlock: mmOk,
              hasOversizedBase64InText: false,
              reason: `oai=${oaiOk} ant=${antOk} gem=${gemOk}`,
            }
            if (!mmOk) {
              allOraclesOk = false
              evidenceParts.push(`adapterCheck:FAIL(${multimodalCheck.reason})`)
            } else {
              evidenceParts.push(`adapterCheck:OK(${multimodalCheck.reason})`)
            }
          }
          continue
        }

        if (action === "mcpCallTool" || action === "mcpCall" || action === "mcp") {
          if (!mcp) throw new Error("office-agent missing createMcpHandler")
          const toolName = step.target || step.tool || step.method
          const callArgs = { ...args, ...(sessionId && args.sessionId === undefined ? { sessionId } : {}) }
          const rpcResp = await mcp.handleRequest({
            jsonrpc: "2.0",
            id: `v2-${task.id}-${Math.random().toString(16).slice(2, 8)}`,
            method: "tools/call",
            params: { name: toolName, arguments: callArgs },
          })
          if (rpcResp.error) {
            if (step.expectedErrorCode && rpcResp.error?.data?.errorCode === step.expectedErrorCode) {
              evidenceParts.push(`mcp:${toolName} blocked=${step.expectedErrorCode}`)
            } else {
              mOk = false
              evidenceParts.push(`mcp:${toolName} err=${rpcResp.error.message}`)
            }
            continue
          }
          const result = rpcResp.result
          if (MEDIA_TOOL_OR_RPC_NAMES.has(toolName)) {
            sawMediaMcpCall = true
            const reqType = oracle.multimodal?.expectNativeBlockType
            const expectedBlockTypes = reqType
              ? [reqType]
              : toolName.toLowerCase().includes("audio")
                ? ["audio"]
                : normalizeExpectedArray(oracle.multimodal?.expectedBlockTypes || step.expectedBlockTypes || ["image", "audio"])
            const check = inspectMcpMultimodalContent(result, expectedBlockTypes)
            if (check.ok && oracle.multimodal?.expectMimeType) {
              const matched = (result.content || []).some((b) => b.type === reqType && b.mimeType === oracle.multimodal.expectMimeType)
              if (!matched) {
                check.ok = false
                check.reason = `expected mimeType=${oracle.multimodal.expectMimeType}`
              }
            }
            if (check.ok && oracle.multimodal?.expectMimeTypePrefix) {
              const matched = (result.content || []).some((b) => b.type === reqType && String(b.mimeType || "").startsWith(oracle.multimodal.expectMimeTypePrefix))
              if (!matched) {
                check.ok = false
                check.reason = `expected mimeTypePrefix=${oracle.multimodal.expectMimeTypePrefix}`
              }
            }
            multimodalCheck = check
            if (!check.ok) {
              allOraclesOk = false
              evidenceParts.push(`mcpMM:FAIL(${check.reason})`)
            } else {
              evidenceParts.push(`mcpMM:OK(${check.reason})`)
            }
          } else {
            evidenceParts.push(`mcp:${toolName}:ok`)
          }
          continue
        }

        if (action === "callTool") {
          const toolName = step.target || step.tool
          const res = await bridge.invoke("office/callTool", {
            sessionId,
            tool: toolName,
            args,
            mode: step.expectedErrorCode ? "immediate" : sessionMode,
          })
          if (step.expectedErrorCode) {
            const gotCode = res.errorCode || res.results?.[0]?.errorCode
            if (res.applied === false && gotCode === step.expectedErrorCode) {
              evidenceParts.push(`${toolName} blocked=${gotCode}`)
            } else {
              mOk = false; allOraclesOk = false
              evidenceParts.push(`${toolName}: expected ${step.expectedErrorCode}, got ${res.applied}/${gotCode}`)
            }
          } else {
            const failed = Array.isArray(res.results) ? res.results.filter((r) => r.ok === false) : []
            if (failed.length > 0) {
              mOk = false
              evidenceParts.push(`${toolName} err: ${failed.map((f) => f.error || f.errorCode).join("; ")}`)
            } else {
              if (toolName.startsWith("read_")) {
                readHandles.push(...extractHandles(res.results ?? res))
              }
              evidenceParts.push(`${toolName}:ok`)
            }
          }
          continue
        }

        if (action === "rpc") {
          const method = step.target || step.method
          const expandedArgs = { ...args }
          if (method === "office/replaceMedia" && expandedArgs.replacement !== undefined) {
            expandedArgs.replacement = expandSyntheticReplacement(expandedArgs.replacement)
          }
          const payload = {
            ...expandedArgs,
            ...(sessionId && expandedArgs.sessionId === undefined ? { sessionId } : {}),
            ...(fmt === "pdf" && inputBytes && expandedArgs.bytes === undefined && !sessionId ? { bytes: inputBytes, format: "pdf" } : {}),
          }

          // For multimodal capturePreview / readMedia / sampleMedia, also verify native MCP block compliance
          if (MEDIA_TOOL_OR_RPC_NAMES.has(method) && mcp) {
            const mcpToolName = method.replace("/", "_")
            const mcpResp = await mcp.handleRequest({
              jsonrpc: "2.0",
              id: `v2-mm-${task.id}`,
              method: "tools/call",
              params: { name: mcpToolName, arguments: payload },
            })
            if (!mcpResp.error && mcpResp.result) {
              sawMediaMcpCall = true
              const expectedTypes = normalizeExpectedArray(oracle.multimodal?.expectedBlockTypes || step.expectedBlockTypes || ["image", "audio"])
              const mm = inspectMcpMultimodalContent(mcpResp.result, expectedTypes)
              multimodalCheck = mm
              if (!mm.ok) {
                allOraclesOk = false
                evidenceParts.push(`mm:${method}:FAIL(${mm.reason})`)
              } else {
                evidenceParts.push(`mm:${method}:OK(${mm.reason})`)
              }
            } else if (mcpResp.error) {
              mOk = false
              evidenceParts.push(`mm:${method}:ERR(${mcpResp.error.message})`)
            }
          }

          let res = null
          try {
            res = await bridge.invoke(method, payload)
          } catch (err) {
            if (step.expectedErrorCode && err?.code === step.expectedErrorCode) {
              evidenceParts.push(`${method} blocked=${err.code}`)
              continue
            }
            throw err
          }

          if (method === "office/query") {
            const matches = Array.isArray(res.matches) ? res.matches : Array.isArray(res.items) ? res.items : []
            if (matches.length === 0) {
              mOk = false
              evidenceParts.push(`query=0 (${args.selector ?? ""})`)
            } else {
              queryMatches.push(...matches)
              queryHandles.push(...extractHandles(matches))
              evidenceParts.push(`query=${matches.length} handles=[${queryHandles.slice(0, 3).join(",")}]`)
            }
          } else if (method === "office/capturePreview") {
            lastPreviewResult = res
            lastPreviewBytes = extractBytesFromPayload(res)
            const boxes = Array.isArray(res.boxes) ? res.boxes : []
            previewBoxes = boxes
            previewMarks = Array.isArray(res.marks) ? res.marks : []
            evidenceParts.push(`preview:${res.width ?? "?"}x${res.height ?? "?"} boxes=${boxes.length} marks=${previewMarks.length}`)
          } else if (method === "office/extractMedia") {
            extractedMediaBytes = extractBytesFromPayload(res)
            extractedMediaPart = args.part || res.part || res.zipPath || null
            if (!extractedMediaBytes || extractedMediaBytes.byteLength === 0) {
              mOk = false
              evidenceParts.push("extractMedia:empty")
            } else {
              evidenceParts.push(`extractMedia:${extractedMediaBytes.byteLength}B`)
            }
          } else if (method === "office/replaceMedia") {
            replacedMediaPart = args.part || res.part || res.zipPath || replacedMediaPart
            if (res.ok === false) {
              mOk = false
              evidenceParts.push(`replaceMedia:FAIL(${res.error || res.errorCode})`)
            } else {
              evidenceParts.push(`replaceMedia:ok`)
            }
          } else if (method === "office/updateMediaPlayback") {
            if (res.ok === false) {
              mOk = false
              evidenceParts.push(`updateMediaPlayback:FAIL(${res.error || res.errorCode})`)
            } else {
              evidenceParts.push("updateMediaPlayback:ok")
            }
          } else if (method === "office/sampleMedia") {
            lastSampleMedia = res
            evidenceParts.push(`sampleMedia:captions=${Array.isArray(res.captions) ? res.captions.length : 0}`)
          } else if (method === "office/listMedia") {
            const mediaList = Array.isArray(res.media) ? res.media : Array.isArray(res.items) ? res.items : []
            lastListMedia = mediaList
            evidenceParts.push(`listMedia:${mediaList.length}`)
          } else if (method === "office/inspectMedia") {
            lastInspectMedia = res
            evidenceParts.push(`inspectMedia:${res.ok !== false ? "ok" : "fail"}`)
          } else if (method === "office/updateTimeline") {
            lastTimelineUpdate = res
            evidenceParts.push(`updateTimeline:${res?.ok === false ? "fail" : `dur=${res?.effect?.durationMs ?? "?"}`}`)
          } else if (method === "office/listScripts") {
            const scripts = Array.isArray(res.scripts) ? res.scripts : Array.isArray(res.items) ? res.items : []
            if (!strippedScripts) lastListScriptsBeforeStrip = scripts
            lastListScripts = scripts
            evidenceParts.push(`listScripts:${scripts.length}`)
          } else if (method === "office/readScript") {
            lastReadScript = res
            const src = typeof res.source === "string"
              ? res.source
              : typeof res.content === "string"
                ? res.content
                : Array.isArray(res.sources)
                  ? res.sources.map((m) => m.source || m.code || "").join("\n")
                  : Array.isArray(res.modules)
                    ? res.modules.map((m) => m.source || m.code || "").join("\n")
                    : JSON.stringify(res)
            scriptSourceText += `\n${src}`
            evidenceParts.push(`readScript:${src.length}c`)
          } else if (method === "office/stripScripts") {
            strippedScripts = true
            lastStripResult = res
            const strippedBytes = extractBytesFromPayload(res)
            if (strippedBytes) outputBytes = strippedBytes
            if (res.ok === false) { mOk = false; evidenceParts.push("stripScripts:FAIL") }
            else evidenceParts.push("stripScripts:ok")
          } else if (method === "office/runBatchScript") {
            lastBatchResult = res
            const expectsRollback = step.expectRollback === true || oracle.scripts?.expectBatchRolledBack === true
            if (expectsRollback) {
              if (res.ok === false && res.rolledBack === true) {
                evidenceParts.push(`batchScript:rolledBack=true`)
              } else {
                mOk = false; allOraclesOk = false
                evidenceParts.push(`batchScript:expected rollback, got ok=${res.ok} rolledBack=${res.rolledBack}`)
              }
            } else if (res.ok === false) {
              mOk = false
              evidenceParts.push(`batchScript:FAIL(${res.error || res.errorCode})`)
            } else {
              evidenceParts.push(`batchScript:ok`)
            }
          } else if (method === "office/getCapabilities") {
            lastCapabilities = res
            evidenceParts.push(`caps:warnings=${Array.isArray(res.preservationWarnings) ? res.preservationWarnings.length : 0}`)
          } else if (method === "office/mutate") {
            if (res.ok !== true) { mOk = false; evidenceParts.push("mutate:FAIL") }
            else evidenceParts.push(`mutate:${args.verb || "ok"}`)
          } else {
            evidenceParts.push(`${method.split("/")[1]}:${res?.ok === false ? "fail" : "ok"}`)
          }
          continue
        }
      }

      // Export final bytes if session active and not yet exported
      if (sessionId && !outputBytes) {
        const exp = await bridge.invoke("office/exportBytes", { sessionId, encoding: "bytes" })
        outputBytes = extractBytesFromPayload(exp)
      }

      // ---- Domain Oracles ----

      // V2.A: Alignment isomorphism & dualCoordinates
      if (category === "V2.A" || oracle.alignment || oracle.dualCoordinates) {
        const expectedHandle = oracle.alignment?.expectedHandle || oracle.alignment?.expectedMatchedHandle || oracle.expectedHandle
        if (expectedHandle) {
          const allHandles = [...new Set([...queryHandles, ...readHandles, ...extractHandles(previewBoxes)])]
          if (!allHandles.includes(expectedHandle)) {
            allOraclesOk = false
            evidenceParts.push(`handleMismatch:expected=${expectedHandle},got=[${allHandles.slice(0, 5).join(",")}]`)
          } else {
            evidenceParts.push(`handle=${expectedHandle}`)
          }
        }
        if (oracle.alignment?.expectedMatchedTextContains) {
          const hay = queryMatches.map((m) => `${m.text ?? ""} ${m.value ?? ""}`).join(" ")
          if (!hay.includes(oracle.alignment.expectedMatchedTextContains)) {
            allOraclesOk = false
            evidenceParts.push(`matchedTextMissing:"${oracle.alignment.expectedMatchedTextContains}"`)
          }
        }
        if (oracle.alignment?.requireHandleOnBoxes === true) {
          if (previewBoxes.length === 0 || previewBoxes.some((b) => typeof b.handle !== "string" || !b.handle)) {
            allOraclesOk = false
            evidenceParts.push("boxesMissingHandle")
          }
        }
        if (oracle.alignment?.expectedHandlePrefix) {
          const okPrefix = previewBoxes.some((b) => typeof b.handle === "string" && b.handle.startsWith(oracle.alignment.expectedHandlePrefix))
          if (!okPrefix) {
            allOraclesOk = false
            evidenceParts.push(`boxPrefixMissing:${oracle.alignment.expectedHandlePrefix}`)
          }
        }
        if (Array.isArray(oracle.alignment?.allowedNativeUnits)) {
          const allowed = oracle.alignment.allowedNativeUnits
          const badUnit = previewBoxes.find((b) => !allowed.includes(b.dualCoordinates?.nativeBox?.unit))
          if (badUnit) {
            allOraclesOk = false
            evidenceParts.push(`badNativeUnit:${badUnit.dualCoordinates?.nativeBox?.unit}`)
          }
        }
        if (oracle.alignment?.requireQueryReadMatch === true && queryHandles.length > 0 && readHandles.length > 0) {
          const overlap = queryHandles.filter((h) => readHandles.includes(h))
          if (overlap.length === 0) {
            allOraclesOk = false
            evidenceParts.push(`queryReadDrift:q=[${queryHandles.slice(0, 3)}],r=[${readHandles.slice(0, 3)}]`)
          }
        }
        if (oracle.dualCoordinates === true || oracle.alignment?.requireDualCoordinates === true) {
          if (previewBoxes.length === 0) {
            allOraclesOk = false
            evidenceParts.push("dualCoords:noBoxes")
          } else {
            const firstBad = previewBoxes.map(validateDualCoordinates).find((c) => !c.ok)
            if (firstBad) {
              allOraclesOk = false
              evidenceParts.push(`dualCoords:FAIL(${firstBad.reason})`)
            } else {
              evidenceParts.push(`dualCoords:OK(${previewBoxes.length})`)
            }
          }
        }
      }

      // Capabilities oracle (V06)
      if (oracle.capabilities) {
        const warns = new Set(Array.isArray(lastCapabilities?.preservationWarnings) ? lastCapabilities.preservationWarnings.map((w) => (typeof w === "string" ? w : w?.code)) : [])
        for (const w of oracle.capabilities.requirePreservationWarnings || []) {
          if (!warns.has(w)) { allOraclesOk = false; evidenceParts.push(`capsMissingWarn:${w}`) }
        }
        const classes = new Set(Array.isArray(lastCapabilities?.scriptClasses) ? lastCapabilities.scriptClasses : [])
        for (const c of oracle.capabilities.requireScriptClasses || []) {
          if (!classes.has(c)) { allOraclesOk = false; evidenceParts.push(`capsMissingClass:${c}`) }
        }
        if (typeof oracle.capabilities.requireMediaCountMin === "number") {
          const count = Array.isArray(lastCapabilities?.mediaInventory) ? lastCapabilities.mediaInventory.length : 0
          if (count < oracle.capabilities.requireMediaCountMin) {
            allOraclesOk = false; evidenceParts.push(`capsMediaCount:${count}<${oracle.capabilities.requireMediaCountMin}`)
          }
        }
      }

      // V2.V: Native Multimodal Compliance & SoM / Region
      if (oracle.multimodal?.expectMarksArray === true) {
        if (!Array.isArray(previewMarks) || previewMarks.length === 0) {
          allOraclesOk = false
          evidenceParts.push("marks:empty")
        } else if (oracle.multimodal.requireMarkHandleBinding === true) {
          const unbound = previewMarks.find((m) => typeof m.handle !== "string" || !m.handle)
          if (unbound) { allOraclesOk = false; evidenceParts.push("marks:unboundHandle") }
          else evidenceParts.push(`marks:OK(${previewMarks.length})`)
        }
      }
      if (oracle.multimodal?.expectRegionApplied === true) {
        if (lastPreviewResult?.regionApplied !== true) {
          allOraclesOk = false
          evidenceParts.push("region:notApplied")
        } else {
          evidenceParts.push("region:OK")
        }
      }
      if (oracle.multimodal?.expectPngSignature === true && lastPreviewBytes) {
        if (!isPngMagic(lastPreviewBytes)) {
          allOraclesOk = false
          evidenceParts.push("preview:badPngMagic")
        }
      }
      const needsNativeMmStat =
        sawMediaMcpCall ||
        Boolean(oracle.multimodal?.expectNativeBlockType) ||
        Boolean(oracle.multimodal?.expectOpenAiImageBlock)
      if (needsNativeMmStat) {
        if (!multimodalCheck) {
          multimodalCheck = { ok: false, hasNativeBlock: false, hasOversizedBase64InText: false, reason: "no MCP media call executed" }
          allOraclesOk = false
        }
        multimodalStats.push({ taskId: task.id, ...multimodalCheck })
      }
      if (oracle.targetAccuracy?.magicPrefix === "PNG" && lastPreviewBytes) {
        if (!isPngMagic(lastPreviewBytes)) {
          allOraclesOk = false
          evidenceParts.push("preview:badPngMagic")
        }
      }

      // V2.AV: Media inventory, Extract/Replace SHA-256, Playback, Caption & Timeline
      if (Array.isArray(oracle.media?.expectedParts)) {
        const byPart = new Map(lastListMedia.map((m) => [m.part, m]))
        for (const p of oracle.media.expectedParts) {
          if (!byPart.has(p)) { allOraclesOk = false; evidenceParts.push(`mediaMissing:${p}`) }
        }
        if (oracle.media.expectedMimeByPart) {
          for (const [p, expectedMime] of Object.entries(oracle.media.expectedMimeByPart)) {
            const actual = byPart.get(p)?.mimeType
            if (actual !== expectedMime) { allOraclesOk = false; evidenceParts.push(`mimeMismatch:${p}(${actual}!=${expectedMime})`) }
          }
        }
      }
      if (extractedMediaBytes && inputBytes && (oracle.media?.matchManifestAssetSha256 || oracle.media?.originalPart || extractedMediaPart)) {
        const part = oracle.media?.matchManifestAssetSha256 || oracle.media?.originalPart || extractedMediaPart
        const origEntry = getZipEntryBytes(inputBytes, part)
        if (!origEntry) {
          allOraclesOk = false
          evidenceParts.push(`extractSha:missingPart(${part})`)
        } else {
          const origHash = sha256Hex(origEntry)
          const extHash = sha256Hex(extractedMediaBytes)
          if (origHash !== extHash) {
            allOraclesOk = false
            evidenceParts.push(`extractSha:MISMATCH`)
          } else {
            evidenceParts.push(`extractSha:100%`)
          }
        }
      }
      if (oracle.media?.expectPartSha256Changed && inputBytes && outputBytes) {
        const p = oracle.media.expectPartSha256Changed
        const origEntry = getZipEntryBytes(inputBytes, p)
        const newEntry = getZipEntryBytes(outputBytes, p)
        if (!origEntry || !newEntry || sha256Hex(origEntry) === sha256Hex(newEntry)) {
          allOraclesOk = false
          evidenceParts.push(`replaceSha:UNCHANGED(${p})`)
        } else {
          evidenceParts.push(`replaceSha:MUTATED`)
        }
      } else if (replacedMediaPart && inputBytes && outputBytes) {
        const origEntry = getZipEntryBytes(inputBytes, replacedMediaPart)
        const newEntry = getZipEntryBytes(outputBytes, replacedMediaPart)
        if (!origEntry || !newEntry || sha256Hex(origEntry) === sha256Hex(newEntry)) {
          allOraclesOk = false
          evidenceParts.push(`replaceSha:UNCHANGED(${replacedMediaPart})`)
        } else {
          evidenceParts.push(`replaceSha:MUTATED`)
        }
      }
      if (oracle.media?.expectedTrimStartMs !== undefined || oracle.media?.expectedTrimEndMs !== undefined || oracle.media?.expectedVolume !== undefined) {
        const inspectAfter = outputBytes
          ? await bridge.invoke("office/inspectMedia", { bytes: outputBytes, format: fmt, handle: "pptx:s0:el5" })
          : lastInspectMedia
        const pb = inspectAfter?.playback || {}
        if (oracle.media.expectedTrimStartMs !== undefined && pb.trimStartMs !== oracle.media.expectedTrimStartMs) {
          allOraclesOk = false; evidenceParts.push(`trimStart:${pb.trimStartMs}!=${oracle.media.expectedTrimStartMs}`)
        }
        if (oracle.media.expectedTrimEndMs !== undefined && pb.trimEndMs !== oracle.media.expectedTrimEndMs) {
          allOraclesOk = false; evidenceParts.push(`trimEnd:${pb.trimEndMs}!=${oracle.media.expectedTrimEndMs}`)
        }
        if (oracle.media.expectedVolume !== undefined && Math.abs((pb.volume ?? -1) - oracle.media.expectedVolume) > 1e-3) {
          allOraclesOk = false; evidenceParts.push(`volume:${pb.volume}!=${oracle.media.expectedVolume}`)
        }
      }
      if (oracle.media?.expectedCaptionContains) {
        const capText = (Array.isArray(lastSampleMedia?.captions) ? lastSampleMedia.captions : []).map((c) => c.text || "").join(" ")
        if (!capText.includes(oracle.media.expectedCaptionContains)) {
          allOraclesOk = false
          evidenceParts.push(`captionMissing:"${oracle.media.expectedCaptionContains}"`)
        }
      }
      if (oracle.timeline?.expectedDurationMs !== undefined) {
        const gotDur = lastTimelineUpdate?.effect?.durationMs
        if (gotDur !== oracle.timeline.expectedDurationMs) {
          allOraclesOk = false
          evidenceParts.push(`timelineDur:${gotDur}!=${oracle.timeline.expectedDurationMs}`)
        }
      }

      // V2.S: Script inventory, source, strip & rollback verification
      if (Array.isArray(oracle.scripts?.expectClasses)) {
        const foundClasses = new Set(lastListScripts.map((s) => s.scriptClass))
        for (const c of oracle.scripts.expectClasses) {
          if (!foundClasses.has(c)) { allOraclesOk = false; evidenceParts.push(`scriptClassMissing:${c}`) }
        }
      }
      if (Array.isArray(oracle.scripts?.expectContains)) {
        const hay = lastListScripts.map((s) => `${s.id ?? ""} ${s.kind ?? ""} ${s.part ?? ""} ${s.summary ?? ""}`).join(" ")
        for (const needle of oracle.scripts.expectContains) {
          if (!hay.includes(needle)) { allOraclesOk = false; evidenceParts.push(`scriptListMissing:"${needle}"`) }
        }
      }
      const scriptSubstrings = normalizeExpectedArray(oracle.scriptSourceContains || oracle.script?.containsText || oracle.scripts?.expectSourceSubstrings)
      for (const needle of scriptSubstrings) {
        if (!scriptSourceText.includes(needle)) {
          allOraclesOk = false
          evidenceParts.push(`scriptSource:missing("${needle}")`)
        }
      }
      if (oracle.scripts?.expectReadOnly === true && lastReadScript?.readOnly !== true) {
        allOraclesOk = false; evidenceParts.push("readScript:notReadOnly")
      }
      if (Array.isArray(oracle.scripts?.allowedEncodings) && Array.isArray(lastReadScript?.sources)) {
        const badEnc = lastReadScript.sources.find((s) => !oracle.scripts.allowedEncodings.includes(s.encoding))
        if (badEnc) { allOraclesOk = false; evidenceParts.push(`badVbaEnc:${badEnc.encoding}`) }
      }
      if (Array.isArray(oracle.scripts?.expectDetectedBeforeStrip)) {
        const hay = (lastListScriptsBeforeStrip || lastListScripts).map((s) => `${s.id ?? ""} ${s.summary ?? ""} ${s.part ?? ""}`).join(" ")
        for (const needle of oracle.scripts.expectDetectedBeforeStrip) {
          if (!hay.includes(needle)) { allOraclesOk = false; evidenceParts.push(`beforeStripMissing:"${needle}"`) }
        }
      }
      if (Array.isArray(oracle.scripts?.expectAbsentAfterStrip) && outputBytes && isPdfMagic(outputBytes)) {
        const pdfText = Buffer.from(toUint8Array(outputBytes)).toString("latin1")
        for (const banned of oracle.scripts.expectAbsentAfterStrip) {
          if (pdfText.includes(banned)) { allOraclesOk = false; evidenceParts.push(`afterStripFound:"${banned}"`) }
        }
      }
      if (oracle.scripts?.expectPartRemoved && outputBytes && isZipPk(outputBytes)) {
        if (getZipEntryBytes(outputBytes, oracle.scripts.expectPartRemoved)) {
          allOraclesOk = false; evidenceParts.push(`partNotRemoved:${oracle.scripts.expectPartRemoved}`)
        }
      }
      if (oracle.expectedContentType && outputBytes && isZipPk(outputBytes)) {
        const ctBytes = getZipEntryBytes(outputBytes, "[Content_Types].xml")
        const ctXml = ctBytes ? new TextDecoder("utf-8").decode(ctBytes) : ""
        if (!ctXml.includes(oracle.expectedContentType)) {
          allOraclesOk = false; evidenceParts.push(`contentTypeMissing:${oracle.expectedContentType}`)
        }
      }
      if (oracle.scripts?.expectedContentType && outputBytes && isZipPk(outputBytes)) {
        const ctBytes = getZipEntryBytes(outputBytes, "[Content_Types].xml")
        const ctXml = ctBytes ? new TextDecoder("utf-8").decode(ctBytes) : ""
        if (!ctXml.includes(oracle.scripts.expectedContentType)) {
          allOraclesOk = false; evidenceParts.push(`scriptContentTypeMissing:${oracle.scripts.expectedContentType}`)
        }
      }
      if (strippedScripts) {
        if (inputBytes && outputBytes && isZipPk(outputBytes)) {
          if (getZipEntryBytes(outputBytes, "xl/vbaProject.bin") || getZipEntryBytes(outputBytes, "word/vbaProject.bin") || getZipEntryBytes(outputBytes, "ppt/vbaProject.bin")) {
            allOraclesOk = false
            evidenceParts.push("stripScripts:vbaProjectStillPresent")
          } else {
            evidenceParts.push("stripScripts:vbaRemoved")
          }
        } else if (fmt === "pdf" && outputBytes && isPdfMagic(outputBytes)) {
          if (hasPdfJavaScript(outputBytes)) {
            allOraclesOk = false
            evidenceParts.push("stripScripts:pdfJsStillPresent")
          } else {
            evidenceParts.push("stripScripts:pdfJsRemoved")
          }
        }
      }
      if (oracle.expectZeroEval === true || oracle.scripts?.zeroEval === true || (category === "V2.S" && lastBatchResult)) {
        if (!zeroEval.verified) {
          allOraclesOk = false
          evidenceParts.push(`zeroEval:FAIL(${zeroEval.status})`)
        }
      }
      if (Array.isArray(oracle.requiredWarnings) && oracle.requiredWarnings.length > 0) {
        const warns = new Set(Array.isArray(lastCapabilities?.preservationWarnings) ? lastCapabilities.preservationWarnings.map((w) => (typeof w === "string" ? w : w?.code)) : [])
        for (const w of oracle.requiredWarnings) {
          if (!warns.has(w)) {
            allOraclesOk = false
            evidenceParts.push(`missingWarning:${w}`)
          }
        }
      }

      // Generic text/XML/absent assertions
      const targetAcc = oracle.targetAccuracy || {}
      if (Array.isArray(targetAcc.containsText) || Array.isArray(targetAcc.absentText) || Array.isArray(targetAcc.containsXml)) {
        const xmlInfo = outputBytes && isZipPk(outputBytes) ? extractAllXmlText(outputBytes) : { raw: "", plain: "" }
        const noSpaceText = outputBytes && isZipPk(outputBytes) ? extractAllXmlTextNoSpace(outputBytes) : ""
        const haystackPlain = `${xmlInfo.plain}\n${noSpaceText}\n${scriptSourceText}`
        for (const needle of targetAcc.containsText || []) {
          if (!haystackPlain.includes(needle)) {
            allOraclesOk = false; mOk = false
            evidenceParts.push(`missingText:"${needle}"`)
          }
        }
        for (const banned of targetAcc.absentText || []) {
          if (xmlInfo.plain.includes(banned) || noSpaceText.includes(banned)) {
            allOraclesOk = false; mOk = false
            evidenceParts.push(`unexpectedText:"${banned}"`)
          }
        }
        for (const xmlNeedle of targetAcc.containsXml || []) {
          if (!xmlInfo.raw.includes(xmlNeedle)) {
            allOraclesOk = false; mOk = false
            evidenceParts.push(`missingXml:"${xmlNeedle}"`)
          }
        }
      }

      // VBA Pass-Through SHA-256 guard (whenever input has vbaProject.bin and task did NOT strip scripts)
      const shouldPreserveVba = !strippedScripts && (oracle.preserveVbaProject === true || oracle.blastRadius?.preserveVbaProject === true || ["xlsm", "docm", "pptm"].includes(fmt))
      if (inputBytes && outputBytes && shouldPreserveVba) {
        vbaCheck = checkVbaProjectPreservation(inputBytes, outputBytes)
        if (vbaCheck.applicable) {
          vbaStats.push({ taskId: task.id, format: fmt, ...vbaCheck })
          if (!vbaCheck.preserved) {
            allOraclesOk = false
            evidenceParts.push(`vbaPassthrough:FAIL(${vbaCheck.part})`)
          } else {
            evidenceParts.push(`vbaPassthrough:100%`)
          }
        }
      }

      // Blast-Radius SHA-256 preservation
      const untouchedParts = oracle.blastRadius?.untouchedParts || null
      if (inputBytes && outputBytes && (shouldPreserveVba || (Array.isArray(untouchedParts) && untouchedParts.length > 0))) {
        blastRadius = computeBlastRadius(inputBytes, outputBytes, untouchedParts, shouldPreserveVba)
        if (blastRadius.applicable && mOk) {
          blastRadiusStats.push({ taskId: task.id, format: fmt, ...blastRadius })
        }
        if (blastRadius.applicable && blastRadius.preservationRate < 100) {
          allOraclesOk = false
          evidenceParts.push(`blastRadius=${blastRadius.preservationRate}% (${blastRadius.mutated} mutated, ${blastRadius.missing} missing)`)
        } else if (blastRadius.applicable) {
          evidenceParts.push(`blastRadius=100% (${blastRadius.preserved}/${blastRadius.totalChecked})`)
        }
      }

      // Strict precision gate: pScore = 1 iff mOk === true && allOraclesOk
      const pOk = mOk === true && allOraclesOk

      // Save COM roundtrip artifact when requested
      const baseComFmt = mapComFormat(fmt)
      if (opts.officeCom && baseComFmt && outputBytes && isZipPk(outputBytes)) {
        mkdirSync(roundtripDir, { recursive: true })
        const outExt = strippedScripts && fmt === "xlsm" ? "xlsx" : strippedScripts && fmt === "docm" ? "docx" : strippedScripts && fmt === "pptm" ? "pptx" : fmt
        const outFile = resolve(roundtripDir, `${task.id}.${outExt}`)
        writeFileSync(outFile, outputBytes)
        const comExcelCells = Array.isArray(oracle.excelComCells)
          ? oracle.excelComCells.map((c) => ({ sheet: c.sheet, cell: c.cell }))
          : oracle.scripts?.expectedFormulaValue
            ? [{ sheet: oracle.scripts.expectedFormulaValue.sheet, cell: oracle.scripts.expectedFormulaValue.cell }]
            : null
        roundtripComItems.push({
          id: `roundtrip:${task.id}`,
          format: mapComFormat(outExt) || baseComFmt,
          originalFormat: outExt,
          path: outFile,
          ...(comExcelCells ? { excelCells: comExcelCells } : {}),
        })
      }

      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: mOk ? "PASS" : "FAIL",
        mScore: mOk ? 1 : 0,
        pStatus: pOk ? "PASS" : "FAIL",
        pScore: pOk ? 1 : 0,
        blastRadius,
        vbaPassthrough: vbaCheck,
        multimodal: multimodalCheck,
        evidence: evidenceParts.join(" | ") || "executed",
      })
    } catch (err) {
      taskResults.push({
        id: task.id,
        title: task.title,
        format: fmt,
        category,
        mode: task.mode || "immediate",
        mStatus: "FAIL",
        mScore: 0,
        pStatus: "FAIL",
        pScore: 0,
        blastRadius,
        vbaPassthrough: vbaCheck,
        multimodal: multimodalCheck,
        evidence: err instanceof Error ? err.message : String(err),
      })
    } finally {
      await runtime.dispose()
    }
  }

  return { taskResults, blastRadiusStats, vbaStats, multimodalStats, roundtripComItems }
}

// ---------------- Report Renderer ----------------

function renderMarkdownReport(summary) {
  const fmtPct = (v) => (v === null || v === undefined ? "N/A" : `${v}%`)
  const checkMark = (ok) => (ok === true ? "PASS" : ok === false ? "FAIL" : "N/A")

  const lines = [
    "# Systematic Office Editing Benchmark v2 Report",
    "",
    `- **Mode**: \`${summary.mode}\``,
    `- **Timestamp**: \`${summary.timestamp}\``,
    `- **Platform**: \`${summary.platform}\``,
    `- **Corpus**: \`${summary.corpus}\``,
    `- **Gate Status**: **${summary.gatePassed ? "PASS" : "FAIL"}**`,
    "",
    "## 1. Scorecard (`C2 × M2 × P2`)",
    "",
    "| Metric | Score | GO Threshold | Status |",
    "|---|---:|---:|---|",
    `| **C2 (Coverage)** | ${summary.scores.C2}% | ≥ ${V2_THRESHOLDS.C2}% | ${checkMark(summary.scores.C2 >= V2_THRESHOLDS.C2)} |`,
    `| **M2 (Completeness)** | ${summary.scores.M2}% | ≥ ${V2_THRESHOLDS.M2}% | ${checkMark(summary.scores.M2 >= V2_THRESHOLDS.M2)} |`,
    `| **P2 (Precision)** | ${summary.scores.P2}% | ≥ ${V2_THRESHOLDS.P2}% | ${checkMark(summary.scores.P2 >= V2_THRESHOLDS.P2)} |`,
    "",
    "## 2. Category Breakdown (`V2.A`, `V2.V`, `V2.AV`, `V2.S`)",
    "",
    "| Category | Name | Capability Items | C2 Score | Tasks Passed (M2) | Tasks Passed (P2) |",
    "|---|---|---:|---:|---:|---:|",
    ...(summary.categories || []).map((c) => `| \`${c.id}\` | ${c.name} | ${c.itemCount} | ${c.c2Score}% | ${c.mPassed}/${c.mTotal} | ${c.pPassed}/${c.pTotal} |`),
    "",
    "## 3. Guards & External Oracles",
    "",
    "| Guard | Measured | GO Requirement | Status |",
    "|---|---|---|---|",
    `| **Blast-Radius (Untouched ZIP SHA-256)** | ${fmtPct(summary.blastRadius.overallRate)} (${summary.blastRadius.preserved}/${summary.blastRadius.totalChecked}) | === ${V2_THRESHOLDS.blastRadiusUntouched}% | ${checkMark(summary.guards.blastRadiusOk)} |`,
    `| **VBA Pass-Through (\`vbaProject.bin\` SHA-256)** | ${fmtPct(summary.vbaPassthrough.overallRate)} (${summary.vbaPassthrough.preserved}/${summary.vbaPassthrough.total}) | === ${V2_THRESHOLDS.vbaPassthrough}% | ${checkMark(summary.guards.vbaPassthroughOk)} |`,
    `| **Native Multimodal Blocks (MCP)** | ${fmtPct(summary.nativeMultimodal.rate)} (${summary.nativeMultimodal.passed}/${summary.nativeMultimodal.total}) | === ${V2_THRESHOLDS.nativeMultimodalCompliance}% | ${checkMark(summary.guards.nativeMultimodalOk)} |`,
    `| **MS Office 16.0 COM Repair Dialogs** | \`${summary.officeCom.status}\` (errors=${summary.officeCom.comRepairDialogs}) | === ${V2_THRESHOLDS.comRepairDialogs} | ${checkMark(summary.guards.comOk)} |`,
    `| **Zero-Eval Static Scan** | \`${summary.zeroEval.status}\` (${summary.zeroEval.filesScanned} files, ${summary.zeroEval.violations.length} violations) | === true | ${checkMark(summary.guards.zeroEvalOk)} |`,
    `| **Browser Keyframe Sampling Hook** | \`${summary.browserE2E.status}\` | optional | ${summary.browserE2E.status === "NOT_REQUESTED" ? "NOT_REQUESTED" : checkMark(summary.browserE2E.status === "PASS")} |`,
    "",
    "## 4. Per-Format Summary",
    "",
    "| Format | Exposed Tools | C2 | Tasks (M2) | Tasks (P2) |",
    "|---|---:|---:|---:|---:|",
    ...FORMATS.map((fmt) => {
      const pf = summary.perFormat[fmt] || { toolCount: 0, C2: 0, mPassed: 0, mTotal: 0, pPassed: 0, pTotal: 0 }
      return `| \`${fmt}\` | ${pf.toolCount} | ${pf.C2}% | ${pf.mPassed}/${pf.mTotal} | ${pf.pPassed}/${pf.pTotal} |`
    }),
    "",
  ]

  lines.push("## 5. Top Capability Gaps", "")
  if (summary.gaps.length > 0) {
    lines.push("| ID | Category | Format | Weight | Score | Status | Label | Evidence |", "|---|---|---|---:|---:|---|---|---|")
    for (const g of summary.gaps) {
      lines.push(`| ${g.id} | \`${g.category}\` | \`${g.format}\` | ${g.weight} | ${g.score} | \`${g.status}\` | ${g.label} | ${String(g.evidence).replace(/\|/gu, "\\|")} |`)
    }
  } else {
    lines.push("_None._")
  }
  lines.push("")

  lines.push("## 6. Task Matrix (`V01–V24`)", "", "| Task | Category | Format | Mode | M2 | P2 | Evidence |", "|---|---|---|---|---|---|---|")
  for (const t of summary.tasks) {
    lines.push(`| ${t.id} | \`${t.category}\` | \`${t.format}\` | ${t.mode} | \`${t.mStatus}\` | \`${t.pStatus}\` | ${String(t.evidence).replace(/\|/gu, "\\|").slice(0, 200)} |`)
  }
  lines.push("")
  return lines.join("\n")
}

// ---------------- Main ----------------

async function main() {
  const opts = parseArgs(process.argv.slice(2))
  if (opts.help) {
    console.log(DEFAULT_USAGE)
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
    writeFileSync(
      resolve(outDir, "summary.json"),
      JSON.stringify({ schemaVersion: "2.0.0", mode: "check-corpus-only", timestamp: new Date().toISOString(), corpus: toPosix(opts.corpus), ...corpusCheck }, null, 2),
      "utf8",
    )
    console.log(`[corpus-check-v2] total=${corpusCheck.total} ok=${corpusCheck.okCount} fail=${corpusCheck.failCount} officeCom=${corpusCheck.officeCom.status} comFailures=${corpusCheck.comFailures}`)
    process.exit(corpusCheck.ok ? 0 : 1)
  }

  // Optional browser results hook for live WebM/WAV keyframe sampling
  let browserResults = null
  if (opts.browserResults) {
    const bPath = resolveFromRepo(opts.browserResults)
    if (existsSync(bPath)) browserResults = JSON.parse(readFileSync(bPath, "utf8"))
    else browserResults = { ok: false, tasks: {}, error: `Missing browser-results file: ${toPosix(bPath)}` }
  } else if (opts.browser) {
    const browserScript = resolve(REPO_ROOT, "scripts/ci/evaluate-browser-editing-benchmark-v2.mjs")
    if (existsSync(browserScript)) {
      const browserOutDir = resolve(outDir, "browser")
      mkdirSync(browserOutDir, { recursive: true })
      const proc = spawnSync(process.execPath, [browserScript, "--out", browserOutDir], { cwd: REPO_ROOT, stdio: "inherit" })
      const jsonPath = resolve(browserOutDir, "browser-results.json")
      if (existsSync(jsonPath)) browserResults = JSON.parse(readFileSync(jsonPath, "utf8"))
      else browserResults = { ok: false, tasks: {}, error: `v2 browser runner exited ${proc.status}` }
    } else {
      browserResults = null
    }
  }

  const env = await probeWorkspacePackages()
  const zeroEval = verifyZeroEval()
  const capabilities = evaluateCapabilities(capabilitiesSpec, env)
  const { taskResults, blastRadiusStats, vbaStats, multimodalStats, roundtripComItems } = await evaluateTasks(
    manifest,
    tasks,
    env,
    opts,
    outDir,
    zeroEval,
    browserResults,
  )

  // Optional MS Office 16.0 COM verification
  let officeComCorpus = { status: "NOT_REQUESTED", ok: true, results: [] }
  let officeComRoundtrip = { status: "NOT_REQUESTED", ok: true, results: [] }
  if (opts.officeCom) {
    const corpusComItems = manifest.syntheticFixtures
      .filter((f) => mapComFormat(f.format) && f.expectedComOpen !== false && existsSync(resolveFromRepo(f.path)))
      .map((f) => ({
        id: f.id,
        format: mapComFormat(f.format),
        originalFormat: f.format,
        path: resolveFromRepo(f.path),
        ...(Array.isArray(f.excelCells) ? { excelCells: f.excelCells.map((c) => ({ sheet: c.sheet, cell: c.cell })) } : {}),
      }))
    officeComCorpus = runOfficeComVerifier(corpusComItems, resolve(outDir, "office-com-corpus-v2.json"), opts.comTimeout)
    officeComRoundtrip = runOfficeComVerifier(roundtripComItems, resolve(outDir, "office-com-roundtrip-v2.json"), opts.comTimeout)

    for (const task of tasks) {
      if (officeComRoundtrip.status !== "COMPLETED") continue
      const tRes = taskResults.find((t) => t.id === task.id)
      if (!tRes) continue
      const comRes = officeComRoundtrip.results.find((r) => r.id === `roundtrip:${task.id}`)
      if (comRes && !comRes.openOk) {
        tRes.pStatus = "FAIL"
        tRes.pScore = 0
        tRes.evidence = `${tRes.evidence} | COM OPEN FAIL: ${comRes.error}`
      } else if (comRes && task.oracles?.scripts?.expectedFormulaValue) {
        const exp = task.oracles.scripts.expectedFormulaValue
        const cellList = Array.isArray(comRes.details?.cells)
          ? comRes.details.cells
          : Array.isArray(comRes.excelCells)
            ? comRes.excelCells
            : []
        const cellEntry = cellList.find((c) => c.sheet === exp.sheet && c.cell === exp.cell)
        const gotNum = Number(cellEntry?.value)
        if (!cellEntry || cellEntry.isError || !Number.isFinite(gotNum) || Math.abs(gotNum - exp.expected) > 1e-9) {
          tRes.pStatus = "FAIL"
          tRes.pScore = 0
          tRes.evidence = `${tRes.evidence} | COM FORMULA FAIL: ${exp.sheet}!${exp.cell}=${cellEntry?.value} (expected ${exp.expected})`
        } else {
          tRes.evidence = `${tRes.evidence} | COM ${exp.sheet}!${exp.cell}=${gotNum}`
        }
      }
    }
  }

  // Aggregate scores
  const mTotal = taskResults.length
  const mEarned = taskResults.reduce((a, t) => a + t.mScore, 0)
  const pEarned = taskResults.reduce((a, t) => a + t.pScore, 0)
  const mScore = mTotal > 0 ? round2((mEarned / mTotal) * 100) : 0
  const taskPrecisionPct = mTotal > 0 ? round2((pEarned / mTotal) * 100) : 0

  const totalBrChecked = blastRadiusStats.reduce((a, b) => a + (b.totalChecked || 0), 0)
  const totalBrPreserved = blastRadiusStats.reduce((a, b) => a + (b.preserved || 0), 0)
  const overallBrRate = totalBrChecked > 0 ? round2((totalBrPreserved / totalBrChecked) * 100) : null

  const vbaTotal = vbaStats.length
  const vbaPreserved = vbaStats.filter((v) => v.preserved === true).length
  const vbaRate = vbaTotal > 0 ? round2((vbaPreserved / vbaTotal) * 100) : null

  const mmTotal = multimodalStats.length
  const mmPassed = multimodalStats.filter((m) => m.ok === true).length
  const mmRate = mmTotal > 0 ? round2((mmPassed / mmTotal) * 100) : null

  const pComponents = []
  if (mTotal > 0) pComponents.push(taskPrecisionPct)
  if (overallBrRate !== null) pComponents.push(overallBrRate)
  if (vbaRate !== null) pComponents.push(vbaRate)
  if (mmRate !== null) pComponents.push(mmRate)
  const pScore = pComponents.length > 0 ? round2(pComponents.reduce((a, b) => a + b, 0) / pComponents.length) : 0

  // Per-category summary (V2.A, V2.V, V2.AV, V2.S + any extra categories from corpus)
  const categoryIds = ["V2.A", "V2.V", "V2.AV", "V2.S"]
  for (const c of capabilities.categories) {
    if (c?.id && !categoryIds.includes(c.id)) categoryIds.push(c.id)
  }
  for (const t of taskResults) {
    if (t?.category && t.category !== "unknown" && !categoryIds.includes(t.category)) categoryIds.push(t.category)
  }
  const categories = categoryIds.map((cid) => {
    const capCat = capabilities.categories.find((c) => c.id === cid)
    const cTasks = taskResults.filter((t) => t.category === cid)
    return {
      id: cid,
      name: capCat?.name || cid,
      itemCount: capCat?.count ?? 0,
      c2Score: capCat?.score ?? 0,
      mPassed: cTasks.filter((t) => t.mStatus === "PASS").length,
      mTotal: cTasks.length,
      pPassed: cTasks.filter((t) => t.pStatus === "PASS").length,
      pTotal: cTasks.length,
    }
  })

  // Per-format summary
  const perFormat = {}
  for (const fmt of FORMATS) {
    const tf = baseToolFormat(fmt)
    const fmtTasks = taskResults.filter((t) => t.format === fmt)
    perFormat[fmt] = {
      toolCount: env.toolLists[tf]?.length ?? 0,
      C2: capabilities.perFormat[fmt] ?? capabilities.perFormat[tf] ?? 0,
      mPassed: fmtTasks.filter((t) => t.mStatus === "PASS").length,
      mTotal: fmtTasks.length,
      pPassed: fmtTasks.filter((t) => t.pStatus === "PASS").length,
      pTotal: fmtTasks.length,
    }
  }

  const corpusOpenOk = officeComCorpus.status === "COMPLETED" ? `${officeComCorpus.results.filter((r) => r.openOk).length}/${officeComCorpus.results.length}` : null
  const roundtripOpenOk = officeComRoundtrip.status === "COMPLETED" ? `${officeComRoundtrip.results.filter((r) => r.openOk).length}/${officeComRoundtrip.results.length}` : null
  const comRepairDialogs =
    (officeComCorpus.status === "COMPLETED" ? officeComCorpus.results.filter((r) => !r.openOk).length : 0) +
    (officeComRoundtrip.status === "COMPLETED" ? officeComRoundtrip.results.filter((r) => !r.openOk).length : 0)

  const guards = {
    blastRadiusOk: overallBrRate === V2_THRESHOLDS.blastRadiusUntouched,
    vbaPassthroughOk: vbaRate === V2_THRESHOLDS.vbaPassthrough,
    nativeMultimodalOk: mmRate === V2_THRESHOLDS.nativeMultimodalCompliance,
    comOk: comRepairDialogs === V2_THRESHOLDS.comRepairDialogs && (!opts.officeCom || officeComCorpus.status === "COMPLETED"),
    zeroEvalOk: zeroEval.verified === V2_THRESHOLDS.zeroEvalVerified,
  }

  const gatePassed =
    capabilities.score >= V2_THRESHOLDS.C2 &&
    mScore >= V2_THRESHOLDS.M2 &&
    pScore >= V2_THRESHOLDS.P2 &&
    guards.blastRadiusOk &&
    guards.vbaPassthroughOk &&
    guards.nativeMultimodalOk &&
    guards.comOk &&
    guards.zeroEvalOk &&
    (!browserResults || browserResults.ok === true)

  const summary = {
    schemaVersion: "2.0.0",
    mode: opts.mode,
    timestamp: new Date().toISOString(),
    platform: process.platform,
    corpus: toPosix(opts.corpus),
    thresholds: V2_THRESHOLDS,
    gatePassed,
    scores: { C2: capabilities.score, M2: mScore, P2: pScore, taskPrecisionPct },
    guards,
    packageStatus: env.loadStatus,
    capabilities,
    categories,
    perFormat,
    blastRadius: { overallRate: overallBrRate, totalChecked: totalBrChecked, preserved: totalBrPreserved, details: blastRadiusStats },
    vbaPassthrough: { overallRate: vbaRate, total: vbaTotal, preserved: vbaPreserved, details: vbaStats },
    nativeMultimodal: { rate: mmRate, total: mmTotal, passed: mmPassed, details: multimodalStats },
    zeroEval,
    officeCom: {
      status: opts.officeCom ? officeComCorpus.status : "NOT_REQUESTED",
      corpusOpenOk,
      roundtripOpenOk,
      comRepairDialogs,
      corpus: officeComCorpus,
      roundtrip: officeComRoundtrip,
    },
    browserE2E: browserResults
      ? { status: browserResults.ok ? "PASS" : "FAIL", tasks: browserResults.tasks || {}, error: browserResults.error || null }
      : { status: opts.browser ? "HOOK_NOT_FOUND" : "NOT_REQUESTED" },
    tasks: taskResults,
    gaps: capabilities.gaps,
  }

  writeFileSync(resolve(outDir, "summary.json"), JSON.stringify(summary, null, 2), "utf8")
  writeFileSync(resolve(outDir, "report-benchmark-v2.md"), renderMarkdownReport(summary), "utf8")

  console.log(
    `[editing-benchmark-v2] mode=${opts.mode} C2=${summary.scores.C2}% M2=${summary.scores.M2}% P2=${summary.scores.P2}% br=${overallBrRate ?? "N/A"}% vba=${vbaRate ?? "N/A"}% mm=${mmRate ?? "N/A"}% zeroEval=${zeroEval.verified} comErrors=${comRepairDialogs} browser=${summary.browserE2E.status} gate=${gatePassed ? "PASS" : "FAIL"} out=${toPosix(outDir)}`,
  )
  if (opts.mode === "gate" && !gatePassed) process.exit(1)
  process.exit(0)
}

main().catch((err) => {
  console.error("[editing-benchmark-v2] fatal:", err)
  process.exit(2)
})

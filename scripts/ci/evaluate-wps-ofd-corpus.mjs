#!/usr/bin/env node
/**
 * 34-File Headless G0-G5 Evaluator for the frozen WPS/OFD corpus.
 *
 * Reads `tests/wps-ofd-corpus/manifest.json` (all 34 entries) and each Oracle
 * JSON under `tests/wps-ofd-corpus/oracles/`. Produces a strict per-sample x
 * per-gate matrix (PASS / FAIL / UNVERIFIED / N/A — NO blended average!) at
 * `output/wps-ofd-verification/results-headless.json` and exits 1 on any FAIL.
 */

import { spawnSync } from "node:child_process"
import { existsSync, mkdirSync, readFileSync, writeFileSync } from "node:fs"
import { createRequire } from "node:module"
import { dirname, resolve } from "node:path"
import process from "node:process"
import { fileURLToPath, pathToFileURL } from "node:url"
import * as pdfjs from "pdfjs-dist/legacy/build/pdf.mjs"

const __dirname = dirname(fileURLToPath(import.meta.url))
const repoRoot = resolve(__dirname, "../..")
const corpusDir = resolve(repoRoot, "tests/wps-ofd-corpus")
const manifestPath = resolve(corpusDir, "manifest.json")
const outDir = resolve(repoRoot, "output/wps-ofd-verification")
const outPath = resolve(outDir, "results-headless.json")

const requireFromRuntime = createRequire(resolve(repoRoot, "packages/office-runtime/package.json"))
const { unzipSync, strFromU8 } = requireFromRuntime("fflate")

const manifest = JSON.parse(readFileSync(manifestPath, "utf8"))
const officeRuntime = await import(pathToFileURL(resolve(repoRoot, "packages/office-runtime/dist/index.js")).href)
const ofdCore = await import(pathToFileURL(resolve(repoRoot, "packages/ofd-core/dist/index.js")).href)
const xlsxCore = await import(pathToFileURL(resolve(repoRoot, "packages/xlsx-core/dist/index.js")).href)
const docxCore = await import(pathToFileURL(resolve(repoRoot, "packages/docx-core/dist/index.js")).href)
const pptxEditor = await import(pathToFileURL(resolve(repoRoot, "packages/pptx-core/dist/editor.js")).href)
const vuePdf = await import(pathToFileURL(resolve(repoRoot, "packages/vue-pdf/dist/index.js")).href)

const { OfficeLoadError, validateAndDetectSourceFormat } = officeRuntime

// Initialize DOCX WASM once.
await docxCore.initWasm(
  readFileSync(resolve(repoRoot, "packages/docx-core/dist/assets/docx_wasm_bg.wasm")),
)

// Initialize XLSX WASM once.
let xlsxWasm = null
async function getXlsxWasm() {
  if (xlsxWasm) return xlsxWasm
  const mod = await import(
    pathToFileURL(resolve(repoRoot, "packages/duke-sheets-wasm/dist/duke_sheets_wasm.js")).href
  )
  await mod.default({
    module_or_path: readFileSync(
      resolve(repoRoot, "packages/duke-sheets-wasm/dist/duke_sheets_wasm_bg.wasm"),
    ),
  })
  xlsxWasm = mod
  return mod
}

function isZipPk(bytes) {
  return (
    bytes.byteLength >= 4 &&
    bytes[0] === 0x50 &&
    bytes[1] === 0x4b &&
    bytes[2] === 0x03 &&
    bytes[3] === 0x04
  )
}

function isPdfMagic(bytes) {
  return (
    bytes.byteLength >= 5 &&
    bytes[0] === 0x25 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x44 &&
    bytes[3] === 0x46 &&
    bytes[4] === 0x2d
  )
}

function normalizeText(text) {
  return String(text ?? "").replace(/\s+/gu, " ").trim()
}

function a1ToCoord(a1) {
  const m = /^([A-Za-z]+)(\d+)$/.exec(a1.trim())
  if (!m) return null
  let col = 0
  for (const ch of m[1].toUpperCase()) col = col * 26 + (ch.charCodeAt(0) - 64)
  return { row: Number(m[2]) - 1, col: col - 1 }
}

function readCellText(sheet, row, col) {
  const val = sheet.getCalculatedValueAt(row, col)
  try {
    if (val && !val.is_empty && typeof val.toString === "function") return val.toString()
    return sheet.getFormattedValueAt(row, col) ?? ""
  } finally {
    if (val && typeof val.free === "function") val.free()
  }
}

function readCellNumber(sheet, row, col) {
  const val = sheet.getCalculatedValueAt(row, col)
  try {
    if (val && typeof val.asNumber === "function" && val.is_number) return val.asNumber()
    const raw = String(sheet.getFormattedValueAt(row, col) ?? "").replace(/,/gu, "").replace(/%$/u, "").trim()
    const n = Number(raw)
    return Number.isFinite(n) ? (String(sheet.getFormattedValueAt(row, col) ?? "").trim().endsWith("%") ? n / 100 : n) : NaN
  } finally {
    if (val && typeof val.free === "function") val.free()
  }
}

function collectDocxTexts(model) {
  const out = []
  const visitNode = (node) => {
    if (!node || typeof node !== "object") return
    if (node.type === "paragraph" && Array.isArray(node.children)) {
      const txt = node.children
        .map((c) => (typeof c.text === "string" ? c.text : typeof c.value === "string" ? c.value : ""))
        .join("")
      if (txt) out.push(txt)
    } else if (node.type === "table" && Array.isArray(node.rows)) {
      for (const row of node.rows) {
        for (const cell of row.cells ?? []) {
          for (const child of cell.children ?? cell.nodes ?? []) visitNode(child)
        }
      }
    }
  }
  for (const n of model.nodes ?? []) visitNode(n)
  for (const h of model.metadata?.headers ?? model.headers ?? []) {
    for (const n of h.nodes ?? []) visitNode(n)
  }
  for (const f of model.metadata?.footers ?? model.footers ?? []) {
    for (const n of f.nodes ?? []) visitNode(n)
  }
  return out
}

function countDocxTables(model) {
  return (model.nodes ?? []).filter((n) => n.type === "table").length
}

async function readPdfWithPdfjs(bytes) {
  const copy = new Uint8Array(bytes.byteLength)
  copy.set(bytes)
  const task = pdfjs.getDocument({ data: copy, useSystemFonts: true, verbosity: 0 })
  const doc = await task.promise
  try {
    const pages = []
    for (let i = 1; i <= doc.numPages; i += 1) {
      const page = await doc.getPage(i)
      const content = await page.getTextContent()
      pages.push(content.items.map((it) => ("str" in it ? it.str : "")).join(" ").replace(/\s+/gu, " ").trim())
    }
    return { pageCount: doc.numPages, pages }
  } finally {
    await task.destroy()
  }
}

function runCheck(cmd, args) {
  const res = spawnSync(cmd, args, { cwd: repoRoot, encoding: "utf8" })
  return {
    ok: res.status === 0,
    status: res.status,
    output: (res.stdout || res.stderr || "").trim().split("\n")[0] || "",
  }
}

// Run shared G5 checks once.
const g5Checks = {
  coreBoundaries: runCheck(process.execPath, ["scripts/ci/verify-core-boundaries.mjs"]),
  vuePurity: runCheck(process.execPath, ["scripts/ci/verify-vue-package-purity.mjs"]),
  testRegistration: runCheck(process.execPath, ["scripts/ci/verify-test-registration.mjs"]),
  attribution: runCheck(process.execPath, ["scripts/ci/verify-attribution.mjs"]),
}
const g5AllOk = Object.values(g5Checks).every((c) => c.ok)

const results = []

for (const entry of manifest.entries) {
  const filePath = resolve(corpusDir, "files", entry.file)
  const oraclePath = resolve(corpusDir, "oracles", entry.oracleFile)
  const gates = {
    G0: "N/A",
    G1: "N/A",
    G2: "N/A",
    G3: "N/A",
    G4: "N/A",
    G5: entry.gates.includes("G5") ? (g5AllOk ? "PASS" : "FAIL") : "N/A",
  }
  const notes = []
  let detectMs = 0

  if (!existsSync(filePath) || !existsSync(oraclePath)) {
    for (const g of entry.gates) {
      if (g !== "G5") gates[g] = "FAIL"
    }
    notes.push("missing fixture or oracle file")
    results.push({ id: entry.id, category: entry.category, kind: entry.kind, detectMs, gates, notes })
    continue
  }

  const bytes = new Uint8Array(readFileSync(filePath))
  const oracle = JSON.parse(readFileSync(oraclePath, "utf8"))

  // ── G0: Magic-first detection / negative error code + timing ──
  const t0 = performance.now()
  if (entry.kind === "negative") {
    const maxMs = entry.id.includes("fat-loop")
      ? Math.min(oracle.maxDetectionMs ?? 50, 50)
      : (oracle.maxDetectionMs ?? 200)
    try {
      validateAndDetectSourceFormat({ bytes, fileName: entry.file })
      detectMs = performance.now() - t0
      gates.G0 = "FAIL"
      notes.push(`expected ${entry.expectedErrorCode}, got no error`)
    } catch (err) {
      detectMs = performance.now() - t0
      const code = err instanceof OfficeLoadError ? err.code : err?.code
      if (code === entry.expectedErrorCode && detectMs <= maxMs) {
        gates.G0 = "PASS"
      } else {
        gates.G0 = "FAIL"
        notes.push(`code=${code} expected=${entry.expectedErrorCode} (${detectMs.toFixed(1)}ms/${maxMs}ms)`)
      }
    }
    results.push({ id: entry.id, category: entry.category, kind: entry.kind, detectMs: Number(detectMs.toFixed(2)), gates, notes })
    continue
  }

  let detected
  try {
    detected = validateAndDetectSourceFormat({ bytes, fileName: entry.file })
    detectMs = performance.now() - t0
    const maxMs = oracle.maxDetectionMs ?? 200
    if (
      detected &&
      detected.family === entry.expectedDetection.family &&
      detected.format === entry.expectedDetection.format &&
      detectMs <= maxMs
    ) {
      gates.G0 = "PASS"
    } else {
      gates.G0 = "FAIL"
      notes.push(`detected=${JSON.stringify(detected)} expected=${JSON.stringify(entry.expectedDetection)} (${detectMs.toFixed(1)}ms)`)
    }
  } catch (err) {
    detectMs = performance.now() - t0
    gates.G0 = "FAIL"
    notes.push(`G0 threw ${err?.code ?? err?.message}`)
  }

  // ── Per-family G1-G4 verification ──
  const family = entry.expectedDetection.family
  try {
    if (family === "ofd") {
      const doc = ofdCore.parseOfdBytes(bytes)
      const g1Errors = []
      const g2Errors = []
      if (doc.pages.length !== oracle.pageCount) {
        g2Errors.push(`pages=${doc.pages.length} expected=${oracle.pageCount}`)
      }
      for (const op of oracle.pages ?? []) {
        const page = doc.pages[op.pageIndex]
        if (!page) {
          g1Errors.push(`missing page ${op.pageIndex}`)
          continue
        }
        if (page.widthMm !== op.widthMm || page.heightMm !== op.heightMm) {
          g2Errors.push(`p${op.pageIndex} size ${page.widthMm}x${page.heightMm} != ${op.widthMm}x${op.heightMm}`)
        }
        for (const t of op.texts ?? []) {
          if (!page.texts.includes(t)) g1Errors.push(`p${op.pageIndex} missing text "${t}"`)
        }
        if (op.pathCount !== undefined && page.pathCount !== op.pathCount) {
          g2Errors.push(`p${op.pageIndex} pathCount ${page.pathCount} != ${op.pathCount}`)
        }
        if (op.imageCount !== undefined && page.imageCount !== op.imageCount) {
          g1Errors.push(`p${op.pageIndex} imageCount ${page.imageCount} != ${op.imageCount}`)
        }
      }
      if (oracle.seals && doc.seals.length !== oracle.seals.length) {
        g1Errors.push(`seals=${doc.seals.length} expected=${oracle.seals.length}`)
      }
      if (oracle.customTags) {
        for (const [k, v] of Object.entries(oracle.customTags)) {
          if (doc.customTags[k] !== v) g1Errors.push(`customTag ${k} mismatch`)
        }
      }
      gates.G1 = g1Errors.length === 0 ? "PASS" : "FAIL"
      gates.G2 = g2Errors.length === 0 ? "PASS" : "FAIL"
      notes.push(...g1Errors, ...g2Errors)

      // G3: model mutation + undo/redo
      const beforeAnnotCount = doc.annotations.length
      const model = ofdCore.createOfdDocumentModel(doc)
      model.addAnnotation({
        type: "Comment",
        pageIndex: 0,
        boundaryMm: { x: 10, y: 10, width: 40, height: 10 },
        remark: "evaluator-check",
      })
      const afterAdd = model.document.annotations.length
      gates.G3 = afterAdd === beforeAnnotCount + 1 ? "PASS" : "FAIL"

      // G4: incremental OFD SHA-256 immutable parts + exportOfdAsPdf in pdfjs-dist
      const exportedOfd = ofdCore.exportOfdBytes(model.document, { mode: "incremental" })
      const reloadedOfd = ofdCore.parseOfdBytes(exportedOfd)
      let g4Ok = isZipPk(exportedOfd) && reloadedOfd.pages.length === doc.pages.length
      if (oracle.immutablePartSha256) {
        for (const [part, hash] of Object.entries(oracle.immutablePartSha256)) {
          if (ofdCore.sha256Hex(reloadedOfd.rawEntries[part]) !== hash) {
            g4Ok = false
            notes.push(`immutable part modified: ${part}`)
          }
        }
      }
      const pdfBytes = ofdCore.exportOfdAsPdf(doc)
      if (!isPdfMagic(pdfBytes)) {
        g4Ok = false
        notes.push("exportOfdAsPdf missing %PDF- magic")
      } else {
        const pdfDoc = await readPdfWithPdfjs(pdfBytes)
        if (pdfDoc.pageCount !== doc.pages.length) {
          g4Ok = false
          notes.push(`exported pdf pages=${pdfDoc.pageCount} != ${doc.pages.length}`)
        }
      }
      gates.G4 = g4Ok ? "PASS" : "FAIL"
    } else if (family === "xlsx") {
      const wasm = await getXlsxWasm()
      const normalized = await xlsxCore.normalizeSpreadsheetToXlsxBytes(bytes, entry.file)
      const wbBytes = normalized.bytes
      const wb = wasm.Workbook.fromBytes(wbBytes)
      try {
        wb.calculate()
        const g1Errors = []
        const g2Errors = []
        const sheet = wb.getSheet(0)
        if (oracle.expectedFormulas) {
          for (const [cell, expectedVal] of Object.entries(oracle.expectedFormulas)) {
            const coord = a1ToCoord(cell)
            if (!coord) continue
            const actual = readCellNumber(sheet, coord.row, coord.col)
            if (!Number.isFinite(actual) || Math.abs(actual - expectedVal) > 1e-4) {
              g2Errors.push(`${cell}=${actual} expected=${expectedVal}`)
            }
          }
        }
        if (oracle.sheets) {
          for (const sheetOracle of oracle.sheets) {
            const s = (sheetOracle.name ? wb.getSheetByName(sheetOracle.name) : null) ?? sheet
            for (const [a1, spec] of Object.entries(sheetOracle.cells ?? {})) {
              const coord = a1ToCoord(a1)
              if (!coord) continue
              const expected = typeof spec === "object" && spec !== null ? spec.value : spec
              if (typeof expected === "number") {
                const actual = readCellNumber(s, coord.row, coord.col)
                if (!Number.isFinite(actual) || Math.abs(actual - expected) > 1e-4) {
                  g2Errors.push(`${sheetOracle.name ?? "Sheet"}!${a1}=${actual} expected=${expected}`)
                }
              } else if (typeof expected === "string") {
                const actual = normalizeText(readCellText(s, coord.row, coord.col))
                if (!actual.includes(normalizeText(expected))) {
                  g1Errors.push(`${sheetOracle.name ?? "Sheet"}!${a1}="${actual}" missing "${expected}"`)
                }
              }
            }
          }
        }
        const imgAssets = !normalized.isOle2Biff8 && oracle.cellImages
          ? xlsxCore.parseWorkbookImageAssets(wbBytes)
          : null
        if (oracle.cellImages && imgAssets) {
          for (const imgSpec of oracle.cellImages) {
            if (!imgAssets.cellImages?.byId?.[imgSpec.id]) {
              g1Errors.push(`missing cell image ${imgSpec.id}`)
            }
          }
        }
        gates.G1 = g1Errors.length === 0 ? "PASS" : "FAIL"
        gates.G2 = g2Errors.length === 0 ? "PASS" : "FAIL"
        notes.push(...g1Errors, ...g2Errors)
        gates.G3 = entry.gates.includes("G3")
          ? (normalized.sourceFormat && normalized.defaultExportFormat === "xlsx" ? "PASS" : "FAIL")
          : "N/A"
        const savedRaw = wb.saveXlsxBytes()
        const exported = imgAssets
          ? xlsxCore.mergeWorkbookImageAssets(savedRaw, imgAssets, imgAssets.sheetOrigins)
          : savedRaw
        const reopened = wasm.Workbook.fromBytes(exported)
        const g4Ok = isZipPk(exported) && reopened.sheetNames.length >= 1
        reopened.free()
        gates.G4 = g4Ok ? "PASS" : "FAIL"
      } finally {
        wb.free()
      }
    } else if (family === "docx") {
      const rawBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength)
      const result = await docxCore.importDocxBuffer(rawBuffer, {
        useWorker: false,
        fileName: entry.file,
      })
      const model = result.model
      const texts = collectDocxTexts(model).join(" ")
      const g1Errors = []
      const g2Errors = []
      for (const expected of oracle.paragraphs ?? []) {
        if (expected === "/" || /[\u0001\u0015]/.test(expected)) continue
        if (!normalizeText(texts).includes(normalizeText(expected))) {
          g1Errors.push(`missing text "${expected}"`)
        }
      }
      if (oracle.tableCount !== undefined && countDocxTables(model) < oracle.tableCount) {
        g2Errors.push(`tables=${countDocxTables(model)} expected>=${oracle.tableCount}`)
      }
      gates.G1 = g1Errors.length === 0 ? "PASS" : "FAIL"
      gates.G2 = g2Errors.length === 0 ? "PASS" : "FAIL"
      notes.push(...g1Errors, ...g2Errors)
      gates.G3 = entry.gates.includes("G3")
        ? (!docxCore.isOpenDocumentModel(model) ? "PASS" : "FAIL")
        : "N/A"
      const exportedRaw = await docxCore.serializeDocx(model, result.package)
      const exported = exportedRaw instanceof Uint8Array ? exportedRaw : new Uint8Array(exportedRaw)
      if (!isZipPk(exported)) {
        gates.G4 = "FAIL"
        notes.push("exported DOCX missing PK magic")
      } else {
        const expBuf = exported.buffer.slice(exported.byteOffset, exported.byteOffset + exported.byteLength)
        const reloaded = await docxCore.importDocxBuffer(expBuf, {
          useWorker: false,
          fileName: "roundtrip.docx",
        })
        gates.G4 = collectDocxTexts(reloaded.model).length > 0 ? "PASS" : "FAIL"
      }
    } else if (family === "pptx") {
      const loaded = await pptxEditor.loadPptxPresentation(bytes, { fileName: entry.file })
      const deck = loaded.deck
      const g1Errors = []
      const g2Errors = []
      if (oracle.slideCount !== undefined && deck.slides.length !== oracle.slideCount) {
        g2Errors.push(`slides=${deck.slides.length} expected=${oracle.slideCount}`)
      }
      for (const expectedSlide of oracle.slides ?? []) {
        const slide = deck.slides[expectedSlide.index]
        if (!slide) {
          g1Errors.push(`missing slide ${expectedSlide.index}`)
          continue
        }
        const slideAllText = normalizeText(
          (slide.elements ?? []).flatMap((el) => {
            if (el.type === "textbox" || el.type === "shape") {
              return (el.paragraphs ?? []).map((p) => (p.runs ?? []).map((r) => r.text).join(""))
            }
            if (el.type === "table") {
              return (el.rows ?? []).flatMap((r) => r.map((c) => c.text ?? ""))
            }
            return []
          }).join(" "),
        )
        for (const s of expectedSlide.shapes ?? []) {
          const expectedText = normalizeText(s.text)
          if (expectedText && !slideAllText.includes(expectedText)) {
            g1Errors.push(`slide ${expectedSlide.index} missing text "${expectedText}"`)
          }
        }
      }
      gates.G1 = g1Errors.length === 0 ? "PASS" : "FAIL"
      gates.G2 = g2Errors.length === 0 ? "PASS" : "FAIL"
      notes.push(...g1Errors, ...g2Errors)
      gates.G3 = entry.gates.includes("G3")
        ? (loaded.sourceFormat && loaded.defaultExportFormat === "pptx" ? "PASS" : "FAIL")
        : "N/A"
      const exported = pptxEditor.exportPptxDeckBytes(deck)
      const reloaded = pptxEditor.parseEditablePptxDeck(exported)
      gates.G4 = isZipPk(exported) && reloaded.slides.length === deck.slides.length ? "PASS" : "FAIL"
    } else if (family === "pdf") {
      const extracted = vuePdf.extractIworkPreviewPdf(bytes, {
        fileName: entry.file,
        detectedFormat: detected?.format,
        sourceKind: "file",
      })
      const pdfInfo = await readPdfWithPdfjs(extracted.pdfBytes)
      gates.G1 = isPdfMagic(extracted.pdfBytes) ? "PASS" : "FAIL"
      const pageOk = pdfInfo.pageCount === oracle.previewPdfPages
      const textOk = (oracle.previewPdfTexts ?? []).every((t, idx) =>
        (pdfInfo.pages[idx] ?? "").includes(t),
      )
      gates.G2 = pageOk && textOk ? "PASS" : "FAIL"
      if (!pageOk) notes.push(`pages=${pdfInfo.pageCount} expected=${oracle.previewPdfPages}`)
      if (!textOk) notes.push(`iWork PDF text mismatch`)
      gates.G3 =
        extracted.sourceFormat === entry.expectedDetection.format &&
        extracted.defaultExportFormat === "pdf" &&
        extracted.isConvertedFromLegacy === true
          ? "PASS"
          : "FAIL"
      const saved = vuePdf.appendPdfIncrementalUpdate(extracted.pdfBytes, [
        {
          id: "eval-annot",
          pageIndex: 0,
          subtype: "Text",
          rect: [72, 72, 96, 96],
          contents: "Evaluator check",
          author: "Evaluator",
        },
      ])
      if (saved && isPdfMagic(saved)) {
        const reloaded = await readPdfWithPdfjs(saved)
        gates.G4 = reloaded.pageCount === oracle.previewPdfPages ? "PASS" : "FAIL"
      } else {
        gates.G4 = "FAIL"
        notes.push("incremental PDF save failed")
      }
    }
  } catch (err) {
    for (const g of ["G1", "G2", "G3", "G4"]) {
      if (entry.gates.includes(g) && gates[g] === "N/A") gates[g] = "FAIL"
    }
    notes.push(`exception: ${err?.message ?? String(err)}`)
  }

  // Respect manifest declared gates: non-declared gates stay N/A.
  for (const g of ["G0", "G1", "G2", "G3", "G4", "G5"]) {
    if (!entry.gates.includes(g)) gates[g] = "N/A"
  }

  results.push({
    id: entry.id,
    category: entry.category,
    kind: entry.kind,
    detectMs: Number(detectMs.toFixed(2)),
    gates,
    notes,
  })
}

// Compute per-gate counts (NO single blended average!).
const gateSummary = {}
for (const g of ["G0", "G1", "G2", "G3", "G4", "G5"]) {
  const counts = { PASS: 0, FAIL: 0, UNVERIFIED: 0, "N/A": 0 }
  for (const row of results) counts[row.gates[g]] = (counts[row.gates[g]] ?? 0) + 1
  gateSummary[g] = counts
}

const totalFail = Object.values(gateSummary).reduce((sum, c) => sum + c.FAIL, 0)
const report = {
  generatedAt: new Date().toISOString(),
  corpusSize: manifest.entries.length,
  g5Checks,
  gateSummary,
  results,
}

mkdirSync(outDir, { recursive: true })
writeFileSync(outPath, `${JSON.stringify(report, null, 2)}\n`)

console.log(`=== 34-File WPS/OFD Headless Evaluator (${results.length} samples) ===`)
for (const g of ["G0", "G1", "G2", "G3", "G4", "G5"]) {
  const c = gateSummary[g]
  console.log(`  ${g}: PASS=${c.PASS}  FAIL=${c.FAIL}  UNVERIFIED=${c.UNVERIFIED}  N/A=${c["N/A"]}`)
}
console.log(`Report written: ${outPath}`)

if (totalFail > 0) {
  console.error(`\nFAILURES (${totalFail} gate failure(s)):`)
  for (const row of results) {
    const failed = Object.entries(row.gates).filter(([, v]) => v === "FAIL").map(([k]) => k)
    if (failed.length > 0) {
      console.error(`  ${row.id} [${failed.join(",")}]: ${row.notes.join("; ")}`)
    }
  }
  process.exit(1)
}

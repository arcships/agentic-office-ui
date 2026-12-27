import type { OfficeFormat } from "@arcships/office-interaction"
import { validateXmlWellFormed } from "./raw-xml"
import {
  decodeUtf8,
  detectPackageFormat,
  dirnameZip,
  getXmlAttr,
  isPdfBytes,
  isZipBytes,
  normalizeZipPath,
  resolvePackageRelativePath,
  unzipArchive,
} from "./zip-utils"

export type ValidationSeverity = "error" | "warning" | "info"

export interface ValidationIssue {
  code: string
  severity: ValidationSeverity
  part?: string
  location?: string
  message: string
}

export interface ValidationReport {
  ok: boolean
  format: OfficeFormat | "unknown"
  issueCount: number
  errorCount: number
  warningCount: number
  issues: ValidationIssue[]
}

const EXCEL_ERROR_TOKENS = new Map<string, string>([
  ["#DIV/0!", "FORMULA_DIV0"],
  ["#REF!", "FORMULA_REF"],
  ["#NAME?", "FORMULA_NAME"],
  ["#VALUE!", "FORMULA_ERROR"],
  ["#N/A", "FORMULA_ERROR"],
  ["#NUM!", "FORMULA_ERROR"],
  ["#NULL!", "FORMULA_ERROR"],
])

function isXmlOrRels(part: string): boolean {
  const lower = part.toLowerCase()
  return lower.endsWith(".xml") || lower.endsWith(".rels")
}

function getRelsOwnerDir(relsPart: string): string {
  const norm = normalizeZipPath(relsPart)
  if (norm === "_rels/.rels") return ""
  const idx = norm.lastIndexOf("/_rels/")
  if (idx === -1) return dirnameZip(norm)
  return norm.slice(0, idx)
}

function parseRelationships(xml: string): Array<{ id: string; type: string; target: string; targetMode: string }> {
  const rels: Array<{ id: string; type: string; target: string; targetMode: string }> = []
  const regex = /<(?:\w+:)?Relationship\b([^>]*?)\/?\s*>/giu
  let match: RegExpExecArray | null
  while ((match = regex.exec(xml)) !== null) {
    const attrs = match[1] ?? ""
    const id = getXmlAttr(attrs, "Id") ?? ""
    const type = getXmlAttr(attrs, "Type") ?? ""
    const target = getXmlAttr(attrs, "Target") ?? ""
    const targetMode = getXmlAttr(attrs, "TargetMode") ?? "Internal"
    rels.push({ id, type, target, targetMode })
  }
  return rels
}

function validateOoxmlContentTypes(
  entries: Map<string, Uint8Array>,
  format: OfficeFormat,
  issues: ValidationIssue[],
): void {
  const ctBytes = entries.get("[Content_Types].xml")
  if (!ctBytes) {
    issues.push({
      code: "MISSING_CONTENT_TYPE",
      severity: "error",
      part: "[Content_Types].xml",
      message: "Missing required [Content_Types].xml part.",
    })
    return
  }
  const ctXml = decodeUtf8(ctBytes)
  const overrides = new Set<string>()
  const overrideRegex = /<(?:\w+:)?Override\b([^>]*?)\/?\s*>/giu
  let match: RegExpExecArray | null
  while ((match = overrideRegex.exec(ctXml)) !== null) {
    const partName = getXmlAttr(match[1] ?? "", "PartName")
    if (partName) {
      overrides.add(partName.toLowerCase())
    }
  }

  const requiredMainParts: Record<string, string> = {
    docx: "/word/document.xml",
    xlsx: "/xl/workbook.xml",
    pptx: "/ppt/presentation.xml",
  }
  const requiredMain = requiredMainParts[format]
  if (requiredMain && entries.has(requiredMain.slice(1)) && !overrides.has(requiredMain.toLowerCase())) {
    issues.push({
      code: "MISSING_CONTENT_TYPE",
      severity: "error",
      part: "[Content_Types].xml",
      location: requiredMain,
      message: `[Content_Types].xml omits required Override entry for ${requiredMain}.`,
    })
  }
}

function validateOoxmlRelationships(
  entries: Map<string, Uint8Array>,
  issues: ValidationIssue[],
): void {
  const entryLowerSet = new Set<string>(Array.from(entries.keys(), (k) => normalizeZipPath(k).toLowerCase()))
  for (const [part, bytes] of entries) {
    if (!part.toLowerCase().endsWith(".rels")) continue
    const xml = decodeUtf8(bytes)
    const ownerDir = getRelsOwnerDir(part)
    for (const rel of parseRelationships(xml)) {
      if (rel.targetMode.toLowerCase() === "external") continue
      if (!rel.target) continue
      const targetNoFragment = rel.target.split("#")[0] ?? ""
      if (!targetNoFragment) continue
      const resolved = resolvePackageRelativePath(ownerDir, targetNoFragment)
      if (!entryLowerSet.has(resolved.toLowerCase())) {
        issues.push({
          code: "BROKEN_RELATIONSHIP",
          severity: "error",
          part,
          location: rel.id || targetNoFragment,
          message: `Relationship "${rel.id}" targets missing part "${resolved}" (raw Target="${rel.target}").`,
        })
      }
    }
  }
}

function validateDocxSemantics(entries: Map<string, Uint8Array>, issues: ValidationIssue[]): void {
  const docBytes = entries.get("word/document.xml")
  if (!docBytes) return
  const xml = decodeUtf8(docBytes)

  // Skip structural semantic checks if document.xml itself is malformed.
  if (!validateXmlWellFormed(xml).ok) return

  // Empty headings check (F04).
  const pRegex = /<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/gu
  let pMatch: RegExpExecArray | null
  let pIndex = 0
  while ((pMatch = pRegex.exec(xml)) !== null) {
    pIndex += 1
    const body = pMatch[1] ?? ""
    const styleMatch = /<w:pStyle\b[^>]*\bw:val="([^"]+)"/u.exec(body)
    if (styleMatch && /^Heading\d*$/iu.test(styleMatch[1]!)) {
      const texts: string[] = []
      const tRegex = /<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/gu
      let tMatch: RegExpExecArray | null
      while ((tMatch = tRegex.exec(body)) !== null) {
        texts.push(tMatch[1] ?? "")
      }
      if (texts.join("").trim().length === 0) {
        issues.push({
          code: "EMPTY_HEADING",
          severity: "warning",
          part: "word/document.xml",
          location: `/body/p[${pIndex}]`,
          message: `Empty ${styleMatch[1]} paragraph at /body/p[${pIndex}].`,
        })
      }
    }
  }

  // Table cell must contain at least one <w:p> (or nested <w:tbl>) (F04).
  const tblRegex = /<w:tbl(?:\s[^>]*)?>([\s\S]*?)<\/w:tbl>/gu
  let tblMatch: RegExpExecArray | null
  let tblIndex = 0
  while ((tblMatch = tblRegex.exec(xml)) !== null) {
    tblIndex += 1
    const tblXml = tblMatch[1] ?? ""
    const tcRegex = /<w:tc(?:\s[^>]*)?>([\s\S]*?)<\/w:tc>/gu
    let tcMatch: RegExpExecArray | null
    let tcIndex = 0
    while ((tcMatch = tcRegex.exec(tblXml)) !== null) {
      tcIndex += 1
      const tcBody = tcMatch[1] ?? ""
      if (!/<w:p(?:\s[^>]*)?\/?>/u.test(tcBody) && !/<w:p(?:\s[^>]*)?>/u.test(tcBody)) {
        issues.push({
          code: "BROKEN_TABLE",
          severity: "error",
          part: "word/document.xml",
          location: `/body/tbl[${tblIndex}]/tc[${tcIndex}]`,
          message: `Table cell <w:tc> at tbl[${tblIndex}]/tc[${tcIndex}] is missing required child <w:p>.`,
        })
      }
    }
  }
}

function buildXlsxSheetPartToName(entries: Map<string, Uint8Array>): Map<string, string> {
  const map = new Map<string, string>()
  const wbBytes = entries.get("xl/workbook.xml")
  const relsBytes = entries.get("xl/_rels/workbook.xml.rels")
  if (!wbBytes || !relsBytes) return map
  const wbXml = decodeUtf8(wbBytes)
  const relsXml = decodeUtf8(relsBytes)
  const relTargets = new Map<string, string>()
  for (const rel of parseRelationships(relsXml)) {
    relTargets.set(rel.id, resolvePackageRelativePath("xl", rel.target))
  }
  const sheetRegex = /<(?:\w+:)?sheet\b([^>]*?)\/?\s*>/giu
  let match: RegExpExecArray | null
  while ((match = sheetRegex.exec(wbXml)) !== null) {
    const attrs = match[1] ?? ""
    const name = getXmlAttr(attrs, "name")
    const rId = getXmlAttr(attrs, "r:id")
    if (name && rId) {
      const target = relTargets.get(rId)
      if (target) map.set(normalizeZipPath(target).toLowerCase(), name)
    }
  }
  return map
}

function validateXlsxFormulas(entries: Map<string, Uint8Array>, issues: ValidationIssue[]): void {
  const sheetNames = buildXlsxSheetPartToName(entries)
  for (const [part, bytes] of entries) {
    const lower = part.toLowerCase()
    if (!lower.startsWith("xl/worksheets/") || !lower.endsWith(".xml")) continue
    const xml = decodeUtf8(bytes)
    if (!validateXmlWellFormed(xml).ok) continue
    const sheetName = sheetNames.get(lower) ?? part

    const cellRegex = /<(?:\w+:)?c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/(?:\w+:)?c>)/giu
    let cMatch: RegExpExecArray | null
    while ((cMatch = cellRegex.exec(xml)) !== null) {
      const attrs = cMatch[1] ?? ""
      const inner = cMatch[2] ?? ""
      const ref = getXmlAttr(attrs, "r") ?? "?"
      const cellType = getXmlAttr(attrs, "t") ?? ""
      const vMatch = /<(?:\w+:)?v(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?v>/iu.exec(inner)
      const fMatch = /<(?:\w+:)?f(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?f>/iu.exec(inner)
      const vText = (vMatch?.[1] ?? "").trim()
      const fText = (fMatch?.[1] ?? "").trim()

      let code = EXCEL_ERROR_TOKENS.get(vText)
      let detail = vText
      if (!code && cellType === "e") {
        code = "FORMULA_ERROR"
        detail = vText || fText || "error"
      }
      if (!code && fText.includes("#REF!")) {
        code = "FORMULA_REF"
        detail = fText
      }
      if (code) {
        issues.push({
          code,
          severity: "error",
          part,
          location: `${sheetName}!${ref}`,
          message: `Cell ${sheetName}!${ref} has formula error ${detail}${fText ? ` (formula: =${fText})` : ""}.`,
        })
      }
    }
  }
}

interface Box2D {
  id: string
  name: string
  x: number
  y: number
  cx: number
  cy: number
}

function validatePptxSemantics(entries: Map<string, Uint8Array>, issues: ValidationIssue[]): void {
  const presBytes = entries.get("ppt/presentation.xml")
  let slideCx = 12_192_000
  let slideCy = 6_858_000

  if (presBytes) {
    const presXml = decodeUtf8(presBytes)
    if (validateXmlWellFormed(presXml).ok) {
      const szMatch = /<p:sldSz\b([^>]*?)\/?\s*>/u.exec(presXml)
      if (szMatch) {
        const cx = Number(getXmlAttr(szMatch[1] ?? "", "cx"))
        const cy = Number(getXmlAttr(szMatch[1] ?? "", "cy"))
        if (Number.isFinite(cx) && cx > 0) slideCx = cx
        if (Number.isFinite(cy) && cy > 0) slideCy = cy
      }

      // Check sldId -> presentation.xml.rels (F09).
      const relsBytes = entries.get("ppt/_rels/presentation.xml.rels")
      const relIds = new Set<string>()
      if (relsBytes) {
        for (const rel of parseRelationships(decodeUtf8(relsBytes))) {
          relIds.add(rel.id)
        }
      }
      const sldIdRegex = /<p:sldId\b([^>]*?)\/?\s*>/gu
      let m: RegExpExecArray | null
      while ((m = sldIdRegex.exec(presXml)) !== null) {
        const attrs = m[1] ?? ""
        const rId = getXmlAttr(attrs, "r:id")
        if (rId && !relIds.has(rId)) {
          issues.push({
            code: "MISSING_SLIDE_REL",
            severity: "error",
            part: "ppt/presentation.xml",
            location: rId,
            message: `Slide reference r:id="${rId}" in ppt/presentation.xml is missing from ppt/_rels/presentation.xml.rels.`,
          })
        }
      }
    }
  }

  // Layout overflow & overlap checks across slides (F08).
  for (const [part, bytes] of entries) {
    const lower = part.toLowerCase()
    if (!lower.startsWith("ppt/slides/slide") || !lower.endsWith(".xml") || lower.includes("_rels/")) {
      continue
    }
    const xml = decodeUtf8(bytes)
    if (!validateXmlWellFormed(xml).ok) continue

    const boxes: Box2D[] = []
    const spRegex = /<p:(sp|graphicFrame)\b[^>]*>([\s\S]*?)<\/p:\1>/gu
    let spMatch: RegExpExecArray | null
    while ((spMatch = spRegex.exec(xml)) !== null) {
      const tag = spMatch[1]!
      const body = spMatch[2] ?? ""
      const cNvPrMatch = /<p:cNvPr\b([^>]*?)\/?\s*>/u.exec(body)
      const id = cNvPrMatch ? (getXmlAttr(cNvPrMatch[1] ?? "", "id") ?? "?") : "?"
      const name = cNvPrMatch ? (getXmlAttr(cNvPrMatch[1] ?? "", "name") ?? id) : id
      const xfrmPattern =
        tag === "graphicFrame"
          ? /<p:xfrm\b[^>]*>([\s\S]*?)<\/p:xfrm>/u
          : /<a:xfrm\b[^>]*>([\s\S]*?)<\/a:xfrm>/u
      const xfrmMatch = xfrmPattern.exec(body)
      if (!xfrmMatch) continue
      const xfrm = xfrmMatch[1] ?? ""
      const offMatch = /<a:off\b([^>]*?)\/?\s*>/u.exec(xfrm)
      const extMatch = /<a:ext\b([^>]*?)\/?\s*>/u.exec(xfrm)
      if (!offMatch || !extMatch) continue
      const x = Number(getXmlAttr(offMatch[1] ?? "", "x"))
      const y = Number(getXmlAttr(offMatch[1] ?? "", "y"))
      const cx = Number(getXmlAttr(extMatch[1] ?? "", "cx"))
      const cy = Number(getXmlAttr(extMatch[1] ?? "", "cy"))
      if (![x, y, cx, cy].every(Number.isFinite) || cx <= 0 || cy <= 0) continue
      boxes.push({ id, name, x, y, cx, cy })
    }

    const tolerance = 1000
    for (const box of boxes) {
      if (
        box.x < -tolerance ||
        box.y < -tolerance ||
        box.x + box.cx > slideCx + tolerance ||
        box.y + box.cy > slideCy + tolerance
      ) {
        issues.push({
          code: "LAYOUT_OVERFLOW",
          severity: "error",
          part,
          location: box.name || box.id,
          message: `Shape "${box.name}" (id=${box.id}) overflows slide bounds (${box.x}+${box.cx} > ${slideCx} or ${box.y}+${box.cy} > ${slideCy} EMU).`,
        })
      }
    }

    for (let i = 0; i < boxes.length; i += 1) {
      for (let j = i + 1; j < boxes.length; j += 1) {
        const a = boxes[i]!
        const b = boxes[j]!
        const ox = Math.max(0, Math.min(a.x + a.cx, b.x + b.cx) - Math.max(a.x, b.x))
        const oy = Math.max(0, Math.min(a.y + a.cy, b.y + b.cy) - Math.max(a.y, b.y))
        const overlapArea = ox * oy
        if (overlapArea <= 0) continue
        const minArea = Math.min(a.cx * a.cy, b.cx * b.cy)
        const ratio = minArea > 0 ? overlapArea / minArea : 0
        if (ratio > 0.5) {
          issues.push({
            code: "LAYOUT_OVERLAP",
            severity: "error",
            part,
            location: `${a.name} vs ${b.name}`,
            message: `Shapes "${a.name}" (id=${a.id}) and "${b.name}" (id=${b.id}) overlap by ${Math.round(ratio * 100)}% of the smaller shape area.`,
          })
        }
      }
    }
  }
}

function validateOfdResources(entries: Map<string, Uint8Array>, issues: ValidationIssue[]): void {
  const ofdBytes = entries.get("OFD.xml")
  if (!ofdBytes) {
    issues.push({
      code: "MISSING_OFD_ROOT",
      severity: "error",
      part: "OFD.xml",
      message: "Missing required OFD.xml root descriptor.",
    })
    return
  }
  const ofdXml = decodeUtf8(ofdBytes)
  const docRootMatch = /<(?:\w+:)?DocRoot(?:\s[^>]*)?>\s*([^<]+?)\s*<\/(?:\w+:)?DocRoot>/iu.exec(ofdXml)
  const docRootPath = normalizeZipPath(docRootMatch?.[1] ?? "Doc_0/Document.xml")
  const docBytes = entries.get(docRootPath)
  if (!docBytes) {
    issues.push({
      code: "MISSING_OFD_RESOURCE",
      severity: "error",
      part: "OFD.xml",
      location: docRootPath,
      message: `OFD DocRoot "${docRootPath}" does not exist in archive.`,
    })
    return
  }

  const docDir = dirnameZip(docRootPath)
  const docXml = decodeUtf8(docBytes)
  const resourceIds = new Set<string>()

  const resTagRegex = /<(?:\w+:)?(?:PublicRes|DocumentRes)(?:\s[^>]*)?>\s*([^<]+?)\s*<\/(?:\w+:)?(?:PublicRes|DocumentRes)>/giu
  let resMatch: RegExpExecArray | null
  while ((resMatch = resTagRegex.exec(docXml)) !== null) {
    const resRel = resMatch[1]!.trim()
    const resPath = resolvePackageRelativePath(docDir, resRel)
    const resBytes = entries.get(resPath)
    if (!resBytes) {
      issues.push({
        code: "MISSING_OFD_RESOURCE",
        severity: "error",
        part: docRootPath,
        location: resRel,
        message: `OFD resource file "${resPath}" referenced by ${docRootPath} is missing.`,
      })
      continue
    }
    const resXml = decodeUtf8(resBytes)
    const idRegex = /<(?:\w+:)?(?:Font|MultiMedia|ColorSpace|DrawParam|CompositeGraphicUnit)\b([^>]*?)\/?\s*>/giu
    let idMatch: RegExpExecArray | null
    while ((idMatch = idRegex.exec(resXml)) !== null) {
      const id = getXmlAttr(idMatch[1] ?? "", "ID")
      if (id) resourceIds.add(id)
    }
  }

  // Also scan any Res XML files in docDir even if not listed
  const pageRegex = /<(?:\w+:)?Page\b([^>]*?)\/?\s*>/giu
  let pMatch: RegExpExecArray | null
  while ((pMatch = pageRegex.exec(docXml)) !== null) {
    const baseLoc = getXmlAttr(pMatch[1] ?? "", "BaseLoc")
    if (!baseLoc) continue
    const pagePath = resolvePackageRelativePath(docDir, baseLoc)
    const pageBytes = entries.get(pagePath)
    if (!pageBytes) {
      issues.push({
        code: "MISSING_OFD_RESOURCE",
        severity: "error",
        part: docRootPath,
        location: baseLoc,
        message: `OFD page "${pagePath}" is missing from archive.`,
      })
      continue
    }
    const pageXml = decodeUtf8(pageBytes)
    const objRegex = /<(?:\w+:)?(?:ImageObject|TextObject|CompositeObject|PathObject)\b([^>]*?)\/?\s*>/giu
    let oMatch: RegExpExecArray | null
    while ((oMatch = objRegex.exec(pageXml)) !== null) {
      const attrs = oMatch[1] ?? ""
      const resId = getXmlAttr(attrs, "ResourceID")
      if (resId && !resourceIds.has(resId)) {
        issues.push({
          code: "MISSING_OFD_RESOURCE",
          severity: "error",
          part: pagePath,
          location: `ResourceID=${resId}`,
          message: `Object references ResourceID="${resId}" absent from PublicRes/DocumentRes.`,
        })
      }
      const fontId = getXmlAttr(attrs, "Font")
      if (fontId && resourceIds.size > 0 && !resourceIds.has(fontId)) {
        issues.push({
          code: "MISSING_OFD_RESOURCE",
          severity: "error",
          part: pagePath,
          location: `Font=${fontId}`,
          message: `TextObject references Font="${fontId}" absent from PublicRes/DocumentRes.`,
        })
      }
    }
  }
}

function finalizeReport(format: OfficeFormat | "unknown", issues: ValidationIssue[]): ValidationReport {
  let errorCount = 0
  let warningCount = 0
  for (const issue of issues) {
    if (issue.severity === "error") errorCount += 1
    else if (issue.severity === "warning") warningCount += 1
  }
  return {
    ok: errorCount === 0,
    format,
    issueCount: issues.length,
    errorCount,
    warningCount,
    issues,
  }
}

export async function validateDocumentBytes(
  bytes: Uint8Array,
  hintFormat?: OfficeFormat,
): Promise<ValidationReport> {
  const issues: ValidationIssue[] = []

  if (hintFormat === "pdf" || isPdfBytes(bytes)) {
    if (!isPdfBytes(bytes)) {
      issues.push({
        code: "INVALID_PDF_HEADER",
        severity: "error",
        message: "PDF file does not begin with %PDF- magic header.",
      })
      return finalizeReport("pdf", issues)
    }
    const tail = decodeUtf8(bytes.subarray(Math.max(0, bytes.byteLength - 1024)))
    if (!tail.includes("%%EOF")) {
      issues.push({
        code: "MISSING_EOF",
        severity: "error",
        message: "PDF file is missing trailing %%EOF marker.",
      })
    }
    return finalizeReport("pdf", issues)
  }

  if (!isZipBytes(bytes)) {
    issues.push({
      code: "CORRUPT_ARCHIVE",
      severity: "error",
      message: "Document bytes are neither a valid ZIP container nor a PDF stream.",
    })
    return finalizeReport(hintFormat ?? "unknown", issues)
  }

  let entries: Map<string, Uint8Array<ArrayBuffer>>
  try {
    entries = await unzipArchive(bytes)
  } catch (error) {
    issues.push({
      code: "CORRUPT_ARCHIVE",
      severity: "error",
      message: error instanceof Error ? error.message : String(error),
    })
    return finalizeReport(hintFormat ?? "unknown", issues)
  }

  const format = hintFormat ?? detectPackageFormat(entries.keys()) ?? "unknown"

  // F02: Strict XML well-formedness across every .xml and .rels part.
  for (const [part, data] of entries) {
    if (!isXmlOrRels(part)) continue
    const xml = decodeUtf8(data)
    const check = validateXmlWellFormed(xml)
    if (!check.ok) {
      issues.push({
        code: "MALFORMED_XML",
        severity: "error",
        part,
        location: check.line !== undefined ? `line ${check.line}, col ${check.column ?? 1}` : undefined,
        message: check.message ?? `Malformed XML in "${part}".`,
      })
    }
  }

  if (format === "docx" || format === "xlsx" || format === "pptx") {
    validateOoxmlContentTypes(entries, format, issues)
    validateOoxmlRelationships(entries, issues)
  }

  if (format === "docx") {
    validateDocxSemantics(entries, issues)
  } else if (format === "xlsx") {
    validateXlsxFormulas(entries, issues)
  } else if (format === "pptx") {
    validatePptxSemantics(entries, issues)
  } else if (format === "ofd") {
    validateOfdResources(entries, issues)
  }

  return finalizeReport(format, issues)
}

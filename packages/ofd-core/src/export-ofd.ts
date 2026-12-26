import { rectsIntersect } from "./geometry"
import type { OfdAnnotation, OfdDocument, OfdExportOptions, OfdRectMm } from "./types"
import { escapeXml } from "./xml"
import { decodeUtf8, encodeUtf8, normalizeZipPath, zipOfdEntries } from "./zip"

function formatBoundary(rect: OfdRectMm): string {
  const fmt = (n: number) => Number(n.toFixed(3))
  return `${fmt(rect.x)} ${fmt(rect.y)} ${fmt(rect.width)} ${fmt(rect.height)}`
}

function buildAnnotationsXml(doc: OfdDocument, byPageIndex: Map<number, OfdAnnotation[]>): string {
  const pageEntries: string[] = []
  const sortedIndices = [...byPageIndex.keys()].sort((a, b) => a - b)
  for (const pageIndex of sortedIndices) {
    const page = doc.pages[pageIndex]
    const pageId = page?.id ?? String(pageIndex + 1)
    pageEntries.push(
      `<ofd:Page PageID="${escapeXml(pageId)}"><ofd:FileLoc>Annots/Page_${pageIndex}/Annot.xml</ofd:FileLoc></ofd:Page>`,
    )
  }
  return `<?xml version="1.0" encoding="UTF-8"?><ofd:Annotations xmlns:ofd="http://www.ofdspec.org/2016">${pageEntries.join("")}</ofd:Annotations>`
}

function buildPageAnnotXml(annotations: readonly OfdAnnotation[]): string {
  const items = annotations.map((annot) => {
    const creatorAttr = annot.creator ? ` Creator="${escapeXml(annot.creator)}"` : ""
    const dateAttr = annot.lastModDate ? ` LastModDate="${escapeXml(annot.lastModDate)}"` : ""
    const subtypeAttr = annot.subtype ? ` Subtype="${escapeXml(annot.subtype)}"` : ""
    const remarkXml = annot.remark ? `<ofd:Remark>${escapeXml(annot.remark)}</ofd:Remark>` : ""
    const params: Record<string, string> = { ...(annot.parameters ?? {}) }
    if (annot.color) params.color = annot.color
    if (annot.dataUrl) params.dataUrl = annot.dataUrl
    if (annot.pointsMm && annot.pointsMm.length > 0) {
      params.points = JSON.stringify(annot.pointsMm)
    }
    const paramEntries = Object.entries(params)
    const paramsXml = paramEntries.length > 0
      ? `<ofd:Parameters>${paramEntries.map(([k, v]) => `<ofd:Parameter Name="${escapeXml(k)}">${escapeXml(v)}</ofd:Parameter>`).join("")}</ofd:Parameters>`
      : ""
    return `<ofd:Annot ID="${escapeXml(annot.id)}" Type="${escapeXml(annot.type)}"${subtypeAttr}${creatorAttr}${dateAttr}>${remarkXml}${paramsXml}<ofd:Appearance Boundary="${formatBoundary(annot.boundaryMm)}"/></ofd:Annot>`
  })
  return `<?xml version="1.0" encoding="UTF-8"?><ofd:PageAnnot xmlns:ofd="http://www.ofdspec.org/2016">${items.join("")}</ofd:PageAnnot>`
}

function getDocDir(docRootPath: string): string {
  const norm = normalizeZipPath(docRootPath)
  const slash = norm.lastIndexOf("/")
  return slash >= 0 ? norm.slice(0, slash) : ""
}

function joinDir(dir: string, rel: string): string {
  return dir ? `${dir}/${rel}` : rel
}

function applyTextEditsToPageXml(
  xmlText: string,
  edits: Record<string, string> | undefined,
  redactions: Array<{ boundaryMm: OfdRectMm; color?: string }> | undefined,
): string {
  let out = xmlText

  if (edits) {
    for (const [objectId, newText] of Object.entries(edits)) {
      const escapedId = objectId.replace(/[.*+?^${}()|[\]\\]/gu, "\\$&")
      const blockRegex = new RegExp(
        `(<(?:[a-zA-Z0-9_-]+:)?TextObject\\b[^>]*\\bID="${escapedId}"[^>]*>)([\\s\\S]*?)(<\\/(?:[a-zA-Z0-9_-]+:)?TextObject>)`,
        "u",
      )
      out = out.replace(blockRegex, (_match, openTag: string, inner: string, closeTag: string) => {
        const lines = newText.split("\n")
        let lineIdx = 0
        const updatedInner = inner.replace(
          /(<(?:[a-zA-Z0-9_-]+:)?TextCode\b[^>]*>)([\s\S]*?)(<\/(?:[a-zA-Z0-9_-]+:)?TextCode>)/gu,
          (_tcMatch, tcOpen: string, _oldText: string, tcClose: string) => {
            const replacement = lineIdx < lines.length
              ? (lineIdx === lines.length - 1 && lines.length > 1
                ? lines.slice(lineIdx).join(" ")
                : lines[lineIdx])
              : ""
            lineIdx += 1
            return `${tcOpen}${escapeXml(replacement)}${tcClose}`
          },
        )
        return `${openTag}${updatedInner}${closeTag}`
      })
    }
  }

  if (redactions && redactions.length > 0) {
    // Remove TextObjects whose Boundary intersects any redaction box, and append opaque black PathObject.
    out = out.replace(
      /<(?:[a-zA-Z0-9_-]+:)?TextObject\b[^>]*\bBoundary="([^"]+)"[^>]*>[\s\S]*?<\/(?:[a-zA-Z0-9_-]+:)?TextObject>/gu,
      (fullMatch, boundaryStr: string) => {
        const nums = boundaryStr.trim().split(/[\s,]+/u).map(Number)
        if (nums.length < 4 || nums.some((n) => !Number.isFinite(n))) return fullMatch
        const rect: OfdRectMm = { x: nums[0], y: nums[1], width: nums[2], height: nums[3] }
        if (redactions.some((r) => rectsIntersect(rect, r.boundaryMm))) {
          return ""
        }
        return fullMatch
      },
    )

    const redactPaths = redactions.map((r, idx) => {
      const w = Number(r.boundaryMm.width.toFixed(3))
      const h = Number(r.boundaryMm.height.toFixed(3))
      return `<ofd:PathObject ID="REDACT_${idx + 1}" Boundary="${formatBoundary(r.boundaryMm)}" Stroke="false" Fill="true"><ofd:FillColor Value="0 0 0"/><ofd:AbbreviatedData>M 0 0 L ${w} 0 L ${w} ${h} L 0 ${h} C</ofd:AbbreviatedData></ofd:PathObject>`
    }).join("")

    out = out.replace(/<\/(?:[a-zA-Z0-9_-]+:)?Layer>/u, `${redactPaths}</ofd:Layer>`)
  }

  return out
}

/**
 * Dual-mode GB/T 33190-2016 OFD exporter:
 * - `incremental` (default): writes/updates ONLY `Doc_0/Annotations.xml` and `Doc_0/Annots/Page_N/Annot.xml`,
 *   passing through the EXACT original bytes of `OFD.xml`, `Doc_0/Document.xml`, `Doc_0/Pages/**`,
 *   and `Doc_0/Signs/**` (guaranteeing identical SHA-256 digests).
 * - `rewrite`: rebuilds mutated `Page_N/Content.xml` for unsigned text edits and physical redactions,
 *   updates `Document.xml` to reference `Annotations.xml`, and strips invalidated `Signs/` entries
 *   whenever content has been mutated.
 */
export function exportOfdBytes(doc: OfdDocument, options: OfdExportOptions = {}): Uint8Array {
  const mode = options.mode ?? "incremental"
  const docDir = getDocDir(doc.docRootPath)

  // Copy entry references so exact Uint8Array bytes are preserved untouched.
  const entries: Record<string, Uint8Array> = {}
  for (const [key, value] of Object.entries(doc.rawEntries)) {
    entries[normalizeZipPath(key)] = value
  }

  // Group annotations by pageIndex.
  const byPageIndex = new Map<number, OfdAnnotation[]>()
  for (const annot of doc.annotations) {
    const list = byPageIndex.get(annot.pageIndex) ?? []
    list.push(annot)
    byPageIndex.set(annot.pageIndex, list)
  }

  // Remove stale Annots entries before writing fresh ones.
  const annotsPrefix = joinDir(docDir, "Annots/")
  for (const key of Object.keys(entries)) {
    if (key.startsWith(annotsPrefix)) {
      delete entries[key]
    }
  }

  if (byPageIndex.size > 0) {
    entries[joinDir(docDir, "Annotations.xml")] = encodeUtf8(buildAnnotationsXml(doc, byPageIndex))
    for (const [pageIndex, list] of byPageIndex.entries()) {
      entries[joinDir(docDir, `Annots/Page_${pageIndex}/Annot.xml`)] = encodeUtf8(buildPageAnnotXml(list))
    }
  } else {
    delete entries[joinDir(docDir, "Annotations.xml")]
  }

  if (mode === "rewrite") {
    const hasEdits = Boolean(doc.contentMutated || (doc.textEdits && Object.keys(doc.textEdits).length > 0) || (doc.redactions && doc.redactions.length > 0))

    if (hasEdits) {
      for (const page of doc.pages) {
        const pageEdits = doc.textEdits?.[page.pageIndex]
        const pageRedactions = doc.redactions?.filter((r) => r.pageIndex === page.pageIndex)
        if (!pageEdits && (!pageRedactions || pageRedactions.length === 0)) continue
        const pageKey = normalizeZipPath(page.baseLoc)
        const existingBytes = entries[pageKey]
        if (!existingBytes) continue
        const updatedXml = applyTextEditsToPageXml(decodeUtf8(existingBytes), pageEdits, pageRedactions)
        entries[pageKey] = encodeUtf8(updatedXml)
      }

      // Strip invalidated electronic signatures when content was mutated.
      const signsPrefix = joinDir(docDir, "Signs/")
      for (const key of Object.keys(entries)) {
        if (key.startsWith(signsPrefix)) {
          delete entries[key]
        }
      }
      if (entries["OFD.xml"]) {
        const strippedOfd = decodeUtf8(entries["OFD.xml"]).replace(
          /<(?:[a-zA-Z0-9_-]+:)?Signatures>[\s\S]*?<\/(?:[a-zA-Z0-9_-]+:)?Signatures>/gu,
          "",
        )
        entries["OFD.xml"] = encodeUtf8(strippedOfd)
      }
    }

    // Ensure Document.xml declares <ofd:Annotations> when annotations are present.
    const docXmlKey = normalizeZipPath(doc.docRootPath)
    if (entries[docXmlKey]) {
      let docXml = decodeUtf8(entries[docXmlKey])
      if (byPageIndex.size > 0 && !/<(?:[a-zA-Z0-9_-]+:)?Annotations\b/u.test(docXml)) {
        docXml = docXml.replace(
          /<\/(?:[a-zA-Z0-9_-]+:)?Document>/u,
          `<ofd:Annotations>Annotations.xml</ofd:Annotations></ofd:Document>`,
        )
        entries[docXmlKey] = encodeUtf8(docXml)
      }
    }
  }

  return zipOfdEntries(entries)
}

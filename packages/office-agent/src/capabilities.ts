/**
 * Pure TypeScript, browser- and Node-safe v2 document capability and
 * preservation manifest inspector (`inspectDocumentCapabilities`).
 */

import {
  listMedia,
  type MediaKind,
  type V2DocumentFormat,
} from "./media-ops"
import { collectSignedOfdParts } from "./raw-xml"
import { listScripts, type ScriptClass } from "./script-ops"
import {
  decodeUtf8,
  isPdfBytes,
  isZipBytes,
  normalizeZipPath,
  unzipArchive,
} from "./zip-utils"

export type PreservationWarningCode =
  | "MACRO_PRESERVED_READONLY"
  | "OFD_SEALED_INCREMENTAL_ONLY"
  | "VIDEO_REENCODE_UNSUPPORTED"
  | "PDF_JS_DETECTED_READONLY"
  | "EXTERNAL_MEDIA_LINK_DETECTED"
  | "ACTIVEX_OR_OLE_PASSTHROUGH"

export interface CapabilityMediaInventoryEntry {
  part: string
  kind: MediaKind
  mimeType: string
  byteLength: number
  sha256: string
  handle?: string
  writable: boolean
}

export interface DocumentReadWriteCapabilities {
  canRead: boolean
  canMutate: boolean
  canReplaceMedia: boolean
  canUpdateMediaPlayback: boolean
  canUpdateTimeline: boolean
  canStripScripts: boolean
  canReadVbaSource: boolean
  supportsDualCoordinates: boolean
  supportsSetOfMark: boolean
}

export interface DocumentCapabilities {
  handleGrammar: string[]
  alignmentMode: "canonical-v2"
  format: V2DocumentFormat
  mediaInventory: CapabilityMediaInventoryEntry[]
  scriptClasses: ScriptClass[]
  readWrite: DocumentReadWriteCapabilities
  passThroughParts: string[]
  preservationWarnings: PreservationWarningCode[]
}

function getHandleGrammar(format: V2DocumentFormat): string[] {
  switch (format) {
    case "docx":
    case "docm":
      return [
        "docx:n{nodeIndex}",
        "docx:t{tableIndex}:r{rowIndex}:c{colIndex}:p{paragraphIndex}",
      ]
    case "xlsx":
    case "xlsm":
      return ["xlsx:{sheet}!{range}"]
    case "pptx":
    case "pptm":
      return [
        "pptx:s{slideIndex}:el{elementId}",
        "pptx:s{slideIndex}:media:m{mediaIndex}",
      ]
    case "ofd":
      return ["ofd:p{pageIndex}:obj{objectId}"]
    case "pdf":
      return ["pdf:p{pageIndex}:annot{annotIndex}"]
  }
}

function detectEffectiveFormat(
  hint: V2DocumentFormat,
  entries: Map<string, Uint8Array>,
): V2DocumentFormat {
  const ctBytes = entries.get("[Content_Types].xml")
  const ctXml = ctBytes ? decodeUtf8(ctBytes) : ""
  const hasVba = Array.from(entries.keys()).some((k) => k.toLowerCase().endsWith("vbaproject.bin"))
  if (ctXml.includes("sheet.macroEnabled") || (hasVba && (hint === "xlsx" || hint === "xlsm"))) {
    return "xlsm"
  }
  if (ctXml.includes("word.document.macroEnabled") || (hasVba && (hint === "docx" || hint === "docm"))) {
    return "docm"
  }
  if (ctXml.includes("presentation.macroEnabled") || (hasVba && (hint === "pptx" || hint === "pptm"))) {
    return "pptm"
  }
  return hint
}

export async function inspectDocumentCapabilities(
  bytes: Uint8Array,
  format: V2DocumentFormat,
): Promise<DocumentCapabilities> {
  const isPdf = format === "pdf" || isPdfBytes(bytes)
  const isZip = !isPdf && isZipBytes(bytes)

  const entries = isZip ? await unzipArchive(bytes) : new Map<string, Uint8Array>()
  const effectiveFormat = isZip ? detectEffectiveFormat(format, entries) : "pdf"

  const [media, scripts] = await Promise.all([
    listMedia(bytes, effectiveFormat),
    listScripts(bytes, effectiveFormat),
  ])

  const warnings = new Set<PreservationWarningCode>()
  const passThroughSet = new Set<string>()
  const scriptClassSet = new Set<ScriptClass>()

  for (const s of scripts) {
    scriptClassSet.add(s.scriptClass)
    if (s.part) {
      const lower = s.part.toLowerCase()
      if (
        lower.endsWith("vbaproject.bin") ||
        lower.endsWith("vbadata.xml") ||
        lower.includes("/activex/") ||
        lower.startsWith("activex/") ||
        lower.includes("/embeddings/") ||
        lower.startsWith("embeddings/")
      ) {
        passThroughSet.add(s.part)
      }
    }
    if (s.kind === "vba_project") {
      warnings.add("MACRO_PRESERVED_READONLY")
    }
    if (s.kind === "activex" || s.kind === "ole_embedding") {
      warnings.add("ACTIVEX_OR_OLE_PASSTHROUGH")
    }
    if (s.scriptClass === "B") {
      warnings.add("PDF_JS_DETECTED_READONLY")
    }
  }

  let hasAv = false
  let signedOfdParts = new Set<string>()
  if (isZip) {
    if (effectiveFormat === "ofd") {
      signedOfdParts = collectSignedOfdParts(entries)
      if (signedOfdParts.size > 0) {
        warnings.add("OFD_SEALED_INCREMENTAL_ONLY")
        for (const p of entries.keys()) {
          const norm = normalizeZipPath(p)
          if (signedOfdParts.has(norm.toLowerCase())) {
            passThroughSet.add(norm)
          }
        }
      }
    }

    // Detect external media links in .rels parts.
    for (const [part, raw] of entries) {
      if (!part.toLowerCase().endsWith(".rels")) continue
      const xml = decodeUtf8(raw)
      const relRegex = /<Relationship\b[^>]*?\/?>/giu
      let match: RegExpExecArray | null
      while ((match = relRegex.exec(xml)) !== null) {
        const tag = match[0]
        if (
          /TargetMode\s*=\s*["']External["']/iu.test(tag) &&
          /\/(video|audio|media|image)["']/iu.test(tag)
        ) {
          warnings.add("EXTERNAL_MEDIA_LINK_DETECTED")
        }
      }
    }
  }

  const mediaInventory: CapabilityMediaInventoryEntry[] = media.map((m) => {
    if (m.kind === "video" || m.kind === "audio") {
      hasAv = true
    }
    const isProtected = effectiveFormat === "ofd" && signedOfdParts.has(m.part.toLowerCase())
    return {
      part: m.part,
      kind: m.kind,
      mimeType: m.mimeType,
      byteLength: m.byteLength,
      sha256: m.sha256,
      ...(m.handle ? { handle: m.handle } : {}),
      writable: !isProtected,
    }
  })

  if (hasAv) {
    warnings.add("VIDEO_REENCODE_UNSUPPORTED")
  }

  const isPpt = effectiveFormat === "pptx" || effectiveFormat === "pptm"
  const hasVbaProject = Array.from(passThroughSet).some((p) => p.toLowerCase().endsWith("vbaproject.bin"))
  const hasPdfJs = scriptClassSet.has("B")

  return {
    handleGrammar: getHandleGrammar(effectiveFormat),
    alignmentMode: "canonical-v2",
    format: effectiveFormat,
    mediaInventory,
    scriptClasses: Array.from(scriptClassSet).sort(),
    readWrite: {
      canRead: true,
      canMutate: !isPdf,
      canReplaceMedia: isZip && !(effectiveFormat === "ofd" && signedOfdParts.size > 0),
      canUpdateMediaPlayback: isPpt,
      canUpdateTimeline: isPpt,
      canStripScripts: hasVbaProject || hasPdfJs,
      canReadVbaSource: hasVbaProject,
      supportsDualCoordinates: true,
      supportsSetOfMark: true,
    },
    passThroughParts: Array.from(passThroughSet).sort(),
    preservationWarnings: Array.from(warnings).sort(),
  }
}

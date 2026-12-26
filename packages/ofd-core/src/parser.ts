import { decodeSeSeal } from "./asn1-seal"
import { resolveCGTransformText } from "./font"
import {
  commandsToSvgPath,
  composeOptionalCtm,
  parseAbbreviatedData,
  parseBoxMm,
  parseCtm,
  parseDeltaList,
  parseNumberList,
  parseOfdColor,
} from "./geometry"
import { sha256Hex } from "./hash"
import { decodeMediaBytes, detectImageMimeType } from "./media"
import type {
  OfdAnnotation,
  OfdAttachment,
  OfdCGTransform,
  OfdClipArea,
  OfdColor,
  OfdCtm,
  OfdCustomTagEntry,
  OfdDocInfo,
  OfdDocument,
  OfdFontResource,
  OfdGraphicObject,
  OfdImageObject,
  OfdLayer,
  OfdLayerZOrder,
  OfdMediaResource,
  OfdOutlineItem,
  OfdPage,
  OfdParseOptions,
  OfdPathObject,
  OfdRectMm,
  OfdSealInfo,
  OfdSealStampAnnot,
  OfdTemplatePage,
  OfdTextCode,
  OfdTextObject,
} from "./types"
import {
  getAttr,
  getChildElements,
  getDescendantElements,
  getFirstChildElement,
  getTextContent,
  parseXmlString,
  type XmlElement,
} from "./xml"
import {
  decodeUtf8,
  findZipEntryCaseInsensitive,
  normalizeZipPath,
  resolveOfdDirPath,
  resolveOfdPath,
  unzipOfdSafe,
} from "./zip"

const DEFAULT_MAX_NESTED_DEPTH = 2

function isImmutablePartPath(path: string): boolean {
  const norm = normalizeZipPath(path)
  return (
    norm === "OFD.xml" ||
    norm === "Doc_0/Document.xml" ||
    norm.startsWith("Doc_0/Pages/") ||
    norm.startsWith("Doc_0/Signs/")
  )
}

function parseColorFromChild(element: XmlElement, childName: string): OfdColor | undefined {
  const colorEl = getFirstChildElement(element, childName)
  if (!colorEl) return undefined
  return parseOfdColor(getAttr(colorEl, "Value"), getAttr(colorEl, "Alpha"))
}

function parseClips(element: XmlElement): OfdClipArea[] {
  const clipsEl = getFirstChildElement(element, "Clips")
  if (!clipsEl) return []
  const areas: OfdClipArea[] = []
  for (const clipEl of getChildElements(clipsEl, "Clip")) {
    for (const areaEl of getChildElements(clipEl, "Area")) {
      const pathEl = getFirstChildElement(areaEl, "Path")
      if (pathEl) {
        const boundary = getAttr(pathEl, "Boundary")
        const ctm = parseCtm(getAttr(pathEl, "CTM"))
        const abbrEl = getFirstChildElement(pathEl, "AbbreviatedData")
        const abbr = getTextContent(abbrEl)
        const commands = abbr ? parseAbbreviatedData(abbr) : undefined
        areas.push({
          kind: "path",
          boundaryMm: boundary ? parseBoxMm(boundary) : undefined,
          ctm,
          commands,
          svgPath: commands ? commandsToSvgPath(commands) : undefined,
        })
      }
    }
  }
  return areas
}

function parseLayerZOrder(raw: string | undefined): OfdLayerZOrder {
  if (raw === "Background" || raw === "Foreground") return raw
  return "Body"
}

function parseGraphicObject(
  el: XmlElement,
  layerId: string,
  layerCtm: OfdCtm | undefined,
  fonts: Record<string, OfdFontResource>,
  medias: Record<string, OfdMediaResource>,
  resolveFonts: boolean,
): OfdGraphicObject | null {
  const name = el.localName ?? el.nodeName?.split(":").pop() ?? ""
  const id = getAttr(el, "ID") ?? ""
  const boundaryMm = parseBoxMm(getAttr(el, "Boundary"), { x: 0, y: 0, width: 0, height: 0 })
  const ctm = parseCtm(getAttr(el, "CTM"))
  const effectiveCtm = composeOptionalCtm(layerCtm, ctm)
  const clips = parseClips(el)

  if (name === "TextObject") {
    const fontId = getAttr(el, "Font")
    const fontRes = fontId ? fonts[fontId] : undefined
    const sizeMm = Number(getAttr(el, "Size") ?? "3.5") || 3.5
    const weightRaw = getAttr(el, "Weight")
    const weight = weightRaw ? Number(weightRaw) : undefined
    const italic = getAttr(el, "Italic") === "true"
    const hScaleRaw = getAttr(el, "HScale")
    const hScale = hScaleRaw ? Number(hScaleRaw) : undefined
    const fillColor = parseColorFromChild(el, "FillColor")
    const strokeColor = parseColorFromChild(el, "StrokeColor")
    const stroke = getAttr(el, "Stroke") === "true"
    const fill = getAttr(el, "Fill") !== "false"
    const lineWidthRaw = getAttr(el, "LineWidth")
    const lineWidthMm = lineWidthRaw ? Number(lineWidthRaw) : undefined

    const textCodes: OfdTextCode[] = []
    for (const tcEl of getChildElements(el, "TextCode")) {
      const x = Number(getAttr(tcEl, "X") ?? "0") || 0
      const y = Number(getAttr(tcEl, "Y") ?? "0") || 0
      const deltaX = parseDeltaList(getAttr(tcEl, "DeltaX"))
      const deltaY = parseDeltaList(getAttr(tcEl, "DeltaY"))
      // Preserve intentional internal whitespace in TextCode text.
      const rawText = tcEl.textContent ?? ""
      textCodes.push({ x, y, deltaX, deltaY, text: rawText })
    }

    const joinedText = textCodes.map((tc) => tc.text).join("\n")

    const cgTransforms: OfdCGTransform[] = []
    for (const cgEl of getChildElements(el, "CGTransform")) {
      const codePosition = Number(getAttr(cgEl, "CodePosition") ?? "0") || 0
      const codeCount = Number(getAttr(cgEl, "CodeCount") ?? "0") || 0
      const glyphCount = Number(getAttr(cgEl, "GlyphCount") ?? "0") || 0
      const glyphsEl = getFirstChildElement(cgEl, "Glyphs")
      const glyphs = parseNumberList(getTextContent(glyphsEl))
      const transform: OfdCGTransform = {
        codePosition,
        codeCount,
        glyphCount,
        glyphs,
      }
      if (resolveFonts) {
        transform.resolvedText = resolveCGTransformText(transform, fontRes, joinedText)
      }
      cgTransforms.push(transform)
    }

    const obj: OfdTextObject = {
      kind: "text",
      id,
      layerId,
      boundaryMm,
      ctm,
      effectiveCtm,
      clips,
      fontId,
      fontFamily: fontRes?.familyName ?? fontRes?.fontName,
      sizeMm,
      weight,
      italic,
      hScale,
      fillColor,
      strokeColor,
      stroke,
      fill,
      lineWidthMm,
      textCodes,
      cgTransforms,
      text: joinedText,
    }
    return obj
  }

  if (name === "PathObject") {
    const abbrEl = getFirstChildElement(el, "AbbreviatedData")
    const abbreviatedData = getTextContent(abbrEl)
    const commands = parseAbbreviatedData(abbreviatedData)
    const svgPath = commandsToSvgPath(commands)
    const strokeAttr = getAttr(el, "Stroke")
    const fillAttr = getAttr(el, "Fill")
    const stroke = strokeAttr !== "false"
    const fill = fillAttr === "true"
    const lineWidthMm = Number(getAttr(el, "LineWidth") ?? "0.353") || 0.353
    const strokeColor = parseColorFromChild(el, "StrokeColor")
    const fillColor = parseColorFromChild(el, "FillColor")
    const capRaw = getAttr(el, "Cap")?.toLowerCase()
    const joinRaw = getAttr(el, "Join")?.toLowerCase()
    const lineCap = capRaw === "round" || capRaw === "square" ? capRaw : "butt"
    const lineJoin = joinRaw === "round" || joinRaw === "bevel" ? joinRaw : "miter"
    const dashPattern = parseNumberList(getAttr(el, "DashPattern"))
    const dashOffsetRaw = getAttr(el, "DashOffset")
    const dashOffset = dashOffsetRaw ? Number(dashOffsetRaw) : undefined

    const obj: OfdPathObject = {
      kind: "path",
      id,
      layerId,
      boundaryMm,
      ctm,
      effectiveCtm,
      clips,
      stroke,
      fill,
      lineWidthMm,
      strokeColor,
      fillColor,
      lineCap,
      lineJoin,
      dashPattern: dashPattern.length > 0 ? dashPattern : undefined,
      dashOffset,
      abbreviatedData,
      commands,
      svgPath,
    }
    return obj
  }

  if (name === "ImageObject") {
    const resourceId = getAttr(el, "ResourceID") ?? ""
    const media = medias[resourceId]
    const obj: OfdImageObject = {
      kind: "image",
      id,
      layerId,
      boundaryMm,
      ctm,
      effectiveCtm,
      clips,
      resourceId,
      mimeType: media?.mimeType,
      bytes: media?.bytes,
      dataUrl: media?.dataUrl,
      widthPx: media?.widthPx,
      heightPx: media?.heightPx,
    }
    return obj
  }

  return null
}

function parseLayers(
  contentRoot: XmlElement | undefined,
  fonts: Record<string, OfdFontResource>,
  medias: Record<string, OfdMediaResource>,
  resolveFonts: boolean,
): OfdLayer[] {
  if (!contentRoot) return []
  const layers: OfdLayer[] = []
  for (const layerEl of getChildElements(contentRoot, "Layer")) {
    const layerId = getAttr(layerEl, "ID") ?? ""
    const type = parseLayerZOrder(getAttr(layerEl, "Type"))
    const ctm = parseCtm(getAttr(layerEl, "CTM"))
    const objects: OfdGraphicObject[] = []
    for (const child of getChildElements(layerEl)) {
      const parsed = parseGraphicObject(child, layerId, ctm, fonts, medias, resolveFonts)
      if (parsed) objects.push(parsed)
    }
    layers.push({ id: layerId, type, ctm, objects })
  }
  return layers
}

function parseResFile(
  entries: Record<string, Uint8Array>,
  resPath: string,
  fonts: Record<string, OfdFontResource>,
  medias: Record<string, OfdMediaResource>,
  warnings: string[],
): void {
  const entry = findZipEntryCaseInsensitive(entries, resPath)
  if (!entry) {
    warnings.push(`Missing resource XML: ${resPath}`)
    return
  }
  const xmlDoc = parseXmlString(decodeUtf8(entry.bytes))
  const root = xmlDoc.documentElement
  if (!root) return

  const baseLocAttr = getAttr(root, "BaseLoc") ?? ""
  const resDir = resolveOfdPath(entry.path, baseLocAttr || ".")
  const normalizedResDir = baseLocAttr ? resDir : resolveOfdPath(entry.path, "")

  for (const fontEl of getDescendantElements(root, "Font")) {
    const id = getAttr(fontEl, "ID")
    if (!id) continue
    const fontName = getAttr(fontEl, "FontName") ?? id
    const familyName = getAttr(fontEl, "FamilyName")
    const charset = getAttr(fontEl, "Charset")
    const fontFileEl = getFirstChildElement(fontEl, "FontFile")
    const fontFileLoc = getTextContent(fontFileEl)
    let fontFilePath: string | undefined
    let fontFileBytes: Uint8Array | undefined
    if (fontFileLoc) {
      fontFilePath = resolveOfdDirPath(baseLocAttr ? resDir : normalizedResDir, fontFileLoc)
      const fontEntry = findZipEntryCaseInsensitive(entries, fontFilePath)
      if (fontEntry) {
        fontFilePath = fontEntry.path
        fontFileBytes = fontEntry.bytes
      }
    }
    fonts[id] = { id, fontName, familyName, charset, fontFilePath, fontFileBytes }
  }

  for (const mediaEl of getDescendantElements(root, "MultiMedia")) {
    const id = getAttr(mediaEl, "ID")
    if (!id) continue
    const type = getAttr(mediaEl, "Type") ?? "Image"
    const format = (getAttr(mediaEl, "Format") ?? "").toLowerCase()
    const mediaFileEl = getFirstChildElement(mediaEl, "MediaFile")
    const mediaFileLoc = getTextContent(mediaFileEl)
    if (!mediaFileLoc) continue
    const candidatePath = resolveOfdDirPath(baseLocAttr ? resDir : normalizedResDir, mediaFileLoc)
    const fallbackPath = resolveOfdPath(entry.path, mediaFileLoc)
    const mediaEntry =
      findZipEntryCaseInsensitive(entries, candidatePath) ??
      findZipEntryCaseInsensitive(entries, fallbackPath)
    if (!mediaEntry) {
      warnings.push(`Missing media resource "${mediaFileLoc}" referenced by ID=${id}`)
      continue
    }
    const decoded = decodeMediaBytes(mediaEntry.bytes, format || mediaFileLoc.split(".").pop())
    medias[id] = {
      id,
      type,
      format: format || detectImageMimeType(undefined, mediaEntry.bytes).split("/")[1] || "unknown",
      mediaFilePath: mediaEntry.path,
      mimeType: decoded.mimeType,
      bytes: mediaEntry.bytes,
      dataUrl: decoded.dataUrl,
      widthPx: decoded.widthPx,
      heightPx: decoded.heightPx,
    }
  }
}

function parseOutlines(
  outlinesEl: XmlElement | undefined,
  pageIdToIndex: Map<string, number>,
): OfdOutlineItem[] {
  if (!outlinesEl) return []
  const items: OfdOutlineItem[] = []
  for (const elem of getChildElements(outlinesEl, "OutlineElem")) {
    const title = getAttr(elem, "Title") ?? ""
    let pageId: string | undefined
    let pageIndex: number | undefined
    let topMm: number | undefined

    const destEls = getDescendantElements(elem, "Dest")
    if (destEls.length > 0) {
      pageId = getAttr(destEls[0], "PageID")
      if (pageId && pageIdToIndex.has(pageId)) {
        pageIndex = pageIdToIndex.get(pageId)
      }
      const topAttr = getAttr(destEls[0], "Top")
      if (topAttr) {
        const parsedTop = Number(topAttr)
        if (Number.isFinite(parsedTop)) topMm = parsedTop
      }
    }

    items.push({
      title,
      pageId,
      pageIndex,
      topMm,
      children: parseOutlines(elem, pageIdToIndex),
    })
  }
  return items
}

function parseCustomTags(
  entries: Record<string, Uint8Array>,
  customTagsPath: string,
  warnings: string[],
): { customTagEntries: OfdCustomTagEntry[]; customTags: Record<string, string> } {
  const customTagEntries: OfdCustomTagEntry[] = []
  const customTags: Record<string, string> = {}

  const indexEntry = findZipEntryCaseInsensitive(entries, customTagsPath)
  if (!indexEntry) {
    warnings.push(`Missing CustomTags XML: ${customTagsPath}`)
    return { customTagEntries, customTags }
  }

  const indexDoc = parseXmlString(decodeUtf8(indexEntry.bytes))
  const root = indexDoc.documentElement
  if (!root) return { customTagEntries, customTags }

  for (const tagEl of getChildElements(root, "CustomTag")) {
    const typeId = getAttr(tagEl, "TypeID") ?? "CustomTag"
    const namespace = getAttr(tagEl, "NameSpace")
    const fileLocEl = getFirstChildElement(tagEl, "FileLoc")
    const fileLoc = getTextContent(fileLocEl)
    if (!fileLoc) continue
    const resolvedPath = resolveOfdPath(indexEntry.path, fileLoc)
    const dataEntry = findZipEntryCaseInsensitive(entries, resolvedPath)
    if (!dataEntry) {
      warnings.push(`Missing CustomTag payload: ${resolvedPath}`)
      continue
    }
    const rawXml = decodeUtf8(dataEntry.bytes)
    const dataDoc = parseXmlString(rawXml)
    const fields: Record<string, string> = {}
    const dataRoot = dataDoc.documentElement
    if (dataRoot) {
      for (const child of getChildElements(dataRoot)) {
        const key = child.localName ?? child.nodeName?.split(":").pop() ?? ""
        if (!key) continue
        const val = getTextContent(child)
        fields[key] = val
        customTags[key] = val
      }
    }
    customTagEntries.push({
      typeId,
      namespace,
      fileLoc: dataEntry.path,
      fields,
      rawXml,
    })
  }

  return { customTagEntries, customTags }
}

function parseAttachments(
  entries: Record<string, Uint8Array>,
  attachmentsPath: string,
  warnings: string[],
): OfdAttachment[] {
  const result: OfdAttachment[] = []
  const indexEntry = findZipEntryCaseInsensitive(entries, attachmentsPath)
  if (!indexEntry) {
    warnings.push(`Missing Attachments XML: ${attachmentsPath}`)
    return result
  }
  const xmlDoc = parseXmlString(decodeUtf8(indexEntry.bytes))
  const root = xmlDoc.documentElement
  if (!root) return result

  for (const attEl of getChildElements(root, "Attachment")) {
    const id = getAttr(attEl, "ID") ?? ""
    const name = getAttr(attEl, "Name") ?? id
    const format = getAttr(attEl, "Format")
    const sizeAttr = getAttr(attEl, "Size")
    const size = sizeAttr ? Number(sizeAttr) : undefined
    const fileLocEl = getFirstChildElement(attEl, "FileLoc")
    const fileLoc = getTextContent(fileLocEl)
    const resolvedPath = fileLoc ? resolveOfdPath(indexEntry.path, fileLoc) : ""
    const dataEntry = resolvedPath ? findZipEntryCaseInsensitive(entries, resolvedPath) : undefined
    result.push({
      id,
      name,
      format,
      size: size ?? dataEntry?.bytes.byteLength,
      fileLoc: dataEntry?.path ?? resolvedPath,
      bytes: dataEntry?.bytes,
    })
  }
  return result
}

function parseAnnotations(
  entries: Record<string, Uint8Array>,
  annotationsPath: string,
  pageIdToIndex: Map<string, number>,
): OfdAnnotation[] {
  const result: OfdAnnotation[] = []
  const indexEntry = findZipEntryCaseInsensitive(entries, annotationsPath)
  if (!indexEntry) return result

  const indexDoc = parseXmlString(decodeUtf8(indexEntry.bytes))
  const root = indexDoc.documentElement
  if (!root) return result

  for (const pageEl of getChildElements(root, "Page")) {
    const pageId = getAttr(pageEl, "PageID")
    const pageIndex = pageId !== undefined ? (pageIdToIndex.get(pageId) ?? 0) : 0
    const fileLocEl = getFirstChildElement(pageEl, "FileLoc")
    const fileLoc = getTextContent(fileLocEl)
    if (!fileLoc) continue
    const resolvedPath = resolveOfdPath(indexEntry.path, fileLoc)
    const annotEntry = findZipEntryCaseInsensitive(entries, resolvedPath)
    if (!annotEntry) continue

    const annotDoc = parseXmlString(decodeUtf8(annotEntry.bytes))
    const annotRoot = annotDoc.documentElement
    if (!annotRoot) continue

    for (const annotEl of getChildElements(annotRoot, "Annot")) {
      const id = getAttr(annotEl, "ID") ?? ""
      const type = getAttr(annotEl, "Type") ?? "Highlight"
      const creator = getAttr(annotEl, "Creator")
      const lastModDate = getAttr(annotEl, "LastModDate")
      const subtype = getAttr(annotEl, "Subtype")
      const remarkEl = getFirstChildElement(annotEl, "Remark")
      const remark = getTextContent(remarkEl) || undefined
      const appearanceEl = getFirstChildElement(annotEl, "Appearance")
      const boundaryMm = appearanceEl
        ? parseBoxMm(getAttr(appearanceEl, "Boundary"), { x: 0, y: 0, width: 0, height: 0 })
        : { x: 0, y: 0, width: 0, height: 0 }

      const parameters: Record<string, string> = {}
      const paramsEl = getFirstChildElement(annotEl, "Parameters")
      if (paramsEl) {
        for (const pEl of getChildElements(paramsEl, "Parameter")) {
          const pName = getAttr(pEl, "Name")
          if (pName) parameters[pName] = getTextContent(pEl)
        }
      }

      let pointsMm: Array<{ x: number; y: number }> | undefined
      if (parameters.points) {
        try {
          const parsed = JSON.parse(parameters.points)
          if (Array.isArray(parsed)) {
            pointsMm = parsed.filter(
              (pt): pt is { x: number; y: number } =>
                pt !== null && typeof pt === "object" && typeof pt.x === "number" && typeof pt.y === "number",
            )
          }
        } catch {
          // Ignore malformed point payloads.
        }
      }

      result.push({
        id,
        type,
        pageIndex,
        pageId,
        boundaryMm,
        remark,
        creator,
        lastModDate,
        color: parameters.color,
        dataUrl: parameters.dataUrl,
        pointsMm,
        subtype,
        parameters: Object.keys(parameters).length > 0 ? parameters : undefined,
      })
    }
  }

  return result
}

function parseSignatures(
  entries: Record<string, Uint8Array>,
  signaturesPath: string,
  pageIdToIndex: Map<string, number>,
  immutablePartSha256: Record<string, string>,
  options: Required<Pick<OfdParseOptions, "depth" | "maxDepth">> & OfdParseOptions,
  warnings: string[],
): OfdSealInfo[] {
  const result: OfdSealInfo[] = []
  const indexEntry = findZipEntryCaseInsensitive(entries, signaturesPath)
  if (!indexEntry) return result

  const indexDoc = parseXmlString(decodeUtf8(indexEntry.bytes))
  const root = indexDoc.documentElement
  if (!root) return result

  for (const sigRefEl of getChildElements(root, "Signature")) {
    const signId = getAttr(sigRefEl, "ID") ?? `Sign_${result.length}`
    const type = getAttr(sigRefEl, "Type") ?? "Seal"
    const baseLoc = getAttr(sigRefEl, "BaseLoc")
    if (!baseLoc) continue

    const sigPath = resolveOfdPath(indexEntry.path, baseLoc)
    const sigEntry = findZipEntryCaseInsensitive(entries, sigPath)
    if (!sigEntry) {
      warnings.push(`Missing Signature XML: ${sigPath}`)
      continue
    }

    const sigDoc = parseXmlString(decodeUtf8(sigEntry.bytes))
    const sigRoot = sigDoc.documentElement
    if (!sigRoot) continue

    const signedInfoEl = getFirstChildElement(sigRoot, "SignedInfo")
    const providerEl = signedInfoEl ? getFirstChildElement(signedInfoEl, "Provider") : undefined
    const providerName = providerEl ? getAttr(providerEl, "ProviderName") : undefined
    const providerVersion = providerEl ? getAttr(providerEl, "Version") : undefined
    const company = providerEl ? getAttr(providerEl, "Company") : undefined
    const signatureMethod = signedInfoEl
      ? getTextContent(getFirstChildElement(signedInfoEl, "SignatureMethod")) || undefined
      : undefined
    const signatureDateTime = signedInfoEl
      ? getTextContent(getFirstChildElement(signedInfoEl, "SignatureDateTime")) || undefined
      : undefined

    const stampAnnots: OfdSealStampAnnot[] = []
    if (signedInfoEl) {
      for (const stampEl of getChildElements(signedInfoEl, "StampAnnot")) {
        const sId = getAttr(stampEl, "ID") ?? ""
        const pageRef = getAttr(stampEl, "PageRef")
        const pageIndex = pageRef !== undefined ? (pageIdToIndex.get(pageRef) ?? 0) : 0
        const boundaryMm = parseBoxMm(getAttr(stampEl, "Boundary"), { x: 0, y: 0, width: 40, height: 40 })
        stampAnnots.push({ id: sId, pageRef, pageIndex, boundaryMm })
      }
    }

    const sealEl = signedInfoEl ? getFirstChildElement(signedInfoEl, "Seal") : undefined
    const sealBaseLoc = sealEl ? getTextContent(getFirstChildElement(sealEl, "BaseLoc")) : ""
    const sealPath = sealBaseLoc ? resolveOfdPath(sigEntry.path, sealBaseLoc) : undefined
    const sealEntry = sealPath ? findZipEntryCaseInsensitive(entries, sealPath) : undefined

    const signedValueLoc = getTextContent(getFirstChildElement(sigRoot, "SignedValue"))
    const signedValuePath = signedValueLoc ? resolveOfdPath(sigEntry.path, signedValueLoc) : undefined

    const structuralDigests: Record<string, string> = {}
    for (const [part, digest] of Object.entries(immutablePartSha256)) {
      structuralDigests[part] = digest
    }

    const primaryStamp = stampAnnots[0] ?? {
      id: "",
      pageIndex: 0,
      boundaryMm: { x: 0, y: 0, width: 40, height: 40 },
    }

    const sealInfo: OfdSealInfo = {
      signId,
      type,
      providerName,
      providerVersion,
      company,
      signatureMethod,
      signatureDateTime,
      signaturePath: sigEntry.path,
      sealPath: sealEntry?.path ?? sealPath,
      signedValuePath,
      pictureType: "unknown",
      stampAnnots,
      verificationLevel: "structural-only",
      structuralDigests,
      pageIndex: primaryStamp.pageIndex,
      boundaryMm: primaryStamp.boundaryMm,
    }

    if (sealEntry) {
      const decoded = decodeSeSeal(sealEntry.bytes)
      if (decoded) {
        sealInfo.esId = decoded.esId
        sealInfo.sealName = decoded.sealName
        sealInfo.sealTypeCode = decoded.sealTypeCode
        sealInfo.createDate = decoded.createDate
        sealInfo.validStart = decoded.validStart
        sealInfo.validEnd = decoded.validEnd
        sealInfo.pictureType = decoded.pictureType
        sealInfo.pictureWidth = decoded.pictureWidth
        sealInfo.pictureHeight = decoded.pictureHeight
        sealInfo.pictureBytes = decoded.pictureData

        if (decoded.pictureType === "ofd" && decoded.pictureData) {
          if (options.depth < options.maxDepth) {
            try {
              sealInfo.nestedOfd = parseOfdBytes(decoded.pictureData, {
                ...options,
                depth: options.depth + 1,
                maxDepth: options.maxDepth,
              })
            } catch (err) {
              warnings.push(
                `Failed to parse nested sub-OFD seal "${signId}": ${err instanceof Error ? err.message : String(err)}`,
              )
            }
          } else {
            warnings.push(`Nested sub-OFD seal "${signId}" skipped (max depth ${options.maxDepth} reached)`)
          }
        } else if (decoded.pictureData && decoded.pictureData.length > 0) {
          const media = decodeMediaBytes(decoded.pictureData, decoded.pictureType)
          sealInfo.pictureDataUrl = media.dataUrl
          if (!sealInfo.pictureWidth && media.widthPx) sealInfo.pictureWidth = media.widthPx
          if (!sealInfo.pictureHeight && media.heightPx) sealInfo.pictureHeight = media.heightPx
        }
      } else {
        warnings.push(`Failed to decode ASN.1 DER SESeal structure for "${signId}"`)
      }
    }

    result.push(sealInfo)
  }

  return result
}

function collectLayerStats(layers: readonly OfdLayer[]): {
  texts: string[]
  pathCount: number
  imageCount: number
  cgTransformCount: number
} {
  const texts: string[] = []
  let pathCount = 0
  let imageCount = 0
  let cgTransformCount = 0

  for (const layer of layers) {
    for (const obj of layer.objects) {
      if (obj.kind === "text") {
        for (const tc of obj.textCodes) {
          const trimmed = tc.text.trim()
          if (trimmed) texts.push(trimmed)
        }
        cgTransformCount += obj.cgTransforms.length
      } else if (obj.kind === "path") {
        pathCount += 1
      } else if (obj.kind === "image") {
        imageCount += 1
      }
    }
  }

  return { texts, pathCount, imageCount, cgTransformCount }
}

/**
 * Parse a GB/T 33190-2016 OFD archive (and embedded GB/T 38540-2020 electronic seals).
 */
export function parseOfdBytes(bytes: Uint8Array, options: OfdParseOptions = {}): OfdDocument {
  const depth = options.depth ?? 0
  const maxDepth = options.maxDepth ?? DEFAULT_MAX_NESTED_DEPTH
  const resolveFonts = options.resolveFonts !== false

  const warnings: string[] = []
  const rawEntries = unzipOfdSafe(bytes, {
    maxEntries: options.maxEntries,
    maxSingleEntryBytes: options.maxSingleEntryBytes,
    maxTotalUncompressedBytes: options.maxTotalUncompressedBytes,
  })

  const immutablePartSha256: Record<string, string> = {}
  for (const [entryPath, entryBytes] of Object.entries(rawEntries)) {
    if (isImmutablePartPath(entryPath)) {
      immutablePartSha256[entryPath] = sha256Hex(entryBytes)
    }
  }

  const ofdEntry = findZipEntryCaseInsensitive(rawEntries, "OFD.xml")
  if (!ofdEntry) {
    throw new Error("Invalid OFD archive: missing OFD.xml")
  }

  const ofdXml = parseXmlString(decodeUtf8(ofdEntry.bytes))
  const ofdRoot = ofdXml.documentElement
  if (!ofdRoot) {
    throw new Error("Invalid OFD.xml: missing root element")
  }

  const version = getAttr(ofdRoot, "Version") ?? "1.1"
  const docType = getAttr(ofdRoot, "DocType") ?? "OFD"
  const docBody = getFirstChildElement(ofdRoot, "DocBody")
  if (!docBody) {
    throw new Error("Invalid OFD.xml: missing DocBody")
  }

  const docInfoEl = getFirstChildElement(docBody, "DocInfo")
  const docInfo: OfdDocInfo = {}
  if (docInfoEl) {
    docInfo.docId = getTextContent(getFirstChildElement(docInfoEl, "DocID")) || undefined
    docInfo.title = getTextContent(getFirstChildElement(docInfoEl, "Title")) || undefined
    docInfo.author = getTextContent(getFirstChildElement(docInfoEl, "Author")) || undefined
    docInfo.subject = getTextContent(getFirstChildElement(docInfoEl, "Subject")) || undefined
    docInfo.creator = getTextContent(getFirstChildElement(docInfoEl, "Creator")) || undefined
    docInfo.creationDate = getTextContent(getFirstChildElement(docInfoEl, "CreationDate")) || undefined
    docInfo.modDate = getTextContent(getFirstChildElement(docInfoEl, "ModDate")) || undefined
    const kwEl = getFirstChildElement(docInfoEl, "Keywords")
    if (kwEl) {
      docInfo.keywords = getChildElements(kwEl, "Keyword").map((k) => getTextContent(k)).filter(Boolean)
    }
  }

  const docRootLoc = getTextContent(getFirstChildElement(docBody, "DocRoot")) || "Doc_0/Document.xml"
  const docRootEntry = findZipEntryCaseInsensitive(rawEntries, docRootLoc)
  if (!docRootEntry) {
    throw new Error(`Invalid OFD archive: missing DocRoot "${docRootLoc}"`)
  }
  const docRootPath = docRootEntry.path

  const signaturesLoc = getTextContent(getFirstChildElement(docBody, "Signatures")) || undefined
  const signaturesPath = signaturesLoc ? resolveOfdPath(ofdEntry.path, signaturesLoc) : undefined

  const docXml = parseXmlString(decodeUtf8(docRootEntry.bytes))
  const docRoot = docXml.documentElement
  if (!docRoot) {
    throw new Error(`Invalid ${docRootPath}: missing root element`)
  }

  const commonDataEl = getFirstChildElement(docRoot, "CommonData")
  const defaultPageAreaMm: OfdRectMm = { x: 0, y: 0, width: 210, height: 297 }
  const fonts: Record<string, OfdFontResource> = {}
  const medias: Record<string, OfdMediaResource> = {}
  const templates: Record<string, OfdTemplatePage> = {}

  if (commonDataEl) {
    const pageAreaEl = getFirstChildElement(commonDataEl, "PageArea")
    const physicalBoxEl = pageAreaEl ? getFirstChildElement(pageAreaEl, "PhysicalBox") : undefined
    if (physicalBoxEl) {
      Object.assign(defaultPageAreaMm, parseBoxMm(getTextContent(physicalBoxEl), defaultPageAreaMm))
    }

    for (const pubResEl of getChildElements(commonDataEl, "PublicRes")) {
      const loc = getTextContent(pubResEl)
      if (loc) {
        parseResFile(rawEntries, resolveOfdPath(docRootPath, loc), fonts, medias, warnings)
      }
    }
    for (const docResEl of getChildElements(commonDataEl, "DocumentRes")) {
      const loc = getTextContent(docResEl)
      if (loc) {
        parseResFile(rawEntries, resolveOfdPath(docRootPath, loc), fonts, medias, warnings)
      }
    }

    for (const tplEl of getChildElements(commonDataEl, "TemplatePage")) {
      const id = getAttr(tplEl, "ID")
      const baseLoc = getAttr(tplEl, "BaseLoc")
      if (!id || !baseLoc) continue
      const tplPath = resolveOfdPath(docRootPath, baseLoc)
      const tplEntry = findZipEntryCaseInsensitive(rawEntries, tplPath)
      if (!tplEntry) {
        warnings.push(`Missing TemplatePage XML: ${tplPath}`)
        continue
      }
      const tplDoc = parseXmlString(decodeUtf8(tplEntry.bytes))
      const tplRoot = tplDoc.documentElement
      if (!tplRoot) continue
      const tplAreaEl = getFirstChildElement(tplRoot, "Area")
      const tplBoxEl = tplAreaEl ? getFirstChildElement(tplAreaEl, "PhysicalBox") : undefined
      const tplBox = tplBoxEl ? parseBoxMm(getTextContent(tplBoxEl), defaultPageAreaMm) : defaultPageAreaMm
      const contentEl = getFirstChildElement(tplRoot, "Content")
      const zOrder = parseLayerZOrder(getAttr(tplEl, "ZOrder"))
      templates[id] = {
        id,
        name: getAttr(tplEl, "Name"),
        zOrder,
        baseLoc: tplEntry.path,
        widthMm: tplBox.width,
        heightMm: tplBox.height,
        layers: parseLayers(contentEl, fonts, medias, resolveFonts),
      }
    }
  }

  const pagesEl = getFirstChildElement(docRoot, "Pages")
  const pages: OfdPage[] = []
  const pageIdToIndex = new Map<string, number>()

  if (pagesEl) {
    const pageEls = getChildElements(pagesEl, "Page")
    for (let pageIndex = 0; pageIndex < pageEls.length; pageIndex += 1) {
      const pageRefEl = pageEls[pageIndex]
      const pageId = getAttr(pageRefEl, "ID") ?? String(pageIndex + 1)
      const baseLoc = getAttr(pageRefEl, "BaseLoc") ?? `Pages/Page_${pageIndex}/Content.xml`
      pageIdToIndex.set(pageId, pageIndex)

      const pagePath = resolveOfdPath(docRootPath, baseLoc)
      const pageEntry = findZipEntryCaseInsensitive(rawEntries, pagePath)
      if (!pageEntry) {
        warnings.push(`Missing Page XML: ${pagePath}`)
        continue
      }

      const pageDoc = parseXmlString(decodeUtf8(pageEntry.bytes))
      const pageRoot = pageDoc.documentElement
      if (!pageRoot) continue

      const areaEl = getFirstChildElement(pageRoot, "Area")
      const physEl = areaEl ? getFirstChildElement(areaEl, "PhysicalBox") : undefined
      const appEl = areaEl ? getFirstChildElement(areaEl, "ApplicationBox") : undefined
      const contBoxEl = areaEl ? getFirstChildElement(areaEl, "ContentBox") : undefined
      const pageBox = physEl ? parseBoxMm(getTextContent(physEl), defaultPageAreaMm) : defaultPageAreaMm

      const templateRefs: Array<{ templateId: string; zOrder: OfdLayerZOrder }> = []
      for (const tplRefEl of getChildElements(pageRoot, "Template")) {
        const templateId = getAttr(tplRefEl, "TemplateID")
        if (!templateId) continue
        templateRefs.push({
          templateId,
          zOrder: parseLayerZOrder(getAttr(tplRefEl, "ZOrder")),
        })
      }

      const contentEl = getFirstChildElement(pageRoot, "Content")
      const layers = parseLayers(contentEl, fonts, medias, resolveFonts)

      const texts: string[] = []
      let pathCount = 0
      let imageCount = 0
      let cgTransformCount = 0

      // Include Background/Body templates before page layers, Foreground after.
      for (const ref of templateRefs) {
        if (ref.zOrder === "Foreground") continue
        const tpl = templates[ref.templateId]
        if (!tpl) continue
        const stats = collectLayerStats(tpl.layers)
        texts.push(...stats.texts)
        pathCount += stats.pathCount
        imageCount += stats.imageCount
        cgTransformCount += stats.cgTransformCount
      }

      const pageStats = collectLayerStats(layers)
      texts.push(...pageStats.texts)
      pathCount += pageStats.pathCount
      imageCount += pageStats.imageCount
      cgTransformCount += pageStats.cgTransformCount

      for (const ref of templateRefs) {
        if (ref.zOrder !== "Foreground") continue
        const tpl = templates[ref.templateId]
        if (!tpl) continue
        const stats = collectLayerStats(tpl.layers)
        texts.push(...stats.texts)
        pathCount += stats.pathCount
        imageCount += stats.imageCount
        cgTransformCount += stats.cgTransformCount
      }

      pages.push({
        id: pageId,
        pageIndex,
        baseLoc: pageEntry.path,
        widthMm: pageBox.width,
        heightMm: pageBox.height,
        applicationBoxMm: appEl ? parseBoxMm(getTextContent(appEl)) : undefined,
        contentBoxMm: contBoxEl ? parseBoxMm(getTextContent(contBoxEl)) : undefined,
        templateRefs,
        layers,
        texts,
        pathCount,
        imageCount,
        cgTransformCount,
        usesTemplateId: templateRefs[0]?.templateId,
      })
    }
  }

  const outlines = parseOutlines(getFirstChildElement(docRoot, "Outlines"), pageIdToIndex)

  const customTagsLoc = getTextContent(getFirstChildElement(docRoot, "CustomTags")) || undefined
  const customTagsPath = customTagsLoc ? resolveOfdPath(docRootPath, customTagsLoc) : undefined
  const { customTagEntries, customTags } = customTagsPath
    ? parseCustomTags(rawEntries, customTagsPath, warnings)
    : { customTagEntries: [], customTags: {} }

  const attachmentsLoc = getTextContent(getFirstChildElement(docRoot, "Attachments")) || undefined
  const attachmentsPath = attachmentsLoc ? resolveOfdPath(docRootPath, attachmentsLoc) : undefined
  const attachments = attachmentsPath
    ? parseAttachments(rawEntries, attachmentsPath, warnings)
    : []

  // Incremental saves on signed OFDs write Doc_0/Annotations.xml without mutating Document.xml.
  const declaredAnnotationsLoc = getTextContent(getFirstChildElement(docRoot, "Annotations")) || undefined
  const candidateAnnotationsPath = declaredAnnotationsLoc
    ? resolveOfdPath(docRootPath, declaredAnnotationsLoc)
    : resolveOfdPath(docRootPath, "Annotations.xml")
  const hasAnnotationsFile = Boolean(findZipEntryCaseInsensitive(rawEntries, candidateAnnotationsPath))
  const annotationsPath = hasAnnotationsFile ? candidateAnnotationsPath : undefined
  const annotations = annotationsPath
    ? parseAnnotations(rawEntries, annotationsPath, pageIdToIndex)
    : []

  const seals = signaturesPath
    ? parseSignatures(
        rawEntries,
        signaturesPath,
        pageIdToIndex,
        immutablePartSha256,
        { ...options, depth, maxDepth },
        warnings,
      )
    : []

  return {
    version,
    docType,
    docRootPath,
    signaturesPath,
    annotationsPath,
    customTagsPath,
    attachmentsPath,
    docInfo,
    defaultPageAreaMm,
    fonts,
    medias,
    templates,
    pages,
    outlines,
    customTagEntries,
    customTags,
    attachments,
    annotations,
    seals,
    signs: seals,
    verificationLevel: "structural-only",
    immutablePartSha256,
    rawEntries,
    recursionDepth: depth,
    warnings,
  }
}

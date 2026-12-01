import {
  attribute,
  childElements,
  descendants,
  elementText,
  firstChild,
  parsePptxSmartArtXml,
  PptxSmartArtXmlError,
  type PptxSmartArtXmlElement,
} from "./xml"
import {
  PPTX_SMARTART_LIMITS,
  PPTX_SMARTART_LAYOUT_POLICY,
  PPTX_SMARTART_ROW_GEOMETRY,
  type PptxSmartArtBox,
  type PptxSmartArtLimits,
  type PptxSmartArtModel,
  type PptxSmartArtNode,
  type PptxSmartArtReason,
  type PptxSmartArtRun,
} from "./types"

const EMU_PER_CSS_PIXEL = 9525

export interface PptxSmartArtSource {
  /** Slide part path, e.g. `ppt/slides/slide2.xml`. */
  readonly slidePath: string
  readonly slideXml: string
  readonly slideRelsXml: string
  /** `ppt/diagrams/...` parts, normally `PptxFiles.diagramDrawings`. */
  readonly diagramParts: ReadonlyMap<string, string>
  readonly limits?: Partial<PptxSmartArtLimits>
}

interface SlideRelation {
  readonly id: string
  readonly target: string
  readonly type: string
  readonly external: boolean
}

interface SmartArtFrame {
  readonly shapeId: string
  readonly name?: string
  readonly frame: { x: number; y: number; width: number; height: number }
  readonly dataPath?: string
  readonly drawingPath?: string
}

interface ParsedData {
  readonly nodes: readonly PptxSmartArtNode[]
}

function limitValue(
  overrides: Partial<PptxSmartArtLimits> | undefined,
  key: keyof PptxSmartArtLimits,
): number {
  const value = overrides?.[key]
  return Number.isFinite(value) && (value as number) >= 0 ? value as number : PPTX_SMARTART_LIMITS[key]
}

function toLimits(overrides?: Partial<PptxSmartArtLimits>): PptxSmartArtLimits {
  return Object.freeze({
    maxSlideXmlBytes: limitValue(overrides, "maxSlideXmlBytes"),
    maxDiagramXmlBytes: limitValue(overrides, "maxDiagramXmlBytes"),
    maxXmlElements: limitValue(overrides, "maxXmlElements"),
    maxXmlDepth: limitValue(overrides, "maxXmlDepth"),
    maxXmlAttributes: limitValue(overrides, "maxXmlAttributes"),
    maxXmlAttributeBytes: limitValue(overrides, "maxXmlAttributeBytes"),
    maxXmlTextChars: limitValue(overrides, "maxXmlTextChars"),
    maxDiagramsPerSlide: limitValue(overrides, "maxDiagramsPerSlide"),
    maxPoints: limitValue(overrides, "maxPoints"),
    maxRunsPerPoint: limitValue(overrides, "maxRunsPerPoint"),
    maxTextChars: limitValue(overrides, "maxTextChars"),
  })
}

function numberAttr(element: PptxSmartArtXmlElement, name: string): number | undefined {
  const raw = attribute(element, name)
  if (raw === undefined) return undefined
  const value = Number(raw)
  return Number.isFinite(value) ? value : undefined
}

/** Resolve a relationship target relative to the slide part. */
export function resolvePptxPartPath(slidePath: string, target: string): string | undefined {
  if (!target || target.includes("\0")) return undefined
  const normalizedTarget = target.replace(/\\/gu, "/")
  if (/^[A-Za-z][A-Za-z0-9+.-]*:/u.test(normalizedTarget)) return undefined
  const base = normalizedTarget.startsWith("/")
    ? []
    : slidePath.slice(0, slidePath.lastIndexOf("/")).split("/")
  const stack = [...base]
  for (const part of normalizedTarget.split("/")) {
    if (!part || part === ".") continue
    if (part === "..") {
      if (stack.length === 0) return undefined
      stack.pop()
      continue
    }
    stack.push(part)
  }
  const path = stack.join("/")
  return path.startsWith("ppt/") ? path : undefined
}

function parseRelationships(xml: string | undefined, limits: PptxSmartArtLimits): readonly SlideRelation[] {
  if (!xml) return []
  const root = parsePptxSmartArtXml(xml, {
    maxBytes: limits.maxDiagramXmlBytes,
    maxElements: limits.maxXmlElements,
    maxDepth: limits.maxXmlDepth,
    maxAttributes: limits.maxXmlAttributes,
    maxAttributeBytes: limits.maxXmlAttributeBytes,
    maxTextChars: limits.maxXmlTextChars,
  })
  const relations: SlideRelation[] = []
  for (const relation of descendants(root, "Relationship")) {
    const id = attribute(relation, "Id")
    const target = attribute(relation, "Target")
    if (!id || !target) continue
    relations.push(Object.freeze({
      id,
      target,
      type: attribute(relation, "Type") ?? "",
      external: (attribute(relation, "TargetMode") ?? "").toLowerCase() === "external",
    }))
  }
  return Object.freeze(relations)
}

function frameFromGraphicFrame(
  graphicFrame: PptxSmartArtXmlElement,
  slidePath: string,
  relations: readonly SlideRelation[],
  parts: ReadonlyMap<string, string>,
  index: number,
): SmartArtFrame | undefined {
  const graphicData = descendants(graphicFrame, "graphicData")
    .find((element) => (attribute(element, "uri") ?? "").endsWith("/diagram"))
  if (!graphicData) return undefined
  const relIds = firstChild(graphicData, "relIds")
    ?? descendants(graphicData, "relIds")[0]
  if (!relIds) return undefined
  const cNvPr = descendants(graphicFrame, "cNvPr")[0]
  const xfrm = firstChild(graphicFrame, "xfrm")
    ?? descendants(graphicFrame, "xfrm")[0]
  const off = firstChild(xfrm, "off")
  const ext = firstChild(xfrm, "ext")
  const x = numberAttr(off ?? graphicFrame, "x")
  const y = numberAttr(off ?? graphicFrame, "y")
  const width = numberAttr(ext ?? graphicFrame, "cx")
  const height = numberAttr(ext ?? graphicFrame, "cy")
  const frame = Number.isFinite(x) && Number.isFinite(y) && Number.isFinite(width) && Number.isFinite(height)
    ? {
      x: (x as number) / EMU_PER_CSS_PIXEL,
      y: (y as number) / EMU_PER_CSS_PIXEL,
      width: (width as number) / EMU_PER_CSS_PIXEL,
      height: (height as number) / EMU_PER_CSS_PIXEL,
    }
    : { x: 0, y: 0, width: 0, height: 0 }
  const dmId = attribute(relIds, "dm")
  const dataRelation = relations.find((relation) => relation.id === dmId)
    ?? relations.find((relation) => relation.type.endsWith("/diagramData"))
  const drawingRelation = relations.find((relation) =>
    relation.type.endsWith("/diagramDrawing")
    || /(?:^|\/)drawing[^/]*\.xml$/u.test(relation.target))
  const dataPath = dataRelation && !dataRelation.external
    ? resolvePptxPartPath(slidePath, dataRelation.target)
    : undefined
  const drawingPath = drawingRelation && !drawingRelation.external
    ? resolvePptxPartPath(slidePath, drawingRelation.target)
    : undefined
  return {
    shapeId: attribute(cNvPr ?? relIds, "id") ?? `smartart-${index + 1}`,
    name: attribute(cNvPr ?? relIds, "name") || undefined,
    frame,
    dataPath: dataPath && parts.has(dataPath) ? dataPath : undefined,
    drawingPath: drawingPath && parts.has(drawingPath) ? drawingPath : undefined,
  }
}

function parseRun(run: PptxSmartArtXmlElement, limits: PptxSmartArtLimits): PptxSmartArtRun | undefined {
  const textNode = firstChild(run, "t")
  if (!textNode) return undefined
  const text = elementText(textNode)
  if (text.length > limits.maxTextChars) {
    throw new PptxSmartArtXmlError("budget", "SmartArt run text exceeds the budget")
  }
  const properties = firstChild(run, "rPr")
  if (!properties) return { text }
  const fontSizeRaw = numberAttr(properties, "sz")
  const fontSizePt = fontSizeRaw !== undefined && fontSizeRaw > 0 ? fontSizeRaw / 100 : undefined
  const typeface = ["latin", "ea", "cs"]
    .map((name) => attribute(firstChild(properties, name) ?? properties, "typeface"))
    .find((value) => value !== undefined && value.length > 0)
  const underline = attribute(properties, "u")
  const strike = attribute(properties, "strike")
  return {
    text,
    ...(attribute(properties, "b") === "1" || attribute(properties, "b") === "true" ? { bold: true } : {}),
    ...(attribute(properties, "i") === "1" || attribute(properties, "i") === "true" ? { italic: true } : {}),
    ...(underline !== undefined && underline !== "none" ? { underline: true } : {}),
    ...(strike !== undefined && strike !== "noStrike" ? { strike } : {}),
    ...(attribute(properties, "lang") ?? attribute(properties, "altLang")
      ? { language: attribute(properties, "lang") ?? attribute(properties, "altLang") }
      : {}),
    ...(fontSizePt !== undefined ? { fontSizePt } : {}),
    ...(typeface !== undefined ? { typeface } : {}),
  }
}

function parsePointText(
  point: PptxSmartArtXmlElement,
  limits: PptxSmartArtLimits,
): { text: string; runs: readonly PptxSmartArtRun[] } {
  const body = firstChild(point, "t")
  if (!body) return { text: "", runs: Object.freeze([]) }
  const paragraphs = childElements(body, "p")
  const runs: PptxSmartArtRun[] = []
  const paragraphTexts: string[] = []
  if (paragraphs.length === 0) {
    const text = elementText(body).trim()
    return { text, runs: Object.freeze(text ? [{ text }] : []) }
  }
  for (const paragraph of paragraphs) {
    let paragraphText = ""
    for (const child of paragraph.children) {
      if (typeof child === "string") continue
      if (child.localName === "r" || child.localName === "fld") {
        const run = parseRun(child, limits)
        if (!run) continue
        runs.push(run)
        paragraphText += run.text
        if (runs.length > limits.maxRunsPerPoint) {
          throw new PptxSmartArtXmlError("budget", "SmartArt run count exceeds the budget")
        }
      } else if (child.localName === "br") {
        paragraphText += "\n"
      }
    }
    paragraphTexts.push(paragraphText)
  }
  const text = paragraphTexts.join("\n").trim()
  if (text.length > limits.maxTextChars) {
    throw new PptxSmartArtXmlError("budget", "SmartArt point text exceeds the budget")
  }
  return { text, runs: Object.freeze(runs) }
}

function isDocumentPoint(point: PptxSmartArtXmlElement): boolean {
  const type = (attribute(point, "type") ?? "").toLowerCase()
  return type === "doc" || type === "partrans" || type === "sibtrans" || type === "pres"
}

function parseDataModel(
  xml: string,
  limits: PptxSmartArtLimits,
): ParsedData {
  const root = parsePptxSmartArtXml(xml, {
    maxBytes: limits.maxDiagramXmlBytes,
    maxElements: limits.maxXmlElements,
    maxDepth: limits.maxXmlDepth,
    maxAttributes: limits.maxXmlAttributes,
    maxAttributeBytes: limits.maxXmlAttributeBytes,
    maxTextChars: limits.maxXmlTextChars,
  })
  if (root.localName !== "dataModel") {
    throw new PptxSmartArtXmlError("malformed", "Diagram part has no dataModel root")
  }
  const pointList = firstChild(root, "ptLst")
  if (!pointList) throw new PptxSmartArtXmlError("malformed", "Diagram data has no point list")
  const points = childElements(pointList, "pt").filter((point) => !isDocumentPoint(point))
  if (points.length > limits.maxPoints) {
    throw new PptxSmartArtXmlError("budget", "SmartArt point count exceeds the budget")
  }
  const nodes: PptxSmartArtNode[] = []
  for (const [index, point] of points.entries()) {
    const { text, runs } = parsePointText(point, limits)
    nodes.push(Object.freeze({
      index,
      modelId: attribute(point, "modelId") ?? `pt-${index + 1}`,
      text,
      runs,
    }))
  }
  return { nodes: Object.freeze(nodes) }
}

function drawingIsUsable(
  xml: string | undefined,
  limits: PptxSmartArtLimits,
): boolean {
  if (!xml) return false
  try {
    const root = parsePptxSmartArtXml(xml, {
      maxBytes: limits.maxDiagramXmlBytes,
      maxElements: limits.maxXmlElements,
      maxDepth: limits.maxXmlDepth,
      maxAttributes: limits.maxXmlAttributes,
      maxAttributeBytes: limits.maxXmlAttributeBytes,
      maxTextChars: limits.maxXmlTextChars,
    })
    return descendants(root, "sp").length > 0
  } catch {
    return false
  }
}

function placeholderLabelFor(reason: PptxSmartArtReason, nodes: readonly PptxSmartArtNode[]): string {
  return reason === "overflow" ? `SmartArt: ${nodes.length} nodes` : "SmartArt"
}

function freezeRect(rect: { x: number; y: number; width: number; height: number }) {
  return Object.freeze({
    x: rect.x,
    y: rect.y,
    width: rect.width,
    height: rect.height,
  })
}

function rowBoxes(
  frame: { x: number; y: number; width: number; height: number },
  nodeCount: number,
): readonly PptxSmartArtBox[] {
  const { designWidth, insetX, gap, insetYRatio, heightRatio } = PPTX_SMARTART_ROW_GEOMETRY
  if (nodeCount < 1 || frame.width <= 0 || frame.height <= 0) return Object.freeze([])
  const designBox = Math.max(0, (designWidth - insetX * 2 - gap * (nodeCount - 1)) / nodeCount)
  const width = Math.max(0, frame.width * designBox / designWidth)
  const height = Math.max(0, frame.height * heightRatio)
  const boxes: PptxSmartArtBox[] = []
  for (let index = 0; index < nodeCount; index += 1) {
    const designLeft = insetX + index * (designBox + gap)
    boxes.push(Object.freeze({
      index,
      nodeIndex: index,
      x: frame.x + frame.width * designLeft / designWidth,
      y: frame.y + frame.height * insetYRatio,
      width,
      height,
    }))
  }
  return Object.freeze(boxes)
}

function buildModel(
  frame: SmartArtFrame,
  parts: ReadonlyMap<string, string>,
  limits: PptxSmartArtLimits,
): PptxSmartArtModel {
  const drawingUsable = drawingIsUsable(
    frame.drawingPath ? parts.get(frame.drawingPath) : undefined,
    limits,
  )
  let data: ParsedData | undefined
  let dataReason: PptxSmartArtReason | undefined
  if (!frame.dataPath) {
    dataReason = "missing-data"
  } else {
    try {
      data = parseDataModel(parts.get(frame.dataPath) ?? "", limits)
    } catch (error) {
      dataReason = error instanceof PptxSmartArtXmlError && error.kind === "budget"
        ? "budget"
        : "malformed-data"
    }
  }

  const nodes = data?.nodes ?? Object.freeze([])
  const labelText = nodes.map((node) => node.text).filter((text) => text.length > 0).join(" ")
  const frameRect = freezeRect(frame.frame)
  const base = {
    shapeId: frame.shapeId,
    ...(frame.name ? { name: frame.name } : {}),
    frame: frameRect,
    nodes,
    layout: PPTX_SMARTART_LAYOUT_POLICY,
  }

  if (frame.frame.width <= 0 || frame.frame.height <= 0) {
    const placeholderLabel = "SmartArt"
    return Object.freeze({
      shapeId: frame.shapeId,
      ...(frame.name ? { name: frame.name } : {}),
      frame: frameRect,
      status: "placeholder",
      reason: "missing-frame",
      source: nodes.length > 0 ? "data" : "none",
      nodes,
      boxes: Object.freeze([]),
      label: labelText || placeholderLabel,
      placeholderLabel,
      layout: PPTX_SMARTART_LAYOUT_POLICY,
    })
  }

  if (data && nodes.length === 0) dataReason = "no-text"
  const hasText = nodes.some((node) => node.text.length > 0)
  if (data && nodes.length > 0 && !hasText) dataReason = "no-text"

  if (data && dataReason === undefined) {
    if (nodes.length > PPTX_SMARTART_ROW_GEOMETRY.maxNodes) {
      const placeholderLabel = placeholderLabelFor("overflow", nodes)
      return Object.freeze({
        ...base,
        status: "placeholder",
        reason: "overflow",
        source: "data",
        boxes: Object.freeze([]),
        label: labelText || placeholderLabel,
        placeholderLabel,
      })
    }
    return Object.freeze({
      ...base,
      status: "row",
      source: "data",
      boxes: rowBoxes(frame.frame, nodes.length),
      label: labelText,
    })
  }

  const reason = dataReason ?? "missing-data"
  if (drawingUsable) {
    return Object.freeze({
      ...base,
      status: "drawing",
      reason,
      source: "drawing",
      boxes: Object.freeze([]),
      label: labelText || "SmartArt",
    })
  }
  const placeholderLabel = placeholderLabelFor(reason, nodes)
  return Object.freeze({
    ...base,
    status: "placeholder",
    reason,
    source: nodes.length > 0 ? "data" : "none",
    boxes: Object.freeze([]),
    label: labelText || placeholderLabel,
    placeholderLabel,
  })
}

/**
 * Build semantic SmartArt models for one slide.
 *
 * The model follows the pinned reference: data points become one flat row of
 * equal boxes, while layout/quickStyle/colors and connectors are ignored.
 * `drawing1.xml` is only consulted when semantic data is missing, malformed,
 * over budget or has no text. Counts above three become a labelled overflow
 * placeholder because the reference behavior above three points is unknown.
 */
export function buildPptxSmartArtModels(
  source: PptxSmartArtSource,
): readonly PptxSmartArtModel[] {
  const limits = toLimits(source.limits)
  let slide: PptxSmartArtXmlElement
  let relations: readonly SlideRelation[]
  try {
    slide = parsePptxSmartArtXml(source.slideXml, {
      maxBytes: limits.maxSlideXmlBytes,
      maxElements: limits.maxXmlElements,
      maxDepth: limits.maxXmlDepth,
      maxAttributes: limits.maxXmlAttributes,
      maxAttributeBytes: limits.maxXmlAttributeBytes,
      maxTextChars: limits.maxXmlTextChars,
    })
    relations = parseRelationships(source.slideRelsXml, limits)
  } catch {
    return Object.freeze([])
  }

  const frames: SmartArtFrame[] = []
  for (const graphicFrame of descendants(slide, "graphicFrame")) {
    const frame = frameFromGraphicFrame(
      graphicFrame,
      source.slidePath,
      relations,
      source.diagramParts,
      frames.length,
    )
    if (frame) frames.push(frame)
  }
  const models: PptxSmartArtModel[] = []
  for (const [index, frame] of frames.entries()) {
    if (index >= limits.maxDiagramsPerSlide) {
      const placeholderLabel = "SmartArt"
      models.push(Object.freeze({
        shapeId: frame.shapeId,
        ...(frame.name ? { name: frame.name } : {}),
        frame: freezeRect(frame.frame),
        status: "placeholder",
        reason: "budget",
        source: "none",
        nodes: Object.freeze([]),
        boxes: Object.freeze([]),
        label: placeholderLabel,
        placeholderLabel,
        layout: PPTX_SMARTART_LAYOUT_POLICY,
      }))
      continue
    }
    models.push(buildModel(frame, source.diagramParts, limits))
  }
  return Object.freeze(models)
}

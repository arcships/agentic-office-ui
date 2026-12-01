import type { PptxFiles } from "@aiden0z/pptx-renderer"
import {
  buildPptxSmartArtModels,
  PPTX_SMARTART_FALLBACK_STYLE as STYLE,
  type PptxSmartArtModel,
  type PptxSmartArtNode,
} from "../smartart/index"

function relsPathFor(slidePath: string): string {
  const slash = slidePath.lastIndexOf("/")
  const name = slidePath.slice(slash + 1)
  return `${slidePath.slice(0, slash)}/_rels/${name}.rels`
}

/** Build the semantic model for one slide from the already parsed package. */
export function smartArtModelsForSlide(
  files: PptxFiles,
  slidePath: string,
): readonly PptxSmartArtModel[] {
  const slideXml = files.slides.get(slidePath)
  if (!slideXml) return Object.freeze([])
  return buildPptxSmartArtModels({
    slidePath,
    slideXml,
    slideRelsXml: files.slideRels.get(relsPathFor(slidePath)) ?? "",
    diagramParts: files.diagramDrawings,
  })
}

function attributeValue(value: string): string {
  return value.replace(/\\/gu, "\\\\").replace(/"/gu, "\\\"")
}

function setStyle(element: HTMLElement, declarations: Readonly<Record<string, string>>): void {
  for (const [property, value] of Object.entries(declarations)) {
    element.style.setProperty(property, value)
  }
}

function runFontFamily(typeface: string | undefined): string {
  if (!typeface) return STYLE.fontFamily
  return `"${typeface}", ${STYLE.cjkFontFamily}`
}

function appendNodeText(documentRef: Document, target: HTMLElement, node: PptxSmartArtNode): void {
  const runs = node.runs.filter((run) => run.text.length > 0)
  const joined = runs.map((run) => run.text).join("")
  // Newlines from a:br / separate paragraphs are represented in `node.text`
  // but not in the run list. Preserve them with a plain span rather than
  // dropping line breaks.
  if (!runs.length || joined !== node.text) {
    const span = documentRef.createElement("span")
    span.textContent = node.text
    setStyle(span, {
      "font-family": runFontFamily(node.runs[0]?.typeface),
      "font-size": `${STYLE.fontSizePx}px`,
      "line-height": String(STYLE.lineHeight),
      "white-space": "pre-wrap",
    })
    target.appendChild(span)
    return
  }
  for (const run of runs) {
    const span = documentRef.createElement("span")
    span.textContent = run.text
    if (run.language) span.lang = run.language
    const declarations: Record<string, string> = {
      "font-family": runFontFamily(run.typeface),
      "font-size": `${run.fontSizePt ? (run.fontSizePt * 4) / 3 : STYLE.fontSizePx}px`,
      "line-height": String(STYLE.lineHeight),
      "white-space": "pre-wrap",
      "font-weight": run.bold ? "600" : "400",
    }
    if (run.italic) declarations["font-style"] = "italic"
    if (run.underline) declarations["text-decoration"] = "underline"
    setStyle(span, declarations)
    target.appendChild(span)
  }
}

function createBox(
  documentRef: Document,
  model: PptxSmartArtModel,
  box: PptxSmartArtModel["boxes"][number],
): HTMLElement {
  const node = model.nodes[box.nodeIndex]
  const element = documentRef.createElement("div")
  element.className = "pptx-smartart__box"
  element.dataset.pptxSmartartNode = String(box.index)
  element.dataset.pptxSmartartModelId = node?.modelId ?? ""
  setStyle(element, {
    position: "absolute",
    left: `${box.x - model.frame.x}px`,
    top: `${box.y - model.frame.y}px`,
    width: `${box.width}px`,
    height: `${box.height}px`,
    "box-sizing": "border-box",
    background: STYLE.fill,
    border: `${STYLE.borderWidth}px solid ${STYLE.borderColor}`,
    "border-radius": `${STYLE.radius * 100}%`,
    color: STYLE.textColor,
    overflow: "clip",
    display: "flex",
    "align-items": "center",
    "justify-content": "center",
    "text-align": STYLE.textAlign,
    padding: `${STYLE.paddingY}px ${STYLE.paddingX}px`,
  })
  const text = documentRef.createElement("div")
  text.dataset.pptxTextBody = ""
  text.dataset.pptxSmartartText = ""
  setStyle(text, {
    "max-width": "100%",
    "max-height": "100%",
    "min-width": "0",
    "white-space": "pre-wrap",
    "overflow-wrap": "normal",
    "text-align": STYLE.textAlign,
  })
  if (node) appendNodeText(documentRef, text, node)
  element.appendChild(text)
  return element
}

function placeholderLabel(model: PptxSmartArtModel): string {
  return model.placeholderLabel ?? "SmartArt"
}

function createPlaceholder(documentRef: Document, label: string): HTMLElement {
  const element = documentRef.createElement("div")
  element.className = "pptx-smartart__placeholder"
  element.dataset.pptxSmartartPlaceholder = label
  element.setAttribute("role", "note")
  element.setAttribute("aria-label", label)
  element.textContent = label
  setStyle(element, {
    position: "absolute",
    inset: "0",
    display: "flex",
    "align-items": "center",
    "justify-content": "center",
    "box-sizing": "border-box",
    background: "#F5F5F5",
    border: "1px dashed #999999",
    "border-radius": "8px",
    color: "#555555",
    "font-family": STYLE.fontFamily,
    "font-size": "12px",
    "line-height": "16px",
    "text-align": "center",
    "white-space": "pre-wrap",
    padding: "8px",
  })
  return element
}

function findHost(root: HTMLElement, model: PptxSmartArtModel): HTMLElement | undefined {
  const element = root.querySelector<HTMLElement>(
    `[data-pptx-node-id="${attributeValue(model.shapeId)}"]`,
  )
  return element?.dataset.pptxNodeType === "group" ? element : undefined
}

function ensureHost(
  root: HTMLElement,
  model: PptxSmartArtModel,
  slidePath: string,
): HTMLElement {
  const existing = findHost(root, model)
  if (existing) return existing
  const documentRef = root.ownerDocument
  const host = documentRef.createElement("div")
  host.dataset.pptxNodeId = model.shapeId
  host.dataset.pptxNodeType = "group"
  host.dataset.pptxPartPath = slidePath
  host.dataset.pptxSmartartCreated = "true"
  setStyle(host, {
    position: "absolute",
    left: `${model.frame.x}px`,
    top: `${model.frame.y}px`,
    width: `${model.frame.width}px`,
    height: `${model.frame.height}px`,
    overflow: "clip",
  })
  root.appendChild(host)
  return host
}

function renderModel(
  root: HTMLElement,
  model: PptxSmartArtModel,
  slidePath: string,
): void {
  const host = findHost(root, model)
  const target = host ?? ensureHost(root, model, slidePath)
  target.dataset.pptxSmartart = model.status
  target.dataset.pptxSmartartSource = model.source
  target.dataset.pptxSmartartLabel = model.label
  if (model.reason) target.dataset.pptxSmartartReason = model.reason
  else delete target.dataset.pptxSmartartReason

  if (model.status === "drawing") {
    // Keep the pinned drawing output. If the renderer produced no group or an
    // empty one, show a labelled placeholder instead of a blank frame.
    if (host && host.childElementCount > 0) return
    target.replaceChildren(createPlaceholder(root.ownerDocument, "SmartArt"))
    return
  }

  const container = root.ownerDocument.createElement("div")
  container.className = "pptx-smartart"
  container.dataset.pptxSmartart = model.status
  setStyle(container, {
    position: "absolute",
    inset: "0",
    overflow: "clip",
  })
  if (model.status === "row") {
    for (const box of model.boxes) container.appendChild(createBox(root.ownerDocument, model, box))
    target.removeAttribute("aria-label")
  } else {
    const label = placeholderLabel(model)
    container.appendChild(createPlaceholder(root.ownerDocument, label))
    // Preserve all semantic labels for assistive tech even when the fallback
    // is the overflow placeholder.
    target.setAttribute("aria-label", model.label || label)
  }
  target.replaceChildren(container)
}

/**
 * Replace the pinned SmartArt drawing group with the semantic fallback row.
 * Drawing-source models keep the pinned group. The host group retains its
 * object identity marker; call `applyPptxObjectMarkers` afterwards so a host
 * created for a missing group receives its object key too.
 */
export function applyPptxSmartArt(
  root: HTMLElement,
  models: readonly PptxSmartArtModel[],
  slidePath: string,
): void {
  for (const model of models) renderModel(root, model, slidePath)
}

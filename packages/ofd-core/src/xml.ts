import { DOMParser } from "@xmldom/xmldom"

export type XmlDocument = ReturnType<DOMParser["parseFromString"]>
export type XmlElement = ReturnType<XmlDocument["createElement"]>

export function parseXmlString(xmlText: string): XmlDocument {
  const parser = new DOMParser({
    onError: () => {
      // Tolerate minor non-fatal namespace/entity warnings from real-world OFD producers.
    },
  })
  return parser.parseFromString(xmlText, "text/xml")
}

export function getLocalName(node: { localName?: string | null; nodeName?: string | null }): string {
  if (node.localName) return node.localName
  const name = node.nodeName ?? ""
  const colon = name.indexOf(":")
  return colon >= 0 ? name.slice(colon + 1) : name
}

export function isElementNode(node: unknown): node is XmlElement {
  return (
    node !== null &&
    typeof node === "object" &&
    "nodeType" in node &&
    (node as { nodeType: number }).nodeType === 1
  )
}

export function getChildElements(parent: { childNodes?: ArrayLike<unknown> | null }, localName?: string): XmlElement[] {
  const result: XmlElement[] = []
  const nodes = parent.childNodes
  if (!nodes) return result
  for (let i = 0; i < nodes.length; i += 1) {
    const child = nodes[i]
    if (!isElementNode(child)) continue
    if (localName === undefined || getLocalName(child) === localName) {
      result.push(child)
    }
  }
  return result
}

export function getFirstChildElement(
  parent: { childNodes?: ArrayLike<unknown> | null },
  localName: string,
): XmlElement | undefined {
  const nodes = parent.childNodes
  if (!nodes) return undefined
  for (let i = 0; i < nodes.length; i += 1) {
    const child = nodes[i]
    if (isElementNode(child) && getLocalName(child) === localName) {
      return child
    }
  }
  return undefined
}

export function getDescendantElements(
  parent: { childNodes?: ArrayLike<unknown> | null },
  localName: string,
): XmlElement[] {
  const result: XmlElement[] = []
  const stack: Array<{ childNodes?: ArrayLike<unknown> | null }> = [parent]
  while (stack.length > 0) {
    const current = stack.pop()!
    const nodes = current.childNodes
    if (!nodes) continue
    for (let i = nodes.length - 1; i >= 0; i -= 1) {
      const child = nodes[i]
      if (!isElementNode(child)) continue
      if (getLocalName(child) === localName) {
        result.push(child)
      }
      stack.push(child)
    }
  }
  return result
}

export function getAttr(element: XmlElement, name: string): string | undefined {
  const val = element.getAttribute(name)
  return val === null || val === "" ? undefined : val
}

export function getTextContent(node: { textContent?: string | null } | undefined): string {
  return node?.textContent?.trim() ?? ""
}

export function escapeXml(text: string): string {
  return text
    .replaceAll("&", "&amp;")
    .replaceAll("<", "&lt;")
    .replaceAll(">", "&gt;")
    .replaceAll('"', "&quot;")
    .replaceAll("'", "&apos;")
}

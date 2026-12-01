/**
 * Small, deterministic XML reader for SmartArt parts.
 *
 * `pptx-core`'s root entry is browser-free, so the SmartArt model cannot use
 * `DOMParser`. This scanner implements only the XML subset the diagram data,
 * drawing and slide relationship parts need: elements, attributes, text,
 * comments, CDATA and character entities. It rejects DTDs and mismatched tags
 * so malformed data reaches the explicit fallback policy instead of producing a
 * silent partial model.
 */

export interface PptxSmartArtXmlLimits {
  readonly maxBytes: number
  readonly maxElements: number
  readonly maxDepth: number
  readonly maxAttributes: number
  readonly maxAttributeBytes: number
  readonly maxTextChars: number
}

export type PptxSmartArtXmlErrorKind = "malformed" | "budget"

export class PptxSmartArtXmlError extends Error {
  readonly kind: PptxSmartArtXmlErrorKind

  constructor(kind: PptxSmartArtXmlErrorKind, message: string) {
    super(message)
    this.name = "PptxSmartArtXmlError"
    this.kind = kind
  }
}

export interface PptxSmartArtXmlElement {
  /** Qualified name exactly as written (`dgm:dataModel`, `a:t`). */
  readonly name: string
  /** Local name without a namespace prefix (`dataModel`, `t`). */
  readonly localName: string
  readonly attributes: ReadonlyMap<string, string>
  readonly children: readonly (PptxSmartArtXmlElement | string)[]
}

const NAME_START = /[A-Za-z_:]/
const NAME_PART = /[A-Za-z0-9_.:-]/
const WHITESPACE = /\s/u
const ENTITY = /^&(?:#x[0-9A-Fa-f]+|#[0-9]+|amp|lt|gt|quot|apos);/

function malformed(message: string): never {
  throw new PptxSmartArtXmlError("malformed", message)
}

function budget(message: string): never {
  throw new PptxSmartArtXmlError("budget", message)
}

function decodeEntity(entity: string): string {
  switch (entity) {
    case "&amp;": return "&"
    case "&lt;": return "<"
    case "&gt;": return ">"
    case "&quot;": return "\""
    case "&apos;": return "'"
    default: {
      const numeric = entity.startsWith("&#x")
        ? Number.parseInt(entity.slice(3, -1), 16)
        : Number.parseInt(entity.slice(2, -1), 10)
      if (!Number.isInteger(numeric) || numeric < 0 || numeric > 0x10ffff) {
        return malformed(`Invalid XML character entity ${entity}`)
      }
      try {
        return String.fromCodePoint(numeric)
      } catch {
        return malformed(`Invalid XML character entity ${entity}`)
      }
    }
  }
}

function decodeText(text: string): string {
  let result = ""
  let index = 0
  while (index < text.length) {
    const next = text.indexOf("&", index)
    if (next < 0) {
      result += text.slice(index)
      break
    }
    result += text.slice(index, next)
    const match = ENTITY.exec(text.slice(next))
    if (!match) return malformed("Unknown XML entity")
    result += decodeEntity(match[0])
    index = next + match[0].length
  }
  return result
}

function isWhitespaceOnly(text: string): boolean {
  return text.trim().length === 0
}

/**
 * Parse one XML document. The returned root preserves document order, which is
 * the SmartArt fallback's only ordering source.
 */
export function parsePptxSmartArtXml(
  xml: string,
  limits: PptxSmartArtXmlLimits,
): PptxSmartArtXmlElement {
  if (xml.length > limits.maxBytes) budget("SmartArt XML exceeds the byte budget")
  let index = xml.charCodeAt(0) === 0xfeff ? 1 : 0
  let elementCount = 0
  let attributeCount = 0
  let attributeBytes = 0
  let textChars = 0
  let root: PptxSmartArtXmlElement | null = null
  const stack: Array<{
    name: string
    localName: string
    attributes: Map<string, string>
    children: Array<PptxSmartArtXmlElement | string>
  }> = []

  const appendText = (raw: string, decode: boolean): void => {
    if (!raw) return
    const text = decode ? decodeText(raw) : raw
    textChars += text.length
    if (textChars > limits.maxTextChars) budget("SmartArt XML text exceeds the character budget")
    if (stack.length > 0) stack[stack.length - 1].children.push(text)
    else if (!isWhitespaceOnly(text)) malformed("Text outside the document element")
  }

  const finishElement = (element: PptxSmartArtXmlElement): void => {
    if (stack.length === 0) {
      if (root) malformed("Multiple document elements")
      root = element
    } else {
      stack[stack.length - 1].children.push(element)
    }
  }

  while (index < xml.length) {
    const open = xml.indexOf("<", index)
    if (open < 0) {
      appendText(xml.slice(index), true)
      break
    }
    if (open > index) appendText(xml.slice(index, open), true)
    if (xml.startsWith("<!--", open)) {
      const end = xml.indexOf("-->", open + 4)
      if (end < 0) malformed("Unterminated XML comment")
      index = end + 3
      continue
    }
    if (xml.startsWith("<![CDATA[", open)) {
      const end = xml.indexOf("]]>", open + 9)
      if (end < 0) malformed("Unterminated CDATA")
      appendText(xml.slice(open + 9, end), false)
      index = end + 3
      continue
    }
    if (xml.startsWith("<?", open)) {
      const end = xml.indexOf("?>", open + 2)
      if (end < 0) malformed("Unterminated XML processing instruction")
      index = end + 2
      continue
    }
    if (xml.startsWith("<!", open)) malformed("DTDs are not supported in SmartArt XML")

    let close = open + 1
    let quote: "\"" | "'" | null = null
    for (; close < xml.length; close += 1) {
      const character = xml[close]
      if (quote) {
        if (character === quote) quote = null
      } else if (character === "\"" || character === "'") {
        quote = character
      } else if (character === ">") {
        break
      }
    }
    if (close >= xml.length) malformed("Unterminated XML tag")
    const body = xml.slice(open + 1, close)
    if (body.startsWith("/")) {
      const name = body.slice(1).trim()
      if (!name) malformed("Empty XML closing tag")
      const current = stack.pop()
      if (!current) malformed(`Unexpected closing tag </${name}>`)
      if (current.name !== name) malformed(`Mismatched closing tag </${name}> for <${current.name}>`)
      finishElement({
        name: current.name,
        localName: current.localName,
        attributes: current.attributes,
        children: current.children,
      })
      index = close + 1
      continue
    }

    const selfClosing = body.endsWith("/")
    const content = selfClosing ? body.slice(0, -1) : body
    let cursor = 0
    while (cursor < content.length && WHITESPACE.test(content[cursor])) cursor += 1
    if (cursor >= content.length || !NAME_START.test(content[cursor])) malformed("Invalid XML element name")
    const nameStart = cursor
    cursor += 1
    while (cursor < content.length && NAME_PART.test(content[cursor])) cursor += 1
    const name = content.slice(nameStart, cursor)
    const localName = name.includes(":") ? name.slice(name.lastIndexOf(":") + 1) : name
    const attributes = new Map<string, string>()
    while (cursor < content.length) {
      while (cursor < content.length && WHITESPACE.test(content[cursor])) cursor += 1
      if (cursor >= content.length) break
      if (!NAME_START.test(content[cursor])) malformed(`Invalid attribute in <${name}>`)
      const attrStart = cursor
      cursor += 1
      while (cursor < content.length && NAME_PART.test(content[cursor])) cursor += 1
      const attrName = content.slice(attrStart, cursor)
      while (cursor < content.length && WHITESPACE.test(content[cursor])) cursor += 1
      if (content[cursor] !== "=") malformed(`Attribute ${attrName} has no value`)
      cursor += 1
      while (cursor < content.length && WHITESPACE.test(content[cursor])) cursor += 1
      const quote = content[cursor]
      if (quote !== "\"" && quote !== "'") malformed(`Attribute ${attrName} is not quoted`)
      cursor += 1
      const valueStart = cursor
      const valueEnd = content.indexOf(quote, valueStart)
      if (valueEnd < 0) malformed(`Unterminated attribute ${attrName}`)
      const value = decodeText(content.slice(valueStart, valueEnd))
      cursor = valueEnd + 1
      attributeCount += 1
      attributeBytes += attrName.length + value.length
      if (attributeCount > limits.maxAttributes) budget("SmartArt XML exceeds the attribute budget")
      if (attributeBytes > limits.maxAttributeBytes) budget("SmartArt XML attribute bytes exceed the budget")
      if (attributes.has(attrName)) malformed(`Duplicate attribute ${attrName}`)
      attributes.set(attrName, value)
    }

    elementCount += 1
    if (elementCount > limits.maxElements) budget("SmartArt XML exceeds the element budget")
    const element: PptxSmartArtXmlElement = {
      name,
      localName,
      attributes,
      children: [],
    }
    if (selfClosing) {
      finishElement(element)
    } else {
      if (stack.length + 1 > limits.maxDepth) budget("SmartArt XML exceeds the depth budget")
      stack.push({
        name,
        localName,
        attributes,
        children: element.children as Array<PptxSmartArtXmlElement | string>,
      })
    }
    index = close + 1
  }

  if (stack.length > 0) malformed(`Unclosed XML element <${stack[stack.length - 1].name}>`)
  if (!root) malformed("XML document has no root element")
  return root
}

export function childElements(
  element: PptxSmartArtXmlElement,
  localName: string,
): readonly PptxSmartArtXmlElement[] {
  return element.children.filter(
    (child): child is PptxSmartArtXmlElement =>
      typeof child !== "string" && child.localName === localName,
  )
}

export function firstChild(
  element: PptxSmartArtXmlElement | undefined,
  localName: string,
): PptxSmartArtXmlElement | undefined {
  return element ? childElements(element, localName)[0] : undefined
}

export function descendants(
  element: PptxSmartArtXmlElement,
  localName: string,
): readonly PptxSmartArtXmlElement[] {
  const result: PptxSmartArtXmlElement[] = []
  const visit = (node: PptxSmartArtXmlElement): void => {
    for (const child of node.children) {
      if (typeof child === "string") continue
      if (child.localName === localName) result.push(child)
      visit(child)
    }
  }
  visit(element)
  return result
}

/** Attribute lookup by exact name, then namespace-local name. */
export function attribute(
  element: PptxSmartArtXmlElement,
  name: string,
): string | undefined {
  const exact = element.attributes.get(name)
  if (exact !== undefined) return exact
  for (const [key, value] of element.attributes) {
    if (key.endsWith(`:${name}`)) return value
  }
  return undefined
}

export function elementText(element: PptxSmartArtXmlElement): string {
  let text = ""
  for (const child of element.children) {
    text += typeof child === "string" ? child : elementText(child)
  }
  return text
}

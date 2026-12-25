/**
 * Pure-TypeScript XML parser, span locator, and serializer for OOXML PPTX parts.
 *
 * Designed to run identically in Node, browser, and headless worker runtimes
 * with zero DOM dependencies and zero third-party XML packages.
 * Preserves exact source character spans for byte-preserving dirty-slide patching.
 */

export interface PptxXmlAttribute {
  readonly name: string
  readonly localName: string
  readonly prefix: string
  readonly value: string
}

export interface PptxXmlElement {
  readonly kind: "element"
  readonly name: string
  readonly localName: string
  readonly prefix: string
  readonly attributes: Readonly<Record<string, string>>
  readonly attributeList: readonly PptxXmlAttribute[]
  readonly children: readonly PptxXmlNode[]
  /** Start offset (inclusive) in the original XML string. */
  readonly startOffset: number
  /** End offset (exclusive) in the original XML string. */
  readonly endOffset: number
  /** Inner content start offset (after opening `>`). For self-closing tags equals `endOffset`. */
  readonly innerStartOffset: number
  /** Inner content end offset (before closing `</...>`). For self-closing tags equals `endOffset`. */
  readonly innerEndOffset: number
  readonly selfClosing: boolean
}

export interface PptxXmlText {
  readonly kind: "text"
  readonly value: string
  readonly startOffset: number
  readonly endOffset: number
}

export type PptxXmlNode = PptxXmlElement | PptxXmlText

export function splitXmlQName(qname: string): { prefix: string; localName: string } {
  const colon = qname.indexOf(":")
  if (colon < 0) return { prefix: "", localName: qname }
  return {
    prefix: qname.slice(0, colon),
    localName: qname.slice(colon + 1),
  }
}

export function escapeXmlAttr(value: string): string {
  return value
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
    .replace(/"/gu, "&quot;")
    .replace(/'/gu, "&apos;")
}

export function escapeXmlText(value: string): string {
  return value
    .replace(/&/gu, "&amp;")
    .replace(/</gu, "&lt;")
    .replace(/>/gu, "&gt;")
}

export function unescapeXml(value: string): string {
  if (!value.includes("&")) return value
  return value.replace(/&(#x[0-9a-fA-F]+|#\d+|amp|lt|gt|quot|apos);/gu, (_match, entity: string) => {
    switch (entity) {
      case "amp": return "&"
      case "lt": return "<"
      case "gt": return ">"
      case "quot": return "\""
      case "apos": return "'"
      default: {
        if (entity.startsWith("#x") || entity.startsWith("#X")) {
          const code = Number.parseInt(entity.slice(2), 16)
          return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ""
        }
        if (entity.startsWith("#")) {
          const code = Number.parseInt(entity.slice(1), 10)
          return Number.isFinite(code) && code >= 0 && code <= 0x10ffff ? String.fromCodePoint(code) : ""
        }
        return ""
      }
    }
  })
}

function isWhitespace(code: number): boolean {
  return code === 32 || code === 9 || code === 10 || code === 13
}

function isNameStop(code: number): boolean {
  return isWhitespace(code) || code === 62 /* > */ || code === 47 /* / */ || code === 61 /* = */
}

/**
 * Parse an XML string into a lightweight element/text tree with exact source spans.
 */
export function parseXml(source: string): PptxXmlElement | undefined {
  const len = source.length
  let pos = 0

  const skipWhitespace = (): void => {
    while (pos < len && isWhitespace(source.charCodeAt(pos))) pos += 1
  }

  const readName = (): string => {
    const start = pos
    while (pos < len && !isNameStop(source.charCodeAt(pos))) pos += 1
    return source.slice(start, pos)
  }

  const parseAttributes = (): {
    map: Record<string, string>
    list: PptxXmlAttribute[]
  } => {
    const map: Record<string, string> = {}
    const list: PptxXmlAttribute[] = []
    while (pos < len) {
      skipWhitespace()
      if (pos >= len) break
      const ch = source.charCodeAt(pos)
      if (ch === 62 /* > */ || ch === 47 /* / */) break
      const name = readName()
      if (!name) {
        pos += 1
        continue
      }
      skipWhitespace()
      let value = ""
      if (pos < len && source.charCodeAt(pos) === 61 /* = */) {
        pos += 1
        skipWhitespace()
        if (pos < len) {
          const quote = source.charCodeAt(pos)
          if (quote === 34 /* " */ || quote === 39 /* ' */) {
            pos += 1
            const valStart = pos
            while (pos < len && source.charCodeAt(pos) !== quote) pos += 1
            value = unescapeXml(source.slice(valStart, pos))
            if (pos < len) pos += 1
          } else {
            const valStart = pos
            while (pos < len && !isWhitespace(source.charCodeAt(pos)) && source.charCodeAt(pos) !== 62 && source.charCodeAt(pos) !== 47) {
              pos += 1
            }
            value = unescapeXml(source.slice(valStart, pos))
          }
        }
      }
      const { prefix, localName } = splitXmlQName(name)
      map[name] = value
      list.push({ name, localName, prefix, value })
    }
    return { map, list }
  }

  interface MutableFrame {
    name: string
    localName: string
    prefix: string
    attributes: Record<string, string>
    attributeList: PptxXmlAttribute[]
    children: PptxXmlNode[]
    startOffset: number
    innerStartOffset: number
  }

  const stack: MutableFrame[] = []
  let root: PptxXmlElement | undefined

  const pushNode = (node: PptxXmlNode): void => {
    const parent = stack[stack.length - 1]
    if (parent) {
      parent.children.push(node)
    } else if (node.kind === "element" && !root) {
      root = node
    }
  }

  while (pos < len) {
    const lt = source.indexOf("<", pos)
    if (lt < 0) {
      if (pos < len && stack.length > 0) {
        pushNode({
          kind: "text",
          value: unescapeXml(source.slice(pos)),
          startOffset: pos,
          endOffset: len,
        })
      }
      break
    }

    if (lt > pos && stack.length > 0) {
      const rawText = source.slice(pos, lt)
      pushNode({
        kind: "text",
        value: unescapeXml(rawText),
        startOffset: pos,
        endOffset: lt,
      })
    }

    pos = lt
    // XML declaration or processing instruction: <? ... ?>
    if (source.startsWith("<?", pos)) {
      const end = source.indexOf("?>", pos + 2)
      pos = end < 0 ? len : end + 2
      continue
    }
    // Comment: <!-- ... -->
    if (source.startsWith("<!--", pos)) {
      const end = source.indexOf("-->", pos + 4)
      pos = end < 0 ? len : end + 3
      continue
    }
    // CDATA: <![CDATA[ ... ]]>
    if (source.startsWith("<![CDATA[", pos)) {
      const start = pos + 9
      const end = source.indexOf("]]>", start)
      const valEnd = end < 0 ? len : end
      if (stack.length > 0) {
        pushNode({
          kind: "text",
          value: source.slice(start, valEnd),
          startOffset: pos,
          endOffset: end < 0 ? len : end + 3,
        })
      }
      pos = end < 0 ? len : end + 3
      continue
    }
    // DOCTYPE or other declaration
    if (source.startsWith("<!", pos)) {
      const end = source.indexOf(">", pos + 2)
      pos = end < 0 ? len : end + 1
      continue
    }
    // Closing tag: </name>
    if (source.startsWith("</", pos)) {
      pos += 2
      const closeName = readName()
      const gt = source.indexOf(">", pos)
      const closeEnd = gt < 0 ? len : gt + 1
      // Pop matching frame (tolerant of mismatched nesting by walking upward).
      let matchIdx = -1
      for (let i = stack.length - 1; i >= 0; i -= 1) {
        if (stack[i]!.name === closeName) {
          matchIdx = i
          break
        }
      }
      if (matchIdx >= 0) {
        while (stack.length > matchIdx) {
          const frame = stack.pop()!
          const element: PptxXmlElement = {
            kind: "element",
            name: frame.name,
            localName: frame.localName,
            prefix: frame.prefix,
            attributes: frame.attributes,
            attributeList: frame.attributeList,
            children: frame.children,
            startOffset: frame.startOffset,
            endOffset: closeEnd,
            innerStartOffset: frame.innerStartOffset,
            innerEndOffset: lt,
            selfClosing: false,
          }
          pushNode(element)
        }
      }
      pos = closeEnd
      continue
    }

    // Opening or self-closing tag
    const startOffset = pos
    pos += 1
    const tagName = readName()
    if (!tagName) {
      pos += 1
      continue
    }
    const { map, list } = parseAttributes()
    skipWhitespace()
    let selfClosing = false
    if (pos < len && source.charCodeAt(pos) === 47 /* / */) {
      selfClosing = true
      pos += 1
    }
    const gt = source.indexOf(">", pos)
    const tagEnd = gt < 0 ? len : gt + 1
    pos = tagEnd
    const { prefix, localName } = splitXmlQName(tagName)

    if (selfClosing) {
      pushNode({
        kind: "element",
        name: tagName,
        localName,
        prefix,
        attributes: map,
        attributeList: list,
        children: [],
        startOffset,
        endOffset: tagEnd,
        innerStartOffset: tagEnd,
        innerEndOffset: tagEnd,
        selfClosing: true,
      })
    } else {
      stack.push({
        name: tagName,
        localName,
        prefix,
        attributes: map,
        attributeList: list,
        children: [],
        startOffset,
        innerStartOffset: tagEnd,
      })
    }
  }

  // Close any unclosed frames gracefully.
  while (stack.length > 0) {
    const frame = stack.pop()!
    pushNode({
      kind: "element",
      name: frame.name,
      localName: frame.localName,
      prefix: frame.prefix,
      attributes: frame.attributes,
      attributeList: frame.attributeList,
      children: frame.children,
      startOffset: frame.startOffset,
      endOffset: len,
      innerStartOffset: frame.innerStartOffset,
      innerEndOffset: len,
      selfClosing: false,
    })
  }

  return root
}

export function xmlChildElements(node: PptxXmlElement | undefined, localName?: string): PptxXmlElement[] {
  if (!node) return []
  const result: PptxXmlElement[] = []
  for (const child of node.children) {
    if (child.kind !== "element") continue
    if (!localName || child.localName === localName) result.push(child)
  }
  return result
}

export function xmlFirstChild(node: PptxXmlElement | undefined, localName: string): PptxXmlElement | undefined {
  if (!node) return undefined
  for (const child of node.children) {
    if (child.kind === "element" && child.localName === localName) return child
  }
  return undefined
}

export function xmlFindAll(node: PptxXmlElement | undefined, localName: string): PptxXmlElement[] {
  if (!node) return []
  const result: PptxXmlElement[] = []
  const stack: PptxXmlElement[] = [node]
  while (stack.length > 0) {
    const current = stack.pop()!
    for (let i = current.children.length - 1; i >= 0; i -= 1) {
      const child = current.children[i]!
      if (child.kind === "element") {
        if (child.localName === localName) result.push(child)
        stack.push(child)
      }
    }
  }
  return result
}

export function xmlFindFirst(node: PptxXmlElement | undefined, localName: string): PptxXmlElement | undefined {
  if (!node) return undefined
  const stack: PptxXmlElement[] = [node]
  while (stack.length > 0) {
    const current = stack.pop()!
    for (const child of current.children) {
      if (child.kind === "element") {
        if (child.localName === localName) return child
      }
    }
    for (let i = current.children.length - 1; i >= 0; i -= 1) {
      const child = current.children[i]!
      if (child.kind === "element") stack.push(child)
    }
  }
  return undefined
}

export function xmlAttr(node: PptxXmlElement | undefined, localOrFullName: string): string | undefined {
  if (!node) return undefined
  if (localOrFullName in node.attributes) return node.attributes[localOrFullName]
  const found = node.attributeList.find((attr) => attr.localName === localOrFullName)
  return found?.value
}

export function xmlTextContent(node: PptxXmlElement | undefined): string {
  if (!node) return ""
  let out = ""
  const visit = (current: PptxXmlElement): void => {
    for (const child of current.children) {
      if (child.kind === "text") out += child.value
      else visit(child)
    }
  }
  visit(node)
  return out
}

export function xmlSliceRaw(source: string, node: PptxXmlElement): string {
  return source.slice(node.startOffset, node.endOffset)
}

export function xmlTagAttrString(attrs: Readonly<Record<string, string | number | boolean | undefined>>): string {
  let out = ""
  for (const [key, value] of Object.entries(attrs)) {
    if (value === undefined) continue
    const str = typeof value === "boolean" ? (value ? "1" : "0") : String(value)
    out += ` ${key}="${escapeXmlAttr(str)}"`
  }
  return out
}

export function xmlDeclaration(): string {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
}
